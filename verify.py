"""Reconcile saved Excel outputs independently. Python 3.12+, standard library."""

from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).parent


def reconcile(data, cutoff):
    bills, rows, disputes = data["bills"], data["cash"], data["cases"]
    codes = {r[0] for r in bills}
    if len(codes) != len(bills) or not all(codes):
        raise ValueError("Invoice keys must be unique")
    total = defaultdict(int)
    holds = defaultdict(int)
    blocked = set()
    groups = defaultdict(set)
    for pid, key, day, amount in rows:
        if day <= cutoff:
            groups[pid].add((key, day, amount))
    used, unused = set(), []
    for pid, key, day, amount in rows:
        if day > cutoff:
            reason = "After cutoff"
        elif len(groups[pid]) > 1:
            reason = "Conflicting ID"
            blocked.add(key)
        elif pid in used:
            reason = "Duplicate copy"
        elif key not in codes:
            used.add(pid)
            reason = "Unknown invoice"
        else:
            total[key] += amount
            used.add(pid)
            continue
        unused.append([pid, key, day, amount, reason])
    for _, key, opened, amount in disputes:
        if opened <= cutoff:
            if key not in codes:
                raise ValueError("Unmatched claim")
            holds[key] += amount
    ledger, queue = [], []
    for key, account, due, amount in bills:
        paid = min(total[key], amount)
        credit = total[key] - paid
        net = amount - paid
        claim = min(net, holds[key])
        age = max(0, (date.fromisoformat(cutoff) - date.fromisoformat(due)).days)
        band = ["Current", "1-30", "31-60", "61-90", "91+"][
            sum(age > n for n in (0, 30, 60, 90))
        ]
        if credit:
            unused.append(["Invoice total", key, None, credit, "Overpayment"])
        if key in blocked:
            action = "Check payment"
        elif credit:
            action = "Review credit"
        elif not net:
            action = "Paid"
        elif claim:
            action = "Resolve dispute"
        elif age > 30:
            action = "Review"
            queue.append([key, account, due, age, band, amount, paid, net])
        else:
            action = "Monitor" if age > 0 else "Current"
        ledger.append(
            [
                key,
                account,
                due,
                amount,
                paid,
                net,
                claim,
                credit,
                age,
                band,
                action,
                net if action == "Review" else 0,
                cutoff,
            ]
        )
    queue.sort(key=lambda r: (-r[-1], -r[3], r[0]))
    assert sum(r[3] for r in rows) == sum(r[4] for r in ledger) + sum(
        r[3] for r in unused
    )
    return {"Balances": ledger, "Queue": queue, "Exceptions": unused}


def sheets(path):
    """Read saved values only. No Excel process, macros or external connections."""
    with ZipFile(path) as z:
        strings = [
            "".join(el.itertext())
            for el in ET.fromstring(z.read("xl/sharedStrings.xml"))
        ]
        pages = {}
        for i, sheet in enumerate(
            ET.fromstring(z.read("xl/workbook.xml")).find("{*}sheets"), 1
        ):
            cells = {}
            xml = ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))
            for c in xml.findall(".//{*}c"):
                val = c.findtext("{*}v")
                if not val:
                    continue
                kind = c.get("t", "n")
                assert kind != "e", c.get("r")
                cells[c.get("r")] = (
                    strings[int(val)]
                    if kind == "s"
                    else Decimal(val)
                    if kind == "n"
                    else val
                )
            pages[sheet.get("name")] = cells
        return pages


def as_date(value):
    if isinstance(value, str):
        return date.fromisoformat(value[:10]).isoformat()
    return (date(1899, 12, 30) + timedelta(days=int(value))).isoformat()


def read_rows(pages, name, width, dates):
    data = pages[name]
    rows = []
    for i in range(7, max(int(k[1:]) for k in data if k.startswith("B")) + 1):
        row = [data.get(f"{chr(j + 66)}{i}") for j in range(width)]
        for j in dates:
            if row[j] is not None:
                row[j] = as_date(row[j])
        rows.append(row)
    return rows


def verify(path=ROOT / "Collections.xlsx"):
    pages = sheets(path)
    dashboard = pages["Overview"]
    inputs = {
        k: read_rows(pages, sheet, 4, [2])
        for k, sheet in [
            ("bills", "Invoices"),
            ("cash", "Payments"),
            ("cases", "Disputes"),
        ]
    }
    expected = reconcile(inputs, as_date(dashboard["B5"]))
    for name, cols, dates in [
        ("Balances", 13, [2, 12]),
        ("Queue", 8, [2]),
        ("Exceptions", 5, [2]),
    ]:
        actual = read_rows(pages, name, cols, dates)
        wanted = expected[name]
        if name == "Queue":
            assert actual == wanted, "Queue order or balance mismatch"
        else:
            assert sorted(actual, key=str) == sorted(wanted, key=str), name
    assert dashboard["I16"] == 0
    assert dashboard["E16"] == 0
    assert dashboard["B5"] == dashboard["C5"] or as_date(dashboard["B5"]) == as_date(
        dashboard["C5"]
    )
    assert dashboard["C14"] == sum(r[5] for r in expected["Balances"])
    assert dashboard["E14"] == sum(r[7] for r in expected["Queue"])
    assert dashboard["H5"] == len(expected["Queue"])
    for i, row in enumerate(expected["Queue"][:5], 20):
        assert dashboard[f"B{i}"] == row[0] and dashboard[f"E{i}"] == row[-1]
    print(
        "Reconciled",
        len(expected["Balances"]),
        "invoices and",
        len(expected["Queue"]),
        "priority rows.",
    )
    return expected


if __name__ == "__main__":
    verify()

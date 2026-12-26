# Which overdue invoices should the team review first?

**I’d start with 46 invoices totaling $88,109.** In this synthetic March 31, 2026 ledger, $103,882 was more than 30 days overdue. Six invoices accounting for $15,773 had open disputes or conflicting payment references. I’d resolve those cases before asking anyone to follow up.

![Excel overview showing $157,788 open, $88,109 eligible, the five largest invoices and two reconciliation differences of zero.](overview.png)

[Download the Excel workbook](Collections.xlsx) · [Read the Power Query logic](queries/Reconcile.pq) · [Check the results independently](verify.py)

## Where I’d spend the first hour

The five largest eligible invoices represent **$25,724**, or 29.2% of the review queue. I’d start with I-171 and I-162, then check the older balances. The 91+ day group accounts for $37,987 of eligible balances. Ranking by size alone can leave smaller invoices waiting indefinitely.

I used a conservative rule for disputes. On I-154 the disputed amount is only $125, but the full $3,901 balance stays out of the queue. This avoids sending a conflicting request while the dispute is open. It also means the amount held back can be much larger than the disputed dollars shown on the overview. This exercise prioritizes analyst review. It does not estimate recoveries or initiate contact.

## Follow the cash

| March 31 reconciliation | USD |
|---|---:|
| Imported payment rows | $166,141 |
| Applied to invoices | $154,887 |
| Duplicate copies | $8,834 |
| Conflicting references | $1,060 |
| Unknown invoices | $470 |
| After cutoff | $390 |
| Overpayment credits | $500 |
| **Unexplained difference** | **$0** |

The import includes duplicate and future rows. It is a control total for the file. The separate invoice check starts with $312,675 billed, subtracts the $154,887 applied and reconciles to **$157,788 open**.

[Reconcile](queries/Reconcile.pq) standardizes keys, validates invoices and separates future payments before checking for duplicates. It counts an exact repeat once. A reused payment ID with different details puts all conflicting rows on hold and blocks the associated invoices. A left anti-join identifies unknown invoices. The query sums accepted payments and active claims separately before joining each to invoices. That prevents a second dispute from multiplying a payment.

The three output queries return [balances](queries/Balances.pq), the ranked [queue](queries/Queue.pq) and [exceptions](queries/Exceptions.pq). Excel formulas calculate the aging summary, cash bridge and five leading invoices. The chart compares open and eligible amounts. The default queue order is balance descending, then days late descending, then invoice ID.

## Reproduce the analysis in Excel

1. Open a working copy in Excel Desktop for Windows with Power Query. All data are synthetic and embedded. The three connections read only this workbook. No macros, external files or credentials are required.
2. Leave **Overview B5** at March 31, 2026 and use **Data > Refresh All**. Wait for all three tables to finish. Check for refresh errors, matching dates and both differences at zero. A failed refresh can leave old rows visible. Matching dates alone cannot detect edits to the input tables.
3. Filter Queue or Balances to inspect an invoice. The overview reads the first five rows of Queue. Keep the default sort for the largest balances. The totals include filtered-out rows.
4. Change **B5** to April 1, 2026 and refresh. The $100 payment on I-101 reduces its balance from $600 to $500. I-106 crosses the 30-day threshold with $1,262 open. The queue grows to **47 invoices and $89,271** despite the new payment. Restore March 31 and refresh to reset.

For a different example, replace the bodies of the Invoices, Payments and Disputes tables with synthetic records and resize the tables to the new row counts. Use unique invoice and case keys, true Excel dates and positive USD amounts. The supplied example uses whole dollars. Assume an issued invoice roster and a list of unresolved claims as of the reporting date. The workbook does not reconstruct historical case closures, reverse payments or account for foreign currencies.

## Verification

Run `python -m unittest -v` with Python 3.12 from the repository folder. No dependencies are needed. The tests independently reconcile the saved sample, compare the embedded M code to the four query files and check the date boundary, duplicate keys and multiple disputes. These checks read the saved results without executing Excel.

In Excel for Windows, two successive refreshes produced the same totals. In a disposable April 1 copy, applying $6,250 to I-171 moved I-162 to the top and reduced the queue to $83,021. Duplicating an invoice key raised a query error. The workbook retains the original March inputs.

## My role

I directed this project to add a practical Excel and Power Query example to my analytics portfolio. I wanted to show how a business analyst can turn messy payment records into a list a team can act on and explain which invoices were left out. I used AI to help design the scenario, generate synthetic data, build the workbook and queries, test the calculations and document the results.

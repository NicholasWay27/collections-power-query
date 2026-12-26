let
    // Read only tables inside this workbook. The invoice roster is already issued.
    Source = Excel.CurrentWorkbook(),
    Read = (n as text) => Source{[Name=n]}[Content],
    Cutoff = Date.From(Read("ReportDate"){0}[AsOf]),
    ID = (v as any) as text =>
        let k = if v = null then "" else Text.Upper(Text.Trim(Text.From(v)))
        in if k = "" then error "Blank identifier" else k,
    Money = (v as any) as number =>
        if not (v is number) or v <= 0 or Number.Round(v,2) <> v then
            error "Expected a positive USD amount to the cent" else Currency.From(v),
    Day = (v as any) as date =>
        if v = null or v is text then error "Expected an Excel date" else Date.From(v),
    Unique = (t as table, k as text) =>
        if Table.RowCount(t) <> List.Count(List.Distinct(Table.Column(t,k))) then
            error ("Duplicate " & k) else t,
    BillData = Table.TransformColumns(Read("Bills"),{
        {"Invoice",ID,type text},{"Account",ID,type text},{"Due",Day,type date},{"Billed",Money,Currency.Type}}),
    Invoices = Table.Buffer(Unique(BillData,"Invoice")),
    CashData = Table.TransformColumns(Read("Cash"),{
        {"Payment",ID,type text},{"Invoice",ID,type text},{"Received",Day,type date},{"Amount",Money,Currency.Type}}),
    CaseData = Table.TransformColumns(Read("Claims"),{
        {"CaseID",ID,type text},{"Invoice",ID,type text},{"Opened",Day,type date},{"Amount",Money,Currency.Type}}),
    // Reject malformed input rather than silently returning a partial queue.
    Invalid = (t as table) => not Table.IsEmpty(Table.SelectRowsWithErrors(t)),
    Cash = if Invalid(CashData) then error "Invalid payment" else Table.Buffer(Table.AddIndexColumn(CashData,"RowID",1,1,Int64.Type)),
    Cases = if Invalid(CaseData) then error "Invalid dispute" else Unique(CaseData,"CaseID"),
    Known = if Invalid(Invoices) or Table.IsEmpty(Invoices) or Cutoff = null then
        error "Check invoices and reporting date" else List.Buffer(Invoices[Invoice]),
    Active = Table.SelectRows(Cases,each [Opened] <= Cutoff),
    HoldData = if List.IsEmpty(List.Difference(List.Distinct(Active[Invoice]), Known)) then Active else error "Unknown invoice on a dispute",
    Holds = Table.Group(HoldData,{"Invoice"},{{"Claim",each List.Sum([Amount]),Currency.Type}}),

    // Classify after-cutoff rows before looking for duplicates. Keep the first
    // identical copy, but quarantine every row when a payment ID has conflicts.
    ThroughDate = Table.SelectRows(Cash, each [Received] <= Cutoff),
    Keys = Table.Group(ThroughDate,{"Payment"},{
        {"FirstID", each List.Min([RowID]), Int64.Type},
        {"Variants", each Table.RowCount(Table.Distinct(_,{"Invoice","Received","Amount"})),Int64.Type}}),
    Join = (l as table,r as table,k as text,cols as list) =>
        Table.ExpandTableColumn(Table.NestedJoin(l,{k},r,{k},"Nested",JoinKind.LeftOuter),"Nested",cols,cols),
    Tagged = Join(Cash,Keys,"Payment",{"FirstID","Variants"}),
    Missing = Table.NestedJoin(ThroughDate,{"Invoice"},Invoices,{"Invoice"},"Bill",JoinKind.LeftAnti),
    Unknown = List.Buffer(Missing[RowID]),
    Classified = Table.Buffer(Table.AddColumn(Tagged,"Reason",each
        if [Received] > Cutoff then "After cutoff"
        else if [Variants] > 1 then "Conflicting ID"
        else if [RowID] <> [FirstID] then "Duplicate copy"
        else if List.Contains(Unknown,[RowID]) then "Unknown invoice"
        else "Accepted",type text)),
    Blocked = List.Buffer(Table.SelectRows(Classified,each [Reason]="Conflicting ID")[Invoice]),
    Accepted = Table.SelectRows(Classified, each [Reason]="Accepted"),
    Totals = Table.Group(Accepted,{"Invoice"},{{"Tendered",each List.Sum([Amount]),Currency.Type}}),

    // Aggregate both many-to-one relationships before joining at invoice grain.
    Combined = Join(Join(Invoices,Totals,"Invoice",{"Tendered"}),Holds,"Invoice",{"Claim"}),
    Filled = Table.ReplaceValue(Combined,null,0,Replacer.ReplaceValue,{"Tendered","Claim"}),
    Applied = Table.AddColumn(Filled,"Applied",each List.Min({[Billed],[Tendered]}),Currency.Type),
    Excess = Table.AddColumn(Applied,"Credit",each [Tendered]-[Applied],Currency.Type),
    Open = Table.AddColumn(Excess,"Open",each [Billed]-[Applied],Currency.Type),
    Disputed = Table.AddColumn(Open,"Disputed",each List.Min({[Claim],[Open]}),Currency.Type),
    Age = Table.AddColumn(Disputed,"Days",each List.Max({0,Duration.Days(Cutoff-[Due])}),Int64.Type),
    Bands = Table.AddColumn(Age,"Aging",each
        if [Days]=0 then "Current" else if [Days]<=30 then "1-30"
        else if [Days]<=60 then "31-60" else if [Days]<=90 then "61-90" else "91+",type text),
    Actions = Table.AddColumn(Bands,"Action",each
        if List.Contains(Blocked,[Invoice]) then "Check payment"
        else if [Credit]>0 then "Review credit"
        else if [Open]=0 then "Paid"
        else if [Disputed]>0 then "Resolve dispute"
        else if [Days]>30 then "Review"
        else if [Days]>0 then "Monitor" else "Current",type text),
    Amounts = Table.AddColumn(Actions,"Eligible",each if [Action]="Review" then [Open] else 0,Currency.Type),
    Dated = Table.AddColumn(Amounts,"AsOf",each Cutoff,type date),
    Balances = Table.SelectColumns(Dated,{"Invoice","Account","Due","Billed","Applied","Open","Disputed","Credit","Days","Aging","Action","Eligible","AsOf"}),
    Ranked = Table.Sort(Table.SelectRows(Balances,each [Eligible]>0),{{"Eligible",Order.Descending},{"Days",Order.Descending},{"Invoice",Order.Ascending}}),
    Queue = Table.SelectColumns(Ranked,{"Invoice","Account","Due","Days","Aging","Billed","Applied","Eligible"}),
    Unused = Table.SelectColumns(Table.SelectRows(Classified,each [Reason]<>"Accepted"),{"Payment","Invoice","Received","Amount","Reason"}),
    Credits = Table.SelectRows(Balances,each [Credit]>0),
    CreditLines = Table.FromRecords(List.Transform(Table.ToRecords(Credits),
        each [Payment="Invoice total", Invoice=[Invoice], Received=null, Amount=[Credit], Reason="Overpayment"]),
        type table [Payment=text,Invoice=text,Received=nullable date,Amount=number,Reason=text]),
    Exceptions = Table.TransformColumnTypes(Table.Combine({Unused,CreditLines}),{
        {"Payment",type text},{"Invoice",type text},{"Received",type date},{"Amount",Currency.Type},{"Reason",type text}})
in
    [Balances=Balances, Queue=Queue, Exceptions=Exceptions]

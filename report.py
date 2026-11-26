"""Builds the Excel MIS report (live formulas, formatting, charts) with openpyxl."""
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
RED_FILL = PatternFill("solid", fgColor="F8D7DA")
AMBER_FILL = PatternFill("solid", fgColor="FFF3CD")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
THIN = Side(style="thin", color="BBBBBB")
MONEY, INT, PCT = "#,##0.00;(#,##0.00);-", "#,##0", "0.0%"


def _f(bold=False, color="000000", size=10):
    return Font(name=FONT, bold=bold, color=color, size=size)


def _header(ws, row, headers):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill = _f(True, "FFFFFF"), HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _style_body(ws, first_row, last_row, ncols):
    for r in range(first_row, last_row + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            if cell.font.name != FONT:
                cell.font = _f()
            cell.border = Border(bottom=THIN)


def _bar_chart(title, cats, vals, anchor, ws, y_title, horizontal=False):
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.title, ch.style, ch.height, ch.width = title, 10, 8.5, 17
    ch.roundedCorners = False
    ch.legend = None
    ch.y_axis.title = y_title
    ch.title.overlay = False
    ch.y_axis.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.add_data(vals, titles_from_data=True)
    ch.set_categories(cats)
    ws.add_chart(ch, anchor)


def build_report(res: dict, target) -> None:
    clean, recon, exc = res["clean"], res["recon"], res["exceptions"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    nc, nr, ne = len(clean) + 1, len(recon) + 1, max(len(exc) + 1, 2)
    CL = lambda col: f"Sales_Clean!${col}$2:${col}${nc}"

    # ---------------- Sales_Clean
    sc = wb.create_sheet("Sales_Clean")
    cols = ["order_id", "order_date", "month", "customer", "region", "product", "quantity", "unit_price", "amount"]
    _header(sc, 1, ["Order ID", "Order Date", "Month", "Customer", "Region", "Product", "Quantity",
                    "Unit Price", "Amount"])
    for r, row in enumerate(clean[cols].itertuples(index=False), start=2):
        for c, v in enumerate(row, start=1):
            sc.cell(row=r, column=c, value=v)
    for r in range(2, nc + 1):
        sc.cell(row=r, column=7).number_format = INT
        sc.cell(row=r, column=8).number_format = MONEY
        sc.cell(row=r, column=9).number_format = MONEY
    _style_body(sc, 2, nc, 9)
    _widths(sc, [12, 12, 10, 22, 11, 18, 10, 14, 16])
    sc.freeze_panes, sc.auto_filter.ref = "A2", f"A1:I{nc}"

    # ---------------- Reconciliation (status and difference are formulas)
    rc = wb.create_sheet("Reconciliation")
    _header(rc, 1, ["Order ID", "Sales Amount", "Finance Amount", "Difference", "Status", "Customer",
                    "Payment Status"])
    for r, row in enumerate(recon.itertuples(index=False), start=2):
        rc.cell(row=r, column=1, value=row.order_id)
        rc.cell(row=r, column=2, value=None if pd.isna(row.sales_amount) else float(row.sales_amount))
        rc.cell(row=r, column=3, value=None if pd.isna(row.amount_booked) else float(row.amount_booked))
        rc.cell(row=r, column=4, value=f"=ROUND(N(B{r})-N(C{r}),2)")
        rc.cell(row=r, column=5, value=(f'=IF(B{r}="","Missing in Sales",IF(C{r}="","Missing in Finance",'
                                        f'IF(ABS(D{r})>Summary!$B$3,"Amount Mismatch","Matched")))'))
        rc.cell(row=r, column=6, value=None if pd.isna(row.customer) else row.customer)
        rc.cell(row=r, column=7, value=None if pd.isna(row.payment_status) else row.payment_status)
        for c in (2, 3, 4):
            rc.cell(row=r, column=c).number_format = MONEY
    _style_body(rc, 2, nr, 7)
    rc.conditional_formatting.add(f"A2:G{nr}", FormulaRule(formula=['$E2<>"Matched"'], fill=RED_FILL))
    _widths(rc, [12, 16, 16, 14, 20, 22, 16])
    rc.freeze_panes, rc.auto_filter.ref = "A2", f"A1:G{nr}"

    # ---------------- Exceptions
    ex = wb.create_sheet("Exceptions")
    _header(ex, 1, ["Issue Type", "Order ID", "Severity", "Details", "Suggested Action", "Owner", "Status"])
    for r, row in enumerate(exc.itertuples(index=False), start=2):
        vals = [row.issue_type, row.order_id, row.severity, row.details, row.suggested_action, "", "Open"]
        for c, v in enumerate(vals, start=1):
            ex.cell(row=r, column=c, value=v)
    _style_body(ex, 2, len(exc) + 1, 7)
    ex.conditional_formatting.add(f"A2:G{ne}", FormulaRule(formula=['$C2="High"'], fill=RED_FILL))
    ex.conditional_formatting.add(f"A2:G{ne}", FormulaRule(formula=['$C2="Medium"'], fill=AMBER_FILL))
    _widths(ex, [34, 12, 10, 62, 58, 14, 10])
    ex.freeze_panes, ex.auto_filter.ref = "A2", f"A1:G{ne}"

    # ---------------- Monthly_Revenue
    mr = wb.create_sheet("Monthly_Revenue")
    _header(mr, 1, ["Month", "Revenue", "Orders", "Avg Order Value", "MoM Growth"])
    months = sorted(clean["month"].unique())
    for i, mth in enumerate(months, start=2):
        mr.cell(row=i, column=1, value=mth)
        mr.cell(row=i, column=2, value=f"=SUMIFS({CL('I')},{CL('C')},A{i})").number_format = MONEY
        mr.cell(row=i, column=3, value=f"=COUNTIFS({CL('C')},A{i})").number_format = INT
        mr.cell(row=i, column=4, value=f"=IFERROR(B{i}/C{i},0)").number_format = MONEY
        if i > 2:
            mr.cell(row=i, column=5, value=f'=IFERROR(B{i}/B{i - 1}-1,"")').number_format = PCT
    last = len(months) + 1
    t = last + 1
    mr.cell(row=t, column=1, value="Total").font = _f(True)
    mr.cell(row=t, column=2, value=f"=SUM(B2:B{last})").number_format = MONEY
    mr.cell(row=t, column=3, value=f"=SUM(C2:C{last})").number_format = INT
    mr.cell(row=t, column=4, value=f"=IFERROR(B{t}/C{t},0)").number_format = MONEY
    for c in range(1, 5):
        mr.cell(row=t, column=c).font = _f(True)
    _style_body(mr, 2, t, 5)
    _widths(mr, [12, 18, 10, 18, 14])
    _bar_chart("Monthly revenue", Reference(mr, min_col=1, min_row=2, max_row=last),
               Reference(mr, min_col=2, min_row=1, max_row=last), "G2", mr, "Revenue (Rs)")

    # ---------------- By_Region
    rg = wb.create_sheet("By_Region")
    _header(rg, 1, ["Region", "Revenue", "Orders", "Share of Revenue"])
    regions = list(clean.groupby("region").amount.sum().sort_values(ascending=False).index)
    rl = len(regions) + 1
    for i, name in enumerate(regions, start=2):
        rg.cell(row=i, column=1, value=name)
        rg.cell(row=i, column=2, value=f"=SUMIFS({CL('I')},{CL('E')},A{i})").number_format = MONEY
        rg.cell(row=i, column=3, value=f"=COUNTIFS({CL('E')},A{i})").number_format = INT
        rg.cell(row=i, column=4, value=f"=IFERROR(B{i}/B${rl + 1},0)").number_format = PCT
    rg.cell(row=rl + 1, column=1, value="Total").font = _f(True)
    rg.cell(row=rl + 1, column=2, value=f"=SUM(B2:B{rl})").number_format = MONEY
    rg.cell(row=rl + 1, column=3, value=f"=SUM(C2:C{rl})").number_format = INT
    rg.cell(row=rl + 1, column=4, value=f"=SUM(D2:D{rl})").number_format = PCT
    for c in range(1, 5):
        rg.cell(row=rl + 1, column=c).font = _f(True)
    _style_body(rg, 2, rl + 1, 4)
    _widths(rg, [16, 18, 10, 16])
    _bar_chart("Revenue by region", Reference(rg, min_col=1, min_row=2, max_row=rl),
               Reference(rg, min_col=2, min_row=1, max_row=rl), "G2", rg, "Revenue (Rs)")

    # ---------------- Top_Customers
    tc = wb.create_sheet("Top_Customers")
    _header(tc, 1, ["Customer", "Revenue", "Orders", "Share of Total Revenue"])
    top = list(clean.groupby("customer").amount.sum().sort_values(ascending=False).head(10).index)
    tl = len(top) + 1
    for i, name in enumerate(top, start=2):
        tc.cell(row=i, column=1, value=name)
        tc.cell(row=i, column=2, value=f"=SUMIFS({CL('I')},{CL('D')},A{i})").number_format = MONEY
        tc.cell(row=i, column=3, value=f"=COUNTIFS({CL('D')},A{i})").number_format = INT
        tc.cell(row=i, column=4, value=f"=IFERROR(B{i}/SUM({CL('I')}),0)").number_format = PCT
    _style_body(tc, 2, tl, 4)
    _widths(tc, [24, 18, 10, 22])
    _bar_chart("Top 10 customers by revenue", Reference(tc, min_col=1, min_row=2, max_row=tl),
               Reference(tc, min_col=2, min_row=1, max_row=tl), "G2", tc, "Revenue (Rs)", horizontal=True)

    # ---------------- Notes
    nt = wb.create_sheet("Notes")
    notes = [
        "Assumptions and method",
        "1. Sales_Clean holds only records safe for MIS: de-duplicated (first occurrence kept), valid and "
        "non-future date, quantity > 0, unit price > 0.",
        "2. Reconciliation compares the first record per order_id in the sales extract with the finance ledger.",
        "3. Status and Difference columns are live formulas. Amount tolerance is in Summary!B3 (edit to change).",
        "4. Exceptions lists every data-quality and reconciliation issue with a suggested action. "
        "Use the Owner and Status columns to track resolution.",
        "5. Missing region / customer / product values are shown as 'Unassigned' in MIS tables.",
        "6. Source data in this repository is simulated for demonstration.",
    ]
    for i, line in enumerate(notes, start=1):
        c = nt.cell(row=i, column=1, value=line)
        c.font = _f(i == 1, size=12 if i == 1 else 10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    nt.column_dimensions["A"].width = 120

    # ---------------- Summary
    ws["A1"] = "Sales vs Finance Reconciliation - MIS Summary"
    ws["A1"].font = _f(True, "1F3A5F", 15)
    ws["A2"] = f"Generated on {date.today():%d %b %Y}"
    ws["A2"].font = _f(color="666666")
    ws["A3"], ws["B3"] = "Amount tolerance (Rs) - editable input", 0.01
    ws["A3"].font = _f(True)
    ws["B3"].font, ws["B3"].fill, ws["B3"].number_format = _f(color="0000FF"), INPUT_FILL, "0.00"
    ws["C3"] = "Differences up to this value count as matched."
    ws["C3"].font = _f(color="666666")
    _header(ws, 5, ["Metric", "Value", "Meaning"])
    metrics = [
        ("Orders compared", f"=COUNTA(Reconciliation!A2:A{nr})", INT, "Unique order IDs across both systems"),
        ("Matched orders", f'=COUNTIF(Reconciliation!E2:E{nr},"Matched")', INT, "Amounts agree within tolerance"),
        ("Match rate", "=IFERROR(B7/B6,0)", PCT, "Matched / compared"),
        ("Total sales amount (Rs)", f"=SUM(Reconciliation!B2:B{nr})", MONEY, "Per sales system"),
        ("Total finance booked (Rs)", f"=SUM(Reconciliation!C2:C{nr})", MONEY, "Per finance ledger"),
        ("Net variance (Rs)", "=B9-B10", MONEY, "Sales minus Finance"),
        ("Total exceptions", f"=COUNTA(Exceptions!A2:A{ne})", INT, "Data-quality plus reconciliation issues"),
        ("High-severity exceptions", f'=COUNTIF(Exceptions!C2:C{ne},"High")', INT, "Need action first"),
        ("Clean records used for MIS", f"=COUNTA(Sales_Clean!A2:A{nc})", INT, "After validation filters"),
        ("Clean revenue (Rs)", f"=SUM(Sales_Clean!I2:I{nc})", MONEY, "Revenue base for MIS tables"),
    ]
    for i, (label, formula, fmt, meaning) in enumerate(metrics, start=6):
        ws.cell(row=i, column=1, value=label).font = _f(True)
        v = ws.cell(row=i, column=2, value=formula)
        v.number_format, v.font = fmt, _f()
        ws.cell(row=i, column=3, value=meaning).font = _f(color="666666")
    _style_body(ws, 6, 15, 3)

    _header(ws, 18, ["Exception type", "Count", "Share"])
    types = list(exc["issue_type"].value_counts().index)
    for i, tname in enumerate(types, start=19):
        ws.cell(row=i, column=1, value=tname)
        ws.cell(row=i, column=2, value=f"=COUNTIF(Exceptions!$A$2:$A${ne},A{i})").number_format = INT
        ws.cell(row=i, column=3, value=f"=IFERROR(B{i}/$B$12,0)").number_format = PCT
    if types:
        _style_body(ws, 19, 18 + len(types), 3)
        _bar_chart("Exceptions by type", Reference(ws, min_col=1, min_row=19, max_row=18 + len(types)),
                   Reference(ws, min_col=2, min_row=18, max_row=18 + len(types)), "E5", ws, "Count",
                   horizontal=True)
    _widths(ws, [42, 20, 46, 3, 12])
    order = ["Summary", "Monthly_Revenue", "By_Region", "Top_Customers", "Reconciliation", "Exceptions",
             "Sales_Clean", "Notes"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.save(target)

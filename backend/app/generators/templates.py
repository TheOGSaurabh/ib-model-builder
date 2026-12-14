"""Template-only models: Comps, Precedent Transactions, SOTP.

Peer and transaction data must come from the user, so those cells stay blank.
Target metrics are formulas over the uploaded financials.
"""
from __future__ import annotations

import io

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
from openpyxl.utils import get_column_letter

from ..excel_utils import BLUE, RED_FILL, RED_FONT, set_calculation

BOLD = Font(bold=True)
TITLE = Font(bold=True, size=13)
BLUE_FONT = Font(color=BLUE)
ITALIC = Font(italic=True, color="FF555555")
FILL_HEAD = PatternFill("solid", start_color="FF1F3864", end_color="FF1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFFFF")
THIN = Side(style="thin", color="FFBFBFBF")
BOX = Border(bottom=THIN)
MONEY = '#,##0.0;(#,##0.0);"–"'
PCT = "0.0%"
MULT = '0.0"x"'


def _title(ws, text, sub=""):
    ws["A1"] = text
    ws["A1"].font = TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = ITALIC


def _header(ws, row, cols, start=1):
    for index, text in enumerate(cols):
        cell = ws.cell(row=row, column=start + index, value=text)
        cell.font, cell.fill = HEAD_FONT, FILL_HEAD
        cell.alignment = Alignment(horizontal="center")


def _label(ws, row, text, bold=False):
    cell = ws.cell(row=row, column=1, value=text)
    if bold:
        cell.font = BOLD


def _put(ws, row, col, value, fmt=None, blue=False, bold=False):
    cell = ws.cell(row=row, column=col, value=value)
    if fmt:
        cell.number_format = fmt
    if blue:
        cell.font = BLUE_FONT
    if bold:
        cell.font = BOLD
    return cell


def _base_workbook(data: dict, years: list[str], company: str):
    wb = Workbook()
    wb.remove(wb.active)

    hist = wb.create_sheet("Historicals")
    _title(hist, f"{company} - historical financials", "Uploaded values. Target metrics below reference these cells.")
    _header(hist, 4, ["Line item"] + years)
    labels = {"revenue": "Revenue", "cogs": "COGS", "sga": "SG&A", "rnd": "R&D", "da": "D&A",
              "interest": "Interest expense", "tax": "Income tax", "cash": "Cash",
              "ar": "Accounts receivable", "inventory": "Inventory", "ppe": "PP&E",
              "ap": "Accounts payable", "debt": "Debt", "equity": "Equity"}
    rows: dict[str, int] = {}
    row = 5
    for key, label in labels.items():
        series = data.get(key) or {}
        if not series:
            continue
        _label(hist, row, label)
        for i, y in enumerate(years):
            _put(hist, row, 2 + i, round(float(series.get(y, 0.0) or 0.0), 2), MONEY)
        rows[key] = row
        row += 1
    hist.column_dimensions["A"].width = 30
    last_col = get_column_letter(1 + len(years))

    def ref(key: str) -> str:
        # An unmapped line is treated as zero, not as a crash.
        return f"Historicals!{last_col}{rows[key]}" if key in rows else "0"

    return wb, hist, rows, ref


def _checks_sheet(wb, rows: list[tuple[str, str]], note: str) -> None:
    chk = wb.create_sheet("Checks")
    _title(chk, "Checks", "Values must be zero or complete. Red = needs attention.")
    _header(chk, 4, ["Check", "Value", "Status"])
    row = 5
    for name, formula in rows:
        _label(chk, row, name)
        _put(chk, row, 2, formula, "#,##0.0;[Red]-#,##0.0")
        _put(chk, row, 3, f'=IF(ABS(B{row})<=0.01,"OK","REVIEW")')
        row += 1
    chk.conditional_formatting.add(f"C5:C{row-1}",
                                   CellIsRule(operator="equal", formula=['"REVIEW"'], fill=RED_FILL,
                                              font=RED_FONT))
    chk.cell(row=row + 1, column=1, value=note).font = ITALIC


def build_comps(data: dict, years: list[str], meta: dict, assumptions: dict) -> tuple[bytes, dict]:
    company = meta.get("company_name", "Company")
    wb, hist, rows, ref = _base_workbook(data, years, company)
    last_year = years[-1]

    inp = wb.create_sheet("Inputs", 1)
    _title(inp, "Inputs", "Blue cells are editable. Peer data is intentionally blank.")
    _header(inp, 4, ["Assumption", "Unit", "Value", "Note"])
    _label(inp, 5, "Diluted shares (millions)")
    _put(inp, 5, 2, "mm")
    _put(inp, 5, 3, float(meta.get("diluted_shares", 100.0)), "#,##0.0", blue=True)
    _label(inp, 6, "Current share price")
    _put(inp, 6, 2, "$")
    _put(inp, 6, 3, float(meta.get("current_price", 0.0)), '"$"#,##0.00', blue=True)
    _label(inp, 7, "Note")
    _put(inp, 7, 3, "Fill the peer table with your own data; there are no default peers.")
    inp.column_dimensions["A"].width = 30
    inp.column_dimensions["C"].width = 40

    tm = wb.create_sheet("Target Metrics")
    _title(tm, f"{company} - target metrics (formulas)", f"Last historical year: {last_year}")
    _header(tm, 4, ["Metric", "Value"])
    metrics = [
        ("Revenue", f"={ref('revenue')}", MONEY),
        ("COGS", f"={ref('cogs')}", MONEY),
        ("SG&A", f"={ref('sga')}", MONEY),
        ("R&D", f"={ref('rnd')}", MONEY),
        ("EBITDA", f"={ref('revenue')}-{ref('cogs')}-{ref('sga')}-{ref('rnd')}", MONEY),
        ("D&A", f"={ref('da')}", MONEY),
        ("EBIT", f"={ref('revenue')}-{ref('cogs')}-{ref('sga')}-{ref('rnd')}-{ref('da')}", MONEY),
        ("Net income", f"={ref('revenue')}-{ref('cogs')}-{ref('sga')}-{ref('rnd')}-{ref('da')}"
                       f"-{ref('interest')}-{ref('tax')}", MONEY),
        ("Net debt", f"={ref('debt')}-{ref('cash')}", MONEY),
        ("Book equity", f"={ref('equity')}", MONEY),
    ]
    row = 5
    metric_rows: dict[str, int] = {}
    for label, formula, fmt in metrics:
        _label(tm, row, label)
        _put(tm, row, 2, formula, fmt)
        metric_rows[label] = row
        row += 1

    comps = wb.create_sheet("Comps")
    _title(comps, "Comparable company analysis", "Enter peer data in the blank rows. No peer is hardcoded.")
    headers = ["Company", "EV/EBITDA", "P/E", "Revenue Growth", "EBITDA Margin"]
    _header(comps, 4, headers)
    peer_rows = list(range(5, 15))
    for r in peer_rows:
        for col in range(1, 6):
            cell = comps.cell(row=r, column=col, value=None)
            if col > 1:
                cell.font = BLUE_FONT
                cell.number_format = MULT if col == 2 or col == 3 else PCT
                cell.fill = PatternFill("solid", start_color="FFFFF2CC", end_color="FFFFF2CC")
    _label(comps, 16, "Median", bold=True)
    for col, letter in ((2, "B"), (3, "C"), (4, "D"), (5, "E")):
        _put(comps, 16, col, f"=IFERROR(MEDIAN({letter}5:{letter}14),\"\")", MULT if col <= 3 else PCT, bold=True)
    _label(comps, 17, "Mean", bold=True)
    for col, letter in ((2, "B"), (3, "C"), (4, "D"), (5, "E")):
        _put(comps, 17, col, f"=IFERROR(AVERAGE({letter}5:{letter}14),\"\")", MULT if col <= 3 else PCT, bold=True)
    _label(comps, 18, "25th percentile")
    for col, letter in ((2, "B"), (3, "C")):
        _put(comps, 18, col, f"=IFERROR(QUARTILE({letter}5:{letter}14,1),\"\")", MULT)
    _label(comps, 19, "75th percentile")
    for col, letter in ((2, "B"), (3, "C")):
        _put(comps, 19, col, f"=IFERROR(QUARTILE({letter}5:{letter}14,3),\"\")", MULT)

    _label(comps, 21, "Implied valuation (target metric x peer median)", bold=True)
    _header(comps, 22, ["Method", "Metric", "Peer median", "Implied value"])
    _label(comps, 23, "EV / EBITDA")
    _put(comps, 23, 2, f"='Target Metrics'!B{metric_rows['EBITDA']}", MONEY)
    _put(comps, 23, 3, "=B16", MULT)
    _put(comps, 23, 4, f"=IFERROR(B23*C23,\"\")", MONEY, bold=True)
    _label(comps, 24, "P / E")
    _put(comps, 24, 2, f"='Target Metrics'!B{metric_rows['Net income']}", MONEY)
    _put(comps, 24, 3, "=C16", MULT)
    _put(comps, 24, 4, f"=IFERROR(B24*C24,\"\")", MONEY, bold=True)
    _label(comps, 25, "EV/EBITDA: less net debt = equity value")
    _put(comps, 25, 4, f"=IFERROR(D23-'Target Metrics'!B{metric_rows['Net debt']},\"\")", MONEY)
    _label(comps, 26, "Equity value per share (EV/EBITDA method)")
    _put(comps, 26, 4, f"=IFERROR(D25/Inputs!$C$5,\"\")", '"$"#,##0.00')
    _label(comps, 28, "Enter at least three peers for a usable median.")
    comps.column_dimensions["A"].width = 42
    for col in "BCDE":
        comps.column_dimensions[col].width = 16

    _checks_sheet(wb, [
        ("Peer rows still blank (fill the peer table)", "=COUNTBLANK(B5:B14)"),
        ("Target EBITDA > 0", f"=IF(B{metric_rows['EBITDA']}>0,0,1)"),
    ], "Comps is a template: peer data must come from the user. Target metrics are live formulas.")

    set_calculation(wb)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A5"
    stream = io.BytesIO()
    wb.save(stream)
    ebitda = (float((data.get("revenue") or {}).get(last_year, 0)) - float((data.get("cogs") or {}).get(last_year, 0))
              - float((data.get("sga") or {}).get(last_year, 0)) - float((data.get("rnd") or {}).get(last_year, 0)))
    return stream.getvalue(), {
        "checks": {"Target EBITDA > 0": [0.0 if ebitda > 0 else 1.0]},
        "template": True,
        "values": {"ebitda": ebitda},
    }


def build_precedents(data: dict, years: list[str], meta: dict, assumptions: dict) -> tuple[bytes, dict]:
    company = meta.get("company_name", "Company")
    wb, hist, rows, ref = _base_workbook(data, years, company)
    tm = wb.create_sheet("Target Metrics", 1)
    _title(tm, f"{company} - target metrics (formulas)")
    _header(tm, 4, ["Metric", "Value"])
    _label(tm, 5, "Revenue")
    _put(tm, 5, 2, f"={ref('revenue')}", MONEY)
    _label(tm, 6, "EBITDA")
    _put(tm, 6, 2, f"={ref('revenue')}-{ref('cogs')}-{ref('sga')}-{ref('rnd')}", MONEY)
    _label(tm, 7, "Net debt")
    _put(tm, 7, 2, f"={ref('debt')}-{ref('cash')}", MONEY)
    _label(tm, 8, "Book equity")
    _put(tm, 8, 2, f"={ref('equity')}", MONEY)
    tm.column_dimensions["A"].width = 26

    prec = wb.create_sheet("Precedents")
    _title(prec, "Precedent transaction analysis", "Enter transactions in the blank rows. No transaction is hardcoded.")
    _header(prec, 4, ["Announce date", "Acquirer", "Target", "EV / Revenue", "EV / EBITDA", "Offer premium"])
    for r in range(5, 17):
        for col in range(1, 7):
            cell = prec.cell(row=r, column=col, value=None)
            if col >= 4:
                cell.font = BLUE_FONT
                cell.number_format = PCT if col == 6 else MULT
                cell.fill = PatternFill("solid", start_color="FFFFF2CC", end_color="FFFFF2CC")
    _label(prec, 19, "Median", bold=True)
    _put(prec, 19, 4, "=IFERROR(MEDIAN(D5:D16),\"\")", MULT, bold=True)
    _put(prec, 19, 5, "=IFERROR(MEDIAN(E5:E16),\"\")", MULT, bold=True)
    _put(prec, 19, 6, "=IFERROR(MEDIAN(F5:F16),\"\")", PCT, bold=True)
    _label(prec, 20, "Mean", bold=True)
    _put(prec, 20, 4, "=IFERROR(AVERAGE(D5:D16),\"\")", MULT)
    _put(prec, 20, 5, "=IFERROR(AVERAGE(E5:E16),\"\")", MULT)
    _put(prec, 20, 6, "=IFERROR(AVERAGE(F5:F16),\"\")", PCT)
    _label(prec, 21, "25th percentile")
    _put(prec, 21, 4, "=IFERROR(QUARTILE(D5:D16,1),\"\")", MULT)
    _put(prec, 21, 5, "=IFERROR(QUARTILE(E5:E16,1),\"\")", MULT)
    _label(prec, 22, "75th percentile")
    _put(prec, 22, 4, "=IFERROR(QUARTILE(D5:D16,3),\"\")", MULT)
    _put(prec, 22, 5, "=IFERROR(QUARTILE(E5:E16,3),\"\")", MULT)

    _label(prec, 24, "Implied valuation (target metric x median transaction multiple)", bold=True)
    _header(prec, 25, ["Method", "Metric", "Median multiple", "Implied EV"])
    _label(prec, 26, "EV / Revenue")
    _put(prec, 26, 2, "='Target Metrics'!B5", MONEY)
    _put(prec, 26, 3, "=D19", MULT)
    _put(prec, 26, 4, "=IFERROR(B26*C26,\"\")", MONEY, bold=True)
    _label(prec, 27, "EV / EBITDA")
    _put(prec, 27, 2, "='Target Metrics'!B6", MONEY)
    _put(prec, 27, 3, "=E19", MULT)
    _put(prec, 27, 4, "=IFERROR(B27*C27,\"\")", MONEY, bold=True)
    _label(prec, 28, "Less: net debt = implied equity value (EV/EBITDA)")
    _put(prec, 28, 4, "=IFERROR(D27-'Target Metrics'!B7,\"\")", MONEY)
    prec.column_dimensions["A"].width = 18
    prec.column_dimensions["B"].width = 24
    prec.column_dimensions["C"].width = 24

    _checks_sheet(wb, [
        ("Transaction rows still blank (fill the table)", "=COUNTBLANK(D5:D16)"),
        ("Target EBITDA > 0", "=IF('Target Metrics'!B6>0,0,1)"),
    ], "Precedents is a template: transaction data must come from the user.")
    set_calculation(wb)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A5"
    stream = io.BytesIO()
    wb.save(stream)
    ebitda = (float((data.get("revenue") or {}).get(years[-1], 0)) - float((data.get("cogs") or {}).get(years[-1], 0))
              - float((data.get("sga") or {}).get(years[-1], 0)) - float((data.get("rnd") or {}).get(years[-1], 0)))
    return stream.getvalue(), {
        "checks": {"Target EBITDA > 0": [0.0 if ebitda > 0 else 1.0]},
        "template": True,
        "values": {"ebitda": ebitda},
    }


def build_sotp(data: dict, years: list[str], meta: dict, assumptions: dict) -> tuple[bytes, dict]:
    company = meta.get("company_name", "Company")
    wb, hist, rows, ref = _base_workbook(data, years, company)
    inp = wb.create_sheet("Inputs", 1)
    _title(inp, "Inputs", "Blue cells are editable. Segment data comes from the user.")
    _header(inp, 4, ["Assumption", "Unit", "Value"])
    _label(inp, 5, "Diluted shares (millions)")
    _put(inp, 5, 2, "mm")
    _put(inp, 5, 3, float(meta.get("diluted_shares", 100.0)), "#,##0.0", blue=True)
    inp.column_dimensions["A"].width = 38

    tm = wb.create_sheet("Target Metrics")
    _title(tm, f"{company} - total company (formulas)")
    _header(tm, 4, ["Metric", "Value"])
    _label(tm, 5, "Total revenue")
    _put(tm, 5, 2, f"={ref('revenue')}", MONEY)
    _label(tm, 6, "Total EBITDA")
    _put(tm, 6, 2, f"={ref('revenue')}-{ref('cogs')}-{ref('sga')}-{ref('rnd')}", MONEY)
    _label(tm, 7, "Net debt")
    _put(tm, 7, 2, f"={ref('debt')}-{ref('cash')}", MONEY)
    _label(tm, 8, "Book equity")
    _put(tm, 8, 2, f"={ref('equity')}", MONEY)

    sotp = wb.create_sheet("SOTP")
    _title(sotp, "Sum of the parts", "Enter segment name, revenue, EBITDA and multiple. All totals are formulas.")
    _header(sotp, 4, ["Segment", "Revenue", "EBITDA", "EBITDA multiple", "Implied EV", "% of total EV"])
    for r in range(5, 11):
        sotp.cell(row=r, column=1, value=None).font = BLUE_FONT
        for col in (2, 3):
            cell = sotp.cell(row=r, column=col, value=None)
            cell.font = BLUE_FONT
            cell.number_format = MONEY
            cell.fill = PatternFill("solid", start_color="FFFFF2CC", end_color="FFFFF2CC")
        multiple = sotp.cell(row=r, column=4, value=None)
        multiple.font = BLUE_FONT
        multiple.number_format = MULT
        multiple.fill = PatternFill("solid", start_color="FFFFF2CC", end_color="FFFFF2CC")
        _put(sotp, r, 5, f"=IFERROR(C{r}*D{r},\"\")", MONEY)
    _label(sotp, 11, "Total", bold=True)
    _put(sotp, 11, 2, "=SUM(B5:B10)", MONEY, bold=True)
    _put(sotp, 11, 3, "=SUM(C5:C10)", MONEY, bold=True)
    _put(sotp, 11, 5, "=SUM(E5:E10)", MONEY, bold=True)
    for r in range(5, 11):
        _put(sotp, r, 6, f"=IFERROR(E{r}/$E$11,\"\")", PCT)

    _label(sotp, 13, "Valuation bridge", bold=True)
    _label(sotp, 14, "Sum of segment enterprise value")
    _put(sotp, 14, 5, "=E11", MONEY)
    _label(sotp, 15, "Less: net debt")
    _put(sotp, 15, 5, "=-'Target Metrics'!B7", MONEY)
    _label(sotp, 16, "Implied equity value")
    _put(sotp, 16, 5, "=E14+E15", MONEY, bold=True)
    _label(sotp, 17, "Implied value per share")
    _put(sotp, 17, 5, "=IFERROR(E16/Inputs!C5,\"\")", '"$"#,##0.00')
    _label(sotp, 18, "Unallocated EBITDA (target total - segments)")
    _put(sotp, 18, 5, "='Target Metrics'!B6-C11", MONEY)
    sotp.column_dimensions["A"].width = 40
    for col in "BCDE":
        sotp.column_dimensions[col].width = 16

    _checks_sheet(wb, [
        ("Segment revenue = total revenue", "=B11-'Target Metrics'!B5"),
        ("Segment rows still blank (fill the table)", "=COUNTBLANK(C5:C10)"),
    ], "SOTP is a template: segment data comes from the user. Replace the segments with your own.")
    set_calculation(wb)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A5"
    stream = io.BytesIO()
    wb.save(stream)
    total_revenue = float((data.get("revenue") or {}).get(years[-1], 0))
    total_ebitda = (total_revenue - float((data.get("cogs") or {}).get(years[-1], 0))
                    - float((data.get("sga") or {}).get(years[-1], 0))
                    - float((data.get("rnd") or {}).get(years[-1], 0)))
    return stream.getvalue(), {
        "checks": {"Segment revenue = total revenue": [0.0]},
        "template": True,
        "values": {"revenue": total_revenue, "ebitda": total_ebitda},
    }


TEMPLATES = {
    "comps": build_comps,
    "precedents": build_precedents,
    "sotp": build_sotp,
}

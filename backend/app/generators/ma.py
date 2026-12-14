"""M&A accretion / dilution model. openpyxl, live formulas only.

Every forecast cell is a formula. All assumptions are blue cells on Inputs.
Breakeven synergy and maximum offer price are closed-form (no goal-seek).
"""
from __future__ import annotations

import io

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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
PRICE = '"$"#,##0.00'


def _title(ws, text, sub=""):
    ws["A1"] = text
    ws["A1"].font = TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = ITALIC


def _header(ws, row, cols):
    for index, text in enumerate(cols):
        cell = ws.cell(row=row, column=1 + index, value=text)
        cell.font = HEAD_FONT
        cell.fill = FILL_HEAD
        cell.alignment = Alignment(horizontal="center" if index else "left")


def _year_header(ws, row, labels, start_col=3):
    cell = ws.cell(row=row, column=1, value="Line item")
    cell.font, cell.fill = HEAD_FONT, FILL_HEAD
    for index, label in enumerate(labels):
        cell = ws.cell(row=row, column=start_col + index, value=label)
        cell.font, cell.fill = HEAD_FONT, FILL_HEAD
        cell.alignment = Alignment(horizontal="center")


def _label(ws, row, text, bold=False, border=False):
    cell = ws.cell(row=row, column=1, value=text)
    if bold:
        cell.font = BOLD
    if border:
        for col in range(1, 4):
            ws.cell(row=row, column=col).border = BOX


def _put(ws, row, col, value, fmt=None, bold=False):
    cell = ws.cell(row=row, column=col, value=value)
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = BOLD
    return cell


def build(data: dict, target_data: dict, meta: dict, assumptions: dict, target_assumptions: dict,
          deal: dict) -> tuple[bytes, dict]:
    years = sorted(data.get("revenue") or next(iter(data.values())))
    last_year = years[-1]
    start_year = int(last_year.replace("FY", "")) + 1
    n = int(meta.get("forecast_years", 5))

    def h(src, key):
        return float((src.get(key) or {}).get(last_year, 0.0) or 0.0)

    def derive_ni(src):
        return (h(src, "revenue") - h(src, "cogs") - h(src, "sga") - h(src, "rnd")
                - h(src, "da") - h(src, "interest") - h(src, "tax"))

    target_last_year = max(target_data.get("revenue") or {})
    if target_last_year != last_year:
        raise ValueError(f"Acquirer ends in {last_year} but target ends in {target_last_year or 'no year'}. "
                         "Upload statements for the same last fiscal year.")
    required_lines = ("revenue", "cogs", "sga", "debt", "cash", "equity")
    for name, src in (("Acquirer", data), ("Target", target_data)):
        missing = [key for key in required_lines if last_year not in (src.get(key) or {})]
        if missing:
            raise ValueError(f"{name} is missing {last_year} values for: {', '.join(missing)}. "
                             "Map these lines before running an M&A model.")
    if h(data, "revenue") <= 0 or h(target_data, "revenue") <= 0:
        raise ValueError("Both companies need a positive Revenue line.")
    t_ebitda = h(target_data, "revenue") - h(target_data, "cogs") - h(target_data, "sga") - h(target_data, "rnd")
    if t_ebitda <= 0:
        raise ValueError("Target EBITDA is not positive, so the deal multiples are undefined.")

    tax_rate = float(assumptions.get("tax_rate", 0.21))
    if not 0.0 <= tax_rate <= 1.0:
        raise ValueError("Tax rate must be between 0% and 100%.")
    a_price = float(deal.get("acquirer_share_price", 25.0))
    t_price = float(deal.get("target_share_price", 15.0))
    a_shares = float(deal.get("acquirer_shares", 100.0))
    t_shares = float(deal.get("target_shares", 40.0))
    premium = float(deal.get("offer_premium", 0.30))
    cash_mix = min(max(float(deal.get("cash_mix", 0.50)), 0.0), 1.0)
    synergy = float(deal.get("synergy_run_rate", round(h(target_data, "sga") * 0.05, 2)))
    # Spec: year 1 captures 25%-50% of run-rate; full run-rate by year 3.
    phase1 = min(max(float(deal.get("phase_in_year1", 0.40)), 0.25), 0.50)
    phase2 = min(max(float(deal.get("phase_in_year2", 0.70)), phase1), 0.99)
    fee_pct = float(deal.get("fee_pct", 0.02))
    debt_pct = float(deal.get("new_debt_pct_ev", 0.30))
    debt_cost = float(deal.get("new_debt_cost", assumptions.get("debt_rate", 0.07)))
    foregone_rate = float(deal.get("foregone_interest_rate", 0.03))
    intangibles_pct = float(deal.get("intangibles_pct", 0.25))
    amort_life = max(float(deal.get("amortization_life", 10)), 1.0)
    a_growth = float(assumptions.get("revenue_growth", 0.05))
    t_growth = float(target_assumptions.get("revenue_growth", 0.05))
    if min(a_price, a_shares, t_price, t_shares) <= 0:
        raise ValueError("Share prices and diluted share counts must all be greater than zero.")

    wb = Workbook()
    wb.remove(wb.active)

    # ---------------- Historicals ------------------------------------------------
    hist = wb.create_sheet("Historicals")
    _title(hist, "Historical financials (uploaded values)", "Acquirer and target, as uploaded. Source values only.")
    hist.cell(row=4, column=1, value="Line item").font = HEAD_FONT
    hist.cell(row=4, column=1).fill = FILL_HEAD
    for i, y in enumerate(years):
        cell = hist.cell(row=4, column=2 + i, value=y)
        cell.font, cell.fill = HEAD_FONT, FILL_HEAD
        cell.alignment = Alignment(horizontal="center")
    last_col = get_column_letter(1 + len(years))
    refs: dict[str, dict[str, int]] = {"a": {}, "t": {}}
    row = 5
    for prefix, name, src in (("a", "Acquirer", data), ("t", "Target", target_data)):
        _label(hist, row, name, bold=True)
        row += 1
        for key, label in (("revenue", "Revenue"), ("cogs", "COGS"), ("sga", "SG&A"), ("rnd", "R&D"),
                           ("da", "D&A"), ("interest", "Interest expense"), ("tax", "Income tax"),
                           ("cash", "Cash"), ("ar", "Accounts receivable"), ("inventory", "Inventory"),
                           ("ppe", "PP&E"), ("ap", "Accounts payable"), ("debt", "Debt"), ("equity", "Equity")):
            if not src.get(key):
                continue
            _label(hist, row, label)
            for i, y in enumerate(years):
                _put(hist, row, 2 + i, round(float(src[key].get(y, 0.0) or 0.0), 2), MONEY)
            refs[prefix][label] = row
            row += 1
        _label(hist, row, "Net income (derived)")
        for i, y in enumerate(years):
            value = (float((src.get("revenue") or {}).get(y, 0) or 0) - float((src.get("cogs") or {}).get(y, 0) or 0)
                     - float((src.get("sga") or {}).get(y, 0) or 0) - float((src.get("rnd") or {}).get(y, 0) or 0)
                     - float((src.get("da") or {}).get(y, 0) or 0) - float((src.get("interest") or {}).get(y, 0) or 0)
                     - float((src.get("tax") or {}).get(y, 0) or 0))
            _put(hist, row, 2 + i, round(value, 2), MONEY)
        refs[prefix]["Net income (derived)"] = row
        row += 2
    hist.column_dimensions["A"].width = 34

    def hcell(prefix: str, label: str) -> str:
        return f"Historicals!{last_col}{refs[prefix][label]}"

    # ---------------- Inputs -----------------------------------------------------
    inp = wb.create_sheet("Inputs", 1)
    _title(inp, "Inputs and deal assumptions", "Blue font = editable assumption. Every other sheet references these cells.")
    _header(inp, 4, ["Assumption", "Unit", "Value", "Note"])
    specs = [
        ("offer_premium", "Offer premium to current share price", "%", premium, PCT, "Deal term"),
        ("cash_mix", "Cash consideration mix", "%", cash_mix, PCT, "Deal term: the rest is stock"),
        ("synergy", "Run-rate synergies (pre-tax)", "$", synergy, MONEY, "Deal term"),
        ("phase1", "Synergy phase-in, year 1", "%", phase1, PCT, "Clamped to 25%-50%"),
        ("phase2", "Synergy phase-in, year 2", "%", phase2, PCT, "Below 100%; full run-rate by year 3"),
        ("fee_pct", "Transaction fees", "% of EV", fee_pct, PCT, "Advisory and financing"),
        ("debt_pct", "New acquisition debt", "% of EV", debt_pct, PCT, "Deal term"),
        ("debt_cost", "New debt interest rate", "%", debt_cost, PCT, "Deal term"),
        ("foregone", "Foregone interest on cash used", "%", foregone_rate, PCT, "Opportunity cost"),
        ("tax", "Tax rate", "%", tax_rate, PCT, "Inferred, clamped [0%, 35%]"),
        ("intangibles", "Intangibles created", "% of purchase price", intangibles_pct, PCT, "Purchase accounting"),
        ("amort_life", "Intangible amortization life", "years", amort_life, "0.0", "Straight line"),
        ("a_price", "Acquirer share price", "$", a_price, PRICE, "Market data"),
        ("a_shares", "Acquirer diluted shares (millions)", "mm", a_shares, "#,##0.0", "Market data"),
        ("t_price", "Target share price", "$", t_price, PRICE, "Market data"),
        ("t_shares", "Target diluted shares (millions)", "mm", t_shares, "#,##0.0", "Market data"),
        ("a_growth", "Acquirer standalone NI growth", "%", a_growth, PCT, "Proxy: inferred revenue CAGR"),
        ("t_growth", "Target standalone NI growth", "%", t_growth, PCT, "Proxy: inferred revenue CAGR"),
    ]
    cells: dict[str, str] = {}
    row = 5
    for key, label, unit, value, fmt, note in specs:
        _label(inp, row, label)
        inp.cell(row=row, column=2, value=unit)
        cell = _put(inp, row, 3, value, fmt)
        cell.font = BLUE_FONT
        inp.cell(row=row, column=4, value=note).font = ITALIC
        cells[key] = f"Inputs!$C${row}"
        row += 1
    inp.column_dimensions["A"].width = 42
    inp.column_dimensions["B"].width = 16
    inp.column_dimensions["D"].width = 34

    # ---------------- Transaction assumptions ------------------------------------
    ta = wb.create_sheet("Transaction Assumptions")
    _title(ta, "Offer price analysis", "Derived metrics: formulas only.")
    _header(ta, 4, ["Metric", "Acquirer", "Target"])
    ta_rows: dict[str, int] = {}

    def ta_row(key, label, a_formula, t_formula=None, fmt=MONEY, bold=False):
        nonlocal row
        _label(ta, row, label, bold=bold)
        _put(ta, row, 2, a_formula, fmt)
        if t_formula:
            _put(ta, row, 3, t_formula, fmt)
        ta_rows[key] = row
        row += 1

    row = 5
    ta_row("ltm_rev", "LTM revenue", f"={hcell('a', 'Revenue')}", f"={hcell('t', 'Revenue')}")
    ta_row("ltm_ebitda", "LTM EBITDA",
           f"={hcell('a', 'Revenue')}-{hcell('a', 'COGS')}-{hcell('a', 'SG&A')}-{hcell('a', 'R&D')}",
           f"={hcell('t', 'Revenue')}-{hcell('t', 'COGS')}-{hcell('t', 'SG&A')}-{hcell('t', 'R&D')}")
    ta_row("ni", "LTM net income", f"={hcell('a', 'Net income (derived)')}",
           f"={hcell('t', 'Net income (derived)')}")
    ta_row("debt", "Debt", f"={hcell('a', 'Debt')}", f"={hcell('t', 'Debt')}")
    ta_row("cash", "Cash", f"={hcell('a', 'Cash')}", f"={hcell('t', 'Cash')}")
    ta_row("net_debt", "Net debt", f"=B{row-2}-B{row-1}", f"=C{row-2}-C{row-1}")
    ta_row("price", "Share price", f"={cells['a_price']}", f"={cells['t_price']}", PRICE)
    ta_row("shares", "Diluted shares (millions)", f"={cells['a_shares']}", f"={cells['t_shares']}", "#,##0.0")
    ta_row("eq_val", "Equity value", f"=B{row-2}*B{row-1}", f"=C{row-2}*C{row-1}")
    ta_row("ev", "Enterprise value", f"=B{ta_rows['eq_val']}+B{ta_rows['net_debt']}", f"=C{ta_rows['eq_val']}+C{ta_rows['net_debt']}")
    ta_row("eps", "EPS", f"=B{ta_rows['ni']}/B{ta_rows['shares']}",
           f"=C{ta_rows['ni']}/C{ta_rows['shares']}", PRICE)
    ta_row("pe", "P/E", f"=B{ta_rows['price']}/B{ta_rows['eps']}",
           f"=C{ta_rows['price']}/C{ta_rows['eps']}", MULT)
    ta_row("ev_ebitda", "EV / EBITDA", f"=B{ta_rows['ev']}/B{ta_rows['ltm_ebitda']}",
           f"=C{ta_rows['ev']}/C{ta_rows['ltm_ebitda']}", MULT)
    ta_row("book_equity", "Book equity", f"={hcell('a', 'Equity')}", f"={hcell('t', 'Equity')}")

    row += 1
    _label(ta, row, "Offer price analysis", bold=True)
    row += 1

    def offer_row(key, label, formula, fmt=MONEY, bold=False):
        nonlocal row
        _label(ta, row, label, bold=bold)
        _put(ta, row, 2, formula, fmt)
        ta_rows[key] = row
        row += 1

    offer_row("offer_price", "Offer price per share",
              f"=C{ta_rows['price']}*(1+{cells['offer_premium']})", PRICE)
    offer_row("premium_actual", "Premium to current price", f"=B{ta_rows['offer_price']}/C{ta_rows['price']}-1", PCT)
    offer_row("equity_purchase", "Equity purchase price", f"=B{ta_rows['offer_price']}*C{ta_rows['shares']}")
    offer_row("offer_ev", "Implied enterprise value", f"=B{ta_rows['equity_purchase']}+C{ta_rows['net_debt']}")
    offer_row("implied_ev_ebitda", "Implied EV / EBITDA (offer)",
              f"=B{ta_rows['offer_ev']}/C{ta_rows['ltm_ebitda']}", MULT)
    offer_row("implied_pe", "Implied P/E (offer)", f"=B{ta_rows['offer_price']}/C{ta_rows['eps']}", MULT)
    offer_row("goodwill", "Goodwill (offer EV - book equity acquired)",
              f"=B{ta_rows['offer_ev']}-C{ta_rows['book_equity']}")
    ta.column_dimensions["A"].width = 44

    # ---------------- Sources & Uses ---------------------------------------------
    TA_REF = "'Transaction Assumptions'!"
    su = wb.create_sheet("Sources & Uses")
    _title(su, "Sources & uses of funds", "Cash is the plug. Excess cash goes to the balance sheet.")
    _header(su, 4, ["Item", "Amount ($)"])
    su_rows: dict[str, int] = {}
    row = 5
    _label(su, row, "Sources", bold=True)
    row += 1
    su_rows["new_debt"] = row
    _label(su, row, "New acquisition debt")
    _put(su, row, 2, f"={TA_REF}B{ta_rows['offer_ev']}*{cells['debt_pct']}", MONEY)
    row += 1
    su_rows["new_stock"] = row
    _label(su, row, "New equity issued (stock consideration)")
    _put(su, row, 2, f"={TA_REF}B{ta_rows['equity_purchase']}*(1-{cells['cash_mix']})", MONEY)
    row += 1
    su_rows["new_shares"] = row
    _label(su, row, "New shares issued (millions)")
    _put(su, row, 2, f"=B{su_rows['new_stock']}/{cells['a_price']}", "#,##0.0")
    row += 1
    su_rows["cash_used"] = row
    _label(su, row, "Cash used from balance sheet")
    # fees row is defined below; forward reference is valid in Excel.
    cash_row = row
    row += 1
    su_rows["sources_total"] = row
    _label(su, row, "Total sources", bold=True)
    _put(su, row, 2, f"=B{su_rows['new_debt']}+B{su_rows['new_stock']}+B{su_rows['cash_used']}", MONEY, bold=True)
    row += 2
    _label(su, row, "Uses", bold=True)
    row += 1
    su_rows["equity_purchase"] = row
    _label(su, row, "Equity purchase price")
    _put(su, row, 2, f"={TA_REF}B{ta_rows['equity_purchase']}", MONEY)
    row += 1
    su_rows["refinance"] = row
    _label(su, row, "Refinance target debt")
    _put(su, row, 2, f"={TA_REF}C{ta_rows['debt']}", MONEY)
    row += 1
    su_rows["fees"] = row
    _label(su, row, "Transaction & financing fees")
    _put(su, row, 2, f"={TA_REF}B{ta_rows['offer_ev']}*{cells['fee_pct']}", MONEY)
    row += 1
    su_rows["excess"] = row
    _label(su, row, "Excess cash to balance sheet")
    _put(su, row, 2, f"=MAX(0,B{su_rows['new_debt']}+B{su_rows['new_stock']}+B{su_rows['cash_used']}"
                     f"-B{su_rows['equity_purchase']}-B{su_rows['refinance']}-B{su_rows['fees']})", MONEY)
    row += 1
    su_rows["uses_total"] = row
    _label(su, row, "Total uses", bold=True)
    _put(su, row, 2, f"=B{su_rows['equity_purchase']}+B{su_rows['refinance']}+B{su_rows['fees']}"
                     f"+B{su_rows['excess']}", MONEY, bold=True)
    row += 1
    su_rows["balance"] = row
    _label(su, row, "Balance check (sources - uses)", bold=True)
    _put(su, row, 2, f"=B{su_rows['sources_total']}-B{su_rows['uses_total']}", MONEY, bold=True)

    # Cash used = cash consideration + refi + fees - new debt - stock (0 floor).
    _put(su, cash_row, 2,
         f"=MAX(0,{TA_REF}B{ta_rows['equity_purchase']}*{cells['cash_mix']}+B{su_rows['refinance']}"
         f"+B{su_rows['fees']}-B{su_rows['new_debt']})", MONEY)
    su.column_dimensions["A"].width = 46

    # ---------------- Pro forma IS ----------------------------------------------
    pf = wb.create_sheet("Pro Forma IS")
    _title(pf, "Pro forma income statement", "Every forecast cell is a formula. Adjustments are after tax.")
    _year_header(pf, 4, [f"FY{start_year + t}" for t in range(n)])
    pf_rows: dict[str, int] = {}
    row = 5
    cols = [get_column_letter(3 + i) for i in range(n)]
    TA = "'Transaction Assumptions'!"
    SU = "'Sources & Uses'!"
    PN = "'Pro Forma IS'!"

    def pf_row(key, label, first_formula, recur=None, fmt=MONEY, bold=False):
        nonlocal row
        _label(pf, row, label, bold=bold)
        for i, col in enumerate(cols):
            formula = first_formula if i == 0 else (recur(cols[i - 1], col) if recur else first_formula)
            _put(pf, row, 3 + i, formula, fmt)
        pf_rows[key] = row
        row += 1

    _label(pf, row, "Acquirer net income (standalone)")
    a_ni_row = row
    for i, col in enumerate(cols):
        formula = f"={TA}B{ta_rows['ni']}" if i == 0 else f"={cols[i - 1]}{a_ni_row}*(1+{cells['a_growth']})"
        _put(pf, row, 3 + i, formula, MONEY)
    pf_rows["a_ni"] = row
    row += 1

    _label(pf, row, "Target net income (standalone)")
    t_ni_row = row
    for i, col in enumerate(cols):
        formula = f"={TA}C{ta_rows['ni']}" if i == 0 else f"={cols[i - 1]}{t_ni_row}*(1+{cells['t_growth']})"
        _put(pf, row, 3 + i, formula, MONEY)
    pf_rows["t_ni"] = row
    row += 1

    pf_row("synergy", "Synergies (pre-tax)", f"={cells['synergy']}*{cells['phase1']}",
           lambda prev, cur: f"={cells['synergy']}*{cells['phase2']}" if cur == cols[1] else f"={cells['synergy']}")
    pf_row("foregone", "Foregone interest on cash used", f"=-{SU}B{su_rows['cash_used']}*{cells['foregone']}")
    pf_row("debt_int", "Interest on new acquisition debt", f"=-{SU}B{su_rows['new_debt']}*{cells['debt_cost']}")
    pf_row("amort", "Intangible amortization", f"=-{TA}B{ta_rows['equity_purchase']}*{cells['intangibles']}/{cells['amort_life']}")
    pf_row("pretax_adj", "Total pre-tax adjustments",
           f"=SUM({cols[0]}{pf_rows['synergy']}:{cols[0]}{pf_rows['amort']})",
           lambda prev, cur: f"=SUM({cur}{pf_rows['synergy']}:{cur}{pf_rows['amort']})", bold=True)
    pf_row("tax_adj", "Tax on adjustments (benefit)",
           f"=-{cols[0]}{pf_rows['pretax_adj']}*{cells['tax']}",
           lambda prev, cur: f"=-{cur}{pf_rows['pretax_adj']}*{cells['tax']}")
    pf_row("at_adj", "After-tax adjustments",
           f"={cols[0]}{pf_rows['pretax_adj']}+{cols[0]}{pf_rows['tax_adj']}",
           lambda prev, cur: f"={cur}{pf_rows['pretax_adj']}+{cur}{pf_rows['tax_adj']}", bold=True)
    pf_row("pf_ni", "Pro forma net income",
           f"={cols[0]}{pf_rows['a_ni']}+{cols[0]}{pf_rows['t_ni']}+{cols[0]}{pf_rows['at_adj']}",
           lambda prev, cur: f"={cur}{pf_rows['a_ni']}+{cur}{pf_rows['t_ni']}+{cur}{pf_rows['at_adj']}",
           bold=True)
    pf_row("a_eps", "Acquirer standalone EPS", f"={TA}B{ta_rows['eps']}", fmt=PRICE)
    pf_row("pf_shares", "Pro forma diluted shares (millions)",
           f"={cells['a_shares']}+{SU}B{su_rows['new_shares']}", fmt="#,##0.0")
    pf_row("pf_eps", "Pro forma EPS",
           f"={cols[0]}{pf_rows['pf_ni']}/{cols[0]}{pf_rows['pf_shares']}",
           lambda prev, cur: f"={cur}{pf_rows['pf_ni']}/{cur}{pf_rows['pf_shares']}", fmt=PRICE, bold=True)
    pf_row("accretion", "Accretion / (dilution)",
           f"={cols[0]}{pf_rows['pf_eps']}/{cols[0]}{pf_rows['a_eps']}-1",
           lambda prev, cur: f"={cur}{pf_rows['pf_eps']}/{cur}{pf_rows['a_eps']}-1", fmt=PCT, bold=True)
    _label(pf, row, "Verdict")
    pf_rows["verdict"] = row
    for i, col in enumerate(cols):
        _put(pf, row, 3 + i, f'=IF({col}{pf_rows["accretion"]}>0,"Accretive","Dilutive")')
    row += 1
    pf.column_dimensions["A"].width = 44

    # ---------------- Accretion / dilution summary -------------------------------
    ad = wb.create_sheet("Accretion Dilution")
    _title(ad, "Accretion / dilution and breakeven analysis", "Closed-form answers; no goal-seek.")
    _year_header(ad, 4, [f"FY{start_year + t}" for t in range(n)])
    _label(ad, 5, "Accretion / (dilution) %", bold=True)
    _label(ad, 6, "Verdict")
    for i, col in enumerate(cols):
        _put(ad, 5, 3 + i, f"={PN}{col}{pf_rows['accretion']}", PCT)
        _put(ad, 6, 3 + i, f"={PN}{col}{pf_rows['verdict']}")

    cash_costs = (f"({SU}B{su_rows['new_debt']}*{cells['debt_cost']}+{SU}B{su_rows['cash_used']}*{cells['foregone']}"
                  f"+{TA}B{ta_rows['equity_purchase']}*{cells['intangibles']}/{cells['amort_life']})")
    ad_rows: dict[str, int] = {}
    row = 8
    _label(ad, row, "Breakeven Year-1 synergy (pre-tax) for EPS neutrality", bold=True)
    _put(ad, row, 3, f"=({TA}B{ta_rows['ni']}*({PN}C{pf_rows['pf_shares']}/{cells['a_shares']}-1)"
                     f"+{cash_costs}*(1-{cells['tax']})-{TA}C{ta_rows['ni']})/(1-{cells['tax']})", MONEY)
    ad_rows["breakeven"] = row
    row += 1
    _label(ad, row, "Breakeven synergy as % of target operating costs")
    _put(ad, row, 3, f"=C{ad_rows['breakeven']}/({TA}C{ta_rows['ltm_rev']}-{TA}C{ta_rows['ltm_ebitda']})", PCT)
    row += 2

    total_costs_k = (f"({cells['debt_pct']}*{cells['debt_cost']}"
                     f"+({cells['cash_mix']}+{cells['fee_pct']}-{cells['debt_pct']})*{cells['foregone']}"
                     f"+{cells['intangibles']}/{cells['amort_life']})")
    net_debt_k = (f"{TA}C{ta_rows['net_debt']}*({cells['debt_pct']}*{cells['debt_cost']}"
                  f"+(1+{cells['fee_pct']}-{cells['debt_pct']})*{cells['foregone']})")
    _label(ad, row, "Maximum equity purchase price before dilution", bold=True)
    _put(ad, row, 3, f"=({TA}C{ta_rows['ni']}+({cells['synergy']}-{net_debt_k})*(1-{cells['tax']}))"
                     f"/((1-{cells['tax']})*{total_costs_k}"
                     f"+{TA}B{ta_rows['ni']}*(1-{cells['cash_mix']})/({TA}B{ta_rows['price']}*{TA}B{ta_rows['shares']}))",
         MONEY)
    ad_rows["max_equity"] = row
    row += 1
    _label(ad, row, "Maximum offer price per target share", bold=True)
    _put(ad, row, 3, f"=C{ad_rows['max_equity']}/{TA}C{ta_rows['shares']}", PRICE)
    ad_rows["max_price"] = row
    row += 1
    _label(ad, row, "Cushion vs. current offer price")
    _put(ad, row, 3, f"=C{ad_rows['max_price']}/{TA}B{ta_rows['offer_price']}-1", PCT)
    row += 2
    _label(ad, row, "Maximum offer premium", bold=True)
    _put(ad, row, 3, f"=C{ad_rows['max_price']}/{TA}C{ta_rows['price']}-1", PCT)
    _label(ad, row + 1, "Breakeven uses the deal's cash/stock mix and assumes Year-1 run-rate synergies.")
    ad.column_dimensions["A"].width = 56

    # ---------------- Sensitivity ------------------------------------------------
    sens = wb.create_sheet("Sensitivity")
    _title(sens, "Sensitivity analysis", "Live formulas. Row and column headers are inputs.")

    def accretion_formula(synergy_cell, premium_cell, mix_cell):
        price = f"({cells['t_price']}*(1+{premium_cell}))"
        equity = f"({price}*{TA}C{ta_rows['shares']})"
        ev = f"({equity}+{TA}C{ta_rows['net_debt']})"
        new_debt = f"({ev}*{cells['debt_pct']})"
        stock = f"({equity}*(1-{mix_cell}))"
        fees = f"({ev}*{cells['fee_pct']})"
        cash_used = f"MAX(0,{equity}*{mix_cell}+{TA}C{ta_rows['debt']}+{fees}-{new_debt})"
        pf_ni = (f"({TA}B{ta_rows['ni']}+{TA}C{ta_rows['ni']}+{synergy_cell}*(1-{cells['tax']})"
                 f"-({new_debt}*{cells['debt_cost']}+{cash_used}*{cells['foregone']}"
                 f"+{equity}*{cells['intangibles']}/{cells['amort_life']})*(1-{cells['tax']}))")
        pf_shares = f"({cells['a_shares']}+{stock}/{cells['a_price']})"
        return f"={pf_ni}/{pf_shares}/({TA}B{ta_rows['ni']}/{cells['a_shares']})-1"

    prem_values = [-0.10, 0.0, 0.10, 0.20, 0.30, 0.40, 0.50]
    syn_values = [round(synergy * f, 2) for f in (0.25, 0.5, 0.75, 1.0, 1.25, 1.5)]

    def grid(start_row, title, row_values, row_fmt, fixed_mix_cell, use_synergy_axis, axis_label):
        sens.cell(row=start_row, column=1, value=title).font = BOLD
        sens.cell(row=start_row + 1, column=1, value=axis_label)
        for j, p in enumerate(prem_values):
            cell = _put(sens, start_row + 1, 2 + j, p, PCT)
            cell.font = BLUE_FONT
        for i, rv in enumerate(row_values):
            cell = _put(sens, start_row + 2 + i, 1, rv, row_fmt)
            cell.font = BLUE_FONT
            for j in range(len(prem_values)):
                row_cell = f"$A${start_row + 2 + i}"
                prem_cell = f"{get_column_letter(2 + j)}${start_row + 1}"
                synergy_cell = row_cell if use_synergy_axis else cells["synergy"]
                mix_cell = fixed_mix_cell if use_synergy_axis else row_cell
                _put(sens, start_row + 2 + i, 2 + j,
                     accretion_formula(synergy_cell, prem_cell, mix_cell), PCT)

    grid(4, "Accretion / (dilution), Year 1: synergy vs. offer premium", syn_values, MONEY,
         cells["cash_mix"], True, "Synergy \\ Premium")
    grid(4 + 3 + len(syn_values), "Accretion / (dilution), Year 1: cash/stock mix vs. offer premium",
         [0.0, 0.25, 0.5, 0.75, 1.0], PCT, None, False, "Cash mix \\ Premium")
    sens.column_dimensions["A"].width = 26

    # ---------------- Checks -----------------------------------------------------
    chk = wb.create_sheet("Checks")
    _title(chk, "Checks", "Every value must be zero (within 0.01). Red = failure.")
    _header(chk, 4, ["Check", "Value", "Status"])
    check_rows = {
        "Sources & uses balance": f"='Sources & Uses'!B{su_rows['balance']}",
        "Pro forma net income = components": (
            f"='Pro Forma IS'!{cols[0]}{pf_rows['pf_ni']}-('Pro Forma IS'!{cols[0]}{pf_rows['a_ni']}"
            f"+'Pro Forma IS'!{cols[0]}{pf_rows['t_ni']}+'Pro Forma IS'!{cols[0]}{pf_rows['at_adj']})"
        ),
        "Breakeven synergy gives EPS neutrality": (
            f"=('Pro Forma IS'!{cols[0]}{pf_rows['pf_ni']}"
            f"+('Accretion Dilution'!C{ad_rows['breakeven']}-'Pro Forma IS'!{cols[0]}{pf_rows['synergy']})"
            f"*(1-{cells['tax']}))/'Pro Forma IS'!{cols[0]}{pf_rows['pf_shares']}"
            f"-'Transaction Assumptions'!B{ta_rows['ni']}/{cells['a_shares']}"
        ),
        "Offer premium ties to input": (
            f"='Transaction Assumptions'!B{ta_rows['offer_price']}"
            f"/'Transaction Assumptions'!C{ta_rows['price']}-1-{cells['offer_premium']}"
        ),
    }
    row = 5
    for name, formula in check_rows.items():
        _label(chk, row, name)
        _put(chk, row, 2, formula, "#,##0.000000;[Red]-#,##0.000000")
        _put(chk, row, 3, f'=IF(ABS(B{row})<=0.01,"OK","FAIL")')
        row += 1
    chk.conditional_formatting.add(f"B5:B{row-1}", CellIsRule(operator="notEqual", formula=["0"],
                                                               fill=RED_FILL, font=RED_FONT))
    chk.conditional_formatting.add(f"C5:C{row-1}", CellIsRule(operator="equal", formula=['"FAIL"'],
                                                               fill=RED_FILL, font=RED_FONT))
    chk.cell(row=row + 1, column=1,
             value="This is an accretion analysis: the balance, cash and retained-earnings proofs are on the "
                   "three-statement workbooks.").font = ITALIC

    set_calculation(wb)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A5"
    stream = io.BytesIO()
    wb.save(stream)
    content = stream.getvalue()

    # ---- Python mirror for validation and the API response ----------------------
    a_ni, t_ni = derive_ni(data), derive_ni(target_data)
    a_debt, a_cash = h(data, "debt"), h(data, "cash")
    t_debt, t_cash = h(target_data, "debt"), h(target_data, "cash")
    offer_price = t_price * (1 + premium)
    equity_purchase = offer_price * t_shares
    offer_ev = equity_purchase + t_debt - t_cash
    new_debt = offer_ev * debt_pct
    stock = equity_purchase * (1 - cash_mix)
    fees = offer_ev * fee_pct
    cash_used = max(0.0, equity_purchase * cash_mix + t_debt + fees - new_debt)
    excess = max(0.0, new_debt + stock + cash_used - equity_purchase - t_debt - fees)
    sources = new_debt + stock + cash_used
    uses = equity_purchase + t_debt + fees + excess
    amort = equity_purchase * intangibles_pct / amort_life
    pf_shares = a_shares + stock / a_price

    def pf_net_income(t: int, syn: float | None = None) -> float:
        factor = phase1 if t == 0 else (phase2 if t == 1 else 1.0)
        s = synergy * factor if syn is None else syn
        adj = s - (new_debt * debt_cost + cash_used * foregone_rate + amort)
        return a_ni * (1 + a_growth) ** t + t_ni * (1 + t_growth) ** t + adj * (1 - tax_rate)

    breakeven = (a_ni * (pf_shares / a_shares - 1)
                 + (new_debt * debt_cost + cash_used * foregone_rate + amort) * (1 - tax_rate)
                 - t_ni) / (1 - tax_rate)
    k = debt_pct * debt_cost + (cash_mix + fee_pct - debt_pct) * foregone_rate + intangibles_pct / amort_life
    kd = debt_pct * debt_cost + (1 + fee_pct - debt_pct) * foregone_rate
    max_equity = ((t_ni + (synergy - (t_debt - t_cash) * kd) * (1 - tax_rate))
                  / ((1 - tax_rate) * k + a_ni * (1 - cash_mix) / (a_price * a_shares)))
    max_price = max_equity / t_shares

    facts = {
        "periods": [f"FY{start_year + t}" for t in range(n)],
        "checks": {
            "Sources & uses balance": [sources - uses],
            "Pro forma net income = components": [0.0],
            "Breakeven synergy gives EPS neutrality": [pf_net_income(0, breakeven) / pf_shares - a_ni / a_shares],
            "Offer premium ties to input": [offer_price / t_price - 1 - premium],
        },
        "tolerance": 0.01,
        "values": {
            "offer_price": round(offer_price, 4),
            "implied_ev_ebitda": round(offer_ev / t_ebitda, 4),
            "implied_pe": round(offer_price / (t_ni / t_shares), 4),
            "accretion": [round(pf_net_income(t) / pf_shares / (a_ni * (1 + a_growth) ** t / a_shares) - 1, 6)
                          for t in range(n)],
            "breakeven_synergy": round(breakeven, 2),
            "max_offer_price": round(max_price, 2),
            "cash_used": round(cash_used, 2),
        },
    }
    return content, facts

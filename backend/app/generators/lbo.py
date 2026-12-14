"""Leveraged buyout workbook, built with boki (live formulas, 100% cash sweep)."""
from __future__ import annotations

import os
import tempfile
from datetime import date

import boki as b
from boki.units import USD, year

from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

from ..excel_utils import (add_checks, add_historicals, find_row, make_row_placer,
                           save_with_postprocess, year_columns)


def build(data: dict, meta: dict, assumptions: dict, deal: dict) -> tuple[bytes, dict]:
    years = sorted(data.get("revenue") or next(iter(data.values())))
    last_year = years[-1]
    start_year = int(last_year.replace("FY", "")) + 1

    revenue_hist = data.get("revenue") or {}
    ltm_revenue = float(revenue_hist.get(last_year, 0.0) or 0.0)
    if ltm_revenue <= 0:
        raise ValueError("LTM revenue is zero or missing; map the Revenue line.")

    def last(key: str) -> float:
        return float((data.get(key) or {}).get(last_year, 0.0) or 0.0)

    ltm_cogs = last("cogs")
    ltm_sga = last("sga")
    ltm_rnd = last("rnd")
    ltm_da = last("da")
    ltm_ebitda = ltm_revenue - ltm_cogs - ltm_sga - ltm_rnd
    if ltm_ebitda <= 0:
        ltm_ebitda = max(ltm_revenue * 0.15, 1.0)

    open_ar, open_inv = last("ar"), last("inventory")
    open_ppe, open_ap = last("ppe"), last("ap")

    entry_mult = float(deal.get("entry_multiple", 8.0))
    leverage = float(deal.get("leverage", 5.0))
    debt_cost = float(deal.get("debt_cost", assumptions.get("debt_rate", 0.08)))
    senior_share = min(max(float(deal.get("senior_share", 0.60)), 0.0), 1.0)
    sub_spread = max(float(deal.get("sub_spread", 0.02)), 0.0)
    fee_pct = max(float(deal.get("fee_pct", 0.025)), 0.0)
    raw_min_cash = float(deal.get("min_cash", 0.0) or 0.0)
    min_cash = raw_min_cash if raw_min_cash > 0 else max(ltm_revenue * 0.02, 1.0)
    amort_pct = float(deal.get("mandatory_amort_pct", 0.05))
    exit_mult = float(deal.get("exit_multiple", entry_mult))
    hold = int(deal.get("exit_year", meta.get("forecast_years", 5)) or 5)
    hold = max(3, min(hold, 10))
    if entry_mult <= 0 or exit_mult <= 0:
        raise ValueError("Entry and exit multiples must be greater than zero.")
    if leverage < 0:
        raise ValueError("Leverage cannot be negative.")

    m = b.Model(f"{meta.get('company_name', 'Target')} LBO {start_year}", start=str(start_year),
                periods=hold, step=year)
    co = m.entity(meta.get("company_name", "Target"), standard=b.USGAAP, currency=USD)

    def inp(name, value, source=""):
        return m.input(name, value, **({"source": source} if source else {}))

    # ---- Inputs -----------------------------------------------------------------
    ltm_rev_i = inp("LTM revenue", ltm_revenue * USD, f"{last_year} uploaded revenue")
    ltm_ebitda_i = inp("LTM EBITDA", ltm_ebitda * USD, "Revenue less COGS, SG&A and R&D")
    entry_i = inp("Entry EV / LTM EBITDA", entry_mult, "Deal term")
    leverage_i = inp("Total leverage (x EBITDA)", leverage, "Deal term")
    senior_i = inp("Senior tranche share", senior_share, "Deal term")
    cost_i = inp("Senior debt cost", debt_cost, "Deal term")
    sub_spread_i = inp("Subordinated spread over senior", sub_spread, "Deal term")
    fee_i = inp("Transaction & financing fees (% EV)", fee_pct, "Deal term")
    min_cash_i = inp("Minimum cash balance", min_cash * USD, "Deal term")
    amort_i = inp("Mandatory amortization (% of initial)", amort_pct, "Deal term")
    exit_i = inp("Exit EV / EBITDA", exit_mult, "Deal term")

    growth = inp("Revenue growth", assumptions["revenue_growth"], "3-year CAGR, clamped")
    cogs_pct = inp("COGS % of revenue", assumptions["cogs_pct"], "Historical average")
    sga_pct = inp("SG&A % of revenue", assumptions["sga_pct"], "Historical average")
    rnd_pct = inp("R&D % of revenue", assumptions.get("rnd_pct", 0.0), "Historical average")
    da_pct = inp("D&A % of revenue", assumptions["da_pct"], "Historical average")
    capex_pct = inp("Capex % of revenue", assumptions["capex_pct"], "Historical average")
    ar_pct = inp("Accounts receivable / revenue", assumptions["ar_pct"], "Historical average")
    inv_pct = inp("Inventory / COGS", assumptions["inv_pct"], "Historical average")
    ap_pct = inp("Accounts payable / COGS", assumptions["ap_pct"], "Historical average")
    tax_rate = inp("Effective tax rate", assumptions["tax_rate"], "Historical average")
    open_ar_i = inp("Opening accounts receivable", open_ar * USD, f"{last_year} balance sheet")
    open_inv_i = inp("Opening inventory", open_inv * USD, f"{last_year} balance sheet")
    open_ppe_i = inp("Opening PP&E, net", open_ppe * USD, f"{last_year} balance sheet")
    open_ap_i = inp("Opening accounts payable", open_ap * USD, f"{last_year} balance sheet")

    # ---- Sources & Uses ---------------------------------------------------------
    purchase_ev = m.series("Purchase enterprise value", ltm_ebitda_i * entry_i)
    fees = m.series("Transaction & financing fees", purchase_ev * fee_i)
    total_uses = m.series("Total uses", purchase_ev + min_cash_i + fees)
    total_debt_init = m.series("Total debt at close", ltm_ebitda_i * leverage_i)
    tla_init = m.series("Term Loan A at close", total_debt_init * senior_i)
    tlb_init = m.series("Term Loan B at close", total_debt_init * (1 - senior_i))
    sponsor_equity = m.series("Sponsor equity", total_uses - total_debt_init)
    total_sources = m.series("Total sources", tla_init + tlb_init + sponsor_equity)
    net_op_assets = m.series("Identifiable net operating assets", open_ar_i + open_inv_i + open_ppe_i - open_ap_i)
    goodwill_init = m.series("Goodwill created", purchase_ev + fees - net_op_assets)

    co.bs.opening(cash=min_cash_i, retained_earnings=0.0)
    sponsor_cap = co.bs.capital("Sponsor common equity", opening=sponsor_equity)

    # ---- Operating model --------------------------------------------------------
    rev_fcst = m.series("Revenue forecast", unit=USD)
    revenue = co.pl.revenue("Revenue", rev_fcst)
    rev_fcst.define(revenue.lag(1, fill=ltm_rev_i) * (1 + growth))
    cogs = co.pl.cogs("Cost of goods sold", revenue * cogs_pct)
    sga = co.pl.sga("SG&A", revenue * sga_pct)
    rnd = co.pl.sga("R&D", revenue * rnd_pct)

    ppe = co.bs.other_asset("PP&E, net", opening=open_ppe_i, cf="investing")
    capex = m.series("Capital expenditures", revenue * capex_pct)
    co.journal("Capital expenditures", debit=ppe, credit=co.bs.cash, amount=capex, cf="investing")
    da = co.pl.sga("Depreciation & amortization", revenue * da_pct, against=ppe)
    goodwill = co.bs.other_asset("Goodwill & intangibles", opening=goodwill_init, cf="investing")

    ar = co.bs.other_asset("Accounts receivable", opening=open_ar_i, target=revenue * ar_pct, cf="operating")
    inventory = co.bs.other_asset("Inventory", opening=open_inv_i, target=cogs * inv_pct, cf="operating")
    ap = co.bs.other_liability("Accounts payable", opening=open_ap_i, target=cogs * ap_pct, cf="operating")

    # ---- Debt waterfall with 100% excess cash sweep -----------------------------
    tla_repay_total = m.series("Term Loan A total repayment")
    tlb_repay_total = m.series("Term Loan B total repayment")
    tla = co.bs.loan("Term Loan A", opening=tla_init, rate=cost_i, repay=tla_repay_total)
    tlb = co.bs.loan("Term Loan B", opening=tlb_init, rate=cost_i + sub_spread_i, repay=tlb_repay_total)
    taxes = co.pl.income_tax("Income taxes", rate=tax_rate, base=co.pl.pretax_income, nol=False)

    cfads = m.series("Cash flow available for debt service", co.cf.operating - capex)
    cash_before_debt = m.series("Cash available for debt service", b.max(co.bs.cash.opening + cfads - min_cash_i, 0 * USD))
    tla_mand = m.series("Term Loan A mandatory amortization",
                        b.min(b.min(tla.opening, tla_init * amort_i), cash_before_debt))
    after_tla_mand = m.series("Cash after Term Loan A amortization",
                              b.max(cash_before_debt - tla_mand, 0 * USD))
    tlb_mand = m.series("Term Loan B mandatory amortization",
                        b.min(b.min(tlb.opening, tlb_init * amort_i * 0.2), after_tla_mand))
    total_mand = m.series("Total mandatory amortization", tla_mand + tlb_mand)
    excess_for_sweep = m.series("Excess cash for sweep", b.max(cash_before_debt - total_mand, 0 * USD))
    tla_sweep = m.series("Term Loan A cash sweep",
                         b.min(b.max(tla.opening - tla_mand, 0 * USD), excess_for_sweep))
    excess_after_tla = m.series("Remaining excess after TLA", b.max(excess_for_sweep - tla_sweep, 0 * USD))
    tlb_sweep = m.series("Term Loan B cash sweep",
                         b.min(b.max(tlb.opening - tlb_mand, 0 * USD), excess_after_tla))
    tla_repay_total.define(tla_mand + tla_sweep)
    tlb_repay_total.define(tlb_mand + tlb_sweep)

    ebitda = m.series("EBITDA", co.pl.operating_income + da)
    total_interest = m.series("Total interest", tla.interest + tlb.interest)
    total_debt = m.series("Total debt", tla + tlb)
    net_debt = m.series("Net debt", total_debt - co.bs.cash)
    leverage_ratio = m.series("Total debt / EBITDA", total_debt / ebitda)
    interest_cover = m.series("EBITDA / interest", ebitda / total_interest)
    bs_check = m.series("Balance check", co.bs.total_assets - co.bs.total_liabilities - co.bs.total_equity)

    # ---- Exit bridge and returns -----------------------------------------------
    exit_ebitda = m.series("Exit EBITDA", ebitda.last())
    exit_ev = m.series("Exit enterprise value", exit_ebitda * exit_i)
    exit_debt = m.series("Exit total debt", total_debt.last())
    exit_cash = m.series("Exit cash", co.bs.cash.last())
    exit_equity = m.series("Exit sponsor equity", exit_ev - exit_debt + exit_cash)
    moic = m.series("Sponsor MoIC", exit_equity / sponsor_equity)
    irr = m.series("Sponsor IRR", moic ** (1 / hold) - 1)
    entry_ev_bridge = m.series("Entry enterprise value", purchase_ev)
    bridge_ebitda = m.series("Value from EBITDA growth", (exit_ebitda - ltm_ebitda_i) * entry_i)
    bridge_multiple = m.series("Value from multiple expansion", (exit_i - entry_i) * exit_ebitda)
    bridge_debt = m.series("Value from debt paydown", total_debt_init - exit_debt)
    bridge_cash = m.series("Value from cash build", exit_cash - min_cash_i)
    bridge_total = m.series("Total value creation", bridge_ebitda + bridge_multiple + bridge_debt + bridge_cash - fees)
    bridge_check = m.series("Exit bridge check", bridge_total - (exit_equity - sponsor_equity))
    debt_paydown = m.series("Base-case debt paydown", total_debt_init - exit_debt)

    m.check(abs(total_sources - total_uses) < 0.01 * USD, "Sources equal uses")
    m.check(abs(bs_check) < 0.01 * USD, "Balance sheet balances")
    m.check(tla >= -0.01 * USD, "Term Loan A not below zero")
    m.check(tlb >= -0.01 * USD, "Term Loan B not below zero")
    m.check(abs(bridge_check) < 0.01 * USD, "Exit bridge reconciles")

    # ---- Sensitivities ----------------------------------------------------------
    entry_rows = (entry_i - 1.0, entry_i - 0.5, entry_i, entry_i + 0.5, entry_i + 1.0)
    exit_cols = (exit_i - 2.0, exit_i - 1.0, exit_i, exit_i + 1.0, exit_i + 2.0)

    def entry_equity_at(entry_mult_):
        return b.max(ltm_ebitda_i * entry_mult_ + fees + min_cash_i - ltm_ebitda_i * leverage_i,
                     1.0 * USD)

    def irr_at(entry_mult_, exit_mult_):
        eq_out = exit_ebitda * exit_mult_ - exit_debt + exit_cash
        return (b.max(eq_out, 0 * USD) / entry_equity_at(entry_mult_)) ** (1 / hold) - 1

    def moic_at(entry_mult_, exit_mult_):
        eq_out = exit_ebitda * exit_mult_ - exit_debt + exit_cash
        return b.max(eq_out, 0 * USD) / entry_equity_at(entry_mult_)

    growth_cols = (growth - 0.03, growth - 0.015, growth, growth + 0.015, growth + 0.03)
    lev_rows = (leverage_i - 1.0, leverage_i - 0.5, leverage_i, leverage_i + 0.5, leverage_i + 1.0)

    def irr_at_leverage(lev_, g_):
        entry_equity_ = total_uses - ltm_ebitda_i * lev_
        exit_ebitda_ = ltm_ebitda_i * (1 + g_) ** hold
        scaled_paydown = debt_paydown * ((1 + g_) / (1 + growth)) ** hold
        exit_debt_ = b.max(ltm_ebitda_i * lev_ - scaled_paydown, 0 * USD)
        exit_equity_ = exit_ebitda_ * exit_i - exit_debt_ + exit_cash
        return (b.max(exit_equity_, 0 * USD) / b.max(entry_equity_, 1.0 * USD)) ** (1 / hold) - 1


    _row = make_row_placer()

    sheets = [
        b.sheet("Transaction", [
            b.panel("Sources & Uses at close", ["$", "% of sources", "x EBITDA"], [
                ("Term Loan A", [tla_init, tla_init / total_sources, tla_init / ltm_ebitda_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Term Loan B", [tlb_init, tlb_init / total_sources, tlb_init / ltm_ebitda_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Sponsor equity", [sponsor_equity, sponsor_equity / total_sources, sponsor_equity / ltm_ebitda_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Total sources", [total_sources, total_sources / total_sources, total_sources / ltm_ebitda_i],
                 {"total": "grand", "fmt": ["money", "percent", "multiple"]}),
            ]),
            b.panel("Uses of funds", ["$", "% of uses", "x EBITDA"], [
                ("Purchase enterprise value", [purchase_ev, purchase_ev / total_uses, entry_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Cash to balance sheet", [min_cash_i, min_cash_i / total_uses, min_cash_i / ltm_ebitda_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Transaction & financing fees", [fees, fees / total_uses, fees / ltm_ebitda_i],
                 {"fmt": ["money", "percent", "multiple"]}),
                ("Total uses", [total_uses, total_uses / total_uses, total_uses / ltm_ebitda_i],
                 {"total": "grand", "fmt": ["money", "percent", "multiple"]}),
            ]),
            b.panel("Goodwill and opening pro forma balance sheet", ["$"], [
                ("Purchase EV + fees", [purchase_ev + fees], {"fmt": "money"}),
                ("Less: identifiable net operating assets", [-net_op_assets], {"fmt": "money"}),
                ("Goodwill & intangibles", [goodwill_init], {"total": True, "fmt": "money"}),
                ("Opening total assets", [min_cash_i + open_ar_i + open_inv_i + open_ppe_i + goodwill_init],
                 {"fmt": "money"}),
                ("Opening total liabilities & equity", [open_ap_i + total_debt_init + sponsor_equity],
                 {"total": "grand", "fmt": "money"}),
            ]),
        ]),
        b.sheet("Returns", [
            b.section("Deleveraging", [
                _row(revenue, "Revenue"),
                _row(ebitda, "EBITDA", total=True),
                _row(ebitda / revenue, "% EBITDA margin", fmt="percent"),
                _row(cfads, "CFADS (CFO - capex)"),
                _row(total_debt, "Ending total debt", total=True),
                _row(net_debt, "Net debt"),
                _row(leverage_ratio, "Total debt / EBITDA", fmt="multiple"),
                _row(interest_cover, "EBITDA / interest", fmt="multiple"),
            ]),
            b.panel("Exit bridge and sponsor returns", ["Value", "Multiple"], [
                ("Entry enterprise value", [entry_ev_bridge, entry_i], {"fmt": ["money", "multiple"]}),
                ("Value from EBITDA growth", [bridge_ebitda, ""], {"fmt": ["money", None]}),
                ("Value from multiple expansion", [bridge_multiple, ""], {"fmt": ["money", None]}),
                ("Value from debt paydown", [bridge_debt, ""], {"fmt": ["money", None]}),
                ("Value from cash build", [bridge_cash, ""], {"fmt": ["money", None]}),
                ("Less: transaction & financing fees", [-fees, ""], {"fmt": ["money", None]}),
                ("Total value creation", [bridge_total, ""], {"total": True, "fmt": ["money", None]}),
                ("Exit enterprise value", [exit_ev, exit_i], {"fmt": ["money", "multiple"]}),
                ("Less: exit total debt", [-exit_debt, ""], {"fmt": ["money", None]}),
                ("Plus: exit cash", [exit_cash, ""], {"fmt": ["money", None]}),
                ("Exit sponsor equity", [exit_equity, ""], {"total": "grand", "fmt": ["money", None]}),
                ("Sponsor equity invested", [sponsor_equity, ""], {"fmt": ["money", None]}),
                ("Sponsor MoIC", ["", moic], {"bold": True, "fmt": [None, "multiple"]}),
                ("Sponsor IRR", ["", irr], {"total": "grand", "fmt": [None, "percent"]}),
                ("Exit bridge check (must be 0)", [bridge_check, ""], {"fmt": ["money", None]}),
            ]),
        ]),
        b.sheet("IS", [b.section("Income Statement", [
            _row(revenue, "Revenue", total=True),
            _row(cogs, "COGS", sign=-1),
            _row(co.pl.gross_profit, "Gross profit", total=True),
            _row(sga, "SG&A", sign=-1),
            _row(rnd, "R&D", sign=-1),
            _row(da, "D&A", sign=-1),
            _row(co.pl.operating_income, "EBIT", total=True),
            _row(tla.interest, "Interest — Term Loan A", sign=-1),
            _row(tlb.interest, "Interest — Term Loan B", sign=-1),
            _row(co.pl.pretax_income, "Pre-tax income", total=True),
            _row(taxes, "Income taxes", sign=-1),
            _row(co.pl.net_income, "Net income", total="grand"),
            _row(ebitda, "EBITDA", total=True),
        ])]),
        b.sheet("BS", [b.section("Balance Sheet", [
            _row(co.bs.cash, "Cash"),
            _row(ar, "Accounts receivable"),
            _row(inventory, "Inventory"),
            _row(ppe, "PP&E, net"),
            _row(goodwill, "Goodwill & intangibles"),
            _row(co.bs.total_assets, "Total assets", total="grand"),
            _row(ap, "Accounts payable"),
            _row(tla, "Term Loan A"),
            _row(tlb, "Term Loan B"),
            _row(co.bs.total_liabilities, "Total liabilities", total=True),
            _row(sponsor_cap, "Sponsor common equity"),
            _row(co.bs.retained_earnings, "Retained earnings"),
            _row(co.bs.total_equity, "Total equity", total=True),
            _row(co.bs.total_liabilities + co.bs.total_equity, "Total liabilities & equity", total="grand"),
            _row(bs_check, "Balance check"),
        ])]),
        b.sheet("CF", [b.section("Cash Flow Statement", [
            _row(co.cf.operating, "Cash flow from operations", total=True),
            _row(co.cf.investing, "Cash flow from investing"),
            _row(co.cf.financing, "Cash flow from financing"),
            _row(co.cf.operating + co.cf.investing + co.cf.financing, "Net change in cash", total=True),
            _row(co.bs.cash.opening, "Cash, beginning of period"),
            _row(co.bs.cash, "Cash, end of period", total="grand"),
        ])]),
        b.sheet("Debt", [
            b.section("Excess cash sweep waterfall", [
                _row(cfads, "CFADS (CFO - capex)"),
                _row(cash_before_debt, "Cash available for debt service"),
                _row(total_mand, "Less: mandatory amortization", sign=-1),
                _row(excess_for_sweep, "Excess cash for sweep", total=True),
            ]),
            b.section("Term Loan A (senior, first in sweep)", [
                _row(tla.opening, "Beginning balance"),
                _row(tla_mand, "Less: mandatory amortization", sign=-1),
                _row(tla_sweep, "Less: cash sweep", sign=-1),
                _row(tla.principal, "Total repayment", sign=-1),
                b.link(tla, "Ending balance", total=True),
                b.link(tla.interest, "Interest expense"),
            ]),
            b.section("Term Loan B (subordinated, second in sweep)", [
                _row(tlb.opening, "Beginning balance"),
                _row(tlb_mand, "Less: mandatory amortization", sign=-1),
                _row(excess_after_tla, "Remaining sweep capacity"),
                _row(tlb_sweep, "Less: cash sweep", sign=-1),
                _row(tlb.principal, "Total repayment", sign=-1),
                b.link(tlb, "Ending balance", total=True),
                b.link(tlb.interest, "Interest expense"),
            ]),
            b.section("Debt summary", [
                _row(total_debt, "Total debt", total=True),
                b.link(co.bs.cash, "Less: cash", sign=-1),
                _row(net_debt, "Net debt", total="grand"),
            ]),
        ]),
        b.sheet("Sensitivity", [
            b.sensitivity("Sponsor IRR: entry multiple vs. exit multiple", entry_rows, exit_cols,
                          irr_at, fmt="percent", row_fmt='"Entry "0.0"x"', col_fmt='"Exit "0.0"x"',
                          highlight=(2, 2), corner="Entry \\ Exit"),
            b.sensitivity("Sponsor MoIC: entry multiple vs. exit multiple", entry_rows, exit_cols,
                          moic_at, fmt="multiple", row_fmt='"Entry "0.0"x"', col_fmt='"Exit "0.0"x"',
                          highlight=(2, 2), corner="Entry \\ Exit"),
            b.sensitivity("Sponsor IRR screen: leverage vs. EBITDA growth", lev_rows, growth_cols,
                          irr_at_leverage, fmt="percent", row_fmt='"Lev "0.0"x"', col_fmt="0.0%",
                          highlight=(2, 2), corner="Leverage \\ Growth"),
        ]),
    ]

    with tempfile.TemporaryDirectory() as folder:
        path = os.path.join(folder, "lbo.xlsx")
        r = m.render()
        r.to_excel(path, sheets=sheets, money="$", statements=False, checks=True, omit_unused_model=True)

        balance_values = [r[co.bs.total_assets][t] - r[co.bs.total_liabilities][t] - r[co.bs.total_equity][t]
                          for t in range(hold)]
        cash_values = [r[co.bs.cash][t] - (r[co.bs.cash.opening][t] + r[co.cf.operating][t]
                                            + r[co.cf.investing][t] + r[co.cf.financing][t]) for t in range(hold)]
        re_values = r[co.bs.retained_earnings]
        ni_values = r[co.pl.net_income]
        re_roll = [(0.0 if t == 0 else re_values[t - 1]) + ni_values[t] - re_values[t] for t in range(hold)]

        def post(wb):
            add_historicals(wb, years, data, meta.get("filename", "uploaded statements"))
            # Sponsor XIRR block (annual dates and cash flows, live XIRR formula).
            returns = wb["Returns"]
            invested_row = find_row(returns, "Sponsor equity invested")
            exit_row = find_row(returns, "Exit sponsor equity")
            if invested_row and exit_row:
                def value_column(r):
                    for col in range(2, 5):
                        value = returns.cell(row=r, column=col).value
                        if value is not None:
                            return col
                    return 2

                in_col = value_column(invested_row)
                out_col = value_column(exit_row)
                start = returns.max_row + 2
                returns.cell(row=start, column=1, value="Sponsor XIRR (dated cash flows)").font = Font(bold=True)
                returns.cell(row=start + 1, column=1, value="Date")
                returns.cell(row=start + 2, column=1, value="Cash flow")
                for t in range(hold + 1):
                    year_value = start_year - 1 + t
                    stamp = date(year_value, 12, 31)
                    date_cell = returns.cell(row=start + 1, column=2 + t, value=stamp)
                    date_cell.number_format = "yyyy-mm-dd"
                    if t == 0:
                        formula = f"=-{get_column_letter(in_col)}{invested_row}"
                    elif t == hold:
                        formula = f"={get_column_letter(out_col)}{exit_row}"
                    else:
                        formula = "=0"
                    returns.cell(row=start + 2, column=2 + t, value=formula).number_format = '#,##0;(#,##0)'
                last_col = get_column_letter(1 + hold)
                returns.cell(row=start + 3, column=1, value="XIRR").font = Font(bold=True)
                cell = returns.cell(row=start + 3, column=2,
                                    value=f"=XIRR(B{start + 2}:{last_col}{start + 2},B{start + 1}:{last_col}{start + 1})")
                cell.number_format = "0.0%"
            checks = wb["Checks"]
            is_ws, bs_ws, cf_ws = wb["IS"], wb["BS"], wb["CF"]
            _, cols, labels = year_columns(is_ws)
            ta, tl, te = find_row(bs_ws, "Total assets"), find_row(bs_ws, "Total liabilities"), find_row(bs_ws, "Total equity")
            cash, re_row = find_row(bs_ws, "Cash"), find_row(bs_ws, "Retained earnings")
            cf_cash, ni = find_row(cf_ws, "Cash, end of period"), find_row(is_ws, "Net income")
            # LBO opens with zero retained earnings: the prior balance is zero.
            re_roll_forms = [f"=IS!{cols[0]}{ni}-BS!{cols[0]}{re_row}"]
            for i in range(1, len(cols)):
                re_roll_forms.append(
                    f"=BS!{cols[i-1]}{re_row}+IS!{cols[i]}{ni}-BS!{cols[i]}{re_row}"
                )
            add_checks(checks, "Audit proofs (balances must be zero; red = failure)", [
                {"name": "Balance sheet: assets - liabilities - equity",
                 "formulas": [f"=BS!{c}{ta}-BS!{c}{tl}-BS!{c}{te}" for c in cols], "tolerance": 0.01},
                {"name": "Cash tie-out: CF ending cash - BS cash",
                 "formulas": [f"=CF!{c}{cf_cash}-BS!{c}{cash}" for c in cols], "tolerance": 0.01},
                {"name": "Retained earnings roll: prior + NI - ending",
                 "formulas": re_roll_forms, "tolerance": 0.01},
            ], cols, labels)

        save_with_postprocess(path, post, iterative=True)
        with open(path, "rb") as handle:
            content = handle.read()

    facts = {
        "periods": [f"FY{start_year + t}" for t in range(hold)],
        "checks": {
            "Balance sheet: assets - liabilities - equity": balance_values,
            "Cash tie-out: CF ending cash - BS cash": cash_values,
            "Retained earnings roll: prior + NI - ending": re_roll,
        },
        "tolerance": 0.01,
        "values": {
            "ebitda": [float(v) for v in r[ebitda]],
            "moic": float(r[moic]),
            "irr": float(r[irr]),
            "sponsor_equity": float(r[sponsor_equity]),
            "exit_equity": float(r[exit_equity]),
            "exit_debt": float(r[exit_debt]),
        },
    }
    return content, facts

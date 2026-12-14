"""Three-statement, DCF and budget workbooks, built with boki (live formulas)."""
from __future__ import annotations

import os
import tempfile

import boki as b
from boki.units import USD, year

from ..excel_utils import (add_checks, add_historicals, find_row, make_row_placer,
                           save_with_postprocess, year_columns)


def _opening(data: dict, key: str, last_year: str) -> float:
    return float((data.get(key) or {}).get(last_year, 0.0) or 0.0)


def build(data: dict, meta: dict, assumptions: dict, model_type: str = "dcf") -> tuple[bytes, dict]:
    """Build the workbook. Returns (xlsx bytes, model facts for validation)."""
    years = sorted(data.get("revenue") or next(iter(data.values())))
    last_year = years[-1]
    start_year = int(last_year.replace("FY", "")) + 1
    n = int(meta.get("forecast_years", 5))

    revenue_hist = data.get("revenue") or {}
    base_revenue = float(revenue_hist.get(last_year, 0.0) or 0.0)
    if base_revenue <= 0:
        raise ValueError("Base-year revenue is zero or missing. Map the Revenue line and retry.")
    if float(assumptions.get("diluted_shares", 100.0)) <= 0:
        raise ValueError("Diluted shares must be greater than zero.")

    opening_cash = _opening(data, "cash", last_year)
    opening_ar = _opening(data, "ar", last_year)
    opening_inventory = _opening(data, "inventory", last_year)
    opening_ppe = _opening(data, "ppe", last_year)
    opening_ap = _opening(data, "ap", last_year)
    opening_debt = _opening(data, "debt", last_year)
    opening_equity = _opening(data, "equity", last_year)

    total_assets = opening_cash + opening_ar + opening_inventory + opening_ppe
    total_liabilities = opening_ap + opening_debt
    if opening_equity <= 0:
        opening_equity = max(total_assets - total_liabilities, 0.0)
    opening_re = total_assets - total_liabilities - opening_equity

    m = b.Model(f"{meta.get('company_name', 'Company')} {start_year}", start=str(start_year), periods=n, step=year)
    co = m.entity(meta.get("company_name", "Company"), standard=b.USGAAP, currency=USD)

    def inp(name: str, value, source: str = "", fmt_unit: str = ""):
        kwargs = {}
        if source:
            kwargs["source"] = source
        return m.input(name, value, **kwargs)

    # ---- Inputs (all assumptions live here, blue font) ---------------------------
    base_rev = inp("Base revenue (last actual)", base_revenue * USD, f"{last_year} uploaded revenue")
    growth = inp("Revenue growth", assumptions["revenue_growth"], "3-year CAGR, clamped to [0%, 30%]")
    cogs_pct = inp("COGS % of revenue", assumptions["cogs_pct"], "3-year historical average")
    sga_pct = inp("SG&A % of revenue", assumptions["sga_pct"], "3-year historical average")
    rnd_pct = inp("R&D % of revenue", assumptions.get("rnd_pct", 0.0), "Historical average")
    da_pct = inp("D&A % of revenue", assumptions["da_pct"], "3-year historical average")
    capex_pct = inp("Capex % of revenue", assumptions["capex_pct"], "Change in PP&E + D&A, divided by revenue")
    ar_pct = inp("Accounts receivable / revenue", assumptions["ar_pct"], "3-year historical average")
    inv_pct = inp("Inventory / COGS", assumptions["inv_pct"], "3-year historical average")
    ap_pct = inp("Accounts payable / COGS", assumptions["ap_pct"], "3-year historical average")
    tax_rate = inp("Effective tax rate", assumptions["tax_rate"], "3-year average, clamped to [0%, 35%]")
    debt_rate = inp("Cost of debt", assumptions["debt_rate"], "Interest / average debt")
    div_payout = inp("Dividend payout % of net income", assumptions.get("dividend_payout", 0.0), "User assumption")

    opening_cash_i = inp("Opening cash", opening_cash * USD, f"{last_year} balance sheet")
    opening_ar_i = inp("Opening accounts receivable", opening_ar * USD, f"{last_year} balance sheet")
    opening_inv_i = inp("Opening inventory", opening_inventory * USD, f"{last_year} balance sheet")
    opening_ppe_i = inp("Opening PP&E, net", opening_ppe * USD, f"{last_year} balance sheet")
    opening_ap_i = inp("Opening accounts payable", opening_ap * USD, f"{last_year} balance sheet")
    opening_debt_i = inp("Opening debt", opening_debt * USD, f"{last_year} balance sheet")
    opening_equity_i = inp("Opening share capital & APIC", opening_equity * USD, f"{last_year} equity")
    opening_re_i = inp("Opening retained earnings (balancing)", opening_re * USD,
                       "Plug: assets - liabilities - equity")

    rf = inp("Risk-free rate", assumptions.get("risk_free_rate", 0.0425), "10-year government yield")
    erp = inp("Equity risk premium", assumptions.get("equity_risk_premium", 0.055), "Market risk premium")
    beta = inp("Levered beta", assumptions.get("beta", 1.0), "Peer beta")
    pretax_kd = inp("Pre-tax cost of debt", assumptions.get("pretax_cost_of_debt", debt_rate), "Cost of debt")
    debt_weight = inp("Target debt / total capital", assumptions.get("target_debt_weight", 0.20), "Target structure")
    term_growth = inp("Terminal growth rate", assumptions.get("terminal_growth", 0.025), "Long-run growth")
    exit_mult = inp("Exit EV / EBITDA multiple", assumptions.get("exit_multiple", 8.0), "Peer trading multiple")
    shares = inp("Diluted shares (millions)", assumptions.get("diluted_shares", 100.0), "Share count in millions")
    price = inp("Current share price", assumptions.get("current_price", 0.0) * USD, "Market data")
    budget_buffer = inp("Budget buffer over forecast", assumptions.get("budget_buffer", 0.03), "Budget & forecasting only")

    # ---- Operating model --------------------------------------------------------
    co.bs.opening(cash=opening_cash_i, retained_earnings=opening_re_i)
    capital = co.bs.capital("Common stock & APIC", opening=opening_equity_i)
    notes = co.bs.loan("Senior notes", opening=opening_debt_i, repay=0.0, rate=None)

    rev_fcst = m.series("Revenue forecast", unit=USD)
    revenue = co.pl.revenue("Revenue", rev_fcst)
    rev_fcst.define(revenue.lag(1, fill=base_rev) * (1 + growth))

    cogs = co.pl.cogs("Cost of goods sold", revenue * cogs_pct)
    sga = co.pl.sga("Selling, general & administrative", revenue * sga_pct)
    rnd = co.pl.sga("Research & development", revenue * rnd_pct)
    ppe = co.bs.other_asset("PP&E, net", opening=opening_ppe_i, cf="investing")
    capex = m.series("Capital expenditures", revenue * capex_pct)
    co.journal("Capital expenditures", debit=ppe, credit=co.bs.cash, amount=capex, cf="investing")
    da = co.pl.sga("Depreciation & amortization", revenue * da_pct, against=ppe)

    ar = co.bs.other_asset("Accounts receivable", opening=opening_ar_i, target=revenue * ar_pct, cf="operating")
    inventory = co.bs.other_asset("Inventory", opening=opening_inv_i, target=cogs * inv_pct, cf="operating")
    ap = co.bs.other_liability("Accounts payable", opening=opening_ap_i, target=cogs * ap_pct, cf="operating")

    interest = co.pl.interest_expense("Interest expense", notes.opening * debt_rate)
    taxes = co.pl.income_tax("Income taxes", rate=tax_rate, base=co.pl.pretax_income, nol=False)
    dividends = co.bs.dividend("Dividends", co.pl.net_income * div_payout)

    ebitda = m.series("EBITDA", co.pl.operating_income + da)
    nwc = m.series("Net working capital", ar + inventory - ap)
    nwc_open = m.series("Opening net working capital", opening_ar_i + opening_inv_i - opening_ap_i)
    nwc_delta = m.series("Change in NWC", nwc - nwc.lag(1, fill=nwc_open))
    ppe_open = m.series("Opening PP&E", ppe.opening)
    notes_open = m.series("Opening debt balance", notes.opening)
    notes_repay = m.series("Debt repayment", -notes.principal)

    # ---- WACC, UFCF, terminal value ---------------------------------------------
    cost_eq = m.series("Cost of equity (CAPM)", rf + beta * erp)
    after_tax_kd = m.series("After-tax cost of debt", pretax_kd * (1 - tax_rate))
    equity_weight = m.series("Target equity weight", 1 - debt_weight)
    wacc = m.series("WACC", equity_weight * cost_eq + debt_weight * after_tax_kd)

    nopat = m.series("NOPAT", co.pl.operating_income * (1 - tax_rate))
    ufcf = m.series("Unlevered free cash flow", nopat + da - capex + nwc_delta)
    disc_period = m.series("Discount period (mid-year)")
    disc_period.define(b.Series.where(b.series.Const(0.5), m.t == 0, disc_period.lag(1, fill=0) + 1))
    disc_factor = m.series("Discount factor", 1 / (1 + wacc) ** disc_period)
    pv_ufcf = m.series("PV of UFCF", ufcf * disc_factor)
    sum_pv = m.series("Sum of PV of explicit UFCF", pv_ufcf.sum())

    last_ufcf = ufcf.last()
    last_ebitda = ebitda.last()
    net_debt = m.series("Net debt at valuation date", opening_debt_i - opening_cash_i)
    tv_disc = m.series("Terminal value discount factor", 1 / (1 + wacc) ** n)

    tv_pgm = m.series("Terminal value (perpetuity growth)", last_ufcf * (1 + term_growth) / (wacc - term_growth))
    pv_tv_pgm = m.series("PV of terminal value (perpetuity growth)", tv_pgm * tv_disc)
    ev_pgm = m.series("Enterprise value (perpetuity growth)", sum_pv + pv_tv_pgm)
    eq_pgm = m.series("Equity value (perpetuity growth)", ev_pgm - net_debt)
    ps_pgm = m.series("Value per share (perpetuity growth)", eq_pgm / shares)
    upside_pgm = m.series("Upside (perpetuity growth)", (ps_pgm / price - 1).where(price > 0, 0))

    tv_emm = m.series("Terminal value (exit multiple)", last_ebitda * exit_mult)
    pv_tv_emm = m.series("PV of terminal value (exit multiple)", tv_emm * tv_disc)
    ev_emm = m.series("Enterprise value (exit multiple)", sum_pv + pv_tv_emm)
    eq_emm = m.series("Equity value (exit multiple)", ev_emm - net_debt)
    ps_emm = m.series("Value per share (exit multiple)", eq_emm / shares)
    upside_emm = m.series("Upside (exit multiple)", (ps_emm / price - 1).where(price > 0, 0))

    tv_pct_pgm = m.series("TV % of EV (perpetuity growth)", pv_tv_pgm / ev_pgm)
    tv_pct_emm = m.series("TV % of EV (exit multiple)", pv_tv_emm / ev_emm)
    implied_mult = m.series("Implied exit EV / EBITDA (perpetuity growth)", tv_pgm / last_ebitda)
    implied_g = m.series("Implied perpetual growth (exit multiple)",
                         (tv_emm * wacc - last_ufcf) / (tv_emm + last_ufcf))

    # Budget & forecasting comparison rows
    budget_revenue = m.series("Budget revenue", revenue * (1 + budget_buffer))
    budget_ebitda = m.series("Budget EBITDA", budget_revenue * (1 - cogs_pct - sga_pct - rnd_pct))
    revenue_vs_budget = m.series("Revenue vs budget", revenue / budget_revenue - 1)

    m.check(abs(co.bs.total_assets - co.bs.total_liabilities - co.bs.total_equity) < 0.01 * USD,
            "Balance sheet balances")
    m.check(abs(co.bs.retained_earnings.lag(1, fill=opening_re_i) + co.pl.net_income - dividends
                  - co.bs.retained_earnings) < 0.01 * USD,
            "Retained earnings rolls forward")
    m.check(wacc > term_growth + 0.005, "WACC exceeds terminal growth")

    # ---- Sensitivity formulas (live cells, axis headers are inputs) -------------
    def dcf_price(w_, g_):
        pv = sum(ufcf[t] / (1 + w_) ** (t + 0.5) for t in range(n))
        terminal = last_ufcf * (1 + g_) / (w_ - g_) / (1 + w_) ** n
        return (pv + terminal - net_debt) / shares

    def dcf_price_exit(w_, mult_):
        pv = sum(ufcf[t] / (1 + w_) ** (t + 0.5) for t in range(n))
        terminal = last_ebitda * mult_ / (1 + w_) ** n
        return (pv + terminal - net_debt) / shares

    wacc_rows = (wacc - 0.02, wacc - 0.01, wacc, wacc + 0.01, wacc + 0.02)
    growth_cols = (0.015, 0.02, 0.025, 0.03, 0.035)
    mult_cols = (7.0, 8.0, 9.0, 10.0, 11.0)


    _row = make_row_placer()

    sheets = [
        b.sheet("IS", [b.section("Income Statement", [
            _row(revenue, "Revenue", total=True),
            _row(revenue / revenue.lag(1, fill=base_rev) - 1, "% growth", fmt="percent"),
            _row(cogs, "COGS", sign=-1),
            _row(co.pl.gross_profit, "Gross profit", total=True),
            _row(sga, "SG&A", sign=-1),
            _row(rnd, "R&D", sign=-1),
            _row(da, "D&A", sign=-1),
            _row(co.pl.operating_income, "EBIT", total=True),
            _row(interest, "Interest expense", sign=-1),
            _row(co.pl.pretax_income, "Pre-tax income", total=True),
            _row(taxes, "Income taxes", sign=-1),
            _row(co.pl.net_income, "Net income", total="grand"),
            _row(ebitda, "EBITDA (memo)", total=True),
            _row(co.pl.operating_income / revenue, "% EBIT margin", fmt="percent"),
        ])]),
        b.sheet("BS", [b.section("Balance Sheet", [
            _row(co.bs.cash, "Cash", total=True),
            _row(ar, "Accounts receivable"),
            _row(inventory, "Inventory"),
            _row(ppe, "PP&E, net"),
            _row(co.bs.total_assets, "Total assets", total="grand"),
            _row(ap, "Accounts payable"),
            _row(notes, "Senior notes"),
            _row(co.bs.total_liabilities, "Total liabilities", total=True),
            _row(capital, "Common stock & APIC"),
            _row(co.bs.retained_earnings, "Retained earnings"),
            _row(co.bs.total_equity, "Total equity", total=True),
            _row(co.bs.total_liabilities + co.bs.total_equity, "Total liabilities & equity", total="grand"),
            _row(co.bs.total_assets - co.bs.total_liabilities - co.bs.total_equity, "Balance check"),
        ])]),
        b.sheet("CF", [b.section("Cash Flow Statement (indirect)", [
            _row(co.cf.operating, "Cash flow from operations", total=True),
            _row(co.cf.investing, "Cash flow from investing"),
            _row(co.cf.financing, "Cash flow from financing"),
            _row(co.cf.operating + co.cf.investing + co.cf.financing, "Net change in cash", total=True),
            _row(co.bs.cash.opening, "Cash, beginning of period"),
            _row(co.bs.cash, "Cash, end of period", total="grand"),
        ])]),
        b.sheet("Schedules", [
            b.section("D&A Schedule", [
                _row(ppe_open, "Opening PP&E, net"),
                _row(capex, "Capital expenditures"),
                _row(da, "Less: D&A", sign=-1),
                _row(ppe, "Closing PP&E, net", total=True),
            ]),
            b.section("Working Capital Schedule", [
                _row(ar, "Accounts receivable"),
                _row(inventory, "Inventory"),
                _row(ap, "Less: Accounts payable", sign=-1),
                _row(nwc, "Net working capital", total=True),
                _row(nwc_delta, "Change in NWC (use of cash)", sign=-1),
            ]),
            b.section("Debt Schedule", [
                _row(notes_open, "Opening debt"),
                _row(notes_repay, "Repayment"),
                _row(notes, "Closing debt", total=True),
                _row(interest, "Interest expense", sign=-1),
            ]),
        ]),
        b.sheet("DCF", [
            b.section("Unlevered Free Cash Flow", [
                _row(ebitda, "EBITDA"),
                _row(co.pl.operating_income, "EBIT"),
                _row(taxes, "Less: taxes", sign=-1),
                _row(nopat, "NOPAT", total=True),
                _row(da, "Plus: D&A"),
                _row(capex, "Less: capex", sign=-1),
                _row(nwc_delta, "Less: change in NWC", sign=-1),
                _row(ufcf, "Unlevered free cash flow", total="grand"),
                _row(disc_period, "Discount period (mid-year)", fmt="days"),
                _row(disc_factor, "Discount factor", fmt="percent"),
                _row(pv_ufcf, "PV of UFCF", total=True),
            ]),
            b.panel("WACC Build-Up (CAPM, target capital structure)", ["Value"], [
                ("Risk-free rate", [rf], {"fmt": "percent"}),
                ("Equity risk premium", [erp], {"fmt": "percent"}),
                ("Levered beta", [beta], {"fmt": "days"}),
                ("Cost of equity", [cost_eq], {"total": True, "fmt": "percent"}),
                ("Pre-tax cost of debt", [pretax_kd], {"fmt": "percent"}),
                ("After-tax cost of debt", [after_tax_kd], {"fmt": "percent"}),
                ("Target debt weight", [debt_weight], {"fmt": "percent"}),
                ("Target equity weight", [equity_weight], {"fmt": "percent"}),
                ("WACC", [wacc], {"total": "grand", "fmt": "percent"}),
            ]),
            b.panel("DCF Summary", ["Perpetuity growth", "Exit multiple"], [
                ("PV of explicit UFCF", [sum_pv, sum_pv], {"fmt": ["money", "money"]}),
                ("PV of terminal value", [pv_tv_pgm, pv_tv_emm], {"fmt": ["money", "money"]}),
                ("Implied enterprise value", [ev_pgm, ev_emm], {"total": True, "fmt": ["money", "money"]}),
                ("Terminal value % of EV", [tv_pct_pgm, tv_pct_emm], {"fmt": ["percent", "percent"]}),
                ("Less: net debt at valuation date", [-net_debt, -net_debt], {"fmt": ["money", "money"]}),
                ("Implied equity value", [eq_pgm, eq_emm], {"total": True, "fmt": ["money", "money"]}),
                ("Diluted shares (millions)", [shares, shares], {"fmt": ["days", "days"]}),
                ("Implied value per share", [ps_pgm, ps_emm], {"total": "grand", "fmt": ["price", "price"]}),
                ("Current share price", [price, price], {"fmt": ["price", "price"]}),
                ("Implied upside / (downside)", [upside_pgm, upside_emm], {"bold": True, "fmt": ["percent", "percent"]}),
                ("Cross-check: implied exit multiple / implied growth", [implied_mult, implied_g],
                 {"fmt": ["multiple", "percent"]}),
            ]),
        ]),
        b.sheet("Sensitivity", [
            b.sensitivity("Implied value per share: WACC vs. perpetuity growth", wacc_rows, growth_cols,
                          dcf_price, fmt="price", row_fmt="0.00%", col_fmt="0.00%",
                          highlight=(2, 2), corner="WACC \\ g"),
            b.sensitivity("Implied value per share: WACC vs. exit multiple", wacc_rows, mult_cols,
                          dcf_price_exit, fmt="price", row_fmt="0.00%", col_fmt='"Exit "0.0"x"',
                          highlight=(2, 1), corner="WACC \\ Exit multiple"),
        ]),
    ]

    if model_type == "budget":
        sheets.append(b.sheet("Budget", [
            b.section("Budget vs. Forecast", [
                _row(revenue, "Forecast revenue"),
                _row(budget_revenue, "Budget revenue (forecast x (1 + buffer))"),
                _row(revenue_vs_budget, "Forecast vs budget", fmt="percent"),
                _row(ebitda, "EBITDA"),
                _row(budget_ebitda, "Budget EBITDA"),
                _row(ebitda / revenue, "% EBITDA margin", fmt="percent"),
                _row(cogs + sga + rnd, "Total operating costs", sign=-1),
            ]),
        ]))

    with tempfile.TemporaryDirectory() as folder:
        path = os.path.join(folder, "model.xlsx")
        try:
            r = m.render()
        except Exception as exc:  # noqa: BLE001
            raise ValueError(f"Model does not balance with this mapping: {exc}") from exc

        r.to_excel(path, sheets=sheets, money="$", statements=False, checks=True, omit_unused_model=True)

        balance_values = [r[co.bs.total_assets][t] - r[co.bs.total_liabilities][t] - r[co.bs.total_equity][t]
                          for t in range(n)]
        cash_values = [r[co.bs.cash][t] - (r[co.bs.cash.opening][t] + r[co.cf.operating][t]
                                            + r[co.cf.investing][t] + r[co.cf.financing][t]) for t in range(n)]
        reinvested = r[co.bs.retained_earnings]
        ni_values = r[co.pl.net_income]
        div_values = r[dividends]
        re_values = [reinvested[t] for t in range(n)]
        re_roll = []
        for t in range(n):
            prior = opening_re if t == 0 else re_values[t - 1]
            re_roll.append(prior + ni_values[t] - div_values[t] - re_values[t])

        def post(wb):
            add_historicals(wb, years, data, meta.get("filename", "uploaded statements"))
            checks = wb["Checks"]
            is_ws, bs_ws, cf_ws = wb["IS"], wb["BS"], wb["CF"]
            _, cols, labels = year_columns(is_ws)
            row_is = lambda label: find_row(is_ws, label)
            row_bs = lambda label: find_row(bs_ws, label)
            row_cf = lambda label: find_row(cf_ws, label)
            ta, tl, te = row_bs("Total assets"), row_bs("Total liabilities"), row_bs("Total equity")
            cash, re_row = row_bs("Cash"), row_bs("Retained earnings")
            cf_cash, ni = row_cf("Cash, end of period"), row_is("Net income")
            if None in (ta, tl, te, cash, re_row, cf_cash, ni):
                raise ValueError("Could not locate statement rows for Checks. Regenerate with a full mapping.")
            inputs = wb["Inputs"]
            div_row = find_row(inputs, "Dividend payout % of net income")
            re_open_row = find_row(inputs, "Opening retained earnings (balancing)")
            re_roll_forms = [
                f"=Inputs!$C${re_open_row}+IS!{cols[0]}{ni}-IS!{cols[0]}{ni}"
                f"*Inputs!$C${div_row}-BS!{cols[0]}{re_row}"
            ]
            for i in range(1, len(cols)):
                c = cols[i]
                re_roll_forms.append(
                    f"=BS!{cols[i-1]}{re_row}+IS!{c}{ni}-IS!{c}{ni}*Inputs!$C${div_row}-BS!{c}{re_row}"
                )
            formulas = {
                "Balance sheet: assets - liabilities - equity": [
                    f"=BS!{c}{ta}-BS!{c}{tl}-BS!{c}{te}" for c in cols
                ],
                "Cash tie-out: CF ending cash - BS cash": [
                    f"=CF!{c}{cf_cash}-BS!{c}{cash}" for c in cols
                ],
                "Retained earnings roll: prior + NI - dividends - ending": re_roll_forms,
            }
            add_checks(
                checks,
                "Audit proofs (balances must be zero; red = failure)",
                [
                    {"name": name, "formulas": forms, "tolerance": 0.01}
                    for name, forms in formulas.items()
                ],
                cols,
                labels,
            )

        save_with_postprocess(path, post, iterative=False)
        with open(path, "rb") as handle:
            content = handle.read()

    facts = {
        "periods": [f"FY{start_year + t}" for t in range(n)],
        "checks": {
            "Balance sheet: assets - liabilities - equity": balance_values,
            "Cash tie-out: CF ending cash - BS cash": cash_values,
            "Retained earnings roll: prior + NI - dividends - ending": re_roll,
        },
        "tolerance": 0.01,
        "values": {
            "revenue": [float(v) for v in r[revenue]],
            "ebitda": [float(v) for v in r[ebitda]],
            "net_income": [float(v) for v in r[co.pl.net_income]],
            "value_per_share_pgm": float(r[ps_pgm]),
            "value_per_share_exit": float(r[ps_emm]),
            "wacc": float(r[wacc]),
        },
    }
    return content, facts

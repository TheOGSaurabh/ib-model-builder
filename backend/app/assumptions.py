"""Infer forecast assumptions from historical data, exactly as specified."""
from __future__ import annotations


def _avg(values: list[float]) -> float | None:
    return sum(values) / len(values) if values else None


def _ratio(numerator: float, denominator: float) -> float | None:
    if denominator is None or denominator <= 0:
        return None
    return numerator / denominator


def infer_assumptions(data: dict[str, dict[str, float]]) -> dict:
    """data: standard item -> {FYxxxx: value}. Returns assumptions, basis, flags."""
    flags: list[str] = []
    basis: dict[str, str] = {}

    revenue = data.get("revenue") or {}
    years = sorted(revenue) if revenue else sorted(next(iter(data.values()), {}))
    n_years = len(years)

    def value_of(key: str, year: str) -> float:
        return float(data.get(key, {}).get(year, 0.0) or 0.0)

    # --- Revenue growth: CAGR, clamped to [0, 30%] -------------------------------
    growth = 0.05
    rev_values = [value_of("revenue", y) for y in years]
    if len(years) < 2:
        growth = 0.05
        basis["revenue_growth"] = "Default 5%: one historical year is not enough for a CAGR."
        flags.append("revenue_growth: only one historical year, defaulted to 5%.")
    elif rev_values[0] <= 0 or rev_values[-1] <= 0:
        growth = 0.05
        basis["revenue_growth"] = "Default 5%: non-positive revenue blocks the CAGR."
        flags.append("revenue_growth: zero or negative revenue in the history, defaulted to 5%.")
    else:
        span = len(years) - 1
        raw = (rev_values[-1] / rev_values[0]) ** (1 / span) - 1
        growth = min(max(raw, 0.0), 0.30)
        basis["revenue_growth"] = (
            f"{span}-year CAGR {raw:.2%} from {years[0]} to {years[-1]}"
            + (" (clamped to 30%)" if raw > 0.30 else "")
            + (" (clamped to 0%)" if raw < 0.0 else "")
        )
        if raw < 0 or raw > 0.30:
            flags.append(f"revenue_growth: CAGR {raw:.2%} clamped into [0%, 30%].")

    def average_ratio(numerator: str, denominator: str, label: str, basis_key: str) -> float:
        ratios: list[float] = []
        for year in years:
            ratio = _ratio(value_of(numerator, year), value_of(denominator, year))
            if ratio is None:
                continue
            ratios.append(ratio)
        if not ratios:
            flags.append(f"{label}: no usable year (zero/negative denominator), defaulted to 0.")
            basis[basis_key] = "No usable historical year. Defaulted to 0."
            return 0.0
        if len(ratios) < len(years):
            flags.append(f"{label}: averaged over {len(ratios)} of {len(years)} years.")
        basis[basis_key] = f"Average of {len(ratios)} usable of {len(years)} historical years."
        return sum(ratios) / len(ratios)

    cogs_pct = average_ratio("cogs", "revenue", "COGS % revenue", "cogs_pct")
    sga_pct = average_ratio("sga", "revenue", "SG&A % revenue", "sga_pct")
    rnd_pct = average_ratio("rnd", "revenue", "R&D % revenue", "rnd_pct")
    da_pct = average_ratio("da", "revenue", "D&A % revenue", "da_pct")
    ar_pct = average_ratio("ar", "revenue", "AR / revenue", "ar_pct")
    inventory_pct = average_ratio("inventory", "cogs", "Inventory / COGS", "inv_pct")
    ap_pct = average_ratio("ap", "cogs", "AP / COGS", "ap_pct")

    # --- Capex: PP&E roll-forward, capex = change in PP&E + D&A ------------------
    capex_ratios: list[float] = []
    ppe = data.get("ppe") or {}
    if len(years) < 2 or not ppe:
        flags.append("capex_pct: PP&E history is too short, defaulted to 0%.")
    else:
        for prior, year in zip(years, years[1:]):
            if value_of("revenue", year) <= 0:
                continue
            capex = value_of("ppe", year) - value_of("ppe", prior) + value_of("da", year)
            if capex < 0:
                flags.append(f"capex_pct: {year} shows negative capex, excluded from the average.")
                continue
            capex_ratios.append(capex / value_of("revenue", year))
    if not capex_ratios:
        capex_pct = 0.0
    else:
        capex_pct = sum(capex_ratios) / len(capex_ratios)
    basis["capex_pct"] = (
        "Capex inferred from PP&E: change in PP&E + D&A, divided by revenue, then averaged."
    )

    # --- Tax: average effective rate, clamped to [0%, 35%] ----------------------
    tax_rates: list[float] = []
    for year in years:
        pretax = (
            value_of("revenue", year) - value_of("cogs", year) - value_of("sga", year)
            - value_of("rnd", year) - value_of("da", year) - value_of("interest", year)
        )
        if pretax <= 0:
            continue
        rate = value_of("tax", year) / pretax
        if -0.5 <= rate <= 0.8:
            tax_rates.append(rate)
    if tax_rates:
        raw_tax = sum(tax_rates) / len(tax_rates)
        tax_rate = min(max(raw_tax, 0.0), 0.35)
        basis["tax_rate"] = f"{len(tax_rates)}-year average effective rate {raw_tax:.2%}, clamped to [0%, 35%]."
        if raw_tax < 0 or raw_tax > 0.35:
            flags.append(f"tax_rate: effective rate {raw_tax:.2%} clamped into [0%, 35%].")
    else:
        tax_rate = 0.21
        basis["tax_rate"] = "No usable pre-tax income, defaulted to 21%."
        flags.append("tax_rate: no positive pre-tax income in the history, defaulted to 21%.")

    # --- Cost of debt: interest / average debt ---------------------------------
    debt_rates: list[float] = []
    debt = data.get("debt") or {}
    for prior, year in zip(years, years[1:]):
        average_debt = (value_of("debt", prior) + value_of("debt", year)) / 2
        if average_debt > 0:
            debt_rates.append(value_of("interest", year) / average_debt)
    if debt_rates:
        raw_rate = sum(debt_rates) / len(debt_rates)
        debt_rate = min(max(raw_rate, 0.0), 0.25)
        basis["debt_rate"] = ("Interest expense divided by average debt, averaged over the history "
                              "and clamped to [0%, 25%].")
        if raw_rate != debt_rate:
            flags.append(f"debt_rate: implied cost {raw_rate:.2%} clamped into [0%, 25%].")
    else:
        debt_rate = 0.06
        basis["debt_rate"] = "Default 6%: no usable debt balance."
        flags.append("debt_rate: no usable debt balance, defaulted to 6%.")

    assumptions = {
        "revenue_growth": round(min(max(growth, 0.0), 0.30), 6),
        "cogs_pct": round(cogs_pct, 6),
        "sga_pct": round(sga_pct, 6),
        "rnd_pct": round(rnd_pct, 6),
        "da_pct": round(da_pct, 6),
        "capex_pct": round(capex_pct, 6),
        "ar_pct": round(ar_pct, 6),
        "inv_pct": round(inventory_pct, 6),
        "ap_pct": round(ap_pct, 6),
        "tax_rate": round(min(max(tax_rate, 0.0), 0.35), 6),
        "debt_rate": round(debt_rate, 6),
    }
    return {"assumptions": assumptions, "basis": basis, "flags": flags, "years": years}

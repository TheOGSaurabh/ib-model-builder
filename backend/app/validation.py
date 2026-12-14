"""Validate a generated workbook before it is returned to the user."""
from __future__ import annotations

import io
from dataclasses import dataclass, field

from openpyxl import load_workbook

from .excel_utils import year_columns


@dataclass
class ValidationResult:
    ok: bool
    checks: list[dict] = field(default_factory=list)
    violations: list[str] = field(default_factory=list)
    sheets: list[str] = field(default_factory=list)

    def summary(self) -> dict:
        return {
            "passed": self.ok,
            "checks": self.checks,
            "violations": self.violations,
            "sheets": self.sheets,
        }


def validate_workbook(content: bytes, facts: dict, required_sheets: list[str],
                      formula_sheets: list[str], blue_inputs: bool = True) -> ValidationResult:
    wb = load_workbook(io.BytesIO(content))
    sheets = list(wb.sheetnames)
    violations: list[str] = []

    for name in required_sheets:
        if name not in sheets:
            violations.append(f"Missing required sheet: {name}")

    # 1-3: proof values (computed from the same model the formulas encode).
    periods = facts.get("periods") or []
    checks: list[dict] = []
    tolerance = float(facts.get("tolerance", 0.01))
    for name, values in (facts.get("checks") or {}).items():
        for index, value in enumerate(values):
            period = periods[index] if index < len(periods) else "Deal"
            passed = abs(float(value)) <= tolerance
            checks.append({"name": name, "period": period, "value": round(float(value), 6), "passed": passed})
            if not passed:
                violations.append(f"{name}: {period} is {float(value):,.2f} (tolerance {tolerance}).")

    # 4: every proof named in facts must exist on the Checks sheet with a formula.
    if "Checks" in sheets and facts.get("checks"):
        chk = wb["Checks"]
        proof_rows: dict[str, int] = {}
        for row in chk.iter_rows(min_col=1, max_col=1):
            cell = row[0]
            if isinstance(cell.value, str):
                proof_rows.setdefault(cell.value.strip(), cell.row)
        for name in facts["checks"]:
            row_number = proof_rows.get(name.strip())
            if row_number is None:
                violations.append(f"Checks sheet has no proof row for: {name}")
                continue
            has_formula = any(
                isinstance(chk.cell(row=row_number, column=col).value, str)
                and str(chk.cell(row=row_number, column=col).value).startswith("=")
                for col in range(2, chk.max_column + 1)
            )
            if not has_formula:
                violations.append(f"Checks sheet proof has no formula: {name}")

    # 5: forecast cells are formulas, not hardcoded values.
    if "Checks" not in sheets:
        violations.append("Missing required Checks sheet.")
    for sheet in formula_sheets:
        if sheet not in sheets:
            continue
        ws = wb[sheet]
        try:
            header_row, cols, labels = year_columns(ws)
        except ValueError:
            violations.append(f"{sheet}: no year header found.")
            continue
        for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row):
            for cell in row:
                if cell.column_letter not in cols:
                    continue
                if cell.data_type == "n" and cell.value is not None and not isinstance(cell.value, bool):
                    violations.append(
                        f"{sheet}!{cell.coordinate}: hardcoded value {cell.value} in a forecast column."
                    )

    # 6: assumptions are blue on Inputs.
    if blue_inputs and "Inputs" in sheets:
        blue = 0
        for row in wb["Inputs"].iter_rows():
            for cell in row:
                if cell.value is not None and cell.font is not None and cell.font.color is not None:
                    if str(cell.font.color.rgb or "").upper().endswith("0000FF"):
                        blue += 1
        if blue == 0:
            violations.append("Inputs sheet has no blue assumption cells.")
    return ValidationResult(ok=not violations, checks=checks, violations=violations, sheets=sheets)

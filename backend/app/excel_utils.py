"""Shared Excel helpers: locate rows, add proofs, formatting, calc settings."""
from __future__ import annotations

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BLUE = "0000FF"
RED_FILL = PatternFill(start_color="FFF2CCCC", end_color="FFF2CCCC", fill_type="solid")
RED_FONT = Font(color="FFC00000", bold=True)


def make_row_placer():
    """Return a function that places a boki series once; repeats become links."""
    placed: set[int] = set()

    def place(series, label=None, **kw):
        import boki as b

        key = id(series)
        if key in placed:
            allowed = {k: v for k, v in kw.items() if k in {"sign", "total", "fmt"}}
            return b.link(series, label, **allowed)
        placed.add(key)
        return b.row(series, label, **kw)

    return place


def find_row(ws, label: str, occurrences: int = 0) -> int | None:
    """Find a row by its column-A label. Case-insensitive, trimmed."""
    want = label.strip().lower()
    hits = []
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row=row, column=1).value
        if isinstance(cell, str) and cell.strip().lower() == want:
            hits.append(row)
    return hits[occurrences] if len(hits) > occurrences else None


def year_columns(ws) -> tuple[int, list[str], list[str]]:
    """Find the year header row. Returns (header_row, column letters, year labels)."""
    for row in range(1, min(ws.max_row, 15) + 1):
        cols, labels = [], []
        for col in range(1, ws.max_column + 1):
            value = ws.cell(row=row, column=col).value
            if isinstance(value, (int, float)) and 1990 <= int(value) <= 2100:
                cols.append(get_column_letter(col))
                labels.append(str(int(value)))
            elif isinstance(value, str) and value.strip().upper().startswith("FY") and value.strip()[2:].isdigit():
                cols.append(get_column_letter(col))
                labels.append(value.strip())
        if len(cols) >= 1:
            return row, cols, labels
    raise ValueError(f"Could not find a year header row on sheet {ws.title!r}.")


def style_inputs_blue(wb) -> None:
    """Every value cell on the Inputs sheet is an editable assumption: blue font."""
    if "Inputs" not in wb.sheetnames:
        return
    ws = wb["Inputs"]
    for row in range(1, ws.max_row + 1):
        label = ws.cell(row=row, column=1).value
        if not isinstance(label, str) or not label.strip():
            continue
        cells = [ws.cell(row=row, column=col) for col in range(2, ws.max_column + 1)]
        value_cells = [c for c in cells if c.value is not None and not isinstance(c.value, str)]
        # The last populated cell in an input row is the value.
        for cell in value_cells[-1:]:
            cell.font = Font(name=cell.font.name, size=cell.font.size, color=BLUE, bold=cell.font.bold)


def add_checks(ws, title: str, rows: list[dict], col_letters: list[str], period_labels: list[str]) -> None:
    """Append proof-difference rows below the existing checks.

    rows: [{"name": str, "formulas": [formula per period], "tolerance": float}]
    A non-zero value is a failure and gets red conditional formatting.
    """
    start = ws.max_row + 2
    ws.cell(row=start, column=1, value=title).font = Font(bold=True, underline="single")
    header = start + 1
    ws.cell(row=header, column=1, value="Proof (difference, must be 0)").font = Font(bold=True)
    ws.cell(row=header, column=2, value="Status").font = Font(bold=True)
    for col, label in zip(col_letters, period_labels):
        ws.cell(row=header, column=3 + col_letters.index(col), value=label).font = Font(bold=True)

    first_col = col_letters[0] if col_letters else "C"
    last_col = col_letters[-1] if col_letters else "C"
    for index, row in enumerate(rows):
        excel_row = header + 1 + index
        ws.cell(row=excel_row, column=1, value=row["name"])
        ws.cell(row=excel_row, column=2,
                value=f'=IF(SUMPRODUCT(--(ABS({first_col}{excel_row}:{last_col}{excel_row})>'
                      f'{row.get("tolerance", 0.01)}))=0,"OK","FAIL")')
        for offset, formula in enumerate(row["formulas"]):
            ws.cell(row=excel_row, column=3 + offset, value=formula).number_format = "#,##0.00;[Red]-#,##0.00"
        cell_range = f"{first_col}{excel_row}:{last_col}{excel_row}"
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator="notEqual", formula=["0"], fill=RED_FILL, font=RED_FONT),
        )


def set_calculation(wb, iterative: bool = False) -> None:
    wb.calculation.fullCalcOnLoad = True
    if iterative:
        wb.calculation.iterate = True
        wb.calculation.iterateCount = 100
        wb.calculation.iterateDelta = 0.001


def add_historicals(wb, years: list[str], values: dict[str, dict[str, float]], source_name: str,
                    title: str = "Historicals") -> None:
    """Write the uploaded history as values, with live growth and margin formulas."""
    ws = wb.create_sheet(title, 1)
    ws["A1"] = f"{title} — source: {source_name}"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "Uploaded financial statements (values). All forecasts live on the other sheets."
    ws["A2"].font = Font(italic=True, color="FF555555")
    header = 4
    ws.cell(row=header, column=1, value="Line item ($)").font = Font(bold=True)
    for index, year in enumerate(years):
        cell = ws.cell(row=header, column=2 + index, value=year)
        cell.font = Font(bold=True)
    labels = {
        "revenue": "Revenue", "cogs": "COGS", "sga": "SG&A", "rnd": "R&D", "da": "D&A",
        "interest": "Interest expense", "tax": "Tax", "cash": "Cash", "ar": "Accounts receivable",
        "inventory": "Inventory", "ppe": "PP&E", "ap": "Accounts payable", "debt": "Debt",
        "equity": "Equity",
    }
    row = header + 1
    row_of: dict[str, int] = {}
    for key, label in labels.items():
        series = values.get(key) or {}
        if not series:
            continue
        ws.cell(row=row, column=1, value=label)
        for index, year in enumerate(years):
            cell = ws.cell(row=row, column=2 + index, value=round(float(series.get(year, 0.0)), 2))
            cell.number_format = "#,##0;(#,##0)"
        row_of[key] = row
        row += 1
    if "revenue" in row_of:
        rev_row = row_of["revenue"]
        row += 1
        ws.cell(row=row, column=1, value="Revenue growth").font = Font(italic=True)
        for index in range(1, len(years)):
            col = get_column_letter(2 + index)
            prev = get_column_letter(1 + index)
            ws.cell(row=row, column=2 + index, value=f"={col}{rev_row}/{prev}{rev_row}-1").number_format = "0.0%"
        ws.column_dimensions["A"].width = 34


def save_with_postprocess(path: str, postprocess, iterative: bool = False) -> None:
    wb = load_workbook(path)
    postprocess(wb)
    style_inputs_blue(wb)
    set_calculation(wb, iterative=iterative)
    wb.save(path)


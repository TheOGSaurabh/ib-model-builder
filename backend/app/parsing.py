"""Parse uploaded financial statements into a standard chart of accounts.

Files live in memory only. pandas reads CSV and Excel; the result is a
dict of line item -> {year label: value}.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field

import pandas as pd


# Standard chart of accounts (MVP: non-financial corporates).
STANDARD_ITEMS: list[tuple[str, str]] = [
    ("revenue", "Revenue"),
    ("cogs", "COGS"),
    ("sga", "SG&A"),
    ("rnd", "R&D"),
    ("da", "D&A"),
    ("interest", "Interest Expense"),
    ("tax", "Tax"),
    ("cash", "Cash"),
    ("ar", "Accounts Receivable"),
    ("inventory", "Inventory"),
    ("ppe", "PP&E"),
    ("ap", "Accounts Payable"),
    ("debt", "Debt"),
    ("equity", "Equity"),
]

# Aliases are matched after normalization (lowercase, alphanumerics only).
ALIASES: dict[str, list[str]] = {
    "revenue": ["revenue", "revenues", "netsales", "sales", "totalrevenue", "netrevenue",
                 "netsalesrevenue", "turnover", "totalnetsales"],
    "cogs": ["cogs", "costofgoodssold", "costofrevenue", "costofsales", "costofgoods",
              "totalcostofsales", "costofproducts"],
    "sga": ["sga", "sgaexpense", "sellinggeneralandadministrative", "sellinggeneraladministrative",
             "sellinggeneraladmin", "operatingexpenses", "opex", "sgandadministrative"],
    "rnd": ["rnd", "rd", "researchanddevelopment", "researchdevelopment", "researchanddevelopmentexpense"],
    "da": ["da", "depreciationandamortization", "depreciationamortization", "depreciation",
            "amortization", "depreciationandamortisation", "depreciationdepletionandamortization"],
    "interest": ["interestexpense", "interest", "interestandother", "netinterestexpense",
                  "interestexpensenet", "financecosts", "interestpaid"],
    "tax": ["tax", "incometax", "incometaxes", "incometaxexpense", "provisionforincometaxes",
             "taxexpense", "incometaxesnet"],
    "cash": ["cash", "cashequivalents", "cashandcashequivalents", "cashandequivalents",
              "cashandbankbalances", "cashbalances"],
    "ar": ["ar", "accountsreceivable", "receivables", "accountsreceivablenet", "tradereceivables",
            "receivablesnet", "accountreceivable"],
    "inventory": ["inventory", "inventories", "inventorynet", "totalinventory"],
    "ppe": ["ppe", "propertyplantequipment", "propertyplantandequipment", "propertyplantequipment",
             "netppe", "fixedassets", "propertyplantequipmentnet", "tangiblefixedassets"],
    "ap": ["ap", "accountspayable", "payables", "tradepayables", "accountspayablenet",
            "accountpayable", "payablesandaccruals"],
    "debt": ["debt", "totaldebt", "borrowings", "longtermdebt", "shorttermdebt",
              "totalborrowings", "debtnet", "debtandborrowings", "loansandborrowings"],
    "equity": ["equity", "shareholdersequity", "totalequity", "stockholdersequity",
                "totalshareholdersequity", "commonshareholdersequity", "bookequity"],
}


def _norm(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _num(value) -> float | None:
    """Turn '1,234', '(1,234)', '$1,234', '-' into numbers."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and pd.isna(value):
            return None
        return float(value)
    text = str(value).strip()
    if text in {"", "-", "--", "—", "n/a", "na", "nan", "none", "null"}:
        return None
    neg = text.startswith("(") and text.endswith(")")
    text = re.sub(r"[^0-9eE.\-+]", "", text.replace("(", "").replace(")", ""))
    if text in {"", "-", "."}:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return -number if neg else number


YEAR_RE = re.compile(r"(?<!\d)((?:19|20)\d{2})(?!\d)")


@dataclass
class ParsedTable:
    frame: pd.DataFrame
    label_column: str
    year_columns: list[str]
    years: list[str]
    labels: list[str]
    auto_mapping: dict[str, str]
    notes: list[str] = field(default_factory=list)


def read_table(filename: str, content: bytes) -> pd.DataFrame:
    name = filename.lower()
    if name.endswith(".csv") or name.endswith(".txt"):
        for encoding in ("utf-8-sig", "latin-1"):
            try:
                return pd.read_csv(io.BytesIO(content), encoding=encoding)
            except UnicodeDecodeError:
                continue
            except Exception as exc:  # noqa: BLE001
                raise ValueError(f"Could not read CSV: {exc}") from exc
        raise ValueError("Could not decode CSV. Save it as UTF-8.")
    if name.endswith((".xlsx", ".xlsm")):
        try:
            return pd.read_excel(io.BytesIO(content), engine="openpyxl")
        except Exception as exc:  # noqa: BLE001
            raise ValueError(f"Could not read Excel file: {exc}") from exc
    raise ValueError("Unsupported file type. Upload .csv, .txt, .xlsx or .xlsm.")


def detect_table(frame: pd.DataFrame) -> ParsedTable:
    """Find the label column and the year columns; auto-map known headers."""
    frame = frame.dropna(how="all").dropna(axis=1, how="all")
    if frame.empty:
        raise ValueError("The uploaded file has no data rows.")

    # Drop a header row that repeats the column names.
    first = [str(v).strip() for v in frame.iloc[0].tolist()]
    if [str(c).strip() for c in frame.columns] == first:
        frame = frame.iloc[1:].reset_index(drop=True)

    year_columns = [str(c) for c in frame.columns if YEAR_RE.search(str(c))]
    if len(year_columns) < 1:
        raise ValueError(
            "No year columns found. Put one column of line items first, then one column per year "
            "(for example FY2021, FY2022). Detected headers: " + ", ".join(map(str, frame.columns))
        )

    label_column = next((str(c) for c in frame.columns if str(c) not in year_columns), None)
    if label_column is None:
        raise ValueError(
            "No line-item column found. Detected headers: " + ", ".join(map(str, frame.columns))
        )

    def year_key(column: str) -> str:
        match = YEAR_RE.search(column)
        return f"FY{match.group(1)}" if match else column

    years = sorted({year_key(c) for c in year_columns})
    # Keep first column per year if the file has duplicates.
    deduped: dict[str, str] = {}
    for column in year_columns:
        deduped.setdefault(year_key(column), column)
    year_columns = [deduped[y] for y in years]

    labels = [str(v).strip() for v in frame[label_column].tolist()]
    unique_labels: list[str] = []
    seen: set[str] = set()
    for label in labels:
        if label and label.lower() not in {"nan", "none"} and label not in seen:
            unique_labels.append(label)
            seen.add(label)

    auto_mapping: dict[str, str] = {}
    for key, _display in STANDARD_ITEMS:
        aliases = ALIASES[key]
        for label in unique_labels:
            if _norm(label) in aliases:
                auto_mapping[key] = label
                break
    # Second pass: startswith, so "Revenue - Products" maps to revenue.
    for key, _display in STANDARD_ITEMS:
        if key in auto_mapping:
            continue
        aliases = ALIASES[key]
        for label in unique_labels:
            norm = _norm(label)
            if any(norm.startswith(a) and len(norm) <= len(a) + 12 for a in aliases):
                auto_mapping[key] = label
                break

    notes: list[str] = []
    if not auto_mapping:
        notes.append("No standard headers matched automatically. Map the line items manually.")
    return ParsedTable(frame, label_column, year_columns, years, unique_labels, auto_mapping, notes)


def apply_mapping(parsed: ParsedTable, mapping: dict[str, str]) -> dict:
    """Return data -> {item: {FYxxxx: value}} and a summary of what was found."""
    labels = parsed.frame[parsed.label_column].astype(str).str.strip().str.lower()
    label_set = {label.strip() for label in parsed.labels}
    values: dict[str, dict[str, float]] = {}
    missing: list[str] = []
    for key, _display in STANDARD_ITEMS:
        column = mapping.get(key)
        if not column or str(column).strip() not in label_set:
            missing.append(key)
            continue
        rows = parsed.frame[labels == str(column).strip().lower()]
        item: dict[str, float] = {}
        previous: float | None = None
        for year, source_col in zip(parsed.years, parsed.year_columns):
            number = _num(rows.iloc[0][source_col]) if len(rows) else None
            if number is None:
                number = previous if previous is not None else 0.0
            item[year] = float(number)
            previous = item[year]
        values[key] = item

    summary = {
        "years": parsed.years,
        "mapped": {k: v for k, v in mapping.items() if v},
        "missing": missing,
        "line_items": {
            key: {"values": {y: round(v, 2) for y, v in series.items()}}
            for key, series in values.items()
        },
    }
    return {"values": values, "summary": summary}

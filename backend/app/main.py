"""FastAPI entry point: upload, map, infer, generate, download."""
from __future__ import annotations

import math
import re
from datetime import date
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel, Field

from .assumptions import infer_assumptions
from .generators import dcf, lbo, ma, templates
from .parsing import STANDARD_ITEMS, apply_mapping, detect_table, read_table
from .store import FILES, MODELS
from .validation import validate_workbook

SECTORS = {
    "manufacturing": "Manufacturing",
    "retail": "Retail",
    "technology": "Technology",
    "services": "Services",
}
MODEL_TYPES = {
    "three_statement": "Three-Statement",
    "dcf": "DCF",
    "ma": "M&A Accretion/Dilution",
    "lbo": "LBO",
    "comps": "Comps",
    "precedents": "Precedent Transactions",
    "sotp": "SOTP",
    "budget": "Budget & Forecasting",
}
TEMPLATE_MODELS = {"comps", "precedents", "sotp"}

# Assumptions the caller may send in addition to the inferred ones.
EXTRA_ASSUMPTIONS = {
    "dividend_payout", "risk_free_rate", "equity_risk_premium", "beta", "pretax_cost_of_debt",
    "target_debt_weight", "terminal_growth", "exit_multiple", "diluted_shares", "current_price",
    "budget_buffer",
}

app = FastAPI(title="IB Model Generator", version="1.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class MapPayload(BaseModel):
    file_id: str
    mapping: dict[str, str] = Field(default_factory=dict)


class InferPayload(BaseModel):
    file_id: str
    mapping: dict[str, str] = Field(default_factory=dict)


class GeneratePayload(BaseModel):
    model_type: str
    sector: str
    file_id: str
    mapping: dict[str, str]
    assumptions: dict[str, float] = Field(default_factory=dict)
    forecast_years: int = 5
    target_file_id: str | None = None
    target_mapping: dict[str, str] | None = None
    deal_terms: dict = Field(default_factory=dict)
    company_name: str | None = None


def _get_file(file_id: str) -> dict:
    item = FILES.get(file_id)
    if item is None:
        raise HTTPException(404, "File not found in this session. Upload it again.")
    return item


def _parse_mapping(mapping: dict[str, str]) -> dict[str, str]:
    valid = {key for key, _ in STANDARD_ITEMS}
    clean = {}
    for key, column in (mapping or {}).items():
        if key not in valid:
            continue
        if column:
            clean[key] = column
    return clean


def _overlay(inferred: dict, supplied: dict) -> dict:
    allowed = set(inferred) | EXTRA_ASSUMPTIONS
    unknown = sorted(set(supplied or {}) - allowed)
    if unknown:
        raise HTTPException(400, f"Unknown assumption(s): {', '.join(unknown)}. "
                                 "Send only the fields returned by /infer-assumptions.")
    result = dict(inferred)
    for key, value in (supplied or {}).items():
        try:
            number = float(value)
        except (TypeError, ValueError):
            raise HTTPException(400, f"Assumption {key!r} is not a number.")
        if not math.isfinite(number):
            raise HTTPException(400, f"Assumption {key!r} must be a finite number.")
        result[key] = number
    return result


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/meta")
def meta():
    return {
        "model_types": [{"key": k, "label": v} for k, v in MODEL_TYPES.items()],
        "sectors": [{"key": k, "label": v} for k, v in SECTORS.items()],
        "standard_items": [{"key": k, "label": v} for k, v in STANDARD_ITEMS],
    }


@app.post("/upload")
async def upload(file: UploadFile = File(...)):
    content = await file.read()
    if not content:
        raise HTTPException(400, "The uploaded file is empty.")
    if len(content) > 20 * 1024 * 1024:
        raise HTTPException(413, "The file is larger than 20 MB.")
    try:
        frame = read_table(file.filename or "upload.csv", content)
        table = detect_table(frame)
    except ValueError as exc:
        raise HTTPException(400, str(exc))

    file_id = FILES.put({
        "filename": file.filename,
        "content": content,
        "table": table,
        "mapping": {},
        "values": None,
    })
    return {
        "file_id": file_id,
        "filename": file.filename,
        "columns": [str(c) for c in table.frame.columns],
        "line_item_column": table.label_column,
        "line_items": table.labels,
        "detected_years": table.years,
        "auto_mapping": table.auto_mapping,
        "standard_items": [{"key": k, "label": v} for k, v in STANDARD_ITEMS],
        "notes": table.notes,
    }


@app.post("/map-columns")
def map_columns(payload: MapPayload):
    item = _get_file(payload.file_id)
    mapping = _parse_mapping(payload.mapping) or dict(item["table"].auto_mapping)
    if not mapping.get("revenue"):
        raise HTTPException(400, "Map the Revenue line before continuing.")
    parsed = apply_mapping(item["table"], mapping)
    FILES.update(payload.file_id, mapping=mapping, values=parsed["values"])
    return {"file_id": payload.file_id, **parsed["summary"]}


@app.post("/infer-assumptions")
def infer(payload: InferPayload):
    item = _get_file(payload.file_id)
    mapping = _parse_mapping(payload.mapping) or item.get("mapping") or dict(item["table"].auto_mapping)
    if not mapping.get("revenue"):
        raise HTTPException(400, "Map the Revenue line before inferring assumptions.")
    parsed = apply_mapping(item["table"], mapping)
    result = infer_assumptions(parsed["values"])
    FILES.update(payload.file_id, mapping=mapping, values=parsed["values"])
    return {"file_id": payload.file_id, "missing": parsed["summary"]["missing"], **result}


def _friendly_company(name: str | None, filename: str | None) -> str:
    if name and name.strip():
        return name.strip()[:60]
    if filename:
        stem = Path(filename).stem
        return re.sub(r"[_-]+", " ", stem).title()[:60]
    return "Company"


@app.post("/generate")
def generate(payload: GeneratePayload):
    if payload.model_type not in MODEL_TYPES:
        raise HTTPException(400, f"Unknown model type. Choose one of: {', '.join(MODEL_TYPES)}.")
    if payload.sector not in SECTORS:
        raise HTTPException(
            400,
            "Only non-financial corporates are supported: manufacturing, retail, technology, services. "
            "Banks, insurers and REITs need a different statement structure.",
        )
    if not 3 <= payload.forecast_years <= 5:
        raise HTTPException(400, "forecast_years must be between 3 and 5.")

    item = _get_file(payload.file_id)
    mapping = _parse_mapping(payload.mapping) or item.get("mapping") or item["table"].auto_mapping
    if not mapping.get("revenue"):
        raise HTTPException(400, "Map the Revenue line before generating a model.")
    data = item.get("values")
    if not data or payload.mapping != item.get("mapping"):
        data = apply_mapping(item["table"], mapping)["values"]

    inferred = infer_assumptions(data)
    assumptions = _overlay(inferred["assumptions"], payload.assumptions)
    flags = list(inferred["flags"])

    company = _friendly_company(payload.company_name, item.get("filename"))
    meta = {
        "company_name": company,
        "filename": item.get("filename", "uploaded statements"),
        "forecast_years": payload.forecast_years,
        "sector": payload.sector,
        "diluted_shares": assumptions.get("diluted_shares", 100.0),
        "current_price": assumptions.get("current_price", 0.0),
    }
    deal = payload.deal_terms or {}

    try:
        if payload.model_type in {"three_statement", "dcf", "budget"}:
            content, facts = dcf.build(data, meta, assumptions, model_type=payload.model_type)
            required = ["Inputs", "IS", "BS", "CF", "Schedules", "Checks"]
            if payload.model_type in {"dcf", "budget"}:
                required += ["DCF", "Sensitivity"]
            if payload.model_type == "budget":
                required.append("Budget")
        elif payload.model_type == "lbo":
            content, facts = lbo.build(data, meta, assumptions, deal)
            required = ["Inputs", "Transaction", "Returns", "IS", "BS", "CF", "Debt",
                        "Sensitivity", "Checks"]
        elif payload.model_type == "ma":
            if not payload.target_file_id:
                raise HTTPException(400, "M&A needs a second file: upload the target's financials.")
            target_item = _get_file(payload.target_file_id)
            target_mapping = _parse_mapping(payload.target_mapping or {}) or target_item.get("mapping") \
                or target_item["table"].auto_mapping
            if not target_mapping.get("revenue"):
                raise HTTPException(400, "Map the target's Revenue line.")
            target_values = apply_mapping(target_item["table"], target_mapping)["values"]
            target_inferred = infer_assumptions(target_values)
            content, facts = ma.build(data, target_values, meta, assumptions,
                                      target_inferred["assumptions"], deal)
            required = ["Inputs", "Transaction Assumptions", "Sources & Uses", "Pro Forma IS",
                        "Accretion Dilution", "Sensitivity", "Checks"]
        else:
            builder = templates.TEMPLATES[payload.model_type]
            content, facts = builder(data, sorted(data.get("revenue") or next(iter(data.values()))),
                                     meta, assumptions)
            required = ["Historicals", "Checks"]
            if payload.model_type != "precedents":
                required.insert(0, "Inputs")
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc

    formula_sheets = ["IS", "BS", "CF"] if payload.model_type in {"three_statement", "dcf", "budget", "lbo"} else []
    if payload.model_type in TEMPLATE_MODELS:
        result = validate_workbook(content, {"periods": [], "checks": {}, "tolerance": 0.01},
                                   required, formula_sheets, blue_inputs=True)
        if not result.ok:
            raise HTTPException(422, {"error": "Workbook validation failed", "checks": [],
                                      "violations": result.violations})
        summary = result.summary()
        summary["template"] = True
    else:
        result = validate_workbook(content, facts, required, formula_sheets)
        summary = result.summary()
        if not result.ok:
            raise HTTPException(422, {
                "error": "Model validation failed. The file was not returned.",
                "checks": [c for c in result.checks if not c["passed"]],
                "violations": result.violations,
            })

    model_id = MODELS.put({
        "content": content,
        "filename": f"{payload.model_type}_{re.sub(r'[^A-Za-z0-9]+', '_', company).strip('_')}_{date.today()}.xlsx",
        "company": company,
    })
    return {
        "model_id": model_id,
        "download_url": f"/download/{model_id}",
        "filename": MODELS.get(model_id)["filename"],
        "checks_summary": summary,
        "assumptions": assumptions,
        "assumption_basis": inferred["basis"],
        "flags": flags,
        "company": company,
        "model_type": payload.model_type,
        "sector": payload.sector,
        "values": facts.get("values", {}),
    }


@app.get("/download/{file_id}")
def download(file_id: str):
    item = MODELS.get(file_id)
    if item is None:
        raise HTTPException(404, "That file is no longer in this session. Generate it again.")
    return Response(
        content=item["content"],
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{item["filename"]}"'},
    )


# Serve the built frontend when it exists (single-process deploy).
frontend_dist = Path(__file__).resolve().parents[2] / "frontend" / "dist"
if frontend_dist.is_dir():
    from fastapi.staticfiles import StaticFiles

    app.mount("/", StaticFiles(directory=str(frontend_dist), html=True), name="frontend")

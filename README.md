# IB Model Builder

Upload 3-5 years of financial statements. Download an Excel model with live formulas. Forecast horizon: 3-5 years.

Supported models:
- Three-Statement and DCF (boki)
- LBO (boki)
- M&A Accretion/Dilution (openpyxl)
- Comps, Precedent Transactions, SOTP (openpyxl templates, no invented peer data)
- Budget & Forecasting (boki)

MVP sectors: manufacturing, retail, technology, services. Banks, insurers and REITs are rejected.

## What the models guarantee

- Every forecast cell, roll-forward, linkage and subtotal is an Excel formula.
- All assumptions live once on the `Inputs` sheet, in blue font. Other sheets reference them.
- A `Checks` sheet holds live proof formulas:
  - balance sheet: assets - liabilities - equity
  - cash tie-out: CF ending cash - BS cash
  - retained earnings roll: prior RE + net income - dividends - ending RE
  - model-specific checks, such as sources = uses and the LBO exit bridge
- Non-zero proof values are formatted red.
- The workbook recalculates fully on load. LBO also enables iterative calculation (100 iterations, 0.001 change).
- The backend validates before returning a file: model checks must be zero, every proof must exist on `Checks` with a live formula, and forecast cells on IS/BS/CF must be formulas. On failure it returns an error JSON with the check name and period. No broken file is returned.

## Setup

Requires Python 3.11+ (3.12 tested) and Node 18+.

```bash
# backend
python3 -m venv .venv
source .venv/bin/activate
pip install -r backend/requirements.txt

# frontend
cd frontend
npm install
```

## Run

Two terminals:

```bash
# terminal 1 - API on :8000
source .venv/bin/activate
uvicorn backend.app.main:app --reload --port 8000

# terminal 2 - UI on :5173 (proxies to :8000)
cd frontend
npm run dev
```

Single-process option: build the UI, then FastAPI serves it at `/`.

```bash
cd frontend && npm run build && cd ..
uvicorn backend.app.main:app --port 8000
```

Open http://localhost:8000 (built UI) or http://localhost:5173 (dev UI).

## Deploy

The repo has a `Dockerfile` and a `render.yaml`. One container runs the API and serves the built UI. The server listens on `$PORT` (default 8000) with one worker, because uploaded files and generated workbooks live in memory.

Push the repo to GitHub, then on [Render](https://dashboard.render.com) choose **New → Blueprint** and pick the repo. Render reads `render.yaml` and builds the image. Free plan limits: 512 MB RAM, 0.1 CPU, sleeps after 15 minutes idle, about 1 minute to wake.

Run the same image anywhere Docker runs:

```bash
docker build -t ib-model-builder .
docker run -p 8000:8000 -e PORT=8000 ib-model-builder
```

Image notes:
- The UI is built in a first stage, so `frontend/dist` does not need to be committed.
- Keep `--workers 1`. Two workers would not see each other's uploads and downloads.
- A restart clears all uploaded files and workbooks. A user must upload again.

## Sample data

`sample_data/sample_financials.csv` is a five-year statement in millions.
`sample_data/sample_target.csv` is a smaller target for the M&A model.

Amounts are used as given. Keep every figure in the same currency and unit (the sample is $mm) and enter share counts in millions. Per-share values then come out in dollars.

## Sample flow with curl

```bash
# 1) Upload the primary statement
curl -s -F "file=@sample_data/sample_financials.csv" http://localhost:8000/upload
# -> {"file_id":"...","columns":[...],"detected_years":["FY2021",...],
#     "auto_mapping":{"revenue":"Revenue",...}, ...}

# 2) Map the columns (auto_mapping can be sent as-is)
curl -s -X POST http://localhost:8000/map-columns \
  -H 'Content-Type: application/json' \
  -d '{"file_id":"FILE_ID","mapping":{"revenue":"Revenue","cogs":"COGS","sga":"SG&A","rnd":"R&D","da":"D&A","interest":"Interest Expense","tax":"Income Tax","cash":"Cash","ar":"Accounts Receivable","inventory":"Inventory","ppe":"PP&E","ap":"Accounts Payable","debt":"Debt","equity":"Equity"}}'

# 3) Infer assumptions
curl -s -X POST http://localhost:8000/infer-assumptions \
  -H 'Content-Type: application/json' \
  -d '{"file_id":"FILE_ID","mapping":{ ...same mapping... }}'

# 4) Generate a DCF (override any assumption you want)
curl -s -X POST http://localhost:8000/generate \
  -H 'Content-Type: application/json' \
  -d '{
    "model_type":"dcf",
    "sector":"manufacturing",
    "file_id":"FILE_ID",
    "mapping":{ ...same mapping... },
    "assumptions":{"revenue_growth":0.08,"current_price":35,"diluted_shares":100},
    "forecast_years":5
  }'
# -> {"download_url":"/download/...","checks_summary":{...},"assumptions":{...}}

# 5) Download
curl -s -OJ http://localhost:8000/download/MODEL_ID
```

For M&A, add `target_file_id`, `target_mapping` and deal terms:

```bash
curl -s -X POST http://localhost:8000/generate \
  -H 'Content-Type: application/json' \
  -d '{
    "model_type":"ma","sector":"manufacturing",
    "file_id":"ACQUIRER_ID","mapping":{ ... },
    "target_file_id":"TARGET_ID","target_mapping":{ ... },
    "assumptions":{"tax_rate":0.22},
    "forecast_years":5,
    "deal_terms":{
      "acquirer_share_price":25,"acquirer_shares":100,
      "target_share_price":15,"target_shares":40,
      "offer_premium":0.30,"cash_mix":0.50,
      "synergy_run_rate":30,"phase_in_year1":0.40,"phase_in_year2":0.70,
      "new_debt_pct_ev":0.30,"new_debt_cost":0.07,
      "foregone_interest_rate":0.03,"fee_pct":0.02,
      "intangibles_pct":0.25,"amortization_life":10
    }
  }'
```

For LBO, send `entry_multiple`, `leverage`, `debt_cost`, `exit_year`, `exit_multiple` in `deal_terms`.

## API

| Method | Path | Purpose |
|---|---|---|
| POST | `/upload` | Store file in memory, detect years and auto-map headers |
| POST | `/map-columns` | Apply the standard-item -> uploaded-line-item mapping |
| POST | `/infer-assumptions` | Return inferred assumptions, basis text and fallback flags |
| POST | `/generate` | Build, validate and store the workbook |
| GET | `/download/{id}` | Return the `.xlsx` |
| GET | `/meta` | Model types, sectors and standard chart of accounts |

## Assumption inference

- Revenue growth: CAGR over available years, clamped to [0%, 30%]. One year: 5%.
- COGS, SG&A, R&D, D&A and capex as % of revenue: arithmetic average of available years.
- Capex: change in PP&E + D&A, divided by revenue, then averaged (capex is not in the uploaded chart).
- AR/revenue, inventory/COGS, AP/COGS: average of available years.
- Tax: average effective rate (tax / pre-tax income), clamped to [0%, 35%].
- Cost of debt: interest / average debt, clamped to [0%, 25%].
- Zero or negative denominators fall back to 0 and are listed in `flags`. No silent failures.
- `/generate` rejects unknown assumption keys and non-finite numbers instead of ignoring them.

## Model notes

- Three-Statement/DCF: Inputs, Historicals, IS, BS, CF, Schedules, DCF, Sensitivity, Checks. DCF has CAPM WACC on a target capital structure, mid-year discounting, both terminal value methods, cross-checks and two 2D grids (WACC x growth, WACC x exit multiple).
- LBO: Sources & Uses, multi-tranche debt with mandatory amortization and 100% excess cash sweep, exit bridge, MoIC, IRR and XIRR, entry x exit sensitivity plus a leverage x EBITDA growth IRR screen.
- M&A: offer analysis, Sources & Uses, pro forma income statement, accretion/dilution with verdict, algebraic breakeven synergy and maximum offer price, two sensitivity grids. Both files must end in the same fiscal year. Year-1 synergies are clamped to 25%-50% of run-rate, with full run-rate by year 3. An M&A deal analysis has no full balance sheet, so its Checks sheet verifies the transaction math (sources = uses, pro forma net income, breakeven, premium). The balance, cash and retained-earnings proofs run on the three-statement models.
- Comps/Precedents/SOTP are templates by design: peer, transaction and segment cells stay blank. Target metrics, medians, means, quartiles and implied values are formulas.

## Limits

- Files live in memory only; restarting the server clears them. There is no database.
- The preview uses SheetJS and is read-only.
- Excel's own recalculation is the source of truth. The backend validates its model values and formula presence; it does not recalculate the workbook with Excel.

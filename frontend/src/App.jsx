import React, { useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'

const MODEL_TYPES = [
  { key: 'three_statement', label: 'Three-Statement', hint: 'Integrated IS, BS and CF with live checks.' },
  { key: 'dcf', label: 'DCF', hint: 'Three-statement plus WACC, UFCF and two terminal value methods.' },
  { key: 'ma', label: 'M&A Accretion/Dilution', hint: 'Sources and uses, pro forma EPS, breakeven synergy.' },
  { key: 'lbo', label: 'LBO', hint: 'Tranched debt, 100% cash sweep, sponsor returns.' },
  { key: 'comps', label: 'Comps', hint: 'Blank peer table; target metrics from your file.' },
  { key: 'precedents', label: 'Precedent Transactions', hint: 'Blank transaction table with median multiples.' },
  { key: 'sotp', label: 'SOTP', hint: 'Segment table with multiples and a value bridge.' },
  { key: 'budget', label: 'Budget & Forecasting', hint: 'Forecast plus budget versus actual view.' },
]

const SECTORS = [
  { key: 'manufacturing', label: 'Manufacturing' },
  { key: 'retail', label: 'Retail' },
  { key: 'technology', label: 'Technology' },
  { key: 'services', label: 'Services' },
]

const STANDARD_ITEMS = [
  ['revenue', 'Revenue'], ['cogs', 'COGS'], ['sga', 'SG&A'], ['rnd', 'R&D'],
  ['da', 'D&A'], ['interest', 'Interest Expense'], ['tax', 'Tax'], ['cash', 'Cash'],
  ['ar', 'Accounts Receivable'], ['inventory', 'Inventory'], ['ppe', 'PP&E'],
  ['ap', 'Accounts Payable'], ['debt', 'Debt'], ['equity', 'Equity'],
]

const ASSUMPTION_FIELDS = [
  { key: 'revenue_growth', label: 'Revenue growth', pct: true, group: 'operating' },
  { key: 'cogs_pct', label: 'COGS % of revenue', pct: true, group: 'operating' },
  { key: 'sga_pct', label: 'SG&A % of revenue', pct: true, group: 'operating' },
  { key: 'rnd_pct', label: 'R&D % of revenue', pct: true, group: 'operating' },
  { key: 'da_pct', label: 'D&A % of revenue', pct: true, group: 'operating' },
  { key: 'capex_pct', label: 'Capex % of revenue', pct: true, group: 'operating' },
  { key: 'ar_pct', label: 'AR / revenue', pct: true, group: 'operating' },
  { key: 'inv_pct', label: 'Inventory / COGS', pct: true, group: 'operating' },
  { key: 'ap_pct', label: 'AP / COGS', pct: true, group: 'operating' },
  { key: 'tax_rate', label: 'Effective tax rate', pct: true, group: 'operating' },
  { key: 'debt_rate', label: 'Cost of debt', pct: true, group: 'operating' },
  { key: 'dividend_payout', label: 'Dividend payout % of net income', pct: true, group: 'operating', default: 0 },
  { key: 'risk_free_rate', label: 'Risk-free rate', pct: true, group: 'dcf', default: 0.0425 },
  { key: 'equity_risk_premium', label: 'Equity risk premium', pct: true, group: 'dcf', default: 0.055 },
  { key: 'beta', label: 'Levered beta', pct: false, group: 'dcf', default: 1.0 },
  { key: 'pretax_cost_of_debt', label: 'Pre-tax cost of debt', pct: true, group: 'dcf', default: 0.06 },
  { key: 'target_debt_weight', label: 'Target debt / total capital', pct: true, group: 'dcf', default: 0.2 },
  { key: 'terminal_growth', label: 'Terminal growth rate', pct: true, group: 'dcf', default: 0.025 },
  { key: 'exit_multiple', label: 'Exit EV / EBITDA multiple', pct: false, group: 'dcf', default: 8.0 },
  { key: 'diluted_shares', label: 'Diluted shares (millions)', pct: false, group: 'dcf', default: 100 },
  { key: 'current_price', label: 'Current share price', pct: false, group: 'dcf', default: 0 },
  { key: 'budget_buffer', label: 'Budget buffer over forecast', pct: true, group: 'other', default: 0.03 },
]

const DEAL_FIELDS = {
  ma: [
    { key: 'acquirer_share_price', label: 'Acquirer share price', step: '0.01' },
    { key: 'acquirer_shares', label: 'Acquirer diluted shares (millions)', step: '0.1' },
    { key: 'target_share_price', label: 'Target share price', step: '0.01' },
    { key: 'target_shares', label: 'Target diluted shares (millions)', step: '0.1' },
    { key: 'offer_premium', label: 'Offer premium', pct: true },
    { key: 'cash_mix', label: 'Cash consideration mix', pct: true },
    { key: 'synergy_run_rate', label: 'Run-rate synergies (pre-tax, $)', step: '0.1' },
    { key: 'phase_in_year1', label: 'Synergy phase-in, year 1', pct: true },
    { key: 'phase_in_year2', label: 'Synergy phase-in, year 2', pct: true },
    { key: 'fee_pct', label: 'Transaction fees (% of EV)', pct: true },
    { key: 'new_debt_pct_ev', label: 'New acquisition debt (% of EV)', pct: true },
    { key: 'new_debt_cost', label: 'New debt interest rate', pct: true },
    { key: 'foregone_interest_rate', label: 'Foregone interest on cash used', pct: true },
    { key: 'intangibles_pct', label: 'Intangibles (% of purchase price)', pct: true },
    { key: 'amortization_life', label: 'Intangible amortization life (years)', step: '1' },
  ],
  lbo: [
    { key: 'entry_multiple', label: 'Entry EV / LTM EBITDA', step: '0.1' },
    { key: 'leverage', label: 'Total leverage (x EBITDA)', step: '0.1' },
    { key: 'debt_cost', label: 'Senior debt cost', pct: true },
    { key: 'senior_share', label: 'Senior tranche share', pct: true },
    { key: 'sub_spread', label: 'Subordinated spread', pct: true },
    { key: 'exit_year', label: 'Exit year (hold period, 3-10)', step: '1' },
    { key: 'exit_multiple', label: 'Exit EV / EBITDA', step: '0.1' },
    { key: 'fee_pct', label: 'Fees (% of EV)', pct: true },
    { key: 'min_cash', label: 'Minimum cash (0 = 2% of revenue)', step: '1' },
    { key: 'mandatory_amort_pct', label: 'Mandatory amortization (% of initial)', pct: true },
  ],
}

const DEFAULT_DEAL = {
  ma: {
    acquirer_share_price: 25, acquirer_shares: 100, target_share_price: 15, target_shares: 40,
    offer_premium: 0.3, cash_mix: 0.5, synergy_run_rate: 10, phase_in_year1: 0.4,
    phase_in_year2: 0.7, fee_pct: 0.02, new_debt_pct_ev: 0.3, new_debt_cost: 0.07,
    foregone_interest_rate: 0.03, intangibles_pct: 0.25, amortization_life: 10,
  },
  lbo: {
    entry_multiple: 8.5, leverage: 5, debt_cost: 0.075, senior_share: 0.6, sub_spread: 0.02,
    exit_year: 5, exit_multiple: 9, fee_pct: 0.025, min_cash: 0, mandatory_amort_pct: 0.05,
  },
}

function StepHeader({ steps, step, go }) {
  return (
    <div className="steps">
      {steps.map((label, index) => (
        <button
          key={label}
          className={`step ${index === step ? 'active' : ''} ${index < step ? 'done' : ''}`}
          onClick={() => index <= step && go(index)}
          type="button"
        >
          <span>{index + 1}</span>
          {label}
        </button>
      ))}
    </div>
  )
}

function UploadBox({ label, hint, upload, accept = '.csv,.xlsx,.xlsm' }) {
  const inputRef = useRef(null)
  const [dragging, setDragging] = useState(false)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [name, setName] = useState('')

  async function handleFile(file) {
    if (!file) return
    setBusy(true)
    setError('')
    try {
      const body = new FormData()
      body.append('file', file)
      const response = await fetch('/upload', { method: 'POST', body })
      const data = await response.json()
      if (!response.ok) throw new Error(data.detail || 'Upload failed')
      setName(file.name)
      upload(data)
    } catch (err) {
      setError(err.message)
    } finally {
      setBusy(false)
    }
  }

  return (
    <div>
      <label className="field-label">{label}</label>
      <div
        className={`dropzone ${dragging ? 'dragging' : ''}`}
        onDragOver={(e) => { e.preventDefault(); setDragging(true) }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => { e.preventDefault(); setDragging(false); handleFile(e.dataTransfer.files[0]) }}
        onClick={() => inputRef.current?.click()}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => e.key === 'Enter' && inputRef.current?.click()}
      >
        <input
          ref={inputRef}
          type="file"
          accept={accept}
          hidden
          onChange={(e) => handleFile(e.target.files[0])}
        />
        <strong>{busy ? 'Reading file...' : name || 'Drop a file here, or click to choose'}</strong>
        <span>{hint}</span>
      </div>
      {error && <p className="error-text">{error}</p>}
    </div>
  )
}

export default function App() {
  const [step, setStep] = useState(0)
  const [modelType, setModelType] = useState('dcf')
  const [sector, setSector] = useState('manufacturing')
  const [primary, setPrimary] = useState(null)
  const [target, setTarget] = useState(null)
  const [mapping, setMapping] = useState({})
  const [targetMapping, setTargetMapping] = useState({})
  const [assumptions, setAssumptions] = useState({})
  const [inferred, setInferred] = useState({})
  const [basis, setBasis] = useState({})
  const [flags, setFlags] = useState([])
  const [missing, setMissing] = useState([])
  const [forecastYears, setForecastYears] = useState(5)
  const [dealTerms, setDealTerms] = useState(DEFAULT_DEAL.ma)
  const [result, setResult] = useState(null)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState(null)
  const [preview, setPreview] = useState(null)
  const [previewSheet, setPreviewSheet] = useState('Checks')

  const isMA = modelType === 'ma'
  const isLBO = modelType === 'lbo'
  const isTemplate = ['comps', 'precedents', 'sotp'].includes(modelType)
  const needsDeal = isMA || isLBO

  const steps = ['Model', 'Upload', 'Mapping', 'Assumptions', ...(needsDeal ? ['Deal terms'] : []), 'Download']

  useEffect(() => {
    if (isMA) setDealTerms(DEFAULT_DEAL.ma)
    if (isLBO) setDealTerms(DEFAULT_DEAL.lbo)
  }, [modelType])

  function reset() {
    setPrimary(null); setTarget(null); setMapping({}); setTargetMapping({})
    setAssumptions({}); setResult(null); setError(null); setPreview(null); setMissing([]); setStep(0)
  }

  function handleModelChange(key) {
    setModelType(key)
    setResult(null)
    setError(null)
  }

  async function goMapping(next = true) {
    if (!primary) return
    setBusy(true)
    setError(null)
    try {
      const mapBody = { file_id: primary.file_id, mapping }
      const mapRes = await fetch('/map-columns', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(mapBody),
      })
      const mapData = await mapRes.json()
      if (!mapRes.ok) throw new Error(mapData.detail || 'Mapping failed')

      if (isMA) {
        if (!target) throw new Error('Upload the target company statement for M&A.')
        const targetRes = await fetch('/map-columns', {
          method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ file_id: target.file_id, mapping: targetMapping }),
        })
        const targetData = await targetRes.json()
        if (!targetRes.ok) throw new Error(targetData.detail || 'Target mapping failed')
      }

      const infRes = await fetch('/infer-assumptions', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(mapBody),
      })
      const infData = await infRes.json()
      if (!infRes.ok) throw new Error(infData.detail || 'Could not infer assumptions')
      const merged = {}
      ASSUMPTION_FIELDS.forEach((field) => {
        merged[field.key] = infData.assumptions[field.key] ?? field.default ?? 0
      })
      setInferred(infData.assumptions)
      setAssumptions(merged)
      setBasis(infData.basis || {})
      setFlags(infData.flags || [])
      setMissing(infData.missing || [])
      setStep(3)
    } catch (err) {
      setError({ message: err.message })
    } finally {
      setBusy(false)
    }
  }

  function updateAssumption(key, raw, pct) {
    const number = Number(raw)
    setAssumptions((prev) => ({ ...prev, [key]: pct ? number / 100 : number }))
  }

  function resetAssumptions() {
    const merged = {}
    ASSUMPTION_FIELDS.forEach((field) => {
      merged[field.key] = inferred[field.key] ?? field.default ?? 0
    })
    setAssumptions(merged)
  }

async function generate() {
    if (!primary) return
    setBusy(true)
    setError(null)
    setPreview(null)
    try {
      const payload = {
        model_type: modelType,
        sector,
        file_id: primary.file_id,
        mapping,
        assumptions,
        forecast_years: forecastYears,
        deal_terms: needsDeal ? dealTerms : {},
        company_name: primary.filename.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' '),
      }
      if (isMA) {
        payload.target_file_id = target?.file_id
        payload.target_mapping = targetMapping
      }
      const response = await fetch('/generate', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload),
      })
      const data = await response.json()
      if (!response.ok) {
        const detail = data.detail
        const parsed = typeof detail === 'string' ? { message: detail } : detail
        setError({
          message: parsed?.error || parsed?.message || 'Generation failed',
          checks: parsed?.checks || [],
          violations: parsed?.violations || [],
        })
        return
      }
      setResult(data)
      setPreviewSheet('Checks')
      setStep(steps.length - 1)
      await loadPreview(data.download_url)
    } catch (err) {
      setError({ message: err.message })
    } finally {
      setBusy(false)
    }
  }

  async function loadPreview(url) {
    try {
      const response = await fetch(url)
      const buffer = await response.arrayBuffer()
      const wb = XLSX.read(buffer, { type: 'array' })
      setPreview({ wb, sheets: wb.SheetNames })
      setPreviewSheet(wb.SheetNames.includes('Checks') ? 'Checks' : wb.SheetNames[0])
    } catch (err) {
      setPreview({ error: err.message })
    }
  }

  const previewRows = useMemo(() => {
    if (!preview?.wb || !previewSheet) return []
    const sheet = preview.wb.Sheets[previewSheet]
    if (!sheet) return []
    return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', blankrows: false }).slice(0, 26)
  }, [preview, previewSheet])

  const visibleAssumptions = ASSUMPTION_FIELDS.filter((field) => {
    if (field.group === 'dcf') return ['dcf', 'three_statement'].includes(modelType)
    if (field.group === 'other') return modelType === 'budget'
    return true
  })

  const canContinueUpload = primary && (!isMA || target)
  const checks = result?.checks_summary?.checks || []
  const failedChecks = checks.filter((c) => !c.passed)

  return (
    <div className="app">
      <header className="topbar">
        <div>
          <h1>IB Model Builder</h1>
          <p>Upload statements. Get a live-formula Excel model.</p>
        </div>
        <span className="badge">Non-financial corporates only</span>
      </header>

      <StepHeader steps={steps} step={step} go={setStep} />

      <main className="panel">
        {error && (
          <div className="alert">
            <strong>{error.message}</strong>
            {error.checks?.length > 0 && (
              <ul>
                {error.checks.map((c, i) => (
                  <li key={i}>{c.name} — {c.period}: {c.value}</li>
                ))}
              </ul>
            )}
            {error.violations?.length > 0 && (
              <ul>
                {error.violations.map((v, i) => <li key={i}>{v}</li>)}
              </ul>
            )}
          </div>
        )}

        {step === 0 && (
          <section>
            <h2>Choose a model</h2>
            <div className="model-grid">
              {MODEL_TYPES.map((model) => (
                <button
                  type="button"
                  key={model.key}
                  className={`model-card ${modelType === model.key ? 'selected' : ''}`}
                  onClick={() => handleModelChange(model.key)}
                >
                  <strong>{model.label}</strong>
                  <span>{model.hint}</span>
                </button>
              ))}
            </div>
            <div className="row">
              <div>
                <label className="field-label" htmlFor="sector">Sector</label>
                <select id="sector" value={sector} onChange={(e) => setSector(e.target.value)}>
                  {SECTORS.map((s) => <option key={s.key} value={s.key}>{s.label}</option>)}
                </select>
              </div>
              <div>
                <label className="field-label" htmlFor="years">Forecast years</label>
                <input
                  id="years" type="number" min="3" max="5" value={forecastYears}
                  onChange={(e) => setForecastYears(Math.min(5, Math.max(3, Number(e.target.value) || 3)))}
                />
              </div>
            </div>
            <div className="actions">
              <button className="primary" onClick={() => setStep(1)} type="button">Continue</button>
            </div>
          </section>
        )}

        {step === 1 && (
          <section>
            <h2>Upload financial statements</h2>
            <p className="muted">Excel or CSV. One line-item column, then one column per year (FY2021...).</p>
            <UploadBox
              label="Primary company (3-5 years)"
              hint="The file is parsed in memory and never stored on disk."
              upload={(data) => {
                setPrimary(data)
                setMapping(data.auto_mapping || {})
                setResult(null)
              }}
            />
            {isMA && (
              <UploadBox
                label="Target company (3-5 years)"
                hint="Used for standalone net income, EBITDA and the deal multiples."
                upload={(data) => {
                  setTarget(data)
                  setTargetMapping(data.auto_mapping || {})
                }}
              />
            )}
            {!isMA && isTemplate && (
              <p className="note">This is a template. Peer and segment data stay blank for you to fill in.</p>
            )}
            <div className="actions">
              <button className="ghost" onClick={() => setStep(0)} type="button">Back</button>
              <button className="primary" disabled={!canContinueUpload} onClick={() => setStep(2)} type="button">
                Continue
              </button>
            </div>
          </section>
        )}

        {step === 2 && primary && (
          <section>
            <h2>Map the line items</h2>
            <p className="muted">Detected years: {primary.detected_years.join(', ')}</p>
            <div className="mapping-grid">
              {STANDARD_ITEMS.map(([key, label]) => (
                <div className="mapping-row" key={key}>
                  <label>{label}</label>
                  <select
                    value={mapping[key] || ''}
                    onChange={(e) => setMapping((prev) => ({ ...prev, [key]: e.target.value }))}
                  >
                    <option value="">— not mapped —</option>
                    {primary.line_items.map((item) => <option key={item} value={item}>{item}</option>)}
                  </select>
                </div>
              ))}
            </div>
            {isMA && target && (
              <>
                <h3>Target mapping</h3>
                <div className="mapping-grid">
                  {STANDARD_ITEMS.map(([key, label]) => (
                    <div className="mapping-row" key={key}>
                      <label>{label}</label>
                      <select
                        value={targetMapping[key] || ''}
                        onChange={(e) => setTargetMapping((prev) => ({ ...prev, [key]: e.target.value }))}
                      >
                        <option value="">— not mapped —</option>
                        {target.line_items.map((item) => <option key={item} value={item}>{item}</option>)}
                      </select>
                    </div>
                  ))}
                </div>
              </>
            )}
            <div className="actions">
              <button className="ghost" onClick={() => setStep(1)} type="button">Back</button>
              <button className="primary" disabled={busy || !mapping.revenue} onClick={goMapping} type="button">
                {busy ? 'Inferring...' : 'Continue'}
              </button>
            </div>
          </section>
        )}

        {step === 3 && (
          <section>
            <div className="spread">
              <h2>Assumptions</h2>
              <button className="ghost" type="button" onClick={resetAssumptions}>Reset to inferred</button>
            </div>
            <p className="muted">Blue fields are editable. They become blue input cells in Excel.</p>
            {missing.length > 0 && (
              <div className="note warn">
                <strong>Not mapped (treated as zero)</strong>
                <ul>{missing.map((item) => <li key={item}>{STANDARD_ITEMS.find(([key]) => key === item)?.[1] || item}</li>)}</ul>
              </div>
            )}
            <div className="assumption-groups">
              {['operating', 'dcf', 'other'].map((group) => {
                const fields = visibleAssumptions.filter((f) => f.group === group)
                if (!fields.length) return null
                return (
                  <div key={group} className="assumption-card">
                    <h3>{group === 'operating' ? 'Operating' : group === 'dcf' ? 'Valuation (DCF)' : 'Budget'}</h3>
                    {fields.map((field) => {
                      const value = assumptions[field.key] ?? field.default ?? 0
                      return (
                        <div className="assumption-row" key={field.key}>
                          <label title={basis[field.key] || ''}>{field.label}</label>
                          <div className="input-suffix">
                            <input
                              className="assumption-input"
                              type="number"
                              step={field.pct ? '0.01' : 'any'}
                              value={Number((field.pct ? value * 100 : value).toFixed(4))}
                              onChange={(e) => updateAssumption(field.key, e.target.value, field.pct)}
                            />
                            <span>{field.pct ? '%' : ''}</span>
                          </div>
                        </div>
                      )
                    })}
                  </div>
                )
              })}
            </div>
            {flags.length > 0 && (
              <div className="note warn">
                <strong>Fallbacks applied</strong>
                <ul>{flags.map((f, i) => <li key={i}>{f}</li>)}</ul>
              </div>
            )}
            <div className="actions">
              <button className="ghost" onClick={() => setStep(2)} type="button">Back</button>
              <button className="primary" onClick={() => setStep(needsDeal ? 4 : steps.length - 1)} type="button">
                Continue
              </button>
            </div>
          </section>
        )}

        {step === 4 && needsDeal && (
          <section>
            <h2>{isMA ? 'Deal terms' : 'LBO terms'}</h2>
            <div className="deal-grid">
              {DEAL_FIELDS[modelType].map((field) => (
                <div className="assumption-row" key={field.key}>
                  <label>{field.label}</label>
                  <div className="input-suffix">
                    <input
                      className="assumption-input"
                      type="number"
                      step={field.step || '0.01'}
                      value={field.pct
                        ? Number(((dealTerms[field.key] ?? 0) * 100).toFixed(4))
                        : dealTerms[field.key] ?? 0}
                      onChange={(e) => {
                        const number = Number(e.target.value)
                        setDealTerms((prev) => ({ ...prev, [field.key]: field.pct ? number / 100 : number }))
                      }}
                    />
                    <span>{field.pct ? '%' : ''}</span>
                  </div>
                </div>
              ))}
            </div>
            <p className="note">
              {isMA
                ? 'Synergy phase-in: year 1 and year 2 shares of run-rate; full run-rate from year 3.'
                : 'Attach the hold period as exit year. Debt is split senior/subordinated; excess cash sweeps 100%.'}
            </p>
            <div className="actions">
              <button className="ghost" onClick={() => setStep(3)} type="button">Back</button>
              <button className="primary" disabled={busy} onClick={generate} type="button">
                {busy ? 'Building model...' : 'Generate model'}
              </button>
            </div>
          </section>
        )}

        {step === steps.length - 1 && (
          <section>
            <h2>Preview and download</h2>
            {!result && (
              <>
                <p className="muted">Build the workbook. Checks must pass before download.</p>
                <div className="actions">
                  <button className="ghost" onClick={() => setStep(needsDeal ? 4 : 3)} type="button">Back</button>
                  <button className="primary" disabled={busy} onClick={generate} type="button">
                    {busy ? 'Building model...' : 'Generate model'}
                  </button>
                </div>
              </>
            )}
            {result && (
              <div className="result">
                <div className={`status ${result.checks_summary?.passed ? 'ok' : 'fail'}`}>
                  <strong>{result.checks_summary?.passed ? 'All checks passed' : 'Checks failed'}</strong>
                  <span>{result.filename}</span>
                  {result.checks_summary?.template && <span>Template: peer or segment rows are blank by design.</span>}
                </div>
                <table className="checks-table">
                  <thead><tr><th>Check</th><th>Period</th><th>Value</th><th>Status</th></tr></thead>
                  <tbody>
                    {checks.map((check, i) => (
                      <tr key={i} className={check.passed ? '' : 'bad'}>
                        <td>{check.name}</td>
                        <td>{check.period}</td>
                        <td>{Number(check.value).toLocaleString(undefined, { maximumFractionDigits: 4 })}</td>
                        <td>{check.passed ? 'OK' : 'FAIL'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                {failedChecks.length > 0 && (
                  <p className="error-text">Fix the failed checks before using this model.</p>
                )}

                <div className="preview-head">
                  <div>
                    <h3>Workbook preview (read-only)</h3>
                    <p className="muted">SheetJS preview. Formulas stay live in the downloaded file.</p>
                  </div>
                  <div className="actions inline">
                    <select value={previewSheet} onChange={(e) => setPreviewSheet(e.target.value)}>
                      {(preview?.sheets || []).map((name) => <option key={name} value={name}>{name}</option>)}
                    </select>
                    <a className="primary button" href={result.download_url} download>Download Excel</a>
                  </div>
                </div>
                <div className="preview-table">
                  <table>
                    <tbody>
                      {previewRows.map((row, i) => (
                        <tr key={i}>
                          {row.slice(0, 9).map((cell, j) => (
                            <td key={j} className={j === 0 ? 'label-cell' : ''}>
                              {typeof cell === 'number' ? cell.toLocaleString(undefined, { maximumFractionDigits: 2 }) : cell}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {previewRows.length === 0 && (
                    <p className="muted">{preview?.error ? `Preview unavailable: ${preview.error}` : 'No preview data.'}</p>
                  )}
                </div>
                <div className="actions">
                  <button className="ghost" onClick={() => setStep(needsDeal ? 4 : 3)} type="button">Edit inputs</button>
                  <button className="ghost" onClick={reset} type="button">Start over</button>
                </div>
              </div>
            )}
          </section>
        )}
      </main>
      <footer>
        <span>Files live in memory only. Excel opens with full recalculation on load.</span>
        <span>Model generation uses boki (3-statement, DCF, LBO) and openpyxl (M&A, templates).</span>
      </footer>
    </div>
  )
}

import { useCallback, useEffect, useRef, useState } from 'react'
import axios from 'axios'
import {
  Alert, Badge, Button, Card, Col, Container, Form, ListGroup, Modal, ProgressBar,
  Row, Spinner, Tab, Table, Tabs,
} from 'react-bootstrap'

const INITIAL_FORM = {
  sprint: '', startDate: '', endDate: '', asOf: '', llmEnabled: true,
  dayFirst: true, ignoreGate: false,
}
const FIELDS = {
  sprint: 'sprint', startDate: 'start_date', endDate: 'end_date',
  asOf: 'as_of', llmEnabled: 'llm_enabled', dayFirst: 'day_first',
}
const asNumber = (value, digits = 1) => Number(value || 0).toFixed(digits)
const asPercent = (value) => `${Math.round((value || 0) * 100)}%`

function errorText(value) {
  if (typeof value === 'string') return value
  if (value == null) return 'Request failed.'
  if (Array.isArray(value)) {
    return value.map(errorText).filter(Boolean).join('; ') || 'Request failed.'
  }
  if (typeof value === 'object') {
    if (typeof value.msg === 'string') {
      const loc = Array.isArray(value.loc)
        ? value.loc.filter((part) => part !== 'body').join('.') : ''
      return loc ? `${loc}: ${value.msg}` : value.msg
    }
    if (typeof value.message === 'string') return value.message
    return Object.entries(value).map(([key, item]) => `${key}: ${errorText(item)}`).join('; ') || 'Request failed.'
  }
  return String(value)
}

function LoadingOverlay({ state }) {
  if (!state) return null
  return (
    <div className="loading-overlay" role="status" aria-live="polite">
      <Card className="app-card loading-card">
        <Card.Body>
          <div className="d-flex align-items-center gap-3 mb-3">
            <Spinner animation="border" variant="primary" />
            <div>
              <div className="fw-semibold">{state.message}</div>
              <div className="text-muted small">Please keep this window open</div>
            </div>
          </div>
          <ProgressBar now={state.pct} label={`${state.pct}%`} animated />
        </Card.Body>
      </Card>
    </div>
  )
}

function KpiCard({ icon, label, value, tone = 'primary' }) {
  return (
    <Col xs={12} sm={6} lg={3} className="mb-3">
      <Card className="app-card kpi-card h-100">
        <Card.Body>
          <div className="d-flex justify-content-between align-items-start">
            <span className="kpi-label">{label}</span>
            <i className={`bi bi-${icon} fs-5 text-${tone}`} />
          </div>
          <div className="kpi-value mt-2">{value}</div>
        </Card.Body>
      </Card>
    </Col>
  )
}

function QualityPanel({ quality }) {
  if (!quality) return null
  const counts = quality.counts_by_code || {}
  const issues = quality.issues || []
  return (
    <>
      <div className="mb-3">
        <span className="text-muted small me-2">
          {quality.source_rows} source rows · {quality.skipped_rows} skipped · {quality.issue_count} issues
        </span>
        {Object.entries(counts).length === 0
          ? <Badge bg="success">No issues</Badge>
          : Object.entries(counts).map(([code, count]) => (
            <Badge bg="warning" text="dark" className="me-1 mb-1" key={code}>
              {code}: {count}
            </Badge>
          ))}
      </div>
      {issues.length > 0 && (
        <ListGroup className="issue-list">
          {issues.map((issue, index) => (
            <ListGroup.Item key={`${issue.code}-${issue.source_row}-${index}`} className="py-2">
              <div className="d-flex justify-content-between">
                <span className="issue-code">{issue.code}</span>
                <Badge bg={issue.severity === 'error' ? 'danger' : 'secondary'}>{issue.severity}</Badge>
              </div>
              <div className="small mt-1">{issue.message}</div>
              <div className="text-muted small">
                {issue.developer} / {issue.task}{issue.source_row ? ` · row ${issue.source_row}` : ''}
              </div>
            </ListGroup.Item>
          ))}
        </ListGroup>
      )}
    </>
  )
}

function DeveloperTable({ developers }) {
  return (
    <Table responsive hover className="mb-0 align-middle">
      <thead>
        <tr>
          <th>Developer</th><th>Tasks</th><th>Done</th><th>Blocked</th>
          <th>Completion</th><th>Hours</th><th>Est.</th><th>Remaining</th>
        </tr>
      </thead>
      <tbody>
        {(developers || []).map((dev) => (
          <tr key={dev.developer}>
            <td className="fw-semibold">{dev.developer}</td>
            <td>{dev.tasks}</td><td>{dev.done}</td><td>{dev.blocked}</td>
            <td><Badge bg={dev.completion_rate >= 0.75 ? 'success' : 'warning'}>
              {asPercent(dev.completion_rate)}
            </Badge></td>
            <td>{asNumber(dev.hours)}</td>
            <td>{asNumber(dev.estimate_hours)}</td>
            <td>{asNumber(dev.remaining_hours)}</td>
          </tr>
        ))}
      </tbody>
    </Table>
  )
}

const TASK_COLUMNS = [
  { key: 'developer', label: 'Developer', get: (task) => task.developer },
  { key: 'task', label: 'Task', get: (task) => task.task },
  { key: 'sprint', label: 'Sprint', get: (task) => task.sprint },
  { key: 'status', label: 'Status', get: (task) => task.status },
  { key: 'start_date', label: 'Start', get: (task) => task.start_date },
  { key: 'end_date', label: 'End', get: (task) => task.end_date },
  { key: 'hours', label: 'Hours', get: (task) => task.hours },
  { key: 'estimate_hours', label: 'Est.', get: (task) => task.estimate_hours },
  { key: 'remaining_hours', label: 'Remaining', get: (task) => task.remaining_hours },
]

function compareValues(a, b) {
  if (a == null || a === '') return b == null || b === '' ? 0 : 1
  if (b == null || b === '') return -1
  if (typeof a === 'number' && typeof b === 'number') return a - b
  return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' })
}

const TASK_PAGE_SIZE = 50

function TaskDetailTable({ tasks, reportId }) {
  const [developer, setDeveloper] = useState('')
  const [sprint, setSprint] = useState('')
  const [status, setStatus] = useState('')
  const [sort, setSort] = useState({ key: null, dir: 'asc' })
  const [page, setPage] = useState(0)
  const rows = tasks || []
  const developers = [...new Set(rows.map((task) => task.developer))].sort()
  const sprints = [...new Set(rows.map((task) => task.sprint).filter(Boolean))].sort()
  const visible = rows.filter((task) =>
    (!developer || task.developer === developer) &&
    (!sprint || task.sprint === sprint) &&
    (!status || task.status === status))
  const sorted = sort.key
    ? [...visible].sort((a, b) => {
      const column = TASK_COLUMNS.find((col) => col.key === sort.key)
      const result = compareValues(column.get(a), column.get(b))
      return sort.dir === 'asc' ? result : -result
    })
    : visible
  const toggleSort = (key) => {
    setSort((prev) =>
      prev.key === key ? { key, dir: prev.dir === 'asc' ? 'desc' : 'asc' } : { key, dir: 'asc' })
    setPage(0)
  }
  const changeFilter = (setter) => (event) => { setter(event.target.value); setPage(0) }
  const pageCount = Math.max(1, Math.ceil(sorted.length / TASK_PAGE_SIZE))
  const current = Math.min(page, pageCount - 1)
  const paged = sorted.slice(current * TASK_PAGE_SIZE, (current + 1) * TASK_PAGE_SIZE)
  const tone = (value) => value === 'Done' ? 'success'
    : value === 'Blocked' ? 'danger' : value === 'In-progress' ? 'primary' : 'secondary'
  return (
    <div className="mt-4">
      <div className="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-2">
        <strong>Task details <span className="text-muted small">({sorted.length})</span></strong>
        <div className="d-flex gap-2 flex-wrap">
          {reportId && (
            <Button size="sm" variant="outline-secondary" href={`/api/reports/${reportId}/tasks.csv`}>
              <i className="bi bi-download me-1" />CSV
            </Button>
          )}
          <Form.Select size="sm" value={developer} onChange={changeFilter(setDeveloper)}>
            <option value="">All developers</option>
            {developers.map((name) => <option key={name} value={name}>{name}</option>)}
          </Form.Select>
          <Form.Select size="sm" value={sprint} onChange={changeFilter(setSprint)}>
            <option value="">All sprints</option>
            {sprints.map((name) => <option key={name} value={name}>{name}</option>)}
          </Form.Select>
          <Form.Select size="sm" value={status} onChange={changeFilter(setStatus)}>
            <option value="">All statuses</option>
            {['To Do', 'In-progress', 'Done', 'Blocked'].map((value) =>
              <option key={value} value={value}>{value}</option>)}
          </Form.Select>
        </div>
      </div>
      <Table responsive hover size="sm" className="align-middle">
        <thead><tr>
          {TASK_COLUMNS.map((col) => (
            <th key={col.key}>
              <button type="button"
                className="btn btn-link btn-sm p-0 text-reset text-decoration-none fw-semibold"
                onClick={() => toggleSort(col.key)}
                aria-label={`Sort by ${col.label}`}>
                {col.label}{' '}
                <i className={`bi ${
                  sort.key !== col.key ? 'bi-arrow-down-up opacity-50'
                    : sort.dir === 'asc' ? 'bi-arrow-up' : 'bi-arrow-down'
                }`} />
              </button>
            </th>
          ))}
        </tr></thead>
        <tbody>
          {paged.map((task, index) => (
            <tr key={`${task.developer}-${task.task}-${current * TASK_PAGE_SIZE + index}`}>
              <td>{task.developer}</td><td className="fw-semibold">{task.task}</td>
              <td>{task.sprint || '—'}</td>
              <td><Badge bg={tone(task.status)}>{task.status}</Badge></td>
              <td>{task.start_date || '—'}</td><td>{task.end_date || '—'}</td>
              <td>{asNumber(task.hours)}</td>
              <td>{task.estimate_hours == null ? '—' : asNumber(task.estimate_hours)}</td>
              <td>{task.remaining_hours == null ? '—' : asNumber(task.remaining_hours)}</td>
            </tr>
          ))}
          {sorted.length === 0 && <tr><td colSpan={9} className="text-muted">No matching tasks</td></tr>}
        </tbody>
      </Table>
      {pageCount > 1 && (
        <div className="d-flex align-items-center justify-content-end gap-2 small text-muted">
          <span>Page {current + 1} of {pageCount}</span>
          <Button size="sm" variant="outline-secondary" disabled={current === 0}
            onClick={() => setPage((p) => Math.max(0, p - 1))}>Previous</Button>
          <Button size="sm" variant="outline-secondary" disabled={current >= pageCount - 1}
            onClick={() => setPage((p) => Math.min(pageCount - 1, p + 1))}>Next</Button>
        </div>
      )}
    </div>
  )
}

function SummaryPanel({ summaries, onSummarize, busy, selected, onToggle, developers, canSummarize }) {
  return (
    <div>
      <div className="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3">
        <div>
          <strong>Select developers to summarize</strong>
          <div className="text-muted small">Export always includes every developer.</div>
        </div>
        <Button variant="outline-primary" size="sm"
          disabled={busy || !developers?.length || !canSummarize}
          title={canSummarize ? '' : 'Upload a workbook to summarize (history reports have no source file)'}
          onClick={onSummarize}>
          {busy ? <Spinner size="sm" animation="border" /> : <i className="bi bi-stars me-1" />}
          Summarize selected
        </Button>
      </div>
      <div className="mb-3">
        {(developers || []).map((dev, index) => (
          <Form.Check
            inline
            type="checkbox"
            key={dev.developer}
            id={`dev-${index}`}
            label={dev.developer}
            checked={selected.includes(dev.developer)}
            onChange={() => onToggle(dev.developer)}
          />
        ))}
      </div>
      {summaries ? (
        Object.entries(summaries.summaries || {}).map(([name, summary]) => (
          <Card className="app-card mb-2" key={name}>
            <Card.Body>
              <div className="d-flex justify-content-between">
                <strong>{name}</strong>
                {summary.cached && <Badge bg="info">cached</Badge>}
              </div>
              <p className="mt-2 mb-2">{summary.executive_summary}</p>
              <div className="small">
                <strong>Highlights: </strong>{summary.highlights.join(' · ') || '—'}
              </div>
              <div className="small">
                <strong>Blockers / risks: </strong>{summary.blockers_risks.join(' · ') || '—'}
              </div>
            </Card.Body>
          </Card>
        ))
      ) : (
        <Alert variant="light" className="mb-0">No summaries yet. Select developers and click “Summarize selected”.</Alert>
      )}
    </div>
  )
}

function SettingsDialog({ show, onHide, settings, onSaved }) {
  const [form, setForm] = useState(settings || {})
  const [models, setModels] = useState([])
  const [connection, setConnection] = useState(null)
  const [error, setError] = useState(null)
  const [busy, setBusy] = useState(false)
  useEffect(() => {
    if (show) { setForm(settings || {}); setError(null); setModels([]); setConnection(null) }
  }, [settings, show])

  const update = (key, value) => setForm((prev) => ({ ...prev, [key]: value }))
  const test = async () => {
    setBusy(true); setError(null); setConnection(null)
    try {
      const payload = { ...form }
      if (payload.apiKey === '********') delete payload.apiKey
      const response = await axios.post('/api/settings/test', payload)
      setConnection(response.data)
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setBusy(false) }
  }
  const save = async () => {
    setBusy(true); setError(null)
    try {
      const payload = { ...form }
      if (payload.apiKey === '********') delete payload.apiKey
      await axios.put('/api/settings', payload)
      onSaved(); onHide()
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setBusy(false) }
  }
  const detect = async () => {
    setBusy(true); setError(null)
    try {
      const payload = { ...form }
      if (payload.apiKey === '********') delete payload.apiKey
      const response = await axios.post('/api/settings/models', payload)
      setModels(response.data.models)
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setBusy(false) }
  }
  const clearKey = async () => {
    setBusy(true); setError(null)
    try {
      await axios.put('/api/settings', { ...form, apiKey: '__CLEAR__' })
      onSaved()
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setBusy(false) }
  }

  return (
    <Modal show={show} onHide={onHide} size="lg">
      <Modal.Header closeButton><Modal.Title>Settings</Modal.Title></Modal.Header>
      <Modal.Body>
        {error && <Alert variant="danger">{error}</Alert>}
        <Row className="g-3">
          <Col md={6}>
            <Form.Group><Form.Label>LLM provider</Form.Label>
              <Form.Select value={form.llmProvider || 'ollama'} onChange={(e) => update('llmProvider', e.target.value)}>
                <option value="ollama">Ollama (local)</option>
                <option value="openai">OpenAI-compatible</option>
                <option value="azure_openai">Azure OpenAI</option>
                <option value="anthropic">Anthropic Claude</option>
                <option value="custom">Custom (OpenAI-compatible)</option>
              </Form.Select>
            </Form.Group>
          </Col>
          <Col md={6}>
            <Form.Group><Form.Label>Model / deployment</Form.Label>
              <Form.Control value={form.model || ''} placeholder="auto-detect if blank" onChange={(e) => update('model', e.target.value)} />
            </Form.Group>
          </Col>
          <Col md={8}>
            <Form.Group><Form.Label>Base URL</Form.Label>
              <Form.Control value={form.baseUrl || ''} onChange={(e) => update('baseUrl', e.target.value)} />
            </Form.Group>
          </Col>
          <Col md={4}>
            <Form.Group><Form.Label>API key</Form.Label>
              <Form.Control type="password" value={form.apiKey || ''} onChange={(e) => update('apiKey', e.target.value)} />
            </Form.Group>
          </Col>
          <Col md={4}><Form.Group><Form.Label>Temperature</Form.Label>
            <Form.Control type="number" step="0.1" value={form.temperature ?? 0.3} onChange={(e) => update('temperature', Number(e.target.value))} />
          </Form.Group></Col>
          <Col md={4}><Form.Group><Form.Label>Max tokens</Form.Label>
            <Form.Control type="number" value={form.maxTokens ?? 700} onChange={(e) => update('maxTokens', Number(e.target.value))} />
          </Form.Group></Col>
          <Col md={4}><Form.Group><Form.Label>Timeout (s)</Form.Label>
            <Form.Control type="number" value={form.requestTimeoutSeconds ?? 120} onChange={(e) => update('requestTimeoutSeconds', Number(e.target.value))} />
          </Form.Group></Col>
          <Col md={6}><Form.Group><Form.Label>Azure API version</Form.Label>
            <Form.Control value={form.apiVersion || ''} onChange={(e) => update('apiVersion', e.target.value)} />
          </Form.Group></Col>
          <Col md={6}><Form.Group><Form.Label>Output directory</Form.Label>
            <Form.Control value={form.outputDirectory || ''} onChange={(e) => update('outputDirectory', e.target.value)} />
          </Form.Group></Col>
          <Col md={12}><Form.Group><Form.Label>PPTX template path</Form.Label>
            <Form.Control value={form.pptTemplatePath || ''} onChange={(e) => update('pptTemplatePath', e.target.value)} />
          </Form.Group></Col>
          <Col md={12}>
            <Form.Check type="switch" label="Enable LLM summaries" checked={Boolean(form.llmEnabled)}
              onChange={(e) => update('llmEnabled', e.target.checked)} />
          </Col>
        </Row>
        <div className="d-flex align-items-center gap-2 mt-3 flex-wrap">
          <Button variant="outline-secondary" size="sm" disabled={busy} onClick={detect}>
            <i className="bi bi-search me-1" />Detect models
          </Button>
          <Button variant="outline-success" size="sm" disabled={busy} onClick={test}>
            <i className="bi bi-plug me-1" />Test connection
          </Button>
          <Button variant="outline-danger" size="sm" disabled={busy} onClick={clearKey}>
            <i className="bi bi-key me-1" />Clear key
          </Button>
          {connection && (
            <Badge bg={connection.ok ? 'success' : 'danger'}>{connection.message}</Badge>
          )}
          {models.length > 0 && (
            <div className="small">
              {models.slice(0, 8).map((m) => (
                <Badge bg="light" text="dark" className="me-1" key={m}>{m}</Badge>
              ))}
            </div>
          )}
        </div>
      </Modal.Body>
      <Modal.Footer>
        <Button variant="secondary" onClick={onHide}>Cancel</Button>
        <Button variant="primary" disabled={busy} onClick={save}>Save settings</Button>
      </Modal.Footer>
    </Modal>
  )
}

function ResultView({ result, summaries, onReset, onSummarize, summarizeBusy, selected, onToggle, developers, canSummarize }) {
  const totals = result.totals || {}
  const gate = result.quality_gate || {}
  return (
    <>
      <Alert variant={result.status === 'generated' ? 'success' : 'info'} className="app-card border-0">
        <div className="d-flex justify-content-between align-items-center flex-wrap gap-2">
          <div>
            <strong>{result.status === 'generated' ? 'Report ready' : 'Validation complete'}</strong>
            <div className="small text-muted">
              {result.sprint} · run {result.run_id} · generated {result.generated_at}
            </div>
            {Array.isArray(result.sprints) && result.sprints.length > 0 && (
              <div className="mt-2">
                {result.sprints.map((name) => (
                  <Badge bg="light" text="dark" className="me-1 mb-1 border" key={name}>
                    {name}
                  </Badge>
                ))}
              </div>
            )}
          </div>
          <div className="result-actions">
            {result.download_url && (
              <Button variant="primary" href={result.download_url}>
                <i className="bi bi-download me-1" />Download deck
              </Button>
            )}
            <Button variant="outline-secondary" onClick={onReset}>New report</Button>
          </div>
        </div>
      </Alert>
      {!gate.passed && (
        <Alert variant="warning">
          <strong>Quality gate blocking:</strong> {gate.violations.join('; ')}
          {gate.ignored && ' (overridden by user)'}
        </Alert>
      )}
      <Row>
        <KpiCard icon="list-check" label="Total tasks" value={totals.tasks} />
        <KpiCard icon="check2-circle" label="Completion" value={asPercent(totals.completion_rate)} tone="success" />
        <KpiCard icon="exclamation-triangle" label="Blocked" value={totals.blocked} tone="danger" />
        <KpiCard icon="clock-history" label="Logged hours" value={`${asNumber(totals.logged_hours)}h`} />
        <KpiCard icon="hourglass-split" label="Remaining" value={`${asNumber(totals.remaining_hours)}h`} tone="warning" />
        <KpiCard icon="graph-up" label="Velocity (h/day)" value={asNumber(totals.average_velocity, 2)} tone="info" />
      </Row>
      <Card className="app-card mt-3">
        <Card.Header className="bg-white border-0 pt-3"><strong>Details</strong></Card.Header>
        <Card.Body className="pt-0">
          <Tabs defaultActiveKey="tasks" className="mt-3">
            <Tab eventKey="tasks" title={<span><i className="bi bi-list-task me-1" />Tasks</span>}>
              <DeveloperTable developers={result.developers} />
              <TaskDetailTable tasks={result.tasks} reportId={result.report_id} />
            </Tab>
            <Tab eventKey="summary" title={<span><i className="bi bi-stars me-1" />Summary</span>}>
              <SummaryPanel
                summaries={summaries}
                onSummarize={onSummarize}
                busy={summarizeBusy}
                selected={selected}
                onToggle={onToggle}
                developers={developers || result.developers}
                canSummarize={canSummarize}
              />
            </Tab>
            <Tab eventKey="quality" title={<span><i className="bi bi-shield-check me-1" />Data quality</span>}>
              <div className="pt-3"><QualityPanel quality={result.data_quality} /></div>
            </Tab>
          </Tabs>
        </Card.Body>
      </Card>
    </>
  )
}

export default function App() {
  const [file, setFile] = useState(null)
  const [form, setForm] = useState(INITIAL_FORM)
  const [busy, setBusy] = useState(null)
  const [result, setResult] = useState(null)
  const [error, setError] = useState(null)
  const [health, setHealth] = useState(null)
  const [metricsData, setMetricsData] = useState(null)
  const [reports, setReports] = useState([])
  const [settings, setSettings] = useState(null)
  const [showSettings, setShowSettings] = useState(false)
  const [showAbout, setShowAbout] = useState(false)
  const [summaries, setSummaries] = useState(null)
  const [summarizeBusy, setSummarizeBusy] = useState(false)
  const [selected, setSelected] = useState([])
  const [progress, setProgress] = useState(null)
  const [refresh, setRefresh] = useState(0)
  const progressTimer = useRef(null)
  const llmTouched = useRef(false)
  useEffect(() => () => clearTimeout(progressTimer.current), [])

  const loadMeta = useCallback(() => {
    Promise.allSettled([
      axios.get('/api/health'), axios.get('/api/reports'), axios.get('/api/settings'),
      axios.get('/api/metrics'),
    ]).then(([h, r, s, m]) => {
      if (h.status === 'fulfilled') setHealth(h.value.data)
      if (r.status === 'fulfilled') setReports(r.value.data)
      if (s.status === 'fulfilled') {
        setSettings(s.value.data)
        if (!llmTouched.current) {
          setForm((prev) => ({ ...prev, llmEnabled: s.value.data.llmEnabled ?? true }))
        }
      }
      if (m.status === 'fulfilled') setMetricsData(m.value.data)
    })
  }, [])
  useEffect(() => { loadMeta() }, [loadMeta, refresh])

  const update = (key, value) => {
    if (key === 'llmEnabled') llmTouched.current = true
    setForm((prev) => ({ ...prev, [key]: value }))
  }
  const toggleDeveloper = (name) => setSelected((prev) => (
    prev.includes(name) ? prev.filter((item) => item !== name) : [...prev, name]
  ))

  const buildFormData = (includeGate = false, runId = null) => {
    const data = new FormData()
    if (file) data.append('file', file)
    if (runId) data.append('run_id', runId)
    Object.entries(FIELDS).forEach(([key, name]) => {
      const value = form[key]
      if (value !== '' && value !== null && value !== undefined) data.append(name, String(value))
    })
    if (includeGate && form.ignoreGate) data.append('ignore_quality_gate', 'true')
    return data
  }

  const submit = async (kind, includeGate = false) => {
    setError(null)
    if (progressTimer.current) { clearTimeout(progressTimer.current); progressTimer.current = null }
    if (!file) { setError('Choose an .xls or .xlsx workbook first.'); return }
    const endpoint = kind === 'validate' ? '/validate' : ''
    const runId = (typeof crypto !== 'undefined' && crypto.randomUUID)
      ? crypto.randomUUID() : String(Date.now())
    let source = null
    try {
      source = new EventSource(`/api/progress/${runId}`)
      source.onmessage = (event) => {
        try {
          const update = JSON.parse(event.data)
          setProgress({
            pct: update.percent ?? Math.round((update.fraction || 0) * 100),
            message: update.message,
          })
          if ((update.fraction || 0) >= 1) {
            source.close()
            source = null
          }
        } catch (_) { /* ignore malformed event */ }
      }
      source.onerror = () => {
        if (source) { source.close(); source = null }
      }
    } catch (_) { /* SSE unavailable; request still works */ }
    setProgress({ pct: 5, message: 'Starting...' })
    setBusy(kind)
    try {
      const response = await axios.post(`/api/reports${endpoint}`, buildFormData(includeGate, runId), {
        headers: { 'Content-Type': 'multipart/form-data' },
      })
      setResult(response.data)
      setSummaries(null)
      setSelected([])
      setRefresh((value) => value + 1)
      setProgress({ pct: 100, message: 'Done' })
    } catch (err) {
      const data = err.response?.data
      setError(errorText(data?.detail || data?.message || err.message))
      if (data?.data_quality) setResult(data)
      setProgress(null)
    } finally {
      if (source) source.close()
      setBusy(null)
      progressTimer.current = setTimeout(() => setProgress(null), 700)
    }
  }

  const summarize = async () => {
    setError(null)
    if (!file) { setError('Choose a workbook to summarize.'); return }
    setSummarizeBusy(true)
    try {
      const runId = (typeof crypto !== 'undefined' && crypto.randomUUID)
        ? crypto.randomUUID() : String(Date.now())
      const data = buildFormData(false, runId)
      if (selected.length) data.append('selected', selected.join(','))
      const response = await axios.post('/api/summarize', data, {
        headers: { 'Content-Type': 'multipart/form-data' },
      })
      setSummaries(response.data)
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setSummarizeBusy(false) }
  }

  const loadReport = async (reportId) => {
    setError(null); setBusy('view')
    try {
      const response = await axios.get(`/api/reports/${reportId}`)
      setResult(response.data); setSummaries(null); setSelected([]); setFile(null)
    } catch (err) {
      setError(errorText(err.response?.data?.detail || err.message))
    } finally { setBusy(null) }
  }

  const reset = () => {
    llmTouched.current = false
    setResult(null); setError(null); setFile(null)
    setForm({ ...INITIAL_FORM, llmEnabled: settings?.llmEnabled ?? true })
    setSummaries(null); setSelected([])
  }

  return (
    <>
      <LoadingOverlay state={progress} />
      <header className="app-header">
        <Container>
          <div className="d-flex justify-content-between align-items-center flex-wrap gap-2">
            <div>
              <h1 className="mb-1"><i className="bi bi-speedometer2 me-2" />Sprint Report Studio</h1>
              <div className="opacity-75">Executive rollups, effort metrics and AI insights from your Excel sprint data</div>
            </div>
            <div className="d-flex align-items-center gap-2">
              <Badge bg={health?.status === 'ok' ? 'light' : 'warning'} text="dark">
                <i className="bi bi-diagram-3 me-1" />
                {health?.status === 'ok' ? `API online · v${health.version}` : 'API unavailable'}
              </Badge>
              <Button variant="outline-light" size="sm" onClick={() => setShowSettings(true)}>
                <i className="bi bi-gear me-1" />Settings
              </Button>
              <Button variant="outline-light" size="sm" onClick={() => setShowAbout(true)}>About</Button>
              <Button variant="outline-light" size="sm" href="/docs" target="_blank">API docs</Button>
            </div>
          </div>
        </Container>
      </header>

      <Container>
        {error && (
          <Alert variant="danger" dismissible onClose={() => setError(null)}>
            <i className="bi bi-exclamation-octagon me-2" />{error}
          </Alert>
        )}

        <Card className="app-card">
          <Card.Header className="bg-white border-0 pt-3">
            <strong><i className="bi bi-upload me-2" />New sprint report</strong>
          </Card.Header>
          <Card.Body>
            <Form>
              <Form.Group className="mb-3">
                <Form.Label className="fw-semibold">Sprint workbook (.xls / .xlsx)</Form.Label>
                <div className="drop-zone">
                  <Form.Control type="file" accept=".xls,.xlsx"
                    onChange={(event) => setFile(event.target.files?.[0] || null)} />
                  <Form.Text className="text-muted">
                    Columns: Developer, Task, Sprint, Status, dates, Time Spent, optional estimates.
                  </Form.Text>
                </div>
              </Form.Group>
              <Row className="g-3">
                <Col md={6} lg={3}>
                  <Form.Group><Form.Label>Sprint</Form.Label>
                    <Form.Control placeholder="e.g. Sprint 12" value={form.sprint}
                      onChange={(e) => update('sprint', e.target.value)} /></Form.Group>
                </Col>
                <Col md={6} lg={3}>
                  <Form.Group><Form.Label>Start date</Form.Label>
                    <Form.Control type="date" value={form.startDate}
                      onChange={(e) => update('startDate', e.target.value)} /></Form.Group>
                </Col>
                <Col md={6} lg={3}>
                  <Form.Group><Form.Label>End date</Form.Label>
                    <Form.Control type="date" value={form.endDate}
                      onChange={(e) => update('endDate', e.target.value)} /></Form.Group>
                </Col>
                <Col md={6} lg={3}>
                  <Form.Group><Form.Label>As of (deterministic)</Form.Label>
                    <Form.Control type="date" value={form.asOf}
                      onChange={(e) => update('asOf', e.target.value)} /></Form.Group>
                </Col>
              </Row>
              <div className="d-flex flex-wrap gap-4 mt-3">
                <Form.Check type="switch" id="llm-switch" label="Use LLM insights"
                  checked={form.llmEnabled} onChange={(e) => update('llmEnabled', e.target.checked)} />
                <Form.Check type="switch" id="day-first-switch"
                  label="Ambiguous dates: day-first (dd-mm-yyyy)"
                  checked={form.dayFirst} onChange={(e) => update('dayFirst', e.target.checked)} />
                <Form.Check type="switch" id="gate-switch" label="Ignore quality gate"
                  checked={form.ignoreGate} onChange={(e) => update('ignoreGate', e.target.checked)} />
              </div>
              <div className="d-flex gap-2 mt-4 flex-wrap">
                <Button variant="outline-primary" disabled={Boolean(busy) || !file}
                  onClick={() => submit('validate')}>
                  <i className="bi bi-check2-square me-1" />Validate data
                </Button>
                <Button variant="primary" disabled={Boolean(busy) || !file}
                  onClick={() => submit('generate', true)}>
                  <i className="bi bi-file-earmark-bar-graph me-1" />Generate report
                </Button>
              </div>
            </Form>
          </Card.Body>
        </Card>

        {result && (
          <div className="mt-4">
            <ResultView
              result={result} summaries={summaries} onReset={reset}
              onSummarize={summarize} summarizeBusy={summarizeBusy}
              selected={selected} onToggle={toggleDeveloper}
              developers={result.developers} canSummarize={Boolean(file)}
            />
          </div>
        )}
        {reports.length > 0 && (
          <Card className="app-card mt-4">
            <Card.Header className="bg-white border-0 pt-3"><strong>Recent reports</strong></Card.Header>
            <ListGroup variant="flush">
              {reports.slice(0, 8).map((report) => (
                <ListGroup.Item key={report.report_id} className="d-flex justify-content-between align-items-center">
                  <div>
                    <div className="fw-semibold">{report.sprint || 'Sprint report'}</div>
                    <div className="text-muted small">{report.generated_at} · {report.tasks} tasks</div>
                  </div>
                  <div className="result-actions">
                    <Button size="sm" variant="outline-primary" onClick={() => loadReport(report.report_id)}>View</Button>
                    {report.download_url && (
                      <Button size="sm" variant="primary" href={report.download_url}>
                        <i className="bi bi-download" />
                      </Button>
                    )}
                  </div>
                </ListGroup.Item>
              ))}
            </ListGroup>
          </Card>
        )}
      </Container>

      <SettingsDialog show={showSettings} onHide={() => setShowSettings(false)}
        settings={settings} onSaved={loadMeta} />
      <Modal show={showAbout} onHide={() => setShowAbout(false)}>
        <Modal.Header closeButton><Modal.Title>About</Modal.Title></Modal.Header>
        <Modal.Body>
          <p className="mb-1"><strong>Sprint Report Studio</strong> v{health?.version || '1.1.0'}</p>
          <p className="text-muted small mb-2">Python reimplementation of the TaskManager reporting application.</p>
          <p className="mb-2">Developer: <strong>Arpit Sengar</strong></p>
          <p className="small text-muted mb-0">
            Uptime: {metricsData?.uptime_seconds ?? 0}s · API requests:{' '}
            {metricsData?.counters?.api_requests ?? 0} · Reports:{' '}
            {metricsData?.counters?.reports_generated ?? 0} · LLM calls:{' '}
            {metricsData?.counters?.llm_requests ?? 0} · Cache hits:{' '}
            {metricsData?.counters?.llm_cache_hits ?? 0} · Errors:{' '}
            {metricsData?.counters?.api_errors ?? 0}
          </p>
        </Modal.Body>
        <Modal.Footer><Button onClick={() => setShowAbout(false)}>Close</Button></Modal.Footer>
      </Modal>

      <footer className="text-center">
        Sprint Report Studio · Python FastAPI backend · React + Bootstrap UI
      </footer>
    </>
  )
}

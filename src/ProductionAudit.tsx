import { ChangeEvent, memo, useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { AlertTriangle, BarChart3, BookOpen, CheckCircle2, ChevronLeft, ChevronRight, Factory, FileSpreadsheet, Search, Trash2, Upload } from 'lucide-react'
import './production.css'
import './production-cards.css'

type Cell = string | number | boolean | Date | null | undefined
type RawRow = Record<string, Cell>
type Ingredient = 'farelo' | 'sorgo' | 'milho'
type ProductionRow = { id: number; date: string; time: string; type: string; cde: number; cdes: number; farelo: number; sorgo: number; milho: number }
type Baseline = Record<Ingredient, { median: number; mad: number; tolerance: number; samples: number }>
type Finding = { ingredient: Ingredient; kind: 'missing' | 'unexpected'; actual: number; expected: number; difference: number; tolerance: number }

const PAGE_SIZE = 50
const INGREDIENT_LABELS: Record<Ingredient, string> = { farelo: 'Farelo de soja', sorgo: 'Sorgo', milho: 'Milho' }
const normalize = (value: string) => value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '')
const clean = (value: Cell) => value == null ? '' : String(value).trim()
const parseNumber = (value: Cell) => {
  const text = clean(value).replace(/\s/g, '')
  const parsed = text.includes(',') ? Number(text.replace(/\./g, '').replace(',', '.')) : Number(text)
  return Number.isFinite(parsed) ? parsed : 0
}
const dateKey = (date: string) => {
  const br = date.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})/)
  if (br) {
    const year = br[3].length === 2 ? `20${br[3]}` : br[3]
    return `${year}-${br[1].padStart(2, '0')}-${br[2].padStart(2, '0')}`
  }
  return date.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
}
const monthKey = (date: string) => dateKey(date).slice(0, 7)
const formatDateBr = (date: string) => {
  const normalized = dateKey(date)
  if (!normalized) return date || '—'
  const [year, month, day] = normalized.split('-')
  return `${day}/${month}/${year.slice(-2)}`
}
const brDateToIso = (value: string) => {
  const match = value.match(/^(\d{2})\/(\d{2})\/(\d{2})$/)
  if (!match) return ''
  const year = 2000 + Number(match[3])
  const month = Number(match[2])
  const day = Number(match[1])
  const date = new Date(year, month - 1, day)
  return date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day ? `${year}-${match[2]}-${match[1]}` : ''
}
const maskBrDate = (value: string) => {
  const digits = value.replace(/\D/g, '').slice(0, 6)
  return digits.length <= 2 ? digits : digits.length <= 4 ? `${digits.slice(0, 2)}/${digits.slice(2)}` : `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4)}`
}
const productionGroupKey = (row: ProductionRow) => `${monthKey(row.date)}|${normalize(row.type)}`
const chronologyKey = (row: ProductionRow) => {
  const parts = row.time.split(':').map(value => value.padStart(2, '0'))
  return `${dateKey(row.date)}T${parts[0] || '00'}:${parts[1] || '00'}:${parts[2] || '00'}`
}
const formatMonth = (value: string) => {
  const [year, month] = value.split('-')
  return new Date(Number(year), Number(month) - 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' })
}
const formatKg = (value: number) => value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
const median = (values: number[]) => {
  if (!values.length) return 0
  const sorted = [...values].sort((a, b) => a - b)
  const middle = Math.floor(sorted.length / 2)
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2
}
const findCell = (row: RawRow, aliases: string[]) => {
  const key = Object.keys(row).find(name => aliases.includes(normalize(name)))
  return key ? row[key] : ''
}

const DB_NAME = 'auditoria-fabrica'
const STORE_NAME = 'datasets'

function openProductionDb() {
  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1)
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) request.result.createObjectStore(STORE_NAME)
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error)
  })
}

async function loadProductionData(): Promise<{ rows: ProductionRow[]; fileName: string } | null> {
  const db = await openProductionDb()
  return new Promise((resolve, reject) => {
    const request = db.transaction(STORE_NAME, 'readonly').objectStore(STORE_NAME).get('production')
    request.onsuccess = () => { const result = request.result || null; db.close(); resolve(result) }
    request.onerror = () => { db.close(); reject(request.error) }
  })
}

async function saveProductionData(data: { rows: ProductionRow[]; fileName: string }) {
  const db = await openProductionDb()
  return new Promise<void>((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readwrite')
    transaction.objectStore(STORE_NAME).put(data, 'production')
    transaction.oncomplete = () => { db.close(); resolve() }
    transaction.onerror = () => { db.close(); reject(transaction.error) }
  })
}

async function deleteProductionData() {
  const db = await openProductionDb()
  return new Promise<void>((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readwrite')
    transaction.objectStore(STORE_NAME).delete('production')
    transaction.oncomplete = () => { db.close(); resolve() }
    transaction.onerror = () => { db.close(); reject(transaction.error) }
  })
}

function BrDateField({ label, value, onChange }: { label: string; value: string; onChange: (value: string) => void }) {
  const [display, setDisplay] = useState(() => value ? formatDateBr(value) : '')
  useEffect(() => { setDisplay(value ? formatDateBr(value) : '') }, [value])
  return <label>{label}<input type="text" inputMode="numeric" maxLength={8} placeholder="dd/mm/aa" value={display} onChange={event => {
    const masked = maskBrDate(event.target.value)
    setDisplay(masked)
    if (!masked) onChange('')
    else if (masked.length === 8) {
      const iso = brDateToIso(masked)
      if (iso) onChange(iso)
    }
  }} onBlur={() => { if (display && !brDateToIso(display)) setDisplay(value ? formatDateBr(value) : '') }}/></label>
}

function ProductionAudit() {
  const inputRef = useRef<HTMLInputElement>(null)
  const [rows, setRows] = useState<ProductionRow[]>([])
  const [fileName, setFileName] = useState('')
  const [error, setError] = useState('')
  const [loading, setLoading] = useState(false)
  const [typeFilter, setTypeFilter] = useState('')
  const [ingredientFilter, setIngredientFilter] = useState<Ingredient | ''>('')
  const [statusFilter, setStatusFilter] = useState<'all' | 'anomaly' | 'normal'>('anomaly')

  const [monthFilter, setMonthFilter] = useState('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')
  const [search, setSearch] = useState('')
  const [page, setPage] = useState(1)

  useEffect(() => {
    loadProductionData().then(saved => {
      if (saved) { setRows(saved.rows); setFileName(saved.fileName) }
    }).catch(() => setError('Não foi possível recuperar a análise salva no navegador.'))
    localStorage.removeItem('auditoria-producao')
  }, [])

  const importFile = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return
    setLoading(true); setError('')
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true })
      const sheet = workbook.Sheets[workbook.SheetNames[0]]
      const data = XLSX.utils.sheet_to_json<RawRow>(sheet, { defval: '', raw: false })
      const parsed = data.map((row, id): ProductionRow => ({
        id,
        date: clean(findCell(row, ['dia', 'data'])),
        time: clean(findCell(row, ['hora', 'horario'])),
        type: clean(findCell(row, ['tipo', 'tiporacao', 'racao'])),
        cde: parseNumber(findCell(row, ['cde'])),
        cdes: parseNumber(findCell(row, ['cdes'])),
        farelo: parseNumber(findCell(row, ['farelo', 'farelodesoja'])),
        sorgo: parseNumber(findCell(row, ['sorgo'])),
        milho: parseNumber(findCell(row, ['milho'])),
      })).filter(row => row.date && row.type)
      if (!parsed.length) throw new Error('Nenhuma produção foi encontrada. Verifique as colunas DIA, HORA, TIPO, FARELO, SORGO e MILHO.')
      await saveProductionData({ rows: parsed, fileName: file.name })
      setRows(parsed); setFileName(file.name)
      window.dispatchEvent(new Event('auditoria-production-updated'))
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Não foi possível ler o arquivo de produção.')
    } finally { setLoading(false); event.target.value = '' }
  }

  const types = useMemo(() => [...new Set(rows.map(row => row.type))].sort(), [rows])
  const months = useMemo(() => [...new Set(rows.map(row => monthKey(row.date)).filter(Boolean))].sort().reverse(), [rows])
  const periodRows = useMemo(() => rows.filter(row => (!monthFilter || monthKey(row.date) === monthFilter) && (!startDate || dateKey(row.date) >= startDate) && (!endDate || dateKey(row.date) <= endDate)), [rows, monthFilter, startDate, endDate])

  const baselines = useMemo(() => {
    const result = new Map<string, Baseline>()
    types.forEach(type => {
      const sameType = periodRows.filter(row => row.type === type)
      const baseline = {} as Baseline
      ;(['farelo', 'sorgo', 'milho'] as Ingredient[]).forEach(ingredient => {
        const values = sameType.map(row => row[ingredient])
        const center = median(values)
        const mad = median(values.map(value => Math.abs(value - center)))
        baseline[ingredient] = { median: center, mad, tolerance: 0, samples: values.length }
      })
      result.set(type, baseline)
    })
    return result
  }, [periodRows, types])

  const analyzed = useMemo(() => {
    const findingsById = new Map<number, Finding[]>()
    const rowsByType = new Map<string, ProductionRow[]>()
    rows.forEach(row => {
      const key = normalize(row.type)
      rowsByType.set(key, [...(rowsByType.get(key) || []), row])
    })
    rowsByType.forEach(typeRows => {
      const ordered = [...typeRows].sort((left, right) => chronologyKey(left).localeCompare(chronologyKey(right)))
      const monthlyGroups = new Map<string, ProductionRow[]>()
      ordered.forEach(row => monthlyGroups.set(monthKey(row.date), [...(monthlyGroups.get(monthKey(row.date)) || []), row]))
      const stableStarts = new Map<Ingredient, number>()
      ;(['farelo', 'sorgo', 'milho'] as Ingredient[]).forEach(ingredient => {
        const start = ordered.findIndex((row, index) => {
          if (row[ingredient] <= 0) return false
          const window = ordered.slice(index, index + 10)
          const positiveCount = window.filter(item => item[ingredient] > 0).length
          return window.length >= 5 && positiveCount >= Math.ceil(window.length * .7)
        })
        stableStarts.set(ingredient, start)
      })
      ordered.forEach((row, rowIndex) => {
        const findings: Finding[] = []
        ;(['farelo', 'sorgo', 'milho'] as Ingredient[]).forEach(ingredient => {
          const stableStart = stableStarts.get(ingredient) ?? -1
          const transitionMonth = stableStart >= 0 ? monthKey(ordered[stableStart].date) : ''
          const sameMonth = monthlyGroups.get(monthKey(row.date)) || []
          const positiveUsage = sameMonth.map(item => item[ingredient]).filter(value => value > 0)
          const zeroCount = sameMonth.length - positiveUsage.length
          if (stableStart >= 0 && rowIndex >= stableStart) {
            if (row[ingredient] === 0) {
              const priorUsage = ordered.slice(0, rowIndex).map(item => item[ingredient]).filter(value => value > 0).slice(-5)
              const expected = median(priorUsage.length ? priorUsage : positiveUsage)
              findings.push({ ingredient, kind: 'missing', actual: 0, expected, difference: -expected, tolerance: 0 })
            }
          } else if (stableStart >= 0 && monthKey(row.date) === transitionMonth) {
            return
          } else if (positiveUsage.length > zeroCount && row[ingredient] === 0) {
            const expected = median(positiveUsage)
            findings.push({ ingredient, kind: 'missing', actual: 0, expected, difference: -expected, tolerance: 0 })
          } else if (zeroCount > positiveUsage.length && row[ingredient] > 0) {
            findings.push({ ingredient, kind: 'unexpected', actual: row[ingredient], expected: 0, difference: row[ingredient], tolerance: 0 })
          }
        })
        findingsById.set(row.id, findings)
      })
    })
    return rows.map(row => ({ row, findings: findingsById.get(row.id) || [] }))
  }, [rows])

  const visible = analyzed.filter(item => {
    const relevantFindings = ingredientFilter ? item.findings.filter(finding => finding.ingredient === ingredientFilter) : item.findings
    const hasAnomaly = relevantFindings.length > 0
    const matchesStatus = statusFilter === 'all' || (statusFilter === 'anomaly' ? hasAnomaly : !hasAnomaly)
    const matchesSearch = !search || normalize(`${item.row.type} ${item.row.date}`).includes(normalize(search))
    const matchesPeriod = (!monthFilter || monthKey(item.row.date) === monthFilter) && (!startDate || dateKey(item.row.date) >= startDate) && (!endDate || dateKey(item.row.date) <= endDate)
    return (!typeFilter || item.row.type === typeFilter) && matchesStatus && matchesSearch && matchesPeriod
  })
  const totalPages = Math.max(1, Math.ceil(visible.length / PAGE_SIZE))
  const pageRows = visible.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE)
  const anomalyRows = visible.filter(item => item.findings.length)
  const totalFindings = anomalyRows.reduce((total, item) => total + (ingredientFilter ? item.findings.filter(finding => finding.ingredient === ingredientFilter).length : item.findings.length), 0)
  const averageDeviation = totalFindings ? anomalyRows.reduce((total, item) => total + item.findings.filter(finding => !ingredientFilter || finding.ingredient === ingredientFilter).reduce((sum, finding) => sum + Math.abs(finding.difference), 0), 0) / totalFindings : 0
  const ingredientAverages = (['farelo', 'sorgo', 'milho'] as Ingredient[]).reduce((averages, ingredient) => {
    const expectedAtFailures = visible.flatMap(item => item.findings).filter(finding => finding.ingredient === ingredient).map(finding => finding.expected)
    const fallback = visible.map(item => baselines.get(item.row.type)?.[ingredient].median).filter((value): value is number => value !== undefined)
    const expectedValues = expectedAtFailures.length ? expectedAtFailures : fallback
    averages[ingredient] = expectedValues.length ? expectedValues.reduce((sum, value) => sum + value, 0) / expectedValues.length : 0
    return averages
  }, {} as Record<Ingredient, number>)
  const ingredientDifferences = (['farelo', 'sorgo', 'milho'] as Ingredient[]).reduce((totals, ingredient) => {
    const differences = visible.flatMap(item => item.findings).filter(finding => finding.ingredient === ingredient).map(finding => finding.difference)
    const excess = differences.filter(value => value > 0).reduce((sum, value) => sum + value, 0)
    const shortage = Math.abs(differences.filter(value => value < 0).reduce((sum, value) => sum + value, 0))
    totals[ingredient] = { excess, shortage, total: excess - shortage }
    return totals
  }, {} as Record<Ingredient, { excess: number; shortage: number; total: number }>)

  useEffect(() => { setPage(1) }, [typeFilter, ingredientFilter, statusFilter, monthFilter, startDate, endDate, search])
  useEffect(() => { if (page > totalPages) setPage(totalPages) }, [page, totalPages])

  const clearProduction = async () => {
    if (!window.confirm('Deseja remover o arquivo e toda a análise de produção?')) return
    await deleteProductionData(); setRows([]); setFileName(''); window.dispatchEvent(new Event('auditoria-production-updated'))
  }

  if (!rows.length) return <section className="production-empty"><div className="production-empty-icon"><Factory size={34}/></div><span className="eyebrow">CONFERÊNCIA DA FÁBRICA</span><h2>Importe o relatório de produção</h2><p>O arquivo deve conter DIA, HORA, TIPO, FARELO, SORGO e MILHO.</p><input ref={inputRef} hidden type="file" accept=".xls,.xlsx,.xlsm,.csv" onChange={importFile}/><button className="primary" disabled={loading} onClick={() => inputRef.current?.click()}><Upload size={18}/>{loading ? 'Analisando…' : 'Importar XLS ou CSV'}</button>{error && <div className="production-error"><AlertTriangle size={18}/>{error}</div>}</section>

  return <>
    <input ref={inputRef} hidden type="file" accept=".xls,.xlsx,.xlsm,.csv" onChange={importFile}/>
    <section className="production-file"><div><FileSpreadsheet size={22}/><span><strong>{fileName}</strong><small>{rows.length.toLocaleString('pt-BR')} produções carregadas</small></span></div><div><button className="secondary" onClick={() => inputRef.current?.click()}><Upload size={16}/>Substituir arquivo</button><button className="danger-button" onClick={clearProduction}><Trash2 size={16}/>Limpar produção</button></div></section>
    {error && <div className="production-error"><AlertTriangle size={18}/>{error}</div>}

    <section className="production-filters"><label>Tipo de ração<select value={typeFilter} onChange={event => setTypeFilter(event.target.value)}><option value="">Todos os tipos</option>{types.map(type => <option key={type}>{type}</option>)}</select></label><label>Ingrediente<select value={ingredientFilter} onChange={event => setIngredientFilter(event.target.value as Ingredient | '')}><option value="">Todos os ingredientes</option><option value="farelo">Farelo de soja</option><option value="sorgo">Sorgo</option><option value="milho">Milho</option></select></label><label>Resultado<select value={statusFilter} onChange={event => setStatusFilter(event.target.value as typeof statusFilter)}><option value="anomaly">Somente falhas</option><option value="normal">Somente normais</option><option value="all">Todos</option></select></label><label>Mês/ano<select value={monthFilter} onChange={event => setMonthFilter(event.target.value)}><option value="">Todos os períodos</option>{months.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select></label><BrDateField label="Data inicial" value={startDate} onChange={setStartDate}/><BrDateField label="Data final" value={endDate} onChange={setEndDate}/></section>

    <section className="production-stats"><article><Factory/><div><strong>{visible.length}</strong><span>Produções no filtro</span></div></article><article className="warning"><AlertTriangle/><div><strong>{totalFindings}</strong><span>Falhas de dosagem</span></div></article><article className="ok"><CheckCircle2/><div><strong>{new Set(visible.map(item => item.row.type)).size}</strong><span>Tipos de ração</span></div></article><article><BarChart3/><div><strong>{formatKg(averageDeviation)} kg</strong><span>Impacto médio</span></div></article></section>

    <section className="ingredient-average-cards"><article className="farelo"><span>Padrão médio de Farelo de soja</span><strong>{formatKg(ingredientAverages.farelo)} kg</strong><small>esperado por produção no filtro</small></article><article className="farelo difference"><span>Falhas de Farelo</span><strong>Falta: {formatKg(ingredientDifferences.farelo.shortage)} kg</strong><small>Uso inesperado: {formatKg(ingredientDifferences.farelo.excess)} kg</small></article><article className="sorgo"><span>Padrão médio de Sorgo</span><strong>{formatKg(ingredientAverages.sorgo)} kg</strong><small>esperado por produção no filtro</small></article><article className="sorgo difference"><span>Falhas de Sorgo</span><strong>Falta: {formatKg(ingredientDifferences.sorgo.shortage)} kg</strong><small>Uso inesperado: {formatKg(ingredientDifferences.sorgo.excess)} kg</small></article><article className="milho"><span>Padrão médio de Milho</span><strong>{formatKg(ingredientAverages.milho)} kg</strong><small>esperado por produção no filtro</small></article><article className="milho difference"><span>Falhas de Milho</span><strong>Falta: {formatKg(ingredientDifferences.milho.shortage)} kg</strong><small>Uso inesperado: {formatKg(ingredientDifferences.milho.excess)} kg</small></article></section>

    <section className="production-card"><div className="production-heading"><div><span className="eyebrow">ANÁLISE ESTATÍSTICA</span><h2>Conferência de consumo por batida</h2><p>Falhas identificadas pelo padrão de uso do ingrediente no mesmo mês e tipo de ração.</p></div><label><Search size={17}/><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar tipo ou data…"/></label></div><div className="production-table-wrap"><table><thead><tr><th>Data</th><th>Hora</th><th>Tipo de ração</th><th>Farelo</th><th>Sorgo</th><th>Milho</th><th>Resultado da análise</th></tr></thead><tbody>{pageRows.map(item => { const shownFindings = ingredientFilter ? item.findings.filter(finding => finding.ingredient === ingredientFilter) : item.findings; return <tr key={item.row.id} className={shownFindings.length ? 'production-anomaly-row' : ''}><td>{formatDateBr(item.row.date)}</td><td>{item.row.time || '—'}</td><td><strong>{item.row.type}</strong></td><td>{formatKg(item.row.farelo)}</td><td>{formatKg(item.row.sorgo)}</td><td>{formatKg(item.row.milho)}</td><td>{shownFindings.length ? <div className="finding-list">{shownFindings.map(finding => <span key={finding.ingredient}><AlertTriangle size={13}/><b>{INGREDIENT_LABELS[finding.ingredient]} {finding.kind === 'missing' ? 'não dosado:' : 'com uso inesperado:'}</b> {finding.kind === 'missing' ? <>usado 0,00 kg, deveria usar aproximadamente {formatKg(finding.expected)} kg</> : <>usado {formatKg(finding.actual)} kg, mas o padrão predominante do mês é zero</>}</span>)}</div> : <span className="production-ok"><CheckCircle2 size={14}/>Dentro do padrão</span>}</td></tr>})}</tbody></table></div>{!visible.length && <div className="production-no-results">Nenhuma produção encontrada para os filtros selecionados.</div>}<div className="production-pagination"><span>Página {page} de {totalPages} · {visible.length.toLocaleString('pt-BR')} resultado(s)</span><div><button disabled={page === 1} onClick={() => setPage(value => value - 1)}><ChevronLeft size={18}/></button><button disabled={page === totalPages} onClick={() => setPage(value => value + 1)}><ChevronRight size={18}/></button></div></div><footer className="production-method">O comportamento mensal dominante define a falha, com exceção de mudanças de fórmula cujo novo uso continue de forma estável nas produções seguintes.</footer></section>
  </>
}

export default memo(ProductionAudit)

import { ChangeEvent, DragEvent, useCallback, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { AlertTriangle, Boxes, Check, ChevronLeft, ChevronRight, Factory, FileSpreadsheet, Filter, PanelLeftClose, PanelLeftOpen, Pencil, ReceiptText, Scale, Search, Trash2, Upload, X } from 'lucide-react'
import XmlReconciliation from './XmlReconciliation'
import ProductionAudit from './ProductionAudit'
import SystemProductionReconciliation from './SystemProductionReconciliation'

type Cell = string | number | boolean | Date | null | undefined
type RawRow = Record<string, Cell>
export type Movement = {
  id: number
  productCode: string
  productDescription: string
  transactionCode: string
  document: string
  date: string
  quantity: string
  value: string
  direction: string
  warehouse: string
  stockBalance: string
  supplierCode: string
}
type TransactionMap = Record<string, string>

const DEFAULT_TRANSACTIONS: TransactionMap = {
  '90200': 'Saldo inicial',
  '90220': 'Entrada NF',
  '90204': 'Entrada acerto de estoque',
  '90237': 'Transferência produto depósito',
  '90241': 'Estorno de consumo produtivo',
  '90250': 'Saída por requisição',
  '90251': 'Saída produtivo',
  '90270': 'Saída NF (faturamento)',
  '90288': 'Transferência produto depósito',
  '90285': 'Valor movimentado de milho',
  '90254': 'Saída acerto de estoque',
}
const PAGE_SIZE = 25

const clean = (value: Cell) => value == null ? '' : String(value).trim()
const normalize = (text: string) => text.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '')
const parseNumber = (value: string) => {
  const sanitized = value.replace(/\s/g, '')
  const parsed = sanitized.includes(',')
    ? Number(sanitized.replace(/\./g, '').replace(',', '.'))
    : Number(sanitized)
  return Number.isFinite(parsed) ? parsed : 0
}
const formatQuantity = (value: number) => value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 5 })
const dateKey = (date: string) => {
  const br = date.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/)
  if (br) return `${br[3]}-${br[2].padStart(2, '0')}-${br[1].padStart(2, '0')}`
  return date.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
}
const monthKey = (date: string) => dateKey(date).slice(0, 7)
const formatDateBr = (date: string) => {
  const normalized = dateKey(date)
  if (!normalized) return date || '—'
  const [year, month, day] = normalized.split('-')
  return `${day}/${month}/${year.slice(-2)}`
}
const formatMonth = (value: string) => {
  const [year, month] = value.split('-')
  return new Date(Number(year), Number(month) - 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' })
}

function findValue(row: RawRow, aliases: string[], fallbackIndex: number): Cell {
  const keys = Object.keys(row)
  const key = keys.find(k => aliases.includes(normalize(k)))
  return key ? row[key] : row[keys[fallbackIndex]]
}

function findSupplierCode(row: RawRow): Cell {
  const keys = Object.keys(row)
  const normalizedKeys = keys.map(key => ({ key, normalized: normalize(key) }))
  const exact = normalizedKeys.find(item => ['fornecedor', 'codigofornecedor', 'codfornecedor', 'codforn', 'codfornec'].includes(item.normalized))
  const coded = normalizedKeys.find(item => item.normalized.includes('fornec') && (item.normalized.includes('cod') || item.normalized.includes('codigo')))
  const supplier = normalizedKeys.find(item => item.normalized.includes('fornec'))
  const key = exact?.key || coded?.key || supplier?.key || keys[18]
  return key ? row[key] : ''
}

function readTransactions(): TransactionMap {
  try {
    const saved = localStorage.getItem('auditoria-transacoes')
    return saved ? { ...DEFAULT_TRANSACTIONS, ...JSON.parse(saved) } : DEFAULT_TRANSACTIONS
  } catch { return DEFAULT_TRANSACTIONS }
}

function readSavedSpreadsheet(): { rows: Movement[]; fileName: string; sheetName: string } {
  try {
    const saved = localStorage.getItem('auditoria-planilha')
    return saved ? JSON.parse(saved) : { rows: [], fileName: '', sheetName: '' }
  } catch { return { rows: [], fileName: '', sheetName: '' } }
}

function App() {
  const [savedSpreadsheet] = useState(readSavedSpreadsheet)
  const inputRef = useRef<HTMLInputElement>(null)
  const [rows, setRows] = useState<Movement[]>(savedSpreadsheet.rows)
  const [fileName, setFileName] = useState(savedSpreadsheet.fileName)
  const [sheetName, setSheetName] = useState(savedSpreadsheet.sheetName)
  const [error, setError] = useState('')
  const [loading, setLoading] = useState(false)
  const [dragging, setDragging] = useState(false)
  const [search, setSearch] = useState('')
  const [transactionFilter, setTransactionFilter] = useState('')
  const [directionFilter, setDirectionFilter] = useState('')
  const [monthFilter, setMonthFilter] = useState('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')
  const [page, setPage] = useState(1)
  const [transactions, setTransactions] = useState<TransactionMap>(readTransactions)
  const [editingCode, setEditingCode] = useState<string | null>(null)
  const [editingName, setEditingName] = useState('')
  const [activeTab, setActiveTab] = useState<'movements' | 'reconciliation' | 'production' | 'systemProduction'>('movements')
  const [sidebarCollapsed, setSidebarCollapsed] = useState(() => window.innerWidth < 1000)
  const requestSpreadsheet = useCallback(() => inputRef.current?.click(), [])

  const importFile = async (file?: File) => {
    if (!file) return
    if (!/\.(xlsx|xls|xlsm|csv)$/i.test(file.name)) {
      setError('Formato não aceito. Selecione um arquivo XLS, XLSX, XLSM ou CSV.')
      return
    }
    setLoading(true); setError('')
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true })
      const firstSheet = workbook.SheetNames[0]
      const data = XLSX.utils.sheet_to_json<RawRow>(workbook.Sheets[firstSheet], { defval: '', raw: false })
      if (!data.length) throw new Error('A primeira aba não possui registros.')
      const parsed = data.map((row, id): Movement => ({
        id,
        productCode: clean(findValue(row, ['produto', 'codigoproduto', 'codproduto'], 2)),
        productDescription: clean(findValue(row, ['descricaoproduto', 'descricao'], 29)),
        transactionCode: clean(findValue(row, ['trans', 'transacao', 'codigotransacao'], 11)),
        document: clean(findValue(row, ['documento', 'numerodocumento', 'nrodocumento'], 14)),
        date: clean(findValue(row, ['data', 'datamovimento'], 4)),
        quantity: clean(findValue(row, ['qtdemov', 'quantidademov', 'quantidade'], 15)),
        value: clean(findValue(row, ['valormov', 'valormovimento'], 16)),
        direction: clean(findValue(row, ['es', 'entrada saida'], 24)),
        warehouse: clean(findValue(row, ['deposito'], 6)),
        stockBalance: clean(findValue(row, ['qtdeest', 'quantidadeestoque', 'saldoestoque'], 30)),
        supplierCode: clean(findSupplierCode(row)),
      })).filter(r => r.productCode || r.productDescription)
      if (!parsed.length) throw new Error('Não foram encontrados produtos. Confira se a coluna C contém o código do produto.')
      setRows(parsed); setFileName(file.name); setSheetName(firstSheet); setPage(1)
      try { localStorage.setItem('auditoria-planilha', JSON.stringify({ rows: parsed, fileName: file.name, sheetName: firstSheet })) } catch { /* A planilha continua disponível durante a sessão. */ }
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Não foi possível ler a planilha.')
    } finally { setLoading(false); setDragging(false) }
  }

  const monthOptions = useMemo(() => [...new Set(rows.map(row => monthKey(row.date)).filter(Boolean))].sort().reverse(), [rows])
  const transactionOptions = useMemo(() => [...new Set(rows.map(r => r.transactionCode).filter(Boolean))].sort(), [rows])
  const filtered = useMemo(() => {
    const term = normalize(search)
    return rows.filter(row => (!term || normalize(`${row.productCode} ${row.productDescription}`).includes(term)) &&
      (!transactionFilter || row.transactionCode === transactionFilter) && (!directionFilter || row.direction === directionFilter) &&
      (!monthFilter || monthKey(row.date) === monthFilter) && (!startDate || dateKey(row.date) >= startDate) &&
      (!endDate || dateKey(row.date) <= endDate))
  }, [rows, search, transactionFilter, directionFilter, monthFilter, startDate, endDate])
  const unknownCodes = useMemo(() => [...new Set(filtered.map(r => r.transactionCode).filter(code => code && !transactions[code]))].sort(), [filtered, transactions])
  const products = useMemo(() => new Set(filtered.map(r => r.productCode)).size, [filtered])


  const transactionSummary = useMemo(() => {
    const grouped = new Map<string, { code: string; entries: number; exits: number; movements: number }>()
    filtered.forEach(row => {
      const code = row.transactionCode || 'Sem código'
      const item = grouped.get(code) || { code, entries: 0, exits: 0, movements: 0 }
      const quantity = parseNumber(row.quantity)
      if (row.direction.toUpperCase() === 'E') item.entries += quantity
      else if (row.direction.toUpperCase() === 'S') item.exits += quantity
      item.movements += 1
      grouped.set(code, item)
    })
    return [...grouped.values()].sort((a, b) => a.code.localeCompare(b.code))
  }, [filtered])
  const summaryTotals = useMemo(() => transactionSummary.reduce((total, item) => ({
    entries: total.entries + item.entries,
    exits: total.exits + item.exits,
  }), { entries: 0, exits: 0 }), [transactionSummary])
  const pages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE))
  const visible = filtered.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE)

  const updateFilters = (setter: (value: string) => void) => (event: ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
    setter(event.target.value); setPage(1)
  }
  const startEdit = (code: string) => { setEditingCode(code); setEditingName(transactions[code] || '') }
  const saveTransaction = () => {
    if (!editingCode || !editingName.trim()) return
    const updated = { ...transactions, [editingCode]: editingName.trim() }
    setTransactions(updated)
    localStorage.setItem('auditoria-transacoes', JSON.stringify(updated))
    setEditingCode(null)
  }
  const reset = () => { setRows([]); setFileName(''); setSheetName(''); setSearch(''); setTransactionFilter(''); setDirectionFilter(''); setMonthFilter(''); setStartDate(''); setEndDate(''); localStorage.removeItem('auditoria-planilha') }
  const onDrop = (event: DragEvent) => { event.preventDefault(); importFile(event.dataTransfer.files[0]) }
  const clearAllData = () => {
    if (!window.confirm('Deseja apagar a planilha, todos os XMLs e as transações cadastradas? Esta ação não pode ser desfeita.')) return
    Object.keys(localStorage).filter(key => key.startsWith('auditoria-')).forEach(key => localStorage.removeItem(key))
    const request = indexedDB.deleteDatabase('auditoria-fabrica')
    request.onsuccess = () => window.location.reload()
    request.onerror = () => window.location.reload()
    request.onblocked = () => window.location.reload()
  }

  return <div className={`app-shell ${sidebarCollapsed ? 'sidebar-collapsed' : ''}`}>
    <button className="sidebar-toggle" onClick={() => setSidebarCollapsed(value => !value)} title={sidebarCollapsed ? 'Abrir menu' : 'Recolher menu'} aria-label={sidebarCollapsed ? 'Abrir menu' : 'Recolher menu'}>{sidebarCollapsed ? <PanelLeftOpen size={20}/> : <PanelLeftClose size={20}/>}</button>
    <aside className="sidebar">
      <div className="brand"><div className="brand-mark"><Boxes size={22}/></div><div><strong>Auditoria</strong><span>Fábrica de Ração</span></div></div>
      <nav><button className={activeTab === 'movements' ? 'nav-active' : ''} onClick={() => setActiveTab('movements')} title="Movimentações"><FileSpreadsheet size={19}/><span>Movimentações</span></button><button className={activeTab === 'reconciliation' ? 'nav-active' : ''} onClick={() => setActiveTab('reconciliation')} title="Conciliação Entrada NF"><ReceiptText size={19}/><span>Conciliação Entrada NF</span></button><button className={activeTab === 'production' ? 'nav-active' : ''} onClick={() => setActiveTab('production')} title="Conferência Fábrica — Produção"><Factory size={19}/><span>Conferência Produção</span></button><button className={activeTab === 'systemProduction' ? 'nav-active' : ''} onClick={() => setActiveTab('systemProduction')} title="Produção x Sistema"><Scale size={19}/><span>Produção x Sistema</span></button></nav>
      <div className="sidebar-note"><strong>Conciliação de estoque</strong><p>Baseada no código único do produto informado na coluna C.</p></div>
    </aside>

    <main>
      <header><div><span className="eyebrow">CONTROLE INTERNO</span><h1>{activeTab === 'movements' ? 'Movimentações de estoque' : activeTab === 'reconciliation' ? 'Conciliação Entrada NF' : activeTab === 'production' ? 'Conferência Fábrica — Produção' : 'Conciliação Produção x Sistema'}</h1><p>{activeTab === 'movements' ? 'Importe, pesquise e classifique os dados da fábrica.' : activeTab === 'reconciliation' ? 'Compare as entradas do estoque com os itens das notas fiscais.' : activeTab === 'production' ? 'Identifique desvios no consumo de ingredientes por tipo de ração.' : 'Compare o consumo da produção com as movimentações e saldos do sistema.'}</p></div>
        {rows.length > 0 && <div className="header-actions">{activeTab === 'movements' && <button className="secondary" onClick={() => inputRef.current?.click()}><Upload size={17}/>Nova importação</button>}<button className="danger-button" onClick={clearAllData}><Trash2 size={17}/>Limpar tudo</button></div>}
      </header>

      <input ref={inputRef} hidden type="file" accept=".xls,.xlsx,.xlsm,.csv" onChange={e => importFile(e.target.files?.[0])}/>
      <section className="tab-panel" hidden={activeTab !== 'movements'}>{!rows.length ? <section className="upload-section">
        <div className={`dropzone ${dragging ? 'dragging' : ''}`} onDragOver={e => {e.preventDefault(); setDragging(true)}} onDragLeave={() => setDragging(false)} onDrop={onDrop}>
          <div className="upload-icon"><Upload size={28}/></div>
          <h2>{loading ? 'Lendo planilha…' : 'Importe a planilha de movimentações'}</h2>
          <p>Arraste o arquivo para cá ou selecione no computador.</p>
          <button className="primary" disabled={loading} onClick={() => inputRef.current?.click()}><FileSpreadsheet size={18}/>Selecionar planilha</button>
          <span className="formats">Formatos aceitos: XLS, XLSX, XLSM e CSV</span>
        </div>
        <div className="mapping-help"><div><b>C</b><span>Código do produto<br/><small>Chave de conciliação</small></span></div><div><b>L</b><span>Código de transação<br/><small>Classificação do movimento</small></span></div><div><b>AD</b><span>Descrição do produto<br/><small>Nome para pesquisa</small></span></div></div>
      </section> : <>
        <section className="file-bar"><div className="file-icon"><FileSpreadsheet size={22}/></div><div><strong>{fileName}</strong><span>Aba: {sheetName} · {rows.length.toLocaleString('pt-BR')} registros importados</span></div><button title="Remover arquivo" onClick={reset}><X size={19}/></button></section>
        <section className="stats">
          <article><span>REGISTROS</span><strong>{filtered.length.toLocaleString('pt-BR')}</strong><small>movimentações no filtro</small></article>
          <article><span>PRODUTOS</span><strong>{products.toLocaleString('pt-BR')}</strong><small>códigos únicos encontrados</small></article>
          <article className={unknownCodes.length ? 'warning-stat' : ''}><span>TRANSAÇÕES PENDENTES</span><strong>{unknownCodes.length}</strong><small>{unknownCodes.length ? 'precisam de classificação' : 'todas classificadas'}</small></article>
        </section>

        {unknownCodes.length > 0 && <section className="pending"><div><AlertTriangle size={20}/><span><strong>Transações sem descrição:</strong> cadastre os códigos para completar a auditoria.</span></div><div className="chips">{unknownCodes.map(code => <button key={code} onClick={() => startEdit(code)}>{code}<Pencil size={13}/></button>)}</div></section>}

        <section className="table-card">
          <div className="toolbar"><div className="search"><Search size={18}/><input value={search} onChange={updateFilters(setSearch)} placeholder="Pesquisar por código ou descrição da ração…"/></div>
            <div className="select-wrap"><Filter size={16}/><select value={transactionFilter} onChange={updateFilters(setTransactionFilter)}><option value="">Todas as transações</option>{transactionOptions.map(code => <option key={code} value={code}>{code} — {transactions[code] || 'Não cadastrada'}</option>)}</select></div>
            <select value={directionFilter} onChange={updateFilters(setDirectionFilter)}><option value="">Entradas e saídas</option><option value="E">Somente entradas</option><option value="S">Somente saídas</option></select>
            <select value={monthFilter} onChange={updateFilters(setMonthFilter)}><option value="">Todos os meses/anos</option>{monthOptions.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select>
            <label className="date-filter">Data inicial<input type="date" value={startDate} max={endDate || undefined} onChange={updateFilters(setStartDate)}/></label>
            <label className="date-filter">Data final<input type="date" value={endDate} min={startDate || undefined} onChange={updateFilters(setEndDate)}/></label>
          </div>
          <div className="result-count">{filtered.length.toLocaleString('pt-BR')} resultado(s) · os totais abaixo acompanham os filtros</div>
          <section className="summary-panel">
            <div className="summary-heading"><div><span className="eyebrow">CONCILIAÇÃO</span><h2>Resumo por transação</h2></div><small>Transferências são somadas como entrada ou saída conforme a coluna E/S.</small></div>
            <div className="summary-scroll"><table className="summary-table"><thead><tr><th>Transação</th><th>Movimentos</th><th>Entradas</th><th>Saídas</th><th>Saldo</th></tr></thead><tbody>
              {transactionSummary.map(item => <tr key={item.code}><td><strong>{item.code}</strong><span>{transactions[item.code] || 'Transação não cadastrada'}</span></td><td>{item.movements}</td><td className="positive">{formatQuantity(item.entries)}</td><td className="negative">{formatQuantity(item.exits)}</td><td className={item.entries - item.exits < 0 ? 'negative' : 'balance'}>{formatQuantity(item.entries - item.exits)}</td></tr>)}
              <tr className="summary-total"><td><strong>SALDO FINAL</strong><span>Entradas menos saídas e transferências de saída</span></td><td>{filtered.length}</td><td>{formatQuantity(summaryTotals.entries)}</td><td>{formatQuantity(summaryTotals.exits)}</td><td>{formatQuantity(summaryTotals.entries - summaryTotals.exits)}</td></tr>
            </tbody></table></div>
          </section>
          <div className="detail-heading"><span>DETALHAMENTO DOS MOVIMENTOS</span></div>
          <div className="table-scroll"><table><thead><tr><th>Data</th><th>Código do produto</th><th>Descrição do produto</th><th>Transação</th><th>E/S</th><th>Quantidade</th><th>Valor</th><th>Depósito</th></tr></thead>
            <tbody>{visible.map(row => <tr key={row.id}><td>{formatDateBr(row.date)}</td><td><strong className="product-code">{row.productCode || '—'}</strong></td><td>{row.productDescription || 'Sem descrição'}</td><td><button className={`transaction ${transactions[row.transactionCode] ? '' : 'unknown'}`} onClick={() => startEdit(row.transactionCode)}><b>{row.transactionCode || '—'}</b><span>{transactions[row.transactionCode] || 'Cadastrar descrição'}</span></button></td><td><span className={`direction ${row.direction === 'E' ? 'entry' : row.direction === 'S' ? 'exit' : ''}`}>{row.direction || '—'}</span></td><td>{row.quantity || '—'}</td><td>{row.value || '—'}</td><td>{row.warehouse || '—'}</td></tr>)}</tbody></table></div>
          {!visible.length && <div className="empty-result"><Search size={28}/><strong>Nenhum registro encontrado</strong><span>Altere os filtros para ampliar a pesquisa.</span></div>}
          <footer className="pagination"><span>Página {page} de {pages}</span><div><button disabled={page === 1} onClick={() => setPage(p => p - 1)}><ChevronLeft size={18}/></button><button disabled={page === pages} onClick={() => setPage(p => p + 1)}><ChevronRight size={18}/></button></div></footer>
        </section>
      </>}
      </section>
      <section className="tab-panel" hidden={activeTab !== 'reconciliation'}><XmlReconciliation movements={rows} onRequestSpreadsheet={requestSpreadsheet}/></section>
      <section className="tab-panel" hidden={activeTab !== 'production'}><ProductionAudit/></section>
      <section className="tab-panel" hidden={activeTab !== 'systemProduction'}><SystemProductionReconciliation movements={rows}/></section>
      {error && <div className="toast error"><AlertTriangle size={19}/>{error}<button onClick={() => setError('')}><X size={17}/></button></div>}
    </main>

    {editingCode && <div className="modal-backdrop" onMouseDown={() => setEditingCode(null)}><div className="modal" onMouseDown={e => e.stopPropagation()}><button className="modal-close" onClick={() => setEditingCode(null)}><X size={19}/></button><span className="eyebrow">CADASTRO DE TRANSAÇÃO</span><h2>Classificar código {editingCode}</h2><p>Esta descrição será aplicada a todos os movimentos com esse código e ficará salva neste navegador.</p><label>Descrição da transação<input autoFocus value={editingName} onChange={e => setEditingName(e.target.value)} onKeyDown={e => e.key === 'Enter' && saveTransaction()} placeholder="Ex.: Entrada por devolução"/></label><div className="modal-actions"><button className="secondary" onClick={() => setEditingCode(null)}>Cancelar</button><button className="primary" disabled={!editingName.trim()} onClick={saveTransaction}><Check size={17}/>Salvar classificação</button></div></div></div>}
  </div>
}

export default App

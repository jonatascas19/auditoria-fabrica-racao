import { ChangeEvent, useEffect, useMemo, useRef, useState } from 'react'
import { AlertTriangle, CheckCircle2, FileArchive, FileCode2, FileSpreadsheet, Search, Upload, XCircle } from 'lucide-react'
import { createExtractorFromData } from 'node-unrar-js'
import JSZip from 'jszip'
import unrarWasmUrl from 'node-unrar-js/esm/js/unrar.wasm?url'
import type { Movement } from './App'
import './reconciliation.css'

type Props = { movements: Movement[]; onRequestSpreadsheet: () => void }
type XmlItem = {
  id: string
  fileName: string
  invoice: string
  accessKey?: string
  itemNumber?: string
  issueDate: string
  supplier: string
  operationNature: string
  code: string
  description: string
  quantity: number
  unit: string
}
type ReconciliationStatus = 'ok' | 'different' | 'missingXml' | 'missingProduct'

function readSavedXmlItems(): XmlItem[] {
  try {
    const saved = localStorage.getItem('auditoria-xml-itens-v3') || localStorage.getItem('auditoria-xml-itens-v2')
    return saved ? JSON.parse(saved) : []
  } catch { return [] }
}

const normalizeText = (value: string) => value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim()
const normalizeDocument = (value: string) => value.replace(/\D/g, '').replace(/^0+/, '')
const parseBrazilianNumber = (value: string) => {
  const clean = value.replace(/\s/g, '')
  const number = clean.includes(',') ? Number(clean.replace(/\./g, '').replace(',', '.')) : Number(clean)
  return Number.isFinite(number) ? number : 0
}
const formatQuantity = (value: number) => value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 5 })
const shortSupplier = (value?: string) => {
  const name = value?.trim() || 'Sem fornecedor'
  return name.length > 20 ? `${name.slice(0, 20)}…` : name
}
const relevantWords = (value: string) => normalizeText(value).split(' ').filter(word => word.length >= 4)
const dateKey = (date: string) => {
  const br = date?.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/)
  if (br) return `${br[3]}-${br[2].padStart(2, '0')}-${br[1].padStart(2, '0')}`
  return date?.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
}
const monthKey = (date: string) => dateKey(date).slice(0, 7)
const formatMonth = (value: string) => {
  const [year, month] = value.split('-')
  return new Date(Number(year), Number(month) - 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' })
}

function nameScore(left: string, right: string) {
  const leftWords = relevantWords(left)
  const rightWords = relevantWords(right)
  if (!leftWords.length || !rightWords.length) return 0
  const matches = leftWords.filter(word => rightWords.some(other => other.includes(word) || word.includes(other))).length
  return matches / Math.min(leftWords.length, rightWords.length)
}

function elements(node: Element | Document, tag: string) {
  return [...node.getElementsByTagName('*')].filter(element => element.localName === tag || element.tagName.split(':').pop() === tag)
}

function text(node: Element, tag: string) {
  return elements(node, tag)[0]?.textContent?.trim() || ''
}

function accessKeyFromXml(xml: Document) {
  const explicit = elements(xml, 'chNFe')[0]?.textContent?.replace(/\D/g, '') || ''
  const infoId = elements(xml, 'infNFe')[0]?.getAttribute('Id')?.replace(/\D/g, '') || ''
  return explicit.length === 44 ? explicit : infoId.length === 44 ? infoId : ''
}

function invoiceFromAccessKey(xml: Document) {
  const key = accessKeyFromXml(xml)
  return key ? key.slice(25, 34).replace(/^0+/, '') || '0' : ''
}

function operationNatureFromXml(xml: Document, source: string) {
  const parsed = elements(xml, 'natOp')[0]?.textContent?.trim()
  if (parsed) return parsed
  const raw = source.match(/<(?:[\w.-]+:)?natOp(?:\s[^>]*)?>([\s\S]*?)<\/(?:[\w.-]+:)?natOp>/i)?.[1]?.trim()
  if (!raw) return 'Natureza da operação não informada'
  const decoder = new DOMParser().parseFromString(`<body>${raw}</body>`, 'text/html')
  return decoder.body.textContent?.trim() || 'Natureza da operação não informada'
}

function xmlIdentity(item: XmlItem) {
  if (item.accessKey) return `${item.accessKey}:${item.itemNumber || item.code || normalizeText(item.description)}`
  return `${normalizeDocument(item.invoice)}:${normalizeText(item.supplier)}:${item.itemNumber || item.code || normalizeText(item.description)}:${item.quantity}`
}

export default function XmlReconciliation({ movements, onRequestSpreadsheet }: Props) {
  const inputRef = useRef<HTMLInputElement>(null)
  const [xmlItems, setXmlItems] = useState<XmlItem[]>(readSavedXmlItems)
  const [files, setFiles] = useState<string[]>(() => [...new Set(readSavedXmlItems().map(item => item.fileName))])
  const [error, setError] = useState('')
  const [search, setSearch] = useState('')
  const [monthFilter, setMonthFilter] = useState('')
  const [statusFilter, setStatusFilter] = useState('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')
  const [processing, setProcessing] = useState(false)
  const [ignoredFiles, setIgnoredFiles] = useState(0)
  const [activeView, setActiveView] = useState<'xls' | 'xmlOnly'>('xls')
  const [operationDetails, setOperationDetails] = useState<{ supplier: string; invoice: string; nature: string } | null>(null)

  useEffect(() => {
    try { localStorage.setItem('auditoria-xml-itens-v3', JSON.stringify(xmlItems)) } catch { /* Os itens permanecem disponíveis durante a sessão. */ }
  }, [xmlItems])

  const importXml = async (event: ChangeEvent<HTMLInputElement>) => {
    const selected = [...(event.target.files || [])]
    if (!selected.length) return
    const imported: XmlItem[] = []
    const importedFiles: string[] = []
    setProcessing(true)
    try {
      const documents: { name: string; content: string }[] = []
      for (const file of selected) {
        if (file.name.toLowerCase().endsWith('.zip')) {
          const archive = await JSZip.loadAsync(await file.arrayBuffer())
          const xmlFiles = Object.values(archive.files).filter(entry => !entry.dir && entry.name.toLowerCase().endsWith('.xml'))
          if (!xmlFiles.length) throw new Error(`Nenhum XML foi encontrado dentro de ${file.name}.`)
          for (const archived of xmlFiles) documents.push({ name: `${file.name} / ${archived.name}`, content: await archived.async('text') })
        } else if (file.name.toLowerCase().endsWith('.rar')) {
          const wasmBinary = await fetch(unrarWasmUrl).then(response => response.arrayBuffer())
          const extractor = await createExtractorFromData({ data: await file.arrayBuffer(), wasmBinary })
          const extracted = extractor.extract({ files: header => !header.flags.directory && header.name.toLowerCase().endsWith('.xml') })
          for (const archived of extracted.files) {
            if (archived.extraction) documents.push({ name: `${file.name} / ${archived.fileHeader.name}`, content: new TextDecoder().decode(archived.extraction) })
          }
          if (!documents.some(document => document.name.startsWith(`${file.name} /`))) throw new Error(`Nenhum XML foi encontrado dentro de ${file.name}.`)
        } else documents.push({ name: file.name, content: await file.text() })
      }

      let ignored = 0
      for (const document of documents) {
        const xml = new DOMParser().parseFromString(document.content, 'application/xml')
        if (xml.querySelector('parsererror')) { ignored += 1; continue }
        const invoice = text(xml.documentElement, 'nNF') || invoiceFromAccessKey(xml)
        const details = elements(xml, 'det')
        const issueDate = text(xml.documentElement, 'dhEmi') || text(xml.documentElement, 'dEmi')
        const operationNature = operationNatureFromXml(xml, document.content)
        const issuer = elements(xml, 'emit')[0]
        const supplier = issuer ? text(issuer, 'xNome') || 'Sem fornecedor' : 'Sem fornecedor'
        const accessKey = accessKeyFromXml(xml)
        if (!invoice || !details.length) { ignored += 1; continue }
        details.forEach((detail, index) => {
          const product = elements(detail, 'prod')[0] || detail
          imported.push({
            id: `${accessKey || document.name}-${detail.getAttribute('nItem') || index + 1}`,
            fileName: document.name,
            invoice,
            accessKey,
            itemNumber: detail.getAttribute('nItem') || String(index + 1),
            issueDate,
            supplier,
            operationNature,
            code: text(product, 'cProd'),
            description: text(product, 'xProd'),
            quantity: Number(text(product, 'qCom').replace(',', '.')) || 0,
            unit: text(product, 'uCom'),
          })
        })
        importedFiles.push(document.name)
      }
      if (!imported.length) throw new Error('Nenhuma NF-e com produtos foi encontrada no arquivo.')
      setXmlItems(current => [...current.filter(item => !importedFiles.includes(item.fileName)), ...imported])
      setFiles(current => [...new Set([...current.filter(name => !importedFiles.includes(name)), ...importedFiles])])
      setIgnoredFiles(ignored)
      setError('')
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Não foi possível ler o XML.')
    } finally { event.target.value = ''; setProcessing(false) }
  }

  const uniqueXmlItems = useMemo(() => {
    const unique = new Map<string, XmlItem>()
    xmlItems.forEach(item => unique.set(xmlIdentity(item), item))
    return [...unique.values()]
  }, [xmlItems])
  const duplicateCount = xmlItems.length - uniqueXmlItems.length
  const entryMovements = useMemo(() => movements.filter(movement => movement.transactionCode === '90220'), [movements])

  const xlsReconciliation = useMemo(() => entryMovements.map(movement => {
    const documentItems = uniqueXmlItems.filter(item => normalizeDocument(item.invoice) === normalizeDocument(movement.document))
    const ranked = documentItems.map(item => ({ item, score: nameScore(movement.productDescription, item.description) })).filter(result => result.score > 0).sort((a, b) => b.score - a.score)
    const best = ranked[0]
    const xlsQuantity = parseBrazilianNumber(movement.quantity)
    const xmlQuantity = best?.item.quantity || 0
    const difference = xlsQuantity - xmlQuantity
    const status: ReconciliationStatus = !documentItems.length ? 'missingXml' : !best ? 'missingProduct' : Math.abs(difference) < 0.00001 ? 'ok' : 'different'
    return { movement, xmlItem: best?.item, score: best?.score || 0, xlsQuantity, xmlQuantity, difference, status }
  }), [entryMovements, uniqueXmlItems])

  const xmlOnly = useMemo(() => uniqueXmlItems.map(item => {
    const documentMovements = entryMovements.filter(movement => normalizeDocument(movement.document) === normalizeDocument(item.invoice))
    const hasProduct = documentMovements.some(movement => nameScore(movement.productDescription, item.description) > 0)
    return { item, reason: !documentMovements.length ? 'Documento não localizado na transação 90220' : !hasProduct ? 'Produto não localizado na entrada 90220' : '' }
  }).filter(result => result.reason), [uniqueXmlItems, entryMovements])

  const rowMatchesDate = (date: string) => (!monthFilter || monthKey(date) === monthFilter) && (!startDate || dateKey(date) >= startDate) && (!endDate || dateKey(date) <= endDate)
  const filteredXls = xlsReconciliation.filter(row => {
    const term = normalizeText(`${row.movement.document} ${row.movement.productDescription} ${row.xmlItem?.supplier || ''} ${row.xmlItem?.description || ''}`)
    return (!search || term.includes(normalizeText(search))) && (!statusFilter || row.status === statusFilter) && rowMatchesDate(row.movement.date)
  })
  const filteredXmlOnly = xmlOnly.filter(row => {
    const term = normalizeText(`${row.item.invoice} ${row.item.supplier} ${row.item.description} ${row.item.operationNature}`)
    return (!search || term.includes(normalizeText(search))) && rowMatchesDate(row.item.issueDate)
  })
  const activeDates = activeView === 'xls' ? xlsReconciliation.map(row => row.movement.date) : xmlOnly.map(row => row.item.issueDate)
  const monthOptions = [...new Set(activeDates.map(monthKey).filter(Boolean))].sort().reverse()
  const activeXmlItems = activeView === 'xls' ? filteredXls.map(row => row.xmlItem).filter((item): item is XmlItem => Boolean(item)) : filteredXmlOnly.map(row => row.item)
  const supplierSummary = [...activeXmlItems.reduce((grouped, item) => {
    const supplier = item.supplier?.trim() || 'Sem fornecedor'
    grouped.set(supplier, (grouped.get(supplier) || 0) + item.quantity)
    return grouped
  }, new Map<string, number>()).entries()].sort((a, b) => b[1] - a[1])

  const confirmedQuantity = filteredXls.filter(row => row.status === 'ok').reduce((sum, row) => sum + row.xlsQuantity, 0)
  const differenceQuantity = filteredXls.filter(row => row.status === 'different').reduce((sum, row) => sum + Math.abs(row.difference), 0)
  const xlsWithoutXmlQuantity = filteredXls.filter(row => row.status === 'missingXml' || row.status === 'missingProduct').reduce((sum, row) => sum + row.xlsQuantity, 0)
  const xmlOnlyQuantity = filteredXmlOnly.reduce((sum, row) => sum + row.item.quantity, 0)
  const xmlOnlyNotes = new Set(filteredXmlOnly.map(row => `${row.item.accessKey || row.item.invoice}:${row.item.supplier}`)).size

  const openOperation = (item: XmlItem) => setOperationDetails({ supplier: item.supplier || 'Sem fornecedor', invoice: item.invoice, nature: item.operationNature || 'Natureza da operação não informada' })

  if (!movements.length) return <section className="reconciliation-empty"><div className="empty-art"><FileSpreadsheet size={31}/></div><h2>Importe primeiro a planilha de estoque</h2><p>A conciliação precisa da coluna Documento, do produto e da quantidade das movimentações.</p><button className="primary" onClick={onRequestSpreadsheet}><Upload size={18}/>Importar planilha</button></section>

  return <>
    <section className="xml-import-card">
      <div><div className="xml-icon">{processing ? <FileArchive size={25}/> : <FileCode2 size={25}/>}</div><div><h2>Notas fiscais compactadas ou em XML</h2><p>Importe ZIP, RAR ou XML para comparar com as entradas `90220` da planilha.</p></div></div>
      <input ref={inputRef} hidden multiple type="file" accept=".zip,.rar,.xml,application/zip,application/x-rar-compressed,text/xml,application/xml" onChange={importXml}/>
      <button className="primary" disabled={processing} onClick={() => inputRef.current?.click()}><Upload size={17}/>{processing ? 'Descompactando e lendo…' : 'Importar ZIP, RAR ou XML'}</button>
    </section>
    {error && <div className="xml-error"><AlertTriangle size={18}/>{error}</div>}
    {ignoredFiles > 0 && <div className="xml-notice"><AlertTriangle size={17}/>{ignoredFiles} XML(s) auxiliar(es) foram ignorados.</div>}
    {!!files.length && <div className="xml-files"><strong>{uniqueXmlItems.length} item(ns) XML único(s)</strong>{duplicateCount > 0 && <span> · {duplicateCount} duplicado(s) ignorado(s)</span>}</div>}

    {!!xmlItems.length && <>
      <div className="reconciliation-tabs"><button className={activeView === 'xls' ? 'active' : ''} onClick={() => { setActiveView('xls'); setStatusFilter(''); setMonthFilter('') }}>Entradas XLS — 90220 <b>{entryMovements.length}</b></button><button className={activeView === 'xmlOnly' ? 'active' : ''} onClick={() => { setActiveView('xmlOnly'); setStatusFilter(''); setMonthFilter('') }}>XML sem entrada no XLS <b>{xmlOnly.length}</b></button></div>
      <section className="reconciliation-filterbar"><label>Competência<select value={monthFilter} onChange={event => setMonthFilter(event.target.value)}><option value="">Todos os meses/anos</option>{monthOptions.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select></label>{activeView === 'xls' && <label>Status<select value={statusFilter} onChange={event => setStatusFilter(event.target.value)}><option value="">Todos os status</option><option value="ok">Confirmados</option><option value="different">Com diferença</option><option value="missingXml">XLS sem XML</option><option value="missingProduct">Produto sem correspondência</option></select></label>}<label>Data inicial<input type="date" value={startDate} max={endDate || undefined} onChange={event => setStartDate(event.target.value)}/></label><label>Data final<input type="date" value={endDate} min={startDate || undefined} onChange={event => setEndDate(event.target.value)}/></label><span>{(activeView === 'xls' ? filteredXls.length : filteredXmlOnly.length).toLocaleString('pt-BR')} item(ns) no filtro</span></section>

      {activeView === 'xls' ? <section className="reconciliation-stats four-stats"><article><FileSpreadsheet/><div><strong>{filteredXls.length}</strong><span>Entradas XLS — 90220</span></div></article><article className="ok"><CheckCircle2/><div><strong>{formatQuantity(confirmedQuantity)}</strong><span>Quantidade confirmada</span></div></article><article className="different"><AlertTriangle/><div><strong>{formatQuantity(differenceQuantity)}</strong><span>Quantidade em diferença</span></div></article><article className="missing"><XCircle/><div><strong>{formatQuantity(xlsWithoutXmlQuantity)}</strong><span>Quantidade XLS sem XML</span></div></article></section> : <section className="reconciliation-stats"><article className="missing"><XCircle/><div><strong>{filteredXmlOnly.length}</strong><span>Itens XML sem entrada</span></div></article><article className="different"><AlertTriangle/><div><strong>{xmlOnlyNotes}</strong><span>Notas fiscais afetadas</span></div></article><article><FileCode2/><div><strong>{formatQuantity(xmlOnlyQuantity)}</strong><span>Quantidade XML pendente</span></div></article></section>}

      {!!supplierSummary.length && <section className="supplier-summary"><div className="supplier-summary-title"><span className="eyebrow">QUANTIDADE POR FORNECEDOR</span><strong>Totais dos itens filtrados</strong></div><div className="supplier-cards">{supplierSummary.map(([supplier, quantity]) => <article key={supplier}><span title={supplier}>{shortSupplier(supplier)}</span><strong>{formatQuantity(quantity)}</strong><small>quantidade no XML</small></article>)}</div></section>}

      <section className="reconciliation-card">
        <div className="reconciliation-toolbar"><div><span className="eyebrow">{activeView === 'xls' ? 'BASE OFICIAL: TRANSAÇÃO 90220' : 'PENDÊNCIAS DO XML'}</span><h2>{activeView === 'xls' ? 'Entradas do XLS × Nota fiscal' : 'XMLs sem entrada correspondente no XLS'}</h2></div><label><Search size={17}/><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nota, fornecedor ou produto…"/></label></div>
        <div className="reconciliation-table-wrap">{activeView === 'xls' ? <table className="reconciliation-table"><thead><tr><th>Documento</th><th>Data XLS</th><th>Produto XLS</th><th>Quantidade XLS</th><th>Fornecedor XML</th><th>Produto XML</th><th>Quantidade XML</th><th>Diferença</th><th>Status</th></tr></thead><tbody>{filteredXls.map(row => <tr key={row.movement.id}><td><strong>{row.movement.document || '—'}</strong></td><td className="stock-cell"><strong>{row.movement.date || '—'}</strong></td><td>{row.movement.productDescription || 'Sem descrição'}</td><td className="number stock-cell">{formatQuantity(row.xlsQuantity)}</td><td className="xml-cell supplier-cell">{row.xmlItem ? <button className="supplier-info-button" title={'Natureza da operação: ' + (row.xmlItem.operationNature || 'Não informada')} onClick={() => openOperation(row.xmlItem!)}>{shortSupplier(row.xmlItem.supplier)}</button> : '—'}</td><td>{row.xmlItem?.description || '—'}</td><td className="number xml-cell">{row.xmlItem ? `${formatQuantity(row.xmlQuantity)} ${row.xmlItem.unit}` : '—'}</td><td className={`number ${row.status === 'different' ? 'difference-different' : row.status === 'ok' ? 'difference-ok' : ''}`}>{row.xmlItem ? formatQuantity(row.difference) : '—'}</td><td><span className={`match-status ${row.status === 'ok' ? 'ok' : row.status === 'different' ? 'different' : 'missing'}`}>{row.status === 'ok' ? 'Confere' : row.status === 'different' ? 'Diferença' : row.status === 'missingXml' ? 'XML não localizado' : 'Produto não localizado'}</span>{row.xmlItem && <small>{Math.round(row.score * 100)}% nome</small>}</td></tr>)}</tbody></table> : <table className="reconciliation-table"><thead><tr><th>Documento XML</th><th>Data XML</th><th>Fornecedor</th><th>Natureza da operação</th><th>Produto XML</th><th>Quantidade XML</th><th>Motivo</th></tr></thead><tbody>{filteredXmlOnly.map(row => <tr key={xmlIdentity(row.item)}><td><strong>{row.item.invoice}</strong></td><td>{row.item.issueDate ? new Date(row.item.issueDate).toLocaleDateString('pt-BR') : '—'}</td><td className="xml-cell supplier-cell"><button className="supplier-info-button" title={'Natureza da operação: ' + row.item.operationNature} onClick={() => openOperation(row.item)}>{shortSupplier(row.item.supplier)}</button></td><td>{row.item.operationNature || 'Não informada'}</td><td>{row.item.description}</td><td className="number xml-cell">{formatQuantity(row.item.quantity)} {row.item.unit}</td><td><span className="match-status missing">{row.reason}</span></td></tr>)}</tbody></table>}</div>
        {!(activeView === 'xls' ? filteredXls.length : filteredXmlOnly.length) && <div className="no-reconciliation">Nenhum item encontrado para os filtros selecionados.</div>}
      </section>
    </>}

    {operationDetails && <div className="modal-backdrop" onMouseDown={() => setOperationDetails(null)}><div className="modal operation-modal" onMouseDown={event => event.stopPropagation()}><span className="eyebrow">NATUREZA DA OPERAÇÃO</span><h2>{operationDetails.nature}</h2><dl><div><dt>Fornecedor</dt><dd>{operationDetails.supplier}</dd></div><div><dt>Nota fiscal</dt><dd>{operationDetails.invoice}</dd></div></dl><div className="modal-actions"><button className="primary" onClick={() => setOperationDetails(null)}>Fechar</button></div></div></div>}
  </>
}

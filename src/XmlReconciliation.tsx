import { ChangeEvent, useEffect, useMemo, useRef, useState } from 'react'
import { AlertTriangle, CheckCircle2, FileArchive, FileCode2, FileSpreadsheet, Search, Upload, XCircle } from 'lucide-react'
import { createExtractorFromData } from 'node-unrar-js'
import JSZip from 'jszip'
import unrarWasmUrl from 'node-unrar-js/esm/js/unrar.wasm?url'
import type { Movement } from './App'
import './reconciliation.css'

type Props = { movements: Movement[]; onRequestSpreadsheet: () => void }
type XmlItem = { id: string; fileName: string; invoice: string; issueDate: string; supplier: string; operationNature: string; code: string; description: string; quantity: number; unit: string }

function readSavedXmlItems(): XmlItem[] {
  try {
    const saved = localStorage.getItem('auditoria-xml-itens-v2')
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

function operationNatureFromXml(xml: Document, source: string) {
  const parsed = elements(xml, 'natOp')[0]?.textContent?.trim()
  if (parsed) return parsed
  const raw = source.match(/<(?:[\w.-]+:)?natOp(?:\s[^>]*)?>([\s\S]*?)<\/(?:[\w.-]+:)?natOp>/i)?.[1]?.trim()
  if (!raw) return 'Natureza da operação não informada'
  const decoder = new DOMParser().parseFromString(`<body>${raw}</body>`, 'text/html')
  return decoder.body.textContent?.trim() || 'Natureza da operação não informada'
}

function invoiceFromAccessKey(xml: Document) {
  const explicitKey = elements(xml, 'chNFe')[0]?.textContent?.replace(/\D/g, '') || ''
  const infoId = elements(xml, 'infNFe')[0]?.getAttribute('Id')?.replace(/\D/g, '') || ''
  const key = explicitKey.length === 44 ? explicitKey : infoId.length === 44 ? infoId : ''
  return key ? key.slice(25, 34).replace(/^0+/, '') || '0' : ''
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
  const [operationDetails, setOperationDetails] = useState<{ supplier: string; invoice: string; nature: string } | null>(null)

  useEffect(() => {
    try { localStorage.setItem('auditoria-xml-itens-v2', JSON.stringify(xmlItems)) } catch { /* Os itens permanecem disponíveis durante a sessão. */ }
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
          for (const archived of xmlFiles) {
            documents.push({ name: `${file.name} / ${archived.name}`, content: await archived.async('text') })
          }
        } else if (file.name.toLowerCase().endsWith('.rar')) {
          const wasmBinary = await fetch(unrarWasmUrl).then(response => response.arrayBuffer())
          const extractor = await createExtractorFromData({ data: await file.arrayBuffer(), wasmBinary })
          const extracted = extractor.extract({ files: header => !header.flags.directory && header.name.toLowerCase().endsWith('.xml') })
          for (const archived of extracted.files) {
            if (archived.extraction) documents.push({ name: `${file.name} / ${archived.fileHeader.name}`, content: new TextDecoder().decode(archived.extraction) })
          }
          if (!documents.some(document => document.name.startsWith(`${file.name} /`))) throw new Error(`Nenhum XML foi encontrado dentro de ${file.name}.`)
        } else {
          documents.push({ name: file.name, content: await file.text() })
        }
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
        if (!invoice || !details.length) { ignored += 1; continue }
        details.forEach((detail, index) => {
          const product = elements(detail, 'prod')[0] || detail
          imported.push({
            id: `${document.name}-${invoice}-${index}`,
            fileName: document.name,
            invoice,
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
      if (!imported.length) throw new Error('Nenhuma NF-e com produtos foi encontrada. O arquivo contém XMLs auxiliares, eventos ou documentos em formato não reconhecido.')
      setXmlItems(current => [...current.filter(item => !importedFiles.includes(item.fileName)), ...imported])
      setFiles(current => [...new Set([...current.filter(name => !importedFiles.includes(name)), ...importedFiles])])
      setIgnoredFiles(ignored)
      setError('')
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Não foi possível ler o XML.')
    } finally { event.target.value = ''; setProcessing(false) }
  }

  const reconciliation = useMemo(() => xmlItems.map(item => {
    const candidates = movements.filter(movement => normalizeDocument(movement.document) === normalizeDocument(item.invoice))
    const ranked = candidates.map(movement => ({ movement, score: nameScore(movement.productDescription, item.description) })).filter(match => match.score > 0).sort((a, b) => b.score - a.score)
    const best = ranked[0]
    const related = best ? ranked.filter(match => match.movement.productCode === best.movement.productCode) : []
    const stockQuantity = related.reduce((sum, match) => sum + parseBrazilianNumber(match.movement.quantity), 0)
    const difference = stockQuantity - item.quantity
    return { item, match: best?.movement, stockDate: best?.movement.date || '', score: best?.score || 0, stockQuantity, difference, occurrences: related.length }
  }), [xmlItems, movements])

  const rowStatus = (row: typeof reconciliation[number]) => !row.match ? 'missing' : Math.abs(row.difference) < 0.00001 ? 'ok' : 'different'
  const monthOptions = useMemo(() => [...new Set(reconciliation.map(row => monthKey(row.stockDate)).filter(Boolean))].sort().reverse(), [reconciliation])
  const visible = reconciliation.filter(row => {
    const matchesSearch = !search || normalizeText(`${row.item.invoice} ${row.item.supplier || 'Sem fornecedor'} ${row.item.description} ${row.match?.productCode || ''} ${row.match?.productDescription || ''}`).includes(normalizeText(search))
    return matchesSearch && (!monthFilter || monthKey(row.stockDate) === monthFilter) && (!statusFilter || rowStatus(row) === statusFilter) &&
      (!startDate || dateKey(row.stockDate) >= startDate) && (!endDate || dateKey(row.stockDate) <= endDate)
  })
  const confirmedQuantity = visible.filter(row => rowStatus(row) === 'ok').reduce((sum, row) => sum + row.item.quantity, 0)
  const differenceQuantity = visible.filter(row => rowStatus(row) === 'different').reduce((sum, row) => sum + Math.abs(row.difference), 0)
  const unmatchedQuantity = visible.filter(row => rowStatus(row) === 'missing').reduce((sum, row) => sum + row.item.quantity, 0)
  const supplierSummary = useMemo(() => {
    const grouped = new Map<string, number>()
    visible.forEach(row => {
      const supplier = row.item.supplier?.trim() || 'Sem fornecedor'
      grouped.set(supplier, (grouped.get(supplier) || 0) + row.item.quantity)
    })
    return [...grouped.entries()].sort((a, b) => b[1] - a[1])
  }, [visible])

  if (!movements.length) return <section className="reconciliation-empty"><div className="empty-art"><FileSpreadsheet size={31}/></div><h2>Importe primeiro a planilha de estoque</h2><p>A conciliação precisa da coluna Documento, do produto e da quantidade das movimentações.</p><button className="primary" onClick={onRequestSpreadsheet}><Upload size={18}/>Importar planilha</button></section>

  return <>
    <section className="xml-import-card">
      <div><div className="xml-icon">{processing ? <FileArchive size={25}/> : <FileCode2 size={25}/>}</div><div><h2>Notas fiscais compactadas ou em XML</h2><p>Importe uma pasta compactada `.zip`, um arquivo `.rar` ou notas avulsas para comparar com os {movements.length.toLocaleString('pt-BR')} movimentos.</p></div></div>
      <input ref={inputRef} hidden multiple type="file" accept=".zip,.rar,.xml,application/zip,application/x-rar-compressed,text/xml,application/xml" onChange={importXml}/>
      <button className="primary" disabled={processing} onClick={() => inputRef.current?.click()}><Upload size={17}/>{processing ? 'Descompactando e lendo…' : 'Importar ZIP, RAR ou XML'}</button>
    </section>
    {error && <div className="xml-error"><AlertTriangle size={18}/>{error}</div>}
    {ignoredFiles > 0 && <div className="xml-notice"><AlertTriangle size={17}/>{ignoredFiles} XML(s) auxiliar(es) ou sem produtos foram ignorados. As NF-e válidas foram processadas normalmente.</div>}
    {!!files.length && <div className="xml-files"><strong>{files.length} XML(s) processado(s)</strong></div>}

    {!!xmlItems.length && <>
      <section className="reconciliation-filterbar"><label>Competência<select value={monthFilter} onChange={event => setMonthFilter(event.target.value)}><option value="">Todos os meses/anos</option>{monthOptions.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select></label><label>Status<select value={statusFilter} onChange={event => setStatusFilter(event.target.value)}><option value="">Todos os status</option><option value="ok">Confirmados</option><option value="different">Com diferença</option><option value="missing">Não localizados</option></select></label><label>Data inicial<input type="date" value={startDate} max={endDate || undefined} onChange={event => setStartDate(event.target.value)}/></label><label>Data final<input type="date" value={endDate} min={startDate || undefined} onChange={event => setEndDate(event.target.value)}/></label><span>{visible.length.toLocaleString('pt-BR')} item(ns) no filtro</span></section>
      <section className="reconciliation-stats"><article className="ok"><CheckCircle2/><div><strong>{formatQuantity(confirmedQuantity)}</strong><span>Quantidade confirmada</span></div></article><article className="different"><AlertTriangle/><div><strong>{formatQuantity(differenceQuantity)}</strong><span>Quantidade em diferença</span></div></article><article className="missing"><XCircle/><div><strong>{formatQuantity(unmatchedQuantity)}</strong><span>Quantidade não localizada</span></div></article></section>
      <section className="supplier-summary"><div className="supplier-summary-title"><span className="eyebrow">QUANTIDADE POR FORNECEDOR</span><strong>Totais dos itens filtrados</strong></div><div className="supplier-cards">{supplierSummary.map(([supplier, quantity]) => <article key={supplier}><span title={supplier}>{shortSupplier(supplier)}</span><strong>{formatQuantity(quantity)}</strong><small>quantidade no XML</small></article>)}</div></section>
      <section className="reconciliation-card">
        <div className="reconciliation-toolbar"><div><span className="eyebrow">COMPARAÇÃO LADO A LADO</span><h2>Planilha de estoque × Nota fiscal</h2></div><label><Search size={17}/><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nota ou produto…"/></label></div>
        <div className="reconciliation-table-wrap"><table className="reconciliation-table"><thead><tr><th>Nota fiscal</th><th className="stock-group" colSpan={3}>PLANILHA DE ESTOQUE</th><th className="xml-group" colSpan={3}>ARQUIVO XML</th><th>Diferença</th><th>Status</th></tr><tr><th>Documento</th><th>Data XLS</th><th>Produto encontrado</th><th>Quantidade XLS</th><th>Fornecedor</th><th>Produto da nota</th><th>Quantidade XML</th><th>Estoque − XML</th><th>Resultado</th></tr></thead><tbody>
          {visible.map(row => { const status = !row.match ? 'missing' : Math.abs(row.difference) < 0.00001 ? 'ok' : 'different'; return <tr key={row.item.id}><td><strong>{row.item.invoice}</strong></td><td className="stock-cell"><strong>{row.stockDate || '—'}</strong></td><td>{row.match?.productDescription || 'Produto não localizado'}{row.occurrences > 1 && <small>{row.occurrences} movimentos somados</small>}</td><td className="number stock-cell">{row.match ? formatQuantity(row.stockQuantity) : '—'}</td><td className="xml-cell supplier-cell"><button className="supplier-info-button" title={'Natureza da operação: '+(row.item.operationNature || 'Não informada')} onClick={() => setOperationDetails({ supplier: row.item.supplier || 'Sem fornecedor', invoice: row.item.invoice, nature: row.item.operationNature || 'Natureza da operação não informada' })}>{shortSupplier(row.item.supplier)}</button></td><td>{row.item.description}</td><td className="number xml-cell">{formatQuantity(row.item.quantity)} {row.item.unit}</td><td className={`number difference-${status}`}>{row.match ? formatQuantity(row.difference) : '—'}</td><td><span className={`match-status ${status}`}>{status === 'ok' ? 'Confere' : status === 'different' ? 'Diferença' : 'Não localizado'}</span>{row.match && <small>{Math.round(row.score * 100)}% nome</small>}</td></tr> })}
        </tbody></table></div>
        {!visible.length && <div className="no-reconciliation">Nenhum item encontrado para esta pesquisa.</div>}
      </section>
    </>}
  </>
}

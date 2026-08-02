import { ChangeEvent, memo, useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { AlertTriangle, CheckCircle2, ChevronLeft, ChevronRight, FileArchive, FileCode2, FileSpreadsheet, Search, Upload, XCircle } from 'lucide-react'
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
  supplierTaxId?: string
  operationNature: string
  code: string
  description: string
  quantity: number
  unit: string
}
type ReconciliationStatus = 'ok' | 'different' | 'missingXml' | 'missingProduct' | 'unlinkedSupplier'
type ProductCategory = 'fareloSoja' | 'milho' | 'sorgo'
type SupplierRegistration = { code: string; name: string; taxId: string }
const PAGE_SIZE = 50
const SUPPLIER_REGISTRY_KEY = 'auditoria-cadastro-fornecedores'
const SUPPLIER_DB_NAME = 'auditoria-fornecedores-db'
const SUPPLIER_STORE_NAME = 'cadastros'

function normalizeSupplierCode(value?: string) {
  const raw = String(value || '').trim()
  if (!raw) return ''
  return /[a-z]/i.test(raw) ? raw.replace(/[^a-z0-9]/gi, '').toUpperCase() : raw.replace(/\D/g, '')
}

function openSupplierDb() {
  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(SUPPLIER_DB_NAME, 1)
    request.onupgradeneeded = () => request.result.createObjectStore(SUPPLIER_STORE_NAME)
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error)
  })
}

async function readSupplierRegistry(): Promise<SupplierRegistration[]> {
  const db = await openSupplierDb()
  return new Promise((resolve, reject) => {
    const request = db.transaction(SUPPLIER_STORE_NAME, 'readonly').objectStore(SUPPLIER_STORE_NAME).get('fornecedores')
    request.onsuccess = () => resolve(Array.isArray(request.result) ? request.result.map((item: SupplierRegistration) => ({ ...item, code: normalizeSupplierCode(item.code) })) : [])
    request.onerror = () => reject(request.error)
  })
}

async function saveSupplierRegistry(registry: SupplierRegistration[]) {
  const db = await openSupplierDb()
  await new Promise<void>((resolve, reject) => {
    const request = db.transaction(SUPPLIER_STORE_NAME, 'readwrite').objectStore(SUPPLIER_STORE_NAME).put(registry, 'fornecedores')
    request.onsuccess = () => resolve()
    request.onerror = () => reject(request.error)
  })
}

function saveSupplierLinks(links: Record<string, string>) {
  try { localStorage.setItem('auditoria-fornecedores-vinculos', JSON.stringify(links)) } catch { /* Os vínculos continuam ativos durante a sessão. */ }
}

function readSupplierLinks(): Record<string, string> {
  try { return JSON.parse(localStorage.getItem('auditoria-fornecedores-vinculos') || '{}') } catch { return {} }
}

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
const xmlQuantityInKg = (item: XmlItem) => {
  const unit = normalizeText(item.unit).replace(/\s/g, '')
  if (['ton', 't', 'tn', 'tonelada', 'toneladas'].includes(unit)) return item.quantity * 1000
  if (['g', 'gr', 'grama', 'gramas'].includes(unit)) return item.quantity / 1000
  return item.quantity
}
const shortSupplier = (value?: string) => {
  const name = value?.trim() || 'Sem fornecedor'
  return name.length > 20 ? `${name.slice(0, 20)}…` : name
}
const relevantWords = (value: string) => normalizeText(value).split(' ').filter(word => word.length >= 4)
const targetCategory = (description: string): ProductCategory | null => {
  const normalized = normalizeText(description)
  if (normalized.includes('farelo') && normalized.includes('soja')) return 'fareloSoja'
  if (normalized.includes('milho')) return 'milho'
  if (normalized.includes('sorgo')) return 'sorgo'
  return null
}
const dateKey = (date: string) => {
  const br = date?.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/)
  if (br) return `${br[3]}-${br[2].padStart(2, '0')}-${br[1].padStart(2, '0')}`
  return date?.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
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

function xmlSupplierKey(item: XmlItem) {
  return (item.supplierTaxId || normalizeText(item.supplier)).replace(/\D/g, '') || normalizeText(item.supplier)
}

function xmlIdentity(item: XmlItem) {
  if (item.accessKey) return `${item.accessKey}:${item.itemNumber || item.code || normalizeText(item.description)}`
  return `${normalizeDocument(item.invoice)}:${normalizeText(item.supplier)}:${item.itemNumber || item.code || normalizeText(item.description)}:${item.quantity}`
}

function TablePagination({ page, totalPages, onPage }: { page: number; totalPages: number; onPage: (page: number) => void }) {
  return <div className="top-pagination"><span>Página {page} de {totalPages}</span><button disabled={page === 1} onClick={() => onPage(page - 1)} title="Página anterior"><ChevronLeft size={18}/></button><button disabled={page === totalPages} onClick={() => onPage(page + 1)} title="Próxima página"><ChevronRight size={18}/></button></div>
}

function XmlReconciliation({ movements, onRequestSpreadsheet }: Props) {
  const inputRef = useRef<HTMLInputElement>(null)
  const supplierInputRef = useRef<HTMLInputElement>(null)
  const [xmlItems, setXmlItems] = useState<XmlItem[]>(readSavedXmlItems)
  const [files, setFiles] = useState<string[]>(() => [...new Set(readSavedXmlItems().map(item => item.fileName))])
  const [error, setError] = useState('')
  const [search, setSearch] = useState('')
  const [monthFilter, setMonthFilter] = useState('')
  const [statusFilter, setStatusFilter] = useState('')
  const [productFilter, setProductFilter] = useState<ProductCategory | ''>('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')
  const [processing, setProcessing] = useState(false)
  const [ignoredFiles, setIgnoredFiles] = useState(0)
  const [activeView, setActiveView] = useState<'xls' | 'xmlOnly'>('xls')
  const [page, setPage] = useState(1)
  const [operationDetails, setOperationDetails] = useState<{ supplier: string; invoice: string; nature: string } | null>(null)
  const [movementDetails, setMovementDetails] = useState<{ document: string; movements: Movement[] } | null>(null)
  const [supplierLinks, setSupplierLinks] = useState<Record<string, string>>(readSupplierLinks)
  const [supplierRegistry, setSupplierRegistry] = useState<SupplierRegistration[]>([])
  const [supplierImportMessage, setSupplierImportMessage] = useState('')
  const [supplierImporting, setSupplierImporting] = useState(false)

  useEffect(() => {
    try { localStorage.setItem('auditoria-xml-itens-v3', JSON.stringify(xmlItems)) } catch { /* Os itens permanecem disponíveis durante a sessão. */ }
  }, [xmlItems])

  useEffect(() => {
    readSupplierRegistry().then(setSupplierRegistry).catch(() => setError('Não foi possível carregar o cadastro de fornecedores salvo.'))
    localStorage.removeItem(SUPPLIER_REGISTRY_KEY)
  }, [])

  const importSupplierRegistry = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return
    setSupplierImporting(true)
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false })
      const sheet = workbook.Sheets[workbook.SheetNames[0]]
      const rows = XLSX.utils.sheet_to_json<(string | number)[]>(sheet, { header: 1, defval: '', raw: false })
      const imported = new Map<string, SupplierRegistration>()
      rows.forEach(row => {
        const code = normalizeSupplierCode(String(row[0] ?? ''))
        const name = String(row[1] ?? '').trim()
        const taxId = String(row[15] ?? '').replace(/\D/g, '')
        if (!code || !taxId || !/^\d{11}$|^\d{14}$/.test(taxId)) return
        imported.set(code, { code, name: name || 'Sem nome', taxId })
      })
      if (!imported.size) throw new Error('Nenhum fornecedor válido foi encontrado nas colunas A, B e P.')
      const merged = new Map(supplierRegistry.map(item => [item.code, item]))
      imported.forEach((item, code) => merged.set(code, item))
      const updatedRegistry = [...merged.values()]
      await saveSupplierRegistry(updatedRegistry)
      setSupplierRegistry(updatedRegistry)
      setSupplierImportMessage(`${imported.size} fornecedor(es) importado(s) de ${file.name}.`)
      setError('')
    } catch (cause) {
      setSupplierImportMessage('')
      setError(cause instanceof Error ? cause.message : 'Não foi possível ler o cadastro de fornecedores.')
    } finally {
      event.target.value = ''
      setSupplierImporting(false)
    }
  }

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
        const supplierTaxId = issuer ? text(issuer, 'CNPJ') || text(issuer, 'CPF') : ''
        const accessKey = accessKeyFromXml(xml)
        if (!invoice || !details.length) { ignored += 1; continue }
        details.forEach((detail, index) => {
          const product = elements(detail, 'prod')[0] || detail
          const description = text(product, 'xProd')
          if (!targetCategory(description)) return
          imported.push({
            id: `${accessKey || document.name}-${detail.getAttribute('nItem') || index + 1}`,
            fileName: document.name,
            invoice,
            accessKey,
            itemNumber: detail.getAttribute('nItem') || String(index + 1),
            issueDate,
            supplier,
            supplierTaxId,
            operationNature,
            code: text(product, 'cProd'),
            description,
            quantity: Number(text(product, 'qCom').replace(',', '.')) || 0,
            unit: text(product, 'uCom'),
          })
        })
        importedFiles.push(document.name)
      }
      if (!imported.length) throw new Error('Nenhum item de Farelo de soja, Milho ou Sorgo foi encontrado nos XMLs.')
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
    xmlItems.filter(item => targetCategory(item.description)).forEach(item => unique.set(xmlIdentity(item), item))
    return [...unique.values()]
  }, [xmlItems])
  const duplicateCount = xmlItems.filter(item => targetCategory(item.description)).length - uniqueXmlItems.length
  const entryMovements = useMemo(() => movements.filter(movement => movement.transactionCode === '90220' && targetCategory(movement.productDescription)), [movements])
  const missingSupplierCodeCount = entryMovements.filter(movement => !movement.supplierCode?.trim()).length
  const supplierDirectory = useMemo(() => {
    const directory = new Map<string, { key: string; name: string; taxId: string }>()
    uniqueXmlItems.forEach(item => {
      const key = xmlSupplierKey(item)
      directory.set(key, { key, name: item.supplier || 'Sem fornecedor', taxId: item.supplierTaxId || '' })
    })
    return [...directory.values()].sort((left, right) => left.name.localeCompare(right.name))
  }, [uniqueXmlItems])
  const supplierRegistryByCode = useMemo(() => new Map(supplierRegistry.map(item => [normalizeSupplierCode(item.code), item])), [supplierRegistry])

  useEffect(() => {
    if (!supplierRegistry.length || !supplierDirectory.length) return
    const xmlKeysByTaxId = new Map(supplierDirectory.filter(item => item.taxId).map(item => [item.taxId.replace(/\D/g, ''), item.key]))
    const updated = { ...supplierLinks }
    let changed = false
    supplierRegistry.forEach(item => {
      const xmlKey = xmlKeysByTaxId.get(item.taxId)
      const code = normalizeSupplierCode(item.code)
      if (xmlKey && updated[code] !== xmlKey) {
        updated[code] = xmlKey
        changed = true
      }
    })
    if (changed) {
      setSupplierLinks(updated)
      saveSupplierLinks(updated)
    }
  }, [supplierRegistry, supplierDirectory, supplierLinks])

  const supplierCandidates = useMemo(() => {
    const candidates = new Map<string, Set<string>>()
    entryMovements.forEach(movement => {
      const code = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      const matches = uniqueXmlItems.filter(item => normalizeDocument(item.invoice) === normalizeDocument(movement.document) && targetCategory(item.description) === targetCategory(movement.productDescription))
      const set = candidates.get(code) || new Set<string>()
      matches.forEach(item => set.add(xmlSupplierKey(item)))
      candidates.set(code, set)
    })
    return candidates
  }, [entryMovements, uniqueXmlItems])
  const supplierCodes = useMemo(() => {
    const directory = new Map<string, Set<string>>()
    entryMovements.forEach(movement => {
      const code = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      const documents = directory.get(code) || new Set<string>()
      documents.add(normalizeDocument(movement.document))
      directory.set(code, documents)
    })
    return [...directory.entries()].map(([code, documents]) => ({ code, documentCount: documents.size })).sort((left, right) => left.code.localeCompare(right.code, 'pt-BR', { numeric: true }))
  }, [entryMovements])
  const unlinkedSupplierCount = supplierCodes.filter(item => !supplierLinks[item.code]).length
  const updateSupplierLink = (code: string, supplierKey: string) => {
    const updated = { ...supplierLinks }
    if (supplierKey) updated[code] = supplierKey
    else delete updated[code]
    setSupplierLinks(updated)
    saveSupplierLinks(updated)
  }
  const supplierOptions = (code: string) => {
    const candidates = supplierCandidates.get(code) || new Set<string>()
    return [...supplierDirectory].sort((left, right) => Number(candidates.has(right.key)) - Number(candidates.has(left.key)) || left.name.localeCompare(right.name))
  }
  const adjustedDocuments = useMemo(() => {
    const flags = new Map<string, '90204' | '90241'>()
    movements.forEach(movement => {
      const document = normalizeDocument(movement.document)
      const category = targetCategory(movement.productDescription)
      const supplierCode = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      if (!document || !category) return
      const key = `${document}|${category}|${supplierCode}`
      if (movement.transactionCode === '90204') flags.set(key, '90204')
      else if (movement.transactionCode === '90241' && flags.get(key) !== '90204') flags.set(key, '90241')
    })
    return flags
  }, [movements])
  const xmlIndex = useMemo(() => {
    const index = new Map<string, XmlItem[]>()
    uniqueXmlItems.forEach(item => {
      const key = `${normalizeDocument(item.invoice)}|${targetCategory(item.description)}|${xmlSupplierKey(item)}`
      index.set(key, [...(index.get(key) || []), item])
    })
    return index
  }, [uniqueXmlItems])
  const groupedEntries = useMemo(() => {
    const groups = new Map<string, { movement: Movement; movements: Movement[]; xlsQuantity: number; supplierCode: string }>()
    entryMovements.forEach(movement => {
      const supplierCode = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      const key = `${normalizeDocument(movement.document)}|${targetCategory(movement.productDescription)}|${supplierCode}`
      const current = groups.get(key)
      if (current) {
        current.movements.push(movement)
        current.xlsQuantity += parseBrazilianNumber(movement.quantity)
      } else groups.set(key, { movement, movements: [movement], xlsQuantity: parseBrazilianNumber(movement.quantity), supplierCode })
    })
    return [...groups.values()]
  }, [entryMovements])
  const allMovementIndex = useMemo(() => {
    const index = new Map<string, Movement[]>()
    movements.filter(movement => normalizeDocument(movement.document) && targetCategory(movement.productDescription)).forEach(movement => {
      const supplierCode = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      const key = `${normalizeDocument(movement.document)}|${targetCategory(movement.productDescription)}|${supplierCode}`
      index.set(key, [...(index.get(key) || []), movement])
    })
    return index
  }, [movements])
  const movementIndex = useMemo(() => {
    const index = new Map<string, Movement[]>()
    entryMovements.forEach(movement => {
      const supplierCode = normalizeSupplierCode(movement.supplierCode) || 'Sem código'
      const linkedSupplier = supplierCode === 'Sem código' ? undefined : supplierLinks[supplierCode]
      if (!linkedSupplier) return
      const key = `${normalizeDocument(movement.document)}|${targetCategory(movement.productDescription)}|${linkedSupplier}`
      index.set(key, [...(index.get(key) || []), movement])
    })
    return index
  }, [entryMovements, supplierLinks])

  const xlsReconciliation = useMemo(() => groupedEntries.map(group => {
    const movement = group.movement
    const movementCategory = targetCategory(movement.productDescription)
    const linkedSupplier = group.supplierCode === 'Sem código' ? undefined : supplierLinks[group.supplierCode]
    const documentItems = linkedSupplier ? xmlIndex.get(`${normalizeDocument(movement.document)}|${movementCategory}|${linkedSupplier}`) || [] : []
    const ranked = documentItems.map(item => ({ item, score: nameScore(movement.productDescription, item.description) })).filter(result => result.score > 0).sort((a, b) => b.score - a.score)
    const best = ranked[0]
    const xlsQuantity = group.xlsQuantity
    const xmlQuantity = documentItems.reduce((sum, item) => sum + xmlQuantityInKg(item), 0)
    const difference = xlsQuantity - xmlQuantity
    const status: ReconciliationStatus = !linkedSupplier ? 'unlinkedSupplier' : !documentItems.length ? 'missingXml' : !best ? 'missingProduct' : Math.abs(difference) < 0.00001 ? 'ok' : 'different'
    const movementKey = `${normalizeDocument(movement.document)}|${movementCategory}|${group.supplierCode}`
    const relatedMovements = allMovementIndex.get(movementKey) || group.movements
    return { movement, supplierCode: group.supplierCode, linkedSupplier, movementCount: group.movements.length, relatedMovements, adjustmentCode: adjustedDocuments.get(movementKey), xmlItem: best?.item, score: best?.score || 0, xlsQuantity, xmlQuantity, difference, status }
  }), [groupedEntries, xmlIndex, adjustedDocuments, allMovementIndex, supplierLinks])

  const xmlOnly = useMemo(() => uniqueXmlItems.map(item => {
    const itemCategory = targetCategory(item.description)
    const documentMovements = movementIndex.get(`${normalizeDocument(item.invoice)}|${itemCategory}|${xmlSupplierKey(item)}`) || []
    const hasProduct = documentMovements.some(movement => nameScore(movement.productDescription, item.description) > 0)
    return { item, reason: !documentMovements.length ? 'Fornecedor/documento não localizado na transação 90220' : !hasProduct ? 'Produto não localizado na entrada 90220' : '' }
  }).filter(result => result.reason), [uniqueXmlItems, movementIndex])

  const rowMatchesDate = (date: string) => (!monthFilter || monthKey(date) === monthFilter) && (!startDate || dateKey(date) >= startDate) && (!endDate || dateKey(date) <= endDate)
  const filteredXls = xlsReconciliation.filter(row => {
    const term = normalizeText(`${row.movement.document} ${row.supplierCode} ${row.movement.productDescription} ${row.xmlItem?.supplier || ''} ${row.xmlItem?.supplierTaxId || ''} ${row.xmlItem?.description || ''}`)
    return (!search || term.includes(normalizeText(search))) && (!statusFilter || row.status === statusFilter) &&
      (!productFilter || targetCategory(row.movement.productDescription) === productFilter) && rowMatchesDate(row.movement.date)
  })
  const filteredXmlOnly = xmlOnly.filter(row => {
    const term = normalizeText(`${row.item.invoice} ${row.item.supplier} ${row.item.description} ${row.item.operationNature}`)
    return (!search || term.includes(normalizeText(search))) && (!productFilter || targetCategory(row.item.description) === productFilter) && rowMatchesDate(row.item.issueDate)
  })
  const activeResults = activeView === 'xls' ? filteredXls : filteredXmlOnly
  const totalPages = Math.max(1, Math.ceil(activeResults.length / PAGE_SIZE))
  const pagedXls = activeView === 'xls' ? filteredXls.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE) : []
  const pagedXmlOnly = activeView === 'xmlOnly' ? filteredXmlOnly.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE) : []
  const activeDates = activeView === 'xls' ? xlsReconciliation.map(row => row.movement.date) : xmlOnly.map(row => row.item.issueDate)
  const monthOptions = [...new Set(activeDates.map(monthKey).filter(Boolean))].sort().reverse()
  const activeXmlItems = activeView === 'xls' ? filteredXls.map(row => row.xmlItem).filter((item): item is XmlItem => Boolean(item)) : filteredXmlOnly.map(row => row.item)
  const supplierSummary = [...activeXmlItems.reduce((grouped, item) => {
    const supplier = item.supplier?.trim() || 'Sem fornecedor'
    grouped.set(supplier, (grouped.get(supplier) || 0) + xmlQuantityInKg(item))
    return grouped
  }, new Map<string, number>()).entries()].sort((a, b) => b[1] - a[1])

  const confirmedQuantity = filteredXls.filter(row => row.status === 'ok').reduce((sum, row) => sum + row.xlsQuantity, 0)
  const differenceQuantity = filteredXls.filter(row => row.status === 'different').reduce((sum, row) => sum + Math.abs(row.difference), 0)
  const xlsWithoutXmlQuantity = filteredXls.filter(row => row.status === 'missingXml' || row.status === 'missingProduct').reduce((sum, row) => sum + row.xlsQuantity, 0)
  const xmlOnlyQuantity = filteredXmlOnly.reduce((sum, row) => sum + xmlQuantityInKg(row.item), 0)
  const xmlOnlyNotes = new Set(filteredXmlOnly.map(row => `${row.item.accessKey || row.item.invoice}:${row.item.supplier}`)).size

  useEffect(() => { setPage(1) }, [activeView, search, monthFilter, statusFilter, productFilter, startDate, endDate])
  useEffect(() => { if (page > totalPages) setPage(totalPages) }, [page, totalPages])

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
    {missingSupplierCodeCount > 0 && <div className="supplier-code-warning"><AlertTriangle size={18}/><div><strong>{missingSupplierCodeCount} entrada(s) 90220 estão sem código de fornecedor</strong><span>A planilha de movimentações carregada não trouxe a coluna de fornecedor. Reimporte-a para aplicar os vínculos por CNPJ.</span></div><button className="primary" onClick={onRequestSpreadsheet}><Upload size={16}/>Reimportar movimentações</button></div>}

    {!!xmlItems.length && <>
      <section className="supplier-link-card">
        <div className="supplier-link-heading"><div><span className="eyebrow">VINCULAÇÃO DE FORNECEDORES</span><h2>Código interno XLS × fornecedor do XML</h2><p>Importe o cadastro com código na coluna A, nome na B e CNPJ/CPF na P.</p>{supplierImportMessage && <small className="supplier-import-message"><CheckCircle2 size={14}/>{supplierImportMessage}</small>}</div><div className="supplier-link-actions"><input ref={supplierInputRef} hidden type="file" accept=".xls,.xlsx,.xlsm,.csv" onChange={importSupplierRegistry}/><button className="primary" disabled={supplierImporting} onClick={() => supplierInputRef.current?.click()}><FileSpreadsheet size={16}/>{supplierImporting ? 'Lendo cadastro…' : 'Importar fornecedores'}</button>{unlinkedSupplierCount > 0 ? <div className="supplier-link-alert"><AlertTriangle size={18}/><strong>{unlinkedSupplierCount} código(s) pendente(s)</strong></div> : <div className="supplier-link-ok"><CheckCircle2 size={18}/>Todos vinculados</div>}</div></div>
        <div className="supplier-link-table"><table><thead><tr><th>Código interno XLS</th><th>Documentos 90220</th><th>Fornecedor XML (nome e CNPJ/CPF)</th><th>Status</th></tr></thead><tbody>{supplierCodes.map(item => { const candidates = supplierCandidates.get(item.code) || new Set<string>(); return <tr key={item.code}><td><strong>{item.code}</strong>{supplierRegistryByCode.get(item.code) && <small>{supplierRegistryByCode.get(item.code)?.name} — {supplierRegistryByCode.get(item.code)?.taxId}</small>}</td><td>{item.documentCount.toLocaleString('pt-BR')}</td><td><select value={supplierLinks[item.code] || ''} onChange={event => updateSupplierLink(item.code, event.target.value)}><option value="">Selecione o fornecedor…</option>{supplierOptions(item.code).map(supplier => <option key={supplier.key} value={supplier.key}>{candidates.has(supplier.key) ? 'Sugerido — ' : ''}{supplier.name}{supplier.taxId ? ` — ${supplier.taxId}` : ''}</option>)}</select></td><td><span className={`match-status ${supplierLinks[item.code] ? 'ok' : 'missing'}`}>{supplierLinks[item.code] ? 'Vinculado' : 'Pendente'}</span></td></tr> })}</tbody></table></div>
      </section>
      <div className="reconciliation-tabs"><button className={activeView === 'xls' ? 'active' : ''} onClick={() => { setActiveView('xls'); setStatusFilter(''); setMonthFilter('') }}>Entradas XLS — 90220 <b>{entryMovements.length}</b></button><button className={activeView === 'xmlOnly' ? 'active' : ''} onClick={() => { setActiveView('xmlOnly'); setStatusFilter(''); setMonthFilter('') }}>XML sem entrada no XLS <b>{xmlOnly.length}</b></button></div>
      <section className="reconciliation-filterbar"><label>Produto auditado<select value={productFilter} onChange={event => setProductFilter(event.target.value as ProductCategory | '')}><option value="">Todos os itens</option><option value="fareloSoja">Farelo de soja</option><option value="milho">Milho</option><option value="sorgo">Sorgo</option></select></label><label>Competência<select value={monthFilter} onChange={event => setMonthFilter(event.target.value)}><option value="">Todos os meses/anos</option>{monthOptions.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select></label>{activeView === 'xls' && <label>Status<select value={statusFilter} onChange={event => setStatusFilter(event.target.value)}><option value="">Todos os status</option><option value="ok">Confirmados</option><option value="different">Com diferença</option><option value="unlinkedSupplier">Fornecedor não vinculado</option><option value="missingXml">XLS sem XML</option><option value="missingProduct">Produto sem correspondência</option></select></label>}<label>Data inicial<input type="date" value={startDate} max={endDate || undefined} onChange={event => setStartDate(event.target.value)}/></label><label>Data final<input type="date" value={endDate} min={startDate || undefined} onChange={event => setEndDate(event.target.value)}/></label><span>{(activeView === 'xls' ? filteredXls.length : filteredXmlOnly.length).toLocaleString('pt-BR')} item(ns) no filtro</span></section>

      {activeView === 'xls' ? <section className="reconciliation-stats four-stats"><article><FileSpreadsheet/><div><strong>{filteredXls.length}</strong><span>Entradas XLS — 90220</span></div></article><article className="ok"><CheckCircle2/><div><strong>{formatQuantity(confirmedQuantity)}</strong><span>Quantidade confirmada</span></div></article><article className="different"><AlertTriangle/><div><strong>{formatQuantity(differenceQuantity)}</strong><span>Quantidade em diferença</span></div></article><article className="missing"><XCircle/><div><strong>{formatQuantity(xlsWithoutXmlQuantity)}</strong><span>Quantidade XLS sem XML</span></div></article></section> : <section className="reconciliation-stats"><article className="missing"><XCircle/><div><strong>{filteredXmlOnly.length}</strong><span>Itens XML sem entrada</span></div></article><article className="different"><AlertTriangle/><div><strong>{xmlOnlyNotes}</strong><span>Notas fiscais afetadas</span></div></article><article><FileCode2/><div><strong>{formatQuantity(xmlOnlyQuantity)}</strong><span>Quantidade XML pendente</span></div></article></section>}

      {!!supplierSummary.length && <section className="supplier-summary"><div className="supplier-summary-title"><span className="eyebrow">QUANTIDADE POR FORNECEDOR</span><strong>Totais dos itens filtrados</strong></div><div className="supplier-cards">{supplierSummary.map(([supplier, quantity]) => <article key={supplier}><span title={supplier}>{shortSupplier(supplier)}</span><strong>{formatQuantity(quantity)}</strong><small>quantidade no XML</small></article>)}</div></section>}

      <section className="reconciliation-card">
        <div className="reconciliation-toolbar"><div><span className="eyebrow">{activeView === 'xls' ? 'BASE OFICIAL: TRANSAÇÕES 90220' : 'PENDÊNCIAS DO XML'}</span><h2>{activeView === 'xls' ? 'Entradas do XLS × Nota fiscal' : 'XMLs sem entrada correspondente no XLS'}</h2></div><div className="reconciliation-toolbar-actions"><label><Search size={17}/><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nota, fornecedor ou produto…"/></label><TablePagination page={page} totalPages={totalPages} onPage={setPage}/></div></div>
        <div className="reconciliation-table-wrap">{activeView === 'xls' ? <table className="reconciliation-table"><thead><tr><th>Documento</th><th>Data XLS</th><th>Produto XLS</th><th>Quantidade XLS (KG)</th><th>Fornecedor XML</th><th>Produto XML</th><th>Quantidade XML convertida (KG)</th><th>Diferença</th><th>Status</th></tr></thead><tbody>{pagedXls.map(row => <tr key={row.movement.id} className={row.adjustmentCode === '90204' ? 'reconciliation-critical-row' : row.adjustmentCode === '90241' ? 'reconciliation-reversal-row' : ''}><td><strong>{row.movement.document || '—'}</strong><small>Fornecedor XLS: {row.supplierCode}</small>{row.adjustmentCode && <small className={row.adjustmentCode === '90204' ? 'document-flag critical' : 'document-flag reversal'}>{row.adjustmentCode === '90204' ? 'Ajuste 90204' : 'Estorno 90241'}</small>}</td><td className="stock-cell"><strong>{formatDateBr(row.movement.date)}</strong></td><td>{row.movement.productDescription || 'Sem descrição'}{row.movementCount > 1 && <small>{row.movementCount} movimentos 90220 somados</small>}{row.relatedMovements.length > 1 && <button className="movement-details-button" onClick={() => setMovementDetails({ document: row.movement.document, movements: row.relatedMovements })}>Ver {row.relatedMovements.length} transações</button>}</td><td className="number stock-cell">{formatQuantity(row.xlsQuantity)}</td><td className="xml-cell supplier-cell">{row.xmlItem ? <button className="supplier-info-button" title={'Natureza da operação: ' + (row.xmlItem.operationNature || 'Não informada')} onClick={() => openOperation(row.xmlItem!)}>{shortSupplier(row.xmlItem.supplier)}</button> : row.status === 'unlinkedSupplier' ? 'Vincular código ' + row.supplierCode : '—'}</td><td>{row.xmlItem?.description || '—'}</td><td className="number xml-cell">{row.xmlItem ? `${formatQuantity(row.xmlQuantity)} KG` : '—'}</td><td className={`number ${row.status === 'different' ? 'difference-different' : row.status === 'ok' ? 'difference-ok' : ''}`}>{row.xmlItem ? formatQuantity(row.difference) : '—'}</td><td><span className={`match-status ${row.status === 'ok' ? 'ok' : row.status === 'different' ? 'different' : 'missing'}`}>{row.status === 'ok' ? 'Confere' : row.status === 'different' ? 'Diferença' : row.status === 'missingXml' ? 'XML não localizado' : row.status === 'unlinkedSupplier' ? 'Fornecedor não vinculado' : 'Produto não localizado'}</span>{row.xmlItem && <small>{Math.round(row.score * 100)}% nome</small>}</td></tr>)}</tbody></table> : <table className="reconciliation-table"><thead><tr><th>Documento XML</th><th>Data XML</th><th>Fornecedor</th><th>Natureza da operação</th><th>Produto XML</th><th>Quantidade XML</th><th>Motivo</th></tr></thead><tbody>{pagedXmlOnly.map(row => <tr key={xmlIdentity(row.item)}><td><strong>{row.item.invoice}</strong></td><td>{formatDateBr(row.item.issueDate)}</td><td className="xml-cell supplier-cell"><button className="supplier-info-button" title={'Natureza da operação: ' + row.item.operationNature} onClick={() => openOperation(row.item)}>{shortSupplier(row.item.supplier)}</button></td><td>{row.item.operationNature || 'Não informada'}</td><td>{row.item.description}</td><td className="number xml-cell">{formatQuantity(xmlQuantityInKg(row.item))} KG</td><td><span className="match-status missing">{row.reason}</span></td></tr>)}</tbody></table>}</div>
        {!(activeView === 'xls' ? filteredXls.length : filteredXmlOnly.length) && <div className="no-reconciliation">Nenhum item encontrado para os filtros selecionados.</div>}
      </section>
    </>}

    {movementDetails && <div className="modal-backdrop" onMouseDown={() => setMovementDetails(null)}><div className="modal movement-details-modal" onMouseDown={event => event.stopPropagation()}><span className="eyebrow">MOVIMENTOS DO DOCUMENTO</span><h2>Documento {movementDetails.document}</h2><p>A conciliação soma somente as linhas 90220. Os demais códigos são exibidos para conferência.</p><div className="movement-details-table"><table><thead><tr><th>Data</th><th>Fornecedor XLS</th><th>Transação</th><th>E/S</th><th>Quantidade</th><th>Produto</th></tr></thead><tbody>{movementDetails.movements.map(movement => <tr key={movement.id} className={movement.transactionCode === '90204' ? 'critical' : movement.transactionCode === '90241' ? 'reversal' : ''}><td>{formatDateBr(movement.date)}</td><td>{movement.supplierCode || 'Sem código'}</td><td><strong>{movement.transactionCode}</strong><small>{movement.transactionCode === '90220' ? 'Entrada NF' : movement.transactionCode === '90204' ? 'Ajuste de estoque' : movement.transactionCode === '90241' ? 'Estorno de consumo' : 'Outra transação'}</small></td><td>{movement.direction || '—'}</td><td>{movement.quantity || '—'} KG</td><td>{movement.productDescription}</td></tr>)}</tbody></table></div><div className="modal-actions"><button className="primary" onClick={() => setMovementDetails(null)}>Fechar</button></div></div></div>}

    {operationDetails && <div className="modal-backdrop" onMouseDown={() => setOperationDetails(null)}><div className="modal operation-modal" onMouseDown={event => event.stopPropagation()}><span className="eyebrow">NATUREZA DA OPERAÇÃO</span><h2>{operationDetails.nature}</h2><dl><div><dt>Fornecedor</dt><dd>{operationDetails.supplier}</dd></div><div><dt>Nota fiscal</dt><dd>{operationDetails.invoice}</dd></div></dl><div className="modal-actions"><button className="primary" onClick={() => setOperationDetails(null)}>Fechar</button></div></div></div>}
  </>
}

export default memo(XmlReconciliation)

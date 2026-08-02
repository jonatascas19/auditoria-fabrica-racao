import { memo, useEffect, useMemo, useState } from 'react'
import { AlertTriangle, ArrowRightLeft, CheckCircle2, Factory, Scale } from 'lucide-react'
import type { Movement } from './App'
import './system-production.css'

type Props = { movements: Movement[] }
type Ingredient = 'fareloSoja' | 'milho' | 'sorgo'
type ProductionRow = { id: number; date: string; time: string; type: string; farelo: number; sorgo: number; milho: number }
type ProductionData = { rows: ProductionRow[]; fileName: string }

const INGREDIENTS: Ingredient[] = ['fareloSoja', 'milho', 'sorgo']
const LABELS: Record<Ingredient, string> = { fareloSoja: 'Farelo de soja', milho: 'Milho', sorgo: 'Sorgo' }
const normalize = (value: string) => value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '')
const category = (description: string): Ingredient | null => {
  const value = normalize(description || '')
  if (value.includes('farelo') && value.includes('soja')) return 'fareloSoja'
  if (value.includes('milho')) return 'milho'
  if (value.includes('sorgo')) return 'sorgo'
  return null
}
const parseNumber = (value?: string) => {
  const text = String(value || '').replace(/\s/g, '')
  const parsed = text.includes(',') ? Number(text.replace(/\./g, '').replace(',', '.')) : Number(text)
  return Number.isFinite(parsed) ? parsed : 0
}
const movementDateKey = (date: string) => {
  const match = date?.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})/)
  if (!match) return date?.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
  const year = match[3].length === 2 ? `20${match[3]}` : match[3]
  return `${year}-${match[2].padStart(2, '0')}-${match[1].padStart(2, '0')}`
}
const productionDateKey = (date: string) => {
  const match = date?.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})/)
  if (!match) return date?.match(/^(\d{4})-(\d{2})-(\d{2})/)?.[0] || ''
  const year = match[3].length === 2 ? `20${match[3]}` : match[3]
  return `${year}-${match[1].padStart(2, '0')}-${match[2].padStart(2, '0')}`
}
const monthKey = (date: string) => date.slice(0, 7)
const formatMonth = (value: string) => {
  const [year, month] = value.split('-')
  return new Date(Number(year), Number(month) - 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' })
}
const formatKg = (value: number) => value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
const formatPercent = (value: number) => value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + '%'
const percentDifference = (difference: number, reference: number) => reference ? (difference / reference) * 100 : 0

function loadProductionData(): Promise<ProductionData | null> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('auditoria-fabrica', 1)
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains('datasets')) request.result.createObjectStore('datasets')
    }
    request.onerror = () => reject(request.error)
    request.onsuccess = () => {
      const db = request.result
      const get = db.transaction('datasets', 'readonly').objectStore('datasets').get('production')
      get.onsuccess = () => { const result = get.result || null; db.close(); resolve(result) }
      get.onerror = () => { db.close(); reject(get.error) }
    }
  })
}

function SystemProductionReconciliation({ movements }: Props) {
  const [production, setProduction] = useState<ProductionData | null>(null)
  const [ingredientFilter, setIngredientFilter] = useState<Ingredient | ''>('')
  const [monthFilter, setMonthFilter] = useState('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')

  useEffect(() => {
    const refresh = () => loadProductionData().then(setProduction).catch(() => setProduction(null))
    refresh()
    window.addEventListener('auditoria-production-updated', refresh)
    return () => window.removeEventListener('auditoria-production-updated', refresh)
  }, [])

  const movementMonths = movements.map(row => monthKey(movementDateKey(row.date))).filter(Boolean)
  const productionMonths = (production?.rows || []).map(row => monthKey(productionDateKey(row.date))).filter(Boolean)
  const months = [...new Set([...movementMonths, ...productionMonths])].sort().reverse()
  const dateMatches = (date: string) => (!monthFilter || monthKey(date) === monthFilter) && (!startDate || date >= startDate) && (!endDate || date <= endDate)
  const filteredMovements = useMemo(() => movements.filter(row => dateMatches(movementDateKey(row.date)) && category(row.productDescription)), [movements, monthFilter, startDate, endDate])
  const filteredProduction = useMemo(() => (production?.rows || []).filter(row => dateMatches(productionDateKey(row.date))), [production, monthFilter, startDate, endDate])

  const analysis = INGREDIENTS.map(ingredient => {
    const ingredientMovements = filteredMovements.filter(row => category(row.productDescription) === ingredient)
    const outputs = ingredientMovements.filter(row => row.transactionCode === '90251').reduce((sum, row) => sum + parseNumber(row.quantity), 0)
    const reversals = ingredientMovements.filter(row => row.transactionCode === '90241').reduce((sum, row) => sum + parseNumber(row.quantity), 0)
    const netSystemConsumption = outputs - reversals
    const productionQuantity = filteredProduction.reduce((sum, row) => sum + (ingredient === 'fareloSoja' ? row.farelo : ingredient === 'milho' ? row.milho : row.sorgo), 0)
    const systemDifference = netSystemConsumption - productionQuantity
    const entries = ingredientMovements.filter(row => row.transactionCode === '90220').reduce((sum, row) => sum + parseNumber(row.quantity), 0)
    const movementsWithBalance = ingredientMovements.filter(row => parseNumber(row.stockBalance) || row.stockBalance === '0' || row.stockBalance === '0,00')
      .sort((left, right) => movementDateKey(left.date).localeCompare(movementDateKey(right.date)) || left.id - right.id)
    const finalBalance = movementsWithBalance.length ? parseNumber(movementsWithBalance[movementsWithBalance.length - 1].stockBalance) : 0
    const inferredConsumption = entries - finalBalance
    const balanceDifference = inferredConsumption - productionQuantity
    return { ingredient, outputs, reversals, netSystemConsumption, productionQuantity, systemDifference, systemPercent: percentDifference(systemDifference, productionQuantity), entries, finalBalance, inferredConsumption, balanceDifference, balancePercent: percentDifference(balanceDifference, productionQuantity), hasBalance: movementsWithBalance.length > 0 }
  }).filter(row => !ingredientFilter || row.ingredient === ingredientFilter)

  const totalSystemDifference = analysis.reduce((sum, row) => sum + row.systemDifference, 0)
  const totalBalanceDifference = analysis.reduce((sum, row) => sum + row.balanceDifference, 0)

  if (!movements.length) return <section className="system-production-empty"><Scale size={34}/><h2>Importe a planilha de movimentações</h2><p>A quarta aba precisa dos movimentos do sistema para calcular as transações 90251, 90241 e 90220.</p></section>
  if (!production?.rows.length) return <section className="system-production-empty"><Factory size={34}/><h2>Importe o relatório de produção</h2><p>Use primeiro a aba Conferência Produção para carregar o XLS ou CSV da fábrica.</p></section>

  return <>
    <section className="system-production-note"><ArrowRightLeft size={22}/><div><strong>Regras desta conciliação</strong><p><b>Tabela 1:</b> consumo líquido do sistema = 90251 − 90241. <b>Tabela 2:</b> consumo inferido = entradas 90220 − último saldo da coluna Qtde Est. As duas medidas são comparadas à quantidade registrada na produção.</p></div></section>
    <section className="system-production-filters"><label>Ingrediente<select value={ingredientFilter} onChange={event => setIngredientFilter(event.target.value as Ingredient | '')}><option value="">Todos os ingredientes</option><option value="fareloSoja">Farelo de soja</option><option value="milho">Milho</option><option value="sorgo">Sorgo</option></select></label><label>Mês/ano<select value={monthFilter} onChange={event => setMonthFilter(event.target.value)}><option value="">Todos os períodos</option>{months.map(month => <option key={month} value={month}>{formatMonth(month)}</option>)}</select></label><label>Data inicial<input type="date" value={startDate} max={endDate || undefined} onChange={event => setStartDate(event.target.value)}/></label><label>Data final<input type="date" value={endDate} min={startDate || undefined} onChange={event => setEndDate(event.target.value)}/></label></section>

    <section className="system-production-stats"><article><span>Diferença sistema × produção</span><strong className={totalSystemDifference === 0 ? 'ok' : 'warning'}>{formatKg(totalSystemDifference)} KG</strong></article><article><span>Diferença entradas × saldo × produção</span><strong className={totalBalanceDifference === 0 ? 'ok' : 'warning'}>{formatKg(totalBalanceDifference)} KG</strong></article><article><span>Produções analisadas</span><strong>{filteredProduction.length.toLocaleString('pt-BR')}</strong></article></section>

    <section className="system-production-card"><div className="system-production-heading"><span className="eyebrow">CONSUMO DO SISTEMA × PRODUÇÃO</span><h2>Saídas 90251 menos estornos 90241</h2></div><div className="system-production-table"><table><thead><tr><th>Ingrediente</th><th>Saídas 90251</th><th>Estornos 90241</th><th>Consumo líquido</th><th>Quantidade produção</th><th>Diferença</th><th>Diferença %</th><th>Status</th></tr></thead><tbody>{analysis.map(row => <tr key={row.ingredient}><td><strong>{LABELS[row.ingredient]}</strong></td><td>{formatKg(row.outputs)} KG</td><td>{formatKg(row.reversals)} KG</td><td>{formatKg(row.netSystemConsumption)} KG</td><td>{formatKg(row.productionQuantity)} KG</td><td className={row.systemDifference === 0 ? 'difference-ok' : 'difference-different'}>{formatKg(row.systemDifference)} KG</td><td>{formatPercent(row.systemPercent)}</td><td>{Math.abs(row.systemPercent) <= 1 ? <span className="system-status ok"><CheckCircle2 size={13}/>Confere</span> : <span className="system-status warning"><AlertTriangle size={13}/>Revisar</span>}</td></tr>)}</tbody></table></div></section>

    <section className="system-production-card"><div className="system-production-heading"><span className="eyebrow">ENTRADAS × SALDO × PRODUÇÃO</span><h2>Entradas 90220 menos saldo final</h2></div><div className="system-production-table"><table><thead><tr><th>Ingrediente</th><th>Entradas 90220</th><th>Saldo final Qtde Est</th><th>Consumo inferido</th><th>Quantidade produção</th><th>Diferença</th><th>Diferença %</th><th>Status</th></tr></thead><tbody>{analysis.map(row => <tr key={row.ingredient}><td><strong>{LABELS[row.ingredient]}</strong></td><td>{formatKg(row.entries)} KG</td><td>{row.hasBalance ? `${formatKg(row.finalBalance)} KG` : 'Saldo não importado'}</td><td>{row.hasBalance ? `${formatKg(row.inferredConsumption)} KG` : '—'}</td><td>{formatKg(row.productionQuantity)} KG</td><td className={row.balanceDifference === 0 ? 'difference-ok' : 'difference-different'}>{row.hasBalance ? `${formatKg(row.balanceDifference)} KG` : '—'}</td><td>{row.hasBalance ? formatPercent(row.balancePercent) : '—'}</td><td>{!row.hasBalance ? <span className="system-status missing">Reimporte o XLS</span> : Math.abs(row.balancePercent) <= 1 ? <span className="system-status ok"><CheckCircle2 size={13}/>Confere</span> : <span className="system-status warning"><AlertTriangle size={13}/>Revisar</span>}</td></tr>)}</tbody></table></div></section>
  </>
}

export default memo(SystemProductionReconciliation)

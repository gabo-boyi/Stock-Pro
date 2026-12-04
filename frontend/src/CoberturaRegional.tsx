// Análisis de Traspasos — modo "Cobertura regional".
//
// Replica la planilla "Cobertura_Regional_NUBA_<fecha>_<origen>.xlsx" (armada a mano a
// partir del export "Stock_Pro_Traspasos_Odoo"): agrupa las salas NUBA en 5 regionales,
// calcula cobertura en días por sala y por regional (actual y con tránsito), etiqueta
// QUIEBRE / RIESGO DE QUIEBRE / SOBRECOBERTURA, ABC regional por unidades vendidas, y
// arma los informes de Quiebre Nacional (con fill rate) y Sobrecobertura.
//
// Todo sale del cache de /api/products (stock, ventas, OC pendientes, traspasos en
// camino) y, sólo para el fill rate, del cache de /api/purchase-orders.

import React, { useEffect, useMemo, useRef, useState } from 'react'
import XLSX from 'xlsx-js-style'
import { Search, FileSpreadsheet, RefreshCw, Info, ChevronDown } from 'lucide-react'

// ---------------------------------------------------------------------------
// Reglas
// ---------------------------------------------------------------------------

export const COB_UMBRAL_QUIEBRE = 3
export const COB_UMBRAL_RIESGO = 12
export const COB_UMBRAL_SOBRECOBERTURA = 120
const FILL_RATE_DIAS = 30

export type Etiqueta = 'QUIEBRE' | 'RIESGO DE QUIEBRE' | 'SOBRECOBERTURA' | 'NO APLICA (etiqueta)' | ''

const ETQ_QUIEBRE: Etiqueta = 'QUIEBRE'
const ETQ_RIESGO: Etiqueta = 'RIESGO DE QUIEBRE'
const ETQ_SOBRE: Etiqueta = 'SOBRECOBERTURA'
const ETQ_NO_APLICA: Etiqueta = 'NO APLICA (etiqueta)'

// Etiquetas de producto que nunca son quiebre (se muestran como NO APLICA).
const TAGS_EXCLUYEN_QUIEBRE = ['ESTACIONAL', 'POR ARCHIVAR', 'DESCONTINUADO']

interface WhRef { id: string; code: string; soloNuba?: boolean }
export interface RegionDef {
  key: string
  label: string
  almacenes: WhRef[]
  salas: WhRef[]
  // Regionales sin almacén propio: los traspasos (reglas) pendientes que llegan a sus
  // salas cuentan como tránsito, porque vienen de otra ciudad.
  reglasEnCamino: boolean
}

// Ids de stock.warehouse de Odoo (estables). Mismo agrupamiento que la planilla.
export const COB_REGIONES: RegionDef[] = [
  {
    key: 'LPZ_ATI', label: 'LPZ ATI', reglasEnCamino: false,
    almacenes: [{ id: '1', code: 'CEN' }, { id: '3', code: 'SOP' }],
    salas: [{ id: '11', code: 'N21' }, { id: '24', code: 'NPRA' }, { id: '19', code: 'NSH' }, { id: '13', code: 'NCOR' }],
  },
  {
    key: 'LPZ_EXP', label: 'LPZ Expandia', reglasEnCamino: false,
    almacenes: [{ id: '30', code: 'EACEN', soloNuba: true }],
    salas: [{ id: '31', code: 'ENMUL' }, { id: '50', code: 'EN06' }, { id: '47', code: 'ENMC' }, { id: '44', code: 'ENCNB' }, { id: '51', code: 'ENPM' }],
  },
  {
    key: 'CBA', label: 'CBA', reglasEnCamino: true,
    almacenes: [],
    salas: [{ id: '48', code: 'ENAME' }, { id: '45', code: 'ENSMC' }],
  },
  {
    key: 'SCZ', label: 'SCZ', reglasEnCamino: false,
    almacenes: [{ id: '35', code: 'EALMV', soloNuba: true }],
    salas: [{ id: '37', code: 'ENVEN' }, { id: '40', code: 'ENBEN' }, { id: '38', code: 'ENEQP' }, { id: '52', code: 'ENCNS' }, { id: '33', code: 'ENVEL' }],
  },
  {
    key: 'SUC', label: 'SUC', reglasEnCamino: true,
    almacenes: [],
    salas: [{ id: '15', code: 'NSUC' }],
  },
]

const COB_SALA_IDS = COB_REGIONES.flatMap(r => r.salas.map(s => s.id))
const COB_ALMACEN_IDS = COB_REGIONES.flatMap(r => r.almacenes.map(a => a.id))
const COB_ALMACEN_NUBA_IDS = COB_REGIONES.flatMap(r => r.almacenes.filter(a => a.soloNuba).map(a => a.id))

export type OrigenFiltro = 'NACIONAL_NA' | 'INTERNACIONAL' | 'TODOS'
const ORIGEN_LABEL: Record<OrigenFiltro, string> = { NACIONAL_NA: 'Nacional + N/A', INTERNACIONAL: 'Internacional', TODOS: 'Todos' }
const ORIGEN_FILE: Record<OrigenFiltro, string> = { NACIONAL_NA: 'Nacional_NA', INTERNACIONAL: 'Internacional', TODOS: 'Todos' }
const DEFAULT_CATEGORIAS = ['CUIDADO PERSONAL', 'FASHION']

export const coberturaDias = (stock: number, venta: number, dias: number): number | null =>
  venta > 0 ? Math.round(stock * dias / venta) : null

export const etiquetaCobertura = (cob: number | null, excluye: boolean): Etiqueta => {
  if (cob === null) return ''
  if (cob <= COB_UMBRAL_QUIEBRE) return excluye ? ETQ_NO_APLICA : ETQ_QUIEBRE
  if (cob <= COB_UMBRAL_RIESGO) return excluye ? ETQ_NO_APLICA : ETQ_RIESGO
  if (cob > COB_UMBRAL_SOBRECOBERTURA) return ETQ_SOBRE
  return ''
}

// ---------------------------------------------------------------------------
// Cálculo
// ---------------------------------------------------------------------------

interface SalaCell { stock: number; venta: number; cob: number | null; etq: Etiqueta; oc: number; reglas: number }
interface AlmacenCell { stock: number; oc: number }
export interface RegionRow {
  almacenes: Record<string, AlmacenCell>
  salas: Record<string, SalaCell>
  stockTotal: number
  ventaTotal: number
  abc: string
  cobActual: number | null
  etqActual: Etiqueta
  transito: number
  stockTransito: number
  cobTransito: number | null
  etqTransito: Etiqueta
}
export interface CobProduct {
  id: number
  codigo: string
  producto: string
  proveedor: string
  etiquetas: string
  cat1: string
  cat2: string
  origen: string
  abcGlobal: string
  nuevo: boolean
  excluye: boolean
  pendingOrders: any[]
  regions: Record<string, RegionRow | undefined>
}
export interface CobResult {
  productos: CobProduct[]
  porRegion: Record<string, CobProduct[]>
  dias: number
}

// 'AX' (producto NUEVO) cuenta como clase A en filtros y conteos de quiebre ABC A.
const abcLetter = (a: string) => (a === 'AX' ? 'A' : a)

const num = (v: unknown) => { const n = Number(v); return Number.isFinite(n) ? n : 0 }

const salesMapFor = (p: any, period: number): Record<string, number> =>
  (period === 90 ? p.sales_by_wh_90d : period === 180 ? p.sales_by_wh_180d : p.sales_by_wh) || {}

const categorySegments = (p: any): string[] =>
  String(p.category_name || '').replace(/^All products( \/ |$)/, '').split('/').map(s => s.trim()).filter(Boolean)

const abcGlobalFor = (p: any, period: number): string => {
  const v = period === 90 ? p.abc_category_90d : period === 180 ? p.abc_category_180d : p.abc_category
  return v || p.abc_category || '-'
}

export function matchesOrigen(origen: string, filtro: OrigenFiltro) {
  if (filtro === 'TODOS') return true
  const isInt = (origen || '').toUpperCase() === 'INTERNACIONAL'
  return filtro === 'INTERNACIONAL' ? isInt : !isInt
}

export function computeCoberturaRegional(
  products: any[],
  opts: { origen: OrigenFiltro; categorias: string[]; period: number; dias: number },
): CobResult {
  const catSet = opts.categorias.length ? new Set(opts.categorias) : null
  const productos: CobProduct[] = []

  for (const p of products) {
    const origen = p.origen || 'N/A'
    if (!matchesOrigen(origen, opts.origen)) continue
    const segs = categorySegments(p)
    if (catSet && !catSet.has(segs[0] || '')) continue

    const tags: string[] = Array.isArray(p.tags) ? p.tags : []
    const etiquetas = tags.join(', ')
    const etqUpper = etiquetas.toUpperCase()
    const excluye = TAGS_EXCLUYEN_QUIEBRE.some(t => etqUpper.includes(t))
    // Stock con signo real, sin negativos: una sala sobrevendida tiene 0 físico.
    const stockMap = p.raw_stock_by_wh || p.stock_by_wh || {}
    const salesMap = salesMapFor(p, opts.period)
    const pendingMap = p.pending_by_wh || {}
    const transitInMap = p.transit_in_by_wh || {}
    const stockOf = (id: string) => Math.max(0, Math.round(num(stockMap[id])))
    const ventaOf = (id: string) => Math.max(0, Math.round(num(salesMap[id])))
    const ocOf = (id: string) => Math.max(0, Math.round(num(pendingMap[id])))
    const reglasOf = (id: string) => Math.max(0, Math.round(num(transitInMap[id])))

    // Universo NUBA (igual que el export "Total NUBA" que alimentaba la planilla): stock
    // o venta en alguna sala NUBA, venta en un almacén de la regional, o stock en un
    // almacén exclusivo de NUBA (EACEN/EALMV). El stock que sólo está en CEN/SOP no
    // cuenta: esos almacenes también surten a las salas Andy's (productos de súper).
    const actividadNuba =
      COB_SALA_IDS.some(id => stockOf(id) > 0 || ventaOf(id) > 0) ||
      COB_ALMACEN_IDS.some(id => ventaOf(id) > 0) ||
      COB_ALMACEN_NUBA_IDS.some(id => stockOf(id) > 0)
    if (!actividadNuba) continue

    const regions: Record<string, RegionRow | undefined> = {}
    for (const reg of COB_REGIONES) {
      const almacenes: Record<string, AlmacenCell> = {}
      const salas: Record<string, SalaCell> = {}
      let stockTotal = 0, ventaTotal = 0, transito = 0
      for (const a of reg.almacenes) {
        const cell = { stock: stockOf(a.id), oc: ocOf(a.id) }
        almacenes[a.code] = cell
        stockTotal += cell.stock
        transito += cell.oc
      }
      for (const s of reg.salas) {
        const stock = stockOf(s.id)
        const venta = ventaOf(s.id)
        const cob = coberturaDias(stock, venta, opts.dias)
        const oc = ocOf(s.id)
        const reglas = reg.reglasEnCamino ? reglasOf(s.id) : 0
        salas[s.code] = { stock, venta, cob, etq: etiquetaCobertura(cob, excluye), oc, reglas }
        stockTotal += stock
        ventaTotal += venta
        transito += oc + reglas
      }
      // Un producto entra en la regional si tiene stock, venta o tránsito en ella.
      if (stockTotal === 0 && ventaTotal === 0 && transito === 0) continue
      const cobActual = coberturaDias(stockTotal, ventaTotal, opts.dias)
      const stockTransito = stockTotal + transito
      const cobTransito = coberturaDias(stockTransito, ventaTotal, opts.dias)
      regions[reg.key] = {
        almacenes, salas, stockTotal, ventaTotal, abc: '-',
        cobActual, etqActual: etiquetaCobertura(cobActual, excluye),
        transito, stockTransito, cobTransito, etqTransito: etiquetaCobertura(cobTransito, excluye),
      }
    }
    if (!COB_REGIONES.some(r => regions[r.key])) continue

    productos.push({
      id: p.id,
      codigo: p.barcode || p.default_code || '',
      producto: p.name || '',
      proveedor: p.provider || 'Sin Proveedor',
      etiquetas,
      cat1: segs[0] || '',
      cat2: segs[1] || '',
      origen,
      abcGlobal: abcGlobalFor(p, opts.period),
      nuevo: tags.some(t => String(t).toUpperCase() === 'NUEVO'),
      excluye,
      pendingOrders: Array.isArray(p.pending_orders) ? p.pending_orders : [],
      regions,
    })
  }

  // ABC regional: % acumulado de unidades vendidas en la regional, dentro del universo
  // filtrado. A ≤70%, B ≤85%, C ≤95%, D ≤100%; stock>0 sin venta = D; sin nada = "-"; etiqueta NUEVO = AX.
  // Se calcula ANTES de ordenar por proveedor: los empates de venta en el límite entre
  // clases se resuelven por el orden de origen de los datos (sort estable), igual que la
  // planilla.
  for (const reg of COB_REGIONES) {
    const list = productos.filter(p => p.regions[reg.key])
    const total = list.reduce((s, p) => s + p.regions[reg.key]!.ventaTotal, 0)
    const ordered = [...list].sort((a, b) => b.regions[reg.key]!.ventaTotal - a.regions[reg.key]!.ventaTotal)
    let acc = 0
    for (const p of ordered) {
      const r = p.regions[reg.key]!
      if (r.ventaTotal > 0) {
        acc += r.ventaTotal
        const pct = acc / total
        r.abc = pct <= 0.70 ? 'A' : pct <= 0.85 ? 'B' : pct <= 0.95 ? 'C' : 'D'
      } else {
        r.abc = r.stockTotal > 0 ? 'D' : '-'
      }
      // Etiqueta NUEVO: sin historial confiable, siempre AX (igual que el motor de sugeridos).
      if (p.nuevo) r.abc = 'AX'
    }
  }

  productos.sort((a, b) => a.proveedor.localeCompare(b.proveedor) || a.producto.localeCompare(b.producto))
  const porRegion: Record<string, CobProduct[]> = {}
  for (const reg of COB_REGIONES) porRegion[reg.key] = productos.filter(p => p.regions[reg.key])

  return { productos, porRegion, dias: opts.dias }
}

const isQuiebreORiesgo = (e: Etiqueta) => e === ETQ_QUIEBRE || e === ETQ_RIESGO

export const enQuiebreNacional = (p: CobProduct) =>
  COB_REGIONES.some(r => { const x = p.regions[r.key]; return !!x && isQuiebreORiesgo(x.etqTransito) })

export const enSobrecobertura = (p: CobProduct) =>
  COB_REGIONES.some(r => p.regions[r.key]?.etqTransito === ETQ_SOBRE)

const countEtq = (p: CobProduct, e: Etiqueta) =>
  COB_REGIONES.reduce((n, r) => n + (p.regions[r.key]?.etqTransito === e ? 1 : 0), 0)

const ventaTotalTodas = (p: CobProduct) =>
  COB_REGIONES.reduce((s, r) => s + (p.regions[r.key]?.ventaTotal || 0), 0)

// ---------------------------------------------------------------------------
// Fill rate (OC Orden de compra/Bloqueado hacia la regional)
// ---------------------------------------------------------------------------

export interface FillRate { rate: number | null; detail: string }

const pad2 = (n: number) => String(n).padStart(2, '0')
const fmtDdMmYy = (s: string) => {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || '')
  return m ? `${m[3]}/${m[2]}/${m[1].slice(2)}` : s
}
const fmtDdMmYyyy = (d: Date) => `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`
const isoDay = (d: Date) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`

export function buildPoIndex(poLines: any[]): Map<string, any[]> {
  const idx = new Map<string, any[]>()
  for (const l of poLines) {
    if (l.state_raw !== 'purchase' && l.state_raw !== 'done') continue
    const code = String(l.barcode || '').trim()
    if (!code) continue
    const arr = idx.get(code)
    if (arr) arr.push(l)
    else idx.set(code, [l])
  }
  return idx
}

const destinoName = (l: any) => String(l.entregar_a || '').split(':')[0].trim().toUpperCase()

export function fillRateFor(
  lines: any[] | undefined,
  regionWhNames: Set<string>,
  windowStart: string,
  etiqueta: Etiqueta,
): FillRate {
  const toRegion = (lines || []).filter(l => regionWhNames.has(destinoName(l)))
  const inWindow = toRegion.filter(l => String(l.date_order || '') >= windowStart)
  if (inWindow.length) {
    const ord = inWindow.reduce((s, l) => s + num(l.qty), 0)
    const rec = inWindow.reduce((s, l) => s + num(l.qty_received), 0)
    return { rate: ord > 0 ? rec / ord : null, detail: `${FILL_RATE_DIAS}d: ${Math.round(rec)}/${Math.round(ord)} u` }
  }
  if (!isQuiebreORiesgo(etiqueta)) return { rate: null, detail: '' }
  if (!toRegion.length) return { rate: null, detail: 'Sin compra en ventana' }
  const last = toRegion.reduce((a, b) => (String(b.date_order || '') > String(a.date_order || '') ? b : a))
  const sameOrder = toRegion.filter(l => l.order_ref === last.order_ref)
  const ord = sameOrder.reduce((s, l) => s + num(l.qty), 0)
  const rec = sameOrder.reduce((s, l) => s + num(l.qty_received), 0)
  return {
    rate: ord > 0 ? rec / ord : null,
    detail: `Últ. ${last.order_ref} ${fmtDdMmYy(String(last.date_order || ''))}: ${Math.round(rec)}/${Math.round(ord)} u`,
  }
}

// ---------------------------------------------------------------------------
// Excel
// ---------------------------------------------------------------------------

const XL_HEADER = { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { fgColor: { rgb: '1E293B' } }, alignment: { wrapText: true, vertical: 'center' } }
const XL_TITLE = { font: { bold: true, sz: 14 } }
const XL_NOTE = { font: { italic: true, color: { rgb: '475569' } } }
const XL_GROUP = { font: { bold: true, color: { rgb: 'FFFFFF' } }, fill: { fgColor: { rgb: '0F766E' } }, alignment: { horizontal: 'center' } }
const XL_ETQ: Record<string, any> = {
  [ETQ_QUIEBRE]: { font: { bold: true, color: { rgb: '9F1239' } }, fill: { fgColor: { rgb: 'FFE4E6' } } },
  [ETQ_RIESGO]: { font: { bold: true, color: { rgb: '92400E' } }, fill: { fgColor: { rgb: 'FEF3C7' } } },
  [ETQ_SOBRE]: { font: { bold: true, color: { rgb: '1E40AF' } }, fill: { fgColor: { rgb: 'DBEAFE' } } },
  [ETQ_NO_APLICA]: { font: { color: { rgb: '64748B' } }, fill: { fgColor: { rgb: 'F1F5F9' } } },
}

function sheetFromAoa(aoa: any[][], headerRow: number, opts: { widths?: number[]; titleRows?: number[]; noteRows?: number[]; groupRow?: number } = {}) {
  const ws = XLSX.utils.aoa_to_sheet(aoa)
  const ref = ws['!ref']
  if (!ref) return ws
  const range = XLSX.utils.decode_range(ref)
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      const cell = ws[addr]
      if (!cell) continue
      if (r === headerRow) cell.s = XL_HEADER
      else if (opts.groupRow === r && cell.v !== '' && cell.v != null) cell.s = XL_GROUP
      else if (opts.titleRows?.includes(r)) cell.s = XL_TITLE
      else if (opts.noteRows?.includes(r)) cell.s = XL_NOTE
      else if (r > headerRow && typeof cell.v === 'string' && XL_ETQ[cell.v]) cell.s = XL_ETQ[cell.v]
    }
  }
  const ncols = range.e.c + 1
  ws['!cols'] = Array.from({ length: ncols }, (_, i) => ({ wch: opts.widths?.[i] ?? (i === 1 ? 48 : i === 2 ? 28 : 13) }))
  ws['!rows'] = []
  ws['!rows'][headerRow] = { hpt: 42 }
  if (range.e.r > headerRow) {
    ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: headerRow, c: 0 }, e: { r: range.e.r, c: range.e.c } }) }
  }
  return ws
}

const cobOut = (c: number | null) => (c === null ? 'SIN VENTAS' : c)

export function buildCoberturaWorkbook(
  res: CobResult,
  opts: {
    origen: OrigenFiltro
    categorias: string[]
    periodLabel: string
    fillRates: Map<string, FillRate> | null
    poAmountByRef: Map<string, number> | null
    whNameById: Record<string, string>
  },
) {
  const wb = XLSX.utils.book_new()
  const { dias } = res
  const vLabel = `Venta (${opts.periodLabel})`
  const origenLabel = ORIGEN_LABEL[opts.origen]
  const leyenda = `Etiquetas: QUIEBRE ≤${COB_UMBRAL_QUIEBRE} días · RIESGO DE QUIEBRE ≤${COB_UMBRAL_RIESGO} · SOBRECOBERTURA >${COB_UMBRAL_SOBRECOBERTURA} · NO APLICA = etiqueta ESTACIONAL / POR ARCHIVAR / DESCONTINUADO (nunca es quiebre). ABC: A ≤70% · B ≤85% · C ≤95% · D ≤100% de unidades vendidas; stock>0 sin venta = D; sin stock ni venta = "-"; NUEVO = AX.`

  // --- Pestañas regionales ---
  for (const reg of COB_REGIONES) {
    const list = res.porRegion[reg.key] || []
    const salaOc = reg.salas.filter(s => list.some(p => p.regions[reg.key]!.salas[s.code].oc > 0))
    const salaReglas = reg.reglasEnCamino ? reg.salas.filter(s => list.some(p => p.regions[reg.key]!.salas[s.code].reglas > 0)) : []
    const header = ['Código', 'Producto', 'Proveedor', 'Etiquetas', 'Categoría 1', 'Categoría 2', 'Origen', 'ABC Global', '¿Excluye quiebre?']
    for (const a of reg.almacenes) header.push(`${a.code} - Stock`, `${a.code} - Tránsito`)
    for (const s of reg.salas) header.push(`${s.code} - Stock`, `${s.code} - ${vLabel}`, `${s.code} - Cobertura (días)`, `${s.code} - Etiqueta`)
    header.push(`${reg.label} - Stock total (salas + almacén)`, `${reg.label} - Venta total (${opts.periodLabel})`, `${reg.label} - ABC regional`, `${reg.label} - Cobertura actual (días)`, `${reg.label} - Etiqueta actual`)
    for (const s of reg.salas) {
      if (salaOc.includes(s)) header.push(`${s.code} - OC (SC/Validación)`)
      if (salaReglas.includes(s)) header.push(`${s.code} - Reglas en camino`)
    }
    header.push(`${reg.label} - Tránsito total`, `${reg.label} - Stock + tránsito`, `${reg.label} - Cobertura con tránsito (días)`, `${reg.label} - Etiqueta con tránsito`)

    const aoa: any[][] = [
      [`Cobertura regional ${reg.label} — ${origenLabel}`],
      ['Días de venta', dias, '(días que cubre la venta usada para la cobertura)'],
      [leyenda],
      header,
    ]
    for (const p of list) {
      const r = p.regions[reg.key]!
      const row: any[] = [p.codigo, p.producto, p.proveedor, p.etiquetas, p.cat1, p.cat2, p.origen, p.abcGlobal, p.excluye ? 'SÍ' : 'NO']
      for (const a of reg.almacenes) row.push(r.almacenes[a.code].stock, r.almacenes[a.code].oc)
      for (const s of reg.salas) { const c = r.salas[s.code]; row.push(c.stock, c.venta, cobOut(c.cob), c.etq) }
      row.push(r.stockTotal, r.ventaTotal, r.abc, cobOut(r.cobActual), r.etqActual)
      for (const s of reg.salas) {
        if (salaOc.includes(s)) row.push(r.salas[s.code].oc)
        if (salaReglas.includes(s)) row.push(r.salas[s.code].reglas)
      }
      row.push(r.transito, r.stockTransito, cobOut(r.cobTransito), r.etqTransito)
      aoa.push(row)
    }
    XLSX.utils.book_append_sheet(wb, sheetFromAoa(aoa, 3, { titleRows: [0], noteRows: [2] }), reg.label)
  }

  // --- Quiebre Nacional ---
  const quiebre = res.productos.filter(enQuiebreNacional)
  const today = new Date()
  const from = new Date(today.getTime() - FILL_RATE_DIAS * 86400000)
  {
    const groupRow: any[] = ['', '', '', '', '', '', '', '']
    const header: any[] = ['Código', 'Producto', 'Proveedor', 'Etiquetas', 'Categoría 1', 'Categoría 2', 'Origen', 'ABC Global']
    for (const reg of COB_REGIONES) {
      groupRow.push(reg.label, '', '', '', '', '')
      header.push('Stock + tránsito', vLabel, 'ABC', 'Etiqueta', 'Fill rate', 'Detalle fill rate')
    }
    header.push('# Regionales en QUIEBRE', '# Regionales en RIESGO', '', 'Proveedor', '# Productos en informe', ...COB_REGIONES.map(r => r.label), 'Total QUIEBRE', 'Total RIESGO')
    groupRow.push('', '', '', 'Resumen por proveedor – # productos en QUIEBRE por regional')

    const rows: any[][] = quiebre.map(p => {
      const row: any[] = [p.codigo, p.producto, p.proveedor, p.etiquetas, p.cat1, p.cat2, p.origen, p.abcGlobal]
      for (const reg of COB_REGIONES) {
        const r = p.regions[reg.key]
        if (!r) { row.push('-', '-', '-', '-', '-', '-'); continue }
        const fr = opts.fillRates?.get(`${p.id}|${reg.key}`)
        row.push(r.stockTransito, r.ventaTotal, r.abc, r.etqTransito, fr?.rate ?? '', fr ? fr.detail : (opts.fillRates ? '' : 'Sin datos de compras'))
      }
      row.push(countEtq(p, ETQ_QUIEBRE), countEtq(p, ETQ_RIESGO))
      return row
    })
    // Resumen por proveedor a la derecha (columnas AP en adelante, como la planilla).
    const provs = Array.from(new Set(quiebre.map(p => p.proveedor))).sort((a, b) => a.localeCompare(b))
    provs.forEach((prov, i) => {
      const ps = quiebre.filter(p => p.proveedor === prov)
      const summary = [prov, ps.length, ...COB_REGIONES.map(reg => ps.filter(p => p.regions[reg.key]?.etqTransito === ETQ_QUIEBRE).length),
        ps.reduce((s, p) => s + countEtq(p, ETQ_QUIEBRE), 0), ps.reduce((s, p) => s + countEtq(p, ETQ_RIESGO), 0)]
      if (!rows[i]) rows[i] = Array(8 + COB_REGIONES.length * 6 + 2).fill('')
      rows[i].push('', ...summary)
    })
    const aoa: any[][] = [
      [`Informe de quiebre – ${origenLabel}${opts.categorias.length ? ' · Categorías ' + opts.categorias.join(', ') : ''}`],
      ['Incluye productos con QUIEBRE o RIESGO DE QUIEBRE (cobertura con tránsito) en al menos una regional. Ordenado por proveedor y producto. "-" = producto no manejado en esa regional.'],
      [`Fill rate = recibido ÷ pedido de las OC en Orden de compra/Bloqueado con destino a la regional (almacén o salas) de los últimos ${FILL_RATE_DIAS} días (${fmtDdMmYyyy(from)} - ${fmtDdMmYyyy(today)}); si no hubo compra en ese periodo y el producto está en QUIEBRE/RIESGO, se muestra el de la última compra.`],
      [],
      groupRow,
      header,
      ...rows,
    ]
    const ws = sheetFromAoa(aoa, 5, { titleRows: [0], noteRows: [1, 2], groupRow: 4 })
    // Fill rate como porcentaje.
    const range = XLSX.utils.decode_range(ws['!ref']!)
    for (let r = 6; r <= range.e.r; r++) {
      COB_REGIONES.forEach((_, i) => {
        const cell = ws[XLSX.utils.encode_cell({ r, c: 8 + i * 6 + 4 })]
        if (cell && typeof cell.v === 'number') cell.z = '0%'
      })
    }
    XLSX.utils.book_append_sheet(wb, ws, 'Quiebre Nacional')
  }

  // --- Informe Sobrecobertura ---
  {
    const sobre = res.productos.filter(enSobrecobertura).sort((a, b) => ventaTotalTodas(b) - ventaTotalTodas(a))
    const header: any[] = ['Código', 'Producto', 'Proveedor', 'Categoría 1', 'Categoría 2', 'Origen']
    for (const reg of COB_REGIONES) header.push(`${reg.label} - Stock + tránsito`, `${reg.label} - ${vLabel}`, `${reg.label} - Etiqueta`)
    header.push('N° regionales QUIEBRE', 'N° regionales RIESGO', 'N° regionales SOBRECOBERTURA')
    const aoa: any[][] = [
      ['Informe de sobrecoberturas por regional (con tránsito)'],
      ['Etiqueta = etiqueta con tránsito de cada regional (cobertura sobre stock + tránsito). Se listan productos que la cumplen en al menos una regional; las demás regionales muestran su etiqueta para ver dónde hay stock para traspasar. "-" = sin stock, venta ni tránsito en esa regional. Orden: venta total desc.'],
      [],
      header,
    ]
    for (const p of sobre) {
      const row: any[] = [p.codigo, p.producto, p.proveedor, p.cat1, p.cat2, p.origen]
      for (const reg of COB_REGIONES) {
        const r = p.regions[reg.key]
        if (!r) row.push('-', '-', '-')
        else row.push(r.stockTransito, r.ventaTotal, r.etqTransito)
      }
      row.push(countEtq(p, ETQ_QUIEBRE), countEtq(p, ETQ_RIESGO), countEtq(p, ETQ_SOBRE))
      aoa.push(row)
    }
    XLSX.utils.book_append_sheet(wb, sheetFromAoa(aoa, 3, { titleRows: [0], noteRows: [1] }), 'Informe Sobrecobertura')
  }

  // --- Resumen ---
  {
    const aoa: any[][] = [
      [`Resumen de etiquetas por regional y sala — ${origenLabel}`],
      [`Categorías analizadas: ${opts.categorias.length ? opts.categorias.join(', ') : 'todas'} · SKU en el archivo: ${res.productos.length}`],
      ['Regional', 'Nivel', 'SKU en pestaña', 'QUIEBRE', 'QUIEBRE en ABC A', 'RIESGO DE QUIEBRE', 'SOBRECOBERTURA', 'NO APLICA (etiqueta)', 'Stock total (u)', 'Tránsito total (u)'],
    ]
    for (const row of buildResumen(res)) {
      aoa.push([row.region, row.nivel, row.sku, row.quiebre, row.quiebreA ?? '', row.riesgo, row.sobre, row.noAplica, row.stock ?? '', row.transito ?? ''])
      if (row.ultimoDeRegion) aoa.push([])
    }
    aoa.push(['Criterios'])
    for (const c of criterios(opts.origen, opts.periodLabel, dias)) aoa.push([c])
    aoa.push([`Generado el ${fmtDdMmYyyy(new Date())} desde Stock Pro (cache de Odoo).`])
    XLSX.utils.book_append_sheet(wb, sheetFromAoa(aoa, 2, { titleRows: [0], noteRows: [1], widths: [16, 26, 14, 12, 16, 18, 16, 20, 15, 17] }), 'Resumen')
  }

  // --- OC consideradas ---
  {
    const regionByWh: Record<string, { code: string; region: string }> = {}
    for (const reg of COB_REGIONES) for (const w of [...reg.almacenes, ...reg.salas]) regionByWh[w.id] = { code: w.code, region: reg.label }
    const stateLabel: Record<string, string> = { draft: 'Solicitud de cotización', sent: 'Solicitud de cotización enviada', 'to approve': 'Validación' }
    const seen = new Map<string, any[]>()
    for (const p of res.productos) {
      for (const o of p.pendingOrders) {
        const wh = regionByWh[String(o.warehouse_id)]
        if (!wh || !o.order_name || seen.has(o.order_name)) continue
        const amount = opts.poAmountByRef?.get(o.order_name)
        seen.set(o.order_name, [o.order_name, o.supplier || '', stateLabel[o.state] || o.state || '', String(o.date_order || '').slice(0, 19), wh.code, wh.region, amount ?? ''])
      }
    }
    const rows = Array.from(seen.values()).sort((a, b) => String(a[3]).localeCompare(String(b[3])))
    const aoa = [['OC', 'Proveedor', 'Estado', 'Fecha pedido', 'Destino', 'Regional', 'Monto (Bs)'], ...rows]
    XLSX.utils.book_append_sheet(wb, sheetFromAoa(aoa, 0, { widths: [10, 40, 26, 20, 10, 14, 14] }), 'OC consideradas')
  }

  // --- Tránsitos ---
  {
    const cols: { label: string; get: (p: CobProduct) => number }[] = []
    for (const reg of COB_REGIONES) {
      for (const a of reg.almacenes) cols.push({ label: `${a.code} - OC (SC/Validación)`, get: p => p.regions[reg.key]?.almacenes[a.code].oc || 0 })
      for (const s of reg.salas) {
        cols.push({ label: `${s.code} - OC (SC/Validación)`, get: p => p.regions[reg.key]?.salas[s.code].oc || 0 })
        if (reg.reglasEnCamino) cols.push({ label: `${s.code} - Reglas en camino`, get: p => p.regions[reg.key]?.salas[s.code].reglas || 0 })
      }
    }
    const used = cols.filter(c => res.productos.some(p => c.get(p) > 0))
    const aoa: any[][] = [['Código', 'Producto', ...used.map(c => c.label)]]
    for (const p of res.productos) {
      const vals = used.map(c => c.get(p))
      if (vals.some(v => v > 0)) aoa.push([p.codigo, p.producto, ...vals])
    }
    XLSX.utils.book_append_sheet(wb, sheetFromAoa(aoa, 0), 'Tránsitos')
  }

  return wb
}

function criterios(origen: OrigenFiltro, periodLabel: string, dias: number): string[] {
  const reglasSalas = COB_REGIONES.filter(r => r.reglasEnCamino).flatMap(r => r.salas.map(s => s.code)).join(', ')
  return [
    `Origen: ${ORIGEN_LABEL[origen]}${origen === 'NACIONAL_NA' ? ' (todo lo que no es INTERNACIONAL, incluye origen vacío).' : '.'}`,
    `Venta = ventas de ${periodLabel} del cache de Stock Pro; cobertura calculada con ${dias} días.`,
    `Tránsito = OC en Solicitud de cotización o Validación de los últimos 30 días hacia almacenes y salas de la regional, más reglas (traspasos pendientes) que llegan a ${reglasSalas}.`,
    'Cobertura sala = stock × días ÷ venta. Regional actual = (stock salas + almacenes) × días ÷ venta regional. Con tránsito = (stock + tránsito) × días ÷ venta regional.',
    'ABC regional: % acumulado de unidades vendidas en la regional dentro de este archivo (A ≤70%, B ≤85%, C ≤95%, D ≤100%); stock>0 y venta 0 = D; stock 0 y venta 0 = "-"; etiqueta NUEVO = AX.',
    'Venta 0 → "SIN VENTAS". Productos ESTACIONAL / POR ARCHIVAR / DESCONTINUADO nunca son quiebre.',
  ]
}

interface ResumenRow {
  region: string; regionKey: string; nivel: string; sku: number
  quiebre: number; quiebreA?: number; riesgo: number; sobre: number; noAplica: number
  stock?: number; transito?: number; ultimoDeRegion?: boolean
}

function buildResumen(res: CobResult): ResumenRow[] {
  const out: ResumenRow[] = []
  for (const reg of COB_REGIONES) {
    const list = res.porRegion[reg.key] || []
    const regs = list.map(p => p.regions[reg.key]!)
    const cnt = (get: (r: RegionRow) => Etiqueta, e: Etiqueta) => regs.filter(r => get(r) === e).length
    const cntA = (get: (r: RegionRow) => Etiqueta) => regs.filter(r => get(r) === ETQ_QUIEBRE && abcLetter(r.abc) === 'A').length
    out.push({
      region: reg.label, regionKey: reg.key, nivel: 'Regional - actual', sku: list.length,
      quiebre: cnt(r => r.etqActual, ETQ_QUIEBRE), quiebreA: cntA(r => r.etqActual), riesgo: cnt(r => r.etqActual, ETQ_RIESGO),
      sobre: cnt(r => r.etqActual, ETQ_SOBRE), noAplica: cnt(r => r.etqActual, ETQ_NO_APLICA),
      stock: regs.reduce((s, r) => s + r.stockTotal, 0), transito: regs.reduce((s, r) => s + r.transito, 0),
    })
    out.push({
      region: reg.label, regionKey: reg.key, nivel: 'Regional - con tránsito', sku: list.length,
      quiebre: cnt(r => r.etqTransito, ETQ_QUIEBRE), quiebreA: cntA(r => r.etqTransito), riesgo: cnt(r => r.etqTransito, ETQ_RIESGO),
      sobre: cnt(r => r.etqTransito, ETQ_SOBRE), noAplica: cnt(r => r.etqTransito, ETQ_NO_APLICA),
    })
    reg.salas.forEach((s, i) => {
      out.push({
        region: reg.label, regionKey: reg.key, nivel: `Sala ${s.code}`, sku: list.length,
        quiebre: cnt(r => r.salas[s.code].etq, ETQ_QUIEBRE), riesgo: cnt(r => r.salas[s.code].etq, ETQ_RIESGO),
        sobre: cnt(r => r.salas[s.code].etq, ETQ_SOBRE), noAplica: cnt(r => r.salas[s.code].etq, ETQ_NO_APLICA),
        ultimoDeRegion: i === reg.salas.length - 1,
      })
    })
  }
  return out
}

// ---------------------------------------------------------------------------
// UI
// ---------------------------------------------------------------------------

const ETQ_BADGE: Record<string, string> = {
  [ETQ_QUIEBRE]: 'bg-rose-500/15 text-rose-300 border-rose-500/40',
  [ETQ_RIESGO]: 'bg-amber-500/15 text-amber-300 border-amber-500/40',
  [ETQ_SOBRE]: 'bg-violet-500/15 text-violet-300 border-violet-500/40',
  [ETQ_NO_APLICA]: 'bg-slate-700/40 text-slate-400 border-slate-600/40',
}
const ETQ_SHORT: Record<string, string> = {
  [ETQ_QUIEBRE]: 'QUIEBRE', [ETQ_RIESGO]: 'RIESGO', [ETQ_SOBRE]: 'SOBRECOB.', [ETQ_NO_APLICA]: 'NO APLICA',
}

const EtqBadge = ({ e }: { e: Etiqueta }) =>
  e ? <span className={`inline-block px-1.5 py-0.5 rounded border text-[9px] font-black tracking-wider whitespace-nowrap ${ETQ_BADGE[e]}`}>{ETQ_SHORT[e]}</span>
    : <span className="text-slate-600">—</span>

const CobVal = ({ c }: { c: number | null }) =>
  c === null ? <span className="text-[9px] font-bold text-slate-500">SIN VENTAS</span> : <span className="tabular-nums">{c}d</span>

type Tab = string // region key | 'QUIEBRE' | 'SOBRE' | 'RESUMEN'
type EtqFilter = 'QUIEBRE' | 'RIESGO DE QUIEBRE' | 'SOBRECOBERTURA' | 'NO APLICA (etiqueta)' | 'SIN'

const lsGet = (k: string, def: string) => { try { return localStorage.getItem(k) ?? def } catch { return def } }
const lsSet = (k: string, v: string) => { try { localStorage.setItem(k, v) } catch { /* noop */ } }

export interface CoberturaRegionalProps {
  products: any[]
  warehouses: any[]
  purchaseOrders: any[]
  purchasesLoaded: boolean
  purchasesLoading: boolean
  onLoadPurchases: () => void
  header: React.ReactNode
  // Botones extra (p. ej. subir Excel de seguimiento de traspasos), junto al Excel de cobertura.
  actions?: React.ReactNode
  // Salud de las reglas Mín/Máx (críticos/advertencias por caso) para el filtro desplegable.
  ruleHealth?: RuleHealth | null
  // Abre el detalle del modo Reglas Mín/Máx con ese filtro.
  onOpenRuleDetail?: (severity: 'CRITICO' | 'ADVERTENCIA', caseNumber?: number) => void
}

export interface RuleHealth {
  critical: number
  warning: number
  cases: [number, { name: string; severity: 'CRITICO' | 'ADVERTENCIA'; count: number }][]
  // productId -> salaId -> N° de caso(s) con falla
  index: Map<number, Record<string, number[]>>
}

export default function CoberturaRegional(props: CoberturaRegionalProps) {
  const { products, warehouses, purchaseOrders, purchasesLoaded, purchasesLoading, onLoadPurchases, header, actions, ruleHealth, onOpenRuleDetail } = props

  const [origen, setOrigen] = useState<OrigenFiltro>(() => (lsGet('cob_reg_origen', 'NACIONAL_NA') as OrigenFiltro))
  const [categorias, setCategorias] = useState<string[]>(() => {
    try { const v = JSON.parse(lsGet('cob_reg_categorias', 'null')); return Array.isArray(v) ? v : DEFAULT_CATEGORIAS } catch { return DEFAULT_CATEGORIAS }
  })
  const [tab, setTab] = useState<Tab>(() => lsGet('cob_reg_tab', 'QUIEBRE'))
  // Periodo propio (no el selector global de la app): por defecto 90 días, como la
  // planilla (venta de ~91 días).
  const [salesPeriodDays, setSalesPeriodDays] = useState<number>(() => {
    const v = Number(lsGet('cob_reg_period', '90'))
    return v === 30 || v === 180 ? v : 90
  })
  const periodLabel = `${salesPeriodDays}d`
  const [conTransito, setConTransito] = useState(true)
  const [etqFilter, setEtqFilter] = useState<EtqFilter[]>([])
  const [abcFilter, setAbcFilter] = useState<string[]>([])
  const [search, setSearch] = useState('')
  const [visible, setVisible] = useState(300)
  // Filtro de reglas (estilo Odoo): casos marcados + modo incluir/excluir.
  const [ruleCases, setRuleCases] = useState<number[]>([])
  const [ruleMode, setRuleMode] = useState<'incluir' | 'excluir'>('incluir')
  const [ruleOpen, setRuleOpen] = useState(false)
  const ruleBoxRef = useRef<HTMLDivElement | null>(null)
  useEffect(() => {
    if (!ruleOpen) return
    const h = (e: MouseEvent) => { if (ruleBoxRef.current && !ruleBoxRef.current.contains(e.target as Node)) setRuleOpen(false) }
    document.addEventListener('mousedown', h)
    return () => document.removeEventListener('mousedown', h)
  }, [ruleOpen])
  const [exporting, setExporting] = useState(false)
  const [pendingExport, setPendingExport] = useState(false)

  useEffect(() => { lsSet('cob_reg_origen', origen) }, [origen])
  useEffect(() => { lsSet('cob_reg_categorias', JSON.stringify(categorias)) }, [categorias])
  useEffect(() => { lsSet('cob_reg_tab', tab) }, [tab])
  useEffect(() => { lsSet('cob_reg_period', String(salesPeriodDays)) }, [salesPeriodDays])
  useEffect(() => { setVisible(300) }, [tab, etqFilter, abcFilter, search, origen, categorias, conTransito, ruleCases, ruleMode])

  const allCategorias = useMemo(() => {
    const s = new Set<string>()
    for (const p of products) { const c = categorySegments(p)[0]; if (c) s.add(c) }
    return Array.from(s).sort()
  }, [products])

  const res = useMemo(
    () => computeCoberturaRegional(products, { origen, categorias, period: salesPeriodDays, dias: salesPeriodDays }),
    [products, origen, categorias, salesPeriodDays],
  )

  const whNameById = useMemo(() => {
    const m: Record<string, string> = {}
    for (const w of warehouses) if (w?.id != null) m[String(w.id)] = String(w.name || '')
    return m
  }, [warehouses])

  // Fill rate: sólo para productos del informe de quiebre (lo único que lo muestra).
  const poIndex = useMemo(() => (purchasesLoaded ? buildPoIndex(purchaseOrders) : null), [purchasesLoaded, purchaseOrders])
  const fillRates = useMemo(() => {
    if (!poIndex) return null
    const now = new Date()
    const windowStart = isoDay(new Date(now.getTime() - FILL_RATE_DIAS * 86400000))
    const namesByRegion: Record<string, Set<string>> = {}
    for (const reg of COB_REGIONES) {
      namesByRegion[reg.key] = new Set([...reg.almacenes, ...reg.salas].map(w => (whNameById[w.id] || '').toUpperCase()).filter(Boolean))
    }
    const out = new Map<string, FillRate>()
    for (const p of res.productos) {
      if (!enQuiebreNacional(p)) continue
      const lines = poIndex.get(p.codigo)
      for (const reg of COB_REGIONES) {
        const r = p.regions[reg.key]
        if (!r) continue
        out.set(`${p.id}|${reg.key}`, fillRateFor(lines, namesByRegion[reg.key], windowStart, r.etqTransito))
      }
    }
    return out
  }, [poIndex, res, whNameById])

  const poAmountByRef = useMemo(() => {
    if (!purchasesLoaded) return null
    const m = new Map<string, number>()
    for (const l of purchaseOrders) if (l.order_ref && !m.has(l.order_ref)) m.set(l.order_ref, num(l.amount_total))
    return m
  }, [purchasesLoaded, purchaseOrders])

  const doExport = () => {
    setExporting(true)
    setTimeout(() => {
      try {
        const wb = buildCoberturaWorkbook(res, { origen, categorias, periodLabel, fillRates, poAmountByRef, whNameById })
        const date = isoDay(new Date())
        XLSX.writeFile(wb, `Cobertura_Regional_NUBA_${date}_${ORIGEN_FILE[origen]}.xlsx`)
      } finally {
        setExporting(false)
      }
    }, 30)
  }
  // El Excel necesita las OC confirmadas para el fill rate: si todavía no están, se
  // piden y el export sale apenas lleguen.
  const requestExport = () => {
    if (purchasesLoaded) { doExport(); return }
    setPendingExport(true)
    if (!purchasesLoading) onLoadPurchases()
  }
  useEffect(() => {
    if (pendingExport && purchasesLoaded) { setPendingExport(false); doExport() }
    if (pendingExport && !purchasesLoaded && !purchasesLoading) {
      // Falló la carga de compras: exportar igual, sin fill rate.
      setPendingExport(false); doExport()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pendingExport, purchasesLoaded, purchasesLoading])

  useEffect(() => {
    if (tab === 'QUIEBRE' && !purchasesLoaded && !purchasesLoading) onLoadPurchases()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tab])

  const searchLower = search.trim().toLowerCase()
  const matchText = (p: CobProduct) => !searchLower ||
    p.codigo.toLowerCase().includes(searchLower) || p.producto.toLowerCase().includes(searchLower) || p.proveedor.toLowerCase().includes(searchLower)
  // Filtro de reglas: en una regional solo cuentan las salas de esa regional; en el resto, todas.
  const ruleScopeSalas = new Set((COB_REGIONES.find(r => r.key === tab)?.salas ?? COB_REGIONES.flatMap(r => r.salas)).map(x => x.id))
  const ruleCaseSet = new Set(ruleCases)
  const matchRules = (p: CobProduct) => {
    if (!ruleHealth || ruleCaseSet.size === 0) return true
    const bySala = ruleHealth.index.get(p.id)
    let hit = false
    if (bySala) for (const sid of Object.keys(bySala)) {
      if (ruleScopeSalas.has(sid) && bySala[sid].some(c => ruleCaseSet.has(c))) { hit = true; break }
    }
    return ruleMode === 'incluir' ? hit : !hit
  }
  const matchSearch = (p: CobProduct) => matchText(p) && matchRules(p)

  const quiebreList = useMemo(() => res.productos.filter(enQuiebreNacional), [res])
  const sobreList = useMemo(() => res.productos.filter(enSobrecobertura).sort((a, b) => ventaTotalTodas(b) - ventaTotalTodas(a)), [res])
  const resumen = useMemo(() => buildResumen(res), [res])

  const totalQuiebreRegional = COB_REGIONES.reduce((n, reg) => n + (res.porRegion[reg.key] || []).filter(p => p.regions[reg.key]!.etqTransito === ETQ_QUIEBRE).length, 0)

  const toggle = <T,>(arr: T[], v: T) => (arr.includes(v) ? arr.filter(x => x !== v) : [...arr, v])

  // ---------------- Region tab ----------------
  const region = COB_REGIONES.find(r => r.key === tab)
  const regionList = region ? (res.porRegion[region.key] || []) : []
  const etqOf = (r: RegionRow) => (conTransito ? r.etqTransito : r.etqActual)
  const regionFiltered = region ? regionList.filter(p => {
    const r = p.regions[region.key]!
    if (etqFilter.length) {
      const e = etqOf(r)
      if (!etqFilter.includes((e || 'SIN') as EtqFilter)) return false
    }
    if (abcFilter.length && !abcFilter.includes(abcLetter(r.abc))) return false
    return matchSearch(p)
  }) : []
  const regionStats = region ? (() => {
    const regs = regionList.map(p => p.regions[region.key]!)
    const c = (e: Etiqueta) => regs.filter(r => etqOf(r) === e).length
    return {
      sku: regs.length,
      quiebre: c(ETQ_QUIEBRE),
      quiebreA: regs.filter(r => etqOf(r) === ETQ_QUIEBRE && abcLetter(r.abc) === 'A').length,
      riesgo: c(ETQ_RIESGO), sobre: c(ETQ_SOBRE), noAplica: c(ETQ_NO_APLICA),
      stock: regs.reduce((s, r) => s + r.stockTotal, 0), transito: regs.reduce((s, r) => s + r.transito, 0),
    }
  })() : null

  const quiebreFiltered = quiebreList.filter(matchSearch)
  const sobreFiltered = sobreList.filter(matchSearch)

  const shownCount = region ? regionFiltered.length : tab === 'QUIEBRE' ? quiebreFiltered.length : tab === 'SOBRE' ? sobreFiltered.length : resumen.length
  const totalCount = region ? regionList.length : tab === 'QUIEBRE' ? quiebreList.length : tab === 'SOBRE' ? sobreList.length : resumen.length

  const tabs: { key: Tab; label: string; count: number; tone: string }[] = [
    { key: 'QUIEBRE', label: 'Quiebre Nacional', count: quiebreList.length, tone: 'rose' },
    { key: 'SOBRE', label: 'Sobrecobertura', count: sobreList.length, tone: 'violet' },
    ...COB_REGIONES.map(r => ({ key: r.key, label: r.label, count: (res.porRegion[r.key] || []).length, tone: 'emerald' })),
    { key: 'RESUMEN', label: 'Resumen', count: resumen.filter(r => r.nivel.startsWith('Regional - con')).reduce((s, r) => s + r.quiebre, 0), tone: 'slate' },
  ]
  const tabTone: Record<string, string> = {
    rose: 'bg-rose-500/20 border-rose-500 text-rose-200',
    violet: 'bg-violet-500/20 border-violet-500 text-violet-200',
    emerald: 'bg-emerald-500/20 border-emerald-500 text-emerald-200',
    slate: 'bg-slate-700/60 border-slate-400 text-slate-100',
  }

  const thCls = 'px-3 py-3 text-[10px] font-black text-slate-400 uppercase tracking-widest whitespace-nowrap text-left bg-slate-900 sticky top-0 z-10'
  const tdCls = 'px-3 py-2 text-xs text-slate-300 align-middle'

  const statCard = (label: string, value: number | string, tone: string, active?: boolean, onClick?: () => void, sub?: string) => (
    <button
      type="button"
      onClick={onClick}
      disabled={!onClick}
      className={`border rounded-2xl p-3 md:p-4 text-center transition-all ${active ? `ring-2 ${tone.replace('text-', 'ring-')}/40 bg-slate-800/80 border-slate-500` : 'bg-slate-900/50 border-slate-800 hover:bg-slate-800/50'} ${onClick ? 'cursor-pointer' : 'cursor-default'}`}
    >
      <div className={`text-2xl md:text-3xl font-black tabular-nums ${tone}`}>{typeof value === 'number' ? value.toLocaleString('es-BO') : value}</div>
      <div className={`text-[10px] font-bold uppercase tracking-widest mt-1 ${tone} opacity-70`}>{label}{active ? ' ✓' : ''}</div>
      {sub && <div className="text-[9px] text-slate-500 mt-0.5">{sub}</div>}
    </button>
  )

  return (
    <main className="w-full mx-auto px-2 md:px-6 py-4 md:py-8 flex flex-col gap-4 flex-1 min-h-0">
      <section className="bg-slate-900/40 border border-slate-800 p-3 md:p-6 rounded-3xl flex-none">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-3 md:gap-4">
            {header}
            <div className="flex items-center rounded-lg p-0.5 bg-cyan-950/40 border border-cyan-500/30">
              <span className="px-3 py-1.5 text-[9px] font-black uppercase tracking-wider text-cyan-400">Ventas</span>
              <div className="h-3.5 w-px mx-0.5 bg-cyan-500/30"></div>
              <div className="flex gap-0.5 pl-0.5">
                {[30, 90, 180].map(d => (
                  <button key={d} onClick={() => setSalesPeriodDays(d)} title={`Cobertura con ventas de ${d} días`}
                    className={`px-2 py-1 rounded-md text-[8px] font-black transition-all ${salesPeriodDays === d ? 'bg-cyan-500 text-white shadow-md shadow-cyan-500/20' : 'text-cyan-700 hover:text-cyan-400 hover:bg-cyan-900/50'}`}>
                    {d}d
                  </button>
                ))}
              </div>
            </div>
          </div>
          <div className="flex items-center gap-4">
            {actions}
            <button
              onClick={requestExport}
              disabled={exporting || pendingExport}
              className="px-4 py-2.5 bg-emerald-500/15 border border-emerald-500/40 hover:bg-emerald-500/25 text-emerald-300 rounded-xl transition-all flex items-center gap-2 disabled:opacity-60 disabled:cursor-wait"
              title="Descargar la planilla de cobertura regional (pestañas por regional, Quiebre Nacional, Sobrecobertura, Resumen, OC y Tránsitos)"
            >
              {(exporting || pendingExport) ? <RefreshCw size={15} className="animate-spin" /> : <FileSpreadsheet size={15} />}
              <span className="text-[10px] font-black uppercase tracking-wider">{pendingExport ? 'Cargando compras...' : exporting ? 'Generando...' : 'Excel cobertura regional'}</span>
            </button>
            <div className="text-right">
              <div className="text-3xl font-black text-rose-400 tabular-nums">{quiebreList.length.toLocaleString('es-BO')}</div>
              <div className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">Productos en quiebre / riesgo</div>
            </div>
          </div>
        </div>
      </section>

      {/* Universo analizado */}
      <section className="bg-slate-900/40 border border-slate-800 p-3 md:p-4 rounded-3xl flex-none flex flex-col gap-3">
        <div className="flex flex-wrap items-center gap-3">
          <span className="text-[10px] font-black text-slate-500 uppercase tracking-widest">Origen</span>
          <div className="flex rounded-lg p-0.5 bg-slate-950/60 border border-slate-700">
            {(Object.keys(ORIGEN_LABEL) as OrigenFiltro[]).map(o => (
              <button key={o} onClick={() => setOrigen(o)}
                className={`px-3 py-1.5 rounded-md text-[10px] font-black uppercase tracking-wider transition-all ${origen === o ? 'bg-emerald-500 text-white' : 'text-slate-400 hover:text-white'}`}>
                {ORIGEN_LABEL[o]}
              </button>
            ))}
          </div>
          <span className="text-[10px] font-black text-slate-500 uppercase tracking-widest ml-2">Categoría</span>
          <div className="flex flex-wrap gap-1.5">
            {allCategorias.map(c => (
              <button key={c} onClick={() => setCategorias(prev => toggle(prev, c))}
                className={`px-2.5 py-1 rounded-full border text-[10px] font-bold uppercase tracking-wide transition-all ${categorias.includes(c) ? 'bg-cyan-500/20 border-cyan-500 text-cyan-200' : 'bg-slate-900 border-slate-700 text-slate-500 hover:text-slate-300'}`}>
                {c}
              </button>
            ))}
            {categorias.length > 0 && (
              <button onClick={() => setCategorias([])} className="px-2.5 py-1 rounded-full text-[10px] font-bold text-slate-500 hover:text-white underline">todas</button>
            )}
          </div>
        </div>
        <div className="flex items-start gap-2 text-[10px] text-slate-500">
          <Info size={12} className="mt-0.5 flex-none" />
          <span>
            {res.productos.length.toLocaleString('es-BO')} SKU · cobertura = stock × {res.dias} días ÷ venta ({periodLabel}) ·
            QUIEBRE ≤{COB_UMBRAL_QUIEBRE}d · RIESGO ≤{COB_UMBRAL_RIESGO}d · SOBRECOBERTURA &gt;{COB_UMBRAL_SOBRECOBERTURA}d ·
            ESTACIONAL / POR ARCHIVAR / DESCONTINUADO = NO APLICA · tránsito = OC en Solicitud/Validación (30d) + traspasos en camino a CBA y SUC ·
            {' '}{totalQuiebreRegional.toLocaleString('es-BO')} quiebres regionales con tránsito
          </span>
        </div>
        {products.length === 0 && (
          <div className="flex items-center gap-2 text-xs font-bold text-amber-300">
            <RefreshCw size={14} className="animate-spin" /> Cargando productos de la sincronización...
          </div>
        )}
      </section>

      {/* Pestañas */}
      <section className="flex flex-wrap gap-2 flex-none">
        {tabs.map(t => (
          <button key={t.key} onClick={() => setTab(t.key)}
            className={`px-3 md:px-4 py-2 rounded-xl border text-[11px] font-black uppercase tracking-wider transition-all flex items-center gap-2 ${tab === t.key ? tabTone[t.tone] : 'bg-slate-900/60 border-slate-800 text-slate-400 hover:text-white hover:border-slate-600'}`}>
            {t.label}
            <span className="px-1.5 py-0.5 rounded-md bg-black/30 text-[10px] tabular-nums">{t.count.toLocaleString('es-BO')}</span>
          </button>
        ))}
      </section>

      {/* Tarjetas de la regional */}
      {region && regionStats && (
        <section className="grid grid-cols-2 md:grid-cols-4 xl:grid-cols-8 gap-3 flex-none">
          {statCard('SKU en regional', regionStats.sku, 'text-slate-200', abcFilter.length === 0 && etqFilter.length === 0, () => { setEtqFilter([]); setAbcFilter([]) })}
          {statCard('Quiebre', regionStats.quiebre, 'text-rose-400', etqFilter.includes('QUIEBRE'), () => setEtqFilter(f => toggle(f, 'QUIEBRE' as EtqFilter)))}
          {statCard('Quiebre ABC A', regionStats.quiebreA, 'text-rose-300', etqFilter.includes('QUIEBRE') && abcFilter.length === 1 && abcFilter[0] === 'A', () => { setEtqFilter(['QUIEBRE']); setAbcFilter(['A']) })}
          {statCard('Riesgo de quiebre', regionStats.riesgo, 'text-amber-400', etqFilter.includes('RIESGO DE QUIEBRE'), () => setEtqFilter(f => toggle(f, 'RIESGO DE QUIEBRE' as EtqFilter)))}
          {statCard('Sobrecobertura', regionStats.sobre, 'text-violet-400', etqFilter.includes('SOBRECOBERTURA'), () => setEtqFilter(f => toggle(f, 'SOBRECOBERTURA' as EtqFilter)))}
          {statCard('No aplica', regionStats.noAplica, 'text-slate-400', etqFilter.includes('NO APLICA (etiqueta)'), () => setEtqFilter(f => toggle(f, 'NO APLICA (etiqueta)' as EtqFilter)))}
          {statCard('Stock total (u)', regionStats.stock, 'text-cyan-400')}
          {statCard('Tránsito (u)', regionStats.transito, 'text-sky-400')}
        </section>
      )}

      {/* Barra de filtros */}
      <section className="flex flex-wrap items-center gap-3 flex-none">
        <div className="relative flex-1 min-w-[240px]">
          <Search size={16} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-500" />
          <input
            value={search}
            onChange={e => setSearch(e.target.value)}
            placeholder="Buscar producto, código de barras o proveedor..."
            className="w-full pl-11 pr-4 py-3 bg-slate-900/60 border border-slate-700 rounded-2xl text-sm text-white placeholder:text-slate-500 focus:outline-none focus:border-emerald-500/60"
          />
        </div>
        {ruleHealth && (ruleHealth.critical + ruleHealth.warning > 0) && (() => {
          const allNums = ruleHealth.cases.map(([n]) => n)
          const allSel = allNums.length > 0 && allNums.every(n => ruleCases.includes(n))
          const groups: { sev: 'CRITICO' | 'ADVERTENCIA'; label: string; tone: string; total: number }[] = [
            { sev: 'CRITICO', label: 'Críticos', tone: 'text-red-300', total: ruleHealth.critical },
            { sev: 'ADVERTENCIA', label: 'Advertencias', tone: 'text-amber-300', total: ruleHealth.warning },
          ]
          const active = ruleCases.length > 0
          return (
            <div className="relative" ref={ruleBoxRef}>
              <button
                onClick={() => setRuleOpen(o => !o)}
                className={`px-3 py-2.5 rounded-2xl border text-[11px] font-black uppercase tracking-wider flex items-center gap-2 transition-all ${active ? 'bg-amber-500/20 border-amber-500 text-amber-200' : 'bg-slate-900/60 border-slate-700 text-slate-300 hover:text-white'}`}
                title="Filtrar la tabla por fallas de reglas Mín/Máx"
              >
                Reglas Mín/Máx
                <span className="px-1.5 py-0.5 rounded-md bg-red-500/25 text-red-300 text-[10px] tabular-nums">{ruleHealth.critical.toLocaleString('es-BO')}</span>
                <span className="px-1.5 py-0.5 rounded-md bg-amber-500/25 text-amber-300 text-[10px] tabular-nums">{ruleHealth.warning.toLocaleString('es-BO')}</span>
                {active && <span className="text-[10px] normal-case">{ruleMode === 'excluir' ? 'excluye' : 'incluye'} {ruleCases.length}</span>}
                <ChevronDown size={14} className={ruleOpen ? 'rotate-180 transition-transform' : 'transition-transform'} />
              </button>
              {ruleOpen && (
                <div className="absolute right-0 z-30 mt-2 w-[380px] max-h-[70vh] overflow-auto bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl p-3 flex flex-col gap-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex rounded-lg p-0.5 bg-slate-950/60 border border-slate-700">
                      {(['incluir', 'excluir'] as const).map(m => (
                        <button key={m} onClick={() => setRuleMode(m)}
                          className={`px-3 py-1 rounded-md text-[10px] font-black uppercase tracking-wider ${ruleMode === m ? (m === 'excluir' ? 'bg-rose-500 text-white' : 'bg-emerald-500 text-white') : 'text-slate-400 hover:text-white'}`}>
                          {m}
                        </button>
                      ))}
                    </div>
                    <div className="flex items-center gap-3 text-[10px] font-bold">
                      <button onClick={() => setRuleCases(allSel ? [] : allNums)} className="text-cyan-300 hover:text-white underline">{allSel ? 'Quitar todo' : 'Seleccionar todo'}</button>
                      {active && <button onClick={() => setRuleCases([])} className="text-slate-400 hover:text-white underline">Limpiar</button>}
                    </div>
                  </div>
                  <p className="text-[10px] text-slate-500">
                    {ruleMode === 'incluir' ? 'Muestra solo los productos con alguna falla marcada' : 'Oculta los productos con alguna falla marcada'}
                    {region ? ` en las salas de ${region.label}.` : ' en cualquier sala.'}
                  </p>
                  {groups.map(g => {
                    const gCases = ruleHealth.cases.filter(([, c]) => c.severity === g.sev)
                    if (!gCases.length) return null
                    const gNums = gCases.map(([n]) => n)
                    const gAll = gNums.every(n => ruleCases.includes(n))
                    return (
                      <div key={g.sev} className="border-t border-slate-800 pt-2">
                        <div className="flex items-center justify-between">
                          <label className={`flex items-center gap-2 text-[11px] font-black uppercase tracking-wider cursor-pointer ${g.tone}`}>
                            <input type="checkbox" checked={gAll} onChange={() => setRuleCases(prev => gAll ? prev.filter(n => !gNums.includes(n)) : Array.from(new Set([...prev, ...gNums])))} />
                            {g.label}
                          </label>
                          <button onClick={() => { setRuleOpen(false); onOpenRuleDetail?.(g.sev) }} className="text-[10px] text-slate-400 hover:text-white underline">ver detalle</button>
                        </div>
                        <div className="mt-1 flex flex-col gap-0.5">
                          {gCases.map(([num, c]) => (
                            <label key={num} className="flex items-center gap-2 px-1 py-1 rounded-md hover:bg-slate-800/60 cursor-pointer text-[11px] text-slate-300">
                              <input type="checkbox" checked={ruleCases.includes(num)} onChange={() => setRuleCases(prev => toggle(prev, num))} />
                              <span className="flex-1">Caso {num}: {c.name}</span>
                              <span className="tabular-nums text-slate-500">{c.count.toLocaleString('es-BO')}</span>
                            </label>
                          ))}
                        </div>
                      </div>
                    )
                  })}
                </div>
              )}
            </div>
          )
        })()}
        {region && (
          <>
            <div className="flex rounded-lg p-0.5 bg-slate-950/60 border border-slate-700">
              {[true, false].map(v => (
                <button key={String(v)} onClick={() => setConTransito(v)}
                  className={`px-3 py-1.5 rounded-md text-[10px] font-black uppercase tracking-wider ${conTransito === v ? 'bg-sky-500 text-white' : 'text-slate-400 hover:text-white'}`}>
                  {v ? 'Con tránsito' : 'Actual'}
                </button>
              ))}
            </div>
            <div className="flex gap-1">
              {['A', 'B', 'C', 'D', '-'].map(a => (
                <button key={a} onClick={() => setAbcFilter(f => toggle(f, a))}
                  className={`w-8 py-1.5 rounded-md border text-[10px] font-black ${abcFilter.includes(a) ? 'bg-emerald-500/20 border-emerald-500 text-emerald-200' : 'bg-slate-900 border-slate-700 text-slate-500 hover:text-white'}`}>
                  {a}
                </button>
              ))}
            </div>
            <button onClick={() => setEtqFilter(f => toggle(f, 'SIN' as EtqFilter))}
              className={`px-3 py-1.5 rounded-md border text-[10px] font-black uppercase ${etqFilter.includes('SIN') ? 'bg-emerald-500/20 border-emerald-500 text-emerald-200' : 'bg-slate-900 border-slate-700 text-slate-500 hover:text-white'}`}>
              Sin etiqueta
            </button>
          </>
        )}
        {tab === 'QUIEBRE' && !purchasesLoaded && (
          <span className="text-[10px] text-slate-500 flex items-center gap-1.5">
            {purchasesLoading ? <><RefreshCw size={12} className="animate-spin" /> Cargando compras para fill rate...</> : <button onClick={onLoadPurchases} className="underline hover:text-white">Cargar fill rate</button>}
          </span>
        )}
      </section>

      {/* Tabla */}
      <section className="bg-slate-900/40 border border-slate-800 rounded-3xl flex-1 min-h-0 flex flex-col overflow-hidden">
        <div className="flex-1 min-h-0 overflow-auto">
          {region && (
            <table className="w-full border-collapse">
              <thead>
                <tr>
                  <th className={thCls}>Código</th>
                  <th className={`${thCls} min-w-[220px]`}>Producto</th>
                  <th className={thCls}>ABC reg.</th>
                  {region.almacenes.map(a => <th key={a.code} className={`${thCls} text-right`}>{a.code}<div className="text-[8px] text-slate-600">stock · OC</div></th>)}
                  {region.salas.map(s => <th key={s.code} className={`${thCls} text-center`}>{s.code}<div className="text-[8px] text-slate-600">stock / venta · cob</div></th>)}
                  <th className={`${thCls} text-right`}>Stock total</th>
                  <th className={`${thCls} text-right`}>Venta {periodLabel}</th>
                  <th className={`${thCls} text-center`}>Cob. actual</th>
                  <th className={`${thCls} text-right`}>Tránsito</th>
                  <th className={`${thCls} text-center`}>Cob. c/tránsito</th>
                </tr>
              </thead>
              <tbody>
                {regionFiltered.slice(0, visible).map((p, i) => {
                  const r = p.regions[region.key]!
                  return (
                    <tr key={p.id} className={`border-t border-slate-800/60 ${i % 2 ? 'bg-slate-900/20' : ''} hover:bg-slate-800/40`}>
                      <td className={`${tdCls} font-mono text-slate-400`}>{p.codigo}</td>
                      <td className={tdCls}>
                        <div className="text-slate-100 font-semibold leading-tight">{p.producto}</div>
                        <div className="text-[10px] text-slate-500">{p.proveedor} · {p.origen}{p.etiquetas && p.etiquetas !== 'Ninguno' ? ` · ${p.etiquetas}` : ''}</div>
                      </td>
                      <td className={`${tdCls} font-black text-center`}>{r.abc}</td>
                      {region.almacenes.map(a => (
                        <td key={a.code} className={`${tdCls} text-right tabular-nums`}>
                          <div className="font-bold text-slate-200">{r.almacenes[a.code].stock}</div>
                          {r.almacenes[a.code].oc > 0 && <div className="text-[10px] text-sky-400">+{r.almacenes[a.code].oc} OC</div>}
                        </td>
                      ))}
                      {region.salas.map(s => {
                        const c = r.salas[s.code]
                        return (
                          <td key={s.code} className={`${tdCls} text-center`}>
                            <div className="tabular-nums text-slate-200"><span className="font-bold">{c.stock}</span><span className="text-slate-500"> / {c.venta}</span></div>
                            <div className="text-[10px] text-slate-400 flex items-center justify-center gap-1"><CobVal c={c.cob} />{c.etq && <EtqBadge e={c.etq} />}</div>
                            {(c.oc > 0 || c.reglas > 0) && <div className="text-[10px] text-sky-400">+{c.oc + c.reglas} tránsito</div>}
                          </td>
                        )
                      })}
                      <td className={`${tdCls} text-right font-bold tabular-nums text-slate-100`}>{r.stockTotal}</td>
                      <td className={`${tdCls} text-right tabular-nums`}>{r.ventaTotal}</td>
                      <td className={`${tdCls} text-center`}><div><CobVal c={r.cobActual} /></div><EtqBadge e={r.etqActual} /></td>
                      <td className={`${tdCls} text-right tabular-nums text-sky-300`}>{r.transito || ''}</td>
                      <td className={`${tdCls} text-center`}><div><CobVal c={r.cobTransito} /></div><EtqBadge e={r.etqTransito} /></td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          )}

          {tab === 'QUIEBRE' && (
            <table className="w-full border-collapse">
              <thead>
                <tr>
                  <th className={thCls}>Código</th>
                  <th className={`${thCls} min-w-[220px]`}>Producto</th>
                  <th className={thCls}>ABC</th>
                  {COB_REGIONES.map(r => <th key={r.key} className={`${thCls} text-center`}>{r.label}<div className="text-[8px] text-slate-600">stock+tráns / venta · ABC · fill rate</div></th>)}
                  <th className={`${thCls} text-center`}># Quiebre</th>
                  <th className={`${thCls} text-center`}># Riesgo</th>
                  <th className={thCls}>Traspasar desde</th>
                </tr>
              </thead>
              <tbody>
                {quiebreFiltered.slice(0, visible).map((p, i) => {
                  const donantes = COB_REGIONES.filter(r => p.regions[r.key]?.etqTransito === ETQ_SOBRE).map(r => r.label)
                  return (
                    <tr key={p.id} className={`border-t border-slate-800/60 ${i % 2 ? 'bg-slate-900/20' : ''} hover:bg-slate-800/40`}>
                      <td className={`${tdCls} font-mono text-slate-400`}>{p.codigo}</td>
                      <td className={tdCls}>
                        <div className="text-slate-100 font-semibold leading-tight">{p.producto}</div>
                        <div className="text-[10px] text-slate-500">{p.proveedor} · {p.cat1}{p.cat2 ? ` / ${p.cat2}` : ''}</div>
                      </td>
                      <td className={`${tdCls} font-black text-center`}>{p.abcGlobal}</td>
                      {COB_REGIONES.map(reg => {
                        const r = p.regions[reg.key]
                        if (!r) return <td key={reg.key} className={`${tdCls} text-center text-slate-600`}>—</td>
                        const fr = fillRates?.get(`${p.id}|${reg.key}`)
                        return (
                          <td key={reg.key} className={`${tdCls} text-center`}>
                            <div className="tabular-nums"><span className="font-bold text-slate-100">{r.stockTransito}</span><span className="text-slate-500"> / {r.ventaTotal}</span> <span className="text-[10px] font-black text-slate-400">{r.abc}</span></div>
                            <EtqBadge e={r.etqTransito} />
                            {fr && fr.detail && (
                              <div className={`text-[9px] mt-0.5 ${fr.rate !== null && fr.rate < 0.5 ? 'text-rose-400' : 'text-slate-500'}`} title={fr.detail}>
                                {fr.rate !== null ? `FR ${Math.round(fr.rate * 100)}% · ` : ''}{fr.detail}
                              </div>
                            )}
                          </td>
                        )
                      })}
                      <td className={`${tdCls} text-center font-black text-rose-400`}>{countEtq(p, ETQ_QUIEBRE) || ''}</td>
                      <td className={`${tdCls} text-center font-black text-amber-400`}>{countEtq(p, ETQ_RIESGO) || ''}</td>
                      <td className={`${tdCls} text-[10px] text-violet-300`}>{donantes.join(', ')}</td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          )}

          {tab === 'SOBRE' && (
            <table className="w-full border-collapse">
              <thead>
                <tr>
                  <th className={thCls}>Código</th>
                  <th className={`${thCls} min-w-[220px]`}>Producto</th>
                  {COB_REGIONES.map(r => <th key={r.key} className={`${thCls} text-center`}>{r.label}<div className="text-[8px] text-slate-600">stock+tráns / venta</div></th>)}
                  <th className={`${thCls} text-center`}># Quiebre</th>
                  <th className={`${thCls} text-center`}># Riesgo</th>
                  <th className={`${thCls} text-center`}># Sobrecob.</th>
                </tr>
              </thead>
              <tbody>
                {sobreFiltered.slice(0, visible).map((p, i) => (
                  <tr key={p.id} className={`border-t border-slate-800/60 ${i % 2 ? 'bg-slate-900/20' : ''} hover:bg-slate-800/40`}>
                    <td className={`${tdCls} font-mono text-slate-400`}>{p.codigo}</td>
                    <td className={tdCls}>
                      <div className="text-slate-100 font-semibold leading-tight">{p.producto}</div>
                      <div className="text-[10px] text-slate-500">{p.proveedor} · {p.cat1}{p.cat2 ? ` / ${p.cat2}` : ''}</div>
                    </td>
                    {COB_REGIONES.map(reg => {
                      const r = p.regions[reg.key]
                      if (!r) return <td key={reg.key} className={`${tdCls} text-center text-slate-600`}>—</td>
                      return (
                        <td key={reg.key} className={`${tdCls} text-center`}>
                          <div className="tabular-nums"><span className="font-bold text-slate-100">{r.stockTransito}</span><span className="text-slate-500"> / {r.ventaTotal}</span></div>
                          <EtqBadge e={r.etqTransito} />
                        </td>
                      )
                    })}
                    <td className={`${tdCls} text-center font-black text-rose-400`}>{countEtq(p, ETQ_QUIEBRE) || ''}</td>
                    <td className={`${tdCls} text-center font-black text-amber-400`}>{countEtq(p, ETQ_RIESGO) || ''}</td>
                    <td className={`${tdCls} text-center font-black text-violet-400`}>{countEtq(p, ETQ_SOBRE)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}

          {tab === 'RESUMEN' && (
            <div className="p-4 flex flex-col gap-4">
              <table className="w-full border-collapse">
                <thead>
                  <tr>
                    {['Regional', 'Nivel', 'SKU', 'Quiebre', 'Quiebre ABC A', 'Riesgo', 'Sobrecobertura', 'No aplica', 'Stock (u)', 'Tránsito (u)'].map(h => <th key={h} className={thCls}>{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {resumen.map((r, i) => (
                    <tr key={i} className={`border-t border-slate-800/60 ${r.nivel.startsWith('Regional') ? 'bg-slate-800/30' : ''} ${r.ultimoDeRegion ? 'border-b-2 border-b-slate-700' : ''}`}>
                      <td className={`${tdCls} font-bold text-slate-100`}>
                        <button onClick={() => setTab(r.regionKey)} className="hover:text-emerald-300">{r.region}</button>
                      </td>
                      <td className={tdCls}>{r.nivel}</td>
                      <td className={`${tdCls} tabular-nums`}>{r.sku}</td>
                      <td className={`${tdCls} tabular-nums font-bold text-rose-400`}>{r.quiebre}</td>
                      <td className={`${tdCls} tabular-nums text-rose-300`}>{r.quiebreA ?? ''}</td>
                      <td className={`${tdCls} tabular-nums text-amber-400`}>{r.riesgo}</td>
                      <td className={`${tdCls} tabular-nums text-violet-400`}>{r.sobre}</td>
                      <td className={`${tdCls} tabular-nums text-slate-400`}>{r.noAplica}</td>
                      <td className={`${tdCls} tabular-nums`}>{r.stock?.toLocaleString('es-BO') ?? ''}</td>
                      <td className={`${tdCls} tabular-nums text-sky-300`}>{r.transito?.toLocaleString('es-BO') ?? ''}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <ul className="text-[11px] text-slate-500 list-disc pl-5 space-y-1">
                {criterios(origen, periodLabel, res.dias).map(c => <li key={c}>{c}</li>)}
              </ul>
            </div>
          )}
        </div>
        <div className="flex-none flex flex-wrap items-center justify-between gap-3 px-4 md:px-6 py-3 border-t border-slate-800">
          <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">
            Mostrando {Math.min(visible, shownCount).toLocaleString('es-BO')} de {shownCount.toLocaleString('es-BO')}{shownCount !== totalCount ? ` (de ${totalCount.toLocaleString('es-BO')})` : ''}
          </span>
          {tab !== 'RESUMEN' && shownCount > visible && (
            <button onClick={() => setVisible(v => v + 500)} className="px-4 py-2 bg-emerald-500/15 border border-emerald-500/40 hover:bg-emerald-500/25 text-emerald-300 rounded-xl text-[10px] font-black uppercase tracking-wider">
              Cargar 500 más
            </button>
          )}
          <span className="text-[10px] font-bold text-slate-600 uppercase tracking-widest">Datos del cache · actualiza con cada sincronización</span>
        </div>
      </section>
    </main>
  )
}

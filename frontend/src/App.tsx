import React, { useState, useEffect, useLayoutEffect, useMemo, useCallback, useRef, memo, startTransition, useDeferredValue } from 'react'
import XLSX from 'xlsx-js-style'
import {
  Package, Search, Filter, ArrowUpDown, BrainCircuit, RefreshCw,
  TrendingUp, AlertTriangle, X, ChevronRight, BarChart3,
  Calendar, Info, Box, Archive, Table, FileSpreadsheet, Lock,
  LogOut, Truck, Clock, ArrowUpRight, SortAsc, LayoutGrid, Users, ListFilter, Globe,
  User, Camera, Key, Save, Store, Settings, ArrowRightLeft, ArrowRight, ArrowLeft, Check, AlertCircle, Trash2, History, CalendarClock, ChevronDown, ArrowUp, ArrowDown, Quote, Plus, CheckCircle2,
  FilterX, PlusCircle, XCircle, Download, ShoppingCart, CheckSquare, Sun, Moon, GitFork, Warehouse, PackageX, Upload, SlidersHorizontal
} from 'lucide-react'
import { motion, AnimatePresence } from 'framer-motion'
import { clsx, type ClassValue } from 'clsx'
import { twMerge } from 'tailwind-merge'
import Login from './Login'
import { getDaysSinceOdooDate, validateSupplyRule, type RuleIssue, type RuleSeverity } from './supplyRuleValidation'
import { calculateMinMax, getMonthLabels, roundMinMax, type MinMaxOutput, type MinMaxResult } from './minMaxCalculator'
import { loadMonthlyRuleCache, saveMonthlyRuleCache, resolveMonthlyRule, monthKeyOf } from './minMaxMonthlyCache'
import CoberturaRegional from './CoberturaRegional'

// --- Utility: cn ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs))
}

function getTransferStickyLeftStyle(offset = 0): React.CSSProperties {
  return {
    left: offset === 0 ? 'var(--transfer-sticky-base-left)' : `calc(var(--transfer-sticky-base-left) + ${offset}px)`
  }
}

function getTransferCurrentBranchExtraStickyOffsets({
  showExtraSales,
  showExtraCoverage,
  showExtraABC,
  showAbcFilter,
  showExtraXYZ,
  showMinMax,
  showCost,
  showSalePrice,
  showMargin,
  showListPrice,
  showPrevListPrice,
  showPriceHistory,
}: {
  showExtraSales: boolean
  showExtraCoverage: boolean
  showExtraABC: boolean
  showAbcFilter?: boolean
  showExtraXYZ?: boolean
  showMinMax: boolean
  showCost?: boolean
  showSalePrice?: boolean
  showMargin?: boolean
  showListPrice?: boolean
  showPrevListPrice?: boolean
  showPriceHistory?: boolean
}) {
  let nextOffset = 170
  const sales = nextOffset
  if (showExtraSales) nextOffset += 52

  const coverage = nextOffset
  if (showExtraCoverage) nextOffset += 55

  const abc = nextOffset
  if (showExtraABC) nextOffset += 48

  const abcFilter = nextOffset
  if (showExtraABC && showAbcFilter) nextOffset += 48

  // showExtraXYZ accepted for call-site parity; XYZ has no per-branch column so it adds no offset here.
  void showExtraXYZ

  const minMax = nextOffset
  if (showMinMax) nextOffset += 58

  const cost = nextOffset
  if (showCost) nextOffset += 50

  const salePrice = nextOffset
  if (showSalePrice) nextOffset += 50

  const margin = nextOffset
  if (showMargin) nextOffset += 55

  const listPrice = nextOffset
  if (showListPrice) nextOffset += 50

  const prevListPrice = nextOffset
  if (showPrevListPrice) nextOffset += 50

  const priceHistory = nextOffset
  if (showPriceHistory) nextOffset += 50

  return { sales, coverage, abc, abcFilter, minMax, cost, salePrice, margin, listPrice, prevListPrice, priceHistory }
}

function getTransferConsolidatedStickyOffsets({
  showExtraSales,
  showExtraCoverage,
  showExtraABC,
  showAbcFilter,
  showExtraXYZ,
  showMinMax,
  showCost,
  showSalePrice,
  showMargin,
  showListPrice,
  showPrevListPrice,
  showPriceHistory,
}: {
  showExtraSales: boolean
  showExtraCoverage: boolean
  showExtraABC: boolean
  showAbcFilter?: boolean
  showExtraXYZ?: boolean
  showMinMax: boolean
  showCost?: boolean
  showSalePrice?: boolean
  showMargin?: boolean
  showListPrice?: boolean
  showPrevListPrice?: boolean
  showPriceHistory?: boolean
}) {
  let nextOffset = 85
  const sales = nextOffset
  if (showExtraSales) nextOffset += 52

  const coverage = nextOffset
  if (showExtraCoverage) nextOffset += 55

  const abc = nextOffset
  if (showExtraABC) nextOffset += 48

  const abcFilter = nextOffset
  if (showExtraABC && showAbcFilter) nextOffset += 48

  const xyz = nextOffset
  if (showExtraXYZ) nextOffset += 48

  const minMax = nextOffset
  if (showMinMax) nextOffset += 58

  const cost = nextOffset
  if (showCost) nextOffset += 50

  const salePrice = nextOffset
  if (showSalePrice) nextOffset += 50

  const margin = nextOffset
  if (showMargin) nextOffset += 55

  const listPrice = nextOffset
  if (showListPrice) nextOffset += 50

  const prevListPrice = nextOffset
  if (showPrevListPrice) nextOffset += 50

  const priceHistory = nextOffset
  if (showPriceHistory) nextOffset += 50

  return { sales, coverage, abc, abcFilter, xyz, minMax, cost, salePrice, margin, listPrice, prevListPrice, priceHistory, end: nextOffset }
}

const normalizeStockValue = (value: unknown, preserveNegative: boolean = false) => {
  const numericValue = Number(value)
  if (Number.isNaN(numericValue)) return 0
  return preserveNegative ? numericValue : Math.abs(numericValue)
}

const normalizeExportText = (value: unknown) => {
  if (value === null || value === undefined) return ''

  return String(value)
    .replace(/[\u00A0\u2007\u202F]/g, ' ')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .trim()
}

const normalizeTransferExcelText = (value: unknown) => String(value ?? '')
  .normalize('NFD')
  .replace(/[\u0300-\u036f]/g, '')
  .toUpperCase()
  .replace(/[^A-Z0-9]+/g, ' ')
  .trim()

const parseTransferExcelDate = (value: unknown): string | null => {
  const raw = String(value ?? '').trim()
  if (!raw) return null
  const iso = raw.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/)
  if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`
  const latam = raw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/)
  if (!latam) return null
  const year = latam[3].length === 2 ? `20${latam[3]}` : latam[3]
  return `${year}-${latam[2].padStart(2, '0')}-${latam[1].padStart(2, '0')}`
}

// Alias de encabezado para la columna de código de barras: plantillas distintas la llaman
// distinto (ej. "TRASP 17 septiembre 2026.xlsx" usa CODIGO en vez de COD BARRAS).
const TRANSFER_TRACKING_BARCODE_HEADERS = ['COD BARRAS', 'CODIGO BARRAS', 'COD BARRA', 'CODIGO']

const TRANSFER_TRACKING_SPANISH_MONTHS: Record<string, string> = {
  ENERO: '01', FEBRERO: '02', MARZO: '03', ABRIL: '04', MAYO: '05', JUNIO: '06',
  JULIO: '07', AGOSTO: '08', SETIEMBRE: '09', SEPTIEMBRE: '09', OCTUBRE: '10',
  NOVIEMBRE: '11', DICIEMBRE: '12',
}

// Fallback para plantillas sin celda FECHA en la hoja (ej. "TRASP 17 septiembre 2026.xlsx"):
// busca la fecha en el nombre del archivo, en formato numérico o con nombre de mes en español.
const parseTransferFilenameDate = (filename: string): string | null => {
  const base = filename.replace(/\.xlsx?$/i, '')
  const normalized = normalizeTransferExcelText(base)
  const monthPattern = Object.keys(TRANSFER_TRACKING_SPANISH_MONTHS).join('|')
  const named = normalized.match(new RegExp(`(\\d{1,2})\\s+(?:DE\\s+)?(${monthPattern})\\s+(?:DE\\s+)?(\\d{4})`))
  if (named) {
    const [, day, month, year] = named
    return `${year}-${TRANSFER_TRACKING_SPANISH_MONTHS[month]}-${day.padStart(2, '0')}`
  }
  const numeric = base.match(/(\d{4})[-/_](\d{1,2})[-/_](\d{1,2})/) || base.match(/(\d{1,2})[-/_](\d{1,2})[-/_](\d{2,4})/)
  return numeric ? parseTransferExcelDate(numeric[0]) : null
}

const TRANSFER_TRACKING_CITY_ABBR: Array<[string, string]> = [
  ['LA PAZ', 'LP'],
  ['SANTA CRUZ', 'SC'],
  ['COCHABAMBA', 'CBB'],
  ['CBB', 'CBB'],
]

const titleCaseTransferTrackingWords = (text: string) =>
  text.split(' ').filter(Boolean).map(word => word.split('-').map(part => part ? part[0].toUpperCase() + part.slice(1).toLowerCase() : part).join('-')).join(' ')

// LOTE = etiqueta única por archivo subido: prefijo de fecha (de la celda FECHA) + nombre
// limpio del archivo, abreviando la ciudad si aparece (LA PAZ->LP, SANTA CRUZ->SC, COCHABAMBA->CBB).
// Dos archivos de la misma ciudad en fechas distintas quedan como lotes distintos (no se fusionan).
const deriveTransferTrackingLote = (filename: string, requestDateIso: string | null) => {
  const base = filename.replace(/\.xlsx?$/i, '')
  let datePrefix = ''
  if (requestDateIso) {
    const [, mm, dd] = requestDateIso.split('-')
    if (mm && dd) datePrefix = `${dd}-${mm}`
  }
  if (!datePrefix) {
    const m = base.match(/^\s*(\d{1,2})[-_](\d{1,2})/)
    if (m) datePrefix = `${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`
  }
  let cleaned = base
    .replace(/^\s*\d{1,2}[-_]\d{1,2}(?:[-_]\d{2,4})?\s*/i, '')
    .replace(/\bTRASPASOS?\b/ig, '')
    .replace(/\bSALAS?\b/ig, '')
    .replace(/\s*\(\d+\)\s*$/, '')
    .replace(/\s+/g, ' ')
    .replace(/^[\s-]+|[\s-]+$/g, '')
    .trim()
  if (!cleaned) cleaned = 'Solicitud'
  const normCleaned = ` ${normalizeTransferExcelText(cleaned)} `
  let label = ''
  for (const [city, abbr] of TRANSFER_TRACKING_CITY_ABBR) {
    if (normCleaned.includes(` ${city} `)) {
      const rest = cleaned
        .replace(new RegExp(city.split(' ').join('\\s+'), 'ig'), '')
        .replace(/\s+/g, ' ')
        .replace(/^[\s-]+|[\s-]+$/g, '')
        .trim()
      label = rest ? `${abbr} ${titleCaseTransferTrackingWords(rest)}` : abbr
      break
    }
  }
  if (!label) label = titleCaseTransferTrackingWords(cleaned.replace(/\s*-\s*/g, '-'))
  return datePrefix ? `${datePrefix} ${label}` : label
}

const normalizeStockByWarehouse = (stockByWh?: Record<string, number>, preserveNegative: boolean = false) => {
  if (!stockByWh) return undefined

  return Object.fromEntries(
    Object.entries(stockByWh).map(([warehouseId, stock]) => [warehouseId, normalizeStockValue(stock, preserveNegative)])
  ) as Record<string, number>
}

// Sala 06 migró de company Andy's (NUBA 06, id 17) a Expandia (Expandia NUBA 06, id 50).
// Misma historia con NUBA AMERICA: migró de Andy's (NUBA AMERICA, code CBAME, id 16) a
// Expandia (Expandia NUBA AMERICA CBBA, code ENAME, id 48).
// El warehouse viejo sigue existiendo en Odoo pero ya no opera: sus ventas históricas se
// suman a la sala nueva (para no perder histórico), pero su stock se descarta (el stock
// real de la sala hoy vive únicamente en la sala nueva).
const LEGACY_WAREHOUSE_MERGE: Record<string, string> = { '17': '50', '16': '48' }

const mergeLegacyWarehouseSales = (byWh?: Record<string, number>) => {
  if (!byWh) return byWh
  const out: Record<string, number> = { ...byWh }
  for (const [oldId, newId] of Object.entries(LEGACY_WAREHOUSE_MERGE)) {
    if (oldId in out) {
      out[newId] = (out[newId] || 0) + (out[oldId] || 0)
      delete out[oldId]
    }
  }
  return out
}

// Igual que mergeLegacyWarehouseSales pero para series mensuales (xyz_wh: 12 valores
// por sala). Se suman mes a mes para no perder historia real al fusionar sala vieja→nueva.
const mergeLegacyWarehouseMonthly = (byWh?: Record<string, number[]>) => {
  if (!byWh) return byWh
  const out: Record<string, number[]> = { ...byWh }
  for (const [oldId, newId] of Object.entries(LEGACY_WAREHOUSE_MERGE)) {
    if (oldId in out) {
      const oldSeries = out[oldId] || []
      const newSeries = out[newId] || []
      const len = Math.max(oldSeries.length, newSeries.length)
      out[newId] = Array.from({ length: len }, (_, i) => (newSeries[i] || 0) + (oldSeries[i] || 0))
      delete out[oldId]
    }
  }
  return out
}

const dropLegacyWarehouseKeys = <T,>(byWh?: Record<string, T>) => {
  if (!byWh) return byWh
  const out: Record<string, T> = { ...byWh }
  for (const oldId of Object.keys(LEGACY_WAREHOUSE_MERGE)) delete out[oldId]
  return out
}

const normalizeProductStock = (p: any, preserveNegative: boolean = false): Product => {
  const totalStock = normalizeStockValue(p.total_stock, preserveNegative)

  return {
    ...p,
    provider: normalizeExportText(p.provider),
    total_stock: totalStock,
    stock_by_wh: dropLegacyWarehouseKeys(normalizeStockByWarehouse(p.stock_by_wh, preserveNegative)),
    // Signo real siempre disponible (independiente del usuario) para el motor de
    // traspasos (Análisis de Traspasos), que necesita la sobreventa real para calcular
    // déficit/donante correctamente — el resto de la UI sigue usando stock_by_wh.
    raw_stock_by_wh: dropLegacyWarehouseKeys(normalizeStockByWarehouse(p.stock_by_wh, true)),
    sales_by_wh: mergeLegacyWarehouseSales(p.sales_by_wh),
    sales_by_wh_90d: mergeLegacyWarehouseSales(p.sales_by_wh_90d),
    sales_by_wh_180d: mergeLegacyWarehouseSales(p.sales_by_wh_180d),
    pending_by_wh: dropLegacyWarehouseKeys(p.pending_by_wh),
    transit_in_by_wh: dropLegacyWarehouseKeys(p.transit_in_by_wh),
    orderpoints_by_wh: dropLegacyWarehouseKeys(p.orderpoints_by_wh),
    abc_by_wh: dropLegacyWarehouseKeys(p.abc_by_wh),
    xyz_wh: mergeLegacyWarehouseMonthly(p.xyz_wh),
    currentStock: totalStock,
    currentSales: p.sales_30d,
    currentPending: p.total_pending,
    currentStatus: totalStock <= 0 ? 'Sin Stock' : 'Normal'
  }
}

type PurchaseSuggestionWarehouseData = {
  abc?: string
  sales?: number
  stock?: number
  sugerido?: number
  cob_actual?: number
  cob_con_sugerido?: number
}

type PurchaseSuggestionRow = {
  barcode?: string
  default_code?: string
  name?: string
  full_name?: string
  tags?: string[]
  uom_package?: number
  abc?: string
  xyz?: string
  per_wh?: Record<string, PurchaseSuggestionWarehouseData>
  stock_transito?: number
  pedido_transito?: number
  pedido_transito_detail?: Array<{ destino: string; qty: number }>
  traspaso_transito?: number
  transit_transfers?: Array<{ desde: string; hasta: string; qty: number }>
  transfers?: SuggestedTransfer[]
  all_sales?: number
  all_stock?: number
  sugerido_total?: number
  precio_lista?: number
  prev_price?: number
  fecha_actualizada?: string
  sub_total?: number
  provider?: string
  /** Comprador asignado al producto (maestro compradores.json, por barcode/default_code). */
  buyer?: string
  /** Mín/Máx/Stock de Seguridad (ATI-PA-INV-003), calculado en el cliente sobre las
   *  salas/almacenes seleccionados en este export. undefined = sin historial suficiente.
   *  No se muestran como columnas en el Excel, pero se siguen calculando. */
  min_calculado?: number
  max_calculado?: number
  stock_seguridad_calculado?: number
  /** Nombres de almacén/sala en los que Odoo tiene a este producto en "Restringir
   *  Almacenes" (restrinct_warehouse_ids) — no debería comprarse/reponerse ahí.
   *  Se cruza en el cliente desde `products` (ver handlePurchaseAnalysisExport). */
  restricted_warehouse_names?: string[]
}

type PurchaseAnalysisWarehouseColumn = {
  key: string
  label: string
}

type SuggestedTransfer = {
  source: string
  destination: string
  qty: number
}

const formatCoverageValue = (coverage: number) => {
  return coverage >= 999 ? 'SIN VENTAS' : Math.round(coverage * 10) / 10
}

const getTransferSafeQuantity = (quantity: number, packSize: number) => {
  if (quantity <= 0) return 0
  if (packSize <= 1) return Math.floor(quantity)
  return Math.floor(quantity / packSize) * packSize
}

// Classify a warehouse name as 'almacén' (main warehouse) vs 'sala' (selling room)
const isAlmacenWarehouse = (name: string): boolean => {
  const u = name.toUpperCase()
  return u.includes('ALM') || u.includes('CENTRAL') || u.includes('ALMACEN')
}

// Almacenes que deben quedar pegados a ALMACEN CENTRAL (en este orden), tanto en la
// tabla en pantalla (visibleWarehouses) como en el Excel de Análisis de Compras
// (buildPurchaseAnalysisSheet) — ver nombres reales confirmados en producción.
// -1 = no pertenece a este grupo.
const CENTRAL_GROUP_RANK = (name: string): number => {
  const u = name.toUpperCase()
  if (u === 'ALMACEN CENTRAL') return 0
  if (u === 'ALMACEN SOPOCACHI') return 1
  if (u === 'EXPANDIA ALMACEN CENTRAL LPZ') return 2
  // Solo el almacén (EALMV) — "Expandia NUBA VELARDE SCZ" (ENVEL) es una sala, como
  // NUBA 21 frente a ALMACEN CENTRAL: no va forzada junto al grupo de almacenes.
  if (u.includes('EXPANDIA') && u.includes('ALMACEN') && u.includes('VELARDE')) return 3
  return -1
}

const SALA_SUB_COLS  = ['Sell Out', 'Stock', 'Sug', 'Cob']
const ALMACEN_SUB_COLS = ['Stock']

// Columnas opcionales de la tabla de Análisis de Traspasos (todas visibles por defecto).
// 'producto' no está en la lista: es la columna identificadora y siempre se muestra.
const TRANSFER_TABLE_COLUMN_DEFS = [
  { key: 'barcode', label: 'Código Barras' },
  { key: 'provider', label: 'Proveedor' },
  { key: 'sala', label: 'Sala' },
  { key: 'stock', label: 'Stock' },
  { key: 'min', label: 'Mín' },
  { key: 'max', label: 'Máx' },
  { key: 'multiple', label: 'Múltiple' },
  { key: 'deficit', label: 'Déficit' },
  { key: 'pending', label: 'Pendiente' },
  { key: 'source', label: 'Fuente Sugerida' },
  { key: 'suggested', label: 'Cant. Sugerida' },
  { key: 'receptorSales', label: 'Venta Receptor' },
  { key: 'donanteSales', label: 'Venta Donante' },
  { key: 'lastRule', label: 'Última Regla' },
  { key: 'days', label: 'Días' },
  { key: 'validation', label: 'Validación / Campos' },
  { key: 'severidad', label: 'Severidad' },
  { key: 'estado', label: 'Estado' },
] as const
type TransferTableColumnKey = typeof TRANSFER_TABLE_COLUMN_DEFS[number]['key']
const TRANSFER_TABLE_COLUMN_KEYS: TransferTableColumnKey[] = TRANSFER_TABLE_COLUMN_DEFS.map(c => c.key)

// --- Traspaso entre empresas distintas (alerta amarilla en el Excel) ---
// Solo se permiten traspasos DENTRO de la misma empresa legal (company_id de Odoo):
// ATI↔ATI, Expandia↔Expandia, Adaptia↔Adaptia. Si cruza empresa → fila amarilla.
// Ej: ALMACEN CENTRAL (ATI) → NUBA 21 (ATI) = blanco; → Expandia NUBA MEGACENTER = amarillo.
// La empresa es autoritativa: viene del backend (warehouse_companies: nombre→company_id).
const isCrossCompanyTransfer = (
  sourceCompany: number | null | undefined,
  destCompany: number | null | undefined,
) => {
  // Sin dato de empresa en algún extremo → no subrayar (evita falsos positivos).
  if (!sourceCompany || !destCompany) return false
  return sourceCompany !== destCompany
}

/**
 * Builds purchase + transfer XLSX sheets with a 2-row merged header.
 * Row 1: warehouse name (merged across its sub-columns)
 * Row 2: sub-column names (Sell Out / Stock / Sug / Cob for salas; Stock only for almacenes)
 * Order: almacenes first, then salas.
 */
const buildPurchaseAnalysisSheet = ({
  rows,
  warehouseColumns,
  warehouseCompanies,
  abcCoverage,
  sellerLabel,
  days,
  showWarehouseColumns = true,
}: {
  rows: PurchaseSuggestionRow[]
  warehouseColumns: PurchaseAnalysisWarehouseColumn[]
  warehouseCompanies: Record<string, number | null>
  abcCoverage: Record<string, number>
  sellerLabel: string
  days: number
  /** true (default) = columnas Sug/Cob por sala/almacén + Total. false = solo Total. */
  showWarehouseColumns?: boolean
}): { purchaseSheet: XLSX.WorkSheet; transferSheet: XLSX.WorkSheet } => {
  // Sort: primero el grupo pegado a ALMACEN CENTRAL (en su orden fijo), luego el resto
  // de almacenes, luego las salas (preservando el orden relativo dentro de cada grupo).
  const sortedWarehouseColumns = [
    ...warehouseColumns
      .filter(({ key }) => CENTRAL_GROUP_RANK(key) >= 0)
      .sort((a, b) => CENTRAL_GROUP_RANK(a.key) - CENTRAL_GROUP_RANK(b.key)),
    ...warehouseColumns.filter(({ key }) => CENTRAL_GROUP_RANK(key) < 0 && isAlmacenWarehouse(key)),
    ...warehouseColumns.filter(({ key }) => CENTRAL_GROUP_RANK(key) < 0 && !isAlmacenWarehouse(key)),
  ]
  const warehouseLabelByKey = Object.fromEntries(
    warehouseColumns.map(({ key, label }) => [key, label])
  )

  const BASE_COLS    = ['CODIGO EAN', 'CODIGO PROD', 'ETIQUETA', 'DESCRIPCION', 'U x C', 'ABC', 'XYZ', 'COMPRADOR', 'SELLER']
  const SUMMARY_COLS = ['Stk. Tránsito', 'SUGERIDO']
  // TOTAL section mirrors a sala: same 4 sub-cols + price/date info
  const TOTAL_SUB_COLS = ['Sell Out', 'Stock', 'Sug', 'Cob', 'F. Actualización', 'P. Anterior', 'P. Lista']

  // --- Build header rows ---
  // Row 1: only sala names (first sub-col of each sala). Everything else empty.
  // Row 2: all actual column labels.
  const hdr1: any[] = BASE_COLS.map(() => '')
  const hdr2: any[] = BASE_COLS.map(h => h)

  const merges: XLSX.Range[] = []

  let colIdx = BASE_COLS.length

  // Warehouse columns — NO merges on sala sub-columns so each is independently searchable/filterable
  // (omitidas por completo si showWarehouseColumns=false → el Excel solo lleva el bloque TOTAL)
  if (showWarehouseColumns) {
    for (const { key, label } of sortedWarehouseColumns) {
      const isAlmacen = isAlmacenWarehouse(key)
      const subCols = isAlmacen ? ALMACEN_SUB_COLS : SALA_SUB_COLS

      if (isAlmacen) {
        hdr1.push('')   // row 1 empty
        hdr2.push(label)   // label in row 2
        colIdx += 1
      } else {
        // Salas: Row 1 = Name only in first sub-col, rest empty. Row 2 = Sub-headers.
        for (let i = 0; i < subCols.length; i++) {
          hdr1.push(i === 0 ? label : '')
          hdr2.push(subCols[i])
        }
        colIdx += subCols.length
      }
    }
  }

  // Summary columns (Stk. Tránsito, SUGERIDO) — label in row 2
  const summaryStartCol = colIdx
  for (let i = 0; i < SUMMARY_COLS.length; i++) {
    hdr1.push('')
    hdr2.push(SUMMARY_COLS[i])
    colIdx += 1
  }

  // TOTAL section — merge Row 1 across all TOTAL_SUB_COLS, then sub-headers in Row 2
  const totalSectionStartCol = colIdx
  for (let i = 0; i < TOTAL_SUB_COLS.length; i++) {
    hdr1.push(i === 0 ? 'TOTAL' : '')
    hdr2.push(TOTAL_SUB_COLS[i])
  }
  // Merge 'TOTAL' label across its sub-columns in row 1
  if (TOTAL_SUB_COLS.length > 1) {
    merges.push({
      s: { r: 0, c: totalSectionStartCol },
      e: { r: 0, c: totalSectionStartCol + TOTAL_SUB_COLS.length - 1 },
    })
  }
  colIdx += TOTAL_SUB_COLS.length

  // EN TRÁNSITO section (al final, después de precios) — merge 'EN TRÁNSITO' en row 1
  const TRANSIT_COLS = ['Pedidos en tránsito', 'Destino Pedido', 'Traspaso en tránsito', 'Desde', 'Hasta']
  const transitSectionStartCol = colIdx
  for (let i = 0; i < TRANSIT_COLS.length; i++) {
    hdr1.push(i === 0 ? 'EN TRÁNSITO' : '')
    hdr2.push(TRANSIT_COLS[i])
  }
  if (TRANSIT_COLS.length > 1) {
    merges.push({
      s: { r: 0, c: transitSectionStartCol },
      e: { r: 0, c: transitSectionStartCol + TRANSIT_COLS.length - 1 },
    })
  }

  // --- Styles ---
  const styleHdr1: any = {
    font: { bold: true, sz: 9, color: { rgb: 'FFFFFF' } },
    fill: { fgColor: { rgb: '1E293B' } },
    alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
  }
  const styleHdr2: any = {
    font: { bold: true, sz: 8, color: { rgb: 'CBD5E1' } },
    fill: { fgColor: { rgb: '0F172A' } },
    alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
  }
  const styleData: any = {
    font: { sz: 8 },
    alignment: { vertical: 'center', wrapText: true },
  }
  const styleDataRight: any = {
    font: { sz: 8 },
    alignment: { vertical: 'center', horizontal: 'right', wrapText: false },
  }
  // Fondo fijo para las columnas 'Stock' (celeste) y 'Cob' (amarillo), por sala/almacén y en
  // el bloque TOTAL — se aplica encima del estilo base de cada celda (ver loop de estilos abajo).
  const FILL_STOCK      = 'DDEBF7'
  const FILL_COBERTURA  = 'FFF2CC'
  // Alerta: traspaso entre empresas distintas (Andys↔Nuba/Expandia) intra–La Paz → fila naranja subrayada
  const styleAlert: any = {
    font: { sz: 8, bold: true, underline: true, color: { rgb: '000000' } },
    fill: { fgColor: { rgb: 'FFC000' } },
    alignment: { vertical: 'center', wrapText: true },
  }
  const styleAlertRight: any = {
    font: { sz: 8, bold: true, underline: true, color: { rgb: '000000' } },
    fill: { fgColor: { rgb: 'FFC000' } },
    alignment: { vertical: 'center', horizontal: 'right', wrapText: false },
  }
  // ORIGEN de un traspaso (despacha, su stock BAJA) → subrayado AZUL.
  const styleTransferStock: any = {
    font: { sz: 8, bold: true, underline: true, color: { rgb: '1D4ED8' } },
    alignment: { vertical: 'center', horizontal: 'right', wrapText: false },
  }
  // DESTINO de un traspaso (recibe, su stock y cobertura SUBEN) → subrayado ROJO, para
  // distinguirlo del origen y ver de un vistazo su nuevo stock y su nueva cobertura.
  const styleTransferStockDest: any = {
    font: { sz: 8, bold: true, underline: true, color: { rgb: 'DC2626' } },
    alignment: { vertical: 'center', horizontal: 'right', wrapText: false },
  }
  // Almacén/sala en "Restringir Almacenes" (Odoo) para este producto → NO debería
  // comprarse/reponerse ahí. Fondo rojo sólido en todo el bloque de esa columna,
  // igual que el criterio visual usado en Odoo (ver captura de referencia del usuario).
  const styleRestricted: any = {
    font: { sz: 8, bold: true, color: { rgb: 'FFFFFF' } },
    fill: { fgColor: { rgb: 'FF0000' } },
    alignment: { vertical: 'center', wrapText: true },
  }
  const styleRestrictedRight: any = {
    font: { sz: 8, bold: true, color: { rgb: 'FFFFFF' } },
    fill: { fgColor: { rgb: 'FF0000' } },
    alignment: { vertical: 'center', horizontal: 'right', wrapText: false },
  }

  // --- Build purchase data rows (AoA) ---
  const purchaseAoa: any[][] = [hdr1, hdr2]
  // Transfer sheet: single-header flat rows
  const TRANSFER_HEADERS = ['CODIGO EAN','CODIGO PROD','ETI','DESCRIPCION','U x C','ABC','SELLER','DESDE','HACIA','CANTIDAD','COB ANTIGUA','COB NUEVA','P. LISTA','SUBTOTAL']
  const transferAoa: any[][] = [TRANSFER_HEADERS]
  // Índices (en transferAoa) de filas de traspaso entre empresas distintas intra–La Paz → alerta naranja
  const specialTransferRowIdx = new Set<number>()
  // Celdas (en purchaseSheet) que cambiaron por un traspaso → se subrayan.
  // OUT = origen (azul); IN = destino, stock y cobertura nuevos (rojo).
  const transferOutCells = new Set<string>()
  const transferInCells = new Set<string>()
  // Celdas de almacenes/salas restringidas (Odoo "Restringir Almacenes") por producto → rojo.
  const restrictedCells = new Set<string>()
  // Celdas 'Cob' (por sala y del TOTAL) que deben llevar la fórmula real de cobertura
  // = (Stock + Sug) * días / Sell Out, en vez de un valor estático — así el analista puede
  // tocar Stock/Sug a mano en Excel y ver la cobertura recalcularse sola.
  const cobFormulaCells: { row: number; sellOutCol: number; stockCol: number; sugCol: number; cobCol: number }[] = []

  for (const rowData of rows) {
    const perWh      = rowData.per_wh || {}

    // Traspasos NUEVOS sugeridos: vienen del servidor (motor global_analysis_v2 coordinado).
    // El servidor ya residualizó la compra (per_wh.sugerido = residual tras traspasos + tránsito).
    const transfers: SuggestedTransfer[] = (rowData.transfers || []).map((t: any) => ({
      source: t.source,
      destination: t.destination,
      qty: Number(t.qty) || 0,
    }))

    // Base columns data
    const baseData: any[] = [
      rowData.barcode || '',
      rowData.default_code || '',
      (rowData.tags || []).join(', ') || '',
      rowData.name || rowData.full_name || '',
      rowData.uom_package ?? '',
      rowData.abc || ((Number(rowData.all_stock) || 0) > 0 ? 'D' : '-'),
      rowData.xyz || '',
      rowData.buyer || '',
      rowData.provider || sellerLabel,
    ]

    // Deltas de stock por sala debido a traspasos: el origen baja (despacha), el destino sube (recibe).
    const outByWh: Record<string, number> = {}
    const inByWh:  Record<string, number> = {}
    for (const tr of transfers) {
      outByWh[tr.source]      = (outByWh[tr.source] || 0) + tr.qty
      inByWh[tr.destination]  = (inByWh[tr.destination] || 0) + tr.qty
    }

    // Índice de la fila que se va a empujar (las 2 primeras filas son cabeceras)
    const purchaseRowIdx = purchaseAoa.length

    // Warehouse columns data (sorted order). totalSugerido se agrega siempre (lo necesita
    // el bloque TOTAL) aunque showWarehouseColumns=false oculte las columnas por sala/almacén.
    let totalSugerido = 0
    const whCells: any[] = []
    let colCursor = BASE_COLS.length
    for (const { key } of sortedWarehouseColumns) {
      const d           = perWh[key] || {}
      const remaining   = Math.max(0, Number(d.sugerido) || 0)  // servidor ya restó traspasos + tránsito
      totalSugerido    += remaining
      if (!showWarehouseColumns) continue
      const baseStock   = Number(d.stock) || 0
      const delta       = (inByWh[key] || 0) - (outByWh[key] || 0)
      const stockShown  = baseStock + delta   // stock proyectado post-traspaso
      const isRestricted = (rowData.restricted_warehouse_names || []).includes(key)
      if (isAlmacenWarehouse(key)) {
        if (isRestricted) restrictedCells.add(`${purchaseRowIdx},${colCursor}`)
        else if (delta > 0) transferInCells.add(`${purchaseRowIdx},${colCursor}`)
        else if (delta < 0) transferOutCells.add(`${purchaseRowIdx},${colCursor}`)
        whCells.push(stockShown)
        colCursor += 1
      } else {
        // Cobertura con sugerido: valor directo del servidor
        const cobVal = (d.cob_con_sugerido !== undefined && d.cob_con_sugerido !== null)
          ? d.cob_con_sugerido
          : (d.cob_actual ?? 999)
        // +1 = sub-col 'Stock', +3 = sub-col 'Cob'. Destino (recibe) → rojo en stock Y cobertura
        // (su nueva cobertura); origen (despacha) → azul en stock.
        if (isRestricted) {
          for (let i = 0; i < 4; i++) restrictedCells.add(`${purchaseRowIdx},${colCursor + i}`)
        } else if (delta > 0) {
          transferInCells.add(`${purchaseRowIdx},${colCursor + 1}`)
          transferInCells.add(`${purchaseRowIdx},${colCursor + 3}`)
        } else if (delta < 0) {
          transferOutCells.add(`${purchaseRowIdx},${colCursor + 1}`)
        }
        whCells.push(
          d.sales ?? 0,
          stockShown,
          remaining,
          formatCoverageValue(cobVal),
        )
        cobFormulaCells.push({
          row: purchaseRowIdx,
          sellOutCol: colCursor, stockCol: colCursor + 1, sugCol: colCursor + 2, cobCol: colCursor + 3,
        })
        colCursor += 4
      }
    }

    // Stock TOTAL excludes warehouses with 'PISO' in the name (already counted in San Miguel)
    const stockTotalSinPiso = sortedWarehouseColumns.reduce((sum, { key }) => {
      if (key.toUpperCase().includes('PISO')) return sum
      const d = perWh[key] || {}
      return sum + (Number(d.stock) || 0)
    }, 0)
    const totalSellOut = Number(rowData.all_sales) || 0
    const dailySellOut = days > 0 ? totalSellOut / days : 0
    const cobConSug = dailySellOut > 0
      ? formatCoverageValue((stockTotalSinPiso + totalSugerido) / dailySellOut)
      : 'SIN VENTAS'
    const summaryData: any[] = [rowData.stock_transito ?? 0, totalSugerido]
    const totalSectionData: any[] = [
      totalSellOut,
      Math.round(stockTotalSinPiso * 100) / 100,
      totalSugerido,
      cobConSug,
      rowData.fecha_actualizada || '',
      rowData.prev_price ?? '',
      rowData.precio_lista ?? '',
    ]
    cobFormulaCells.push({
      row: purchaseRowIdx,
      sellOutCol: totalSectionStartCol, stockCol: totalSectionStartCol + 1,
      sugCol: totalSectionStartCol + 2, cobCol: totalSectionStartCol + 3,
    })

    // EN TRÁNSITO: pedidos (OC pendiente) + traspasos inter-sala en camino (Desde/Hasta)
    const tt = (rowData.transit_transfers || []) as Array<{ desde: string; hasta: string; qty: number }>
    const pd = (rowData.pedido_transito_detail || []) as Array<{ destino: string; qty: number }>
    const transitData: any[] = [
      rowData.pedido_transito ?? rowData.stock_transito ?? 0,
      pd.map(d => `${d.destino}: ${d.qty}`).join('; '),
      tt.length ? tt.map(t => t.qty).join('; ') : (rowData.traspaso_transito ?? 0),
      tt.map(t => t.desde).join('; '),
      tt.map(t => t.hasta).join('; '),
    ]

    purchaseAoa.push([...baseData, ...whCells, ...summaryData, ...totalSectionData, ...transitData])

    const precio = Number(rowData.precio_lista) || 0
    // Transfer rows
    // COB ANTIGUA / COB NUEVA = cobertura del DESTINO (HACIA), que SUBE al recibir.
    // ANTIGUA = cobertura actual del destino (stock crudo / venta diaria), SIN contar el
    // traspaso sugerido. OJO: NO usar perWh[dest].cob_actual del server — ese ya incluye el
    // sugerido entrante (stock_eff) y mostraría el valor NUEVO en la columna ANTIGUA.
    // NUEVA = cobertura del destino tras recibir TODO lo que se le manda (acumulado si varios
    // orígenes surten la misma sucursal): si Achumani está en 0 y recibe 5 → 0 en ANTIGUA y
    // ~6 días en NUEVA. Todas las líneas hacia el mismo destino muestran la misma NUEVA final.
    const incomingByDest: Record<string, number> = {}
    for (const tr of transfers) {
      incomingByDest[tr.destination] = (incomingByDest[tr.destination] || 0) + tr.qty
    }
    for (const tr of transfers) {
      const dd        = perWh[tr.destination] || { sales: 0, stock: 0 }
      const ddSales   = Math.max(0, Number(dd.sales) || 0)
      const ddStock   = Math.max(0, Number(dd.stock) || 0)
      const ddDaily   = days > 0 ? ddSales / days : 0
      const destOldCov = ddDaily > 0 ? ddStock / ddDaily : 999
      const destNewStock = ddStock + (incomingByDest[tr.destination] || 0)
      const destNewCov   = ddDaily > 0 ? destNewStock / ddDaily : 999
      const trSubtotal = Math.round(precio * tr.qty * 100) / 100
      const sourceLabel = warehouseLabelByKey[tr.source] || tr.source
      const destLabel   = warehouseLabelByKey[tr.destination] || tr.destination
      transferAoa.push([
        rowData.barcode || '', rowData.default_code || '',
        (rowData.tags || []).join(', ') || '',
        rowData.name || rowData.full_name || '',
        rowData.uom_package ?? '', rowData.abc || ((Number(rowData.all_stock) || 0) > 0 ? 'D' : '-'), rowData.provider || sellerLabel,
        sourceLabel,
        destLabel,
        tr.qty,
        formatCoverageValue(destOldCov), formatCoverageValue(destNewCov),
        rowData.precio_lista ?? '', trSubtotal,
      ])
      // Empresa real (company_id) por nombre de almacén — tr.source/destination son keys = nombres.
      if (isCrossCompanyTransfer(warehouseCompanies[tr.source], warehouseCompanies[tr.destination])) {
        specialTransferRowIdx.add(transferAoa.length - 1)
      }
    }
  }

  // --- Assemble purchase sheet ---
  const purchaseSheet = XLSX.utils.aoa_to_sheet(purchaseAoa)
  purchaseSheet['!merges'] = merges
  purchaseSheet['!rows']   = [{ hpt: 14 }, { hpt: 22 }]

  // Fórmula real de cobertura en cada celda 'Cob' (por sala y TOTAL): (Stock + Sug) * días / Sell Out.
  // Se conserva el valor ya calculado como caché (.v) y se agrega .f para que Excel la recalcule
  // solo si el analista edita Stock o Sug a mano en la planilla.
  for (const { row, sellOutCol, stockCol, sugCol, cobCol } of cobFormulaCells) {
    const cobAddr = XLSX.utils.encode_cell({ r: row, c: cobCol })
    const cell = purchaseSheet[cobAddr]
    if (!cell) continue
    const sellOutAddr = XLSX.utils.encode_cell({ r: row, c: sellOutCol })
    const stockAddr   = XLSX.utils.encode_cell({ r: row, c: stockCol })
    const sugAddr      = XLSX.utils.encode_cell({ r: row, c: sugCol })
    cell.f = `IF(${sellOutAddr}=0,"SIN VENTAS",(${stockAddr}+${sugAddr})*${days}/${sellOutAddr})`
    cell.s = typeof cell.v === 'number' ? styleDataRight : styleData
  }

  // Column widths — compact: base cols by content, warehouse sub-cols narrow
  const baseColWidths: Record<string, number> = {
    'CODIGO EAN': 14, 'CODIGO PROD': 11, 'ETIQUETA': 10, 'DESCRIPCION': 28,
    'U x C': 5, 'ABC': 4, 'XYZ': 4, 'COMPRADOR': 14, 'SELLER': 8,
  }
  const totalCols = hdr1.length
  purchaseSheet['!cols'] = Array.from({ length: totalCols }, (_, c) => {
    const h1 = String(hdr1[c] || '')
    const h2 = String(hdr2[c] || '')
    // Base columns
    if (c < BASE_COLS.length) return { wch: baseColWidths[BASE_COLS[c]] || 10 }
    // EN TRÁNSITO: Desde/Hasta/Destino Pedido llevan nombres de sala → más anchas
    if (c >= transitSectionStartCol) return { wch: (h2 === 'Destino Pedido') ? 24 : (h2 === 'Desde' || h2 === 'Hasta') ? 16 : 12 }
    // Summary columns (Stk. Tránsito, SUGERIDO) and TOTAL section — same compact widths as salas
    if (c >= summaryStartCol) return { wch: Math.min(14, Math.max(h2.length, 6) + 1) }
    // Warehouse sub-columns: compact
    if (h2 === 'Sell Out') return { wch: 8 }
    if (h2 === 'Stock') return { wch: 7 }
    if (h2 === 'Sug') return { wch: 6 }
    if (h2 === 'Cob') return { wch: 10 }
    // Almacen stock columns
    return { wch: Math.min(12, Math.max(h1.length, 6)) }
  })

  // Apply cell styles — TOTAL section uses the same styles as regular sala columns.
  // Además, las columnas 'Stock' (celeste) y 'Cob' (amarillo) llevan un fondo fijo por
  // encima del estilo que le toque, tanto en salas/almacenes como en el bloque TOTAL.
  const pr = XLSX.utils.decode_range(purchaseSheet['!ref'] || 'A1')
  for (let r = pr.s.r; r <= pr.e.r; r++) {
    for (let c = pr.s.c; c <= pr.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      if (!purchaseSheet[addr]) continue
      if (r === 0) { purchaseSheet[addr].s = styleHdr1; continue }
      if (r === 1) { purchaseSheet[addr].s = styleHdr2; continue }

      const colLabel = String(hdr2[c] || '')
      const fillRgb = colLabel === 'Stock' ? FILL_STOCK : colLabel === 'Cob' ? FILL_COBERTURA : null
      const applyFill = (style: any) => (fillRgb ? { ...style, fill: { fgColor: { rgb: fillRgb } } } : style)

      if (restrictedCells.has(`${r},${c}`)) {
        const isNumeric = typeof purchaseSheet[addr].v === 'number'
        purchaseSheet[addr].s = isNumeric ? styleRestrictedRight : styleRestricted
      }
      else if (transferInCells.has(`${r},${c}`)) purchaseSheet[addr].s = applyFill(styleTransferStockDest)
      else if (transferOutCells.has(`${r},${c}`)) purchaseSheet[addr].s = applyFill(styleTransferStock)
      else if (!purchaseSheet[addr].f) {
        const isNumeric = typeof purchaseSheet[addr].v === 'number'
        purchaseSheet[addr].s = applyFill(isNumeric ? styleDataRight : styleData)
      } else {
        purchaseSheet[addr].s = applyFill(purchaseSheet[addr].s || styleData)
      }
    }
  }

  // --- Assemble transfer sheet ---
  const transferSheet = XLSX.utils.aoa_to_sheet(transferAoa)
  // Column widths for transfer
  if (transferAoa.length > 0) {
    transferSheet['!cols'] = TRANSFER_HEADERS.map((h, c) => {
      const maxData = transferAoa.slice(1).reduce((mx, row) => Math.max(mx, String(row[c] ?? '').length), 0)
      return { wch: Math.min(35, Math.max(h.length, maxData, 4) + 1) }
    })
  }
  const tr2 = XLSX.utils.decode_range(transferSheet['!ref'] || 'A1')
  for (let r = tr2.s.r; r <= tr2.e.r; r++) {
    const isAlertRow = specialTransferRowIdx.has(r)
    for (let c = tr2.s.c; c <= tr2.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      if (!transferSheet[addr]) continue
      const isNum = typeof transferSheet[addr].v === 'number'
      transferSheet[addr].s = r === 0
        ? styleHdr1
        : isAlertRow
          ? (isNum ? styleAlertRight : styleAlert)
          : (isNum ? styleDataRight : styleData)
    }
  }

  return { purchaseSheet, transferSheet }
}

const warehouseAbbreviations: Record<string, string> = {
  'ANDYS OBRAJES': 'ANDYS OBRAJES',
  'ANDYS OBRAJES 2': 'ANDYS OBRAJES 2',
  'ANDYS NORTE': 'ANDYS NTE',
  'ANDYS SUR': 'ANDYS SUR',
  'ANDYS PILAR': 'ANDYS PLR',
  'ANDYS SAN ISIDRO': 'ANDYS SI',
  'ANDYS VINECA': 'ANDYS VNC',
  'ALMACEN CENTRAL': 'ALM CEN',
  'ALMACEN CENTRAL 2': 'ALM CEN2',
}

const getWarehouseAbbreviation = (name: string): string => {
  const cleaned = name.split(':')[0].trim().toUpperCase()
  return warehouseAbbreviations[cleaned] || name.split(':')[0].trim()
}

const DebouncedSearchInput = React.memo(({ value, onChange, placeholder, className, icon: Icon, focusColor, children, actionButton }: any) => {
  const [localValue, setLocalValue] = useState(value);
  const timeoutRef = useRef<any>(null);

  useEffect(() => {
    if (value !== localValue) {
      setLocalValue(value);
    }
  }, [value]);

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const newValue = e.target.value;
    setLocalValue(newValue);
    onChange(newValue);
  };

  return (
    <div className="inventory-search-shell flex-1 min-w-[300px] transition-all duration-300">
      <div className="flex items-center gap-2">
        <div className="relative group flex-1">
          <div className="absolute inset-y-0 left-3 flex items-center pointer-events-none">
            <Icon className={cn("text-slate-500 transition-colors", focusColor)} size={16} />
          </div>
          <input
            type="text"
            placeholder={placeholder}
            value={localValue}
            onChange={handleChange}
            className={cn("inventory-search-shell__input", className)}
          />
        </div>
        {actionButton}
      </div>
      {children}
    </div>
  );
});

DebouncedSearchInput.displayName = 'DebouncedSearchInput';

const isSimpleWarehouseName = (name = '') => {
  const upper = name.toUpperCase()
  return upper.includes('ALMACEN') || upper.includes('PISO') || upper.includes('INVENTARIO')
}

const getCleanWhName = (name: string) => {
  const upper = name.toUpperCase();

  // 1. Prioritize ANDYS / YAM YAM specific branches (Identifiable by 'ANDY' or 'YAM' or specific locations known to be Andys)
  const isAndys = upper.includes('ANDY') || upper.includes('YAM');

  if (isAndys) {
    if (upper.includes('MIGUEL')) return 'ANDYS S.MIGUEL';
    if (upper.includes('POTOSI')) return 'ANDYS POTOSI';
    if (upper.includes('ACHUMANI')) return 'ANDYS ACHUMANI';
    if (upper.includes('OBRAJES')) return 'ANDYS OBRAJES';
    if (upper.includes('SOPOCACHI')) return 'ANDYS SOPOCACHI';
    if (upper.includes('CALACOTO')) return 'ANDYS CALACOTO';
  }

  // 2. NUBA branches
  if (upper.includes('21')) return 'NUBA 21';
  if (upper.includes('CENTRAL')) return 'ALMACEN CENTRAL';
  if (upper.includes('PISO')) return 'ALMACEN PISO 3';
  if (upper.includes('AMERICA')) return 'ENAME';
  if (upper.includes('CINEBOL')) return 'NUBA CINEBOL';
  if (upper.includes('MEGACENTER')) return 'NUBA MEGACENTER';
  if (upper.includes('MULTICINE')) return 'NUBA MULTICINE';
  if (upper.includes('SAN MARTIN')) return 'NUBA SAN MARTIN';
  if (upper.includes('VELARDE') || upper === 'EALMV' || upper === 'ENVEL') return 'ALMACEN VELARDE SCZ';
  if (upper.includes('06')) return 'NUBA 06';
  if (upper.includes('COMERCIO')) return 'NUBA COMERCIO';
  if (upper.includes('PRADO')) return 'NUBA PRADO';
  if (upper.includes('SHOPPING')) return 'NUBA SHOPPING';
  if (upper.includes('SUCRE')) return 'NUBA SUCRE';
  if (upper.includes('SAN MIGUEL')) return 'NUBA SAN MIGUEL'; // Fallback only if NOT Andys
  if (upper.includes('ACHUMANI')) return 'NUBA ACHUMANI'; // If NUBA also has Achumani
  if (upper.includes('POTOSI')) return 'NUBA POTOSI'; // If NUBA also has Potosi

  // Fallback: Default to just cleaning it
  const cleaned = name.replace(/ANDYS|YAM YAM|ALMACEN|NUBA|ANDY/gi, '').trim();
  return cleaned ? (isAndys ? `ANDYS ${cleaned.split(' ')[0]}` : `NUBA ${cleaned.split(' ')[0]}`) : name;
};

// Overrides puntuales de nombre para tarjetas/selectores de sucursal (por id de warehouse).
// Vacío = se muestra siempre el nombre real de Odoo. No toca wh.name — eso sigue viajando
// intacto a los endpoints que matchean por nombre real (analyze_transfers, purchase-suggestion, etc.).
const WAREHOUSE_NAME_OVERRIDES: Record<number, string> = {}
const getWarehouseDisplayName = (wh?: { id?: number | null; name?: string } | null): string => {
  if (!wh) return '';
  if (wh.id != null && WAREHOUSE_NAME_OVERRIDES[wh.id]) return WAREHOUSE_NAME_OVERRIDES[wh.id];
  return wh.name || '';
};

type WarehouseCompanyFilter = 'EXPANDIA' | 'ATI' | 'WAREHOME' | 'COQUETA'
type WarehouseBaseGroup = 'All' | 'NUBA' | 'ANDYS' | WarehouseCompanyFilter
type WarehouseColumnFilter = WarehouseBaseGroup | 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL'
type ScopedWarehouseBaseGroup = Exclude<WarehouseBaseGroup, 'All'>
type WarehouseAccessMode = 'ALL' | 'ANDYS_ONLY' | 'ANDYS_YY_SALAS_ONLY'
// Flags booleanos por-usuario, editables desde el panel de Permisos de Visualización.
type PermissionFlagKey = 'can_view_abc' | 'can_view_xyz' | 'can_view_cost' | 'can_view_warehome' | 'hide_nuba' | 'can_export_odoo' | 'is_admin'
const PERMISSION_FLAG_KEYS: PermissionFlagKey[] = ['can_view_abc', 'can_view_xyz', 'can_view_cost', 'can_view_warehome', 'hide_nuba', 'can_export_odoo', 'is_admin']
type PermissionFlagMeta = { label: string; desc: string; group: 'analisis' | 'columnas' | 'admin'; invert?: boolean }
// group: agrupa los toggles en secciones del modal. invert=true → el switch ENCENDIDO
// significa "ocultar" (para que verde/prendido siempre lea como "puede ver más").
const PERMISSION_FLAG_META: Record<PermissionFlagKey, PermissionFlagMeta> = {
  can_view_abc:      { label: 'Clasificación ABC', desc: 'Chips y columna ABC (Global, Ventas, Margen)', group: 'analisis' },
  can_view_xyz:      { label: 'Clasificación XYZ', desc: 'Chip XYZ de variabilidad de demanda', group: 'analisis' },
  can_view_cost:     { label: 'Costo, Precio y Margen', desc: 'Columnas Costo, Precio de venta y Margen %', group: 'columnas' },
  can_view_warehome: { label: 'Sucursal Warehome', desc: 'Botón y columna de Warehome (Adaptia)', group: 'columnas' },
  hide_nuba:         { label: 'Ver grupo NUBA', desc: 'Botones NUBA y ∑ NUBA', group: 'columnas', invert: true },
  can_export_odoo:   { label: 'Exportar con datos Odoo', desc: 'Modal de exportación enriquecida', group: 'columnas' },
  is_admin:          { label: 'Administrador', desc: 'Puede editar los permisos de todos', group: 'admin' },
}
const PERMISSION_GROUP_META: Record<PermissionFlagMeta['group'], { title: string }> = {
  analisis: { title: 'Análisis' },
  columnas: { title: 'Columnas y grupos' },
  admin: { title: 'Administración' },
}
const PERMISSION_GROUP_ORDER: PermissionFlagMeta['group'][] = ['analisis', 'columnas', 'admin']
type AdminPermissionUser = {
  username: string
  warehouse_access: WarehouseAccessMode
} & Record<PermissionFlagKey, boolean>

const WAREHOUSE_COMPANY_FILTERS: WarehouseCompanyFilter[] = ['EXPANDIA', 'ATI', 'WAREHOME', 'COQUETA']
const SCOPED_WAREHOUSE_BASE_GROUPS: ScopedWarehouseBaseGroup[] = ['NUBA', 'ANDYS', ...WAREHOUSE_COMPANY_FILTERS]

const normalizeWarehouseAccess = (access?: string | null): WarehouseAccessMode =>
  access === 'ANDYS_ONLY' ? 'ANDYS_ONLY' : access === 'ANDYS_YY_SALAS_ONLY' ? 'ANDYS_YY_SALAS_ONLY' : 'ALL'

// Extrae los flags de permisos granulares de la respuesta del backend (login/verify_token/
// profile update todos devuelven el mismo shape vía public_user_permissions()).
const extractPermissionFlags = (data: any) => ({
  // ABC/XYZ arrancan encendidos si el backend no manda el campo (compat con perfiles viejos).
  canViewAbc: data?.can_view_abc === undefined ? true : !!data.can_view_abc,
  canViewXyz: data?.can_view_xyz === undefined ? true : !!data.can_view_xyz,
  canViewCost: !!data?.can_view_cost,
  canViewWarehome: !!data?.can_view_warehome,
  hideNuba: !!data?.hide_nuba,
  canExportOdoo: !!data?.can_export_odoo,
  isAdmin: !!data?.is_admin,
})

const getAllowedWarehouseColumnFiltersForAccess = (access: WarehouseAccessMode): WarehouseColumnFilter[] => {
  // Carlos usa un único scope de cinco salas. La vista consolidada se elige desde la fila
  // virtual VISTA GLOBAL del selector, conservando siempre visibles las cinco opciones.
  if (access === 'ANDYS_YY_SALAS_ONLY') {
    return ['ANDYS']
  }

  if (access === 'ANDYS_ONLY') {
    return ['ANDYS', 'TOTAL_ANDYS']
  }

  return ['All', 'TOTAL_ALL', 'NUBA', 'TOTAL_NUBA', 'EXPANDIA', 'ATI', 'ANDYS', 'TOTAL_ANDYS', 'WAREHOME', 'COQUETA']
}

const getAllowedWarehouseBaseGroupsForAccess = (access: WarehouseAccessMode): WarehouseBaseGroup[] => {
  if (access === 'ANDYS_ONLY' || access === 'ANDYS_YY_SALAS_ONLY') {
    return ['ANDYS']
  }

  return ['All', 'NUBA', 'ANDYS', ...WAREHOUSE_COMPANY_FILTERS]
}

const getDefaultWarehouseColumnFilterForAccess = (access: WarehouseAccessMode): WarehouseColumnFilter => {
  // Modo ultra-restringido (Carlos): un solo grupo posible (ANDYS/YY) → arranca YA
  // desmarcado del modo consolidado para listar las 5 salas individuales de una, sin
  // que el usuario tenga que tocar la pestaña ANDYS/YY primero.
  if (access === 'ANDYS_YY_SALAS_ONLY') return 'ANDYS'
  if (access === 'ANDYS_ONLY') return 'TOTAL_ANDYS'
  return 'TOTAL_ALL'
}

const createWarehouseAliasSet = (aliases: string[]) => new Set(aliases.map(alias => alias.toUpperCase()))

const COMPANY_WAREHOUSE_ALIASES: Record<WarehouseCompanyFilter, Set<string>> = {
  EXPANDIA: createWarehouseAliasSet([
    'ALMACEN SANTA CRUZ',
    'EACEN',
    'EALMV',
    'ENAME',
    'ENCNB',
    'ENMC',
    'ENMUL',
    'ENPM',
    'ENSMC',
    'ENVEL',
    'EXPANDIA ALMACEN CENTRAL LPZ',
    'EXPANDIA ALMACEN VELARDE',
    'EXPANDIA ALMACEN VELARDE SCZ',
    'EXPANDIA CENTRAL LA PAZ',
    'EXPANDIA NUBA COMERCIAL NORTE SCZ',
    'ENCNS'
  ]),
  ATI: createWarehouseAliasSet([
    'ACH',
    'ANDYS ACHUMANI',
    'ANDYS OBRAJES',
    'ANDYS SAN MIGUEL',
    'CEN',
    'FRUVE',
    'FRUVER',
    'GRANIPAN',
    'N06',
    'N21',
    'NCOR',
    'NPIN',
    'NPRA',
    'NSH',
    'NSUC',
    'NUBA SUCRE',
    'OBR',
    'PAN',
    'PISO3',
    'SM',
    'SOP',
    'YAM YAM POTOSI',
    'YAM YAM SOPOCACHI',
    'YYP',
    'YYS'
  ]),
  WAREHOME: createWarehouseAliasSet([
    'ADPT1',
    'ALMACEN ADAPTIA SAN MIGUEL',
    'ALMACEN ADAPTIA VELARDE',
    'CENTRAL ADAPTIA',
    'WAREHOME MONTENEGRO',
    'WAREHOME VELARDE',
    'WMO',
    'WVE'
  ]),
  COQUETA: createWarehouseAliasSet([
    'CCAP',
    'CTUM'
  ])
}

const getWarehouseNameUpper = (warehouse: any) => String(warehouse?.name || '').toUpperCase()
const getWarehouseCodeUpper = (warehouse: any) => String(warehouse?.code || '').toUpperCase()

const isNubaMegacenterWarehouse = (warehouse: any) => getWarehouseNameUpper(warehouse) === 'NUBA MEGACENTER'
const isCentralWarehouse = (warehouse: any) => getWarehouseNameUpper(warehouse) === 'ALMACEN CENTRAL'
const isPiso3Warehouse = (warehouse: any) => getWarehouseNameUpper(warehouse).includes('ALMACEN PISO 3')
const isSopocachiWarehouse = (warehouse: any) => {
  const name = getWarehouseNameUpper(warehouse)
  return name.includes('ALMACEN SOPOCACHI') || name.includes('NUBA SOPOCACHI')
}
const isVelardeWarehouse = (warehouse: any) => {
  const name = getWarehouseNameUpper(warehouse)
  return name.includes('VELARDE') || name.includes('ALMACEN VELARDE') || name === 'EALMV' || name === 'ENVEL'
}
const matchesWarehouseCompany = (warehouse: any, company: WarehouseCompanyFilter) => {
  const aliases = COMPANY_WAREHOUSE_ALIASES[company]
  if (!aliases) return false

  const name = getWarehouseNameUpper(warehouse)
  const code = getWarehouseCodeUpper(warehouse)
  return aliases.has(name) || aliases.has(code)
}

const isNubaWarehouse = (warehouse: any) => {
  const name = getWarehouseNameUpper(warehouse)
  return name.includes('NUBA') || name.includes('EXPANDIA') || matchesWarehouseCompany(warehouse, 'EXPANDIA')
}

const isAndysWarehouse = (warehouse: any) => {
  const name = getWarehouseNameUpper(warehouse)
  return name.includes('ANDY') || name.includes('YAM YAM')
}

const isAndysSanMiguelWarehouse = (warehouse: any) => {
  const name = getWarehouseNameUpper(warehouse)
  return isAndysWarehouse(warehouse) && name.includes('SAN MIGUEL')
}

const isInventarioObservadoWarehouse = (warehouse: any) =>
  getWarehouseNameUpper(warehouse).includes('INVENTARIO OBSERVADO')

const isStorageWarehouse = (warehouse: any) => (
  isCentralWarehouse(warehouse) || isPiso3Warehouse(warehouse) || isSopocachiWarehouse(warehouse) || isVelardeWarehouse(warehouse)
)

const getWarehouseBaseGroupFromColumnFilter = (filter: WarehouseColumnFilter): WarehouseBaseGroup => {
  if (filter === 'TOTAL_NUBA') return 'NUBA'
  if (filter === 'TOTAL_ANDYS') return 'ANDYS'
  if (filter === 'TOTAL_ALL') return 'All'
  return filter
}

const isConsolidatedWarehouseColumnFilter = (filter: WarehouseColumnFilter) => (
  filter === 'TOTAL_NUBA' || filter === 'TOTAL_ANDYS' || filter === 'TOTAL_ALL'
)

const isCompanyWarehouseColumnFilter = (filter: WarehouseColumnFilter): filter is WarehouseCompanyFilter =>
  WAREHOUSE_COMPANY_FILTERS.includes(filter as WarehouseCompanyFilter)

const matchesWarehouseBaseGroup = (warehouse: any, group: WarehouseBaseGroup) => {
  if (!warehouse || warehouse.id === null) return group === 'All'
  if (isNubaMegacenterWarehouse(warehouse)) return false

  if (group === 'All') return true
  if (group === 'NUBA') return isNubaWarehouse(warehouse)
  if (group === 'ANDYS') return isAndysWarehouse(warehouse)
  return matchesWarehouseCompany(warehouse, group)
}

const isObservadoWarehouse = (warehouse: any) => getWarehouseNameUpper(warehouse).includes('OBSERVADO')

const matchesWarehouseColumnScope = (warehouse: any, filter: WarehouseColumnFilter) => {
  if (!warehouse || warehouse.id === null) return false
  if (isNubaMegacenterWarehouse(warehouse)) return false
  if (isObservadoWarehouse(warehouse)) return false

  const group = getWarehouseBaseGroupFromColumnFilter(filter)
  if (group === 'All') {
    return isNubaWarehouse(warehouse) || isAndysWarehouse(warehouse) || isStorageWarehouse(warehouse)
  }
  if (group === 'NUBA') {
    return isNubaWarehouse(warehouse) || isCentralWarehouse(warehouse) || isSopocachiWarehouse(warehouse)
  }
  if (group === 'ANDYS') {
    return isAndysWarehouse(warehouse) || isCentralWarehouse(warehouse) || isPiso3Warehouse(warehouse)
  }
  return matchesWarehouseCompany(warehouse, group)
}

const WAREHOME_VIRTUAL_DEFS = [
  {
    id: 'vwh_central_adaptia',
    name: 'CENTRAL ADAPTIA',
    code: 'CADP',
    _is_virtual: true,
    _member_aliases: new Set(['ADPT1', 'ALMACEN ADAPTIA SAN MIGUEL', 'ALMACEN ADAPTIA VELARDE', 'CENTRAL ADAPTIA', 'WAREHOME MONTENEGRO', 'WAREHOME VELARDE', 'WMO', 'WVE']),
  },
  {
    id: 'vwh_montenegro',
    name: 'WAREHOME MONTENEGRO',
    code: 'WMO',
    _is_virtual: true,
    _member_aliases: new Set(['WAREHOME MONTENEGRO', 'WMO', 'ALMACEN ADAPTIA SAN MIGUEL', 'ADPT1']),
  },
  {
    id: 'vwh_velarde',
    name: 'WAREHOME VELARDE',
    code: 'WVE',
    _is_virtual: true,
    _member_aliases: new Set(['WAREHOME VELARDE', 'WVE', 'ALMACEN ADAPTIA VELARDE']),
  },
];

const buildWAREHOMEVirtualWarehouses = (allWarehouses: any[]) => {
  return WAREHOME_VIRTUAL_DEFS.map(def => {
    const constituentIds = allWarehouses
      .filter(w => def._member_aliases.has(getWarehouseNameUpper(w)) || def._member_aliases.has(getWarehouseCodeUpper(w)))
      .map(w => w.id)
      .filter((id): id is number => typeof id === 'number');
    return { ...def, _constituent_ids: constituentIds };
  });
};

const getWhStock = (p: any, wh: any): number => {
  if (wh._constituent_ids) {
    return wh._constituent_ids.reduce((s: number, id: number) => s + (p.stock_by_wh?.[id] || 0), 0);
  }
  return p.stock_by_wh?.[wh.id] || 0;
};

const getWhSales = (p: any, wh: any, periodDays: number): number => {
  if (wh._constituent_ids) {
    return wh._constituent_ids.reduce((s: number, id: number) => {
      const wid = String(id);
      return s + (periodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0)
        : periodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0)
        : (p.sales_by_wh?.[id] || 0));
    }, 0);
  }
  const wid = String(wh.id);
  return periodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0)
    : periodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0)
    : (p.sales_by_wh?.[wh.id] || 0);
};

// ABC sigue la ventana de ventas seleccionada (30/90/180). Default 30d.
const getAbcGlobal = (p: any, periodDays: number): string => {
  if (!p) return '';
  return periodDays === 90 ? (p.abc_category_90d || '')
    : periodDays === 180 ? (p.abc_category_180d || '')
    : (p.abc_category || '');
};

const getAbcWh = (p: any, whId: any, periodDays: number): string => {
  const e = p?.abc_by_wh?.[String(whId)];
  if (!e) return '';
  return periodDays === 90 ? (e.category_90d || '')
    : periodDays === 180 ? (e.category_180d || '')
    : (e.category || '');
};

// Mín/Máx/Stock de Seguridad CALCULADO (ATI-PA-INV-003) para una sala puntual — separado
// del Mín/Máx nativo de Odoo (p.orderpoints_by_wh). Usa el ABC por-sala si existe (si no,
// el ABC global) y el XYZ global del producto, igual que la pestaña "Calc. Min/Max".
const getCalcMinMaxWh = (p: any, wid: string): MinMaxResult | null => {
  const monthlySales: number[] | undefined = p?.xyz_wh?.[wid];
  if (!Array.isArray(monthlySales) || !monthlySales.some((v: number) => v > 0)) return null;
  const abcClass = p?.abc_by_wh?.[wid]?.category || p?.abc_category || 'C';
  const xyzClass = p?.xyz_360d || 'X';
  const out = calculateMinMax({
    monthlySales, abcClass, xyzClass,
    uomPackage: p?.uom_package || 0,
    defaultCode: p?.default_code || '',
  });
  return out.reference;
};

// ABC por VALOR desde POS, period-aware: Ventas $ (subtotal) y Margen.
const getAbcVentas = (p: any, periodDays: number): string => {
  if (!p) return '';
  return periodDays === 90 ? (p.abc_ventas_90d || '')
    : periodDays === 180 ? (p.abc_ventas_180d || '')
    : (p.abc_ventas || '');
};

const getAbcMargen = (p: any, periodDays: number): string => {
  if (!p) return '';
  return periodDays === 90 ? (p.abc_margen_90d || '')
    : periodDays === 180 ? (p.abc_margen_180d || '')
    : (p.abc_margen || '');
};

// XYZ variación (CV de CANTIDAD, método Excel: STDEV.P poblacional / promedio).
// El XYZ del Excel es ANUAL (12 meses), independiente de la ventana de ventas 30/90/180
// (esa ventana solo aplica a ABC/ventas/cobertura). Usa xyz_360d = valor exacto del Excel;
// cae a 180d/90d solo si el cache es viejo y no trae 360d.
const getXyz = (p: any, _periodDays?: number): string => {
  if (!p) return '';
  return p.xyz_360d || p.xyz_180d || p.xyz_90d || '';
};

// Opciones del selector de chips ABC (celda de producto). key debe coincidir con visibleAbc.
const ABC_CHIP_OPTS = [
  { key: 'global', label: 'Global', color: 'text-amber-400', box: 'bg-amber-500 border-amber-400' },
  { key: 'filtro', label: 'Filtro Salas', color: 'text-indigo-300', box: 'bg-indigo-500 border-indigo-400' },
  { key: 'ventas', label: 'Ventas $', color: 'text-emerald-400', box: 'bg-emerald-500 border-emerald-400' },
  { key: 'margen', label: 'Margen', color: 'text-orange-400', box: 'bg-orange-500 border-orange-400' },
  { key: 'xyz', label: 'XYZ', color: 'text-violet-300', box: 'bg-violet-500 border-violet-400' },
] as const

// Regla display ABC: vacío + stock>0 = 'D' (sin ventas pero con stock, misma prioridad
// que la peor categoría real), vacío + stock=0 = '-'.
const displayAbc = (cat: string, stock: number): string => {
  if (cat) return cat;
  return (stock || 0) > 0 ? 'D' : '-';
};

const getDisplayedWarehouseStock = (p: any, wh: any, warehouses: any[]) => {
  const whName = getWarehouseNameUpper(wh)
  const isVirtual = !!wh?._is_virtual
  const isSanMiguelCol = !isVirtual && whName.includes('MIGUEL')
  const piso3Wh = isSanMiguelCol ? warehouses.find((warehouse: any) => isPiso3Warehouse(warehouse)) : null
  const piso3Stock = piso3Wh ? (p.stock_by_wh?.[piso3Wh.id] || 0) : 0
  return getWhStock(p, wh) + (isVirtual ? 0 : piso3Stock)
}

const getConsolidatedStockForFilter = (
  p: any,
  warehouses: any[],
  filter: 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL'
) => {
  const consolidatedWhs = getConsolidatedScopeWarehouses(warehouses, filter)

  if (filter !== 'TOTAL_ANDYS') {
    return consolidatedWhs.reduce((sum: number, wh: any) => sum + (p.stock_by_wh?.[wh.id] || 0), 0)
  }

  return consolidatedWhs.reduce((sum: number, wh: any) => {
    if (isPiso3Warehouse(wh) || isInventarioObservadoWarehouse(wh)) {
      return sum
    }
    return sum + getDisplayedWarehouseStock(p, wh, warehouses)
  }, 0)
}

// El código en Odoo del almacén "Expandia NUBA PLAZA 21 MALL" (id 51) está mal cargado
// como "ENPM" (debería ser "ENMP"). Se corrige solo la sigla mostrada en el export de
// Stock Pro; el código real "ENPM" se mantiene intacto para el resto de la lógica
// (COMPANY_WAREHOUSE_ALIASES, matching, etc).
const WAREHOUSE_EXPORT_LABEL_OVERRIDES: Record<string, string> = { 'ENPM': 'ENMP' }
const getWarehouseExportLabel = (warehouse: any, fallback = 'Destino') => {
  if (!warehouse) return fallback
  if (warehouse._is_virtual) return String(warehouse.name || fallback).trim() || fallback
  const code = String(warehouse.code || '').trim()
  if (code) {
    const codeUpper = code.toUpperCase()
    return WAREHOUSE_EXPORT_LABEL_OVERRIDES[codeUpper] || codeUpper
  }
  return String(warehouse.name || fallback).trim() || fallback
}

// Los 4 almacenes centrales/feeders (CEN, SOP, EACEN, EALMV) deben quedar como un solo
// bloque contiguo de columnas en el export "Exportar datos Odoo" (hoy CEN sale primero,
// EALMV segundo, y SOP/EACEN terminan sueltas al final). Solo reordena columnas cuyo
// nombre empieza con "<código> - " (Stock, ABC, Mínimo, etc.) — no toca el resto de la fila
// ni el orden de columnas en pantalla (visibleWarehouses no se modifica).
const CENTRAL_WAREHOUSE_EXPORT_LABELS = ['CEN', 'SOP', 'EACEN', 'EALMV']
const groupCentralWarehouseExportColumns = (row: Record<string, any>): Record<string, any> => {
  const keys = Object.keys(row)
  const labelOf = (key: string) => CENTRAL_WAREHOUSE_EXPORT_LABELS.find(l => key.startsWith(`${l} - `)) || null
  const firstCenIdx = keys.findIndex(k => labelOf(k) === 'CEN')
  if (firstCenIdx === -1) return row // esta fila no tiene columna de CEN: nada que reagrupar

  const grouped: Record<string, string[]> = { CEN: [], SOP: [], EACEN: [], EALMV: [] }
  const rest: string[] = []
  keys.forEach((key) => {
    const label = labelOf(key)
    if (label) grouped[label].push(key)
    else rest.push(key)
  })

  // Punto de inserción: cuántas columnas "no centrales" había antes de la primera de CEN.
  const insertAt = keys.slice(0, firstCenIdx).filter(k => !labelOf(k)).length
  const orderedKeys = [
    ...rest.slice(0, insertAt),
    ...CENTRAL_WAREHOUSE_EXPORT_LABELS.flatMap(l => grouped[l]),
    ...rest.slice(insertAt),
  ]

  const out: Record<string, any> = {}
  for (const k of orderedKeys) out[k] = row[k]
  return out
}

const getCoverageDays = (stock: number, sales: number, periodDays: number) => {
  if (sales <= 0) return null
  return Math.round((stock * periodDays) / sales)
}

const getVisibleRoundedStock = (stock: number) => {
  const numericStock = Number(stock) || 0
  return Math.max(0, Math.round(numericStock))
}

const getCoverageDaysFromVisibleStock = (stock: number, sales: number, periodDays: number) => {
  const visibleStock = getVisibleRoundedStock(stock)
  if (sales <= 0) return null
  if (visibleStock <= 0) return 0
  return Math.round((visibleStock * periodDays) / sales)
}

const getConsolidatedScopeWarehouses = (warehouses: any[], filter: 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL') => {
  const baseGroup = getWarehouseBaseGroupFromColumnFilter(filter)
  return warehouses.filter((warehouse) => {
    if (!matchesWarehouseColumnScope(warehouse, baseGroup)) return false
    if (filter === 'TOTAL_ANDYS') {
      const shouldExcludeAsStorage =
        (isPiso3Warehouse(warehouse) && !isAndysSanMiguelWarehouse(warehouse)) ||
        isInventarioObservadoWarehouse(warehouse)
      if (shouldExcludeAsStorage) return false
    }
    return true
  })
}

// Salas de venta reales para el ranking ABC/XYZ consolidado. getConsolidatedScopeWarehouses
// incluye Almacén Central (y Sopocachi/Velarde) porque para STOCK/COV total sí cuenta como
// inventario disponible del grupo -- pero esas bodegas sirven a TODAS las unidades de negocio,
// no solo a la seleccionada, y su rotación (mayoreo/redistribución entre salas) no es demanda
// real de las salas del grupo. Caso reportado: "DELINEADOR LIQUIDO USHAS PLUMON" salía 'A' en
// Andys por 24 unidades despachadas desde Almacén Central (compartido con NUBA) contra 1 sola
// unidad vendida en una sala Andys real -- excluir esas bodegas del ranking es lo que corrige eso.
const getAbcRankingWarehouses = (
  warehouses: any[],
  filter: 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL'
) => getConsolidatedScopeWarehouses(warehouses, filter).filter((wh: any) =>
  !isCentralWarehouse(wh) && !isSopocachiWarehouse(wh) && !isVelardeWarehouse(wh)
)

// ABC consolidado por grupo (TOTAL_ANDYS / TOTAL_NUBA): replica calculate_abc_segments del backend
// pero RANQUEA sobre las ventas sumadas SOLO de las salas del grupo (no de toda la empresa).
// Sin esto, "ABC T" usaba el ABC global (p.abc_category, todas las salas) mientras VTA T / COV T
// se calculan sobre el grupo → un producto C en las salas Andys salía D en el total. Pareto idéntico
// al backend: <=70% A | <=85% B | <=95% C | <=100% D. Sin ventas → '' (lo resuelve displayAbc).
const buildConsolidatedAbcMap = (
  products: any[],
  warehouses: any[],
  filter: 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL',
  salesPeriodDays: number
): Record<string, string> => {
  const wids = getAbcRankingWarehouses(warehouses, filter).map((w: any) => String(w.id))
  return buildAbcMapFromWids(products, wids, salesPeriodDays)
}

// Pareto ABC sobre un conjunto explícito de salas (wids). Mismo algoritmo + guardia
// anti-outlier que buildConsolidatedAbcMap, pero rankea SOLO sobre las salas dadas.
// Lo usa "ABC Filtro": ranking del ABC de las salas seleccionadas en el selector de
// sucursal actual (columnas marcadas + sucursal actual).
const buildAbcMapFromWids = (
  products: any[],
  widsRaw: string[],
  salesPeriodDays: number
): Record<string, string> => {
  const wids = Array.from(new Set(widsRaw.map((w) => String(w))))
  const active = products
    .map((p: any) => {
      let val = 0
      for (const wid of wids) {
        val += salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0)
          : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0)
          : (p.sales_by_wh?.[wid] || 0)
      }
      return { id: String(p.id), val }
    })
    .filter((x) => x.val > 0.000001)
    .sort((a, b) => b.val - a.val)

  // Guardia anti-outlier: un error de captura en Odoo (p.ej. 4M unidades en una sala)
  // domina el total y manda TODO el grupo a 'D'. Si un producto supera el 25% de las
  // ventas del grupo, lo winsorizamos al valor del siguiente (sigue siendo top => A)
  // y recalculamos, hasta que nadie domine. No afecta concentraciones legítimas (<25%).
  const DOMINANCE = 0.25
  for (let iter = 0; iter < 5 && active.length >= 2; iter++) {
    const t = active.reduce((s, x) => s + x.val, 0)
    if (t <= 0) break
    const j = active.findIndex((x) => x.val / t <= DOMINANCE)
    if (j <= 0) break // j===0: el #1 ya está bajo el umbral, no hay dominador
    for (let k = 0; k < j; k++) active[k].val = active[j].val
  }

  const total = active.reduce((s, x) => s + x.val, 0)
  const map: Record<string, string> = {}
  if (total <= 0) return map
  let cum = 0
  for (const { id, val } of active) {
    cum += val
    const pct = (cum / total) * 100
    map[id] = pct <= 70 ? 'A' : pct <= 85 ? 'B' : pct <= 95 ? 'C' : 'D'
  }
  return map
}

// XYZ sobre un conjunto explícito de salas (wids): replica _xyz_letter del backend (método Excel).
// Suma la CANTIDAD por mes (bucket) SOLO de las salas dadas; ignora los meses sin venta y
// calcula CV = STDEV.P (poblacional, ÷n) / promedio sobre los meses con venta.
// X<=0.25 · Y<=0.6 · Z. Ventana ANUAL = 12 meses (igual que la hoja `xyz` del Excel).
// Devuelve {pid: 'X'|'Y'|'Z'|''}.
const _xyzLetterFromVals = (vals: number[]): string => {
  const active = vals.filter((x) => x > 0)
  const n = active.length
  if (n < 1) return ''   // solo en blanco si CERO meses con venta (un solo mes -> CV 0 -> X)
  const mean = active.reduce((s, x) => s + x, 0) / n
  if (mean <= 0) return ''
  const variance = active.reduce((s, x) => s + (x - mean) * (x - mean), 0) / n
  const cv = Math.sqrt(variance) / mean
  return cv <= 0.25 ? 'X' : cv <= 0.6 ? 'Y' : 'Z'
}

const buildXyzMapFromWids = (
  products: any[],
  widsRaw: string[],
  salesPeriodDays: number
): Record<string, string> => {
  const wids = Array.from(new Set(widsRaw.map((w) => String(w))))
  const months = 12   // XYZ anual (método Excel), independiente de la ventana de ventas 30/90/180
  void salesPeriodDays
  const map: Record<string, string> = {}
  for (const p of products) {
    const wh = p.xyz_wh as Record<string, number[]> | undefined
    if (!wh) continue
    const buckets = new Array(months).fill(0)
    for (const wid of wids) {
      const arr = wh[wid]
      if (!arr) continue
      for (let i = 0; i < months; i++) buckets[i] += arr[i] || 0
    }
    map[String(p.id)] = _xyzLetterFromVals(buckets)
  }
  return map
}

// Productos archivados en Odoo (active=False) se mantienen en el cache (para poder revelarlos
// con el switch "Ver archivados") pero se excluyen por defecto de TODO: grid de productos,
// coberturas, traspasos y exports — todos derivan del array `products` filtrado acá.
function filterArchived(list: any[], showArchived: boolean): any[] {
  return showArchived ? list : list.filter((p: any) => p.active !== false)
}

// Rango personalizado: reescribe las ventas de cada producto con las del rango
// [date_from, date_to] (mapa pid->whid->qty) y RECALCULA el ABC global y por-sala
// con Pareto sobre esas ventas. Como todas las ventanas (30/90/180) quedan iguales al
// rango, todo el grid (VTA/COV/ABC/ABC F) lee el rango sin tocar el resto del código.
// El nº de días del rango entra como salesPeriodDays => la cobertura usa el divisor correcto.
function buildCustomRangeProducts(
  base: any[],
  salesByWh: Record<string, Record<string, number>>,
  days: number,
  warehouses: any[],
  scopeWids?: string[],
  scopeProductIds?: Set<string> | null
): any[] {
  // Recalcular ABC por-sala solo para las salas visibles (scopeWids) — recorrer las ~40
  // salas cuando solo se muestran ~8 era gran parte del costo en cliente.
  const allWids = (scopeWids && scopeWids.length)
    ? Array.from(new Set(scopeWids.map(String)))
    : warehouses.filter((w: any) => w.id != null).map((w: any) => String(w.id))
  // scopeProductIds = ids que realmente se consultaron a /api/sales_by_range. Un producto
  // ausente de ese set NO fue consultado — se deja intacto (conserva su venta/ABC original)
  // en vez de asumir venta=0, para no vaciar productos fuera de una vista filtrada/parcial.
  const inScope = (pid: string) => !scopeProductIds || scopeProductIds.has(pid)
  const transformed = base.map((p: any) => {
    const pid = String(p.id)
    if (!inScope(pid)) return p
    const sb = salesByWh[pid] || {}
    const tot = Object.values(sb).reduce((s: number, v: any) => s + (Number(v) || 0), 0)
    return {
      ...p,
      sales_by_wh: sb, sales_by_wh_90d: sb, sales_by_wh_180d: sb,
      sales_30d: tot, sales_90d: tot, sales_180d: tot,
      currentSales: tot,
    }
  })
  // ABC global: Pareto sobre la venta total (todas las salas), solo de los productos en-scope
  // — mezclar ventas del rango con ventas del período default distorsionaría los umbrales.
  const rankingSet = scopeProductIds ? transformed.filter((p: any) => inScope(String(p.id))) : transformed
  const globalAbc = buildAbcMapFromWids(rankingSet, allWids, days)
  const perWh: Record<string, Record<string, string>> = {}
  for (const wid of allWids) perWh[wid] = buildAbcMapFromWids(rankingSet, [wid], days)
  transformed.forEach((p: any) => {
    const pid = String(p.id)
    if (!inScope(pid)) return
    const g = globalAbc[pid] || ''
    p.abc_category = g; p.abc_category_90d = g; p.abc_category_180d = g
    const byWh: Record<string, any> = {}
    for (const wid of allWids) {
      const c = perWh[wid][pid] || ''
      byWh[wid] = { category: c, category_90d: c, category_180d: c }
    }
    p.abc_by_wh = byWh
  })
  return transformed
}

const COVERAGE_FILTER_OPTIONS = ['0-7', '7-14', '14-30', '>30', '>60', '>90', '>120', '>180'] as const
type CoverageFilterOption = typeof COVERAGE_FILTER_OPTIONS[number]

const LEGACY_COVERAGE_FILTER_MAP: Record<string, CoverageFilterOption> = {
  '0-1': '0-7',
  '2-5': '0-7',
  '5-7': '0-7',
  '8-10': '7-14',
  '11-15': '14-30',
  '16-20': '14-30',
  '21-30': '14-30',
  '+30': '>30',
}

function normalizeCoverageFilter(value: string): CoverageFilterOption | null {
  if ((COVERAGE_FILTER_OPTIONS as readonly string[]).includes(value)) {
    return value as CoverageFilterOption
  }
  return LEGACY_COVERAGE_FILTER_MAP[value] || null
}

function loadCoverageFilter(key: string): CoverageFilterOption[] {
  const saved = localStorage.getItem(key)
  if (!saved || saved === 'All') return []

  try {
    const parsed = JSON.parse(saved)
    if (Array.isArray(parsed)) {
      return Array.from(new Set(parsed
        .map((value) => normalizeCoverageFilter(String(value)))
        .filter((value): value is CoverageFilterOption => value !== null)))
    }
  } catch {
    // Fall through to legacy string parsing.
  }

  const normalized = normalizeCoverageFilter(saved)
  return normalized ? [normalized] : []
}

function loadMultiFilter(key: string): string[] {
  const saved = localStorage.getItem(key)
  if (!saved || saved === 'All') return []

  try {
    const parsed = JSON.parse(saved)
    if (Array.isArray(parsed)) {
      return Array.from(new Set(parsed.map((value) => String(value)).filter(Boolean)))
    }
  } catch {
    // Fall back to the legacy single-string value.
  }

  return [saved]
}

function saveMultiFilter(key: string, values: any[]) {
  localStorage.setItem(key, JSON.stringify(values));
}

function matchesCoverageOption(coverage: number, option: CoverageFilterOption): boolean {
  switch (option) {
    case '0-7':
      return coverage >= 0 && coverage <= 7
    case '7-14':
      return coverage > 7 && coverage <= 14
    case '14-30':
      return coverage > 14 && coverage <= 30
    case '>30':
      return coverage > 30
    case '>60':
      return coverage > 60
    case '>90':
      return coverage > 90
    case '>120':
      return coverage > 120
    case '>180':
      return coverage > 180
    default:
      return false
  }
}

function getMultiFilterLabel(values: string[]): string {
  if (values.length === 0) return 'Todos'
  if (values.length <= 2) return values.join(', ')
  return `${values.length} seleccionados`
}

// --- Interfaces ---
interface PendingOrder {
  qty: number
  date: string
  date_order?: string
  warehouse_id?: number | null
  ref?: string
  partner_id?: number | null
  supplier?: string
  state?: string
  create_date?: string
  order_name?: string
  company_name?: string
  date_planned?: string
}



interface Product {
  id: number
  barcode: string
  default_code?: string
  name: string
  currentStock: number
  total_stock?: number
  location_id?: number
  provider: string
  origen?: string
  provider_abc?: string
  last_inventory_date?: string
  // Metrics
  abc_category?: string
  abc_category_90d?: string
  abc_category_180d?: string
  abc_ventas?: string
  abc_ventas_90d?: string
  abc_ventas_180d?: string
  abc_margen?: string
  abc_margen_90d?: string
  abc_margen_180d?: string
  xyz_90d?: string
  xyz_180d?: string
  xyz_360d?: string   // 12 meses = valor exacto de la hoja `xyz` del Excel
  xyz_wh?: Record<string, number[]>
  abc_details?: string
  abc_integrity?: string
  total_sales?: number
  currentSales?: number
  currentSalesGlobal?: number
  currentRevenue?: number
  coverage: number
  coverage_global?: number
  currentStatus: "Normal" | "Deficiente" | "Sin Stock"
  currentPending: number
  total_pending?: number
  pending_orders?: PendingOrder[]
  filteredPendingOrders?: PendingOrder[]
  abc_by_wh?: Record<string, {
    category: string
    category_90d?: string
    category_180d?: string
    rotation: string
    revenue: string
    val_rot: number
    val_rev: number
  }>
  stock_by_wh?: Record<string, number>
  raw_stock_by_wh?: Record<string, number>
  pending_by_wh?: Record<string, number>
  transit_in_by_wh?: Record<string, number>
  last_rule_run_by_wh?: Record<string, string>
  sales_by_wh?: Record<string, number>
  sales_90d?: number
  sales_by_wh_90d?: Record<string, number>
  sales_120d?: number
  sales_by_wh_120d?: Record<string, number>
  sales_180d?: number
  sales_by_wh_180d?: Record<string, number>
  orderpoints_by_wh?: Record<string, {
    min: number
    max: number
    multiple?: number | null
    route?: string
    group?: string
  }>
  active?: boolean
  type_name?: string
  brand_name?: string
  category_name?: string
  tags?: string[]
  cost_price?: number
  sale_price?: number
  sale_price_by_wh?: Record<string, number>
  list_price?: number
  prev_list_price?: number
  price_update_date?: string
  revenue_30d?: number
  revenue_90d?: number
  revenue_180d?: number
  revenue_by_wh?: Record<string, number>
  revenue_by_wh_90d?: Record<string, number>
  revenue_by_wh_180d?: Record<string, number>
}

interface TransferOrder {
  id: string;
  items: {
    product: any;
    qty: number;
  }[];
  fromName: string;
  toName: string;
  fromId: number;
  toId: number;
  timestamp: string;
  status: 'pending' | 'received';
}

interface ABCSummary {
  rotation: Record<string, number>
  revenue: Record<string, number>
  margin: Record<string, number>
}

// --- Components ---

// --- Filter Dropdown Component ---
const filterVariants = {
  orange: {
    btnActive: 'bg-orange-600 border-orange-500 text-white shadow-orange-500/20',
    iconInactive: 'text-orange-400',
    optionActive: 'text-orange-400 bg-orange-500/10',
  },
  emerald: {
    btnActive: 'bg-emerald-600 border-emerald-500 text-white shadow-emerald-500/20',
    iconInactive: 'text-emerald-400',
    optionActive: 'text-emerald-400 bg-emerald-500/10',
  },
  indigo: {
    btnActive: 'bg-indigo-600 border-indigo-500 text-white shadow-indigo-500/20',
    iconInactive: 'text-indigo-400',
    optionActive: 'text-indigo-400 bg-indigo-500/10',
  },
  amber: {
    btnActive: 'bg-amber-600 border-amber-500 text-white shadow-amber-500/20',
    iconInactive: 'text-amber-400',
    optionActive: 'text-amber-400 bg-amber-500/10',
  },
  cyan: {
    btnActive: 'bg-cyan-600 border-cyan-500 text-white shadow-cyan-500/20',
    iconInactive: 'text-cyan-400',
    optionActive: 'text-cyan-400 bg-cyan-500/10',
  }
}

// --- Components ---

const ProfileModal = ({ isOpen, onClose, username, avatar, onUpdate }: any) => {
  const [currentPassword, setCurrentPassword] = useState('')
  const [newPassword, setNewPassword] = useState('')
  const [confirmPassword, setConfirmPassword] = useState('')
  const [newDisplayName, setNewDisplayName] = useState(username)
  const [newAvatar, setNewAvatar] = useState(avatar || '')
  const [loading, setLoading] = useState(false)
  const [message, setMessage] = useState({ type: '', text: '' })

  // Reset state when opening
  useEffect(() => {
    if (isOpen) {
      setNewDisplayName(username)
      setNewAvatar(avatar || '')
      setCurrentPassword('')
      setNewPassword('')
      setConfirmPassword('')
      setMessage({ type: '', text: '' })
    }
  }, [isOpen, username, avatar])

  if (!isOpen) return null

  const handleUpdate = async (e: React.FormEvent) => {
    e.preventDefault()

    setLoading(true)
    setMessage({ type: '', text: '' })

    try {
      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token')
      const payload: any = { token }

      // Username change
      if (newDisplayName !== username) {
        payload.new_username = newDisplayName
      }

      // Password change
      if (newPassword) {
        if (newPassword !== confirmPassword) {
          setMessage({ type: 'error', text: 'Las contraseñas no coinciden' })
          setLoading(false)
          return
        }
        if (!currentPassword) {
          setMessage({ type: 'error', text: 'Debes ingresar la contraseña actual' })
          setLoading(false)
          return
        }
        payload.current_password = currentPassword
        payload.new_password = newPassword
      }

      // Avatar change
      if (newAvatar !== avatar) {
        payload.avatar = newAvatar
      }

      // Check if anything changed
      if (!payload.new_password && !payload.avatar && !payload.new_username) {
        onClose()
        return
      }

      const res = await fetch('/api/profile/update', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      })

      const data = await res.json()
      if (data.status === 'success') {
        setMessage({ type: 'success', text: 'Perfil actualizado correctamente' })

        // Update local storage if token or user changed
        if (data.token) {
          if (localStorage.getItem('stock_token')) {
            localStorage.setItem('stock_token', data.token)
            localStorage.setItem('stock_user', data.user)
          } else {
            sessionStorage.setItem('stock_token', data.token)
            sessionStorage.setItem('stock_user', data.user)
          }
        }

        onUpdate({ username: data.user, avatar: data.avatar })
        setTimeout(onClose, 1500)
      } else {
        setMessage({ type: 'error', text: data.message || 'Error al actualizar' })
      }
    } catch (err) {
      setMessage({ type: 'error', text: 'Error de conexión' })
    } finally {
      setLoading(false)
    }
  }

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (file) {
      const reader = new FileReader()
      reader.onloadend = () => {
        setNewAvatar(reader.result as string)
      }
      reader.readAsDataURL(file)
    }
  }

  return (
    <div className="fixed inset-0 z-[100] flex items-center justify-center p-4">
      <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }} onClick={onClose} className="absolute inset-0 bg-slate-950/80 backdrop-blur-md" />
      <motion.div
        initial={{ opacity: 0, scale: 0.95 }}
        animate={{ opacity: 1, scale: 1 }}
        transition={{ duration: 0.2, ease: "easeOut" }}
        className="relative bg-slate-900 border border-slate-800 w-full max-w-md rounded-3xl overflow-hidden shadow-2xl"
      >
        <div className="p-6 border-b border-slate-800 flex justify-between items-center">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-indigo-500/10 rounded-xl text-indigo-400">
              <User size={20} />
            </div>
            <h2 className="text-xl font-black text-white uppercase tracking-tight">Mi Perfil</h2>
          </div>
          <button onClick={onClose} className="p-2 hover:bg-slate-800 rounded-xl transition-colors text-slate-500"><X size={20} /></button>
        </div>

        <form onSubmit={handleUpdate} className="p-6 space-y-6">
          {/* Avatar Section */}
          <div className="flex flex-col items-center gap-4">
            <div className="relative group">
              <div className="w-24 h-24 rounded-3xl bg-slate-800 border-2 border-slate-700 overflow-hidden shadow-xl">
                {newAvatar ? (
                  <img src={newAvatar} alt="Profile" className="w-full h-full object-cover" />
                ) : (
                  <div className="w-full h-full flex items-center justify-center text-slate-600">
                    <User size={40} />
                  </div>
                )}
              </div>
              <label className="absolute -bottom-2 -right-2 p-2 bg-indigo-600 hover:bg-indigo-500 text-white rounded-xl cursor-pointer shadow-lg transition-all active:scale-95 group-hover:scale-110">
                <Camera size={16} />
                <input type="file" className="hidden" accept="image/*" onChange={handleFileChange} />
              </label>
            </div>
            <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest text-center">Toca la cámara para cambiar foto</p>
          </div>

          {/* User Info Section */}
          <div className="space-y-4">
            <div className="flex items-center gap-2 text-slate-400">
              <User size={14} />
              <span className="text-[10px] font-black uppercase tracking-widest">Información de Usuario</span>
            </div>
            <input
              type="text"
              placeholder="Nombre de Usuario"
              className="w-full bg-slate-800/50 border border-slate-700/50 rounded-2xl px-4 py-3 text-sm focus:border-indigo-500/50 transition-all outline-none text-white font-bold"
              value={newDisplayName}
              onChange={e => setNewDisplayName(e.target.value)}
            />
          </div>

          {/* Password Section */}
          <div className="space-y-4">
            <div className="flex items-center gap-2 text-slate-400">
              <Key size={14} />
              <span className="text-[10px] font-black uppercase tracking-widest">Cambiar Contraseña</span>
            </div>

            <div className="space-y-3">
              <input
                type="password"
                placeholder="Contraseña Actual"
                className="w-full bg-slate-800/50 border border-slate-700/50 rounded-2xl px-4 py-3 text-sm focus:border-indigo-500/50 transition-all outline-none"
                value={currentPassword}
                onChange={e => setCurrentPassword(e.target.value)}
              />
              <div className="grid grid-cols-2 gap-3">
                <input
                  type="password"
                  placeholder="Nueva"
                  className="w-full bg-slate-800/50 border border-slate-700/50 rounded-2xl px-4 py-3 text-sm focus:border-indigo-500/50 transition-all outline-none"
                  value={newPassword}
                  onChange={e => setNewPassword(e.target.value)}
                />
                <input
                  type="password"
                  placeholder="Confirmar"
                  className="w-full bg-slate-800/50 border border-slate-700/50 rounded-2xl px-4 py-3 text-sm focus:border-indigo-500/50 transition-all outline-none"
                  value={confirmPassword}
                  onChange={e => setConfirmPassword(e.target.value)}
                />
              </div>
            </div>
          </div>

          {message.text && (
            <div className={`p-4 rounded-2xl text-xs font-bold uppercase tracking-wider text-center ${message.type === 'success' ? 'bg-emerald-500/10 text-emerald-400' : 'bg-rose-500/10 text-rose-400'}`}>
              {message.text}
            </div>
          )}

          <button
            type="submit"
            disabled={loading}
            className="w-full bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white font-black uppercase tracking-widest py-4 rounded-2xl transition-all shadow-lg shadow-indigo-500/20 flex items-center justify-center gap-2"
          >
            {loading ? <RefreshCw size={18} className="animate-spin" /> : <Save size={18} />}
            {loading ? 'Guardando...' : 'Guardar Cambios'}
          </button>
        </form>
      </motion.div>
    </div>
  )
}

// Modal de export enriquecido con datos de Odoo (solo Annett / Pedro / DiegoU)
const CATEGORY_LEVELS = [1, 2, 3, 4]

const OdooExportModal = ({ isOpen, onClose, onExportNormal, onExportOdoo, loading, error, warehouses }: {
  isOpen: boolean
  onClose: () => void
  onExportNormal: () => void
  onExportOdoo: (dateFrom: string, dateTo: string, transitFrom: string, transitTo: string, levels: number[], warehouseIds: number[]) => void
  loading: boolean
  error: string
  warehouses: any[]  // ya filtrados por el "MOSTRAR" activo (visibleWarehouses) — no el listado completo
}) => {
  const today = new Date().toISOString().split('T')[0]
  const monthAgo = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000).toISOString().split('T')[0]
  const [mode, setMode] = useState<'normal' | 'odoo'>('odoo')
  const [dateFrom, setDateFrom] = useState(monthAgo)
  const [dateTo, setDateTo] = useState(today)
  const [transitFrom, setTransitFrom] = useState(monthAgo)
  const [transitTo, setTransitTo] = useState(today)
  const [levels, setLevels] = useState<number[]>([...CATEGORY_LEVELS])  // niveles del path de categoría → columnas
  const [whIds, setWhIds] = useState<number[]>([])  // almacenes a incluir (Mínimo/Máximo/Stock Seguridad)
  const [localError, setLocalError] = useState('')

  const realWarehouses = (warehouses || []).filter((w: any) => w.id != null && !w._is_virtual)

  useEffect(() => {
    if (isOpen) {
      setMode('odoo'); setDateFrom(monthAgo); setDateTo(today)
      setTransitFrom(monthAgo); setTransitTo(today)
      setLevels([...CATEGORY_LEVELS])
      setWhIds(realWarehouses.map((w: any) => w.id))
      setLocalError('')
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen])

  // Si el modal se abre antes de que `warehouses` termine de cargar (ej. justo tras login),
  // el default de arriba selecciona 0 almacenes. Completa el default apenas la lista esté
  // lista, pero solo si el usuario todavía no tocó nada (whIds sigue vacío) — así "Limpiar"
  // sigue funcionando normal.
  useEffect(() => {
    if (isOpen && whIds.length === 0 && realWarehouses.length > 0) {
      setWhIds(realWarehouses.map((w: any) => w.id))
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, realWarehouses.length])

  if (!isOpen) return null

  const toggleLevel = (n: number) =>
    setLevels(prev => prev.includes(n) ? prev.filter(k => k !== n) : [...prev, n].sort((a, b) => a - b))
  const allSelected = levels.length === CATEGORY_LEVELS.length

  const toggleWh = (id: number) =>
    setWhIds(prev => prev.includes(id) ? prev.filter(k => k !== id) : [...prev, id])
  const allWhSelected = realWarehouses.length > 0 && whIds.length === realWarehouses.length

  const handleConfirm = () => {
    setLocalError('')
    if (mode === 'normal') { onExportNormal(); return }
    if (!dateFrom) { setLocalError('Selecciona la fecha desde de pedidos.'); return }
    if (!dateTo) { setLocalError('Selecciona la fecha hasta de pedidos.'); return }
    if (dateFrom > dateTo) { setLocalError('Pedidos: la fecha desde no puede ser mayor a la fecha hasta.'); return }
    if (!transitFrom) { setLocalError('Selecciona la fecha desde de pedidos en tránsito.'); return }
    if (!transitTo) { setLocalError('Selecciona la fecha hasta de pedidos en tránsito.'); return }
    if (transitFrom > transitTo) { setLocalError('Tránsito: la fecha desde no puede ser mayor a la fecha hasta.'); return }
    if (levels.length === 0) { setLocalError('Selecciona al menos una categoría.'); return }
    if (whIds.length === 0) { setLocalError('Selecciona al menos un almacén.'); return }
    onExportOdoo(dateFrom, dateTo, transitFrom, transitTo, [...levels].sort((a, b) => a - b), [...whIds])
  }

  const shownError = error || localError

  return (
    <div translate="no" className="notranslate fixed inset-0 z-[100] flex items-center justify-center bg-black/60 backdrop-blur-sm p-4">
      <motion.div
        initial={{ opacity: 0, scale: 0.96 }} animate={{ opacity: 1, scale: 1 }}
        className="w-full max-w-lg bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl overflow-hidden"
      >
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-800">
          <div className="flex items-center gap-2 text-slate-100 font-bold">
            <FileSpreadsheet size={18} className="text-emerald-400" />
            <span>Exportar Excel</span>
          </div>
          <button onClick={onClose} disabled={loading} className="text-slate-400 hover:text-slate-200 disabled:opacity-40">
            <X size={18} />
          </button>
        </div>

        <div className="px-5 py-4 space-y-4">
          <p className="text-sm text-slate-300 font-semibold">¿Deseas incluir datos adicionales de Odoo en el Excel?</p>

          <div className="grid grid-cols-2 gap-3">
            <button
              onClick={() => setMode('normal')} disabled={loading}
              className={`px-3 py-3 rounded-xl text-xs font-bold border transition-colors ${mode === 'normal' ? 'bg-slate-700 border-slate-500 text-white' : 'bg-slate-800/50 border-slate-700 text-slate-300 hover:border-slate-500'}`}
            >Exportar normal</button>
            <button
              onClick={() => setMode('odoo')} disabled={loading}
              className={`px-3 py-3 rounded-xl text-xs font-bold border transition-colors ${mode === 'odoo' ? 'bg-emerald-600/20 border-emerald-500 text-emerald-300' : 'bg-slate-800/50 border-slate-700 text-slate-300 hover:border-slate-500'}`}
            >Exportar con datos Odoo</button>
          </div>

          {mode === 'odoo' && (
            <div className="space-y-4">
              <div>
                <p className="text-xs text-emerald-400 font-bold mb-2">Pedidos</p>
                <div className="grid grid-cols-2 gap-3">
                  <label className="text-xs text-slate-400 font-semibold flex flex-col gap-1">
                    <span className="flex items-center gap-1"><Calendar size={12} /> Fecha desde</span>
                    <input type="date" value={dateFrom} max={dateTo} onChange={e => setDateFrom(e.target.value)} disabled={loading}
                      className="bg-slate-800 border border-slate-700 rounded-lg px-2 py-2 text-slate-100 text-sm focus:border-emerald-500 outline-none" />
                  </label>
                  <label className="text-xs text-slate-400 font-semibold flex flex-col gap-1">
                    <span className="flex items-center gap-1"><Calendar size={12} /> Fecha hasta</span>
                    <input type="date" value={dateTo} min={dateFrom} onChange={e => setDateTo(e.target.value)} disabled={loading}
                      className="bg-slate-800 border border-slate-700 rounded-lg px-2 py-2 text-slate-100 text-sm focus:border-emerald-500 outline-none" />
                  </label>
                </div>
              </div>

              <div>
                <p className="text-xs text-emerald-400 font-bold mb-2">Pedidos en tránsito</p>
                <div className="grid grid-cols-2 gap-3">
                  <label className="text-xs text-slate-400 font-semibold flex flex-col gap-1">
                    <span className="flex items-center gap-1"><Calendar size={12} /> Fecha desde</span>
                    <input type="date" value={transitFrom} max={transitTo} onChange={e => setTransitFrom(e.target.value)} disabled={loading}
                      className="bg-slate-800 border border-slate-700 rounded-lg px-2 py-2 text-slate-100 text-sm focus:border-emerald-500 outline-none" />
                  </label>
                  <label className="text-xs text-slate-400 font-semibold flex flex-col gap-1">
                    <span className="flex items-center gap-1"><Calendar size={12} /> Fecha hasta</span>
                    <input type="date" value={transitTo} min={transitFrom} onChange={e => setTransitTo(e.target.value)} disabled={loading}
                      className="bg-slate-800 border border-slate-700 rounded-lg px-2 py-2 text-slate-100 text-sm focus:border-emerald-500 outline-none" />
                  </label>
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-2">
                  <p className="text-xs text-slate-400 font-semibold">Niveles de categoría a incluir</p>
                  <button onClick={() => setLevels(allSelected ? [] : [...CATEGORY_LEVELS])} disabled={loading}
                    className="text-[11px] font-bold text-slate-400 hover:text-emerald-400">
                    {allSelected ? 'Limpiar' : 'Todas'}
                  </button>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  {CATEGORY_LEVELS.map(n => (
                    <button key={n} onClick={() => toggleLevel(n)} disabled={loading}
                      className={`flex items-center gap-2 px-3 py-2 rounded-lg text-xs font-semibold border transition-colors ${levels.includes(n) ? 'bg-emerald-600/15 border-emerald-500/60 text-emerald-300' : 'bg-slate-800/50 border-slate-700 text-slate-400 hover:border-slate-500'}`}>
                      <span className={`w-4 h-4 rounded flex items-center justify-center border ${levels.includes(n) ? 'bg-emerald-500 border-emerald-500' : 'border-slate-600'}`}>
                        {levels.includes(n) && <Check size={11} className="text-white" />}
                      </span>
                      Categoría {n}
                    </button>
                  ))}
                </div>
                <p className="text-[10px] text-slate-500 mt-2">Cada nivel sale como columna (Categoría 1 = nivel más alto del rubro). La columna “Quiebre” se calcula por cobertura.</p>
              </div>

              <div>
                <div className="flex items-center justify-between mb-2">
                  <p className="text-xs text-slate-400 font-semibold">Almacenes a incluir</p>
                  <button onClick={() => setWhIds(allWhSelected ? [] : realWarehouses.map((w: any) => w.id))} disabled={loading}
                    className="text-[11px] font-bold text-slate-400 hover:text-emerald-400">
                    {allWhSelected ? 'Limpiar' : 'Todos'}
                  </button>
                </div>
                <div className="grid grid-cols-2 gap-2 max-h-40 overflow-y-auto custom-scrollbar pr-1">
                  {realWarehouses.map((w: any) => (
                    <button key={w.id} onClick={() => toggleWh(w.id)} disabled={loading}
                      className={`flex items-center gap-2 px-3 py-2 rounded-lg text-xs font-semibold border transition-colors ${whIds.includes(w.id) ? 'bg-emerald-600/15 border-emerald-500/60 text-emerald-300' : 'bg-slate-800/50 border-slate-700 text-slate-400 hover:border-slate-500'}`}>
                      <span className={`w-4 h-4 shrink-0 rounded flex items-center justify-center border ${whIds.includes(w.id) ? 'bg-emerald-500 border-emerald-500' : 'border-slate-600'}`}>
                        {whIds.includes(w.id) && <Check size={11} className="text-white" />}
                      </span>
                      <span className="truncate">{getWarehouseDisplayName(w)}</span>
                    </button>
                  ))}
                </div>
                <p className="text-[10px] text-slate-500 mt-2">Por cada almacén elegido salen columnas de Mínimo, Máximo y Stock de Seguridad.</p>
              </div>
            </div>
          )}

          {shownError && (
            <div className="flex items-start gap-2 text-xs text-rose-400 bg-rose-500/10 border border-rose-500/30 rounded-lg px-3 py-2">
              <AlertTriangle size={14} className="shrink-0 mt-0.5" /><span>{shownError}</span>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 px-5 py-4 border-t border-slate-800">
          <button onClick={onClose} disabled={loading}
            className="px-4 py-2 rounded-lg text-xs font-bold text-slate-300 hover:bg-slate-800 disabled:opacity-40">Cancelar</button>
          <button onClick={handleConfirm} disabled={loading}
            className="px-4 py-2 rounded-lg text-xs font-bold bg-emerald-600 hover:bg-emerald-500 text-white flex items-center gap-2 disabled:opacity-60">
            {loading ? <><RefreshCw size={14} className="animate-spin" /> Consultando Odoo…</> : <><Download size={14} /> Exportar</>}
          </button>
        </div>
      </motion.div>
    </div>
  )
}

function MultiFilterDropdown({
  label,
  icon: Icon,
  values,
  allCount,
  options,
  onChange,
  isOpen,
  onToggle,
  variant = 'orange',
  showSelectAll = false
}: {
  label: string
  icon: any
  values: string[]
  allCount: number
  options: { name: string, count: number }[]
  onChange: (values: string[]) => void
  isOpen: boolean
  onToggle: () => void
  variant: 'orange' | 'emerald' | 'indigo' | 'amber' | 'cyan'
  showSelectAll?: boolean
}) {
  const styles = filterVariants[variant]
  const [searchTerm, setSearchTerm] = useState('')
  const isActive = isOpen || values.length > 0

  useEffect(() => {
    if (!isOpen) setSearchTerm('')
  }, [isOpen])

  const filteredOptions = options.filter(opt =>
    opt.name.toLowerCase().includes(searchTerm.toLowerCase())
  )

  const allSelected = options.length > 0 && options.every(o => values.includes(o.name))

  const toggleValue = (value: string) => {
    if (values.includes(value)) {
      onChange(values.filter(item => item !== value))
      return
    }
    onChange([...values, value])
  }

  return (
    <div className="filter-chip-wrapper relative">
      {isOpen && <div className="fixed inset-0 z-10" onClick={onToggle}></div>}

      <button
        onClick={onToggle}
        data-active={isActive ? 'true' : 'false'}
        data-variant={variant}
        className={`
          filter-chip flex items-center gap-3 pl-3 pr-4 py-2 rounded-2xl border transition-all duration-300 shadow-lg backdrop-blur-md z-20 relative group
          ${isActive
            ? styles.btnActive
            : 'bg-slate-900/40 border-slate-700/50 hover:bg-slate-800 hover:border-slate-600 text-slate-400'}
        `}
      >
        <div className={`p-1.5 rounded-lg ${isActive ? 'bg-white/20' : 'bg-slate-800'}`}>
          <Icon size={14} className={isActive ? 'text-white' : styles.iconInactive} />
        </div>

        <div className="flex flex-col items-start gap-0.5 text-left">
          <span className={`text-[9px] font-black uppercase tracking-widest ${isActive ? 'text-white/70' : 'text-slate-500'}`}>{label}</span>
          <span className={`text-xs font-bold max-w-[140px] truncate ${isActive ? 'text-white' : 'text-slate-200'}`}>
            {getMultiFilterLabel(values)}
          </span>
        </div>

        <ChevronRight size={14} className={`ml-2 transition-transform opacity-50 ${isOpen ? 'rotate-90' : ''}`} />
      </button>

        <AnimatePresence mode="wait">
        {isOpen && (
          <motion.div
            initial={{ opacity: 0, y: 8, scale: 0.95 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: 8, scale: 0.95 }}
            className="filter-menu-pop filter-menu absolute top-full mt-2 left-0 min-w-[300px] w-auto max-w-[500px] border border-slate-800 rounded-2xl shadow-2xl pb-2 max-h-[400px] overflow-y-auto custom-scrollbar ring-1 ring-white/10"
          >
            <div className="filter-menu-sticky sticky top-0 z-10 border-b border-slate-800/50 rounded-t-2xl">
              <div className="p-2">
                <div className="relative">
                  <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-500" />
                  <input
                    type="text"
                    autoFocus
                    placeholder="Buscar..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="filter-menu-search w-full bg-slate-800 text-slate-200 text-xs rounded-xl pl-9 pr-3 py-2 border border-slate-700 focus:border-indigo-500 focus:outline-none placeholder:text-slate-600"
                    onClick={(e) => e.stopPropagation()}
                  />
                </div>
              </div>

              <div className={`flex ${showSelectAll ? 'border-b border-slate-800/50' : ''}`}>
                <button
                  onClick={() => onChange([])}
                  className={`flex-1 text-left px-4 py-2.5 text-xs font-bold transition-colors hover:bg-slate-800 flex items-center justify-between ${values.length === 0 ? styles.optionActive : 'text-slate-400'}`}
                >
                  <span>Todos</span>
                  <span className={`text-[10px] px-1.5 py-0.5 rounded-md font-mono ${values.length === 0 ? 'bg-white/20 text-current' : 'bg-slate-800 text-slate-500'}`}>
                    {allCount}
                  </span>
                </button>
                {showSelectAll && (
                  <button
                    onClick={() => allSelected ? onChange([]) : onChange(options.map(o => o.name))}
                    className="px-3 py-2.5 text-[10px] font-black uppercase tracking-wider text-slate-400 hover:text-emerald-400 hover:bg-slate-800 transition-colors border-l border-slate-800/50 whitespace-nowrap"
                    title={allSelected ? 'Deseleccionar todo' : 'Seleccionar todo'}
                  >
                    {allSelected ? 'Ninguno' : 'Sel. todo'}
                  </button>
                )}
              </div>
            </div>

            {filteredOptions.length > 0 ? (
              filteredOptions.map(opt => {
                const isSelected = values.includes(opt.name)
                return (
                  <button
                    key={opt.name}
                    onClick={() => toggleValue(opt.name)}
                    className={`w-full text-left px-4 py-2.5 text-xs font-bold transition-colors hover:bg-slate-800 flex justify-between group items-center ${isSelected ? styles.optionActive : 'text-slate-300'}`}
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      <span className={`w-4 h-4 rounded-md border flex items-center justify-center ${isSelected ? 'border-current bg-white/15' : 'border-slate-700 bg-slate-800'}`}>
                        {isSelected && <Check size={11} className="text-current" />}
                      </span>
                      <span className="truncate max-w-[500px]">{opt.name}</span>
                    </div>
                    <span className={`text-[10px] px-1.5 py-0.5 rounded-md font-mono ${isSelected ? 'bg-white/20 text-current' : 'bg-slate-800 text-slate-500 group-hover:bg-slate-700'}`}>
                      {opt.count}
                    </span>
                  </button>
                )
              })
            ) : (
              <div className="p-4 text-center text-xs text-slate-500 italic">No se encontraron resultados</div>
            )}
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  )
}

const statCardToneByColor: Record<string, string> = {
  'text-slate-400': 'slate',
  'text-rose-500': 'rose',
  'text-amber-500': 'amber',
  'text-red-600': 'rose',
  'text-indigo-400': 'indigo',
}

function StatCard({ label, value, subtext, icon: Icon, color, delay, onClick, active }: any) {
  // Mapping for active states since dynamic tailwind classes don't work well
  const activeStyles: Record<string, string> = {
    'text-rose-500': 'border-rose-500 bg-rose-500/10 shadow-lg shadow-rose-500/20',
    'text-amber-500': 'border-amber-500 bg-amber-500/10 shadow-lg shadow-amber-500/20',
    'text-red-600': 'border-red-600 bg-red-600/10 shadow-lg shadow-red-600/20',
    'text-slate-400': 'border-slate-400 bg-slate-400/10 shadow-lg shadow-slate-400/20',
    'text-indigo-400': 'border-indigo-500 bg-indigo-500/10 shadow-lg shadow-indigo-500/20',
  }
  const tone = statCardToneByColor[color] || 'indigo'

  return (
    <motion.div
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      transition={{ delay }}
      onClick={onClick}
      data-tone={tone}
      data-active={active ? 'true' : 'false'}
      className={`stat-card bg-slate-900/50 border p-5 rounded-3xl relative overflow-hidden group transition-all cursor-pointer
        ${active ? activeStyles[color] || 'border-indigo-500 bg-indigo-500/10' : 'border-slate-800 hover:border-slate-700'}
      `}
    >
      <div className={`absolute top-0 right-0 p-3 opacity-10 group-hover:scale-110 transition-transform duration-500 ${color}`}>
        <Icon size={80} />
      </div>
      <div className="relative z-10">
        <div className={`flex items-center gap-2 mb-2 ${color}`}>
          <Icon size={18} />
          <span className="text-xs font-bold uppercase tracking-widest opacity-80">{label}</span>
        </div>
        <div className="text-3xl font-black text-white tracking-tight mb-1">
          {value}
        </div>
        <div className="text-[10px] font-medium text-slate-500 uppercase tracking-wider">
          {subtext}
        </div>
      </div>
    </motion.div>
  )
}

function StatusBadge({ status }: { status: string }) {
  const styles = {
    'Normal': 'bg-emerald-500/10 text-emerald-500 border-emerald-500/20',
    'Deficiente': 'bg-amber-500/10 text-amber-500 border-amber-500/20',
    'Sin Stock': 'bg-rose-500/10 text-rose-500 border-rose-500/20'
  }

  return (
    <span className={`px-2.5 py-1 rounded-lg text-[10px] font-bold uppercase tracking-widest border ${styles[status as keyof typeof styles] || 'bg-slate-500/10 text-slate-500 border-slate-500/20'
      }`}>
      {status}
    </span>
  )
}

const ProductRow = React.memo(({ p, setSelectedProduct, setActiveTooltip, selectedWarehouseId, onAddProduct, isPinned, salesPeriodDays, canViewCost }: any) => (
  <tr
    onClick={() => setSelectedProduct(p)}
    className="hover:bg-slate-800/20 transition-all cursor-pointer group relative hover:z-20 border-b border-slate-800/50"
  >
    <td className="px-4 py-4">
      <span className="text-xs font-mono text-slate-500">{p.barcode || '-'}</span>
    </td>
    <td className="px-4 py-4 min-w-[200px]">
      <div className="flex items-start gap-3">
        {onAddProduct && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation()
              onAddProduct(p)
            }}
            disabled={isPinned}
            className={`mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-xl border transition-all ${
              isPinned
                ? 'border-emerald-500/30 bg-emerald-500/15 text-emerald-300'
                : 'border-indigo-500/40 bg-indigo-500/15 text-indigo-300 hover:bg-indigo-500/25 hover:text-white'
            }`}
            title={isPinned ? 'Producto ya agregado' : 'Agregar producto'}
          >
            {isPinned ? <Check size={14} /> : <Plus size={14} />}
          </button>
        )}
        <span className="font-semibold text-white group-hover:text-indigo-400 transition-colors leading-tight block whitespace-normal" title={p.name}>{p.name}</span>
      </div>
    </td>
    <td className="px-4 py-4 min-w-[150px]">
      <div className="flex flex-col gap-1">
        <span className="text-xs font-medium text-slate-400 bg-slate-800/30 px-2 py-1 rounded border border-slate-700/50 block whitespace-normal" title={p.provider}>
          {p.provider}
        </span>
        {p.origen && (
          <span className="text-[9px] font-black text-slate-500 uppercase tracking-widest px-1">
            {p.origen}
          </span>
        )}
      </div>
    </td>
    <td className="px-4 py-4 text-center">
      {(() => {
        const gAbc = getAbcGlobal(p, salesPeriodDays);
        const dispAbc = displayAbc(gAbc, p.total_stock || 0);
        return (
      <div className="flex flex-col items-center gap-1" title={`ABC Global (${salesPeriodDays}d): ${gAbc || ((p.total_stock || 0) > 0 ? 'Sin ventas (con stock)' : 'Sin ventas / Sin stock')}`}>
        <span className={`w-8 h-8 flex items-center justify-center rounded-lg text-[10px] font-black uppercase tracking-tight shadow-sm border
                              ${dispAbc === 'A' ? 'bg-indigo-600/20 text-indigo-400 border-indigo-500/30' :
              dispAbc === 'B' ? 'bg-blue-600/20 text-blue-400 border-blue-500/30' :
                dispAbc === 'C' ? 'bg-sky-700/20 text-sky-400 border-sky-500/30' :
                  'bg-slate-800 text-slate-500 border-slate-700'}`}>
          {dispAbc}
        </span>
      </div>
        );
      })()}
    </td>
    {selectedWarehouseId && (
      <td className="px-4 py-4 text-center">
        <div className="flex flex-col items-center gap-1">
          {(() => {
            const localAbc = getAbcWh(p, selectedWarehouseId, salesPeriodDays);
            const whStock = (p.stock_by_wh && p.stock_by_wh[String(selectedWarehouseId)]) || 0;
            const dispLocal = displayAbc(localAbc, whStock);
            return (
              <span className={`w-8 h-8 flex items-center justify-center rounded-lg text-[10px] font-black uppercase tracking-tight shadow-sm border
                                  ${dispLocal === 'A' ? 'bg-amber-500/20 text-amber-500 border-amber-500/30' :
                    dispLocal === 'B' ? 'light-contrast-abc-b bg-slate-700/50 text-slate-300 border-slate-600' :
                      'bg-slate-800/10 text-slate-600 border-slate-800/50'}`}
                title={`ABC Sucursal: ${localAbc || (whStock > 0 ? 'Sin ventas (con stock)' : 'Sin ventas / Sin stock')}`}>
                {dispLocal}
              </span>
            );
          })()}
        </div>
      </td>
    )}
    <td className="px-4 py-4 text-center">
      <div className="flex flex-col items-center text-center">
        <span className={`text-base font-bold font-mono ${p.currentStock <= 0 ? "text-rose-500" : "text-white"}`}>
          {p.currentStock}
        </span>
      </div>
    </td>
    <td className="px-4 py-4 text-center">
      <div className="flex flex-col items-center">
        <span className="text-sm font-semibold text-slate-400">
          {p.currentSales?.toLocaleString() || '0'}
        </span>
        {selectedWarehouseId && (
          <span className="text-[10px] font-bold text-slate-500 uppercase tracking-tighter">
            Global: {p.currentSalesGlobal?.toLocaleString() || '0'}
          </span>
        )}
      </div>
    </td>
    {canViewCost && (
      <>
        <td className="px-4 py-4 text-center">
          <span className="text-xs font-semibold text-slate-400">{(p.cost_price ?? 0).toLocaleString('es-BO', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
        <td className="px-4 py-4 text-center">
          <span className="text-xs font-semibold text-slate-400">{(p.sale_price ?? 0).toLocaleString('es-BO', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
        <td className="px-4 py-4 text-center">
          <span className="text-xs font-semibold text-emerald-400">{(p.currentRevenue ?? 0).toLocaleString('es-BO', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
        <td className="px-4 py-4 text-center">
          <span className="text-xs font-semibold text-amber-400">{((p.currentSales ?? 0) * (p.cost_price ?? 0)).toLocaleString('es-BO', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
        <td className="px-4 py-4 text-center">
          {(() => {
            const sale = p.sale_price ?? 0;
            const cost = p.cost_price ?? 0;
            const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
            return (
              <span className={`text-xs font-bold ${margin < 0 ? 'text-rose-400' : 'text-violet-400'}`}>
                {margin.toFixed(1)}%
              </span>
            );
          })()}
        </td>
      </>
    )}
    <td className="px-4 py-4 text-center">
      <div className={`inline-flex flex-col items-center gap-0.5 px-3 py-1.5 rounded-xl border min-w-[70px] ${p.coverage < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" :
        p.coverage < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" :
          "bg-emerald-500/10 border-emerald-500/20 text-emerald-500"
        }`}>
        {p.coverage >= 999 ? (
          <span className="text-[8px] font-black uppercase tracking-tighter leading-tight">SIN VENTAS</span>
        ) : (
          <>
            <span className="text-xs font-black">{p.coverage}</span>
            <span className="text-[10px] uppercase tracking-tighter opacity-70">Días</span>
          </>
        )}
      </div>
    </td>
    <td className="px-4 py-4 text-center">
      {p.currentPending > 0 ? (
        <div
          className="relative inline-block cursor-help py-1 px-2 hover:bg-white/5 rounded-lg transition-colors"
          onMouseEnter={(e) => {
            setActiveTooltip({
              product: p,
              x: e.clientX,
              y: e.clientY
            });
          }}
          onMouseMove={(e) => {
            setActiveTooltip({
              product: p,
              x: e.clientX,
              y: e.clientY
            });
          }}
          onMouseLeave={() => setActiveTooltip(null)}
        >
          <div className="flex items-center justify-center gap-1.5 text-blue-400">
            <ArrowUpRight size={14} />
            <span className="font-bold text-sm tracking-tight">{p.currentPending}</span>
          </div>
        </div>
      ) : (
        <span className="text-slate-700 font-black">-</span>
      )}
    </td>
    <td className="px-4 py-4">
      <div className="flex items-center gap-2">
        {p.abc_integrity !== 'Validado' && p.currentStatus !== 'Normal' && (
          <span title="Error de Costo: Margen Negativo detectado">
            <AlertTriangle size={16} className="text-rose-500 animate-pulse shrink-0" />
          </span>
        )}
        <StatusBadge status={p.currentStatus} />
      </div>
    </td>
  </tr>
))

const TransferRow = React.memo(({
  p,
  sourceStock,
  transferTargetWarehouse,
  transferQty,
  setTransferQuantities,
  selectedWarehouseId,
  warehouses,
  setTransferTargetWarehouse,
  warehouseColumnFilter,
  visibleWarehouses,
  suggestion,
  isOpportunity,
  index,
  setActiveTooltip,
  currentView,
  showExtraABC,
  showExtraCoverage,
  showExtraSales,
  showMinMax,
  showCalcMinMax,
  showCalcSafetyStock,
  showCost,
  showSalePrice,
  showMargin,
  showListPrice,
  showPrevListPrice,
  showPriceHistory,
  showPedidoTransito,
  salesPeriodDays,
  consolidatedView = false,
  consolidatedAbcByProduct = null,
  filterAbcByProduct = null,
  xyzByProduct = null,
  showAbcFilter = false,
  visibleAbc = { global: true, filtro: true, ventas: true, margen: true, xyz: false },
  showExtraXYZ = false,
  currentBranchStickyOffsets,
  consolidatedStickyOffsets,
  onAddProduct,
  isPinned,
  isCami = false,
  onShowSales,
  onShowStock,
  onShowSalesTotal
}: any) => {
  const [showAIReason, setShowAIReason] = useState(false)
  const selectedWarehouseKey = String(selectedWarehouseId ?? '')
  const selectedWarehouseName = getWarehouseDisplayName(warehouses.find((w: any) => w.id === selectedWarehouseId))
  const isSelectedWarehouseSimple = isSimpleWarehouseName(selectedWarehouseName)
  const destSales = salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[selectedWarehouseKey] || 0)
    : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[selectedWarehouseKey] || 0)
      : (p.sales_by_wh?.[selectedWarehouseId!] || 0)
  const destDailyRate = destSales / salesPeriodDays
  const destCoverage = Math.min(999, getCoverageDaysFromVisibleStock(sourceStock, destSales, salesPeriodDays) ?? 999)
  const projectedDestCoverage = Math.min(999, getCoverageDaysFromVisibleStock(sourceStock + transferQty, destSales, salesPeriodDays) ?? 999)
  const destAbc = displayAbc(getAbcWh(p, selectedWarehouseKey, salesPeriodDays), sourceStock)
  const destMin = p.orderpoints_by_wh?.[selectedWarehouseKey]?.min
  const destMax = p.orderpoints_by_wh?.[selectedWarehouseKey]?.max
  return (
    <tr className="hover:bg-slate-800/20 transition-all border-b border-slate-800/50">
      <td className="px-3 py-1.5 sticky left-0 bg-slate-900 z-10 w-[80px] min-w-[80px]">
        <span className="text-[10px] font-mono text-slate-400">{p.barcode || '-'}</span>
      </td>
      <td className="px-3 py-1.5 sticky left-[80px] bg-slate-900 z-10 w-[300px] min-w-[300px] md:w-[450px] md:min-w-[450px]">
        <div className="flex flex-col">
          <div className="flex items-center justify-between gap-4">
            <div className="flex items-start gap-2">
              {onAddProduct && (
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation()
                    onAddProduct(p)
                  }}
                  className={`mt-0.5 flex h-6 w-6 shrink-0 items-center justify-center rounded-lg border transition-all ${
                    isPinned
                      ? 'border-emerald-500/30 bg-emerald-500/15 text-emerald-300 hover:bg-rose-500/20 hover:text-rose-400 hover:border-rose-500/30'
                      : 'border-indigo-500/40 bg-indigo-500/15 text-indigo-300 hover:bg-indigo-500/25 hover:text-white'
                  }`}
                  title={isPinned ? 'Quitar de la lista' : 'Agregar producto'}
                >
                  {isPinned ? <Check size={10} /> : <Plus size={10} />}
                </button>
              )}
              <span className="font-semibold text-white text-[13px] leading-tight whitespace-normal">{p.name}</span>
            </div>
            {!transferTargetWarehouse && (() => {
              const rawAbc = getAbcGlobal(p, salesPeriodDays);
              const stockForAbc = p.total_stock || 0;
              const dispAbc = displayAbc(rawAbc, stockForAbc);
              // En vista consolidada (Σ ANDYS / Σ NUBA / Σ Todas) el chip F debe reflejar
              // el Pareto de ESE grupo (consolidatedAbcByProduct, igual que la columna
              // "ABC T"), no solo el de columnas individualmente ocultadas — si no, al
              // filtrar por unidad de negocio sin destildar salas sueltas, el chip F no
              // aparecía y el único ABC visible era el Global (toda la empresa).
              const scopedAbcCat = (consolidatedView && consolidatedAbcByProduct)
                ? (consolidatedAbcByProduct[String(p.id)] || '')
                : (filterAbcByProduct ? (filterAbcByProduct[String(p.id)] || '') : '');
              const fAbc = (showAbcFilter || (consolidatedView && !!consolidatedAbcByProduct))
                ? displayAbc(scopedAbcCat, stockForAbc)
                : null;
              const vAbc = displayAbc(getAbcVentas(p, salesPeriodDays), stockForAbc);
              const mAbc = displayAbc(getAbcMargen(p, salesPeriodDays), stockForAbc);
              // XYZ recalculado sobre las salas mostradas. Si el producto no tiene datos
              // por-sala (cache viejo, pre re-sync) cae al XYZ global para no quedar en blanco.
              const xAbc = (xyzByProduct && xyzByProduct[String(p.id)] !== undefined)
                ? xyzByProduct[String(p.id)] : getXyz(p, salesPeriodDays);
              return (
            <div className="flex items-center gap-1 shrink-0">
              {visibleAbc.global && (
              <span title={`ABC Global (${salesPeriodDays}d)`} data-chiptype="global" data-chipval={dispAbc} className={`abc-chip text-[8px] font-black px-1.5 rounded border ${
                dispAbc === 'A' ? 'bg-amber-500/20 text-amber-500 border-amber-500/30' :
                dispAbc === 'B' ? 'light-contrast-abc-b bg-slate-800 text-slate-400 border-slate-700' :
                  'bg-slate-900 text-slate-600 border-slate-800'}`}>
                {dispAbc}
              </span>
              )}
              {visibleAbc.filtro && fAbc !== null && (
                <span title={consolidatedView ? `ABC Filtro (grupo ${warehouseColumnFilter === 'TOTAL_ANDYS' ? 'Andys' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'Nuba' : 'Todas'} — mismo scope que ABC T)` : 'ABC Filtro (salas seleccionadas)'} data-chiptype="filtro" data-chipval={fAbc || '-'} className={`abc-chip text-[8px] font-black px-1.5 rounded border ${
                  fAbc === 'A' ? 'bg-indigo-500/15 text-indigo-300 border-indigo-500/30' :
                  fAbc === 'B' ? 'bg-indigo-500/10 text-indigo-400 border-indigo-500/20' :
                    'bg-slate-900 text-indigo-400/60 border-indigo-500/20'}`}>
                  <span className="opacity-50 mr-0.5">F</span>{fAbc || '-'}
                </span>
              )}
              {visibleAbc.ventas && (
              <span title={`ABC Ventas $ (${salesPeriodDays}d)`} data-chiptype="ventas" data-chipval={vAbc || '-'} className={`abc-chip text-[8px] font-black px-1.5 rounded border ${
                vAbc === 'A' ? 'bg-emerald-500/15 text-emerald-300 border-emerald-500/30' :
                vAbc === 'B' ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/20' :
                  'bg-slate-900 text-emerald-400/50 border-emerald-500/20'}`}>
                <span className="opacity-50 mr-0.5">$</span>{vAbc || '-'}
              </span>
              )}
              {visibleAbc.margen && (
              <span title={`ABC Margen (${salesPeriodDays}d)`} data-chiptype="margen" data-chipval={mAbc || '-'} className={`abc-chip text-[8px] font-black px-1.5 rounded border ${
                mAbc === 'A' ? 'bg-orange-500/15 text-orange-300 border-orange-500/30' :
                mAbc === 'B' ? 'bg-orange-500/10 text-orange-400 border-orange-500/20' :
                  'bg-slate-900 text-orange-400/50 border-orange-500/20'}`}>
                <span className="opacity-50 mr-0.5">MG</span>{mAbc || '-'}
              </span>
              )}
              {visibleAbc.xyz && (
              <span title={`XYZ Variación (12 meses, salas mostradas): X estable · Y media · Z errática`} data-chiptype="xyz" data-chipval={xAbc || '-'} className={`abc-chip text-[8px] font-black px-1.5 rounded border ${
                xAbc === 'X' ? 'bg-violet-500/20 border-violet-400/40 text-violet-300' :
                xAbc === 'Y' ? 'bg-fuchsia-500/15 text-fuchsia-300 border-fuchsia-500/30' :
                xAbc === 'Z' ? 'bg-rose-500/15 text-rose-300 border-rose-500/30' :
                  'bg-slate-900 text-violet-400/50 border-violet-500/20'}`}>
                {xAbc || '-'}
              </span>
              )}
            </div>
              );
            })()}
          </div>
          <div className="flex items-center gap-2 mt-0.5">
            <span className="text-[9px] text-slate-500 font-bold">{p.provider}</span>
            {p.origen && (
              <span className="text-[8px] font-black text-slate-600 uppercase tracking-tighter bg-slate-800/30 px-1 rounded border border-slate-700/20">{p.origen}</span>
            )}
          </div>
        </div>
      </td>
      {transferTargetWarehouse ? (
        <>
          {warehouses.filter((w: any) => w.id === transferTargetWarehouse).map((wh: any) => {
            const wid_t = String(wh.id);
            const targetStock = p.stock_by_wh?.[wh.id] || 0;
            const targetSales = salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid_t] || 0)
              : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid_t] || 0)
                : (p.sales_by_wh?.[wh.id] || 0);
            const targetCov = getCoverageDaysFromVisibleStock(targetStock, targetSales, salesPeriodDays) ?? 999;
            const displayCov = targetCov > 999 ? 999 : targetCov;

            const projTargetCov = getCoverageDaysFromVisibleStock(targetStock - transferQty, targetSales, salesPeriodDays) ?? 999;
            const displayProjCov = projTargetCov > 999 ? 999 : projTargetCov;

            const colorBase = 'emerald';
            return (
              <React.Fragment key={wh.id}>
                {showExtraCoverage && (
                <td className="px-2 py-1.5 text-center bg-slate-900 w-[70px] min-w-[70px]">
                  <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border transition-all duration-300 ${displayProjCov < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" :
                    displayProjCov < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" :
                      `bg-${colorBase}-500/10 border-${colorBase}-500/20 text-${colorBase}-500`
                    }`}>
                    <div className="flex items-center gap-1">
                      <span className={`${displayCov >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black ${transferQty > 0 ? 'opacity-40 line-through scale-90' : ''}`}>
                        {displayCov >= 999 ? 'SIN VENTAS' : (isCami ? Math.round((displayCov / 30) * 10) / 10 : displayCov)}
                      </span>
                      {transferQty > 0 && (
                        <>
                          <ArrowRight size={8} className="text-rose-400" />
                          <span className={`${displayProjCov >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black animate-pulse`}>
                            {displayProjCov >= 999 ? 'SIN VENTAS' : (isCami ? Math.round((displayProjCov / 30) * 10) / 10 : displayProjCov)}
                          </span>
                        </>
                      )}
                    </div>
                    {displayProjCov < 999 && <span className="text-[8px] uppercase tracking-tighter opacity-70">{isCami ? 'Meses' : 'Días'}</span>}
                  </div>
                </td>
                )}
                <td className="px-3 py-1.5 text-center bg-slate-900 w-[140px] min-w-[140px]">
                  <div className="flex flex-col items-center">
                    <div className="flex items-center justify-center gap-1.5">
                      <span className={`text-sm font-black font-mono ${targetStock <= 0 ? "text-rose-500" : "text-cyan-400"} ${transferQty > 0 ? 'opacity-40 line-through scale-90' : ''}`}>
                        {Math.round(targetStock)}
                      </span>
                      {transferQty > 0 && (
                        <>
                          <ArrowRight size={10} className="text-rose-400 shadow-sm" />
                          <span className="text-sm font-black font-mono text-cyan-300 animate-pulse">
                            {Math.round(targetStock - transferQty)}
                          </span>
                        </>
                      )}
                    </div>
                    <div className="flex items-center gap-1 opacity-60">
                      <TrendingUp size={8} className="text-cyan-500" />
                      <span className="text-[9px] font-bold text-cyan-500">{targetSales.toFixed(0)} <span className="text-[7px] uppercase opacity-60">VENTAS</span></span>
                    </div>
                    {(() => {
                      const whOrders = (p.pending_orders || []).filter((o: any) => o.warehouse_id === wh.id);
                      const totalPendingInWh = whOrders.reduce((acc: number, curr: any) => acc + curr.qty, 0);
                      if (totalPendingInWh <= 0) return null;

                      return (
                        <div
                          className="absolute -right-1 top-1 text-rose-500 cursor-help"
                          onMouseEnter={(e) => {
                            setActiveTooltip({
                              product: { ...p, filteredPendingOrders: whOrders },
                              x: e.clientX,
                              y: e.clientY
                            });
                          }}
                          onMouseMove={(e) => {
                            setActiveTooltip({
                              product: { ...p, filteredPendingOrders: whOrders },
                              x: e.clientX,
                              y: e.clientY
                            });
                          }}
                          onMouseLeave={() => setActiveTooltip(null)}
                        >
                          <Truck size={14} className="animate-pulse" />
                        </div>
                      );
                    })()}
                  </div>
                </td>

                {showExtraSales && (
                  <td className="px-3 py-1.5 text-center bg-cyan-950/30 min-w-[70px]">
                    <div className="flex flex-col items-center gap-0.5">
                      <span className="text-[10px] font-black text-cyan-300">{Math.round(targetSales)}</span>
                      <span className="text-[6px] text-cyan-700 uppercase font-black tracking-tighter">VTA {salesPeriodDays}d</span>
                    </div>
                  </td>
                )}
                {/* COV estática eliminada en vista traspaso — la cobertura reactiva va en la columna COBERT. */}
                {showExtraABC && (
                  <td className="px-3 py-1.5 text-center bg-indigo-950/30 min-w-[70px]">
                    <div className="flex flex-col items-center gap-0.5">
                      {(() => { const gAbc = getAbcGlobal(p, salesPeriodDays); const dispAbc = displayAbc(gAbc, p.total_stock || 0); return (
                      <span className={`text-[10px] font-black px-1.5 rounded border ${dispAbc === 'A' ? 'bg-amber-500/20 border-amber-500/30 text-amber-500' : dispAbc === 'B' ? 'light-contrast-abc-b bg-slate-700 border-slate-600 text-slate-300' : 'bg-slate-900 border-slate-700 text-slate-500'}`}>
                        {dispAbc}
                      </span>
                      ); })()}
                      <span className="text-[6px] text-indigo-700 uppercase font-black tracking-tighter">ABC</span>
                    </div>
                  </td>
                )}
                {showMinMax && (
                  <td className="px-3 py-1.5 text-center bg-slate-800/20 min-w-[90px]">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[10px] font-black text-slate-300">
                        {(() => { const op = p.orderpoints_by_wh?.[wid_t]; return op ? `${Math.round(op.min)}/${Math.round(op.max)}` : '-/-'; })()}
                      </span>
                      <span className="text-[6px] text-slate-600 uppercase font-black tracking-tighter">min/max</span>
                    </div>
                  </td>
                )}
                {showCost && (
                  <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[50px]">
                    <div className="flex flex-col items-center px-1.5">
                      <span className="text-[10px] font-black text-slate-300">{p.cost_price?.toFixed(2) || '0.00'}</span>
                      <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">Costo</span>
                    </div>
                  </td>
                )}
                {showSalePrice && (
                  <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[50px]">
                    <div className="flex flex-col items-center px-1.5">
                      {(() => {
                        const effectivePrice = p.sale_price_by_wh?.[wid_t] ?? p.sale_price;
                        const hasCustom = !!p.sale_price_by_wh?.[wid_t];
                        return (
                          <>
                            <span className={`text-[10px] font-black ${hasCustom ? 'text-amber-300' : 'text-white'}`}>
                              {effectivePrice?.toFixed(2) || '0.00'}
                            </span>
                            <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">
                              {hasCustom ? 'P.Lista' : 'Precio'}
                            </span>
                          </>
                        );
                      })()}
                    </div>
                  </td>
                )}
                {showMargin && (
                  <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[55px]">
                    <div className="flex flex-col items-center px-1.5">
                      {(() => {
                        const cost = p.cost_price || 0;
                        const sale = p.sale_price_by_wh?.[wid_t] ?? p.sale_price ?? 0;
                        const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
                        const isNegative = margin < 0;
                        return (
                          <>
                            <span className={`text-[10px] font-black ${isNegative ? 'text-rose-400' : 'text-emerald-400'}`}>
                              {margin.toFixed(1)}%
                            </span>
                            <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">Margen</span>
                          </>
                        );
                      })()}
                    </div>
                  </td>
                )}
                {/* P.Lista/P.Ant/F.Act solo en columna TOTAL consolidado */}
              </React.Fragment>
            );
          })}
          <td className="px-4 py-1 text-center bg-slate-800/10 w-[110px]">
            {(() => {
              const remoteStock = p.stock_by_wh?.[transferTargetWarehouse!] || 0;
              const maxQty = Math.max(0, Math.floor(remoteStock));
              const isBlocked = maxQty <= 0;

              return (
                <div key="action-cell" className="flex items-center justify-center gap-2" onClick={e => e.stopPropagation()}>
                  <div className="relative">
                    <input
                      type="number"
                      min="0"
                      max={maxQty}
                      value={transferQty || ''}
                      onChange={(e) => {
                        const rawVal = e.target.value;
                        if (rawVal === '') {
                          setTransferQuantities((prev: any) => ({ ...prev, [p.id]: '' }));
                          return;
                        }
                        const parsed = parseInt(rawVal, 10);
                        const cleanVal = isNaN(parsed) ? 0 : parsed;
                        const finalVal = Math.min(maxQty, Math.max(0, cleanVal)).toString();
                        setTransferQuantities((prev: any) => ({ ...prev, [p.id]: finalVal }));
                      }}
                      disabled={isBlocked}
                      placeholder="0"
                      className={`w-14 bg-slate-950 border ${isBlocked ? 'border-slate-800 opacity-30 shadow-none' : 'border-slate-700 hover:border-emerald-500/30'} rounded-lg text-center text-white py-1 focus:outline-none focus:border-emerald-500/50 font-mono text-xs font-black transition-all ${suggestion && Number(transferQty) === suggestion.qty ? 'ring-1 ring-indigo-500/50' : ''}`}
                    />

                    {suggestion && Number(transferQty) === suggestion.qty && (
                      <div
                        className={`absolute -top-2 -right-2 p-1 ${isOpportunity ? 'bg-amber-600' : 'bg-emerald-600'} rounded-full cursor-help shadow-lg z-20 transition-all ${showAIReason ? 'scale-110 ring-2 ' + (isOpportunity ? 'ring-amber-400' : 'ring-emerald-400') : 'animate-pulse hover:scale-110'}`}
                        onMouseEnter={() => setShowAIReason(true)}
                        onMouseLeave={() => setShowAIReason(false)}
                      >
                        <BrainCircuit size={8} className="text-white" />

                        <AnimatePresence mode="wait">
                          {showAIReason && (
                            <motion.div
                              initial={{ opacity: 0, scale: 0.9, x: 10 }}
                              animate={{ opacity: 1, scale: 1, x: 0 }}
                              exit={{ opacity: 0, scale: 0.9, x: 10 }}
                              className={`absolute ${index < 3 ? 'top-0' : 'bottom-0'} right-full mr-6 w-64 bg-slate-900 border ${isOpportunity ? 'border-amber-500/50' : 'border-emerald-500/50'} p-4 rounded-2xl shadow-[0_20px_50px_rgba(0,0,0,0.5)] z-[100] pointer-events-none select-none`}
                            >
                              <div className="flex items-center justify-between mb-2">
                                <p className={`text-[10px] ${isOpportunity ? 'text-amber-500' : 'text-emerald-500'} font-extrabold uppercase tracking-widest flex items-center gap-1.5`}>
                                  <BrainCircuit size={12} />
                                  {isOpportunity ? 'OPORTUNIDAD' : 'PRIORITARIO'}
                                </p>
                                {suggestion.score && (
                                  <span className={`text-[10px] font-black px-1.5 py-0.5 rounded ${isOpportunity ? 'bg-amber-500/10 text-amber-500' : 'bg-emerald-500/10 text-emerald-500'}`}>
                                    {suggestion.score}%
                                  </span>
                                )}
                              </div>
                              <p className="text-[11px] text-slate-200 font-medium leading-relaxed">
                                {suggestion.reason || `Sugerido traspasar ${suggestion.qty} unidades.`}
                              </p>
                              <div className={`absolute ${index < 3 ? 'top-3 border-l border-t' : 'bottom-3 border-r border-b'} -right-1.5 w-3 h-3 bg-slate-900 ${isOpportunity ? 'border-amber-500/50' : 'border-emerald-500/50'} rotate-45`}></div>
                            </motion.div>
                          )}
                        </AnimatePresence>
                      </div>
                    )}
                  </div>
                </div>
              );
            })()}
          </td>
          <td className="px-4 py-1.5 text-center bg-indigo-500/5 w-[140px] relative sticky z-10" style={getTransferStickyLeftStyle(0)}>
            <div className="flex flex-col items-center">
              <div className="flex items-center justify-center gap-1.5">
                <span className={`text-sm font-black font-mono ${sourceStock <= 0 ? "text-rose-500" : "text-indigo-400"} ${transferQty > 0 ? 'opacity-40 line-through scale-90' : ''}`}>
                  {Math.round(sourceStock)}
                </span>
                {transferQty > 0 && (
                  <>
                    <ArrowRight size={10} className="text-emerald-400 shadow-sm" />
                    <span className="text-sm font-black font-mono text-indigo-300 animate-pulse">
                      {Math.round(sourceStock + transferQty)}
                    </span>
                  </>
                )}
              </div>
              <div className="flex items-center gap-1 opacity-60">
                <TrendingUp size={8} className="text-indigo-500" />
                <span className="text-[9px] font-bold text-indigo-500">{destSales.toFixed(0)} <span className="text-[7px] uppercase opacity-60">VTA {salesPeriodDays}d</span></span>
              </div>
              {(() => {
                const whOrders = (p.pending_orders || []).filter((o: any) => o.warehouse_id === selectedWarehouseId);
                const totalPendingInWh = whOrders.reduce((acc: number, curr: any) => acc + curr.qty, 0);
                if (totalPendingInWh <= 0) return null;

                return (
                  <div
                    className="absolute right-1 top-1 text-rose-500 cursor-help"
                    onMouseEnter={(e) => {
                      setActiveTooltip({
                        product: { ...p, filteredPendingOrders: whOrders },
                        x: e.clientX,
                        y: e.clientY
                      });
                    }}
                    onMouseMove={(e) => {
                      setActiveTooltip({
                        product: { ...p, filteredPendingOrders: whOrders },
                        x: e.clientX,
                        y: e.clientY
                      });
                    }}
                    onMouseLeave={() => setActiveTooltip(null)}
                  >
                    <Truck size={14} className="animate-pulse" />
                  </div>
                );
              })()}
            </div>
          </td>
          {showExtraCoverage && (
          <td className="px-2 py-1.5 text-center bg-indigo-500/10 w-[70px] sticky z-10" style={getTransferStickyLeftStyle(140)}>
            <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border transition-all duration-300 ${projectedDestCoverage < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" :
              projectedDestCoverage < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" :
                "bg-emerald-500/10 border-emerald-500/20 text-emerald-500"
              }`}>
              <div className="flex items-center gap-1">
                <span className={`${destCoverage >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black ${transferQty > 0 ? 'opacity-40 line-through scale-90' : ''}`}>
                  {destCoverage >= 999 ? 'SIN VENTAS' : destCoverage}
                </span>
                {transferQty > 0 && (
                  <>
                    <ArrowRight size={8} className="text-emerald-400" />
                    <span className={`${projectedDestCoverage >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black animate-pulse`}>
                      {projectedDestCoverage >= 999 ? 'SIN VENTAS' : projectedDestCoverage}
                    </span>
                  </>
                )}
              </div>
              {projectedDestCoverage < 999 && <span className="text-[8px] uppercase tracking-tighter opacity-70">Días</span>}
            </div>
          </td>
          )}
          {/* Columnas extra de la SUCURSAL ACTUAL (destino) — espejo del origen para ver ambas salas */}
          {!isSelectedWarehouseSimple && showExtraSales && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0);
            return (
            <td className="px-3 py-1.5 text-center bg-cyan-950/30 min-w-[70px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center gap-0.5">
                <span className="text-[10px] font-black text-cyan-300">{Math.round(destSales)}</span>
                <span className="text-[6px] text-cyan-700 uppercase font-black tracking-tighter">VTA {salesPeriodDays}d</span>
              </div>
            </td>
            );
          })()}
          {/* COV estática eliminada en vista traspaso — la cobertura reactiva va en la columna COBERT. */}
          {!isSelectedWarehouseSimple && showExtraABC && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0);
            return (
            <td className="px-3 py-1.5 text-center bg-indigo-950/30 min-w-[70px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center gap-0.5">
                <span className={`text-[10px] font-black px-1.5 rounded border ${destAbc === 'A' ? 'bg-amber-500/20 border-amber-500/30 text-amber-500' : destAbc === 'B' ? 'light-contrast-abc-b bg-slate-700 border-slate-600 text-slate-300' : 'bg-slate-900 border-slate-700 text-slate-500'}`}>
                  {destAbc}
                </span>
                <span className="text-[6px] text-indigo-700 uppercase font-black tracking-tighter">ABC</span>
              </div>
            </td>
            );
          })()}
          {!isSelectedWarehouseSimple && showMinMax && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0);
            return (
            <td className="px-3 py-1.5 text-center bg-slate-800/20 min-w-[90px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center gap-0">
                <span className="text-[10px] font-black text-slate-300">
                  {destMin != null && destMax != null ? `${Math.round(destMin)}/${Math.round(destMax)}` : '-/-'}
                </span>
                <span className="text-[6px] text-slate-600 uppercase font-black tracking-tighter">min/max</span>
              </div>
            </td>
            );
          })()}
          {!isSelectedWarehouseSimple && showCost && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0);
            return (
            <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[50px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center px-1.5">
                <span className="text-[10px] font-black text-slate-300">{p.cost_price?.toFixed(2) || '0.00'}</span>
                <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">Costo</span>
              </div>
            </td>
            );
          })()}
          {!isSelectedWarehouseSimple && showSalePrice && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0);
            return (
            <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[50px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center px-1.5">
                {(() => {
                  const effectivePrice = p.sale_price_by_wh?.[selectedWarehouseKey] ?? p.sale_price;
                  const hasCustom = !!p.sale_price_by_wh?.[selectedWarehouseKey];
                  return (
                    <>
                      <span className={`text-[10px] font-black ${hasCustom ? 'text-amber-300' : 'text-white'}`}>
                        {effectivePrice?.toFixed(2) || '0.00'}
                      </span>
                      <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">
                        {hasCustom ? 'P.Lista' : 'Precio'}
                      </span>
                    </>
                  );
                })()}
              </div>
            </td>
            );
          })()}
          {!isSelectedWarehouseSimple && showMargin && (() => {
            const off = 140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0) + (showSalePrice ? 50 : 0);
            return (
            <td className="px-1 py-1.5 text-center bg-violet-950/20 min-w-[55px] sticky z-10" style={getTransferStickyLeftStyle(off)}>
              <div className="flex flex-col items-center px-1.5">
                {(() => {
                  const cost = p.cost_price || 0;
                  const sale = p.sale_price_by_wh?.[selectedWarehouseKey] ?? p.sale_price ?? 0;
                  const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
                  const isNegative = margin < 0;
                  return (
                    <>
                      <span className={`text-[10px] font-black ${isNegative ? 'text-rose-400' : 'text-emerald-400'}`}>
                        {margin.toFixed(1)}%
                      </span>
                      <span className="text-[6px] text-violet-500/70 uppercase font-black tracking-tighter">Margen</span>
                    </>
                  );
                })()}
              </div>
            </td>
            );
          })()}
        </>
      ) : (
        <>
          {!consolidatedView && (
            <>
              <td
                className="px-2 py-1.5 text-center bg-slate-950 w-[70px] min-w-[70px] sticky z-10"
                style={getTransferStickyLeftStyle(0)}
              >
                <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border ${destCoverage < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" :
                  destCoverage < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" :
                    "bg-emerald-500/10 border-emerald-500/20 text-emerald-500"
                  }`}>
                  <span className={`${destCoverage >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black`}>{destCoverage >= 999 ? 'SIN VENTAS' : destCoverage}</span>
                  {destCoverage < 999 && <span className="text-[8px] uppercase tracking-tighter opacity-70">Días</span>}
                </div>
              </td>
              <td
                className="px-2 py-1.5 text-center bg-slate-950 w-[100px] min-w-[100px] sticky z-10"
                style={getTransferStickyLeftStyle(70)}
              >
                <span className={`text-sm font-black font-mono ${sourceStock <= 0 ? "text-slate-700" : "text-indigo-400"}`}>
                  {Math.round(sourceStock)}
                </span>
              </td>
              {!isSelectedWarehouseSimple && showExtraSales && (
                <td
                  className={`px-1 py-2 text-center min-w-[52px] bg-slate-950 sticky z-10 transition-colors ${destSales > 0 ? 'cursor-pointer hover:bg-cyan-500/15' : ''}`}
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.sales)}
                  onClick={() => {
                    if (destSales > 0 && onShowSales) {
                      const wh = warehouses.find((w: any) => w.id === selectedWarehouseId)
                      if (wh) onShowSales(p, wh, salesPeriodDays)
                    }
                  }}
                  title={destSales > 0 ? 'Ver detalle de ventas' : undefined}
                >
                  <div className="flex flex-col items-center gap-0.5">
                    <span className={`text-[10px] font-black text-cyan-300 ${destSales > 0 ? 'underline decoration-dotted decoration-cyan-700/50 underline-offset-2' : ''}`}>{Math.round(destSales)}</span>
                    <span className="text-[6px] text-cyan-700 uppercase font-black tracking-tighter">{salesPeriodDays}d</span>
                  </div>
                </td>
              )}
              {!isSelectedWarehouseSimple && showExtraCoverage && (
                <td
                  className="px-1 py-1.5 text-center min-w-[55px] bg-slate-950 sticky z-10"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.coverage)}
                >
                  <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border ${destCoverage < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" : destCoverage < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" : "bg-emerald-500/10 border-emerald-500/20 text-emerald-500"}`}>
                    <span className={`${destCoverage >= 999 ? 'text-[7px]' : 'text-[10px]'} font-black`}>{destCoverage >= 999 ? 'SIN VENTAS' : destCoverage}</span>
                    {destCoverage < 999 && <span className="text-[8px] uppercase tracking-tighter opacity-70">Días</span>}
                  </div>
                </td>
              )}
              {!isSelectedWarehouseSimple && showExtraABC && (
                <td
                  className="px-1 py-2 text-center min-w-[48px] bg-slate-950 sticky z-10"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.abc)}
                >
                  <span className={`text-[9px] font-black px-1 rounded border ${destAbc === 'A' ? 'bg-amber-500/20 border-amber-500/30 text-amber-500' : destAbc === 'B' ? 'bg-slate-700 border-slate-600 text-slate-300' : 'bg-slate-900 border-slate-700 text-slate-500'}`}>
                    {destAbc || '-'}
                  </span>
                </td>
              )}
              {!isSelectedWarehouseSimple && showMinMax && (
                <td
                  className="px-1 py-2 text-center min-w-[58px] bg-slate-950 sticky z-10"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.minMax)}
                >
                  <div className="flex flex-col items-center gap-0">
                    <span className="text-[9px] font-black text-slate-300">
                      {destMin !== undefined ? Math.round(destMin) : '-'}/{destMax !== undefined ? Math.round(destMax) : '-'}
                    </span>
                    <span className="text-[6px] text-slate-600 uppercase">min/max</span>
                  </div>
                </td>
              )}
              {!isSelectedWarehouseSimple && showCost && (
                <td
                  className="px-1 py-2 text-center min-w-[50px] relative sticky z-10 bg-slate-950"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.cost)}
                >
                  <div className="flex flex-col items-center px-1.5 relative z-10">
                    <span className="text-[9px] font-black text-slate-400">{p.cost_price?.toFixed(2) || '0.00'}</span>
                    <span className="text-[5px] text-violet-500/70 uppercase font-black">Costo</span>
                  </div>
                </td>
              )}
              {!isSelectedWarehouseSimple && showSalePrice && (
                <td
                  className="px-1 py-2 text-center min-w-[50px] relative sticky z-10 bg-slate-950"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.salePrice)}
                >
                  <div className="flex flex-col items-center px-1.5 relative z-10">
                    {(() => {
                      const destId = String(selectedWarehouseId);
                      const effectivePrice = p.sale_price_by_wh?.[destId] ?? p.sale_price;
                      const hasCustom = !!p.sale_price_by_wh?.[destId];
                      return (
                        <>
                          <span className={`text-[9px] font-black ${hasCustom ? 'text-amber-300' : 'text-slate-300'}`}>
                            {effectivePrice?.toFixed(2) || '0.00'}
                          </span>
                          <span className="text-[5px] text-violet-500/70 uppercase font-black">
                            {hasCustom ? 'P.Lista' : 'Precio'}
                          </span>
                        </>
                      );
                    })()}
                  </div>
                </td>
              )}
              {!isSelectedWarehouseSimple && showMargin && (
                <td
                  className="px-1 py-2 text-center min-w-[55px] relative sticky z-10 bg-slate-950"
                  style={getTransferStickyLeftStyle(currentBranchStickyOffsets.margin)}
                >
                  <div className="flex flex-col items-center px-1.5 relative z-10">
                    {(() => {
                      const cost = p.cost_price || 0;
                      const destId = String(selectedWarehouseId);
                      const sale = p.sale_price_by_wh?.[destId] ?? p.sale_price ?? 0;
                      const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
                      const isNegative = margin < 0;
                      return (
                        <>
                          <span className={`text-[9px] font-black ${isNegative ? 'text-rose-400' : 'text-slate-300'}`}>
                            {margin.toFixed(1)}%
                          </span>
                          <span className="text-[5px] text-violet-500/70 uppercase font-black">Margen</span>
                        </>
                      );
                    })()}
                  </div>
                </td>
              )}
              {/* P.Lista/P.Ant/F.Act solo en columna TOTAL consolidado */}
            </>
          )}
          {consolidatedView && (() => {
            const isTotalAll = warehouseColumnFilter === 'TOTAL_ALL';
            const consolidatedWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL');
            const nonSimpleWhs = consolidatedWhs.filter((wh: any) => !isSimpleWarehouseName((wh.name || '').toUpperCase()));
            const effectiveWhs = isCami ? nonSimpleWhs : consolidatedWhs;
            const totalStock = isCami
              ? effectiveWhs.reduce((s: number, wh: any) => s + (p.stock_by_wh?.[wh.id] || 0), 0)
              : getConsolidatedStockForFilter(p, warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL');
            const totalSales = effectiveWhs.reduce((s: number, wh: any) => {
              const wid = String(wh.id);
              return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[wh.id] || 0));
            }, 0);
            const avgCov = getCoverageDaysFromVisibleStock(totalStock, totalSales, salesPeriodDays);
            const totalMin = visibleWarehouses.reduce((s: number, wh: any) => s + (p.orderpoints_by_wh?.[String(wh.id)]?.min || 0), 0);
            const totalMax = visibleWarehouses.reduce((s: number, wh: any) => s + (p.orderpoints_by_wh?.[String(wh.id)]?.max || 0), 0);
            // ABC T: para grupos ANDYS/NUBA usa el Pareto consolidado del grupo (coherente con VTA T / COV T y las salas).
            // TOTAL_ALL (mapa null) cae al ABC global del backend. displayAbc resuelve E/'-' sin ventas, igual que las salas.
            const consolidatedAbcCat = consolidatedAbcByProduct ? (consolidatedAbcByProduct[String(p.id)] || '') : getAbcGlobal(p, salesPeriodDays);
            const abc = displayAbc(consolidatedAbcCat, totalStock);
            return (
              <React.Fragment key="consolidated">
                <td
                  className={`px-4 py-2 text-center w-[85px] min-w-[85px] border-l-2 relative sticky z-10 ${isTotalAll ? 'bg-slate-950 border-indigo-500/30' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'bg-slate-950 border-emerald-500/30' : 'bg-slate-950 border-amber-500/30'}`}
                  style={getTransferStickyLeftStyle(0)}
                >
                  <div className={`absolute inset-0 opacity-20 pointer-events-none ${isTotalAll ? 'bg-gradient-to-r from-indigo-500/20 to-transparent' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'bg-gradient-to-r from-emerald-500/20 to-transparent' : 'bg-gradient-to-r from-amber-500/20 to-transparent'}`}></div>
                  <span
                    onClick={(isCami && onShowStock && totalStock > 0) ? (e) => { e.stopPropagation(); onShowStock(p) } : undefined}
                    title={(isCami && totalStock > 0) ? 'Ver en qué salas hay stock' : undefined}
                    className={`text-[13px] font-black font-mono relative z-10 ${(isCami && totalStock > 0) ? 'cursor-pointer hover:underline decoration-dotted underline-offset-4' : ''} ${totalStock <= 0 ? 'text-slate-700' : (isTotalAll ? 'text-indigo-400 drop-shadow-[0_0_8px_rgba(99,102,241,0.3)]' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-400 drop-shadow-[0_0_8px_rgba(52,211,153,0.3)]' : 'text-amber-400 drop-shadow-[0_0_8px_rgba(251,191,36,0.3)]')}`}>{Math.round(totalStock)}</span>
                </td>
                {showExtraSales && (
                  <td
                    className="px-1 py-2 text-center w-[52px] min-w-[52px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.sales)}
                  >
                    <div className="flex flex-col items-center gap-0.5 relative z-10">
                      <span
                        onClick={(isCami && onShowSalesTotal && totalSales > 0) ? (e) => { e.stopPropagation(); onShowSalesTotal(p, salesPeriodDays) } : undefined}
                        title={(isCami && totalSales > 0) ? 'Ver en qué salas hay ventas' : undefined}
                        className={`text-[10px] font-black text-white ${(isCami && totalSales > 0) ? 'cursor-pointer hover:underline decoration-dotted underline-offset-2' : ''}`}>{Math.round(totalSales)}</span>
                      <span className={`text-[6px] uppercase font-black tracking-tighter ${isTotalAll ? 'text-indigo-500/60' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-500/60' : 'text-amber-500/60'}`}>{salesPeriodDays}D VTA</span>
                    </div>
                  </td>
                )}
                {showExtraCoverage && (
                  <td
                    className="px-1 py-1.5 text-center w-[55px] min-w-[55px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.coverage)}
                  >
                    {(() => {
                      const covMonths = avgCov !== null ? Math.round((avgCov / 30) * 10) / 10 : null;
                      const displayVal = isCami ? (avgCov === null ? null : covMonths) : avgCov;
                      const displayLabel = isCami ? 'Meses' : 'Días';
                      const colorClass = avgCov === null ? "bg-slate-800/70 border-slate-700 text-slate-400" : avgCov < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" : avgCov < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" : "bg-emerald-500/10 border-emerald-500/20 text-emerald-500";
                      return (
                        <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border relative z-10 ${colorClass}`}>
                          <span className={`${displayVal === null ? 'text-[7px]' : 'text-[10px]'} font-black`}>{displayVal === null ? 'SIN VENTAS' : displayVal}</span>
                          {displayVal !== null && <span className="text-[8px] uppercase tracking-tighter opacity-70">{displayLabel}</span>}
                        </div>
                      );
                    })()}
                  </td>
                )}
                {showExtraABC && (
                  <td
                    className="px-1 py-2 text-center w-[48px] min-w-[48px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.abc)}
                  >
                    <span className={`text-[9px] font-black px-1.5 py-0.5 rounded-full border relative z-10 ${abc === 'A' ? 'bg-amber-500/10 border-amber-500/30 text-amber-500' : abc === 'B' ? 'bg-slate-800 border-slate-700 text-slate-300' : 'bg-slate-900 border-slate-800 text-slate-500 blur-[0.3px]'}`}>{abc}</span>
                  </td>
                )}
                {showExtraXYZ && (() => {
                  const cxyz = (xyzByProduct && xyzByProduct[String(p.id)] !== undefined)
                    ? xyzByProduct[String(p.id)] : getXyz(p, salesPeriodDays);
                  return (
                  <td
                    className="px-1 py-2 text-center w-[48px] min-w-[48px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.xyz)}
                  >
                    <span title={`XYZ Variación (12 meses): X estable · Y media · Z errática`} data-chiptype="xyz" data-chipval={cxyz || '-'} className={`abc-chip text-[9px] font-black px-1.5 py-0.5 rounded-full border relative z-10 ${
                      cxyz === 'X' ? 'bg-violet-500/20 border-violet-400/40 text-violet-300' :
                      cxyz === 'Y' ? 'bg-fuchsia-500/15 text-fuchsia-300 border-fuchsia-500/30' :
                      cxyz === 'Z' ? 'bg-rose-500/15 text-rose-300 border-rose-500/30' :
                        'bg-slate-900 text-slate-600 border-slate-800'}`}>{cxyz || '-'}</span>
                  </td>
                  );
                })()}
                {showMinMax && (
                  <td
                    className="px-1 py-2 text-center w-[58px] min-w-[58px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.minMax)}
                  >
                    <div className="flex flex-col items-center gap-0 relative z-10">
                      <span className="text-[9px] font-black text-slate-400">{Math.round(totalMin)}/{Math.round(totalMax)}</span>
                      <span className="text-[5px] text-slate-600 uppercase font-black">M/M</span>
                    </div>
                  </td>
                )}
                {showCost && (
                  <td
                    className="px-1 py-2 text-center w-[50px] min-w-[50px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.cost)}
                  >
                    <div className="flex flex-col items-center px-1.5 relative z-10">
                      <span className="text-[9px] font-black text-slate-400">{p.cost_price?.toFixed(2) || '0.00'}</span>
                      <span className="text-[5px] text-violet-500/70 uppercase font-black">Costo</span>
                    </div>
                  </td>
                )}
                {showSalePrice && (
                  <td
                    className="px-1 py-2 text-center w-[50px] min-w-[50px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.salePrice)}
                  >
                    <div className="flex flex-col items-center px-1.5 relative z-10">
                      <span className="text-[9px] font-black text-slate-300">{p.sale_price?.toFixed(2) || '0.00'}</span>
                      <span className="text-[5px] text-violet-500/70 uppercase font-black">Precio</span>
                    </div>
                  </td>
                )}
{showMargin && (
                    <td
                      className="px-1 py-2 text-center w-[55px] min-w-[55px] relative sticky z-10 bg-slate-950"
                      style={getTransferStickyLeftStyle(consolidatedStickyOffsets.margin)}
                    >
                      <div className="flex flex-col items-center px-1.5 relative z-10">
                        {(() => {
                          const cost = p.cost_price || 0;
                          const sale = p.sale_price || 0;
                          const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
                          const isNegative = margin < 0;
                          return (
                            <>
                              <span className={`text-[9px] font-black ${isNegative ? 'text-rose-400' : 'text-emerald-400'}`}>
                                {margin.toFixed(1)}%
                              </span>
                              <span className="text-[5px] text-violet-500/70 uppercase font-black">Margen</span>
                            </>
                          );
                        })()}
                    </div>
                  </td>
                )}
                {showListPrice && (
                  <td
                    className="px-1 py-2 text-center w-[50px] min-w-[50px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.listPrice)}
                  >
                    <div className="flex flex-col items-center px-1.5 relative z-10">
                      <span className="text-[9px] font-black text-white">{p.list_price?.toFixed(2) || '0.00'}</span>
                      <span className="text-[5px] text-cyan-500/70 uppercase font-black">P.L</span>
                    </div>
                  </td>
                )}
                {showPrevListPrice && (
                  <td
                    className="px-1 py-2 text-center w-[50px] min-w-[50px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.prevListPrice)}
                  >
                    <div className="flex flex-col items-center px-1.5 relative z-10">
                      <span className="text-[9px] font-black text-white">{p.prev_list_price != null && p.prev_list_price > 0 ? p.prev_list_price.toFixed(2) : '—'}</span>
                      <span className="text-[5px] text-blue-500/70 uppercase font-black">P.A</span>
                    </div>
                  </td>
                )}
                {showPriceHistory && (
                  <td
                    className="px-1 py-2 text-center w-[60px] min-w-[60px] relative sticky z-10 bg-slate-950"
                    style={getTransferStickyLeftStyle(consolidatedStickyOffsets.priceHistory)}
                  >
                    <div className="flex flex-col items-center px-1.5 relative z-10">
                      <span className="text-[9px] font-black text-amber-300">{p.price_update_date || '—'}</span>
                      <span className="text-[5px] text-amber-500/70 uppercase font-black">F.Act</span>

                    </div>
                  </td>
                )}
                <td
                  className="p-0 w-[2px] min-w-[2px] sticky z-10 pointer-events-none bg-transparent"
                  style={getTransferStickyLeftStyle(consolidatedStickyOffsets.end)}
                ></td>
              </React.Fragment>
            );
          })()}
          {visibleWarehouses.map((wh: any) => {
            const wid = String(wh.id);
            const whName = (wh.name || '').toUpperCase();
            const isVirtual = !!wh._is_virtual;
            const targetStock = getDisplayedWarehouseStock(p, wh, warehouses);
            const isSimple = isSimpleWarehouseName(whName);
            const salesRaw = getWhSales(p, wh, salesPeriodDays);
            const whAbc = getAbcWh(p, wid, salesPeriodDays);
            const whCov = Math.min(999, getCoverageDaysFromVisibleStock(targetStock, salesRaw, salesPeriodDays) ?? 999);
            const whMin = p.orderpoints_by_wh?.[wid]?.min;
            const whMax = p.orderpoints_by_wh?.[wid]?.max;
            const whOrders = isVirtual
              ? (p.pending_orders || []).filter((o: any) => wh._constituent_ids.includes(o.warehouse_id))
              : (p.pending_orders || []).filter((o: any) => o.warehouse_id === wh.id);
            const totalPending = whOrders.reduce((acc: number, curr: any) => acc + curr.qty, 0);
            return (
              <React.Fragment key={wh.id}>
                {/* STK */}
                <td className={`px-4 py-2 text-center transition-all group relative border-l border-slate-800/30 ${isVirtual ? 'cursor-default' : 'hover:bg-emerald-500/5 cursor-pointer'}`}
                  onClick={() => !isVirtual && setTransferTargetWarehouse(wh.id)}
                >
                  <div className="flex flex-col items-center">
                    <span className={`text-[12px] font-black font-mono transition-colors ${targetStock <= 0 ? "text-slate-700" : "text-white"}`}>
                      {Math.round(targetStock)}
                    </span>
                  </div>
                  {totalPending > 0 && (
                    <div
                      className="absolute right-1 top-1 text-rose-500 cursor-help"
                      onMouseEnter={(e) => {
                        setActiveTooltip({
                          product: { ...p, filteredPendingOrders: whOrders },
                          x: e.clientX,
                          y: e.clientY
                        });
                      }}
                      onMouseMove={(e) => {
                        setActiveTooltip({
                          product: { ...p, filteredPendingOrders: whOrders },
                          x: e.clientX,
                          y: e.clientY
                        });
                      }}
                      onMouseLeave={() => setActiveTooltip(null)}
                    >
                      <Truck size={14} className="animate-pulse" />
                    </div>
                  )}
                </td>
                {/* PEDIDO */}
                {!isSimple && showPedidoTransito && (
                  <td className="px-1 py-2 text-center min-w-[48px] bg-orange-950/20">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-orange-300">{Math.round((p.pending_by_wh?.[wid]) || 0)}</span>
                      <span className="text-[6px] text-orange-600 uppercase">Pedido</span>
                    </div>
                  </td>
                )}
                {/* TRÁNSITO */}
                {!isSimple && showPedidoTransito && (
                  <td className="px-1 py-2 text-center min-w-[48px] bg-orange-950/10">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-orange-200">{Math.round((p.transit_in_by_wh?.[wid]) || 0)}</span>
                      <span className="text-[6px] text-orange-500 uppercase">Tránsito</span>
                    </div>
                  </td>
                )}
                {/* VTA */}
                {(!isSimple || isCami) && showExtraSales && (
                  <td
                    className={`px-1 py-2 text-center min-w-[52px] bg-cyan-950/30 transition-colors ${salesRaw > 0 ? 'cursor-pointer hover:bg-cyan-500/15' : ''}`}
                    onClick={() => salesRaw > 0 && onShowSales && onShowSales(p, wh, salesPeriodDays)}
                    title={salesRaw > 0 ? 'Ver detalle de ventas' : undefined}
                  >
                    <div className="flex flex-col items-center gap-0.5">
                      <span className="text-[10px] font-black text-cyan-300 underline decoration-dotted decoration-cyan-700/50 underline-offset-2">{Math.round(salesRaw)}</span>
                      <span className="text-[6px] text-cyan-700 uppercase font-black tracking-tighter">{salesPeriodDays}d</span>
                    </div>
                  </td>
                )}
                {/* COV */}
                {!isSimple && showExtraCoverage && (
                  <td className="px-1 py-1.5 text-center min-w-[55px] bg-emerald-950/30">
                    {(() => {
                      const covMonths = whCov < 999 ? Math.round((whCov / 30) * 10) / 10 : null;
                      const displayVal = isCami ? covMonths : (whCov < 999 ? whCov : null);
                      const displayLabel = isCami ? 'Meses' : 'Días';
                      const colorClass = whCov < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" : whCov < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" : "bg-emerald-500/10 border-emerald-500/20 text-emerald-500";
                      return (
                        <div className={`inline-flex flex-col items-center gap-0.5 px-2 py-1 rounded-lg border ${colorClass}`}>
                          <span className={`${displayVal === null ? 'text-[7px]' : 'text-[10px]'} font-black`}>{displayVal === null ? 'SIN VENTAS' : displayVal}</span>
                          {displayVal !== null && <span className="text-[8px] uppercase tracking-tighter opacity-70">{displayLabel}</span>}
                        </div>
                      );
                    })()}
                  </td>
                )}
                {/* ABC */}
                {!isSimple && showExtraABC && (() => { const dispWhAbc = displayAbc(whAbc, targetStock); return (
                  <td className="px-1 py-2 text-center min-w-[48px] bg-indigo-950/30">
                    <span className={`text-[9px] font-black px-1 rounded border ${dispWhAbc === 'A' ? 'bg-amber-500/20 border-amber-500/30 text-amber-500' : dispWhAbc === 'B' ? 'light-contrast-abc-b bg-slate-700 border-slate-600 text-slate-300' : 'bg-slate-900 border-slate-700 text-slate-500'}`}>
                      {dispWhAbc}
                    </span>
                  </td>
                ); })()}
                {/* MIN/MAX */}
                {!isSimple && showMinMax && (
                  <td className="px-1 py-2 text-center min-w-[58px] bg-slate-800/20">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-slate-300">
                        {whMin !== undefined ? Math.round(whMin) : '-'}/{whMax !== undefined ? Math.round(whMax) : '-'}
                      </span>
                      <span className="text-[6px] text-slate-600 uppercase">min/max</span>
                    </div>
                  </td>
                )}
                {/* MIN/MAX CALCULADO (ATI-PA-INV-003) — separado del nativo de Odoo arriba */}
                {!isSimple && showCalcMinMax && (() => { const calc = getCalcMinMaxWh(p, wid); return (
                  <td className="px-1 py-2 text-center min-w-[58px] bg-teal-950/20">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-teal-300">
                        {calc ? `${Math.round(calc.min)}/${Math.round(calc.max)}` : '-/-'}
                      </span>
                      <span className="text-[6px] text-teal-600 uppercase">mín/máx calc.</span>
                    </div>
                  </td>
                ); })()}
                {/* STOCK SEGURIDAD CALCULADO (ATI-PA-INV-003) */}
                {!isSimple && showCalcSafetyStock && (() => { const calc = getCalcMinMaxWh(p, wid); return (
                  <td className="px-1 py-2 text-center min-w-[50px] bg-amber-950/20">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-amber-300">
                        {calc ? Math.round(calc.safetyStock) : '-'}
                      </span>
                      <span className="text-[6px] text-amber-600 uppercase">stock seg.</span>
                    </div>
                  </td>
                ); })()}
                {/* COSTO */}
                {!isSimple && showCost && (
                  <td className="px-1 py-2 text-center min-w-[50px] bg-violet-950/10">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-violet-300">{p.cost_price?.toFixed(2) || '0.00'}</span>
                      <span className="text-[6px] text-violet-600 uppercase">Costo</span>
                    </div>
                  </td>
                )}
                {/* PRECIO */}
                {!isSimple && showSalePrice && (
                  <td className="px-1 py-2 text-center min-w-[50px] bg-fuchsia-950/10">
                    <div className="flex flex-col items-center gap-0">
                      {(() => {
                        const effectivePrice = p.sale_price_by_wh?.[wid] ?? p.sale_price;
                        const hasCustom = !!p.sale_price_by_wh?.[wid];
                        return (
                          <>
                            <span className={`text-[9px] font-black ${hasCustom ? 'text-amber-300' : 'text-fuchsia-300'}`}>
                              {effectivePrice?.toFixed(2) || '0.00'}
                            </span>
                            <span className="text-[6px] text-fuchsia-600 uppercase">
                              {hasCustom ? 'P.Lista' : 'Precio'}
                            </span>
                          </>
                        );
                      })()}
                    </div>
                  </td>
                )}
                {/* MARGEN */}
                {!isSimple && showMargin && (
                  <td className="px-1 py-2 text-center min-w-[55px] bg-pink-950/10">
                    <div className="flex flex-col items-center gap-0">
                      {(() => {
                        const cost = p.cost_price || 0;
                        const sale = p.sale_price_by_wh?.[wid] ?? p.sale_price ?? 0;
                        const margin = sale > 0 ? ((sale - cost) / sale) * 100 : 0;
                        const isNegative = margin < 0;
                        return (
                          <>
                            <span className={`text-[9px] font-black ${isNegative ? 'text-rose-400' : 'text-pink-300'}`}>
                              {margin.toFixed(1)}%
                            </span>
                            <span className="text-[6px] text-pink-600 uppercase">Margen</span>
                          </>
                        );
                      })()}
                    </div>
                  </td>
                )}
                {/* P. LISTA — solo en columna TOTAL, no en salas individuales */}
                {/* P. ANTERIOR — solo en columna TOTAL, no en salas individuales */}
                {/* F. ACTUALIZACIÓN — solo en columna TOTAL, no en salas individuales */}
              </React.Fragment>
            );
          })}
          {/* Total Mín/Máx y Stock de Seguridad CALCULADOS (ATI-PA-INV-003), sumando los
              valores CRUDOS (sin redondear) de cada sala visible y redondeando el total una
              sola vez — igual regla que el export Odoo, para no inflar sumando ya-redondeados. */}
          {(showCalcMinMax || showCalcSafetyStock) && (() => {
            let totalMinRaw = 0, totalMaxRaw = 0, totalSsRaw = 0, hasAnyWh = false;
            for (const wh of visibleWarehouses) {
              const calc = getCalcMinMaxWh(p, String(wh.id));
              if (!calc) continue;
              totalMinRaw += calc.minRaw; totalMaxRaw += calc.maxRaw; totalSsRaw += calc.safetyStockRaw;
              hasAnyWh = true;
            }
            const defaultCode = p?.default_code || '';
            const totalMin = hasAnyWh ? roundMinMax(totalMinRaw, defaultCode, 0, 'min') : null;
            const totalMax = hasAnyWh ? roundMinMax(totalMaxRaw, defaultCode, 0, 'max') : null;
            const totalSs = hasAnyWh ? roundMinMax(totalSsRaw, defaultCode, 0, 'min') : null;
            return (
              <React.Fragment key="calc-minmax-total">
                {showCalcMinMax && (
                  <td className="px-1 py-2 text-center min-w-[58px] bg-teal-950/30 border-l border-teal-800/30">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-teal-300">
                        {hasAnyWh ? `${totalMin}/${totalMax}` : '-/-'}
                      </span>
                      <span className="text-[6px] text-teal-600 uppercase">mín/máx calc. T</span>
                    </div>
                  </td>
                )}
                {showCalcSafetyStock && (
                  <td className="px-1 py-2 text-center min-w-[50px] bg-amber-950/30">
                    <div className="flex flex-col items-center gap-0">
                      <span className="text-[9px] font-black text-amber-300">
                        {hasAnyWh ? totalSs : '-'}
                      </span>
                      <span className="text-[6px] text-amber-600 uppercase">stock seg. T</span>
                    </div>
                  </td>
                )}
              </React.Fragment>
            );
          })()}
        </>
      )
      }
    </tr >
  );
});

// Transfer analysis hierarchy (lógica flujograma traspaso): metadata por sala
// (empresa + regional + categoría/N°) → donantes candidatos derivados dinámicamente
// (misma EMPRESA y misma REGIONAL, orden dominante A→E luego N° asc) + almacén feeder.
// Warehouse IDs / codes from Odoo cache (stable): CEN=1, SCZ=2, SOP=3, PISO3=32,
// EACEN=30 (Expandia central LPZ), EALMV=35 (Expandia Velarde SCZ).
// Feeders por grupo (flujograma + reglas confirmadas):
// CEN('1') y SOP('3') son feeders UNIVERSALES con prioridad para TODA sala (cualquier
// región/empresa): se reconoce su stock sin importar La Paz/Cocha/Santa Cruz ni ATI/Expandia.
// Para salas Expandia, su central propio (EACEN/EALMV) queda de respaldo tras CEN/SOP.
const CEN_SOP = ['1', '3']              // NUBA ATI LPZ + Sucre + Expandia CBA → CEN, SOP
const CEN_PISO3_SOP = ['1', '32', '3']  // ANDYS → CEN, PISO3, SOP
const EACEN = ['1', '3', '30']          // Expandia LPZ → CEN, SOP, luego EACEN propio
const EALMV = ['1', '3', '35']          // Expandia SCZ → CEN, SOP, luego EALMV propio

type TransferEmpresa = 'ATI' | 'EXPANDIA' | 'ANDYS'
type TransferRegional = 'LPZ' | 'SCZ' | 'CBA' | 'SUC'
type SalaMeta = {
  sigla: string
  empresa: TransferEmpresa
  regional: TransferRegional
  cat: number   // A=1, B=2, C=3, D=4, E=5
  num: number   // N° dentro de la categoría (tabla del flujograma)
  almacenIds: string[]  // feeder(s) en orden
}
// cat/num = orden de la tabla del flujograma (imagen entregada por el usuario).
const SALA_META: Record<string, SalaMeta> = {
  // SALAS A
  '11': { sigla: 'N21',   empresa: 'ATI',      regional: 'LPZ', cat: 1, num: 1, almacenIds: CEN_SOP },
  '48': { sigla: 'ENAME', empresa: 'EXPANDIA', regional: 'CBA', cat: 1, num: 2, almacenIds: CEN_SOP },
  '37': { sigla: 'ENVEN', empresa: 'EXPANDIA', regional: 'SCZ', cat: 1, num: 3, almacenIds: EALMV },
  '24': { sigla: 'NPRA',  empresa: 'ATI',      regional: 'LPZ', cat: 1, num: 4, almacenIds: CEN_SOP },
  '31': { sigla: 'ENMUL', empresa: 'EXPANDIA', regional: 'LPZ', cat: 1, num: 5, almacenIds: EACEN },
  '4':  { sigla: 'SM',    empresa: 'ANDYS',    regional: 'LPZ', cat: 1, num: 1, almacenIds: CEN_PISO3_SOP },
  // SALAS B
  '50': { sigla: 'N06',   empresa: 'EXPANDIA', regional: 'LPZ', cat: 2, num: 1, almacenIds: EACEN },
  '5':  { sigla: 'OBR',   empresa: 'ANDYS',    regional: 'LPZ', cat: 2, num: 2, almacenIds: CEN_PISO3_SOP },
  '47': { sigla: 'ENMC',  empresa: 'EXPANDIA', regional: 'LPZ', cat: 2, num: 3, almacenIds: EACEN },
  '19': { sigla: 'NSH',   empresa: 'ATI',      regional: 'LPZ', cat: 2, num: 3, almacenIds: CEN_SOP },
  '15': { sigla: 'NSUC',  empresa: 'ATI',      regional: 'SUC', cat: 2, num: 4, almacenIds: CEN_SOP },
  '40': { sigla: 'ENBEN', empresa: 'EXPANDIA', regional: 'SCZ', cat: 2, num: 5, almacenIds: EALMV },
  '38': { sigla: 'ENEQP', empresa: 'EXPANDIA', regional: 'SCZ', cat: 2, num: 6, almacenIds: EALMV },
  '51': { sigla: 'ENPM',  empresa: 'EXPANDIA', regional: 'LPZ', cat: 2, num: 7, almacenIds: EACEN },
  // SALAS C
  '44': { sigla: 'ENCNB', empresa: 'EXPANDIA', regional: 'LPZ', cat: 3, num: 1, almacenIds: EACEN },
  '13': { sigla: 'NCOR',  empresa: 'ATI',      regional: 'LPZ', cat: 3, num: 2, almacenIds: CEN_SOP },
  '6':  { sigla: 'ACH',   empresa: 'ANDYS',    regional: 'LPZ', cat: 3, num: 3, almacenIds: CEN_PISO3_SOP },
  '45': { sigla: 'ENSMC', empresa: 'EXPANDIA', regional: 'CBA', cat: 3, num: 3, almacenIds: CEN_SOP },
  '33': { sigla: 'ENVEL', empresa: 'EXPANDIA', regional: 'SCZ', cat: 3, num: 4, almacenIds: EALMV },
  // Nueva sala (2026-09-11, sin categoría del flujograma aún): se ubica como donante de
  // menor prioridad dentro de EXPANDIA/SCZ (después de ENVEL) hasta que se confirme su
  // categoría real en el documento de traspasos.
  '52': { sigla: 'ENCNS', empresa: 'EXPANDIA', regional: 'SCZ', cat: 3, num: 5, almacenIds: EALMV },
  // SALAS D / E
  // '46' YYP (YAM YAM POTOSI) sacada de Stock Pro 2026-10-30 — ver HIDDEN_WAREHOUSE_IDS.
  '29': { sigla: 'YYS',   empresa: 'ANDYS',    regional: 'LPZ', cat: 5, num: 5, almacenIds: CEN_PISO3_SOP },
}
const TRANSFER_SALA_IDS = Object.keys(SALA_META)
const TRANSFER_SALA_ORDER = new Map(TRANSFER_SALA_IDS.map((id, index) => [id, index]))
// Donantes candidatos por sala: misma empresa + misma regional (excluye la propia),
// ordenados dominante-primero (cat asc, luego N° asc). Fija el bug de EXPANDIA:
// los traspasos nunca cruzan regional ni empresa.
const DONOR_CANDIDATES: Record<string, string[]> = (() => {
  const out: Record<string, string[]> = {}
  for (const r of TRANSFER_SALA_IDS) {
    const m = SALA_META[r]
    out[r] = TRANSFER_SALA_IDS
      .filter(s => s !== r && SALA_META[s].empresa === m.empresa && SALA_META[s].regional === m.regional)
      .sort((a, b) => SALA_META[a].cat - SALA_META[b].cat || SALA_META[a].num - SALA_META[b].num)
  }
  return out
})()

// Warehouses viejos migrados (ver LEGACY_WAREHOUSE_MERGE): se excluyen del selector de sucursales.
const OBSOLETE_WAREHOUSE_IDS = Object.keys(LEGACY_WAREHOUSE_MERGE).map(Number)
// Sucursales cerradas sin sucesora (no aplica LEGACY_WAREHOUSE_MERGE porque no hay a dónde
// fusionar su histórico): se excluyen del selector igual que las migradas.
const HIDDEN_WAREHOUSE_IDS = [
  7,  // NUBA LOS PINOS (code NPIN) — sucursal cerrada
  2,  // ALMACEN SANTA CRUZ (code SCZ) — almacén cerrado, sin stock
  46, // YAM YAM POTOSI (code YYP) — sacada de Stock Pro 2026-10-30
]

function App() {
  const [products, setProducts] = useState<Product[]>([])
  const [warehouses, setWarehouses] = useState<any[]>([])
  const [selectedWarehouseId, setSelectedWarehouseId] = useState<number | null>(() => {
    const savedView = localStorage.getItem('stock_app_view');
    const savedWarehouseId = localStorage.getItem('stock_selected_warehouse');
    const savedColumnFilter = localStorage.getItem('stock_filter_wh_column');

    // En modo consolidado (TOTAL_ALL / All / TOTAL_NUBA / TOTAL_ANDYS) siempre VISTA GLOBAL
    if (
      savedColumnFilter === 'TOTAL_ALL' ||
      savedColumnFilter === 'All' ||
      savedColumnFilter === 'TOTAL_NUBA' ||
      savedColumnFilter === 'TOTAL_ANDYS'
    ) {
      return null;
    }

    // If we're in transfers view and have a saved warehouse, restore it
    if (savedView === 'transfers' && savedWarehouseId) {
      const parsed = parseInt(savedWarehouseId, 10);
      return isNaN(parsed) ? null : parsed;
    }
    return null;
  })

  // Save selectedWarehouseId to localStorage when it changes
  useEffect(() => {
    if (selectedWarehouseId !== null) {
      localStorage.setItem('stock_selected_warehouse', selectedWarehouseId.toString());
    }
  }, [selectedWarehouseId]);
  const prevWarehouseIdRef = useRef<number | null>(null)
  const initialWarehouseGroupDefaultAppliedRef = useRef(false)
  // Ref to track sync-polling timer — prevents multiple timers from accumulating
  const syncPollTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const isFetchingRef = useRef(false)
  // Versión (mtime) del cache que ya está cargado en esta pestaña. El endpoint liviano
  // /api/sync/status la compara para refrescar los productos al terminar el sync automático.
  const loadedCacheVersionRef = useRef<string | null>(null)

  // Loading & Global Stats
  const [loading, setLoading] = useState(true)
  const [isSyncing, setIsSyncing] = useState(false)
  const [lastUpdate, setLastUpdate] = useState<string | null>(null)
  const [nextSync, setNextSync] = useState<string | null>(null)
  const [globalStats, setGlobalStats] = useState<any>(null)
  // Tooltip Logic with Delay
  const tooltipTimeoutRef = useRef<any>(null)

  const handleTooltipAction = useCallback((data: any) => {
    if (data) {
      if (tooltipTimeoutRef.current) clearTimeout(tooltipTimeoutRef.current)
      setActiveTooltip(data)
    } else {
      tooltipTimeoutRef.current = setTimeout(() => setActiveTooltip(null), 300)
    }
  }, [])

  const [abcSummary, setAbcSummary] = useState<ABCSummary | null>(null)

  // Filters
  const [productSearchTerm, setProductSearchTerm] = useState(() => localStorage.getItem('stock_filter_search') || '')
  const [debouncedProductSearch, setDebouncedProductSearch] = useState('')
  const [transferSearchTerm, setTransferSearchTerm] = useState(() => localStorage.getItem('transfer_filter_search') || '')
  const [debouncedTransferSearch, setDebouncedTransferSearch] = useState('')
  const [savedSearchTerms, setSavedSearchTerms] = useState<string[]>(() => {
    try { return JSON.parse(localStorage.getItem('cami_saved_searches') || '[]') } catch { return [] }
  })

  // Debounce search terms
  useEffect(() => {
    const timer = setTimeout(() => setDebouncedProductSearch(productSearchTerm), 150);
    return () => clearTimeout(timer);
  }, [productSearchTerm]);

  useEffect(() => {
    const timer = setTimeout(() => setDebouncedTransferSearch(transferSearchTerm), 150);
    return () => clearTimeout(timer);
  }, [transferSearchTerm]);

  useEffect(() => {
    const timer = setTimeout(() => setDebouncedTransferSearch(transferSearchTerm), 150);
    return () => clearTimeout(timer);
  }, [transferSearchTerm]);
  const [selectedProductIds, setSelectedProductIds] = useState<number[]>(() => {
    const values = loadMultiFilter('stock_filter_selected_products')
      .map((value) => Number(value))
      .filter((value) => Number.isFinite(value))
    return Array.from(new Set(values))
  })
  const [providerSearchTerm, setProviderSearchTerm] = useState('')
  const [selectedProvider, setSelectedProvider] = useState<string[]>(() => loadMultiFilter('stock_filter_provider'))

  const [showOnlyDeficient, setShowOnlyDeficient] = useState(() => localStorage.getItem('stock_filter_deficient') === 'true')
  const [showOnlyPending, setShowOnlyPending] = useState(() => localStorage.getItem('stock_filter_pending') === 'true')
  const [showOnlyOutOfStock, setShowOnlyOutOfStock] = useState(() => localStorage.getItem('stock_filter_out_of_stock') === 'true') // Quiebre Sin Pedido
  const [showOnlyOutOfStockWithPending, setShowOnlyOutOfStockWithPending] = useState(() => localStorage.getItem('stock_filter_out_of_stock_pending') === 'true') // Quiebre Con Pedido
  const [pendingDays, setPendingDays] = useState<number | null>(() => {
    const saved = localStorage.getItem('stock_filter_pending_days');
    return saved ? parseInt(saved) : null;
  })
  // Switch: when false (default), only products with has_activity=true are shown.
  // When true, ALL products are shown regardless of stock/sales activity.
  const [showAllProducts, setShowAllProducts] = useState(() => localStorage.getItem('stock_filter_show_all') === 'true')
  // Switch: when false (default), productos archivados en Odoo (active=False) se excluyen
  // de products/coberturas/traspasos y de la exportación. Cuando true, se revelan.
  const [showArchived, setShowArchived] = useState(() => localStorage.getItem('stock_filter_show_archived') === 'true')
  const showArchivedRef = useRef(showArchived)

  const [sortBy, setSortBy] = useState<string | null>(null)
  const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>('asc')

  const [selectedCategory, setSelectedCategory] = useState<string[]>(() => loadMultiFilter('stock_filter_abc'))
  const [selectedOrigin, setSelectedOrigin] = useState<string[]>(() => loadMultiFilter('stock_filter_origin'))
  const [selectedStatus, setSelectedStatus] = useState<string>(() => localStorage.getItem('stock_filter_status') || 'All')
  const [selectedCoverage, setSelectedCoverage] = useState<CoverageFilterOption[]>(() => loadCoverageFilter('stock_filter_coverage'))

  // New Filters
  const [selectedProductType, setSelectedProductType] = useState<string>(() => localStorage.getItem('stock_filter_type') || 'All')
  const [selectedBrand, setSelectedBrand] = useState<string>(() => localStorage.getItem('stock_filter_brand') || 'All')
  const [selectedProductCategory, setSelectedProductCategory] = useState<string[]>(() => loadMultiFilter('stock_filter_category'))
  const [selectedTag, setSelectedTag] = useState<string[]>(() => loadMultiFilter('stock_filter_tag'))
  const [selectedCategoryStore, setSelectedCategoryStore] = useState<string[]>(() => loadMultiFilter('stock_filter_abc_store'))
  const [warehouseGroupFilter, setWarehouseGroupFilter] = useState<WarehouseBaseGroup>(() => (localStorage.getItem('stock_filter_wh_group') as any) || 'All')
  const [hiddenColumnWarehouseIds, setHiddenColumnWarehouseIds] = useState<Set<number>>(() => {
    try {
      const a = JSON.parse(localStorage.getItem('stock_hidden_wh_cols') || '[]')
      return new Set<number>(Array.isArray(a) ? a.map(Number) : [])
    } catch { return new Set<number>() }
  })
  const [warehouseColumnFilter, setWarehouseColumnFilter] = useState<WarehouseColumnFilter>(() => {
    const stored = localStorage.getItem('stock_filter_wh_column');
    // Migrate legacy 'All' (individual columns) → 'TOTAL_ALL' (consolidated global)
    return (stored === 'All' ? 'TOTAL_ALL' : stored as any) || 'TOTAL_ALL';
  })


  // Grouping State
  const [groupBy, setGroupBy] = useState<'type' | 'brand' | 'category' | null>(null)
  const [expandedGroups, setExpandedGroups] = useState<Record<string, boolean>>({})
  const [timer, setTimer] = useState(0) // Used to force refresh "Next sync in X min" every min


  // Auth States
  const [isAuthenticated, setIsAuthenticated] = useState(false)
  const [authChecking, setAuthChecking] = useState(true)

  // Theme State
  const [darkMode, setDarkMode] = useState(() => localStorage.getItem('stock_dark_mode') !== 'false')
  const toggleDarkMode = () => {
    setDarkMode(prev => {
      const next = !prev
      localStorage.setItem('stock_dark_mode', String(next))
      return next
    })
  }

  // Apply/remove class on root html element for light mode
  useEffect(() => {
    const root = document.documentElement
    if (darkMode) {
      root.classList.remove('light-mode')
    } else {
      root.classList.add('light-mode')
    }
  }, [darkMode])

  // UI States
  const [currentView, setCurrentView] = useState<'products' | 'transfers' | 'purchases' | 'transfer_analysis'>(() => {
    const saved = localStorage.getItem('stock_app_view');
    return (saved === 'products' || saved === 'transfers' || saved === 'purchases' || saved === 'transfer_analysis') ? saved as any : 'products';
  })

  // Save view to localStorage when it changes
  useEffect(() => {
    localStorage.setItem('stock_app_view', currentView);
  }, [currentView]);
  const [selectedProduct, setSelectedProduct] = useState<Product | null>(() => {
    try {
      const saved = localStorage.getItem('selected_product');
      return saved ? JSON.parse(saved) : null;
    } catch (e) { return null; }
  })
  const [showInTransitDetails, setShowInTransitDetails] = useState(() => localStorage.getItem('show_in_transit_details') === 'true')
  // 'table' | 'transit' | 'minmax'
  const [productDetailTab, setProductDetailTab] = useState<'table' | 'transit' | 'minmax'>('table')
  // For MinMax panel: selected warehouse id (string key of xyz_wh)
  const [minMaxWhId, setMinMaxWhId] = useState<string | null>(null)
  useEffect(() => {
    if (!selectedProduct) {
      setShowInTransitDetails(false);
      setProductDetailTab('table');
      setMinMaxWhId(null);
    }
  }, [selectedProduct]);
  const [showAbcSummary, setShowAbcSummary] = useState(false)
  const [activeTooltip, setActiveTooltip] = useState<{ product: Product, x: number, y: number } | null>(null)

  // AI Analysis States
  const [aiAnalysis, setAiAnalysis] = useState<string | null>(null)
  const [isAnalyzing, setIsAnalyzing] = useState(false)

  // Reset AI analysis when product changes
  useEffect(() => {
    setAiAnalysis(null)
  }, [selectedProduct?.id])

  const [transferAnalysisResult, setTransferAnalysisResult] = useState<string | null>(() => {
    const saved = localStorage.getItem('transfer_analysis_result');
    return (saved === "null" || saved === null) ? null : saved;
  })

  // Purchase Orders States
  const [purchaseOrders, setPurchaseOrders] = useState<any[]>([])
  const [purchasesLoading, setPurchasesLoading] = useState(false)
  const [purchasesError, setPurchasesError] = useState<string | null>(null)
  const [purchasesLoaded, setPurchasesLoaded] = useState(false)
  const [allOdooSuppliers, setAllOdooSuppliers] = useState<string[]>([])
  const [allSuppliersLoaded, setAllSuppliersLoaded] = useState(false)
  const [purchasesFilterState, setPurchasesFilterState] = useState<string>('all')
  const [purchasesSearch, setPurchasesSearch] = useState('')
  const [purchasesDateFrom, setPurchasesDateFrom] = useState('')
  const [purchasesDateTo, setPurchasesDateTo] = useState('')
  // Vista por orden (un pedido = una fila, con su proveedor), en el orden real en que
  // se hicieron los pedidos — NO agrupada/consolidada por proveedor (un mismo proveedor
  // aparece tantas veces como pedidos hizo, intercalado con los demás). Click en la fila
  // despliega los productos de ese pedido.
  const [purchasesVisibleOrderCount, setPurchasesVisibleOrderCount] = useState(500)
  const [purchasesExpandedOrders, setPurchasesExpandedOrders] = useState<Set<number>>(new Set())
  const togglePurchasesOrder = (orderId: number) => {
    setPurchasesExpandedOrders(prev => {
      const next = new Set(prev)
      if (next.has(orderId)) next.delete(orderId)
      else next.add(orderId)
      return next
    })
  }
  // Altura real del thead de la tabla de órdenes (medida, no hardcodeada) — el thead
  // de líneas de cada orden expandida se ancla "sticky" justo debajo de este, para que
  // al hacer scroll dentro de una orden abierta nunca se pierdan los nombres de columna
  // (bug reportado: al bajar desaparecían los encabezados de Cód. Barras/Descripción/...).
  const purchasesTheadRef = useRef<HTMLTableSectionElement>(null)
  const [purchasesTheadHeight, setPurchasesTheadHeight] = useState(0)
  useLayoutEffect(() => {
    const el = purchasesTheadRef.current
    if (!el) return
    const update = () => setPurchasesTheadHeight(el.getBoundingClientRect().height)
    update()
    const ro = new ResizeObserver(update)
    ro.observe(el)
    return () => ro.disconnect()
  }, [purchasesLoaded])

  // Purchase Analysis modal state
  const [showPurchaseAnalysisModal, setShowPurchaseAnalysisModal] = useState(false)
  // Transfer Hierarchy Analysis modal state
  const [showTransferHierarchyModal, setShowTransferHierarchyModal] = useState(false)
  const transferTrackingInputRef = useRef<HTMLInputElement>(null)
  const [isGeneratingTransferTracking, setIsGeneratingTransferTracking] = useState(false)
  type TransferStatus = 'NECESITA_TRASPASO' | 'FALLA_REGLA' | 'SIN_STOCK_ALMACEN' | 'EN_CAMINO' | 'SURTIR_ALMACEN' | 'COMPRAR_ATI'
  const [transferHierarchyStatusFilter, setTransferHierarchyStatusFilter] = useState<TransferStatus[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_status_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchySearch, setTransferHierarchySearch] = useState(() => localStorage.getItem('transfer_analysis_search') || '')
  // Modo del Análisis de Traspasos: 'cobertura' (cobertura regional, planilla Cobertura_Regional_NUBA)
  // es el análisis vigente; 'reglas' es el motor anterior por reglas Mín/Máx de Odoo.
  const [transferAnalysisMode, setTransferAnalysisMode] = useState<'cobertura' | 'reglas'>(() => (localStorage.getItem('transfer_analysis_mode') === 'reglas' ? 'reglas' : 'cobertura'))
  useEffect(() => { try { localStorage.setItem('transfer_analysis_mode', transferAnalysisMode) } catch { /* noop */ } }, [transferAnalysisMode])
  const [transferHierarchyVisibleCount, setTransferHierarchyVisibleCount] = useState(300)
  const [transferHierarchySalaFilter, setTransferHierarchySalaFilter] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_sala_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchySourceFilter, setTransferHierarchySourceFilter] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_source_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchyOrigenFilter, setTransferHierarchyOrigenFilter] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_origen_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchyProviderFilter, setTransferHierarchyProviderFilter] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_provider_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchyCaseFilter, setTransferHierarchyCaseFilter] = useState<number[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_case_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchySeverityFilter, setTransferHierarchySeverityFilter] = useState<RuleSeverity[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_severity_filter');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  })
  const [transferHierarchyOpenDropdown, setTransferHierarchyOpenDropdown] = useState<'none' | 'origen' | 'provider' | 'sala' | 'fuente' | 'estado' | 'caso' | 'severidad'>('none')
  const [transferHierarchySortBy, setTransferHierarchySortBy] = useState<'deficit' | 'stock' | 'producto' | 'sala' | 'barcode' | 'min' | 'pending' | 'source' | 'suggested' | 'receptor-sales' | 'donante-sales' | 'status' | 'provider'>(() => {
    const saved = localStorage.getItem('transfer_analysis_sort_by');
    return (saved as any) || 'deficit';
  })
  const [transferHierarchySortDir, setTransferHierarchySortDir] = useState<'asc' | 'desc' | 'none'>('desc')
  const [transferHierarchyVisibleCols, setTransferHierarchyVisibleCols] = useState<Set<TransferTableColumnKey>>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('transfer_analysis_visible_cols') || 'null')
      if (Array.isArray(saved)) return new Set(saved.filter((k: string) => (TRANSFER_TABLE_COLUMN_KEYS as string[]).includes(k)))
    } catch { /* noop */ }
    return new Set(TRANSFER_TABLE_COLUMN_KEYS)
  })
  const [transferColumnPickerOpen, setTransferColumnPickerOpen] = useState(false)
  const toggleTransferColumn = (key: TransferTableColumnKey) => {
    setTransferHierarchyVisibleCols(prev => {
      const next = new Set(prev)
      if (next.has(key)) next.delete(key)
      else next.add(key)
      try { localStorage.setItem('transfer_analysis_visible_cols', JSON.stringify(Array.from(next))) } catch { /* noop */ }
      return next
    })
  }
  const [paDateFrom, setPaDateFrom] = useState('')
  const [paDateTo, setPaDateTo] = useState('')
  const [paCategories, setPaCategories] = useState<string[]>([])
  const [paWarehouses, setPaWarehouses] = useState<string[]>([])
  const [paSuppliers, setPaSuppliers] = useState<string[]>([])
  const [paCategorySearch, setPaCategorySearch] = useState('')
  const [paSupplierSearch, setPaSupplierSearch] = useState('')
  const [paWarehouseSearch, setPaWarehouseSearch] = useState('')
  const [paStep, setPaStep] = useState<1 | 2>(1)
  const [paCoverage, setPaCoverage] = useState<Record<string, string>>({})       // días objetivo de TRASPASO entre salas, por ABC
  const [paPurchaseFactor, setPaPurchaseFactor] = useState<Record<string, string>>({})  // factor de COMPRA (× máximo calculado), por ABC
  const [paIncludeTransfers, setPaIncludeTransfers] = useState(true)  // true = "Con traspaso" (default, comportamiento actual), false = "Sin traspaso"
  const [paShowSalaColumns, setPaShowSalaColumns] = useState(true)  // true = Sug/Cob por sala + Total (default), false = solo Total
  const [paExporting, setPaExporting] = useState(false)

  const [showExtraABC, setShowExtraABC] = useState(() => localStorage.getItem('stock_extra_abc') !== 'false')
  // Selección de cuáles de los 4 chips ABC mostrar en la celda de producto (multi-select).
  const [visibleAbc, setVisibleAbc] = useState<{ global: boolean; filtro: boolean; ventas: boolean; margen: boolean; xyz: boolean }>(() => {
    // El chip "Global" (ABC de toda la empresa) confundía con el filtro de unidad de
    // negocio/salas activo (p.ej. Andys mostraba el ABC global, no el de sus salas).
    // "Filtro Salas" ya calcula el ABC correcto por scope — pasa a venir encendido por
    // defecto. Migración de un solo uso: para navegadores con preferencia ya guardada
    // (filtro:false explícito, escrito por el default anterior) forzamos filtro=true
    // una vez; toggles posteriores del usuario se respetan con normalidad.
    const FILTRO_DEFAULT_MIGRATED_KEY = 'stock_visible_abc_filtro_migrated_v1'
    let migrated = false
    try { migrated = localStorage.getItem(FILTRO_DEFAULT_MIGRATED_KEY) === 'true' } catch { /* noop */ }
    let result = { global: true, filtro: true, ventas: true, margen: true, xyz: true }
    try {
      const v = JSON.parse(localStorage.getItem('stock_visible_abc') || 'null')
      if (v && typeof v === 'object') {
        result = { global: !!v.global, filtro: migrated ? !!v.filtro : true, ventas: !!v.ventas, margen: !!v.margen, xyz: v.xyz === undefined ? true : !!v.xyz }
      }
    } catch { /* noop */ }
    if (!migrated) {
      try { localStorage.setItem(FILTRO_DEFAULT_MIGRATED_KEY, 'true') } catch { /* noop */ }
    }
    return result
  })
  const [abcMenuOpen, setAbcMenuOpen] = useState(false)
  // XYZ ahora vive SOLO como chip en el menú ABC (visibleAbc.xyz). La columna XYZ T
  // separada se eliminó (era redundante con el chip) → showExtraXYZ siempre false.
  const showExtraXYZ = false
  const [showExtraCoverage, setShowExtraCoverage] = useState(() => localStorage.getItem('stock_extra_coverage') === 'true')
  const [showExtraSales, setShowExtraSales] = useState(() => localStorage.getItem('stock_extra_sales') === 'true')
  const [showMinMax, setShowMinMax] = useState(() => localStorage.getItem('stock_extra_minmax') === 'true')
  const [showCalcMinMax, setShowCalcMinMax] = useState(() => localStorage.getItem('stock_extra_calc_minmax') === 'true')
  const [showCalcSafetyStock, setShowCalcSafetyStock] = useState(() => localStorage.getItem('stock_extra_calc_ss') === 'true')
  const [showCost, setShowCost] = useState(() => localStorage.getItem('stock_extra_cost') === 'true')
  const [showSalePrice, setShowSalePrice] = useState(() => localStorage.getItem('stock_extra_saleprice') === 'true')
  const [showMargin, setShowMargin] = useState(() => localStorage.getItem('stock_extra_margin') === 'true')
  const [showListPrice, setShowListPrice] = useState(() => localStorage.getItem('stock_extra_listprice') === 'true')
  const [showPriceHistory, setShowPriceHistory] = useState(() => localStorage.getItem('stock_extra_price_history') === 'true')
  const [showPrevListPrice, setShowPrevListPrice] = useState(() => localStorage.getItem('stock_extra_prev_listprice') === 'true')
  const [showPedidoTransito, setShowPedidoTransito] = useState(() => localStorage.getItem('stock_extra_pedido_transito') === 'true')
  // salesPeriodDays = ventana de ventas activa. Presets 30/90/180, o el nº de días
  // de un rango personalizado (customRange). Es el divisor de cobertura, por eso es number.
  const [salesPeriodDays, setSalesPeriodDays] = useState<number>(() => (Number(localStorage.getItem('stock_extra_sales_period')) || 30))
  // Rango de fechas personalizado para VENTAS + COBERTURA + ABC. null = preset.
  const [customRange, setCustomRange] = useState<{ from: string; to: string; days: number } | null>(null)
  const customRangeRef = useRef(customRange); customRangeRef.current = customRange
  // Mapa de ventas netas del rango: pid -> whid -> qty (del backend /api/sales_by_range)
  const customRangeSalesRef = useRef<Record<string, Record<string, number>>>({})
  // Salas visibles usadas en el rango (para re-aplicar tras un sync sin recalcular las 40).
  const customRangeWidsRef = useRef<string[]>([])
  // Ids de producto realmente consultados en la última llamada a /api/sales_by_range.
  // null = se consultó el catálogo completo (sin filtro) → ausente del mapa = venta real 0.
  const customRangeScopeIdsRef = useRef<Set<string> | null>(null)
  // Productos crudos del cache (sin transformar) — base para re-aplicar el rango tras un sync.
  const cacheProductsRef = useRef<Product[]>([])
  const [salesRangeLoading, setSalesRangeLoading] = useState(false)
  const [salesRangeError, setSalesRangeError] = useState<string | null>(null)
  const [showSalesRangePicker, setShowSalesRangePicker] = useState(false)
  const [rangeDraftFrom, setRangeDraftFrom] = useState('')
  const [rangeDraftTo, setRangeDraftTo] = useState('')
  // Fecha de hoy (local, YYYY-MM-DD) — tope de los calendarios del rango. "Desde" ya NO se
  // limita a la fecha de "Hasta" (eso dejaba el calendario trabado en el mes de "Hasta",
  // p.ej. septiembre); si "Desde" queda después de "Hasta", "Hasta" pasa a hoy.
  const todayLocalISO = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}` }
  // Modal de detalle de ventas por sucursal (al clickar la celda VTA)
  const [salesDetail, setSalesDetail] = useState<{
    product: any; warehouseName: string; loading: boolean;
    data: { days: number; total: number; count: number; last_sold: string | null; lines: { date: string; qty: number; ref: string; warehouse: string | null }[] } | null;
    error: string | null;
  } | null>(null)

  const openSalesDetail = useCallback((p: any, wh: any, periodDays: number) => {
    const ids: number[] = wh._constituent_ids ? wh._constituent_ids : [wh.id]
    setSalesDetail({ product: p, warehouseName: wh.name || '', loading: true, data: null, error: null })
    const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
    fetch(`/api/sales_detail/${p.id}?warehouse_ids=${ids.join(',')}&days=${periodDays}`, { headers: { 'X-Token': token } })
      .then(r => r.json())
      .then(data => {
        if (data?.error) { setSalesDetail(prev => prev ? { ...prev, loading: false, error: data.error } : prev); return }
        setSalesDetail(prev => prev ? { ...prev, loading: false, data } : prev)
      })
      .catch(() => setSalesDetail(prev => prev ? { ...prev, loading: false, error: 'No se pudo cargar el detalle de ventas' } : prev))
  }, [])

  // Modal Cami: en qué salas hay stock (cálculo local desde stock_by_wh)
  const [stockDetail, setStockDetail] = useState<{ product: any; rows: { name: string; stock: number }[]; totalExcl: number; totalIncl: number } | null>(null)
  const [stockDetailIncludeStorage, setStockDetailIncludeStorage] = useState(false)
  const openStockDetail = useCallback((p: any) => {
    const rows = warehouses
      .filter((w: any) => w.id != null && (w.name || '').toUpperCase() !== 'VISTA GLOBAL')
      .map((w: any) => ({ name: w.name || '', stock: Math.round(p.stock_by_wh?.[w.id] || 0) }))
      .filter((r: any) => r.stock > 0)
      .sort((a: any, b: any) => b.stock - a.stock)
    const totalExcl = rows.filter((r: any) => !isSimpleWarehouseName(r.name.toUpperCase())).reduce((s: number, r: any) => s + r.stock, 0)
    const totalIncl = rows.reduce((s: number, r: any) => s + r.stock, 0)
    setStockDetail({ product: p, rows, totalExcl, totalIncl })
  }, [warehouses])

  // Modal Cami: en qué salas hay ventas (según ventana 30/90/180 o rango custom)
  const [salesTotalDetail, setSalesTotalDetail] = useState<{ product: any; rows: { name: string; sales: number }[]; totalExcl: number; totalIncl: number; days: number } | null>(null)
  const [salesDetailIncludeStorage, setSalesDetailIncludeStorage] = useState(false)
  const openSalesTotalDetail = useCallback((p: any, days: number) => {
    const rows = warehouses
      .filter((w: any) => w.id != null && (w.name || '').toUpperCase() !== 'VISTA GLOBAL')
      .map((w: any) => ({ name: w.name || '', sales: Math.round(getWhSales(p, w, days)) }))
      .filter((r: any) => r.sales > 0)
      .sort((a: any, b: any) => b.sales - a.sales)
    const totalExcl = rows.filter((r: any) => !isSimpleWarehouseName(r.name.toUpperCase())).reduce((s: number, r: any) => s + r.sales, 0)
    const totalIncl = rows.reduce((s: number, r: any) => s + r.sales, 0)
    setSalesTotalDetail({ product: p, rows, totalExcl, totalIncl, days })
  }, [warehouses])

  const salesPeriodDebounceRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const setSalesPeriodDaysDebounced = useCallback((days: 30 | 90 | 180) => {
    if (salesPeriodDebounceRef.current) clearTimeout(salesPeriodDebounceRef.current)
    salesPeriodDebounceRef.current = setTimeout(() => {
      // Volver a un preset descarta el rango personalizado y restaura el cache crudo.
      if (customRangeRef.current) {
        setCustomRange(null)
        if (cacheProductsRef.current.length) setProducts(filterArchived(cacheProductsRef.current, showArchivedRef.current))
      }
      setSalesPeriodDays(days)
      setDisplayLimitTransfer(200) // Reduce limit during transition to avoid overload
    }, 150)
  }, [])

  // Aplica un rango de fechas personalizado: consulta ventas netas en vivo a Odoo
  // (todo el catálogo, una sola consulta agregada) y reescribe el grid.
  const applySalesRange = useCallback(async (from: string, to: string, productIds?: number[], warehouseIds?: number[]) => {
    if (!from || !to) { setSalesRangeError('Selecciona ambas fechas'); return false }
    if (from > to) { setSalesRangeError('La fecha "desde" es posterior a "hasta"'); return false }
    setSalesRangeLoading(true)
    setSalesRangeError(null)
    const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
    // Acotar a los productos visibles acelera Odoo cuando hay filtro (pocos ids).
    // Con un universo grande (IN gigante) es más lento que pedir todo → se omite.
    const scopedIds = (productIds && productIds.length > 0 && productIds.length <= 1200) ? productIds : undefined
    // Acotar a las salas visibles en pantalla recorta mucho el escaneo de Odoo.
    const scopedWh = (warehouseIds && warehouseIds.length > 0) ? warehouseIds : undefined
    try {
      const res = await fetch('/api/sales_by_range', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify({ date_from: from, date_to: to, ...(scopedIds ? { product_ids: scopedIds } : {}), ...(scopedWh ? { warehouse_ids: scopedWh } : {}) }),
      })
      const data = await res.json()
      if (!res.ok || data?.error) throw new Error(data?.error || 'Error consultando ventas')
      const days = Number(data.days) || 1
      customRangeSalesRef.current = data.sales_by_wh || {}
      customRangeWidsRef.current = (warehouseIds || []).map(String)
      customRangeScopeIdsRef.current = scopedIds ? new Set(scopedIds.map(String)) : null
      const base = filterArchived(cacheProductsRef.current.length ? cacheProductsRef.current : products, showArchivedRef.current)
      setProducts(buildCustomRangeProducts(base, customRangeSalesRef.current, days, warehouses, customRangeWidsRef.current, customRangeScopeIdsRef.current))
      setCustomRange({ from, to, days })
      setSalesPeriodDays(days)
      setShowExtraSales(true)
      setShowSalesRangePicker(false)
      setDisplayLimitTransfer(200)
      try { localStorage.setItem('stock_sales_range', JSON.stringify({ from, to })) } catch { /* noop */ }
      return true
    } catch (e: any) {
      setSalesRangeError(e?.message || 'No se pudo cargar el rango de fechas')
      return false
    } finally {
      setSalesRangeLoading(false)
    }
  }, [products, warehouses])

  const clearSalesRange = useCallback(() => {
    setCustomRange(null)
    setSalesRangeError(null)
    if (cacheProductsRef.current.length) setProducts(filterArchived(cacheProductsRef.current, showArchivedRef.current))
    setSalesPeriodDays(Number(localStorage.getItem('stock_extra_sales_period')) || 30)
    try { localStorage.removeItem('stock_sales_range') } catch { /* noop */ }
  }, [])

  useEffect(() => { localStorage.setItem('stock_extra_abc', String(showExtraABC)); }, [showExtraABC]);
  useEffect(() => { localStorage.setItem('stock_visible_abc', JSON.stringify(visibleAbc)); }, [visibleAbc]);
  // Las columnas ABC por sucursal/consolidado (ABC T) siguen la opción "Global" del selector.
  useEffect(() => { setShowExtraABC(visibleAbc.global); }, [visibleAbc.global]);
  useEffect(() => { localStorage.setItem('stock_extra_coverage', String(showExtraCoverage)); }, [showExtraCoverage]);
  useEffect(() => { localStorage.setItem('stock_extra_sales', String(showExtraSales)); }, [showExtraSales]);
  useEffect(() => { localStorage.setItem('stock_extra_minmax', String(showMinMax)); }, [showMinMax]);
  useEffect(() => { localStorage.setItem('stock_extra_calc_minmax', String(showCalcMinMax)); }, [showCalcMinMax]);
  useEffect(() => { localStorage.setItem('stock_extra_calc_ss', String(showCalcSafetyStock)); }, [showCalcSafetyStock]);
  useEffect(() => { localStorage.setItem('stock_extra_cost', String(showCost)); }, [showCost]);
  useEffect(() => { localStorage.setItem('stock_extra_saleprice', String(showSalePrice)); }, [showSalePrice]);
  useEffect(() => { localStorage.setItem('stock_extra_margin', String(showMargin)); }, [showMargin]);
  useEffect(() => { localStorage.setItem('stock_extra_listprice', String(showListPrice)); }, [showListPrice]);
  useEffect(() => { localStorage.setItem('stock_extra_price_history', String(showPriceHistory)); }, [showPriceHistory]);
  useEffect(() => { localStorage.setItem('stock_extra_prev_listprice', String(showPrevListPrice)); }, [showPrevListPrice]);
  useEffect(() => { localStorage.setItem('stock_extra_pedido_transito', String(showPedidoTransito)); }, [showPedidoTransito]);
  useEffect(() => { if (salesPeriodDays === 30 || salesPeriodDays === 90 || salesPeriodDays === 180) localStorage.setItem('stock_extra_sales_period', String(salesPeriodDays)); }, [salesPeriodDays]);
  const [transferSuggestions, setTransferSuggestions] = useState<{ id: number, qty: number, name: string, reason?: string }[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_suggestions');
      return saved ? JSON.parse(saved) : [];
    } catch (e) { return []; }
  })
  const [transferOpportunities, setTransferOpportunities] = useState<{ id: number, qty: number, name: string, reason?: string }[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_opportunities');
      return saved ? JSON.parse(saved) : [];
    } catch (e) { return []; }
  })
  const [transferAnalysisStats, setTransferAnalysisStats] = useState<{ total_aprobados: number, total_oportunidades: number, total_rechazados: number } | null>(() => {
    try {
      const saved = localStorage.getItem('transfer_analysis_stats');
      return saved ? JSON.parse(saved) : null;
    } catch (e) { return null; }
  })
  const [isAnalyzingTransfers, setIsAnalyzingTransfers] = useState(false)
  const [showTransferAnalysisModal, setShowTransferAnalysisModal] = useState(() => localStorage.getItem('show_transfer_analysis_modal') === 'true')
  const [showAnalysisConfirmModal, setShowAnalysisConfirmModal] = useState(false)
  const [showGlobalAnalysisConfirmModal, setShowGlobalAnalysisConfirmModal] = useState(false)
  const [isAnalyzingGlobalTransfers, setIsAnalyzingGlobalTransfers] = useState(false)
  const [globalAnalysisByBranch, setGlobalAnalysisByBranch] = useState<Record<string, any[]>>({})
  const [globalAnalysisByProduct, setGlobalAnalysisByProduct] = useState<any>(() => {
    try {
      const saved = localStorage.getItem('global_analysis_by_product');
      return saved ? JSON.parse(saved) : [];
    } catch (e) { return []; }
  })
  const [globalAnalysisResult, setGlobalAnalysisResult] = useState<string | null>(() => {
    const saved = localStorage.getItem('global_analysis_result');
    return (saved === "null" || saved === null) ? null : saved;
  })
  const [globalAnalysisView, setGlobalAnalysisView] = useState<'branch' | 'product'>(() => (localStorage.getItem('global_analysis_view') as any) || 'product')
  const [stagedGlobalTransfers, setStagedGlobalTransfers] = useState<any[]>(() => {
    try {
      const saved = localStorage.getItem('staged_global_transfers');
      return saved ? JSON.parse(saved) : [];
    } catch (e) { return []; }
  })
  const [globalAnalysisGlobalStats, setGlobalAnalysisGlobalStats] = useState<{ total: number, withSuggestions: number, discarded: number } | null>(() => {
    try {
      const saved = localStorage.getItem('global_analysis_global_stats');
      return saved ? JSON.parse(saved) : null;
    } catch (e) { return null; }
  })
  const [globalAnalysisPhaseFilter, setGlobalAnalysisPhaseFilter] = useState<'ALL' | 'RESCATE' | 'NORMALIZACIÓN'>('ALL')

  const stagedKeys = useMemo(() => new Set(stagedGlobalTransfers.map(t => `${t.product_id}-${t.source_id}`)), [stagedGlobalTransfers]);

  const filteredGlobalAnalysisByProduct = useMemo(() => {
    if (!Array.isArray(globalAnalysisByProduct)) return [];
    return globalAnalysisByProduct.filter((p: any) => globalAnalysisPhaseFilter === 'ALL' || p.phase === globalAnalysisPhaseFilter);
  }, [globalAnalysisByProduct, globalAnalysisPhaseFilter]);

  const ANALYSIS_LIMIT = 4000

  const handleAnalyzeTransfers = async () => {
    if (!transferTargetWarehouse || !selectedWarehouseId || isAnalyzingTransfers) return
    setIsAnalyzingTransfers(true)
    setShowTransferAnalysisModal(true)
    setTransferAnalysisResult(null)
    setTransferSuggestions([]) // Clear previous results immediately
    setTransferOpportunities([])
    setTransferAnalysisStats(null)

    try {
      // Use ONLY the currently filtered/visible products for analysis
      // This respects the user's active filters (ABC, Category, Search, etc.)
      const productsForAnalysis = [...transferFilteredProducts]
        .sort((a, b) => {
          const wid = String(selectedWarehouseId!)
          const salesA = salesPeriodDays === 90 ? (a.sales_by_wh_90d?.[wid] || 0)
            : salesPeriodDays === 180 ? (a.sales_by_wh_180d?.[wid] || 0)
              : (a.sales_by_wh?.[selectedWarehouseId!] || 0);
          const stockA = a.stock_by_wh?.[selectedWarehouseId!] || 0;
          const covA = getCoverageDaysFromVisibleStock(stockA, salesA, salesPeriodDays) ?? 999;

          const salesB = salesPeriodDays === 90 ? (b.sales_by_wh_90d?.[wid] || 0)
            : salesPeriodDays === 180 ? (b.sales_by_wh_180d?.[wid] || 0)
              : (b.sales_by_wh?.[selectedWarehouseId!] || 0);
          const stockB = b.stock_by_wh?.[selectedWarehouseId!] || 0;
          const covB = getCoverageDaysFromVisibleStock(stockB, salesB, salesPeriodDays) ?? 999;

          // Critical products first (coverage < 30 days)
          const isCriticalA = covA < 30 ? 0 : 1;
          const isCriticalB = covB < 30 ? 0 : 1;
          if (isCriticalA !== isCriticalB) return isCriticalA - isCriticalB;

          return covA - covB;
        });

      // Calculate local pending (confirmed but not in Odoo)
      const localPending: Record<number, number> = {}; // Coming into destination
      const localOutgoing: Record<number, number> = {}; // Leaving source

      pendingTransfers.forEach(order => {
        // If it's coming to our current destination
        if (order.toId === selectedWarehouseId) {
          order.items.forEach(item => {
            if (item.product) {
              localPending[item.product.id] = (localPending[item.product.id] || 0) + item.qty;
            }
          });
        }
        // If it's leaving our current source
        if (order.fromId === transferTargetWarehouse) {
          order.items.forEach(item => {
            if (item.product) {
              localOutgoing[item.product.id] = (localOutgoing[item.product.id] || 0) + item.qty;
            }
          });
        }
      });

      // Optimizar payload para evitar errores de tamaño/timeout con listas grandes (2000+ productos)
      const cleanedProducts = productsForAnalysis.map(p => ({
        id: p.id,
        name: p.name,
        // Solo enviamos ventas de todos los almacenes (necesario para protección CD)
        sales_by_wh: p.sales_by_wh,
        // Stock, Pendientes y ABC solo del Origen y Destino para reducir tamaño del JSON
        stock_by_wh: {
          [transferTargetWarehouse!]: Math.max(0, (p.stock_by_wh?.[transferTargetWarehouse!] || 0) - (localOutgoing[p.id] || 0)),
          [selectedWarehouseId!]: p.stock_by_wh?.[selectedWarehouseId!]
        },
        pending_by_wh: {
          [selectedWarehouseId!]: (p.pending_by_wh?.[selectedWarehouseId!] || 0) + (localPending[p.id] || 0)
        },
        abc_by_wh: {
          [transferTargetWarehouse!]: p.abc_by_wh?.[transferTargetWarehouse!],
          [selectedWarehouseId!]: p.abc_by_wh?.[selectedWarehouseId!]
        },
        abc_category: p.abc_category,
        abc_category_90d: p.abc_category_90d,
        abc_category_180d: p.abc_category_180d
      }));

      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
      const resp = await fetch('/api/analyze_transfers', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify({
          products: cleanedProducts,
          source_warehouse_id: transferTargetWarehouse,
          target_warehouse_id: selectedWarehouseId,
          source_warehouse_name: warehouses.find(w => w.id === transferTargetWarehouse)?.name || 'Origen',
          target_warehouse_name: warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Destino'
        })
      })
      const data = await resp.json()
      setTransferAnalysisResult(data.analysis)
      setTransferAnalysisStats(data.stats || null)

      const hydrate = (list: any[]) => (list || []).map((s: any) => {
        const product = transferFilteredProducts.find(p =>
          String(p.id) === String(s.id) ||
          p.name.toLowerCase() === String(s.name).toLowerCase()
        );
        if (product) {
          return { ...s, id: product.id, name: product.name, product: product };
        }
        return s;
      });

      setTransferSuggestions(hydrate(data.suggestions || []).filter((s: any) => s.qty > 0))
      setTransferOpportunities(hydrate(data.opportunities || []).filter((s: any) => s.qty > 0))
    } catch (e) {
      setTransferAnalysisResult("Error al conectar con la IA para el análisis de traspasos.")
      setTransferSuggestions([])
      setTransferOpportunities([])
      setTransferAnalysisStats(null)
    } finally {
      setIsAnalyzingTransfers(false)
    }
  }

  const handleAnalyzeAllTransfers = async () => {
    if (isAnalyzingGlobalTransfers) return
    setIsAnalyzingGlobalTransfers(true)
    setGlobalAnalysisResult(null)
    setGlobalAnalysisByBranch({})
    setGlobalAnalysisByProduct({})

    // Calculate local adjustments from Pending Transfers (In Transit)
    const localPending: Record<number, Record<number, number>> = {};
    const localOutgoing: Record<number, Record<number, number>> = {};

    pendingTransfers.forEach(order => {
      order.items.forEach(item => {
        if (item.product) {
          if (!localPending[item.product.id]) localPending[item.product.id] = {};
          localPending[item.product.id][order.toId] = (localPending[item.product.id][order.toId] || 0) + item.qty;

          if (!localOutgoing[item.product.id]) localOutgoing[item.product.id] = {};
          localOutgoing[item.product.id][order.fromId] = (localOutgoing[item.product.id][order.fromId] || 0) + item.qty;
        }
      });
    });

    try {
      // 1. Calcular lista de almacenes que participan (orígenes + destino) - MOVIDO AQUÍ PARA OPTIMIZAR PAYLOAD
      const whList = warehouses.filter(w => {
        return matchesWarehouseColumnScope(w, warehouseColumnFilter);
      }).map(w => ({ id: w.id, name: w.name }));

      const relevantWhIds = new Set([selectedWarehouseId, ...whList.map(w => w.id)].filter(Boolean) as number[]);

      // Usar los productos actualmente filtrados con ajustes locales
      const productsForAnalysis = [...transferFilteredProducts].map(p => {
        const stock_by_wh: Record<number, number> = {};
        const sales_by_wh: Record<number, number> = {};
        const pending_by_wh: Record<number, number> = {};
        const abc_by_wh: Record<number, any> = {};

        // Solo enviamos datos de los almacenes que realmente participan en este análisis
        // Esto reduce drásticamente el tamaño del JSON (de ~15MB a <1MB para 3000 productos)
        relevantWhIds.forEach(whId => {
          if (p.stock_by_wh?.[whId] !== undefined) stock_by_wh[whId] = p.stock_by_wh[whId];
          if (p.sales_by_wh?.[whId] !== undefined) sales_by_wh[whId] = p.sales_by_wh[whId];
          if (p.pending_by_wh?.[whId] !== undefined) pending_by_wh[whId] = p.pending_by_wh[whId];
          if (p.abc_by_wh?.[whId]) abc_by_wh[whId] = { category: p.abc_by_wh[whId].category };
        });

        // Aplicar ajustes locales de "En Tránsito" solo para los relevantes
        if (localOutgoing[p.id]) {
          Object.entries(localOutgoing[p.id]).forEach(([whIdStr, qty]) => {
            const whId = Number(whIdStr);
            if (relevantWhIds.has(whId)) {
              stock_by_wh[whId] = (stock_by_wh[whId] || 0) - qty;
            }
          });
        }
        if (localPending[p.id]) {
          Object.entries(localPending[p.id]).forEach(([whIdStr, qty]) => {
            const whId = Number(whIdStr);
            if (relevantWhIds.has(whId)) {
              pending_by_wh[whId] = (pending_by_wh[whId] || 0) + qty;
            }
          });
        }

        return {
          id: p.id,
          name: p.name,
          barcode: p.barcode,
          stock_by_wh,
          sales_by_wh,
          pending_by_wh,
          abc_by_wh,
          abc_category: p.abc_category,
          category_name: p.category_name
        };
      });

      console.log('🔍 Enviando análisis global V2 hacia sucursal:', selectedWarehouseId, { productos: productsForAnalysis.length, sucursales: whList.length });

      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
      const resp = await fetch('/api/analyze_all_transfers', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify({
          products: productsForAnalysis,
          warehouses: whList,
          destination_warehouse_id: selectedWarehouseId // Sucursal destino fija
        })
      })
      const data = await resp.json()

      console.log('📊 Respuesta del análisis global V2:', data);

      setGlobalAnalysisResult(data.analysis || "Análisis completado")

      // Nueva estructura V2: array de objetos con info de producto + top_sources
      const productsData = data.products || []

      // Guardamos la lista completa de análisis por producto
      setGlobalAnalysisByProduct(productsData)
      setGlobalAnalysisByBranch({}) // Ya no usamos vista por sucursal en V2
      setGlobalAnalysisView('product') // Forzar vista de producto

      // Sync with global suggestions for the transfers view
      setTransferSuggestions(productsData.map((p: any) => ({
        id: p.product_id,
        qty: p.best_qty,
        qty_formula: p.best_qty_formula,
        name: p.product_name,
        reason: `IA ${p.phase}`
      })))

      // Calcular estadísticas
      const totalAnalizados = data.debug?.total_products || productsForAnalysis.length;
      const conTraspasos = productsData.length;
      const descartados = totalAnalizados - conTraspasos;

      setGlobalAnalysisGlobalStats({
        total: totalAnalizados,
        withSuggestions: conTraspasos,
        discarded: descartados
      });

      // Limpiar cola de preparados en nuevo análisis
      setStagedGlobalTransfers([])

      setGlobalAnalysisPhaseFilter('ALL')
      console.log('✅ Estados actualizados V2.1 - Productos analizados:', productsData.length);

      // Manejar versionamiento de caché si es necesario
      if (data.version) {
        localStorage.setItem('global_analysis_version', data.version);
      }

      if (data.debug) {
        console.log('🐞 Debug Info:', data.debug);
      }
    } catch (e) {
      console.error('❌ Error en análisis global V2:', e);
      setGlobalAnalysisResult("Error al realizar el análisis global.")
      setGlobalAnalysisByBranch({})
      setGlobalAnalysisByProduct({})
    } finally {
      setIsAnalyzingGlobalTransfers(false)
    }
  }

  const handleStageGlobalTransfer = (sug: any, product: any) => {
    const transfer = {
      product_id: product.product_id || product.id,
      product_name: product.product_name || product.name || 'Producto Desconocido',
      product_barcode: product.product_barcode || product.barcode || '-',
      source_id: sug.source_id,
      source_name: sug.source_name,
      dest_id: selectedWarehouseId,
      dest_name: warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Destino',
      qty: sug.qty,
      score: sug.score,
      post_coverage_days: sug.dest_post_coverage, // Correcting field name from backend
      source_initial_coverage: sug.source_initial_coverage,
      source_post_coverage: sug.source_post_coverage,
      dest_initial_coverage: sug.dest_initial_coverage,
      dest_post_coverage: sug.dest_post_coverage,
      v_dest: sug.debug_info?.v_dest || 0,
      dest_stock: product.dest_stock,
      max_source_stock: product.stock_by_wh?.[sug.source_id] || 9999 // Cap at source physical stock
    };

    setStagedGlobalTransfers(prev => {
      const isExactMatch = prev.some(t => t.product_id === transfer.product_id && t.source_id === transfer.source_id);

      if (isExactMatch) {
        // Toggle OFF: If clicking the same one, just remove it
        return prev.filter(t => !(t.product_id === transfer.product_id && t.source_id === transfer.source_id));
      } else {
        // Selection per Product: Remove any other source for THIS product and add the new one
        const otherProducts = prev.filter(t => t.product_id !== transfer.product_id);
        return [...otherProducts, transfer];
      }
    });
  };

  const handleUpdateStagedQuantity = (productId: number, sourceId: number, newQty: string) => {
    // Permitir vacío mientras se escribe
    if (newQty === '') {
      setStagedGlobalTransfers(prev => prev.map(t => {
        if (t.product_id === productId && t.source_id === sourceId) {
          return { ...t, qty: '' as any, post_coverage_days: t.dest_initial_coverage };
        }
        return t;
      }));
      return;
    }

    const qtyInt = parseInt(newQty);
    if (isNaN(qtyInt)) return;

    setStagedGlobalTransfers(prev => prev.map(t => {
      if (t.product_id === productId && t.source_id === sourceId) {
        // Cap quantity at max source stock
        const validQty = Math.min(qtyInt, t.max_source_stock || 9999);

        // Recalcular cobertura proyectada
        let newCoverage = t.post_coverage_days;
        if (t.v_dest && t.v_dest > 0) {
          const projectedStock = (t.dest_stock || 0) + validQty;
          newCoverage = projectedStock / t.v_dest;
        }
        return { ...t, qty: validQty, post_coverage_days: newCoverage };
      }
      return t;
    }));
  };

  const handleApplyStagedGlobalTransfers = () => {
    if (stagedGlobalTransfers.length === 0) return;

    // Agrupar por origen para crear múltiples pedidos si es necesario
    const bySource: Record<number, any[]> = {};
    stagedGlobalTransfers.forEach(t => {
      if (!bySource[t.source_id]) bySource[t.source_id] = [];
      bySource[t.source_id].push(t);
    });

    // Para cada origen, crear un pedido pendiente
    const newOrders: TransferOrder[] = Object.entries(bySource).map(([sourceId, items]) => {
      const now = new Date();
      const timeStr = `${now.getHours().toString().padStart(2, '0')}${now.getMinutes().toString().padStart(2, '0')}`;
      const randomPart = Math.floor(Math.random() * 1000).toString().padStart(3, '0');

      return {
        id: `TR-IA-${timeStr}-${randomPart}-${sourceId}`,
        items: items.map(t => {
          const found = products.find(p => String(p.id) === String(t.product_id));
          return {
            product: found || {
              id: t.product_id,
              name: t.product_name || 'Producto Desconocido',
              barcode: t.product_barcode || '-'
            },
            qty: t.qty
          };
        }),
        fromName: items[0].source_name,
        toName: items[0].dest_name,
        fromId: Number(sourceId),
        toId: Number(items[0].dest_id),
        timestamp: new Date().toISOString(),
        status: 'pending'
      };
    });

    setPendingTransfers(prev => [...newOrders, ...prev]);
    newOrders.forEach(order => logTransferHistory('created', order));

    alert(`¡Se han preparado ${stagedGlobalTransfers.length} traspasos inteligentes hacia ${stagedGlobalTransfers[0].dest_name}!`);

    setStagedGlobalTransfers([]);
    setGlobalAnalysisResult(null);
    setCurrentView('transfers');
  };

  const applyAISuggestions = (includeLowPriority: boolean = false) => {
    // Closes the modal and applies numbers to the main UI for editing
    const newQty: Record<number, string> = { ...transferQuantities }

    // Apply principal suggestions
    transferSuggestions.forEach(s => {
      if (s.qty > 0) newQty[s.id] = s.qty.toString()
    })

    // Apply opportunities if requested
    if (includeLowPriority) {
      transferOpportunities.forEach(s => {
        if (s.qty > 0) newQty[s.id] = s.qty.toString()
      })
    }

    setTransferQuantities(newQty)
    setShowTransferAnalysisModal(false)
  }

  const handleAnalyzeProduct = async () => {
    if (!selectedProduct) return
    setIsAnalyzing(true)
    try {
      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
      const resp = await fetch('/api/analyze_product', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify({
          product: selectedProduct,
          warehouse_id: selectedWarehouseId,
          warehouse_name: warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Vista Global'
        })
      })
      const data = await resp.json()
      setAiAnalysis(data.analysis)
    } catch (e) {
      setAiAnalysis("Error al conectar con la IA.")
    } finally {
      setIsAnalyzing(false)
    }
  }

  const [displayLimit, setDisplayLimit] = useState(500)
  const [displayLimitTransfer, setDisplayLimitTransfer] = useState(50)
  const [showWhDropdown, setShowWhDropdown] = useState(false)
  const [showTransferSourceDropdown, setShowTransferSourceDropdown] = useState(false)
  const [showTransferDestDropdown, setShowTransferDestDropdown] = useState(false)
  const [showProfileModal, setShowProfileModal] = useState(false)
  const [showActionsDropdown, setShowActionsDropdown] = useState(false)
  const [showPermissionsModal, setShowPermissionsModal] = useState(false)
  const [permissionUsers, setPermissionUsers] = useState<AdminPermissionUser[]>([])
  const [permissionsLoading, setPermissionsLoading] = useState(false)
  const [permissionsSavingUser, setPermissionsSavingUser] = useState<string | null>(null)
  const [permissionsError, setPermissionsError] = useState('')
  const [transferSourceWarehouse, setTransferSourceWarehouse] = useState<number | null>(null)
  const [transferCoverageFilter, setTransferCoverageFilter] = useState<CoverageFilterOption[]>(() => loadCoverageFilter('transfer_coverage_filter'))

  // Transfer Sorting State
  const [transferSortBy, setTransferSortBy] = useState<string | null>(null)
  const [transferSortOrder, setTransferSortOrder] = useState<'asc' | 'desc'>('asc')

  const handleTransferSort = (field: string) => {
    const camiDescFirst = userProfile.username.toLowerCase() === 'cami' && (field === 'total_consolidated_sales' || field === 'total_consolidated_stock' || field === 'total_consolidated_cov');
    const first: 'asc' | 'desc' = camiDescFirst ? 'desc' : 'asc';
    const second: 'asc' | 'desc' = camiDescFirst ? 'asc' : 'desc';
    if (transferSortBy === field) {
      if (transferSortOrder === first) {
        setTransferSortOrder(second)
      } else {
        setTransferSortBy(null)
        setTransferSortOrder(first)
      }
    } else {
      setTransferSortBy(field)
      setTransferSortOrder(first)
    }
  }
  const [transferTargetWarehouse, setTransferTargetWarehouse] = useState<number | null>(() => {
    const saved = localStorage.getItem('transfer_target_wh');
    const num = Number(saved);
    return (saved !== null && !isNaN(num)) ? num : null;
  })
  const [transferQuantities, setTransferQuantities] = useState<Record<number, string>>(() => {
    try {
      const saved = localStorage.getItem('transfer_work_qty');
      return saved ? JSON.parse(saved) : {};
    } catch (e) {
      console.error("Error parsing transfer_work_qty from localStorage", e);
      return {};
    }
  })
  const [transferDirections, setTransferDirections] = useState<Record<number, 'out' | 'in'>>({})
  const [transferToConfirm, setTransferToConfirm] = useState<{
    items: {
      product: any;
      qty: number;
    }[];
    fromName: string;
    toName: string;
    fromId: number;
    toId: number;
  } | null>(null)
  const [pendingTransfers, setPendingTransfers] = useState<TransferOrder[]>(() => {
    try {
      const saved = localStorage.getItem('pending_transfers');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      console.error("Error parsing pending_transfers from localStorage", e);
      return [];
    }
  });
  const [showPendingModal, setShowPendingModal] = useState(() => localStorage.getItem('show_pending_modal') === 'true');
  const [selectedTransferForDetails, setSelectedTransferForDetails] = useState<TransferOrder | null>(null);
  const [modalQuantities, setModalQuantities] = useState<Record<number, string>>({});

  // Transfer History
  type HistoryEntry = {
    id: string;
    timestamp: string;
    action: 'created' | 'deleted' | 'confirmed';
    transferId: string;
    fromName: string;
    toName: string;
    itemCount: number;
    user: string;
  };

  const [transferHistory, setTransferHistory] = useState<HistoryEntry[]>(() => {
    try {
      const saved = localStorage.getItem('transfer_history');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      return [];
    }
  });

  const [showHistoryModal, setShowHistoryModal] = useState(() => localStorage.getItem('show_history_modal') === 'true');

  // Save history to localStorage
  useEffect(() => {
    localStorage.setItem('transfer_history', JSON.stringify(transferHistory));
  }, [transferHistory]);

  // Function to log history
  const logTransferHistory = (action: 'created' | 'deleted' | 'confirmed', transfer: TransferOrder) => {
    const entry: HistoryEntry = {
      id: `HIST-${Date.now()}`,
      timestamp: new Date().toISOString(),
      action,
      transferId: transfer.id,
      fromName: transfer.fromName,
      toName: transfer.toName,
      itemCount: transfer.items.length,
      user: userProfile.username || 'Usuario'
    };
    setTransferHistory(prev => [entry, ...prev]);
  };

  // Sync modalQuantities when transferToConfirm opens
  useEffect(() => {
    if (transferToConfirm) {
      const initial: Record<number, string> = {};
      transferToConfirm.items.forEach(item => {
        initial[item.product.id] = item.qty.toString();
      });
      setModalQuantities(initial);
    } else {
      setModalQuantities({});
    }
  }, [transferToConfirm?.items.length]);

  useEffect(() => {
    localStorage.setItem('pending_transfers', JSON.stringify(pendingTransfers));
  }, [pendingTransfers]);

  useEffect(() => {
    const handler = setTimeout(() => {
      localStorage.setItem('transfer_work_qty', JSON.stringify(transferQuantities));
    }, 1000);
    return () => clearTimeout(handler);
  }, [transferQuantities]);

  // Persist Filters
  useEffect(() => { localStorage.setItem('stock_filter_search', productSearchTerm); }, [productSearchTerm]);
  useEffect(() => { localStorage.setItem('cami_saved_searches', JSON.stringify(savedSearchTerms)); }, [savedSearchTerms]);
  useEffect(() => {
    if (selectedProductIds.length > 0) {
      localStorage.setItem('stock_filter_selected_products', JSON.stringify(selectedProductIds));
    } else {
      localStorage.removeItem('stock_filter_selected_products');
    }
  }, [selectedProductIds]);
  useEffect(() => {
    if (selectedProvider.length > 0) {
      localStorage.setItem('stock_filter_provider', JSON.stringify(selectedProvider));
    } else {
      localStorage.removeItem('stock_filter_provider');
    }
  }, [selectedProvider]);
  useEffect(() => {
    if (selectedCategory.length > 0) {
      localStorage.setItem('stock_filter_abc', JSON.stringify(selectedCategory));
    } else {
      localStorage.removeItem('stock_filter_abc');
    }
  }, [selectedCategory]);
  useEffect(() => { localStorage.setItem('stock_filter_brand', selectedBrand); }, [selectedBrand]);
  useEffect(() => {
    if (selectedProductCategory.length > 0) {
      localStorage.setItem('stock_filter_category', JSON.stringify(selectedProductCategory));
    } else {
      localStorage.removeItem('stock_filter_category');
    }
  }, [selectedProductCategory]);
  useEffect(() => {
    if (selectedTag.length > 0) {
      localStorage.setItem('stock_filter_tag', JSON.stringify(selectedTag));
    } else {
      localStorage.removeItem('stock_filter_tag');
    }
  }, [selectedTag]);
  useEffect(() => {
    if (selectedOrigin.length > 0) {
      localStorage.setItem('stock_filter_origin', JSON.stringify(selectedOrigin));
    } else {
      localStorage.removeItem('stock_filter_origin');
    }
  }, [selectedOrigin]);
  useEffect(() => { localStorage.setItem('stock_filter_status', selectedStatus); }, [selectedStatus]);
  useEffect(() => { localStorage.setItem('stock_filter_type', selectedProductType); }, [selectedProductType]);
  useEffect(() => {
    if (selectedCategoryStore.length > 0) {
      localStorage.setItem('stock_filter_abc_store', JSON.stringify(selectedCategoryStore));
    } else {
      localStorage.removeItem('stock_filter_abc_store');
    }
  }, [selectedCategoryStore]);
  useEffect(() => { localStorage.setItem('stock_filter_wh_group', warehouseGroupFilter); }, [warehouseGroupFilter]);
  useEffect(() => { localStorage.setItem('stock_filter_wh_column', warehouseColumnFilter); }, [warehouseColumnFilter]);
  useEffect(() => { localStorage.setItem('stock_hidden_wh_cols', JSON.stringify(Array.from(hiddenColumnWarehouseIds))); }, [hiddenColumnWarehouseIds]);
  useEffect(() => {
    if (selectedCoverage.length > 0) {
      localStorage.setItem('stock_filter_coverage', JSON.stringify(selectedCoverage));
    } else {
      localStorage.removeItem('stock_filter_coverage');
    }
  }, [selectedCoverage]);
  useEffect(() => { localStorage.setItem('transfer_filter_search', transferSearchTerm); }, [transferSearchTerm]);
  useEffect(() => {
    if (transferCoverageFilter.length > 0) {
      localStorage.setItem('transfer_coverage_filter', JSON.stringify(transferCoverageFilter));
    } else {
      localStorage.removeItem('transfer_coverage_filter');
    }
  }, [transferCoverageFilter]);

  useEffect(() => {
    if (transferTargetWarehouse) {
      localStorage.setItem('transfer_target_wh', transferTargetWarehouse.toString());
    } else {
      localStorage.removeItem('transfer_target_wh');
    }
  }, [transferTargetWarehouse]);

  useEffect(() => {
    localStorage.setItem('stock_app_view', currentView);
  }, [currentView]);

  // Persist Analysis States
  useEffect(() => {
    if (transferAnalysisResult) localStorage.setItem('transfer_analysis_result', transferAnalysisResult);
    else localStorage.removeItem('transfer_analysis_result');
  }, [transferAnalysisResult]);

  useEffect(() => {
    localStorage.setItem('transfer_suggestions', JSON.stringify(transferSuggestions));
  }, [transferSuggestions]);

  useEffect(() => {
    localStorage.setItem('transfer_opportunities', JSON.stringify(transferOpportunities));
  }, [transferOpportunities]);

  useEffect(() => {
    if (transferAnalysisStats) localStorage.setItem('transfer_analysis_stats', JSON.stringify(transferAnalysisStats));
    else localStorage.removeItem('transfer_analysis_stats');
  }, [transferAnalysisStats]);

  useEffect(() => {
    localStorage.setItem('show_transfer_analysis_modal', showTransferAnalysisModal.toString());
  }, [showTransferAnalysisModal]);

  useEffect(() => {
    localStorage.setItem('global_analysis_by_product', JSON.stringify(globalAnalysisByProduct));
  }, [globalAnalysisByProduct]);

  useEffect(() => {
    if (globalAnalysisResult) localStorage.setItem('global_analysis_result', globalAnalysisResult);
    else localStorage.removeItem('global_analysis_result');
  }, [globalAnalysisResult]);

  useEffect(() => {
    localStorage.setItem('global_analysis_view', globalAnalysisView);
  }, [globalAnalysisView]);

  useEffect(() => {
    localStorage.setItem('staged_global_transfers', JSON.stringify(stagedGlobalTransfers));
  }, [stagedGlobalTransfers]);

  useEffect(() => {
    if (globalAnalysisGlobalStats) localStorage.setItem('global_analysis_global_stats', JSON.stringify(globalAnalysisGlobalStats));
    else localStorage.removeItem('global_analysis_global_stats');
  }, [globalAnalysisGlobalStats]);

  useEffect(() => {
    if (selectedProduct) localStorage.setItem('selected_product', JSON.stringify(selectedProduct));
    else localStorage.removeItem('selected_product');
  }, [selectedProduct]);

  useEffect(() => {
    localStorage.setItem('show_in_transit_details', showInTransitDetails.toString());
  }, [showInTransitDetails]);

  useEffect(() => { localStorage.setItem('stock_filter_deficient', showOnlyDeficient.toString()); }, [showOnlyDeficient]);
  useEffect(() => { localStorage.setItem('stock_filter_pending', showOnlyPending.toString()); }, [showOnlyPending]);
  useEffect(() => { localStorage.setItem('stock_filter_out_of_stock', showOnlyOutOfStock.toString()); }, [showOnlyOutOfStock]);
  useEffect(() => { localStorage.setItem('stock_filter_out_of_stock_pending', showOnlyOutOfStockWithPending.toString()); }, [showOnlyOutOfStockWithPending]);
  useEffect(() => { localStorage.setItem('stock_filter_show_all', showAllProducts.toString()); }, [showAllProducts]);
  useEffect(() => {
    localStorage.setItem('stock_filter_show_archived', showArchived.toString());
    showArchivedRef.current = showArchived;
    if (!cacheProductsRef.current.length) return;
    const visible = filterArchived(cacheProductsRef.current, showArchived);
    if (customRangeRef.current) {
      setProducts(buildCustomRangeProducts(visible, customRangeSalesRef.current, customRangeRef.current.days, warehouses, customRangeWidsRef.current, customRangeScopeIdsRef.current));
    } else {
      setProducts(visible);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [showArchived]);
  useEffect(() => {
    if (pendingDays !== null) localStorage.setItem('stock_filter_pending_days', pendingDays.toString());
    else localStorage.removeItem('stock_filter_pending_days');
  }, [pendingDays]);

  useEffect(() => { localStorage.setItem('show_pending_modal', showPendingModal.toString()); }, [showPendingModal]);
  useEffect(() => { localStorage.setItem('show_history_modal', showHistoryModal.toString()); }, [showHistoryModal]);

  // Persist transfer analysis filters to localStorage
  useEffect(() => { localStorage.setItem('transfer_analysis_status_filter', JSON.stringify(transferHierarchyStatusFilter)); }, [transferHierarchyStatusFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_search', transferHierarchySearch); }, [transferHierarchySearch]);
  useEffect(() => { localStorage.setItem('transfer_analysis_sala_filter', JSON.stringify(transferHierarchySalaFilter)); }, [transferHierarchySalaFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_source_filter', JSON.stringify(transferHierarchySourceFilter)); }, [transferHierarchySourceFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_origen_filter', JSON.stringify(transferHierarchyOrigenFilter)); }, [transferHierarchyOrigenFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_provider_filter', JSON.stringify(transferHierarchyProviderFilter)); }, [transferHierarchyProviderFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_case_filter', JSON.stringify(transferHierarchyCaseFilter)); }, [transferHierarchyCaseFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_severity_filter', JSON.stringify(transferHierarchySeverityFilter)); }, [transferHierarchySeverityFilter]);
  useEffect(() => { localStorage.setItem('transfer_analysis_sort_by', transferHierarchySortBy); }, [transferHierarchySortBy]);

  // Limpiar hoja de trabajo si cambias de sucursal de origen (protección de stock)
  useEffect(() => {
    if (prevWarehouseIdRef.current !== null && prevWarehouseIdRef.current !== selectedWarehouseId) {
      setTransferQuantities({});
      // Si el destino es igual al nuevo origen, limpiar destino
      if (transferTargetWarehouse === selectedWarehouseId) {
        setTransferTargetWarehouse(null);
      }
    }
    prevWarehouseIdRef.current = selectedWarehouseId;
  }, [selectedWarehouseId, transferTargetWarehouse]);

  const [userProfile, setUserProfile] = useState({
    username: localStorage.getItem('stock_user') || '',
    avatar: null as string | null,
    warehouseAccess: 'ALL' as WarehouseAccessMode,
    // Flags de permisos granulares — llegan del backend (login/verify_token), editables
    // por un admin desde el panel de Permisos de Visualización. Defaults conservadores
    // (false) hasta que el backend confirme; se hidratan en handleLogin/verify_token.
    // ABC/XYZ arrancan en true (visibles por defecto para todos).
    canViewAbc: true,
    canViewXyz: true,
    canViewCost: false,
    canViewWarehome: false,
    hideNuba: false,
    canExportOdoo: false,
    isAdmin: false,
  })

  const isOdooExportUser = userProfile.canExportOdoo;
  const hasPedroPrivileges = userProfile.canViewWarehome;
  const isSilvana = userProfile.hideNuba;
  const canManagePermissions = userProfile.isAdmin;
  const canViewCost = userProfile.canViewCost;
  const canViewAbc = userProfile.canViewAbc;
  const canViewXyz = userProfile.canViewXyz;
  const showNegativeStock = userProfile.username.toLowerCase() === 'gabi';

  // Clamp de permisos: si al usuario le quitan ABC/XYZ, apagar las opciones visibles
  // (y la columna ABC T) para que celdas, columnas y export dejen de mostrarlas de una.
  useEffect(() => {
    if (!canViewAbc) {
      setVisibleAbc(v => ({ ...v, global: false, filtro: false, ventas: false, margen: false }))
      setShowExtraABC(false)
    }
    if (!canViewXyz) {
      setVisibleAbc(v => ({ ...v, xyz: false }))
    }
  }, [canViewAbc, canViewXyz])
  const [showOdooExportModal, setShowOdooExportModal] = useState(false)
  const [odooExpLoading, setOdooExpLoading] = useState(false)
  const [odooExpError, setOdooExpError] = useState('')
  // Export de compras encolado: primero se re-aplica el rango de ventas YA ACTIVO en Gestión
  // de Coberturas (preset 30/90/180 o customRange) — no las fechas de "Pedidos" del modal, que
  // solo aplican a las columnas de compras Odoo — y cuando el grid ya refleja ese rango se
  // dispara el export → VENTAS/cobertura salen con el rango que predomina en pantalla.
  const [pendingOdooExport, setPendingOdooExport] = useState<
    null | { salesFrom: string; salesTo: string; poFrom: string; poTo: string; transitFrom: string; transitTo: string; levels: number[]; warehouseIds: number[] }
  >(null)

  const permissionLabels: Record<WarehouseAccessMode, { label: string; description: string; chips: string[] }> = {
    ALL: {
      label: 'Acceso total',
      description: 'Ve todos los grupos, consolidados y compañías disponibles.',
      chips: ['Global', 'NUBA', 'Expandia', 'ATI', 'ANDYS/YY', 'Warehome', 'Coqueta'],
    },
    ANDYS_ONLY: {
      label: 'Solo ANDYS/YY',
      description: 'Ve únicamente ANDYS/Yam Yam y sus almacenes permitidos.',
      chips: ['ANDYS/YY', 'Almacén Central', 'Piso 3'],
    },
    ANDYS_YY_SALAS_ONLY: {
      label: 'Solo 5 salas ANDYS/YY',
      description: 'Ve únicamente San Miguel, Obrajes, Achumani, Potosí y Sopocachi. Sin almacenes.',
      chips: ['ANDYS SAN MIGUEL', 'ANDYS OBRAJES', 'ANDYS ACHUMANI', 'YAM YAM POTOSI', 'YAM YAM SOPOCACHI'],
    },
  }

  const getAuthToken = () => localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''

  const allowedWarehouseColumnFilters = useMemo(
    () => {
      const base = getAllowedWarehouseColumnFiltersForAccess(userProfile.warehouseAccess)
      // Silvana no debe ver los botones NUBA ni ∑ NUBA.
      return isSilvana ? base.filter((f) => f !== 'NUBA' && f !== 'TOTAL_NUBA') : base
    },
    [userProfile.warehouseAccess, isSilvana]
  )
  const allowedWarehouseBaseGroups = useMemo(
    () => getAllowedWarehouseBaseGroupsForAccess(userProfile.warehouseAccess),
    [userProfile.warehouseAccess]
  )

  // Custom Filters State
  const [activeDropdown, setActiveDropdown] = useState<'none' | 'category' | 'provider' | 'origin' | 'abc' | 'abc_store' | 'tag' | 'coverage'>('none')

  const effectiveProductSearchTerm = debouncedProductSearch.trim()

  const handleDownloadTxt = (order: TransferOrder) => {
    // Cada orden lleva su propio origen/destino → no se pierde ni se hereda del siguiente
    const desde = getCleanWhName(order.fromName || 'Origen');
    const hasta = getCleanWhName(order.toName || 'Destino');

    // Formato: codigo | producto | desde | hasta | cantidad
    const rows = order.items.map(item => {
      const p: any = item.product || {};
      const codigo = p.barcode || p.product_barcode || p.default_code || '';
      const nombre = p.name || 'Producto Desconocido';
      return `${codigo} | ${nombre} | ${desde} | ${hasta} | ${item.qty}`;
    });
    const content = ['codigo | producto | desde | hasta | cantidad', ...rows].join('\n');

    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `${order.id}.txt`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  // Junta TODOS los traspasos en camino en un solo Excel (una fila por producto)
  const handleDownloadAllTransfersExcel = () => {
    if (!pendingTransfers.length) return;
    // La abreviatura es el `code` del almacén en Odoo (la misma que usa Stock Pro): SM, ACH, YYP, YYS, PISO3, EALMV...
    const codeById = new Map<number, string>();
    const codeByName = new Map<string, string>();
    (warehouses as any[]).forEach((w: any) => {
      if (!w || !w.code) return;
      if (w.id != null) codeById.set(Number(w.id), w.code);
      if (w.name) codeByName.set(String(w.name).toUpperCase(), w.code);
    });
    const shortFor = (id: any, name: string) =>
      codeById.get(Number(id)) || codeByName.get(String(name || '').toUpperCase()) || (name || '');
    const rows: Record<string, any>[] = [];
    pendingTransfers.forEach(order => {
      const origen = shortFor(order.fromId, order.fromName || '');
      const destino = shortFor(order.toId, order.toName || '');
      (order.items || []).forEach((item: any) => {
        const p: any = item.product || {};
        rows.push({
          'CODIGO': p.barcode || p.product_barcode || p.default_code || '',
          'PRODUCTO': p.name || 'Producto Desconocido',
          'CANT': item.qty,
          'ORIGEN': origen,
          'DESTINO': destino,
        });
      });
    });
    if (!rows.length) return;
    const ws = XLSX.utils.json_to_sheet(rows, { header: ['CODIGO', 'PRODUCTO', 'CANT', 'ORIGEN', 'DESTINO'] });
    ws['!cols'] = [{ wch: 16 }, { wch: 48 }, { wch: 8 }, { wch: 12 }, { wch: 12 }];
    const headerStyle: any = {
      fill: { patternType: 'solid', fgColor: { rgb: '1F4E79' } },
      font: { bold: true, color: { rgb: 'FFFFFF' }, sz: 11 },
      alignment: { horizontal: 'center', vertical: 'center' },
      border: {
        top: { style: 'thin', color: { rgb: 'BFBFBF' } }, bottom: { style: 'thin', color: { rgb: 'BFBFBF' } },
        left: { style: 'thin', color: { rgb: 'BFBFBF' } }, right: { style: 'thin', color: { rgb: 'BFBFBF' } },
      },
    };
    ['A1', 'B1', 'C1', 'D1', 'E1'].forEach(addr => { if (ws[addr]) ws[addr].s = headerStyle; });
    ws['!autofilter'] = { ref: `A1:E${rows.length + 1}` };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Traspasos en camino');
    XLSX.writeFile(wb, 'Traspasos_En_Camino.xlsx');
  };

  // Construye las filas del Excel de Coberturas (idéntico al export normal) y,
  // en paralelo, métricas por producto (stock/ventas/cobertura del scope visible)
  // para que el export enriquecido pueda clasificar por categoría de alerta.
  type CoverageMetric = { stock: number; sales: number; coverage: number };
  // Clasificación de alerta por cobertura del scope (una etiqueta por sala):
  //   cobertura 0 → Quiebre | <7 días → Posible quiebre | >90 días o stock sin ventas → Sobrecobertura
  const classifyQuiebre = (stock: number, sales: number, cov: number): string => {
    if (cov === 0) return 'Quiebre';
    if (cov > 0 && cov < 7) return 'Posible quiebre';
    if (stock > 0 && (cov > 90 || sales === 0)) return 'Sobrecobertura';
    return '';
  };
  const buildCoverageExportData = (opts: { alertColumns?: boolean; categoryLevels?: number[] } = {}): {
    isTransfers: boolean;
    products: any[];
    rows: Record<string, any>[];
    metrics: CoverageMetric[];
    sheetName: string;
  } => {
    const { alertColumns = false, categoryLevels = [] } = opts;
    const isTransfers = currentView === 'transfers';
    const data = isTransfers ? sortedTransferProducts : filteredProducts;

    // Niveles del path de categoría → columnas "Categoría N", junto a Etiquetas
    const wantedLevels = categoryLevels.slice().sort((a, b) => a - b);
    const catCols = (p: any): Record<string, any> => {
      if (wantedLevels.length === 0) return {};
      const segs = (p.category_name || '').replace(/^All products \/ /, '').split('/').map((s: string) => s.trim()).filter((s: string) => s.length > 0);
      const o: Record<string, any> = {};
      wantedLevels.forEach(n => { o[`Categoría ${n}`] = segs[n - 1] || ''; });
      return o;
    };

    if (!isTransfers) {
      // --- PRODUCTS VIEW: simple export ---
      const rows = data.map((p: any) => {
        const covNum = p.coverage >= 999 ? 999 : p.coverage;
        return {
          'Código': p.barcode || p.default_code || '',
          'Producto': p.name,
          'Proveedor': normalizeExportText(p.provider),
          'ABC Proveedor': p.provider_abc || '',
          'Etiquetas': (p.tags || []).join(', '),
          ...(canViewCost ? {
            [`Venta Total Bs (${salesPeriodDays}d)`]: Math.round((p.currentRevenue || 0) * 100) / 100,
            [`Costo Total Bs (${salesPeriodDays}d)`]: Math.round((p.currentSales || 0) * (p.cost_price || 0) * 100) / 100,
            'Precio Costo': p.cost_price ?? 0,
            'Precio Venta': p.sale_price ?? 0,
            'Margen %': (p.sale_price ?? 0) > 0 ? Math.round((((p.sale_price ?? 0) - (p.cost_price ?? 0)) / (p.sale_price ?? 0)) * 1000) / 10 : 0,
          } : {}),
          ...catCols(p),
          'ABC Global': displayAbc(p.abc_category || '', p.total_stock || 0),
          ...(visibleAbc.ventas ? { 'ABC Ventas $': displayAbc(getAbcVentas(p, salesPeriodDays), p.total_stock || 0) } : {}),
          ...(visibleAbc.margen ? { 'ABC Margen': displayAbc(getAbcMargen(p, salesPeriodDays), p.total_stock || 0) } : {}),
          ...((visibleAbc.xyz || userProfile.username.toLowerCase() === 'carlos') ? { 'XYZ': ((xyzScopeByProduct && xyzScopeByProduct[String(p.id)] !== undefined) ? xyzScopeByProduct[String(p.id)] : getXyz(p, salesPeriodDays)) || '-' } : {}),
          ...(selectedWarehouseId ? { 'ABC Sucursal': displayAbc(p.abc_category_store || '', (p.stock_by_wh && p.stock_by_wh[String(selectedWarehouseId)]) || 0) } : {}),
          'Stock': p.currentStock,
          [`Venta (${salesPeriodDays}d)`]: p.currentSales,
          'Cobertura (Días)': p.coverage >= 999 ? 'SIN VENTAS' : Math.floor(p.coverage),
          ...(alertColumns ? { 'Quiebre': classifyQuiebre(p.currentStock || 0, p.currentSales || 0, covNum) } : {}),
          'Pendiente': p.currentPending || 0,
          'Estado': p.currentStatus
        };
      });
      const metrics: CoverageMetric[] = data.map((p: any) => ({
        stock: p.currentStock || 0,
        sales: p.currentSales || 0,
        coverage: p.coverage >= 999 ? 999 : p.coverage,
      }));
      return { isTransfers, products: data, rows, metrics, sheetName: 'Productos' };
    }

    // --- TRANSFERS / ML VIEW: export exactly what's visible in the table ---
    const destWarehouse = warehouses.find((w: any) => w.id === selectedWarehouseId);
    const destWarehouseName = destWarehouse?.name || 'Destino';
    const destWarehouseExportLabel = getWarehouseExportLabel(destWarehouse, 'Destino');
    const isSimpleDest = isSimpleWarehouseName(destWarehouseName);
    const isConsolidated = warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_ALL';
    const consolidatedLabel = warehouseColumnFilter === 'TOTAL_ALL' ? 'Total Global' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'Total NUBA' : 'Total ANDYS';

    const rows: Record<string, any>[] = [];
    const metrics: CoverageMetric[] = [];

    data.forEach((p: any) => {
      const selectedKey = String(selectedWarehouseId ?? '');

      // --- Destination (current branch) columns ---
      const destStock = selectedWarehouseId ? (p.stock_by_wh?.[selectedWarehouseId] || 0) : 0;
      const destSalesRaw = salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[selectedKey] || 0)
        : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[selectedKey] || 0)
          : (p.sales_by_wh?.[selectedWarehouseId!] || 0);
      const destCoverage = Math.min(999, getCoverageDaysFromVisibleStock(destStock, destSalesRaw, salesPeriodDays) ?? 999);
      const destAbcRaw = getAbcWh(p, selectedKey, salesPeriodDays) || getAbcGlobal(p, salesPeriodDays);
      const destAbc = displayAbc(destAbcRaw, destStock);
      const destMin = p.orderpoints_by_wh?.[selectedKey]?.min;
      const destMax = p.orderpoints_by_wh?.[selectedKey]?.max;
      const destCalc = showCalcMinMax ? getCalcMinMaxWh(p, selectedKey) : null;

      // Métrica principal del scope visible (para clasificar categorías de alerta)
      let mStock = destStock, mSales = destSalesRaw, mCov = destCoverage;

      const row: Record<string, any> = {
        'Código': p.barcode || p.default_code || '',
        'Producto': p.name,
        'Proveedor': normalizeExportText(p.provider),
        'ABC Proveedor': p.provider_abc || '',
        'Etiquetas': (p.tags || []).join(', '),
        ...catCols(p),
        'Origen': p.origen || '',
        ...(showCost ? { 'Precio Costo': p.cost_price ?? 0 } : {}),
        ...(showSalePrice ? { 'Precio Venta': p.sale_price ?? 0 } : {}),
        ...(visibleAbc.global ? { 'ABC Global': displayAbc(getAbcGlobal(p, salesPeriodDays), p.total_stock || 0) } : {}),
        ...(visibleAbc.filtro && abcFilterActive ? { 'ABC Filtro': displayAbc(filterAbcByProduct ? (filterAbcByProduct[String(p.id)] || '') : '', p.total_stock || 0) } : {}),
        ...(visibleAbc.ventas ? { 'ABC Ventas $': displayAbc(getAbcVentas(p, salesPeriodDays), p.total_stock || 0) } : {}),
        ...(visibleAbc.margen ? { 'ABC Margen': displayAbc(getAbcMargen(p, salesPeriodDays), p.total_stock || 0) } : {}),
        ...(visibleAbc.xyz ? { 'XYZ': ((xyzScopeByProduct && xyzScopeByProduct[String(p.id)] !== undefined) ? xyzScopeByProduct[String(p.id)] : getXyz(p, salesPeriodDays)) || '-' } : {}),
      };

      // Cobertura destino (columna COBERT. sticky)
      if (!isConsolidated) {
        row[`${destWarehouseExportLabel} - Stock`] = Math.round(destStock);
        if (!isSimpleDest && showExtraSales) row[`${destWarehouseExportLabel} - Venta (${salesPeriodDays}d)`] = Math.round(destSalesRaw);
        if (!isSimpleDest && showExtraCoverage) row[`${destWarehouseExportLabel} - Cobertura (Días)`] = destCoverage >= 999 ? 'SIN VENTAS' : destCoverage;
        if (alertColumns && !isSimpleDest) row[`${destWarehouseExportLabel} - Quiebre`] = classifyQuiebre(destStock, destSalesRaw, destCoverage);
        if (!isSimpleDest && showExtraABC) row[`${destWarehouseExportLabel} - ABC`] = destAbc;
        if (!isSimpleDest && showExtraABC && abcFilterActive) row[`${destWarehouseExportLabel} - ABC Filtro`] = displayAbc(filterAbcByProduct ? (filterAbcByProduct[String(p.id)] || '') : '', destStock);
        if (!isSimpleDest && showMinMax) row[`${destWarehouseExportLabel} - Min`] = destMin !== undefined ? Math.round(destMin) : '-';
        if (!isSimpleDest && showMinMax) row[`${destWarehouseExportLabel} - Max`] = destMax !== undefined ? Math.round(destMax) : '-';
        if (!isSimpleDest && showCalcMinMax) row[`${destWarehouseExportLabel} - Min Calc`] = destCalc ? Math.round(destCalc.min) : '-';
        if (!isSimpleDest && showCalcMinMax) row[`${destWarehouseExportLabel} - Max Calc`] = destCalc ? Math.round(destCalc.max) : '-';
      }

      // Cant. Traspaso
      row['Cant. Traspaso'] = transferQuantities[p.id] || 0;

      if (isConsolidated) {
        const consolidatedWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL');
        const totalStock = getConsolidatedStockForFilter(p, warehouses, warehouseColumnFilter);
        const totalSales = consolidatedWhs.reduce((s: number, wh: any) => {
          const wid = String(wh.id);
          return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[wh.id] || 0));
        }, 0);
        const avgCov = getCoverageDaysFromVisibleStock(totalStock, totalSales, salesPeriodDays);
        const totalMin = visibleWarehouses.reduce((s: number, wh: any) => s + (p.orderpoints_by_wh?.[String(wh.id)]?.min || 0), 0);
        const totalMax = visibleWarehouses.reduce((s: number, wh: any) => s + (p.orderpoints_by_wh?.[String(wh.id)]?.max || 0), 0);
        let totalMinCalcRaw = 0, totalMaxCalcRaw = 0;
        if (showCalcMinMax) {
          visibleWarehouses.forEach((wh: any) => {
            const calc = getCalcMinMaxWh(p, String(wh.id));
            if (calc) { totalMinCalcRaw += calc.minRaw; totalMaxCalcRaw += calc.maxRaw; }
          });
        }

        // En vista consolidada la métrica de alerta usa el total del scope
        mStock = totalStock; mSales = totalSales; mCov = avgCov === null ? 999 : avgCov;

        row[`${consolidatedLabel} - Stock`] = Math.round(totalStock);
        if (showExtraSales) row[`${consolidatedLabel} - Venta (${salesPeriodDays}d)`] = Math.round(totalSales);
        if (showExtraCoverage) row[`${consolidatedLabel} - Cobertura (Días)`] = avgCov === null ? 'SIN VENTAS' : avgCov;
        if (alertColumns) row[`${consolidatedLabel} - Quiebre`] = classifyQuiebre(totalStock, totalSales, avgCov === null ? 999 : avgCov);
        if (showExtraABC) row[`${consolidatedLabel} - ABC`] = displayAbc(consolidatedAbcByProduct ? (consolidatedAbcByProduct[String(p.id)] || '') : getAbcGlobal(p, salesPeriodDays), totalStock);
        if (showExtraABC && abcFilterActive) row[`${consolidatedLabel} - ABC Filtro`] = displayAbc(filterAbcByProduct ? (filterAbcByProduct[String(p.id)] || '') : '', totalStock);
        if (showMinMax) row[`${consolidatedLabel} - Min`] = Math.round(totalMin);
        if (showMinMax) row[`${consolidatedLabel} - Max`] = Math.round(totalMax);
        if (showCalcMinMax) row[`${consolidatedLabel} - Min Calc`] = Math.round(totalMinCalcRaw);
        if (showCalcMinMax) row[`${consolidatedLabel} - Max Calc`] = Math.round(totalMaxCalcRaw);
      } else if (!selectedWarehouseId) {
        // Sin sala seleccionada ni consolidado: total del scope visible
        mStock = visibleWarehouses.reduce((s: number, wh: any) => s + getWhStock(p, wh), 0);
        mSales = visibleWarehouses.reduce((s: number, wh: any) => s + getWhSales(p, wh, salesPeriodDays), 0);
        mCov = Math.min(999, getCoverageDaysFromVisibleStock(mStock, mSales, salesPeriodDays) ?? 999);
      }

      // Individual warehouse columns (always shown, just like on screen)
      visibleWarehouses.forEach((wh: any) => {
        const wid = String(wh.id);
        const whName = wh.name || wid;
        const whExportLabel = getWarehouseExportLabel(wh, wid);
        const isSimpleWh = isSimpleWarehouseName(whName);
        const targetStock = getWhStock(p, wh);
        const salesRaw = getWhSales(p, wh, salesPeriodDays);
        const whCov = Math.min(999, getCoverageDaysFromVisibleStock(targetStock, salesRaw, salesPeriodDays) ?? 999);
        const whAbc = displayAbc(getAbcWh(p, wid, salesPeriodDays), targetStock);
        const whMin = p.orderpoints_by_wh?.[wid]?.min;
        const whMax = p.orderpoints_by_wh?.[wid]?.max;
        const whCalc = showCalcMinMax ? getCalcMinMaxWh(p, wid) : null;

        row[`${whExportLabel} - Stock`] = Math.round(targetStock);
        if (showPedidoTransito) {
          row[`${whExportLabel} - Pedido`] = Math.round((p.pending_by_wh?.[wid]) || 0);
          row[`${whExportLabel} - Tránsito`] = Math.round((p.transit_in_by_wh?.[wid]) || 0);
        }
        if (!isSimpleWh && showExtraSales) row[`${whExportLabel} - Venta (${salesPeriodDays}d)`] = Math.round(salesRaw);
        if (!isSimpleWh && showExtraCoverage) row[`${whExportLabel} - Cobertura (Días)`] = whCov >= 999 ? 'SIN VENTAS' : whCov;
        if (alertColumns && !isSimpleWh) row[`${whExportLabel} - Quiebre`] = classifyQuiebre(targetStock, salesRaw, whCov);
        if (!isSimpleWh && showExtraABC) row[`${whExportLabel} - ABC`] = whAbc;
        if (!isSimpleWh && showMinMax) row[`${whExportLabel} - Min`] = whMin !== undefined ? Math.round(whMin) : '-';
        if (!isSimpleWh && showMinMax) row[`${whExportLabel} - Max`] = whMax !== undefined ? Math.round(whMax) : '-';
        if (!isSimpleWh && showCalcMinMax) row[`${whExportLabel} - Min Calc`] = whCalc ? Math.round(whCalc.min) : '-';
        if (!isSimpleWh && showCalcMinMax) row[`${whExportLabel} - Max Calc`] = whCalc ? Math.round(whCalc.max) : '-';
      });

      // Pedido (OC pendiente) y Tránsito (traspaso en camino) — total de almacenes + salas
      if (showPedidoTransito) {
        row['Pedido (Total)'] = Math.round(visibleWarehouses.reduce((s: number, wh: any) => s + ((p.pending_by_wh?.[String(wh.id)]) || 0), 0));
        row['Tránsito (Total)'] = Math.round(visibleWarehouses.reduce((s: number, wh: any) => s + ((p.transit_in_by_wh?.[String(wh.id)]) || 0), 0));
      }
      if (showMargin) row['Margen %'] = (p.sale_price ?? 0) > 0 ? Math.round((((p.sale_price ?? 0) - (p.cost_price ?? 0)) / (p.sale_price ?? 0)) * 1000) / 10 : 0;
      if (showListPrice) row['P. LISTA'] = p.list_price ?? '';
      if (showPrevListPrice) row['P. ANTERIOR'] = p.prev_list_price && p.prev_list_price > 0 ? p.prev_list_price : '';
      if (showPriceHistory) row['F. ACTUALIZACIÓN'] = p.price_update_date || '';

      rows.push(row);
      metrics.push({ stock: mStock, sales: mSales, coverage: mCov });
    });

    const sheetName = 'Traspasos';
    return { isTransfers, products: data, rows, metrics, sheetName };
  };

  const handleDownloadExcel = () => {
    const { rows, sheetName, isTransfers, products: exportedProducts } = buildCoverageExportData({ categoryLevels: CATEGORY_LEVELS });

    // Fila TOTAL al pie: monto en Bs vendido (y costeado) de los productos incluidos en esta
    // exportación, en la ventana 30/90/180 activa. Respeta la sala seleccionada (currentRevenue
    // ya viene filtrado por sala cuando hay una sala elegida).
    if (!isTransfers && rows.length > 0) {
      const ventaKey = `Venta (${salesPeriodDays}d)`;
      const ventaBsKey = `Venta Total Bs (${salesPeriodDays}d)`;
      const costoBsKey = `Costo Total Bs (${salesPeriodDays}d)`;
      const fmtBs = (n: number) => `${n.toLocaleString('es-BO', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} Bs`;
      const totalBs = exportedProducts.reduce((sum: number, p: any) => sum + (p.currentRevenue || 0), 0);
      const totalCostoBs = exportedProducts.reduce((sum: number, p: any) => sum + ((p.currentSales || 0) * (p.cost_price || 0)), 0);
      const totalRow: Record<string, any> = {};
      Object.keys(rows[0]).forEach(key => { totalRow[key] = ''; });
      totalRow['Producto'] = `TOTAL VENDIDO (${salesPeriodDays}d)`;
      totalRow[ventaKey] = fmtBs(totalBs);
      if (ventaBsKey in rows[0]) totalRow[ventaBsKey] = fmtBs(totalBs);
      if (costoBsKey in rows[0]) totalRow[costoBsKey] = fmtBs(totalCostoBs);
      rows.push(totalRow);
    }

    const ws = XLSX.utils.json_to_sheet(rows);

    // Auto column widths
    if (rows.length > 0) {
      const colWidths = Object.keys(rows[0]).map(key => ({
        wch: Math.min(40, Math.max(key.length, ...rows.slice(0, 50).map((d: any) => String(d[key] ?? '').length)) + 2)
      }));
      ws['!cols'] = colWidths;
    }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, `Stock_Pro_${sheetName}_${new Date().toISOString().split('T')[0]}.xlsx`);
    setShowActionsDropdown(false);
  };

  // Descargar Ventas (solo Cami): mismo dataset filtrado que Exportar Excel, pero
  // recortado a Código/Producto/Proveedor + columnas de Venta (por sala/consolidado).
  const handleDownloadSalesExcel = () => {
    const { rows, sheetName } = buildCoverageExportData();
    const salesRows = rows.map((row: Record<string, any>) => {
      const out: Record<string, any> = {};
      Object.keys(row).forEach((key) => {
        if (key === 'Código' || key === 'Producto' || key === 'Proveedor' || key.includes('Venta')) {
          out[key] = row[key];
        }
      });
      return out;
    });

    const ws = XLSX.utils.json_to_sheet(salesRows);
    if (salesRows.length > 0) {
      const colWidths = Object.keys(salesRows[0]).map(key => ({
        wch: Math.min(40, Math.max(key.length, ...salesRows.slice(0, 50).map((d: any) => String(d[key] ?? '').length)) + 2)
      }));
      ws['!cols'] = colWidths;
    }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `Ventas_${sheetName}`);
    XLSX.writeFile(wb, `Stock_Pro_Ventas_${sheetName}_${new Date().toISOString().split('T')[0]}.xlsx`);
    setShowActionsDropdown(false);
  };

  // Export enriquecido: agrega columnas de categoría (por nivel) + una columna "Quiebre"
  // por cada sala (clasificación por cobertura), y al final las columnas de compras de Odoo.
  const exportCoverageExcelWithOdooData = async (dateFrom: string, dateTo: string, transitFrom: string, transitTo: string, levels: number[], warehouseIds: number[]) => {
    // El builder inserta las columnas "Categoría N" (junto a Etiquetas) y "{sala} - Quiebre"
    // (junto a cada cobertura). Aquí solo añadimos las columnas de compras de Odoo al final.
    const { rows, products, sheetName } = buildCoverageExportData({ alertColumns: true, categoryLevels: levels });
    const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || '';
    const codes = Array.from(new Set(products.map((p: any) => p.barcode || p.default_code || '').filter(Boolean)));
    // Nombres reales (limpios de sufijo ": Recepciones") de los almacenes marcados en el
    // modal, para que el backend filtre las OC de Odoo a SOLO esos almacenes.
    const selectedWhNames = Array.from(new Set(
      warehouseIds
        .map(wid => warehouses.find((w: any) => w.id === wid)?.name)
        .filter(Boolean)
        .map((n: string) => n.split(':')[0].trim())
    ));

    console.debug('[OdooExport] usuario:', userProfile.username, '| autorizado:', isOdooExportUser,
      '| fechas pedidos:', dateFrom, '→', dateTo, '| fechas tránsito:', transitFrom, '→', transitTo,
      '| niveles categoría:', levels, '| productos enviados:', codes.length, '| almacenes:', selectedWhNames);

    const res = await fetch('/api/odoo/purchase-export-data', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-Token': token },
      body: JSON.stringify({
        date_from: dateFrom, date_to: dateTo,
        transit_date_from: transitFrom, transit_date_to: transitTo,
        product_codes: codes,
        selected_warehouses: selectedWhNames,
      }),
    });
    const json = await res.json();
    if (!res.ok || json.error) throw new Error(json.error || 'Error consultando Odoo');
    const odoo: Record<string, any> = json.data || {};
    console.debug('[OdooExport] productos con match de Odoo:', json.matched, 'de', json.requested);

    // Mín/Máx calculado (ATI-PA-INV-003), mismo motor y misma congelación mensual que usa
    // el Análisis de Traspasos (caso 8) — así el Excel coincide con lo que se ve en pantalla
    // y no oscila con cada sync de 30 min mientras el mes está en curso.
    const ruleRefCache = loadMonthlyRuleCache();

    const enriched: Record<string, any>[] = rows.map((row, i) => {
      const p: any = products[i];
      const code = p.barcode || p.default_code || '';
      const od = odoo[code] || {};
      const supplierBreak = od.supplier_break === 'Sí' || (Number(od.ordered_qty) > 0 && Number(od.fill_rate) === 0);
      const hasOrdered = Number(od.ordered_qty) > 0;
      // Columnas de compras de Odoo. Se insertan a la DERECHA de "Origen" (no al final).
      const odooCols: Record<string, any> = {
        'Cant. Pedida': od.ordered_qty ?? 0,
        'Cant. Facturada': od.invoiced_qty ?? 0,
        'Cant. Pedida Tránsito': od.transit_ordered_qty ?? 0,
        'Cant. Facturada Tránsito': od.transit_invoiced_qty ?? 0,
        'Quiebre Proveedor': supplierBreak ? 'Sí' : (od.supplier_break || ''),
        'Fill Rate': hasOrdered ? (od.fill_rate ?? 0) : '',
        'Comprador': od.buyer || '',
      };
      // Reconstruir la fila preservando el orden de claves e insertando odooCols tras "Origen".
      // "Cant. Traspaso" se omite en este export (solo aplica al export normal de traspasos).
      const out: Record<string, any> = {};
      let inserted = false;
      for (const key of Object.keys(row)) {
        if (key === 'Cant. Traspaso') continue;
        out[key] = (row as any)[key];
        if (key === 'Origen') {
          Object.assign(out, odooCols);
          inserted = true;
        }
      }
      if (!inserted) Object.assign(out, odooCols); // sin "Origen": caen al final como antes

      // Por cada almacén elegido en el modal: Mínimo/Máximo calculado (ATI-PA-INV-003,
      // congelado por mes — misma regla que el Análisis de Traspasos) y Stock de Seguridad
      // (mismo motor). "Mínimo/Máximo Total" = suma de los valores CRUDOS (sin redondear)
      // de cada almacén, redondeados una sola vez al final — sumar valores ya redondeados
      // por almacén infla el total (ej. 5 almacenes con mínimos reales de 2-58 unidades
      // redondean cada uno hacia arriba y el total sale muy por encima del real).
      // (Entregar Desde/Hasta deshabilitado por ahora: requeriría días de cobertura ABC
      // que este modal no pide todavía — ver modal "Análisis de Compras" para ese dato.)
      let totalMinRaw = 0, totalMaxRaw = 0;
      // Reglas (Mínimo/Máximo/Stock Seguridad) agrupadas por sucursal, para insertarlas
      // junto al bloque de ESA sucursal (al lado de su "- ABC") en vez de todas juntas
      // al final de la fila.
      const rulesByLabel: Record<string, Record<string, any>> = {};
      for (const wid of warehouseIds) {
        const wh = warehouses.find((w: any) => w.id === wid);
        if (!wh) continue;
        const label = getWarehouseExportLabel(wh, String(wid));
        const wKey = String(wid);

        const monthlySales = p.xyz_wh?.[wKey];
        const hasMonthlySales = Array.isArray(monthlySales) && monthlySales.some((v: number) => v > 0);
        const abcClass = p.abc_by_wh?.[wKey]?.category || p.abc_category || 'C';
        const xyzClass = p.xyz_360d || 'X';

        const calculatedRule = resolveMonthlyRule(ruleRefCache, p.id, wKey, () => {
          if (!hasMonthlySales) return null;
          const mm = calculateMinMax({
            monthlySales, abcClass, xyzClass,
            uomPackage: p.uom_package || 0,
            defaultCode: p.default_code || '',
          });
          return mm.reference
            ? { min: mm.reference.min, max: mm.reference.max, minRaw: mm.reference.minRaw, maxRaw: mm.reference.maxRaw }
            : null;
        });
        if (calculatedRule) { totalMinRaw += calculatedRule.minRaw; totalMaxRaw += calculatedRule.maxRaw; }

        let safetyStock: number | string = '-';
        if (hasMonthlySales) {
          const mm = calculateMinMax({
            monthlySales, abcClass, xyzClass,
            uomPackage: p.uom_package || 0,
            defaultCode: p.default_code || '',
          });
          if (mm.reference) safetyStock = mm.reference.safetyStock;
        }

        rulesByLabel[label] = {
          [`${label} - Mínimo`]: calculatedRule ? Math.round(calculatedRule.min) : '-',
          [`${label} - Máximo`]: calculatedRule ? Math.round(calculatedRule.max) : '-',
          [`${label} - Stock Seguridad`]: safetyStock,
        };
      }
      out['Mínimo Total'] = roundMinMax(totalMinRaw, p.default_code || '', 0, 'min');
      out['Máximo Total'] = roundMinMax(totalMaxRaw, p.default_code || '', 0, 'max');

      // Reconstruir la fila insertando las reglas de cada sucursal justo después de su
      // columna "- ABC" (o "- Stock" si el ABC de esa sucursal no está visible en este
      // export) — así quedan junto a la sucursal a la que corresponden, no todas al final.
      const pendingLabels = new Set(Object.keys(rulesByLabel));
      const out2: Record<string, any> = {};
      for (const key of Object.keys(out)) {
        out2[key] = out[key];
        for (const label of Array.from(pendingLabels)) {
          if (key === `${label} - ABC`) {
            Object.assign(out2, rulesByLabel[label]);
            pendingLabels.delete(label);
          }
        }
      }
      // Fallback: sucursal cuya "- ABC" no está en el export (columna ABC oculta) —
      // insertar igual junto a su "- Stock", que siempre existe.
      if (pendingLabels.size) {
        const out3: Record<string, any> = {};
        for (const key of Object.keys(out2)) {
          out3[key] = out2[key];
          for (const label of Array.from(pendingLabels)) {
            if (key === `${label} - Stock`) {
              Object.assign(out3, rulesByLabel[label]);
              pendingLabels.delete(label);
            }
          }
        }
        // Última red de contención: sucursal sin ningún bloque en el export (no estaba
        // entre las visibles) → se agrega al final para no perder el dato.
        for (const label of pendingLabels) Object.assign(out3, rulesByLabel[label]);
        return groupCentralWarehouseExportColumns(out3);
      }
      return groupCentralWarehouseExportColumns(out2);
    });

    saveMonthlyRuleCache(ruleRefCache);

    console.debug('[OdooExport] filas finales exportadas:', enriched.length);
    if (enriched.length === 0) {
      throw new Error('No hay productos para exportar con los filtros actuales.');
    }

    const ws = XLSX.utils.json_to_sheet(enriched);

    const headerKeys = Object.keys(enriched[0]);
    ws['!cols'] = headerKeys.map(key => ({
      wch: Math.min(40, Math.max(key.length, ...enriched.slice(0, 50).map(d => String(d[key] ?? '').length)) + 2)
    }));

    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');

    // Fill Rate como porcentaje
    const frCol = headerKeys.indexOf('Fill Rate');
    if (frCol >= 0) {
      for (let R = 1; R <= range.e.r; R++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c: frCol })];
        if (cell && typeof cell.v === 'number') { cell.t = 'n'; cell.z = '0.0%'; }
      }
    }

    // Todas las columnas "Quiebre" (una por sala) coloreadas como el Excel manual
    const quiebreColors: Record<string, { bg: string; fg: string }> = {
      'Quiebre': { bg: 'FFFF0000', fg: 'FFFFFFFF' },          // rojo
      'Posible quiebre': { bg: 'FFFFFF00', fg: 'FF000000' },  // amarillo
      'Sobrecobertura': { bg: 'FF0070C0', fg: 'FFFFFFFF' },   // azul
    };
    headerKeys.forEach((key, c) => {
      if (key !== 'Quiebre' && !key.endsWith('- Quiebre')) return;
      for (let R = 1; R <= range.e.r; R++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c })];
        const color = cell && quiebreColors[String(cell.v)];
        if (cell && color) {
          cell.s = {
            fill: { patternType: 'solid', fgColor: { rgb: color.bg } },
            font: { color: { rgb: color.fg }, bold: true },
            alignment: { horizontal: 'left' },
          };
        }
      }
    });

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, `Stock_Pro_${sheetName}_Odoo_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  // Click en "Exportar Excel": usuarios autorizados abren el modal; el resto exporta directo.
  const handleExportClick = () => {
    if (isOdooExportUser) {
      setOdooExpError('');
      setShowActionsDropdown(false);
      setShowOdooExportModal(true);
    } else {
      handleDownloadExcel();
    }
  };

  const handleOdooExportConfirm = async (dateFrom: string, dateTo: string, transitFrom: string, transitTo: string, levels: number[], warehouseIds: number[]) => {
    setOdooExpError('');
    setOdooExpLoading(true);
    try {
      // El rango de VENTAS del export debe ser el que ya predomina en Gestión de Coberturas
      // (preset 30/90/180 o customRange) — NO las fechas de "Pedidos" del modal, que solo
      // corresponden a las columnas de compras Odoo (Cant. Pedida/Facturada, Fill Rate, etc.).
      // 1) Re-aplicamos ESE rango (sidecar del sync, sin Odoo en vivo) para asegurar que quede
      //    cargado para TODOS los productos/almacenes del export (no solo lo visible en pantalla).
      //    2) El useEffect de abajo detecta que el grid ya refleja ese rango y lanza el export.
      // Usar SIEMPRE el catálogo completo cacheado (no la vista filtrada/visible en pantalla)
      // para que el scope de esta consulta cubra todos los productos, no solo los que
      // pasaban el filtro activo (proveedor, búsqueda, etc.) al momento del export.
      const fullCatalog = filterArchived(cacheProductsRef.current, showArchivedRef.current);
      const ids = fullCatalog.map((p: any) => p.id).filter((x: any) => x != null);
      const whSet = new Set<number>();
      (visibleWarehouses || []).forEach((w: any) => {
        if (Array.isArray(w._constituent_ids)) w._constituent_ids.forEach((cid: number) => whSet.add(cid));
        else if (w.id != null) whSet.add(w.id);
      });
      if (selectedWarehouseId != null) whSet.add(selectedWarehouseId);
      warehouseIds.forEach(wid => whSet.add(wid));

      const activeRange = customRangeRef.current;
      const todayStr = new Date().toISOString().slice(0, 10);
      const salesFrom = activeRange
        ? activeRange.from
        : new Date(Date.now() - salesPeriodDays * 24 * 60 * 60 * 1000).toISOString().slice(0, 10);
      const salesTo = activeRange ? activeRange.to : todayStr;

      const ok = await applySalesRange(salesFrom, salesTo, ids, Array.from(whSet));
      if (!ok) {
        setOdooExpError('No se pudieron cargar las ventas del rango. Revisa las fechas.');
        setOdooExpLoading(false);
        return;
      }
      // El export real corre en el useEffect cuando customRange === {salesFrom,salesTo} y el
      // grid ya se re-renderizó con las ventas del rango que predomina en pantalla.
      setPendingOdooExport({
        salesFrom, salesTo,
        poFrom: dateFrom, poTo: dateTo,
        transitFrom, transitTo, levels, warehouseIds,
      });
    } catch (err: any) {
      setOdooExpError(err?.message || 'Error al exportar con datos de Odoo.');
      setOdooExpLoading(false);
    }
  };

  // --- Excel Styling Helpers ---
  const getBranchStyle = (branchName: string) => {
    const name = branchName ? branchName.toUpperCase() : '';
    if (name.includes('ANDY') || name.includes('YAM')) {
      return { fill: { fgColor: { rgb: "FEE2E2" } }, font: { color: { rgb: "991B1B" } } }; // Red-ish
    } else if (name.includes('NUBA')) {
      return { fill: { fgColor: { rgb: "D1FAE5" } }, font: { color: { rgb: "065F46" } } }; // Green-ish
    } else if (name.includes('ALMACEN') || name.includes('CENTRAL')) {
      return { fill: { fgColor: { rgb: "FEF3C7" } }, font: { color: { rgb: "92400E" } } }; // Amber-ish
    }
    return { fill: { fgColor: { rgb: "FFFFFF" } }, font: { color: { rgb: "000000" } } }; // Default
  };

  const headerStyle = {
    font: { bold: true, color: { rgb: "FFFFFF" } },
    fill: { fgColor: { rgb: "1E293B" } }, // Slate-900
    alignment: { horizontal: "center" }
  };

  const createStyledSheet = (data: any[], destinationKey: string) => {
    const ws = XLSX.utils.json_to_sheet(data);

    // Auto-width (naive)
    const colWidths = Object.keys(data[0] || {}).map(key => ({
      wch: Math.max(key.length, ...data.map(d => (d[key] ? d[key].toString().length : 0))) + 2
    }));
    ws['!cols'] = colWidths;

    // Apply Styles
    const range = XLSX.utils.decode_range(ws['!ref']!);
    for (let R = range.s.r; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[cellRef]) continue;

        if (R === 0) {
          // Header
          ws[cellRef].s = headerStyle;
        } else {
          // Body
          const rowData = data[R - 1]; // data is 0-indexed, rows are 1-indexed (with header at 0)
          const dest = rowData[destinationKey] || '';
          ws[cellRef].s = getBranchStyle(dest);
        }
      }
    }
    return ws;
  };

  const handleDownloadGlobalAnalysisExcel = () => {
    if (!filteredGlobalAnalysisByProduct || filteredGlobalAnalysisByProduct.length === 0) return;

    const exportData = filteredGlobalAnalysisByProduct.map((p: any) => {
      // Mejor recomendación (Plan propuesto o primer top source)
      const bestRec = (p.proposed_plan && p.proposed_plan.length > 0)
        ? p.proposed_plan[0]
        : (p.top_sources && p.top_sources.length > 0 ? p.top_sources[0] : null);

      const sourceName = bestRec ? bestRec.source_name : 'N/A';
      const destName = warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Destino';

      return {
        'Código': p.product_barcode || '',
        'Producto': p.product_name,
        'Stock Destino': p.dest_stock,
        'Cobertura Destino': p.dest_coverage_days?.toFixed(1) || '0',
        'Fase': p.phase,
        // Recommended Transfer
        'Origen Recomendado': sourceName,
        'Destino': destName,
        'Cantidad a Enviar': bestRec ? bestRec.qty : 0,
        'Stock Origen': bestRec ? (p.stock_by_wh?.[bestRec.source_id] || 0) : 0,
        'Cobertura Proyectada': bestRec ? bestRec.dest_post_coverage?.toFixed(1) : '-',
        'Score Match': bestRec ? `${bestRec.score}%` : '-',
        'Justificación': bestRec ? (bestRec.reason || 'IA') : ''
      };
    });

    const ws = createStyledSheet(exportData, 'Destino');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Global_IA");
    XLSX.writeFile(wb, `Analisis_Global_IA_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const parseTransferTrackingFile = async (file: File) => {
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellText: true, cellDates: true })
    const worksheet = workbook.Sheets[workbook.SheetNames[0]]
    if (!worksheet) throw new Error(`${file.name}: el archivo no contiene una hoja para procesar.`)
    const rows = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, raw: false, defval: '' })
    const headerIndex = rows.findIndex(row => {
      const headers = row.map(normalizeTransferExcelText)
      return headers.includes('ORIGEN') && headers.includes('DESTINO') && headers.includes('CANT')
        && TRANSFER_TRACKING_BARCODE_HEADERS.some(alias => headers.includes(alias))
    })
    if (headerIndex < 0) throw new Error(`${file.name}: no se hallaron los encabezados requeridos ORIGEN, DESTINO, CANT y un código de barras (COD BARRAS / CODIGO).`)
    const headers = rows[headerIndex].map(normalizeTransferExcelText)
    const at = (labels: string[]) => headers.findIndex(header => labels.includes(header))
    const originIndex = at(['ORIGEN'])
    const destinationIndex = at(['DESTINO'])
    const barcodeIndex = at(TRANSFER_TRACKING_BARCODE_HEADERS)
    const descriptionIndex = at(['DESCRIPCION', 'PRODUCTO'])
    const quantityIndex = at(['CANT', 'CANTIDAD'])
    const observationIndex = at(['OBSERVACION', 'OBSERVACIONES'])
    const dateCell = rows.flat().find((value, index, all) => normalizeTransferExcelText(value) === 'FECHA' && index < all.length - 1)
    let requestDate: string | null = null
    for (let rowIndex = 0; rowIndex < headerIndex && !requestDate; rowIndex++) {
      const row = rows[rowIndex]
      const fechaIndex = row.findIndex(value => normalizeTransferExcelText(value) === 'FECHA')
      if (fechaIndex >= 0) requestDate = parseTransferExcelDate(row[fechaIndex + 1])
    }
    // Some templates put FECHA elsewhere in the sheet; retain a safe fallback scan.
    if (!requestDate && dateCell) {
      const flatIndex = rows.flat().findIndex(value => normalizeTransferExcelText(value) === 'FECHA')
      requestDate = parseTransferExcelDate(rows.flat()[flatIndex + 1])
    }
    // Plantillas sin celda FECHA en la hoja (ej. "TRASP 17 septiembre 2026.xlsx"): la fecha
    // viene en el nombre del archivo en vez de en la hoja.
    if (!requestDate) requestDate = parseTransferFilenameDate(file.name)
    if (!requestDate) throw new Error(`${file.name}: no se pudo leer una fecha válida (celda FECHA en la hoja o en el nombre del archivo).`)

    const lote = deriveTransferTrackingLote(file.name, requestDate)
    const lines = rows.slice(headerIndex + 1).map(row => {
      // CANT a veces trae la unidad pegada (ej. "5kg", "3.5kg") en vez de un número puro.
      const quantityMatch = String(row[quantityIndex] ?? '').trim().replace(/,/g, '.').match(/\d+(\.\d+)?/)
      return {
        origin: String(row[originIndex] ?? '').trim(),
        destination: String(row[destinationIndex] ?? '').trim(),
        barcode: String(row[barcodeIndex] ?? '').trim(),
        description: descriptionIndex >= 0 ? String(row[descriptionIndex] ?? '').trim() : '',
        quantity: quantityMatch ? parseFloat(quantityMatch[0]) : 0,
        observation: observationIndex >= 0 ? String(row[observationIndex] ?? '').trim() : '',
        lote,
        request_date: requestDate,
      }
    }).filter(line => line.origin && line.destination && line.barcode && line.quantity > 0)
    if (!lines.length) throw new Error(`${file.name}: no hay líneas de traspaso válidas para conciliar.`)
    return { lote, requestDate, lines }
  }

  const handleTransferTrackingUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files || [])
    event.target.value = ''
    if (!files.length || isGeneratingTransferTracking) return
    const invalid = files.find(file => !/\.xlsx?$/i.test(file.name))
    if (invalid) {
      alert('Selecciona solo archivos Excel (.xlsx).')
      return
    }

    setIsGeneratingTransferTracking(true)
    try {
      const parsed = await Promise.all(files.map(parseTransferTrackingFile))
      const lines = parsed.flatMap(p => p.lines)
      const lotes = Array.from(new Set(parsed.map(p => p.lote)))
      const earliestDate = parsed.map(p => p.requestDate).sort()[0]!

      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
      const response = await fetch('/api/transfer-tracking/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify({ filename: files.map(f => f.name).join(', '), lote: lotes.join(', '), request_date: earliestDate, lines }),
      })
      if (!response.ok) {
        const error = await response.json().catch(() => ({}))
        throw new Error(error?.error || 'No se pudo generar el seguimiento desde Odoo.')
      }
      const blob = await response.blob()
      const disposition = response.headers.get('Content-Disposition') || ''
      const match = disposition.match(/filename="?([^";]+)"?/i)
      const outputName = match?.[1] || `Seguimiento_Traspasos_${earliestDate}_${lotes.join('-')}.xlsx`
      const url = URL.createObjectURL(blob)
      const link = document.createElement('a')
      link.href = url
      link.download = outputName
      document.body.appendChild(link)
      link.click()
      link.remove()
      URL.revokeObjectURL(url)
    } catch (error: any) {
      alert(error?.message || 'No se pudo procesar el Excel de traspasos.')
    } finally {
      setIsGeneratingTransferTracking(false)
    }
  }

  const handleDownloadTransferAnalysisExcel = () => {
    // For the single-source analysis modal
    if (!transferSuggestions || transferSuggestions.length === 0) return;

    const sourceName = warehouses.find(w => w.id === transferTargetWarehouse)?.name || 'Origen';
    const destName = warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Destino';

    const exportData = transferSuggestions.map((s: any) => {
      const prod = products.find(p => p.id === s.id);
      return {
        'Producto': s.name,
        'De (Origen)': sourceName,
        'A (Destino)': destName,
        'Cantidad Sugerida': s.qty,
        'Motivo': s.reason || 'IA',
        'Stock Destino': prod ? (prod.stock_by_wh?.[selectedWarehouseId!] || 0) : '?',
        'Venta Destino': prod ? (prod.sales_by_wh?.[selectedWarehouseId!] || 0) : '?'
      };
    });

    const ws = createStyledSheet(exportData, 'A (Destino)');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Traspasos_IA");
    XLSX.writeFile(wb, `Analisis_Traspasos_IA_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const handleDownloadPurchasesExcel = () => {
    if (!purchaseOrders.length) return;
    // Use filtered + sorted data
    const dataToExport = (filteredPurchaseOrders.length ? filteredPurchaseOrders : purchaseOrders).map((line: any) => ({
      'Líneas de la orden/Referencia de L.':                   line.order_ref,
      'Líneas de la orden/Barcode':                            line.barcode,
      'Líneas de la orden/Descripción':                        line.description,
      'Líneas de la orden/Cantidad':                           line.qty,
      'Fecha límite de la orden':                              line.date_planned ? line.date_planned.slice(0, 10) : '',
      'Líneas de la orden/Líneas de factura/Fecha de la orden': line.date_order ? line.date_order.slice(0, 10) : '',
      'Proveedor':                                             normalizeExportText(line.supplier),
      'Estado':                                                line.state_label,
      'Estado de entrega':                                     line.delivery_status,
      'Comprador':                                             line.buyer,
      'Lead Time (días)':                                      line.lead_time_days ?? '',
    }));
    const ws = XLSX.utils.json_to_sheet(dataToExport);
    // Auto-width columns
    if (dataToExport.length > 0) {
      const colWidths = Object.keys(dataToExport[0]).map((key: string) => ({
        wch: Math.min(50, Math.max(key.length, ...dataToExport.slice(0, 200).map((d: any) => String(d[key] ?? '').length)) + 2)
      }));
      ws['!cols'] = colWidths;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Compras');
    XLSX.writeFile(wb, `Stock_Pro_Compras_${new Date().toISOString().split('T')[0]}.xlsx`);
    setShowActionsDropdown(false);
  };

  const handlePurchaseAnalysisExport = async () => {
    if (paExporting) return;
    setPaExporting(true);
    try {
      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || '';

      // Clean warehouse names: "ALMACEN CENTRAL: Recepciones" → "ALMACEN CENTRAL"
      const cleanWhNames = paWarehouses.map(wh => wh.split(':')[0].trim());

      // Solo mandar categorías si el usuario seleccionó un SUBCONJUNTO explícito.
      // Si seleccionó todas (o ninguna), no filtrar por categoría en el backend.
      const effectiveCategoryFilter =
        paCategories.length > 0 && paCategories.length < paAvailableCategories.length
          ? paCategories
          : [];

      const body = {
        date_from:        paDateFrom,
        date_to:          paDateTo,
        warehouse_names:  cleanWhNames,
        category_names:   effectiveCategoryFilter,
        supplier_names:   paSuppliers,
        product_barcodes: [],
        abc_coverage:     Object.fromEntries(
          Object.entries(paCoverage).map(([k, v]) => [k, Number(v) || 0])
        ),
        purchase_factor:  Object.fromEntries(
          Object.entries(paPurchaseFactor).map(([k, v]) => [k, Number(v) || 0])
        ),
        include_transfers: paIncludeTransfers,
        include_archived: showArchived,
      };

      const res = await fetch('/api/purchase-suggestion', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Token': token },
        body: JSON.stringify(body),
      });
      const data = await res.json();
      if (data.error) throw new Error(data.error);

      const { rows, warehouses: whNames, warehouse_companies: whCompanies, days } = data as {
        rows: any[];
        warehouses: string[];
        warehouse_companies?: Record<string, number | null>;
        days: number;
      };

      if (!rows?.length) {
        alert('No hay datos para exportar con los filtros seleccionados.');
        return;
      }

      // Seller: si hay un único proveedor seleccionado usarlo, sino blank
      const sellerLabel = paSuppliers.length === 1 ? paSuppliers[0] : '';
      const warehouseColumns = whNames.map((name) => ({
        key: name,
        label: getWarehouseAbbreviation(name),
      }))

      // Mín/Máx/Stock de Seguridad calculado (ATI-PA-INV-003) sobre las salas seleccionadas
      // en este export. El backend no trae historial mensual (xyz_wh) en /api/purchase-suggestion,
      // así que se cruza por barcode/código con `products` (ya cargado en pantalla, sí trae xyz_wh)
      // y se corre el mismo motor que la pestaña "Calc. Min/Max" del detalle de producto.
      // No se exponen como columnas del Excel, pero se siguen calculando (rowData las lleva igual).
      const nameToWhId: Record<string, string> = {}
      for (const wh of warehouses) { if (wh.id != null) nameToWhId[wh.name] = String(wh.id) }
      const selectedWhIds = whNames.map(n => nameToWhId[n]).filter(Boolean)
      const productByBarcode = new Map<string, any>()
      for (const p of products) {
        if (p.barcode) productByBarcode.set(String(p.barcode), p)
        else if ((p as any).default_code) productByBarcode.set(String((p as any).default_code), p)
      }
      // Nombre de almacén/sala por id — para traducir restricted_warehouse_ids (ids) del
      // producto a los nombres usados como `key` en warehouseColumns/per_wh (ver abajo).
      const whNameById: Record<string, string> = {}
      for (const wh of warehouses) { if (wh.id != null) whNameById[String(wh.id)] = wh.name }

      const enrichedRows = (rows as PurchaseSuggestionRow[]).map((rowData) => {
        const product = productByBarcode.get(String(rowData.barcode || rowData.default_code || ''))
        if (!product) return rowData
        // "Restringir Almacenes" (Odoo, restrinct_warehouse_ids) → nombres de almacén/sala
        // donde este producto NO debería comprarse/reponerse (ver buildPurchaseAnalysisSheet).
        const restrictedWarehouseNames = ((product as any).restricted_warehouse_ids || [])
          .map((wid: number) => whNameById[String(wid)])
          .filter(Boolean) as string[]

        const xyzWh = ((product as any).xyz_wh || {}) as Record<string, number[]>
        const monthlySales = Array.from({ length: 12 }, (_, i) =>
          selectedWhIds.reduce((sum, whId) => sum + (xyzWh[whId]?.[i] || 0), 0)
        )
        if (!monthlySales.some(v => v > 0)) return { ...rowData, restricted_warehouse_names: restrictedWarehouseNames }
        const xyzClass = (product as any).xyz_360d || (product as any).xyz_180d || (product as any).xyz_90d || 'X'
        const out = calculateMinMax({
          monthlySales,
          abcClass: rowData.abc || 'C',
          xyzClass,
          uomPackage: rowData.uom_package || 0,
          defaultCode: rowData.default_code || '',
        })
        if (!out.reference) return { ...rowData, restricted_warehouse_names: restrictedWarehouseNames }
        return {
          ...rowData,
          min_calculado: out.reference.min,
          max_calculado: out.reference.max,
          stock_seguridad_calculado: out.reference.safetyStock,
          restricted_warehouse_names: restrictedWarehouseNames,
        }
      })

      const { purchaseSheet, transferSheet } = buildPurchaseAnalysisSheet({
        rows: enrichedRows,
        warehouseColumns,
        warehouseCompanies: whCompanies || {},
        abcCoverage: Object.fromEntries(
          Object.entries(paCoverage).map(([key, value]) => [key.toUpperCase(), Number(value) || 0])
        ),
        sellerLabel,
        days,
        showWarehouseColumns: paShowSalaColumns,
      })

      const wb = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(wb, purchaseSheet, 'Pedido Sugerido')
      XLSX.utils.book_append_sheet(wb, transferSheet, 'Traspaso Sugerido')
      XLSX.writeFile(wb, `Pedido_Sugerido_${paDateFrom}_${paDateTo}.xlsx`);
      setShowPurchaseAnalysisModal(false);
      setPaStep(1);
    } catch (err: any) {
      alert(`Error al exportar: ${err.message || 'Error desconocido'}`);
    } finally {
      setPaExporting(false);
    }
  };


  // --- 1. Load Data ---
  useEffect(() => {
    // Check Auth
    let token = localStorage.getItem('stock_token')
    if (!token) {
      token = sessionStorage.getItem('stock_token')
    }

    if (!token) {
      setAuthChecking(false)
      return
    }

    // Verify Token — retry on network/502 errors. El backend puede reciclarse solo
    // (SIGTERM grácil + restart) para prevenir OOM: esa ventana de indisponibilidad
    // observada en producción es de ~60-110s. Con 5 intentos a 4s (~16-20s) el login
    // se rendía ANTES de que el backend volviera. 20 intentos a 8s cubren ~150s de
    // margen, sin cambiar el comportamiento para el caso normal (login exitoso en el
    // primer intento no se ve afectado).
    const verifyWithRetry = (attemptsLeft: number) => {
      fetch('/api/verify_token', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ token })
      })
        .then(async r => {
          // Token inválido/expirado: no es caída de backend. Limpiar y mandar a login.
          if (r.status === 401 || r.status === 403) {
            localStorage.removeItem('stock_token')
            sessionStorage.removeItem('stock_token')
            setIsAuthenticated(false)
            setAuthChecking(false)
            return null
          }
          if (!r.ok) throw new Error(`HTTP ${r.status}`)
          return r.json()
        })
        .then(data => {
          if (!data) return  // ya manejado (401/403)
          if (data.status === 'success') {
            setIsAuthenticated(true)
            setUserProfile({
              username: data.user || 'Usuario',
              avatar: data.avatar || null,
              warehouseAccess: normalizeWarehouseAccess(data.warehouse_access),
              ...extractPermissionFlags(data),
            })
          }
          setAuthChecking(false)
        })
        .catch(() => {
          if (attemptsLeft > 1) {
            console.log(`⏳ Backend no disponible, reintentando... (${attemptsLeft - 1} intentos restantes)`)
            setTimeout(() => verifyWithRetry(attemptsLeft - 1), 8000)
          } else {
            console.warn("⚠️ No se pudo conectar al backend tras varios intentos.")
            setAuthChecking(false)
          }
        })
    }
    verifyWithRetry(20)

  }, [])

  const initialLoadRef = useRef(true)
  const fetchProducts = useCallback((forceSync: boolean = false) => {
    // Prevent concurrent fetches
    if (isFetchingRef.current) return;
    isFetchingRef.current = true;

    // Cancel any previous timer to prevent multiple polling loops
    if (syncPollTimerRef.current) {
      clearTimeout(syncPollTimerRef.current);
      syncPollTimerRef.current = null;
    }

    // Only set loading on initial load or forced sync - never on automatic refresh
    if (forceSync || initialLoadRef.current) setLoading(true)
    const url = forceSync ? '/api/products?sync=true' : '/api/products'
    const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''

    if (forceSync) {
      console.log("🔄 Iniciando sincronización forzada con Odoo... Esto puede tardar unos segundos.");
    } else {
      console.log("📦 Cargando datos de productos desde el caché...");
    }

    fetch(url, {
      headers: { 'X-Token': token }
    })
      .then(async r => {
        if (!r.ok) {
          // Backend temporarily down (502/503/etc) — retry silently
          isFetchingRef.current = false
          syncPollTimerRef.current = setTimeout(() => fetchProducts(false), 15000)
          return null
        }
        const h_sync = r.headers.get("X-Is-Syncing");
        const h_cache_version = r.headers.get("X-Last-Update");
        const h_next_sync = r.headers.get("X-Next-Sync");
        const data = await r.json();
        return { data, h_sync, h_cache_version, h_next_sync };
      })
      .then((result) => {
        if (!result) return
        const { data, h_sync, h_cache_version, h_next_sync } = result
        const mustHideObservedAndys = (
          userProfile.warehouseAccess === 'ANDYS_YY_SALAS_ONLY'
          || userProfile.username.trim().toLowerCase() === 'carlos'
        )
        const visibleWarehousesForUser = (data.warehouses || []).filter((warehouse: any) => (
          !OBSOLETE_WAREHOUSE_IDS.includes(warehouse.id)
          && !HIDDEN_WAREHOUSE_IDS.includes(warehouse.id)
          && !(mustHideObservedAndys && isObservadoWarehouse(warehouse))
        ))
        // Handle "syncing" response status
        if (data.status === 'syncing') {
          setIsSyncing(true)
          console.log("⏳ El servidor ya está sincronizando. Reintentando en unos segundos...");
          if (data.products) {
            if (h_cache_version) loadedCacheVersionRef.current = h_cache_version
            setLastUpdate(data.last_update)
            setNextSync(h_next_sync || data.next_sync)
            setWarehouses([{ id: null, name: 'VISTA GLOBAL' }, ...visibleWarehousesForUser])
            {
              const _loaded = data.products.map((p: any) => normalizeProductStock(p, showNegativeStock))
              cacheProductsRef.current = _loaded
              const _visible = filterArchived(_loaded, showArchivedRef.current)
              if (customRangeRef.current) {
                setProducts(buildCustomRangeProducts(_visible, customRangeSalesRef.current, customRangeRef.current.days, visibleWarehousesForUser, customRangeWidsRef.current, customRangeScopeIdsRef.current))
              } else {
                setProducts(_visible)
              }
            }
          }
          setLoading(false)
          isFetchingRef.current = false
          // Keep polling until sync finishes — without ?sync=true to avoid re-triggering
          syncPollTimerRef.current = setTimeout(() => fetchProducts(false), 15000)
          return
        }

        const serverIsSyncing = h_sync ? h_sync === 'true' : (data.is_syncing === true);
        setIsSyncing(serverIsSyncing)

        if (serverIsSyncing) {
          console.log("⏳ El backend reporta sincronización en curso (background)...")
          syncPollTimerRef.current = setTimeout(() => fetchProducts(false), 15000)
        }

        console.log(`✅ Datos recibidos: ${data.products?.length || 0} productos. Última sincro: ${data.last_update}`);

        if (h_cache_version) loadedCacheVersionRef.current = h_cache_version
        setLastUpdate(data.last_update)
        setNextSync(data.next_sync)
        setGlobalStats(data.global_stats)
        setAbcSummary(data.abc_summary)

        const whs = visibleWarehousesForUser
        setWarehouses([{ id: null, name: 'VISTA GLOBAL' }, ...whs])

        setSelectedWarehouseId(prev => prev === undefined ? null : prev)

        const loaded: Product[] = data.products.map((p: any) => normalizeProductStock(p, showNegativeStock))

        cacheProductsRef.current = loaded
        const visible = filterArchived(loaded, showArchivedRef.current)
        // Si hay un rango personalizado activo, re-aplicarlo sobre los datos frescos del sync
        // (en vez de revertir a las ventanas preset del cache).
        // startTransition: el cambio de `products` dispara toda la cadena de useMemo pesada
        // (miles de productos, decenas de pasadas). Marcarlo como transición deja a React
        // trocear ese render en vez de bloquear el hilo principal de una sola vez.
        startTransition(() => {
          if (customRangeRef.current) {
            setProducts(buildCustomRangeProducts(visible, customRangeSalesRef.current, customRangeRef.current.days, whs, customRangeWidsRef.current, customRangeScopeIdsRef.current))
          } else {
            setProducts(visible)
          }
          setLoading(false)
        })
        initialLoadRef.current = false
        isFetchingRef.current = false
      })
      .catch(err => {
        console.error("❌ Error al cargar productos:", err)
        setLoading(false)
        initialLoadRef.current = false
        isFetchingRef.current = false
        // Retry on network error
        syncPollTimerRef.current = setTimeout(() => fetchProducts(false), 30000)
      })
      // Safety timeout: ensure loading resets after 60 seconds
      .finally(() => {
        const safetyTimeout = setTimeout(() => {
          if (isFetchingRef.current) {
            console.warn("⚠️ Safety timeout: resetting stuck fetch state")
            isFetchingRef.current = false
            setLoading(false)
          }
        }, 60000)
        return () => clearTimeout(safetyTimeout)
      })
	  }, [showNegativeStock, userProfile.username, userProfile.warehouseAccess])

  // Consultar sólo el estado (respuesta pequeña) para que una pestaña abierta detecte la
  // sincronización de 30 minutos. Los ~70 MB del catálogo se descargan únicamente cuando
  // cambia la versión del cache; mientras corre el proceso sólo se actualiza el indicador.
  const refreshSyncStatus = useCallback(async () => {
    if (!isAuthenticated) return

    const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || ''
    if (!token) return

    try {
      const response = await fetch('/api/sync/status', { headers: { 'X-Token': token } })
      if (!response.ok) return

      const status = await response.json()
      setIsSyncing(status.is_syncing === true)
      setNextSync(status.next_sync || null)

      const serverCacheVersion = status.cache_version == null ? null : String(status.cache_version)
      const loadedCacheVersion = loadedCacheVersionRef.current
      if (!status.is_syncing && serverCacheVersion && loadedCacheVersion && serverCacheVersion !== loadedCacheVersion) {
        fetchProducts(false)
        // Las OCs se cargan una sola vez; sin esto, una pestaña abierta mezclaba nombres de
        // almacén viejos (OCs) con los nuevos (productos) tras un renombre en Odoo
        // (ej. "Expandia NUBA MEGACENTER" vs "... LPZ", 2026-10-27). Se vuelven a pedir al
        // abrir Compras / Análisis de compras, o ya mismo si están abiertos.
        setPurchasesLoaded(false)
      }
    } catch (error) {
      console.warn('⚠️ No se pudo consultar el estado de sincronización:', error)
    }
  }, [isAuthenticated, fetchProducts])

  useEffect(() => {
    if (!isAuthenticated) return

    refreshSyncStatus()
    const interval = window.setInterval(refreshSyncStatus, 15000)
    const refreshWhenVisible = () => {
      if (document.visibilityState === 'visible') refreshSyncStatus()
    }
    document.addEventListener('visibilitychange', refreshWhenVisible)

    return () => {
      window.clearInterval(interval)
      document.removeEventListener('visibilitychange', refreshWhenVisible)
    }
  }, [isAuthenticated, refreshSyncStatus])

  const toAdminPermissionUser = (u: any): AdminPermissionUser => ({
    username: u.username,
    warehouse_access: normalizeWarehouseAccess(u.warehouse_access),
    can_view_abc: u.can_view_abc === undefined ? true : !!u.can_view_abc,
    can_view_xyz: u.can_view_xyz === undefined ? true : !!u.can_view_xyz,
    can_view_cost: !!u.can_view_cost,
    can_view_warehome: !!u.can_view_warehome,
    hide_nuba: !!u.hide_nuba,
    can_export_odoo: !!u.can_export_odoo,
    is_admin: !!u.is_admin,
  })

  const fetchPermissionUsers = useCallback(async () => {
    if (!canManagePermissions) return
    setPermissionsLoading(true)
    setPermissionsError('')
    try {
      const res = await fetch('/api/admin/users/permissions', {
        headers: { 'X-Token': getAuthToken() }
      })
      const data = await res.json()
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`)
      setPermissionUsers((data.users || []).map(toAdminPermissionUser))
    } catch (err: any) {
      setPermissionsError(err.message || 'No se pudieron cargar los permisos')
    } finally {
      setPermissionsLoading(false)
    }
  }, [canManagePermissions])

  const handleOpenPermissions = () => {
    setShowActionsDropdown(false)
    setShowPermissionsModal(true)
    fetchPermissionUsers()
  }

  // Aplica un patch parcial (acceso a almacenes y/o cualquier flag booleano) a un usuario.
  // Todos los switches/selects de la tabla de permisos pasan por acá.
  const applyPermissionPatch = async (
    targetUser: AdminPermissionUser,
    patch: Partial<{ warehouse_access: WarehouseAccessMode } & Record<PermissionFlagKey, boolean>>
  ) => {
    setPermissionsSavingUser(targetUser.username)
    setPermissionsError('')
    try {
      const res = await fetch(`/api/admin/users/permissions/${encodeURIComponent(targetUser.username)}`, {
        method: 'PATCH',
        headers: {
          'Content-Type': 'application/json',
          'X-Token': getAuthToken(),
        },
        body: JSON.stringify(patch)
      })
      const data = await res.json()
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`)
      const updated = toAdminPermissionUser(data.user)
      setPermissionUsers(prev => prev.map(user => (
        user.username.toLowerCase() === updated.username.toLowerCase() ? updated : user
      )))
      if (updated.username.toLowerCase() === userProfile.username.toLowerCase()) {
        setUserProfile(prev => ({
          ...prev,
          warehouseAccess: updated.warehouse_access,
          canViewAbc: updated.can_view_abc,
          canViewXyz: updated.can_view_xyz,
          canViewCost: updated.can_view_cost,
          canViewWarehome: updated.can_view_warehome,
          hideNuba: updated.hide_nuba,
          canExportOdoo: updated.can_export_odoo,
          isAdmin: updated.is_admin,
        }))
        fetchProducts(false)
      }
    } catch (err: any) {
      setPermissionsError(err.message || 'No se pudo actualizar el permiso')
    } finally {
      setPermissionsSavingUser(null)
    }
  }

  const handlePermissionFlagToggle = (targetUser: AdminPermissionUser, flag: PermissionFlagKey) => {
    return applyPermissionPatch(targetUser, { [flag]: !targetUser[flag] } as Record<PermissionFlagKey, boolean>)
  }

  useEffect(() => {
    if (isAuthenticated) {
      fetchProducts(false) // Use cache on initial load
    }
  }, [isAuthenticated, fetchProducts])

  const fetchPurchaseOrders = useCallback(async () => {
    if (purchasesLoading) return;
    setPurchasesLoading(true);
    setPurchasesError(null);
    try {
      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || '';
      const res = await fetch('/api/purchase-orders', {
        headers: { 'X-Token': token }
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (data.error) throw new Error(data.error);
      setPurchaseOrders(data.lines || []);
      setPurchasesLoaded(true);
    } catch (err: any) {
      setPurchasesError(err.message || 'Error al cargar órdenes de compra');
    } finally {
      setPurchasesLoading(false);
    }
  }, [purchasesLoading]);

  // Auto-fetch purchases when view opens or modal opens
  useEffect(() => {
    if ((currentView === 'purchases' || showPurchaseAnalysisModal) && !purchasesLoaded && !purchasesLoading) {
      fetchPurchaseOrders();
    }
  }, [currentView, showPurchaseAnalysisModal, purchasesLoaded, purchasesLoading, fetchPurchaseOrders]);

  const fetchAllSuppliers = useCallback(async () => {
    try {
      const token = localStorage.getItem('stock_token') || sessionStorage.getItem('stock_token') || '';
      const res = await fetch('/api/suppliers', {
        headers: { 'X-Token': token }
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (data.error) throw new Error(data.error);
      setAllOdooSuppliers(data.suppliers || []);
    } catch (err) {
      // Silencioso: si falla, el modal cae de vuelta a los proveedores derivados de las OC
    } finally {
      setAllSuppliersLoaded(true);
    }
  }, []);

  // Trae TODOS los proveedores de Odoo (no solo los de OC de los últimos 30 días)
  // para que el buscador de Análisis de Compras los liste todos.
  useEffect(() => {
    if (showPurchaseAnalysisModal && !allSuppliersLoaded) {
      fetchAllSuppliers();
    }
  }, [showPurchaseAnalysisModal, allSuppliersLoaded, fetchAllSuppliers]);

  useEffect(() => {
    setPurchasesVisibleOrderCount(500);
  }, [purchasesFilterState, purchasesSearch, purchasesDateFrom, purchasesDateTo]);

  // Track if user has active unsaved work to prevent interrupts
  const hasActiveWorkRef = useRef(false)
  useEffect(() => {
    const hasQty = Object.keys(transferQuantities).some(k => transferQuantities[Number(k)] && transferQuantities[Number(k)] !== '0')
    const hasStaged = stagedGlobalTransfers.length > 0
    hasActiveWorkRef.current = ((currentView === 'transfers') && hasQty) || hasStaged
  }, [currentView, transferQuantities, stagedGlobalTransfers])

  // Timer to refresh countdown (disabled - was causing unwanted refreshes)
  useEffect(() => {
    const interval = setInterval(() => {
      setTimer(t => t + 1)
    }, 30000)
    return () => clearInterval(interval)
  }, [])

  // Filters Visibility Logic
  const hasActiveFilters = useMemo(() => {
    if (currentView === 'products') {
      return (
        productSearchTerm !== '' ||
        selectedProductIds.length > 0 ||
        selectedProvider.length > 0 ||
        selectedCategory.length > 0 ||
        selectedTag.length > 0 ||
        selectedProductCategory.length > 0 ||
        selectedCategoryStore.length > 0 ||
        selectedStatus !== 'All' ||
        selectedProductType !== 'All' ||
        selectedBrand !== 'All' ||
        selectedCoverage.length > 0 ||
        selectedOrigin.length > 0 ||
        showOnlyDeficient ||
        showOnlyPending ||
        showOnlyOutOfStock ||
        showOnlyOutOfStockWithPending ||
        pendingDays !== null ||
        groupBy !== null
      );
    } else {
      // In Transfers view, check both transfer-specific and common filters
      return (
        transferSearchTerm !== '' ||
        transferCoverageFilter.length > 0 ||
        selectedProvider.length > 0 ||
        selectedOrigin.length > 0 ||
        selectedTag.length > 0 ||
        selectedCategory.length > 0 ||
        selectedProductCategory.length > 0 ||
        selectedCategoryStore.length > 0
      );
    }
  }, [
    currentView,
    productSearchTerm, selectedProductIds, selectedProvider, selectedCategory, selectedTag,
    selectedProductCategory, selectedCategoryStore, selectedStatus,
    selectedProductType, selectedBrand, selectedCoverage, selectedOrigin,
    transferSearchTerm, transferCoverageFilter,
    showOnlyDeficient, showOnlyPending, showOnlyOutOfStock,
    showOnlyOutOfStockWithPending, pendingDays, groupBy
  ]);

  // --- 2. Update Product Data based on Warehouse ---
  const baseProcessedProducts = useMemo(() => {
    if (products.length === 0) return []

    return products.map(p => {
      const searchStr = `${p.name} ${p.barcode || ''}`.toLowerCase();
      const isGlobal = selectedWarehouseId === null

      const specificStock = isGlobal ? (p as any).total_stock : ((p as any).stock_by_wh?.[selectedWarehouseId!] ?? 0)
      const wid = selectedWarehouseId != null ? String(selectedWarehouseId) : ''
      const specificSales = isGlobal
        ? (salesPeriodDays === 90 ? ((p as any).sales_90d || 0) : salesPeriodDays === 180 ? ((p as any).sales_180d || 0) : ((p as any).sales_30d || 0))
        : (salesPeriodDays === 90 ? ((p as any).sales_by_wh_90d?.[wid] ?? 0) : salesPeriodDays === 180 ? ((p as any).sales_by_wh_180d?.[wid] ?? 0) : ((p as any).sales_by_wh?.[selectedWarehouseId!] ?? 0))
      // Monto en Bs vendido: igual criterio que specificSales (global vs sala seleccionada).
      const specificRevenue = isGlobal
        ? (salesPeriodDays === 90 ? ((p as any).revenue_90d || 0) : salesPeriodDays === 180 ? ((p as any).revenue_180d || 0) : ((p as any).revenue_30d || 0))
        : (salesPeriodDays === 90 ? ((p as any).revenue_by_wh_90d?.[wid] ?? 0) : salesPeriodDays === 180 ? ((p as any).revenue_by_wh_180d?.[wid] ?? 0) : ((p as any).revenue_by_wh?.[selectedWarehouseId!] ?? 0))

      // ABC sigue la ventana de ventas seleccionada (30/90/180).
      // Se guarda crudo ('' si sin ventas); el display decide E vs '-' según stock.
      const abcCat = getAbcGlobal(p, salesPeriodDays)

      // ABC Sucursal (Store-specific ABC)
      let abcStoreCat = ''
      if (!isGlobal) {
        abcStoreCat = getAbcWh(p, selectedWarehouseId!, salesPeriodDays)
      }

      const coverage = getCoverageDays(specificStock, specificSales, salesPeriodDays) ?? 999

      let status: "Normal" | "Deficiente" | "Sin Stock" = "Normal"
      if (specificStock <= 0) status = "Sin Stock"
      else if (coverage < 7) status = "Deficiente"

      // Process Pending with Date Filter & Warehouse
      let pendingList = ((p as any).pending_orders || []).map((o: any) => ({
        ...o,
        // Keep original dates, don't overwrite with date_planned specifically
        date: o.date_order || o.create_date || o.date
      }))

      if (!isGlobal) {
        pendingList = pendingList.filter((o: any) => o.warehouse_id === selectedWarehouseId)
      }

      if (pendingDays !== null) {
        const now = new Date()
        const getLocalDateStr = (d: Date) => {
          const year = d.getFullYear()
          const month = String(d.getMonth() + 1).padStart(2, '0')
          const day = String(d.getDate()).padStart(2, '0')
          return `${year}-${month}-${day}`
        }

        const todayStr = getLocalDateStr(now)
        const yesterdayDate = new Date()
        yesterdayDate.setDate(now.getDate() - 1)
        const yesterdayStr = getLocalDateStr(yesterdayDate)

        const threeDaysDate = new Date()
        threeDaysDate.setDate(now.getDate() - 3)
        const threeDaysStr = getLocalDateStr(threeDaysDate)

        const sevenDaysDate = new Date()
        sevenDaysDate.setDate(now.getDate() - 7)
        const sevenDaysStr = getLocalDateStr(sevenDaysDate)

        pendingList = pendingList.filter((o: any) => {
          // STRICT: Only use date_order for age filter
          if (!o.date_order) return false

          const orderDatePart = o.date_order.substring(0, 10)

          if (pendingDays === 1) { // Solo Hoy
            return orderDatePart === todayStr
          } else if (pendingDays === 2) { // Ayer
            return orderDatePart === yesterdayStr
          } else if (pendingDays === 3) { // 3 días (excluyendo hoy y ayer)
            return orderDatePart < yesterdayStr && orderDatePart >= threeDaysStr
          } else if (pendingDays === 7) { // 1 semana (excluyendo hoy, ayer y hace 3 días)
            return orderDatePart < threeDaysStr && orderDatePart >= sevenDaysStr
          }
          return true
        })
      }

      const calculatedPending = pendingList.reduce((acc: number, curr: any) => acc + curr.qty, 0)

      return {
        ...p,
        currentStock: specificStock,
        currentSales: specificSales,
        currentSalesGlobal: salesPeriodDays === 90 ? ((p as any).sales_90d || 0) : salesPeriodDays === 180 ? ((p as any).sales_180d || 0) : ((p as any).sales_30d || 0),
        currentRevenue: specificRevenue,
        abc_category: abcCat,
        abc_category_store: abcStoreCat,
        coverage: Math.round(coverage),
        currentStatus: status,
        currentPending: calculatedPending,
        filteredPendingOrders: pendingList,
        _searchStr: searchStr,
        // CLEAN CATEGORY NAME
        category_name: (p.category_name || '').replace(/^All products \/ /, '')
      }
    })
  }, [products, selectedWarehouseId, pendingDays, salesPeriodDays])

  const processedProducts = useMemo(() => {
    return baseProcessedProducts; // Removed filter to ensure all products are visible
  }, [baseProcessedProducts])

  // ABC T (consolidado) coherente con su scope + resistente a outliers de captura.
  // Aplica a las tres vistas consolidadas (ANDYS / NUBA / ALL); cada una ranquea Pareto
  // sobre las ventas sumadas de SUS salas. null en vistas no consolidadas.
  const consolidatedAbcByProduct = useMemo(() => {
    if (!isConsolidatedWarehouseColumnFilter(warehouseColumnFilter)) return null
    return buildConsolidatedAbcMap(products, warehouses, warehouseColumnFilter, salesPeriodDays)
  }, [products, warehouses, warehouseColumnFilter, salesPeriodDays])

  const warehouseIdsByScopedGroup = useMemo(() => {
    return SCOPED_WAREHOUSE_BASE_GROUPS.reduce((acc, group) => {
      acc[group] = warehouses
        .filter((warehouse) => matchesWarehouseBaseGroup(warehouse, group))
        .map((warehouse) => warehouse.id)
        .filter((id): id is number => typeof id === 'number');
      return acc;
    }, {} as Record<ScopedWarehouseBaseGroup, number[]>);
  }, [warehouses]);

  const productMetricsByScopedGroup = useMemo(() => {
    return SCOPED_WAREHOUSE_BASE_GROUPS.reduce((acc, group) => {
      const warehouseIds = warehouseIdsByScopedGroup[group];
      const metrics = new Map<number, { stock: number, sales30: number, sales90: number, sales180: number }>();

      products.forEach((product: any) => {
        let stock = 0;
        let sales30 = 0;
        let sales90 = 0;
        let sales180 = 0;

        warehouseIds.forEach((warehouseId) => {
          const wid = String(warehouseId);
          stock += product.stock_by_wh?.[warehouseId] || 0;
          sales30 += product.sales_by_wh?.[warehouseId] || 0;
          sales90 += product.sales_by_wh_90d?.[wid] || 0;
          sales180 += product.sales_by_wh_180d?.[wid] || 0;
        });

        metrics.set(product.id, { stock, sales30, sales90, sales180 });
      });

      acc[group] = metrics;
      return acc;
    }, {} as Record<ScopedWarehouseBaseGroup, Map<number, { stock: number, sales30: number, sales90: number, sales180: number }>>);
  }, [products, warehouseIdsByScopedGroup]);


  // --- 3. Filter Logic ---
  // --- 3. Filter Logic & Dynamic Counts ---
  const productMatchStates = useMemo(() => {
    const baseProducts = (currentView === 'transfers')
      ? (selectedWarehouseId ? processedProducts : baseProcessedProducts)
      : processedProducts;

    const lowProductSearch = debouncedProductSearch.trim().toLowerCase();
    const lowTransferSearch = debouncedTransferSearch.trim().toLowerCase();
    const isCamiUser = userProfile.username.toLowerCase() === 'cami';
    const savedLow = isCamiUser ? savedSearchTerms.map(t => t.toLowerCase()) : [];
    const allProductTerms = [lowProductSearch, ...savedLow].filter(Boolean);
    const allTransferTerms = [lowTransferSearch, ...savedLow].filter(Boolean);

    // Optimize: Pre-filter warehouses outside the main loop
    const isTransfersOrML = currentView === 'transfers';
    let groupWhsCoverage: any[] = [];
    if (isTransfersOrML && transferCoverageFilter.length > 0) {
      if (!selectedWarehouseId) {
        if (warehouseColumnFilter === 'TOTAL_ALL') {
          groupWhsCoverage = getConsolidatedScopeWarehouses(warehouses, 'TOTAL_ALL');
        } else if (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA') {
          groupWhsCoverage = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter);
        }
      }
    }

    return baseProducts.map((p: any) => {
      const providerName = p.provider || 'Sin Proveedor';
      const originName = p.origen || 'N/A';
      const bName = p.brand_name || 'N/A';
      const productSegment = ['FRUVER', 'CARNICERIA', 'GRANIPAN'].includes(bName) ? bName : 'Ninguno';
      const pCat = p.category_name || 'N/A';
      const tags = p.tags || [];
      // Filtro ABC coherente con lo mostrado: respeta la ventana (30/90/180) y, en vistas
      // consolidadas de traspasos, usa el ABC del grupo (mismo mapa que la columna ABC T),
      // no el ABC global de toda la empresa. Antes usaba p.abc_category (siempre 30d, global).
      const isConsolidatedTransfersView = (currentView === 'transfers') && !!consolidatedAbcByProduct;
      // Ya no existe la clase 'E': mismo criterio que displayAbc en la columna ABC T
      // (D si tiene stock, '-' si no tiene nada), para que el filtro coincida con lo mostrado.
      const noDataAbc = (Number(p.total_stock) || 0) > 0 ? 'D' : '-';
      const abcGlobal = (isConsolidatedTransfersView ? (consolidatedAbcByProduct![String(p.id)] || '') : getAbcGlobal(p, salesPeriodDays)) || noDataAbc;

      // En vista de traspasos: si el origen es un Almacén, usamos el ABC del DESTINO.
      // Si no es almacén (traspaso entre salas), usamos el ABC del ORIGEN.
      const abcStore = p.abc_category_store || noDataAbc;

      const matchesProvider = selectedProvider.length === 0 || selectedProvider.includes(providerName);
      const matchesOrigin = selectedOrigin.length === 0 || selectedOrigin.includes(originName);
      const matchesTag = selectedTag.length === 0 || selectedTag.some(tag => tags.includes(tag));
      const matchesCategory = selectedCategory.length === 0 || selectedCategory.includes(abcGlobal);
      const matchesProductCategory = selectedProductCategory.length === 0 || selectedProductCategory.includes(pCat);
      const matchesCategoryStore = selectedCategoryStore.length === 0 || selectedCategoryStore.includes(abcStore);

      if (currentView === 'transfers') {
        const matchesSearch = allTransferTerms.length === 0 || allTransferTerms.some(t => p._searchStr.includes(t));

        const stockInTarget = transferTargetWarehouse ? (p.stock_by_wh?.[transferTargetWarehouse] || 0) : 0;
        const hasStockSomewhere = p.total_stock > 0 || (p.stock_by_wh && Object.keys(p.stock_by_wh).length > 0);

        const totalStock = p.total_stock || 0;
        const totalSales = salesPeriodDays === 90 ? ((p as any).sales_90d || 0) : salesPeriodDays === 180 ? ((p as any).sales_180d || 0) : (p.sales_30d || 0);
        const hasStockOrSales = totalStock > 0 || totalSales > 0;

        // Quiebre total (stock 0 en TODAS las salas) con ventas, o con 'MOSTRANDO TODOS' activo,
        // debe seguir visible en coberturas. Sin sala destino fija, ya no se excluye por stock 0
        // cuando hay actividad de ventas o el toggle global está activo.
        const matchesStockMode = transferTargetWarehouse
          ? (stockInTarget > 0)
          : (hasStockSomewhere || hasStockOrSales || showAllProducts);

        // Filtro de cobertura
        let matchesCoverage = true;
        if (transferCoverageFilter.length > 0) {
          let covStock: number;
          let covSales: number;
          if (selectedWarehouseId) {
            // Sucursal específica seleccionada
            const wid = String(selectedWarehouseId);
            covStock = p.stock_by_wh?.[selectedWarehouseId] || 0;
            covSales = salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[selectedWarehouseId] || 0);
          } else if (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ALL') {
            // Grupo consolidado: sumar stock y ventas de las sucursales del grupo (sin almacenes de almacenaje)
            // Ya pre-filtramos groupWhsCoverage arriba
            covStock = getConsolidatedStockForFilter(p, warehouses, warehouseColumnFilter);
            covSales = groupWhsCoverage.reduce((s: number, w: any) => {
              const wid = String(w.id);
              return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
            }, 0);
          } else {
            // Vista global: totales
            covStock = p.total_stock || 0;
            covSales = salesPeriodDays === 90 ? (p.sales_90d || 0) : salesPeriodDays === 180 ? (p.sales_180d || 0) : (p.sales_30d || 0);
          }
          const coverage = getCoverageDaysFromVisibleStock(covStock, covSales, salesPeriodDays);
          matchesCoverage = transferCoverageFilter.some(option => matchesCoverageOption(coverage ?? 999, option));
        }

        return {
          p,
          matchesSearch,
          matchesProvider,
          matchesTag,
          matchesCategory,
          matchesProductCategory,
          matchesCategoryStore,
          matchesStock: isCamiUser || (matchesStockMode && (showAllProducts || hasStockOrSales)),
          matchesCoverage,
          matchesOrigin,
          matchesActivity: showAllProducts || isCamiUser || ((p as any).has_activity !== false),
          // For counts, we consider only Search and Stock as "Always Applied" for the base
          meta: { providerName, originName, bName, productSegment, pCat, tags, abcGlobal, abcStore }
        };
      } else {
        const matchesSearch = allProductTerms.length === 0 || allProductTerms.some(t => p._searchStr.includes(t));

        const matchesDeficient = !showOnlyDeficient || p.currentStatus === 'Deficiente' || p.currentStatus === 'Sin Stock';
        const matchesPending = !showOnlyPending || (p.currentPending ?? 0) > 0;
        const matchesOutOfStock = !showOnlyOutOfStock || ((p.currentStock ?? 0) <= 0 && (p.currentPending ?? 0) === 0 && (p.currentSales ?? 0) > 0);
        const matchesOutOfStockWithPending = !showOnlyOutOfStockWithPending || ((p.currentStock ?? 0) <= 0 && (p.currentPending ?? 0) > 0);
        const matchesStatus = selectedStatus === 'All' || p.currentStatus === selectedStatus;
        const matchesType = selectedProductType === 'All' || productSegment === selectedProductType;
        const matchesBrand = selectedBrand === 'All' || bName === selectedBrand;
        const matchesAge = pendingDays === null || (p.currentPending ?? 0) > 0;

        let matchesCoverage = true;
        if (selectedCoverage.length > 0) {
          const isGlobal = selectedWarehouseId === null;
          let specificStock: number;
          let specificSales: number;
          if (isGlobal && (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ALL')) {
            const groupWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter);
            specificStock = groupWhs.reduce((s: number, w: any) => s + ((p as any).stock_by_wh?.[w.id] || 0), 0);
            specificSales = groupWhs.reduce((s: number, w: any) => {
              const wid = String(w.id);
              return s + (salesPeriodDays === 90 ? ((p as any).sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? ((p as any).sales_by_wh_180d?.[wid] || 0) : ((p as any).sales_by_wh?.[w.id] || 0));
            }, 0);
          } else if (isGlobal) {
            specificStock = (p as any).total_stock;
            specificSales = salesPeriodDays === 90 ? ((p as any).sales_90d || 0) : salesPeriodDays === 180 ? ((p as any).sales_180d || 0) : ((p as any).sales_30d || 0);
          } else {
            const wid = String(selectedWarehouseId);
            specificStock = (p as any).stock_by_wh?.[selectedWarehouseId!] || 0;
            specificSales = salesPeriodDays === 90 ? ((p as any).sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? ((p as any).sales_by_wh_180d?.[wid] || 0) : ((p as any).sales_by_wh?.[selectedWarehouseId!] || 0);
          }
          const coverage = getCoverageDays(specificStock, specificSales, salesPeriodDays);
          matchesCoverage = selectedCoverage.some(option => matchesCoverageOption(coverage ?? 999, option));
        }

        return {
          p,
          matchesSearch,
          matchesProvider,
          matchesTag,
          matchesCategory,
          matchesProductCategory,
          matchesCategoryStore,
          matchesDeficient,
          matchesPending,
          matchesOutOfStock,
          matchesOutOfStockWithPending,
          matchesStatus,
          matchesType,
          matchesBrand,
          matchesAge,
          matchesOrigin,
          matchesCoverage,
          // Activity filter: showAllProducts=true includes ALL, otherwise only has_activity!=false
          matchesActivity: showAllProducts || isCamiUser || ((p as any).has_activity !== false),
          meta: { providerName, originName, bName, productSegment, pCat, tags, abcGlobal, abcStore }
        };
      }
    });
  }, [baseProcessedProducts, processedProducts, currentView, warehouses, selectedWarehouseId, debouncedTransferSearch, debouncedProductSearch, selectedProvider, selectedOrigin, selectedTag, selectedCategory, selectedProductCategory, selectedCategoryStore, selectedCoverage, transferTargetWarehouse, transferCoverageFilter, showOnlyDeficient, showOnlyPending, showOnlyOutOfStock, showOnlyOutOfStockWithPending, selectedStatus, selectedProductType, selectedBrand, pendingDays, warehouseColumnFilter, salesPeriodDays, showAllProducts, selectedProductIds, userProfile.username, savedSearchTerms, consolidatedAbcByProduct]);

  const matchesWarehouseGroupForProducts = useCallback((warehouse: any, group: WarehouseBaseGroup) => {
    return matchesWarehouseBaseGroup(warehouse, group);
  }, []);

  const getDefaultWarehouseIdForGroup = useCallback((group: WarehouseColumnFilter) => {
    if (isConsolidatedWarehouseColumnFilter(group)) return null;

    const effectiveGroup = getWarehouseBaseGroupFromColumnFilter(group);
    const preferredWarehouse = effectiveGroup === 'NUBA'
      ? warehouses.find(w => w.id !== null && w.name?.toUpperCase().includes('NUBA 21'))
      : effectiveGroup === 'ANDYS'
        ? warehouses.find(w => w.id !== null && w.name?.toUpperCase().includes('ANDYS SAN MIGUEL'))
        : warehouses.find(w => w.id !== null && matchesWarehouseGroupForProducts(w, effectiveGroup));

    if (preferredWarehouse?.id !== undefined) return preferredWarehouse.id;

    const fallbackWarehouse = warehouses.find(w => matchesWarehouseGroupForProducts(w, effectiveGroup) && w.id !== null);
    return fallbackWarehouse?.id ?? null;
  }, [warehouses, matchesWarehouseGroupForProducts]);

  const transferFilteredProducts = useMemo(() => {
    if (currentView !== 'transfers') return [];
    // En modo consolidado (TOTAL_ANDYS / TOTAL_NUBA / TOTAL_ALL) con filtro de cobertura activo,
    // ignoramos m.matchesCoverage (se aplica post-filtro definitivo más abajo)
    const skipMatchesCoverage = transferCoverageFilter.length > 0 &&
      (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ALL');
    const hasDraftSearch = transferSearchTerm !== '';
    let filtered = productMatchStates
      .filter(m => {
        const baseMatch = m.matchesProvider && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (skipMatchesCoverage || m.matchesCoverage) && (m as any).matchesActivity !== false;
        
        if (hasDraftSearch) {
          // Si hay búsqueda, mostrar fijados + resultados de búsqueda
          return (selectedProductIds.includes(Number(m.p.id)) || m.matchesSearch) && baseMatch;
        } else {
          // Si no hay búsqueda y hay fijados, mostrar solo fijados. Si no hay nada fijado, mostrar todo.
          if (selectedProductIds.length > 0) {
            return selectedProductIds.includes(Number(m.p.id)) && baseMatch;
          }
          return m.matchesSearch && baseMatch;
        }
      })
      .map(m => m.p);

    if (warehouseColumnFilter !== 'All' && warehouseColumnFilter !== 'TOTAL_ALL') {
      const group = getWarehouseBaseGroupFromColumnFilter(warehouseColumnFilter) as ScopedWarehouseBaseGroup;
      const groupMetrics = productMetricsByScopedGroup[group];
      filtered = filtered.filter(p => {
        const metrics = groupMetrics?.get(p.id);
        if (!metrics) return false;
        const totalGroupSales = salesPeriodDays === 90 ? metrics.sales90 : salesPeriodDays === 180 ? metrics.sales180 : metrics.sales30;
        return totalGroupSales > 0 || metrics.stock > 0;
      });
    }

    // Filtro de cobertura definitivo para TOTAL_ANDYS / TOTAL_NUBA / TOTAL_ALL: usa exactamente las mismas sucursales que muestra COV T
    if (transferCoverageFilter.length > 0 &&
      (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ALL')) {
      const consolidatedWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter);
      filtered = filtered.filter((p: any) => {
        const totalStock = getConsolidatedStockForFilter(p, warehouses, warehouseColumnFilter);
        const totalSales = consolidatedWhs.reduce((s: number, w: any) => {
          const wid = String(w.id);
          return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
        }, 0);
        const coverage = getCoverageDaysFromVisibleStock(totalStock, totalSales, salesPeriodDays);
        return transferCoverageFilter.some(option => matchesCoverageOption(coverage ?? 999, option));
      });
    }

    return filtered;
  }, [productMatchStates, currentView, warehouseColumnFilter, salesPeriodDays, transferCoverageFilter, productMetricsByScopedGroup, selectedProductIds]);

  const sortedTransferProducts = useMemo(() => {
    let products = [...transferFilteredProducts];
    // Precompute consolidated totals once (evita recalcular scope/whs en cada comparación → sort lento)
    const isCamiSort = userProfile.username.toLowerCase() === 'cami';
    const needsConsolTotals = transferSortBy === 'total_consolidated_sales' || transferSortBy === 'total_consolidated_stock';
    const needsConsolCov = transferSortBy === 'total_consolidated_cov';
    let consolTotalById: Map<number, number> | null = null;
    let consolCovById: Map<number, number> | null = null;
    if (needsConsolTotals || needsConsolCov) {
      const allWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL');
      const sortWhs = isCamiSort ? allWhs.filter((wh: any) => !isSimpleWarehouseName((wh.name || '').toUpperCase())) : allWhs;
      const salesOf = (p: any) => sortWhs.reduce((s: number, w: any) => {
        const wid = String(w.id);
        return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
      }, 0);
      const stockOf = (p: any) => sortWhs.reduce((s: number, w: any) => s + (p.stock_by_wh?.[w.id] || 0), 0);
      if (needsConsolTotals) {
        const isStock = transferSortBy === 'total_consolidated_stock';
        consolTotalById = new Map();
        for (const p of products) consolTotalById.set(Number(p.id), isStock ? stockOf(p) : salesOf(p));
      }
      if (needsConsolCov) {
        // COV T = cobertura consolidada (mismas salas que muestra la columna COV T). Sin ventas → 999.
        consolCovById = new Map();
        for (const p of products) {
          const cov = getCoverageDaysFromVisibleStock(stockOf(p), salesOf(p), salesPeriodDays);
          consolCovById.set(Number(p.id), cov === null ? 999 : cov);
        }
      }
    }
    return products.sort((a: any, b: any) => {
      // SIEMPRE fijados arriba
      const aPinned = selectedProductIds.includes(Number(a.id));
      const bPinned = selectedProductIds.includes(Number(b.id));
      if (aPinned && !bPinned) return -1;
      if (!aPinned && bPinned) return 1;

      if (!transferSortBy) return 0;

      let valA = 0;
      let valB = 0;

      if (transferSortBy === 'origin_stock') {
        if (transferTargetWarehouse) {
          valA = a.stock_by_wh?.[transferTargetWarehouse] || 0;
          valB = b.stock_by_wh?.[transferTargetWarehouse] || 0;
        }
      } else if (transferSortBy === 'origin_coverage') {
        if (transferTargetWarehouse) {
          const stockA = a.stock_by_wh?.[transferTargetWarehouse] || 0;
          const salesA = a.sales_by_wh?.[transferTargetWarehouse] || 0;
          valA = getCoverageDaysFromVisibleStock(stockA, salesA, salesPeriodDays) ?? 999;

          const stockB = b.stock_by_wh?.[transferTargetWarehouse] || 0;
          const salesB = b.sales_by_wh?.[transferTargetWarehouse] || 0;
          valB = getCoverageDaysFromVisibleStock(stockB, salesB, salesPeriodDays) ?? 999;
        }
      } else if (transferSortBy === 'dest_stock') {
        if (selectedWarehouseId) {
          valA = a.stock_by_wh?.[selectedWarehouseId] || 0;
          valB = b.stock_by_wh?.[selectedWarehouseId] || 0;
        }
      } else if (transferSortBy === 'dest_coverage') {
        if (selectedWarehouseId) {
          const stockA = a.stock_by_wh?.[selectedWarehouseId] || 0;
          const salesA = a.sales_by_wh?.[selectedWarehouseId] || 0;
          valA = getCoverageDaysFromVisibleStock(stockA, salesA, salesPeriodDays) ?? 999;

          const stockB = b.stock_by_wh?.[selectedWarehouseId] || 0;
          const salesB = b.sales_by_wh?.[selectedWarehouseId] || 0;
          valB = getCoverageDaysFromVisibleStock(stockB, salesB, salesPeriodDays) ?? 999;
        }
      } else if (transferSortBy === 'transfer_qty') {
        valA = Number(transferQuantities[a.id] || 0);
        valB = Number(transferQuantities[b.id] || 0);
      } else if (transferSortBy === 'origin_sales') {
        if (transferTargetWarehouse) {
          valA = a.sales_by_wh?.[transferTargetWarehouse] || 0;
          valB = b.sales_by_wh?.[transferTargetWarehouse] || 0;
        }
      } else if (transferSortBy === 'dest_sales') {
        if (selectedWarehouseId) {
          valA = a.sales_by_wh?.[selectedWarehouseId] || 0;
          valB = b.sales_by_wh?.[selectedWarehouseId] || 0;
        }
      } else if (transferSortBy === 'total_consolidated_sales' || transferSortBy === 'total_consolidated_stock') {
        valA = consolTotalById?.get(Number(a.id)) || 0;
        valB = consolTotalById?.get(Number(b.id)) || 0;
      } else if (transferSortBy === 'total_consolidated_cov') {
        valA = consolCovById?.get(Number(a.id)) ?? 999;
        valB = consolCovById?.get(Number(b.id)) ?? 999;
      }

      if (valA < valB) return transferSortOrder === 'asc' ? -1 : 1;
      if (valA > valB) return transferSortOrder === 'asc' ? 1 : -1;
      return 0;
    });
  }, [transferFilteredProducts, transferSortBy, transferSortOrder, transferTargetWarehouse, selectedWarehouseId, transferQuantities, selectedProductIds]);

  // Cami: promedio de COV T (cobertura consolidada) de los productos que están en pantalla
  // (selección filtrada actual). Se muestra bajo el título de la columna COV T. En días;
  // el header lo convierte a meses (Cami ve meses). Excluye productos sin ventas (cob 999).
  const camiCovTAvg = useMemo(() => {
    if (userProfile.username.toLowerCase() !== 'cami') return null;
    if (!(warehouseColumnFilter === 'TOTAL_ALL' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS')) return null;
    const allWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL');
    const scopeWhs = allWhs.filter((wh: any) => !isSimpleWarehouseName((wh.name || '').toUpperCase()));
    const covs: number[] = [];
    for (const p of sortedTransferProducts) {
      const stock = scopeWhs.reduce((s: number, w: any) => s + (p.stock_by_wh?.[w.id] || 0), 0);
      const sales = scopeWhs.reduce((s: number, w: any) => {
        const wid = String(w.id);
        return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
      }, 0);
      const cov = getCoverageDaysFromVisibleStock(stock, sales, salesPeriodDays);
      if (cov !== null && cov < 999) covs.push(cov);
    }
    if (!covs.length) return null;
    return covs.reduce((a, b) => a + b, 0) / covs.length;
  }, [sortedTransferProducts, warehouses, warehouseColumnFilter, salesPeriodDays, userProfile.username]);

  const visibleWarehouses = useMemo(() => {
    if (warehouseColumnFilter === 'WAREHOME') {
      return buildWAREHOMEVirtualWarehouses(warehouses);
    }
    return warehouses.filter(w => {
      if (w.id === null || w.id === selectedWarehouseId) return false;
      if (!matchesWarehouseColumnScope(w, warehouseColumnFilter)) return false;

      const isStorage = isStorageWarehouse(w)

      // For the 4 new company buttons we preserve the exact CSV-defined warehouse list,
      // even if a branch still has no sales in the selected period.
      if (isStorage || isCompanyWarehouseColumnFilter(warehouseColumnFilter)) {
        return !hiddenColumnWarehouseIds.has(w.id!);
      }

      // Use ALL products (not filtered) so columns stay stable regardless of search/filters
      const warehouseSales = products.reduce((total, product) => {
        const wid = String(w.id);
        const sales = salesPeriodDays === 90 ? ((product as any).sales_by_wh_90d?.[wid] || 0)
          : salesPeriodDays === 180 ? ((product as any).sales_by_wh_180d?.[wid] || 0)
          : ((product as any).sales_by_wh?.[w.id] || 0);
        return total + sales;
      }, 0);

      // Sucursales recien abiertas pueden tener stock asignado sin ventas todavia
      // en la ventana seleccionada (ej. ENCNS) — se muestran igual si tienen stock.
      const warehouseStock = warehouseSales ? 0 : products.reduce((total, product) => {
        return total + ((product as any).stock_by_wh?.[w.id] || 0);
      }, 0);

      if (!warehouseSales && !warehouseStock) return false;
      return !hiddenColumnWarehouseIds.has(w.id!);
    }).sort((a, b) => {
      // Custom sort: ALMACEN CENTRAL first, luego sus "hermanos" (Sopocachi, Expandia
      // Central LPZ, Expandia Velarde) pedidos al lado de ALMACEN CENTRAL (CENTRAL_GROUP_RANK,
      // compartido con el Excel de Análisis de Compras — ver buildPurchaseAnalysisSheet),
      // despues ALMACEN VELARDE SCZ, despues ALMACEN PISO 3, y despues alfabeticamente.
      const nameA = a.name.toUpperCase();
      const nameB = b.name.toUpperCase();

      const centralRankA = CENTRAL_GROUP_RANK(nameA);
      const centralRankB = CENTRAL_GROUP_RANK(nameB);

      const isVelardeA = nameA === 'ALMACEN VELARDE SCZ';
      const isVelardeB = nameB === 'ALMACEN VELARDE SCZ';
      const isPiso3A = nameA.includes('ALMACEN PISO 3');
      const isPiso3B = nameB.includes('ALMACEN PISO 3');

      if (centralRankA >= 0 || centralRankB >= 0) {
        if (centralRankA < 0) return 1;
        if (centralRankB < 0) return -1;
        return centralRankA - centralRankB;
      }
      if (isVelardeA) return -1;
      if (isVelardeB) return 1;
      if (isPiso3A) return -1;
      if (isPiso3B) return 1;

      // Despues de los almacenes, respetar el orden de la tabla de reglas (A -> E)
      // en vez del orden alfabetico. Las salas fuera de la tabla quedan al final.
      const ruleOrderA = TRANSFER_SALA_ORDER.get(String(a.id));
      const ruleOrderB = TRANSFER_SALA_ORDER.get(String(b.id));
      if (ruleOrderA !== undefined || ruleOrderB !== undefined) {
        if (ruleOrderA === undefined) return 1;
        if (ruleOrderB === undefined) return -1;
        return ruleOrderA - ruleOrderB;
      }

      return nameA.localeCompare(nameB);
    });
  }, [warehouses, selectedWarehouseId, warehouseColumnFilter, products, salesPeriodDays, hiddenColumnWarehouseIds]);

  // "ABC Filtro": Pareto del ABC rankeado SOLO sobre las salas seleccionadas en el
  // selector de sucursal actual = columnas visibles (marcadas) + la sucursal actual.
  // Sirve tanto en vista consolidada (ABC F junto a ABC T) como por-sala (junto a ABC).
  const filterAbcByProduct = useMemo(() => {
    const wids = visibleWarehouses.map((w: any) => String(w.id));
    if (selectedWarehouseId != null) wids.push(String(selectedWarehouseId));
    const uniq = Array.from(new Set(wids));
    if (uniq.length === 0) return null;
    return buildAbcMapFromWids(products, uniq, salesPeriodDays);
  }, [products, visibleWarehouses, selectedWarehouseId, salesPeriodDays]);

  // XYZ scope: recalculado SOLO sobre las salas mostradas. En vista consolidada
  // (TOTAL_*) usa el scope del grupo (igual que ABC T); en modo columna usa las salas
  // visibles (marcadas) + la sucursal actual. Así el XYZ sale en todos los grupos.
  const xyzScopeByProduct = useMemo(() => {
    // TOTAL_ALL = todas las sucursales (igual que "SUCURSAL: All" del Excel): cae al XYZ
    // global del backend (xyz_360d, 12 meses, todas las salas) para ser idéntico al Excel.
    // Mismo criterio que el ABC consolidado (mapa null en TOTAL_ALL).
    if (warehouseColumnFilter === 'TOTAL_ALL') return null;
    let wids: string[];
    if (isConsolidatedWarehouseColumnFilter(warehouseColumnFilter)) {
      wids = getAbcRankingWarehouses(warehouses, warehouseColumnFilter as 'TOTAL_NUBA' | 'TOTAL_ANDYS' | 'TOTAL_ALL').map((w: any) => String(w.id));
    } else {
      wids = visibleWarehouses.map((w: any) => String(w.id));
      if (selectedWarehouseId != null) wids.push(String(selectedWarehouseId));
    }
    const uniq = Array.from(new Set(wids));
    if (uniq.length === 0) return null;
    return buildXyzMapFromWids(products, uniq, salesPeriodDays);
  }, [products, warehouses, visibleWarehouses, selectedWarehouseId, warehouseColumnFilter, salesPeriodDays]);

  // ABC F solo tiene sentido si el usuario deseleccionó alguna sala (subconjunto).
  // Con todas marcadas, ABC F == ABC del scope completo => redundante, se oculta.
  const abcFilterActive = hiddenColumnWarehouseIds.size > 0;


  const filteredPurchaseOrders = useMemo(() => {
    let result = purchaseOrders;
    if (purchasesFilterState !== 'all') {
      result = result.filter((l: any) => l.state_raw === purchasesFilterState);
    }
    if (purchasesSearch.trim()) {
      const q = purchasesSearch.toLowerCase().trim();
      result = result.filter((l: any) =>
        l.order_ref?.toLowerCase().includes(q) ||
        l.description?.toLowerCase().includes(q) ||
        l.supplier?.toLowerCase().includes(q) ||
        l.barcode?.toLowerCase().includes(q) ||
        l.buyer?.toLowerCase().includes(q)
      );
    }
    if (purchasesDateFrom) {
      result = result.filter((l: any) => {
        const d = (l.date_order || '').slice(0, 10);
        return d >= purchasesDateFrom;
      });
    }
    if (purchasesDateTo) {
      result = result.filter((l: any) => {
        const d = (l.date_order || '').slice(0, 10);
        return d <= purchasesDateTo;
      });
    }
    return [...result].sort((a: any, b: any) => String(b.date_order || '').localeCompare(String(a.date_order || '')));
  }, [purchaseOrders, purchasesFilterState, purchasesSearch, purchasesDateFrom, purchasesDateTo]);

  // Vista por orden: una fila por pedido (no por línea de producto, no agrupada por
  // proveedor) — en el orden real en que se hicieron los pedidos, con el proveedor de
  // cada uno visible en su fila. amount_total/lead_time_days/etc. vienen repetidos en
  // cada línea de una misma orden (el backend los copia del PO padre) — se toman de la
  // primera línea del grupo.
  const purchasesByOrder = useMemo(() => {
    const byOrderId = new Map<number, any>();
    for (const line of filteredPurchaseOrders as any[]) {
      let order = byOrderId.get(line.order_id);
      if (!order) {
        order = {
          order_id: line.order_id, order_ref: line.order_ref, supplier: line.supplier || 'Sin proveedor',
          date_order: line.date_order, date_approve: line.date_approve, state_raw: line.state_raw,
          state_label: line.state_label, delivery_status: line.delivery_status, buyer: line.buyer,
          entregar_a: line.entregar_a, amount_total: line.amount_total, lead_time_days: line.lead_time_days,
          lines: [] as any[],
        };
        byOrderId.set(line.order_id, order);
      }
      order.lines.push(line);
    }
    return Array.from(byOrderId.values()).sort((a, b) => String(b.date_order || '').localeCompare(String(a.date_order || '')));
  }, [filteredPurchaseOrders]);

  // Lead time promedio sobre el rango de fechas filtrado (Fecha Orden). Solo cuenta OC ya
  // bloqueadas/confirmadas (state purchase/done) — son las únicas con lead_time_days
  // calculado (fecha de aprobación - fecha de solicitud de cotización); una por order_id
  // para no pesar de más las órdenes con muchas líneas.
  const purchasesLeadTimeSummary = useMemo(() => {
    const seenOrders = new Map<number, number>();
    for (const l of filteredPurchaseOrders as any[]) {
      if (l.lead_time_days == null || l.order_id == null) continue;
      if (!seenOrders.has(l.order_id)) seenOrders.set(l.order_id, l.lead_time_days);
    }
    const values = Array.from(seenOrders.values());
    if (values.length === 0) return { avg: null, count: 0 };
    const avg = values.reduce((s, v) => s + v, 0) / values.length;
    return { avg, count: values.length };
  }, [filteredPurchaseOrders]);

  const paAvailableWarehouses = useMemo(() => {
    const base = purchaseOrders as any[];
    const poWhs = base.map((l: any) => l.entregar_a).filter(Boolean) as string[];
    const globalWhs = warehouses.map((w: any) => w.name).filter(Boolean) as string[];

    const raw = [...new Set([...poWhs, ...globalWhs])];
    return raw
      .filter(wh => wh && wh.toUpperCase() !== 'VISTA GLOBAL' && wh.toUpperCase() !== 'DESTINO' && wh.toUpperCase() !== 'ORIGEN')
      .filter(wh => !wh.toUpperCase().includes('CIERRE CONSIGNACION') && !wh.toUpperCase().includes('VIRTUAL') && !wh.toUpperCase().includes('PARTNER'))
      .filter((wh) => {
        const upper = wh.toUpperCase();
        return upper.includes('ALMACEN') || upper.includes('NUBA') || upper.includes('ANDY') || upper.includes('YAM') || upper.includes('EXPANDIA');
      })
      .map(wh => wh.replace(/:\s*Recepciones$/i, '').trim())
      .filter((v, i, arr) => arr.indexOf(v) === i)
      .sort();
  }, [purchaseOrders, warehouses]);
  
  const paAvailableSuppliers  = useMemo(() => {
    const base = purchaseOrders as any[];
    const fromOrders = base.map((l: any) => l.supplier).filter(Boolean);
    // Unión con TODOS los proveedores de Odoo (allOdooSuppliers), no solo los
    // que tuvieron OC en los últimos 30 días — evita que proveedores sin
    // compras recientes (ej. ZONIA) queden invisibles en el buscador.
    // Dedup tolerante a espacios/mayúsculas: distintos partner_id de Odoo
    // pueden compartir el mismo nombre visible (ej. "ELITE BRANDS S.R.L."
    // con un espacio final de más), lo que hacía que apareciera duplicado.
    const seen = new Map<string, string>();
    for (const raw of [...fromOrders, ...allOdooSuppliers]) {
      const norm = String(raw).replace(/\s+/g, ' ').trim();
      if (!norm) continue;
      const key = norm.toUpperCase();
      if (!seen.has(key)) seen.set(key, norm);
    }
    return [...seen.values()].sort() as string[];
  }, [purchaseOrders, allOdooSuppliers]);

  const paAvailableCategories = useMemo(() => {
    return [...new Set(
      processedProducts
        .map((p: any) => (p.category_name || '').replace(/^All products \/ /, '').trim())
        .filter(Boolean)
    )].sort((a, b) => a.localeCompare(b, 'es'));
  }, [processedProducts]);

  const baseSelectableProducts = useMemo(() => {
    if (currentView !== 'products') return [];
    return productMatchStates
      .filter(m => m.matchesProvider && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge && m.matchesCoverage && (m as any).matchesActivity !== false)
      .map(m => m.p);
  }, [productMatchStates, currentView]);

  const searchMatchedProducts = useMemo(() => {
    if (currentView !== 'products') return [];
    return productMatchStates
      .filter(m => m.matchesSearch && m.matchesProvider && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge && m.matchesCoverage && (m as any).matchesActivity !== false)
      .map(m => m.p);
  }, [productMatchStates, currentView]);

  const filteredProducts = useMemo(() => {
    if (currentView !== 'products') return [];
    const hasDraftSearch = effectiveProductSearchTerm !== ''
    let result = selectedProductIds.length > 0
      ? (hasDraftSearch
        ? [...searchMatchedProducts]
        : baseSelectableProducts.filter((product) => selectedProductIds.includes(product.id)))
      : [...searchMatchedProducts];

    if (sortBy) {
      result.sort((a, b) => {
        let valA: any = a[sortBy as keyof Product]
        let valB: any = b[sortBy as keyof Product]

        if (sortBy === 'abc_category' || sortBy === 'abc_category_store') {
          const order = { 'A': 0, 'B': 1, 'C': 2, 'D': 3 }
          if (sortBy === 'abc_category') {
            valA = order[valA as keyof typeof order] ?? 99
            valB = order[valB as keyof typeof order] ?? 99
          } else if (sortBy === 'abc_category_store') {
            // Ya no existe la clase 'E': mismo criterio que displayAbc (D si tiene stock, '-' si no).
            const stockA = Number((a as any).stock_by_wh?.[String(selectedWarehouseId)] || 0)
            const stockB = Number((b as any).stock_by_wh?.[String(selectedWarehouseId)] || 0)
            const catA = selectedWarehouseId ? (getAbcWh(a, selectedWarehouseId, salesPeriodDays) || (stockA > 0 ? 'D' : '-')) : '-'
            const catB = selectedWarehouseId ? (getAbcWh(b, selectedWarehouseId, salesPeriodDays) || (stockB > 0 ? 'D' : '-')) : '-'
            valA = order[catA as keyof typeof order] ?? 99
            valB = order[catB as keyof typeof order] ?? 99
          }
        }
        if (sortBy === 'currentStatus') {
          const order = { 'Sin Stock': 0, 'Deficiente': 1, 'Normal': 2 }
          valA = order[valA as keyof typeof order] ?? 99
          valB = order[valB as keyof typeof order] ?? 99
        }
        if (valA === undefined || valA === null) return 1
        if (valB === undefined || valB === null) return -1
        if (typeof valA === 'string') valA = valA.toLowerCase()
        if (typeof valB === 'string') valB = valB.toLowerCase()
        if (valA < valB) return sortOrder === 'asc' ? -1 : 1
        if (valA > valB) return sortOrder === 'asc' ? 1 : -1
        return 0
      })
    }
    return result;
  }, [baseSelectableProducts, searchMatchedProducts, currentView, sortBy, sortOrder, selectedWarehouseId, selectedProductIds, effectiveProductSearchTerm]);

  // Restaurar el rango de fechas guardado al recargar la página (una sola vez, cuando ya
  // hay productos y salas cargadas, para acotar la consulta a lo visible).
  const rangeRestoredRef = useRef(false)
  useEffect(() => {
    if (rangeRestoredRef.current) return
    if (!products.length || warehouses.length <= 1) return
    let saved: any = null
    try { saved = JSON.parse(localStorage.getItem('stock_sales_range') || 'null') } catch { /* noop */ }
    rangeRestoredRef.current = true
    if (!saved?.from || !saved?.to) return
    // Catálogo completo cacheado, no la vista filtrada/visible en el primer render — de lo
    // contrario, el auto-restore zerea productos que no estaban en pantalla en ese instante.
    const fullCatalog = filterArchived(cacheProductsRef.current, showArchivedRef.current)
    const ids = fullCatalog.map((p: any) => p.id).filter((x: any) => x != null)
    const whSet = new Set<number>()
    ;(visibleWarehouses || []).forEach((w: any) => {
      if (Array.isArray(w._constituent_ids)) w._constituent_ids.forEach((cid: number) => whSet.add(cid))
      else if (w.id != null) whSet.add(w.id)
    })
    if (selectedWarehouseId != null) whSet.add(selectedWarehouseId)
    applySalesRange(saved.from, saved.to, ids, Array.from(whSet))
  }, [products, warehouses, sortedTransferProducts, filteredProducts, visibleWarehouses, selectedWarehouseId, applySalesRange]);

  // Dispara el export de compras una vez que el rango de VENTAS ya activo en pantalla (preset
  // 30/90/180 o customRange, NO las fechas de "Pedidos" del modal) se re-aplicó y el grid ya se
  // re-renderizó. Así buildCoverageExportData lee las ventas/cobertura de ESE rango.
  useEffect(() => {
    if (!pendingOdooExport) return;
    if (!customRange || customRange.from !== pendingOdooExport.salesFrom || customRange.to !== pendingOdooExport.salesTo) return;
    const job = pendingOdooExport;
    setPendingOdooExport(null);
    (async () => {
      try {
        await exportCoverageExcelWithOdooData(job.poFrom, job.poTo, job.transitFrom, job.transitTo, job.levels, job.warehouseIds);
        setShowOdooExportModal(false);
      } catch (err: any) {
        setOdooExpError(err?.message || 'Error al exportar con datos de Odoo.');
      } finally {
        setOdooExpLoading(false);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pendingOdooExport, customRange]);

  const selectedProducts = useMemo(() => {
    if (selectedProductIds.length === 0) return []
    return selectedProductIds
      .map((id) => products.find((product) => product.id === id))
      .filter((product): product is Product => Boolean(product))
  }, [selectedProductIds, products])

  const handlePinProduct = useCallback((product: Product) => {
    const id = Number(product.id);
    setSelectedProductIds((prev) => {
      const isPinned = prev.includes(id);
      const next = isPinned ? prev.filter((p) => p !== id) : [...prev, id];
      saveMultiFilter('stock_filter_selected_products', next);
      return next;
    });
    setProductSearchTerm('')
    setTransferSearchTerm('')
  }, [])

  const handleClearSelection = useCallback(() => {
    setSelectedProductIds([]);
    saveMultiFilter('stock_filter_selected_products', []);
    setProductSearchTerm('')
    setTransferSearchTerm('')
  }, []);

  const handleRemoveSelectedProduct = useCallback((productId: number) => {
    setSelectedProductIds((prev) => {
      const next = prev.filter((id) => id !== productId);
      saveMultiFilter('stock_filter_selected_products', next);
      return next;
    });
  }, [])

  // Deferred: estos son solo conteos para las etiquetas de dropdowns cerrados (no la tabla
  // visible), así que pueden ir un frame por detrás sin notarse — libera el render crítico
  // de la tabla de ~10 pasadas extra sobre todos los productos.
  const deferredProductMatchStates = useDeferredValue(productMatchStates)

  const productTypes = useMemo(() => {
    const predefinedTypes = ['FRUVER', 'CARNICERIA', 'GRANIPAN', 'Ninguno']
    const counts: Record<string, number> = { 'FRUVER': 0, 'CARNICERIA': 0, 'GRANIPAN': 0, 'Ninguno': 0 }

    deferredProductMatchStates.forEach(m => {
      // Products view specific counts: matches everything except 'Type'
      const matchesOthers = m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesBrand && m.matchesAge;
      if (matchesOthers) {
        counts[m.meta.productSegment] = (counts[m.meta.productSegment] || 0) + 1;
      }
    });

    return predefinedTypes.map(t => ({ name: t, count: counts[t] || 0 }))
  }, [deferredProductMatchStates])

  const brands = useMemo(() => {
    const counts: Record<string, number> = {}
    deferredProductMatchStates.forEach(m => {
      // Products view specific: matches everything except 'Brand'
      const matchesOthers = m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesAge;
      if (matchesOthers) {
        counts[m.meta.bName] = (counts[m.meta.bName] || 0) + 1;
      }
    });

    const allBrands = products.reduce((acc: Set<string>, p) => acc.add(p.brand_name || 'N/A'), new Set<string>());

    return ['All', ...Array.from(allBrands).sort()].map(b => ({
      name: b,
      count: b === 'All' ? filteredProducts.length : counts[b] || 0
    }))
  }, [products, deferredProductMatchStates, filteredProducts.length])

  // Pre-computed set of product IDs eligible for the current warehouse group filter.
  // Used by dynamic filter count memos so their counts respect the active company/group view.
  const groupEligibleProductIds = useMemo((): Set<number> | null => {
    const isTransferView = currentView === 'transfers';
    if (!isTransferView || warehouseColumnFilter === 'All' || warehouseColumnFilter === 'TOTAL_ALL') return null;
    const group = getWarehouseBaseGroupFromColumnFilter(warehouseColumnFilter) as ScopedWarehouseBaseGroup;
    const groupMetrics = productMetricsByScopedGroup[group];
    const ids = new Set<number>();
    products.forEach((product: any) => {
      const metrics = groupMetrics?.get(product.id);
      const groupSales = salesPeriodDays === 90 ? (metrics?.sales90 || 0) : salesPeriodDays === 180 ? (metrics?.sales180 || 0) : (metrics?.sales30 || 0);
      if (groupSales > 0) ids.add(product.id);
    });
    return ids;
  }, [currentView, warehouseColumnFilter, products, salesPeriodDays, productMetricsByScopedGroup]);

  const productCategories = useMemo(() => {
    const counts: Record<string, number> = {}
    deferredProductMatchStates.forEach(m => {
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesCategoryStore && m.matchesStock && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        counts[m.meta.pCat] = (counts[m.meta.pCat] || 0) + 1;
      }
    });

    const allCats = products.reduce((acc: Set<string>, p) => acc.add((p.category_name || 'N/A').replace(/^All products \/ /, '')), new Set<string>());

    return ['All', ...Array.from(allCats).sort()].map(c => ({
      name: c,
      count: c === 'All'
        ? (currentView === 'transfers' ? transferFilteredProducts.length : filteredProducts.length)
        : counts[c] || 0
    })).filter(c => c.count > 0) // Solo mostrar categorías con productos

  }, [products, deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length])

  const providers = useMemo(() => {
    const counts: Record<string, number> = {}
    deferredProductMatchStates.forEach(m => {
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        counts[m.meta.providerName] = (counts[m.meta.providerName] || 0) + 1;
      }
    });

    const allProviders = products.reduce((acc: Set<string>, p) => acc.add(p.provider || 'Sin Proveedor'), new Set<string>());

    return ['All', ...Array.from(allProviders).sort()].map(prov => ({
      name: prov,
      count: prov === 'All'
        ? ((currentView === 'transfers') ? transferFilteredProducts.length : filteredProducts.length)
        : counts[prov] || 0
    })).filter(p => p.count > 0)

  }, [products, deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length, selectedOrigin])

  const origins = useMemo(() => {
    const counts: Record<string, number> = {}
    deferredProductMatchStates.forEach(m => {
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        counts[m.meta.originName] = (counts[m.meta.originName] || 0) + 1;
      }
    });

    const allOrigins = products.reduce((acc: Set<string>, p) => acc.add(p.origen || 'N/A'), new Set<string>());

    return ['All', ...Array.from(allOrigins).sort()].map(orig => ({
      name: orig,
      count: orig === 'All'
        ? ((currentView === 'transfers') ? transferFilteredProducts.length : filteredProducts.length)
        : counts[orig] || 0
    })).filter(o => o.count > 0)

  }, [products, deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length, selectedProvider])

  const productTags = useMemo(() => {
    const counts: Record<string, number> = {}
    deferredProductMatchStates.forEach(m => {
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (m as any).matchesCoverage && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        m.meta.tags.forEach((t: string) => {
          counts[t] = (counts[t] || 0) + 1;
        });
      }
    });

    const allTags = products.reduce((acc: Set<string>, p) => {
      (p.tags || []).forEach(t => acc.add(t));
      return acc;
    }, new Set<string>());

    return ['All', ...Array.from(allTags).sort()].map(t => ({
      name: t,
      count: t === 'All'
        ? ((currentView === 'transfers') ? transferFilteredProducts.length : filteredProducts.length)
        : counts[t] || 0
    })).filter(t => t.count > 0);
  }, [products, deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length])

  const coverageOptions = useMemo(() => {
    const counts = COVERAGE_FILTER_OPTIONS.reduce((acc, option) => {
      acc[option] = 0;
      return acc;
    }, {} as Record<CoverageFilterOption, number>);

    const isTransferView = currentView === 'transfers';
    const isConsolidatedGroup = isTransferView && (warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ALL');

    if (isConsolidatedGroup) {
      // Use the exact same pipeline as transferFilteredProducts (without the coverage post-filter)
      // so that option counts match the actual number of products that would be shown.
      const consolidatedWhs = getConsolidatedScopeWarehouses(warehouses, warehouseColumnFilter);

      deferredProductMatchStates
        .filter(m => m.matchesSearch && m.matchesProvider && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock)
        .map(m => m.p)
        .filter((p: any) => {
          const totalGroupSales = consolidatedWhs.reduce((sum: number, w: any) => {
            const wid = String(w.id);
            return sum + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
          }, 0);
          return totalGroupSales > 0;
        })
        .forEach((p: any) => {
          const totalStock = getConsolidatedStockForFilter(p, warehouses, warehouseColumnFilter);
          const totalSales = consolidatedWhs.reduce((s: number, w: any) => {
            const wid = String(w.id);
            return s + (salesPeriodDays === 90 ? (p.sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? (p.sales_by_wh_180d?.[wid] || 0) : (p.sales_by_wh?.[w.id] || 0));
          }, 0);
          const coverage = getCoverageDaysFromVisibleStock(totalStock, totalSales, salesPeriodDays) ?? 999;
          COVERAGE_FILTER_OPTIONS.forEach(option => {
            if (matchesCoverageOption(coverage, option)) counts[option]++;
          });
        });
    } else {
      deferredProductMatchStates.forEach(m => {
        const matchesOthers = isTransferView
          ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
          : (m.matchesSearch && m.matchesProvider && m.matchesOrigin && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

        if (matchesOthers) {
          const p = m.p;
          let stock: number;
          let sales: number;
          if (selectedWarehouseId === null) {
            stock = (p as any).total_stock;
            sales = salesPeriodDays === 90 ? ((p as any).sales_90d || 0) : salesPeriodDays === 180 ? ((p as any).sales_180d || 0) : ((p as any).sales_30d || 0);
          } else {
            const wid = String(selectedWarehouseId);
            stock = (p as any).stock_by_wh?.[selectedWarehouseId!] || 0;
            sales = salesPeriodDays === 90 ? ((p as any).sales_by_wh_90d?.[wid] || 0) : salesPeriodDays === 180 ? ((p as any).sales_by_wh_180d?.[wid] || 0) : ((p as any).sales_by_wh?.[selectedWarehouseId!] || 0);
          }
          const coverage = getCoverageDays(stock, sales, salesPeriodDays) ?? 999;

          COVERAGE_FILTER_OPTIONS.forEach(option => {
            if (matchesCoverageOption(coverage, option)) counts[option]++;
          });
        }
      });
    }

    return [
      { name: 'All', count: (currentView === 'transfers') ? transferFilteredProducts.length : filteredProducts.length },
      ...COVERAGE_FILTER_OPTIONS.map(option => ({ name: option, count: counts[option] }))
    ];
  }, [deferredProductMatchStates, currentView, selectedWarehouseId, warehouseColumnFilter, warehouses, salesPeriodDays, groupEligibleProductIds, matchesWarehouseGroupForProducts, transferFilteredProducts.length, filteredProducts.length]);

  const coverageFilterChoices = useMemo(() =>
    coverageOptions.filter((option): option is { name: CoverageFilterOption, count: number } => option.name !== 'All')
    , [coverageOptions]);

  const groupedProducts = useMemo(() => {
    if (!groupBy) return null;
    const groups: Record<string, Product[]> = {};

    filteredProducts.forEach(p => {
      let key = 'Otros';
      if (groupBy === 'type') {
        const bName = p.brand_name || '';
        key = ['FRUVER', 'CARNICERIA', 'GRANIPAN'].includes(bName) ? bName : 'Ninguno';
      } else if (groupBy === 'brand') {
        key = p.brand_name || 'Sin Marca';
      } else if (groupBy === 'category') {
        key = p.category_name || 'Sin Categoría';
      }
      if (!groups[key]) groups[key] = [];
      groups[key].push(p);
    });

    return Object.keys(groups).sort().reduce((obj, key) => {
      obj[key] = groups[key];
      return obj;
    }, {} as Record<string, Product[]>);
  }, [filteredProducts, groupBy]);

  const toggleGroup = (groupName: string) => {
    setExpandedGroups(prev => ({
      ...prev,
      [groupName]: !prev[groupName]
    }));
  };

  const handleGroupByToggle = (field: 'type' | 'brand' | 'category') => {
    if (groupBy === field) {
      setGroupBy(null);
    } else {
      setGroupBy(field);
      setExpandedGroups({});
    }
  };

  const abcCategories = useMemo(() => {
    const counts: Record<string, number> = {};
    deferredProductMatchStates.forEach(m => {
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        counts[m.meta.abcGlobal] = (counts[m.meta.abcGlobal] || 0) + 1;
      }
    });

    return ['All', 'A', 'B', 'C', 'D'].map(c => ({
      name: c,
      count: c === 'All'
        ? (currentView === 'transfers' ? transferFilteredProducts.length : filteredProducts.length)
        : (counts[c] || 0)
    }));
  }, [deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length]);

  const abcStoreCategories = useMemo(() => {
    const counts: Record<string, number> = {};
    deferredProductMatchStates.forEach(m => {
      // Para que sean complementarios, incluimos matchesCoverage en la validación de otros filtros
      const matchesOthers = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesStock && (m as any).matchesCoverage && (groupEligibleProductIds === null || groupEligibleProductIds.has(m.p.id)))
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesOthers) {
        counts[m.meta.abcStore] = (counts[m.meta.abcStore] || 0) + 1;
      }
    });

    return ['All', 'A', 'B', 'C', 'D'].map(c => ({
      name: c,
      count: c === 'All'
        ? ((currentView === 'transfers') ? transferFilteredProducts.length : filteredProducts.length)
        : (counts[c] || 0)
    }));
  }, [deferredProductMatchStates, currentView, groupEligibleProductIds, transferFilteredProducts.length, filteredProducts.length]);

  const abcCounts = useMemo(() => {
    const counts: Record<string, number> = { A: 0, B: 0, C: 0, D: 0 };
    deferredProductMatchStates.forEach(m => {
      const matchesAll = (currentView === 'transfers')
        ? (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesStock)
        : (m.matchesSearch && m.matchesProvider && m.matchesTag && m.matchesCategory && m.matchesProductCategory && m.matchesCategoryStore && m.matchesDeficient && m.matchesPending && m.matchesOutOfStock && m.matchesOutOfStockWithPending && m.matchesStatus && m.matchesType && m.matchesBrand && m.matchesAge);

      if (matchesAll) {
        const cat = selectedWarehouseId ? m.meta.abcStore : m.meta.abcGlobal;
        if (counts[cat] !== undefined) counts[cat]++;
      }
    });
    return counts;
  }, [deferredProductMatchStates, currentView, selectedWarehouseId]);


  // Handlers
  const toggleSort = (field: string) => {
    if (sortBy === field) {
      if (sortOrder === 'asc') {
        setSortOrder('desc')
      } else {
        setSortBy(null)
        setSortOrder('asc')
      }
    } else {
      setSortBy(field)
      setSortOrder('asc')
    }
  }

  // Explicitly named to indicate this should ONLY be triggered by USER action (clicking the button)
  // NEVER call this programmatically during sync or data load.
  const handleUserClearFilters = () => {
    // Products view filters
    setProductSearchTerm('');
    setSelectedProductIds([]);
    setSelectedProvider([]);
    setSelectedOrigin([]);
    setSelectedCategory([]);
    setSelectedTag([]);
    setSelectedProductCategory([]);
    setSelectedCategoryStore([]);
    setSelectedStatus('All');
    setSelectedProductType('All');
    setSelectedBrand('All');
    setSelectedCoverage([]);

    // Transfers view filters
    setTransferSearchTerm('');
    setTransferCoverageFilter([]);
    setSavedSearchTerms([]);
    localStorage.removeItem('cami_saved_searches');

    // Stat filters
    setShowOnlyDeficient(false);
    setShowOnlyPending(false);
    setShowOnlyOutOfStock(false);
    setShowOnlyOutOfStockWithPending(false);
    setPendingDays(null);

    // Grouping
    setGroupBy(null);
    setExpandedGroups({});

    // Reset All localStorage
    localStorage.removeItem('stock_filter_search');
    localStorage.removeItem('stock_filter_selected_products');
    localStorage.removeItem('stock_filter_provider');
    localStorage.removeItem('stock_filter_origin');
    localStorage.removeItem('stock_filter_abc');
    localStorage.removeItem('stock_filter_status');
    localStorage.removeItem('stock_filter_type');
    localStorage.removeItem('stock_filter_brand');
    localStorage.removeItem('stock_filter_coverage');
    localStorage.removeItem('stock_filter_category');
    localStorage.removeItem('stock_filter_tag');
    localStorage.removeItem('stock_filter_abc_store');
    localStorage.removeItem('transfer_coverage_filter');
    localStorage.removeItem('transfer_filter_search');
    // NOTE: showAllProducts is intentionally NOT reset by clear filters —
    // it's a persistent display preference, not a data filter.
  };



  const handleWarehouseGroupFilterChange = useCallback((group: WarehouseBaseGroup) => {
    if (!allowedWarehouseBaseGroups.includes(group)) return;

    const defaultWarehouseId = getDefaultWarehouseIdForGroup(group);
    startTransition(() => {
      setWarehouseGroupFilter(group);
      // Salir siempre del modo consolidado (TOTAL_*) al elegir un grupo desde el selector,
      // así el dropdown puede listar y seleccionar salas individuales del grupo.
      setWarehouseColumnFilter(group);
      if (defaultWarehouseId !== null) {
        setSelectedWarehouseId(defaultWarehouseId);
      }
    });
  }, [allowedWarehouseBaseGroups, getDefaultWarehouseIdForGroup]);

  const getAvailableWarehouseCountForFilter = useCallback((filter: WarehouseColumnFilter) => {
    return warehouses.filter((warehouse) => matchesWarehouseColumnScope(warehouse, filter)).length;
  }, [warehouses]);

  const companyWarehouseAvailability = useMemo(() => ({
    EXPANDIA: getAvailableWarehouseCountForFilter('EXPANDIA'),
    ATI: getAvailableWarehouseCountForFilter('ATI'),
    WAREHOME: getAvailableWarehouseCountForFilter('WAREHOME'),
    COQUETA: getAvailableWarehouseCountForFilter('COQUETA'),
  }), [getAvailableWarehouseCountForFilter]);

  // Transfer hierarchy analysis — computed from current cache data
  const transferHierarchyItems = useMemo(() => {
    // Motor de reglas Min/Max (mean/stdev/normalInvStd por producto x sala) es la parte más
    // cara de todo el render: solo tiene sentido calcularlo cuando el usuario está viendo
    // esta pestaña. Antes corría en cada carga de productos aunque nadie la mirara.
    if (currentView !== 'transfer_analysis' || transferAnalysisMode !== 'reglas') return []

    const whById: Record<string, string> = {}
    for (const wh of warehouses) {
      if (wh.id != null) whById[String(wh.id)] = wh.name
    }
    const items: {
      productId: number
      productName: string
      barcode: string
      salaId: string
      salaName: string
      stock: number
      minQty: number
      maxQty: number
      multiple: number | null
      deficit: number
      pending: number
      suggestedQty: number
      status: 'NECESITA_TRASPASO' | 'FALLA_REGLA' | 'SIN_STOCK_ALMACEN' | 'EN_CAMINO' | 'SURTIR_ALMACEN' | 'COMPRAR_ATI'
      recommendedSource: string | null
      sourceStock: number
      receptorSales30d: number
      donanteSales30d: number
      productOrigen: string
      productProvider: string
      cenStock: number
      sopStock: number
      eacenStock: number
      ealmvStock: number
      lastRuleRunAt: string | null
      daysSinceLastRule: number | null
      ruleIssues: RuleIssue[]
      ruleSeverity: RuleSeverity | null
    }[] = []

    // Precompute sala labels (por id de sala del flujograma)
    const salaNameById: Record<string, string> = {}
    for (const sid of TRANSFER_SALA_IDS) salaNameById[sid] = whById[sid] || `WH#${sid}`

    // Mín/Máx oficial (ATI-PA-INV-003, caso 8): se congela por producto+sala durante
    // el mes calendario en curso, no se recalcula en cada sync de 30 min.
    const ruleRefCache = loadMonthlyRuleCache()

    for (const product of products) {
      const opByWh = product.orderpoints_by_wh || {}
      // Usa el stock con signo real (no abs) siempre, sin importar el usuario logueado:
      // este motor de reglas necesita ver la sobreventa real para calcular deficit/donante bien.
      const stockByWh = ((product as any).raw_stock_by_wh || product.stock_by_wh) as any || {}
      // Stock disponible MUTABLE del donante: se descuenta a medida que se asignan
      // traspasos entre receptores del MISMO producto, para no prometer dos veces
      // el mismo stock (coordinación, igual que el motor de compras).
      const availStock: Record<string, number> = { ...stockByWh }
      const pendingByWh = (product as any).pending_by_wh || {}
      const sales30dByWh: Record<string, number> = (product.sales_by_wh as any) || {}
      // Ventana de ventas seleccionada (30/90/180). Manda en: ventas mostradas,
      // cobertura, reserva del donante y cantidad sugerida.
      const salesWinByWh: Record<string, number> = salesPeriodDays === 90
        ? ((product as any).sales_by_wh_90d || {})
        : salesPeriodDays === 180
          ? ((product as any).sales_by_wh_180d || {})
          : sales30dByWh
      const pName = product.name
      const pBarcode = product.barcode || ''
      const pId = product.id
      const pOrigen = product.origen || 'N/A'
      const pProvider = product.provider || 'Sin Proveedor'

      // Origen manda en 2 reglas del flujograma:
      //  - INTERNACIONAL: el pedido en tránsito NO bloquea (no marca EN_CAMINO).
      //  - COMPRAR_ATI: sólo aplica a productos INTERNACIONAL.
      const isInternacional = pOrigen === 'INTERNACIONAL'

      for (let i = 0; i < TRANSFER_SALA_IDS.length; i++) {
        const salaId = TRANSFER_SALA_IDS[i]
        const meta = SALA_META[salaId]
        const orderpoint = opByWh[salaId]
        const stock = stockByWh[salaId] ?? 0
        const salesForRule = salesWinByWh[salaId] ?? 0
        const lastRuleRunAt = product.last_rule_run_by_wh?.[salaId] || null
        const daysSinceLastRule = getDaysSinceOdooDate(lastRuleRunAt)
        const calculatedRule = resolveMonthlyRule(ruleRefCache, pId, salaId, () => {
          const monthlySales = ((product as any).xyz_wh || {})[salaId] as number[] | undefined
          if (!monthlySales || !monthlySales.some(v => v > 0)) return null
          const abcClass = (product as any).abc_by_wh?.[salaId]?.category || (product as any).abc_category || 'C'
          const xyzClass = (product as any).xyz_360d || 'X'
          const out = calculateMinMax({
            monthlySales,
            abcClass,
            xyzClass,
            uomPackage: (product as any).uom_package || 0,
            defaultCode: (product as any).default_code || '',
          })
          return out.reference
            ? { min: out.reference.min, max: out.reference.max, minRaw: out.reference.minRaw, maxRaw: out.reference.maxRaw }
            : null
        })
        const ruleIssues = validateSupplyRule({ product, salaId, stock, salesWindow: salesForRule, salesPeriodDays, lastRuleRunAt, orderpoint, warehouseNames: whById, allowedWarehouseIds: [salaId, ...meta.almacenIds], calculatedRule })
        const ruleSeverity: RuleSeverity | null = ruleIssues.some(issue => issue.severity === 'CRITICO')
          ? 'CRITICO'
          : ruleIssues.length ? 'ADVERTENCIA' : null
        if (!orderpoint) {
          if (ruleIssues.length) {
            items.push({ productId: pId, productName: pName, barcode: pBarcode, salaId, salaName: salaNameById[salaId], stock, minQty: 0, maxQty: 0, multiple: null, deficit: 0, pending: pendingByWh[salaId] ?? 0, suggestedQty: 0, status: 'FALLA_REGLA', recommendedSource: null, sourceStock: 0, receptorSales30d: salesForRule, donanteSales30d: 0, productOrigen: pOrigen, productProvider: pProvider, cenStock: availStock['1'] ?? 0, sopStock: availStock['3'] ?? 0, eacenStock: availStock['30'] ?? 0, ealmvStock: availStock['35'] ?? 0, lastRuleRunAt, daysSinceLastRule, ruleIssues, ruleSeverity })
          }
          continue
        }
        const minQty = orderpoint.min
        const maxQty = orderpoint.max
        const multiple = orderpoint.multiple == null ? null : Number(orderpoint.multiple)
        // Snapshot de los almacenes centrales AL MOMENTO de evaluar esta sala (antes de que
        // esta sala consuma nada). A diferencia del stock crudo del producto, esto refleja lo
        // que YA se le prometió a otras salas del mismo producto procesadas antes en esta pasada.
        const cenStock = availStock['1'] ?? 0
        const sopStock = availStock['3'] ?? 0
        const eacenStock = availStock['30'] ?? 0
        const ealmvStock = availStock['35'] ?? 0

        // Default; se sobrescribe en cada rama (el default cubre el análisis de flujo de TS,
        // porque status se asigna dentro de resolveTransferOrBuy, un closure).
        let status: 'NECESITA_TRASPASO' | 'FALLA_REGLA' | 'SIN_STOCK_ALMACEN' | 'EN_CAMINO' | 'SURTIR_ALMACEN' | 'COMPRAR_ATI' = 'SIN_STOCK_ALMACEN'
        let recommendedSource: string | null = null
        let sourceStock = 0
        let sourceId: string | null = null
        let suggestedQty = 0
        let deficit = 0
        let pending = 0

        // Una falla crítica bloquea el uso de la regla antes de cualquier asignación.
        if (ruleSeverity === 'CRITICO') {
          items.push({ productId: pId, productName: pName, barcode: pBarcode, salaId, salaName: salaNameById[salaId], stock, minQty, maxQty, multiple, deficit: Math.max(0, minQty - stock), pending: pendingByWh[salaId] ?? 0, suggestedQty: 0, status: 'FALLA_REGLA', recommendedSource: null, sourceStock: 0, receptorSales30d: salesForRule, donanteSales30d: 0, productOrigen: pOrigen, productProvider: pProvider, cenStock, sopStock, eacenStock, ealmvStock, lastRuleRunAt, daysSinceLastRule, ruleIssues, ruleSeverity })
          continue
        }

        // PASO 1 (GATE CENTRAL, va ANTES de todo) — ¿TODOS los almacenes feeder de la sala
        //   están sin stock usable (0 o negativo por sobreventa)?
        //   Ahora CEN/SOP son feeders universales, así que el gate mira la lista completa de
        //   feeders de la sala (CEN, SOP y, en Expandia, su central propio EACEN/EALMV; en
        //   ANDYS también PISO3). Si NINGÚN feeder tiene stock no hay de dónde surtir → se va
        //   DIRECTO a evaluar traspaso sala→sala, saltando la revisión de FALLA_REGLA y el
        //   surtido desde almacén. Si algún feeder tiene stock, sigue el flujo normal
        //   (rama "NO": FALLA_REGLA → ... → surtir de su almacén feeder).
        const centralsEmpty = meta.almacenIds.length > 0
          && meta.almacenIds.every(id => (availStock[id] ?? 0) <= 0)

        // Paso 6 — NECESITA_TRASPASO (sala→sala) o, si no hay donante, COMPRAR_ATI/SIN_STOCK.
        //   Donantes de misma empresa+regional, ordenados dominante-primero (cat/N°). Excedente
        //   del donante: surplus = stock disponible − max(su mínimo, sus ventas de ventana). El
        //   donante nunca cede por debajo de su piso (evita traspaso bidireccional). 1ª pasada
        //   sólo donantes con ventas_donante < ventas_receptor; 2ª pasada (fallback) cualquiera.
        const resolveTransferOrBuy = (deficit: number, cap: number) => {
          const receptorSalesWin = salesWinByWh[salaId] ?? 0
          const candidates = DONOR_CANDIDATES[salaId] || []
          const pickDonor = (requireLowerSales: boolean): string | null => {
            for (let j = 0; j < candidates.length; j++) {
              const srcId = candidates[j]
              const srcStock = availStock[srcId] ?? 0
              if (srcStock <= 0) continue
              const srcSalesWin = salesWinByWh[srcId] ?? 0
              if (requireLowerSales && !(srcSalesWin < receptorSalesWin)) continue
              const srcOp = opByWh[srcId]
              const donorMin = srcOp ? (srcOp.min ?? 0) : 0
              const donorFloor = Math.max(donorMin, srcSalesWin)
              if (srcStock - donorFloor >= 1) return srcId
            }
            return null
          }
          const chosen = pickDonor(true) ?? pickDonor(false)
          if (chosen) {
            const srcStock = availStock[chosen] ?? 0
            const srcSalesWin = salesWinByWh[chosen] ?? 0
            const srcOp = opByWh[chosen]
            const donorMin = srcOp ? (srcOp.min ?? 0) : 0
            const surplus = srcStock - Math.max(donorMin, srcSalesWin)
            recommendedSource = whById[chosen] || `WH#${chosen}`
            sourceStock = srcStock
            sourceId = chosen
            // Llenar a Regla Max, acotado por el excedente del donante.
            suggestedQty = Math.min(surplus, cap)
            availStock[chosen] = srcStock - suggestedQty
            status = 'NECESITA_TRASPASO'
          } else {
            // Paso 7/8 — sin almacén ni donante: COMPRAR_ATI sólo si INTERNACIONAL y la ruta
            //   permite compra; en cualquier otro caso SIN_STOCK_ALMACEN.
            const route = (orderpoint.route || '').toString().toLowerCase()
            if (isInternacional && (route.includes('compra') || route.includes('buy'))) {
              status = 'COMPRAR_ATI'
              suggestedQty = deficit
            } else {
              status = 'SIN_STOCK_ALMACEN'
            }
          }
        }

        if (centralsEmpty) {
          // RAMA "SÍ" del gate — no hay stock central: directo a traspaso (salta FALLA_REGLA
          //   y salta el surtido desde almacén). Igual respeta el mínimo: si ya está sobre
          //   mínimo no hay nada que traspasar.
          if (stock >= minQty) {
            if (ruleIssues.length) items.push({ productId: pId, productName: pName, barcode: pBarcode, salaId, salaName: salaNameById[salaId], stock, minQty, maxQty, multiple, deficit: 0, pending: pendingByWh[salaId] ?? 0, suggestedQty: 0, status: 'FALLA_REGLA', recommendedSource: null, sourceStock: 0, receptorSales30d: salesForRule, donanteSales30d: 0, productOrigen: pOrigen, productProvider: pProvider, cenStock, sopStock, eacenStock, ealmvStock, lastRuleRunAt, daysSinceLastRule, ruleIssues, ruleSeverity })
            continue
          }
          deficit = minQty - stock
          const cap = Math.max(0, maxQty - stock)
          resolveTransferOrBuy(deficit, cap)
        } else {
          // RAMA "NO" del gate — hay stock en algún central: flujo normal.
          // Paso 3 — ¿sobre mínimo? Sin necesidad.
          if (stock >= minQty) {
            if (ruleIssues.length) items.push({ productId: pId, productName: pName, barcode: pBarcode, salaId, salaName: salaNameById[salaId], stock, minQty, maxQty, multiple, deficit: 0, pending: pendingByWh[salaId] ?? 0, suggestedQty: 0, status: 'FALLA_REGLA', recommendedSource: null, sourceStock: 0, receptorSales30d: salesForRule, donanteSales30d: 0, productOrigen: pOrigen, productProvider: pProvider, cenStock, sopStock, eacenStock, ealmvStock, lastRuleRunAt, daysSinceLastRule, ruleIssues, ruleSeverity })
            continue
          }
          deficit = minQty - stock
          pending = pendingByWh[salaId] ?? 0
          // Llenar hasta Regla Max (receptor): tope de la cantidad sugerida.
          const cap = Math.max(0, maxQty - stock)

          // Paso 4 — EN_CAMINO: sólo NO-internacional con pedido en tránsito espera.
          if (!isInternacional && pending > 0) {
            status = 'EN_CAMINO'
          } else {
            // Paso 5 — SURTIR_ALMACEN: primer almacén feeder con stock (descuenta disponible).
            for (let j = 0; j < meta.almacenIds.length; j++) {
              const aId = meta.almacenIds[j]
              const aStock = availStock[aId] ?? 0
              if (aStock > 0) {
                recommendedSource = whById[aId] || `WH#${aId}`
                sourceStock = aStock
                sourceId = aId
                suggestedQty = Math.min(aStock, cap)   // llenar a Regla Max
                availStock[aId] = aStock - suggestedQty
                break
              }
            }
            if (recommendedSource) {
              status = 'SURTIR_ALMACEN'
            } else {
              resolveTransferOrBuy(deficit, cap)
            }
          }
        }
        const receptorSales30d = salesWinByWh[salaId] ?? 0
        const donanteSales30d = sourceId ? (salesWinByWh[sourceId] ?? 0) : 0
        if (ruleIssues.length) status = 'FALLA_REGLA'
        items.push({ productId: pId, productName: pName, barcode: pBarcode, salaId, salaName: salaNameById[salaId], stock, minQty, maxQty, multiple, deficit, pending, suggestedQty, status, recommendedSource, sourceStock, receptorSales30d, donanteSales30d, productOrigen: pOrigen, productProvider: pProvider, cenStock, sopStock, eacenStock, ealmvStock, lastRuleRunAt, daysSinceLastRule, ruleIssues, ruleSeverity })
      }
    }
    saveMonthlyRuleCache(ruleRefCache)
    return items
  }, [products, warehouses, salesPeriodDays, currentView, transferAnalysisMode])


  // Resumen liviano de críticos/advertencias de reglas para la vista Cobertura regional.
  // Solo corre validateSupplyRule (no el motor de traspasos), por producto x sala del flujograma.
  // Caso 8 (dimensionamiento) se incluye únicamente si el Mín/Máx oficial ya está calculado
  // este mes (lo calcula el modo Reglas Mín/Máx); no se recalcula aquí.
  const ruleHealthSummary = useMemo(() => {
    if (currentView !== 'transfer_analysis' || transferAnalysisMode !== 'cobertura') return null
    const whById: Record<string, string> = {}
    for (const wh of warehouses) if (wh.id != null) whById[String(wh.id)] = wh.name
    const ruleRefCache = loadMonthlyRuleCache()
    const monthKey = monthKeyOf()
    const byCase = new Map<number, { name: string; severity: RuleSeverity; count: number }>()
    let critical = 0, warning = 0
    const index = new Map<number, Record<string, number[]>>()
    for (const product of products) {
      const opByWh = product.orderpoints_by_wh || {}
      const stockByWh = ((product as any).raw_stock_by_wh || product.stock_by_wh) as any || {}
      for (const salaId of TRANSFER_SALA_IDS) {
        const cached = ruleRefCache[`${product.id}:${salaId}`]
        const issues = validateSupplyRule({
          product, salaId, stock: stockByWh[salaId] ?? 0, salesWindow: 0, salesPeriodDays: 30,
          lastRuleRunAt: product.last_rule_run_by_wh?.[salaId] || null,
          orderpoint: opByWh[salaId], warehouseNames: whById,
          allowedWarehouseIds: [salaId, ...SALA_META[salaId].almacenIds],
          calculatedRule: cached && cached.month === monthKey ? { min: cached.min, max: cached.max } : null,
        })
        if (!issues.length) continue
        if (issues.some(i => i.severity === 'CRITICO')) critical++; else warning++
        const prodIdx = index.get(product.id) ?? {}
        prodIdx[salaId] = issues.map(i => i.caseNumber)
        index.set(product.id, prodIdx)
        for (const i of issues) {
          const e = byCase.get(i.caseNumber)
          if (e) e.count++
          else byCase.set(i.caseNumber, { name: i.caseName, severity: i.severity, count: 1 })
        }
      }
    }
    return { critical, warning, index, cases: Array.from(byCase.entries()).sort((a, b) => a[0] - b[0]) }
  }, [products, warehouses, currentView, transferAnalysisMode])

  // Precomputed counts (avoid 3x filter on every render)
  const transferHierarchyCounts = useMemo(() => {
    let falla = 0, sinStock = 0, traspaso = 0, enCamino = 0, surtirAlmacen = 0, comprarAti = 0
    for (const i of transferHierarchyItems) {
      if (i.status === 'FALLA_REGLA') falla++
      else if (i.status === 'SIN_STOCK_ALMACEN') sinStock++
      else if (i.status === 'NECESITA_TRASPASO') traspaso++
      else if (i.status === 'EN_CAMINO') enCamino++
      else if (i.status === 'SURTIR_ALMACEN') surtirAlmacen++
      else if (i.status === 'COMPRAR_ATI') comprarAti++
    }
    return { falla, sinStock, traspaso, enCamino, surtirAlmacen, comprarAti }
  }, [transferHierarchyItems])

  const handleWarehouseColumnFilterChange = useCallback((group: WarehouseColumnFilter) => {
    if (!allowedWarehouseColumnFilters.includes(group)) return;

    if (isCompanyWarehouseColumnFilter(group) && getAvailableWarehouseCountForFilter(group) === 0) {
      alert(`No hay sucursales cargadas para ${group} en la sincronizacion actual.`);
      return;
    }

    const defaultWarehouseId = getDefaultWarehouseIdForGroup(group);
    const newGroupFilter = getWarehouseBaseGroupFromColumnFilter(group);
    setHiddenColumnWarehouseIds(new Set()); // reset column selection on group change
    startTransition(() => {
      setWarehouseColumnFilter(group);
      setWarehouseGroupFilter(newGroupFilter);
      if (defaultWarehouseId !== null || isConsolidatedWarehouseColumnFilter(group)) {
        setSelectedWarehouseId(defaultWarehouseId);
      }
    });
  }, [allowedWarehouseColumnFilters, getDefaultWarehouseIdForGroup, getAvailableWarehouseCountForFilter]);

  useEffect(() => {
    if (currentView !== 'products') {
      initialWarehouseGroupDefaultAppliedRef.current = false
    }
  }, [currentView])

  useEffect(() => {
    if (currentView !== 'products' || warehouses.length === 0 || initialWarehouseGroupDefaultAppliedRef.current) return

    // En modo consolidado (TOTAL_ALL / TOTAL_NUBA / TOTAL_ANDYS) la vista es GLOBAL: nunca fijar una sucursal
    if (isConsolidatedWarehouseColumnFilter(warehouseColumnFilter)) {
      if (selectedWarehouseId !== null) setSelectedWarehouseId(null)
      initialWarehouseGroupDefaultAppliedRef.current = true
      return
    }

    const selectedWarehouse = warehouses.find(w => w.id === selectedWarehouseId)
    if (!selectedWarehouse || !matchesWarehouseGroupForProducts(selectedWarehouse, warehouseGroupFilter)) {
      const defaultWarehouseId = getDefaultWarehouseIdForGroup(warehouseGroupFilter)
      if (defaultWarehouseId !== null) {
        setSelectedWarehouseId(defaultWarehouseId)
      }
    }

    initialWarehouseGroupDefaultAppliedRef.current = true
  }, [currentView, warehouses, selectedWarehouseId, warehouseColumnFilter, warehouseGroupFilter, getDefaultWarehouseIdForGroup, matchesWarehouseGroupForProducts])

  useEffect(() => {
    if (!isAuthenticated) return

    const defaultColumnFilter = getDefaultWarehouseColumnFilterForAccess(userProfile.warehouseAccess)
    const defaultGroupFilter = getWarehouseBaseGroupFromColumnFilter(defaultColumnFilter)

    if (!allowedWarehouseColumnFilters.includes(warehouseColumnFilter)) {
      const defaultWarehouseId = getDefaultWarehouseIdForGroup(defaultColumnFilter)
      setHiddenColumnWarehouseIds(new Set())
      startTransition(() => {
        setWarehouseColumnFilter(defaultColumnFilter)
        setWarehouseGroupFilter(defaultGroupFilter)
        setSelectedWarehouseId(defaultWarehouseId)
      })
      return
    }

    if (!allowedWarehouseBaseGroups.includes(warehouseGroupFilter)) {
      setWarehouseGroupFilter(defaultGroupFilter)
    }
  }, [
    isAuthenticated,
    userProfile.warehouseAccess,
    allowedWarehouseColumnFilters,
    allowedWarehouseBaseGroups,
    warehouseColumnFilter,
    warehouseGroupFilter,
    getDefaultWarehouseIdForGroup
  ])

  const handleWhSelect = (id: number | null) => {
    setShowWhDropdown(false)
    startTransition(() => {
      setSelectedWarehouseId(id)
    })
  }

  // Handlers
  const handleLogin = (_token: string, user: string, warehouseAccess?: string, profileFlags?: any) => {
    setIsAuthenticated(true)
    setUserProfile(prev => ({
      ...prev,
      username: user,
      warehouseAccess: normalizeWarehouseAccess(warehouseAccess),
      ...extractPermissionFlags(profileFlags),
    }))
    // If we have an avatar in localStorage (set after login refresh), it will load in useEffect
  }

  const handleLogout = () => {
    localStorage.removeItem('stock_token')
    localStorage.removeItem('stock_user')
    sessionStorage.removeItem('stock_token')
    sessionStorage.removeItem('stock_user')
    setIsAuthenticated(false)
    window.location.href = '/stock/login'
  }

  if (authChecking) {
    return <div translate="no" className="notranslate min-h-screen bg-slate-950 flex items-center justify-center">
      <RefreshCw className="animate-spin text-indigo-500" size={32} />
    </div>
  }

  if (!isAuthenticated) {
    const isLoginPage = window.location.pathname === '/stock/login' || window.location.pathname === '/stock/login/';
    if (!isLoginPage) {
      window.location.href = '/stock/login';
      return null;
    }
    return <Login onLogin={handleLogin} />
  }

  const selectedWarehouseName = getWarehouseDisplayName(warehouses.find(w => w.id === selectedWarehouseId))
  const isTransferConsolidatedView = warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_ALL'
  const isSelectedWarehouseSimple = isSimpleWarehouseName(selectedWarehouseName)
  const currentBranchStickyOffsets = getTransferCurrentBranchExtraStickyOffsets({
    showExtraSales,
    showExtraCoverage,
    showExtraABC,
    showAbcFilter: false,
    showExtraXYZ,
    showMinMax,
    showCost,
    showSalePrice,
    showMargin,
    showListPrice,
    showPrevListPrice,
    showPriceHistory,
  })
  const currentBranchConsolidatedStickyOffsets = getTransferConsolidatedStickyOffsets({
    showExtraSales,
    showExtraCoverage,
    showExtraABC,
    showAbcFilter: false,
    showExtraXYZ,
    showMinMax,
    showCost,
    showSalePrice,
    showMargin,
    showListPrice,
    showPrevListPrice,
    showPriceHistory,
  })


  return (
    <div translate="no" className={`notranslate flex flex-col h-screen overflow-hidden font-sans selection:bg-indigo-500/30 selection:text-indigo-200 ${darkMode ? 'bg-slate-950 text-slate-200' : 'light-mode bg-slate-100 text-slate-800'}`} style={{ zoom: '90%', height: '111.11vh' }}>

      {/* Header */}
      <header className={`sticky top-0 z-50 backdrop-blur-xl border-b transition-colors duration-300 ${darkMode ? 'bg-slate-950/80 border-slate-800' : 'bg-white/80 border-slate-200 shadow-sm'}`}>
        <div className="w-full mx-auto px-4 md:px-6 py-2 md:py-3">
          <div className="flex flex-wrap items-center justify-between gap-3">

            {/* Logo Area */}
            <div className="flex items-center gap-4 cursor-pointer" onClick={() => { setCurrentView('products'); setSelectedWarehouseId(null); setWarehouseColumnFilter('All'); }}>
              <div className="relative group">
                <div className="absolute inset-0 bg-indigo-500 rounded-2xl blur-lg opacity-20 group-hover:opacity-40 transition-opacity"></div>
                <div className="relative bg-slate-900 border border-slate-700 p-2.5 rounded-2xl">
                  <Globe className="text-indigo-400 transform group-hover:rotate-12 transition-transform duration-500" size={28} />
                </div>
              </div>
              <div>
                <h1 className="text-2xl font-black text-white tracking-tight">STOCK <span className="text-indigo-500">PRO</span></h1>
                <div className="flex items-center gap-2">
                  <span className="flex w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
                  <p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">Sistema de Gestión Inteligente</p>
                </div>
              </div>
            </div>

            {/* Warehouse Selector */}
            <div className="relative">
              <button
                onClick={() => setShowWhDropdown(!showWhDropdown)}
                className="flex items-center gap-3 bg-slate-900 border border-slate-700 hover:border-indigo-500/50 px-5 py-2.5 rounded-2xl transition-all group min-w-[240px] max-w-[320px]"
              >
                <div className="p-1.5 bg-indigo-500/10 rounded-lg group-hover:bg-indigo-500/20 transition-colors">
                  {selectedWarehouseId === null ? (
                    <Globe size={16} className="text-indigo-400" />
                  ) : (
                    <Box size={16} className="text-indigo-400" />
                  )}
                </div>
                <div className="flex-1 text-left min-w-0">
                  <span className="block text-[10px] text-slate-500 font-bold uppercase tracking-wider">Sucursal Actual</span>
                  <span className="block text-sm font-bold text-white truncate">
                    {selectedWarehouseName || 'Cargando...'}
                  </span>
                </div>
                <ChevronRight size={14} className={`text-slate-500 transition-transform ${showWhDropdown ? 'rotate-90' : ''}`} />
              </button>

              <AnimatePresence mode="wait">
                {showWhDropdown && (
                  <motion.div
                    initial={{ opacity: 0, y: 10, scale: 0.95 }}
                    animate={{ opacity: 1, y: 0, scale: 1 }}
                    exit={{ opacity: 0, y: 10, scale: 0.95 }}
                    className="absolute top-full mt-2 left-0 w-[320px] bg-slate-900 border border-slate-700 rounded-3xl shadow-2xl z-20 py-2 max-h-[60vh] overflow-y-auto custom-scrollbar"
                  >
                    {/* Filter Buttons — visibles también en modo consolidado (TOTAL_*) para
                        poder salir de él y llegar a la lista de salas seleccionables. */}
                    {!isCompanyWarehouseColumnFilter(warehouseColumnFilter) && (
                      <div className="px-3 py-2 border-b border-slate-800/50 mb-2">
                        <div className="flex items-center gap-2">
                          {warehouseColumnFilter !== 'NUBA' && warehouseColumnFilter !== 'ANDYS' && allowedWarehouseBaseGroups.includes('All') && (
                          <button
                            onClick={() => handleWarehouseGroupFilterChange('All')}
                            className={`flex-1 px-3 py-2 rounded-xl text-[10px] font-black uppercase tracking-wider transition-all ${warehouseGroupFilter === 'All'
                              ? 'bg-indigo-500 text-white shadow-lg shadow-indigo-500/20'
                              : 'bg-slate-800/50 text-slate-400 hover:bg-slate-800 hover:text-white'
                              }`}
                          >
                            Todas
                          </button>
                          )}
                          {warehouseColumnFilter !== 'ANDYS' && allowedWarehouseBaseGroups.includes('NUBA') && (
                          <button
                            onClick={() => handleWarehouseGroupFilterChange('NUBA')}
                            className={`flex-1 px-3 py-2 rounded-xl text-[10px] font-black uppercase tracking-wider transition-all ${warehouseGroupFilter === 'NUBA'
                              ? 'bg-emerald-500 text-white shadow-lg shadow-emerald-500/20'
                              : 'bg-slate-800/50 text-slate-400 hover:bg-slate-800 hover:text-white'
                              }`}
                          >
                            NUBA
                          </button>
                          )}
                          {warehouseColumnFilter !== 'NUBA' && allowedWarehouseBaseGroups.includes('ANDYS') && (
                          <button
                            onClick={() => handleWarehouseGroupFilterChange('ANDYS')}
                            className={`flex-1 px-3 py-2 rounded-xl text-[10px] font-black uppercase tracking-wider transition-all ${warehouseGroupFilter === 'ANDYS'
                              ? 'bg-amber-500 text-white shadow-lg shadow-amber-500/20'
                              : 'bg-slate-800/50 text-slate-400 hover:bg-slate-800 hover:text-white'
                              }`}
                          >
                            ANDYS/YY
                          </button>
                          )}
                        </div>
                      </div>
                    )}

                    {/* Select All / None quick buttons for specific company/group modes */}
                    {(!isConsolidatedWarehouseColumnFilter(warehouseColumnFilter) && warehouseColumnFilter !== 'All') && (() => {
                      const groupWhs = warehouses.filter(wh => {
                        return matchesWarehouseColumnScope(wh, warehouseColumnFilter);
                      });
                      const allVisible = groupWhs.every(w => !hiddenColumnWarehouseIds.has(w.id!));
                      return (
                        <div className="px-3 py-1.5 flex items-center justify-between border-b border-slate-800/50 mb-1">
                          <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Columnas en tabla</span>
                          <button
                            onClick={() => { const next = allVisible ? new Set(groupWhs.map(w => w.id!)) : new Set<number>(); startTransition(() => setHiddenColumnWarehouseIds(next)); }}
                            className="text-[9px] font-black uppercase tracking-wider text-indigo-400 hover:text-indigo-300 transition-colors"
                          >
                            {allVisible ? 'Ocultar todas' : 'Mostrar todas'}
                          </button>
                        </div>
                      );
                    })()}

                    {warehouses.filter(wh => {
                      if (isConsolidatedWarehouseColumnFilter(warehouseColumnFilter)) {
                        return wh.id === null;
                      }

                      // In products view, show all warehouses
                      if (currentView === 'products') {
                        // Carlos recibe del backend sólo sus cinco salas. Mantener además
                        // la fila virtual para poder ver el consolidado de esas cinco.
                        if (wh.id === null && userProfile.warehouseAccess === 'ANDYS_YY_SALAS_ONLY') {
                          return true;
                        }
                        // Apply warehouse group filter
                        if (warehouseGroupFilter !== 'All') {
                          if (wh.id === null) return false; // Exclude Global
                          return matchesWarehouseGroupForProducts(wh, warehouseGroupFilter);
                        }
                        return true; // Show all including Global
                      }

                      // In transfers view, filter to allowed warehouses
                      if (wh.id === null) return false; // No Global in transfers

                      // When a specific group is selected, show all warehouses of that scope.
                      if (warehouseGroupFilter !== 'All') {
                        return matchesWarehouseColumnScope(wh, warehouseGroupFilter);
                      }

                      // Keep Sopocachi hidden in "All" view
                      if (isSopocachiWarehouse(wh)) return false;

                      // When "All" is selected, apply sales check to avoid showing irrelevant warehouses
                      if (!isCentralWarehouse(wh) && !isPiso3Warehouse(wh)) {
                        const warehouseSales = transferFilteredProducts.reduce((total, product) => {
                          const sales = (product as any).sales_by_wh?.[wh.id] || 0;
                          return total + sales;
                        }, 0);
                        if (warehouseSales <= 0) return false;
                      }

                      // When "All" is selected
                      return matchesWarehouseColumnScope(wh, 'All');

                    }).map(wh => {
                      const isColumnMode = !isConsolidatedWarehouseColumnFilter(warehouseColumnFilter) && warehouseColumnFilter !== 'All';
                      const isHidden = wh.id !== null && hiddenColumnWarehouseIds.has(wh.id);
                      const isSelected = selectedWarehouseId === wh.id;
                      return (
                        <div
                          key={wh.id}
                          className={`w-full text-left px-3 py-2.5 text-xs font-bold transition-colors flex items-center gap-2
                             ${isSelected ? 'bg-indigo-500/10 text-indigo-400' : 'text-slate-400 hover:bg-slate-800 hover:text-white'}
                            `}
                        >
                          {/* Checkbox para visibilidad de columna */}
                          {isColumnMode && wh.id !== null && (
                            <button
                              onClick={(e) => {
                                e.stopPropagation();
                                const id = wh.id!;
                                startTransition(() => {
                                  setHiddenColumnWarehouseIds(prev => {
                                    const next = new Set(prev);
                                    if (next.has(id)) next.delete(id);
                                    else next.add(id);
                                    return next;
                                  });
                                });
                              }}
                              className={`flex-shrink-0 w-4 h-4 rounded border transition-colors ${isHidden ? 'border-slate-600 bg-transparent' : 'border-indigo-500 bg-indigo-500/80'}`}
                              title={isHidden ? 'Mostrar columna' : 'Ocultar columna'}
                            >
                              {!isHidden && <span className="flex items-center justify-center text-white text-[10px] leading-none font-black">✓</span>}
                            </button>
                          )}
                          {/* Nombre — click para seleccionar como SUCURSAL ACTUAL */}
                          <button
                            onClick={() => handleWhSelect(wh.id)}
                            className={`flex-1 text-left flex items-center gap-2 ${isHidden ? 'opacity-50' : ''}`}
                          >
                            <span className={`w-1.5 h-1.5 rounded-full flex-shrink-0 ${isSelected ? 'bg-indigo-500' : 'bg-slate-700'}`}></span>
                            {getWarehouseDisplayName(wh)}
                          </button>
                          {wh.id === null ? <Globe size={14} className="opacity-50 flex-shrink-0" /> : <Box size={14} className="opacity-50 flex-shrink-0" />}
                        </div>
                      );
                    })}

                  </motion.div>
                )}
              </AnimatePresence>
            </div>

            {/* Search Bar */}


            <div className="flex items-center gap-2">
              <button
                onClick={() => setShowProfileModal(true)}
                className={`flex items-center gap-2 border p-2 rounded-2xl transition-all group ${darkMode ? 'bg-slate-900 border-slate-700 hover:border-indigo-500/50' : 'bg-white border-slate-300 hover:border-indigo-400/60 shadow-sm'}`}
                title="Mi Perfil"
              >
                <div className="w-8 h-8 rounded-xl bg-indigo-500/20 flex items-center justify-center overflow-hidden border border-indigo-500/30">
                  {userProfile.avatar ? (
                    <img src={userProfile.avatar} alt="Avatar" className="w-full h-full object-cover" />
                  ) : (
                    <User size={16} className="text-indigo-400" />
                  )}
                </div>
                <div className="text-left flex flex-col justify-center">
                  <span className={`block text-[7px] font-black uppercase tracking-[0.2em] leading-none mb-0.5 ${darkMode ? 'text-slate-500' : 'text-slate-400'}`}>Sesión de</span>
                  <span className={`block text-xs font-black uppercase tracking-tight leading-none ${darkMode ? 'text-white' : 'text-slate-800'}`}>
                    {userProfile.username || localStorage.getItem('stock_user') || 'Usuario'}
                  </span>
                </div>
              </button>

              {/* Dark/Light Mode Toggle */}
              <button
                onClick={toggleDarkMode}
                className={`relative p-2.5 rounded-2xl border transition-all duration-300 group active:scale-95 flex items-center justify-center ${
                  darkMode
                    ? 'bg-slate-900 border-slate-700 hover:border-amber-400/50 hover:bg-amber-400/10 text-slate-400 hover:text-amber-400'
                    : 'bg-white border-slate-200 hover:border-indigo-400/60 hover:bg-indigo-50 text-slate-500 hover:text-indigo-600 shadow-sm'
                }`}
                style={{ minWidth: '44px', minHeight: '44px' }}
                title={darkMode ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro'}
              >
                <div className="relative w-5 h-5 flex items-center justify-center">
                  <Sun
                    size={20}
                    className={`absolute transition-all duration-500 transform ${
                      darkMode ? 'opacity-100 rotate-0 scale-100' : 'opacity-0 rotate-90 scale-50'
                    }`}
                  />
                  <Moon
                    size={20}
                    className={`absolute transition-all duration-500 transform ${
                      darkMode ? 'opacity-0 -rotate-90 scale-50' : 'opacity-100 rotate-0 scale-100'
                    }`}
                  />
                </div>
              </button>

              <button
                onClick={() => setShowAbcSummary(true)}
                className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-500 text-white px-5 py-3 rounded-2xl font-bold transition-all shadow-lg shadow-indigo-500/20 active:scale-95"
              >
                <BarChart3 size={18} />
                <span className="hidden sm:inline text-xs uppercase tracking-wider">Análisis ABC</span>
              </button>

              {/* Actions Dropdown */}
              <div className="relative">
                <button
                  onClick={() => setShowActionsDropdown(!showActionsDropdown)}
                  className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 text-white px-5 py-3 rounded-2xl font-bold transition-all shadow-lg shadow-emerald-500/20 active:scale-95"
                >
                  <Settings size={18} />
                  <span className="hidden sm:inline text-xs uppercase tracking-wider">Acciones</span>
                  <ChevronRight size={14} className={`transition-transform ${showActionsDropdown ? 'rotate-90' : ''}`} />
                </button>

                <AnimatePresence mode="wait">
                  {showActionsDropdown && (
                    <>
                      <div className="fixed inset-0 z-10" onClick={() => setShowActionsDropdown(false)}></div>
                      <motion.div
                        initial={{ opacity: 0, y: 10, scale: 0.95 }}
                        animate={{ opacity: 1, y: 0, scale: 1 }}
                        exit={{ opacity: 0, y: 10, scale: 0.95 }}
                        className="absolute top-full mt-2 right-0 w-[220px] bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl z-20 py-2 overflow-hidden"
                      >
                        <button
                          onClick={() => {
                            setCurrentView('transfers');
                            setShowActionsDropdown(false);
                            setTransferTargetWarehouse(null);
                            // Entrar en el scope correcto según el acceso del usuario
                            // (carlos: sus 5 salas ANDYS/YY; resto: vista global consolidada)
                            setWarehouseColumnFilter(getDefaultWarehouseColumnFilterForAccess(userProfile.warehouseAccess));
                            setSelectedWarehouseId(null);
                          }}

                          className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-emerald-500/10 hover:text-emerald-400 flex items-center gap-3"
                        >
                          <ArrowRightLeft size={16} />
                          <span>Coberturas</span>
                        </button>

                        {userProfile.username.toLowerCase() !== 'carlos' && (
                          <button
                            onClick={() => {
                              setCurrentView('purchases');
                              setShowActionsDropdown(false);
                              if (!purchasesLoaded) fetchPurchaseOrders();
                            }}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-amber-500/10 hover:text-amber-400 flex items-center gap-3"
                          >
                            <ShoppingCart size={16} />
                            <span>Compras</span>
                          </button>
                        )}

                        {currentView === 'products' && (
                          <button
                            onClick={handleExportClick}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-emerald-500/10 hover:text-emerald-400 flex items-center gap-3 border-t border-slate-800"
                          >
                            <FileSpreadsheet size={16} />
                            <span>Exportar Excel</span>
                          </button>
                        )}

                        {(currentView === 'transfers') && (
                          <button
                            onClick={handleExportClick}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-emerald-500/10 hover:text-emerald-400 flex items-center gap-3 border-t border-slate-800"
                          >
                            <FileSpreadsheet size={16} />
                            <span>Exportar Excel</span>
                          </button>
                        )}

                        {currentView === 'purchases' && (
                          <button
                            onClick={handleDownloadPurchasesExcel}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-amber-500/10 hover:text-amber-400 flex items-center gap-3 border-t border-slate-800"
                          >
                            <FileSpreadsheet size={16} />
                            <span>Exportar Excel</span>
                          </button>
                        )}

                        {userProfile.username.toLowerCase() === 'cami' && (currentView === 'products' || currentView === 'transfers') && (
                          <button
                            onClick={handleDownloadSalesExcel}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-cyan-500/10 hover:text-cyan-400 flex items-center gap-3"
                          >
                            <FileSpreadsheet size={16} />
                            <span>Descargar Ventas</span>
                          </button>
                        )}

                        {userProfile.username.toLowerCase() !== 'cami' && userProfile.username.toLowerCase() !== 'carlos' && (
                          <button
                            onClick={() => {
                              setShowActionsDropdown(false);
                              if (!purchasesLoaded) fetchPurchaseOrders();
                              setShowPurchaseAnalysisModal(true);
                            }}
                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-sky-500/10 hover:text-sky-400 flex items-center gap-3 border-t border-slate-800"
                          >
                            <BarChart3 size={16} />
                            <span>Análisis Compras</span>
                          </button>
                        )}

	                        {userProfile.username.toLowerCase() !== 'cami' && userProfile.username.toLowerCase() !== 'carlos' && (
	                        <button
	                          onClick={() => {
	                            setShowActionsDropdown(false);
	                            setCurrentView('transfer_analysis');
	                          }}
	                          className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-emerald-500/10 hover:text-emerald-400 flex items-center gap-3"
	                        >
	                          <GitFork size={16} />
	                          <span>Análisis Traspasos</span>
	                        </button>
	                        )}

	                        {canManagePermissions && (
	                          <button
	                            onClick={handleOpenPermissions}
	                            className="w-full text-left px-4 py-3 text-xs font-bold transition-colors text-slate-300 hover:bg-cyan-500/10 hover:text-cyan-400 flex items-center gap-3 border-t border-slate-800"
	                          >
	                            <Lock size={16} />
	                            <span>Permisos</span>
	                          </button>
	                        )}

                      </motion.div>
                    </>
                  )}
                </AnimatePresence>
              </div>

              <button
                onClick={handleLogout}
                className="p-3 bg-slate-900 border border-slate-700 hover:bg-rose-500/10 hover:border-rose-500/50 hover:text-rose-500 rounded-2xl transition-all text-slate-400"
                title="Cerrar Sesión"
              >
                <LogOut size={18} />
              </button>
            </div>
          </div>
        </div>
      </header>

      {/* Main Content */}
      {currentView === 'products' ? (
        <main className="inventory-main w-full mx-auto px-4 md:px-6 py-4 md:py-8 flex flex-col gap-6 md:gap-8 flex-1 min-h-0">

          {/* Filter Bar */}
          <section className="inventory-filter-panel bg-slate-900/40 border border-slate-800 p-1.5 rounded-3xl relative z-40 flex-none">
            <div className="inventory-filter-toolbar flex items-center gap-2 w-full flex-wrap p-2 shadow-sm">

              {/* Refresh & Sync Info */}
              <div className="inventory-sync-card flex items-center gap-3 bg-slate-800/50 px-3 py-1.5 rounded-2xl border border-slate-700/50">
                <button
                  onClick={() => {
                    fetchProducts(true) // Force sync from Odoo
                    // REMOVED: Auto-clearing filters as it frustrates users
                  }}

                  className={cn(
                    "p-2 hover:bg-slate-700 rounded-xl transition-all",
                    loading ? "text-indigo-400" : "text-slate-400 hover:text-white"
                  )}
                  title="Actualizar datos y limpiar filtros"
                  disabled={loading || isSyncing}
                >
                  <RefreshCw size={18} className={cn((loading || isSyncing) && "animate-spin")} />
                </button>

                <div className="flex flex-col">
                  <span className="text-[10px] text-slate-500 font-bold uppercase tracking-wider leading-none mb-1">Última Sincro</span>
                  <span className="text-xs font-mono text-indigo-400 font-bold leading-none">
                    {lastUpdate ? (() => { const d = new Date(lastUpdate); const pad = (n: number) => String(n).padStart(2,'0'); return `${pad(d.getDate())}/${pad(d.getMonth()+1)} ${pad(d.getHours())}:${pad(d.getMinutes())}`; })() : '--:--'}
                  </span>
                </div>

                {nextSync && !loading && !isSyncing && (
                  <div className="flex flex-col border-l border-slate-700/50 pl-3">
                    <span className="text-[10px] text-slate-500 font-bold uppercase tracking-wider leading-none mb-1">Próxima Sincro</span>
                    <span className={cn(
                      "text-[10px] font-mono font-bold leading-none",
                      (() => {
                        const now = new Date();
                        const parseLocalISO = (s: string) => {
                          const [datePart, timePart] = s.split('T');
                          const [y, mo, d] = datePart.split('-').map(Number);
                          const [h, mi, sec] = (timePart || '00:00:00').split(':').map(Number);
                          return new Date(y, mo - 1, d, h, mi, Math.floor(sec || 0));
                        };
                        const next = parseLocalISO(nextSync);
                        return next.getTime() - now.getTime() <= 0 ? "text-slate-400" : "text-slate-400"
                      })()
                    )}>
                      {(() => {
                        const now = new Date();
                        // El backend genera timestamps sin zona horaria (hora local del servidor).
                        // JS los interpreta como UTC por defecto, lo que causa un error de 4h.
                        // Parseamos manualmente como hora local para evitar el desfase.
                        const parseLocalISO = (s: string) => {
                          const [datePart, timePart] = s.split('T');
                          const [y, mo, d] = datePart.split('-').map(Number);
                          const [h, mi, sec] = (timePart || '00:00:00').split(':').map(Number);
                          return new Date(y, mo - 1, d, h, mi, Math.floor(sec || 0));
                        };
                        const next = parseLocalISO(nextSync);
                        const diffMs = next.getTime() - now.getTime();
                        const diffMin = Math.max(0, Math.ceil(diffMs / 60000));
                        return diffMin <= 0 ? "Próxima sincro..." : `En ${diffMin} min`;
                      })()}
                    </span>
                  </div>
                )}

                {isSyncing && (
                  <div className="flex items-center gap-2 border-l border-indigo-500/20 pl-3 animate-pulse">
                    <div className="w-2 h-2 bg-indigo-500 rounded-full animate-ping"></div>
                    <span className="text-[10px] text-indigo-400 font-bold uppercase tracking-tighter text-nowrap">Sincro en curso...</span>
                  </div>
                )}
              </div>

              <div className="inventory-filter-divider w-px h-8 bg-slate-800 mx-1"></div>



              {/* Dropdowns Group */}
              <div className="flex items-center gap-3 flex-wrap">

                <MultiFilterDropdown
                  label="Categoría"
                  icon={ListFilter}
                  values={selectedProductCategory}
                  allCount={productCategories.find(c => c.name === 'All')?.count || 0}
                  options={productCategories.filter(c => c.name !== 'All')}
                  onChange={setSelectedProductCategory}
                  isOpen={activeDropdown === 'category'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'category' ? 'none' : 'category')}
                  variant="orange"
                />

                <MultiFilterDropdown
                  label="Proveedor"
                  icon={Users}
                  values={selectedProvider}
                  allCount={providers.find(p => p.name === 'All')?.count || 0}
                  options={providers.filter(p => p.name !== 'All')}
                  onChange={setSelectedProvider}
                  isOpen={activeDropdown === 'provider'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'provider' ? 'none' : 'provider')}
                  variant="emerald"
                />

                <MultiFilterDropdown
                  label="Origen"
                  icon={Globe}
                  values={selectedOrigin}
                  allCount={origins.find(o => o.name === 'All')?.count || 0}
                  options={origins.filter(o => o.name !== 'All')}
                  onChange={setSelectedOrigin}
                  isOpen={activeDropdown === 'origin'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'origin' ? 'none' : 'origin')}
                  variant="emerald"
                />

                <MultiFilterDropdown
                  label="Análisis ABC"
                  icon={BarChart3}
                  values={selectedCategory}
                  allCount={abcCategories.find(a => a.name === 'All')?.count || 0}
                  options={abcCategories.filter(a => a.name !== 'All')}
                  onChange={setSelectedCategory}
                  isOpen={activeDropdown === 'abc'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'abc' ? 'none' : 'abc')}
                  variant="indigo"
                />

                <MultiFilterDropdown
                  label="Etiqueta"
                  icon={Archive}
                  values={selectedTag}
                  allCount={productTags.find(t => t.name === 'All')?.count || 0}
                  options={productTags.filter(t => t.name !== 'All')}
                  onChange={setSelectedTag}
                  isOpen={activeDropdown === 'tag'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'tag' ? 'none' : 'tag')}
                  variant="amber"
                />

                {selectedWarehouseId && (
                  <MultiFilterDropdown
                    label="ABC Sucursal"
                    icon={Store}
                    values={selectedCategoryStore}
                    allCount={abcStoreCategories.find(a => a.name === 'All')?.count || 0}
                    options={abcStoreCategories.filter(a => a.name !== 'All')}
                    onChange={setSelectedCategoryStore}
                    isOpen={activeDropdown === 'abc_store'}
                    onToggle={() => setActiveDropdown(activeDropdown === 'abc_store' ? 'none' : 'abc_store')}
                    variant="amber"
                  />
                )}

                <MultiFilterDropdown
                  label="Cobertura"
                  icon={Clock}
                  values={selectedCoverage}
                  allCount={coverageOptions.find(o => o.name === 'All')?.count || 0}
                  options={coverageFilterChoices}
                  onChange={(values) => setSelectedCoverage(values as CoverageFilterOption[])}
                  isOpen={activeDropdown === 'coverage'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'coverage' ? 'none' : 'coverage')}
                  variant="cyan"
                />

                {/* Search Bar - Moved Here */}
                <DebouncedSearchInput
                  value={productSearchTerm}
                  onChange={setProductSearchTerm}
                  placeholder={selectedProductIds.length > 0 ? "Buscar otro producto para agregar..." : "Buscar producto..."}
                  icon={Search}
                  focusColor="group-focus-within:text-indigo-400"
                  className="w-full bg-slate-900/50 border border-slate-700/50 text-white pl-10 pr-4 py-2.5 rounded-2xl focus:outline-none focus:ring-2 focus:ring-indigo-500/50 focus:border-indigo-500/50 transition-all font-bold text-xs placeholder:text-slate-600"
                  actionButton={userProfile.username.toLowerCase() === 'cami' && productSearchTerm.trim() ? (
                    <button
                      type="button"
                      onClick={() => {
                        const term = productSearchTerm.trim().toLowerCase();
                        if (term && !savedSearchTerms.includes(term)) {
                          setSavedSearchTerms(prev => [...prev, term]);
                        }
                        setProductSearchTerm('');
                      }}
                      title="Agregar búsqueda y combinar resultados"
                      className="shrink-0 flex items-center gap-1.5 px-3 py-2 rounded-xl bg-emerald-500/20 border border-emerald-500/40 text-emerald-400 hover:bg-emerald-500/30 transition-all text-[10px] font-bold"
                    >
                      <Plus size={13} strokeWidth={3} />
                      Agregar
                    </button>
                  ) : undefined}
                >
                  {userProfile.username.toLowerCase() === 'cami' && savedSearchTerms.length > 0 && (
                    <div className="mt-2 flex flex-wrap gap-1.5">
                      {savedSearchTerms.map((term, i) => (
                        <span
                          key={i}
                          className="inline-flex items-center gap-1.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-2.5 py-1 text-[10px] font-bold text-emerald-300"
                        >
                          <Search size={9} />
                          {term}
                          <button
                            type="button"
                            onClick={() => setSavedSearchTerms(prev => prev.filter((_, idx) => idx !== i))}
                            className="rounded-full p-0.5 text-emerald-400 hover:text-white hover:bg-emerald-500/30 transition-colors"
                          >
                            <X size={9} />
                          </button>
                        </span>
                      ))}
                    </div>
                  )}
                  {selectedProducts.length > 0 && (
                    <div className="mt-2 flex flex-wrap gap-2">
                      {selectedProducts.map((product) => (
                        <span
                          key={product.id}
                          className="inline-flex items-center gap-2 rounded-2xl border border-indigo-500/30 bg-indigo-500/10 px-3 py-1.5 text-[10px] font-black uppercase tracking-widest text-indigo-200"
                        >
                          {product.name}
                          <button
                            type="button"
                            onClick={() => handleRemoveSelectedProduct(product.id)}
                            className="rounded-full p-0.5 text-indigo-300 transition-colors hover:bg-indigo-500/20 hover:text-white"
                            title={`Quitar ${product.name}`}
                          >
                            <X size={12} />
                          </button>
                        </span>
                      ))}
                    </div>
                  )}
                </DebouncedSearchInput>

                {/* Show All Products Toggle */}
                <button
                  id="toggle-show-all-products"
                  onClick={() => setShowAllProducts(prev => !prev)}
                  title={showAllProducts ? 'Mostrando todos los productos (incluyendo sin stock ni ventas). Click para volver al filtro inteligente.' : `Filtro activo: solo productos con ventas en últimos ${salesPeriodDays} días. Click para ver todos.`}
                  className={`inventory-toggle flex items-center gap-2.5 px-4 py-2.5 rounded-2xl border transition-all duration-300 active:scale-95 shrink-0 ${
                    showAllProducts
                      ? 'bg-emerald-500/15 border-emerald-500/40 text-emerald-400 hover:bg-emerald-500/25 shadow-lg shadow-emerald-500/10'
                      : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                  }`}
                >
                  {/* Toggle track */}
                  <div className={`relative w-8 h-4.5 rounded-full transition-colors duration-300 ${showAllProducts ? 'bg-emerald-500' : 'bg-slate-600'}`}
                    style={{ width: '32px', height: '18px', borderRadius: '9px', flexShrink: 0 }}>
                    <div
                      className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                      style={{
                        width: '14px',
                        height: '14px',
                        transform: showAllProducts ? 'translateX(14px)' : 'translateX(2px)',
                      }}
                    />
                  </div>
                  <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">
                    {showAllProducts ? 'Mostrando todos' : 'Solo activos'}
                  </span>
                </button>

                {/* Show Archived Toggle */}
                <button
                  id="toggle-show-archived"
                  onClick={() => setShowArchived(prev => !prev)}
                  title={showArchived ? 'Mostrando productos archivados en Odoo. Click para ocultarlos.' : 'Productos archivados en Odoo ocultos. Click para mostrarlos.'}
                  className={`inventory-toggle flex items-center gap-2.5 px-4 py-2.5 rounded-2xl border transition-all duration-300 active:scale-95 shrink-0 ${
                    showArchived
                      ? 'bg-amber-500/15 border-amber-500/40 text-amber-400 hover:bg-amber-500/25 shadow-lg shadow-amber-500/10'
                      : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <div className={`relative w-8 h-4.5 rounded-full transition-colors duration-300 ${showArchived ? 'bg-amber-500' : 'bg-slate-600'}`}
                    style={{ width: '32px', height: '18px', borderRadius: '9px', flexShrink: 0 }}>
                    <div
                      className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                      style={{
                        width: '14px',
                        height: '14px',
                        transform: showArchived ? 'translateX(14px)' : 'translateX(2px)',
                      }}
                    />
                  </div>
                  <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">
                    {showArchived ? 'Con archivados' : 'Sin archivados'}
                  </span>
                </button>

                {canViewCost && (
                  <div className="relative flex items-center rounded-2xl p-0.5 border bg-slate-800/60 border-slate-700/50 shrink-0">
                    <div className="flex gap-0.5 pl-0.5">
                      {([30, 90, 180] as const).map(d => (
                        <button
                          key={d}
                          onClick={() => setSalesPeriodDaysDebounced(d)}
                          className={`px-2.5 py-1.5 rounded-xl text-[9px] font-black transition-all ${(salesPeriodDays === d && !customRange)
                            ? 'bg-cyan-500 text-white shadow-md shadow-cyan-500/20'
                            : 'text-slate-400 hover:text-cyan-300 hover:bg-slate-700/50'
                            }`}
                          title={`Ver ventas/costos de ${d} dias`}
                        >
                          {d}d
                        </button>
                      ))}
                    </div>
                    <button
                      onClick={() => {
                        setRangeDraftFrom(customRange?.from || rangeDraftFrom)
                        setRangeDraftTo(customRange?.to || rangeDraftTo || todayLocalISO())
                        setShowSalesRangePicker(v => !v)
                      }}
                      className={`ml-0.5 flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-[9px] font-black transition-all ${customRange
                        ? 'bg-indigo-500 text-white shadow-md shadow-indigo-500/20'
                        : 'text-slate-400 hover:text-indigo-300 hover:bg-slate-700/50'}`}
                      title="Filtrar ventas/costos por rango de fechas"
                    >
                      {customRange ? `${customRange.from.slice(5)}→${customRange.to.slice(5)}` : <CalendarClock size={13} />}
                      <ChevronDown size={9} className={`transition-transform ${showSalesRangePicker ? 'rotate-180' : ''}`} />
                    </button>
                    {showSalesRangePicker && (
                      <>
                        <div className="fixed inset-0 z-[55]" onClick={() => setShowSalesRangePicker(false)} />
                        <div className="absolute top-full right-0 mt-2 w-[260px] bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl z-[60] p-3 text-left" onClick={e => e.stopPropagation()}>
                          <div className="flex items-center gap-2 mb-2">
                            <CalendarClock size={13} className="text-indigo-400" />
                            <span className="text-[10px] font-black text-slate-200 uppercase tracking-wider">Rango de fechas</span>
                          </div>
                          <p className="text-[8px] text-slate-500 mb-2 leading-tight">Consulta ventas reales en vivo desde Odoo. Afecta Venta, Cobertura y ABC.</p>
                          <label className="block text-[8px] font-black text-slate-400 uppercase tracking-wider mb-0.5">Desde</label>
                          <input type="date" value={rangeDraftFrom} max={todayLocalISO()} onChange={e => { const v = e.target.value; setRangeDraftFrom(v); if (v && rangeDraftTo && v > rangeDraftTo) setRangeDraftTo(todayLocalISO()) }}
                            className="w-full mb-2 px-2 py-1.5 rounded-lg bg-slate-800 border border-slate-700 text-[11px] text-slate-200 focus:border-indigo-500 outline-none" />
                          <label className="block text-[8px] font-black text-slate-400 uppercase tracking-wider mb-0.5">Hasta</label>
                          <input type="date" value={rangeDraftTo} min={rangeDraftFrom || undefined} max={todayLocalISO()} onChange={e => setRangeDraftTo(e.target.value)}
                            className="w-full mb-2 px-2 py-1.5 rounded-lg bg-slate-800 border border-slate-700 text-[11px] text-slate-200 focus:border-indigo-500 outline-none" />
                          {salesRangeError && <p className="text-[9px] text-rose-400 mb-2">{salesRangeError}</p>}
                          <div className="flex gap-2">
                            <button
                              onClick={() => {
                                const fullCatalog = filterArchived(cacheProductsRef.current, showArchivedRef.current);
                                const ids = fullCatalog.map((p: any) => p.id).filter((x: any) => x != null);
                                const whSet = new Set<number>();
                                (visibleWarehouses || []).forEach((w: any) => {
                                  if (Array.isArray(w._constituent_ids)) w._constituent_ids.forEach((cid: number) => whSet.add(cid));
                                  else if (w.id != null) whSet.add(w.id);
                                });
                                if (selectedWarehouseId != null) whSet.add(selectedWarehouseId);
                                applySalesRange(rangeDraftFrom, rangeDraftTo, ids, Array.from(whSet));
                              }}
                              disabled={salesRangeLoading || !rangeDraftFrom || !rangeDraftTo}
                              className="flex-1 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-40 disabled:cursor-not-allowed text-white text-[10px] font-black uppercase tracking-wider transition-colors"
                            >
                              {salesRangeLoading ? 'Cargando…' : 'Aplicar'}
                            </button>
                            {customRange && (
                              <button
                                onClick={() => { clearSalesRange(); setShowSalesRangePicker(false); }}
                                className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 text-[10px] font-black uppercase tracking-wider transition-colors"
                              >
                                Limpiar
                              </button>
                            )}
                          </div>
                        </div>
                      </>
                    )}
                  </div>
                )}

                <AnimatePresence mode="wait">
                  {selectedProductIds.length > 0 && (
                    <motion.button
                      initial={{ opacity: 0, scale: 0.8, x: -10 }}
                      animate={{ opacity: 1, scale: 1, x: 0 }}
                      exit={{ opacity: 0, scale: 0.8, x: -10 }}
                      onClick={handleClearSelection}
                      className="flex items-center gap-2 bg-red-500/10 hover:bg-red-600 border border-red-500/30 hover:border-red-500 text-red-500 hover:text-white px-4 py-2.5 rounded-2xl transition-all group active:scale-95 shadow-lg shadow-red-500/10"
                      title="Quitar todos los productos seleccionados"
                    >
                      <Trash2 size={16} className="transition-transform group-hover:scale-110" />
                      <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">Vaciar Lista</span>
                    </motion.button>
                  )}
                </AnimatePresence>

                <AnimatePresence mode="wait">
                  {hasActiveFilters && (
                    <motion.button
                      initial={{ opacity: 0, scale: 0.8, x: -10 }}
                      animate={{ opacity: 1, scale: 1, x: 0 }}
                      exit={{ opacity: 0, scale: 0.8, x: -10 }}
                      onClick={handleUserClearFilters}
                      className="flex items-center gap-2 bg-rose-500/10 hover:bg-rose-600 border border-rose-500/30 hover:border-rose-500 text-rose-500 hover:text-white px-4 py-2.5 rounded-2xl transition-all group active:scale-95 shadow-lg shadow-rose-500/10"
                      title="Limpiar todos los filtros"
                    >
                      <FilterX size={16} className="transition-transform group-hover:rotate-12" />
                      <span className="text-[10px] font-black uppercase tracking-widest">Limpiar filtros</span>
                    </motion.button>
                  )}
                </AnimatePresence>

              </div>

              {/* Optional Filters */}
              {showOnlyPending && (
                <div className="flex items-center gap-2 bg-amber-500/10 border border-amber-500/20 px-4 py-3 rounded-2xl ml-4">
                  <Clock size={16} className="text-amber-500" />
                  <span className="text-[10px] font-black text-amber-500/70 uppercase tracking-tighter">Vencimiento:</span>
                  <select
                    value={pendingDays === null ? '' : pendingDays}
                    onChange={(e) => setPendingDays(e.target.value === '' ? null : Number(e.target.value))}
                    className="bg-transparent text-xs font-bold text-amber-200 focus:outline-none cursor-pointer appearance-none"
                  >
                    <option value="" className="bg-slate-900">Toda Antigüedad</option>
                    <option value="1" className="bg-slate-900">Hoy</option>
                    <option value="2" className="bg-slate-900">Ayer</option>
                    <option value="3" className="bg-slate-900">3 días</option>
                    <option value="7" className="bg-slate-900">1 semana</option>
                  </select>
                </div>
              )}
            </div>
          </section >

          {/* Stats Grid */}
          < div className="inventory-stats-grid grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-4" >
            <StatCard
              label="Total Items"
              value={loading ? '...' : filteredProducts.length}
              subtext="En vista actual"
              icon={Package}
              color="text-slate-400"
              delay={0.1}
              onClick={() => {
                setShowOnlyDeficient(false);
                setShowOnlyPending(false);
                setShowOnlyOutOfStock(false);
                setShowOnlyOutOfStockWithPending(false);
                setPendingDays(null);
              }}
            />

            <StatCard
              label="Stock Crítico"
              value={loading ? '...' : filteredProducts.filter(p => p.currentStatus !== 'Normal').length}
              subtext="Requieren atención"
              icon={AlertTriangle}
              color="text-rose-500"
              delay={0.2}
              active={showOnlyDeficient}
              onClick={() => setShowOnlyDeficient(!showOnlyDeficient)}
            />

            <StatCard
              label="Solicitudes de Pedidos"
              value={loading ? '...' : filteredProducts.filter(p => (p.currentPending ?? 0) > 0).length}
              subtext="Solicitudes de Cotización"
              icon={Truck}
              color="text-amber-500"
              delay={0.3}
              active={showOnlyPending}
              onClick={() => {
                if (showOnlyPending) setPendingDays(null);
                setShowOnlyPending(!showOnlyPending);
              }}
            />

            <StatCard
              label="En Quiebre"
              value={loading ? '...' : filteredProducts.filter(p => (p.currentStock || 0) <= 0 && (p.currentPending || 0) === 0 && (p.currentSales || 0) > 0).length}
              subtext="Sin Pedido / Con Venta"
              icon={Archive}
              color="text-rose-500"
              delay={0.4}
              active={showOnlyOutOfStock}
              onClick={() => {
                setShowOnlyOutOfStock(!showOnlyOutOfStock);
                setShowOnlyOutOfStockWithPending(false);
              }}
            />

            <StatCard
              label="Quiebre / Pedido"
              value={loading ? '...' : filteredProducts.filter(p => (p.currentStock || 0) <= 0 && (p.currentPending || 0) > 0).length}
              subtext="En camino / Sin Stock"
              icon={Truck}
              color="text-indigo-400"
              delay={0.5}
              active={showOnlyOutOfStockWithPending}
              onClick={() => {
                setShowOnlyOutOfStockWithPending(!showOnlyOutOfStockWithPending);
                setShowOnlyOutOfStock(false);
              }}
            />

            <StatCard
              label="Ventas"
              value={loading ? '...' : filteredProducts.reduce((sum, p) => sum + (p.currentSales || 0), 0).toLocaleString('es-BO')}
              subtext="Unidades vendidas"
              icon={TrendingUp}
              color="text-slate-400"
              delay={0.6}
            />
          </div >

          {/* Product Table */}
          <div className="inventory-table-shell bg-slate-900/40 border border-slate-800/50 rounded-3xl shadow-2xl backdrop-blur-sm relative flex-1 min-h-0 overflow-hidden">
            <div className="h-full overflow-x-scroll overflow-y-auto custom-scrollbar grid-scroll-x">
              <table className="transfer-sticky-scope w-full text-left border-collapse min-w-[1000px]">
                <thead className="sticky top-0 z-20 bg-slate-950/90 backdrop-blur-sm border-b border-slate-800">
                  <tr className="text-slate-500 text-[10px] uppercase tracking-[0.1em] font-black">
                    <th className="px-4 py-4 w-[90px]">Código</th>
                    <th className="px-4 py-4 cursor-pointer hover:text-indigo-400 group/h" onClick={() => toggleSort('name')}>
                      <div className="flex items-center gap-2">
                        Producto
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'name' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'name' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    <th className="px-4 py-4 cursor-pointer hover:text-indigo-400 group/h w-[100px]" onClick={() => toggleSort('provider')}>
                      <div className="flex items-center gap-2">
                        Proveedor
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'provider' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'provider' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[55px]" onClick={() => toggleSort('abc_category')}>
                      <div className="flex items-center justify-center gap-2" title="ABC Global">
                        <Globe size={14} className="opacity-50" />
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'abc_category' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'abc_category' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    {selectedWarehouseId && (
                      <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[55px]" onClick={() => toggleSort('abc_category_store' as any)}>
                        <div className="flex items-center justify-center gap-2" title="ABC Sucursal">
                          <Store size={14} className={cn("opacity-50", sortBy === 'abc_category_store' ? "text-indigo-500 opacity-100" : "text-indigo-400")} />
                          <div className="flex flex-col">
                            <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'abc_category_store' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                            {sortBy === 'abc_category_store' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                          </div>
                        </div>
                      </th>
                    )}
                    <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[75px]" onClick={() => toggleSort('currentStock')}>
                      <div className="flex items-center justify-center gap-2">
                        Stock
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'currentStock' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'currentStock' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[75px]" onClick={() => toggleSort('currentSales')}>
                      <div className="flex items-center justify-center gap-2">
                        Venta
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'currentSales' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'currentSales' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    {canViewCost && (
                      <>
                        <th className="px-4 py-4 text-center w-[75px]">Precio Costo</th>
                        <th className="px-4 py-4 text-center w-[75px]">Precio Venta</th>
                        <th className="px-4 py-4 text-center w-[85px]">Venta Total (Bs)</th>
                        <th className="px-4 py-4 text-center w-[85px]">Costo Total (Bs)</th>
                        <th className="px-4 py-4 text-center w-[70px]">Margen %</th>
                      </>
                    )}
                    <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[75px]" onClick={() => toggleSort('coverage')}>
                      <div className="flex items-center justify-center gap-2">
                        Cobert.
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'coverage' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'coverage' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    <th className="px-4 py-4 text-center cursor-pointer hover:text-indigo-400 group/h w-[75px]" onClick={() => toggleSort('currentPending')}>
                      <div className="flex items-center justify-center gap-2">
                        Pend.
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'currentPending' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'currentPending' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                    <th className="px-4 py-4 cursor-pointer hover:text-indigo-400 group/h w-[145px]" onClick={() => toggleSort('currentStatus')}>
                      <div className="flex items-center gap-2 justify-center">
                        Estado
                        <div className="flex flex-col">
                          <ArrowUpDown size={12} className={cn("transition-colors", sortBy === 'currentStatus' ? "text-indigo-500 opacity-100" : "opacity-30 group-hover/h:opacity-60")} />
                          {sortBy === 'currentStatus' && <div className="h-0.5 w-full bg-indigo-500 mt-0.5 rounded-full" />}
                        </div>
                      </div>
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/50">
                  {loading ? (
                    <tr><td colSpan={canViewCost ? 14 : 9} className="py-20 text-center"><RefreshCw className="animate-spin inline-block text-indigo-500" size={32} /></td></tr>
                  ) : (groupBy && groupedProducts) ? (
                    // Grouped Mode
                    Object.keys(groupedProducts).map(groupName => (
                      <React.Fragment key={groupName}>
                        {/* Group Header */}
                        <tr
                          onClick={() => toggleGroup(groupName)}
                          className="bg-slate-900/80 hover:bg-slate-800 transition-colors cursor-pointer border-b border-slate-800"
                        >
                          <td colSpan={canViewCost ? 14 : 9} className="px-6 py-3">
                            <div className="flex items-center gap-3">
                              <ChevronRight size={16} className={`text-slate-400 transition-transform ${expandedGroups[groupName] ? 'rotate-90' : ''}`} />
                              <span className="text-sm font-black text-white uppercase tracking-wider">{groupName}</span>
                              <span className="text-xs font-mono text-slate-500">({groupedProducts[groupName].length})</span>
                            </div>
                          </td>
                        </tr>
                        {/* Expanded Items */}
                        {expandedGroups[groupName] && groupedProducts[groupName].map(p => (
                          <ProductRow
                            key={p.id}
                            p={p}
                            setSelectedProduct={setSelectedProduct}
                            setActiveTooltip={handleTooltipAction}
                            selectedWarehouseId={selectedWarehouseId}
                            onAddProduct={handlePinProduct}
                            isPinned={selectedProductIds.includes(Number(p.id))}
                            salesPeriodDays={salesPeriodDays}
                            canViewCost={canViewCost}
                          />
                        ))}
                      </React.Fragment>
                    ))
                  ) : (
                    // Flat List (No Group)
                    <>
                      {filteredProducts.slice(0, displayLimit).map(p => (
                        <ProductRow
                          key={p.id}
                          p={p}
                          setSelectedProduct={setSelectedProduct}
                          setActiveTooltip={handleTooltipAction}
                          selectedWarehouseId={selectedWarehouseId}
                          onAddProduct={handlePinProduct}
                          isPinned={selectedProductIds.includes(Number(p.id))}
                          salesPeriodDays={salesPeriodDays}
                          canViewCost={canViewCost}
                        />
                      ))}
                      {filteredProducts.length > displayLimit && (
                        <tr>
                          <td colSpan={canViewCost ? 14 : 9} className="text-center py-6">
                            <button onClick={() => setDisplayLimit(l => l + 500)} className="text-indigo-400 hover:text-indigo-300 font-bold text-xs uppercase tracking-widest">
                              Cargar más ({filteredProducts.length - displayLimit} restantes)
                            </button>
                          </td>
                        </tr>
                      )}
                    </>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </main>
      ) : currentView === 'transfers' ? (
        /* Transfers Section */
        <main className="w-full mx-auto px-2 md:px-6 py-4 md:py-8 flex flex-col gap-4 md:gap-8 flex-1 min-h-0">
          {/* Header Bar */}
          <section className="bg-slate-900/40 border border-slate-800 p-3 md:p-6 rounded-3xl relative z-40 flex-none">
            <div className="relative z-30 flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-center gap-3 md:gap-4">
                <button
                  onClick={() => { setCurrentView('products'); setSelectedWarehouseId(null); setWarehouseColumnFilter('All'); }}
                  className="p-2 hover:bg-slate-800 rounded-xl transition-colors text-slate-400 hover:text-white"
                  title="Volver a Productos"
                >
                  <X size={20} />
                </button>
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-emerald-500/10 rounded-xl text-emerald-400">
                    <ArrowRightLeft size={24} />
                  </div>
                  <div>
                    <h2 className="text-xl md:text-2xl font-black text-white uppercase tracking-tight flex items-center gap-2 md:gap-3">
                      Gestión de Coberturas
                      <span className="text-[12px] md:text-[14px] font-black text-emerald-400 bg-emerald-500/10 px-2 md:px-3 py-0.5 rounded-full border border-emerald-500/20">
                        {transferFilteredProducts.length}
                      </span>
                    </h2>
                    <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">{transferTargetWarehouse ? 'Modo Traspaso' : 'Comparación de stock entre sucursales'}</p>
                  </div>
                </div>
              </div>

              {/* Header Actions */}
              <div className="relative z-30 flex flex-wrap items-center gap-2 md:gap-4">
                {/* Warehouse Column Filter Buttons */}
                {!transferTargetWarehouse && (
                  <div className="flex flex-wrap items-center gap-2 bg-slate-800/30 px-3 py-2 rounded-2xl border border-slate-700/50">
                    <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Mostrar:</span>
                    {allowedWarehouseColumnFilters.includes('All') && <button
                      onClick={() => handleWarehouseColumnFilterChange('TOTAL_ALL')}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'TOTAL_ALL' || warehouseColumnFilter === 'All'
                        ? 'bg-indigo-500 text-white shadow-lg shadow-indigo-500/20'
                        : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      Todas
                    </button>}
                    {allowedWarehouseColumnFilters.includes('NUBA') && <button
                      onClick={() => handleWarehouseColumnFilterChange('NUBA')}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'NUBA'
                        ? 'bg-emerald-500 text-white shadow-lg shadow-emerald-500/20'
                        : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      NUBA
                    </button>}
                    {allowedWarehouseColumnFilters.includes('TOTAL_NUBA') && <button
                      onClick={() => handleWarehouseColumnFilterChange('TOTAL_NUBA')}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'TOTAL_NUBA'
                        ? 'bg-emerald-700 text-white shadow-lg shadow-emerald-700/20'
                        : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      ∑ NUBA
                    </button>}
                    {allowedWarehouseColumnFilters.includes('EXPANDIA') && <button
                      onClick={() => handleWarehouseColumnFilterChange('EXPANDIA')}
                      disabled={companyWarehouseAvailability.EXPANDIA === 0}
                      title={companyWarehouseAvailability.EXPANDIA === 0 ? 'Sin sucursales cargadas en esta sincronizacion' : undefined}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'EXPANDIA'
                        ? 'bg-cyan-500 text-white shadow-lg shadow-cyan-500/20'
                        : companyWarehouseAvailability.EXPANDIA === 0
                          ? 'bg-slate-900/60 text-slate-600 cursor-not-allowed'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      Expandia
                    </button>}
                    {allowedWarehouseColumnFilters.includes('ATI') && <button
                      onClick={() => handleWarehouseColumnFilterChange('ATI')}
                      disabled={companyWarehouseAvailability.ATI === 0}
                      title={companyWarehouseAvailability.ATI === 0 ? 'Sin sucursales cargadas en esta sincronizacion' : undefined}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'ATI'
                        ? 'bg-teal-500 text-white shadow-lg shadow-teal-500/20'
                        : companyWarehouseAvailability.ATI === 0
                          ? 'bg-slate-900/60 text-slate-600 cursor-not-allowed'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      ATI
                    </button>}
                    {allowedWarehouseColumnFilters.includes('ANDYS') && <button
                      onClick={() => handleWarehouseColumnFilterChange('ANDYS')}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'ANDYS'
                        ? 'bg-amber-500 text-white shadow-lg shadow-amber-500/20'
                        : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      ANDYS/YY
                    </button>}
                    {allowedWarehouseColumnFilters.includes('TOTAL_ANDYS') && <button
                      onClick={() => handleWarehouseColumnFilterChange('TOTAL_ANDYS')}
                      className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'TOTAL_ANDYS'
                        ? 'bg-amber-700 text-white shadow-lg shadow-amber-700/20'
                        : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                        }`}
                    >
                      ∑ ANDYS
                    </button>}
                    {allowedWarehouseColumnFilters.includes('WAREHOME') && hasPedroPrivileges && (
                      <button
                        onClick={() => handleWarehouseColumnFilterChange('WAREHOME')}
                        disabled={companyWarehouseAvailability.WAREHOME === 0}
                        title={companyWarehouseAvailability.WAREHOME === 0 ? 'Sin sucursales cargadas en esta sincronizacion' : undefined}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${warehouseColumnFilter === 'WAREHOME'
                          ? 'bg-orange-500 text-white shadow-lg shadow-orange-500/20'
                          : companyWarehouseAvailability.WAREHOME === 0
                            ? 'bg-slate-900/60 text-slate-600 cursor-not-allowed'
                            : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        Adaptia
                      </button>
                    )}
                  </div>
                )}

                <div className={`flex items-center gap-2 px-3 py-2 rounded-2xl border ${darkMode ? 'bg-slate-800/30 border-slate-700/50' : 'bg-slate-100 border-slate-300'}`}>
                  <span className={`text-[9px] font-black uppercase tracking-wider ${darkMode ? 'text-slate-500' : 'text-slate-400'}`}>Extra:</span>
                  {(canViewAbc || canViewXyz) && (
                  <div className="relative">
                    <button
                      onClick={() => setAbcMenuOpen(o => !o)}
                      className={`flex items-center gap-1 px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${(visibleAbc.global || visibleAbc.filtro || visibleAbc.ventas || visibleAbc.margen || visibleAbc.xyz)
                        ? 'bg-indigo-500 text-white shadow-lg shadow-indigo-500/20'
                        : darkMode ? 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white' : 'bg-slate-200 text-slate-600 hover:bg-slate-300 hover:text-slate-900'
                        }`}
                      title="Elegir qué ABC mostrar"
                    >
                      ABC
                      <ChevronDown size={11} className={`transition-transform ${abcMenuOpen ? 'rotate-180' : ''}`} />
                    </button>
                    {abcMenuOpen && (
                      <>
                        <div className="fixed inset-0 z-40" onClick={() => setAbcMenuOpen(false)} />
                        {/* Panel temático: oscuro en dark, blanco en light. z-50 dentro de la fila z-30 → flota sobre los filtros. */}
                        <div className={`absolute z-50 mt-1 left-0 w-44 rounded-xl border shadow-2xl p-1.5 ${darkMode ? 'border-[#334155] bg-[#0f172a]' : 'border-slate-300 bg-white'}`}>
                          {ABC_CHIP_OPTS.filter(opt => opt.key === 'xyz' ? canViewXyz : canViewAbc).map(opt => {
                            const on = visibleAbc[opt.key]
                            return (
                              <button
                                key={opt.key}
                                onClick={() => setVisibleAbc(v => ({ ...v, [opt.key]: !v[opt.key] }))}
                                className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-lg text-left transition-colors ${darkMode ? 'hover:bg-[#1e293b]' : 'hover:bg-slate-100'}`}
                              >
                                <span className={`w-3.5 h-3.5 rounded border flex items-center justify-center shrink-0 ${on ? opt.box : (darkMode ? 'border-[#475569]' : 'border-slate-400')}`}>
                                  {on && <Check size={10} className="text-[#ffffff]" />}
                                </span>
                                <span className={`text-[10px] font-black uppercase tracking-wider ${on ? opt.color : (darkMode ? 'text-[#94a3b8]' : 'text-slate-700')}`}>{opt.label}</span>
                              </button>
                            )
                          })}
                        </div>
                      </>
                    )}
                  </div>
                  )}
                  <button
                    onClick={() => setShowExtraCoverage(!showExtraCoverage)}
                    className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showExtraCoverage
                      ? 'bg-emerald-500 text-white shadow-lg shadow-emerald-500/20'
                      : darkMode ? 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white' : 'bg-slate-200 text-slate-600 hover:bg-slate-300 hover:text-slate-900'
                      }`}
                  >
                    Cobert.
                  </button>
                  <div className={`relative flex items-center rounded-lg p-0.5 transition-all border ${showExtraSales
                    ? 'bg-cyan-950/40 border-cyan-500/30 shadow-[0_0_15px_rgba(6,182,212,0.15)]'
                    : darkMode ? 'bg-slate-800/50 border-transparent hover:bg-slate-800' : 'bg-slate-200 border-transparent hover:bg-slate-300'
                    }`}>
                    <button
                      onClick={() => setShowExtraSales(!showExtraSales)}
                      className={`px-3 py-1.5 rounded-md text-[9px] font-black uppercase tracking-wider transition-all ${showExtraSales
                        ? 'text-cyan-400 hover:text-cyan-300'
                        : darkMode ? 'text-slate-400 hover:text-white' : 'text-slate-600 hover:text-slate-900'
                        }`}
                    >
                      Ventas
                    </button>
                    <div className={`h-3.5 w-px mx-0.5 ${showExtraSales ? 'bg-cyan-500/30' : darkMode ? 'bg-slate-700' : 'bg-slate-400'}`}></div>
                    <div className="flex gap-0.5 pl-0.5">
                      {([30, 90, 180] as const).map(d => (
                        <button
                          key={d}
                          onClick={() => {
                            setSalesPeriodDaysDebounced(d);
                            setShowExtraSales(true);
                          }}
                          className={`px-2 py-1 rounded-md text-[8px] font-black transition-all ${(salesPeriodDays === d && !customRange)
                            ? (showExtraSales ? 'bg-cyan-500 text-white shadow-md shadow-cyan-500/20' : 'bg-slate-700 text-slate-300')
                            : (showExtraSales ? 'text-cyan-700 hover:text-cyan-400 hover:bg-cyan-900/50' : 'text-slate-500 hover:text-slate-300 hover:bg-slate-700/50')
                            }`}
                          title={`Mostrar ventas de ${d} dias`}
                        >
                          {d}d
                        </button>
                      ))}
                    </div>
                    {/* Flechita: rango de fechas personalizado (de tal a tal fecha) */}
                    <button
                      onClick={() => {
                        setRangeDraftFrom(customRange?.from || rangeDraftFrom)
                        setRangeDraftTo(customRange?.to || rangeDraftTo || todayLocalISO())
                        setShowSalesRangePicker(v => !v)
                      }}
                      className={`ml-0.5 flex items-center gap-0.5 px-1.5 py-1 rounded-md text-[8px] font-black transition-all ${customRange
                        ? 'bg-indigo-500 text-white shadow-md shadow-indigo-500/20'
                        : (showExtraSales ? 'text-cyan-700 hover:text-cyan-400 hover:bg-cyan-900/50' : 'text-slate-500 hover:text-slate-300 hover:bg-slate-700/50')}`}
                      title="Filtrar ventas por rango de fechas"
                    >
                      {customRange ? `${customRange.from.slice(5)}→${customRange.to.slice(5)}` : <CalendarClock size={11} />}
                      <ChevronDown size={9} className={`transition-transform ${showSalesRangePicker ? 'rotate-180' : ''}`} />
                    </button>
                    {showSalesRangePicker && (
                      <>
                        <div className="fixed inset-0 z-[55]" onClick={() => setShowSalesRangePicker(false)} />
                        <div className="absolute top-full right-0 mt-2 w-[260px] bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl z-[60] p-3 text-left" onClick={e => e.stopPropagation()}>
                          <div className="flex items-center gap-2 mb-2">
                            <CalendarClock size={13} className="text-indigo-400" />
                            <span className="text-[10px] font-black text-slate-200 uppercase tracking-wider">Rango de fechas</span>
                          </div>
                          <p className="text-[8px] text-slate-500 mb-2 leading-tight">Consulta ventas reales en vivo desde Odoo. Afecta Ventas, Cobertura y ABC.</p>
                          <label className="block text-[8px] font-black text-slate-400 uppercase tracking-wider mb-0.5">Desde</label>
                          <input type="date" value={rangeDraftFrom} max={todayLocalISO()} onChange={e => { const v = e.target.value; setRangeDraftFrom(v); if (v && rangeDraftTo && v > rangeDraftTo) setRangeDraftTo(todayLocalISO()) }}
                            className="w-full mb-2 px-2 py-1.5 rounded-lg bg-slate-800 border border-slate-700 text-[11px] text-slate-200 focus:border-indigo-500 outline-none" />
                          <label className="block text-[8px] font-black text-slate-400 uppercase tracking-wider mb-0.5">Hasta</label>
                          <input type="date" value={rangeDraftTo} min={rangeDraftFrom || undefined} max={todayLocalISO()} onChange={e => setRangeDraftTo(e.target.value)}
                            className="w-full mb-2 px-2 py-1.5 rounded-lg bg-slate-800 border border-slate-700 text-[11px] text-slate-200 focus:border-indigo-500 outline-none" />
                          {salesRangeError && <p className="text-[9px] text-rose-400 mb-2">{salesRangeError}</p>}
                          <div className="flex gap-2">
                            <button
                              onClick={() => {
                                // Catálogo completo cacheado, no la vista filtrada/visible en pantalla —
                                // un filtro activo (proveedor, búsqueda) no debe dejar productos fuera
                                // del rango consultado.
                                const fullCatalog = filterArchived(cacheProductsRef.current, showArchivedRef.current)
                                const ids = fullCatalog.map((p: any) => p.id).filter((x: any) => x != null)
                                // Salas visibles (columnas) + sucursal actual, expandiendo virtuales.
                                const whSet = new Set<number>()
                                ;(visibleWarehouses || []).forEach((w: any) => {
                                  if (Array.isArray(w._constituent_ids)) w._constituent_ids.forEach((cid: number) => whSet.add(cid))
                                  else if (w.id != null) whSet.add(w.id)
                                })
                                if (selectedWarehouseId != null) whSet.add(selectedWarehouseId)
                                applySalesRange(rangeDraftFrom, rangeDraftTo, ids, Array.from(whSet))
                              }}
                              disabled={salesRangeLoading || !rangeDraftFrom || !rangeDraftTo}
                              className="flex-1 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-40 disabled:cursor-not-allowed text-white text-[10px] font-black uppercase tracking-wider transition-colors"
                            >
                              {salesRangeLoading ? 'Cargando…' : 'Aplicar'}
                            </button>
                            {customRange && (
                              <button
                                onClick={() => { clearSalesRange(); setShowSalesRangePicker(false); }}
                                className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 text-[10px] font-black uppercase tracking-wider transition-colors"
                              >
                                Limpiar
                              </button>
                            )}
                          </div>
                        </div>
                      </>
                    )}
                  </div>
                  <button
                    onClick={() => setShowMinMax(!showMinMax)}
                    className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showMinMax
                      ? 'bg-blue-600 text-white shadow-lg shadow-blue-500/20 ring-1 ring-blue-400/30'
                      : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                      }`}
                  >
                    Min/Max
                  </button>
                  <button
                    onClick={() => setShowCalcMinMax(!showCalcMinMax)}
                    title="Mín/Máx CALCULADO (ATI-PA-INV-003), separado del nativo de Odoo"
                    className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showCalcMinMax
                      ? 'bg-teal-600 text-white shadow-lg shadow-teal-500/20 ring-1 ring-teal-400/30'
                      : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                      }`}
                  >
                    Mín/Máx Calc.
                  </button>
                  <button
                    onClick={() => setShowCalcSafetyStock(!showCalcSafetyStock)}
                    title="Stock de Seguridad CALCULADO (ATI-PA-INV-003)"
                    className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showCalcSafetyStock
                      ? 'bg-amber-600 text-white shadow-lg shadow-amber-500/20 ring-1 ring-amber-400/30'
                      : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                      }`}
                  >
                    Stock Seg.
                  </button>
                  <button
                    onClick={() => setShowPedidoTransito(!showPedidoTransito)}
                    className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showPedidoTransito
                      ? 'bg-orange-500 text-white shadow-lg shadow-orange-500/20'
                      : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                      }`}
                  >
                    Pedido/Tránsito
                  </button>
                  {canViewCost && (
                    <>
                      <button
                        onClick={() => setShowCost(!showCost)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showCost
                          ? 'bg-violet-500 text-white shadow-lg shadow-violet-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        Costo
                      </button>
                      <button
                        onClick={() => setShowSalePrice(!showSalePrice)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showSalePrice
                          ? 'bg-fuchsia-500 text-white shadow-lg shadow-fuchsia-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        P. Venta
                      </button>
                      <button
                        onClick={() => setShowMargin(!showMargin)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showMargin
                          ? 'bg-pink-500 text-white shadow-lg shadow-pink-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        Margen
                      </button>
                    </>
                  )}
                  {(warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS') && (
                    <>
                      <button
                        onClick={() => setShowListPrice(!showListPrice)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showListPrice
                          ? 'bg-cyan-500 text-white shadow-lg shadow-cyan-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        P. Lista
                      </button>
                      <button
                        onClick={() => setShowPrevListPrice(!showPrevListPrice)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showPrevListPrice
                          ? 'bg-blue-500 text-white shadow-lg shadow-blue-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        P. Anterior
                      </button>
                      <button
                        onClick={() => setShowPriceHistory(!showPriceHistory)}
                        className={`px-3 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${showPriceHistory
                          ? 'bg-amber-500 text-white shadow-lg shadow-amber-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                          }`}
                      >
                        F. Actualización
                      </button>
                    </>
                  )}

                </div>

                {/* Show All Products Toggle (Sync with main view) */}
                <button
                  onClick={() => setShowAllProducts(prev => !prev)}
                  title={showAllProducts ? 'Mostrando todos los productos. Click para filtrar solo activos.' : `Filtro activo: solo productos con ventas en últimos ${salesPeriodDays} días. Click para ver todos.`}
                  className={`flex items-center gap-2.5 px-4 py-2 rounded-2xl border transition-all duration-300 active:scale-95 shrink-0 ${
                    showAllProducts
                      ? 'bg-emerald-500/15 border-emerald-500/40 text-emerald-400 hover:bg-emerald-500/25 shadow-lg shadow-emerald-500/10'
                      : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <div className={`relative w-8 h-4.5 rounded-full transition-colors duration-300 ${showAllProducts ? 'bg-emerald-500' : 'bg-slate-600'}`}
                    style={{ width: '30px', height: '16px', borderRadius: '8px', flexShrink: 0 }}>
                    <div
                      className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                      style={{
                        width: '12px',
                        height: '12px',
                        left: showAllProducts ? '16px' : '2px'
                      }}
                    />
                  </div>
                  <span className="text-[10px] font-black uppercase tracking-widest">
                    {showAllProducts ? 'Mostrando todos' : 'Solo activos'}
                  </span>
                </button>

                {/* Show Archived Toggle (Sync with main view) */}
                <button
                  onClick={() => setShowArchived(prev => !prev)}
                  title={showArchived ? 'Mostrando productos archivados en Odoo. Click para ocultarlos.' : 'Productos archivados en Odoo ocultos. Click para mostrarlos.'}
                  className={`flex items-center gap-2.5 px-4 py-2 rounded-2xl border transition-all duration-300 active:scale-95 shrink-0 ${
                    showArchived
                      ? 'bg-amber-500/15 border-amber-500/40 text-amber-400 hover:bg-amber-500/25 shadow-lg shadow-amber-500/10'
                      : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <div className={`relative w-8 h-4.5 rounded-full transition-colors duration-300 ${showArchived ? 'bg-amber-500' : 'bg-slate-600'}`}
                    style={{ width: '30px', height: '16px', borderRadius: '8px', flexShrink: 0 }}>
                    <div
                      className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                      style={{
                        width: '12px',
                        height: '12px',
                        left: showArchived ? '16px' : '2px'
                      }}
                    />
                  </div>
                  <span className="text-[10px] font-black uppercase tracking-widest">
                    {showArchived ? 'Con archivados' : 'Sin archivados'}
                  </span>
                </button>

                <AnimatePresence mode="wait">
                  {transferTargetWarehouse && Object.values(transferQuantities).some(q => Number(q) > 0) && (
                    <motion.div
                      initial={{ opacity: 0, x: 20 }}
                      animate={{ opacity: 1, x: 0 }}
                      exit={{ opacity: 0, x: 20 }}
                      className="flex items-center gap-2"
                    >
                      <button
                        onClick={() => setTransferQuantities({})}
                        className="p-3 text-slate-500 hover:text-rose-400 transition-colors"
                        title="Limpiar todo"
                      >
                        <Trash2 size={18} />
                      </button>
                      <button
                        onClick={() => {
                          const itemsToTransfer = products
                            .filter(p => Number(transferQuantities[p.id] || 0) > 0)
                            .map(p => ({ product: p, qty: Number(transferQuantities[p.id]) }));

                          // Invertido: Pedir Stock (Destino = Actual, Origen = Dropdown)
                          const targetName = getWarehouseDisplayName(warehouses.find(w => w.id === selectedWarehouseId)) || 'Principal';
                          const sourceWh = warehouses.find(w => w.id === transferTargetWarehouse);

                          setTransferToConfirm({
                            items: itemsToTransfer,
                            fromName: getWarehouseDisplayName(sourceWh) || 'Origen',
                            toName: targetName,
                            fromId: transferTargetWarehouse!,
                            toId: selectedWarehouseId!
                          });
                        }}
                        className="bg-emerald-500/10 hover:bg-emerald-500 border border-emerald-500/30 text-emerald-400 hover:text-white font-black uppercase tracking-widest text-[11px] px-6 py-2.5 rounded-2xl shadow-lg transition-all active:scale-95 flex items-center gap-2"
                      >
                        <Check size={16} strokeWidth={3} />
                        Confirmar {Object.values(transferQuantities).filter(q => Number(q) > 0).length}
                      </button>
                    </motion.div>
                  )}
                </AnimatePresence>



                <button
                  onClick={() => setShowPendingModal(true)}
                  className="p-2.5 bg-slate-900 border border-slate-800 hover:border-emerald-500/50 hover:bg-emerald-500/5 text-slate-400 hover:text-emerald-400 rounded-xl transition-all flex items-center gap-2 relative group"
                  title="Ver traspasos en camino"
                >
                  <Truck size={18} />
                  <span className="text-[10px] font-black uppercase tracking-widest hidden sm:inline">En Camino</span>
                  {pendingTransfers.length > 0 && (
                    <span className="absolute -top-1 -right-1 w-4 h-4 bg-emerald-500 text-white text-[8px] font-black flex items-center justify-center rounded-full shadow-lg border border-slate-900 animate-pulse">
                      {pendingTransfers.length}
                    </span>
                  )}
                </button>
                <button
                  onClick={() => setShowHistoryModal(true)}
                  className="p-2.5 bg-slate-900 border border-slate-800 hover:border-indigo-500/50 hover:bg-indigo-500/5 text-slate-400 hover:text-indigo-400 rounded-xl transition-all flex items-center gap-2 relative group"
                  title="Ver historial de traspasos"
                >
                  <History size={18} />
                  <span className="text-[10px] font-black uppercase tracking-widest hidden sm:inline">Historial</span>
                </button>

                {transferTargetWarehouse && selectedWarehouseId && (
                  <button
                    onClick={() => setShowAnalysisConfirmModal(true)}
                    className="px-4 py-2.5 bg-indigo-600/90 hover:bg-indigo-600 border border-indigo-500/50 text-white rounded-xl transition-all flex items-center gap-2 relative group shadow-lg shadow-indigo-500/20"
                    title="Analizar situación de traspasos con IA"
                  >
                    <BrainCircuit size={18} className={cn(isAnalyzingTransfers && "animate-pulse")} />
                    <span className="text-[10px] font-black uppercase tracking-widest">Análisis IA</span>
                  </button>
                )}

                {/* Solo mostrar Análisis Global cuando hay 3+ sucursales Y no hay origen/destino seleccionado */}
                {warehouses.filter(w => w.id !== null).length >= 3 && !transferTargetWarehouse && (
                  <button
                    onClick={() => setShowGlobalAnalysisConfirmModal(true)}
                    className="px-4 py-2.5 bg-emerald-600/90 hover:bg-emerald-600 border border-emerald-500/50 text-white rounded-xl transition-all flex items-center gap-2 relative group shadow-lg shadow-emerald-500/20"
                    title="Analizar mejores traspasos desde TODAS las sucursales"
                  >
                    <BrainCircuit size={18} className={cn(isAnalyzingGlobalTransfers && "animate-pulse")} />
                    <span className="text-[10px] font-black uppercase tracking-widest">Análisis Global IA</span>
                  </button>
                )}
              </div>
            </div>

            {/* Filters & Search Bar */}
            <div className="mt-4 flex flex-wrap items-center gap-3">
              <MultiFilterDropdown
                label="Categoría"
                icon={ListFilter}
                values={selectedProductCategory}
                allCount={productCategories.find(c => c.name === 'All')?.count || 0}
                options={productCategories.filter(c => c.name !== 'All')}
                onChange={setSelectedProductCategory}
                isOpen={activeDropdown === 'category'}
                onToggle={() => setActiveDropdown(activeDropdown === 'category' ? 'none' : 'category')}
                variant="orange"
              />

              <MultiFilterDropdown
                label="Proveedor"
                icon={Users}
                values={selectedProvider}
                allCount={providers.find(p => p.name === 'All')?.count || 0}
                options={providers.filter(p => p.name !== 'All')}
                onChange={setSelectedProvider}
                isOpen={activeDropdown === 'provider'}
                onToggle={() => setActiveDropdown(activeDropdown === 'provider' ? 'none' : 'provider')}
                variant="emerald"
              />

              <MultiFilterDropdown
                label="Origen"
                icon={Globe}
                values={selectedOrigin}
                allCount={origins.find(o => o.name === 'All')?.count || 0}
                options={origins.filter(o => o.name !== 'All')}
                onChange={setSelectedOrigin}
                isOpen={activeDropdown === 'origin'}
                onToggle={() => setActiveDropdown(activeDropdown === 'origin' ? 'none' : 'origin')}
                variant="emerald"
              />

              <MultiFilterDropdown
                label="Análisis ABC"
                icon={BarChart3}
                values={selectedCategory}
                allCount={abcCategories.find(a => a.name === 'All')?.count || 0}
                options={abcCategories.filter(a => a.name !== 'All')}
                onChange={setSelectedCategory}
                isOpen={activeDropdown === 'abc'}
                onToggle={() => setActiveDropdown(activeDropdown === 'abc' ? 'none' : 'abc')}
                variant="indigo"
              />

              <MultiFilterDropdown
                label="Etiqueta"
                icon={Archive}
                values={selectedTag}
                allCount={productTags.find(t => t.name === 'All')?.count || 0}
                options={productTags.filter(t => t.name !== 'All')}
                onChange={setSelectedTag}
                isOpen={activeDropdown === 'tag'}
                onToggle={() => setActiveDropdown(activeDropdown === 'tag' ? 'none' : 'tag')}
                variant="amber"
              />

              {selectedWarehouseId && (
                <MultiFilterDropdown
                  label="ABC Sucursal"
                  icon={Store}
                  values={selectedCategoryStore}
                  allCount={abcStoreCategories.find(a => a.name === 'All')?.count || 0}
                  options={abcStoreCategories.filter(a => a.name !== 'All')}
                  onChange={setSelectedCategoryStore}
                  isOpen={activeDropdown === 'abc_store'}
                  onToggle={() => setActiveDropdown(activeDropdown === 'abc_store' ? 'none' : 'abc_store')}
                  variant="amber"
                />
              )}

              <MultiFilterDropdown
                label="Cobertura"
                icon={Clock}
                values={transferCoverageFilter}
                allCount={coverageOptions.find(o => o.name === 'All')?.count || 0}
                options={coverageFilterChoices}
                onChange={(values) => setTransferCoverageFilter(values as CoverageFilterOption[])}
                isOpen={activeDropdown === 'coverage'}
                onToggle={() => setActiveDropdown(activeDropdown === 'coverage' ? 'none' : 'coverage')}
                variant="cyan"
              />

              <DebouncedSearchInput
                value={transferSearchTerm}
                onChange={setTransferSearchTerm}
                placeholder={selectedProductIds.length > 0 ? "Buscar otro producto para agregar..." : "Buscar producto..."}
                icon={Search}
                focusColor="group-focus-within:text-emerald-400"
                className="w-full bg-slate-800/50 border border-slate-700/50 text-white pl-10 pr-4 py-2.5 rounded-2xl focus:outline-none focus:ring-2 focus:ring-emerald-500/50 focus:border-emerald-500/50 transition-all font-bold text-sm placeholder:text-slate-600"
                actionButton={userProfile.username.toLowerCase() === 'cami' && transferSearchTerm.trim() ? (
                  <button
                    type="button"
                    onClick={() => {
                      const term = transferSearchTerm.trim().toLowerCase();
                      if (term && !savedSearchTerms.includes(term)) {
                        setSavedSearchTerms(prev => [...prev, term]);
                      }
                      setTransferSearchTerm('');
                    }}
                    title="Agregar búsqueda y combinar resultados"
                    className="shrink-0 flex items-center gap-1.5 px-3 py-2 rounded-xl bg-emerald-500/20 border border-emerald-500/40 text-emerald-400 hover:bg-emerald-500/30 transition-all text-[10px] font-bold"
                  >
                    <Plus size={13} strokeWidth={3} />
                    Agregar
                  </button>
                ) : undefined}
              >
                {userProfile.username.toLowerCase() === 'cami' && savedSearchTerms.length > 0 && (
                  <div className="mt-2 flex flex-wrap gap-1.5">
                    {savedSearchTerms.map((term, i) => (
                      <span
                        key={i}
                        className="inline-flex items-center gap-1.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-2.5 py-1 text-[10px] font-bold text-emerald-300"
                      >
                        <Search size={9} />
                        {term}
                        <button
                          type="button"
                          onClick={() => setSavedSearchTerms(prev => prev.filter((_, idx) => idx !== i))}
                          className="rounded-full p-0.5 text-emerald-400 hover:text-white hover:bg-emerald-500/30 transition-colors"
                        >
                          <X size={9} />
                        </button>
                      </span>
                    ))}
                  </div>
                )}
              </DebouncedSearchInput>

              <AnimatePresence mode="wait">
                {selectedProductIds.length > 0 && (
                  <motion.button
                    initial={{ opacity: 0, scale: 0.8, x: 20 }}
                    animate={{ opacity: 1, scale: 1, x: 0 }}
                    exit={{ opacity: 0, scale: 0.8, x: 20 }}
                    onClick={handleClearSelection}
                    className="flex items-center gap-2 bg-red-500/10 hover:bg-red-600 border border-red-500/30 hover:border-red-500 text-red-500 hover:text-white px-4 py-2.5 rounded-2xl transition-all group active:scale-95 shadow-lg shadow-red-500/10"
                    title="Quitar todos los productos seleccionados"
                  >
                    <Trash2 size={16} className="transition-transform group-hover:scale-110" />
                    <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">Vaciar Lista</span>
                  </motion.button>
                )}
              </AnimatePresence>

              <AnimatePresence mode="wait">
                {hasActiveFilters && (
                  <motion.button
                    initial={{ opacity: 0, scale: 0.8, x: 20 }}
                    animate={{ opacity: 1, scale: 1, x: 0 }}
                    exit={{ opacity: 0, scale: 0.8, x: 20 }}
                    onClick={handleUserClearFilters}
                    className="flex items-center gap-2 bg-rose-500/10 hover:bg-rose-600 border border-rose-500/30 hover:border-rose-500 text-rose-500 hover:text-white px-4 py-2.5 rounded-2xl transition-all group active:scale-95 shadow-lg shadow-rose-500/10"
                    title="Limpiar todos los filtros"
                  >
                    <FilterX size={16} className="transition-transform group-hover:rotate-12" />
                    <span className="text-[10px] font-black uppercase tracking-widest">Limpiar filtros</span>
                  </motion.button>
                )}
              </AnimatePresence>
            </div>

          </section>

          {/* Products Comparison Table */}
          <div className="bg-slate-900/40 border border-slate-800/50 rounded-3xl shadow-2xl relative flex-1 min-h-0 overflow-hidden">
            <div className="h-full overflow-x-scroll overflow-y-auto custom-scrollbar grid-scroll-x">
              <table className="transfer-sticky-scope w-full text-left border-collapse min-w-[1000px]">
                <thead className="sticky top-0 z-30 bg-slate-950 border-b border-slate-800 shadow-xl">
                  <tr className="text-slate-500 text-[10px] uppercase tracking-[0.1em] font-black">
                    <th rowSpan={transferTargetWarehouse && !isTransferConsolidatedView ? 2 : 1} className="px-3 py-2 w-[80px] min-w-[80px] sticky left-0 bg-slate-950 z-40">Código</th>
                    <th rowSpan={transferTargetWarehouse && !isTransferConsolidatedView ? 2 : 1} className="px-3 py-2 w-[300px] min-w-[300px] md:w-[450px] md:min-w-[450px] sticky left-[80px] bg-slate-950 z-40 text-left">Producto</th>
                    {transferTargetWarehouse ? (
                      <>
                        {showExtraCoverage && (
                        <th rowSpan={!isTransferConsolidatedView ? 2 : 1} className="px-2 py-2 text-center w-[70px] min-w-[70px] bg-slate-950 cursor-pointer hover:bg-slate-900 group" onClick={() => handleTransferSort('origin_coverage')}>
                          <div className="flex flex-col items-center bg-cyan-500/5 py-1 rounded-lg relative">
                            <Clock size={12} className="mb-1 text-cyan-400/70" />
                            <span className="text-cyan-500/70">Cobert.</span>
                            {transferSortBy === 'origin_coverage' && (
                              <div className="absolute top-1 right-1 text-cyan-500">
                                {transferSortOrder === 'asc' ? <ArrowUp size={8} /> : <ArrowDown size={8} />}
                              </div>
                            )}
                          </div>
                        </th>
                        )}
                        {(() => {
                          // El banner debe abarcar exactamente las columnas que renderiza el cuerpo del origen
                          // (stock + extras según los toggles). El cuerpo NO colapsa por almacén destino,
                          // así que el header tampoco — antes desalineaba con destinos tipo ALMACEN VELARDE.
                          const colSpan = (showExtraSales ? 1 : 0) + 1 + (showExtraABC ? 1 : 0) + (showMinMax ? 1 : 0) + (showCost ? 1 : 0) + (showSalePrice ? 1 : 0) + (showMargin ? 1 : 0);
                          const totalWidth = (showExtraSales ? 70 : 0) + 140 + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0) + (showSalePrice ? 50 : 0) + (showMargin ? 55 : 0);
                          return (
                            <th colSpan={colSpan}
                              className="px-1 py-2 text-center bg-slate-950 transition-all duration-300 relative group"
                              style={{
                                width: totalWidth + 'px',
                                minWidth: totalWidth + 'px',
                                cursor: 'pointer'
                              }}
                              onClick={() => setShowTransferSourceDropdown(!showTransferSourceDropdown)}
                            >
                              <div className="flex flex-col items-center bg-cyan-600/20 hover:bg-cyan-600/30 transition-colors py-1.5 rounded-xl relative overflow-hidden px-2 ring-1 ring-cyan-500/20">
                                {/* Sorting controls overlay */}
                                <div className="absolute top-0 right-0 p-1 flex items-center gap-0.5 z-10">
                                  <div onClick={(e) => { e.stopPropagation(); handleTransferSort('origin_stock'); }} className="p-0.5 hover:bg-cyan-500/20 rounded cursor-pointer transition-colors" title="Ordenar por Stock">
                                    {transferSortBy === 'origin_stock' ? (
                                      transferSortOrder === 'asc' ? <ArrowUp size={8} className="text-cyan-400" /> : <ArrowDown size={8} className="text-cyan-400" />
                                    ) : (
                                      <ArrowUpDown size={8} className="text-cyan-500/30 hover:text-cyan-400" />
                                    )}
                                  </div>
                                  <div onClick={(e) => { e.stopPropagation(); handleTransferSort('origin_sales'); }} className="p-0.5 hover:bg-cyan-500/20 rounded cursor-pointer transition-colors" title="Ordenar por Ventas">
                                    {transferSortBy === 'origin_sales' ? (
                                      transferSortOrder === 'asc' ? <SortAsc size={8} className="text-cyan-400" /> : <TrendingUp size={8} className="text-cyan-400" />
                                    ) : (
                                      <TrendingUp size={8} className="text-cyan-500/30 hover:text-cyan-400" />
                                    )}
                                  </div>
                                </div>

                                <Store size={14} className="mb-0.5 text-cyan-400 group-hover:scale-110 transition-transform" />
                                <div className="flex items-center gap-1 text-cyan-300 group-hover:text-cyan-200">
                                  <span className="font-black border-b border-dashed border-cyan-500/30 whitespace-nowrap px-1 uppercase text-[9px]">
                                    {getWarehouseDisplayName(warehouses.find(w => w.id === transferTargetWarehouse))}
                                  </span>
                                  <ChevronDown size={10} className={`text-cyan-500/70 transition-transform ${showTransferSourceDropdown ? 'rotate-180' : ''}`} />
                                </div>
                                <span className="text-[7px] text-cyan-500 font-black uppercase tracking-widest mt-0.5">Surtidor (Origen)</span>
                              </div>

                              <AnimatePresence mode="wait">
                                {showTransferSourceDropdown && (
                                  <>
                                    <div className="fixed inset-0 z-[50]" onClick={(e) => { e.stopPropagation(); setShowTransferSourceDropdown(false); }}></div>
                                    <motion.div
                                      initial={{ opacity: 0, y: 10, scale: 0.95 }}
                                      animate={{ opacity: 1, y: 0, scale: 1 }}
                                      exit={{ opacity: 0, y: 10, scale: 0.95 }}
                                      className="absolute top-full mt-2 left-0 w-[220px] bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl z-[60] py-2 max-h-[300px] overflow-y-auto custom-scrollbar text-left"
                                      onClick={(e) => e.stopPropagation()}
                                    >
                                      <button
                                        onClick={() => {
                                          setTransferTargetWarehouse(null);
                                          setShowTransferSourceDropdown(false);
                                        }}
                                        className="w-full px-4 py-3 text-left hover:bg-slate-800 transition-colors flex items-center gap-3 border-b border-slate-800/50"
                                      >
                                        <X size={14} className="text-rose-400" />
                                        <span className="text-slate-300 font-medium text-xs">Quitar Origen</span>
                                      </button>
                                      {warehouses.filter(w =>
                                        w.id !== null &&
                                        w.id !== selectedWarehouseId &&
                                        matchesWarehouseColumnScope(w, warehouseColumnFilter)
                                      ).map(wh => (
                                        <button
                                          key={wh.id}
                                          onClick={() => {
                                            setTransferTargetWarehouse(wh.id);
                                            setShowTransferSourceDropdown(false);
                                          }}
                                          className={`w-full px-4 py-3 text-left hover:bg-slate-800 transition-colors flex items-center gap-3 ${transferTargetWarehouse === wh.id ? 'bg-slate-800/50' : ''}`}
                                        >
                                          <Store size={14} className={transferTargetWarehouse === wh.id ? 'text-cyan-400' : 'text-slate-500'} />
                                          <div className="flex flex-col">
                                            <span className={`text-xs font-bold ${transferTargetWarehouse === wh.id ? 'text-cyan-400' : 'text-slate-300'}`}>{getWarehouseDisplayName(wh)}</span>
                                          </div>
                                        </button>
                                      ))}
                                    </motion.div>
                                  </>
                                )}
                              </AnimatePresence>
                            </th>
                          );
                        })()}
                        <th rowSpan={!isTransferConsolidatedView ? 2 : 1} className="px-4 py-2 text-center w-[110px] bg-slate-950 cursor-pointer hover:bg-slate-900 group" onClick={() => handleTransferSort('transfer_qty')}>
                          <div className="flex flex-col items-center bg-slate-800/50 py-1 rounded-lg relative">
                            <ArrowRight size={12} className="mb-0.5 text-slate-400" />
                            <span className="text-slate-400">Cantidad</span>
                            {transferSortBy === 'transfer_qty' && (
                              <div className="absolute top-1 right-1 text-emerald-500">
                                {transferSortOrder === 'asc' ? <ArrowUp size={8} /> : <ArrowDown size={8} />}
                              </div>
                            )}
                          </div>
                        </th>
                        {(() => {
                          // Banner ancho de la SUCURSAL ACTUAL — espejo simétrico del ORIGEN.
                          // Una sola tarjeta que abarca stock + cobertura + extras (igual que el surtidor).
                          const extraCols = isSelectedWarehouseSimple ? 0 : ((showExtraSales ? 1 : 0) + (showExtraABC ? 1 : 0) + (showMinMax ? 1 : 0) + (showCost ? 1 : 0) + (showSalePrice ? 1 : 0) + (showMargin ? 1 : 0));
                          const colSpan = 1 /* stock */ + (showExtraCoverage ? 1 : 0) /* cobert reactiva */ + extraCols;
                          const totalWidth = 140 + (showExtraCoverage ? 70 : 0) + (isSelectedWarehouseSimple ? 0 : ((showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0) + (showSalePrice ? 50 : 0) + (showMargin ? 55 : 0)));
                          return (
                            <th colSpan={colSpan}
                              className="px-1 py-2 text-center bg-slate-950 cursor-pointer group relative sticky z-40"
                              style={{ ...getTransferStickyLeftStyle(0), width: totalWidth + 'px', minWidth: totalWidth + 'px' }}
                              onClick={() => setShowTransferDestDropdown(!showTransferDestDropdown)}
                            >
                          <div className="flex flex-col items-center bg-indigo-600/20 hover:bg-indigo-600/30 transition-colors py-1.5 rounded-xl relative overflow-hidden px-2 ring-1 ring-indigo-500/30 shadow-lg shadow-indigo-500/10">
                            {/* Sorting controls overlay */}
                            <div className="absolute top-0 right-0 p-1 flex items-center gap-0.5 z-10">
                              <div onClick={(e) => { e.stopPropagation(); handleTransferSort('dest_stock'); }} className="p-0.5 hover:bg-indigo-500/20 rounded cursor-pointer transition-colors" title="Ordenar por Stock">
                                {transferSortBy === 'dest_stock' ? (
                                  transferSortOrder === 'asc' ? <ArrowUp size={8} className="text-indigo-400" /> : <ArrowDown size={8} className="text-indigo-400" />
                                ) : (
                                  <ArrowUpDown size={8} className="text-indigo-500/30 hover:text-indigo-400" />
                                )}
                              </div>
                              <div onClick={(e) => { e.stopPropagation(); handleTransferSort('dest_sales'); }} className="p-0.5 hover:bg-indigo-500/20 rounded cursor-pointer transition-colors" title="Ordenar por Ventas">
                                {transferSortBy === 'dest_sales' ? (
                                  transferSortOrder === 'asc' ? <SortAsc size={8} className="text-indigo-400" /> : <TrendingUp size={8} className="text-indigo-400" />
                                ) : (
                                  <TrendingUp size={8} className="text-indigo-500/30 hover:text-indigo-400" />
                                )}
                              </div>
                              <div onClick={(e) => { e.stopPropagation(); handleTransferSort('dest_coverage'); }} className="p-0.5 hover:bg-indigo-500/20 rounded cursor-pointer transition-colors" title="Ordenar por Cobertura">
                                {transferSortBy === 'dest_coverage' ? (
                                  transferSortOrder === 'asc' ? <ArrowUp size={8} className="text-indigo-400" /> : <ArrowDown size={8} className="text-indigo-400" />
                                ) : (
                                  <Clock size={8} className="text-indigo-500/30 hover:text-indigo-400" />
                                )}
                              </div>
                            </div>

                            <Store size={14} className="mb-0.5 text-indigo-300 group-hover:scale-110 transition-transform" />
                            <div className="flex items-center gap-1 text-indigo-300 group-hover:text-indigo-200">
                              <span className="font-black border-b border-dashed border-indigo-500/30 whitespace-nowrap px-1 uppercase text-[9px]">
                                {getWarehouseDisplayName(warehouses.find(w => w.id === selectedWarehouseId)) || 'Principal'}
                              </span>
                              <ChevronDown size={10} className={`text-indigo-500/70 transition-transform ${showTransferDestDropdown ? 'rotate-180' : ''}`} />
                            </div>
                            <div className="flex items-center gap-1 mt-0.5">
                              <span className="flex w-1 h-1 rounded-full bg-indigo-400 animate-pulse"></span>
                              <span className="text-[7px] text-indigo-400 font-black uppercase tracking-widest">Sucursal Actual</span>
                            </div>
                          </div>

                          <AnimatePresence mode="wait">
                            {showTransferDestDropdown && (
                              <>
                                <div className="fixed inset-0 z-[50]" onClick={(e) => { e.stopPropagation(); setShowTransferDestDropdown(false); }}></div>
                                <motion.div
                                  initial={{ opacity: 0, y: 10, scale: 0.95 }}
                                  animate={{ opacity: 1, y: 0, scale: 1 }}
                                  exit={{ opacity: 0, y: 10, scale: 0.95 }}
                                  className="absolute top-full mt-2 left-0 w-[220px] bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl z-[60] py-2 max-h-[300px] overflow-y-auto custom-scrollbar text-left"
                                  onClick={(e) => e.stopPropagation()}
                                >
                                  {visibleWarehouses.map(wh => (
                                    <button
                                      key={wh.id}
                                      onClick={() => {
                                        setSelectedWarehouseId(wh.id);
                                        setShowTransferDestDropdown(false);
                                      }}
                                      className={`w-full text-left px-4 py-2.5 text-[10px] font-bold transition-colors flex items-center gap-2
                                         ${selectedWarehouseId === wh.id ? 'bg-indigo-500/10 text-indigo-400' : 'text-slate-400 hover:bg-slate-800 hover:text-white'}
                                       `}
                                    >
                                      <Store size={12} className={selectedWarehouseId === wh.id ? 'text-indigo-500' : 'opacity-50'} />
                                      {getWarehouseDisplayName(wh)}
                                    </button>
                                  ))}
                                </motion.div>
                              </>
                            )}
                          </AnimatePresence>
                            </th>
                          );
                        })()}
                      </>
                    ) : (
                      <>
                        {!isTransferConsolidatedView && (
                          <>
                            <th
                              className="px-2 py-2 text-center w-[70px] min-w-[70px] sticky bg-slate-950 z-40 cursor-pointer hover:bg-slate-900 group"
                              onClick={() => handleTransferSort('dest_coverage')}
                              style={getTransferStickyLeftStyle(0)}
                            >
                              <div className="light-contrast-mini-card flex flex-col items-center bg-indigo-500/5 py-1 rounded-lg relative">
                                <Clock size={12} className="light-contrast-mini-icon mb-1 text-indigo-400/70" />
                                <span className="light-contrast-mini-label text-indigo-500/70">Cobert.</span>
                                {transferSortBy === 'dest_coverage' && (
                                  <div className="absolute top-1 right-1 text-indigo-500">
                                    {transferSortOrder === 'asc' ? <ArrowUp size={8} /> : <ArrowDown size={8} />}
                                  </div>
                                )}
                              </div>
                            </th>
                            <th
                              className="px-2 py-2 text-center w-[100px] min-w-[100px] sticky bg-slate-950 z-40"
                              style={getTransferStickyLeftStyle(70)}
                            >
                              <div className="light-contrast-current-branch flex flex-col items-center bg-indigo-500/20 py-1.5 rounded-xl ring-1 ring-indigo-500/30 shadow-lg shadow-indigo-500/5 relative overflow-hidden group">
                                <div className="absolute inset-0 bg-gradient-to-b from-indigo-500/10 to-transparent opacity-50"></div>
                                <Store size={14} className="light-contrast-current-branch-icon mb-1 text-indigo-300 relative z-10" />
                                <span className="light-contrast-current-branch-name text-indigo-200 text-[10px] font-black relative z-10 drop-shadow-sm truncate max-w-full px-1">
                                  {selectedWarehouseName || 'Principal'}
                                </span>
                                <div className="flex items-center gap-1 mt-0.5 relative z-10">
                                  <span className="flex w-1 h-1 rounded-full bg-indigo-400 animate-pulse"></span>
                                  <span className="light-contrast-current-branch-caption text-[7px] text-indigo-400/90 uppercase font-black tracking-widest">Sucursal Actual</span>
                                </div>
                              </div>
                            </th>
                            {!isSelectedWarehouseSimple && showExtraSales && (
                              <th
                                className="px-1 py-2 text-center min-w-[52px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.sales)}
                              >
                                <div className="flex flex-col items-center">
                                  <span className="text-[7px] font-black text-cyan-400 uppercase tracking-tighter">VTA</span>
                                  <span className="text-[6px] text-cyan-700">{salesPeriodDays}d</span>
                                </div>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showExtraCoverage && (
                              <th
                                className="px-1 py-2 text-center min-w-[55px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.coverage)}
                              >
                                <div className="flex flex-col items-center">
                                  <span className="text-[7px] font-black text-emerald-400 uppercase tracking-tighter">COV</span>
                                  <span className="text-[6px] text-emerald-800">días</span>
                                </div>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showExtraABC && (
                              <th
                                className="px-1 py-2 text-center min-w-[48px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.abc)}
                              >
                                <span className="light-contrast-colhead light-contrast-colhead-abc text-[7px] font-black text-indigo-400 uppercase tracking-tighter">ABC</span>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showMinMax && (
                              <th
                                className="px-1 py-2 text-center min-w-[58px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.minMax)}
                              >
                                <span className="light-contrast-chip light-contrast-colhead light-contrast-colhead-minmax text-[7px] font-black text-slate-400 uppercase tracking-tighter">MIN/MAX</span>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showCost && (
                              <th
                                className="px-1 py-2 text-center min-w-[50px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.cost)}
                              >
                                <span className="light-contrast-colhead light-contrast-colhead-cost text-[7px] font-black text-violet-400 uppercase tracking-tighter">COSTO (Bs.)</span>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showSalePrice && (
                              <th
                                className="px-1 py-2 text-center min-w-[50px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.salePrice)}
                              >
                                <span className="light-contrast-colhead light-contrast-colhead-price text-[7px] font-black text-violet-400 uppercase tracking-tighter">PRECIO (Bs.)</span>
                              </th>
                            )}
                            {!isSelectedWarehouseSimple && showMargin && (
                              <th
                                className="px-1 py-2 text-center min-w-[55px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.margin)}
                              >
                                <span className="light-contrast-colhead light-contrast-colhead-margin text-[7px] font-black text-violet-400 uppercase tracking-tighter">MARGEN %</span>
                              </th>
                            )}
                            {false && !isSelectedWarehouseSimple && showListPrice && (
                              <th
                                className="px-1 py-2 text-center min-w-[50px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.listPrice)}
                              >
                                <span className="text-[7px] font-black text-cyan-400 uppercase tracking-tighter">P. Lista</span>
                              </th>
                            )}
                            {false && !isSelectedWarehouseSimple && showPrevListPrice && (
                              <th
                                className="px-1 py-2 text-center min-w-[50px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.prevListPrice)}
                              >
                                <span className="text-[7px] font-black text-blue-400 uppercase tracking-tighter">P. Ant.</span>
                              </th>
                            )}
                            {false && !isSelectedWarehouseSimple && showPriceHistory && (
                              <th
                                className="px-1 py-2 text-center min-w-[60px] bg-slate-950 sticky z-40"
                                style={getTransferStickyLeftStyle(currentBranchStickyOffsets.priceHistory)}
                              >
                                <span className="text-[7px] font-black text-amber-400 uppercase tracking-tighter">F. Act.</span>
                              </th>
                            )}
                          </>
                        )}
                        {isTransferConsolidatedView && (
                          <React.Fragment key="consolidated-header">
                            {(() => { const camiHdr = userProfile.username?.toLowerCase() === 'cami'; return (
                            <th
                              className={`px-2 py-3 text-center w-[85px] min-w-[85px] border-l-2 relative overflow-hidden sticky z-40 ${camiHdr ? 'cursor-pointer group/totg' : ''} ${warehouseColumnFilter === 'TOTAL_ALL' ? 'bg-slate-950 border-indigo-500/40' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'bg-slate-950 border-emerald-500/40' : 'bg-slate-950 border-amber-500/40'}`}
                              style={getTransferStickyLeftStyle(0)}
                              onClick={camiHdr ? () => handleTransferSort('total_consolidated_stock') : undefined}
                            >
                              <div className={`absolute inset-0 opacity-30 ${warehouseColumnFilter === 'TOTAL_ALL' ? 'bg-gradient-to-b from-indigo-500/20 to-transparent' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'bg-gradient-to-b from-emerald-500/20 to-transparent' : 'bg-gradient-to-b from-amber-500/20 to-transparent'}`}></div>
                              <div className="flex flex-col items-center relative z-10">
                                <TrendingUp size={14} className={`mb-1 ${warehouseColumnFilter === 'TOTAL_ALL' ? 'text-indigo-400' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-400' : 'text-amber-400'}`} />
                                <span className={`text-[10px] font-black uppercase tracking-widest leading-none ${warehouseColumnFilter === 'TOTAL_ALL' ? 'text-indigo-300 drop-shadow-[0_0_5px_rgba(99,102,241,0.5)]' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-300 drop-shadow-[0_0_5px_rgba(52,211,153,0.5)]' : 'text-amber-300 drop-shadow-[0_0_5px_rgba(251,191,36,0.5)]'}`}>
                                  {warehouseColumnFilter === 'TOTAL_ALL' ? 'TOTAL GLOBAL' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'TOTAL NUBA' : 'TOTAL ANDYS'}
                                </span>
                                <div className={`mt-1.5 px-2 py-0.5 rounded-full text-[7px] font-black text-white ${warehouseColumnFilter === 'TOTAL_ALL' ? 'bg-indigo-500 shadow-[0_0_10px_rgba(99,102,241,0.4)]' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'bg-emerald-500 shadow-[0_0_10px_rgba(16,185,129,0.4)]' : 'bg-amber-500 shadow-[0_0_10px_rgba(245,158,11,0.4)]'}`}>CONSOLIDADO</div>
                                {camiHdr && <div className="mt-1">{transferSortBy === 'total_consolidated_stock' ? (transferSortOrder === 'asc' ? <ArrowUp size={9} className="text-cyan-400" /> : <ArrowDown size={9} className="text-cyan-400" />) : <ArrowUpDown size={9} className="text-white/20 group-hover/totg:text-white/50" />}</div>}
                              </div>
                            </th>
                            ); })()}
                            {showExtraSales && <th className="px-2 py-3 text-center w-[52px] min-w-[52px] border-b border-white/5 sticky z-40 bg-slate-950 cursor-pointer group/vtat" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.sales)} onClick={() => handleTransferSort('total_consolidated_sales')}><div className="flex flex-col items-center gap-0.5"><span className="text-[8px] font-black text-white/90 uppercase tracking-tighter">VTA T</span><span className={`text-[6px] font-bold ${warehouseColumnFilter === 'TOTAL_ALL' ? 'text-indigo-500' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-500' : 'text-amber-500'}`}>{salesPeriodDays} DÍAS</span>{transferSortBy === 'total_consolidated_sales' ? (transferSortOrder === 'asc' ? <ArrowUp size={8} className="text-cyan-400" /> : <ArrowDown size={8} className="text-cyan-400" />) : <ArrowUpDown size={8} className="text-white/20 group-hover/vtat:text-white/50" />}</div></th>}
                            {showExtraCoverage && <th className="px-2 py-3 text-center w-[55px] min-w-[55px] border-b border-white/5 sticky z-40 bg-slate-950 cursor-pointer group/covt" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.coverage)} onClick={() => handleTransferSort('total_consolidated_cov')}><div className="flex flex-col items-center gap-0.5"><span className="text-[8px] font-black text-white/90 uppercase tracking-tighter">COV T</span><span className={`text-[6px] font-bold ${warehouseColumnFilter === 'TOTAL_ALL' ? 'text-indigo-500' : warehouseColumnFilter === 'TOTAL_NUBA' ? 'text-emerald-500' : 'text-amber-500'}`}>GLOBAL</span>{camiCovTAvg != null && <span className="text-[8px] font-black text-emerald-400 leading-none" title="Promedio de cobertura (meses) de los productos en pantalla">Ø {(camiCovTAvg / 30).toFixed(1)}m</span>}{transferSortBy === 'total_consolidated_cov' ? (transferSortOrder === 'asc' ? <ArrowUp size={8} className="text-cyan-400" /> : <ArrowDown size={8} className="text-cyan-400" />) : <ArrowUpDown size={8} className="text-white/20 group-hover/covt:text-white/50" />}</div></th>}
                            {showExtraABC && <th className="px-2 py-3 text-center w-[48px] min-w-[48px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.abc)}><span className="text-[8px] font-black text-white/90 uppercase tracking-tighter">ABC T</span></th>}
                            {showExtraXYZ && <th className="px-2 py-3 text-center w-[48px] min-w-[48px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.xyz)}><span className="text-[8px] font-black text-white/90 uppercase tracking-tighter">XYZ</span></th>}
                            {showMinMax && <th className="px-2 py-3 text-center w-[58px] min-w-[58px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.minMax)}><span className="text-[8px] font-black text-white/90 uppercase tracking-tighter">M/M T</span></th>}
                            {showCost && <th className="px-2 py-3 text-center w-[50px] min-w-[50px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.cost)}><span className="text-[8px] font-black text-violet-400 uppercase tracking-tighter">C. T</span></th>}
                            {showSalePrice && <th className="px-2 py-3 text-center w-[50px] min-w-[50px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.salePrice)}><span className="text-[8px] font-black text-violet-400 uppercase tracking-tighter">P. T</span></th>}
                            {showMargin && <th className="px-2 py-3 text-center w-[55px] min-w-[55px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.margin)}><span className="text-[8px] font-black text-violet-400 uppercase tracking-tighter">M. T</span></th>}
                            {showListPrice && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS') && <th className="px-2 py-3 text-center w-[50px] min-w-[50px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.listPrice)}><span className="text-[8px] font-black text-cyan-400 uppercase tracking-tighter">P.Lista</span></th>}
                            {showPrevListPrice && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS') && <th className="px-2 py-3 text-center w-[50px] min-w-[50px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.prevListPrice)}><span className="text-[8px] font-black text-blue-400 uppercase tracking-tighter">P.Ant</span></th>}
                            {showPriceHistory && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS') && <th className="px-2 py-3 text-center w-[60px] min-w-[60px] border-b border-white/5 sticky z-40 bg-slate-950" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.priceHistory)}><span className="text-[8px] font-black text-amber-400 uppercase tracking-tighter">F.Act</span></th>}
                            <th className="p-0 w-[2px] min-w-[2px] sticky z-40 pointer-events-none bg-transparent" style={getTransferStickyLeftStyle(currentBranchConsolidatedStickyOffsets.end)}></th>
                          </React.Fragment>
                        )}
                        {visibleWarehouses.map(wh => {
                          const whNameUp = (wh.name || '').toUpperCase();
                          const isSimple = isSimpleWarehouseName(whNameUp);
                          const isVirtualWh = !!(wh as any)._is_virtual;
                          return (
                            <React.Fragment key={wh.id}>
                              <th className={`px-2 py-2 text-center min-w-[90px] transition-colors border-l border-slate-800/50 group relative overflow-hidden ${isVirtualWh ? 'cursor-default' : 'cursor-pointer hover:bg-slate-800'}`}
                                onClick={() => !isVirtualWh && setTransferTargetWarehouse(wh.id)}
                                title={isVirtualWh ? wh.name : "Haz clic para solicitar traspaso desde esta sucursal"}
                              >
                                <div className={`absolute inset-x-0 top-0 h-0.5 transition-colors ${isVirtualWh ? 'bg-orange-500/30' : 'bg-slate-700/50 group-hover:bg-emerald-500/50'}`}></div>
                                <div className="flex flex-col items-center py-1">
                                  <Store size={11} className={`mb-0.5 transition-colors ${isVirtualWh ? 'text-orange-500/60' : 'text-slate-600 group-hover:text-emerald-400'}`} />
                                  <span className="text-[8px] font-black text-slate-500 group-hover:text-slate-300 text-center leading-tight max-w-[80px] mb-1 uppercase tracking-tighter transition-colors">{getWarehouseDisplayName(wh)}</span>
                                  <div className={`flex items-center gap-1 px-1.5 py-0.5 rounded-md border transition-all ${isVirtualWh ? 'bg-orange-500/10 border-orange-500/20' : 'bg-slate-800/50 border-slate-700/30 group-hover:border-emerald-500/30'}`}>
                                    <span className={`text-[7px] font-black uppercase tracking-tighter ${isVirtualWh ? 'text-orange-400/70' : 'text-slate-400 group-hover:text-emerald-300'}`}>STOCK</span>
                                  </div>
                                  {!isVirtualWh && (
                                    <div className="mt-1 flex items-center gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                                      <PlusCircle size={8} className="text-emerald-500" />
                                      <span className="text-[6px] text-emerald-500 uppercase font-black tracking-widest">Pedir</span>
                                    </div>
                                  )}
                                </div>
                              </th>
                              {!isSimple && showPedidoTransito && (
                                <th className="px-1 py-2 text-center min-w-[48px] bg-orange-950/20">
                                  <span className="text-[7px] font-black text-orange-400 uppercase tracking-tighter">Pedido</span>
                                </th>
                              )}
                              {!isSimple && showPedidoTransito && (
                                <th className="px-1 py-2 text-center min-w-[48px] bg-orange-950/10">
                                  <span className="text-[7px] font-black text-orange-300 uppercase tracking-tighter">Tránsito</span>
                                </th>
                              )}
                              {(!isSimple || userProfile.username?.toLowerCase() === 'cami') && showExtraSales && (
                                <th className="px-1 py-2 text-center min-w-[52px] bg-cyan-950/30">
                                  <div className="flex flex-col items-center">
                                    <span className="text-[7px] font-black text-cyan-400 uppercase tracking-tighter">VTA</span>
                                    <span className="text-[6px] text-cyan-700">{salesPeriodDays}d</span>
                                  </div>
                                </th>
                              )}
                              {!isSimple && showExtraCoverage && (
                                <th className="px-1 py-2 text-center min-w-[48px] bg-emerald-950/30">
                                  <div className="flex flex-col items-center">
                                    <span className="text-[7px] font-black text-emerald-400 uppercase tracking-tighter">COV</span>
                                    <span className="text-[6px] text-emerald-800">días</span>
                                  </div>
                                </th>
                              )}
                              {!isSimple && showExtraABC && (
                                <th className="px-1 py-2 text-center min-w-[48px] bg-indigo-950/30">
                                  <span className="light-contrast-colhead light-contrast-colhead-abc text-[7px] font-black text-indigo-400 uppercase tracking-tighter">ABC</span>
                                </th>
                              )}
                              {!isSimple && showMinMax && (
                                <th className="px-1 py-2 text-center min-w-[58px] bg-slate-800/20">
                                  <span className="light-contrast-chip light-contrast-colhead light-contrast-colhead-minmax text-[7px] font-black text-slate-400 uppercase tracking-tighter">MIN/MAX</span>
                                </th>
                              )}
                              {!isSimple && showCalcMinMax && (
                                <th className="px-1 py-2 text-center min-w-[58px] bg-teal-950/20">
                                  <span className="text-[7px] font-black text-teal-400 uppercase tracking-tighter">MÍN/MÁX CALC.</span>
                                </th>
                              )}
                              {!isSimple && showCalcSafetyStock && (
                                <th className="px-1 py-2 text-center min-w-[50px] bg-amber-950/20">
                                  <span className="text-[7px] font-black text-amber-400 uppercase tracking-tighter">STOCK SEG.</span>
                                </th>
                              )}
                              {!isSimple && showCost && (
                                <th className="px-1 py-2 text-center min-w-[50px] bg-violet-950/20">
                                  <span className="light-contrast-colhead light-contrast-colhead-cost text-[7px] font-black text-violet-400 uppercase tracking-tighter">COSTO</span>
                                </th>
                              )}
                              {!isSimple && showSalePrice && (
                                <th className="px-1 py-2 text-center min-w-[50px] bg-fuchsia-950/20">
                                  <span className="text-[7px] font-black text-fuchsia-400 uppercase tracking-tighter">PRECIO</span>
                                </th>
                              )}
                              {!isSimple && showMargin && (
                                <th className="px-1 py-2 text-center min-w-[55px] bg-pink-950/20">
                                  <span className="text-[7px] font-black text-pink-400 uppercase tracking-tighter">MARGEN %</span>
                                </th>
                              )}
                              {/* P.Lista/P.Ant/F.Act solo en columna TOTAL, no en salas individuales */}
                            </React.Fragment>
                          );
                        })}
                        {showCalcMinMax && (
                          <th className="px-1 py-2 text-center min-w-[58px] bg-teal-950/30 border-l border-teal-800/30">
                            <span className="text-[7px] font-black text-teal-400 uppercase tracking-tighter">MÍN/MÁX CALC. T</span>
                          </th>
                        )}
                        {showCalcSafetyStock && (
                          <th className="px-1 py-2 text-center min-w-[50px] bg-amber-950/30">
                            <span className="text-[7px] font-black text-amber-400 uppercase tracking-tighter">STOCK SEG. T</span>
                          </th>
                        )}
                      </>
                    )}


                  </tr>
                  {transferTargetWarehouse && !isTransferConsolidatedView && (() => {
                    return (
                      <tr className="text-slate-500 text-[8px] uppercase tracking-tighter font-black bg-slate-950 border-b border-slate-800/60">
                        {/* Etiquetas de columnas del SURTIDOR (ORIGEN) */}
                        <th className="px-1 py-1 text-center w-[140px] min-w-[140px] bg-slate-950"><span className="text-cyan-400">STOCK</span></th>
                        {showExtraSales && <th className="px-1 py-1 text-center min-w-[70px] bg-slate-950"><span className="text-cyan-400">VTA {salesPeriodDays}d</span></th>}
                        {showExtraABC && <th className="px-1 py-1 text-center min-w-[70px] bg-slate-950"><span className="text-indigo-400">ABC</span></th>}
                        {showMinMax && <th className="px-1 py-1 text-center min-w-[90px] bg-slate-950"><span className="text-slate-400">MIN/MAX</span></th>}
                        {showCost && <th className="px-1 py-1 text-center min-w-[50px] bg-slate-950"><span className="text-violet-400">COSTO</span></th>}
                        {showSalePrice && <th className="px-1 py-1 text-center min-w-[50px] bg-slate-950"><span className="text-violet-400">PRECIO</span></th>}
                        {showMargin && <th className="px-1 py-1 text-center min-w-[55px] bg-slate-950"><span className="text-violet-400">MARGEN</span></th>}
                        {/* Etiquetas de columnas de la SUCURSAL ACTUAL (destino) */}
                        <th className="px-1 py-1 text-center w-[140px] min-w-[140px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(0)}><span className="text-indigo-400">STOCK</span></th>
                        {showExtraCoverage && <th className="px-1 py-1 text-center w-[70px] min-w-[70px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140)}><span className="text-indigo-400">COBERT.</span></th>}
                        {!isSelectedWarehouseSimple && showExtraSales && <th className="px-1 py-1 text-center min-w-[70px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0))}><span className="text-cyan-400">VTA {salesPeriodDays}d</span></th>}
                        {!isSelectedWarehouseSimple && showExtraABC && <th className="px-1 py-1 text-center min-w-[70px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0))}><span className="text-indigo-400">ABC</span></th>}
                        {!isSelectedWarehouseSimple && showMinMax && <th className="px-1 py-1 text-center min-w-[90px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0))}><span className="text-slate-400">MIN/MAX</span></th>}
                        {!isSelectedWarehouseSimple && showCost && <th className="px-1 py-1 text-center min-w-[50px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0))}><span className="text-violet-400">COSTO (Bs.)</span></th>}
                        {!isSelectedWarehouseSimple && showSalePrice && <th className="px-1 py-1 text-center min-w-[50px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0))}><span className="text-violet-400">PRECIO (Bs.)</span></th>}
                        {!isSelectedWarehouseSimple && showMargin && <th className="px-1 py-1 text-center min-w-[55px] bg-slate-950 sticky z-40" style={getTransferStickyLeftStyle(140 + (showExtraCoverage ? 70 : 0) + (showExtraSales ? 70 : 0) + (showExtraABC ? 70 : 0) + (showMinMax ? 90 : 0) + (showCost ? 50 : 0) + (showSalePrice ? 50 : 0))}><span className="text-violet-400">MARGEN %</span></th>}
                      </tr>
                    );
                  })()}
                </thead>
                <tbody>
                  {(() => {
const _cbso = getTransferCurrentBranchExtraStickyOffsets({ showExtraSales, showExtraCoverage, showExtraABC, showAbcFilter: false, showExtraXYZ, showMinMax, showCost, showSalePrice, showMargin, showListPrice, showPrevListPrice, showPriceHistory });
const _csso = getTransferConsolidatedStickyOffsets({ showExtraSales, showExtraCoverage, showExtraABC, showAbcFilter: false, showExtraXYZ, showMinMax, showCost, showSalePrice, showMargin, showListPrice, showPrevListPrice, showPriceHistory });
                    return sortedTransferProducts.slice(0, displayLimitTransfer).map((p: any, idx: number) => (
                      <TransferRow
                        key={p.id}
                        index={idx}
                        p={p}
                        sourceStock={p.stock_by_wh?.[selectedWarehouseId!] || 0}
                        transferTargetWarehouse={transferTargetWarehouse}
                        transferQty={Number(transferQuantities[p.id] || 0)}
                        setTransferQuantities={setTransferQuantities}
                        selectedWarehouseId={selectedWarehouseId}
                        warehouses={warehouses}
                        setTransferTargetWarehouse={setTransferTargetWarehouse}
                        warehouseColumnFilter={warehouseColumnFilter}
                        visibleWarehouses={visibleWarehouses}
                        suggestion={transferSuggestions.find(s => s.id === p.id) || transferOpportunities.find(o => o.id === p.id)}
                        isOpportunity={transferOpportunities.some(o => o.id === p.id)}
                        setActiveTooltip={handleTooltipAction}
                        currentView={currentView}
                        showExtraABC={showExtraABC}
                        showExtraCoverage={showExtraCoverage}
                        showExtraSales={showExtraSales}
                        showMinMax={showMinMax}
                        showCalcMinMax={showCalcMinMax}
                        showCalcSafetyStock={showCalcSafetyStock}
                        showCost={showCost}
                        showSalePrice={showSalePrice}
                        showMargin={showMargin}
                        showListPrice={showListPrice && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS')}
                        showPrevListPrice={showPrevListPrice && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS')}
                        showPriceHistory={showPriceHistory && (warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS')}
                        showPedidoTransito={showPedidoTransito}
                        salesPeriodDays={salesPeriodDays}
                        consolidatedView={warehouseColumnFilter === 'TOTAL_NUBA' || warehouseColumnFilter === 'TOTAL_ANDYS' || warehouseColumnFilter === 'TOTAL_ALL'}
                        consolidatedAbcByProduct={consolidatedAbcByProduct}
                        filterAbcByProduct={filterAbcByProduct}
                        xyzByProduct={xyzScopeByProduct}
                        showAbcFilter={abcFilterActive}
                        visibleAbc={visibleAbc}
                        showExtraXYZ={showExtraXYZ}
                        currentBranchStickyOffsets={_cbso}
                        consolidatedStickyOffsets={_csso}
                        onAddProduct={handlePinProduct}
                        isPinned={selectedProductIds.includes(Number(p.id))}
                        isCami={userProfile.username?.toLowerCase() === 'cami'}
                        onShowSales={openSalesDetail}
                        onShowStock={openStockDetail}
                        onShowSalesTotal={openSalesTotalDetail}
                      />
                    ));
                  })()}

                  {sortedTransferProducts.length > displayLimitTransfer && (
                    <tr>
                      <td colSpan={25} className="text-center py-6">
                        <button
                          onClick={() => setDisplayLimitTransfer(l => l + 500)}
                          className="bg-emerald-500/10 hover:bg-emerald-500/20 text-emerald-400 px-6 py-2 rounded-xl font-bold text-xs uppercase tracking-widest transition-all"
                        >
                          Cargar más ({sortedTransferProducts.length - displayLimitTransfer} restantes)
                        </button>
                      </td>
                    </tr>
                  )}


                </tbody>
              </table>
            </div>
          </div>
        </main>
      ) : currentView === 'purchases' ? (
        /* ===== PURCHASES VIEW ===== */
        <main className="w-full mx-auto px-2 md:px-6 py-4 md:py-8 space-y-4 md:space-y-8">

          {/* Header Bar */}
          <section className="bg-slate-900/40 border border-slate-800 p-3 md:p-6 rounded-3xl relative z-40">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-center gap-3 md:gap-4">
                <button
                  onClick={() => setCurrentView('products')}
                  className="p-2 hover:bg-slate-800 rounded-xl transition-colors text-slate-400 hover:text-white"
                  title="Volver a Productos"
                >
                  <X size={20} />
                </button>
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-amber-500/10 rounded-xl text-amber-400">
                    <ShoppingCart size={24} />
                  </div>
                  <div>
                    <h2 className="text-xl md:text-2xl font-black text-white uppercase tracking-tight flex items-center gap-2">
                      Órdenes de Compra
                      {!purchasesLoading && purchasesLoaded && (
                        <span className="text-[12px] font-black text-amber-400 bg-amber-500/10 px-3 py-0.5 rounded-full border border-amber-500/20">
                          {purchasesByOrder.length}
                        </span>
                      )}
                    </h2>
                    <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">
                      Órdenes de compra del último año, desde Odoo
                    </p>
                  </div>
                </div>
              </div>

              {/* Filters + Actions */}
              <div className="flex flex-wrap items-center gap-3">
                {/* State filter chips */}
                <div className="flex items-center gap-1.5 bg-slate-800/30 px-3 py-2 rounded-2xl border border-slate-700/50">
                  <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider mr-1">Estado:</span>
                  {[
                    { key: 'all',      label: 'Todos' },
                    { key: 'draft',    label: 'Borrador' },
                    { key: 'sent',     label: 'Enviado' },
                    { key: 'purchase', label: 'OC' },
                    { key: 'done',     label: 'Hecho' },
                    { key: 'cancel',   label: 'Cancelado' },
                  ].map(s => (
                    <button
                      key={s.key}
                      onClick={() => setPurchasesFilterState(s.key)}
                      className={`px-2.5 py-1 rounded-lg text-[9px] font-black uppercase tracking-wider transition-all ${
                        purchasesFilterState === s.key
                          ? 'bg-amber-500 text-white shadow-lg shadow-amber-500/20'
                          : 'bg-slate-800/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                      }`}
                    >
                      {s.label}
                    </button>
                  ))}
                </div>

                {/* Search */}
                <div className="flex items-center gap-2 bg-slate-800/30 px-3 py-2 rounded-2xl border border-slate-700/50">
                  <Search size={14} className="text-slate-500 shrink-0" />
                  <input
                    type="text"
                    value={purchasesSearch}
                    onChange={e => setPurchasesSearch(e.target.value)}
                    placeholder="Buscar OC, producto, proveedor..."
                    className="bg-transparent text-xs text-white placeholder-slate-600 outline-none w-44"
                  />
                  {purchasesSearch && (
                    <button onClick={() => setPurchasesSearch('')} className="text-slate-600 hover:text-white transition-colors">
                      <X size={12} />
                    </button>
                  )}
                </div>

                {/* Date range filter */}
                <div className="flex items-center gap-2 bg-slate-800/30 px-3 py-2 rounded-2xl border border-slate-700/50">
                  <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Fecha:</span>
                  <input
                    type="date"
                    value={purchasesDateFrom}
                    onChange={e => setPurchasesDateFrom(e.target.value)}
                    className="bg-transparent text-xs text-slate-300 outline-none cursor-pointer"
                    title="Desde"
                  />
                  <span className="text-slate-600 text-xs">—</span>
                  <input
                    type="date"
                    value={purchasesDateTo}
                    onChange={e => setPurchasesDateTo(e.target.value)}
                    className="bg-transparent text-xs text-slate-300 outline-none cursor-pointer"
                    title="Hasta"
                  />
                  {(purchasesDateFrom || purchasesDateTo) && (
                    <button onClick={() => { setPurchasesDateFrom(''); setPurchasesDateTo(''); }} className="text-slate-600 hover:text-white transition-colors">
                      <X size={12} />
                    </button>
                  )}
                </div>

                {/* Refresh */}
                <button
                  onClick={fetchPurchaseOrders}
                  disabled={purchasesLoading}
                  className="p-2 bg-slate-800/30 border border-slate-700/50 rounded-2xl text-slate-400 hover:text-amber-400 hover:border-amber-500/30 hover:bg-amber-500/5 transition-all"
                  title="Recargar desde Odoo"
                >
                  <RefreshCw size={16} className={purchasesLoading ? 'animate-spin text-amber-400' : ''} />
                </button>
              </div>
            </div>

            {/* Lead time promedio del rango filtrado (solo OC bloqueadas/confirmadas, una por orden) */}
            {!purchasesLoading && purchasesLoaded && (purchasesDateFrom || purchasesDateTo) && (
              <div className="mt-3 flex items-center gap-2 bg-amber-500/5 border border-amber-500/20 px-4 py-2 rounded-2xl w-fit">
                <Clock size={14} className="text-amber-400 shrink-0" />
                {purchasesLeadTimeSummary.count > 0 ? (
                  <span className="text-xs text-slate-300">
                    <span className="font-black text-amber-400">Lead Time promedio: {purchasesLeadTimeSummary.avg!.toFixed(2)} días</span>
                    <span className="text-slate-500"> · {purchasesLeadTimeSummary.count} OC bloqueadas/confirmadas en el rango</span>
                  </span>
                ) : (
                  <span className="text-xs text-slate-500">Sin OC bloqueadas/confirmadas (con Fecha Aprobación) en este rango de fechas</span>
                )}
              </div>
            )}
          </section>

          {/* Table */}
          <div className="bg-slate-900/40 border border-slate-800 rounded-3xl overflow-hidden pb-2">
            {purchasesLoading && !purchasesLoaded ? (
              <div className="py-24 flex flex-col items-center gap-4">
                <RefreshCw size={32} className="animate-spin text-amber-400" />
                <p className="text-sm text-slate-400 font-black uppercase tracking-widest">Consultando Odoo...</p>
                <p className="text-xs text-slate-600">Esto puede tardar unos segundos</p>
              </div>
            ) : purchasesError ? (
              <div className="py-24 flex flex-col items-center gap-4">
                <AlertTriangle size={32} className="text-rose-500" />
                <p className="text-sm text-rose-400 font-bold">{purchasesError}</p>
                <button
                  onClick={fetchPurchaseOrders}
                  className="text-xs text-amber-400 underline hover:no-underline"
                >
                  Reintentar
                </button>
              </div>
            ) : !purchasesLoaded ? (
              <div className="py-24 flex flex-col items-center gap-4">
                <ShoppingCart size={32} className="text-slate-600" />
                <p className="text-sm text-slate-500 font-black uppercase tracking-widest">Sin datos</p>
                <button
                  onClick={fetchPurchaseOrders}
                  className="text-xs text-amber-400 underline hover:no-underline"
                >
                  Cargar órdenes
                </button>
              </div>
            ) : (
              <div className="overflow-x-auto overflow-y-auto max-h-[65vh] custom-scrollbar">
                <table className="w-full text-left text-xs border-collapse table-fixed min-w-[1200px]">
                  <colgroup>
                    <col className="w-[9%]" />
                    <col className="w-[10%]" />
                    <col className="w-[17%]" />
                    <col className="w-[7%]" />
                    <col className="w-[13%]" />
                    <col className="w-[11%]" />
                    <col className="w-[9%]" />
                    <col className="w-[6%]" />
                    <col className="w-[7%]" />
                    <col className="w-[11%]" />
                  </colgroup>
                  <thead ref={purchasesTheadRef} className="sticky top-0 z-20 bg-slate-900 border-b border-slate-800">
                    <tr>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Referencia</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Fecha</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Proveedor</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Estado</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Entregar A</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Comprador</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] whitespace-nowrap">Estado Entrega</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] text-center whitespace-nowrap">Prod.</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] text-center whitespace-nowrap">Lead Time</th>
                      <th className="px-4 py-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.12em] text-right whitespace-nowrap">Monto</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/50">
                    {purchasesByOrder.length === 0 ? (
                      <tr>
                        <td colSpan={10} className="py-16 text-center text-slate-600 font-black uppercase text-xs tracking-widest">
                          No hay órdenes de compra
                        </td>
                      </tr>
                    ) : purchasesByOrder.slice(0, purchasesVisibleOrderCount).map(order => {
                      const isOrderOpen = purchasesExpandedOrders.has(order.order_id);
                      return (
                        <React.Fragment key={order.order_id}>
                          <tr
                            onClick={() => togglePurchasesOrder(order.order_id)}
                            className="cursor-pointer hover:bg-slate-800/20 transition-colors"
                          >
                            <td className="px-4 py-2 whitespace-nowrap">
                              <span className="flex items-center gap-1.5">
                                {isOrderOpen ? <ChevronDown size={13} className="text-amber-400 shrink-0" /> : <ChevronRight size={13} className="text-slate-600 shrink-0" />}
                                <span className="font-mono text-amber-400 font-black">{order.order_ref}</span>
                              </span>
                            </td>
                            <td className="px-4 py-2 text-slate-400 whitespace-nowrap">{order.date_order ? String(order.date_order).slice(0, 16).replace('T', ' ') : '—'}</td>
                            <td className="px-4 py-2">
                              <span className="flex items-center gap-1.5 min-w-0">
                                <Store size={12} className="text-slate-500 shrink-0" />
                                <span className="font-bold text-white truncate">{order.supplier}</span>
                              </span>
                            </td>
                            <td className="px-4 py-2 whitespace-nowrap">
                              <span className={`px-2 py-0.5 rounded-lg border text-[8px] font-black tracking-widest uppercase ${
                                order.state_raw === 'purchase' ? 'bg-emerald-500/10 border-emerald-500/20 text-emerald-400'
                                : order.state_raw === 'done' ? 'bg-indigo-500/10 border-indigo-500/20 text-indigo-400'
                                : order.state_raw === 'cancel' ? 'bg-rose-500/10 border-rose-500/20 text-rose-400'
                                : order.state_raw === 'sent' ? 'bg-blue-500/10 border-blue-500/20 text-blue-400'
                                : 'bg-slate-700/30 border-slate-600/30 text-slate-400'
                              }`}>
                                {order.state_label}
                              </span>
                            </td>
                            <td className="px-4 py-2 text-slate-300 truncate">{order.entregar_a || '—'}</td>
                            <td className="px-4 py-2 text-slate-300 truncate">{order.buyer || '—'}</td>
                            <td className="px-4 py-2 text-slate-400 truncate whitespace-nowrap">{order.delivery_status || '—'}</td>
                            <td className="px-4 py-2 text-center font-mono text-slate-300">{order.lines.length}</td>
                            <td className="px-4 py-2 text-center font-mono text-amber-300 whitespace-nowrap">{order.lead_time_days != null ? `${order.lead_time_days.toFixed(1)}d` : '—'}</td>
                            <td className="px-4 py-2 text-right font-mono text-slate-200 whitespace-nowrap">Bs {Number(order.amount_total || 0).toLocaleString('es-BO', { maximumFractionDigits: 0 })}</td>
                          </tr>

                          {isOrderOpen && (
                            <tr>
                              <td colSpan={10} className="p-0 bg-slate-950/40">
                                <div className="pl-10 pr-2 pb-3 pt-1">
                                  <table className="w-full text-left text-[11px] border-collapse table-fixed min-w-[720px]">
                                    <colgroup>
                                      <col className="w-[12%]" />
                                      <col className="w-[36%]" />
                                      <col className="w-[10%]" />
                                      <col className="w-[10%]" />
                                      <col className="w-[11%]" />
                                      <col className="w-[11%]" />
                                      <col className="w-[10%]" />
                                    </colgroup>
                                    <thead
                                      className="sticky z-10 bg-slate-950"
                                      style={{ top: purchasesTheadHeight }}
                                    >
                                      <tr className="text-slate-600 border-b border-slate-800/50">
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] whitespace-nowrap">Cód. Barras</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px]">Descripción</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] text-center whitespace-nowrap">Cantidad</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] text-center whitespace-nowrap">Recibido</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] text-right whitespace-nowrap">P. Unit.</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] text-right whitespace-nowrap">P. Total</th>
                                        <th className="px-2 py-1.5 font-black uppercase tracking-wider text-[9px] whitespace-nowrap">Fecha Límite</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-800/30">
                                      {order.lines.map((line: any) => (
                                        <tr key={line.line_id} className="hover:bg-slate-800/20 transition-colors">
                                          <td className="px-2 py-1.5 font-mono text-slate-500 truncate">{line.barcode || '—'}</td>
                                          <td className="px-2 py-1.5 text-slate-200 truncate">{line.description.replace(/^\[.*?\]\s*/, '')}</td>
                                          <td className="px-2 py-1.5 text-center font-mono text-cyan-400 font-black">{Number(line.qty).toFixed(2)}</td>
                                          <td className="px-2 py-1.5 text-center font-mono text-violet-400">{Number(line.qty_received).toFixed(2)}</td>
                                          <td className="px-2 py-1.5 text-right font-mono text-slate-400">{Number(line.price_unit).toFixed(2)}</td>
                                          <td className="px-2 py-1.5 text-right font-mono text-slate-300">{Number(line.price_total).toFixed(2)}</td>
                                          <td className="px-2 py-1.5 text-slate-500 whitespace-nowrap">{line.date_planned ? String(line.date_planned).slice(0, 10) : '—'}</td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* Load more (órdenes) */}
          {purchasesLoaded && purchasesByOrder.length > purchasesVisibleOrderCount && (
            <div className="flex justify-center mt-4">
              <button
                onClick={() => setPurchasesVisibleOrderCount(v => v + 500)}
                className="px-6 py-2 bg-slate-800/50 border border-slate-700/50 rounded-2xl text-xs font-black text-amber-400 hover:bg-amber-500/10 hover:border-amber-500/30 transition-all uppercase tracking-wider"
              >
                Cargar más órdenes — {purchasesByOrder.length - purchasesVisibleOrderCount} restantes
              </button>
            </div>
          )}

          {/* Refresh overlay while re-loading */}
          {purchasesLoading && purchasesLoaded && (
            <div className="fixed bottom-6 right-6 z-50 flex items-center gap-2 bg-slate-900 border border-amber-500/30 text-amber-400 px-4 py-2 rounded-2xl shadow-xl text-xs font-black uppercase tracking-wider">
              <RefreshCw size={14} className="animate-spin" />
              Actualizando...
            </div>
          )}
        </main>
      ) : currentView === 'transfer_analysis' ? (
        /* ===== TRANSFER ANALYSIS VIEW ===== */
        (() => {
          const transferModeToggle = (
            <div className="flex items-center rounded-lg p-0.5 bg-slate-950/60 border border-slate-700" title="Cobertura regional = análisis vigente · Reglas Mín/Máx = motor anterior">
              {([['cobertura', 'Cobertura regional'], ['reglas', 'Reglas Mín/Máx']] as const).map(([m, label]) => (
                <button
                  key={m}
                  onClick={() => setTransferAnalysisMode(m)}
                  className={`px-3 py-1.5 rounded-md text-[10px] font-black uppercase tracking-wider transition-all ${transferAnalysisMode === m ? 'bg-emerald-500 text-white shadow-md shadow-emerald-500/20' : 'text-slate-400 hover:text-white'}`}
                >
                  {label}
                </button>
              ))}
            </div>
          )
          if (transferAnalysisMode === 'cobertura') {
            return (
              <CoberturaRegional
                products={products}
                warehouses={warehouses}
                purchaseOrders={purchaseOrders}
                purchasesLoaded={purchasesLoaded}
                purchasesLoading={purchasesLoading}
                onLoadPurchases={fetchPurchaseOrders}
                ruleHealth={ruleHealthSummary}
                onOpenRuleDetail={(sev, caseNum) => {
                  setTransferHierarchyStatusFilter([]); setTransferHierarchySalaFilter([]); setTransferHierarchySourceFilter([])
                  setTransferHierarchyOrigenFilter([]); setTransferHierarchyProviderFilter([]); setTransferHierarchySearch('')
                  setTransferHierarchySeverityFilter([sev]); setTransferHierarchyCaseFilter(caseNum != null ? [caseNum] : []); setTransferAnalysisMode('reglas')
                }}
                header={
                  <div className="flex flex-wrap items-center gap-3 md:gap-4">
                    <button onClick={() => setCurrentView('products')} className="p-2 hover:bg-slate-800 rounded-xl transition-colors text-slate-400 hover:text-white" title="Volver a Productos">
                      <X size={20} />
                    </button>
                    <div className="p-3 bg-emerald-500/10 rounded-xl text-emerald-400">
                      <GitFork size={24} />
                    </div>
                    <div>
                      <h2 className="text-xl md:text-2xl font-black text-white uppercase tracking-tight">Análisis de Traspasos</h2>
                      <p className="text-[10px] text-slate-500 uppercase font-bold tracking-widest">Cobertura regional · quiebre, riesgo y sobrecobertura por regional</p>
                    </div>
                    {transferModeToggle}
                  </div>
                }
                actions={
                  <>
                    <input
                      ref={transferTrackingInputRef}
                      type="file"
                      multiple
                      accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                      className="hidden"
                      onChange={handleTransferTrackingUpload}
                    />
                    <button
                      onClick={() => transferTrackingInputRef.current?.click()}
                      disabled={isGeneratingTransferTracking}
                      title="Subir una solicitud Excel y descargar su seguimiento conciliado contra Odoo"
                      className="px-3 py-2 bg-emerald-500/15 border border-emerald-500/40 hover:bg-emerald-500/25 text-emerald-300 rounded-xl transition-all flex items-center gap-2 disabled:opacity-60 disabled:cursor-wait"
                    >
                      {isGeneratingTransferTracking ? <RefreshCw size={15} className="animate-spin" /> : <Upload size={15} />}
                      <span className="text-[10px] font-black uppercase tracking-wider">{isGeneratingTransferTracking ? 'Generando...' : 'Subir Excel'}</span>
                    </button>
                  </>
                }
              />
            )
          }
          const searchLower = transferHierarchySearch.toLowerCase()
          const hasSearch = searchLower.length > 0
          const hasStatusFilter = transferHierarchyStatusFilter.length > 0
          const hasSalaFilter = transferHierarchySalaFilter.length > 0
          const hasSourceFilter = transferHierarchySourceFilter.length > 0
          const hasOrigenFilter = transferHierarchyOrigenFilter.length > 0
          const hasProviderFilter = transferHierarchyProviderFilter.length > 0
          const hasCaseFilter = transferHierarchyCaseFilter.length > 0
          const hasSeverityFilter = transferHierarchySeverityFilter.length > 0
          // All configured salas (from rules), even those with 0 current alerts
          const whByIdLocal: Record<string, string> = {}
          for (const wh of warehouses) { if (wh.id != null) whByIdLocal[String(wh.id)] = wh.name }
          const uniqueSalas = Array.from(new Set(TRANSFER_SALA_IDS.map(sid => whByIdLocal[sid] || `WH#${sid}`))).sort()
          // Almacenes que aparecen como FUENTE sugerida (CEN, PISO3, SOP, etc.): se ofrecen
          // también en el filtro SALA; al elegirlos se filtran las filas por su FUENTE.
          const uniqueAlmacenSalas = Array.from(new Set(
            transferHierarchyItems
              .map(i => i.recommendedSource)
              .filter((s): s is string => !!s && isAlmacenWarehouse(s))
          )).sort()
          const salaOptions = Array.from(new Set([...uniqueSalas, ...uniqueAlmacenSalas])).sort()
          const uniqueSources = Array.from(new Set(transferHierarchyItems.map(i => i.recommendedSource || '—').filter(Boolean))).sort()
          const uniqueOrigenes = Array.from(new Set(products.map(p => p.origen || 'N/A'))).sort()
          const uniqueProviders = Array.from(new Set(transferHierarchyItems.map(i => i.productProvider))).sort()
          const caseDefinitions = Array.from(
            new Map(transferHierarchyItems.flatMap(item => item.ruleIssues).map(issue => [issue.caseNumber, issue.caseName])).entries()
          ).sort((a, b) => a[0] - b[0])
          const caseLabel = (caseNumber: number, caseName: string) => `Caso ${caseNumber}: ${caseName}`
          const caseLabelToNumber = new Map(caseDefinitions.map(([number, name]) => [caseLabel(number, name), number]))
          const severityLabels: Record<RuleSeverity, string> = { CRITICO: 'Crítico', ADVERTENCIA: 'Advertencia' }
          const severityLabelToKey: Record<string, RuleSeverity> = { 'Crítico': 'CRITICO', 'Advertencia': 'ADVERTENCIA' }
          const statusSet = new Set<TransferStatus>(transferHierarchyStatusFilter)
          const caseSet = new Set(transferHierarchyCaseFilter)
          const severitySet = new Set<RuleSeverity>(transferHierarchySeverityFilter)
          const salaSet = new Set(transferHierarchySalaFilter)
          // Una fila coincide con el filtro SALA por su sala receptora o, si se eligió un
          // almacén, por su FUENTE sugerida (recommendedSource).
          const matchSala = (item: typeof transferHierarchyItems[number]) =>
            salaSet.has(item.salaName) ||
            (!!item.recommendedSource && isAlmacenWarehouse(item.recommendedSource) && salaSet.has(item.recommendedSource))
          const sourceSet = new Set(transferHierarchySourceFilter)
          const origenSet = new Set(transferHierarchyOrigenFilter)
          const providerSet = new Set(transferHierarchyProviderFilter)
          // Si ambos filtros están activos, el mismo caso debe cumplir también la severidad.
          // Así "Caso 2 + Advertencia" no incluye una fila solo porque además tenga otro caso advertencia.
          const matchRuleFilters = (item: typeof transferHierarchyItems[number]) => {
            if (!hasCaseFilter && !hasSeverityFilter) return true
            return item.ruleIssues.some(issue =>
              (!hasCaseFilter || caseSet.has(issue.caseNumber)) &&
              (!hasSeverityFilter || severitySet.has(issue.severity))
            )
          }
          const toggleStatus = (s: TransferStatus) => {
            setTransferHierarchyStatusFilter(prev => prev.includes(s) ? prev.filter(x => x !== s) : [...prev, s])
            resetVisible()
          }
          const matchSearch = (item: typeof transferHierarchyItems[number]) =>
            item.productName.toLowerCase().includes(searchLower) ||
            item.salaName.toLowerCase().includes(searchLower) ||
            item.barcode.toLowerCase().includes(searchLower) ||
            item.productProvider.toLowerCase().includes(searchLower) ||
            item.ruleIssues.some(issue => `${issue.caseName} ${issue.detail} ${issue.fields.join(' ')}`.toLowerCase().includes(searchLower))
          // Single pass; avoids products.find() per row
          let filtered = (hasSearch || hasStatusFilter || hasSalaFilter || hasSourceFilter || hasOrigenFilter || hasProviderFilter || hasCaseFilter || hasSeverityFilter)
            ? transferHierarchyItems.filter(item => {
                if (hasStatusFilter && !statusSet.has(item.status)) return false
                if (hasSalaFilter && !matchSala(item)) return false
                if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
                if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
                if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
                if (!matchRuleFilters(item)) return false
                if (hasSearch && !matchSearch(item)) return false
                return true
              })
            : transferHierarchyItems
          // Pre-filter sets for dropdown counts (each excludes its own filter so counts reflect other active filters)
          const filteredForSalaCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (!matchRuleFilters(item)) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForSourceCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (!matchRuleFilters(item)) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForStatusCounts = transferHierarchyItems.filter(item => {
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (!matchRuleFilters(item)) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForOrigenCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (!matchRuleFilters(item)) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForProviderCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (!matchRuleFilters(item)) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForCaseCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (hasSeverityFilter && !item.ruleIssues.some(issue => severitySet.has(issue.severity))) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          const filteredForSeverityCounts = transferHierarchyItems.filter(item => {
            if (hasStatusFilter && !statusSet.has(item.status)) return false
            if (hasSalaFilter && !matchSala(item)) return false
            if (hasSourceFilter && !sourceSet.has(item.recommendedSource || '—')) return false
            if (hasOrigenFilter && !origenSet.has(item.productOrigen)) return false
            if (hasProviderFilter && !providerSet.has(item.productProvider)) return false
            if (hasCaseFilter && !item.ruleIssues.some(issue => caseSet.has(issue.caseNumber))) return false
            if (hasSearch && !matchSearch(item)) return false
            return true
          })
          // Sort
          const sortDir = transferHierarchySortDir === 'asc' ? 1 : -1
          if (transferHierarchySortDir !== 'none' && (transferHierarchySortBy !== 'deficit' || transferHierarchySortDir !== 'desc' || hasSearch || hasStatusFilter || hasSalaFilter || hasSourceFilter || hasOrigenFilter || hasProviderFilter || hasCaseFilter || hasSeverityFilter)) {
            filtered = [...filtered].sort((a, b) => {
              if (transferHierarchySortBy === 'deficit') return (a.deficit - b.deficit) * sortDir
              if (transferHierarchySortBy === 'stock') return (a.stock - b.stock) * sortDir
              if (transferHierarchySortBy === 'min') return (a.minQty - b.minQty) * sortDir
              if (transferHierarchySortBy === 'pending') return (a.pending - b.pending) * sortDir
              if (transferHierarchySortBy === 'producto') return a.productName.localeCompare(b.productName) * sortDir
              if (transferHierarchySortBy === 'sala') return a.salaName.localeCompare(b.salaName) * sortDir
              if (transferHierarchySortBy === 'barcode') return a.barcode.localeCompare(b.barcode) * sortDir
              if (transferHierarchySortBy === 'source') return (a.recommendedSource || '').localeCompare(b.recommendedSource || '') * sortDir
              if (transferHierarchySortBy === 'suggested') return (a.suggestedQty - b.suggestedQty) * sortDir
              if (transferHierarchySortBy === 'receptor-sales') return (a.receptorSales30d - b.receptorSales30d) * sortDir
              if (transferHierarchySortBy === 'donante-sales') return (a.donanteSales30d - b.donanteSales30d) * sortDir
              if (transferHierarchySortBy === 'status') return a.status.localeCompare(b.status) * sortDir
              if (transferHierarchySortBy === 'provider') return a.productProvider.localeCompare(b.productProvider) * sortDir
              return 0
            })
          }
          // Counts for stat cards: respect all active filters EXCEPT status (so cards show filtered reality)
          let countSurtirAlmacen = 0, countTraspaso = 0, countEnCamino = 0, countSinStock = 0, countComprarAti = 0, countFalla = 0, countCritical = 0, countWarning = 0
          for (const i of filteredForStatusCounts) {
            if (i.status === 'SURTIR_ALMACEN') countSurtirAlmacen++
            else if (i.status === 'NECESITA_TRASPASO') countTraspaso++
            else if (i.status === 'EN_CAMINO') countEnCamino++
            else if (i.status === 'SIN_STOCK_ALMACEN') countSinStock++
            else if (i.status === 'COMPRAR_ATI') countComprarAti++
            else if (i.status === 'FALLA_REGLA') {
              countFalla++
              if (i.ruleSeverity === 'CRITICO') countCritical++
              else if (i.ruleSeverity === 'ADVERTENCIA') countWarning++
            }
          }
          const visible = filtered.slice(0, transferHierarchyVisibleCount)
          const resetVisible = () => setTransferHierarchyVisibleCount(300)
          return (
            <main className="w-full mx-auto px-2 md:px-6 py-4 md:py-8 flex flex-col gap-4 flex-1 min-h-0">
              {/* Header */}
              <section className="bg-slate-900/40 border border-slate-800 p-3 md:p-6 rounded-3xl flex-none">
                <div className="flex flex-wrap items-center justify-between gap-4">
                  <div className="flex items-center gap-3 md:gap-4">
                    <button onClick={() => setCurrentView('products')} className="p-2 hover:bg-slate-800 rounded-xl transition-colors text-slate-400 hover:text-white" title="Volver a Productos">
                      <X size={20} />
                    </button>
                    <div className="flex items-center gap-4">
                      <div className="p-3 bg-emerald-500/10 rounded-xl text-emerald-400">
                        <GitFork size={24} />
                      </div>
                      <div>
                        <h2 className="text-xl md:text-2xl font-black text-white uppercase tracking-tight">Análisis de Traspasos</h2>
                        <p className="text-[10px] text-slate-500 uppercase font-bold tracking-widest">Reglas jerárquicas de abastecimiento entre salas</p>
                      </div>
                    </div>
                    {transferModeToggle}
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="flex items-center rounded-lg p-0.5 bg-cyan-950/40 border border-cyan-500/30 shadow-[0_0_15px_rgba(6,182,212,0.15)]">
                      <span className="px-3 py-1.5 text-[9px] font-black uppercase tracking-wider text-cyan-400">Ventas</span>
                      <div className="h-3.5 w-px mx-0.5 bg-cyan-500/30"></div>
                      <div className="flex gap-0.5 pl-0.5">
                        {([30, 90, 180] as const).map(d => (
                          <button
                            key={d}
                            onClick={() => setSalesPeriodDaysDebounced(d)}
                            className={`px-2 py-1 rounded-md text-[8px] font-black transition-all ${salesPeriodDays === d
                              ? 'bg-cyan-500 text-white shadow-md shadow-cyan-500/20'
                              : 'text-cyan-700 hover:text-cyan-400 hover:bg-cyan-900/50'
                              }`}
                            title={`Mostrar ventas de ${d} dias`}
                          >
                            {d}d
                          </button>
                        ))}
                      </div>
                    </div>
                    <input
                      ref={transferTrackingInputRef}
                      type="file"
                      multiple
                      accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                      className="hidden"
                      onChange={handleTransferTrackingUpload}
                    />
                    <button
                      onClick={() => transferTrackingInputRef.current?.click()}
                      disabled={isGeneratingTransferTracking}
                      title="Subir una solicitud Excel y descargar su seguimiento conciliado contra Odoo"
                      className="px-3 py-2 bg-emerald-500/15 border border-emerald-500/40 hover:bg-emerald-500/25 text-emerald-300 rounded-xl transition-all flex items-center gap-2 disabled:opacity-60 disabled:cursor-wait"
                    >
                      {isGeneratingTransferTracking ? <RefreshCw size={15} className="animate-spin" /> : <Upload size={15} />}
                      <span className="text-[10px] font-black uppercase tracking-wider">{isGeneratingTransferTracking ? 'Generando...' : 'Subir Excel'}</span>
                    </button>
                    <button
                      onClick={() => setShowPendingModal(true)}
                      className="p-2.5 bg-slate-900 border border-slate-800 hover:border-emerald-500/50 hover:bg-emerald-500/5 text-slate-400 hover:text-emerald-400 rounded-xl transition-all flex items-center gap-2 relative group"
                      title="Ver traspasos en camino"
                    >
                      <Truck size={18} />
                      <span className="text-[10px] font-black uppercase tracking-widest hidden sm:inline">En Camino</span>
                      {pendingTransfers.length > 0 && (
                        <span className="absolute -top-1 -right-1 w-4 h-4 bg-emerald-500 text-white text-[8px] font-black flex items-center justify-center rounded-full shadow-lg border border-slate-900 animate-pulse">
                          {pendingTransfers.length}
                        </span>
                      )}
                    </button>
                    <div className="text-right">
                      <div className="text-3xl font-black text-emerald-400 tabular-nums">{filtered.length}</div>
                      <div className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">{(hasStatusFilter || hasSalaFilter || hasSourceFilter || hasOrigenFilter || hasProviderFilter || hasCaseFilter || hasSeverityFilter || hasSearch) ? 'Coincidencias' : 'Alertas Totales'}</div>
                    </div>
                  </div>
                </div>
              </section>

              {/* Stats cards (clickable filters) */}
              <section className="grid grid-cols-2 md:grid-cols-6 gap-3 md:gap-4 flex-none">
                <button
                  onClick={() => toggleStatus('SURTIR_ALMACEN')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('SURTIR_ALMACEN') ? 'bg-emerald-500/25 border-emerald-500 ring-2 ring-emerald-500/40' : 'bg-emerald-500/10 border-emerald-500/20 hover:bg-emerald-500/15'}`}
                >
                  <div className="text-3xl font-black text-emerald-400 tabular-nums">{countSurtirAlmacen}</div>
                  <div className="text-[10px] font-bold text-emerald-400/70 uppercase tracking-widest mt-1">Surtir Almacén {statusSet.has('SURTIR_ALMACEN') && '✓'}</div>
                </button>
                <button
                  onClick={() => toggleStatus('NECESITA_TRASPASO')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('NECESITA_TRASPASO') ? 'bg-amber-500/25 border-amber-500 ring-2 ring-amber-500/40' : 'bg-amber-500/10 border-amber-500/20 hover:bg-amber-500/15'}`}
                >
                  <div className="text-3xl font-black text-amber-400 tabular-nums">{countTraspaso}</div>
                  <div className="text-[10px] font-bold text-amber-400/70 uppercase tracking-widest mt-1">Necesita Traspaso {statusSet.has('NECESITA_TRASPASO') && '✓'}</div>
                </button>
                <button
                  onClick={() => toggleStatus('EN_CAMINO')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('EN_CAMINO') ? 'bg-sky-500/25 border-sky-500 ring-2 ring-sky-500/40' : 'bg-sky-500/10 border-sky-500/20 hover:bg-sky-500/15'}`}
                >
                  <div className="text-3xl font-black text-sky-400 tabular-nums">{countEnCamino}</div>
                  <div className="text-[10px] font-bold text-sky-400/70 uppercase tracking-widest mt-1">En Camino {statusSet.has('EN_CAMINO') && '✓'}</div>
                </button>
                <button
                  onClick={() => toggleStatus('SIN_STOCK_ALMACEN')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('SIN_STOCK_ALMACEN') ? 'bg-orange-500/25 border-orange-500 ring-2 ring-orange-500/40' : 'bg-orange-500/10 border-orange-500/20 hover:bg-orange-500/15'}`}
                >
                  <div className="text-3xl font-black text-orange-400 tabular-nums">{countSinStock}</div>
                  <div className="text-[10px] font-bold text-orange-400/70 uppercase tracking-widest mt-1">Sin Stock Almacén {statusSet.has('SIN_STOCK_ALMACEN') && '✓'}</div>
                </button>
                <button
                  onClick={() => toggleStatus('COMPRAR_ATI')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('COMPRAR_ATI') ? 'bg-violet-500/25 border-violet-500 ring-2 ring-violet-500/40' : 'bg-violet-500/10 border-violet-500/20 hover:bg-violet-500/15'}`}
                >
                  <div className="text-3xl font-black text-violet-400 tabular-nums">{countComprarAti}</div>
                  <div className="text-[10px] font-bold text-violet-400/70 uppercase tracking-widest mt-1">Comprar ATI {statusSet.has('COMPRAR_ATI') && '✓'}</div>
                </button>
                <button
                  onClick={() => toggleStatus('FALLA_REGLA')}
                  className={`border rounded-2xl p-4 text-center transition-all ${statusSet.has('FALLA_REGLA') ? 'bg-rose-500/25 border-rose-500 ring-2 ring-rose-500/40' : 'bg-rose-500/10 border-rose-500/20 hover:bg-rose-500/15'}`}
                >
                  <div className="text-3xl font-black text-rose-400 tabular-nums">{countFalla}</div>
                  <div className="text-[10px] font-bold text-rose-400/70 uppercase tracking-widest mt-1">Falla Regla {statusSet.has('FALLA_REGLA') && '✓'}</div>
                  <div className="text-[8px] font-black uppercase mt-1"><span className="text-rose-300">{countCritical} críticos</span><span className="text-slate-600 mx-1">·</span><span className="text-amber-300">{countWarning} advertencias</span></div>
                </button>
              </section>

              {/* Filters: Sala, Source, Sort + Search */}
              <section style={{ position: 'relative', zIndex: 100 }} className="bg-slate-900/40 border border-slate-800 p-3 rounded-2xl flex flex-col gap-3 flex-none">
              <div style={{ position: 'relative', zIndex: 50 }} className="grid grid-cols-2 md:grid-cols-4 xl:grid-cols-7 gap-3 [&_.filter-chip-wrapper]:w-full [&_.filter-chip]:w-full">
                <MultiFilterDropdown
                  label="Sala"
                  icon={Warehouse}
                  values={transferHierarchySalaFilter}
                  allCount={filteredForSalaCounts.length}
                  options={salaOptions.map(s => ({ name: s, count: filteredForSalaCounts.filter(i => i.salaName === s || (isAlmacenWarehouse(s) && i.recommendedSource === s)).length }))}
                  onChange={(v) => { setTransferHierarchySalaFilter(v); resetVisible(); }}
                  isOpen={transferHierarchyOpenDropdown === 'sala'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'sala' ? 'none' : 'sala')}
                  variant="emerald"
                  showSelectAll={true}
                />
                <MultiFilterDropdown
                  label="Fuente"
                  icon={Truck}
                  values={transferHierarchySourceFilter}
                  allCount={filteredForSourceCounts.length}
                  options={uniqueSources.map(s => ({ name: s, count: filteredForSourceCounts.filter(i => (i.recommendedSource || '—') === s).length })).filter(o => o.count > 0 || transferHierarchySourceFilter.includes(o.name))}
                  onChange={(v) => { setTransferHierarchySourceFilter(v); resetVisible(); }}
                  isOpen={transferHierarchyOpenDropdown === 'fuente'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'fuente' ? 'none' : 'fuente')}
                  variant="emerald"
                  showSelectAll={true}
                />
                <MultiFilterDropdown
                  label="Origen"
                  icon={Globe}
                  values={transferHierarchyOrigenFilter}
                  allCount={filteredForOrigenCounts.length}
                  options={uniqueOrigenes.map(o => ({ name: o, count: filteredForOrigenCounts.filter(i => i.productOrigen === o).length }))}
                  onChange={(v) => { setTransferHierarchyOrigenFilter(v); resetVisible(); }}
                  isOpen={transferHierarchyOpenDropdown === 'origen'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'origen' ? 'none' : 'origen')}
                  variant="emerald"
                  showSelectAll={true}
                />
                <MultiFilterDropdown
                  label="Proveedor"
                  icon={Users}
                  values={transferHierarchyProviderFilter}
                  allCount={filteredForProviderCounts.length}
                  options={uniqueProviders.map(p => ({ name: p, count: filteredForProviderCounts.filter(i => i.productProvider === p).length })).filter(o => o.count > 0 || transferHierarchyProviderFilter.includes(o.name))}
                  onChange={(v) => { setTransferHierarchyProviderFilter(v); resetVisible(); }}
                  isOpen={transferHierarchyOpenDropdown === 'provider'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'provider' ? 'none' : 'provider')}
                  variant="emerald"
                  showSelectAll={true}
                />
                <MultiFilterDropdown
                  label="Caso"
                  icon={AlertTriangle}
                  values={caseDefinitions.filter(([number]) => caseSet.has(number)).map(([number, name]) => caseLabel(number, name))}
                  allCount={filteredForCaseCounts.length}
                  options={caseDefinitions.map(([number, name]) => ({
                    name: caseLabel(number, name),
                    count: filteredForCaseCounts.filter(item => item.ruleIssues.some(issue =>
                      issue.caseNumber === number && (!hasSeverityFilter || severitySet.has(issue.severity))
                    )).length,
                  })).filter(option => option.count > 0 || transferHierarchyCaseFilter.includes(caseLabelToNumber.get(option.name) ?? -1))}
                  onChange={(labels) => {
                    setTransferHierarchyCaseFilter(labels.map(label => caseLabelToNumber.get(label)).filter((value): value is number => value !== undefined))
                    resetVisible()
                  }}
                  isOpen={transferHierarchyOpenDropdown === 'caso'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'caso' ? 'none' : 'caso')}
                  variant="amber"
                  showSelectAll={true}
                />
                <MultiFilterDropdown
                  label="Severidad"
                  icon={AlertCircle}
                  values={transferHierarchySeverityFilter.map(severity => severityLabels[severity])}
                  allCount={filteredForSeverityCounts.length}
                  options={(Object.entries(severityLabels) as [RuleSeverity, string][]).map(([severity, label]) => ({
                    name: label,
                    count: filteredForSeverityCounts.filter(item => item.ruleIssues.some(issue =>
                      issue.severity === severity && (!hasCaseFilter || caseSet.has(issue.caseNumber))
                    )).length,
                  }))}
                  onChange={(labels) => {
                    setTransferHierarchySeverityFilter(labels.map(label => severityLabelToKey[label]).filter((value): value is RuleSeverity => !!value))
                    resetVisible()
                  }}
                  isOpen={transferHierarchyOpenDropdown === 'severidad'}
                  onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'severidad' ? 'none' : 'severidad')}
                  variant="orange"
                  showSelectAll={true}
                />
                {(() => {
                  const STATUS_LABELS: Record<TransferStatus, string> = {
                    SURTIR_ALMACEN: 'Surtir Almacén',
                    NECESITA_TRASPASO: 'Necesita Traspaso',
                    EN_CAMINO: 'En Camino',
                    SIN_STOCK_ALMACEN: 'Sin Stock Almacén',
                    COMPRAR_ATI: 'Comprar ATI',
                    FALLA_REGLA: 'Falla Regla',
                  }
                  const STATUS_KEYS: TransferStatus[] = ['SURTIR_ALMACEN', 'NECESITA_TRASPASO', 'EN_CAMINO', 'SIN_STOCK_ALMACEN', 'COMPRAR_ATI', 'FALLA_REGLA']
                  return (
                    <MultiFilterDropdown
                      label="Estado"
                      icon={ListFilter}
                      values={transferHierarchyStatusFilter.map(s => STATUS_LABELS[s])}
                      allCount={filteredForStatusCounts.length}
                      options={STATUS_KEYS.map(k => ({ name: STATUS_LABELS[k], count: filteredForStatusCounts.filter(i => i.status === k).length }))}
                      onChange={(labels) => {
                        const labelToKey: Record<string, TransferStatus> = Object.fromEntries(STATUS_KEYS.map(k => [STATUS_LABELS[k], k]))
                        setTransferHierarchyStatusFilter(labels.map(l => labelToKey[l]).filter(Boolean))
                        resetVisible()
                      }}
                      isOpen={transferHierarchyOpenDropdown === 'estado'}
                      onToggle={() => setTransferHierarchyOpenDropdown(transferHierarchyOpenDropdown === 'estado' ? 'none' : 'estado')}
                      variant="emerald"
                      showSelectAll={true}
                    />
                  )
                })()}
              </div>
              <div style={{ position: 'relative', zIndex: 1 }} className="flex flex-wrap items-center gap-3">
                <div className="relative flex-1 min-w-[280px]">
                  <Search size={16} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-500 pointer-events-none" />
                  <input
                    type="text"
                    placeholder="Buscar producto, código de barras, proveedor o sala..."
                    value={transferHierarchySearch}
                    onChange={e => { setTransferHierarchySearch(e.target.value); resetVisible(); }}
                    className="w-full bg-slate-800 border border-slate-700 rounded-2xl pl-11 pr-4 py-3 text-sm text-slate-200 placeholder-slate-500 focus:outline-none focus:border-emerald-500"
                  />
                </div>
                <button
                  onClick={() => {
                    const statusLabel: Record<string, string> = {
                      SURTIR_ALMACEN: 'SURTIR ALMACÉN',
                      NECESITA_TRASPASO: 'NECESITA TRASPASO',
                      SIN_STOCK_ALMACEN: 'SIN STOCK ALMACÉN',
                      FALLA_REGLA: 'FALLA REGLA',
                      EN_CAMINO: 'EN CAMINO',
                      COMPRAR_ATI: 'COMPRAR ATI',
                    }
                    // Los 4 almacenes centrales (feeders). Se leen de availStock AL MOMENTO
                    // de evaluar cada sala (no el stock crudo del producto): si otra sala del
                    // mismo producto ya se lo llevó antes en esta misma pasada, acá se ve 0/lo
                    // que quedaba — así la columna coincide con la decisión de "Estado".
                    // whId = almacén central al que corresponde la columna. Solo se llena si es
                    // feeder de la sala de esa fila (SALA_META[salaId].almacenIds); el resto queda
                    // en blanco. Así cada fila muestra 0 SÓLO en SU central (CEN/SOP para NUBA 21,
                    // EACEN para MEGACENTER, etc.) y el filtro por central respeta la jerarquía.
                    const ALMACEN_COLUMNS: { label: string, key: 'cenStock' | 'sopStock' | 'eacenStock' | 'ealmvStock', whId: string }[] = [
                      { label: 'CEN', key: 'cenStock', whId: '1' },
                      { label: 'SOP', key: 'sopStock', whId: '3' },
                      { label: 'EACEN', key: 'eacenStock', whId: '30' },
                      { label: 'EALMV', key: 'ealmvStock', whId: '35' },
                    ]
                    const rows = filtered.map(i => {
                      const qty = i.suggestedQty > 0 ? Math.round(i.suggestedQty) : 0
                      const recepNewStock = i.stock + qty
                      const donanteNewStock = i.sourceStock - qty
                      const recepCov = getCoverageDaysFromVisibleStock(recepNewStock, i.receptorSales30d, salesPeriodDays)
                      const donanteCov = getCoverageDaysFromVisibleStock(donanteNewStock, i.donanteSales30d, salesPeriodDays)
                      const feederIds = SALA_META[i.salaId]?.almacenIds || []
                      const stockCols: Record<string, number | string> = {}
                      for (const col of ALMACEN_COLUMNS) {
                        stockCols[col.label] = feederIds.includes(col.whId)
                          ? Math.round(Number(i[col.key] || 0))
                          : ''
                      }
                      return {
                      'Código Barras': i.barcode,
                      'Producto': i.productName,
                      'Proveedor': i.productProvider,
                      'Origen': i.productOrigen,
                      'Sala': i.salaName,
                      'Stock': Math.round(i.stock),
                      'Mín': Math.round(i.minQty),
                      'Máx': Math.round(i.maxQty),
                      'Cantidad múltiple': i.multiple ?? '',
                      'Déficit': Math.round(i.deficit),
                      'Pendiente': i.pending > 0 ? Math.round(i.pending) : 0,
                      'Fuente Sugerida': i.recommendedSource || '—',
                      'Stock Fuente': i.sourceStock > 0 ? Math.round(i.sourceStock) : 0,
                      ...stockCols,
                      'Cant. Sugerida': qty,
                      [`Venta Receptor ${salesPeriodDays}d`]: i.receptorSales30d > 0 ? Math.round(i.receptorSales30d) : 0,
                      [`Venta Donante ${salesPeriodDays}d`]: i.donanteSales30d > 0 ? Math.round(i.donanteSales30d) : 0,
                      'Última corrida de regla': i.lastRuleRunAt || '',
                      'Días desde última regla': i.daysSinceLastRule ?? '',
                      'Caso(s) de validación': i.ruleIssues.map(issue => `${issue.caseNumber}. ${issue.caseName}`).join('; '),
                      'Campo(s) involucrados': Array.from(new Set(i.ruleIssues.flatMap(issue => issue.fields))).join(', '),
                      'Detalle de la falla': i.ruleIssues.map(issue => issue.detail).join(' | '),
                      'Severidad': i.ruleSeverity === 'CRITICO' ? 'CRÍTICO' : i.ruleSeverity || '',
                      'Estado': statusLabel[i.status] || i.status,
                      'Cobertura Receptor (días)': recepNewStock <= 0 ? 0 : (recepCov === null ? 'SIN VENTAS' : recepCov),
                      'Cobertura Donante (días)': donanteNewStock <= 0 ? 0 : (donanteCov === null ? 'SIN VENTAS' : donanteCov),
                      }
                    })
                    // Solo exportar las columnas activadas en el selector de columnas de la tabla.
                    // Campos sin checkbox propio (Producto, Origen) siempre se incluyen.
                    const exportFieldGate: Record<string, TransferTableColumnKey | null> = {
                      'Código Barras': 'barcode',
                      'Producto': null,
                      'Proveedor': 'provider',
                      'Origen': null,
                      'Sala': 'sala',
                      'Stock': 'stock',
                      'Mín': 'min',
                      'Máx': 'max',
                      'Cantidad múltiple': 'multiple',
                      'Déficit': 'deficit',
                      'Pendiente': 'pending',
                      'Fuente Sugerida': 'source',
                      'Stock Fuente': 'source',
                      'CEN': 'source', 'SOP': 'source', 'EACEN': 'source', 'EALMV': 'source',
                      'Cant. Sugerida': 'suggested',
                      [`Venta Receptor ${salesPeriodDays}d`]: 'receptorSales',
                      [`Venta Donante ${salesPeriodDays}d`]: 'donanteSales',
                      'Última corrida de regla': 'lastRule',
                      'Días desde última regla': 'days',
                      'Caso(s) de validación': 'validation',
                      'Campo(s) involucrados': 'validation',
                      'Detalle de la falla': 'validation',
                      'Severidad': 'severidad',
                      'Estado': 'estado',
                      'Cobertura Receptor (días)': 'receptorSales',
                      'Cobertura Donante (días)': 'donanteSales',
                    }
                    const exportVcols = transferHierarchyVisibleCols
                    const exportRows = rows.map(row => {
                      const out: Record<string, any> = {}
                      for (const [k, v] of Object.entries(row)) {
                        const gate = exportFieldGate[k]
                        if (gate == null || exportVcols.has(gate)) out[k] = v
                      }
                      return out
                    })
                    const ws = XLSX.utils.json_to_sheet(exportRows)
                    // Column widths (columnas de sala fijas por defecto)
                    const widthMap: Record<string, number> = {
                      'Código Barras': 16, 'Producto': 42, 'Proveedor': 24, 'Origen': 14, 'Sala': 28,
                      'Stock': 7, 'Mín': 6, 'Máx': 6, 'Cantidad múltiple': 16, 'Déficit': 8, 'Pendiente': 10, 'Fuente Sugerida': 30, 'Stock Fuente': 12,
                      'CEN': 9, 'SOP': 9, 'EACEN': 9, 'EALMV': 9,
                      'Cant. Sugerida': 12, [`Venta Receptor ${salesPeriodDays}d`]: 22, [`Venta Donante ${salesPeriodDays}d`]: 22,
                      'Última corrida de regla': 22, 'Días desde última regla': 22,
                      'Caso(s) de validación': 36, 'Campo(s) involucrados': 36, 'Detalle de la falla': 60, 'Severidad': 14,
                      'Estado': 20, 'Cobertura Receptor (días)': 22, 'Cobertura Donante (días)': 22,
                    }
                    const headerKeys = exportRows.length ? Object.keys(exportRows[0]) : []
                    ws['!cols'] = headerKeys.map(k => ({ wch: widthMap[k] ?? 16 }))
                    // Styles
                    const headerStyle = {
                      font: { bold: true, sz: 10, color: { rgb: 'FFFFFF' } },
                      fill: { patternType: 'solid', fgColor: { rgb: '1E293B' } },
                      alignment: { horizontal: 'center', vertical: 'center' },
                      border: { bottom: { style: 'thin', color: { rgb: '475569' } } },
                    }
                    const statusColors: Record<string, string> = {
                      'SURTIR ALMACÉN':    '064E3B',
                      'NECESITA TRASPASO': '78350F',
                      'FALLA REGLA':       '4C0519',
                      'EN CAMINO':         '0C4A6E',
                      'COMPRAR ATI':       '4C1D95',
                    }
                    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1')
                    for (let C = range.s.c; C <= range.e.c; C++) {
                      const hAddr = XLSX.utils.encode_cell({ r: 0, c: C })
                      if (ws[hAddr]) ws[hAddr].s = headerStyle
                    }
                    const statusColIdx = headerKeys.indexOf('Estado')
                    for (let R = 1; R <= range.e.r; R++) {
                      const statusVal = statusColIdx >= 0 ? (ws[XLSX.utils.encode_cell({ r: R, c: statusColIdx })]?.v as string || '') : ''
                      const rowBg = R % 2 === 0 ? 'F8FAFC' : 'FFFFFF'
                      for (let C = range.s.c; C <= range.e.c; C++) {
                        const addr = XLSX.utils.encode_cell({ r: R, c: C })
                        if (!ws[addr]) continue
                        const isStatus = C === statusColIdx && !!statusColors[statusVal]
                        ws[addr].s = {
                          font: { sz: 9, ...(isStatus ? { color: { rgb: 'FFFFFF' }, bold: true } : {}) },
                          fill: { patternType: 'solid', fgColor: { rgb: isStatus ? statusColors[statusVal] : rowBg } },
                          alignment: { vertical: 'center', horizontal: C >= 5 && C <= 8 ? 'center' : 'left' },
                        }
                      }
                    }
                    ws['!freeze'] = { xSplit: 0, ySplit: 1 }
                    const wb = XLSX.utils.book_new()
                    XLSX.utils.book_append_sheet(wb, ws, 'Traspasos')
                    const fecha = new Date().toISOString().split('T')[0]
                    XLSX.writeFile(wb, `Traspasos_${fecha}.xlsx`)
                  }}
                  className="px-3 py-2 rounded-xl text-[11px] font-black uppercase tracking-wider bg-emerald-500/10 hover:bg-emerald-500/20 border border-emerald-500/30 text-emerald-400 transition-colors flex items-center gap-1.5"
                  title={`Exportar ${filtered.length} registros`}
                >
                  <FileSpreadsheet size={12} /> Excel ({filtered.length})
                </button>
                {(hasStatusFilter || hasSalaFilter || hasSourceFilter || hasOrigenFilter || hasProviderFilter || hasCaseFilter || hasSeverityFilter || transferHierarchySearch) && (
                  <button
                    onClick={() => {
                      setTransferHierarchyStatusFilter([])
                      setTransferHierarchySalaFilter([])
                      setTransferHierarchySourceFilter([])
                      setTransferHierarchyOrigenFilter([])
                      setTransferHierarchyProviderFilter([])
                      setTransferHierarchyCaseFilter([])
                      setTransferHierarchySeverityFilter([])
                      setTransferHierarchySearch('')
                      resetVisible()
                    }}
                    className="px-3 py-2 rounded-xl text-[11px] font-black uppercase tracking-wider bg-slate-800 hover:bg-rose-500/20 hover:text-rose-400 text-slate-400 transition-colors flex items-center gap-1.5"
                  >
                    <FilterX size={12} /> Limpiar Filtros
                  </button>
                )}
              </div>
              </section>

              {/* Table */}
              <section style={{ position: 'relative', zIndex: 1 }} className="bg-slate-900/40 border border-slate-800 rounded-2xl overflow-hidden flex-1 min-h-0 flex flex-col">
                {filtered.length === 0 ? (
                  <div className="flex flex-col items-center justify-center py-20 text-slate-500">
                    <CheckCircle2 size={48} className="mb-4 text-emerald-500/50" />
                    <p className="text-base font-bold">Sin alertas para los filtros seleccionados</p>
                  </div>
                ) : (
                  <div className="overflow-auto flex-1 min-h-0">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-950 sticky top-0 z-10">
                        <tr>
                          {(() => {
                            const SortableTh = ({ label, sortKey, align = 'left' }: { label: string; sortKey: 'deficit' | 'stock' | 'producto' | 'sala' | 'barcode' | 'min' | 'pending' | 'source' | 'suggested' | 'receptor-sales' | 'donante-sales' | 'status' | 'provider'; align?: 'left' | 'right' }) => {
                              const curDir = transferHierarchySortDir as 'asc' | 'desc' | 'none'
                              const isActive = transferHierarchySortBy === sortKey && curDir !== 'none'
                              return (
                                <th
                                  className={`px-4 py-3 text-${align} text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 cursor-pointer select-none transition-colors ${isActive ? 'text-emerald-400 bg-emerald-500/5' : 'text-slate-500 hover:text-slate-300'}`}
                                  onClick={() => {
                                    if (!isActive || (curDir as string) === 'none') {
                                      setTransferHierarchySortBy(sortKey)
                                      setTransferHierarchySortDir('desc')
                                    } else if (curDir === 'desc') {
                                      setTransferHierarchySortDir('asc')
                                    } else {
                                      setTransferHierarchySortDir('none')
                                    }
                                    resetVisible()
                                  }}
                                >
                                  {label} {isActive && (curDir === 'asc' ? '↑' : '↓')}
                                </th>
                              )
                            }
                            const vcols = transferHierarchyVisibleCols
                            return (
                              <>
                                {vcols.has('barcode') && <SortableTh label="Código Barras" sortKey="barcode" />}
                                <SortableTh label="Producto" sortKey="producto" />
                                {vcols.has('provider') && <SortableTh label="Proveedor" sortKey="provider" />}
                                {vcols.has('sala') && <SortableTh label="Sala" sortKey="sala" />}
                                {vcols.has('stock') && <SortableTh label="Stock" sortKey="stock" align="right" />}
                                {vcols.has('min') && <SortableTh label="Mín" sortKey="min" align="right" />}
                                {vcols.has('max') && <th className="px-4 py-3 text-right text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Máx</th>}
                                {vcols.has('multiple') && <th className="px-4 py-3 text-right text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Múltiple</th>}
                                {vcols.has('deficit') && <SortableTh label="Déficit" sortKey="deficit" align="right" />}
                                {vcols.has('pending') && <SortableTh label="Pendiente" sortKey="pending" align="right" />}
                                {vcols.has('source') && <SortableTh label="Fuente Sugerida" sortKey="source" />}
                                {vcols.has('suggested') && <SortableTh label="Cant. Sugerida" sortKey="suggested" align="right" />}
                                {vcols.has('receptorSales') && <SortableTh label={`Venta Receptor ${salesPeriodDays}d`} sortKey="receptor-sales" align="right" />}
                                {vcols.has('donanteSales') && <SortableTh label={`Venta Donante ${salesPeriodDays}d`} sortKey="donante-sales" align="right" />}
                                {vcols.has('lastRule') && <th className="px-4 py-3 text-left text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Última regla</th>}
                                {vcols.has('days') && <th className="px-4 py-3 text-right text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Días</th>}
                                {vcols.has('validation') && <th className="px-4 py-3 text-left text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Validación / Campos</th>}
                                {vcols.has('severidad') && <th className="px-4 py-3 text-left text-[10px] font-black uppercase tracking-widest whitespace-nowrap border-b border-slate-800 text-slate-500">Severidad</th>}
                                {vcols.has('estado') && <SortableTh label="Estado" sortKey="status" />}
                                <th className="sticky right-0 z-20 bg-slate-950 border-b border-l border-slate-800 px-2 py-3 text-center align-middle">
                                  <div className="relative inline-block">
                                    {transferColumnPickerOpen && <div className="fixed inset-0 z-10" onClick={() => setTransferColumnPickerOpen(false)}></div>}
                                    <button
                                      onClick={() => setTransferColumnPickerOpen(o => !o)}
                                      title="Elegir columnas visibles"
                                      className={`p-1.5 rounded-lg border transition-colors ${transferColumnPickerOpen ? 'bg-emerald-500/20 border-emerald-500/40 text-emerald-400' : 'bg-slate-900 border-slate-700 text-slate-400 hover:text-slate-200 hover:border-slate-600'}`}
                                    >
                                      <SlidersHorizontal size={14} />
                                    </button>
                                    {transferColumnPickerOpen && (
                                      <div className="absolute top-full right-0 mt-2 z-20 w-56 max-h-[400px] overflow-y-auto bg-slate-900 border border-slate-700 rounded-xl shadow-2xl py-1 normal-case">
                                        <div className="flex items-center justify-between px-3 py-2 border-b border-slate-800">
                                          <span className="text-[10px] font-black uppercase tracking-widest text-slate-400">Columnas</span>
                                          <button
                                            onClick={() => {
                                              const allOn = TRANSFER_TABLE_COLUMN_KEYS.every(k => vcols.has(k))
                                              const next = new Set<TransferTableColumnKey>(allOn ? [] : TRANSFER_TABLE_COLUMN_KEYS)
                                              setTransferHierarchyVisibleCols(next)
                                              try { localStorage.setItem('transfer_analysis_visible_cols', JSON.stringify(Array.from(next))) } catch { /* noop */ }
                                            }}
                                            className="text-[9px] font-black uppercase tracking-wider text-slate-500 hover:text-emerald-400"
                                          >
                                            {TRANSFER_TABLE_COLUMN_KEYS.every(k => vcols.has(k)) ? 'Ninguno' : 'Todo'}
                                          </button>
                                        </div>
                                        {TRANSFER_TABLE_COLUMN_DEFS.map(col => {
                                          const checked = vcols.has(col.key)
                                          return (
                                            <button
                                              key={col.key}
                                              onClick={() => toggleTransferColumn(col.key)}
                                              className="w-full flex items-center gap-2 px-3 py-2 text-left text-xs font-bold text-slate-300 hover:bg-slate-800 transition-colors"
                                            >
                                              <span className={`w-4 h-4 rounded-md border flex items-center justify-center flex-none ${checked ? 'border-emerald-400 bg-emerald-500/20 text-emerald-400' : 'border-slate-700 bg-slate-800'}`}>
                                                {checked && <Check size={11} />}
                                              </span>
                                              <span className="truncate">{col.label}</span>
                                            </button>
                                          )
                                        })}
                                      </div>
                                    )}
                                  </div>
                                </th>
                              </>
                            )
                          })()}
                        </tr>
                      </thead>
                      <tbody>
                        {visible.map((item, idx) => {
                          const vcols = transferHierarchyVisibleCols
                          const rowBg = idx % 2 === 0 ? 'bg-slate-900/60' : 'bg-slate-950/40'
                          const stickyBg = idx % 2 === 0 ? 'bg-slate-900' : 'bg-slate-950'
                          return (
                            <tr key={`${item.productId}-${item.salaId}`} className={rowBg}>
                              {vcols.has('barcode') && <td className="px-4 py-2.5 font-mono text-slate-400 whitespace-nowrap">{item.barcode}</td>}
                              <td className="px-4 py-2.5 font-medium text-slate-200">
                                <div className="flex flex-col gap-0.5">
                                  <span>{item.productName}</span>
                                  {item.productOrigen && item.productOrigen !== 'N/A' && (
                                    <span className="text-[8px] font-black text-slate-500 uppercase tracking-tighter">{item.productOrigen}</span>
                                  )}
                                </div>
                              </td>
                              {vcols.has('provider') && <td className="px-4 py-2.5 text-slate-400 text-[11px]">{item.productProvider}</td>}
                              {vcols.has('sala') && <td className="px-4 py-2.5 text-slate-400 whitespace-nowrap">{item.salaName}</td>}
                              {vcols.has('stock') && <td className="px-4 py-2.5 text-right font-mono font-bold text-slate-300">{Math.round(item.stock)}</td>}
                              {vcols.has('min') && <td className="px-4 py-2.5 text-right font-mono text-slate-400">{Math.round(item.minQty)}</td>}
                              {vcols.has('max') && <td className="px-4 py-2.5 text-right font-mono text-slate-400">{Math.round(item.maxQty)}</td>}
                              {vcols.has('multiple') && <td className="px-4 py-2.5 text-right font-mono text-slate-400">{item.multiple == null ? '—' : item.multiple}</td>}
                              {vcols.has('deficit') && <td className="px-4 py-2.5 text-right font-mono font-bold text-rose-400">{Math.round(item.deficit)}</td>}
                              {vcols.has('pending') && <td className="px-4 py-2.5 text-right font-mono text-sky-400">{item.pending > 0 ? Math.round(item.pending) : '-'}</td>}
                              {vcols.has('source') && (
                                <td className="px-4 py-2.5 text-emerald-400 font-medium whitespace-nowrap">
                                  {item.recommendedSource
                                    ? <span title={`Stock disponible: ${Math.round(item.sourceStock)}`}>{item.recommendedSource} <span className="text-slate-500 text-[10px]">({Math.round(item.sourceStock)}u)</span></span>
                                    : <span className="text-slate-600">—</span>
                                  }
                                </td>
                              )}
                              {vcols.has('suggested') && (
                                <td className="px-4 py-2.5 text-right font-mono font-bold">
                                  {item.suggestedQty > 0
                                    ? <span className="text-teal-400">{Math.round(item.suggestedQty)}</span>
                                    : <span className="text-slate-600">—</span>
                                  }
                                </td>
                              )}
                              {vcols.has('receptorSales') && (
                                <td className="px-4 py-2.5 text-right font-mono text-slate-400">
                                  {item.receptorSales30d > 0 ? Math.round(item.receptorSales30d) : '—'}
                                </td>
                              )}
                              {vcols.has('donanteSales') && (
                                <td className="px-4 py-2.5 text-right font-mono text-slate-400">
                                  {item.donanteSales30d > 0 ? Math.round(item.donanteSales30d) : '—'}
                                </td>
                              )}
                              {vcols.has('lastRule') && <td className="px-4 py-2.5 font-mono text-[10px] text-slate-400 whitespace-nowrap">{item.lastRuleRunAt || '—'}</td>}
                              {vcols.has('days') && <td className={`px-4 py-2.5 text-right font-mono font-bold ${item.daysSinceLastRule !== null && item.daysSinceLastRule > 30 ? 'text-amber-400' : 'text-slate-400'}`}>{item.daysSinceLastRule ?? '—'}</td>}
                              {vcols.has('validation') && (
                                <td className="px-4 py-2.5 min-w-[300px]">
                                  {item.ruleIssues.length ? (
                                    <div className="space-y-1">
                                      {item.ruleIssues.map(issue => (
                                        <div key={`${issue.caseNumber}-${issue.caseName}`} title={issue.detail} className="text-[10px] text-slate-300">
                                          <span className="font-black text-rose-300">Caso {issue.caseNumber}: {issue.caseName}</span>
                                          <span className="text-slate-500"> · {issue.fields.join(', ')}</span>
                                          <div className="text-[9px] text-slate-500">{issue.detail}</div>
                                        </div>
                                      ))}
                                    </div>
                                  ) : <span className="text-slate-600">—</span>}
                                </td>
                              )}
                              {vcols.has('severidad') && (
                                <td className="px-4 py-2.5">
                                  {item.ruleSeverity === 'CRITICO' ? (
                                    <span className="inline-flex px-2 py-0.5 rounded-full bg-rose-500/20 border border-rose-500/40 text-rose-300 text-[9px] font-black uppercase">Crítico</span>
                                  ) : item.ruleSeverity === 'ADVERTENCIA' ? (
                                    <span className="inline-flex px-2 py-0.5 rounded-full bg-amber-500/20 border border-amber-500/40 text-amber-300 text-[9px] font-black uppercase">Advertencia</span>
                                  ) : <span className="text-slate-600">—</span>}
                                </td>
                              )}
                              {vcols.has('estado') && (
                                <td className="px-4 py-2.5">
                                  {item.status === 'SURTIR_ALMACEN' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-500/15 border border-emerald-500/30 text-emerald-400 text-[10px] font-black uppercase tracking-wider">
                                      <Warehouse size={10} /> SURTIR ALMACÉN
                                    </span>
                                  )}
                                  {item.status === 'NECESITA_TRASPASO' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-amber-500/15 border border-amber-500/30 text-amber-400 text-[10px] font-black uppercase tracking-wider">
                                      <ArrowRightLeft size={10} /> TRASPASO
                                    </span>
                                  )}
                                  {item.status === 'EN_CAMINO' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-sky-500/15 border border-sky-500/30 text-sky-400 text-[10px] font-black uppercase tracking-wider">
                                      <Truck size={10} /> EN CAMINO
                                    </span>
                                  )}
                                  {item.status === 'SIN_STOCK_ALMACEN' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-orange-500/15 border border-orange-500/30 text-orange-400 text-[10px] font-black uppercase tracking-wider">
                                      <PackageX size={10} /> SIN STOCK ALMACÉN
                                    </span>
                                  )}
                                  {item.status === 'COMPRAR_ATI' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-violet-500/15 border border-violet-500/30 text-violet-400 text-[10px] font-black uppercase tracking-wider">
                                      <ShoppingCart size={10} /> COMPRAR ATI
                                    </span>
                                  )}
                                  {item.status === 'FALLA_REGLA' && (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-rose-500/15 border border-rose-500/30 text-rose-400 text-[10px] font-black uppercase tracking-wider">
                                      <AlertTriangle size={10} /> FALLA REGLA
                                    </span>
                                  )}
                                </td>
                              )}
                              <td className={`sticky right-0 border-l border-slate-800/50 ${stickyBg}`}></td>
                            </tr>
                          )
                        })}
                      </tbody>
                    </table>
                  </div>
                )}
                <div className="px-4 py-3 border-t border-slate-800 flex items-center justify-between gap-4 text-[10px] text-slate-500 uppercase font-bold tracking-wider flex-none">
                  <span>Mostrando {visible.length} de {filtered.length} {filtered.length !== transferHierarchyItems.length ? `(filtrados de ${transferHierarchyItems.length})` : ''}</span>
                  {filtered.length > visible.length && (
                    <button
                      onClick={() => setTransferHierarchyVisibleCount(c => c + 500)}
                      className="px-3 py-1.5 bg-emerald-500/10 hover:bg-emerald-500/20 border border-emerald-500/30 text-emerald-400 rounded-lg transition-colors text-[10px] font-black uppercase tracking-wider"
                    >
                      Cargar 500 más
                    </button>
                  )}
                  <span>Datos del cache · Actualiza con cada sincronización</span>
                </div>
              </section>
            </main>
          )
        })()
      ) : null
      }

      {/* ABC Modal */}
      <AnimatePresence mode="wait">
        {
          showAbcSummary && abcSummary && (
            <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
              <motion.div
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                onClick={() => setShowAbcSummary(false)}
                className="absolute inset-0 bg-slate-950/80 backdrop-blur-sm"
              />
              <motion.div
                initial={{ scale: 0.95, opacity: 0, y: 20 }}
                animate={{ scale: 1, opacity: 1, y: 0 }}
                exit={{ scale: 0.95, opacity: 0, y: 20 }}
                className="relative w-full max-w-2xl bg-slate-900 border border-slate-800 rounded-3xl shadow-2xl overflow-hidden flex flex-col"
              >
                <div className="p-8 border-b border-slate-800 flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-indigo-500/20 rounded-xl">
                      <BarChart3 className="text-indigo-400" size={24} />
                    </div>
                    <div>
                      <h2 className="text-xl font-black text-white uppercase tracking-tight">Análisis de Inventario</h2>
                      <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">Procedimiento de Clasificación ABC</p>
                    </div>
                  </div>
                  <button onClick={() => setShowAbcSummary(false)} className="p-2 hover:bg-slate-800 rounded-xl transition-all">
                    <X className="text-slate-500" />
                  </button>
                </div>

                <div className="p-8 space-y-8 overflow-y-auto max-h-[70vh] custom-scrollbar">
                  <div className="space-y-6">
                    <div className="flex items-end justify-between">
                      <div>
                        <h3 className="text-sm font-black text-slate-300 uppercase tracking-widest">Resumen de Categorización Final</h3>
                        <p className="text-[10px] text-slate-500 font-bold uppercase">Distribución de productos según su calificación combinada</p>
                      </div>
                      <div className="text-right">
                        <span className="text-3xl font-black text-white">{abcCounts.A}</span>
                        <span className="text-[10px] text-slate-500 font-bold uppercase ml-2">Productos Clave (A)</span>
                      </div>
                    </div>

                    <div className="flex gap-1.5 h-6 w-full rounded-2xl overflow-hidden bg-slate-950 p-1.5 shadow-inner">
                      {['A', 'B', 'C', 'D'].map(cat => {
                        const count = abcCounts[cat] || 0;
                        const total = Object.values(abcCounts).reduce((a, b) => a + b, 0);
                        const pct = total > 0 ? (count / total) * 100 : 0;
                        if (pct === 0) return null;
                        return (
                          <div
                            key={cat}
                            style={{ width: `${pct}%` }}
                            className={`h-full rounded-lg transition-all hover:brightness-125 cursor-help ${cat === 'A' ? 'bg-blue-500' :
                                cat === 'B' ? 'bg-emerald-500' :
                                  cat === 'C' ? 'bg-amber-500' :
                                    'bg-orange-500'
                              }`}
                            title={`${cat}: ${count} productos (${pct.toFixed(1)}%)`}
                          />
                        );
                      })}
                    </div>

                    <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
                      {['A', 'B', 'C', 'D'].map(cat => {
                        const count = abcCounts[cat] || 0;
                        const total = Object.values(abcCounts).reduce((a, b) => a + b, 0);
                        const pct = total > 0 ? (count / total) * 100 : 0;
                        return (
                          <div key={cat} className="bg-slate-950/50 p-4 rounded-3xl border border-slate-800/50 flex flex-col items-center relative overflow-hidden group hover:border-indigo-500/30 transition-all">
                            <div className={`absolute top-0 right-0 w-16 h-16 bg-gradient-to-br from-white/5 to-transparent rounded-bl-full -mr-8 -mt-8 transition-transform group-hover:scale-150 ${cat === 'A' ? 'from-blue-500/20' : 'from-slate-500/10'}`}></div>

                            <span className={`text-xs font-black mb-2 px-3 py-1 rounded-full border ${cat === 'A' ? 'bg-blue-500/10 border-blue-500/30 text-blue-400' :
                                cat === 'B' ? 'bg-emerald-500/10 border-emerald-500/30 text-emerald-400' :
                                  'bg-slate-800 text-slate-500 border-slate-700'
                              }`}>{cat}</span>

                            <span className="text-3xl font-black text-white tracking-tight">{count}</span>
                            <span className="text-[10px] text-slate-500 font-mono mt-1">{pct.toFixed(1)}% del catálogo</span>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                </div>

                <div className="p-8 bg-slate-950/30 border-t border-slate-800 flex justify-between items-center text-slate-500">
                  <div className="flex-1"></div>
                  <button
                    onClick={() => setShowAbcSummary(false)}
                    className="px-6 py-2.5 bg-slate-800 hover:bg-slate-700 text-white text-xs font-black uppercase tracking-widest rounded-xl transition-all"
                  >
                    Cerrar
                  </button>
                </div>
              </motion.div>
            </div>
          )
        }
      </AnimatePresence >

      {/* Tooltip */}
      {
        activeTooltip && (() => {
          const tooltipWidth = 380
          const gap = 12
          const horizontalPadding = 20
          const verticalPadding = 20
          const estimatedHeight = 360
          const left = Math.max(
            horizontalPadding,
            Math.min(activeTooltip.x - tooltipWidth / 2, window.innerWidth - tooltipWidth - horizontalPadding)
          )
          const preferredTop = activeTooltip.y + gap
          const fallbackTop = activeTooltip.y - estimatedHeight - gap
          const top = preferredTop + estimatedHeight <= window.innerHeight - verticalPadding
            ? preferredTop
            : Math.max(verticalPadding, fallbackTop)

          return (
            <div
              className="fixed z-[100] bg-slate-900 border border-blue-500/30 p-4 rounded-2xl shadow-2xl min-w-[320px] max-w-[450px] backdrop-blur-xl bg-opacity-95"
              style={{ top, left }}
              onMouseEnter={() => {
                if (tooltipTimeoutRef.current) clearTimeout(tooltipTimeoutRef.current)
              }}
              onMouseLeave={() => {
                tooltipTimeoutRef.current = setTimeout(() => setActiveTooltip(null), 300)
              }}
            >
              <div className="flex flex-col gap-2 mb-3 border-b border-slate-800 pb-3">
                <div className="flex items-center gap-2">
                  <Truck size={16} className="text-blue-400" />
                  <span className="font-black text-white text-[10px] uppercase tracking-widest">Solicitudes de Pedidos</span>
                </div>
                <div className="text-sm font-bold text-indigo-400 leading-tight">
                  {activeTooltip.product.name}
                </div>
              </div>

              <div className="space-y-2 max-h-[320px] overflow-auto custom-scrollbar pr-1">
                {activeTooltip.product.filteredPendingOrders && activeTooltip.product.filteredPendingOrders.length > 0 ? (
                  activeTooltip.product.filteredPendingOrders.map((o, idx) => (
                    <div key={idx} className="flex justify-between items-center bg-slate-800/40 p-3 rounded-2xl border border-slate-700/50 hover:bg-slate-800/60 transition-colors">
                      <div className="flex flex-col gap-2">
                        <div className="flex flex-col">
                          <span className="text-[10px] font-black text-white uppercase tracking-tighter">
                            {o.order_name || 'N/A'}
                          </span>
                          <div className="grid grid-cols-[1fr_auto_1fr] items-center gap-3 mt-1.5 bg-slate-950/20 p-2 rounded-xl border border-slate-700/30">
                            <div className="flex flex-col min-w-0">
                              <span className="text-[7px] font-black text-slate-500 uppercase leading-none mb-1">Origen</span>
                              <span className="text-[9px] font-bold text-indigo-400 uppercase leading-tight whitespace-normal" title={o.supplier}>{o.supplier || 'N/A'}</span>
                            </div>
                            <div className="flex items-center justify-center bg-slate-900 w-5 h-5 rounded-full border border-slate-700/50">
                              <ArrowRight size={8} className="text-slate-500" />
                            </div>
                            <div className="flex flex-col min-w-0 text-right">
                              <span className="text-[7px] font-black text-slate-500 uppercase leading-none mb-1">Destino</span>
                              <span className="text-[9px] font-bold text-emerald-400 uppercase leading-tight whitespace-normal" title={getWarehouseDisplayName(warehouses.find(w => w.id === o.warehouse_id))}>
                                {getWarehouseDisplayName(warehouses.find(w => w.id === o.warehouse_id)) || 'N/A'}
                              </span>
                            </div>
                          </div>
                        </div>
                        <div className="grid grid-cols-2 gap-0 border-t border-slate-800/50 pt-2">
                          <div className="flex flex-col items-center border-r border-slate-800/50">
                            <span className="text-[7px] font-bold text-slate-600 uppercase mb-0.5">Fecha Pedido</span>
                            <span className="text-[10px] font-mono text-slate-400 font-bold">
                              {o.date_order ? o.date_order.substring(0, 10) : (o.create_date ? o.create_date.substring(0, 10) : '-')}
                            </span>
                          </div>
                          <div className="flex flex-col items-center">
                            <span className="text-[7px] font-bold text-emerald-500/70 uppercase mb-0.5">Llegada Estimada</span>
                            <span className="text-[10px] font-mono text-emerald-400 font-bold">
                              {o.date_planned ? o.date_planned.substring(0, 10) : '-'}
                            </span>
                          </div>
                        </div>
                      </div>
                      <div className="text-right bg-slate-900/50 p-2 rounded-xl border border-slate-700/30 min-w-[50px]">
                        <span className="text-[7px] font-black text-slate-500 uppercase block mb-0.5">Cant.</span>
                        <span className="text-sm font-black text-white leading-none">{o.qty}</span>
                      </div>
                    </div>
                  ))
                ) : (
                  <div className="text-xs text-slate-500 italic py-2">No hay detalles disponibles</div>
                )}
              </div>
            </div>
          )
        })()
      }

      {/* Transfer Confirm Modal */}
      <AnimatePresence mode="wait">
        {transferToConfirm && (
          <div className="fixed inset-0 z-[110] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setTransferToConfirm(null)}
              className="absolute inset-0 bg-slate-950/80 backdrop-blur-md"
            />
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              transition={{ duration: 0.15, ease: "easeOut" }}
              className="relative w-full max-w-2xl bg-slate-900 border border-slate-800 rounded-3xl shadow-2xl overflow-hidden"
            >
              <div className="p-8 pb-4">
                <div className="flex items-center gap-4 mb-6">
                  <div className="p-3 bg-emerald-500/10 rounded-2xl text-emerald-400">
                    <ArrowRightLeft size={24} />
                  </div>
                  <div>
                    <h3 className="text-xl font-black text-white uppercase tracking-tight">Confirmar Traspaso</h3>
                    <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">Verifica los detalles del movimiento</p>
                  </div>
                </div>

                <div className="space-y-4 max-h-[350px] overflow-auto custom-scrollbar pr-2 py-1">
                  {transferToConfirm.items.map((item, idx) => (
                    <div key={idx} className="p-3 bg-slate-950/40 rounded-2xl border border-slate-800/50 flex items-center justify-between gap-4 group">
                      <div className="flex-1 min-w-0">
                        <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest block mb-0.5">Producto</span>
                        <span className="text-xs font-bold text-white leading-tight block">
                          {item.product?.name || item.product?.product_name || 'Producto Desconocido'}
                        </span>
                      </div>
                      <div className="flex items-center gap-4 shrink-0">
                        <div className="text-right flex flex-col items-end">
                          <span className="text-[9px] text-rose-500/70 font-black uppercase tracking-widest block mb-0.5">Dispo.</span>
                          <span className="text-[11px] font-black text-rose-400 font-mono bg-slate-950 border border-rose-500/20 px-2 py-1 rounded-lg shadow-inner">
                            {Math.floor(item.product.stock_by_wh?.[transferToConfirm.fromId] || 0)}
                          </span>
                        </div>
                        <div className="flex flex-col items-end mr-2">
                          <span className="text-[9px] text-emerald-500/70 font-black uppercase tracking-widest block mb-0.5 text-right">Cant.</span>
                          <input
                            type="number"
                            min="1"
                            max={Math.floor(item.product.stock_by_wh?.[transferToConfirm.fromId] || 999999)}
                            value={modalQuantities[item.product.id] || ''}
                            onChange={(e) => {
                              const maxVal = Math.floor(item.product.stock_by_wh?.[transferToConfirm.fromId] || 0);
                              const rawVal = e.target.value;

                              if (rawVal === '') {
                                setModalQuantities(prev => ({ ...prev, [item.product.id]: '' }));
                                return;
                              }

                              const parsed = parseInt(rawVal, 10);
                              let newQty = isNaN(parsed) ? 1 : parsed;

                              if (newQty > maxVal) newQty = maxVal;
                              if (newQty < 1) newQty = 1;

                              setModalQuantities(prev => ({ ...prev, [item.product.id]: newQty.toString() }));

                              const newItems = [...transferToConfirm.items];
                              newItems[idx] = { ...newItems[idx], qty: newQty };
                              setTransferToConfirm({ ...transferToConfirm, items: newItems });
                              setTransferQuantities(prev => ({ ...prev, [item.product.id]: newQty.toString() }));
                            }}
                            onBlur={() => {
                              if (modalQuantities[item.product.id] === '' || modalQuantities[item.product.id] === '0') {
                                const defaultQty = 1;
                                setModalQuantities(prev => ({ ...prev, [item.product.id]: defaultQty.toString() }));
                                const newItems = [...transferToConfirm.items];
                                newItems[idx] = { ...newItems[idx], qty: defaultQty };
                                setTransferToConfirm({ ...transferToConfirm, items: newItems });
                                setTransferQuantities(prev => ({ ...prev, [item.product.id]: defaultQty.toString() }));
                              }
                            }}
                            placeholder="0"
                            className="w-14 bg-slate-900 border border-slate-700/50 rounded-lg text-center text-white py-1 font-mono text-sm font-black focus:border-emerald-500/50 focus:outline-none transition-all placeholder:text-slate-700"
                          />
                        </div>
                        <button
                          onClick={() => {
                            const newItems = transferToConfirm.items.filter((_, i) => i !== idx);
                            // Sincronizar borrado con la tabla principal
                            setTransferQuantities(prev => ({ ...prev, [item.product.id]: '' }));

                            if (newItems.length === 0) {
                              setTransferToConfirm(null);
                            } else {
                              setTransferToConfirm({ ...transferToConfirm, items: newItems });
                            }
                          }}
                          className="p-2 text-slate-600 hover:text-rose-500 hover:bg-rose-500/10 rounded-xl transition-all"
                          title="Eliminar del traspaso"
                        >
                          <Trash2 size={14} />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>

                <div className="grid grid-cols-2 gap-3 mt-4">
                  <div className="p-4 bg-slate-950/40 rounded-2xl border border-slate-800/50">
                    <span className="text-[10px] text-slate-500 font-black uppercase tracking-widest block mb-1 text-center">De:</span>
                    <span className="text-xs font-bold text-rose-400 block text-center truncate">{transferToConfirm.fromName}</span>
                  </div>
                  <div className="p-4 bg-slate-950/40 rounded-2xl border border-emerald-500/20">
                    <span className="text-[10px] text-slate-500 font-black uppercase tracking-widest block mb-1 text-center">A:</span>
                    <span className="text-xs font-bold text-emerald-400 block text-center truncate">{transferToConfirm.toName}</span>
                  </div>
                </div>

                <div className="mt-6 flex items-center gap-2 p-3 bg-blue-500/5 border border-blue-500/10 rounded-xl">
                  <AlertCircle size={14} className="text-blue-400 shrink-0" />
                  <p className="text-[10px] text-blue-300 font-medium leading-tight">
                    Esta acción registrará el traspaso de stock entre sucursales dentro de Odoo.
                  </p>
                </div>
              </div>

              <div className="p-6 bg-slate-950/30 border-t border-slate-800 flex gap-3">
                <button
                  onClick={() => setTransferToConfirm(null)}
                  className="flex-1 px-6 py-3 bg-slate-800 hover:bg-slate-700 text-white text-xs font-black uppercase tracking-widest rounded-xl transition-all"
                >
                  Cancelar
                </button>
                <button
                  onClick={() => {
                    // 1. Guardar como Pendiente (En Camino)
                    const now = new Date();
                    const timeStr = `${now.getHours().toString().padStart(2, '0')}${now.getMinutes().toString().padStart(2, '0')}`;
                    const randomPart = Math.floor(Math.random() * 1000).toString().padStart(3, '0');

                    const newOrder: TransferOrder = {
                      id: `TR-${timeStr}-${randomPart}`,
                      items: transferToConfirm.items,
                      fromName: transferToConfirm.fromName,
                      toName: transferToConfirm.toName,
                      fromId: transferToConfirm.fromId,
                      toId: transferToConfirm.toId,
                      timestamp: now.toISOString(),
                      status: 'pending'
                    };

                    setPendingTransfers(prev => [newOrder, ...prev]);

                    // Log to history
                    logTransferHistory('created', newOrder);

                    // 2. Simular envío (Crea el envío en tránsito en el sistema)
                    alert(`¡${transferToConfirm.items.length} productos en camino a ${transferToConfirm.toName}!`);
                    setTransferToConfirm(null);
                    setTransferQuantities({}); // Limpiar hoja de trabajo (mantiene sala, filtros y búsqueda)
                  }}
                  className="flex-1 px-6 py-3 bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-black uppercase tracking-widest rounded-xl transition-all shadow-lg shadow-emerald-900/40 active:scale-95 font-bold"
                >
                  Confirmar {transferToConfirm.items.length} Traspasos
                </button>
              </div>

            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Pending Transfers Modal (List Only) */}
      <AnimatePresence mode="wait">
        {showPendingModal && (
          <div className="fixed inset-0 z-[120] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowPendingModal(false)}
              className="absolute inset-0 bg-slate-950/90 backdrop-blur-md"
            />
            <motion.div
              initial={{ scale: 0.95, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.95, opacity: 0, y: 20 }}
              className="relative w-full max-w-3xl max-h-[80vh] bg-slate-900 border border-slate-800 rounded-[2.5rem] shadow-2xl overflow-hidden flex flex-col"
            >
              <div className="p-8 border-b border-slate-800 flex items-center justify-between">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-emerald-500/10 rounded-2xl text-emerald-400 shadow-inner">
                    <Truck size={24} />
                  </div>
                  <div>
                    <h2 className="text-2xl font-black text-white uppercase tracking-tight">Traspasos en Camino</h2>
                    <p className="text-[10px] text-slate-500 font-bold uppercase tracking-[0.2em]">Mercadería en tránsito hacia su destino</p>
                  </div>
                </div>
                <button
                  onClick={() => setShowPendingModal(false)}
                  className="p-3 hover:bg-slate-800 rounded-2xl transition-all group"
                >
                  <X className="text-slate-500 group-hover:text-white" size={20} />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto p-8 space-y-4 custom-scrollbar">
                {pendingTransfers.length === 0 ? (
                  <div className="flex flex-col items-center justify-center py-20 text-slate-600 border-2 border-dashed border-slate-800 rounded-[2rem]">
                    <div className="p-6 bg-slate-800/30 rounded-full mb-4">
                      <Archive size={48} className="opacity-20 text-emerald-500" />
                    </div>
                    <p className="font-bold uppercase tracking-widest text-xs">No hay envíos en tránsito actualmente</p>
                  </div>
                ) : (
                  pendingTransfers.map((order) => (
                    <div
                      key={order.id}
                      onClick={() => setSelectedTransferForDetails(order)}
                      className="w-full cursor-pointer text-left bg-slate-950/40 border border-slate-800/50 rounded-3xl p-5 flex items-center justify-between hover:border-emerald-500/30 hover:bg-slate-900/50 transition-all shadow-lg group"
                    >
                      <div className="flex items-center gap-6">
                        <div className="flex flex-col gap-1 shrink-0">
                          <span className="bg-emerald-500/10 text-emerald-400 text-[10px] font-black px-3 py-1 rounded-lg border border-emerald-500/20 whitespace-nowrap w-fit">
                            {order.id}
                          </span>
                          <span className="text-[9px] font-mono font-bold text-slate-500 uppercase ml-1">
                            {(() => { const d = new Date(order.timestamp); const pad = (n: number) => String(n).padStart(2,'0'); return `${pad(d.getDate())}/${pad(d.getMonth()+1)}/${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`; })()}
                          </span>
                        </div>

                        <div className="h-8 w-px bg-slate-800 hidden sm:block"></div>

                        <div className="flex flex-col">
                          <div className="flex items-center gap-2">
                            <span className="text-xs font-black text-rose-400 uppercase tracking-tight">{order.fromName}</span>
                            <ArrowRight size={10} className="text-slate-600" />
                            <span className="text-xs font-black text-emerald-400 uppercase tracking-tight">{order.toName}</span>
                          </div>
                          <div className="text-[10px] text-slate-500 font-bold uppercase tracking-widest mt-0.5">
                            {order.items.length} {order.items.length === 1 ? 'Producto' : 'Productos'} en tránsito
                          </div>
                        </div>
                      </div>

                      <div className="flex items-center gap-4">
                        <div className="flex items-center gap-2">
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              if (confirm(`¿Confirmas que la mercadería de ${order.id} ha llegado correctamente?`)) {
                                setPendingTransfers(prev => prev.filter(t => t.id !== order.id));
                                logTransferHistory('confirmed', order);
                                alert('Stock actualizado. Los productos ya están disponibles en ' + order.toName);
                              }
                            }}
                            className="h-8 w-8 flex items-center justify-center border border-emerald-500/30 text-emerald-500 hover:bg-emerald-500 hover:text-white rounded-lg transition-all"
                            title="Confirmar Recepción"
                          >
                            <Check size={14} strokeWidth={3} />
                          </button>

                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              if (confirm('¿Estás seguro de que quieres cancelar este traspaso? Se eliminará del registro.')) {
                                setPendingTransfers(prev => prev.filter(t => t.id !== order.id));
                                logTransferHistory('deleted', order);
                              }
                            }}
                            className="h-8 w-8 flex items-center justify-center border border-rose-500/30 text-rose-500 hover:bg-rose-500 hover:text-white rounded-lg transition-all"
                            title="Eliminar"
                          >
                            <Trash2 size={14} />
                          </button>

                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              setSelectedTransferForDetails(order);
                            }}
                            className="h-8 flex items-center gap-2 px-3 bg-slate-800/50 hover:bg-slate-800 text-slate-400 hover:text-white rounded-lg transition-all border border-slate-700/50 hover:border-slate-600 group/btn"
                          >
                            <span className="text-[9px] font-bold uppercase tracking-wider hidden sm:inline group-hover/btn:text-emerald-400 transition-colors">VER</span>
                            <ChevronRight size={14} className="group-hover/btn:text-emerald-400 transition-colors" />
                          </button>
                        </div>
                      </div>
                    </div>
                  ))
                )}
              </div>

              <div className="p-8 bg-slate-950/30 border-t border-slate-800 flex justify-between items-center text-slate-500">
                <span className="text-[10px] font-black uppercase tracking-widest">
                  {pendingTransfers.length} Envío(s) activo(s)
                </span>
                <div className="flex items-center gap-3">
                  <button
                    onClick={handleDownloadAllTransfersExcel}
                    disabled={pendingTransfers.length === 0}
                    className="px-6 py-3 flex items-center gap-2 bg-emerald-500/15 hover:bg-emerald-500 text-emerald-400 hover:text-white border border-emerald-500/30 text-[10px] font-black uppercase tracking-widest rounded-xl transition-all disabled:opacity-30 disabled:cursor-not-allowed disabled:hover:bg-emerald-500/15 disabled:hover:text-emerald-400"
                    title="Descargar un solo Excel con todos los traspasos en camino"
                  >
                    <FileSpreadsheet size={14} />
                    Excel (todos)
                  </button>
                  <button
                    onClick={() => setShowPendingModal(false)}
                    className="px-8 py-3 bg-slate-800 hover:bg-slate-700 text-white text-[10px] font-black uppercase tracking-widest rounded-xl transition-all"
                  >
                    Cerrar
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Selected Transfer Detail Modal */}
      <AnimatePresence mode="wait">
        {selectedTransferForDetails && (
          <div className="fixed inset-0 z-[130] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setSelectedTransferForDetails(null)}
              className="absolute inset-0 bg-slate-950/95 backdrop-blur-xl"
            />
            <motion.div
              initial={{ scale: 0.9, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.9, opacity: 0, y: 20 }}
              className="relative w-full max-w-3xl max-h-[85vh] bg-slate-900 border border-slate-800 rounded-[2.5rem] shadow-2xl overflow-hidden flex flex-col"
            >
              <div className="p-8 border-b border-slate-800 flex items-center justify-between bg-slate-900/50">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-emerald-500/10 rounded-2xl text-emerald-400">
                    <Package size={24} />
                  </div>
                  <div>
                    <h3 className="text-xl font-black text-white uppercase tracking-tight whitespace-nowrap">{selectedTransferForDetails.id}</h3>
                    <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest">Desglose de productos y confirmación de llegada</p>
                  </div>
                </div>
                <button
                  onClick={() => setSelectedTransferForDetails(null)}
                  className="p-3 hover:bg-slate-800 rounded-2xl transition-all"
                >
                  <X className="text-slate-500" size={20} />
                </button>
              </div>

              <div className="px-8 pt-8 pb-4 bg-slate-900/40 border-b border-slate-800/50">
                <div className="grid grid-cols-2 gap-4">
                  <div className="bg-slate-950/40 p-5 rounded-3xl border border-rose-500/10">
                    <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest block mb-1">Origen</span>
                    <span className="text-sm font-black text-white uppercase">{selectedTransferForDetails.fromName}</span>
                  </div>
                  <div className="bg-slate-950/40 p-5 rounded-3xl border border-emerald-500/10">
                    <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest block mb-1">Destino</span>
                    <span className="text-sm font-black text-white uppercase">{selectedTransferForDetails.toName}</span>
                  </div>
                </div>
              </div>

              <div className="p-8 pt-6 flex-1 overflow-y-auto custom-scrollbar space-y-6">
                <div className="space-y-3">
                  <h4 className="text-[10px] text-slate-500 font-black uppercase tracking-widest ml-1">Contenido del Envío ({selectedTransferForDetails.items.length})</h4>
                  <div className="flex flex-col rounded-3xl border border-slate-800/50 relative isolate overflow-y-auto custom-scrollbar max-h-[500px]">
                    <div className="sticky top-0 z-10 flex items-center p-3 bg-slate-900 border-b border-slate-800 text-[9px] font-black text-slate-500 uppercase tracking-wider rounded-t-3xl shadow-sm">
                      <div className="w-[120px] shrink-0">Código</div>
                      <div className="flex-1">Producto</div>
                      <div className="w-[60px] text-center">Cant.</div>
                    </div>
                    {selectedTransferForDetails.items.map((item, idx) => {
                      // Robust extraction of product data
                      const itemProduct = item.product || {};
                      let product = itemProduct;

                      // If name is missing, try to find it in the global products list by ID
                      if (!product.name || product.name === 'Producto Desconocido') {
                        const productId = product.id || product.product_id;
                        if (productId) {
                          const found = products.find(p => String(p.id) === String(productId));
                          if (found) product = found;
                        }
                      }

                      // Final fallback if name is still missing
                      if (!product.name) {
                        product = { ...product, name: 'Producto Desconocido', barcode: product.barcode || '-' };
                      }

                      return (
                        <div key={idx} className="flex items-center p-4 bg-slate-950/40 border-b border-slate-800/50 last:border-0 last:rounded-b-3xl hover:bg-slate-900/50 transition-colors">
                          <div className="w-[120px] shrink-0 mr-4">
                            <span className="text-[10px] font-mono text-slate-400 bg-slate-900/50 px-2 py-1 rounded-lg border border-slate-800">{product.barcode || '-'}</span>
                          </div>
                          <div className="flex-1 min-w-0 mr-4">
                            <span className="text-[11px] font-bold text-slate-200 block line-clamp-2 leading-tight">{product.name}</span>
                          </div>
                          <div className="w-[60px] flex justify-center shrink-0">
                            <div className="bg-slate-900 px-3 py-1 rounded-xl border border-slate-800 text-center min-w-[50px]">
                              <span className="text-sm font-black text-emerald-400 font-mono">{item.qty}</span>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>

              <div className="p-8 bg-slate-950/30 border-t border-slate-800 grid grid-cols-2 gap-4">
                <button
                  onClick={() => {
                    if (confirm('¿Estás seguro de que quieres cancelar este traspaso? Se eliminará del registro.')) {
                      setPendingTransfers(prev => prev.filter(t => t.id !== selectedTransferForDetails.id));
                      logTransferHistory('deleted', selectedTransferForDetails);
                      setSelectedTransferForDetails(null);
                    }
                  }}
                  className="px-6 py-4 bg-rose-600 hover:bg-rose-500 text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all shadow-xl shadow-rose-900/40 flex items-center justify-center gap-2"
                >
                  <Trash2 size={16} strokeWidth={3} />
                  Eliminar
                </button>
                <button
                  onClick={() => {
                    if (confirm(`¿Confirmas que la mercadería de ${selectedTransferForDetails.id} ha llegado correctamente?`)) {
                      setPendingTransfers(prev => prev.filter(t => t.id !== selectedTransferForDetails.id));
                      logTransferHistory('confirmed', selectedTransferForDetails);
                      setSelectedTransferForDetails(null);
                      alert('Stock actualizado. Los productos ya están disponibles en ' + selectedTransferForDetails.toName);
                    }
                  }}
                  className="px-6 py-4 bg-emerald-600 hover:bg-emerald-500 text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all shadow-xl shadow-emerald-900/40 flex items-center justify-center gap-2"
                >
                  <Check size={16} strokeWidth={3} />
                  Confirmar Recepción
                </button>
                <button
                  onClick={() => handleDownloadTxt(selectedTransferForDetails)}
                  className="col-span-2 px-6 py-3 bg-slate-900/50 border border-slate-700/50 hover:bg-slate-800 text-slate-400 hover:text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all flex items-center justify-center gap-2"
                >
                  <FileSpreadsheet size={16} />
                  Descargar Código de Barras (TXT)
                </button>
              </div>

            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Product Stock Report Modal (Vista Global) */}
      <AnimatePresence mode="wait">
        {selectedProduct && (
          <div className="fixed inset-0 z-[140] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setSelectedProduct(null)}
              className="absolute inset-0 bg-slate-950/90 backdrop-blur-xl"
            />
            <motion.div
              initial={{ scale: 0.9, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.9, opacity: 0, y: 20 }}
              className="relative w-full max-w-4xl max-h-[85vh] bg-slate-900 border border-slate-800 rounded-[2.5rem] shadow-2xl overflow-hidden flex flex-col"
            >
              {/* Header */}
              <div className="p-6 pb-0 border-b border-slate-800 bg-slate-900/50">
                <div className="flex items-center justify-between mb-4">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-indigo-500/10 rounded-2xl text-indigo-400">
                      <Box size={24} />
                    </div>
                    <div>
                      <h3 className="text-xl font-black text-white uppercase tracking-tight line-clamp-1">{selectedProduct.name}</h3>
                      <div className="flex items-center gap-2 mt-0.5">
                        <span className="text-[10px] text-slate-500 font-bold uppercase tracking-widest">{selectedProduct.barcode}</span>
                        <span className="text-slate-700">•</span>
                        <span className="text-[10px] text-slate-500 font-bold uppercase tracking-widest">{selectedProduct.provider}</span>
                      </div>
                    </div>
                  </div>
                  <button
                    onClick={() => setSelectedProduct(null)}
                    className="p-3 hover:bg-slate-800 rounded-2xl transition-all"
                  >
                    <X className="text-slate-500" size={20} />
                  </button>
                </div>
                {/* Tab bar */}
                <div className="flex gap-1 px-1">
                  {[
                    { key: 'table' as const,  label: 'Sucursales',         icon: <Store size={13} /> },
                    { key: 'transit' as const, label: 'En Tránsito',        icon: <Truck size={13} /> },
                    { key: 'minmax' as const,  label: 'Calc. Min/Max',      icon: <BarChart3 size={13} /> },
                  ].map(tab => (
                    <button
                      key={tab.key}
                      onClick={() => {
                        setProductDetailTab(tab.key);
                        setShowInTransitDetails(tab.key === 'transit');
                      }}
                      className={`flex items-center gap-1.5 px-4 py-2.5 rounded-t-xl text-[10px] font-black uppercase tracking-wider transition-all border-b-2 ${
                        productDetailTab === tab.key
                          ? tab.key === 'minmax'
                            ? 'border-emerald-400 text-emerald-400 bg-emerald-500/5'
                            : 'border-indigo-400 text-white bg-slate-800/50'
                          : 'border-transparent text-slate-500 hover:text-slate-300 hover:bg-slate-800/30'
                      }`}
                    >
                      {tab.icon}
                      {tab.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Stats Overview */}
              <div className="p-8 pb-4 grid grid-cols-6 gap-4">
                <div className="bg-slate-950/40 p-5 rounded-3xl border border-slate-800/50 flex flex-col">
                  <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest mb-1">Stock Global</span>
                  <span className="text-2xl font-black text-white">{Number((selectedProduct.total_stock ?? selectedProduct.currentStock).toFixed(3))}</span>
                </div>
                <div className="bg-slate-950/40 p-5 rounded-3xl border border-slate-800/50 flex flex-col">
                  <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest mb-1">Ventas (30d)</span>
                  <span className="text-2xl font-black text-indigo-400">{Number((selectedProduct.currentSalesGlobal || 0).toFixed(3))}</span>
                </div>
                <div className="bg-slate-950/40 p-5 rounded-3xl border border-slate-800/50 flex flex-col">
                  <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest mb-1">Cobertura</span>
                  {(() => {
                    const cov = selectedProduct.coverage_global ?? selectedProduct.coverage;
                    const colorClass = cov < 7 ? "text-rose-500" : cov < 15 ? "text-amber-500" : "text-emerald-400";
                    const isNoSales = cov >= 999;
                    return (
                      <span className={`text-2xl font-black ${colorClass} flex flex-col justify-end h-full`}>
                        {isNoSales ? (
                          <span className="text-sm font-black uppercase tracking-tight">SIN VENTAS</span>
                        ) : (
                          <>
                            {Math.round(cov)} <span className="text-[10px] text-slate-600">DÍAS</span>
                          </>
                        )}
                      </span>
                    );
                  })()}
                </div>
                <div
                  onClick={() => setShowInTransitDetails(!showInTransitDetails)}
                  className={`p-5 rounded-3xl border flex flex-col cursor-pointer transition-all ${showInTransitDetails ? 'bg-blue-500/10 border-blue-500/40 shadow-lg shadow-blue-500/20' : 'bg-slate-950/40 border-slate-800/50 hover:bg-slate-900/40'}`}
                >
                  <span className={`text-[9px] font-black uppercase tracking-widest mb-1 ${showInTransitDetails ? 'text-blue-400' : 'text-slate-500'}`}>En Tránsito</span>
                  <div className="flex items-center justify-between">
                    <span className="text-2xl font-black text-blue-400">{selectedProduct.currentPending || 0}</span>
                    <ChevronRight size={16} className={`text-blue-400 transition-transform ${showInTransitDetails ? 'rotate-90' : ''}`} />
                  </div>
                </div>
                {(() => {
                  // Mín/Máx y Stock de Seguridad TOTAL (todas las salas con historial):
                  // misma regla que el export Odoo — suma los valores CRUDOS (sin redondear)
                  // de cada sala y redondea el total una sola vez, para no inflar sumando
                  // valores ya redondeados por sala.
                  const xyzWh: Record<string, number[]> = (selectedProduct as any).xyz_wh || {}
                  const abcByWh: Record<string, any> = (selectedProduct as any).abc_by_wh || {}
                  const xyzClassTotal = (selectedProduct as any).xyz_360d || 'X'
                  const uomPackageTotal = (selectedProduct as any).uom_package || 0
                  const defaultCodeTotal = (selectedProduct as any).default_code || ''
                  let totalMinRaw = 0, totalMaxRaw = 0, totalSsRaw = 0, hasAnyWh = false
                  for (const [wid, monthlySales] of Object.entries(xyzWh)) {
                    if (!Array.isArray(monthlySales) || !monthlySales.some(v => v > 0)) continue
                    const abcClassWh = abcByWh[wid]?.category || (selectedProduct as any).abc_category || 'C'
                    const out = calculateMinMax({
                      monthlySales, abcClass: abcClassWh, xyzClass: xyzClassTotal,
                      uomPackage: uomPackageTotal, defaultCode: defaultCodeTotal,
                    })
                    if (!out.reference) continue
                    totalMinRaw += out.reference.minRaw
                    totalMaxRaw += out.reference.maxRaw
                    totalSsRaw += out.reference.safetyStockRaw
                    hasAnyWh = true
                  }
                  const totalMin = hasAnyWh ? roundMinMax(totalMinRaw, defaultCodeTotal, 0, 'min') : null
                  const totalMax = hasAnyWh ? roundMinMax(totalMaxRaw, defaultCodeTotal, 0, 'max') : null
                  const totalSs = hasAnyWh ? roundMinMax(totalSsRaw, defaultCodeTotal, 0, 'min') : null
                  return (
                    <>
                      <div className="bg-slate-950/40 p-5 rounded-3xl border border-slate-800/50 flex flex-col">
                        <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest mb-1">Mín/Máx</span>
                        {hasAnyWh ? (
                          <span className="text-2xl font-black text-white">{totalMin}<span className="text-slate-600">/</span>{totalMax}</span>
                        ) : (
                          <span className="text-sm font-black text-slate-600 uppercase tracking-tight">Sin datos</span>
                        )}
                      </div>
                      <div className="bg-slate-950/40 p-5 rounded-3xl border border-slate-800/50 flex flex-col">
                        <span className="text-[9px] text-slate-500 font-black uppercase tracking-widest mb-1">Stock Seguridad</span>
                        {hasAnyWh ? (
                          <span className="text-2xl font-black text-amber-400">{totalSs}</span>
                        ) : (
                          <span className="text-sm font-black text-slate-600 uppercase tracking-tight">Sin datos</span>
                        )}
                      </div>
                    </>
                  )
                })()}
              </div>

              {/* AI Analysis Section */}
              <div className="px-8 pb-4">
                <div className="bg-gradient-to-br from-indigo-500/10 to-purple-500/10 rounded-3xl border border-indigo-500/20 p-6 relative overflow-hidden group">
                  <div className="absolute top-0 right-0 p-4 opacity-10 group-hover:opacity-20 transition-opacity pointer-events-none">
                    <BrainCircuit size={64} className="text-indigo-400" />
                  </div>

                  <div className="flex items-center justify-between mb-4 relative z-20">
                    <div className="flex items-center gap-3">
                      <div className="p-2 bg-indigo-500 rounded-xl shadow-lg shadow-indigo-500/30">
                        <BrainCircuit size={18} className="text-white" />
                      </div>
                      <h4 className="text-xs font-black text-white uppercase tracking-widest">Asistente Estratégico IA</h4>
                    </div>

                    {!aiAnalysis && !isAnalyzing && (
                      <button
                        onClick={handleAnalyzeProduct}
                        className="text-[10px] font-black text-indigo-400 hover:text-white bg-indigo-500/10 hover:bg-indigo-500 px-4 py-2 rounded-xl transition-all border border-indigo-500/30 active:scale-95"
                      >
                        GENERAR ANÁLISIS
                      </button>
                    )}
                  </div>

                  <div className="relative z-10">
                    {isAnalyzing ? (
                      <div className="flex items-center gap-3 py-2">
                        <RefreshCw size={16} className="animate-spin text-indigo-400" />
                        <p className="text-xs text-indigo-300 font-bold animate-pulse">Analizando datos del producto...</p>
                      </div>
                    ) : aiAnalysis ? (
                      <p className="text-sm text-slate-200 font-medium leading-relaxed italic">
                        "{aiAnalysis.replace(/\.0\b/g, '')}"
                      </p>
                    ) : (
                      <p className="text-xs text-slate-500 font-bold uppercase tracking-wide">
                        Haz clic en el botón para obtener una recomendación logística basada en IA.
                      </p>
                    )}
                  </div>
                </div>
              </div>

              <div className="flex-1 overflow-hidden flex flex-col min-h-0 relative">
                <AnimatePresence mode="wait">
                  {productDetailTab === 'minmax' ? (
                    /* ===== PESTAÑA CALCULADORA MIN/MAX ===== */
                    <motion.div
                      key="minmax-view"
                      initial={{ opacity: 0, x: 20 }}
                      animate={{ opacity: 1, x: 0 }}
                      exit={{ opacity: 0, x: -20 }}
                      className="flex-1 overflow-y-auto custom-scrollbar px-6 py-4 min-h-0"
                    >
                      {(() => {
                        // Collect available warehouses that have xyz_wh data for this product
                        const xyzWh: Record<string, number[]> = (selectedProduct as any).xyz_wh || {}
                        const availableWhs = Object.keys(xyzWh).filter(k => xyzWh[k] && xyzWh[k].some((v: number) => v > 0))
                        const activeWhId = minMaxWhId || availableWhs[0] || null

                        // Get ABC class for this warehouse
                        const abcByWh: Record<string, any> = (selectedProduct as any).abc_by_wh || {}
                        const abcEntry = abcByWh[activeWhId || ''] || {}
                        const abcClass = abcEntry.category || (selectedProduct as any).abc_category || 'C'
                        const xyzClass = (selectedProduct as any).xyz_360d || 'X'

                        // Total Mín/Máx sumando todas las sucursales (misma regla que la tarjeta
                        // resumen: suma valores crudos por sucursal y redondea el total una vez)
                        const uomPackageAll = (selectedProduct as any).uom_package || 0
                        const defaultCodeAll = (selectedProduct as any).default_code || ''
                        let totalMinRawAll = 0, totalMaxRawAll = 0, hasAnyWhForTotal = false
                        for (const whId of availableWhs) {
                          const abcClassWh = abcByWh[whId]?.category || (selectedProduct as any).abc_category || 'C'
                          const outWh = calculateMinMax({
                            monthlySales: xyzWh[whId], abcClass: abcClassWh, xyzClass,
                            uomPackage: uomPackageAll, defaultCode: defaultCodeAll,
                          })
                          if (!outWh.reference) continue
                          totalMinRawAll += outWh.reference.minRaw
                          totalMaxRawAll += outWh.reference.maxRaw
                          hasAnyWhForTotal = true
                        }
                        const totalMinAll = hasAnyWhForTotal ? roundMinMax(totalMinRawAll, defaultCodeAll, 0, 'min') : null
                        const totalMaxAll = hasAnyWhForTotal ? roundMinMax(totalMaxRawAll, defaultCodeAll, 0, 'max') : null

                        const sales: number[] = activeWhId ? (xyzWh[activeWhId] || []) : []
                        const result: MinMaxOutput = calculateMinMax({
                          monthlySales: sales,
                          abcClass,
                          xyzClass,
                          uomPackage: (selectedProduct as any).uom_package || 0,
                          defaultCode: (selectedProduct as any).default_code || '',
                        })

                        // Get current Odoo rule for this wh
                        const orderpoints: Record<string, any> = (selectedProduct as any).orderpoints_by_wh || {}
                        const rule = activeWhId ? orderpoints[activeWhId] : null
                        const odooMin = rule?.product_min_qty ?? null
                        const odooMax = rule?.product_max_qty ?? null

                        const monthLabels = getMonthLabels()

                        const layerColor = (key: 'base' | 'cv' | 'demand') => {
                          if (key === 'demand') return { bg: 'bg-emerald-500/10', border: 'border-emerald-500/30', text: 'text-emerald-400', badge: 'bg-emerald-500 text-white' }
                          if (key === 'cv')     return { bg: 'bg-violet-500/10', border: 'border-violet-500/30', text: 'text-violet-400', badge: 'bg-violet-500 text-white' }
                          return { bg: 'bg-slate-800/30', border: 'border-slate-700/50', text: 'text-slate-300', badge: 'bg-slate-600 text-white' }
                        }

                        const diffBadge = (calc: number | null, odoo: number | null, label: string) => {
                          if (calc === null || odoo === null) return null
                          const diff = calc - odoo
                          const absDiff = Math.abs(diff)
                          const pct = odoo > 0 ? absDiff / odoo : 0
                          const color = pct < 0.1 ? 'text-emerald-400 bg-emerald-500/10 border-emerald-500/20'
                            : pct < 0.3 ? 'text-amber-400 bg-amber-500/10 border-amber-500/20'
                            : 'text-rose-400 bg-rose-500/10 border-rose-500/20'
                          return (
                            <span className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[8px] font-black border ${color}`}>
                              {diff > 0 ? '+' : ''}{diff.toFixed(0)} {label}
                            </span>
                          )
                        }

                        return (
                          <div className="space-y-4">
                            {/* Warehouse selector + badges */}
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Sucursal:</span>
                              {availableWhs.length === 0 ? (
                                <span className="text-[10px] text-rose-400 font-bold">Sin historial mensual disponible</span>
                              ) : availableWhs.map(whId => {
                                const wh = warehouses.find(w => String(w.id) === whId)
                                return (
                                  <button
                                    key={whId}
                                    onClick={() => setMinMaxWhId(whId)}
                                    className={`px-3 py-1 rounded-lg text-[9px] font-black uppercase tracking-wide transition-all border ${
                                      (activeWhId === whId)
                                        ? 'bg-emerald-500 border-emerald-400 text-white shadow-lg shadow-emerald-500/20'
                                        : 'bg-slate-800/50 border-slate-700/50 text-slate-400 hover:bg-slate-700 hover:text-white'
                                    }`}
                                  >
                                    {getWarehouseDisplayName(wh) || whId}
                                  </button>
                                )
                              })}
                              <div className="flex items-center gap-1.5 ml-auto">
                                {hasAnyWhForTotal && (
                                  <span
                                    className="px-2 py-0.5 rounded text-[9px] font-black uppercase border bg-emerald-500/10 border-emerald-500/30 text-emerald-400"
                                    title="Suma de Mín/Máx de todas las sucursales con historial"
                                  >
                                    TOTAL: {totalMinAll}/{totalMaxAll}
                                  </span>
                                )}
                                <span className={`px-2 py-0.5 rounded text-[9px] font-black uppercase border ${
                                  abcClass === 'A' ? 'bg-amber-500/10 border-amber-500/30 text-amber-400'
                                  : abcClass === 'B' ? 'bg-slate-700 border-slate-600 text-slate-300'
                                  : 'bg-slate-800 border-slate-700 text-slate-400'
                                }`}>ABC: {abcClass}</span>
                                <span className={`px-2 py-0.5 rounded text-[9px] font-black uppercase border ${
                                  xyzClass === 'X' ? 'bg-blue-500/10 border-blue-500/30 text-blue-400'
                                  : xyzClass === 'Y' ? 'bg-violet-500/10 border-violet-500/30 text-violet-400'
                                  : 'bg-rose-500/10 border-rose-500/30 text-rose-400'
                                }`}>XYZ: {xyzClass}</span>
                              </div>
                            </div>

                            {/* Regla actual en Odoo */}
                            {(odooMin !== null || odooMax !== null) && (
                              <div className="flex items-center gap-3 bg-slate-800/20 border border-slate-700/30 rounded-2xl px-4 py-3">
                                <Warehouse size={14} className="text-slate-500 shrink-0" />
                                <span className="text-[9px] font-black text-slate-500 uppercase tracking-wider">Regla Odoo vigente:</span>
                                <span className="text-[10px] font-black text-slate-300">Min <span className="text-amber-400">{odooMin?.toFixed(0) ?? '—'}</span></span>
                                <span className="text-slate-600">·</span>
                                <span className="text-[10px] font-black text-slate-300">Max <span className="text-amber-400">{odooMax?.toFixed(0) ?? '—'}</span></span>
                              </div>
                            )}

                            {/* Results: 3 layers */}
                            {result.base === null ? (
                              <div className="py-12 text-center">
                                <AlertTriangle size={28} className="mx-auto text-amber-500 mb-2" />
                                <p className="text-xs text-slate-500 font-bold uppercase tracking-wider">Clase D/E — No aplica cálculo de Min/Max</p>
                              </div>
                            ) : (
                              <div className="space-y-3">
                                {/* Reference banner */}
                                <div className="flex items-center gap-2 px-1">
                                  <div className="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse" />
                                  <span className="text-[9px] font-black text-emerald-400 uppercase tracking-wider">
                                    Referencia para el analista: {result.isYZ ? 'Demanda Aplanada Ajustada (Y/Z)' : 'Base (X)'}
                                  </span>
                                  {result.serviceLevel !== null && (
                                    <span className="ml-auto text-[9px] font-black text-slate-500">Nivel de servicio: <span className="text-slate-300">{(result.serviceLevel * 100).toFixed(0)}%</span></span>
                                  )}
                                </div>

                                {/* Layer cards */}
                                {[
                                  { key: 'base' as const,   label: 'Base',                        sublabel: 'Todos los productos',    data: result.base,          isRef: !result.isYZ },
                                  { key: 'cv' as const,     label: 'Ajuste CV Normalizado',       sublabel: 'Solo Y/Z — ajuste directo', data: result.cvAdjusted, isRef: false },
                                  { key: 'demand' as const, label: 'Demanda Aplanada Ajustada',   sublabel: 'Solo Y/Z — serie reconstruida', data: result.demandAdjusted, isRef: result.isYZ },
                                ].map(({ key, label, sublabel, data, isRef }) => {
                                  if (!data) return null
                                  const c = layerColor(key)
                                  const isYZLayer = key !== 'base'
                                  const cvData = result.cvAdjusted
                                  const demData = result.demandAdjusted
                                  return (
                                    <div key={key} className={`relative rounded-2xl border p-4 ${c.bg} ${c.border} ${isRef ? 'ring-1 ring-emerald-400/40 shadow-lg shadow-emerald-500/10' : ''}`}>
                                      {isRef && (
                                        <div className="absolute -top-2.5 left-4">
                                          <span className="px-2 py-0.5 text-[8px] font-black uppercase tracking-widest bg-emerald-500 text-white rounded-full">Referencia</span>
                                        </div>
                                      )}
                                      <div className="flex items-start justify-between mb-3">
                                        <div>
                                          <p className={`text-[10px] font-black uppercase tracking-wider ${c.text}`}>{label}</p>
                                          <p className="text-[8px] text-slate-500 font-bold">{sublabel}</p>
                                        </div>
                                        <div className="flex items-center gap-2">
                                          {key === 'cv' && cvData && (
                                            <span className="text-[8px] font-black text-violet-400 bg-violet-500/10 border border-violet-500/20 px-1.5 py-0.5 rounded">
                                              Factor CV: {cvData.cvAdjustFactor.toFixed(3)}
                                            </span>
                                          )}
                                          {key === 'demand' && demData && (
                                            <span className="text-[8px] font-black text-emerald-400 bg-emerald-500/10 border border-emerald-500/20 px-1.5 py-0.5 rounded">
                                              Sell out sin pico: {demData.sellOutSinPico.toFixed(1)}
                                            </span>
                                          )}
                                        </div>
                                      </div>
                                      <div className="grid grid-cols-5 gap-2">
                                        {[
                                          { label: 'Sell Out Pond.', value: data.sellOutPonderado.toFixed(1), sub: 'u/mes' },
                                          { label: 'Desv. Est.',     value: data.stdDev.toFixed(2),          sub: '' },
                                          { label: 'Mínimo',         value: String(data.min),                sub: 'u', diffEl: diffBadge(data.min, odooMin, 'vs Odoo') },
                                          { label: 'Máximo',         value: String(data.max),                sub: 'u', diffEl: diffBadge(data.max, odooMax, 'vs Odoo') },
                                          { label: 'Stock Seg.',     value: String(data.safetyStock),        sub: 'u' },
                                        ].map(col => (
                                          <div key={col.label} className="bg-slate-950/40 rounded-xl p-2.5 flex flex-col gap-0.5">
                                            <span className="text-[7px] font-black text-slate-500 uppercase tracking-tight leading-none">{col.label}</span>
                                            <span className={`text-base font-black font-mono ${c.text} leading-none mt-0.5`}>{col.value}</span>
                                            {col.sub && <span className="text-[7px] text-slate-600 uppercase">{col.sub}</span>}
                                            {col.diffEl && <div className="mt-1">{col.diffEl}</div>}
                                          </div>
                                        ))}
                                      </div>
                                      {/* Peak months info */}
                                      {data.peakMonths.length > 0 && (
                                        <div className="mt-2 flex flex-wrap gap-1 items-center">
                                          <span className="text-[7px] font-black text-slate-600 uppercase">Picos detectados:</span>
                                          {data.peakMonths.map(i => (
                                            <span key={i} className="text-[7px] px-1.5 py-0.5 bg-rose-500/10 border border-rose-500/20 text-rose-400 rounded font-bold">
                                              {monthLabels[i]}
                                            </span>
                                          ))}
                                          <span className="text-[7px] text-slate-600 ml-1">Umbral: {data.peakThreshold.toFixed(1)} u</span>
                                        </div>
                                      )}
                                    </div>
                                  )
                                })}

                                {/* 12-month history table */}
                                <div className="mt-2">
                                  <p className="text-[9px] font-black text-slate-500 uppercase tracking-wider mb-2 px-1">Historial 12 meses — venta real vs. demanda aplanada</p>
                                  <div className="overflow-x-auto rounded-2xl border border-slate-800/50">
                                    <table className="w-full text-[9px]">
                                      <thead>
                                        <tr className="bg-slate-900/60">
                                          <td className="px-3 py-2 text-slate-500 font-black uppercase tracking-wide w-28">Capa</td>
                                          {monthLabels.map((m, i) => (
                                            <td key={i} className={`px-2 py-2 text-center font-black uppercase tracking-tighter ${
                                              result.base?.peakMonths.includes(i) ? 'text-rose-400' : 'text-slate-500'
                                            }`}>{m}</td>
                                          ))}
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-800/30">
                                        <tr className="hover:bg-slate-800/20">
                                          <td className="px-3 py-2 text-slate-400 font-bold">Venta real</td>
                                          {sales.map((v, i) => (
                                            <td key={i} className={`px-2 py-2 text-center font-mono font-bold ${
                                              result.base?.peakMonths.includes(i) ? 'text-rose-400 bg-rose-500/5' : 'text-slate-300'
                                            }`}>{v}</td>
                                          ))}
                                        </tr>
                                        <tr className="hover:bg-slate-800/20">
                                          <td className="px-3 py-2 text-slate-400 font-bold">Aplanada base</td>
                                          {(result.base?.flattenedDemand || []).map((v, i) => (
                                            <td key={i} className={`px-2 py-2 text-center font-mono ${
                                              result.base?.peakMonths.includes(i) ? 'text-amber-400' : 'text-slate-500'
                                            }`}>{v.toFixed(1)}</td>
                                          ))}
                                        </tr>
                                        {result.demandAdjusted && (
                                          <tr className="hover:bg-slate-800/20">
                                            <td className="px-3 py-2 text-emerald-400 font-bold">Aplanada ajust.</td>
                                            {result.demandAdjusted.flattenedDemand.map((v, i) => (
                                              <td key={i} className={`px-2 py-2 text-center font-mono ${
                                                result.demandAdjusted?.peakMonths.includes(i) ? 'text-emerald-400 font-bold' : 'text-slate-500'
                                              }`}>{v.toFixed(1)}</td>
                                            ))}
                                          </tr>
                                        )}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>

                                {/* Procedimiento note */}
                                <div className="flex items-start gap-2 bg-slate-900/30 border border-slate-800/40 rounded-xl px-3 py-2">
                                  <Info size={11} className="text-slate-600 shrink-0 mt-0.5" />
                                  <p className="text-[8px] text-slate-600 leading-relaxed">
                                    Cálculo según <span className="font-black text-slate-500">ATI-PA-INV-003 v3.0 rev03.08.26</span>. Usa los 12 buckets mensuales de ventas por sucursal sincronizados desde Odoo. Los mínimos/máximos son redondeados al entero más cercano (prefijo "28" → 2 decimales).
                                  </p>
                                </div>
                              </div>
                            )}
                          </div>
                        )
                      })()}
                    </motion.div>
                  ) : showInTransitDetails ? (
                    <motion.div
                      key="transit-view"
                      initial={{ opacity: 0, x: 20 }}
                      animate={{ opacity: 1, x: 0 }}
                      exit={{ opacity: 0, x: -20 }}
                      className="flex-1 overflow-y-auto custom-scrollbar px-8 py-2 min-h-0"
                    >
                      <div className="bg-blue-500/5 border border-blue-500/20 rounded-[2.5rem] p-6 space-y-4 shadow-inner">
                        <div className="flex items-center gap-3 mb-2">
                          <Truck size={18} className="text-blue-400" />
                          <h4 className="text-xs font-black text-white uppercase tracking-widest">Pedidos y Traspasos en Curso</h4>
                        </div>

                        <div className="flex flex-col gap-2">
                          {selectedProduct.pending_orders && selectedProduct.pending_orders.length > 0 ? (
                            selectedProduct.pending_orders.map((o, idx) => (
                              <div key={idx} className="bg-slate-900/80 border border-slate-800 p-4 rounded-2xl flex items-center gap-4 shadow-lg hover:border-blue-500/30 transition-colors">
                                <div className="flex flex-col min-w-[120px]">
                                  <span className="text-[10px] font-black text-blue-400 uppercase tracking-tighter mb-1">{o.order_name || 'Pedido'}</span>
                                  <div className="flex flex-col">
                                    <div className="flex items-center gap-1.5 text-[8px] font-bold text-slate-500 uppercase">
                                      <Clock size={10} className="shrink-0" />
                                      <span>PEDIDO: {o.date_order ? o.date_order.substring(0, 10) : '-'}</span>
                                    </div>
                                    <div className="flex items-center gap-1.5 text-[8px] font-bold text-emerald-400 uppercase mt-0.5">
                                      <Calendar size={10} className="shrink-0" />
                                      <span>LLEGADA: {o.date_planned ? o.date_planned.substring(0, 10) : '-'}</span>
                                    </div>
                                  </div>
                                </div>
                                <div className="flex-1 grid grid-cols-[1fr_auto_1fr] items-center gap-4 bg-slate-950/30 px-5 py-3 rounded-2xl border border-slate-800/50">
                                  <div className="flex flex-col">
                                    <span className="text-[7px] text-slate-500 font-bold uppercase leading-none mb-1">Origen</span>
                                    <span className="text-[10px] text-white font-bold uppercase leading-tight">{o.supplier || 'N/A'}</span>
                                  </div>
                                  <div className="bg-slate-900 p-1.5 rounded-full border border-slate-800 shadow-inner">
                                    <ArrowRight size={12} className="text-slate-600" />
                                  </div>
                                  <div className="flex flex-col text-right">
                                    <span className="text-[7px] text-slate-500 font-bold uppercase leading-none mb-1">Destino</span>
                                    <span className="text-[10px] text-emerald-400 font-bold uppercase leading-tight">
                                      {getWarehouseDisplayName(warehouses.find(w => w.id === o.warehouse_id)) || 'N/A'}
                                    </span>
                                  </div>
                                </div>
                                <div className="flex items-center gap-4">
                                  <div className="text-right">
                                    <span className="text-[7px] font-black text-slate-500 uppercase block mb-0.5">Cant.</span>
                                    <span className="text-sm font-black text-white">{o.qty} <span className="text-[8px] text-blue-400">U.</span></span>
                                  </div>
                                  <span className={`px-2 py-1 rounded-lg border text-[8px] font-black tracking-widest ${o.state === 'purchase' || o.state === 'confirmed' ? 'bg-emerald-500/10 border-emerald-500/20 text-emerald-400' : 'bg-blue-500/10 border-blue-500/20 text-blue-400'}`}>
                                    {(() => {
                                      const states: any = { 'draft': 'BORRADOR', 'sent': 'ENVIADO', 'to approve': 'POR APROBAR', 'purchase': 'PEDIDO', 'done': 'RECIBIDO', 'cancel': 'CANCELADO', 'confirmed': 'CONFIRMADO' };
                                      return states[o.state || ''] || (o.state || 'PENDIENTE').toUpperCase();
                                    })()}
                                  </span>
                                </div>
                              </div>
                            ))
                          ) : (
                            <div className="py-8 text-center bg-slate-950/20 rounded-2xl border border-dashed border-slate-800">
                              <Archive size={24} className="mx-auto text-slate-700 mb-2 opacity-50" />
                              <p className="text-[10px] text-slate-600 font-bold uppercase tracking-widest italic">
                                No hay pedidos activos reflejados en el sistema
                              </p>
                            </div>
                          )}
                        </div>
                      </div>
                    </motion.div>
                  ) : (
                    <motion.div
                      key="table-view"
                      initial={{ opacity: 0, x: -20 }}
                      animate={{ opacity: 1, x: 0 }}
                      exit={{ opacity: 0, x: 20 }}
                      className="flex-1 overflow-y-auto custom-scrollbar px-8 py-2 min-h-0"
                    >
                      <div className="rounded-3xl border border-slate-800/50 overflow-hidden bg-slate-950/20 shadow-inner">
                        <table className="w-full text-left border-collapse">
                          <thead className="sticky top-0 z-10 bg-slate-900 border-b border-slate-800 px-4">
                            <tr className="text-[9px] font-black text-slate-500 uppercase tracking-[0.2em]">
                              <th className="px-6 py-4">Sucursal</th>
                              <th className="px-4 py-4 text-center">ABC</th>
                              <th className="px-4 py-4 text-center">Stock</th>
                              <th className="px-4 py-4 text-center">Ventas (30d)</th>
                              <th className="px-6 py-4 text-center">Cobertura</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-800/50">
                            {warehouses.filter(w => {
                              if (w.id === null) return false;
                              const stock = selectedProduct.stock_by_wh?.[w.id] || 0;
                              const wid = String(w.id);
                              const sales = salesPeriodDays === 90 ? (selectedProduct.sales_by_wh_90d?.[wid] || 0)
                                : salesPeriodDays === 180 ? (selectedProduct.sales_by_wh_180d?.[wid] || 0)
                                  : (selectedProduct.sales_by_wh?.[w.id] || 0);
                              return stock !== 0 || sales > 0;
                            }).map((wh) => {
                              const stock = selectedProduct.stock_by_wh?.[wh.id] || 0;
                              const wid = String(wh.id);
                              const sales = salesPeriodDays === 90 ? (selectedProduct.sales_by_wh_90d?.[wid] || 0)
                                : salesPeriodDays === 180 ? (selectedProduct.sales_by_wh_180d?.[wid] || 0)
                                  : (selectedProduct.sales_by_wh?.[wh.id] || 0);
                              const abc = displayAbc(getAbcWh(selectedProduct, wh.id, salesPeriodDays), stock);
                              const cov = getCoverageDays(stock, sales, salesPeriodDays) ?? (stock > 0 ? 999 : 0);
                              const displayCov = cov > 999 ? 999 : cov;
                              return (
                                <tr key={wh.id} className="hover:bg-slate-800/30 transition-colors group">
                                  <td className="px-6 py-4">
                                    <div className="flex items-center gap-3">
                                      <div className="p-2 bg-slate-800 rounded-xl group-hover:bg-indigo-500/10 group-hover:text-indigo-400 transition-colors">
                                        <Store size={14} />
                                      </div>
                                      <span className="text-sm font-bold text-slate-300 group-hover:text-white transition-colors uppercase">{getWarehouseDisplayName(wh)}</span>
                                    </div>
                                  </td>
                                  <td className="px-4 py-4 text-center">
                                    <span className={`inline-flex w-7 h-7 items-center justify-center rounded-lg text-[9px] font-black uppercase border
                                ${abc === 'A' ? 'bg-amber-500/20 text-amber-500 border-amber-500/30' :
                                          abc === 'B' ? 'bg-slate-800 text-slate-400 border-slate-700' :
                                            'bg-slate-900 text-slate-600 border-slate-800'}`}>
                                      {abc}
                                    </span>
                                  </td>
                                  <td className="px-4 py-4 text-center">
                                    <span className={`text-sm font-black font-mono ${stock <= 0 ? "text-rose-500" : "text-white"}`}>
                                      {Math.floor(stock)}
                                    </span>
                                  </td>
                                  <td className="px-4 py-4 text-center text-sm font-bold text-slate-400">
                                    {Math.floor(sales)}
                                  </td>
                                  <td className="px-6 py-4">
                                    <div className="flex justify-center">
                                      <div className={`inline-flex flex-col items-center gap-0.5 px-3 py-1.5 rounded-xl border min-w-[70px] ${displayCov < 7 ? "bg-rose-500/10 border-rose-500/20 text-rose-500" :
                                        displayCov < 15 ? "bg-amber-500/10 border-amber-500/20 text-amber-500" :
                                          "bg-emerald-500/10 border-emerald-500/20 text-emerald-500"
                                        }`}>
                                        <span className={displayCov >= 999 ? "text-[8px] font-black uppercase leading-tight text-center" : "text-xs font-black"}>
                                          {displayCov >= 999 ? "SIN VENTAS" : displayCov}
                                        </span>
                                        {displayCov < 999 && <span className="text-[8px] uppercase tracking-tighter opacity-70">Días</span>}
                                      </div>
                                    </div>
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </motion.div>
                  )}
                </AnimatePresence>
              </div>
              <div className="p-8 bg-slate-950/30 border-t border-slate-800 flex justify-end">
                <button
                  onClick={() => setSelectedProduct(null)}
                  className="px-10 py-3 bg-slate-800 hover:bg-slate-700 text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all"
                >
                  Cerrar Reporte
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Transfer History Modal */}
      <AnimatePresence mode="wait">
        {showHistoryModal && (
          <div className="fixed inset-0 bg-black/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0, scale: 0.9 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.9 }}
              className="bg-slate-900 border border-slate-800 rounded-3xl shadow-2xl w-full max-w-4xl max-h-[80vh] overflow-hidden flex flex-col"
            >
              {/* Header */}
              <div className="flex items-center justify-between p-6 border-b border-slate-800">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-indigo-500/10 rounded-2xl text-indigo-400">
                    <History size={24} />
                  </div>
                  <div>
                    <h3 className="text-xl font-black text-white uppercase tracking-tight">Historial de Traspasos</h3>
                    <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">Registro de todas las acciones</p>
                  </div>
                </div>
                <button
                  onClick={() => setShowHistoryModal(false)}
                  className="p-2 text-slate-500 hover:text-white hover:bg-slate-800 rounded-xl transition-all"
                >
                  <X size={20} />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto custom-scrollbar p-6">
                {(() => {
                  const isAdmin = userProfile.username?.toLowerCase() === 'admin';
                  const displayedHistory = isAdmin
                    ? transferHistory
                    : transferHistory.filter(h => h.user === userProfile.username);

                  if (displayedHistory.length === 0) {
                    return (
                      <div className="flex flex-col items-center justify-center py-12 text-center">
                        <History size={48} className="text-slate-700 mb-4" />
                        <p className="text-slate-500 font-bold">No hay historial de traspasos aún</p>
                        <p className="text-slate-600 text-sm mt-2">Las acciones aparecerán aquí cuando crees, confirmes o elimines traspasos</p>
                      </div>
                    );
                  }

                  return (
                    <div className="space-y-3">
                      {displayedHistory.map((entry) => {
                        const date = new Date(entry.timestamp);
                        const timeStr = date.toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' });
                        const dateStr = date.toLocaleDateString('es-ES', { day: '2-digit', month: 'short', year: 'numeric' });

                        const actionConfig = {
                          created: {
                            label: 'Creado',
                            icon: ArrowRightLeft,
                            color: 'text-emerald-400',
                            bg: 'bg-emerald-500/10',
                            border: 'border-emerald-500/30'
                          },
                          confirmed: {
                            label: 'Confirmado',
                            icon: Check,
                            color: 'text-indigo-400',
                            bg: 'bg-indigo-500/10',
                            border: 'border-indigo-500/30'
                          },
                          deleted: {
                            label: 'Eliminado',
                            icon: Trash2,
                            color: 'text-rose-400',
                            bg: 'bg-rose-500/10',
                            border: 'border-rose-500/30'
                          }
                        };

                        const config = actionConfig[entry.action];
                        const Icon = config.icon;

                        return (
                          <div
                            key={entry.id}
                            className="py-3 border-b border-slate-800/50 flex flex-col md:flex-row items-start md:items-center gap-4 group hover:bg-slate-800/20 px-4 transition-colors"
                          >
                            <div className="flex items-center gap-4 w-full md:w-auto shrink-0">
                              <div className={`${config.color} opacity-80 shrink-0`}>
                                <Icon size={16} />
                              </div>
                              <span className={`text-[10px] font-black ${config.color} uppercase w-[80px] shrink-0`}>
                                {config.label}
                              </span>
                            </div>

                            <div className="flex-1 min-w-0 w-full flex flex-col md:flex-row md:items-center gap-2 md:gap-4">
                              <div className="flex items-center gap-2 text-xs text-slate-300">
                                <span className="truncate max-w-[150px]">{entry.fromName}</span>
                                <ArrowRight size={10} className="text-slate-600 shrink-0" />
                                <span className="truncate max-w-[150px] font-bold text-emerald-400">{entry.toName}</span>
                              </div>
                              <span className="hidden md:inline text-slate-700 text-[10px]">|</span>
                              <div className="flex items-center gap-4 text-[10px] text-slate-500">
                                <span className="flex items-center gap-1">
                                  <Package size={12} className="text-slate-600" />
                                  {entry.itemCount} prod.
                                </span>
                                <span className="flex items-center gap-1">
                                  <User size={12} className="text-slate-600" />
                                  {entry.user}
                                </span>
                              </div>
                            </div>

                            <div className="flex items-center gap-2 text-[10px] text-slate-500 font-mono w-full md:w-auto justify-end mt-1 md:mt-0">
                              <span>{dateStr}</span>
                              <span className="font-bold text-slate-400">{timeStr}</span>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  );
                })()}
              </div>

              {/* Footer */}
              {transferHistory.length > 0 && (
                <div className="p-4 border-t border-slate-800 bg-slate-950/40">
                  <button
                    onClick={() => {
                      if (confirm('¿Estás seguro de que quieres borrar todo el historial?')) {
                        setTransferHistory([]);
                      }
                    }}
                    className="w-full px-4 py-2.5 bg-slate-800 hover:bg-rose-500/10 border border-slate-700 hover:border-rose-500/30 text-slate-400 hover:text-rose-400 text-xs font-black uppercase tracking-widest rounded-xl transition-all flex items-center justify-center gap-2"
                  >
                    <Trash2 size={14} />
                    Limpiar Historial
                  </button>
                </div>
              )}
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* AI Analysis Confirmation Modal */}
      <AnimatePresence mode="wait">
        {showAnalysisConfirmModal && (
          <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-[150] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              transition={{ duration: 0.2, ease: "easeOut" }}
              className="bg-slate-900 border border-slate-800 rounded-[32px] shadow-2xl w-full max-w-sm overflow-hidden flex flex-col p-8 relative"
            >
              <div className="absolute -top-24 -left-24 w-48 h-48 bg-indigo-500/10 blur-[100px] pointer-events-none"></div>

              <div className="flex flex-col items-center text-center space-y-6">
                <div className="p-5 bg-indigo-500/10 rounded-[28px] text-indigo-400 border border-indigo-500/20 shadow-xl shadow-indigo-500/5">
                  <BrainCircuit size={40} />
                </div>

                <div className="space-y-2">
                  <h3 className="text-xl font-black text-white uppercase tracking-tight">¿Iniciar Análisis IA?</h3>
                  <p className="text-xs text-slate-500 font-bold uppercase tracking-widest leading-loose">
                    Estás por analizar <span className="text-indigo-400">{transferFilteredProducts.length}</span> productos filtrados.
                  </p>
                </div>

                <div className="w-full bg-slate-950/50 border border-slate-800 rounded-2xl p-4 space-y-3">
                  <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-widest text-slate-500">
                    <span>Límite Máximo</span>
                    <span className="text-slate-400">{ANALYSIS_LIMIT} ítems</span>
                  </div>
                  <div className="h-1.5 w-full bg-slate-800 rounded-full overflow-hidden">
                    <div
                      className={cn(
                        "h-full transition-all duration-300",
                        transferFilteredProducts.length > ANALYSIS_LIMIT ? "bg-rose-500" : "bg-indigo-500"
                      )}
                      style={{ width: `${Math.min(100, (transferFilteredProducts.length / ANALYSIS_LIMIT) * 100)}%` }}
                    ></div>
                  </div>
                  {transferFilteredProducts.length > ANALYSIS_LIMIT && (
                    <div className="flex items-center gap-2 text-rose-500 text-[9px] font-bold uppercase tracking-tighter">
                      <AlertTriangle size={12} />
                      Excediste el límite. Aplica filtros para reducir la lista.
                    </div>
                  )}
                </div>

                <div className="flex flex-col w-full gap-3 pt-2">
                  <button
                    disabled={transferFilteredProducts.length > ANALYSIS_LIMIT}
                    onClick={() => {
                      setShowAnalysisConfirmModal(false);
                      handleAnalyzeTransfers();
                    }}
                    className={cn(
                      "w-full py-4 text-[10px] font-black uppercase tracking-[0.2em] rounded-2xl transition-all shadow-xl",
                      transferFilteredProducts.length > ANALYSIS_LIMIT
                        ? "bg-slate-800 text-slate-600 cursor-not-allowed"
                        : "bg-indigo-600 hover:bg-indigo-500 text-white shadow-indigo-500/20"
                    )}
                  >
                    Confirmar Análisis
                  </button>
                  <button
                    onClick={() => setShowAnalysisConfirmModal(false)}
                    className="w-full py-4 bg-slate-900 border border-slate-800 hover:bg-slate-800 text-slate-400 hover:text-white text-[10px] font-black uppercase tracking-[0.2em] rounded-2xl transition-all"
                  >
                    Cancelar
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Global AI Analysis Confirmation Modal */}
      <AnimatePresence mode="wait">
        {showGlobalAnalysisConfirmModal && (() => {
          const analysisWhs = warehouses.filter(w => {
            if (w.id === null) return false;
            const name = w.name.toUpperCase();

            // Exclusiones generales de ubicaciones no vendibles
            // (Aplicamos esto primero para limpiar cualquier cosa rara)
            if (name.includes('TRANSITO') ||
              name.includes('MERMA') ||
              name.includes('VIRTUAL') ||
              name.includes('DEVOLUCION') ||
              name.includes('RESERVA') ||
              name.includes('CONTINGENCIA') ||
              name.includes('PRUEBA')
            ) return false;

            if (warehouseColumnFilter === 'NUBA' || warehouseColumnFilter === 'TOTAL_NUBA') {
              // Whitelist EXACTA solicitada por el usuario
              const nubaWhitelist = [
                'NUBA 21',
                'ALMACEN CENTRAL',
                'ALMACEN SOPOCACHI',
                'EXPANDIA ALMACEN CENTRAL LPZ',
                'EXPANDIA NUBA AMERICA CBBA',
                'EXPANDIA NUBA BENI SCZ',
                'EXPANDIA NUBA CINEBOL',
                'EXPANDIA NUBA EQUIPETROL SCZ',
                'EXPANDIA NUBA MEGACENTER',
                'EXPANDIA NUBA MULTICINE',
                'EXPANDIA NUBA PLAZA 21 MALL',
                'EXPANDIA NUBA COMERCIAL NORTE SCZ',
                'EXPANDIA NUBA SAN MARTIN CBBA',
                'EXPANDIA NUBA VELARDE SCZ',
                'EXPANDIA NUBA VENTURA SCZ',
                'NUBA 06',
                'NUBA COMERCIO',
                'NUBA PRADO',
                'NUBA SHOPPING',
                'NUBA SUCRE'
              ];
              // Usamos includes para permitir flexibilidad mínima pero segura
              return nubaWhitelist.some(allowed => name.includes(allowed));
            }

            return matchesWarehouseColumnScope(w, warehouseColumnFilter);
          });
          const activeWhCount = analysisWhs.length;
          const combinationsPerProduct = activeWhCount * (activeWhCount - 1);
          // Reducimos presupuesto a 100k para mayor estabilidad y añadimos Hard Cap de 2500 productos
          const calcLimit = Math.floor(100000 / Math.max(1, combinationsPerProduct));
          const dynamicLimit = Math.min(2500, calcLimit);
          const isOverLimit = transferFilteredProducts.length > dynamicLimit;

          return (
            <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-[150] flex items-center justify-center p-4">
              <motion.div
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.95 }}
                transition={{ duration: 0.2, ease: "easeOut" }}
                className="bg-slate-900 border border-slate-800 rounded-[32px] shadow-2xl w-full max-w-sm overflow-hidden flex flex-col p-8 relative"
              >
                <div className="absolute -top-24 -left-24 w-48 h-48 bg-emerald-500/10 blur-[100px] pointer-events-none"></div>

                <div className="flex flex-col items-center text-center space-y-6">
                  <div className="p-5 bg-emerald-500/10 rounded-[28px] text-emerald-400 border border-emerald-500/20 shadow-xl shadow-emerald-500/5">
                    <BrainCircuit size={40} />
                  </div>

                  <div className="space-y-2">
                    <h3 className="text-xl font-black text-white uppercase tracking-tight">¿Iniciar Análisis Global?</h3>
                    <p className="text-xs text-slate-500 font-bold uppercase tracking-widest leading-loose">
                      La IA buscará traspasos entre <span className="text-emerald-400">{activeWhCount} sucursales</span> para los <span className="text-emerald-400">{transferFilteredProducts.length}</span> ítems filtrados.
                    </p>
                  </div>

                  <div className="w-full bg-slate-950/50 border border-slate-800 rounded-2xl p-4 space-y-3">
                    <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-widest text-slate-500">
                      <span>Límite (Dinámico)</span>
                      <span className="text-slate-400">{dynamicLimit} ítems</span>
                    </div>
                    <div className="h-1.5 w-full bg-slate-800 rounded-full overflow-hidden">
                      <div
                        className={cn(
                          "h-full transition-all duration-300",
                          isOverLimit ? "bg-rose-500" : "bg-emerald-500"
                        )}
                        style={{ width: `${Math.min(100, (transferFilteredProducts.length / dynamicLimit) * 100)}%` }}
                      ></div>
                    </div>
                    {isOverLimit && (
                      <div className="flex items-center gap-2 text-rose-500 text-[9px] font-bold uppercase tracking-tighter text-left">
                        <AlertTriangle size={12} className="shrink-0" />
                        <span>Demasiados productos para {activeWhCount} sucursales. Aplica más filtros.</span>
                      </div>
                    )}
                  </div>

                  <div className="flex flex-col w-full gap-3 pt-2">
                    <button
                      disabled={isOverLimit}
                      onClick={() => {
                        setShowGlobalAnalysisConfirmModal(false);
                        handleAnalyzeAllTransfers();
                      }}
                      className={cn(
                        "w-full py-4 text-[10px] font-black uppercase tracking-[0.2em] rounded-2xl transition-all shadow-xl",
                        isOverLimit
                          ? "bg-slate-800 text-slate-600 cursor-not-allowed"
                          : "bg-emerald-600 hover:bg-emerald-500 text-white shadow-emerald-500/20"
                      )}
                    >
                      🚀 ANALIZAR TODA LA RED
                    </button>
                    <button
                      onClick={() => setShowGlobalAnalysisConfirmModal(false)}
                      className="w-full py-3 text-[10px] font-black uppercase tracking-widest text-slate-500 hover:text-white transition-colors"
                    >
                      Cancelar
                    </button>
                  </div>
                </div>
              </motion.div>
            </div>
          )
        })()}
      </AnimatePresence>

      {/* Global Analysis Results Modal */}
      <AnimatePresence mode="wait">
        {(isAnalyzingGlobalTransfers || globalAnalysisResult) && (
          <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-[160] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => {
                if (!isAnalyzingGlobalTransfers) setGlobalAnalysisResult(null);
              }}
              className="absolute inset-0"
            />
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              transition={{ duration: 0.25, ease: "easeOut" }}
              className={cn(
                "bg-slate-900 border border-slate-800 rounded-[32px] shadow-2xl w-full overflow-hidden flex flex-col max-h-[90vh] relative z-10 transition-[max-width,transform,opacity] duration-300 ease-in-out",
                globalAnalysisResult && !isAnalyzingGlobalTransfers ? "max-w-7xl" : "max-w-2xl"
              )}
            >
              <div className="p-8 border-b border-slate-800 bg-slate-950/20 flex items-center justify-between">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-emerald-500/10 rounded-2xl text-emerald-400">
                    <BrainCircuit size={28} className={cn(isAnalyzingGlobalTransfers && "animate-spin")} />
                  </div>
                  <div>
                    <div className="flex items-center gap-3">
                      <h3 className="text-xl font-black text-white uppercase tracking-tight">
                        {isAnalyzingGlobalTransfers ? 'Procesando Análisis...' : 'Análisis Inteligente Global'}
                      </h3>
                      {!isAnalyzingGlobalTransfers && Array.isArray(globalAnalysisByProduct) && globalAnalysisByProduct.length > 0 && (
                        <div className="px-2.5 py-1 bg-emerald-500/20 text-emerald-400 text-[10px] font-black rounded-lg border border-emerald-500/30 shadow-lg shadow-emerald-500/5 animate-in fade-in zoom-in duration-500">
                          {globalAnalysisByProduct.length} PRODUCTOS
                        </div>
                      )}
                    </div>
                    <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest">Procedimiento de Optimización Logística</p>
                  </div>
                </div>
                {!isAnalyzingGlobalTransfers && (
                  <div className="flex items-center gap-3">
                    <div className="flex bg-slate-800/50 p-1.5 rounded-2xl border border-slate-700/50">
                      <div className="px-4 py-2 text-[10px] font-black uppercase tracking-widest text-indigo-400">
                        Top 5 Orígenes por Producto
                      </div>
                    </div>
                    <button
                      onClick={handleDownloadGlobalAnalysisExcel}
                      className="p-3 bg-slate-800 hover:bg-slate-700 text-white rounded-2xl transition-all border border-slate-700 hover:border-emerald-500/50"
                      title="Descargar Excel"
                    >
                      <Download size={20} />
                    </button>
                    <button
                      onClick={() => setGlobalAnalysisResult(null)}
                      className="p-3 bg-slate-800 hover:bg-slate-700 text-white rounded-2xl transition-all border border-slate-700"
                    >
                      <X size={20} />
                    </button>
                  </div>
                )}
              </div>

              <div className="flex-1 overflow-hidden flex min-h-0">
                <div className="flex-1 overflow-y-auto p-8 custom-scrollbar">
                  {isAnalyzingGlobalTransfers ? (
                    <div className="flex flex-col items-center justify-center py-20 space-y-6">
                      <div className="relative">
                        <div className="w-20 h-20 border-4 border-emerald-500/10 border-t-emerald-500 rounded-full animate-spin"></div>
                        <div className="absolute inset-0 flex items-center justify-center">
                          <ArrowRightLeft className="text-emerald-500 animate-pulse" size={24} />
                        </div>
                      </div>
                      <div className="text-center space-y-2">
                        <p className="text-sm font-black text-white uppercase tracking-widest">Analizando miles de combinaciones</p>
                        <p className="text-xs text-slate-500 font-bold uppercase tracking-tighter">Comparando stock y ventas en todas las salas...</p>
                      </div>
                    </div>
                  ) : (
                    <div className="space-y-12">
                      <div className="flex flex-col gap-6">
                        {/* Filters centered above stats */}
                        <div className="flex items-center gap-3 bg-slate-900/40 p-1.5 rounded-2xl border border-slate-800/50 w-fit mx-auto shadow-sm">
                          <button
                            onClick={() => setGlobalAnalysisPhaseFilter('ALL')}
                            className={cn(
                              "px-4 py-1.5 text-[9px] font-black uppercase tracking-widest rounded-xl transition-all",
                              globalAnalysisPhaseFilter === 'ALL'
                                ? "bg-slate-700 text-white shadow-lg shadow-black/20"
                                : "text-slate-500 hover:text-slate-300"
                            )}
                          >
                            Todos <span className="ml-1 opacity-50">({globalAnalysisByProduct?.length || 0})</span>
                          </button>
                          <button
                            onClick={() => setGlobalAnalysisPhaseFilter('RESCATE')}
                            className={cn(
                              "px-4 py-1.5 text-[9px] font-black uppercase tracking-widest rounded-xl transition-all flex items-center gap-2",
                              globalAnalysisPhaseFilter === 'RESCATE'
                                ? "bg-rose-500/20 text-rose-400 border border-rose-500/30"
                                : "text-slate-500 hover:text-rose-400"
                            )}
                          >
                            Rescate <span className="opacity-50 text-[8px]">({globalAnalysisByProduct?.filter((p: any) => p.phase === 'RESCATE').length || 0})</span>
                          </button>
                          <button
                            onClick={() => setGlobalAnalysisPhaseFilter('NORMALIZACIÓN')}
                            className={cn(
                              "px-4 py-1.5 text-[9px] font-black uppercase tracking-widest rounded-xl transition-all flex items-center gap-2",
                              globalAnalysisPhaseFilter === 'NORMALIZACIÓN'
                                ? "bg-emerald-500/20 text-emerald-400 border border-emerald-500/30"
                                : "text-slate-500 hover:text-emerald-400"
                            )}
                          >
                            Normalización <span className="opacity-50 text-[8px]">({globalAnalysisByProduct?.filter((p: any) => p.phase === 'NORMALIZACIÓN').length || 0})</span>
                          </button>
                        </div>

                        {/* Summary Card with Stats */}
                        <div className="bg-slate-950/40 border border-slate-800 p-6 rounded-[2rem] shadow-xl">
                          {globalAnalysisGlobalStats && (
                            <div className="grid grid-cols-3 gap-3">
                              <div className="bg-slate-900/50 border border-slate-800/80 p-3 rounded-2xl flex flex-col gap-1">
                                <span className="text-[8px] font-black text-slate-500 uppercase tracking-widest">Analizados</span>
                                <div className="flex items-center gap-2">
                                  <Search size={14} className="text-indigo-400" />
                                  <span className="text-lg font-black text-white">{globalAnalysisGlobalStats.total}</span>
                                </div>
                              </div>
                              <div className="bg-slate-900/50 border border-slate-800/80 p-3 rounded-2xl flex flex-col gap-1">
                                <span className="text-[8px] font-black text-slate-500 uppercase tracking-widest">En Traspaso</span>
                                <div className="flex items-center gap-2">
                                  <Truck size={14} className="text-emerald-400" />
                                  <span className="text-lg font-black text-white">{globalAnalysisGlobalStats.withSuggestions}</span>
                                </div>
                              </div>
                              <div className="bg-slate-900/50 border border-slate-800/80 p-3 rounded-2xl flex flex-col gap-1">
                                <span className="text-[8px] font-black text-slate-500 uppercase tracking-widest">Descartados</span>
                                <div className="flex items-center gap-2">
                                  <XCircle size={14} className="text-rose-400" />
                                  <span className="text-lg font-black text-white">{globalAnalysisGlobalStats.discarded}</span>
                                </div>
                              </div>
                            </div>
                          )}
                        </div>
                      </div>

                      <div className="space-y-6">
                        {filteredGlobalAnalysisByProduct.length > 0 ? (
                          <div className="bg-slate-900/40 border border-slate-800 rounded-[2rem] overflow-hidden shadow-2xl backdrop-blur-xl animate-in fade-in duration-700">
                            <table className="w-full text-left border-collapse">
                              <thead>
                                <tr className="bg-slate-950/50 border-b border-slate-800/80">
                                  <th className="px-6 py-4 text-[10px] font-black text-slate-500 uppercase tracking-widest">Información del Producto</th>
                                  <th className="px-6 py-4 text-[10px] font-black text-slate-500 uppercase tracking-widest">Recomendación de Traspaso</th>
                                  <th className="px-6 py-4 text-[10px] font-black text-slate-500 uppercase tracking-widest">Otras Fuentes</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-800/20">
                                {filteredGlobalAnalysisByProduct.map((prod: any, idx: number) => (
                                  <tr
                                    key={prod.product_id}
                                    className={cn(
                                      "group/row transition-colors hover:bg-indigo-500/[0.05]",
                                      idx % 2 === 0 ? "bg-slate-950/50" : "bg-transparent"
                                    )}
                                  >
                                    <td className="px-6 py-5">
                                      <div className="flex flex-col gap-1">
                                        <h4 className="text-[11px] font-black text-white uppercase tracking-tight leading-tight">
                                          {prod.product_name}
                                        </h4>
                                        <div className="flex items-center gap-4 mt-2">
                                          <div className="flex flex-col">
                                            <span className="text-base font-black text-white tabular-nums leading-none lowercase whitespace-nowrap">{prod.dest_stock} u</span>
                                            <span className="text-[9px] font-black text-slate-500 uppercase tracking-widest mt-0.5">Stock Actual</span>
                                          </div>
                                          <div className="w-px h-8 bg-slate-800" />
                                          <div className="flex flex-col">
                                            <span className={cn(
                                              "text-base font-black tabular-nums leading-none lowercase",
                                              prod.dest_coverage_days <= 2 ? "text-rose-400" : "text-indigo-400"
                                            )}>
                                              {formatCoverage(prod.dest_coverage_days)}
                                            </span>
                                            <span className="text-[9px] font-black text-slate-500 uppercase tracking-widest mt-0.5">Cobertura</span>
                                          </div>
                                          {prod.phase === 'RESCATE' && (
                                            <div className="ml-1 self-center">
                                              <span className="text-[8px] font-black px-2 py-1 rounded bg-rose-500 text-white border border-rose-400 uppercase shadow-lg shadow-rose-500/20">
                                                CRÍTICO
                                              </span>
                                            </div>
                                          )}
                                        </div>
                                      </div>
                                    </td>
                                    <td className="px-6 py-5">
                                      {prod.proposed_plan && prod.proposed_plan.length > 0 ? (
                                        <div className="flex flex-col gap-2">
                                          {prod.proposed_plan.map((sug: any, sIdx: number) => {
                                            const isStaged = stagedKeys.has(`${prod.product_id}-${sug.source_id}`);
                                            const destShort = getCleanWhName(warehouses.find(w => w.id === selectedWarehouseId)?.name || 'Destino');
                                            const sourceShort = getCleanWhName(sug.source_name);

                                            return (
                                              <button
                                                key={sIdx}
                                                onClick={() => handleStageGlobalTransfer(sug, prod)}
                                                title={`Eficiencia del Match: ${sug.score}% — Mover de ${sourceShort} a ${destShort}`}
                                                className={cn(
                                                  "flex items-center gap-4 px-4 py-3 rounded-2xl border transition-all relative group/btn",
                                                  isStaged
                                                    ? "bg-indigo-600 border-indigo-500 text-white shadow-lg shadow-indigo-500/20"
                                                    : "bg-slate-800 border-slate-700 hover:border-emerald-500/50 text-slate-300 hover:text-white hover:bg-slate-700/50"
                                                )}
                                              >
                                                <div className="flex flex-col items-start gap-1.5 flex-1 w-full">
                                                  <div className="flex items-center gap-2">
                                                    <span className="text-[7px] font-black bg-rose-500/10 text-rose-400 px-1.5 py-0.5 rounded border border-rose-500/20 uppercase whitespace-nowrap">DE: {sourceShort}</span>
                                                    <ArrowRight size={10} className="text-slate-600 shrink-0" />
                                                    <span className="text-[7px] font-black bg-emerald-500/10 text-emerald-400 px-1.5 py-0.5 rounded border border-emerald-500/20 uppercase whitespace-nowrap">A: {destShort}</span>
                                                  </div>

                                                  <div className="flex items-center gap-4 w-full">
                                                    <div className="flex flex-col flex-1">
                                                      <span className="text-sm font-black">
                                                        Mover <span className="text-base text-indigo-400 group-hover/btn:text-white transition-colors underline decoration-indigo-500/30 underline-offset-4 lowercase whitespace-nowrap">{sug.qty} u</span>
                                                      </span>
                                                      {sug.reason && (
                                                        <span className="text-[9px] font-bold text-slate-500 mt-1 italic leading-tight group-hover/btn:text-slate-300 transition-colors">
                                                          {sug.reason}
                                                        </span>
                                                      )}
                                                    </div>

                                                    <div className="flex items-center gap-3 bg-slate-950/80 px-4 py-2 rounded-2xl border border-slate-700 group-hover/btn:border-indigo-500/50 transition-colors shrink-0 shadow-inner">
                                                      <span className="text-[9px] font-black text-slate-500 uppercase tracking-tighter">Impacto:</span>
                                                      <div className="flex items-center gap-3">
                                                        <span className="text-xs font-black text-slate-400 tabular-nums lowercase">{formatCoverage(prod.dest_coverage_days)}</span>
                                                        <ArrowRight size={12} className="text-indigo-500" />
                                                        <span className="text-xs font-black text-emerald-400 tabular-nums lowercase">{formatCoverage(sug.dest_post_coverage)}</span>
                                                      </div>
                                                    </div>
                                                  </div>
                                                </div>
                                                <div className="shrink-0">
                                                  {isStaged ? (
                                                    <CheckCircle2 size={18} className="text-white" />
                                                  ) : (
                                                    <div className="w-8 h-8 rounded-full bg-slate-900 border border-slate-700 flex items-center justify-center group-hover/btn:border-emerald-500 transition-colors">
                                                      <Plus size={16} className="text-emerald-500 group-hover/btn:scale-125 transition-transform" />
                                                    </div>
                                                  )}
                                                </div>
                                              </button>
                                            );
                                          })}
                                        </div>
                                      ) : (
                                        <span className="text-[10px] font-bold text-slate-600 uppercase italic">Sin excedentes en red</span>
                                      )}
                                    </td>
                                    <td className="px-6 py-5">
                                      <div className="flex flex-wrap gap-1.5 max-w-[200px]">
                                        {prod.top_sources
                                          ?.filter((s: any) => !prod.proposed_plan?.some((p: any) => p.source_id === s.source_id))
                                          .slice(0, 4)
                                          .map((sug: any, sIdx: number) => {
                                            const isStaged = stagedKeys.has(`${prod.product_id}-${sug.source_id}`);
                                            const shortName = getCleanWhName(sug.source_name);
                                            return (
                                              <button
                                                key={sIdx}
                                                onClick={() => handleStageGlobalTransfer(sug, prod)}
                                                className={cn(
                                                  "px-2.5 py-1.5 rounded-xl border text-[9px] font-black transition-all flex items-center gap-2",
                                                  isStaged
                                                    ? "bg-indigo-600 border-indigo-500 text-white"
                                                    : "bg-slate-950/40 border-slate-800 text-slate-500 hover:border-slate-500"
                                                )}
                                                title={`Match: ${sug.score}% — Mover ${sug.qty} u desde ${sug.source_name}`}
                                              >
                                                <span className="opacity-60 text-[8px] uppercase">{shortName}</span>
                                                <span className="text-white text-sm font-black tabular-nums underline decoration-slate-700 lowercase whitespace-nowrap">{sug.qty} u</span>
                                                <span className="text-[9px] font-black text-indigo-400 bg-indigo-500/10 px-1.5 py-0.5 rounded border border-indigo-500/20 lowercase">+{formatCoverage(sug.dest_post_coverage)}</span>
                                                {isStaged && <Check size={12} className="text-emerald-400" />}
                                              </button>
                                            );
                                          })}
                                      </div>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        ) : (
                          <div className="py-24 text-center bg-slate-900/10 rounded-[2rem] border-2 border-dashed border-slate-800 flex flex-col items-center justify-center space-y-3">
                            <Package size={40} className="text-slate-800" />
                            <p className="text-[10px] font-black text-slate-500 uppercase tracking-widest">No hay recomendaciones para estos filtros</p>
                          </div>
                        )}
                      </div>
                    </div>
                  )}
                </div>
                {/* Sidebar for staged transfers */}
                {!isAnalyzingGlobalTransfers && globalAnalysisResult && (
                  <div className="w-80 border-l border-slate-800 bg-slate-950/20 flex flex-col">
                    <div className="p-6 border-b border-slate-800 flex items-center justify-between bg-slate-900/30">
                      <div className="flex flex-col gap-1">
                        <h4 className="text-xs font-black text-white uppercase tracking-[0.2em]">Lista de Trabajo</h4>
                        <div className="flex items-center gap-2">
                          <span className="text-[10px] text-indigo-400 font-black uppercase truncate max-w-[150px]">
                            {stagedGlobalTransfers.length > 0 ? stagedGlobalTransfers[0].dest_name : 'Sin destino'}
                          </span>
                          <span className="px-2 py-0.5 bg-indigo-500/20 text-indigo-400 text-[10px] font-black rounded-lg border border-indigo-500/30">
                            {stagedGlobalTransfers.length}
                          </span>
                        </div>
                      </div>
                    </div>

                    <div className="flex-1 overflow-y-auto p-4 space-y-3 custom-scrollbar">
                      {stagedGlobalTransfers.length === 0 ? (
                        <div className="h-full flex flex-col items-center justify-center text-center opacity-30 space-y-3 p-8">
                          <PlusCircle size={32} />
                          <p className="text-[10px] font-bold uppercase tracking-widest">Selecciona sugerencias para agregarlas aquí</p>
                        </div>
                      ) : (
                        stagedGlobalTransfers.map((t, idx) => (
                          <div key={idx} className="bg-slate-900 border border-slate-800 rounded-xl p-3 space-y-2 relative group animate-in slide-in-from-right-4 duration-300">
                            <button
                              onClick={() => setStagedGlobalTransfers(prev => prev.filter(item => item.product_id !== t.product_id))}
                              className="absolute top-2 right-2 text-slate-600 hover:text-rose-500 transition-colors"
                            >
                              <X size={12} />
                            </button>
                            <h5 className="text-[10px] font-black text-white uppercase truncate pr-4">{t.product_name}</h5>
                            <div className="flex flex-col gap-1.5 mt-1">
                              <div className="flex items-center justify-between">
                                <div className="flex items-center gap-2">
                                  <span className="text-[8px] font-bold text-rose-400 uppercase bg-rose-400/5 px-1.5 py-0.5 rounded border border-rose-400/10 shrink-0">
                                    {getCleanWhName(t.source_name)}
                                  </span>
                                  <ArrowRight size={8} className="text-slate-600 shrink-0" />
                                  <span className="text-[8px] font-bold text-emerald-400 uppercase bg-emerald-400/5 px-1.5 py-0.5 rounded border border-emerald-400/10 truncate">
                                    {getCleanWhName(t.dest_name)}
                                  </span>
                                </div>
                                <div className="flex flex-col items-end">
                                  <span className="text-[7px] font-black text-slate-500 uppercase">Proyectado</span>
                                  <span className="text-[9px] font-black text-emerald-400">{formatCoverage(t.post_coverage_days)}</span>
                                </div>
                              </div>
                              <div className="text-right flex items-center justify-end gap-1">
                                <input
                                  type="number"
                                  className="w-12 bg-slate-950/50 border border-slate-700/50 rounded text-right text-sm font-black text-white px-1 py-0.5 focus:outline-none focus:border-indigo-500 transition-colors"
                                  value={t.qty}
                                  onChange={(e) => handleUpdateStagedQuantity(t.product_id, t.source_id, e.target.value)}
                                  onClick={(e) => e.stopPropagation()}
                                  placeholder="0"
                                />
                                <span className="text-[9px] text-indigo-400 font-bold">u.</span>

                                {/* Stock Remaining Indicator with Colorimetry */}
                                {(() => {
                                  const remaining = (t.max_source_stock || 9999) - (typeof t.qty === 'number' ? t.qty : 0);
                                  let colorClass = "bg-emerald-500/10 border-emerald-500/20 text-emerald-400"; // Default Healthy

                                  if (remaining < 5) {
                                    colorClass = "bg-rose-500/10 border-rose-500/20 text-rose-500"; // Critical
                                  } else if (remaining < 15) {
                                    colorClass = "bg-amber-500/10 border-amber-500/20 text-amber-500"; // Warning
                                  }

                                  return (
                                    <div className={cn(
                                      "absolute -top-2 left-0 border px-1.5 py-0.5 rounded flex items-center gap-1 shadow-sm uppercase tracking-tight transition-colors duration-300",
                                      colorClass
                                    )}>
                                      <span className="text-[6px] font-black">Queda: {remaining}</span>
                                    </div>
                                  );
                                })()}
                              </div>
                            </div>
                          </div>
                        ))
                      )}
                    </div>

                    <div className="p-4 border-t border-slate-800 space-y-3">
                      <button
                        disabled={stagedGlobalTransfers.length === 0}
                        onClick={handleApplyStagedGlobalTransfers}
                        className={cn(
                          "w-full py-3 text-[10px] font-black uppercase tracking-[0.2em] rounded-xl transition-all shadow-xl flex items-center justify-center gap-2",
                          stagedGlobalTransfers.length === 0
                            ? "bg-slate-800 text-slate-600 cursor-not-allowed"
                            : "bg-indigo-600 hover:bg-indigo-500 text-white shadow-indigo-500/20 active:scale-95"
                        )}
                      >
                        <CheckCircle2 size={16} />
                        Confirmar {stagedGlobalTransfers.length} Traspasos a {stagedGlobalTransfers[0]?.dest_name?.split(' ').slice(-2).join(' ')}
                      </button>
                      <button
                        onClick={() => setStagedGlobalTransfers([])}
                        disabled={stagedGlobalTransfers.length === 0}
                        className="w-full py-2 text-[9px] font-bold text-slate-500 hover:text-rose-400 uppercase tracking-widest transition-colors"
                      >
                        Vaciar Todo
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {!isAnalyzingGlobalTransfers && stagedGlobalTransfers.length === 0 && (
                <div className="p-8 border-t border-slate-800 bg-slate-950/20 flex justify-center">
                  <button
                    onClick={() => setGlobalAnalysisResult(null)}
                    className="w-full max-w-xs py-4 bg-slate-800 hover:bg-slate-700 text-white text-[10px] font-black uppercase tracking-[0.2em] rounded-2xl transition-all shadow-xl border border-slate-700 active:scale-95"
                  >
                    Cerrar Análisis Global
                  </button>
                </div>
              )}
            </motion.div>
          </div>
        )}
	      </AnimatePresence>


	      <AnimatePresence mode="wait">
	        {showPermissionsModal && (
	          <div className="fixed inset-0 z-[170] flex items-center justify-center p-4">
	            <motion.div
	              initial={{ opacity: 0 }}
	              animate={{ opacity: 1 }}
	              exit={{ opacity: 0 }}
	              onClick={() => setShowPermissionsModal(false)}
	              className="absolute inset-0 bg-slate-950/80 backdrop-blur-md"
	            />
	            <motion.div
	              initial={{ opacity: 0, scale: 0.96, y: 16 }}
	              animate={{ opacity: 1, scale: 1, y: 0 }}
	              exit={{ opacity: 0, scale: 0.96, y: 16 }}
	              className="relative w-full max-w-6xl max-h-[86vh] bg-slate-900 border border-slate-800 rounded-3xl shadow-2xl overflow-hidden flex flex-col"
	            >
	              <div className="p-6 border-b border-slate-800 flex items-center justify-between gap-4 bg-slate-950/30">
	                <div className="flex items-center gap-4">
	                  <div className="p-3 bg-cyan-500/10 border border-cyan-500/20 rounded-2xl text-cyan-400">
	                    <Lock size={22} />
	                  </div>
	                  <div>
	                    <h3 className="text-lg font-black text-white uppercase tracking-tight">Permisos de Visualización</h3>
	                    <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest">Usuarios y alcance de almacenes visibles</p>
	                  </div>
	                </div>
	                <div className="flex items-center gap-2">
	                  <button
	                    onClick={fetchPermissionUsers}
	                    disabled={permissionsLoading}
	                    className="p-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 disabled:opacity-50 transition-colors"
	                    title="Actualizar permisos"
	                  >
	                    <RefreshCw size={16} className={permissionsLoading ? 'animate-spin' : ''} />
	                  </button>
	                  <button
	                    onClick={() => setShowPermissionsModal(false)}
	                    className="p-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 transition-colors"
	                    title="Cerrar"
	                  >
	                    <X size={16} />
	                  </button>
	                </div>
	              </div>

	              {permissionsError && (
	                <div className="mx-6 mt-4 p-3 rounded-2xl border border-rose-500/30 bg-rose-500/10 text-rose-300 text-xs font-bold">
	                  {permissionsError}
	                </div>
	              )}

	              <div className="overflow-auto flex-1 p-5 custom-scrollbar bg-slate-950/20">
	                {permissionsLoading && permissionUsers.length === 0 ? (
	                  <div className="py-16 flex flex-col items-center justify-center text-slate-500 gap-3">
	                    <RefreshCw size={24} className="animate-spin text-cyan-400" />
	                    <span className="text-xs font-black uppercase tracking-widest">Cargando permisos</span>
	                  </div>
	                ) : (
	                  <div className="flex flex-col gap-3">
	                    <p className="text-[11px] text-slate-500 font-medium leading-relaxed px-1">
	                      Elegí a qué <span className="text-slate-300 font-bold">sucursales</span> accede cada usuario y qué <span className="text-slate-300 font-bold">vistas y columnas</span> puede ver.
	                      Los interruptores en <span className="text-emerald-400 font-bold">verde</span> están activos.
	                    </p>
	                    {permissionUsers.map((user) => {
	                      const access = permissionLabels[user.warehouse_access]
	                      const isSaving = permissionsSavingUser?.toLowerCase() === user.username.toLowerCase()
	                      const isFullAccess = user.warehouse_access === 'ALL'
	                      const isCurrent = user.username.toLowerCase() === userProfile.username.toLowerCase()
	                      return (
	                        <div key={user.username} className={`rounded-2xl border p-4 transition-colors ${isCurrent ? 'border-cyan-500/40 bg-cyan-500/[0.04]' : 'border-slate-800 bg-slate-900/60'}`}>
	                          {/* Fila 1: usuario + selector de almacenes */}
	                          <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-800/70">
	                            <div className="flex items-center gap-3 min-w-[180px]">
	                              <div className="w-9 h-9 rounded-xl bg-slate-800 border border-slate-700 flex items-center justify-center text-cyan-400 shrink-0">
	                                <User size={15} />
	                              </div>
	                              <div>
	                                <div className="text-sm font-black text-white leading-tight">{user.username}</div>
	                                {isCurrent && <div className="text-[9px] text-cyan-400 font-black uppercase tracking-widest">Sesión actual</div>}
	                              </div>
	                            </div>
	                            <div className="flex items-center gap-2 flex-wrap">
	                              <div className="flex items-center gap-2">
	                                <span className="text-[9px] font-black uppercase tracking-widest text-slate-500">Sucursales</span>
	                                <select
	                                  value={user.warehouse_access}
	                                  disabled={!!permissionsSavingUser}
	                                  onChange={(e) => applyPermissionPatch(user, { warehouse_access: e.target.value as WarehouseAccessMode })}
	                                  className={`px-3 py-1.5 rounded-lg border text-[10px] font-black uppercase tracking-wider bg-slate-900 outline-none disabled:opacity-50 disabled:cursor-not-allowed ${isFullAccess ? 'border-emerald-500/40 text-emerald-400' : 'border-amber-500/40 text-amber-400'}`}
	                                >
	                                  <option value="ALL">{permissionLabels.ALL.label}</option>
	                                  <option value="ANDYS_ONLY">{permissionLabels.ANDYS_ONLY.label}</option>
	                                  <option value="ANDYS_YY_SALAS_ONLY">{permissionLabels.ANDYS_YY_SALAS_ONLY.label}</option>
	                                </select>
	                              </div>
	                              <div className="hidden md:flex flex-wrap gap-1 max-w-[320px]">
	                                {access.chips.map((chip) => (
	                                  <span key={chip} className="px-1.5 py-0.5 rounded bg-slate-800/80 text-slate-400 border border-slate-700/70 text-[9px] font-bold">{chip}</span>
	                                ))}
	                              </div>
	                            </div>
	                          </div>
	                          {/* Fila 2: permisos agrupados */}
	                          <div className="flex flex-wrap gap-x-6 gap-y-3 pt-3">
	                            {PERMISSION_GROUP_ORDER.map((group) => {
	                              const flagsInGroup = PERMISSION_FLAG_KEYS.filter((f) => PERMISSION_FLAG_META[f].group === group)
	                              return (
	                                <div key={group} className="flex flex-col gap-1.5">
	                                  <span className="text-[8px] font-black uppercase tracking-[0.15em] text-slate-600">{PERMISSION_GROUP_META[group].title}</span>
	                                  <div className="flex flex-wrap gap-1.5">
	                                    {flagsInGroup.map((flag) => {
	                                      const meta = PERMISSION_FLAG_META[flag]
	                                      const on = meta.invert ? !user[flag] : user[flag]
	                                      const isAdminFlag = flag === 'is_admin'
	                                      const activeCls = isAdminFlag
	                                        ? 'bg-amber-500/15 border-amber-500/50 text-amber-300'
	                                        : 'bg-emerald-500/15 border-emerald-500/50 text-emerald-300'
	                                      return (
	                                        <button
	                                          key={flag}
	                                          onClick={() => handlePermissionFlagToggle(user, flag)}
	                                          disabled={!!permissionsSavingUser}
	                                          title={meta.desc}
	                                          className={`group/pill relative flex items-center gap-1.5 pl-1.5 pr-2.5 py-1 rounded-full border text-[10px] font-bold transition-all disabled:opacity-50 disabled:cursor-not-allowed ${on ? activeCls : 'bg-slate-800/40 border-slate-700 text-slate-500 hover:border-slate-600'}`}
	                                        >
	                                          <span className={`w-4 h-4 rounded-full flex items-center justify-center shrink-0 transition-colors ${on ? (isAdminFlag ? 'bg-amber-500' : 'bg-emerald-500') : 'bg-slate-700'}`}>
	                                            {on ? <Check size={11} className="text-white" strokeWidth={3.5} /> : <X size={10} className="text-slate-400" strokeWidth={3} />}
	                                          </span>
	                                          {meta.label}
	                                        </button>
	                                      )
	                                    })}
	                                  </div>
	                                </div>
	                              )
	                            })}
	                            {isSaving && (
	                              <div className="flex items-center gap-2 text-cyan-400 self-end">
	                                <RefreshCw size={12} className="animate-spin" />
	                                <span className="text-[9px] font-black uppercase tracking-widest">Guardando</span>
	                              </div>
	                            )}
	                          </div>
	                        </div>
	                      )
	                    })}
	                  </div>
	                )}
	              </div>
	            </motion.div>
	          </div>
	        )}
	      </AnimatePresence>

	      <ProfileModal
	        isOpen={showProfileModal}
	        onClose={() => setShowProfileModal(false)}
        username={userProfile.username}
        avatar={userProfile.avatar}
        onUpdate={(data: any) => setUserProfile((prev: any) => ({ ...prev, ...data }))}
      />

      <OdooExportModal
        isOpen={showOdooExportModal}
        onClose={() => { if (!odooExpLoading) { setShowOdooExportModal(false); setOdooExpError(''); } }}
        onExportNormal={() => { setShowOdooExportModal(false); handleDownloadExcel(); }}
        onExportOdoo={handleOdooExportConfirm}
        loading={odooExpLoading}
        error={odooExpError}
        warehouses={visibleWarehouses}
      />

      {/* AI Transfer Analysis Modal */}
      <AnimatePresence mode="wait">
        {showTransferAnalysisModal && (
          <div className="fixed inset-0 bg-black/80 backdrop-blur-md z-[100] flex items-center justify-center p-4">
            <motion.div
              initial={{ opacity: 0, scale: 0.9, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.9, y: 20 }}
              className="bg-slate-900 border border-slate-800 rounded-[32px] shadow-2xl w-full max-w-2xl overflow-hidden flex flex-col relative"
            >
              {/* Glow effect */}
              <div className="absolute -top-24 -left-24 w-48 h-48 bg-indigo-500/10 blur-[100px] pointer-events-none"></div>

              {/* Header */}
              <div className="p-8 border-b border-slate-800/50 flex items-center justify-between bg-gradient-to-r from-slate-900 via-slate-900 to-indigo-900/10">
                <div className="flex items-center gap-5">
                  <div className="p-4 bg-indigo-500/10 rounded-2xl text-indigo-400 border border-indigo-500/20 shadow-lg shadow-indigo-500/5">
                    <BrainCircuit size={32} className={isAnalyzingTransfers ? "animate-spin-slow" : ""} />
                  </div>
                  <div className="flex flex-col">
                    <div className="flex items-center gap-3">
                      <h3 className="text-2xl font-black text-white uppercase tracking-tight">Análisis Estratégico</h3>
                      {!isAnalyzingTransfers && (transferSuggestions.length > 0 || transferOpportunities.length > 0) && (
                        <div className="flex items-center gap-1.5">
                          <div className="px-2 py-0.5 bg-indigo-500 text-white text-[10px] font-black rounded-lg shadow-lg shadow-indigo-500/20">
                            {transferSuggestions.length + transferOpportunities.length}
                          </div>
                        </div>
                      )}
                    </div>
                    <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest mt-1">Sugerencias Masivas de Traspaso</p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    onClick={handleDownloadTransferAnalysisExcel}
                    className="p-3 text-slate-500 hover:text-white hover:bg-slate-800 rounded-2xl transition-all border border-transparent hover:border-slate-700"
                    title="Descargar Excel"
                  >
                    <Download size={24} />
                  </button>
                  <button
                    onClick={() => setShowTransferAnalysisModal(false)}
                    className="p-3 text-slate-500 hover:text-white hover:bg-slate-800 rounded-2xl transition-all border border-transparent hover:border-slate-700"
                  >
                    <X size={24} />
                  </button>
                </div>
              </div>

              {/* Content */}
              <div className="p-4 sm:p-8 flex-1 overflow-auto custom-scrollbar max-h-[70vh]">
                {isAnalyzingTransfers ? (
                  <div className="flex flex-col items-center justify-center py-16 space-y-6">
                    <div className="relative">
                      <div className="w-16 h-16 border-4 border-indigo-500/10 border-t-indigo-500 rounded-full animate-spin"></div>
                      <div className="absolute inset-0 flex items-center justify-center">
                        <div className="w-8 h-8 bg-indigo-500/20 rounded-full animate-pulse"></div>
                      </div>
                    </div>
                    <div className="text-center">
                      <p className="text-white font-black uppercase tracking-widest text-xs animate-pulse">Procesando Datos...</p>
                      <p className="text-slate-500 text-[10px] uppercase font-bold tracking-tighter mt-2">La IA está evaluando ventas, stock y coberturas</p>
                    </div>
                  </div>
                ) : (
                  <div className="space-y-8">
                    {/* Visual Distribution Chart */}
                    {transferAnalysisStats && (() => {
                      const total = transferAnalysisStats.total_aprobados + transferAnalysisStats.total_oportunidades + transferAnalysisStats.total_rechazados;
                      return (
                        <div className="space-y-4 animate-in fade-in slide-in-from-top-4 duration-500">
                          <div className="flex justify-between items-end">
                            <div className="space-y-1">
                              <span className="text-[10px] font-black text-indigo-400 uppercase tracking-[0.2em] block">
                                Gráfico de Distribución
                              </span>
                              <h4 className="text-xl font-black text-white">Salud del Inventario</h4>
                            </div>
                            <div className="text-right">
                              <span className="text-[24px] font-black text-white">{total}</span>
                              <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest block">Ítems Evaluados</span>
                            </div>
                          </div>

                          {/* Complex Distribution Bar */}
                          <div className="relative pt-2 pb-8">
                            <div className="h-4 w-full bg-slate-800/50 rounded-full flex overflow-hidden border border-slate-700/50 shadow-2xl">
                              <motion.div
                                initial={{ width: 0 }}
                                animate={{ width: `${(transferAnalysisStats.total_aprobados / total) * 100}%` }}
                                transition={{ duration: 1, ease: "easeOut" }}
                                className="h-full bg-gradient-to-r from-emerald-600 to-emerald-400 shadow-[0_0_20px_rgba(16,185,129,0.3)] relative group"
                              />
                              <motion.div
                                initial={{ width: 0 }}
                                animate={{ width: `${(transferAnalysisStats.total_oportunidades / total) * 100}%` }}
                                transition={{ duration: 1.2, ease: "easeOut", delay: 0.2 }}
                                className="h-full bg-gradient-to-r from-amber-600 to-amber-400 shadow-[0_0_20px_rgba(245,158,11,0.2)]"
                              />
                              <motion.div
                                initial={{ width: 0 }}
                                animate={{ width: `${(transferAnalysisStats.total_rechazados / total) * 100}%` }}
                                transition={{ duration: 1.4, ease: "easeOut", delay: 0.4 }}
                                className="h-full bg-slate-700"
                              />
                            </div>

                            {/* Legend with Micro-stats */}
                            <div className="grid grid-cols-3 gap-4 mt-6">
                              <div className="bg-slate-900/40 border border-emerald-500/10 p-3 rounded-2xl">
                                <span className="text-[9px] font-black text-emerald-500 uppercase tracking-widest block mb-1">Aprobados</span>
                                <div className="flex items-baseline gap-1">
                                  <span className="text-lg font-black text-white">{transferAnalysisStats.total_aprobados}</span>
                                  <span className="text-[10px] text-slate-500">{Math.round((transferAnalysisStats.total_aprobados / total) * 100)}%</span>
                                </div>
                              </div>
                              <div className="bg-slate-900/40 border border-amber-500/10 p-3 rounded-2xl">
                                <span className="text-[9px] font-black text-amber-500 uppercase tracking-widest block mb-1">Oportunidades</span>
                                <div className="flex items-baseline gap-1">
                                  <span className="text-lg font-black text-white">{transferAnalysisStats.total_oportunidades}</span>
                                  <span className="text-[10px] text-slate-500">{Math.round((transferAnalysisStats.total_oportunidades / total) * 100)}%</span>
                                </div>
                              </div>
                              <div className="bg-slate-900/40 border border-rose-500/10 p-3 rounded-2xl">
                                <span className="text-[9px] font-black text-rose-500/50 uppercase tracking-widest block mb-1">Rechazados</span>
                                <div className="flex items-baseline gap-1">
                                  <span className="text-lg font-black text-white/40">{transferAnalysisStats.total_rechazados}</span>
                                  <span className="text-[10px] text-slate-600 font-bold">{Math.round((transferAnalysisStats.total_rechazados / total) * 100)}%</span>
                                </div>
                              </div>
                            </div>
                          </div>
                        </div>
                      );
                    })()}

                    {/* Text Summary/Explanation from AI */}
                    {transferAnalysisResult && (
                      <div className="p-6 bg-gradient-to-br from-indigo-500/10 to-transparent border border-indigo-500/20 rounded-[28px] relative overflow-hidden group shadow-inner shadow-indigo-500/5">
                        <div className="absolute top-0 right-0 p-4 opacity-10 group-hover:opacity-20 transition-opacity">
                          <BrainCircuit size={48} />
                        </div>
                        <p className="text-[10px] text-indigo-400 font-black uppercase tracking-[0.2em] mb-4 flex items-center gap-2">
                          <Info size={14} />
                          Análisis Estratégico v2.0
                        </p>
                        <p className="text-[13px] text-slate-200 font-medium leading-relaxed whitespace-pre-wrap">
                          {transferAnalysisResult.replace(/\.0\b/g, '')}
                        </p>
                      </div>
                    )}

                    {/* Suggestions Table */}
                    {transferSuggestions.length > 0 && (
                      <div className="space-y-4">
                        <div className="flex items-center gap-3">
                          <div className="h-px flex-1 bg-emerald-500/20"></div>
                          <span className="text-[10px] font-black text-emerald-400 uppercase tracking-[0.2em]">
                            Sugerencias Principales ({transferSuggestions.length})
                          </span>
                          <div className="h-px flex-1 bg-emerald-500/20"></div>
                        </div>

                        <div className="bg-slate-950/60 border border-slate-800 rounded-2xl shadow-xl relative overflow-auto">
                          <table className="w-full text-left border-collapse min-w-[500px]">
                            <thead>
                              <tr className="bg-slate-900/80 border-b border-slate-800">
                                <th className="px-5 py-3 text-[9px] font-black text-slate-500 uppercase tracking-widest">Producto</th>
                                <th className="px-5 py-3 text-[9px] font-black text-slate-500 uppercase tracking-widest text-center">Cant.</th>
                              </tr>
                            </thead>
                            <tbody>
                              {transferSuggestions.map((s, idx) => (
                                <tr key={s.id != null ? s.id : (s.name ?? idx)} className="border-b border-slate-800/30 hover:bg-emerald-500/5 transition-all group/row relative">
                                  <td className="px-5 py-3">
                                    <span className="text-[11px] font-bold text-slate-200 block">{s.name}</span>
                                  </td>
                                  <td className="px-5 py-3 text-center">
                                    <div className="relative inline-block group/tip">
                                      <div className="inline-flex items-center justify-center px-4 py-1.5 bg-emerald-500/10 border border-emerald-500/20 rounded-xl cursor-help">
                                        <span className="text-xs font-mono font-black text-emerald-400">{s.qty}</span>
                                      </div>
                                      <div className={`absolute ${idx < 2 ? 'top-0' : 'bottom-0'} right-full mr-6 w-72 p-4 bg-slate-900 border border-emerald-500/40 rounded-2xl shadow-2xl opacity-0 group-hover/tip:opacity-100 transition-all z-[110] pointer-events-none transform select-none`}>
                                        <p className="text-[9px] text-emerald-400 font-extrabold uppercase tracking-widest mb-2 flex items-center gap-1.5">
                                          <Info size={12} /> Análisis IA
                                        </p>
                                        <p className="text-[11px] text-slate-200 font-medium leading-relaxed">{s.reason}</p>
                                      </div>
                                    </div>
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {/* Opportunities Table */}
                    {transferOpportunities.length > 0 && (
                      <div className="space-y-4">
                        <div className="flex items-center gap-3">
                          <div className="h-px flex-1 bg-amber-500/20"></div>
                          <span className="text-[10px] font-black text-amber-500 uppercase tracking-[0.2em]">
                            Oportunidades (Llenar camión) ({transferOpportunities.length})
                          </span>
                          <div className="h-px flex-1 bg-amber-500/20"></div>
                        </div>

                        <div className="bg-slate-950/60 border border-slate-800 rounded-2xl shadow-xl relative overflow-auto">
                          <table className="w-full text-left border-collapse min-w-[500px]">
                            <thead>
                              <tr className="bg-slate-900/80 border-b border-slate-800">
                                <th className="px-5 py-3 text-[9px] font-black text-slate-500 uppercase tracking-widest">Producto</th>
                                <th className="px-5 py-3 text-[9px] font-black text-slate-500 uppercase tracking-widest text-center">Cant.</th>
                              </tr>
                            </thead>
                            <tbody>
                              {transferOpportunities.map((s, idx) => (
                                <tr key={s.id != null ? s.id : (s.name ?? idx)} className="border-b border-slate-800/30 hover:bg-amber-500/5 transition-all group/row relative">
                                  <td className="px-5 py-3">
                                    <span className="text-[11px] font-bold text-slate-300 block">{s.name}</span>
                                  </td>
                                  <td className="px-5 py-3 text-center">
                                    <div className="relative inline-block group/tip">
                                      <div className="inline-flex items-center justify-center px-4 py-1.5 bg-amber-500/10 border border-amber-500/20 rounded-xl cursor-help">
                                        <span className="text-xs font-mono font-black text-amber-500">{s.qty}</span>
                                      </div>
                                      <div className={`absolute ${idx < 2 ? 'top-0' : 'bottom-0'} right-full mr-6 w-72 p-4 bg-slate-900 border border-amber-500/40 rounded-2xl shadow-2xl opacity-0 group-hover/tip:opacity-100 transition-all z-[110] pointer-events-none transform select-none`}>
                                        <p className="text-[9px] text-amber-500 font-extrabold uppercase tracking-widest mb-2 flex items-center gap-1.5">
                                          <Info size={12} /> Micro-traspaso
                                        </p>
                                        <p className="text-[11px] text-slate-200 font-medium leading-relaxed">{s.reason}</p>
                                      </div>
                                    </div>
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {transferSuggestions.length === 0 && transferOpportunities.length === 0 && (
                      <div className="py-12 flex flex-col items-center justify-center space-y-4 border-2 border-dashed border-slate-800 rounded-[32px] bg-slate-900/20">
                        <div className="p-4 bg-slate-800/50 rounded-full text-slate-600">
                          <CheckCircle2 size={32} />
                        </div>
                        <div className="text-center">
                          <p className="text-sm font-bold text-slate-400">No se encontraron productos críticos con stock disponible</p>
                          <p className="text-[10px] text-slate-600 uppercase font-black tracking-widest mt-1">La sucursal destino parece estar bien abastecida para estos items o el origen no tiene excedentes.</p>
                        </div>
                      </div>
                    )}
                  </div>
                )}
              </div>

              {/* Footer */}
              {!isAnalyzingTransfers && (
                <div className="p-6 bg-slate-950/50 border-t border-slate-800 flex justify-end gap-3 md:gap-4">
                  <button
                    onClick={() => setShowTransferAnalysisModal(false)}
                    className="px-6 md:px-8 py-3 bg-slate-800 hover:bg-slate-700 text-slate-300 text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all"
                  >
                    Descartar
                  </button>
                  {transferSuggestions.length > 0 && transferOpportunities.length > 0 && (
                    <button
                      onClick={() => applyAISuggestions(false)}
                      className="px-6 py-3 bg-slate-800 hover:bg-slate-700 text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all flex items-center gap-2 border border-slate-700"
                    >
                      Solo Prioritarios ({transferSuggestions.length})
                    </button>
                  )}
                  {(transferSuggestions.length > 0 || transferOpportunities.length > 0) && (
                    <button
                      onClick={() => applyAISuggestions(true)}
                      className="px-8 md:px-10 py-3 bg-indigo-600 hover:bg-indigo-500 text-white text-[10px] font-black uppercase tracking-widest rounded-2xl transition-all shadow-lg shadow-indigo-500/20 flex items-center justify-center gap-3 group"
                    >
                      <Plus size={16} className="group-hover:rotate-90 transition-transform" />
                      {transferOpportunities.length > 0
                        ? `Preparar Todo (${transferSuggestions.length + transferOpportunities.length})`
                        : `Preparar Traspaso (${transferSuggestions.length})`
                      }
                    </button>
                  )}
                </div>
              )}
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Purchase Analysis Modal */}
      <AnimatePresence mode="wait">
        {salesDetail && (
          <div className="fixed inset-0 z-[210] flex items-center justify-center p-4">
            <div className="fixed inset-0 bg-black/70 backdrop-blur-sm" onClick={() => setSalesDetail(null)} />
            <motion.div
              key="sales-detail-modal"
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="relative z-10 w-full max-w-[95vw] md:max-w-2xl bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[85vh]"
            >
              {/* Header */}
              <div className="p-5 border-b border-slate-800 flex items-center justify-between flex-none">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-cyan-500/10 rounded-xl">
                    <ShoppingCart size={18} className="text-cyan-400" />
                  </div>
                  <div>
                    <h2 className="text-sm font-black text-white tracking-tight">Detalle de Ventas — últimos {salesDetail.data?.days ?? salesPeriodDays} días</h2>
                    <p className="text-[10px] text-slate-500 font-medium truncate max-w-[60vw]">
                      <span className="text-cyan-400 font-bold">{salesDetail.warehouseName}</span> · {salesDetail.product?.name || salesDetail.product?.barcode}
                    </p>
                  </div>
                </div>
                <button onClick={() => setSalesDetail(null)} className="p-2 hover:bg-slate-700 rounded-xl transition-colors text-slate-400 hover:text-white">
                  <X size={16} />
                </button>
              </div>

              {/* Body */}
              <div className="p-5 overflow-y-auto flex-1">
                {salesDetail.loading ? (
                  <div className="flex flex-col items-center justify-center py-16 gap-4">
                    <div className="w-12 h-12 border-4 border-cyan-500/20 border-t-cyan-500 rounded-full animate-spin" />
                    <p className="text-[11px] text-slate-400 font-medium">Consultando ventas en Odoo...</p>
                  </div>
                ) : salesDetail.error ? (
                  <div className="text-center py-16 text-rose-400 text-xs font-bold">{salesDetail.error}</div>
                ) : !salesDetail.data || salesDetail.data.lines.length === 0 ? (
                  <div className="text-center py-16 text-slate-500 text-xs font-bold">Sin ventas registradas en este periodo.</div>
                ) : (
                  <>
                    {/* Resumen */}
                    <div className="grid grid-cols-3 gap-3 mb-5">
                      <div className="bg-slate-800/50 rounded-xl p-3 border border-slate-700/50">
                        <div className="flex items-center gap-1.5 text-cyan-500 mb-1"><TrendingUp size={12} /><span className="text-[8px] font-black uppercase tracking-wider">Total vendido</span></div>
                        <span className="text-lg font-black text-white">{Math.round(salesDetail.data.total)}</span>
                      </div>
                      <div className="bg-slate-800/50 rounded-xl p-3 border border-slate-700/50">
                        <div className="flex items-center gap-1.5 text-emerald-500 mb-1"><Package size={12} /><span className="text-[8px] font-black uppercase tracking-wider">N° salidas</span></div>
                        <span className="text-lg font-black text-white">{salesDetail.data.count}</span>
                      </div>
                      <div className="bg-slate-800/50 rounded-xl p-3 border border-slate-700/50">
                        <div className="flex items-center gap-1.5 text-amber-500 mb-1"><Clock size={12} /><span className="text-[8px] font-black uppercase tracking-wider">Última venta</span></div>
                        <span className="text-[11px] font-black text-white">{salesDetail.data.last_sold ? new Date(salesDetail.data.last_sold.replace(' ', 'T') + 'Z').toLocaleString('es-BO', { day: '2-digit', month: '2-digit', year: '2-digit', hour: '2-digit', minute: '2-digit' }) : '—'}</span>
                      </div>
                    </div>

                    {/* Lista de ventas */}
                    <div className="rounded-xl border border-slate-800 overflow-hidden">
                      <table className="w-full text-left">
                        <thead className="bg-slate-800/50">
                          <tr>
                            <th className="px-3 py-2 text-[8px] font-black text-slate-400 uppercase tracking-wider">Fecha y hora</th>
                            <th className="px-3 py-2 text-[8px] font-black text-slate-400 uppercase tracking-wider">Referencia</th>
                            <th className="px-3 py-2 text-[8px] font-black text-slate-400 uppercase tracking-wider text-right">Cantidad</th>
                          </tr>
                        </thead>
                        <tbody>
                          {salesDetail.data.lines.map((ln, i) => (
                            <tr key={i} className="border-t border-slate-800/50 hover:bg-slate-800/30">
                              <td className="px-3 py-2 text-[11px] text-slate-300 font-mono whitespace-nowrap">
                                {new Date(ln.date.replace(' ', 'T') + 'Z').toLocaleString('es-BO', { day: '2-digit', month: '2-digit', year: '2-digit', hour: '2-digit', minute: '2-digit' })}
                              </td>
                              <td className="px-3 py-2 text-[10px] text-slate-500 truncate max-w-[200px]">{ln.ref}</td>
                              <td className="px-3 py-2 text-[12px] font-black text-cyan-300 text-right">{Math.round(ln.qty)}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}
              </div>
            </motion.div>
          </div>
        )}
        {stockDetail && (
          <div className="fixed inset-0 z-[210] flex items-center justify-center p-4">
            <div className="fixed inset-0 bg-black/70 backdrop-blur-sm" onClick={() => setStockDetail(null)} />
            <motion.div
              key="stock-detail-modal"
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="relative z-10 w-full max-w-[95vw] md:max-w-2xl bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[88vh]"
            >
              <div className="p-6 border-b border-slate-800 flex items-center justify-between flex-none">
                <div className="flex items-center gap-3">
                  <div className="p-2.5 bg-indigo-500/10 rounded-xl">
                    <Store size={22} className="text-indigo-400" />
                  </div>
                  <div>
                    <h2 className="text-base font-black text-white tracking-tight">Stock por sala</h2>
                    <p className="text-[11px] text-slate-500 font-medium truncate max-w-[60vw]">
                      {stockDetail.product?.name || stockDetail.product?.barcode}
                    </p>
                  </div>
                </div>
                <button onClick={() => setStockDetail(null)} className="p-2 hover:bg-slate-700 rounded-xl transition-colors text-slate-400 hover:text-white">
                  <X size={18} />
                </button>
              </div>
              <div className="p-6 overflow-y-auto flex-1">
                {stockDetail.rows.length === 0 ? (
                  <div className="text-center py-16 text-slate-500 text-sm font-bold">Sin stock en ninguna sala.</div>
                ) : (
                  <>
                    {userProfile.username.toLowerCase() === 'cami' && (
                      <button
                        onClick={() => setStockDetailIncludeStorage(prev => !prev)}
                        title={stockDetailIncludeStorage ? 'Sumando Almacén Central / Piso 3 al total. Click para dejar de sumarlos.' : 'Almacén Central / Piso 3 no se suman al total. Click para sumarlos.'}
                        className={`w-full mb-3 flex items-center gap-2.5 px-3 py-2 rounded-xl border transition-all duration-300 active:scale-[0.99] ${
                          stockDetailIncludeStorage
                            ? 'bg-amber-500/15 border-amber-500/40 text-amber-400 hover:bg-amber-500/25'
                            : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                        }`}
                      >
                        <div className="relative" style={{ width: '32px', height: '18px', borderRadius: '9px', flexShrink: 0, background: stockDetailIncludeStorage ? '#f59e0b' : '#475569' }}>
                          <div
                            className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                            style={{ width: '14px', height: '14px', borderRadius: '9999px', transform: stockDetailIncludeStorage ? 'translateX(14px)' : 'translateX(2px)' }}
                          />
                        </div>
                        <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">
                          {stockDetailIncludeStorage ? 'Sumando Almacén/Piso 3' : 'Sumar Almacén/Piso 3'}
                        </span>
                      </button>
                    )}
                    {userProfile.username.toLowerCase() === 'cami' && stockDetailIncludeStorage && (
                      <div className="mb-3 flex items-center gap-2 px-3 py-2 rounded-xl border border-amber-500/40 bg-amber-500/10">
                        <AlertTriangle size={14} className="text-amber-400 shrink-0" />
                        <span className="text-[10px] font-bold text-amber-300">El total incluye Almacén Central / Piso 3 (almacenes de almacenaje, no salas de venta).</span>
                      </div>
                    )}
                    <div className="bg-slate-800/50 rounded-xl p-4 border border-slate-700/50 mb-5 flex items-center justify-between">
                      <span className="text-[10px] font-black uppercase tracking-wider text-indigo-400">Total · {stockDetail.rows.length} salas</span>
                      <span className="text-2xl font-black text-white font-mono">
                        {userProfile.username.toLowerCase() === 'cami' && stockDetailIncludeStorage ? stockDetail.totalIncl : stockDetail.totalExcl}
                      </span>
                    </div>
                    <div className="rounded-xl border border-slate-800 overflow-hidden">
                      <table className="w-full text-left">
                        <thead className="bg-slate-800/50">
                          <tr>
                            <th className="px-4 py-3 text-[9px] font-black text-slate-400 uppercase tracking-wider">Sala</th>
                            <th className="px-4 py-3 text-[9px] font-black text-slate-400 uppercase tracking-wider text-right">Stock</th>
                          </tr>
                        </thead>
                        <tbody>
                          {stockDetail.rows.map((r, i) => {
                            const isStorage = isSimpleWarehouseName(r.name.toUpperCase());
                            const camiIncluding = userProfile.username.toLowerCase() === 'cami' && stockDetailIncludeStorage;
                            const isExcluded = isStorage && !camiIncluding;
                            return (
                            <tr key={i} className={`border-t border-slate-800/50 hover:bg-slate-800/30 ${isExcluded ? 'bg-rose-950/20' : ''}`}>
                              <td className="px-4 py-3 flex items-center gap-2">
                                <span className={`text-[13px] font-semibold ${isExcluded ? 'text-rose-400' : 'text-slate-200'}`}>{r.name}</span>
                                {isExcluded && <span className="text-[8px] font-black uppercase tracking-wider text-rose-500 bg-rose-500/10 border border-rose-500/30 px-1.5 py-0.5 rounded-full">no suma</span>}
                              </td>
                              <td className={`px-4 py-3 text-[15px] font-black text-right font-mono ${isExcluded ? 'text-rose-400' : 'text-indigo-300'}`}>{r.stock}</td>
                            </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                    <p className="mt-3 text-[9px] text-rose-400/70 font-medium">
                      {userProfile.username.toLowerCase() === 'cami' && stockDetailIncludeStorage
                        ? '* Almacenes de almacenaje (Almacén Central, Piso 3, etc.) SÍ se están sumando al total (switch activado).'
                        : '* Almacenes de almacenaje (Almacén Central, Piso 3, etc.) no se suman al total.'}
                    </p>
                  </>
                )}
              </div>
            </motion.div>
          </div>
        )}
        {salesTotalDetail && (
          <div className="fixed inset-0 z-[210] flex items-center justify-center p-4">
            <div className="fixed inset-0 bg-black/70 backdrop-blur-sm" onClick={() => setSalesTotalDetail(null)} />
            <motion.div
              key="sales-total-detail-modal"
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="relative z-10 w-full max-w-[95vw] md:max-w-2xl bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[88vh]"
            >
              <div className="p-6 border-b border-slate-800 flex items-center justify-between flex-none">
                <div className="flex items-center gap-3">
                  <div className="p-2.5 bg-cyan-500/10 rounded-xl">
                    <Store size={22} className="text-cyan-400" />
                  </div>
                  <div>
                    <h2 className="text-base font-black text-white tracking-tight">Ventas por sala · {customRange ? `${customRange.from} a ${customRange.to}` : `${salesTotalDetail.days} días`}</h2>
                    <p className="text-[11px] text-slate-500 font-medium truncate max-w-[60vw]">
                      {salesTotalDetail.product?.name || salesTotalDetail.product?.barcode}
                    </p>
                  </div>
                </div>
                <button onClick={() => setSalesTotalDetail(null)} className="p-2 hover:bg-slate-700 rounded-xl transition-colors text-slate-400 hover:text-white">
                  <X size={18} />
                </button>
              </div>
              <div className="p-6 overflow-y-auto flex-1">
                {salesTotalDetail.rows.length === 0 ? (
                  <div className="text-center py-16 text-slate-500 text-sm font-bold">Sin ventas en ninguna sala.</div>
                ) : (
                  <>
                    {userProfile.username.toLowerCase() === 'cami' && (
                      <button
                        onClick={() => setSalesDetailIncludeStorage(prev => !prev)}
                        title={salesDetailIncludeStorage ? 'Sumando Almacén Central / Piso 3 al total. Click para dejar de sumarlos.' : 'Almacén Central / Piso 3 no se suman al total. Click para sumarlos.'}
                        className={`w-full mb-3 flex items-center gap-2.5 px-3 py-2 rounded-xl border transition-all duration-300 active:scale-[0.99] ${
                          salesDetailIncludeStorage
                            ? 'bg-amber-500/15 border-amber-500/40 text-amber-400 hover:bg-amber-500/25'
                            : 'bg-slate-800/60 border-slate-700/50 text-slate-400 hover:bg-slate-700/60 hover:text-slate-300 hover:border-slate-600'
                        }`}
                      >
                        <div className="relative" style={{ width: '32px', height: '18px', borderRadius: '9px', flexShrink: 0, background: salesDetailIncludeStorage ? '#f59e0b' : '#475569' }}>
                          <div
                            className="absolute top-0.5 rounded-full bg-white shadow transition-transform duration-300"
                            style={{ width: '14px', height: '14px', borderRadius: '9999px', transform: salesDetailIncludeStorage ? 'translateX(14px)' : 'translateX(2px)' }}
                          />
                        </div>
                        <span className="text-[10px] font-black uppercase tracking-widest whitespace-nowrap">
                          {salesDetailIncludeStorage ? 'Sumando Almacén/Piso 3' : 'Sumar Almacén/Piso 3'}
                        </span>
                      </button>
                    )}
                    {userProfile.username.toLowerCase() === 'cami' && salesDetailIncludeStorage && (
                      <div className="mb-3 flex items-center gap-2 px-3 py-2 rounded-xl border border-amber-500/40 bg-amber-500/10">
                        <AlertTriangle size={14} className="text-amber-400 shrink-0" />
                        <span className="text-[10px] font-bold text-amber-300">El total incluye Almacén Central / Piso 3 (almacenes de almacenaje, no salas de venta).</span>
                      </div>
                    )}
                    <div className="bg-slate-800/50 rounded-xl p-4 border border-slate-700/50 mb-5 flex items-center justify-between">
                      <span className="text-[10px] font-black uppercase tracking-wider text-cyan-400">Total · {salesTotalDetail.rows.length} salas</span>
                      <span className="text-2xl font-black text-white font-mono">
                        {userProfile.username.toLowerCase() === 'cami' && salesDetailIncludeStorage ? salesTotalDetail.totalIncl : salesTotalDetail.totalExcl}
                      </span>
                    </div>
                    <div className="rounded-xl border border-slate-800 overflow-hidden">
                      <table className="w-full text-left">
                        <thead className="bg-slate-800/50">
                          <tr>
                            <th className="px-4 py-3 text-[9px] font-black text-slate-400 uppercase tracking-wider">Sala</th>
                            <th className="px-4 py-3 text-[9px] font-black text-slate-400 uppercase tracking-wider text-right">Ventas</th>
                          </tr>
                        </thead>
                        <tbody>
                          {salesTotalDetail.rows.map((r, i) => {
                            const isStorage = isSimpleWarehouseName(r.name.toUpperCase());
                            const isCamiUserModal = userProfile.username.toLowerCase() === 'cami';
                            const camiIncluding = isCamiUserModal && salesDetailIncludeStorage;
                            const isExcluded = isStorage && !camiIncluding;
                            return (
                            <tr key={i} className={`border-t border-slate-800/50 hover:bg-slate-800/30 ${isCamiUserModal && isStorage ? 'bg-rose-950/20' : ''}`}>
                              <td className="px-4 py-3 flex items-center gap-2">
                                <span className={`text-[13px] font-semibold ${isCamiUserModal && isStorage ? (isExcluded ? 'text-rose-400 underline decoration-dotted underline-offset-4' : 'text-amber-300 underline decoration-dotted underline-offset-4') : 'text-slate-200'}`}>{r.name}</span>
                                {isCamiUserModal && isExcluded && <span className="text-[8px] font-black uppercase tracking-wider text-rose-500 bg-rose-500/10 border border-rose-500/30 px-1.5 py-0.5 rounded-full">no suma</span>}
                              </td>
                              <td className={`px-4 py-3 text-[15px] font-black text-right font-mono ${isCamiUserModal && isStorage ? (isExcluded ? 'text-rose-400' : 'text-amber-300') : 'text-cyan-300'}`}>{r.sales}</td>
                            </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                    <p className="mt-3 text-[9px] text-rose-400/70 font-medium">
                      {userProfile.username.toLowerCase() === 'cami' && salesDetailIncludeStorage
                        ? '* Almacenes de almacenaje (Almacén Central, Piso 3, etc.) SÍ se están sumando al total (switch activado).'
                        : '* Almacenes de almacenaje (Almacén Central, Piso 3, etc.) no se suman al total.'}
                    </p>
                  </>
                )}
              </div>
            </motion.div>
          </div>
        )}
        {showPurchaseAnalysisModal && (
          <div className="fixed inset-0 z-[200] flex items-center justify-center p-4">
            <div className="fixed inset-0 bg-black/70 backdrop-blur-sm" onClick={() => { setShowPurchaseAnalysisModal(false); setPaSupplierSearch(''); setPaWarehouseSearch(''); setPaCategorySearch(''); setPaStep(1); }} />
<motion.div
               key={showPurchaseAnalysisModal ? 'purchase-analysis-modal' : null}
               initial={{ opacity: 0, scale: 0.95, y: 20 }}
               animate={{ opacity: 1, scale: 1, y: 0 }}
               exit={{ opacity: 0, scale: 0.95, y: 20 }}
               className="relative z-10 w-full max-w-[95vw] md:max-w-5xl bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl overflow-hidden"
             >
              {/* Loading Overlay */}
              <AnimatePresence mode="wait">
                {paExporting && (
                  <motion.div 
                    initial={{ opacity: 0 }} 
                    animate={{ opacity: 1 }} 
                    exit={{ opacity: 0 }}
                    className="absolute inset-0 z-50 bg-slate-900/80 backdrop-blur-md flex flex-col items-center justify-center gap-4"
                  >
                    <div className="relative">
                      <div className="w-16 h-16 border-4 border-sky-500/20 border-t-sky-500 rounded-full animate-spin"></div>
                      <BarChart3 size={24} className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 text-sky-400" />
                    </div>
                    <div className="text-center">
                      <h3 className="text-sm font-black text-white uppercase tracking-widest mb-1">Analizando Datos</h3>
                      <p className="text-[10px] text-slate-400 font-medium">Consultando ventas en tiempo real con Odoo...</p>
                    </div>
                  </motion.div>
                )}
              </AnimatePresence>
              {/* Header */}
              <div className="p-5 border-b border-slate-800 flex items-center justify-between">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-sky-500/10 rounded-xl">
                    <BarChart3 size={18} className="text-sky-400" />
                  </div>
                  <div>
                    <h2 className="text-sm font-black text-white tracking-tight">Análisis de Compras</h2>
                    <p className="text-[10px] text-slate-500 font-medium">{paStep === 1 ? 'Paso 1 de 2 — Fechas, Almacenes y Proveedores' : 'Paso 2 de 2 — Factor de Compra y Cobertura de Traspaso por ABC'}</p>
                  </div>
                </div>
                <button onClick={() => { setShowPurchaseAnalysisModal(false); setPaSupplierSearch(''); setPaWarehouseSearch(''); setPaCategorySearch(''); setPaStep(1); }} className="p-2 hover:bg-slate-700 rounded-xl transition-colors text-slate-400 hover:text-white">
                  <X size={16} />
                </button>
              </div>

              {/* Body */}
              <div className="p-6 space-y-6 max-h-[85vh] overflow-y-auto">
              {paStep === 2 ? (
                <div className="space-y-6">
                  <div className="space-y-4">
                    <p className="text-xs text-slate-400">Definí el <strong className="text-slate-300">factor</strong> que multiplica al máximo calculado (motor Min/Max ATI-PA-INV-003) para cada clasificación ABC. El Sugerido de compra por sala se calcula como <strong className="text-slate-300">(máximo calculado × factor) − stock actual</strong>. Factor 1 = llega al máximo calculado; factor 2 = el doble, etc.</p>
                    {(() => {
                      const abcOrder = ['A', 'B', 'C', 'D'];
                      const abcColors: Record<string, string> = {
                        A:  'border-amber-500/30 bg-amber-500/5 text-amber-500',
                        B:  'border-slate-600 bg-slate-800/50 text-slate-300',
                        C:  'border-slate-700 bg-slate-900/50 text-slate-400',
                        D:  'border-slate-700 bg-slate-900/30 text-slate-500',
                      };
                      return abcOrder.map(cls => (
                        <div key={cls} className={`flex items-center justify-between px-4 py-3 rounded-xl border ${abcColors[cls] || 'border-slate-700 bg-slate-900/20 text-slate-500'}`}>
                          <div className="flex items-center gap-3">
                            <span className={`text-sm font-black w-8 text-center px-1.5 py-0.5 rounded border ${abcColors[cls] || 'border-slate-700 text-slate-500'}`}>{cls}</span>
                            <span className="text-xs text-slate-400 font-medium">Factor de Compra</span>
                          </div>
                          <div className="flex items-center gap-2">
                            <input
                              type="number"
                              min={0}
                              step={0.1}
                              placeholder="—"
                              value={paPurchaseFactor[cls] ?? ''}
                              onChange={e => setPaPurchaseFactor(prev => ({ ...prev, [cls]: e.target.value }))}
                              className="w-24 bg-slate-900 border border-slate-700 focus:border-sky-500 rounded-lg px-3 py-1.5 text-sm text-white text-right focus:outline-none transition-colors"
                            />
                            <span className="text-xs text-slate-500 w-4">x</span>
                          </div>
                        </div>
                      ));
                    })()}
                  </div>

                  <div className="space-y-3 pt-2 border-t border-slate-800">
                    <p className="text-xs text-slate-400">Elegí si el pedido sugerido debe <strong className="text-slate-300">analizar traspasos entre salas</strong> antes de calcular la compra, o si cada sala se calcula de forma independiente sobre su propio stock.</p>
                    <div className="grid grid-cols-2 gap-3">
                      <button
                        type="button"
                        onClick={() => setPaIncludeTransfers(true)}
                        className={`text-left px-4 py-3 rounded-xl border transition-colors ${paIncludeTransfers ? 'border-sky-500 bg-sky-500/10' : 'border-slate-700 bg-slate-900/40 hover:border-slate-600'}`}
                      >
                        <p className={`text-xs font-black mb-1 ${paIncludeTransfers ? 'text-sky-400' : 'text-slate-300'}`}>Con traspaso</p>
                        <p className="text-[10px] text-slate-500 leading-snug">La compra sugerida se calcula después de asignar traspasos entre salas (comportamiento actual).</p>
                      </button>
                      <button
                        type="button"
                        onClick={() => setPaIncludeTransfers(false)}
                        className={`text-left px-4 py-3 rounded-xl border transition-colors ${!paIncludeTransfers ? 'border-sky-500 bg-sky-500/10' : 'border-slate-700 bg-slate-900/40 hover:border-slate-600'}`}
                      >
                        <p className={`text-xs font-black mb-1 ${!paIncludeTransfers ? 'text-sky-400' : 'text-slate-300'}`}>Sin traspaso</p>
                        <p className="text-[10px] text-slate-500 leading-snug">No mueve stock entre salas: solo extrae los datos y calcula la compra de cada sala sobre su propio stock.</p>
                      </button>
                    </div>
                  </div>

                  <div className="space-y-3 pt-2 border-t border-slate-800">
                    <p className="text-xs text-slate-400">Elegí cómo mostrar el <strong className="text-slate-300">Sugerido y la Cobertura</strong> en el Excel: desglosado por sala/almacén (además del Total), o solo la columna Total.</p>
                    <div className="grid grid-cols-2 gap-3">
                      <button
                        type="button"
                        onClick={() => setPaShowSalaColumns(true)}
                        className={`text-left px-4 py-3 rounded-xl border transition-colors ${paShowSalaColumns ? 'border-sky-500 bg-sky-500/10' : 'border-slate-700 bg-slate-900/40 hover:border-slate-600'}`}
                      >
                        <p className={`text-xs font-black mb-1 ${paShowSalaColumns ? 'text-sky-400' : 'text-slate-300'}`}>Por sala + Total</p>
                        <p className="text-[10px] text-slate-500 leading-snug">Muestra una columna Sug/Cob por cada sala y almacén, más el Total consolidado (comportamiento actual).</p>
                      </button>
                      <button
                        type="button"
                        onClick={() => setPaShowSalaColumns(false)}
                        className={`text-left px-4 py-3 rounded-xl border transition-colors ${!paShowSalaColumns ? 'border-sky-500 bg-sky-500/10' : 'border-slate-700 bg-slate-900/40 hover:border-slate-600'}`}
                      >
                        <p className={`text-xs font-black mb-1 ${!paShowSalaColumns ? 'text-sky-400' : 'text-slate-300'}`}>Solo Total</p>
                        <p className="text-[10px] text-slate-500 leading-snug">Oculta las columnas por sala/almacén y deja solo el Total consolidado.</p>
                      </button>
                    </div>
                  </div>

                  <div className={`space-y-4 pt-2 border-t border-slate-800 transition-opacity ${paIncludeTransfers ? '' : 'opacity-40 pointer-events-none'}`}>
                    <p className="text-xs text-slate-400">Definí cuántos <strong className="text-slate-300">días de cobertura</strong> objetivo tiene cada clasificación ABC para el <strong className="text-slate-300">traspaso entre salas</strong> (cuánto puede ceder una sala donante). No afecta la cantidad de compra.</p>
                    {(() => {
                      const abcOrder = ['A', 'B', 'C', 'D'];
                      const abcColors: Record<string, string> = {
                        A:  'border-amber-500/30 bg-amber-500/5 text-amber-500',
                        B:  'border-slate-600 bg-slate-800/50 text-slate-300',
                        C:  'border-slate-700 bg-slate-900/50 text-slate-400',
                        D:  'border-slate-700 bg-slate-900/30 text-slate-500',
                      };
                      return abcOrder.map(cls => (
                        <div key={cls} className={`flex items-center justify-between px-4 py-3 rounded-xl border ${abcColors[cls] || 'border-slate-700 bg-slate-900/20 text-slate-500'}`}>
                          <div className="flex items-center gap-3">
                            <span className={`text-sm font-black w-8 text-center px-1.5 py-0.5 rounded border ${abcColors[cls] || 'border-slate-700 text-slate-500'}`}>{cls}</span>
                            <span className="text-xs text-slate-400 font-medium">Cobertura Traspaso</span>
                          </div>
                          <div className="flex items-center gap-2">
                            <input
                              type="number"
                              min={0}
                              step={1}
                              placeholder="—"
                              value={paCoverage[cls] ?? ''}
                              onChange={e => setPaCoverage(prev => ({ ...prev, [cls]: e.target.value }))}
                              className="w-24 bg-slate-900 border border-slate-700 focus:border-sky-500 rounded-lg px-3 py-1.5 text-sm text-white text-right focus:outline-none transition-colors"
                            />
                            <span className="text-xs text-slate-500 w-8">días</span>
                          </div>
                        </div>
                      ));
                    })()}
                  </div>
                </div>
              ) : !purchasesLoaded && purchasesLoading ? (
                <div className="flex flex-col items-center justify-center gap-4 py-12">
                   <div className="relative">
                      <div className="w-12 h-12 border-4 border-indigo-500/20 border-t-indigo-500 rounded-full animate-spin"></div>
                      <BarChart3 size={18} className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 text-indigo-400" />
                    </div>
                  <div className="text-center">
                    <p className="text-xs font-black text-white uppercase tracking-widest mb-1">Cargando Solicitudes</p>
                    <p className="text-[10px] text-slate-500 font-medium">Preparando base de datos para el análisis...</p>
                  </div>
                </div>
              ) : (
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-6">
                    {/* Date range */}
                    <div>
                      <p className="text-xs font-black text-slate-400 uppercase tracking-widest mb-3">Rango de Fechas (Fecha Orden)</p>
                      <div className="grid grid-cols-2 gap-4">
                        <div>
                          <label className="text-[10px] text-slate-500 font-bold uppercase tracking-wider block mb-1.5">Desde</label>
                          <input
                            type="date"
                            value={paDateFrom}
                            onChange={e => setPaDateFrom(e.target.value)}
                            className="w-full bg-slate-800 border border-slate-700 rounded-xl px-4 py-2.5 text-sm text-white focus:outline-none focus:border-sky-500 transition-colors"
                          />
                        </div>
                        <div>
                          <label className="text-[10px] text-slate-500 font-bold uppercase tracking-wider block mb-1.5">Hasta</label>
                          <input
                            type="date"
                            value={paDateTo}
                            onChange={e => setPaDateTo(e.target.value)}
                            className="w-full bg-slate-800 border border-slate-700 rounded-xl px-4 py-2.5 text-sm text-white focus:outline-none focus:border-sky-500 transition-colors"
                          />
                        </div>
                      </div>
                    </div>

                    {/* Categorías */}
                    {paAvailableCategories.length > 0 && (
                      <div>
                        <div className="flex items-center justify-between mb-2">
                          <p className="text-xs font-black text-slate-400 uppercase tracking-widest">Categorías <span className="text-slate-600 font-medium normal-case">{paCategories.length ? `(${paCategories.length} sel.)` : '(todas)'}</span></p>
                          <div className="flex items-center gap-2">
                            {paCategories.length < paAvailableCategories.length && (
                              <button
                                onClick={() => setPaCategories(paAvailableCategories)}
                                className="flex items-center gap-1.5 px-2.5 py-1 bg-emerald-500/15 hover:bg-emerald-500/25 border border-emerald-500/40 hover:border-emerald-500/70 text-emerald-400 text-[11px] font-bold rounded-lg transition-all"
                              >
                                <CheckSquare size={12} />
                                Todas
                              </button>
                            )}
                            {paCategories.length > 0 && (
                              <button onClick={() => setPaCategories([])} className="flex items-center gap-1.5 px-2.5 py-1 bg-slate-700/50 hover:bg-slate-700 border border-slate-600/50 hover:border-slate-500 text-slate-400 hover:text-white text-[11px] font-bold rounded-lg transition-all">
                                <X size={11} />
                                Limpiar
                              </button>
                            )}
                          </div>
                        </div>
                        <div className="relative mb-2">
                          <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-500 pointer-events-none" />
                          <input
                            type="text"
                            placeholder="Buscar categoría..."
                            value={paCategorySearch}
                            onChange={e => setPaCategorySearch(e.target.value)}
                            className="w-full bg-slate-800 border border-slate-700 rounded-xl pl-8 pr-3 py-2 text-sm text-white placeholder-slate-500 focus:outline-none focus:border-sky-500 transition-colors"
                          />
                          {paCategorySearch && (
                            <button onClick={() => setPaCategorySearch('')} className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-500 hover:text-white transition-colors">
                              <X size={12} />
                            </button>
                          )}
                        </div>
                        <div className="bg-slate-800/50 border border-slate-700 rounded-xl p-2 max-h-[30vh] overflow-y-auto space-y-0.5">
                          {paAvailableCategories
                            .filter(cat => cat.toLowerCase().includes(paCategorySearch.toLowerCase()))
                            .map((cat: string) => (
                              <label key={cat} className="flex items-center gap-2.5 px-3 py-2 rounded-lg hover:bg-slate-700/50 cursor-pointer group">
                                <input
                                  type="checkbox"
                                  checked={paCategories.includes(cat)}
                                  onChange={e => setPaCategories(e.target.checked ? [...paCategories, cat] : paCategories.filter(c => c !== cat))}
                                  className="accent-sky-500 w-4 h-4"
                                />
                                <span className="text-sm text-slate-300 group-hover:text-white transition-colors truncate">{cat}</span>
                              </label>
                            ))}
                          {paAvailableCategories.filter(cat => cat.toLowerCase().includes(paCategorySearch.toLowerCase())).length === 0 && (
                            <p className="text-xs text-slate-500 text-center py-4">Sin resultados para "{paCategorySearch}"</p>
                          )}
                        </div>
                      </div>
                    )}

                    {/* Almacenes */}
                    {paAvailableWarehouses.length > 0 && (
                      <div>
                        <div className="flex items-center justify-between mb-2">
                          <p className="text-xs font-black text-slate-400 uppercase tracking-widest">Almacenes / Salas <span className="text-slate-600 font-medium normal-case">{paWarehouses.length ? `(${paWarehouses.length} sel.)` : '(todos)'}</span></p>
                          <div className="flex items-center gap-2">
                            {paWarehouses.length < paAvailableWarehouses.length && (
                              <button
                                onClick={() => { setPaWarehouses(paAvailableWarehouses) }}
                                className="flex items-center gap-1.5 px-2.5 py-1 bg-emerald-500/15 hover:bg-emerald-500/25 border border-emerald-500/40 hover:border-emerald-500/70 text-emerald-400 text-[11px] font-bold rounded-lg transition-all"
                              >
                                <CheckSquare size={12} />
                                Todos
                              </button>
                            )}
                            {paWarehouses.length > 0 && (
                              <button onClick={() => { setPaWarehouses([]); setPaSuppliers([]); }} className="flex items-center gap-1.5 px-2.5 py-1 bg-slate-700/50 hover:bg-slate-700 border border-slate-600/50 hover:border-slate-500 text-slate-400 hover:text-white text-[11px] font-bold rounded-lg transition-all">
                                <X size={11} />
                                Limpiar
                              </button>
                            )}
                          </div>
                        </div>
                        {/* Buscador de Almacenes */}
                        <div className="relative mb-2">
                          <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-500 pointer-events-none" />
                          <input
                            type="text"
                            placeholder="Buscar almacén..."
                            value={paWarehouseSearch}
                            onChange={e => setPaWarehouseSearch(e.target.value)}
                            className="w-full bg-slate-800 border border-slate-700 rounded-xl pl-8 pr-3 py-2 text-sm text-white placeholder-slate-500 focus:outline-none focus:border-sky-500 transition-colors"
                          />
                          {paWarehouseSearch && (
                            <button onClick={() => setPaWarehouseSearch('')} className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-500 hover:text-white transition-colors">
                              <X size={12} />
                            </button>
                          )}
                        </div>
                        <div className="bg-slate-800/50 border border-slate-700 rounded-xl p-2 max-h-[50vh] overflow-y-auto space-y-0.5">
                          {paAvailableWarehouses
                            .filter(wh => wh.toLowerCase().includes(paWarehouseSearch.toLowerCase()))
                            .map((wh: string) => (
                              <label key={wh} className="flex items-center gap-2.5 px-3 py-2 rounded-lg hover:bg-slate-700/50 cursor-pointer group">
                                <input
                                  type="checkbox"
                                  checked={paWarehouses.includes(wh)}
                                  onChange={e => setPaWarehouses(e.target.checked ? [...paWarehouses, wh] : paWarehouses.filter(w => w !== wh))}
                                  className="accent-sky-500 w-4 h-4"
                                />
                                <span className="text-sm text-slate-300 group-hover:text-white transition-colors truncate">{wh}</span>
                              </label>
                            ))}
                          {paAvailableWarehouses.filter(wh => wh.toLowerCase().includes(paWarehouseSearch.toLowerCase())).length === 0 && (
                            <p className="text-xs text-slate-500 text-center py-4">Sin resultados para "{paWarehouseSearch}"</p>
                          )}
                        </div>
                      </div>
                    )}
                  </div>

                  <div className="space-y-6">
                    {/* Proveedores */}
                    {paAvailableSuppliers.length > 0 && (
                      <div>
                        <div className="flex items-center justify-between mb-2">
                          <p className="text-xs font-black text-slate-400 uppercase tracking-widest">Proveedores <span className="text-slate-600 font-medium normal-case">{paSuppliers.length ? `(${paSuppliers.length} sel.)` : '(todos)'}</span></p>
                          <div className="flex items-center gap-2">
                            {paSuppliers.length < paAvailableSuppliers.length && (
                              <button
                                onClick={() => setPaSuppliers(paAvailableSuppliers)}
                                className="flex items-center gap-1.5 px-2.5 py-1 bg-emerald-500/15 hover:bg-emerald-500/25 border border-emerald-500/40 hover:border-emerald-500/70 text-emerald-400 text-[11px] font-bold rounded-lg transition-all"
                              >
                                <CheckSquare size={12} />
                                Todos
                              </button>
                            )}
                            {paSuppliers.length > 0 && (
                              <button onClick={() => setPaSuppliers([])} className="flex items-center gap-1.5 px-2.5 py-1 bg-slate-700/50 hover:bg-slate-700 border border-slate-600/50 hover:border-slate-500 text-slate-400 hover:text-white text-[11px] font-bold rounded-lg transition-all">
                                <X size={11} />
                                Limpiar
                              </button>
                            )}
                          </div>
                        </div>
                        {/* Buscador */}
                        <div className="relative mb-2">
                          <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-500 pointer-events-none" />
                          <input
                            type="text"
                            placeholder="Buscar proveedor..."
                            value={paSupplierSearch}
                            onChange={e => setPaSupplierSearch(e.target.value)}
                            className="w-full bg-slate-800 border border-slate-700 rounded-xl pl-8 pr-3 py-2 text-sm text-white placeholder-slate-500 focus:outline-none focus:border-sky-500 transition-colors"
                          />
                          {paSupplierSearch && (
                            <button onClick={() => setPaSupplierSearch('')} className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-500 hover:text-white transition-colors">
                              <X size={12} />
                            </button>
                          )}
                        </div>
                        <div className="bg-slate-800/50 border border-slate-700 rounded-xl p-2 max-h-[70vh] overflow-y-auto space-y-0.5">
                          {paAvailableSuppliers
                            .filter(sup => sup.toLowerCase().includes(paSupplierSearch.toLowerCase()))
                            .map((sup: string) => (
                              <label key={sup} className="flex items-center gap-2.5 px-3 py-2 rounded-lg hover:bg-slate-700/50 cursor-pointer group">
                                <input
                                  type="checkbox"
                                  checked={paSuppliers.includes(sup)}
                                  onChange={e => setPaSuppliers(e.target.checked ? [...paSuppliers, sup] : paSuppliers.filter(s => s !== sup))}
                                  className="accent-sky-500 w-4 h-4"
                                />
                                <span className="text-sm text-slate-300 group-hover:text-white transition-colors truncate">{sup}</span>
                              </label>
                            ))}
                          {paAvailableSuppliers.filter(sup => sup.toLowerCase().includes(paSupplierSearch.toLowerCase())).length === 0 && (
                            <p className="text-xs text-slate-500 text-center py-4">Sin resultados para "{paSupplierSearch}"</p>
                          )}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}
              </div>

              {/* Footer */}
              <div className="p-5 border-t border-slate-800 flex items-center justify-between gap-3">
                <p className="text-[10px] text-slate-600 font-medium flex items-center gap-2">
                  {purchasesLoading ? (
                    <>
                      <RefreshCw size={10} className="animate-spin text-indigo-400" />
                      Cargando datos...
                    </>
                  ) : (
                    (() => {
                      let filtered = purchaseOrders as any[];
                      if (paDateFrom) filtered = filtered.filter((l: any) => (l.date_order || '').slice(0, 10) >= paDateFrom);
                      if (paDateTo)   filtered = filtered.filter((l: any) => (l.date_order || '').slice(0, 10) <= paDateTo);
                      if (paWarehouses.length) filtered = filtered.filter((l: any) => paWarehouses.includes((l.entregar_a || '').replace(/:\s*Recepciones$/i, '').trim()));
                      if (paSuppliers.length)  filtered = filtered.filter((l: any) => paSuppliers.includes(String(l.supplier || '').replace(/\s+/g, ' ').trim()));
                      if (paCategories.length) filtered = filtered.filter((l: any) => paCategories.includes(l.category));
                      return `${filtered.length} líneas a exportar`;
                    })()
                  )}
                </p>
                <div className="flex gap-3">
                  <button
                    onClick={() => {
                      if (paStep > 1) { setPaStep((paStep - 1) as 1 | 2); }
                      else { setShowPurchaseAnalysisModal(false); setPaSupplierSearch(''); setPaWarehouseSearch(''); setPaCategorySearch(''); setPaStep(1); }
                    }}
                    className="px-6 py-2.5 bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-black uppercase tracking-widest rounded-xl transition-all"
                  >
                    {paStep > 1 ? 'Atrás' : 'Cancelar'}
                  </button>
                  {paStep === 1 ? (
                    <button
                      disabled={!paDateFrom || !paDateTo || !paWarehouses.length}
                      onClick={() => setPaStep(2)}
                      title={!paDateFrom || !paDateTo ? 'Seleccioná un rango de fechas' : !paWarehouses.length ? 'Seleccioná al menos un almacén' : ''}
                      className="px-7 py-2.5 bg-indigo-600 hover:bg-indigo-500 disabled:opacity-40 disabled:cursor-not-allowed text-white text-xs font-black uppercase tracking-widest rounded-xl transition-all flex items-center gap-2 shadow-lg shadow-indigo-500/20"
                    >
                      Siguiente →
                    </button>
                  ) : (
                    <button
                      onClick={handlePurchaseAnalysisExport}
                      disabled={paExporting || !paDateFrom || !paDateTo}
                      className="px-7 py-2.5 bg-sky-600 hover:bg-sky-500 disabled:opacity-40 disabled:cursor-not-allowed text-white text-xs font-black uppercase tracking-widest rounded-xl transition-all flex items-center gap-2 shadow-lg shadow-sky-500/20"
                    >
                      {paExporting
                        ? <><RefreshCw size={15} className="animate-spin" /> Generando...</>
                        : <><FileSpreadsheet size={15} /> Exportar Excel</>
                      }
                    </button>
                  )}
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>


    </div >
  )
}

const formatCoverage = (days: number | undefined) => {
  if (days === undefined || days === null) return "--";
  if (days >= 999) return "SIN VENTAS";
  return `${Math.round(days)}d`;
};

export default App;

/**
 * Motor de Cálculo: Mínimo, Máximo y Stock de Seguridad
 * ATI-PA-INV-003 v3.0 — rev03.08.26
 *
 * Implementa los numerales 3 a 7 del procedimiento oficial:
 *   3.  Detección de picos y demanda aplanada (base)
 *   4.  Parámetros generales (sell out ponderado, std, nivel de servicio, IC)
 *   5.  Cálculo base de mínimo, máximo y stock de seguridad
 *   6.  Ajuste por CV normalizado (solo clase Y/Z)
 *   7.  Demanda aplanada ajustada por CV normalizado y sell out sin pico (solo Y/Z)
 */

import {
  SERVICE_LEVEL_MATRIX,
  SERVICE_LEVEL_AUX,
  PEAK_COEFF,
  CV_LIMIT_CLASS_X,
  FRACTIONAL_CODE_PREFIXES,
  SELLOUT_WEIGHTS,
  type AbcClass,
  type XyzClass,
} from './minMaxConfig'

// ============================================================================
// TIPOS PÚBLICOS
// ============================================================================

export interface MinMaxInput {
  /** 12 valores mensuales de venta en unidades. Índice 0 = mes más reciente. */
  monthlySales: number[]
  /** Clase ABC del producto: 'A'|'B'|'C'|'D'|'E' */
  abcClass: AbcClass | string
  /** Clase XYZ del producto: 'X'|'Y'|'Z' */
  xyzClass: XyzClass | string
  /** Unidades por caja (UxC). 0 = no definido (sin redondeo a múltiplo). */
  uomPackage?: number
  /** Código de referencia del producto (para regla de redondeo prefijo "28"). */
  defaultCode?: string
}

export interface MinMaxResult {
  sellOutPonderado: number
  stdDev: number
  confidenceInterval: number
  min: number
  max: number
  safetyStock: number
  /** Valor crudo (sin redondear) previo a roundMinMax — para sumar Totales sin inflar. */
  minRaw: number
  maxRaw: number
  safetyStockRaw: number
  /** Índices de los meses (0-11) detectados como pico. */
  peakMonths: number[]
  /** Umbral de pico usado para esta capa. */
  peakThreshold: number
  /** Demanda aplanada (12 valores). Índice 0 = mes más reciente. */
  flattenedDemand: number[]
  /** Nivel de servicio utilizado. */
  serviceLevel: number
}

export interface CvAdjustedResult extends MinMaxResult {
  cvReal: number
  cvAdjustFactor: number
  stdDevAdj: number
  serviceLevelAux: number
}

export interface DemandAdjustedResult extends MinMaxResult {
  /** Sell out sin pico = promedio de la nueva demanda aplanada (excluyendo 0s). */
  sellOutSinPico: number
  /** Promedio de venta sin picos (valor de referencia, numeral 7.3). */
  avgWithoutPeaks: number
  /** Número de meses detectados como pico con el umbral ajustado. */
  peakCount: number
  cvAdjustFactor: number
  serviceLevelAux: number
}

export interface MinMaxOutput {
  /** Capa base (aplica a todos los productos con datos). null si no hay datos. */
  base: MinMaxResult | null
  /** Ajuste directo por CV normalizado. null si clase X o sin datos. */
  cvAdjusted: CvAdjustedResult | null
  /** Demanda aplanada ajustada con reconstrucción de serie. null si clase X o sin datos. */
  demandAdjusted: DemandAdjustedResult | null
  /** Capa de referencia para el analista: demandAdjusted (Y/Z) o base (X). */
  reference: MinMaxResult | null
  /** true si es clase Y o Z (aplica ajustes). */
  isYZ: boolean
  /** Nivel de servicio objetivo. null si clase D/E. */
  serviceLevel: number | null
}

// ============================================================================
// UTILIDADES ESTADÍSTICAS
// ============================================================================

/** Media aritmética simple. Retorna 0 si el array está vacío. */
function mean(vals: number[]): number {
  if (vals.length === 0) return 0
  return vals.reduce((s, v) => s + v, 0) / vals.length
}

/** Desviación estándar muestral (DESVEST.S). Retorna 0 si menos de 2 valores. */
function stdev(vals: number[]): number {
  if (vals.length < 2) return 0
  const m = mean(vals)
  const sq = vals.reduce((s, v) => s + (v - m) ** 2, 0)
  return Math.sqrt(sq / (vals.length - 1))
}

/**
 * Inversa de la distribución normal estándar (media 0, std 1).
 * Equivalente a DISTR.NORM.ESTAND.INV(p) de Excel.
 * Algoritmo de aproximación racional de Peter Acklam.
 * Error máximo: 1.15e-9.
 */
export function normalInvStd(p: number): number {
  if (p <= 0) return -Infinity
  if (p >= 1) return Infinity
  if (p === 0.5) return 0

  const a = [-3.969683028665376e1, 2.209460984245205e2,
    -2.759285104469687e2, 1.383577518672690e2,
    -3.066479806614716e1, 2.506628277459239e0]
  const b = [-5.447609879822406e1, 1.615858368580409e2,
    -1.556989798598866e2, 6.680131188771972e1,
    -1.328068155288572e1]
  const c = [-7.784894002430293e-3, -3.223964580411365e-1,
    -2.400758277161838e0, -2.549732539343734e0,
    4.374664141464968e0, 2.938163982698783e0]
  const d = [7.784695709041462e-3, 3.224671290700398e-1,
    2.445134137142996e0, 3.754408661907416e0]

  const pLow = 0.02425
  const pHigh = 1 - pLow

  let q: number, r: number
  if (p < pLow) {
    q = Math.sqrt(-2 * Math.log(p))
    return (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) /
      ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  }
  if (p <= pHigh) {
    q = p - 0.5
    r = q * q
    return (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q /
      (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
  }
  q = Math.sqrt(-2 * Math.log(1 - p))
  return -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) /
    ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
}

/**
 * Inversa de la distribución normal (media mu, desviación std).
 * Equivalente a DISTR.NORM.INV(p, mu, sigma) de Excel.
 */
export function normalInv(p: number, mu: number, sigma: number): number {
  return mu + sigma * normalInvStd(p)
}

/**
 * Intervalo de confianza normal.
 * Equivalente a INTERVALO.CONFIANZA.NORM(alpha, sigma, n) de Excel.
 * alpha = 1 - nivel de servicio.
 */
export function normalConfInterval(alpha: number, sigma: number, n: number): number {
  if (n <= 0 || sigma <= 0 || alpha <= 0 || alpha >= 1) return 0
  // z correspondiente a alpha/2 (bilateral)
  const z = Math.abs(normalInvStd(alpha / 2))
  return z * sigma / Math.sqrt(n)
}

// ============================================================================
// REDONDEO
// ============================================================================

/**
 * Redondea mínimo/máximo según el procedimiento (numeral 5.4):
 * - Si el código empieza con un prefijo de fraccionado (ej. "28") → 2 decimales.
 * - Para el resto → número entero (Math.ceil para el mínimo, Math.round para el máximo).
 * `uomPackage` no se usa para redondeo (el procedimiento no contempla múltiplos de
 * paquete) — se mantiene en la firma solo por compatibilidad con los llamadores.
 */
export function roundMinMax(
  value: number,
  defaultCode: string = '',
  uomPackage: number = 0,
  mode: 'min' | 'max' = 'min',
): number {
  if (value <= 0) return 0

  const isFractional = FRACTIONAL_CODE_PREFIXES.some(prefix =>
    defaultCode.startsWith(prefix)
  )

  if (isFractional) {
    return Math.round(value * 100) / 100
  }

  return mode === 'min' ? Math.ceil(value) : Math.round(value)
}

// ============================================================================
// CAPA BASE (numerales 3–5)
// ============================================================================

function calcBase(
  sales: number[],
  abc: string,
  xyz: string,
  defaultCode: string,
  uomPackage: number,
): MinMaxResult | null {
  const n = sales.length
  if (n === 0) return null

  const serviceLevel = SERVICE_LEVEL_MATRIX[abc]?.[xyz as XyzClass] ?? null
  if (serviceLevel === null) return null // clase D/E — no aplica

  // 3.1 Umbral de pico base
  const avgSales = mean(sales)
  const stdSales = stdev(sales)
  const coeff = PEAK_COEFF[xyz as XyzClass] ?? PEAK_COEFF.Z
  const peakThreshold = avgSales + stdSales * coeff

  // 3.2 Demanda aplanada (sin pico)
  const peakMonths: number[] = []
  const flattenedDemand = sales.map((v, i) => {
    if (v > peakThreshold) {
      peakMonths.push(i)
      return avgSales // reemplaza por promedio simple de los 12 meses
    }
    return v
  })

  // 4.1 Sell out ponderado (base)
  const weights = SELLOUT_WEIGHTS
  const totalWeight = weights.reduce((s, w) => s + w, 0)
  let sellOutPonderado = 0
  for (let i = 0; i < n && i < weights.length; i++) {
    sellOutPonderado += flattenedDemand[i] * weights[i]
  }
  sellOutPonderado /= totalWeight

  // 4.2 Desviación estándar (base) — sobre la demanda aplanada
  const stdDev = stdev(flattenedDemand)

  // 4.3 Nivel de servicio objetivo — ya obtenido arriba
  const nMonths = sales.filter(v => v > 0).length || n

  // 4.4 Intervalo de confianza (base)
  const alpha = 1 - serviceLevel
  const confidenceInterval = normalConfInterval(alpha, stdDev, nMonths)

  // 5.1 Mínimo (base)
  const minRaw = sellOutPonderado + confidenceInterval
  const min = roundMinMax(minRaw, defaultCode, uomPackage, 'min')

  // 5.2 Máximo (base)
  const maxRawUnguarded = minRaw <= 0
    ? 0
    : normalInv(serviceLevel, minRaw, stdDev)
  const maxRaw = Math.max(maxRawUnguarded, minRaw)
  const max = Math.max(roundMinMax(maxRaw, defaultCode, uomPackage, 'max'), min)

  // 5.3 Stock de seguridad (base)
  const ssRaw = normalInvStd(serviceLevel) * stdDev
  const safetyStockRaw = ssRaw <= 0 && minRaw > 0 ? minRaw : ssRaw
  const safetyStock = roundMinMax(safetyStockRaw, defaultCode, uomPackage, 'min')

  return {
    sellOutPonderado,
    stdDev,
    confidenceInterval,
    min,
    max,
    safetyStock,
    minRaw,
    maxRaw,
    safetyStockRaw,
    peakMonths,
    peakThreshold,
    flattenedDemand,
    serviceLevel,
  }
}

// ============================================================================
// CAPA CV NORMALIZADO (numeral 6) — Solo Y/Z
// ============================================================================

function calcCvAdjusted(
  sales: number[],
  abc: string,
  xyz: string,
  baseResult: MinMaxResult,
  defaultCode: string,
  uomPackage: number,
): CvAdjustedResult | null {
  if (xyz === 'X') return null

  const serviceLevelAux = SERVICE_LEVEL_AUX(abc)
  const n = sales.length

  // 6.1 CV real (sobre venta real, sin aplanar)
  const avgReal = mean(sales)
  const stdReal = stdev(sales)
  const cvReal = avgReal > 0 ? stdReal / avgReal : 0

  // 6.2 Factor de ajuste por CV normalizado
  const cvAdjustFactor = cvReal > 0
    ? Math.min(1, CV_LIMIT_CLASS_X / cvReal)
    : 1

  // 6.4 Desviación estándar ajustada
  const stdDevAdj = baseResult.stdDev * cvAdjustFactor

  // 6.5 Intervalo de confianza ajustado
  const nMonths = sales.filter(v => v > 0).length || n
  const alpha = 1 - serviceLevelAux
  const confidenceInterval = normalConfInterval(alpha, stdDevAdj, nMonths)

  // 6.6 Mínimo/Máximo/SS ajustados (usando sell out ponderado BASE)
  const minRaw = baseResult.sellOutPonderado + confidenceInterval
  const min = roundMinMax(minRaw, defaultCode, uomPackage, 'min')

  const maxRawUnguarded = minRaw <= 0
    ? 0
    : normalInv(serviceLevelAux, minRaw, stdDevAdj)
  const maxRaw = Math.max(maxRawUnguarded, minRaw)
  const max = Math.max(roundMinMax(maxRaw, defaultCode, uomPackage, 'max'), min)

  const ssRaw = normalInvStd(serviceLevelAux) * stdDevAdj
  const safetyStockRaw = ssRaw <= 0 && minRaw > 0 ? minRaw : ssRaw
  const safetyStock = roundMinMax(safetyStockRaw, defaultCode, uomPackage, 'min')

  return {
    ...baseResult, // reutiliza peakMonths, peakThreshold, flattenedDemand base
    sellOutPonderado: baseResult.sellOutPonderado,
    stdDev: baseResult.stdDev,
    confidenceInterval,
    min,
    max,
    safetyStock,
    minRaw,
    maxRaw,
    safetyStockRaw,
    serviceLevel: serviceLevelAux,
    cvReal,
    cvAdjustFactor,
    stdDevAdj,
    serviceLevelAux,
  }
}

// ============================================================================
// CAPA DEMANDA AJUSTADA (numeral 7) — Solo Y/Z
// ============================================================================

function calcDemandAdjusted(
  sales: number[],
  abc: string,
  xyz: string,
  baseResult: MinMaxResult,
  defaultCode: string,
  uomPackage: number,
): DemandAdjustedResult | null {
  if (xyz === 'X') return null

  const n = sales.length
  const serviceLevelAux = SERVICE_LEVEL_AUX(abc)

  // 6.1-6.2 Necesitamos el factor de ajuste por CV normalizado
  const avgReal = mean(sales)
  const stdReal = stdev(sales)
  const cvReal = avgReal > 0 ? stdReal / avgReal : 0
  const cvAdjustFactor = cvReal > 0 ? Math.min(1, CV_LIMIT_CLASS_X / cvReal) : 1

  // 7.1 Umbral de pico ajustado por CV normalizado
  const peakThresholdAdj = avgReal + stdReal * cvAdjustFactor

  // 7.2 Conteo de meses pico (con el umbral ajustado)
  const peakCount = sales.filter(v => v > peakThresholdAdj).length

  // 7.3 Promedio de venta sin picos (valor de referencia):
  // meses con venta > 0 y <= umbral de pico BASE
  const nonPeakMonths = sales.filter(v => v > 0 && v <= baseResult.peakThreshold)
  const avgWithoutPeaks = nonPeakMonths.length > 0 ? mean(nonPeakMonths) : avgReal

  // 7.4 Nueva demanda aplanada (ajustada por CV normalizado)
  const peakMonthsAdj: number[] = []
  const newFlattenedDemand = sales.map((v, i) => {
    if (v > peakThresholdAdj) {
      peakMonthsAdj.push(i)
      // Clase Y o Z con ≤3 meses pico → reemplaza por promedio sin picos
      if ((xyz === 'Y' || xyz === 'Z') && peakCount <= 3) {
        return avgWithoutPeaks
      }
      // Clase X, o Y/Z con >3 meses pico → promedio simple de los 12 meses
      return avgReal
    }
    return v
  })

  // 7.5 Sell out sin pico (ajustado) = promedio de la nueva demanda aplanada, excluyendo 0s
  const nonZeroAdj = newFlattenedDemand.filter(v => v > 0)
  const sellOutSinPico = nonZeroAdj.length > 0 ? mean(nonZeroAdj) : 0

  // 7.6 Sell out ponderado y std sobre la nueva demanda aplanada
  const weights = SELLOUT_WEIGHTS
  const totalWeight = weights.reduce((s, w) => s + w, 0)
  let sellOutPonderado = 0
  for (let i = 0; i < n && i < weights.length; i++) {
    sellOutPonderado += newFlattenedDemand[i] * weights[i]
  }
  sellOutPonderado /= totalWeight

  const stdDev = stdev(newFlattenedDemand)

  // 7.7 Mínimo, máximo y SS sobre la demanda aplanada ajustada
  const nMonths = newFlattenedDemand.filter(v => v > 0).length || n
  const alpha = 1 - serviceLevelAux
  const confidenceInterval = normalConfInterval(alpha, stdDev, nMonths)

  const minRaw = sellOutPonderado + confidenceInterval
  const min = roundMinMax(minRaw, defaultCode, uomPackage, 'min')

  const maxRawUnguarded = minRaw <= 0
    ? 0
    : normalInv(serviceLevelAux, minRaw, stdDev)
  const maxRaw = Math.max(maxRawUnguarded, minRaw)
  const max = Math.max(roundMinMax(maxRaw, defaultCode, uomPackage, 'max'), min)

  const ssRaw = normalInvStd(serviceLevelAux) * stdDev
  const safetyStockRaw = ssRaw <= 0 && minRaw > 0 ? minRaw : ssRaw
  const safetyStock = roundMinMax(safetyStockRaw, defaultCode, uomPackage, 'min')

  return {
    sellOutPonderado,
    stdDev,
    confidenceInterval,
    min,
    max,
    safetyStock,
    minRaw,
    maxRaw,
    safetyStockRaw,
    peakMonths: peakMonthsAdj,
    peakThreshold: peakThresholdAdj,
    flattenedDemand: newFlattenedDemand,
    serviceLevel: serviceLevelAux,
    sellOutSinPico,
    avgWithoutPeaks,
    peakCount,
    cvAdjustFactor,
    serviceLevelAux,
  }
}

// ============================================================================
// FUNCIÓN PRINCIPAL
// ============================================================================

/**
 * Calcula las tres capas de Mínimo, Máximo y Stock de Seguridad.
 *
 * @param input Datos del producto por sucursal.
 * @returns Las tres capas calculadas y la capa de referencia para el analista.
 */
export function calculateMinMax(input: MinMaxInput): MinMaxOutput {
  const {
    monthlySales,
    abcClass,
    xyzClass,
    uomPackage = 0,
    defaultCode = '',
  } = input

  const abc = (abcClass || 'C').toUpperCase()
  const xyz = (xyzClass || 'X').toUpperCase() as XyzClass

  // Normalizamos el array a 12 valores, rellenando con 0 si es más corto
  const sales = Array.from({ length: 12 }, (_, i) => monthlySales[i] ?? 0)

  const isYZ = xyz === 'Y' || xyz === 'Z'
  const serviceLevel = SERVICE_LEVEL_MATRIX[abc]?.[xyz] ?? null

  // Capa base
  const base = calcBase(sales, abc, xyz, defaultCode, uomPackage)

  if (!base) {
    return { base: null, cvAdjusted: null, demandAdjusted: null, reference: null, isYZ, serviceLevel }
  }

  // Capa CV ajustado (solo Y/Z)
  const cvAdjusted = isYZ
    ? calcCvAdjusted(sales, abc, xyz, base, defaultCode, uomPackage)
    : null

  // Capa demanda ajustada (solo Y/Z)
  const demandAdjusted = isYZ
    ? calcDemandAdjusted(sales, abc, xyz, base, defaultCode, uomPackage)
    : null

  // Referencia para el analista: demandAdjusted para Y/Z, base para X
  const reference: MinMaxResult | null = isYZ ? (demandAdjusted ?? base) : base

  return { base, cvAdjusted, demandAdjusted, reference, isYZ, serviceLevel }
}

/**
 * Devuelve las etiquetas de los meses (de más reciente a más antiguo).
 * Índice 0 = último mes calendario YA CERRADO (el mes en curso queda excluido,
 * igual que los buckets de `xyz_wh` del backend).
 */
export function getMonthLabels(now = new Date()): string[] {
  const labels: string[] = []
  for (let i = 0; i < 12; i++) {
    const d = new Date(now.getFullYear(), now.getMonth() - 1 - i, 1)
    labels.push(d.toLocaleDateString('es', { month: 'short', year: '2-digit' }))
  }
  return labels
}

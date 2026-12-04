/**
 * Configuración del Procedimiento de Cálculo de Mínimo, Máximo y Stock de Seguridad
 * ATI-PA-INV-003 v3.0 — rev03.08.26
 *
 * Estos parámetros pueden ser actualizados por el área de Planificación sin
 * modificar la lógica del motor de cálculo.
 */

export type AbcClass = 'A' | 'B' | 'C' | 'D' | 'E'
export type XyzClass = 'X' | 'Y' | 'Z'

/**
 * Matriz de nivel de servicio objetivo (probabilidad de no quiebre de stock).
 * Filas = Clase ABC, Columnas = Clase XYZ.
 * null = No aplica (clase D no tiene regla).
 */
export const SERVICE_LEVEL_MATRIX: Record<string, Record<XyzClass, number | null>> = {
  A: { X: 0.98, Y: 0.96, Z: 0.94 },
  B: { X: 0.95, Y: 0.93, Z: 0.90 },
  C: { X: 0.91, Y: 0.88, Z: 0.84 },
  D: { X: null, Y: null, Z: null },
  E: { X: null, Y: null, Z: null },
}

/**
 * Nivel de servicio auxiliar: para el ajuste por CV normalizado (numeral 6.3),
 * se usa el nivel de servicio de la columna "X" para la clase ABC del producto.
 */
export const SERVICE_LEVEL_AUX = (abc: string): number => {
  const row = SERVICE_LEVEL_MATRIX[abc]
  return (row?.X ?? 0.91) as number
}

/**
 * Coeficientes para el cálculo del umbral de pico base (numeral 3.1).
 * Multiplicado por la desviación estándar de la venta real.
 */
export const PEAK_COEFF: Record<XyzClass, number> = {
  X: 1.0,
  Y: 0.5,
  Z: 0.2,
}

/**
 * Límite de coeficiente de variación (CV) de referencia para la clase X.
 * Usado en el ajuste por CV normalizado (numeral 6.2).
 */
export const CV_LIMIT_CLASS_X = 0.5

/**
 * Prefijo de código de producto que indica fraccionado/peso.
 * Estos productos se redondean a 2 decimales en vez de enteros.
 */
export const FRACTIONAL_CODE_PREFIXES = ['28']

/**
 * Pesos ponderados para el sell out (el mes más reciente recibe peso 12,
 * el más antiguo peso 1). Índice 0 = mes más reciente.
 */
export const SELLOUT_WEIGHTS = Array.from({ length: 12 }, (_, i) => 12 - i)
// [12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1]

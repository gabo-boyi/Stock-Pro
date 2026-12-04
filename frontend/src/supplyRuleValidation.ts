export type RuleSeverity = 'CRITICO' | 'ADVERTENCIA'

export type RuleIssue = {
  caseNumber: number
  caseName: string
  severity: RuleSeverity
  fields: string[]
  detail: string
}

export type SupplyOrderpoint = {
  min: number
  max: number
  multiple?: number | null
  route?: string
  group?: string
}

const normalizeRuleText = (value: unknown) => String(value || '')
  .normalize('NFD')
  .replace(/[\u0300-\u036f]/g, '')
  .toLowerCase()
  .replace(/[^a-z0-9]+/g, ' ')
  .trim()

// Pendiente de definición de negocio: ponderación proveedor→almacén para saber qué
// rutas son válidas por sala. Case 3 queda fuera hasta recibir el mapeo de rutas.
export const ENABLE_ROUTE_PROVIDER_VALIDATION = false

export type CalculatedRule = { min: number; max: number }

/** Tolerancia antes de marcar la regla Odoo como des-alineada del cálculo oficial (ATI-PA-INV-003 §7.7). */
const RULE_DIMENSION_TOLERANCE = 0.15

export const getDaysSinceOdooDate = (value?: string | null, now = new Date()): number | null => {
  if (!value) return null
  const parsed = new Date(`${value.replace(' ', 'T')}Z`)
  if (Number.isNaN(parsed.getTime())) return null
  return Math.floor(Math.max(0, now.getTime() - parsed.getTime()) / 86_400_000)
}

export const validateSupplyRule = ({
  product,
  salaId,
  stock,
  salesWindow,
  salesPeriodDays,
  lastRuleRunAt,
  now = new Date(),
  orderpoint,
  warehouseNames,
  allowedWarehouseIds,
  calculatedRule,
}: {
  product: { active?: boolean }
  salaId: string
  stock: number
  salesWindow: number
  salesPeriodDays: number
  lastRuleRunAt?: string | null
  now?: Date
  orderpoint?: SupplyOrderpoint
  warehouseNames: Record<string, string>
  allowedWarehouseIds: string[]
  /** Mín/Máx oficial (ATI-PA-INV-003), congelado una vez al mes por getMonthlyCalculatedRule. */
  calculatedRule?: CalculatedRule | null
}): RuleIssue[] => {
  const issues: RuleIssue[] = []
  if (!orderpoint) {
    if (stock > 0) {
      issues.push({
        caseNumber: 6,
        caseName: 'Incoherencia ruta–sucursal',
        severity: 'CRITICO',
        fields: ['Ruta', 'Stock producto', 'Ubicación almacén', 'Regla'],
        detail: `Hay ${Math.round(stock)} u. en la sucursal, pero no existe una regla de abastecimiento.`,
      })
    }
    return issues
  }

  const min = Number(orderpoint.min)
  const max = Number(orderpoint.max)
  const multiple = orderpoint.multiple
  const route = String(orderpoint.route || '').trim()
  const group = String(orderpoint.group || '').trim()
  const hasExtendedRuleFields = Object.prototype.hasOwnProperty.call(orderpoint, 'group') || Object.prototype.hasOwnProperty.call(orderpoint, 'multiple')

  if (min > max) issues.push({ caseNumber: 1, caseName: 'Rango inválido', severity: 'CRITICO', fields: ['Cantidad mínima', 'Cantidad máxima'], detail: `Mínimo ${min} > máximo ${max}.` })

  const missing = [!route && 'Ruta', hasExtendedRuleFields && !group && 'Grupo de abastecimiento', hasExtendedRuleFields && multiple == null && 'Cantidad múltiple'].filter(Boolean) as string[]
  if (missing.length) issues.push({ caseNumber: 2, caseName: 'Campos obligatorios vacíos', severity: 'CRITICO', fields: missing, detail: `Sin valor: ${missing.join(', ')}.` })

  // Solo se marca una ruta incorrecta cuando su nombre menciona explícitamente otro
  // almacén conocido. Esto evita falsos positivos en rutas genéricas de Odoo.
  if (ENABLE_ROUTE_PROVIDER_VALIDATION && route) {
    const routeText = normalizeRuleText(route)
    const allowedIds = new Set(allowedWarehouseIds)
    const unexpected = Object.entries(warehouseNames).filter(([id, name]) => {
      const normalizedName = normalizeRuleText(name)
      return !allowedIds.has(id) && normalizedName.length >= 4 && routeText.includes(normalizedName)
    })
    if (unexpected.length) issues.push({
      caseNumber: 3,
      caseName: 'Ruta incorrecta',
      severity: 'CRITICO',
      fields: ['Ruta'],
      detail: `La ruta menciona un almacén ajeno a la sucursal: ${unexpected.map(([, name]) => name).join(', ')}.`,
    })
  }

  if (multiple != null && Number(multiple) <= 0) issues.push({ caseNumber: 4, caseName: 'Cantidad múltiple inválida', severity: 'ADVERTENCIA', fields: ['Cantidad múltiple'], detail: `Cantidad múltiple ${Number(multiple)}; debe ser mayor que cero.` })
  if (min < 0 || max < 0) {
    const fields = [min < 0 && 'Cantidad mínima', max < 0 && 'Cantidad máxima'].filter(Boolean) as string[]
    issues.push({ caseNumber: 5, caseName: 'Valores negativos', severity: 'CRITICO', fields, detail: `Valores negativos detectados: mín. ${min}, máx. ${max}.` })
  }
  if (product.active === false) issues.push({ caseNumber: 7, caseName: 'Producto inactivo con regla activa', severity: 'ADVERTENCIA', fields: ['Activar', 'Producto', 'Regla'], detail: 'El producto está archivado o descontinuado y conserva una regla.' })

  if (calculatedRule) {
    const { min: calcMin, max: calcMax } = calculatedRule
    const minLow = calcMin * (1 - RULE_DIMENSION_TOLERANCE)
    const maxHigh = calcMax * (1 + RULE_DIMENSION_TOLERANCE)
    const minOff = min < minLow
    const maxOff = max > maxHigh
    if (minOff || maxOff) {
      const direction = minOff ? 'subdimensionada' : 'sobredimensionada'
      issues.push({
        caseNumber: 8,
        caseName: 'Sobre / sub dimensionamiento de regla',
        severity: 'ADVERTENCIA',
        fields: ['Cantidad mínima', 'Cantidad máxima'],
        detail: `Regla ${direction}: Odoo min ${min}/max ${max} vs. calculado (ATI-PA-INV-003) min ${calcMin.toFixed(0)}/max ${calcMax.toFixed(0)}.`,
      })
    }
  }
  if (stock > max) issues.push({ caseNumber: 9, caseName: 'Exceso de stock', severity: 'ADVERTENCIA', fields: ['Stock por sala', 'Regla máxima'], detail: `Stock ${Math.round(stock)} > máximo ${max}.` })
  if (lastRuleRunAt) {
    const elapsedDays = getDaysSinceOdooDate(lastRuleRunAt, now)
    if (elapsedDays !== null && elapsedDays > 30) issues.push({
      caseNumber: 10,
      caseName: 'Producto sin rotación de regla',
      severity: 'ADVERTENCIA',
      fields: ['Última nota de traspaso/corrida', 'Fecha', 'Días transcurridos'],
      detail: `Última corrida desde Physical Locations: ${lastRuleRunAt} (${elapsedDays} días).`,
    })
  }
  return issues
}

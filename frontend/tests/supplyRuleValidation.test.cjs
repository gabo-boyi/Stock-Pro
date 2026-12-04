const assert = require('node:assert/strict')
const { validateSupplyRule } = require('/tmp/stockpro-rule-tests/supplyRuleValidation.js')

const baseRule = { min: 1, max: 10, multiple: 1, route: 'Ruta CEN', group: 'Reposición' }
const base = {
  product: { active: true },
  salaId: '11',
  stock: 5,
  salesWindow: 5,
  salesPeriodDays: 30,
  lastRuleRunAt: null,
  orderpoint: baseRule,
  warehouseNames: { '1': 'CEN', '11': 'NUBA 21', '99': 'Almacén Ajeno' },
  allowedWarehouseIds: ['11', '1'],
}

const expectCase = (caseNumber, severity, overrides) => {
  const issues = validateSupplyRule({ ...base, ...overrides })
  const issue = issues.find(item => item.caseNumber === caseNumber)
  assert.ok(issue, `Debe detectar el caso ${caseNumber}`)
  assert.equal(issue.severity, severity, `Severidad incorrecta para el caso ${caseNumber}`)
}

assert.deepEqual(validateSupplyRule(base), [], 'Una regla válida no debe generar alertas')

expectCase(1, 'CRITICO', { orderpoint: { ...baseRule, min: 11, max: 10 }, salesWindow: 10.5 })
expectCase(2, 'CRITICO', { orderpoint: { ...baseRule, route: '', group: '', multiple: null } })
assert.ok(!validateSupplyRule({ ...base, orderpoint: { ...baseRule, route: 'Traslado desde Almacén Ajeno' } }).some(i => i.caseNumber === 3), 'El caso 3 debe permanecer deshabilitado')
expectCase(4, 'ADVERTENCIA', { orderpoint: { ...baseRule, multiple: 0 } })
expectCase(5, 'CRITICO', { orderpoint: { ...baseRule, min: -1 } })
expectCase(6, 'CRITICO', { orderpoint: undefined, stock: 5 })
expectCase(7, 'ADVERTENCIA', { product: { active: false } })
assert.ok(!validateSupplyRule({ ...base, salesWindow: 20 }).some(i => i.caseNumber === 8), 'Sin calculatedRule, el caso 8 no debe dispararse')
expectCase(8, 'ADVERTENCIA', { calculatedRule: { min: 20, max: 40 } }) // Odoo min 1/max 10 muy por debajo → subdimensionada
expectCase(8, 'ADVERTENCIA', { orderpoint: { ...baseRule, min: 50, max: 100 }, calculatedRule: { min: 1, max: 10 } }) // Odoo muy por encima → sobredimensionada
assert.ok(!validateSupplyRule({ ...base, calculatedRule: { min: 1, max: 10 } }).some(i => i.caseNumber === 8), 'Dentro de tolerancia no debe alertar')
expectCase(9, 'ADVERTENCIA', { stock: 11 })
expectCase(10, 'ADVERTENCIA', { lastRuleRunAt: '2026-06-01 12:00:00', now: new Date('2026-08-04T12:00:00Z') })
assert.ok(!validateSupplyRule({ ...base, lastRuleRunAt: '2026-07-08 13:37:13', now: new Date('2026-08-04T12:00:00Z') }).some(i => i.caseNumber === 10), 'Una corrida de hace 27 días no debe alertar')

console.log('OK: casos activos verificados; caso 3 deshabilitado; caso 8 activo con calculatedRule; umbral de 30 días verificado.')

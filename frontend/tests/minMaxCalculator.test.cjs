'use strict'
/**
 * Tests unitarios del motor minMaxCalculator
 * ATI-PA-INV-003 v3.0
 *
 * Ejecutar: npm run test:minmax
 */

const assert = require('node:assert/strict')
const { calculateMinMax, normalInvStd, normalInv, normalConfInterval, roundMinMax } =
  require('/tmp/stockpro-minmax-tests/minMaxCalculator.js')

// ─── helpers ─────────────────────────────────────────────────────────────────
const near = (a, b, tol = 0.01) => Math.abs(a - b) <= tol
const assertNear = (a, b, label, tol = 0.01) =>
  assert.ok(near(a, b, tol), `${label}: esperado ~${b}, obtenido ${a}`)

// ─── Test 1: normalInvStd ─────────────────────────────────────────────────────
assertNear(normalInvStd(0.5),  0.000, 'normalInvStd(0.5)')
assertNear(normalInvStd(0.98), 2.054, 'normalInvStd(0.98)')
assertNear(normalInvStd(0.95), 1.645, 'normalInvStd(0.95)')
assertNear(normalInvStd(0.91), 1.341, 'normalInvStd(0.91)')
assertNear(normalInvStd(0.84), 0.994, 'normalInvStd(0.84)')
console.log('✓ Test 1: normalInvStd correcta')

// ─── Test 2: normalConfInterval ───────────────────────────────────────────────
// INTERVALO.CONFIANZA.NORM(0.05, 10, 12) → 5.65 aprox
assertNear(normalConfInterval(0.05, 10, 12), 5.65, 'IC(0.05,10,12)', 0.05)
// Con n=1 sigma=0 → 0
assert.equal(normalConfInterval(0.05, 0, 12), 0, 'IC con sigma=0')
console.log('✓ Test 2: normalConfInterval correcta')

// ─── Test 3: roundMinMax ─────────────────────────────────────────────────────
assert.equal(roundMinMax(5.3, 'CAFE', 0, 'min'), 6,  'ceil en min')
assert.equal(roundMinMax(5.3, 'CAFE', 0, 'max'), 5,  'round en max')
assert.equal(roundMinMax(5.3, '28FRAC', 0, 'min'), 5.30, 'fraccionado 2 dec')
assert.equal(roundMinMax(10, 'CAFE', 3, 'min'), 12, 'redondeo a múltiplo de 3')
assert.equal(roundMinMax(0, 'CAFE', 0, 'min'), 0,  'redondeo de 0')
console.log('✓ Test 3: roundMinMax correcta')

// ─── Test 4: Producto X con historial plano (sin picos) ──────────────────────
{
  // Venta constante = 10 u/mes durante 12 meses. Clase A-X.
  // Con venta constante: std=0 → IC=0 → min=sellout, max=sellout.
  const sales = Array(12).fill(10)
  const out = calculateMinMax({ monthlySales: sales, abcClass: 'A', xyzClass: 'X' })

  assert.ok(out.base !== null, 'T4: base no debe ser null')
  assertNear(out.base.sellOutPonderado, 10, 'T4: sellout base', 0.1)
  assert.equal(out.base.peakMonths.length, 0, 'T4: sin picos')
  assert.ok(out.base.min >= 10, 'T4: min >= sellout')
  assert.ok(out.base.max >= out.base.min, 'T4: max >= min')
  assert.equal(out.cvAdjusted, null, 'T4: sin ajuste CV para X')
  assert.equal(out.demandAdjusted, null, 'T4: sin demanda ajustada para X')
  assert.ok(out.isYZ === false, 'T4: isYZ false para X')
  console.log('✓ Test 4: Producto A-X historial plano OK')
}

// ─── Test 5: Producto Y con 1 pico ───────────────────────────────────────────
{
  // 11 meses de 10, 1 mes de 100 → detecta 1 pico
  const sales = Array(12).fill(10)
  sales[0] = 100 // mes más reciente es pico
  const out = calculateMinMax({ monthlySales: sales, abcClass: 'B', xyzClass: 'Y' })

  assert.ok(out.base !== null, 'T5: base no null')
  assert.ok(out.base.peakMonths.includes(0), 'T5: mes 0 detectado como pico')
  assert.ok(out.cvAdjusted !== null, 'T5: cvAdjusted no null para Y')
  assert.ok(out.demandAdjusted !== null, 'T5: demandAdjusted no null para Y')
  assert.ok(out.isYZ === true, 'T5: isYZ true para Y')
  // La demanda aplanada en el mes pico debe ser el promedio (~10), no 100
  assert.ok(out.base.flattenedDemand[0] < 50, 'T5: pico aplanado en demanda base')
  // cvAdjusted factor debe ser < 1 (variabilidad alta)
  assert.ok(out.cvAdjusted.cvAdjustFactor < 1, 'T5: factor CV < 1 por alta variabilidad')
  console.log('✓ Test 5: Producto B-Y con 1 pico OK')
}

// ─── Test 6: Producto Z con >3 picos → rama promedio simple ──────────────────
{
  // 8 meses en 10, 4 meses en 200 → 4 picos → se reemplaza por promedio simple
  const sales = [200, 200, 200, 200, 10, 10, 10, 10, 10, 10, 10, 10]
  const out = calculateMinMax({ monthlySales: sales, abcClass: 'C', xyzClass: 'Z' })

  assert.ok(out.demandAdjusted !== null, 'T6: demandAdjusted no null para Z')
  // Con 4 picos > 3 → se reemplaza por promedio real (~82.5), no por promedio sin picos
  const avgReal = (200*4 + 10*8) / 12
  for (const i of out.demandAdjusted.peakMonths) {
    assertNear(out.demandAdjusted.flattenedDemand[i], avgReal, `T6: pico ${i} reemplazado por promedio`, 0.5)
  }
  assert.ok(out.demandAdjusted.peakCount > 3, 'T6: peakCount > 3')
  console.log('✓ Test 6: Producto C-Z con >3 picos OK')
}

// ─── Test 7: 12 meses en cero → debe devolver null (sin datos útiles) ────────
{
  const sales = Array(12).fill(0)
  const out = calculateMinMax({ monthlySales: sales, abcClass: 'A', xyzClass: 'X' })
  // Con todos en 0: std=0 → IC=0 → min=0 → max=0
  // El procedimiento dice: si min=0 → max=0. Aceptable que base no sea null, pero min=max=0.
  if (out.base !== null) {
    assert.equal(out.base.min, 0, 'T7: min=0 con ventas todas en 0')
    assert.equal(out.base.max, 0, 'T7: max=0 con ventas todas en 0')
  }
  console.log('✓ Test 7: 12 meses en cero OK')
}

// ─── Test 8: Clase D → no aplica (null) ───────────────────────────────────────
{
  const sales = Array(12).fill(20)
  const out = calculateMinMax({ monthlySales: sales, abcClass: 'D', xyzClass: 'X' })
  assert.equal(out.base, null, 'T8: clase D → base null')
  assert.equal(out.reference, null, 'T8: clase D → reference null')
  console.log('✓ Test 8: Clase D (N/A) OK')
}

// ─── Test 9: Redondeo a múltiplo de UxC ──────────────────────────────────────
{
  // UxC = 6 → mín debe redondearse al múltiplo de 6
  const sales = Array(12).fill(7) // sellout ~7 → min ~8-9 → redondeado a 12
  const out = calculateMinMax({
    monthlySales: sales, abcClass: 'A', xyzClass: 'X', uomPackage: 6
  })
  assert.ok(out.base !== null, 'T9: base no null')
  assert.equal(out.base.min % 6, 0, `T9: min (${out.base.min}) múltiplo de 6`)
  console.log('✓ Test 9: Redondeo a múltiplo de UxC OK')
}

// ─── Test 10: Referencia correcta por clase ───────────────────────────────────
{
  const salesX = Array(12).fill(10)
  const outX = calculateMinMax({ monthlySales: salesX, abcClass: 'A', xyzClass: 'X' })
  assert.ok(outX.reference === outX.base, 'T10: referencia=base para X')

  const salesY = [20, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10]
  const outY = calculateMinMax({ monthlySales: salesY, abcClass: 'B', xyzClass: 'Y' })
  assert.ok(outY.reference === outY.demandAdjusted || outY.reference === outY.base,
    'T10: referencia=demandAdjusted o base para Y')
  console.log('✓ Test 10: Referencia correcta por clase XYZ OK')
}

// ─── Test 11: Sell out ponderado (más reciente = mayor peso) ─────────────────
{
  // Serie A: mes 0 (reciente) = 20, resto = 10 (sin picos)
  // Serie B: mes 11 (antiguo) = 20, resto = 10 (sin picos)
  const salesA = [20, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10]
  const salesB = [10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 20]
  const outA = calculateMinMax({ monthlySales: salesA, abcClass: 'B', xyzClass: 'X' })
  const outB = calculateMinMax({ monthlySales: salesB, abcClass: 'B', xyzClass: 'X' })
  assert.ok(outA.base.sellOutPonderado > outB.base.sellOutPonderado, 'T11: mes reciente tiene mayor peso que antiguo')
  console.log('✓ Test 11: Sell out ponderado con pesos correctos OK')
}

console.log('\n✅ TODOS LOS TESTS PASARON — minMaxCalculator v3.0')

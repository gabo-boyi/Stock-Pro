# Especificación: Módulo `stock_intelligence` — Base analítica de inventario y abastecimiento

**Instancia destino:** Odoo 17.0 (base 17.0.1.3), producción `ati_mcp_produccion`
**Fecha de especificación:** 2026-07-21
**Objetivo:** Construir la capa de datos y análisis de inventario (snapshots, detección de quiebres, surtido, ciclo de vida, ABC×XYZ, GMROI) que sirva de fundación para automatizar el abastecimiento en fases posteriores.

---

## 1. Contexto de la instancia (verificado en producción, no asumir)

- Multi-compañía: 5 empresas activas. Andy's Tiendas Inteligentes SRL (cía 1, 28 almacenes), Grupo Adaptia SRL (cía 3, 6 almacenes), Expandia Solutions SRL (cía 5, 12 almacenes), más 2 compañías menores (cías 2 y 4). **Total: 50 almacenes.**
- **Alcance decidido: todas las compañías.** Todo el diseño debe ser company-aware (campo `company_id`, record rules, crons que iteran por compañía).
- Catálogo: 18,683 `product.template` almacenables activos, 4,769 archivados.
- Canal de venta dominante: **POS** (`pos.order` / `pos.order.line`). Volumen abril–julio 2026: ~347k órdenes Andy's, ~80k Expandia, ~9k Adaptia. También existe `sale.order`; la demanda debe consolidar ambos canales.
- Reposición existente: **112,253 registros en `stock.warehouse.orderpoint`, todos con `trigger='manual'`** (min promedio ≈ 5, max ≈ 7.4). El módulo NO debe modificarlos en v1 (ver No-objetivos), pero el modelo de datos debe prever su recálculo futuro.
- Estado actual de datos: ~86,000 `stock.quant` con cantidad ≠ 0 en ubicaciones internas; **1,122 quants negativos** (overselling POS / fugas de proceso); **2,071 productos activos con `standard_price` = 0**.

## 2. Decisiones de diseño ya tomadas (no reabrir)

1. **Alcance:** las 5 compañías desde el inicio.
2. **Definición de quiebre:** `qty_available ≤ 0` para un producto que pertenece al surtido del almacén y cuyo ciclo de vida es Nuevo o Activo. (El "riesgo de quiebre" bajo punto de reorden NO es un evento en v1; puede ser un indicador de tablero.)
3. **Histórico:** reconstruir la **gestión 2026** (desde 2026-01-01 hasta la fecha de instalación) para snapshots y eventos de quiebre.
4. **Granularidad:** producto × **almacén** (no por ubicación interna). Usar `lot_stock_id` y sus hijas como perímetro del almacén.

## 3. No-objetivos de la v1 (explícitos)

- NO modificar ni activar automáticamente los `stock.warehouse.orderpoint` existentes. El motor de parámetros (Fase 5) solo **sugiere** min/max; la activación es una decisión humana posterior.
- NO forecasting con ML. La demanda se estima con promedios móviles y coeficiente de variación.
- NO tocar procesos transaccionales (POS, pickings, compras). El módulo es de solo-lectura sobre lo transaccional; solo escribe en sus propios modelos.
- NO snapshot por lote/serie ni por ubicación hija.

## 4. Prerequisitos de higiene de datos (Fase 0 — incluir como reportes/wizards del módulo)

El módulo debe incluir dos herramientas de diagnóstico, porque sin esto los KPIs salen falseados:

1. **Reporte de productos con costo 0** (2,071 hoy): vista lista filtrable por compañía/categoría, exportable, con acceso directo a corregir el costo. GMROI y valorización deben marcar (`flag`) los registros calculados sobre costo 0 en lugar de ocultarlos.
2. **Reporte de quants negativos** (1,122 hoy): vista con producto, almacén, cantidad, antigüedad del último movimiento, y acceso al ajuste de inventario estándar de Odoo. Los quants negativos SÍ cuentan como quiebre (stock ≤ 0), pero el reporte existe para sanearlos.

## 5. Modelo de datos

### 5.1 Extensión a `product.template` — Ciclo de vida

| Campo | Tipo | Detalle |
|---|---|---|
| `lifecycle_state` | Selection | `new` / `active` / `liquidation` / `discontinued`. Default `active` en la migración inicial, `new` para productos creados después. |
| `lifecycle_manual` | Boolean | Si True, el cron no recalcula el estado (override humano). |
| `lifecycle_date` | Date | Última transición. |
| `last_sale_date` | Date (computed/stored, actualizado por cron) | Última venta en cualquier canal, cualquier compañía. |

**Regla de recálculo automático (cron mensual, solo si `lifecycle_manual=False`):**
- `new` → `active`: primera venta registrada o >60 días desde creación con stock.
- `active` → `discontinued` (candidato): sin ventas NI compras NI recepciones en los últimos 180 días en ninguna compañía. Para no descontinuar en automático sin criterio humano: el cron lo mueve a `liquidation` y registra actividad (mail.activity) al responsable; `discontinued` solo por acción manual o parámetro de sistema que lo habilite.
- Los umbrales (60, 180) son parámetros de configuración (`res.config.settings`).

**Efecto del ciclo de vida:** `liquidation` y `discontinued` quedan **excluidos** del detector de quiebres y de futuras sugerencias de reposición, pero **incluidos** en el reporte de inventario parado (ahí son la señal, no el ruido).

### 5.2 `stock.assortment` — Matriz de surtido (la clave contra los "datos inútiles")

Define qué producto debería existir en qué almacén. Un quiebre solo se registra dentro del surtido.

| Campo | Tipo | Detalle |
|---|---|---|
| `product_id` | Many2one `product.product` | required, index |
| `warehouse_id` | Many2one `stock.warehouse` | required, index |
| `company_id` | Many2one related al warehouse | stored |
| `active` | Boolean | usar mecanismo estándar de archivado |
| `source` | Selection | `auto` / `manual` |
| `date_start`, `date_end` | Date | vigencia opcional |

- Constraint SQL: único por (product_id, warehouse_id).
- **Inicialización automática (wizard de instalación):** crear registro si el producto tuvo venta O stock > 0 en ese almacén dentro de la gestión 2026. Con 18.6k productos × 50 almacenes el universo teórico es ~930k pares; el surtido real será una fracción (estimar 100–250k). Hacerlo en SQL, no en ORM registro por registro.
- **Cron trimestral de refresco:** propone altas (producto nuevo con ventas en el almacén) y bajas (sin venta ni stock en 180 días → archivar con `source='auto'`). Las bajas de registros `manual` nunca son automáticas.

### 5.3 `stock.snapshot` — Fotografía diaria

Una fila por (fecha, producto, almacén) **solo para pares dentro del surtido activo** (más cualquier par fuera de surtido con stock ≠ 0, para no perder de vista inventario huérfano).

| Campo | Tipo | Detalle |
|---|---|---|
| `date` | Date | index |
| `product_id`, `warehouse_id`, `company_id` | Many2one | index compuesto (product, warehouse, date) |
| `qty_on_hand` | Float | cantidad física |
| `qty_available` | Float | disponible (descontando reservas) |
| `valuation` | Monetary | qty_on_hand × costo vigente (usar `standard_price`; marcar flag si costo=0) |
| `avg_daily_demand_30d` | Float | promedio móvil 30 días de unidades vendidas (POS + ventas), excluyendo días en quiebre |
| `days_since_last_sale` | Integer | |
| `coverage_days` | Float | qty_available / avg_daily_demand_30d (null si demanda 0) |
| `in_stockout` | Boolean | qty_available ≤ 0 |
| `in_assortment` | Boolean | |

**Implementación obligatoria en SQL directo** (INSERT ... SELECT sobre `stock.quant` agregado por almacén + demanda precalculada). Con ~100–250k pares de surtido, un enfoque ORM por registro no es viable. Commit por lotes (por almacén o por compañía).

**Cron:** diario, madrugada (después del cierre de sesiones POS), iterando compañías. Debe ser idempotente: si se re-ejecuta para una fecha, reemplaza (delete+insert) ese día.

**Retención:** parámetro de configuración. Default: detalle diario 400 días (cubre toda la gestión + margen); luego un cron de mantenimiento agrega a granularidad semanal (conservando promedio, mínimo, máximo y días en quiebre de la semana) en un modelo `stock.snapshot.weekly` y purga el detalle.

### 5.4 `stock.stockout.event` — Eventos de quiebre

| Campo | Tipo | Detalle |
|---|---|---|
| `product_id`, `warehouse_id`, `company_id` | Many2one | index |
| `date_start` | Date | primer día con qty_available ≤ 0 |
| `date_end` | Date | primer día de recuperación (null si abierto) |
| `state` | Selection | `open` / `closed` |
| `duration_days` | Integer (computed stored al cerrar) | |
| `est_lost_units` | Float | avg_daily_demand_30d (al inicio del evento) × duración |
| `est_lost_revenue` | Monetary | est_lost_units × precio de venta vigente |
| `detected_by` | Selection | `cron` / `backfill` |

**Lógica del detector (cron diario, corre después del snapshot):**
1. Para cada fila del snapshot del día con `in_stockout=True`, `in_assortment=True` y ciclo de vida en (`new`,`active`): si no hay evento `open` para ese par → crear evento.
2. Para cada evento `open` cuyo par tenga hoy `qty_available > 0` → cerrar (date_end = hoy, calcular duración y pérdidas).
3. Un producto que sale del surtido o pasa a liquidación con evento abierto → cerrar el evento con motivo (campo `close_reason`: `restock` / `assortment_removed` / `lifecycle_change`).

**KPIs derivados (vistas/pivots):** frecuencia de quiebres por almacén y por producto, duración promedio, fill rate aproximado = 1 − (días-producto en quiebre / días-producto en surtido), venta perdida estimada por período.

### 5.5 `stock.abc.xyz` — Clasificación ABCD × XYZ (mensual oficial + semanal de evolución)

Una fila por (período, producto, compañía). La clasificación es por compañía (no por almacén) en v1.

**Dos frecuencias, un mismo modelo, roles distintos:**
- `period_type = 'month'` → **clasificación oficial**: la única que alimenta políticas, sugerencias de reposición (Fase 5) y el ciclo de vida.
- `period_type = 'week'` → **serie de evolución**: solo para el tablero de tendencias y detección de migraciones (ej. productos subiendo de C a B = oportunidad de negocio). Nunca dispara políticas.

| Campo | Detalle |
|---|---|
| `period_type` | Selection: `month` / `week`. |
| `period_start` | Date (día 1 del mes o lunes de la semana). |
| `abc_class` | `A`/`B`/`C` sobre **margen de contribución acumulado** de los últimos 6 meses (no solo venta). Cortes configurables, default 80/15/5 del acumulado A/B/C. Si el margen no es confiable (costo 0), clasificar por venta y marcar flag. `D` se asigna por **criterio absoluto, no por porcentaje acumulado** (ver abajo). |
| `xyz_class` | Coeficiente de variación (CV) de la demanda **semanal** de las últimas 26 semanas (mínimo 8 semanas con datos). Cortes configurables, default: X < 0.5, Y 0.5–1.0, Z > 1.0. Productos con historia insuficiente → `N` (nuevo, sin clasificar). |
| `abc_class_raw` | La clase calculada del período, sin histéresis (para auditoría y para la serie semanal). |
| `revenue_6m`, `margin_6m`, `demand_cv` | Métricas de soporte para auditar la clase. |
| `suggested_policy` | Texto corto derivado de la celda de la matriz (ej. AX: "reposición automática, cobertura baja"; CZ: "revisar descontinuación"; D: "candidato a liquidación"). Solo informativo en v1. |

**Reglas complementarias (definidas por el usuario, 2026-09-30; implementadas en `action_recalcular_todo`, addon 17.0.1.3.3):**
- Producto con la etiqueta **NUEVO** (`product.tag`, a nivel variante) → **AX** en todos sus pares del almacén (sobrescribe la clase calculada; la calculada queda anotada en `x_suggested_policy`). Se aplica antes de Min/Max.
- Par producto×almacén **sin ventas en 365 días y con stock** (`qty_on_hand > 0` al corte) → **D** con XYZ `N` (sin historia). Se aplica después de Min/Max (D/N no tiene nivel de servicio, no genera sugerencia).
- Sin ventas **y** sin stock → **"-"** (no se crea fila: queda sin clasificar).
- El resto conserva el corte ABC de siempre (A ≤ 70 %, B ≤ 85 %, C ≤ 95 %, D el resto). Todo medido a la fecha de corte del demo (2026-04-11).

**Clase D (rotación pésima) — criterio absoluto configurable, default:** cero unidades vendidas en las últimas 8 semanas, O (cobertura > 180 días Y venta acumulada 8 semanas < umbral mínimo, default 2 unidades). Se evalúa antes que el corte porcentual: un producto D no participa del acumulado A/B/C. Solo aplica a productos con ciclo de vida `active` (los `new` van a `N`).

**Histéresis (solo clasificación oficial mensual):** la clase oficial de un producto solo cambia si `abc_class_raw` arroja la misma clase nueva en **2 períodos mensuales consecutivos**; mientras tanto conserva la anterior. Evita que la política de reposición "baile" con productos frontera. La serie semanal NO lleva histéresis (muestra el dato crudo).

**Integración con ciclo de vida:** producto en clase D oficial por 2 meses consecutivos → el cron de lifecycle lo propone a `liquidation` (con actividad al responsable), en lugar de esperar la regla de 180 días sin movimiento. La clase D es el detector temprano; el lifecycle es quien ejecuta.

**Crons:** semanal (lunes, `period_type='week'`, sin histéresis) y mensual (día 1, `period_type='month'`, con histéresis). Ambos sobre datos del snapshot y de las líneas de venta. Retención de la serie semanal: parámetro, default 104 semanas.

**Tablero de evolución:** vista pivot/graph sobre la serie semanal: conteo de productos por celda ABC×XYZ a lo largo del tiempo, y lista de "migraciones del período" (productos cuya clase raw cambió vs. la semana anterior), separando ascensos (oportunidad) de descensos (alerta temprana).

### 5.6 KPIs de valor de inventario (vistas SQL, `_auto=False`)

- **GMROI** por producto/categoría/compañía: margen bruto del período ÷ inventario promedio a costo (el promedio sale de los snapshots — nunca del stock actual).
- **Rotación y DSI** (días de inventario).
- **Inventario parado:** valorización agrupada por tramos de `days_since_last_sale` (0–30 / 31–90 / 91–180 / +180) cruzada con ciclo de vida. Este es el reporte donde los descontinuados y en liquidación aparecen destacados.

**Fuente de costo — Stock Intelligence vs. app "Vencidos" (no conciliadas, observación 3.1 de auditoría):** son fuentes de costo distintas a propósito, no un bug, pero no estaban documentadas hasta ahora.
- *Stock Intelligence* (este módulo): `product.product.standard_price` — costo contable/promedio, por **variante**, leído en la compañía del **almacén** (no la del usuario). Ver `_backfill_valuation` en `stock_snapshot.py`.
- *Vencidos* (webapp aparte): 1ª fila de `product.supplierinfo` de la **plantilla** (no de la variante), ordenada por `sequence`, sin filtrar compañía ni precio en 0 — replica literal de la pestaña "Compra" de la ficha de producto en Odoo. Ver endpoint "Costo Real GET" del webapp Vencidos.

Un mismo producto puede mostrar dos "costos" distintos entre ambas apps: costo contable vigente por un lado, precio de lista del primer proveedor cargado por el otro. Al día de hoy no hay conciliación entre las dos.

## 6. Reconstrucción histórica — Gestión 2026 (backfill)

**Objetivo:** poblar `stock.snapshot` y `stock.stockout.event` desde 2026-01-01.

**Algoritmo (todo en SQL, por almacén, como job por lotes con commits parciales):**
1. Punto de partida: cantidad actual por (producto, almacén) desde `stock.quant` agregado sobre las ubicaciones internas del almacén.
2. Movimientos netos diarios: agregar `stock.move.line` en estado `done` por (producto, almacén destino/origen, día) → delta diario con signo.
3. Reconstrucción hacia atrás: `stock(d-1) = stock(d) − delta(d)`. Serie diaria completa por par.
4. Demanda diaria histórica: agregar `pos.order.line` (órdenes pagadas/facturadas/done) + `sale.order.line` entregadas, por (producto, almacén del picking/config POS, día).
5. Calcular por día los campos del snapshot (promedio móvil, cobertura, in_stockout) y detectar eventos de quiebre recorriendo la serie (aperturas y cierres), con `detected_by='backfill'`.
6. Los pares evaluados son los del surtido inicializado en 5.2 (que se construye con esta misma data, así que el wizard de surtido corre primero).

**Precauciones:** ejecutar fuera de horario pico; procesar almacén por almacén; el job debe ser reanudable (registrar último almacén/fecha completado); estimar y reportar al final filas creadas y tiempo. Volumen esperado: ~200 días × 100–250k pares en surtido, pero solo materializar filas desde la primera fecha en que el par tuvo stock o venta (evitar millones de filas en cero).

## 7. Configuración (`res.config.settings`, por compañía donde aplique)

- Ventana de demanda para promedio móvil (default 30 días) y para CV (default 26 semanas).
- Umbrales de ciclo de vida (60 / 180 días) y de refresco de surtido (180 días).
- Cortes ABC (80/15/5) y XYZ (0.5 / 1.0).
- Criterio de clase D: semanas sin venta (default 8), cobertura máxima (default 180 días), venta mínima del período (default 2 unidades).
- Histéresis de clase oficial: períodos consecutivos requeridos (default 2). Retención de serie semanal ABC×XYZ (default 104 semanas).
- Retención de snapshot diario (default 400 días).
- Activar/desactivar detección en tiempo real de quiebre desde POS (default off en v1; hook opcional que abre el evento cuando una venta POS deja qty_available ≤ 0, sin bloquear jamás la venta).

## 8. Seguridad y multi-compañía

- Grupos: `stock_intelligence.group_user` (ver tableros y reportes) y `stock_intelligence.group_manager` (editar surtido, ciclo de vida, configuración, lanzar backfill).
- Record rules por `company_id` en todos los modelos nuevos, consistentes con las reglas multi-compañía estándar de Odoo 17.
- Los crons corren como superusuario pero iteran compañías explícitamente (`with_company`).

## 9. Interfaz mínima (v1)

- Menú raíz "Inteligencia de Inventario": Tablero (acciones a vistas pivot/graph sobre snapshot, quiebres, ABC×XYZ, inventario parado, GMROI), Surtido, Eventos de quiebre, Clasificación ABC-XYZ, Higiene de datos (costo 0, quants negativos), Configuración.
- Vistas list/pivot/graph estándar de Odoo son suficientes; no construir dashboards custom en v1.
- Smart buttons en la ficha de producto: quiebres del año, clase ABC-XYZ vigente, almacenes en surtido.

## 10. Fases de implementación y criterios de aceptación

**Fase 0 — Higiene:** reportes de costo 0 y quants negativos operativos. *Aceptación:* ambos reportes muestran los conteos reales y permiten navegar al registro a corregir.

**Fase 1 — Fundación:** ciclo de vida en producto + modelo de surtido + wizard de inicialización de surtido. *Aceptación:* surtido poblado para las 5 compañías; spot-check de 10 productos conocidos por el usuario confirma que sus almacenes son correctos.

**Fase 2 — Snapshot + backfill:** cron diario funcionando + reconstrucción de gestión 2026 completada. *Aceptación:* para 5 productos y 3 almacenes elegidos al azar, el stock reconstruido de una fecha pasada coincide con el reporte de valorización histórica de Odoo (`stock.quantity.history`) en esa fecha.

**Fase 3 — Quiebres:** detector diario + eventos históricos del backfill + KPIs de quiebre. *Aceptación:* el tablero responde "cuántas veces quebró stock cada almacén en 2026" filtrando descontinuados/fuera de surtido; los 1,122 quants negativos actuales aparecen como eventos abiertos.

**Fase 4 — Clasificación y valor:** ABCD×XYZ (oficial mensual con histéresis + serie semanal de evolución) + GMROI + inventario parado. *Aceptación:* la suma de valorización del reporte de inventario parado cuadra con la valorización total de Odoo (± productos con costo 0, flageados); el tablero de evolución muestra al menos 4 semanas de serie tras el backfill; una muestra de 10 productos en clase D es validada por el usuario como efectivamente de rotación pésima.

**Fase 5 — Motor de sugerencias min/max (diseño incluido, activación posterior):** modelo `stock.replenishment.suggestion` que calcula min/max propuestos por par (producto, almacén) según clase ABC-XYZ, demanda promedio, variabilidad y lead time real del proveedor (desde `purchase.order` recibidas: promedio fecha pedido → fecha recepción). Genera comparativo contra el orderpoint existente. **No escribe sobre `stock.warehouse.orderpoint`**; solo un wizard de aplicación manual por lotes, con filtro por clase (empezar por AX de un almacén piloto).

## 11. Consideraciones de rendimiento (obligatorias)

- Snapshot y backfill en SQL puro (`self.env.cr.execute`) con INSERT masivo; nunca `create()` en bucle sobre cientos de miles de registros.
- Índices: `stock_snapshot (product_id, warehouse_id, date)`, `stock_stockout_event (warehouse_id, state)`, `stock_assortment (warehouse_id, active)`.
- Crons con `ir.cron` timeout-safe: procesar por compañía/almacén y re-encolarse si no terminan (patrón de continuación).
- Ningún campo computed no-almacenado que dispare queries por registro en vistas de lista grandes.

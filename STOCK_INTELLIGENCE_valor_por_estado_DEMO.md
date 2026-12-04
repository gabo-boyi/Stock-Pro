# Stock Intelligence — "Valor del inventario por estado" (DEMO): pendientes y limitaciones

**Estado:** primera versión en DEMO (https://demo.ati.com.bo/intel-tablero → pestaña Valorización, al final).
**Corte analítico:** 2026-04-11, fin del día Bolivia (UTC-4). **Fecha del documento:** 2026-09-25.
**No está en producción.** Respaldos: `odoo_webapp_backups/intel-tablero_20260925_1629UTC/` (primera versión, con
reversión sin el apartado) y `odoo_webapp_backups/intel-tablero_20260925_1645UTC_pre_rediseno_valorizacion/`
(estado justo antes del rediseño; en Odoo `ir.attachment` 407251).

**Rediseño 2026-09-25 16:48 UTC (solo interfaz, mismos números):** la pestaña Valorización pasó de 6 tablas abiertas
a 3 cifras + una barra "qué sabemos del estado" + barras por estado + 2 tarjetas (quiebres largos, costo por
validar) + gráfico mensual (con nota sobre el salto de enero) + barras de las 6 salas de mayor valor. Ejemplos,
estacionales, costos, quiebres y tablas completas quedan plegados en secciones "Ver …". El control del total solo
se muestra si no cuadra. Para volver a la versión anterior: `pages/81_tablero.component.jsx` del respaldo 16:45
(conserva el cambio de adaza de las 16:40).

**Rótulos 16:54 UTC:** "Estado comprobado / Sin historial" pasó a "Con estado especial / Sin estado especial",
cada uno separado en "comprobado/confirmado" y "sin registro", con la frase principal "98,2% del valor no tiene
estado especial · 1,8% sí". Motivo: el rótulo anterior hacía parecer que no se había revisado el 98% del stock.
La cautela se mantiene: "sin registro" no se da por vigente.

**Legibilidad paso 1, 19:09–19:16 UTC (Quiebres e Inventario Parado; mismos números):**
- *Quiebres:* una frase resumen, 3 cifras (pérdida, sin stock hoy, más de 90 días) y el gráfico mensual en barras
  titulado "según el mes en que empezó el quiebre", con abril marcado como parcial y la advertencia de que no sirve
  para ver tendencia. Almacenes en barras (tabla plegada), antigüedad ordenada y con color, y etiqueta de estado
  actual (ESTACIONAL, DESCONTINUADO…) junto a los productos. El "cómo se calcula" queda plegado.
- *Inventario Parado:* los montos en Bs pasan a ser la cifra grande y el stock se separa en tiendas, almacenes
  centrales y producción interna según `x_motivo_exclusion`. "Sin dato" pasa a llamarse "Sin ninguna venta" (en ese
  almacén, desde jul-2024) y se marca "costo por validar" por tramo y en la lista.
- Solo datos de apoyo: rol del almacén, marca de costo por validar y etiqueta actual. Se verificó que las sumas por
  rol son iguales a los tramos. Respaldo: `odoo_webapp_backups/intel-tablero_20260925_1908UTC_pre_legibilidad_paso1/`
  (Odoo `ir.attachment` 407252). Se tocaron la página 81 y el endpoint 155.

**Legibilidad paso 2, 19:25–19:29 UTC ("costo por validar" en todas las listas con costo + Higiene):**
- La etiqueta "costo por validar" se agregó en los 10 peores GMROI del Tablero (global, por compañía y por almacén) y
  en cada fila de GMROI por producto. En GMROI se evalúa por producto y compañía, así también se marcan los pares sin
  stock al corte. La regla es la misma de Valorización: costo usado 0, o más de 5 veces el costo contable.
- *Higiene:* frase resumen y tarjeta "Costo muy alto" (Bs 14,2 M, 143 pares, 60 productos) en lugar de "Total de
  problemas". Se agregó la lista "Costo muy alto: revisar primero" por producto y compañía (costo usado, costo
  contable, veces, valor). En algunos casos (sachets Skin 1004) el que parece mal es el costo contable, no el usado.
- Se tocaron objetos de adaza: endpoint 152, páginas 83 y 84. Respaldo:
  `odoo_webapp_backups/intel-tablero_20260925_1924UTC_pre_legibilidad_paso2/` (Odoo `ir.attachment` 407253).

**Legibilidad paso 3, 19:37–19:39 UTC (ABC x XYZ y Comparador):**
- *ABC x XYZ:* frase principal: en tiendas, Bs 5,57 M (48,2% del stock clasificado de tiendas) está en clase D. Tres
  cifras: stock en D, 950 productos A sin stock y cobertura típica de A (35 días). La matriz muestra por celda la
  acción sugerida, el valor en Bs, la cantidad, los días de stock (mediana de `coverage_days`) y cuántos están sin
  stock con venta. Las clases D, N y ? van en una sola fila, y en D no se muestra cobertura porque muchos productos D
  figuran con demanda de 30 días, algo incoherente con su definición (problema de clasificación ya detectado).
- *Comparador:* la cobertura es la misma de siempre. Se agregó el estado por almacén (sin stock, bajo <7 d, OK,
  sobra >90 d, stock sin venta), orden por urgencia, conteo y una sugerencia simple de traslado: el origen conserva
  30 días, el destino llega a 30 días y solo entre almacenes de la misma empresa. El endpoint 153 ahora devuelve la
  empresa del almacén.
- Respaldo: `odoo_webapp_backups/intel-tablero_20260925_1935UTC_pre_legibilidad_paso3/` (Odoo `ir.attachment` 407254).

**Legibilidad paso 4, 19:47 UTC (Min/Max):**
- La sugerencia del módulo se compara con el stock del último snapshot.
- Solo en tiendas, 17% de los productos está en rango, 32% bajo el mínimo (6.067 sin stock, 5.682 de clase A) y 50%
  sobre el máximo. El stock sobre el máximo suma Bs 2,34 M, de los cuales Bs 65 mil tiene costo por validar.
- Los almacenes centrales se excluyen de la frase y de las listas porque su máximo sale de su propia venta. Almacén
  Central solo daba Bs 7,0 M "de más". Siguen visibles en la tabla por almacén.
- "Reponer primero" va ordenado por clase A, luego stock 0 antes que stock negativo (error de registro), luego menos
  días de stock y más venta. "Stock de más" va ordenado por Bs.
- Etiquetas: estado actual, costo por validar y stock negativo. Al hacer clic en un almacén se filtran las listas.
- Observación: el mínimo equivale a unos 30 días de venta, también en productos frescos (pan, lácteos), así que
  "Reponer hasta el máximo" en esos productos da cantidades mensuales.
- Respaldo: `odoo_webapp_backups/intel-tablero_20260925_1945UTC_pre_legibilidad_paso4/` (Odoo `ir.attachment` 407255).

**Legibilidad paso 5, 19:53 UTC (dos cambios de cálculo aprobados por el usuario):**
1. *Pérdida por mes:* la pérdida de cada quiebre se reparte entre los días que duró.
   - Barras apiladas: la parte de quiebres iniciados desde el 1 ene suma exactamente lo mismo que el KPI (Bs 6,04 M),
     y la parte de quiebres que venían de antes suma Bs 1,77 M.
   - Resultado: ene 2,05 · feb 2,16 · mar 2,63 · abr 0,96 M en 11 días. Es una tendencia que sube levemente; la curva
     anterior bajaba y era falsa.
2. *GMROI por clase:* ahora usa la clase de la matriz ABC×XYZ y se calcula como Σ margen / Σ inventario.
   - Global: A 5,72 · B 3,66 · C 3,27 · D 2,19.
   - Antes era un promedio simple con otra clasificación: A 24,48 · D 12,06.
   - El GMROI por producto no cambia.
   - El modal de adaza (endpoint 156) sigue mostrando el promedio de clase anterior.
- Respaldo: `odoo_webapp_backups/intel-tablero_20260925_1952UTC_pre_legibilidad_paso5/` (Odoo `ir.attachment` 407256).

**Filtro empresa/almacén, 20:14 UTC:** la fila de botones "Global (todos) / Global Andy's… / Almacén específico"
se reemplazó por un desplegable "Ver datos de", arriba a la derecha, agrupado por empresa y por almacén. Cuando hay
un filtro elegido aparece el aviso "Filtro activo". Las pestañas del Tablero ahora se ven subrayadas. No cambia datos.
Respaldo: Odoo `ir.attachment` 407257 + `odoo_webapp_backups/intel-tablero_20260925_2014UTC_pre_filtro_desplegable/`.

**Selector con diseño y filtro de período, 21:01–21:27 UTC:**
- "Ver datos de" pasó a ser un selector propio, con buscador, empresas y almacenes agrupados por tipo.
- Al lado se agregó el selector **Período**, limitado a la gestión 2026 como dice el SPEC. Tiene accesos rápidos
  (Gestión 2026, Último mes, Últimos 3 meses) y uno por mes.
- El endpoint nuevo 157 `tablero-periodo` calcula en menos de 1 s:
  - Quiebres del período: quiebres iniciados en 2026, contando solo su parte dentro del período. La gestión completa
    da los mismos Bs 6,04 M; marzo da Bs 2,41 M.
  - Inventario parado al último día.
  - Valorización al inicio y al fin del período.
- ABC x XYZ y GMROI no usan el período y lo dicen en pantalla.
- Respaldos: adjuntos 407259–407262 y `odoo_webapp_backups/intel-tablero_20260925_2101UTC_selector_y_periodo/`.

Complementa `SPEC_stock_intelligence.md`. Nada de lo de abajo requiere cargar estados, fechas ni temporadas a mano:
lo que no existe en Odoo queda como "desconocido" o "estimado".

## 1. Qué hace el apartado (resumen)

- Desglosa la **misma** valorización del snapshot (misma fuente de costo, sin tocar fórmulas ni GMROI) por estado:
  DESCONTINUADO, POR DESCONTINUAR, POR ARCHIVAR, ESTACIONAL (etiquetas de la variante) y archivado de la variante.
- Nivel de evidencia por producto al corte, desde `auditlog` (`product.product`):
  **respaldado** (el registro demuestra el estado), **estado histórico desconocido** (sin registro: se muestra la
  etiqueta actual aparte, nunca como prueba), **historial inconsistente** (los registros se contradicen), **puesto
  después del corte**. Sin etiqueta **no** se asume vigente.
- Todo el stock queda en el total. Control automático: desglose = valorización (verificado global, 7 compañías y
  33 salas, diferencia Bs 0).
- Stock con quiebres anteriores (solo eventos cerrados con inicio y fin ≤ corte; días = fin − inicio; categorías
  superpuestas, no se suman).
- ESTACIONAL: etiqueta existente + fecha de asignación; la ventana de temporada es **solo estimada** (concentración de
  ventas en 3 meses), no ausencia de ventas fuera de ella.

Cifras globales al corte: total Bs 51.810.659 · con estado respaldado Bs 939.326 (1,8%) · sin etiqueta según
registros Bs 6.057.664 (11,7%) · **estado histórico desconocido Bs 44.813.571 (86,5%)** · inconsistente Bs 97.

## 2. Pendientes de costos (identificados, NO corregidos)

La fuente de costo actual se mantiene. El apartado marca como "costo pendiente de validación" las filas con costo 0
o con costo usado > 5 × `standard_price` de la compañía. Total marcado: **Bs 14.222.445 en 17.498 pares**.

| # | Pendiente | Monto | Responsable sugerido |
|---|---|---|---|
| C1 | **Producto 40110** (2814019000009, M. PRIMA ALMIDÓN DE MAÍZ X PESO, GRANIPAN): 1ª fila de proveedor MATERIA PRIMA GRANIPAN con precio 240 por gramo (≈ precio de una bolsa de 25 kg); la 2ª fila y el costo contable dicen ~0,0096–0,0115 Bs/g | Bs 13.269.600 de valorización inflada (real ≈ Bs 600–640) | Responsables del maestro de proveedores. El usuario confirmó que el módulo lee bien el dato de Odoo. |
| C2 | Otras 142 filas con costo usado > 5 × costo contable (ej. 66286 rizador NUBA a 697 vs venta 38; 44701 rubor Beauty Creations) | Bs 952.845 | Mismo equipo; lista en el Tablero, "Costos pendientes de validación" |
| C3 | 17.355 pares con costo 0 (la 1ª fila de proveedor tiene precio 0 aunque el producto tiene costo contable) | Valor real desconocido (con `standard_price` sería ≈ Bs 4,9M) | Definir regla: ¿1ª fila aunque sea 0, o 1ª fila con precio > 0? |
| C4 | **Regla de costo acordada** (2026-09-25): costo = 1ª fila de la pestaña Compra **a nivel plantilla** (ej. CC CREAM PALLADIO RICH 52W → 32,886). Los datos actuales usan la fila **de la variante** cuando existe (→ 27,0396) | Recalcula ~5.732 filas; total ≈ Bs 51,42M con la regla de plantilla | Decisión tomada; implementación pendiente (no se hizo en esta revisión) |
| C5 | Código y SPEC dicen `standard_price`; los datos guardados usan precio de proveedor. Re-ejecutar el `_backfill_valuation` del addon local cambiaría la fuente sin avisar | — | Alinear código + SPEC con C4 antes de cualquier recálculo |
| C6 | Duplicados en `product.supplierinfo` (≈29% de filas en exceso; 2.694 grupos con precios distintos) hacen que "la 1ª fila" dependa del orden de carga | — | Deduplicación (ya dimensionada en la auditoría de septiembre) |
| C7 | Referencia: valorización contable de Odoo (`stock.valuation.layer`) al corte ≈ Bs 40,0M vs Tablero Bs 51,8M | Diferencia ≈ Bs 11,8M, casi toda explicada por C1 + C2 | Solo para conciliación |

## 3. Limitaciones del historial de estados

| # | Limitación | Efecto en el apartado |
|---|---|---|
| H1 | `auditlog` (regla "Edicion de productos", `product.product`, escrituras, tipo full) existe desde **2025-03-28**. Antes no hay registro. | Etiquetas presentes antes de esa fecha: "antes del primer registro" (inicio desconocido). |
| H2 | No registra **creaciones** (`log_create = false`) ni cambios por SQL directo. | Variantes etiquetadas al crearlas o por SQL: "estado histórico desconocido". |
| H3 | Se detectaron escrituras no registradas: 4 variantes con etiquetas actuales distintas a su último registro y 1 reactivada sin registro (más 1 ruptura en la cadena de archivado). | Se muestran como "historial inconsistente" (4 pares, Bs 97 al corte). |
| H4 | **`product.template` no está auditado.** El archivado de plantillas no tiene fecha; solo el de la variante. 1.033 variantes con plantilla archivada no tienen ningún registro. | El apartado usa solo el archivado de la variante. |
| H5 | Las etiquetas (`product.tag`) **no tienen compañía** y viven en la variante (`additional_product_tag_ids`). | Un estado aplica igual a todas las compañías/salas; no se puede expresar "descontinuado solo en Nuba". |
| H6 | Los campos de ciclo de vida del módulo están vacíos: `atisi_lifecycle_*` todo "active" por defecto, `x_lifecycle_*` todo NULL; "liquidación" no existe en datos. | No se usan como estado. |
| H7 | **No hay meses de temporada registrados.** ESTACIONAL es solo una etiqueta (383 variantes); su fecha de asignación no es la temporada. | La ventana se **estima** con ventas; se muestra como estimación. |
| H8 | La historia de ventas empieza el 2024-07-02 (≈21 meses al corte): abril–junio solo tiene un año; muchos productos son nuevos. La disponibilidad (snapshot) solo es observable en 17 salas con historia desde abr-2025. | De 71 candidatos que repiten ventana, solo 8 tuvieron stock fuera de la ventana; en 46 la venta baja coincide con falta de stock (no concluyente). |
| H9 | Los quiebres son todos reconstruidos (`detected_by = backfill`) y solo para pares en surtido; la cobertura empieza en fechas distintas por sala (2024-07 a 2026-01). 977 eventos abiertos tienen `duration_days` desfasado. | El apartado calcula duraciones con fechas, no con `duration_days`. |
| H10 | El bloque grande (**Bs 44,8M, 86,5%**) es stock de productos que nunca tuvieron un cambio de etiqueta registrado: su estado al corte no se puede probar (probablemente "sin estado", pero no está demostrado). | Se muestra como "estado histórico desconocido - sin etiqueta actual". |

## 4. Checklist antes de evaluar el paso a producción

- [ ] Resolver o aceptar explícitamente C1 (40110) y revisar C2; decidir C3.
- [ ] Implementar la regla de costo C4 y alinear código/SPEC (C5) — cambia el total, hay que volver a verificar el control.
- [ ] Verificar que **producción** tenga la misma regla de `auditlog` activa y continua desde 2025-03-28 (demo es una
      copia; no asumir). Repetir las pruebas de continuidad (Q2 de `diagnostico_estados_demo_v2.sql`).
- [ ] Definir el corte en producción: el apartado usa `max(snapshot.date)`; en producción los crons de snapshot están
      inactivos por diseño.
- [ ] Medir en producción: el bloque tarda ≈ 9 s y solo corre cuando se recalcula la caché; la caché del Tablero pasó
      de 114 KB a 449 KB (evaluar mover ejemplos por sala al endpoint `tablero-detalle-almacen`).
- [ ] Coordinar con **adaza@ati.com.bo**, que edita el mismo webapp (páginas 81/84, endpoint 156, archivo 43): una
      edición desde una copia vieja borraría este apartado. Tomar un respaldo nuevo justo antes del deploy.
- [ ] Validar con negocio 10 productos por nivel de evidencia (respaldado / desconocido / inconsistente) en 2–3 salas.

## 5. Paquete del módulo 17.0.1.3.0 (2026-09-28)

Zip: `odoo_addon/ati_stock_intelligence_completo_17.0.1.3.0.zip`
(sha256 `8184dc6661fd70b4e28616725a7f9a6c7ceaa15d8ff320130611ebad58cd3caa`). Instrucciones en `INSTALACION.md` dentro del módulo.

- **Modelos, motor de cálculo y crons:** idénticos a la 1.2.0 instalada. Actualizar no recalcula nada.
- **Carpeta `webapp/`:** trae las 5 páginas, el archivo del modal y los 5 endpoints, copiados de DEMO con verificación sha256.
- **Instalación de la webapp:** `models/webapp_sync.py` la crea o actualiza en cada instalación o actualización del módulo:
  - Modo por defecto `auto`. Parámetro `atisi_stock_intelligence.webapp_sync_mode`, con opciones `auto`, `overwrite`, `create_missing` y `off`.
  - Guarda un respaldo en un adjunto antes de modificar algo.
  - Detecta ediciones hechas a mano mediante huellas guardadas en `atisi_stock_intelligence.webapp_hashes`, y en ese caso no las pisa.
  - Nunca borra nada.
  - Si hubo cambios, invalida la caché de las 4 páginas.
  - Crea el índice FTS del Comparador.
- **Resultado de cada instalación:** queda en `atisi_stock_intelligence.webapp_sync_last`.
- **Dependencias:** se agrega `purchase`. `odoo_remote_mcp` es dependencia blanda a propósito: si fuera dependencia declarada, desinstalarlo borraría los datos del módulo.
- **Tablero sin auditlog:** se agregó una protección (`HAY_AUDITLOG`) para que el Tablero no falle en bases sin auditlog. Se desplegó en DEMO el 2026-09-28 a las 13:15 (respaldo en ir.attachment 407264) y los totales quedaron idénticos.
- **Validaciones realizadas:**
  - py_compile, XML, esbuild en los 6 JSX y sha256 de los 16 archivos: sin errores.
  - Las 12 huellas del paquete coinciden con la webapp viva de DEMO, así que actualizar DEMO no cambiaría nada.
  - Prueba local con un Odoo simulado en 9 escenarios: crear, sin cambios, conflicto, overwrite con respaldo, webapp vieja sin huellas, create_missing, off, sin odoo_remote_mcp y archivo alterado con rollback.
- **No instalado en ningún servidor todavía.**

### 5.1 Ajuste 17.0.1.3.1 (2026-09-28, 15:05 UTC, aplicado en DEMO)

- Tras la reinstalación de la 1.3.0 en DEMO (el instalador reportó 12 sin cambios) se revisó la webapp en el navegador y aparecieron dos inconsistencias.
- **GMROI por producto** (page 84 + ep152) y **su modal** (ep156 + page_file 43):
  - La clase ahora es la de la matriz ABC x XYZ del último mes.
  - El GMROI de clase es ponderado (margen total ÷ inventario total), igual que el Tablero.
  - Se agregó el filtro "Sin clase".
  - Antes el modal decía "Promedio clase D 14,01" junto a "ABC-XYZ AY". Ahora, por ejemplo, muestra "GMROI clase A (almacén) 23,17 · 914 productos", que es idéntico al Tablero para NUBA 21.
- **Tablero:** con un periodo que termina antes del 1 abr se muestra "Más de 30 días sin stock", porque "más de 90" siempre daba 0. Cuando hay periodo, la tarjeta dice "Sin stock al <fecha>".
- **Respaldos:** ir.attachment 407266 y `odoo_webapp_backups/intel-tablero_20260928_1457UTC_pre_gmroi_clase_y_texto90/`.
- **Nuevo zip:** `odoo_addon/ati_stock_intelligence_completo_17.0.1.3.1.zip` (sha256 `fd3d84e5…0c77`). Sus 12 huellas son iguales a DEMO. DEMO no necesita reinstalarse.

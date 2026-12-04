const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, Header, Footer
} = require("docx");

// ---- paleta ----
const AZUL = "1F4E79";
const AZULCLARO = "D5E8F0";
const GRIS = "595959";
const CONTENT_W = 9360; // US Letter, márgenes 1"

const border = { style: BorderStyle.SINGLE, size: 1, color: "BFBFBF" };
const borders = { top: border, bottom: border, left: border, right: border };

// helper celda
function cell(opts) {
  const { text, w, fill, bold, color, align, children } = opts;
  return new TableCell({
    borders,
    width: { size: w, type: WidthType.DXA },
    shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: children || [
      new Paragraph({
        alignment: align || AlignmentType.LEFT,
        children: [new TextRun({ text: text || "", bold: !!bold, color: color || "000000", size: 20 })],
      }),
    ],
  });
}

// párrafo de cuerpo
function body(text, opts = {}) {
  return new Paragraph({
    spacing: { after: opts.after ?? 120, line: 276 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, size: 22, ...(opts.run || {}) })],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "vinetas", level: 0 },
    spacing: { after: 60, line: 264 },
    children: [new TextRun({ text, size: 22 })],
  });
}

function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
}

// línea de fórmula (monoespaciada, fondo gris claro)
function formula(expr, nota) {
  const runs = [new TextRun({ text: expr, font: "Consolas", size: 20, color: "1F3864" })];
  if (nota) runs.push(new TextRun({ text: "    " + nota, font: "Calibri", italics: true, size: 18, color: GRIS }));
  return new Paragraph({
    spacing: { before: 40, after: 40 },
    indent: { left: 240 },
    shading: { type: ShadingType.CLEAR, fill: "F2F2F2" },
    children: runs,
  });
}

// nota de definición de variable
function deftxt(text) {
  return new Paragraph({
    spacing: { after: 40 },
    indent: { left: 240 },
    children: [new TextRun({ text, size: 19, color: GRIS })],
  });
}

// chip de complejidad
function complejidad(nivel, justificacion) {
  const colores = { Alta: "C00000", "Media-Alta": "BF6000", Media: "BF8F00", Baja: "548235" };
  return new Paragraph({
    spacing: { before: 80, after: 160 },
    children: [
      new TextRun({ text: "Nivel de complejidad técnica:  ", bold: true, size: 22 }),
      new TextRun({ text: nivel, bold: true, size: 22, color: colores[nivel] || GRIS }),
      new TextRun({ text: "   —   " + justificacion, italics: true, size: 20, color: GRIS }),
    ],
  });
}

// ---- módulos ----
function moduloTitulo(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun(text)],
  });
}

const children = [];

// PORTADA
children.push(
  new Paragraph({
    spacing: { after: 0, before: 1200 },
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "STOCK PRO", bold: true, size: 56, color: AZUL })],
  }),
  new Paragraph({
    spacing: { after: 80 },
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Sistema de Gestión Inteligente de Inventario entre Sucursales", size: 26, color: GRIS })],
  }),
  new Paragraph({
    spacing: { after: 600 },
    alignment: AlignmentType.CENTER,
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: AZUL, space: 6 } },
    children: [new TextRun({ text: "", size: 2 })],
  }),
  new Paragraph({
    spacing: { after: 60 },
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Detalle de módulos funcionales y nivel de complejidad técnica", bold: true, size: 26 })],
  }),
  new Paragraph({
    spacing: { after: 600 },
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Documento de soporte para valoración por módulos", size: 22, italics: true, color: GRIS })],
  }),
  new Paragraph({
    spacing: { before: 1600 },
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Desarrollado por: José Gabriel Boyan Vaca", size: 22 })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Empresa: ATI", size: 22 })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Fecha: junio de 2026", size: 22, color: GRIS })],
  }),
  new Paragraph({ pageBreakBefore: true, children: [] }),
);

// INTRODUCCIÓN
children.push(
  moduloTitulo("1. Introducción"),
  body("El presente documento describe los módulos funcionales que componen el sistema Stock Pro y detalla el nivel de complejidad técnica de cada uno. Su objetivo es servir de base para la valoración del proyecto por módulos."),
  body("Stock Pro es una solución de gestión inteligente de inventario entre sucursales. El sistema se integra con Odoo (ERP de la empresa), extrae y procesa información de stock, ventas, movimientos y compras, y la presenta en un tablero de control que apoya la toma de decisiones de reposición y traspaso de mercadería entre sucursales y empresas del grupo."),
  body("A nivel técnico, el sistema está construido sobre tres capas: una capa de sincronización que extrae datos de Odoo vía JSON-RPC y los consolida en una caché local, un backend en Python (FastAPI) que procesa y expone esa información mediante una API, y un frontend en React/TypeScript que entrega la experiencia visual e interactiva al usuario. Los módulos descritos a continuación se apoyan en estas tres capas.", { after: 240 }),
);

// MÓDULO: Conexión e integración con Odoo
children.push(
  moduloTitulo("2. Conexión e integración con Odoo"),
  body("Es la base sobre la que funcionan todos los demás módulos. Se encarga de conectarse al ERP Odoo y de traer, de forma automática y periódica, toda la información que el sistema necesita, dejándola lista y consolidada para que el tablero responda al instante. Hoy procesa alrededor de 13.500 productos activos a través de todas las sucursales y empresas del grupo."),
  h2("Conexión y extracción de datos"),
  bullet("Establece y mantiene la conexión con Odoo mediante JSON-RPC (sesión autenticada), sin exponer nunca las credenciales al usuario final, con reintento y reautenticación automática si la sesión expira."),
  bullet("Descubre automáticamente toda la estructura: almacenes, ubicaciones internas (existencias, devoluciones, vencidos), ubicaciones de tránsito, tipos de operación y etiquetas de producto."),
  bullet("Extrae de Odoo: stock por sucursal, ventas, movimientos de mercadería, ingresos de punto de venta (POS), órdenes de compra pendientes, traspasos en tránsito y los puntos de reorden (mínimos/máximos) por almacén."),
  bullet("Realiza las consultas pesadas en paralelo (hasta 20 simultáneas) para sincronizar un volumen grande de datos en poco tiempo."),
  bullet("Calcula las ventas netas, restando las devoluciones del período, para que un reembolso no infle artificialmente la venta de un producto."),
  h2("Automatización y desempeño"),
  bullet("Sincroniza automáticamente cada 30 minutos, contando el intervalo después de que termina la sincronización anterior, con un control que evita que dos sincronizaciones se pisen."),
  bullet("Incluye un “vigilante” (watchdog) que reinicia el proceso si queda atascado más de 5 minutos."),
  bullet("Guarda los datos en una caché local comprimida (~18-20 MB) que se escribe de forma atómica, evitando que el tablero lea un archivo a medio actualizar."),
  bullet("Recuerda la hora de la próxima sincronización aunque se reinicie el servidor, para no disparar una sincronización innecesaria al arrancar."),
  bullet("Mantiene un histórico de ventas diarias de los últimos 120 días que se reconstruye solo en segundo plano, para responder consultas de rangos de fecha sin volver a golpear Odoo."),
  bullet("Maneja correctamente casos complejos del negocio, como los traspasos en tránsito (modelo de dos pasos vía ubicación intermedia) y el stock ubicado en devoluciones o vencidos."),
  bullet("Permite consultar en vivo el detalle de movimientos y ventas de cualquier producto cuando el usuario lo solicita."),
  complejidad("Alta", "Integración con un ERP externo, descubrimiento dinámico de la estructura, sincronización paralela de gran volumen, control de concurrencia, caché comprimida atómica y manejo de casos de inventario no triviales."),
);

// MÓDULO: Coberturas con análisis de abastecimiento
children.push(
  moduloTitulo("3. Coberturas con análisis de abastecimiento"),
  body("Este módulo convierte los datos crudos de inventario en información de decisión. Calcula, para cada producto y sucursal, cuántos días de venta cubre el stock disponible (cobertura), clasifica los productos según su rotación e importancia comercial, y ofrece un tablero completo con filtros, indicadores visuales y estadísticas para detectar quiebres y excesos de un vistazo."),
  h2("Cálculo de coberturas y clasificación"),
  bullet("Calcula la cobertura de stock (días de venta cubiertos) por producto y por sucursal, tomando como referencia ventanas de venta de 30, 90 o 180 días seleccionables por el usuario."),
  bullet("Permite además un rango de fechas personalizado, recalculando en vivo ventas, cobertura y clasificación directamente desde Odoo."),
  bullet("Clasifica los productos mediante análisis ABC (de mayor a menor rotación: AA, A, B, C, D, E) según la ventana elegida, con un umbral especial que asegura clasificar como AA a los productos de muy alta venta."),
  bullet("Calcula el ABC de forma consolidada por el grupo de sucursales que el usuario tenga seleccionado, no solo el ABC global de toda la empresa, para que la prioridad refleje el alcance que se está analizando."),
  bullet("Incluye una protección que neutraliza valores atípicos (outliers): si un producto domina más del 25% del grupo por un error de captura, lo ajusta para que no distorsione todo el ranking."),
  bullet("Integra los tiempos de entrega de cada proveedor (leadtimes) y el stock pendiente de llegar para evaluar el abastecimiento real, no solo el stock actual."),
  bullet("Distingue fases de urgencia: RESCATE para coberturas críticas (menos de 7 días) y NORMALIZACIÓN para el balanceo normal del inventario."),
  h2("Tablero, filtros y visualización"),
  bullet("Muestra el inventario consolidado o por sucursal individual, con la opción de agrupar por grupo de empresas (NUBA, ANDYS/YY, Expandia) y de mostrar u ocultar columnas de cada sala."),
  bullet("Ofrece filtros múltiples con buscador: por categoría, proveedor, origen (nacional/importado), clasificación ABC, etiqueta y rango de cobertura."),
  bullet("Incluye filtros de quiebre: solo deficitarios, con vencimiento pendiente, quiebre sin pedido y quiebre con pedido en tránsito."),
  bullet("Codifica con colores el estado de cada producto: cobertura crítica (rojo, menos de 7 días), alerta (naranja, 7-15 días) y saludable (verde), además del relleno por categoría ABC."),
  bullet("Marca con un ícono de camión los productos que tienen mercadería en tránsito y muestra el detalle al pasar el mouse."),
  bullet("Presenta tarjetas de estadísticas: total de ítems, stock total, ventas del período, cobertura promedio y productos sin stock."),
  bullet("Permite abrir el desglose de stock y de ventas por sala con un clic, y muestra el precio de venta específico de cada sucursal según su lista de precios."),
  bullet("Incluye un panel de análisis ABC con gráfico de Pareto y distribución de productos por categoría, además de modo claro/oscuro."),
  h2("Fórmulas utilizadas"),
  body("Cobertura de stock (días que el stock alcanza a cubrir):", { after: 40 }),
  formula("venta_diaria = ventas_de_la_ventana / días_de_la_ventana", "ventana = 30, 90 o 180 días"),
  formula("cobertura (días) = stock_disponible / venta_diaria"),
  deftxt("Si la venta diaria es 0, el producto se trata como “sin ventas” (cobertura no aplicable)."),
  body("Clasificación ABC por método de Pareto (% acumulado de la venta):", { after: 40 }),
  deftxt("Se ordenan los productos de mayor a menor venta dentro del alcance elegido y se acumula su participación:"),
  formula("% acumulado = (venta_acumulada / venta_total) × 100"),
  formula("≤20% → AA   ≤40% → A   ≤60% → B   ≤80% → C   ≤90% → D   >90% → E"),
  deftxt("Una protección adicional neutraliza valores atípicos (outliers) para que un pico aislado no distorsione el ranking."),
  complejidad("Alta", "Lógica de negocio densa: cálculo de coberturas, clasificación ABC dinámica por ventana, manejo de outliers e integración de tiempos de entrega y stock en tránsito."),
);

// MÓDULO: Análisis de Compras
children.push(
  moduloTitulo("4. Análisis de Compras"),
  body("Es el módulo orientado a la decisión de compra a proveedores. Toma la información de coberturas y abastecimiento y la transforma en una propuesta concreta de qué comprar, cuánto, a qué proveedor y a qué precio, lista para exportarse y trabajarse fuera del sistema. Funciona a través de un asistente de dos pasos y se apoya en una lógica de proveedores y precios bastante elaborada."),
  h2("Generación de la sugerencia de compra"),
  bullet("Asistente de dos pasos: primero el usuario elige el rango de fechas, las sucursales, las categorías y los proveedores a considerar; luego define la cobertura objetivo en días para cada categoría ABC. El sistema muestra en vivo cuántas líneas se van a exportar."),
  bullet("Genera sugerencias de compra por producto y sucursal combinando stock actual, ventas reales consultadas en vivo, cobertura objetivo, órdenes de compra ya existentes y tiempos de entrega del proveedor."),
  bullet("Redondea la cantidad sugerida al empaque de compra del proveedor (unidades por caja), para que el pedido sea operativamente realizable."),
  bullet("Incluye productos con stock mínimo de proveedor aunque no tengan venta reciente, para no dejar fuera artículos que deben mantenerse en lista."),
  h2("Lógica de proveedor y precios"),
  bullet("Elige el mejor proveedor de cada producto con una jerarquía de prioridades, penalizando proveedores internos del grupo y la tienda propia para no asignar la compra a un proveedor equivocado cuando existe un mayorista real."),
  bullet("Trae el historial de precios (precio actual y anterior, con su fecha de cambio) a nivel de producto, de plantilla y de proveedor específico."),
  bullet("Determina el precio de venta de cada producto según la sucursal, interpretando las listas de precios de Odoo (Tarifa Pública, Prado, Nuba, Expandia, Yam Yam, etc.)."),
  h2("Integración con traspasos y control administrativo"),
  bullet("Aplica la regla de “traspaso primero, compra después”: antes de sugerir una compra, asigna de forma coordinada los traspasos posibles entre sucursales y compra solo el faltante residual, evitando comprar de más."),
  bullet("Nunca sugiere pedido y traspaso a la vez para el mismo producto en la misma sala: si la sala recibe un traspaso, el pedido de compra queda en cero."),
  bullet("Marca con resaltado amarillo los movimientos que cruzan entre empresas del grupo (ATI, Adaptia, Expandia) para facilitar el control administrativo."),
  bullet("Produce una exportación avanzada a Excel con la información enriquecida con datos de Odoo (incluyendo el comprador responsable de cada línea) y adapta columnas y datos según el perfil del usuario."),
  bullet("Incluye además un panel de órdenes de compra que lista las líneas de los últimos períodos con su estado, cantidad recibida, cantidad facturada, proveedor y comprador, con filtros, ordenamiento y búsqueda."),
  h2("Fórmulas utilizadas"),
  body("Stock efectivo (descuenta lo que ya viene en camino para no comprar de más):", { after: 40 }),
  formula("stock_efectivo = stock + traspaso_sugerido + OC_pendiente + tránsito"),
  formula("cobertura_actual = stock_efectivo / venta_diaria"),
  body("Necesidad de compra (solo si la cobertura está por debajo del objetivo, con 5 días de tolerancia):", { after: 40 }),
  formula("necesidad = máx(0, (cob_objetivo − cobertura_actual − 5) × venta_diaria)"),
  formula("sugerido = techo(necesidad / unidad_empaque) × unidad_empaque", "redondeo al empaque de compra"),
  deftxt("cob_objetivo = días de cobertura definidos para cada categoría ABC (configurable por el usuario)."),
  deftxt("Regla de negocio: si la sala ya recibe un traspaso sugerido para ese producto, el pedido de compra se fija en 0 (se resuelve por traspaso, nunca compra + traspaso a la vez)."),
  complejidad("Alta", "Reúne múltiples fuentes (stock, ventas, OC, leadtimes, compradores), aplica reglas de negocio para evitar compras duplicadas y produce una exportación Excel formateada y condicionada por rol."),
);

// MÓDULO: Análisis de Traspasos
children.push(
  moduloTitulo("5. Análisis de Traspasos"),
  body("Este es uno de los módulos de mayor valor del sistema. En lugar de comprar mercadería nueva, identifica oportunidades de mover stock entre sucursales que ya lo tienen en exceso hacia sucursales que lo necesitan, optimizando el inventario del grupo antes de gastar en compras. Incorpora reglas de negocio reales del grupo y un sistema de prioridades para decidir qué traspasos valen la pena."),
  h2("Detección de donantes y receptores"),
  bullet("Detecta automáticamente, para cada producto, qué sucursales tienen excedente (donantes) y cuáles tienen faltante (receptoras)."),
  bullet("Determina el donante óptimo (mayor excedente; si una sucursal no vende el producto, cede todo su stock) y ordena las sucursales receptoras según su nivel de venta."),
  bullet("Calcula la cantidad a traspasar respetando una cobertura objetivo en el destino y un piso mínimo de protección en el donante, evitando dejar desabastecida a la sucursal que cede."),
  bullet("Clasifica los movimientos pequeños como micro-traspasos (de baja prioridad, para “llenar el camión”) y separa los traspasos prioritarios de las simples oportunidades."),
  h2("Reglas de negocio del grupo"),
  bullet("Solo propone traspasos dentro de la misma ciudad (La Paz, Cochabamba, Santa Cruz) y entre sucursales de la misma empresa, con la excepción de los almacenes centrales, que pueden surtir a cualquier empresa de su ciudad."),
  bullet("Respeta el procedimiento jerárquico de reposición del grupo (orden definido de sucursales que surten a otras)."),
  bullet("Aplica reglas especiales por tipo de producto, por ejemplo limitar la leche de alta rotación a pocos días de cobertura por su volumen."),
  bullet("Asigna prioridad a cada traspaso con un puntaje que combina la urgencia (cuán baja está la cobertura), la importancia comercial (ABC), el nivel de ventas del destino, su participación en la venta total del producto y la mercadería ya pendiente."),
  bullet("Levanta alertas de “falla en regla” cuando una sala queda sin stock teniendo punto de reorden configurado y sin pedido ni traspaso en camino, señalando una falta de automatización a corregir."),
  h2("Tránsito, consolidación y exportación"),
  bullet("Reconstruye los traspasos en tránsito (modelo de dos pasos) e identifica el origen real de cada movimiento, mostrándolos en el tablero (desde, hacia, cantidad)."),
  bullet("Ofrece una vista de análisis de traspasos con la jerarquía de salas agrupadas, filtros por estado, ordenamiento y tarjetas de conteo por estado."),
  bullet("Permite confirmar traspasos de forma manual, editando la cantidad sugerida, con una pantalla de resumen antes de registrar; además muestra los traspasos en camino y el historial."),
  bullet("Muestra el impacto del traspaso en la cobertura tanto del origen como del destino (cobertura antes y después del movimiento)."),
  bullet("Consolida los traspasos en una segunda hoja dentro de la misma exportación de Análisis de Compras, uniendo en un solo flujo las necesidades de reposición por compra y los movimientos de stock entre sucursales."),
  bullet("Marca de forma automática los traspasos que cruzan entre empresas del grupo, distinguiéndolos del movimiento interno."),
  h2("Fórmulas utilizadas"),
  body("Necesidad en la sucursal receptora (destino):", { after: 40 }),
  formula("necesidad = techo( máx(0, venta_diaria_dest × cob_objetivo", ""),
  formula("                       − stock_destino − pendiente_destino) )"),
  body("Protección de la sucursal donante (origen) — nunca se la deja desabastecida:", { after: 40 }),
  formula("stock_a_reservar = venta_diaria_origen × días_de_protección"),
  formula("disponible_origen = máx(0, stock_origen − stock_a_reservar)"),
  body("Cantidad final a traspasar:", { after: 40 }),
  formula("cantidad = mín( necesidad, piso(disponible_origen) )"),
  body("Puntaje de prioridad del traspaso (define el orden de atención):", { after: 40 }),
  formula("score = participación + urgencia + ABC + ventas + pendientes"),
  formula("urgencia = (1 − cobertura_actual / cob_objetivo) × 40", "más urgente = menos cobertura"),
  formula("participación = (ventas_destino / ventas_totales) × 20"),
  deftxt("Reglas: el donante es la sala con mayor excedente (si no vende el producto, cede todo); las receptoras se atienden de mayor a menor venta; los días de protección y la cobertura objetivo dependen de la categoría ABC."),
  complejidad("Alta", "Algoritmo de optimización donante/receptor con varias reglas de negocio, coberturas objetivo por destino, consolidación con el flujo de compras y detección de cruces entre empresas."),
);

// MÓDULO: Puesta en marcha
children.push(
  moduloTitulo("6. Puesta en marcha, pruebas y ajustes finales"),
  body("Comprende todo el trabajo necesario para que el sistema pase de “funciona en pruebas” a “se usa en el día a día” de forma confiable."),
  h2("Qué hace"),
  bullet("Configuración del entorno de producción (servidor, servicio en ejecución permanente, proxy de acceso y administración de procesos)."),
  bullet("Pruebas con datos reales, validación de los cálculos de cobertura, compras y traspasos contra los criterios del negocio."),
  bullet("Corrección de errores detectados durante el uso y ajuste fino de las reglas según el comportamiento real del inventario."),
  bullet("Estabilización del sistema: control de rendimiento, manejo de sesiones de usuario y aseguramiento de que la sincronización corra de forma continua."),
  complejidad("Media", "No agrega lógica nueva, pero exige despliegue, validación contra el negocio y depuración iterativa hasta lograr operación estable."),
);

// RESUMEN (tabla)
children.push(
  new Paragraph({ pageBreakBefore: true, children: [] }),
  moduloTitulo("7. Resumen de módulos"),
  body("La siguiente tabla resume los módulos funcionales entregados y su nivel de complejidad técnica. La columna de valoración se deja en blanco para que sea completada por el responsable.", { after: 200 }),
);

const colW = [3000, 4360, 2000];
function headRow() {
  return new TableRow({
    tableHeader: true,
    children: [
      cell({ text: "Módulo funcional", w: colW[0], fill: AZUL, bold: true, color: "FFFFFF" }),
      cell({ text: "Foco principal", w: colW[1], fill: AZUL, bold: true, color: "FFFFFF" }),
      cell({ text: "Complejidad", w: colW[2], fill: AZUL, bold: true, color: "FFFFFF", align: AlignmentType.CENTER }),
    ],
  });
}
const filas = [
  ["Conexión e integración con Odoo", "Base de datos en vivo: extracción y sincronización automática desde el ERP", "Alta"],
  ["Coberturas con análisis de abastecimiento", "Coberturas, clasificación ABC y sugerencias de reposición", "Alta"],
  ["Análisis de Compras", "Sugerencias de compra y exportación Excel enriquecida", "Alta"],
  ["Análisis de Traspasos", "Optimización de stock entre sucursales y empresas del grupo", "Alta"],
  ["Puesta en marcha, pruebas y ajustes", "Despliegue, validación y estabilización en producción", "Media"],
];
const compColor = { Alta: "C00000", Media: "BF8F00", Baja: "548235" };
const dataRows = filas.map((f, i) =>
  new TableRow({
    children: [
      cell({ text: f[0], w: colW[0], bold: true, fill: i % 2 ? "F2F7FB" : "FFFFFF" }),
      cell({ text: f[1], w: colW[1], fill: i % 2 ? "F2F7FB" : "FFFFFF" }),
      cell({ w: colW[2], fill: i % 2 ? "F2F7FB" : "FFFFFF", children: [
        new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: f[2], bold: true, size: 20, color: compColor[f[2]] })] }),
      ] }),
    ],
  })
);

children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: colW,
    rows: [headRow(), ...dataRows],
  }),
  new Paragraph({ spacing: { before: 200 }, children: [
    new TextRun({ text: "Nota: ", bold: true, size: 20 }),
    new TextRun({ text: "el sistema se desarrolló dentro del entorno laboral utilizando herramientas de la empresa; este documento no constituye una cotización externa, sino el detalle técnico de los módulos entregados como soporte para una valoración interna.", italics: true, size: 20, color: GRIS }),
  ] }),
);

// VALORACIÓN tabla en blanco
children.push(
  new Paragraph({ spacing: { before: 360, after: 160 }, children: [new TextRun({ text: "Espacio para valoración", bold: true, size: 24, color: AZUL })] }),
);
const vcolW = [6360, 3000];
const vhead = new TableRow({ tableHeader: true, children: [
  cell({ text: "Módulo funcional", w: vcolW[0], fill: AZUL, bold: true, color: "FFFFFF" }),
  cell({ text: "Valor asignado", w: vcolW[1], fill: AZUL, bold: true, color: "FFFFFF", align: AlignmentType.CENTER }),
]});
const vrows = filas.map((f, i) => new TableRow({ children: [
  cell({ text: f[0], w: vcolW[0], fill: i % 2 ? "F2F7FB" : "FFFFFF" }),
  cell({ text: "", w: vcolW[1], fill: i % 2 ? "F2F7FB" : "FFFFFF" }),
]}));
const vtotal = new TableRow({ children: [
  cell({ w: vcolW[0], fill: AZULCLARO, children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "TOTAL", bold: true, size: 22 })] })] }),
  cell({ text: "", w: vcolW[1], fill: AZULCLARO }),
]});
children.push(new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: vcolW, rows: [vhead, ...vrows, vtotal] }));

// ---- documento ----
const doc = new Document({
  styles: {
    default: { document: { run: { font: "Calibri", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, color: AZUL, font: "Calibri" },
        paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: AZULCLARO, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 23, bold: true, color: GRIS, font: "Calibri" },
        paragraph: { spacing: { before: 160, after: 80 }, outlineLevel: 1 } },
    ],
  },
  numbering: {
    config: [
      { reference: "vinetas", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 600, hanging: 280 } } } },
      ] },
    ],
  },
  sections: [{
    properties: { page: {
      size: { width: 12240, height: 15840 },
      margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    } },
    footers: { default: new Footer({ children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: "Stock Pro — Detalle de módulos funcionales     |     Página ", size: 16, color: GRIS }),
        new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GRIS }),
      ],
    })] }) },
    children,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("StockPro_Modulos_Funcionales.docx", buf);
  console.log("OK escrito");
});

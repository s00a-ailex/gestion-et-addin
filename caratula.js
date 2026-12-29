// caratula.js — Carátula de control documental en el Word (complemento 2.0).
//
// Se escribe cuando el documento pasa a «Publicado»: primero se acepta el control de cambios y después se crea (o
// actualiza) la carátula, antes de que ATCore genere el PDF (ATCore espera «publicacion.espera_segundos»).
// Los datos vienen del contexto de ATCore (contexto.caratula); este archivo no llama a la API.
//
// El pintado (crear / actualizar tablas) es el mismo de la versión 1.x, probado en Word en línea.

'use strict';

const TAG_RAIZ = "gp.caratula";

// Identificadores textuales de las tablas dinámicas (primera celda)
const HEADER_ELAB = "Elaborado por:";
const HEADER_REV = "Revisado por:";
const HEADER_HIST = "Aprobado por:";

let _caratulaPromise = null;

/**
 * Convierte el string CSV ("juan@bf.cl, maria@bf.cl, Riesgo")
 * en un array limpio de strings.
 * - Trimea espacios
 * - Filtra vacíos
 */
function parsearCSV(valor) {
  if (!valor || typeof valor !== 'string') return [];
  return valor.split(',').map(s => s.trim()).filter(Boolean);
}
 
/**
 * Toma una lista de nombres crudos y los convierte en filas
 * con shape {nombre, gerencia, area, cargo}.
 *
 * NOTA: por ahora solo poblamos 'nombre'. Los otros campos
 * quedan vacíos hasta que tengamos el resolver de email→persona.
 */
function expandirParticipantes(listaNombres) {
  return listaNombres.map(nombre => ({
    nombre: nombre,
    gerencia: "",
    area: "",
    cargo: ""
  }));
}

/** Datos de la carátula desde el contexto de ATCore (mismo formato que doc/metadata de la v1). */
function datosCaratula(c) {
  const md = (c && c.caratula) || {};
  return {
    titulo:   md.titulo  || md.title || (c && c.documento && c.documento.titulo) || "Documento",
    codigo:   md.codigo  || md.code  || (c && c.documento && c.documento.codigo) || "",
    version:  String(md.version || "1"),
    gerencia: md.gerencia || "",
    fecha:    new Date().toLocaleDateString('es-CL'),
    aprobador: md.aprobador || "Compliance",
    detalleVersion: md.detalleVersion || "Actualización de versión",
    duenos: expandirParticipantes(parsearCSV(md.colDuenos || "")),
    aprobadores: expandirParticipantes(parsearCSV(md.colAprobadores || ""))
  };
}

/** Acepta todos los cambios marcados (WordApi 1.6). Si Word no lo permite, sigue sin error. */
async function aceptarControlDeCambios() {
  try {
    if (Office.context.requirements.isSetSupported('WordApi', '1.6')) {
      await Word.run(async (context) => {
        context.document.body.getTrackedChanges().acceptAll();
        await context.sync();
      });
    }
  } catch (e) {
    console.warn('[Carátula] No se pudo aceptar el control de cambios:', e);
  }
}

/** Punto de entrada: una sola ejecución a la vez. */
function escribirCaratula(contexto) {
  if (_caratulaPromise) return _caratulaPromise;
  _caratulaPromise = (async () => {
    await aceptarControlDeCambios();
    return await _ejecutarCaratula(datosCaratula(contexto));
  })().finally(() => { _caratulaPromise = null; });
  return _caratulaPromise;
}

async function escribirBajaEnDocumento() {
  await Word.run(async (context) => {
    // 1. Obtenemos el cuerpo del documento
    const body = context.document.body;
    
    // 2. Insertamos un párrafo destacado al inicio absoluto ('Start')
    const parrafo = body.insertParagraph('⚠️ DOCUMENTO DADO DE BAJA DEFINITIVAMENTE POR EL EQUIPO DE COMPLIANCE', 'Start');
    
    // 3. Le aplicamos el formato con el estilo de alerta (Rojo oscuro)
    parrafo.font.name = 'Segoe UI';
    parrafo.font.size = 13;
    parrafo.font.bold = true;
    parrafo.font.color = '#7f1d1d'; // Rojo corporativo de baja
    parrafo.spacingBefore = 10;
    parrafo.spacingAfter = 10;
    
    // 4. Añadimos una línea divisoria gris justo debajo para separar el aviso del texto original
    const linea = parrafo.insertParagraph('────────────────────────────────────────────────────────', 'After');
    linea.font.color = '#cbd5e1';
    linea.spacingAfter = 15;

    // 5. Sincronizamos con Word para aplicar los cambios en caliente
    await context.sync();
    console.log('[Word API] Alerta de baja inyectada en el documento de Word.');
  });
}

// ══════════════════════════════════════════════════════════════
// CAPA 3: DECISIÓN CREATE vs UPDATE
// ══════════════════════════════════════════════════════════════
 
async function _ejecutarCaratula(datos) {
  await Word.run(async (context) => {
    const ccRaiz = context.document.contentControls.getByTag(TAG_RAIZ);
    ccRaiz.load("items/id");
    await context.sync();
 
    const existe = ccRaiz.items.length > 0;
    console.log(`[Caratula] Modo: ${existe ? 'UPDATE' : 'CREATE'} | Dueños: ${datos.duenos.length} | Aprobadores: ${datos.aprobadores.length}`);
 
    if (existe) {
      await _actualizarCaratula(context, datos);
    } else {
      await _crearCaratula(context, datos);
    }
    await context.sync();
    console.log(`[Word API] Carátula ${existe ? 'actualizada' : 'creada'}.`);
  });
}

// ══════════════════════════════════════════════════════════════
// LOCALIZAR TABLAS POR HEADER (primera celda)
// Es el mecanismo de "ID" para tablas dinámicas en Word Web.
// ══════════════════════════════════════════════════════════════
 
async function _localizarTablaPorHeader(context, textoHeader) {
  const body = context.document.body;
  const tables = body.tables;
  tables.load("items");
  await context.sync();
 
  // Cargar el texto de la primera celda de cada tabla
  const primerasCeldas = [];
  for (const tabla of tables.items) {
    const fila = tabla.rows.getFirst();
    const celda = fila.cells.getFirstOrNullObject();
    celda.body.load("text");
    primerasCeldas.push({ tabla, celda });
  }
  await context.sync();
 
  // Match por texto (trim para tolerar espacios)
  const buscar = textoHeader.trim();
  for (const { tabla, celda } of primerasCeldas) {
    if (celda.isNullObject) continue;
    if ((celda.body.text || "").trim() === buscar) {
      return tabla;
    }
  }
  return null;
}
 


// ══════════════════════════════════════════════════════════════
// MODO UPDATE — refresca valores fijos, agrega fila al historial,
//                recrea tablas de participantes
// ══════════════════════════════════════════════════════════════
 
async function _actualizarCaratula(context, d) {
  // ─── 1) Actualizar campos fijos por tag (CCs en celdas) ───
  const updates = {
    "gp.header.titulo":   d.titulo,
    "gp.header.codigo":   "Código: " + d.codigo,
    "gp.header.version":  "Versión: " + d.version,
    "gp.header.fecha":    "Fecha de publicación:\n" + d.fecha,
    "gp.header.gerencia": "Gerencia Responsable:\n" + d.gerencia,
    "gp.id.codigo":       d.codigo,
    "gp.id.version":      d.version,
    "gp.id.gerencia":     d.gerencia,
    "gp.id.fecha":        d.fecha
  };
 
  const ccsPorTag = {};
  for (const tag of Object.keys(updates)) {
    ccsPorTag[tag] = context.document.contentControls.getByTag(tag);
    ccsPorTag[tag].load("items");
  }
  await context.sync();
 
  for (const [tag, valor] of Object.entries(updates)) {
    const items = ccsPorTag[tag].items;
    if (items.length > 0) {
      items[0].insertText(valor, "Replace");
    }
  }
 
  // ─── 2) HISTORIAL: agregar fila nueva al final ───
  const tablaHist = await _localizarTablaPorHeader(context, HEADER_HIST);
  if (tablaHist) {
    tablaHist.addRows("End", 1, [[
      d.aprobador, d.gerencia, d.version, d.fecha, d.detalleVersion
    ]]);
    await context.sync();
    // Estilo de la fila nueva (la última)
    const rows = tablaHist.rows;
    rows.load("items");
    await context.sync();
    const filaNueva = rows.items[rows.items.length - 1];
    await _estilarFilaDatos(context, filaNueva, { ultimaItalica: true });
  } else {
    console.warn('[Caratula] No se encontró tabla de historial.');
  }
 
  // ─── 3) Sincronizar ELABORADO POR ───
  const tablaElab = await _localizarTablaPorHeader(context, HEADER_ELAB);
  if (tablaElab) {
    await _sincronizarFilasTabla(context, tablaElab, "Elaborado por:", d.duenos);
  } else {
    console.warn('[Caratula] No se encontró tabla "Elaborado por:".');
  }

  // ─── 4) Sincronizar REVISADO POR ───
  const tablaRev = await _localizarTablaPorHeader(context, HEADER_REV);
  if (tablaRev) {
    await _sincronizarFilasTabla(context, tablaRev, "Revisado por:", d.aprobadores);
  } else {
    console.warn('[Caratula] No se encontró tabla "Revisado por:".');
  }
}
 
/**
 * Sincroniza las filas de una tabla con la nueva lista de participantes.
 * En lugar de borrar la tabla completa (que falla en Word Online dentro
 * de un CC), opera fila por fila:
 *   - Si necesita más filas → addRows("End", N)
 *   - Si necesita menos → row.delete() de las sobrantes
 *   - Reescribe el contenido de las filas de datos existentes
 *
 * Estructura asumida de la tabla:
 *   Fila 0: header con [etiqueta, "Gerencia", "Área", "Cargo"]
 *   Filas 1..N: datos de cada participante
 */
async function _sincronizarFilasTabla(context, tabla, etiqueta, participantes) {
  const filas = participantes.length > 0
    ? participantes.map(p => [p.nombre, p.gerencia, p.area, p.cargo])
    : [["(sin asignados)", "", "", ""]];
 
  const filasDeseadas = filas.length;
 
  // Cargar filas actuales
  const rows = tabla.rows;
  rows.load("items");
  await context.sync();
 
  const filasActualesDatos = rows.items.length - 1;  // descontamos el header
  const diferencia = filasDeseadas - filasActualesDatos;
 
  // ─── Caso 1: agregar filas faltantes ───
  if (diferencia > 0) {
    const nuevasFilasData = filas.slice(filasActualesDatos);
    tabla.addRows("End", diferencia, nuevasFilasData);
    await context.sync();
    rows.load("items");
    await context.sync();
  }
  // ─── Caso 2: eliminar filas sobrantes ───
  else if (diferencia < 0) {
    const aBorrar = Math.abs(diferencia);
    for (let i = 0; i < aBorrar; i++) {
      const ultimaFila = rows.items[rows.items.length - 1 - i];
      ultimaFila.delete();
    }
    await context.sync();
    rows.load("items");
    await context.sync();
  }
 
  // ─── Reescribir contenido de las filas de datos ───
  // (se hace siempre, para refrescar nombres aunque la cantidad no cambie)
  for (let i = 0; i < filasDeseadas; i++) {
    const fila = rows.items[i + 1];  // +1 para saltar header
    const cells = fila.cells;
    cells.load("items");
    await context.sync();
    for (let j = 0; j < cells.items.length && j < 4; j++) {
      cells.items[j].body.insertText(filas[i][j] || "", "Replace");
    }
  }
 
  // Reaplicar estilos (por si las filas nuevas no los heredaron)
  await _aplicarFuenteTabla(context, tabla, 10);
  await _pintarHeaderRow(context, tabla.rows.getFirst());
}
 
 
// ══════════════════════════════════════════════════════════════
// MODO CREATE — inserta toda la carátula desde cero
// ══════════════════════════════════════════════════════════════

async function _crearCaratula(context, d) {
  const body = context.document.body;
  const VERDE_CLARO = "#E8F5EE";
  const VERDE = "#00843D";
  const TEXTO = "#1F2937";
 
  // Helper: envuelve celda en CC con tag
  const envolver = async (cell, tag, valor) => {
    const cc = cell.body.insertContentControl();
    cc.tag = tag;
    cc.title = tag;
    cc.appearance = "Hidden";
    cc.cannotEdit = false;
    // NO usamos cannotDelete porque puede fallar en Word Web
    cc.insertText(valor, "Replace");
    return cc;
  };
 
  // ─── 1) HEADER SUPERIOR ───
  const headerData = [
    ["BANCO FALABELLA", d.titulo, "Código: " + d.codigo],
    [
      "Versión: " + d.version + "\nDocumento Interno",
      "Gerencia Responsable:\n" + d.gerencia,
      "Fecha de publicación:\n" + d.fecha
    ]
  ];
  const tablaHeader = body.insertTable(2, 3, "Start", headerData);
  await context.sync();
  await _aplicarFuenteTabla(context, tablaHeader, 9);
 
  const filaH0 = tablaHeader.rows.getFirst();
  filaH0.shadingColor = VERDE_CLARO;
  const cellsH0 = filaH0.cells;
  cellsH0.load("items");
  await context.sync();
  cellsH0.items.forEach((cell, i) => {
    cell.body.font.color = VERDE;
    cell.body.font.bold = true;
    cell.body.font.size = i === 1 ? 13 : 10;
    if (i === 1) cell.horizontalAlignment = "Centered";
  });
 
  await envolver(cellsH0.items[1], "gp.header.titulo", d.titulo);
  await envolver(cellsH0.items[2], "gp.header.codigo", "Código: " + d.codigo);
 
  const filaH1 = filaH0.getNext();
  const cellsH1 = filaH1.cells;
  cellsH1.load("items");
  await context.sync();
  if (cellsH1.items[1]) cellsH1.items[1].horizontalAlignment = "Centered";
  await envolver(cellsH1.items[0], "gp.header.version", "Versión: " + d.version);
  await envolver(cellsH1.items[1], "gp.header.gerencia", "Gerencia Responsable:\n" + d.gerencia);
  await envolver(cellsH1.items[2], "gp.header.fecha", "Fecha de publicación:\n" + d.fecha);
 
  // ─── 2) TÍTULOS ───
  const t1 = tablaHeader.insertParagraph("1. DESCRIPCIÓN GENERAL DEL DOCUMENTO", "After");
  t1.font.name = "Segoe UI";
  t1.font.size = 14;
  t1.font.bold = true;
  t1.font.color = TEXTO;
  t1.spaceBefore = 24;
  t1.spaceAfter = 8;
 
  const t11 = t1.insertParagraph("1.1 Control del Documento", "After");
  t11.font.name = "Segoe UI";
  t11.font.size = 11;
  t11.font.bold = true;
  t11.font.color = TEXTO;
  t11.spaceBefore = 12;
  t11.spaceAfter = 6;
 
  // ─── 3) FICHA DE IDENTIFICACIÓN ───
  const identificacionData = [
    ["Ficha de Identificación del Documento", ""],
    ["Código", d.codigo],
    ["Versión", d.version],
    ["Gerencia Responsable", d.gerencia],
    ["Fecha de Publicación", d.fecha]
  ];
  const tablaId = t11.insertTable(5, 2, "After", identificacionData);
  await context.sync();
  await _aplicarFuenteTabla(context, tablaId, 10);
  await _pintarHeaderRow(context, tablaId.rows.getFirst());
 
  const rowsId = tablaId.rows;
  rowsId.load("items");
  await context.sync();
 
  const cellsArrId = [];
  for (let i = 1; i < rowsId.items.length; i++) {
    const cells = rowsId.items[i].cells;
    cells.load("items");
    cellsArrId.push(cells);
  }
  await context.sync();
 
  const tagsId = ["gp.id.codigo", "gp.id.version", "gp.id.gerencia", "gp.id.fecha"];
  const valoresId = [d.codigo, d.version, d.gerencia, d.fecha];
 
  for (let i = 0; i < cellsArrId.length; i++) {
    const cells = cellsArrId[i].items;
    cells[0].shadingColor = VERDE_CLARO;
    cells[0].body.font.bold = true;
    cells[0].body.font.color = VERDE;
    await envolver(cells[1], tagsId[i], valoresId[i]);
  }
 
  // ─── 4) HISTORIAL DE VERSIONES ───
  const histTitulo = tablaId.insertParagraph("Historial de Versiones", "After");
  histTitulo.font.name = "Segoe UI";
  histTitulo.font.size = 11;
  histTitulo.font.bold = true;
  histTitulo.font.color = TEXTO;
  histTitulo.spaceBefore = 16;
  histTitulo.spaceAfter = 6;
 
  const historialData = [
    ["Aprobado por:", "Gerencia", "Versión modificada", "Fecha", "Detalle de actualización"],
    [d.aprobador, d.gerencia, d.version, d.fecha, d.detalleVersion]
  ];
  const tablaHist = histTitulo.insertTable(2, 5, "After", historialData);
  await context.sync();
  await _aplicarFuenteTabla(context, tablaHist, 10);
  await _pintarHeaderRow(context, tablaHist.rows.getFirst());
 
  const filaHistDatos = tablaHist.rows.getFirst().getNext();
  await _estilarFilaDatos(context, filaHistDatos, { ultimaItalica: true });
 
  // ─── 5) TÍTULO 1.2 ───
  const t12 = tablaHist.insertParagraph("1.2 Autores y revisores del documento (versión actual)", "After");
  t12.font.name = "Segoe UI";
  t12.font.size = 11;
  t12.font.bold = true;
  t12.font.color = TEXTO;
  t12.spaceBefore = 16;
  t12.spaceAfter = 6;
 
  // ─── 6) ELABORADO POR (Dueños) ───
  const duenosFilas = d.duenos.length > 0
    ? d.duenos.map(p => [p.nombre, p.gerencia, p.area, p.cargo])
    : [["(sin asignados)", "", "", ""]];
  const elabData = [
    ["Elaborado por:", "Gerencia", "Área", "Cargo"],
    ...duenosFilas
  ];
  const tablaElab = t12.insertTable(elabData.length, 4, "After", elabData);
  await context.sync();
  await _aplicarFuenteTabla(context, tablaElab, 10);
  await _pintarHeaderRow(context, tablaElab.rows.getFirst());
 
  // ─── 7) REVISADO POR (Aprobadores) ───
  const aprobFilas = d.aprobadores.length > 0
    ? d.aprobadores.map(p => [p.nombre, p.gerencia, p.area, p.cargo])
    : [["(sin asignados)", "", "", ""]];
  const revData = [
    ["Revisado por:", "Gerencia", "Área", "Cargo"],
    ...aprobFilas
  ];
  const pSepar = tablaElab.insertParagraph("", "After");
  pSepar.spaceAfter = 4;
  const tablaRev = pSepar.insertTable(revData.length, 4, "After", revData);
  await context.sync();
  await _aplicarFuenteTabla(context, tablaRev, 10);
  await _pintarHeaderRow(context, tablaRev.rows.getFirst());
 
  // ─── 8) SALTO DE PÁGINA ───
  const pCierre = tablaRev.insertParagraph("", "After");
  pCierre.insertBreak(Word.BreakType.page, "After");
 
  // ─── 9) CC RAÍZ que envuelve TODA la carátula ───
  // Es lo único que envolvemos a nivel de "tabla múltiple", y lo
  // hacemos solo una vez (en CREATE), nunca lo recreamos.
  const rangoCaratula = tablaHeader.getRange().expandTo(pCierre.getRange());
  const ccRaiz = rangoCaratula.insertContentControl();
  ccRaiz.tag = TAG_RAIZ;
  ccRaiz.title = "Carátula GP";
  ccRaiz.appearance = "Hidden";
}

// ══════════════════════════════════════════════════════════════
// HELPERS DE ESTILO (compartidos entre CREATE y UPDATE)
// ══════════════════════════════════════════════════════════════
 
async function _aplicarFuenteTabla(context, table, sizeBase) {
  const TEXTO = "#1F2937";
  const tamano = sizeBase || 10;
  const rows = table.rows;
  rows.load("items");
  await context.sync();
  for (const row of rows.items) {
    const cells = row.cells;
    cells.load("items");
    await context.sync();
    cells.items.forEach(cell => {
      cell.body.font.name = "Segoe UI";
      cell.body.font.size = tamano;
      cell.body.font.color = TEXTO;
    });
  }
}
 
async function _pintarHeaderRow(context, row) {
  const VERDE = "#00843D";
  row.shadingColor = VERDE;
  const cells = row.cells;
  cells.load("items");
  await context.sync();
  cells.items.forEach(cell => {
    cell.body.font.name = "Segoe UI";
    cell.body.font.size = 10;
    cell.body.font.color = "#FFFFFF";
    cell.body.font.bold = true;
  });
}
 
async function _estilarFilaDatos(context, row, opts) {
  const VERDE = "#00843D";
  const TEXTO = "#1F2937";
  const cells = row.cells;
  cells.load("items");
  await context.sync();
  cells.items.forEach((cell, i) => {
    cell.body.font.name = "Segoe UI";
    cell.body.font.size = 10;
    cell.body.font.color = TEXTO;
    if (opts && opts.ultimaItalica && i === cells.items.length - 1) {
      cell.body.font.color = VERDE;
      cell.body.font.italic = true;
    }
  });
}

// ══════════════════════════════════════════════════════════════
// UTILIDAD DE DESARROLLO: elimina la carátula completa
// Usar desde consola: window.eliminarCaratula()
// ══════════════════════════════════════════════════════════════
 
async function eliminarCaratula() {
  await Word.run(async (context) => {
    // ─── 1) Localizar el CC raíz ───
    const ccRaiz = context.document.contentControls.getByTag(TAG_RAIZ);
    ccRaiz.load("items");
    await context.sync();
 
    if (ccRaiz.items.length === 0) {
      console.log('[Caratula] No hay carátula que eliminar.');
      return;
    }
 
    const cc = ccRaiz.items[0];
 
    // ─── 2) Vaciar todo el contenido del CC en una sola operación ───
    // En Word Online esto es mucho más estable que borrar tabla por tabla.
    // El servidor lo procesa como un único reemplazo atómico, no como
    // 20+ deletes que pueden corromper el estado de colaboración.
    try {
      cc.insertText("", "Replace");
      await context.sync();
    } catch (e) {
      // Si falla insertText, intentamos getRange().clear() como fallback
      console.warn('[Caratula] insertText falló, intento con clear:', e.message);
      try {
        cc.getRange().clear();
        await context.sync();
      } catch (e2) {
        console.error('[Caratula] No se pudo vaciar el contenido:', e2.message);
        throw e2;
      }
    }
 
    // ─── 3) Invalidar el CC raíz cambiando su tag ───
    // El CC físicamente sigue existiendo (Word Online no permite borrar
    // CCs que envuelven estructuras), pero ya no responde al getByTag(TAG_RAIZ)
    // por lo que la próxima publicación lo tratará como CREATE.
    // Como insertText vació el contenido, queda como un párrafo vacío oculto.
    try {
      cc.tag = TAG_RAIZ + "_eliminado_" + Date.now();
      cc.title = "Carátula eliminada";
      await context.sync();
      console.log('[Caratula] Eliminada correctamente.');
    } catch (e) {
      console.warn('[Caratula] No se pudo renombrar el tag:', e.message);
    }
  });
}
if (typeof window !== 'undefined') window.eliminarCaratula = eliminarCaratula;

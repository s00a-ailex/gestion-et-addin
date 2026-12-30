// taskpane.js — Gestión de Publicaciones 2.0 (ATCore Compliance)
//
// Al abrirse en el Word en línea de la copia de trabajo de un ticket:
//   1. toma la sesión de Microsoft 365 (Office SSO), sin pedir correo;
//   2. manda a ATCore la URL del archivo (y su UniqueId si viene en la URL);
//   3. ATCore reconoce el documento y a la persona, y devuelve el paso, la ronda, el expediente
//      (procesos, matriz de riesgo, tareas del ciclo) y las acciones que esa persona puede hacer ahora.
// El panel no decide permisos: solo muestra lo que ATCore permite y envía la acción por su código.

'use strict';

const CONFIG = {
  // Dominio de ATCore (la API vive en la plataforma). Reemplázalo por el tuyo.
  API_BASE: 'https://ailextechreport01.azurewebsites.net/api/compliance/complemento',
  // Cada cuánto se revisa si hubo cambios (solo con el panel visible).
  REVISAR_MS: 60000,
};

const S = {
  ctx: null,          // contexto que devolvió ATCore
  demo: false,
  tab: 'revision',
  doc: { url: '', uniqueId: '', nombre: '', clave: '' },
  token: null, tokenVence: 0,
  revisando: false,
  accion: null,       // acción abierta en la hoja
  pendiente: null,    // contexto nuevo detectado por la revisión periódica
  formulario: null,   // formulario extra de la hoja (proceso, ficha o aprobadores)
};

const $ = (id) => document.getElementById(id);

// ══════════════════════════════════════════════════════════════
// Arranque
// ══════════════════════════════════════════════════════════════

if (typeof Office !== 'undefined' && Office.onReady) {
  Office.onReady((info) => {
    if (info.host && info.host !== Office.HostType.Word) {
      pantalla('alerta', 'Este panel es para Word', 'Ábrelo desde la pestaña Inicio de un documento de Word.');
      return;
    }
    iniciar();
  });
} else {
  // Sin Office (vista previa en el navegador): modo demo.
  document.addEventListener('DOMContentLoaded', () => iniciarDemo());
}

async function iniciar() {
  leerDocumento();
  if (new URLSearchParams(location.search).get('demo') === '1') return iniciarDemo();
  pantalla('progreso', 'Reconociendo el documento', 'Leyendo tu sesión de Microsoft 365 y el archivo abierto.', [], true);
  try {
    await token();
    const ctx = await api('GET', 'v2/contexto?' + consulta());
    mostrarPanel(ctx);
    vigilar();
  } catch (e) {
    mostrarError(e);
  }
}

/** URL y UniqueId del archivo abierto. En desarrollo se puede forzar con ?clave=R123 (o ?spItemId=). */
function leerDocumento() {
  const p = new URLSearchParams(location.search);
  let url = '';
  try { url = (Office.context.document && Office.context.document.url) || ''; } catch (e) { /* sin documento */ }
  S.doc.url = url;
  S.doc.clave = p.get('clave') || p.get('spItemId') || p.get('itemId') || '';
  S.doc.uniqueId = guidDe(url) || '';
  try {
    const limpia = url.split('?')[0];
    const n = decodeURIComponent(limpia.substring(limpia.lastIndexOf('/') + 1));
    S.doc.nombre = n.includes('.') ? n : '';
  } catch (e) { S.doc.nombre = ''; }
}

function guidDe(url) {
  if (!url) return null;
  let t = url;
  try { t = decodeURIComponent(url); } catch (e) { /* url ya decodificada */ }
  const m = t.match(/(?:sourcedoc=\{?|[?&]d=w)([0-9a-f]{8}-?[0-9a-f]{4}-?[0-9a-f]{4}-?[0-9a-f]{4}-?[0-9a-f]{12})/i);
  if (!m) return null;
  const h = m[1].replace(/-/g, '');
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`.toLowerCase();
}

function consulta() {
  const q = new URLSearchParams();
  if (S.doc.clave) q.set('clave', S.doc.clave);
  if (S.doc.url) q.set('url', S.doc.url);
  if (S.doc.uniqueId) q.set('uniqueId', S.doc.uniqueId);
  if (S.doc.nombre) q.set('nombre', S.doc.nombre);
  return q.toString();
}

// ══════════════════════════════════════════════════════════════
// Sesión (Office SSO) y API
// ══════════════════════════════════════════════════════════════

async function token(forzar = false) {
  if (!forzar && S.token && Date.now() < S.tokenVence) return S.token;
  S.token = await OfficeRuntime.auth.getAccessToken({ allowSignInPrompt: true, allowConsentPrompt: true });
  const datos = leerToken(S.token);
  S.tokenVence = (datos.exp ? datos.exp * 1000 : Date.now() + 30 * 60000) - 60000;
  return S.token;
}

function leerToken(t) {
  try {
    let p = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
    p = p.padEnd(p.length + (4 - p.length % 4) % 4, '=');
    return JSON.parse(decodeURIComponent(escape(atob(p))));
  } catch (e) { return {}; }
}

class ErrorApi extends Error {
  constructor(mensaje, estado, codigoSso) { super(mensaje); this.estado = estado; this.sso = codigoSso; }
}

async function api(metodo, ruta, cuerpo) {
  if (S.demo) return Demo.api(metodo, ruta, cuerpo);
  const enviar = async (forzar) => fetch(`${CONFIG.API_BASE}/${ruta}`, {
    method: metodo,
    headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + await token(forzar) },
    body: cuerpo ? JSON.stringify(cuerpo) : undefined,
  });
  let r;
  try {
    r = await enviar(false);
    if (r.status === 401) r = await enviar(true);
  } catch (e) {
    if (e && e.code) throw new ErrorApi(mensajeSso(e), 0, e.code);
    throw new ErrorApi('No se pudo conectar con ATCore. Revisa tu conexión e inténtalo de nuevo.', 0);
  }
  let datos = null;
  try { datos = await r.json(); } catch (e) { /* sin cuerpo */ }
  if (!r.ok || !datos || !datos.success) {
    throw new ErrorApi((datos && datos.error) || `ATCore respondió ${r.status}.`, r.status);
  }
  return datos.data;
}

function mensajeSso(err) {
  const c = err && err.code;
  if (c === 13001) return 'Inicia sesión en Office con tu cuenta corporativa y vuelve a abrir el panel.';
  if (c === 13002) return 'Se canceló el inicio de sesión o el permiso que pide el panel.';
  if (c === 13003 || c === 13012) return 'Esta versión de Office no permite el inicio de sesión automático. Abre el documento en Word en línea.';
  if (c === 13006 || c === 13007) return 'Office no pudo entregar tu sesión. Cierra y vuelve a abrir el panel.';
  return 'No se pudo iniciar sesión: ' + ((err && (err.message || c)) || err);
}

// ══════════════════════════════════════════════════════════════
// Pantallas de estado
// ══════════════════════════════════════════════════════════════

function pantalla(tono, titulo, texto, botones = [], cargando = false) {
  $('panel').hidden = true;
  const p = $('pantalla');
  p.hidden = false;
  p.classList.toggle('cargando', !!cargando);
  p.dataset.tono = tono;
  $('pantallaSello').innerHTML = selloSvg(tono, cargando ? 'ATCORE' : 'GESTIÓN DE PUBLICACIONES', cargando ? 'reloj' : glifo(tono));
  $('pantallaSello').style.color = `var(--${tono})`;
  $('pantallaTitulo').textContent = titulo;
  $('pantallaTexto').textContent = texto;
  const cont = $('pantallaAcciones');
  cont.innerHTML = '';
  botones.forEach((b) => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = 'btn ' + (b.estilo || 'neutro');
    el.textContent = b.texto;
    el.addEventListener('click', b.accion);
    cont.appendChild(el);
  });
  $('pantallaPie').textContent = S.doc.nombre ? `Archivo: ${S.doc.nombre}` : '';
}

function mostrarError(e) {
  const reintentar = { texto: 'Reintentar', estilo: 'primario', accion: () => iniciar() };
  const demo = { texto: 'Explorar el modo demo', estilo: 'neutro', accion: () => iniciarDemo() };
  if (e && e.estado === 403) return pantalla('alerta', 'No tienes acceso a este documento', e.message, [reintentar]);
  if (e && e.estado === 404) return pantalla('atencion', 'Este archivo no está en un flujo de ATCore', e.message, [reintentar, demo]);
  if (e && e.sso) return pantalla('atencion', 'Falta tu sesión de Microsoft 365', e.message, [reintentar, demo]);
  pantalla('alerta', 'No se pudo cargar el panel', (e && e.message) || String(e), [reintentar, demo]);
}

// ══════════════════════════════════════════════════════════════
// Panel
// ══════════════════════════════════════════════════════════════

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function fecha(iso, conHora = true) {
  if (!iso) return '';
  const d = new Date(iso.length === 10 ? iso + 'T12:00:00' : iso);
  if (isNaN(d)) return '';
  const o = { day: 'numeric', month: 'short' };
  if (d.getFullYear() !== new Date().getFullYear()) o.year = 'numeric';
  if (conHora && iso.length > 10) { o.hour = '2-digit'; o.minute = '2-digit'; }
  return d.toLocaleString('es-CL', o);
}

function haceCuanto(iso) {
  if (!iso) return '';
  const min = Math.round((Date.now() - new Date(iso).getTime()) / 60000);
  if (min < 1) return 'recién';
  if (min < 60) return `hace ${min} min`;
  const h = Math.round(min / 60);
  if (h < 24) return `hace ${h} h`;
  const d = Math.round(h / 24);
  return d === 1 ? 'ayer' : `hace ${d} días`;
}

function mostrarPanel(ctx, estampar = false) {
  const antes = S.ctx && S.ctx.paso && S.ctx.paso.codigo;
  S.ctx = ctx;
  S.sello = ctx.sello;
  $('pantalla').hidden = true;
  $('panel').hidden = false;
  $('novedades').hidden = true;
  pintar(ctx, estampar || (antes && antes !== ctx.paso.codigo));
}

function pintar(c, estampar) {
  const d = c.documento, p = c.paso;

  // Cabecera
  $('docTipo').textContent = d.nuevo ? `${d.tipoDocumento || 'Documento'} nuevo` : (d.tipoDocumento || '');
  $('docCodigo').textContent = [d.codigo, d.version ? `versión ${d.version}` : ''].filter(Boolean).join(', ');
  $('docTitulo').textContent = d.titulo;
  // Links a ATCore: solo llegan para Compliance, Procesos y Riesgo (ATCore no los envía a dueños ni aprobadores).
  const enlaceAtcore = d.enlaces.ticket || d.enlaces.revision;
  $('docTicket').innerHTML = [d.ticket ? `Ticket ${esc(d.ticket)}` : '',
    enlaceAtcore ? `<a href="${esc(enlaceAtcore)}" target="_blank" rel="noopener">Abrir en ATCore</a>` : ''].filter(Boolean).join(' ');
  // Nombre final: este archivo es un borrador temporal; el maestro y el PDF quedan con este nombre.
  const nf = d.nombreFinal;
  $('docNombre').hidden = !nf || p.terminal;
  if (nf) {
    $('docNombre').innerHTML = nf.esActualizacion
      ? `Se publica sobre el maestro <strong>${esc(nf.efectivo)}</strong>`
      : `Se publicará como <strong>${esc(nf.efectivo)}</strong>${nf.valor ? '' : ' <span class="sugerido">(sugerido)</span>'}`;
  }

  // Estado y sello
  const est = $('estado');
  est.dataset.tono = p.tono;
  const sello = $('sello');
  sello.innerHTML = selloSvg(p.tono, (d.codigo || (d.nuevo ? 'DOCUMENTO NUEVO' : 'ATCORE')).toUpperCase(), glifo(p.tono, p.codigo));
  if (estampar) { sello.classList.remove('estampar'); void sello.offsetWidth; sello.classList.add('estampar'); }
  $('estadoPaso').textContent = p.texto + (d.solicitud !== 'Publicacion' && !p.terminal ? ` (${d.solicitudTexto.toLowerCase()})` : '');
  $('estadoTurno').textContent = p.turno;
  $('estadoDesde').textContent = p.desde ? `Desde ${fecha(p.desde)}, ${haceCuanto(p.desde)}` : '';

  // Etapas
  $('etapas').dataset.tono = p.tono;
  $('etapas').innerHTML = c.etapas.map((e) =>
    `<li class="${e.estado}"${e.estado === 'actual' ? ' aria-current="step"' : ''}>${esc(e.texto)}${e.detalle ? `<span class="detalle">${esc(e.detalle)}</span>` : ''}</li>`).join('');

  pintarNota(c);
  pintarAcciones(c);
  pintarPestanas(c);
  pintarPie(c);
}

function pintarNota(c) {
  const d = c.documento, p = c.paso, nota = $('nota');
  let titulo = '', texto = '', tono = 'atencion';
  if (p.codigo === 'Anulado' && c.ticket && c.ticket.reemplazo) {
    titulo = `Se abrió el ticket ${c.ticket.reemplazo.codigo}`;
    texto = c.ticket.reemplazo.url ? 'Este archivo ya no se usa. Sigue en el documento nuevo:' : 'Este archivo ya no se usa. Te llegará por correo el link del documento con el que sigues.';
    tono = 'progreso';
  } else if (p.archivos === 'Error') { titulo = 'Falló la generación del PDF'; texto = 'Compliance debe reintentar la publicación en ATCore.'; tono = 'alerta'; }
  else if (p.observacion && (p.tono === 'atencion' || p.codigo === 'Revision_Compliance' || p.codigo === 'Listo_Publicar')) { titulo = 'Observación de Compliance'; texto = p.observacion; }
  else if (d.motivo && d.solicitud !== 'Publicacion' && !p.terminal) {
    titulo = d.solicitud === 'Prorroga' ? `Prórroga pedida hasta el ${fecha(d.fechaCompromiso, false)}` : `Motivo de la ${d.solicitudTexto.toLowerCase()}`;
    texto = d.motivo; tono = 'progreso';
  }
  nota.hidden = !titulo;
  nota.dataset.tono = tono;
  const enlace = p.codigo === 'Anulado' && c.ticket && c.ticket.reemplazo && c.ticket.reemplazo.url
    ? ` <a href="${esc(c.ticket.reemplazo.url)}" target="_blank" rel="noopener">Abrir el documento nuevo</a>` : '';
  nota.innerHTML = titulo ? `<strong>${esc(titulo)}</strong><p>${esc(texto)}${enlace}</p>` : '';
}

function pintarAcciones(c) {
  const cont = $('acciones');
  const principales = c.acciones.filter((a) => a.grupo === 'principal');
  const secundarias = c.acciones.filter((a) => a.grupo === 'secundaria');
  const deItems = (c.ronda ? c.ronda.personas.some((x) => x.acciones.length) : false)
    || (c.expediente.ciclo ? c.expediente.ciclo.tareas.some((t) => t.acciones.length) : false);
  let html = '';
  if (principales.length) {
    html += `<p class="acciones-titulo">Te toca</p>`;
    html += principales.map((a) => botonAccion(a)).join('');
  } else if (!c.paso.terminal && !deItems) {
    html += `<p class="acciones-espera">No tienes acciones en este paso. ${esc(c.paso.turno)}</p>`;
  }
  if (deItems) {
    html += `<p class="acciones-espera">Tienes acciones pendientes en ${pendientesEn(c)}.</p>`;
    // (los nombres de las pestañas son botones que llevan a ellas)
  }
  if (secundarias.length) {
    html += `<details class="mas"><summary>Más acciones</summary><div class="mas-lista">${secundarias.map((a) =>
      `<button type="button" class="${a.estilo === 'peligro' ? 'peligro' : ''}" data-accion="${idAccion(a)}" ${a.deshabilitada ? 'disabled' : ''}
        title="${esc(a.deshabilitada || a.ayuda || '')}">${esc(a.texto)}</button>`).join('')}</div></details>`;
  }
  // Carátula manual (Compliance, documento publicado desde la plataforma)
  if (c.paso.codigo === 'Publicado' && c.caratula && c.usuario.roles.includes('compliance') && wordDisponible()) {
    html += `<details class="mas"><summary>Carátula</summary><div class="mas-lista">
      <button type="button" data-especial="caratula">Escribir la carátula en el documento</button></div></details>`;
  }
  cont.innerHTML = html;
  enlazarAcciones(cont, c);

  // Sección del ticket (no es un paso del flujo): cerrar si se equivocó de modelo o de documento.
  const ticket = c.acciones.filter((a) => a.grupo === 'ticket');
  const caja = $('ticketCaja');
  caja.hidden = !ticket.length;
  caja.innerHTML = ticket.length ? `<h2>Ticket ${esc(c.documento.ticket || '')}</h2>
    <p>¿Elegiste otro modelo o querías actualizar otro documento? Cierra este ticket y, si quieres, abre otro.</p>
    ${ticket.map((a) => botonAccion(a, true)).join('')}` : '';
  enlazarAcciones(caja, c);
}

function pendientesEn(c) {
  const donde = [];
  const ir = (tab, texto) => `<button type="button" class="enlace" data-ir="${tab}">${texto}</button>`;
  if (c.ronda && c.ronda.personas.some((x) => x.acciones.length)) donde.push(ir('revision', 'Revisión'));
  const t = c.expediente.ciclo ? c.expediente.ciclo.tareas.filter((x) => x.acciones.length) : [];
  if (t.some((x) => x.componente === 'Proceso')) donde.push(ir('procesos', 'Procesos'));
  if (t.some((x) => x.componente === 'MatrizRiesgo')) donde.push(ir('riesgo', 'Riesgo'));
  return donde.join(' y ');
}

function botonAccion(a, chico = false) {
  return `<button type="button" class="btn ${a.estilo}${chico ? ' chico' : ''}" data-accion="${idAccion(a)}" ${a.deshabilitada ? 'disabled' : ''}
    title="${esc(a.ayuda || '')}">${esc(a.texto)}</button>${a.deshabilitada && !chico ? `<p class="btn-motivo">${esc(a.deshabilitada)}</p>` : ''}`;
}

function idAccion(a) { return [a.codigo, a.aprobacionId || '', a.tareaId || ''].join(':'); }

function buscarAccion(c, id) {
  const todas = [...c.acciones];
  if (c.ronda) c.ronda.personas.forEach((x) => todas.push(...x.acciones));
  if (c.expediente.ciclo) c.expediente.ciclo.tareas.forEach((t) => todas.push(...t.acciones));
  return todas.find((a) => idAccion(a) === id);
}

function enlazarAcciones(raiz, c) {
  raiz.querySelectorAll('[data-ir]').forEach((b) => b.addEventListener('click', () => {
    S.tab = b.dataset.ir; pintarPestanas(S.ctx); $('pestanas').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }));
  raiz.querySelectorAll('[data-accion]').forEach((b) => b.addEventListener('click', () => {
    const a = buscarAccion(S.ctx, b.dataset.accion);
    if (a && !a.deshabilitada) abrirHoja(a);
  }));
  raiz.querySelectorAll('[data-especial="caratula"]').forEach((b) => b.addEventListener('click', async () => {
    ocupado('Escribiendo la carátula');
    try { await escribirCaratula(S.ctx); avisar('Carátula escrita en el documento.'); }
    catch (e) { avisar('No se pudo escribir la carátula: ' + e.message, true); }
    finally { ocupado(null); }
  }));
}

// ── Pestañas ──────────────────────────────────────────────────

function pintarPestanas(c) {
  const ex = c.expediente;
  const tareas = ex.ciclo ? ex.ciclo.tareas : [];
  const conAccion = (comp) => tareas.some((t) => t.componente === comp && t.acciones.length);
  const cp = $('cuentaProcesos'), cr = $('cuentaRiesgo');
  cp.textContent = ex.procesos.length ? String(ex.procesos.length) : '';
  cr.textContent = ex.procesos.filter((x) => x.matriz).length ? String(ex.procesos.filter((x) => x.matriz).length) : '';
  [[cp, 'Proceso'], [cr, 'MatrizRiesgo']].forEach(([el, comp]) => {
    const pendiente = conAccion(comp);
    el.classList.toggle('pendiente', pendiente);
    if (pendiente) el.textContent = (el.textContent ? el.textContent + ' ' : '') + '●';
  });

  document.querySelectorAll('#pestanas [role="tab"]').forEach((b) => {
    b.setAttribute('aria-selected', String(b.dataset.tab === S.tab));
    b.onclick = () => { S.tab = b.dataset.tab; pintarPestanas(S.ctx); };
  });
  const cont = $('contenido');
  cont.innerHTML = ({ revision: vistaRevision, procesos: vistaProcesos, riesgo: vistaRiesgo, actividad: vistaActividad })[S.tab](c);
  enlazarAcciones(cont, c);
}

const ESTADOS_PERSONA = {
  Pendiente: ['Pendiente', 'neutro'], Aprobado: ['Sin comentarios', 'exito'], Conforme: ['Conforme', 'exito'],
  Cubierto: ['Cubierto por su grupo', 'exito'], NoAplica: ['Sin observaciones', 'neutro'], Observado: ['Con comentarios', 'atencion'],
  Reabierto: ['Aún con observaciones', 'alerta'], Atendido: ['Espera su conformidad', 'progreso'],
};

function vistaRevision(c) {
  const r = c.ronda;
  if (!r) {
    return `<p class="vacio">${c.documento.nuevo
      ? 'Aún no hay ronda de aprobación. Cuando Compliance la abra, aquí verás a cada aprobador y su respuesta.'
      : 'Aún no hay ronda de aprobación. Se abre cuando Compliance envía el documento a los aprobadores.'}</p>`;
  }
  let html = `<div class="avance"><span class="avance-cifra">${r.listos} <small>de ${r.total} listos, ronda ${r.numero}</small></span>
    ${r.plazo ? `<span class="avance-plazo">Plazo ${fecha(r.plazo, false)}</span>` : ''}</div>`;
  html += r.personas.map((x) => {
    const [txt, tono] = ESTADOS_PERSONA[x.estado] || [x.estado, 'neutro'];
    return `<div class="fila">
      <div class="fila-cabeza">
        <div><div class="fila-nombre">${esc(x.nombre)}${x.esYo ? ' <span class="yo-marca">(tú)</span>' : ''}</div>
          <div class="fila-sub">${esc([x.grupo, x.rol === 'revisor' ? 'Revisor' : ''].filter(Boolean).join(', ') || x.correo)}</div></div>
        <span class="estado-tag" data-tono="${tono}">${esc(txt)}</span>
      </div>
      ${x.comentario ? `<p class="fila-texto">${esc(x.comentario)}</p>` : ''}
      ${x.respuestaEmisor ? `<p class="fila-texto">Respuesta del dueño: ${esc(x.respuestaEmisor)}</p>` : ''}
      ${x.acciones.length ? `<div class="fila-acciones">${x.acciones.map((a) => botonAccion(a, true)).join('')}</div>` : ''}
    </div>`;
  }).join('');
  html += `<p class="vacio">Los comentarios van en el mismo Word, con control de cambios o comentarios.</p>`;
  return html;
}

function vistaTareas(c, componente) {
  const ciclo = c.expediente.ciclo;
  if (!ciclo) return c.expediente.aviso ? `<p class="alerta-caja">${esc(c.expediente.aviso)}</p>` : '';
  const tareas = ciclo.tareas.filter((t) => t.componente === componente);
  if (!tareas.length) return '';
  return `<p class="subtitulo">Ciclo de mantención, ${ciclo.resueltas} de ${ciclo.total} tareas resueltas${ciclo.fechaLimite ? `, plazo ${fecha(ciclo.fechaLimite, false)}` : ''}</p>` +
    tareas.map((t) => {
      const tono = t.resuelta ? 'exito' : t.habilitada ? 'progreso' : 'neutro';
      const estado = t.resuelta ? t.estadoTexto : t.habilitada ? 'Le toca ahora' : 'Espera pasos anteriores';
      return `<div class="fila">
        <div class="fila-cabeza"><div><div class="fila-nombre">${esc(t.nombre)}</div><div class="fila-sub">${esc(t.equipo || 'Sin equipo asignado')}</div></div>
          <span class="estado-tag" data-tono="${tono}">${esc(estado)}</span></div>
        ${t.resuelta && t.resueltoPor ? `<div class="fila-sub">${esc(t.resueltoPor)}, ${fecha(t.fecha)}</div>` : ''}
        ${t.comentario ? `<p class="fila-texto">${esc(t.comentario)}</p>` : ''}
        ${t.acciones.length ? `<div class="fila-acciones">${t.acciones.map((a) => botonAccion(a, true)).join('')}</div>` : ''}
      </div>`;
    }).join('') + (ciclo.url ? `<div class="enlaces"><a href="${esc(ciclo.url)}" target="_blank" rel="noopener">Ver el ciclo en ATCore</a></div>` : '');
}

function vistaProcesos(c) {
  const ps = c.expediente.procesos;
  if (!ps.length) return c.expediente.aviso ? `<p class="alerta-caja">${esc(c.expediente.aviso)}</p>`
    : '<p class="vacio">Este documento no está vinculado a un proceso. Si debería estarlo, Compliance lo vincula en la ficha.</p>';
  return ps.map((p) => `<div class="fila">
      <div class="fila-cabeza"><div><div class="fila-nombre">${esc(p.nombre)}</div>
        <div class="fila-sub">${esc([p.codigo, p.gerencia].filter(Boolean).join(', '))}</div></div>
        ${p.principal && ps.length > 1 ? '<span class="estado-tag" data-tono="progreso">Principal</span>' : ''}</div>
      ${p.asignado ? `<div class="fila-sub">Analista de Procesos: ${esc(p.asignado)}</div>` : ''}
      <div class="enlaces">
        ${p.linkDiagrama ? `<a href="${esc(p.linkDiagrama)}" target="_blank" rel="noopener">Abrir el diagrama</a>` : '<span class="fila-sub">Sin diagrama registrado</span>'}
        ${p.url ? `<a href="${esc(p.url)}" target="_blank" rel="noopener">Ficha del proceso en ATCore</a>` : ''}
      </div>
    </div>`).join('') + vistaTareas(c, 'Proceso');
}

const ESTADOS_MATRIZ = { Vigente: ['Vigente', 'exito'], EnActualizacion: ['En actualización', 'progreso'], Borrador: ['Borrador', 'neutro'] };

function vistaRiesgo(c) {
  const ps = c.expediente.procesos;
  if (!ps.length) return `<p class="vacio">Sin proceso vinculado no hay matriz de riesgo que revisar.</p>${c.expediente.aviso ? `<p class="alerta-caja">${esc(c.expediente.aviso)}</p>` : ''}`;
  return ps.map((p) => {
    const m = p.matriz;
    if (!m) return `<div class="fila"><div class="fila-nombre">${esc(p.nombre)}</div><div class="fila-sub">El proceso no tiene matriz de riesgo registrada.</div></div>`;
    const [txt, tono] = ESTADOS_MATRIZ[m.estado] || [m.estado, 'neutro'];
    return `<div class="fila">
      <div class="fila-cabeza"><div><div class="fila-nombre">Matriz de ${esc(p.nombre)}</div>
        <div class="fila-sub">${esc([m.version ? `versión ${m.version}` : '', m.fecha ? `actualizada el ${fecha(m.fecha, false)}` : ''].filter(Boolean).join(', '))}</div></div>
        <span class="estado-tag" data-tono="${tono}">${esc(txt)}</span></div>
      ${m.responsable ? `<div class="fila-sub">Responsable: ${esc(m.responsable)}</div>` : ''}
      <div class="enlaces">${m.url ? `<a href="${esc(m.url)}" target="_blank" rel="noopener">Abrir la matriz</a>` : '<span class="fila-sub">Sin link a la matriz</span>'}
        ${p.linkDiagrama ? `<a href="${esc(p.linkDiagrama)}" target="_blank" rel="noopener">Diagrama del proceso</a>` : ''}</div>
    </div>`;
  }).join('') + vistaTareas(c, 'MatrizRiesgo');
}

function vistaActividad(c) {
  if (!c.actividad.length) return '<p class="vacio">Todavía no hay movimientos.</p>';
  return `<ol class="linea-tiempo">${c.actividad.map((e) =>
    `<li><span class="cuando">${fecha(e.fecha)}, ${esc(e.origen === 'Sistema' ? 'ATCore' : e.usuario)}</span><p>${esc(e.mensaje)}</p></li>`).join('')}</ol>
    ${c.documento.enlaces.revision ? `<div class="enlaces"><a href="${esc(c.documento.enlaces.revision)}" target="_blank" rel="noopener">Bitácora completa en ATCore</a></div>` : ''}`;
}

const NOMBRE_ROL = { compliance: 'Compliance', dueno: 'Dueño', aprobador: 'Aprobador', procesos: 'Procesos', riesgo: 'Riesgo' };

function pintarPie(c) {
  const u = c.usuario;
  $('yoInicial').textContent = (u.nombre || u.correo || '?').trim().charAt(0).toUpperCase();
  $('yoNombre').textContent = u.nombre || u.correo;
  $('yoRoles').textContent = u.roles.map((r) => NOMBRE_ROL[r] || r).join(', ');
  const sp = c.documento.sharePoint || {};
  const filas = [
    ['Revisión', `#${c.documento.revisionId}`],
    ['Archivo', sp.documentoNombre],
    ['UniqueId', sp.uniqueId || 'Se registra al reconocerlo'],
    ['Id del ítem', sp.documentoItemId],
  ].filter((f) => f[1]);
  $('detallesArchivo').innerHTML = filas.map((f) => `<dt>${esc(f[0])}</dt><dd>${esc(f[1])}</dd>`).join('');
}

// ══════════════════════════════════════════════════════════════
// Sello (SVG): anillo con el código del documento y un glifo por estado
// ══════════════════════════════════════════════════════════════

function glifo(tono, paso) {
  if (paso === 'Borrador_Usuario') return 'pluma';
  return ({ neutro: 'pluma', progreso: 'reloj', atencion: 'aviso', exito: 'visto', alerta: 'cruz' })[tono] || 'reloj';
}

const GLIFOS = {
  pluma: '<path d="M38 62l4-12 16-16 8 8-16 16-12 4z M54 38l8 8" />',
  reloj: '<path d="M40 35h20 M40 65h20 M42 35l16 30 M58 35L42 65" /><path d="M46 61h8" stroke-width="2.4"/>',
  aviso: '<path d="M50 34v20 M50 62v3" />',
  visto: '<path d="M37 51l9 9 18-20" />',
  cruz:  '<path d="M39 39l22 22 M61 39L39 61" />',
};

function selloSvg(tono, anillo, figura) {
  const txt = (anillo + ' ✦ ').repeat(anillo.length > 14 ? 1 : 2);
  return `<svg viewBox="0 0 100 100" style="transform:rotate(-8deg)" aria-hidden="true">
    <defs><path id="aro-${tono}" d="M50,50 m-31.5,0 a31.5,31.5 0 1,1 63,0 a31.5,31.5 0 1,1 -63,0"/></defs>
    <g class="tinta" fill="none" stroke="currentColor">
      <circle cx="50" cy="50" r="46.5" stroke-width="3"/>
      <circle cx="50" cy="50" r="42.5" stroke-width="0.8"/>
      <circle cx="50" cy="50" r="26" stroke-width="1.4"/>
      <g stroke-width="3.6" stroke-linecap="round" stroke-linejoin="round">${GLIFOS[figura] || GLIFOS.reloj}</g>
    </g>
    <text class="tinta" fill="currentColor" font-size="9" font-weight="700" letter-spacing="1.2" font-family="Segoe UI, sans-serif">
      <textPath href="#aro-${tono}" textLength="196" lengthAdjust="spacingAndGlyphs">${esc(txt)}</textPath>
    </text>
  </svg>`;
}

// ══════════════════════════════════════════════════════════════
// Hoja de confirmación y ejecución
// ══════════════════════════════════════════════════════════════

const HECHO = {
  solicitar: 'Solicitud enviada a Compliance.', ratificar: 'Ratificación solicitada.', prorroga: 'Prórroga solicitada.',
  solicitarBaja: 'Baja solicitada.', tomar: 'Revisión tomada.', formalizar: 'Hecho: se avisó a los aprobadores.',
  devolver: 'Devuelto al dueño.', cerrarRonda: 'Ronda cerrada.', publicar: 'Documento publicado.', darBaja: 'Documento dado de baja.',
  aprobar: 'Registrado: revisado sin comentarios.', comentar: 'Registrado: revisado con comentarios.', noAplica: 'Registrado: no es de tu competencia.',
  atender: 'Comentarios marcados como atendidos.', conforme: 'Conformidad registrada.', reabrir: 'Observaciones reabiertas.',
  completarFicha: 'Ficha creada.', cerrarTicket: 'Ticket cerrado.', nombreFinal: 'Nombre final guardado.',
  tareaRatificado: 'Tarea ratificada sin cambios.', tareaActualizado: 'Tarea marcada como actualizada.', tareaNoAplica: 'Tarea marcada como no aplica.',
};

function abrirHoja(a) {
  S.accion = a;
  $('hojaTitulo').textContent = `¿${a.texto}?`;
  $('hojaTexto').textContent = a.confirmar || a.ayuda || '';
  const pide = a.pide;
  const extra = pide && ['proceso', 'ficha', 'aprobadores', 'cierre', 'nombre'].includes(pide.tipo) ? pide.tipo : null;
  $('hojaFechaCampo').hidden = !(pide && pide.tipo === 'fecha');
  $('hojaTextoCampo').hidden = !pide || extra === 'ficha' || extra === 'nombre';
  $('hojaExtra').innerHTML = '';
  S.formulario = extra ? FORMULARIOS[extra](pide, $('hojaExtra')) : null;
  $('hojaFecha').value = '';
  $('hojaFecha').min = new Date(Date.now() + 86400000).toISOString().slice(0, 10);
  $('hojaComentario').value = '';
  $('hojaError').textContent = '';
  if (pide && pide.tipo === 'fecha') {
    $('hojaFechaEtiqueta').textContent = pide.etiqueta;
    $('hojaComentarioEtiqueta').textContent = 'Motivo (opcional)';
    $('hojaAyuda').textContent = pide.ayuda || '';
  } else if (extra === 'cierre') {
    $('hojaComentarioEtiqueta').textContent = pide.etiqueta;
    $('hojaAyuda').textContent = pide.ayuda || '';
  } else if (extra) {
    $('hojaComentarioEtiqueta').textContent = extra === 'proceso' ? 'Comentario para Compliance (opcional)' : 'Observación (opcional)';
    $('hojaAyuda').textContent = '';
  } else if (pide) {
    $('hojaComentarioEtiqueta').textContent = pide.etiqueta;
    $('hojaAyuda').textContent = pide.ayuda || '';
  }
  const ok = $('hojaConfirmar');
  ok.textContent = a.texto;
  ok.className = 'btn ' + (a.estilo === 'neutro' ? 'primario' : a.estilo);
  if (a.estilo === 'peligro') ok.style.cssText = 'background:var(--alerta);color:#fff;border-color:var(--alerta)'; else ok.style.cssText = '';
  $('velo').hidden = false;
  $('hoja').hidden = false;
  setTimeout(() => {
    const primero = extra ? $('hojaExtra').querySelector('input, select, button') : pide ? (pide.tipo === 'fecha' ? $('hojaFecha') : $('hojaComentario')) : ok;
    (primero || ok).focus();
  }, 50);
}

function cerrarHoja() {
  $('velo').hidden = true;
  $('hoja').hidden = true;
  S.accion = null;
  S.formulario = null;
}

async function confirmarHoja(ev) {
  ev.preventDefault();
  const a = S.accion;
  if (!a) return;
  const texto = $('hojaComentario').value.trim();
  const fechaSel = $('hojaFecha').value;
  if (a.pide && a.pide.requerido) {
    if (a.pide.tipo === 'fecha' && !fechaSel) { $('hojaError').textContent = `Falta: ${a.pide.etiqueta.toLowerCase()}.`; return; }
    if ((a.pide.tipo === 'texto' || a.pide.tipo === 'cierre') && !texto) { $('hojaError').textContent = `Falta: ${a.pide.etiqueta.toLowerCase()}.`; $('hojaComentario').focus(); return; }
  }
  let extra = {};
  if (S.formulario) {
    const r = S.formulario.leer();
    if (r.error) { $('hojaError').textContent = r.error; return; }
    extra = r.datos;
  }
  cerrarHoja();
  await ejecutar(a, texto, fechaSel, extra);
}

async function ejecutar(a, texto, fechaSel, extra = {}) {
  ocupado(a.texto);
  try {
    const ctx = await api('POST', 'v2/accion', {
      clave: S.ctx.documento.clave, accion: a.codigo, texto: texto || null, fecha: fechaSel || null,
      aprobacionId: a.aprobacionId || null, tareaId: a.tareaId || null, ...extra,
    });
    mostrarPanel(ctx, true);
    avisar(HECHO[a.codigo] || 'Listo.');
    // Efectos en el Word: carátula al publicar, aviso al dar de baja.
    if (a.codigo === 'publicar' && ctx.caratula && wordDisponible()) {
      ocupado('Aceptando cambios y escribiendo la carátula');
      try { await escribirCaratula(ctx); }
      catch (e) { avisar('Publicado, pero no se pudo escribir la carátula: ' + e.message, true); }
    }
    if (a.codigo === 'darBaja' && wordDisponible()) {
      try { await escribirBajaEnDocumento(); } catch (e) { console.warn('[Baja] No se pudo marcar el documento:', e); }
    }
  } catch (e) {
    avisar(e.message || String(e), true);
    if (e.estado === 409) refrescar();
  } finally {
    ocupado(null);
  }
}

function wordDisponible() {
  return typeof Word !== 'undefined' && typeof Office !== 'undefined' && Office.context && Office.context.document;
}

// ══════════════════════════════════════════════════════════════
// Formularios de la hoja: proceso (solicitante), ficha y aprobadores (Compliance)
// Cada uno pinta sus campos en #hojaExtra y devuelve { leer() → { datos } | { error } }.
// ══════════════════════════════════════════════════════════════

function opciones(tipo, q = '') {
  return api('GET', `v2/opciones?clave=${encodeURIComponent(S.ctx.documento.clave)}&tipo=${tipo}&q=${encodeURIComponent(q)}`);
}

/** Buscador con resultados en lista. alElegir(item) se llama al elegir. */
function buscador(cont, { etiqueta, placeholder, tipo, minimo = 0, fila, alElegir, extraVacio }) {
  const id = 'b' + Math.random().toString(36).slice(2, 8);
  cont.insertAdjacentHTML('beforeend', `<div class="campo buscador"><label for="${id}">${esc(etiqueta)}</label>
    <input id="${id}" type="search" autocomplete="off" placeholder="${esc(placeholder || 'Escribe para buscar')}"/>
    <ul class="resultados" role="listbox"></ul></div>`);
  const input = cont.querySelector('#' + id), lista = input.nextElementSibling;
  let t = null, ultima = 0;
  const buscar = async () => {
    const q = input.value.trim();
    if (q.length < minimo) { lista.innerHTML = ''; return; }
    const n = ++ultima;
    try {
      const items = await opciones(tipo, q);
      if (n !== ultima) return;
      const extra = extraVacio ? extraVacio(q, items) : null;
      lista.innerHTML = items.map((it, i) => `<li><button type="button" data-i="${i}">${fila(it)}</button></li>`).join('') +
        (extra ? `<li><button type="button" data-extra="1">${extra.html}</button></li>` : '');
      lista.querySelectorAll('button').forEach((b) => b.addEventListener('click', () => {
        alElegir(b.dataset.extra ? extra.item : items[+b.dataset.i]);
        input.value = ''; lista.innerHTML = '';
      }));
    } catch (e) { lista.innerHTML = `<li><button type="button" disabled>${esc(e.message)}</button></li>`; }
  };
  input.addEventListener('input', () => { clearTimeout(t); t = setTimeout(buscar, 250); });
  input.addEventListener('focus', () => { if (!minimo) buscar(); });
  return input;
}

/** Proceso elegido (o propuesto) dentro de un contenedor; devuelve { valor() }. */
function selectorProceso(cont, inicial, { opcional }) {
  let elegido = inicial && inicial.proceso ? inicial.proceso : null;
  let propuesto = (inicial && inicial.procesoPropuesto) || '';
  const caja = document.createElement('div');
  cont.appendChild(caja);
  const pintar = () => {
    caja.innerHTML = '';
    if (elegido) {
      caja.innerHTML = `<div class="campo"><label>Proceso</label><div class="elegido"><span>${esc(elegido.nombre)}<small>${esc([elegido.codigo, elegido.gerencia].filter(Boolean).join(', '))}</small></span>
        <button type="button" class="quitar" aria-label="Cambiar proceso">×</button></div></div>`;
      caja.querySelector('.quitar').addEventListener('click', () => { elegido = null; pintar(); });
      return;
    }
    buscador(caja, {
      etiqueta: opcional ? 'Proceso (opcional)' : 'Proceso', tipo: 'procesos', placeholder: 'Nombre o código del proceso',
      fila: (p) => `${esc(p.nombre)}<small>${esc([p.codigo, p.gerencia].filter(Boolean).join(', '))}</small>`,
      alElegir: (p) => { elegido = p; propuesto = ''; pintar(); },
    });
    caja.insertAdjacentHTML('beforeend', `<label class="check"><input type="checkbox" ${propuesto ? 'checked' : ''}/> No está en la lista</label>
      <div class="campo" ${propuesto ? '' : 'hidden'}><label>Nombre del proceso</label><input type="text" maxlength="300" value="${esc(propuesto)}"/>
      <p class="campo-ayuda">Procesos lo creará en ATCore.</p></div>`);
    const chk = caja.querySelector('.check input'), campo = caja.querySelector('.check + .campo'), txt = campo.querySelector('input');
    chk.addEventListener('change', () => { campo.hidden = !chk.checked; if (chk.checked) txt.focus(); else txt.value = ''; });
    txt.addEventListener('input', () => { propuesto = txt.value; });
  };
  pintar();
  return { valor: () => ({ procesoId: elegido ? elegido.id : null, propuesto: elegido ? '' : propuesto.trim() }) };
}

/** Campo del nombre final (documento nuevo). Precarga el fijado o la sugerencia. */
function campoNombre(cont, datos, { requerido, ayuda }) {
  const d = datos || {};
  const id = 'nf' + Math.random().toString(36).slice(2, 7);
  cont.insertAdjacentHTML('beforeend', `<div class="campo"><label for="${id}">Nombre final del documento${requerido ? '' : ' (opcional)'}</label>
    <input id="${id}" type="text" maxlength="200" value="${esc(d.valor || (requerido ? d.sugerido || '' : ''))}" placeholder="${esc(d.sugerido || '')}"/>
    <p class="campo-ayuda">${esc(ayuda)}</p></div>`);
  const input = cont.querySelector('#' + id);
  return {
    valor() {
      const v = input.value.replace(/\s+/g, ' ').trim().replace(/\.(docx?|docm|pdf)$/i, '').trim();
      if (!v) return requerido ? { error: 'Indica el nombre final del documento.' } : { valor: null };
      if (/["*:<>?/\\|#%]/.test(v)) return { error: 'El nombre final no puede llevar estos caracteres: " * : < > ? / \\ | # %' };
      return { valor: v };
    },
  };
}

const FORMULARIOS = {
  // Dueño o Compliance: nombre final del documento nuevo.
  nombre(pide, cont) {
    cont.innerHTML = `<p class="campo-ayuda" style="margin:0 0 8px">${esc(pide.ayuda || '')}</p>`;
    const campo = campoNombre(cont, pide.datos, { requerido: true, ayuda: 'Sin extensión: se usa para el .docx y el .pdf.' });
    return {
      leer() {
        const r = campo.valor();
        return r.error ? { error: r.error } : { datos: { nombreFinal: r.valor } };
      },
    };
  },

  // Quien generó el ticket: cerrarlo y, opcionalmente, abrir otro (otro modelo u otro documento).
  cierre(pide, cont) {
    cont.innerHTML = `<div class="opciones-si-no opciones-cierre" role="radiogroup" aria-label="Qué hacer después">
        <label class="opcion"><input type="radio" name="cierre" value="cerrar" checked/><span>Solo cerrar el ticket<small>No abre otro.</small></span></label>
        <label class="opcion"><input type="radio" name="cierre" value="nuevo"/><span>Crear un documento nuevo con otro modelo<small>Te llega por correo el borrador del modelo que elijas.</small></span></label>
        <div class="sub campo" data-de="nuevo" hidden><label for="cModelo">Modelo</label><select id="cModelo"><option value="">Cargando…</option></select></div>
        <label class="opcion"><input type="radio" name="cierre" value="actualizar"/><span>Actualizar otro documento<small>De los documentos en los que participas. Te llega por correo su copia de trabajo.</small></span></label>
        <div class="sub" data-de="actualizar" id="cDocumento" hidden></div>
      </div>`;
    let documento = null;
    const sync = () => {
      const v = cont.querySelector('input[name="cierre"]:checked').value;
      cont.querySelectorAll('.sub').forEach((el) => { el.hidden = el.dataset.de !== v; });
    };
    cont.querySelectorAll('input[name="cierre"]').forEach((r) => r.addEventListener('change', sync));
    let modelosCargados = false;
    cont.querySelector('input[value="nuevo"]').addEventListener('change', () => {
      if (modelosCargados) return;
      modelosCargados = true;
      opciones('modelos').then((ms) => {
        $('cModelo').innerHTML = '<option value="">Elige el modelo</option>' + ms.map((m) => `<option value="${m.id}">${esc(m.nombre)}</option>`).join('');
      }).catch((e) => { $('hojaError').textContent = e.message; });
    });
    const pintarDocumento = () => {
      const caja = $('cDocumento');
      caja.innerHTML = '';
      if (documento) {
        caja.innerHTML = `<div class="elegido"><span>${esc(documento.titulo)}<small>${esc([documento.codigo, documento.tipo].filter(Boolean).join(', '))}</small></span>
          <button type="button" class="quitar" aria-label="Cambiar documento">×</button></div>`;
        caja.querySelector('.quitar').addEventListener('click', (e) => { e.preventDefault(); documento = null; pintarDocumento(); });
        return;
      }
      buscador(caja, {
        etiqueta: 'Documento', tipo: 'documentos', placeholder: 'Código o título',
        fila: (d) => `${esc(d.titulo)}<small>${esc([d.codigo, d.tipo].filter(Boolean).join(', '))}</small>`,
        alElegir: (d) => { documento = d; pintarDocumento(); },
      });
    };
    pintarDocumento();
    return {
      leer() {
        const v = cont.querySelector('input[name="cierre"]:checked').value;
        if (v === 'nuevo' && !+$('cModelo').value) return { error: 'Elige el modelo del documento nuevo.' };
        if (v === 'actualizar' && !documento) return { error: 'Elige el documento que quieres actualizar.' };
        return { datos: { cierre: { opcion: v, tipoId: v === 'nuevo' ? +$('cModelo').value : null, normativaId: v === 'actualizar' ? documento.id : null } } };
      },
    };
  },

  // Solicitante, documento nuevo: ¿describe un proceso? ¿cuál?
  proceso(pide, cont) {
    const d = pide.datos || {};
    cont.innerHTML = `<p class="campo-ayuda" style="margin:0 0 8px">${esc(pide.ayuda || '')}</p>
      <div class="opciones-si-no" role="radiogroup" aria-label="${esc(pide.etiqueta)}">
        <label class="opcion"><input type="radio" name="tieneProceso" value="si" ${d.tieneProceso === true ? 'checked' : ''}/>
          <span>Sí, describe un proceso<small>Lo revisan también Procesos y Riesgo.</small></span></label>
        <label class="opcion"><input type="radio" name="tieneProceso" value="no" ${d.tieneProceso === false ? 'checked' : ''}/>
          <span>No<small>Flujo de aprobación común: dueño, aprobadores y Compliance.</small></span></label>
      </div><div class="grupo-campos" hidden></div><div class="nombre-final"></div>`;
    const grupo = cont.querySelector('.grupo-campos');
    const sel = selectorProceso(grupo, d, { opcional: false });
    // Documento nuevo: el dueño confirma con qué nombre quedarán el maestro y el PDF (Compliance lo puede ajustar).
    const nombre = d.nombreFinal && !d.nombreFinal.esActualizacion
      ? campoNombre(cont.querySelector('.nombre-final'), d.nombreFinal, { requerido: true, ayuda: 'Este archivo es un borrador temporal. Al publicarse, el Word maestro y el PDF quedan con este nombre. Compliance lo puede ajustar.' })
      : null;
    const radios = cont.querySelectorAll('input[name="tieneProceso"]');
    const sync = () => { grupo.hidden = (cont.querySelector('input[name="tieneProceso"]:checked') || {}).value !== 'si'; };
    radios.forEach((r) => r.addEventListener('change', sync));
    sync();
    return {
      leer() {
        const v = (cont.querySelector('input[name="tieneProceso"]:checked') || {}).value;
        if (!v) return { error: 'Indica si el documento describe un proceso.' };
        const n = nombre ? nombre.valor() : { valor: null };
        if (n.error) return { error: n.error };
        if (v === 'no') return { datos: { proceso: { tieneProceso: false, procesoId: null, propuesto: null }, nombreFinal: n.valor } };
        const p = sel.valor();
        if (!p.procesoId && !p.propuesto) return { error: 'Elige el proceso de la lista o, si no está, escribe su nombre.' };
        return { datos: { proceso: { tieneProceso: true, procesoId: p.procesoId, propuesto: p.propuesto || null }, nombreFinal: n.valor } };
      },
    };
  },

  // Compliance: ficha del documento nuevo.
  ficha(pide, cont) {
    const d = pide.datos || {};
    cont.innerHTML = `<p class="campo-ayuda" style="margin:0 0 10px">${esc(pide.ayuda || '')}</p>
      <div class="campo"><label for="fTitulo">Título</label><input id="fTitulo" type="text" maxlength="400" value="${esc(d.titulo || '')}"/></div>
      <div class="campo"><label for="fTipo">Tipo de documento</label><select id="fTipo"><option value="">Cargando…</option></select></div>
      <div class="campo"><label for="fRepo">Repositorio de publicación</label><select id="fRepo"><option value="">Cargando…</option></select></div>
      <div class="campo"><label for="fGerencia">Gerencia dueña (opcional)</label><select id="fGerencia"><option value="">Cargando…</option></select></div>
      <div id="fProceso"></div>
      <div class="campo"><label for="fDueno">Dueño</label><input id="fDueno" type="text" maxlength="200" value="${esc(d.dueno || '')}"/></div>
      <div class="campo"><label for="fCorreo">Correo del dueño</label><input id="fCorreo" type="email" maxlength="200" value="${esc(d.correoDueno || '')}"/></div>
      <div id="fNombre"></div>`;
    const nombreFicha = campoNombre($('fNombre'), d.nombreFinal, { requerido: false,
      ayuda: 'Con este nombre quedan el Word maestro y el PDF. Vacío: «Código Título» (el código se asigna al crear la ficha).' });
    if (d.tieneProceso === false) $('fProceso').insertAdjacentHTML('beforeend', '<p class="campo-ayuda" style="margin:0 0 8px">El solicitante indicó que no describe un proceso.</p>');
    const sel = selectorProceso($('fProceso'), d, { opcional: true });
    const llenar = (id, items, actual, texto, vacio) => {
      $(id).innerHTML = `<option value="">${esc(vacio)}</option>` + items.map((x) =>
        `<option value="${x.id}" ${String(x.id) === String(actual || '') ? 'selected' : ''}>${esc(texto(x))}</option>`).join('');
    };
    opciones('ficha').then((o) => {
      llenar('fTipo', o.tipos, d.tipoId, (x) => x.nombre, 'Elige el tipo');
      llenar('fRepo', o.repositorios, null, (x) => x.nombre + (x.confidencial ? ' (confidencial)' : ''), 'Elige el repositorio');
      llenar('fGerencia', o.gerencias, null, (x) => '\u2003'.repeat(Math.max(0, x.nivel - 1)) + x.nombre, 'Sin gerencia');
    }).catch((e) => { $('hojaError').textContent = e.message; });
    return {
      leer() {
        const titulo = $('fTitulo').value.trim(), tipoId = +$('fTipo').value || null, repositorioId = +$('fRepo').value || null;
        if (!titulo) return { error: 'Falta el título.' };
        if (!tipoId) return { error: 'Falta el tipo de documento.' };
        if (!repositorioId) return { error: 'Falta el repositorio de publicación.' };
        const correo = $('fCorreo').value.trim();
        if (correo && !correo.includes('@')) return { error: 'El correo del dueño no es válido.' };
        const p = sel.valor();
        const nf = nombreFicha.valor();
        if (nf.error) return { error: nf.error };
        return { datos: { ficha: { titulo, tipoId, repositorioId, gerenciaId: +$('fGerencia').value || null, procesoId: p.procesoId,
          dueno: $('fDueno').value.trim() || null, correoDueno: correo || null, nombreFinal: nf.valor } } };
      },
    };
  },

  // Compliance: aprobadores y revisores de la ronda.
  aprobadores(pide, cont) {
    const lista = (pide.datos || []).map((x) => ({ correo: x.correo, nombre: x.nombre, cargo: x.cargo, rol: x.rol || 'aprobador' }));
    cont.innerHTML = `<p class="campo-ayuda" style="margin:0 0 8px">${esc(pide.ayuda || '')}</p><ul class="personas"></ul><div class="buscar"></div>`;
    const ul = cont.querySelector('.personas');
    const pintar = () => {
      ul.innerHTML = lista.length ? lista.map((x, i) => `<li><span>${esc(x.nombre || x.correo)}<small>${esc([x.cargo, x.correo].filter(Boolean).join(', '))}</small></span>
        <select data-i="${i}" aria-label="Rol de ${esc(x.nombre || x.correo)}"><option value="aprobador" ${x.rol === 'aprobador' ? 'selected' : ''}>Aprueba</option>
        <option value="revisor" ${x.rol === 'revisor' ? 'selected' : ''}>Revisa</option></select>
        <button type="button" class="quitar" data-i="${i}" aria-label="Quitar a ${esc(x.nombre || x.correo)}">×</button></li>`).join('')
        : '<li><span class="fila-sub">Aún no hay aprobadores. Búscalos por nombre o correo.</span></li>';
      ul.querySelectorAll('select').forEach((s2) => s2.addEventListener('change', () => { lista[+s2.dataset.i].rol = s2.value; }));
      ul.querySelectorAll('.quitar').forEach((b) => b.addEventListener('click', () => { lista.splice(+b.dataset.i, 1); pintar(); }));
    };
    pintar();
    const agregar = (p) => {
      if (!lista.some((x) => x.correo.toLowerCase() === p.correo.toLowerCase())) lista.push({ correo: p.correo, nombre: p.nombre, cargo: p.cargo, rol: 'aprobador' });
      pintar();
    };
    buscador(cont.querySelector('.buscar'), {
      etiqueta: 'Agregar persona', tipo: 'personas', minimo: 2, placeholder: 'Nombre o correo',
      fila: (p) => `${esc(p.nombre)}<small>${esc([p.cargo, p.unidad, p.correo].filter(Boolean).join(', '))}</small>`,
      alElegir: agregar,
      extraVacio: (q, items) => (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(q) && !items.some((x) => x.correo.toLowerCase() === q.toLowerCase())
        ? { html: `Agregar ${esc(q)}<small>Correo escrito a mano</small>`, item: { correo: q, nombre: null, cargo: null } } : null),
    });
    return {
      leer() {
        if (!lista.some((x) => x.rol === 'aprobador')) return { error: 'Agrega al menos una persona que apruebe.' };
        return { datos: { aprobadores: lista } };
      },
    };
  },
};

// ══════════════════════════════════════════════════════════════
// Novedades: revisa cada minuto (con el panel visible) y al volver al panel
// ══════════════════════════════════════════════════════════════

let _vigilante = null;

function vigilar() {
  if (_vigilante) return;
  _vigilante = setInterval(() => { if (!document.hidden) revisar(); }, CONFIG.REVISAR_MS);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) revisar(); });
}

async function revisar() {
  if (S.revisando || !S.ctx || !$('hoja').hidden) return;
  S.revisando = true;
  try {
    const ctx = await api('GET', 'v2/contexto?' + consultaActual());
    if (ctx.sello !== S.sello) { S.pendiente = ctx; $('novedades').hidden = false; }
  } catch (e) { /* silencioso: se reintenta en el próximo ciclo */ }
  finally { S.revisando = false; }
}

function consultaActual() {
  return S.ctx ? 'clave=' + encodeURIComponent(S.ctx.documento.clave) : consulta();
}

async function refrescar() {
  const b = $('btnActualizar');
  b.classList.add('girando');
  try { mostrarPanel(S.pendiente || await api('GET', 'v2/contexto?' + consultaActual())); S.pendiente = null; }
  catch (e) { avisar(e.message, true); }
  finally { b.classList.remove('girando'); }
}

// ══════════════════════════════════════════════════════════════
// Ocupado y avisos
// ══════════════════════════════════════════════════════════════

function ocupado(texto) {
  $('ocupado').hidden = !texto;
  if (texto) $('ocupadoTexto').textContent = texto;
}

let _aviso = null;
function avisar(texto, error = false) {
  const el = $('aviso');
  el.textContent = texto;
  el.className = 'aviso' + (error ? ' error' : '');
  el.hidden = false;
  clearTimeout(_aviso);
  _aviso = setTimeout(() => { el.hidden = true; }, error ? 7000 : 3500);
}

// ══════════════════════════════════════════════════════════════
// Modo demo (para la validación de Microsoft y capacitación): sin cuenta, datos de ejemplo
// ══════════════════════════════════════════════════════════════

function iniciarDemo() {
  S.demo = true;
  const q = new URLSearchParams(location.search);
  if (q.get('rol')) Demo.rol = q.get('rol');
  if (q.get('tab')) S.tab = q.get('tab');
  if (q.get('escenario')) { Demo.reiniciar(q.get('escenario')); $('demoEscenario').value = q.get('escenario'); }
  document.body.classList.add('con-demo');
  $('demoBarra').hidden = false;
  $('demoRol').value = Demo.rol;
  mostrarPanel(Demo.contexto(), true);
  avisar('Modo demo: los cambios no se guardan en ATCore.');
}

// ── Eventos fijos ──
document.addEventListener('DOMContentLoaded', () => {
  $('hoja').addEventListener('submit', confirmarHoja);
  $('hojaCancelar').addEventListener('click', cerrarHoja);
  $('velo').addEventListener('click', cerrarHoja);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('hoja').hidden) cerrarHoja(); });
  $('btnActualizar').addEventListener('click', refrescar);
  $('btnNovedades').addEventListener('click', refrescar);
  $('demoRol').addEventListener('change', (e) => { Demo.rol = e.target.value; mostrarPanel(Demo.contexto()); });
  $('demoReiniciar').addEventListener('click', () => { Demo.reiniciar($('demoEscenario').value); mostrarPanel(Demo.contexto(), true); });
  $('demoEscenario').addEventListener('change', (e) => { Demo.reiniciar(e.target.value); mostrarPanel(Demo.contexto(), true); });
});

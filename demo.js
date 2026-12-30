// demo.js — Simulador local de ATCore para el modo demo (validación de Microsoft y capacitación).
// Devuelve contextos con la misma forma que GET v2/contexto y aplica las acciones de POST v2/accion en memoria,
// con reglas simplificadas del flujo real. Nada se guarda.

'use strict';

const Demo = (() => {
  const PERSONAS = {
    dueno:      { correo: 'daniela.rojas@demo.cl', nombre: 'Daniela Rojas' },
    compliance: { correo: 'camila.fuentes@demo.cl', nombre: 'Camila Fuentes' },
    aprobador:  { correo: 'jorge.munoz@demo.cl', nombre: 'Jorge Muñoz' },
    procesos:   { correo: 'pablo.contreras@demo.cl', nombre: 'Pablo Contreras' },
    riesgo:     { correo: 'rocio.vega@demo.cl', nombre: 'Rocío Vega' },
  };
  const TEXTO_PASO = {
    Borrador_Usuario: 'En edición', Solicitud_Publicacion: 'Solicitud enviada', Revision_Compliance: 'En revisión de Compliance',
    Iteracion_Usuario: 'Devuelto al dueño', Revision_Aprobadores: 'En revisión de aprobadores', Revision_Aprobadores_NuevaRonda: 'Nueva ronda de aprobación',
    Aprobadores_Comentario: 'Con comentarios de aprobadores', Listo_Publicar: 'Listo para publicar', Publicado: 'Publicado', Dado_De_Baja: 'Dado de baja',
    Anulado: 'Anulado',
  };
  const TONO = {
    Borrador_Usuario: 'neutro', Iteracion_Usuario: 'atencion', Aprobadores_Comentario: 'atencion', Listo_Publicar: 'exito',
    Publicado: 'exito', Dado_De_Baja: 'alerta', Anulado: 'alerta',
  };
  const TIPO = { Publicacion: 'Publicación', Ratificacion: 'Ratificación de vigencia', Prorroga: 'Prórroga', Baja: 'Baja' };
  const EN_APROBACION = ['Revision_Aprobadores', 'Revision_Aprobadores_NuevaRonda', 'Aprobadores_Comentario'];
  const EDICION = ['Borrador_Usuario', 'Iteracion_Usuario'];

  let st;
  const hace = (min) => new Date(Date.now() - min * 60000).toISOString();

  const PROCESOS = [
    { id: 7, nombre: 'Apertura de cuenta corriente digital', codigo: 'BFCL.OC.CO.02.01.002', gerencia: 'Gerencia Comercial' },
    { id: 9, nombre: 'Gestión de reclamos de clientes', codigo: 'BFCL.OC.SC.04.01.001', gerencia: 'Gerencia de Servicio' },
    { id: 12, nombre: 'Prevención de lavado de activos', codigo: 'BFCL.CU.PL.01.02.003', gerencia: 'Gerencia de Cumplimiento' },
  ];
  const PERSONAS_ORG = [
    { correo: 'jorge.munoz@demo.cl', nombre: 'Jorge Muñoz', cargo: 'Subgerente de Onboarding', unidad: 'Subgerencia de Onboarding' },
    { correo: 'mariapaz.soto@demo.cl', nombre: 'María Paz Soto', cargo: 'Gerenta Comercial', unidad: 'Gerencia Comercial' },
    { correo: 'andres.ibanez@demo.cl', nombre: 'Andrés Ibáñez', cargo: 'Gerente de Riesgo', unidad: 'Gerencia de Riesgo' },
    { correo: 'carolina.lagos@demo.cl', nombre: 'Carolina Lagos', cargo: 'Jefa de Servicio al Cliente', unidad: 'Gerencia de Servicio' },
  ];

  function reiniciar(escenario = 'actualizacion') {
    if (escenario === 'nuevo') {
      st = {
        nuevo: true, actualizacion: false, nombreFinal: null, paso: 'Borrador_Usuario', tipo: 'Publicacion', desde: hace(90), ronda: 0, observacion: null, motivo: null, fechaCompromiso: null,
        plazo: null, version: null, id: 102, titulo: 'Atención de reclamos en canal digital', codigo: null, tieneProceso: null, procesoId: null, procesoPropuesto: null,
        aprobaciones: [], tareas: [],
        actividad: [{ fecha: hace(90), usuario: 'Sistema', origen: 'Sistema', mensaje: 'Copia de trabajo creada desde la plantilla del tipo Procedimiento (ticket CMP-0331).' }],
      };
      return;
    }
    st = {
      nuevo: false, actualizacion: true, nombreFinal: 'PRO-0142 Apertura de cuenta corriente digital', titulo: 'Apertura de cuenta corriente digital', codigo: 'PRO-0142', tieneProceso: true, procesoId: 7, procesoPropuesto: null,
      paso: 'Revision_Aprobadores', tipo: 'Publicacion', desde: hace(26 * 60), ronda: 1, observacion: null, motivo: null, fechaCompromiso: null,
      plazo: new Date(Date.now() + 2 * 86400000).toISOString(), version: 3, id: 101,
      aprobaciones: [
        { id: 1, nombre: 'Jorge Muñoz', correo: PERSONAS.aprobador.correo, grupo: 'Subgerencia de Onboarding', rol: 'aprobador', estado: 'Pendiente' },
        { id: 2, nombre: 'María Paz Soto', correo: 'mariapaz.soto@demo.cl', grupo: 'Gerencia Comercial', rol: 'aprobador', estado: 'Aprobado' },
        { id: 3, nombre: 'Andrés Ibáñez', correo: 'andres.ibanez@demo.cl', grupo: 'Gerencia de Riesgo', rol: 'aprobador', estado: 'Observado',
          comentario: 'Falta el control de validación biométrica en el paso 4. Lo dejé marcado en el documento.' },
      ],
      tareas: [
        { id: 11, componente: 'Proceso', nombre: 'Diagrama del proceso', equipo: 'Procesos', funcion: 'Procesos', estado: 'Pendiente', paso: 1 },
        { id: 12, componente: 'MatrizRiesgo', nombre: 'Matriz de riesgo', equipo: 'Riesgo Operacional', funcion: 'RiesgoOperacional', estado: 'Pendiente', paso: 1 },
        { id: 13, componente: 'Procedimiento', nombre: 'Procedimiento', equipo: 'Cumplimiento', funcion: 'Cumplimiento', estado: 'Pendiente', paso: 2,
          documento: 'PRO-0142 Apertura de cuenta corriente digital' },
      ],
      actividad: [
        { fecha: hace(20 * 60), usuario: 'andres.ibanez@demo.cl', origen: 'Complemento', mensaje: 'Revisado con comentarios (en el documento).' },
        { fecha: hace(23 * 60), usuario: 'mariapaz.soto@demo.cl', origen: 'Complemento', mensaje: 'Revisado sin comentarios.' },
        { fecha: hace(26 * 60), usuario: PERSONAS.compliance.correo, origen: 'Complemento', mensaje: 'Revisión formalizada (ronda 1): 3 aprobadores, plazo de 3 días hábiles.' },
        { fecha: hace(30 * 60), usuario: PERSONAS.dueno.correo, origen: 'Complemento', mensaje: 'Pide publicar.' },
      ],
    };
  }
  reiniciar();

  const api = {
    rol: 'dueno',
    reiniciar,
    contexto,
    async api(metodo, ruta, cuerpo) {
      await new Promise((r) => setTimeout(r, 250));
      if (ruta.startsWith('v2/opciones')) {
        const q = new URLSearchParams(ruta.split('?')[1]);
        const t = (q.get('q') || '').toLowerCase();
        if (q.get('tipo') === 'procesos') return PROCESOS.filter((p) => !t || (p.nombre + p.codigo).toLowerCase().includes(t));
        if (q.get('tipo') === 'personas') return PERSONAS_ORG.filter((p) => (p.nombre + p.correo).toLowerCase().includes(t));
        if (q.get('tipo') === 'modelos') return [{ id: 1, nombre: 'Política' }, { id: 2, nombre: 'Procedimiento' }, { id: 3, nombre: 'Manual' }];
        if (q.get('tipo') === 'documentos') return [
          { id: 42, codigo: 'PRO-0142', titulo: 'Apertura de cuenta corriente digital', tipo: 'Procedimiento' },
          { id: 57, codigo: 'POL-0009', titulo: 'Política de atención de clientes', tipo: 'Política' },
          { id: 63, codigo: 'MAN-0004', titulo: 'Manual de reclamos', tipo: 'Manual' },
        ].filter((d) => !t || (d.codigo + d.titulo).toLowerCase().includes(t));
        return {
          tipos: [{ id: 1, nombre: 'Política' }, { id: 2, nombre: 'Procedimiento' }, { id: 3, nombre: 'Manual' }],
          repositorios: [{ id: 1, nombre: 'Normativa interna' }, { id: 2, nombre: 'Confidenciales', confidencial: true }],
          gerencias: [{ id: 1, nombre: 'Gerencia General', nivel: 1 }, { id: 2, nombre: 'Gerencia Comercial', nivel: 2 }, { id: 3, nombre: 'Gerencia de Servicio', nivel: 2 }],
        };
      }
      if (metodo === 'POST') aplicar(cuerpo);
      return contexto();
    },
  };

  const yo = () => PERSONAS[api.rol];
  const mia = () => st.aprobaciones.find((a) => a.correo === yo().correo);
  const listo = (a) => ['Aprobado', 'Conforme', 'NoAplica'].includes(a.estado);
  const resuelta = (t) => ['Actualizado', 'Ratificado', 'NoAplica'].includes(t.estado);
  const pasoTarea = () => Math.min(...st.tareas.filter((t) => !resuelta(t)).map((t) => t.paso), Infinity);

  function evento(mensaje) { st.actividad.unshift({ fecha: new Date().toISOString(), usuario: yo().correo, origen: 'Complemento', mensaje }); }
  function mover(paso, mensaje) { st.paso = paso; st.desde = new Date().toISOString(); evento(mensaje); }

  function acc(codigo, texto, estilo, grupo, confirmar, pide, extra = {}) {
    return Object.assign({ codigo, texto, estilo, grupo, confirmar: confirmar || null, pide: pide || null, ayuda: null, deshabilitada: null, aprobacionId: null, tareaId: null }, extra);
  }
  const pide = (tipo, etiqueta, requerido, ayuda) => ({ tipo, etiqueta, requerido, ayuda: ayuda || null });

  const sugerido = () => (st.codigo ? `${st.codigo} ${st.titulo}` : st.titulo);
  const nombreDatos = () => ({ valor: st.nombreFinal, sugerido: sugerido(), esActualizacion: st.actualizacion });

  function acciones() {
    const l = [], p = st.paso, r = api.rol;
    if (['Publicado', 'Dado_De_Baja', 'Anulado'].includes(p)) return l;
    const comp = r === 'compliance', dueno = r === 'dueno';
    if ((dueno || comp) && EDICION.includes(p))
      l.push(acc('cerrarTicket', 'Cerrar el ticket', 'peligro', 'ticket',
        'La revisión y el ticket quedan anulados. Este archivo se conserva en la carpeta del ticket, pero ya no sigue el flujo.',
        pide('cierre', 'Motivo', true, 'Por ejemplo: elegí otro modelo, o quería actualizar otro documento.')));
    if ((dueno || comp) && EDICION.includes(p)) {
      const pp = st.nuevo
        ? Object.assign(pide('proceso', '¿El documento describe un proceso?', true, 'Si describe un proceso, además lo revisan Procesos (diagrama) y Riesgo (matriz). Si no, sigue el flujo de aprobación común.'),
          { datos: { tieneProceso: st.tieneProceso, proceso: PROCESOS.find((x) => x.id === st.procesoId) || null, procesoPropuesto: st.procesoPropuesto, nombreFinal: nombreDatos() } })
        : pide('texto', 'Comentario para Compliance', false);
      l.push(acc('solicitar', p === 'Borrador_Usuario' ? 'Solicitar publicación' : 'Reenviar a Compliance', 'primario', 'principal',
        'El documento pasa a revisión de Compliance. Mientras tanto no lo edites.', pp));
      if (!st.nuevo) l.push(acc('ratificar', 'Ratificar vigencia sin cambios', 'neutro', 'secundaria', 'Compliance revisará que el documento siga vigente tal como está.'));
      if (!st.nuevo) l.push(acc('prorroga', 'Solicitar prórroga', 'neutro', 'secundaria', null, pide('fecha', 'Fecha comprometida', true, 'Hasta cuándo necesitas para actualizarlo.')));
      if (!st.nuevo) l.push(acc('solicitarBaja', 'Solicitar baja', 'peligro', 'secundaria', null, pide('texto', 'Motivo de la baja', true)));
    }
    if (!st.actualizacion && st.tipo === 'Publicacion' && ((dueno && EDICION.includes(p)) || comp))
      l.push(acc('nombreFinal', 'Cambiar el nombre final', 'neutro', 'secundaria', null,
        Object.assign(pide('nombre', 'Nombre final del documento', true, 'Con este nombre se guardan el Word maestro y el PDF al publicar. Este archivo es un borrador temporal.'), { datos: nombreDatos() })));
    if (comp) {
      if (st.nuevo) l.push(acc('completarFicha', 'Completar la ficha', 'primario', ['Solicitud_Publicacion', 'Revision_Compliance'].includes(p) ? 'principal' : 'secundaria',
        'Se crea la ficha del documento en ATCore (código, tipo, repositorio y gerencia). Si tiene proceso, se abre el ciclo de Procesos y Riesgo.',
        Object.assign(pide('ficha', 'Ficha del documento', true, 'Si te falta un dato, consúltalo con el solicitante antes de crearla.'), {
          datos: { titulo: st.titulo, tipoId: 2, proceso: PROCESOS.find((x) => x.id === st.procesoId) || null, procesoPropuesto: st.procesoPropuesto,
            tieneProceso: st.tieneProceso, dueno: 'Daniela Rojas', correoDueno: PERSONAS.dueno.correo, nombreFinal: nombreDatos() } })));
      if (p === 'Solicitud_Publicacion') l.push(acc('tomar', 'Tomar la revisión', 'neutro', 'principal', null, null, { ayuda: 'Marca que Compliance está revisando.' }));
      if (['Solicitud_Publicacion', 'Revision_Compliance'].includes(p)) {
        l.push(acc('formalizar', st.tipo === 'Prorroga' ? 'Aceptar prórroga' : 'Enviar a aprobadores', 'exito', 'principal',
          st.tipo === 'Prorroga' ? 'Se acepta la prórroga y el documento vuelve a edición.' : 'Se abre una ronda de aprobación con el plazo en días hábiles y se avisa a los aprobadores.',
          st.tipo === 'Prorroga' ? pide('texto', 'Observación (opcional)', false)
            : Object.assign(pide('aprobadores', 'Aprobadores', true, 'Quiénes revisan y aprueban. El documento puede afectar a otras áreas: agrega a todas las que correspondan.'),
              { datos: st.aprobaciones.map((a) => ({ correo: a.correo, nombre: a.nombre, cargo: a.grupo, rol: a.rol })) }),
          { deshabilitada: st.nuevo ? 'Documento nuevo: primero completa la ficha.' : null }));
        l.push(acc('devolver', st.tipo === 'Prorroga' ? 'Rechazar prórroga' : 'Devolver con observaciones', 'peligro', 'principal', null, pide('texto', 'Observaciones para el dueño', true)));
      }
      if (EN_APROBACION.includes(p)) {
        l.push(acc('cerrarRonda', 'Cerrar la ronda', 'neutro', 'secundaria', 'Quedará registrado si faltan conformidades.', pide('texto', 'Motivo (opcional)', false)));
        l.push(acc('devolver', 'Devolver al dueño', 'peligro', 'secundaria', null, pide('texto', 'Observaciones para el dueño', true)));
      }
      if (p !== 'Borrador_Usuario' && ['Publicacion', 'Ratificacion'].includes(st.tipo)) {
        const ok = p === 'Listo_Publicar';
        l.push(acc('publicar', st.tipo === 'Ratificacion' ? 'Ratificar vigencia' : 'Publicar documento', ok ? 'exito' : 'neutro', ok ? 'principal' : 'secundaria',
          'Se acepta el control de cambios, se escribe la carátula y ATCore genera el PDF.' + (ok ? '' : ' Ojo: aún no están todas las conformidades.'),
          pide('texto', 'Detalle de la versión (carátula)', false), { deshabilitada: st.nuevo ? 'Documento nuevo: primero completa la ficha.' : null }));
      }
      if (!st.nuevo) l.push(acc('darBaja', 'Dar de baja', 'peligro', st.tipo === 'Baja' ? 'principal' : 'secundaria', 'La normativa queda derogada (no se borra ningún archivo).', pide('texto', 'Motivo de la baja', st.tipo !== 'Baja')));
    }
    const m = mia();
    if (EN_APROBACION.includes(p) && m && ['Pendiente', 'Aprobado', 'NoAplica'].includes(m.estado)) {
      l.push(acc('aprobar', 'Revisado sin comentarios', 'exito', 'principal', null, null, { deshabilitada: m.estado === 'Aprobado' ? 'Ya lo marcaste así.' : null }));
      l.push(acc('comentar', 'Revisado con comentarios', 'primario', 'principal', 'Deja tus comentarios en el mismo Word (control de cambios o comentarios). El dueño los atenderá y te pedirá conformidad.'));
      l.push(acc('noAplica', 'No es de mi competencia', 'neutro', 'secundaria'));
    }
    if (EN_APROBACION.includes(p)) st.aprobaciones.forEach((a) => {
      if ((dueno || comp) && ['Observado', 'Reabierto'].includes(a.estado))
        l.push(acc('atender', 'Marcar como atendidos', 'primario', 'item', `Se le pedirá conformidad a ${a.nombre}.`, pide('texto', 'Respuesta (opcional)', false), { aprobacionId: a.id }));
      if ((a.correo === yo().correo || comp) && a.estado === 'Atendido') {
        l.push(acc('conforme', 'Conforme', 'exito', 'item', null, null, { aprobacionId: a.id }));
        l.push(acc('reabrir', 'Aún tengo observaciones', 'peligro', 'item', null, pide('texto', '¿Qué falta?', false), { aprobacionId: a.id }));
      }
    });
    const paso = pasoTarea();
    st.tareas.forEach((t) => {
      const puedo = comp || (r === 'procesos' && t.funcion === 'Procesos') || (r === 'riesgo' && t.funcion === 'RiesgoOperacional');
      if (!resuelta(t) && t.paso === paso && puedo && ['Proceso', 'MatrizRiesgo'].includes(t.componente)) {
        l.push(acc('tareaRatificado', 'Ratificar sin cambios', 'exito', 'item', `${t.nombre}: queda ratificado sin cambios.`, pide('texto', 'Comentario (opcional)', false), { tareaId: t.id }));
        l.push(acc('tareaActualizado', 'Actualizado', 'primario', 'item', `${t.nombre}: queda como actualizado.`, pide('texto', 'Qué cambió (opcional)', false), { tareaId: t.id }));
        l.push(acc('tareaNoAplica', 'No aplica', 'neutro', 'item', null, pide('texto', 'Por qué no aplica', true), { tareaId: t.id }));
      }
    });
    return l;
  }

  function recalcular() {
    if (!EN_APROBACION.includes(st.paso)) return;
    const obs = st.aprobaciones.some((a) => ['Observado', 'Reabierto'].includes(a.estado));
    const porConfirmar = st.aprobaciones.some((a) => a.estado === 'Atendido');
    const todos = st.aprobaciones.filter((a) => a.rol === 'aprobador').every(listo);
    const nuevo = obs ? 'Aprobadores_Comentario' : todos && !porConfirmar ? 'Listo_Publicar' : st.ronda > 1 ? 'Revision_Aprobadores_NuevaRonda' : 'Revision_Aprobadores';
    if (nuevo !== st.paso) mover(nuevo, nuevo === 'Listo_Publicar' ? 'Todos los aprobadores conformes: listo para publicar.' : nuevo === 'Aprobadores_Comentario' ? 'Hay comentarios de aprobadores por atender.' : 'Comentarios atendidos: sigue la revisión.');
  }

  function aplicar(b) {
    const a = st.aprobaciones.find((x) => x.id === b.aprobacionId);
    const t = st.tareas.find((x) => x.id === b.tareaId);
    const m = mia();
    switch (b.accion) {
      case 'nombreFinal':
        if (b.nombreFinal && b.nombreFinal !== st.nombreFinal) { evento(`Nombre final del documento: «${b.nombreFinal}».`); st.nombreFinal = b.nombreFinal; }
        break;
      case 'solicitar':
        if (!st.actualizacion && b.nombreFinal && b.nombreFinal !== st.nombreFinal) { st.nombreFinal = b.nombreFinal; evento(`Nombre final del documento: «${b.nombreFinal}».`); }
        if (st.nuevo && b.proceso) {
          st.tieneProceso = b.proceso.tieneProceso; st.procesoId = b.proceso.procesoId; st.procesoPropuesto = b.proceso.propuesto;
          evento(!st.tieneProceso ? 'Declara que el documento no describe un proceso (flujo de aprobación común).'
            : st.procesoId ? `Declara que el documento describe el proceso ${PROCESOS.find((x) => x.id === st.procesoId).codigo}.`
            : `Declara que el documento describe un proceso que aún no está en ATCore: «${st.procesoPropuesto}».`);
        }
        st.tipo = 'Publicacion'; mover('Solicitud_Publicacion', 'Pide publicar.'); break;
      case 'completarFicha': {
        const f = b.ficha;
        st.nuevo = false; st.codigo = 'PRO-0151'; st.titulo = f.titulo;
        if (f.nombreFinal) st.nombreFinal = f.nombreFinal;
        if (f.procesoId) { st.procesoId = f.procesoId; st.tieneProceso = true; st.procesoPropuesto = null; }
        let m = `Ficha creada: ${st.codigo} «${st.titulo}» (Procedimiento).`;
        if (st.procesoId) {
          st.tareas = [
            { id: 21, componente: 'Proceso', nombre: 'Diagrama del proceso', equipo: 'Procesos', funcion: 'Procesos', estado: 'Pendiente', paso: 1 },
            { id: 22, componente: 'MatrizRiesgo', nombre: 'Matriz de riesgo', equipo: 'Riesgo Operacional', funcion: 'RiesgoOperacional', estado: 'Pendiente', paso: 1 },
            { id: 23, componente: 'Procedimiento', nombre: 'Procedimiento', equipo: 'Cumplimiento', funcion: 'Cumplimiento', estado: 'Pendiente', paso: 2, documento: `${st.codigo} ${st.titulo}` },
          ];
          m += ' Se abrió el ciclo de mantención #31: Procesos revisa el diagrama y Riesgo la matriz.';
        }
        evento(m);
        break;
      }
      case 'ratificar': st.tipo = 'Ratificacion'; mover('Solicitud_Publicacion', 'Pide ratificar la vigencia sin cambios.'); break;
      case 'prorroga': st.tipo = 'Prorroga'; st.fechaCompromiso = b.fecha; st.motivo = b.texto; mover('Solicitud_Publicacion', `Pide prórroga hasta el ${b.fecha}.`); break;
      case 'solicitarBaja': st.tipo = 'Baja'; st.motivo = b.texto; mover('Solicitud_Publicacion', `Pide dar de baja: ${b.texto}`); break;
      case 'cerrarTicket':
        st.observacion = `Ticket cerrado por el solicitante: ${b.texto}`;
        if (b.cierre && b.cierre.opcion !== 'cerrar') st.reemplazo = { codigo: 'CMP-0332', url: null };
        mover('Anulado', `Ticket cerrado desde el complemento: ${b.texto}`);
        if (st.reemplazo) evento(`Se abrió el ticket ${st.reemplazo.codigo}: la copia de trabajo llegará por correo.`);
        break;
      case 'tomar': mover('Revision_Compliance', 'Compliance revisa formato, contenido y vínculos.'); break;
      case 'formalizar':
        if (st.tipo === 'Prorroga') { st.tipo = 'Publicacion'; mover('Borrador_Usuario', 'Prórroga aceptada.'); break; }
        st.ronda++;
        if (b.aprobadores) st.aprobaciones = b.aprobadores.map((x, i) => ({ id: 40 + i, nombre: x.nombre || x.correo, correo: x.correo, grupo: x.cargo, rol: x.rol, estado: 'Pendiente' }));
        else st.aprobaciones.forEach((x) => { x.estado = x.id === 2 ? 'Aprobado' : 'Pendiente'; x.comentario = null; x.respuestaEmisor = null; });
        st.plazo = new Date(Date.now() + 3 * 86400000).toISOString();
        mover(st.ronda === 1 ? 'Revision_Aprobadores' : 'Revision_Aprobadores_NuevaRonda', `Revisión formalizada (ronda ${st.ronda}).`);
        break;
      case 'devolver': st.observacion = b.texto; if (st.tipo !== 'Baja') st.tipo = 'Publicacion'; mover('Iteracion_Usuario', `Devuelto al dueño con observaciones. ${b.texto || ''}`); break;
      case 'cerrarRonda': mover('Listo_Publicar', 'Ronda cerrada por Compliance.'); break;
      case 'publicar': st.version++; mover('Publicado', `Publicación de la versión ${st.version} en curso (PDF y maestro).`); break;
      case 'darBaja': mover('Dado_De_Baja', `Normativa derogada: ${b.texto || st.motivo || 'dada de baja por Compliance'}.`); break;
      case 'aprobar': m.estado = 'Aprobado'; evento('Revisado sin comentarios.'); recalcular(); break;
      case 'comentar': m.estado = 'Observado'; m.comentario = 'Ver comentarios en el documento.'; evento('Revisado con comentarios (en el documento).'); recalcular(); break;
      case 'noAplica': m.estado = 'NoAplica'; evento('Indica que no es de su competencia.'); recalcular(); break;
      case 'atender': a.estado = 'Atendido'; a.respuestaEmisor = b.texto; evento(`Comentarios de ${a.nombre} atendidos.`); recalcular(); break;
      case 'conforme': a.estado = 'Conforme'; evento(`${a.nombre} queda conforme.`); recalcular(); break;
      case 'reabrir': a.estado = 'Reabierto'; if (b.texto) a.comentario = b.texto; evento(`${a.nombre} aún tiene observaciones.`); recalcular(); break;
      case 'tareaRatificado': case 'tareaActualizado': case 'tareaNoAplica':
        t.estado = { tareaRatificado: 'Ratificado', tareaActualizado: 'Actualizado', tareaNoAplica: 'NoAplica' }[b.accion];
        t.comentario = b.texto; t.resueltoPor = yo().nombre; t.fecha = new Date().toISOString();
        evento(`${t.nombre}: ${t.estado === 'Ratificado' ? 'ratificado sin cambios' : t.estado === 'Actualizado' ? 'actualizado' : 'no aplica'}.`);
        break;
      default: throw new Error('Acción desconocida en el demo.');
    }
  }

  function turno() {
    const total = st.aprobaciones.length, listos = st.aprobaciones.filter(listo).length;
    return ({
      Borrador_Usuario: 'Edición del dueño del documento.', Iteracion_Usuario: 'El dueño corrige según las observaciones de Compliance.',
      Solicitud_Publicacion: st.tipo === 'Prorroga' ? 'Compliance responde la prórroga.' : 'Compliance recibe la solicitud.',
      Revision_Compliance: 'Compliance revisa formato, contenido y vínculos.', Aprobadores_Comentario: 'El dueño atiende los comentarios de los aprobadores.',
      Revision_Aprobadores: `Revisan los aprobadores (${listos} de ${total} listos).`, Revision_Aprobadores_NuevaRonda: `Revisan los aprobadores (${listos} de ${total} listos).`,
      Listo_Publicar: 'Todos conformes: Compliance publica.', Publicado: 'Publicado: ATCore está generando el PDF y actualizando el maestro.',
      Dado_De_Baja: 'La normativa quedó derogada.', Anulado: 'La revisión se cerró sin publicar.',
    })[st.paso];
  }

  function etapas() {
    const i = { Borrador_Usuario: 0, Iteracion_Usuario: 0, Solicitud_Publicacion: 1, Revision_Compliance: 1, Revision_Aprobadores: 2,
      Revision_Aprobadores_NuevaRonda: 2, Aprobadores_Comentario: 2, Listo_Publicar: 3 }[st.paso] ?? 4;
    const listos = st.aprobaciones.filter(listo).length;
    const final = st.paso === 'Anulado' ? 'Anulada' : st.paso === 'Dado_De_Baja' || st.tipo === 'Baja' ? 'Baja' : st.tipo === 'Ratificacion' ? 'Ratificación' : 'Publicación';
    const det = [st.paso === 'Iteracion_Usuario' ? 'Corrección' : st.tipo !== 'Publicacion' ? TIPO[st.tipo] : null,
      st.paso === 'Revision_Compliance' ? 'En revisión' : null, st.ronda ? `Ronda ${st.ronda}: ${listos} de ${st.aprobaciones.length}` : null,
      st.paso === 'Publicado' ? `v${st.version}` : null];
    return ['Edición', 'Compliance', 'Aprobación', final].map((texto, k) => ({
      texto, detalle: det[k], estado: st.paso === 'Anulado' ? (k === 3 ? 'anulado' : 'pendiente') : k < i || (i === 4 && k === 3) ? 'hecho' : k === i || (i === 3 && k === 3) ? 'actual' : 'pendiente',
    }));
  }

  function contexto() {
    const l = acciones();
    const paso = pasoTarea();
    const roles = { dueno: ['dueno'], compliance: ['compliance'], aprobador: ['aprobador'], procesos: ['procesos'], riesgo: ['riesgo'] }[api.rol];
    // Como en ATCore: los links a la plataforma solo van para Compliance, Procesos y Riesgo.
    const interno = ['compliance', 'procesos', 'riesgo'].includes(api.rol);
    const atcore = (ruta) => (interno ? 'https://atcore.demo' + ruta : null);
    return {
      version: 2, demo: true, sello: `${st.paso}|${st.actividad.length}`, plataforma: interno ? 'https://atcore.demo' : null,
      usuario: { correo: yo().correo, nombre: yo().nombre, roles, interno },
      documento: {
        clave: 'R' + st.id, revisionId: st.id, titulo: st.titulo, codigo: st.codigo, tipoDocumento: 'Procedimiento',
        version: st.version, nuevo: st.nuevo, gerencia: 'Gerencia Comercial', solicitud: st.tipo, solicitudTexto: TIPO[st.tipo], motivo: st.motivo,
        fechaCompromiso: st.fechaCompromiso, ticket: 'CMP-0318',
        nombreFinal: { valor: st.nombreFinal, sugerido: sugerido(), efectivo: st.nombreFinal || sugerido(), esActualizacion: st.actualizacion },
        enlaces: { revision: atcore('/compliance/publicaciones/101'), ficha: atcore('/compliance/normativa/42'), ticket: atcore('/compliance/tickets/318'), pdf: null, maestro: null },
        sharePoint: { uniqueId: '6f1c2a9e-4b7d-4e21-9c3a-8d55e0b1f2a4', documentoItemId: '01ABCDEF5XDEMO7Q', documentoNombre: 'Procedimiento - Apertura de cuenta corriente digital - CMP-0318.docx' },
      },
      paso: {
        codigo: st.paso, texto: TEXTO_PASO[st.paso], tono: TONO[st.paso] || 'progreso', desde: st.desde,
        terminal: ['Publicado', 'Dado_De_Baja', 'Anulado'].includes(st.paso), observacion: st.observacion, turno: turno(), sinConformidad: false,
        archivos: st.paso === 'Publicado' ? 'Pendiente' : 'NoAplica',
      },
      etapas: etapas(),
      ronda: st.ronda ? {
        numero: st.ronda, total: st.aprobaciones.length, listos: st.aprobaciones.filter(listo).length, plazo: st.plazo,
        personas: st.aprobaciones.map((a) => Object.assign({}, a, { esYo: a.correo === yo().correo, fecha: null, acciones: l.filter((x) => x.aprobacionId === a.id) })),
      } : null,
      acciones: l.filter((x) => ['principal', 'secundaria', 'ticket'].includes(x.grupo)),
      ticket: { codigo: 'CMP-0318', estado: st.paso === 'Anulado' ? 'Anulado' : 'EnAtencion', reemplazo: st.reemplazo || null },
      expediente: {
        procesos: !st.procesoId ? [] : [{
          ...PROCESOS.find((x) => x.id === st.procesoId), linkDiagrama: 'https://signavio.demo/diagrama/' + st.procesoId, principal: true,
          asignado: 'Pablo Contreras', url: atcore('/compliance/procesos/' + st.procesoId),
          matriz: { id: 3, estado: 'EnActualizacion', version: 4, fecha: '2025-11-14', url: 'https://sharepoint.demo/riesgo/matriz-7.xlsx', responsable: 'Rocío Vega' },
        }],
        ciclo: !st.tareas.length ? null : {
          id: 21, proceso: 'Apertura de cuenta corriente digital', fechaLimite: new Date(Date.now() + 12 * 86400000).toISOString().slice(0, 10),
          total: st.tareas.length, resueltas: st.tareas.filter(resuelta).length, url: atcore('/compliance/mantencion/21'),
          tareas: st.tareas.map((t) => Object.assign({}, t, {
            estadoTexto: { Pendiente: 'Pendiente', Ratificado: 'Ratificado sin cambios', Actualizado: 'Actualizado', NoAplica: 'No aplica' }[t.estado],
            habilitada: !resuelta(t) && t.paso === paso, resuelta: resuelta(t), acciones: l.filter((x) => x.tareaId === t.id),
          })),
        },
        aviso: !st.procesoId && st.tieneProceso && st.procesoPropuesto
          ? `El solicitante indicó el proceso «${st.procesoPropuesto}», que aún no está en ATCore. Procesos debe crearlo; Compliance lo vincula al completar la ficha.`
          : st.tieneProceso === false ? 'El solicitante indicó que el documento no describe un proceso: sigue el flujo de aprobación común, sin Procesos ni Riesgo.'
          : st.procesoId && !st.tareas.length && st.nuevo ? 'El ciclo de Procesos y Riesgo se abre cuando Compliance completa la ficha del documento.' : null,
      },
      actividad: st.actividad.slice(0, 8),
      caratula: st.paso === 'Publicado' ? {
        titulo: 'Apertura de cuenta corriente digital', codigo: 'PRO-0142', version: String(st.version), gerencia: 'Gerencia Comercial',
        aprobador: 'Comité de Riesgo', detalleVersion: 'Incorpora validación biométrica', colDuenos: 'Subgerencia de Onboarding',
        colAprobadores: 'Subgerencia de Onboarding, Gerencia Comercial, Gerencia de Riesgo',
      } : null,
    };
  }

  return api;
})();

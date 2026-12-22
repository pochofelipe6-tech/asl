// WALL-E (/wall-e): estudia los datos de cada módulo (los mismos que usan sus páginas, con la misma copia en el navegador),
// aprende por su cuenta qué es lo normal en cada cifra (src/shared/sora-autoestudio.ts), responde con el motor de
// src/shared/sora.ts y guarda en /api/sora/memoria lo que le enseñan y lo que aprende por su cuenta de las conversaciones.
import { porId } from './dom';
import { consultarEstados, crear, formatoMomento, pedirComplementos, pedirDatos, plural } from './inventario-comun';
import { filasInventario } from '../shared/inventario';
import { aplicarComplementos } from '../shared/formatos-carga';
import { documentosEstibas } from '../shared/estibas';
import type { ColumnasEstibas } from '../shared/estibas';
import { filasBajas } from '../shared/bajas';
import type { ColumnasBajas } from '../shared/bajas';
import { filasWip } from '../shared/wip';
import type { ColumnasWip } from '../shared/wip';
import { filasFms, listaMontacargas } from '../shared/ofe';
import type { CambioMontacargas, ColumnasFms } from '../shared/ofe';
import { EJEMPLOS, aprenderDeReformulacion, hoyEnColombia, responder, textoDia } from '../shared/sora';
import type { Aprendizaje, Consulta, Contexto, Ensenanza, Memoria, Respuesta, ResumenModulo, Tabla, VistaCualquiera } from '../shared/sora';
import { estudiarOperacion } from '../shared/sora-autoestudio';
import { GLOSARIO, PAGINAS, vistaBajas, vistaEstibas, vistaInventario, vistaOfe, vistaWip } from '../shared/sora-modulos';
import { prepararSubida } from './subida-sora';
import { leerResumenes, pedirGuardado } from './sora-resumenes';
import { LIMITES_CLAUDE, borradorLocal, contextoDeDatos, pideClaude, sinAutoria, type TurnoClaude } from '../shared/sora-claude';
import { NOMBRE_GRUPO, TITULO_ANALISIS, estadoModulo, explicarResumenLocal, preguntaExplicarResumen, textoResumen } from '../shared/sora-explicacion';
import { abrirResumen, type VentanaResumen } from './walle-resumen';

const mensajes = porId('soMensajes');
const formulario = porId<HTMLFormElement>('soForm');
const campo = porId<HTMLTextAreaElement>('soPregunta');
const estadoTexto = porId('soEstado');

// ---------- Datos de cada módulo ----------

type Estado = 'cargando' | 'listo' | 'vacio' | 'error';
interface Leido { vista: VistaCualquiera; version: string; registros: number; hasta: number | null }
interface Modulo { id: string; nombre: string; ruta: string; leer: () => Promise<Leido | null>; version: () => Promise<string>; estado: Estado; detalle: string; vista: VistaCualquiera | null; actual: string }

async function estadoDe(ruta: string): Promise<Record<string, { creado_en?: string } | null | undefined>> {
  const r = await fetch(ruta);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudo consultar.');
  return cuerpo;
}
const ultima = (creado: string) => `última carga ${formatoMomento.format(new Date(creado))}`;
const leido = (vista: VistaCualquiera, version: string, creado: string): Leido => {
  vista.carga = ultima(creado);
  let max = -Infinity;
  for (const f of vista.filas) { const d = vista.dia(f); if (d > max) max = d; }
  return { vista, version, registros: vista.filas.length, hasta: Number.isFinite(max) ? max : null };
};

/** Un módulo que se lee con /api/<mod>/estado (campo «clave») y /api/<mod>/datos/<tipo>. */
function simple<C>(id: string, nombre: string, ruta: string, clave: string, datos: string, almacen: string, armar: (c: C) => VistaCualquiera): Modulo {
  const version = async () => (await estadoDe(`/api/${id}/estado`))[clave]?.creado_en ?? '';
  return {
    id, nombre, ruta, estado: 'cargando', detalle: 'Estudiando…', vista: null, actual: '', version,
    leer: async () => {
      const v = await version();
      if (!v) return null;
      return leido(armar(await pedirGuardado<C>(`/api/${id}/datos/${datos}`, v, almacen)), v, v);
    },
  };
}

const firmaInventario = (e: Awaited<ReturnType<typeof consultarEstados>>) => [e.inventario?.creado_en ?? '', ...Object.values(e.complementos).map(c => c?.creado_en ?? '')].join('|');
const MODULOS: Modulo[] = [
  {
    id: 'inventario', nombre: 'Inventario Regional Norte', ruta: '/inventario', estado: 'cargando', detalle: 'Estudiando…', vista: null, actual: '',
    version: async () => firmaInventario(await consultarEstados()),
    leer: async () => {
      const estados = await consultarEstados();
      const c = estados.inventario;
      if (!c) return null;
      const [inventario, complementos] = await Promise.all([pedirDatos(c), pedirComplementos(estados)]);
      return leido(vistaInventario(aplicarComplementos(filasInventario(inventario), complementos)), firmaInventario(estados), c.creado_en);
    },
  },
  simple<ColumnasEstibas>('estibas', 'Control de estibas', '/estibas', 'estibas', 'estibas', 'estibas-datos', c => vistaEstibas(documentosEstibas(c))),
  simple<ColumnasBajas>('bajas', 'Bajas', '/bajas', 'bajas', 'bajas', 'bajas-datos', c => vistaBajas(filasBajas(c))),
  simple<ColumnasWip>('wip', 'Seguimiento WIP', '/wip', 'wip', 'wip', 'wip-datos', c => vistaWip(filasWip(c))),
  {
    id: 'ofe', nombre: 'OFE', ruta: '/ofe', estado: 'cargando', detalle: 'Estudiando…', vista: null, actual: '',
    version: async () => (await estadoDe('/api/ofe/estado')).fms?.creado_en ?? '',
    leer: async () => {
      const v = (await estadoDe('/api/ofe/estado')).fms?.creado_en ?? '';
      if (!v) return null;
      const [datos, cambios] = await Promise.all([pedirGuardado<ColumnasFms>('/api/ofe/datos/fms', v, 'ofe-datos'), pedirCambiosMontacargas()]);
      return leido(vistaOfe(filasFms(datos, listaMontacargas(cambios))), v, v);
    },
  },
];
async function pedirCambiosMontacargas(): Promise<CambioMontacargas[]> {
  try {
    const r = await fetch('/api/ofe/montacargas', { signal: AbortSignal.timeout(20_000) });
    if (!r.ok) return [];
    const cuerpo = await r.json() as { cambios?: CambioMontacargas[] };
    return Array.isArray(cuerpo.cambios) ? cuerpo.cambios : [];
  } catch { return []; }
}

/** Las vistas listas, en el orden de los módulos (el motor prefiere las primeras si una palabra está en varias). */
let vistas: VistaCualquiera[] = [];
const armarVistas = () => { vistas = MODULOS.flatMap(m => (m.vista ? [m.vista] : [])); };

async function estudiar(m: Modulo): Promise<void> {
  m.estado = 'cargando'; m.detalle = 'Estudiando…'; pintarModulos();
  try {
    const r = await m.leer();
    if (!r) { m.estado = 'vacio'; m.detalle = 'Aún no tiene datos cargados'; m.vista = null; m.actual = ''; }
    else {
      m.estado = 'listo'; m.vista = r.vista; m.actual = r.version;
      m.detalle = `${plural(r.registros, 'registro', 'registros')}${r.hasta !== null ? ` · hasta ${textoDia(r.hasta)}` : ''}`;
    }
  } catch (error) {
    m.estado = 'error'; m.vista = null;
    m.detalle = error instanceof TypeError ? 'Sin conexión' : (error as Error).message || 'No se pudo leer';
  }
  armarVistas();
  pintarModulos();
}
/** Lo que WALL-E aprendió por su cuenta de los datos (se recalcula con cada carga nueva). */
let aprendizaje: Aprendizaje | null = null;
const respiro = () => new Promise(r => setTimeout(r, 30));
async function aprender(nuevos: string[] | null) {
  datosClaude = null;
  estadoTexto.textContent = 'Estudiando la operación día por día para aprender qué es lo normal…';
  await respiro();
  try { aprendizaje = estudiarOperacion(vistas, hoyEnColombia()); } catch (error) { console.error(error); aprendizaje = null; }
  pintarEstado();
  pintarSeguimiento();
  pintarAprendido();
  contarEstudio(nuevos);
  void repasarPendientes();
}
let estudio: Promise<void> = Promise.resolve();
function estudiarTodo(): Promise<void> {
  estudio = Promise.all(MODULOS.map(estudiar)).then(() => aprender(null));
  return estudio;
}
/** Lo principal de los demás módulos (T1, IF, Forecast, Preventas…): se trae solo al pedir el resumen general (sora-resumenes.ts). */
let resumenes: ResumenModulo[] = [];
/** Si alguien subió datos nuevos, se vuelven a estudiar (al volver a la pestaña y cada 10 minutos). */
async function revisarNovedades() {
  if (document.hidden) return;
  await estudio;
  const cambiados: Modulo[] = [];
  await Promise.all(MODULOS.map(async m => { try { if ((await m.version()) !== m.actual) cambiados.push(m); } catch { /* Se revisa la próxima vez. */ } }));
  if (!cambiados.length) return;
  estudio = Promise.all(cambiados.map(estudiar)).then(() => aprender(cambiados.map(m => m.nombre)));
}
document.addEventListener('visibilitychange', () => void revisarNovedades());
setInterval(() => void revisarNovedades(), 10 * 60 * 1000);

// ---------- Panel ----------

function pintarModulos() {
  const lista = porId('soModulos');
  lista.replaceChildren(...MODULOS.map(m => {
    const li = crear('li');
    const luz = crear('span', 'so-luz');
    luz.dataset.estado = m.estado;
    luz.setAttribute('aria-hidden', 'true');
    const enlace = crear('a', '', m.nombre);
    enlace.href = m.ruta;
    li.append(luz, enlace, crear('small', '', m.detalle));
    return li;
  }));
}
function pintarEstado() {
  const listos = MODULOS.filter(m => m.estado === 'listo');
  const registros = listos.reduce((s, m) => s + (m.vista?.filas.length ?? 0), 0);
  estadoTexto.textContent = listos.length
    ? `Estudié ${plural(listos.length, 'módulo', 'módulos')} · ${plural(registros, 'registro', 'registros')}${aprendizaje ? ` · aprendí por mi cuenta lo normal de ${plural(aprendizaje.patrones.length, 'cifra', 'cifras')}` : ''}. Pregúntame lo que quieras.`
    : 'Todavía no encuentro datos cargados en la app.';
}
/** Lo que aprendió por su cuenta: primero lo que hay que revisar, después tendencias y patrones. */
function pintarAprendido() {
  const caja = porId('soAprendido');
  const a = aprendizaje;
  if (!a || !a.hallazgos.length) { caja.replaceChildren(crear('p', 'so-vacio', a ? 'Aún no hay suficientes días de datos para aprender patrones.' : 'Aprendo apenas termine de estudiar.')); return; }
  const alertas = a.hallazgos.filter(h => h.nivel === 'alerta');
  const otras = a.hallazgos.filter(h => h.nivel !== 'alerta' && h.tipo !== 'rango' && h.ambito === null);
  const resumen = crear('p', 'so-aprendido-resumen', `Estudié por mi cuenta ${a.cifras.toLocaleString('es-CO')} cifras y aprendí lo normal de ${a.patrones.length.toLocaleString('es-CO')}. ${alertas.length ? `Noté ${plural(alertas.length, 'cosa', 'cosas')} para revisar.` : 'Nada fuera de lo normal.'}`);
  const lineas = [...alertas.slice(0, 5), ...otras.slice(0, 3)].map(h => { const p = crear('p', '', h.texto); p.dataset.nivel = h.nivel; return p; });
  const todo = crear('button', 'so-chip', 'Ver todo lo que aprendí');
  todo.type = 'button';
  todo.addEventListener('click', () => void preguntar('¿Qué aprendiste?'));
  caja.replaceChildren(resumen, ...lineas, todo);
}
/** Cuenta en la conversación lo que aprendió (al empezar o cuando llegan datos nuevos). */
function contarEstudio(nuevos: string[] | null) {
  const a = aprendizaje;
  if (!a || !a.patrones.length) return;
  const alertas = a.hallazgos.filter(h => h.nivel === 'alerta');
  if (!nuevos) {
    try { if (sessionStorage.getItem('sora-contado')) return; sessionStorage.setItem('sora-contado', '1'); } catch { /* Se cuenta igual. */ }
    decir({
      titulo: 'Terminé de estudiar',
      texto: [
        `Revisé por mi cuenta ${a.cifras.toLocaleString('es-CO')} cifras, día por día y CD por CD, y aprendí qué es lo normal en ${a.patrones.length.toLocaleString('es-CO')} de ellas.`,
        alertas.length ? `Noté ${plural(alertas.length, 'cosa', 'cosas')} fuera de lo normal. La más importante: ${alertas[0].texto}` : 'No noté nada fuera de lo normal.',
      ],
      sugerencias: ['¿Algo raro?', '¿Qué aprendiste?', '¿Cómo vamos?'],
    });
  } else {
    decir({ titulo: 'Llegaron datos nuevos', texto: [`Estudié lo nuevo de ${nuevos.join(', ')} y actualicé lo que sé.`, ...(alertas.length ? [`Lo más importante ahora: ${alertas[0].texto}`] : [])], sugerencias: ['¿Algo raro?', '¿Cómo vamos?'] });
  }
}
function pintarSeguimiento() {
  const caja = porId('soSeguimiento');
  const bloques: HTMLElement[] = [];
  for (const v of vistas) {
    let lineas: ReturnType<NonNullable<VistaCualquiera['seguimiento']>> = [];
    try { lineas = v.seguimiento?.() ?? []; } catch { /* Un módulo con datos raros no tumba el resto. */ }
    if (!lineas.length) continue;
    bloques.push(crear('h3', '', v.nombre));
    for (const l of lineas) { const p = crear('p', '', l.texto); p.dataset.nivel = l.nivel ?? 'info'; bloques.push(p); }
  }
  caja.replaceChildren(...(bloques.length ? bloques : [crear('p', 'so-vacio', 'Sin datos para hacer seguimiento.')]));
}

// ---------- Memoria (lo que enseñan) ----------

let memoria: Memoria = { ensenanzas: [], pendientes: [] };
let pendienteEnCurso = '';
const TIPO: Record<Ensenanza['tipo'], string> = { dato: 'Dato', sinonimo: 'Sinónimo', respuesta: 'Respuesta' };
const fechaCorta = (iso: string) => formatoMomento.format(new Date(iso));

async function leerMemoria() {
  try {
    const r = await fetch('/api/sora/memoria');
    if (r.status === 401) { location.replace('/'); return; }
    const cuerpo = await r.json().catch(() => ({}));
    if (r.ok && cuerpo.memoria) memoria = cuerpo.memoria;
  } catch { /* Sin memoria por ahora: responde con lo que sabe de fábrica. */ }
  pintarMemoria();
  void estudio.then(repasarPendientes);
}
/** Las preguntas que no supo y que ya sabe responder (por datos nuevos o por lo que aprendió) salen de la lista solas. */
let repasando = false;
async function repasarPendientes() {
  if (repasando || !vistas.length || !memoria.pendientes.length) return;
  repasando = true;
  try {
    const ctx = contexto(null);
    const resueltas = memoria.pendientes.filter(p => {
      try { const r = responder(p.pregunta, ctx); return !r.noEntendida && !r.desconocidas?.length && r.consulta !== undefined; } catch { return false; }
    });
    for (const p of resueltas) await cambiarMemoria({ accion: 'quitar-pendiente', pregunta: p.pregunta });
    if (resueltas.length) {
      decir({ titulo: 'Aprendí a responder', texto: [`Ya sé responder ${resueltas.length === 1 ? 'una pregunta' : `${resueltas.length} preguntas`} que antes no entendía. Toca una para ver la respuesta.`], sugerencias: resueltas.slice(0, 5).map(p => p.pregunta) }, 'so-aprendio');
    }
  } finally { repasando = false; }
}
async function cambiarMemoria(cambio: Record<string, unknown>): Promise<string | null> {
  try {
    const r = await fetch('/api/sora/memoria', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(cambio) });
    if (r.status === 401) { location.replace('/'); return 'La sesión terminó.'; }
    const cuerpo = await r.json().catch(() => ({}));
    if (!r.ok) return cuerpo.error || 'No pude guardarlo.';
    memoria = cuerpo.memoria;
    pintarMemoria();
    return null;
  } catch { return 'Sin conexión: no pude guardarlo en mi memoria.'; }
}
function pintarMemoria() {
  const lista = porId('soEnsenanzas');
  const ens = memoria.ensenanzas.slice(0, 40);
  lista.replaceChildren(...(ens.length ? ens.map(e => {
    const li = crear('li');
    li.append(crear('span', 'so-tipo', TIPO[e.tipo]), document.createTextNode(e.tipo === 'dato' ? e.texto : e.tipo === 'sinonimo' ? `«${e.tema}» = «${e.texto}»` : `«${e.tema}» → ${e.texto}`));
    li.append(crear('small', '', `${e.usuario} · ${fechaCorta(e.fecha)}`));
    const acciones = crear('div', 'so-lista-acciones');
    const borrar = crear('button', '', 'Olvidar');
    borrar.type = 'button';
    borrar.addEventListener('click', async () => {
      borrar.disabled = true;
      const error = await cambiarMemoria({ accion: 'borrar', id: e.id });
      if (error) { borrar.disabled = false; decir({ texto: [error] }, 'so-error'); }
    });
    acciones.append(borrar);
    li.append(acciones);
    return li;
  }) : [crear('li', '', 'Todavía nada. ¡Enséñame algo!')]));
  const pend = porId('soPendientes');
  pend.replaceChildren(...(memoria.pendientes.length ? memoria.pendientes.slice(0, 20).map(p => {
    const li = crear('li', '', p.pregunta);
    li.append(crear('small', '', `${p.usuario} · ${fechaCorta(p.fecha)}`));
    const acciones = crear('div', 'so-lista-acciones');
    const ensenar = crear('button', '', 'Enseñar la respuesta');
    ensenar.type = 'button';
    ensenar.addEventListener('click', () => {
      pendienteEnCurso = p.pregunta;
      campo.value = `si te preguntan «${p.pregunta}» responde `;
      ajustarCampo();
      campo.focus();
      campo.setSelectionRange(campo.value.length, campo.value.length);
    });
    const quitar = crear('button', '', 'Quitar');
    quitar.type = 'button';
    quitar.addEventListener('click', () => void cambiarMemoria({ accion: 'quitar-pendiente', pregunta: p.pregunta }));
    acciones.append(ensenar, quitar);
    li.append(acciones);
    return li;
  }) : [crear('li', '', 'Ninguna por ahora.')]));
}

// ---------- Conversación ----------

/** Dentro del chat flotante de otra página (/wall-e?burbuja): los enlaces abren en la página de afuera. */
const enBurbuja = document.documentElement.classList.contains('so-modo-burbuja');
function avatar() {
  const a = crear('span', 'so-avatar');
  a.setAttribute('aria-hidden', 'true');
  const cara = crear('img');
  cara.src = '/img/wall-e/cara.png';
  cara.alt = '';
  a.append(cara);
  return a;
}
function bajar() { mensajes.scrollTop = mensajes.scrollHeight; }

function tabla(t: Tabla): HTMLElement {
  const caja = crear('div', 't1-tabla-caja');
  const tab = crear('table', 't1-tabla');
  const cabeza = crear('tr');
  t.columnas.forEach((c, i) => { const th = crear('th', t.numericas[i] ? 'num' : '', c); th.scope = 'col'; cabeza.append(th); });
  tab.createTHead().append(cabeza);
  const cuerpo = tab.createTBody();
  const MAX = 60;
  const fila = (valores: string[], cel: 'td' | 'th' = 'td') => { const tr = crear('tr'); valores.forEach((v, i) => tr.append(crear(cel, t.numericas[i] ? 'num' : '', v))); return tr; };
  t.filas.slice(0, MAX).forEach(f => cuerpo.append(fila(f)));
  if (t.pie) tab.createTFoot().append(fila(t.pie, 'th'));
  caja.append(tab);
  if (t.filas.length > MAX) {
    const mas = crear('button', 'so-chip', `Ver las ${t.filas.length} filas`);
    mas.type = 'button';
    mas.addEventListener('click', () => { t.filas.slice(MAX).forEach(f => cuerpo.append(fila(f))); mas.remove(); });
    const envoltura = crear('div');
    envoltura.append(caja, mas);
    return envoltura;
  }
  return caja;
}

// ---------- La conversación sigue al cambiar de módulo (se guarda en esta pestaña) ----------

type Guardado = { yo: string } | { sora: Pick<Respuesta, 'titulo' | 'valor' | 'texto' | 'tabla' | 'enlace' | 'sugerencias'>; clase: string };
const HISTORIAL = 'walle-historial';
let historial: Guardado[] = (() => { try { const h = JSON.parse(sessionStorage.getItem(HISTORIAL) ?? '[]'); return Array.isArray(h) ? h as Guardado[] : []; } catch { return []; } })();
function guardar(g: Guardado) {
  historial.push(g);
  historial = historial.slice(-40);
  try { sessionStorage.setItem(HISTORIAL, JSON.stringify(historial)); }
  catch { historial = historial.slice(-10); try { sessionStorage.setItem(HISTORIAL, JSON.stringify(historial)); } catch { /* Sin espacio: no se guarda. */ } }
}
const recortar = (r: Respuesta): Extract<Guardado, { sora: unknown }>['sora'] => ({
  titulo: r.titulo, valor: r.valor, texto: r.texto, enlace: r.enlace, sugerencias: r.sugerencias,
  tabla: r.tabla ? { ...r.tabla, filas: r.tabla.filas.slice(0, 200) } : undefined,
});
/** La página donde está el usuario (la de afuera, si WALL-E está en el chat flotante). */
function paginaActual(): string {
  try { const l = (window.top ?? window).location; return `${l.pathname}${l.hash}`; } catch { return location.pathname; }
}
/** Lleva a otra página de la app (la de afuera si está en el chat flotante; el chat sigue abierto allá). */
function irA(ruta: string) {
  try { sessionStorage.setItem('sora-chat', 'abierto'); } catch { /* Igual navega. */ }
  try { (window.top ?? window).location.assign(ruta); } catch { location.assign(ruta); }
}

// ---------- Claude (src/server/sora-claude.ts) ----------
// Lo que el motor no supo (o supo a medias) y las preguntas abiertas se las piensa Claude con los datos de la app. Si el
// servidor no tiene la clave de la API, la cuenta está en pausa o se llegó al tope del día, no se vuelve a intentar en esta visita.
let sinClaude = false;
void fetch('/api/sora/claude').then(r => (r.ok ? r.json() : { activo: false })).then((c: { activo?: unknown }) => { if (c.activo !== true) sinClaude = true; }).catch(() => undefined);
/** Los datos para Claude: se arman una vez por estudio (se vacían cuando llegan datos nuevos). */
let datosClaude: string | null = null;

/** La conversación reciente en texto, sin errores ni quién enseñó qué. */
function turnosParaClaude(g: readonly Guardado[]): TurnoClaude[] {
  const turnos = g.filter(x => 'yo' in x || x.clase !== 'so-error').map((x): TurnoClaude => ('yo' in x
    ? { rol: 'usuario', texto: x.yo }
    : { rol: 'walle', texto: sinAutoria([x.sora.titulo, x.sora.valor, ...x.sora.texto, ...(x.sora.tabla?.filas.slice(0, 15).map(f => f.join(' | ')) ?? [])].filter(Boolean).join('\n')) }))
    .map(t => ({ ...t, texto: t.texto.trim().slice(0, LIMITES_CLAUDE.turno) }))
    .filter(t => t.texto);
  return turnos.slice(-LIMITES_CLAUDE.turnos);
}

/** El nombre de la página donde está el usuario (también con la pestaña en la dirección: /inventario#seg-dia). */
const nombrePagina = (aqui: string | undefined) => {
  if (!aqui) return '';
  const p = PAGINAS.find(x => x.ruta === aqui) ?? PAGINAS.find(x => !x.ruta.includes('#') && x.ruta === aqui.split('#')[0]);
  return (p?.nombre ?? '').slice(0, LIMITES_CLAUDE.aqui);
};

/** Los resúmenes de los demás módulos (T1, IF, Forecast, Preventas…), al día (leerResumenes guarda 10 minutos). */
async function resumenesAlDia(): Promise<void> {
  const leidos = await Promise.race([leerResumenes(hoyEnColombia()).catch(() => null), new Promise<null>(res => setTimeout(() => res(null), resumenes.length ? 2500 : 6000))]);
  if (leidos?.length && JSON.stringify(leidos) !== JSON.stringify(resumenes)) { resumenes = leidos; datosClaude = null; }
}

/** Le pregunta a Claude por el servidor. null si no hay clave, se acabó el tope, falla o la respuesta es rara. */
async function pedirClaude(cuerpo: { pregunta: string; conversacion: TurnoClaude[]; ctx: Contexto; local: { texto: string; entendida: boolean } }): Promise<{ texto: string[]; sabe: boolean } | null> {
  await resumenesAlDia();
  datosClaude ??= contextoDeDatos({ ...cuerpo.ctx, resumenes });
  const r = await fetch('/api/sora/claude', {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, signal: AbortSignal.timeout(35_000),
    body: JSON.stringify({
      pregunta: cuerpo.pregunta.slice(0, LIMITES_CLAUDE.pregunta), conversacion: cuerpo.conversacion, contexto: datosClaude,
      hoy: textoDia(cuerpo.ctx.hoy), aqui: nombrePagina(cuerpo.ctx.aqui), local: cuerpo.local,
    }),
  });
  if (r.status === 401) { location.replace('/'); return null; }
  const c = await r.json().catch(() => ({})) as { ok?: unknown; texto?: unknown; sabe?: unknown; codigo?: unknown };
  if (c.codigo === 'SIN_CLAVE' || c.codigo === 'NO_DISPONIBLE' || c.codigo === 'LIMITE_DIA') { sinClaude = true; return null; }
  const texto = (Array.isArray(c.texto) ? c.texto : []).filter((x): x is string => typeof x === 'string' && !!x.trim()).slice(0, 10);
  return r.ok && c.ok === true && texto.length ? { texto, sabe: c.sabe !== false } : null;
}

/** La respuesta pensada por Claude, o null: entonces queda la del motor. "fallo": el motor tuvo un error con esta pregunta. */
async function pensarConClaude(pregunta: string, charla: readonly Guardado[], local: Respuesta, ctx: Contexto, fallo = false): Promise<Respuesta | null> {
  try {
    const c = await pedirClaude({
      pregunta, conversacion: turnosParaClaude(charla), ctx,
      local: fallo ? { texto: '', entendida: false } : { texto: borradorLocal(local), entendida: !local.noEntendida && !local.desconocidas?.length && !local.consulta?.sinEntender.length },
    });
    if (!c) return null;
    // Si el motor sí calculó el dato (aunque no entendiera una muletilla como «regálame»), la cifra y la tabla siguen
    // saliendo de él; Claude lo explica.
    const conDato = !fallo && !!local.consulta && !local.noEntendida && !!(local.valor || local.tabla);
    return {
      titulo: conDato ? local.titulo : undefined,
      valor: conDato ? local.valor : undefined,
      tabla: conDato ? local.tabla : undefined,
      texto: [...c.texto, ...(conDato ? local.texto.filter(x => x.startsWith('Fuente:')) : [])],
      enlace: local.consulta ? local.enlace : undefined,
      sugerencias: local.sugerencias,
      voz: c.texto.join(' ').replace(/•\s*/g, '').slice(0, 700),
      consulta: local.consulta,
      desconocidas: local.desconocidas,
      noEntendida: c.sabe ? undefined : local.noEntendida,
    };
  } catch (error) { console.error(error); return null; }
}

// ---------- El resumen de la operación a pantalla completa (src/client/walle-resumen.ts) ----------
/** Donde va la ventana: la página de afuera si WALL-E está en el chat flotante (mismo origen), para cubrir toda la pantalla. */
function documentoDeAfuera(): Document {
  try { return enBurbuja && window.top && window.top !== window ? window.top.document : document; } catch { return document; }
}
/** Lo que queda en el chat cuando el resumen (de la operación, de Warehouse o de Service Level) se abrió en grande. */
function avisoResumen(r: Respuesta): Respuesta {
  const d = r.detalleResumen!;
  const revisar = d.modulos.filter(m => estadoModulo(m) === 'revisar').length;
  const de = d.grupo ? NOMBRE_GRUPO[d.grupo] : 'la operación';
  return {
    titulo: `Resumen de ${de}`,
    texto: [`Te lo abrí en grande: ${d.modulos.length === 1 ? '1 módulo' : `${d.modulos.length} módulos`}${d.grupo ? '' : ', primero Warehouse y después Service Level,'} con sus indicadores y mis recomendaciones; ${revisar ? `${revisar === 1 ? '1 tiene' : `${revisar} tienen`} algo para revisar` : 'nada urgente para revisar'}.`],
    sugerencias: r.sugerencias,
  };
}
/**
 * Abre el resumen grande con la explicación completa de WALL-E (y la dice enseguida si se pidió hablando). Si hay clave, el
 * análisis de Claude se agrega al final cuando llega. false: no abrió.
 */
function abrirResumenGrande(r: Respuesta, ctx: Contexto, hablarlo: boolean): boolean {
  const detalle = r.detalleResumen;
  if (!detalle?.modulos.length) return false;
  const local = explicarResumenLocal(detalle);
  const decirTexto = (texto: string) => { void hablar({ texto: [texto], voz: texto.replace(/•\s*/g, '') }); };
  let ventana: VentanaResumen;
  try { ventana = abrirResumen(documentoDeAfuera(), { fecha: textoDia(ctx.hoy), detalle, explicacion: local }, { escuchar: decirTexto, callar }); }
  catch (error) { console.error(error); return false; }
  if (hablarlo) decirTexto(local.join(' '));
  if (sinClaude) return true;
  ventana.pensando(true);
  void pedirClaude({ pregunta: preguntaExplicarResumen(detalle), conversacion: [], ctx, local: { texto: textoResumen(detalle), entendida: true } })
    .catch(() => null)
    .then(c => {
      ventana.pensando(false);
      if (c && ventana.abierta()) ventana.ponerExplicacion([...local, TITULO_ANALISIS, ...c.texto]);
    });
  return true;
}

/** En el chat flotante: si la página de afuera ya lo cerró (la respuesta de Claude puede tardar), no habla. */
const chatCerrado = () => { try { return enBurbuja && !!(window.frameElement as HTMLElement | null)?.closest('[hidden]'); } catch { return false; } };

/** Pinta una respuesta de WALL-E (y la guarda en la conversación, salvo al repintar lo guardado). */
function decir(r: Respuesta, clase = '', guardarla = true): HTMLElement {
  if (guardarla) guardar({ sora: recortar(r), clase });
  const art = crear('article', `so-msg so-sora ${clase}`.trim());
  const burbuja = crear('div', 'so-burbuja');
  if (r.titulo) burbuja.append(crear('p', 'so-titulo', r.titulo));
  if (r.valor) burbuja.append(crear('p', 'so-valor', r.valor));
  r.texto.forEach((t, i) => burbuja.append(crear('p', r.valor || i > 0 ? 'so-nota' : '', t)));
  if (r.tabla) burbuja.append(tabla(r.tabla));
  const acciones = crear('div', 'so-acciones');
  if (r.enlace) { const a = crear('a', 't1-boton-sec', r.enlace.texto); a.href = r.enlace.ruta; if (enBurbuja) a.target = '_top'; acciones.append(a); }
  if (acciones.childElementCount) burbuja.append(acciones);
  if (r.sugerencias?.length) {
    const sug = crear('div', 'so-sugerencias');
    for (const s of r.sugerencias) {
      const b = crear('button', 'so-chip', s);
      b.type = 'button';
      b.addEventListener('click', () => void preguntar(s));
      sug.append(b);
    }
    burbuja.append(sug);
  }
  art.append(avatar(), burbuja);
  mensajes.append(art);
  bajar();
  return art;
}
function decirYo(texto: string, guardarla = true) {
  if (guardarla) guardar({ yo: texto });
  const art = crear('article', 'so-msg so-yo');
  const b = crear('div', 'so-burbuja');
  b.append(crear('p', '', texto));
  art.append(b);
  mensajes.append(art);
  bajar();
}
function pensando(): HTMLElement {
  const art = crear('article', 'so-msg so-sora so-pensando');
  const b = crear('div', 'so-burbuja');
  const puntos = crear('span', 'so-puntos');
  puntos.append(crear('i'), crear('i'), crear('i'));
  const t = crear('span', '', 'Pensando…');
  b.append(puntos, t);
  art.append(avatar(), b);
  mensajes.append(art);
  bajar();
  return art;
}

let previa: Consulta | null = null;
let ocupada = false;
const contexto = (anterior: Consulta | null): Contexto => ({ vistas, glosario: GLOSARIO, memoria, hoy: hoyEnColombia(), previa: anterior, estudio: aprendizaje, paginas: PAGINAS, esAdmin, aqui: paginaActual(), resumenes });
/** Si el usuario es administrador (para llevarlo a Usuarios). */
let esAdmin = false;
void fetch('/api/me').then(r => (r.ok ? r.json() : null)).then((u: { rol?: string } | null) => { esAdmin = u?.rol === 'administrador'; }).catch(() => undefined);
/** La última pregunta con palabras que no entendió: si la reformulan enseguida, aprende por su cuenta qué querían decir. */
let fallida: { pregunta: string; desconocidas: string[]; momento: number } | null = null;
/** Lo que se pidió mientras WALL-E pensaba (un chip, una pregunta dictada): se responde al terminar. */
let enEspera: { texto: string; porVoz: boolean } | null = null;
async function preguntar(texto: string) {
  const pregunta = texto.trim();
  if (!pregunta) return;
  if (ocupada) { enEspera = { texto: pregunta, porVoz: siguientePorVoz }; siguientePorVoz = false; return; }
  ocupada = true;
  const porVoz = siguientePorVoz;
  siguientePorVoz = false;
  callar();
  // La conversación de antes (sin esta pregunta), por si se la piensa Claude.
  const charla = historial.slice(-12);
  decirYo(pregunta);
  campo.value = '';
  ajustarCampo();
  const espera = pensando();
  try {
    // «Abre inventario» no necesita los datos: se responde enseguida (con un filtro como «de Corozal», sí: se esperan).
    const sinDatos = responder(pregunta, { ...contexto(previa), vistas: [] });
    // Subir archivos tampoco necesita los datos.
    if ((!sinDatos.ir || sinDatos.ir.esperar) && !sinDatos.subir) {
      if (MODULOS.some(m => m.estado === 'cargando')) espera.querySelector('span:last-child')!.textContent = 'Termino de estudiar los datos y te respondo…';
      await estudio;
    }
    // «Dame un resumen»: también lo de los demás módulos (T1, IF, Forecast, Preventas…).
    if (sinDatos.resumen) {
      espera.querySelector('span:last-child')!.textContent = 'Reviso todos los módulos y te hago el resumen…';
      resumenes = await leerResumenes(hoyEnColombia()).catch(() => resumenes);
      datosClaude = null;
    }
    // Un respiro para que se vea que piensa (y no se congele la página con datos grandes).
    await new Promise(r => setTimeout(r, 180));
    let r: Respuesta;
    let fallo = false;
    const ctx = contexto(previa);
    try { r = responder(pregunta, ctx); }
    catch (error) { console.error(error); fallo = true; r = { titulo: 'Me enredé', texto: ['No pude calcular eso. Prueba a preguntarlo de otra forma.'] }; }
    // «Sube el ZEXI»: los busca en Descargas y los deja listos para Carga de datos.
    if (r.subir) {
      espera.querySelector('span:last-child')!.textContent = r.texto[0];
      try { r = await prepararSubida(r.subir.tipos, r.subir.diaDelMes); }
      catch (error) { console.error(error); r = { titulo: 'Subir archivos', texto: ['No pude traer los archivos de Descargas. Reintenta en un momento.'] }; }
    }
    // Lo que el motor no supo (o supo a medias) y las preguntas abiertas («¿por qué…?») se las piensa Claude con los datos
    // de la app. Las acciones las hace siempre el motor de aquí; sin clave o si algo falla, queda su respuesta.
    let deClaude = false;
    const accionLocal = !!(sinDatos.ir || sinDatos.subir || sinDatos.ensenanza || sinDatos.olvidar);
    if (!sinClaude && (fallo ? !accionLocal : pideClaude(pregunta, r))) {
      espera.querySelector('span:last-child')!.textContent = 'Lo pienso bien y te respondo…';
      const pensada = await pensarConClaude(pregunta, charla, r, ctx, fallo);
      if (pensada) { r = pensada; deClaude = true; }
    }
    espera.remove();
    previa = r.consulta ?? previa;
    // La voz se decide con el estado de este momento (la respuesta pudo tardar): ni con el chat cerrado, ni con la pestaña
    // oculta, ni con el micrófono escuchando.
    const hablarYa = (porVoz || leerEnVoz) && !chatCerrado() && !document.hidden && !escuchando;
    // El resumen general se abre en grande, con los indicadores y la explicación (que es la que se dice en voz alta); en el
    // chat queda solo un aviso corto con el botón para volver a abrirlo. Si la ventana no abre, va el resumen en el chat.
    const resumenGrande = !!(r.resumen && r.detalleResumen?.modulos.length) && abrirResumenGrande(r, ctx, hablarYa);
    const art = decir(resumenGrande ? avisoResumen(r) : r, r.ensenanza || r.olvidar ? 'so-aprendio' : deClaude ? 'so-claude' : '');
    const dicho = hablarYa && !resumenGrande ? hablar(r) : Promise.resolve();
    if (resumenGrande) {
      const respuesta = r;
      const boton = crear('button', 't1-boton-sec', 'Abrir el resumen otra vez');
      boton.type = 'button';
      boton.addEventListener('click', () => abrirResumenGrande(respuesta, ctx, false));
      const burbuja = art.querySelector('.so-burbuja')!;
      const acciones = burbuja.querySelector('.so-acciones') ?? burbuja.appendChild(crear('div', 'so-acciones'));
      acciones.prepend(boton);
    }
    if (r.ir) {
      // Que alcance a decir «Te llevo a…» (sin esperar más de 2 segundos).
      const destino = r.ir.ruta;
      void Promise.race([dicho, new Promise(res => setTimeout(res, 2000))]).then(() => irA(destino));
    }
    // ¿Es la misma pregunta de antes dicha con otras palabras? Entonces aprende por su cuenta el sinónimo.
    let solo: { tema: string; texto: string } | null = null;
    if (fallida && Date.now() - fallida.momento < 5 * 60_000) {
      try { solo = aprenderDeReformulacion(fallida, pregunta, r, ctx); } catch (error) { console.error(error); }
    }
    const antes = fallida;
    fallida = r.desconocidas?.length && !r.ensenanza && !r.olvidar ? { pregunta, desconocidas: r.desconocidas, momento: Date.now() } : null;
    let error: string | null = null;
    if (r.ensenanza) { error = await cambiarMemoria({ accion: 'ensenar', ...r.ensenanza, resuelve: pendienteEnCurso }); pendienteEnCurso = ''; }
    else if (r.olvidar) error = await cambiarMemoria({ accion: 'olvidar', tema: r.olvidar });
    else if (r.noEntendida) void cambiarMemoria({ accion: 'pendiente', pregunta });
    if (error) { art.classList.remove('so-aprendio'); decir({ texto: [error] }, 'so-error'); }
    if (solo && antes) {
      const fallo = await cambiarMemoria({ accion: 'ensenar', tipo: 'sinonimo', tema: solo.tema, texto: solo.texto, sola: true, resuelve: antes.pregunta });
      if (!fallo) decir({ titulo: 'Aprendí por mi cuenta', texto: [`Entendí que «${solo.tema}» quiere decir «${solo.texto}». La próxima vez te entiendo a la primera.`, `Si no es así, escríbeme «olvida ${solo.tema}».`] }, 'so-aprendio');
    }
  } finally {
    espera.remove();
    ocupada = false;
    // En el chat flotante no se le quita el foco a la página de afuera si el usuario siguió trabajando allá.
    if (document.hasFocus()) campo.focus();
    const siguiente = enEspera;
    enEspera = null;
    if (siguiente) { siguientePorVoz = siguiente.porVoz; void preguntar(siguiente.texto); }
  }
}

// ---------- Voz: dictar la pregunta y oír la respuesta ----------

// El reconocimiento de voz del navegador (Chrome y Edge lo traen; otros no, y entonces no se muestra el micrófono).
interface ResultadoVoz { readonly isFinal: boolean; readonly 0: { transcript: string } }
interface Reconocedor {
  lang: string; interimResults: boolean; continuous: boolean; maxAlternatives: number;
  start(): void; stop(): void;
  onstart: (() => void) | null; onend: (() => void) | null;
  onresult: ((e: { resultIndex: number; results: ArrayLike<ResultadoVoz> }) => void) | null;
  onerror: ((e: { error: string }) => void) | null;
}
const navegador = window as unknown as { SpeechRecognition?: new () => Reconocedor; webkitSpeechRecognition?: new () => Reconocedor };
const ClaseReconocedor = navegador.SpeechRecognition ?? navegador.webkitSpeechRecognition ?? null;
const botonVoz = porId<HTMLButtonElement>('soVoz');
const sintesis = 'speechSynthesis' in window ? window.speechSynthesis : null;
const botonLeer = porId<HTMLButtonElement>('soLeer');
/** Si WALL-E dice en voz alta todas sus respuestas (se recuerda en este navegador; por defecto, sí). */
let leerEnVoz = sintesis !== null && (() => { try { return localStorage.getItem('sora-voz') !== 'no'; } catch { return true; } })();
function pintarLeer() {
  botonLeer.setAttribute('aria-pressed', String(leerEnVoz));
  botonLeer.setAttribute('aria-label', leerEnVoz ? 'Silenciar las respuestas en voz alta' : 'Activar las respuestas en voz alta');
  botonLeer.title = leerEnVoz ? 'WALL-E te responde en voz alta (toca para silenciarlo)' : 'WALL-E está en silencio (toca para que te responda en voz alta)';
}
if (!sintesis) botonLeer.hidden = true;
else {
  pintarLeer();
  botonLeer.addEventListener('click', () => {
    leerEnVoz = !leerEnVoz;
    try { localStorage.setItem('sora-voz', leerEnVoz ? 'si' : 'no'); } catch { /* Sin almacenamiento: vale para esta visita. */ }
    if (!leerEnVoz) callar();
    pintarLeer();
  });
}
let escuchando: Reconocedor | null = null;
/** Si la próxima pregunta llegó hablando (entonces la respuesta también se dice en voz alta). */
let siguientePorVoz = false;

function escuchar() {
  if (!ClaseReconocedor) return;
  callar();
  const rec = new ClaseReconocedor();
  rec.lang = 'es-CO';
  rec.interimResults = true;
  rec.continuous = false;
  rec.maxAlternatives = 1;
  let dicho = '';
  const ayuda = campo.placeholder;
  const marcar = (activo: boolean) => {
    botonVoz.classList.toggle('so-escuchando', activo);
    botonVoz.setAttribute('aria-pressed', String(activo));
    botonVoz.setAttribute('aria-label', activo ? 'Dejar de escuchar' : 'Hablarle a WALL-E');
    botonVoz.title = activo ? 'Te escucho… toca para terminar' : 'Hablarle a WALL-E';
    campo.placeholder = activo ? 'Te escucho… habla ahora' : ayuda;
  };
  rec.onstart = () => marcar(true);
  rec.onresult = e => {
    let parcial = '';
    for (let i = e.resultIndex; i < e.results.length; i++) {
      const r = e.results[i];
      if (r.isFinal) dicho += r[0].transcript; else parcial += r[0].transcript;
    }
    campo.value = `${dicho}${parcial}`.trim();
    ajustarCampo();
  };
  rec.onerror = e => {
    if (e.error === 'not-allowed' || e.error === 'service-not-allowed') decir({ titulo: 'Sin micrófono', texto: ['No tengo permiso para usar el micrófono. Permítelo en el candado de la barra de direcciones y vuelve a tocar el micrófono.'] }, 'so-error');
    else if (e.error === 'no-speech') decir({ texto: ['No te escuché. Toca el micrófono y habla cuando se ponga rojo.'] });
    else if (e.error === 'audio-capture') decir({ texto: ['No encuentro un micrófono conectado.'] }, 'so-error');
    else if (e.error !== 'aborted') decir({ texto: ['No pude usar la voz ahora. Escríbeme la pregunta.'] }, 'so-error');
  };
  rec.onend = () => {
    escuchando = null;
    marcar(false);
    const t = dicho.trim();
    if (t) { siguientePorVoz = true; void preguntar(t); }
  };
  escuchando = rec;
  try { rec.start(); } catch { escuchando = null; marcar(false); }
}
if (ClaseReconocedor) botonVoz.addEventListener('click', () => { if (escuchando) escuchando.stop(); else escuchar(); });
else botonVoz.hidden = true;

/** Cómo se dice en voz alta: «HL» son hectolitros, «$1,5 M» son millones de pesos… */
function paraVoz(t: string): string {
  return t
    .replace(/\$\s?([\d.,]+)\s?M\b/g, '$1 millones de pesos')
    .replace(/\$\s?([\d.,]+)/g, '$1 pesos')
    .replace(/WALL-E/g, 'Uoli')
    .replace(/\bHL\b/g, 'hectolitros')
    .replace(/\bpts\b/g, 'puntos')
    .replace(/−/g, 'menos ')
    .replace(/\s*·\s*/g, ', ')
    .replace(/[«»"]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}
/** La mejor voz en español que tenga el equipo: primero las naturales de Colombia y México (Edge), luego las de Google. */
let vozElegida: SpeechSynthesisVoice | null = null;
function elegirVoz() {
  const voces = (sintesis?.getVoices() ?? []).filter(v => /^es/i.test(v.lang));
  const puntos = (v: SpeechSynthesisVoice) => (/natural|online/i.test(v.name) ? 8 : 0) + (/google/i.test(v.name) ? 5 : 0)
    + (/^es[-_]CO/i.test(v.lang) ? 4 : /^es[-_](MX|US|419)/i.test(v.lang) ? 3 : 0)
    + (/gonzalo|jorge|alvaro|raul|pablo|google/i.test(v.name) ? 2 : 0);
  vozElegida = voces.sort((a, b) => puntos(b) - puntos(a))[0] ?? null;
}
/** Lo que dice de una respuesta: el encabezado (si no se repite), la cifra y la explicación principal. */
function textoHablado(r: Respuesta): string {
  if (r.voz) return paraVoz(r.voz);
  const utiles = r.texto.filter(t => !t.startsWith('Fuente:') && !t.startsWith('No tuve en cuenta'));
  const cuerpo = r.valor ? [r.valor, utiles[0] ?? ''] : utiles.slice(0, r.tabla ? 1 : 2);
  const titulo = r.titulo && !cuerpo.some(t => t.toLowerCase().startsWith(r.titulo!.toLowerCase())) ? r.titulo : '';
  return paraVoz([titulo, ...cuerpo].filter(Boolean).join('. '));
}
/** Dice la respuesta en voz alta, frase por frase (así Chrome no la corta en las largas). Termina cuando acaba de hablar. */
function hablar(r: Respuesta): Promise<void> {
  if (!sintesis) return Promise.resolve();
  const texto = textoHablado(r);
  if (!texto) return Promise.resolve();
  let terminar: () => void = () => undefined;
  const fin = new Promise<void>(res => { terminar = res; });
  sintesis.cancel();
  if (!vozElegida) elegirVoz();
  const frases = texto.split(/(?<=[.!?;])\s+/).filter(Boolean);
  frases.forEach((f, i) => {
    const dicho = new SpeechSynthesisUtterance(f);
    dicho.lang = vozElegida?.lang ?? 'es-CO';
    if (vozElegida) dicho.voice = vozElegida;
    dicho.rate = 1.03;
    if (i === 0) dicho.onstart = () => botonLeer.classList.add('so-hablando');
    if (i === frases.length - 1) { dicho.onend = () => { botonLeer.classList.remove('so-hablando'); terminar(); }; dicho.onerror = dicho.onend; }
    sintesis.speak(dicho);
  });
  return fin;
}
function callar() { sintesis?.cancel(); botonLeer.classList.remove('so-hablando'); }
// Las voces se cargan después de abrir la página.
if (sintesis) { elegirVoz(); sintesis.addEventListener('voiceschanged', elegirVoz); }
// Al cerrar el chat o cambiar de pestaña, se calla.
document.addEventListener('visibilitychange', () => { if (document.hidden) callar(); });
window.addEventListener('message', e => { if (e.origin === location.origin && (e.data as { sora?: string } | null)?.sora === 'callar') callar(); });

function ajustarCampo() {
  campo.style.height = 'auto';
  campo.style.height = `${Math.min(campo.scrollHeight, 160)}px`;
}
campo.addEventListener('input', ajustarCampo);
campo.addEventListener('keydown', e => {
  if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); formulario.requestSubmit(); }
});
formulario.addEventListener('submit', e => { e.preventDefault(); escuchando?.stop(); void preguntar(campo.value); });
// En el chat flotante el campo es angosto: una ayuda corta.
if (enBurbuja) campo.placeholder = 'Pregúntame o dime «abre…»';
// En el chat flotante, Escape lo cierra (lo hace la página de afuera).
if (enBurbuja) document.addEventListener('keydown', e => { if (e.key === 'Escape') parent.postMessage({ sora: 'cerrar' }, location.origin); });

// ---------- Inicio ----------

if (historial.length) {
  for (const g of historial) { if ('yo' in g) decirYo(g.yo, false); else decir(g.sora, g.clase, false); }
} else decir({
  titulo: 'Hola, soy WALL-E',
  texto: [
    'Soy tu asistente más insano. Estoy estudiando por mi cuenta los datos de la app: inventario, ocupación, cobertura, tránsitos, estibas, bajas, WIP y OFE. Aprendo qué es lo normal en cada CD y te aviso lo que se sale.',
    'Pregúntame como le preguntarías a una persona. Si no te entiendo, dímelo de otra forma y aprendo por mi cuenta.',
  ],
  sugerencias: EJEMPLOS.slice(0, 5),
});
pintarModulos();
void leerMemoria();
void estudiarTodo();
campo.focus();

// Módulo Forecast (Service Level): el «5. Forecast Diario 2026» de la jefa con sus cuatro hojas como pestañas (FRC Día,
// Validación diaria, CuboW y TD Cubo W), los datos de cada hoja y sus 11 tablas dinámicas con los filtros, segmentadores
// y orden del Excel. Se sube el libro completo, o cada semana el CuboW, y la semana se pasa al FRC Día desde TD Cubo W
// (como lo hace la jefa). Lectura y cálculos: src/shared/forecast.ts; aquí solo se dibuja. Tema, usuario y salida:
// modulos.ts.
import { porId } from './dom';
import { comprimir } from './alta-base-datos';
import { SIN_CONEXION, consultarEstados, crear, pedirBaseDatos } from './inventario-comun';
import { hojaExcel } from './hoja-excel';
import type { ColumnaHoja, EstiloCelda } from './hoja-excel';
import { diaDeIso, fechaDeDia } from '../shared/t1';
import { maestrosBaseDatos } from '../shared/base-datos';
import { maestrosIf } from '../shared/if-cd';
import {
  COLUMNAS_CUBO, COLUMNAS_FRC, COLUMNAS_VALIDACION, SEGMENTADORES, TABLAS_FORECAST, calcularTabla, claveDato, frcSemanalDe,
  fuenteCubo, fuenteFrc, fuentePlana, fuenteValidacion, itemsDe, juntarForecast, leerArchivoForecast, pasaFiltro,
  pasarSemanaAFrc, semanaDe, semanaIso, semanasCubo, tdCuboW, textoPagina,
} from '../shared/forecast';
import type {
  ColumnasForecast, Dato, Filtro, Fuente, FilaTabla, HojaForecast, LecturaForecast, MaestrosForecast, ResultadoTabla,
  TablaForecast, TdCuboW,
} from '../shared/forecast';

// ---------- Formatos ----------

const formatoFecha = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' });
const fecha = (dia: number) => formatoFecha.format(fechaDeDia(dia));
const formatoMomento = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
const miles = (n: number) => n.toLocaleString('es-CO');
/** Formato de las tablas dinámicas del libro (_-* #,##0_-;…;"-"): enteros con miles y «-» para el cero. */
const entero = (n: number) => { const r = Math.round(n); return n === 0 ? '-' : r === 0 ? '0' : r.toLocaleString('es-CO'); };
/** Las cifras de los datos de la hoja (formato General): hasta 4 decimales. */
const decimal = (n: number) => n.toLocaleString('es-CO', { maximumFractionDigits: 4 });
const plural = (n: number, uno: string, varios: string) => `${miles(n)} ${n === 1 ? uno : varios}`;
const textoDato = (campo: string, d: Dato | null | undefined) => (d === null || d === undefined ? '' : campo === 'Fecha' && typeof d === 'number' ? fecha(d) : String(d));
const hoyComoDia = () => { const a = new Date(); return Math.round(Date.UTC(a.getFullYear(), a.getMonth(), a.getDate()) / 86_400_000) + 25_569; };
const NOMBRE_HOJA: Readonly<Record<string, string>> = { 'frc dia': 'FRC Día', 'validacion diaria': 'Validación diaria', cubow: 'CuboW' };

const SVG = 'http://www.w3.org/2000/svg';
function icono(trazo: string): SVGSVGElement {
  const svg = document.createElementNS(SVG, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('aria-hidden', 'true');
  const p = document.createElementNS(SVG, 'path');
  p.setAttribute('d', trazo);
  svg.append(p);
  return svg;
}
const FLECHA = 'm6 9 6 6 6-6';
const EMBUDO = 'M3.5 5h17l-6.5 7.6V19l-4 2v-8.4z';

// ---------- Estado ----------

interface Carga { id: string; filas: number; desde: string | null; hasta: string | null; archivo: string; usuario_nombre: string; creado_en: string; cargas: number }
let carga: Carga | null = null;
let columnas: ColumnasForecast | null = null;
let fuentes: { frc: Fuente; validacion: Fuente; cubo: Fuente } | null = null;
let hoja: HojaForecast = 'frc';
/** Lo elegido en los segmentadores de cada hoja (null = todos). */
const segmentos: Record<'frc' | 'tdcubo', Record<string, Dato[] | null>> = { frc: {}, tdcubo: {} };
/** Filtros cambiados en la página, por tabla y campo (null = sin filtro). */
const cambios = new Map<string, Record<string, Filtro | null>>();
/** Lo buscado en los datos de cada hoja. */
const busquedas: Record<string, string> = {};
/** Tablas ya calculadas con unos filtros (cambian solo con los datos o los filtros). */
const calculadas = new Map<string, ResultadoTabla>();
let cargando: Promise<void> | null = null;
let ocupado = false;

const progreso = porId('fcProgreso');
const progresoTexto = porId('fcProgresoTexto');
const resumen = porId('fcResumen');
function avance(texto: string, tipo: '' | 'ok' | 'error' = '') { progreso.hidden = !texto; progreso.dataset.tipo = tipo; progresoTexto.textContent = texto; }

// ---------- Datos ----------

const ALMACEN = 'forecast-datos';
const RUTA_DATOS = '/api/forecast/datos/forecast';
const urlDatos = (c: Pick<Carga, 'creado_en'>) => `${RUTA_DATOS}?v=${encodeURIComponent(c.creado_en)}`;
const abrirAlmacen = async () => ('caches' in window ? caches.open(ALMACEN).catch(() => null) : null);
async function guardarCopia(url: string, respuesta: Response) {
  const almacen = await abrirAlmacen();
  if (!almacen) return;
  try {
    for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === RUTA_DATOS) await almacen.delete(vieja);
    await almacen.put(url, respuesta);
  } catch { /* Sin espacio para la copia: la página funciona igual. */ }
}
async function pedirDatos(c: Carga): Promise<ColumnasForecast> {
  const url = urlDatos(c);
  const guardada = await (await abrirAlmacen())?.match(url).catch(() => undefined);
  if (guardada) { try { return await guardada.json() as ColumnasForecast; } catch { /* Copia dañada: se descarga de nuevo. */ } }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) { const cuerpo = await respuesta.json().catch(() => ({})); throw new Error(cuerpo.error || 'No se pudo consultar el forecast.'); }
  await guardarCopia(url, respuesta.clone());
  return respuesta.json() as Promise<ColumnasForecast>;
}

function prepararDatos(c: ColumnasForecast) {
  columnas = c;
  fuentes = { frc: fuenteFrc(c), validacion: fuenteValidacion(c), cubo: fuenteCubo(c) };
  calculadas.clear();
  // Segmentadores como los deja la jefa: la semana en curso (o la última que haya) y todos los centros.
  const semanas = itemsDe(fuentes.frc, 'Semana') as number[];
  const actual = semanaIso(hoyComoDia());
  if (!segmentos.frc.Semana || !segmentos.frc.Semana.every(s => semanas.includes(s as number))) segmentos.frc.Semana = semanas.length ? [semanas.includes(actual) ? actual : semanas[semanas.length - 1]] : null;
  segmentos.frc.Centro ??= null;
  const delCubo = semanasCubo(c);
  if (!segmentos.tdcubo.Semana || !delCubo.includes(segmentos.tdcubo.Semana[0] as number)) segmentos.tdcubo.Semana = delCubo.length ? [delCubo.includes(actual) ? actual : delCubo[delCubo.length - 1]] : null;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const respuesta = await fetch('/api/forecast/estado');
      if (respuesta.status === 401) { location.replace('/'); return; }
      const estado = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) throw new Error(estado.error || 'No se pudo consultar el forecast.');
      carga = estado.forecast ?? null;
      pintarCarga();
      if (!carga) { columnas = null; fuentes = null; mostrarVacio(true); resumen.textContent = 'Aún no hay forecast guardado: sube el «5. Forecast Diario 2026».'; return; }
      resumen.textContent = 'Cargando el forecast…';
      prepararDatos(await pedirDatos(carga));
      mostrarVacio(false);
      pintarResumen();
      pintar();
    } catch (error) {
      resumen.dataset.tipo = 'error';
      resumen.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    } finally {
      document.body.classList.remove('t1-cargando');
      cargando = null;
    }
  })();
  return cargando;
}

function pintarCarga() {
  porId('fcHeroDatos').textContent = carga
    ? `Guardado: ${plural(carga.filas, 'fila', 'filas')} de FRC Día${carga.desde && carga.hasta ? ` del ${fecha(diaIso(carga.desde))} al ${fecha(diaIso(carga.hasta))}` : ''} · última carga: ${carga.archivo}, por ${carga.usuario_nombre || 'sin nombre'} el ${formatoMomento.format(new Date(carga.creado_en))}`
    : 'Sin datos cargados';
}
const diaIso = (iso: string) => { const [a, m, d] = iso.split('-').map(Number); return Math.round(Date.UTC(a, m - 1, d) / 86_400_000) + 25_569; };
function pintarResumen() {
  if (!columnas) return;
  const c = columnas;
  delete resumen.dataset.tipo;
  const rango = (dias: readonly number[]) => { if (!dias.length) return ''; let a = Infinity, b = -Infinity; for (const d of dias) { if (d < a) a = d; if (d > b) b = d; } return ` del ${fecha(a)} al ${fecha(b)}`; };
  const semanas = semanasCubo(c);
  resumen.textContent = [
    `FRC Día: ${plural(c.fecha.length, 'fila', 'filas')}${rango(c.fecha)}`,
    `Validación diaria: ${plural(c.validacion.fecha.length, 'fila', 'filas')}${rango(c.validacion.fecha)}`,
    `CuboW: ${plural(c.cubo.length, 'fila', 'filas')}${semanas.length ? ` (semana${semanas.length === 1 ? '' : 's'} ${semanas.join(', ')})` : ''}`,
  ].join(' · ');
}
function mostrarVacio(sinDatos: boolean) {
  porId('fcVacio').hidden = !sinDatos;
  porId('fcTablero').hidden = sinDatos;
}

// ---------- Pestañas ----------

const DESCRIPCION: Readonly<Record<HojaForecast, string>> = {
  frc: 'El forecast de cada día por CD y SKU (A:N) y sus 7 tablas dinámicas. De aquí salen el FRC del 1.1 (BUSCARV por CD & SKU & Fecha) y el FRC Semanal (la tabla Semana × Llave 3).',
  validacion: 'La demanda diaria del cubo por CD y SKU, con su tabla por regional y semana. En el Excel esta hoja está oculta.',
  cubo: 'Lo que sale del cubo cada semana: hl de la semana por CD y SKU. FRC Día = hl / 6 (de lunes a sábado).',
  tdcubo: 'La semana elegida del CuboW repartida en 6 días (lunes a sábado). La lista F:I es la que se pega al final de FRC Día.',
};
const TITULO_HOJA: Readonly<Record<HojaForecast, string>> = { frc: 'FRC Día', validacion: 'Validación diaria', cubo: 'CuboW', tdcubo: 'TD Cubo W' };
const pestanas = [...porId('fcHojas').querySelectorAll<HTMLButtonElement>('[role="tab"]')];
function elegirHoja(h: HojaForecast, foco = false) {
  hoja = h;
  for (const b of pestanas) {
    const si = b.dataset.hoja === h;
    b.setAttribute('aria-selected', String(si));
    b.tabIndex = si ? 0 : -1;
    if (si && foco) b.focus();
  }
  porId('fcPanel').setAttribute('aria-labelledby', `fcTab-${h}`);
  pintar();
}
for (const b of pestanas) b.addEventListener('click', () => elegirHoja(b.dataset.hoja as HojaForecast));
porId('fcHojas').addEventListener('keydown', e => {
  const i = pestanas.findIndex(b => b.dataset.hoja === hoja);
  const j = e.key === 'ArrowRight' ? i + 1 : e.key === 'ArrowLeft' ? i - 1 : e.key === 'Home' ? 0 : e.key === 'End' ? pestanas.length - 1 : -2;
  if (j === -2) return;
  e.preventDefault();
  elegirHoja(pestanas[(j + pestanas.length) % pestanas.length].dataset.hoja as HojaForecast, true);
});

// ---------- Tablas dinámicas ----------

/** Colores de los estilos de tabla dinámica del libro (tema de Office: accent4 dorado, accent3 gris). */
const ESTILOS: Readonly<Record<TablaForecast['estilo'], { cabeza: EstiloCelda; total: EstiloCelda; sub: EstiloCelda }>> = {
  claro19: { cabeza: { fondo: '#fff2cc', texto: '#0d0d0d', negrita: true }, total: { fondo: '#fff2cc', negrita: true }, sub: { negrita: true } },
  medio12: { cabeza: { fondo: '#ffc000', texto: '#0d0d0d', negrita: true }, total: { fondo: '#ffe699', negrita: true }, sub: { fondo: '#fff2cc', negrita: true } },
  claro15: { cabeza: { fondo: '#d9d9d9', texto: '#0d0d0d', negrita: true }, total: { fondo: '#d9d9d9', negrita: true }, sub: { fondo: '#f2f2f2', negrita: true } },
  claro18: { cabeza: { fondo: '#ededed', texto: '#0d0d0d', negrita: true }, total: { fondo: '#ededed', negrita: true }, sub: { negrita: true } },
  medio1: { cabeza: { fondo: '#404040', texto: '#ffffff', negrita: true }, total: { fondo: '#d9d9d9', negrita: true }, sub: { negrita: true } },
};

/** La semana de TD Cubo W que se está viendo (el segmentador de esa hoja), con su lista F:I. */
let tdActual: TdCuboW | null = null;
function tdDeHoja(): TdCuboW | null {
  const s = segmentos.tdcubo.Semana;
  if (!columnas || !s || s.length !== 1) return null;
  if (tdActual?.semana !== s[0]) tdActual = tdCuboW(columnas, s[0] as number);
  return tdActual;
}
function fuenteDe(t: TablaForecast): Fuente | null {
  if (!fuentes) return null;
  if (t.fuente === 'plana') { const td = tdDeHoja(); return td ? fuentePlanaDe(td) : null; }
  return fuentes[t.fuente];
}
const planas = new WeakMap<TdCuboW, Fuente>();
function fuentePlanaDe(td: TdCuboW): Fuente { let f = planas.get(td); if (!f) { f = fuentePlana(td.plana); planas.set(td, f); } return f; }

/** Los filtros de la tabla: los del Excel, lo cambiado en la página y los segmentadores conectados. */
function filtrosDe(t: TablaForecast): Record<string, Filtro | null | undefined> {
  const r: Record<string, Filtro | null | undefined> = { ...t.filtros, ...(cambios.get(t.id) ?? {}) };
  const seg = t.hoja === 'frc' || t.hoja === 'tdcubo' ? segmentos[t.hoja] : {};
  for (const campo of t.segmentadores ?? []) { const s = seg[campo]; r[campo] = s ? { solo: s } : null; }
  return r;
}
function calcular(t: TablaForecast, f: Fuente, filtros: Record<string, Filtro | null | undefined>): ResultadoTabla {
  const clave = `${t.id}|${t.fuente === 'plana' ? tdDeHoja()?.semana : ''}|${JSON.stringify(filtros)}`;
  let r = calculadas.get(clave);
  if (!r) { r = calcularTabla(f, t, filtros, columnas?.ordenExcel?.[t.id]); calculadas.set(clave, r); }
  return r;
}
/** Resumen de un filtro para los botones de los campos de filas: «Todas», el elemento o «n de m». */
function resumenFiltro(f: Fuente, campo: string, filtro: Filtro | null | undefined): string {
  if (!filtro) return 'Todas';
  const todos = itemsDe(f, campo);
  const claves = new Set(('solo' in filtro ? filtro.solo : filtro.sin).map(claveDato));
  const visibles = todos.filter(d => pasaFiltro(filtro, d, claves));
  if (visibles.length === todos.length) return 'Todas';
  return visibles.length === 1 ? textoDato(campo, visibles[0]) : `${miles(visibles.length)} de ${miles(todos.length)}`;
}

/** Ancho de una columna (caracteres de Excel) por lo que muestra: hasta 40 en las de nombres y 16 en las de cifras. */
function ancho(titulo: string, textos: Iterable<string>, tope: number): number {
  let n = Math.max(4, ...titulo.split(/\s+/).map(p => p.length));
  let k = 0;
  for (const t of textos) { if (t.length > n) n = t.length; if (++k > 4000) break; }
  return Math.min(tope, n * 1.15 + 2);
}

function vistaTabla(t: TablaForecast): HTMLElement {
  const seccion = crear('section', 'cd-bloque in-tabla-hoja fc-tabla');
  seccion.setAttribute('aria-label', t.titulo);
  const cabeza = crear('div', 'cd-bloque-cabeza');
  cabeza.append(crear('h4', undefined, t.titulo), crear('p', undefined, `${t.nombre} · ${t.rango}`));
  seccion.append(cabeza);
  const f = fuenteDe(t);
  if (!f) { seccion.append(crear('p', 'xl-vacia', 'Elige una semana en el segmentador.')); return seccion; }
  const filtros = filtrosDe(t);
  if (t.pagina.length) seccion.append(areaPagina(t, f, filtros));
  seccion.append(filtrosFilas(t, f, filtros));
  const r = calcular(t, f, filtros);
  const estilo = ESTILOS[t.estilo];
  const etiqueta = (fila: FilaTabla, k: number) => (fila.total === k ? `Total ${textoDato(t.filas[k], fila.etiquetas[k])}` : textoDato(t.filas[k], fila.etiquetas[k]));
  const sub = (fila: FilaTabla) => (fila.total !== undefined ? estilo.sub : undefined);
  const cols: ColumnaHoja<FilaTabla>[] = t.filas.map((campo, k) => ({
    titulo: campo, cabeza: estilo.cabeza, alinear: 'izquierda' as const, celda: sub, valor: (fila: FilaTabla) => etiqueta(fila, k),
    ancho: ancho(campo, (function* () { for (const fila of r.filas) yield etiqueta(fila, k); })(), 40),
  }));
  cols.push({
    titulo: t.valor.titulo, cabeza: estilo.cabeza, alinear: 'derecha', celda: sub, valor: fila => entero(fila.valor),
    ancho: ancho(t.valor.titulo, [entero(r.total)], 16),
  });
  const pie = r.vacia ? undefined : { valores: ['Total general', ...t.filas.slice(1).map(() => ''), entero(r.total)], estilo: estilo.total };
  seccion.append(hojaExcel<FilaTabla>({ titulo: t.titulo, columnas: cols, filas: r.filas, pie, letras: false, fijas: Math.min(1, t.filas.length), clase: 'xl-dinamica fc-xl', vacia: 'Sin datos con estos filtros.' }));
  return seccion;
}

/** Los filtros de página, como en el Excel: el campo y lo elegido («(Todas)», un elemento o «(Varios elementos)»). */
function areaPagina(t: TablaForecast, f: Fuente, filtros: Record<string, Filtro | null | undefined>): HTMLElement {
  const caja = crear('div', 'fc-pagina');
  caja.setAttribute('role', 'group');
  caja.setAttribute('aria-label', `Filtros de ${t.titulo}`);
  for (const campo of t.pagina) {
    const valor = textoPagina(f, campo, filtros[campo], d => textoDato(campo, d));
    const b = crear('button', 'fc-pagina-valor');
    b.type = 'button';
    b.setAttribute('aria-haspopup', 'dialog');
    b.setAttribute('aria-label', `${campo}: ${valor}. Cambiar el filtro`);
    if (valor !== '(Todas)') b.classList.add('fc-activo');
    b.append(crear('span', undefined, valor), icono(FLECHA));
    b.addEventListener('click', () => abrirFiltro(b, t, f, campo, filtros[campo]));
    caja.append(crear('span', 'fc-pagina-campo', campo), b);
  }
  return caja;
}
/** Botones para filtrar los campos de filas (como la flecha de cada título de la tabla dinámica). */
function filtrosFilas(t: TablaForecast, f: Fuente, filtros: Record<string, Filtro | null | undefined>): HTMLElement {
  const caja = crear('div', 'fc-filas');
  caja.append(crear('span', 'fc-filas-titulo', 'Filtrar filas:'));
  for (const campo of t.filas) {
    const texto = resumenFiltro(f, campo, filtros[campo]);
    const b = crear('button', 'fc-filas-boton');
    b.type = 'button';
    b.setAttribute('aria-haspopup', 'dialog');
    b.classList.toggle('fc-activo', texto !== 'Todas');
    b.append(icono(EMBUDO), crear('span', undefined, `${campo}: ${texto}`));
    b.addEventListener('click', () => abrirFiltro(b, t, f, campo, filtros[campo]));
    caja.append(b);
  }
  if (cambios.has(t.id)) {
    const volver = crear('button', 'fc-filas-volver', 'Dejar como en el Excel');
    volver.type = 'button';
    volver.addEventListener('click', () => { cambios.delete(t.id); pintar(); });
    caja.append(volver);
  }
  return caja;
}

// ---------- Lista de un filtro ----------

const filtroCaja = porId('fcFiltro');
const filtroLista = porId('fcFiltroLista');
const filtroBuscar = porId<HTMLInputElement>('fcFiltroBuscar');
const filtroTodos = porId<HTMLInputElement>('fcFiltroTodos');
const filtroNota = porId('fcFiltroNota');
const MAX_LISTA = 400;
let filtroAbierto: { boton: HTMLElement; items: Dato[]; elegidos: Set<string>; inicial: string; campo: string; aplicar: (f: Filtro | null) => void } | null = null;

function abrirFiltro(boton: HTMLElement, t: TablaForecast, f: Fuente, campo: string, filtro: Filtro | null | undefined) {
  const items = itemsDe(f, campo);
  const claves = filtro ? new Set(('solo' in filtro ? filtro.solo : filtro.sin).map(claveDato)) : null;
  const elegidos = new Set(items.filter(d => !filtro || pasaFiltro(filtro, d, claves!)).map(claveDato));
  const deSegmentador = t.segmentadores?.includes(campo) && (t.hoja === 'frc' || t.hoja === 'tdcubo') ? t.hoja : null;
  filtroAbierto = {
    boton, items, elegidos, campo, inicial: [...elegidos].sort().join('\u0001'),
    aplicar: nuevo => {
      if (deSegmentador) segmentos[deSegmentador][campo] = nuevo && 'solo' in nuevo ? [...nuevo.solo] : null;
      else cambios.set(t.id, { ...(cambios.get(t.id) ?? {}), [campo]: nuevo });
      if (deSegmentador === 'tdcubo') tdActual = null;
      pintar();
    },
  };
  porId('fcFiltroTitulo').textContent = deSegmentador ? `${campo} (segmentador de la hoja)` : campo;
  filtroBuscar.value = '';
  filtroBuscar.hidden = items.length <= 10;
  pintarListaFiltro();
  filtroCaja.hidden = false;
  const r = boton.getBoundingClientRect();
  const ancho = filtroCaja.offsetWidth, alto = filtroCaja.offsetHeight;
  filtroCaja.style.left = `${Math.max(8, Math.min(r.left, innerWidth - ancho - 8))}px`;
  filtroCaja.style.top = `${r.bottom + 6 + alto > innerHeight ? Math.max(8, r.top - alto - 6) : r.bottom + 6}px`;
  (filtroBuscar.hidden ? filtroTodos : filtroBuscar).focus();
}
function visiblesFiltro(): Dato[] {
  if (!filtroAbierto) return [];
  const q = filtroBuscar.value.trim().toLowerCase();
  return q ? filtroAbierto.items.filter(d => textoDato(filtroAbierto!.campo, d).toLowerCase().includes(q)) : filtroAbierto.items;
}
function pintarListaFiltro() {
  if (!filtroAbierto) return;
  const { elegidos, campo } = filtroAbierto;
  const lista = visiblesFiltro();
  filtroLista.replaceChildren(...lista.slice(0, MAX_LISTA).map(d => {
    const et = crear('label', 't1-casilla');
    const c = crear('input');
    c.type = 'checkbox';
    c.value = claveDato(d);
    c.checked = elegidos.has(c.value);
    et.append(c, crear('span', undefined, textoDato(campo, d)));
    return et;
  }));
  filtroNota.hidden = lista.length <= MAX_LISTA;
  filtroNota.textContent = `Se ven ${miles(MAX_LISTA)} de ${miles(lista.length)}: escribe para buscar los demás.`;
  const marcados = lista.filter(d => elegidos.has(claveDato(d))).length;
  filtroTodos.checked = marcados === lista.length && lista.length > 0;
  filtroTodos.indeterminate = marcados > 0 && marcados < lista.length;
}
function cerrarFiltro(enfocar = true) {
  if (!filtroAbierto) return;
  const b = filtroAbierto.boton;
  filtroAbierto = null;
  filtroCaja.hidden = true;
  if (enfocar && b.isConnected) b.focus();
}
filtroBuscar.addEventListener('input', pintarListaFiltro);
filtroTodos.addEventListener('change', () => {
  if (!filtroAbierto) return;
  for (const d of visiblesFiltro()) { const k = claveDato(d); if (filtroTodos.checked) filtroAbierto.elegidos.add(k); else filtroAbierto.elegidos.delete(k); }
  pintarListaFiltro();
});
filtroLista.addEventListener('change', e => {
  const c = e.target as HTMLInputElement;
  if (!filtroAbierto) return;
  if (c.checked) filtroAbierto.elegidos.add(c.value); else filtroAbierto.elegidos.delete(c.value);
  pintarListaFiltro();
});
porId('fcFiltroCancelar').addEventListener('click', () => cerrarFiltro());
porId('fcFiltroAceptar').addEventListener('click', () => {
  const a = filtroAbierto;
  if (!a) return;
  if (!a.elegidos.size) { filtroNota.hidden = false; filtroNota.textContent = 'Elige al menos un elemento.'; return; }
  const cambio = [...a.elegidos].sort().join('\u0001') !== a.inicial;
  const boton = a.boton;
  const enLaTabla = boton.closest<HTMLElement>('.fc-tabla, .fc-seg')?.getAttribute('aria-label');
  cerrarFiltro(false);
  if (!cambio) { boton.focus(); return; }
  a.aplicar(a.elegidos.size === a.items.length ? null : { solo: a.items.filter(d => a.elegidos.has(claveDato(d))) });
  // El botón se volvió a dibujar: el foco vuelve a su tabla.
  if (enLaTabla) [...document.querySelectorAll<HTMLElement>('.fc-tabla, .fc-seg')].find(x => x.getAttribute('aria-label') === enLaTabla)?.querySelector<HTMLElement>('button')?.focus();
});
filtroCaja.addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); cerrarFiltro(); } });
document.addEventListener('pointerdown', e => { if (filtroAbierto && !filtroCaja.contains(e.target as Node) && !filtroAbierto.boton.contains(e.target as Node)) cerrarFiltro(false); });
// Solo si cambia el ancho: en el celular el teclado cambia el alto al escribir en el buscador de la lista.
let anchoVentana = innerWidth;
addEventListener('resize', () => { if (innerWidth !== anchoVentana) { anchoVentana = innerWidth; cerrarFiltro(false); } });

// ---------- Segmentadores ----------

/** Un segmentador como el del Excel: tocar un elemento deja solo ese; con Ctrl (o la casilla «Varios») se suman. */
function segmentador(h: 'frc' | 'tdcubo', campo: string, f: Fuente, unico: boolean): HTMLElement {
  const caja = crear('div', 'fc-seg');
  caja.setAttribute('role', 'group');
  caja.setAttribute('aria-label', `Segmentador ${campo}`);
  const elegidos = segmentos[h][campo];
  const cabeza = crear('div', 'fc-seg-cabeza');
  cabeza.append(crear('span', 'fc-seg-titulo', campo));
  const items = itemsDe(f, campo);
  const claves = new Set((elegidos ?? []).map(claveDato));
  let varios = false;
  if (!unico) {
    const casilla = crear('label', 'fc-seg-varios');
    const c = crear('input');
    c.type = 'checkbox';
    c.addEventListener('change', () => { varios = c.checked; });
    casilla.append(c, crear('span', undefined, 'Varios'));
    const limpiar = crear('button', 'fc-seg-limpiar');
    limpiar.type = 'button';
    limpiar.title = 'Borrar filtro (todos)';
    limpiar.setAttribute('aria-label', `Borrar filtro de ${campo}`);
    limpiar.disabled = !elegidos;
    limpiar.append(icono(`${EMBUDO}M15 15l5 5M20 15l-5 5`));
    limpiar.addEventListener('click', () => { segmentos[h][campo] = null; pintar(); });
    cabeza.append(casilla, limpiar);
  }
  const lista = crear('div', 'fc-seg-lista');
  for (const d of items) {
    const b = crear('button', 'fc-seg-item', textoDato(campo, d));
    b.type = 'button';
    const activo = !elegidos || claves.has(claveDato(d));
    b.setAttribute('aria-pressed', String(activo));
    b.addEventListener('click', e => {
      const k = claveDato(d);
      let nuevos: Dato[];
      if (!unico && (varios || e.ctrlKey || e.metaKey)) {
        const actuales = elegidos ? elegidos.filter(x => claveDato(x) !== k) : items.filter(x => claveDato(x) !== k);
        nuevos = elegidos && !claves.has(k) ? [...elegidos, d] : actuales;
        if (!nuevos.length) return;
      } else nuevos = [d];
      segmentos[h][campo] = !unico && nuevos.length === items.length ? null : nuevos;
      if (h === 'tdcubo') tdActual = null;
      pintar();
      [...document.querySelectorAll<HTMLElement>('.fc-seg')].find(x => x.getAttribute('aria-label') === `Segmentador ${campo}`)
        ?.querySelectorAll<HTMLButtonElement>('.fc-seg-item')[items.indexOf(d)]?.focus();
    });
    lista.append(b);
  }
  caja.append(cabeza, lista);
  return caja;
}

// ---------- Datos de cada hoja ----------

interface ColumnaDatos { titulo: string; ancho: number; derecha?: boolean; valor: (i: number) => string }
/** Los datos de la hoja tal como están (con las letras de columna del Excel), con buscador y páginas. */
function vistaDatos(id: string, titulo: string, nota: string, cols: readonly ColumnaDatos[], n: number, textoFila: (i: number) => string, letras = true): HTMLElement {
  const seccion = crear('section', 'cd-bloque fc-datos-bloque');
  seccion.setAttribute('aria-label', titulo);
  const cabeza = crear('div', 'cd-bloque-cabeza fc-datos-cabeza');
  const info = crear('p');
  const buscar = crear('label', 'bj-buscar fc-buscar');
  const entrada = crear('input');
  entrada.type = 'search';
  entrada.placeholder = 'Buscar CD, SKU, descripción o fecha';
  entrada.setAttribute('aria-label', `Buscar en ${titulo}`);
  entrada.value = busquedas[id] ?? '';
  const lupa = icono('M11 17.5a6.5 6.5 0 1 1 0-13 6.5 6.5 0 0 1 0 13zM16 16l4.5 4.5');
  lupa.classList.add('t1-ico');
  buscar.append(lupa, entrada);
  cabeza.append(crear('h4', undefined, titulo), info, buscar);
  const lugar = crear('div', 'fc-datos-tabla');
  seccion.append(cabeza, lugar);
  const columnasHoja: ColumnaHoja<number>[] = cols.map(c => ({ titulo: c.titulo, ancho: c.ancho, cabeza: { negrita: true }, alinear: c.derecha ? 'derecha' : 'izquierda', valor: c.valor }));
  const dibujar = () => {
    const q = (busquedas[id] ?? '').trim().toLowerCase();
    const filas: number[] = [];
    for (let i = 0; i < n; i++) if (!q || textoFila(i).toLowerCase().includes(q)) filas.push(i);
    info.textContent = q ? `${plural(filas.length, 'fila', 'filas')} de ${miles(n)} · ${nota}` : `${plural(n, 'fila', 'filas')} · ${nota}`;
    lugar.replaceChildren(hojaExcel<number>({ titulo, columnas: columnasHoja, filas, letras, fijas: 1, clase: 'fc-xl', vacia: q ? 'Nada coincide con lo buscado.' : 'La hoja no tiene datos.' }));
  };
  let espera = 0;
  entrada.addEventListener('input', () => { clearTimeout(espera); espera = window.setTimeout(() => { busquedas[id] = entrada.value; dibujar(); }, 250); });
  dibujar();
  return seccion;
}

function datosFrc(c: ColumnasForecast, f: Fuente): HTMLElement {
  const ANCHOS = [10, 16, 8, 6, 13, 7, 34, 11, 11, 12, 11, 10, 6, 7];
  const cols = COLUMNAS_FRC.map((titulo, k) => {
    const get = f.campo(titulo);
    const valor = titulo === 'Fecha' ? (i: number) => fecha(c.fecha[i]) : titulo === 'Forecast Día' ? (i: number) => decimal(c.valor[i]) : (i: number) => String(get(i));
    return { titulo, ancho: ANCHOS[k], derecha: ['Fecha', 'Forecast Día', 'Año', 'Semana', 'SKU'].includes(titulo), valor };
  });
  const cod = f.campo('Cód.'), sku = f.campo('SKU'), centro = f.campo('Centro'), desc = f.campo('Descripción');
  return vistaDatos('frc', 'Datos de la hoja (A:N)', `origen: ${c.origen.frc || '—'}`, cols, c.fecha.length, i => `${cod(i)} ${sku(i)} ${centro(i)} ${desc(i)} ${fecha(c.fecha[i])}`);
}
function datosValidacion(c: ColumnasForecast, f: Fuente): HTMLElement {
  const ANCHOS = [10, 10, 6, 7, 10, 10, 9, 7];
  const cols = COLUMNAS_VALIDACION.map((titulo, k) => {
    const get = f.campo(titulo);
    const valor = titulo === 'Fecha' ? (i: number) => fecha(get(i) as number) : titulo === 'hl' ? (i: number) => decimal(get(i) as number) : (i: number) => String(get(i));
    return { titulo, ancho: ANCHOS[k], derecha: ['Fecha', 'hl', 'SKU', 'Semana'].includes(titulo), valor };
  });
  const cd = f.campo('CD'), sku = f.campo('SKU'), cat = f.campo('Categoria');
  return vistaDatos('validacion', 'Datos de la hoja (A:H)', `origen: ${c.origen.validacion || '—'}`, cols, c.validacion.fecha.length, i => `${cd(i)} ${sku(i)} ${cat(i)} ${fecha(c.validacion.fecha[i])}`);
}
function datosCubo(c: ColumnasForecast, f: Fuente): HTMLElement {
  const ANCHOS = [11, 6, 5, 8, 9, 18, 6, 13, 7, 30, 10, 14, 16, 10, 11, 11];
  const cols = COLUMNAS_CUBO.map((titulo, k) => {
    const get = f.campo(titulo);
    const valor = k >= 14 ? (i: number) => decimal(get(i) as number) : (i: number) => { const d = get(i); return d === '(blanco)' ? '' : String(d); };
    return { titulo, ancho: ANCHOS[k], derecha: [1, 2, 3, 8, 14, 15].includes(k), valor };
  });
  const cd = f.campo('CD'), sku = f.campo('SKU'), desc = f.campo('SKU Desc'), dep = f.campo('Deposito'), sem = f.campo('Semana');
  return vistaDatos('cubo', 'Datos de la hoja (A:P)', `FRC Día (P) = hl / 6 · origen: ${c.origen.cubo || '—'}`, cols, c.cubo.length, i => `${cd(i)} ${sku(i)} ${desc(i)} ${dep(i)} semana ${sem(i)}`);
}
function datosPlana(td: TdCuboW): HTMLElement {
  const p = td.plana;
  const cols: ColumnaDatos[] = [
    { titulo: 'Fecha', ancho: 10, derecha: true, valor: i => fecha(p[i].fecha) },
    { titulo: 'CD', ancho: 6, valor: i => p[i].cd },
    { titulo: 'SKU', ancho: 7, derecha: true, valor: i => String(p[i].sku) },
    { titulo: 'FRC Día', ancho: 10, derecha: true, valor: i => entero(p[i].valor) },
  ];
  return vistaDatos('plana', 'Lista para FRC Día (F:I)', `semana ${td.semana}: cada día con todas las filas de B:D`, cols, p.length, i => `${p[i].cd} ${p[i].sku} ${fecha(p[i].fecha)}`, false);
}

// ---------- TD Cubo W ----------

/** G1:L1 (los 6 días) y el control O1:Q1 (total por CD × 6, suma de la lista y diferencia), como arriba de la hoja. */
function controlTdCubo(td: TdCuboW): HTMLElement {
  const caja = crear('section', 'cd-bloque fc-control');
  caja.setAttribute('aria-label', 'Días de la semana y control de TD Cubo W');
  const cabeza = crear('div', 'cd-bloque-cabeza');
  cabeza.append(crear('h4', undefined, `Semana ${td.semana}: lunes a sábado`), crear('p', undefined, 'G1:L1 y el control O1:Q1 de la hoja'));
  const cols: ColumnaHoja<null>[] = [
    ...td.dias.map((d, k) => ({ titulo: ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'][k], ancho: 10, cabeza: { negrita: true }, alinear: 'derecha' as const, valor: () => fecha(d) })),
    { titulo: 'Total por CD × 6', ancho: 14, cabeza: { negrita: true, fondo: '#fff2cc' }, alinear: 'derecha', valor: () => entero(td.totalPorSeis) },
    { titulo: 'Suma de la lista', ancho: 14, cabeza: { negrita: true, fondo: '#fff2cc' }, alinear: 'derecha', valor: () => entero(td.sumaLista) },
    { titulo: 'Diferencia', ancho: 10, cabeza: { negrita: true, fondo: '#fff2cc' }, alinear: 'derecha', valor: () => entero(Math.abs(td.totalPorSeis - td.sumaLista) < 1e-6 ? 0 : td.totalPorSeis - td.sumaLista) },
  ];
  caja.append(cabeza, hojaExcel<null>({ titulo: 'Días y control de TD Cubo W', columnas: cols, filas: [null], letras: false, clase: 'fc-xl' }));
  // Lo que ya tiene FRC Día de esos días.
  const dias = new Set(td.dias);
  let ya = 0;
  for (const d of columnas!.fecha) if (dias.has(d)) ya++;
  const nota = crear('p', 'fc-nota', ya
    ? `FRC Día ya tiene ${plural(ya, 'fila', 'filas')} de esos días${ya === td.plana.length ? ' (la semana ya está pasada).' : ': al pasar la semana se reemplazan.'}`
    : 'FRC Día aún no tiene esos días: pasa la semana para agregarlos.');
  caja.append(nota);
  return caja;
}
function botonPasar(td: TdCuboW | null): HTMLElement {
  const b = crear('button', 't1-boton fc-pasar');
  b.type = 'button';
  b.dataset.escribe = '';
  b.disabled = !td || !td.plana.length;
  b.append(icono('M5 12h14m-5-5 5 5-5 5'), crear('span', undefined, td ? `Pasar la semana ${td.semana} al FRC Día` : 'Elige una semana'));
  b.addEventListener('click', () => { if (td) revisarSemana(td); });
  return b;
}

// ---------- Dibujo de la hoja ----------

function pintar() {
  if (!columnas || !fuentes) return;
  cerrarFiltro(false);
  porId('fcHojaT').textContent = TITULO_HOJA[hoja];
  porId('fcHojaS').textContent = DESCRIPCION[hoja];
  const segs = hoja === 'frc' || hoja === 'tdcubo' ? SEGMENTADORES[hoja] : [];
  const cajaSeg = porId('fcSegmentadores');
  cajaSeg.hidden = !segs.length;
  cajaSeg.replaceChildren(...segs.map(s => segmentador(hoja as 'frc' | 'tdcubo', s.campo, fuentes![s.fuente as 'frc' | 'cubo'], hoja === 'tdcubo')));
  const acciones = porId('fcAcciones');
  const extra = porId('fcExtra');
  const tablas = porId('fcTablas');
  const datos = porId('fcDatos');
  acciones.replaceChildren();
  extra.replaceChildren();
  datos.replaceChildren();
  const deHoja = TABLAS_FORECAST.filter(t => t.hoja === hoja);
  if (hoja === 'frc') {
    // Como en la hoja: los datos (A:N) y a la derecha las tablas dinámicas, de izquierda a derecha.
    extra.append(datosFrc(columnas, fuentes.frc));
    tablas.replaceChildren(...deHoja.map(vistaTabla));
  } else if (hoja === 'validacion') {
    extra.append(datosValidacion(columnas, fuentes.validacion));
    tablas.replaceChildren(...deHoja.map(vistaTabla));
  } else if (hoja === 'cubo') {
    tablas.replaceChildren();
    if (!columnas.cubo.length) extra.append(crear('p', 'fc-nota', 'Aún no hay CuboW: sube el libro o el CuboW que sale del cubo.'));
    else extra.append(datosCubo(columnas, fuentes.cubo));
  } else {
    const td = tdDeHoja();
    acciones.append(botonPasar(td));
    if (!columnas.cubo.length) { tablas.replaceChildren(); extra.append(crear('p', 'fc-nota', 'Aún no hay CuboW: sube el libro o el CuboW que sale del cubo.')); return; }
    if (td) extra.append(controlTdCubo(td));
    // B:D, F:I, K:L y N:O, en el orden de la hoja.
    const [porCdSku, porFecha, porCd] = ['cubo-cd-sku', 'cubo-fecha', 'cubo-cd'].map(id => deHoja.find(t => t.id === id)!);
    tablas.replaceChildren(vistaTabla(porCdSku), ...(td ? [datosPlana(td)] : []), vistaTabla(porFecha), vistaTabla(porCd));
  }
}

// ---------- Subir archivos ----------

const entradaArchivo = porId<HTMLInputElement>('fcArchivo');
for (const id of ['fcSubir', 'fcVacioSubir']) porId(id).addEventListener('click', () => { if (!ocupado) entradaArchivo.click(); });
entradaArchivo.addEventListener('change', () => {
  const a = entradaArchivo.files?.[0];
  entradaArchivo.value = '';
  if (a) void leerArchivo(a);
});

async function leerArchivo(a: File) {
  if (ocupado) return;
  ocupado = true;
  try {
    let ultimo = -1;
    avance(`Leyendo ${a.name}…`);
    const l = await leerArchivoForecast(a, (h, x) => {
      const pct = Math.floor(x * 100);
      if (pct !== ultimo) { ultimo = pct; avance(`Leyendo ${a.name}: hoja ${NOMBRE_HOJA[h] ?? h} · ${pct} %`); }
    });
    avance('');
    revisarArchivo(l, a.name);
  } catch (error) {
    avance(error instanceof TypeError ? 'No se pudo leer el archivo. ¿Es un Excel (.xlsx)?' : (error as Error).message, 'error');
  } finally { ocupado = false; }
}

const dialogo = porId<HTMLDialogElement>('fcDialogo');
const cuerpoDialogo = porId('fcDialogoCuerpo');
const botonGuardar = porId<HTMLButtonElement>('fcDialogoGuardar');
const textoGuardar = porId('fcDialogoGuardarTexto');
let alGuardar: (() => Promise<void>) | null = null;
for (const id of ['fcDialogoX', 'fcDialogoCancelar']) porId(id).addEventListener('click', () => dialogo.close());
botonGuardar.addEventListener('click', () => { if (alGuardar) void alGuardar(); });

function abrirDialogo(titulo: string, detalle: string, lineas: readonly (string | HTMLElement)[], textoBoton: string, guardar: () => Promise<void>) {
  porId('fcDialogoTitulo').textContent = titulo;
  porId('fcDialogoDetalle').textContent = detalle;
  const lista = crear('ul', 'fc-revision');
  for (const l of lineas) { const li = crear('li'); li.append(l); lista.append(li); }
  cuerpoDialogo.replaceChildren(lista);
  textoGuardar.textContent = textoBoton;
  botonGuardar.disabled = false;
  alGuardar = guardar;
  dialogo.showModal();
}
const rangoDias = (dias: readonly number[]) => { let a = Infinity, b = -Infinity; for (const d of dias) { if (d < a) a = d; if (d > b) b = d; } return dias.length ? `del ${fecha(a)} al ${fecha(b)}` : ''; };

function revisarArchivo(l: LecturaForecast, archivo: string) {
  const lineas: string[] = [];
  if (l.frc) lineas.push(`FRC Día: ${plural(l.frc.fecha.length, 'fila', 'filas')} ${rangoDias(l.frc.fecha)}. Reemplaza el FRC Día guardado${columnas?.fecha.length ? ` (hoy tiene ${miles(columnas.fecha.length)} filas)` : ''}.`);
  if (l.validacion) lineas.push(`Validación diaria: ${plural(l.validacion.fecha.length, 'fila', 'filas')} ${rangoDias(l.validacion.fecha)}.`);
  if (l.cubo) {
    const semanas = [...new Set(l.cubo.map(f => f[3]).filter((s): s is number => typeof s === 'number'))].sort((a, b) => a - b);
    lineas.push(`CuboW: ${plural(l.cubo.length, 'fila', 'filas')}${semanas.length ? ` de la${semanas.length === 1 ? '' : 's'} semana${semanas.length === 1 ? '' : 's'} ${semanas.join(', ')}` : ''}.${l.frc ? '' : ' Después, en la hoja TD Cubo W, pasa la semana al FRC Día.'}`);
  }
  const faltan = [!l.frc && 'FRC Día', !l.validacion && 'Validación diaria', !l.cubo && 'CuboW'].filter(Boolean);
  if (faltan.length && columnas) lineas.push(`Lo guardado de ${faltan.join(', ')} queda como está.`);
  if (l.frc) lineas.push(AVISO_INVENTARIO);
  abrirDialogo('Revisar antes de guardar', archivo, lineas, 'Guardar', async () => {
    await subir(juntarForecast(columnas, l, archivo), archivo, `Listo: ${archivo} guardado.`);
    if (l.cubo && !l.frc) elegirHoja('tdcubo');
  });
}

/** Base Datos (hojas CDs y Fuente): Regional, Centro y Descripción de los CD y SKU nuevos al pasar una semana. */
async function maestrosForecast(): Promise<MaestrosForecast | undefined> {
  try {
    const estados = await consultarEstados();
    if (!estados.baseDatos) return undefined;
    const base = await pedirBaseDatos(estados.baseDatos);
    const centros = maestrosBaseDatos(base)?.centro;
    const materiales = maestrosIf(base).material;
    const normal = (s: string) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
    return {
      centro: cod => { const c = centros?.get(normal(cod)); return c ? [c.regional || '#N/A', c.cd || '#N/A'] : null; },
      descripcion: sku => materiales.get(String(sku).trim().toUpperCase())?.descripcion || null,
    };
  } catch { return undefined; }
}

function revisarSemana(td: TdCuboW) {
  if (!columnas) return;
  const dias = new Set(td.dias);
  let ya = 0;
  for (const d of columnas.fecha) if (dias.has(d)) ya++;
  const porDia = td.porCdSku.length;
  abrirDialogo(`Pasar la semana ${td.semana} al FRC Día`, `Del ${fecha(td.dias[0])} al ${fecha(td.dias[5])} (lunes a sábado)`, [
    `Se pegan las ${miles(td.plana.length)} filas de la lista F:I (${miles(porDia)} por día) al final de FRC Día, como lo hace la jefa.`,
    `Forecast de la semana: ${entero(td.sumaLista)} hl (FRC Día = hl / 6 del CuboW).`,
    ya ? `FRC Día ya tiene ${plural(ya, 'fila', 'filas')} de esos días: se reemplazan.` : 'FRC Día aún no tiene esos días.',
    AVISO_INVENTARIO,
  ], 'Pasar al FRC Día', async () => {
    const maestros = await maestrosForecast();
    await subir(pasarSemanaAFrc(columnas!, td, maestros), `CuboW semana ${td.semana} → FRC Día`, `Listo: la semana ${td.semana} quedó en FRC Día (${miles(td.plana.length)} filas).`);
  });
}

/** Hoy en el computador, como día de Excel. */
function hoyLocal(): number {
  const d = new Date();
  return diaDeIso(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`);
}
const AVISO_INVENTARIO = 'También pasa al Inventario el FRC Semanal (de la semana pasada en adelante), como la tabla FRC Semanal que la jefa pega en el 1.1: con él salen el FRC W y el FRC de los días que la app arma con SAP.';
/**
 * Pasa al Inventario el FRC Semanal de la semana pasada en adelante (frcSemanalDe): es la tabla «FRC Semanal» de Carga
 * de datos. Las semanas anteriores no se tocan: ya están en el historial del inventario. Devuelve las semanas que pasó.
 */
async function pasarFrcAlInventario(datos: ColumnasForecast): Promise<number[]> {
  const frc = frcSemanalDe(datos, hoyLocal() - 7);
  if (!frc) return [];
  const semanas = [...new Set(frc.fecha)].sort((a, b) => a - b).map(lunes => semanaDe(datos, lunes));
  const respuesta = await fetch('/api/inventario/cargar/frc_semanal', {
    method: 'POST', body: await comprimir(JSON.stringify(frc)),
    headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(`Forecast · FRC Semanal semana${semanas.length === 1 ? '' : 's'} ${semanas.join(', ')}`) },
  });
  if (respuesta.status === 401) { location.replace('/'); return []; }
  const r = await respuesta.json().catch(() => ({}));
  if (!respuesta.ok) throw new Error(r.error || 'No se pudo guardar.');
  return semanas;
}

async function subir(datos: ColumnasForecast, archivo: string, mensaje: string) {
  botonGuardar.disabled = true;
  textoGuardar.textContent = 'Guardando…';
  try {
    const texto = JSON.stringify(datos);
    const cuerpo = await comprimir(texto);
    const respuesta = await fetch('/api/forecast/cargar/forecast', {
      method: 'POST', body: cuerpo,
      headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(archivo.slice(0, 170)) },
    });
    if (respuesta.status === 401) { location.replace('/'); return; }
    const r = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok) throw new Error(r.error || (respuesta.status === 413 ? 'El archivo es demasiado grande para guardarlo.' : 'No se pudo guardar.'));
    // Lo recién subido queda como copia local: no hace falta volver a descargarlo.
    if (r.creado_en) await guardarCopia(urlDatos({ creado_en: r.creado_en }), new Response(texto, { headers: { 'Content-Type': 'application/json' } }));
    dialogo.close();
    try {
      const semanas = await pasarFrcAlInventario(datos);
      avance(semanas.length ? `${mensaje} También quedó en el Inventario el FRC Semanal de la${semanas.length === 1 ? '' : 's'} semana${semanas.length === 1 ? '' : 's'} ${semanas.join(' y ')}.` : mensaje, 'ok');
    } catch (error) {
      avance(`${mensaje} Pero el FRC Semanal no pasó al Inventario (${error instanceof TypeError ? 'sin conexión' : (error as Error).message}). Vuelve a guardar para reintentarlo.`, 'error');
    }
    await cargar();
  } catch (error) {
    textoGuardar.textContent = 'Reintentar';
    botonGuardar.disabled = false;
    const p = crear('p', 'wip-rev-nota', error instanceof TypeError ? SIN_CONEXION : (error as Error).message);
    p.dataset.tipo = 'aviso';
    cuerpoDialogo.append(p);
  }
}

void cargar();

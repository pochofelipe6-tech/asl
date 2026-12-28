// Módulo Forecast (Service Level): el «5. Forecast Diario 2026» de la jefa con sus cuatro hojas como pestañas (FRC Día,
// Validación diaria, CuboW y TD Cubo W), los datos de cada hoja y sus 11 tablas dinámicas con los filtros, segmentadores
// y orden del Excel. Se sube el libro completo, o cada semana el CuboW, y la semana se pasa al FRC Día desde TD Cubo W
// (como lo hace la jefa). Lectura y cálculos: src/shared/forecast.ts; aquí solo se dibuja. Tema, usuario y salida:
// modulos.ts.
//
// Diseño de la página: barra del módulo con las hojas como pestañas; a la izquierda los segmentadores (Centro y Semana);
// arriba el resumen de la hoja en tarjetas y sus datos con buscador, columnas y páginas; abajo las tablas dinámicas en
// tarjetas (cada una con sus filtros como pastillas y «Ver toda la tabla»), con las filas justas para que las tarjetas
// de una misma fila terminen parejas.
import { porId } from './dom';
import { comprimir } from './alta-base-datos';
import { SIN_CONEXION, consultarEstados, crear, pedirBaseDatos } from './inventario-comun';
import { diaDeIso, fechaDeDia } from '../shared/t1';
import { maestrosBaseDatos } from '../shared/base-datos';
import { maestrosIf } from '../shared/if-cd';
import {
  BLANCO, COLUMNAS_CUBO, COLUMNAS_FRC, COLUMNAS_VALIDACION, SEGMENTADORES, TABLAS_FORECAST, calcularTabla, claveDato,
  cuboReciente, diasDeSemanaCubo, frcDiaDe, frcSemanalDe, fuenteCubo, fuenteFrc, fuentePlana, fuenteValidacion, itemsDe, juntarForecast,
  leerArchivoForecast, mesesQueFaltan, pasaFiltro, pasarSemanaAFrc, semanaDe, semanaIso, semanasCubo, tdCuboW, textoPagina,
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
/** Una cifra para el CSV que abre Excel en español: coma decimal y sin separador de miles. */
const numeroCsv = (n: number) => n.toLocaleString('es-CO', { useGrouping: false, maximumFractionDigits: 10 });
const plural = (n: number, uno: string, varios: string) => `${miles(n)} ${n === 1 ? uno : varios}`;
const textoDato = (campo: string, d: Dato | null | undefined) => (d === null || d === undefined ? '' : campo === 'Fecha' && typeof d === 'number' ? fecha(d) : String(d));
const hoyComoDia = () => { const a = new Date(); return Math.round(Date.UTC(a.getFullYear(), a.getMonth(), a.getDate()) / 86_400_000) + 25_569; };
const NOMBRE_HOJA: Readonly<Record<string, string>> = { 'frc dia': 'FRC Día', 'validacion diaria': 'Validación diaria', cubow: 'CuboW' };

const DIAS_CORTOS = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'];
const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
const MESES_CORTOS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
/** Día de la semana de un día de Excel: 0 = lunes … 6 = domingo. */
const diaSemana = (dia: number) => (dia + 5) % 7;
const partes = (dia: number) => { const d = fechaDeDia(dia); return { d: d.getUTCDate(), m: d.getUTCMonth(), a: d.getUTCFullYear() }; };
/** «14 – 20 dic» o «28 dic – 3 ene». */
function rangoCorto(desde: number, hasta: number): string {
  const a = partes(desde), b = partes(hasta);
  return a.m === b.m ? `${a.d} – ${b.d} ${MESES_CORTOS[b.m]}` : `${a.d} ${MESES_CORTOS[a.m]} – ${b.d} ${MESES_CORTOS[b.m]}`;
}
function minMax(dias: readonly number[]): [number, number] | null {
  if (!dias.length) return null;
  let a = Infinity, b = -Infinity;
  for (const d of dias) { if (d < a) a = d; if (d > b) b = d; }
  return [a, b];
}
/** Campos que son códigos (se ven en letra de máquina, más angosta). */
const MONO = new Set(['Llave', 'Llave 2', 'Llave 3', 'Llave 4', 'Cód.', 'CD']);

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
const IZQUIERDA = 'm14.5 6-6 6 6 6';
const DERECHA = 'm9.5 6 6 6-6 6';
const LUPA = 'M11 17.5a6.5 6.5 0 1 1 0-13 6.5 6.5 0 0 1 0 13zM16 16l4.5 4.5';
const COLUMNAS_ICONO = 'M4 5h16v14H4zM9.5 5v14M14.5 5v14';

const guardado = (clave: string) => { try { return localStorage.getItem(clave); } catch { return null; } };
const guardar = (clave: string, valor: string) => { try { localStorage.setItem(clave, valor); } catch { /* Almacenamiento opcional. */ } };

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
/** Lo buscado en los datos de cada hoja y la página que se ve. */
const busquedas: Record<string, string> = {};
const paginas: Record<string, number> = {};
let porPaginaDatos = [10, 25, 50, 100].includes(Number(guardado('fc-por-pagina'))) ? Number(guardado('fc-por-pagina')) : 10;
/** En cada segmentador: si se eligen varios, lo buscado y el mes que se ve (los de semanas). */
const varios: Record<string, boolean> = {};
const buscaSeg: Record<string, string> = {};
const mesVisto: Record<string, string> = {};
/** La última tabla a la que se saltó en cada hoja (la pastilla oscura de «Tablas dinámicas»). */
const saltoActual: Partial<Record<HojaForecast, string>> = {};
/** Tablas ya calculadas con unos filtros (cambian solo con los datos o los filtros). */
const calculadas = new Map<string, ResultadoTabla>();
let cargando: Promise<void> | null = null;
let ocupado = false;
/** Lo que descarga «Exportar»: los datos de la hoja que se ve, con lo buscado. */
let exportar: (() => void) | null = null;

/** Lo que se calcula una vez por carga de datos: semanas con sus días, centros y el año de los datos. */
interface InfoSemana { lunes: number; ano: number; mes: number }
let infoSemanas: Record<'frc' | 'tdcubo', Map<number, InfoSemana>> = { frc: new Map(), tdcubo: new Map() };
let regionalDe = new Map<string, string>();
let codsDe = new Map<string, string[]>();
let rangoFrc: [number, number] | null = null;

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

/** Lunes, año y mes (el del jueves, como las semanas ISO) de una semana a partir de uno de sus días. */
function infoDeDia(dia: number): InfoSemana {
  const lunes = dia - diaSemana(dia);
  const jueves = partes(lunes + 3);
  return { lunes, ano: jueves.a, mes: jueves.m };
}

function prepararDatos(c: ColumnasForecast) {
  columnas = c;
  fuentes = { frc: fuenteFrc(c), validacion: fuenteValidacion(c), cubo: fuenteCubo(c) };
  calculadas.clear();
  // Las semanas del FRC Día con sus días (de cada semana, la última vez que aparece) y las del CuboW.
  const dias = new Set<number>();
  for (const d of c.fecha) dias.add(d);
  const ultimo = new Map<number, number>();
  for (const d of dias) { const s = semanaDe(c, d); const u = ultimo.get(s); if (u === undefined || d > u) ultimo.set(s, d); }
  infoSemanas = {
    frc: new Map([...ultimo].map(([s, d]) => [s, infoDeDia(d)])),
    tdcubo: new Map(semanasCubo(c).map(s => [s, infoDeDia(diasDeSemanaCubo(c, s)[0])])),
  };
  rangoFrc = minMax([...dias]);
  regionalDe = new Map();
  codsDe = new Map();
  for (const [cod, [regional, centro]] of Object.entries(c.centros)) {
    regionalDe.set(centro, regional);
    codsDe.set(centro, [...(codsDe.get(centro) ?? []), cod]);
  }
  porId('fcAno').textContent = rangoFrc ? String(partes(rangoFrc[1]).a) : '';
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
      delete resumen.dataset.tipo;
      resumen.textContent = 'Cargando el forecast…';
      const datos = await pedirDatos(carga);
      prepararDatos(datos);
      mostrarVacio(false);
      resumen.textContent = '';
      pintar();
      void sincronizarFrcDia(datos, carga);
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

const diaIso = (iso: string) => { const [a, m, d] = iso.split('-').map(Number); return Math.round(Date.UTC(a, m - 1, d) / 86_400_000) + 25_569; };
function pintarCarga() {
  const nombre = porId('fcArchivoNombre');
  nombre.textContent = carga ? carga.archivo : 'Sin datos cargados';
  nombre.parentElement!.title = carga
    ? `Guardado: ${plural(carga.filas, 'fila', 'filas')} de FRC Día${carga.desde && carga.hasta ? ` del ${fecha(diaIso(carga.desde))} al ${fecha(diaIso(carga.hasta))}` : ''}`
    : '';
  porId('fcHeroDatos').textContent = carga ? `Última carga: ${formatoMomento.format(new Date(carga.creado_en))}, por ${carga.usuario_nombre || 'sin nombre'}` : '';
}
function mostrarVacio(sinDatos: boolean) {
  porId('fcVacio').hidden = !sinDatos;
  porId('fcTablero').hidden = sinDatos;
}

// ---------- Pestañas ----------

const CEJA: Readonly<Record<HojaForecast, string>> = { frc: 'Forecast diario', validacion: 'Demanda del cubo', cubo: 'Salida semanal del cubo', tdcubo: 'Tabla dinámica del Cubo W' };
const DESCRIPCION: Readonly<Record<HojaForecast, string>> = {
  frc: 'Forecast de cada día por CD y SKU, con sus 7 tablas dinámicas. Alimenta el FRC del 1.1 (BUSCARV por CD, SKU y fecha) y el FRC Semanal.',
  validacion: 'La demanda diaria del cubo por CD y SKU, con su resumen por regional y semana.',
  cubo: 'Los hl de la semana por CD y SKU que salen del cubo, y el FRC Día que se calcula a partir de ellos.',
  tdcubo: 'La semana elegida del Cubo W repartida en 6 días, de lunes a sábado. La lista F:I es la que se pega al final de FRC Día.',
};
const TITULO_HOJA: Readonly<Record<HojaForecast, string>> = { frc: 'FRC Día', validacion: 'Validación diaria', cubo: 'Cubo W', tdcubo: 'TD Cubo W' };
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

// ---------- Tablas dinámicas: cálculo ----------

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
/** Resumen de un filtro para las pastillas de los campos de filas: «Todas», el elemento o «n de m». */
function resumenFiltro(f: Fuente, campo: string, filtro: Filtro | null | undefined): string {
  if (!filtro) return 'Todas';
  const todos = itemsDe(f, campo);
  const claves = new Set(('solo' in filtro ? filtro.solo : filtro.sin).map(claveDato));
  const visibles = todos.filter(d => pasaFiltro(filtro, d, claves));
  if (visibles.length === todos.length) return 'Todas';
  return visibles.length === 1 ? textoDato(campo, visibles[0]) : `${miles(visibles.length)} de ${miles(todos.length)}`;
}

// ---------- Tablas (HTML) ----------

interface Col<T> { titulo: string; derecha?: boolean; mono?: boolean; fuerte?: boolean; resaltada?: boolean; clase?: string; valor: (f: T) => string; dibujar?: (f: T, td: HTMLTableCellElement) => void }
const claseCol = (c: Pick<Col<unknown>, 'derecha' | 'mono' | 'fuerte' | 'resaltada' | 'clase'>) => [c.derecha && 'fc-der', c.mono && 'fc-mono', c.fuerte && 'fc-fuerte', c.resaltada && 'fc-resaltada', c.clase].filter(Boolean).join(' ');

/** Una etiqueta de color (categoría, envase, semana). */
const PALETA = ['azul', 'verde', 'morado', 'naranja', 'rosa', 'cian'];
function colorDe(texto: string): string {
  const t = texto.toLowerCase();
  if (/\blata\b/.test(t)) return 'azul';
  if (/\bnr\b|no retornable|desechable/.test(t)) return 'morado';
  if (/retornable/.test(t)) return 'verde';
  if (/\bpet\b|pl[aá]stico/.test(t)) return 'naranja';
  if (/agua/.test(t)) return 'azul';
  let h = 0;
  for (const ch of t) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return PALETA[h % PALETA.length];
}
const pildora = (texto: string, color = colorDe(texto)) => crear('span', `fc-pildora fc-${color}`, texto);
/** Una celda de dos renglones: lo principal en negrita y debajo un dato chico. */
function dosRenglones(td: HTMLTableCellElement, arriba: string, abajo: string, monoAbajo = false) {
  td.append(crear('strong', 'fc-celda-arriba', arriba), crear('span', `fc-celda-abajo${monoAbajo ? ' fc-mono' : ''}`, abajo));
}
/** Una tabla con el diseño de la app: encabezado, filas (los subtotales marcados) y el total general abajo. */
function tablaHtml<T>(cols: readonly Col<T>[], filas: readonly T[], o: { etiqueta: string; claseFila?: (f: T) => string | undefined; total?: string; vacia: string }): HTMLTableElement {
  const t = crear('table', 'fc-t');
  t.setAttribute('aria-label', o.etiqueta);
  const cabeza = t.createTHead().insertRow();
  for (const c of cols) { const th = crear('th', claseCol(c), c.titulo); th.scope = 'col'; cabeza.append(th); }
  const cuerpo = t.createTBody();
  if (!filas.length) { const td = cuerpo.insertRow().insertCell(); td.colSpan = cols.length; td.className = 'fc-t-vacia'; td.textContent = o.vacia; }
  for (const f of filas) {
    const tr = cuerpo.insertRow();
    const k = o.claseFila?.(f);
    if (k) tr.className = k;
    for (const c of cols) {
      const td = tr.insertCell();
      const clase = claseCol(c);
      if (clase) td.className = clase;
      if (c.dibujar) c.dibujar(f, td); else td.textContent = c.valor(f);
    }
  }
  if (o.total !== undefined) {
    const tr = t.createTFoot().insertRow();
    const a = tr.insertCell();
    a.colSpan = cols.length - 1;
    a.textContent = 'Total general';
    const b = tr.insertCell();
    b.className = 'fc-der';
    b.textContent = o.total;
  }
  return t;
}

/** Las páginas de una tabla: Primera, anterior, «Página x de y», siguiente y Última. */
function paginador(pagina: number, total: number, ir: (p: number, boton: string) => void, etiqueta: string): HTMLElement {
  const nav = crear('nav', 'fc-paginas');
  nav.setAttribute('aria-label', etiqueta);
  const boton = (id: string, texto: string | SVGSVGElement, destino: number, aria?: string) => {
    const b = crear('button', 'fc-pag');
    b.type = 'button';
    b.dataset.ir = id;
    b.append(texto);
    if (aria) b.setAttribute('aria-label', aria);
    b.disabled = destino === pagina || destino < 0 || destino >= total;
    b.addEventListener('click', () => ir(destino, id));
    return b;
  };
  const texto = crear('span', 'fc-pag-texto');
  texto.append('Página ', crear('strong', undefined, miles(pagina + 1)), ` de ${miles(total)}`);
  nav.append(boton('primera', 'Primera', 0), boton('anterior', icono(IZQUIERDA), pagina - 1, 'Página anterior'), texto, boton('siguiente', icono(DERECHA), pagina + 1, 'Página siguiente'), boton('ultima', 'Última', total - 1));
  return nav;
}
/** Después de cambiar de página: el foco al mismo botón (o al primero que se pueda usar). */
function enfocarPagina(caja: ParentNode, id: string) {
  (caja.querySelector<HTMLButtonElement>(`.fc-paginas [data-ir="${id}"]:not(:disabled)`) ?? caja.querySelector<HTMLButtonElement>('.fc-paginas button:not(:disabled)'))?.focus();
}

/** Descarga un CSV que Excel abre directo (separado por «;», con BOM para las tildes). */
function descargarCsv(nombre: string, titulos: readonly string[], filas: Iterable<readonly string[]>) {
  const celda = (v: string) => (/[";\r\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
  const trozos: string[] = ['﻿', titulos.map(celda).join(';')];
  let bloque: string[] = [];
  for (const f of filas) {
    bloque.push(f.map(celda).join(';'));
    if (bloque.length >= 5000) { trozos.push(`\r\n${bloque.join('\r\n')}`); bloque = []; }
  }
  if (bloque.length) trozos.push(`\r\n${bloque.join('\r\n')}`);
  const url = URL.createObjectURL(new Blob(trozos, { type: 'text/csv;charset=utf-8' }));
  const enlace = crear('a');
  enlace.href = url;
  enlace.download = nombre;
  enlace.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
const nombreArchivo = (texto: string) => `${texto.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^\w.-]+/g, '_').replace(/_+/g, '_')}.csv`;

// ---------- Tablas dinámicas: tarjetas ----------

/** Dónde va cada tabla (ancho en una cuadrícula de 12), su nombre corto y la que se destaca (la que va al 1.1). */
const DISENO: Readonly<Record<string, { ancho: number; corto: string; titulo?: string; insignia?: string; destacada?: boolean }>> = {
  'frc-semanal': { ancho: 7, corto: 'FRC Semanal', titulo: 'Forecast semanal', insignia: 'FRC Semanal · 1.1', destacada: true },
  'frc-fecha': { ancho: 5, corto: 'Por fecha' },
  'frc-llave2': { ancho: 4, corto: 'Fecha y Llave 2' },
  'frc-mes-semana': { ancho: 4, corto: 'Mes y semana' },
  'frc-mes-fecha': { ancho: 4, corto: 'Mes, semana y fecha' },
  'frc-sku': { ancho: 6, corto: 'SKU por centro' },
  'frc-cd': { ancho: 6, corto: 'Mes, fecha y CD' },
  validacion: { ancho: 12, corto: 'Regional y semana' },
  'cubo-cd-sku': { ancho: 6, corto: 'CD y SKU' },
  'cubo-cd': { ancho: 6, corto: 'Por CD' },
  'cubo-fecha': { ancho: 6, corto: 'Por fecha' },
};
const ORDEN_TARJETAS = Object.keys(DISENO);
const disenoDe = (t: TablaForecast) => DISENO[t.id] ?? { ancho: 6, corto: t.titulo };

/** Lo que se ve de una fila de una tabla dinámica en un campo («Total enero» en los subtotales). */
function etiquetaFila(t: TablaForecast, fila: FilaTabla, k: number): string {
  const campo = t.filas[k], d = fila.etiquetas[k];
  if (fila.total === k) return `Total ${textoDato(campo, d)}`;
  // En la tabla por fecha sola, el día de la semana delante (como «Lun 14/12/2026»).
  if (campo === 'Fecha' && t.filas.length === 1 && typeof d === 'number') return `${DIAS_CORTOS[diaSemana(d)]} ${fecha(d)}`;
  return textoDato(campo, d);
}
/** Las tablas que en su tarjeta llevan una barra por fila (la participación de cada centro o de cada semana). */
const CON_BARRA = new Set(['frc-sku', 'validacion', 'cubo-cd']);
interface VistaTabla { cols: Col<FilaTabla>[]; filas: readonly FilaTabla[]; fijos: { campo: string; texto: string }[] }
/**
 * Las columnas de una tabla dinámica. En las tarjetas con barra, los campos que tienen un solo valor (la semana, el SKU
 * y su descripción; la regional) pasan al encabezado, sus subtotales (iguales al total general) no se repiten y se
 * agrega la barra de cada fila.
 */
function columnasTabla(t: TablaForecast, r: ResultadoTabla, enTarjeta: boolean): VistaTabla {
  let campos = t.filas.map((_, k) => k);
  let filas: readonly FilaTabla[] = r.filas;
  const fijos: VistaTabla['fijos'] = [];
  const conBarra = enTarjeta && CON_BARRA.has(t.id) && r.filas.length > 0;
  if (conBarra) {
    const detalle = r.filas.filter(f => f.total === undefined);
    const primera = detalle[0];
    // Con «repetir: false» las filas siguientes traen la etiqueta vacía (null): cuenta como igual a la primera.
    const iguales = primera ? campos.slice(0, -1).filter(k => primera.etiquetas[k] != null
      && detalle.every(f => f.etiquetas[k] == null || claveDato(f.etiquetas[k]!) === claveDato(primera.etiquetas[k]!))) : [];
    for (const k of iguales) fijos.push({ campo: t.filas[k], texto: textoDato(t.filas[k], primera.etiquetas[k]) });
    campos = campos.filter(k => !iguales.includes(k));
    filas = r.filas.filter(f => f.total === undefined || !iguales.includes(f.total));
  }
  const cols: Col<FilaTabla>[] = campos.map(k => ({ titulo: t.filas[k], mono: MONO.has(t.filas[k]), valor: (f: FilaTabla) => etiquetaFila(t, f, k) }));
  if (conBarra) {
    let maximo = 0;
    for (const f of filas) if (f.total === undefined && f.valor > maximo) maximo = f.valor;
    cols.push({
      titulo: 'Participación', valor: () => '',
      dibujar: (f, td) => {
        td.className = 'fc-part';
        if (f.total !== undefined) return;
        const barra = crear('span', 'fc-part-barra');
        const relleno = crear('i');
        relleno.style.width = `${maximo > 0 ? Math.max(0, (f.valor / maximo) * 100) : 0}%`;
        barra.append(relleno);
        td.append(barra);
      },
    });
  }
  cols.push({ titulo: t.valor.titulo, derecha: true, fuerte: true, valor: f => entero(f.valor) });
  return { cols, filas, fijos };
}
const claseFilaTabla = (f: FilaTabla) => (f.total !== undefined ? 'fc-sub' : undefined);
/** Lo que pasó al encabezado de la tarjeta: «Semana 2 · SKU 1428 · Poker Lta 330cc X 6». */
const textoFijos = (fijos: VistaTabla['fijos']) => fijos.map(x => (x.campo === 'Descripción' ? x.texto : `${x.campo} ${x.texto}`)).join(' · ');

/** Una pastilla de filtro: el campo y lo elegido; abre la lista del filtro. */
function pastilla(t: TablaForecast, campo: string, valor: string, activo: boolean, abrir: (b: HTMLElement) => void): HTMLElement {
  const b = crear('button', 'fc-chip');
  b.type = 'button';
  b.dataset.chip = `${t.id}|${campo}`;
  b.setAttribute('aria-haspopup', 'dialog');
  b.setAttribute('aria-label', `${campo}: ${valor}. Cambiar el filtro`);
  b.title = 'Cambiar el filtro';
  b.classList.toggle('fc-activo', activo);
  b.append(crear('span', 'fc-chip-campo', campo), crear('span', 'fc-chip-valor', valor), icono(FLECHA));
  b.addEventListener('click', () => abrir(b));
  return b;
}
/** Los filtros de la tabla como pastillas: los de página (arriba de la tabla en el Excel) y los de las filas. */
function chipsDe(t: TablaForecast, f: Fuente, filtros: Record<string, Filtro | null | undefined>): HTMLElement {
  const caja = crear('div', 'fc-chips');
  caja.setAttribute('role', 'group');
  caja.setAttribute('aria-label', `Filtros de ${t.titulo}`);
  for (const campo of t.pagina) {
    const valor = textoPagina(f, campo, filtros[campo], d => textoDato(campo, d));
    const visible = valor === '(Todas)' ? 'Todas' : valor === '(Varios elementos)' ? 'Varios' : valor;
    caja.append(pastilla(t, campo, visible, valor !== '(Todas)', b => abrirFiltro(b, t, f, campo, filtros[campo])));
  }
  for (const campo of t.filas) {
    const texto = resumenFiltro(f, campo, filtros[campo]);
    caja.append(pastilla(t, campo, texto, texto !== 'Todas', b => abrirFiltro(b, t, f, campo, filtros[campo])));
  }
  if (cambios.has(t.id)) {
    const volver = crear('button', 'fc-enlace fc-volver', 'Dejar como en el Excel');
    volver.type = 'button';
    volver.addEventListener('click', () => { cambios.delete(t.id); pintar(); });
    caja.append(volver);
  }
  return caja;
}

/** Para emparejar las tarjetas de una fila: el hueco que queda y cómo mostrar más filas. */
const crecimientos = new WeakMap<HTMLElement, { hueco: HTMLElement; caja: HTMLElement; faltan: () => number; crecer: (extra: number) => void }>();

function tarjeta(t: TablaForecast): HTMLElement {
  const diseno = disenoDe(t);
  const titulo = diseno.titulo ?? t.titulo;
  const s = crear('section', `fc-card fc-din${diseno.destacada ? ' fc-destacada' : ''}${diseno.ancho >= 12 ? ' fc-ancha' : ''}`);
  s.id = `fcT-${t.id}`;
  s.tabIndex = -1;
  s.style.setProperty('--ancho', String(diseno.ancho));
  s.setAttribute('aria-label', titulo);
  const cabeza = crear('header', 'fc-din-cabeza-card');
  const textos = crear('div', 'fc-din-titulos');
  const h3 = crear('h3', undefined, titulo);
  if (diseno.insignia) h3.append(crear('span', 'fc-insignia', diseno.insignia));
  textos.append(h3, crear('p', 'fc-mono fc-din-origen', `${t.nombre} · ${t.rango}`));
  cabeza.append(textos);
  s.append(cabeza);
  const f = fuenteDe(t);
  if (!f) { s.append(crear('p', 'fc-vacia', 'Elige una semana en el segmentador.')); return s; }
  const filtros = filtrosDe(t);
  const r = calcular(t, f, filtros);
  const { cols, filas, fijos } = columnasTabla(t, r, true);
  if (fijos.length) {
    const caja = crear('div', 'fc-din-fijo');
    caja.append(crear('span', undefined, textoFijos(fijos)), crear('strong', undefined, entero(r.total)));
    cabeza.append(caja);
  } else cabeza.append(crear('p', 'fc-din-cuenta', plural(filas.length, 'fila', 'filas')));
  const caja = crear('div', 'fc-t-caja');
  const hueco = crear('div', 'fc-hueco');
  const info = crear('span');
  // Las tablas cortas se ven completas; las largas, sus primeras filas (y más si la tarjeta tiene espacio).
  let n = Math.min(filas.length, filas.length <= 15 ? 15 : 8);
  const dibujar = () => {
    caja.replaceChildren(tablaHtml(cols, filas.slice(0, n), { etiqueta: titulo, claseFila: claseFilaTabla, total: r.vacia ? undefined : entero(r.total), vacia: 'Sin datos con estos filtros.' }));
    info.textContent = filas.length ? `${miles(n)} de ${plural(filas.length, 'fila', 'filas')}` : 'Sin filas';
  };
  dibujar();
  s.append(caja, chipsDe(t, f, filtros), hueco, pieTarjeta(t, info));
  crecimientos.set(s, { hueco, caja, faltan: () => filas.length - n, crecer: extra => { n = Math.min(filas.length, n + extra); dibujar(); } });
  return s;
}
/** El pie de una tarjeta: cuántas filas se ven y «Ver toda la tabla». */
function pieTarjeta(t: TablaForecast, info: HTMLElement): HTMLElement {
  const pie = crear('footer', 'fc-din-pie');
  const ver = crear('button', 'fc-enlace fc-ver-enlace');
  ver.type = 'button';
  ver.append('Ver toda la tabla', icono('M5 12h14m-5-5 5 5-5 5'));
  ver.addEventListener('click', () => abrirVer(t, ver));
  pie.append(info, ver);
  return pie;
}

/**
 * Validación diaria: su tabla dinámica (demanda por regional y semana) va al lado de los datos, con el total de la
 * regional, la semana pico y una barra por semana.
 */
function panelValidacion(t: TablaForecast, f: Fuente): HTMLElement {
  const panel = crear('aside', 'fc-panel-din');
  panel.id = `fcT-${t.id}`;
  panel.tabIndex = -1;
  panel.setAttribute('aria-label', t.titulo);
  const filtros = filtrosDe(t);
  const r = calcular(t, f, filtros);
  const { cols, filas, fijos } = columnasTabla(t, r, true);
  const cabeza = crear('header', 'fc-din-cabeza-card');
  const textos = crear('div', 'fc-din-titulos');
  textos.append(crear('h3', undefined, t.titulo), crear('p', 'fc-mono fc-din-origen', `${t.nombre} · ${t.rango}`));
  cabeza.append(textos, crear('p', 'fc-din-cuenta', plural(filas.length, 'fila', 'filas')));
  panel.append(cabeza, chipsDe(t, f, filtros));
  if (!r.vacia) {
    const detalle = filas.filter(x => x.total === undefined);
    const pico = detalle.reduce<FilaTabla | null>((a, x) => (!a || x.valor > a.valor ? x : a), null);
    const ultimo = t.filas.length - 1;
    const caja = crear('div', 'fc-total-caja');
    const izquierda = crear('div');
    const regional = fijos.find(x => x.campo === 'Regional')?.texto;
    izquierda.append(crear('p', undefined, `${regional ? `Total ${regional}` : 'Total general'} · ${t.valor.titulo.toLowerCase()}`), crear('strong', undefined, entero(r.total)));
    caja.append(izquierda);
    if (pico && detalle.length > 1) {
      const derecha = crear('div', 'fc-total-pico');
      derecha.append(crear('p', undefined, `Pico: ${t.filas[ultimo].toLowerCase()} ${textoDato(t.filas[ultimo], pico.etiquetas[ultimo])}`), crear('strong', undefined, `${entero(pico.valor)} hl`));
      caja.append(derecha);
    }
    panel.append(caja);
    const lugar = crear('div', 'fc-t-caja');
    lugar.append(tablaHtml(cols, filas, { etiqueta: t.titulo, claseFila: x => (x === pico ? 'fc-pico' : claseFilaTabla(x)), total: entero(r.total), vacia: 'Sin datos con estos filtros.' }));
    panel.append(lugar);
  } else panel.append(crear('p', 'fc-vacia', 'Sin datos con estos filtros.'));
  panel.append(crear('div', 'fc-hueco'), pieTarjeta(t, crear('span')));
  return panel;
}

/** Las tarjetas de una misma fila terminan parejas: a las que les sobra espacio se les agregan filas. */
function emparejar(caja: HTMLElement) {
  for (const s of caja.children as HTMLCollectionOf<HTMLElement>) {
    const g = crecimientos.get(s);
    if (!g || g.faltan() <= 0) continue;
    const alto = g.caja.querySelector('tbody tr')?.getBoundingClientRect().height ?? 0;
    if (alto < 1) continue;
    const extra = Math.min(g.faltan(), Math.floor((g.hueco.getBoundingClientRect().height - 14) / alto));
    if (extra > 0) g.crecer(extra);
  }
}

function pintarDinamicas(lista: readonly TablaForecast[]) {
  const seccion = porId('fcDinamicas'), caja = porId('fcTablas'), saltos = porId('fcSaltos');
  seccion.hidden = !lista.length;
  if (!lista.length) { caja.replaceChildren(); saltos.replaceChildren(); return; }
  const orden = [...lista].sort((a, b) => ORDEN_TARJETAS.indexOf(a.id) - ORDEN_TARJETAS.indexOf(b.id));
  porId('fcDinS').textContent = `${orden.length === 1 ? 'Una tabla, con sus propios filtros' : `${orden.length} tablas, cada una con sus propios filtros`}. Los filtros activos van en amarillo.`;
  caja.replaceChildren(...orden.map(tarjeta));
  const actual = orden.some(t => t.id === saltoActual[hoja]) ? saltoActual[hoja] : orden[0].id;
  saltos.replaceChildren(...orden.map(t => {
    const b = crear('button', 'fc-salto', disenoDe(t).corto);
    b.type = 'button';
    b.setAttribute('aria-current', String(t.id === actual));
    b.addEventListener('click', () => {
      saltoActual[hoja] = t.id;
      for (const x of saltos.children) x.setAttribute('aria-current', String(x === b));
      const destino = document.getElementById(`fcT-${t.id}`);
      if (!destino) return;
      destino.scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
      destino.classList.remove('fc-resalta');
      void destino.offsetWidth;
      destino.classList.add('fc-resalta');
      destino.focus({ preventScroll: true });
    });
    return b;
  }));
  emparejar(caja);
}

// ---------- Una tabla completa («Ver toda la tabla») ----------

const verDialogo = porId<HTMLDialogElement>('fcVer');
const POR_PAGINA_VER = 50;
let verAbierto: { t: TablaForecast; pagina: number; desde: HTMLElement } | null = null;
function abrirVer(t: TablaForecast, desde: HTMLElement) {
  cerrarFiltro(false);
  verAbierto = { t, pagina: 0, desde };
  // La lista de un filtro va dentro de la ventana para quedar encima de ella.
  verDialogo.append(filtroCaja);
  pintarVer();
  verDialogo.showModal();
}
function pintarVer() {
  const a = verAbierto;
  if (!a) return;
  const t = a.t;
  porId('fcVerTitulo').textContent = disenoDe(t).titulo ?? t.titulo;
  porId('fcVerSub').textContent = `${t.nombre} · ${t.rango}`;
  const lugar = porId('fcVerTabla'), pie = porId('fcVerPie'), chips = porId('fcVerChips');
  const f = fuenteDe(t);
  if (!f) {
    porId('fcVerCuenta').textContent = '';
    chips.replaceChildren();
    lugar.replaceChildren(crear('p', 'fc-vacia', 'Elige una semana en el segmentador.'));
    pie.replaceChildren();
    return;
  }
  const filtros = filtrosDe(t);
  const r = calcular(t, f, filtros);
  porId('fcVerCuenta').textContent = plural(r.filas.length, 'fila', 'filas');
  chips.replaceChildren(chipsDe(t, f, filtros));
  const total = Math.max(1, Math.ceil(r.filas.length / POR_PAGINA_VER));
  a.pagina = Math.min(a.pagina, total - 1);
  const desde = a.pagina * POR_PAGINA_VER, hasta = Math.min(r.filas.length, desde + POR_PAGINA_VER);
  const { cols } = columnasTabla(t, r, false);
  lugar.replaceChildren(tablaHtml(cols, r.filas.slice(desde, hasta), { etiqueta: t.titulo, claseFila: claseFilaTabla, total: r.vacia ? undefined : entero(r.total), vacia: 'Sin datos con estos filtros.' }));
  lugar.scrollTop = 0;
  const info = crear('span');
  info.append(r.filas.length ? 'Mostrando ' : 'Sin filas', ...(r.filas.length ? [crear('strong', undefined, `${miles(desde + 1)}–${miles(hasta)}`), ` de ${plural(r.filas.length, 'fila', 'filas')}`] : []));
  const descargar = crear('button', 'fc-boton fc-boton-chico');
  descargar.type = 'button';
  descargar.append(icono('M12 4v11M7.5 10.5 12 15l4.5-4.5M5 19.5h14'), 'Exportar');
  descargar.disabled = !r.filas.length;
  descargar.addEventListener('click', () => {
    const filas = function* () {
      for (const fila of r.filas) yield [...t.filas.map((_, k) => etiquetaFila(t, fila, k)), numeroCsv(fila.valor)];
      yield ['Total general', ...t.filas.slice(1).map(() => ''), numeroCsv(r.total)];
    };
    descargarCsv(nombreArchivo(`${TITULO_HOJA[t.hoja]} - ${t.titulo}`), [...t.filas, t.valor.titulo], filas());
  });
  const derecha = crear('div', 'fc-pie-derecha');
  derecha.append(descargar, paginador(a.pagina, total, (p, id) => { a.pagina = p; pintarVer(); enfocarPagina(pie, id); }, 'Páginas de la tabla'));
  pie.replaceChildren(info, derecha);
}
porId('fcVerX').addEventListener('click', () => verDialogo.close());
verDialogo.addEventListener('click', e => { if (e.target === verDialogo) verDialogo.close(); });
verDialogo.addEventListener('close', () => {
  const a = verAbierto;
  verAbierto = null;
  cerrarFiltro(false);
  document.body.append(filtroCaja);
  if (!a) return;
  (a.desde.isConnected ? a.desde : document.querySelector<HTMLElement>(`#fcT-${a.t.id} .fc-ver-enlace`))?.focus();
});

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
  const chip = boton.dataset.chip;
  const enVer = !!boton.closest('#fcVer');
  cerrarFiltro(false);
  if (!cambio) { boton.focus(); return; }
  a.aplicar(a.elegidos.size === a.items.length ? null : { solo: a.items.filter(d => a.elegidos.has(claveDato(d))) });
  // La pastilla se volvió a dibujar: el foco vuelve a ella.
  if (chip) (enVer ? verDialogo : document).querySelector<HTMLElement>(`[data-chip="${CSS.escape(chip)}"]`)?.focus();
});
filtroCaja.addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cerrarFiltro(); } });
document.addEventListener('pointerdown', e => {
  if (filtroAbierto && !filtroCaja.contains(e.target as Node) && !filtroAbierto.boton.contains(e.target as Node)) cerrarFiltro(false);
  for (const d of document.querySelectorAll<HTMLDetailsElement>('details.fc-columnas[open]')) if (!d.contains(e.target as Node)) d.open = false;
});
document.addEventListener('keydown', e => {
  if (e.key !== 'Escape') return;
  const d = document.querySelector<HTMLDetailsElement>('details.fc-columnas[open]');
  if (d) { d.open = false; d.querySelector('summary')?.focus(); }
});

// ---------- Segmentadores ----------

/** Elegir en un segmentador como en el Excel: un elemento deja solo ese; con «Elegir varios» (o Ctrl) se suman. */
function elegirSegmento(h: 'frc' | 'tdcubo', campo: string, items: readonly Dato[], d: Dato, sumar: boolean, unico: boolean) {
  const elegidos = segmentos[h][campo];
  const k = claveDato(d);
  let nuevos: Dato[];
  if (!unico && sumar && elegidos) {
    nuevos = elegidos.some(x => claveDato(x) === k) ? elegidos.filter(x => claveDato(x) !== k) : [...elegidos, d];
    if (!nuevos.length) return;
  } else nuevos = [d];
  segmentos[h][campo] = !unico && nuevos.length === items.length ? null : nuevos;
  if (h === 'tdcubo') tdActual = null;
  pintar();
  document.querySelector<HTMLElement>(`[data-seg="${h}|${campo}"] [data-clave="${CSS.escape(k)}"]`)?.focus();
}
function casillaVarios(llave: string, texto: string): HTMLElement {
  const et = crear('label', 'fc-casilla');
  const c = crear('input');
  c.type = 'checkbox';
  c.checked = !!varios[llave];
  c.addEventListener('change', () => { varios[llave] = c.checked; });
  et.append(c, crear('span', undefined, texto));
  return et;
}
function cabezaSeg(titulo: string, insignia: string): HTMLElement {
  const cabeza = crear('div', 'fc-seg-cabeza');
  cabeza.append(crear('h3', undefined, titulo), crear('span', 'fc-insignia-suave', insignia));
  return cabeza;
}

/** Segmentador de una lista (los centros): buscador y un botón por elemento, en dos columnas. */
function segLista(h: 'frc' | 'tdcubo', campo: string, f: Fuente): HTMLElement {
  const llave = `${h}|${campo}`;
  const items = itemsDe(f, campo);
  const elegidos = segmentos[h][campo];
  const claves = new Set((elegidos ?? []).map(claveDato));
  const caja = crear('section', 'fc-card fc-seg');
  caja.dataset.seg = llave;
  caja.setAttribute('aria-label', `Segmentador ${campo}`);
  caja.append(cabezaSeg(campo === 'Centro' ? 'Centro de distribución' : campo, elegidos ? `${miles(elegidos.length)} de ${miles(items.length)}` : `Todos · ${miles(items.length)}`));
  const lista = crear('div', `fc-seg-lista${elegidos ? '' : ' fc-seg-todos'}`);
  const botones = items.map(d => {
    const texto = textoDato(campo, d);
    const b = crear('button', 'fc-seg-item');
    b.type = 'button';
    b.dataset.clave = claveDato(d);
    b.title = texto;
    b.setAttribute('aria-pressed', String(!elegidos || claves.has(claveDato(d))));
    b.append(crear('span', undefined, texto));
    b.addEventListener('click', e => elegirSegmento(h, campo, items, d, !!varios[llave] || e.ctrlKey || e.metaKey, false));
    return b;
  });
  lista.append(...botones);
  if (items.length > 8) {
    const buscar = crear('label', 'fc-buscar');
    const entrada = crear('input');
    entrada.type = 'search';
    entrada.placeholder = `Buscar ${campo === 'Centro' ? 'centro' : campo.toLowerCase()}`;
    entrada.setAttribute('aria-label', entrada.placeholder);
    entrada.value = buscaSeg[llave] ?? '';
    const filtrar = () => {
      const q = entrada.value.trim().toLowerCase();
      buscaSeg[llave] = entrada.value;
      botones.forEach((b, i) => { b.hidden = !!q && !textoDato(campo, items[i]).toLowerCase().includes(q); });
    };
    entrada.addEventListener('input', filtrar);
    filtrar();
    buscar.append(icono(LUPA), entrada);
    caja.append(buscar);
  }
  const pie = crear('div', 'fc-seg-pie');
  const todos = crear('button', 'fc-enlace', 'Seleccionar todos');
  todos.type = 'button';
  todos.disabled = !elegidos;
  todos.addEventListener('click', () => { segmentos[h][campo] = null; pintar(); });
  pie.append(todos, casillaVarios(llave, 'Elegir varios'));
  caja.append(lista, pie);
  return caja;
}

/** Segmentador de semanas: las semanas de un mes (con flechas para ir a otros meses), como un calendario. */
function segSemanas(h: 'frc' | 'tdcubo', semanas: readonly number[], unico: boolean): HTMLElement {
  const llave = `${h}|Semana`;
  const info = infoSemanas[h];
  const elegidos = segmentos[h].Semana as number[] | null;
  const claves = new Set((elegidos ?? []).map(claveDato));
  const meses = new Map<string, number[]>();
  const claveMes = (s: number) => { const i = info.get(s); return i ? `${i.ano}-${String(i.mes).padStart(2, '0')}` : '?'; };
  for (const s of [...semanas].sort((a, b) => (info.get(a)?.lunes ?? 0) - (info.get(b)?.lunes ?? 0) || a - b)) {
    const k = claveMes(s);
    meses.set(k, [...(meses.get(k) ?? []), s]);
  }
  const lista = [...meses.keys()].sort();
  if (!mesVisto[llave] || !meses.has(mesVisto[llave])) mesVisto[llave] = elegidos?.length ? claveMes(elegidos[0]) : lista[lista.length - 1];
  const actual = mesVisto[llave];
  const posicion = lista.indexOf(actual);
  const caja = crear('section', 'fc-card fc-seg');
  caja.dataset.seg = llave;
  caja.setAttribute('aria-label', 'Segmentador Semana');
  caja.append(cabezaSeg('Semana', elegidos?.length === 1 ? `Semana ${elegidos[0]}` : elegidos ? `${miles(elegidos.length)} semanas` : 'Todas'));
  const nav = crear('div', 'fc-mes');
  const flecha = (paso: number, trazo: string, aria: string) => {
    const b = crear('button', 'fc-flecha');
    b.type = 'button';
    b.dataset.paso = String(paso);
    b.setAttribute('aria-label', aria);
    b.append(icono(trazo));
    b.disabled = posicion + paso < 0 || posicion + paso >= lista.length;
    b.addEventListener('click', () => {
      mesVisto[llave] = lista[posicion + paso];
      const nuevo = segSemanas(h, semanas, unico);
      caja.replaceWith(nuevo);
      (nuevo.querySelector<HTMLButtonElement>(`[data-paso="${paso}"]:not(:disabled)`) ?? nuevo.querySelector<HTMLButtonElement>('.fc-flecha:not(:disabled)'))?.focus();
    });
    return b;
  };
  const [ano, mes] = actual.split('-').map(Number);
  nav.append(flecha(-1, IZQUIERDA, 'Mes anterior'), crear('strong', undefined, actual === '?' ? 'Sin fecha' : `${MESES[mes]} ${ano}`), flecha(1, DERECHA, 'Mes siguiente'));
  const grilla = crear('div', `fc-semanas${elegidos ? '' : ' fc-seg-todos'}`);
  for (const s of meses.get(actual) ?? []) {
    const i = info.get(s);
    const b = crear('button', 'fc-semana', String(s));
    b.type = 'button';
    b.dataset.clave = claveDato(s);
    b.title = i ? `Semana ${s}: ${rangoCorto(i.lunes, i.lunes + 6)} ${partes(i.lunes + 6).a}` : `Semana ${s}`;
    b.setAttribute('aria-pressed', String(!elegidos || claves.has(claveDato(s))));
    b.addEventListener('click', e => elegirSegmento(h, 'Semana', semanas, s, !unico && (!!varios[llave] || e.ctrlKey || e.metaKey), unico));
    grilla.append(b);
  }
  const una = elegidos?.length === 1 ? info.get(elegidos[0]) : undefined;
  const nota = crear('p', 'fc-seg-nota', una
    ? `${rangoCorto(una.lunes, una.lunes + 6)} · usa las flechas para ir a otras semanas`
    : elegidos ? `Semanas ${elegidos.join(', ')}` : 'Todas las semanas');
  caja.append(nav, grilla, nota);
  if (!unico) {
    const pie = crear('div', 'fc-seg-pie');
    const todas = crear('button', 'fc-enlace', 'Todas las semanas');
    todas.type = 'button';
    todas.disabled = !elegidos;
    todas.addEventListener('click', () => { segmentos[h].Semana = null; pintar(); });
    pie.append(todas, casillaVarios(llave, 'Elegir varias semanas'));
    caja.append(pie);
  }
  return caja;
}

function lateralDe(h: HojaForecast): HTMLElement[] {
  if (!fuentes || !columnas || h !== 'frc') return [];
  return SEGMENTADORES.frc.map(s => {
    const f = fuentes![s.fuente as 'frc'];
    return s.campo === 'Semana'
      ? segSemanas('frc', itemsDe(f, 'Semana').filter((x): x is number => typeof x === 'number'), false)
      : segLista('frc', s.campo, f);
  });
}

// ---------- Resumen de la hoja (tarjetas de arriba) ----------

function kpi(etiqueta: string, valor: string, sub?: string, clase = ''): HTMLElement {
  const k = crear('div', `fc-card fc-kpi ${clase}`.trim());
  k.append(crear('p', 'fc-kpi-etiqueta', etiqueta), crear('p', 'fc-kpi-valor', valor));
  k.lastElementChild!.setAttribute('title', valor);
  if (sub) k.append(crear('p', 'fc-kpi-sub', sub));
  return k;
}
const resumenLista = (xs: readonly string[], varios: string) => (xs.length === 1 ? xs[0] : xs.length ? `${xs.length} ${varios}` : '—');
function kpisFrc(c: ColumnasForecast, f: Fuente): HTMLElement[] {
  const centros = segmentos.frc.Centro, semanas = segmentos.frc.Semana as number[] | null;
  const todos = itemsDe(f, 'Centro');
  const elegidos = (centros ?? todos).map(String);
  const regionales = [...new Set(elegidos.map(x => regionalDe.get(x) ?? '#N/A'))];
  const cods = elegidos.length <= 3 ? elegidos.flatMap(x => codsDe.get(x) ?? []) : [];
  const una = semanas?.length === 1 ? infoSemanas.frc.get(semanas[0]) : undefined;
  return [
    kpi('Filas en la hoja', miles(c.fecha.length), rangoFrc ? `${fecha(rangoFrc[0])} – ${fecha(rangoFrc[1])}` : undefined),
    kpi('Centro', !centros ? 'Todos' : centros.length === 1 ? String(centros[0]) : `${miles(centros.length)} centros`, !centros ? `${miles(todos.length)} centros` : cods.length ? `Cód. ${cods.join(', ')}` : `${miles(centros.length)} de ${miles(todos.length)}`),
    kpi('Regional', resumenLista(regionales, 'regionales'), regionales.length > 1 ? regionales.join(', ') : undefined),
    kpi('Semana · Año', una ? `${semanas![0]} · ${partes(una.lunes + 3).a}` : semanas ? `${miles(semanas.length)} semanas` : 'Todas', una ? rangoCorto(una.lunes, una.lunes + 6) : semanas ? semanas.join(', ') : undefined, 'fc-kpi-oscuro'),
  ];
}
function kpisValidacion(c: ColumnasForecast, f: Fuente, t: TablaForecast, r: ResultadoTabla): HTMLElement[] {
  const regional = resumenFiltro(f, 'Regional', filtrosDe(t).Regional);
  const rango = minMax(c.validacion.fecha);
  const semanas = rango ? [semanaDe(c, rango[0]), semanaDe(c, rango[1])] : null;
  return [
    kpi('Filas en la hoja', miles(c.validacion.fecha.length), rango ? `${fecha(rango[0])} – ${fecha(rango[1])}` : undefined),
    kpi('Regional', regional, 'la de la tabla dinámica'),
    kpi('Semanas', semanas ? (semanas[0] === semanas[1] ? String(semanas[0]) : `${semanas[0]} – ${semanas[1]}`) : '—'),
    kpi(`Demanda total${regional === 'Todas' ? '' : ` ${regional}`}`, `${entero(r.total)} hl`, undefined, 'fc-kpi-oscuro'),
  ];
}
function kpisCubo(c: ColumnasForecast): HTMLElement[] {
  const semanas = semanasCubo(c);
  const meses = [...new Set(semanas.map(s => infoSemanas.tdcubo.get(s)).filter((x): x is InfoSemana => !!x).map(i => `${MESES[i.mes].slice(0, 3)} · ${i.ano}`))];
  const distintos = (k: number) => [...new Set(c.cubo.map(f => f[k]).filter(d => d !== null && d !== undefined && d !== BLANCO && d !== '').map(String))];
  return [
    kpi('Filas en la hoja', miles(c.cubo.length)),
    kpi(semanas.length === 1 ? 'Semana' : 'Semanas', semanas.length ? semanas.join(', ') : '—'),
    kpi('Mes · Año', meses.length ? meses.join(', ') : '—'),
    kpi('Tipo · Regional', `${resumenLista(distintos(0), 'tipos')} · ${resumenLista(distintos(4), 'regionales')}`),
  ];
}
/** La fórmula del FRC Día del CuboW, arriba a la derecha. */
function formulaCubo(): HTMLElement {
  const caja = crear('div', 'fc-formula');
  caja.setAttribute('role', 'note');
  caja.append(
    crear('p', undefined, 'Cómo se calcula el FRC Día'), crear('span', 'fc-formula-caja fc-amarilla', 'FRC Día'), crear('span', 'fc-formula-signo', '='),
    crear('span', 'fc-formula-caja', 'hl'), crear('span', 'fc-formula-signo', '÷'), crear('span', 'fc-formula-caja', '6'), crear('small', undefined, 'lunes a sábado'),
  );
  return caja;
}

// ---------- Datos de cada hoja ----------

interface ColumnaDatos extends Col<number> { csv?: (i: number) => string }
interface OpcionesDatos {
  id: string; titulo: string; letras: string; nota: string; cols: readonly ColumnaDatos[]; n: number; textoFila: (i: number) => string;
  /** Las columnas que se ven de entrada; con esto aparece el botón «Columnas» para elegirlas. */
  porDefecto?: readonly string[];
  /** Texto después de las filas («ordenado por hl…»). */
  detalle?: string;
  buscar?: string;
  /** Barra de filtros sobre la tabla (el buscador va en ella). */
  arriba?: HTMLElement;
  orden?: (a: number, b: number) => number;
  /** El filtro de la barra de arriba que está puesto (null = ninguno). */
  pasa?: () => ((i: number) => boolean) | null;
  /** Lo que descarga «Exportar», si no son las columnas que se ven. */
  csv?: readonly { titulo: string; valor: (i: number) => string }[];
  /** Panel a la derecha de la tabla (la tabla dinámica de Validación diaria). */
  panel?: HTMLElement;
  oscura?: boolean;
  /** Botón extra en el pie (Copiar lista). */
  extraPie?: HTMLElement;
}
/**
 * Los datos de la hoja tal como están, con buscador, filtros, las columnas que se quieren ver (se recuerdan) y páginas.
 * También deja listo lo que descarga «Exportar» (con lo buscado y filtrado).
 */
function vistaDatos(o: OpcionesDatos): { el: HTMLElement; refrescar: () => void } {
  const { id, titulo, cols, n } = o;
  const seccion = crear('section', `fc-card fc-datos${o.panel ? ' fc-con-panel' : ''}${o.oscura ? ' fc-datos-oscura' : ''}`);
  seccion.setAttribute('aria-label', titulo);
  const principal = crear('div', 'fc-datos-principal');
  const cabeza = crear('div', 'fc-datos-cabeza');
  const textos = crear('div', 'fc-datos-titulos');
  textos.append(crear('h3', undefined, titulo), crear('span', 'fc-etiqueta', `Columnas ${o.letras}`), crear('span', 'fc-datos-detalle', `${plural(n, 'fila', 'filas')}${o.detalle ? ` · ${o.detalle}` : ''}`));
  cabeza.append(textos);
  const buscar = crear('label', 'fc-buscar');
  const entrada = crear('input');
  entrada.type = 'search';
  entrada.placeholder = o.buscar ?? 'Buscar CD, SKU, descripción o fecha';
  entrada.setAttribute('aria-label', `Buscar en ${titulo}`);
  entrada.value = busquedas[id] ?? '';
  buscar.append(icono(LUPA), entrada);
  if (o.arriba) o.arriba.append(buscar); else cabeza.append(buscar);
  // Columnas que se ven (se recuerdan en este computador).
  const claveCols = `fc-columnas-${id}`;
  const deEntrada = () => new Set(o.porDefecto ?? cols.map(c => c.titulo));
  let vistas = deEntrada();
  if (o.porDefecto) {
    try { const g: unknown = JSON.parse(guardado(claveCols) ?? 'null'); if (Array.isArray(g) && g.some(x => cols.some(c => c.titulo === x))) vistas = new Set(g as string[]); } catch { /* Lo guardado no sirve: las de siempre. */ }
    const menu = crear('details', 'fc-columnas');
    const resumenMenu = crear('summary', 'fc-boton fc-boton-chico');
    resumenMenu.append(icono(COLUMNAS_ICONO), 'Columnas');
    const panel = crear('div', 'fc-columnas-panel');
    panel.setAttribute('role', 'group');
    panel.setAttribute('aria-label', 'Columnas que se ven');
    const casillas = cols.map(c => {
      const et = crear('label', 't1-casilla');
      const x = crear('input');
      x.type = 'checkbox';
      x.checked = vistas.has(c.titulo);
      x.addEventListener('change', () => {
        if (!x.checked && vistas.size <= 1) { x.checked = true; return; }
        if (x.checked) vistas.add(c.titulo); else vistas.delete(c.titulo);
        guardar(claveCols, JSON.stringify([...vistas]));
        dibujar();
      });
      et.append(x, crear('span', undefined, c.titulo));
      return { x, c, et };
    });
    const poner = (nuevas: Set<string>) => { vistas = nuevas; for (const k of casillas) k.x.checked = vistas.has(k.c.titulo); guardar(claveCols, JSON.stringify([...vistas])); dibujar(); };
    const acciones = crear('div', 'fc-columnas-acciones');
    const todas = crear('button', 'fc-enlace', 'Ver todas');
    todas.type = 'button';
    todas.addEventListener('click', () => poner(new Set(cols.map(c => c.titulo))));
    const pocas = crear('button', 'fc-enlace', 'Las de siempre');
    pocas.type = 'button';
    pocas.addEventListener('click', () => poner(deEntrada()));
    acciones.append(todas, pocas);
    panel.append(...casillas.map(k => k.et), acciones);
    menu.append(resumenMenu, panel);
    cabeza.append(menu);
  }
  const lugar = crear('div', 'fc-t-caja');
  const pie = crear('footer', 'fc-pie-tabla');
  if (o.arriba) principal.append(o.arriba);
  principal.append(cabeza, lugar, pie);
  seccion.append(principal);
  if (o.panel) seccion.append(o.panel);
  // Las filas que se ven (null = todas, en su orden), calculadas solo cuando cambia la búsqueda o los filtros.
  let ordenadas: number[] | null = null;
  let filas: number[] | null = null;
  let clave: string | null = null;
  let version = 0;
  const filtrar = () => {
    const q = (busquedas[id] ?? '').trim().toLowerCase();
    const k = `${version}|${q}`;
    if (k === clave) return;
    clave = k;
    if (o.orden && !ordenadas) ordenadas = Array.from({ length: n }, (_, i) => i).sort(o.orden);
    const pasa = o.pasa?.() ?? null;
    if (!q && !pasa) { filas = ordenadas; return; }
    const r: number[] = [];
    for (let j = 0; j < n; j++) {
      const i = ordenadas ? ordenadas[j] : j;
      if (pasa && !pasa(i)) continue;
      if (q && !o.textoFila(i).toLowerCase().includes(q)) continue;
      r.push(i);
    }
    filas = r;
  };
  const filtrado = () => !!(busquedas[id] ?? '').trim() || !!o.pasa?.();
  const dibujar = () => {
    filtrar();
    const m = filas ? filas.length : n;
    const total = Math.max(1, Math.ceil(m / porPaginaDatos));
    const pagina = Math.min(paginas[id] ?? 0, total - 1);
    paginas[id] = pagina;
    const desde = pagina * porPaginaDatos, hasta = Math.min(m, desde + porPaginaDatos);
    const indices: number[] = [];
    for (let k = desde; k < hasta; k++) indices.push(filas ? filas[k] : k);
    const conFiltro = filtrado();
    lugar.replaceChildren(tablaHtml(cols.filter(c => vistas.has(c.titulo)), indices, { etiqueta: titulo, vacia: conFiltro ? 'Nada coincide con lo buscado.' : 'La hoja no tiene datos.' }));
    const info = crear('p', 'fc-pie-info');
    if (m) info.append('Mostrando ', crear('strong', undefined, `${miles(desde + 1)}–${miles(hasta)}`), ` de ${plural(m, 'fila', 'filas')}`, conFiltro ? ` (de ${miles(n)})` : '');
    else info.append(conFiltro ? 'Nada coincide con lo buscado' : 'Sin filas');
    info.title = o.nota;
    const tamano = crear('label', 'fc-por-pagina');
    const lista = crear('select', 'fc-select');
    for (const k of [10, 25, 50, 100]) lista.append(new Option(String(k), String(k), false, k === porPaginaDatos));
    lista.addEventListener('change', () => { porPaginaDatos = Number(lista.value); guardar('fc-por-pagina', lista.value); paginas[id] = 0; dibujar(); pie.querySelector('select')?.focus(); });
    tamano.append('Filas por página', lista);
    const derecha = crear('div', 'fc-pie-derecha');
    derecha.append(tamano, paginador(pagina, total, (p, boton) => { paginas[id] = p; dibujar(); enfocarPagina(pie, boton); }, `Páginas de ${titulo}`));
    if (o.extraPie) derecha.append(o.extraPie);
    pie.replaceChildren(info, derecha);
  };
  let espera = 0;
  entrada.addEventListener('input', () => { clearTimeout(espera); espera = window.setTimeout(() => { busquedas[id] = entrada.value; paginas[id] = 0; dibujar(); }, 250); });
  dibujar();
  exportar = () => {
    filtrar();
    const lista = filas;
    const salida = o.csv ?? cols.map(c => ({ titulo: c.titulo, valor: c.csv ?? c.valor }));
    const filasCsv = function* () {
      const m = lista ? lista.length : n;
      for (let k = 0; k < m; k++) { const i = lista ? lista[k] : k; yield salida.map(c => c.valor(i)); }
    };
    const buscado = (busquedas[id] ?? '').trim();
    descargarCsv(nombreArchivo(`${TITULO_HOJA[hoja]}${buscado ? ` - ${buscado}` : ''}`), salida.map(c => c.titulo), filasCsv());
  };
  return { el: seccion, refrescar: () => { version++; paginas[id] = 0; dibujar(); } };
}

function datosFrc(c: ColumnasForecast, f: Fuente): HTMLElement {
  const cols = COLUMNAS_FRC.map((titulo): ColumnaDatos => {
    const get = f.campo(titulo);
    if (titulo === 'Fecha') return { titulo, valor: i => fecha(c.fecha[i]) };
    if (titulo === 'Forecast Día') return { titulo, derecha: true, fuerte: true, valor: i => decimal(c.valor[i]), csv: i => numeroCsv(c.valor[i]) };
    return { titulo, mono: MONO.has(titulo), fuerte: titulo === 'SKU', valor: i => String(get(i)) };
  });
  const cod = f.campo('Cód.'), sku = f.campo('SKU'), centro = f.campo('Centro'), desc = f.campo('Descripción');
  return vistaDatos({
    id: 'frc', titulo: 'Datos de la hoja', letras: 'A:N', nota: `Origen: ${c.origen.frc || '—'}`, cols, n: c.fecha.length,
    textoFila: i => `${cod(i)} ${sku(i)} ${centro(i)} ${desc(i)} ${fecha(c.fecha[i])}`,
    porDefecto: ['Fecha', 'Cód.', 'Centro', 'SKU', 'Descripción', 'Forecast Día', 'Llave 2', 'Semana'],
  }).el;
}
function datosValidacion(c: ColumnasForecast, f: Fuente, panel: HTMLElement): HTMLElement {
  const cols = COLUMNAS_VALIDACION.map((titulo): ColumnaDatos => {
    const get = f.campo(titulo);
    if (titulo === 'Categoria') return { titulo: 'Categoría', valor: i => String(get(i)), dibujar: (i, td) => { const x = String(get(i)); if (x) td.append(pildora(x)); } };
    if (titulo === 'Fecha') return { titulo, clase: 'fc-fecha', valor: i => fecha(get(i) as number) };
    if (titulo === 'hl') return { titulo, derecha: true, fuerte: true, valor: i => decimal(get(i) as number), csv: i => numeroCsv(get(i) as number) };
    if (titulo === 'Semana') return { titulo, clase: 'fc-centro', valor: i => String(get(i)), dibujar: (i, td) => { td.append(pildora(String(get(i)), 'gris')); } };
    return { titulo, mono: MONO.has(titulo), fuerte: titulo === 'SKU', clase: titulo === 'Tipo' || titulo === 'Regional' ? 'fc-suave' : undefined, valor: i => String(get(i)) };
  });
  const cd = f.campo('CD'), sku = f.campo('SKU'), cat = f.campo('Categoria');
  return vistaDatos({
    id: 'validacion', titulo: 'Demanda diaria', letras: 'A:H', nota: `Origen: ${c.origen.validacion || '—'}`, cols, n: c.validacion.fecha.length,
    textoFila: i => `${cd(i)} ${sku(i)} ${cat(i)} ${fecha(c.validacion.fecha[i])}`, panel,
    csv: COLUMNAS_VALIDACION.map((titulo, k) => ({ titulo, valor: cols[k].csv ?? cols[k].valor })),
  }).el;
}
/** Lo elegido en los filtros del CuboW, por columna (vacío = todos). */
const filtrosCubo: Record<number, string> = {};
function datosCubo(c: ColumnasForecast): HTMLElement {
  const filas = c.cubo;
  const txt = (i: number, k: number) => { const d = filas[i][k]; return d === null || d === undefined || d === BLANCO ? '' : String(d); };
  const hl = (i: number) => (typeof filas[i][14] === 'number' ? filas[i][14] as number : 0);
  const valores = (k: number) => [...new Set(filas.map((_, i) => txt(i, k)).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
  const dos = (x: number) => x.toLocaleString('es-CO', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  let vista: { refrescar: () => void } | null = null;
  const barra = crear('div', 'fc-cubo-filtros');
  barra.setAttribute('role', 'group');
  barra.setAttribute('aria-label', 'Filtros de los datos del CuboW');
  // Regional OP: un botón por regional.
  const regionales = valores(5);
  if (filtrosCubo[5] && !regionales.includes(filtrosCubo[5])) filtrosCubo[5] = '';
  const grupo = crear('div', 'fc-cubo-grupo');
  const botones = crear('div', 'fc-cubo-botones');
  botones.setAttribute('role', 'group');
  botones.setAttribute('aria-label', 'Regional OP');
  const marcar = () => { for (const b of botones.children) b.setAttribute('aria-pressed', String((b as HTMLElement).dataset.valor === (filtrosCubo[5] ?? ''))); };
  for (const v of ['', ...regionales]) {
    const b = crear('button', 'fc-cubo-boton', v || 'Todas');
    b.type = 'button';
    b.dataset.valor = v;
    b.addEventListener('click', () => { filtrosCubo[5] = v; marcar(); vista?.refrescar(); });
    botones.append(b);
  }
  marcar();
  grupo.append(crear('span', 'fc-cubo-etiqueta', 'Regional OP'), botones);
  barra.append(grupo);
  for (const [k, etiqueta, todos] of [[10, 'Categoría', 'Todas'], [7, 'Depósito', 'Todos'], [11, 'Marca', 'Todas'], [12, 'Envase', 'Todos']] as const) {
    const lista = valores(k);
    if (!lista.length) continue;
    if (filtrosCubo[k] && !lista.includes(filtrosCubo[k])) filtrosCubo[k] = '';
    const et = crear('label', 'fc-cubo-grupo');
    const sel = crear('select', 'fc-select');
    sel.append(new Option(todos, ''), ...lista.map(v => new Option(v, v)));
    sel.value = filtrosCubo[k] ?? '';
    sel.addEventListener('change', () => { filtrosCubo[k] = sel.value; vista?.refrescar(); });
    et.append(crear('span', 'fc-cubo-etiqueta', etiqueta), sel);
    barra.append(et);
  }
  const pasa = () => {
    const activos = Object.entries(filtrosCubo).filter(([, v]) => v).map(([k, v]) => [Number(k), v] as const);
    return activos.length ? (i: number) => activos.every(([k, v]) => txt(i, k) === v) : null;
  };
  const cols: ColumnaDatos[] = [
    { titulo: 'Depósito · CD', valor: i => `${txt(i, 7)} ${txt(i, 6)}`, dibujar: (i, td) => dosRenglones(td, txt(i, 7) || txt(i, 6), txt(i, 6), true) },
    { titulo: 'Regional OP', clase: 'fc-suave', valor: i => txt(i, 5) },
    { titulo: 'Producto', valor: i => `${txt(i, 9)} SKU ${txt(i, 8)}`, dibujar: (i, td) => dosRenglones(td, txt(i, 9) || `SKU ${txt(i, 8)}`, `SKU ${txt(i, 8)}`) },
    { titulo: 'Marca', valor: i => txt(i, 11) },
    { titulo: 'Envase', valor: i => `${txt(i, 12)} ${txt(i, 13)}`, dibujar: (i, td) => { const e = txt(i, 12), cap = txt(i, 13); if (e) td.append(pildora(e)); if (cap) td.append(crear('span', 'fc-celda-junto', cap)); } },
    { titulo: 'hl semana', derecha: true, valor: i => dos(hl(i)) },
    { titulo: 'FRC Día', derecha: true, fuerte: true, resaltada: true, valor: i => dos(hl(i) / 6) },
  ];
  const v = vistaDatos({
    id: 'cubo', titulo: 'Datos de la hoja', letras: 'A:P', detalle: 'ordenado por hl, de mayor a menor', nota: `FRC Día (P) = hl / 6 · Origen: ${c.origen.cubo || '—'}`,
    cols, n: filas.length, textoFila: i => `${txt(i, 6)} ${txt(i, 7)} ${txt(i, 8)} ${txt(i, 9)} ${txt(i, 11)}`, buscar: 'Buscar CD, SKU o descripción',
    arriba: barra, orden: (a, b) => hl(b) - hl(a), pasa,
    csv: COLUMNAS_CUBO.map((titulo, k) => ({ titulo, valor: k === 14 ? (i: number) => numeroCsv(hl(i)) : k === 15 ? (i: number) => numeroCsv(hl(i) / 6) : (i: number) => txt(i, k) })),
  });
  vista = v;
  return v.el;
}
function datosPlana(td: TdCuboW): HTMLElement {
  const p = td.plana;
  const cols: ColumnaDatos[] = [
    { titulo: 'Fecha', valor: i => fecha(p[i].fecha) },
    { titulo: 'CD', mono: true, valor: i => p[i].cd },
    { titulo: 'SKU', fuerte: true, valor: i => String(p[i].sku) },
    { titulo: 'FRC Día', derecha: true, fuerte: true, valor: i => entero(p[i].valor), csv: i => numeroCsv(p[i].valor) },
  ];
  // «Copiar lista»: las filas sin títulos, listas para pegarlas al final de FRC Día en el Excel.
  const copiar = crear('button', 'fc-boton fc-boton-chico');
  copiar.type = 'button';
  copiar.title = 'Copia las filas (sin títulos) para pegarlas en Excel';
  const texto = crear('span', undefined, 'Copiar lista');
  copiar.append(icono('M9 9h10v11H9zM5 15V4h10'), texto);
  copiar.addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(p.map(x => [fecha(x.fecha), x.cd, String(x.sku), numeroCsv(x.valor)].join('\t')).join('\r\n'));
      texto.textContent = `Copiadas ${miles(p.length)} filas`;
    } catch { texto.textContent = 'No se pudo copiar'; }
    setTimeout(() => { texto.textContent = 'Copiar lista'; }, 2500);
  });
  return vistaDatos({
    id: 'plana', titulo: 'Lista para FRC Día', letras: 'F:I', detalle: `cada día de la semana ${td.semana} con todas las filas de B:D`, nota: 'Lo que se pega al final de FRC Día',
    cols, n: p.length, textoFila: i => `${p[i].cd} ${p[i].sku} ${fecha(p[i].fecha)}`, buscar: 'Buscar CD, SKU o fecha', oscura: true, extraPie: copiar,
  }).el;
}

// ---------- TD Cubo W ----------

/** «14 – 19 de diciembre». */
function rangoLargo(desde: number, hasta: number): string {
  const a = partes(desde), b = partes(hasta);
  return a.m === b.m ? `${a.d} – ${b.d} de ${MESES[b.m].toLowerCase()}` : `${a.d} de ${MESES[a.m].toLowerCase()} – ${b.d} de ${MESES[b.m].toLowerCase()}`;
}
/** Lo que ya tiene FRC Día de los días de la semana. */
function avisoTd(td: TdCuboW, clase = 'fc-aviso'): HTMLElement {
  const dias = new Set(td.dias);
  let ya = 0;
  for (const d of columnas!.fecha) if (dias.has(d)) ya++;
  return crear('p', clase, ya
    ? `FRC Día ya tiene ${plural(ya, 'fila', 'filas')} de esos días${ya === td.plana.length ? ': la semana ya está pasada.' : ': al pasar la semana se reemplazan.'}`
    : 'FRC Día aún no tiene esos días: pasa la semana para agregarlos.');
}
function botonPasar(td: TdCuboW | null): HTMLElement {
  const b = crear('button', 'fc-boton fc-boton-amarillo');
  b.type = 'button';
  b.dataset.escribe = '';
  b.disabled = !td || !td.plana.length;
  b.append(crear('span', undefined, td ? `Pasar la semana ${td.semana} al FRC Día` : 'Elige una semana'), icono('M5 12h14m-5-5 5 5-5 5'));
  b.addEventListener('click', () => { if (td) revisarSemana(td); });
  return b;
}
function tituloPaso(n: number, texto: string): HTMLElement {
  const t = crear('h3', 'fc-paso-titulo');
  t.append(crear('span', 'fc-paso-num', String(n)), texto);
  return t;
}
/** TD Cubo W en tres pasos: elegir la semana, verla repartida en 6 días y revisar el control antes de pasarla. */
function pasosTd(c: ColumnasForecast, td: TdCuboW | null): HTMLElement {
  const caja = crear('section', 'fc-card fc-pasos');
  caja.setAttribute('aria-label', 'Pasar una semana del CuboW al FRC Día');
  const arriba = crear('div', 'fc-pasos-arriba');
  // 1. La semana (el segmentador de la hoja).
  const p1 = crear('div', 'fc-paso');
  p1.append(tituloPaso(1, 'Elige la semana'));
  const semanas = semanasCubo(c);
  const grilla = crear('div', 'fc-pasos-semanas');
  grilla.dataset.seg = 'tdcubo|Semana';
  grilla.setAttribute('role', 'group');
  grilla.setAttribute('aria-label', 'Semana del CuboW');
  for (const s of semanas) {
    const i = infoSemanas.tdcubo.get(s);
    const b = crear('button', 'fc-semana', String(s));
    b.type = 'button';
    b.dataset.clave = claveDato(s);
    b.title = i ? `Semana ${s}: ${rangoCorto(i.lunes, i.lunes + 5)}` : `Semana ${s}`;
    b.setAttribute('aria-pressed', String(td?.semana === s));
    b.addEventListener('click', () => elegirSegmento('tdcubo', 'Semana', semanas, s, false, true));
    grilla.append(b);
  }
  p1.append(grilla);
  if (td) {
    const info = crear('p', 'fc-paso-semana');
    info.append(crear('span', undefined, `Semana ${td.semana}`), crear('strong', undefined, rangoLargo(td.dias[0], td.dias[5])));
    p1.append(info);
  }
  // 2. Los 6 días (la tabla FRC Día por fecha, K:L).
  const p2 = crear('div', 'fc-paso fc-paso-dias');
  const cabeza = crear('div', 'fc-paso-cabeza');
  cabeza.append(tituloPaso(2, 'Se reparte en 6 días'));
  const tf = TABLAS_FORECAST.find(x => x.id === 'cubo-fecha')!;
  const referencia = crear('button', 'fc-referencia');
  referencia.type = 'button';
  referencia.title = 'Ver toda la tabla';
  referencia.append(`${tf.titulo.replace(/ \(.*\)$/, '')} · `, crear('span', 'fc-mono', `${tf.nombre} · ${tf.rango}`));
  referencia.addEventListener('click', () => abrirVer(tf, referencia));
  cabeza.append(referencia);
  p2.append(cabeza);
  const dias = crear('div', 'fc-dias');
  const f = td ? fuenteDe(tf) : null;
  if (td && f) {
    const r = calcular(tf, f, filtrosDe(tf));
    const porDia = new Map(r.filas.filter(x => x.total === undefined && typeof x.etiquetas[0] === 'number').map(x => [x.etiquetas[0] as number, x.valor]));
    const maximo = Math.max(0, ...porDia.values());
    for (const d of td.dias) {
      const v = porDia.get(d) ?? 0;
      const dia = crear('div', 'fc-dia');
      const p = partes(d);
      const arribaDia = crear('div', 'fc-dia-cabeza');
      arribaDia.append(crear('strong', undefined, DIAS_CORTOS[diaSemana(d)]), crear('span', undefined, `${p.d} ${MESES_CORTOS[p.m]}`));
      const barra = crear('span', 'fc-part-barra');
      const relleno = crear('i');
      relleno.style.width = `${maximo > 0 ? (v / maximo) * 100 : 0}%`;
      barra.append(relleno);
      dia.append(arribaDia, crear('p', 'fc-dia-valor', entero(v)), barra);
      dias.append(dia);
    }
  } else dias.append(crear('p', 'fc-vacia', 'Elige una semana.'));
  p2.append(dias);
  arriba.append(p1, p2);
  // 3. El control O1:Q1 y el botón para pasar la semana.
  const banda = crear('div', 'fc-banda');
  banda.append(tituloPaso(3, 'Revisa y pasa'));
  if (td) {
    const diferencia = Math.abs(td.totalPorSeis - td.sumaLista) < 1e-6 ? 0 : td.totalPorSeis - td.sumaLista;
    const cifra = (etiqueta: string, v: number) => { const x = crear('div', 'fc-banda-cifra'); x.append(crear('span', undefined, etiqueta), crear('strong', undefined, entero(v))); return x; };
    const cuentas = crear('div', 'fc-banda-cuentas');
    cuentas.append(cifra('Total por CD × 6', td.totalPorSeis), crear('span', 'fc-banda-signo', diferencia === 0 ? '=' : '≠'), cifra('Suma de la lista', td.sumaLista),
      crear('span', `fc-cuadra${diferencia === 0 ? '' : ' fc-no-cuadra'}`, diferencia === 0 ? '✓ Diferencia 0 · cuadra' : `Diferencia ${entero(diferencia)} · no cuadra`));
    const final = crear('div', 'fc-banda-final');
    final.append(avisoTd(td, 'fc-banda-nota'), botonPasar(td));
    banda.append(cuentas, final);
  } else {
    const final = crear('div', 'fc-banda-final');
    final.append(crear('p', 'fc-banda-nota', 'Elige una semana del CuboW.'), botonPasar(null));
    banda.append(final);
  }
  caja.append(arriba, banda);
  return caja;
}

// ---------- Dibujo de la hoja ----------

const SIN_CUBO = 'Aún no hay CuboW: sube el «Cubo 2026» (con él el FRC sale igual al del Excel), el libro o el CuboW que sale del cubo.';
function pintar() {
  if (!columnas || !fuentes) return;
  cerrarFiltro(false);
  const c = columnas;
  porId('fcCeja').textContent = CEJA[hoja];
  const titulo = porId('fcHojaT');
  titulo.textContent = TITULO_HOJA[hoja];
  if (hoja === 'validacion') {
    const oculta = crear('span', 'fc-insignia-suave fc-oculta');
    oculta.append(icono('M3 3l18 18M10.6 6.2A9.7 9.7 0 0 1 12 6c5.5 0 9 6 9 6a15 15 0 0 1-2.8 3.4M6.6 6.6C4.2 8.2 3 12 3 12s3.5 6 9 6a8.6 8.6 0 0 0 4.4-1.2M9.9 9.9a3 3 0 0 0 4.2 4.2'), 'Hoja oculta en el Excel');
    titulo.append(oculta);
  }
  porId('fcHojaS').textContent = DESCRIPCION[hoja];
  const lateral = porId('fcLateral');
  lateral.replaceChildren(...lateralDe(hoja));
  lateral.hidden = !lateral.childElementCount;
  porId('fcCuerpo').classList.toggle('fc-sin-lateral', lateral.hidden);
  const acciones = porId('fcAcciones'), kpis = porId('fcKpis'), extra = porId('fcExtra'), abajo = porId('fcAbajo');
  acciones.replaceChildren();
  kpis.replaceChildren();
  extra.replaceChildren();
  abajo.replaceChildren();
  exportar = null;
  let tablas = TABLAS_FORECAST.filter(t => t.hoja === hoja);
  if (hoja === 'frc') {
    kpis.append(...kpisFrc(c, fuentes.frc));
    extra.append(datosFrc(c, fuentes.frc));
  } else if (hoja === 'validacion') {
    // Su única tabla dinámica va al lado de los datos.
    const t = tablas[0];
    const r = calcular(t, fuentes.validacion, filtrosDe(t));
    kpis.append(...kpisValidacion(c, fuentes.validacion, t, r));
    extra.append(datosValidacion(c, fuentes.validacion, panelValidacion(t, fuentes.validacion)));
    tablas = [];
  } else if (hoja === 'cubo') {
    acciones.append(formulaCubo());
    kpis.append(...kpisCubo(c));
    extra.append(c.cubo.length ? datosCubo(c) : crear('p', 'fc-aviso', SIN_CUBO));
  } else if (!c.cubo.length) {
    extra.append(crear('p', 'fc-aviso', SIN_CUBO));
    tablas = [];
  } else {
    // La tabla por fecha va en el paso 2; la lista F:I, debajo de las tablas.
    const td = tdDeHoja();
    extra.append(pasosTd(c, td));
    tablas = tablas.filter(t => t.id !== 'cubo-fecha');
    if (td) abajo.append(datosPlana(td));
  }
  porId<HTMLButtonElement>('fcExportar').disabled = !exportar;
  pintarDinamicas(tablas);
  if (verAbierto) pintarVer();
}
porId('fcExportar').addEventListener('click', () => exportar?.());
// Si cambia el ancho de la ventana, las tarjetas se vuelven a emparejar.
let anchoPagina = innerWidth, esperaAncho = 0;
addEventListener('resize', () => {
  clearTimeout(esperaAncho);
  esperaAncho = window.setTimeout(() => {
    if (Math.abs(innerWidth - anchoPagina) < 30) return;
    anchoPagina = innerWidth;
    cerrarFiltro(false);
    if (columnas && !porId('fcTablero').hidden) pintar();
  }, 300);
});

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
    if (l.cubo) { const r = cuboReciente(l.cubo, hoyLocal()); if (r.anteriores.length) { l.cubo = r.filas; l.cuboAnteriores = r.anteriores; } }
    revisarArchivo(l, a.name);
  } catch (error) {
    avance(error instanceof TypeError ? 'No se pudo leer el archivo. ¿Es un Excel (.xlsx, .xlsm, .xls o .xlsb)?' : (error as Error).message, 'error');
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
/** «1 a 47» si las semanas van seguidas; si no, la lista. */
const listaSemanas = (s: readonly number[]) => s.length > 2 && s.every((x, i) => !i || x === s[i - 1] + 1) ? `${s[0]} a ${s[s.length - 1]}` : s.join(', ');
const rangoDias = (dias: readonly number[]) => { const r = minMax(dias); return r ? `del ${fecha(r[0])} al ${fecha(r[1])}` : ''; };

function revisarArchivo(l: LecturaForecast, archivo: string) {
  const lineas: string[] = [];
  if (l.frc) lineas.push(`FRC Día: ${plural(l.frc.fecha.length, 'fila', 'filas')} ${rangoDias(l.frc.fecha)}. Reemplaza el FRC Día guardado${columnas?.fecha.length ? ` (hoy tiene ${miles(columnas.fecha.length)} filas)` : ''}.`);
  if (l.validacion) lineas.push(`Validación diaria: ${plural(l.validacion.fecha.length, 'fila', 'filas')} ${rangoDias(l.validacion.fecha)}.`);
  if (l.cubo) {
    const semanas = [...new Set(l.cubo.map(f => f[3]).filter((s): s is number => typeof s === 'number'))].sort((a, b) => a - b);
    lineas.push(`CuboW: ${plural(l.cubo.length, 'fila', 'filas')}${semanas.length ? ` de la${semanas.length === 1 ? '' : 's'} semana${semanas.length === 1 ? '' : 's'} ${semanas.join(', ')}` : ''}.${l.frc ? '' : ' Después, en la hoja TD Cubo W, pasa la semana al FRC Día.'}`);
    if (l.cuboAnteriores?.length) lineas.push(`El archivo trae el pronóstico de todo el año: se toman las semanas ${semanas.join(', ')}. Las anteriores (${listaSemanas(l.cuboAnteriores)}) ya pasaron y no se guardan.`);
    if (l.cuboOmitidas) lineas.push(`Del cubo se toma solo el Pronóstico de la regional Norte, como el CuboW del libro: se dejan ${plural(l.cuboOmitidas, 'fila', 'filas')} de Venta, Agotado, otras regionales y los filtros de Power BI.`);
    const juntado = juntarForecast(columnas, l, archivo);
    for (const s of semanas) {
      const faltan = mesesQueFaltan(l.cubo, s, diasDeSemanaCubo(juntado, s));
      if (faltan.length) lineas.push(`La semana ${s} viene incompleta: le faltan los días de ${faltan.map(m => MESES[m - 1].toLowerCase()).join(' y ')} (el archivo está filtrado por mes). No la pases al FRC Día: exporta del cubo esa semana sin filtrar el mes.`);
    }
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
  const faltan = mesesQueFaltan(columnas.cubo, td.semana, td.dias);
  abrirDialogo(`Pasar la semana ${td.semana} al FRC Día`, `Del ${fecha(td.dias[0])} al ${fecha(td.dias[5])} (lunes a sábado)`, [
    ...(faltan.length ? [`Ojo: esta semana viene incompleta en el CuboW, sin los días de ${faltan.map(m => MESES[m - 1].toLowerCase()).join(' y ')} (se exportó del cubo filtrando el mes). Su forecast sale más bajo que el real: mejor sube el cubo de esa semana sin filtrar el mes.`] : []),
    `Se pegan las ${miles(td.plana.length)} filas de la lista F:I (${miles(porDia)} por día) al final de FRC Día, como en el Excel.`,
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
const AVISO_INVENTARIO = 'También pasa al Inventario el FRC Semanal (de la semana pasada en adelante), como la tabla FRC Semanal del 1.1, y el FRC Día de cada CD y SKU: con ellos salen el FRC W y el FRC de todos los días, como el BUSCARV del 1.1.';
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

/**
 * Cuántos días atrás pasa el FRC Día al Inventario: medio año largo, para cubrir todo el inventario del semestre (el
 * FRC del 1.1 es un BUSCARV al forecast y cambia en los días pasados cuando la jefa actualiza el forecast).
 */
const DIAS_FRC_DIA = 200;
/**
 * Pasa al Inventario el FRC Día (frcDiaDe) de los últimos DIAS_FRC_DIA días en adelante: con él sale el FRC de cada
 * fila, como la columna FRC del 1.1. Cada día que pasa reemplaza el guardado; los más viejos se quedan como estaban.
 */
async function pasarFrcDiaAlInventario(datos: ColumnasForecast): Promise<void> {
  const frc = frcDiaDe(datos, hoyLocal() - DIAS_FRC_DIA);
  if (!frc) return;
  let desde = Infinity, hasta = -Infinity;
  for (const d of frc.fecha) { if (d < desde) desde = d; if (d > hasta) hasta = d; }
  const respuesta = await fetch('/api/inventario/cargar/frc_dia', {
    method: 'POST', body: await comprimir(JSON.stringify(frc)),
    headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(`Forecast · FRC Día del ${fecha(desde)} al ${fecha(hasta)}`) },
  });
  if (respuesta.status === 401) { location.replace('/'); return; }
  const r = await respuesta.json().catch(() => ({}));
  if (!respuesta.ok) throw new Error(r.error || 'No se pudo guardar el FRC Día.');
}

/**
 * Si el Inventario aún no tiene el FRC Día del forecast guardado (se guardó el forecast antes de que existiera, o falló
 * al pasarlo), se pasa al abrir la página, sin que haya que volver a subir el forecast. Sin permiso o sin conexión no
 * dice nada: se intenta la próxima vez.
 */
async function sincronizarFrcDia(datos: ColumnasForecast, c: Carga) {
  try {
    const guardado = (await consultarEstados()).complementos.frc_dia;
    if (guardado && Date.parse(guardado.creado_en) >= Date.parse(c.creado_en)) return;
    await pasarFrcDiaAlInventario(datos);
  } catch { /* Se intenta la próxima vez que se abra la página. */ }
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
    const motivo = (error: unknown) => (error instanceof TypeError ? 'sin conexión' : (error as Error).message);
    try {
      const semanas = await pasarFrcAlInventario(datos);
      const conSemanal = semanas.length ? `${mensaje} También quedó en el Inventario el FRC Semanal de la${semanas.length === 1 ? '' : 's'} semana${semanas.length === 1 ? '' : 's'} ${semanas.join(' y ')}` : mensaje;
      try {
        await pasarFrcDiaAlInventario(datos);
        avance(semanas.length ? `${conSemanal} y el FRC Día de cada CD y SKU.` : `${mensaje} También quedó en el Inventario el FRC Día de cada CD y SKU.`, 'ok');
      } catch (error) {
        avance(`${semanas.length ? `${conSemanal}.` : mensaje} Pero el FRC Día no pasó al Inventario (${motivo(error)}): se vuelve a intentar al abrir esta página.`, 'error');
      }
    } catch (error) {
      avance(`${mensaje} Pero el FRC Semanal no pasó al Inventario (${motivo(error)}). Vuelve a guardar para reintentarlo.`, 'error');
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

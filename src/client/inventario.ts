// Inventario Regional Norte (Service level). Trae del servidor el inventario guardado (todas las cargas juntas, en
// columnas) y calcula TODO en el navegador (las reglas del Excel viven en src/shared). Las pestañas son las hojas del
// Excel «Inventario Regional Norte»: Ocupación (sus tablas, aquí abajo) y las demás (OS, Seg Día, Regional,
// Inventarios…), que son tablas dinámicas definidas en src/shared/hojas-inventario-definiciones.ts y dibujadas por
// inventario-hojas.ts. Los datos se suben en Carga de datos → ZEXI. Tema, usuario y salida: modulos.ts.
import { porId } from './dom';
import { fechaDeDia, isoDeDia } from '../shared/t1';
import {
  CDS_PLANTA, GERENCIA_DE_CD, LIMITES_OCUPACION, LIMITES_OCUPACION_PISO, calcularInventario, filasInventario, hlPorCd, luz, opcionesInventario, ordenOcupacion, semanaDeDia,
} from '../shared/inventario';
import type { FilaInventario, Luz, OcupacionCd, ResultadoInventario } from '../shared/inventario';
import { HOJAS } from '../shared/hojas-inventario-definiciones';
import { dimension, normal } from '../shared/pivote';
import type { Dato } from '../shared/pivote';
import { tablaDinamica } from './inventario-hojas';
import { crearMulti as crearMultiHoja } from './inventario-ui';
import {
  SIN_CONEXION, consultarEstado, crear, dias, fecha, fechaLarga, hl, mesDeDia, nombreMes, pct, pedirDatos, plural, porTexto, textoCarga,
} from './inventario-comun';
import type { CargaInventario } from './inventario-comun';

const SVG = 'http://www.w3.org/2000/svg';
const anchoTexto = (texto: string, tamano = 11.5) => texto.length * tamano * 0.58;

function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [nombre, valor] of Object.entries(atributos)) el.setAttribute(nombre, String(valor));
  if (texto !== undefined) el.textContent = texto;
  return el;
}
function icono(trazos: string): SVGSVGElement {
  const svg = nodo('svg', { viewBox: '0 0 24 24', class: 't1-ico', 'aria-hidden': 'true' });
  svg.append(nodo('path', { d: trazos }));
  return svg;
}

// ---------- Estado ----------

/** 'ocupacion' o el nombre de una hoja del Excel. */
type Pestana = string;
type Lista = 'gerencias' | 'cds' | 'canales' | 'categorias';
/** mes ('' = todos) y semana (0 = todas) solo acotan las fechas que se pueden elegir, como los segmentadores del Excel. */
interface Filtro { dia: number; mes: string; semana: number; gerencias: string[]; cds: string[]; canales: string[]; categorias: string[] }

let filas: FilaInventario[] | null = null;
let opciones: ReturnType<typeof opcionesInventario> | null = null;
let carga: CargaInventario | null = null;
let resultado: ResultadoInventario | null = null;
let cargando: Promise<void> | null = null;
const filtro: Filtro = { dia: 0, mes: '', semana: 0, gerencias: [], cds: [], canales: [], categorias: [] };
let diaPorDefecto = true;
let pestana: Pestana = 'ocupacion';
const PESTANA_OCUPACION_CDS = 'ocupacion-cds-y-mas';
const PESTANA_SEGUIMIENTO = 'seguimiento';
const PESTANA_OS = 'os';
const PESTANA_INV_INICIAL = 'inv-inicial';
const PESTANA_INVENTARIOS = 'inventarios';
let filtrosInventarios: string[] = [];
const multiInventarios = crearMultiHoja('inInventariosPortafolio', 'inInventariosPortafolioEt', 'Todos', elegidos => { filtrosInventarios = elegidos; pintarInventarios(); });
const PESTANA_PLANTAS = 'plantas';
const PESTANA_NATIVA = 'nativa';
const PESTANA_REGIONAL_NORTE = 'regional-norte';
const PESTANA_LLAVE_TSO = 'llave-tso';
const PESTANA_BLOQUEADOS = 'bloqueados';
const PESTANA_PORTAFOLIO_P = 'portafolio-p';
const PESTANA_PORTAFOLIO_SAI = 'portafolio-sai';
const PESTANA_REGIONAL_RES = 'regional-res';
interface FilaOcupacionCds { fecha: number; cd: string; total: number; capacidad: number }
let filasOcupacionCds: FilaOcupacionCds[] = [];
let portafoliosElegidosOcd: string[] = [];
type FiltroPlantas = 'mes' | 'fecha' | 'cd' | 'alm' | 'cc' | 'categoria' | 'tms' | 'empaque' | 'semana';
const filtrosPlantas: Record<FiltroPlantas, string[]> = { mes: [], fecha: [], cd: [], alm: [], cc: [], categoria: [], tms: [], empaque: [], semana: [] };
let filasPlantas: FilaInventario[] = [];
type FiltroNativa = 'tmsD1' | 'ce' | 'frc' | 'alm' | 'calidad' | 'empaque' | 'material' | 'so' | 'bloqueado' | 'portafolio' | 'fecha';
const camposNativa: FiltroNativa[] = ['tmsD1', 'ce', 'frc', 'alm', 'calidad', 'empaque', 'material', 'so', 'bloqueado', 'portafolio', 'fecha'];
const filtrosNativa: Record<FiltroNativa, string[]> = { tmsD1: [], ce: [], frc: [], alm: [], calidad: [], empaque: [], material: [], so: [], bloqueado: [], portafolio: [], fecha: [] };
let filasNativa: FilaInventario[] = [];
let ventanaFechasNativa = 0;
type FiltroRegionalRes = 'categoria' | 'material';
const filtrosRegionalRes: Record<FiltroRegionalRes, string[]> = { categoria: [], material: [] };
let filasRegionalRes: FilaInventario[] = [];
let fechaRegionalRes = 0;
const multiRegionalRes: Record<FiltroRegionalRes, ReturnType<typeof crearMultiHoja>> = {
  categoria: crearMultiHoja('inRrCategoria', 'inRrCategoriaEt', 'Todas', e => cambiarFiltroRegionalRes('categoria', e)),
  material: crearMultiHoja('inRrMaterial', 'inRrMaterialEt', 'Todos', e => cambiarFiltroRegionalRes('material', e)),
};
type FiltroPortafolioP = 'gerencia' | 'portafolio';
const filtrosPortafolioP: Record<FiltroPortafolioP, string[]> = { gerencia: [], portafolio: [] };
const multiPortafolioP: Record<FiltroPortafolioP, ReturnType<typeof crearMultiHoja>> = {
  gerencia: crearMultiHoja('inPortPgerencia', 'inPortPgerenciaEt', 'Todas', e => cambiarFiltroPortafolioP('gerencia', e)),
  portafolio: crearMultiHoja('inPortPportafolio', 'inPortPportafolioEt', 'Todos', e => cambiarFiltroPortafolioP('portafolio', e)),
};
const filtrosPortafolioSAI: Record<FiltroPortafolioP, string[]> = { gerencia: [], portafolio: [] };
const multiPortafolioSAI: Record<FiltroPortafolioP, ReturnType<typeof crearMultiHoja>> = {
  gerencia: crearMultiHoja('inPortSAIGerencia', 'inPortSAIGerenciaEt', 'Todas', e => cambiarFiltroPortafolioSAI('gerencia', e)),
  portafolio: crearMultiHoja('inPortSAIPortafolio', 'inPortSAIPortafolioEt', 'Todos', e => cambiarFiltroPortafolioSAI('portafolio', e)),
};
const multiNativa: Record<FiltroNativa, ReturnType<typeof crearMultiHoja>> = {
  tmsD1: crearMultiHoja('inNatTmsD1', 'inNatTmsD1Et', 'Todos', e => cambiarFiltroNativa('tmsD1', e)),
  ce: crearMultiHoja('inNatCe', 'inNatCeEt', 'Todos', e => cambiarFiltroNativa('ce', e)),
  frc: crearMultiHoja('inNatFrc', 'inNatFrcEt', 'Todos', e => cambiarFiltroNativa('frc', e)),
  alm: crearMultiHoja('inNatAlm', 'inNatAlmEt', 'Todos', e => cambiarFiltroNativa('alm', e)),
  calidad: crearMultiHoja('inNatCalidad', 'inNatCalidadEt', 'Todos', e => cambiarFiltroNativa('calidad', e)),
  empaque: crearMultiHoja('inNatEmpaque', 'inNatEmpaqueEt', 'Todos', e => cambiarFiltroNativa('empaque', e)),
  material: crearMultiHoja('inNatMaterial', 'inNatMaterialEt', 'Todos', e => cambiarFiltroNativa('material', e)),
  so: crearMultiHoja('inNatSo', 'inNatSoEt', 'Todos', e => cambiarFiltroNativa('so', e)),
  bloqueado: crearMultiHoja('inNatBloqueado', 'inNatBloqueadoEt', 'Todos', e => cambiarFiltroNativa('bloqueado', e)),
  portafolio: crearMultiHoja('inNatPortafolio', 'inNatPortafolioEt', 'Todos', e => cambiarFiltroNativa('portafolio', e)),
  fecha: crearMultiHoja('inNatFecha', 'inNatFechaEt', 'Todas', e => cambiarFiltroNativa('fecha', e)),
};
const multiPlantas = {
  mes: crearMultiHoja('inPlantMes', 'inPlantMesEt', 'Todos los meses', e => cambiarFiltroPlantas('mes', e)),
  fecha: crearMultiHoja('inPlantFecha', 'inPlantFechaEt', 'Todas las fechas', e => cambiarFiltroPlantas('fecha', e)),
  cd: crearMultiHoja('inPlantCd', 'inPlantCdEt', 'Todos los CD', e => cambiarFiltroPlantas('cd', e)),
  alm: crearMultiHoja('inPlantAlm', 'inPlantAlmEt', 'Todos los almacenes', e => cambiarFiltroPlantas('alm', e)),
  cc: crearMultiHoja('inPlantCc', 'inPlantCcEt', 'Todos los CC', e => cambiarFiltroPlantas('cc', e)),
  categoria: crearMultiHoja('inPlantCategoria', 'inPlantCategoriaEt', 'Todas las categorías', e => cambiarFiltroPlantas('categoria', e)),
  tms: crearMultiHoja('inPlantTms', 'inPlantTmsEt', 'Todos los TMS', e => cambiarFiltroPlantas('tms', e)),
  empaque: crearMultiHoja('inPlantEmpaque', 'inPlantEmpaqueEt', 'Todos los empaques', e => cambiarFiltroPlantas('empaque', e)),
  semana: crearMultiHoja('inPlantSemana', 'inPlantSemanaEt', 'Todas las semanas', e => cambiarFiltroPlantas('semana', e)),
};
const multiPortafolioOcd = crearMultiHoja('inOcdPortafolio', 'inOcdPortafolioEt', 'Todos los portafolios', e => { portafoliosElegidosOcd = e; pintarOcupacionCdsPortafolio(); });

const anuncio = porId('inAnuncio');
const resumenTexto = porId('inResumen');
const tablero = porId('inTablero');
const campoDia = porId<HTMLSelectElement>('inDia');
const campoMes = porId<HTMLSelectElement>('inMes');
const campoSemana = porId<HTMLSelectElement>('inSemana');

// ---------- Ventanita de detalle ----------

const tip = porId('inTip');
interface FilaTip { nombre: string; valor: string; color?: string; fuerte?: boolean }
function mostrarTip(titulo: string, filasTip: readonly FilaTip[], x: number, y: number) {
  const lista = crear('dl', 't1-tip-filas');
  for (const f of filasTip) {
    const dt = crear('dt', f.fuerte ? 't1-tip-total' : undefined);
    if (f.color) { const i = crear('i', 't1-tip-clave'); i.style.setProperty('--c', f.color); dt.append(i); }
    dt.append(f.nombre);
    lista.append(dt, crear('dd', f.fuerte ? 't1-tip-total' : undefined, f.valor));
  }
  tip.replaceChildren(crear('strong', 't1-tip-titulo', titulo), lista);
  tip.hidden = false;
  const caja = tip.getBoundingClientRect();
  tip.style.left = `${Math.min(Math.max(8, x - caja.width / 2), innerWidth - caja.width - 8)}px`;
  tip.style.top = `${y - caja.height - 14 < 8 ? y + 18 : y - caja.height - 14}px`;
}
const ocultarTip = () => { tip.hidden = true; };
addEventListener('scroll', ocultarTip, { passive: true });

const vacio = (texto = 'Sin datos con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

// ---------- Pestaña: ocupación (las tablas de la hoja «Ocupación» del Excel) ----------

// Lo que en el Excel se escribe a mano o sale de otros archivos (Preventa Regional Norte, Inventario Fiscal, descargas
// del día) aquí se escribe en la misma tabla y se guarda en este navegador: por día y CD, y la fecha del último
// inventario por CD.
interface ValoresDia { preventa?: number; descargaT1?: number; descargaT1D1?: number; noShow?: number; noShowD1?: number }
type CampoManual = keyof ValoresDia;
interface Manual { dias: Record<string, Record<string, ValoresDia>>; inventarios: Record<string, number> }
const CLAVE_MANUAL = 'inventario-ocupacion-manual';
function leerManual(): Manual {
  try {
    const g = JSON.parse(localStorage.getItem(CLAVE_MANUAL) ?? 'null') as Partial<Manual> | null;
    if (g && typeof g === 'object') return { dias: g.dias && typeof g.dias === 'object' ? g.dias : {}, inventarios: g.inventarios && typeof g.inventarios === 'object' ? g.inventarios : {} };
  } catch { /* Datos dañados: se empieza de cero. */ }
  return { dias: {}, inventarios: {} };
}
const manual = leerManual();
function guardarManual() { try { localStorage.setItem(CLAVE_MANUAL, JSON.stringify(manual)); } catch { /* Sin espacio: queda solo en la página. */ } }
const valoresDe = (dia: number, cd: string): ValoresDia => manual.dias[dia]?.[cd] ?? {};
function ponerValor(dia: number, cd: string, campo: CampoManual, v: number | undefined) {
  const delDia = (manual.dias[dia] ??= {});
  const delCd = (delDia[cd] ??= {});
  if (v === undefined) delete delCd[campo]; else delCd[campo] = v;
  if (!Object.keys(delCd).length) delete delDia[cd];
  if (!Object.keys(delDia).length) delete manual.dias[dia];
  guardarManual();
}

/** Lee una celda escrita como en el Excel: "1.576", "1576,5" o una cuenta como "=6055+3671" o "=6*200". */
function leerCifra(texto: string): number | null | undefined {
  const t = texto.trim().replace(/^=/, '').replace(/\s+/g, '');
  if (!t) return undefined;
  const x = t.replace(/(\d)\.(?=\d{3}(?!\d))/g, '$1').replace(/,/g, '.');
  if (!/^[\d.+\-*/()]+$/.test(x)) return null;
  let i = 0;
  const suma = (): number => { let v = producto(); while (x[i] === '+' || x[i] === '-') { const op = x[i++]; const w = producto(); v = op === '+' ? v + w : v - w; } return v; };
  const producto = (): number => { let v = unario(); while (x[i] === '*' || x[i] === '/') { const op = x[i++]; const w = unario(); v = op === '*' ? v * w : v / w; } return v; };
  const unario = (): number => {
    if (x[i] === '-') { i++; return -unario(); }
    if (x[i] === '(') { i++; const v = suma(); if (x[i++] !== ')') throw new Error('paréntesis'); return v; }
    const m = /^(\d+(\.\d+)?|\.\d+)/.exec(x.slice(i));
    if (!m) throw new Error('número');
    i += m[0].length;
    return Number(m[0]);
  };
  try { const v = suma(); return i === x.length && Number.isFinite(v) ? v : null; } catch { return null; }
}

/** Cifras con el formato contable del Excel: sin decimales y «-» para el cero. */
const num = (v: number | null | undefined) => (v == null || !Number.isFinite(v) ? '' : Math.round(v) === 0 ? '-' : Math.round(v).toLocaleString('es-CO'));
const porc = (v: number | null) => (v === null || !Number.isFinite(v) ? '' : `${Math.round(v * 100)}%`);
const diaDeIso = (iso: string) => Math.round(Date.parse(`${iso}T00:00:00Z`) / 86_400_000) + 25_569;
function hoyComoDia(): number { const a = new Date(); return Math.round(Date.UTC(a.getFullYear(), a.getMonth(), a.getDate()) / 86_400_000) + 25_569; }

function conLuz(v: number | null, limites: readonly [number, number]): HTMLElement {
  const s = crear('span', 'oc-con-luz');
  const l: Luz | null = luz(v, limites);
  if (l) { const i = crear('i', `oc-luz oc-luz-${l}`); i.setAttribute('role', 'img'); i.setAttribute('aria-label', `semáforo ${l}`); i.title = `Semáforo ${l}`; s.append(i); }
  s.append(crear('span', 'oc-cifra', porc(v)));
  return s;
}

// Al escribir en una celda, la tabla se vuelve a pintar y el cursor sigue en la celda en la que estaba (Enter baja
// a la de abajo, como en el Excel).
let repinte = 0;
function programarRepinte() {
  clearTimeout(repinte);
  repinte = window.setTimeout(() => {
    const activa = document.activeElement instanceof HTMLInputElement ? document.activeElement.dataset.clave : undefined;
    pintarPestana();
    if (activa) { const el = document.querySelector<HTMLInputElement>(`input[data-clave="${CSS.escape(activa)}"]`); el?.focus(); if (el?.type === 'text') el.select(); }
  }, 0);
}
function bajar(i: HTMLInputElement, paso = 1) {
  const tabla = i.closest('table');
  const lista = [...(tabla?.querySelectorAll<HTMLInputElement>(`input[data-columna="${i.dataset.columna}"]`) ?? [])];
  const otra = lista[lista.indexOf(i) + paso];
  if (otra) otra.focus(); else i.blur();
}
function entrada(clave: string, columna: string, valor: number | undefined, etiqueta: string, alGuardar: (v: number | undefined) => void): HTMLInputElement {
  const i = crear('input', 'oc-entrada');
  i.type = 'text';
  i.inputMode = 'decimal';
  i.autocomplete = 'off';
  i.value = valor === undefined ? '' : Math.round(valor) === 0 ? '0' : num(valor);
  i.dataset.clave = clave;
  i.dataset.columna = columna;
  i.setAttribute('aria-label', etiqueta);
  i.addEventListener('focus', () => i.select());
  i.addEventListener('change', () => {
    const v = leerCifra(i.value);
    if (v === null) {
      i.setAttribute('aria-invalid', 'true');
      i.title = 'Escribe un número (por ejemplo 1.576) o una cuenta como =6*200.';
      anuncio.textContent = `${etiqueta}: no es un número.`;
      return;
    }
    i.removeAttribute('aria-invalid');
    alGuardar(v);
    programarRepinte();
  });
  i.addEventListener('keydown', e => {
    if (e.key === 'Enter') { e.preventDefault(); bajar(i, e.shiftKey ? -1 : 1); }
    if (e.key === 'Escape') { i.value = valor === undefined ? '' : num(valor); i.removeAttribute('aria-invalid'); i.blur(); }
  });
  return i;
}
/** Fecha del último inventario del CD (en el Excel sale del archivo Inventario Fiscal): verde si ya pasó, amarillo si es hoy y rojo si es más adelante. */
function celdaInventario(td: HTMLTableCellElement, cd: string, tablaId: string, valorExcel: number | null) {
  const d = manual.inventarios[cd] ?? valorExcel ?? undefined;
  const hoy = hoyComoDia();
  if (d) td.classList.add(d === hoy ? 'oc-inv-hoy' : d > hoy ? 'oc-inv-futuro' : 'oc-inv-pasado');
  const i = crear('input', 'oc-entrada oc-entrada-fecha');
  i.type = 'date';
  if (d) i.value = isoDeDia(d); else i.classList.add('oc-vacia');
  i.dataset.clave = `inv|${tablaId}|${cd}`;
  i.dataset.columna = `inv${tablaId}`;
  i.setAttribute('aria-label', `Fecha del último inventario de ${cd}`);
  i.addEventListener('change', () => {
    if (i.value) manual.inventarios[cd] = diaDeIso(i.value); else delete manual.inventarios[cd];
    guardarManual();
    programarRepinte();
  });
  td.append(i);
}

function celda(tr: HTMLTableRowElement, contenido: string | Node, clase?: string, cabecera = false): HTMLTableCellElement {
  const c = crear(cabecera ? 'th' : 'td', clase);
  if (c instanceof HTMLTableCellElement && cabecera) c.scope = 'row';
  c.append(contenido);
  tr.append(c);
  return c as HTMLTableCellElement;
}
function encabezados(fila: HTMLTableRowElement, titulos: readonly (string | [string, string, string?])[]) {
  for (const t of titulos) {
    const [texto, clase, detalle] = typeof t === 'string' ? [t, ''] : t;
    const th = crear('th', clase || undefined, texto);
    th.scope = 'col';
    if (detalle) th.title = detalle;
    fila.append(th);
  }
}

/** Tabla «OCUPACIÓN CDS REGIONAL NORTE» (filas 12 a 30 de la hoja). */
function tablaOcupacion(r: ResultadoInventario, porCd: readonly OcupacionCd[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-tabla-1');
  t.createCaption().textContent = `Ocupación CDs Regional Norte, ${fecha(r.dia)}`;
  t.caption!.className = 'cc-oculto';
  const cab = t.createTHead();
  const filaTitulo = cab.insertRow();
  const titulo = crear('th', 'oc-titulo', 'OCUPACIÓN CDS REGIONAL NORTE');
  titulo.colSpan = 8;
  titulo.scope = 'colgroup';
  filaTitulo.append(titulo);
  for (let k = 0; k < 4; k++) filaTitulo.append(crear('td', 'oc-sin-borde'));
  encabezados(cab.insertRow(), [
    'CD', 'HL', 'Tránsitos', ['FRC', '', 'Pronóstico de venta del día'], 'TMS', 'Capacidad',
    ['% Ocupación', '', 'HL ÷ Capacidad'], ['% Ocupación + Tránsitos', '', '(HL + Tránsitos) ÷ Capacidad'], ['DC', '', 'HL ÷ FRC (días)'],
    ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario (en el Excel sale del archivo Inventario Fiscal)'], ['Preventa', 'oc-cab-gris', 'HL de preventa (en el Excel sale del archivo Preventa Regional Norte)'], ['Variación', 'oc-cab-gris', 'Preventa − FRC'],
  ]);
  const cuerpo = t.createTBody();
  let totalPreventa = 0, conPreventa = false;
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const v = valoresDe(r.dia, o.cd);
    const amarilla = luz(o.ocupacion, LIMITES_OCUPACION) === 'rojo' ? 'oc-amarilla' : '';
    celda(tr, o.cd, `oc-cd ${amarilla}`, true);
    for (const x of [o.total, o.transitos, o.frc, o.tms, o.capacidad]) celda(tr, num(x), amarilla);
    celda(tr, conLuz(o.ocupacion, LIMITES_OCUPACION), amarilla);
    celda(tr, conLuz(o.ocupacionTransitos, LIMITES_OCUPACION), amarilla);
    celda(tr, num(o.dc), `oc-negrita ${amarilla}`);
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '1', o.inventarioFiscal);
    const preventaCd = v.preventa ?? o.preventaRegional ?? undefined;
    celda(tr, entrada(`pre|${o.cd}`, 'pre', preventaCd, `Preventa de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'preventa', x)), 'oc-escribir');
    const variacion = preventaCd === undefined ? null : preventaCd - o.frc;
    celda(tr, num(variacion), variacion !== null && variacion < -1 ? 'oc-negativo' : '');
    if (preventaCd !== undefined) { totalPreventa += preventaCd; conPreventa = true; }
  }
  const reg = r.ocupacion.regional;
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  for (const x of [reg.total, reg.transitos, reg.frc, reg.tms, reg.capacidad]) celda(pie, num(x));
  celda(pie, conLuz(reg.ocupacion, LIMITES_OCUPACION));
  celda(pie, conLuz(reg.ocupacionTransitos, LIMITES_OCUPACION));
  celda(pie, num(reg.dc));
  celda(pie, '');
  celda(pie, conPreventa ? num(totalPreventa) : '');
  const variacion = conPreventa ? totalPreventa - reg.frc : null;
  celda(pie, num(variacion), `oc-pie-claro ${variacion !== null && variacion < -1 ? 'oc-negativo' : ''}`);
  return t;
}

/** Tabla de PT Piso con las descargas del día (filas 40 a 57 de la hoja): la segunda ocupación suma lo que se descarga y resta el No Show. */
function tablaPiso(r: ResultadoInventario, porCd: readonly OcupacionCd[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-tabla-2');
  t.createCaption().textContent = `Ocupación con PT Piso y descargas, ${fecha(r.dia)}`;
  t.caption!.className = 'cc-oculto';
  encabezados(t.createTHead().insertRow(), [
    'CD', 'PT Piso', 'Descarga T1', 'Descarga T1 D+1', 'No Show', 'Capacidad',
    ['% Ocupación', '', 'PT Piso ÷ Capacidad'], ['% Ocupación', '', '(PT Piso + Descarga T1 + Descarga T1 D+1 − No Show) ÷ Capacidad'],
    ['No Show TMS D+1', 'oc-cab-negra'], ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario'],
  ]);
  const cuerpo = t.createTBody();
  const s = { piso: 0, d1: 0, d2: 0, ns: 0, cap: 0, nsd: 0 };
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const v = valoresDe(r.dia, o.cd);
    const [d1, d2, ns, nsd] = [v.descargaT1 ?? 0, v.descargaT1D1 ?? 0, v.noShow ?? 0, v.noShowD1 ?? 0];
    celda(tr, o.cd, 'oc-cd', true);
    celda(tr, num(o.piso));
    celda(tr, entrada(`d1|${o.cd}`, 'd1', v.descargaT1, `Descarga T1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'descargaT1', x)), 'oc-escribir');
    celda(tr, entrada(`d2|${o.cd}`, 'd2', v.descargaT1D1, `Descarga T1 D+1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'descargaT1D1', x)), 'oc-escribir');
    celda(tr, entrada(`ns|${o.cd}`, 'ns', v.noShow, `No Show de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'noShow', x)), 'oc-escribir');
    celda(tr, num(o.capacidad));
    const ocup = o.capacidad ? o.piso / o.capacidad : null;
    const conDescargas = o.capacidad ? (o.piso + d1 + d2 - ns) / o.capacidad : null;
    celda(tr, conLuz(ocup, LIMITES_OCUPACION_PISO), 'oc-negrita');
    celda(tr, conLuz(conDescargas, LIMITES_OCUPACION_PISO), 'oc-negrita');
    celda(tr, entrada(`nsd|${o.cd}`, 'nsd', v.noShowD1, `No Show TMS D+1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'noShowD1', x)), 'oc-escribir');
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '2', null);
    s.piso += o.piso; s.d1 += d1; s.d2 += d2; s.ns += ns; s.cap += o.capacidad; s.nsd += nsd;
  }
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  for (const x of [s.piso, s.d1, s.d2, s.ns, s.cap]) celda(pie, num(x));
  celda(pie, conLuz(s.cap ? s.piso / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, conLuz(s.cap ? (s.piso + s.d1 + s.d2 - s.ns) / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, num(s.nsd), 'oc-pie-negro');
  celda(pie, '', 'oc-sin-borde');
  return t;
}

/** Tabla CD | HL de la derecha de la hoja: todos los CD con las plantas, de mayor a menor; los 3 más pequeños en amarillo claro. */
/** Tabla mensual de ocupación por Fecha y CD, con los segmentadores propios de la hoja del Excel. */
function prepararOcupacionCds(datos: readonly FilaInventario[]) {
  const plantas = new Set(CDS_PLANTA);
  const mapa = new Map<string, FilaOcupacionCds>();
  for (const x of datos) {
    if (plantas.has(x.cd)) continue;
    const llave = `${x.fecha}|${x.cd}`;
    const fila = mapa.get(llave) ?? { fecha: x.fecha, cd: x.cd, total: 0, capacidad: 0 };
    fila.total += x.total;
    fila.capacidad = Math.max(fila.capacidad, x.capacidad);
    mapa.set(llave, fila);
  }
  filasOcupacionCds = [...mapa.values()].sort((a, b) => a.fecha - b.fecha || ordenOcupacion(a.cd, b.cd));
}

function pintarOcupacionCds() {
  const filasTabla = filasOcupacionCds;
  const tabla = crear('table', 'oc-tabla oc-tabla-2 oc-cds-tabla');
  tabla.createCaption().textContent = 'Ocupación por fecha y CD';
  tabla.caption!.className = 'cc-oculto';
  encabezados(tabla.createTHead().insertRow(), ['Fecha', 'CD', 'Total HL', 'Capacidad', 'Ocupación']);
  const cuerpo = tabla.createTBody();
  let total = 0, capacidad = 0;
  for (const x of filasTabla) {
    const tr = cuerpo.insertRow();
    celda(tr, fecha(x.fecha), 'oc-cd');
    celda(tr, x.cd, 'oc-cd', true);
    celda(tr, num(x.total));
    celda(tr, num(x.capacidad));
    celda(tr, conLuz(x.capacidad ? x.total / x.capacidad : null, LIMITES_OCUPACION));
    total += x.total; capacidad += x.capacidad;
  }
  const pie = tabla.createTFoot().insertRow();
  celda(pie, 'Total general', 'oc-cd', true);
  celda(pie, `${new Set(filasTabla.map(x => x.cd)).size} CD`, 'oc-cd');
  celda(pie, num(total));
  celda(pie, num(capacidad));
  celda(pie, conLuz(capacidad ? total / capacidad : null, LIMITES_OCUPACION));
  porId('inOcdResumen').textContent = `${filasTabla.length.toLocaleString('es-CO')} registros · ${plural(new Set(filasTabla.map(x => x.fecha)).size, 'día', 'días')} · ${plural(new Set(filasTabla.map(x => x.cd)).size, 'CD', 'CD')}`;
  porId('inOcdTabla').replaceChildren(tabla);
}

function pintarOcupacionCdsPortafolio() {
  const plantas = new Set(CDS_PLANTA);
  const base = (filas ?? []).filter(x => x.fecha === filtro.dia && !plantas.has(x.cd)
    && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal))
    && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  const portafolios = [...new Set(base.map(x => x.portafolio))].sort((a, b) => porTexto(a || '(en blanco)', b || '(en blanco)'));
  portafoliosElegidosOcd = portafoliosElegidosOcd.filter(x => portafolios.includes(x));
  multiPortafolioOcd.llenar(portafolios.map(valor => ({ valor, texto: valor || '(en blanco)' })), portafoliosElegidosOcd, 'Todos');

  type Material = { cd: string; codigo: string; descripcion: string; piso: number; frc: number; capacidad: number };
  const mapa = new Map<string, Material>();
  for (const x of base) {
    if (portafoliosElegidosOcd.length && !portafoliosElegidosOcd.includes(x.portafolio)) continue;
    const llave = `${x.cd}|${x.codigo}`;
    const m = mapa.get(llave) ?? { cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, piso: 0, frc: 0, capacidad: 0 };
    m.piso += x.piso; m.frc += x.frc; m.capacidad = Math.max(m.capacidad, x.capacidad);
    mapa.set(llave, m);
  }
  const materiales = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo));
  const tabla = crear('table', 'oc-tabla oc-tabla-2 oc-portafolio-tabla');
  tabla.createCaption().textContent = 'Inventario por CD y material';
  tabla.caption!.className = 'cc-oculto';
  const cabeza = tabla.createTHead();
  const titulo = cabeza.insertRow();
  const thTitulo = crear('th', 'oc-cab-negra', 'INVENTARIO'); thTitulo.colSpan = 7; thTitulo.scope = 'colgroup'; titulo.append(thTitulo);
  encabezados(cabeza.insertRow(), ['CD', 'Material', 'Descripción Material', 'PT Piso', 'FRC', 'DC Piso', '% Ocupación']);
  const cuerpo = tabla.createTBody();
  let cdActual = '', sumaPiso = 0, sumaFrc = 0, capacidadCd = 0;
  const subtotal = () => {
    if (!cdActual) return;
    const tr = cuerpo.insertRow(); tr.className = 'oc-port-subtotal';
    celda(tr, `Total ${cdActual}`, 'oc-cd', true); celda(tr, ''); celda(tr, '');
    celda(tr, num(sumaPiso)); celda(tr, num(sumaFrc)); celda(tr, num(sumaFrc ? sumaPiso / sumaFrc : null));
    celda(tr, conLuz(capacidadCd ? sumaPiso / capacidadCd : null, LIMITES_OCUPACION));
  };
  for (const m of materiales) {
    if (m.cd !== cdActual) { subtotal(); cdActual = m.cd; sumaPiso = 0; sumaFrc = 0; capacidadCd = m.capacidad; }
    const tr = cuerpo.insertRow();
    celda(tr, m.cd, 'oc-cd'); celda(tr, m.codigo, 'oc-cd'); celda(tr, m.descripcion, 'oc-port-descripcion', true);
    celda(tr, num(m.piso)); celda(tr, num(m.frc)); celda(tr, num(m.frc ? m.piso / m.frc : null), 'oc-port-dc');
    celda(tr, conLuz(m.capacidad ? m.piso / m.capacidad : null, LIMITES_OCUPACION));
    sumaPiso += m.piso; sumaFrc += m.frc; capacidadCd = Math.max(capacidadCd, m.capacidad);
  }
  subtotal();
  porId('inOcdPortResumen').textContent = `${plural(materiales.length, 'material', 'materiales')} · ${plural(new Set(materiales.map(x => x.cd)).size, 'CD', 'CD')} · ${fecha(filtro.dia)}`;
  porId('inOcdPortTabla').replaceChildren(tabla);
}

function tablaSeguimiento(contenedorId: string, titulo: string, cabeceras: string[], filasTabla: string[][], totales: string[], dc: number[], clase = 'oc-seguimiento-regional', grupoFechas = false): HTMLTableElement {
  const t = crear('table', `oc-tabla oc-seguimiento-tabla ${clase}`);
  t.createCaption().textContent = titulo; t.caption!.className = 'cc-oculto';
  const cabeza = t.createTHead();
  if (grupoFechas) {
    const grupo = cabeza.insertRow();
    const fijo = crear('th', undefined, 'PT Piso'); fijo.colSpan = 4; fijo.scope = 'colgroup'; grupo.append(fijo);
    const fechaGrupo = crear('th', undefined, 'Fecha'); fechaGrupo.colSpan = Math.max(1, cabeceras.length - 4); fechaGrupo.scope = 'colgroup'; grupo.append(fechaGrupo);
  }
  encabezados(cabeza.insertRow(), cabeceras);
  const cuerpo = t.createTBody();
  const contenedor = porId(contenedorId);
  const nav = crear('div', 'in-seg-paginacion');
  const arriba = crear('button', 'in-seg-flecha'); arriba.type = 'button'; arriba.setAttribute('aria-label', 'Mostrar filas anteriores'); arriba.title = 'Filas anteriores'; arriba.append(icono('m6 15 6-6 6 6'));
  const estado = crear('span', 'in-seg-pagina');
  const abajo = crear('button', 'in-seg-flecha'); abajo.type = 'button'; abajo.setAttribute('aria-label', 'Mostrar más filas'); abajo.title = 'Más filas'; abajo.append(icono('m6 9 6 6 6-6'));
  nav.append(arriba, estado, abajo);
  let pagina = 0;
  const porPagina = 25;
  const dibujar = () => {
    const desde = pagina * porPagina, hasta = Math.min(desde + porPagina, filasTabla.length);
    cuerpo.replaceChildren();
    for (const valores of filasTabla.slice(desde, hasta)) {
      const tr = cuerpo.insertRow();
      if ((clase === 'oc-llave-tso-tabla' || clase.startsWith('oc-bloqueados-') || clase.startsWith('oc-calidad-')) && valores[0].startsWith('Total ')) tr.className = clase === 'oc-llave-tso-tabla' ? 'oc-llave-tso-subtotal' : 'oc-bloqueados-subtotal';
      valores.forEach((v, i) => celda(tr, v, dc.includes(i) ? 'oc-port-dc' : [0, 1, 2, 3].includes(i) ? (i === 3 ? 'oc-seg-desc' : 'oc-cd') : undefined, i === 3));
    }
    estado.textContent = filasTabla.length ? `Filas ${desde + 1}–${hasta} de ${filasTabla.length.toLocaleString('es-CO')}` : 'Sin filas';
    arriba.disabled = pagina === 0;
    abajo.disabled = hasta >= filasTabla.length;
  };
  arriba.addEventListener('click', () => { if (pagina > 0) { pagina--; dibujar(); } });
  abajo.addEventListener('click', () => { if ((pagina + 1) * porPagina < filasTabla.length) { pagina++; dibujar(); } });
  const pie = t.createTFoot().insertRow();
  totales.forEach((v, i) => celda(pie, v, i === 0 ? 'oc-cd' : undefined, i === 0));
  contenedor.replaceChildren(nav, t);
  dibujar();
  return t;
}

function pintarSeguimiento() {
  if (!filas) return;
  const mesDia = filtro.mes || mesDeDia(filtro.dia);
  const fechas = new Set(fechasVisibles().filter(d => mesDeDia(d) === mesDia));
  const aplica = (x: FilaInventario, filtrarFecha: boolean) => (!filtrarFecha || fechas.has(x.fecha))
    && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal))
    && (!filtro.categorias.length || filtro.categorias.includes(x.categoria));

  type Dia = { cd: string; fecha: number; codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; transitos: number; frc: number; tms: number; tmsD1: number; preventa: number; noShow: number; so: number; frcW: number; safety: number[]; maximo: number[]; bajas: number };
  const dm = new Map<string, Dia>();
  for (const x of filas) if (aplica(x, true)) {
    const k = `${x.cd}|${x.fecha}|${x.codigo}`, r = dm.get(k) ?? { cd: x.cd, fecha: x.fecha, codigo: x.codigo, descripcion: x.descripcion, piso: 0, calidad: 0, bloqueado: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, preventa: 0, noShow: 0, so: 0, frcW: 0, safety: [], maximo: [], bajas: 0 };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1;
    r.preventa += x.zexi.preventa ?? 0; r.noShow += x.noShow; r.so += x.so; r.frcW += x.zexi.frcW ?? 0; r.bajas += x.zexi.bajasYtd ?? 0;
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); dm.set(k, r);
  }
  const dia = [...dm.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || a.fecha - b.fecha || porTexto(a.codigo, b.codigo));
  let dp = 0, dq = 0, db = 0, dt = 0, df = 0, dT = 0, dD1 = 0, dPreventa = 0, dNoShow = 0, dSo = 0, dFrcW = 0, dBajas = 0, dSafety = 0, dMaximo = 0, dNSafety = 0, dNMaximo = 0;
  const filasDia = dia.map(x => {
    dp += x.piso; dq += x.calidad; db += x.bloqueado; dt += x.transitos; df += x.frc; dT += x.tms; dD1 += x.tmsD1; dPreventa += x.preventa; dNoShow += x.noShow; dSo += x.so; dFrcW += x.frcW; dBajas += x.bajas;
    const ss = x.safety.length ? x.safety.reduce((a, b) => a + b, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((a, b) => a + b, 0) / x.maximo.length : null;
    if (ss !== null) { dSafety += ss; dNSafety++; } if (mx !== null) { dMaximo += mx; dNMaximo++; }
    return [x.cd, fecha(x.fecha), x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.transitos), num(x.frc), num(x.tms), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.preventa), num(x.noShow), num(x.so), num(x.frcW), num(ss), num(mx), num(x.bajas), num(x.piso - x.frc)];
  });
  const pieDia = ['Total general', `${dia.length} filas`, '', '', num(dp), num(dq), num(db), num(dt), num(df), num(dT), num(df ? dp / df : null), num(df ? (dp + dt + dT + dD1 - df) / df : null), num(dPreventa), num(dNoShow), num(dSo), num(dFrcW), num(dNSafety ? dSafety / dNSafety : null), num(dNMaximo ? dMaximo / dNMaximo : null), num(dBajas), num(dp - df)];
  porId('inSegDiaNota').textContent = `${plural(dia.length, 'fila', 'filas')} · ${plural(fechas.size, 'día', 'días')} del periodo`;
  tablaSeguimiento('inSegDiaTabla', 'Seguimiento Día', ['CD', 'Fecha', 'Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Tránsitos', 'FRC', 'TMS', 'DC Piso', 'DC Piso+Tran+TMS', 'Preventa', 'No Show', 'SO', 'FRC W', 'Safety Stock', 'Stock Máx', 'Bajas YTD', 'TSO HL'], filasDia, pieDia, [10, 11], 'oc-seguimiento-dia');

  type Reg = { ce: string; cd: string; codigo: string; descripcion: string; canal: string; piso: number; calidad: number; bloqueado: number; total: number; frc: number; transitos: number; tms: number; tmsD1: number; frcW: number; tso: number; noShow: number; so: number; noShowMtd: number; soMtd: number; bajas: number; capacidad: number; safety: number[]; maximo: number[] };
  const rm = new Map<string, Reg>();
  for (const x of filas) if (x.fecha === filtro.dia && aplica(x, false)) {
    const k = `${x.centro}|${x.cd}|${x.codigo}|${x.canal}`, r = rm.get(k) ?? { ce: x.centro, cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, piso: 0, calidad: 0, bloqueado: 0, total: 0, frc: 0, transitos: 0, tms: 0, tmsD1: 0, frcW: 0, tso: 0, noShow: 0, so: 0, noShowMtd: 0, soMtd: 0, bajas: 0, capacidad: 0, safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.frc += x.frc; r.transitos += x.transitos; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0; r.tso += x.piso - x.frc;
    r.noShow += x.noShow; r.so += x.so; r.noShowMtd += x.noShowMtd; r.soMtd += x.soMtd; r.bajas += x.zexi.bajasYtd ?? 0; r.capacidad = Math.max(r.capacidad, x.capacidad);
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); rm.set(k, r);
  }
  const regional = [...rm.values()].sort((a, b) => porTexto(a.ce, b.ce) || ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo) || porTexto(a.canal, b.canal));
  let rp = 0, rq = 0, rb = 0, rt = 0, rf = 0, rtr = 0, rtm = 0, rd1 = 0, rw = 0, rtso = 0, rNoShow = 0, rSo = 0, rNoShowMtd = 0, rSoMtd = 0, rBajas = 0, rSafety = 0, rMax = 0, nSafety = 0, nMax = 0;
  const capRegional = [...new Map(regional.map(x => [x.cd, x.capacidad])).values()].reduce((s, x) => s + x, 0);
  const filasReg = regional.map(x => {
    rp += x.piso; rq += x.calidad; rb += x.bloqueado; rt += x.total; rf += x.frc; rtr += x.transitos; rtm += x.tms; rd1 += x.tmsD1; rw += x.frcW; rtso += x.tso; rNoShow += x.noShow; rSo += x.so; rNoShowMtd += x.noShowMtd; rSoMtd += x.soMtd; rBajas += x.bajas;
    const ss = x.safety.length ? x.safety.reduce((a, b) => a + b, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((a, b) => a + b, 0) / x.maximo.length : null;
    if (ss !== null) { rSafety += ss; nSafety++; } if (mx !== null) { rMax += mx; nMax++; }
    return [x.ce, x.cd, x.codigo, x.descripcion, x.canal, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.frc), num(x.transitos), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), num(x.tso), num(x.noShow), num(x.so), porc(x.capacidad ? x.total / x.capacidad : null), num(ss), num(mx), num(x.noShowMtd), num(x.soMtd), num(x.bajas)];
  });
  const pieReg = ['Total Norte', '', '', '', '', num(rp), num(rq), num(rb), num(rt), num(rf), num(rtr), num(rtm), num(rd1), num(rf ? rp / rf : null), num(rf ? (rp + rtr + rtm + rd1 - rf) / rf : null), num(rw), num(rtso), num(rNoShow), num(rSo), porc(capRegional ? rt / capRegional : null), num(nSafety ? rSafety / nSafety : null), num(nMax ? rMax / nMax : null), num(rNoShowMtd), num(rSoMtd), num(rBajas)];
  porId('inSegRegionalNota').textContent = `${plural(regional.length, 'fila', 'filas')} · ${fecha(filtro.dia)}`;
  tablaSeguimiento('inSegRegionalTabla', 'Seguimiento Regional', ['Ce.', 'CD', 'Material', 'Descripción Material', 'Canal', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'FRC', 'Tránsitos', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', 'TSO HL', 'No Show', 'SO', '% Ocupación', 'Safety Stock', 'Stock Máx', 'No Show MTD', 'SO MTD', 'Bajas YTD'], filasReg, pieReg, [13, 14], 'oc-seguimiento-regional');
}

function pintarInventarios() {
  if (!filas) return;
  type Inv = { cd: string; codigo: string; descripcion: string; canal: string; produccion: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; preventa: number; noShow: number; so: number; noShowMtd: number; soMtd: number; bajas: number; capacidad: number; safety: number[]; maximo: number[] };
  const mapa = new Map<string, Inv>();
  const base = filas.filter(x => x.fecha === filtro.dia && !CDS_PLANTA.includes(x.cd) && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal)) && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  const portafolios = [...new Set(base.map(x => x.portafolio || '(en blanco)'))].sort(porTexto);
  filtrosInventarios = filtrosInventarios.filter(x => portafolios.includes(x));
  multiInventarios.llenar(portafolios.map(v => ({ valor: v, texto: v })), filtrosInventarios, 'Todos');
  for (const x of base) {
    if (filtrosInventarios.length && !filtrosInventarios.includes(x.portafolio || '(en blanco)')) continue;
    const key = `${x.cd}|${x.codigo}|${x.canal}|${x.zexi.produccion}`;
    const r = mapa.get(key) ?? { cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, produccion: x.zexi.produccion, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, preventa: 0, noShow: 0, so: 0, noShowMtd: 0, soMtd: 0, bajas: 0, capacidad: 0, safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0; r.preventa += x.zexi.preventa ?? 0; r.noShow += x.noShow; r.so += x.so; r.noShowMtd += x.noShowMtd; r.soMtd += x.soMtd; r.bajas += x.zexi.bajasYtd ?? 0; r.capacidad = Math.max(r.capacidad, x.capacidad);
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo);
    mapa.set(key, r);
  }
  const datos = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || (b.frc ? b.piso / b.frc : 0) - (a.frc ? a.piso / a.frc : 0) || porTexto(a.codigo, b.codigo));
  let p = 0, q = 0, b = 0, total = 0, tr = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0, preventa = 0, noShow = 0, so = 0, noShowMtd = 0, soMtd = 0, bajas = 0, capacidad = 0, safety = 0, maximo = 0, nS = 0, nM = 0;
  const filasTabla = datos.map(x => {
    p += x.piso; q += x.calidad; b += x.bloqueado; total += x.total; tr += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; frcW += x.frcW; preventa += x.preventa; noShow += x.noShow; so += x.so; noShowMtd += x.noShowMtd; soMtd += x.soMtd; bajas += x.bajas; capacidad += x.capacidad;
    const ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null;
    if (ss !== null) { safety += ss; nS++; } if (mx !== null) { maximo += mx; nM++; }
    return [x.cd, x.codigo, x.descripcion, x.canal, x.produccion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), num(x.preventa), num(x.noShow), num(x.so), porc(x.capacidad ? x.total / x.capacidad : null), num(ss), num(mx), num(x.noShowMtd), num(x.soMtd), num(x.bajas)];
  });
  const totales = ['Total general', `${datos.length.toLocaleString('es-CO')} filas`, '', '', '', num(p), num(q), num(b), num(total), num(tr), num(frc), num(tms), num(tmsD1), num(frc ? p / frc : null), num(frc ? (p + tr + tms + tmsD1 - frc) / frc : null), num(frcW), num(preventa), num(noShow), num(so), porc(capacidad ? total / capacidad : null), num(nS ? safety / nS : null), num(nM ? maximo / nM : null), num(noShowMtd), num(soMtd), num(bajas)];
  porId('inInventariosNota').textContent = `${plural(datos.length, 'material', 'materiales')} · ${fecha(filtro.dia)}`;
  tablaSeguimiento('inInventariosTabla', 'Inventarios', ['CD', 'Material', 'Descripción Material', 'Canal', 'Producción', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', 'Preventa', 'No Show', 'SO', '% Ocupación', 'Safety Stock', 'Stock Máx', 'No Show MTD', 'SO MTD', 'Bajas YTD'], filasTabla, totales, [13, 14], 'oc-inventarios-tabla');
}

/** Hoja OS: resumen de la foto seleccionada, conservando dimensiones y medidas del pivote del Excel. */
function pintarOS() {
  if (!filas) return;
  type Item = { cd: string; codigo: string; descripcion: string; canal: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; dcPiso: number; dcMas: number; so: number; noShow: number; preventa: number; safety: number[]; maximo: number[]; ocupacion: number[]; frcW: number; noShowMtd: number; soMtd: number };
  const mapa = new Map<string, Item>();
  for (const x of filas) {
    if (x.fecha !== filtro.dia || (filtro.cds.length && !filtro.cds.includes(x.cd)) || !enGerencias(x.cd)
      || (filtro.canales.length && !filtro.canales.includes(x.canal)) || (filtro.categorias.length && !filtro.categorias.includes(x.categoria))) continue;
    const key = `${x.cd}|${x.codigo}|${x.canal}`;
    const r = mapa.get(key) ?? { cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, dcPiso: 0, dcMas: 0, so: 0, noShow: 0, preventa: 0, safety: [], maximo: [], ocupacion: [], frcW: 0, noShowMtd: 0, soMtd: 0 };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.so += x.so; r.noShow += x.noShow; r.preventa += x.zexi.preventa ?? 0; r.frcW += x.zexi.frcW ?? 0; r.noShowMtd += x.noShowMtd; r.soMtd += x.soMtd;
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); if (x.capacidad) r.ocupacion.push(x.total / x.capacidad);
    mapa.set(key, r);
  }
  const datos = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo) || porTexto(a.canal, b.canal));
  let piso = 0, calidad = 0, bloqueado = 0, total = 0, transitos = 0, frc = 0, tms = 0, tmsD1 = 0, so = 0, noShow = 0, preventa = 0, frcW = 0, noShowMtd = 0, soMtd = 0;
  const detalle = datos.map(x => {
    piso += x.piso; calidad += x.calidad; bloqueado += x.bloqueado; total += x.total; transitos += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; so += x.so; noShow += x.noShow; preventa += x.preventa; frcW += x.frcW; noShowMtd += x.noShowMtd; soMtd += x.soMtd;
    const avg = (vs: number[]) => vs.length ? vs.reduce((a, b) => a + b, 0) / vs.length : null;
    return [x.cd, x.codigo, x.descripcion, x.canal, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.so), num(x.noShow), num(x.preventa), num(avg(x.safety)), num(avg(x.maximo)), porc(avg(x.ocupacion)), num(x.frcW), num(x.noShowMtd), num(x.soMtd)];
  });
  const avgDatos = (key: 'safety' | 'maximo' | 'ocupacion') => { const vs = datos.flatMap(x => x[key]); return vs.length ? vs.reduce((a, b) => a + b, 0) / vs.length : null; };
  const pie = ['Total Norte', '', '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(so), num(noShow), num(preventa), num(avgDatos('safety')), num(avgDatos('maximo')), porc(avgDatos('ocupacion')), num(frcW), num(noShowMtd), num(soMtd)];
  porId('inOSNota').textContent = `${fecha(filtro.dia)} · ${plural(datos.length, 'fila', 'filas')}`;
  tablaSeguimiento('inOSTabla', 'OS · Regional Norte', ['CD', 'Material', 'Descripción Material', 'Canal', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'SO', 'No Show', 'Preventa', 'Safety Stock', 'Stock Máx', '% Ocupación', 'FRC W', 'No Show MTD', 'SO MTD'], detalle, pie, [12, 13], 'oc-inventarios-tabla');
}

/** Hoja Inv Inicial: sumas mensuales separadas por material y por CD, como sus dos pivotes del Excel. */
function pintarInvInicial() {
  if (!filas) return;
  const materiales = new Map<string, { mes: string; codigo: string; descripcion: string; total: number }>();
  const cds = new Map<string, { mes: string; cd: string; total: number }>();
  for (const x of filas) {
    if ((filtro.cds.length && !filtro.cds.includes(x.cd)) || !enGerencias(x.cd)
      || (filtro.canales.length && !filtro.canales.includes(x.canal)) || (filtro.categorias.length && !filtro.categorias.includes(x.categoria))) continue;
    const mk = `${x.mes}|${x.codigo}`, m = materiales.get(mk) ?? { mes: x.mes, codigo: x.codigo, descripcion: x.descripcion, total: 0 }; m.total += x.total; materiales.set(mk, m);
    const ck = `${x.mes}|${x.cd}`, c = cds.get(ck) ?? { mes: x.mes, cd: x.cd, total: 0 }; c.total += x.total; cds.set(ck, c);
  }
  const ms = [...materiales.values()].sort((a, b) => a.mes.localeCompare(b.mes) || porTexto(a.codigo, b.codigo));
  const cs = [...cds.values()].sort((a, b) => a.mes.localeCompare(b.mes) || ordenOcupacion(a.cd, b.cd));
  const sumM = ms.reduce((s, x) => s + x.total, 0), sumC = cs.reduce((s, x) => s + x.total, 0);
  tablaSeguimiento('inInvInicialMaterial', 'Inventario inicial · mes y material', ['Mes', 'Material', 'Descripción Material', 'Total HL'], ms.map(x => [nombreMes(x.mes), x.codigo, x.descripcion, num(x.total)]), ['Total general', '', '', num(sumM)], [], 'oc-inventarios-tabla');
  tablaSeguimiento('inInvInicialCD', 'Inventario inicial · mes y CD', ['Mes', 'CD', 'Total HL'], cs.map(x => [nombreMes(x.mes), x.cd, num(x.total)]), ['Total general', '', num(sumC)], [], 'oc-inventarios-tabla');
  porId('inInvInicialNota').textContent = `${plural(ms.length, 'material-mes', 'materiales-mes')} · ${plural(cs.length, 'CD-mes', 'CD-meses')}`;
}

function cambiarFiltroPlantas(campo: FiltroPlantas, elegidos: string[]) { filtrosPlantas[campo] = elegidos; pintarPlantas(); }
const camposPlantas: FiltroPlantas[] = ['mes', 'fecha', 'cd', 'alm', 'cc', 'categoria', 'tms', 'empaque', 'semana'];
function valorFiltroPlantas(x: FilaInventario, campo: FiltroPlantas): string {
  switch (campo) {
    case 'mes': return mesDeDia(x.fecha);
    case 'fecha': return String(x.fecha);
    case 'cd': return x.cd || '(en blanco)';
    case 'alm': return x.zexi.alm || '(en blanco)';
    case 'cc': return x.zexi.cc === null ? '(en blanco)' : String(x.zexi.cc);
    case 'categoria': return x.categoria || '(en blanco)';
    case 'tms': return x.tms ? String(x.tms) : '-';
    case 'empaque': return x.empaque || '(en blanco)';
    case 'semana': return String(semanaDeDia(x.fecha));
  }
}
function prepararPlantas(datos: readonly FilaInventario[]) {
  const nombres = new Set(['tocancipa', 'itagui', 'yumbo', 'bucaramanga', 'barranquilla', 'tibasosa']);
  const encontradas = datos.filter(x => nombres.has(normal(x.cd)));
  filasPlantas = encontradas.length ? encontradas : datos.filter(x => !!x.zexi.alm);
  for (const c of camposPlantas) filtrosPlantas[c] = [];
  const meses = [...new Set(filasPlantas.map(x => mesDeDia(x.fecha)))].sort().reverse();
  if (meses.length) {
    filtrosPlantas.mes = [meses[0]];
    const ultDia = filasPlantas.filter(x => mesDeDia(x.fecha) === meses[0]).reduce((max, x) => Math.max(max, x.fecha), 0);
    filtrosPlantas.fecha = [String(ultDia)];
    filtrosPlantas.semana = [String(semanaDeDia(ultDia))];
  }
}
function pintarPlantas() {
  const filtra = (x: FilaInventario, omite?: FiltroPlantas) => camposPlantas.every(c => c === omite || !filtrosPlantas[c].length || filtrosPlantas[c].includes(valorFiltroPlantas(x, c)));
  for (const c of camposPlantas) {
    const valores = [...new Set(filasPlantas.filter(x => filtra(x, c)).map(x => valorFiltroPlantas(x, c)))].sort((a, b) => c === 'fecha' ? Number(b) - Number(a) : porTexto(a, b));
    filtrosPlantas[c] = filtrosPlantas[c].filter(v => valores.includes(v));
    const opciones = valores.map(v => ({ valor: v, texto: c === 'fecha' ? fecha(Number(v)) : c === 'mes' ? nombreMes(v) : v }));
    multiPlantas[c].llenar(opciones, filtrosPlantas[c], c === 'fecha' ? 'Todas' : 'Todos');
  }
  type Planta = { cd: string; dia: number; codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number };
  const mapa = new Map<string, Planta>();
  for (const x of filasPlantas) {
    if (!filtra(x)) continue;
    const key = `${x.cd}|${x.fecha}|${x.codigo}`, r = mapa.get(key) ?? { cd: x.cd, dia: x.fecha, codigo: x.codigo, descripcion: x.descripcion, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0 };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0; mapa.set(key, r);
  }
  const datos = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || a.dia - b.dia || porTexto(a.codigo, b.codigo));
  let p = 0, q = 0, b = 0, total = 0, tran = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0;
  const filasTabla = datos.map(x => {
    p += x.piso; q += x.calidad; b += x.bloqueado; total += x.total; tran += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; frcW += x.frcW;
    return [x.cd, fecha(x.dia), x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.frc ? x.piso / x.frc : null), num(x.frcW)];
  });
  const totales = ['Total general', `${datos.length.toLocaleString('es-CO')} filas`, '', '', num(p), num(q), num(b), num(total), num(tran), num(frc), num(tms), num(frc ? p / frc : null), num(frcW)];
  porId('inPlantasNota').textContent = `${camposPlantas.length} filtros · ${plural(datos.length, 'fila', 'filas')} disponibles`;
  porId('inPlantasResumen').textContent = `${plural(datos.length, 'registro', 'registros')} · ${plural(new Set(datos.map(x => x.dia)).size, 'día', 'días')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')}`;
  tablaSeguimiento('inPlantasTabla', 'Inventario Plantas', ['CD', 'Fecha', 'Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'DC Piso', 'FRC W'], filasTabla, totales, [11], 'oc-plantas-tabla');
}

function valorFiltroNativa(x: FilaInventario, campo: FiltroNativa): string {
  switch (campo) {
    case 'tmsD1': return x.tmsD1 ? String(x.tmsD1) : '0';
    case 'ce': return x.centro || '(en blanco)';
    case 'frc': return x.frc ? String(x.frc) : '0';
    case 'alm': return x.zexi.alm || '(en blanco)';
    case 'calidad': return x.calidad ? String(x.calidad) : '-';
    case 'empaque': return x.empaque || '(en blanco)';
    case 'material': return x.codigo;
    case 'so': return x.so ? String(x.so) : '0';
    case 'bloqueado': return x.bloqueado ? String(x.bloqueado) : '-';
    case 'portafolio': return x.portafolio || '(en blanco)';
    case 'fecha': return String(x.fecha);
  }
}
function cambiarFiltroNativa(campo: FiltroNativa, elegidos: string[]) { filtrosNativa[campo] = elegidos; ventanaFechasNativa = 0; pintarNativa(); }
function prepararNativa(datos: readonly FilaInventario[]) {
  filasNativa = datos.filter(x => normal(x.descripcion).includes('nativa'));
  for (const c of camposNativa) filtrosNativa[c] = [];
  ventanaFechasNativa = 0;
}
function pintarNativa() {
  const mes = filtro.mes || mesDeDia(filtro.dia);
  const filtra = (x: FilaInventario, omite?: FiltroNativa) => (mes === '' || mesDeDia(x.fecha) === mes)
    && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal))
    && (!filtro.categorias.length || filtro.categorias.includes(x.categoria))
    && camposNativa.every(c => c === omite || !filtrosNativa[c].length || filtrosNativa[c].includes(valorFiltroNativa(x, c)));
  for (const c of camposNativa) {
    const valores = [...new Set(filasNativa.filter(x => filtra(x, c)).map(x => valorFiltroNativa(x, c)))].sort((a, b) => c === 'fecha' ? Number(b) - Number(a) : porTexto(a, b));
    filtrosNativa[c] = filtrosNativa[c].filter(v => valores.includes(v));
    multiNativa[c].llenar(valores.map(v => ({ valor: v, texto: c === 'fecha' ? fecha(Number(v)) : v })), filtrosNativa[c], c === 'fecha' ? 'Todas' : 'Todos');
  }
  const datos = filasNativa.filter(x => filtra(x));
  const fechas = [...new Set(datos.map(x => x.fecha))].sort((a, b) => a - b);
  const porVentana = 15;
  const maxVentana = Math.max(0, Math.ceil(fechas.length / porVentana) - 1);
  ventanaFechasNativa = Math.min(ventanaFechasNativa, maxVentana);
  const visibles = fechas.slice(ventanaFechasNativa * porVentana, (ventanaFechasNativa + 1) * porVentana);
  const anterior = porId<HTMLButtonElement>('inNatFechaAnterior'), siguiente = porId<HTMLButtonElement>('inNatFechaSiguiente');
  anterior.disabled = ventanaFechasNativa <= 0; siguiente.disabled = ventanaFechasNativa >= maxVentana;
  porId('inNatFechaEstado').textContent = fechas.length ? `Fechas ${ventanaFechasNativa * porVentana + 1}–${Math.min((ventanaFechasNativa + 1) * porVentana, fechas.length)} de ${fechas.length}` : 'Sin fechas';
  type Grupo = { ce: string; cd: string; codigo: string; descripcion: string; valores: Map<number, number> };
  const grupos = new Map<string, Grupo>();
  for (const x of datos) {
    const k = `${x.centro}|${x.cd}|${x.codigo}|${x.descripcion}`;
    const r = grupos.get(k) ?? { ce: x.centro, cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, valores: new Map<number, number>() };
    r.valores.set(x.fecha, (r.valores.get(x.fecha) ?? 0) + x.piso); grupos.set(k, r);
  }
  const agrupados = [...grupos.values()].sort((a, b) => porTexto(a.ce, b.ce) || ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo));
  const filasTabla = agrupados.map(x => [x.ce, x.cd, x.codigo, x.descripcion, ...visibles.map(d => num(x.valores.get(d) ?? 0))]);
  const totales = ['Total Norte', '', '', '', ...visibles.map(d => num(datos.filter(x => x.fecha === d).reduce((s, x) => s + x.piso, 0)))];
  porId('inNativaNota').textContent = `${plural(agrupados.length, 'material', 'materiales')} · ${plural(datos.length, 'registro', 'registros')} · ${plural(fechas.length, 'fecha', 'fechas')}`;
  const tabla = tablaSeguimiento('inNativaTabla', 'Nativa · PT Piso por fecha', ['Ce.', 'CD', 'Material', 'Descripción Material', ...visibles.map(d => fechaDeDia(d).toLocaleDateString('es-CO', { day: '2-digit', month: 'short', timeZone: 'UTC' }))], filasTabla, totales, [], 'oc-nativa-tabla', visibles.length > 0);
  tabla.style.setProperty('--nativa-fechas', String(Math.max(1, visibles.length)));
}

function cambiarFiltroRegionalRes(campo: FiltroRegionalRes, elegidos: string[]) { filtrosRegionalRes[campo] = elegidos; pintarRegionalRes(); }
function prepararRegionalRes(datos: readonly FilaInventario[]) {
  filasRegionalRes = [...datos];
  filtrosRegionalRes.categoria = []; filtrosRegionalRes.material = [];
  fechaRegionalRes = datos.reduce((max, x) => Math.max(max, x.fecha), 0);
}
function pintarRegionalRes() {
  if (!filasRegionalRes.length) return;
  fechaRegionalRes = filtro.dia || fechaRegionalRes;
  const base = filasRegionalRes.filter(x => x.fecha === fechaRegionalRes
    && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal))
    && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  for (const c of ['categoria', 'material'] as const) {
    const otras = base.filter(x => c === 'categoria' || !filtrosRegionalRes.categoria.length || filtrosRegionalRes.categoria.includes(x.categoria));
    const materiales = base.filter(x => c === 'material' || !filtrosRegionalRes.material.length || filtrosRegionalRes.material.includes(x.codigo));
    const fuente = c === 'categoria' ? materiales : otras;
    const valores = [...new Set(fuente.map(x => c === 'categoria' ? x.categoria : x.codigo))].sort((a, b) => porTexto(a, b));
    filtrosRegionalRes[c] = filtrosRegionalRes[c].filter(v => valores.includes(v));
    multiRegionalRes[c].llenar(valores.map(v => ({ valor: v, texto: v || '(en blanco)' })), filtrosRegionalRes[c], c === 'categoria' ? 'Todas' : 'Todos');
  }
  const datos = base.filter(x => (!filtrosRegionalRes.categoria.length || filtrosRegionalRes.categoria.includes(x.categoria))
    && (!filtrosRegionalRes.material.length || filtrosRegionalRes.material.includes(x.codigo)));
  type FilaRR = { ce: string; cd: string; codigo: string; descripcion: string; llave: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; capacidad: number; safety: number[]; maximo: number[] };
  const mapa = new Map<string, FilaRR>();
  for (const x of datos) {
    const k = `${x.centro}|${x.cd}|${x.codigo}`;
    const r = mapa.get(k) ?? { ce: x.centro, cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, llave: `${x.centro}${x.codigo}`, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, capacidad: 0, safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0; r.capacidad = Math.max(r.capacidad, x.capacidad);
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); mapa.set(k, r);
  }
  const detalle = [...mapa.values()].sort((a, b) => porTexto(a.ce, b.ce) || ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo));
  let piso = 0, calidad = 0, bloqueado = 0, total = 0, transitos = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0, capacidad = 0;
  const valoresDetalle = detalle.map(x => {
    piso += x.piso; calidad += x.calidad; bloqueado += x.bloqueado; total += x.total; transitos += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; frcW += x.frcW; capacidad += x.capacidad;
    const ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null;
    return [x.llave, x.ce, x.cd, x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), porc(x.capacidad ? x.total / x.capacidad : null), num(ss), num(mx)];
  });
  const pieDetalle = ['Total Norte', '', '', `${detalle.length} materiales`, '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), porc(capacidad ? total / capacidad : null), '', ''];
  tablaSeguimiento('inRrDetalle', 'Regional Res · detalle por CD y material', ['Llave In', 'Ce.', 'CD', 'Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', '% Ocupación', 'Safety Stock', 'Stock Máx'], valoresDetalle, pieDetalle, [13, 14], 'oc-regionalres-detalle');

  type Resumen = { codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number };
  const porMaterial = new Map<string, Resumen>();
  for (const x of detalle) {
    const r = porMaterial.get(x.codigo) ?? { codigo: x.codigo, descripcion: x.descripcion, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0 };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; porMaterial.set(x.codigo, r);
  }
  const resumidos = [...porMaterial.values()].sort((a, b) => b.piso - a.piso || porTexto(a.codigo, b.codigo));
  const filasResumen = resumidos.map(x => [x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos)]);
  const pieResumen = ['Total Norte', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos)];
  tablaSeguimiento('inRrResumenTabla', 'Regional Res · resumen por material', ['Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos'], filasResumen, pieResumen, [], 'oc-regionalres-resumen');
  porId('inRegionalResNota').textContent = `${fecha(fechaRegionalRes)} · ${plural(datos.length, 'registro', 'registros')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')}`;
  porId('inRrResumen').textContent = `${plural(detalle.length, 'fila', 'filas')} en el detalle · ${plural(resumidos.length, 'material', 'materiales')} en el resumen`;
}

function pintarRegionalNorte() {
  if (!filas) return;
  const datos = filas.filter(x => x.fecha === filtro.dia
    && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal))
    && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  type MaterialRN = { codigo: string; descripcion: string; canal: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; preventa: number; noShow: number; so: number; noShowMtd: number; soMtd: number; bajas: number; capacidades: Map<string, number>; safety: number[]; maximo: number[] };
  const materiales = new Map<string, MaterialRN>();
  const centros = new Map<string, { ce: string; cd: string; frc: number }>();
  for (const x of datos) {
    const claveMaterial = `${x.codigo}|${x.canal}`;
    const m = materiales.get(claveMaterial) ?? { codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, preventa: 0, noShow: 0, so: 0, noShowMtd: 0, soMtd: 0, bajas: 0, capacidades: new Map<string, number>(), safety: [], maximo: [] };
    m.piso += x.piso; m.calidad += x.calidad; m.bloqueado += x.bloqueado; m.total += x.total; m.transitos += x.transitos; m.frc += x.frc; m.tms += x.tms; m.tmsD1 += x.tmsD1; m.frcW += x.zexi.frcW ?? 0; m.preventa += x.zexi.preventa ?? 0; m.noShow += x.noShow; m.so += x.so; m.noShowMtd += x.noShowMtd; m.soMtd += x.soMtd; m.bajas += x.zexi.bajasYtd ?? 0;
    m.capacidades.set(x.cd, Math.max(m.capacidades.get(x.cd) ?? 0, x.capacidad)); if (x.safety !== null) m.safety.push(x.safety); if (x.maximo !== null) m.maximo.push(x.maximo); materiales.set(claveMaterial, m);
    const k = `${x.centro}|${x.cd}`, c = centros.get(k) ?? { ce: x.centro, cd: x.cd, frc: 0 }; c.frc += x.frc; centros.set(k, c);
  }
  const items = [...materiales.values()].map(m => ({ ...m, capacidad: [...m.capacidades.values()].reduce((s, v) => s + v, 0), safetyProm: m.safety.length ? m.safety.reduce((s, v) => s + v, 0) / m.safety.length : null, maxProm: m.maximo.length ? m.maximo.reduce((s, v) => s + v, 0) / m.maximo.length : null })).sort((a, b) => (b.frc ? b.piso / b.frc : 0) - (a.frc ? a.piso / a.frc : 0) || porTexto(a.codigo, b.codigo));
  let piso = 0, calidad = 0, bloqueado = 0, total = 0, transitos = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0, preventa = 0, noShow = 0, so = 0, noShowMtd = 0, soMtd = 0, bajas = 0, safety = 0, maximo = 0, nSafety = 0, nMaximo = 0;
  const capacidadRegional = [...new Map(datos.map(x => [x.cd, x.capacidad])).values()].reduce((s, v) => s + v, 0);
  const filasInventario = items.map(m => {
    piso += m.piso; calidad += m.calidad; bloqueado += m.bloqueado; total += m.total; transitos += m.transitos; frc += m.frc; tms += m.tms; tmsD1 += m.tmsD1; frcW += m.frcW; preventa += m.preventa; noShow += m.noShow; so += m.so; noShowMtd += m.noShowMtd; soMtd += m.soMtd; bajas += m.bajas;
    if (m.safetyProm !== null) { safety += m.safetyProm; nSafety++; } if (m.maxProm !== null) { maximo += m.maxProm; nMaximo++; }
    return [m.codigo, m.descripcion, m.canal, num(m.piso), num(m.calidad), num(m.bloqueado), num(m.total), num(m.transitos), num(m.frc), num(m.tms), num(m.tmsD1), num(m.frc ? m.piso / m.frc : null), num(m.frc ? (m.piso + m.transitos + m.tms + m.tmsD1 - m.frc) / m.frc : null), num(m.frcW), num(m.preventa), num(m.noShow), num(m.so), porc(m.capacidad ? m.total / m.capacidad : null), num(m.safetyProm), num(m.maxProm), num(m.noShowMtd), num(m.soMtd), num(m.bajas)];
  });
  const pie = ['Total Regional', '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), num(preventa), num(noShow), num(so), porc(capacidadRegional ? total / capacidadRegional : null), num(nSafety ? safety / nSafety : null), num(nMaximo ? maximo / nMaximo : null), num(noShowMtd), num(soMtd), num(bajas)];
  tablaSeguimiento('inRegionalNorteInventario', 'Regional Norte · inventario por material', ['Material', 'Descripción Material', 'Canal', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', 'Preventa', 'No Show', 'SO', '% Ocupación', 'Safety Stock', 'Stock Máx', 'No Show MTD', 'SO MTD', 'Bajas YTD'], filasInventario, pie, [11, 12], 'oc-regionalnorte-inventario');
  const porCd = [...centros.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd));
  const filasValidacion = porCd.map(x => [x.ce, x.cd, num(x.frc), '-']);
  const frcRegional = porCd.reduce((s, x) => s + x.frc, 0);
  tablaSeguimiento('inRegionalNorteValidacion', 'FRC día y validación por CD', ['Ce.', 'CD', 'FRC Día', 'Validación'], filasValidacion, ['Total Norte', '', num(frcRegional), '-'], [], 'oc-regionalnorte-validacion');
  porId('inRegionalNorteNota').textContent = `${fecha(filtro.dia)} · ${plural(items.length, 'material', 'materiales')} · ${plural(porCd.length, 'CD', 'CD')}`;
}

function pintarLlaveTso() {
  if (!filas) return;
  type Item = { centro: string; cd: string; codigo: string; descripcion: string; piso: number; frc: number; calidad: number; transitos: number };
  const mapa = new Map<string, Item>();
  for (const x of filas) {
    if (x.fecha !== filtro.dia || (filtro.cds.length && !filtro.cds.includes(x.cd)) || !enGerencias(x.cd)
      || (filtro.canales.length && !filtro.canales.includes(x.canal)) || (filtro.categorias.length && !filtro.categorias.includes(x.categoria))) continue;
    const k = `${x.cd}|${x.centro}|${x.codigo}`, r = mapa.get(k) ?? { centro: x.centro, cd: x.cd, codigo: x.codigo, descripcion: x.descripcion, piso: 0, frc: 0, calidad: 0, transitos: 0 };
    r.piso += x.piso; r.frc += x.frc; r.calidad += x.calidad; r.transitos += x.transitos; mapa.set(k, r);
  }
  const datos = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo));
  const filasTabla: string[][] = [];
  let cdActual = '', p = 0, f = 0, q = 0, t = 0, totalP = 0, totalF = 0, totalQ = 0, totalT = 0;
  const subtotal = () => {
    if (!cdActual) return;
    filasTabla.push([`Total ${cdActual}`, '', '', '', num(p), num(f), num(p - f), num(q), num(t)]);
  };
  for (const x of datos) {
    if (cdActual && x.cd !== cdActual) { subtotal(); p = 0; f = 0; q = 0; t = 0; }
    cdActual = x.cd; p += x.piso; f += x.frc; q += x.calidad; t += x.transitos;
    totalP += x.piso; totalF += x.frc; totalQ += x.calidad; totalT += x.transitos;
    filasTabla.push([x.cd, `${x.centro}${x.codigo}`, x.codigo, x.descripcion, num(x.piso), num(x.frc), num(x.piso - x.frc), num(x.calidad), num(x.transitos)]);
  }
  subtotal();
  const totales = ['Total Regional', '', '', '', num(totalP), num(totalF), num(totalP - totalF), num(totalQ), num(totalT)];
  tablaSeguimiento('inLlaveTsoTabla', 'TSO Regional Norte', ['CD', 'Llave In', 'Material', 'Descripción Material', 'PT Piso', 'FRC', 'TSO', 'Calidad', 'Tránsitos'], filasTabla, totales, [6], 'oc-llave-tso-tabla');
  porId('inLlaveTsoNota').textContent = `${fecha(filtro.dia)} · ${plural(datos.length, 'material', 'materiales')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')} · TSO = PT Piso − FRC`;
}

function pintarBloqueados() {
  if (!filas) return;
  type Item = { cd: string; centro: string; codigo: string; descripcion: string; bloqueado: number; calidad: number };
  const mapa = new Map<string, Item>();
  for (const x of filas) {
    if (x.fecha !== filtro.dia || (filtro.cds.length && !filtro.cds.includes(x.cd)) || !enGerencias(x.cd)
      || (filtro.canales.length && !filtro.canales.includes(x.canal)) || (filtro.categorias.length && !filtro.categorias.includes(x.categoria))) continue;
    const k = `${x.cd}|${x.centro}|${x.codigo}`, r = mapa.get(k) ?? { cd: x.cd, centro: x.centro, codigo: x.codigo, descripcion: x.descripcion, bloqueado: 0, calidad: 0 };
    r.bloqueado += x.bloqueado; r.calidad += x.calidad; mapa.set(k, r);
  }
  const datos = [...mapa.values()].sort((a, b) => ordenOcupacion(a.cd, b.cd) || porTexto(a.codigo, b.codigo));
  const porGrupo = (lista: Item[], campo: 'bloqueado' | 'calidad', incluirCd: boolean) => {
    const salida: string[][] = []; let actual = '', suma = 0, total = 0;
    const fila = (x: Item) => incluirCd
      ? [x.cd, x.codigo, x.descripcion, num(x[campo])]
      : [x.codigo, x.descripcion, num(x[campo])];
    const subtotal = () => { if (actual) salida.push(incluirCd ? [`Total ${actual}`, '', '', num(suma)] : [`Total ${actual}`, '', num(suma)]); };
    for (const x of lista) {
      if (incluirCd && actual && actual !== x.cd) { subtotal(); suma = 0; }
      actual = incluirCd ? x.cd : 'regional'; suma += x[campo]; total += x[campo]; salida.push(fila(x));
    }
    subtotal();
    return { filas: salida, total };
  };
  const porCd = new Map<string, { cd: string; bloqueado: number; calidad: number }>();
  for (const x of datos) { const r = porCd.get(x.cd) ?? { cd: x.cd, bloqueado: 0, calidad: 0 }; r.bloqueado += x.bloqueado; r.calidad += x.calidad; porCd.set(x.cd, r); }
  const resumenCd = [...porCd.values()].sort((a, b) => b.bloqueado - a.bloqueado || ordenOcupacion(a.cd, b.cd));
  const totalBloqueado = datos.reduce((s, x) => s + x.bloqueado, 0), totalCalidad = datos.reduce((s, x) => s + x.calidad, 0);
  const inventario: string[][] = []; let cdActual = '', sumaB = 0, sumaQ = 0;
  const subtotalInventario = () => { if (cdActual) inventario.push([`Total ${cdActual}`, '', '', num(sumaB), num(sumaQ)]); };
  for (const x of datos) {
    if (cdActual && x.cd !== cdActual) { subtotalInventario(); sumaB = 0; sumaQ = 0; }
    cdActual = x.cd; sumaB += x.bloqueado; sumaQ += x.calidad;
    inventario.push([x.cd, x.codigo, x.descripcion, num(x.bloqueado), num(x.calidad)]);
  }
  subtotalInventario();
  tablaSeguimiento('inBloqueadosInventario', 'Inventario Regional Norte · bloqueado y calidad', ['CD', 'Material', 'Descripción Material', 'Bloqueado', 'Calidad'], inventario, ['Total Regional', '', '', num(totalBloqueado), num(totalCalidad)], [], 'oc-bloqueados-inventario');
  tablaSeguimiento('inBloqueadosResumenCd', 'Bloqueado y calidad por CD', ['CD', 'Bloqueado', 'Calidad'], resumenCd.map(x => [x.cd, num(x.bloqueado), num(x.calidad)]), ['Total general', num(totalBloqueado), num(totalCalidad)], [], 'oc-bloqueados-resumen');
  const soloBloqueados = datos.filter(x => x.bloqueado > 0);
  const bloqueados = porGrupo(soloBloqueados, 'bloqueado', true);
  tablaSeguimiento('inBloqueadosDetalle', 'Bloqueados por material', ['CD', 'Material', 'Descripción Material', 'Bloqueado'], bloqueados.filas, ['Total general', '', '', num(bloqueados.total)], [], 'oc-bloqueados-detalle');
  const soloCalidad = datos.filter(x => x.calidad > 0);
  const calidades = porGrupo(soloCalidad, 'calidad', true);
  tablaSeguimiento('inCalidadDetalle', 'Calidad por CD y material', ['CD', 'Material', 'Descripción Material', 'Calidad'], calidades.filas, ['Total general', '', '', num(calidades.total)], [], 'oc-calidad-detalle');
  const porLlave = new Map<string, Item>();
  for (const x of soloCalidad) { const k = `${x.centro}|${x.codigo}`, r = porLlave.get(k) ?? { ...x, bloqueado: 0, calidad: 0 }; r.calidad += x.calidad; porLlave.set(k, r); }
  const llaves = [...porLlave.values()].sort((a, b) => porTexto(a.centro, b.centro) || porTexto(a.codigo, b.codigo));
  const filasLlave = llaves.map(x => [`${x.centro}${x.codigo}`, x.codigo, x.descripcion, num(x.calidad)]);
  tablaSeguimiento('inCalidadLlave', 'Calidad por llave de entrada', ['Llave In', 'Material', 'Descripción Material', 'Calidad'], filasLlave, ['Total general', '', '', num(llaves.reduce((s, x) => s + x.calidad, 0))], [], 'oc-calidad-llave');
  porId('inBloqueadosNota').textContent = `${fecha(filtro.dia)} · ${plural(datos.length, 'material', 'materiales')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')}`;
}

function cambiarFiltroPortafolioP(campo: FiltroPortafolioP, elegidos: string[]) { filtrosPortafolioP[campo] = elegidos; pintarPortafolioP(); }
function pintarPortafolioP() {
  if (!filas) return;
  const base = filas.filter(x => x.fecha === filtro.dia && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal)) && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  const gerencia = (x: FilaInventario) => GERENCIA_DE_CD[x.cd] ?? '(sin gerencia)';
  for (const campo of ['gerencia', 'portafolio'] as const) {
    const fuente = base.filter(x => campo === 'gerencia' || !filtrosPortafolioP.gerencia.length || filtrosPortafolioP.gerencia.includes(gerencia(x)))
      .filter(x => campo === 'portafolio' || !filtrosPortafolioP.portafolio.length || filtrosPortafolioP.portafolio.includes(x.portafolio || '(en blanco)'));
    const valores = [...new Set(fuente.map(x => campo === 'gerencia' ? gerencia(x) : x.portafolio || '(en blanco)'))].sort((a, b) => porTexto(a, b));
    filtrosPortafolioP[campo] = filtrosPortafolioP[campo].filter(v => valores.includes(v));
    multiPortafolioP[campo].llenar(valores.map(v => ({ valor: v, texto: v })), filtrosPortafolioP[campo], campo === 'gerencia' ? 'Todas' : 'Todos');
  }
  const datos = base.filter(x => (!filtrosPortafolioP.gerencia.length || filtrosPortafolioP.gerencia.includes(gerencia(x)))
    && (!filtrosPortafolioP.portafolio.length || filtrosPortafolioP.portafolio.includes(x.portafolio || '(en blanco)')));
  type Item = { gerencia: string; centro: string; cd: string; portafolio: string; codigo: string; descripcion: string; canal: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; capacidad: Map<string, number>; safety: number[]; maximo: number[] };
  const mapa = new Map<string, Item>();
  for (const x of datos) {
    const g = gerencia(x), port = x.portafolio || '(en blanco)', k = `${g}|${x.centro}|${x.cd}|${port}|${x.codigo}|${x.canal}`;
    const r = mapa.get(k) ?? { gerencia: g, centro: x.centro, cd: x.cd, portafolio: port, codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, capacidad: new Map<string, number>(), safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0; r.capacidad.set(x.cd, Math.max(r.capacidad.get(x.cd) ?? 0, x.capacidad));
    if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); mapa.set(k, r);
  }
  const detalle = [...mapa.values()].sort((a, b) => porTexto(a.gerencia, b.gerencia) || ordenOcupacion(a.cd, b.cd) || porTexto(a.portafolio, b.portafolio) || porTexto(a.codigo, b.codigo));
  const celdasDetalle = detalle.map(x => {
    const ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null;
    const cap = [...x.capacidad.values()].reduce((s, v) => s + v, 0);
    return [x.gerencia, x.centro, x.cd, x.portafolio, x.codigo, x.descripcion, x.canal, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), porc(cap ? x.total / cap : null), num(ss), num(mx)];
  });
  const gruposPort = new Map<string, { portafolio: string; codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; capacidad: Map<string, number>; safety: number[]; maximo: number[] }>();
  for (const x of detalle) {
    const key = `${x.portafolio}|${x.codigo}`;
    const r = gruposPort.get(key) ?? { portafolio: x.portafolio, codigo: x.codigo, descripcion: x.descripcion, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, capacidad: new Map<string, number>(), safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.frcW;
    for (const [cd, cap] of x.capacidad) r.capacidad.set(cd, Math.max(r.capacidad.get(cd) ?? 0, cap));
    r.safety.push(...x.safety); r.maximo.push(...x.maximo); gruposPort.set(key, r);
  }
  const resumen = [...gruposPort.values()].sort((a, b) => porTexto(a.portafolio, b.portafolio) || porTexto(a.codigo, b.codigo));
  let piso = 0, calidad = 0, bloqueado = 0, total = 0, transitos = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0;
  const celdasResumen = resumen.map(x => {
    piso += x.piso; calidad += x.calidad; bloqueado += x.bloqueado; total += x.total; transitos += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; frcW += x.frcW;
    const capacidad = [...x.capacidad.values()].reduce((s, v) => s + v, 0), ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null;
    return [x.portafolio, x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), porc(capacidad ? x.total / capacidad : null), num(ss), num(mx)];
  });
  const capacidadRegional = [...new Map(datos.map(x => [x.cd, x.capacidad])).values()].reduce((s, v) => s + v, 0);
  const safetyRegional = detalle.flatMap(x => x.safety), maxRegional = detalle.flatMap(x => x.maximo);
  const totales = ['Total Norte', '', '', '', '', '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), porc(capacidadRegional ? total / capacidadRegional : null), num(safetyRegional.length ? safetyRegional.reduce((s, v) => s + v, 0) / safetyRegional.length : null), num(maxRegional.length ? maxRegional.reduce((s, v) => s + v, 0) / maxRegional.length : null)];
  tablaSeguimiento('inPortPDetalle', 'Portafolio P · detalle por material', ['Gerencia', 'Ce.', 'CD', 'Portafolio', 'Material', 'Descripción Material', 'Canal', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', '% Ocupación', 'Safety Stock', 'Stock Máx'], celdasDetalle, totales, [15, 16], 'oc-portafolio-p-detalle');
  const totalesResumen = ['Total Norte', '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), porc(capacidadRegional ? total / capacidadRegional : null), num(safetyRegional.length ? safetyRegional.reduce((s, v) => s + v, 0) / safetyRegional.length : null), num(maxRegional.length ? maxRegional.reduce((s, v) => s + v, 0) / maxRegional.length : null)];
  tablaSeguimiento('inPortPResumen', 'Portafolio P · resumen por material', ['Portafolio', 'Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', '% Ocupación', 'Safety Stock', 'Stock Máx'], celdasResumen, totalesResumen, [11, 12], 'oc-portafolio-p-resumen');
  porId('inPortafolioPNota').textContent = `${fecha(filtro.dia)} · ${plural(detalle.length, 'fila', 'filas')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')}`;
}
function cambiarFiltroPortafolioSAI(campo: FiltroPortafolioP, elegidos: string[]) { filtrosPortafolioSAI[campo] = elegidos; pintarPortafolioSAI(); }
function pintarPortafolioSAI() {
  if (!filas) return;
  const gerencia = (x: FilaInventario) => GERENCIA_DE_CD[x.cd] ?? '(sin gerencia)';
  const base = filas.filter(x => x.fecha === filtro.dia && (!filtro.cds.length || filtro.cds.includes(x.cd)) && enGerencias(x.cd)
    && (!filtro.canales.length || filtro.canales.includes(x.canal)) && (!filtro.categorias.length || filtro.categorias.includes(x.categoria)));
  for (const campo of ['gerencia', 'portafolio'] as const) {
    const fuente = base.filter(x => campo === 'gerencia' || !filtrosPortafolioSAI.gerencia.length || filtrosPortafolioSAI.gerencia.includes(gerencia(x)))
      .filter(x => campo === 'portafolio' || !filtrosPortafolioSAI.portafolio.length || filtrosPortafolioSAI.portafolio.includes(x.portafolio || '(en blanco)'));
    const valores = [...new Set(fuente.map(x => campo === 'gerencia' ? gerencia(x) : x.portafolio || '(en blanco)'))].sort((a, b) => porTexto(a, b));
    filtrosPortafolioSAI[campo] = filtrosPortafolioSAI[campo].filter(v => valores.includes(v));
    multiPortafolioSAI[campo].llenar(valores.map(v => ({ valor: v, texto: v })), filtrosPortafolioSAI[campo], campo === 'gerencia' ? 'Todas' : 'Todos');
  }
  const datos = base.filter(x => (!filtrosPortafolioSAI.gerencia.length || filtrosPortafolioSAI.gerencia.includes(gerencia(x)))
    && (!filtrosPortafolioSAI.portafolio.length || filtrosPortafolioSAI.portafolio.includes(x.portafolio || '(en blanco)')));
  type Item = { gerencia: string; centro: string; cd: string; portafolio: string; codigo: string; descripcion: string; canal: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; capacidad: Map<string, number>; safety: number[]; maximo: number[] };
  const mapa = new Map<string, Item>();
  for (const x of datos) {
    const g = gerencia(x), port = x.portafolio || '(en blanco)', k = `${g}|${x.centro}|${x.cd}|${port}|${x.codigo}|${x.canal}`;
    const r = mapa.get(k) ?? { gerencia: g, centro: x.centro, cd: x.cd, portafolio: port, codigo: x.codigo, descripcion: x.descripcion, canal: x.canal, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, capacidad: new Map<string, number>(), safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.zexi.frcW ?? 0;
    r.capacidad.set(x.cd, Math.max(r.capacidad.get(x.cd) ?? 0, x.capacidad)); if (x.safety !== null) r.safety.push(x.safety); if (x.maximo !== null) r.maximo.push(x.maximo); mapa.set(k, r);
  }
  const detalle = [...mapa.values()].sort((a, b) => porTexto(a.gerencia, b.gerencia) || porTexto(a.centro, b.centro) || ordenOcupacion(a.cd, b.cd) || porTexto(a.portafolio, b.portafolio) || porTexto(a.codigo, b.codigo));
  const filasDetalle = detalle.map(x => {
    const ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null, cap = [...x.capacidad.values()].reduce((s, v) => s + v, 0);
    return [x.gerencia, x.centro, x.cd, x.portafolio, x.codigo, x.descripcion, x.canal, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), porc(cap ? x.total / cap : null), num(ss), num(mx)];
  });
  type Resumen = { portafolio: string; codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; total: number; transitos: number; frc: number; tms: number; tmsD1: number; frcW: number; capacidad: Map<string, number>; safety: number[]; maximo: number[] };
  const porMaterial = new Map<string, Resumen>();
  for (const x of detalle) {
    const k = `${x.portafolio}|${x.codigo}`, r = porMaterial.get(k) ?? { portafolio: x.portafolio, codigo: x.codigo, descripcion: x.descripcion, piso: 0, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 0, tms: 0, tmsD1: 0, frcW: 0, capacidad: new Map<string, number>(), safety: [], maximo: [] };
    r.piso += x.piso; r.calidad += x.calidad; r.bloqueado += x.bloqueado; r.total += x.total; r.transitos += x.transitos; r.frc += x.frc; r.tms += x.tms; r.tmsD1 += x.tmsD1; r.frcW += x.frcW;
    for (const [cd, cap] of x.capacidad) r.capacidad.set(cd, Math.max(r.capacidad.get(cd) ?? 0, cap)); r.safety.push(...x.safety); r.maximo.push(...x.maximo); porMaterial.set(k, r);
  }
  const resumen = [...porMaterial.values()].sort((a, b) => porTexto(a.portafolio, b.portafolio) || b.piso - a.piso || porTexto(a.codigo, b.codigo));
  let piso = 0, calidad = 0, bloqueado = 0, total = 0, transitos = 0, frc = 0, tms = 0, tmsD1 = 0, frcW = 0;
  const filasResumen = resumen.map(x => {
    piso += x.piso; calidad += x.calidad; bloqueado += x.bloqueado; total += x.total; transitos += x.transitos; frc += x.frc; tms += x.tms; tmsD1 += x.tmsD1; frcW += x.frcW;
    const cap = [...x.capacidad.values()].reduce((s, v) => s + v, 0), ss = x.safety.length ? x.safety.reduce((s, v) => s + v, 0) / x.safety.length : null, mx = x.maximo.length ? x.maximo.reduce((s, v) => s + v, 0) / x.maximo.length : null;
    return [x.portafolio, x.codigo, x.descripcion, num(x.piso), num(x.calidad), num(x.bloqueado), num(x.total), num(x.transitos), num(x.frc), num(x.tms), num(x.tmsD1), num(x.frc ? x.piso / x.frc : null), num(x.frc ? (x.piso + x.transitos + x.tms + x.tmsD1 - x.frc) / x.frc : null), num(x.frcW), porc(cap ? x.total / cap : null), num(ss), num(mx)];
  });
  const capNorte = [...new Map(datos.map(x => [x.cd, x.capacidad])).values()].reduce((s, v) => s + v, 0), safetyAll = resumen.flatMap(x => x.safety), maxAll = resumen.flatMap(x => x.maximo);
  const pieResumen = ['Total Norte', '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), porc(capNorte ? total / capNorte : null), num(safetyAll.length ? safetyAll.reduce((s, v) => s + v, 0) / safetyAll.length : null), num(maxAll.length ? maxAll.reduce((s, v) => s + v, 0) / maxAll.length : null)];
  tablaSeguimiento('inPortSAIDetalle', 'Portafolio SAI · detalle', ['Gerencia', 'Ce.', 'CD', 'Portafolio', 'Material', 'Descripción Material', 'Canal', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', '% Ocupación', 'Safety Stock', 'Stock Máx'], filasDetalle, ['Total Norte', '', '', '', `${detalle.length} filas`, '', '', num(piso), num(calidad), num(bloqueado), num(total), num(transitos), num(frc), num(tms), num(tmsD1), num(frc ? piso / frc : null), num(frc ? (piso + transitos + tms + tmsD1 - frc) / frc : null), num(frcW), porc(capNorte ? total / capNorte : null), '', ''], [], 'oc-portafolio-sai-detalle');
  tablaSeguimiento('inPortSAIResumen', 'Portafolio SAI · resumen por material', ['Portafolio', 'Material', 'Descripción Material', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'DC Piso', 'DC Piso+Tran+TMS', 'FRC W', '% Ocupación', 'Safety Stock', 'Stock Máx'], filasResumen, pieResumen, [11, 12], 'oc-portafolio-sai-resumen');
  porId('inPortafolioSAINota').textContent = `${fecha(filtro.dia)} · ${plural(detalle.length, 'fila', 'filas')} · ${plural(new Set(datos.map(x => x.cd)).size, 'CD', 'CD')}`;
}

function tablaRanking(lista: readonly { cd: string; hl: number }[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-ranking');
  t.createCaption().textContent = 'HL por CD con las plantas';
  t.caption!.className = 'cc-oculto';
  encabezados(t.createTHead().insertRow(), ['CD', 'HL']);
  const cuerpo = t.createTBody();
  lista.forEach((x, i) => {
    const tr = cuerpo.insertRow();
    const suave = lista.length > 3 && i >= lista.length - 3 ? 'oc-amarilla-suave' : '';
    celda(tr, x.cd, `oc-cd ${suave}`, true);
    celda(tr, num(x.hl), suave);
  });
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  celda(pie, num(lista.reduce((s, x) => s + x.hl, 0)));
  return t;
}

function pintarOcupacion(r: ResultadoInventario) {
  porId('ocFecha').textContent = fecha(hoyComoDia());
  const porCd = [...r.ocupacion.porCd].sort((a, b) => ordenOcupacion(a.cd, b.cd));
  if (!porCd.length) {
    for (const id of ['ocTabla1', 'ocTabla2', 'ocRanking']) porId(id).replaceChildren(vacio());
  } else {
    porId('ocTabla1').replaceChildren(tablaOcupacion(r, porCd));
    porId('ocTabla2').replaceChildren(tablaPiso(r, porCd));
    porId('ocRanking').replaceChildren(tablaRanking(hlPorCd(filas ?? [], { dia: r.dia, cds: cdsRanking(), canales: filtro.canales, categorias: filtro.categorias })));
  }
  porId('ocNota').textContent = 'Semáforo como en el Excel: en la primera tabla, verde por debajo de 85 %, amarillo de 85 % a 90 % y rojo desde 90 % (esas filas van en amarillo); en la segunda, 90 % y 95 %. '
    + 'Inventarios, Preventa, Descarga T1, Descarga T1 D+1, No Show y No Show TMS D+1 se escriben en la tabla (en el Excel también se escriben a mano o vienen de otros archivos); aceptan cuentas como =6*200 y se guardan en este navegador.';
}

// ---------- Pintar ----------

function pintarPestana() {
  if (!resultado) return;
  ocultarTip();
  if (pestana === 'ocupacion') pintarOcupacion(resultado);
  else if (pestana === PESTANA_OCUPACION_CDS) { pintarOcupacionCds(); pintarOcupacionCdsPortafolio(); }
  else if (pestana === PESTANA_SEGUIMIENTO) pintarSeguimiento();
  else if (pestana === PESTANA_OS) pintarOS();
  else if (pestana === PESTANA_INV_INICIAL) pintarInvInicial();
  else if (pestana === PESTANA_INVENTARIOS) pintarInventarios();
  else if (pestana === PESTANA_PLANTAS) pintarPlantas();
  else if (pestana === PESTANA_NATIVA) pintarNativa();
  else if (pestana === PESTANA_REGIONAL_NORTE) pintarRegionalNorte();
  else if (pestana === PESTANA_LLAVE_TSO) pintarLlaveTso();
  else if (pestana === PESTANA_BLOQUEADOS) pintarBloqueados();
  else if (pestana === PESTANA_PORTAFOLIO_P) pintarPortafolioP();
  else if (pestana === PESTANA_PORTAFOLIO_SAI) pintarPortafolioSAI();
  else if (pestana === PESTANA_REGIONAL_RES) pintarRegionalRes();
  else pintarHoja();
}
function pintarResumen(r: ResultadoInventario) {
  const cds = r.ocupacion.porCd.length;
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = r.ocupacion.porCd.length
    ? `${fechaLarga(r.dia)} · semana ${semanaDeDia(r.dia)} · ${plural(cds, 'CD', 'CD')}${filtro.cds.length ? '' : filtro.gerencias.length ? ` de ${filtro.gerencias.length === 1 ? `la gerencia ${filtro.gerencias[0]}` : `${filtro.gerencias.length} gerencias`} (sin las plantas)` : ' de la regional (sin las plantas)'} · ${plural(r.cobertura.materiales.length, 'material', 'materiales')}`
    : `${fechaLarga(r.dia)}: sin datos con estos filtros.`;
}

/** CD de una gerencia elegida (si no se eligió ninguna, todos). */
const enGerencias = (cd: string) => !filtro.gerencias.length || filtro.gerencias.includes(GERENCIA_DE_CD[cd] ?? '');
/** CD con los que se calcula: los elegidos o, si no hay, la regional sin las plantas; siempre dentro de las gerencias elegidas. */
function cdsParaCalculo(): string[] {
  if (!filtro.gerencias.length) return filtro.cds;
  const lista = (filtro.cds.length ? filtro.cds : opciones?.cds ?? []).filter(enGerencias);
  return lista.length ? lista : ['(ningún CD)'];
}
/** CD de la tabla CD | HL: como en el Excel, con las plantas (salvo que se elijan CD). */
function cdsRanking(): string[] | null {
  const base = filtro.cds.length ? filtro.cds : [...(opciones?.cds ?? []), ...(opciones?.plantas ?? CDS_PLANTA)];
  return filtro.cds.length || filtro.gerencias.length ? base.filter(enGerencias) : null;
}

function recalcular() {
  if (!filas || !filtro.dia) return;
  try {
    resultado = calcularInventario(filas, { dia: filtro.dia, cds: cdsParaCalculo(), canales: filtro.canales, categorias: filtro.categorias });
    pintarResumen(resultado);
    pintarPestana();
  } catch (error) {
    resumenTexto.dataset.tipo = 'error';
    resumenTexto.textContent = `No se pudo calcular: ${(error as Error).message}`;
  }
}

// ---------- Pestañas: las hojas del Excel ----------

const barraHojas = porId('inHojas');
const botones = new Map<Pestana, HTMLButtonElement>([
  ['ocupacion', porId<HTMLButtonElement>('inTabOcupacion')],
  [PESTANA_OCUPACION_CDS, porId<HTMLButtonElement>('inTabOcupacionCds')],
  [PESTANA_SEGUIMIENTO, porId<HTMLButtonElement>('inTabSeguimiento')],
  [PESTANA_OS, porId<HTMLButtonElement>('inTabOS')],
  [PESTANA_INV_INICIAL, porId<HTMLButtonElement>('inTabInvInicial')],
  [PESTANA_INVENTARIOS, porId<HTMLButtonElement>('inTabInventarios')],
  [PESTANA_PLANTAS, porId<HTMLButtonElement>('inTabPlantas')],
  [PESTANA_NATIVA, porId<HTMLButtonElement>('inTabNativa')],
  [PESTANA_REGIONAL_RES, porId<HTMLButtonElement>('inTabRegionalRes')],
  [PESTANA_REGIONAL_NORTE, porId<HTMLButtonElement>('inTabRegionalNorte')],
  [PESTANA_LLAVE_TSO, porId<HTMLButtonElement>('inTabLlaveTso')],
  [PESTANA_BLOQUEADOS, porId<HTMLButtonElement>('inTabBloqueados')],
  [PESTANA_PORTAFOLIO_P, porId<HTMLButtonElement>('inTabPortafolioP')],
  [PESTANA_PORTAFOLIO_SAI, porId<HTMLButtonElement>('inTabPortafolioSAI')],
]);
const enlace = (nombre: string) => normal(nombre).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
for (const h of HOJAS) {
  const b = crear('button', 't1-chip in-hoja-pestana', h.nombre);
  b.type = 'button';
  b.id = `inTab-${enlace(h.nombre)}`;
  b.setAttribute('role', 'tab');
  b.setAttribute('aria-controls', 'inPanelHoja');
  b.setAttribute('aria-selected', 'false');
  b.tabIndex = -1;
  b.title = h.descripcion;
  // El color de la pestaña en el Excel (rojo en Regional Res, Regional Norte y Llave TSO; verde en Portafolio).
  if (h.color) b.style.setProperty('--pestana', h.color);
  barraHojas.append(b);
  botones.set(h.nombre, b);
}
const ordenPestanas: Pestana[] = [...botones.keys()];
function elegirPestana(p: Pestana, foco = false) {
  pestana = botones.has(p) ? p : 'ocupacion';
  for (const [k, b] of botones) { const activa = k === pestana; b.setAttribute('aria-selected', String(activa)); b.tabIndex = activa ? 0 : -1; }
  porId('inPanelOcupacion').hidden = pestana !== 'ocupacion';
  porId('inPanelOcupacionCds').hidden = pestana !== PESTANA_OCUPACION_CDS;
  porId('inPanelSeguimiento').hidden = pestana !== PESTANA_SEGUIMIENTO;
  porId('inPanelOS').hidden = pestana !== PESTANA_OS;
  porId('inPanelInvInicial').hidden = pestana !== PESTANA_INV_INICIAL;
  porId('inPanelInventarios').hidden = pestana !== PESTANA_INVENTARIOS;
  porId('inPanelPlantas').hidden = pestana !== PESTANA_PLANTAS;
  porId('inPanelNativa').hidden = pestana !== PESTANA_NATIVA;
  porId('inPanelRegionalNorte').hidden = pestana !== PESTANA_REGIONAL_NORTE;
  porId('inPanelLlaveTso').hidden = pestana !== PESTANA_LLAVE_TSO;
  porId('inPanelBloqueados').hidden = pestana !== PESTANA_BLOQUEADOS;
  porId('inPanelPortafolioP').hidden = pestana !== PESTANA_PORTAFOLIO_P;
  porId('inPanelPortafolioSAI').hidden = pestana !== PESTANA_PORTAFOLIO_SAI;
  porId('inPanelRegionalRes').hidden = pestana !== PESTANA_REGIONAL_RES;
  const panel = porId('inPanelHoja');
  panel.hidden = pestana === 'ocupacion' || pestana === PESTANA_OCUPACION_CDS || pestana === PESTANA_SEGUIMIENTO || pestana === PESTANA_OS || pestana === PESTANA_INV_INICIAL || pestana === PESTANA_INVENTARIOS || pestana === PESTANA_PLANTAS || pestana === PESTANA_NATIVA || pestana === PESTANA_REGIONAL_NORTE || pestana === PESTANA_LLAVE_TSO || pestana === PESTANA_BLOQUEADOS || pestana === PESTANA_PORTAFOLIO_P || pestana === PESTANA_PORTAFOLIO_SAI || pestana === PESTANA_REGIONAL_RES;
  if (!panel.hidden) panel.setAttribute('aria-labelledby', botones.get(pestana)!.id);
  if (foco) botones.get(pestana)!.focus();
  history.replaceState(history.state, '', pestana === 'ocupacion' ? location.pathname : `#${enlace(pestana)}`);
  pintarPestana();
}
// Con flechas del teclado, como pide el patrón de pestañas.
for (const [p, boton] of botones) {
  boton.addEventListener('click', () => elegirPestana(p));
  boton.addEventListener('keydown', e => {
    const i = ordenPestanas.indexOf(p), n = ordenPestanas.length;
    const otra = e.key === 'ArrowRight' ? ordenPestanas[(i + 1) % n] : e.key === 'ArrowLeft' ? ordenPestanas[(i + n - 1) % n] : e.key === 'Home' ? ordenPestanas[0] : e.key === 'End' ? ordenPestanas[n - 1] : null;
    if (otra) { e.preventDefault(); elegirPestana(otra, true); }
  });
}
pestana = ordenPestanas.find(p => p !== 'ocupacion' && enlace(p) === location.hash.slice(1)) ?? 'ocupacion';

// ---------- Hojas de tablas dinámicas ----------

/** Campos que ya filtra la barra de arriba (los demás segmentadores de cada hoja van dentro de la hoja). */
const FILTROS_GENERALES = new Set(['fecha', 'mes', 'semana', 'gerencia', 'cd', 'categorias', 'canal']);
/** Lo elegido en los segmentadores propios de cada hoja: hoja → campo → ítems. */
const elegidosHoja = new Map<string, Record<string, string[]>>();
const multisHoja = new Map<string, { campo: string; llenar: (opciones: { valor: string; texto: string }[], elegidos: string[], todos: string) => void }[]>();
/** Filas de cada día (para no recorrer todo el inventario en cada tabla). */
let porFecha = new Map<number, FilaInventario[]>();
function agruparPorFecha() {
  porFecha = new Map();
  for (const f of filas ?? []) { let l = porFecha.get(f.fecha); if (!l) { l = []; porFecha.set(f.fecha, l); } l.push(f); }
}
const textoItem = (d: Dato, campo: string) => (typeof d === 'number' && normal(campo) === 'fecha' ? fecha(d) : String(d));

/** Los segmentadores propios de la hoja (los que no están arriba), como listas con casillas. */
function segmentadoresHoja(hoja: (typeof HOJAS)[number], filasHoja: readonly FilaInventario[]) {
  const caja = porId('inHojaFiltros');
  const campos = hoja.segmentadores.filter(c => !FILTROS_GENERALES.has(normal(c)));
  caja.hidden = !campos.length;
  if (!campos.length) { caja.replaceChildren(); return; }
  const elegidos = elegidosHoja.get(hoja.nombre) ?? {};
  elegidosHoja.set(hoja.nombre, elegidos);
  let multis = multisHoja.get(hoja.nombre);
  if (!multis || caja.dataset.hoja !== hoja.nombre) {
    caja.replaceChildren();
    caja.dataset.hoja = hoja.nombre;
    multis = campos.map((campo, i) => {
      const id = `inSeg${i}`;
      const raiz = crear('div', 't1-campo t1-multi');
      raiz.id = id;
      const etiqueta = crear('span', 't1-etiqueta', campo);
      etiqueta.id = `${id}Et`;
      raiz.append(etiqueta);
      caja.append(raiz);
      const m = crearMultiHoja(id, etiqueta.id, `Todos (${campo})`, lista => { elegidos[campo] = lista; pintarHoja(); });
      return { campo, llenar: m.llenar };
    });
    multisHoja.set(hoja.nombre, multis);
  }
  for (const m of multis) {
    const items = new Map<string, Dato>();
    for (const f of filasHoja) { const d = dimension(f, m.campo); items.set(String(d), d); }
    const opciones = [...items.values()].sort((a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : String(a).localeCompare(String(b), 'es', { numeric: true }))).map(d => ({ valor: String(d), texto: textoItem(d, m.campo) || '(en blanco)' }));
    elegidos[m.campo] = (elegidos[m.campo] ?? []).filter(v => items.has(v));
    m.llenar(opciones, elegidos[m.campo], 'Todos');
  }
}

function pintarHoja() {
  const hoja = HOJAS.find(h => h.nombre === pestana);
  if (!hoja || !filas) return;
  porId('inHojaT').textContent = hoja.nombre;
  porId('inHojaS').textContent = hoja.descripcion;
  const nota = porId('inHojaNota');
  nota.hidden = !hoja.faltan?.length;
  nota.textContent = hoja.faltan?.length ? `Esta hoja también usa datos que la app aún no tiene: ${hoja.faltan.join('; ')}.` : '';
  // Fechas: un día (la elegida arriba) o las fechas visibles (Mes y Semana de arriba) para las tablas por fecha.
  const delDia = porFecha.get(filtro.dia) ?? [];
  const rango = fechasVisibles().flatMap(d => porFecha.get(d) ?? []);
  const usaRango = hoja.tablas.some(t => t.fecha === 'rango');
  segmentadoresHoja(hoja, usaRango ? rango : delDia);
  const q = porId<HTMLInputElement>('inHojaBuscar').value.trim().toLowerCase();
  const buscar = (l: readonly FilaInventario[]) => (q ? l.filter(f => `${f.codigo} ${f.descripcion} ${f.cd} ${f.centro}`.toLowerCase().includes(q)) : l);
  const base: Record<string, readonly Dato[]> = {};
  const cds = cdsParaCalculo();
  if (cds.length) base.CD = cds;
  if (filtro.categorias.length) base['Categorías'] = filtro.categorias;
  if (filtro.canales.length) base.Canal = filtro.canales;
  for (const [campo, lista] of Object.entries(elegidosHoja.get(hoja.nombre) ?? {})) if (lista.length) base[campo] = lista;
  porId('inHojaTablas').replaceChildren(...hoja.tablas.map(t => tablaDinamica(t, buscar(t.fecha === 'rango' ? rango : t.fecha === 'dia' ? delDia : filas!), base)));
}
let esperaHoja = 0;
porId('inHojaBuscar').addEventListener('input', () => { clearTimeout(esperaHoja); esperaHoja = window.setTimeout(pintarHoja, 200); });

// ---------- Filtros ----------

/** Lista desplegable con casillas (CD, canal y categoría). */
function crearMulti(id: string, etiquetaId: string, cual: Lista, todosTexto: string) {
  const raiz = porId(id);
  const boton = crear('button', 't1-multi-boton');
  boton.type = 'button';
  boton.setAttribute('aria-expanded', 'false');
  const valor = crear('span', 't1-multi-valor', 'Todos');
  valor.id = `${id}Valor`;
  boton.setAttribute('aria-labelledby', `${etiquetaId} ${valor.id}`);
  boton.append(valor, icono('m6 9 6 6 6-6'));
  const panel = crear('div', 't1-multi-panel');
  panel.hidden = true;
  panel.setAttribute('role', 'group');
  panel.setAttribute('aria-labelledby', etiquetaId);
  const todos = crear('button', 't1-multi-todos', todosTexto);
  todos.type = 'button';
  const lista = crear('div', 't1-multi-lista');
  panel.append(todos, lista);
  raiz.append(boton, panel);
  const abrir = (si: boolean) => {
    panel.hidden = !si;
    boton.setAttribute('aria-expanded', String(si));
    if (si) panel.querySelector<HTMLElement>('input, button')?.focus();
  };
  boton.addEventListener('click', () => abrir(panel.hidden !== false));
  todos.addEventListener('click', () => { filtro[cual] = []; pintarFiltros(); recalcular(); });
  panel.addEventListener('keydown', e => { if (e.key === 'Escape') { abrir(false); boton.focus(); } });
  lista.addEventListener('change', e => {
    const casilla = e.target as HTMLInputElement;
    const elegidos = filtro[cual];
    const i = elegidos.indexOf(casilla.value);
    if (casilla.checked && i < 0) elegidos.push(casilla.value);
    if (!casilla.checked && i >= 0) elegidos.splice(i, 1);
    elegidos.sort(porTexto);
    pintarFiltros();
    recalcular();
  });
  document.addEventListener('pointerdown', e => { if (!panel.hidden && !raiz.contains(e.target as Node)) abrir(false); });
  return { boton, valor, lista };
}
const multis: Record<Lista, ReturnType<typeof crearMulti>> = {
  gerencias: crearMulti('inMultiGerencias', 'inGerenciasEt', 'gerencias', 'Todas las gerencias'),
  cds: crearMulti('inMultiCds', 'inCdsEt', 'cds', 'La regional (todos los CD sin las plantas)'),
  categorias: crearMulti('inMultiCategorias', 'inCategoriasEt', 'categorias', 'Todas las categorías'),
  canales: crearMulti('inMultiCanales', 'inCanalesEt', 'canales', 'Todos los canales'),
};
const NOMBRE_LISTA: Record<Lista, string> = { gerencias: 'Gerencia', cds: 'CD', canales: 'Canal', categorias: 'Categoría' };

function pintarFiltros() {
  if (!opciones) return;
  // Como los segmentadores del Excel: al elegir gerencias, la lista de CD muestra solo los suyos.
  filtro.cds = filtro.cds.filter(enGerencias);
  llenarFechas();
  const casilla = (valor: string, texto: string, elegido: boolean, detalle?: string) => {
    const et = crear('label', 't1-casilla');
    const c = crear('input');
    c.type = 'checkbox';
    c.value = valor;
    c.checked = elegido;
    const t = crear('span', undefined, texto);
    if (detalle) t.append(crear('small', undefined, detalle));
    et.append(c, t);
    return et;
  };
  const valores: Record<Lista, { valor: string; detalle?: string }[]> = {
    gerencias: [...new Set([...opciones.cds, ...opciones.plantas].map(cd => GERENCIA_DE_CD[cd]).filter(Boolean))].sort(porTexto).map(valor => ({ valor })),
    cds: [...opciones.cds.filter(enGerencias).map(valor => ({ valor })), ...opciones.plantas.filter(enGerencias).map(valor => ({ valor, detalle: 'planta' }))],
    canales: opciones.canales.map(valor => ({ valor })),
    categorias: opciones.categorias.map(valor => ({ valor })),
  };
  for (const cual of Object.keys(multis) as Lista[]) {
    const m = multis[cual];
    m.lista.classList.toggle('t1-multi-lista-2', valores[cual].length > 8);
    m.lista.replaceChildren(...valores[cual].map(v => casilla(v.valor, v.valor, filtro[cual].includes(v.valor), v.detalle)));
    const elegidos = filtro[cual];
    m.valor.textContent = !elegidos.length ? (cual === 'cds' ? 'Regional' : 'Todos') : elegidos.length === 1 ? elegidos[0] : `${elegidos.length} elegidos`;
    m.boton.classList.toggle('t1-con-valor', elegidos.length > 0);
  }
  const lista = porId('inActivos');
  const activos = (Object.keys(multis) as Lista[]).flatMap(cual => filtro[cual].map(v => [cual, v] as const));
  lista.hidden = !activos.length;
  lista.replaceChildren(...activos.map(([cual, valor]) => {
    const li = crear('li');
    const b = crear('button', 't1-activo');
    b.type = 'button';
    const texto = `${NOMBRE_LISTA[cual]}: ${valor}`;
    b.setAttribute('aria-label', `Quitar filtro ${texto}`);
    b.append(crear('span', undefined, texto), icono('M7 7l10 10M17 7 7 17'));
    b.addEventListener('click', () => {
      filtro[cual] = filtro[cual].filter(x => x !== valor);
      anuncio.textContent = `Se quitó el filtro ${texto}.`;
      pintarFiltros(); recalcular();
      porId<HTMLButtonElement>('inLimpiar').focus();
    });
    li.append(b);
    return li;
  }));
}
/** Fechas que se pueden elegir con el mes y la semana elegidos. */
const fechasVisibles = () => (opciones?.dias ?? []).filter(d => (!filtro.mes || mesDeDia(d) === filtro.mes) && (!filtro.semana || semanaDeDia(d) === filtro.semana));
/** Mes, Fecha y Semana se acotan entre sí como los segmentadores del Excel; la fecha elegida siempre es una de las visibles. */
function llenarFechas() {
  if (!opciones) return;
  const meses = [...new Set(opciones.dias.map(mesDeDia))].reverse();
  campoMes.replaceChildren(new Option('Todos', ''), ...meses.map(m => new Option(nombreMes(m), m)));
  campoMes.value = filtro.mes;
  const semanas = [...new Set(opciones.dias.filter(d => !filtro.mes || mesDeDia(d) === filtro.mes).map(semanaDeDia))].sort((a, b) => b - a);
  campoSemana.replaceChildren(new Option('Todas', '0'), ...semanas.map(s => new Option(`Semana ${s}`, String(s))));
  campoSemana.value = String(filtro.semana);
  const fechas = fechasVisibles();
  campoDia.replaceChildren(...[...fechas].reverse().map(d => new Option(fechaLarga(d), String(d))));
  campoDia.value = String(filtro.dia);
}
/** Al cambiar el mes o la semana, si la fecha elegida queda por fuera, se pasa a la última que queda. */
function ajustarFecha() {
  const fechas = fechasVisibles();
  if (fechas.length && !fechas.includes(filtro.dia)) filtro.dia = fechas[fechas.length - 1];
  diaPorDefecto = false;
  pintarFiltros();
  recalcular();
}
campoMes.addEventListener('change', () => {
  filtro.mes = campoMes.value;
  if (filtro.semana && !(opciones?.dias ?? []).some(d => mesDeDia(d) === filtro.mes && semanaDeDia(d) === filtro.semana)) filtro.semana = 0;
  ajustarFecha();
});
campoSemana.addEventListener('change', () => { filtro.semana = Number(campoSemana.value); ajustarFecha(); });
campoDia.addEventListener('change', () => { filtro.dia = Number(campoDia.value); diaPorDefecto = false; recalcular(); });
porId<HTMLButtonElement>('inNativaVerFiltros').addEventListener('click', e => {
  const boton = e.currentTarget as HTMLButtonElement, panel = porId('inNativaFiltros');
  panel.hidden = !panel.hidden;
  boton.setAttribute('aria-expanded', String(!panel.hidden));
  boton.textContent = panel.hidden ? 'Ver filtros' : 'Ocultar filtros';
});
porId<HTMLButtonElement>('inNatFechaAnterior').addEventListener('click', () => { ventanaFechasNativa = Math.max(0, ventanaFechasNativa - 1); pintarNativa(); });
porId<HTMLButtonElement>('inNatFechaSiguiente').addEventListener('click', () => { ventanaFechasNativa++; pintarNativa(); });
porId('inLimpiar').addEventListener('click', () => {
  filtro.mes = ''; filtro.semana = 0; filtro.gerencias = []; filtro.cds = []; filtro.canales = []; filtro.categorias = [];
  if (opciones?.dias.length) filtro.dia = opciones.dias[opciones.dias.length - 1];
  diaPorDefecto = true;
  anuncio.textContent = 'Se quitaron los filtros.';
  pintarFiltros(); recalcular();
});

// ---------- Carga de datos ----------

function mostrarVacio(sinDatos: boolean) {
  porId('inVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('#inFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      carga = await consultarEstado();
      porId('inHeroDatos').textContent = textoCarga(carga);
      if (!carga) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay datos: súbelos en Carga de datos.';
        return;
      }
      resumenTexto.textContent = `Cargando ${plural(carga.filas, 'registro', 'registros')} de inventario…`;
      filas = filasInventario(await pedirDatos(carga));
      agruparPorFecha();
      prepararOcupacionCds(filas);
      prepararPlantas(filas);
      prepararNativa(filas);
      prepararRegionalRes(filas);
      opciones = opcionesInventario(filas);
      const todosCds = [...opciones.cds, ...opciones.plantas];
      filtro.cds = filtro.cds.filter(v => todosCds.includes(v));
      filtro.canales = filtro.canales.filter(v => opciones!.canales.includes(v));
      filtro.categorias = filtro.categorias.filter(v => opciones!.categorias.includes(v));
      if (!fechasVisibles().length) { filtro.mes = ''; filtro.semana = 0; }
      const visibles = fechasVisibles();
      if (diaPorDefecto || !visibles.includes(filtro.dia)) filtro.dia = visibles[visibles.length - 1];
      mostrarVacio(false);
      pintarFiltros();
      elegirPestana(pestana);
      recalcular();
    } catch (error) {
      resumenTexto.dataset.tipo = 'error';
      resumenTexto.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    } finally {
      document.body.classList.remove('t1-cargando');
      cargando = null;
    }
  })();
  return cargando;
}

/** Si alguien sube datos mientras la página está abierta, se cargan sin recargar. */
async function revisarCargasNuevas() {
  if (cargando || document.hidden) return;
  try {
    const nueva = await consultarEstado();
    if ((nueva?.creado_en ?? null) !== (carga?.creado_en ?? null) && !cargando) await cargar();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCargasNuevas(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCargasNuevas(); });

void cargar();

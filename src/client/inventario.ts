// Inventario Regional Norte (Service level). Trae del servidor el inventario guardado (todas las cargas juntas, en
// columnas) y el de las plantas, y calcula TODO en el navegador (las reglas del Excel viven en src/shared). Las pestañas
// son las hojas del Excel «Inventario Regional Norte»: Ocupación (sus tablas, aquí abajo) y las demás (Ocupación CDs, OS,
// Seg Día, Regional, Inventarios, Plantas…), que son sus tablas dinámicas tal como están en el Excel
// (src/shared/hojas-inventario-definiciones.ts, generado con scripts/generar-hojas-inventario.ts) dibujadas por
// inventario-hojas.ts, cada hoja con sus segmentadores. Los datos se suben en Carga de datos. Tema, usuario y salida: modulos.ts.
import { porId } from './dom';
import { MESES, isoDeDia } from '../shared/t1';
import {
  CDS_PLANTA, GERENCIA_DE_CD, LIMITES_OCUPACION, LIMITES_OCUPACION_PISO, calcularInventario, filasInventario, hlPorCd, luz, opcionesInventario, ordenOcupacion, semanaDeDia,
} from '../shared/inventario';
import type { FilaInventario, Luz, OcupacionCd, ResultadoInventario } from '../shared/inventario';
import { HOJAS } from '../shared/hojas-inventario-definiciones';
import { calcularPivote, claveItem, compararItems, dimension, normal } from '../shared/pivote';
import type { Dato } from '../shared/pivote';
import { tablaDinamica, tablaFija } from './inventario-hojas';
import { detenerEntrada, entradaTablas } from './entrada-tablas';
import { crearMulti as crearMultiHoja } from './inventario-ui';
import type { Multi } from './inventario-ui';
import { aplicarComplementos } from '../shared/formatos-carga';
import { configTabla } from '../shared/hojas-inventario';
import type { HojaInventario, SegmentadorHoja, TablaHoja } from '../shared/hojas-inventario';
import { vistaTabla } from '../shared/hojas-inventario-texto';
import {
  SIN_CONEXION, consultarEstados, crear, fecha, fechaLarga, mesDeDia, nombreMes, pedirComplementos, pedirDatos, pedirPlantas, plural, porTexto, textoCarga,
} from './inventario-comun';
import type { CargaInventario } from './inventario-comun';
import { comparable, elegirPedidos, rangoPedido, tomarPedidoSora } from './pedido-sora';
import type { PedidoSora } from './pedido-sora';
import { ID_TABLA_PISO, conCambioPiso, leerCambiosPiso, tablaPisoDelDia } from '../shared/ocupacion-piso';
import type { CambiosPiso, CampoPiso, TablaPisoExcel, ValorPiso } from '../shared/ocupacion-piso';

const SVG = 'http://www.w3.org/2000/svg';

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

const anuncio = porId('inAnuncio');
const resumenTexto = porId('inResumen');
const tablero = porId('inTablero');
const campoDia = porId<HTMLSelectElement>('inDia');
const campoMes = porId<HTMLSelectElement>('inMes');
const campoSemana = porId<HTMLSelectElement>('inSemana');

// ---------- Ventanita de detalle ----------

const tip = porId('inTip');
const ocultarTip = () => { tip.hidden = true; };
addEventListener('scroll', ocultarTip, { passive: true });

const vacio = (texto = 'Sin datos con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

// ---------- Pestaña: ocupación (las tablas de la hoja «Ocupación» del Excel) ----------

// La fecha del último inventario de la primera tabla (en el Excel sale del archivo Inventario Fiscal) se puede escribir
// y se guarda en este navegador, por CD. Lo que se escribe en la segunda tabla se guarda en el servidor (más abajo).
// «dias» es lo que antes se escribía en la segunda tabla en este navegador: se conserva, pero ya no se usa.
interface Manual { dias: Record<string, unknown>; inventarios: Record<string, number> }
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

// Lo escrito en la segunda tabla (src/shared/ocupacion-piso.ts): una hoja manual del servidor que ve todo el equipo.
// Solo un administrador la cambia; los demás la ven igual, sin poder escribir.
const RUTA_HOJAS = '/api/inventario/hojas';
/** Lo último que se trajo del servidor (o se guardó) y su versión (para no pisar el cambio de otro). */
let confirmadosPiso: { version: number; datos: CambiosPiso } = { version: 0, datos: { dias: {} } };
/** Lo escrito que aún se está guardando: se ve encima de lo del servidor. */
const pendientesPiso: { dia: number; cd: string; campo: CampoPiso; valor: ValorPiso }[] = [];
const cambiosPiso = () => pendientesPiso.reduce((c, x) => conCambioPiso(c, x.dia, x.cd, x.campo, x.valor), confirmadosPiso.datos);
const soloLectura = () => document.documentElement.hasAttribute('data-solo-lectura');
async function traerCambiosPiso(): Promise<{ version: number; datos: CambiosPiso }> {
  const r = await fetch(`${RUTA_HOJAS}?prefijo=${encodeURIComponent(ID_TABLA_PISO)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudo traer lo escrito en la segunda tabla.');
  const hoja = ((cuerpo.hojas ?? []) as { id: string; version: number; datos: unknown }[]).find(x => x.id === ID_TABLA_PISO);
  const traida = { version: hoja ? Number(hoja.version) || 0 : 0, datos: leerCambiosPiso(hoja?.datos) };
  // Un pedido que llega tarde no deja algo más viejo que lo que ya se tiene (p. ej. lo recién guardado).
  if (traida.version >= confirmadosPiso.version) confirmadosPiso = traida;
  return traida;
}
/** Trae lo escrito y, si cambió (otro lo escribió), repinta. */
async function refrescarCambiosPiso() {
  const antes = confirmadosPiso.version;
  try { await traerCambiosPiso(); } catch { return; }
  if (confirmadosPiso.version !== antes && pestana === 'ocupacion' && resultado) programarRepinte();
}
let colaPiso: Promise<unknown> = Promise.resolve();
/**
 * Escribe una casilla de la segunda tabla para ese día: se ve enseguida y se guarda en el servidor, uno detrás de otro.
 * Si otro guardó en medio (409), se trae lo suyo y se repite el cambio encima (hasta 3 veces). Si no se puede guardar,
 * vuelve lo que había y se avisa.
 */
function escribirPiso(dia: number, cd: string, campo: CampoPiso, valor: ValorPiso) {
  if (soloLectura()) return;
  const cambio = { dia, cd, campo, valor };
  pendientesPiso.push(cambio);
  avisoPiso('');
  const hacer = async () => {
    for (let intento = 0; ; intento++) {
      const actual = await traerCambiosPiso();
      const nuevos = conCambioPiso(actual.datos, dia, cd, campo, valor);
      const r = await fetch(`${RUTA_HOJAS}/${encodeURIComponent(ID_TABLA_PISO)}`, {
        method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ version: actual.version, datos: nuevos }),
      });
      if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
      const cuerpo = await r.json().catch(() => ({}));
      if (r.status === 409 && intento < 3) continue;
      if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar lo escrito en la segunda tabla.');
      confirmadosPiso = { version: Number(cuerpo.version) || actual.version + 1, datos: nuevos };
      return;
    }
  };
  colaPiso = colaPiso.then(hacer)
    .catch((error: unknown) => avisoPiso(`${error instanceof TypeError ? SIN_CONEXION : (error as Error).message} Se dejó lo que había.`))
    .finally(() => { pendientesPiso.splice(pendientesPiso.indexOf(cambio), 1); programarRepinte(); });
}
function avisoPiso(texto: string) {
  const el = porId('ocAviso');
  el.textContent = texto;
  el.hidden = !texto;
}
document.addEventListener('solo-lectura', () => { if (pestana === 'ocupacion' && resultado) programarRepinte(); });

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
function entrada(clave: string, columna: string, valor: number | null | undefined, etiqueta: string, alGuardar: (v: number | undefined) => void): HTMLInputElement {
  const i = crear('input', 'oc-entrada');
  i.type = 'text';
  i.inputMode = 'decimal';
  i.autocomplete = 'off';
  i.readOnly = soloLectura();
  i.value = valor == null ? '' : Math.round(valor) === 0 ? '0' : num(valor);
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
    if (e.key === 'Escape') { i.value = valor == null ? '' : num(valor); i.removeAttribute('aria-invalid'); i.blur(); }
  });
  return i;
}
/** Fecha del último inventario del CD (en el Excel sale del archivo Inventario Fiscal): verde si ya pasó, amarillo si es hoy y rojo si es más adelante. */
/** Una casilla de texto (el Concepto de la segunda tabla): vacía, vale lo del Excel. */
function entradaTexto(clave: string, columna: string, valor: string | null | undefined, etiqueta: string, alGuardar: (v: string | undefined) => void): HTMLInputElement {
  const i = crear('input', 'oc-entrada oc-entrada-texto');
  i.type = 'text';
  i.autocomplete = 'off';
  i.readOnly = soloLectura();
  i.maxLength = 60;
  i.value = valor ?? '';
  i.dataset.clave = clave;
  i.dataset.columna = columna;
  i.setAttribute('aria-label', etiqueta);
  i.addEventListener('focus', () => i.select());
  i.addEventListener('change', () => { alGuardar(i.value.trim() || undefined); programarRepinte(); });
  i.addEventListener('keydown', e => {
    if (e.key === 'Enter') { e.preventDefault(); bajar(i, e.shiftKey ? -1 : 1); }
    if (e.key === 'Escape') { i.value = valor ?? ''; i.blur(); }
  });
  return i;
}
function celdaInventario(td: HTMLTableCellElement, cd: string, tablaId: string, d: number | null | undefined, alGuardar: (d: number | undefined) => void, soloVer = false) {
  const hoy = hoyComoDia();
  if (d) td.classList.add(d === hoy ? 'oc-inv-hoy' : d > hoy ? 'oc-inv-futuro' : 'oc-inv-pasado');
  const i = crear('input', 'oc-entrada oc-entrada-fecha');
  i.type = 'date';
  if (d) i.value = isoDeDia(d); else i.classList.add('oc-vacia');
  i.dataset.clave = `inv|${tablaId}|${cd}`;
  i.dataset.columna = `inv${tablaId}`;
  i.readOnly = soloVer;
  i.setAttribute('aria-label', `Fecha del último inventario de ${cd}`);
  i.addEventListener('change', () => {
    alGuardar(i.value ? diaDeIso(i.value) : undefined);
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

/** El día de la semana corto, como =TEXTO(fecha;"ddd") en el Excel. */
const DIA_CORTO = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
const diaSemana = (d: number) => DIA_CORTO[new Date(Date.UTC(1899, 11, 30) + d * 86_400_000).getUTCDay()];

/**
 * Tabla «OCUPACIÓN CDS REGIONAL NORTE» (filas 12 a 30 de la hoja), con las columnas que se ven en el Excel: en su
 * versión actual, Preventa (O) y Variación (T) están ocultas y se ve Día (P), el día de la semana del último inventario.
 */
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
  for (let k = 0; k < 3; k++) filaTitulo.append(crear('td', 'oc-sin-borde'));
  encabezados(cab.insertRow(), [
    'CD', 'HL', 'Tránsitos', ['FRC', '', 'Pronóstico de venta del día'], 'TMS', 'Capacidad',
    ['% Ocupación', '', 'HL ÷ Capacidad'], ['% Ocupación + Tránsitos', '', '(HL + Tránsitos) ÷ Capacidad'], ['DC', '', 'HL ÷ FRC (días)'],
    ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario (en el Excel sale del archivo Inventario Fiscal)'], ['Día', 'oc-cab-gris', 'Día de la semana del último inventario'],
  ]);
  const cuerpo = t.createTBody();
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const amarilla = luz(o.ocupacion, LIMITES_OCUPACION) === 'rojo' ? 'oc-amarilla' : '';
    celda(tr, o.cd, `oc-cd ${amarilla}`, true);
    for (const x of [o.total, o.transitos, o.frc, o.tms, o.capacidad]) celda(tr, num(x), amarilla);
    celda(tr, conLuz(o.ocupacion, LIMITES_OCUPACION), amarilla);
    celda(tr, conLuz(o.ocupacionTransitos, LIMITES_OCUPACION), amarilla);
    celda(tr, num(o.dc), `oc-negrita ${amarilla}`);
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '1', manual.inventarios[o.cd] ?? o.inventarioFiscal, d => {
      if (d) manual.inventarios[o.cd] = d; else delete manual.inventarios[o.cd];
      guardarManual();
    });
    const inventario = manual.inventarios[o.cd] ?? o.inventarioFiscal ?? null;
    celda(tr, inventario ? diaSemana(inventario) : '', 'oc-dia');
  }
  const reg = r.ocupacion.regional;
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  for (const x of [reg.total, reg.transitos, reg.frc, reg.tms, reg.capacidad]) celda(pie, num(x));
  celda(pie, conLuz(reg.ocupacion, LIMITES_OCUPACION));
  celda(pie, conLuz(reg.ocupacionTransitos, LIMITES_OCUPACION));
  celda(pie, num(reg.dc));
  celda(pie, '');
  celda(pie, '');
  return t;
}

/** Las segundas tablas que trajeron los Excel subidos, por CD y de la más vieja a la más nueva (una vez por carga). */
let tablasExcelPiso: { fuente: Fuente; porCd: Map<string, { dia: number; tabla: TablaPisoExcel }[]> } | null = null;
function tablasExcelDe(): Map<string, { dia: number; tabla: TablaPisoExcel }[]> {
  if (tablasExcelPiso?.fuente !== fuenteInventario) {
    const porCd = new Map<string, { dia: number; tabla: TablaPisoExcel }[]>();
    for (const dia of fuenteInventario.dias) {
      const vistos = new Set<string>();
      for (const f of fuenteInventario.porFecha.get(dia) ?? []) {
        if (!f.hojaPiso || vistos.has(f.cd)) continue;
        vistos.add(f.cd);
        let l = porCd.get(f.cd);
        if (!l) porCd.set(f.cd, (l = []));
        l.push({ dia, tabla: f.hojaPiso });
      }
    }
    tablasExcelPiso = { fuente: fuenteInventario, porCd };
  }
  return tablasExcelPiso.porCd;
}

/**
 * Tabla de PT Piso con las descargas (en el Excel, desde el 29/12/2026, en las columnas BC a BR de la hoja): la segunda
 * ocupación suma lo que se descarga y resta el No Show. En el Excel esta tabla se pega y se escribe a mano, y se queda
 * igual de un día a otro: aquí se muestra la última que trajo un Excel subido (PT Piso, Calidad, Concepto, descargas,
 * HL, Preventa, No Show, capacidad, fecha del inventario y las filas en amarillo) con lo escrito en la app encima
 * (src/shared/ocupacion-piso.ts). Si ningún Excel la trae, PT Piso es el HL total del CD y la capacidad la de la primera.
 */
function tablaPiso(r: ResultadoInventario, porCd: readonly OcupacionCd[]): { tabla: HTMLTableElement; diaExcel: number | null } {
  const t = crear('table', 'oc-tabla oc-tabla-2');
  t.createCaption().textContent = `Ocupación con PT Piso y descargas, ${fecha(r.dia)}`;
  t.caption!.className = 'cc-oculto';
  encabezados(t.createTHead().insertRow(), [
    'CD', ['PT Piso', '', 'Lo que tiene pegado la segunda tabla del Excel (se queda igual hasta que se cambie); si ningún Excel la trae, el HL total del CD'],
    'Calidad', 'Concepto', 'Descarga T1', 'HL', 'Preventa', 'Descarga T1 D+1', 'No Show', ['Capacidad', '', 'La que tiene pegada la segunda tabla del Excel; si ningún Excel la trae, la de la primera tabla'],
    ['% Ocupación', '', 'PT Piso ÷ Capacidad'], ['% Ocupación', '', '(PT Piso + Descarga T1 + Descarga T1 D+1 − No Show) ÷ Capacidad'],
    ['No Show TMS D+1', 'oc-cab-negra'], ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario'], ['Día', 'oc-cab-gris', 'Día de la semana del último inventario'],
  ]);
  const cuerpo = t.createTBody();
  const s = { piso: 0, d1: 0, hl: 0, pre: 0, d2: 0, ns: 0, cap: 0, nsd: 0 };
  const excel = tablasExcelDe();
  const cambios = cambiosPiso();
  const ver = soloLectura();
  let diaExcel: number | null = null;
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const p = tablaPisoDelDia(r.dia, o.cd, excel.get(o.cd) ?? [], cambios);
    if (p.diaExcel !== null && (diaExcel === null || p.diaExcel > diaExcel)) diaExcel = p.diaExcel;
    const v = p.valores;
    // La fila que se pinta a mano en el Excel (como Turbaco el 29/12/2026) va igual, en su amarillo claro.
    const amarilla = p.resaltada ? ' oc-amarilla-suave' : '';
    const piso = v.piso === undefined ? o.total : v.piso;
    const capacidad = v.capacidad === undefined ? o.capacidad : v.capacidad;
    const inventario = v.inventario === undefined ? o.inventarioFiscal : v.inventario;
    const [d1, d2, ns, nsd] = [v.descargaT1 ?? 0, v.descargaT1D1 ?? 0, v.noShow ?? 0, v.noShowD1 ?? 0];
    /** Casilla de cifra: lo escrito vale desde este día (si no cambió, no se guarda nada). */
    const cifra = (campo: Exclude<CampoPiso, 'concepto' | 'inventario'>, etiqueta: string, valor: number | null | undefined = v[campo], clase = `oc-escribir${amarilla}`) =>
      celda(tr, entrada(`${campo}|${o.cd}`, campo, valor, `${etiqueta} de ${o.cd}`, x => { if ((x ?? null) !== (valor ?? null)) escribirPiso(r.dia, o.cd, campo, x ?? null); }), clase);
    celda(tr, o.cd, `oc-cd${amarilla}`, true);
    cifra('piso', 'PT Piso', piso);
    cifra('calidad', 'Calidad');
    celda(tr, entradaTexto(`concepto|${o.cd}`, 'concepto', v.concepto, `Concepto de ${o.cd}`, x => { if ((x ?? null) !== (v.concepto ?? null)) escribirPiso(r.dia, o.cd, 'concepto', x ?? null); }), `oc-escribir${amarilla}`);
    cifra('descargaT1', 'Descarga T1');
    cifra('hl', 'HL');
    cifra('preventa', 'Preventa');
    cifra('descargaT1D1', 'Descarga T1 D+1');
    cifra('noShow', 'No Show');
    cifra('capacidad', 'Capacidad', capacidad);
    const ocup = capacidad ? (piso ?? 0) / capacidad : null;
    const conDescargas = capacidad ? ((piso ?? 0) + d1 + d2 - ns) / capacidad : null;
    celda(tr, conLuz(ocup, LIMITES_OCUPACION_PISO), `oc-negrita${amarilla}`);
    celda(tr, conLuz(conDescargas, LIMITES_OCUPACION_PISO), `oc-negrita${amarilla}`);
    cifra('noShowD1', 'No Show TMS D+1', v.noShowD1, 'oc-escribir');
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '2', inventario, d => { if ((d ?? null) !== (inventario ?? null)) escribirPiso(r.dia, o.cd, 'inventario', d ?? null); }, ver);
    celda(tr, inventario ? diaSemana(inventario) : '', 'oc-dia');
    s.piso += piso ?? 0; s.d1 += d1; s.hl += v.hl ?? 0; s.pre += v.preventa ?? 0; s.d2 += d2; s.ns += ns; s.cap += capacidad ?? 0; s.nsd += nsd;
  }
  // Regional, como el Excel: suma todo menos la Calidad (que allí no tiene total) y el Concepto.
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  celda(pie, num(s.piso));
  celda(pie, '');
  celda(pie, '');
  for (const x of [s.d1, s.hl, s.pre, s.d2, s.ns, s.cap]) celda(pie, num(x));
  celda(pie, conLuz(s.cap ? s.piso / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, conLuz(s.cap ? (s.piso + s.d1 + s.d2 - s.ns) / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, num(s.nsd), 'oc-pie-negro');
  celda(pie, '', 'oc-sin-borde');
  celda(pie, '', 'oc-sin-borde');
  return { tabla: t, diaExcel };
}

/** Tabla CD | HL de la derecha de la hoja: todos los CD con las plantas, de mayor a menor; los 3 más pequeños en amarillo claro. */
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
  let diaExcel: number | null = null;
  if (!porCd.length) {
    for (const id of ['ocTabla1', 'ocTabla2', 'ocRanking']) porId(id).replaceChildren(vacio());
  } else {
    porId('ocTabla1').replaceChildren(tablaOcupacion(r, porCd));
    const piso = tablaPiso(r, porCd);
    diaExcel = piso.diaExcel;
    porId('ocTabla2').replaceChildren(piso.tabla);
    porId('ocRanking').replaceChildren(tablaRanking(hlPorCd(filas ?? [], { dia: r.dia, cds: cdsRanking(), canales: filtro.canales, categorias: filtro.categorias })));
  }
  porId('ocNota').textContent = 'Semáforo como en el Excel: en la primera tabla, verde por debajo de 85 %, amarillo de 85 % a 90 % y rojo desde 90 % (esas filas van en amarillo); en la segunda, 90 % y 95 %. '
    + `La segunda tabla se queda como la tiene escrita el Excel: ${diaExcel ? `es la del Excel subido del ${fecha(diaExcel)}` : 'ningún Excel subido la trae hasta este día (PT Piso es el HL del CD y la capacidad, la de la primera tabla)'}, `
    + 'y solo cambia cuando se sube un Excel con otra o cuando se escribe en sus casillas (acepta cuentas como =6*200). Lo escrito vale desde ese día en adelante y lo ve todo el equipo'
    + (soloLectura() ? '; solo un administrador puede escribir en ella.' : '.');
}

// ---------- Pintar ----------

/**
 * Con «animar», las tablas entran con su animación (al cargar, al cambiar filtros o de pestaña). Sin ella (al escribir
 * en una celda o al buscar) se repintan quietas.
 */
function pintarPestana(animar = false) {
  ocultarTip();
  if (pestana === 'ocupacion') {
    if (!resultado) return;
    pintarOcupacion(resultado);
    if (animar) entradaTablas([...porId('inPanelOcupacion').querySelectorAll<HTMLElement>('.oc-bloque')]);
    else detenerEntrada();
  } else pintarHoja(animar);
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
    pintarPestana(true);
  } catch (error) {
    resumenTexto.dataset.tipo = 'error';
    resumenTexto.textContent = `No se pudo calcular: ${(error as Error).message}`;
  }
}

// ---------- Pestañas: las hojas del Excel ----------

// Ocupación se dibuja aparte; las demás hojas son las tablas dinámicas del Excel (HOJAS), en el orden de sus pestañas.
// La barra de filtros de arriba es la de la hoja Ocupación: cada hoja trae sus propios segmentadores.
const barraHojas = porId('inHojas');
const enlace = (nombre: string) => normal(nombre).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
const botones = new Map<Pestana, HTMLButtonElement>([['ocupacion', porId<HTMLButtonElement>('inTabOcupacion')]]);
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
  porId('inFiltros').hidden = pestana !== 'ocupacion';
  const panel = porId('inPanelHoja');
  panel.hidden = pestana === 'ocupacion';
  if (!panel.hidden) panel.setAttribute('aria-labelledby', botones.get(pestana)!.id);
  if (foco) botones.get(pestana)!.focus();
  history.replaceState(history.state, '', pestana === 'ocupacion' ? location.pathname : `#${enlace(pestana)}`);
  pintarPestana(true);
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

/** Lo elegido en los segmentadores de cada hoja (hoja → campo → claves de los ítems; vacío = todos) y lo que tocó el usuario. */
const elegidosHoja = new Map<string, Record<string, string[]>>();
const tocadosHoja = new Map<string, Set<string>>();
const multisHoja = new Map<string, { campo: string; llenar: Multi['llenar'] }[]>();
/** Los datos de una hoja: el inventario o el de las plantas, con sus filas por día, sus días y los ítems de cada campo. */
interface Fuente { filas: readonly FilaInventario[]; porFecha: Map<number, FilaInventario[]>; dias: number[]; items: Map<string, Dato[]> }
function crearFuente(lista: readonly FilaInventario[]): Fuente {
  const porFecha = new Map<number, FilaInventario[]>();
  for (const f of lista) { let l = porFecha.get(f.fecha); if (!l) { l = []; porFecha.set(f.fecha, l); } l.push(f); }
  return { filas: lista, porFecha, dias: [...porFecha.keys()].sort((a, b) => a - b), items: new Map() };
}
let fuenteInventario = crearFuente([]);
let fuentePlantas = crearFuente([]);
const fuenteDe = (hoja: HojaInventario) => (hoja.datos === 'plantas' ? fuentePlantas : fuenteInventario);
function itemsDe(fuente: Fuente, campo: string): Dato[] {
  let l = fuente.items.get(campo);
  if (!l) {
    const m = new Map<string, Dato>();
    for (const f of fuente.filas) { const d = dimension(f, campo); m.set(claveItem(d), d); }
    l = [...m.values()].sort(compararItems);
    fuente.items.set(campo, l);
  }
  return l;
}
const nombreDeMes = (dia: number) => MESES[Number(isoDeDia(dia).slice(5, 7)) - 1];
/**
 * Lo elegido al abrir: lo que tiene el Excel, con las últimas fechas o meses del inventario que hay (también en la hoja
 * Plantas, que en el Excel se pone en la misma fecha del reporte).
 */
function inicialDe(s: SegmentadorHoja): string[] {
  const dias = opciones?.dias ?? [];
  const i = s.inicial;
  if (!i) return [];
  if ('ultimas' in i) return dias.slice(-i.ultimas).map(String);
  if ('ultimosMeses' in i) return [...new Set(dias.map(nombreDeMes))].slice(-i.ultimosMeses);
  if ('mesActual' in i) {
    const mes = dias.length ? isoDeDia(dias[dias.length - 1]).slice(0, 7) : '';
    return dias.filter(d => isoDeDia(d).slice(0, 7) === mes).map(String);
  }
  return i.items.map(claveItem);
}
function elegidosDe(hoja: HojaInventario): Record<string, string[]> {
  let e = elegidosHoja.get(hoja.nombre);
  if (!e) { e = {}; elegidosHoja.set(hoja.nombre, e); }
  const tocados = tocadosHoja.get(hoja.nombre) ?? new Set<string>();
  for (const s of hoja.segmentadores) if (!tocados.has(s.campo) || !e[s.campo]) e[s.campo] = inicialDe(s);
  return e;
}
/** Fechas que deja ver lo elegido en Mes y Semana de la hoja. */
function fechasDeHoja(hoja: HojaInventario, e: Record<string, string[]>): number[] {
  return fuenteDe(hoja).dias.filter(d => (!e.Mes?.length || e.Mes.includes(nombreDeMes(d))) && (!e.Semana?.length || e.Semana.includes(String(semanaDeDia(d)))));
}
function cambiarSegmentador(hoja: HojaInventario, campo: string, lista: string[]) {
  const e = elegidosDe(hoja);
  e[campo] = lista;
  const tocados = tocadosHoja.get(hoja.nombre) ?? new Set<string>();
  tocados.add(campo);
  tocadosHoja.set(hoja.nombre, tocados);
  // Al cambiar el mes o la semana, la fecha elegida que queda por fuera pasa a la última que queda.
  if ((campo === 'Mes' || campo === 'Semana') && e.Fecha?.length) {
    const quedan = fechasDeHoja(hoja, e).map(String);
    const dentro = e.Fecha.filter(d => quedan.includes(d));
    const ultima = quedan.at(-1);
    e.Fecha = dentro.length ? dentro : ultima ? [ultima] : [];
    tocados.add('Fecha');
  }
  pintarHoja(true);
}
const textoItem = (d: Dato, campo: string) => (d === '' ? '(en blanco)' : typeof d === 'number' && normal(campo) === 'fecha' ? fecha(d) : normal(campo) === 'mes' ? String(d).replace(/^./, c => c.toUpperCase()) : String(d));

/** Los segmentadores de la hoja (como en el Excel), como listas con casillas. */
function segmentadoresHoja(hoja: HojaInventario, e: Record<string, string[]>) {
  const caja = porId('inHojaFiltros');
  caja.hidden = !hoja.segmentadores.length;
  let multis = multisHoja.get(hoja.nombre);
  if (!multis || caja.dataset.hoja !== hoja.nombre) {
    caja.replaceChildren();
    caja.dataset.hoja = hoja.nombre;
    multis = hoja.segmentadores.map((s, i) => {
      const id = `inSeg${i}`;
      const raiz = crear('div', 't1-campo t1-multi');
      raiz.id = id;
      const etiqueta = crear('span', 't1-etiqueta', s.campo);
      etiqueta.id = `${id}Et`;
      raiz.append(etiqueta);
      caja.append(raiz);
      const m = crearMultiHoja(id, etiqueta.id, 'Todos', lista => cambiarSegmentador(hoja, s.campo, lista));
      return { campo: s.campo, llenar: m.llenar };
    });
    multisHoja.set(hoja.nombre, multis);
  }
  const fuente = fuenteDe(hoja);
  for (const m of multis) {
    const items: Dato[] = m.campo === 'Fecha' ? [...fechasDeHoja(hoja, e)].reverse() : m.campo === 'Mes' ? [...new Set(fuente.dias.map(nombreDeMes))] : itemsDe(fuente, m.campo);
    m.llenar(items.map(d => ({ valor: claveItem(d), texto: textoItem(d, m.campo) })), e[m.campo] ?? [], 'Todos');
  }
}
function pintarHoja(animar = false) {
  const hoja = HOJAS.find(h => h.nombre === pestana);
  if (!hoja || !filas) return;
  const fuente = fuenteDe(hoja);
  porId('inHojaT').textContent = hoja.nombre;
  porId('inHojaS').textContent = hoja.descripcion;
  const nota = porId('inHojaNota');
  const sinPlantas = hoja.datos === 'plantas' && !fuente.filas.length;
  nota.hidden = !hoja.faltan?.length && !sinPlantas;
  nota.textContent = sinPlantas ? 'Aún no hay datos de las plantas: vuelve a subir el Excel «Inventario Regional Norte» en Carga de datos (trae la hoja Plantas).'
    : hoja.faltan?.length ? `En el Excel esta hoja también tiene ${hoja.faltan.join('; ')}: esa tabla no está en la app.` : '';
  const e = elegidosDe(hoja);
  segmentadoresHoja(hoja, e);
  const q = porId<HTMLInputElement>('inHojaBuscar').value.trim().toLowerCase();
  const buscar = (l: readonly FilaInventario[]) => (q ? l.filter(f => `${f.codigo} ${f.descripcion} ${f.cd} ${f.centro}`.toLowerCase().includes(q)) : l);
  // Lo que buscan las columnas de fórmula de al lado (como los BUSCARV del Excel): otra tabla del libro, con lo elegido
  // en su hoja, y los tránsitos por llave del archivo de tránsitos que trae el reporte.
  const busquedas = new Map<string, Map<string, number>>();
  const buscarEnOtra = (b: { hoja: string; tabla: string; valor: string; llave: string }, clave: string) => {
    const k = `${b.hoja}|${b.tabla}|${b.valor}|${b.llave}`;
    let m = busquedas.get(k);
    if (!m) { m = mapaDeTabla(b); busquedas.set(k, m); }
    return m.get(clave) ?? null;
  };
  // Bloqueados: las tablas en dos columnas parejas que se llenan de arriba abajo (sin huecos).
  porId('inHojaTablas').classList.toggle('in-varias', !!hoja.enColumnas);
  porId('inHojaTablas').replaceChildren(...hoja.tablas.map(t => {
    const filtrosTabla = filtrosDeTabla(hoja, t);
    const base = filasDeTabla(hoja, filtrosTabla);
    const transitos = new Map<string, number>();
    for (const f of base) if (f.transitosLlave !== null && !transitos.has(`${f.centro}${f.codigo}`)) transitos.set(`${f.centro}${f.codigo}`, f.transitosLlave);
    return tablaDinamica(t, buscar(base), filtrosTabla, {
      buscar: buscarEnOtra,
      // La llave que no está en el archivo de tránsitos da 0; sin datos de tránsitos ese día, la columna queda vacía.
      transitos: llave => (transitos.size ? transitos.get(llave) ?? 0 : null),
      // Nativa (una columna por fecha): se corre con la barra de abajo, sin flechas.
      barra: hoja.nombre === 'Nativa',
    });
  }), ...(hoja.fijas ?? []).map(tablaFija));
  if (animar) entradaTablas([...porId('inHojaTablas').children] as HTMLElement[]);
  else detenerEntrada();
}
/** Los segmentadores conectados a la tabla con lo elegido en su hoja (en el Excel no todos llegan a todas las tablas). */
function filtrosDeTabla(hoja: HojaInventario, t: TablaHoja): Record<string, readonly Dato[]> {
  const e = elegidosDe(hoja);
  const r: Record<string, readonly Dato[]> = {};
  for (const s of hoja.segmentadores) if ((!s.tablas || s.tablas.includes(t.nombre)) && e[s.campo]?.length) r[s.campo] = e[s.campo];
  return r;
}
/** Filas de los datos de la hoja; con fecha elegida, solo las de esos días. */
const filasDeTabla = (hoja: HojaInventario, filtros: Record<string, readonly Dato[]>) => {
  const fuente = fuenteDe(hoja);
  return filtros.Fecha ? filtros.Fecha.flatMap(d => fuente.porFecha.get(Number(d)) ?? []) : fuente.filas;
};
/** Una tabla de otra hoja (con lo elegido en esa hoja) como BUSCARV: etiqueta de la llave → su valor (la primera fila). */
function mapaDeTabla(b: { hoja: string; tabla: string; valor: string; llave: string }): Map<string, number> {
  const m = new Map<string, number>();
  const otra = HOJAS.find(h => h.nombre === b.hoja), t = otra?.tablas.find(x => x.nombre === b.tabla);
  if (!otra || !t) return m;
  const filtros = filtrosDeTabla(otra, t);
  const v = vistaTabla(t, calcularPivote(filasDeTabla(otra, filtros), configTabla(t, filtros)));
  const k = t.filas.indexOf(b.llave), c = v.valores.find(x => x.tituloValor === b.valor);
  if (k < 0 || !c) return m;
  let ultima = '';
  for (const f of v.filas) {
    if (f.tipo !== 'hoja') continue;
    const etiqueta = (f.etiquetas[k] ?? '').trim() || ultima;
    ultima = etiqueta;
    const x = f.celdas[c.indice];
    if (etiqueta && !m.has(etiqueta) && typeof x === 'number') m.set(etiqueta, x);
  }
  return m;
}
let esperaHoja = 0;
porId('inHojaBuscar').addEventListener('input', () => { clearTimeout(esperaHoja); esperaHoja = window.setTimeout(() => pintarHoja(), 200); });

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
porId('inLimpiar').addEventListener('click', () => {
  filtro.mes = ''; filtro.semana = 0; filtro.gerencias = []; filtro.cds = []; filtro.canales = []; filtro.categorias = [];
  if (opciones?.dias.length) filtro.dia = opciones.dias[opciones.dias.length - 1];
  diaPorDefecto = true;
  anuncio.textContent = 'Se quitaron los filtros.';
  pintarFiltros(); recalcular();
});

// ---------- Lo que pidió Walle al abrir («abre inventario de Corozal», «abre la pestaña Seg Día de Corozal») ----------

function aplicarPedido(p: PedidoSora) {
  if (!opciones) return;
  // Sin pestaña pedida, se queda en la que estaba (la de la dirección).
  if (p.pestana) pestana = HOJAS.find(h => comparable(h.nombre) === comparable(p.pestana!))?.nombre ?? 'ocupacion';
  const hoja = HOJAS.find(h => h.nombre === pestana);
  const todos = [...opciones.cds, ...opciones.plantas];
  filtro.cds = elegirPedidos(p.valores.cd, todos);
  filtro.gerencias = elegirPedidos(p.valores.gerencia, [...new Set(todos.map(cd => GERENCIA_DE_CD[cd]).filter(Boolean))]);
  filtro.canales = elegirPedidos(p.valores.canal, opciones.canales);
  filtro.categorias = elegirPedidos(p.valores.categoria, opciones.categorias);
  // Un día: ese (o el último con datos antes). Un rango: su último día con datos, y si es de un solo mes, ese mes.
  const rango = rangoPedido(p, opciones.dias[0] ?? null, opciones.dias.at(-1) ?? null);
  const dia = rango ? (opciones.dias.filter(d => d >= rango.desde && d <= rango.hasta).at(-1) ?? opciones.dias.filter(d => d <= rango.hasta).at(-1)) : undefined;
  if (rango && dia !== undefined) {
    filtro.semana = 0;
    filtro.mes = rango.desde !== rango.hasta && mesDeDia(rango.desde) === mesDeDia(rango.hasta) ? mesDeDia(dia) : '';
    filtro.dia = dia;
    diaPorDefecto = false;
  }
  // En una hoja, lo mismo en sus segmentadores (los que tenga).
  if (!hoja) return;
  const e = elegidosDe(hoja);
  const tocados = tocadosHoja.get(hoja.nombre) ?? new Set<string>();
  const fuente = fuenteDe(hoja);
  const poner = (campo: string, lista: string[]) => {
    if (!lista.length || !hoja.segmentadores.some(s => s.campo === campo)) return;
    e[campo] = lista;
    tocados.add(campo);
  };
  const items = (campo: string) => itemsDe(fuente, campo).map(claveItem);
  poner('CD', elegirPedidos(p.valores.cd, items('CD')));
  poner('Gerencia', elegirPedidos(p.valores.gerencia, items('Gerencia')));
  poner('Canal', elegirPedidos(p.valores.canal, items('Canal')));
  poner('Categorías', elegirPedidos(p.valores.categoria, items('Categorías')));
  if (rango) {
    const dias = fuente.dias.filter(d => d >= rango.desde && d <= rango.hasta);
    if (dias.length && hoja.segmentadores.some(s => s.campo === 'Fecha')) {
      for (const campo of ['Mes', 'Semana']) if (hoja.segmentadores.some(s => s.campo === campo)) { e[campo] = []; tocados.add(campo); }
      poner('Fecha', dias.map(String));
    }
  }
  tocadosHoja.set(hoja.nombre, tocados);
}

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
      const estados = await consultarEstados();
      carga = estados.inventario;
      firmaCargas = firmaDe(estados);
      porId('inHeroDatos').textContent = textoCarga(carga);
      if (!carga) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay datos: súbelos en Carga de datos.';
        return;
      }
      resumenTexto.textContent = `Cargando ${plural(carga.filas, 'registro', 'registros')} de inventario…`;
      // El inventario, el de las plantas (archivo 2.1. Plantas) y lo de los archivos que se guardan como foto
      // (Capacidades País, Inventario Fiscal, Preventa y 4. Tránsitos), que se pone en las filas desde el día de cada foto.
      const [inventario, plantas, complementos] = await Promise.all([
        pedirDatos(carga), estados.plantas ? pedirPlantas(estados.plantas).catch(() => null) : null, pedirComplementos(estados),
        traerCambiosPiso().catch((error: unknown) => avisoPiso(`${error instanceof TypeError ? SIN_CONEXION : (error as Error).message} La segunda tabla se ve sin lo escrito en la app.`)),
      ]);
      filas = aplicarComplementos(filasInventario(inventario), complementos);
      fuenteInventario = crearFuente(filas);
      fuentePlantas = crearFuente(plantas ? filasInventario(plantas) : []);
      opciones = opcionesInventario(filas);
      const pedido = tomarPedidoSora();
      if (pedido) aplicarPedido(pedido);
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

/** Qué hay guardado de cada archivo (si cambia, alguien subió algo). */
let firmaCargas = '';
const firmaDe = (e: Awaited<ReturnType<typeof consultarEstados>>) => JSON.stringify([e.inventario, e.plantas, e.complementos].map(x => JSON.stringify(x)));

/** Si alguien sube datos mientras la página está abierta, se cargan sin recargar. */
async function revisarCargasNuevas() {
  if (cargando || document.hidden) return;
  try {
    const estados = await consultarEstados();
    if (firmaDe(estados) !== firmaCargas && !cargando) await cargar();
    else await refrescarCambiosPiso();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCargasNuevas(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCargasNuevas(); });

void cargar();

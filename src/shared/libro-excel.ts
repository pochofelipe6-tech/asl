// El libro «4. Tránsitos Regional Norte» de la jefa (o cualquier .xlsx) como plantilla, para dibujar cada hoja en la app
// igual que en el Excel: las celdas (valor y estilo: relleno, letra, bordes, alineación y formato de número), los anchos
// de columna, el alto de las filas, las celdas combinadas, las filas fijas, el zoom, los formatos condicionales, las
// tablas dinámicas (su definición: campos de fila y de columna, valores, filtros, orden, subtotales) y las
// segmentaciones (los cuadros de filtro, con su lugar y lo elegido). Las tablas dinámicas se recalculan con los viajes de
// cada día (libro-tablas.ts); el resto de la hoja se ve tal cual y se puede editar.
import { entradasZip, textoEntrada } from './zip.ts';
import type { EntradaZip } from './zip.ts';
import { LectorHoja, columnaDeRef, textosCompartidos } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';

export interface Borde { estilo: string; color: string }
export interface EstiloLibro {
  fondo?: string; texto?: string; negrita?: boolean; cursiva?: boolean; subrayado?: boolean; tachado?: boolean;
  /** Tamaño de la letra en puntos y su nombre (Calibri…). */
  tamano?: number; fuente?: string;
  alinear?: 'izquierda' | 'centro' | 'derecha'; vertical?: 'arriba' | 'centro' | 'abajo'; ajustar?: boolean; sangria?: number;
  /** Código de formato de número («#,##0», «dd/mm/yyyy»…); sin él, General. */
  formato?: string;
  arriba?: Borde; abajo?: Borde; izquierda?: Borde; derecha?: Borde;
}
export type ValorLibro = string | number | null;
/** Una fila con datos: número de fila (desde 0), valores y estilos por columna (índice en PlantillaLibro.estilos). */
export type FilaLibro = [fila: number, valores: ValorLibro[], estilos: number[]];
export interface Rango { f1: number; c1: number; f2: number; c2: number }
export interface FormatoCondicional {
  rangos: Rango[];
  /** equal, notEqual, between, notBetween, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual. */
  operador: string;
  /** Las fórmulas tal cual: una cifra, un texto entre comillas o una celda ($A$1). */
  formulas: string[];
  estilo: EstiloLibro;
  parar: boolean;
}
/**
 * Un filtro de segmentación (la caché que comparten los cuadros con el mismo filtro): el campo, lo elegido y las tablas
 * dinámicas que filtra («Hoja!Tabla»), que pueden estar en otras hojas.
 */
export interface FiltroLibro { nombre: string; campo: string; tablas: string[]; elementos: { nombre: string; elegido: boolean; conDatos: boolean }[] }
export interface Segmentacion {
  nombre: string; titulo: string;
  /** El filtro (FiltroLibro.nombre) y su campo (el nombre de la columna de DATA). */
  filtro: string; campo: string;
  columnas: number;
  /** Alto de cada botón (px) y caja en la hoja (px, al 100 %). */
  altoBoton: number;
  x: number; y: number; ancho: number; alto: number;
  estilo: string;
}
export interface TablaDinamica {
  nombre: string;
  /** De dónde salen sus datos: la hoja (o el nombre del rango) de su caché, y el rango («A1:AR500», «K:P»). */
  origen: string; rangoOrigen: string;
  /** Estilo de cada parte de la tabla (tipo de fila → estilo por columna), como se ve en Excel. */
  roles?: Record<string, EstiloLibro[]>;
  /** Si la app la recalcula (sus datos salen de DATA o de una hoja que la app arma, o se comprobó que da lo del archivo). */
  recalcular?: boolean;
  /** Esquina de la tabla (sin los filtros de página), desde 0, y su tamaño en el archivo. */
  fila: number; col: number; filas: number; cols: number;
  /** Filtros de página (arriba de la tabla): campo y elemento elegido (null = todos o varios). */
  filtros: { campo: string; elemento: string | null }[];
  camposFila: string[];
  /** Campos de columna; «Σ» es la fila de los valores cuando hay varios. */
  camposColumna: string[];
  valores: { nombre: string; campo: string; funcion: string }[];
  /** Elementos ocultos por campo (filtros manuales y segmentaciones). */
  ocultos: Record<string, string[]>;
  /** Orden de cada campo: ascendente o descendente, por el rótulo o por el valor. */
  orden: Record<string, { sentido: 'ascending' | 'descending'; porValor: boolean }>;
  /** Campos con subtotal. */
  subtotales: string[];
  /** Los elementos de cada campo en el orden de la tabla (para los campos sin orden y los empates). */
  elementos: Record<string, string[]>;
  /** Títulos propios de los campos (p. ej. «Fecha Fact» para Fecha). */
  titulos: Record<string, string>;
  /** Campos que repiten su rótulo en cada fila («Repetir etiquetas de elementos»). */
  repetir: string[];
  totalFilas: boolean; totalColumnas: boolean;
  tituloValores: string; tituloTotal: string | null;
  estilo: string;
}
export interface HojaLibro {
  nombre: string; oculta: boolean; zoom: number; cuadricula: boolean;
  /** Ancho de cada columna en px (al 100 %); las que no están, anchoBase. */
  anchos: Record<number, number>; anchoBase: number;
  altos: Record<number, number>; altoBase: number;
  columnasOcultas: number[]; filasOcultas: number[];
  filasFijas: number; columnasFijas: number;
  combinadas: Rango[];
  filas: FilaLibro[];
  /** Fórmulas que cambian con el día (HOY(), una celda más una cifra, SUMA): «fila,col» → fórmula. */
  formulas: Record<string, string>;
  /** Celdas con BUSCARV de una celda de su misma fila («fila,col» → la búsqueda), para moverlas con su rótulo. */
  buscarv?: Record<string, Buscarv>;
  tablas: TablaDinamica[];
  segmentaciones: Segmentacion[];
  condicionales: FormatoCondicional[];
  ultimaFila: number; ultimaColumna: number;
}
/** =SI.ERROR(BUSCARV(celda de la fila; rango; columna; 0); siError) o sin SI.ERROR. */
export interface Buscarv {
  /** Columna de la celda que se busca (en la misma fila). */
  ref: number;
  /** El rango si es de la misma hoja («AK:AN»); null si es de otra hoja u otro archivo. */
  rango: string | null;
  col: number;
  /** Lo que da si no encuentra (con SI.ERROR); sin SI.ERROR, #N/D. */
  siError: ValorLibro;
  /** =ENTERO(celda de la fila): no busca, toma la parte entera de esa celda. */
  entero?: boolean;
}
export interface PlantillaLibro { version: 1; archivo: string; estilos: EstiloLibro[]; hojas: HojaLibro[]; filtros: FiltroLibro[] }

// ---------- XML ----------

const ENTIDADES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
export const xmlTexto = (s: string) => s.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (m, e: string) => e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1))) : ENTIDADES[e] ?? m);
const attr = (s: string, nombre: string) => { const m = new RegExp(`(?:^|\\s)${nombre}="([^"]*)"`).exec(s); return m ? xmlTexto(m[1]) : undefined; };
const bloques = (xml: string, etiqueta: string) => [...xml.matchAll(new RegExp(`<${etiqueta}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${etiqueta}>)`, 'g'))].map(m => ({ attrs: m[1], cuerpo: m[2] ?? '' }));
const uno = (xml: string, etiqueta: string) => bloques(xml, etiqueta)[0];

export function rangoDeRef(ref: string): Rango {
  const [a, b = a] = ref.replace(/\$/g, '').split(':');
  const f = (x: string) => Number(/\d+/.exec(x)?.[0] ?? 1) - 1;
  return { f1: f(a), c1: columnaDeRef(a), f2: f(b), c2: columnaDeRef(b) };
}

// ---------- Colores (tema, indexados, tinte) ----------

const INDEXADOS = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

function temaColores(xml: string): string[] {
  const esquema = /<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/.exec(xml)?.[1] ?? '';
  const color = (n: string) => { const b = new RegExp(`<a:${n}>([\\s\\S]*?)</a:${n}>`).exec(esquema)?.[1] ?? ''; return (/srgbClr val="([0-9A-Fa-f]{6})"/.exec(b)?.[1] ?? /lastClr="([0-9A-Fa-f]{6})"/.exec(b)?.[1] ?? '000000').toUpperCase(); };
  // Orden de los índices de tema en las celdas: fondo 1, texto 1, fondo 2, texto 2, énfasis 1-6, hipervínculos.
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(color);
}
function conTinte(hex: string, tinte: number): string {
  if (!tinte) return hex;
  const [r, g, b] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0, l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tinte < 0 ? l * (1 + tinte) : l * (1 - tinte) + tinte;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const canal = (t: number) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  const [R, G, B] = s === 0 ? [l, l, l] : [canal(h + 1 / 3), canal(h), canal(h - 1 / 3)];
  return [R, G, B].map(x => Math.round(Math.min(1, Math.max(0, x)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
function leerColor(atributos: string | undefined, tema: readonly string[]): string | undefined {
  if (!atributos) return undefined;
  const rgb = attr(atributos, 'rgb'), t = attr(atributos, 'theme'), ind = attr(atributos, 'indexed'), tinte = Number(attr(atributos, 'tint') ?? 0);
  let hex: string | undefined;
  if (rgb) hex = rgb.slice(-6).toUpperCase();
  else if (t !== undefined) hex = tema[Number(t)];
  else if (ind !== undefined) hex = Number(ind) === 64 ? '000000' : Number(ind) === 65 ? 'FFFFFF' : INDEXADOS[Number(ind)];
  return hex ? `#${conTinte(hex, tinte)}` : undefined;
}

// ---------- Estilos (xl/styles.xml) ----------

const FORMATOS_FABRICA: Readonly<Record<number, string>> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 14: 'dd/mm/yyyy',
  15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'dd/mm/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 49: '@',
};
interface Fuente { negrita?: boolean; cursiva?: boolean; subrayado?: boolean; tachado?: boolean; tamano?: number; fuente?: string; texto?: string }
function leerFuente(cuerpo: string, tema: readonly string[]): Fuente {
  const f: Fuente = {};
  if (/<b\/>|<b val="(1|true)"\/>/.test(cuerpo)) f.negrita = true;
  if (/<i\/>|<i val="(1|true)"\/>/.test(cuerpo)) f.cursiva = true;
  if (/<u\b(?![^>]*val="none")[^>]*\/>/.test(cuerpo)) f.subrayado = true;
  if (/<strike\/>|<strike val="(1|true)"\/>/.test(cuerpo)) f.tachado = true;
  const sz = /<sz val="([\d.]+)"/.exec(cuerpo)?.[1]; if (sz) f.tamano = Number(sz);
  const nombre = /<name val="([^"]+)"/.exec(cuerpo)?.[1]; if (nombre) f.fuente = xmlTexto(nombre);
  const color = leerColor(/<color\b([^>]*)\/>/.exec(cuerpo)?.[1], tema); if (color) f.texto = color;
  return f;
}
function leerBordes(cuerpo: string, tema: readonly string[]): Pick<EstiloLibro, 'arriba' | 'abajo' | 'izquierda' | 'derecha'> {
  const r: Pick<EstiloLibro, 'arriba' | 'abajo' | 'izquierda' | 'derecha'> = {};
  for (const [tag, k] of [['left', 'izquierda'], ['right', 'derecha'], ['top', 'arriba'], ['bottom', 'abajo']] as const) {
    const b = uno(cuerpo, tag);
    const estilo = b && attr(b.attrs, 'style');
    if (b && estilo && estilo !== 'none') r[k] = { estilo, color: leerColor(/<color\b([^>]*)\/>/.exec(b.cuerpo)?.[1], tema) ?? '#000000' };
  }
  return r;
}
const ALINEAR: Record<string, EstiloLibro['alinear']> = { left: 'izquierda', center: 'centro', centerContinuous: 'centro', right: 'derecha' };
const VERTICAL: Record<string, EstiloLibro['vertical']> = { top: 'arriba', center: 'centro', bottom: 'abajo' };

interface Estilos { celdas: EstiloLibro[]; dxf: EstiloLibro[] }
export function leerEstilos(xml: string, tema: readonly string[]): Estilos {
  const formatos = new Map<number, string>(Object.entries(FORMATOS_FABRICA).map(([k, v]) => [Number(k), v]));
  for (const n of bloques(/<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/.exec(xml)?.[1] ?? '', 'numFmt')) formatos.set(Number(attr(n.attrs, 'numFmtId')), attr(n.attrs, 'formatCode') ?? 'General');
  const fuentes = bloques(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] ?? '', 'font').map(f => leerFuente(f.cuerpo, tema));
  const rellenos = bloques(/<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? '', 'fill').map(f => {
    const p = uno(f.cuerpo, 'patternFill');
    if (!p || !/patternType="solid"/.test(p.attrs)) return undefined;
    return leerColor(/<fgColor\b([^>]*)\/>/.exec(p.cuerpo)?.[1], tema);
  });
  const bordes = bloques(/<borders\b[^>]*>([\s\S]*?)<\/borders>/.exec(xml)?.[1] ?? '', 'border').map(b => leerBordes(b.cuerpo, tema));
  const celdas = bloques(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '', 'xf').map(x => {
    const e: EstiloLibro = { ...fuentes[Number(attr(x.attrs, 'fontId') ?? 0)] };
    const fondo = rellenos[Number(attr(x.attrs, 'fillId') ?? 0)]; if (fondo) e.fondo = fondo;
    Object.assign(e, bordes[Number(attr(x.attrs, 'borderId') ?? 0)]);
    const formato = formatos.get(Number(attr(x.attrs, 'numFmtId') ?? 0)) ?? 'General'; if (formato !== 'General') e.formato = formato;
    const a = uno(x.cuerpo, 'alignment');
    if (a) {
      const h = attr(a.attrs, 'horizontal'), v = attr(a.attrs, 'vertical');
      if (h && ALINEAR[h]) e.alinear = ALINEAR[h];
      if (v && VERTICAL[v]) e.vertical = VERTICAL[v];
      if (attr(a.attrs, 'wrapText') === '1') e.ajustar = true;
      const s = Number(attr(a.attrs, 'indent') ?? 0); if (s) e.sangria = s;
    }
    return e;
  });
  const dxf = bloques(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(xml)?.[1] ?? '', 'dxf').map(d => {
    const e: EstiloLibro = {};
    const f = uno(d.cuerpo, 'font'); if (f) Object.assign(e, leerFuente(f.cuerpo, tema));
    const fill = uno(d.cuerpo, 'fill');
    const color = fill && (leerColor(/<bgColor\b([^>]*)\/>/.exec(fill.cuerpo)?.[1], tema) ?? leerColor(/<fgColor\b([^>]*)\/>/.exec(fill.cuerpo)?.[1], tema));
    if (color) e.fondo = color;
    const n = uno(d.cuerpo, 'numFmt'); if (n) e.formato = attr(n.attrs, 'formatCode');
    const b = uno(d.cuerpo, 'border'); if (b) Object.assign(e, leerBordes(b.cuerpo, tema));
    return e;
  });
  return { celdas, dxf };
}

// ---------- Ancho y alto (px al 100 %) ----------

/** Ancho de Excel (caracteres de Calibri 11) a píxeles, como lo calcula Excel. */
export const pxDeAncho = (ancho: number) => Math.trunc(((256 * ancho + Math.trunc(128 / 7)) / 256) * 7);
/** Alto en puntos a píxeles. */
export const pxDeAlto = (puntos: number) => Math.round(puntos * 4 / 3);
const EMU_PX = 9525;

// ---------- Partes del libro ----------

function resolver(base: string, rel: string): string {
  if (rel.startsWith('/')) return rel.slice(1);
  const p = base.split('/').slice(0, -1);
  for (const s of rel.split('/')) { if (s === '..') p.pop(); else if (s !== '.') p.push(s); }
  return p.join('/');
}
async function relaciones(archivo: Blob, partes: Map<string, EntradaZip>, parte: string): Promise<{ tipo: string; destino: string; id: string }[]> {
  const ruta = parte.replace(/([^/]+)$/, '_rels/$1.rels');
  const e = partes.get(ruta);
  if (!e) return [];
  return [...(await textoEntrada(archivo, e)).matchAll(/<Relationship\b([^>]*)\/?>/g)].map(m => ({ tipo: (attr(m[1], 'Type') ?? '').split('/').pop() ?? '', destino: resolver(parte, attr(m[1], 'Target') ?? ''), id: attr(m[1], 'Id') ?? '' }));
}

/** Los elementos de cada campo de una caché de tabla dinámica (para pasar de índice a nombre). */
interface Cache { campos: string[]; elementos: string[][]; idExtendido: string | null; origen: string; rangoOrigen: string }
const fechaSerial = (iso: string) => { const [a, m, d] = iso.slice(0, 10).split('-').map(Number); return Math.round((Date.UTC(a, m - 1, d) - Date.UTC(1899, 11, 30)) / 86_400_000); };
/** Texto con que se comparan los elementos (el de la caché y el de los datos de la app). */
export function claveElemento(v: unknown): string {
  if (v === null || v === undefined || v === '') return '(en blanco)';
  if (typeof v === 'number') return String(Math.round(v * 1e9) / 1e9);
  if (typeof v === 'boolean') return v ? 'VERDADERO' : 'FALSO';
  return String(v).trim();
}
function leerCache(xml: string): Cache {
  const campos: string[] = [], elementos: string[][] = [];
  for (const c of bloques(xml, 'cacheField')) {
    campos.push(attr(c.attrs, 'name') ?? '');
    const sh = /<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(c.cuerpo)?.[1] ?? '';
    elementos.push([...sh.matchAll(/<(s|n|d|b|e|m)\b([^>]*?)\/>/g)].map(m => {
      const v = attr(m[2], 'v');
      if (m[1] === 'm') return '(en blanco)';
      if (m[1] === 'n') return claveElemento(Number(v));
      if (m[1] === 'd') return claveElemento(fechaSerial(v ?? ''));
      if (m[1] === 'b') return v === '1' ? 'VERDADERO' : 'FALSO';
      if (m[1] === 'e') return v === '#N/A' ? '#N/D' : v ?? '#N/D';
      return claveElemento(v);
    }));
  }
  const fuente = uno(xml, 'worksheetSource')?.attrs ?? '';
  return { campos, elementos, idExtendido: /pivotCacheId="(\d+)"/.exec(xml)?.[1] ?? null, origen: attr(fuente, 'sheet') ?? attr(fuente, 'name') ?? '', rangoOrigen: attr(fuente, 'ref') ?? '' };
}

function leerTabla(xml: string, cache: Cache): TablaDinamica {
  const loc = uno(xml, 'location')!.attrs;
  const r = rangoDeRef(attr(loc, 'ref')!);
  const campos = bloques(/<pivotFields\b[^>]*>([\s\S]*?)<\/pivotFields>/.exec(xml)?.[1] ?? '', 'pivotField');
  const nombreCampo = (i: number) => (i === -2 ? 'Σ' : cache.campos[i] ?? `Campo ${i}`);
  const lista = (tag: string) => [...(new RegExp(`<${tag}s\\b[^>]*>([\\s\\S]*?)</${tag}s>`).exec(xml)?.[1] ?? '').matchAll(/<field x="(-?\d+)"/g)].map(m => nombreCampo(Number(m[1])));
  const ocultos: Record<string, string[]> = {}, elementos: Record<string, string[]> = {}, orden: TablaDinamica['orden'] = {};
  const subtotales: string[] = [], repetir: string[] = [];
  const titulos: Record<string, string> = {};
  const repetirTodos = /fillDownLabelsDefault="1"/.test(xml);
  campos.forEach((c, i) => {
    const nombre = nombreCampo(i);
    const items = bloques(c.cuerpo, 'item').filter(it => attr(it.attrs, 't') === undefined);
    const nombres = items.map(it => cache.elementos[i]?.[Number(attr(it.attrs, 'x'))] ?? '');
    if (items.length) elementos[nombre] = nombres;
    const h = items.flatMap((it, k) => (attr(it.attrs, 'h') === '1' ? [nombres[k]] : []));
    if (h.length) ocultos[nombre] = h;
    const sentido = attr(c.attrs, 'sortType');
    if (sentido === 'ascending' || sentido === 'descending') orden[nombre] = { sentido, porValor: /<autoSortScope\b/.test(c.cuerpo) };
    if (attr(c.attrs, 'defaultSubtotal') !== '0' && attr(c.attrs, 'axis')) subtotales.push(nombre);
    const titulo = attr(c.attrs, 'name'); if (titulo) titulos[nombre] = titulo;
    const fill = /fillDownLabels="([01])"/.exec(c.cuerpo)?.[1];
    if (fill === '1' || (fill === undefined && repetirTodos)) repetir.push(nombre);
  });
  const filtros = bloques(xml, 'pageField').map(p => {
    const i = Number(attr(p.attrs, 'fld')), item = attr(p.attrs, 'item');
    const c = campos[i];
    const items = c ? bloques(c.cuerpo, 'item').filter(it => attr(it.attrs, 't') === undefined) : [];
    return { campo: nombreCampo(i), elemento: item !== undefined ? cache.elementos[i]?.[Number(attr(items[Number(item)]?.attrs ?? '', 'x'))] ?? null : null };
  });
  const valores = bloques(xml, 'dataField').map(d => ({ nombre: attr(d.attrs, 'name') ?? '', campo: nombreCampo(Number(attr(d.attrs, 'fld'))), funcion: attr(d.attrs, 'subtotal') ?? 'sum' }));
  const definicion = uno(xml, 'pivotTableDefinition')!.attrs;
  return {
    nombre: attr(definicion, 'name') ?? '', origen: cache.origen, rangoOrigen: cache.rangoOrigen, fila: r.f1, col: r.c1, filas: r.f2 - r.f1 + 1, cols: r.c2 - r.c1 + 1,
    filtros, camposFila: lista('rowField'), camposColumna: lista('colField'), valores, ocultos, orden, subtotales, elementos, titulos, repetir,
    totalFilas: attr(definicion, 'rowGrandTotals') !== '0', totalColumnas: attr(definicion, 'colGrandTotals') !== '0',
    tituloValores: attr(definicion, 'dataCaption') ?? 'Valores', tituloTotal: attr(definicion, 'grandTotalCaption') ?? null,
    estilo: attr(uno(xml, 'pivotTableStyleInfo')?.attrs ?? '', 'name') ?? '',
  };
}

/** Posición absoluta (px al 100 %) de cada segmentación del dibujo, por nombre (también las que están en grupos). */
function posicionesSegmentaciones(xml: string): Map<string, { x: number; y: number; ancho: number; alto: number }> {
  const r = new Map<string, { x: number; y: number; ancho: number; alto: number }>();
  const xfrm = (s: string) => {
    const off = /<a:off x="(-?\d+)" y="(-?\d+)"\/>/.exec(s), ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(s);
    const chOff = /<a:chOff x="(-?\d+)" y="(-?\d+)"\/>/.exec(s), chExt = /<a:chExt cx="(\d+)" cy="(\d+)"\/>/.exec(s);
    return off && ext ? { x: +off[1], y: +off[2], cx: +ext[1], cy: +ext[2], chx: chOff ? +chOff[1] : +off[1], chy: chOff ? +chOff[2] : +off[2], chcx: chExt ? +chExt[1] : +ext[1], chcy: chExt ? +chExt[2] : +ext[2] } : null;
  };
  // Recorre grupos anidados con su transformación (de coordenadas del hijo a las de la hoja).
  type T = (x: number, y: number, cx: number, cy: number) => [number, number, number, number];
  const recorrer = (s: string, t: T) => {
    let i = 0;
    for (;;) {
      const g = s.indexOf('<xdr:grpSp>', i), f = s.indexOf('<xdr:graphicFrame', i);
      if (g < 0 && f < 0) break;
      if (g >= 0 && (f < 0 || g < f)) {
        // El grupo termina en su </xdr:grpSp> (contando los anidados).
        let n = 1, k = g + 11;
        while (n > 0) { const a = s.indexOf('<xdr:grpSp>', k), c = s.indexOf('</xdr:grpSp>', k); if (c < 0) { k = s.length; break; } if (a >= 0 && a < c) { n++; k = a + 11; } else { n--; k = c + 12; } }
        const cuerpo = s.slice(g + 11, k - 12);
        const props = /<xdr:grpSpPr>([\s\S]*?)<\/xdr:grpSpPr>/.exec(cuerpo)?.[1] ?? '';
        const x = xfrm(props);
        if (x) {
          const sx = x.chcx ? x.cx / x.chcx : 1, sy = x.chcy ? x.cy / x.chcy : 1;
          const tg: T = (a, b, c, d) => t(x.x + (a - x.chx) * sx, x.y + (b - x.chy) * sy, c * sx, d * sy);
          recorrer(cuerpo.slice(cuerpo.indexOf('</xdr:grpSpPr>') + 14), tg);
        }
        i = k;
      } else {
        const fin = s.indexOf('</xdr:graphicFrame>', f);
        const cuerpo = s.slice(f, fin);
        const nombre = /<sle:slicer[^>]*\bname="([^"]+)"/.exec(cuerpo)?.[1];
        const x = xfrm(/<xdr:xfrm\b[^>]*>([\s\S]*?)<\/xdr:xfrm>/.exec(cuerpo)?.[1] ?? '');
        if (nombre && x) { const [a, b, c, d] = t(x.x, x.y, x.cx, x.cy); r.set(xmlTexto(nombre), { x: a / EMU_PX, y: b / EMU_PX, ancho: c / EMU_PX, alto: d / EMU_PX }); }
        i = fin < 0 ? s.length : fin;
      }
    }
  };
  recorrer(xml, (a, b, c, d) => [a, b, c, d]);
  return r;
}

const BUSCARV = /^(IFERROR\()?VLOOKUP\((\$?)([A-Z]{1,3})\$?(\d+),((?:'[^']+'|[^,()'])+),(\d+),(?:0|FALSE)\)(?:,(.+)\))?$/i;
/** Las celdas con BUSCARV de una celda de su misma fila (también las fórmulas compartidas, corridas a su columna). */
function leerBuscarv(xml: string): Record<string, Buscarv> {
  const r: Record<string, Buscarv> = {};
  const maestras = new Map<string, { col: number; b: Buscarv; fija: boolean }>();
  for (const m of xml.matchAll(/<c r="([A-Z]+)(\d+)"[^>]*>\s*<f\b([^>]*?)(?:\/>|>([^<]*)<\/f>)/g)) {
    const col = columnaDeRef(m[1]), fila = Number(m[2]) - 1, si = attr(m[3], 'si');
    const texto = m[4] !== undefined ? xmlTexto(m[4]).trim().replace(/^[=+]/, '') : '';
    if (texto) {
      const e = /^\+?INT\((\$?)([A-Z]{1,3})\$?(\d+)\)$/i.exec(texto);
      if (e && Number(e[3]) - 1 === fila) {
        const b: Buscarv = { ref: columnaDeRef(e[2]), rango: null, col: 0, siError: 0, entero: true };
        r[`${fila},${col}`] = b;
        if (si !== undefined) maestras.set(si, { col, b, fija: e[1] === '$' });
        continue;
      }
      const x = BUSCARV.exec(texto);
      if (!x || Number(x[4]) - 1 !== fila) continue;
      const rango = x[5].includes('!') ? null : x[5].replace(/\$/g, '');
      const siError = x[1] ? (x[7] === undefined ? 0 : /^-?\d+(\.\d+)?$/.test(x[7]) ? Number(x[7]) : x[7].replace(/^"(.*)"$/, '$1')) : '#N/D';
      const b: Buscarv = { ref: columnaDeRef(x[3]), rango, col: Number(x[6]), siError };
      r[`${fila},${col}`] = b;
      if (si !== undefined) maestras.set(si, { col, b, fija: x[2] === '$' });
    } else if (si !== undefined) {
      const ma = maestras.get(si);
      if (ma) r[`${fila},${col}`] = { ...ma.b, ref: ma.fija ? ma.b.ref : ma.b.ref + col - ma.col };
    }
  }
  return r;
}

const FORMULA_DIA = /^\+?(TODAY\(\)|[A-Z]{1,3}\d+\s*[+-]\s*\d+(\.\d+)?|SUM\([A-Z]{1,3}\d+:[A-Z]{1,3}\d+\))$/i;

/** Lee el libro como plantilla. «hojas»: solo esas (por nombre); sin esto, todas. */
export async function leerPlantillaLibro(archivo: Blob, nombreArchivo: string, hojas?: readonly string[]): Promise<PlantillaLibro> {
  const zip = await entradasZip(archivo);
  const partes = new Map(zip.map(e => [e.nombre, e]));
  const texto = async (n: string) => { const e = partes.get(n); return e ? textoEntrada(archivo, e) : ''; };
  const libro = await texto('xl/workbook.xml');
  if (!libro) throw new Error('El archivo no es un libro de Excel (.xlsx o .xlsm).');
  const rels = await relaciones(archivo, partes, 'xl/workbook.xml');
  const porId = new Map(rels.map(r => [r.id, r]));
  const tema = temaColores(await texto(rels.find(r => r.tipo === 'theme')?.destino ?? 'xl/theme/theme1.xml'));
  const { celdas: estilos, dxf } = leerEstilos(await texto('xl/styles.xml'), tema);
  const compartidos = textosCompartidos(await texto('xl/sharedStrings.xml'));
  // Estilo por defecto (Normal): la letra de la hoja.
  const base = estilos[0] ?? {};

  // Cachés de las tablas dinámicas: por la parte del archivo y por su id extendido (el que usan las segmentaciones).
  const caches = new Map<string, Cache>();
  const cachePorExtendido = new Map<string, Cache>();
  for (const r of rels.filter(x => x.tipo === 'pivotCacheDefinition')) {
    const c = leerCache(await texto(r.destino));
    caches.set(r.destino, c);
    if (c.idExtendido) cachePorExtendido.set(c.idExtendido, c);
  }
  const cacheDeTabla = async (parteTabla: string) => {
    const destino = (await relaciones(archivo, partes, parteTabla)).find(r => r.tipo === 'pivotCacheDefinition')?.destino;
    const c = destino ? caches.get(destino) : undefined;
    return c ?? { campos: [], elementos: [], idExtendido: null, origen: '', rangoOrigen: '' };
  };
  // Las hojas por su id (las segmentaciones nombran sus tablas dinámicas con el id de la hoja).
  const hojaPorId = new Map([...libro.matchAll(/<sheet\b([^>]*?)\/?>/g)].map(m => [attr(m[1], 'sheetId') ?? '', attr(m[1], 'name') ?? '']));
  // Filtros de las segmentaciones (xl/slicerCaches), por nombre, con sus elementos por nombre.
  const filtros = new Map<string, FiltroLibro>();
  for (const r of rels.filter(x => x.tipo === 'slicerCache')) {
    const x = await texto(r.destino);
    const def = uno(x, 'slicerCacheDefinition');
    if (!def) continue;
    const campo = attr(def.attrs, 'sourceName') ?? '';
    const id = /pivotCacheId="(\d+)"/.exec(x)?.[1];
    const cache = (id && cachePorExtendido.get(id)) || [...caches.values()].find(c => c.campos.includes(campo));
    const i = cache ? cache.campos.indexOf(campo) : -1;
    const nombre = attr(def.attrs, 'name') ?? '';
    filtros.set(nombre, {
      nombre, campo,
      tablas: bloques(x, 'pivotTable').map(p => `${hojaPorId.get(attr(p.attrs, 'tabId') ?? '') ?? ''}!${attr(p.attrs, 'name') ?? ''}`),
      elementos: bloques(x, 'i').map(it => ({ nombre: cache && i >= 0 ? cache.elementos[i]?.[Number(attr(it.attrs, 'x'))] ?? '' : '', elegido: attr(it.attrs, 's') === '1', conDatos: attr(it.attrs, 'nd') !== '1' })),
    });
  }

  const resultado: HojaLibro[] = [];
  for (const m of libro.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const nombre = attr(m[1], 'name') ?? '';
    if (hojas && !hojas.includes(nombre)) continue;
    const parte = porId.get(attr(m[1], 'r:id') ?? '')?.destino;
    if (!parte || !partes.has(parte)) continue;
    const xml = await texto(parte);
    const formato = /<sheetFormatPr\b([^>]*)\/?>/.exec(xml)?.[1] ?? '';
    const vista = /<sheetView\b([^>]*?)(?:\/>|>([\s\S]*?)<\/sheetView>)/.exec(xml);
    const panel = vista?.[2] ? /<pane\b([^>]*)\/>/.exec(vista[2])?.[1] ?? '' : '';
    const congelado = /state="frozen"/.test(panel);
    const anchos: Record<number, number> = {}, columnasOcultas: number[] = [];
    const anchoBase = pxDeAncho(Number(attr(formato, 'defaultColWidth') ?? (Number(attr(formato, 'baseColWidth') ?? 8) + 0.7109375)));
    for (const c of bloques(/<cols>([\s\S]*?)<\/cols>/.exec(xml)?.[1] ?? '', 'col')) {
      const min = Number(attr(c.attrs, 'min')) - 1, max = Math.min(Number(attr(c.attrs, 'max')) - 1, 300);
      for (let k = min; k <= max; k++) {
        if (attr(c.attrs, 'hidden') === '1') columnasOcultas.push(k);
        const w = attr(c.attrs, 'width'); if (w) anchos[k] = pxDeAncho(Number(w));
      }
    }
    const altoBase = pxDeAlto(Number(attr(formato, 'defaultRowHeight') ?? 15));
    const altos: Record<number, number> = {}, filasOcultas: number[] = [];
    for (const row of xml.matchAll(/<row\b([^>]*?)\/?>/g)) {
      const f = Number(attr(row[1], 'r')) - 1;
      const ht = attr(row[1], 'ht');
      if (ht && attr(row[1], 'customHeight') === '1') altos[f] = pxDeAlto(Number(ht));
      if (attr(row[1], 'hidden') === '1') filasOcultas.push(f);
    }
    const combinadas = bloques(xml, 'mergeCell').map(c => rangoDeRef(attr(c.attrs, 'ref') ?? 'A1'));
    // Celdas: valores y estilos (las que tienen estilo aunque estén vacías también, por su relleno o bordes).
    const dim = rangoDeRef(attr(uno(xml, 'dimension')?.attrs ?? '', 'ref') ?? 'A1');
    const columnas = Math.min(dim.c2 + 1, 300);
    const filas: FilaLibro[] = [];
    let ultimaFila = 0, ultimaColumna = 0;
    const lector = new LectorHoja(compartidos, (numero: number, v: readonly ValorCelda[], est: readonly number[]) => {
      let ultima = -1;
      for (let k = columnas - 1; k >= 0; k--) if ((v[k] !== null && v[k] !== '') || est[k]) { ultima = k; break; }
      if (ultima < 0 || numero <= 0) return;
      const valores = v.slice(0, ultima + 1).map(x => (typeof x === 'boolean' ? (x ? 'VERDADERO' : 'FALSO') : typeof x === 'number' && !Number.isFinite(x) ? null : x ?? null));
      filas.push([numero - 1, valores, est.slice(0, ultima + 1)]);
      ultimaFila = Math.max(ultimaFila, numero - 1);
      ultimaColumna = Math.max(ultimaColumna, ultima);
    }, columnas, true);
    lector.agregar(xml);
    // Fórmulas que dependen del día (las demás ya traen su valor).
    const formulas: Record<string, string> = {};
    for (const c of xml.matchAll(/<c r="([A-Z]+)(\d+)"[^>]*>\s*<f>([^<]+)<\/f>/g)) {
      const f = xmlTexto(c[3]).trim();
      if (FORMULA_DIA.test(f)) formulas[`${Number(c[2]) - 1},${columnaDeRef(c[1])}`] = f.replace(/^\+/, '');
    }
    const buscarv = nombre === 'DATA' ? undefined : leerBuscarv(xml);
    const condicionales: FormatoCondicional[] = [];
    for (const cf of bloques(xml, 'conditionalFormatting')) {
      const rangos = (attr(cf.attrs, 'sqref') ?? '').split(/\s+/).filter(Boolean).map(rangoDeRef);
      for (const regla of bloques(cf.cuerpo, 'cfRule')) {
        if (attr(regla.attrs, 'type') !== 'cellIs') continue;
        condicionales.push({
          rangos, operador: attr(regla.attrs, 'operator') ?? 'equal',
          formulas: [...regla.cuerpo.matchAll(/<formula>([^<]*)<\/formula>/g)].map(x => xmlTexto(x[1])),
          estilo: dxf[Number(attr(regla.attrs, 'dxfId') ?? -1)] ?? {}, parar: attr(regla.attrs, 'stopIfTrue') === '1',
        });
      }
    }
    // Tablas dinámicas y segmentaciones de la hoja.
    const relHoja = await relaciones(archivo, partes, parte);
    const tablas: TablaDinamica[] = [];
    for (const r of relHoja.filter(x => x.tipo === 'pivotTable')) tablas.push(leerTabla(await texto(r.destino), await cacheDeTabla(r.destino)));
    const segmentaciones: Segmentacion[] = [];
    const dibujo = relHoja.find(x => x.tipo === 'drawing');
    const posiciones = dibujo ? posicionesSegmentaciones(await texto(dibujo.destino)) : new Map();
    for (const r of relHoja.filter(x => x.tipo === 'slicer')) {
      for (const s of bloques(await texto(r.destino), 'slicer')) {
        const nombreSeg = attr(s.attrs, 'name') ?? '';
        const f = filtros.get(attr(s.attrs, 'cache') ?? '');
        const pos = posiciones.get(nombreSeg);
        // Las que no se ven (sin lugar en el dibujo o de tamaño cero) no se dibujan, pero su filtro sigue valiendo.
        if (!f || !pos || pos.ancho < 2 || pos.alto < 2) continue;
        segmentaciones.push({
          nombre: nombreSeg, titulo: attr(s.attrs, 'caption') ?? f.campo, filtro: f.nombre, campo: f.campo,
          columnas: Number(attr(s.attrs, 'columnCount') ?? 1), altoBoton: Number(attr(s.attrs, 'rowHeight') ?? 241300) / EMU_PX,
          ...pos, estilo: attr(s.attrs, 'style') ?? '',
        });
      }
    }
    resultado.push({
      nombre, oculta: /state="(hidden|veryHidden)"/.test(m[1]), zoom: Number(attr(vista?.[1] ?? '', 'zoomScale') ?? 100), cuadricula: attr(vista?.[1] ?? '', 'showGridLines') !== '0',
      anchos, anchoBase, altos, altoBase, columnasOcultas, filasOcultas,
      filasFijas: congelado ? Number(attr(panel, 'ySplit') ?? 0) : 0, columnasFijas: congelado ? Number(attr(panel, 'xSplit') ?? 0) : 0,
      combinadas, filas, formulas, buscarv, tablas, segmentaciones, condicionales, ultimaFila, ultimaColumna,
    });
  }
  if (!resultado.length) throw new Error('El libro no tiene hojas.');
  return { version: 1, archivo: nombreArchivo, estilos: estilos.map(e => ({ ...e, fuente: e.fuente ?? base.fuente, tamano: e.tamano ?? base.tamano })), hojas: resultado, filtros: [...filtros.values()] };
}

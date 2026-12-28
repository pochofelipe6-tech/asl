// Módulo Forecast (Service Level): la réplica del «5. Forecast Diario 2026.xlsx» de la jefa, con sus cuatro hojas.
// - CuboW: lo que exporta del cubo cada semana (Tipo «Pronostico», hl de la semana por CD y SKU).
// - TD Cubo W: la semana elegida del CuboW repartida en 6 días (lunes a sábado, hl/6). Esa lista (F:I) es la que ella
//   pega al final de FRC Día.
// - FRC Día: el forecast diario por CD y SKU. De aquí salen el FRC del 1.1 (BUSCARV por CD&SKU&Fecha) y el FRC Semanal
//   (tabla dinámica por Semana y Llave 3), y del 1.1 pasan al 3.1.
// - Validación diaria (oculta en el Excel): la demanda diaria del cubo.
// Se lee el libro completo (en flujo: FRC Día pesa ~400 MB por dentro) o solo el CuboW / la Validación exportados. Las
// tablas dinámicas se calculan aquí con los mismos campos, filtros y orden del Excel; la página solo las dibuja.
import type { EntradaZip } from './zip.ts';
import { EXCEL_CORTADO, entradasZip, flujoEntrada } from './zip.ts';
import { compartidos, hojasDelLibro } from './inventario-excel.ts';
import { LectorHoja } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';
import { DEMASIADO_PESADO, MAX_SHEETJS, cortadaPorXls, esTextoNoLibro, filasSheetJs, libroSheetJs, mensajeSheetJs, pesoSheetJs } from './hoja-sheetjs.ts';
import { MESES, isoDeDia } from './t1.ts';
import { lunesDe } from './formatos-carga.ts';
import type { ColumnasComplemento } from './formatos-carga.ts';

export type Dato = string | number;
/** El elemento «(en blanco)» de las tablas dinámicas: las filas vacías del rango de la hoja. */
export const BLANCO = '(blanco)';

// ---------- Datos guardados ----------

/** Validación diaria (A:F; G Regional y H Semana son BUSCARV a Base Datos). */
export interface ValidacionForecast {
  /** Textos de Categoria, Tipo y CD (las columnas guardan su posición aquí). */
  textos: string[];
  categoria: number[];
  tipo: number[];
  cd: number[];
  sku: Dato[];
  fecha: number[];
  hl: number[];
  /** Regional de cada CD, como la columna G (hoja CDs de Base Datos). */
  regionales: Record<string, string>;
}
/** Una fila del CuboW, columnas A:O (la P, FRC Día, es hl/6). */
export type FilaCubo = (Dato | null)[];

export interface ColumnasForecast {
  tipo: 'forecast';
  version: 1;
  /** FRC Día, en el orden de la hoja: fecha (día de Excel), Cód. y SKU (posición en cods y skus) y Forecast Día. */
  fecha: number[];
  cod: number[];
  sku: number[];
  valor: number[];
  cods: string[];
  skus: Dato[];
  /** Lo que la hoja busca en Base Datos: por Cód. [Regional, Centro] (hoja CDs). */
  centros: Record<string, [string, string]>;
  /** Por SKU, la Descripción (hoja Fuente). */
  descripciones: Record<string, string>;
  /** Por día de Excel, la Semana (hoja Semanas). */
  semanas: Record<string, number>;
  validacion: ValidacionForecast;
  cubo: FilaCubo[];
  /** El archivo del que salió cada parte (el libro completo o el CuboW / la Validación subidos aparte). */
  origen: { frc: string; validacion: string; cubo: string };
  /**
   * El orden de las filas de cada tabla dinámica del libro (por id de tabla y campo) en los campos que el Excel no
   * ordena: ahí las muestra en el orden en que las fue guardando, no alfabético.
   */
  ordenExcel?: Record<string, Record<string, Dato[]>>;
}

export const COLUMNAS_FRC = ['Fecha', 'Llave', 'Regional', 'Cód.', 'Centro', 'SKU', 'Descripción', 'Forecast Día', 'Llave 2', 'Llave 3', 'Llave 4', 'Mes', 'Año', 'Semana'] as const;
export const COLUMNAS_VALIDACION = ['Categoria', 'Tipo', 'CD', 'SKU', 'Fecha', 'hl', 'Regional', 'Semana'] as const;
export const COLUMNAS_CUBO = ['Tipo', 'Año', 'Mes', 'Semana', 'Regional', 'Regional OP', 'CD', 'Deposito', 'SKU', 'SKU Desc', 'Categoria', 'Marca', 'Envase', 'Capacidad', 'hl', 'FRC Día'] as const;

export function forecastVacio(): ColumnasForecast {
  return {
    tipo: 'forecast', version: 1, fecha: [], cod: [], sku: [], valor: [], cods: [], skus: [], centros: {}, descripciones: {}, semanas: {},
    validacion: { textos: [], categoria: [], tipo: [], cd: [], sku: [], fecha: [], hl: [], regionales: {} }, cubo: [],
    origen: { frc: '', validacion: '', cubo: '' },
  };
}

const esLista = (v: unknown): v is unknown[] => Array.isArray(v);
const esObjeto = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);
/** Devuelve el problema (para el usuario) o null si los datos sirven. */
export function validarColumnasForecast(datos: unknown): string | null {
  const malo = 'El forecast llegó incompleto. Vuelve a subir el archivo.';
  if (!esObjeto(datos) || datos.tipo !== 'forecast' || datos.version !== 1) return malo;
  const d = datos as Partial<ColumnasForecast>;
  if (![d.fecha, d.cod, d.sku, d.valor, d.cods, d.skus, d.cubo].every(esLista)) return malo;
  const n = d.fecha!.length;
  if (d.cod!.length !== n || d.sku!.length !== n || d.valor!.length !== n) return malo;
  if (!d.fecha!.every(x => typeof x === 'number' && Number.isFinite(x))) return malo;
  if (!d.valor!.every(x => typeof x === 'number' && Number.isFinite(x))) return malo;
  if (!d.cod!.every(x => Number.isInteger(x) && x >= 0 && x < d.cods!.length)) return malo;
  if (!d.sku!.every(x => Number.isInteger(x) && x >= 0 && x < d.skus!.length)) return malo;
  if (![d.centros, d.descripciones, d.semanas, d.origen].every(esObjeto)) return malo;
  if (d.ordenExcel !== undefined && (!esObjeto(d.ordenExcel) || !Object.values(d.ordenExcel).every(o => esObjeto(o) && Object.values(o).every(esLista)))) return malo;
  const v = d.validacion;
  if (!esObjeto(v)) return malo;
  const listas = [v.categoria, v.tipo, v.cd, v.sku, v.fecha, v.hl];
  if (!listas.every(esLista) || !esLista(v.textos) || !esObjeto(v.regionales)) return malo;
  if (listas.some(l => l.length !== v.fecha.length)) return malo;
  if (!d.cubo!.every(f => esLista(f) && f.length <= COLUMNAS_CUBO.length)) return malo;
  if (!n && !v.fecha.length && !d.cubo!.length) return 'El archivo no trae forecast.';
  return null;
}
export const diasForecast = (d: ColumnasForecast) => d.fecha;

// ---------- Fechas y semanas ----------

const EPOCA = Date.UTC(1899, 11, 30);
const fechaDe = (dia: number) => new Date(EPOCA + dia * 86_400_000);
const diaDe = (ms: number) => Math.round((ms - EPOCA) / 86_400_000);
/** Semana ISO (de lunes a domingo), como la hoja Semanas de Base Datos. */
export function semanaIso(dia: number): number {
  const d = fechaDe(dia);
  const jueves = new Date(d);
  jueves.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7) + 3);
  const enero4 = new Date(Date.UTC(jueves.getUTCFullYear(), 0, 4));
  return 1 + Math.round(((jueves.getTime() - enero4.getTime()) / 86_400_000 - 3 + ((enero4.getUTCDay() + 6) % 7)) / 7);
}
/** El lunes de la semana ISO «semana» del año «ano». */
export function lunesIso(ano: number, semana: number): number {
  const enero4 = Date.UTC(ano, 0, 4);
  const lunes1 = enero4 - ((new Date(enero4).getUTCDay() + 6) % 7) * 86_400_000;
  return diaDe(lunes1 + (semana - 1) * 7 * 86_400_000);
}
export const semanaDe = (c: Pick<ColumnasForecast, 'semanas'>, dia: number) => c.semanas[String(dia)] ?? semanaIso(dia);
export const anoDe = (dia: number) => fechaDe(dia).getUTCFullYear();
export const mesDe = (dia: number) => MESES[fechaDe(dia).getUTCMonth()];

// ---------- Lectura del archivo ----------

export interface LecturaForecast {
  frc?: Pick<ColumnasForecast, 'fecha' | 'cod' | 'sku' | 'valor' | 'cods' | 'skus' | 'centros' | 'descripciones' | 'semanas'>;
  validacion?: ValidacionForecast;
  cubo?: FilaCubo[];
  ordenExcel?: Record<string, Record<string, Dato[]>>;
  /** Las hojas que se leyeron (nombre en el archivo → qué traía). */
  hojas: { nombre: string; que: 'frc' | 'validacion' | 'cubo'; filas: number }[];
  /**
   * Filas del cubo que no se tomaron por no ser «Pronostico» de la regional Norte (la exportación de Power BI trae
   * también Venta, Agotado, las otras regionales y una fila con los filtros aplicados; el CuboW de la jefa no).
   */
  cuboOmitidas?: number;
  /** Las semanas del libro que no se tomaron por viejas (cuboReciente). */
  cuboAnteriores?: number[];
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const texto = (v: ValorCelda | undefined) => (v === null || v === undefined || v === '' ? '' : String(v).trim());
/** Un número de la celda (o de un texto con coma decimal); null si no es número. */
function numero(v: ValorCelda | undefined): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v !== 'string' || !v.trim()) return null;
  const t = v.trim().replace(/\s/g, '');
  const n = Number(/,\d+$/.test(t) ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}
/** La fecha de la celda como día de Excel (número o texto dd/mm/aaaa o aaaa-mm-dd). */
function diaDeCelda(v: ValorCelda | undefined): number | null {
  if (typeof v === 'number') return v > 0 ? Math.floor(v) : null;
  if (typeof v !== 'string') return null;
  let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/.exec(v.trim());
  if (m) return diaDe(Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1])));
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v.trim());
  return m ? diaDe(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]))) : null;
}
/** SKU como en la hoja: número si lo es (22613), si no el texto. */
function skuDe(v: ValorCelda | undefined): Dato | null {
  if (typeof v === 'number') return v;
  const t = texto(v);
  if (!t) return null;
  return /^\d+$/.test(t) ? Number(t) : t;
}

/** Los títulos que identifican cada hoja (columna → nombre normalizado). */
const TITULOS = {
  frc: { obligatorios: ['fecha', 'cod.', 'sku', 'forecast dia'], otros: ['regional', 'centro', 'descripcion', 'semana'] },
  validacion: { obligatorios: ['categoria', 'tipo', 'cd', 'sku', 'fecha', 'hl'], otros: ['regional', 'semana'] },
  cubo: { obligatorios: ['tipo', 'ano', 'mes', 'semana', 'cd', 'sku', 'hl'], otros: ['regional', 'regional op', 'deposito', 'sku desc', 'categoria', 'marca', 'envase', 'capacidad'] },
} as const;
type Que = keyof typeof TITULOS;
/** Qué hoja es por sus títulos (la primera columna con cada título, como el rango de datos de la izquierda). */
function reconocer(fila: readonly ValorCelda[]): { que: Que; col: Record<string, number> } | null {
  const col: Record<string, number> = {};
  fila.forEach((v, i) => { const k = normal(v).replace(/^cod$/, 'cod.'); if (k && col[k] === undefined) col[k] = i; });
  const tiene = (l: readonly string[]) => l.every(k => col[k] !== undefined);
  if (tiene(TITULOS.frc.obligatorios)) return { que: 'frc', col };
  // La hoja Data del libro «Cubo» (donde se pegan las exportaciones del cubo) trae Material y Sku_Demanda_Descripcion
  // en vez de SKU y SKU Desc.
  const cubo = { ...col };
  if (cubo.sku === undefined && cubo.material !== undefined) cubo.sku = cubo.material;
  if (cubo['sku desc'] === undefined && cubo.sku_demanda_descripcion !== undefined) cubo['sku desc'] = cubo.sku_demanda_descripcion;
  if (TITULOS.cubo.obligatorios.every(k => cubo[k] !== undefined) && (cubo['sku desc'] !== undefined || cubo.deposito !== undefined)) return { que: 'cubo', col: cubo };
  if (tiene(TITULOS.validacion.obligatorios)) return { que: 'validacion', col };
  return null;
}

/** Recorre una hoja fila por fila; alFila devuelve false para dejar de leer (hojas que no son del forecast). */
async function recorrerHoja(archivo: Blob, parte: EntradaZip, textos: readonly string[], columnas: number, alFila: (fila: number, v: readonly ValorCelda[]) => boolean | void, alAvance?: (leidos: number) => void) {
  let seguir = true;
  const lector = new LectorHoja(textos, (fila, v) => { if (seguir && alFila(fila, v) === false) seguir = false; }, columnas);
  const flujo = (await flujoEntrada(archivo, parte)).getReader();
  const decodificador = new TextDecoder('utf-8');
  let leidos = 0;
  try {
    while (seguir) {
      const { value, done } = await flujo.read();
      if (done) break;
      leidos += value.byteLength;
      lector.agregar(decodificador.decode(value, { stream: true }));
      alAvance?.(leidos);
    }
    if (seguir) lector.agregar(decodificador.decode());
  } finally {
    if (!seguir) await flujo.cancel().catch(() => undefined);
  }
}

/** Una hoja que se recorre fila por fila: su tamaño (para el avance) y cómo recorrerla. */
interface HojaLeible { tamano: number; recorrer(alFila: (fila: number, v: readonly ValorCelda[]) => boolean | void, alAvance?: (leidos: number) => void): Promise<void> }

/**
 * Lee el libro «5. Forecast Diario» (FRC Día, Validación diaria y CuboW) o un archivo con solo el CuboW o la Validación
 * (se reconocen por los títulos de la primera fila). alAvance recibe qué hoja va y la parte leída (0 a 1). El .xlsx o
 * .xlsm se lee en flujo; el .xls o .xlsb, con SheetJS (sin el orden de las tablas dinámicas: queda el ya guardado).
 */
export async function leerArchivoForecast(archivo: Blob, alAvance?: (hoja: string, fraccion: number) => void): Promise<LecturaForecast> {
  const zip = await entradasZip(archivo).catch((error: Error) => { if (error.message === EXCEL_CORTADO) throw error; return null; });
  const partes = new Map((zip ?? []).map(e => [e.nombre, e]));
  const hojas = await hojasDelLibro(archivo, partes);
  const leibles = new Map<string, HojaLeible>();
  if (hojas.size) {
    const textos = await compartidos(archivo, partes);
    for (const [n, p] of hojas) leibles.set(n, { tamano: p.tamano, recorrer: (alFila, avance) => recorrerHoja(archivo, p, textos, 40, alFila, avance) });
  } else {
    // .xls (Excel 97-2003, o la tabla que SAP guarda como .xls) y .xlsb (binario) no traen xl/workbook.xml.
    if (pesoSheetJs(archivo, partes) > MAX_SHEETJS) throw new Error(`El archivo ${DEMASIADO_PESADO}`);
    const datos = new Uint8Array(await archivo.arrayBuffer());
    // Una tabla HTML o un texto guardado como .xls no sirve: las fechas y cifras escritas (05/01/2027, 1.234,5) no se
    // pueden leer con seguridad y el FRC Día pasa al Inventario. Se pide el libro de Excel.
    if (esTextoNoLibro(datos)) throw new Error('Este archivo es una página web o un texto guardado como .xls, no un libro de Excel: sus fechas y cifras no se pueden leer con seguridad. Ábrelo en Excel, guárdalo como «Libro de Excel» (.xlsx) y súbelo de nuevo.');
    let libro: ReturnType<typeof libroSheetJs>;
    try { libro = libroSheetJs(datos); }
    catch (error) {
      const m = mensajeSheetJs(error);
      throw new Error(m !== (error as Error)?.message ? m : 'El archivo no es un Excel con hojas (.xlsx, .xlsm, .xls o .xlsb).');
    }
    const { Sheets } = libro;
    // Que un FRC Día cortado por el .xls no reemplace el guardado (ni pase así al Inventario).
    const cortada = libro.SheetNames.find(n => cortadaPorXls(datos, Sheets[n]));
    if (cortada) throw new Error(`La hoja «${cortada}» llega a la fila 65.536, el máximo de un .xls (Excel 97-2003): quedó cortada y las filas de más se perdieron al guardarlo así. Sube el libro original en .xlsx, .xlsm o .xlsb (volver a guardar este .xls no las recupera).`);
    for (const n of libro.SheetNames) leibles.set(normal(n), { tamano: 1, recorrer: async alFila => filasSheetJs(Sheets[n], 40, alFila) });
  }
  if (!leibles.size) throw new Error('El archivo no es un Excel con hojas (.xlsx, .xlsm, .xls o .xlsb).');
  const r: LecturaForecast = { hojas: [] };
  // Primero las del libro por su nombre; la tabla dinámica TD Cubo W no se lee (sale del CuboW).
  const orden = [...leibles.entries()].filter(([n]) => n !== 'td cubo w').sort(([a], [b]) => Number(b === 'frc dia') - Number(a === 'frc dia'));
  const total = orden.reduce((s, [, p]) => s + p.tamano, 0) || 1;
  let antes = 0;
  for (const [nombre, parte] of orden) {
    let tipo: { que: Que; col: Record<string, number> } | null = null;
    let filas = 0;
    const frc = { fecha: [] as number[], cod: [] as number[], sku: [] as number[], valor: [] as number[], cods: [] as string[], skus: [] as Dato[], centros: {} as Record<string, [string, string]>, descripciones: {} as Record<string, string>, semanas: {} as Record<string, number> };
    const posCod = new Map<string, number>(), posSku = new Map<string, number>();
    const val: ValidacionForecast = { textos: [], categoria: [], tipo: [], cd: [], sku: [], fecha: [], hl: [], regionales: {} };
    const posTexto = new Map<string, number>();
    const enTextos = (t: string) => { let p = posTexto.get(t); if (p === undefined) { p = val.textos.length; val.textos.push(t); posTexto.set(t, p); } return p; };
    const cubo: FilaCubo[] = [];
    await parte.recorrer((fila, v) => {
      if (!tipo) {
        tipo = reconocer(v);
        // Los títulos van en la primera fila con datos; si a la fila 10 no aparecieron, la hoja no es del forecast.
        return tipo ? true : fila < 10;
      }
      const c = tipo.col;
      if (tipo.que === 'frc') {
        const dia = diaDeCelda(v[c.fecha]);
        const cod = texto(v[c['cod.']]);
        const sku = skuDe(v[c.sku]);
        if (dia === null || !cod || sku === null) return;
        let pc = posCod.get(cod);
        if (pc === undefined) { pc = frc.cods.length; frc.cods.push(cod); posCod.set(cod, pc); }
        const ks = String(sku);
        let ps = posSku.get(ks);
        if (ps === undefined) { ps = frc.skus.length; frc.skus.push(sku); posSku.set(ks, ps); }
        frc.fecha.push(dia); frc.cod.push(pc); frc.sku.push(ps); frc.valor.push(numero(v[c['forecast dia']]) ?? 0);
        // Lo que trae la hoja de sus BUSCARV a Base Datos (valores guardados de las fórmulas).
        if (!frc.centros[cod] && c.regional !== undefined && (texto(v[c.regional]) || texto(v[c.centro]))) frc.centros[cod] = [texto(v[c.regional]) || '#N/A', texto(v[c.centro]) || '#N/A'];
        if (frc.descripciones[ks] === undefined && c.descripcion !== undefined && texto(v[c.descripcion])) frc.descripciones[ks] = texto(v[c.descripcion]);
        const s = c.semana !== undefined ? numero(v[c.semana]) : null;
        if (s !== null && frc.semanas[String(dia)] === undefined) frc.semanas[String(dia)] = s;
        filas++;
      } else if (tipo.que === 'validacion') {
        const dia = diaDeCelda(v[c.fecha]);
        const cd = texto(v[c.cd]);
        if (dia === null || !cd) return;
        val.categoria.push(enTextos(texto(v[c.categoria]))); val.tipo.push(enTextos(texto(v[c.tipo]))); val.cd.push(enTextos(cd));
        val.sku.push(skuDe(v[c.sku]) ?? ''); val.fecha.push(dia); val.hl.push(numero(v[c.hl]) ?? 0);
        if (c.regional !== undefined && val.regionales[cd] === undefined && texto(v[c.regional])) val.regionales[cd] = texto(v[c.regional]);
        filas++;
      } else {
        const orden = ['tipo', 'ano', 'mes', 'semana', 'regional', 'regional op', 'cd', 'deposito', 'sku', 'sku desc', 'categoria', 'marca', 'envase', 'capacidad', 'hl'];
        const f: FilaCubo = orden.map(k => {
          const x = c[k] === undefined ? null : v[c[k]];
          if (x === null || x === undefined || x === '') return null;
          if (k === 'sku') return skuDe(x);
          return typeof x === 'number' ? x : typeof x === 'boolean' ? String(x) : String(x).trim();
        });
        if (f.every(x => x === null)) return;
        // Como el CuboW de la jefa: solo el pronóstico de la regional Norte.
        if (normal(f[0]) !== 'pronostico' || (c.regional !== undefined && normal(f[4]) !== 'norte')) { r.cuboOmitidas = (r.cuboOmitidas ?? 0) + 1; return; }
        cubo.push(f);
        filas++;
      }
    }, leidos => alAvance?.(nombre, Math.min(1, (antes + Math.min(leidos, parte.tamano)) / total)));
    antes += parte.tamano;
    const t = tipo as { que: Que } | null;
    if (!t || !filas) continue;
    if (t.que === 'frc' && !r.frc) r.frc = frc;
    else if (t.que === 'validacion' && !r.validacion) r.validacion = val;
    else if (t.que === 'cubo' && !r.cubo) r.cubo = cubo;
    else continue;
    r.hojas.push({ nombre, que: t.que, filas });
  }
  // El orden de las tablas dinámicas sale de sus partes XML: un .xls o .xlsb no lo trae (y un {} borraría el guardado).
  if (r.frc && hojas.size) r.ordenExcel = await ordenesDelLibro(archivo, partes, hojas).catch(() => undefined);
  if (!r.frc && !r.validacion && !r.cubo) {
    throw new Error('No se encontró el forecast. Sube el «5. Forecast Diario» (hojas FRC Día, Validación diaria y CuboW), el libro «Cubo 2026» (hoja Data) o el CuboW exportado del cubo (columnas Tipo, Año, Mes, Semana, CD, SKU, hl…).');
  }
  return r;
}

/** Lo guardado con lo leído: cada parte que trae el archivo reemplaza la guardada; las demás se conservan. */
export function juntarForecast(actual: ColumnasForecast | null, l: LecturaForecast, archivo: string): ColumnasForecast {
  const r: ColumnasForecast = actual ? { ...actual, origen: { ...actual.origen } } : forecastVacio();
  if (l.frc) {
    Object.assign(r, l.frc);
    // Lo que ya se sabía de Base Datos se conserva para los CD y SKU que el archivo no trae.
    r.centros = { ...(actual?.centros ?? {}), ...l.frc.centros };
    r.descripciones = { ...(actual?.descripciones ?? {}), ...l.frc.descripciones };
    r.semanas = { ...(actual?.semanas ?? {}), ...l.frc.semanas };
    r.origen.frc = archivo;
  }
  if (l.validacion) { r.validacion = l.validacion; r.origen.validacion = archivo; }
  if (l.cubo) { r.cubo = l.cubo; r.origen.cubo = archivo; }
  if (l.ordenExcel) r.ordenExcel = l.ordenExcel;
  return r;
}

const desescapar = (t: string) => t.replace(/&(amp|lt|gt|quot|apos);/g, (_, e: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e]);
const atributo = (t: string, n: string) => new RegExp(`\\s${n}="([^"]*)"`).exec(t)?.[1];
/**
 * El orden de las filas de las tablas dinámicas del libro, en los campos de filas sin orden (el orden «manual» del
 * Excel: el de sus elementos guardados). Las tablas se reconocen por su hoja y su nombre.
 */
async function ordenesDelLibro(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>): Promise<Record<string, Record<string, Dato[]>>> {
  const texto = async (ruta: string) => { const p = partes.get(ruta); return p ? new Response(await flujoEntrada(archivo, p)).text() : ''; };
  const destinoDe = (base: string, rel: string) => {
    const partesRuta = base.split('/').slice(0, -1);
    for (const x of rel.split('/')) { if (x === '..') partesRuta.pop(); else if (x !== '.') partesRuta.push(x); }
    return rel.startsWith('/') ? rel.slice(1) : partesRuta.join('/');
  };
  const relsDe = async (ruta: string) => {
    const r = await texto(ruta.replace(/([^/]+)$/, '_rels/$1.rels'));
    return [...r.matchAll(/<Relationship\b[^>]*?\bTarget="([^"]+)"/g)].map(m => destinoDe(ruta, m[1]));
  };
  const HOJAS: Record<string, HojaForecast> = { 'frc dia': 'frc', 'validacion diaria': 'validacion', 'td cubo w': 'tdcubo' };
  const caches = new Map<string, { nombre: string; items: Dato[] }[]>();
  const r: Record<string, Record<string, Dato[]>> = {};
  for (const [nombreHoja, parte] of hojas) {
    const hoja = HOJAS[nombreHoja];
    if (!hoja) continue;
    for (const rutaTabla of (await relsDe(parte.nombre)).filter(x => /pivotTables\/pivotTable\d+\.xml$/.test(x))) {
      const xml = await texto(rutaTabla);
      const nombre = atributo(/<pivotTableDefinition\b[^>]*>/.exec(xml)?.[0] ?? '', 'name');
      const tabla = TABLAS_FORECAST.find(t => t.hoja === hoja && t.nombre === nombre);
      const rutaCache = (await relsDe(rutaTabla)).find(x => /pivotCacheDefinition\d+\.xml$/.test(x));
      if (!tabla || !rutaCache) continue;
      let campos = caches.get(rutaCache);
      if (!campos) {
        const cx = await texto(rutaCache);
        campos = [...cx.matchAll(/<cacheField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cacheField>)/g)].map(m => ({
          nombre: desescapar(atributo(m[1], 'name') ?? '').trim(),
          items: [...(/<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(m[2] ?? '')?.[1] ?? '').matchAll(/<([snbdme])\b([^>]*?)\/>/g)].map(x => {
            const v = desescapar(atributo(x[2], 'v') ?? '');
            return x[1] === 'm' ? BLANCO : x[1] === 'n' ? Number(v) : x[1] === 'd' ? diaDe(Date.parse(`${v.slice(0, 10)}T00:00:00Z`)) : v;
          }),
        }));
        caches.set(rutaCache, campos);
      }
      const camposTabla = [...(/<pivotFields\b[^>]*>([\s\S]*?)<\/pivotFields>/.exec(xml)?.[1] ?? '').matchAll(/<pivotField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/pivotField>)/g)];
      const ordenes: Record<string, Dato[]> = {};
      camposTabla.forEach((m, j) => {
        const campo = campos![j]?.nombre;
        // Solo los campos de filas sin orden propio (con orden ascendente o por valor, la app lo calcula igual).
        if (!campo || !tabla.filas.includes(campo) || atributo(m[1], 'sortType')) return;
        const items = [...(m[2] ?? '').matchAll(/<item\b[^>]*?\sx="(\d+)"[^>]*?\/>/g)].map(x => campos![j].items[Number(x[1])]).filter(x => x !== undefined);
        if (items.length) ordenes[campo] = items;
      });
      if (Object.keys(ordenes).length) r[tabla.id] = ordenes;
    }
  }
  return r;
}

// ---------- Fuentes de las tablas dinámicas ----------

/** Los datos de una hoja como los ve una tabla dinámica: n filas, cada campo y cada valor por fila. */
export interface Fuente {
  n: number;
  campo(nombre: string): (i: number) => Dato;
  medida(nombre: string): (i: number) => number;
}
const sinCampo = (nombre: string): never => { throw new Error(`Campo desconocido: ${nombre}`); };

/** Lo de cada día (Mes, Año y Semana), calculado una vez por día. */
function infoDias(c: Pick<ColumnasForecast, 'semanas'>) {
  const m = new Map<number, { mes: string; ano: number; semana: number }>();
  return (dia: number) => {
    let x = m.get(dia);
    if (!x) { x = { mes: mesDe(dia), ano: anoDe(dia), semana: semanaDe(c, dia) }; m.set(dia, x); }
    return x;
  };
}

/** FRC Día (A:N), con sus columnas de fórmula. */
export function fuenteFrc(c: ColumnasForecast): Fuente {
  const dia = infoDias(c);
  const cod = (i: number) => c.cods[c.cod[i]];
  const sku = (i: number) => c.skus[c.sku[i]];
  const centro = (i: number) => c.centros[cod(i)];
  return {
    n: c.fecha.length,
    campo(nombre) {
      switch (nombre) {
        case 'Fecha': return i => c.fecha[i];
        case 'Llave': return i => `${cod(i)}${sku(i)}${c.fecha[i]}`;
        case 'Regional': return i => centro(i)?.[0] ?? '#N/A';
        case 'Cód.': return cod;
        case 'Centro': return i => centro(i)?.[1] ?? '#N/A';
        case 'SKU': return sku;
        case 'Descripción': return i => c.descripciones[String(sku(i))] ?? '#N/A';
        case 'Forecast Día': return i => c.valor[i];
        case 'Llave 2': return i => `${cod(i)}${sku(i)}`;
        case 'Llave 3': return i => `${cod(i)}${sku(i)}${dia(c.fecha[i]).semana}`;
        case 'Llave 4': return i => `${cod(i)}${c.fecha[i]}`;
        case 'Mes': return i => dia(c.fecha[i]).mes;
        case 'Año': return i => dia(c.fecha[i]).ano;
        case 'Semana': return i => dia(c.fecha[i]).semana;
        default: return sinCampo(nombre);
      }
    },
    medida(nombre) { if (nombre === 'Forecast Día') return i => c.valor[i]; return sinCampo(nombre); },
  };
}

/** Validación diaria (A:H). */
export function fuenteValidacion(c: ColumnasForecast): Fuente {
  const v = c.validacion;
  const dia = infoDias(c);
  return {
    n: v.fecha.length,
    campo(nombre) {
      switch (nombre) {
        case 'Categoria': return i => v.textos[v.categoria[i]];
        case 'Tipo': return i => v.textos[v.tipo[i]];
        case 'CD': return i => v.textos[v.cd[i]];
        case 'SKU': return i => v.sku[i];
        case 'Fecha': return i => v.fecha[i];
        case 'hl': return i => v.hl[i];
        case 'Regional': return i => v.regionales[v.textos[v.cd[i]]] ?? c.centros[v.textos[v.cd[i]]]?.[0] ?? '#N/A';
        case 'Semana': return i => dia(v.fecha[i]).semana;
        default: return sinCampo(nombre);
      }
    },
    medida(nombre) { if (nombre === 'hl') return i => v.hl[i]; return sinCampo(nombre); },
  };
}

/** CuboW (A:P; FRC Día = hl/6). */
export function fuenteCubo(c: ColumnasForecast): Fuente {
  const filas = c.cubo;
  const frcDia = (i: number) => (typeof filas[i][14] === 'number' ? filas[i][14] as number : 0) / 6;
  return {
    n: filas.length,
    campo(nombre) {
      const k = COLUMNAS_CUBO.indexOf(nombre as typeof COLUMNAS_CUBO[number]);
      if (k === 15) return frcDia;
      if (k < 0) return sinCampo(nombre);
      return i => filas[i][k] ?? BLANCO;
    },
    medida(nombre) {
      if (nombre === 'FRC Día') return frcDia;
      if (nombre === 'hl') return i => (typeof filas[i][14] === 'number' ? filas[i][14] as number : 0);
      return sinCampo(nombre);
    },
  };
}

/** Una fila de la lista de TD Cubo W (F:I): lo que se pega en FRC Día. */
export interface FilaPlana { fecha: number; cd: string; sku: Dato; valor: number }
export function fuentePlana(filas: readonly FilaPlana[]): Fuente {
  return {
    n: filas.length,
    campo(nombre) {
      switch (nombre) {
        case 'Fecha': return i => filas[i].fecha;
        case 'CD': return i => filas[i].cd;
        case 'SKU': return i => filas[i].sku;
        case 'FRC Día': return i => filas[i].valor;
        default: return sinCampo(nombre);
      }
    },
    medida(nombre) { if (nombre === 'FRC Día') return i => filas[i].valor; return sinCampo(nombre); },
  };
}

// ---------- Tablas dinámicas ----------

/** Filtro de un campo: solo esos elementos, o todos menos esos. */
export type Filtro = { solo: readonly Dato[] } | { sin: readonly Dato[] };
export type HojaForecast = 'frc' | 'validacion' | 'cubo' | 'tdcubo';
export type FuenteTabla = 'frc' | 'validacion' | 'cubo' | 'plana';
export interface TablaForecast {
  id: string;
  /** Nombre y ubicación de la tabla dinámica en el Excel. */
  nombre: string;
  rango: string;
  hoja: HojaForecast;
  fuente: FuenteTabla;
  titulo: string;
  /** Campos de filtro de página (arriba de la tabla), en el orden en que se ven. */
  pagina: readonly string[];
  filas: readonly string[];
  valor: { titulo: string; campo: string };
  /** Campos de filas con subtotal «Total …» al final de cada grupo. */
  subtotales?: readonly string[];
  /** Orden de un campo: de mayor a menor por el valor ('valor') o por el elemento de mayor a menor ('desc'). */
  orden?: Readonly<Record<string, 'valor' | 'desc'>>;
  /** Repetir las etiquetas de los campos de filas en cada fila (como «Repetir todas las etiquetas»). */
  repetir: boolean;
  /** Los filtros como están en el Excel (los elementos ocultos de cada campo). */
  filtros: Readonly<Record<string, Filtro>>;
  /** Campos con segmentador de la hoja conectado a esta tabla. */
  segmentadores?: readonly string[];
  /** Estilo de tabla dinámica del Excel (color del encabezado y del total). */
  estilo: 'claro19' | 'medio12' | 'claro15' | 'claro18' | 'medio1';
}
export interface FilaTabla {
  etiquetas: (Dato | null)[];
  valor: number;
  /** En las filas de subtotal, el nivel del campo (su etiqueta es «Total <elemento>»). */
  total?: number;
}
export interface ResultadoTabla { filas: FilaTabla[]; total: number; vacia: boolean }

export const claveDato = (d: Dato) => (typeof d === 'number' ? String(Math.round(d * 1e9) / 1e9) : d);
const porTexto = new Intl.Collator('es', { numeric: true, sensitivity: 'base' }).compare;
/** Orden ascendente del Excel: números de menor a mayor antes que textos; los meses en orden de calendario. */
export function compararDatos(campo: string): (a: Dato, b: Dato) => number {
  if (campo === 'Mes') return (a, b) => MESES.indexOf(a as typeof MESES[number]) - MESES.indexOf(b as typeof MESES[number]) || porTexto(String(a), String(b));
  return (a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : typeof a === 'number' ? -1 : typeof b === 'number' ? 1 : porTexto(a, b));
}
export function pasaFiltro(f: Filtro, valor: Dato, claves?: Set<string>): boolean {
  const k = claveDato(valor);
  const lista = claves ?? new Set(('solo' in f ? f.solo : f.sin).map(claveDato));
  return 'solo' in f ? lista.has(k) : !lista.has(k);
}

/** Los elementos distintos de un campo en los datos, en orden (se guardan por fuente). */
const cacheItems = new WeakMap<Fuente, Map<string, Dato[]>>();
export function itemsDe(f: Fuente, campo: string): Dato[] {
  let m = cacheItems.get(f);
  if (!m) { m = new Map(); cacheItems.set(f, m); }
  let lista = m.get(campo);
  if (!lista) {
    const get = f.campo(campo);
    const vistos = new Map<string, Dato>();
    for (let i = 0; i < f.n; i++) { const d = get(i); const k = claveDato(d); if (!vistos.has(k)) vistos.set(k, d); }
    lista = [...vistos.values()].sort(compararDatos(campo));
    m.set(campo, lista);
  }
  return lista;
}

/**
 * Lo que muestra el Excel al lado del campo de página: «(Todas)» si no oculta nada, el elemento si queda uno solo, o
 * «(Varios elementos)». Como en el Excel, ocultar «(en blanco)» (las filas vacías del rango) ya cuenta como filtro.
 */
export function textoPagina(f: Fuente, campo: string, filtro: Filtro | null | undefined, texto: (d: Dato) => string = String): string {
  if (!filtro) return '(Todas)';
  const claves = new Set(('solo' in filtro ? filtro.solo : filtro.sin).map(claveDato));
  const visibles = itemsDe(f, campo).filter(d => pasaFiltro(filtro, d, claves));
  const ocultaBlanco = 'solo' in filtro ? !claves.has(BLANCO) : claves.has(BLANCO);
  if (visibles.length === itemsDe(f, campo).length && !ocultaBlanco) return '(Todas)';
  return visibles.length === 1 ? texto(visibles[0]) : '(Varios elementos)';
}

interface Grupo { dato: Dato; valor: number; hijos: Grupo[]; hojas: Map<string, Grupo> }
/** Calcula la tabla dinámica (diseño tabular) con los filtros dados (los del Excel con lo elegido en la página). */
export function calcularTabla(f: Fuente, t: TablaForecast, filtros: Readonly<Record<string, Filtro | null | undefined>>, ordenExcel?: Readonly<Record<string, readonly Dato[]>>): ResultadoTabla {
  const activos = Object.entries(filtros).filter((x): x is [string, Filtro] => !!x[1]).map(([campo, filtro]) => {
    const get = f.campo(campo);
    const claves = new Set(('solo' in filtro ? filtro.solo : filtro.sin).map(claveDato));
    const solo = 'solo' in filtro;
    return (i: number) => claves.has(claveDato(get(i))) === solo;
  });
  const gets = t.filas.map(c => f.campo(c));
  const medida = f.medida(t.valor.campo);
  const raiz: Grupo = { dato: '', valor: 0, hijos: [], hojas: new Map() };
  let alguna = false;
  for (let i = 0; i < f.n; i++) {
    let pasa = true;
    for (const p of activos) if (!p(i)) { pasa = false; break; }
    if (!pasa) continue;
    alguna = true;
    const v = medida(i);
    raiz.valor += v;
    let g = raiz;
    for (const get of gets) {
      const d = get(i);
      const k = claveDato(d);
      let h = g.hojas.get(k);
      if (!h) { h = { dato: d, valor: 0, hijos: [], hojas: new Map() }; g.hojas.set(k, h); g.hijos.push(h); }
      h.valor += v;
      g = h;
    }
  }
  const filas: FilaTabla[] = [];
  const nCampos = t.filas.length;
  // «primeras»: por cada nivel de afuera, si esta fila es la primera de su grupo (sin repetir etiquetas, solo esa la lleva).
  const recorrer = (g: Grupo, nivel: number, previas: Dato[], primeras: boolean[]) => {
    const campo = t.filas[nivel];
    const orden = t.orden?.[campo];
    const lista = !orden ? ordenExcel?.[campo] : undefined;
    let comparar = compararDatos(campo);
    if (lista) {
      // Orden del Excel; lo que no estaba en el libro va al final, en orden ascendente (como los elementos nuevos).
      const pos = new Map(lista.map((d, k) => [claveDato(d), k]));
      const natural = comparar;
      comparar = (a, b) => (pos.get(claveDato(a)) ?? Infinity) - (pos.get(claveDato(b)) ?? Infinity) || natural(a, b);
    }
    const hijos = [...g.hijos].sort(orden === 'valor' ? (a, b) => b.valor - a.valor || comparar(a.dato, b.dato) : orden === 'desc' ? (a, b) => comparar(b.dato, a.dato) : (a, b) => comparar(a.dato, b.dato));
    hijos.forEach((h, j) => {
      const etiquetas = [...previas, h.dato];
      const marcas = [...primeras.map(p => p && j === 0), true];
      if (nivel === nCampos - 1) {
        filas.push({ etiquetas: etiquetas.map((d, k) => (t.repetir || marcas[k] ? d : null)), valor: h.valor });
        return;
      }
      recorrer(h, nivel + 1, etiquetas, marcas);
      if (t.subtotales?.includes(campo)) {
        const fila: (Dato | null)[] = Array(nCampos).fill(null);
        fila[nivel] = h.dato;
        filas.push({ etiquetas: fila, valor: h.valor, total: nivel });
      }
    });
  };
  if (nCampos) recorrer(raiz, 0, [], []);
  return { filas, total: raiz.valor, vacia: !alguna };
}

// Valores de los filtros del Excel (los elementos ocultos de cada tabla al 15/12/2026).
const SIN_ANOS = { sin: [2024, BLANCO, 2025, 1900] } as const;
const NORTE = { solo: ['Norte'] } as const;
const CENTROS_OTRAS_REGIONALES = ['Riohacha Bav', 'Pasto', 'Pereira', 'Girardot', 'Armenia', 'Honda', 'Autosur', 'Ibagué', 'Puente Nacional', 'San Gil', 'Barrancabermeja', 'Tunja', 'Sibaté', 'Siberia', 'Girardota', 'Chiquinquirá', 'Forjandes', 'Montevideo', 'Bucaramanga', 'Tibasosa', 'Tocancipá', 'Itagüí', 'Neiva', 'Villavicencio', 'Yopal', 'Popayán', 'Aguachica', 'Cali', 'Tuluá', 'Puerto Buenaventura', 'Yumbo', '#N/A'];
const CODS_OTRAS_REGIONALES = ['AV49', 'BA45', ' ', 'AG04', 'AV15', 'AV16', 'AV17', 'AV22', 'AV25', 'AV26', 'AV27', 'AV34', 'AV35', 'AV37', 'AV42', 'AV47', 'AV50', 'AV55', 'AV66', 'AV77', 'AV78', 'BA02', 'BA04', 'BA26', 'UN01', 'AV18', 'AV19', 'AV24', 'AV28', 'AV33', 'AV46', 'AV57', 'BA05', 'BA08', 'CV01', 'BA06'];
const SKUS_TABLA2 = [2183, 3130, 3788, 3789, 7487, 7594, 7601, 7603, 7614, 7660, 7990, 7996, 8085, 8570, 8815, 9084, 9127, 9128, 9509, 11961, 12012, 12118, 12212, 14647, 14706, 14798, 14969, 15070, 15366, 15854, 15859, 15860, 16398, 16920, 17157, 18039, 18216, 18217, 18218, 18220, 18224, 18226, 19184, 20004, 20012, 20013, 20014, 20016, 20254, 20251, 20250, 20677, 7612, 7857, 20493, 7616, 21125, 50119, 50115, 50116, 50117, 21187, 21186, 20205, 20218, 50112, 20281, 21174, 20223, 20219, 22616, 22549, 22269];

/** Las 11 tablas dinámicas del libro, en el orden en que están en cada hoja (de izquierda a derecha). */
export const TABLAS_FORECAST: readonly TablaForecast[] = [
  {
    id: 'frc-llave2', nombre: 'TablaDinámica10', rango: 'P6:R6967', hoja: 'frc', fuente: 'frc', titulo: 'Forecast por fecha y Llave 2',
    pagina: ['Regional', 'Semana', 'Año', 'Cód.'], filas: ['Fecha', 'Llave 2'], valor: { titulo: 'Forecast Día', campo: 'Forecast Día' },
    repetir: true, filtros: { Regional: NORTE, Año: SIN_ANOS }, segmentadores: ['Semana'], estilo: 'claro19',
  },
  {
    id: 'frc-semanal', nombre: 'TablaDinámica5', rango: 'T7:V1168', hoja: 'frc', fuente: 'frc', titulo: 'Forecast semanal (el FRC Semanal del 1.1)',
    pagina: ['Fecha', 'Cód.', 'SKU', 'Mes', 'Año'], filas: ['Semana', 'Llave 3'], valor: { titulo: 'Forecast Sem', campo: 'Forecast Día' },
    repetir: true, filtros: { Año: SIN_ANOS }, segmentadores: ['Semana'], estilo: 'claro19',
  },
  {
    id: 'frc-fecha', nombre: 'TablaDinámica9', rango: 'X6:Y13', hoja: 'frc', fuente: 'frc', titulo: 'Forecast por fecha',
    pagina: ['Regional', 'Semana', 'Año', 'Cód.'], filas: ['Fecha'], valor: { titulo: 'Forecast Día', campo: 'Forecast Día' },
    repetir: true, filtros: { Regional: NORTE, 'Cód.': { sin: CODS_OTRAS_REGIONALES }, Año: SIN_ANOS }, segmentadores: ['Semana'], estilo: 'claro19',
  },
  {
    id: 'frc-mes-semana', nombre: 'TablaDinámica7', rango: 'AD8:AF82', hoja: 'frc', fuente: 'frc', titulo: 'Forecast por mes y semana',
    pagina: ['Llave 2', 'Centro', 'Fecha', 'Regional', 'SKU', 'Año'], filas: ['Mes', 'Semana'], subtotales: ['Mes'], valor: { titulo: 'Forecast Sem', campo: 'Forecast Día' },
    repetir: true, filtros: { Centro: { sin: CENTROS_OTRAS_REGIONALES }, Regional: NORTE, Año: SIN_ANOS }, estilo: 'medio12',
  },
  {
    id: 'frc-sku', nombre: 'TablaDinámica8', rango: 'AJ7:AN22', hoja: 'frc', fuente: 'frc', titulo: 'Forecast de un SKU por centro',
    pagina: ['Llave 2', 'Fecha', 'Cód.', 'Año', 'Mes'], filas: ['Semana', 'SKU', 'Descripción', 'Centro'], valor: { titulo: 'Forecast Sem', campo: 'Forecast Día' },
    orden: { SKU: 'valor' }, repetir: true, filtros: { SKU: { solo: [1428] }, Año: { solo: [2026] }, Semana: { solo: [2] } }, segmentadores: ['Centro'], estilo: 'medio12',
  },
  {
    id: 'frc-mes-fecha', nombre: 'TablaDinámica2', rango: 'AP7:AS15', hoja: 'frc', fuente: 'frc', titulo: 'Forecast por mes, semana y fecha',
    pagina: ['Llave 2', 'Regional', 'SKU', 'Centro', 'Año'], filas: ['Mes', 'Semana', 'Fecha'], valor: { titulo: 'Forecast', campo: 'Forecast Día' },
    repetir: true, filtros: { Regional: NORTE, SKU: { solo: SKUS_TABLA2 }, Semana: { solo: [2] }, Año: { solo: [2026] } }, segmentadores: ['Centro'], estilo: 'medio12',
  },
  {
    id: 'frc-cd', nombre: 'TablaDinámica1', rango: 'AV7:AZ4373', hoja: 'frc', fuente: 'frc', titulo: 'Forecast por mes, fecha y CD',
    pagina: ['Llave 2', 'Regional', 'SKU', 'Año', 'Semana'], filas: ['Mes', 'Fecha', 'Cód.', 'Centro'], subtotales: ['Mes'], valor: { titulo: 'Forecast', campo: 'Forecast Día' },
    repetir: true, filtros: { Regional: NORTE, Año: { solo: [2026] }, Semana: { sin: [BLANCO, 49, 50, 51, 52, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 53] } }, segmentadores: ['Centro'], estilo: 'medio12',
  },
  {
    id: 'validacion', nombre: 'TablaDinámica1', rango: 'P1:R9', hoja: 'validacion', fuente: 'validacion', titulo: 'Demanda por regional y semana',
    pagina: [], filas: ['Regional', 'Semana'], subtotales: ['Regional'], valor: { titulo: 'Suma de hl', campo: 'hl' },
    repetir: false, filtros: { Regional: NORTE, Semana: { sin: [BLANCO] } }, estilo: 'claro15',
  },
  {
    id: 'cubo-cd-sku', nombre: 'TablaDinámica1', rango: 'B3:D1164', hoja: 'tdcubo', fuente: 'cubo', titulo: 'FRC Día por CD y SKU',
    pagina: [], filas: ['CD', 'SKU'], valor: { titulo: 'FRC Día', campo: 'FRC Día' },
    repetir: true, filtros: { CD: { sin: [BLANCO] } }, segmentadores: ['Semana'], estilo: 'claro18',
  },
  {
    id: 'cubo-fecha', nombre: 'TablaDinámica3', rango: 'K3:L10', hoja: 'tdcubo', fuente: 'plana', titulo: 'FRC Día por fecha (de la lista F:I)',
    pagina: [], filas: ['Fecha'], valor: { titulo: 'FRC Día', campo: 'FRC Día' },
    repetir: false, filtros: { Fecha: { sin: [BLANCO] } }, estilo: 'medio1',
  },
  {
    id: 'cubo-cd', nombre: 'TablaDinámica2', rango: 'N3:O22', hoja: 'tdcubo', fuente: 'cubo', titulo: 'FRC Día por CD',
    pagina: [], filas: ['CD'], orden: { CD: 'valor' }, valor: { titulo: 'FRC Día', campo: 'FRC Día' },
    repetir: true, filtros: { CD: { sin: [BLANCO] } }, segmentadores: ['Semana'], estilo: 'claro18',
  },
];

/** Segmentadores de cada hoja (como en el Excel) y a qué tablas llegan. */
export const SEGMENTADORES: Readonly<Record<'frc' | 'tdcubo', readonly { campo: string; fuente: FuenteTabla }[]>> = {
  frc: [{ campo: 'Centro', fuente: 'frc' }, { campo: 'Semana', fuente: 'frc' }],
  tdcubo: [{ campo: 'Semana', fuente: 'cubo' }],
};

// ---------- TD Cubo W: la semana repartida en 6 días ----------

/** Las semanas que trae el CuboW. */
export function semanasCubo(c: ColumnasForecast): number[] {
  return [...new Set(c.cubo.map(f => f[3]).filter((s): s is number => typeof s === 'number'))].sort((a, b) => a - b);
}
/**
 * Los meses (1 a 12) de una semana que cruza de mes y que el CuboW no trae: pasa cuando se exporta del cubo filtrando
 * por mes (la semana queda sin los días del otro mes y su forecast sale corto). Vacío si está completa o si las filas
 * no traen el mes (así venía la semana 51 del CuboW de la jefa). Los días de otro año no cuentan: en el cubo la semana
 * se corta el 31 de diciembre (la 53 de 2026 trae solo diciembre y el 1 de enero de 2027 ya es de la semana 1).
 */
export function mesesQueFaltan(filas: readonly FilaCubo[], semana: number, dias: readonly number[]): number[] {
  const deLaSemana = filas.filter(f => f[3] === semana);
  const conMes = new Set(deLaSemana.filter(f => typeof f[2] === 'number').map(f => f[2] as number));
  if (!conMes.size) return [];
  const ano = deLaSemana.find(f => typeof f[1] === 'number')?.[1];
  const delCalendario = new Set(dias.filter(d => typeof ano !== 'number' || anoDe(d) === ano).map(d => Number(isoDeDia(d).slice(5, 7))));
  return [...delCalendario].filter(m => !conMes.has(m)).sort((a, b) => a - b);
}
/**
 * El libro «Cubo» (su hoja Data) trae el pronóstico de todo el año; para pasar la semana a FRC Día solo sirven las de
 * ahora. Si el archivo trae más de 8 semanas, se dejan las que empiezan desde 5 semanas antes de «hoy» (día de Excel)
 * en adelante; una exportación del cubo (pocas semanas) queda entera. anteriores: las semanas que se dejaron.
 */
export function cuboReciente(filas: FilaCubo[], hoy: number): { filas: FilaCubo[]; anteriores: number[] } {
  if (new Set(filas.map(f => `${f[1]}|${f[3]}`)).size <= 8) return { filas, anteriores: [] };
  const desde = hoy - 35;
  const anteriores = new Set<number>();
  const quedan = filas.filter(f => {
    if (typeof f[1] !== 'number' || typeof f[3] !== 'number' || lunesIso(f[1], f[3]) >= desde) return true;
    anteriores.add(f[3]);
    return false;
  });
  return quedan.length ? { filas: quedan, anteriores: [...anteriores].sort((a, b) => a - b) } : { filas, anteriores: [] };
}
/** Los 6 días (lunes a sábado) de una semana del CuboW, como G1:L1 de TD Cubo W. */
export function diasDeSemanaCubo(c: ColumnasForecast, semana: number): number[] {
  const fila = c.cubo.find(f => f[3] === semana && typeof f[1] === 'number');
  const ano = typeof fila?.[1] === 'number' ? fila[1] : new Date().getFullYear();
  // Si Base Datos ya dice qué días son de esa semana, se toma su lunes; si no, el de la semana ISO.
  const conocidos = Object.entries(c.semanas).filter(([d, s]) => s === semana && anoDe(Number(d)) === ano).map(([d]) => Number(d));
  const lunes = conocidos.length ? Math.min(...conocidos.map(d => d - ((fechaDe(d).getUTCDay() + 6) % 7))) : lunesIso(ano, semana);
  return [0, 1, 2, 3, 4, 5].map(k => lunes + k);
}
export interface TdCuboW {
  semana: number;
  dias: number[];
  /** La tabla B:D (CD, SKU, FRC Día) de esa semana. */
  porCdSku: { cd: string; sku: Dato; valor: number }[];
  /** La lista F:I: cada día con todas las filas de B:D. */
  plana: FilaPlana[];
  /** O1 = total de la tabla por CD × 6; P1 = suma de la lista; Q1 = O1 − P1. */
  totalPorSeis: number;
  sumaLista: number;
}
export function tdCuboW(c: ColumnasForecast, semana: number): TdCuboW {
  const t = TABLAS_FORECAST.find(x => x.id === 'cubo-cd-sku')!;
  const r = calcularTabla(fuenteCubo(c), t, { ...t.filtros, Semana: { solo: [semana] } }, c.ordenExcel?.[t.id]);
  const porCdSku = r.filas.map(f => ({ cd: String(f.etiquetas[0]), sku: f.etiquetas[1] as Dato, valor: f.valor }));
  const dias = diasDeSemanaCubo(c, semana);
  const plana = dias.flatMap(fecha => porCdSku.map(x => ({ fecha, cd: x.cd, sku: x.sku, valor: x.valor })));
  return { semana, dias, porCdSku, plana, totalPorSeis: r.total * 6, sumaLista: plana.reduce((s, x) => s + x.valor, 0) };
}

/** Lo que Base Datos dice de un CD (Regional, Centro) y de un SKU (Descripción), para los que el forecast no tenía. */
export interface MaestrosForecast {
  centro(cod: string): [string, string] | null;
  descripcion(sku: Dato): string | null;
}
/**
 * Pega la lista de TD Cubo W al final de FRC Día, como la jefa: los 6 días de la semana quedan con esas filas (si ya
 * estaban, se reemplazan). Regional, Centro y Descripción salen de lo que ya trae FRC Día o de Base Datos.
 */
export function pasarSemanaAFrc(c: ColumnasForecast, td: TdCuboW, maestros?: MaestrosForecast, archivo = c.origen.cubo): ColumnasForecast {
  const dias = new Set(td.dias);
  const r: ColumnasForecast = { ...c, fecha: [], cod: [], sku: [], valor: [], cods: [...c.cods], skus: [...c.skus], centros: { ...c.centros }, descripciones: { ...c.descripciones }, semanas: { ...c.semanas }, origen: { ...c.origen } };
  for (let i = 0; i < c.fecha.length; i++) {
    if (dias.has(c.fecha[i])) continue;
    r.fecha.push(c.fecha[i]); r.cod.push(c.cod[i]); r.sku.push(c.sku[i]); r.valor.push(c.valor[i]);
  }
  const posCod = new Map(r.cods.map((x, i) => [x, i]));
  const posSku = new Map(r.skus.map((x, i) => [String(x), i]));
  for (const f of td.plana) {
    let pc = posCod.get(f.cd);
    if (pc === undefined) { pc = r.cods.length; r.cods.push(f.cd); posCod.set(f.cd, pc); }
    let ps = posSku.get(String(f.sku));
    if (ps === undefined) { ps = r.skus.length; r.skus.push(f.sku); posSku.set(String(f.sku), ps); }
    r.fecha.push(f.fecha); r.cod.push(pc); r.sku.push(ps); r.valor.push(f.valor);
    if (!r.centros[f.cd]) { const m = maestros?.centro(f.cd); if (m) r.centros[f.cd] = m; }
    if (r.descripciones[String(f.sku)] === undefined) { const m = maestros?.descripcion(f.sku); if (m) r.descripciones[String(f.sku)] = m; }
  }
  for (const d of td.dias) r.semanas[String(d)] = td.semana;
  r.origen.frc = archivo ? `${archivo} (semana ${td.semana})` : `CuboW semana ${td.semana}`;
  return r;
}

// ---------- FRC Semanal para el Inventario ----------

/**
 * La tabla «FRC Semanal» que la jefa pega en la hoja Tránsitos del 1.1 (TablaDinámica5 de FRC Día): suma de Forecast
 * Día por Semana y Llave 3 (Cód. & SKU & Semana). Va al Inventario como la tabla de la jefa «frc_semanal»
 * (formatos-carga.ts), con el lunes de su semana, y de ahí salen el FRC W y el FRC de cada día. Solo las semanas que
 * empiezan desde «desde» (las anteriores ya quedaron en el historial del inventario). null si no hay ninguna.
 * Como esa tabla dinámica filtra el Año (el del libro), una semana que cruza de año suma solo los días del año de su
 * lunes: el 28/12/2026 el 3.1 trae de FRC W los 4 días de diciembre de la semana 53 (4 × hl ÷ 6), sin el 1 y el 2 de
 * enero de 2027, en sus 1.252 llaves.
 */
export function frcSemanalDe(c: ColumnasForecast, desde: number): ColumnasComplemento | null {
  const inicio = lunesDe(desde);
  const suma = new Map<string, { lunes: number; valor: number }>();
  for (let i = 0; i < c.fecha.length; i++) {
    const dia = c.fecha[i];
    if (dia < inicio) continue;
    const lunes = lunesDe(dia);
    if (anoDe(dia) !== anoDe(lunes)) continue;
    const clave = `${c.cods[c.cod[i]]}${c.skus[c.sku[i]]}${semanaDe(c, dia)}`;
    const x = suma.get(clave);
    if (!x) suma.set(clave, { lunes, valor: c.valor[i] });
    else { x.valor += c.valor[i]; if (lunes < x.lunes) x.lunes = lunes; }
  }
  if (!suma.size) return null;
  const r: ColumnasComplemento = { tipo: 'frc_semanal', version: 1, fecha: [], clave: [], valor: [] };
  for (const [clave, x] of [...suma].sort((a, b) => a[1].lunes - b[1].lunes)) { r.fecha.push(x.lunes); r.clave.push(clave); r.valor.push(x.valor); }
  return r;
}

/**
 * El FRC Día para el Inventario: Forecast Día por Cód. & SKU y fecha, que es lo que busca la columna FRC del 1.1
 * (BUSCARV de Ce.&Material&Fecha en FRC Día; vale la primera fila de cada llave). Va al Inventario como «frc_dia»
 * (formatos-carga.ts), con todos los días desde «desde»: el Excel recalcula también los días pasados cuando cambia el
 * forecast. null si no hay ninguno.
 */
export function frcDiaDe(c: ColumnasForecast, desde: number): ColumnasComplemento | null {
  const r: ColumnasComplemento = { tipo: 'frc_dia', version: 1, fecha: [], clave: [], valor: [] };
  const vistas = new Set<string>();
  for (let i = 0; i < c.fecha.length; i++) {
    const dia = c.fecha[i];
    if (dia < desde) continue;
    const clave = `${c.cods[c.cod[i]]}${c.skus[c.sku[i]]}`;
    const k = `${clave}|${dia}`;
    if (!clave || vistas.has(k)) continue;
    vistas.add(k);
    r.fecha.push(dia); r.clave.push(clave); r.valor.push(Number.isFinite(c.valor[i]) ? c.valor[i] : 0);
  }
  return r.fecha.length ? r : null;
}

// IF (Índice de Frescura por almacén): el archivo que manda cada CD con sus lotes (CD, producto, cantidad en unidades y
// fecha de vencimiento). La jefa los recibía uno por uno y los pegaba en su «2. Data IF» (hoja Data, 41 columnas); aquí
// se suben todos los de un día de una vez, se guardan juntos por día y se calculan sus columnas con Base Datos.
//
// Los CD no mandan el mismo formato: unos traen «CODIGO CD, CODIGO PRODUCTO, CANTIDAD, FECHA DE VENCIMIENTO» (y dos
// columnas de correos, que no se guardan) y otros los títulos en inglés («distribution_center_code»,
// «origin_distribution_center_code», «product_short_code», «stock_quantity(_sku)», «expiration_date», «due_date»).
// Apartadó manda un .xlsm con más hojas: se toma la que tiene esos títulos («IndiceFrescuraAlmacen»).
//
// Reglas de la Data IF de la jefa (comprobadas con su Data del 30/10/2026):
// - Días Vencimiento = Fecha Vencimiento − Fecha envío información.
// - Rango Días 1: Vencido (menos de 0), «0» (vence ese día), 0-15 (1 a 14), 15-30 (15 a 29), 30-35 (30 a 34),
//   35-45 (35 a 45), 45-60 (46 a 59), 60-90 (60 a 89) y >90 (90 o más).
// - Hectolitros = Cantidad × HL por unidad; Cajas = Cantidad ÷ Factor (de la hoja Fuente de Base Datos).
import type { EntradaZip } from './zip.ts';
import { EXCEL_CORTADO, entradasZip, recorrerTexto } from './zip.ts';
import { compartidos, hojasDelLibro } from './inventario-excel.ts';
import { LectorHoja } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';
import { DEMASIADO_PESADO, MAX_SHEETJS, filasSheetJs, libroSheetJs, mensajeSheetJs, pesoSheetJs } from './hoja-sheetjs.ts';
import { hojasBaseDatos, maestrosBaseDatos } from './base-datos.ts';
import type { ColumnasBaseDatos } from './base-datos.ts';

export const MAX_FILAS_IF = 3_000_000;
const normal = (v: unknown) => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();

/** Títulos con que se reconoce cada columna (sin tildes ni mayúsculas). */
export const TITULOS_IF = {
  cd: ['codigo cd', 'codigo_cd', 'distribution_center_code', 'origin_distribution_center_code', 'cd', 'centro'],
  material: ['codigo producto', 'codigo_producto', 'product_short_code', 'codigo material', 'material', 'sku'],
  cantidad: ['cantidad', 'stock_quantity', 'stock_quantity_sku', 'stock'],
  vencimiento: ['fecha de vencimiento', 'fecha vencimiento', 'expiration_date', 'due_date', 'vencimiento'],
} as const;
type CampoIf = keyof typeof TITULOS_IF;
const CAMPOS: readonly CampoIf[] = ['cd', 'material', 'cantidad', 'vencimiento'];

/** Las columnas de una fila de títulos, o null si no es la del IF. */
export function columnasIf(titulos: readonly unknown[]): Record<CampoIf, number> | null {
  const t = titulos.map(normal);
  const r = {} as Record<CampoIf, number>;
  for (const c of CAMPOS) {
    const i = t.findIndex(x => (TITULOS_IF[c] as readonly string[]).includes(x));
    if (i < 0) return null;
    r[c] = i;
  }
  return r;
}

/** Día de Excel de una fecha: número de Excel, «AAAA-MM-DD», «DD/MM/AAAA» o «DD-MM-AAAA» (con hora o sin ella). */
export function diaIf(v: unknown): number | null {
  if (typeof v === 'number') return Number.isFinite(v) && v > 20000 && v < 80000 ? Math.floor(v) : null;
  const t = String(v ?? '').trim();
  if (!t) return null;
  if (/^\d{5}(\.\d+)?$/.test(t)) return diaIf(Number(t));
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  let a: number, mes: number, d: number;
  if (m) [a, mes, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  else {
    m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})/.exec(t);
    if (!m) return null;
    [d, mes, a] = [Number(m[1]), Number(m[2]), Number(m[3])];
    if (a < 100) a += 2000;
  }
  if (mes < 1 || mes > 12 || d < 1 || d > 31) return null;
  const ms = Date.UTC(a, mes - 1, d);
  if (new Date(ms).getUTCDate() !== d) return null;
  return Math.round(ms / 86_400_000) + 25_569;
}
const cifra = (v: unknown): number | null => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const t = String(v ?? '').trim().replace(/\s/g, '');
  if (!t) return null;
  // «1.440» y «1,440» son miles; «1.234,5» o «1,234.5»: el último separador es el decimal.
  const n = Number(/^-?\d{1,3}([.,]\d{3})+$/.test(t) ? t.replace(/[.,]/g, '') : /,\d{1,2}$/.test(t) ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
};
const codigo = (v: unknown) => (typeof v === 'number' ? String(Math.round(v)) : String(v ?? '').trim()).toUpperCase();

/** Un lote del archivo de un CD. */
export interface RegistroIf { cd: string; material: string; cantidad: number; vencimiento: number }
export interface LecturaIf {
  archivo: string; hoja: string;
  registros: RegistroIf[];
  /** Los CD que trae (normalmente uno; Valledupar trae AV12, AV36 y AV38). */
  cds: string[];
  /** Filas con datos que no se pueden usar (sin CD, producto, cantidad o fecha válida). */
  descartadas: number; ejemplos: string[];
  /**
   * La cantidad viene en cajas, no en unidades: el título es «stock_quantity_sku» (Caucasia, 14/12/2026; con el factor
   * de Base Datos da 5.987 HL, como su inventario de 6.604, y tal cual daba 378). Se pasa a unidades al guardar.
   */
  enCajas: boolean;
}

/** Lee las filas de una hoja (la primera fila con los títulos del IF, en sus 10 primeras filas). */
export function leerFilasIf(filas: readonly (readonly ValorCelda[])[], archivo: string, hoja: string): LecturaIf | null {
  let inicio = -1, col: Record<CampoIf, number> | null = null;
  for (let f = 0; f < Math.min(10, filas.length) && !col; f++) { col = columnasIf(filas[f] ?? []); if (col) inicio = f; }
  if (!col) return null;
  const r: LecturaIf = { archivo, hoja, registros: [], cds: [], descartadas: 0, ejemplos: [], enCajas: normal(filas[inicio][col.cantidad]) === 'stock_quantity_sku' };
  const cds = new Set<string>();
  for (let f = inicio + 1; f < filas.length; f++) {
    const v = filas[f] ?? [];
    const crudos = CAMPOS.map(c => v[col[c]]);
    if (crudos.every(x => x === null || x === undefined || String(x).trim() === '')) continue;
    const cd = codigo(crudos[0]), material = codigo(crudos[1]), cantidad = cifra(crudos[2]), vencimiento = diaIf(crudos[3]);
    if (!cd || !material || cantidad === null || vencimiento === null) {
      r.descartadas++;
      if (r.ejemplos.length < 5) r.ejemplos.push(`Fila ${f + 1}: ${!cd ? 'sin CD' : !material ? 'sin producto' : cantidad === null ? 'cantidad no válida' : 'fecha de vencimiento no válida'}`);
      continue;
    }
    cds.add(cd);
    r.registros.push({ cd, material, cantidad, vencimiento });
  }
  r.cds = [...cds].sort();
  return r;
}

/**
 * Lee el archivo de un CD (.xlsx o .xlsm) sin abrir el libro entero: busca la hoja con los títulos del IF (primero
 * «IndiceFrescuraAlmacen») y recorre solo esa, solo hasta la última columna que usa. Un .xls o un .xlsb se lee con
 * SheetJS (leerIfConSheetJs).
 */
export async function leerArchivoIf(archivo: Blob, nombre: string): Promise<LecturaIf> {
  let partes: Map<string, EntradaZip> | null;
  try { partes = new Map((await entradasZip(archivo)).map(e => [e.nombre, e])); }
  catch (error) {
    // Bajado a medias (le falta el final): no es el formato, hay que volver a bajarlo.
    if ((error as Error).message === EXCEL_CORTADO) throw new Error(`«${nombre}»: ${EXCEL_CORTADO}`);
    partes = null;
  }
  // .xls (Excel 97-2003, o la tabla que SAP guarda como .xls) y .xlsb (binario) no traen xl/workbook.xml.
  if (!partes?.has('xl/workbook.xml')) return leerIfConSheetJs(archivo, nombre, partes);
  const hojas = await hojasDelLibro(archivo, partes);
  const textos = await compartidos(archivo, partes);
  const orden = [...hojas.entries()].sort(([a], [b]) => Number(b === 'indicefrescuraalmacen') - Number(a === 'indicefrescuraalmacen'));
  for (const [hoja, parte] of orden) {
    const filas: ValorCelda[][] = [];
    let titulos: Record<CampoIf, number> | null = null, buscando = true;
    const lector = new LectorHoja(textos, (n, v) => {
      if (buscando) {
        filas.push([...v]);
        titulos = columnasIf(v);
        if (titulos || filas.length >= 10) buscando = false;
        return;
      }
      if (titulos) filas.push([...v]);
    }, 40);
    await recorrerTexto(archivo, parte, t => lector.agregar(t));
    const r = leerFilasIf(filas, nombre, hoja);
    if (r) return r;
  }
  throw new Error(`«${nombre}» no trae la hoja del IF (con CODIGO CD, CODIGO PRODUCTO, CANTIDAD y FECHA DE VENCIMIENTO).`);
}

/**
 * Un .xls o .xlsb, con SheetJS: primero solo la hoja «IndiceFrescuraAlmacen» (en un .xlsb las demás no se abren; en el
 * libro de Apartadó son enormes) y, si no está o no trae los títulos, todas. Un .xls siempre se abre entero.
 */
async function leerIfConSheetJs(archivo: Blob, nombre: string, partes: Map<string, EntradaZip> | null): Promise<LecturaIf> {
  // Un .xls (o texto) se abre entero: muy pesado congela o tumba la página.
  if (!partes?.size && archivo.size > MAX_SHEETJS) throw new Error(`«${nombre}» ${DEMASIADO_PESADO}`);
  const datos = new Uint8Array(await archivo.arrayBuffer());
  for (const solo of [['IndiceFrescuraAlmacen'], undefined]) {
    // En un .xlsb la primera vuelta abre solo la hoja del IF; abrir todas solo si no pesan demasiado.
    if (!solo && partes?.size && pesoSheetJs(archivo, partes) > MAX_SHEETJS) {
      throw new Error(`«${nombre}» no trae la hoja «IndiceFrescuraAlmacen» y ${DEMASIADO_PESADO.replace('es muy pesado', 'es muy pesado para revisar todas sus hojas')}`);
    }
    let libro: ReturnType<typeof libroSheetJs>;
    try { libro = libroSheetJs(datos, solo, true); }
    catch (error) {
      const m = mensajeSheetJs(error);
      throw new Error(m !== (error as Error)?.message ? `«${nombre}»: ${m}` : `«${nombre}» no es un Excel que la app pueda leer (.xlsx, .xlsm, .xls o .xlsb): ábrelo y guárdalo como «Libro de Excel» (.xlsx).`);
    }
    const leidas = libro.SheetNames.filter(h => libro.Sheets[h]).sort((a, b) => Number(normal(b) === 'indicefrescuraalmacen') - Number(normal(a) === 'indicefrescuraalmacen'));
    for (const hoja of leidas) {
      const filas: ValorCelda[][] = [];
      let titulos = false;
      filasSheetJs(libro.Sheets[hoja], 40, (_n, v) => {
        filas.push([...v]);
        if (!titulos) { titulos = !!columnasIf(v); if (!titulos && filas.length >= 10) return false; }
      });
      const r = leerFilasIf(filas, nombre, normal(hoja));
      if (r) return r;
    }
    if (leidas.length === libro.SheetNames.length) break;
  }
  throw new Error(`«${nombre}» no trae la hoja del IF (con CODIGO CD, CODIGO PRODUCTO, CANTIDAD y FECHA DE VENCIMIENTO).`);
}

// ---------- Guardado (en columnas, un día por carga) ----------

/** Los lotes guardados: fecha = día de envío de la información (el que se eligió al subir). */
export interface ColumnasIf {
  tipo: 'if_cd'; version: 1;
  fecha: number[]; cantidad: number[]; vencimiento: number[];
  cd: number[]; cds: string[];
  material: number[]; materiales: string[];
  archivo: number[]; archivos: string[];
}
export const ESQUEMA_IF = {
  filas: ['fecha', 'cantidad', 'vencimiento'],
  indices: { cd: 'cds', material: 'materiales', archivo: 'archivos' },
} as const;

export function validarColumnasIf(datos: unknown): string | null {
  const d = datos as Partial<ColumnasIf> | null;
  if (!d || d.tipo !== 'if_cd' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_IF) return 'Las columnas no son válidas.';
  const numeros = (a: unknown) => Array.isArray(a) && a.length === n && a.every(x => typeof x === 'number' && Number.isFinite(x));
  if (!numeros(d.fecha) || !d.fecha!.every(x => Number.isInteger(x) && x > 20000 && x < 80000)) return 'Las fechas no son válidas.';
  if (!numeros(d.cantidad)) return 'Las cantidades no son válidas.';
  if (!numeros(d.vencimiento) || !d.vencimiento!.every(Number.isInteger)) return 'Las fechas de vencimiento no son válidas.';
  for (const [col, lista] of Object.entries(ESQUEMA_IF.indices) as [keyof ColumnasIf, keyof ColumnasIf][]) {
    const valores = d[lista] as unknown, idx = d[col] as unknown;
    if (!Array.isArray(valores) || !valores.every(v => typeof v === 'string' && v.length <= 200)) return `La lista ${String(lista)} no es válida.`;
    if (!Array.isArray(idx) || idx.length !== n || !idx.every(i => Number.isInteger(i) && i >= 0 && i < valores.length)) return `La columna ${String(col)} no es válida.`;
  }
  return null;
}

/**
 * Las cantidades en unidades: si el archivo las trae en cajas (enCajas), se multiplican por el factor del producto en
 * Base Datos. Devuelve también cuántos lotes quedaron como venían por no tener factor.
 */
export function enUnidades(l: LecturaIf, factor: (material: string) => number | undefined): { registros: RegistroIf[]; sinFactor: number } {
  if (!l.enCajas) return { registros: l.registros, sinFactor: 0 };
  let sinFactor = 0;
  const registros = l.registros.map(r => { const f = factor(r.material); if (!f) { sinFactor++; return r; } return { ...r, cantidad: r.cantidad * f }; });
  return { registros, sinFactor };
}

/** Los lotes de un día en columnas (los archivos con su nombre, para saber de dónde salió cada uno). */
export function columnasDeDia(dia: number, lecturas: readonly { archivo: string; registros: readonly RegistroIf[] }[]): ColumnasIf {
  const c: ColumnasIf = { tipo: 'if_cd', version: 1, fecha: [], cantidad: [], vencimiento: [], cd: [], cds: [], material: [], materiales: [], archivo: [], archivos: [] };
  const idx = (lista: string[], mapa: Map<string, number>, v: string) => { let i = mapa.get(v); if (i === undefined) { i = lista.length; lista.push(v); mapa.set(v, i); } return i; };
  const mc = new Map<string, number>(), mm = new Map<string, number>(), ma = new Map<string, number>();
  for (const l of lecturas) {
    const a = idx(c.archivos, ma, l.archivo.slice(0, 200));
    for (const r of l.registros) {
      c.fecha.push(dia); c.cantidad.push(r.cantidad); c.vencimiento.push(r.vencimiento);
      c.cd.push(idx(c.cds, mc, r.cd)); c.material.push(idx(c.materiales, mm, r.material)); c.archivo.push(a);
    }
  }
  return c;
}

/** Los lotes de un día ya guardados, por archivo (para juntarlos con los que se suben ese mismo día). */
export function lecturasDelDia(c: ColumnasIf | null, dia: number): { archivo: string; registros: RegistroIf[] }[] {
  if (!c) return [];
  const por = new Map<string, RegistroIf[]>();
  for (let i = 0; i < c.fecha.length; i++) {
    if (c.fecha[i] !== dia) continue;
    const a = c.archivos[c.archivo[i]];
    let l = por.get(a); if (!l) { l = []; por.set(a, l); }
    l.push({ cd: c.cds[c.cd[i]], material: c.materiales[c.material[i]], cantidad: c.cantidad[i], vencimiento: c.vencimiento[i] });
  }
  return [...por].map(([archivo, registros]) => ({ archivo, registros }));
}

/**
 * Lo que se guarda para el día: lo nuevo y, de lo ya guardado ese día, los CD que no vienen en lo nuevo (así se pueden
 * subir los CD en varias tandas). Un CD que se vuelve a subir reemplaza al anterior de ese día.
 */
export function juntarDia(guardado: readonly { archivo: string; registros: readonly RegistroIf[] }[], nuevo: readonly { archivo: string; registros: readonly RegistroIf[] }[]) {
  const cdsNuevos = new Set(nuevo.flatMap(l => l.registros.map(r => r.cd)));
  const quedan = guardado.map(l => ({ archivo: l.archivo, registros: l.registros.filter(r => !cdsNuevos.has(r.cd)) })).filter(l => l.registros.length);
  return [...quedan, ...nuevo];
}

// ---------- Cálculos (como la Data IF de la jefa) ----------

export const RANGOS_IF = ['Vencido', '0', '0-15 Dias', '15-30 Dias', '30-35 Dias', '35-45 Dias', '45-60 Dias', '60-90 Dias', '>90 Dias'] as const;
export type RangoIf = typeof RANGOS_IF[number];
/** Rango Días 1 de la Data IF según los días que faltan para el vencimiento. */
export function rangoIf(dias: number): RangoIf {
  if (dias < 0) return 'Vencido';
  if (dias === 0) return '0';
  if (dias < 15) return '0-15 Dias';
  if (dias < 30) return '15-30 Dias';
  if (dias < 35) return '30-35 Dias';
  if (dias <= 45) return '35-45 Dias';
  if (dias < 60) return '45-60 Dias';
  if (dias < 90) return '60-90 Dias';
  return '>90 Dias';
}

export interface MaterialIf { descripcion: string; linea: string; categoria: string; factor: number; hl: number; empaque: string; clase: string; vidaUtil: number | null; canal: string }
export interface CdIf { nombre: string; gerencia: string; logistica: string; ventas: string }
export interface MaestrosIf { material: Map<string, MaterialIf>; cd: Map<string, CdIf> }

/**
 * Lo que la Data IF busca en Base Datos: de la hoja Fuente, por IdMaterial (columna A), Material, Categoria, Línea,
 * Factor, Empaque, ClaseEnvase, HL (por unidad), Vida Útil y Canal; y su tabla de CD (CD, Nombre CD, Sociedad,
 * Gerencia, Resp. Logística, Resp. Ventas). El nombre corto del CD sale de la hoja CDs.
 */
export function maestrosIf(base: ColumnasBaseDatos | null | undefined): MaestrosIf {
  const r: MaestrosIf = { material: new Map(), cd: new Map() };
  const fuente = hojasBaseDatos(base).find(h => normal(h.nombre) === 'fuente');
  if (!fuente || !fuente.filas.length) return r;
  const titulos = fuente.filas[0].valores.map(normal);
  const col = (n: string, desde = 0) => titulos.indexOf(n, desde);
  const c = { id: col('idmaterial'), mat: col('material'), cat: col('categoria'), lin: col('linea'), fac: col('factor'), emp: col('empaque'), cla: col('claseenvase'), hl: col('hl'), vida: col('vida util'), can: col('canal') };
  const gerencia = col('gerencia');
  const texto = (v: unknown) => (v === null || v === undefined ? '' : String(v).trim());
  const num = (v: unknown) => { const n = typeof v === 'number' ? v : Number(texto(v)); return Number.isFinite(n) ? n : 0; };
  for (const { valores: v } of fuente.filas.slice(1)) {
    const id = codigo(v[c.id]);
    if (id && !r.material.has(id)) {
      r.material.set(id, {
        descripcion: texto(v[c.mat]), categoria: texto(v[c.cat]), linea: texto(v[c.lin]), factor: num(v[c.fac]), hl: num(v[c.hl]),
        empaque: texto(v[c.emp]), clase: texto(v[c.cla]), vidaUtil: c.vida >= 0 && num(v[c.vida]) > 0 ? num(v[c.vida]) : null, canal: texto(v[c.can]),
      });
    }
    if (gerencia >= 3) {
      const cd = codigo(v[gerencia - 3]);
      if (cd && !r.cd.has(cd)) r.cd.set(cd, { nombre: texto(v[gerencia - 2]).replace(/^CD\s+/i, ''), gerencia: texto(v[gerencia]), logistica: texto(v[gerencia + 1]), ventas: texto(v[gerencia + 2]) });
    }
  }
  // El nombre del CD como lo escribe la Data IF («Turbaco»): el de la hoja CDs.
  const centros = maestrosBaseDatos(base)?.centro;
  if (centros) for (const [k, x] of centros) {
    const cd = k.toUpperCase();
    const antes = r.cd.get(cd);
    if (x.cd) r.cd.set(cd, { nombre: x.cd, gerencia: antes?.gerencia || x.gerencia, logistica: antes?.logistica ?? '', ventas: antes?.ventas ?? '' });
  }
  return r;
}

/** Un lote con las columnas calculadas de la Data IF. */
export interface FilaIf {
  fecha: number; cd: string; nombreCd: string; gerencia: string; logistica: string; ventas: string;
  material: string; descripcion: string; linea: string; empaque: string; clase: string; canal: string;
  cantidad: number; vencimiento: number; dias: number; rango: RangoIf;
  factor: number; hlUnidad: number; hl: number; cajas: number; vidaUtil: number | null; archivo: string;
}
export function filasIf(c: ColumnasIf, m: MaestrosIf): FilaIf[] {
  const r: FilaIf[] = [];
  for (let i = 0; i < c.fecha.length; i++) {
    const cd = c.cds[c.cd[i]], material = c.materiales[c.material[i]];
    const x = m.material.get(material), y = m.cd.get(cd);
    const cantidad = c.cantidad[i], dias = c.vencimiento[i] - c.fecha[i];
    r.push({
      fecha: c.fecha[i], cd, nombreCd: y?.nombre || cd, gerencia: y?.gerencia ?? '', logistica: y?.logistica ?? '', ventas: y?.ventas ?? '',
      material, descripcion: x?.descripcion ?? '', linea: x?.linea ?? '', empaque: x?.empaque ?? '', clase: x?.clase ?? '', canal: x?.canal ?? '',
      cantidad, vencimiento: c.vencimiento[i], dias, rango: rangoIf(dias),
      factor: x?.factor ?? 0, hlUnidad: x?.hl ?? 0, hl: cantidad * (x?.hl ?? 0), cajas: x?.factor ? cantidad / x.factor : 0, vidaUtil: x?.vidaUtil ?? null,
      archivo: c.archivos[c.archivo[i]],
    });
  }
  return r;
}

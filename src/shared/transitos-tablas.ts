// Tablas de la hoja "Tránsitos" del Excel de datos del ZEXI (Carga de datos → Tránsitos), tal como vienen: TMS CD,
// TMS D+1, TMS Plantas, FRC Semanal, Venta, No Show, SO, DOI (Min/Máx/TGT), No Show MTD, SO MTD, Bajas YTD, Focos,
// Focos SAI y los portafolios. Cada bloque son columnas seguidas con encabezado en la fila 3 (y título en la fila 1).
// El bloque ZLTIC (lo que va en camino) se guarda aparte (transitos.ts).
// Se guardan fila por fila con su fecha (la de la columna "Fecha" del bloque, o 0 si el bloque no tiene fecha): así una
// carga nueva reemplaza los días que trae (sin duplicar) y las tablas sin fecha se reemplazan con la más reciente.
import type { ValorCelda } from './hoja-xml.ts';
import { correctorFechas } from './fecha-volteada.ts';
import { diaDeIso, isoDeDia } from './t1.ts';

export const MAX_COLUMNAS_TABLA = 8;
export const MAX_FILAS_TABLAS = 600_000;
const COLUMNAS = Array.from({ length: MAX_COLUMNAS_TABLA }, (_, i) => `c${i}` as const);
type Col = (typeof COLUMNAS)[number];

/**
 * Filas de todas las tablas juntas; "bloques" guarda, por tabla, su título y sus encabezados (JSON). "estilo": en los
 * bloques sin fecha (Focos, Focos SAI, DOI, portafolio), el fondo y la negrita de cada celda como en el Excel (JSON con
 * un código por columna: «FFFF00», «FFFF00*» o «*»), o null.
 */
export type ColumnasTablasTransitos = { tipo: 'transitos_tablas'; version: 1; fecha: number[]; bloque: number[]; bloques: string[]; estilo?: (string | null)[] } & Record<Col, (string | number | null)[]>;
export const ESQUEMA_TABLAS_TRANSITOS = { filas: ['fecha', ...COLUMNAS, 'estilo'], indices: { bloque: 'bloques' } };

/** Bloques pequeños sin fecha a los que se les guarda el fondo y la negrita de cada celda (como se ven en el Excel). */
const BLOQUES_CON_FORMATO = new Set(['Focos', 'Focos SAI', 'DOI (Min, Máx, TGT)', 'Portafolio por gerencia', 'Portafolio por CD']);

export interface DefinicionBloque { titulo: string; columnas: string[]; orden?: number }
const texto = (v: unknown) => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const limpio = (v: unknown) => String(v ?? '').replace(/\s+/g, ' ').trim();

/**
 * Los bloques que la app busca por su nombre (formato-sap.ts y las vistas) se reconocen por el título de su columna de
 * llave, aunque la jefa les cambie el título de la fila 1: el 09/12/2026 «TMS CD» pasó a llamarse «TMS DRY».
 */
const POR_LLAVE: Readonly<Record<string, string>> = { 'llave tms': 'TMS CD', 'llave tms plantas': 'TMS Plantas', 'llave tms+1': 'TMS D+1' };

/** Nombre de un bloque: el fijo de los que se buscan por nombre, su título de la fila 1 o uno según sus encabezados. */
export function nombreBloque(titulo: string, columnas: readonly string[]): string {
  const c = columnas.map(texto);
  const fijo = c.map(x => POR_LLAVE[x]).find(x => x !== undefined);
  if (fijo) return fijo;
  if (titulo) return titulo;
  if (c.includes('focos sai')) return 'Focos SAI';
  if (c.includes('focos')) return 'Focos';
  if (c.some(x => x.includes('min doi'))) return 'DOI (Min, Máx, TGT)';
  if (c.includes('bps') && c.includes('nombre cd')) return 'Portafolio por CD';
  if (c.includes('bps')) return 'Portafolio por gerencia';
  return columnas.join(' · ');
}

/** «corregidas»: fechas con el día y el mes volteados que se corrigieron (fecha-volteada.ts). */
export interface LecturaTablas { columnas: ColumnasTablasTransitos; filas: number; tablas: { nombre: string; filas: number; desde: number | null; hasta: number | null; corregidas: number }[] }

/** El día de Excel de la celda de fecha: número, o texto dd/mm/aaaa (como se escribe en Colombia); si no, 0. */
function diaDeCelda(f: ValorCelda | undefined): number {
  if (typeof f === 'number') return Number.isFinite(f) && f > 0 ? Math.floor(f) : 0;
  const m = typeof f === 'string' ? /^\s*(\d{1,2})\/(\d{1,2})\/(\d{4})\s*$/.exec(f) : null;
  if (!m) return 0;
  const iso = `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  const d = diaDeIso(iso);
  return Number.isFinite(d) && d > 0 && isoDeDia(d) === iso ? d : 0;
}

/**
 * Arma las tablas con las filas de la hoja (las entrega LectorHoja): fila 1 = títulos, fila 3 = encabezados. Con
 * formato (el de formatosLibro) guarda también el fondo y la negrita de las celdas de los bloques sin fecha. «hoy»
 * (por defecto, el de hoy) acota la corrección de fechas volteadas (fecha-volteada.ts).
 */
export function armadorTablasTransitos(formato?: (estilo: number) => string | null, hoy?: number) {
  const c = { tipo: 'transitos_tablas', version: 1, fecha: [], bloque: [], bloques: [], ...Object.fromEntries(COLUMNAS.map(k => [k, []])) } as unknown as ColumnasTablasTransitos;
  let titulos: readonly ValorCelda[] = [];
  let bloques: { desde: number; hasta: number; colFecha: number; indice: number; nombre: string; filas: number; min: number | null; max: number | null; fechas: ReturnType<typeof correctorFechas> }[] | null = null;

  const estilos: (string | null)[] = [];
  function agregar(fila: number, v: readonly ValorCelda[], estilosFila: readonly number[] = []) {
    if (fila === 1) { titulos = [...v]; return; }
    if (!bloques) {
      if (fila !== 3) return;
      bloques = [];
      let actual: { desde: number; hasta: number } | null = null;
      const rangos: { desde: number; hasta: number }[] = [];
      v.forEach((h, i) => {
        if (h !== null && limpio(h) !== '') { if (!actual) { actual = { desde: i, hasta: i }; rangos.push(actual); } actual.hasta = i; }
        else actual = null;
      });
      for (const r of rangos) {
        const columnas = v.slice(r.desde, Math.min(r.hasta, r.desde + MAX_COLUMNAS_TABLA - 1) + 1).map(limpio);
        const titulo = limpio(titulos.slice(r.desde, r.hasta + 1).find(t => t !== null && limpio(t) !== ''));
        // ZLTIC (lo que va en camino) se guarda aparte, con su CD y material.
        if (texto(titulo) === 'zltic' || columnas.map(texto).includes('llave transitos')) continue;
        const nombre = nombreBloque(titulo, columnas);
        const colFecha = columnas.findIndex(x => texto(x).startsWith('fecha'));
        const definicion: DefinicionBloque = { titulo: nombre, columnas, orden: r.desde };
        c.bloques.push(JSON.stringify(definicion));
        bloques.push({ ...r, colFecha, indice: c.bloques.length - 1, nombre, filas: 0, min: null, max: null, fechas: correctorFechas(hoy) });
      }
      return;
    }
    for (const b of bloques) {
      const valores = v.slice(b.desde, b.desde + MAX_COLUMNAS_TABLA).slice(0, b.hasta - b.desde + 1);
      if (!valores.some(x => x !== null && x !== '')) continue;
      if (c.fecha.length >= MAX_FILAS_TABLAS) throw new Error('La hoja Tránsitos tiene demasiadas filas.');
      // La fecha como texto (dd/mm/aaaa) o volteada al pegar se corrige; la celda queda con el día corregido.
      const f = b.colFecha >= 0 ? valores[b.colFecha] : null;
      const leido = diaDeCelda(f);
      const dia = leido ? b.fechas.dia(leido) : 0;
      if (dia && (dia !== leido || typeof f !== 'number')) valores[b.colFecha] = dia;
      c.fecha.push(dia);
      c.bloque.push(b.indice);
      const codigos = formato && BLOQUES_CON_FORMATO.has(b.nombre) ? valores.map((_, i) => formato(estilosFila[b.desde + i] ?? 0)) : [];
      estilos.push(codigos.some(x => x) ? JSON.stringify(codigos) : null);
      COLUMNAS.forEach((k, i) => {
        const x = valores[i];
        c[k].push(x === undefined || x === null || x === '' ? null : typeof x === 'number' ? (Math.round(x * 1e6) / 1e6 || 0) : typeof x === 'boolean' ? String(x) : limpio(x).slice(0, 200));
      });
      b.filas++;
      if (dia) { b.min = b.min === null ? dia : Math.min(b.min, dia); b.max = b.max === null ? dia : Math.max(b.max, dia); }
    }
  }
  function terminar(): LecturaTablas | null {
    if (!bloques || !c.fecha.length) return null;
    if (estilos.some(x => x)) c.estilo = estilos;
    return { columnas: c, filas: c.fecha.length, tablas: bloques.map(b => ({ nombre: b.nombre, filas: b.filas, desde: b.min, hasta: b.max, corregidas: b.fechas.corregidas })) };
  }
  return { agregar, terminar };
}

export function validarColumnasTablas(datos: unknown): string | null {
  const d = datos as Partial<ColumnasTablasTransitos> | null;
  if (!d || d.tipo !== 'transitos_tablas' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_TABLAS) return 'Las columnas no son válidas.';
  if (!Array.isArray(d.fecha) || !d.fecha.every(x => Number.isInteger(x) && x >= 0)) return 'Las fechas no son válidas.';
  if (!Array.isArray(d.bloques) || !d.bloques.every(b => typeof b === 'string' && b.length <= 2000)) return 'La lista de tablas no es válida.';
  if (!Array.isArray(d.bloque) || d.bloque.length !== n || !d.bloque.every(i => Number.isInteger(i) && i >= 0 && i < d.bloques!.length)) return 'La columna de tablas no es válida.';
  if (d.estilo !== undefined && (!Array.isArray(d.estilo) || d.estilo.length !== n || !d.estilo.every(x => x === null || (typeof x === 'string' && x.length <= 400)))) return 'La columna de formato no es válida.';
  for (const k of COLUMNAS) {
    const col = d[k];
    if (!Array.isArray(col) || col.length !== n || !col.every(x => x === null || (typeof x === 'number' && Number.isFinite(x)) || (typeof x === 'string' && x.length <= 200))) return `La columna ${k} no es válida.`;
  }
  return null;
}

/** Solo los días elegidos (las tablas sin fecha van en el día 0). */
export function tablasDeDias(c: ColumnasTablasTransitos, dias: ReadonlySet<number>): ColumnasTablasTransitos {
  const filas: number[] = [];
  c.fecha.forEach((d, i) => { if (dias.has(d)) filas.push(i); });
  const pos = new Map<number, number>();
  const bloques: string[] = [];
  const r = {
    tipo: 'transitos_tablas', version: 1, fecha: filas.map(i => c.fecha[i]),
    bloque: filas.map(i => { const b = c.bloque[i]; let p = pos.get(b); if (p === undefined) { p = bloques.length; bloques.push(c.bloques[b]); pos.set(b, p); } return p; }),
    bloques, ...Object.fromEntries(COLUMNAS.map(k => [k, filas.map(i => c[k][i])])),
    ...(c.estilo ? { estilo: filas.map(i => c.estilo![i] ?? null) } : {}),
  } as unknown as ColumnasTablasTransitos;
  return r;
}

export interface TablaTransitos { nombre: string; columnas: string[]; filas: { fecha: number; valores: (string | number | null)[]; estilos: (string | null)[] | null }[] }
/** Las tablas guardadas, cada una con sus filas (en el orden en que se guardaron, por fecha). */
export function tablasTransitos(c: ColumnasTablasTransitos): TablaTransitos[] {
  const tablas = new Map<string, TablaTransitos & { orden: number }>();
  // El nombre fijo también para lo guardado antes (un bloque «TMS DRY» se ve y se busca como TMS CD).
  const definiciones = c.bloques.map(b => { const d = JSON.parse(b) as DefinicionBloque; return { ...d, titulo: nombreBloque(d.titulo, d.columnas) }; });
  c.fecha.forEach((fecha, i) => {
    const def = definiciones[c.bloque[i]];
    let t = tablas.get(def.titulo);
    if (!t) { t = { nombre: def.titulo, columnas: def.columnas, filas: [], orden: def.orden ?? Infinity }; tablas.set(def.titulo, t); }
    const e = c.estilo?.[i];
    t.filas.push({ fecha, valores: def.columnas.map((_, k) => c[COLUMNAS[k]][i]), estilos: e ? JSON.parse(e) as (string | null)[] : null });
  });
  // En el orden de la hoja (de izquierda a derecha), aunque al juntar cargas las tablas sin fecha queden primero.
  return [...tablas.values()].sort((a, b) => a.orden - b.orden).map(({ orden: _, ...t }) => t);
}

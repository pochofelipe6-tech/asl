// «Base Datos.xlsx» (SharePoint, carpeta «4. Reportes Regional Norte»): el libro de maestros que la hoja ZEXI del
// «1.1. Datos ZEXI» consulta con BUSCARV. Se guarda entero (todas sus hojas, con su nombre, si están ocultas y el
// formato de número de cada celda) para verlo en Carga de datos → Base Datos. El inventario de SAP (formato-sap.ts)
// toma de aquí lo mismo que busca el Excel, con las mismas columnas:
//   · Fuente (por Material, columna A): Categoría (C), Factor (E), CC (F), Empaque (G) y Canal (Q).
//   · CDs (por Ce., columna B): Sociedad (C), Regional (D), CD (E) y Gerencia (F). La sociedad dice de qué archivo de
//     SAP sale cada centro (KOPPS o Bavaria).
//   · Producción SKUs (por Material, columna B): Producción (D); si no está, 0 (SI.ERROR).
//   · Semanas (por día, columna A): Semana (B).
// Todas las filas van en el día 0: un archivo nuevo reemplaza el anterior entero.
import type { EntradaZip } from './zip.ts';
import { recorrerTexto, textoEntrada } from './zip.ts';
import { LectorHoja, codigosNumero, textosCompartidos } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';

export const MAX_FILAS_BASE_DATOS = 200_000;
export const MAX_COLUMNAS_BASE_DATOS = 120;
/** Las hojas que dicen que el archivo es Base Datos (nombres sin tildes y en minúscula). */
export const HOJAS_BASE_DATOS = ['fuente', 'cds', 'semanas'] as const;

/** Cada hoja: nombre como en el Excel, si está oculta, cuántas columnas tiene y sus formatos de número (índice + 1 en «formato» de cada fila; 0 = General). */
export interface HojaBaseDatos { nombre: string; oculta: boolean; orden: number; columnas: number; formatos: string[] }
/**
 * Una fila por fila del Excel con datos: su hoja, su número de fila, sus celdas (JSON, desde la columna A) y el formato
 * de cada celda (JSON con índices de la lista de su hoja, o null si todas son General).
 */
export interface ColumnasBaseDatos {
  tipo: 'base_datos'; version: 1;
  fecha: number[]; fila: number[]; valores: string[]; formato: (string | null)[];
  hoja: number[]; hojas: string[];
}
export const ESQUEMA_BASE_DATOS = { filas: ['fecha', 'fila', 'valores', 'formato'], indices: { hoja: 'hojas' } } as const;

export function validarColumnasBaseDatos(datos: unknown): string | null {
  const d = datos as Partial<ColumnasBaseDatos> | null;
  if (!d || d.tipo !== 'base_datos' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_BASE_DATOS) return 'Las columnas no son válidas.';
  if (!Array.isArray(d.fecha) || !d.fecha.every(x => x === 0)) return 'Las fechas no son válidas.';
  if (!Array.isArray(d.fila) || d.fila.length !== n || !d.fila.every(x => Number.isInteger(x) && x > 0)) return 'Los números de fila no son válidos.';
  if (!Array.isArray(d.hojas) || !d.hojas.length || !d.hojas.every(h => typeof h === 'string' && h.length <= 20_000)) return 'La lista de hojas no es válida.';
  if (!Array.isArray(d.hoja) || d.hoja.length !== n || !d.hoja.every(i => Number.isInteger(i) && i >= 0 && i < d.hojas!.length)) return 'La columna de hojas no es válida.';
  if (!Array.isArray(d.valores) || d.valores.length !== n || !d.valores.every(x => typeof x === 'string' && x.length <= 40_000)) return 'Las celdas no son válidas.';
  if (!Array.isArray(d.formato) || d.formato.length !== n || !d.formato.every(x => x === null || (typeof x === 'string' && x.length <= 2000))) return 'Los formatos no son válidos.';
  return null;
}

export interface FilaBaseDatos { fila: number; valores: (string | number | null)[]; formatos: string[] }
export interface TablaBaseDatos extends HojaBaseDatos { filas: FilaBaseDatos[] }

/** Las hojas guardadas, en el orden del libro, con sus filas. */
export function hojasBaseDatos(c: ColumnasBaseDatos | null | undefined): TablaBaseDatos[] {
  if (!c) return [];
  const defs = c.hojas.map(h => JSON.parse(h) as HojaBaseDatos);
  const tablas = defs.map((d): TablaBaseDatos => ({ ...d, filas: [] }));
  for (let i = 0; i < c.fecha.length; i++) {
    const t = tablas[c.hoja[i]];
    const valores = JSON.parse(c.valores[i]) as (string | number | null)[];
    const f = c.formato[i] ? JSON.parse(c.formato[i]!) as number[] : null;
    t.filas.push({ fila: c.fila[i], valores, formatos: f ? valores.map((_, k) => (f[k] ? t.formatos[f[k] - 1] ?? 'General' : 'General')) : [] });
  }
  for (const t of tablas) t.filas.sort((a, b) => a.fila - b.fila);
  return tablas.sort((a, b) => a.orden - b.orden);
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const vacia = (v: unknown) => v === null || v === undefined || String(v).trim() === '';
/** Lo que devuelve BUSCARV: la celda vacía da 0. */
const celda = (v: string | number | null | undefined) => (vacia(v) ? 0 : typeof v === 'number' ? v : String(v).trim());
const texto = (v: string | number | null | undefined) => String(celda(v));
/** Número de la celda; un número escrito como texto («6» en el Factor de algunos materiales) también vale. */
const numero = (v: string | number | null | undefined) => {
  const x = celda(v);
  if (typeof x === 'number') return x;
  const n = /^-?\d+(\.\d+)?$/.test(x) ? Number(x) : NaN;
  return Number.isFinite(n) ? n : null;
};

export interface MaterialBase { categoria: string; factor: number | null; cc: number | null; empaque: string; canal: string }
export interface CentroBase { sociedad: string; regional: string; cd: string; gerencia: string }
export interface MaestrosBase {
  /** Hoja Fuente, por Material (columna A): la primera fila de cada material, como BUSCARV. */
  material: Map<string, MaterialBase>;
  /** Hoja CDs, por Ce. (columna B). */
  centro: Map<string, CentroBase>;
  /** Hoja Producción SKUs, por Material (columna B) → Producción (columna D). */
  produccion: Map<string, string>;
  /** Hoja Semanas, por día de Excel (columna A) → Semana (columna B). */
  semana: Map<number, number>;
}

/** Lo que la hoja ZEXI busca en Base Datos, con las columnas de sus fórmulas. */
export function maestrosBaseDatos(c: ColumnasBaseDatos | null | undefined): MaestrosBase | null {
  const hojas = hojasBaseDatos(c);
  if (!hojas.length) return null;
  const hoja = (nombre: string) => hojas.find(h => normal(h.nombre) === nombre)?.filas ?? [];
  const r: MaestrosBase = { material: new Map(), centro: new Map(), produccion: new Map(), semana: new Map() };
  for (const { valores: v } of hoja('fuente')) {
    const k = normal(v[0]);
    if (k && !r.material.has(k)) r.material.set(k, { categoria: texto(v[2]), factor: numero(v[4]), cc: numero(v[5]), empaque: texto(v[6]), canal: texto(v[16]) });
  }
  for (const { valores: v } of hoja('cds')) {
    const k = normal(v[1]);
    if (k && !r.centro.has(k)) r.centro.set(k, { sociedad: vacia(v[2]) ? '' : String(v[2]).trim(), regional: texto(v[3]), cd: texto(v[4]), gerencia: texto(v[5]) });
  }
  for (const { valores: v } of hoja('produccion skus')) {
    const k = normal(v[1]);
    if (k && !r.produccion.has(k)) r.produccion.set(k, texto(v[3]));
  }
  for (const { valores: v } of hoja('semanas')) {
    const d = v[0], s = v[1];
    if (typeof d === 'number' && typeof s === 'number' && !r.semana.has(Math.floor(d))) r.semana.set(Math.floor(d), s);
  }
  return r;
}

// ---------- Lectura del archivo ----------

export interface LecturaBaseDatos {
  columnas: ColumnasBaseDatos;
  hojas: { nombre: string; oculta: boolean; filas: number; columnas: number }[];
}

const desescapar = (s: string) => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** Lee todas las hojas del libro (partes del ZIP ya ubicadas), en su orden y con su nombre original. */
export async function leerBaseDatos(archivo: Blob, partes: ReadonlyMap<string, EntradaZip>, alAvance?: (fraccion: number) => void): Promise<LecturaBaseDatos> {
  const libro = partes.get('xl/workbook.xml'), rels = partes.get('xl/_rels/workbook.xml.rels');
  if (!libro || !rels) throw new Error('El archivo no tiene hojas.');
  const [libroXml, relsXml] = await Promise.all([textoEntrada(archivo, libro), textoEntrada(archivo, rels)]);
  const destinos = new Map([...relsXml.matchAll(/<Relationship\b[^>]*?\bId="([^"]+)"[^>]*?\bTarget="([^"]+)"/g)].map(m => [m[1], m[2]]));
  const hojas: { nombre: string; oculta: boolean; parte: EntradaZip }[] = [];
  for (const m of libroXml.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const nombre = /\bname="([^"]*)"/.exec(m[1])?.[1], id = /\br:id="([^"]+)"/.exec(m[1])?.[1];
    const destino = id ? destinos.get(id) : undefined;
    const parte = destino ? partes.get(destino.startsWith('/') ? destino.slice(1) : `xl/${destino}`) : undefined;
    if (nombre && parte) hojas.push({ nombre: desescapar(nombre), oculta: /\bstate="(hidden|veryHidden)"/.test(m[1]), parte });
  }
  const compartidos = partes.get('xl/sharedStrings.xml'), estilos = partes.get('xl/styles.xml');
  const textos = compartidos ? textosCompartidos(await textoEntrada(archivo, compartidos)) : [];
  const codigo = estilos ? codigosNumero(await textoEntrada(archivo, estilos)) : () => 'General';

  const c: ColumnasBaseDatos = { tipo: 'base_datos', version: 1, fecha: [], fila: [], valores: [], formato: [], hoja: [], hojas: [] };
  const resumen: LecturaBaseDatos['hojas'] = [];
  const total = hojas.reduce((t, h) => t + h.parte.tamano, 0) || 1;
  let leido = 0;
  for (const [orden, h] of hojas.entries()) {
    const formatos: string[] = [];
    const posFormato = new Map<string, number>();
    let filas = 0, ancho = 0;
    const indice = c.hojas.length;
    const lector = new LectorHoja(textos, (numero, v: readonly ValorCelda[], est) => {
      let ultima = -1;
      for (let k = v.length - 1; k >= 0; k--) if (v[k] !== null && v[k] !== '') { ultima = k; break; }
      if (ultima < 0 || numero <= 0) return;
      if (c.fecha.length >= MAX_FILAS_BASE_DATOS) throw new Error('Base Datos tiene demasiadas filas.');
      const valores = v.slice(0, ultima + 1).map(x => (typeof x === 'boolean' ? (x ? 'VERDADERO' : 'FALSO') : typeof x === 'number' && !Number.isFinite(x) ? null : x));
      // El formato de número de cada celda con valor (0 = General).
      let conFormato = false;
      const f = valores.map((x, k) => {
        if (typeof x !== 'number') return 0;
        const cod = codigo(est[k] ?? 0);
        if (cod === 'General') return 0;
        let p = posFormato.get(cod);
        if (p === undefined) { formatos.push(cod); p = formatos.length; posFormato.set(cod, p); }
        conFormato = true;
        return p;
      });
      c.fecha.push(0); c.fila.push(numero); c.hoja.push(indice);
      c.valores.push(JSON.stringify(valores));
      c.formato.push(conFormato ? JSON.stringify(f) : null);
      filas++;
      ancho = Math.max(ancho, ultima + 1);
    }, MAX_COLUMNAS_BASE_DATOS, true);
    await recorrerTexto(archivo, h.parte, (t, n) => { lector.agregar(t); alAvance?.(Math.min(1, (leido + n) / total)); });
    leido += h.parte.tamano;
    // Una hoja sin datos no se guarda (al juntar cargas solo quedan las hojas con filas).
    if (filas) c.hojas.push(JSON.stringify({ nombre: h.nombre, oculta: h.oculta, orden, columnas: ancho, formatos } satisfies HojaBaseDatos));
    resumen.push({ nombre: h.nombre, oculta: h.oculta, filas, columnas: ancho });
  }
  const faltan = ['Fuente', 'CDs', 'Semanas'].filter(n => !resumen.some(h => normal(h.nombre) === normal(n) && h.filas > 0));
  if (faltan.length) throw new Error(`Base Datos no trae datos en ${faltan.map(n => `la hoja «${n}»`).join(', ')}.`);
  return { columnas: c, hojas: resumen };
}

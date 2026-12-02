// Lectura del Excel «Inventario Regional Norte» para los scripts que generan y comprueban las hojas del módulo de
// inventario: partes del libro, hojas, celdas de un rango, estilos, tablas dinámicas, cachés y segmentadores.
// Solo para Node (scripts/generar-hojas-inventario.ts y scripts/comparar-hojas-inventario.ts).
import { readFileSync } from 'node:fs';
import { entradasZip, textoEntrada } from '../src/shared/zip.ts';
import { columnaDeRef, textosCompartidos } from '../src/shared/hoja-xml.ts';

export type Valor = string | number;

export const desescapar = (s: string) => (s.indexOf('&') < 0 ? s : s.replace(/&(amp|lt|gt|quot|apos|#(\d+)|#x([0-9a-f]+));/gi, (_, e: string, d?: string, h?: string) =>
  d ? String.fromCodePoint(Number(d)) : h ? String.fromCodePoint(parseInt(h, 16)) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()]));
export const atributos = (s: string): Record<string, string> => Object.fromEntries([...s.matchAll(/([\w:]+)="([^"]*)"/g)].map(m => [m[1], desescapar(m[2])]));
/** "2026-11-30T00:00:00" → día de Excel (46356). */
export const diaDeFecha = (iso: string) => Math.round(Date.parse(`${iso.slice(0, 10)}T00:00:00Z`) / 86_400_000) + 25_569;
/** "A21:W122" → filas y columnas (desde 0 las columnas, desde 1 las filas). */
export function rango(ref: string) {
  const [a, b = a] = ref.split(':');
  const fila = (r: string) => Number(r.replace(/^[A-Z]+/, ''));
  return { fila1: fila(a), fila2: fila(b), col1: columnaDeRef(a), col2: columnaDeRef(b) };
}

export interface Celda { v: Valor | null; tipo: string; estilo: number; formula: boolean }

export interface Libro {
  leer(nombre: string): Promise<string>;
  /** Hojas en el orden de las pestañas: nombre, parte (xl/worksheets/sheetN.xml) y si está oculta. */
  hojas: { nombre: string; parte: string; oculta: boolean; sheetId: string }[];
  compartidos: string[];
  rels(parte: string): Promise<Map<string, string>>;
}

export async function abrirLibro(ruta: string): Promise<Libro> {
  const blob = new Blob([readFileSync(ruta)]);
  const partes = new Map((await entradasZip(blob)).map(e => [e.nombre, e]));
  const cache = new Map<string, Promise<string>>();
  const leer = (nombre: string) => {
    let p = cache.get(nombre);
    if (!p) { const e = partes.get(nombre); p = e ? textoEntrada(blob, e) : Promise.resolve(''); cache.set(nombre, p); }
    return p;
  };
  const rels = async (parte: string) => {
    const i = parte.lastIndexOf('/');
    const xml = await leer(`${parte.slice(0, i)}/_rels/${parte.slice(i + 1)}.rels`);
    const base = parte.slice(0, i);
    return new Map([...xml.matchAll(/<Relationship\b([^>]*)\/>/g)].map(m => {
      const a = atributos(m[1]);
      const destino = a.Target.startsWith('/') ? a.Target.slice(1) : a.TargetMode === 'External' ? a.Target : normalizarRuta(`${base}/${a.Target}`);
      return [a.Id, destino];
    }));
  };
  const libroXml = await leer('xl/workbook.xml');
  const relsLibro = await rels('xl/workbook.xml');
  const hojas = [...libroXml.matchAll(/<sheet\b([^>]*)\/>/g)].map(m => {
    const a = atributos(m[1]);
    return { nombre: a.name, parte: relsLibro.get(a['r:id'])!, oculta: a.state === 'hidden' || a.state === 'veryHidden', sheetId: a.sheetId };
  });
  const compartidos = textosCompartidos(await leer('xl/sharedStrings.xml'));
  return { leer, hojas, compartidos, rels };
}
function normalizarRuta(r: string) {
  const out: string[] = [];
  for (const p of r.split('/')) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
  return out.join('/');
}

/** Celdas de una hoja dentro de un rango de filas (todas las columnas). */
export function celdasHoja(xml: string, compartidos: readonly string[], fila1: number, fila2: number): Map<string, Celda> {
  const r = new Map<string, Celda>();
  let pos = 0;
  for (;;) {
    const ini = xml.indexOf('<row ', pos);
    if (ini < 0) break;
    const finEt = xml.indexOf('>', ini);
    const num = Number(/\br="(\d+)"/.exec(xml.slice(ini, finEt))?.[1]);
    if (xml[finEt - 1] === '/') { pos = finEt + 1; continue; }
    const fin = xml.indexOf('</row>', finEt);
    if (num > fila2) break;
    if (num >= fila1) {
      const cuerpo = xml.slice(finEt + 1, fin);
      for (const c of cuerpo.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const a = atributos(c[1]);
        const dentro = c[2] ?? '';
        const vTexto = /<v>([\s\S]*?)<\/v>/.exec(dentro)?.[1];
        const isTexto = /<is>([\s\S]*?)<\/is>/.exec(dentro)?.[1];
        let v: Valor | null = null;
        if (a.t === 's' && vTexto !== undefined) v = compartidos[Number(vTexto)];
        else if (a.t === 'inlineStr' && isTexto !== undefined) v = desescapar([...isTexto.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
        else if ((a.t === 'str' || a.t === 'e') && vTexto !== undefined) v = desescapar(vTexto);
        else if (a.t === 'b' && vTexto !== undefined) v = vTexto === '1' ? 'VERDADERO' : 'FALSO';
        else if (vTexto !== undefined) v = Number(vTexto);
        r.set(a.r, { v, tipo: a.t ?? 'n', estilo: Number(a.s ?? 0), formula: /<f\b/.test(dentro) });
      }
    }
    pos = fin + 6;
  }
  return r;
}

/** Columnas de la hoja: ancho y si está oculta (columna desde 0). */
export function columnasHoja(xml: string): Map<number, { ancho: number; oculta: boolean }> {
  const r = new Map<number, { ancho: number; oculta: boolean }>();
  const cols = /<cols>([\s\S]*?)<\/cols>/.exec(xml)?.[1] ?? '';
  for (const m of cols.matchAll(/<col\b([^>]*)\/>/g)) {
    const a = atributos(m[1]);
    for (let i = Number(a.min); i <= Number(a.max); i++) r.set(i - 1, { ancho: Number(a.width ?? 8.43), oculta: a.hidden === '1' });
  }
  return r;
}

// ---------- Estilos ----------

export interface Estilos { formato(estilo: number): string; relleno(estilo: number): string | undefined; letra(estilo: number): { color?: string; negrita: boolean }; dxf(i: number): { fondo?: string; texto?: string; negrita?: boolean } }
const FORMATOS_BASE: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 14: 'dd/mm/yyyy', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 49: '@',
  41: '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-', 43: '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-',
};
function hls(hex: string, tinte: number): string {
  if (!tinte) return hex;
  const n = parseInt(hex, 16), r = ((n >> 16) & 255) / 255, g = ((n >> 8) & 255) / 255, b = (n & 255) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0, l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tinte < 0 ? l * (1 + tinte) : l * (1 - tinte) + tinte;
  const f = (p: number, q: number, t: number) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  let rr = l, gg = l, bb = l;
  if (s) { const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; rr = f(p, q, h + 1 / 3); gg = f(p, q, h); bb = f(p, q, h - 1 / 3); }
  return [rr, gg, bb].map(x => Math.round(x * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
export async function leerEstilos(libro: Libro): Promise<Estilos> {
  const xml = await libro.leer('xl/styles.xml');
  const tema = await libro.leer('xl/theme/theme1.xml');
  const esquema = /<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/.exec(tema)?.[1] ?? '';
  const colorTema = (nombre: string) => { const m = new RegExp(`<a:${nombre}>([\\s\\S]*?)</a:${nombre}>`).exec(esquema)?.[1] ?? ''; return /srgbClr val="([0-9A-Fa-f]{6})"/.exec(m)?.[1] ?? /lastClr="([0-9A-Fa-f]{6})"/.exec(m)?.[1] ?? '000000'; };
  const temas = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(colorTema);
  const color = (s: string | undefined): string | undefined => {
    if (!s) return undefined;
    const a = atributos(s);
    if (a.rgb) return `#${a.rgb.slice(-6).toUpperCase()}`;
    if (a.theme !== undefined) return `#${hls(temas[Number(a.theme)] ?? '000000', Number(a.tint ?? 0))}`;
    if (a.indexed === '64' || a.auto === '1') return undefined;
    return undefined;
  };
  const numFmts = new Map<number, string>([...xml.matchAll(/<numFmt\b([^>]*)\/>/g)].map(m => { const a = atributos(m[1]); return [Number(a.numFmtId), a.formatCode]; }));
  const fuentes = [...(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] ?? '').matchAll(/<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g)].map(m => ({ color: color(/<color\b([^>]*)\/>/.exec(m[1] ?? '')?.[1]), negrita: /<b\/>|<b val="1"\/>/.test(m[1] ?? '') }));
  const rellenos = [...(/<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? '').matchAll(/<fill>([\s\S]*?)<\/fill>/g)].map(m => (/patternType="solid"/.test(m[1]) ? color(/<fgColor\b([^>]*)\/>/.exec(m[1])?.[1]) : undefined));
  const xfs = [...(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '').matchAll(/<xf\b([^>]*?)(?:\/>|>)/g)].map(m => atributos(m[1]));
  const dxfs = [...(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(xml)?.[1] ?? '').matchAll(/<dxf>([\s\S]*?)<\/dxf>/g)].map(m => ({
    fondo: color(/<fill>[\s\S]*?<bgColor\b([^>]*)\/>/.exec(m[1])?.[1]) ?? color(/<fill>[\s\S]*?<fgColor\b([^>]*)\/>/.exec(m[1])?.[1]),
    texto: color(/<font>[\s\S]*?<color\b([^>]*)\/>/.exec(m[1])?.[1]),
    negrita: /<font>[\s\S]*?<b\/>/.test(m[1]) || undefined,
  }));
  return {
    formato: e => { const id = Number(xfs[e]?.numFmtId ?? 0); return numFmts.get(id) ?? FORMATOS_BASE[id] ?? 'General'; },
    relleno: e => rellenos[Number(xfs[e]?.fillId ?? 0)],
    letra: e => fuentes[Number(xfs[e]?.fontId ?? 0)] ?? { negrita: false },
    dxf: i => dxfs[i] ?? {},
  };
}

// ---------- Cachés y tablas dinámicas ----------

export interface CampoCache { nombre: string; items: Valor[]; formula?: string }
export function leerCampos(xml: string): CampoCache[] {
  const lista: CampoCache[] = [];
  for (const m of xml.matchAll(/<cacheField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cacheField>)/g)) {
    const a = atributos(m[1]);
    const shared = /<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(m[2] ?? '')?.[1] ?? '';
    const items = [...shared.matchAll(/<([snbdme])\b([^>]*?)(?:\/>|>[\s\S]*?<\/\1>)/g)].map(x => {
      const v = atributos(x[2]).v;
      return x[1] === 'n' ? Number(v) : x[1] === 'd' ? diaDeFecha(v) : x[1] === 'm' ? '' : x[1] === 'b' ? (v === '1' ? 'VERDADERO' : 'FALSO') : v ?? '';
    });
    lista.push({ nombre: a.name, items, formula: a.formula });
  }
  return lista;
}

export interface CampoTabla {
  atr: Record<string, string>;
  /** Ítems en el orden de la tabla: índice del ítem de la caché y si está oculto. */
  items: { x: number; oculto: boolean }[];
  /** Orden por un valor (índice del campo de datos), si lo tiene. */
  ordenPorDato?: number;
  rellenarEtiquetas?: boolean;
}
export interface TablaExcel {
  atr: Record<string, string>; ubicacion: Record<string, string>;
  campos: CampoTabla[];
  filas: number[]; columnas: number[];
  pagina: { fld: number; item?: number }[];
  datos: { nombre: string; fld: number; funcion?: string; formato?: number; mostrarComo?: string }[];
  filtros: { fld: number; tipo: string; dato: number; top?: number; arriba?: boolean; operador?: string; valor?: number }[];
  rellenarPorDefecto: boolean;
  formatos: { dxf: number; area: string }[];
  condicionales: string[];
}
export function leerTabla(xml: string): TablaExcel {
  const atr = atributos(/<pivotTableDefinition\b([^>]*)>/.exec(xml)![1]);
  const ubicacion = atributos(/<location\b([^>]*)\/>/.exec(xml)![1]);
  const pf = /<pivotFields\b[^>]*>([\s\S]*?)<\/pivotFields>/.exec(xml)?.[1] ?? '';
  const campos: CampoTabla[] = [...pf.matchAll(/<pivotField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/pivotField>)/g)].map(m => {
    const dentro = m[2] ?? '';
    const items = [...(/<items\b[^>]*>([\s\S]*?)<\/items>/.exec(dentro)?.[1] ?? '').matchAll(/<item\b([^>]*)\/>/g)].map(x => atributos(x[1])).filter(a => a.x !== undefined && !a.t).map(a => ({ x: Number(a.x), oculto: a.h === '1' }));
    const orden = /<autoSortScope>[\s\S]*?<reference field="4294967294"[^>]*>\s*<x v="(\d+)"/.exec(dentro)?.[1];
    return { atr: atributos(m[1]), items, ordenPorDato: orden === undefined ? undefined : Number(orden), rellenarEtiquetas: /fillDownLabels="1"/.test(dentro) || undefined };
  });
  const lista = (etiqueta: string) => [...(new RegExp(`<${etiqueta}\\b[^>]*>([\\s\\S]*?)</${etiqueta}>`).exec(xml)?.[1] ?? '').matchAll(/<field x="(-?\d+)"\/>/g)].map(m => Number(m[1])).filter(x => x >= 0);
  const pagina = [...(/<pageFields\b[^>]*>([\s\S]*?)<\/pageFields>/.exec(xml)?.[1] ?? '').matchAll(/<pageField\b([^>]*)\/>/g)].map(m => { const a = atributos(m[1]); return { fld: Number(a.fld), item: a.item === undefined ? undefined : Number(a.item) }; });
  const datos = [...(/<dataFields\b[^>]*>([\s\S]*?)<\/dataFields>/.exec(xml)?.[1] ?? '').matchAll(/<dataField\b([^>]*?)\/?>/g)].map(m => { const a = atributos(m[1]); return { nombre: a.name, fld: Number(a.fld), funcion: a.subtotal, formato: a.numFmtId === undefined ? undefined : Number(a.numFmtId), mostrarComo: a.showDataAs }; });
  const filtros = [...(/<filters\b[^>]*>([\s\S]*?)<\/filters>/.exec(xml)?.[1] ?? '').matchAll(/<filter\b([^>]*)>([\s\S]*?)<\/filter>/g)].map(m => {
    const a = atributos(m[1]);
    const top = /<top10\b([^>]*)\/>/.exec(m[2]);
    const custom = /<customFilter\b([^>]*)\/>/.exec(m[2]);
    const ta = top ? atributos(top[1]) : {};
    const ca = custom ? atributos(custom[1]) : {};
    return { fld: Number(a.fld), tipo: a.type, dato: Number(a.iMeasureFld ?? 0), top: top ? Number(ta.val) : undefined, arriba: top ? ta.top !== '0' : undefined, operador: ca.operator, valor: ca.val === undefined ? undefined : Number(ca.val) };
  });
  const formatos = [...(/<formats\b[^>]*>([\s\S]*?)<\/formats>/.exec(xml)?.[1] ?? '').matchAll(/<format\b([^>]*)>([\s\S]*?)<\/format>/g)].map(m => ({ dxf: Number(atributos(m[1]).dxfId), area: m[2] }));
  const condicionales = [...(/<conditionalFormats\b[^>]*>([\s\S]*?)<\/conditionalFormats>/.exec(xml)?.[1] ?? '').matchAll(/<conditionalFormat\b[\s\S]*?<\/conditionalFormat>/g)].map(m => m[0]);
  return { atr, ubicacion, campos, filas: lista('rowFields'), columnas: lista('colFields'), pagina, datos, filtros, rellenarPorDefecto: /fillDownLabelsDefault="1"/.test(xml), formatos, condicionales };
}

/**
 * Lo que la tabla tiene elegido (lo que se ve): por campo, los ítems visibles y los ocultos, de los campos con algo
 * oculto y de los filtros de página con un ítem elegido. Sin Regional: los datos guardados ya son solo de la Norte.
 */
export function estadoTabla(t: TablaExcel, campos: readonly CampoCache[]): Record<string, { visibles: Valor[]; ocultos: Valor[] }> {
  const estado: Record<string, { visibles: Valor[]; ocultos: Valor[] }> = {};
  t.campos.forEach((c, i) => {
    if (!c.items.some(x => x.oculto)) return;
    estado[campos[i].nombre] = { visibles: c.items.filter(x => !x.oculto).map(x => campos[i].items[x.x]), ocultos: c.items.filter(x => x.oculto).map(x => campos[i].items[x.x]) };
  });
  for (const p of t.pagina) {
    if (p.item === undefined) continue;
    const elegido = campos[p.fld].items[t.campos[p.fld].items[p.item]?.x ?? p.item];
    estado[campos[p.fld].nombre] = { visibles: [elegido], ocultos: campos[p.fld].items.filter(x => x !== elegido) };
  }
  delete estado.Regional;
  return estado;
}

/** Segmentadores del libro: campo, tablas conectadas (hoja/tabla) e ítems elegidos (índices de la caché). */
export async function leerSegmentadores(libro: Libro) {
  const relsLibro = await libro.rels('xl/workbook.xml');
  const r: { nombre: string; campo: string; tablas: { sheetId: string; tabla: string }[]; items: number[] }[] = [];
  for (const destino of relsLibro.values()) {
    if (!/slicerCaches\/slicerCache\d+\.xml$/.test(destino)) continue;
    const x = await libro.leer(destino);
    const a = atributos(/<slicerCacheDefinition\b([^>]*)>/.exec(x)?.[1] ?? '');
    // Los ítems en el orden en que el segmentador los muestra (índices de la caché de sus tablas).
    const items = [...(/<items\b[^>]*>([\s\S]*?)<\/items>/.exec(x)?.[1] ?? '').matchAll(/<i x="(\d+)"/g)].map(m => Number(m[1]));
    r.push({ nombre: a.name, campo: a.sourceName, tablas: [...x.matchAll(/<pivotTable tabId="(\d+)" name="([^"]*)"/g)].map(m => ({ sheetId: m[1], tabla: desescapar(m[2]) })), items });
  }
  return r;
}

// Registrar en la hoja Fuente de «Base Datos» los productos que SAP trae y que la hoja no tiene (solo cerveza o malta),
// desde la revisión del inventario de SAP: la app sugiere los datos (de la descripción y del producto más parecido de
// la hoja), el usuario los revisa y se agregan como filas nuevas de la hoja, con las columnas del Excel:
//   A IdMaterial · B Material · C Categoria · D Línea · E Factor · F Cm Cúb/Size (CC) · G Empaque · H ClaseEnvase
//   · I HL (= CC / 100.000, como todas las filas de la hoja) · Q Canal.
// También dice qué productos de la Base Datos guardada no trae un archivo nuevo (los registrados en la app, que aún no
// están en el Excel de SharePoint) para conservarlos al subirlo.
import type { ColumnasBaseDatos, HojaBaseDatos } from './base-datos.ts';
import { ccDeDescripcion } from './formato-transitos.ts';

/** Solo se registran cervezas y maltas (los licores y demás que trae SAP no van en la hoja ZEXI). */
export const LINEAS_FUENTE = ['Cervezas', 'Maltas'] as const;
export type LineaFuente = (typeof LINEAS_FUENTE)[number];

export interface AltaFuente {
  material: string; descripcion: string; linea: LineaFuente; categoria: string;
  factor: number; cc: number; empaque: string; clase: string; canal: string;
}
/** Lo que el formulario trae ya llenado (vacío o null si no hubo de dónde sacarlo) y de qué producto se tomó. */
export interface SugerenciaFuente {
  linea: LineaFuente | ''; categoria: string; factor: number | null; cc: number | null;
  empaque: string; clase: string; canal: string; parecido: string;
  /** La descripción dice que no es cerveza ni malta (licor, agua, energizante, envase…): no se sugiere la línea. */
  noEsCerveza: boolean;
  /** Parece cerveza o malta: se le sugirió la línea o la descripción trae «cc» (como las de Bavaria) y no dice lo contrario. */
  pareceCerveza: boolean;
}
/** Un producto de la hoja Fuente, con lo que el formulario sugiere a partir de él. */
interface ProductoFuente { material: string; descripcion: string; categoria: string; linea: string; empaque: string; clase: string; canal: string; palabras: Set<string> }
export interface CatalogoFuente {
  productos: ProductoFuente[];
  /** Los valores que ya tiene la hoja en cada columna, por línea (para las listas del formulario). */
  opciones: Record<LineaFuente, { categoria: string[]; empaque: string[]; clase: string[]; canal: string[] }>;
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const texto = (v: unknown) => (v === null || v === undefined ? '' : String(v).trim());
const COL = { material: 0, descripcion: 1, categoria: 2, linea: 3, factor: 4, cc: 5, empaque: 6, clase: 7, hl: 8, canal: 16 } as const;

/** Las palabras de la descripción que dicen la marca (sin tamaños, empaques ni números), en su orden: la primera es la marca. */
const RUIDO = new Set(['lta', 'lt', 'lata', 'latas', 'pet', 'bib', 'rn', 'rb', 'br', 'nr', 'bnr', 'nrb', 'brr', 'barril', 'bot', 'botella', 'cc', 'ml', 'mls', 'cart', 'tw', 'six', 'pack', 'and', 'con', 'para']);
function palabras(descripcion: string): string[] {
  return [...new Set(normal(descripcion).split(/[^a-z]+/).filter(p => p.length >= 3 && !RUIDO.has(p)))];
}
/** Lo que SAP trae y no es cerveza ni malta: a eso no se le sugiere línea ni se toma de otro producto. */
const NO_CERVEZA = /\b(aguardiente|ron|rum|whisky|whiskey|vodka|tequila|ginebra|gin|vino|licor|brandy|cognac|champana|espumoso|sangria|energ[a-z]*|electrolit|gaseosa|soda|jugo|agua|snack|papas|cigarr[a-z]*|envase|canasta|tapa|estiba|dummy)\b/;

/** La hoja Fuente guardada (índice de la hoja y sus filas), o null si Base Datos no la trae. */
function hojaFuente(c: ColumnasBaseDatos): { indice: number; def: HojaBaseDatos; filas: number[] } | null {
  const indice = c.hojas.findIndex(h => normal((JSON.parse(h) as HojaBaseDatos).nombre) === 'fuente');
  if (indice < 0) return null;
  const filas: number[] = [];
  for (let i = 0; i < c.hoja.length; i++) if (c.hoja[i] === indice) filas.push(i);
  return { indice, def: JSON.parse(c.hojas[indice]) as HojaBaseDatos, filas };
}
const valoresDe = (c: ColumnasBaseDatos, i: number) => JSON.parse(c.valores[i]) as (string | number | null)[];
const esTitulo = (v: readonly unknown[]) => normal(v[COL.material]) === 'idmaterial';

/** Los productos de la hoja Fuente y los valores de cada columna, por línea (Cervezas o Maltas). */
export function catalogoFuente(c: ColumnasBaseDatos | null | undefined): CatalogoFuente {
  const vacias = () => ({ categoria: [] as string[], empaque: [] as string[], clase: [] as string[], canal: [] as string[] });
  const opciones: CatalogoFuente['opciones'] = { Cervezas: vacias(), Maltas: vacias() };
  const productos: ProductoFuente[] = [];
  const hoja = c ? hojaFuente(c) : null;
  if (!c || !hoja) return { productos, opciones };
  const vistos = Object.fromEntries(LINEAS_FUENTE.map(l => [l, { categoria: new Set<string>(), empaque: new Set<string>(), clase: new Set<string>(), canal: new Set<string>() }]));
  for (const i of hoja.filas) {
    const v = valoresDe(c, i);
    if (esTitulo(v) || !texto(v[COL.material])) continue;
    const p: ProductoFuente = {
      material: texto(v[COL.material]), descripcion: texto(v[COL.descripcion]), categoria: texto(v[COL.categoria]), linea: texto(v[COL.linea]),
      empaque: texto(v[COL.empaque]), clase: texto(v[COL.clase]), canal: texto(v[COL.canal]), palabras: new Set(palabras(texto(v[COL.descripcion]))),
    };
    productos.push(p);
    const linea = LINEAS_FUENTE.find(l => normal(l) === normal(p.linea));
    if (!linea) continue;
    for (const k of ['categoria', 'empaque', 'clase', 'canal'] as const) {
      if (p[k] && p[k] !== '0' && !vistos[linea][k].has(p[k])) { vistos[linea][k].add(p[k]); opciones[linea][k].push(p[k]); }
    }
  }
  for (const l of LINEAS_FUENTE) for (const k of ['categoria', 'empaque', 'clase', 'canal'] as const) opciones[l][k].sort((a, b) => a.localeCompare(b, 'es'));
  return { productos, opciones };
}

/** CC de la descripción: «330cc», «1.5L», «29.7L» y también «30 LT» (litros). */
function ccDe(descripcion: string): number | null {
  const cc = ccDeDescripcion(descripcion);
  if (cc) return cc;
  const l = descripcion.match(/(\d+(?:[.,]\d+)?)\s*(?:lts?|litros?)(?![a-z])/i);
  return l ? Number(l[1].replace(',', '.')) * 1000 : null;
}
/**
 * Empaque y clase de envase que dice la descripción: «Pet»; barril si dice «Brr», «Barril», «BIB» o es de 10 litros o
 * más (Bavaria escribe «BR 29.7L» en barriles); «Lta» → Latas; «TW» y «NR» no retornable; «RN», «RB», «BR» retornable.
 */
function envaseDeDescripcion(descripcion: string, cc: number | null): { empaque: string; clase: string } {
  // «30 LT» son litros, no lata.
  const d = ` ${normal(descripcion).replace(/(\d)\s*(?:lts?|litros?)(?![a-z])/g, '$1 ').replace(/[^a-z0-9]+/g, ' ')} `;
  // La palabra suelta o pegada a números («Lta330», «X38NR»), pero no dentro de otra palabra («ArtoisNR»).
  const tiene = (...p: string[]) => p.some(x => new RegExp(`[^a-z]${x}[^a-z]`).test(d));
  if (tiene('pet')) return { empaque: 'Pet', clase: 'No Retornable' };
  if ((cc ?? 0) >= 10_000 || tiene('brr', 'barril', 'keg', 'bib')) return { empaque: 'Barril', clase: 'Retornable' };
  if (tiene('lta', 'lt', 'lata', 'latas', 'can')) return { empaque: 'Latas', clase: 'No Retornable' };
  if (tiene('tw')) return { empaque: 'Botellas', clase: 'No Retornable' };
  if (tiene('rn', 'rb', 'br', 'r')) return { empaque: 'Botellas', clase: 'Retornable' };
  if (tiene('nr', 'bnr', 'nrb')) return { empaque: 'Botellas', clase: 'No Retornable' };
  return { empaque: '', clase: '' };
}
/** Unidades por empaque: el «X 30» del final de la descripción. */
function factorDeDescripcion(descripcion: string): number | null {
  const m = [...descripcion.matchAll(/x\s*(\d{1,3})(?!\d)/gi)].at(-1);
  const n = m ? Number(m[1]) : NaN;
  return Number.isInteger(n) && n > 0 ? n : null;
}

/**
 * Los datos que el formulario trae llenados: Factor, CC, Empaque y Clase de la descripción; Línea y Categoría (y lo que
 * la descripción no diga) del producto de la hoja de la misma marca (la primera palabra) con más palabras en común. Las
 * maltas son NABs. A lo que no es cerveza ni malta (licores, aguas…) no se le sugiere nada de otro producto. El Canal
 * no se sugiere: en la hoja Base Datos real cambia entre presentaciones de la misma marca (acertaba 1 de cada 2).
 */
export function sugerirFuente(descripcion: string, catalogo: CatalogoFuente): SugerenciaFuente {
  const d = normal(descripcion);
  const noEsCerveza = NO_CERVEZA.test(d);
  const propias = palabras(descripcion);
  const marca = propias[0];
  const cc = ccDe(descripcion);
  const envase = envaseDeDescripcion(descripcion, cc);
  const deLinea = (p: ProductoFuente) => LINEAS_FUENTE.some(l => normal(l) === normal(p.linea));
  let mejor: ProductoFuente | null = null, puntos = 0;
  if (!noEsCerveza && marca) for (const p of catalogo.productos) {
    if (!deLinea(p) || !p.palabras.has(marca)) continue;
    let n = 0;
    for (const w of propias) if (p.palabras.has(w)) n++;
    if (envase.empaque && normal(p.empaque) === normal(envase.empaque)) n += 0.5;
    if (n > puntos) { mejor = p; puntos = n; }
  }
  // «Doble Malta» y «Pura Malta» son cervezas.
  const malta = !noEsCerveza && (/\bpony\b/.test(d) || (/\bmalta\b/.test(d) && !/\b(doble|pura|extra)\s+malta\b/.test(d)));
  const linea: LineaFuente | '' = malta ? 'Maltas' : (LINEAS_FUENTE.find(l => mejor && normal(l) === normal(mejor.linea)) ?? '');
  const igualLinea = mejor && linea && normal(mejor.linea) === normal(linea) ? mejor : null;
  // Sin línea (marca nueva), el envase de la descripción vale si existe en alguna de las dos líneas.
  const enOpciones = (k: 'categoria' | 'empaque' | 'clase' | 'canal', valor: string) =>
    (valor && (linea ? catalogo.opciones[linea][k] : LINEAS_FUENTE.flatMap(l => catalogo.opciones[l][k])).includes(valor) ? valor : '');
  const categoria = enOpciones('categoria', igualLinea?.categoria ?? '') || (linea === 'Maltas' ? enOpciones('categoria', 'NABs') : '');
  return {
    linea, categoria,
    factor: factorDeDescripcion(descripcion), cc,
    empaque: enOpciones('empaque', envase.empaque || igualLinea?.empaque || ''),
    clase: enOpciones('clase', envase.clase || igualLinea?.clase || ''),
    canal: '',
    parecido: igualLinea ? `${igualLinea.material} ${igualLinea.descripcion}`.trim() : '',
    noEsCerveza,
    // «330cc», «330CC X6» y también «330ccX6» (la X de la presentación).
    pareceCerveza: !!linea || (!noEsCerveza && /\d\s*cc(?![a-wyz])/i.test(descripcion)),
  };
}

/** Qué falta o está mal en lo que se va a registrar (vacío si está bien). */
export function problemasAlta(a: Partial<AltaFuente>): string[] {
  const p: string[] = [];
  if (!a.linea || !LINEAS_FUENTE.includes(a.linea)) p.push('elige si es cerveza o malta');
  if (!a.categoria?.trim()) p.push('elige la categoría');
  if (!(typeof a.factor === 'number' && Number.isInteger(a.factor) && a.factor > 0 && a.factor <= 1000)) p.push('el Factor (unidades por empaque) debe ser un número entero mayor que 0');
  if (!(typeof a.cc === 'number' && Number.isFinite(a.cc) && a.cc > 0 && a.cc <= 100_000)) p.push('el CC (cc de cada unidad) debe ser un número mayor que 0');
  if (!a.empaque?.trim()) p.push('elige el empaque');
  if (!a.clase?.trim()) p.push('elige la clase de envase');
  if (!a.canal?.trim()) p.push('elige el canal');
  return p;
}

/** El IdMaterial como lo tiene el Excel: número si son solo dígitos (sin ceros a la izquierda), si no, texto. */
const idMaterial = (m: string): string | number => (/^[1-9]\d{0,14}$/.test(m.trim()) ? Number(m.trim()) : m.trim());

/** Base Datos con los productos agregados al final de la hoja Fuente (no cambia la que recibe). */
export function agregarAFuente(c: ColumnasBaseDatos, altas: readonly AltaFuente[]): ColumnasBaseDatos {
  const hoja = hojaFuente(c);
  if (!hoja) throw new Error('La Base Datos guardada no trae la hoja Fuente.');
  const ya = new Set(hoja.filas.map(i => normal(valoresDe(c, i)[COL.material])));
  const n: ColumnasBaseDatos = { ...c, fecha: [...c.fecha], fila: [...c.fila], valores: [...c.valores], formato: [...c.formato], hoja: [...c.hoja], hojas: [...c.hojas] };
  let fila = hoja.filas.reduce((m, i) => Math.max(m, c.fila[i]), 1);
  for (const a of altas) {
    const problemas = problemasAlta(a);
    if (problemas.length) throw new Error(`${a.material}: ${problemas.join('; ')}.`);
    const k = normal(a.material);
    if (!k) throw new Error('Falta el material.');
    if (ya.has(k)) throw new Error(`${a.material} ya está en la hoja Fuente.`);
    ya.add(k);
    const v: (string | number | null)[] = new Array(COL.canal + 1).fill(null);
    v[COL.material] = idMaterial(a.material); v[COL.descripcion] = a.descripcion.trim() || null; v[COL.categoria] = a.categoria.trim(); v[COL.linea] = a.linea;
    v[COL.factor] = a.factor; v[COL.cc] = a.cc; v[COL.empaque] = a.empaque.trim(); v[COL.clase] = a.clase.trim();
    v[COL.hl] = Math.round(a.cc / 100_000 * 1e9) / 1e9; v[COL.canal] = a.canal.trim();
    n.fecha.push(0); n.fila.push(++fila); n.valores.push(JSON.stringify(v)); n.formato.push(null); n.hoja.push(hoja.indice);
  }
  if (hoja.def.columnas < COL.canal + 1) n.hojas[hoja.indice] = JSON.stringify({ ...hoja.def, columnas: COL.canal + 1 } satisfies HojaBaseDatos);
  return n;
}

/**
 * Una fila que registró la app (agregarAFuente): cerveza o malta con Canal y las columnas J a P vacías. Las filas del
 * Excel de cerveza y malta siempre traen Vida Útil, Mes, Estiba…; las que no (envases) tampoco traen Línea ni Canal.
 */
function registradaEnLaApp(v: readonly (string | number | null)[]): boolean {
  return LINEAS_FUENTE.some(l => normal(l) === normal(v[COL.linea])) && !!texto(v[COL.canal]) && v.length <= COL.canal + 1
    && v.slice(COL.hl + 1, COL.canal).every(x => texto(x) === '');
}

/**
 * Los productos que registró la app en la hoja Fuente guardada y que el archivo nuevo no trae (con su fila tal cual).
 * Los que se quitaron del Excel no se ofrecen: el Excel manda sobre sus propias filas.
 */
export function faltanEnFuente(nueva: ColumnasBaseDatos, guardada: ColumnasBaseDatos | null | undefined): { material: string; descripcion: string; valores: string }[] {
  const hn = hojaFuente(nueva), hg = guardada ? hojaFuente(guardada) : null;
  if (!hn || !hg || !guardada) return [];
  const trae = new Set(hn.filas.map(i => normal(valoresDe(nueva, i)[COL.material])));
  const r: { material: string; descripcion: string; valores: string }[] = [];
  for (const i of hg.filas) {
    const v = valoresDe(guardada, i);
    const k = normal(v[COL.material]);
    if (!k || esTitulo(v) || trae.has(k) || !registradaEnLaApp(v)) continue;
    trae.add(k);
    r.push({ material: texto(v[COL.material]), descripcion: texto(v[COL.descripcion]), valores: guardada.valores[i] });
  }
  return r;
}

/** El archivo nuevo de Base Datos con esos productos de la guardada al final de su hoja Fuente (sin cambiar el que recibe). */
export function conservarEnFuente(nueva: ColumnasBaseDatos, filas: readonly { valores: string }[]): ColumnasBaseDatos {
  const hoja = hojaFuente(nueva);
  if (!hoja || !filas.length) return nueva;
  const n: ColumnasBaseDatos = { ...nueva, fecha: [...nueva.fecha], fila: [...nueva.fila], valores: [...nueva.valores], formato: [...nueva.formato], hoja: [...nueva.hoja], hojas: [...nueva.hojas] };
  let fila = hoja.filas.reduce((m, i) => Math.max(m, nueva.fila[i]), 1);
  let ancho = hoja.def.columnas;
  for (const f of filas) {
    ancho = Math.max(ancho, (JSON.parse(f.valores) as unknown[]).length);
    n.fecha.push(0); n.fila.push(++fila); n.valores.push(f.valores); n.formato.push(null); n.hoja.push(hoja.indice);
  }
  if (ancho !== hoja.def.columnas) n.hojas[hoja.indice] = JSON.stringify({ ...hoja.def, columnas: ancho } satisfies HojaBaseDatos);
  return n;
}

// El archivo de Plantas llega distinto al formato original del «2.1. Plantas»: sin la fila de títulos, en «Hoja1», con
// los ceros escritos «-», textos con espacios, errores (#¡REF!) y las cifras en HL redondeadas a entero (es una copia de
// lo que se ve, no de los valores). Aquí se convierte al formato original (las 43 columnas de la hoja ZEXI del 2.1, de
// Fecha a Semana): se limpia, se completan los datos que falten (Factor, CC, CD, Canal, Categoría, Empaque…) con el
// mismo archivo, con lo ya guardado y con los centros de las plantas, y se recalculan las fórmulas del Excel (Hl =
// unidades / Brr, PT Piso = Hl × CC / 100000, llaves, mes y semana) con todos sus decimales.
// Sirve en el navegador (inventario-worker) y en Node (pruebas).
import type { ValorCelda } from './hoja-xml.ts';
import { armadorInventario } from './inventario.ts';
import type { ColumnasInventario, DefinicionCache, LecturaInventario } from './inventario.ts';
import { MESES } from './t1.ts';

/** Las columnas de la hoja ZEXI del «2.1. Plantas» (A a AQ), en su orden. */
export const COLUMNAS_PLANTAS = ['Fecha', 'Material', 'Descripción Material', 'Ce.', 'Alm.', 'Libre utiliz.', 'In control-cal', 'Bloqueado 1', 'Total General', 'UMB', 'Brr', 'Libre', 'control-cal', 'Bloqueado 2', 'Total General2',
  'Factor', 'CC', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'CD', 'Regional', 'Llave In', 'Llave', 'Llave 3', 'Capacidad', 'Canal', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'Safety Stock', 'Stock Máx', 'Preventa',
  'No Show', 'Producción', 'Categorías', 'SO', 'FRC W', 'Mes', 'Empaque', 'Semana'] as const;
const C = Object.fromEntries(COLUMNAS_PLANTAS.map((n, i) => [n, i])) as Record<(typeof COLUMNAS_PLANTAS)[number], number>;
/** Otros títulos con los que llega una columna (el ZEXI de la Regional los escribe distinto). */
const ALIAS: Record<string, string> = { 'libre util': 'libre utiliz.', um: 'umb', 'in control0cal': 'in control-cal', hl: 'libre', 'total general 2': 'total general2' };

/** CD de cada centro de las plantas (como en Base Datos), para las filas que llegan sin CD. */
export const CENTROS_PLANTA: Readonly<Record<string, string>> = { AG01: 'Barranquilla', BA02: 'Bucaramanga', BA04: 'Tibasosa', BA26: 'Tocancipá', BA28: 'Atlántico', CV01: 'Yumbo', UN01: 'Itagüí' };

/** Lo ya guardado (plantas e inventario) para completar lo que falte: por material y por centro. */
export interface ReferenciasPlantas {
  materiales: Record<string, { factor?: number; cc?: number; canal?: string; categoria?: string; empaque?: string }>;
  centros: Record<string, { cd?: string; regional?: string }>;
  /** Regional de cada centro según Base Datos (hoja CDs), por código en mayúscula (AV10 → Norte): la usa el plan TMS. */
  regionales?: Record<string, string>;
}

/** Qué se hizo para dejar el archivo en el formato original (se muestra antes de guardar). */
export interface ConversionPlantas {
  /** Si el archivo traía la fila de títulos (si no, se usa el orden del formato original). */
  conTitulos: boolean;
  filas: number;
  /** Filas sin fecha, material o centro (vacías, totales, basura): no se guardan. */
  descartadas: number;
  /** Celdas limpiadas: «-» o errores que valen 0, textos con espacios, números escritos como texto. */
  limpiadas: number;
  /** Filas cuyo PT Piso, Calidad o Bloqueado cambió al recalcularlo con todos los decimales. */
  recalculadas: number;
  /** Por dato completado, en cuántas filas. */
  completadas: Record<string, number>;
  /** Filas que siguen sin CC (no se puede pasar a HL): quedan en 0. */
  sinFactor: number;
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const COLUMNAS_TEXTO = new Set([C['Descripción Material'], C['Ce.'], C['Alm.'], C.UMB, C.CD, C.Regional, C.Canal, C['Producción'], C['Categorías'], C.Mes, C.Empaque]);
const COLUMNAS_NUMERO = [C['Libre utiliz.'], C['In control-cal'], C['Bloqueado 1'], C['Total General'], C.Factor, C.CC, C.Capacidad, C['Tránsitos'], C.FRC, C.TMS, C['TMS D+1'], C['Safety Stock'], C['Stock Máx'], C.Preventa, C['No Show'], C.SO, C['FRC W'], C.Semana];

/** ¿La fila tiene la forma de un registro de plantas (fecha, material, centro, CD) y nada después de Semana? */
function pareceRegistro(v: readonly ValorCelda[]): boolean {
  const fecha = diaDe(v[C.Fecha]);
  return fecha !== null && !vacia(v[C.Material]) && /^[A-Z]{2}\d{2}$/i.test(String(v[C['Ce.']] ?? '').trim()) && v.slice(COLUMNAS_PLANTAS.length).every(vacia);
}
const vacia = (x: unknown) => x === null || x === undefined || String(x).trim() === '';

/** Día de Excel de una fecha (número o texto dd/mm/aaaa). */
function diaDe(x: unknown): number | null {
  if (typeof x === 'number') return x > 20000 && x < 80000 ? Math.floor(x) : null;
  const m = String(x ?? '').trim().match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  return m ? Math.round(Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1])) / 86_400_000) + 25_569 : null;
}

/** Número de una celda: «-», vacío y errores valen 0; «1.234,5» y «1,234.5» se entienden. Dice si hubo que limpiarla. */
function numero(x: unknown): { valor: number; limpia: boolean; vacio: boolean } {
  if (typeof x === 'number' && Number.isFinite(x)) return { valor: x, limpia: false, vacio: false };
  if (vacia(x)) return { valor: 0, limpia: false, vacio: true };
  const t = String(x).trim().replace(/\s/g, '');
  if (t === '-' || t.startsWith('#')) return { valor: 0, limpia: true, vacio: false };
  const texto = /^-?\d{1,3}(\.\d{3})*(,\d+)?$/.test(t) ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, '');
  const n = Number(texto);
  return { valor: Number.isFinite(n) ? n : 0, limpia: true, vacio: false };
}

/** Semana ISO del día (la que trae la hoja Semanas de Base Datos). */
function semanaIso(dia: number): number {
  const d = new Date(Date.UTC(1899, 11, 30) + dia * 86_400_000);
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  return Math.ceil(((d.getTime() - Date.UTC(d.getUTCFullYear(), 0, 1)) / 86_400_000 + 1) / 7);
}

/**
 * Convierte las filas leídas de la hoja al formato original. La fila de títulos (si la hay) dice qué hay en cada
 * columna; si no, se toma el orden del formato original.
 */
export function convertirFilasPlantas(crudas: readonly (readonly ValorCelda[])[], refs: ReferenciasPlantas | null = null): { filas: ValorCelda[][]; conversion: ConversionPlantas } {
  // Fila de títulos: la primera (de las 10 primeras) que tenga Fecha, Material y CD.
  let inicio = 0, posiciones: number[] = COLUMNAS_PLANTAS.map((_, i) => i), conTitulos = false;
  for (let i = 0; i < Math.min(10, crudas.length); i++) {
    const titulos = crudas[i].map(t => { const n = normal(t); return ALIAS[n] ?? n; });
    if (!['fecha', 'material', 'cd'].every(t => titulos.includes(t))) continue;
    posiciones = COLUMNAS_PLANTAS.map(n => titulos.indexOf(normal(n)));
    inicio = i + 1;
    conTitulos = true;
    break;
  }
  const conversion: ConversionPlantas = { conTitulos, filas: 0, descartadas: 0, limpiadas: 0, recalculadas: 0, completadas: {}, sinFactor: 0 };
  const completada = (dato: string) => { conversion.completadas[dato] = (conversion.completadas[dato] ?? 0) + 1; };

  // 1) Ordenar y limpiar.
  const filas: ValorCelda[][] = [];
  for (let i = inicio; i < crudas.length; i++) {
    const v = posiciones.map(p => (p < 0 ? null : crudas[i][p] ?? null));
    const dia = diaDe(v[C.Fecha]);
    const ce = String(v[C['Ce.']] ?? '').trim();
    if (dia === null || vacia(v[C.Material]) || !ce) { if (v.some(x => !vacia(x))) conversion.descartadas++; continue; }
    v[C.Fecha] = dia;
    v[C.Material] = typeof v[C.Material] === 'number' ? v[C.Material] : String(v[C.Material]).trim();
    for (const k of COLUMNAS_TEXTO) {
      const x = v[k];
      if (x === null || typeof x !== 'string') continue;
      const limpio = x.replace(/\s+/g, ' ').trim();
      if (limpio.startsWith('#')) { v[k] = null; conversion.limpiadas++; continue; }
      if (limpio !== x) conversion.limpiadas++;
      v[k] = limpio === '' ? null : limpio;
    }
    for (const k of COLUMNAS_NUMERO) {
      const n = numero(v[k]);
      if (n.limpia) conversion.limpiadas++;
      // Vacío queda vacío (para saber qué completar); «-» y errores valen 0.
      v[k] = n.vacio ? null : n.valor;
    }
    filas.push(v);
  }

  // 2) Completar lo que falte: primero con el mismo archivo, después con lo guardado y los centros de las plantas.
  const porMaterial = new Map<string, { factor?: number; cc?: number; canal?: string; categoria?: string; empaque?: string }>();
  const porCentro = new Map<string, { cd?: string; regional?: string }>();
  const positivo = (x: ValorCelda) => (typeof x === 'number' && x > 0 ? x : undefined);
  const texto = (x: ValorCelda) => (typeof x === 'string' && x ? x : undefined);
  for (const v of filas) {
    const m = porMaterial.get(String(v[C.Material])) ?? {};
    m.factor ??= positivo(v[C.Factor]); m.cc ??= positivo(v[C.CC]); m.canal ??= texto(v[C.Canal]); m.categoria ??= texto(v[C['Categorías']]); m.empaque ??= texto(v[C.Empaque]);
    porMaterial.set(String(v[C.Material]), m);
    const c = porCentro.get(String(v[C['Ce.']])) ?? {};
    c.cd ??= texto(v[C.CD]); c.regional ??= texto(v[C.Regional]);
    porCentro.set(String(v[C['Ce.']]), c);
  }
  for (const v of filas) {
    const mat = String(v[C.Material]), ce = String(v[C['Ce.']]);
    const m = porMaterial.get(mat), r = refs?.materiales[mat];
    const llenar = (col: number, dato: string, ...opciones: (string | number | undefined)[]) => {
      const actual = v[col];
      const falta = typeof actual === 'number' ? !(actual > 0) && (col === C.Factor || col === C.CC) : actual === null || actual === '';
      if (!falta) return;
      const x = opciones.find(o => o !== undefined && o !== '' && o !== 0);
      if (x !== undefined) { v[col] = x; completada(dato); }
    };
    llenar(C.Factor, 'Factor', m?.factor, r?.factor);
    llenar(C.CC, 'CC', m?.cc, r?.cc);
    llenar(C.CD, 'CD', porCentro.get(ce)?.cd, refs?.centros[ce]?.cd, CENTROS_PLANTA[ce]);
    llenar(C.Regional, 'Regional', porCentro.get(ce)?.regional, refs?.centros[ce]?.regional);
    llenar(C.Canal, 'Canal', m?.canal, r?.canal);
    llenar(C['Categorías'], 'Categoría', m?.categoria, r?.categoria);
    llenar(C.Empaque, 'Empaque', m?.empaque, r?.empaque);
  }

  // 3) Las fórmulas del Excel, con todos sus decimales (en el mismo orden de operaciones que la hoja).
  for (const v of filas) {
    const num = (k: number) => (typeof v[k] === 'number' ? v[k] as number : 0);
    const um = String(v[C.UMB] ?? '').trim();
    const brr = um === 'L' ? 30 : 1;
    const cc = num(C.CC);
    if (!(cc > 0)) conversion.sinFactor++;
    const antes = [v[C['PT Piso']], v[C.Calidad], v[C.Bloqueado]].map(x => numero(x).valor);
    v[C.Brr] = brr;
    v[C.Libre] = num(C['Libre utiliz.']) / brr;
    v[C['control-cal']] = num(C['In control-cal']) / brr;
    v[C['Bloqueado 2']] = num(C['Bloqueado 1']) / brr;
    v[C['Total General2']] = (v[C.Libre] as number) + (v[C['control-cal']] as number) + (v[C['Bloqueado 2']] as number);
    v[C['PT Piso']] = (v[C.Libre] as number) * (cc / 100000);
    v[C.Calidad] = (v[C['control-cal']] as number) * (cc / 100000);
    v[C.Bloqueado] = (v[C['Bloqueado 2']] as number) * (cc / 100000);
    v[C['Total HL']] = (v[C['PT Piso']] as number) + (v[C.Calidad] as number) + (v[C.Bloqueado] as number);
    if ([v[C['PT Piso']], v[C.Calidad], v[C.Bloqueado]].some((x, i) => Math.abs((x as number) - antes[i]) > 1e-9)) conversion.recalculadas++;
    if (v[C['Total General']] === null) v[C['Total General']] = num(C['Libre utiliz.']) + num(C['In control-cal']) + num(C['Bloqueado 1']);
    const dia = v[C.Fecha] as number;
    if (typeof v[C.Semana] !== 'number' || !(v[C.Semana] as number > 0)) v[C.Semana] = semanaIso(dia);
    if (!v[C.Mes]) v[C.Mes] = MESES[new Date(Date.UTC(1899, 11, 30) + dia * 86_400_000).getUTCMonth()];
    const ce = String(v[C['Ce.']]), mat = String(v[C.Material]);
    v[C['Llave In']] = `${ce}${mat}`;
    v[C.Llave] = `${ce}${mat}${dia}`;
    v[C['Llave 3']] = `${ce}${mat}${v[C.Semana]}`;
    for (const k of [C['Tránsitos'], C.FRC, C.TMS, C['TMS D+1'], C.Preventa, C['No Show'], C.SO, C['FRC W'], C.Capacidad]) if (v[k] === null) v[k] = 0;
  }
  conversion.filas = filas.length;
  return { filas, conversion };
}

/** ¿Estas filas (las primeras de una hoja) son del formato de Plantas, con o sin títulos? */
export function sonFilasPlantas(primeras: readonly (readonly ValorCelda[])[]): boolean {
  for (const v of primeras.slice(0, 10)) {
    const titulos = v.map(t => { const n = normal(t); return ALIAS[n] ?? n; });
    // Con títulos: los del 2.1 (de Fecha a Semana), sin las columnas que solo trae el ZEXI de la Regional.
    if (['fecha', 'material', 'ce.', 'cd', 'pt piso', 'semana'].every(t => titulos.includes(t))) return !titulos.includes('portafolio') && !titulos.includes('gerencia');
    if (pareceRegistro(v)) return true;
  }
  return false;
}

/** Arma el inventario de las plantas con las filas ya convertidas (todas: las plantas no tienen la regional Norte). */
export function lecturaPlantas(filas: readonly ValorCelda[][]): LecturaInventario {
  const def: DefinicionCache = { campos: COLUMNAS_PLANTAS.map(nombre => ({ nombre, compartidos: [] })), actualizado: null, registros: null };
  const armador = armadorInventario(def, new Map(), false);
  for (const v of filas) armador.agregar(v);
  return armador.terminar();
}

/** Lo ya guardado como referencia para completar: el último valor de cada material y de cada centro. */
export function referenciasPlantas(...guardados: (ColumnasInventario | null | undefined)[]): ReferenciasPlantas {
  const r: ReferenciasPlantas = { materiales: {}, centros: {} };
  for (const c of guardados) {
    if (!c) continue;
    for (let i = 0; i < c.fecha.length; i++) {
      const mat = c.materiales[c.material[i]];
      const codigo = mat.slice(0, mat.indexOf('|'));
      const m = (r.materiales[codigo] ??= {});
      const factor = c.factor?.[i], cc = c.cc?.[i];
      if (factor && factor > 0) m.factor = factor;
      if (cc && cc > 0) m.cc = cc;
      const canal = c.canales[c.canal[i]], categoria = c.categorias[c.categoria[i]], empaque = c.empaques[c.empaque[i]];
      if (canal) m.canal = canal;
      if (categoria) m.categoria = categoria;
      if (empaque) m.empaque = empaque;
      const centro = c.centros[c.centro[i]];
      if (centro) { const x = (r.centros[centro] ??= {}); const cd = c.cds[c.cd[i]]; if (cd) x.cd = cd; }
    }
  }
  return r;
}

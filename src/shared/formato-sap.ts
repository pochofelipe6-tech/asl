// El inventario de SAP: las columnas A a J de la hoja ZEXI del «1.1. Datos ZEXI» (Fecha, Material, Descripción
// Material, Ce., Alm., Libre Util, In control-cal, Bloqueado 1, Total General y UM), que se pegan a diario desde SAP.
// Con ellas la app arma las demás columnas de la hoja ZEXI (K a AZ) con las mismas fórmulas del Excel:
// - Brr = SI(UM="L";30;1); Hl, control-cal y Bloqueado 2 = unidades ÷ Brr; PT Piso, Calidad y Bloqueado = Hl × CC ÷ 100.000.
// - Lo que el Excel busca en «Base Datos» (base-datos.ts): Factor, CC, Canal, Categorías y Empaque de cada material
//   (hoja Fuente), Producción (Producción SKUs), CD y Regional de cada centro (CDs) y la Semana de cada día (Semanas).
//   Solo se guarda la Regional Norte (la de la hoja CDs). Si Base Datos no está guardada, o un material no está en su
//   hoja Fuente, se usa lo último guardado del inventario (y del de las plantas). La Capacidad de cada centro sale de
//   lo último guardado (el Excel la busca en su hoja Capacidades).
// - Lo que el Excel busca en su hoja Tránsitos: Tránsitos (ZLTIC), TMS (TMS CD), FRC W (FRC Semanal), TMS D+1,
//   Safety Stock y Stock Máx (DOI), Preventa (Venta), No Show y SO (No Show MTD y SO MTD), Bajas YTD, Portafolio y
//   Focos SAI. Las tablas que sube la jefa van primero; si no ha subido la de ese día, la de la hoja Tránsitos guardada.
//   La llave que no está da 0, como SI.ERROR(BUSCARV(…);0).
// - SAP sale en un archivo por sociedad (KOPPS y Bavaria; la de cada centro, de la hoja CDs de Base Datos) y la jefa
//   los pega juntos en la hoja ZEXI. Se suben uno tras otro: cada uno reemplaza solo los centros de su sociedad en su
//   día; de lo guardado de ese día se conservan las demás sociedades (sus columnas A a J) y se calcula todo junto,
//   ordenado por Ce., Alm. y Material como la hoja (la fórmula del TMS mira la fila de abajo).
// - FRC: el Excel lo busca en «5. Forecast Diario», que es el FRC W repartido por día con un peso fijo por día de la
//   semana (pesosFrc). La app usa el mismo peso que tienen los días guardados.
// Sirve en el navegador (Carga de datos) y en Node (pruebas).
import type { ValorCelda } from './hoja-xml.ts';
import { armadorInventario, filasInventario, inventarioDeDias } from './inventario.ts';
import type { ColumnasInventario, DefinicionCache, LecturaInventario } from './inventario.ts';
import { tablasTransitos } from './transitos-tablas.ts';
import type { ColumnasTablasTransitos } from './transitos-tablas.ts';
import type { ColumnasTransitos } from './transitos.ts';
import { fotosComplemento, lunesDe, normal, pesosFrc, semanaDeDia } from './formatos-carga.ts';
import type { ComplementosGuardados } from './formatos-carga.ts';
import { MESES, diaDeIso, fechaDeDia } from './t1.ts';
import { ccDeDescripcion } from './formato-transitos.ts';
import { partesNumero, separadorDecimal } from './numeros-sap.ts';

export { separadorDecimal };
import { maestrosBaseDatos } from './base-datos.ts';
import type { ColumnasBaseDatos } from './base-datos.ts';
import { CENTROS_PLANTA, COLUMNAS_PLANTAS, convertirFilasPlantas, lecturaPlantas } from './formato-plantas.ts';
import type { ConversionPlantas, ReferenciasPlantas } from './formato-plantas.ts';

// ---------- Lectura ----------
// Los archivos llegan como salen de SAP (uno de KOPPS y otro de Bavaria): Excel, .XLS de texto o de HTML. Se
// convierten solos a las columnas A a J de la hoja ZEXI, como lo hacía la jefa a mano: se ubican los títulos (con los
// nombres que usa SAP), se quitan las filas de encabezado, totales y líneas, los números escritos como texto se pasan a
// número (con coma o punto decimal, según el archivo), el material pierde los ceros a la izquierda, el Ce. y el Alm.
// quedan solo con su código, las filas sin Material o Ce. (como una tabla dinámica) toman los de arriba, las filas
// repetidas (mismo Material, Ce. y Alm.) se suman en una y el Total General que falte es Libre + Control + Bloqueado.

const CAMPOS_SAP = ['fecha', 'material', 'descripcion', 'centro', 'alm', 'libre', 'inControl', 'bloqueado1', 'total', 'um'] as const;
type CampoSap = (typeof CAMPOS_SAP)[number];
/** Títulos de cada columna: los de la hoja ZEXI y los que trae SAP (sin tildes, puntos ni mayúsculas). */
const TITULOS_SAP: Record<CampoSap, readonly string[]> = {
  fecha: ['fecha'],
  material: ['material', 'no material', 'n material', 'numero de material', 'numero material', 'cod material', 'codigo material', 'codigo de material'],
  descripcion: ['descripcion material', 'descripcion del material', 'texto breve de material', 'texto breve material', 'texto material', 'denominacion', 'descripcion'],
  centro: ['ce', 'centro', 'cen', 'planta'],
  alm: ['alm', 'almacen', 'almac'],
  libre: ['libre util', 'libre utiliz', 'libre utilizacion', 'libre', 'stock libre', 'stock libre utilizacion', 'libre utilizac'],
  inControl: ['in control-cal', 'in control0cal', 'en control calidad', 'en control de calidad', 'control calidad', 'control de calidad', 'en ctrl calidad', 'en control cal', 'en inspeccion de calidad', 'inspeccion de calidad', 'stock en control de calidad'],
  bloqueado1: ['bloqueado 1', 'bloqueado', 'stock bloqueado'],
  total: ['total general', 'total', 'stock total'],
  um: ['um', 'umb', 'unidad medida base', 'unidad de medida base', 'un medida base', 'unidad de medida', 'unidad'],
};
const OBLIGATORIOS: readonly CampoSap[] = ['material', 'centro', 'alm', 'libre', 'um'];
/** Títulos que dicen que el archivo ya trae las columnas calculadas (es el 1.1 o el 2.1, no solo lo de SAP). */
const DE_OTRO_FORMATO = ['pt piso', 'cd', 'total hl'];
/** Un título sin tildes, mayúsculas, puntos ni signos («Libre utiliz.» → «libre utiliz»). */
const titulo = (x: unknown) => normal(x).replace(/[.:#°º]/g, '').replace(/\s+/g, ' ').trim();
const ALIAS = Object.fromEntries(CAMPOS_SAP.map(c => [c, TITULOS_SAP[c].map(titulo)])) as Record<CampoSap, string[]>;

/** Columnas del archivo (desde 0) y la fila de sus títulos (−1 si no trae). */
export interface UbicacionSap { titulos: number; col: Record<CampoSap, number> }

/** Una fila de SAP (columnas A a J). fecha: null si el archivo no trae la columna Fecha. */
export interface FilaSap { fecha: number | null; material: string; descripcion: string; centro: string; alm: string; libre: number; inControl: number; bloqueado1: number; total: number; um: string }
/** Lo que se le arregló al archivo para dejarlo como la hoja ZEXI (para decirlo al revisar). */
export interface ConversionSap {
  /** Fila de los títulos en el archivo (desde 1; 0 si no trae) y filas de encabezado de SAP antes de ellos. */
  filaTitulos: number; encabezado: number;
  /** Separador decimal de los números escritos como texto (null: no traían decimales). */
  separadorDecimal: ',' | '.' | null;
  /** Números escritos como texto («1.568.640», «19,656.000», «12-») que se pasaron a número. */
  numerosTexto: number;
  /** Celdas con «-» o errores (#N/D) que quedan en 0. */
  guiones: number;
  /** Materiales con ceros a la izquierda (000000000000001428 → 1428). */
  ceros: number;
  /** Ce. o Alm. con el nombre pegado («AV10 CD Turbaco» → AV10). */
  codigos: number;
  /** Filas sin Material o Ce. (como una tabla dinámica) que toman los de la fila de arriba. */
  rellenadas: number;
  /** Filas repetidas (mismo día, Material, Ce., Alm. y UM) que se sumaron en una. */
  sumadas: number;
  /** Filas sin Total General: Libre + Control + Bloqueado. */
  totalCalculado: number;
  /** Textos con espacios de más. */
  espacios: number;
}
export interface LecturaSap {
  filas: FilaSap[];
  /** Si el archivo traía los títulos (si no, se tomó el orden de la hoja ZEXI: A Fecha … J UM). */
  conTitulos: boolean;
  /** Si el archivo no trae la columna Fecha (el día se elige al revisar). */
  sinFecha: boolean;
  /** Filas sin material, centro o fecha (encabezados de SAP, totales, líneas…): no se usan. */
  descartadas: number;
  /** Celdas arregladas: «-», errores, espacios de más o números escritos como texto. */
  limpiadas: number;
  conversion?: ConversionSap;
}

const vacia = (x: unknown) => x === null || x === undefined || String(x).trim() === '';
const esCentro = (x: unknown) => /^[A-Z]{2}\d{2}$/i.test(String(x ?? '').trim());

/** Por los títulos (en las primeras filas, después del encabezado del reporte de SAP), sin las columnas ya calculadas. */
export function ubicarSap(filas: readonly (readonly ValorCelda[])[]): UbicacionSap | null {
  for (let r = 0; r < Math.min(40, filas.length); r++) {
    const titulos = filas[r].map(titulo);
    if (DE_OTRO_FORMATO.some(t => titulos.includes(t))) continue;
    const col = Object.fromEntries(CAMPOS_SAP.map(c => [c, titulos.findIndex(t => ALIAS[c].includes(t))])) as Record<CampoSap, number>;
    if (OBLIGATORIOS.every(c => col[c] >= 0)) return { titulos: r, col };
  }
  return null;
}

/** Sin títulos (solo con el botón de SAP): las filas tienen el orden de la hoja ZEXI, de A (Fecha) a J (UM), y nada más. */
export function ubicarSapSinTitulos(filas: readonly (readonly ValorCelda[])[]): UbicacionSap | null {
  const parece = (v: readonly ValorCelda[]) => diaDe(v[0]) !== null && !vacia(v[1]) && esCentro(v[3]) && esCentro(v[4]) && typeof v[9] === 'string' && v.slice(10).every(vacia);
  if (!filas.slice(0, 10).some(parece)) return null;
  return { titulos: -1, col: Object.fromEntries(CAMPOS_SAP.map((c, i) => [c, i])) as Record<CampoSap, number> };
}

/** Día de Excel de una fecha: número o texto dd/mm/aaaa, dd.mm.aaaa o aaaa-mm-dd. */
function diaDe(x: unknown): number | null {
  if (typeof x === 'number') return Number.isFinite(x) && x >= 36_526 && x < 73_051 ? Math.floor(x) : null;
  const t = String(x ?? '').trim();
  let m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(t);
  if (m) return valida(Number(m[3]), Number(m[2]), Number(m[1]));
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  return m ? valida(Number(m[1]), Number(m[2]), Number(m[3])) : null;
}
function valida(a: number, m: number, d: number): number | null {
  if (a < 2000 || a > 2099 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const dia = diaDeIso(`${a}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`);
  return Number.isFinite(dia) ? dia : null;
}

/** Número de una celda: «-», vacío y errores valen 0; el texto se lee con el separador decimal del archivo. */
function numero(x: unknown, decimal: ',' | '.' | null): { valor: number; tipo: 'numero' | 'texto' | 'guion' | 'vacio' } {
  if (typeof x === 'number') return Number.isFinite(x) ? { valor: x, tipo: 'numero' } : { valor: 0, tipo: 'guion' };
  if (vacia(x)) return { valor: 0, tipo: 'vacio' };
  const p = partesNumero(String(x).trim());
  if (!p) return { valor: 0, tipo: 'guion' };
  const limpio = decimal === ',' ? p.cuerpo.replace(/\./g, '').replace(',', '.') : decimal === '.' ? p.cuerpo.replace(/,/g, '') : p.cuerpo.replace(/[.,]/g, '');
  const n = Number(limpio);
  return Number.isFinite(n) ? { valor: p.negativo ? -n : n, tipo: 'texto' } : { valor: 0, tipo: 'guion' };
}

/** Las filas de SAP del archivo (después de los títulos, si los trae), convertidas a las columnas A a J de la hoja ZEXI. */
export function leerSap(crudas: readonly (readonly ValorCelda[])[], u: UbicacionSap): LecturaSap {
  const conv: ConversionSap = { filaTitulos: u.titulos + 1, encabezado: 0, separadorDecimal: null, numerosTexto: 0, guiones: 0, ceros: 0, codigos: 0, rellenadas: 0, sumadas: 0, totalCalculado: 0, espacios: 0 };
  const r: LecturaSap = { filas: [], conTitulos: u.titulos >= 0, sinFecha: u.col.fecha < 0, descartadas: 0, limpiadas: 0, conversion: conv };
  for (let i = 0; i < u.titulos; i++) if (!crudas[i].every(vacia)) conv.encabezado++;
  const celda = (v: readonly ValorCelda[], c: CampoSap) => (u.col[c] < 0 ? null : v[u.col[c]] ?? null);
  const CANTIDADES = ['libre', 'inControl', 'bloqueado1', 'total'] as const;
  // El separador decimal, mirando los números escritos como texto de todo el archivo.
  const textos: string[] = [];
  for (let i = u.titulos + 1; i < crudas.length && textos.length < 20_000; i++) for (const c of CANTIDADES) { const x = celda(crudas[i], c); if (typeof x === 'string') textos.push(x); }
  const decimal = separadorDecimal(textos);
  conv.separadorDecimal = decimal;
  const texto = (v: readonly ValorCelda[], c: CampoSap) => {
    const x = celda(v, c);
    if (x === null) return '';
    const t = String(x).replace(/\s+/g, ' ').trim();
    if (t !== String(x) && typeof x === 'string') conv.espacios++;
    return t.startsWith('#') ? '' : t;
  };
  /** El código del Ce. o del Alm. aunque venga con el nombre pegado («AV10 CD Turbaco», «1001 - Bodega»). */
  const codigo = (t: string, patron: RegExp) => {
    const m = patron.exec(t);
    if (!m) return t;
    if (m[1].length !== t.length) conv.codigos++;
    return m[1];
  };
  const posicion = new Map<string, number>();
  let arriba: { material: string; descripcion: string; centro: string } | null = null;
  for (let i = u.titulos + 1; i < crudas.length; i++) {
    const v = crudas[i];
    if (v.every(vacia)) continue;
    const cantidades = CANTIDADES.map(c => celda(v, c));
    const conCantidades = cantidades.some(x => !vacia(x));
    let alm = codigo(texto(v, 'alm').toUpperCase(), /^([A-Z0-9]{4})(?:\b|$)/);
    let centro = codigo(texto(v, 'centro').toUpperCase(), /^([A-Z]{2}\d{2})(?:\b|$)/);
    const materialCrudo = celda(v, 'material');
    let material = typeof materialCrudo === 'number' ? String(materialCrudo) : String(materialCrudo ?? '').trim();
    let descripcion = texto(v, 'descripcion');
    // Como una tabla dinámica: si falta el Ce. o el Material, son los de la fila de arriba (solo en filas con Alm. y cantidades).
    let rellenada = false;
    if (!centro && alm && conCantidades && arriba) { centro = arriba.centro; rellenada = true; }
    if (!material && esCentro(centro) && alm && conCantidades && arriba) { material = arriba.material; descripcion ||= arriba.descripcion; rellenada = true; }
    if (/^0+\d/.test(material)) { material = material.replace(/^0+(?=\d)/, ''); conv.ceros++; }
    const fecha = r.sinFecha ? null : diaDe(celda(v, 'fecha'));
    // Fuera: encabezados repetidos, totales («Total 1428», «Total general»), líneas «-----» y filas sin centro.
    if (!/^[A-Z0-9][A-Z0-9-]*$/i.test(material) || !esCentro(centro) || !alm || (!r.sinFecha && fecha === null)) { r.descartadas++; continue; }
    if (rellenada) conv.rellenadas++;
    arriba = { material, descripcion, centro };
    const n = CANTIDADES.map(c => numero(celda(v, c), decimal));
    for (const x of n) { if (x.tipo === 'texto') conv.numerosTexto++; else if (x.tipo === 'guion') conv.guiones++; }
    const [libre, inControl, bloqueado1] = n.map(x => x.valor);
    const total = n[3].tipo === 'vacio' || u.col.total < 0 ? (conv.totalCalculado++, libre + inControl + bloqueado1) : n[3].valor;
    const um = texto(v, 'um').toUpperCase();
    // Mismo día, Material, Ce., Alm. y UM: se suman en una fila (la hoja ZEXI tiene una por cada uno).
    const llave = `${fecha}|${material}|${centro}|${alm}|${um}`;
    const ya = posicion.get(llave);
    if (ya !== undefined) {
      const f = r.filas[ya];
      f.libre += libre; f.inControl += inControl; f.bloqueado1 += bloqueado1; f.total += total;
      f.descripcion ||= descripcion;
      conv.sumadas++;
      continue;
    }
    posicion.set(llave, r.filas.length);
    r.filas.push({ fecha, material, descripcion, centro, alm, libre, inControl, bloqueado1, total, um });
  }
  r.limpiadas = conv.numerosTexto + conv.guiones + conv.espacios;
  return r;
}

// ---------- Cálculo de la hoja ZEXI ----------

/** Lo guardado con que se calculan las demás columnas. */
export interface FuentesZexi {
  /** El inventario guardado: de ahí salen los datos de Base Datos y Capacidades, y el peso del FRC de cada día. */
  guardado: ColumnasInventario | null;
  /** El inventario de las plantas guardado: los datos de los materiales que aún no han salido en el de la regional. */
  plantas?: ColumnasInventario | null;
  /** Las tablas de la hoja Tránsitos guardadas (del último 1.1). */
  tablas: ColumnasTablasTransitos | null;
  /** El bloque ZLTIC de la hoja Tránsitos guardado (del último 1.1). */
  zltic: ColumnasTransitos | null;
  /** Las tablas que subió la jefa (ZLTIC, TMS CD y FRC Semanal), que van antes que las de la hoja Tránsitos. */
  jefa: ComplementosGuardados;
  /** Base Datos guardada: de ahí salen los datos de cada material y centro, y la semana de cada día. */
  baseDatos?: ColumnasBaseDatos | null;
}

type Origen = 'jefa' | 'hoja' | null;
export interface DiaCalculado {
  dia: number; filas: number;
  /** De dónde salieron Tránsitos (ZLTIC), TMS (TMS CD) y FRC W (FRC Semanal): la tabla de la jefa, la hoja Tránsitos guardada o ninguna (en 0). */
  zltic: Origen; tms: Origen; frcW: Origen;
  /** FRC del día = FRC W × peso (null: no hay con qué calcularlo y queda en 0). */
  peso: number | null;
  /**
   * Con Base Datos: las sociedades que trae el archivo ese día (KOPPS, Bavaria), las filas guardadas de otras
   * sociedades que se conservan, y las sociedades que salían en el último día guardado y aún faltan ese día.
   */
  sociedades: string[]; conservadas: { sociedad: string; filas: number }[]; faltan: string[];
}
export interface CalculoSap {
  lectura: LecturaInventario;
  /** Si los datos de los materiales y centros salieron de Base Datos (si no, de lo último guardado). */
  baseDatos: boolean;
  dias: DiaCalculado[];
  /**
   * Materiales que no están en la hoja Fuente de Base Datos (sin Base Datos: que nunca han salido en el inventario
   * guardado, o sin CC): sus datos salen de lo último guardado, del inventario de las plantas o, si tampoco están ahí,
   * el CC sale de la descripción («330cc», «1.5L»); sin eso, quedan en 0 HL.
   */
  nuevos: { material: string; descripcion: string; de: 'guardado' | 'plantas' | 'descripcion' | null }[];
  /** Centros que no son de la Regional Norte (según la hoja CDs; sin Base Datos, los que nunca han salido en el inventario): no se guardan. */
  fuera: { centro: string; filas: number }[];
  /**
   * Productos que no están en la hoja Fuente de Base Datos (licores y otros que SAP trae): la hoja ZEXI del Excel no
   * los tiene (ninguno de sus días), así que no se montan. Sin Base Datos no se quita nada.
   */
  sinFuente: SinFuente[];
}
export interface SinFuente { material: string; descripcion: string; filas: number }
/** Quita las filas de productos que no están en la hoja Fuente (como la hoja ZEXI del Excel) y dice cuáles fueron. */
function quitarSinFuente<T extends FilaSap>(filas: readonly T[], base: ReturnType<typeof maestrosBaseDatos>): { filas: T[]; sinFuente: SinFuente[] } {
  if (!base) return { filas: [...filas], sinFuente: [] };
  const quitados = new Map<string, SinFuente>();
  const quedan = filas.filter(f => {
    if (base.material.has(normal(f.material))) return true;
    const x = quitados.get(f.material) ?? { material: f.material, descripcion: f.descripcion, filas: 0 };
    x.filas++;
    quitados.set(f.material, x);
    return false;
  });
  return { filas: quedan, sinFuente: [...quitados.values()].sort((a, b) => b.filas - a.filas || a.material.localeCompare(b.material)) };
}

/** Los productos del archivo que no están en la hoja Fuente de esa Base Datos (ninguno si no hay Base Datos). */
export function sinFuenteDe(filas: readonly FilaSap[], baseDatos: ColumnasBaseDatos | null | undefined): SinFuente[] {
  return quitarSinFuente(filas, maestrosBaseDatos(baseDatos)).sinFuente;
}

/** Columnas de la hoja ZEXI que lee armadorInventario (inventario.ts), en el orden en que se arma cada fila. */
const NOMBRES = ['Fecha', 'Material', 'Descripción Material', 'Ce.', 'Alm.', 'Libre Util', 'In control-cal', 'Bloqueado 1', 'Total General', 'UM', 'Brr', 'Factor', 'CC',
  'PT Piso', 'Calidad', 'Bloqueado', 'CD', 'Regional', 'Capacidad', 'Canal', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'Safety Stock', 'Stock Máx', 'Preventa', 'No Show',
  'Producción', 'Categorías', 'SO', 'FRC W', 'Empaque', 'Portafolio', 'Focos SAI', 'No Show MTD', 'SO MTD', 'Bajas YTD'] as const;

interface DatosMaterial { fecha: number; descripcion: string; factor: number | null; cc: number | null; canal: string; categoria: string; empaque: string; produccion: string }

/** Lo último guardado de cada material (lo que el Excel busca en la hoja Fuente de Base Datos). */
function datosMateriales(g: ColumnasInventario | null | undefined): Map<string, DatosMaterial> {
  const material = new Map<string, DatosMaterial>();
  if (!g) return material;
  const produccion = (i: number) => { const idx = g.produccion, v = g.producciones; return idx && v ? v[idx[i]] ?? '' : ''; };
  for (let i = 0; i < g.fecha.length; i++) {
    const fecha = g.fecha[i];
    const m = g.materiales[g.material[i]], corte = m.indexOf('|');
    const codigo = m.slice(0, corte);
    const x = material.get(codigo);
    if (x && fecha < x.fecha) continue;
    const factor = g.factor?.[i] ?? null, cc = g.cc?.[i] ?? null;
    material.set(codigo, {
      fecha, descripcion: m.slice(corte + 1) || x?.descripcion || '',
      factor: factor && factor > 0 ? factor : x?.factor ?? null, cc: cc && cc > 0 ? cc : x?.cc ?? null,
      canal: g.canales[g.canal[i]] || x?.canal || '', categoria: g.categorias[g.categoria[i]] || x?.categoria || '', empaque: g.empaques[g.empaque[i]] || x?.empaque || '',
      produccion: produccion(i) || x?.produccion || '',
    });
  }
  return material;
}

/**
 * Lo que el Excel busca en Base Datos y en su hoja Capacidades, de lo último guardado: cada material (del inventario
 * y, si no está, del de las plantas), el CD y la capacidad de cada centro, y la capacidad de cada CD.
 */
function maestros(g: ColumnasInventario | null, plantas: ColumnasInventario | null | undefined) {
  const material = datosMateriales(g), dePlantas = datosMateriales(plantas);
  const centro = new Map<string, { fecha: number; cd: string; capacidad: number | null }>();
  const cd = new Map<string, { fecha: number; capacidad: number }>();
  if (!g) return { material, dePlantas, centro, cd };
  for (let i = 0; i < g.fecha.length; i++) {
    const fecha = g.fecha[i];
    const ce = g.centros[g.centro[i]];
    const y = centro.get(ce);
    if (ce && (!y || fecha >= y.fecha)) centro.set(ce, { fecha, cd: g.cds[g.cd[i]], capacidad: g.capacidadZexi?.[i] ?? y?.capacidad ?? null });
    const nombre = g.cds[g.cd[i]];
    const z = cd.get(nombre);
    if (!z || fecha >= z.fecha) cd.set(nombre, { fecha, capacidad: g.capacidad[i] });
  }
  return { material, dePlantas, centro, cd };
}

const cifra = (x: ValorCelda | undefined) => (typeof x === 'number' && Number.isFinite(x) ? x : 0);
const dia = (x: ValorCelda | undefined, fecha: number) => (fecha > 0 ? fecha : typeof x === 'number' ? Math.floor(x) : NaN);
/** Lo que devuelve BUSCARV: la celda vacía da 0 y un texto («-») queda como texto (la hoja ZEXI lo guarda vacío). */
const celda = (x: ValorCelda | undefined): ValorCelda => (typeof x === 'number' ? x : vacia(x) ? 0 : String(x).trim());

/** Las búsquedas de la hoja ZEXI en la hoja Tránsitos guardada (la llave que se repite: vale la primera, como BUSCARV). */
function buscadores(c: ColumnasTablasTransitos | null) {
  const tablas = c ? tablasTransitos(c) : [];
  const mapa = <T>(nombre: string, clave: (v: readonly ValorCelda[], fecha: number) => string, valor: (v: readonly ValorCelda[]) => T) => {
    const m = new Map<string, T>();
    for (const f of tablas.find(t => t.nombre === nombre)?.filas ?? []) {
      const k = clave(f.valores, f.fecha);
      if (k && !m.has(k)) m.set(k, valor(f.valores));
    }
    return m;
  };
  // Llave 2 = llave & fecha (el día de Excel): se arma con sus columnas, como la fórmula de la hoja.
  const conFecha = (iLlave: number, iFecha: number) => (v: readonly ValorCelda[], fecha: number) => (vacia(v[iLlave]) ? '' : `${normal(v[iLlave])}${dia(v[iFecha], fecha)}`);
  const sola = (i: number) => (v: readonly ValorCelda[]) => normal(v[i]);
  // Los días que trae la tabla TMS CD y las semanas que trae FRC Semanal (para decir de dónde salió cada dato).
  const diasTms = new Set((tablas.find(t => t.nombre === 'TMS CD')?.filas ?? []).map(f => dia(f.valores[1], f.fecha)));
  const semanasFrc = new Set((tablas.find(t => t.nombre === 'FRC Semanal')?.filas ?? []).map(f => cifra(f.valores[0])));
  return {
    diasTms, semanasFrc,
    tmsCd: mapa('TMS CD', conFecha(2, 1), v => celda(v[3])),
    tmsD1: mapa('TMS D+1', conFecha(2, 1), v => celda(v[3])),
    venta: mapa('Venta', conFecha(2, 1), v => celda(v[3])),
    frcSemanal: mapa('FRC Semanal', sola(1), v => celda(v[2])),
    doi: mapa('DOI (Min, Máx, TGT)', sola(0), v => [celda(v[1]), celda(v[2])] as const),
    // Llave Mes = Mes & Llave In (el mes en letras, como TEXTO(fecha;"mmmm")).
    noShowMtd: mapa('No Show MTD', v => (vacia(v[2]) ? '' : `${normal(v[1])}${normal(v[2])}`), v => celda(v[3])),
    soMtd: mapa('SO MTD', v => (vacia(v[2]) ? '' : `${normal(v[1])}${normal(v[2])}`), v => celda(v[3])),
    bajas: mapa('Bajas YTD', sola(0), v => celda(v[1])),
    // La llave del portafolio es CD & SKU (columnas CA y CB); devuelve la etiqueta (columna CD).
    portafolio: mapa('Portafolio por gerencia', v => (vacia(v[2]) ? '' : `${normal(v[2])}${normal(v[3])}`), v => (typeof v[5] === 'string' ? v[5].trim() : '')),
    focosSai: mapa('Focos SAI', sola(0), v => (vacia(v[1]) ? '0' : String(v[1]).trim())),
  };
}

/**
 * Arma la hoja ZEXI de los días del archivo de SAP. diaSinFecha: el día que se les pone si el archivo no trae la
 * columna Fecha. Las filas quedan en el orden del archivo (la fórmula del TMS mira la fila de abajo).
 */
export function calcularZexiSap(sap: LecturaSap, fuentes: FuentesZexi, diaSinFecha: number | null = null): CalculoSap {
  const m = maestros(fuentes.guardado, fuentes.plantas);
  const base = maestrosBaseDatos(fuentes.baseDatos);
  const b = buscadores(fuentes.tablas);
  const peso = pesosFrc(fuentes.guardado ? fuentes.guardado.fecha.map((fecha, i) => ({ fecha, frc: fuentes.guardado!.frc[i], zexi: { frcW: fuentes.guardado!.frcW?.[i] ?? null } })) : []);
  const fotos = (t: 'zltic' | 'tms_cd' | 'frc_semanal') => new Map(fotosComplemento(fuentes.jefa[t]).map(f => [f.dia, f.valores]));
  const jefaZltic = fotos('zltic'), jefaTms = fotos('tms_cd'), jefaFrc = fotos('frc_semanal');
  // Todas las semanas que subió la jefa juntas (la más reciente manda): si la semana de Base Datos no es la del lunes
  // (p. ej. del 25 al 27 de diciembre de 2026 la hoja Semanas dice 51), el BUSCARV la encuentra igual en la tabla.
  const jefaFrcTodas = new Map<string, number>();
  for (const [, valores] of [...jefaFrc].sort((x, y) => x[0] - y[0])) for (const [k, v] of valores) jefaFrcTodas.set(k, v);
  // El ZLTIC de la hoja Tránsitos guardada, por día y llave (Ce. + Material).
  const hojaZltic = new Map<number, Map<string, number>>();
  const z = fuentes.zltic;
  if (z) for (let i = 0; i < z.fecha.length; i++) {
    let d = hojaZltic.get(z.fecha[i]);
    if (!d) { d = new Map(); hojaZltic.set(z.fecha[i], d); }
    const mat = z.materiales[z.material[i]];
    const k = normal(`${z.centros[z.centro[i]]}${mat.slice(0, mat.indexOf('|'))}`);
    if (!d.has(k)) d.set(k, z.hl[i]);
  }

  const def: DefinicionCache = { campos: NOMBRES.map(nombre => ({ nombre, compartidos: [] })), actualizado: null, registros: null };
  const capacidades = new Map([...m.cd].map(([cd, x]) => [normal(cd), x.capacidad]));
  const armador = armadorInventario(def, capacidades, true);
  const porDia = new Map<number, DiaCalculado>();
  // Los materiales sin datos en el inventario guardado: de las plantas o, solo el CC, de la descripción.
  type Nuevo = { material: string; descripcion: string; de: 'guardado' | 'plantas' | 'descripcion' | null; datos: DatosMaterial | undefined };
  const nuevos = new Map<string, Nuevo>();
  const deBase = new Map<string, DatosMaterial>();
  const datosDe = (f: FilaSap): DatosMaterial | undefined => {
    const k = normal(f.material);
    const x = m.material.get(f.material);
    // Producción: si el material no está en Producción SKUs, el Excel pone 0 (SI.ERROR).
    const produccion = base ? base.produccion.get(k) ?? '0' : x?.produccion || '0';
    const fuente = base?.material.get(k);
    if (fuente) {
      let d = deBase.get(k);
      if (!d) { d = { fecha: 0, descripcion: x?.descripcion ?? '', ...fuente, produccion }; deBase.set(k, d); }
      return d;
    }
    if (!base && x?.cc) return x;
    let n = nuevos.get(f.material);
    if (!n) {
      const p = m.dePlantas.get(f.material);
      const descripcion = f.descripcion || x?.descripcion || p?.descripcion || '';
      const cc = x?.cc || p?.cc ? null : ccDeDescripcion(descripcion);
      n = x?.cc ? { material: f.material, descripcion, de: 'guardado', datos: { ...x, produccion } }
        : p?.cc ? { material: f.material, descripcion, de: 'plantas', datos: { ...p, produccion } }
          : { material: f.material, descripcion, de: cc ? 'descripcion' : null, datos: { fecha: 0, descripcion, factor: x?.factor ?? null, cc, canal: x?.canal ?? '', categoria: x?.categoria ?? '', empaque: x?.empaque ?? '', produccion } };
      nuevos.set(f.material, n);
    }
    return n.datos;
  };
  // CD y Regional de cada centro: de la hoja CDs (sin Base Datos, del inventario guardado: siempre Norte).
  const centroDe = (ce: string) => {
    const g = m.centro.get(ce);
    if (!base) return g ? { cd: g.cd, regional: 'Norte', capacidad: g.capacidad } : null;
    const c = base.centro.get(normal(ce));
    return c && normal(c.regional) === 'norte' ? { cd: c.cd, regional: c.regional, capacidad: g?.capacidad ?? null } : null;
  };
  const fuera = new Map<string, number>();

  // Las filas del archivo con su día y, de lo guardado de esos días, las de las sociedades que el archivo no trae.
  const conFecha = sap.filas.map(f => {
    const fecha = f.fecha ?? diaSinFecha;
    if (fecha === null) throw new Error('Elige el día del inventario: el archivo no trae la columna Fecha.');
    return { ...f, fecha };
  });
  const { filas: propias, sinFuente } = quitarSinFuente(conFecha, base);
  if (!propias.length && sinFuente.length) throw new Error('Ningún producto del archivo está en la hoja Fuente de Base Datos.');
  const sociedadDe = (ce: string) => base?.centro.get(normal(ce))?.sociedad ?? '';
  const sociedades = new Map<number, { trae: Set<string>; conservadas: Map<string, number>; faltan: string[] }>();
  let filas: (FilaSap & { fecha: number })[] = propias;
  const g = fuentes.guardado;
  if (base && g?.fecha.length) {
    for (const f of propias) {
      let s = sociedades.get(f.fecha);
      if (!s) { s = { trae: new Set(), conservadas: new Map(), faltan: [] }; sociedades.set(f.fecha, s); }
      const soc = sociedadDe(f.centro);
      if (soc) s.trae.add(soc);
    }
    const guardados = new Set(g.fecha);
    const ultimo = g.fecha.reduce((a, b) => Math.max(a, b), 0);
    const esperadas = [...new Set(g.fecha.flatMap((d, i) => (d === ultimo ? [sociedadDe(g.centros[g.centro[i]])] : [])).filter(Boolean))].sort();
    const extra: (FilaSap & { fecha: number })[] = [];
    for (const [dia, s] of sociedades) {
      for (const x of guardados.has(dia) ? filasInventario(inventarioDeDias(g, new Set([dia]))) : []) {
        const soc = sociedadDe(x.centro);
        if (!soc || s.trae.has(soc)) continue;
        s.conservadas.set(soc, (s.conservadas.get(soc) ?? 0) + 1);
        extra.push({ fecha: dia, material: x.codigo, descripcion: x.descripcion, centro: x.centro, alm: x.zexi.alm, libre: x.zexi.libre ?? 0, inControl: x.zexi.inControl ?? 0, bloqueado1: x.zexi.bloqueado1 ?? 0, total: x.unidades, um: x.zexi.um });
      }
      s.faltan = esperadas.filter(x => !s.trae.has(x) && !s.conservadas.has(x));
    }
    if (extra.length) {
      const material = (a: string, b: string) => { const x = Number(a), y = Number(b); return Number.isFinite(x) && Number.isFinite(y) ? x - y : a.localeCompare(b); };
      filas = [...propias, ...extra].sort((a, b) => a.fecha - b.fecha || a.centro.localeCompare(b.centro) || a.alm.localeCompare(b.alm) || material(a.material, b.material));
    }
  }

  filas.forEach((f, i) => {
    const fecha = f.fecha;
    const centro = centroDe(f.centro);
    if (!centro) { fuera.set(f.centro, (fuera.get(f.centro) ?? 0) + 1); return; }
    const mat = datosDe(f);
    const llaveIn = normal(`${f.centro}${f.material}`);
    const llave = `${llaveIn}${fecha}`;
    const semana = base?.semana.get(fecha) ?? semanaDeDia(fecha);
    const mes = MESES[fechaDeDia(fecha).getUTCMonth()];
    let d = porDia.get(fecha);
    if (!d) {
      const lunes = lunesDe(fecha);
      d = {
        dia: fecha, filas: 0, peso: peso(fecha),
        zltic: jefaZltic.has(fecha) ? 'jefa' : hojaZltic.has(fecha) ? 'hoja' : null,
        tms: jefaTms.has(fecha) ? 'jefa' : b.diasTms.has(fecha) ? 'hoja' : null,
        frcW: jefaFrc.has(lunes) ? 'jefa' : b.semanasFrc.has(semana) ? 'hoja' : null,
        sociedades: [...(sociedades.get(fecha)?.trae ?? [])].sort(),
        conservadas: [...(sociedades.get(fecha)?.conservadas ?? [])].map(([sociedad, n]) => ({ sociedad, filas: n })),
        faltan: sociedades.get(fecha)?.faltan ?? [],
      };
      porDia.set(fecha, d);
    }
    d.filas++;
    // K a U: Brr, Hl y HL con el CC del material.
    const brr = f.um.toUpperCase() === 'L' ? 30 : 1;
    const cc = mat?.cc ?? 0;
    const hl = f.libre / brr, control = f.inControl / brr, bloq = f.bloqueado1 / brr;
    // Tránsitos solo en los almacenes que terminan en 01 o 28; TMS si la fila de abajo es de un almacén que termina en 01.
    const alm = f.alm.slice(-2);
    const zltic = d.zltic === 'jefa' ? jefaZltic.get(fecha)!.get(llaveIn) : hojaZltic.get(fecha)?.get(llaveIn);
    const transitos = alm === '01' || alm === '28' ? zltic ?? 0 : 0;
    const abajo = filas[i + 1]?.alm.slice(-2) === '01';
    const tms = !abajo ? 0 : d.tms === 'jefa' ? jefaTms.get(fecha)!.get(llaveIn) ?? 0 : b.tmsCd.get(llave) ?? 0;
    const frcW: ValorCelda = d.frcW === 'jefa' ? jefaFrc.get(lunesDe(fecha))!.get(`${llaveIn}${semana}`) ?? jefaFrcTodas.get(`${llaveIn}${semana}`) ?? 0 : b.frcSemanal.get(`${llaveIn}${semana}`) ?? 0;
    const doi = b.doi.get(llaveIn);
    const noShow = b.noShowMtd.get(`${mes}${llaveIn}`) ?? 0, so = b.soMtd.get(`${mes}${llaveIn}`) ?? 0;
    const fila: ValorCelda[] = [
      fecha, f.material, f.descripcion || mat?.descripcion || '', f.centro, f.alm, f.libre, f.inControl, f.bloqueado1, f.total, f.um, brr, mat?.factor ?? 0, cc,
      hl * (cc / 100000), control * (cc / 100000), bloq * (cc / 100000), centro.cd, centro.regional, centro.capacidad ?? 0, mat?.canal ?? '', transitos,
      cifra(frcW) * (d.peso ?? 0), tms, b.tmsD1.get(llave) ?? 0, doi?.[0] ?? 0, doi?.[1] ?? 0, b.venta.get(llave) ?? 0, noShow,
      mat?.produccion ?? '', mat?.categoria ?? '', so, frcW, mat?.empaque ?? '', b.portafolio.get(llaveIn) ?? '', b.focosSai.get(normal(f.material)) ?? '0',
      noShow, so, b.bajas.get(llaveIn) ?? 0,
    ];
    armador.agregar(fila);
  });
  let lectura: LecturaInventario;
  try {
    lectura = armador.terminar();
  } catch {
    throw new Error(fuera.size
      ? `El archivo no trae centros de la Regional Norte (trae ${[...fuera.keys()].slice(0, 8).join(', ')}${fuera.size > 8 ? '…' : ''}).`
      : 'El archivo no trae filas de inventario.');
  }
  // 0 = armado por la app con SAP (ver ColumnasInventario.deExcel): si después se sube el Excel de la jefa con ese
  // día, el de ella lo reemplaza aunque se pida no tocar lo guardado.
  lectura.columnas.deExcel = lectura.columnas.fecha.map(() => 0);
  return {
    lectura, baseDatos: !!base,
    dias: [...porDia.values()].sort((a, c) => a.dia - c.dia),
    nuevos: [...nuevos.values()].map(({ datos: _, ...n }) => n).sort((a, c) => a.material.localeCompare(c.material)),
    fuera: [...fuera].map(([centro, filas]) => ({ centro, filas })).sort((a, c) => c.filas - a.filas),
    sinFuente,
  };
}

// ---------- El inventario de las plantas de SAP (archivo «ZEXI Plantas») ----------

/** Centros de la Regional Norte que también son plantas: salen en los dos archivos de SAP. */
const PLANTAS_NORTE = new Set(['AG01', 'BA28']);
/**
 * ¿El inventario de SAP es el de las plantas? Sí si todos sus centros son plantas (AG01, BA02, BA04, BA26, BA28, CV01,
 * UN01) y trae alguna que no es de la Regional Norte (el de la Regional trae AG01 y BA28 junto con los CD).
 */
export function esSapDePlantas(sap: LecturaSap): boolean {
  const centros = new Set(sap.filas.map(f => f.centro.toUpperCase()));
  return centros.size > 0 && [...centros].every(c => c in CENTROS_PLANTA) && [...centros].some(c => !PLANTAS_NORTE.has(c));
}

/** Lo que se calcula del archivo de plantas de SAP para un día. */
export interface CalculoPlantasSap { lectura: LecturaInventario; conversion: ConversionPlantas; baseDatos: boolean; sinFuente: SinFuente[] }

/**
 * Arma el inventario de las plantas (la hoja ZEXI del «2.1. Plantas», columnas A a AQ) con lo de SAP de un día, como el
 * Excel: Factor, CC, Canal, Categoría, Empaque y Producción de Base Datos; CD y Regional de la hoja CDs; Capacidad de lo
 * guardado de cada planta; Safety Stock y Stock Máx de la tabla DOI de la hoja Tránsitos. Tránsitos, FRC, TMS, Preventa,
 * No Show y SO quedan en 0 (en el 2.1 salen en 0 en las plantas). Las fórmulas (Hl, PT Piso, llaves…) las recalcula
 * convertirFilasPlantas.
 */
export function calcularPlantasSap(sap: LecturaSap, fuentes: Pick<FuentesZexi, 'plantas' | 'guardado' | 'tablas' | 'baseDatos'>, dia: number, refs: ReferenciasPlantas | null = null): CalculoPlantasSap {
  const base = maestrosBaseDatos(fuentes.baseDatos);
  const b = buscadores(fuentes.tablas);
  const guardadas = maestros(fuentes.plantas ?? null, fuentes.guardado);
  const semana = base?.semana.get(dia) ?? semanaDeDia(dia);
  const { filas: propias, sinFuente } = quitarSinFuente(sap.filas, base);
  const filas: ValorCelda[][] = propias.map(f => {
    const k = normal(f.material), ce = f.centro.toUpperCase();
    const fuente = base?.material.get(k);
    const x = guardadas.material.get(f.material) ?? guardadas.dePlantas.get(f.material);
    const centro = base?.centro.get(normal(ce));
    const llaveIn = normal(`${ce}${f.material}`);
    const doi = b.doi.get(llaveIn);
    const v: ValorCelda[] = new Array(COLUMNAS_PLANTAS.length).fill(null);
    const pon = (columna: (typeof COLUMNAS_PLANTAS)[number], valor: ValorCelda) => { v[COLUMNAS_PLANTAS.indexOf(columna)] = valor; };
    pon('Fecha', dia); pon('Material', f.material); pon('Descripción Material', f.descripcion || x?.descripcion || ''); pon('Ce.', ce); pon('Alm.', f.alm);
    pon('Libre utiliz.', f.libre); pon('In control-cal', f.inControl); pon('Bloqueado 1', f.bloqueado1); pon('Total General', f.total); pon('UMB', f.um);
    pon('Factor', fuente?.factor ?? x?.factor ?? null); pon('CC', fuente?.cc ?? x?.cc ?? null);
    pon('CD', centro?.cd || guardadas.centro.get(ce)?.cd || CENTROS_PLANTA[ce] || null); pon('Regional', centro?.regional || null);
    pon('Capacidad', guardadas.centro.get(ce)?.capacidad ?? 0);
    pon('Canal', fuente?.canal ?? x?.canal ?? null); pon('Categorías', fuente?.categoria ?? x?.categoria ?? null); pon('Empaque', fuente?.empaque ?? x?.empaque ?? null);
    // En el 2.1, el material que no está en Producción SKUs queda vacío (en la hoja ZEXI del 1.1, 0).
    pon('Producción', base ? base.produccion.get(k) ?? '' : x?.produccion ?? '');
    pon('Safety Stock', doi?.[0] ?? 0); pon('Stock Máx', doi?.[1] ?? 0);
    pon('Semana', semana);
    return v;
  });
  const { filas: convertidas, conversion } = convertirFilasPlantas(filas, refs);
  if (!convertidas.length) throw new Error(sinFuente.length ? 'Ningún producto del archivo está en la hoja Fuente de Base Datos.' : 'El archivo no trae filas de inventario de las plantas.');
  return { lectura: lecturaPlantas(convertidas), conversion, baseDatos: !!base, sinFuente };
}

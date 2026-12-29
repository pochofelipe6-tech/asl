// Inventario Regional Norte (Service level). Sale del Excel "Inventario Regional Norte" (reporte ZEXI de SAP): sus
// datos no están en las hojas sino en la caché de sus tablas dinámicas (un registro por día × CD × material). Lo usan
// el navegador (lectura del Excel y cálculos), el servidor (validación) y las pruebas. Verificado contra el Excel.
//
// Reglas del Excel (campos calculados de la tabla dinámica; se calculan sobre las sumas de cada grupo):
// - Total HL = PT Piso + Calidad + Bloqueado.
// - % Ocupación = Total HL / Capacidad del CD; % Ocupación + Tránsitos = (Total HL + Tránsitos) / Capacidad.
//   La capacidad sale de la tabla de capacidades (hoja "Ocupación", columna Capacidad); si no está, del campo Capacidad.
// - DC (días de cobertura) del CD = Total HL / FRC. DC Piso = PT Piso / FRC (0 si no hay FRC).
// - DC Piso+Tran+TMS = ((PT Piso + Tránsitos + TMS + TMS D+1) − FRC) / FRC.
// - Rango (OOR2): DC Piso < Safety Stock → bajo; DC Piso > Stock Máx → sobre; si no, en rango. Safety Stock y
//   Stock Máx se promedian (los demás campos se suman).
// - TSO Hl = PT Piso − FRC; TSO % = (FRC − PT Piso) / FRC.
// - Barranquilla y Atlántico (plantas) no entran en las vistas de la regional, como en el Excel.
import { diaDeIso, isoDeDia } from './t1.ts';
import { textosCompartidos } from './hoja-xml.ts';

export { textosCompartidos };

export const CDS_PLANTA = ['Barranquilla', 'Atlántico'];
export const MAX_FILAS_INVENTARIO = 800_000;

// ---------- Lectura del Excel ----------

const texto = (v: unknown) => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const desescapar = (s: string) => (s.indexOf('&') < 0 ? s : s.replace(/&(amp|lt|gt|quot|apos|#(\d+)|#x([0-9a-f]+));/gi, (_, e: string, d?: string, h?: string) =>
  d ? String.fromCodePoint(Number(d)) : h ? String.fromCodePoint(parseInt(h, 16)) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()]));

type ValorCache = string | number | boolean | null;
export interface CampoCache { nombre: string; compartidos: ValorCache[] }
export interface DefinicionCache {
  /** Campos que vienen en cada registro, en su orden (los calculados y agrupados no vienen). */
  campos: CampoCache[];
  /** Día de Excel (con decimales) de la última actualización de la tabla dinámica. */
  actualizado: number | null;
  registros: number | null;
}

/** Lee pivotCacheDefinition*.xml: los campos de cada registro y sus valores compartidos. */
export function leerDefinicionCache(xml: string): DefinicionCache {
  const campos: CampoCache[] = [];
  for (const m of xml.matchAll(/<cacheField\b([^>]*?)(\/>|>([\s\S]*?)<\/cacheField>)/g)) {
    const atributos = m[1];
    if (/\bformula="/.test(atributos) || /\bdatabaseField="0"/.test(atributos)) continue;
    const nombre = desescapar(atributos.match(/\bname="([^"]*)"/)?.[1] ?? '');
    const compartidos: ValorCache[] = [];
    const bloque = (m[3] ?? '').match(/<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/);
    if (bloque) for (const it of bloque[1].matchAll(/<([snbdem])\b(?:[^>]*?\bv="([^"]*)")?[^>]*?\/>/g)) compartidos.push(valorCache(it[1], it[2]));
    campos.push({ nombre, compartidos });
  }
  const cabeza = xml.slice(0, 4000);
  const actualizado = cabeza.match(/\brefreshedDate="([\d.]+)"/)?.[1];
  const registros = cabeza.match(/\brecordCount="(\d+)"/)?.[1];
  return { campos, actualizado: actualizado ? Number(actualizado) : null, registros: registros ? Number(registros) : null };
}

function valorCache(tipo: string, v: string | undefined): ValorCache {
  switch (tipo) {
    case 'n': return Number(v);
    case 'b': return v === '1' || v === 'true';
    case 'm': return null;
    case 'e': return null;
    default: return desescapar(v ?? '');
  }
}

/**
 * Lee pivotCacheRecords*.xml de a trozos: cada <r>…</r> es un registro y cada etiqueta un valor (<x v="i"/> apunta a
 * los valores compartidos del campo). Entrega cada registro como arreglo, en el orden de los campos.
 */
export class LectorRegistrosCache {
  private resto = '';
  private readonly valores: ValorCache[];
  private readonly def: DefinicionCache;
  private readonly alRegistro: (valores: readonly ValorCache[]) => void;
  constructor(def: DefinicionCache, alRegistro: (valores: readonly ValorCache[]) => void) {
    this.def = def;
    this.alRegistro = alRegistro;
    this.valores = new Array(def.campos.length).fill(null);
  }
  agregar(trozo: string) {
    const t = this.resto ? this.resto + trozo : trozo;
    let pos = 0;
    for (;;) {
      const ini = t.indexOf('<r>', pos);
      if (ini < 0) { pos = Math.max(pos, t.length - 3); break; }
      const fin = t.indexOf('</r>', ini + 3);
      if (fin < 0) { pos = ini; break; }
      this.registro(t, ini + 3, fin);
      pos = fin + 4;
    }
    this.resto = t.slice(pos);
  }
  private registro(t: string, a: number, b: number) {
    const v = this.valores;
    const campos = this.def.campos;
    let k = 0, p = a;
    v.fill(null);
    while (p < b && k < campos.length) {
      const lt = t.indexOf('<', p);
      if (lt < 0 || lt >= b) break;
      const gt = t.indexOf('>', lt);
      const tipo = t[lt + 1];
      const q = t.indexOf('v="', lt);
      const crudo = q >= 0 && q < gt ? t.slice(q + 3, t.indexOf('"', q + 3)) : undefined;
      v[k] = tipo === 'x' ? campos[k].compartidos[Number(crudo)] ?? null : valorCache(tipo, crudo);
      k++;
      p = gt + 1;
    }
    this.alRegistro(v);
  }
}

/**
 * Tabla de capacidades de una hoja (la de "Ocupación"): una fila de encabezado con CD, Capacidad y % Ocupación, y sus CD
 * hasta «Regional» o la primera fila vacía. Cada Capacidad va con el CD más cercano a su izquierda (la hoja tiene varias
 * tablas lado a lado). En el 3.1 vale la que busca la capacidad en Capacidades País (con fórmula); si ninguna la busca, la
 * primera. Las otras (arriba a la derecha o más abajo) tienen la capacidad pegada a mano y no se mezclan.
 */
export function capacidadesDeHoja(hojaXml: string, compartidos: readonly string[]): Map<string, number> {
  const filas = celdasDeHoja(hojaXml, compartidos);
  const numeroCol = (col: string) => [...col].reduce((n, l) => n * 26 + l.charCodeAt(0) - 64, 0);
  const tablas: { fila: number; colCd: string; colCap: string; datos: Map<string, number> }[] = [];
  for (const f of [...filas.keys()].sort((a, b) => a - b)) {
    const celdas = [...filas.get(f)!].sort(([a], [b]) => numeroCol(a) - numeroCol(b));
    const cols = (nombre: string) => celdas.filter(([, v]) => texto(v) === nombre).map(([c]) => c);
    const ocupacion = cols('% ocupacion');
    for (const colCap of cols('capacidad')) {
      const colCd = cols('cd').filter(c => numeroCol(c) < numeroCol(colCap)).at(-1);
      if (!colCd || !ocupacion.some(c => numeroCol(c) > numeroCol(colCap))) continue;
      const datos = new Map<string, number>();
      // Solo filas seguidas: una fila vacía no está en el mapa y termina la tabla.
      for (let g = f + 1; filas.has(g); g++) {
        const fila = filas.get(g)!;
        const cd = fila.get(colCd), cap = fila.get(colCap);
        if (typeof cd !== 'string' || !cd.trim() || ['regional', 'cd'].includes(texto(cd))) break;
        if (typeof cap === 'number' && Number.isFinite(cap) && cap > 0) datos.set(texto(cd), cap);
      }
      if (datos.size) tablas.push({ fila: f, colCd, colCap, datos });
    }
  }
  const buscaCapacidades = (t: (typeof tablas)[number]) =>
    new RegExp(`<c\\b[^>]*\\br="${t.colCap}${t.fila + 1}"[^>]*>\\s*<f\\b[^>]*>[^<]*Capacidades`, 'i').test(hojaXml);
  return (tablas.find(buscaCapacidades) ?? tablas[0])?.datos ?? new Map();
}

/**
 * Hoja "Capacidades" del Excel de datos del ZEXI (Regional, Centro, CD, Total Capacidad): la capacidad de cada CD y a
 * qué CD de la Regional Norte pertenece cada centro (Ce.), para los tránsitos.
 */
export function tablaCapacidades(hojaXml: string, compartidos: readonly string[]): { porCd: Map<string, number>; cdDeCentro: Map<string, string> } {
  const filas = celdasDeHoja(hojaXml, compartidos);
  const porCd = new Map<string, number>(), cdDeCentro = new Map<string, string>();
  const orden = [...filas.keys()].sort((a, b) => a - b);
  const inicio = orden.find(f => { const c = [...filas.get(f)!.values()].map(texto); return c.includes('cd') && c.includes('centro') && c.some(v => v.includes('capacidad')); });
  if (inicio === undefined) return { porCd, cdDeCentro };
  const cabeza = filas.get(inicio)!;
  const col = (pred: (v: string) => boolean) => [...cabeza].find(([, v]) => pred(texto(v)))?.[0];
  const colCd = col(v => v === 'cd'), colCentro = col(v => v === 'centro'), colCap = col(v => v.includes('capacidad')), colReg = col(v => v === 'regional');
  for (const f of orden.filter(x => x > inicio)) {
    const fila = filas.get(f)!;
    const cd = fila.get(colCd!), centro = fila.get(colCentro!), cap = fila.get(colCap!), reg = colReg ? fila.get(colReg) : 'Norte';
    if (typeof cd !== 'string' || !cd.trim()) continue;
    if (texto(reg) !== 'norte') continue;
    if (typeof centro === 'string' && centro.trim()) cdDeCentro.set(centro.trim(), cd.trim());
    if (typeof cap === 'number' && Number.isFinite(cap) && cap > 0) porCd.set(texto(cd), cap);
  }
  return { porCd, cdDeCentro };
}

/** Celdas de una hoja pequeña (fila → columna → valor), con los textos compartidos resueltos. */
function celdasDeHoja(hojaXml: string, compartidos: readonly string[]): Map<number, Map<string, string | number>> {
  const columna = (ref: string) => ref.replace(/\d+$/, '');
  const filas = new Map<number, Map<string, string | number>>();
  for (const m of hojaXml.matchAll(/<c\b[^>]*?\br="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const cuerpo = m[4] ?? '';
    const tipo = m[3].match(/\bt="(\w+)"/)?.[1];
    const crudo = cuerpo.match(/<v>([\s\S]*?)<\/v>/)?.[1];
    let valor: string | number | undefined;
    if (tipo === 's' && crudo !== undefined) valor = compartidos[Number(crudo)];
    else if (tipo === 'inlineStr') valor = desescapar([...cuerpo.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
    else if (tipo === 'str' || tipo === 'e') valor = crudo === undefined ? undefined : desescapar(crudo);
    else if (crudo !== undefined) valor = Number(crudo);
    if (valor === undefined) continue;
    const fila = Number(m[2]);
    if (!filas.has(fila)) filas.set(fila, new Map());
    filas.get(fila)!.set(columna(m[1]), valor);
  }
  return filas;
}


// ---------- Columnas guardadas ----------

/** Inventario en columnas: una fila por día × CD × material (solo Regional Norte). Cantidades en HL; Safety Stock y Stock Máx en días. */
export interface ColumnasInventario {
  tipo: 'inventario'; version: 1;
  fecha: number[];
  cd: number[]; cds: string[];
  /** Ce. (centro de SAP): un CD puede tener más de uno. */
  centro: number[]; centros: string[];
  /** "código|descripción" */
  material: number[]; materiales: string[];
  canal: number[]; canales: string[];
  categoria: number[]; categorias: string[];
  empaque: number[]; empaques: string[];
  portafolio: number[]; portafolios: string[];
  piso: number[]; calidad: number[]; bloqueado: number[]; transitos: number[];
  frc: number[]; tms: number[]; tmsD1: number[];
  so: number[]; noShow: number[]; soMtd: number[]; noShowMtd: number[];
  /** Unidades (Total General del ZEXI: libre + calidad + bloqueado, en la unidad de SAP). */
  unidades: number[];
  capacidad: number[];
  safety: (number | null)[]; maximo: (number | null)[];
  /** Datos visibles en la hoja «Ocupación» del reporte, traídos de los archivos enlazados. */
  inventarioFiscal?: (number | null)[]; preventaRegional?: (number | null)[];
  /**
   * La segunda tabla de la hoja «Ocupación» del reporte (PT Piso con las descargas del día), que en el Excel se pega o
   * se escribe a mano: solo en las filas del último día del archivo (las demás en null).
   */
  /** Tránsitos de la llave (Ce.+Material) según el archivo de tránsitos enlazado al reporte (hoja Llave TSO); último día. */
  hojaTransitos?: (number | null)[];
  /**
   * 1 en las filas leídas de un Excel de la jefa (3.1 o 1.1): ya traen sus Tránsitos, TMS y FRC, y las tablas que se
   * suben aparte (ZLTIC, TMS CD, FRC Semanal) no se les ponen encima. 0 en las que armó la app con el ZEXI de SAP (desde
   * el 11/12/2026; las de antes y las cargas anteriores, null): el Excel de la jefa las reemplaza al subirlo.
   */
  deExcel?: (number | null)[];
  hojaPiso?: (number | null)[]; hojaDescargaT1?: (number | null)[]; hojaDescargaT1D1?: (number | null)[]; hojaNoShow?: (number | null)[]; hojaNoShowD1?: (number | null)[]; hojaInventario?: (number | null)[];
  /** Capacidad de la segunda tabla, pegada a mano en el Excel (puede no ser la de la primera). */
  hojaCapacidad?: (number | null)[];
  /** Calidad, HL y Preventa que se escriben a mano en la segunda tabla; Resaltada: 1 si el CD está pintado (amarillo). */
  hojaCalidad?: (number | null)[]; hojaHl?: (number | null)[]; hojaPreventa?: (number | null)[]; hojaResaltada?: (number | null)[];
  /** El Concepto de la segunda tabla (texto): índice en hojaConceptos, 0 = sin concepto. Las cargas anteriores no lo traen. */
  hojaConcepto?: number[]; hojaConceptos?: string[];
  // Columnas de la hoja ZEXI que solo se muestran tal cual (Carga de datos → ZEXI). Las cargas anteriores no las traen.
  libre?: (number | null)[]; inControl?: (number | null)[]; bloqueado1?: (number | null)[]; brr?: (number | null)[]; factor?: (number | null)[]; cc?: (number | null)[];
  /** Capacidad de la celda de la hoja ZEXI (la del Ce. en la hoja Capacidades, 0 si no está); «capacidad» es la del CD. */
  capacidadZexi?: (number | null)[];
  preventa?: (number | null)[]; frcW?: (number | null)[]; bajasYtd?: (number | null)[];
  alm?: number[]; alms?: string[]; um?: number[]; ums?: string[]; produccion?: number[]; producciones?: string[]; focosSai?: number[]; focosSais?: string[];
}

const NUMEROS = ['piso', 'calidad', 'bloqueado', 'transitos', 'frc', 'tms', 'tmsD1', 'so', 'noShow', 'soMtd', 'noShowMtd', 'unidades', 'capacidad'] as const;
const OPCIONALES = ['safety', 'maximo'] as const;
const DATOS_OCUPACION = ['inventarioFiscal', 'preventaRegional'] as const;
/** La segunda tabla de la hoja Ocupación (ver ColumnasInventario): es del día, no se copia a otros días. */
export const DATOS_PISO = ['hojaPiso', 'hojaDescargaT1', 'hojaDescargaT1D1', 'hojaNoShow', 'hojaNoShowD1', 'hojaInventario', 'hojaCapacidad', 'hojaCalidad', 'hojaHl', 'hojaPreventa', 'hojaResaltada'] as const;
/** Lo del día que trae el reporte de otros archivos: la segunda tabla de Ocupación y los tránsitos por llave. */
const DATOS_DIA = [...DATOS_PISO, 'hojaTransitos'] as const;
/** Marcas por fila (ver ColumnasInventario.deExcel). */
const MARCAS = ['deExcel'] as const;
const INDICES = { cd: 'cds', centro: 'centros', material: 'materiales', canal: 'canales', categoria: 'categorias', empaque: 'empaques', portafolio: 'portafolios' } as const;
/** Columnas de la hoja ZEXI que solo se muestran: Libre Util, In control-cal, Bloqueado 1 (en la unidad de SAP), Factor, CC, Preventa, FRC W y Bajas YTD. */
export const ZEXI_NUMEROS = ['libre', 'inControl', 'bloqueado1', 'brr', 'factor', 'cc', 'capacidadZexi', 'preventa', 'frcW', 'bajasYtd'] as const;
/** Alm., UM, Producción y Focos SAI de la hoja ZEXI. */
export const ZEXI_INDICES = { alm: 'alms', um: 'ums', produccion: 'producciones', focosSai: 'focosSais' } as const;
/** El Concepto de la segunda tabla de Ocupación (texto que se escribe a mano). */
const HOJA_INDICES = { hojaConcepto: 'hojaConceptos' } as const;
/** Las listas que pueden faltar (las cargas anteriores no las traen). */
const INDICES_OPCIONALES = { ...ZEXI_INDICES, ...HOJA_INDICES } as const;
const TODOS_INDICES = { ...INDICES, ...INDICES_OPCIONALES } as const;
/** Cómo se juntan las cargas día por día (src/server/cargas.ts). */
export const ESQUEMA_INVENTARIO = {
  filas: ['fecha', ...NUMEROS, ...OPCIONALES, ...ZEXI_NUMEROS, ...DATOS_OCUPACION, ...DATOS_DIA, ...MARCAS], indices: TODOS_INDICES,
  conservarSiFalta: Object.fromEntries(DATOS_OCUPACION.map(campo => [campo, { indice: 'cd', lista: 'cds' }])) as Record<typeof DATOS_OCUPACION[number], { indice: 'cd'; lista: 'cds' }>,
};

/** Campos del registro que se usan (por nombre, sin importar tildes ni mayúsculas) y si son obligatorios. */
const CAMPOS = {
  fecha: ['Fecha', true], material: ['Material', true], descripcion: ['Descripción Material', false], cd: ['CD', true], centro: ['Ce.', false], regional: ['Regional', true],
  canal: ['Canal', false], categoria: ['Categorías', false], empaque: ['Empaque', false], portafolio: ['Portafolio', false],
  piso: ['PT Piso', true], calidad: ['Calidad', true], bloqueado: ['Bloqueado', true], transitos: ['Tránsitos', false],
  frc: ['FRC', true], tms: ['TMS', false], tmsD1: ['TMS D+1', false], so: ['SO', false], noShow: ['No Show', false],
  soMtd: ['SO MTD', false], noShowMtd: ['No Show MTD', false], unidades: ['Total General', false], capacidad: ['Capacidad', false], safety: ['Safety Stock', false], maximo: ['Stock Máx', false],
  alm: ['Alm.', false], libre: ['Libre Util', false], inControl: ['In control-cal', false], bloqueado1: ['Bloqueado 1', false], um: ['UM', false], brr: ['Brr', false], capacidadZexi: ['Capacidad', false],
  factor: ['Factor', false], cc: ['CC', false], preventa: ['Preventa', false], produccion: ['Producción', false], frcW: ['FRC W', false],
  focosSai: ['Focos SAI', false], bajasYtd: ['Bajas YTD', false],
} as const satisfies Record<string, readonly [string, boolean]>;
type Campo = keyof typeof CAMPOS;
/** Otros nombres con los que llega un campo (en la hoja ZEXI el encabezado dice «In control0cal»). */
const ALIAS: Partial<Record<Campo, string[]>> = { inControl: ['In control0cal'], libre: ['Libre utiliz.'], um: ['UMB'] };

/** ¿Es la caché del inventario? (trae los campos obligatorios). */
export function esCacheInventario(def: DefinicionCache): boolean {
  const nombres = new Set(def.campos.map(c => texto(c.nombre)));
  return Object.values(CAMPOS).every(([n, obligatorio]) => !obligatorio || nombres.has(texto(n)));
}

export interface LecturaInventario {
  columnas: ColumnasInventario;
  filas: number; desde: number | null; hasta: number | null;
  /** Registros vacíos (filas en blanco del origen) y de otras regionales, que no se guardan. */
  vacios: number; otrasRegionales: number;
  /** De dónde salió la capacidad de cada CD. */
  capacidades: { cd: string; capacidad: number; origen: 'hoja' | 'campo' }[];
}

const redondear = (v: number, decimales: number) => { const f = 10 ** decimales; return Math.round(v * f) / f || 0; };
/**
 * Cifra para guardar: 9 decimales, salvo que eso cambie lo que muestra el Excel sin decimales o con uno (p. ej.
 * 43,49999999999999 se ve 43 y redondeada a 43,5 se vería 44): ahí queda el valor exacto.
 */
function guardar(v: number): number {
  const r = Math.round(v * 1e9) / 1e9 || 0;
  return Math.round(r) !== Math.round(v) || Math.round(r * 10) !== Math.round(v * 10) ? v : r;
}
const numero = (v: ValorCache) => (typeof v === 'number' && Number.isFinite(v) ? v : typeof v === 'string' && v.trim() && Number.isFinite(Number(v)) ? Number(v) : 0);
const opcional = (v: ValorCache) => (v === null || v === '' ? null : typeof v === 'number' ? (Number.isFinite(v) ? v : null) : Number.isFinite(Number(v)) ? Number(v) : null);
function diaDe(v: ValorCache): number | null {
  if (typeof v === 'number' && Number.isFinite(v) && v > 0) return Math.floor(v);
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) return diaDeIso(v.slice(0, 10));
  return null;
}

/**
 * Arma las columnas a partir de los registros de la caché (los entrega LectorRegistrosCache). Con soloNorte (lo normal)
 * deja solo la Regional Norte; la caché de las plantas no trae regional y se guarda entera.
 */
export function armadorInventario(def: DefinicionCache, capacidadesHoja: ReadonlyMap<string, number> = new Map(), soloNorte = true) {
  const posicion = Object.fromEntries((Object.keys(CAMPOS) as Campo[]).map(k => {
    const nombres = [CAMPOS[k][0], ...(ALIAS[k] ?? [])].map(texto);
    return [k, def.campos.findIndex(c => nombres.includes(texto(c.nombre)))];
  })) as Record<Campo, number>;
  const faltan = (Object.keys(CAMPOS) as Campo[]).filter(k => CAMPOS[k][1] && posicion[k] < 0).map(k => CAMPOS[k][0]);
  if (faltan.length) throw new Error(`La tabla del inventario no trae: ${faltan.join(', ')}.`);
  const c: ColumnasInventario = {
    tipo: 'inventario', version: 1, fecha: [], cd: [], cds: [], centro: [], centros: [], material: [], materiales: [], canal: [], canales: [], categoria: [], categorias: [],
    empaque: [], empaques: [], portafolio: [], portafolios: [], piso: [], calidad: [], bloqueado: [], transitos: [], frc: [], tms: [], tmsD1: [],
    so: [], noShow: [], soMtd: [], noShowMtd: [], unidades: [], capacidad: [], safety: [], maximo: [],
    libre: [], inControl: [], bloqueado1: [], brr: [], factor: [], cc: [], capacidadZexi: [], preventa: [], frcW: [], bajasYtd: [],
    alm: [], alms: [], um: [], ums: [], produccion: [], producciones: [], focosSai: [], focosSais: [],
  };
  const diccionarios = new Map<string, Map<string, number>>();
  const indice = (lista: keyof typeof TODOS_INDICES, valor: string) => {
    const nombreLista = TODOS_INDICES[lista];
    let d = diccionarios.get(nombreLista);
    if (!d) { d = new Map(); diccionarios.set(nombreLista, d); }
    let i = d.get(valor);
    if (i === undefined) { i = d.size; d.set(valor, i); (c[nombreLista] as string[]).push(valor.slice(0, 200)); }
    return i;
  };
  const capacidadCampo = new Map<string, number>();
  let vacios = 0, otrasRegionales = 0, desde: number | null = null, hasta: number | null = null;
  const valor = (v: readonly ValorCache[], k: Campo) => (posicion[k] < 0 ? null : v[posicion[k]]);
  const textoDe = (v: readonly ValorCache[], k: Campo) => { const x = valor(v, k); return x === null || x === undefined ? '' : String(x).trim(); };

  function agregar(v: readonly ValorCache[]) {
    const dia = diaDe(valor(v, 'fecha'));
    const cd = textoDe(v, 'cd');
    const regional = textoDe(v, 'regional');
    if (dia === null || !cd) { vacios++; return; }
    if (soloNorte && texto(regional) !== 'norte') { otrasRegionales++; return; }
    if (c.fecha.length >= MAX_FILAS_INVENTARIO) throw new Error('El archivo tiene demasiados registros.');
    const capCampo = numero(valor(v, 'capacidad'));
    if (capCampo > (capacidadCampo.get(cd) ?? 0)) capacidadCampo.set(cd, capCampo);
    const capacidad = capacidadesHoja.get(texto(cd)) ?? capCampo;
    c.fecha.push(dia);
    c.cd.push(indice('cd', cd));
    c.centro.push(indice('centro', textoDe(v, 'centro')));
    c.material.push(indice('material', `${textoDe(v, 'material')}|${textoDe(v, 'descripcion')}`));
    c.canal.push(indice('canal', textoDe(v, 'canal')));
    c.categoria.push(indice('categoria', textoDe(v, 'categoria')));
    c.empaque.push(indice('empaque', textoDe(v, 'empaque')));
    const portafolio = valor(v, 'portafolio');
    c.portafolio.push(indice('portafolio', typeof portafolio === 'string' ? portafolio.trim() : ''));
    const crudo = Object.fromEntries((['piso', 'calidad', 'bloqueado', 'transitos', 'frc', 'tms', 'tmsD1', 'so', 'noShow', 'soMtd', 'noShowMtd', 'unidades'] as const).map(k => [k, numero(valor(v, k))])) as Record<(typeof NUMEROS)[number], number>;
    const fila = Object.fromEntries(Object.entries(crudo).map(([k, x]) => [k, guardar(x)])) as typeof crudo;
    // Total HL (=R+S+T) y DC (=(R+S+AE)/AD) se calculan con estas cifras: si redondeadas cambian lo que muestra el
    // Excel (p. ej. 43,49999999999999 contra 43,5), en esta fila se guardan exactas.
    const totalCambia = Math.round(fila.piso + fila.calidad + fila.bloqueado) !== Math.round(crudo.piso + crudo.calidad + crudo.bloqueado);
    const dcCambia = crudo.frc !== 0 && Math.round((fila.piso + fila.calidad + fila.tms) / fila.frc) !== Math.round((crudo.piso + crudo.calidad + crudo.tms) / crudo.frc);
    if (totalCambia || dcCambia) for (const k of ['piso', 'calidad', 'bloqueado', 'tms', 'frc'] as const) fila[k] = crudo[k];
    for (const k of ['piso', 'calidad', 'bloqueado', 'transitos', 'frc', 'tms', 'tmsD1', 'so', 'noShow', 'soMtd', 'noShowMtd', 'unidades'] as const) c[k].push(fila[k]);
    c.capacidad.push(redondear(capacidad, 4));
    for (const k of OPCIONALES) { const x = opcional(valor(v, k)); c[k].push(x === null ? null : guardar(x)); }
    // Como vienen en la hoja (vacías quedan vacías); la capacidad de la celda es la de su Ce. (0 si no está en Capacidades).
    for (const k of ZEXI_NUMEROS) { const x = posicion[k] < 0 ? null : opcional(valor(v, k)); c[k]!.push(x === null ? null : guardar(x)); }
    for (const k of Object.keys(ZEXI_INDICES) as (keyof typeof ZEXI_INDICES)[]) c[k]!.push(indice(k, textoDe(v, k)));
    desde = desde === null ? dia : Math.min(desde, dia);
    hasta = hasta === null ? dia : Math.max(hasta, dia);
  }

  function terminar(): LecturaInventario {
    if (!c.fecha.length) throw new Error('El archivo no trae registros de la Regional Norte.');
    // Sin la tabla de capacidades, cada CD toma la mayor capacidad que trae su campo (algunos registros vienen en 0).
    c.capacidad = c.capacidad.map((cap, i) => {
      const cd = c.cds[c.cd[i]];
      return capacidadesHoja.has(texto(cd)) ? cap : redondear(capacidadCampo.get(cd) ?? 0, 4);
    });
    const capacidades = c.cds.map(cd => {
      const hoja = capacidadesHoja.get(texto(cd));
      return { cd, capacidad: redondear(hoja ?? capacidadCampo.get(cd) ?? 0, 4), origen: hoja !== undefined ? 'hoja' as const : 'campo' as const };
    });
    return { columnas: c, filas: c.fecha.length, desde, hasta, vacios, otrasRegionales, capacidades };
  }
  return { agregar, terminar };
}

export function validarColumnasInventario(datos: unknown): string | null {
  const d = datos as Partial<ColumnasInventario> | null;
  if (!d || d.tipo !== 'inventario' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_INVENTARIO) return 'Las columnas no son válidas.';
  const numeros = (a: unknown, nulos = false) => Array.isArray(a) && a.length === n && a.every(v => (nulos && v === null) || (typeof v === 'number' && Number.isFinite(v)));
  if (!numeros(d.fecha) || !d.fecha!.every(Number.isInteger)) return 'Las fechas no son válidas.';
  for (const k of NUMEROS) if (!numeros(d[k])) return `La columna ${k} no es válida.`;
  for (const k of OPCIONALES) if (!numeros(d[k], true)) return `La columna ${k} no es válida.`;
  // Las columnas que solo muestra la hoja ZEXI pueden faltar (cargas anteriores); si vienen, deben estar completas.
  for (const k of ZEXI_NUMEROS) if (d[k] !== undefined && !numeros(d[k], true)) return `La columna ${k} no es válida.`;
  for (const k of [...DATOS_OCUPACION, ...DATOS_DIA, ...MARCAS]) if (d[k] !== undefined && !numeros(d[k], true)) return `La columna ${k} no es válida.`;
  const indices = (Object.entries(INDICES) as [string, string][]).concat(Object.entries(INDICES_OPCIONALES).filter(([col, lista]) => d[col as keyof typeof INDICES_OPCIONALES] !== undefined || d[lista as (typeof INDICES_OPCIONALES)[keyof typeof INDICES_OPCIONALES]] !== undefined));
  for (const [col, lista] of indices as [keyof typeof TODOS_INDICES, (typeof TODOS_INDICES)[keyof typeof TODOS_INDICES]][]) {
    const valores = d[lista];
    if (!Array.isArray(valores) || !valores.every(v => typeof v === 'string' && v.length <= 200)) return `La lista ${lista} no es válida.`;
    const idx = d[col];
    if (!Array.isArray(idx) || idx.length !== n || !idx.every(i => Number.isInteger(i) && i >= 0 && i < valores.length)) return `La columna ${col} no es válida.`;
  }
  return null;
}

type MarcasDia = Pick<ColumnasInventario, 'fecha' | 'deExcel' | (typeof DATOS_DIA)[number]>;
/**
 * ¿La fila vino de un Excel de la jefa? Tiene la marca 1 o trae algo de lo que solo lee el reporte 3.1 (su segunda
 * tabla de Ocupación o los tránsitos de Llave TSO): eso SAP nunca lo escribe.
 */
const filaDelExcel = (c: MarcasDia, i: number) => c.deExcel?.[i] === 1 || DATOS_DIA.some(k => { const v = c[k]?.[i]; return v !== null && v !== undefined; });
/** Los días guardados que vinieron de un Excel de la jefa: SAP no los reemplaza por defecto. */
export function diasDelExcel(c: MarcasDia): Set<number> {
  const r = new Set<number>();
  c.fecha.forEach((d, i) => { if (filaDelExcel(c, i)) r.add(d); });
  return r;
}
/**
 * Los días guardados que la app armó con el ZEXI de SAP (ver ColumnasInventario.deExcel): los marcados con 0 y, de
 * las cargas sin marca, los posteriores al último día que vino de un Excel de la jefa (el ZEXI de SAP siempre trae
 * días más nuevos que su Excel). Al subir el Excel de ella, estos días se reemplazan con sus números.
 */
export function diasArmadosConSap(c: MarcasDia): Set<number> {
  const deExcel = new Set<number>(), deSap = new Set<number>(), sinMarca = new Set<number>();
  c.fecha.forEach((d, i) => {
    (filaDelExcel(c, i) ? deExcel : c.deExcel?.[i] === 0 ? deSap : sinMarca).add(d);
  });
  // Si ningún día tiene la marca del Excel, los que no tienen marca son cargas viejas: no se tocan.
  const ultimoExcel = deExcel.size ? Math.max(...deExcel) : Infinity;
  const r = new Set<number>();
  for (const d of deSap) if (!deExcel.has(d)) r.add(d);
  for (const d of sinMarca) if (!deExcel.has(d) && d > ultimoExcel) r.add(d);
  return r;
}

/** Solo los días elegidos (las listas quedan con los valores que se usan). */
export function inventarioDeDias(c: ColumnasInventario, dias: ReadonlySet<number>): ColumnasInventario {
  const r = { tipo: 'inventario', version: 1 } as ColumnasInventario;
  const filas: number[] = [];
  c.fecha.forEach((d, i) => { if (dias.has(d)) filas.push(i); });
  r.fecha = filas.map(i => c.fecha[i]);
  for (const k of NUMEROS) r[k] = filas.map(i => c[k][i]);
  for (const k of OPCIONALES) r[k] = filas.map(i => c[k][i]);
  for (const k of ZEXI_NUMEROS) { const col = c[k]; if (col) r[k] = filas.map(i => col[i]); }
  for (const k of [...DATOS_OCUPACION, ...DATOS_DIA, ...MARCAS]) { const col = c[k]; if (col) r[k] = filas.map(i => col[i]); }
  for (const [col, lista] of Object.entries(TODOS_INDICES) as [keyof typeof TODOS_INDICES, (typeof TODOS_INDICES)[keyof typeof TODOS_INDICES]][]) {
    const idx = c[col], valores = c[lista];
    if (!idx || !valores) continue;
    const nuevos: string[] = [];
    const pos = new Map<number, number>();
    r[col] = filas.map(i => { const v = idx[i]; let p = pos.get(v); if (p === undefined) { p = nuevos.length; nuevos.push(valores[v]); pos.set(v, p); } return p; });
    r[lista] = nuevos;
  }
  return r;
}

// ---------- Cálculos ----------

export interface FilaInventario {
  fecha: number; mes: string; cd: string; centro: string; codigo: string; descripcion: string;
  canal: string; categoria: string; empaque: string; portafolio: string;
  piso: number; calidad: number; bloqueado: number; total: number; transitos: number;
  frc: number; tms: number; tmsD1: number; so: number; noShow: number; soMtd: number; noShowMtd: number;
  unidades: number; capacidad: number; safety: number | null; maximo: number | null;
  inventarioFiscal: number | null; preventaRegional: number | null;
  /** La segunda tabla de la hoja Ocupación del Excel para el CD (solo en el último día que trajo el reporte). */
  /** Tránsitos de su llave en el archivo de tránsitos que usa la hoja Llave TSO (solo el último día del reporte). */
  transitosLlave: number | null;
  /** Viene de un Excel de la jefa (3.1 o 1.1): sus Tránsitos, TMS y FRC se quedan como en el Excel. */
  deExcel: boolean;
  /** La armó la app con el ZEXI de SAP (marca 0): toma el TMS D+1 del plan del día siguiente (aplicarTablasJefa). */
  deSap: boolean;
  hojaPiso: {
    piso: number | null; descargaT1: number | null; descargaT1D1: number | null; noShow: number | null; noShowD1: number | null; inventario: number | null; capacidad: number | null;
    calidad: number | null; hl: number | null; preventa: number | null; resaltada: boolean; concepto: string;
  } | null;
  /** Columnas que solo muestra la hoja ZEXI (null o '' si la carga es anterior y no las trae). */
  zexi: {
    alm: string; um: string; produccion: string; focosSai: string;
    libre: number | null; inControl: number | null; bloqueado1: number | null; brr: number | null; factor: number | null; cc: number | null; capacidadZexi: number | null;
    preventa: number | null; frcW: number | null; bajasYtd: number | null;
  };
}

export function filasInventario(c: ColumnasInventario): FilaInventario[] {
  const materiales = c.materiales.map(m => { const i = m.indexOf('|'); return [m.slice(0, i), m.slice(i + 1)]; });
  const lista = (col: keyof typeof ZEXI_INDICES) => { const idx = c[col], valores = c[ZEXI_INDICES[col]]; return (i: number) => (idx && valores ? valores[idx[i]] ?? '' : ''); };
  const [alm, um, produccion, focosSai] = (['alm', 'um', 'produccion', 'focosSai'] as const).map(lista);
  const cifra = (k: (typeof ZEXI_NUMEROS)[number]) => { const col = c[k]; return (i: number) => col?.[i] ?? null; };
  const [libre, inControl, bloqueado1, brr, factor, cc, capacidadZexi, preventa, frcW, bajasYtd] = ZEXI_NUMEROS.map(cifra);
  const hojaPiso = (i: number): FilaInventario['hojaPiso'] => {
    const v = DATOS_PISO.map(k => c[k]?.[i] ?? null);
    const concepto = c.hojaConcepto && c.hojaConceptos ? c.hojaConceptos[c.hojaConcepto[i]] ?? '' : '';
    return v.every(x => x === null) && !concepto ? null : {
      piso: v[0], descargaT1: v[1], descargaT1D1: v[2], noShow: v[3], noShowD1: v[4], inventario: v[5], capacidad: v[6],
      calidad: v[7], hl: v[8], preventa: v[9], resaltada: v[10] === 1, concepto,
    };
  };
  return c.fecha.map((fecha, i) => {
    const [codigo, descripcion] = materiales[c.material[i]];
    const piso = c.piso[i], calidad = c.calidad[i], bloqueado = c.bloqueado[i];
    return {
      fecha, mes: isoDeDia(fecha).slice(0, 7), cd: c.cds[c.cd[i]], centro: c.centros[c.centro[i]], codigo, descripcion,
      canal: c.canales[c.canal[i]], categoria: c.categorias[c.categoria[i]], empaque: c.empaques[c.empaque[i]], portafolio: c.portafolios[c.portafolio[i]],
      piso, calidad, bloqueado, total: piso + calidad + bloqueado, transitos: c.transitos[i],
      frc: c.frc[i], tms: c.tms[i], tmsD1: c.tmsD1[i], so: c.so[i], noShow: c.noShow[i], soMtd: c.soMtd[i], noShowMtd: c.noShowMtd[i],
      unidades: c.unidades[i], capacidad: c.capacidad[i], safety: c.safety[i], maximo: c.maximo[i],
      inventarioFiscal: c.inventarioFiscal?.[i] ?? null, preventaRegional: c.preventaRegional?.[i] ?? null,
      hojaPiso: hojaPiso(i), transitosLlave: c.hojaTransitos?.[i] ?? null, deExcel: c.deExcel?.[i] === 1, deSap: c.deExcel?.[i] === 0,
      zexi: {
        alm: alm(i), um: um(i), produccion: produccion(i), focosSai: focosSai(i),
        libre: libre(i), inControl: inControl(i), bloqueado1: bloqueado1(i), brr: brr(i), factor: factor(i), cc: cc(i), capacidadZexi: capacidadZexi(i), preventa: preventa(i), frcW: frcW(i), bajasYtd: bajasYtd(i),
      },
    };
  });
}

export interface FiltrosInventario {
  /** Día de la foto (ocupación, cobertura, estado y TSO). */
  dia: number;
  /** Si no se eligen, todos menos las plantas. */
  cds?: readonly string[];
  canales?: readonly string[];
  categorias?: readonly string[];
}

const orden = new Intl.Collator('es').compare;
const entre = (a: number, b: number) => (b ? a / b : null);

export interface OcupacionCd {
  cd: string; total: number; piso: number; calidad: number; transitos: number; bloqueado: number; frc: number; tms: number;
  capacidad: number; ocupacion: number | null; ocupacionTransitos: number | null; dc: number | null;
  inventarioFiscal: number | null; preventaRegional: number | null;
}
export type EstadoCobertura = 'quiebre' | 'bajo' | 'rango' | 'sobre' | 'sinFrc';
export interface CoberturaMaterial {
  cd: string; centro: string; codigo: string; descripcion: string; canal: string; categoria: string;
  piso: number; transitos: number; tms: number; tmsD1: number; frc: number;
  dcPiso: number | null; dcTotal: number | null; safety: number | null; maximo: number | null;
  so: number; noShow: number; soMtd: number; noShowMtd: number; estado: EstadoCobertura;
}
export interface EstadoMaterial { cd: string; centro: string; codigo: string; descripcion: string; piso: number; calidad: number; bloqueado: number; transitos: number; total: number }
export interface TsoMaterial { cd: string; centro: string; codigo: string; descripcion: string; canal: string; piso: number; frc: number; tso: number; tsoPct: number | null }

export interface ResultadoInventario {
  dia: number;
  ocupacion: { porCd: OcupacionCd[]; regional: OcupacionCd };
  /** Ocupación de la regional y de cada CD, día por día, en el mes del día elegido. */
  tendencia: { fechas: number[]; regional: (number | null)[]; cds: string[]; porCd: (number | null)[][] };
  cobertura: { materiales: CoberturaMaterial[]; conteo: Record<EstadoCobertura, number>; porCd: ({ cd: string } & Record<EstadoCobertura, number>)[]; so: number; noShow: number; soMtd: number; noShowMtd: number };
  estado: { porCd: (Omit<EstadoMaterial, 'centro' | 'codigo' | 'descripcion'>)[]; total: Omit<EstadoMaterial, 'cd' | 'centro' | 'codigo' | 'descripcion'>; materiales: EstadoMaterial[] };
  tso: { materiales: TsoMaterial[]; porCd: { cd: string; faltante: number; sobrante: number; neto: number; conFaltante: number }[]; faltante: number; sobrante: number; conFaltante: number; conSobrante: number };
}

/** Rango del Excel (OOR2) con los dos casos que la fórmula no distingue: sin pronóstico y quiebre (sin piso con pronóstico). */
export function estadoCobertura(piso: number, frc: number, safety: number | null, maximo: number | null): EstadoCobertura {
  if (frc <= 0) return 'sinFrc';
  if (piso <= 0) return 'quiebre';
  const dc = piso / frc;
  if (safety !== null && dc < safety) return 'bajo';
  if (maximo !== null && dc > maximo) return 'sobre';
  return 'rango';
}

const ESTADOS: EstadoCobertura[] = ['quiebre', 'bajo', 'rango', 'sobre', 'sinFrc'];
const ceros = () => Object.fromEntries(ESTADOS.map(e => [e, 0])) as Record<EstadoCobertura, number>;

export function calcularInventario(filas: readonly FilaInventario[], f: FiltrosInventario): ResultadoInventario {
  const cds = f.cds?.length ? new Set(f.cds) : null;
  const canales = f.canales?.length ? new Set(f.canales) : null;
  const categorias = f.categorias?.length ? new Set(f.categorias) : null;
  const plantas = new Set(CDS_PLANTA);
  const delCd = (x: FilaInventario) => (cds ? cds.has(x.cd) : !plantas.has(x.cd));
  const pasa = (x: FilaInventario) => delCd(x) && (!canales || canales.has(x.canal)) && (!categorias || categorias.has(x.categoria));
  const mes = isoDeDia(f.dia).slice(0, 7);
  const delDia = filas.filter(x => x.fecha === f.dia && pasa(x));

  // Ocupación por CD (como la hoja "Ocupación"): sumas del día; la capacidad es una por CD.
  const porCdMapa = new Map<string, OcupacionCd>();
  const vacio = (cd: string): OcupacionCd => ({ cd, total: 0, piso: 0, calidad: 0, transitos: 0, bloqueado: 0, frc: 0, tms: 0, capacidad: 0, ocupacion: null, ocupacionTransitos: null, dc: null, inventarioFiscal: null, preventaRegional: null });
  for (const x of delDia) {
    const o = porCdMapa.get(x.cd) ?? vacio(x.cd);
    o.total += x.total; o.piso += x.piso; o.calidad += x.calidad; o.transitos += x.transitos; o.bloqueado += x.bloqueado; o.frc += x.frc; o.tms += x.tms;
    o.capacidad = Math.max(o.capacidad, x.capacidad);
    o.inventarioFiscal ??= x.inventarioFiscal;
    o.preventaRegional ??= x.preventaRegional;
    porCdMapa.set(x.cd, o);
  }
  const cerrar = (o: OcupacionCd) => { o.ocupacion = entre(o.total, o.capacidad); o.ocupacionTransitos = entre(o.total + o.transitos, o.capacidad); o.dc = entre(o.total, o.frc); return o; };
  const porCd = [...porCdMapa.values()].map(cerrar).sort((a, b) => orden(a.cd, b.cd));
  const regional = cerrar(porCd.reduce((r, o) => {
    r.total += o.total; r.piso += o.piso; r.calidad += o.calidad; r.transitos += o.transitos; r.bloqueado += o.bloqueado; r.frc += o.frc; r.tms += o.tms; r.capacidad += o.capacidad;
    r.preventaRegional = (r.preventaRegional ?? 0) + (o.preventaRegional ?? 0); return r;
  }, vacio('Regional')));

  // Tendencia del mes (como la hoja "Ocupación CDs"): Total HL del día / capacidad, por CD y de la regional.
  const delMes = filas.filter(x => x.mes === mes && pasa(x));
  const fechas = [...new Set(delMes.map(x => x.fecha))].sort((a, b) => a - b);
  const cdsMes = [...new Set(delMes.map(x => x.cd))].sort(orden);
  const suma = new Map<string, { total: number; capacidad: number }>();
  for (const x of delMes) {
    const k = `${x.cd}|${x.fecha}`;
    const s = suma.get(k) ?? { total: 0, capacidad: 0 };
    s.total += x.total; s.capacidad = Math.max(s.capacidad, x.capacidad);
    suma.set(k, s);
  }
  const tendencia = {
    fechas, cds: cdsMes,
    porCd: cdsMes.map(cd => fechas.map(d => { const s = suma.get(`${cd}|${d}`); return s ? entre(s.total, s.capacidad) : null; })),
    regional: fechas.map(d => {
      let t = 0, c = 0;
      for (const cd of cdsMes) { const s = suma.get(`${cd}|${d}`); if (s) { t += s.total; c += s.capacidad; } }
      return entre(t, c);
    }),
  };

  // Por CD × material del día (suma; Safety Stock y Stock Máx en promedio, como en el Excel).
  interface Grupo { x: FilaInventario; piso: number; calidad: number; bloqueado: number; transitos: number; tms: number; tmsD1: number; frc: number; so: number; noShow: number; soMtd: number; noShowMtd: number; ss: number[]; max: number[] }
  const grupos = new Map<string, Grupo>();
  for (const x of delDia) {
    const k = `${x.cd}|${x.centro}|${x.codigo}`;
    let g = grupos.get(k);
    if (!g) { g = { x, piso: 0, calidad: 0, bloqueado: 0, transitos: 0, tms: 0, tmsD1: 0, frc: 0, so: 0, noShow: 0, soMtd: 0, noShowMtd: 0, ss: [], max: [] }; grupos.set(k, g); }
    g.piso += x.piso; g.calidad += x.calidad; g.bloqueado += x.bloqueado; g.transitos += x.transitos; g.tms += x.tms; g.tmsD1 += x.tmsD1; g.frc += x.frc;
    g.so += x.so; g.noShow += x.noShow; g.soMtd += x.soMtd; g.noShowMtd += x.noShowMtd;
    if (x.safety !== null) g.ss.push(x.safety);
    if (x.maximo !== null) g.max.push(x.maximo);
  }
  const promedio = (l: number[]) => (l.length ? l.reduce((s, v) => s + v, 0) / l.length : null);
  const lista = [...grupos.values()];

  const materiales: CoberturaMaterial[] = lista.map(g => {
    const safety = promedio(g.ss), maximo = promedio(g.max);
    return {
      cd: g.x.cd, centro: g.x.centro, codigo: g.x.codigo, descripcion: g.x.descripcion, canal: g.x.canal, categoria: g.x.categoria,
      piso: g.piso, transitos: g.transitos, tms: g.tms, tmsD1: g.tmsD1, frc: g.frc,
      dcPiso: g.frc ? g.piso / g.frc : null, dcTotal: g.frc ? (g.piso + g.transitos + g.tms + g.tmsD1 - g.frc) / g.frc : null,
      safety, maximo, so: g.so, noShow: g.noShow, soMtd: g.soMtd, noShowMtd: g.noShowMtd, estado: estadoCobertura(g.piso, g.frc, safety, maximo),
    };
  });
  const conteo = ceros();
  const porCdCob = new Map<string, { cd: string } & Record<EstadoCobertura, number>>();
  for (const m of materiales) {
    conteo[m.estado]++;
    const r = porCdCob.get(m.cd) ?? { cd: m.cd, ...ceros() };
    r[m.estado]++;
    porCdCob.set(m.cd, r);
  }
  const sumar = <T>(l: readonly T[], k: (x: T) => number) => l.reduce((s, x) => s + k(x), 0);

  const estadoMateriales: EstadoMaterial[] = lista.map(g => ({ cd: g.x.cd, centro: g.x.centro, codigo: g.x.codigo, descripcion: g.x.descripcion, piso: g.piso, calidad: g.calidad, bloqueado: g.bloqueado, transitos: g.transitos, total: g.piso + g.calidad + g.bloqueado }));
  const estadoPorCd = porCd.map(o => ({ cd: o.cd, piso: o.piso, calidad: o.calidad, bloqueado: o.bloqueado, transitos: o.transitos, total: o.total }));

  const tsoMateriales: TsoMaterial[] = lista.map(g => ({ cd: g.x.cd, centro: g.x.centro, codigo: g.x.codigo, descripcion: g.x.descripcion, canal: g.x.canal, piso: g.piso, frc: g.frc, tso: g.piso - g.frc, tsoPct: g.frc ? (g.frc - g.piso) / g.frc : null }));
  const tsoPorCd = new Map<string, { cd: string; faltante: number; sobrante: number; neto: number; conFaltante: number }>();
  for (const t of tsoMateriales) {
    const r = tsoPorCd.get(t.cd) ?? { cd: t.cd, faltante: 0, sobrante: 0, neto: 0, conFaltante: 0 };
    if (t.tso < 0) { r.faltante += t.tso; r.conFaltante++; } else r.sobrante += t.tso;
    r.neto += t.tso;
    tsoPorCd.set(t.cd, r);
  }

  return {
    dia: f.dia,
    ocupacion: { porCd, regional },
    tendencia,
    cobertura: {
      materiales: materiales.sort((a, b) => ESTADOS.indexOf(a.estado) - ESTADOS.indexOf(b.estado) || (a.dcPiso ?? 0) - (b.dcPiso ?? 0) || orden(a.cd, b.cd)),
      conteo, porCd: [...porCdCob.values()].sort((a, b) => orden(a.cd, b.cd)),
      so: sumar(materiales, m => m.so), noShow: sumar(materiales, m => m.noShow), soMtd: sumar(materiales, m => m.soMtd), noShowMtd: sumar(materiales, m => m.noShowMtd),
    },
    estado: {
      porCd: estadoPorCd,
      total: { piso: regional.piso, calidad: regional.calidad, bloqueado: regional.bloqueado, transitos: regional.transitos, total: regional.total },
      materiales: estadoMateriales.filter(m => m.calidad > 0 || m.bloqueado > 0).sort((a, b) => (b.calidad + b.bloqueado) - (a.calidad + a.bloqueado)),
    },
    tso: {
      materiales: tsoMateriales.sort((a, b) => a.tso - b.tso),
      porCd: [...tsoPorCd.values()].sort((a, b) => orden(a.cd, b.cd)),
      faltante: sumar(tsoMateriales, t => Math.min(0, t.tso)), sobrante: sumar(tsoMateriales, t => Math.max(0, t.tso)),
      conFaltante: tsoMateriales.filter(t => t.tso < 0).length, conSobrante: tsoMateriales.filter(t => t.tso > 0).length,
    },
  };
}

// ---------- Hoja «Ocupación» del Excel ----------

/** Gerencia de cada CD (columna Gerencia de la hoja ZEXI: VLOOKUP del CD en la tabla de CDs). */
export const GERENCIA_DE_CD: Readonly<Record<string, string>> = {
  Barranquilla: 'Barranquilla', 'Atlántico': 'Barranquilla', Galapa: 'Barranquilla', 'La Arenosa': 'Barranquilla',
  'Cartagena KA': 'Cartagena', Turbaco: 'Cartagena', 'San Andrés': 'Cartagena',
  'Apartadó': 'Córdoba', Caucasia: 'Córdoba', 'Montería': 'Córdoba',
  'Cúcuta': 'Cúcuta',
  'Santa Marta': 'Santa Marta', Riohacha: 'Santa Marta',
  Corozal: 'Sincelejo', 'Magangué': 'Sincelejo',
  Valledupar: 'Valledupar', Fonseca: 'Valledupar', 'Curumaní': 'Valledupar',
};
/** Orden de los CD en las tablas de la hoja «Ocupación» (el de la tabla dinámica; los CD nuevos quedaron al final). */
export const ORDEN_CDS_OCUPACION = ['Cartagena KA', 'Caucasia', 'Corozal', 'Cúcuta', 'Curumaní', 'Fonseca', 'Magangué', 'Montería', 'Riohacha', 'San Andrés', 'Santa Marta', 'Turbaco', 'Valledupar', 'Apartadó', 'Galapa', 'La Arenosa'];
export function ordenOcupacion(a: string, b: string): number {
  const i = ORDEN_CDS_OCUPACION.indexOf(a), j = ORDEN_CDS_OCUPACION.indexOf(b);
  return (i < 0 ? 99 : i) - (j < 0 ? 99 : j) || orden(a, b);
}

/** Semana del año como la columna Semana del Excel (semana ISO: de lunes a domingo). */
export function semanaDeDia(dia: number): number {
  const d = new Date(Date.UTC(1899, 11, 30) + dia * 86_400_000);
  const jueves = new Date(d);
  jueves.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7) + 3);
  const enero4 = new Date(Date.UTC(jueves.getUTCFullYear(), 0, 4));
  return 1 + Math.round(((jueves.getTime() - enero4.getTime()) / 86_400_000 - 3 + ((enero4.getUTCDay() + 6) % 7)) / 7);
}

/** Semáforo de los íconos del Excel (3 semáforos): verde por debajo del primer límite, amarillo hasta el segundo, rojo desde ahí. */
export type Luz = 'verde' | 'amarillo' | 'rojo';
export const LIMITES_OCUPACION: readonly [number, number] = [0.85, 0.9];
export const LIMITES_OCUPACION_PISO: readonly [number, number] = [0.9, 0.95];
export function luz(valor: number | null, limites: readonly [number, number]): Luz | null {
  if (valor === null || !Number.isFinite(valor)) return null;
  return valor >= limites[1] ? 'rojo' : valor >= limites[0] ? 'amarillo' : 'verde';
}

/**
 * Cómo vienen los Tránsitos y el TMS de un día: «enteros» si todos los que no son 0 vienen sin decimales (la jefa los
 * pegó redondeados), «decimales» si alguno trae decimales (como salen de SAP), null si el día no tiene ninguno.
 */
export type FormaNumeros = 'enteros' | 'decimales' | null;
export function formaTransitosTms(filasDelDia: readonly Pick<FilaInventario, 'transitos' | 'tms'>[]): { transitos: FormaNumeros; tms: FormaNumeros } {
  const forma = (valores: number[]): FormaNumeros => {
    const conValor = valores.filter(v => Number.isFinite(v) && v !== 0);
    return !conValor.length ? null : conValor.some(v => Math.abs(v - Math.round(v)) > 1e-9) ? 'decimales' : 'enteros';
  };
  return { transitos: forma(filasDelDia.map(f => f.transitos)), tms: forma(filasDelDia.map(f => f.tms)) };
}
/** «en entero», «con decimales» o «sin datos», para los avisos. */
export const textoForma = (f: FormaNumeros) => (f === 'enteros' ? 'en entero' : f === 'decimales' ? 'con decimales' : 'sin datos');

// Los días que arma la app con SAP llevan los Tránsitos y el TMS con los decimales de SAP: no se redondean. La jefa los
// pega a veces en entero y a veces con decimales, sin ninguna regla (del 24/11 al 14/12/2026 cambió 7 veces en 9 días y
// los archivos Tran de esos días son iguales); redondear según sus días anteriores acertó 1 de 9. Lo que ella pegó solo
// se sabe con su Excel (formaTransitosTms), y al subirlo la app toma sus números tal cual.

/** HL del día por CD, con las plantas (la tabla CD | HL a la derecha de la hoja «Ocupación»), de mayor a menor. */
export function hlPorCd(filas: readonly FilaInventario[], f: { dia: number; cds?: readonly string[] | null; canales?: readonly string[]; categorias?: readonly string[] }): { cd: string; hl: number }[] {
  const cds = f.cds ? new Set(f.cds) : null;
  const canales = f.canales?.length ? new Set(f.canales) : null;
  const categorias = f.categorias?.length ? new Set(f.categorias) : null;
  const suma = new Map<string, number>();
  for (const x of filas) {
    if (x.fecha !== f.dia || (cds && !cds.has(x.cd)) || (canales && !canales.has(x.canal)) || (categorias && !categorias.has(x.categoria))) continue;
    suma.set(x.cd, (suma.get(x.cd) ?? 0) + x.total);
  }
  return [...suma].map(([cd, hl]) => ({ cd, hl })).sort((a, b) => b.hl - a.hl || orden(a.cd, b.cd));
}

/** Días, CD, canales y categorías que hay en los datos (los CD sin las plantas van primero). */
export function opcionesInventario(filas: readonly FilaInventario[]) {
  const dias = [...new Set(filas.map(x => x.fecha))].sort((a, b) => a - b);
  const plantas = new Set(CDS_PLANTA);
  const cds = [...new Set(filas.map(x => x.cd))].sort(orden);
  return {
    dias, cds: cds.filter(c => !plantas.has(c)), plantas: cds.filter(c => plantas.has(c)),
    canales: [...new Set(filas.map(x => x.canal))].filter(Boolean).sort(orden),
    categorias: [...new Set(filas.map(x => x.categoria))].filter(Boolean).sort(orden),
  };
}

// ---------- Unidades (como la tabla dinámica "TD Unidades" del Excel de datos del ZEXI) ----------

/** Filtros como los segmentadores del Excel: si una lista está vacía, no filtra. */
export interface FiltrosUnidades { fechas?: readonly number[]; meses?: readonly string[]; cds?: readonly string[] }
export interface SumaUnidades { unidades: number; hl: number }
export interface ResultadoUnidades {
  /** "General" (suma de Total General) y Total HL de cada día. */
  porDia: ({ fecha: number } & SumaUnidades)[];
  porCd: ({ cd: string } & SumaUnidades)[];
  total: SumaUnidades;
}

export function calcularUnidades(filas: readonly FilaInventario[], f: FiltrosUnidades = {}): ResultadoUnidades {
  const fechas = f.fechas?.length ? new Set(f.fechas) : null;
  const meses = f.meses?.length ? new Set(f.meses) : null;
  const cds = f.cds?.length ? new Set(f.cds) : null;
  const dia = new Map<number, SumaUnidades>(), cd = new Map<string, SumaUnidades>();
  const total: SumaUnidades = { unidades: 0, hl: 0 };
  for (const x of filas) {
    if ((fechas && !fechas.has(x.fecha)) || (meses && !meses.has(x.mes)) || (cds && !cds.has(x.cd))) continue;
    const d = dia.get(x.fecha) ?? { unidades: 0, hl: 0 };
    d.unidades += x.unidades; d.hl += x.total;
    dia.set(x.fecha, d);
    const c = cd.get(x.cd) ?? { unidades: 0, hl: 0 };
    c.unidades += x.unidades; c.hl += x.total;
    cd.set(x.cd, c);
    total.unidades += x.unidades; total.hl += x.total;
  }
  return {
    porDia: [...dia].sort((a, b) => a[0] - b[0]).map(([fecha, s]) => ({ fecha, ...s })),
    porCd: [...cd].sort((a, b) => b[1].hl - a[1].hl).map(([nombre, s]) => ({ cd: nombre, ...s })),
    total,
  };
}

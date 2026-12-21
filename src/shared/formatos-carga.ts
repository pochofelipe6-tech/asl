// Formatos de Excel que alimentan Service level (Carga de datos). La página pide cada uno con su botón y, al subir un
// archivo, lo reconoce por sus hojas (y el de plantas también por el nombre) y dice qué información va a guardar.
// - «1.1. Datos ZEXI»: inventario (hoja ZEXI), hoja Tránsitos y TD Unidades (inventario-excel.ts).
// - «2.1. Plantas»: inventario de las plantas (su hoja ZEXI, sin regional) para la pestaña Plantas.
// - «Base Datos»: los maestros que la hoja ZEXI busca con BUSCARV (Fuente, CDs, Producción SKUs, Semanas…). Se guarda
//   entero (base-datos.ts) y con él se calcula el inventario de SAP.
// - Los que el reporte «3.1. Inventario Regional Norte» buscaba con BUSCARV en otros archivos. Se lee lo mismo que
//   busca el Excel, con la misma regla (la primera fila que coincide; la que no está da 0 o queda vacía):
//   · «Capacidades País»: hoja Capacidades, CD (columna C) → Capacidad 2026 (columna F). Hoja Ocupación.
//   · «Inventario Fiscal – Regional Norte»: hoja Base, CD (columna D) → fecha del inventario (columna E). Hoja Ocupación.
//   · «Preventa Regional Norte»: hoja Preventa x Canal, CD (columna B) → preventa (columna D). Hoja Ocupación.
//   · «4. Tránsitos Regional Norte»: hoja Tránsitos, llave Ce.+Material (columna A) → Hl (columna B). Hoja Llave TSO.
//   Cada uno se guarda como una «foto» con el día desde el que vale: la app usa, para cada día, la foto más reciente
//   que no sea posterior a ese día.
// - Las tablas que la jefa pega en la hoja «Tránsitos» del 1.1 (TABLAS_JEFA): ZLTIC, TMS CD y TMS Plantas a diario, y
//   FRC Semanal cada lunes. Se guardan con su día (FRC Semanal, con el lunes de su semana) y la app las pone en la hoja
//   ZEXI solo en esos días, con las mismas fórmulas del Excel (aplicarComplementos). ZLTIC sale del listado «Tran» de
//   SAP; TMS CD y TMS Plantas, del plan TMS que llega por correo (formato-tms.ts), como las arma la jefa.
// La lectura de los archivos está en formatos-lector.ts y formato-tablas-jefa.ts (solo la usa Carga de datos).
import { CDS_PLANTA } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';
import { diaDeIso, fechaDeDia } from './t1.ts';
import type { Viaje } from './viajes.ts';

/** Los datos que se guardan como foto (clave → valor) y lo que buscan en su archivo. */
export const COMPLEMENTOS = {
  capacidades: { archivo: 'Capacidades País', hoja: 'Capacidades', clave: 2, valor: 5, columnas: 'C (CD) y F (capacidad)', que: 'Capacidad de cada CD (hoja Ocupación)', unidad: 'hl' },
  inventario_fiscal: { archivo: 'Inventario Fiscal – Regional Norte', hoja: 'Base', clave: 3, valor: 4, columnas: 'D (CD) y E (fecha)', que: 'Fecha del último inventario de cada CD (hoja Ocupación)', unidad: 'fecha' },
  preventa_cd: { archivo: 'Preventa Regional Norte', hoja: 'Preventa x Canal', clave: 1, valor: 3, columnas: 'B (CD) y D (preventa)', que: 'Preventa de cada CD (hoja Ocupación)', unidad: 'hl' },
  transitos_llave: { archivo: '4. Tránsitos Regional Norte', hoja: 'Tránsitos', clave: 0, valor: 1, columnas: 'A (llave Ce.+Material) y B (Hl)', que: 'Tránsitos de cada llave (hoja Llave TSO)', unidad: 'hl' },
} as const;
export type TipoComplemento = keyof typeof COMPLEMENTOS;
export const TIPOS_COMPLEMENTO = Object.keys(COMPLEMENTOS) as TipoComplemento[];

/**
 * Las tablas que la jefa pega en la hoja «Tránsitos» del 1.1, con los títulos de sus columnas (la «Llave 2» = llave &
 * fecha puede venir o no: no se usa). «titulo» es el de la columna de la llave, que dice qué tabla es.
 */
export const TABLAS_JEFA = {
  // En la app se llama «Tránsito»; en el Excel, el bloque es «ZLTIC».
  zltic: { archivo: 'Tránsito', titulo: 'llave transitos', columnas: 'Fecha, Llave Tránsitos y Hl', que: 'Tránsitos de cada producto y CD (a diario)', semanal: false },
  tms_cd: { archivo: 'TMS CD', titulo: 'llave tms', columnas: 'Fecha, Llave TMS y Hl', que: 'TMS de cada producto y CD (a diario). Sale del plan TMS del correo («TMS Shipment Plan T1 dd de <Mes>.xlsb»), que trae también TMS Plantas', semanal: false },
  tms_plantas: { archivo: 'TMS Plantas', titulo: 'llave tms plantas', columnas: 'Fecha, Llave TMS Plantas y Hl', que: 'TMS de cada producto en las plantas (a diario). Sale del mismo plan TMS del correo que TMS CD', semanal: false },
  frc_semanal: { archivo: 'FRC Semanal', titulo: 'llave 3', columnas: 'Semana, Llave 3 y Forecast Semanal', que: 'Forecast de la semana de cada producto y CD (cada lunes)', semanal: true },
} as const;
export type TipoTablaJefa = keyof typeof TABLAS_JEFA;
export const TIPOS_TABLA_JEFA = Object.keys(TABLAS_JEFA) as TipoTablaJefa[];
export const esTablaJefa = (tipo: string): tipo is TipoTablaJefa => tipo in TABLAS_JEFA;
/**
 * El FRC Día del «5. Forecast Diario» (hoja FRC Día) por llave Ce.+Material y día: lo pasa el módulo Forecast cada vez
 * que se guarda el forecast (frcDiaDe, forecast.ts). No se sube en Carga de datos.
 */
export const TIPO_FRC_DIA = 'frc_dia' as const;
/** Todo lo que se guarda en columnas fecha, clave y valor: los archivos del 3.1, las tablas de la jefa y el FRC Día. */
export type TipoFoto = TipoComplemento | TipoTablaJefa | typeof TIPO_FRC_DIA;
export const TIPOS_FOTO: readonly TipoFoto[] = [...TIPOS_COMPLEMENTO, ...TIPOS_TABLA_JEFA, TIPO_FRC_DIA];
/** Lo que usa la hoja ZEXI (aplicarComplementos) además de los archivos del 3.1: las tablas de la jefa y el FRC Día. */
export const TIPOS_ZEXI: readonly TipoFoto[] = [...TIPOS_TABLA_JEFA, TIPO_FRC_DIA];

/** Los formatos que se pueden subir en Carga de datos. */
export type FormatoPedido = 'zexi' | 'plantas' | 'sap' | 'base_datos' | 'vttp' | TipoComplemento | TipoTablaJefa;
/** Pestaña del inventario y los datos que cambian en ella. */
export interface ActualizaInventario { pestana: string; datos: string }

/** Las pestañas que muestran Tránsitos, TMS y FRC W (y los DC que salen de ellos), menos Ocupación y Plantas. */
const PESTANAS_ZEXI = 'OS, Seg Día, Regional, Inventarios, Regional Res, Regional Norte, Portafolio P y Portafolio SAI';
/**
 * Qué se actualiza en el inventario con cada formato (sale de qué campos usa cada tabla del Excel). Lo que se sube a
 * diario: el inventario de SAP, y las tablas de la jefa (ZLTIC, TMS CD y TMS Plantas a diario y FRC Semanal cada lunes).
 */
export const ACTUALIZA: Readonly<Record<FormatoPedido | 'reporte', readonly ActualizaInventario[]>> = {
  sap: [
    { pestana: 'Todas las pestañas menos Plantas', datos: 'El inventario del día. La app calcula las demás columnas de la hoja ZEXI con sus fórmulas: Hl, PT Piso, Calidad, Bloqueado, CD, Canal, Categoría, Empaque, Capacidad, Tránsitos, TMS, FRC W, FRC, Safety Stock, Stock Máx, Portafolio, Focos SAI…' },
    { pestana: 'Carga de datos', datos: 'Pestaña ZEXI (columnas A a AZ)' },
  ],
  base_datos: [
    { pestana: 'Carga de datos', datos: 'Pestaña Base Datos (todas sus hojas)' },
    { pestana: 'Todas las pestañas menos Plantas (al subir el inventario de SAP)', datos: 'Factor, CC, Canal, Categoría, Empaque y Producción de cada material; CD y Regional de cada centro; Semana de cada día' },
  ],
  zexi: [
    { pestana: 'Todas las pestañas menos Plantas', datos: 'El inventario del día: HL, PT Piso, Calidad, Bloqueado, Tránsitos, FRC, TMS, TMS D+1, DC, TSO, Safety Stock, Stock Máx, No Show, SO…' },
    { pestana: 'Carga de datos', datos: 'Pestañas ZEXI, Tránsitos (Tránsito, TMS, FRC Semanal, Focos, DOI, Portafolio…) y TD Unidades' },
  ],
  reporte: [
    { pestana: 'Todas las pestañas', datos: 'El inventario de sus días, como lo muestra el Excel' },
    { pestana: 'Ocupación (de su último día)', datos: 'Tabla 2 (PT Piso, descargas, No Show), Capacidad, Inventarios y Preventa' },
    { pestana: 'Llave TSO (de su último día)', datos: 'Tránsitos' },
    { pestana: 'Plantas', datos: 'Inventario de las plantas' },
  ],
  plantas: [{ pestana: 'Plantas', datos: 'Todo: PT Piso, Calidad, Bloqueado, Total HL, FRC, TMS, DC Piso…' }],
  transitos_llave: [{ pestana: 'Llave TSO', datos: 'Tránsitos' }],
  capacidades: [
    { pestana: 'Ocupación', datos: 'Capacidad, % Ocupación y % Ocupación + Tránsitos' },
    { pestana: 'Ocupación CDs', datos: 'Capacidad y % Ocupación' },
    { pestana: 'OS, Regional, Inventarios, Regional Res, Regional Norte, Portafolio P y Portafolio SAI', datos: '% Ocupación' },
  ],
  inventario_fiscal: [{ pestana: 'Ocupación', datos: 'Inventarios (fecha del último inventario de cada CD)' }],
  preventa_cd: [{ pestana: 'Ocupación', datos: 'Preventa y Variación (Preventa − FRC)' }],
  zltic: [
    { pestana: 'Ocupación', datos: 'Tránsitos y % Ocupación + Tránsitos' },
    { pestana: PESTANAS_ZEXI, datos: 'Tránsitos y DC Piso+Tran+TMS' },
    { pestana: 'Llave TSO', datos: 'Tránsitos de cada llave (los mismos del archivo 4. Tránsitos; algunos vienen redondeados a HL enteros)' },
    { pestana: 'Carga de datos', datos: 'ZEXI (columna Tránsitos) y Tránsitos (tabla Tránsito)' },
  ],
  tms_cd: [
    { pestana: 'Ocupación', datos: 'TMS' },
    { pestana: PESTANAS_ZEXI, datos: 'TMS y DC Piso+Tran+TMS' },
    { pestana: 'Carga de datos', datos: 'ZEXI (columnas TMS, DC y OOR) y Tránsitos (tabla TMS CD)' },
  ],
  tms_plantas: [
    { pestana: 'Carga de datos', datos: 'Tránsitos (tabla TMS Plantas)' },
    { pestana: 'Ninguna pestaña del inventario', datos: 'En el Excel la hoja ZEXI no usa esta tabla: el TMS de las plantas sale en 0' },
  ],
  frc_semanal: [
    { pestana: PESTANAS_ZEXI, datos: 'FRC W (de toda la semana)' },
    { pestana: 'Carga de datos', datos: 'ZEXI (columna FRC W) y Tránsitos (tabla FRC Semanal)' },
  ],
  vttp: [
    { pestana: 'Carga de datos', datos: '4. Tránsitos (columna Load de DATA, hojas VTTP y Validación ETA)' },
    { pestana: 'Ninguna pestaña del inventario', datos: 'El VTTP solo dice el transporte de cada entrega: no cambia los tránsitos' },
  ],
};

interface DefinicionFormato<F extends string> {
  formato: F; archivo: string; que: string;
  /** Se pide en Carga de datos, con su botón (los demás se reconocen si se suben, pero no se piden). */
  pedido?: boolean;
  /** Lo sube la jefa. */
  jefa?: boolean;
}
/** Los formatos que reconoce Carga de datos, en su orden. */
export const FORMATOS: readonly DefinicionFormato<FormatoPedido>[] = [
  { formato: 'sap', archivo: 'Inventario SAP (ZEXI)', que: 'Inventario del día de SAP (archivo «ZEXI»): Material, Descripción Material, Ce., Alm., Libre Util, In control-cal, Bloqueado 1, Total General y UM. Puede venir en uno o en dos archivos (KOPPS y Bavaria): ninguno borra lo del otro. La app calcula lo demás. Con el mismo botón se sube el de las plantas («ZEXI Plantas»)', pedido: true },
  // Las plantas se suben con el botón del inventario de SAP (la tarjeta «Inventario SAP» es la de los dos archivos).
  { formato: 'plantas', archivo: '2.1. Plantas', que: 'Inventario de las plantas (pestaña Plantas): el archivo «ZEXI Plantas» de SAP o el 2.1' },
  // El módulo Tránsito Regional Norte recibe las tres tablas operativas. FRC Semanal se sigue montando cada semana.
  ...TIPOS_TABLA_JEFA.map(t => ({ formato: t, archivo: TABLAS_JEFA[t].archivo, que: TABLAS_JEFA[t].que, pedido: t === 'zltic' || t === 'tms_cd' || t === 'tms_plantas' || t === 'frc_semanal', jefa: true })),
  // El VTTP de SAP (Entrega, Sec., Transporte): la hoja VTTP del «4. Tránsitos», con el transporte de cada viaje.
  { formato: 'vttp', archivo: 'VTTP', que: 'Transporte («Load») de cada entrega en tránsito, de SAP (Entrega, Sec. y Transporte): la hoja VTTP del «4. Tránsitos». No cambia los tránsitos', pedido: true, jefa: true },
  { formato: 'base_datos', archivo: 'Base Datos', que: 'Maestros que busca la hoja ZEXI: Fuente (Factor, CC, Canal, Categoría, Empaque), CDs (CD y Regional), Producción SKUs y Semanas. No se pide: si cambia, se sube con cualquier botón y la app la reconoce' },
  { formato: 'zexi', archivo: '1.1. Datos ZEXI', que: 'Inventario de todas las pestañas, hoja Tránsitos y TD Unidades' },
  { formato: 'transitos_llave', archivo: COMPLEMENTOS.transitos_llave.archivo, que: COMPLEMENTOS.transitos_llave.que },
  { formato: 'capacidades', archivo: COMPLEMENTOS.capacidades.archivo, que: COMPLEMENTOS.capacidades.que },
  { formato: 'inventario_fiscal', archivo: COMPLEMENTOS.inventario_fiscal.archivo, que: COMPLEMENTOS.inventario_fiscal.que },
  { formato: 'preventa_cd', archivo: COMPLEMENTOS.preventa_cd.archivo, que: COMPLEMENTOS.preventa_cd.que },
];

/** Lo leído de un archivo de los que se guardan como foto. */
export interface LecturaComplemento {
  /** La primera fila de cada clave (como BUSCARV), en el orden del archivo. */
  valores: { clave: string; valor: number }[];
  /** Título de la columna del valor en el archivo (si lo trae). */
  titulo: string;
  /** Filas con una clave que ya había salido (BUSCARV usa la primera): no se guardan. */
  repetidas: number;
  /** Preventa: la fecha y el canal que tiene elegidos la tabla de la hoja Preventa x Canal (tránsitos: la fecha de los viajes). */
  fechaArchivo: number | null; canal: string | null;
  /** Si el archivo llegó distinto al formato que leía el 3.1 y se convirtió (p. ej. la hoja DATA de tránsitos). */
  conversion?: {
    /** Filas tomadas y filas sin el formato (títulos, totales, vacías) que no se usan. */
    filas: number; descartadas: number;
    /** Celdas con espacios de más o errores (#N/D). */
    limpiadas: number;
    /** Filas cuyo HL venía redondeado en el archivo. */
    redondeadas: number;
    completadas: Record<string, number>;
    /** Filas sin forma de pasar a HL: cuentan 0. */
    sinFactor: number;
    /** Fechas de los viajes. */
    fechas: number[];
    /** De dónde se convirtió: la hoja DATA del archivo 4 o el listado de SAP. */
    origen: 'data' | 'sap';
    /** La fecha del encabezado del listado de SAP («FECHA : 02.12.2026»), si la trae. */
    fechaListado?: number | null;
    /** Listado de SAP: cada material con lo que sumó en cada llave, para volver a calcular su HL si se registra su CC. */
    materiales?: MaterialTransito[];
  };
  /** El listado de SAP (Tran) viaje por viaje: con esto se arma la hoja DATA (viajes.ts). */
  viajes?: Viaje[];
}

/**
 * Lo leído de una tabla de la jefa: día de cada fila (FRC Semanal: el lunes de su semana), llave y valor. Como el
 * BUSCARV del Excel, de cada llave y día vale la primera fila.
 */
export interface LecturaTablaJefa {
  tipo: TipoTablaJefa;
  dia: number[]; clave: string[]; valor: number[];
  /** Filas con una llave y día que ya habían salido (no se guardan). */
  repetidas: number;
  /** Filas sin fecha (o semana) o sin llave: títulos, totales u otros datos. */
  descartadas: number;
  /** Celdas de valor con texto («-», #N/D…): cuentan 0, como en el Excel. */
  enCero: number;
  /** Si el archivo traía los títulos de la tabla (si no, se reconoció por el contenido). */
  conTitulos: boolean;
  /** Fechas con el día y el mes volteados al pegarlas en el Excel (12/08 en vez de 08/12) que se corrigieron. */
  corregidas?: number;
  /**
   * ZLTIC armado del listado de SAP de tránsitos (archivo «Tran»): trae los viajes en tránsito, no la fecha del ZLTIC.
   * El día se elige al revisar (por defecto, el del encabezado del listado o hoy) y se pone en todas sus filas.
   */
  listado?: NonNullable<LecturaComplemento['conversion']>;
  /**
   * TMS CD y TMS Plantas armados con el plan TMS del correo (hoja Data TMS, formato-tms.ts). Todas sus filas van con
   * la fecha del plan (la de su primera fila PT, como hace la jefa); al revisar se puede elegir otra.
   */
  plan?: PlanTms;
}

/** Un material del listado de tránsitos de SAP y cómo se pasó a HL (formato-transitos.ts). */
export interface MaterialTransito {
  material: string; descripcion: string;
  /** Filas del listado con ese material. */
  filas: number;
  /** El CC con que se calculó su HL y de dónde salió: lo guardado (Base Datos o el inventario), la descripción o ninguno. */
  cc: number | null; deCc: 'guardado' | 'descripcion' | null;
  /** Por llave (Ce. destino + material): las unidades (en litros, ya ÷ 30) y los HL que sumó. */
  llaves: [llave: string, unidades: number, hl: number][];
}

/** Lo leído del plan TMS del correo («TMS Shipment Plan T1 dd de <Mes>.xlsb», hoja Data TMS), para la revisión. */
export interface PlanTms {
  /** Renglones del plan (con origen, destino y SKU) y los de producto terminado (TIPO = PT), los únicos que suman. */
  filas: number; pt: number;
  /** Renglones PT que van a un CD de la Regional Norte (los de TMS CD). */
  ptNorte: number;
  /** La fecha de la primera fila PT: la del plan (la jefa la copia en toda la columna Fecha). */
  fechaPlan: number | null;
  /** Renglones PT con otra fecha o sin fecha (viajes de los días siguientes): como en el Excel, van con la del plan. */
  otraFecha: number;
  /** Destinos sin regional en Base Datos ni en el plan: sus renglones no entran en TMS CD. */
  sinRegional: string[];
  /** Destinos que no están en Base Datos (hoja CDs): su regional sale de la columna Region del plan. */
  regionalDelPlan: string[];
  /** Si había Base Datos guardada para la regional de los destinos (si no, todas salen de la columna Region del plan). */
  baseDatos: boolean;
}

export const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();

/** Qué formato es, por las hojas que trae (y el de plantas también por el nombre del archivo). */
export function identificarFormato(hojas: ReadonlySet<string>, nombreArchivo: string): 'zexi' | 'plantas' | TipoComplemento | null {
  const tiene = (h: string) => hojas.has(h);
  if (tiene('zexi')) return /planta/i.test(nombreArchivo) || !tiene('transitos') ? 'plantas' : 'zexi';
  if (tiene('preventa x canal')) return 'preventa_cd';
  if (tiene('capacidades')) return 'capacidades';
  if (tiene('base') && ['cronograma de inve', 'td inventarios', 'modificar datos'].some(tiene)) return 'inventario_fiscal';
  if (tiene('transitos') && ['llave', 'td transitos sku', 'validacion eta', 'arribos', 'eta'].some(tiene)) return 'transitos_llave';
  return null;
}

// ---------- Lo guardado: una foto por día ----------

export interface ColumnasComplemento {
  tipo: TipoFoto; version: 1;
  /** Día desde el que vale la foto (uno por fila). */
  fecha: number[];
  clave: string[];
  valor: number[];
}
export const MAX_FILAS_COMPLEMENTO = 50_000;
/** Las tablas de la jefa traen una fila por producto y CD de cada día (la hoja Tránsitos del 1.1 tiene ~100.000 por semestre). */
export const MAX_FILAS_TABLA_JEFA = 600_000;
export const ESQUEMA_COMPLEMENTO = { filas: ['fecha', 'clave', 'valor'] } as const;

export function columnasComplemento(tipo: TipoComplemento, dia: number, lectura: LecturaComplemento): ColumnasComplemento {
  return { tipo, version: 1, fecha: lectura.valores.map(() => dia), clave: lectura.valores.map(x => x.clave), valor: lectura.valores.map(x => x.valor) };
}

/** Las filas de una tabla de la jefa de los días elegidos, para guardar. */
export function columnasTablaJefa(l: LecturaTablaJefa, dias: ReadonlySet<number>): ColumnasComplemento {
  const c: ColumnasComplemento = { tipo: l.tipo, version: 1, fecha: [], clave: [], valor: [] };
  l.dia.forEach((d, i) => { if (dias.has(d)) { c.fecha.push(d); c.clave.push(l.clave[i]); c.valor.push(l.valor[i]); } });
  return c;
}

export function validarColumnasComplemento(tipo: TipoFoto) {
  const max = esTablaJefa(tipo) || tipo === TIPO_FRC_DIA ? MAX_FILAS_TABLA_JEFA : MAX_FILAS_COMPLEMENTO;
  return (datos: unknown): string | null => {
    const d = datos as Partial<ColumnasComplemento> | null;
    if (!d || d.tipo !== tipo || d.version !== 1) return 'El tipo de archivo no coincide.';
    const n = d.fecha?.length ?? 0;
    if (n < 1 || n > max) return 'Las columnas no son válidas.';
    if (!Array.isArray(d.fecha) || !d.fecha.every(x => Number.isInteger(x) && x > 0)) return 'Las fechas no son válidas.';
    if (!Array.isArray(d.clave) || d.clave.length !== n || !d.clave.every(x => typeof x === 'string' && x.length > 0 && x.length <= 200)) return 'Las claves no son válidas.';
    if (!Array.isArray(d.valor) || d.valor.length !== n || !d.valor.every(x => typeof x === 'number' && Number.isFinite(x))) return 'Los valores no son válidos.';
    return null;
  };
}

/** Las fotos de un tipo, por día (de la más vieja a la más nueva), con sus valores por clave sin tildes ni mayúsculas. */
export function fotosComplemento(c: ColumnasComplemento | null | undefined): { dia: number; valores: Map<string, number> }[] {
  if (!c) return [];
  const porDia = new Map<number, Map<string, number>>();
  c.fecha.forEach((dia, i) => {
    let m = porDia.get(dia);
    if (!m) { m = new Map(); porDia.set(dia, m); }
    const k = normal(c.clave[i]);
    if (!m.has(k)) m.set(k, c.valor[i]);
  });
  return [...porDia].sort((a, b) => a[0] - b[0]).map(([dia, valores]) => ({ dia, valores }));
}

// ---------- Semanas (FRC Semanal) ----------

/** Lunes de la semana de un día de Excel (en los días de Excel, (día + 5) % 7 es 0 los lunes). */
export const lunesDe = (dia: number) => dia - ((dia + 5) % 7);
/** Si el día (de Excel) es sábado. */
export const esSabado = (dia: number) => (dia + 5) % 7 === 5;
/**
 * Semana del año, como la hoja Semanas que usa el 1.1 (semana ISO: de lunes a domingo; la 1 es la que tiene el primer
 * jueves del año). Coincide con la llave 3 de todas las filas del inventario de julio a diciembre de 2026.
 */
export function semanaDeDia(dia: number): number {
  const lunes = lunesDe(dia);
  const anio = fechaDeDia(lunes + 3).getUTCFullYear();
  return Math.round((lunes - lunesDe(diaDeIso(`${anio}-01-04`))) / 7) + 1;
}
/** El lunes de la semana con ese número más cercana a la referencia (la tabla trae solo el número, sin año). */
export function lunesDeSemana(semana: number, referencia: number): number {
  const anio = fechaDeDia(referencia).getUTCFullYear();
  let mejor = NaN;
  for (const a of [anio - 1, anio, anio + 1]) {
    const lunes = lunesDe(diaDeIso(`${a}-01-04`)) + (semana - 1) * 7;
    if (Number.isNaN(mejor) || Math.abs(lunes - referencia) < Math.abs(mejor - referencia)) mejor = lunes;
  }
  return mejor;
}

// ---------- FRC del día ----------

/**
 * Peso de cada día en su semana: FRC del día = FRC W × peso. El Excel trae el FRC del archivo «5. Forecast Diario»,
 * que es el FRC Semanal repartido por día de la semana (en todas las filas de cada día guardado, FRC ÷ FRC W da la
 * misma cifra: lunes 13 %, martes y miércoles 17 %, jueves y viernes 18 %, sábado 15 %; en la semana 49 de 2026, 1/6
 * cada día; hasta octubre no era así). Solo cuentan los días en que casi todas las filas dan el mismo peso. Para un
 * día que no tiene peso:
 * - si su semana ya tiene días y todos repiten el peso de la semana anterior, el de su día de la semana;
 * - si los días de su semana tienen todos el mismo peso (se repartió parejo), ese;
 * - si no, el de su día de la semana más reciente. null si no hay ninguno.
 */
export function pesosFrc(filas: readonly { fecha: number; frc: number; zexi: { frcW: number | null } }[]): (dia: number) => number | null {
  // Por día: cuántas filas dan cada peso (redondeado, para contar) y el peso exacto de la fila con más FRC W.
  const cuenta = new Map<number, Map<number, { n: number; w: number; peso: number }>>();
  const filasDia = new Map<number, number>();
  for (const f of filas) {
    const w = f.zexi.frcW ?? 0;
    if (!(f.frc > 0 && w > 0)) continue;
    let m = cuenta.get(f.fecha);
    if (!m) { m = new Map(); cuenta.set(f.fecha, m); }
    const k = Math.round((f.frc / w) * 1e4);
    const x = m.get(k);
    if (!x) m.set(k, { n: 1, w, peso: f.frc / w });
    else { x.n++; if (w > x.w) { x.w = w; x.peso = f.frc / w; } }
    filasDia.set(f.fecha, (filasDia.get(f.fecha) ?? 0) + 1);
  }
  const peso = new Map<number, number>();
  for (const [d, m] of cuenta) {
    const mejor = [...m.values()].reduce((a, b) => (b.n > a.n ? b : a));
    if (mejor.n >= 0.95 * filasDia.get(d)!) peso.set(d, mejor.peso);
  }
  const dias = [...peso.keys()].sort((a, b) => a - b);
  const deSemana = (d: number) => d - lunesDe(d);
  const igual = (a: number, b: number) => Math.abs(a - b) < 1e-6;
  const hechos = new Map<number, number | null>();
  return (dia: number) => {
    const ya = peso.get(dia);
    if (ya !== undefined) return ya;
    if (hechos.has(dia)) return hechos.get(dia)!;
    const lunes = lunesDe(dia);
    const antes = new Map<number, number>();
    for (const d of dias) { if (d >= lunes) break; antes.set(deSemana(d), peso.get(d)!); }
    const semana = dias.filter(d => d >= lunes && d < lunes + 7);
    const anterior = antes.get(deSemana(dia)) ?? null;
    let r = anterior;
    if (semana.length && !(anterior !== null && semana.every(d => { const p = antes.get(deSemana(d)); return p !== undefined && igual(p, peso.get(d)!); }))) {
      const primero = peso.get(semana[0])!;
      if (semana.every(d => igual(peso.get(d)!, primero))) r = primero;
    }
    hechos.set(dia, r);
    return r;
  };
}

/** La foto que vale para un día: la más reciente que no es posterior a él. */
export function fotoDelDia<T extends { dia: number }>(fotos: readonly T[], dia: number): T | null {
  let r: T | null = null;
  for (const f of fotos) { if (f.dia <= dia) r = f; else break; }
  return r;
}

export type ComplementosGuardados = Partial<Record<TipoFoto, ColumnasComplemento | null>>;

/**
 * El número como lo muestra Excel sin decimales (formato «Personalizada» de las tablas dinámicas): 49,5 → 50 y
 * 41,184 → 41. Es lo que queda cuando la jefa pega la tabla desde otra ventana de Excel con «Coincidir con formato de
 * destino» (se pega lo que se ve, no el valor). Las cifras van a 15 dígitos, como Excel, para que 49,4999999… sea 50.
 */
export const enteroComoExcel = (x: number) => (Number.isFinite(x) ? Math.sign(x) * Math.round(Math.abs(Number(x.toPrecision(15)))) || 0 : x);

/**
 * Pone en las filas del inventario las tablas de la jefa (aplicarTablasJefa), el FRC Día del forecast (aplicarFrcDia)
 * y lo de los archivos que se guardan como foto, desde el día de cada foto: capacidad, fecha del último inventario y
 * preventa por CD, y tránsitos por llave (la llave que no está en la foto da 0, como el SI.ERROR(BUSCARV(…);0) del
 * Excel), salvo en los días que ya traen los del reporte 3.1. Los días sin foto se quedan con lo que traían. La
 * capacidad de las plantas (Barranquilla, Atlántico) no cambia con las fotos: en el Excel la hoja Ocupación no las trae
 * y su capacidad sale del ZEXI. Al final, la capacidad, la fecha del último inventario y la preventa de cada CD quedan
 * en todos los días con las de su último día (aplicarUltimoPorCd), como las calcula el Excel.
 */
export function aplicarComplementos(filas: FilaInventario[], guardados: ComplementosGuardados): FilaInventario[] {
  // Primero las tablas de la jefa: los tránsitos por llave del ZLTIC del día van antes que la foto vigente del 4. Tránsitos.
  aplicarTablasJefa(filas, guardados);
  aplicarFrcDia(filas, guardados[TIPO_FRC_DIA]);
  aplicarFotos(filas, guardados);
  aplicarUltimoPorCd(filas);
  return filas;
}

/**
 * FRC = el FRC Día del forecast guardado (Ce.+Material de ese día), en todas las filas de los días que trae; la llave
 * que no está da 0. Es la fórmula de la columna FRC del 1.1: =SI.ERROR(BUSCARV(Ce.&Material&Fecha;'[5. Forecast
 * Diario]FRC Día'!B:H;7;0);0). Como busca en el libro del forecast, cuando la jefa lo actualiza su Excel recalcula
 * también los días pasados (el 14 y el 15/12/2026, al cambiar la semana 51): por eso va en todas las filas, también en
 * las que vienen de su Excel (deExcel). Con el forecast guardado sale igual a su 3.1 los 141 días del 01/07 al
 * 16/12/2026. Los días que el forecast no trae se quedan como estaban (FRC W × peso del día, aplicarTablasJefa).
 */
function aplicarFrcDia(filas: FilaInventario[], c: ColumnasComplemento | null | undefined): void {
  const porDia = new Map(fotosComplemento(c).map(f => [f.dia, f.valores]));
  if (!porDia.size) return;
  for (const f of filas) {
    const m = porDia.get(f.fecha);
    if (m) f.frc = m.get(normal(`${f.centro}${f.codigo}`)) ?? 0;
  }
}

/**
 * Capacidad, fecha del último inventario y preventa de cada CD: en todos los días, las de su último día. En el Excel
 * son BUSCARV solo por CD, sin la fecha (Capacidad del 1.1: =SI.ERROR(BUSCARV(Ce.;Capacidades!B:D;3;0);0); Capacidad,
 * Inventarios y Preventa de la hoja Ocupación del 3.1), así que al abrir el libro todos los días toman el valor de hoy:
 * en su 3.1 del 16/12/2026, la capacidad de AV20 hasta el 10/12 y el inventario y la preventa hasta el 30/11 ya tenían
 * el valor nuevo. De la capacidad cuenta la mayor del día (la que usa la hoja Ocupación) y solo si es mayor que 0; de
 * los otros dos, el último día que los trae.
 */
function aplicarUltimoPorCd(filas: FilaInventario[]): void {
  interface Ultimo { dia: number; valor: number }
  const capacidad = new Map<string, Ultimo>(), inventario = new Map<string, Ultimo>(), preventa = new Map<string, Ultimo>();
  const anotar = (m: Map<string, Ultimo>, cd: string, dia: number, valor: number | null, mayor: boolean) => {
    if (valor === null || !Number.isFinite(valor)) return;
    const x = m.get(cd);
    if (!x || dia > x.dia) m.set(cd, { dia, valor });
    else if (dia === x.dia && mayor && valor > x.valor) x.valor = valor;
  };
  for (const f of filas) {
    if (f.capacidad > 0) anotar(capacidad, f.cd, f.fecha, f.capacidad, true);
    anotar(inventario, f.cd, f.fecha, f.inventarioFiscal, false);
    anotar(preventa, f.cd, f.fecha, f.preventaRegional, false);
  }
  for (const f of filas) {
    const c = capacidad.get(f.cd), i = inventario.get(f.cd), p = preventa.get(f.cd);
    if (c) f.capacidad = c.valor;
    if (i) f.inventarioFiscal = i.valor;
    if (p) f.preventaRegional = p.valor;
  }
}

function aplicarFotos(filas: FilaInventario[], guardados: ComplementosGuardados): void {
  const fotos = Object.fromEntries(TIPOS_COMPLEMENTO.map(t => [t, fotosComplemento(guardados[t])])) as Record<TipoComplemento, ReturnType<typeof fotosComplemento>>;
  if (TIPOS_COMPLEMENTO.every(t => !fotos[t].length)) return;
  const plantas = new Set(CDS_PLANTA);
  const porDia = new Map<number, Partial<Record<TipoComplemento, Map<string, number> | null>>>();
  const delDia = (dia: number) => {
    let x = porDia.get(dia);
    if (!x) { x = Object.fromEntries(TIPOS_COMPLEMENTO.map(t => [t, fotoDelDia(fotos[t], dia)?.valores ?? null])); porDia.set(dia, x); }
    return x;
  };
  for (const f of filas) {
    const x = delDia(f.fecha);
    const cd = normal(f.cd);
    const cap = x.capacidades?.get(cd);
    if (cap !== undefined && !plantas.has(f.cd)) f.capacidad = cap;
    const inv = x.inventario_fiscal?.get(cd);
    if (inv !== undefined) f.inventarioFiscal = inv;
    const pre = x.preventa_cd?.get(cd);
    if (pre !== undefined) f.preventaRegional = pre;
    // El día que trae sus propios tránsitos por llave (subido con el reporte 3.1) se queda con los del Excel.
    if (x.transitos_llave && f.transitosLlave === null) f.transitosLlave = x.transitos_llave.get(normal(`${f.centro}${f.codigo}`)) ?? 0;
  }
}

/**
 * Las tablas de la jefa, en los días que trae cada una (FRC Semanal: en toda su semana), con las fórmulas de la hoja
 * ZEXI del 1.1 (la llave que no está da 0, como SI.ERROR(BUSCARV(…);0)):
 * - Tránsitos = ZLTIC de Ce.+Material+Fecha, solo en los almacenes que terminan en 01 o 28.
 * - TMS = TMS CD de Ce.+Material+Fecha, solo si la fila SIGUIENTE es de un almacén que termina en 01 (la fórmula del
 *   Excel mira la celda de abajo: =SI(DERECHA(E3;2)="01";…) en la fila 2). Por eso «filas» debe venir completa y en
 *   el orden en que se guardó (el de la hoja ZEXI).
 * - FRC W = FRC Semanal de Ce.+Material+Semana. El FRC del día lo sigue con el mismo peso del día (pesosFrc): si el
 *   FRC W cambia, el FRC cambia en la misma proporción; si no tenía FRC W, FRC = FRC W × peso del día.
 * - Tránsitos de Llave TSO = ZLTIC de Ce.+Material (en todas las filas de la llave), si la fila no trae los suyos del
 *   reporte 3.1 y ese día no se subió el archivo 4. Tránsitos: es la misma cifra (el 03/12/2026, las 1.252 llaves),
 *   aunque el ZLTIC trae algunas redondeadas a HL enteros.
 * - TMS D+1 = TMS CD del plan del domingo, solo los sábados, en todas las filas de la llave Ce.+Material, como la jefa:
 *   en su 3.1 de julio a diciembre de 2026 lo llenó 19 de 24 sábados con el plan del domingo, y de lunes a viernes lo
 *   dejó en 0 salvo 6 días (con esta regla, 129 de 140 días iguales). Solo en las filas que armó la app con SAP
 *   (deSap); de lunes a viernes, o si aún no se subió el plan del domingo, queda como estaba.
 * TMS Plantas no se usa: la hoja ZEXI no lo busca. Las filas sin almacén (cargas viejas) se quedan como estaban, y las
 * que vienen de un Excel de la jefa (deExcel) también: ya traen los Tránsitos, TMS y FRC con los que ella armó el Excel,
 * y un ZLTIC descargado a otra hora los cambiaría (el 09/12/2026, 223 filas).
 * Con esas reglas sale igual a todas las filas guardadas de julio a diciembre de 2026.
 */
function aplicarTablasJefa(filas: FilaInventario[], guardados: ComplementosGuardados): void {
  const porDia = (t: TipoTablaJefa) => new Map(fotosComplemento(guardados[t]).map(f => [f.dia, f.valores]));
  const zltic = porDia('zltic'), tms = porDia('tms_cd'), frc = porDia('frc_semanal');
  if (!zltic.size && !tms.size && !frc.size) return;
  const conArchivo4 = new Set(fotosComplemento(guardados.transitos_llave).map(f => f.dia));
  const semanas = new Map<number, number>();
  // Al cambiar el FRC W, el FRC conserva su peso en la semana: FRC ÷ FRC W no cambia, así que se puede calcular sobre la marcha.
  let peso: ((dia: number) => number | null) | null = null;
  for (let i = 0; i < filas.length; i++) {
    const f = filas[i];
    const llave = normal(`${f.centro}${f.codigo}`);
    const z = zltic.get(f.fecha);
    if (z && f.transitosLlave === null && !conArchivo4.has(f.fecha)) f.transitosLlave = z.get(llave) ?? 0;
    if (!f.zexi.alm || f.deExcel) continue;
    if (z) { const alm = f.zexi.alm.slice(-2); f.transitos = alm === '01' || alm === '28' ? z.get(llave) ?? 0 : 0; }
    const t = tms.get(f.fecha);
    if (t) f.tms = filas[i + 1]?.zexi.alm.slice(-2) === '01' ? t.get(llave) ?? 0 : 0;
    if (f.deSap && esSabado(f.fecha)) { const domingo = tms.get(f.fecha + 1); if (domingo) f.tmsD1 = domingo.get(llave) ?? 0; }
    const w = frc.get(lunesDe(f.fecha));
    if (w) {
      let semana = semanas.get(f.fecha);
      if (semana === undefined) { semana = semanaDeDia(f.fecha); semanas.set(f.fecha, semana); }
      const nuevo = w.get(`${llave}${semana}`) ?? 0, antes = f.zexi.frcW ?? 0;
      if (antes > 0) f.frc = (f.frc * nuevo) / antes;
      else if (nuevo > 0) f.frc = nuevo * ((peso ??= pesosFrc(filas))(f.fecha) ?? 0);
      f.zexi.frcW = nuevo;
    }
  }
}

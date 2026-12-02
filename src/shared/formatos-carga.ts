// Formatos de Excel que alimentan Service level (Carga de datos). La página pide cada uno con su botón y, al subir un
// archivo, lo reconoce por sus hojas (y el de plantas también por el nombre) y dice qué información va a guardar.
// - «1.1. Datos ZEXI»: inventario (hoja ZEXI), hoja Tránsitos y TD Unidades (inventario-excel.ts).
// - «2.1. Plantas»: inventario de las plantas (su hoja ZEXI, sin regional) para la pestaña Plantas.
// - Los que el reporte «3.1. Inventario Regional Norte» buscaba con BUSCARV en otros archivos. Se lee lo mismo que
//   busca el Excel, con la misma regla (la primera fila que coincide; la que no está da 0 o queda vacía):
//   · «Capacidades País»: hoja Capacidades, CD (columna C) → Capacidad 2026 (columna F). Hoja Ocupación.
//   · «Inventario Fiscal – Regional Norte»: hoja Base, CD (columna D) → fecha del inventario (columna E). Hoja Ocupación.
//   · «Preventa Regional Norte»: hoja Preventa x Canal, CD (columna B) → preventa (columna D). Hoja Ocupación.
//   · «4. Tránsitos Regional Norte»: hoja Tránsitos, llave Ce.+Material (columna A) → Hl (columna B). Hoja Llave TSO.
//   Cada uno se guarda como una «foto» con el día desde el que vale: la app usa, para cada día, la foto más reciente
//   que no sea posterior a ese día.
// La lectura de los archivos está en formatos-lector.ts (solo la usa Carga de datos).
import { CDS_PLANTA } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';

/** Los datos que se guardan como foto (clave → valor) y lo que buscan en su archivo. */
export const COMPLEMENTOS = {
  capacidades: { archivo: 'Capacidades País', hoja: 'Capacidades', clave: 2, valor: 5, columnas: 'C (CD) y F (capacidad)', que: 'Capacidad de cada CD (hoja Ocupación)', unidad: 'hl' },
  inventario_fiscal: { archivo: 'Inventario Fiscal – Regional Norte', hoja: 'Base', clave: 3, valor: 4, columnas: 'D (CD) y E (fecha)', que: 'Fecha del último inventario de cada CD (hoja Ocupación)', unidad: 'fecha' },
  preventa_cd: { archivo: 'Preventa Regional Norte', hoja: 'Preventa x Canal', clave: 1, valor: 3, columnas: 'B (CD) y D (preventa)', que: 'Preventa de cada CD (hoja Ocupación)', unidad: 'hl' },
  transitos_llave: { archivo: '4. Tránsitos Regional Norte', hoja: 'Tránsitos', clave: 0, valor: 1, columnas: 'A (llave Ce.+Material) y B (Hl)', que: 'Tránsitos de cada llave (hoja Llave TSO)', unidad: 'hl' },
} as const;
export type TipoComplemento = keyof typeof COMPLEMENTOS;
export const TIPOS_COMPLEMENTO = Object.keys(COMPLEMENTOS) as TipoComplemento[];

/** Los formatos que pide Carga de datos, en su orden. */
export const FORMATOS = [
  { formato: 'zexi', archivo: '1.1. Datos ZEXI', que: 'Inventario de todas las pestañas, hoja Tránsitos y TD Unidades' },
  { formato: 'plantas', archivo: '2.1. Plantas', que: 'Inventario de las plantas (pestaña Plantas)' },
  { formato: 'transitos_llave', archivo: COMPLEMENTOS.transitos_llave.archivo, que: COMPLEMENTOS.transitos_llave.que },
  { formato: 'capacidades', archivo: COMPLEMENTOS.capacidades.archivo, que: COMPLEMENTOS.capacidades.que },
  { formato: 'inventario_fiscal', archivo: COMPLEMENTOS.inventario_fiscal.archivo, que: COMPLEMENTOS.inventario_fiscal.que },
  { formato: 'preventa_cd', archivo: COMPLEMENTOS.preventa_cd.archivo, que: COMPLEMENTOS.preventa_cd.que },
] as const;
export type FormatoPedido = (typeof FORMATOS)[number]['formato'];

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
  };
}

export const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();

/** Qué formato es, por las hojas que trae (y el de plantas también por el nombre del archivo). */
export function identificarFormato(hojas: ReadonlySet<string>, nombreArchivo: string): FormatoPedido | null {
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
  tipo: TipoComplemento; version: 1;
  /** Día desde el que vale la foto (uno por fila). */
  fecha: number[];
  clave: string[];
  valor: number[];
}
export const MAX_FILAS_COMPLEMENTO = 50_000;
export const ESQUEMA_COMPLEMENTO = { filas: ['fecha', 'clave', 'valor'] } as const;

export function columnasComplemento(tipo: TipoComplemento, dia: number, lectura: LecturaComplemento): ColumnasComplemento {
  return { tipo, version: 1, fecha: lectura.valores.map(() => dia), clave: lectura.valores.map(x => x.clave), valor: lectura.valores.map(x => x.valor) };
}

export function validarColumnasComplemento(tipo: TipoComplemento) {
  return (datos: unknown): string | null => {
    const d = datos as Partial<ColumnasComplemento> | null;
    if (!d || d.tipo !== tipo || d.version !== 1) return 'El tipo de archivo no coincide.';
    const n = d.fecha?.length ?? 0;
    if (n < 1 || n > MAX_FILAS_COMPLEMENTO) return 'Las columnas no son válidas.';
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

/** La foto que vale para un día: la más reciente que no es posterior a él. */
export function fotoDelDia<T extends { dia: number }>(fotos: readonly T[], dia: number): T | null {
  let r: T | null = null;
  for (const f of fotos) { if (f.dia <= dia) r = f; else break; }
  return r;
}

export type ComplementosGuardados = Partial<Record<TipoComplemento, ColumnasComplemento | null>>;

/**
 * Pone en las filas del inventario lo de los archivos que se guardan como foto, desde el día de cada foto: capacidad,
 * fecha del último inventario y preventa por CD, y tránsitos por llave (la llave que no está en la foto da 0, como el
 * SI.ERROR(BUSCARV(…);0) del Excel), salvo en los días que ya traen los del reporte 3.1. Los días sin foto se quedan con lo que traían. La capacidad de las plantas
 * (Barranquilla, Atlántico) no cambia: en el Excel la hoja Ocupación no las trae y su capacidad sale del ZEXI.
 */
export function aplicarComplementos(filas: FilaInventario[], guardados: ComplementosGuardados): FilaInventario[] {
  const fotos = Object.fromEntries(TIPOS_COMPLEMENTO.map(t => [t, fotosComplemento(guardados[t])])) as Record<TipoComplemento, ReturnType<typeof fotosComplemento>>;
  if (TIPOS_COMPLEMENTO.every(t => !fotos[t].length)) return filas;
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
  return filas;
}

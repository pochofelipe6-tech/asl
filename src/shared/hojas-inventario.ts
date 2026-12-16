// Definición de las hojas del Excel «Inventario Regional Norte» que se replican en el módulo de inventario: cada hoja
// tiene sus tablas dinámicas (campos de filas y columnas, valores con su función y formato, campos calculados,
// filtros fijos e ítems ocultos, diseño, colores y formato condicional) y sus segmentadores. Los datos son los del
// inventario guardado (src/shared/inventario.ts) y el cálculo es el de src/shared/pivote.ts.
import type { ConfigPivote, Dato, ValorPivote } from './pivote.ts';
import { CALCULADOS_EXCEL, ORDEN_EXCEL } from './hojas-inventario-definiciones.ts';

/** Campos calculados de la caché principal del Excel (se calculan con las sumas, como en la tabla dinámica). */
export const CALCULADOS: Readonly<Record<string, string>> = {
  'DC Piso': "IFERROR('PT Piso'/FRC,0)",
  '% Ocupación': "IFERROR(('Total HL'/Capacidad),0)",
  'FA%': 'Preventa/FRC',
  'Var Hl Vta vs FRC': 'Preventa-FRC',
  'DC Piso+Tran+TMS': "IFERROR((('PT Piso'+Tránsitos+TMS+'TMS D+1')-FRC)/FRC,0)",
  'Piso Hl': "'PT Piso'+Tránsitos",
  'DC Prev': "'PT Piso'/Preventa",
  '% Ejec FRC TMS': 'TMS/FRC',
  'OOR2': "IF('DC Piso'<'Safety Stock',0,IF('DC Piso'>'Stock Máx',2,1))",
  'TSO Hl': "'PT Piso'-FRC",
  'TSO %': "(FRC-'PT Piso')/FRC",
  'TSO': "'PT Piso'-FRC",
};

export interface Estilo { fondo?: string; texto?: string; negrita?: boolean }
/** Regla de formato condicional sobre una columna de valores (como las de la hoja). */
export type ReglaCondicional =
  | { tipo: 'comparar'; columna: string; operador: '<' | '<=' | '>' | '>=' | '=' | '<>'; con: string | number; estilo: Estilo; soloFilas?: boolean }
  | { tipo: 'semaforo'; columna: string; limites: readonly [number, number]; invertido?: boolean }
  /** Celdas de un campo de filas con ciertos ítems (p. ej. CD = Barranquilla en verde). */
  | { tipo: 'etiqueta'; campo: string; valores: readonly string[]; estilo: Estilo }
  /** Celdas en 0 o vacías (como la regla «= 0» del Excel, que también pinta las vacías). */
  | { tipo: 'cero'; columna: string; estilo: Estilo }
  | { tipo: 'escala'; columna: string; colores: readonly string[] };

export interface TablaHoja {
  /** Nombre de la tabla dinámica en el Excel (para ubicarla al comparar). */
  nombre: string;
  /** Texto encima de la tabla, si la hoja lo tiene. */
  titulo?: string;
  /** Rango de la tabla en la hoja (p. ej. A21:W93) y la hoja de origen, para comparar con lo que muestra el Excel. */
  rango: string;
  filas: readonly string[];
  /** Encabezados de las columnas de filas tal como se ven (si difieren del nombre del campo). */
  titulosFilas?: readonly string[];
  columna?: string;
  valores: readonly ValorPivote[];
  /** Solo estos ítems (filtros de la tabla y del Excel que no se cambian aquí). */
  filtrosFijos?: Readonly<Record<string, readonly Dato[]>>;
  ocultos?: Readonly<Record<string, readonly Dato[]>>;
  /** Orden de cada campo: 'asc', 'desc', una lista fija o «excel:campo#n» (una lista de ORDEN_EXCEL, el orden manual del Excel). */
  orden?: Readonly<Record<string, 'asc' | 'desc' | `excel:${string}` | readonly Dato[]>>;
  /** Orden de cada campo por un valor (p. ej. Material de mayor a menor DC Piso), en vez de por el ítem. */
  ordenPorValor?: Readonly<Record<string, { valor: string; sentido: 'asc' | 'desc' }>>;
  /** Filtros de valor del Excel, en su orden: Top N o comparación con un número. */
  filtrosValor?: readonly ({ campo: string; valor: string } & ({ top: number } | { operador: '<' | '<=' | '>' | '>='; umbral: number }))[];
  /** Columnas ocultas en la hoja (campo de filas o título del valor): se calculan pero no se muestran. */
  ocultas?: readonly string[];
  /** Rótulo de la fila de total (por defecto «Total general»; en varias hojas «Total Norte»). */
  totalTitulo?: string;
  /** Columnas de fórmula al lado de la tabla: capacidad y ocupación del CD; variación de PT Piso contra la fila de arriba. */
  extras?: readonly ExtraTabla[];
  diseno: 'tabular' | 'compacto' | 'esquema';
  repetirEtiquetas?: boolean;
  /** Subtotal «Total …» al final de cada grupo: en todos los campos (true) o solo en los de la lista (p. ej. CD). */
  subtotales: boolean | readonly string[];
  /** Columna «Total general» cuando hay campo de columnas (la hoja Nativa no la tiene). */
  totalColumnas?: boolean;
  totalGeneral: boolean;
  /** Cómo usa la fecha elegida: un día (filtro de página), las fechas elegidas como filas/columnas, o ninguna. */
  fecha: 'dia' | 'rango' | 'ninguna';
  estilos: { encabezado: Estilo; total?: Estilo; subtotal?: Estilo; filas?: Estilo };
  condicional?: readonly ReglaCondicional[];
  /** Ancho de cada columna (caracteres de Excel), en el orden: campos de filas y luego valores. */
  anchos?: readonly number[];
}
/**
 * Columna de fórmula al lado de una tabla dinámica (como en el Excel): capacidad y ocupación del CD, variación del PT
 * Piso, copia de otra columna, BUSCARV a otra tabla del libro por una etiqueta de la fila, tránsitos de la llave (del
 * archivo de tránsitos que trae el reporte), una cuenta con columnas de la misma fila o valores escritos a mano.
 * «col» es la letra de la columna en el Excel (para compararla).
 */
export type ExtraTabla =
  | 'capacidad' | 'ocupacion' | 'variacionPiso' | `copia:${string}`
  | ({
    titulo: string; col: string; formato?: string;
    /**
     * Filas de datos (desde la primera) que tienen la fórmula en la hoja, cuando no llega al final de la tabla (la tabla
     * creció y no se arrastró): las de más abajo quedan vacías, como en el Excel.
     */
    hasta?: number;
  } & (
    | { buscar: { hoja: string; tabla: string; valor: string; llave: string; clave: string } }
    | { transitos: string }
    | { formula: string }
    /** Una fórmula por fila (la de cada celda de la hoja; null = vacía), cuando no todas las filas tienen la misma. */
    | { formulas: readonly (string | null)[] }
    | { fijos: readonly (string | number | null)[] }));

/** Una tabla copiada tal como se ve en la hoja: los filtros de arriba (campo y valor), títulos y filas en texto. */
export interface TablaFija {
  nombre: string;
  /** El archivo del que sale (p. ej. «13. Datos ZEXI H2 2025.xlsx»). */
  origen: string;
  filtros: readonly (readonly string[])[];
  encabezados: readonly string[];
  filas: readonly (readonly string[])[];
  /** Columnas alineadas a la derecha (las de cifras). */
  derecha: readonly boolean[];
}
/**
 * Lo elegido al abrir la hoja: ítems fijos, las últimas N fechas, los últimos N meses o todas las fechas del último mes
 * con datos (así sigue al día con datos nuevos).
 */
export type InicialSegmentador = { items: readonly Dato[] } | { ultimas: number } | { ultimosMeses: number } | { mesActual: true };
/** Segmentador de la hoja: el campo, las tablas a las que está conectado (todas si no dice) y lo elegido al abrir. */
export interface SegmentadorHoja { campo: string; tablas?: readonly string[]; inicial?: InicialSegmentador }
export interface HojaInventario {
  nombre: string;
  /** Color de la pestaña en el Excel. */
  color?: string;
  descripcion: string;
  /**
   * Tablas que salen de otro archivo que el Excel no guarda (el Excel tampoco las puede actualizar): se muestran tal
   * como están en la hoja, con sus filtros, sin cambiar con los segmentadores.
   */
  fijas?: readonly TablaFija[];
  /** Varias tablas acomodadas en dos columnas parejas que se llenan de arriba abajo (sin huecos). */
  enColumnas?: boolean;
  /** De qué datos salen sus tablas: el inventario (por defecto) o el de las plantas (la hoja Plantas). */
  datos?: 'plantas';
  /** Segmentadores de la hoja (se muestran como filtros). */
  segmentadores: readonly SegmentadorHoja[];
  tablas: readonly TablaHoja[];
  /** Datos que la hoja usa y que la app no tiene. */
  faltan?: readonly string[];
}

/** La configuración de la tabla dinámica para calcularPivote, con los filtros del momento (fecha, segmentadores). */
export function configTabla(t: TablaHoja, filtros: Readonly<Record<string, readonly Dato[]>>): ConfigPivote {
  const todos: Record<string, readonly Dato[]> = { ...(t.filtrosFijos ?? {}) };
  for (const [campo, elegidos] of Object.entries(filtros)) {
    if (!elegidos.length) continue;
    const fijos = todos[campo];
    todos[campo] = fijos ? fijos.filter(x => elegidos.map(String).includes(String(x))) : elegidos;
  }
  const indice = (valor: string) => t.valores.findIndex(v => v.titulo.trim() === valor.trim() || v.campo === valor);
  const ordenValor = Object.fromEntries(Object.entries(t.ordenPorValor ?? {}).map(([campo, o]) => [campo, { indice: indice(o.valor), sentido: o.sentido }]).filter(([, o]) => (o as { indice: number }).indice >= 0));
  const filtrosValor = (t.filtrosValor ?? []).map(f => ({ ...f, indice: indice(f.valor) })).filter(f => f.indice >= 0);
  const orden: Record<string, 'asc' | 'desc' | readonly Dato[]> = {};
  for (const [campo, o] of Object.entries(t.orden ?? {})) orden[campo] = o === 'asc' || o === 'desc' || Array.isArray(o) ? o as 'asc' | 'desc' | readonly Dato[] : ORDEN_EXCEL[String(o).slice(6)] ?? 'asc';
  return { filas: t.filas, columna: t.columna, valores: t.valores, calculados: { ...CALCULADOS, ...CALCULADOS_EXCEL }, filtros: todos, ocultos: t.ocultos, orden, ordenValor, filtrosValor };
}

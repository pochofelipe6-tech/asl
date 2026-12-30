// La segunda tabla de la hoja Ocupación del Excel (PT Piso con las descargas). En el Excel se pega y se escribe a mano,
// y se queda igual de un día a otro hasta que alguien la cambia. Aquí también: cada día muestra la última tabla que
// trajo un Excel subido (la de ese día o la más reciente antes) y, encima, lo que se escribió en la app, que sigue
// valiendo los días siguientes hasta que se vuelva a escribir o llegue un Excel con una tabla más nueva.
// Lo escrito en la app se guarda en el servidor como una hoja manual (id «ocupacion:tabla2»), así lo ve todo el equipo.

export const ID_TABLA_PISO = 'ocupacion:tabla2';

/** Las casillas de la tabla que se pueden escribir. El Concepto es texto; las demás, cifras (Inventario: el día). */
export const CAMPOS_PISO = ['piso', 'calidad', 'concepto', 'descargaT1', 'hl', 'preventa', 'descargaT1D1', 'noShow', 'capacidad', 'noShowD1', 'inventario'] as const;
export type CampoPiso = (typeof CAMPOS_PISO)[number];
/** Un valor escrito: cifra (o texto en el Concepto); null es la casilla vaciada a propósito. */
export type ValorPiso = number | string | null;
/** Lo escrito en la app: por día (número de serie del Excel), CD y casilla. */
export interface CambiosPiso { dias: Record<string, Record<string, Partial<Record<CampoPiso, ValorPiso>>>> }

/** La tabla de un CD tal como la trae el Excel subido (FilaInventario['hojaPiso']). */
export interface TablaPisoExcel {
  piso: number | null; descargaT1: number | null; descargaT1D1: number | null; noShow: number | null; noShowD1: number | null; inventario: number | null; capacidad: number | null;
  calidad: number | null; hl: number | null; preventa: number | null; resaltada: boolean; concepto: string;
}

const MAX_CONCEPTO = 60;
const esCampo = (k: string): k is CampoPiso => (CAMPOS_PISO as readonly string[]).includes(k);
/** Un valor válido para esa casilla, o undefined si no sirve. */
function valorValido(campo: CampoPiso, v: unknown): ValorPiso | undefined {
  if (v === null) return null;
  if (campo === 'concepto') return typeof v === 'string' ? v.trim().slice(0, MAX_CONCEPTO) || null : undefined;
  if (typeof v !== 'number' || !Number.isFinite(v) || Math.abs(v) > 1e12) return undefined;
  return campo === 'inventario' ? (Number.isInteger(v) && v > 0 ? v : undefined) : v;
}

/** Lo guardado en el servidor, sin lo que no tenga la forma esperada. */
export function leerCambiosPiso(datos: unknown): CambiosPiso {
  const salida: CambiosPiso = { dias: {} };
  const dias = (datos as { dias?: unknown } | null)?.dias;
  if (!dias || typeof dias !== 'object') return salida;
  for (const [dia, porCd] of Object.entries(dias as Record<string, unknown>)) {
    if (!/^\d{5}$/.test(dia) || !porCd || typeof porCd !== 'object') continue;
    for (const [cd, campos] of Object.entries(porCd as Record<string, unknown>)) {
      if (!cd || cd.length > 80 || !campos || typeof campos !== 'object') continue;
      for (const [k, v] of Object.entries(campos as Record<string, unknown>)) {
        if (!esCampo(k)) continue;
        const valor = valorValido(k, v);
        if (valor !== undefined) ((salida.dias[dia] ??= {})[cd] ??= {})[k] = valor;
      }
    }
  }
  return salida;
}

/** Los cambios con esa casilla escrita ese día (sin tocar el original). */
export function conCambioPiso(c: CambiosPiso, dia: number, cd: string, campo: CampoPiso, valor: ValorPiso): CambiosPiso {
  const limpio = valorValido(campo, valor);
  if (limpio === undefined) return c;
  const dias = { ...c.dias, [dia]: { ...c.dias[dia], [cd]: { ...c.dias[dia]?.[cd], [campo]: limpio } } };
  return { dias };
}

/** Lo que muestra cada casilla: undefined si ni el Excel ni la app tienen nada (la página pone lo del día). */
export type ValoresPiso = { [K in CampoPiso]: (K extends 'concepto' ? string : number) | null | undefined };
export interface TablaPisoDelDia {
  valores: ValoresPiso;
  /** La fila va en amarillo claro (como la pinta a mano el Excel). */
  resaltada: boolean;
  /** Día de la tabla del Excel que se está mostrando (null si ningún Excel subido la trae hasta ese día). */
  diaExcel: number | null;
}

/**
 * La segunda tabla de un CD para ese día. «excel» son las tablas de ese CD que trajeron los Excel subidos, de la más
 * vieja a la más nueva. Cada casilla vale lo último que se escribió en la app hasta ese día, salvo que después llegara
 * una tabla del Excel; si los dos son del mismo día, manda lo escrito en la app.
 */
export function tablaPisoDelDia(dia: number, cd: string, excel: readonly { dia: number; tabla: TablaPisoExcel }[], cambios: CambiosPiso): TablaPisoDelDia {
  let base: { dia: number; tabla: TablaPisoExcel } | null = null;
  for (const t of excel) if (t.dia <= dia) base = t; else break;
  const escritos = Object.keys(cambios.dias).map(Number).filter(d => d <= dia && cambios.dias[d]?.[cd]).sort((a, b) => b - a);
  const valores = {} as Record<CampoPiso, ValorPiso | undefined>;
  for (const campo of CAMPOS_PISO) {
    const escrito = escritos.find(d => Object.hasOwn(cambios.dias[d][cd], campo));
    if (escrito !== undefined && (!base || escrito >= base.dia)) valores[campo] = cambios.dias[escrito][cd][campo] ?? null;
    else if (base) valores[campo] = campo === 'concepto' ? base.tabla.concepto || null : base.tabla[campo];
    else valores[campo] = undefined;
  }
  return { valores: valores as ValoresPiso, resaltada: base?.tabla.resaltada ?? false, diaExcel: base?.dia ?? null };
}

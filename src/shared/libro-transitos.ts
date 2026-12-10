// El libro «4. Tránsitos Regional Norte» en la app: de la plantilla (libro-excel.ts) y los registros de DATA salen los
// filtros de cada tabla dinámica (segmentaciones y filtros manuales) y las tablas recalculadas (libro-tablas.ts).
import { claveElemento } from './libro-excel.ts';
import type { FiltroLibro, HojaLibro, PlantillaLibro, TablaDinamica, ValorLibro } from './libro-excel.ts';
import { calcularTabla } from './libro-tablas.ts';
import type { FiltrosTabla, Registro, TablaCalculada } from './libro-tablas.ts';
import { MESES, fechaDeDia } from './t1.ts';

/** Los títulos de DATA como los nombra la tabla dinámica (las columnas repetidas llevan 2, 3…, como en su caché). */
export function titulosData(fila: readonly ValorLibro[]): string[] {
  const vistos = new Map<string, number>();
  return fila.map(x => {
    const t = String(x ?? '');
    const n = (vistos.get(t) ?? 0) + 1;
    vistos.set(t, n);
    return n === 1 ? t : `${t}${n}`;
  });
}

/** Los registros de la hoja DATA tal como está (fila 1 = títulos): para comparar con las tablas de la jefa. */
export function registrosDeHoja(h: HojaLibro): Registro[] {
  const titulos = h.filas.find(f => f[0] === 0);
  if (!titulos) return [];
  const t = titulosData(titulos[1]);
  return h.filas.filter(f => f[0] > 0 && f[1].some(v => v !== null && v !== '')).map(f => Object.fromEntries(t.map((k, i) => [k, f[1][i] ?? null])));
}

/** Lo elegido en cada filtro de segmentación (nombre del filtro → elementos elegidos); sin esto, lo del archivo. */
export type Elegidos = ReadonlyMap<string, ReadonlySet<string>>;
export const elegidosDelArchivo = (p: PlantillaLibro): Map<string, Set<string>> => new Map(p.filtros.map(f => [f.nombre, new Set(f.elementos.filter(e => e.elegido).map(e => e.nombre))]));

/** ¿El filtro deja todo? (todos sus elementos con datos elegidos, o ninguno elegido). */
function dejaTodo(f: FiltroLibro, elegidos: ReadonlySet<string>): boolean {
  if (!elegidos.size) return true;
  return f.elementos.every(e => elegidos.has(e.nombre) || !e.conDatos);
}

/**
 * Ventana de meses: los filtros de Mes y Año de la jefa son el mes del día y los anteriores que ella deja (en su archivo
 * del 10/12/2026, noviembre y diciembre de 2026). En la app se corren con el día elegido, como ella los corre a mano
 * cada mes: se guardan como «meses hacia atrás» desde el día del archivo.
 */
export function mesesAtras(meses: Iterable<string>, diaArchivo: number): number[] {
  const m0 = fechaDeDia(diaArchivo).getUTCMonth();
  const r = new Set<number>();
  for (const m of meses) { const i = MESES.indexOf(m.toLowerCase() as (typeof MESES)[number]); if (i >= 0) r.add((m0 - i + 12) % 12); }
  return [...r].sort((a, b) => a - b);
}
/** Año y mes (año × 12 + mes) que deja la ventana para el día. */
export function ventana(atras: readonly number[], dia: number): Set<number> {
  const f = fechaDeDia(dia);
  const base = f.getUTCFullYear() * 12 + f.getUTCMonth();
  return new Set(atras.map(k => base - k));
}

/** La ventana de meses de su archivo: los meses que deja su segmentación de Mes (o el filtro Mes de sus tablas). */
export function ventanaDelArchivo(p: PlantillaLibro, diaArchivo: number): number[] | null {
  const f = p.filtros.find(x => x.campo === 'Mes' && x.elementos.some(e => e.elegido) && !x.elementos.every(e => e.elegido || !e.conDatos));
  if (f) return mesesAtras(f.elementos.filter(e => e.elegido).map(e => e.nombre), diaArchivo);
  for (const h of p.hojas) for (const t of h.tablas) {
    const ocultos = t.ocultos['Mes'];
    if (ocultos?.length) return mesesAtras((t.elementos['Mes'] ?? []).filter(m => !ocultos.includes(m)), diaArchivo);
  }
  return null;
}

export interface EstadoLibro {
  /** Lo elegido en cada segmentación (por nombre del filtro). */
  elegidos: Elegidos;
  /** Meses hacia atrás de la ventana (null: los filtros de Mes y Año tal cual). */
  atras: readonly number[] | null;
  /** Día que se muestra. */
  dia: number;
}

/**
 * Los filtros de una tabla: sus segmentaciones conectadas y, con la ventana de meses, Mes y Año por año y mes del viaje
 * (en vez de por nombre). Devuelve también la definición que se usa (sin los ocultos de Mes y Año si va la ventana).
 */
export function filtrosDeTabla(p: PlantillaLibro, hoja: string, t: TablaDinamica, e: EstadoLibro): { tabla: TablaDinamica; filtros: FiltrosTabla } {
  const id = `${hoja}!${t.nombre}`;
  const conVentana = e.atras !== null;
  const esMes = (campo: string) => campo === 'Mes' || campo === 'Año';
  const incluir = new Map<string, Set<string>>();
  let filtraMes = Boolean(t.ocultos['Mes']?.length || t.ocultos['Año']?.length);
  for (const f of p.filtros) {
    if (!f.tablas.includes(id)) continue;
    const el = e.elegidos.get(f.nombre) ?? new Set<string>();
    if (dejaTodo(f, el)) continue;
    if (conVentana && esMes(f.campo)) { filtraMes = true; continue; }
    const previo = incluir.get(f.campo);
    incluir.set(f.campo, previo ? new Set([...previo].filter(x => el.has(x))) : new Set(el));
  }
  if (!conVentana) return { tabla: t, filtros: { incluir } };
  const tabla: TablaDinamica = { ...t, ocultos: Object.fromEntries(Object.entries(t.ocultos).filter(([k]) => !esMes(k))) };
  if (!filtraMes) return { tabla, filtros: { incluir } };
  const meses = ventana(e.atras!, e.dia);
  return {
    tabla,
    filtros: {
      incluir,
      pasa: r => { const d = r['Fecha']; if (typeof d !== 'number') return false; const f = fechaDeDia(d); return meses.has(f.getUTCFullYear() * 12 + f.getUTCMonth()); },
      textoPagina: new Map([['Mes', '(Varios elementos)'], ['Año', '(Varios elementos)']]),
    },
  };
}

/** Recalcula una tabla de una hoja con los registros y el estado. */
export function tablaDelLibro(p: PlantillaLibro, hoja: string, t: TablaDinamica, registros: readonly Registro[], e: EstadoLibro): TablaCalculada {
  const { tabla, filtros } = filtrosDeTabla(p, hoja, t, e);
  return calcularTabla(tabla, registros, filtros);
}

export { claveElemento };

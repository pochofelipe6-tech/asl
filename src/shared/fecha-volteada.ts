// Fechas con el día y el mes volteados en las tablas de la hoja Tránsitos del 1.1. Cuando la jefa pega una fecha que
// llega como texto («08/12/2026»), Excel la lee con el formato de Windows (mes/día/año) y la voltea: el 08/12/2026
// queda como 12 de agosto y la llave (llave & fecha) ya no la encuentra la hoja ZEXI. Pasó el 09/12/2026 con TMS DRY y
// TMS Plantas. Como esas tablas crecen en orden de fecha (se pega cada día debajo), una fecha volteada se nota: cae
// lejos de las anteriores y, volteada de nuevo, queda junto a ellas (en la última o después). Solo se corrige en ese
// caso (y si el día es 12 o menos, que es cuando Excel puede voltearla).
import { diaDeIso, isoDeDia } from './t1.ts';

/** El mismo día con el día y el mes cambiados (12/08/2026 → 08/12/2026), o null si no existe o no cambia. */
export function diaVolteado(dia: number): number | null {
  const [anio, mes, d] = isoDeDia(dia).split('-').map(Number);
  if (d > 12 || d === mes) return null;
  const iso = `${anio}-${String(d).padStart(2, '0')}-${String(mes).padStart(2, '0')}`;
  const r = diaDeIso(iso);
  return Number.isFinite(r) && isoDeDia(r) === iso ? r : null;
}

/** Cuántos días alrededor de la última fecha de la tabla se toman como «junto a ellas». */
const VENTANA = 7;
/** Días después de hoy que puede traer una tabla (el plan TMS de mañana o pasado mañana). */
const ADELANTE = 2;

/**
 * Corrector para la columna de fecha de una tabla que crece en orden: devuelve el día que va (el mismo o, si estaba
 * volteado, el corregido) y cuenta las correcciones. «hoy» (día de Excel; por defecto, el de hoy) acota: ninguna fecha
 * de verdad está más allá de pasado mañana. Una fecha se voltea si cae a más de una semana de la última de la tabla y,
 * volteada, queda entre el día anterior a esa última y una semana después (sin pasar de pasado mañana). Si la fecha
 * avanza (una tabla que se retoma tras una pausa), solo se voltea si cae en el futuro: un día retomado no lo está.
 */
export function correctorFechas(hoy: number = diaDeIso(new Date().toISOString().slice(0, 10))) {
  let ultima: number | null = null;
  let corregidas = 0;
  const tope = hoy + ADELANTE;
  return {
    dia(d: number): number {
      if (ultima !== null && Math.abs(d - ultima) > VENTANA && (d < ultima || d > tope)) {
        const v = diaVolteado(d);
        if (v !== null && v >= ultima - 1 && v <= ultima + VENTANA && v <= tope) { d = v; corregidas++; }
      }
      // Una fecha imposible (más allá de pasado mañana) no mueve la última.
      if (d <= tope && (ultima === null || d > ultima)) ultima = d;
      return d;
    },
    get corregidas() { return corregidas; },
  };
}

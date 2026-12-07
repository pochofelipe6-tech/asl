// El día que dice el nombre de un archivo que no trae fecha adentro, como los de SAP que manda la jefa: «ZEXI 04.xlsx»,
// «ZEXI 04 Plantas.xlsx», «Tran 04 Dic.XLS» o «Inventario SAP 03-12.xlsx». Sirve para proponer la fecha en la revisión
// (el usuario la puede cambiar). Si el nombre no dice un único día, null.
import { diaDeIso, isoDeDia } from './t1.ts';

const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

/** El día de Excel de una fecha, o null si no existe (31 de noviembre). */
function diaValido(anio: number, mes: number, dia: number): number | null {
  if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return null;
  const iso = `${anio}-${String(mes).padStart(2, '0')}-${String(dia).padStart(2, '0')}`;
  const d = diaDeIso(iso);
  return isoDeDia(d) === iso ? d : null;
}

/**
 * El día que dice el nombre (hoy: día de Excel), el más reciente que no pasa de mañana: «04» es el 4 de este mes (o del
 * anterior, si hoy aún no es 4); «04 Dic», el 4 de diciembre de este año (o del anterior). Sin la extensión ni la copia
 * del navegador «(1)». Con dos cifras sueltas o más (p. ej. «1-2»), o una fecha de hace más de dos meses, no adivina.
 */
export function diaDelNombre(nombre: string, hoy: number): number | null {
  // Sin la extensión, la copia del navegador ni el semestre o trimestre («H2», «Q4»).
  const base = nombre.replace(/\.[a-z0-9]{2,5}$/i, '').replace(/\s*\(\d+\)\s*$/, '').replace(/^\s*\d+(?:\.\d+)*\.\s*(?=\p{L})/u, ' ').toLowerCase().replace(/\b[hqs]\d\b/g, ' ');
  const [anioHoy, mesHoy] = isoDeDia(hoy).split('-').map(Number);
  const reciente = (d: number | null) => (d !== null && d <= hoy + 1 && d >= hoy - 62 ? d : null);
  // «04 Dic», «4 de diciembre».
  const conMes = [...base.matchAll(/(?<![\d.,])(\d{1,2})\s*(?:de\s+)?(ene|feb|mar|abr|may|jun|jul|ago|sep|set|oct|nov|dic)[a-z]*(?![a-z])/g)];
  if (conMes.length === 1) {
    const dia = Number(conMes[0][1]), mes = MESES.indexOf(conMes[0][2] === 'set' ? 'sep' : conMes[0][2]) + 1;
    const este = diaValido(anioHoy, mes, dia);
    return reciente(este !== null && este > hoy + 1 ? diaValido(anioHoy - 1, mes, dia) : este);
  }
  if (conMes.length > 1) return null;
  // «03-12», «03.12.2026», «3/12/26».
  const numerica = [...base.matchAll(/(?<![\d.,])(\d{1,2})[-./](\d{1,2})(?:[-./](\d{4}|\d{2}))?(?![\d.,])/g)];
  if (numerica.length === 1) {
    const [, d, m, a] = numerica[0];
    const anio = a ? (a.length === 2 ? 2000 + Number(a) : Number(a)) : anioHoy;
    const este = diaValido(anio, Number(m), Number(d));
    return reciente(!a && este !== null && este > hoy + 1 ? diaValido(anio - 1, Number(m), Number(d)) : este);
  }
  if (numerica.length > 1) return null;
  // «ZEXI 04»: una sola cifra suelta de uno o dos dígitos.
  const sueltas = [...base.matchAll(/(?<![\d.,])(\d{1,2})(?![\d.,])/g)];
  if (sueltas.length !== 1) return null;
  const dia = Number(sueltas[0][1]);
  const este = diaValido(anioHoy, mesHoy, dia);
  if (este !== null && este <= hoy + 1) return reciente(este);
  const [anioAntes, mesAntes] = mesHoy === 1 ? [anioHoy - 1, 12] : [anioHoy, mesHoy - 1];
  return reciente(diaValido(anioAntes, mesAntes, dia));
}

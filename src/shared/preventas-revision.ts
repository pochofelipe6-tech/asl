// Revisión de un corte de preventa antes de guardarlo. Avisa si el día que dice el nombre del archivo no es la fecha
// con la que se va a guardar, o si el archivo trae exactamente los datos de un corte ya guardado con otra fecha (un
// archivo viejo con fecha nueva: el 10/12/2026 el Excel viejo mostraba como 11/12 el corte del 10/12 de las 4 p. m.).
import type { FilaPreventa } from './preventas.ts';

/** El archivo con que quedó cada fecha (el último lote importado de ese día). */
export interface CortePreventa { fecha: number; archivo: string; creado_en: string }

/** Día que dice el nombre del archivo: «PREVENTA 11 DICIEMBRE.xlsx» → 11, «1PREVENTA 09.xlsx» → 9; null si no lo dice. */
export function diaDelNombre(archivo: string): number | null {
  const m = archivo.match(/preventa\s*[-_.]?\s*(\d{1,2})(?!\d)/i);
  const dia = m ? Number(m[1]) : NaN;
  return dia >= 1 && dia <= 31 ? dia : null;
}

/** Los datos de un corte sin la fecha (centro, material, canal, inventario y pedidos de cada fila), en orden fijo. */
export function huellaCorte(filas: readonly FilaPreventa[]): string {
  const cifra = (x: unknown) => { const n = Number(x ?? 0); return Number.isFinite(n) ? Math.round(n * 1000) / 1000 : 0; };
  return filas
    .map(f => [String(f[2] ?? '').trim(), String(f[3] ?? '').trim(), String(f[15] ?? '').trim(), ...[7, 8, 9, 10, 12, 13].map(i => cifra(f[i]))].join('|'))
    .sort()
    .join('\n');
}

const diaDe = (serial: number) => new Date((serial - 25569) * 86_400_000).getUTCDate();
const fechaTexto = (serial: number) => new Date((serial - 25569) * 86_400_000).toISOString().slice(0, 10).split('-').reverse().join('/');
const porFecha = (filas: readonly FilaPreventa[]) => {
  const grupos = new Map<number, FilaPreventa[]>();
  for (const f of filas) { const d = Number(f[0]); grupos.set(d, [...(grupos.get(d) ?? []), f]); }
  return grupos;
};

/** Avisos para el corte nuevo frente a lo guardado (vacío si todo está en orden). */
export function avisosCorte(archivo: string, nuevas: readonly FilaPreventa[], guardadas: readonly FilaPreventa[], cortes: readonly CortePreventa[] = []): string[] {
  const avisos: string[] = [];
  const nuevasPorFecha = porFecha(nuevas);
  const dia = diaDelNombre(archivo);
  const fechas = [...nuevasPorFecha.keys()].filter(Number.isFinite);
  if (dia !== null && fechas.length === 1 && diaDe(fechas[0]) !== dia) {
    avisos.push(`El nombre del archivo dice el día ${String(dia).padStart(2, '0')}, pero se va a guardar con fecha ${fechaTexto(fechas[0])}.`);
  }
  const guardadasPorFecha = porFecha(guardadas);
  for (const [fecha, filas] of nuevasPorFecha) {
    const huella = huellaCorte(filas);
    for (const [otra, previas] of guardadasPorFecha) {
      if (otra === fecha || previas.length !== filas.length || huellaCorte(previas) !== huella) continue;
      const origen = cortes.find(c => c.fecha === otra)?.archivo;
      avisos.push(`Este archivo trae exactamente los mismos datos que el corte ya guardado del ${fechaTexto(otra)}${origen ? ` («${origen}»)` : ''}. Si es la preventa del ${fechaTexto(fecha)}, descarga el archivo nuevo.`);
    }
  }
  return avisos;
}

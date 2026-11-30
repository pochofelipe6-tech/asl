// Lee ATCT.xlsx o ESPERA.xlsx en segundo plano (unas 100.000 filas), lo pasa a columnas y lo comprime con gzip
// para subirlo. Detecta el tipo por el encabezado de la hoja (normalmente "Export").
import * as XLSX from 'xlsx';
import { diasReporteEspera, leerAtct, leerEspera, mesDe, tipoDeEncabezado } from '../shared/t1';
import type { ColumnasAtct, ColumnasEspera, ColumnasT1, Lectura } from '../shared/t1';

export interface RespuestaWorkerT1 {
  error?: string;
  tipo?: 'atct' | 'espera';
  filas?: number; omitidas?: { fila: number; motivo: string }[]; desde?: number | null; hasta?: number | null;
  /** Lo que trae el archivo por mes (aaaa-mm): filas, días con datos y primer y último día. */
  meses?: { mes: string; filas: number; dias: number; desde: number; hasta: number }[];
  gzip?: ArrayBuffer;
}

async function comprimir(texto: string): Promise<ArrayBuffer> {
  const flujo = new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'));
  return new Response(flujo).arrayBuffer();
}

self.onmessage = async (evento: MessageEvent<{ file: File }>) => {
  try {
    const libro = XLSX.read(await evento.data.file.arrayBuffer(), { dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellText: false });
    for (const nombre of libro.SheetNames) {
      const filas = XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[nombre], { header: 1, raw: true, defval: null });
      const tipo = tipoDeEncabezado(filas[0] ?? []);
      if (!tipo) continue;
      const lectura: Lectura<ColumnasT1> = tipo === 'atct' ? leerAtct(filas) : leerEspera(filas);
      const gzip = await comprimir(JSON.stringify(lectura.columnas));
      // Días de cada fila (como los cuenta el servidor al guardar) para mostrar lo que se va a reemplazar por mes.
      // En ESPERA es el día de la Hora programada; el rango que se muestra sale de los mismos días.
      const dias = tipo === 'atct' ? (lectura.columnas as ColumnasAtct).fecha : diasReporteEspera(lectura.columnas as ColumnasEspera);
      if (tipo === 'espera') lectura.desde = lectura.hasta = null;
      if (tipo === 'espera') for (const d of dias) { if (lectura.desde === null || d < lectura.desde) lectura.desde = d; if (lectura.hasta === null || d > lectura.hasta) lectura.hasta = d; }
      const porMes = new Map<string, { mes: string; filas: number; dias: Set<number>; desde: number; hasta: number }>();
      for (const d of dias) {
        const mes = mesDe(d);
        let m = porMes.get(mes);
        if (!m) { m = { mes, filas: 0, dias: new Set(), desde: d, hasta: d }; porMes.set(mes, m); }
        m.filas++; m.dias.add(d); m.desde = Math.min(m.desde, d); m.hasta = Math.max(m.hasta, d);
      }
      const meses = [...porMes.values()].sort((a, b) => a.mes.localeCompare(b.mes)).map(m => ({ mes: m.mes, filas: m.filas, dias: m.dias.size, desde: m.desde, hasta: m.hasta }));
      const respuesta: RespuestaWorkerT1 = { tipo, filas: lectura.filas, omitidas: lectura.omitidas.slice(0, 50), desde: lectura.desde, hasta: lectura.hasta, meses, gzip };
      (self as unknown as Worker).postMessage(respuesta, [gzip]);
      return;
    }
    throw new Error('No encontré una hoja con las columnas de ATCT (Fecha, Registro, Placa, Ubicación, Zona…) ni de ESPERA (Placa, Hora programada, Enturnamiento…).');
  } catch (error) {
    (self as unknown as Worker).postMessage({ error: (error as Error).message } satisfies RespuestaWorkerT1);
  }
};

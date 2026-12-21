// Lee ATCT.xlsx o ESPERA.xlsx en segundo plano (unas 100.000 filas), lo pasa a columnas y lo comprime con gzip
// para subirlo. Detecta el tipo por el encabezado de la hoja (normalmente "Export"). Solo pasa lo de los CD de la app:
// lo de los demás CD se excluye aquí, antes de comprimir, y se informa para mostrarlo en la ventana de subida.
import * as XLSX from 'xlsx';
import { CDS_APP, diasReporte, leerAtct, leerEspera, mesDe, soloCdsApp, tipoDeEncabezado } from '../shared/t1';
import type { ColumnasT1, Lectura, ResumenCd, UbicacionExcluida } from '../shared/t1';

export interface RespuestaWorkerT1 {
  error?: string;
  tipo?: 'atct' | 'espera';
  filas?: number; omitidas?: { fila: number; motivo: string }[]; desde?: number | null; hasta?: number | null;
  /** Lo que trae el archivo por mes (aaaa-mm): filas, días con datos y primer y último día. */
  meses?: { mes: string; filas: number; dias: number; desde: number; hasta: number }[];
  /** Lo que se guarda de cada CD de la app y las ubicaciones de otros CD, que no se guardan. */
  cds?: ResumenCd[]; excluidas?: UbicacionExcluida[];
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
      const { columnas, cds, excluidas } = soloCdsApp(lectura.columnas);
      if (!cds.length) {
        const nombres = excluidas.map(x => x.ubicacion);
        throw new Error(`no trae información de los ${CDS_APP.length} CD que maneja la app. Trae ${nombres.slice(0, 8).join(', ')}${nombres.length > 8 ? ` y ${nombres.length - 8} más` : ''}, que quedan excluidos.`);
      }
      const gzip = await comprimir(JSON.stringify(columnas));
      // Días de cada fila (como los cuenta el servidor al guardar) para mostrar lo que se va a reemplazar por mes.
      // En ESPERA es el día de la Hora programada; el rango que se muestra sale de los mismos días.
      const dias = diasReporte(columnas);
      let desde = Infinity, hasta = -Infinity;
      for (const d of dias) { if (d < desde) desde = d; if (d > hasta) hasta = d; }
      const porMes = new Map<string, { mes: string; filas: number; dias: Set<number>; desde: number; hasta: number }>();
      for (const d of dias) {
        const mes = mesDe(d);
        let m = porMes.get(mes);
        if (!m) { m = { mes, filas: 0, dias: new Set(), desde: d, hasta: d }; porMes.set(mes, m); }
        m.filas++; m.dias.add(d); m.desde = Math.min(m.desde, d); m.hasta = Math.max(m.hasta, d);
      }
      const meses = [...porMes.values()].sort((a, b) => a.mes.localeCompare(b.mes)).map(m => ({ mes: m.mes, filas: m.filas, dias: m.dias.size, desde: m.desde, hasta: m.hasta }));
      const respuesta: RespuestaWorkerT1 = { tipo, filas: dias.length, omitidas: lectura.omitidas.slice(0, 50), desde, hasta, meses, cds, excluidas, gzip };
      (self as unknown as Worker).postMessage(respuesta, [gzip]);
      return;
    }
    throw new Error('No encontré una hoja con las columnas de ATCT (Fecha, Registro, Placa, Ubicación, Zona…) ni de ESPERA (Placa, Hora programada, Enturnamiento…).');
  } catch (error) {
    (self as unknown as Worker).postMessage({ error: (error as Error).message } satisfies RespuestaWorkerT1);
  }
};

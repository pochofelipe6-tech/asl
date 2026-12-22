// Lee ATCT.xlsx o ESPERA.xlsx en segundo plano (unas 100.000 filas), lo pasa a columnas y lo comprime con gzip
// para subirlo. Detecta el tipo por el encabezado de la hoja (normalmente "Export"). Solo pasa lo de los CD de la app:
// lo de los demás CD se excluye aquí, antes de comprimir, y se informa para mostrarlo en la ventana de subida.
import * as XLSX from 'xlsx';
import { CDS_APP, diasReporte, leerAtct, leerEspera, mesDe, soloCdsApp, tipoDeEncabezado } from '../shared/t1';
import type { ColumnasT1, Lectura, ResumenCd, UbicacionExcluida } from '../shared/t1';
import { mensajeSheetJs } from '../shared/hoja-sheetjs';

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

/**
 * Qué es el archivo por sus primeros bytes: ZIP (.xlsx, .xlsm, .xlsb), .xls binario (Excel 97-2003 o anterior),
 * XML 2003 o texto (tabla HTML o texto con tabulaciones guardados con extensión de Excel).
 */
function formatoDe(datos: ArrayBuffer): 'zip' | 'xls' | 'xml' | 'texto' {
  const b = new Uint8Array(datos.slice(0, 2048));
  if (b[0] === 0x50 && b[1] === 0x4b) return 'zip';
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return 'xls';
  if (b[0] === 0x09 && b[1] <= 0x08) return 'xls'; // BIFF sin contenedor (Excel 5.0 o anterior)
  return new TextDecoder().decode(b).includes('urn:schemas-microsoft-com:office:spreadsheet') ? 'xml' : 'texto';
}

self.onmessage = async (evento: MessageEvent<{ file: File }>) => {
  try {
    const datos = await evento.data.file.arrayBuffer();
    const formato = formatoDe(datos);
    // ATCT y ESPERA salen del Power BI como libros de Excel. Un .xls que en realidad es texto (tabla HTML o texto con
    // tabulaciones) se lee con las fechas corridas (un día antes, o día y mes cruzados) o no se lee: mejor no subirlo.
    if (formato === 'texto') throw new Error('no es un libro de Excel sino texto guardado como Excel. Ábrelo en Excel, guárdalo como «Libro de Excel (.xlsx)» y súbelo de nuevo.');
    const libro = XLSX.read(datos, { dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellText: false });
    for (const nombre of libro.SheetNames) {
      const hoja = libro.Sheets[nombre];
      const filas = XLSX.utils.sheet_to_json<unknown[]>(hoja, { header: 1, raw: true, defval: null });
      const tipo = tipoDeEncabezado(filas[0] ?? []);
      if (!tipo) continue;
      // Excel 97-2003 guarda hasta 65.536 filas: un .xls que llega a la última es un reporte cortado, y como cada
      // reporte reemplaza su mes completo, dejaría meses a medias.
      if (formato === 'xls' && XLSX.utils.decode_range(hoja['!ref'] ?? 'A1').e.r >= 65_535) {
        throw new Error('llega al límite de 65.536 filas del formato .xls (Excel 97-2003), así que el reporte quedó cortado. Sube el reporte original en .xlsx, .xlsm o .xlsb.');
      }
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
    (self as unknown as Worker).postMessage({ error: mensajeSheetJs(error) } satisfies RespuestaWorkerT1);
  }
};

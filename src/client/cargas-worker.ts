// Lee Data WIP.xlsx, Data FMS.xlsx, el Excel de bajas o el Z45 de estibas de SAP en segundo plano, lo pasa a columnas y lo comprime con gzip para subirlo.
// Detecta el tipo por el encabezado de cada hoja (normalmente "Hoja1" en WIP y "Data FMS" en FMS).
// Se le envía { file, tipo } y responde solo si el archivo es del tipo pedido.
// WIP no se comprime aquí: se devuelve lo leído de cada hoja (con fechas o el WIP nacional por centro) para revisarlo en
// pantalla y confirmar la fecha antes de guardarlo (wip.ts).
import * as XLSX from 'xlsx';
import { mensajeSheetJs } from '../shared/hoja-sheetjs';
import { esEncabezadoWip, esEncabezadoWipCentro, leerWip, leerWipCentro, COLUMNAS_WIP, COLUMNAS_WIP_CENTRO } from '../shared/wip';
import type { ColumnasWip, LecturaWipCentro } from '../shared/wip';
import { esEncabezadoFms, leerFms, COLUMNAS_FMS } from '../shared/ofe';
import { esEncabezadoBajas, leerBajas } from '../shared/bajas';
import { COLUMNAS_ESTIBAS, esEncabezadoEstibas, leerEstibas } from '../shared/estibas';
import { esEncabezadoCertificadas, leerCertificadas } from '../shared/certificadas';

export type TipoCargaComando = 'wip' | 'fms' | 'bajas' | 'estibas' | 'certificadas';
export interface PedidoWorkerCargas { file: File; tipo: TipoCargaComando }
/** Una hoja de WIP leída: con fechas (Data WIP) o por centro (WIP nacional de un día, sin fecha). */
export type HojaWip =
  | { formato: 'fechas'; hoja: string; columnas: ColumnasWip; omitidas: { fila: number; motivo: string }[] }
  | { formato: 'centro'; hoja: string; centro: LecturaWipCentro };
export interface RespuestaWorkerCargas {
  error?: string;
  tipo?: TipoCargaComando;
  filas?: number; omitidas?: { fila: number; motivo: string }[]; desde?: number | null; hasta?: number | null;
  gzip?: ArrayBuffer;
  /** Solo WIP: cada hoja con datos de WIP, sin comprimir. */
  wip?: HojaWip[];
}

/** Hojas de WIP del libro, en su orden. Si ninguna sirve, explica por qué (la primera falla encontrada). */
function leerHojasWip(libro: XLSX.WorkBook): HojaWip[] {
  const hojas: HojaWip[] = [];
  let falla = '';
  for (const hoja of libro.SheetNames) {
    const filas = XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[hoja], { header: 1, raw: true, defval: null });
    try {
      if (esEncabezadoWip(filas[0] ?? [])) { const l = leerWip(filas); hojas.push({ formato: 'fechas', hoja, columnas: l.columnas, omitidas: l.omitidas.slice(0, 50) }); }
      else if (filas.slice(0, 10).some(f => esEncabezadoWipCentro(f ?? []))) hojas.push({ formato: 'centro', hoja, centro: leerWipCentro(filas) });
    } catch (error) { falla ||= `Hoja «${hoja}»: ${(error as Error).message}`; }
  }
  if (!hojas.length) throw new Error(falla || `No encontré una hoja de WIP. Sirve Data WIP (${COLUMNAS_WIP.join(', ')}) o el WIP por centro (${COLUMNAS_WIP_CENTRO.join(', ')}).`);
  return hojas;
}

const LECTORES = {
  wip: { es: (f: readonly unknown[]) => esEncabezadoWip(f) || esEncabezadoWipCentro(f), leer: leerWip, nombre: 'Data WIP', columnas: COLUMNAS_WIP },
  fms: { es: esEncabezadoFms, leer: leerFms, nombre: 'Data FMS', columnas: COLUMNAS_FMS },
  bajas: { es: esEncabezadoBajas, leer: leerBajas, nombre: 'el Excel de bajas', columnas: ['Ce.', 'Nombre 1', 'CMv', 'Material', 'Texto breve de material', 'Fe.contab.', 'Cantidad', 'Importe ML'] },
  estibas: { es: esEncabezadoEstibas, leer: leerEstibas, nombre: 'el Z45 de facturación de estibas', columnas: COLUMNAS_ESTIBAS },
  certificadas: { es: esEncabezadoCertificadas, leer: leerCertificadas, nombre: 'el Excel de respuestas del Forms de estibas certificadas', columnas: ['el CD', 'el destino (planta)', 'una fecha', 'la cantidad de estibas'] },
} as const;

/**
 * Si el archivo es texto (tabla HTML, texto de SAP o .csv) y no un libro de Excel: ni ZIP (.xlsx, .xlsm, .xlsb), ni .xls
 * binario, ni XML 2003. Como en src/client/t1-worker.ts.
 */
function esTexto(b: Uint8Array): boolean {
  if (b[0] === 0x50 && b[1] === 0x4b) return false;
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return false;
  if (b[0] === 0x09 && b[1] <= 0x08) return false; // BIFF sin contenedor (Excel 5.0 o anterior)
  return !new TextDecoder().decode(b.subarray(0, 2048)).includes('urn:schemas-microsoft-com:office:spreadsheet');
}

async function comprimir(texto: string): Promise<ArrayBuffer> {
  const flujo = new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'));
  return new Response(flujo).arrayBuffer();
}

self.onmessage = async (evento: MessageEvent<PedidoWorkerCargas>) => {
  const { file, tipo } = evento.data;
  try {
    const lector = LECTORES[tipo];
    if (!lector) throw new Error('Tipo de archivo desconocido.');
    const bytes = new Uint8Array(await file.arrayBuffer());
    // raw: en los archivos de texto (.xls que son HTML o texto de SAP, .csv) cada celda llega como texto y la interpreta el
    // lector del módulo; SheetJS adivina mal (voltea día y mes, corre las fechas un día, lee «0,79» como 79). En .xlsx,
    // .xlsm, .xlsb y .xls binario no cambia nada. WIP queda como estaba.
    const opciones: XLSX.ParsingOptions = { dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellText: false, raw: tipo !== 'wip' };
    // Texto Unicode con BOM (así guarda SAP sus .XLS): el SheetJS del navegador no trae tablas de códigos y falla con
    // «Cannot read properties of undefined (reading 'utils')»; se le pasa ya convertido en texto.
    const libro = bytes[0] === 0xff && bytes[1] === 0xfe
      ? XLSX.read(new TextDecoder('utf-16le').decode(bytes.subarray(2)), { ...opciones, type: 'string' })
      : XLSX.read(bytes, opciones);
    // ¿El archivo es de otro tipo? (para decir "Ese archivo es Data FMS; aquí va Data WIP").
    const otroTipo = () => (Object.keys(LECTORES) as TipoCargaComando[]).find(t => t !== tipo && libro.SheetNames.some(n => LECTORES[t].es(XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[n], { header: 1, raw: true, defval: null, range: 0 })[0] ?? [])));
    if (tipo === 'wip') {
      let hojas: HojaWip[];
      try { hojas = leerHojasWip(libro); } catch (error) {
        const otro = otroTipo();
        throw otro ? new Error(`Ese archivo es ${LECTORES[otro].nombre}; aquí va ${lector.nombre}.`) : error;
      }
      // En un texto, SheetJS adivina las fechas de Data WIP (y las corre un día): mejor pedir el libro de Excel que guardarlas
      // mal. El WIP por centro no trae fechas y sí se lee bien así.
      if (esTexto(bytes) && hojas.some(h => h.formato === 'fechas')) {
        throw new Error('Este archivo de WIP es un texto guardado como .xls, no un libro de Excel, y sus fechas no se pueden leer con seguridad. Ábrelo en Excel, guárdalo como «Libro de Excel» (.xlsx) y súbelo de nuevo.');
      }
      (self as unknown as Worker).postMessage({ tipo, wip: hojas } satisfies RespuestaWorkerCargas);
      return;
    }
    // Primero, como siempre, la hoja con el encabezado en la fila 1. Solo si ninguna lo tiene ahí se busca en las primeras
    // 20 filas: los .XLS de texto de SAP traen antes unas líneas de título (mandante, usuario, fecha). Así una hoja de
    // resumen con el encabezado más abajo no le gana a la hoja de datos.
    const leidas = new Map<string, unknown[][]>();
    const filasDe = (nombre: string) => { let t = leidas.get(nombre); if (!t) { t = XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[nombre], { header: 1, raw: true, defval: null }); leidas.set(nombre, t); } return t; };
    for (const buscar of [false, true]) for (const nombre of libro.SheetNames) {
      const todas = filasDe(nombre);
      const inicio = buscar ? todas.slice(0, 20).findIndex(f => lector.es(f ?? [])) : lector.es(todas[0] ?? []) ? 0 : -1;
      if (inicio < 0) continue;
      const filas = inicio ? todas.slice(inicio) : todas;
      const lectura = lector.leer(filas);
      const gzip = await comprimir(JSON.stringify(lectura.columnas));
      const respuesta: RespuestaWorkerCargas = { tipo, filas: lectura.filas, omitidas: lectura.omitidas.slice(0, 50).map(o => ({ ...o, fila: o.fila + inicio })), desde: lectura.desde, hasta: lectura.hasta, gzip };
      (self as unknown as Worker).postMessage(respuesta, [gzip]);
      return;
    }
    const otro = otroTipo();
    throw new Error(otro
      ? `Ese archivo es ${LECTORES[otro].nombre}; aquí va ${lector.nombre}.`
      : `No encontré una hoja con las columnas de ${lector.nombre}: ${lector.columnas.join(', ')}.`);
  } catch (error) {
    // SheetJS responde en inglés: los casos comunes (contraseña, descarga cortada), en palabras de la página.
    (self as unknown as Worker).postMessage({ error: mensajeSheetJs(error) } satisfies RespuestaWorkerCargas);
  }
};

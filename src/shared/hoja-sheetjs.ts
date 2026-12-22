// Libros de Excel que no son .xlsx/.xlsm: el .xls de Excel 97-2003 (o la tabla HTML o XML que SAP guarda como .xls) y
// el binario .xlsb. No traen xl/workbook.xml, así que los lectores que abren el ZIP (zip.ts, hoja-xml.ts) no los
// entienden: se abren con SheetJS, solo valores (de las fórmulas, el último resultado guardado) y fila por fila, para
// los mismos lectores (IF y Forecast). Sirve en el navegador y en Node.
import * as XLSX from 'xlsx';
import type { ValorCelda } from './hoja-xml.ts';
import type { EntradaZip } from './zip.ts';

/**
 * Lo más pesado que se abre con SheetJS (que abre de una vez, en la página): el tamaño del .xls (o del texto que SAP guarda
 * como .xls) o lo que pesan, ya descomprimidas, las hojas de un .xlsb. Más que esto congela la página o la tumba; el
 * .xlsx se lee por partes y no tiene este límite.
 */
export const MAX_SHEETJS = 15 * 1024 * 1024;
/**
 * Si el archivo es texto (tabla HTML, texto de SAP o .csv) y no un libro de Excel: ni ZIP (.xlsx, .xlsm, .xlsb), ni .xls
 * binario, ni XML 2003. Como en src/client/t1-worker.ts.
 */
export function esTextoNoLibro(b: Uint8Array): boolean {
  if (b[0] === 0x50 && b[1] === 0x4b) return false;
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return false;
  if (b[0] === 0x09 && b[1] <= 0x08) return false;
  return !new TextDecoder().decode(b.subarray(0, 2048)).includes('urn:schemas-microsoft-com:office:spreadsheet');
}

/** Lo que pesa abrir el archivo con SheetJS: en un .xlsb, sus hojas descomprimidas; si no es ZIP, el archivo. */
export function pesoSheetJs(archivo: { size: number }, partes: ReadonlyMap<string, EntradaZip> | null | undefined): number {
  const hojas = [...(partes?.values() ?? [])].filter(e => /^xl\/worksheets\/[^/]+\.bin$/i.test(e.nombre));
  return hojas.length ? hojas.reduce((s, e) => s + e.tamano, 0) : archivo.size;
}
export const DEMASIADO_PESADO = 'es muy pesado para abrirlo como .xls o .xlsb en la página. Guárdalo como «Libro de Excel» (.xlsx), que se lee por partes, y súbelo de nuevo.';

/**
 * El error de SheetJS (en inglés) en palabras de la página: contraseña, o un archivo incompleto o dañado (una descarga
 * cortada). Los mensajes de la app (en español) pasan tal cual.
 */
export function mensajeSheetJs(error: unknown): string {
  const m = error instanceof Error ? error.message : String(error);
  if (/password-protected|ZIP encryption|is encrypted|EncryptionInfo/i.test(m)) return 'El archivo tiene contraseña: ábrelo en Excel, quítasela, guárdalo y súbelo de nuevo.';
  if (/compressed size|Corrupted zip|End of data|Invalid HTML|Unsupported ZIP|Header Signature|CFB|Cannot (?:set|read) properties of undefined|Unexpected end|out of range|Invalid (?:Workbook|file)/i.test(m)) {
    return 'El Excel está incompleto o dañado (¿la descarga se cortó?). Bájalo otra vez y súbelo.';
  }
  return m;
}

/**
 * El libro con SheetJS. Con «hojas», solo esas (en .xlsb; un .xls se lee entero). Con textos, lo que llega como texto
 * (la tabla HTML que SAP guarda como .xls) queda como texto: «1.440» o «05/01/2027» no se adivinan como número ni como
 * fecha en inglés; sirve si el lector ya entiende números y fechas escritos (el IF). En .xls, .xlsb y XML no cambia nada.
 */
export function libroSheetJs(datos: Uint8Array, hojas?: string[], textos = false): XLSX.WorkBook {
  return XLSX.read(datos, {
    type: 'array', dense: true, raw: textos, cellFormula: false, cellHTML: false, cellText: false, cellStyles: false, cellNF: false,
    ...(hojas ? { sheets: hojas } : {}),
  });
}

/**
 * Un .xls (Excel 97-2003) guarda hasta 65.536 filas por hoja: si la última trae datos, Excel cortó la hoja al guardar
 * (el FRC Día del forecast tiene cientos de miles de filas).
 */
export function cortadaPorXls(datos: Uint8Array, hoja: XLSX.WorkSheet | undefined): boolean {
  if (!hoja || !(datos[0] === 0xd0 && datos[1] === 0xcf && datos[2] === 0x11 && datos[3] === 0xe0)) return false;
  return XLSX.utils.sheet_to_json(hoja, { header: 1, blankrows: false, range: { s: { r: 65_535, c: 0 }, e: { r: 65_535, c: 39 } } }).length > 0;
}

/**
 * Recorre las filas con datos de una hoja, desde la columna A y hasta «columnas» columnas (como LectorHoja), de a
 * bloques para no armar la hoja entera otra vez en memoria. alFila devuelve false para dejar de leer. El rango de la
 * hoja puede ser enorme (A1:XFC100000 en el .xlsm de Apartadó): por eso se corta en «columnas».
 */
export function filasSheetJs(hoja: XLSX.WorkSheet | undefined, columnas: number, alFila: (fila: number, v: readonly ValorCelda[]) => boolean | void): void {
  if (!hoja?.['!ref']) return;
  const r = XLSX.utils.decode_range(hoja['!ref']);
  const ultima = Math.min(r.e.c, columnas - 1);
  let n = 0;
  for (let desde = r.s.r; desde <= r.e.r; desde += 20_000) {
    const filas = XLSX.utils.sheet_to_json<ValorCelda[]>(hoja, {
      header: 1, raw: true, defval: null, blankrows: false,
      range: { s: { r: desde, c: 0 }, e: { r: Math.min(r.e.r, desde + 19_999), c: ultima } },
    });
    for (const v of filas) if (alFila(++n, v) === false) return;
  }
}

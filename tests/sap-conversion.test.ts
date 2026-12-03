import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { separadorDecimal } from '../src/shared/formato-sap.ts';
import type { FilaSap } from '../src/shared/formato-sap.ts';

// Archivos como los que baja la jefa de SAP (KOPPS y Bavaria): con el encabezado del reporte, títulos de SAP, números
// como texto con coma o punto decimal, ceros a la izquierda, totales y líneas. Deben quedar como la hoja ZEXI (A a J).
const ESPERADO: Omit<FilaSap, 'fecha'>[] = [
  { material: '1428', descripcion: 'Poker Lta 330cc X 6', centro: 'AG01', alm: 'AG01', libre: 212, inControl: 0, bloqueado1: 0, total: 212, um: 'UN' },
  { material: '2174', descripcion: 'Aguila Lta 330cc X 6', centro: 'AG01', alm: 'AG01', libre: 19656, inControl: 0, bloqueado1: 504, total: 20160, um: 'UN' },
  { material: '7584', descripcion: 'Aguila Lig Lta 269cc X 6.', centro: 'AG01', alm: 'AG01', libre: 1568640, inControl: 0, bloqueado1: 0, total: 1568640, um: 'UN' },
];
const sinFecha = (f: FilaSap) => { const { fecha: _, ...resto } = f; return resto; };
async function leer(datos: Uint8Array | string, nombre: string) {
  const l = await leerFormatoCarga(new Blob([datos]), nombre, undefined, { pedido: 'sap' });
  assert.equal(l.formato, 'sap');
  if (l.formato !== 'sap') throw new Error('no es SAP');
  return l.sap;
}

test('.XLS de texto de SAP (UTF-16, tabulaciones): encabezado, miles con punto, decimales con coma, ceros y totales', async () => {
  const lineas = [
    'Stock de almacén: lista\t\t\t\t\t\t\t',
    'Fecha: 04.12.2026\t\t\t\t\t\t\t',
    '',
    'Material\tTexto breve de material\tCe.\tAlm.\tLibre utilización\tEn control calidad\tBloqueado\tUMB',
    '000000000000001428\tPoker Lta 330cc X 6\tAG01\tAG01\t212,000\t0,000\t0,000\tUN',
    '000000000000002174\tAguila Lta 330cc X 6\tAG01\tAG01\t19.656,000\t0,000\t504,000\tUN',
    '000000000000007584\tAguila Lig Lta 269cc X 6.\tAG01\tAG01\t1.568.640,000\t\t-\tUN',
    '*\t\t\t\t1.588.508,000\t0,000\t504,000\t',
  ];
  const texto = `\uFEFF${lineas.join('\r\n')}`;
  const utf16 = new Uint8Array(texto.length * 2);
  for (let i = 0; i < texto.length; i++) { utf16[i * 2] = texto.charCodeAt(i) & 0xff; utf16[i * 2 + 1] = texto.charCodeAt(i) >> 8; }
  const sap = await leer(utf16, 'KOPPS.XLS');
  assert.deepEqual(sap.filas.map(sinFecha), ESPERADO);
  assert.equal(sap.sinFecha, true);
  assert.equal(sap.conversion?.separadorDecimal, ',');
  assert.equal(sap.conversion?.ceros, 3);
  assert.equal(sap.conversion?.totalCalculado, 3);
  assert.equal(sap.conversion?.encabezado, 2);
  assert.equal(sap.descartadas, 1, 'la fila de totales');
});

test('lista de SAP con «|», con miles con coma y punto decimal', async () => {
  const lineas = [
    '-------------------------------------------------------------------------------------------',
    '|Material          |Texto breve de material   |Ce. |Alm.|Libre utiliz.  |En control calidad|Bloqueado |UMB|',
    '-------------------------------------------------------------------------------------------',
    '|1428              |Poker Lta 330cc X 6       |AG01|AG01|         212.000|             0.000|     0.000|UN |',
    '|2174              |Aguila Lta 330cc X 6      |AG01|AG01|      19,656.000|             0.000|   504.000|UN |',
    '|7584              |Aguila Lig Lta 269cc X 6. |AG01|AG01|   1,568,640.000|             0.000|     0.000|UN |',
    '-------------------------------------------------------------------------------------------',
  ];
  const sap = await leer(new TextEncoder().encode(lineas.join('\n')), 'Bavaria.txt');
  assert.deepEqual(sap.filas.map(sinFecha), ESPERADO);
  assert.equal(sap.conversion?.separadorDecimal, '.');
});

test('tabla HTML guardada como .xls', async () => {
  const fila = (c: string[], t = 'td') => `<tr>${c.map(x => `<${t}>${x}</${t}>`).join('')}</tr>`;
  const html = `<html><body><table>${fila(['Material', 'Texto breve de material', 'Ce.', 'Alm.', 'Libre utilización', 'En control calidad', 'Bloqueado', 'UMB'], 'th')}`
    + fila(['000000000000001428', 'Poker Lta 330cc X 6', 'AG01', 'AG01', '212', '0', '0', 'UN'])
    + fila(['000000000000002174', 'Aguila Lta 330cc X 6', 'AG01', 'AG01', '19.656', '0', '504', 'UN'])
    + fila(['000000000000007584', 'Aguila Lig Lta 269cc X 6.', 'AG01', 'AG01', '1.568.640', '0', '0', 'UN'])
    + '</table></body></html>';
  const sap = await leer(new TextEncoder().encode(html), 'KOPPS.xls');
  assert.deepEqual(sap.filas.map(sinFecha), ESPERADO);
});

test('Excel como tabla dinámica: Ce. y Material en blanco toman los de arriba, filas repetidas se suman, Ce. con nombre', async () => {
  const l = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet([
    ['Inventario SAP KOPPS'],
    [],
    ['Ce.', 'Material', 'Descripción Material', 'Alm.', 'Libre Util', 'In control-cal', 'Bloqueado 1', 'Total General', 'UM'],
    ['AG01 Planta Barranquilla', 1428, 'Poker Lta 330cc X 6', 'AG01', 200, null, null, null, 'UN'],
    [null, 1428, 'Poker Lta 330cc X 6', 'AG01', 12, null, null, null, 'UN'],
    [null, 2174, 'Aguila Lta 330cc X 6', 'AG01', '19,656', '-', 504, 20160, 'UN'],
    [null, 7584, 'Aguila Lig Lta 269cc X 6.', 'AG01', 1568640, 0, 0, 1568640, 'UN'],
    ['Total AG01', null, null, null, 1588508, 0, 504, 1589012, null],
    ['Total general', null, null, null, 1588508, 0, 504, 1589012, null],
  ]), 'Hoja1');
  const sap = await leer(XLSX.write(l, { type: 'buffer', bookType: 'xlsx' }), 'KOPPS.xlsx');
  assert.deepEqual(sap.filas.map(sinFecha), ESPERADO);
  assert.equal(sap.conversion?.sumadas, 1);
  assert.equal(sap.conversion?.rellenadas, 3);
  assert.equal(sap.conversion?.codigos, 1);
  assert.equal(sap.descartadas, 2);
});

test('separador decimal del archivo', () => {
  assert.equal(separadorDecimal(['1.568.640', '212']), ',');
  assert.equal(separadorDecimal(['1,568,640.000']), '.');
  assert.equal(separadorDecimal(['12,5']), ',');
  assert.equal(separadorDecimal(['19,656', '504']), null, 'solo miles: son enteros');
});

test('texto en ANSI (Windows-1252): las tildes y la ñ se leen bien', async () => {
  const texto = 'Material\tTexto breve de material\tCe.\tAlm.\tLibre utilización\tUMB\r\n3617\tCosteñita R 175cc X 38\tAG01\tAG01\t748.220\tUN\r\n';
  const sap = await leer(Buffer.from(texto, 'latin1'), 'Bavaria.XLS');
  assert.equal(sap.filas[0].descripcion, 'Costeñita R 175cc X 38');
  assert.equal(sap.filas[0].libre, 748220);
});

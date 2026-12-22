// Inventario activos: el botón «Subir Excel» ofrece .xlsx, .xlsm, .xls, .xlsb y .csv, y la lectura del archivo
// (hojasDelArchivo de src/client/activos.ts) da lo mismo en los cuatro formatos de Excel. Se usa la versión de SheetJS
// que va al navegador (xlsx/xlsx.mjs, sin tablas de códigos): con la de node (xlsx.js) el texto UTF-16 sí abre y la
// prueba no vería el fallo que tenía la página.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { stripTypeScriptTypes } from 'node:module';
import test from 'node:test';
import * as XLSX from 'xlsx/xlsx.mjs';
import { leerConteosExcel } from '../src/shared/activos-excel.ts';

const leer = (ruta: string) => readFileSync(new URL(ruta, import.meta.url), 'utf8').replace(/\r\n/g, '\n');

/** hojasDelArchivo tal como está en src/client/activos.ts (ese archivo arma la página al cargarse: no se importa en node). */
function cargarHojasDelArchivo(): (bytes: Uint8Array) => unknown[][][] {
  const fuente = leer('../src/client/activos.ts');
  const inicio = fuente.indexOf('\nfunction hojasDelArchivo(');
  assert.ok(inicio >= 0, 'src/client/activos.ts debe tener la función hojasDelArchivo');
  const codigo = fuente.slice(inicio + 1, fuente.indexOf('\n}\n', inicio) + 2);
  return new Function('XLSX', `${stripTypeScriptTypes(codigo)}\nreturn hojasDelArchivo;`)(XLSX);
}
const hojasDelArchivo = cargarHojasDelArchivo();

/** Como se leía antes (raw solo en el CSV): para comprobar que en los formatos de Excel no cambia nada. */
function comoAntes(bytes: Uint8Array, csv = false): unknown[][][] {
  const libro = XLSX.read(bytes, { type: 'array', dense: true, cellFormula: false, cellHTML: false, raw: csv });
  return libro.SheetNames.map(n => XLSX.utils.sheet_to_json(libro.Sheets[n], { header: 1, raw: true, defval: null, blankrows: false }));
}

test('el botón «Subir Excel» de Inventario activos ofrece .xlsx, .xlsm, .xls, .xlsb y .csv', () => {
  const accept = /<input id="aaArchivo"[^>]*\saccept="([^"]*)"/.exec(leer('../views/activos.html'))?.[1];
  assert.ok(accept, 'views/activos.html debe tener el input aaArchivo con accept');
  const tipos = accept.split(',').map(t => t.trim().toLowerCase());
  for (const extension of ['.xlsx', '.xlsm', '.xls', '.xlsb', '.csv']) assert.ok(tipos.includes(extension), `falta ${extension} en accept="${accept}"`);
});

const TITULOS_FORMS = ['Id', 'Hora de inicio', 'Hora de finalización', 'Correo electrónico', 'Nombre', 'Seleccione el CD',
  'Cantidad de estibas tipo A', 'Cantidad de estibas tipo B.', 'Cantidad de estibas tipo C', 'Cantidad de HL pendientes por verter',
  'Cantidad de isotanques vacíos', 'Cantidad de isotanques llenos', 'Necesidad de isotanques.',
  'Cantidad de cajas plásticas 330cc x 30', 'Cantidad de cajas plásticas 750cc x 16', 'Cantidad de cajas plásticas 1000cc x 13',
  'Cantidad de cajas plásticas 250cc x 38', 'Cantidad de cajas plásticas 225cc x 38'];

/** Un libro como el que descarga Microsoft Forms: horas como fecha de Excel con formato, y una fila de un CD de fuera. */
function libroDeForms() {
  const hoja = XLSX.utils.aoa_to_sheet([
    TITULOS_FORMS,
    [1, 46366.3, 46366.35, 'anon', '', 'Montería', 120, 30, 5, 12.5, 2, 1, 0, 40, null, 3, null, 0],
    [2, 46365.6, 46365.61, 'anon', '', 'Cúcuta', 80, 0, 0, 0.5, 0, 0, 1, null, null, null, null, null],
    [3, 46366.4, 46366.45, 'anon', '', 'Bogotá', 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1],
  ]);
  for (const celda of ['B2', 'C2', 'B3', 'C3', 'B4', 'C4']) hoja[celda].z = 'm/d/yyyy h:mm';
  const libro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(libro, hoja, 'Sheet1');
  return libro;
}

test('.xlsx, .xlsm, .xls, .xlsb (y el .xls XML 2003) dan los mismos conteos, y leer el texto tal cual no les cambia nada', () => {
  const libro = libroDeForms();
  let referencia: ReturnType<typeof leerConteosExcel> | undefined;
  for (const bookType of ['xlsx', 'xlsm', 'biff8', 'xlsb', 'xlml'] as const) {
    const bytes = new Uint8Array(XLSX.write(libro, { bookType, type: 'array' }));
    const hojas = hojasDelArchivo(bytes);
    assert.deepEqual(hojas, comoAntes(bytes), `${bookType}: las filas no son las de antes`);
    const lectura = leerConteosExcel(hojas[0], '2026-12-22');
    referencia ??= lectura;
    assert.deepEqual(lectura, referencia, `${bookType}: no da lo mismo que el .xlsx`);
  }
  assert.equal(referencia!.conteos.length, 2);
  assert.equal(referencia!.filasConError, 1, 'Bogotá no es de la Regional Norte');
  assert.equal(referencia!.conteos[0].creado_en, '2026-12-10T13:24:00.000Z');
  assert.equal(referencia!.conteos[0].respuestas.hl_pendientes_verter, 12.5);
});

const FILAS_TEXTO = [
  ['CD', 'Fecha', 'Tipo A', 'Tipo B', 'Tipo C', 'HL pendientes por verter', 'Isotanques vacíos', 'Isotanques llenos', 'Necesidad de isotanques', '330cc x 30'],
  ['Galapa', '10/12/2026', '7', '0', '0', '12,5', '0', '0', '0', '3'],
  ['Montería', '02/12/2026 2:30 p. m.', '4', '1', '0', '0,5', '1', '0', '0', '0'],
];

/** Las filas de FILAS_TEXTO bien leídas: el 10 de diciembre (no el 12 de octubre) y 12,5 HL (no 125). */
function comprobarTexto(hojas: unknown[][][], nombre: string) {
  const lectura = leerConteosExcel(hojas[0], '2026-12-22');
  assert.equal(lectura.filasConError, 0, `${nombre}: ${lectura.errores.join(' | ')}`);
  assert.deepEqual(lectura.conteos.map(c => [c.respuestas.cd, c.creado_en, c.respuestas.hl_pendientes_verter]), [
    ['Galapa', '2026-12-10T17:00:00.000Z', 12.5],
    ['Monteria', '2026-12-02T19:30:00.001Z', 0.5],
  ], nombre);
}

test('un .xls que en realidad es HTML (como los de SAP) se lee tal cual: día/mes y decimales con coma', () => {
  const html = `<html><head><meta charset="utf-8"></head><body><table>${FILAS_TEXTO.map(f => `<tr>${f.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}</table></body></html>`;
  comprobarTexto(hojasDelArchivo(new TextEncoder().encode(html)), 'HTML');
});

test('el texto UTF-16 (BOM FF FE, como el «Tran» .XLS de SAP o un CSV Unicode) abre con la versión de SheetJS del navegador', () => {
  const utf16 = (texto: string) => new Uint8Array(Buffer.from(`\ufeff${texto}`, 'utf16le'));
  comprobarTexto(hojasDelArchivo(utf16(FILAS_TEXTO.map(f => f.join('\t')).join('\r\n'))), 'texto con tabuladores UTF-16');
  comprobarTexto(hojasDelArchivo(utf16(FILAS_TEXTO.map(f => f.join(';')).join('\r\n'))), 'CSV UTF-16');
});

test('el CSV se lee igual que antes (como texto)', () => {
  const bytes = new TextEncoder().encode(`\ufeff${FILAS_TEXTO.map(f => f.join(';')).join('\r\n')}`);
  const hojas = hojasDelArchivo(bytes);
  assert.deepEqual(hojas, comoAntes(bytes, true));
  comprobarTexto(hojas, 'CSV');
});

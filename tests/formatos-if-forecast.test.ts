import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { leerArchivoIf } from '../src/shared/if-cd.ts';
import { forecastVacio, juntarForecast, leerArchivoForecast } from '../src/shared/forecast.ts';
import { EXCEL_CORTADO } from '../src/shared/zip.ts';

type Celda = string | number | null;
/** El mismo libro en cada formato de Excel que la app debe aceptar (.xls también como la tabla HTML que guarda SAP). */
const FORMATOS = [['xlsx', 'xlsx'], ['xlsm', 'xlsm'], ['xlsb', 'xlsb'], ['xls', 'biff8'], ['xls (HTML de SAP)', 'html'], ['xls (XML 2003)', 'xlml']] as const;
function libro(hojas: Record<string, Celda[][]>, bookType: string): Blob {
  const l = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  // La tabla HTML lleva una sola hoja: la última (la del IF o la del cubo).
  const escrito = XLSX.write(l, { type: 'buffer', bookType: bookType as XLSX.BookType, compression: true, sheet: l.SheetNames[l.SheetNames.length - 1] });
  return new Blob([typeof escrito === 'string' ? Buffer.from(escrito, 'utf8') : escrito]);
}
/** El archivo sin sus últimos bytes, como una descarga que se cortó. */
async function cortado(b: Blob): Promise<Blob> {
  const entero = new Uint8Array(await b.arrayBuffer());
  return new Blob([entero.slice(0, entero.length - 200)]);
}

test('IF: el archivo de un CD se lee igual en .xlsx, .xlsm, .xlsb y .xls (también HTML y XML)', async () => {
  // Como Apartadó: otra hoja antes y la del IF con los títulos en la fila 2 y las columnas de correo.
  const hojas = {
    Export: [['Limpieza de datos'], [1, 2, 3]],
    IndiceFrescuraAlmacen: [
      ['Índice de frescura'],
      ['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO', 'CORREO_NOTIFICACION'],
      ['AV41', 1428, 210, 46560, 'x'], ['AV41', 2174, 5, 46600, 'x'], [null, null, null, null, null], ['AV41', 9999, 'no', 46600, 'x'],
    ],
  };
  for (const [nombre, tipo] of FORMATOS) {
    const l = await leerArchivoIf(libro(hojas, tipo), `AV41.${nombre}`);
    // La hoja HTML de SheetJS es una sola (la del IF); en los demás se toma la del IF aunque no sea la primera.
    assert.deepEqual(l.registros, [{ cd: 'AV41', material: '1428', cantidad: 210, vencimiento: 46560 }, { cd: 'AV41', material: '2174', cantidad: 5, vencimiento: 46600 }], nombre);
    assert.deepEqual([l.cds, l.descartadas], [['AV41'], 1], nombre);
  }
});

test('IF: en .xlsb y .xls, si la hoja «IndiceFrescuraAlmacen» no trae los títulos, se buscan en las demás (como en .xlsx)', async () => {
  const hojas = { IndiceFrescuraAlmacen: [['vacía']], Hoja1: [['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO'], ['AV13', 1428, 7, 46560]] };
  for (const tipo of ['xlsx', 'xlsb', 'biff8']) {
    const l = await leerArchivoIf(libro(hojas, tipo), `AV13.${tipo}`);
    assert.deepEqual([l.hoja, l.registros.length], ['hoja1', 1], tipo);
  }
});

test('IF: un .xls que en realidad es texto (como lo guarda SAP) lee «1.440» como mil y «05/01/2027» como 5 de enero', async () => {
  const filas = [['Indice de frescura'], ['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO'], ['AV10', '1428', '1.440', '05/01/2027'], ['AV10', '2174', '12', '2027-03-31']];
  for (const [nombre, sep] of [['tabulaciones', '\t'], ['punto y coma', ';'], ['barras de SAP', '|']] as const) {
    const texto = filas.map(f => (sep === '|' ? `|${f.join('|')}|` : f.join(sep))).join('\r\n');
    const l = await leerArchivoIf(new Blob([texto]), `IF ${nombre}.xls`);
    assert.deepEqual(l.registros, [{ cd: 'AV10', material: '1428', cantidad: 1440, vencimiento: 46392 }, { cd: 'AV10', material: '2174', cantidad: 12, vencimiento: 46477 }], nombre);
  }
});

test('IF: un Excel bajado a medias dice que hay que bajarlo otra vez (no que el formato está mal)', async () => {
  const titulos = { IndiceFrescuraAlmacen: [['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO']] };
  for (const tipo of ['xlsm', 'xlsx', 'xlsb']) {
    await assert.rejects(leerArchivoIf(await cortado(libro(titulos, tipo)), `AV41.${tipo}`), { message: `«AV41.${tipo}»: ${EXCEL_CORTADO}` }, tipo);
  }
  await assert.rejects(leerArchivoIf(new Blob([new Uint8Array([0x25, 0x50, 0x44, 0x46, 0, 1, 2, 3])]), 'otro.xls'), /no trae la hoja del IF|no es un Excel/);
});

test('Forecast: el CuboW exportado se lee igual en .xlsx, .xlsm, .xlsb y .xls (y XML); la página web guardada como .xls se rechaza', async () => {
  const cubo: Celda[][] = [
    ['Tipo', 'Año', 'Mes', 'Semana', 'Regional', 'Regional OP', 'CD', 'Deposito', 'SKU', 'SKU Desc', 'Categoria', 'Marca', 'Envase', 'Capacidad', 'hl'],
    ['Pronostico', 2026, 12, 52, 'Norte', 'Norte', 'AV10', 'D1', 1428, 'Producto', 'Cerveza', 'Marca', 'Lata', '330', 12.5],
    ['Venta', 2026, 12, 52, 'Norte', 'Norte', 'AV10', 'D1', 1428, 'Producto', 'Cerveza', 'Marca', 'Lata', '330', 99],
  ];
  for (const [nombre, tipo] of FORMATOS) {
    // Una página web guardada como .xls no se lee: sus fechas y cifras escritas no se pueden interpretar con seguridad.
    if (tipo === 'html') { await assert.rejects(leerArchivoForecast(libro({ Export: cubo }, tipo)), /página web o un texto guardado como \.xls/, nombre); continue; }
    const l = await leerArchivoForecast(libro({ Export: cubo }, tipo));
    assert.deepEqual(l.cubo, [['Pronostico', 2026, 12, 52, 'Norte', 'Norte', 'AV10', 'D1', 1428, 'Producto', 'Cerveza', 'Marca', 'Lata', '330', 12.5]], nombre);
    assert.equal(l.cuboOmitidas, 1, nombre);
  }
});

test('Forecast: lee la hoja Data del libro «Cubo 2026» (Material y Sku_Demanda_Descripcion en vez de SKU y SKU Desc)', async () => {
  const titulos = ['Tipo', 'Año', 'Mes', 'Semana', 'Regional', 'Regional OP', 'CD', 'Deposito', 'Material', 'Sku_Demanda_Descripcion', 'Categoria', 'Marca', 'Envase', 'Capacidad', 'hl', 'Llave', 'Descripción Material', 'Mes 1', 'CD'];
  const fila = (tipo: string, regional: string, cd: string, hl: number): Celda[] => [tipo, 2026, 12, 53, regional, 'Costa Atlántica', cd, 'Barranquilla', 2222, 'Producto', 'Cervezas', 'Marca', 'Lata', '330 cc', hl, `${cd}2222`, 'Producto', 'diciembre', 'Barranquilla'];
  const data = [titulos, fila('Pronostico', 'Norte', 'AG01', 21), fila('Venta', 'Norte', 'AG01', 5), fila('Pronostico', 'Andes', 'AV37', 219)];
  const l = await leerArchivoForecast(libro({ Data: data, 'FRC W': [['Tipo', 'Pronostico'], [], ['Semana', 'CD', 'Material', 'FRC Día', 'hl']] }, 'xlsx'));
  assert.deepEqual(l.cubo, [['Pronostico', 2026, 12, 53, 'Norte', 'Costa Atlántica', 'AG01', 'Barranquilla', 2222, 'Producto', 'Cervezas', 'Marca', 'Lata', '330 cc', 21]]);
  assert.equal(l.cuboOmitidas, 2);
  assert.deepEqual(l.hojas.map(h => h.que), ['cubo']);
});

test('Forecast: un .xls con una hoja llena hasta la fila 65.536 (cortada por Excel) no se acepta', async () => {
  const frc = (n: number): Celda[][] => [['Fecha', 'Cód.', 'SKU', 'Forecast Día'], ...Array.from({ length: n }, (_, i): Celda[] => [46023 + (i % 365), 'AV10', 1428, 1])];
  await assert.rejects(leerArchivoForecast(libro({ 'FRC Día': frc(65_535) }, 'biff8')), /65\.536.*cortada/);
  assert.equal((await leerArchivoForecast(libro({ 'FRC Día': frc(65_534) }, 'biff8'))).frc?.fecha.length, 65_534);
});

test('Forecast: un libro .xlsb no trae el orden de las tablas dinámicas y se conserva el guardado', async () => {
  const frc: Celda[][] = [['Fecha', 'Cód.', 'SKU', 'Forecast Día'], [46370, 'AV10', 1428, 2.5]];
  const l = await leerArchivoForecast(libro({ 'FRC Día': frc }, 'xlsb'));
  assert.equal(l.frc?.fecha.length, 1);
  assert.equal(l.ordenExcel, undefined);
  const guardado = { ...forecastVacio(), ordenExcel: { 'frc-cd': { 'Cód.': ['AV10'] } } };
  assert.deepEqual(juntarForecast(guardado, l, 'libro.xlsb').ordenExcel, guardado.ordenExcel);
});

test('Forecast: un Excel bajado a medias sigue diciendo que hay que bajarlo otra vez', async () => {
  const frc: Celda[][] = [['Fecha', 'Cód.', 'SKU', 'Forecast Día'], [46370, 'AV10', 1428, 2.5]];
  for (const tipo of ['xlsx', 'xlsb']) await assert.rejects(leerArchivoForecast(await cortado(libro({ 'FRC Día': frc }, tipo))), { message: EXCEL_CORTADO }, tipo);
});

test('IF y Forecast: un .xls o texto muy pesado no se abre en la página (se pide el .xlsx)', async () => {
  const pesado = new Blob([new Uint8Array(16 * 1024 * 1024).fill(0x41)]);
  const t0 = Date.now();
  await assert.rejects(leerArchivoIf(pesado, 'TMS H2 2026.xls'), /muy pesado/);
  await assert.rejects(leerArchivoForecast(pesado), /muy pesado/);
  assert.ok(Date.now() - t0 < 5_000, 'responde enseguida, sin abrirlo');
});

import assert from 'node:assert/strict';
import test from 'node:test';
import { createRequire, registerHooks } from 'node:module';
import { readFileSync } from 'node:fs';
import express from 'express';
import type pg from 'pg';

// Los botones de Preventas («Importar Excel») y del Índice de frescura («Subir Excel») aceptan .xlsx, .xlsm, .xls y .xlsb.
// Se corren los workers reales de src/client como los arma esbuild para el navegador: 'xlsx' es xlsx.mjs (sin tablas de
// códigos, como en el navegador) y las importaciones sin extensión son .ts. Los libros de prueba se arman aquí, sin datos reales.
const SRC = new URL('../src/', import.meta.url).href;
const XLSX_NAVEGADOR = new URL('../node_modules/xlsx/xlsx.mjs', import.meta.url).href;
registerHooks({
  resolve(especificador, contexto, siguiente) {
    if (!contexto.parentURL?.startsWith(SRC)) return siguiente(especificador, contexto);
    if (especificador === 'xlsx') return siguiente(XLSX_NAVEGADOR, contexto);
    if (/^\.\.?\//.test(especificador) && !/\.[cm]?[jt]s$/.test(especificador)) return siguiente(especificador + '.ts', contexto);
    return siguiente(especificador, contexto);
  },
});
const enviados: any[] = [];
let oyente: ((evento: { data: unknown }) => void) | undefined;
const ambito: any = { onmessage: null, postMessage: (mensaje: unknown) => { enviados.push(mensaje); }, addEventListener: (tipo: string, fn: typeof oyente) => { if (tipo === 'message') oyente = fn; } };
(globalThis as any).self = ambito;
await import('../src/client/preventas-worker.ts');
await import('../src/client/excel-worker.ts');
const { rutasExcel } = await import('../src/server/excel.ts');
const { COLUMNAS_EXCEL } = await import('../src/shared/excel.ts');
const { COLUMNAS_PREVENTAS } = await import('../src/shared/preventas.ts');
const { transformarBase } = await import('../src/shared/preventas-base.ts');
const XLSX = createRequire(import.meta.url)('xlsx');

const FORMATOS = [['xlsx', 'xlsx'], ['xlsm', 'xlsm'], ['xls', 'biff8'], ['xls', 'xlml'], ['xlsb', 'xlsb']] as const;
function libro(hojas: Record<string, unknown[][]>, bookType: string): Uint8Array {
  const wb = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(filas), nombre);
  return new Uint8Array(XLSX.write(wb, { type: 'buffer', bookType }));
}
// El .XLS que guarda SAP («Hoja de cálculo»): texto UTF-16 con BOM, separado por tabulaciones.
const textoSap = (lineas: string[]) => new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(lineas.join('\r\n') + '\r\n', 'utf16le')]));

async function leerPreventas(bytes: Uint8Array, nombre: string) {
  await ambito.onmessage({ data: { file: new File([bytes], nombre), fecha: '2026-11-19', referencias: [] } });
  return enviados.splice(0)[0];
}
function pedirFrescura(accion: string, datos?: unknown) {
  oyente!({ data: { id: 1, accion, datos } });
  const respuesta = enviados.splice(0)[0];
  if (respuesta.error) throw new Error(respuesta.error);
  return respuesta.resultado;
}
function leerFrescura(bytes: Uint8Array) {
  const resumen = pedirFrescura('leer', bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
  const filas = [];
  for (let offset = 0; offset < resumen.filas;) { const bloque = pedirFrescura('bloque', offset); filas.push(...bloque); offset += bloque.length; }
  return { resumen, filas };
}

// Archivo base de Preventas: 15 columnas, con materiales y centros del catálogo, cifras con decimales y una fila sin referencia.
const CABECERA = ['Cond de Exp', 'Centro', 'Material', 'Descripcion', 'UM', 'Status', 'Stock Disp', 'Cant en planta', 'Cant en transito', 'Cant entrega Pendien', 'Total Disponible', 'Cant de pedidos', 'Cantidad en Pedidos', 'Disponible Final', 'Canal'];
const BASE = [
  CABECERA,
  ['TODAS', 'AV10', 1428, 'Poker Lta 330cc X 6', 'SXP', null, 1234.5, null, 0, 8, 1226.5, 7, 132, 1094.5, 'TAT'],
  ['TODAS', 'AG01', 3617, 'Costeñita R 175cc X 38', 'CA', null, 440, null, 0, 0, 440, 1, 1944, -1504, 'T4'],
  ['TODAS', 'AV10', 99999999, 'Producto sin presentación', 'UN', null, 5, null, 0, 0, 5, 0, 0, 5, 'TAT'],
  ['TODAS', 'AV39', 22256, 'POKER LTA 330CC X12 SHRINKPACK', 'DCP', '@08@', 5056, 12.25, 0, 0, 5068.25, 1, 2, 5066.25, 'TAT'],
];
// Una fila como la escribe SAP: las cifras (columnas 7 a 14) con miles agrupados, tres decimales y el menos al final.
function lineaSap(fila: unknown[], decimal: ',' | '.') {
  return fila.map((v, c) => {
    if (c < 6 || c > 13 || typeof v !== 'number') return String(v ?? '');
    const [entero, fraccion] = Math.abs(v).toFixed(3).split('.');
    return entero.replace(/\B(?=(\d{3})+(?!\d))/g, decimal === ',' ? '.' : ',') + decimal + fraccion + (v < 0 ? '-' : '');
  }).join('\t');
}

test('Preventas: el archivo base da lo mismo en .xlsx, .xlsm, .xls (binario y XML 2003) y .xlsb', async () => {
  const esperado = await leerPreventas(libro({ Hoja1: BASE }, 'xlsx'), 'PREVENTA 19.xlsx');
  assert.equal(esperado.error, undefined);
  assert.equal(esperado.filas.length, 3);
  assert.deepEqual(esperado.excluidas.map((e: { fila: number }) => e.fila), [4]);
  assert.equal(esperado.filas[1][4], 'Costeñita R 175cc X 38');
  for (const [extension, bookType] of FORMATOS) {
    const r = await leerPreventas(libro({ Hoja1: BASE }, bookType), `PREVENTA 19.${extension}`);
    assert.deepEqual(r, esperado, `${bookType} (.${extension})`);
  }
});

test('Preventas: el libro con hoja Datos da lo mismo en los cuatro formatos', async () => {
  const { filas } = transformarBase(BASE.map(f => [...f]), '2026-11-19');
  const so = [[], [null, filas[0][0]], ['AGOTADOS HL'], [], [null, null, 'Turbaco', 'Barranquilla'], ['1428', 'Poker', 1.5, 2.25]];
  const hojas = { Datos: [COLUMNAS_PREVENTAS, ...filas], SO: so };
  const esperado = await leerPreventas(libro(hojas, 'xlsx'), 'Datos.xlsx');
  assert.equal(esperado.error, undefined);
  assert.equal(esperado.filas.length, 3);
  assert.equal(esperado.snapshot.length, 2);
  for (const [extension, bookType] of FORMATOS) assert.deepEqual(await leerPreventas(libro(hojas, bookType), `Datos.${extension}`), esperado, bookType);
});

test('Preventas: lee el .XLS de texto de SAP con punto o coma decimal, títulos arriba y la columna A vacía', async () => {
  const esperado = await leerPreventas(libro({ Hoja1: BASE }, 'xlsx'), 'PREVENTA 19.xlsx');
  assert.equal(lineaSap(BASE[2], ','), 'TODAS\tAG01\t3617\tCosteñita R 175cc X 38\tCA\t\t440,000\t\t0,000\t0,000\t440,000\t1,000\t1.944,000\t1.504,000-\tT4');
  const ingles = textoSap(BASE.map(f => lineaSap(f, '.')));
  assert.deepEqual(await leerPreventas(ingles, 'PREVENTA 19.XLS'), esperado);
  // Como «Fichero local → Hoja de cálculo»: cinco líneas de títulos, cada línea empieza con tabulación y cifras «1.234,500».
  const titulos = ['', '', '\tMandante:\t\t400', '\tReporte:\t\tPreventa', ''];
  const lista = textoSap([...titulos, ...BASE.map(f => '\t' + lineaSap(f, ','))]);
  const r = await leerPreventas(lista, 'PREVENTA 19.XLS');
  assert.deepEqual(r.filas, esperado.filas);
  assert.deepEqual(r.excluidas.map((e: { fila: number }) => e.fila), [9], 'la fila del aviso es la línea del archivo');
  // Un texto de SAP que no es el archivo base da el aviso normal, en español.
  const otro = await leerPreventas(textoSap(['', '\tMATERIAL\tDESCRIPCION\tCANTIDAD', '\t1428\tPoker\t1,234.000']), 'Tran.XLS');
  assert.equal(otro.error, 'Selecciona el archivo base de 15 columnas o un Excel con la hoja Datos de 35 columnas.');
});

test('Preventas: como siempre, usa la hoja que trae el encabezado en la fila 1', async () => {
  const otra = [['Resumen del día'], ...BASE.slice(0, 2)];
  const r = await leerPreventas(libro({ Resumen: otra, Base: BASE }, 'xlsx'), 'PREVENTA 19.xlsx');
  assert.equal(r.filas.length, 3);
});

test('Preventas: si ninguna hoja trae el encabezado en la fila 1, lo busca más abajo sin cambiar los números de fila', async () => {
  const conTitulo = await leerPreventas(libro({ Hoja1: [['Preventa del día'], [], ...BASE] }, 'biff8'), 'PREVENTA 19.xls');
  assert.equal(conTitulo.filas.length, 3);
  assert.deepEqual(conTitulo.excluidas.map((e: { fila: number }) => e.fila), [6]);
});

// Hoja Data del Índice de frescura: 41 columnas.
function filaData(material: string, hl: number) {
  const fila: (string | number | null)[] = Array(41).fill(null);
  fila[0] = 46345; fila[3] = 'TEST-1'; fila[5] = 46418; fila[8] = material; fila[9] = 'Centro de prueba';
  fila[12] = hl; fila[21] = 1.25; fila[28] = 87; fila[33] = 1500;
  return fila;
}
const DATA = [[...COLUMNAS_EXCEL], filaData('Águila Lata 330 ml', 12.5), filaData('Poker Botella', 0.0033), filaData('Costeñita', 7)];

test('Índice de frescura: la hoja Data da lo mismo en .xlsx, .xlsm, .xls (binario y XML 2003) y .xlsb', () => {
  const esperado = leerFrescura(libro({ Data: DATA, Otra: [['x']] }, 'xlsx'));
  assert.equal(esperado.resumen.filas, 3);
  assert.equal(esperado.resumen.desde, '2026-11-19');
  assert.equal(esperado.filas[0].valores[8], 'Águila Lata 330 ml');
  for (const [extension, bookType] of FORMATOS) assert.deepEqual(leerFrescura(libro({ Data: DATA, Otra: [['x']] }, bookType)), esperado, `${bookType} (.${extension})`);
});

test('Índice de frescura: el .XLS de texto de SAP recibe un aviso claro y la plantilla nombra los cuatro formatos', () => {
  const texto = textoSap(DATA.map(f => f.map(v => String(v ?? '')).join('\t')));
  assert.throws(() => leerFrescura(texto), /^Error: Este archivo es un texto exportado \(por ejemplo, de SAP\), no un libro de Excel con la hoja Data\./);
  const plantilla = XLSX.read(new Uint8Array(pedirFrescura('plantilla')));
  const instrucciones = XLSX.utils.sheet_to_json(plantilla.Sheets.Instrucciones, { header: 1 }).flat().join(' ');
  assert.match(instrucciones, /\.xlsx, \.xlsm, \.xls \(hasta 65\.536 filas\) y \.xlsb/);
});

test('Índice de frescura: el servidor acepta los cuatro formatos al iniciar la carga', async () => {
  const insertados: string[] = [];
  const cliente = {
    query: async (sql: string, parametros: unknown[] = []) => {
      if (sql.startsWith('insert into frescura_importaciones')) insertados.push(String(parametros[2]));
      return { rows: sql.includes('count(*)') ? [{ n: 0 }] : [] };
    },
    release: () => {},
  };
  const pool = { connect: async () => cliente, query: cliente.query } as unknown as pg.Pool;
  const app = express(); app.use(express.json());
  app.use('/api/excel', rutasExcel(pool, () => ({ sub: 'usuario-prueba' }), () => {}));
  const servidor = app.listen(0, '127.0.0.1');
  await new Promise<void>(resolve => servidor.once('listening', resolve));
  const url = `http://127.0.0.1:${(servidor.address() as { port: number }).port}/api/excel/importaciones`;
  const iniciar = async (archivo: string) => {
    const respuesta = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ archivo, filas: 3, columnas: COLUMNAS_EXCEL }) });
    return { status: respuesta.status, cuerpo: await respuesta.json() };
  };
  try {
    for (const archivo of ['Data IF.xlsx', 'Data IF.xlsm', 'Data IF.xls', 'DATA IF.XLS', 'Data IF.xlsb']) assert.equal((await iniciar(archivo)).status, 201, archivo);
    assert.deepEqual(insertados, ['Data IF.xlsx', 'Data IF.xlsm', 'Data IF.xls', 'DATA IF.XLS', 'Data IF.xlsb']);
    for (const archivo of ['Data IF.csv', 'Data IF.xlsx.txt', 'Data IF']) {
      assert.deepEqual(await iniciar(archivo), { status: 400, cuerpo: { error: 'Selecciona un archivo de Excel (.xlsx, .xlsm, .xls o .xlsb) válido.' } }, archivo);
    }
  } finally { servidor.close(); }
});

test('los dos botones muestran y dejan pasar .xlsx, .xlsm, .xls y .xlsb', () => {
  const leer = (ruta: string) => readFileSync(new URL(ruta, import.meta.url), 'utf8');
  assert.match(leer('../views/preventas.html'), /<input id="pvFile" type="file" accept="\.xlsx,\.xlsm,\.xls,\.xlsb" hidden>/);
  assert.match(leer('../views/panel.html'), /<input id="excelFile" type="file" accept="\.xlsx,\.xlsm,\.xls,\.xlsb">/);
  // El filtro de cada botón (en el navegador) usa la misma expresión que el servidor.
  for (const ruta of ['../src/client/preventas.ts', '../src/client/excel.ts', '../src/server/excel.ts']) assert.ok(leer(ruta).includes('/\\.(xlsx|xlsm|xlsb|xls)$/i.test('), ruta);
  const filtro = /\.(xlsx|xlsm|xlsb|xls)$/i;
  assert.deepEqual(['a.xlsx', 'a.xlsm', 'a.xls', 'A.XLS', 'a.xlsb', 'a.csv', 'a.xlsx.pdf'].map(n => filtro.test(n)), [true, true, true, true, true, false, false]);
});

test('Índice de frescura: un .xls con la hoja Data llena hasta la fila 65.536 (cortada por Excel) no se acepta', () => {
  const filas: unknown[][] = [[...COLUMNAS_EXCEL]];
  filas[65_535] = ['corte'];
  assert.throws(() => leerFrescura(libro({ Data: filas }, 'biff8')), /65\.536.*cortada/);
});

test('los errores de SheetJS salen en español: contraseña y descarga cortada', async () => {
  const { mensajeSheetJs } = await import('../src/shared/hoja-sheetjs.ts');
  assert.match(mensajeSheetJs(new Error('File is password-protected')), /contraseña/);
  assert.match(mensajeSheetJs(new Error('Bad compressed size: 0 != 448')), /incompleto o dañado/);
  assert.match(mensajeSheetJs(new Error("Cannot set properties of undefined (setting 'name')")), /incompleto o dañado/);
  assert.equal(mensajeSheetJs(new Error('La hoja Data está vacía.')), 'La hoja Data está vacía.', 'los de la app pasan igual');
});

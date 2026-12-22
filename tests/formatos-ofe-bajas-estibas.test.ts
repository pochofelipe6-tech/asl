import assert from 'node:assert/strict';
import test from 'node:test';
import { registerHooks } from 'node:module';
import { existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';
import XLSX from 'xlsx';
import { COLUMNAS_FMS, leerFms } from '../src/shared/ofe.ts';
import { COLUMNAS_BAJAS, leerBajas } from '../src/shared/bajas.ts';
import { leerEstibas } from '../src/shared/estibas.ts';
import { COLUMNAS_WIP, leerWip } from '../src/shared/wip.ts';
import { diaDeIso } from '../src/shared/t1.ts';

// Formatos de Excel de OFE (Data FMS), Bajas y Control de estibas: los lee src/client/cargas-worker.ts (también WIP).
// El worker corre aquí como en el navegador: con el SheetJS que empaqueta esbuild (xlsx.mjs, sin tablas de códigos) y
// con las importaciones sin extensión que resuelve esbuild.
const CLIENTE = new URL('../src/client/', import.meta.url).href;
const XLSX_NAVEGADOR = new URL('../node_modules/xlsx/xlsx.mjs', import.meta.url).href;
registerHooks({
  resolve(especificador, contexto, siguiente) {
    if (contexto.parentURL?.startsWith(CLIENTE)) {
      if (especificador === 'xlsx') return { url: XLSX_NAVEGADOR, format: 'module', shortCircuit: true };
      const conTs = /^\.\.?\//.test(especificador) && !/\.[cm]?[jt]s$/.test(especificador) ? new URL(`${especificador}.ts`, contexto.parentURL) : null;
      if (conTs && existsSync(fileURLToPath(conTs))) return { url: conTs.href, shortCircuit: true };
    }
    return siguiente(especificador, contexto);
  },
});

interface Respuesta { error?: string; filas?: number; omitidas?: { fila: number; motivo: string }[]; desde?: number | null; hasta?: number | null; gzip?: ArrayBuffer; wip?: unknown[] }
const ambito = globalThis as unknown as { self: unknown; postMessage: (m: Respuesta) => void; onmessage: (e: { data: { file: File; tipo: string } }) => Promise<void> };
let responder: ((m: Respuesta) => void) | undefined;
ambito.self = globalThis;
ambito.postMessage = m => { const r = responder; responder = undefined; r?.(m); };
await import(new URL('../src/client/cargas-worker.ts', import.meta.url).href);

/** Lo que el worker mandaría al servidor (las columnas, ya descomprimidas). */
async function leer(tipo: string, nombre: string, bytes: Uint8Array<ArrayBuffer>) {
  const m = await new Promise<Respuesta>(r => { responder = r; void ambito.onmessage({ data: { file: new File([bytes], nombre), tipo } }); });
  return { ...m, columnas: m.gzip ? JSON.parse(gunzipSync(Buffer.from(m.gzip)).toString('utf8')) : undefined };
}
const comoJson = (v: unknown) => JSON.parse(JSON.stringify(v));
const libro = (hoja: string, filas: readonly (readonly unknown[])[]) => {
  const l = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas as unknown[][]), hoja);
  return l;
};
const escribir = (l: XLSX.WorkBook, bookType: XLSX.BookType) => new Uint8Array(XLSX.write(l, { type: 'buffer', bookType, compression: true }));
const FORMATOS: [string, XLSX.BookType][] = [['.xlsx', 'xlsx'], ['.xlsm', 'xlsm'], ['.xlsb', 'xlsb'], ['.xls', 'biff8'], [' (XML 2003).xls', 'xlml']];
/** Un .xls que en realidad es una página web (así guardan Excel y SAP la «Página web» o el «HTML»). */
const html = (filas: readonly (readonly string[])[]) => new Uint8Array(Buffer.from(
  `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8"></head><body><table>\n${filas.map(f => `<tr>${f.map(v => `<td class=xl65 x:str>${v}</td>`).join('')}</tr>`).join('\n')}\n</table></body></html>`, 'utf8'));
/** El .XLS «Hoja de cálculo» que baja SAP: texto Unicode (UTF-16 con BOM) separado por tabuladores, con títulos arriba. */
const TITULOS_SAP = ['', '', '\tMANDANTE  :\t\tPR3\t400', '\tFECHA     :\t\t21.12.2026', ''];
const textoSap = (filas: readonly (readonly string[])[]) => new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xfe]),
  Buffer.from(`${[...TITULOS_SAP, ...filas.map(f => f.join('\t'))].join('\r\n')}\r\n`, 'utf16le')]));

const d = diaDeIso;
const FMS = [
  [...COLUMNAS_FMS],
  ['CHASIS-01', 0.75, 1.25, 2.5, d('2026-10-05'), 'A'],
  ['CHASIS-01', null, 3.5, 0.25, d('2026-10-06'), 'B'],
  ['CHASIS-02', 1, 0, 6.75, d('2026-10-12'), 'c'],
];
/** Una fila de bajas como la exporta SAP (21 columnas). */
const baja = (ce: string, nombre: string, cmv: string, material: string, desc: string, fecha: unknown, cantidad: unknown, importe: unknown, doc: string) =>
  [ce, nombre, cmv, material, desc, 'AG', '1001', '0001', '10:00:00', 'Bajas', 'BAJAS OBSOLES', '', doc, 'S753', 'COAV', 'USR01', fecha, cantidad, 'UN', importe, fecha];
const BAJAS = [
  [...COLUMNAS_BAJAS],
  baja('AV76', 'CD Galapa', '965', '22269', 'AZTECA LATA 310CC X6', d('2026-10-01'), -1200, -23_254_173.6, '4900000001'),
  baja('AV10', 'CD Turbaco', '971', '3500005', 'Envase Costeñita 175R', d('2026-10-12'), -6, -1000.5, '4900000002'),
  baja('AV10', 'CD Turbaco', '702', '7584', 'Aguila Lig Lta 269cc X 6.', d('2026-10-31'), 1.5, 0, '4900000003'),
];
/** BAJAS escrita como texto: cada fila con su fecha, cantidad e importe en el formato dado. */
const bajasTexto = (filas: readonly [fecha: string, cantidad: string, importe: string][]) =>
  BAJAS.map((f, i) => (i ? f.map((v, j) => (j === 16 || j === 20 ? filas[i - 1][0] : j === 17 ? filas[i - 1][1] : j === 19 ? filas[i - 1][2] : String(v))) : f.map(String)));
const Z45 = ['Doc.mat.', 'Material', 'Texto breve de material', 'Ce.', 'Alm.', 'Destinatario', 'Cantidad', 'Fe.contab.'];
const ESTIBAS = [
  Z45,
  ['6369768114', '3500159', 'Caja Plástica Café 330cc X 30', 'AV10', '1001', 'IBA28', -1620, d('2026-12-01')],
  ['6369768114', '3500162', 'Envase Marron 330R', 'AV10', '1001', 'IBA28', -48600, d('2026-12-01')],
  ['6369768114', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', '1001', 'IBA28', -36, d('2026-12-01')],
  ['6369798582', '3500005', 'Envase Costeñita 175R', 'AV10', '1001', 'IAG01', -77976, d('2026-12-15')],
  ['6369799999', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', '1001', 'IAG01', -40, 'sin fecha'],
];
/** ESTIBAS escrita como texto, con las cantidades y las fechas dadas. */
const estibasTexto = (cantidades: readonly string[], fechas: readonly string[]) =>
  ESTIBAS.map((f, i) => (i ? f.map((v, j) => (j === 6 ? cantidades[i - 1] : j === 7 ? fechas[i - 1] : String(v))) : f.map(String)));
const WIP = [
  [...COLUMNAS_WIP],
  [d('2026-12-01'), 'Galapa', 1, 0, 2, 3, 4, 5, 6, 7, 8, 36],
  [d('2026-12-02'), 'Turbaco', null, null, 1, 1, 2, 2, 3, 3, 4, 16],
];

test('OFE, Bajas y Estibas: .xlsx, .xlsm, .xlsb y .xls (binario y XML 2003) dan lo mismo', async () => {
  for (const [tipo, hoja, filas, lector] of [['fms', 'Data FMS', FMS, leerFms], ['bajas', 'Hoja1', BAJAS, leerBajas], ['estibas', 'Hoja1', ESTIBAS, leerEstibas]] as const) {
    const esperado = lector(filas);
    for (const [extension, bookType] of FORMATOS) {
      const r = await leer(tipo, `archivo${extension}`, escribir(libro(hoja, filas), bookType));
      const cual = `${tipo} ${extension}`;
      assert.equal(r.error, undefined, cual);
      assert.deepEqual(r.columnas, comoJson(esperado.columnas), cual);
      assert.deepEqual([r.filas, r.desde, r.hasta, r.omitidas], [esperado.filas, esperado.desde, esperado.hasta, esperado.omitidas], cual);
    }
  }
});

test('WIP, que comparte el worker, sale igual en los cuatro formatos', async () => {
  const esperado = leerWip(WIP);
  for (const [extension, bookType] of FORMATOS) {
    const r = await leer('wip', `Data WIP${extension}`, escribir(libro('Hoja1', WIP), bookType));
    assert.equal(r.error, undefined, extension);
    assert.deepEqual(r.wip, [{ formato: 'fechas', hoja: 'Hoja1', columnas: esperado.columnas, omitidas: [] }], extension);
  }
});

test('.XLS de texto de SAP (UTF-16, títulos arriba, «1,620.000-» y «01.12.2026»): igual que el .xlsx', async () => {
  const z45 = await leer('estibas', 'Z45 Diciembre.XLS', textoSap([
    ...estibasTexto(['1,620.000-', '48,600.000-', '36.000-', '77,976.000-', '40.000-'], ['01.12.2026', '01.12.2026', '01.12.2026', '15.12.2026', 'sin fecha']),
    ['', '', '', '', '', '', '128,272.000-', ''],
  ]));
  assert.equal(z45.error, undefined);
  const estibas = leerEstibas(ESTIBAS);
  assert.deepEqual(z45.columnas, comoJson(estibas.columnas), 'las tildes y las cantidades llegan bien');
  // La fila omitida lleva su número en el archivo (con las líneas de título de arriba).
  assert.deepEqual(z45.omitidas, [{ fila: estibas.omitidas[0].fila + TITULOS_SAP.length, motivo: 'Fecha contable no válida' }]);

  const octubre = await leer('bajas', 'Bajas Octubre.XLS', textoSap(bajasTexto([
    ['01.10.2026', '1,200.000-', '23,254,173.60-'], ['12.10.2026', '6.000-', '1,000.50-'], ['31.10.2026', '1.500', '0.00'],
  ])));
  assert.equal(octubre.error, undefined);
  assert.deepEqual(octubre.columnas, comoJson(leerBajas(BAJAS).columnas));
});

test('.xls HTML y .csv de Excel en español: fechas dd/mm/aaaa, coma decimal y punto de miles', async () => {
  const fms = await leer('fms', 'Data FMS.xls', html([
    [...COLUMNAS_FMS],
    ['CHASIS-01', '0,75', '1,25', '2,5', '05/10/2026', 'A'],
    ['CHASIS-01', '', '3,5', '0,25', '06/10/2026', 'B'],
    ['CHASIS-02', '1', '0', '6,75', '12/10/2026', 'c'],
  ]));
  assert.equal(fms.error, undefined);
  assert.deepEqual(fms.columnas, comoJson(leerFms(FMS).columnas), 'horas «0,75» y fechas con día ≤ 12 sin voltear');
  // Con fechas como las escribe SAP (dd.mm.aaaa) y punto decimal.
  const fmsSap = await leer('fms', 'Data FMS.xls', html([
    [...COLUMNAS_FMS],
    ['CHASIS-01', '0.75', '1.25', '2.5', '05.10.2026', 'A'],
    ['CHASIS-01', '', '3.5', '0.25', '06.10.2026', 'B'],
    ['CHASIS-02', '1', '0', '6.75', '12.10.2026', 'c'],
  ]));
  assert.deepEqual(fmsSap.columnas, comoJson(leerFms(FMS).columnas));

  const bajas = await leer('bajas', 'Octubre.xls', html(bajasTexto([
    ['01/10/2026', '-1.200', '-23.254.173,60'], ['12/10/2026', '-6', '-1.000,5'], ['31/10/2026', '1,5', '0'],
  ])));
  assert.equal(bajas.error, undefined);
  assert.deepEqual(bajas.columnas, comoJson(leerBajas(BAJAS).columnas));

  const z45 = estibasTexto(['-1.620', '-48.600', '-36', '-77.976', '-40'], ['01/12/2026', '01/12/2026', '01/12/2026', '15/12/2026', 'sin fecha']);
  const estibas = await leer('estibas', 'Data Diciembre.xls', html(z45));
  assert.equal(estibas.error, undefined);
  assert.deepEqual(estibas.columnas, comoJson(leerEstibas(ESTIBAS).columnas), 'el 01/12/2026 es el 1 de diciembre');
  // Estibas también acepta el .csv que guarda Excel en español (separado por punto y coma).
  const csv = await leer('estibas', 'Data Diciembre.csv', new Uint8Array(Buffer.from(`\ufeff${z45.map(f => f.join(';')).join('\r\n')}\r\n`, 'utf8')));
  assert.equal(csv.error, undefined);
  assert.deepEqual(csv.columnas, comoJson(leerEstibas(ESTIBAS).columnas));
});

test('Excel cortado o con contraseña: el aviso sale en español', async () => {
  for (const [extension, bookType] of FORMATOS.slice(0, 3)) {
    const completo = escribir(libro('Data FMS', FMS), bookType);
    const r = await leer('fms', `Data FMS${extension}`, completo.subarray(0, Math.floor(completo.length * 0.6)));
    assert.match(r.error ?? '', /^El Excel está incompleto o dañado/, extension);
  }
  // Libro cifrado de Office: un contenedor con EncryptionInfo y EncryptedPackage.
  const cifrado = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(cifrado, '/EncryptionInfo', Buffer.from([3, 0, 3, 0, 0, 0, 0, 0]));
  XLSX.CFB.utils.cfb_add(cifrado, '/EncryptedPackage', Buffer.alloc(64));
  const r = await leer('bajas', 'Octubre.xlsx', new Uint8Array(XLSX.CFB.write(cifrado, { type: 'buffer' }) as Buffer));
  assert.match(r.error ?? '', /^El archivo tiene contraseña/);
});

test('WIP en texto (como lo guarda SAP): con fechas se rechaza con aviso; nunca se guardan corridas', async () => {
  const filas = WIP.map(f => f.map(v => (typeof v === 'number' && v > 40000 ? new Date(Date.UTC(1899, 11, 30) + v * 86_400_000).toISOString().slice(0, 10).split('-').reverse().join('/') : v === null ? '' : String(v))));
  // Como Data WIP guardado por Excel en «Texto Unicode» (UTF-16, tabuladores, encabezado en la primera fila).
  const texto = new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(`${filas.map(f => f.join('\t')).join('\r\n')}\r\n`, 'utf16le')]));
  const r = await leer('wip', 'Data WIP.XLS', texto);
  assert.equal(r.wip, undefined, JSON.stringify(r).slice(0, 200));
  assert.match(r.error ?? '', /texto guardado como \.xls/);
  // El mismo WIP como libro de Excel sí entra, con sus fechas.
  assert.equal((await leer('wip', 'Data WIP.xlsx', escribir(libro('Hoja1', WIP), 'xlsx'))).error, undefined);
});

test('una hoja de resumen con el encabezado más abajo no le gana a la hoja de datos (como antes)', async () => {
  const esperado = leerBajas(BAJAS);
  const l = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet([['Resumen de bajas'], [], BAJAS[0], BAJAS[1]] as unknown[][]), 'Resumen');
  XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(BAJAS as unknown[][]), 'Data');
  const r = await leer('bajas', 'Octubre.xlsx', escribir(l, 'xlsx'));
  assert.equal(r.error, undefined);
  assert.deepEqual([r.filas, r.desde, r.hasta], [esperado.filas, esperado.desde, esperado.hasta], 'lee la hoja Data completa');
});

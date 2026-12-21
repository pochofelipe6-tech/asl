import assert from 'node:assert/strict';
import test from 'node:test';
import { TIPOS_ARCHIVO, elegirArchivos, tiposNombrados } from '../src/shared/sora-archivos.ts';
import type { ArchivoDescargas } from '../src/shared/sora-archivos.ts';
import { normalizar, responder } from '../src/shared/sora.ts';
import { GLOSARIO, PAGINAS } from '../src/shared/sora-modulos.ts';
import { diaDeIso } from '../src/shared/t1.ts';
import { nombreSeguro, puedeLeerDescargas } from '../src/server/sora-descargas.ts';

// Nombres como los que llegan a Descargas (más nuevo primero).
const hora = (dia: number, h: number, m = 0) => Date.UTC(2026, 11, dia, h, m);
const DESCARGAS: ArchivoDescargas[] = [
  ['TMS Shipment Plan T1 18 de Diciembre.xlsb', hora(18, 8, 45)], ['ZEXI 18 Plantas.xlsx', hora(18, 8, 25)], ['ZEXI 18.xlsx', hora(18, 8, 24)],
  ['PREVENTA 19 DICIEMBRE.xlsx', hora(18, 8, 19)], ['3.1. Inventario Regional Norte H2 2026 (9).xlsx', hora(17, 10)],
  ['TMS Shipment Plan T1 17 de Diciembre.xlsb', hora(17, 9, 5)], ['TMS Shipment Plan T1 17 de Diciembre (1).xlsb', hora(17, 9, 4)],
  ['ZEXI 17 Plantas.xlsx', hora(17, 8, 30)], ['Tran 17 Dic.XLS', hora(17, 8, 29)], ['ZEXI 17.xlsx', hora(17, 8, 28)],
  ['1.1. Datos ZEXI H2 2026 (3).xlsx', hora(16, 11)], ['4. Tránsitos Regional Norte.xlsx', hora(16, 10)], ['Tran 16.XLS', hora(16, 8, 17)],
  ['ZSE16 VTTP.xlsx', hora(16, 8, 16)], ['ZEXI 16 Plantas.xlsx', hora(16, 8, 7)], ['ZEXI 16.xlsx', hora(16, 8, 6)],
  ['5. Forecast Diario 2026.xlsx', hora(15, 13)], ['Tránsitos 15.XLS', hora(15, 8, 24)], ['ZEXI 15 Plantas.docx', hora(15, 8)],
].map(([nombre, modificado]) => ({ nombre: nombre as string, tamano: 1000, modificado: modificado as number }));
const tipo = (clave: string) => TIPOS_ARCHIVO.find(t => t.clave === clave)!;
const nombres = (clave: string, dia: number | null = null) => elegirArchivos(DESCARGAS, tipo(clave), dia).archivos.map(a => a.nombre);

test('elige los archivos de Descargas: los dos ZEXI del día, el Tran, el plan TMS, el VTTP y el Forecast', () => {
  assert.deepEqual(nombres('sap'), ['ZEXI 18.xlsx', 'ZEXI 18 Plantas.xlsx']);
  assert.deepEqual(nombres('sap', 17), ['ZEXI 17.xlsx', 'ZEXI 17 Plantas.xlsx']);
  assert.deepEqual(nombres('zltic'), ['Tran 17 Dic.XLS']); // no el «4. Tránsitos»
  assert.deepEqual(nombres('zltic', 15), ['Tránsitos 15.XLS']);
  assert.deepEqual(nombres('tms'), ['TMS Shipment Plan T1 18 de Diciembre.xlsb']);
  assert.deepEqual(nombres('tms', 17), ['TMS Shipment Plan T1 17 de Diciembre.xlsb']); // no la copia «(1)»
  assert.deepEqual(nombres('vttp'), ['ZSE16 VTTP.xlsx']);
  assert.deepEqual(nombres('frc'), ['5. Forecast Diario 2026.xlsx']);
  assert.deepEqual(nombres('inventario_jefa'), ['3.1. Inventario Regional Norte H2 2026 (9).xlsx']);
  assert.deepEqual(nombres('sap', 3), []);
  // Si falta la pareja, lo dice (y no toma lo que no es Excel).
  const solo = elegirArchivos(DESCARGAS.filter(a => a.nombre !== 'ZEXI 16 Plantas.xlsx'), tipo('sap'), 16);
  assert.equal(solo.falta, 'ZEXI 16 Plantas');
  assert.deepEqual(nombres('sap', 15), []); // el del 15 no es Excel
});

test('entiende qué subir', () => {
  const claves = (t: string) => tiposNombrados(normalizar(t)).map(x => x.clave);
  assert.deepEqual(claves('los archivos para el zexi'), ['sap']);
  assert.deepEqual(claves('el tran y el plan tms'), ['zltic', 'tms']);
  assert.deepEqual(claves('los archivos de hoy'), ['sap', 'zltic', 'tms']);
  assert.deepEqual(claves('el vttp'), ['vttp']);
  assert.deepEqual(claves('el 3.1'), ['inventario_jefa']);
  assert.deepEqual(claves('el inventario de la jefa'), ['inventario_jefa']);
  assert.deepEqual(responder('sube el 3.1', { vistas: [], glosario: GLOSARIO, memoria: { ensenanzas: [], pendientes: [] }, hoy: diaDeIso('2026-12-18'), previa: null, paginas: PAGINAS }).subir?.tipos, ['inventario_jefa']);
  const ctx = { vistas: [], glosario: GLOSARIO, memoria: { ensenanzas: [], pendientes: [] }, hoy: diaDeIso('2026-12-18'), previa: null, paginas: PAGINAS };
  assert.deepEqual(responder('sube los archivos para el ZEXI', ctx).subir, { tipos: ['sap'], diaDelMes: null });
  assert.deepEqual(responder('WALL-E, súbeme el zexi de ayer', ctx).subir, { tipos: ['sap'], diaDelMes: 17 });
  assert.deepEqual(responder('sube los archivos de hoy', ctx).subir, { tipos: ['sap', 'zltic', 'tms'], diaDelMes: 18 });
  assert.deepEqual(responder('carga el tran del 16', ctx).subir, { tipos: ['zltic'], diaDelMes: 16 });
  assert.match(responder('sube', ctx).texto[0], /¿Qué archivo de Descargas subo\?/);
  // «Carga por CD» es una pregunta de datos, no subir archivos.
  assert.equal(responder('carga por cd', ctx).subir, undefined);
});

test('el servidor solo da hojas de cálculo de Descargas y solo en el computador', () => {
  for (const malo of ['../secreto.xlsx', 'a/b.xlsx', 'a\\b.xlsx', '.env', 'programa.exe', '', 'C:\\x.xlsx']) assert.equal(nombreSeguro(malo), null, malo);
  assert.equal(nombreSeguro('ZEXI 18 Plantas.xlsx'), 'ZEXI 18 Plantas.xlsx');
  assert.equal(nombreSeguro('Tran 17 Dic.XLS'), 'Tran 17 Dic.XLS');
  const pedido = (ip: string) => ({ socket: { remoteAddress: ip } }) as never;
  const antes = process.env.VERCEL;
  delete process.env.VERCEL;
  try {
    assert.equal(puedeLeerDescargas(pedido('127.0.0.1')), true);
    assert.equal(puedeLeerDescargas(pedido('::1')), true);
    assert.equal(puedeLeerDescargas(pedido('192.168.1.20')), false);
    process.env.VERCEL = '1';
    assert.equal(puedeLeerDescargas(pedido('127.0.0.1')), false);
  } finally {
    if (antes === undefined) delete process.env.VERCEL; else process.env.VERCEL = antes;
  }
});

test('un Excel que bajó cortado se reconoce y se dice que hay que bajarlo otra vez', async () => {
  const { EXCEL_CORTADO, entradasZip } = await import('../src/shared/zip.ts');
  const { leerFormatoCarga } = await import('../src/shared/formatos-lector.ts');
  // Empieza como un .xlsx (una parte local «PK\x03\x04») pero no trae el directorio del final.
  const cortado = new Blob([new Uint8Array([0x50, 0x4b, 0x03, 0x04, ...Array(200).fill(7)])]);
  await assert.rejects(entradasZip(cortado), { message: EXCEL_CORTADO });
  await assert.rejects(leerFormatoCarga(cortado, '3.1. Inventario Regional Norte H2 2026 (10).xlsx'), { message: EXCEL_CORTADO });
  // Lo que no empieza como Excel sigue con el mensaje de siempre.
  await assert.rejects(entradasZip(new Blob(['hola'])), { message: 'El archivo no es un Excel válido (.xlsx).' });
});

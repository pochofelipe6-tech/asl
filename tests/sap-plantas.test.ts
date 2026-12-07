import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { calcularPlantasSap } from '../src/shared/formato-sap.ts';
import { filasInventario } from '../src/shared/inventario.ts';
import { diaDeIso } from '../src/shared/t1.ts';

// El inventario de SAP llega en dos archivos: el de la Regional («ZEXI»: CD AV.. y las plantas AG01 y BA28) y el de las
// plantas («ZEXI Plantas»: AG01, BA02, BA04, BA26, BA28, CV01 y UN01). La app los reconoce por sus centros.
const TITULOS = ['Material', 'descripcion del material', 'Ce.', 'Alm.', 'Libre utiliz.', 'In control-cal', 'Bloqueado', 'Total General', 'UMB'];
function libro(filas: (string | number)[][]): Uint8Array {
  const l = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet([TITULOS, ...filas]), 'Hoja1');
  return XLSX.write(l, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
}

test('el «ZEXI Plantas» de SAP se reconoce como el inventario de las plantas, con cualquier botón', async () => {
  const plantas = libro([
    ['2222', 'Pony Malta Pet 330cc X 24', 'AG01', 'AG01', 4224, 0, 1536, 5760, 'UN'],
    ['31', 'Club Col Brr 30L X 1', 'BA02', 'BA02', 300, 0, 0, 300, 'L'],
    ['9494', 'AGUILA RN 1000cc X 13', 'UN01', 'UN28', 0, 21528, 0, 21528, 'UN'],
  ]);
  for (const pedido of ['sap', 'zltic', 'plantas', null] as const) {
    const l = await leerFormatoCarga(new Blob([plantas]), 'ZEXI 04 Plantas.xlsx', undefined, { pedido });
    assert.equal(l.formato, 'plantas_sap', `botón ${pedido}`);
  }
  // El de la Regional trae AG01 y BA28 con los CD: es el inventario de SAP de la hoja ZEXI.
  const regional = libro([
    [2222, 'Pony Malta Pet 330cc X 24', 'AG01', 'AG01', 4224, 0, 1536, 5760, 'UN'],
    [3617, 'Costeñita R 175cc X 38', 'AV39', 'AV01', 100, 0, 0, 100, 'UN'],
  ]);
  assert.equal((await leerFormatoCarga(new Blob([regional]), 'ZEXI 04.xlsx', undefined, { pedido: 'plantas' })).formato, 'sap');
});

test('el inventario de las plantas de SAP se arma como la hoja ZEXI del 2.1, con el día elegido', async () => {
  const l = await leerFormatoCarga(new Blob([libro([
    ['2222', 'Pony Malta Pet 330cc X 24', 'AG01', 'AG01', 4224, 0, 1536, 5760, 'UN'],
    ['31', 'Club Col Brr 30L X 1', 'BA02', 'BA02', 300, 0, 0, 300, 'L'],
  ])]), 'ZEXI 04 Plantas.xlsx');
  assert.ok(l.formato === 'plantas_sap');
  const dia = diaDeIso('2026-12-04');
  const refs = { materiales: { 2222: { factor: 24, cc: 330, canal: 'Ambos', categoria: 'NABs', empaque: 'Pet' }, 31: { factor: 1, cc: 30000 } }, centros: {} };
  const c = calcularPlantasSap(l.sap, { plantas: null, guardado: null, tablas: null, baseDatos: null }, dia, refs);
  const filas = filasInventario(c.lectura.columnas);
  assert.equal(filas.length, 2);
  const [pony, club] = filas;
  assert.equal(pony.fecha, dia);
  assert.equal(pony.cd, 'Barranquilla', 'CD de la planta');
  assert.equal(pony.canal, 'Ambos');
  assert.ok(Math.abs(pony.piso - 4224 * 0.0033) < 1e-9 && Math.abs(pony.bloqueado - 1536 * 0.0033) < 1e-9, 'PT Piso y Bloqueado = unidades × CC ÷ 100.000');
  assert.ok(Math.abs(club.piso - 300 / 30 * 0.3) < 1e-9, 'en litros, ÷ 30 (Brr) primero');
  assert.equal(club.cd, 'Bucaramanga');
  assert.deepEqual([pony.transitos, pony.frc, pony.tms], [0, 0, 0], 'en el 2.1 las plantas no tienen tránsitos, FRC ni TMS');
});

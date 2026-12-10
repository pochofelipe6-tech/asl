import assert from 'node:assert/strict';
import test from 'node:test';
import { avisosCorte, diaDelNombre, huellaCorte } from '../src/shared/preventas-revision.ts';
import type { FilaPreventa } from '../src/shared/preventas.ts';

// 46366 = 10/12/2026, 46367 = 11/12/2026.
const fila = (fecha: number, material: string, pedidos: number, canal = 'TAT'): FilaPreventa => {
  const f: FilaPreventa = Array(35).fill(null);
  f[0] = fecha; f[2] = 'AV13'; f[3] = material; f[7] = 1000; f[8] = 0; f[9] = 0; f[10] = 0; f[12] = 2; f[13] = pedidos; f[15] = canal;
  return f;
};

test('lee el día del nombre del archivo', () => {
  assert.equal(diaDelNombre('PREVENTA 11 DICIEMBRE.xlsx'), 11);
  assert.equal(diaDelNombre('PREVENTA 10 DICIEMBRE CORTE 4PM.xlsx'), 10);
  assert.equal(diaDelNombre('1PREVENTA 09.xlsx'), 9);
  assert.equal(diaDelNombre('PREVENTA 07 CORTE2PM.xlsx'), 7);
  assert.equal(diaDelNombre('Preventa_Regional_Norte.xlsx'), null);
  assert.equal(diaDelNombre('PREVENTA 2026.xlsx'), null);
});

test('la huella no depende de la fecha ni del orden de las filas', () => {
  const a = [fila(46366, '3617', 10), fila(46366, '1428', 5, 'KA')];
  const b = [fila(46367, '1428', 5, 'KA'), fila(46367, '3617', 10)];
  assert.equal(huellaCorte(a), huellaCorte(b));
  assert.notEqual(huellaCorte(a), huellaCorte([fila(46367, '3617', 11), fila(46367, '1428', 5, 'KA')]));
});

test('avisa si el archivo es el corte de otro día ya guardado', () => {
  const guardadas = [fila(46366, '3617', 10), fila(46366, '1428', 5, 'KA')];
  const cortes = [{ fecha: 46366, archivo: 'PREVENTA 10 DICIEMBRE CORTE 4PM.xlsx', creado_en: '2026-12-09T20:58:00Z' }];
  const repetido = avisosCorte('PREVENTA 11 DICIEMBRE.xlsx', [fila(46367, '1428', 5, 'KA'), fila(46367, '3617', 10)], guardadas, cortes);
  assert.equal(repetido.length, 1);
  assert.match(repetido[0], /mismos datos que el corte ya guardado del 10\/12\/2026 \(«PREVENTA 10 DICIEMBRE CORTE 4PM\.xlsx»\)/);
  // El mismo archivo otra vez para su mismo día solo reemplaza el corte: sin aviso.
  assert.deepEqual(avisosCorte('PREVENTA 10 DICIEMBRE CORTE 4PM.xlsx', guardadas, guardadas, cortes), []);
  // Datos nuevos para el 11/12: sin aviso.
  assert.deepEqual(avisosCorte('PREVENTA 11 DICIEMBRE.xlsx', [fila(46367, '3617', 12)], guardadas, cortes), []);
});

test('avisa si el día del nombre no es la fecha del corte', () => {
  const avisos = avisosCorte('PREVENTA 08 CORTE 8aM.xlsx', [fila(46365, '3617', 10)], []);
  assert.deepEqual(avisos, ['El nombre del archivo dice el día 08, pero se va a guardar con fecha 09/12/2026.']);
  assert.deepEqual(avisosCorte('Preventa.xlsx', [fila(46365, '3617', 10)], []), []);
});

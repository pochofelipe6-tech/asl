import assert from 'node:assert/strict';
import test from 'node:test';
import { diaDelNombre } from '../src/shared/fecha-nombre.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;

test('el día que dice el nombre de los archivos de SAP sin fecha (ZEXI, ZEXI Plantas, Tran)', () => {
  const hoy = d('2026-12-04');
  assert.equal(diaDelNombre('ZEXI 04.xlsx', hoy), d('2026-12-04'));
  assert.equal(diaDelNombre('ZEXI 04 Plantas.xlsx', hoy), d('2026-12-04'));
  assert.equal(diaDelNombre('Tran 04 Dic.XLS', hoy), d('2026-12-04'));
  assert.equal(diaDelNombre('Tran 04 Dic (1).XLS', hoy), d('2026-12-04'), 'sin la copia del navegador');
  assert.equal(diaDelNombre('ZEXI 3.xlsx', hoy), d('2026-12-03'));
  assert.equal(diaDelNombre('Inventario SAP 03-12.xlsx', hoy), d('2026-12-03'));
  assert.equal(diaDelNombre('Tran 28 Nov.XLS', hoy), d('2026-11-28'));
  assert.equal(diaDelNombre('ZEXI 4 de diciembre.xlsx', hoy), d('2026-12-04'));
  // Un día que aún no llega en este mes es del mes anterior; al pasar de año, del año anterior.
  assert.equal(diaDelNombre('ZEXI 30.xlsx', hoy), d('2026-11-30'));
  assert.equal(diaDelNombre('ZEXI 31.xlsx', d('2027-01-02')), d('2026-12-31'));
  assert.equal(diaDelNombre('Tran 31 Dic.XLS', d('2027-01-02')), d('2026-12-31'));
});

test('si el nombre no dice un único día reciente, no adivina', () => {
  const hoy = d('2026-12-04');
  for (const nombre of ['ZEXI.xlsx', 'planta 1-2 y 3-4.xlsx', 'ZEXI 04 05.xlsx', 'Inventario 2026.xlsx', 'ZEXI 31 Nov.xlsx', 'ZEXI 01-02.xlsx', 'Tran 04 Dic 05 Dic.XLS'])
    assert.equal(diaDelNombre(nombre, hoy), null, nombre);
  assert.equal(diaDelNombre('ZEXI 31.xlsx', hoy), null, 'noviembre no tiene 31');
  assert.equal(diaDelNombre('ZEXI H2 04.xlsx', hoy), d('2026-12-04'), '«H2» no es un número suelto');
});

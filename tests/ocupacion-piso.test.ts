import { test } from 'node:test';
import assert from 'node:assert/strict';
import { conCambioPiso, leerCambiosPiso, tablaPisoDelDia } from '../src/shared/ocupacion-piso.ts';
import type { TablaPisoExcel } from '../src/shared/ocupacion-piso.ts';

const tabla = (piso: number, extra: Partial<TablaPisoExcel> = {}): TablaPisoExcel => ({
  piso, descargaT1: null, descargaT1D1: null, noShow: null, noShowD1: null, inventario: null, capacidad: 10_446,
  calidad: null, hl: null, preventa: null, resaltada: false, concepto: '', ...extra,
});

test('la segunda tabla se queda como la última del Excel hasta que se cambia', () => {
  const excel = [{ dia: 46_377, tabla: tabla(30_000, { resaltada: true, concepto: 'Cerveza' }) }, { dia: 46_385, tabla: tabla(34_704) }];
  const vacio = { dias: {} };
  // Antes de la primera tabla no hay nada (la página pone lo del día).
  assert.equal(tablaPisoDelDia(46_370, 'Turbaco', excel, vacio).valores.piso, undefined);
  assert.equal(tablaPisoDelDia(46_370, 'Turbaco', excel, vacio).diaExcel, null);
  // Días sin Excel: la última tabla anterior, con su amarillo y su concepto.
  const d = tablaPisoDelDia(46_380, 'Turbaco', excel, vacio);
  assert.equal(d.valores.piso, 30_000);
  assert.equal(d.valores.concepto, 'Cerveza');
  assert.equal(d.resaltada, true);
  assert.equal(d.diaExcel, 46_377);
  assert.equal(tablaPisoDelDia(46_391, 'Turbaco', excel, vacio).valores.piso, 34_704);

  // Lo escrito en la app vale desde ese día en adelante, hasta que llega un Excel con una tabla más nueva.
  let c = conCambioPiso(vacio, 46_379, 'Turbaco', 'piso', 31_000);
  c = conCambioPiso(c, 46_385, 'Turbaco', 'calidad', 1_680);
  c = conCambioPiso(c, 46_386, 'Turbaco', 'concepto', null);
  assert.equal(tablaPisoDelDia(46_378, 'Turbaco', excel, c).valores.piso, 30_000);
  assert.equal(tablaPisoDelDia(46_379, 'Turbaco', excel, c).valores.piso, 31_000);
  assert.equal(tablaPisoDelDia(46_384, 'Turbaco', excel, c).valores.piso, 31_000);
  assert.equal(tablaPisoDelDia(46_385, 'Turbaco', excel, c).valores.piso, 34_704);
  // Si es del mismo día que el Excel, manda lo escrito; vaciar una casilla la deja vacía.
  assert.equal(tablaPisoDelDia(46_390, 'Turbaco', excel, c).valores.calidad, 1_680);
  assert.equal(tablaPisoDelDia(46_390, 'Turbaco', excel, c).valores.concepto, null);
  // Otro CD no se toca.
  assert.equal(tablaPisoDelDia(46_390, 'Galapa', [], c).valores.piso, undefined);
  // Lo guardado se lee igual y se descarta lo que no sirve.
  const guardado = leerCambiosPiso(JSON.parse(JSON.stringify({ dias: { ...c.dias, 'x': {}, 46_388: { Turbaco: { piso: 'mucho', otro: 1, inventario: 46_380 } } } })));
  assert.deepEqual(guardado.dias['46379'], { Turbaco: { piso: 31_000 } });
  assert.deepEqual(guardado.dias['46388'], { Turbaco: { inventario: 46_380 } });
  assert.equal(guardado.dias['x'], undefined);
});

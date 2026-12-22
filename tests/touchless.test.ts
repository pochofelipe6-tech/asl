import assert from 'node:assert/strict';
import test from 'node:test';
import { leerTouchless, touchlessPorCd } from '../src/shared/touchless.ts';

test('Touchless: suma DP por semana, CD y categoría, solo de la Regional Norte', () => {
  const filas = [
    ['Campo1', 'Campo2', 'Regional', 'Deposito Codigo', 'Deposito', 'Categoria', 'SKU', 'Sku Descripcion', 'Envase', 'Capacidad', 'Semana', 'DP'],
    ['x', 'x', 'Norte', 'AV11', 'Santa Marta', 'Cervezas', 1, '', '', '', 53, 10],
    ['x', 'x', 'Norte', 'AG03', 'Santa Marta Bav', 'Cervezas', 1, '', '', '', 53, 5],
    ['x', 'x', 'Norte', 'AV11', 'Santa Marta', 'Maltas', 2, '', '', '', 53, 2.5],
    ['x', 'x', 'Norte', 'AV74', 'Arenosa', 'Cervezas', 1, '', '', '', 2, 7],
    ['x', 'x', 'Norte', 'ZZ99', 'Otro', 'Cervezas', 1, '', '', '', 53, 99],
    ['x', 'x', 'Andes', 'AV11', 'Igual código, otra regional', 'Cervezas', 1, '', '', '', 53, 1000],
    ['x', 'x', 'Norte', 'AV10', 'Turbaco', 'Cervezas', 1, '', '', '', 'Total', 1000],
  ];
  const t = leerTouchless(filas, 'Operativa Touchless.xlsx');
  assert.deepEqual(t.semanas, ['53', '2']);
  assert.deepEqual(t.sinCd, ['ZZ99']);
  assert.deepEqual(t.porSemana['53'], { 'Santa Marta': { Cervezas: 15, Maltas: 2.5 } });
  assert.deepEqual([...touchlessPorCd(t, '53').values()], [{ cd: 'Santa Marta', hl: 17.5 }]);
  assert.equal(touchlessPorCd(t, '53', 'maltas').get('santa marta')?.hl, 2.5);
  assert.equal(touchlessPorCd(t, '53', '', 5).get('santa marta')?.hl, 3.5, 'un día: la semana entre los días');
  assert.equal(touchlessPorCd(t, '2').get('la arenosa')?.hl, 7, 'con el nombre de la preventa');
  assert.throws(() => leerTouchless([['Etiquetas de fila', 53, 2]], 'x.xlsx'), /Operativa Touchless/);
  assert.throws(() => leerTouchless([filas[0], ['x', 'x', 'Andes', 'AV35', 'San Gil', 'Cervezas', 1, '', '', '', 53, 5]], 'x.xlsx'), /Regional Norte/, 'con la cabecera pero sin Norte: dice la causa real');
});

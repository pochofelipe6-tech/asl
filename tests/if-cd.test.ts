import assert from 'node:assert/strict';
import test from 'node:test';
import {
  columnasDeDia, columnasIf, diaIf, enUnidades, juntarDia, lecturasDelDia, leerFilasIf, rangoIf, validarColumnasIf,
} from '../src/shared/if-cd.ts';

const d = (iso: string) => Math.round(Date.parse(`${iso}T00:00:00Z`) / 86_400_000) + 25_569;

test('títulos del IF en español y en inglés (los que mandan los CD)', () => {
  assert.deepEqual(columnasIf(['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO', 'CORREO_NOTIFICACION']), { cd: 0, material: 1, cantidad: 2, vencimiento: 3 });
  assert.deepEqual(columnasIf(['distribution_center_code', 'product_short_code', 'stock_quantity_sku', 'due_date']), { cd: 0, material: 1, cantidad: 2, vencimiento: 3 });
  assert.deepEqual(columnasIf(['origin_distribution_center_code', 'product_short_code', 'stock_quantity', 'expiration_date']), { cd: 0, material: 1, cantidad: 2, vencimiento: 3 });
  assert.equal(columnasIf(['Limpieza de datos']), null);
});

test('fechas: número de Excel, AAAA-MM-DD y DD/MM/AAAA', () => {
  assert.equal(diaIf(46560), 46560);
  assert.equal(diaIf('2027-06-22'), d('2027-06-22'));
  assert.equal(diaIf('22/06/2027'), d('2027-06-22'));
  assert.equal(diaIf('31/02/2027'), null);
  assert.equal(diaIf('mañana'), null);
});

test('rangos de días como la Data IF de la jefa (Vencido, 0, 0-15 … >90; 45 días todavía es 35-45)', () => {
  const casos: [number, string][] = [[-1, 'Vencido'], [0, '0'], [1, '0-15 Dias'], [14, '0-15 Dias'], [15, '15-30 Dias'], [29, '15-30 Dias'], [30, '30-35 Dias'],
    [34, '30-35 Dias'], [35, '35-45 Dias'], [45, '35-45 Dias'], [46, '45-60 Dias'], [59, '45-60 Dias'], [60, '60-90 Dias'], [89, '60-90 Dias'], [90, '>90 Dias'], [400, '>90 Dias']];
  for (const [dias, rango] of casos) assert.equal(rangoIf(dias), rango, String(dias));
});

test('lectura de la hoja: títulos en las primeras filas, filas vacías fuera y las que no sirven se cuentan', () => {
  const l = leerFilasIf([
    ['CODIGO CD', 'CODIGO PRODUCTO', 'CANTIDAD', 'FECHA DE VENCIMIENTO', 'CORREO_NOTIFICACION'],
    ['AV10', 1428, 210, 46560, 'x'],
    [null, null, null, null, null],
    ['av12', '3128', '1.440', '22/06/2027', null],
    ['AV10', 2174, 'mucho', 46562, null],
  ], 'Turbaco.xlsx', 'IndiceFrescuraAlmacen')!;
  assert.deepEqual(l.registros, [{ cd: 'AV10', material: '1428', cantidad: 210, vencimiento: 46560 }, { cd: 'AV12', material: '3128', cantidad: 1440, vencimiento: d('2027-06-22') }]);
  assert.deepEqual(l.cds, ['AV10', 'AV12']);
  assert.equal(l.descartadas, 1);
  assert.equal(l.enCajas, false);
});

test('Caucasia manda la cantidad en cajas (stock_quantity_sku): se pasa a unidades con el factor', () => {
  const l = leerFilasIf([['distribution_center_code', 'product_short_code', 'stock_quantity_sku', 'due_date'], ['AV40', 1428, 10, 46560], ['AV40', 9999, 3, 46560]], 'Caucasia.xlsx', 'x')!;
  assert.equal(l.enCajas, true);
  const u = enUnidades(l, m => (m === '1428' ? 6 : undefined));
  assert.deepEqual(u.registros.map(r => r.cantidad), [60, 3]);
  assert.equal(u.sinFactor, 1);
});

test('un día se guarda junto; subir otra vez un CD lo reemplaza y los demás CD de ese día se conservan', () => {
  const dia = d('2026-12-14');
  const turbaco = { archivo: 'AV10.xlsx', registros: [{ cd: 'AV10', material: '1428', cantidad: 210, vencimiento: 46560 }] };
  const galapa = { archivo: 'AV76.xlsx', registros: [{ cd: 'AV76', material: '2174', cantidad: 5, vencimiento: 46600 }] };
  const guardado = columnasDeDia(dia, [turbaco, galapa]);
  assert.equal(validarColumnasIf(guardado), null);
  const turbacoNuevo = { archivo: 'AV10 v2.xlsx', registros: [{ cd: 'AV10', material: '1428', cantidad: 999, vencimiento: 46561 }] };
  const junto = juntarDia(lecturasDelDia(guardado, dia), [turbacoNuevo]);
  const c = columnasDeDia(dia, junto);
  assert.deepEqual(c.cantidad.slice().sort((a, b) => a - b), [5, 999], 'Galapa se conserva y Turbaco se reemplaza');
  assert.deepEqual(lecturasDelDia(guardado, dia + 1), [], 'otro día no tiene nada');
});

test('validación: fechas y listas', () => {
  const c = columnasDeDia(d('2026-12-14'), [{ archivo: 'a', registros: [{ cd: 'AV10', material: '1', cantidad: 1, vencimiento: 46560 }] }]);
  assert.equal(validarColumnasIf(c), null);
  assert.match(validarColumnasIf({ ...c, fecha: [1] }) ?? '', /fechas/);
  assert.match(validarColumnasIf({ ...c, cd: [5] }) ?? '', /cd/);
  assert.match(validarColumnasIf({ ...c, tipo: 'otro' }) ?? '', /tipo/);
});

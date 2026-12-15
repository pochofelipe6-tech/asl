import assert from 'node:assert/strict';
import test from 'node:test';
import { instanteDeFecha, leerConteosExcel } from '../src/shared/activos-excel.ts';
import { resumirActivos } from '../src/shared/activos.ts';

const iso = (ms: number | null) => (ms === null ? null : new Date(ms).toISOString());

test('fechas del Excel en hora de Colombia: número de Excel, DD/MM/AAAA (con a. m./p. m.) y AAAA-MM-DD; sin hora, mediodía', () => {
  assert.equal(iso(instanteDeFecha(46366.35)), '2026-12-10T13:24:00.000Z', '10/12/2026 8:24 a. m. de Colombia');
  assert.equal(iso(instanteDeFecha(46366)), '2026-12-10T17:00:00.000Z', 'solo el día: mediodía');
  assert.equal(iso(instanteDeFecha('10/12/2026')), '2026-12-10T17:00:00.000Z');
  assert.equal(iso(instanteDeFecha('10/12/2026 2:30 p. m.')), '2026-12-10T19:30:00.000Z');
  assert.equal(iso(instanteDeFecha('10/12/2026 12:15 a. m.')), '2026-12-10T05:15:00.000Z');
  assert.equal(iso(instanteDeFecha('2026-12-10T08:00')), '2026-12-10T13:00:00.000Z');
  assert.equal(iso(instanteDeFecha('12/25/2026')), '2026-12-25T17:00:00.000Z', 'mes/día cuando el segundo número no puede ser mes');
  for (const malo of ['31/02/2026', '13/13/2026', 'ayer', '', null, 12, '01/01/1990']) assert.equal(instanteDeFecha(malo), null, String(malo));
});

const TITULOS_FORMS = ['Id', 'Hora de inicio', 'Hora de finalización', 'Correo electrónico', 'Nombre', 'Seleccione el CD',
  'Cantidad de estibas tipo A', 'Cantidad de estibas tipo B', 'Cantidad de estibas tipo C', 'Cantidad de HL pendientes por verter',
  'Cantidad de isotanques vacíos', 'Cantidad de isotanques llenos', 'Necesidad de isotanques',
  'Cantidad de estibas plásticas 330cc x 30', 'Cantidad de estibas plásticas 750cc x 16', 'Cantidad de estibas plásticas 1000cc x 13',
  'Cantidad de estibas plásticas 250cc x 38', 'Cantidad de estibas plásticas 225cc x 38'];

test('el Excel de Microsoft Forms: columnas por el título de la pregunta, fecha de «Hora de finalización» y CD sin importar tildes', () => {
  const l = leerConteosExcel([
    TITULOS_FORMS,
    [1, 46366.3, 46366.35, 'anon', '', 'Montería', 120, 30, 5, 12.5, 2, 1, 0, 40, null, 3, null, 0],
    [2, 46365.6, 46365.61, 'anon', '', 'Cúcuta', '80', '0', '0', '0,5', 0, 0, 1, null, null, null, null, null],
    [null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null],
  ], '2026-12-10');
  assert.deepEqual(l.faltan, []);
  assert.equal(l.conFecha, true);
  assert.equal(l.filasConError, 0, l.errores.join('\n'));
  assert.equal(l.conteos.length, 2, 'la fila vacía no cuenta');
  assert.equal(l.conteos[0].creado_en, '2026-12-10T13:24:00.000Z');
  assert.deepEqual(l.conteos[0].respuestas, {
    cd: 'Monteria', estibas_a: 120, estibas_b: 30, estibas_c: 5, hl_pendientes_verter: 12.5, isotanques_vacios: 2, isotanques_llenos: 1,
    necesidad_isotanques: 0, cajas_330cc_x30: 40, cajas_750cc_x16: null, cajas_1000cc_x13: 3, cajas_250cc_x38: null, cajas_225cc_x38: 0,
  });
  assert.equal(l.conteos[1].respuestas.cd, 'Cucuta');
  assert.equal(l.conteos[1].respuestas.hl_pendientes_verter, 0.5, 'decimal con coma');
  assert.equal(l.desde, '2026-12-09');
  assert.equal(l.hasta, '2026-12-10');
});

test('un Excel armado a mano (nombres cortos, títulos más abajo): las filas con problemas se cuentan con su número y no se guardan', () => {
  const l = leerConteosExcel([
    ['Conteos de la semana'],
    [],
    ['CD', 'Fecha', 'Tipo A', 'Tipo B', 'Tipo C', 'HL pendientes por verter', 'Isotanques vacíos', 'Isotanques llenos', 'Necesidad de isotanques', '330cc x 30'],
    ['La Arenosa', '09/12/2026', 10, 0, 0, 0, 0, 0, 0, 7],
    ['Bogotá', '09/12/2026', 10, 0, 0, 0, 0, 0, 0, 0],
    ['Corozal', '09/12/2026', null, 0, 0, 0, 0, 0, 0, 0],
    ['Galapa', '32/12/2026', 1, 0, 0, 0, 0, 0, 0, 0],
    ['Turbaco', '09/12/2026', -4, 0, 0, 0, 0, 0, 0, 0],
    ['Fonseca', '09/12/2026', 2.5, 0, 0, 0, 0, 0, 0, 0],
  ], '2026-12-10');
  assert.equal(l.conteos.length, 1);
  assert.equal(l.conteos[0].respuestas.cd, 'La Arenosa');
  assert.equal(l.conteos[0].respuestas.cajas_330cc_x30, 7);
  assert.equal(l.conteos[0].respuestas.cajas_750cc_x16, null, 'la columna que no está queda vacía');
  assert.equal(l.filasConError, 5);
  assert.match(l.errores[0], /^Fila 5 \(Bogotá\): el CD «Bogotá» no es de la Regional Norte/);
  assert.match(l.errores[1], /^Fila 6 \(Corozal\): Responde "Cantidad de estibas tipo A"/);
  assert.match(l.errores[2], /^Fila 7 \(Galapa\): la fecha «32\/12\/2026» no es válida/);
  assert.match(l.errores[3], /^Fila 8 \(Turbaco\): .*0 o más/);
  assert.match(l.errores[4], /^Fila 9 \(Fonseca\): .*entero/);
});

test('sin columna de fecha, todos van con el día elegido; de dos filas del mismo CD cuenta la de más abajo', () => {
  const titulos = ['CD', 'Tipo A', 'Tipo B', 'Tipo C', 'HL pendientes por verter', 'Isotanques vacíos', 'Isotanques llenos', 'Necesidad de isotanques'];
  const l = leerConteosExcel([titulos, ['Caucasia', 5, 0, 0, 0, 0, 0, 0], ['Caucasia', 9, 0, 0, 0, 0, 0, 0], ['Riohacha', 1, 0, 0, 0, 0, 0, 0]], '2026-12-08');
  assert.equal(l.conFecha, false);
  assert.deepEqual([l.desde, l.hasta], ['2026-12-08', '2026-12-08']);
  assert.ok(l.conteos.every(c => c.creado_en.startsWith('2026-12-08T17:00:00')));
  const r = resumirActivos(l.conteos);
  assert.equal(r.porCd.get('Caucasia')?.cantidades.estibas_a, 9, 'el último de la lista');
  assert.equal(r.total.estibas_a, 10);
  assert.equal(r.repetidos, 1);
});

test('sin la fila de títulos o sin columnas obligatorias no se lee nada y se dice qué falta', () => {
  assert.deepEqual(leerConteosExcel([['a', 'b'], [1, 2]], '2026-12-10').faltan, ['la fila de títulos (con la columna CD y las cantidades)']);
  const l = leerConteosExcel([['CD', 'Fecha', 'Tipo A', '330cc x 30'], ['Galapa', '10/12/2026', 1, 2]], '2026-12-10');
  assert.deepEqual(l.faltan, ['Tipo B', 'Tipo C', 'HL pendientes por verter', 'Isotanques vacíos', 'Isotanques llenos', 'Necesidad de isotanques']);
  assert.equal(l.conteos.length, 0);
});

test('títulos de Microsoft Forms con punto al final («Cantidad de estibas tipo B.») se reconocen igual', () => {
  const conPunto = TITULOS_FORMS.map((t, i) => (i >= 7 && i <= 12 ? `${t}.` : t));
  const l = leerConteosExcel([conPunto, [1, 46366.3, 46366.35, 'anon', '', 'Montería', 120, 30, 5, 12.5, 2, 1, 0, 40, null, 3, null, 0]], '2026-12-10');
  assert.deepEqual(l.faltan, []);
  assert.equal(l.conteos.length, 1);
  assert.equal(l.conteos[0].respuestas.estibas_b, 30);
  assert.equal(l.conteos[0].respuestas.necesidad_isotanques, 0);
});

test('las estibas plásticas de Microsoft Forms se llaman «cajas plásticas»: también se reconocen', () => {
  const conCajas = TITULOS_FORMS.map(t => t.replace('estibas plásticas', 'cajas plásticas'));
  const l = leerConteosExcel([conCajas, [1, 46366.3, 46366.35, 'anon', '', 'Riohacha', 102, 189, 11, 10, 0, 1, 4, 303, 129, 680, 1707, 38]], '2026-12-10');
  assert.deepEqual(l.faltan, []);
  const r = l.conteos[0].respuestas;
  assert.deepEqual([r.cajas_330cc_x30, r.cajas_750cc_x16, r.cajas_1000cc_x13, r.cajas_250cc_x38, r.cajas_225cc_x38], [303, 129, 680, 1707, 38]);
});

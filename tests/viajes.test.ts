import assert from 'node:assert/strict';
import test from 'node:test';
import { convertirListadoTransitos } from '../src/shared/formato-transitos.ts';
import {
  columnasViajes, entraPorMes, leerVttp, mantenidosDeData, mantenidosQueNoCuenta, transitosDelDia, ubicarVttp, validarColumnasViajes, validarColumnasVttp, columnasVttp,
  viajesDeData, viajesPorDia, vttpPorDia, zlticSinViajes,
} from '../src/shared/viajes.ts';
import type { Viaje } from '../src/shared/viajes.ts';
import { combinarColumnas } from '../src/server/cargas.ts';
import { ESQUEMA_VIAJES } from '../src/shared/viajes.ts';

// 46366 = 10/12/2026 · 46329 = 03/11/2026 · 45336 = 14/02/2024 · 46321 = 26/10/2026.
const DIA = 46366;
const viaje = (entrega: string, salida: number, material = '3617', cdDest = 'AV13', hl = 10): Viaje => ({
  entrega, material, descripcion: '', salida, factura: '', cdOrig: `I${cdDest}`, cdOrigen: 'UN28', almOrig: '', lote: '', cantidad: 1, um: 'UN', pedido: '',
  cdDest, almDest: '', placa: 'SNT278', hl, origen: '', destino: '',
});

test('el Tran de SAP se lee viaje por viaje con las columnas de la hoja DATA', () => {
  const filas = [
    ['', 'FECHA :', '10.12.2026'],
    ['MATERIAL', '', 'DESCRIPCION', '', '', '', 'No ENTREGA', 'POS', 'FECHA S.M.', 'FACTURA', '', 'DESTINO', 'ALM', '', 'Origen', 'LOTE', '', 'CANTIDAD', 'UMB', 'No PEDIDO', 'ALM', 'Destino', 'Placa'],
    [''],
    ['1428', '', 'Poker Lta 330cc X 6', '', '', '', '7701901040', '010', '09.12.2026', '6368499719', '', 'IAG01', 'BA35', '', 'AB01', 'TO', '       5,760.000', '', 'UN', '4107309702', 'AG01', 'AG40', 'PPK435'],
    ['1428', '', 'Poker Lta 330cc X 6', '', '', '', '7701921554', '010', '09.12.2026', '6368513602', '', 'IAG01', 'BA35', '', 'AB01', 'TO', '      92,160.000', '', 'UN', '4107310123', 'AG01', 'AG40', 'LRN502'],
  ];
  const l = convertirListadoTransitos(filas);
  assert.equal(l.viajes?.length, 2);
  const v = l.viajes![0];
  assert.deepEqual([v.entrega, v.material, v.salida, v.factura, v.cdOrig, v.cdOrigen, v.almOrig, v.lote, v.cantidad, v.um, v.pedido, v.cdDest, v.almDest, v.placa],
    ['7701901040', '1428', DIA - 1, '6368499719', 'IAG01', 'BA35', 'AB01', 'TO', 5760, 'UN', '4107309702', 'AG01', 'AG40', 'PPK435']);
  assert.ok(Math.abs(v.hl - 5760 * 330 / 100000) < 1e-9);
  // Los viajes suman lo mismo que el ZLTIC del listado.
  assert.ok(Math.abs(l.viajes!.reduce((a, x) => a + x.hl, 0) - l.valores.reduce((a, x) => a + x.valor, 0)) < 1e-9);
});

test('suma los viajes que la jefa mantiene si salieron en el mes del día o en el anterior', () => {
  const tran = [viaje('8924492209', DIA - 4, '2222', 'AV49', 172.368)];
  const mantenidos = [
    viaje('6110402579', 46329, '3617', 'AV13', 129.276), // 03/11/2026: suma
    viaje('2810323758', 45336, '20469', 'AV48', 0.032), // 2024: no suma
    viaje('7694000270', 46321, '3128', 'BA33', 0.099), // octubre: no suma en diciembre
    viaje('8924492209', DIA - 4, '2222', 'AV49', 172.368), // ya sale en el Tran: no se repite
  ];
  const t = transitosDelDia(DIA, tran, mantenidos);
  assert.deepEqual(t.viajes.map(v => [v.entrega, v.estado]), [['6110402579', 'mantenido'], ['2810323758', 'fuera'], ['7694000270', 'fuera'], ['8924492209', 'tran']]);
  assert.deepEqual(t.zltic, [{ clave: 'AV492222', valor: 172.368 }, { clave: 'AV133617', valor: 129.276 }]);
  assert.equal(entraPorMes(46329, DIA), true);
  assert.equal(entraPorMes(46329, 46388), false); // en enero ya no
  assert.equal(entraPorMes(null, DIA), false);
});

test('los mantenidos son los de DATA que no salen en el Tran de ese día', () => {
  const data = [viaje('1', DIA), viaje('2', DIA), viaje('3', 46329)];
  assert.deepEqual(mantenidosDeData(data, [viaje('1', DIA), viaje('2', DIA)]).map(v => v.entrega), ['3']);
});

test('lee la hoja DATA de la jefa (fila de títulos y filas de viajes)', () => {
  const fila = Array(40).fill(null);
  Object.assign(fila, { 0: 'AV133617', 1: 3617, 2: 'POKER LTA 269CC X 6', 3: 6110402579, 4: 46329, 5: 3638455918, 6: 'IAV13', 7: 'UN28', 8: 'UN01', 9: 'UN', 10: 73872, 11: 'UN', 12: 4306000000, 13: 'AV13', 14: 1340, 15: 'SNT278', 18: 'Itagüí', 19: 'Corozal', 26: 129.276 });
  const v = viajesDeData([['Llave', 'Material'], fila, ['', '', 'Total']]);
  assert.equal(v.length, 1);
  assert.deepEqual([v[0].entrega, v[0].material, v[0].salida, v[0].cdDest, v[0].hl, v[0].origen, v[0].destino], ['6110402579', '3617', 46329, 'AV13', 129.276, 'Itagüí', 'Corozal']);
});

test('reconoce el VTTP de la jefa aunque a la derecha traiga otra tabla con «Entrega»', () => {
  const filas = [
    [null, null, 'Entrega', 'Sec.', 'Transporte', 'Fecha', null, ' Destino', 'Placa', 'Entrega', 'Load'],
    [null, null, 2810323758, '0002', 16003231, 0, null, 'Apartadó', 'SWO522', 8924492209, 20722979],
    [null, null, 6110402579, '0001', 20594284, 46330, null, null, null, null, null],
    [null, null, 6110402579, '0001', 20594284, 46330, null, null, null, null, null],
    [null, null, 'Total', null, null, null, null, null, null, null, null],
  ];
  const u = ubicarVttp(filas)!;
  assert.deepEqual([u.entrega, u.sec, u.transporte], [2, 3, 4]);
  assert.deepEqual(leerVttp(filas, u), [{ entrega: '2810323758', sec: '0002', transporte: '16003231' }, { entrega: '6110402579', sec: '0001', transporte: '20594284' }]);
  // Con los nombres técnicos de SAP y ceros a la izquierda.
  const sap = [['TKNUM', 'TPNUM', 'VBELN'], ['0020594284', '0001', '006110402579']];
  assert.deepEqual(leerVttp(sap, ubicarVttp(sap)!), [{ entrega: '6110402579', sec: '0001', transporte: '20594284' }]);
});

test('el transporte sale del VTTP del día o del último antes, sin cambiar lo que suma', () => {
  const vt = vttpPorDia(columnasVttp(DIA - 1, [{ entrega: '6110402579', sec: '0001', transporte: '20594284' }]));
  const t = transitosDelDia(DIA, [viaje('9', DIA)], [viaje('6110402579', 46329)], vt);
  assert.equal(t.vttp, DIA - 1);
  assert.equal(t.viajes.find(v => v.entrega === '6110402579')?.transporte, '20594284');
  assert.equal(transitosDelDia(DIA - 2, [viaje('9', DIA)], [], vt).vttp, null);
});

test('lo guardado se valida y se junta día por día (el día 0 es la lista de la jefa)', () => {
  const a = columnasViajes(DIA, [viaje('1', DIA), viaje('2', DIA)]);
  assert.equal(validarColumnasViajes(a), null);
  assert.equal(validarColumnasViajes({ ...a, hl: ['x', 1] }), 'La columna hl no es válida.');
  assert.equal(validarColumnasVttp(columnasVttp(DIA, [{ entrega: '1', sec: '', transporte: '2' }])), null);
  const lista = columnasViajes(0, [viaje('6110402579', 46329)]);
  const juntas = combinarColumnas(ESQUEMA_VIAJES, a, a.fecha, lista, lista.fecha) as typeof a;
  const otra = columnasViajes(DIA, [viaje('3', DIA)]);
  const final = combinarColumnas(ESQUEMA_VIAJES, juntas, juntas.fecha, otra, otra.fecha) as typeof a;
  const porDia = viajesPorDia(final);
  assert.deepEqual([...porDia.keys()], [0, DIA]);
  assert.deepEqual(porDia.get(DIA)!.map(v => v.entrega), ['3']);
  assert.deepEqual(porDia.get(0)!.map(v => v.entrega), ['6110402579']);
});

test('al subir un 3.1 salen de la lista los viajes mantenidos a mano que ya no cuenta (28/12/2026, Montería)', () => {
  // La lista: el viaje viejo a Montería (dos productos), uno que sí sigue y uno de 2024 (no suma por el filtro Mes).
  const mant = [viaje('8922240001', 46329, '2224', 'AV39', 23.76), viaje('8922240001', 46329, '2222', 'AV39', 22.81), viaje('A', 46329, '3617', 'AV13', 129.28), viaje('V', 45336, '3617', 'AV13', 50)];
  const tran = [viaje('T1', DIA - 1, '2222', 'AV39', 190.08), viaje('T2', DIA - 1, '3617', 'AV13', 100)];
  // El 3.1: Montería sin el viaje viejo (2224 en 0, 2222 solo con el Tran) y AV13 con el que sigue.
  const llaves = new Map([['AV392224', 0], ['AV392222', 190.08], ['AV133617', 229.28]]);
  assert.deepEqual([...mantenidosQueNoCuenta(DIA, mant, llaves, tran)], ['8922240001']);
  // Sin el Tran de ese día también se ve: el 3.1 trae 0 donde el viaje solo ya suma 23,76.
  assert.deepEqual([...mantenidosQueNoCuenta(DIA, mant, llaves, null)], ['8922240001']);
  // Si el 3.1 sí lo cuenta (o no trae sus llaves), se deja; el redondeo a HL enteros tampoco lo saca.
  assert.equal(mantenidosQueNoCuenta(DIA, mant, new Map([['AV392224', 24], ['AV392222', 213], ['AV133617', 229]]), tran).size, 0);
  assert.equal(mantenidosQueNoCuenta(DIA, mant, new Map(), tran).size, 0);
  // El Tránsito guardado ese día, con el viaje sumado: se le resta y queda como armarlo sin él.
  const guardado = transitosDelDia(DIA, tran, mant).zltic;
  const sin = zlticSinViajes(guardado, DIA, tran, mant, new Set(['8922240001']));
  assert.deepEqual(sin?.map(x => [x.clave, Math.round(x.valor * 100) / 100]), [['AV133617', 229.28], ['AV392222', 190.08]]);
  // Un día en que no sumaba (ya salía en el Tran) no cambia.
  assert.equal(zlticSinViajes(guardado, DIA, [...tran, ...mant.slice(0, 2)], mant, new Set(['8922240001'])), null);
});

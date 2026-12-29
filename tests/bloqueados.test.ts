import assert from 'node:assert/strict';
import test from 'node:test';
import { ALMACEN_POR_DEFECTO, CAUSAS_BLOQUEO, DIAS_SEGUIMIENTO, SIN_MOTIVO, calcularBloqueos, causaDeLista, causasBloqueo, tablaMotivos, nombreTipoAlmacen, tipoAlmacen, conMotivo, filasBloqueos, leerMotivos, motivosUsados, opcionesBloqueos, resumenBloqueos, tablaPorFecha, tablasVsAnterior } from '../src/shared/bloqueados.ts';
import type { FilaBloqueo } from '../src/shared/bloqueados.ts';
import type { ColumnasInventario, FilaInventario } from '../src/shared/inventario.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
const HOY = d('2026-12-22'), AYER = d('2026-12-21');
const fila = (fecha: number, cd: string, alm: string, codigo: string, disponible: number, calidad: number, bloqueado: number): FilaBloqueo =>
  ({ fecha, cd, centro: cd.slice(0, 4).toUpperCase(), alm, codigo, descripcion: `Producto ${codigo}`, disponible, calidad, bloqueado });
const FILAS: FilaBloqueo[] = [
  fila(HOY, 'Riohacha', '3001', 'A', 100, 0, 30),
  fila(HOY, 'Riohacha', '3099', 'A', 0, 5, 10),
  fila(HOY, 'Turbaco', '1001', 'B', 200, 20, 0),
  fila(HOY, 'Turbaco', '1001', 'A', 50, 0, 5),
  fila(HOY, 'Barranquilla', 'AG01', 'A', 1000, 100, 100),
  fila(AYER, 'Riohacha', '3001', 'A', 90, 0, 20),
  fila(AYER, 'Turbaco', '1001', 'B', 210, 10, 0),
  fila(HOY - DIAS_SEGUIMIENTO, 'Turbaco', '1001', 'B', 1, 1, 1),
];

test('el seguimiento diario de un mes no cambia lo del día de corte', () => {
  const todo = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null });
  // Noviembre: solo el día de hace 31 días (el 21/11/2026); las tarjetas y tablas siguen siendo las del 22/12.
  const mes = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null, seguimiento: { desde: d('2026-11-01'), hasta: d('2026-11-30') } });
  assert.deepEqual(mes.diario.map(x => [x.fecha, x.bloqueado]), [[HOY - DIAS_SEGUIMIENTO, 1]]);
  assert.deepEqual({ ...mes, diario: [] }, { ...todo, diario: [] });
});

test('lee las columnas guardadas del inventario y deja fuera las filas en cero', () => {
  const c = {
    tipo: 'inventario', version: 1, fecha: [HOY, HOY, AYER], cd: [0, 1, 0], cds: ['Riohacha', 'Turbaco'], centro: [0, 1, 0], centros: ['AV30', 'AV10'],
    material: [0, 1, 0], materiales: ['16992|NATIVA BR 330 X 30 GUAJIRA', '22269|AZTECA LATA 310CC X6'],
    piso: [10, 0, 0], calidad: [1, 0, 0], bloqueado: [2.5, 0, 0], alm: [0, 1, 0], alms: ['3001', '1001'],
  } as unknown as ColumnasInventario;
  assert.deepEqual(filasBloqueos(c), [{ fecha: HOY, cd: 'Riohacha', centro: 'AV30', alm: '3001', codigo: '16992', descripcion: 'NATIVA BR 330 X 30 GUAJIRA', disponible: 10, calidad: 1, bloqueado: 2.5 }]);
  // Las cargas viejas no traen el almacén.
  const sinAlm = { ...c, alm: undefined, alms: undefined, piso: [1, 1, 1] } as unknown as ColumnasInventario;
  assert.deepEqual(filasBloqueos(sinAlm).map(f => f.alm), ['', '', '']);
});

test('las opciones separan las plantas y traen días y los tipos de almacén (los cuatro siempre)', () => {
  const o = opcionesBloqueos(FILAS);
  assert.deepEqual(o.cds, ['Riohacha', 'Turbaco']);
  assert.deepEqual(o.plantas, ['Barranquilla']);
  assert.deepEqual(o.almacenes, ['01', '22', '23', '99']);
  assert.deepEqual(opcionesBloqueos([...FILAS, fila(HOY, 'Turbaco', '1005', 'A', 1, 0, 0)]).almacenes, ['01', '22', '23', '99', '05']);
  assert.equal(o.dias.at(-1), HOY);
});

test('tarjetas, CD, productos, distribución, almacenes, seguimiento diario y detalle', () => {
  const r = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null });
  // Sin CD elegido, sin plantas (como en Inventario).
  assert.deepEqual(r.tarjetas, { disponible: 350, calidad: 25, bloqueado: 45, total: 420, materiales: 2 });
  assert.deepEqual(r.porCd.map(c => [c.cd, c.total]), [['Turbaco', 275], ['Riohacha', 145]]);
  // Sin condición, los productos son los bloqueados (todos, de mayor a menor).
  assert.deepEqual(r.productos.map(p => [p.codigo, p.valor, p.porCd]), [['A', 45, [{ cd: 'Riohacha', valor: 40 }, { cd: 'Turbaco', valor: 5 }]]]);
  // Por tipo de almacén (01 Producto, 99 PFN), con sus almacenes.
  assert.deepEqual(r.porAlmacen.map(a => [a.tipo, a.valor, a.almacenes.map(x => `${x.alm}:${x.valor}`)]), [['01', 55, ['3001:30', '1001:25']], ['99', 15, ['3099:15']]]);
  // El seguimiento diario: los últimos 31 días (el día de hace 31 días ya no entra).
  assert.deepEqual(r.diario.map(x => [x.fecha, x.bloqueado]), [[AYER, 20], [HOY, 45]]);
  assert.deepEqual(r.detalle.map(x => [x.clave, x.calidad, x.bloqueado, x.almacenes]), [
    ['Riohacha|A', 5, 40, ['3001', '3099']], ['Turbaco|A', 0, 5, ['1001']], ['Turbaco|B', 20, 0, ['1001']],
  ]);

  // Con la condición «Bloqueado»: CD, productos y detalle solo con lo bloqueado; las tarjetas y la dona no cambian.
  const b = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: 'bloqueado' });
  assert.deepEqual(b.tarjetas, r.tarjetas);
  assert.deepEqual(b.porCd.map(c => [c.cd, c.bloqueado, c.disponible, c.total]), [['Riohacha', 40, 0, 40], ['Turbaco', 5, 0, 5]]);
  assert.deepEqual(b.detalle.map(x => [x.clave, x.calidad]), [['Riohacha|A', 0], ['Turbaco|A', 0]]);
  assert.deepEqual(b.distribucion, r.distribucion);

  // Con un tipo de almacén (PFN): la distribución sigue con solo fecha y CD; el seguimiento diario sí lo usa.
  const a = calcularBloqueos(FILAS, { dia: HOY, cds: ['Riohacha'], almacenes: ['99'], condicion: 'calidad' });
  assert.deepEqual(a.tarjetas, { disponible: 0, calidad: 5, bloqueado: 10, total: 15, materiales: 1 });
  assert.deepEqual(a.distribucion, { disponible: 100, calidad: 5, bloqueado: 40, total: 145 });
  assert.deepEqual(a.diario.map(x => x.fecha), [HOY]);
  assert.deepEqual(a.productos.map(p => [p.codigo, p.valor]), [['A', 5]]);

  // Una planta elegida sí cuenta.
  assert.equal(calcularBloqueos(FILAS, { dia: HOY, cds: ['Barranquilla'], almacenes: [], condicion: null }).tarjetas.bloqueado, 100);
});

test('los motivos se guardan por CD y material, sin pisar el otro motivo', () => {
  const vacia = leerMotivos(null);
  assert.deepEqual(vacia, { motivos: {} });
  const l1 = conMotivo(vacia, 'Riohacha|A', 'bloqueo', '  Producto   vencido ', 'Ana', '2026-12-23T10:00:00Z');
  assert.deepEqual(l1.motivos['Riohacha|A'], { bloqueo: 'Producto vencido', calidad: '', usuario: 'Ana', actualizado: '2026-12-23T10:00:00Z' });
  const l2 = conMotivo(l1, 'Riohacha|A', 'calidad', 'Reempaque', 'Luis', '2026-12-23T11:00:00Z');
  assert.equal(l2.motivos['Riohacha|A'].bloqueo, 'Producto vencido');
  assert.equal(l2.motivos['Riohacha|A'].calidad, 'Reempaque');
  // El mismo texto no cambia nada (no se guarda de nuevo).
  assert.equal(conMotivo(l2, 'Riohacha|A', 'calidad', 'Reempaque', 'Otro', 'x'), l2);
  // Vaciar los dos lo quita.
  const l3 = conMotivo(conMotivo(l2, 'Riohacha|A', 'bloqueo', '', 'Ana', 'x'), 'Riohacha|A', 'calidad', ' ', 'Ana', 'x');
  assert.deepEqual(l3.motivos, {});
  // Lo guardado con otra forma se ignora; lo muy largo se recorta.
  assert.deepEqual(leerMotivos({ motivos: { a: 'texto', b: { bloqueo: 5 }, c: { bloqueo: 'x'.repeat(300) } } }).motivos.c.bloqueo.length, 200);
  const usados = conMotivo(conMotivo(l1, 'Turbaco|A', 'bloqueo', 'Avería', 'Ana', 'x'), 'Turbaco|B', 'bloqueo', 'Producto vencido', 'Ana', 'x');
  assert.deepEqual(motivosUsados(usados, 'bloqueo'), ['Producto vencido', 'Avería']);
});

test('Walle resume lo bloqueado del último día con el cambio frente al anterior', () => {
  const inv = (f: FilaBloqueo) => ({ ...f, piso: f.disponible, zexi: { alm: f.alm } }) as unknown as FilaInventario;
  const lineas = resumenBloqueos(FILAS.map(inv));
  assert.equal(lineas[0].texto, 'Bloqueado del 22/12/2026: 45,0 HL (10,7 % del inventario sin plantas; +25,0 HL vs. el día anterior).');
  assert.equal(lineas[0].nivel, 'alerta');
  assert.equal(lineas[1].texto, 'En calidad: 25,0 HL (6,0 %).');
  assert.equal(lineas[2].texto, 'Más bloqueado en Riohacha (40,0 HL); el producto con más: Producto A (45,0 HL).');
  assert.equal(lineas[3].texto, 'En calidad y bloqueado: 70,0 HL (+133 % vs. el día anterior); el CD que más subió: Turbaco (+150 %).');
  assert.equal(lineas[3].nivel, 'alerta');
  assert.deepEqual(resumenBloqueos([]), []);
});

test('las tablas por CD y por SKU: calidad, bloqueado, total y el cambio frente al día anterior', () => {
  const t = tablasVsAnterior(FILAS, { dia: HOY, cds: [], almacenes: [] }, AYER);
  // Sin las plantas; total = calidad + bloqueado; cambio = (hoy − ayer) / ayer.
  assert.deepEqual(t.porCd, [
    { cd: 'Riohacha', calidad: 5, bloqueado: 40, total: 45, antes: 20, cambio: 1.25 },
    { cd: 'Turbaco', calidad: 20, bloqueado: 5, total: 25, antes: 10, cambio: 1.5 },
  ]);
  assert.deepEqual(t.porSku, [
    { codigo: 'A', descripcion: 'Producto A', calidad: 5, bloqueado: 45, total: 50, antes: 20, cambio: 1.5 },
    { codigo: 'B', descripcion: 'Producto B', calidad: 20, bloqueado: 0, total: 20, antes: 10, cambio: 1 },
  ]);
  assert.deepEqual(t.total, { calidad: 25, bloqueado: 45, total: 70, antes: 30, cambio: 40 / 30 });
  // Los almacenes y los CD de los filtros también cuentan; sin día anterior no hay cambio.
  assert.deepEqual(tablasVsAnterior(FILAS, { dia: HOY, cds: [], almacenes: ['99'] }, AYER).porCd, [{ cd: 'Riohacha', calidad: 5, bloqueado: 10, total: 15, antes: 0, cambio: null }]);
  assert.deepEqual(tablasVsAnterior(FILAS, { dia: HOY, cds: ['Riohacha'], almacenes: ['01'] }, AYER).porCd, [{ cd: 'Riohacha', calidad: 0, bloqueado: 30, total: 30, antes: 20, cambio: 0.5 }]);
  assert.deepEqual(tablasVsAnterior(FILAS, { dia: HOY, cds: ['Barranquilla'], almacenes: [] }, null).porCd, [{ cd: 'Barranquilla', calidad: 100, bloqueado: 100, total: 200, antes: null, cambio: null }]);
  // Lo nuevo (ayer en 0) no tiene porcentaje; lo que ayer tenía y hoy no, baja 100 %.
  const otro = [
    { fecha: AYER, cd: 'Galapa', centro: 'AV01', alm: '1001', codigo: 'X', descripcion: 'Producto X', disponible: 0, calidad: 8, bloqueado: 0 },
    { fecha: HOY, cd: 'Galapa', centro: 'AV01', alm: '1001', codigo: 'Y', descripcion: 'Producto Y', disponible: 3, calidad: 0, bloqueado: 4 },
  ];
  const o = tablasVsAnterior(otro, { dia: HOY, cds: [], almacenes: [] }, AYER);
  assert.deepEqual(o.porSku.map(x => [x.codigo, x.descripcion, x.total, x.antes, x.cambio]), [['Y', 'Producto Y', 4, 0, null], ['X', 'Producto X', 0, 8, -1]]);
  assert.deepEqual(o.porCd.map(x => [x.cd, x.total, x.antes, x.cambio]), [['Galapa', 4, 8, -0.5]]);
});

test('tabla por CD y fecha: calidad + bloqueado de cada día, sin plantas, de mayor a menor por la suma; con almacén y SKU', () => {
  const t = tablaPorFecha(FILAS, { cds: [], almacenes: [] }, [AYER, HOY]);
  assert.deepEqual(t, { dias: [AYER, HOY], filas: [{ cd: 'Riohacha', valores: [20, 45] }, { cd: 'Turbaco', valores: [10, 25] }], total: [30, 70] });
  // Un CD sin nada un día queda en 0 ese día; los días que no están en la lista no cuentan.
  assert.deepEqual(tablaPorFecha(FILAS, { cds: [], almacenes: ['99'] }, [AYER, HOY]).filas, [{ cd: 'Riohacha', valores: [0, 15] }]);
  assert.deepEqual(tablaPorFecha(FILAS, { cds: [], almacenes: [], skus: ['B'] }, [AYER, HOY]).filas, [{ cd: 'Turbaco', valores: [10, 20] }]);
  assert.deepEqual(tablaPorFecha(FILAS, { cds: ['Barranquilla'], almacenes: [] }, [HOY]).filas, [{ cd: 'Barranquilla', valores: [200] }]);
});

test('filtro de SKU: la lista de SKU con su descripción y, con unos elegidos, toda la página y las tablas solo con ellos', () => {
  assert.deepEqual(opcionesBloqueos(FILAS).skus, [{ codigo: 'A', descripcion: 'Producto A' }, { codigo: 'B', descripcion: 'Producto B' }]);
  const r = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null, skus: ['B'] });
  assert.deepEqual(r.tarjetas, { disponible: 200, calidad: 20, bloqueado: 0, total: 220, materiales: 1 });
  assert.deepEqual(r.detalle.map(x => x.clave), ['Turbaco|B']);
  assert.deepEqual(r.distribucion, { disponible: 200, calidad: 20, bloqueado: 0, total: 220 });
  // Sin SKU elegidos (o sin dar el filtro): todos.
  assert.deepEqual(calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null, skus: [] }).tarjetas, calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null }).tarjetas);
  const t = tablasVsAnterior(FILAS, { dia: HOY, cds: [], almacenes: [], skus: ['A'] }, AYER);
  assert.deepEqual(t.porCd, [
    { cd: 'Riohacha', calidad: 5, bloqueado: 40, total: 45, antes: 20, cambio: 1.25 },
    { cd: 'Turbaco', calidad: 0, bloqueado: 5, total: 5, antes: 0, cambio: null },
  ]);
  assert.deepEqual(t.porSku.map(x => x.codigo), ['A']);
});

test('tipo de almacén: solo 01 es Producto; 22 Envase, 23 Multiempaque, 99 PFN; 28 aparte; sin almacén, Producto', () => {
  assert.deepEqual(['4101', 'AG28', '4122', '4123', '4199', '', '1005'].map(tipoAlmacen), ['01', '28', '22', '23', '99', '01', '05']);
  assert.deepEqual(['01', '22', '23', '99', '05'].map(nombreTipoAlmacen), ['Producto', 'Envase', 'Multiempaque', 'PFN', 'Otros (terminan en 05)']);
  assert.equal(ALMACEN_POR_DEFECTO, '01');
});

test('causas de bloqueo: HL bloqueados por causa de la lista (otro texto cuenta en Otros) y por CD; sin motivo al final', () => {
  const det = (cd: string, codigo: string, bloqueado: number, calidad = 0) => ({ clave: `${cd}|${codigo}`, cd, codigo, descripcion: `Producto ${codigo}`, almacenes: ['1001'], calidad, bloqueado });
  const detalle = [det('Galapa', 'A', 50), det('Galapa', 'B', 5), det('Cúcuta', 'A', 20), det('Cúcuta', 'C', 30), det('Galapa', 'D', 0, 9), det('Turbaco', 'E', 100)];
  const motivos = { motivos: {
    'Galapa|A': { bloqueo: 'Avería', calidad: '', usuario: 'x', actualizado: '' },
    'Cúcuta|A': { bloqueo: '  avería ', calidad: '', usuario: 'x', actualizado: '' },
    'Cúcuta|C': { bloqueo: 'Vencido', calidad: '', usuario: 'x', actualizado: '' },
    'Galapa|D': { bloqueo: 'No cuenta: no tiene bloqueado', calidad: '', usuario: 'x', actualizado: '' },
    'Turbaco|E': { bloqueo: '', calidad: 'Reempaque', usuario: 'x', actualizado: '' },
  } };
  const r = causasBloqueo(detalle, motivos);
  assert.equal(r.total, 205);
  assert.equal(r.skus, 5);
  assert.deepEqual(r.causas.map(c => [c.causa, c.sinMotivo, c.hl, c.skus, c.porCd.map(x => `${x.cd}:${x.hl}:${x.skus}`)]), [
    ['Averías', false, 70, 2, ['Galapa:50:1', 'Cúcuta:20:1']],
    ['Otros', false, 30, 1, ['Cúcuta:30:1']],
    [SIN_MOTIVO, true, 105, 2, ['Turbaco:100:1', 'Galapa:5:1']],
  ]);
  assert.deepEqual(causasBloqueo([], motivos), { causas: [], total: 0, skus: 0 });
});

test('causas de bloqueo: un motivo escrito antes como «averias» sale con el nombre de la lista («Averías»)', () => {
  const det = { clave: 'Galapa|A', cd: 'Galapa', codigo: 'A', descripcion: 'Producto A', almacenes: ['1001'], calidad: 0, bloqueado: 7 };
  const r = causasBloqueo([det], { motivos: { 'Galapa|A': { bloqueo: 'averias', calidad: '', usuario: 'x', actualizado: '' } } });
  assert.deepEqual(r.causas.map(c => [c.causa, c.hl]), [['Averías', 7]]);
  assert.deepEqual(CAUSAS_BLOQUEO, ['Averías', 'Rentas', 'Nativa', 'Calidad', 'Otros', 'Obsolescencia']);
});

test('causa de la lista: sin importar tildes, mayúsculas ni una o dos letras («Obsolesencia»); otro texto no es de la lista', () => {
  assert.deepEqual(['Averias', ' AVERÍAS ', 'Obsolesencia', 'obsolescencia', 'Renta', 'otro', 'nativa', 'Producto vencido', '', 'Calidá'].map(causaDeLista),
    ['Averías', 'Averías', 'Obsolescencia', 'Obsolescencia', 'Rentas', 'Otros', 'Nativa', null, null, 'Calidad']);
});

test('tabla de motivos: por CD, calidad, bloqueado, total y, en cada causa, lo bloqueado y lo en calidad de ese motivo', () => {
  const det = (cd: string, codigo: string, calidad: number, bloqueado: number) => ({ clave: `${cd}|${codigo}`, cd, codigo, descripcion: '', almacenes: ['4101'], calidad, bloqueado });
  const m = (bloqueo: string, calidad = '') => ({ bloqueo, calidad, usuario: 'x', actualizado: '' });
  const t = tablaMotivos(
    [det('Apartadó', 'A', 200, 100), det('Apartadó', 'B', 0, 70), det('Apartadó', 'C', 0, 30), det('Apartadó', 'D', 0, 5), det('Galapa', 'A', 10, 0), det('Galapa', 'E', 0, 0)],
    { motivos: { 'Apartadó|A': m('Averias'), 'Apartadó|B': m('Obsolesencia'), 'Apartadó|C': m('Producto vencido'), 'Galapa|A': m('Rentas') } },
  );
  // Columnas: Averías, Rentas, Nativa, Calidad, Otros, Obsolescencia. Lo en calidad sin motivo de calidad va a «Sin motivo».
  assert.deepEqual(t.filas.map(f => [f.cd, f.calidad, f.bloqueado, f.total, f.porCausa, f.sinMotivo]), [
    ['Apartadó', 200, 205, 405, [100, 0, 0, 0, 30, 70], 205],
    ['Galapa', 10, 0, 10, [0, 0, 0, 0, 0, 0], 10],
  ]);
  assert.deepEqual([t.total.calidad, t.total.bloqueado, t.total.total, t.total.porCausa, t.total.sinMotivo], [210, 205, 415, [100, 0, 0, 0, 30, 70], 215]);

  // Con motivo de calidad: se suma a su causa junto con lo bloqueado; cada fila de motivos suma el total.
  const c = tablaMotivos(
    [det('Apartadó', 'A', 200, 100), det('Apartadó', 'B', 0, 70), det('Apartadó', 'G', 40, 0), det('Galapa', 'A', 10, 0), det('Galapa', 'F', 6, 0)],
    { motivos: { 'Apartadó|A': m('Averias', 'Rentas'), 'Apartadó|G': m('', 'averías'), 'Galapa|A': m('', 'calidá') } },
  );
  assert.deepEqual(c.filas.map(f => [f.cd, f.calidad, f.bloqueado, f.porCausa, f.sinMotivo]), [
    ['Apartadó', 240, 170, [140, 200, 0, 0, 0, 0], 70],
    ['Galapa', 16, 0, [0, 0, 0, 10, 0, 0], 6],
  ]);
  for (const f of [...c.filas, c.total]) assert.equal(f.porCausa.reduce((a, b) => a + b, 0) + f.sinMotivo, f.total);
});

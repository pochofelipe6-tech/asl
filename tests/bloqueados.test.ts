import assert from 'node:assert/strict';
import test from 'node:test';
import { DIAS_SEGUIMIENTO, calcularBloqueos, conMotivo, filasBloqueos, leerMotivos, motivosUsados, opcionesBloqueos, resumenBloqueos } from '../src/shared/bloqueados.ts';
import type { FilaBloqueo } from '../src/shared/bloqueados.ts';
import type { ColumnasInventario, FilaInventario } from '../src/shared/inventario.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
const HOY = d('2026-12-22'), AYER = d('2026-12-21');
const fila = (fecha: number, cd: string, alm: string, codigo: string, disponible: number, calidad: number, bloqueado: number): FilaBloqueo =>
  ({ fecha, cd, centro: cd.slice(0, 4).toUpperCase(), alm, codigo, descripcion: `Producto ${codigo}`, disponible, calidad, bloqueado });
const FILAS: FilaBloqueo[] = [
  fila(HOY, 'Riohacha', '3001', 'A', 100, 0, 30),
  fila(HOY, 'Riohacha', '3002', 'A', 0, 5, 10),
  fila(HOY, 'Turbaco', '1001', 'B', 200, 20, 0),
  fila(HOY, 'Turbaco', '1001', 'A', 50, 0, 5),
  fila(HOY, 'Barranquilla', 'AG01', 'A', 1000, 100, 100),
  fila(AYER, 'Riohacha', '3001', 'A', 90, 0, 20),
  fila(AYER, 'Turbaco', '1001', 'B', 210, 10, 0),
  fila(HOY - DIAS_SEGUIMIENTO, 'Turbaco', '1001', 'B', 1, 1, 1),
];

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

test('las opciones separan las plantas y traen días y almacenes', () => {
  const o = opcionesBloqueos(FILAS);
  assert.deepEqual(o.cds, ['Riohacha', 'Turbaco']);
  assert.deepEqual(o.plantas, ['Barranquilla']);
  assert.deepEqual(o.almacenes, ['1001', '3001', '3002', 'AG01']);
  assert.equal(o.dias.at(-1), HOY);
});

test('tarjetas, CD, productos, distribución, almacenes, seguimiento diario y detalle', () => {
  const r = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: null });
  // Sin CD elegido, sin plantas (como en Inventario).
  assert.deepEqual(r.tarjetas, { disponible: 350, calidad: 25, bloqueado: 45, total: 420, materiales: 2 });
  assert.deepEqual(r.porCd.map(c => [c.cd, c.total]), [['Turbaco', 275], ['Riohacha', 145]]);
  // Sin condición, los productos son los bloqueados (todos, de mayor a menor).
  assert.deepEqual(r.productos.map(p => [p.codigo, p.valor, p.porCd]), [['A', 45, [{ cd: 'Riohacha', valor: 40 }, { cd: 'Turbaco', valor: 5 }]]]);
  assert.deepEqual(r.porAlmacen.map(a => [a.alm, a.valor]), [['3001', 30], ['1001', 25], ['3002', 15]]);
  // El seguimiento diario: los últimos 31 días (el día de hace 31 días ya no entra).
  assert.deepEqual(r.diario.map(x => [x.fecha, x.bloqueado]), [[AYER, 20], [HOY, 45]]);
  assert.deepEqual(r.detalle.map(x => [x.clave, x.calidad, x.bloqueado, x.almacenes]), [
    ['Riohacha|A', 5, 40, ['3001', '3002']], ['Turbaco|A', 0, 5, ['1001']], ['Turbaco|B', 20, 0, ['1001']],
  ]);

  // Con la condición «Bloqueado»: CD, productos y detalle solo con lo bloqueado; las tarjetas y la dona no cambian.
  const b = calcularBloqueos(FILAS, { dia: HOY, cds: [], almacenes: [], condicion: 'bloqueado' });
  assert.deepEqual(b.tarjetas, r.tarjetas);
  assert.deepEqual(b.porCd.map(c => [c.cd, c.bloqueado, c.disponible, c.total]), [['Riohacha', 40, 0, 40], ['Turbaco', 5, 0, 5]]);
  assert.deepEqual(b.detalle.map(x => [x.clave, x.calidad]), [['Riohacha|A', 0], ['Turbaco|A', 0]]);
  assert.deepEqual(b.distribucion, r.distribucion);

  // Con un almacén: la distribución sigue con solo fecha y CD; el seguimiento diario sí lo usa.
  const a = calcularBloqueos(FILAS, { dia: HOY, cds: ['Riohacha'], almacenes: ['3002'], condicion: 'calidad' });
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
  assert.deepEqual(resumenBloqueos([]), []);
});

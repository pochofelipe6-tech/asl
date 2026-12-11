import assert from 'node:assert/strict';
import test from 'node:test';
import { conPendiente, datosAlta, estaPendiente, leerListaPendientes, sinPendientes } from '../src/shared/sku-pendientes.ts';
import type { NuevoPendiente } from '../src/shared/sku-pendientes.ts';

const nuevo = (material: string, extra: Partial<NuevoPendiente> = {}): NuevoPendiente => ({
  material, descripcion: `Producto ${material}`, datos: {}, archivo: 'ZEXI 11 Plantas.xlsx', dia: 46367, de: 'plantas', filas: 2, ...extra,
});

test('SKU pendientes: dejar para después agrega el producto una sola vez y conserva la fecha de la primera vez', () => {
  let lista = leerListaPendientes(null);
  assert.deepEqual(lista, { pendientes: [] });
  lista = conPendiente(lista, nuevo('23709', { datos: { linea: 'Cervezas', factor: 6, cc: 330 } }), '2026-12-11T10:00:00.000Z');
  assert.equal(lista.pendientes.length, 1);
  assert.equal(lista.pendientes[0].desde, '2026-12-11T10:00:00.000Z');
  // Otra carga del mismo producto (con espacios): no se repite, queda con la última carga y suma lo llenado.
  const otra = conPendiente(lista, nuevo(' 23709 ', { archivo: 'ZEXI 12.xlsx', dia: 46368, de: 'inventario', filas: 5, datos: { canal: 'Tradicional', factor: 0 }, unir: true }), '2026-12-12T09:00:00.000Z');
  assert.equal(otra.pendientes.length, 1);
  const x = otra.pendientes[0];
  assert.equal(x.material, '23709');
  assert.equal(x.desde, '2026-12-11T10:00:00.000Z');
  assert.equal(x.ultima, '2026-12-12T09:00:00.000Z');
  assert.equal(x.archivo, 'ZEXI 12.xlsx');
  assert.equal(x.de, 'inventario');
  // El factor 0 no vale: se queda el 6 de antes.
  assert.deepEqual(x.datos, { linea: 'Cervezas', factor: 6, cc: 330, canal: 'Tradicional' });
  assert.ok(!('unir' in x));
  // Sin unir (el formulario partió de lo guardado), lo llenado reemplaza: un dato borrado queda borrado.
  assert.deepEqual(conPendiente(otra, nuevo('23709', { datos: { linea: 'Cervezas', factor: 6, canal: '' } }), 'c').pendientes[0].datos, { linea: 'Cervezas', factor: 6 });
  // No cambia la lista que recibe.
  assert.equal(lista.pendientes[0].archivo, 'ZEXI 11 Plantas.xlsx');
  assert.ok(estaPendiente(otra, '23709'));
  assert.ok(!estaPendiente(otra, '23710'));
  assert.throws(() => conPendiente(lista, nuevo('  '), '2026-12-12T09:00:00.000Z'));
});

test('SKU pendientes: quitar y leer lo guardado descarta lo repetido y lo que no se entiende', () => {
  let lista = conPendiente({ pendientes: [] }, nuevo('1'), 'a');
  lista = conPendiente(lista, nuevo('2'), 'b');
  assert.deepEqual(sinPendientes(lista, ['1']).pendientes.map(x => x.material), ['2']);
  assert.deepEqual(sinPendientes(lista, []).pendientes.length, 2);
  const leida = leerListaPendientes({
    pendientes: [
      { material: 23709, descripcion: 'PILSENER', datos: { linea: 'Ron', categoria: '  Core ', factor: -1, cc: 330, canal: 7 }, dia: 1.5, de: 'otro', filas: 'x', desde: 'd' },
      { material: '23709', descripcion: 'repetido' },
      { material: '' }, null, 'texto',
    ],
  });
  assert.equal(leida.pendientes.length, 1);
  assert.deepEqual(leida.pendientes[0], {
    material: '23709', descripcion: 'PILSENER', datos: { categoria: 'Core', cc: 330, canal: '7' }, archivo: '', dia: null, de: 'inventario', filas: 0, desde: 'd', ultima: 'd',
  });
  assert.deepEqual(leerListaPendientes({ pendientes: 'no' }), { pendientes: [] });
  assert.deepEqual(datosAlta({ linea: 'Maltas', empaque: '', clase: 'Latas' }), { linea: 'Maltas', clase: 'Latas' });
});

import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { rutasHojasManuales } from '../src/server/hojas-manuales.ts';

test('el libro se puede pedir hoja por hoja: la lista sin datos y cada hoja con los suyos', async () => {
  const fecha = new Date('2026-12-10T18:01:48.870Z');
  const guardadas = [{ id: 'transitos:hoja:San Andrés', version: 2, usuario_nombre: 'Prueba', actualizado_en: fecha, datos: '{"nombre":"San Andrés"}' }, { id: 'transitos:libro', version: 1, usuario_nombre: 'Prueba', actualizado_en: fecha, datos: '{"hojas":[]}' }];
  const consulta = async (sql: string, p: unknown[] = []) => {
    if (!/^\s*select id/.test(sql)) return { rows: [] };
    const filas = guardadas.filter(x => (sql.includes('starts_with') ? x.id.startsWith(String(p[0])) : x.id === p[0]));
    return { rows: sql.includes('datos::text') ? filas : filas.map(({ datos: _d, ...x }) => x) };
  };
  const app = express();
  app.use('/hojas', rutasHojasManuales({ query: consulta, connect: async () => ({ query: consulta, release: () => undefined }) } as never, () => ({ sub: 'u1', nombre: 'Prueba' })));
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  const url = `http://127.0.0.1:${(server.address() as { port: number }).port}/hojas`;
  try {
    const lista = await (await fetch(`${url}?prefijo=transitos:&lista=1`)).json();
    assert.deepEqual(lista.hojas, guardadas.map(({ datos: _d, ...x }) => ({ ...x, actualizado_en: fecha.toISOString() })));
    const hoja = await (await fetch(`${url}/${encodeURIComponent('transitos:hoja:San Andrés')}`)).json();
    assert.deepEqual(hoja, { ...lista.hojas[0], datos: { nombre: 'San Andrés' } });
    assert.equal((await fetch(`${url}/${encodeURIComponent('transitos:hoja:Otra')}`)).status, 404);
    // Sin «lista», como antes: todas con sus datos (así la piden los SKU pendientes).
    const todas = await (await fetch(`${url}?prefijo=transitos:`)).json();
    assert.deepEqual(todas.hojas.map((h: { id: string; datos: unknown }) => [h.id, h.datos]), [['transitos:hoja:San Andrés', { nombre: 'San Andrés' }], ['transitos:libro', { hojas: [] }]]);
  } finally { server.close(); }
});

import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import type pg from 'pg';
import { FORMULARIOS, normalizarRespuestas, preguntasDe, textoRespuesta, ultimoPorCd } from '../src/shared/formularios.ts';
import { rutasFormularios } from '../src/server/formularios.ts';

const formulario = FORMULARIOS[0];
const completas = {
  cd: 'Galapa', estibas_a: '12', estibas_b: '0', estibas_c: 3,
  hl_pendientes_verter: '2,5', isotanques_vacios: '4', isotanques_llenos: '1', necesidad_isotanques: '6',
};

test('el formulario conserva las 13 preguntas del Microsoft Form con claves únicas', () => {
  const ids = preguntasDe(formulario).map(p => p.id);
  assert.equal(ids.length, 13);
  assert.equal(new Set(ids).size, ids.length);
  assert.deepEqual(formulario.secciones.map(s => s.titulo), ['Centro De Distribución', 'Información de estibas', 'Información de HL bloqueados', 'Información de estibas plásticas']);
});

test('las 5 preguntas de la sección de estibas plásticas piden cajas, como el Microsoft Form (la app las divide)', () => {
  assert.deepEqual(formulario.secciones[3].preguntas.map(p => p.titulo), [
    'Cantidad de cajas plásticas 330cc x 30', 'Cantidad de cajas plásticas 750cc x 16', 'Cantidad de cajas plásticas 1000cc x 13',
    'Cantidad de cajas plásticas 250cc x 38', 'Cantidad de cajas plásticas 225cc x 38',
  ]);
});

test('normaliza números, acepta coma decimal en HL y deja vacías las cajas opcionales', () => {
  const r = normalizarRespuestas(formulario, { ...completas, cajas_330cc_x30: ' 40 ', extra: 'se ignora' });
  assert.equal(r.cd, 'Galapa');
  assert.equal(r.estibas_a, 12);
  assert.equal(r.hl_pendientes_verter, 2.5);
  assert.equal(r.cajas_330cc_x30, 40);
  assert.equal(r.cajas_750cc_x16, null);
  assert.equal('extra' in r, false);
});

test('rechaza respuestas incompletas o fuera de las reglas', () => {
  const sin = (clave: string) => Object.fromEntries(Object.entries(completas).filter(([k]) => k !== clave));
  assert.throws(() => normalizarRespuestas(formulario, sin('cd')), /Seleccione el CD/);
  assert.throws(() => normalizarRespuestas(formulario, sin('estibas_b')), /estibas tipo B/);
  assert.throws(() => normalizarRespuestas(formulario, { ...completas, cd: 'Bogota' }), /no es válida/);
  assert.throws(() => normalizarRespuestas(formulario, { ...completas, estibas_a: '1.5' }), /entero/);
  assert.throws(() => normalizarRespuestas(formulario, { ...completas, isotanques_vacios: '-1' }), /0 o más/);
  assert.throws(() => normalizarRespuestas(formulario, { ...completas, estibas_c: '12abc' }), /número/);
  assert.throws(() => normalizarRespuestas(formulario, { ...completas, cajas_225cc_x38: '2e3' }), /número/);
  assert.throws(() => normalizarRespuestas(formulario, null), /no son válidas/);
});

test('el resumen toma el último reporte de cada CD sin sumar reportes repetidos', () => {
  const r = (id: string, cd: unknown, creado_en: string) => ({ id, creado_en, respuestas: { cd } });
  const registros = [
    r('3', 'Galapa', '2026-11-22T15:00:00Z'),
    r('2', 'Galapa', '2026-11-20T15:00:00Z'),
    r('1', 'Monteria', '2026-11-21T10:00:00Z'),
    r('0', null, '2026-11-23T10:00:00Z'),
  ];
  const actuales = ultimoPorCd(registros);
  assert.deepEqual([...actuales.keys()].sort(), ['Galapa', 'Monteria']);
  assert.equal(actuales.get('Galapa')?.id, '3');
  // Con fecha de corte, el reporte posterior no cuenta y manda el anterior.
  const alCorte = ultimoPorCd(registros, new Date('2026-11-21T00:00:00Z'));
  assert.equal(alCorte.get('Galapa')?.id, '2');
  assert.equal(alCorte.has('Monteria'), false);
  // Con fecha de inicio solo cuentan los reportes de ese día: el de Galapa del 20 queda por fuera el 22.
  const delDia22 = ultimoPorCd(registros, new Date('2026-11-23T00:00:00Z'), new Date('2026-11-22T00:00:00Z'));
  assert.deepEqual([...delDia22.keys()], ['Galapa']);
  assert.equal(delDia22.get('Galapa')?.id, '3');
  assert.equal(ultimoPorCd(registros, new Date('2026-11-21T00:00:00Z'), new Date('2026-11-20T00:00:00Z')).get('Galapa')?.id, '2');
});

test('cada parte con varias cantidades tiene nombres cortos para los encabezados', () => {
  for (const seccion of formulario.secciones) for (const p of seccion.preguntas) assert.ok(p.corto || p.titulo.length <= 30, p.id);
});

test('muestra los valores en formato colombiano', () => {
  assert.equal(textoRespuesta(1234.5), '1.234,5');
  assert.equal(textoRespuesta(null), '');
  assert.equal(textoRespuesta('2026-11-23'), '23/11/2026');
});

test('la API exige sesión, valida y guarda la respuesta con el usuario', async () => {
  const guardadas: unknown[][] = [];
  const pool = {
    query: async (sql: string, params: unknown[]) => {
      if (sql.includes('insert into')) {
        guardadas.push(params);
        return { rows: [{ id: 'r1', usuario_nombre: params[3], creado_en: new Date('2026-11-23T15:00:00Z'), respuestas: JSON.parse(String(params[1])) }] };
      }
      return { rows: guardadas.map(p => ({ id: 'r1', usuario_nombre: p[3], creado_en: new Date('2026-11-23T15:00:00Z'), respuestas: JSON.parse(String(p[1])) })) };
    },
  } as unknown as pg.Pool;
  const app = express();
  app.use(express.json());
  app.use('/api/formularios', rutasFormularios(pool, req => req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null));
  const server = app.listen(0);
  await new Promise<void>(resolve => server.once('listening', resolve));
  try {
    const url = `http://localhost:${(server.address() as { port: number }).port}/api/formularios`;
    const headers = { 'x-test-user': '1', 'Content-Type': 'application/json' };
    const post = (body: unknown) => fetch(`${url}/respuestas`, { method: 'POST', headers, body: JSON.stringify(body) });

    assert.equal((await fetch(`${url}/respuestas?formulario=${formulario.id}`)).status, 401);
    assert.equal((await fetch(`${url}/respuestas?formulario=otro`, { headers })).status, 404);
    assert.equal((await post({ formulario: formulario.id, respuestas: { cd: 'Galapa' } })).status, 400);
    assert.equal(guardadas.length, 0);

    const creada = await post({ formulario: formulario.id, respuestas: completas });
    assert.equal(creada.status, 201);
    assert.deepEqual(guardadas[0].slice(2), ['u1', 'Operador']);
    assert.equal(JSON.parse(String(guardadas[0][1])).hl_pendientes_verter, 2.5);

    const lista = await (await fetch(`${url}/respuestas?formulario=${formulario.id}`, { headers })).json();
    assert.equal(lista.respuestas.length, 1);
    assert.equal(lista.respuestas[0].respuestas.cd, 'Galapa');
    assert.equal(lista.truncado, false);
  } finally {
    server.close();
  }
});

test('editar y eliminar: cualquier usuario con sesión, siempre con las mismas reglas del formulario', async () => {
  // Base en memoria: una respuesta de u1 y otra de u2.
  const filas = new Map<string, { id: string; formulario: string; usuario_id: string; usuario_nombre: string; creado_en: Date; respuestas: Record<string, unknown> }>();
  const id1 = '11111111-1111-4111-8111-111111111111';
  const id2 = '22222222-2222-4222-8222-222222222222';
  filas.set(id1, { id: id1, formulario: formulario.id, usuario_id: 'u1', usuario_nombre: 'Operador', creado_en: new Date('2026-11-23T15:00:00Z'), respuestas: normalizarRespuestas(formulario, completas) });
  filas.set(id2, { id: id2, formulario: formulario.id, usuario_id: 'u2', usuario_nombre: 'Otro', creado_en: new Date('2026-11-23T16:00:00Z'), respuestas: normalizarRespuestas(formulario, { ...completas, cd: 'Monteria' }) });
  const pool = {
    query: async (sql: string, params: unknown[] = []) => {
      if (sql.startsWith('select id, formulario from')) { const f = filas.get(String(params[0])); return { rows: f ? [f] : [] }; }
      if (sql.startsWith('update')) {
        const f = filas.get(String(params[0]))!;
        f.respuestas = JSON.parse(String(params[1]));
        return { rows: [{ id: f.id, usuario_nombre: f.usuario_nombre, creado_en: f.creado_en, respuestas: f.respuestas }] };
      }
      if (sql.startsWith('delete')) { filas.delete(String(params[0])); return { rows: [] }; }
      return { rows: [...filas.values()] };
    },
  } as unknown as pg.Pool;
  const app = express();
  app.use(express.json());
  app.use('/api/formularios', rutasFormularios(pool, req => {
    const quien = req.get('x-test-user');
    return quien ? { sub: quien, nombre: quien } : null;
  }));
  const server = app.listen(0);
  await new Promise<void>(resolve => server.once('listening', resolve));
  try {
    const url = `http://localhost:${(server.address() as { port: number }).port}/api/formularios/respuestas`;
    const como = (usuario: string) => ({ 'x-test-user': usuario, 'Content-Type': 'application/json' });
    const editar = (id: string, headers: Record<string, string>, respuestas: unknown) => fetch(`${url}/${id}`, { method: 'PUT', headers, body: JSON.stringify({ respuestas }) });

    // Sin sesión no se puede cambiar nada.
    assert.equal((await editar(id1, { 'Content-Type': 'application/json' }, completas)).status, 401);
    // u1 puede editar el reporte que registró u2.
    const ajena = await editar(id2, como('u1'), { ...completas, cd: 'Monteria', estibas_b: '7' });
    assert.equal(ajena.status, 200);
    assert.equal(filas.get(id2)!.respuestas.estibas_b, 7);

    assert.equal((await editar(id1, como('u1'), { ...completas, estibas_a: '-3' })).status, 400);
    assert.equal((await editar('no-es-un-id', como('u1'), completas)).status, 404);
    const editada = await editar(id1, como('u1'), { ...completas, estibas_a: '99' });
    assert.equal(editada.status, 200);
    assert.equal((await editada.json()).respuesta.respuestas.estibas_a, 99);
    assert.equal(filas.get(id1)!.creado_en.toISOString(), '2026-11-23T15:00:00.000Z');

    // u1 puede eliminar el reporte de u2; si ya no existe, responde 404.
    assert.equal((await fetch(`${url}/${id2}`, { method: 'DELETE', headers: como('u1') })).status, 204);
    assert.equal(filas.has(id2), false);
    assert.equal((await fetch(`${url}/${id2}`, { method: 'DELETE', headers: como('u1') })).status, 404);
  } finally {
    server.close();
  }
});

test('la plantilla de Estibas certificadas: guarda varios envíos de una vez, todos o ninguno', async () => {
  const guardadas: unknown[][] = [];
  const pool = {
    query: async (sql: string, params: unknown[]) => {
      if (sql.includes('insert into')) guardadas.push(params);
      return { rows: [] };
    },
  } as unknown as pg.Pool;
  const app = express();
  app.use(express.json());
  app.use('/api/formularios', rutasFormularios(pool, req => req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null));
  const server = app.listen(0);
  await new Promise<void>(resolve => server.once('listening', resolve));
  try {
    const url = `http://localhost:${(server.address() as { port: number }).port}/api/formularios/respuestas/varias`;
    const post = (body: unknown, conSesion = true) => fetch(url, {
      method: 'POST', headers: { ...(conSesion ? { 'x-test-user': '1' } : {}), 'Content-Type': 'application/json' }, body: JSON.stringify(body),
    });
    const envio = { cd: 'Galapa', referencia: 'Envase Marron 330R', estibas: 20, destino: 'Planta Palmar', placa: 'ABC123', fecha: '2026-12-22' };
    assert.equal((await post({ formulario: 'estibas-certificadas', respuestas: [envio] }, false)).status, 401);
    assert.equal((await post({ formulario: 'otro', respuestas: [envio] })).status, 404);
    assert.equal((await post({ formulario: 'estibas-certificadas', respuestas: [] })).status, 400);
    // Una que no vale (sin placa): no se guarda ninguna y se dice cuál.
    const mala = await post({ formulario: 'estibas-certificadas', respuestas: [envio, { ...envio, placa: '' }] });
    assert.equal(mala.status, 400);
    assert.match((await mala.json()).error, /^Respuesta 2: .*placa/);
    assert.equal(guardadas.length, 0);

    const bien = await post({ formulario: 'estibas-certificadas', respuestas: [envio, { ...envio, estibas: '7', destino: 'Planta Barranquilla' }] });
    assert.equal(bien.status, 201);
    assert.deepEqual(await bien.json(), { guardadas: 2 });
    assert.equal(guardadas.length, 1);
    assert.deepEqual(guardadas[0].slice(2), ['u1', 'Operador (plantilla)']);
    const filas = JSON.parse(String(guardadas[0][1])) as { respuestas: Record<string, unknown> }[];
    assert.deepEqual(filas.map(f => [f.respuestas.estibas, f.respuestas.destino]), [[20, 'Planta Palmar'], [7, 'Planta Barranquilla']]);
  } finally {
    server.close();
  }
});

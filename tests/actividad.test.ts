import assert from 'node:assert/strict';
import test from 'node:test';
import { crearActividad } from '../src/server/actividad.ts';
import { GRUPOS_EVENTO, MODULO_DE_PAGINA, TIPOS_EVENTO, nombreCarga, nombreHoja, ordenarEventos } from '../src/shared/actividad.ts';

const ID = '0f6a9a52-6f3e-4a51-9a0b-7d1c2e3f4a5b';

/** Una base de mentira: guarda las consultas y responde según la tabla que nombran. */
function baseFalsa(respuestas: Record<string, unknown[]> = {}, falla: Record<string, Error> = {}) {
  const consultas: { sql: string; valores: unknown[] }[] = [];
  return {
    consultas,
    async query(sql: string, valores: unknown[] = []) {
      consultas.push({ sql, valores });
      for (const [clave, error] of Object.entries(falla)) if (sql.includes(clave)) throw error;
      for (const [clave, filas] of Object.entries(respuestas)) if (sql.includes(clave)) return { rows: filas };
      return { rows: [] };
    },
  };
}

test('anota ingresos, salidas y módulos (sin repetir el mismo módulo al recargar) y limpia lo de más de 90 días', async () => {
  const db = baseFalsa();
  let reloj = 10 * 3_600_000;
  const a = crearActividad(db as never, () => reloj);
  await a.anotar(ID, 'ingreso');
  await a.anotar(ID, 'modulo', 'Preventas');
  await a.anotar('no-es-un-id', 'modulo', 'Preventas');
  const inserts = db.consultas.filter(c => c.sql.includes('insert into public.usuarios_actividad'));
  assert.equal(inserts.length, 2, 'un id que no es uuid no se anota');
  assert.deepEqual(inserts[0].valores, [ID, 'ingreso', '']);
  assert.match(inserts[1].sql, /where not exists/);
  assert.match(inserts[1].sql, /interval '10 minutes'/);
  assert.deepEqual(inserts[1].valores, [ID, 'Preventas']);
  // La limpieza va como mucho una vez por hora.
  assert.equal(db.consultas.filter(c => c.sql.startsWith('delete from public.usuarios_actividad')).length, 1);
  reloj += 30 * 60_000;
  await a.anotar(ID, 'salida');
  assert.equal(db.consultas.filter(c => c.sql.startsWith('delete')).length, 1);
  reloj += 31 * 60_000;
  await a.anotar(ID, 'salida');
  assert.equal(db.consultas.filter(c => c.sql.startsWith('delete')).length, 2);
  assert.match(db.consultas.find(c => c.sql.startsWith('delete'))!.sql, /interval '90 days'/);
});

test('sin la tabla nueva la app sigue igual: no se anota y no vuelve a intentarlo', async () => {
  const error = Object.assign(new Error('relation "public.usuarios_actividad" does not exist'), { code: '42P01' });
  const db = baseFalsa({}, { usuarios_actividad: error });
  const a = crearActividad(db as never);
  await a.anotar(ID, 'ingreso');
  await a.anotar(ID, 'modulo', 'Bajas');
  assert.equal(db.consultas.length, 1);
});

test('anotar nunca demora la página más de segundo y medio', async () => {
  const db = { query: () => new Promise(() => {}) };
  const a = crearActividad(db as never);
  const t0 = Date.now();
  await a.anotar(ID, 'modulo', 'OFE');
  assert.ok(Date.now() - t0 < 2500);
});

test('el historial junta ingresos, módulos, cargas, preventas, formularios, hojas, montacargas, aprobaciones y Walle', async () => {
  const hace = (horas: number) => new Date(Date.now() - horas * 3_600_000);
  const db = baseFalsa({
    'from public.usuarios_acceso where id': [{ usuario: 'Yenyfer.av40', nombre: 'Yenyfer Herazo', creado_en: hace(24 * 5), aprobado_por: 'Andrés Martinez (Andres.admin)', aprobado_en: hace(24 * 4) }],
    'from public.usuarios_actividad where usuario_id': [
      { tipo: 'ingreso', detalle: '', creado_en: hace(3) },
      { tipo: 'modulo', detalle: 'Preventas', creado_en: hace(2.9) },
      { tipo: 'salida', detalle: '', creado_en: hace(1) },
    ],
    'from public.t1_cargas': [{ tipo: 'zltic', archivo: 'Tran 22.xlsx', filas: 1234, desde: new Date('2026-12-22T00:00:00Z'), hasta: new Date('2026-12-22T00:00:00Z'), creado_en: hace(2.5) }],
    'from public.preventas_lotes': [{ archivo: 'Preventa.xlsb', creado_en: hace(2.4) }],
    'from public.formularios_respuestas': [{ formulario: 'control-inventarios', cd: 'AV40 Corozal', creado_en: hace(2.3) }],
    "id not like 'sora:%'": [{ id: 'transitos:hoja:Citas', actualizado_en: hace(2.2) }],
    'from public.ofe_montacargas': [{ placa: 'ABC123', cd: 'AV40', chasis: null, actualizado_en: hace(2.1) }],
    'where aprobado_por like': [{ nombre: 'Pedro Pérez', aprobado_en: hace(2) }],
    // Hace dos días (no una fecha fija): queda entre la aprobación de la cuenta (hace 4 días) y el ingreso de hoy.
    "id like 'sora:uso:%'": [{ id: `sora:uso:${hace(48).toISOString().slice(0, 10)}`, n: 3 }],
    'select min(creado_en)': [{ desde: hace(10) }],
  });
  const h = (await crearActividad(db as never).historial(ID, '30'))!;
  assert.equal(h.dias, 30);
  assert.equal(h.recortado, false);
  assert.ok(h.registroDesde);
  const titulos = h.eventos.map(e => e.titulo);
  assert.deepEqual(titulos.slice(0, 10), [
    'Cerró sesión', 'Aprobó la cuenta de Pedro Pérez', 'Registró un montacargas', 'Guardó cambios en hoja Citas de Tránsitos',
    'Envió el formulario Control de inventarios', 'Cargó la preventa', 'Cargó ZLTIC', 'Abrió Preventas', 'Ingresó a la app',
    'Le hizo 3 preguntas a Walle que pensó con Claude',
  ]);
  assert.ok(titulos.includes('Le aprobaron la cuenta') && titulos.includes('Se registró en la app'));
  const carga = h.eventos.find(e => e.tipo === 'carga' && e.titulo === 'Cargó ZLTIC')!;
  assert.equal(carga.detalle, '«Tran 22.xlsx» · 1.234 filas · del 22/12/2026');
  assert.equal(h.eventos.find(e => e.tipo === 'montacargas')!.detalle, 'Placa ABC123 · CD AV40');
  assert.equal(h.eventos.find(e => e.tipo === 'walle')!.sinHora, true);
  // Todo se busca por el id de la cuenta (y las aprobaciones por «(usuario)»), siempre con valores aparte.
  const aprob = db.consultas.find(c => c.sql.includes('where aprobado_por like'))!;
  assert.deepEqual(aprob.valores, ['%(Yenyfer.av40)']);
  for (const c of db.consultas.filter(c => /usuario_id = \$1/.test(c.sql))) assert.equal(c.valores[0], ID);
});

test('el historial: periodo válido, cuenta que no existe, una fuente que falla no tumba las demás', async () => {
  const db = baseFalsa({
    'from public.usuarios_acceso where id': [{ usuario: 'a', nombre: 'A', creado_en: new Date('2020-01-01'), aprobado_por: null, aprobado_en: null }],
    'from public.preventas_lotes': [{ archivo: 'x.xlsb', creado_en: new Date() }],
  }, { 'from public.t1_cargas': new Error('se cortó la conexión') });
  const a = crearActividad(db as never);
  const errores = console.error;
  console.error = () => {};
  try {
    const h = (await a.historial(ID, '9999'))!;
    assert.equal(h.dias, 30, 'un periodo raro vuelve a 30 días');
    assert.deepEqual(h.eventos.map(e => e.titulo), ['Cargó la preventa']);
    assert.ok(db.consultas.some(c => c.sql.includes("interval '30 days'")));
    assert.equal(h.registroDesde, null);
  } finally { console.error = errores; }
  assert.equal((await a.historial(ID, 90))!.dias, 90);
  assert.equal(await a.historial('x', 30), null);
  assert.equal(await crearActividad(baseFalsa() as never).historial(ID, 30), null, 'cuenta que no existe');
});

test('nombres del historial y orden', () => {
  assert.equal(nombreCarga('tms_cd'), 'TMS CD');
  assert.equal(nombreCarga('algo_nuevo'), 'ALGO NUEVO');
  assert.equal(nombreHoja('sku:pendientes'), 'SKU pendientes (Inventario)');
  assert.equal(nombreHoja('transitos:hoja:ETA'), 'hoja ETA de Tránsitos');
  assert.equal(MODULO_DE_PAGINA['/inventario'], 'Inventario Regional Norte');
  // Cada tipo de evento cae en algún filtro, además de «Todo».
  for (const t of TIPOS_EVENTO) assert.ok(GRUPOS_EVENTO.some(g => g.id !== 'todo' && g.tipos.includes(t)), t);
  const r = ordenarEventos([
    { tipo: 'ingreso', momento: '2026-12-20T10:00:00Z', titulo: 'a' },
    { tipo: 'ingreso', momento: 'no es fecha', titulo: 'b' },
    { tipo: 'ingreso', momento: '2026-12-22T10:00:00Z', titulo: 'c' },
    { tipo: 'ingreso', momento: '2026-12-21T10:00:00Z', titulo: 'd' },
  ], 2);
  assert.deepEqual(r.eventos.map(e => e.titulo), ['c', 'd']);
  assert.equal(r.recortado, true);
});

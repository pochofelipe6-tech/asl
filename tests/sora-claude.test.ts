import assert from 'node:assert/strict';
import test from 'node:test';
import Anthropic from '@anthropic-ai/sdk';
import express from 'express';
import { responder } from '../src/shared/sora.ts';
import type { Contexto, Memoria, Respuesta, VistaCualquiera } from '../src/shared/sora.ts';
import { GLOSARIO, PAGINAS, vistaBajas, vistaEstibas, vistaInventario } from '../src/shared/sora-modulos.ts';
import { borradorLocal, contextoDeDatos, parrafosClaude, pideClaude, sinJefa } from '../src/shared/sora-claude.ts';
import { MODELO_CLAUDE, SISTEMA_FIJO, armarMensajes, leerPedido, rutasClaude, textoEnsenanzas } from '../src/server/sora-claude.ts';
import type { FilaInventario } from '../src/shared/inventario.ts';
import type { DocumentoEstibas } from '../src/shared/estibas.ts';
import type { FilaBaja } from '../src/shared/bajas.ts';
import { diaDeIso } from '../src/shared/t1.ts';

// Los mismos datos de ejemplo de tests/sora.test.ts.
const d = diaDeIso;
const HOY = d('2026-12-18');
const D17 = d('2026-12-17'), D16 = d('2026-12-16');
function fila(p: Partial<FilaInventario>): FilaInventario {
  const base: FilaInventario = {
    fecha: D17, mes: '2026-12', cd: 'Corozal', centro: 'AV13', codigo: '3000001', descripcion: 'AGUILA LATA 330', canal: 'Tradicional', categoria: 'Cerveza', empaque: 'Lata', portafolio: 'Core',
    piso: 10, calidad: 0, bloqueado: 0, total: 0, transitos: 0, frc: 5, tms: 0, tmsD1: 0, so: 0, noShow: 0, soMtd: 0, noShowMtd: 0,
    unidades: 0, capacidad: 100, safety: 1, maximo: 3, inventarioFiscal: null, preventaRegional: null, transitosLlave: null, deExcel: false, deSap: true, hojaPiso: null,
    zexi: { alm: '', um: '', produccion: '', focosSai: '', libre: null, inControl: null, bloqueado1: null, brr: null, factor: null, cc: null, capacidadZexi: null, preventa: null, frcW: null, bajasYtd: null },
  };
  const f = { ...base, ...p };
  f.total = f.piso + f.calidad + f.bloqueado;
  f.mes = new Date(Date.UTC(1899, 11, 30) + f.fecha * 86_400_000).toISOString().slice(0, 7);
  return f;
}
const INVENTARIO = [
  fila({ piso: 40, calidad: 5, transitos: 12, frc: 10, capacidad: 100 }),
  fila({ codigo: '3000002', descripcion: 'POKER BOTELLA 330', piso: 0, frc: 4, capacidad: 100 }),
  fila({ cd: 'Santa Marta', centro: 'AV11', piso: 90, transitos: 7, frc: 30, capacidad: 120, categoria: 'Cerveza' }),
  fila({ cd: 'Barranquilla', centro: 'IAG01', piso: 1000, frc: 100, capacidad: 2000 }),
  fila({ fecha: D16, piso: 30, frc: 10, capacidad: 100 }),
  fila({ fecha: D16, cd: 'Santa Marta', centro: 'AV11', piso: 80, transitos: 3, frc: 30, capacidad: 120 }),
];
const doc = (p: Partial<DocumentoEstibas>): DocumentoEstibas => ({
  documento: '1', centro: 'AV10', destino: 'IAG01', fecha: D17, lineas: [], estibasEnvases: 10, plasticoCola: 2, madera: 15, maderaSuelta: 3, maderaFaltante: 0,
  estibasPlasticas: 0, requeridas: 12, colaPorCaja: {}, sinCaja: [], ...p,
});
const baja = (p: Partial<FilaBaja>): FilaBaja => ({
  fecha: D17, mes: '2026-12', centro: 'AV13', cd: 'Corozal', gerencia: 'Sincelejo', ol: '', cmv: 'Z01', motivo: 'Z01', nombreMotivo: 'Vencido', grupo: 'producto', anulacion: false,
  material: '3000001', descripcion: 'AGUILA LATA 330', almacen: '', ume: '', usuario: 'jperez', cabecera: '', documento: '', unidades: 10, valor: 1_000_000, ...p,
});
const VISTAS: VistaCualquiera[] = [vistaInventario(INVENTARIO), vistaEstibas([doc({ documento: '6369768114' }), doc({ documento: '6369768115', centro: 'AV11', maderaSuelta: 5 })]), vistaBajas([baja({}), baja({ nombreMotivo: 'Roto', valor: 500_000 })])];
const memoria = (): Memoria => ({ ensenanzas: [], pendientes: [] });
const ctx = (): Contexto => ({ vistas: VISTAS, glosario: GLOSARIO, memoria: memoria(), hoy: HOY, previa: null, paginas: PAGINAS, aqui: '/modulos' });

test('WALL-E le pasa a Claude solo lo que el motor no supo y las preguntas abiertas; nunca las acciones', () => {
  const c = ctx();
  const pide = (p: string) => pideClaude(p, responder(p, c));
  for (const p of ['abre inventario', 'sube el ZEXI', 'aprende que AV03 es Montería', 'dame un resumen', '¿cuánto inventario hay en Corozal?', 'hola']) assert.equal(pide(p), false, p);
  for (const p of ['¿cómo está el clima en Bogotá?', '¿por qué subió el inventario de Corozal?', 'compara el inventario de Corozal con el de Santa Marta']) assert.equal(pide(p), true, p);
  // Lo que ya trae la respuesta manda, aunque la pregunta sea abierta: ir, subir o enseñar siguen siendo del motor.
  assert.equal(pideClaude('¿por qué no abres inventario?', { texto: [], ir: { ruta: '/inventario', nombre: 'Inventario' } } as Respuesta), false);
});

test('los datos para Claude: cifras por CD, sin «jefa», sin usuarios y siempre iguales con los mismos datos', () => {
  const texto = contextoDeDatos(ctx());
  assert.match(texto, /MÓDULO /);
  assert.match(texto, /Corozal/);
  assert.match(texto, /Santa Marta/);
  assert.doesNotMatch(texto, /jefa/i);
  assert.doesNotMatch(texto, /jperez/, 'el usuario de SAP de las bajas no va');
  assert.equal(contextoDeDatos(ctx()), texto, 'determinista: así sirve la caché de la API');
  assert.ok(contextoDeDatos(ctx(), 300).length <= 300);
  const r = responder('inventario por CD', ctx());
  const b = borradorLocal(r);
  assert.ok(b.includes(r.titulo ?? '') && b.includes('Corozal'));
});

test('el texto de Claude queda plano: sin Markdown, sin emojis y sin «jefa»', () => {
  assert.deepEqual(parrafosClaude('## Resumen\n**Corozal** subió 12 %.\n\n- Revisa lo de la jefa 😀\n* Sube el `ZEXI`\n1. Llama a Turbaco\n---\n'),
    ['Resumen', 'Corozal subió 12 %.', '• Revisa lo del Excel', '• Sube el ZEXI', '• Llama a Turbaco']);
  assert.equal(sinJefa('Según la jefa, a la jefa y de la jefa; JEFA y jefas.'), 'Según el Excel, al Excel y del Excel; el Excel y el Excel.');
  assert.doesNotMatch(SISTEMA_FIJO.replace(/«jefa»/g, ''), /jefa/i, 'el prompt solo la nombra para prohibirla');
});

test('lo enseñado va sin quién lo enseñó, y el pedido se valida', () => {
  const m: Memoria = { pendientes: [{ id: 'p', pregunta: '¿y lo de Pedro?', usuario: 'Pedro Pérez', fecha: '' }] as never, ensenanzas: [
    { id: '1', tipo: 'dato', tema: 'AV03', texto: 'AV03 es Barranquilla', usuario: 'Ana María Gómez', fecha: '2026-12-01' },
    { id: '2', tipo: 'sinonimo', tema: 'quiebre', texto: 'sin inventario', usuario: 'Ana María Gómez', fecha: '2026-12-02' },
    { id: '3', tipo: 'respuesta', tema: 'quién carga el ZEXI', texto: 'El equipo de planeación, cada mañana.', usuario: 'Luis', fecha: '2026-12-03' },
  ] };
  const t = textoEnsenanzas(m);
  assert.equal(t, '- AV03: AV03 es Barranquilla\n- «quiebre» quiere decir «sin inventario».\n- Si preguntan «quién carga el ZEXI»: El equipo de planeación, cada mañana.');
  assert.doesNotMatch(t, /Ana|Luis|Pedro|2026/);
  assert.equal(textoEnsenanzas(m, 40).split('\n').length, 1, 'respeta el tope');

  assert.equal(typeof leerPedido({}), 'string');
  assert.equal(typeof leerPedido({ pregunta: 'x'.repeat(601) }), 'string');
  assert.equal(typeof leerPedido({ pregunta: '¿y?', contexto: 'x'.repeat(40_001) }), 'string');
  assert.equal(typeof leerPedido({ pregunta: '¿y?', conversacion: [{ rol: 'sistema', texto: 'hola' }] }), 'string');
  const p = leerPedido({ pregunta: ' ¿Por qué subió? ', hoy: 'jueves 18/12/2026', aqui: 'Inventario Regional Norte', contexto: 'DATOS', local: { texto: 'Inventario 45 HL', entendida: true },
    conversacion: [{ rol: 'walle', texto: 'Hola' }, { rol: 'usuario', texto: '¿Cuánto hay en Corozal?' }, { rol: 'walle', texto: '45 HL' }, { rol: 'walle', texto: 'Fuente: ZEXI' }] });
  assert.ok(typeof p !== 'string');
  const mensajes = armarMensajes(p);
  assert.deepEqual(mensajes.map(m => m.role), ['user', 'assistant', 'user'], 'empieza en el usuario, alterna y termina en el usuario');
  assert.equal(mensajes[1].content, '45 HL\n\nFuente: ZEXI');
  assert.match(String(mensajes[2].content), /^Hoy es jueves 18\/12\/2026\. Estoy en la página Inventario Regional Norte\.\n\nLo que calculó el motor de la app[^\n]*:\nInventario 45 HL\n\nPregunta: ¿Por qué subió\?$/);
});

// ---------- La ruta, con el SDK real de Anthropic y una red de mentira (no sale nada a internet) ----------

type Pedido = { url: string; headers: Headers; cuerpo: Record<string, any> };
function redFalsa() {
  const pedidos: Pedido[] = [];
  const respuestas: (Response | 'colgar')[] = [];
  const fetchFalso = async (url: string | URL | Request, init?: RequestInit): Promise<Response> => {
    pedidos.push({ url: String(url), headers: new Headers(init?.headers), cuerpo: JSON.parse(String(init?.body ?? '{}')) });
    const r = respuestas.shift() ?? mensaje('Listo.');
    if (r !== 'colgar') return r;
    return new Promise((_, rechazar) => init?.signal?.addEventListener('abort', () => rechazar(Object.assign(new Error('abortado'), { name: 'AbortError' }))));
  };
  return { pedidos, respuestas, fetchFalso };
}
const json = (status: number, cuerpo: unknown) => new Response(JSON.stringify(cuerpo), { status, headers: { 'content-type': 'application/json', 'request-id': 'req_prueba' } });
const mensaje = (texto: string, fin = 'end_turn') => json(200, {
  id: 'msg_prueba', type: 'message', role: 'assistant', model: MODELO_CLAUDE, stop_reason: fin, stop_sequence: null,
  content: [{ type: 'thinking', thinking: '', signature: 'firma' }, { type: 'text', text: texto }],
  usage: { input_tokens: 120, output_tokens: 80, cache_read_input_tokens: 9000, cache_creation_input_tokens: 0 },
});

async function servidor(opciones: { conClave?: boolean; plazoMs?: number } = {}) {
  const red = redFalsa();
  const app = express();
  app.use(express.json({ limit: '200kb' }));
  const router = express.Router();
  router.use((req, res, next) => { res.locals.sesion = { sub: req.get('x-yo') ?? 'u1', nombre: 'Prueba', rol: 'usuario' }; next(); });
  const memoria: Memoria = { pendientes: [], ensenanzas: [{ id: '1', tipo: 'dato', tema: 'AV03', texto: 'AV03 es Barranquilla', usuario: 'Ana María Gómez', fecha: '2026-12-01' }] };
  rutasClaude(router, async () => memoria, { cliente: () => new Anthropic({ apiKey: 'sk-ant-prueba', fetch: red.fetchFalso as typeof fetch, maxRetries: 0 }), plazoMs: opciones.plazoMs ?? 5_000 });
  app.use('/api/sora', router);
  const s = app.listen(0);
  await new Promise<void>(r => s.once('listening', r));
  const base = `http://127.0.0.1:${(s.address() as { port: number }).port}/api/sora/claude`;
  const preguntar = (cuerpo: unknown, cabeceras: Record<string, string> = {}) => fetch(base, { method: 'POST', headers: { 'Content-Type': 'application/json', ...cabeceras }, body: JSON.stringify(cuerpo) })
    .then(async r => ({ status: r.status, cuerpo: await r.json() }));
  return { red, base, preguntar, cerrar: () => s.close() };
}
const PEDIDO = { pregunta: '¿Por qué subió el inventario de Corozal?', hoy: 'jueves 18/12/2026', aqui: 'Inventario Regional Norte', contexto: 'MÓDULO Inventario\n- Corozal: 45 HL', local: { texto: 'Inventario Corozal 45 HL', entendida: true } };

test('sin ANTHROPIC_API_KEY WALL-E responde como siempre: no llama a la API', async () => {
  const antes = process.env.ANTHROPIC_API_KEY;
  delete process.env.ANTHROPIC_API_KEY;
  const s = await servidor();
  try {
    assert.deepEqual(await (await fetch(s.base)).json(), { activo: false });
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'SIN_CLAVE' });
    assert.equal(s.red.pedidos.length, 0);
  } finally { s.cerrar(); if (antes === undefined) delete process.env.ANTHROPIC_API_KEY; else process.env.ANTHROPIC_API_KEY = antes; }
});

test('con clave: el pedido a Claude (modelo, caché, respaldo) y lo que vuelve a la página', async () => {
  const antes = process.env.ANTHROPIC_API_KEY;
  process.env.ANTHROPIC_API_KEY = 'sk-ant-prueba';
  const s = await servidor({ plazoMs: 400 });
  try {
    assert.deepEqual(await (await fetch(s.base)).json(), { activo: true });

    s.red.respuestas.push(mensaje('**Corozal** subió por los tránsitos.\n\n- Revisa lo de la jefa 😀\n- Pide más FRC'));
    const ok = await s.preguntar(PEDIDO);
    assert.deepEqual(ok, { status: 200, cuerpo: { ok: true, texto: ['Corozal subió por los tránsitos.', '• Revisa lo del Excel', '• Pide más FRC'], sabe: true, modelo: MODELO_CLAUDE } });
    const p = s.red.pedidos[0];
    assert.match(p.url, /^https:\/\/api\.anthropic\.com\/v1\/messages(\?beta=true)?$/);
    assert.match(p.headers.get('anthropic-beta') ?? '', /server-side-fallback-2026-07-01/);
    assert.equal(p.headers.get('authorization') ?? `${p.headers.get('x-api-key')}`, 'Bearer sk-ant-prueba', 'la clave sale solo del servidor');
    assert.equal(p.cuerpo.model, 'claude-opus-5-5');
    assert.equal(p.cuerpo.max_tokens, 4096);
    assert.deepEqual(p.cuerpo.output_config, { effort: 'medium' });
    assert.equal(p.cuerpo.fallbacks, 'default');
    assert.ok(!('temperature' in p.cuerpo) && !('thinking' in p.cuerpo) && !('betas' in p.cuerpo), 'nada que Opus 5.5 rechace; las betas van en la cabecera');
    assert.equal(p.cuerpo.system.length, 3);
    assert.ok(p.cuerpo.system.every((b: { cache_control?: unknown }) => JSON.stringify(b.cache_control) === '{"type":"ephemeral"}'));
    assert.equal(p.cuerpo.system[0].text, SISTEMA_FIJO);
    assert.match(p.cuerpo.system[1].text, /AV03 es Barranquilla/);
    assert.doesNotMatch(JSON.stringify(p.cuerpo), /Ana María/, 'nunca quién enseñó');
    assert.match(p.cuerpo.system[2].text, /^DATOS DE LA APP\nMÓDULO Inventario/);
    assert.equal(p.cuerpo.messages.at(-1).role, 'user');
    assert.match(p.cuerpo.messages.at(-1).content, /Pregunta: ¿Por qué subió el inventario de Corozal\?$/);

    // Dos preguntas con los mismos datos mandan el mismo system: la caché de la API lo aprovecha.
    await s.preguntar({ ...PEDIDO, pregunta: '¿Y Santa Marta?' });
    assert.deepEqual(s.red.pedidos[1].cuerpo.system, p.cuerpo.system);

    s.red.respuestas.push(mensaje('[NO SÉ] Falta cargar el ZEXI de hoy.'));
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: true, texto: ['Falta cargar el ZEXI de hoy.'], sabe: false, modelo: MODELO_CLAUDE });
    s.red.respuestas.push(mensaje('', 'refusal'));
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'RECHAZO' });
    s.red.respuestas.push(mensaje('Corozal sub', 'max_tokens'));
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'CORTADA' });
    s.red.respuestas.push(json(500, { type: 'error', error: { type: 'api_error', message: 'Internal server error' } }));
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'FALLO' });
    s.red.respuestas.push('colgar');
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'TIEMPO' }, 'si Claude tarda, la página responde con el motor');

    // Pedidos que no sirven o de otro sitio.
    assert.equal((await s.preguntar({ ...PEDIDO, pregunta: '' })).status, 400);
    assert.equal((await s.preguntar({ ...PEDIDO, contexto: 'x'.repeat(40_001) })).status, 400);
    assert.equal((await s.preguntar(PEDIDO, { 'sec-fetch-site': 'cross-site' })).status, 403);

    // Clave mala: se pausa (no se insiste) y la página deja de intentarlo.
    const n = s.red.pedidos.length;
    s.red.respuestas.push(json(401, { type: 'error', error: { type: 'authentication_error', message: 'invalid x-api-key' } }));
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'NO_DISPONIBLE' });
    assert.deepEqual((await s.preguntar(PEDIDO)).cuerpo, { ok: false, codigo: 'NO_DISPONIBLE' });
    assert.equal(s.red.pedidos.length, n + 1, 'después del 401 no vuelve a llamar');
    assert.deepEqual(await (await fetch(s.base)).json(), { activo: false });
  } finally { s.cerrar(); if (antes === undefined) delete process.env.ANTHROPIC_API_KEY; else process.env.ANTHROPIC_API_KEY = antes; }
});

test('cada persona tiene un tope de preguntas (cuida el gasto)', async () => {
  const antes = process.env.ANTHROPIC_API_KEY;
  process.env.ANTHROPIC_API_KEY = 'sk-ant-prueba';
  const s = await servidor();
  try {
    for (let i = 0; i < 20; i++) assert.equal((await s.preguntar(PEDIDO, { 'x-yo': 'ana' })).status, 200);
    const tope = await s.preguntar(PEDIDO, { 'x-yo': 'ana' });
    assert.deepEqual([tope.status, tope.cuerpo.codigo], [429, 'LIMITE']);
    assert.equal((await s.preguntar(PEDIDO, { 'x-yo': 'luis' })).status, 200, 'el tope es por persona');
  } finally { s.cerrar(); if (antes === undefined) delete process.env.ANTHROPIC_API_KEY; else process.env.ANTHROPIC_API_KEY = antes; }
});

test('el resumen general trae el detalle para la pantalla completa y WALL-E lo explica por su cuenta', async () => {
  const { explicarResumenLocal, textoResumen, estadoModulo, recomendaciones, preguntaExplicarResumen, tipoParrafo, lugares, TITULO_ANALISIS } = await import('../src/shared/sora-explicacion.ts');
  const r = responder('dame un resumen', { ...ctx(), resumenes: [{ modulo: 'Seguimiento T1', ruta: '/t1', claves: ['t1'], lineas: [] }] });
  assert.ok(r.resumen && r.detalleResumen, 'el resumen trae su detalle');
  const d = r.detalleResumen!;
  assert.ok(d.modulos.length >= 2 && d.modulos.every(m => m.lineas.length && m.ruta.startsWith('/')));
  assert.deepEqual(d.sinDatos, ['Seguimiento T1']);
  const ex = explicarResumenLocal(d);
  assert.match(ex[0], /^Revisé los últimos datos de \d+ módulos/);
  assert.ok(ex.some(p => p.includes('Seguimiento T1')), 'dice qué falta por cargar');
  assert.match(ex.at(-1)!, /^Mi recomendación/);
  assert.doesNotMatch(ex.join(' ') + textoResumen(d), /jefa/i);
  // Explica todo lo de cada módulo: qué mide, cada línea con lo que significa y un consejo por cada alerta.
  const ejemplo = { modulos: [
    { modulo: 'Bajas', ruta: '/bajas', lineas: [{ texto: 'Bajas del mes: $ 12,5 M.', principal: true }, { texto: 'Corozal subió 40 % frente a lo normal.', nivel: 'alerta' as const }] },
    { modulo: 'WIP', ruta: '/wip', lineas: [{ texto: 'Usabilidad 96 %.', nivel: 'bien' as const }] },
    { modulo: 'OFE', ruta: '/ofe', lineas: [{ texto: 'OFE 71 %.' }] },
  ], sinDatos: [] };
  assert.deepEqual(ejemplo.modulos.map(estadoModulo), ['revisar', 'bien', 'normal']);
  const ex1 = explicarResumenLocal(ejemplo);
  assert.equal(ex1.filter(p => p.startsWith('Qué mide: ')).length, 3, 'dice qué mide cada módulo');
  assert.deepEqual(ex1.filter(p => !p.startsWith('Qué mide: ')), [
    'Revisé los últimos datos de 3 módulos de Warehouse: 1 tiene algo para revisar y 1 va bien. Te explico cada uno: qué mide, qué significa cada dato y qué hacer.',
    'Warehouse:',
    'Bajas (para revisar):',
    '• Bajas del mes: $ 12,5 M.',
    '• Corozal subió 40 % frente a lo normal.',
    'Consejo: Revisa con Corozal los motivos que más pesan en las bajas y confirma que las bajas excepcionales tengan su soporte.',
    'WIP (va bien):',
    '• Usabilidad 96 %. Esto va bien.',
    'Consejo: Va bien; sigue así y vuelve a mirarlo con los datos nuevos.',
    'OFE (sin novedad):',
    '• OFE 71 %.',
    'Consejo: Todo dentro de lo normal; por ahora no hace falta hacer nada aquí.',
    'Mi recomendación: empieza por Bajas. En su tarjeta tienes el botón para abrirlo.',
  ]);
  // Cada línea que muestra la tarjeta, no solo la primera: aquí las dos alertas del WIP, cada una con su consejo.
  const wip = { modulos: [{ modulo: 'Seguimiento WIP', ruta: '/wip', lineas: [
    { texto: 'Usabilidad WIP del 21/12/2026: 97,6 %.', nivel: 'info' as const },
    { texto: 'CD por debajo de 99 %: Caucasia 66,7 %.', nivel: 'alerta' as const },
    { texto: 'DT finalizados en Valledupar el 21/12/2026: 20, por debajo de lo normal (23 a 36)', nivel: 'alerta' as const },
  ] }], sinDatos: [] };
  const ex3 = explicarResumenLocal(wip);
  for (const l of wip.modulos[0].lineas) assert.ok(ex3.some(p => p.startsWith(`• ${l.texto.replace(/\.$/, '')}`)), `dice «${l.texto}»`);
  assert.ok(ex3.includes('Consejo: Refuerza el uso del WIP (armado, verificación y montacargas) en Caucasia.'));
  assert.ok(ex3.includes('Consejo: Revisa con Valledupar por qué bajaron los DT finalizados frente a lo normal.'));
  assert.ok(ex3.some(p => p.includes('Lo normal para este dato es entre 23 y 36; está por debajo.')));
  assert.deepEqual(recomendaciones(wip.modulos)[0].acciones.map(a => a.porque), ['CD por debajo de 99 %: Caucasia 66,7 %', 'DT finalizados en Valledupar el 21/12/2026: 20, por debajo de lo normal (23 a 36)']);
  assert.deepEqual(lugares('CD en rojo de ocupación (desde 90 %): Valledupar 102,7 %, Cartagena KA 99,1 %.'), ['Valledupar', 'Cartagena KA']);
  assert.deepEqual(lugares('Estibas vacías: 40.095; más en Turbaco (10.350).'), ['Turbaco']);
  assert.deepEqual(lugares('SKU en quiebre: 55 · bajo safety: 299.'), []);
  // Cómo se pinta cada párrafo en la ventana.
  assert.deepEqual(['Warehouse:', TITULO_ANALISIS, 'Seguimiento WIP (para revisar):', '• Algo.', 'Consejo: Haz algo.', 'Qué mide: algo.', 'Mi recomendación: empieza por X.'].map(tipoParrafo),
    ['grupo', 'grupo', 'modulo', 'vineta', 'consejo', 'mide', 'texto']);
  assert.equal(textoResumen(ejemplo), 'WAREHOUSE:\nBajas (para revisar):\n- Bajas del mes: $ 12,5 M.\n- [Revisar] Corozal subió 40 % frente a lo normal.\nWIP (va bien):\n- [Bien] Usabilidad 96 %.\nOFE (sin novedad):\n- OFE 71 %.');
  assert.deepEqual(explicarResumenLocal({ modulos: [], sinDatos: [] }).length, 1);
  // Toda la operación: primero Warehouse con sus recomendaciones y después Service Level.
  const ambos = { modulos: [
    { modulo: 'Inventario Regional Norte', ruta: '/inventario', lineas: [{ texto: 'CD en rojo de ocupación (desde 90 %): Valledupar 102,7 %.', nivel: 'alerta' as const }] },
    ...ejemplo.modulos,
  ], sinDatos: ['Forecast', 'Seguimiento T1'], rutasSinDatos: ['/forecast', '/t1'] };
  const ex2 = explicarResumenLocal(ambos);
  assert.equal(ex2[0], 'Revisé los últimos datos de 4 módulos (3 de Warehouse y 1 de Service Level): 2 tienen algo para revisar y 1 va bien. Te explico cada uno: qué mide, qué significa cada dato y qué hacer.');
  assert.ok(ex2.indexOf('Warehouse:') < ex2.indexOf('Service Level:'), 'primero Warehouse');
  const rojo = ex2.findIndex(p => p.startsWith('• CD en rojo de ocupación (desde 90 %): Valledupar 102,7 %.'));
  assert.ok(rojo > ex2.indexOf('Inventario Regional Norte (para revisar):') && rojo > ex2.indexOf('Service Level:'));
  assert.equal(ex2[rojo + 1], 'Consejo: Libera espacio en Valledupar: adelanta despachos o mueve descargas a los CD que tienen capacidad.');
  assert.ok(ex2.includes('Sin datos cargados todavía en Warehouse: Seguimiento T1. Cuando los subas, los incluyo.'));
  assert.equal(ex2.at(-1), 'Mi recomendación: empieza por Bajas en Warehouse y después sigue con Inventario Regional Norte en Service Level. En cada tarjeta tienes el botón para abrirlo.');
  assert.match(textoResumen(ambos), /^WAREHOUSE:\n[\s\S]*Sin datos cargados: Seguimiento T1\.\nSERVICE LEVEL:\nInventario Regional Norte[\s\S]*Sin datos cargados: Forecast\.$/);
  assert.deepEqual(recomendaciones(ambos.modulos).map(r => r.modulo), ['Inventario Regional Norte', 'Bajas']);
  assert.match(preguntaExplicarResumen(ambos), /primero Warehouse y después Service Level/);
  assert.match(preguntaExplicarResumen({ ...ambos, grupo: 'service-level' }), /^Ya expliqué este resumen de Service Level/);
  assert.ok(preguntaExplicarResumen(ambos).length <= 600 && preguntaExplicarResumen({ ...ambos, grupo: 'warehouse' }).length <= 600);
  assert.doesNotMatch(ex2.join(' ') + textoResumen(ambos), /jefa/i);
});

test('nunca sale quién enseñó: ni en el borrador del motor ni en la conversación', async () => {
  const { sinAutoria } = await import('../src/shared/sora-claude.ts');
  assert.equal(sinAutoria('AV03 es Montería. Me lo enseñó Ana M. Gómez el 01/12/2026.'), 'AV03 es Montería.');
  assert.equal(sinAutoria('Quiebre: sin inventario. (Me lo enseñó WALL-E (aprendió por su cuenta) el 3/12/2026.)'), 'Quiebre: sin inventario.');
  const m: Memoria = { pendientes: [], ensenanzas: [{ id: '1', tipo: 'dato', tema: 'quiebre', texto: 'Quiebre es cuando el SKU queda sin inventario en piso', usuario: 'Ana María Gómez', fecha: '2026-12-01T10:00:00.000Z' }] };
  const r = responder('explícame el quiebre', { ...ctx(), memoria: m });
  assert.ok(r.texto.join(' ').includes('Ana María Gómez'), 'la página sí lo muestra');
  assert.doesNotMatch(borradorLocal(r), /Ana|Gómez|enseñó/);
  const p = leerPedido({ pregunta: '¿y?', local: { texto: 'Dato. Me lo enseñó Luis Pérez el 01/12/2026.', entendida: true }, conversacion: [{ rol: 'walle', texto: 'Hola' }, { rol: 'usuario', texto: 'x' }, { rol: 'walle', texto: 'Dato (Me lo enseñó Luis Pérez el 01/12/2026.)' }] });
  assert.ok(typeof p !== 'string');
  assert.doesNotMatch(JSON.stringify(armarMensajes(p)), /Luis|enseñó/, 'el servidor también lo quita');
});

test('topes del día para toda la app, plazo desde que llega el pedido y corte si la persona se va', async () => {
  const antes = process.env.ANTHROPIC_API_KEY;
  process.env.ANTHROPIC_API_KEY = 'sk-ant-prueba';
  const red = redFalsa();
  const usos = new Map<string, number>();
  let total = 0;
  const app = express();
  app.use(express.json({ limit: '200kb' }));
  const router = express.Router();
  router.use((req, res, next) => { res.locals.sesion = { sub: req.get('x-yo') ?? 'u1' }; next(); });
  let memoriaLenta = false;
  rutasClaude(router, () => (memoriaLenta ? new Promise(() => undefined) : Promise.resolve({ ensenanzas: [], pendientes: [] })), {
    cliente: () => new Anthropic({ apiKey: 'sk-ant-prueba', fetch: red.fetchFalso as typeof fetch, maxRetries: 0 }), plazoMs: 8_000,
    contarUso: async sub => { usos.set(sub, (usos.get(sub) ?? 0) + 1); total++; return { cuenta: usos.get(sub)!, total }; },
  });
  app.use('/api/sora', router);
  const s = app.listen(0);
  await new Promise<void>(r => s.once('listening', r));
  const base = `http://127.0.0.1:${(s.address() as { port: number }).port}/api/sora/claude`;
  const preguntar = (yo: string, señal?: AbortSignal) => fetch(base, { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-yo': yo }, body: JSON.stringify(PEDIDO), signal: señal }).then(r => r.json());
  const topePersona = process.env.WALLE_TOPE_PERSONA_DIA;
  process.env.WALLE_TOPE_PERSONA_DIA = '2';
  try {
    assert.equal((await preguntar('ana')).ok, true);
    assert.equal((await preguntar('ana')).ok, true);
    assert.deepEqual(await preguntar('ana'), { ok: false, codigo: 'LIMITE_DIA' }, 'la tercera del día ya no va a Claude');
    assert.equal((await preguntar('luis')).ok, true, 'el tope del día es por persona');
    const llamadas = red.pedidos.length;
    // La memoria se demora: se pregunta sin enseñanzas a los 3 s, no se queda esperando.
    memoriaLenta = true;
    const t0 = Date.now();
    assert.equal((await preguntar('mia')).ok, true);
    assert.ok(Date.now() - t0 < 5_000);
    assert.match(red.pedidos.at(-1)!.cuerpo.system[1].text, /\(ninguna\)/);
    memoriaLenta = false;
    // La persona se va mientras Claude piensa: se corta la llamada (no se paga una respuesta que nadie lee).
    red.respuestas.push('colgar');
    const ctrl = new AbortController();
    const va = preguntar('sol', ctrl.signal).catch(() => 'cancelada');
    await new Promise(r => setTimeout(r, 300));
    ctrl.abort();
    assert.equal(await va, 'cancelada');
    await new Promise(r => setTimeout(r, 300));
    assert.equal(red.pedidos.length, llamadas + 2, 'la llamada salió y se cortó');
  } finally {
    s.close();
    if (topePersona === undefined) delete process.env.WALLE_TOPE_PERSONA_DIA; else process.env.WALLE_TOPE_PERSONA_DIA = topePersona;
    if (antes === undefined) delete process.env.ANTHROPIC_API_KEY; else process.env.ANTHROPIC_API_KEY = antes;
  }
});

test('las muletillas («regálame», «pásame», «me das») no mandan a Claude lo que el motor sí calcula', () => {
  const c = ctx();
  for (const p of ['Regálame el inventario por CD', 'Pásame el DC por CD', 'Me das la ocupación por CD', 'Mándame el inventario por CD', 'Quiero saber el inventario de Corozal']) {
    const r = responder(p, c);
    assert.ok(r.tabla || r.valor, `el motor calcula: ${p}`);
    assert.equal(pideClaude(p, r), false, p);
  }
});

test('la ventana del resumen saca la cifra principal de cada línea y solo se abre con el resumen de la operación', async () => {
  const { cifraDeLinea, partirCifras } = await import('../src/shared/sora-explicacion.ts');
  assert.deepEqual(cifraDeLinea('Inventario regional (sin plantas) del 22/12/2026: 26.595,2 HL (+3,1 % vs. el día anterior).'),
    { etiqueta: 'Inventario regional (sin plantas)', cifra: '26.595,2', unidad: 'HL', resto: '(+3,1 % vs. el día anterior)', fecha: '22/12/2026' });
  assert.deepEqual(cifraDeLinea('Diciembre 2026 (hasta el 22/12/2026): $12,5 M netos en 345 movimientos.'),
    { etiqueta: 'Diciembre 2026', cifra: '$12,5', unidad: 'M', resto: 'netos en 345 movimientos', fecha: '22/12/2026' });
  assert.deepEqual(cifraDeLinea('Hoy: 12 solicitudes de material, 345 unidades.'), { etiqueta: 'Hoy', cifra: '12', unidad: 'solicitudes', resto: 'de material, 345 unidades', fecha: '' });
  assert.equal(cifraDeLinea('Conteo del 22/12/2026: 10 de 16 CD.')?.unidad, '');
  assert.equal(cifraDeLinea('Forecast subido el 21/12/2026, con pronóstico hasta el 28/12/2026.'), null);
  assert.equal(cifraDeLinea('Último archivo: «Activos 22.xlsx», subido el 22/12/2026 (1.234 filas).'), null);
  // Se resaltan las cifras, no las fechas, horas ni códigos de CD.
  const cifras = (t: string) => partirCifras(t).filter(p => p.cifra).map(p => p.texto);
  assert.deepEqual(cifras('CD por debajo de 99 %: AV03 97,5 %, Corozal 98 %; el 22/12/2026 a las 1:30 h.'), ['99 %', '97,5 %', '98 %']);
  assert.deepEqual(cifras('Bajas: −$1,2 M y $3.400 en 14 movimientos (+2,5 pts).'), ['−$1,2 M', '$3.400', '14', '+2,5 pts']);
  assert.equal(partirCifras('a 1 b').map(p => p.texto).join(''), 'a 1 b');
  // Abre en grande solo con el resumen de la operación; las alertas y «qué debo revisar» siguen en el chat.
  for (const p of ['dame un resumen de la operación', 'resumen general', '¿cómo va la operación?', 'regálame un resumen']) assert.ok(responder(p, ctx()).detalleResumen, p);
  for (const p of ['¿qué alertas hay?', '¿qué debo revisar?', 'novedades']) {
    const r = responder(p, ctx());
    assert.ok(r.resumen && !r.detalleResumen && r.tabla, p);
  }
});

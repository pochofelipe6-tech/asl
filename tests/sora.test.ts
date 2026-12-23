import assert from 'node:assert/strict';
import test from 'node:test';
import { aprenderDeReformulacion, entender, leerEnsenanza, leerPeriodo, normalizar, patronDe, responder, textoDia } from '../src/shared/sora.ts';
import { estudiarOperacion } from '../src/shared/sora-autoestudio.ts';
import type { Contexto, Memoria, Respuesta, VistaCualquiera } from '../src/shared/sora.ts';
import { GLOSARIO, PAGINAS, vistaBajas, vistaEstibas, vistaInventario } from '../src/shared/sora-modulos.ts';
import type { FilaInventario } from '../src/shared/inventario.ts';
import type { DocumentoEstibas } from '../src/shared/estibas.ts';
import type { FilaBaja } from '../src/shared/bajas.ts';
import { diaDeIso } from '../src/shared/t1.ts';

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
  // 17/12: Corozal 2 SKU (uno en quiebre), Santa Marta 1 SKU, Barranquilla (planta).
  fila({ piso: 40, calidad: 5, transitos: 12, frc: 10, capacidad: 100 }),
  fila({ codigo: '3000002', descripcion: 'POKER BOTELLA 330', piso: 0, frc: 4, capacidad: 100 }),
  fila({ cd: 'Santa Marta', centro: 'AV11', piso: 90, transitos: 7, frc: 30, capacidad: 120, categoria: 'Cerveza' }),
  fila({ cd: 'Barranquilla', centro: 'IAG01', piso: 1000, frc: 100, capacidad: 2000 }),
  // 16/12.
  fila({ fecha: D16, piso: 30, frc: 10, capacidad: 100 }),
  fila({ fecha: D16, cd: 'Santa Marta', centro: 'AV11', piso: 80, transitos: 3, frc: 30, capacidad: 120 }),
];
const doc = (p: Partial<DocumentoEstibas>): DocumentoEstibas => ({
  documento: '1', centro: 'AV10', destino: 'IAG01', fecha: D17, lineas: [], estibasEnvases: 10, plasticoCola: 2, madera: 15, maderaSuelta: 3, maderaFaltante: 0,
  estibasPlasticas: 0, requeridas: 12, colaPorCaja: {}, sinCaja: [], ...p,
});
const ESTIBAS = [doc({ documento: '6369768114' }), doc({ documento: '6369768115', centro: 'AV11', maderaSuelta: 5 }), doc({ documento: '6369768116', fecha: d('2026-11-30'), maderaSuelta: 100 })];
const baja = (p: Partial<FilaBaja>): FilaBaja => ({
  fecha: D17, mes: '2026-12', centro: 'AV13', cd: 'Corozal', gerencia: 'Sincelejo', ol: '', cmv: 'Z01', motivo: 'Z01', nombreMotivo: 'Vencido', grupo: 'producto', anulacion: false,
  material: '3000001', descripcion: 'AGUILA LATA 330', almacen: '', ume: '', usuario: '', cabecera: '', documento: '', unidades: 10, valor: 1_000_000, ...p,
});
const BAJAS = [baja({}), baja({ nombreMotivo: 'Roto', valor: 500_000 }), baja({ cd: 'Santa Marta', centro: 'AV11', valor: 250_000 })];

const VISTAS: VistaCualquiera[] = [vistaInventario(INVENTARIO), vistaEstibas(ESTIBAS), vistaBajas(BAJAS)];
const memoria = (): Memoria => ({ ensenanzas: [], pendientes: [] });
const ctx = (m: Memoria = memoria(), previa: Respuesta | null = null): Contexto => ({ vistas: VISTAS, glosario: GLOSARIO, memoria: m, hoy: HOY, previa: previa?.consulta ?? null });
const preguntar = (t: string, m?: Memoria, previa?: Respuesta | null) => responder(t, ctx(m, previa));

test('normaliza tildes, signos y fechas', () => {
  assert.equal(normalizar('¿Cuánto inventario hay en Montería hoy, 15-12?'), 'cuanto inventario hay en monteria hoy 15/12');
  assert.equal(normalizar('TMS D+1'), 'tms d1');
});

test('lee fechas en español', () => {
  const p = (t: string) => leerPeriodo(normalizar(t), HOY).periodo;
  assert.deepEqual([p('el 15/12')!.desde, p('el 15/12')!.hasta], [d('2026-12-15'), d('2026-12-15')]);
  assert.equal(p('ayer')!.desde, D17);
  assert.equal(p('15 de noviembre')!.desde, d('2026-11-15'));
  const r = p('del 1 al 15 de diciembre')!;
  assert.deepEqual([r.desde, r.hasta], [d('2026-12-01'), d('2026-12-15')]);
  const mes = p('en noviembre')!;
  assert.deepEqual([mes.desde, mes.hasta], [d('2026-11-01'), d('2026-11-30')]);
  const semana = p('la semana pasada')!;
  assert.deepEqual([semana.desde, semana.hasta], [d('2026-12-07'), d('2026-12-13')]);
  assert.equal(p('este mes')!.desde, d('2026-12-01'));
  assert.equal(p('inventario de corozal'), null);
  assert.equal(leerPeriodo(normalizar('tránsitos de Santa Marta ayer'), HOY).resto, 'transitos de santa marta');
});

test('inventario de un CD: el último día cargado, con la fórmula y la fuente', () => {
  const r = preguntar('¿Cuánto inventario hay en Corozal?');
  assert.equal(r.valor, '45,0 HL');
  assert.match(r.titulo!, /Inventario total · Corozal · 17\/12\/2026/);
  assert.ok(r.texto.some(t => t.includes('PT Piso + Calidad + Bloqueado')));
  // Pedido para hoy sin datos de hoy: avisa y muestra el último día.
  const hoy = preguntar('inventario de corozal hoy');
  assert.equal(hoy.valor, '45,0 HL');
  assert.ok(hoy.texto[0].includes('18/12/2026'));
});

test('la regional deja afuera las plantas, como el tablero', () => {
  assert.equal(preguntar('inventario total').valor, '135,0 HL');
  assert.equal(preguntar('inventario de barranquilla').valor, '1.000,0 HL');
});

test('perdona errores al escribir', () => {
  assert.equal(preguntar('cuanto inventaro ay en corosal').valor, '45,0 HL');
  assert.equal(preguntar('transitos de santa martha ayer').valor, '7,0 HL');
});

test('ranking, agrupación y DC', () => {
  const r = preguntar('¿Qué CD tiene más ocupación?');
  assert.equal(r.valor, 'Santa Marta: 75,0 %');
  const t = preguntar('DC por CD');
  assert.deepEqual(t.tabla!.filas.map(f => f[0]), ['Corozal', 'Santa Marta']);
  assert.equal(t.tabla!.filas[0][1], '3,2 días'); // 45 / 14
  assert.equal(t.tabla!.pie![1], '3,1 días'); // (45 + 90) / 44
  const dia = preguntar('inventario de corozal por dia');
  assert.deepEqual(dia.tabla!.filas.map(f => f[0]), [textoDia(D16), textoDia(D17)]);
});

test('sigue la conversación: «¿y en Santa Marta?», «¿y ayer?»', () => {
  const a = preguntar('tránsitos de Corozal');
  assert.equal(a.valor, '12,0 HL');
  const b = preguntar('¿y en Santa Marta?', undefined, a);
  assert.equal(b.valor, '7,0 HL');
  const c = preguntar('y el 16/12?', undefined, b);
  assert.equal(c.valor, '3,0 HL');
});

test('SKU en quiebre, por palabras del producto y conteos', () => {
  const q = preguntar('¿Cuántos SKU hay en quiebre?');
  assert.equal(q.valor, '1 SKU');
  const lista = preguntar('skus en quiebre en corozal');
  assert.equal(lista.tabla!.filas[0][1], '3000002');
  assert.equal(preguntar('inventario de aguila en corozal').valor, '45,0 HL');
  assert.equal(preguntar('cuantos skus hay en corozal').valor, '2');
});

test('estibas y bajas', () => {
  assert.equal(preguntar('¿Cuántas estibas vacías se facturaron este mes?').valor, '8');
  assert.equal(preguntar('estibas vacias en noviembre').valor, '100');
  const b = preguntar('bajas por motivo');
  assert.deepEqual(b.tabla!.filas.map(f => f[0]), ['Vencido', 'Roto']);
  assert.equal(preguntar('valor de bajas de corozal').valor, '$1.500.000');
  assert.equal(preguntar('cuantas bajas hubo').valor, '3');
});

test('aprende datos, sinónimos y respuestas, y los olvida', () => {
  const l = leerEnsenanza('Walle, aprende que AV03 es el CD de Sabanalarga');
  assert.deepEqual(l, { tipo: 'dato', tema: 'AV03', texto: 'AV03 es el CD de Sabanalarga' });
  assert.deepEqual(leerEnsenanza('cuando diga la costa me refiero a Santa Marta'), { tipo: 'sinonimo', tema: 'la costa', texto: 'Santa Marta' });
  assert.deepEqual(leerEnsenanza('si te preguntan cuál es la meta de ocupación responde 85 %'), { tipo: 'respuesta', tema: 'cuál es la meta de ocupación', texto: '85 %' });
  assert.deepEqual(leerEnsenanza('olvida AV03'), { olvidar: 'AV03' });
  assert.equal(leerEnsenanza('¿cuánto inventario hay?'), null);

  const m = memoria();
  const fecha = '2026-12-18T12:00:00.000Z';
  m.ensenanzas.push({ id: '1', tipo: 'dato', tema: 'AV03', texto: 'AV03 es el CD de Sabanalarga', usuario: 'Ana', fecha });
  m.ensenanzas.push({ id: '2', tipo: 'sinonimo', tema: 'la costa', texto: 'Santa Marta', usuario: 'Ana', fecha });
  m.ensenanzas.push({ id: '3', tipo: 'respuesta', tema: 'cuál es la meta de ocupación', texto: 'La meta es 85 %.', usuario: 'Ana', fecha });
  assert.ok(preguntar('¿qué es AV03?', m).texto[0].includes('Sabanalarga'));
  assert.equal(preguntar('inventario de la costa', m).valor, '90,0 HL');
  assert.equal(preguntar('¿Cuál es la meta de ocupación?', m).texto[0], 'La meta es 85 %.');
  assert.equal(preguntar('olvida AV03', m).olvidar, 'AV03');
});

test('glosario, seguimiento y lo que no entiende', () => {
  assert.ok(preguntar('¿Qué es el DC?').texto[0].includes('días de cobertura'));
  const s = preguntar('¿cómo vamos?');
  assert.ok(s.tabla!.filas.some(f => f[1].includes('SKU en quiebre: 1')));
  const no = preguntar('¿cómo está el clima en Bogotá?');
  assert.equal(no.noEntendida, true);
});

test('resumen general de toda la app: una fila por módulo, lo urgente primero y los módulos sin datos', () => {
  const resumenes = [
    { modulo: 'Seguimiento T1', ruta: '/t1', claves: ['t1', 'seguimiento t1'], lineas: [{ texto: 'ATCT del 17/12/2026: 45 min.', nivel: 'info' as const }, { texto: 'Corozal pasó de 60 min.', nivel: 'alerta' as const }] },
    { modulo: 'Forecast', ruta: '/forecast', claves: ['forecast'], lineas: [] },
  ];
  const c = { ...ctx(), resumenes };
  for (const p of ['dame un resumen', 'resumen general de todo el aplicativo', 'dame un resumen de todas las operaciones', '¿cómo vamos?']) {
    const r = responder(p, c);
    assert.equal(r.titulo, 'Resumen general de la operación', p);
    // Como el menú: primero Warehouse y después Service Level.
    assert.deepEqual(r.tabla!.filas.map(f => f[0]), ['Seguimiento T1', 'Bajas', 'Control de estibas', 'Productos bloqueados', 'Inventario Regional Norte'], p);
  }
  const r = responder('dame un resumen', c);
  assert.ok(r.tabla!.filas[4][1].includes('SKU en quiebre: 1'));
  // Productos bloqueados (Warehouse) sale del mismo inventario.
  assert.match(r.tabla!.filas[3][1], /^Bloqueado del \d{2}\/\d{2}\/\d{4}: /);
  assert.equal(r.tabla!.filas[0][2], 'Revisar');
  assert.match(r.texto.join(' '), /Lo más urgente: .*Seguimiento T1, Corozal pasó de 60 min/);
  assert.match(r.texto.join(' '), /Sin datos cargados todavía: Forecast\./);
  assert.ok(r.voz!.startsWith('Resumen general. Así va la operación'));
  // Solo Warehouse o solo Service Level (también mal escritos); si nombra los dos, toda la operación.
  for (const p of ['dame un resumen de solo warehouse', 'resumen de wharehouse', 'resumen de whare house', 'resumen del almacén']) {
    const w = responder(p, c);
    assert.equal(w.titulo, 'Resumen de Warehouse', p);
    assert.deepEqual(w.tabla!.filas.map(f => f[0]), ['Seguimiento T1', 'Bajas', 'Control de estibas', 'Productos bloqueados'], p);
    assert.deepEqual(w.detalleResumen!.grupo, 'warehouse', p);
  }
  for (const p of ['dame un resumen de solo service level', 'resumen de servcielevel', 'resumen de servicel level', 'resumen del nivel de servicio']) {
    const s = responder(p, c);
    assert.equal(s.titulo, 'Resumen de Service Level', p);
    assert.deepEqual(s.tabla!.filas.map(f => f[0]), ['Inventario Regional Norte'], p);
    assert.deepEqual(s.detalleResumen!.sinDatos, ['Forecast'], p);
    assert.match(s.texto[0], /^Así va Service Level con los últimos datos de 1 módulo/, p);
  }
  assert.equal(responder('resumen de warehouse y service level', c).titulo, 'Resumen general de la operación');
  assert.equal(responder('muéstrame el resumen de warehouse', c).titulo, 'Resumen de Warehouse');
  // El resumen de un módulo: su seguimiento completo.
  assert.equal(responder('resumen de bajas', c).titulo, 'Seguimiento de Bajas');
  assert.deepEqual(responder('resumen de T1', c).texto, ['ATCT del 17/12/2026: 45 min.', 'Corozal pasó de 60 min.']);
});

test('entender no agrupa por «día» cuando solo se dice «del día»', () => {
  const { periodo, resto } = leerPeriodo(normalizar('el inventario del dia de corozal'), HOY);
  const c = entender(resto, periodo, VISTAS, null)!;
  assert.equal(c.agrupar, null);
});

test('la memoria del servidor: enseñar, reemplazar, olvidar y preguntas pendientes', async () => {
  const { cambiarMemoria } = await import('../src/server/sora.ts');
  const m = memoria();
  assert.equal(cambiarMemoria(m, { accion: 'pendiente', pregunta: '¿Cuál es la meta?' }, 'Ana'), null);
  assert.equal(cambiarMemoria(m, { accion: 'pendiente', pregunta: 'cual es la meta' }, 'Luis'), null);
  assert.equal(m.pendientes.length, 1);
  assert.equal(cambiarMemoria(m, { accion: 'ensenar', tipo: 'respuesta', tema: 'cuál es la meta', texto: '85 %', resuelve: '¿Cuál es la meta?' }, 'Ana'), null);
  assert.equal(m.pendientes.length, 0);
  cambiarMemoria(m, { accion: 'ensenar', tipo: 'respuesta', tema: 'Cuál es la meta', texto: '90 %' }, 'Luis');
  assert.deepEqual(m.ensenanzas.map(e => [e.texto, e.usuario]), [['90 %', 'Luis']]);
  cambiarMemoria(m, { accion: 'ensenar', tipo: 'dato', tema: 'AV03', texto: 'AV03 es Sabanalarga' }, 'Ana');
  cambiarMemoria(m, { accion: 'olvidar', tema: 'AV03' }, 'Ana');
  assert.equal(m.ensenanzas.length, 1);
  assert.equal(cambiarMemoria(m, { accion: 'ensenar', tipo: 'otro', tema: 'x', texto: 'y' }, 'Ana'), 'La enseñanza no es válida.');
  assert.equal(cambiarMemoria(m, { accion: 'borrar', id: m.ensenanzas[0].id }, 'Ana'), null);
  assert.equal(m.ensenanzas.length, 0);
});

test('«más baja» es orden, no el módulo Bajas; y lo que no tiene que ver no hereda la pregunta anterior', () => {
  assert.equal(preguntar('¿Qué CD tiene la ocupación más baja?').valor, 'Corozal: 45,0 %');
  assert.equal(preguntar('¿Qué CD tiene más bajas?').valor, 'Corozal: $1,5 M');
  const a = preguntar('inventario de corozal');
  assert.equal(preguntar('¿cuál es el clima?', undefined, a).noEntendida, true);
  assert.equal(preguntar('¿y antier?', undefined, a).valor, '30,0 HL');
});

test('una palabra conocida no se lee como otra parecida («planta» no es «plata»)', () => {
  const r = preguntar('estibas por planta');
  assert.equal(r.consulta?.agrupar, 'planta');
  assert.ok(r.tabla?.filas.length);
});

// ---------- Lo que Walle aprende por su cuenta ----------

/** 30 días de inventario normal (Corozal ~100 HL, Santa Marta ~200 HL, tránsitos todos los días) y un último día raro. */
function operacion(): VistaCualquiera[] {
  const filas: FilaInventario[] = [];
  for (let i = 0; i < 30; i++) {
    const fecha = D17 - 29 + i, ultimo = i === 29;
    filas.push(fila({ fecha, piso: ultimo ? 40 : 100 + (i % 3), transitos: ultimo ? 0 : 20, frc: 10, capacidad: 300 }));
    filas.push(fila({ fecha, cd: 'Santa Marta', centro: 'AV11', piso: 200 + (i % 2) * 2, transitos: ultimo ? 0 : 10, frc: 20, capacidad: 400 }));
  }
  return [vistaInventario(filas)];
}

test('estudia por su cuenta: aprende lo normal y nota lo que se sale', () => {
  const vistas = operacion();
  const a = estudiarOperacion(vistas, HOY);
  const p = patronDe(a, 'inventario', 'inventario', 'Corozal')!;
  assert.equal(p.dias, 30);
  assert.ok(p.bajo >= 100 && p.alto <= 102);
  const textos = a.hallazgos.map(h => h.texto);
  assert.ok(textos.some(t => t.startsWith('Inventario total en Corozal el 17/12/2026: 40,0 HL, por debajo de lo normal')), textos.join('\n'));
  // Tránsitos en cero en todos lados: un solo aviso (el total), no uno por CD.
  const ceros = textos.filter(t => t.includes('¿Faltó subir el archivo'));
  assert.equal(ceros.length, 1);
  assert.ok(ceros[0].startsWith('Tránsitos en la regional'));
  assert.equal(a.hallazgos[0].nivel, 'alerta');
});

test('responde con lo aprendido: lo normal, «¿es normal?», «¿algo raro?» y «¿cómo viene?»', () => {
  const vistas = operacion();
  const c = (previa: Respuesta | null = null): Contexto => ({ vistas, glosario: GLOSARIO, memoria: memoria(), hoy: HOY, previa: previa?.consulta ?? null, estudio: estudiarOperacion(vistas, HOY) });
  const r = responder('inventario de corozal', c());
  assert.equal(r.valor, '40,0 HL');
  assert.ok(r.texto.some(t => t.includes('Está por debajo de lo normal')), r.texto.join('\n'));
  assert.equal(responder('¿es normal?', c(r)).valor, 'Está por debajo de lo normal');
  assert.equal(responder('¿es normal el inventario de santa marta?', c()).valor, 'Sí, es normal');
  const raro = responder('¿algo raro?', c());
  assert.ok(raro.tabla!.filas.some(f => f[1].includes('¿Faltó subir el archivo')));
  assert.equal(responder('¿cómo viene el inventario de santa marta?', c()).valor, 'Estable');
  const porCd = responder('inventario por cd', c());
  assert.ok(porCd.tabla!.columnas.includes('Frente a lo normal'));
});

test('aprende por su cuenta un sinónimo cuando le reformulan la pregunta, y solo si así entiende la de antes', () => {
  const r1 = preguntar('cuanto zumbido hay en corozal');
  assert.deepEqual(r1.desconocidas, ['zumbido']);
  const pregunta2 = 'cuanto transito hay en corozal';
  const r2 = preguntar(pregunta2);
  assert.deepEqual(aprenderDeReformulacion({ pregunta: 'cuanto zumbido hay en corozal', desconocidas: r1.desconocidas! }, pregunta2, r2, ctx()), { tema: 'zumbido', texto: 'transito' });
  // Otra pregunta distinta no enseña nada.
  const r3 = preguntar('inventario de santa marta');
  assert.equal(aprenderDeReformulacion({ pregunta: 'cuanto zumbido hay en corozal', desconocidas: ['zumbido'] }, 'inventario de santa marta', r3, ctx()), null);
  const r4 = preguntar('inventario de corozal');
  assert.equal(aprenderDeReformulacion({ pregunta: 'cuanto zumbido hay', desconocidas: ['zumbido'] }, 'inventario de corozal', r4, ctx()), null);
});

test('lo que aprende por su cuenta queda a su nombre en la memoria', async () => {
  const { cambiarMemoria, POR_SU_CUENTA } = await import('../src/server/sora.ts');
  const m = memoria();
  m.pendientes.push({ pregunta: 'cuanto zumbido hay en corozal', usuario: 'Ana', fecha: '' });
  assert.equal(cambiarMemoria(m, { accion: 'ensenar', tipo: 'sinonimo', tema: 'zumbido', texto: 'transito', sola: true, resuelve: 'cuanto zumbido hay en corozal' }, 'Ana'), null);
  assert.equal(m.ensenanzas[0].usuario, POR_SU_CUENTA);
  assert.equal(m.pendientes.length, 0);
});

test('sabe quién es', () => {
  assert.equal(preguntar('¿Quién eres?').texto[0], 'Hola, soy Walle, tu asistente más insano.');
  assert.equal(preguntar('¿cómo te llamas?').titulo, 'Hola, soy Walle');
  assert.ok(preguntar('hola').texto[0].startsWith('Hola, soy Walle, tu asistente más insano.'));
  // Su nombre, escrito o dictado de varias formas (y el de antes) no estorba la pregunta.
  const inventario = preguntar('cuanto inventario hay en corozal').valor;
  assert.ok(inventario);
  for (const n of ['Walle', 'WALL-E', 'wall e', 'Wally', 'WALL·E', 'guali', 'Sora']) {
    assert.ok(preguntar('Hola ' + n).texto[0].startsWith('Hola, soy Walle'), n);
    assert.equal(preguntar(n + ', ¿cuánto inventario hay en Corozal?').valor, inventario, n);
  }
});

test('navega por la app: abre módulos, respeta permisos y no confunde preguntas de datos', () => {
  const ir = (t: string, extra: Partial<Contexto> = {}) => responder(t, { ...ctx(), paginas: PAGINAS, aqui: '/inventario', ...extra });
  assert.equal(ir('abre el módulo de bajas').ir?.ruta, '/bajas');
  assert.equal(ir('Walle, llévame a control de estibas por favor').ir?.ruta, '/estibas');
  assert.equal(ir('ve al inicio').ir?.ruta, '/modulos');
  assert.equal(ir('abre la carga de datos').ir?.ruta, '/carga-datos');
  assert.equal(ir('abre el inventatio').ir, undefined); // ya está en Inventario
  assert.equal(ir('abre el inventatio').texto[0], 'Ya estás en Inventario Regional Norte.');
  assert.equal(ir('abre inventario', { aqui: '/bajas' }).ir?.ruta, '/inventario');
  assert.equal(ir('abre service level').ir?.ruta, '/modulos#service-level');
  // Usuarios: solo administradores.
  assert.equal(ir('abre usuarios').ir, undefined);
  assert.equal(ir('abre usuarios', { esAdmin: true }).ir?.ruta, '/usuarios');
  // «Muéstrame…» con más cosas es una pregunta de datos.
  assert.equal(ir('muéstrame el inventario de corozal').ir, undefined);
  assert.equal(ir('muéstrame el inventario de corozal').valor, '45,0 HL');
  assert.equal(ir('muéstrame las bajas', { aqui: '/modulos' }).ir?.ruta, '/bajas');
  // Lo que no existe: ofrece los módulos.
  const nada = ir('abre la nevera');
  assert.equal(nada.ir, undefined);
  assert.ok(nada.sugerencias!.includes('Abre Bajas'));
  assert.ok(!nada.sugerencias!.includes('Abre Usuarios'));
  assert.ok(ir('¿qué módulos hay?').sugerencias!.includes('Abre Seguimiento T1'));
});

test('abre pestañas y pone filtros dentro de los módulos', () => {
  const ir = (t: string, aqui = '/modulos', extra: Partial<Contexto> = {}) => responder(t, { ...ctx(), paginas: PAGINAS, aqui, ...extra });
  const pedido = (r: Respuesta) => { const u = new URL(r.ir!.ruta, 'http://x'); return { camino: u.pathname, hash: u.hash, q: [...u.searchParams] }; };
  // «Abre inventario de Corozal»: con el CD, también por su código y con errores al escribir.
  for (const t of ['abre inventario de Corozal', 'abre inventario de AV13', 'abre el inventario de corosal']) {
    assert.deepEqual(pedido(ir(t)), { camino: '/inventario', hash: '', q: [['walle', '1'], ['cd', 'Corozal']] }, t);
  }
  assert.match(ir('abre inventario de Corozal').texto[0], /filtrado por CD Corozal/);
  // Pestaña + CD + fecha.
  assert.deepEqual(pedido(ir('abre inventario de santa marta en la pestaña seg día de ayer')).q,
    [['walle', '1'], ['pestana', 'Seg Día'], ['desde', '2026-12-17'], ['hasta', '2026-12-17'], ['cd', 'Santa Marta']]);
  assert.deepEqual(pedido(ir('abre ocupación cds')).q, [['walle', '1'], ['pestana', 'Ocupación CDs']]);
  assert.deepEqual(pedido(ir('abre la pestaña OS')).q, [['walle', '1'], ['pestana', 'OS']]);
  assert.deepEqual(pedido(ir('abre inventario en la pestaña inventarios')).q, [['walle', '1'], ['pestana', 'Inventarios']]);
  // El nombre de la página no es una pestaña.
  assert.equal(ir('abre inventario regional norte').ir?.ruta, '/inventario');
  // Bajas: mes y CD; la gerencia se vuelve sus CD (Bajas no filtra por gerencia).
  assert.deepEqual(pedido(ir('abre bajas de diciembre en santa marta')).q, [['walle', '1'], ['desde', '2026-12-01'], ['hasta', '2026-12-31'], ['cd', 'Santa Marta']]);
  // Un mes sin datos no se pone: lo avisa.
  const sinDatos = ir('abre bajas de noviembre en santa marta');
  assert.deepEqual(pedido(sinDatos).q, [['walle', '1'], ['cd', 'Santa Marta']]);
  assert.match(sinDatos.texto[1], /Bajas tiene datos del 17\/12\/2026 al 17\/12\/2026: de noviembre 2026 no hay/);
  assert.deepEqual(pedido(ir('abre bajas del motivo vencido')).q, [['walle', '1'], ['motivo', 'Vencido']]);
  const gerencia = ir('abre bajas de la gerencia sincelejo');
  assert.deepEqual(pedido(gerencia).q, [['walle', '1'], ['cd', 'Corozal'], ['cd', 'Santa Marta']]); // en los datos de prueba, los dos son de Sincelejo
  assert.match(gerencia.texto[1], /no filtra por gerencia/);
  // Lo que no entiende lo dice y abre sin ese filtro.
  const raro = ir('abre bajas de marcianos');
  assert.equal(raro.ir?.ruta, '/bajas');
  assert.match(raro.texto[1], /No entendí «marciano/);
  assert.match(ir('abre t1 de corozal').texto[1], /todavía no sé poner filtros/);
  // Desde el módulo donde está: «filtra por…», «pon la pestaña…», conservando la pestaña abierta.
  const aqui = ir('filtra por corozal', '/inventario#seg-dia');
  assert.deepEqual(pedido(aqui), { camino: '/inventario', hash: '#seg-dia', q: [['walle', '1'], ['cd', 'Corozal']] });
  assert.equal(aqui.texto[0], 'Listo, filtrado por CD Corozal.');
  assert.deepEqual(pedido(ir('pon la pestaña OS', '/inventario')).q, [['walle', '1'], ['pestana', 'OS']]);
  assert.deepEqual(pedido(ir('pon diciembre', '/bajas')).q, [['walle', '1'], ['desde', '2026-12-01'], ['hasta', '2026-12-31']]);
  assert.equal(ir('filtra por corozal', '/modulos').ir, undefined); // en el inicio no hay filtros: es una pregunta
  // Sin los datos del módulo, espera a tenerlos para entender «Corozal» (la burbuja responde «abre bajas» enseguida).
  assert.equal(ir('abre bajas de corozal', '/modulos', { vistas: [] }).ir?.esperar, true);
  assert.equal(ir('abre bajas', '/modulos', { vistas: [] }).ir?.esperar, undefined);
});

test('las pestañas que Walle abre en Inventario son las del módulo', async () => {
  const { HOJAS } = await import('../src/shared/hojas-inventario-definiciones.ts');
  const inventario = PAGINAS.find(p => p.ruta === '/inventario')!;
  assert.deepEqual(inventario.pestanas, ['Ocupación', ...HOJAS.map(h => h.nombre)]);
});

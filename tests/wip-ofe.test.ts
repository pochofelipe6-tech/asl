import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { gzipSync } from 'node:zlib';
import type pg from 'pg';
import { diaDeIso, semanaDe } from '../src/shared/t1.ts';
import { CDS_NORTE_WIP, COLUMNAS_WIP, calcularWip, cdNorteWip, columnasDeCentro, diaDeNombreArchivo, esEncabezadoWip, esEncabezadoWipCentro, filasWip, leerWip, leerWipCentro, opcionesWip, soloDias, soloNorte, validarColumnasWip } from '../src/shared/wip.ts';
import { CDS_FMS, COLUMNAS_FMS, calcularOfe, filasFms, leerFms, listaMontacargas, opcionesOfe, revisarMontacargas, validarColumnasFms } from '../src/shared/ofe.ts';
import { MONTACARGAS } from '../src/shared/montacargas.ts';
import { rutasOfe, rutasWip } from '../src/server/t1.ts';
import { baseFalsa } from './base-cargas-falsa.ts';

const d = diaDeIso;
const cerca = (a: number | null | undefined, b: number) => assert.ok(a !== null && a !== undefined && Math.abs(a - b) < 1e-9, `${a} ≠ ${b}`);
const _ = null;

// Fecha, CD, 0. Pendiente … 8. Finalizado, Total DTs
const wipCrudo: unknown[][] = [
  [...COLUMNAS_WIP],
  [d('2026-11-03'), 'La Arenosa', 1, 0, 0, 0, 2, 1, 1, 2, 3, 10],
  [d('2026-11-04'), 'Galapa', 5, _, _, _, _, _, _, _, _, 5],
  [d('2026-10-20'), 'galapa', _, _, _, _, _, _, _, _, 4, 8],
  [d('2026-11-03'), 'CD Desconocido', _, _, _, _, _, _, _, _, 4, 4],
  [d('2026-11-05'), 'Galapa', 1, _, _, _, _, _, _, _, _, 0],
];

test('lee Data WIP y aplica la suma de vacíos como en DAX', () => {
  assert.ok(esEncabezadoWip(COLUMNAS_WIP));
  assert.ok(!esEncabezadoWip(COLUMNAS_FMS));
  const l = leerWip(wipCrudo);
  assert.equal(l.filas, 4);
  assert.deepEqual(l.omitidas, [{ fila: 6, motivo: 'Total DTs o estados no válidos' }]);
  assert.equal(validarColumnasWip(l.columnas), null);
  assert.equal(validarColumnasWip({ ...l.columnas, tipo: 'fms' }), 'El tipo de archivo no coincide.');
  const [arenosa, galapa, galapaOct, desconocido] = filasWip(l.columnas);
  cerca(arenosa.armado, 0.9); cerca(arenosa.verificacion, 0.6); cerca(arenosa.montacargas, 0.5); cerca(arenosa.wip, 2 / 3);
  assert.deepEqual([arenosa.cd, arenosa.gerencia, arenosa.ol], ['La Arenosa', 'Barranquilla', 'LIS']);
  assert.deepEqual([galapa.armado, galapa.verificacion, galapa.montacargas, galapa.wip, galapa.finalizados], [null, null, null, null, 0], 'todo vacío queda vacío');
  assert.equal(galapaOct.cd, 'Galapa', 'el CD no distingue mayúsculas');
  cerca(galapaOct.armado, 0.5);
  assert.equal(desconocido.cd, '');
  assert.deepEqual(opcionesWip(filasWip(l.columnas)).sinCd, ['CD Desconocido']);
});

// WIP nacional por centro (hoja "Validador" del 27/11/2026): sin fecha, con todos los CD del país.
const wipCentro: unknown[][] = [
  ['centro', '0. Pendiente', '1. En Pausa', '2. Liberado', '3. Asignado', '4. Armado', '5. En verificacion', '6. Verificados', '7. En Cargue', '8. Finalizado', 'Total', 'Usabilidad.', _, _],
  ['Caucasia', _, _, _, _, _, _, 8, _, _, 8, 1, _, 'Turbaco'],
  ['Cucuta', _, _, _, _, 12, _, _, 1, 60, 73, 0.8219, _, 'Valledupar'],
  ['Santa Marta', _, _, _, _, _, _, 11, _, 34, 45, 0.7556, _, 'Caucasia'],
  ['Autosur', _, _, 2, _, 60, 3, 17, _, 31, 113, 0.2743, _, 'Torices UDC'],
  ['Itagui T2', 4, _, _, 2, 2, _, 82, _, _, 90, 0.9111, _, _],
  ['CARTAGENA KA', _, _, _, _, _, _, _, _, 5, 5, 1, _, _],
  ['Torices UDC', _, _, _, _, 1, _, _, _, 1, 3, 0, _, _],
  ['Monteria', _, _, _, _, _, _, _, _, _, _, _, _, _],
  ['Cucuta', 1, _, _, _, _, _, _, _, _, 1, 0, _, _],
  [_, _, _, _, _, _, _, _, _, _, _, _, _, 'Apartado'],
  ['Total general', 4, _, 2, 2, 75, 3, 118, 1, 131, 338, _, _, _],
];

test('WIP nacional por centro: solo la Regional Norte, en el formato de Data WIP con la fecha confirmada', () => {
  assert.ok(esEncabezadoWipCentro(wipCentro[0]));
  assert.ok(!esEncabezadoWipCentro(COLUMNAS_WIP) && !esEncabezadoWip(wipCentro[0]), 'los dos formatos no se confunden');
  assert.deepEqual([cdNorteWip('Torices UDC'), cdNorteWip('CARTAGENA KA'), cdNorteWip('Montería'), cdNorteWip('Itagui T2')], ['UDC Torices', 'Cartagena Ka', 'Monteria', null]);
  assert.equal(CDS_NORTE_WIP.length, 17);

  const l = leerWipCentro(wipCentro);
  assert.deepEqual(l.filas.map(f => [f.cd, f.total, f.suma]), [['Cartagena Ka', 5, 5], ['Caucasia', 8, 8], ['Cucuta', 73, 73], ['Santa Marta', 45, 45], ['UDC Torices', 3, 2]]);
  assert.equal(l.filas[4].centro, 'Torices UDC');
  assert.deepEqual(l.otros, ['Autosur', 'Itagui T2'], 'los de otras regionales no se guardan (ni la fila de total)');
  assert.deepEqual(l.omitidas.map(o => o.fila), [9, 10], 'Monteria sin total y Cucuta repetido');
  assert.throws(() => leerWipCentro([wipCentro[0], wipCentro[4]]), /ningún CD de la Regional Norte/);

  const c = columnasDeCentro(d('2026-11-27'), l.filas);
  assert.equal(validarColumnasWip(c), null, 'el servidor lo acepta como Data WIP');
  const filas = filasWip(c);
  assert.ok(filas.every(f => f.fecha === d('2026-11-27')));
  const cucuta = filas.find(f => f.cd === 'Cucuta')!;
  cerca(cucuta.armado, 73 / 73); cerca(cucuta.verificacion, 61 / 73); cerca(cucuta.montacargas, 61 / 73);
  assert.equal(filas.find(f => f.cdArchivo === 'UDC Torices')!.gerencia, 'Cartagena', 'UDC Torices se reconoce en WIP');
  assert.deepEqual(opcionesWip(filas).sinCd, []);
});

test('Data WIP con fechas: se quitan los CD de otras regionales y se guardan solo los días elegidos', () => {
  const { columnas, otros } = soloNorte(leerWip(wipCrudo).columnas);
  assert.deepEqual(otros, ['CD Desconocido']);
  assert.equal(columnas.fecha.length, 3);
  assert.deepEqual(columnas.cds, ['La Arenosa', 'Galapa'], 'el nombre queda como en WIP');
  assert.equal(validarColumnasWip(columnas), null);
  const unDia = soloDias(columnas, new Set([d('2026-11-04')]));
  assert.deepEqual([unDia.fecha, unDia.cds, unDia.cd, unDia.total], [[d('2026-11-04')], ['Galapa'], [0], [5]], 'la lista de CD queda solo con los que se usan');
  assert.equal(validarColumnasWip(unDia), null);
  assert.equal(soloDias(columnas, new Set([d('2026-11-03'), d('2026-10-20')])).fecha.length, 2);
});

test('la fecha del WIP por centro sale del nombre del archivo cuando lo dice', () => {
  const hoy = d('2026-11-30');
  const iso = (n: number | null) => (n === null ? null : new Date(Date.UTC(1899, 11, 30) + n * 86_400_000).toISOString().slice(0, 10));
  assert.equal(iso(diaDeNombreArchivo('Data WIP 27.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('Data WIP 27 (1).xlsx', hoy)), '2026-11-27', 'el (1) del navegador no cuenta');
  assert.equal(iso(diaDeNombreArchivo('WIP 30.xlsx', d('2026-12-02'))), '2026-11-30', 'un día que aún no llega es del mes anterior');
  assert.equal(iso(diaDeNombreArchivo('WIP 27-11.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 27 nov.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 27 de noviembre.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 27/11/2026.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 2026-11-27.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 20261127.xlsx', hoy)), '2026-11-27');
  assert.equal(iso(diaDeNombreArchivo('WIP 15-12.xlsx', hoy)), '2025-12-15', 'sin año y aún no llega: el año pasado');
  for (const nombre of ['Data WIP.xlsx', 'Data WIP (1).xlsx', 'WIP T2.xlsx', 'WIP 3 y 4.xlsx', 'WIP 31-02.xlsx', 'WIP 2026-12-01.xlsx']) assert.equal(diaDeNombreArchivo(nombre, hoy), null, nombre);
});

test('tarjetas, tabla por CD y tendencia semanal del WIP', () => {
  const filas = filasWip(leerWip(wipCrudo).columnas);
  const nov = { desde: d('2026-11-01'), hasta: d('2026-11-30') };
  const r = calcularWip(filas, nov);
  assert.equal(r.tarjetas.filas, 3);
  cerca(r.tarjetas.wip, (2 / 3 + 1) / 2);
  cerca(r.tarjetas.armado, (0.9 + 1) / 2);
  assert.deepEqual([r.tarjetas.finalizados, r.tarjetas.total], [7, 19]);
  const soloGalapa = calcularWip(filas, { ...nov, cds: ['galapa'] });
  assert.equal(soloGalapa.tarjetas.filas, 1);
  assert.equal(soloGalapa.tarjetas.wip, null, 'los vacíos no entran al promedio');
  assert.deepEqual(soloGalapa.porCd.map(c => c.cd), ['Galapa', 'La Arenosa'], 'la tabla por CD no depende del filtro de CD');
  assert.deepEqual(soloGalapa.porSemana.map(s => s.semana), [semanaDe(d('2026-10-20')), semanaDe(d('2026-11-04'))], 'la semana no depende del rango de fechas');
  cerca(soloGalapa.porSemana[0].wip, 0.5);
  assert.deepEqual(r.mapa.cds, ['Galapa', 'La Arenosa']);
  cerca(r.mapa.valores[1][r.mapa.fechas.indexOf(d('2026-11-03'))]!.armado, 0.9);
});

// Forklift (# de chasis), Horas ralenti, Horas carga, Horas movimiento, Fecha, Turno
const fmsCrudo: unknown[][] = [
  [...COLUMNAS_FMS],
  ['308FGJ35-35321', 2, 3, 3, d('2026-10-01'), ' a '],
  ['308FGJ35-68176', _, _, 6, d('2026-10-01'), 'B'],
  ['XYZ-NO-EXISTE', 1, 1, 1, d('2026-10-02'), 'C'],
  ['308FGJ35-35321', _, _, _, d('2026-10-02'), 'c'],
  ['308FGJ35-35321', 'abc', 1, 1, d('2026-10-03'), 'A'],
];

test('lee Data FMS y cruza el chasis con la lista de montacargas', () => {
  const l = leerFms(fmsCrudo);
  assert.equal(l.filas, 4);
  assert.deepEqual(l.omitidas, [{ fila: 6, motivo: 'Horas no válidas' }]);
  assert.equal(validarColumnasFms(l.columnas), null);
  assert.equal(validarColumnasFms(leerWip(wipCrudo).columnas), 'El tipo de archivo no coincide.');
  const [a, b, sinLista, vacia] = filasFms(l.columnas);
  assert.deepEqual([a.cd, a.maquina, a.turno], ['La Arenosa', '328', 'A']);
  cerca(a.ofe, 0.25); cerca(a.pCarga, 3 / 8); cerca(a.pMovimiento, 6 / 8); cerca(a.encendido, 8);
  assert.equal(b.pCarga, null); cerca(b.ofe, 0.25); cerca(b.encendido, 6);
  assert.equal(sinLista.cd, '');
  assert.deepEqual([vacia.turno, vacia.encendido, vacia.ofe], ['C', null, null]);
  const o = opcionesOfe(filasFms(l.columnas));
  assert.deepEqual(o.cds, ['Galapa', 'La Arenosa']);
  assert.deepEqual(o.turnos, ['A', 'B', 'C']);
});

test('indicadores de OFE solo con montacargas con CD', () => {
  const filas = filasFms(leerFms(fmsCrudo).columnas);
  const oct = { desde: d('2026-10-01'), hasta: d('2026-10-31') };
  const r = calcularOfe(filas, oct);
  assert.deepEqual([r.tarjetas.filas, r.tarjetas.ralenti, r.tarjetas.carga, r.tarjetas.movimiento, r.tarjetas.encendido, r.tarjetas.maquinas], [3, 2, 3, 9, 14, 2]);
  cerca(r.tarjetas.ofe, 0.25);
  assert.deepEqual(r.sinCd, { filas: 1, forklifts: ['XYZ-NO-EXISTE'] });
  assert.deepEqual(r.porMaquina.map(m => m.maquina), ['328', '571'], 'ordenado por ralentí');
  assert.equal(r.porTurno.find(t => t.turno === 'C')!.ralenti, null);
  assert.equal(calcularOfe(filas, { ...oct, maquinas: ['571'] }).tarjetas.filas, 1);
  assert.equal(calcularOfe(filas, { ...oct, turnos: ['C'] }).tarjetas.ofe, null);
  assert.equal(calcularOfe(filas, { ...oct, cds: ['galapa'] }).tarjetas.maquinas, 1);
});

test('las API de WIP y OFE guardan solo su propio archivo', async () => {
  const { pool } = baseFalsa();
  const sesion = (req: express.Request) => (req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null);
  const app = express();
  app.use('/api/wip', rutasWip(pool, sesion));
  app.use('/api/ofe', rutasOfe(pool, sesion));
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  try {
    const base = `http://127.0.0.1:${(server.address() as { port: number }).port}/api`;
    const h = { 'x-test-user': '1' };
    const wip = gzipSync(JSON.stringify(leerWip(wipCrudo).columnas));
    const fms = gzipSync(JSON.stringify(leerFms(fmsCrudo).columnas));
    const subir = (ruta: string, body: Buffer) => fetch(`${base}/${ruta}`, { method: 'POST', headers: { ...h, 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent('Data WIP.xlsx') }, body });
    assert.equal((await fetch(`${base}/wip/estado`)).status, 401);
    assert.equal((await subir('wip/cargar/fms', fms)).status, 404, 'WIP no acepta el tipo de OFE');
    assert.equal((await subir('wip/cargar/wip', fms)).status, 400, 'archivo cruzado');
    const ok = await subir('wip/cargar/wip', wip);
    assert.equal(ok.status, 201);
    const respuesta = await ok.json();
    assert.deepEqual([respuesta.tipo, respuesta.filas, respuesta.desde, respuesta.hasta], ['wip', 4, '2026-10-20', '2026-11-04']);
    assert.equal((await subir('ofe/cargar/fms', fms)).status, 201);
    assert.deepEqual(Object.keys(await (await fetch(`${base}/wip/estado`, { headers: h })).json()), ['wip']);
    assert.equal((await (await fetch(`${base}/ofe/estado`, { headers: h })).json()).fms.filas, 4);
    assert.equal((await (await fetch(`${base}/ofe/datos/fms`, { headers: h })).json()).tipo, 'fms');
    assert.equal((await fetch(`${base}/ofe/datos/wip`, { headers: h })).status, 404);

    // Archivo del día: reemplaza el 4 de noviembre (otro CD y otros estados) y suma el 6; los demás días se conservan.
    const delDia = gzipSync(JSON.stringify(leerWip([
      [...COLUMNAS_WIP],
      [d('2026-11-04'), 'Corozal', 2, _, _, _, 1, _, _, _, 7, 10],
      [d('2026-11-06'), 'Galapa', _, _, _, _, _, _, _, _, 6, 6],
    ]).columnas));
    assert.deepEqual((await (await subir('wip/cargar/wip', delDia)).json()).total, { filas: 5, desde: '2026-10-20', hasta: '2026-11-06' });
    const juntos = await (await fetch(`${base}/wip/datos/wip`, { headers: h })).json();
    assert.equal(validarColumnasWip(juntos), null);
    const filasJuntas = filasWip(juntos);
    assert.deepEqual(filasJuntas.map(f => [f.fecha - d('2026-10-01') + 1, f.cd, f.total]), [[20, 'Galapa', 8], [34, 'La Arenosa', 10], [34, '', 4], [35, 'Corozal', 10], [37, 'Galapa', 6]]);
    assert.deepEqual(filasJuntas[3].estados, [2, null, null, null, 1, null, null, null, 7], 'los estados viajan con su fila');
    const estado = (await (await fetch(`${base}/wip/estado`, { headers: h })).json()).wip;
    assert.deepEqual([estado.filas, estado.cargas], [5, 2]);
    // Data FMS: un archivo del 3 de octubre reemplaza ese día; el 1 y el 2 se conservan.
    const fms3 = gzipSync(JSON.stringify(leerFms([[...COLUMNAS_FMS], ['308FGJ35-68176', 1, 2, 3, d('2026-10-03'), 'A']]).columnas));
    assert.deepEqual((await (await subir('ofe/cargar/fms', fms3)).json()).total, { filas: 5, desde: '2026-10-01', hasta: '2026-10-03' });
    const fmsJuntos = await (await fetch(`${base}/ofe/datos/fms`, { headers: h })).json();
    assert.equal(validarColumnasFms(fmsJuntos), null);
    assert.deepEqual(filasFms(fmsJuntos).map(f => [f.fecha - d('2026-09-30'), f.forklift]), [[1, '308FGJ35-35321'], [1, '308FGJ35-68176'], [2, 'XYZ-NO-EXISTE'], [2, '308FGJ35-35321'], [3, '308FGJ35-68176']]);
  } finally { server.close(); }
});

test('la lista de montacargas se corrige y crece desde la página', () => {
  assert.deepEqual(revisarMontacargas({ chasis: ' 308fgj35-95408 ', cd: 'galapa', placa: ' 999 ' }), { montacargas: { chasis: '308fgj35-95408', cd: 'Galapa', placa: '999' } });
  assert.ok('error' in revisarMontacargas({ chasis: '308FGJ35-95408', cd: 'Bogotá', placa: '1' }), 'CD que no existe');
  assert.ok('error' in revisarMontacargas({ chasis: '<script>', cd: 'Galapa', placa: '1' }));
  assert.ok('error' in revisarMontacargas({ chasis: '308FGJ35-95408', cd: 'Galapa', placa: '' }));
  assert.ok(CDS_FMS.includes('Galapa') && CDS_FMS.includes('UDC Torices'));
  const lista = listaMontacargas([
    { chasis: 'XYZ-no-existe', cd: 'Galapa', placa: '999', usuario_nombre: 'Operador' },
    { chasis: '308FGJ35-35321', cd: 'Turbaco', placa: '328B' },
  ]);
  assert.equal(lista.length, MONTACARGAS.length + 1);
  const corregido = lista.find(m => m.chasis === '308FGJ35-35321')!;
  assert.deepEqual([corregido.origen, corregido.cd, corregido.placa, corregido.original?.cd], ['corregido', 'Turbaco', '328B', 'La Arenosa']);
  assert.equal(lista.at(-1)!.origen, 'agregado');
  const filas = filasFms(leerFms(fmsCrudo).columnas, lista);
  const r = calcularOfe(filas, { desde: d('2026-10-01'), hasta: d('2026-10-31') });
  assert.equal(r.sinCd.filas, 0, 'el chasis agregado ya cuenta');
  assert.equal(r.tarjetas.filas, 4);
  assert.deepEqual(r.porMaquina.map(m => m.maquina).sort(), ['328B', '571', '999']);
  assert.deepEqual(filasFms(leerFms(fmsCrudo).columnas).map(f => f.maquina), ['328', '571', '', '328'], 'sin cambios, la lista original');
});

test('la API guarda, lista y quita montacargas', async () => {
  const tabla = new Map<string, Record<string, unknown>>();
  const consulta = async (sql: string, params: unknown[] = []) => {
    if (sql.includes('from public.ofe_montacargas order by')) return { rows: [...tabla.values()] };
    if (sql.trimStart().startsWith('insert into public.ofe_montacargas')) {
      const fila = { chasis: params[1], cd: params[2], placa: params[3], usuario_nombre: params[5], actualizado_en: new Date().toISOString() };
      tabla.set(String(params[0]), fila); return { rows: [fila] };
    }
    if (sql.trimStart().startsWith('delete from public.ofe_montacargas')) { const ok = tabla.delete(String(params[0])); return { rows: [], rowCount: ok ? 1 : 0 }; }
    throw new Error('SQL inesperado: ' + sql);
  };
  const pool = { query: consulta, connect: async () => ({ query: consulta, release() {} }) } as unknown as pg.Pool;
  const app = express();
  app.use(express.json());
  app.use('/api/ofe', rutasOfe(pool, req => (req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null)));
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  try {
    const url = `http://127.0.0.1:${(server.address() as { port: number }).port}/api/ofe/montacargas`;
    const h = { 'x-test-user': '1', 'Content-Type': 'application/json' };
    assert.equal((await fetch(url)).status, 401);
    assert.equal((await fetch(url, { method: 'PUT', headers: h, body: JSON.stringify({ chasis: '308FGJ35-95408', cd: 'Marte', placa: '1' }) })).status, 400);
    assert.equal((await fetch(url, { method: 'PUT', headers: { ...h, 'sec-fetch-site': 'cross-site' }, body: JSON.stringify({ chasis: '308FGJ35-95408', cd: 'Galapa', placa: '999' }) })).status, 403);
    const guardado = await fetch(url, { method: 'PUT', headers: h, body: JSON.stringify({ chasis: '308FGJ35-95408', cd: 'galapa', placa: '999' }) });
    assert.equal(guardado.status, 200);
    assert.deepEqual(((await guardado.json()) as { cambio: { cd: string } }).cambio.cd, 'Galapa');
    await fetch(url, { method: 'PUT', headers: h, body: JSON.stringify({ chasis: '308fgj35-95408', cd: 'Galapa', placa: '1000' }) });
    const { cambios } = (await (await fetch(url, { headers: h })).json()) as { cambios: { placa: string }[] };
    assert.deepEqual(cambios.map(c => c.placa), ['1000'], 'el mismo chasis se actualiza, no se repite');
    assert.equal((await fetch(`${url}?chasis=${encodeURIComponent('308FGJ35-95408 ')}`, { method: 'DELETE', headers: h })).status, 200);
    assert.equal((await fetch(`${url}?chasis=308FGJ35-95408`, { method: 'DELETE', headers: h })).status, 404);
  } finally { server.close(); }
});

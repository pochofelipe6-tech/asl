import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { gzipSync } from 'node:zlib';
import { baseFalsa } from './base-cargas-falsa.ts';
import { rutasForecast } from '../src/server/t1.ts';
import {
  TABLAS_FORECAST, calcularTabla, cuboReciente, forecastVacio, frcDiaDe, frcSemanalDe, mesesQueFaltan, fuenteFrc, itemsDe, lunesIso, pasarSemanaAFrc, semanaIso, tdCuboW,
  textoPagina, validarColumnasForecast,
} from '../src/shared/forecast.ts';
import { fotosComplemento, validarColumnasComplemento } from '../src/shared/formatos-carga.ts';
import type { ColumnasForecast, FilaCubo } from '../src/shared/forecast.ts';

// Días de Excel: 07/12/2026 (lunes, semana 50), 08/12/2026 y 14/12/2026 (lunes, semana 51).
const L50 = 46363, M50 = 46364, L51 = 46370;
const cubo = (semana: number, cd: string, sku: number, hl: number): FilaCubo =>
  ['Demanda', 2026, 12, semana, 'Norte', 'Norte', cd, 'D1', sku, `SKU ${sku}`, 'Cerveza', 'Marca', 'Lata', '330', hl];

function datos(): ColumnasForecast {
  return {
    ...forecastVacio(),
    fecha: [L50, L50, M50, L51], cod: [0, 1, 0, 0], sku: [0, 0, 1, 0], valor: [1.5, 2, 3, 4],
    cods: ['AG01', 'AG03'], skus: [2512, 3128],
    centros: { AG01: ['Norte', 'Barranquilla'], AG03: ['Norte', 'Santa Marta'] },
    descripciones: { 2512: 'Poker R 330cc X 30', 3128: 'Aguila RN 330cc X 30' },
    cubo: [cubo(51, 'AG01', 2512, 12), cubo(51, 'AG03', 3128, 6), cubo(51, 'AG09', 9999, 6), cubo(50, 'AG01', 2512, 60)],
    origen: { frc: 'libro.xlsx', validacion: '', cubo: 'libro.xlsx' },
  };
}
const tabla = (id: string) => TABLAS_FORECAST.find(t => t.id === id)!;

test('semanas ISO como la hoja Semanas', () => {
  assert.equal(semanaIso(L50), 50);
  assert.equal(semanaIso(L51), 51);
  assert.equal(semanaIso(46023), 1, '01/01/2026 es de la semana 1');
  assert.equal(lunesIso(2026, 51), L51);
});

test('valida lo que llega al servidor', () => {
  assert.equal(validarColumnasForecast(datos()), null);
  assert.match(validarColumnasForecast({ ...datos(), valor: [1] })!, /incompleto/);
  assert.match(validarColumnasForecast({ ...datos(), cod: [0, 5, 0, 0] })!, /incompleto/);
  assert.match(validarColumnasForecast(forecastVacio())!, /no trae/);
});

test('tabla dinámica con subtotales, filtros del Excel y de página', () => {
  const f = fuenteFrc(datos());
  const t = tabla('frc-mes-semana');
  const r = calcularTabla(f, t, t.filtros);
  assert.deepEqual(r.filas.map(x => [...x.etiquetas, x.valor, x.total ?? null]), [
    ['diciembre', 50, 6.5, null],
    ['diciembre', 51, 4, null],
    ['diciembre', null, 10.5, 0],
  ]);
  assert.equal(r.total, 10.5);
  const porFecha = tabla('frc-fecha');
  const s = calcularTabla(f, porFecha, { ...porFecha.filtros, Semana: { solo: [51] } });
  assert.deepEqual(s.filas.map(x => [x.etiquetas[0], x.valor]), [[L51, 4]]);
  assert.equal(textoPagina(f, 'Semana', { solo: [51] }), '51');
  assert.equal(textoPagina(f, 'Semana', { solo: [50, 51] }), '(Varios elementos)');
  assert.equal(textoPagina(f, 'Semana', null), '(Todas)');
  assert.deepEqual(itemsDe(f, 'Semana'), [50, 51]);
});

test('TD Cubo W reparte la semana en 6 días y la pasa a FRC Día', () => {
  const c = datos();
  const td = tdCuboW(c, 51);
  assert.deepEqual(td.dias, [0, 1, 2, 3, 4, 5].map(k => L51 + k), 'lunes a sábado');
  assert.deepEqual(td.porCdSku, [{ cd: 'AG01', sku: 2512, valor: 2 }, { cd: 'AG03', sku: 3128, valor: 1 }, { cd: 'AG09', sku: 9999, valor: 1 }]);
  assert.equal(td.plana.length, 18);
  assert.equal(td.totalPorSeis, 24);
  assert.equal(td.sumaLista, 24, 'O1 − P1 = 0');
  const maestros = { centro: (cd: string) => (cd === 'AG09' ? ['Norte', 'Galapa'] as [string, string] : null), descripcion: (sku: unknown) => (sku === 9999 ? 'Nuevo' : null) };
  const r = pasarSemanaAFrc(c, td, maestros);
  assert.equal(r.fecha.length, 3 + 18, 'el 14/12 que ya estaba se reemplaza');
  assert.equal(r.valor.reduce((s, v) => s + v, 0), 6.5 + 24);
  assert.deepEqual(r.centros.AG09, ['Norte', 'Galapa']);
  assert.equal(r.descripciones['9999'], 'Nuevo');
  assert.equal(r.semanas[String(L51 + 5)], 51);
  assert.match(r.origen.frc, /semana 51/);
  assert.equal(validarColumnasForecast(r), null);
  assert.equal(c.fecha.length, 4, 'lo guardado no se toca');
});

test('FRC Semanal para el Inventario: suma de FRC Día por Llave 3 (CD & SKU & Semana), con el lunes de su semana', () => {
  const c = datos();
  const todo = frcSemanalDe(c, M50)!;
  assert.equal(validarColumnasComplemento('frc_semanal')(todo), null, 'el servidor del inventario lo acepta');
  assert.deepEqual(todo.clave, ['AG01251250', 'AG03251250', 'AG01312850', 'AG01251251']);
  assert.deepEqual(todo.valor, [1.5, 2, 3, 4]);
  assert.deepEqual(todo.fecha, [L50, L50, L50, L51], 'desde el martes cuenta toda su semana');
  // Con la pasada de la semana 51 (6 días × 2 hl), la semana suma 12 y el inventario la busca por su llave.
  const r = pasarSemanaAFrc(c, tdCuboW(c, 51));
  const fotos = fotosComplemento(frcSemanalDe(r, L51 + 3));
  assert.deepEqual(fotos.map(f => f.dia), [L51], 'solo la semana 51');
  assert.equal(fotos[0].valores.get('ag01251251'), 12);
  assert.equal(frcSemanalDe(r, L51 + 7), null, 'sin semanas desde ahí');
});

test('semana 53 de 2026: el FRC W suma solo los días de diciembre, como el 3.1 del 28/12, y no avisa que falta enero', () => {
  // Lunes 28/12/2026 a sábado 02/01/2027. En el Cubo 2026, AG01 2222 trae 21 hl en la semana 53 (mes 12).
  const L53 = 46384;
  const c: ColumnasForecast = { ...forecastVacio(), cubo: [cubo(53, 'AG01', 2222, 21)], origen: { frc: '', validacion: '', cubo: 'Cubo 2026.xlsx' } };
  const td = tdCuboW(c, 53);
  assert.deepEqual(td.dias, [L53, L53 + 1, L53 + 2, L53 + 3, L53 + 4, L53 + 5]);
  assert.deepEqual(mesesQueFaltan(c.cubo, 53, td.dias), [], 'en el cubo la semana 53 termina el 31/12: enero no le falta');
  const r = pasarSemanaAFrc(c, td);
  assert.deepEqual(fotosComplemento(frcDiaDe(r, L53)).map(f => f.valores.get('ag012222')), [3.5, 3.5, 3.5, 3.5, 3.5, 3.5], 'FRC = hl ÷ 6 los 6 días');
  const w = fotosComplemento(frcSemanalDe(r, L53));
  assert.deepEqual(w.map(f => f.dia), [L53]);
  assert.equal(w[0].valores.get('ag01222253'), 14, 'FRC W = 4 × 3,5: sin el 1 y el 2 de enero');
});

test('del libro «Cubo» (todo el año) quedan las semanas desde 5 antes de hoy; una exportación corta queda entera', () => {
  const L53 = 46384;
  const anio = [44, 45, 46, 47, 48, 49, 50, 51, 52, 53].map(s => cubo(s, 'AG01', 2222, s));
  const r = cuboReciente(anio, L53);
  assert.deepEqual(r.anteriores, [44, 45, 46, 47]);
  assert.deepEqual(r.filas.map(f => f[3]), [48, 49, 50, 51, 52, 53]);
  const corta = anio.slice(2);
  assert.deepEqual(cuboReciente(corta, L53), { filas: corta, anteriores: [] });
});

test('FRC Día para el Inventario: el Forecast Día de cada CD & SKU y día, como lo busca el FRC del 1.1', () => {
  const c = { ...datos(), fecha: [L50, L50, M50, L51, L51], cod: [0, 1, 0, 0, 0], sku: [0, 0, 1, 0, 0], valor: [1.5, 2, 3, 4, 9] };
  const r = frcDiaDe(c, M50)!;
  assert.equal(validarColumnasComplemento('frc_dia')(r), null, 'el servidor del inventario lo acepta');
  assert.deepEqual(r.clave, ['AG013128', 'AG012512'], 'desde el día pedido');
  assert.deepEqual(r.fecha, [M50, L51]);
  assert.deepEqual(r.valor, [3, 4], 'de la llave repetida vale la primera fila, como el BUSCARV');
  assert.equal(frcDiaDe(c, L51 + 1), null, 'sin días desde ahí');
});

test('cada carga del forecast reemplaza todo lo guardado', async () => {
  const base = baseFalsa();
  const app = express();
  app.use('/api/forecast', rutasForecast(base.pool, req => (req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null)));
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  const url = `http://127.0.0.1:${(server.address() as { port: number }).port}/api/forecast`;
  const h = { 'x-test-user': '1' };
  const subir = (c: ColumnasForecast, archivo: string) => fetch(`${url}/cargar/forecast`, {
    method: 'POST', headers: { ...h, 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(archivo) }, body: gzipSync(JSON.stringify(c)),
  });
  try {
    assert.equal((await subir({ ...datos(), valor: [1] }, 'malo.xlsx')).status, 400);
    assert.equal((await subir(datos(), 'primero.xlsx')).status, 201);
    const c2 = datos();
    c2.fecha = [L51]; c2.cod = [1]; c2.sku = [1]; c2.valor = [9];
    assert.equal((await subir(c2, 'segundo.xlsx')).status, 201);
    assert.deepEqual(base.cargas.map(c => c.archivo), ['segundo.xlsx'], 'la carga anterior se borra');
    const estado = await (await fetch(`${url}/estado`, { headers: h })).json();
    assert.deepEqual([estado.forecast.archivo, estado.forecast.filas], ['segundo.xlsx', 1]);
    const recibidos = await (await fetch(`${url}/datos/forecast`, { headers: h })).json() as ColumnasForecast;
    assert.deepEqual(recibidos.valor, [9], 'no se junta con lo anterior');
  } finally { server.close(); }
});

test('lee la hoja que exporta Power BI (etiquetas «x:», sin r="…" y textos en la celda) y avisa la semana cortada por el mes', async () => {
  const { LectorHoja } = await import('../src/shared/hoja-xml.ts');
  const { mesesQueFaltan } = await import('../src/shared/forecast.ts');
  const celda = (x: string | number) => (typeof x === 'number' ? `<x:c s="8"><x:v>${x}</x:v></x:c>` : `<x:c t="inlineStr"><x:is><x:t>${x}</x:t></x:is></x:c>`);
  const fila = (l: (string | number)[]) => `<x:row>${l.map(celda).join('')}</x:row>`;
  const xml = `<?xml version="1.0"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>`
    + fila(['Tipo', 'Año', 'Semana', 'hl']) + fila(['Pronostico', 2026, 51, 15012]) + fila(['Venta', 2026, 49, 13798.77]) + '</x:sheetData></x:worksheet>';
  const filas: [number, unknown[]][] = [];
  const lector = new LectorHoja([], (n, v) => filas.push([n, [...v]]), 4);
  // En trozos que cortan las etiquetas por la mitad, como llega el archivo.
  for (let i = 0; i < xml.length; i += 7) lector.agregar(xml.slice(i, i + 7));
  assert.deepEqual(filas, [[1, ['Tipo', 'Año', 'Semana', 'hl']], [2, ['Pronostico', 2026, 51, 15012]], [3, ['Venta', 2026, 49, 13798.77]]]);
  // Semana 49 de 2026: del lunes 30/11 al sábado 05/12. Exportada con Mes = 12, le faltan los días de noviembre.
  const dias49 = [46356, 46357, 46358, 46359, 46360, 46361];
  assert.deepEqual(mesesQueFaltan([cubo(49, 'AV10', 7584, 10)], 49, dias49), [11]);
  assert.deepEqual(mesesQueFaltan([cubo(49, 'AV10', 7584, 10), ['Pronostico', 2026, 11, 49, 'Norte', 'Norte', 'AV10', 'D1', 7584, '', '', '', '', '', 2]], 49, dias49), []);
  const sinMes: FilaCubo = ['Pronostico', 2026, null, 51, 'Norte', 'Norte', 'AV10', 'D1', 7584, '', '', '', '', '', 2];
  assert.deepEqual(mesesQueFaltan([sinMes], 51, [46370, 46371, 46372, 46373, 46374, 46375]), [], 'sin el mes no se sabe: no avisa');
});

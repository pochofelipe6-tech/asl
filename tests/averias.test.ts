import { test } from 'node:test';
import assert from 'node:assert/strict';
import { calcularAverias, filasDeAverias, opcionesAverias } from '../src/shared/averias.ts';
import { buscarFormulario, normalizarRespuestas } from '../src/shared/formularios.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const registro = (id: string, respuestas: Record<string, unknown>, creado_en = '2026-12-20T15:00:00Z') => ({ id, creado_en, usuario_nombre: 'Prueba', respuestas });

test('el formulario de averías tiene las preguntas del Forms y exige origen, CD, fecha y causa', () => {
  const f = buscarFormulario('averias')!;
  assert.equal(f.titulo, 'REGISTRO DE AVERIAS - REGIONAL NORTE');
  assert.deepEqual(f.secciones[0].preguntas.map(p => p.id), [
    'origen', 'destino', 'fecha', 'placa', 'trailer', 'parales', 'transporte', 'sku', 'vencimiento', 'estibas_revisar', 'estibas_afectadas', 'unidades', 'causa', 'descripcion',
  ]);
  const r = normalizarRespuestas(f, { origen: 'Tocancipá', destino: 'Galapa', fecha: '2026-12-20', causa: 'Averías', unidades: '24', parales: 'No', descripcion: '  Cajas rotas  ' });
  assert.equal(r.unidades, 24);
  assert.equal(r.descripcion, 'Cajas rotas');
  assert.equal(r.placa, null);
  assert.throws(() => normalizarRespuestas(f, { origen: 'Tocancipá', destino: 'Galapa', fecha: '2026-12-20' }), /Causa de la novedad/);
  assert.throws(() => normalizarRespuestas(f, { origen: 'Tocancipá', destino: 'Bogotá', fecha: '2026-12-20', causa: 'Averías' }), /no es válida/);
  assert.throws(() => normalizarRespuestas(f, { origen: 'Tocancipá', destino: 'Galapa', fecha: '2026-12-20', causa: 'Averías', unidades: 2.5 }), /entero/);
});

test('averías: tarjetas, por día (con los días en cero), por causa, CD, origen, SKU y mes; el detalle de la más reciente', () => {
  const filas = filasDeAverias([
    registro('a', { origen: 'Tocancipá', destino: 'Galapa', fecha: '2026-12-18', causa: 'Averías', sku: '1001', estibas_revisar: 10, estibas_afectadas: 2, unidades: 30, parales: 'No', placa: 'abc123' }),
    registro('b', { origen: 'Barranquilla', destino: 'Galapa', fecha: '2026-12-20', causa: 'Faltantes', sku: '1001', estibas_revisar: 5, estibas_afectadas: 1, unidades: 12, parales: 'Si' }),
    registro('c', { origen: 'Tocancipá', destino: 'Turbaco', fecha: '2026-12-20', causa: 'Averías', unidades: 6 }),
    registro('d', { origen: 'Yumbo', destino: 'Riohacha', fecha: '2026-11-30', causa: 'Microperforación', unidades: 4 }),
    // Sin fecha de recepción: va al día en que se registró (hora de Colombia).
    registro('e', { origen: 'Yumbo', destino: 'Turbaco', causa: 'Averías' }, '2026-12-19T03:00:00Z'),
  ]);
  assert.equal(filas.length, 5);
  assert.equal(filas[0].placa, 'ABC123');
  assert.equal(filas[4].dia, diaDeIso('2026-12-18'));

  const op = opcionesAverias(filas);
  assert.deepEqual([op.desde, op.hasta], [diaDeIso('2026-11-30'), diaDeIso('2026-12-20')]);
  assert.deepEqual(op.causas, ['Faltantes', 'Averías', 'Microperforación']);

  const r = calcularAverias(filas, { desde: diaDeIso('2026-12-01'), hasta: diaDeIso('2026-12-20'), cds: [], origenes: [], causas: [] });
  assert.deepEqual(r.tarjetas, { novedades: 4, unidades: 48, afectadas: 3, revisar: 15, conParales: 2, sinParales: 1, cds: 2 });
  assert.equal(r.porDia.length, 20);
  assert.deepEqual(r.porDia.filter(d => d.novedades).map(d => [d.dia - diaDeIso('2026-12-01') + 1, d.novedades, d.unidades]), [[18, 2, 30], [20, 2, 18]]);
  assert.deepEqual(r.porCausa.map(g => [g.nombre, g.novedades, g.unidades]), [['Averías', 3, 36], ['Faltantes', 1, 12]]);
  assert.deepEqual(r.porCd.map(g => [g.nombre, g.novedades]), [['Galapa', 2], ['Turbaco', 2]]);
  assert.deepEqual(r.porCd[0].porCausa.Averías, { novedades: 1, unidades: 30, afectadas: 2, revisar: 10 });
  assert.deepEqual(r.porSku.map(g => [g.nombre, g.novedades, g.unidades]), [['1001', 2, 42]]);
  assert.deepEqual(r.porOrigen.map(g => g.nombre), ['Tocancipá', 'Barranquilla', 'Yumbo']);
  // Por mes no le afecta el rango: también está noviembre.
  assert.deepEqual(r.porMes.map(m => [m.mes, m.novedades]), [['2026-11', 1], ['2026-12', 4]]);
  assert.deepEqual(r.detalle.map(f => f.id), ['b', 'c', 'a', 'e']);

  const soloGalapa = calcularAverias(filas, { desde: diaDeIso('2026-12-01'), hasta: diaDeIso('2026-12-20'), cds: ['Galapa'], origenes: [], causas: ['Averías'] });
  assert.deepEqual([soloGalapa.tarjetas.novedades, soloGalapa.tarjetas.unidades], [1, 30]);
  assert.deepEqual(soloGalapa.porMes.map(m => m.mes), ['2026-12']);
});

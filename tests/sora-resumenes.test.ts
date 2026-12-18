import assert from 'node:assert/strict';
import test from 'node:test';
import { resumenControl, resumenForecast, resumenPreventas, resumenSolicitudes } from '../src/shared/sora-resumenes.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const HOY = diaDeIso('2026-12-18');
const textos = (l: { texto: string }[]) => l.map(x => x.texto);

test('preventas: el último corte, el % SO y el CD con más agotados', () => {
  // Columnas del archivo de preventa: [0] fecha (día de Excel), [18] HL preventa, [20] HL agotados, [21] CD.
  const fila = (fecha: number, cd: string, preventa: number, agotados: number) => { const f = Array(35).fill(null); f[0] = fecha; f[18] = preventa; f[20] = agotados; f[21] = cd; return f; };
  const l = resumenPreventas([fila(HOY - 1, 'Corozal', 999, 0), fila(HOY, 'Corozal', 100, 10), fila(HOY, 'Santa Marta', 100, 50)], HOY);
  assert.deepEqual(textos(l), ['Preventa del 18/12/2026: 200,0 HL · disponible 140,0 HL · agotados 60,0 HL (30,0 % SO).', 'CD con más agotados: Santa Marta (50,0 % de su preventa).']);
  assert.equal(l[1].nivel, 'alerta');
});

test('solicitudes y conteos: los de hoy o los del último día, y avisa lo incompleto o atrasado', () => {
  const s = (iso: string, centro: string, cantidad: number) => ({ creado_en: iso, respuestas: { centro, cantidad } });
  assert.deepEqual(textos(resumenSolicitudes([s('2026-12-18T15:00:00Z', 'AV13', 5), s('2026-12-18T16:00:00Z', 'AV11', 7), s('2026-12-10T15:00:00Z', 'AV13', 1)], HOY)), ['Hoy: 2 solicitudes de material, 12 unidades, de 2 de 15 centros.']);
  assert.deepEqual(textos(resumenSolicitudes([s('2026-12-10T15:00:00Z', 'AV13', 1)], HOY)), ['El 10/12/2026: 1 solicitud de material, 1 unidades, de 1 de 15 centros.']);
  const conteo = (iso: string, cd: string) => ({ creado_en: iso, respuestas: { cd, estibas_a: 10, estibas_b: 0, estibas_c: 0, hl_pendientes_verter: 2 } });
  const c = resumenControl([conteo('2026-12-16T14:00:00Z', 'Corozal'), conteo('2026-12-16T15:00:00Z', 'Galapa')], HOY);
  assert.match(c[0].texto, /^Conteo del 16\/12\/2026: 2 de 16 CD · 20 estibas/);
  assert.deepEqual(c.slice(1).map(x => x.nivel), ['alerta']);
  assert.equal(resumenControl([], HOY).length, 0);
});

test('forecast: cuándo se subió y si lleva más de una semana sin actualizarse', () => {
  const e = (creado: string) => ({ filas: 10, desde: '2026-01-01', hasta: '2026-12-19', archivo: '5. Forecast Diario 2026.xlsx', creado_en: creado });
  assert.deepEqual(textos(resumenForecast(e('2026-12-15T20:00:00Z'), HOY)), ['Forecast subido el 15/12/2026, con pronóstico hasta el 19/12/2026.']);
  assert.match(resumenForecast(e('2026-12-01T20:00:00Z'), HOY)[1].texto, /no tiene datos desde el 01\/12\/2026 \(hace 17 días\)/);
});

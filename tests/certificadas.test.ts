import assert from 'node:assert/strict';
import test from 'node:test';
import {
  METAS_INICIALES, calcularCertificadas, conMeta, esEncabezadoCertificadas, filasCertificadas, leerCertificadas, leerMetas,
  opcionesCertificadas, validarColumnasCertificadas,
} from '../src/shared/certificadas.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
const CABECERA = ['Id', 'Hora de inicio', 'Hora de finalización', 'Correo electrónico', 'Nombre', 'Seleccione el CD', 'Destino de envío', 'Referencia', 'Cantidad de estibas'];

test('lee el Excel de respuestas del Forms: una fila por referencia o una columna por referencia', () => {
  assert.ok(esEncabezadoCertificadas(CABECERA));
  // El Forms de Control de inventarios (sin destino) no es este.
  assert.ok(!esEncabezadoCertificadas(['Id', 'Hora de inicio', 'Hora de finalización', 'Correo electrónico', 'Nombre', 'Seleccione el CD', 'Cantidad de estibas tipo A']));
  const l = leerCertificadas([
    CABECERA,
    [1, '12/1/2026 8:00', '12/1/2026 8:05', 'anonymous', '', 'Turbaco', 'planta barranquilla', 'Envase Marron 330R', 20],
    [2, d('2026-12-22') + 0.4, d('2026-12-22') + 0.41, 'anonymous', '', 'Montería', 'PLANTA PALMAR', 'Botella Marron 1000Cc', '5'],
    [3, '12/2/2026 9:00', '12/2/2026 9:05', 'anonymous', '', '', 'Planta Palmar', 'Envase Marron 330R', 4],
    [4, '12/2/2026 9:00', '12/2/2026 9:05', 'anonymous', '', 'Galapa', 'Planta Palmar', 'Envase Marron 330R', 0],
  ]);
  assert.deepEqual(filasCertificadas(l.columnas), [
    { fecha: d('2026-12-01'), cd: 'Turbaco', destino: 'Planta Barranquilla', referencia: 'Envase Marron 330R', estibas: 20, respuesta: 1 },
    { fecha: d('2026-12-22'), cd: 'Monteria', destino: 'Planta Palmar', referencia: 'Botella Marron 1000Cc', estibas: 5, respuesta: 2 },
  ]);
  assert.deepEqual(l.omitidas, [{ fila: 4, motivo: 'Sin CD' }, { fila: 5, motivo: 'Sin cantidad de estibas' }]);
  assert.equal(validarColumnasCertificadas(l.columnas), null);
  assert.match(validarColumnasCertificadas({ ...l.columnas, estibas: [1] }) ?? '', /estibas/);
  // Una pregunta por referencia; la fecha de la pregunta «Fecha de envío» en día/mes/año.
  const ancho = leerCertificadas([
    ['Id', 'Hora de inicio', 'Hora de finalización', 'Seleccione el CD', 'Planta destino', 'Fecha de envío', 'Cantidad de estibas Envase Marron 330R', 'Cantidad de estibas Botella Flint 250 Cc'],
    [7, '12/22/2026 9:00', '12/22/2026 9:10', 'Galapa', 'Planta Palmar', '05/12/2026', 10, 3],
  ]);
  assert.deepEqual(filasCertificadas(ancho.columnas).map(f => [f.fecha, f.referencia, f.estibas]), [[d('2026-12-05'), 'Envase Marron 330R', 10], [d('2026-12-05'), 'Botella Flint 250 Cc', 3]]);
  assert.throws(() => leerCertificadas([['Material', 'Cantidad']]), /columnas del Forms/);
});

test('el cuadro de primero da lo mismo que la hoja Regional del Excel', () => {
  // Las metas del Excel y lo real a la fecha (23 de diciembre), como en el cuadro que se mandó.
  const REAL: [string, number, number][] = [
    ['Galapa', 113, 289], ['Valledupar', 10, 293], ['La Arenosa', 30, 225], ['Riohacha', 12, 295], ['Fonseca', 0, 60], ['Curumani', 0, 148],
    ['Corozal', 86, 383], ['Monteria', 54, 345], ['Santa Marta', 148, 196], ['Magangue', 100, 260], ['Turbaco', 468, 620],
  ];
  const filas = REAL.flatMap(([cd, palmar, barranquilla], i) => [
    ...(palmar ? [{ fecha: d('2026-12-03'), cd, destino: 'Planta Palmar', referencia: 'Envase Marron 330R', estibas: palmar, respuesta: i * 2 + 1 }] : []),
    { fecha: d('2026-12-20'), cd, destino: 'Planta Barranquilla', referencia: 'Botella Marron 1000Cc', estibas: barranquilla, respuesta: i * 2 + 2 },
    // Lo de otro mes y lo de Itagüí no entran al cuadro.
    { fecha: d('2026-11-28'), cd, destino: 'Planta Palmar', referencia: 'Envase Marron 330R', estibas: 999, respuesta: 900 + i },
    { fecha: d('2026-12-21'), cd, destino: 'Planta Itagüí', referencia: 'Envase Marron 330R', estibas: 7, respuesta: 950 + i },
  ]);
  const r = calcularCertificadas(filas, { desde: d('2026-12-01'), hasta: d('2026-12-23'), cds: [], destinos: [], referencias: [] }, METAS_INICIALES);
  assert.equal(r.cuadro.diaDelMes, 23);
  const fila = (cd: string) => r.cuadro.filas.find(x => x.cd === cd)!;
  const redondo = (cd: string) => {
    const x = fila(cd);
    const p = x.plantas['Planta Palmar'], b = x.plantas['Planta Barranquilla'];
    return [p.metaMtd === null ? null : Math.round(p.metaMtd), p.real, p.pct === null ? null : Math.round(p.pct * 100), Math.round(b.metaMtd!), b.real, Math.round(b.pct! * 100), Math.round(x.general! * 100)];
  };
  assert.deepEqual(redondo('Galapa'), [184, 113, 61, 997, 289, 29, 34]);
  assert.deepEqual(redondo('Valledupar'), [31, 10, 33, 230, 293, 127, 116]);
  assert.deepEqual(redondo('Fonseca'), [null, 0, null, 31, 60, 196, 196]);
  assert.deepEqual(redondo('Magangue'), [31, 100, 326, 153, 260, 170, 196]);
  assert.deepEqual(redondo('Turbaco'), [245, 468, 191, 537, 620, 116, 139]);
  const reg = r.cuadro.regional;
  assert.deepEqual([Math.round(reg.plantas['Planta Palmar'].metaMtd!), reg.plantas['Planta Palmar'].real, Math.round(reg.plantas['Planta Palmar'].pct! * 100)], [920, 1021, 111]);
  assert.deepEqual([Math.round(reg.plantas['Planta Barranquilla'].metaMtd!), reg.plantas['Planta Barranquilla'].real, Math.round(reg.plantas['Planta Barranquilla'].pct! * 100)], [4278, 3114, 73]);
  assert.equal(Math.round(reg.general! * 100), 80);
  assert.equal(Math.round(r.tarjetas.cumplimiento! * 100), 80);
  // El tablero: el periodo con todos los destinos; por mes, todos los meses.
  assert.equal(r.tarjetas.estibas, 1021 + 3114 + 7 * 11);
  assert.deepEqual(r.porDestino.map(x => x.destino), ['Planta Barranquilla', 'Planta Palmar', 'Planta Itagüí']);
  assert.deepEqual(r.porMes.map(m => [m.mes, m.estibas]), [['2026-11', 999 * 11], ['2026-12', 1021 + 3114 + 77]]);
  assert.equal(r.porDia.length, 23);
  assert.equal(r.porCd[0].cd, 'Turbaco');
  // Un CD elegido: el cuadro solo con él.
  const solo = calcularCertificadas(filas, { desde: d('2026-12-01'), hasta: d('2026-12-23'), cds: ['Galapa'], destinos: [], referencias: [] }, METAS_INICIALES);
  assert.deepEqual(solo.cuadro.filas.map(x => x.cd), ['Galapa']);
  assert.equal(solo.cuadro.regional.plantas['Planta Palmar'].real, 113);
});

test('las metas: las del Excel si no hay nada guardado, y se cambian por CD y planta', () => {
  assert.equal(leerMetas(null), METAS_INICIALES);
  const l = conMeta(METAS_INICIALES, 'Galapa', 'Planta Palmar', 300);
  assert.equal(l.metas.Galapa['Planta Palmar'], 300);
  assert.equal(l.metas.Galapa['Planta Barranquilla'], 1300);
  assert.equal(conMeta(l, 'Galapa', 'Planta Palmar', 300), l);
  assert.equal(conMeta(l, 'Caucasia', 'Planta Barranquilla', 50).metas.Caucasia['Planta Palmar'], null);
  assert.equal(leerMetas({ metas: { Galapa: { 'Planta Palmar': -4, 'Planta Barranquilla': 'x' } } }).metas.Galapa['Planta Palmar'], null);
  const o = opcionesCertificadas([{ fecha: 5, cd: 'Turbaco', destino: 'Planta Palmar', referencia: 'A', estibas: 1, respuesta: 1 }, { fecha: 3, cd: 'Galapa', destino: 'Planta Barranquilla', referencia: 'B', estibas: 1, respuesta: 2 }]);
  assert.deepEqual([o.desde, o.hasta, o.cds, o.destinos], [3, 5, ['Galapa', 'Turbaco'], ['Planta Barranquilla', 'Planta Palmar']]);
});

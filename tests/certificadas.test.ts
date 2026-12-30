import assert from 'node:assert/strict';
import test from 'node:test';
import {
  COLUMNAS_PLANTILLA, METAS_INICIALES, calcularCertificadas, conMeta, esEncabezadoCertificadas, filasCertificadas, leerCertificadas, leerMetas,
  filasDeFormulario, leerPlantillaCertificadas, opcionesCertificadas, sinRepetidos, validarColumnasCertificadas,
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
    { fecha: d('2026-12-01'), cd: 'Turbaco', destino: 'Planta Barranquilla', referencia: 'Envase Marron 330R', estibas: 20, respuesta: 1, placa: '', origen: 'forms' },
    { fecha: d('2026-12-22'), cd: 'Monteria', destino: 'Planta Palmar', referencia: 'Botella Marron 1000Cc', estibas: 5, respuesta: 2, placa: '', origen: 'forms' },
  ]);
  assert.deepEqual(l.omitidas, [{ fila: 4, motivo: 'Sin CD' }, { fila: 5, motivo: 'Sin cantidad de estibas' }]);
  assert.equal(validarColumnasCertificadas(l.columnas), null);
  assert.match(validarColumnasCertificadas({ ...l.columnas, estibas: [1] }) ?? '', /estibas/);
  // Una pregunta por referencia; la fecha de la pregunta «Fecha de envío», en el mismo orden (mes/día) que la hora de inicio.
  const ancho = leerCertificadas([
    ['Id', 'Hora de inicio', 'Hora de finalización', 'Seleccione el CD', 'Planta destino', 'Fecha de envío', 'Cantidad de estibas Envase Marron 330R', 'Cantidad de estibas Botella Flint 250 Cc'],
    [7, '12/22/2026 9:00', '12/22/2026 9:10', 'Galapa', 'Planta Palmar', '12/05/2026', 10, 3],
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
  const o = opcionesCertificadas([{ fecha: 5, cd: 'Turbaco', destino: 'Planta Palmar', referencia: 'A', estibas: 1, respuesta: 1, placa: '', origen: 'forms' as const }, { fecha: 3, cd: 'Galapa', destino: 'Planta Barranquilla', referencia: 'B', estibas: 1, respuesta: 2, placa: '', origen: 'forms' as const }]);
  assert.deepEqual([o.desde, o.hasta, o.cds, o.destinos], [3, 5, ['Galapa', 'Turbaco'], ['Planta Barranquilla', 'Planta Palmar']]);
});

test('la placa y el orden de las fechas del Excel del Forms', () => {
  const cabecera = ['Id', 'Hora de inicio', 'Hora de finalización', 'Seleccione el CD', 'Seleccione la referencia a enviar', 'Indique la cantidad de estibas a enviar', 'Destino de envió', 'Indique la placa del vehículo', 'Indique la fecha de envio'];
  // Sin ninguna fecha que lo diga, el Excel del Forms va en mes/día: 12/5 es el 5 de diciembre.
  const l = leerCertificadas([cabecera, [1, '12/5/2026 8:00', '12/5/2026 8:05', 'Galapa', 'Envase Marron 330R', 12, 'Planta Palmar', ' abc 123 ', '12/5/2026']]);
  assert.deepEqual(filasCertificadas(l.columnas).map(f => [f.fecha, f.placa, f.origen]), [[d('2026-12-05'), 'ABC123', 'forms']]);
  // Si una fecha trae más de 12 adelante, toda la columna va en día/mes.
  const dm = leerCertificadas([cabecera,
    [1, '', '', 'Galapa', 'Envase Marron 330R', 12, 'Planta Palmar', 'XYZ1', '12/5/2026'],
    [2, '', '', 'Galapa', 'Envase Marron 330R', 3, 'Planta Palmar', 'XYZ1', '23/5/2026'],
  ]);
  assert.deepEqual(filasCertificadas(dm.columnas).map(f => f.fecha), [d('2026-05-12'), d('2026-05-23')]);
  // Y si la trae en el medio, mes/día.
  const md = leerCertificadas([cabecera,
    [1, '', '', 'Galapa', 'Envase Marron 330R', 12, 'Planta Palmar', '', '5/12/2026'],
    [2, '', '', 'Galapa', 'Envase Marron 330R', 3, 'Planta Palmar', '', '5/23/2026'],
  ]);
  assert.deepEqual(filasCertificadas(md.columnas).map(f => [f.fecha, f.placa]), [[d('2026-05-12'), ''], [d('2026-05-23'), '']]);
  assert.equal(validarColumnasCertificadas(md.columnas), null);
  // Si la fecha no lo dice, lo dice la hora de inicio: 22/12 es día/mes, así que 05/12 es el 5 de diciembre.
  const porHora = leerCertificadas([cabecera, [1, '22/12/2026 9:00', '22/12/2026 9:05', 'Galapa', 'Envase Marron 330R', 12, 'Planta Palmar', '', '05/12/2026']]);
  assert.deepEqual(filasCertificadas(porHora.columnas).map(f => f.fecha), [d('2026-12-05')]);
});

test('las respuestas del formulario de la app se vuelven filas del módulo', () => {
  const filas = filasDeFormulario([
    { id: 'a1', creado_en: '2026-12-23T15:00:00Z', respuestas: { cd: 'Turbaco', referencia: 'Envase Marron 330R', estibas: 24, destino: 'planta palmar', placa: 'abc 123', fecha: '2026-12-23' } },
    { id: 'a2', creado_en: '2026-12-23T15:00:00Z', respuestas: { cd: 'Galapa', referencia: 'Envase Flint 330R', estibas: 0, destino: 'Planta Palmar', placa: 'X', fecha: '2026-12-23' } },
    { id: 'a3', creado_en: '2026-12-23T15:00:00Z', respuestas: { cd: 'Galapa', referencia: 'Envase Flint 330R', estibas: 5, destino: 'Planta Palmar', placa: 'X', fecha: '23/12/2026' } },
    { id: 'a4', creado_en: '2026-12-23T15:00:00Z', respuestas: { cd: 'Montería', estibas: 7, destino: 'Planta Itagüí', placa: 'QWE987', fecha: '2026-12-01' } },
  ]);
  assert.deepEqual(filas, [
    { fecha: d('2026-12-23'), cd: 'Turbaco', destino: 'Planta Palmar', referencia: 'Envase Marron 330R', estibas: 24, respuesta: -1, placa: 'ABC123', origen: 'app', id: 'a1' },
    { fecha: d('2026-12-01'), cd: 'Monteria', destino: 'Planta Itagüí', referencia: 'Sin referencia', estibas: 7, respuesta: -4, placa: 'QWE987', origen: 'app', id: 'a4' },
  ]);
  // Se suman con las del Excel en el cuadro de primero.
  const r = calcularCertificadas(filas, { desde: d('2026-12-01'), hasta: d('2026-12-23'), cds: [], destinos: [], referencias: [] }, METAS_INICIALES);
  assert.deepEqual([r.tarjetas.estibas, r.tarjetas.respuestas], [31, 2]);
});

test('la plantilla: una fila por envío, con las listas del formulario; las filas con errores no se suben', () => {
  const hoy = '2026-12-23';
  const lectura = leerPlantillaCertificadas([
    // Una hoja sin los encabezados se salta; en la otra, el encabezado puede no estar en la primera fila.
    [['CD', 'Referencia', 'Destino'], ['Galapa', 'Envase Marron 330R', 'Planta Palmar']],
    [
      ['Plantilla de envíos'],
      [...COLUMNAS_PLANTILLA],
      ['CD Cúcuta', 'envase marron 330 r', 20, 'palmar', 'abc 123', d('2026-12-22')],
      ['Montería', 'Botella Marron 1000Cc', '5', 'Planta Barranquilla', 'XYZ987', '21/12/2026'],
      ['Bogotá', 'Envase Marron 330R', 3, 'Planta Palmar', 'AAA111', '21/12/2026'],
      ['Galapa', 'Envase Rosado', 3, 'Planta Palmar', 'AAA111', '21/12/2026'],
      ['Galapa', 'Envase Marron 330R', 3, 'Planta Palmar', '', '21/12/2026'],
      ['Galapa', 'Envase Marron 330R', 2.5, 'Planta Palmar', 'AAA111', '21/12/2026'],
      ['Galapa', 'Envase Marron 330R', 3, 'Planta Palmar', 'AAA111', '24/12/2026'],
      ['Galapa', 'Envase Marron 330R', 3, '', 'AAA111', '21/12/2026'],
      [null, null, null, null, null, null],
    ],
  ], hoy);
  assert.deepEqual(lectura.envios, [
    { fila: 3, respuestas: { cd: 'Cucuta', referencia: 'Envase Marron 330R', estibas: 20, destino: 'Planta Palmar', placa: 'ABC123', fecha: '2026-12-22' } },
    { fila: 4, respuestas: { cd: 'Monteria', referencia: 'Botella Marron 1000Cc', estibas: 5, destino: 'Planta Barranquilla', placa: 'XYZ987', fecha: '2026-12-21' } },
  ]);
  assert.equal(lectura.conError, 6);
  assert.deepEqual(lectura.errores.map(e => e.replace(/:.*/, '')), ['Fila 5', 'Fila 6', 'Fila 7', 'Fila 8', 'Fila 9', 'Fila 10']);
  assert.match(lectura.errores[0], /CD «Bogotá» no está en la lista/);
  assert.match(lectura.errores[1], /referencia «Envase Rosado»/);
  assert.match(lectura.errores[2], /placa/);
  assert.match(lectura.errores[3], /entero/);
  assert.match(lectura.errores[4], /después de hoy/);
  assert.match(lectura.errores[5], /sin destino/);
  assert.throws(() => leerPlantillaCertificadas([[['Material', 'Cantidad']]], hoy), /columnas de la plantilla/);

  // También sirve el Excel que descarga el Forms (las preguntas como encabezados).
  const forms = leerPlantillaCertificadas([[
    ['Id', 'Hora de inicio', 'Hora de finalización', 'Correo electrónico', 'Nombre', 'Seleccione el CD', 'Seleccione la referencia a enviar', 'Indique la cantidad de estibas a enviar', 'Destino de envío', 'Indique la placa del vehículo', 'Indique la fecha de envío'],
    [7, '12/22/2026 8:00', '12/22/2026 8:05', 'anonymous', '', 'Galapa', 'Envase Marron 330R', 12, 'Planta Barranquilla', 'QWE456', d('2026-12-22')],
  ]], hoy);
  assert.deepEqual(forms.envios.map(e => e.respuestas), [{ cd: 'Galapa', referencia: 'Envase Marron 330R', estibas: 12, destino: 'Planta Barranquilla', placa: 'QWE456', fecha: '2026-12-22' }]);

  // La Green es la 330R (como en SAP); la «320R» que tenía la lista también se acepta.
  const green = leerPlantillaCertificadas([[[...COLUMNAS_PLANTILLA],
    ['Galapa', 'Envase Green 330R', 4, 'Planta Palmar', 'AAA111', '21/12/2026'],
    ['Galapa', 'Envase Green 320R', 2, 'Planta Palmar', 'AAA111', '21/12/2026'],
  ]], hoy);
  assert.equal(green.conError, 0);
  assert.deepEqual(green.envios.map(e => e.respuestas.referencia), ['Envase Green 330R', 'Envase Green 330R']);

  // Lo que ya está en el módulo (mismo día, CD, referencia, estibas, destino y placa) no se repite.
  const ya = filasDeFormulario([{ id: 'x', creado_en: '', respuestas: lectura.envios[0].respuestas }]);
  const r = sinRepetidos(lectura.envios, ya);
  assert.equal(r.repetidos, 1);
  assert.deepEqual(r.nuevos.map(e => e.fila), [4]);
});

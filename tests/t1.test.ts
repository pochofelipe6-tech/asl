import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { gzipSync } from 'node:zlib';
import { baseFalsa } from './base-cargas-falsa.ts';
import { combinarColumnas } from '../src/server/cargas.ts';
import {
  calcularT1, cdDeUbicacion, diaDeIso, filasAtct, filasEspera, horasATexto, leerAtct, leerEspera, minutosDelDia, minutosIngreso,
  opcionesT1, problemaCds, semanaDe, soloCdsApp, tipoDeEncabezado, turnoDe, validarColumnas, CDS_APP, COLUMNAS_ATCT, COLUMNAS_ESPERA,
} from '../src/shared/t1.ts';
import { rutasT1 } from '../src/server/t1.ts';

const dia = (iso: string) => diaDeIso(iso);
const hora = (h: number, m: number) => (h * 60 + m) / 1440;
// Filas crudas como las entrega la hoja "Export" de cada Excel.
const atctCrudo = [
  [...COLUMNAS_ATCT],
  [dia('2026-11-02'), '1', 'AAA111', 'GALAPA', 'Zona de atención', '11/2/2026 7:10:00 AM', '11/2/2026 8:40:00 AM', 0, hora(1, 30)],
  [dia('2026-11-02'), '2', 'BBB222', 'GALAPA', 'Zona de atención', '11/2/2026 3:00:00 PM', '11/2/2026 4:00:00 PM', 0, hora(1, 0)],
  [dia('2026-11-02'), '3', 'CCC333', 'MONTERIA', 'Zona de atención', '11/2/2026 11:30:00 PM', '11/3/2026 2:00:00 AM', 0, 1 + hora(2, 30)],
  [dia('2026-11-02'), '4', 'AAA111', 'GALAPA', 'Zona de espera', '11/2/2026 6:00:00 AM', '11/2/2026 7:10:00 AM', 0, hora(1, 10)],
  [dia('2026-11-03'), '5', 'DDD444', 'MONTERIA', 'Zona de atención', '11/3/2026', '11/3/2026 1:00:00 AM', 0, hora(1, 0)],
];
const esperaCruda = [
  [...COLUMNAS_ESPERA],
  ['AAA111', dia('2026-11-02') + hora(6, 0), dia('2026-11-02') + hora(5, 30), dia('2026-11-02') + hora(7, 0), dia('2026-11-02') + hora(8, 0), '00:30', '01:00', '01:30', 'Galapa'],
  ['ZZZ999', dia('2026-11-02') + hora(6, 0), dia('2026-11-02') + hora(5, 0), dia('2026-11-02') + hora(7, 0), dia('2026-11-02') + hora(8, 0), '01:00', '01:00', '02:00', 'Barranquilla'],
  ['CCC333', dia('2026-11-02') + hora(20, 0), dia('2026-11-02') + hora(21, 0), dia('2026-11-02') + hora(23, 0), dia('2026-11-03') + hora(1, 0), '02:00', '02:00', '04:00', 'Montería'],
];
const datos = () => ({ atct: filasAtct(leerAtct(atctCrudo).columnas), espera: filasEspera(leerEspera(esperaCruda).columnas) });

test('reconoce los dos Excel por su encabezado', () => {
  assert.equal(tipoDeEncabezado(COLUMNAS_ATCT), 'atct');
  assert.equal(tipoDeEncabezado(['placa', 'HORA PROGRAMADA', 'Enturnamiento', 'Inicio cargue/descargue', 'Fin cargue/descargue', 'Espera', 'Atencion', 'FTCT', 'UBI']), 'espera');
  assert.equal(tipoDeEncabezado(['Fecha', 'Placa']), null);
  assert.throws(() => leerAtct([['Otra', 'cosa']]), /columnas de ATCT/);
});

test('ESPERA nuevo del Power BI: columnas de más (Navegador, Espera Rp) y la nota de filtros al final', () => {
  const nuevo = [
    ['Navegador', 'Placa', 'Hora programada', 'Enturnamiento', 'Inicio cargue/descargue', 'Fin cargue/descargue', 'Espera Rp', 'Espera', 'Atención', 'FTCT', 'UBI'],
    ['GPS', 'AAA111', dia('2026-11-02') + hora(6, 0), dia('2026-11-02') + hora(5, 30), dia('2026-11-02') + hora(7, 0), dia('2026-11-02') + hora(8, 0), '09:99', '00:30', '01:00', '01:30', 'Galapa'],
    ['Sin GPS', 'BBB222', dia('2026-11-01') + hora(9, 0), dia('2026-10-31') + hora(22, 0), dia('2026-11-01') + hora(7, 0), dia('2026-11-01') + hora(8, 0), '00:00', '00:00', '01:00', '01:00', 'Montería'],
    ['Filtros aplicados: \r\nAño es 2026\r\nMes es Noviembre', null, null, null, null, null, null, null, null, null, null],
  ];
  assert.equal(tipoDeEncabezado(nuevo[0]), 'espera');
  const l = leerEspera(nuevo);
  assert.equal(l.filas, 2);
  assert.deepEqual(l.omitidas, [], 'la nota del Power BI no cuenta como fila dañada');
  const f = filasEspera(l.columnas);
  assert.deepEqual(f.map(x => [x.placa, x.espera, x.ubi]), [['AAA111', '00:30', 'Galapa'], ['BBB222', '00:00', 'Montería']], 'toma «Espera», no «Espera Rp»');
  assert.equal(f[1].fecha, dia('2026-10-31'), 'en la página la fila va en su fecha de enturnamiento');
  // ATCT con una columna de más al principio también se lee.
  const atct = leerAtct([['Otra', ...COLUMNAS_ATCT], ['x', ...atctCrudo[1]]]);
  assert.deepEqual(filasAtct(atct.columnas).map(x => x.placa), ['AAA111']);
});

test('horas, turnos, semanas y CD con las reglas del Power BI', () => {
  assert.equal(minutosDelDia(1 + hora(2, 30)), 150, 'hh:mm toma solo la hora del día, no los días');
  assert.equal(minutosDelDia('23:54'), 1434);
  assert.equal(minutosIngreso('1/1/2026 2:30:44 PM'), 870);
  assert.equal(minutosIngreso('11/8/2026'), 0, 'sin hora = medianoche');
  assert.deepEqual([turnoDe(359), turnoDe(360), turnoDe(839), turnoDe(840), turnoDe(1319), turnoDe(1320)], ['C', 'A', 'A', 'B', 'B', 'C']);
  assert.equal(semanaDe(dia('2026-01-01')), 1);
  assert.equal(semanaDe(dia('2026-01-04')), 2, 'la semana empieza el domingo');
  assert.equal(semanaDe(dia('2026-11-25')), 48);
  assert.equal(cdDeUbicacion('SANTA MARTA'), 'Santa Marta');
  assert.equal(cdDeUbicacion('Cartagena'), 'Cartagena Ka');
  assert.equal(cdDeUbicacion('Barranquilla'), '', 'no está en la tabla Gerencias');
  assert.equal(horasATexto(1.4166667), '1:25');
});

test('tarjetas y gráficos: zona de atención, espera por CD y FTCT', () => {
  const d = datos();
  const r = calcularT1(d, { desde: dia('2026-11-01'), hasta: dia('2026-11-30') });
  assert.equal(r.tarjetas.vehiculos, 4, 'solo la zona de atención');
  assert.equal(r.tarjetas.atencion, (1.5 + 1 + 2.5 + 1) / 4);
  // Sin filtros de ATCT, la espera toma todas sus filas (también la de Barranquilla, que no tiene CD).
  assert.equal(r.tarjetas.espera, (0.5 + 1 + 2) / 3);
  // El FTCT usa la zona de atención: la espera se limita a los CD que tienen atención (Galapa y Monteria).
  assert.equal(r.tarjetas.ftct, (1.5 + 1 + 2.5 + 1) / 4 + (0.5 + 2) / 2);
  const galapa = r.porCd.find(c => c.cd === 'Galapa')!;
  assert.equal(galapa.atencion, 1.25);
  assert.equal(galapa.espera, 0.5);
  assert.deepEqual(r.porTurno.map(t => [t.turno, t.atencion]), [['A', 1.5], ['B', 1], ['C', 1.75]]);
  assert.equal(r.porTurno.find(t => t.turno === 'C')!.espera, 2, 'turno C solo tiene Monteria');
  assert.equal(r.exclusionesAtencion.length, 2, 'mayores que 1,41 h');
  assert.equal(r.exclusionesEspera.length, 3, 'mayores que 0,41 h (sin filtros de ATCT, todas las filas de espera)');
  assert.deepEqual(r.mapaAtencion.cds, ['Galapa', 'Monteria']);
  assert.equal(r.mapaEspera.valores[1][r.mapaEspera.fechas.indexOf(dia('2026-11-02'))], 2);
  assert.equal(r.porSemana[0].atencion, (1.5 + 1 + 2.5 + 1.1666666666666667 + 1) / 5, 'la tendencia semanal incluye todas las zonas');
});

test('un filtro de CD limita también la espera', () => {
  const r = calcularT1(datos(), { cds: ['galapa'] });
  assert.equal(r.tarjetas.vehiculos, 2);
  assert.equal(r.tarjetas.espera, 0.5);
  const o = opcionesT1(datos());
  assert.deepEqual(o.cds, ['Galapa', 'Monteria']);
  assert.equal(o.ultimaEspera, dia('2026-11-02'));
});

test('la tendencia mensual no depende del rango de fechas', () => {
  const r = calcularT1(datos(), { desde: dia('2026-12-01'), hasta: dia('2026-12-31') });
  assert.equal(r.tarjetas.vehiculos, 0);
  assert.equal(r.mensual.length, 1);
  assert.equal(r.mensual[0].mes, '2026-11');
});

test('los 17 CD de la app se reconocen también con tildes o con otro de sus nombres', () => {
  assert.equal(CDS_APP.length, 17);
  for (const cd of CDS_APP) assert.equal(cdDeUbicacion(cd.toUpperCase()), cd);
  assert.deepEqual(['SAN ANDRÉS', 'Torices', 'udc  torices', 'CÚCUTA'].map(cdDeUbicacion), ['San Andres', 'UDC Torices', 'UDC Torices', 'Cucuta']);
  assert.deepEqual(['SIBERIA', 'GIRARDOTA', 'Santander', ''].map(cdDeUbicacion), ['', '', '', '']);
});

test('al subir solo queda lo de los CD de la app; lo de los demás se excluye y se informa', () => {
  const fila = (iso: string, placa: string, ubicacion: string) => [dia(iso), 'R', placa, ubicacion, 'Zona de atención', '12/1/2026 7:00:00 AM', '12/1/2026 8:00:00 AM', 0, hora(1, 0)];
  const { columnas } = leerAtct([[...COLUMNAS_ATCT], fila('2026-12-01', 'SIB1', 'SIBERIA'), fila('2026-12-01', 'AAA1', 'GALAPA'), fila('2026-12-03', 'BBB2', 'MONTERIA'),
    fila('2026-12-02', 'SIB1', 'Siberia'), fila('2026-12-04', 'AAA1', 'GALAPA'), fila('2026-12-20', 'PAS1', 'PASTO'), fila('2026-12-04', 'CCC3', 'GALAPA')]);
  const r = soloCdsApp(columnas);
  assert.deepEqual(r.cds, [
    { cd: 'Galapa', filas: 3, placas: 2, dias: 2, desde: dia('2026-12-01'), hasta: dia('2026-12-04') },
    { cd: 'Monteria', filas: 1, placas: 1, dias: 1, desde: dia('2026-12-03'), hasta: dia('2026-12-03') },
  ]);
  assert.deepEqual(r.excluidas, [{ ubicacion: 'SIBERIA', filas: 2 }, { ubicacion: 'PASTO', filas: 1 }]);
  assert.equal(validarColumnas(r.columnas, 'atct'), null, 'lo que queda sigue siendo una carga válida');
  assert.deepEqual([r.columnas.placas, r.columnas.ubicaciones], [['AAA1', 'BBB2', 'CCC3'], ['GALAPA', 'MONTERIA']], 'sin rastro de los otros CD');
  // Las filas que se guardan quedan iguales a como venían.
  assert.deepEqual(filasAtct(r.columnas), filasAtct(columnas).filter(f => f.cd));
  const espera = leerEspera(esperaCruda).columnas, e = soloCdsApp(espera);
  assert.deepEqual([e.cds.map(x => x.cd), e.excluidas], [['Galapa', 'Monteria'], [{ ubicacion: 'Barranquilla', filas: 1 }]]);
  assert.equal(validarColumnas(e.columnas, 'espera'), null);
  assert.deepEqual(filasEspera(e.columnas), filasEspera(espera).filter(f => f.cd));
  // Si todo es de otros CD no queda nada; si todo es de la app, pasa igual.
  assert.deepEqual(soloCdsApp(leerAtct([[...COLUMNAS_ATCT], fila('2026-12-01', 'SIB1', 'SIBERIA')]).columnas).cds, []);
  const limpio = leerAtct(atctCrudo).columnas;
  assert.equal(soloCdsApp(limpio).columnas, limpio);
  // El servidor no guarda otros CD aunque lleguen.
  assert.match(problemaCds(columnas)!, /SIBERIA, Siberia, PASTO/);
  assert.equal(problemaCds(r.columnas), null);
});

test('valida lo que llega al servidor', () => {
  const { columnas } = leerAtct(atctCrudo);
  assert.equal(validarColumnas(columnas, 'atct'), null);
  assert.match(validarColumnas(columnas, 'espera')!, /tipo/);
  assert.match(validarColumnas({ ...columnas, placa: [99, 0, 0, 0, 0] }, 'atct')!, /índices/);
  assert.match(validarColumnas({ ...columnas, minutos: [1, 2] }, 'atct')!, /minutos/);
});


/** Levanta las rutas en un puerto libre; devuelve la dirección y cómo cerrarlo. */
async function levantar(base: ReturnType<typeof baseFalsa>) {
  const app = express();
  app.use('/api/t1', rutasT1(base.pool, req => (req.get('x-test-user') ? { sub: 'u1', nombre: 'Operador' } : null)));
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  return { url: `http://127.0.0.1:${(server.address() as { port: number }).port}/api/t1`, cerrar: () => server.close() };
}
const h = { 'x-test-user': '1' };
const subirA = (url: string, tipo: string, body: Buffer, archivo: string) => fetch(`${url}/cargar/${tipo}`, { method: 'POST', headers: { ...h, 'Content-Type': 'application/octet-stream', 'x-t1-archivo': encodeURIComponent(archivo) }, body });
const comprimir = (crudo: unknown[][]) => gzipSync(JSON.stringify(leerAtct(crudo).columnas));

test('la API guarda cargas comprimidas y entrega los datos', async () => {
  const base = baseFalsa();
  const { url, cerrar } = await levantar(base);
  try {
    assert.equal((await fetch(`${url}/estado`)).status, 401);
    const cuerpo = comprimir(atctCrudo);
    assert.equal((await subirA(url, 'espera', cuerpo, 'ATCT nov.xlsx')).status, 400, 'tipo cruzado');
    assert.equal((await subirA(url, 'atct', Buffer.from('no es gzip'), 'ATCT nov.xlsx')).status, 400);
    const otroCd = await subirA(url, 'atct', comprimir([...atctCrudo, [dia('2026-11-03'), '6', 'SIB111', 'SIBERIA', 'Zona de atención', '', '', 0, hora(1, 0)]]), 'ATCT nov.xlsx');
    assert.equal(otroCd.status, 400, 'no admite otros CD');
    assert.match((await otroCd.json()).error, /SIBERIA/);
    assert.equal(base.cargas.length, 0);
    const ok = await subirA(url, 'atct', cuerpo, 'ATCT nov.xlsx');
    assert.equal(ok.status, 201);
    assert.deepEqual(await ok.json(), {
      tipo: 'atct', archivo: 'ATCT nov.xlsx', filas: 5, desde: '2026-11-02', hasta: '2026-11-03', creado_en: base.cargas[0].creado_en.toISOString(),
      reemplazadas: 0, total: { filas: 5, desde: '2026-11-02', hasta: '2026-11-03' },
    });
    const estado = await (await fetch(`${url}/estado`, { headers: h })).json();
    assert.deepEqual([estado.atct.archivo, estado.atct.filas, estado.atct.cargas], ['ATCT nov.xlsx', 5, 1]);
    assert.equal(estado.espera, null);
    const datosRecibidos = await (await fetch(`${url}/datos/atct`, { headers: h })).json();
    assert.equal(datosRecibidos.fecha.length, 5, 'el navegador recibe el JSON descomprimido');
    assert.equal(base.estado.pedidasJuntado, 0, 'lo recién subido sale de la memoria del servidor, sin volver a pedirlo');
    assert.equal((await fetch(`${url}/datos/espera`, { headers: h })).status, 404);
  } finally { cerrar(); }
});

test('el reporte mensual de hoy reemplaza el mes completo y borra los de antes de ese mes', async () => {
  // Sin la tabla de lo juntado: el servidor la crea sola.
  const base = baseFalsa({ conTablaJuntado: false });
  const { url, cerrar } = await levantar(base);
  // El reporte de hoy (del mismo mes): trae el 3 de noviembre corregido (otra placa) y el 4, pero ya no el 2.
  const delDia = [
    [...COLUMNAS_ATCT],
    [dia('2026-11-03'), '9', 'EEE555', 'MONTERIA', 'Zona de atención', '11/3/2026 9:00:00 AM', '11/3/2026 10:00:00 AM', 0, hora(1, 0)],
    [dia('2026-11-04'), '10', 'FFF666', 'GALAPA', 'Zona de atención', '11/4/2026 9:00:00 AM', '11/4/2026 11:00:00 AM', 0, hora(2, 0)],
  ];
  const placas = (c: ReturnType<typeof leerAtct>['columnas']) => filasAtct(c).map(f => `${f.fecha - dia('2026-11-01') + 1}:${f.placa}`);
  try {
    assert.equal((await subirA(url, 'atct', comprimir(atctCrudo), 'ATCT histórico.xlsx')).status, 201);
    assert.ok(base.estado.tablaJuntado, 'la tabla se creó');
    const ok = await subirA(url, 'atct', comprimir(delDia), 'ATCT 4 nov.xlsx');
    const cuerpo = await ok.json();
    assert.deepEqual(cuerpo.total, { filas: 2, desde: '2026-11-03', hasta: '2026-11-04' });
    assert.equal(cuerpo.reemplazadas, 1, 'el reporte de antes de noviembre se borra');
    const juntos = await (await fetch(`${url}/datos/atct`, { headers: h })).json();
    assert.equal(validarColumnas(juntos, 'atct'), null, 'lo juntado sigue siendo una carga válida');
    assert.deepEqual(placas(juntos), ['3:EEE555', '4:FFF666'], 'de noviembre queda solo el reporte de hoy (el 2 ya no está)');
    assert.deepEqual(base.cargas.map(c => c.archivo), ['ATCT 4 nov.xlsx'], 'queda guardado solo el último reporte del mes');
    const estado = await (await fetch(`${url}/estado`, { headers: h })).json();
    assert.deepEqual([estado.atct.archivo, estado.atct.filas, estado.atct.desde, estado.atct.hasta, estado.atct.cargas], ['ATCT 4 nov.xlsx', 2, '2026-11-03', '2026-11-04', 1]);
  } finally { cerrar(); }

  // Otro servidor (sin memoria) y sin lo juntado: se rehace con las cargas guardadas y da lo mismo.
  base.juntado.clear();
  const otro = await levantar(base);
  try {
    const estado = await (await fetch(`${otro.url}/estado`, { headers: h })).json();
    assert.deepEqual([estado.atct.filas, estado.atct.desde, estado.atct.hasta], [2, '2026-11-03', '2026-11-04']);
    assert.deepEqual(placas(await (await fetch(`${otro.url}/datos/atct`, { headers: h })).json()), ['3:EEE555', '4:FFF666']);
  } finally { otro.cerrar(); }
});

test('los otros meses se conservan y un archivo de dos meses solo pierde el mes que se reemplaza', async () => {
  const base = baseFalsa();
  const { url, cerrar } = await levantar(base);
  const fila = (iso: string, placa: string) => [dia(iso), placa, placa, 'GALAPA', 'Zona de atención', `${iso} 9:00:00 AM`, `${iso} 10:00:00 AM`, 0, hora(1, 0)];
  const placas = (c: ReturnType<typeof leerAtct>['columnas']) => filasAtct(c).map(f => f.placa);
  try {
    // Un archivo con octubre y noviembre, y después el reporte de noviembre.
    assert.equal((await subirA(url, 'atct', comprimir([[...COLUMNAS_ATCT], fila('2026-10-30', 'OCT30'), fila('2026-11-01', 'NOV01')]), 'ATCT oct-nov.xlsx')).status, 201);
    const nov = await subirA(url, 'atct', comprimir([[...COLUMNAS_ATCT], fila('2026-11-01', 'NOV01B'), fila('2026-11-02', 'NOV02')]), 'ATCT nov.xlsx');
    assert.equal((await nov.json()).reemplazadas, 0, 'el de octubre y noviembre no se borra: todavía trae octubre');
    assert.deepEqual(placas(await (await fetch(`${url}/datos/atct`, { headers: h })).json()), ['OCT30', 'NOV01B', 'NOV02']);
    // Mañana: el reporte de noviembre del 1 al 3 reemplaza al de ayer (que se borra); octubre sigue.
    const hoy = await subirA(url, 'atct', comprimir([[...COLUMNAS_ATCT], fila('2026-11-01', 'NOV01C'), fila('2026-11-02', 'NOV02C'), fila('2026-11-03', 'NOV03C')]), 'ATCT nov 3.xlsx');
    assert.equal((await hoy.json()).reemplazadas, 1);
    assert.deepEqual(base.cargas.map(c => c.archivo), ['ATCT oct-nov.xlsx', 'ATCT nov 3.xlsx']);
    assert.deepEqual(placas(await (await fetch(`${url}/datos/atct`, { headers: h })).json()), ['OCT30', 'NOV01C', 'NOV02C', 'NOV03C']);
  } finally { cerrar(); }
  // Rehecho desde las cargas guardadas: lo mismo.
  base.juntado.clear();
  const otro = await levantar(base);
  try {
    assert.deepEqual(placas(await (await fetch(`${otro.url}/datos/atct`, { headers: h })).json()), ['OCT30', 'NOV01C', 'NOV02C', 'NOV03C']);
  } finally { otro.cerrar(); }
});

test('al juntar no se pierde ninguna columna', () => {
  const esquema = { filas: ['fecha'] };
  const base = { tipo: 'x', version: 1, fecha: [1] };
  assert.deepEqual(combinarColumnas(esquema, base, [1], { tipo: 'x', version: 1, fecha: [2] }, [2]), { tipo: 'x', version: 1, fecha: [1, 2] });
  assert.throws(() => combinarColumnas(esquema, { ...base, otra: [5] }, [1], base, [1]), /otra/);
});

test('ESPERA también reemplaza el mes completo', async () => {
  const base = baseFalsa();
  const { url, cerrar } = await levantar(base);
  const gz = (crudo: unknown[][]) => gzipSync(JSON.stringify(soloCdsApp(leerEspera(crudo).columnas).columnas)); // como la página
  try {
    assert.equal((await subirA(url, 'espera', gz(esperaCruda), 'ESPERA.xlsx')).status, 201);
    // El reporte de noviembre de hoy (solo trae el 3): el del 2 que se subió antes ya no queda.
    const del3 = [[...COLUMNAS_ESPERA], ['GGG777', dia('2026-11-03') + hora(6, 0), dia('2026-11-03') + hora(5, 0), dia('2026-11-03') + hora(7, 0), dia('2026-11-03') + hora(8, 0), '01:00', '01:00', '02:00', 'Galapa']];
    assert.deepEqual((await (await subirA(url, 'espera', gz(del3), 'ESPERA 3 nov.xlsx')).json()).total, { filas: 1, desde: '2026-11-03', hasta: '2026-11-03' });
    const juntos = await (await fetch(`${url}/datos/espera`, { headers: h })).json();
    assert.equal(validarColumnas(juntos, 'espera'), null);
    assert.deepEqual(filasEspera(juntos).map(f => f.placa), ['GGG777']);
    assert.equal(base.cargas.length, 1, 'el ESPERA anterior de noviembre se borró');
  } finally { cerrar(); }
});

test('ESPERA: el mes del reporte es el de la Hora programada (una fila enturnada en octubre no borra octubre)', async () => {
  const base = baseFalsa();
  const { url, cerrar } = await levantar(base);
  const gz = (crudo: unknown[][]) => gzipSync(JSON.stringify(soloCdsApp(leerEspera(crudo).columnas).columnas)); // como la página
  const fila = (placa: string, prog: string, entur: string) => [placa, dia(prog) + hora(9, 0), dia(entur) + hora(8, 0), dia(entur) + hora(9, 0), dia(entur) + hora(10, 0), '00:30', '01:00', '01:30', 'Galapa'];
  const placas = async () => filasEspera(await (await fetch(`${url}/datos/espera`, { headers: h })).json()).map(f => f.placa).sort();
  try {
    assert.equal((await subirA(url, 'espera', gz([[...COLUMNAS_ESPERA], fila('OCT20', '2026-10-20', '2026-10-20'), fila('OCT22', '2026-10-22', '2026-10-22')]), 'ESPERA oct.xlsx')).status, 201);
    // El reporte de noviembre trae una fila programada el 1/11 que se enturnó el 31/10.
    const nov = await subirA(url, 'espera', gz([[...COLUMNAS_ESPERA], fila('NOV01', '2026-11-01', '2026-10-31'), fila('NOV02', '2026-11-02', '2026-11-02')]), 'espera nov.xlsx');
    const cuerpo = await nov.json();
    assert.equal(cuerpo.reemplazadas, 0, 'el reporte de octubre sigue guardado');
    assert.deepEqual(cuerpo.total, { filas: 4, desde: '2026-10-20', hasta: '2026-11-02' });
    assert.deepEqual(await placas(), ['NOV01', 'NOV02', 'OCT20', 'OCT22'], 'octubre se conserva y la fila del 31/10 entra con noviembre');
    // Al otro día, el reporte de noviembre otra vez: reemplaza el de ayer (también la fila enturnada el 31/10) y octubre sigue.
    const otra = await subirA(url, 'espera', gz([[...COLUMNAS_ESPERA], fila('NOV01B', '2026-11-01', '2026-10-31'), fila('NOV03', '2026-11-03', '2026-11-03')]), 'espera nov 2.xlsx');
    assert.equal((await otra.json()).reemplazadas, 1);
    assert.deepEqual(await placas(), ['NOV01B', 'NOV03', 'OCT20', 'OCT22']);
  } finally { cerrar(); }
});

test('mapa de calor: fila Regional y columna MTD como los totales del Power BI', () => {
  const m = calcularT1(datos(), { desde: dia('2026-11-01'), hasta: dia('2026-11-30') }).mapaAtencion;
  assert.deepEqual(m.cds, ['Galapa', 'Monteria']);
  // Regional del 2/11: todas las filas del día (1,5 + 1 + 2,5) / 3, no el promedio de los promedios de cada CD.
  assert.equal(m.regional[m.fechas.indexOf(dia('2026-11-02'))], (1.5 + 1 + 2.5) / 3);
  assert.equal(m.regional[m.fechas.indexOf(dia('2026-11-03'))], 1);
  assert.deepEqual(m.mtd, [1.25, (2.5 + 1) / 2], 'MTD: todo el rango de cada CD');
  assert.equal(m.mtdRegional, (1.5 + 1 + 2.5 + 1) / 4, 'en la esquina, todo junto');
});

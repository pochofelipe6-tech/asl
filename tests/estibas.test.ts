import assert from 'node:assert/strict';
import test from 'node:test';
import { COLUMNAS_ESTIBAS, ESQUEMA_ESTIBAS, calcularEstibas, documentosEstibas, esEncabezadoEstibas, leerEstibas, nombreCentro, nombreDestino, opcionesEstibas, validarColumnasEstibas } from '../src/shared/estibas.ts';
import type { ColumnasEstibas } from '../src/shared/estibas.ts';
import { diaDeIso } from '../src/shared/t1.ts';
import { combinarColumnas } from '../src/server/cargas.ts';

const d = diaDeIso;
// Los datos de ejemplo del tablero original (control_facturacion_estibas_bavaria): 7 documentos del 15/12/2026.
const EJEMPLO = [
  ['6369768114', '3500159', 'Caja Plástica Café 330cc X 30', 'AV10', 'IBA28', -1620],
  ['6369768114', '3500162', 'Envase Marron 330R', 'AV10', 'IBA28', -48600],
  ['6369768114', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IBA28', -36],
  ['6369779299', '3500159', 'Caja Plástica Café 330cc X 30', 'AV10', 'IBA28', -1080],
  ['6369779299', '3500159', 'Caja Plástica Café 330cc X 30', 'AV10', 'IBA28', -270],
  ['6369779299', '3500162', 'Envase Marron 330R', 'AV10', 'IBA28', -32400],
  ['6369779299', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IBA28', -40],
  ['6369779299', '3501224', 'CAJA PLASTICA MARRON 250cc x38', 'AV10', 'IBA28', -450],
  ['6369798582', '3500005', 'Envase Costeñita 175R', 'AV10', 'IAG01', -77976],
  ['6369798582', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IAG01', -40],
  ['6369798582', '3500231', 'Caja Plástica Café 225cc X 38', 'AV10', 'IAG01', -2052],
  ['6369798582', '3501224', 'CAJA PLASTICA MARRON 250cc x38', 'AV10', 'IAG01', -90],
  ['6369802401', '3500005', 'Envase Costeñita 175R', 'AV10', 'IAG01', -77976],
  ['6369802401', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IAG01', -40],
  ['6369802401', '3500231', 'Caja Plástica Café 225cc X 38', 'AV10', 'IAG01', -2052],
  ['6369802401', '3501224', 'CAJA PLASTICA MARRON 250cc x38', 'AV10', 'IAG01', -90],
  ['6369805702', '3500005', 'Envase Costeñita 175R', 'AV10', 'IAG01', -82080],
  ['6369805702', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IAG01', -40],
  ['6369805702', '3500231', 'Caja Plástica Café 225cc X 38', 'AV10', 'IAG01', -2160],
  ['6369806532', '3500159', 'Caja Plástica Café 330cc X 30', 'AV10', 'IAG01', -1620],
  ['6369806532', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IAG01', -96],
  ['6369806532', '3501430', 'ENVASE COSTENA BACANA 320CC R', 'AV10', 'IAG01', -48600],
  ['6369807445', '3500005', 'Envase Costeñita 175R', 'AV10', 'IAG01', -65664],
  ['6369807445', '3500163', 'Estiba Cerv Madera 1280X1080X120', 'AV10', 'IAG01', -40],
  ['6369807445', '3500231', 'Caja Plástica Café 225cc X 38', 'AV10', 'IAG01', -1728],
  ['6369807445', '3501224', 'CAJA PLASTICA MARRON 250cc x38', 'AV10', 'IAG01', -360],
] as const;
/** Como lo exporta SAP (Z45): con más columnas de las que se usan y en otro orden. */
const CABECERA = ['Doc.mat.', 'Material', 'Texto breve de material', 'Ce.', 'Alm.', 'Destinatario', 'Cantidad', 'Fe.contab.', 'Referencia', 'Usuario'];
const hoja = (fecha: unknown = '15/12/2026', filas = EJEMPLO) => [
  CABECERA,
  ...filas.map(([doc, mat, desc, ce, dest, cant]) => [Number(doc), Number(mat), desc, ce, '1001', dest, cant, fecha, '', 'USR']),
  ['', '', '', '', '', '', -999_999, '', '', ''], // fila de totales sin documento: no cuenta
];

test('lee el Z45 de SAP y valida lo que llega al servidor', () => {
  assert.ok(esEncabezadoEstibas(COLUMNAS_ESTIBAS));
  assert.ok(esEncabezadoEstibas(['Documento', 'Código material', 'Centro', 'Destino', 'Qty', 'Fecha']), 'acepta los otros nombres del tablero original');
  assert.ok(!esEncabezadoEstibas(['Doc.mat.', 'Material', 'Ce.', 'Cantidad', 'Fe.contab.']), 'sin Destinatario no es un Z45');
  assert.throws(() => leerEstibas([['Otra', 'cosa']]), /columnas del Z45/);
  const l = leerEstibas(hoja());
  assert.equal(l.filas, 26);
  assert.deepEqual([l.desde, l.hasta], [d('2026-12-15'), d('2026-12-15')]);
  assert.equal(l.columnas.documento[0], '6369768114', 'el documento numérico queda como texto');
  assert.equal(validarColumnasEstibas(l.columnas), null);
  assert.match(validarColumnasEstibas({ ...l.columnas, tipo: 'bajas' })!, /tipo/);
  assert.match(validarColumnasEstibas({ ...l.columnas, destino: l.columnas.destino.map(() => 99) })!, /destino/);
  // La fecha también llega como número de Excel o como fecha (medianoche de Colombia).
  assert.equal(leerEstibas(hoja(d('2026-12-16'))).desde, d('2026-12-16'));
  assert.equal(leerEstibas(hoja(new Date('2026-12-17T05:00:00Z'))).desde, d('2026-12-17'));
  const mala = leerEstibas([CABECERA, ['1', '3500163', '', 'AV10', '', 'IAG01', -1, 'ayer'], ['2', '3500163', '', 'AV10', '', 'IAG01', -1, '15/12/2026']]);
  assert.deepEqual(mala.omitidas, [{ fila: 2, motivo: 'Fecha contable no válida' }]);
});

test('estibas de cada documento como el tablero original: envases, plástico cola y madera vacía', () => {
  const docs = documentosEstibas(leerEstibas(hoja()).columnas);
  assert.equal(docs.length, 7);
  const doc = (n: string) => docs.find(g => g.documento === n)!;
  // Envases con sus cajas justas: 48.600 / 30 = 1.620 cajas = 36 estibas; la madera alcanza justo.
  assert.deepEqual([doc('6369768114').estibasEnvases, doc('6369768114').plasticoCola, doc('6369768114').maderaSuelta], [36, 0, 0]);
  // Cajas de más (270 de 330 cc → 6 estibas) y cajas sin envase (450 de 250 cc → 10 estibas).
  const g = doc('6369779299');
  assert.deepEqual([g.estibasEnvases, g.plasticoCola, g.requeridas, g.madera, g.maderaSuelta], [24, 16, 40, 40, 0]);
  assert.deepEqual(g.colaPorCaja, { '3500159': 6, '3501224': 10 });
  assert.deepEqual(g.lineas.map(l => [l.material, l.estibas, l.cajaSola]), [
    ['3500159', 0, false], ['3500159', 6, true], ['3500162', 24, false], ['3500163', 40, false], ['3501224', 10, true],
  ], 'las cajas van primero con sus envases; las que sobran quedan solas');
  // Madera de más: 96 facturadas para 36 que pide la carga → 60 vacías.
  assert.deepEqual([doc('6369806532').requeridas, doc('6369806532').maderaSuelta], [36, 60]);

  const r = calcularEstibas(docs);
  assert.deepEqual(r.tarjetas, { documentos: 7, estibasCarga: 272, cajasSolas: 28, maderaVacia: 60 });
  assert.deepEqual(r.composicion, { envases: 244, cola: 28, maderaSuelta: 60, plasticas: 0 });
  assert.equal(r.lineas, 26);
  assert.deepEqual(r.maderaPorCd, [{ nombre: 'Turbaco (AV10)', valor: 60 }]);
  assert.deepEqual(r.cajasPorCd['3501224'], [{ nombre: 'Turbaco (AV10)', valor: 22 }]);
  assert.deepEqual(r.cajasPorDestino['3500159'], [{ nombre: 'Atlántico', valor: 6 }]);
  assert.deepEqual(r.cajasPorDestino['3501224'], [{ nombre: 'Barranquilla', valor: 12 }, { nombre: 'Atlántico', valor: 10 }]);
  assert.deepEqual(r.matriz.map(f => [f.destino, f.valores['3500159'], f.valores['3501224']]), [['Atlántico', 6, 10], ['Barranquilla', 0, 12]]);
  assert.deepEqual(r.porDia, [{ dia: d('2026-12-15'), facturas: 7, envases: 244, cola: 28, madera: 60 }]);
  assert.deepEqual(r.porCentro, [{ nombre: 'Turbaco (AV10)', carga: 272, madera: 60 }]);
  assert.deepEqual(r.porPlanta, [{ nombre: 'Barranquilla', envases: 184, cola: 12 }, { nombre: 'Atlántico', envases: 60, cola: 16 }]);
});

test('por día: todos los días entre el primero y el último, con ceros en los que no hubo facturas', () => {
  const lunes = leerEstibas(hoja('14/12/2026', EJEMPLO.slice(0, 3))).columnas;
  const miercoles = leerEstibas(hoja('16/12/2026', EJEMPLO.slice(3, 8))).columnas;
  const junto = combinarColumnas(ESQUEMA_ESTIBAS, lunes, lunes.fecha, miercoles, miercoles.fecha) as unknown as ColumnasEstibas;
  const r = calcularEstibas(documentosEstibas(junto));
  assert.deepEqual(r.porDia.map(x => [x.dia, x.facturas, x.envases + x.cola]), [[d('2026-12-14'), 1, 36], [d('2026-12-15'), 0, 0], [d('2026-12-16'), 1, 40]]);
  assert.deepEqual(calcularEstibas([]).porDia, []);
});

test('filtros por CD, destino (por planta), fechas y documento', () => {
  const docs = documentosEstibas(leerEstibas(hoja()).columnas);
  assert.equal(calcularEstibas(docs, { destino: 'Atlántico' }).tarjetas.documentos, 2);
  assert.equal(calcularEstibas(docs, { centro: 'AV20' }).tarjetas.documentos, 0);
  assert.equal(calcularEstibas(docs, { desde: d('2026-12-16') }).tarjetas.documentos, 0);
  assert.equal(calcularEstibas(docs, { buscar: ' 806532 ' }).tarjetas.maderaVacia, 60);
  const o = opcionesEstibas(docs);
  assert.deepEqual([o.centros, o.destinos, o.desde, o.hasta], [['AV10'], ['Atlántico', 'Barranquilla'], d('2026-12-15'), d('2026-12-15')]);
  assert.equal(nombreCentro('AV20'), 'Cúcuta (AV20)');
  assert.equal(nombreDestino('IXX99'), 'IXX99');
});

test('cada Excel llena sus fechas: lo de otros días se conserva', () => {
  const lunes = leerEstibas(hoja('15/12/2026')).columnas;
  const martes = leerEstibas(hoja('16/12/2026', EJEMPLO.slice(0, 3))).columnas;
  const junto = combinarColumnas(ESQUEMA_ESTIBAS, lunes, lunes.fecha, martes, martes.fecha) as unknown as ColumnasEstibas;
  assert.equal(validarColumnasEstibas(junto), null);
  assert.equal(junto.fecha.length, 29);
  // El mismo día otra vez reemplaza lo anterior de ese día.
  const otraVez = combinarColumnas(ESQUEMA_ESTIBAS, junto, junto.fecha, martes, martes.fecha) as unknown as ColumnasEstibas;
  assert.equal(otraVez.fecha.length, 29);
});

test('cantidades escritas como texto (.xls de texto o HTML de SAP, .csv): con el separador decimal del archivo', () => {
  const cab = ['Doc.mat.', 'Material', 'Ce.', 'Destinatario', 'Cantidad', 'Fe.contab.'];
  const fila = (material: string, cantidad: string, fecha: string) => ['6369768114', material, 'AV10', 'IBA28', cantidad, fecha];
  const sap = leerEstibas([cab, fila('3500159', '1,620.000-', '15.12.2026'), fila('3500162', '48,600.000-', '15.12.2026'), fila('3500163', '36.000-', '15.12.2026')]);
  assert.deepEqual(sap.columnas.cantidad, [-1620, -48600, -36]);
  assert.equal(sap.desde, d('2026-12-15'));
  const es = leerEstibas([cab, fila('3500159', '-1620', '15/12/2026'), fila('3500162', '-48.600', '15/12/2026'), fila('3500163', '-36', '15/12/2026')]);
  assert.deepEqual(es.columnas.cantidad, [-1620, -48600, -36]);
});

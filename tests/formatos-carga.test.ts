import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import {
  aplicarComplementos, columnasComplemento, columnasTablaJefa, enteroComoExcel, fotoDelDia, fotosComplemento, identificarFormato, lunesDeSemana, semanaDeDia, validarColumnasComplemento,
} from '../src/shared/formatos-carga.ts';
import { convertirListadoTransitos, transitosConCc } from '../src/shared/formato-transitos.ts';
import type { ColumnasComplemento, LecturaTablaJefa } from '../src/shared/formatos-carga.ts';
import type { ColumnasInventario } from '../src/shared/inventario.ts';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { sonFilasPlantas } from '../src/shared/formato-plantas.ts';
import type { ReferenciasPlantas } from '../src/shared/formato-plantas.ts';
import { armadorTablasTransitos, tablasTransitos } from '../src/shared/transitos-tablas.ts';
import { correctorFechas, diaVolteado } from '../src/shared/fecha-volteada.ts';
import { ESQUEMA_INVENTARIO, filasInventario, inventarioDeDias, validarColumnasInventario } from '../src/shared/inventario.ts';
import type { FilaInventario } from '../src/shared/inventario.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
type Celda = string | number | null;
/** Un libro de Excel de prueba (comprimido, como los de verdad) con las hojas dadas. */
function libro(hojas: Record<string, Celda[][]>): Blob {
  const l = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  return new Blob([XLSX.write(l, { type: 'buffer', bookType: 'xlsx', compression: true })]);
}

test('reconoce cada formato por sus hojas (y el de plantas también por el nombre)', () => {
  const f = (hojas: string[], nombre = 'archivo.xlsx') => identificarFormato(new Set(hojas), nombre);
  assert.equal(f(['capacidades', 'zexi', 'transitos', 'td unidades']), 'zexi');
  assert.equal(f(['capacidades', 'zexi', 'transitos', 'td unidades'], '2.1. Plantas H2 2026.xlsx'), 'plantas');
  assert.equal(f(['zexi']), 'plantas', 'una hoja ZEXI sin la hoja Tránsitos es la de plantas');
  assert.equal(f(['capacidades', 'td cap']), 'capacidades');
  assert.equal(f(['inventarios', 'base', 'cronograma de inve', 'modificar datos', 'td inventarios']), 'inventario_fiscal');
  assert.equal(f(['fuentes', 'hoja2', 'datos', 'transitos', 'top 10 cds', 'preventa x canal', 'so']), 'preventa_cd');
  assert.equal(f(['fuente', 'td gerencias', 'data', 'transitos', 'td transitos sku', 'llave']), 'transitos_llave');
  assert.equal(f(['ocupacion', 'ocupacion cds', 'regional']), null, 'el reporte 3.1 se reconoce por su tabla dinámica');
  assert.equal(f(['hoja1']), null);
});

test('Capacidades País: CD (columna C) → Capacidad 2026 (columna F), la primera fila de cada CD', async () => {
  const archivo = libro({
    Capacidades: [[null, null, 'CD', 'Site Name', 'Capacidad 2025 (Hl)', 'Capacidad 2026 (Hl)'], [null, null, 'Cúcuta', 'DC Cucuta', 37597, 40000],
      [null, null, 'Apartadó', 'DC Apartado', 10360, 8327.56], [null, null, 'Cúcuta', 'otra', 1, 2], [null, null, 'Sin dato', 'x', 5, null]],
    'TD Cap': [['nada']],
  });
  const l = await leerFormatoCarga(archivo, 'Capacidades País.xlsx');
  assert.equal(l.formato, 'capacidades');
  assert.ok('complemento' in l);
  assert.deepEqual(l.complemento.valores, [{ clave: 'Cúcuta', valor: 40000 }, { clave: 'Apartadó', valor: 8327.56 }]);
  assert.equal(l.complemento.titulo, 'Capacidad 2026 (Hl)');
  assert.equal(l.complemento.repetidas, 1);
});

test('Inventario Fiscal, Preventa y 4. Tránsitos: lo mismo que buscaba el reporte con BUSCARV', async () => {
  const fiscal = await leerFormatoCarga(libro({
    Inventarios: [[]], Base: [[null, null, null, 'CD', 'Fecha', 'Día'], [null, null, null, 'Cartagena Ka', 46329.4, 'martes'], [null, null, null, 'Cúcuta', 46333, 'sábado'], [null, null, null, 'Cúcuta', 46300, 'x']],
    'Cronograma de Inve': [[]],
  }), 'Inventario Fiscal -Regional Norte..xlsx');
  assert.ok('complemento' in fiscal && fiscal.formato === 'inventario_fiscal');
  assert.deepEqual(fiscal.complemento.valores, [{ clave: 'Cartagena Ka', valor: 46329 }, { clave: 'Cúcuta', valor: 46333 }]);

  const preventa = await leerFormatoCarga(libro({
    Datos: [[]], SO: [[]], Tránsitos: [[]],
    'Preventa x Canal': [[], [], [], [null, 'Canal', '(Todas)'], [null, 'Fecha', 46353], [null, 'Preventa Total'], [null, 'CD'], [null, 'Turbaco', 5008.04, 3201.95], [null, 'Cúcuta', 3810.14, 3416.63],
      [null, 'Total general', 8818.18, 6618.58], [], [null, 'Canal', 'TAT'], [null, 'Fecha', 46353], [null, 'CD'], [null, 'Turbaco', 4946.48, 3140.39]],
  }), 'Preventa Regional Norte.xlsx');
  assert.ok('complemento' in preventa && preventa.formato === 'preventa_cd');
  assert.deepEqual(preventa.complemento.valores.slice(0, 2), [{ clave: 'Turbaco', valor: 3201.95 }, { clave: 'Cúcuta', valor: 3416.63 }], 'la columna D del primer bloque (todos los canales)');
  assert.equal(preventa.complemento.fechaArchivo, 46353);
  assert.equal(preventa.complemento.canal, '(Todas)');

  const transitos = await leerFormatoCarga(libro({
    Fuente: [[]], Tránsitos: [['Llave', 'Total'], ['AV209909', 3951.07], ['AV393617', 2140.24], ['AV209909', 1]], LLave: [[]],
  }), '4. Tránsitos Regional Norte..xlsx');
  assert.ok('complemento' in transitos && transitos.formato === 'transitos_llave');
  assert.deepEqual(transitos.complemento.valores, [{ clave: 'AV209909', valor: 3951.07 }, { clave: 'AV393617', valor: 2140.24 }]);
  assert.equal(transitos.complemento.titulo, 'Total');

  await assert.rejects(() => leerFormatoCarga(libro({ Hoja1: [['nada']] }), 'otro.xlsx'), /No reconozco este archivo/);
});

test('2.1. Plantas: la hoja ZEXI de las plantas (sin regional) se guarda entera', async () => {
  const cab = ['Fecha', 'Material', 'Descripción Material', 'Ce.', 'Alm.', 'Libre utiliz.', 'In control-cal', 'Bloqueado 1', 'Total General', 'UMB', 'Brr', 'Libre', 'control-cal', 'Bloqueado 2', 'Total General',
    'Factor', 'CC', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'CD', 'Regional', 'Llave In', 'Llave', 'Llave 3', 'Capacidad', 'Canal', 'Tránsitos', 'FRC'];
  const fila = (dia: string, ce: string, cd: string, piso: number) => [d(dia), 9909, 'AGUILA', ce, ce, 10, 0, 0, 10, 'UN', 1, 10, 0, 0, 10, 6, 330, piso, 0, 0, piso, cd, null, '', '', '', 0, 'KA', 0, 1];
  const l = await leerFormatoCarga(libro({ ZEXI: [cab, fila('2026-11-29', 'AG01', 'Barranquilla', 100), fila('2026-11-30', 'BU01', 'Bucaramanga', 50)] }), '2.1. Plantas H2 2026.xlsx');
  assert.equal(l.formato, 'plantas');
  assert.ok(!('complemento' in l));
  assert.deepEqual([...l.lectura.columnas.cds].sort(), ['Barranquilla', 'Bucaramanga']);
  assert.equal(l.lectura.filas, 2);
});

test('las fotos valen desde su día y cada CD queda con el valor de su último día; las plantas conservan su capacidad y la llave que no está da 0', () => {
  const foto = (tipo: ColumnasComplemento['tipo'], dia: number, valores: [string, number][]) => columnasComplemento(tipo, dia, { valores: valores.map(([clave, valor]) => ({ clave, valor })), titulo: '', repetidas: 0, fechaArchivo: null, canal: null });
  const cap1 = foto('capacidades', d('2026-11-29'), [['Cúcuta', 40000], ['Barranquilla', 1]]);
  const cap2 = foto('capacidades', d('2026-12-01'), [['cucuta', 41000]]);
  const juntas: ColumnasComplemento = { ...cap1, fecha: [...cap1.fecha, ...cap2.fecha], clave: [...cap1.clave, ...cap2.clave], valor: [...cap1.valor, ...cap2.valor] };
  assert.equal(validarColumnasComplemento('capacidades')(juntas), null);
  assert.match(validarColumnasComplemento('preventa_cd')(juntas) ?? '', /no coincide/);
  const fotos = fotosComplemento(juntas);
  assert.equal(fotoDelDia(fotos, d('2026-11-28')), null);
  assert.equal(fotoDelDia(fotos, d('2026-11-30'))?.dia, d('2026-11-29'));
  assert.equal(fotoDelDia(fotos, d('2026-12-05'))?.dia, d('2026-12-01'));

  const fila = (dia: string, cd: string, centro: string, codigo: string): FilaInventario => ({
    ...filasInventario({ tipo: 'inventario', version: 1, fecha: [d(dia)], cd: [0], cds: [cd], centro: [0], centros: [centro], material: [0], materiales: [`${codigo}|x`], canal: [0], canales: [''], categoria: [0], categorias: [''],
      empaque: [0], empaques: [''], portafolio: [0], portafolios: [''], piso: [1], calidad: [0], bloqueado: [0], transitos: [0], frc: [0], tms: [0], tmsD1: [0], so: [0], noShow: [0], soMtd: [0], noShowMtd: [0],
      unidades: [1], capacidad: [38445], safety: [null], maximo: [null], preventaRegional: [7], inventarioFiscal: [46000] })[0],
  });
  const filas = [fila('2026-11-28', 'Cúcuta', 'AV20', '9909'), fila('2026-11-30', 'Cúcuta', 'AV20', '9909'), fila('2026-12-02', 'Cúcuta', 'AV20', '2511'), fila('2026-11-30', 'Barranquilla', 'AG01', '9909')];
  aplicarComplementos(filas, { capacidades: juntas, transitos_llave: foto('transitos_llave', d('2026-11-30'), [['AV209909', 3951]]), preventa_cd: foto('preventa_cd', d('2026-11-30'), [['Cúcuta', 3416.63]]) });
  // Como el BUSCARV del Excel (solo por CD), todos los días de Cúcuta quedan con la capacidad y la preventa de su
  // último día (02/12: la foto del 01/12); Barranquilla (planta) no cambia con las fotos.
  assert.deepEqual(filas.map(f => f.capacidad), [41000, 41000, 41000, 38445]);
  assert.deepEqual(filas.map(f => f.transitosLlave), [null, 3951, 0, 0]);
  assert.deepEqual(filas.map(f => f.preventaRegional), [3416.63, 3416.63, 3416.63, 7]);
  assert.deepEqual(filas.map(f => f.inventarioFiscal), [46000, 46000, 46000, 46000], 'sin foto de Inventario Fiscal se queda lo que había');
});

test('FRC Día: el FRC de cada fila es el del forecast en los días que trae, también en las del Excel de la jefa', () => {
  const fila = (dia: string, centro: string, codigo: string, frc: number, deExcel: 0 | 1): FilaInventario => filasInventario({
    tipo: 'inventario', version: 1, fecha: [d(dia)], cd: [0], cds: ['Cúcuta'], centro: [0], centros: [centro], material: [0], materiales: [`${codigo}|x`], canal: [0], canales: [''], categoria: [0], categorias: [''],
    empaque: [0], empaques: [''], portafolio: [0], portafolios: [''], piso: [1], calidad: [0], bloqueado: [0], transitos: [0], frc: [frc], tms: [0], tmsD1: [0], so: [0], noShow: [0], soMtd: [0], noShowMtd: [0],
    unidades: [1], capacidad: [1], safety: [null], maximo: [null], deExcel: [deExcel],
  } as ColumnasInventario)[0];
  const filas = [fila('2026-12-14', 'AV20', '9909', 5, 1), fila('2026-12-14', 'AV20', '2511', 7, 1), fila('2026-12-13', 'AV20', '9909', 3, 0)];
  const frcDia: ColumnasComplemento = { tipo: 'frc_dia', version: 1, fecha: [d('2026-12-14'), d('2026-12-14')], clave: ['AV209909', 'AV209909'], valor: [8.25, 99] };
  aplicarComplementos(filas, { frc_dia: frcDia });
  assert.deepEqual(filas.map(f => f.frc), [8.25, 0, 3], 'la primera fila de la llave; la que no está da 0; el día sin forecast no cambia');
});

test('enteroComoExcel: como se ve un número sin decimales en Excel', () => {
  assert.deepEqual([49.5, 41.184, 323.136, 0.4, -2.5, 49.49999999999999, 0].map(enteroComoExcel), [50, 41, 323, 0, -3, 50, 0]);
});

test('tránsitos: el material que no está en Base Datos guarda cómo se calculó y se recalcula con su CC al registrarlo', () => {
  const filas = [
    ['MATERIAL', '', 'DESCRIPCION', '', '', '', 'No ENTREGA', 'POS', 'FECHA S.M.', 'FACTURA', '', 'DESTINO', 'ALM', '', 'Origen', 'LOTE', '', 'CANTIDAD', 'UMB', 'No PEDIDO', 'ALM', 'Destino', 'Placa'],
    ['1428', '', 'Poker Lta 330cc X 6', '', '', '', '7701901040', '010', '09.12.2026', '1', '', 'IAV20', 'BA35', '', 'AB01', 'TO', '5,760.000', '', 'UN', '4', 'AV20', 'AV40', 'P1'],
    ['22001', '', 'Barril BBC Lager 29.7L', '', '', '', '7701901041', '010', '09.12.2026', '2', '', 'IAV20', 'BA35', '', 'AB01', 'TO', '594.000', '', 'L', '5', 'AV20', 'AV40', 'P2'],
    ['22001', '', 'Barril BBC Lager 29.7L', '', '', '', '7701901042', '010', '09.12.2026', '3', '', 'IAV13', 'BA35', '', 'AB01', 'TO', '297.000', '', 'L', '6', 'AV13', 'AV40', 'P3'],
  ];
  const l = convertirListadoTransitos(filas, { materiales: { 1428: { cc: 330 } }, centros: {} });
  const m = l.conversion!.materiales!;
  assert.deepEqual(m.map(x => [x.material, x.filas, x.cc, x.deCc]), [['1428', 1, 330, 'guardado'], ['22001', 2, 29700, 'descripcion']]);
  const barril = m.find(x => x.material === '22001')!;
  assert.deepEqual(barril.llaves.map(([k, u]) => [k, u]), [['AV2022001', 19.8], ['AV1322001', 9.9]], 'en litros, ÷ 30');
  const clave = l.valores.map(x => x.clave), valor = l.valores.map(x => x.valor);
  const r = transitosConCc(clave, valor, m, material => (material === '22001' ? 29500 : material === '1428' ? 330 : null));
  assert.deepEqual([...r.cambiados], [['22001', 29500]], 'el que ya tenía ese CC no cambia');
  const hl = (k: string, valores: readonly number[]) => valores[clave.indexOf(k)];
  assert.ok(Math.abs(hl('AV2022001', r.valor) - 19.8 * 0.295) < 1e-9);
  assert.ok(Math.abs(hl('AV1322001', r.valor) - 9.9 * 0.295) < 1e-9);
  assert.equal(hl('AV201428', r.valor), hl('AV201428', valor));
});

test('Plantas como llega (Hoja1, sin títulos, «-», redondeado, espacios): se convierte al formato original y se completa', async () => {
  // Fecha, Material, Descripción, Ce., Alm., Libre, Calidad, Bloqueado 1, Total, UMB, Brr, Libre(Hl), control-cal, Bloqueado 2, Total2, Factor, CC, PT Piso, Calidad, Bloqueado, Total HL,
  // CD, Regional, Llave In, Llave, Llave 3, Capacidad, Canal, Tránsitos, FRC, TMS, TMS D+1, Safety, Stock Máx, Preventa, No Show, Producción, Categorías, SO, FRC W, Mes, Empaque, Semana
  const fila = (mat: number, ce: string, libre: number | string, bloq: number | string, factor: number | string, cc: number | string, cd: string | null, canal: string | null) =>
    [46358, mat, 'Aguila Lta 330cc X 6', ce, ce, libre, ' -   ', bloq, 5880, 'UN', 1, libre, ' -   ', bloq, 5880, factor, cc, ' -   ', ' -   ', 19, 19, cd, 'Norte', '', '', '', 98079, canal,
      ' -   ', ' -   ', ' #¡REF! ', ' -   ', 7, 479, ' -   ', ' -   ', 'SI', 'Core', ' -   ', ' -   ', ' diciembre ', ' Latas ', 49];
  const archivo = libro({ Hoja1: [
    fila(2174, 'AG01', ' -   ', 5880, 6, 330, 'Barranquilla', 'Ambos'),
    fila(2174, 'BA02', 1000, ' -   ', ' -   ', ' -   ', null, null), // sin Factor, CC, CD ni Canal: del mismo archivo y de los centros de las plantas
    fila(9999, 'AG01', 300, ' -   ', '', '', 'Barranquilla', ''), // material nuevo: de lo guardado
    [null, 'Total general', null, null, null, 7180],
  ] });
  const refs = { materiales: { 9999: { factor: 24, cc: 269, canal: 'KA' } }, centros: {} };
  const l = await leerFormatoCarga(archivo, 'planta prueba.xlsx', undefined, { referencias: async () => refs });
  assert.equal(l.formato, 'plantas', 'se reconoce por su contenido, sin el botón');
  assert.ok(l.formato === 'plantas' && l.conversion);
  const c = l.conversion!;
  assert.equal(c.conTitulos, false);
  assert.equal(c.filas, 3);
  assert.equal(c.descartadas, 1, 'la fila de total no se guarda');
  assert.deepEqual(c.completadas, { Factor: 2, CC: 2, CD: 1, Canal: 2 });
  assert.equal(c.sinFactor, 0);
  const f = filasInventario(l.lectura.columnas);
  assert.equal(f[0].bloqueado, 19.404, 'con todos sus decimales (5880 × 330 / 100000), no el 19 redondeado');
  assert.equal(f[0].piso, 0, '«-» vale 0');
  assert.deepEqual([f[1].cd, f[1].canal, f[1].piso], ['Bucaramanga', 'Ambos', 3.3]);
  assert.deepEqual([f[2].canal, f[2].zexi.factor, f[2].zexi.cc, f[2].piso], ['KA', 24, 269, 0.807]);
  assert.deepEqual([f[0].empaque, f[0].zexi.um, f[0].zexi.libre], ['Latas', 'UN', 0], 'sin espacios de más');
});

test('el archivo de Plantas como llega se reconoce por su contenido (y no un bloque del ZEXI de la Regional)', () => {
  const plantas = [46358, 2174, 'Aguila', 'AG01', 'AG01', 1, 0, 0, 1, 'UN', 1, 1, 0, 0, 1, 6, 330, 0, 0, 0, 0, 'Barranquilla', 'Norte', ...Array(20).fill(0)];
  assert.equal(sonFilasPlantas([plantas]), true);
  assert.equal(sonFilasPlantas([[...plantas, ...Array(9).fill(0), 'CO GC Barranquilla']]), false, 'con columnas después de Semana es el ZEXI (A a AZ)');
  assert.equal(sonFilasPlantas([['Fecha', 'Material', 'Ce.', 'CD', 'PT Piso', 'Semana']]), true);
  assert.equal(sonFilasPlantas([['Fecha', 'Material', 'Ce.', 'CD', 'PT Piso', 'Semana', 'Portafolio']]), false);
  assert.equal(sonFilasPlantas([['nada']]), false);
});

test('Tránsitos como llegan (hoja DATA: un viaje por fila, sin títulos, HL redondeado): se suman por llave con el HL del archivo, como viene', async () => {
  // A llave, B material, C descripción, D entrega, E fecha, F pedido, G, H Ce. origen, I alm., J, K cantidad, L UM, M transporte, N Ce. destino, O, P placa, Q factor, R cajas,
  // S CD origen, T CD destino, U viaje, V mes, W mes, X cc, Y HL por unidad, Z, AA HL (redondeado), AB categoría, AC gerencia, AD, AE llave, AF ruta, AG
  const viaje = (llave: string, mat: number, cantidad: number, destino: string, cc: number | string, hlUnidad: number | string, hl: number) =>
    [llave, mat, 'AGUILA', 6110406205, 46358, 3638461026, `I${destino}`, 'UN01', 'UN28', 'UN', cantidad, 'UN', 4306941211, destino, 4040, 'SNQ606', 13, 792, 'Itagüí', 'Caucasia', 1, 12, 'diciembre', cc, hlUnidad, 1, hl, 'Cervezas', 'Córdoba', 0, llave, `UN01${destino}`, ' #N/D ', ' Botellas '];
  const archivo = libro({ Hoja1: [
    viaje('AV409494', 9494, 10296, 'AV40', 1000, 0.01, 103),
    viaje('AV4022613', 22613, 24300, 'AV40', 330, 0.0033, 80),
    viaje('AV4022613', 22613, 40500, 'AV40', 330, 0.0033, 134),
    viaje('AV403128', 3128, 1000, 'AV40', 269, '', 3), // sin HL por unidad: de los cc
    viaje('AV405555', 5555, 1000, 'AV40', '', '', 0), // sin cc: de lo guardado
    [null, 'Total', null, null, null, null, null, null, null, null, 76096],
  ] });
  const l = await leerFormatoCarga(archivo, 'transito pruebas.xlsx', undefined, { referencias: async () => ({ materiales: { 5555: { cc: 330 } }, centros: {} }) });
  // Se reconoce por su contenido y pasa a la tabla ZLTIC (Tránsitos de cada llave), con el HL de cada viaje como viene
  // en el archivo (redondeado si llegó redondeado; con decimales si llegó con decimales).
  assert.ok('tablas' in l && l.formato === 'tablas_jefa', 'se reconoce por su contenido');
  const z = l.tablas[0];
  assert.equal(z.tipo, 'zltic');
  assert.deepEqual(z.clave.map((k, i) => [k, z.valor[i]]), [['AV409494', 103], ['AV4022613', 214], ['AV403128', 3], ['AV405555', 0]]);
  assert.equal(z.listado?.origen, 'data');
  assert.deepEqual(z.listado?.fechas, [46358]);
  assert.equal(z.listado?.filas, 5);
  assert.equal(z.listado?.descartadas, 1);
  assert.equal(z.listado?.redondeadas, 4, 'cuenta los viajes con el HL redondeado, pero no lo cambia');
  assert.deepEqual(z.listado?.completadas, { 'HL por unidad (de los cc)': 1, 'HL por unidad (de lo guardado)': 1 });
  assert.ok((z.listado?.limpiadas ?? 0) >= 10);
});

test('el listado de SAP de tránsitos (texto UTF-16 con extensión .XLS) se convierte al resumen por llave', async () => {
  const lineas = [
    '', '',
    '\tMANDANTE   :\t\tPR3\t400\t\t\t\t\t\tFECHA :\t\t\t02.12.2026',
    '\tUSUARIO    :\t\tSGUTIERC\t\t           LISTADO DE TRANSITOS INTERCOMPAÑIAS\t\t\t\t\tHORA :\t\t\t07:47:49',
    '',
    'MATERIAL\t\tDESCRIPCION\t\t\t\tNo ENTREGA\tPOS\tFECHA S.M.\tFACTURA\t\tDESTINO\tALM\t\tOrigen\tLOTE\t\tCANTIDAD\tUMB\tNo PEDIDO\tALM\tDestino\tPlaca',
    '',
    '99999\t\tNuevo 1.5LX 6\t\t\t\t8923672728\t010\t02.12.2026\t4701261546\t\tIAV12\tAG01\t\tAG28\tCV\t          60.000\t\tUN\t4306940184\tAV12\t1240\tPPK416',
    '1428\t\tPoker Lta 330cc X 6\t\t\t\t8922564919\t010\t22.11.2026\t4701260829\t\tIAV29\tAG01\t\tAG28\tAG\t      11,520.000\t\tUN\t4306920711\tAV29\t2940\tLJU240',
    '1428\t\tPoker Lta 330cc X 6\t\t\t\t8923661431\t010\t01.12.2026\t4701261534\t\tIAV29\tAG01\t\tAG28\tTO\t      25,920.000\t\tUN\t4306939999\tAV29\t2940\tLPY432',
    '',
    '31\t\tClub Col Brr 30L X 1\t\t\t\t8923672727\t070\t01.12.2026\t4701261545\t\tIAV12\tAG01\t\tAG28\tCV\t         270.000\t\tL\t4306940183\tAV12\t1240\tPPK415',
  ];
  const texto = '﻿' + lineas.join('\r\n');
  const bytes = new Uint8Array(texto.length * 2);
  for (let i = 0; i < texto.length; i++) { bytes[2 * i] = texto.charCodeAt(i) & 0xff; bytes[2 * i + 1] = texto.charCodeAt(i) >> 8; }
  const l = await leerFormatoCarga(new Blob([bytes]), 'Tran 02 Dic.XLS', undefined, { referencias: async () => ({ materiales: { 1428: { cc: 330 }, 31: { cc: 30000 } }, centros: {} }) });
  // El listado de SAP (transacción ZLTIC) es la tabla ZLTIC de la hoja Tránsitos, del día del encabezado.
  assert.ok(l.formato === 'tablas_jefa' && l.tablas.length === 1 && l.tablas[0].tipo === 'zltic');
  const t = l.tablas[0];
  assert.deepEqual(t.clave.map((k, i) => [k, Math.round(t.valor[i] * 1e6) / 1e6]), [['AV291428', 123.552], ['AV1231', 2.7], ['AV1299999', 0.9]], 'IAV29 → AV29; litros ÷ 30 × CC; el CC nuevo sale de la descripción (1.5L); de mayor a menor HL aunque el archivo traiga primero la más pequeña');
  assert.deepEqual(t.dia, [46358, 46358, 46358], 'la fecha del listado');
  assert.equal(t.listado?.origen, 'sap');
  assert.equal(t.listado?.filas, 4);
  assert.deepEqual(t.listado?.completadas, { 'CC (de la descripción)': 1 });
  assert.deepEqual(t.listado?.fechas, [46348, 46357, 46358], 'FECHA S.M. de los viajes');
  await assert.rejects(() => leerFormatoCarga(new Blob(['hola\tmundo']), 'otro.txt'), /no es un Excel/);
});

test('el listado «Tran» sin encabezado de SAP, con «FECHA S/M/» y cantidades con punto de miles («6.912»), es el ZLTIC', async () => {
  const lineas = [
    'MATERIAL\tDESCRIPCION\tNo ENTREGA\tFECHA S/M/\tFACTURA\tDESTINO\tALM\tOrigen\tLOTE\tCANTIDAD\tUMB\tNo PEDIDO\tALM\tDestino\tPlaca',
    '2222\tPony Malta Pet 330cc X 24\t8922240001\t20/11/2026\t4701260648\tIAV39\tAG01\tAG28\tAG\t6.912\tUN\t4306916134\tAV39\t3940\tQZU324',
    '2222\tPony Malta Pet 330cc X 24\t8922240002\t04/12/2026\t4701260649\tIAV39\tAG01\tAG28\tAG\t1.584\tUN\t4306916135\tAV39\t3940\tQZU325',
    '23269\tSTELLA ARTOIS BARRIL 30L X1\t6110406548\t04/12/2026\t\tIAV40\tUN01\tUN28\tCV\t1.080\tL\t4306946068\tAV40\t4040\tSNO999',
    '9508\tCoronita NR 210cc X 6\t8922641974\t23/11/2026\t8848019304\tIAV29\tBA28\tCA28\tCA\t720\tUN\t4306922871\tAV29\t2940\tNUV372',
  ];
  const texto = '﻿' + lineas.join('\r\n');
  const bytes = new Uint8Array(texto.length * 2);
  for (let i = 0; i < texto.length; i++) { bytes[2 * i] = texto.charCodeAt(i) & 0xff; bytes[2 * i + 1] = texto.charCodeAt(i) >> 8; }
  // Con cualquier botón: se reconoce por su contenido.
  const l = await leerFormatoCarga(new Blob([bytes]), 'Tran 04 Dic.XLS', undefined, { pedido: 'sap', referencias: async () => ({ materiales: { 2222: { cc: 330 }, 23269: { cc: 30000 }, 9508: { cc: 210 } }, centros: {} }) });
  assert.ok(l.formato === 'tablas_jefa' && l.tablas[0].tipo === 'zltic');
  const t = l.tablas[0];
  assert.deepEqual(t.clave.map((k, i) => [k, Math.round(t.valor[i] * 1e6) / 1e6]), [['AV392222', (6912 + 1584) * 0.0033], ['AV4023269', 1080 / 30 * 0.3], ['AV299508', 720 * 0.0021]].map(([k, v]) => [k, Math.round((v as number) * 1e6) / 1e6]), '«6.912» son 6912 unidades');
  assert.deepEqual(t.dia, [0, 0, 0], 'sin encabezado no trae el día del ZLTIC: se elige al revisar');
  assert.deepEqual(t.listado?.fechas, [46346, 46349, 46360], 'la fecha de cada viaje (FECHA S/M/)');
});

test('los tránsitos por llave que trae el reporte 3.1 en su día no se cambian por la foto', () => {
  const foto = columnasComplemento('transitos_llave', d('2026-12-02'), { valores: [{ clave: 'AV133617', valor: 1123.98 }], titulo: '', repetidas: 0, fechaArchivo: null, canal: null });
  const base = filasInventario({ tipo: 'inventario', version: 1, fecha: [d('2026-12-02'), d('2026-12-03')], cd: [0, 0], cds: ['Corozal'], centro: [0, 0], centros: ['AV13'], material: [0, 0], materiales: ['3617|Costeñita'], canal: [0, 0], canales: [''], categoria: [0, 0], categorias: [''],
    empaque: [0, 0], empaques: [''], portafolio: [0, 0], portafolios: [''], piso: [1, 1], calidad: [0, 0], bloqueado: [0, 0], transitos: [0, 0], frc: [0, 0], tms: [0, 0], tmsD1: [0, 0], so: [0, 0], noShow: [0, 0], soMtd: [0, 0], noShowMtd: [0, 0],
    unidades: [1, 1], capacidad: [1, 1], safety: [null, null], maximo: [null, null], hojaTransitos: [1253.259, null] });
  aplicarComplementos(base, { transitos_llave: foto });
  assert.deepEqual(base.map(f => f.transitosLlave), [1253.259, 1123.98]);
});

// ---------- Tablas de la jefa (ZLTIC, TMS CD, TMS Plantas, FRC Semanal) ----------

test('semanas como la hoja Semanas del 1.1 (ISO: de lunes a domingo) y el lunes de una semana sin año', () => {
  assert.equal(semanaDeDia(d('2026-11-29')), 48);
  assert.equal(semanaDeDia(d('2026-11-30')), 49);
  assert.equal(semanaDeDia(d('2026-12-03')), 49);
  assert.equal(semanaDeDia(d('2026-12-07')), 50);
  assert.equal(semanaDeDia(d('2026-01-01')), 1);
  assert.equal(semanaDeDia(d('2027-01-01')), 53, '2026 tiene 53 semanas');
  assert.equal(lunesDeSemana(49, d('2026-12-03')), d('2026-11-30'));
  assert.equal(lunesDeSemana(1, d('2026-12-30')), d('2027-01-04'), 'la semana 1 subida a fin de año es la del año siguiente');
  assert.equal(lunesDeSemana(52, d('2027-01-05')), d('2026-12-21'));
});

test('la hoja Tránsitos copiada (o una plantilla con sus títulos): se reconocen ZLTIC, TMS CD, FRC Semanal y TMS Plantas', async () => {
  const dia = d('2026-12-03');
  const archivo = libro({
    Hoja1: [
      ['ZLTIC', null, null, null, null, 'TMS CD', null, null, null, null, 'FRC Semanal', null, null, null, 'TMS Plantas'],
      [],
      ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl', null, 'Llave 2', 'Fecha', 'Llave TMS', 'Hl', null, 'Semana', 'Llave 3', ' Forecast Semanal', null, 'Llave 2', 'Fecha', 'Llave TMS Plantas', 'Hl'],
      [`AV209909${dia}`, dia, 'AV209909', 2754.297, null, `AV202511${dia}`, dia, 'AV202511', 142.56, null, 49, 'AV20990949', 36.312, null, `AG0116210${dia}`, dia, 'AG0116210', 190.08],
      [`AV209909${dia}`, dia, 'AV209909', 1, null, null, '03/12/2026', 'AV207777', '-', null, 48, 'AV20990948', 30, null, null, null, null, null],
      ['Total', null, 'Total general', 2755.297],
    ],
  });
  const l = await leerFormatoCarga(archivo, 'tablas.xlsx', undefined, { hoy: dia });
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato !== 'tablas_jefa') return;
  const por = Object.fromEntries(l.tablas.map(t => [t.tipo, t])) as Record<string, LecturaTablaJefa>;
  assert.deepEqual(Object.keys(por).sort(), ['frc_semanal', 'tms_cd', 'tms_plantas', 'zltic']);
  assert.deepEqual([por.zltic.dia, por.zltic.clave, por.zltic.valor], [[dia], ['AV209909'], [2754.297]]);
  assert.equal(por.zltic.repetidas, 1, 'como el BUSCARV, de cada llave y día vale la primera');
  assert.equal(por.zltic.descartadas, 1, 'la fila de total no tiene fecha');
  assert.deepEqual([por.tms_cd.clave, por.tms_cd.valor, por.tms_cd.enCero], [['AV202511', 'AV207777'], [142.56, 0], 1], 'la fecha en texto sirve; el «-» cuenta 0');
  assert.deepEqual(por.frc_semanal.dia, [d('2026-11-30'), d('2026-11-23')], 'cada semana se guarda con su lunes');
  assert.deepEqual(por.frc_semanal.clave, ['AV20990949', 'AV20990948']);
  assert.deepEqual([por.tms_plantas.clave, por.tms_plantas.valor], [['AG0116210'], [190.08]]);
  assert.ok(l.tablas.every(t => t.conTitulos));
  const c = columnasTablaJefa(por.frc_semanal, new Set([d('2026-11-30')]));
  assert.deepEqual([c.tipo, c.fecha, c.clave, c.valor], ['frc_semanal', [d('2026-11-30')], ['AV20990949'], [36.312]]);
  assert.equal(validarColumnasComplemento('frc_semanal')(c), null);
});

test('una tabla de la jefa sin títulos se reconoce por el contenido solo con su botón', async () => {
  const dia = d('2026-12-03');
  const archivo = () => libro({ Hoja1: [[dia, 'AV113128', 160.38], [dia, 'AV102512', 178.2]] });
  const l = await leerFormatoCarga(archivo(), 'tms.xlsx', undefined, { pedido: 'tms_cd' });
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato === 'tablas_jefa') assert.deepEqual([l.tablas[0].tipo, l.tablas[0].clave, l.tablas[0].conTitulos], ['tms_cd', ['AV113128', 'AV102512'], false]);
  await assert.rejects(leerFormatoCarga(archivo(), 'tms.xlsx'), /No reconozco/);
});

test('las tablas de la jefa se guardan con más filas que las fotos (una por producto y CD de cada día)', () => {
  const n = 60_000;
  const c = (tipo: ColumnasComplemento['tipo']): ColumnasComplemento => ({ tipo, version: 1, fecha: new Array(n).fill(d('2026-12-03')), clave: new Array(n).fill('AV209909'), valor: new Array(n).fill(1) });
  assert.equal(validarColumnasComplemento('tms_cd')(c('tms_cd')), null);
  assert.match(validarColumnasComplemento('capacidades')(c('capacidades')) ?? '', /no son válidas/);
});

test('ZLTIC, TMS CD y FRC Semanal se ponen en la hoja ZEXI con sus fórmulas, solo en los días que traen', () => {
  const D = d('2026-12-03'), D1 = d('2026-12-04'), otraSemana = d('2026-12-07');
  // Filas en el orden de la hoja ZEXI: [día, material, almacén].
  const lista: [number, string, string][] = [[D, '9909', 'AV28'], [D, '2511', 'AV01'], [D, '2511', 'AV03'], [D, '7777', 'AV01'], [D1, '9909', 'AV01'], [otraSemana, '9909', 'AV01'], [D, '9909', '']];
  const n = lista.length, cero = () => new Array(n).fill(0), nulos = () => new Array(n).fill(null);
  const materiales = [...new Set(lista.map(x => x[1]))], alms = [...new Set(lista.map(x => x[2]))];
  const columnas = {
    tipo: 'inventario', version: 1, fecha: lista.map(x => x[0]), cd: cero(), cds: ['Cúcuta'], centro: cero(), centros: ['AV20'],
    material: lista.map(x => materiales.indexOf(x[1])), materiales: materiales.map(m => `${m}|x`), canal: cero(), canales: [''], categoria: cero(), categorias: [''],
    empaque: cero(), empaques: [''], portafolio: cero(), portafolios: [''], piso: cero(), calidad: cero(), bloqueado: cero(),
    transitos: new Array(n).fill(5), frc: cero(), tms: new Array(n).fill(6), tmsD1: cero(), so: cero(), noShow: cero(), soMtd: cero(), noShowMtd: cero(),
    unidades: cero(), capacidad: cero(), safety: nulos(), maximo: nulos(), alm: lista.map(x => alms.indexOf(x[2])), alms, frcW: new Array(n).fill(7),
  } as unknown as ColumnasInventario;
  const filas = filasInventario(columnas);
  const tabla = (tipo: ColumnasComplemento['tipo'], dia: number, valores: [string, number][]): ColumnasComplemento => ({ tipo, version: 1, fecha: valores.map(() => dia), clave: valores.map(x => x[0]), valor: valores.map(x => x[1]) });
  aplicarComplementos(filas, {
    zltic: tabla('zltic', D, [['AV209909', 100], ['av202511', 200]]),
    tms_cd: tabla('tms_cd', D, [['AV209909', 10], ['AV202511', 20], ['AV207777', 30]]),
    frc_semanal: tabla('frc_semanal', d('2026-11-30'), [['AV20990949', 1000], ['AV20251149', 2000]]),
  });
  assert.deepEqual(filas.map(f => f.transitos), [100, 200, 0, 0, 5, 5, 5], 'Tránsitos solo en almacenes 01 y 28; la llave que no está da 0; los otros días no cambian');
  assert.deepEqual(filas.map(f => f.tms), [10, 0, 20, 30, 6, 6, 6], 'TMS si la fila de abajo es de un almacén 01 (como la fórmula del Excel), aunque sea del día siguiente');
  assert.deepEqual(filas.map(f => f.zexi.frcW), [1000, 2000, 2000, 0, 1000, 7, 7], 'FRC W en toda la semana 49; la semana 50 y la fila sin almacén no cambian');
});

test('las filas que vienen del Excel de la jefa (3.1 o 1.1) se quedan con sus Tránsitos, TMS y FRC aunque se suba otro ZLTIC, TMS o FRC', () => {
  const D = d('2026-12-09');
  // Dos filas del 3.1 y una del ZEXI de SAP, el mismo día y la misma llave.
  const columnas = {
    tipo: 'inventario', version: 1, fecha: [D, D, D], cd: [0, 0, 0], cds: ['La Arenosa'], centro: [0, 0, 0], centros: ['AV16'],
    material: [0, 0, 0], materiales: ['3128|Aguila RN 330cc X 30'], canal: [0, 0, 0], canales: [''], categoria: [0, 0, 0], categorias: [''],
    empaque: [0, 0, 0], empaques: [''], portafolio: [0, 0, 0], portafolios: [''], piso: [1, 1, 1], calidad: [0, 0, 0], bloqueado: [0, 0, 0],
    transitos: [0, 0, 0], frc: [437, 437, 437], tms: [143, 0, 0], tmsD1: [0, 0, 0], so: [0, 0, 0], noShow: [0, 0, 0], soMtd: [0, 0, 0], noShowMtd: [0, 0, 0],
    unidades: [1, 1, 1], capacidad: [1, 1, 1], safety: [null, null, null], maximo: [null, null, null], alm: [0, 1, 0], alms: ['AV01', 'AV03'], frcW: [3059, 3059, 3059],
    deExcel: [1, 1, null],
  } as unknown as ColumnasInventario;
  const filas = filasInventario(columnas);
  const tabla = (tipo: ColumnasComplemento['tipo'], dia: number, valores: [string, number][]): ColumnasComplemento => ({ tipo, version: 1, fecha: valores.map(() => dia), clave: valores.map(x => x[0]), valor: valores.map(x => x[1]) });
  aplicarComplementos(filas, {
    zltic: tabla('zltic', D, [['AV163128', 98]]),
    tms_cd: tabla('tms_cd', D, [['AV163128', 200]]),
    frc_semanal: tabla('frc_semanal', d('2026-12-07'), [['AV16312850', 4000]]),
  });
  assert.deepEqual(filas.map(f => f.deExcel), [true, true, false]);
  assert.deepEqual(filas.map(f => f.transitos), [0, 0, 98], 'el ZLTIC subido solo cambia la fila del ZEXI de SAP');
  assert.deepEqual(filas.map(f => f.tms), [143, 0, 0], 'el TMS de las filas del Excel no cambia');
  assert.deepEqual(filas.map(f => f.zexi.frcW), [3059, 3059, 4000], 'el FRC W de las filas del Excel no cambia');
});

test('la marca de las filas del Excel se guarda, se valida y se conserva al elegir días', () => {
  const D = d('2026-12-07'), D2 = d('2026-12-09');
  const columnas = {
    tipo: 'inventario', version: 1, fecha: [D, D2], cd: [0, 0], cds: ['Corozal'], centro: [0, 0], centros: ['AV13'], material: [0, 0], materiales: ['3617|a'],
    canal: [0, 0], canales: [''], categoria: [0, 0], categorias: [''], empaque: [0, 0], empaques: [''], portafolio: [0, 0], portafolios: [''], piso: [1, 1], calidad: [0, 0], bloqueado: [0, 0],
    transitos: [0, 0], frc: [0, 0], tms: [0, 0], tmsD1: [0, 0], so: [0, 0], noShow: [0, 0], soMtd: [0, 0], noShowMtd: [0, 0], unidades: [1, 1], capacidad: [1, 1],
    safety: [null, null], maximo: [null, null], deExcel: [1, null],
  } as unknown as ColumnasInventario;
  assert.equal(validarColumnasInventario(columnas), null);
  assert.deepEqual(inventarioDeDias(columnas, new Set([D2])).deExcel, [null]);
  assert.ok(ESQUEMA_INVENTARIO.filas.includes('deExcel'), 'sin la marca en el esquema, el servidor no podría juntar las cargas');
  assert.match(validarColumnasInventario({ ...columnas, deExcel: [1] }) ?? '', /deExcel/);
});

test('Llave TSO toma los tránsitos del ZLTIC del día, salvo que la fila traiga los del 3.1 o ese día se haya subido el 4. Tránsitos', () => {
  const D = d('2026-12-03'), D2 = d('2026-12-04');
  const base = filasInventario({ tipo: 'inventario', version: 1, fecha: [D, D, D2], cd: [0, 0, 0], cds: ['Corozal'], centro: [0, 0, 0], centros: ['AV13'], material: [0, 1, 0], materiales: ['3617|a', '2511|b'],
    canal: [0, 0, 0], canales: [''], categoria: [0, 0, 0], categorias: [''], empaque: [0, 0, 0], empaques: [''], portafolio: [0, 0, 0], portafolios: [''], piso: [1, 1, 1], calidad: [0, 0, 0], bloqueado: [0, 0, 0],
    transitos: [0, 0, 0], frc: [0, 0, 0], tms: [0, 0, 0], tmsD1: [0, 0, 0], so: [0, 0, 0], noShow: [0, 0, 0], soMtd: [0, 0, 0], noShowMtd: [0, 0, 0], unidades: [1, 1, 1], capacidad: [1, 1, 1],
    safety: [null, null, null], maximo: [null, null, null], hojaTransitos: [null, 99, null], alm: [0, 0, 0], alms: ['AV01'] } as unknown as ColumnasInventario);
  const juntas: ColumnasComplemento = { tipo: 'zltic', version: 1, fecha: [D, D2], clave: ['AV133617', 'AV133617'], valor: [160, 200] };
  const archivo4 = columnasComplemento('transitos_llave', D2, { valores: [{ clave: 'AV133617', valor: 200.38 }], titulo: '', repetidas: 0, fechaArchivo: null, canal: null });
  aplicarComplementos(base, { zltic: juntas, transitos_llave: archivo4 });
  assert.deepEqual(base.map(f => f.transitosLlave), [160, 99, 200.38], 'ZLTIC el 03/12; la del 3.1 se queda; el 04/12 manda el 4. Tránsitos (con decimales)');
});

// ---------- Plan TMS del correo (TMS CD y TMS Plantas) ----------

/** Un libro .xlsb de prueba (así llega el plan TMS por correo). */
function libroXlsb(hojas: Record<string, Celda[][]>): Blob {
  const l = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  return new Blob([XLSX.write(l, { type: 'buffer', bookType: 'xlsb', compression: true })]);
}
/** Títulos de la hoja Data TMS del plan, en sus columnas (F, H, AD, AE, AN, BB, BD, BF, BG, BI). */
const TITULOS_TMS: Record<number, string> = {
  0: 'Shipment ID', 1: 'Load ID', 5: 'Shipment Origin Location ID', 7: 'Shipment Destination Location ID', 29: 'SKU', 30: 'SKU', 39: 'Fecha', 53: 'LLAVE', 55: 'HL', 57: 'TIPO', 58: 'llave', 60: 'Region',
};
const filaTms = (o: Record<number, Celda>) => Array.from({ length: 66 }, (_, i) => o[i] ?? null);
/** Un renglón del plan: origen, destino, SKU, fecha, HL, TIPO y Region (con LLAVE y llave del plan, que no se usan). */
const viaje = (origen: string, destino: string, sku: number | null, fecha: number, hl: Celda, tipo: string, region: string) =>
  filaTms({ 0: `FG${origen}${destino}`, 1: 20732466, 5: origen, 7: destino, 29: sku, 30: 'descripción', 39: fecha, 53: '14594744FG', 55: hl, 57: tipo, 58: `496071${origen}${destino}${tipo}`, 60: region });
const D9 = d('2026-12-09');
const DATA_TMS: Celda[][] = [
  filaTms(TITULOS_TMS),
  viaje('BA26', 'AV10', 3617, D9, 36, 'PT', 'Norte'),
  viaje('BA26', 'AV10', 3617, D9, 10.5, 'PT', 'Norte'),
  viaje('BA26', 'AV17', 3128, D9, 22, 'PT', 'Sur'),
  viaje('AV17', 'BA26', 3500162, D9 + 1, null, 'EVSE', 'Centro'),
  viaje('AG01', 'AV11', 2512, D9 + 1, 5, 'PT', 'Norte'),
  viaje('BA28', 'ZZ99', 9508, D9, 7, 'PT', 'Norte'),
  viaje('BA28', 'AV10', 9508, D9, '-', 'PT', 'Norte'),
  viaje('BA28', 'AV10', null, D9, 4, 'PT', 'Norte'),
  viaje('BA02', 'AV98', 1111, D9, 3, 'PT', '#N/A'),
];
const REFERENCIAS_TMS: ReferenciasPlantas = { materiales: {}, centros: {}, regionales: { AV10: 'Norte', AV11: 'Norte', AV17: 'Sur', BA26: 'Centro' } };

test('plan TMS del correo (.xlsb): TMS CD = HL por destino + SKU (PT, Regional Norte) y TMS Plantas = HL por origen + SKU (PT), con la fecha del plan', async () => {
  const l = await leerFormatoCarga(libroXlsb({ 'Data TMS': DATA_TMS, BASE: [['x']], Dash: [['x']] }), 'TMS Shipment Plan T1 09 de Diciembre.xlsb', undefined, { referencias: async () => REFERENCIAS_TMS });
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato !== 'tablas_jefa') return;
  const [cd, plantas] = l.tablas;
  assert.deepEqual([cd.tipo, plantas.tipo], ['tms_cd', 'tms_plantas']);
  assert.deepEqual(cd.clave, ['AV103617', 'AV109508', 'AV112512', 'ZZ999508'], 'llave = destino & SKU; AV17 es Sur y AV98 no tiene regional');
  assert.deepEqual(cd.valor, [46.5, 0, 5, 7], 'se suman los HL de la llave; el «-» cuenta 0');
  assert.deepEqual(plantas.clave, ['AG012512', 'BA021111', 'BA263128', 'BA263617', 'BA289508'], 'llave = origen & SKU, de todas las regionales');
  assert.deepEqual(plantas.valor, [5, 3, 22, 46.5, 7]);
  assert.ok([...cd.dia, ...plantas.dia].every(x => x === D9), 'todas con la fecha de la primera fila, también la del día siguiente');
  assert.deepEqual(cd.plan, { filas: 8, pt: 7, ptNorte: 5, fechaPlan: D9, otraFecha: 1, sinRegional: ['AV98'], regionalDelPlan: ['ZZ99'], baseDatos: true });
  assert.deepEqual([cd.enCero, cd.descartadas, cd.conTitulos], [1, 1, true], 'un HL con texto y una fila sin SKU');
});

test('plan TMS que empieza con un envase vacío (EVSE) de otro día: la fecha del plan es la de su primera fila PT', async () => {
  // Así llegó el plan del 17/12/2026: la primera fila era un EVSE del 19/12 y todos los PT, del 17/12.
  const conEvse = [DATA_TMS[0], viaje('AG01', 'BA26', 3500162, D9 + 2, null, 'EVSE', 'Centro'), ...DATA_TMS.slice(1)];
  const l = await leerFormatoCarga(libroXlsb({ 'Data TMS': conEvse }), 'TMS Shipment Plan T1 09 de Diciembre.xlsb', undefined, { referencias: async () => REFERENCIAS_TMS });
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato !== 'tablas_jefa') return;
  assert.ok(l.tablas.every(t => t.plan?.fechaPlan === D9 && t.dia.every(x => x === D9)));
});

test('plan TMS guardado como .xlsx y sin Base Datos: la regional sale de la columna Region del plan', async () => {
  const l = await leerFormatoCarga(libro({ 'Data TMS': DATA_TMS, BASE: [['x']] }), 'TMS Shipment Plan T1 09 de Diciembre.xlsx');
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato !== 'tablas_jefa') return;
  const cd = l.tablas.find(t => t.tipo === 'tms_cd')!;
  assert.deepEqual(cd.clave, ['AV103617', 'AV109508', 'AV112512', 'ZZ999508']);
  assert.deepEqual([cd.plan?.baseDatos, cd.plan?.regionalDelPlan, cd.plan?.sinRegional], [false, [], ['AV98']]);
});

test('el acumulado TMS H2 2026, un .xlsb sin Data TMS o un Data TMS de muchos días no se toman como el plan del día', async () => {
  await assert.rejects(leerFormatoCarga(libroXlsb({ 'Data TMS': DATA_TMS, BASE: [['x']], Llave: [['x']], Consolidado: [['x']], VTTP: [['x']] }), 'TMS H2 2026.xlsb'), /acumulado del TMS/);
  await assert.rejects(leerFormatoCarga(libro({ 'Data TMS': DATA_TMS, Llave: [['x']], 'Plan Diario': [['x']] }), 'TMS H2 2026.xlsx'), /acumulado del TMS/);
  // Un .xlsb sin Data TMS ya no se rechaza por ser .xlsb: se convierte y se lee (esta Hoja1 no es ningún formato).
  await assert.rejects(leerFormatoCarga(libroXlsb({ Hoja1: [['x']] }), 'otro.xlsb'), /^Error: No reconozco este archivo/);
  const muchos = [filaTms(TITULOS_TMS), ...Array.from({ length: 12 }, (_, i) => viaje('BA26', 'AV10', 3617, D9 - i, 1, 'PT', 'Norte'))];
  await assert.rejects(leerFormatoCarga(libro({ 'Data TMS': muchos }), 'otro.xlsx'), /muchos días/);
  const sinHl = DATA_TMS.map((f, i) => (i === 0 ? f.map((t, k) => (k === 55 ? 'Hectolitros' : t)) : f));
  await assert.rejects(leerFormatoCarga(libro({ 'Data TMS': sinHl }), 'plan.xlsx'), /«HL» \(columna BD\)/);
});

/** El mismo libro guardado en otro formato de Excel (biff8 = .xls de Excel 97-2003). */
function libroComo(hojas: Record<string, Celda[][]>, bookType: 'xlsx' | 'xlsm' | 'xlsb' | 'biff8'): Blob {
  const l = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  return new Blob([XLSX.write(l, { type: 'buffer', bookType, compression: true })]);
}

test('las tablas, Base Datos y el VTTP se leen igual de un .xlsx, .xlsm, .xls (Excel 97-2003) o .xlsb', async () => {
  const casos: [string, Record<string, Celda[][]>][] = [
    ['Tránsito', { ZLTIC: [['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl'], ['AV10758446368', 46368, 'AV107584', 2624.364], ['AV11251246368', 46368, 'AV112512', 12.5]] }],
    ['Base Datos', { Fuente: [['Material', 'Factor'], [7584, 0.0081]], CDs: [['Ce.', 'Regional'], ['AV10', 'Norte']], Semanas: [['Fecha', 'Semana'], [46368, 50]] }],
    ['VTTP', { Hoja1: [['Entrega', 'Sec.', 'Transporte'], ['2810323758', '0002', '16003231']] }],
  ];
  for (const [nombre, hojas] of casos) {
    const xlsx = await leerFormatoCarga(libroComo(hojas, 'xlsx'), `${nombre}.xlsx`);
    for (const [bookType, ext] of [['xlsm', 'xlsm'], ['biff8', 'xls'], ['xlsb', 'xlsb']] as const) {
      assert.deepEqual(await leerFormatoCarga(libroComo(hojas, bookType), `${nombre}.${ext}`), xlsx, `${nombre} en .${ext}`);
    }
  }
});

test('un .xlsb muy grande para convertirlo, o un Excel que no se puede abrir, se explica en español', async () => {
  // Un .xlsb cuyo directorio dice que sus hojas pesan 25 MB sin comprimir: se rechaza antes de abrirlo con SheetJS.
  const b = new Uint8Array(await libroComo({ ZLTIC: [['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl']] }, 'xlsb').arrayBuffer());
  const v = new DataView(b.buffer);
  for (let i = 0; i + 46 <= b.length; i++) {
    if (v.getUint32(i, true) !== 0x02014b50) continue;
    if (/^xl\/worksheets\/[^/]+\.bin$/.test(new TextDecoder().decode(b.subarray(i + 46, i + 46 + v.getUint16(i + 28, true))))) v.setUint32(i + 24, 25e6, true);
  }
  await assert.rejects(leerFormatoCarga(new Blob([b]), 'grande.xlsb'), /Este Excel \.xlsb es muy grande para abrirlo en el navegador \(25 MB de datos\)\. Ábrelo en Excel, guárdalo como «Libro de Excel \(\.xlsx\)»/);
  // Un archivo OLE2 que SheetJS no abre (así llega un Excel con contraseña): el aviso en español, no el de SheetJS.
  const cifrado = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(cifrado, '/EncryptionInfo', new Uint8Array(600).fill(1));
  XLSX.CFB.utils.cfb_add(cifrado, '/EncryptedPackage', new Uint8Array(4200).fill(2));
  await assert.rejects(leerFormatoCarga(new Blob([XLSX.CFB.write(cifrado, { type: 'buffer' })]), 'con clave.xlsx'), /^Error: No se pudo abrir este Excel \(¿tiene contraseña o está dañado\?\)/);
});

// ---------- Hoja Tránsitos del 1.1: bloques renombrados y fechas volteadas ----------

test('fechas volteadas al pegar (08/12 quedó como 12/08): se corrigen solo si así quedan junto a las anteriores', () => {
  assert.equal(diaVolteado(d('2026-08-12')), d('2026-12-08'));
  assert.equal(diaVolteado(d('2026-12-13')), null, 'con día 13 o más Excel no la voltea');
  assert.equal(diaVolteado(d('2026-05-05')), null);
  const c = correctorFechas(d('2026-12-09'));
  const leidas = ['2026-12-06', '2026-12-07', '2026-08-12', '2026-09-12', '2026-11-03', '2026-12-20'].map(x => c.dia(d(x)));
  assert.deepEqual(leidas, ['2026-12-06', '2026-12-07', '2026-12-08', '2026-12-09', '2026-11-03', '2026-12-20'].map(d), 'el 03/11 volteado (11/03) no queda cerca: se deja; el 20/12 no se puede voltear');
  assert.equal(c.corregidas, 2);
  const año = correctorFechas(d('2027-01-05'));
  assert.deepEqual(['2026-12-30', '2026-12-31', '2027-05-01'].map(x => año.dia(d(x))), ['2026-12-30', '2026-12-31', '2027-01-05'].map(d), 'también hacia adelante: 05/01/2027 quedó como 1 de mayo (en el futuro)');
  // Una tabla que se retoma tras una pausa (como TMS D+1): el día retomado no está en el futuro y no se voltea.
  const pausa = correctorFechas(d('2026-12-12'));
  assert.deepEqual(['2026-11-14', '2026-11-19', '2026-12-11', '2026-12-12'].map(x => pausa.dia(d(x))), ['2026-11-14', '2026-11-19', '2026-12-11', '2026-12-12'].map(d));
  const otra = correctorFechas(d('2026-11-10'));
  assert.deepEqual(['2026-10-11', '2026-11-10'].map(x => otra.dia(d(x))), ['2026-10-11', '2026-11-10'].map(d));
  assert.equal(pausa.corregidas + otra.corregidas, 0);
});

test('bloques de la hoja Tránsitos: «TMS DRY» es TMS CD (por su columna Llave TMS) y las fechas volteadas o en texto se corrigen', () => {
  const a = armadorTablasTransitos(undefined, d('2026-12-09'));
  const fila = (cd: Celda[], plantas: Celda[]) => [null, null, null, null, null, ...cd, null, ...plantas];
  a.agregar(1, ['ZLTIC', null, null, null, null, 'TMS DRY', null, null, null, null, 'TMS Plantas']);
  a.agregar(3, ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl', null, 'Llave 2', 'Fecha', 'Llave TMS', 'Hl', null, 'Llave 2', 'Fecha', 'Llave TMS Plantas', 'Hl']);
  const dias = [46362, 46363, 46246, 46277];
  dias.forEach((x, i) => a.agregar(4 + i, fila([`AV103617${x}`, x, 'AV103617', 10 + i], [`AG013617${x}`, i === 3 ? '09/12/2026' : x, 'AG013617', 100 + i])));
  const l = a.terminar()!;
  assert.deepEqual(l.tablas.map(t => [t.nombre, t.desde, t.hasta, t.corregidas]), [['TMS CD', 46362, 46365, 2], ['TMS Plantas', 46362, 46365, 1]]);
  const tablas = tablasTransitos(l.columnas);
  assert.deepEqual(tablas.find(t => t.nombre === 'TMS CD')!.filas.map(f => [f.fecha, f.valores[1]]), [[46362, 46362], [46363, 46363], [46364, 46364], [46365, 46365]], 'la celda de la fecha también queda corregida');
  assert.deepEqual(tablas.find(t => t.nombre === 'TMS Plantas')!.filas.map(f => f.fecha), [46362, 46363, 46364, 46365], 'la fecha en texto dd/mm/aaaa también sirve');
  // Lo guardado antes con el título «TMS DRY» se ve y se busca como TMS CD.
  const viejo = { ...l.columnas, bloques: l.columnas.bloques.map(b => b.replace('"TMS CD"', '"TMS DRY"')) };
  assert.ok(tablasTransitos(viejo).some(t => t.nombre === 'TMS CD'));
});

test('una tabla de la jefa con fechas volteadas al pegarla: se corrigen y se cuentan', async () => {
  const archivo = libro({ Hoja1: [['Llave 2', 'Fecha', 'Llave TMS', 'Hl'], [null, 46362, 'AV103617', 1], [null, 46363, 'AV103617', 2], [null, 46246, 'AV103617', 3]] });
  const l = await leerFormatoCarga(archivo, 'tms.xlsx', undefined, { hoy: 46365 });
  assert.equal(l.formato, 'tablas_jefa');
  if (l.formato !== 'tablas_jefa') return;
  assert.deepEqual([l.tablas[0].dia, l.tablas[0].corregidas], [[46362, 46363, 46364], 1]);
});

test('TMS D+1 de las filas armadas con SAP: solo los sábados, el TMS CD del plan del domingo, en todas las filas de la llave', () => {
  const sab = d('2026-12-12'), dom = d('2026-12-13'), lun = d('2026-12-14'), vie = d('2026-12-11');
  // Sábado: dos filas de SAP (marca 0) y una vieja (sin marca); viernes, una del Excel de la jefa (marca 1); lunes, una de SAP.
  const lista: [number, string, string, number | null][] = [[sab, '9909', 'AV01', 0], [sab, '9909', 'AV28', 0], [sab, '2511', 'AV01', null], [vie, '9909', 'AV01', 1], [lun, '9909', 'AV01', 0]];
  const n = lista.length, cero = () => new Array(n).fill(0), nulos = () => new Array(n).fill(null);
  const materiales = [...new Set(lista.map(x => x[1]))], alms = [...new Set(lista.map(x => x[2]))];
  const columnas = {
    tipo: 'inventario', version: 1, fecha: lista.map(x => x[0]), cd: cero(), cds: ['Cúcuta'], centro: cero(), centros: ['AV20'],
    material: lista.map(x => materiales.indexOf(x[1])), materiales: materiales.map(m => `${m}|x`), canal: cero(), canales: [''], categoria: cero(), categorias: [''],
    empaque: cero(), empaques: [''], portafolio: cero(), portafolios: [''], piso: cero(), calidad: cero(), bloqueado: cero(),
    transitos: cero(), frc: cero(), tms: cero(), tmsD1: new Array(n).fill(4), so: cero(), noShow: cero(), soMtd: cero(), noShowMtd: cero(),
    unidades: cero(), capacidad: cero(), safety: nulos(), maximo: nulos(), alm: lista.map(x => alms.indexOf(x[2])), alms, deExcel: lista.map(x => x[3]),
  } as unknown as ColumnasInventario;
  const filas = filasInventario(columnas);
  const plan = (dia: number, valores: [string, number][]): ColumnasComplemento => ({ tipo: 'tms_cd', version: 1, fecha: valores.map(() => dia), clave: valores.map(x => x[0]), valor: valores.map(x => x[1]) });
  // Solo el plan del lunes (sin el del domingo): el sábado queda como estaba; el lunes, sin plan del martes, también.
  aplicarComplementos(filas, { tms_cd: plan(lun, [['AV209909', 55.5]]) });
  assert.deepEqual(filas.map(f => f.tmsD1), [4, 4, 4, 4, 4], 'sin el plan del domingo no se llena con el del lunes');
  // Con el plan del domingo: el sábado lo toma en las dos filas de SAP de la llave; la vieja y la del Excel no cambian.
  const filas2 = filasInventario(columnas);
  aplicarComplementos(filas2, { tms_cd: { ...plan(dom, [['AV209909', 12.5]]), fecha: [dom, lun], clave: ['AV209909', 'AV209909'], valor: [12.5, 55.5] } });
  assert.deepEqual(filas2.map(f => f.tmsD1), [12.5, 12.5, 4, 4, 4], 'el sábado, el plan del domingo; de lunes a viernes no se llena con el plan del día siguiente');
});

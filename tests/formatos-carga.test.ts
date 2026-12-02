import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { aplicarComplementos, columnasComplemento, fotoDelDia, fotosComplemento, identificarFormato, validarColumnasComplemento } from '../src/shared/formatos-carga.ts';
import type { ColumnasComplemento } from '../src/shared/formatos-carga.ts';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { sonFilasPlantas } from '../src/shared/formato-plantas.ts';
import { filasInventario } from '../src/shared/inventario.ts';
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

test('las fotos valen desde su día; las plantas conservan su capacidad y la llave que no está da 0', () => {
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
  assert.deepEqual(filas.map(f => f.capacidad), [38445, 40000, 41000, 38445], 'antes de la primera foto queda la del ZEXI; Barranquilla (planta) no cambia');
  assert.deepEqual(filas.map(f => f.transitosLlave), [null, 3951, 0, 0]);
  assert.deepEqual(filas.map(f => f.preventaRegional), [7, 3416.63, 3416.63, 7]);
  assert.deepEqual(filas.map(f => f.inventarioFiscal), [46000, 46000, 46000, 46000], 'sin foto de Inventario Fiscal se queda lo que había');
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

test('Tránsitos como llegan (hoja DATA: un viaje por fila, sin títulos, HL redondeado): se suman por llave con decimales', async () => {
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
  assert.ok('complemento' in l && l.formato === 'transitos_llave', 'se reconoce por su contenido');
  const c = l.complemento;
  assert.deepEqual(c.valores.map(x => [x.clave, Math.round(x.valor * 1e6) / 1e6]), [['AV409494', 102.96], ['AV4022613', 213.84], ['AV403128', 2.69], ['AV405555', 3.3]]);
  assert.equal(c.fechaArchivo, 46358);
  assert.equal(c.conversion?.filas, 5);
  assert.equal(c.conversion?.descartadas, 1);
  assert.equal(c.conversion?.redondeadas, 4);
  assert.deepEqual(c.conversion?.completadas, { 'HL por unidad (de los cc)': 1, 'HL por unidad (de lo guardado)': 1 });
  assert.ok((c.conversion?.limpiadas ?? 0) >= 10);
});

test('el listado de SAP de tránsitos (texto UTF-16 con extensión .XLS) se convierte al resumen por llave', async () => {
  const lineas = [
    '', '',
    '\tMANDANTE   :\t\tPR3\t400\t\t\t\t\t\tFECHA :\t\t\t02.12.2026',
    '\tUSUARIO    :\t\tSGUTIERC\t\t           LISTADO DE TRANSITOS INTERCOMPAÑIAS\t\t\t\t\tHORA :\t\t\t07:47:49',
    '',
    'MATERIAL\t\tDESCRIPCION\t\t\t\tNo ENTREGA\tPOS\tFECHA S.M.\tFACTURA\t\tDESTINO\tALM\t\tOrigen\tLOTE\t\tCANTIDAD\tUMB\tNo PEDIDO\tALM\tDestino\tPlaca',
    '',
    '1428\t\tPoker Lta 330cc X 6\t\t\t\t8922564919\t010\t22.11.2026\t4701260829\t\tIAV29\tAG01\t\tAG28\tAG\t      11,520.000\t\tUN\t4306920711\tAV29\t2940\tLJU240',
    '1428\t\tPoker Lta 330cc X 6\t\t\t\t8923661431\t010\t01.12.2026\t4701261534\t\tIAV29\tAG01\t\tAG28\tTO\t      25,920.000\t\tUN\t4306939999\tAV29\t2940\tLPY432',
    '',
    '31\t\tClub Col Brr 30L X 1\t\t\t\t8923672727\t070\t01.12.2026\t4701261545\t\tIAV12\tAG01\t\tAG28\tCV\t         270.000\t\tL\t4306940183\tAV12\t1240\tPPK415',
    '99999\t\tNuevo 1.5LX 6\t\t\t\t8923672728\t010\t02.12.2026\t4701261546\t\tIAV12\tAG01\t\tAG28\tCV\t          60.000\t\tUN\t4306940184\tAV12\t1240\tPPK416',
  ];
  const texto = '﻿' + lineas.join('\r\n');
  const bytes = new Uint8Array(texto.length * 2);
  for (let i = 0; i < texto.length; i++) { bytes[2 * i] = texto.charCodeAt(i) & 0xff; bytes[2 * i + 1] = texto.charCodeAt(i) >> 8; }
  const l = await leerFormatoCarga(new Blob([bytes]), 'Tran 02 Dic.XLS', undefined, { referencias: async () => ({ materiales: { 1428: { cc: 330 }, 31: { cc: 30000 } }, centros: {} }) });
  assert.ok('complemento' in l && l.formato === 'transitos_llave');
  const c = l.complemento;
  assert.deepEqual(c.valores.map(x => [x.clave, Math.round(x.valor * 1e6) / 1e6]), [['AV291428', 123.552], ['AV1231', 2.7], ['AV1299999', 0.9]], 'IAV29 → AV29; litros ÷ 30 × CC; el CC nuevo sale de la descripción (1.5L)');
  assert.equal(c.fechaArchivo, 46358, 'la fecha del listado');
  assert.equal(c.conversion?.origen, 'sap');
  assert.equal(c.conversion?.filas, 4);
  assert.deepEqual(c.conversion?.completadas, { 'CC (de la descripción)': 1 });
  await assert.rejects(() => leerFormatoCarga(new Blob(['hola\tmundo']), 'otro.txt'), /no es un Excel/);
});

test('los tránsitos por llave que trae el reporte 3.1 en su día no se cambian por la foto', () => {
  const foto = columnasComplemento('transitos_llave', d('2026-12-02'), { valores: [{ clave: 'AV133617', valor: 1123.98 }], titulo: '', repetidas: 0, fechaArchivo: null, canal: null });
  const base = filasInventario({ tipo: 'inventario', version: 1, fecha: [d('2026-12-02'), d('2026-12-03')], cd: [0, 0], cds: ['Corozal'], centro: [0, 0], centros: ['AV13'], material: [0, 0], materiales: ['3617|Costeñita'], canal: [0, 0], canales: [''], categoria: [0, 0], categorias: [''],
    empaque: [0, 0], empaques: [''], portafolio: [0, 0], portafolios: [''], piso: [1, 1], calidad: [0, 0], bloqueado: [0, 0], transitos: [0, 0], frc: [0, 0], tms: [0, 0], tmsD1: [0, 0], so: [0, 0], noShow: [0, 0], soMtd: [0, 0], noShowMtd: [0, 0],
    unidades: [1, 1], capacidad: [1, 1], safety: [null, null], maximo: [null, null], hojaTransitos: [1253.259, null] });
  aplicarComplementos(base, { transitos_llave: foto });
  assert.deepEqual(base.map(f => f.transitosLlave), [1253.259, 1123.98]);
});

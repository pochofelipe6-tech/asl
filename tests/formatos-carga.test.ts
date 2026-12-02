import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { aplicarComplementos, columnasComplemento, fotoDelDia, fotosComplemento, identificarFormato, validarColumnasComplemento } from '../src/shared/formatos-carga.ts';
import type { ColumnasComplemento } from '../src/shared/formatos-carga.ts';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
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

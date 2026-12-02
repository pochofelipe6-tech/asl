import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { LectorHoja, columnaDeRef } from '../src/shared/hoja-xml.ts';
import { armadorTransitos, calcularTransitos, filasTransitos, transitosDeDias, validarColumnasTransitos } from '../src/shared/transitos.ts';
import { calcularUnidades, filasInventario, tablaCapacidades, validarColumnasInventario } from '../src/shared/inventario.ts';
import { leerExcelInventario } from '../src/shared/inventario-excel.ts';
import { ESQUEMA_TABLAS_TRANSITOS, armadorTablasTransitos, tablasDeDias, tablasTransitos, validarColumnasTablas } from '../src/shared/transitos-tablas.ts';
import type { ColumnasTablasTransitos } from '../src/shared/transitos-tablas.ts';
import { combinarColumnas } from '../src/server/cargas.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;

test('lee una hoja en trozos: celdas de texto compartido, en línea, números y filas vacías', () => {
  assert.deepEqual([columnaDeRef('A1'), columnaDeRef('Z9'), columnaDeRef('AB12'), columnaDeRef('CL3')], [0, 25, 27, 89]);
  const xml = '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><t>Hl &amp; más</t></is></c></row>'
    + '<row r="2" spans="1:3"/><row r="3"><c r="A3"><f>B3*2</f><v>46356</v></c><c r="B3" t="str"><f>"x"</f><v>AV112511</v></c><c r="C3" s="4"/><c r="D3" t="b"><v>1</v></c><c r="E3" t="e"><v>#N/A</v></c></row></sheetData></worksheet>';
  for (const paso of [5, 31, 1e6]) {
    const filas: [number, unknown[]][] = [];
    const lector = new LectorHoja(['Fecha'], (n, v) => filas.push([n, [...v]]), 6);
    for (let i = 0; i < xml.length; i += paso) lector.agregar(xml.slice(i, i + paso));
    assert.deepEqual(filas, [[1, ['Fecha', null, 'Hl & más', null, null, null]], [3, [46356, 'AV112511', null, true, null, null]]], `trozos de ${paso}`);
  }
});

test('capacidades y centros de la hoja «Capacidades»', () => {
  const t = (ref: string, texto: string) => `<c r="${ref}" t="inlineStr"><is><t>${texto}</t></is></c>`;
  const hoja = `<worksheet><sheetData><row r="1">${t('A1', 'Regional')}${t('B1', 'Centro')}${t('C1', 'CD')}${t('D1', 'Total Capacidad')}</row>`
    + `<row r="2">${t('A2', 'Norte')}${t('B2', 'AV20')}${t('C2', 'Cúcuta')}<c r="D2"><v>38445.26</v></c></row>`
    + `<row r="3">${t('A3', 'Andes')}${t('B3', 'AV33')}${t('C3', 'Aguachica')}<c r="D3"><v>100</v></c></row></sheetData></worksheet>`;
  const c = tablaCapacidades(hoja, []);
  assert.deepEqual([...c.porCd], [['cucuta', 38445.26]]);
  assert.deepEqual([...c.cdDeCentro], [['AV20', 'Cúcuta']], 'solo la Regional Norte');
});

test('tránsitos del bloque ZLTIC: CD por centro, descripción del ZEXI, días y totales', () => {
  const a = armadorTransitos(new Map([['AV11', 'Santa Marta'], ['AV20', 'Cúcuta']]), new Map([['2511', 'Aguila RN 330'], ['9909', 'AGUILA LTA 269CC X 6.']]));
  a.agregar(1, ['ZLTIC', null, null, null]);
  a.agregar(3, ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl', null, null, 'Llave 2']);
  a.agregar(4, ['AV11251146356', d('2026-11-30'), 'AV112511', 9]);
  a.agregar(5, ['AV20990946356', d('2026-11-30'), 'AV209909', 3951]);
  a.agregar(6, ['AV20990946355', d('2026-11-29'), 'AV209909', 100]);
  a.agregar(7, ['BA33123446356', d('2026-11-30'), 'BA331234', 7]);
  a.agregar(8, [null, null, null, null]);
  const l = a.terminar()!;
  // La fila de un centro de otra regional (BA33) también se guarda, sin CD, como está en la hoja del Excel.
  assert.equal(l.filas, 4);
  assert.deepEqual([l.otrasRegionales, l.sinCentro], [1, ['BA33']]);
  assert.equal(filasTransitos(l.columnas)[3].cd, '');
  assert.equal(validarColumnasTransitos(l.columnas), null);
  assert.match(validarColumnasTransitos({ ...l.columnas, hl: [1] })!, /HL/);
  const filas = filasTransitos(l.columnas);
  assert.deepEqual(filas[0], { fecha: d('2026-11-30'), mes: '2026-11', cd: 'Santa Marta', centro: 'AV11', codigo: '2511', descripcion: 'Aguila RN 330', hl: 9 });
  const r = calcularTransitos(filas, { fechas: [d('2026-11-30')] });
  const rNorte = calcularTransitos(filas, { fechas: [d('2026-11-30')], cds: ['Cúcuta', 'Santa Marta'] });
  assert.deepEqual([rNorte.total, rNorte.materiales, rNorte.cds, rNorte.registros], [3960, 2, 2, 2]);
  assert.deepEqual(rNorte.porCd.map(c => [c.cd, c.hl]), [['Cúcuta', 3951], ['Santa Marta', 9]]);
  assert.equal(r.total, 3967, 'sin filtro de CD suma también la del otro centro, como el Excel');
  assert.deepEqual(calcularTransitos(filas, { cds: ['Cúcuta'] }).porDia, [{ fecha: d('2026-11-29'), hl: 100 }, { fecha: d('2026-11-30'), hl: 3951 }]);
  assert.equal(transitosDeDias(l.columnas, new Set([d('2026-11-29')])).fecha.length, 1);
  assert.equal(armadorTransitos(new Map(), new Map()).terminar(), null, 'sin el bloque ZLTIC no hay tránsitos');
});

/** Un Excel «Datos ZEXI» de ejemplo, armado con SheetJS (comprimido, como los de verdad). */
function excelZexi(): Blob {
  const libro = XLSX.utils.book_new();
  const cab = ['Fecha', 'Material', 'Descripción Material', 'Ce.', 'Alm.', 'Libre Util', 'In control0cal', 'Bloqueado 1', 'Total General', 'UM', 'Brr', 'Hl', 'control-cal', 'Bloqueado 2', 'Total General',
    'Factor', 'CC', 'PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'CD', 'Regional', 'Llave In', 'Llave', 'Llave 3', 'Capacidad', 'Canal', 'Tránsitos', 'FRC'];
  const fila = (dia: string, mat: number, desc: string, ce: string, unidades: number, piso: number, cd: string, cap: number, frc: number) =>
    [d(dia), mat, desc, ce, ce, unidades, 0, 0, unidades, 'UN', 1, unidades, 0, 0, unidades * 2, 6, 330, piso, 0, 0, piso, cd, 'Norte', `${ce}${mat}`, '', '', cap, 'KA', 0, frc];
  XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([['Regional', 'Centro', 'CD', 'Total Capacidad'], ['Norte', 'AV20', 'Cúcuta', 1000], ['Norte', 'AV11', 'Santa Marta', 500]]), 'Capacidades');
  XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([cab,
    fila('2026-11-29', 9909, 'AGUILA LTA 269CC X 6.', 'AV20', 1200, 3.2, 'Cúcuta', 999, 1),
    fila('2026-11-30', 9909, 'AGUILA LTA 269CC X 6.', 'AV20', 1500, 4, 'Cúcuta', 999, 2),
    fila('2026-11-30', 2511, 'Aguila RN 330', 'AV11', 300, 1, 'Santa Marta', 499, 0.5)]), 'ZEXI');
  XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([['ZLTIC', null, null, null, null, null, 'TMS CD'], [], ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl', null, null, 'Llave 2', 'Fecha', 'Llave TMS', 'Hl'],
    ['x', d('2026-11-30'), 'AV209909', 40, null, null, 'AV20990946356', d('2026-11-30'), 'AV209909', 160.38], ['y', d('2026-11-30'), 'AV112511', 5]]), 'Tránsitos');
  return new Blob([XLSX.write(libro, { type: 'buffer', bookType: 'xlsx', compression: true })]);
}

test('Excel «Datos ZEXI»: inventario con unidades de la hoja ZEXI, capacidades de su hoja y tránsitos', async () => {
  const avances: number[] = [];
  const l = await leerExcelInventario(excelZexi(), f => avances.push(f));
  assert.equal(l.origen, 'zexi');
  assert.equal(l.filas, 3);
  assert.equal(validarColumnasInventario(l.columnas), null);
  assert.deepEqual(l.capacidades.map(c => [c.cd, c.capacidad, c.origen]), [['Cúcuta', 1000, 'hoja'], ['Santa Marta', 500, 'hoja']], 'la hoja Capacidades manda sobre el campo');
  const u = calcularUnidades(filasInventario(l.columnas), { meses: ['2026-11'] });
  assert.deepEqual(u.porDia.map(x => [x.fecha, x.unidades, x.hl]), [[d('2026-11-29'), 1200, 3.2], [d('2026-11-30'), 1800, 5]], 'General = la primera columna «Total General»');
  assert.deepEqual(calcularUnidades(filasInventario(l.columnas), { cds: ['Santa Marta'] }).total, { unidades: 300, hl: 1 });
  assert.ok(l.transitos);
  const t = calcularTransitos(filasTransitos(l.transitos.columnas));
  assert.deepEqual(t.detalle.map(x => [x.cd, x.descripcion, x.hl]), [['Cúcuta', 'AGUILA LTA 269CC X 6.', 40], ['Santa Marta', 'Aguila RN 330', 5]]);
  assert.ok(avances.length > 0 && avances.every(f => f >= 0 && f <= 1));
  assert.deepEqual(l.tablas?.tablas.map(t => [t.nombre, t.filas]), [['TMS CD', 1]], 'las demás tablas de la hoja, sin ZLTIC');
});

test('tablas de la hoja Tránsitos: bloques con su título, fecha por fila y las sin fecha se reemplazan con la más reciente', () => {
  const leer = (filasDoi: (string | number)[][], tms: [number, number][]) => {
    const a = armadorTablasTransitos();
    a.agregar(1, ['ZLTIC', null, null, null, null, 'TMS CD', null, null, null, null, null]);
    a.agregar(3, ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl', null, 'Llave 2', 'Fecha', 'Llave TMS', 'Hl', null, 'Llave', '  MIN DOI', 'Max DOI']);
    const filas = Math.max(filasDoi.length, tms.length);
    for (let i = 0; i < filas; i++) {
      const t = tms[i], o = filasDoi[i];
      a.agregar(4 + i, ['AV11251146356', d('2026-11-30'), 'AV112511', 9, null, ...(t ? ['AV209909' + t[0], t[0], 'AV209909', t[1]] : [null, null, null, null]), null, ...(o ?? [null, null, null])]);
    }
    return a.terminar()!;
  };
  const l1 = leer([['AG0113631', 3.5, 11.6788089], ['AV209909', 2, 9]], [[d('2026-11-29'), 100], [d('2026-11-30'), 160.38]]);
  assert.deepEqual(l1.tablas.map(t => [t.nombre, t.filas]), [['TMS CD', 2], ['DOI (Min, Máx, TGT)', 2]], 'sin ZLTIC y con nombre para el bloque sin título');
  assert.equal(validarColumnasTablas(l1.columnas), null);
  assert.deepEqual(l1.columnas.fecha, [d('2026-11-29'), 0, d('2026-11-30'), 0], 'fecha de la columna Fecha; 0 si el bloque no tiene');
  const tablas = tablasTransitos(l1.columnas);
  assert.deepEqual(tablas[1], { nombre: 'DOI (Min, Máx, TGT)', columnas: ['Llave', 'MIN DOI', 'Max DOI'], filas: [{ fecha: 0, valores: ['AG0113631', 3.5, 11.678809], estilos: null }, { fecha: 0, valores: ['AV209909', 2, 9], estilos: null }] });
  assert.equal(tablasDeDias(l1.columnas, new Set([0])).fecha.length, 2);
  // Una carga nueva: trae otro DOI (reemplaza al anterior) y solo el 30/11 de TMS CD (el 29/11 se conserva).
  const l2 = leer([['AG0113631', 4, 12]], [[d('2026-11-30'), 170]]);
  const r = (c: ColumnasTablasTransitos) => c as unknown as Record<string, unknown>;
  const juntas = combinarColumnas(ESQUEMA_TABLAS_TRANSITOS, r(l1.columnas), l1.columnas.fecha, r(l2.columnas), l2.columnas.fecha) as unknown as ColumnasTablasTransitos;
  assert.equal(validarColumnasTablas(juntas), null);
  const t2 = tablasTransitos(juntas);
  assert.deepEqual(t2.find(t => t.nombre === 'TMS CD')!.filas.map(f => [f.fecha, f.valores[3]]), [[d('2026-11-29'), 100], [d('2026-11-30'), 170]]);
  assert.deepEqual(t2.find(t => t.nombre.startsWith('DOI'))!.filas.map(f => f.valores), [['AG0113631', 4, 12]]);
});

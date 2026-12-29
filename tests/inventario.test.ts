import assert from 'node:assert/strict';
import test from 'node:test';
import {
  ESQUEMA_INVENTARIO, LectorRegistrosCache, armadorInventario, calcularInventario, capacidadesDeHoja, esCacheInventario, estadoCobertura,
  filasInventario, inventarioDeDias, leerDefinicionCache, opcionesInventario, textosCompartidos, validarColumnasInventario,
} from '../src/shared/inventario.ts';
import type { ColumnasInventario } from '../src/shared/inventario.ts';
import { combinarColumnas } from '../src/server/cargas.ts';
import { datosOcupacionReporte } from '../src/shared/inventario-excel.ts';
import { formatosLibro } from '../src/shared/hoja-xml.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
const cerca = (a: number | null | undefined, b: number) => assert.ok(a !== null && a !== undefined && Math.abs(a - b) < 1e-9, `${a} ≠ ${b}`);

// Una caché como la del Excel: los campos calculados (formula) y agrupados (databaseField="0") no vienen en los registros.
const definicion = `<?xml version="1.0"?><pivotCacheDefinition refreshedDate="46356.5" recordCount="6"><cacheSource type="worksheet"/><cacheFields count="21">
<cacheField name="Fecha" numFmtId="14"><sharedItems containsDate="1"><d v="2026-11-29T00:00:00"/><d v="2026-11-30T00:00:00"/><m/></sharedItems><fieldGroup par="20"/></cacheField>
<cacheField name="Material" numFmtId="0"><sharedItems containsNumber="1"><n v="1428"/><n v="7584"/></sharedItems></cacheField>
<cacheField name="Descripción Material"><sharedItems><s v="Poker Lta 330cc X 6"/><s v="Aguila &amp; Light"/></sharedItems></cacheField>
<cacheField name="Ce."><sharedItems><s v="AV11"/><s v="AG03"/><s v="AG01"/></sharedItems></cacheField>
<cacheField name="PT Piso" numFmtId="0"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Calidad"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Bloqueado"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Total HL"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="CD"><sharedItems><s v="Santa Marta"/><s v="Barranquilla"/><m/></sharedItems></cacheField>
<cacheField name="Regional"><sharedItems><s v="Norte"/><s v="Centro"/><m/></sharedItems></cacheField>
<cacheField name="Capacidad"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Canal"><sharedItems><s v="KA"/><s v="Trad"/></sharedItems></cacheField>
<cacheField name="Tránsitos"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="FRC"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="TMS"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Safety Stock"><sharedItems containsNumber="1" containsBlank="1"/></cacheField>
<cacheField name="Stock Máx"><sharedItems containsNumber="1" containsBlank="1"/></cacheField>
<cacheField name="SO MTD"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="DC Piso" numFmtId="0" formula="IFERROR('PT Piso'/FRC,0)" databaseField="0"/>
<cacheField name="TSO" numFmtId="0" formula="'PT Piso'-FRC" databaseField="0"/>
<cacheField name="Meses (Fecha)" numFmtId="0" databaseField="0"><fieldGroup base="0"/></cacheField>
</cacheFields></pivotCacheDefinition>`;
// Registros: Fecha, Material, Descripción, Ce., PT Piso, Calidad, Bloqueado, Total HL, CD, Regional, Capacidad, Canal, Tránsitos, FRC, TMS, SS, Máx, SO MTD
const r = (...v: string[]) => `<r>${v.join('')}</r>`;
const registros = `<pivotCacheRecords count="6">`
  + r('<x v="1"/>', '<x v="0"/>', '<x v="0"/>', '<x v="0"/>', '<n v="30"/>', '<n v="2"/>', '<n v="1"/>', '<n v="33"/>', '<x v="0"/>', '<x v="0"/>', '<n v="100"/>', '<x v="0"/>', '<n v="5"/>', '<n v="10"/>', '<n v="4"/>', '<n v="2"/>', '<n v="5"/>', '<n v="1.5"/>')
  + r('<x v="1"/>', '<x v="1"/>', '<x v="1"/>', '<x v="0"/>', '<n v="0"/>', '<n v="0"/>', '<n v="0"/>', '<n v="0"/>', '<x v="0"/>', '<x v="0"/>', '<n v="0"/>', '<x v="1"/>', '<n v="0"/>', '<n v="3"/>', '<n v="0"/>', '<m/>', '<m/>', '<n v="0"/>')
  // Mismo CD, otro Ce.: va aparte (como la "Llave In" del Excel)
  + r('<x v="1"/>', '<x v="1"/>', '<x v="1"/>', '<x v="1"/>', '<n v="18.4"/>', '<n v="0"/>', '<n v="0"/>', '<n v="18.4"/>', '<x v="0"/>', '<x v="0"/>', '<n v="0"/>', '<x v="1"/>', '<n v="0"/>', '<n v="0"/>', '<n v="0"/>', '<m/>', '<m/>', '<n v="0"/>')
  + r('<x v="0"/>', '<x v="0"/>', '<x v="0"/>', '<x v="0"/>', '<n v="50"/>', '<n v="0"/>', '<n v="0"/>', '<n v="50"/>', '<x v="0"/>', '<x v="0"/>', '<n v="100"/>', '<x v="0"/>', '<n v="0"/>', '<n v="5"/>', '<n v="0"/>', '<n v="2"/>', '<n v="5"/>', '<n v="0"/>')
  + r('<x v="1"/>', '<x v="0"/>', '<x v="0"/>', '<x v="2"/>', '<n v="900"/>', '<n v="0"/>', '<n v="0"/>', '<n v="900"/>', '<x v="1"/>', '<x v="0"/>', '<n v="1000"/>', '<x v="0"/>', '<n v="0"/>', '<n v="100"/>', '<n v="0"/>', '<n v="2"/>', '<n v="5"/>', '<n v="0"/>')
  + r('<x v="1"/>', '<x v="0"/>', '<x v="0"/>', '<x v="0"/>', '<n v="7"/>', '<n v="0"/>', '<n v="0"/>', '<n v="7"/>', '<x v="0"/>', '<x v="1"/>', '<n v="5"/>', '<x v="0"/>', '<n v="0"/>', '<n v="1"/>', '<n v="0"/>', '<m/>', '<m/>', '<n v="0"/>')
  + r('<x v="2"/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<x v="2"/>', '<x v="2"/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>', '<m/>')
  + '</pivotCacheRecords>';

/** Lee la caché de ejemplo en trozos de tamaño "paso" (para probar los cortes entre trozos). */
function leer(paso: number, capacidades = new Map<string, number>()) {
  const def = leerDefinicionCache(definicion);
  const armador = armadorInventario(def, capacidades);
  const lector = new LectorRegistrosCache(def, armador.agregar);
  for (let i = 0; i < registros.length; i += paso) lector.agregar(registros.slice(i, i + paso));
  return armador.terminar();
}

test('lee la caché de la tabla dinámica: campos, registros en trozos y solo la Regional Norte', () => {
  const def = leerDefinicionCache(definicion);
  assert.equal(def.campos.length, 18, 'sin los calculados ni los agrupados');
  assert.equal(def.actualizado, 46356.5);
  assert.ok(esCacheInventario(def));
  assert.ok(!esCacheInventario({ ...def, campos: def.campos.filter(c => c.nombre !== 'FRC') }));
  for (const paso of [7, 64, 1e6]) {
    const l = leer(paso);
    assert.equal(l.filas, 5, `trozos de ${paso}`);
    assert.deepEqual([l.vacios, l.otrasRegionales], [1, 1]);
    assert.deepEqual([l.desde, l.hasta], [d('2026-11-29'), d('2026-11-30')]);
    assert.equal(validarColumnasInventario(l.columnas), null);
  }
  const l = leer(50);
  assert.deepEqual(l.columnas.materiales, ['1428|Poker Lta 330cc X 6', '7584|Aguila & Light']);
  assert.deepEqual(l.columnas.centros, ['AV11', 'AG03', 'AG01']);
  assert.deepEqual(l.columnas.safety, [2, null, null, 2, 2]);
  // Sin tabla de capacidades: cada CD toma la mayor del campo (algunos registros vienen en 0).
  assert.deepEqual(l.capacidades, [{ cd: 'Santa Marta', capacidad: 100, origen: 'campo' }, { cd: 'Barranquilla', capacidad: 1000, origen: 'campo' }]);
  assert.deepEqual(l.columnas.capacidad, [100, 100, 100, 100, 1000]);
  assert.match(validarColumnasInventario({ ...l.columnas, cd: [0, 0, 0, 0, 9] })!, /cd/);
  assert.match(validarColumnasInventario({ ...l.columnas, tipo: 'wip' })!, /tipo/);
});

test('capacidades de la hoja «Ocupación»: la tabla con CD, Capacidad y % Ocupación', () => {
  const compartidos = textosCompartidos('<sst><si><t>CD</t></si><si><t xml:space="preserve"> HL</t></si><si><t>Capacidad</t></si><si><t>% Ocupación</t></si><si><t>Santa Marta</t></si><si><r><t>Cartagena</t></r><r><t xml:space="preserve"> KA</t></r></si><si><t>Barranquilla</t></si></sst>');
  assert.equal(compartidos[5], 'Cartagena KA');
  const hoja = `<worksheet><sheetData>
    <row r="6"><c r="AI6" t="s"><v>0</v></c><c r="AJ6" t="s"><v>2</v></c></row>
    <row r="7"><c r="AI7" t="s"><v>6</v></c><c r="AJ7"><v>98079</v></c></row>
    <row r="13"><c r="A13" t="s"><v>0</v></c><c r="B13" t="s"><v>1</v></c><c r="J13" t="s"><v>2</v></c><c r="K13" t="s"><v>3</v></c></row>
    <row r="14"><c r="A14" t="s"><v>4</v></c><c r="B14"><v>29942.2</v></c><c r="J14"><f>VLOOKUP(A14,[1]Capacidades!$C:$F,4,0)</f><v>32823.12</v></c></row>
    <row r="15"><c r="A15" t="s"><v>5</v></c><c r="J15"><v>6325.205551</v></c></row>
    <row r="16"><c r="A16"/></row></sheetData></worksheet>`;
  const caps = capacidadesDeHoja(hoja, compartidos);
  assert.deepEqual([...caps], [['santa marta', 32823.12], ['cartagena ka', 6325.205551]], 'la tabla de la fila 6 no tiene % Ocupación: no cuenta');
  const l = leer(1e6, new Map([['santa marta', 120]]));
  assert.deepEqual(l.capacidades.map(c => [c.cd, c.capacidad, c.origen]), [['Santa Marta', 120, 'hoja'], ['Barranquilla', 1000, 'campo']]);
});

test('ocupación, cobertura, estado y TSO como en las tablas dinámicas del Excel', () => {
  const filas = filasInventario(leer(1e6).columnas);
  const op = opcionesInventario(filas);
  assert.deepEqual([op.cds, op.plantas, op.dias], [['Santa Marta'], ['Barranquilla'], [d('2026-11-29'), d('2026-11-30')]]);
  const r = calcularInventario(filas, { dia: d('2026-11-30') });
  // La regional no incluye las plantas (Barranquilla).
  assert.deepEqual(r.ocupacion.porCd.map(o => o.cd), ['Santa Marta']);
  const sm = r.ocupacion.porCd[0];
  cerca(sm.total, 33 + 18.4); cerca(sm.capacidad, 100); cerca(sm.ocupacion!, 0.514); cerca(sm.ocupacionTransitos!, 0.564); cerca(sm.dc!, 51.4 / 13);
  // Cobertura por CD × Ce. × material: DC Piso = PT Piso ÷ FRC contra Safety Stock (2) y Stock Máx (5).
  const cob = Object.fromEntries(r.cobertura.materiales.map(m => [`${m.centro}|${m.codigo}`, m]));
  assert.equal(cob['AV11|1428'].estado, 'rango'); cerca(cob['AV11|1428'].dcPiso!, 3);
  cerca(cob['AV11|1428'].dcTotal!, (30 + 5 + 4 - 10) / 10);
  assert.equal(cob['AV11|7584'].estado, 'quiebre', 'sin piso y con pronóstico');
  assert.equal(cob['AG03|7584'].estado, 'sinFrc', 'otro Ce. del mismo CD va aparte');
  assert.deepEqual(r.cobertura.conteo, { quiebre: 1, bajo: 0, rango: 1, sobre: 0, sinFrc: 1 });
  cerca(r.cobertura.soMtd, 1.5);
  assert.deepEqual([estadoCobertura(10, 10, 2, 5), estadoCobertura(60, 10, 2, 5), estadoCobertura(5, 0, 2, 5)], ['bajo', 'sobre', 'sinFrc']);
  // Estado: Calidad y Bloqueado por CD y los materiales que los tienen.
  assert.deepEqual([r.estado.total.calidad, r.estado.total.bloqueado], [2, 1]);
  assert.deepEqual(r.estado.materiales.map(m => m.codigo), ['1428']);
  // TSO = PT Piso − FRC (de menor a mayor).
  assert.deepEqual(r.tso.materiales.map(t => [t.centro, t.codigo, t.tso]), [['AV11', '7584', -3], ['AG03', '7584', 18.4], ['AV11', '1428', 20]]);
  assert.deepEqual([r.tso.faltante, r.tso.conFaltante, r.tso.conSobrante], [-3, 1, 2]);
  cerca(r.tso.materiales[0].tsoPct!, 1);
  // Tendencia del mes y filtros.
  assert.deepEqual(r.tendencia.fechas, [d('2026-11-29'), d('2026-11-30')]);
  cerca(r.tendencia.regional[0]!, 0.5);
  assert.deepEqual(calcularInventario(filas, { dia: d('2026-11-30'), cds: ['Barranquilla'] }).ocupacion.porCd.map(o => o.cd), ['Barranquilla']);
  assert.equal(calcularInventario(filas, { dia: d('2026-11-30'), canales: ['Trad'] }).ocupacion.regional.total, 18.4);
});

test('solo los días elegidos, y dos cargas se juntan día por día como en el servidor', () => {
  const c = leer(1e6).columnas;
  const dia29 = inventarioDeDias(c, new Set([d('2026-11-29')]));
  assert.equal(validarColumnasInventario(dia29), null);
  assert.deepEqual([dia29.fecha, dia29.cds, dia29.materiales.length], [[d('2026-11-29')], ['Santa Marta'], 1]);
  // Una carga nueva del 30/11 reemplaza ese día y deja el 29/11.
  const nuevo30: ColumnasInventario = { ...inventarioDeDias(c, new Set([d('2026-11-30')])) };
  nuevo30.piso = nuevo30.piso.map(v => v + 1);
  const juntos = combinarColumnas(ESQUEMA_INVENTARIO, c as unknown as Record<string, unknown>, c.fecha, nuevo30 as unknown as Record<string, unknown>, nuevo30.fecha) as unknown as ColumnasInventario;
  assert.equal(validarColumnasInventario(juntos), null);
  assert.equal(juntos.fecha.length, 5);
  const r = calcularInventario(filasInventario(juntos), { dia: d('2026-11-30') });
  cerca(r.ocupacion.porCd[0].piso, 30 + 1 + 1 + 18.4 + 1);
});

test('una carga sin Preventa toma, por CD, el último valor guardado que no es posterior a su día', () => {
  const esquema = { filas: ['fecha', 'preventa'], indices: { cd: 'cds' }, conservarSiFalta: { preventa: { indice: 'cd', lista: 'cds' } } };
  // Guardado: el CD A con 1, 2 y 3 los días 10, 20 y 30; el CD B con 9 el día 10.
  const base = { tipo: 'x', version: 1, fecha: [10, 20, 30, 10], cd: [0, 0, 0, 1], cds: ['A', 'B'], preventa: [1, 2, 3, 9] };
  // Nuevo, sin Preventa: A el 5 (antes de todo), A y B el 25, A el 40.
  const nuevo = { tipo: 'x', version: 1, fecha: [5, 25, 25, 40], cd: [0, 0, 1, 0], cds: ['A', 'B'] };
  const juntos = combinarColumnas(esquema, base, base.fecha, nuevo, nuevo.fecha);
  assert.deepEqual(juntos.fecha, [5, 10, 10, 20, 25, 25, 30, 40]);
  // El 25, A vale lo del 20 (no lo más viejo); antes del primer día, el primero guardado; después del último, el último.
  assert.deepEqual(juntos.preventa, [1, 1, 9, 2, 2, 9, 3, 3]);
});

test('días armados con SAP: marcados con 0, o sin marca y después del último día del Excel de la jefa', async () => {
  const { diasArmadosConSap } = await import('../src/shared/inventario.ts');
  // 1 y 2 sin marca (cargas viejas), 3 del Excel, 4 de SAP (0), 5 sin marca (SAP de antes de la marca).
  assert.deepEqual([...diasArmadosConSap({ fecha: [1, 2, 3, 3, 4, 5], deExcel: [null, null, 1, 1, 0, null] })].sort(), [4, 5]);
  // Un día que ya trae filas del Excel no es de SAP.
  assert.deepEqual([...diasArmadosConSap({ fecha: [3, 3], deExcel: [1, 0] })], []);
  // Si ningún día viene del Excel, los que no tienen marca son cargas viejas: no se tocan.
  assert.deepEqual([...diasArmadosConSap({ fecha: [1, 2], deExcel: undefined })], []);
  assert.deepEqual([...diasArmadosConSap({ fecha: [1, 2], deExcel: [0, null] })], [1]);
});

test('la segunda tabla de Ocupación guarda su capacidad (pegada a mano) y llega a la fila', () => {
  assert.ok(ESQUEMA_INVENTARIO.filas.includes('hojaCapacidad' as never));
  const columnas = { tipo: 'inventario', version: 1, fecha: [10], cd: [0], cds: ['Cúcuta'], centro: [0], centros: ['AV51'], material: [0], materiales: ['1|x'],
    canal: [0], canales: [''], categoria: [0], categorias: [''], empaque: [0], empaques: [''], portafolio: [0], portafolios: [''],
    piso: [1], calidad: [0], bloqueado: [0], transitos: [0], frc: [0], tms: [0], tmsD1: [0], so: [0], noShow: [0], soMtd: [0], noShowMtd: [0], unidades: [0], capacidad: [38445.26],
    safety: [null], maximo: [null], hojaPiso: [31767.93], hojaDescargaT1: [null], hojaDescargaT1D1: [null], hojaNoShow: [null], hojaNoShowD1: [null], hojaInventario: [null], hojaCapacidad: [40000] } as unknown as ColumnasInventario;
  assert.equal(validarColumnasInventario(columnas), null);
  const [f] = filasInventario(columnas);
  assert.equal(f.capacidad, 38445.26);
  assert.equal(f.hojaPiso?.capacidad, 40000);
  assert.equal(f.hojaPiso?.piso, 31767.93);
});

test('la segunda tabla de Ocupación se lee en cualquier columna (en la BC desde el 29/12/2026) con Calidad, Concepto, HL, Preventa y la fila pintada', () => {
  const textos = ['CD', 'PT Piso', 'Calidad', 'Concepto', 'Descarga T1', 'HL', 'Preventa', 'Descarga T1 D+1', 'No Show', 'Capacidad', 'No Show TMS D+1', 'Turbaco', 'Cartagena KA', 'Piso', 'Regional', 'Inventarios', 'HL Preventa'];
  const compartidos = textosCompartidos(`<sst>${textos.map(t => `<si><t xml:space="preserve"> ${t}</t></si>`).join('')}</sst>`);
  const t = (ref: string, i: number, estilo = 0) => `<c r="${ref}" s="${estilo}" t="s"><v>${i}</v></c>`;
  const n = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
  const hoja = `<worksheet><sheetData>
    <row r="1">${t('AO1', 0)}${t('AP1', 16)}${['BC1', 'BD1', 'BE1', 'BF1', 'BG1', 'BH1', 'BI1', 'BJ1', 'BK1', 'BL1'].map((r, i) => t(r, i)).join('')}${t('BO1', 10)}</row>
    <row r="2">${t('AO2', 11)}${n('AP2', 13)}${t('BC2', 12)}${n('BD2', 7531.6)}${n('BE2', 766)}${t('BF2', 13)}${n('BL2', 6325.2)}${n('BP2', 46357)}</row>
    <row r="3">${t('BC3', 11, 1)}${n('BD3', 34703.7)}${n('BG3', 1680)}${n('BJ3', 10446)}${n('BK3', 2000)}${n('BL3', 38541.9)}${n('BP3', 46357)}</row>
    <row r="4">${t('BC4', 14)}</row>
    <row r="13">${t('A13', 0)}${t('N13', 15)}</row>
    <row r="14">${t('A14', 11)}${n('N14', 46350)}</row>
    <row r="15">${t('A15', 14)}</row></sheetData></worksheet>`;
  const estilos = formatosLibro('<styleSheet><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF99"/></patternFill></fill></fills><fonts><font/></fonts><cellXfs><xf fillId="0"/><xf fillId="2"/></cellXfs></styleSheet>');
  const r = datosOcupacionReporte(hoja, compartidos, estilos);
  assert.deepEqual(r.tabla1.get('turbaco'), { inventario: 46350, preventa: null });
  assert.deepEqual(r.tabla2.get('turbaco'), {
    piso: 34703.7, calidad: null, concepto: '', descargaT1: 1680, hl: null, preventa: null, descargaT1D1: 10446, noShow: 2000, noShowD1: null, inventario: 46357, capacidad: 38541.9, resaltada: true,
  });
  assert.deepEqual(r.tabla2.get('cartagena ka'), {
    piso: 7531.6, calidad: 766, concepto: 'Piso', descargaT1: null, hl: null, preventa: null, descargaT1D1: null, noShow: null, noShowD1: null, inventario: 46357, capacidad: 6325.2, resaltada: false,
  });
  assert.equal(r.tabla2.size, 2);
});

test('Calidad, Concepto, HL, Preventa y la fila pintada de la segunda tabla se guardan y llegan a la fila; sin ellos sigue valiendo', () => {
  const base = { tipo: 'inventario', version: 1, fecha: [10, 10], cd: [0, 0], cds: ['Cúcuta'], centro: [0, 0], centros: ['AV51'], material: [0, 0], materiales: ['1|x'],
    canal: [0, 0], canales: [''], categoria: [0, 0], categorias: [''], empaque: [0, 0], empaques: [''], portafolio: [0, 0], portafolios: [''],
    piso: [1, 1], calidad: [0, 0], bloqueado: [0, 0], transitos: [0, 0], frc: [0, 0], tms: [0, 0], tmsD1: [0, 0], so: [0, 0], noShow: [0, 0], soMtd: [0, 0], noShowMtd: [0, 0], unidades: [0, 0], capacidad: [1, 1],
    safety: [null, null], maximo: [null, null] };
  const columnas = { ...base, hojaCalidad: [766, null], hojaHl: [5, null], hojaPreventa: [7, null], hojaResaltada: [1, null], hojaConcepto: [1, 0], hojaConceptos: ['', 'Piso'] } as unknown as ColumnasInventario;
  assert.equal(validarColumnasInventario(columnas), null);
  const [a, b] = filasInventario(columnas);
  assert.deepEqual([a.hojaPiso?.calidad, a.hojaPiso?.concepto, a.hojaPiso?.hl, a.hojaPiso?.preventa, a.hojaPiso?.resaltada], [766, 'Piso', 5, 7, true]);
  assert.equal(b.hojaPiso, null);
  assert.equal(validarColumnasInventario({ ...columnas, hojaConcepto: [2, 0] } as unknown as ColumnasInventario), 'La columna hojaConcepto no es válida.');
  // Al juntar con una carga sin Concepto (las de antes o las del ZEXI de SAP), sus filas quedan sin concepto.
  const sinConcepto = { ...base, fecha: [11, 11] } as unknown as ColumnasInventario;
  const junta = combinarColumnas(ESQUEMA_INVENTARIO, columnas as never, columnas.fecha, sinConcepto as never, sinConcepto.fecha) as unknown as ColumnasInventario;
  assert.equal(validarColumnasInventario(junta), null);
  assert.deepEqual(filasInventario(junta).map(x => x.hojaPiso?.concepto ?? ''), ['Piso', '', '', '']);
});

test('capacidades de la hoja «Ocupación»: solo la primera tabla; la segunda (pegada a mano) no la pisa', () => {
  const compartidos = textosCompartidos('<sst><si><t>CD</t></si><si><t>Capacidad</t></si><si><t>% Ocupación</t></si><si><t>Cúcuta</t></si><si><t xml:space="preserve"> Regional</t></si><si><t>Descarga T1</t></si></sst>');
  const hoja = `<worksheet><sheetData>
    <row r="13"><c r="A13" t="s"><v>0</v></c><c r="J13" t="s"><v>1</v></c><c r="K13" t="s"><v>2</v></c></row>
    <row r="14"><c r="A14" t="s"><v>3</v></c><c r="J14"><f>VLOOKUP(A14,[1]Capacidades!$C:$F,4,0)</f><v>38445.259647140949</v></c></row>
    <row r="15"><c r="A15" t="s"><v>4</v></c><c r="J15"><v>316814.2</v></c></row>
    <row r="40"><c r="A40" t="s"><v>0</v></c><c r="E40" t="s"><v>5</v></c><c r="J40" t="s"><v>1</v></c><c r="K40" t="s"><v>2</v></c></row>
    <row r="41"><c r="A41" t="s"><v>3</v></c><c r="J41"><v>40000</v></c></row></sheetData></worksheet>`;
  // Termina en «Regional» (que no es un CD); la segunda tabla tiene a Cúcuta en 40.000 y no cuenta.
  assert.deepEqual([...capacidadesDeHoja(hoja, compartidos)], [['cucuta', 38445.259647140949]]);
});

test('capacidades de la hoja «Ocupación»: con otra tabla arriba a la derecha vale la que busca en Capacidades', () => {
  const compartidos = textosCompartidos('<sst><si><t>CD</t></si><si><t>Capacidad</t></si><si><t>% Ocupación</t></si><si><t>Cúcuta</t></si><si><t>Turbaco</t></si><si><t>Galapa</t></si><si><t xml:space="preserve"> Regional</t></si></sst>');
  // Arriba a la derecha: AO tiene otros CD en otro orden; BC–BL es una tabla pegada a mano (Cúcuta con la capacidad vieja).
  const arriba = `
    <row r="1"><c r="AO1" t="s"><v>0</v></c><c r="BC1" t="s"><v>0</v></c><c r="BL1" t="s"><v>1</v></c><c r="BM1" t="s"><v>2</v></c></row>
    <row r="2"><c r="AO2" t="s"><v>5</v></c><c r="BC2" t="s"><v>3</v></c><c r="BL2"><v>38445.26</v></c></row>
    <row r="3"><c r="AO3" t="s"><v>3</v></c><c r="BC3" t="s"><v>4</v></c><c r="BL3"><v>38541.93</v></c></row>`;
  const tabla = `
    <row r="13"><c r="A13" t="s"><v>0</v></c><c r="J13" t="s"><v>1</v></c><c r="K13" t="s"><v>2</v></c></row>
    <row r="14"><c r="A14" t="s"><v>3</v></c><c r="J14" s="230"><f>VLOOKUP(A14,[2]Capacidades!$C:$F,4,0)</f><v>40000</v></c></row>
    <row r="15"><c r="A15" t="s"><v>4</v></c><c r="J15"><f>VLOOKUP(A15,[2]Capacidades!$C:$F,4,0)</f><v>38541.93</v></c></row>
    <row r="16"><c r="A16" t="s"><v>6</v></c><c r="J16"><v>78541.93</v></c></row>`;
  assert.deepEqual([...capacidadesDeHoja(`<worksheet><sheetData>${arriba}${tabla}</sheetData></worksheet>`, compartidos)], [['cucuta', 40000], ['turbaco', 38541.93]]);
  // Sin fórmulas, la primera; y cada Capacidad va con el CD de su tabla (BC), no con el primero de la fila (AO).
  assert.deepEqual([...capacidadesDeHoja(`<worksheet><sheetData>${arriba}</sheetData></worksheet>`, compartidos)], [['cucuta', 38445.26], ['turbaco', 38541.93]]);
});

test('días armados con SAP: un día con la segunda tabla del 3.1 es del Excel aunque no tenga la marca', async () => {
  const { diasArmadosConSap } = await import('../src/shared/inventario.ts');
  // 1 y 3 sin marca; el 2 trae la segunda tabla de Ocupación (solo la escribe el 3.1): el 3, posterior, es de SAP.
  assert.deepEqual([...diasArmadosConSap({ fecha: [1, 2, 3], deExcel: undefined, hojaPiso: [null, 5, null] })], [3]);
  assert.deepEqual([...diasArmadosConSap({ fecha: [1, 2, 3], deExcel: [null, null, null], hojaTransitos: [null, null, 7] })], []);
});

test('días del Excel de la jefa: marca 1 o la segunda tabla del 3.1; los de SAP (0) y sin marca no', async () => {
  const { diasDelExcel } = await import('../src/shared/inventario.ts');
  assert.deepEqual([...diasDelExcel({ fecha: [1, 2, 3, 4], deExcel: [1, 0, null, null], hojaPiso: [null, null, 9, null] })].sort(), [1, 3]);
});

test('forma de Tránsitos y TMS: en entero si todos los que no son 0 vienen sin decimales', async () => {
  const { formaTransitosTms, textoForma } = await import('../src/shared/inventario.ts');
  assert.deepEqual(formaTransitosTms([{ transitos: 114, tms: 0 }, { transitos: 0, tms: 599 }]), { transitos: 'enteros', tms: 'enteros' });
  assert.deepEqual(formaTransitosTms([{ transitos: 114.05, tms: 599 }, { transitos: 3, tms: 0 }]), { transitos: 'decimales', tms: 'enteros' });
  assert.deepEqual(formaTransitosTms([{ transitos: 0, tms: 0 }]), { transitos: null, tms: null });
  assert.equal(textoForma('enteros'), 'en entero');
});


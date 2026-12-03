import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { aplicarComplementos, pesosFrc } from '../src/shared/formatos-carga.ts';
import type { ColumnasComplemento } from '../src/shared/formatos-carga.ts';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { calcularZexiSap } from '../src/shared/formato-sap.ts';
import type { FilaSap, LecturaSap } from '../src/shared/formato-sap.ts';
import { filasInventario } from '../src/shared/inventario.ts';
import type { ColumnasInventario } from '../src/shared/inventario.ts';
import type { ColumnasTablasTransitos } from '../src/shared/transitos-tablas.ts';
import { diaDeIso } from '../src/shared/t1.ts';

const d = diaDeIso;
type Celda = string | number | null;
function libro(hojas: Record<string, Celda[][]>): Blob {
  const l = XLSX.utils.book_new();
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  return new Blob([XLSX.write(l, { type: 'buffer', bookType: 'xlsx', compression: true })]);
}
const TITULOS = ['Fecha', 'Material', 'Descripción Material', 'Ce.', 'Alm.', 'Libre Util', 'In control-cal', 'Bloqueado 1', 'Total General', 'UM'];

test('lo de SAP (A a J de la hoja ZEXI) se reconoce por sus títulos, también en una hoja «ZEXI» sin la hoja Tránsitos', async () => {
  const filas: Celda[][] = [TITULOS, [d('2026-12-04'), '000000000000001428', ' Poker Lta 330cc X 6 ', 'av12', 'AV01', 120, '-', 0, null, 'UN'], [null, null, null, null, null, 120, 0, 0, 120, null]];
  for (const hoja of ['Hoja1', 'ZEXI']) {
    const l = await leerFormatoCarga(libro({ [hoja]: filas }), 'inventario.xlsx');
    assert.equal(l.formato, 'sap');
    if (l.formato !== 'sap') return;
    assert.deepEqual(l.sap.filas, [{ fecha: d('2026-12-04'), material: '1428', descripcion: 'Poker Lta 330cc X 6', centro: 'AV12', alm: 'AV01', libre: 120, inControl: 0, bloqueado1: 0, total: 120, um: 'UN' }]);
    assert.equal(l.sap.descartadas, 1, 'la fila de totales (sin material ni centro) no se usa');
    assert.ok(l.sap.limpiadas >= 2, 'el «-» y los espacios de más');
  }
});

test('lo de SAP sin títulos (solo A a J) y sin la columna Fecha', async () => {
  const sinTitulos = await leerFormatoCarga(libro({ Hoja1: [[d('2026-12-04'), 1428, 'Poker', 'AV12', 'AV01', 10, 0, 0, 10, 'UN']] }), 'sap.xlsx', undefined, { pedido: 'sap' });
  assert.equal(sinTitulos.formato, 'sap');
  const sinFecha = await leerFormatoCarga(libro({ Hoja1: [TITULOS.slice(1), [1428, 'Poker', 'AV12', 'AV01', 10, 0, 0, 10, 'UN']] }), 'sap.xlsx');
  assert.equal(sinFecha.formato, 'sap');
  if (sinFecha.formato === 'sap') { assert.equal(sinFecha.sap.sinFecha, true); assert.equal(sinFecha.sap.filas[0].fecha, null); }
  // Con las columnas ya calculadas (PT Piso, CD…) no es lo de SAP: es el 2.1.
  const plantas = await leerFormatoCarga(libro({ ZEXI: [[...TITULOS, 'Brr', 'PT Piso', 'CD', 'Regional', 'Semana'], [d('2026-12-04'), 1428, 'Poker', 'AG01', 'AG01', 10, 0, 0, 10, 'UN', 1, 1, 'Barranquilla', 'Norte', 49]] }), '2.1. Plantas.xlsx');
  assert.equal(plantas.formato, 'plantas');
});

/** Inventario guardado de prueba: filas [día, centro, CD, material, alm, cc, frc, frcW]. */
function guardado(lista: [number, string, string, string, string, number, number, number][]): ColumnasInventario {
  const n = lista.length, cero = () => new Array(n).fill(0), nulos = () => new Array(n).fill(null);
  const indice = <T>(valores: T[]) => { const u = [...new Set(valores)]; return [valores.map(v => u.indexOf(v)), u] as const; };
  const [cd, cds] = indice(lista.map(x => x[2])), [centro, centros] = indice(lista.map(x => x[1])), [material, materiales] = indice(lista.map(x => `${x[3]}|Producto ${x[3]} 330cc X 6`));
  const [alm, alms] = indice(lista.map(x => x[4]));
  return {
    tipo: 'inventario', version: 1, fecha: lista.map(x => x[0]), cd, cds, centro, centros, material, materiales,
    canal: cero(), canales: ['Trad'], categoria: cero(), categorias: ['Core'], empaque: cero(), empaques: ['Latas'], portafolio: cero(), portafolios: [''],
    piso: cero(), calidad: cero(), bloqueado: cero(), transitos: cero(), frc: lista.map(x => x[6]), tms: cero(), tmsD1: cero(), so: cero(), noShow: cero(), soMtd: cero(), noShowMtd: cero(),
    unidades: cero(), capacidad: lista.map(x => (x[2] === 'Valledupar' ? 60000 : 40000)), safety: nulos(), maximo: nulos(),
    libre: cero(), inControl: cero(), bloqueado1: cero(), brr: cero(), factor: new Array(n).fill(6), cc: lista.map(x => x[5]), capacidadZexi: lista.map(x => (x[1] === 'AV12' ? 55000 : 0)),
    preventa: cero(), frcW: lista.map(x => x[7]), bajasYtd: cero(), alm, alms, um: cero(), ums: ['UN'], produccion: cero(), producciones: ['SI'], focosSai: cero(), focosSais: ['0'],
  };
}
/** Tablas de la hoja Tránsitos guardadas: [título, columnas, filas (fecha 0 si no tiene)]. */
function tablas(bloques: [string, string[], [number, Celda[]][]][]): ColumnasTablasTransitos {
  const c: Record<string, unknown> = { tipo: 'transitos_tablas', version: 1, fecha: [], bloque: [], bloques: [] };
  for (let k = 0; k < 8; k++) c[`c${k}`] = [];
  bloques.forEach(([titulo, columnas, filas], b) => {
    (c.bloques as string[]).push(JSON.stringify({ titulo, columnas }));
    for (const [fecha, v] of filas) { (c.fecha as number[]).push(fecha); (c.bloque as number[]).push(b); for (let k = 0; k < 8; k++) (c[`c${k}`] as Celda[]).push(v[k] ?? null); }
  });
  return c as unknown as ColumnasTablasTransitos;
}
const sap = (filas: Partial<FilaSap>[]): LecturaSap => ({
  conTitulos: true, sinFecha: false, descartadas: 0, limpiadas: 0,
  filas: filas.map(f => ({ fecha: d('2026-12-04'), material: '2511', descripcion: '', centro: 'AV12', alm: 'AV01', libre: 0, inControl: 0, bloqueado1: 0, total: 0, um: 'UN', ...f })),
});

test('con lo de SAP la app calcula las demás columnas de la hoja ZEXI, como el Excel', () => {
  const L = d('2026-11-30'), M = d('2026-12-01'), X = d('2026-12-04');
  // Semana 49: el FRC del día es 1/6 del FRC W.
  const g = guardado([[L, 'AV12', 'Valledupar', '2511', 'AV01', 330, 10, 60], [M, 'AV12', 'Valledupar', '2511', 'AV01', 330, 10, 60], [M, 'AV13', 'Corozal', '3617', 'AV01', 175, 1, 6]]);
  const t = tablas([
    ['FRC Semanal', ['Semana', 'Llave 3', 'Forecast Semanal'], [[0, [49, 'AV12251149', 120]], [0, [49, 'AV13361749', 36]]]],
    ['TMS CD', ['Llave 2', 'Fecha', 'Llave TMS', 'Hl'], [[X, [null, X, 'AV122511', 7]], [X, [null, X, 'AV133617', 8]]]],
    ['TMS D+1', ['Llave 2', 'Fecha Cal Día', 'Llave TMS+1', 'Hl', 'Fecha Plan'], [[X, [null, X, 'AV122511', 3, X + 1]]]],
    ['DOI (Min, Máx, TGT)', ['Llave', 'MIN DOI', 'Max DOI', 'TGT DOI'], [[0, ['AV122511', 3.5, 11, 7]]]],
    ['No Show MTD', ['Llave 2', 'Mes', 'Llave No Show', 'Hl'], [[0, [null, 'noviembre', 'AV122511', 9]], [0, [null, 'diciembre', 'AV122511', 4]]]],
    ['Bajas YTD', ['Llave Bajas', 'Hl'], [[0, ['AV122511', '-']], [0, ['AV133617', 6]]]],
    ['Portafolio por gerencia', ['Gerencia', 'Gerencia', 'CD', 'SKU', 'BPS', 'Label'], [[0, [null, 'X', 'AV12', 2511, 'Poker', 'Imperdonable']]]],
    ['Focos SAI', ['SKU', 'Focos SAI'], [[0, [2511, 'SI SAI']]]],
  ]);
  const zltic = { tipo: 'transitos', version: 1, fecha: [X], cd: [0], cds: ['Valledupar'], centro: [0], centros: ['AV12'], material: [0], materiales: ['2511|'], hl: [50] } as const;
  const r = calcularZexiSap(sap([
    { libre: 1000, inControl: 30, bloqueado1: 3, total: 1033 },
    { alm: 'AV03', libre: 60, um: 'L' },
    { centro: 'AV13', material: '3617', alm: 'AV01', libre: 100 },
    { centro: 'AV13', material: '9999', descripcion: 'Nueva Pet 1.5LX 6', alm: 'AV01', libre: 10 },
    { centro: 'ZZ99', material: '2511', libre: 5 },
  ]), { guardado: g, tablas: t, zltic: zltic as never, jefa: {} });
  const f = filasInventario(r.lectura.columnas);
  assert.equal(f.length, 4, 'el centro que no es de la regional no se guarda');
  assert.deepEqual(r.fuera, [{ centro: 'ZZ99', filas: 1 }]);
  assert.deepEqual(f.map(x => x.cd), ['Valledupar', 'Valledupar', 'Corozal', 'Corozal']);
  assert.ok(Math.abs(f[0].piso - 1000 * 330 / 100000) < 1e-9 && Math.abs(f[0].calidad - 30 * 330 / 100000) < 1e-9, 'PT Piso y Calidad = unidades × CC ÷ 100.000');
  assert.equal(f[1].zexi.brr, 30);
  assert.ok(Math.abs(f[1].piso - (60 / 30) * 330 / 100000) < 1e-9, 'en litros, ÷ 30');
  assert.deepEqual(f.map(x => x.transitos), [50, 0, 0, 0], 'Tránsitos (ZLTIC) solo en almacenes 01 y 28');
  assert.deepEqual(f.map(x => x.tms), [0, 7, 8, 0], 'TMS si la fila de abajo (aunque sea de otro producto) es de un almacén 01, como la fórmula del Excel');
  assert.deepEqual(f.map(x => x.zexi.frcW), [120, 120, 36, 0]);
  assert.ok(Math.abs(f[0].frc - 20) < 1e-9 && Math.abs(f[2].frc - 6) < 1e-9, 'FRC = FRC W × 1/6, el reparto de la semana guardada');
  assert.deepEqual([f[0].safety, f[0].maximo, f[2].safety], [3.5, 11, 0]);
  assert.deepEqual([f[0].noShow, f[0].noShowMtd], [4, 4], 'No Show del mes del día (diciembre)');
  assert.deepEqual([f[0].tmsD1, f[0].zexi.bajasYtd, f[2].zexi.bajasYtd], [3, null, 6], 'Bajas YTD con «-» queda vacía, como en el Excel');
  assert.deepEqual([f[0].portafolio, f[2].portafolio, f[0].zexi.focosSai, f[2].zexi.focosSai], ['Imperdonable', '', 'SI SAI', '0']);
  assert.deepEqual([f[0].capacidad, f[0].zexi.capacidadZexi, f[2].capacidad, f[2].zexi.capacidadZexi], [60000, 55000, 40000, 0]);
  assert.deepEqual(r.nuevos, [{ material: '9999', descripcion: 'Nueva Pet 1.5LX 6', de: 'descripcion' }]);
  assert.ok(Math.abs(f[3].piso - 10 * 1500 / 100000) < 1e-9, 'el producto nuevo toma el CC de su descripción (1.5L = 1500)');
  assert.deepEqual(r.dias.map(x => [x.zltic, x.tms, x.frcW]), [['hoja', 'hoja', 'hoja']]);
});

test('las tablas de la jefa van antes que la hoja Tránsitos guardada', () => {
  const X = d('2026-12-04');
  const g = guardado([[d('2026-12-01'), 'AV12', 'Valledupar', '2511', 'AV01', 330, 10, 60]]);
  const foto = (tipo: ColumnasComplemento['tipo'], dia: number, clave: string, valor: number): ColumnasComplemento => ({ tipo, version: 1, fecha: [dia], clave: [clave], valor: [valor] });
  const r = calcularZexiSap(sap([{ libre: 10 }, { libre: 1 }]), {
    guardado: g, tablas: null, zltic: null,
    jefa: { zltic: foto('zltic', X, 'AV122511', 70), tms_cd: foto('tms_cd', X, 'AV122511', 9), frc_semanal: foto('frc_semanal', d('2026-11-30'), 'AV12251149', 300) },
  });
  const f = filasInventario(r.lectura.columnas);
  assert.deepEqual([f[0].transitos, f[0].tms, f[0].zexi.frcW], [70, 9, 300]);
  assert.ok(Math.abs(f[0].frc - 50) < 1e-9);
  assert.deepEqual(r.dias.map(x => [x.zltic, x.tms, x.frcW]), [['jefa', 'jefa', 'jefa']]);
});

test('peso del FRC del día: el del mismo día de la semana, o el parejo si la semana se repartió parejo', () => {
  const fila = (fecha: number, frc: number, frcW: number) => ({ fecha, frc, zexi: { frcW } });
  // Semana 48 (23 al 28 de noviembre): lunes 13 %, martes 17 %…; semana 49: 1/6 parejo.
  const s48 = [0.13, 0.17, 0.17, 0.18, 0.18, 0.15].map((p, i) => fila(d('2026-11-23') + i, 100 * p, 100));
  const peso = pesosFrc([...s48, fila(d('2026-11-30'), 10, 60), fila(d('2026-12-01'), 10, 60)]);
  assert.ok(Math.abs(peso(d('2026-12-04'))! - 1 / 6) < 1e-9, 'la semana 49 va pareja');
  const anterior = pesosFrc(s48);
  assert.ok(Math.abs(anterior(d('2026-12-02'))! - 0.17) < 1e-9, 'sin días de su semana: el del miércoles anterior');
  const igual = pesosFrc([...s48, fila(d('2026-11-30'), 13, 100)]);
  assert.ok(Math.abs(igual(d('2026-12-03'))! - 0.18) < 1e-9, 'la semana repite el reparto anterior: el del jueves');
  assert.equal(pesosFrc([])(d('2026-12-03')), null);
});

test('al subir FRC Semanal, el FRC del día sigue al FRC W con su peso', () => {
  const D = d('2026-12-03');
  const g = guardado([[D, 'AV12', 'Valledupar', '2511', 'AV01', 330, 10, 60], [D, 'AV12', 'Valledupar', '3617', 'AV01', 330, 0, 0]]);
  const filas = filasInventario(g);
  aplicarComplementos(filas, { frc_semanal: { tipo: 'frc_semanal', version: 1, fecha: [d('2026-11-30'), d('2026-11-30')], clave: ['AV12251149', 'AV12361749'], valor: [120, 30] } });
  assert.deepEqual(filas.map(f => f.zexi.frcW), [120, 30]);
  assert.ok(Math.abs(filas[0].frc - 20) < 1e-9 && Math.abs(filas[1].frc - 5) < 1e-9, 'misma proporción; y el que no tenía FRC W toma el peso del día');
});

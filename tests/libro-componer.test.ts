import assert from 'node:assert/strict';
import test from 'node:test';
import { componerHoja, registrosDeRango } from '../src/shared/libro-componer.ts';
import type { DatosDia } from '../src/shared/libro-componer.ts';
import type { HojaLibro, TablaDinamica } from '../src/shared/libro-excel.ts';

const hoja = (h: Partial<HojaLibro>): HojaLibro => ({
  nombre: 'Hoja', oculta: false, zoom: 100, cuadricula: true, anchos: {}, anchoBase: 64, altos: {}, altoBase: 20, columnasOcultas: [], filasOcultas: [],
  filasFijas: 0, columnasFijas: 0, combinadas: [], filas: [], formulas: {}, tablas: [], segmentaciones: [], condicionales: [], ultimaFila: 0, ultimaColumna: 0, ...h,
});
// Una tabla dinámica tabular en A1: Destino → suma de Hectolitros, ordenada por valor de mayor a menor.
const tabla: TablaDinamica = {
  nombre: 'Tabla1', origen: 'DATA', rangoOrigen: '', fila: 0, col: 0, filas: 6, cols: 2, filtros: [], camposFila: ['Destino'], camposColumna: [],
  valores: [{ nombre: 'Suma de HL', campo: 'HL', funcion: 'sum' }], ocultos: {}, orden: { Destino: { sentido: 'descending', porValor: true } }, subtotales: [],
  elementos: { Destino: ['Corozal', 'Montería', 'Cúcuta'] }, titulos: {}, repetir: [], totalFilas: true, totalColumnas: true, tituloValores: 'Valores', tituloTotal: null, estilo: '', recalcular: true,
};
const dia = (registros: DatosDia['registros']): DatosDia => ({ dia: 46366, data: [], registros, vttp: null, elegidos: new Map(), atras: null });

test('recalcula la tabla en su lugar y mueve con su rótulo la columna pegada que busca en otro archivo', () => {
  // En el archivo: Corozal 5, Montería 3, Cúcuta 1; en C, un BUSCARV del destino (Corozal → 10, Montería → 20, Cúcuta → 30).
  const h = hoja({
    tablas: [tabla],
    filas: [[0, ['Suma de HL'], [0]], [1, ['Destino', 'Total'], [0, 0]], [2, ['Corozal', 5, 10], [0, 0, 0]], [3, ['Montería', 3, 20], [0, 0, 0]], [4, ['Cúcuta', 1, 30], [0, 0, 0]], [5, ['Total general', 9], [0, 0]]],
    buscarv: { '2,2': { ref: 0, rango: null, col: 2, siError: 0 }, '3,2': { ref: 0, rango: null, col: 2, siError: 0 }, '4,2': { ref: 0, rango: null, col: 2, siError: 0 } },
    ultimaFila: 5, ultimaColumna: 2,
  });
  // El día: Cúcuta pasa a ser el mayor y Montería no tiene viajes.
  const c = componerHoja({ estilos: [{}], filtros: [] }, h, dia([{ Destino: 'Cúcuta', HL: 8 }, { Destino: 'Corozal', HL: 2 }]), () => undefined);
  const valores = new Map(c.hoja.filas.map(f => [f[0], f[1]]));
  // El título y el encabezado de la tabla tabular, luego el cuerpo ordenado por valor y el total.
  const cuerpo = [...valores.values()].map(v => [v[0], v[1], v[2] ?? null]);
  assert.deepEqual(cuerpo.slice(-3), [['Cúcuta', 8, 30], ['Corozal', 2, 10], ['Total general', 10, null]]);
  assert.equal(c.zonas.length, 1);
});

test('en DATA quedan en amarillo los viajes de meses anteriores al del día; los que traen otro color lo conservan', () => {
  // Estilos: 0 normal, 1 con formato y sin relleno, 2 rojo.
  const estilos = [{}, { formato: 'dd/mm/yyyy' }, { fondo: '#FF0000', texto: '#FFFFFF' }];
  const fila = (f: number, salida: number | null, estilo: number): HojaLibro['filas'][number] => [f, ['AV392222', 2222, 'Pony', 8922240001, salida, ...Array(12).fill('x')], Array(17).fill(estilo)];
  const data = [fila(1, 45168, 2), fila(2, 46346, 1), fila(3, 46356, 0), fila(4, 46357, 1), fila(5, 46376, 1), fila(6, null, 1)]; // 2023, 20/11, 30/11, 01/12, 20/12 y sin fecha
  const c = componerHoja({ estilos, filtros: [] }, hoja({ nombre: 'DATA', filas: [[0, ['Llave'], [0]]] }), { ...dia([]), dia: 46377, data }, () => undefined);
  const fondos = (f: number) => c.hoja.filas.find(x => x[0] === f)![2].map(s => c.estilos[s].fondo ?? '');
  assert.deepEqual([1, 2, 3, 4, 5, 6].map(f => fondos(f)[1]), ['#FF0000', '#FFFF00', '#FFFF00', '', '', '']);
  assert.deepEqual(fondos(2), ['', ...Array(15).fill('#FFFF00'), ''], 'de Material a Placa, como en el Excel');
  assert.equal(c.estilos[c.hoja.filas.find(x => x[0] === 2)![2][4]].formato, 'dd/mm/yyyy', 'conserva el formato de la celda');
  assert.equal(estilos.length, 3, 'los estilos guardados no cambian');
  // En enero, los de diciembre también son de un mes anterior.
  const enero = componerHoja({ estilos, filtros: [] }, hoja({ nombre: 'DATA' }), { ...dia([]), dia: 46390, data }, () => undefined);
  assert.equal(enero.estilos[enero.hoja.filas.find(x => x[0] === 5)![2][1]].fondo, '#FFFF00');
});

test('lee los registros de un rango de la misma hoja (columnas enteras)', () => {
  const filas: HojaLibro['filas'] = [[0, [null, 'Entrega', 'Load'], []], [1, [null, 6110402579, 20722979], []], [2, [null, null, null], []], [3, [null, 8924492209, 0], []]];
  assert.deepEqual(registrosDeRango(filas, 'B:C'), [{ Entrega: 6110402579, Load: 20722979 }, { Entrega: 8924492209, Load: 0 }]);
});

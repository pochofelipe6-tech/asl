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

test('lee los registros de un rango de la misma hoja (columnas enteras)', () => {
  const filas: HojaLibro['filas'] = [[0, [null, 'Entrega', 'Load'], []], [1, [null, 6110402579, 20722979], []], [2, [null, null, null], []], [3, [null, 8924492209, 0], []]];
  assert.deepEqual(registrosDeRango(filas, 'B:C'), [{ Entrega: 6110402579, Load: 20722979 }, { Entrega: 8924492209, Load: 0 }]);
});

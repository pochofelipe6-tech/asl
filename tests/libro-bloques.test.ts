import { test } from 'node:test';
import assert from 'node:assert/strict';
import { bloquesDeHoja } from '../src/shared/libro-bloques.ts';
import type { HojaCompuesta } from '../src/shared/libro-componer.ts';
import type { FilaLibro, HojaLibro, TablaDinamica } from '../src/shared/libro-excel.ts';

const fila = (f: number, v: (string | number | null)[]): FilaLibro => [f, v, v.map(() => 0)];
const hoja = (filas: FilaLibro[], tablas: TablaDinamica[] = []): HojaLibro => ({
  nombre: 'Prueba', oculta: false, zoom: 100, cuadricula: false, anchos: {}, anchoBase: 64, altos: {}, altoBase: 20,
  columnasOcultas: [], filasOcultas: [], filasFijas: 0, columnasFijas: 0, combinadas: [], filas, formulas: {},
  tablas, segmentaciones: [], condicionales: [], ultimaFila: 30, ultimaColumna: 10,
});
const tabla = (o: Partial<TablaDinamica>): TablaDinamica => ({
  nombre: 'TD1', origen: 'DATA', rangoOrigen: 'A:B', fila: 3, col: 0, filas: 5, cols: 2, filtros: [], camposFila: ['Destino'], camposColumna: [],
  valores: [{ nombre: 'Hl', campo: 'Hl', funcion: 'sum' }], ocultos: {}, orden: {}, subtotales: [], elementos: {}, titulos: {}, repetir: [],
  totalFilas: true, totalColumnas: false, tituloValores: 'Valores', tituloTotal: null, estilo: '', recalcular: false, ...o,
});

test('Bloques: tabla dinámica con su columna pegada, título suelto y tabla de celdas con encabezado', () => {
  const t = tabla({ filtros: [{ campo: 'Mes', elemento: null }] });
  const h = hoja([
    fila(0, ['Tránsitos Regional Norte']),
    fila(1, ['Mes', '(Varios elementos)']),
    fila(3, ['Hl']),
    fila(4, ['Destino', 'Total', 'Prioridad', null, null, 'Llave', 'Días']),
    fila(5, ['Corozal', 10, 'Alta', null, null, 'A1', 3]),
    fila(6, ['Total Corozal', 10, null, null, null, 'A2', 4]),
    fila(7, ['Total general', 10]),
  ], [t]);
  const c: HojaCompuesta = { hoja: h, estilos: [{}], zonas: [], tablas: [] };
  const b = bloquesDeHoja(c);
  const td = b.find(x => x.tipo === 'tabla')!;
  assert.deepEqual([td.f1, td.c1, td.f2, td.c2], [1, 0, 7, 2], 'la tabla llega hasta su columna pegada (C)');
  assert.deepEqual(td.filas.map(x => x.tipo), ['pagina', 'titulo', 'encabezado', 'cuerpo', 'subtotal', 'total']);
  const titulo = b.find(x => x.tipo === 'celdas' && x.f1 === 0)!;
  assert.deepEqual([titulo.c1, titulo.c2, titulo.filas.length], [0, 0, 1]);
  const lista = b.find(x => x.tipo === 'celdas' && x.c1 === 5)!;
  assert.deepEqual([lista.f1, lista.f2, lista.columnas], [4, 6, [5, 6]]);
  assert.deepEqual(lista.filas.map(x => x.tipo), ['encabezado', 'cuerpo', 'cuerpo']);
  assert.equal(b[0], titulo, 'en orden de lectura');
});

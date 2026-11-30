// Las hojas del Excel «Inventario Regional Norte H2 2026» que se replican en el módulo de inventario, en el orden de
// sus pestañas (Ocupación se dibuja aparte, en src/client/inventario.ts). Cada definición sale de leer la hoja: sus
// tablas dinámicas, filtros, segmentadores, colores y formato condicional.
import type { HojaInventario } from './hojas-inventario.ts';
import type { Dato } from './pivote.ts';

export const HOJAS: readonly HojaInventario[] = [];

/** Filtros que tiene puestos el Excel hoy en cada hoja (o «hoja|tabla»), para comparar lo que muestra la app con él. */
export const ESTADO_EXCEL: Readonly<Record<string, Readonly<Record<string, readonly Dato[]>>>> = {};

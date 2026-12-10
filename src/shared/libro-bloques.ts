// Las tablas de una hoja del libro de la jefa, para verlas con el diseño de tablas de la app (una tarjeta por tabla) en
// lugar de la cuadrícula de Excel: cada tabla dinámica con sus filtros de página y las columnas pegadas a su derecha
// (BUSCARV de cada fila), la DATA, el VTTP de SAP y los grupos de celdas que ella llena a mano (separados por filas o
// columnas vacías). Cada fila dice qué es (encabezado, cuerpo, subtotal, total) para pintarla como en la app.
import type { HojaCompuesta } from './libro-componer';
import type { TablaDinamica, ValorLibro } from './libro-excel';

export type TipoFilaBloque = 'pagina' | 'titulo' | 'encabezado' | 'cuerpo' | 'subtotal' | 'total';
export interface Bloque {
  tipo: 'tabla' | 'data' | 'vttp' | 'celdas';
  /** El nombre de la tabla dinámica (o DATA, VTTP). */
  nombre: string;
  tabla?: TablaDinamica;
  /** Rango de la hoja (desde 0), con los filtros de página. */
  f1: number; c1: number; f2: number; c2: number;
  /** Las columnas que se ven (sin las ocultas), en orden. */
  columnas: number[];
  filas: { f: number; tipo: TipoFilaBloque }[];
}

const vacio = (v: ValorLibro | undefined) => v === null || v === undefined || v === '';
const MAX_PEGADAS = 12, MISMA_LINEA = 6;

export function bloquesDeHoja(c: HojaCompuesta): Bloque[] {
  const h = c.hoja;
  const filas = new Map(h.filas.map(f => [f[0], f[1]]));
  const valor = (f: number, col: number) => filas.get(f)?.[col] ?? null;
  const ocultasC = new Set(h.columnasOcultas), ocultasF = new Set(h.filasOcultas);
  const columnasDe = (c1: number, c2: number) => { const r: number[] = []; for (let x = c1; x <= c2; x++) if (!ocultasC.has(x)) r.push(x); return r; };
  const bloques: Bloque[] = [];

  // Tablas dinámicas: las que recalcula la app, con las filas que calculó; las demás, como están en su archivo.
  const tablas = h.tablas.map(t => {
    const calc = c.tablas.find(x => x.tabla === t || x.tabla.nombre === t.nombre)?.calculada;
    let lista: Bloque['filas'];
    let c2: number;
    if (calc) {
      lista = calc.filas.flatMap((x, i) => (x.tipo === 'vacia' ? [] : [{ f: calc.fila + i, tipo: x.tipo === 'primera' ? 'cuerpo' as const : x.tipo }]));
      c2 = calc.col + Math.max(1, ...calc.filas.map(x => x.celdas.length)) - 1;
    } else {
      lista = [];
      const f0 = t.fila - (t.filtros.length ? t.filtros.length + 1 : 0);
      for (let i = 0; i < t.filtros.length; i++) lista.push({ f: f0 + i, tipo: 'pagina' });
      // Como las calcula la app: una fila de título (lo que suma o «Valores») y la de los encabezados.
      const cabeza = 2;
      const rotulos = Math.max(1, t.camposFila.length);
      for (let f = t.fila; f < t.fila + t.filas; f++) {
        const k = f - t.fila;
        let tipo: TipoFilaBloque = k < cabeza - 1 ? 'titulo' : k === cabeza - 1 ? 'encabezado' : t.totalFilas && f === t.fila + t.filas - 1 ? 'total' : 'cuerpo';
        if (tipo === 'cuerpo') for (let x = t.col; x < t.col + rotulos; x++) { const v = valor(f, x); if (typeof v === 'string' && /^total\b/i.test(v.trim())) { tipo = 'subtotal'; break; } }
        lista.push({ f, tipo });
      }
      c2 = t.col + t.cols - 1;
    }
    const f1 = Math.min(...lista.map(x => x.f)), f2 = Math.max(...lista.map(x => x.f));
    return { t, lista, f1, c1: calc?.col ?? t.col, f2, c2 };
  });
  for (const x of tablas) {
    // Las columnas pegadas a la derecha (fórmulas de cada fila de la tabla), hasta una columna vacía u otra tabla.
    const cuerpo = x.lista.filter(y => y.tipo !== 'pagina').map(y => y.f);
    const deOtra = (col: number) => tablas.some(o => o !== x && col >= o.c1 && col <= o.c2 && o.f1 <= x.f2 && o.f2 >= x.f1);
    let c2 = x.c2;
    for (let col = x.c2 + 1; col <= x.c2 + MAX_PEGADAS; col++) {
      if (deOtra(col)) break;
      if (ocultasC.has(col)) continue;
      if (!cuerpo.some(f => !vacio(valor(f, col)))) break;
      c2 = col;
    }
    bloques.push({ tipo: 'tabla', nombre: x.t.nombre, tabla: x.t, f1: x.f1, c1: x.c1, f2: x.f2, c2, columnas: columnasDe(x.c1, c2), filas: x.lista.filter(y => !ocultasF.has(y.f)) });
  }

  // DATA y el VTTP de SAP (con su fila de títulos).
  for (const z of c.zonas) {
    if (z.tipo === 'tabla') continue;
    let c2 = z.c2;
    if (z.tipo === 'data') { const t = filas.get(0) ?? []; for (let col = c2 + 1; col < t.length; col++) if (!vacio(t[col])) c2 = col; }
    const lista: Bloque['filas'] = [{ f: 0, tipo: 'encabezado' }];
    for (let f = Math.max(1, z.f1); f <= z.f2; f++) if (!ocultasF.has(f)) lista.push({ f, tipo: 'cuerpo' });
    bloques.push({ tipo: z.tipo, nombre: z.nombre, f1: 0, c1: z.c1, f2: z.f2, c2, columnas: columnasDe(z.c1, c2), filas: lista });
  }

  // Lo demás: grupos de celdas con algo, separados por columnas o filas vacías.
  const tomada = (f: number, col: number) => bloques.some(b => f >= b.f1 && f <= b.f2 && col >= b.c1 && col <= b.c2);
  const libres = new Map<number, number[]>();
  for (const [f, v] of filas) {
    if (ocultasF.has(f)) continue;
    for (let col = 0; col < v.length; col++) if (!vacio(v[col]) && !ocultasC.has(col) && !tomada(f, col)) { let l = libres.get(f); if (!l) libres.set(f, (l = [])); l.push(col); }
  }
  /** Parte una lista ordenada donde hay un hueco visible (algo que no está ni oculto en medio). */
  const partir = (xs: number[], ocultos: Set<number>) => {
    const grupos: number[][] = [];
    for (const x of xs) {
      const g = grupos[grupos.length - 1];
      const anterior = g?.[g.length - 1];
      let seguido = anterior !== undefined;
      if (anterior !== undefined) for (let k = anterior + 1; k < x; k++) if (!ocultos.has(k)) { seguido = false; break; }
      if (seguido) g!.push(x); else grupos.push([x]);
    }
    return grupos;
  };
  const todasCols = [...new Set([...libres.values()].flat())].sort((a, b) => a - b);
  for (const banda of partir(todasCols, ocultasC)) {
    const enBanda = new Set(banda);
    const filasBanda = [...libres].filter(([, cs]) => cs.some(x => enBanda.has(x))).map(([f]) => f).sort((a, b) => a - b);
    for (const tramo of partir(filasBanda, ocultasF)) {
      const colsTramo = [...new Set(tramo.flatMap(f => libres.get(f)!.filter(x => enBanda.has(x))))].sort((a, b) => a - b);
      for (const cols of partir(colsTramo, ocultasC)) {
        const dentro = new Set(cols);
        const conAlgo = tramo.filter(f => libres.get(f)!.some(x => dentro.has(x)));
        if (!conAlgo.length) continue;
        const f1 = conAlgo[0], f2 = conAlgo[conAlgo.length - 1], c1 = cols[0], c2 = cols[cols.length - 1];
        const lista: Bloque['filas'] = [];
        for (let f = f1; f <= f2; f++) if (!ocultasF.has(f)) lista.push({ f, tipo: 'cuerpo' });
        // La fila de títulos: una de las 3 primeras con solo texto en al menos la mitad de las columnas (en una sola
        // columna, si debajo hay cifras). Lo de arriba (p. ej. promedios sobre la tabla) va como título.
        for (let i = 0; i < Math.min(3, lista.length - 1); i++) {
          const vs = cols.map(x => valor(lista[i].f, x)).filter(v => !vacio(v));
          const debajo = lista.slice(i + 1).some(y => cols.some(x => typeof valor(y.f, x) === 'number'));
          const esTitulo = vs.length > 0 && vs.every(v => typeof v === 'string') && (cols.length === 1 ? debajo : vs.length >= Math.max(2, Math.ceil(cols.length / 2)));
          if (!esTitulo) continue;
          for (let k = 0; k < i; k++) lista[k].tipo = 'titulo';
          lista[i].tipo = 'encabezado';
          break;
        }
        bloques.push({ tipo: 'celdas', nombre: '', f1, c1, f2, c2, columnas: columnasDe(c1, c2), filas: lista });
      }
    }
  }

  // Orden de lectura: por renglones de la hoja (las tablas que empiezan casi a la misma altura van de izquierda a derecha).
  bloques.sort((a, b) => a.f1 - b.f1 || a.c1 - b.c1);
  const lineas: Bloque[][] = [];
  for (const b of bloques) {
    const l = lineas[lineas.length - 1];
    if (l && b.f1 <= l[0].f1 + MISMA_LINEA) l.push(b); else lineas.push([b]);
  }
  return lineas.flatMap(l => l.sort((a, b) => a.c1 - b.c1));
}

// Dibuja las hojas del Excel «Inventario Regional Norte» (OS, Seg Día, Regional, Inventarios…) como en el Excel: cada
// tabla dinámica con su diseño (tabular, compacto o esquema), subtotales, total, colores, formato de número, columnas
// ocultas y formato condicional, sobre la tabla con flechas (hoja-excel.ts). Cálculo: src/shared/pivote.ts; filas que
// se ven: src/shared/hojas-inventario-texto.ts (lo mismo que se compara contra el Excel); definición de cada hoja:
// src/shared/hojas-inventario-definiciones.ts.
import { calcularPivote, normal } from '../shared/pivote';
import type { Dato } from '../shared/pivote';
import { configTabla } from '../shared/hojas-inventario';
import type { Estilo, HojaInventario, TablaHoja } from '../shared/hojas-inventario';
import { textoCelda, vistaTabla } from '../shared/hojas-inventario-texto';
import type { FilaVista } from '../shared/hojas-inventario-texto';
import type { FilaInventario } from '../shared/inventario';
import { formatoExcel } from '../shared/formato-excel';
import { crear } from './inventario-comun';
import { hojaExcel } from './hoja-excel';
import type { ColumnaHoja, EstiloCelda } from './hoja-excel';

/** Colores del semáforo del Excel (los mismos de la hoja Ocupación). */
export const SEMAFORO = { verde: '#5b9f86', amarillo: '#ecc17e', rojo: '#e0552f' } as const;
const comparar = (a: number, op: string, b: number) => (op === '<' ? a < b : op === '<=' ? a <= b : op === '>' ? a > b : op === '>=' ? a >= b : op === '=' ? a === b : a !== b);
const FORMATO_ENTERO = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-';

/** Una tabla dinámica de la hoja, lista para poner en la página. */
export function tablaDinamica(t: TablaHoja, datos: readonly FilaInventario[], filtros: Readonly<Record<string, readonly Dato[]>>): HTMLElement {
  const v = vistaTabla(t, calcularPivote(datos, configTabla(t, filtros)));
  const ocultas = new Set((t.ocultas ?? []).map(normal));
  const anchos = t.anchos ?? [];
  const anchoEtiqueta = (i: number) => anchos[i] ?? (/descrip/i.test(t.filas[i] ?? '') ? 34 : /llave/i.test(t.filas[i] ?? '') ? 12 : /material|fecha/i.test(t.filas[i] ?? '') ? 11 : 14);
  const estiloFila = (f: FilaVista): EstiloCelda | undefined => (f.tipo === 'subtotal' ? t.estilos.subtotal ?? { negrita: true } : f.tipo === 'grupo' ? { negrita: true, ...(t.estilos.subtotal ?? {}) } : t.estilos.filas);
  // Formato condicional. Una regla vale para todas las columnas de su valor (en la hoja Nativa, una por fecha) y la
  // primera que se cumple gana (el orden de la lista es la prioridad del Excel).
  const esDe = (ci: number, nombre: string) => normal(v.valores[ci].tituloValor) === normal(nombre) || normal(v.valores[ci].campo) === normal(nombre);
  const columnaDe = (ci: number, nombre: string) => {
    // Otra columna de la misma fila (p. ej. Safety Stock): la del mismo ítem de columna si hay campo de columnas.
    const grupo = Math.floor(v.valores[ci].indice / Math.max(1, t.valores.length));
    return v.valores.find(c => (normal(c.tituloValor) === normal(nombre) || normal(c.campo) === normal(nombre)) && Math.floor(c.indice / Math.max(1, t.valores.length)) === grupo)
      ?? v.valores.find(c => normal(c.tituloValor) === normal(nombre) || normal(c.campo) === normal(nombre));
  };
  const estiloCondicional = (f: FilaVista, ci: number): Estilo | undefined => {
    for (const regla of t.condicional ?? []) {
      if (regla.tipo === 'comparar' && esDe(ci, regla.columna) && !(regla.soloFilas && f.tipo !== 'hoja')) {
        const x = f.celdas[v.valores[ci].indice];
        const otro = typeof regla.con === 'number' ? regla.con : f.celdas[columnaDe(ci, regla.con)?.indice ?? -1];
        if (typeof x === 'number' && typeof otro === 'number' && comparar(x, regla.operador, otro)) return regla.estilo;
      }
      if (regla.tipo === 'cero' && esDe(ci, regla.columna)) {
        const x = f.celdas[v.valores[ci].indice];
        if (x === null || x === 0) return regla.estilo;
      }
    }
    return undefined;
  };
  const semaforo = (f: FilaVista, ci: number): string | undefined => {
    for (const regla of t.condicional ?? []) {
      if (regla.tipo !== 'semaforo' || !esDe(ci, regla.columna)) continue;
      const x = f.celdas[v.valores[ci].indice];
      if (typeof x !== 'number') return undefined;
      const nivel = x >= regla.limites[1] ? 2 : x >= regla.limites[0] ? 1 : 0;
      return [SEMAFORO.verde, SEMAFORO.amarillo, SEMAFORO.rojo][regla.invertido ? 2 - nivel : nivel];
    }
    return undefined;
  };
  const etiquetaCondicional = (f: FilaVista, i: number): Estilo | undefined => {
    for (const regla of t.condicional ?? []) {
      if (regla.tipo === 'etiqueta' && !v.compacto && normal(t.filas[i]) === normal(regla.campo) && regla.valores.includes((f.etiquetas[i] ?? '').trim())) return regla.estilo;
    }
    return undefined;
  };
  const columnas: ColumnaHoja<FilaVista>[] = [
    ...v.titulosEtiquetas.map((titulo, i) => ({
      titulo, ancho: v.compacto ? Math.max(24, ...t.filas.map((_, k) => anchoEtiqueta(k))) : anchoEtiqueta(i),
      cabeza: t.estilos.encabezado, alinear: 'izquierda' as const,
      valor: (f: FilaVista) => f.etiquetas[i] ?? '',
      celda: (f: FilaVista) => { const e = etiquetaCondicional(f, i); const base = estiloFila(f); return e ? { ...base, ...e } : base; },
      oculta: !v.compacto && ocultas.has(normal(titulo)),
    })),
    ...v.valores.map((c, ci) => ({
      titulo: c.titulo, ancho: anchos[v.nEtiquetas + ci] ?? Math.max(9, Math.min(16, c.titulo.trim().length + 2)),
      cabeza: t.estilos.encabezado, alinear: 'derecha' as const,
      valor: (f: FilaVista) => textoCelda(f.celdas[c.indice], c.formato),
      celda: (f: FilaVista) => { const e = estiloCondicional(f, ci); const base = estiloFila(f); return e ? { ...base, ...e } : base; },
      icono: (f: FilaVista) => semaforo(f, ci),
      oculta: !t.columna && ocultas.has(normal(c.tituloValor)),
    })),
  ];
  // Columnas de fórmula al lado de la tabla (como en el Excel): capacidad y ocupación del CD de la fila, y la variación
  // del PT Piso contra la fila de arriba.
  const capacidadCd = new Map<string, number>();
  for (const f of datos) if (f.capacidad > (capacidadCd.get(f.cd) ?? 0)) capacidadCd.set(f.cd, f.capacidad);
  const iCd = t.filas.indexOf('CD');
  const cdDe = (f: FilaVista) => { if (iCd < 0) return ''; for (let k = v.filas.indexOf(f); k >= 0; k--) { const x = v.filas[k].etiquetas[iCd]; if (x) return x; } return ''; };
  const totalHl = v.valores.find(c => normal(c.campo) === 'total hl');
  const piso = v.valores.find(c => normal(c.campo) === 'pt piso');
  for (const extra of t.extras ?? []) {
    if (extra === 'capacidad') columnas.push({ titulo: 'Capacidad ', ancho: 11.3, cabeza: t.estilos.encabezado, alinear: 'derecha', valor: f => (f.tipo === 'hoja' && capacidadCd.has(cdDe(f)) ? formatoExcel(capacidadCd.get(cdDe(f))!, FORMATO_ENTERO) : '') });
    if (extra === 'ocupacion') {
      const ocupacion = (f: FilaVista) => { const cap = capacidadCd.get(cdDe(f)); const x = totalHl ? f.celdas[totalHl.indice] : null; return f.tipo === 'hoja' && cap && typeof x === 'number' ? x / cap : null; };
      columnas.push({
        titulo: 'Ocupación', ancho: 11.4, cabeza: t.estilos.encabezado, alinear: 'derecha',
        valor: f => { const o = ocupacion(f); return o === null ? '' : formatoExcel(o, '0%'); },
        icono: f => { const o = ocupacion(f); return o === null ? undefined : o >= 0.9 ? SEMAFORO.rojo : o >= 0.85 ? SEMAFORO.amarillo : SEMAFORO.verde; },
      });
    }
    if (extra === 'variacionPiso' && piso) {
      columnas.push({
        titulo: 'Variación', ancho: 10, cabeza: t.estilos.encabezado, alinear: 'derecha',
        valor: f => {
          const k = v.filas.indexOf(f);
          const antes = k > 0 ? v.filas[k - 1].celdas[piso.indice] : null, ahora = f.celdas[piso.indice];
          return typeof antes === 'number' && typeof ahora === 'number' ? formatoExcel(antes - ahora, FORMATO_ENTERO) : '';
        },
      });
    }
  }
  const visibles = columnas.filter(c => !(c as { oculta?: boolean }).oculta);
  const indices = visibles.map(c => columnas.indexOf(c));
  const totalTextos = v.total ? [...v.titulosEtiquetas.map((_, i) => (i === 0 ? t.totalTitulo ?? 'Total general' : '')), ...v.valores.map(c => textoCelda(v.total![c.indice], c.formato)), ...(t.extras ?? []).map(() => '')] : null;
  const pie = totalTextos ? { valores: indices.map(i => totalTextos[i] ?? ''), estilo: t.estilos.total ?? { negrita: true } } : undefined;
  const seccion = crear('section', 'cd-bloque in-tabla-hoja');
  seccion.setAttribute('aria-label', t.titulo ?? t.nombre);
  if (t.titulo) { const cabeza = crear('div', 'cd-bloque-cabeza'); cabeza.append(crear('h4', undefined, t.titulo)); seccion.append(cabeza); }
  const fijas = indices.filter(i => i < v.nEtiquetas).length;
  seccion.append(hojaExcel<FilaVista>({ titulo: t.titulo ?? t.nombre, columnas: visibles, filas: v.filas, pie, letras: false, fijas, clase: 'xl-dinamica', vacia: 'Sin datos con estos filtros.' }));
  return seccion;
}

/** Todas las tablas de la hoja, una al lado de la otra cuando caben (como en el Excel). */
export function pintarHojaInventario(destino: HTMLElement, hoja: HojaInventario, datos: readonly FilaInventario[], filtros: Readonly<Record<string, readonly Dato[]>>) {
  destino.replaceChildren(...hoja.tablas.map(t => tablaDinamica(t, datos, filtros)));
}

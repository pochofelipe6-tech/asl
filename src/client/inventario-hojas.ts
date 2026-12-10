// Dibuja las hojas del Excel «Inventario Regional Norte» (OS, Seg Día, Regional, Inventarios…) como en el Excel: cada
// tabla dinámica con su diseño (tabular, compacto o esquema), subtotales, total, colores, formato de número, columnas
// ocultas y formato condicional, sobre la tabla con flechas (hoja-excel.ts). Cálculo: src/shared/pivote.ts; filas que
// se ven: src/shared/hojas-inventario-texto.ts (lo mismo que se compara contra el Excel); definición de cada hoja:
// src/shared/hojas-inventario-definiciones.ts.
import { calcularPivote, normal } from '../shared/pivote';
import type { Dato } from '../shared/pivote';
import { configTabla } from '../shared/hojas-inventario';
import type { Estilo, HojaInventario, TablaFija, TablaHoja } from '../shared/hojas-inventario';
import { textoCelda, vistaTabla } from '../shared/hojas-inventario-texto';
import type { FilaVista } from '../shared/hojas-inventario-texto';
import type { FilaInventario } from '../shared/inventario';
import { formatoExcel } from '../shared/formato-excel';
import { crear } from './inventario-comun';
import { calcularExtras, tituloExtra } from '../shared/hojas-inventario-extras';
import type { AyudaExtras } from '../shared/hojas-inventario-extras';
import { hojaExcel } from './hoja-excel';
import type { ColumnaHoja, EstiloCelda } from './hoja-excel';

/** Colores del semáforo del Excel (los mismos de la hoja Ocupación). */
export const SEMAFORO = { verde: '#5b9f86', amarillo: '#ecc17e', rojo: '#e0552f' } as const;
const comparar = (a: number, op: string, b: number) => (op === '<' ? a < b : op === '<=' ? a <= b : op === '>' ? a > b : op === '>=' ? a >= b : op === '=' ? a === b : a !== b);
const FORMATO_ENTERO = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-';

/** Espacio para la tabla: el de su columna si la hoja va en dos columnas, o el ancho de la página. */
const espacio = (seccion: HTMLElement) => (seccion.parentElement?.classList.contains('in-varias') ? seccion.clientWidth : seccion.parentElement?.clientWidth ?? 0);

/** Una tabla dinámica de la hoja, lista para poner en la página. */
export function tablaDinamica(t: TablaHoja, datos: readonly FilaInventario[], filtros: Readonly<Record<string, readonly Dato[]>>, ayuda?: Pick<AyudaExtras, 'buscar' | 'transitos'> & { barra?: boolean }): HTMLElement {
  const v = vistaTabla(t, calcularPivote(datos, configTabla(t, filtros)));
  const ocultas = new Set((t.ocultas ?? []).map(normal));
  const anchos = t.anchos ?? [];
  // Como mínimo, lo que mide el texto más largo de la columna (para que no se corten los nombres de los CD), hasta 40.
  const largo = (i: number) => Math.max((v.titulosEtiquetas[i] ?? '').trim().length, ...v.filas.map(f => (f.etiquetas[i] ?? '').trim().length));
  const anchoEtiqueta = (i: number) => Math.min(40, Math.max(anchos[i] ?? (/descrip/i.test(t.filas[i] ?? '') ? 34 : /llave/i.test(t.filas[i] ?? '') ? 12 : /material|fecha/i.test(t.filas[i] ?? '') ? 11 : 14), largo(i) + 2));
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
      titulo: c.titulo, ancho: Math.max(anchos[v.nEtiquetas + ci] ?? 9, Math.min(16, c.titulo.trim().length + 2)),
      cabeza: t.estilos.encabezado, alinear: 'derecha' as const,
      valor: (f: FilaVista) => textoCelda(f.celdas[c.indice], c.formato),
      celda: (f: FilaVista) => { const e = estiloCondicional(f, ci); const base = estiloFila(f); return e ? { ...base, ...e } : base; },
      icono: (f: FilaVista) => semaforo(f, ci),
      oculta: !t.columna && ocultas.has(normal(c.tituloValor)),
    })),
  ];
  // Columnas de fórmula al lado de la tabla (como en el Excel): las calcula src/shared/hojas-inventario-extras.ts (lo
  // mismo que se compara contra el Excel). Aquí se les da formato, colores y semáforo.
  const capacidadCd = new Map<string, number>();
  for (const f of datos) if (f.capacidad > (capacidadCd.get(f.cd) ?? 0)) capacidadCd.set(f.cd, f.capacidad);
  const extras = calcularExtras(t, v, {
    capacidad: cd => capacidadCd.get(cd) ?? null,
    buscar: (b, clave) => ayuda?.buscar(b, clave) ?? null,
    transitos: llave => ayuda?.transitos(llave) ?? null,
  });
  const posicion = new Map(v.filas.map((f, i) => [f, i]));
  const extraDe = (f: FilaVista, k: number) => extras[posicion.get(f) ?? -1]?.[k] ?? null;
  (t.extras ?? []).forEach((e, k) => {
    const titulo = tituloExtra(e);
    const copia = typeof e === 'string' && e.startsWith('copia:') ? v.valores.findIndex(c => c.tituloValor === e.slice(6)) : -1;
    const formato = e === 'ocupacion' ? '0%' : copia >= 0 ? v.valores[copia].formato : typeof e === 'object' && e.formato ? e.formato : FORMATO_ENTERO;
    // Colores del Excel para la columna (p. ej. Calidad > 1 en rojo y Tránsitos > 1 en verde en Llave TSO).
    const reglas = (t.condicional ?? []).filter(r => r.tipo === 'comparar' && r.columna === titulo && typeof r.con === 'number');
    columnas.push({
      titulo: copia >= 0 ? v.valores[copia].titulo : titulo, ancho: 10, cabeza: t.estilos.encabezado, alinear: 'derecha',
      valor: f => { const x = extraDe(f, k); return typeof x === 'number' ? formatoExcel(x, formato) : x ?? ''; },
      celda: f => {
        const base = estiloFila(f);
        if (copia >= 0) { const e2 = estiloCondicional(f, copia); return e2 ? { ...base, ...e2 } : base; }
        const x = extraDe(f, k);
        const regla = reglas.find(r => r.tipo === 'comparar' && typeof x === 'number' && comparar(x, r.operador, r.con as number));
        return regla && regla.tipo === 'comparar' ? { ...base, ...regla.estilo } : base;
      },
      icono: f => {
        if (copia >= 0) return semaforo(f, copia);
        if (e !== 'ocupacion') return undefined;
        const o = extraDe(f, k);
        return typeof o !== 'number' ? undefined : o >= 0.9 ? SEMAFORO.rojo : o >= 0.85 ? SEMAFORO.amarillo : SEMAFORO.verde;
      },
    });
  });
  const visibles = columnas.filter(c => !(c as { oculta?: boolean }).oculta);
  const indices = visibles.map(c => columnas.indexOf(c));
  const totalTextos = v.total ? [...v.titulosEtiquetas.map((_, i) => (i === 0 ? t.totalTitulo ?? 'Total general' : '')), ...v.valores.map(c => textoCelda(v.total![c.indice], c.formato)), ...(t.extras ?? []).map(() => '')] : null;
  // Cada columna tan ancha como lo que muestra (el título puede ir en dos renglones y partirse después de un «+»), para
  // ver la tabla completa sin correrla. La letra de la página es más ancha que la Calibri del Excel: un 20 % más por
  // carácter. Hasta 46 caracteres las de nombres y 18 las de cifras. El rótulo del total («Total general») no cuenta:
  // se sale sobre las celdas vacías de al lado, como en el Excel.
  columnas.forEach((c, k) => {
    c.titulo = c.titulo.replace(/\+(?!​)/g, '+​');
    let n = Math.max(4, ...c.titulo.trim().split(/[\s​]+/).map(p => p.length));
    for (const f of v.filas) n = Math.max(n, c.valor(f).length + (c.icono?.(f) ? 2 : 0));
    if (k > 0) n = Math.max(n, (totalTextos?.[k] ?? '').length);
    c.ancho = Math.min(k < v.nEtiquetas ? 46 : 18, n * 1.2 + 1.5);
  });
  const pie = totalTextos ? { valores: indices.map(i => totalTextos[i] ?? ''), estilo: t.estilos.total ?? { negrita: true } } : undefined;
  const seccion = crear('section', 'cd-bloque in-tabla-hoja');
  seccion.setAttribute('aria-label', t.titulo ?? t.nombre);
  if (t.titulo) { const cabeza = crear('div', 'cd-bloque-cabeza'); cabeza.append(crear('h4', undefined, t.titulo)); seccion.append(cabeza); }
  const fijas = indices.filter(i => i < v.nEtiquetas).length;
  // Si no cabe por poco en el ancho de la página, la tabla se achica entera para verla completa (encoger).
  seccion.append(hojaExcel<FilaVista>({ titulo: t.titulo ?? t.nombre, columnas: visibles, filas: v.filas, pie, letras: false, fijas, clase: 'xl-dinamica', vacia: 'Sin datos con estos filtros.', encoger: () => espacio(seccion), estirar: !!seccion.parentElement?.classList.contains('in-varias'), barra: ayuda?.barra }));
  return seccion;
}

/**
 * Una tabla que sale de otro archivo que el Excel no trae: tal como está guardada en la hoja (con sus filtros arriba),
 * sin cambiar con los segmentadores, como en el Excel, que tampoco la puede actualizar.
 */
export function tablaFija(f: TablaFija): HTMLElement {
  const seccion = crear('section', 'cd-bloque in-tabla-hoja in-tabla-fija');
  seccion.setAttribute('aria-label', `Tabla ${f.nombre}, guardada en el Excel`);
  const cabeza = crear('div', 'in-fija-cabeza');
  for (const [campo, valor] of f.filtros) cabeza.append(crear('span', 'in-fija-filtro', `${campo}: ${valor}`));
  cabeza.append(crear('p', 'in-fija-nota', `Sale de «${f.origen}», que no viene en el Excel: se ve tal como quedó guardada y no cambia con los filtros.`));
  seccion.append(cabeza);
  const ultima = f.filas.at(-1);
  const conTotal = !!ultima && /^total/i.test(ultima[0] ?? '') && f.filas.length > 1;
  const filas = conTotal ? f.filas.slice(0, -1) : f.filas;
  const columnas: ColumnaHoja<readonly string[]>[] = f.encabezados.map((titulo, i) => {
    let n = Math.max(4, ...titulo.split(/\s+/).map(p => p.length));
    for (const fila of f.filas) n = Math.max(n, (fila[i] ?? '').length);
    return { titulo, ancho: Math.min(f.derecha[i] ? 18 : 46, n * 1.2 + 1.5), cabeza: { negrita: true }, alinear: f.derecha[i] ? 'derecha' : 'izquierda', valor: fila => fila[i] ?? '' };
  });
  const pie = conTotal ? { valores: ultima!, estilo: { negrita: true } } : undefined;
  seccion.append(hojaExcel<readonly string[]>({ titulo: `Tabla ${f.nombre}`, columnas, filas, pie, letras: false, fijas: f.derecha.filter(x => !x).length, clase: 'xl-dinamica', vacia: 'En el Excel esta tabla está vacía.', encoger: () => espacio(seccion), estirar: !!seccion.parentElement?.classList.contains('in-varias') }));
  return seccion;
}

/** Todas las tablas de la hoja, una al lado de la otra cuando caben (como en el Excel). */
export function pintarHojaInventario(destino: HTMLElement, hoja: HojaInventario, datos: readonly FilaInventario[], filtros: Readonly<Record<string, readonly Dato[]>>) {
  destino.replaceChildren(...hoja.tablas.map(t => tablaDinamica(t, datos, filtros)));
}

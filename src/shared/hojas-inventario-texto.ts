// Lo que se ve de una tabla dinámica de las hojas del inventario: encabezados, filas (según el diseño tabular,
// esquema o compacto, con subtotales) y Total general, con el texto de cada celda en el formato del Excel. Lo usan
// la página (src/client/inventario-hojas.ts) y la comparación contra el Excel, para que se compruebe lo mismo que se
// muestra.
import type { Celda, Dato, ResultadoPivote } from './pivote.ts';
import type { TablaHoja } from './hojas-inventario.ts';
import { formatoExcel } from './formato-excel.ts';

export interface FilaVista { tipo: 'hoja' | 'grupo' | 'subtotal'; nivel: number; etiquetas: string[]; celdas: Celda[] }
export interface ColumnaValor { titulo: string; indice: number; formato: string; campo: string; tituloValor: string }
export interface VistaTabla { compacto: boolean; nEtiquetas: number; titulosEtiquetas: string[]; valores: ColumnaValor[]; filas: FilaVista[]; total: Celda[] | null }

export const textoDato = (d: Dato | undefined, campo: string): string => (d === undefined ? '' : typeof d === 'number' && /fecha/i.test(campo) ? formatoExcel(d, 'dd/mm/yyyy') : String(d));
export const textoCelda = (c: Celda | undefined, formato: string): string => (typeof c === 'number' ? formatoExcel(c, formato) : c ?? '');

/**
 * Filas que se ven, según el diseño de la tabla dinámica: tabular (un campo por columna; subtotal «Total …» al final de
 * cada grupo), esquema (un campo por columna; el grupo con sus sumas arriba) o compacto (una sola columna con sangría).
 */
function filasVista(t: TablaHoja, filas: ResultadoPivote['filas']): FilaVista[] {
  const salida: FilaVista[] = [];
  const ultimo = t.filas.length - 1;
  const abiertos: { nivel: number; etiqueta: string; celdas: Celda[] }[] = [];
  const cerrarHasta = (nivel: number) => {
    while (abiertos.length && abiertos[abiertos.length - 1].nivel >= nivel) {
      const g = abiertos.pop()!;
      if (t.diseno === 'tabular' && (t.subtotales === true || (Array.isArray(t.subtotales) && t.subtotales.includes(t.filas[g.nivel])))) {
        const etiquetas = t.filas.map(() => '');
        etiquetas[g.nivel] = `Total ${g.etiqueta}`;
        salida.push({ tipo: 'subtotal', nivel: g.nivel, etiquetas, celdas: g.celdas });
      }
    }
  };
  let anterior: string[] = [];
  for (const f of filas) {
    cerrarHasta(f.nivel);
    const etiqueta = textoDato(f.claves[f.nivel], t.filas[f.nivel]);
    if (f.nivel < ultimo) {
      abiertos.push({ nivel: f.nivel, etiqueta, celdas: f.celdas });
      if (t.diseno === 'compacto') salida.push({ tipo: 'grupo', nivel: f.nivel, etiquetas: [`${' '.repeat(f.nivel * 3)}${etiqueta}`], celdas: t.subtotales ? f.celdas : f.celdas.map(() => null) });
      else if (t.diseno === 'esquema') {
        const etiquetas = t.filas.map(() => '');
        etiquetas[f.nivel] = etiqueta;
        salida.push({ tipo: 'grupo', nivel: f.nivel, etiquetas, celdas: t.subtotales ? f.celdas : f.celdas.map(() => null) });
      }
      continue;
    }
    if (t.diseno === 'compacto') { salida.push({ tipo: 'hoja', nivel: f.nivel, etiquetas: [`${' '.repeat(f.nivel * 3)}${etiqueta}`], celdas: f.celdas }); continue; }
    const todas = f.claves.map((k, i) => textoDato(k, t.filas[i]));
    let etiquetas = todas;
    if (t.diseno === 'esquema') etiquetas = todas.map((x, i) => (i === ultimo ? x : ''));
    else if (!t.repetirEtiquetas) {
      // Tabular sin repetir etiquetas: cada campo se escribe solo cuando cambia (como en el Excel).
      let cambia = false;
      etiquetas = todas.map((x, i) => { if (cambia || x !== anterior[i]) { cambia = true; return x; } return ''; });
    }
    anterior = todas;
    salida.push({ tipo: 'hoja', nivel: f.nivel, etiquetas, celdas: f.celdas });
  }
  cerrarHasta(0);
  return salida;
}

export function vistaTabla(t: TablaHoja, r: ResultadoPivote): VistaTabla {
  const compacto = t.diseno === 'compacto';
  const valores: ColumnaValor[] = [];
  if (t.columna) {
    r.columnas.forEach((col, ci) => t.valores.forEach((v, vi) => valores.push({ titulo: t.valores.length > 1 ? `${textoDato(col, t.columna!)} ${v.titulo}` : textoDato(col, t.columna!), indice: ci * t.valores.length + vi, formato: v.formato ?? 'General', campo: v.campo, tituloValor: v.titulo })));
    if (t.totalColumnas !== false) t.valores.forEach((v, vi) => valores.push({ titulo: t.valores.length > 1 ? `Total ${v.titulo.trim()}` : 'Total general', indice: r.columnas.length * t.valores.length + vi, formato: v.formato ?? 'General', campo: v.campo, tituloValor: v.titulo }));
  } else t.valores.forEach((v, vi) => valores.push({ titulo: v.titulo, indice: vi, formato: v.formato ?? 'General', campo: v.campo, tituloValor: v.titulo }));
  return {
    compacto, nEtiquetas: compacto ? 1 : t.filas.length,
    titulosEtiquetas: compacto ? [t.titulosFilas?.[0] ?? 'Etiquetas de fila'] : t.filas.map((f, i) => t.titulosFilas?.[i] ?? f),
    valores, filas: filasVista(t, r.filas), total: t.totalGeneral ? r.total.celdas : null,
  };
}

/** La tabla como texto, fila por fila (encabezado, filas y Total general), igual a como se ve en el Excel. */
export function filasTexto(t: TablaHoja, r: ResultadoPivote): string[][] {
  const v = vistaTabla(t, r);
  const salida: string[][] = [[...v.titulosEtiquetas, ...v.valores.map(c => c.titulo)].map(x => x.trim())];
  for (const f of v.filas) salida.push([...f.etiquetas.map(x => x.replace(/ /g, ' ').trim()), ...v.valores.map(c => textoCelda(f.celdas[c.indice], c.formato))]);
  if (v.total) salida.push([...Array.from({ length: v.nEtiquetas }, (_, i) => (i === 0 ? t.totalTitulo ?? 'Total general' : '')), ...v.valores.map(c => textoCelda(v.total![c.indice], c.formato))]);
  return salida;
}

// Columnas de fórmula al lado de las tablas dinámicas de las hojas del inventario (como en el Excel): capacidad y
// ocupación del CD, variación del PT Piso, copia de otra columna, BUSCARV a otra tabla del libro, tránsitos de la llave,
// cuentas con columnas de la misma fila y valores escritos a mano. Las usan la página (src/client/inventario-hojas.ts)
// y la comparación contra el Excel (scripts/comparar-hojas-inventario.ts), para que se compruebe lo mismo que se ve.
import type { ExtraTabla, TablaHoja } from './hojas-inventario.ts';
import type { VistaTabla } from './hojas-inventario-texto.ts';
import { ErrorExcel, evaluar, leerFormula, normal } from './pivote.ts';
import type { Celda } from './pivote.ts';

/** Lo que las columnas necesitan de fuera de la tabla. */
export interface AyudaExtras {
  /** Capacidad del CD. */
  capacidad(cd: string): number | null;
  /** El valor de la otra tabla en la fila cuya etiqueta «llave» es «clave» (null si no está, como un BUSCARV). */
  buscar(b: { hoja: string; tabla: string; valor: string; llave: string }, clave: string): number | null;
  /** Tránsitos de la llave (Ce.+Material) en el archivo de tránsitos del reporte (null si no hay datos ese día). */
  transitos(llave: string): number | null;
}

export const tituloExtra = (e: ExtraTabla): string =>
  typeof e !== 'string' ? e.titulo : e === 'capacidad' ? 'Capacidad' : e === 'ocupacion' ? 'Ocupación' : e === 'variacionPiso' ? 'Variación' : e.slice(6).trim();

/** Valor de cada columna extra en cada fila de la tabla (filas como las de la vista: [fila][extra]). */
export function calcularExtras(t: TablaHoja, v: VistaTabla, ayuda: AyudaExtras): Celda[][] {
  const extras = t.extras ?? [];
  if (!extras.length) return v.filas.map(() => []);
  const totalHl = v.valores.find(c => normal(c.campo) === 'total hl');
  const piso = v.valores.find(c => normal(c.campo) === 'pt piso');
  /** Etiqueta de un campo en la fila (las que no se repiten se toman de las filas de arriba del mismo grupo). */
  const etiqueta = (i: number, campo: string): string => {
    const k = t.filas.indexOf(campo);
    if (k < 0 || v.compacto) return '';
    for (let j = i; j >= 0; j--) {
      const x = (v.filas[j].etiquetas[k] ?? '').trim();
      if (x) return x;
      if (j < i && v.filas[j].tipo !== 'hoja') break;
    }
    return '';
  };
  return v.filas.map((f, i) => {
    const fila: Celda[] = [];
    const porTitulo = new Map<string, Celda>();
    // Para las cuentas: el valor de una columna de la tabla o de una columna extra ya calculada (vacía = 0, como Excel).
    const valorDe = (nombre: string): number => {
      const n = normal(nombre);
      const c = v.valores.find(x => normal(x.tituloValor) === n || normal(x.campo) === n);
      const x = c ? f.celdas[c.indice] : porTitulo.get(n);
      if (typeof x === 'string' && x.startsWith('#')) throw new ErrorExcel(x);
      return typeof x === 'number' ? x : 0;
    };
    for (const e of extras) {
      let x: Celda = null;
      // Más abajo de donde llega la fórmula en la hoja, la celda está vacía.
      if (typeof e !== 'string' && e.hasta !== undefined && i >= e.hasta) x = null;
      else if (e === 'capacidad' || e === 'ocupacion') {
        const cap = f.tipo === 'hoja' ? ayuda.capacidad(etiqueta(i, 'CD')) : null;
        const total = totalHl ? f.celdas[totalHl.indice] : null;
        x = e === 'capacidad' ? cap : cap && typeof total === 'number' ? total / cap : null;
      } else if (e === 'variacionPiso') {
        const antes = i > 0 && piso ? v.filas[i - 1].celdas[piso.indice] : null, ahora = piso ? f.celdas[piso.indice] : null;
        x = typeof antes === 'number' && typeof ahora === 'number' ? antes - ahora : null;
      } else if (typeof e === 'string') {
        const c = v.valores.find(c => c.tituloValor === e.slice(6));
        x = c ? f.celdas[c.indice] : null;
      } else if ('buscar' in e) {
        // SI.ERROR(BUSCARV(…);0): la llave que no está en la otra tabla da 0.
        const clave = f.tipo === 'hoja' ? etiqueta(i, e.buscar.clave) : '';
        x = clave ? ayuda.buscar(e.buscar, clave) ?? 0 : null;
      } else if ('transitos' in e) {
        const clave = f.tipo === 'hoja' ? etiqueta(i, e.transitos) : '';
        x = clave ? ayuda.transitos(clave) : null;
      } else if ('formula' in e || 'formulas' in e) {
        const formula = 'formula' in e ? e.formula : e.formulas[i] ?? null;
        if (f.tipo === 'hoja' && formula) {
          try { x = evaluar(leerFormula(formula), valorDe); } catch (error) { if (error instanceof ErrorExcel) x = error.message; else throw error; }
        }
      } else x = e.fijos[i] ?? null;
      fila.push(x);
      porTitulo.set(normal(tituloExtra(e)), x);
    }
    return fila;
  });
}

// Una tabla dinámica del libro de la jefa (su definición en libro-excel.ts) recalculada con los registros de la app (las
// filas de DATA de un día), armada celda por celda como la muestra Excel en diseño tabular: filtros de página arriba,
// fila de título, fila de encabezados, una fila por combinación de rótulos (cada rótulo solo cuando cambia), subtotales
// «Total …» de los campos que los tienen, total general y, con un campo de columna, la columna del total.
import { MESES } from './t1.ts';
import { claveElemento } from './libro-excel.ts';
import type { TablaDinamica, ValorLibro } from './libro-excel.ts';

export type Registro = Readonly<Record<string, ValorLibro>>;
/** Qué es cada fila (para darle el estilo de esa parte de la tabla). */
export type TipoFilaTabla = 'pagina' | 'vacia' | 'titulo' | 'encabezado' | 'primera' | 'cuerpo' | 'subtotal' | 'total';
export interface FilaTabla { tipo: TipoFilaTabla; celdas: ValorLibro[] }
export interface TablaCalculada {
  /** Esquina arriba a la izquierda (con los filtros de página), desde 0. */
  fila: number; col: number;
  filas: FilaTabla[];
  /** Columnas de rótulos (las demás son de valores) y si la última es la del total general. */
  rotulos: number; conTotalColumna: boolean;
}
export interface FiltrosTabla {
  /** Elementos que se quitan (filtros manuales de la tabla). */
  excluir?: ReadonlyMap<string, ReadonlySet<string>>;
  /** Solo estos elementos (segmentaciones). */
  incluir?: ReadonlyMap<string, ReadonlySet<string>>;
  /** Otra condición (la ventana de meses). */
  pasa?: (r: Registro) => boolean;
  /** Texto del filtro de página de cada campo filtrado por la app (p. ej. «(Varios elementos)»). */
  textoPagina?: ReadonlyMap<string, string>;
}

const MES_ORDEN = new Map(MESES.map((m, i) => [m, i]));
/** Orden de los rótulos como Excel: números por valor, meses por calendario (sus listas personalizadas), textos A-Z. */
export function compararRotulos(a: string, b: string): number {
  const ma = MES_ORDEN.get(a.toLowerCase() as (typeof MESES)[number]), mb = MES_ORDEN.get(b.toLowerCase() as (typeof MESES)[number]);
  if (ma !== undefined && mb !== undefined) return ma - mb;
  const na = Number(a), nb = Number(b);
  const esA = a !== '' && Number.isFinite(na), esB = b !== '' && Number.isFinite(nb);
  if (esA && esB) return na - nb;
  if (esA !== esB) return esA ? -1 : 1;
  // Los vacíos y los errores van al final.
  const fin = (x: string) => (x === '(en blanco)' ? 2 : x.startsWith('#') ? 1 : 0);
  return fin(a) - fin(b) || a.localeCompare(b, 'es', { sensitivity: 'base' });
}

/** Valor de un rótulo para mostrar: el número si lo es (fechas, materiales), si no el texto. */
function valorRotulo(clave: string, original: ValorLibro): ValorLibro {
  return typeof original === 'number' ? original : clave === '(en blanco)' ? '(en blanco)' : clave;
}

interface Nodo { clave: string; valor: ValorLibro; hijos: Map<string, Nodo>; registros: Registro[] }

function agregar(registros: readonly Registro[], campo: string, funcion: string): number | null {
  if (funcion === 'count') { let n = 0; for (const r of registros) if (r[campo] !== null && r[campo] !== undefined && r[campo] !== '') n++; return n; }
  const nums: number[] = [];
  for (const r of registros) { const v = r[campo]; if (typeof v === 'number' && Number.isFinite(v)) nums.push(v); }
  if (!registros.length) return null;
  if (funcion === 'average') return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
  if (funcion === 'max') return nums.length ? Math.max(...nums) : null;
  if (funcion === 'min') return nums.length ? Math.min(...nums) : null;
  if (funcion === 'countNums') return nums.length;
  return nums.reduce((a, b) => a + b, 0);
}

/** Recalcula la tabla con los registros y los filtros. */
export function calcularTabla(t: TablaDinamica, registros: readonly Registro[], f: FiltrosTabla = {}): TablaCalculada {
  const camposFila = t.camposFila.filter(c => c !== 'Σ');
  const camposColumna = t.camposColumna.filter(c => c !== 'Σ');
  const campoColumna = camposColumna[0] ?? null;
  const pasa = (r: Registro) => {
    for (const [campo, fuera] of f.excluir ?? []) if (fuera.has(claveElemento(r[campo]))) return false;
    for (const [campo, solo] of f.incluir ?? []) if (!solo.has(claveElemento(r[campo]))) return false;
    // Los elementos ocultos de los campos que están en la tabla (filas, columnas y filtros de página).
    for (const campo of [...camposFila, ...camposColumna, ...t.filtros.map(x => x.campo)]) {
      const ocultos = t.ocultos[campo];
      if (ocultos?.length && ocultos.includes(claveElemento(r[campo]))) return false;
    }
    for (const p of t.filtros) if (p.elemento !== null && claveElemento(r[p.campo]) !== p.elemento) return false;
    return f.pasa ? f.pasa(r) : true;
  };
  const datos = registros.filter(pasa);
  const v0 = t.valores[0];
  const valorDe = (rs: readonly Registro[]) => (v0 ? agregar(rs, v0.campo, v0.funcion) ?? 0 : rs.length);

  // Árbol de rótulos de fila.
  const raiz: Nodo = { clave: '', valor: null, hijos: new Map(), registros: [] };
  for (const r of datos) {
    let n = raiz;
    n.registros.push(r);
    for (const c of camposFila) {
      const k = claveElemento(r[c]);
      let h = n.hijos.get(k);
      if (!h) { h = { clave: k, valor: valorRotulo(k, r[c]), hijos: new Map(), registros: [] }; n.hijos.set(k, h); }
      h.registros.push(r);
      n = h;
    }
  }
  const ordenar = (campo: string, nodos: Nodo[]): Nodo[] => {
    const o = t.orden[campo];
    // En los empates (y en los campos sin orden) manda el orden en que la tabla tenía sus elementos.
    const pos = new Map((t.elementos[campo] ?? []).map((x, i) => [x, i]));
    const porLista = (a: Nodo, b: Nodo) => (pos.get(a.clave) ?? Infinity) - (pos.get(b.clave) ?? Infinity) || compararRotulos(a.clave, b.clave);
    // Excel compara los totales exactos (sumados en el orden de DATA), sin redondear.
    if (o?.porValor) return nodos.sort((a, b) => (o.sentido === 'descending' ? -1 : 1) * (valorDe(a.registros) - valorDe(b.registros)) || porLista(a, b));
    if (o) return nodos.sort((a, b) => (o.sentido === 'descending' ? -1 : 1) * compararRotulos(a.clave, b.clave));
    return nodos.sort(porLista);
  };
  // Elementos de la columna.
  let columnas: { clave: string; valor: ValorLibro }[] = [];
  if (campoColumna) {
    const vistos = new Map<string, Nodo>();
    for (const r of datos) { const k = claveElemento(r[campoColumna]); if (!vistos.has(k)) vistos.set(k, { clave: k, valor: valorRotulo(k, r[campoColumna]), hijos: new Map(), registros: [] }); vistos.get(k)!.registros.push(r); }
    columnas = ordenar(campoColumna, [...vistos.values()]).map(n => ({ clave: n.clave, valor: n.valor }));
  }
  const conTotalColumna = Boolean(campoColumna) && t.totalColumnas;
  const valoresFila = (rs: readonly Registro[]): ValorLibro[] => {
    if (campoColumna) {
      const celdas: ValorLibro[] = columnas.map(c => { const sub = rs.filter(r => claveElemento(r[campoColumna]) === c.clave); return sub.length ? agregar(sub, v0?.campo ?? '', v0?.funcion ?? 'count') : null; });
      if (conTotalColumna) celdas.push(rs.length ? agregar(rs, v0?.campo ?? '', v0?.funcion ?? 'count') : null);
      return celdas;
    }
    return t.valores.map(v => (rs.length ? agregar(rs, v.campo, v.funcion) : null));
  };
  const rotulos = Math.max(1, camposFila.length);
  const ancho = rotulos + (campoColumna ? columnas.length + (conTotalColumna ? 1 : 0) : Math.max(1, t.valores.length));
  const vacia = () => Array<ValorLibro>(ancho).fill(null);

  const filas: FilaTabla[] = [];
  // Filtros de página: «(Todas)» si deja todo lo que hay en los datos, el elemento si deja uno solo, si no «(Varios elementos)».
  const textoFiltro = (campo: string): string => {
    const hay = new Set(registros.map(r => claveElemento(r[campo])));
    const quedan = [...hay].filter(k => !(t.ocultos[campo] ?? []).includes(k) && (!f.incluir?.get(campo) || f.incluir.get(campo)!.has(k)) && !f.excluir?.get(campo)?.has(k));
    return quedan.length === hay.size ? '(Todas)' : quedan.length === 1 ? quedan[0] : '(Varios elementos)';
  };
  if (t.filtros.length) {
    for (const p of t.filtros) {
      const filtrado = f.textoPagina?.get(p.campo) ?? (p.elemento !== null ? p.elemento : textoFiltro(p.campo));
      const c = vacia(); c[0] = t.titulos[p.campo] ?? p.campo; c[1] = filtrado !== '' && Number.isFinite(Number(filtrado)) ? Number(filtrado) : filtrado;
      filas.push({ tipo: 'pagina', celdas: c });
    }
    filas.push({ tipo: 'vacia', celdas: vacia() });
  }
  // Título y encabezados.
  const titulo = vacia(), encabezado = vacia();
  camposFila.forEach((c, i) => { encabezado[i] = t.titulos[c] ?? c; });
  if (campoColumna) {
    titulo[0] = v0?.nombre ?? t.tituloValores; titulo[rotulos] = t.titulos[campoColumna] ?? campoColumna;
    columnas.forEach((c, i) => { encabezado[rotulos + i] = c.valor; });
    if (conTotalColumna) encabezado[ancho - 1] = t.tituloTotal ?? 'Total general';
  } else if (t.valores.length > 1) {
    titulo[rotulos] = t.tituloValores;
    t.valores.forEach((v, i) => { encabezado[rotulos + i] = v.nombre; });
  } else {
    titulo[0] = v0?.nombre ?? t.tituloValores;
    encabezado[rotulos] = 'Total';
  }
  filas.push({ tipo: 'titulo', celdas: titulo }, { tipo: 'encabezado', celdas: encabezado });

  // Cuerpo: recorre el árbol; cada rótulo solo en la primera fila de su grupo (o en todas, si el campo repite sus
  // rótulos); subtotales al cerrar un grupo.
  let primera = true;
  const repite = camposFila.map(c => t.repetir.includes(c));
  const recorrer = (n: Nodo, nivel: number, anteriores: ValorLibro[], completos: ValorLibro[]) => {
    const hijos = ordenar(camposFila[nivel], [...n.hijos.values()]);
    hijos.forEach((h, i) => {
      const rotulosFila = [...anteriores.map((x, k) => (repite[k] ? completos[k] : i === 0 ? x : null)), h.valor];
      const todos = [...completos, h.valor];
      if (nivel === camposFila.length - 1) {
        const c = vacia();
        rotulosFila.forEach((x, k) => { c[k] = x; });
        valoresFila(h.registros).forEach((x, k) => { c[rotulos + k] = x; });
        filas.push({ tipo: primera ? 'primera' : 'cuerpo', celdas: c });
        primera = false;
      } else recorrer(h, nivel + 1, rotulosFila, todos);
      // Solo el primer hijo hereda los rótulos de arriba (los siguientes van en blanco).
      anteriores = anteriores.map(() => null);
      if (nivel < camposFila.length - 1 && t.subtotales.includes(camposFila[nivel])) {
        const c = vacia();
        c[nivel] = `Total ${typeof h.valor === 'number' ? h.valor : h.clave}`;
        valoresFila(h.registros).forEach((x, k) => { c[rotulos + k] = x; });
        filas.push({ tipo: 'subtotal', celdas: c });
      }
    });
  };
  if (camposFila.length) recorrer(raiz, 0, [], []);
  if (t.totalFilas) {
    const c = vacia();
    c[0] = t.tituloTotal ?? 'Total general';
    valoresFila(datos).forEach((x, k) => { c[rotulos + k] = x; });
    filas.push({ tipo: 'total', celdas: c });
  }
  return { fila: t.fila - (t.filtros.length ? t.filtros.length + 1 : 0), col: t.col, filas, rotulos, conTotalColumna };
}

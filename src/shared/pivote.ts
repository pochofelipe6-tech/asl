// Tablas dinámicas como las del Excel «Inventario Regional Norte» (hojas OS, Seg Día, Regional, Inventarios…), sobre
// el inventario guardado (src/shared/inventario.ts). Igual que en Excel: se agrupa por los campos de filas (y de
// columnas), cada valor es una suma (o promedio, máximo…) de su campo, y los campos calculados (DC Piso, % Ocupación,
// TSO…) se calculan con las SUMAS del grupo, no fila por fila. Los nombres de campo son los del Excel.
import { GERENCIA_DE_CD, semanaDeDia } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';
import { MESES } from './t1.ts';

export type Dato = string | number;
export type Funcion = 'sum' | 'average' | 'max' | 'min' | 'count';

/** Valor de un campo de texto/fecha (para filas, columnas y filtros), como lo trae la hoja ZEXI. */
export function dimension(f: FilaInventario, campo: string): Dato {
  switch (normal(campo)) {
    case 'fecha': return f.fecha;
    case 'material': return /^\d+$/.test(f.codigo) ? Number(f.codigo) : f.codigo;
    case 'descripcion material': return f.descripcion;
    case 'ce.': return f.centro;
    case 'alm.': return f.zexi.alm;
    case 'cd': return f.cd;
    case 'regional': return 'Norte';
    case 'canal': return f.canal;
    case 'categorias': return f.categoria;
    case 'empaque': return f.empaque;
    case 'portafolio': return f.portafolio || 0;
    case 'produccion': return f.zexi.produccion;
    case 'focos sai': return f.zexi.focosSai === '' || f.zexi.focosSai === '0' ? 0 : f.zexi.focosSai;
    case 'gerencia': return GERENCIA_DE_CD[f.cd] ?? '';
    case 'mes': return MESES[Number(f.mes.slice(5, 7)) - 1];
    case 'semana': return semanaDeDia(f.fecha);
    case 'um': return f.zexi.um;
    case 'cc': return f.zexi.cc ?? '';
    case 'llave in': return `${f.centro}${f.codigo}`;
    case 'llave': return `${f.centro}${f.codigo}${f.fecha}`;
    case 'llave 3': return `${f.centro}${f.codigo}${semanaDeDia(f.fecha)}`;
    case 'llave mes': return `${MESES[Number(f.mes.slice(5, 7)) - 1]}${f.centro}${f.codigo}`;
    // Las cifras también se filtran por su valor (los segmentadores de SO, Bloqueado… del Excel); vacía es «».
    default: { const v = medida(f, campo); return v === null ? '' : v; }
  }
}

/** Valor numérico de un campo (para los valores), como lo trae la hoja ZEXI (null si la celda está vacía). */
export function medida(f: FilaInventario, campo: string): number | null {
  const z = f.zexi;
  switch (normal(campo)) {
    case 'pt piso': return f.piso;
    case 'calidad': return f.calidad;
    case 'bloqueado': return f.bloqueado;
    case 'total hl': return f.total;
    case 'transitos': return f.transitos;
    case 'frc': return f.frc;
    case 'tms': return f.tms;
    case 'tms d+1': return f.tmsD1;
    case 'so': return f.so;
    case 'no show': return f.noShow;
    case 'so mtd': return f.soMtd;
    case 'no show mtd': return f.noShowMtd;
    case 'total general': return f.unidades;
    // La capacidad de la celda de ZEXI (la del Ce.; 0 si no está en Capacidades), que es la que suma la tabla dinámica.
    case 'capacidad': return z.capacidadZexi ?? f.capacidad;
    case 'safety stock': return f.safety;
    case 'stock max': return f.maximo;
    case 'preventa': return z.preventa ?? 0;
    case 'frc w': return z.frcW ?? 0;
    case 'bajas ytd': return z.bajasYtd ?? 0;
    case 'libre util': return z.libre ?? 0;
    case 'in control-cal': case 'in control0cal': return z.inControl ?? 0;
    case 'bloqueado 1': return z.bloqueado1 ?? 0;
    case 'hl': { const brr = z.brr ?? (z.um === 'L' ? 30 : 1); return (z.libre ?? 0) / brr; }
    case 'brr': return z.brr ?? (z.um === 'L' ? 30 : 1);
    case 'factor': return z.factor ?? 0;
    case 'cc': return z.cc ?? 0;
    case 'dc': return f.frc ? (f.piso + f.calidad + f.tms) / f.frc : 0;
    default: throw new Error(`Campo desconocido para valores: ${campo}`);
  }
}

export function normal(s: string): string {
  return s.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
}

// ---------- Campos calculados (fórmulas de Excel sobre las sumas) ----------

type Nodo =
  | { t: 'num'; v: number }
  | { t: 'campo'; nombre: string }
  | { t: 'op'; op: string; a: Nodo; b: Nodo }
  | { t: 'neg'; a: Nodo }
  | { t: 'fn'; nombre: string; args: Nodo[] };
/** Error de Excel (#¡DIV/0!…): se propaga hasta un IFERROR. */
export class ErrorExcel extends Error {}

/** Lee una fórmula de campo calculado: 'PT Piso'/FRC, IFERROR((…)/FRC,0), IF(a<b,0,IF(…)). */
export function leerFormula(texto: string): Nodo {
  const s = texto.replace(/^=/, '');
  let i = 0;
  const espacio = () => { while (s[i] === ' ') i++; };
  const ver = (c: string) => { espacio(); return s.startsWith(c, i); };
  const tomar = (c: string) => { if (!ver(c)) throw new Error(`Se esperaba «${c}» en ${texto}`); i += c.length; };
  const comparar = (): Nodo => {
    let a = sumar();
    for (;;) {
      const op = ['<=', '>=', '<>', '<', '>', '='].find(o => ver(o));
      if (!op) return a;
      i += op.length;
      a = { t: 'op', op, a, b: sumar() };
    }
  };
  const sumar = (): Nodo => {
    let a = multiplicar();
    for (;;) { if (ver('+') || ver('-')) { const op = s[i++]; a = { t: 'op', op, a, b: multiplicar() }; } else return a; }
  };
  const multiplicar = (): Nodo => {
    let a = unario();
    for (;;) { if (ver('*') || ver('/')) { const op = s[i++]; a = { t: 'op', op, a, b: unario() }; } else return a; }
  };
  const unario = (): Nodo => {
    if (ver('-')) { i++; return { t: 'neg', a: unario() }; }
    if (ver('+')) { i++; return unario(); }
    return primario();
  };
  const primario = (): Nodo => {
    espacio();
    if (s[i] === '(') { i++; const v = comparar(); tomar(')'); return v; }
    if (s[i] === "'") {
      const fin = s.indexOf("'", i + 1);
      const nombre = s.slice(i + 1, fin);
      i = fin + 1;
      return { t: 'campo', nombre };
    }
    const num = /^\d+(\.\d+)?/.exec(s.slice(i));
    if (num) { i += num[0].length; return { t: 'num', v: Number(num[0]) }; }
    const id = /^[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.%]*/.exec(s.slice(i));
    if (!id) throw new Error(`No entiendo la fórmula ${texto} (posición ${i})`);
    i += id[0].length;
    if (ver('(')) {
      i++;
      const args: Nodo[] = [];
      if (!ver(')')) { args.push(comparar()); while (ver(',') || ver(';')) { i++; args.push(comparar()); } }
      tomar(')');
      return { t: 'fn', nombre: id[0].toUpperCase(), args };
    }
    return { t: 'campo', nombre: id[0] };
  };
  const r = comparar();
  espacio();
  if (i !== s.length) throw new Error(`Sobra texto en la fórmula ${texto}: «${s.slice(i)}»`);
  return r;
}

/** Evalúa una fórmula con el valor de cada campo (las sumas del grupo); un campo calculado puede usar otro. */
export function evaluar(n: Nodo, valor: (campo: string) => number): number {
  switch (n.t) {
    case 'num': return n.v;
    case 'campo': return valor(n.nombre);
    case 'neg': return -evaluar(n.a, valor);
    case 'op': {
      const a = evaluar(n.a, valor), b = evaluar(n.b, valor);
      switch (n.op) {
        case '+': return a + b;
        case '-': return a - b;
        case '*': return a * b;
        case '/': if (b === 0) throw new ErrorExcel('#¡DIV/0!'); return a / b;
        case '<': return a < b ? 1 : 0;
        case '>': return a > b ? 1 : 0;
        case '<=': return a <= b ? 1 : 0;
        case '>=': return a >= b ? 1 : 0;
        case '=': return a === b ? 1 : 0;
        case '<>': return a !== b ? 1 : 0;
      }
      throw new Error(`Operador ${n.op}`);
    }
    case 'fn': {
      if (n.nombre === 'IFERROR' || n.nombre === 'SI.ERROR') {
        try { const v = evaluar(n.args[0], valor); if (!Number.isFinite(v)) throw new ErrorExcel('#¡NUM!'); return v; } catch (e) { if (e instanceof ErrorExcel) return evaluar(n.args[1], valor); throw e; }
      }
      if (n.nombre === 'IF' || n.nombre === 'SI') return evaluar(n.args[0], valor) ? evaluar(n.args[1], valor) : n.args[2] ? evaluar(n.args[2], valor) : 0;
      if (n.nombre === 'ABS') return Math.abs(evaluar(n.args[0], valor));
      if (n.nombre === 'MAX' || n.nombre === 'MIN') { const v = n.args.map(a => evaluar(a, valor)); return n.nombre === 'MAX' ? Math.max(...v) : Math.min(...v); }
      throw new Error(`Función ${n.nombre} no soportada`);
    }
  }
}

// ---------- Tabla dinámica ----------

export interface ValorPivote {
  /** Título del encabezado tal como se ve en el Excel (p. ej. « PT Piso»). */
  titulo: string;
  campo: string;
  funcion?: Funcion;
  /** Código de formato de número de Excel. */
  formato?: string;
}
export interface ConfigPivote {
  filas: readonly string[];
  /** Un campo de columnas (p. ej. Fecha en la hoja Nativa); sin esto, los valores van en columnas. */
  columna?: string;
  valores: readonly ValorPivote[];
  /** Campos calculados de la caché: nombre → fórmula (sobre las sumas). */
  calculados?: Readonly<Record<string, string>>;
  /** Solo estos ítems (filtros de página, segmentadores e ítems ocultos de la tabla). */
  filtros?: Readonly<Record<string, readonly Dato[]>>;
  /** Ítems que no se muestran (ocultos en la tabla del Excel). */
  ocultos?: Readonly<Record<string, readonly Dato[]>>;
  /** Orden de los ítems de cada campo de filas: 'asc' (por defecto) o una lista fija. */
  orden?: Readonly<Record<string, 'asc' | 'desc' | readonly Dato[]>>;
  /** Orden de un campo por un valor (índice en «valores»), como «Ordenar de mayor a menor por Total HL» del Excel. */
  ordenValor?: Readonly<Record<string, { indice: number; sentido: 'asc' | 'desc' }>>;
  /**
   * Filtros de valor de los campos de filas, en el orden en que los aplica el Excel: Top N (los N ítems con mayor valor
   * dentro de su grupo) y «mayor o igual que», «menor que»… Lo que se filtra sale también de los subtotales y totales.
   */
  filtrosValor?: readonly ({ campo: string; indice: number } & ({ top: number } | { operador: '<' | '<=' | '>' | '>='; umbral: number }))[];
}
/** Resultado: una celda por valor (número o error de Excel) en cada fila del árbol. */
export type Celda = number | string | null;
export interface FilaPivote {
  /** Nivel en el árbol de filas (0 = primer campo); el total general tiene nivel -1. */
  nivel: number;
  claves: Dato[];
  /** Valores: uno por cada (ítem de columna × valor) o por valor si no hay campo de columnas. */
  celdas: Celda[];
  hoja: boolean;
}
export interface ResultadoPivote { columnas: Dato[]; filas: FilaPivote[]; total: FilaPivote }

/** Clave de un ítem para filtrar: las cifras con 9 decimales (el Excel guarda 0.7142299999999999 y los datos 0,71423). */
export const claveItem = (d: Dato) => (typeof d === 'number' ? String(Math.round(d * 1e9) / 1e9) : String(d));
const textos = new Intl.Collator('es', { sensitivity: 'accent' });
/** Orden de los ítems como el de Excel: primero los números (de menor a mayor) y luego los textos, letra por letra sin distinguir mayúsculas. */
export const compararItems = (a: Dato, b: Dato) => (typeof a === 'number' && typeof b === 'number' ? a - b : typeof a === 'number' ? -1 : typeof b === 'number' ? 1 : textos.compare(a, b));
const comparar = compararItems;

/**
 * Calcula la tabla dinámica: agrupa por los campos de filas (árbol) y, si hay, por el campo de columnas. Cada grupo
 * guarda las sumas, cuentas, mínimos y máximos de los campos que se usan, y al final cada valor se resuelve con su
 * función o con su fórmula (campos calculados sobre las sumas, como Excel).
 */
export function calcularPivote(datos: readonly FilaInventario[], c: ConfigPivote): ResultadoPivote {
  let filas = datos;
  for (const fv of c.filtrosValor ?? []) {
    const nivel = c.filas.indexOf(fv.campo);
    if (nivel < 0) continue;
    const r = calcularUnaVez(filas, c);
    const clave = (claves: readonly Dato[]) => claves.slice(0, nivel + 1).map(String).join('\u0001');
    const quedan = new Set<string>();
    const numero = (x: Celda) => (typeof x === 'number' ? x : Number.NaN);
    if ('top' in fv) {
      // Los N con mayor valor dentro de cada grupo del nivel de arriba.
      const porPadre = new Map<string, { clave: string; valor: number }[]>();
      for (const f of r.filas) if (f.nivel === nivel) {
        const padre = f.claves.slice(0, nivel).map(String).join('\u0001');
        const l = porPadre.get(padre) ?? [];
        l.push({ clave: clave(f.claves), valor: numero(f.celdas[fv.indice]) });
        porPadre.set(padre, l);
      }
      for (const l of porPadre.values()) l.sort((a, b) => (Number.isNaN(b.valor) ? -Infinity : b.valor) - (Number.isNaN(a.valor) ? -Infinity : a.valor)).slice(0, fv.top).forEach(x => quedan.add(x.clave));
    } else {
      const cumple = (v: number) => (fv.operador === '<' ? v < fv.umbral : fv.operador === '<=' ? v <= fv.umbral : fv.operador === '>' ? v > fv.umbral : v >= fv.umbral);
      for (const f of r.filas) if (f.nivel === nivel && cumple(numero(f.celdas[fv.indice]))) quedan.add(clave(f.claves));
    }
    filas = filas.filter(f => quedan.has(c.filas.slice(0, nivel + 1).map(campo => String(dimension(f, campo))).join('\u0001')));
  }
  return calcularUnaVez(filas, c);
}

function calcularUnaVez(datos: readonly FilaInventario[], c: ConfigPivote): ResultadoPivote {
  const calculados = Object.fromEntries(Object.entries(c.calculados ?? {}).map(([k, v]) => [normal(k), leerFormula(v)]));
  // Campos base que hay que sumar: los de los valores y los que usan las fórmulas (también anidadas).
  const base = new Set<string>();
  const anotar = (campo: string, visto = new Set<string>()) => {
    const k = normal(campo);
    if (calculados[k]) {
      if (visto.has(k)) throw new Error(`Fórmula circular en ${campo}`);
      visto.add(k);
      const recorrer = (n: Nodo) => { if (n.t === 'campo') anotar(n.nombre, visto); else if (n.t === 'op') { recorrer(n.a); recorrer(n.b); } else if (n.t === 'neg') recorrer(n.a); else if (n.t === 'fn') n.args.forEach(recorrer); };
      recorrer(calculados[k]);
    } else base.add(k);
  };
  for (const v of c.valores) anotar(v.campo);
  const campos = [...base];
  const filtros = Object.entries(c.filtros ?? {}).map(([k, v]) => [k, new Set(v.map(claveItem))] as const);
  const ocultos = Object.entries(c.ocultos ?? {}).map(([k, v]) => [k, new Set(v.map(claveItem))] as const);

  interface Grupo { claves: Dato[]; nivel: number; hijos: Map<string, Grupo>; acum: Map<string, Acumulado> }
  interface Acumulado { suma: number[]; cuenta: number; n: number[]; min: number[]; max: number[] }
  const nuevoAcum = (): Acumulado => ({ suma: campos.map(() => 0), cuenta: 0, n: campos.map(() => 0), min: campos.map(() => Infinity), max: campos.map(() => -Infinity) });
  const raiz: Grupo = { claves: [], nivel: -1, hijos: new Map(), acum: new Map() };
  const columnas = new Map<string, Dato>();
  /** Suma la fila en el total del grupo ('') y, si hay campo de columnas, también en su columna. */
  const sumar = (g: Grupo, col: string, v: (number | null)[]) => {
    for (const k of col === '' ? [''] : ['', col]) {
      let a = g.acum.get(k);
      if (!a) { a = nuevoAcum(); g.acum.set(k, a); }
      a.cuenta++;
      for (let i = 0; i < v.length; i++) {
        const x = v[i];
        if (x === null) continue;
        a.suma[i] += x; a.n[i]++;
        if (x < a.min[i]) a.min[i] = x;
        if (x > a.max[i]) a.max[i] = x;
      }
    }
  };
  for (const f of datos) {
    let pasa = true;
    for (const [campo, permitidos] of filtros) if (!permitidos.has(claveItem(dimension(f, campo)))) { pasa = false; break; }
    if (!pasa) continue;
    for (const [campo, fuera] of ocultos) if (fuera.has(claveItem(dimension(f, campo)))) { pasa = false; break; }
    if (!pasa) continue;
    const v = campos.map(k => medida(f, k));
    const col = c.columna ? dimension(f, c.columna) : '';
    if (c.columna) columnas.set(String(col), col);
    const colClave = c.columna ? String(col) : '';
    sumar(raiz, colClave, v);
    let g = raiz;
    c.filas.forEach((campo, nivel) => {
      const d = dimension(f, campo);
      let h = g.hijos.get(String(d));
      if (!h) { h = { claves: [...g.claves, d], nivel, hijos: new Map(), acum: new Map() }; g.hijos.set(String(d), h); }
      sumar(h, colClave, v);
      g = h;
    });
  }
  const listaColumnas = [...columnas.values()].sort(comparar);
  const resolver = (a: Acumulado | undefined, v: ValorPivote): Celda => {
    if (!a) return null;
    const k = normal(v.campo);
    const valorBase = (campo: string, fn: Funcion = 'sum'): number => {
      const kk = normal(campo);
      if (calculados[kk]) return evaluar(calculados[kk], x => valorBase(x));
      const i = campos.indexOf(kk);
      if (i < 0) throw new Error(`Campo sin sumar: ${campo}`);
      if (fn === 'average') { if (!a.n[i]) throw new ErrorExcel('#¡DIV/0!'); return a.suma[i] / a.n[i]; }
      return fn === 'max' ? a.max[i] : fn === 'min' ? a.min[i] : fn === 'count' ? a.n[i] : a.suma[i];
    };
    try {
      if (calculados[k]) return evaluar(calculados[k], x => valorBase(x));
      return valorBase(v.campo, v.funcion ?? 'sum');
    } catch (e) {
      if (e instanceof ErrorExcel) return e.message;
      throw e;
    }
  };
  const celdasDe = (g: Grupo): Celda[] => (c.columna
    ? [...listaColumnas.flatMap(col => c.valores.map(v => resolver(g.acum.get(String(col)), v))), ...c.valores.map(v => resolver(g.acum.get(''), v))]
    : c.valores.map(v => resolver(g.acum.get(''), v)));
  const celdasGrupo = new Map<Grupo, Celda[]>();
  const celdas = (g: Grupo) => { let x = celdasGrupo.get(g); if (!x) { x = celdasDe(g); celdasGrupo.set(g, x); } return x; };
  const numeroDe = (x: Celda) => (typeof x === 'number' ? x : -Infinity);
  const ordenar = (campo: string, hijos: Grupo[]) => {
    const ov = c.ordenValor?.[campo];
    if (ov) {
      const k = ov.sentido === 'desc' ? -1 : 1;
      return hijos.sort((a, b) => k * (numeroDe(celdas(a)[ov.indice]) - numeroDe(celdas(b)[ov.indice])) || comparar(a.claves.at(-1)!, b.claves.at(-1)!));
    }
    const o = c.orden?.[campo] ?? 'asc';
    if (Array.isArray(o)) { const pos = new Map(o.map((x, i) => [String(x), i])); return hijos.sort((a, b) => (pos.get(String(a.claves.at(-1))) ?? 1e9) - (pos.get(String(b.claves.at(-1))) ?? 1e9) || comparar(a.claves.at(-1)!, b.claves.at(-1)!)); }
    return hijos.sort((a, b) => (o === 'desc' ? -1 : 1) * comparar(a.claves.at(-1)!, b.claves.at(-1)!));
  };
  const filas: FilaPivote[] = [];
  const recorrer = (g: Grupo) => {
    for (const h of ordenar(c.filas[g.nivel + 1], [...g.hijos.values()])) {
      filas.push({ nivel: h.nivel, claves: h.claves, celdas: celdas(h), hoja: h.nivel === c.filas.length - 1 });
      recorrer(h);
    }
  };
  recorrer(raiz);
  return { columnas: listaColumnas, filas, total: { nivel: -1, claves: [], celdas: celdas(raiz), hoja: false } };
}

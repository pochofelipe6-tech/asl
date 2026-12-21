// Cada hoja del «4. Tránsitos Regional Norte» como se ve en Excel para un día: las celdas de la plantilla (lo que la
// jefa escribe a mano, editable en la app), la DATA del día (libro-data.ts), la VTTP del día y sus tablas dinámicas
// recalculadas en el mismo lugar, con los colores que les da Excel. Las columnas que ella tiene pegadas a la derecha de
// una tabla dinámica (BUSCARV del rótulo de cada fila, como DC Piso en San Andrés) se mueven con su rótulo.
import { rangoDeRef } from './libro-excel.ts';
import type { Buscarv, EstiloLibro, FilaLibro, FiltroLibro, HojaLibro, PlantillaLibro, TablaDinamica, ValorLibro } from './libro-excel.ts';
import { calcularTabla } from './libro-tablas.ts';
import type { Registro, TablaCalculada, TipoFilaTabla } from './libro-tablas.ts';
import { registrosDeHoja, tablaDelLibro, titulosData } from './libro-transitos.ts';
import type { Elegidos } from './libro-transitos.ts';
import { COL, VTTP } from './libro-data.ts';
import { mesDe } from './t1.ts';

/** Con este color se marcan en DATA los viajes que salieron en un mes anterior al del día (columnas Material a Placa). */
export const AMARILLO_MES_ANTERIOR = '#FFFF00';
const SIN_COLOR = /^#?(ff)?ffffff$/i;

export const PREFIJO_TRANSITOS = 'transitos:';
export const ID_LIBRO = 'transitos:libro';
export const idHoja = (nombre: string) => `transitos:hoja:${nombre}`;

/** El libro guardado (sin las hojas, que van cada una aparte). */
export interface LibroGuardado {
  version: 1; archivo: string;
  /** Día del archivo de la jefa: la ventana de meses se guarda contando desde él. */
  diaArchivo: number;
  estilos: EstiloLibro[]; filtros: FiltroLibro[];
  /** Las hojas en el orden del libro. */
  hojas: { nombre: string; oculta: boolean }[];
  /** Meses hacia atrás de sus filtros de Mes (null: tal cual). */
  atras: number[] | null;
}

/** Lo del día con que se arma cada hoja. */
export interface DatosDia {
  dia: number;
  /** Las filas de DATA (desde la fila 2) y sus registros. */
  data: readonly FilaLibro[]; registros: readonly Registro[];
  /** Las filas de VTTP (K a P) del día; null: la de la plantilla. */
  vttp: readonly FilaLibro[] | null;
  elegidos: Elegidos; atras: readonly number[] | null;
}

/** Una parte de la hoja que arma la app (no se edita a mano ahí). */
export interface Zona { tipo: 'tabla' | 'data' | 'vttp'; nombre: string; f1: number; c1: number; f2: number; c2: number }
export interface HojaCompuesta { hoja: HojaLibro; estilos: EstiloLibro[]; zonas: Zona[]; tablas: { tabla: TablaDinamica; calculada: TablaCalculada }[] }

// ---------- Rejilla ----------

class Rejilla {
  filas = new Map<number, { v: ValorLibro[]; s: number[] }>();
  constructor(filas: readonly FilaLibro[]) { for (const [f, v, s] of filas) this.filas.set(f, { v: [...v], s: [...s] }); }
  valor(f: number, c: number): ValorLibro { return this.filas.get(f)?.v[c] ?? null; }
  estilo(f: number, c: number): number { return this.filas.get(f)?.s[c] ?? 0; }
  poner(f: number, c: number, v: ValorLibro, s?: number) {
    let x = this.filas.get(f);
    if (!x) this.filas.set(f, (x = { v: [], s: [] }));
    while (x.v.length <= c) x.v.push(null);
    while (x.s.length <= c) x.s.push(0);
    x.v[c] = v;
    if (s !== undefined) x.s[c] = s;
  }
  borrar(f: number, c: number) { const x = this.filas.get(f); if (x && c < x.v.length) { x.v[c] = null; x.s[c] = 0; } }
  aFilas(): FilaLibro[] {
    const r: FilaLibro[] = [];
    for (const [f, x] of [...this.filas].sort((a, b) => a[0] - b[0])) {
      let n = Math.max(x.v.length, x.s.length);
      while (n > 0 && (x.v[n - 1] === null || x.v[n - 1] === undefined || x.v[n - 1] === '') && !x.s[n - 1]) n--;
      if (n) r.push([f, Array.from({ length: n }, (_, k) => x.v[k] ?? null), Array.from({ length: n }, (_, k) => x.s[k] ?? 0)]);
    }
    return r;
  }
}

// ---------- Registros de una hoja que no es DATA (la caché de la tabla es un rango de esa hoja) ----------

/** Los registros del rango de origen de una tabla (fila 1 del rango = títulos; «K:P» = columnas enteras). */
export function registrosDeRango(filas: readonly FilaLibro[], ref: string): Registro[] {
  const r = rangoDeRef(ref || 'A1');
  const enteras = !/\d/.test(ref);
  const f1 = enteras ? Math.min(...filas.map(f => f[0])) : r.f1, f2 = enteras ? Infinity : r.f2;
  const titulos = filas.find(f => f[0] === f1);
  if (!titulos) return [];
  const t = titulosData(Array.from({ length: r.c2 - r.c1 + 1 }, (_, k) => titulos[1][r.c1 + k] ?? null));
  return filas.filter(f => f[0] > f1 && f[0] <= f2 && f[1].slice(r.c1, r.c2 + 1).some(v => v !== null && v !== ''))
    .map(f => Object.fromEntries(t.map((k, i) => [k, f[1][r.c1 + i] ?? null])));
}

// ---------- Estilos de cada parte de una tabla dinámica ----------

const GRIS = '#D9D9D9', BORDE = { estilo: 'thin', color: '#A6A6A6' };
/** Si no hay muestra de cómo se ve: el aspecto de PivotStyleLight15, el de casi todas sus tablas. */
function rolGenerico(tipo: TipoFilaTabla, base: EstiloLibro): EstiloLibro {
  const letra = { fuente: base.fuente, tamano: base.tamano, texto: '#000000' };
  if (tipo === 'titulo' || tipo === 'pagina') return { ...letra, fondo: GRIS, negrita: tipo === 'titulo' };
  if (tipo === 'encabezado') return { ...letra, fondo: GRIS, negrita: true, abajo: BORDE };
  if (tipo === 'total') return { ...letra, fondo: GRIS, negrita: true, arriba: BORDE };
  if (tipo === 'subtotal') return { ...letra, negrita: true };
  if (tipo === 'primera') return { ...letra, arriba: BORDE };
  return letra;
}
const PARECIDOS: Record<TipoFilaTabla, TipoFilaTabla[]> = {
  pagina: [], vacia: [], titulo: ['encabezado'], encabezado: ['titulo'], primera: ['cuerpo'], cuerpo: ['primera'], subtotal: ['total'], total: ['subtotal'],
};
/** El estilo de la columna k (desde la esquina de la tabla) en una fila de ese tipo. */
export function estiloRol(t: TablaDinamica, tipo: TipoFilaTabla, k: number, base: EstiloLibro): EstiloLibro | null {
  if (tipo === 'vacia') return t.roles?.vacia?.[Math.min(k, t.roles.vacia.length - 1)] ?? null;
  for (const x of [tipo, ...PARECIDOS[tipo]]) {
    const lista = t.roles?.[x];
    if (lista?.length) return lista[Math.min(k, lista.length - 1)];
  }
  return rolGenerico(tipo, base);
}

// ---------- Componer ----------

const vacio = (v: ValorLibro | undefined) => v === null || v === undefined || v === '';
const numero = (v: ValorLibro) => (typeof v === 'number' ? v : typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim()) ? Number(v) : 0);

/** ¿La app recalcula esta tabla? */
export const seRecalcula = (t: TablaDinamica) => t.recalcular ?? t.origen === 'DATA';

/** Rótulos de cada fila del cuerpo (los vacíos toman el de arriba): para mover las columnas pegadas con su fila. */
function llaves(valores: (f: number, c: number) => ValorLibro, desde: number, hasta: number, col: number, rotulos: number, totales: Set<number>): Map<string, number> {
  const r = new Map<string, number>();
  const previos: string[] = [];
  for (let f = desde; f <= hasta; f++) {
    if (totales.has(f)) { r.set('#total', f); continue; }
    const partes: string[] = [];
    for (let k = 0; k < Math.max(1, rotulos); k++) {
      const v = valores(f, col + k);
      if (!vacio(v)) { previos[k] = String(v); previos.length = k + 1; }
      partes.push(previos[k] ?? '');
    }
    const llave = partes.join('|');
    if (!r.has(llave)) r.set(llave, f);
  }
  return r;
}

/** ENTERO de una fecha escrita como texto («04/12/2026 20:00»), como lo convierte Excel: el día. */
function diaDeTexto(x: ValorLibro): number | null {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s|$)/.exec(String(x ?? '').trim());
  return m ? Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1])) / 86400000 + 25569 : null;
}

/** Una columna pegada a la derecha de una tabla: su fórmula y lo que daba (por lo buscado y por el rótulo de la fila). */
interface Pegada { c: number; formula: Buscarv | undefined; porBusqueda: Map<string, ValorLibro>; porRotulo: Map<string, ValorLibro>; estilos: number[]; enTotal: boolean }

/** BUSCARV en la misma hoja (rango «AK:AN» o «AK10:AN40»): primera fila cuya primera columna es lo buscado. */
function buscarEnRejilla(r: Rejilla, b: Buscarv, buscado: ValorLibro): ValorLibro {
  if (vacio(buscado)) return b.siError;
  const g = rangoDeRef(b.rango!);
  const enteras = !/\d/.test(b.rango!);
  const clave = String(buscado).trim().toLowerCase();
  for (const [f, x] of [...r.filas].sort((a, c) => a[0] - c[0])) {
    if (!enteras && (f < g.f1 || f > g.f2)) continue;
    const v = x.v[g.c1];
    if (!vacio(v) && String(v).trim().toLowerCase() === clave) { const y = x.v[g.c1 + b.col - 1]; return vacio(y) ? 0 : y!; }
  }
  return b.siError;
}

/** Arma la hoja para el día. «otras» da las demás hojas (por si una tabla sale de otra hoja). */
export function componerHoja(libro: Pick<LibroGuardado, 'estilos' | 'filtros'>, h: HojaLibro, d: DatosDia, otras: (nombre: string) => HojaLibro | undefined): HojaCompuesta {
  const estilos = [...libro.estilos];
  const indices = new Map(estilos.map((e, i) => [JSON.stringify(e), i]));
  const indice = (e: EstiloLibro | null) => {
    if (!e) return 0;
    const k = JSON.stringify(e);
    let i = indices.get(k);
    if (i === undefined) { i = estilos.length; estilos.push(e); indices.set(k, i); }
    return i;
  };
  const base = estilos[0] ?? {};
  const r = new Rejilla(h.filas);
  const zonas: Zona[] = [];

  if (h.nombre === 'DATA') {
    for (const f of [...r.filas.keys()]) if (f >= 1) r.filas.delete(f);
    const mes = mesDe(d.dia);
    for (const [f, v, s] of d.data) {
      const estilosFila = [...s], salida = v[COL.fecha];
      // Los que ya traen color del Excel (rojo, naranja) lo conservan.
      if (typeof salida === 'number' && salida > 0 && mesDe(salida) < mes) {
        for (let c: number = COL.material; c <= COL.placa; c++) {
          const e = estilos[s[c] ?? 0] ?? {};
          if (!e.fondo || SIN_COLOR.test(e.fondo)) estilosFila[c] = indice({ ...e, fondo: AMARILLO_MES_ANTERIOR, texto: '#000000' });
        }
      }
      r.filas.set(f, { v: [...v], s: estilosFila });
    }
    if (d.data.length) zonas.push({ tipo: 'data', nombre: 'DATA', f1: 1, c1: 0, f2: d.data.length, c2: 43 });
  }
  if (h.nombre === 'VTTP' && d.vttp) {
    for (const [f] of r.filas) if (f >= 1) for (let c = VTTP.entrega; c <= VTTP.destino; c++) r.borrar(f, c);
    for (const [f, v, s] of d.vttp) for (let c = VTTP.entrega; c <= VTTP.destino; c++) r.poner(f, c, v[c] ?? null, s[c] ?? 0);
    if (d.vttp.length) zonas.push({ tipo: 'vttp', nombre: 'VTTP', f1: 1, c1: VTTP.entrega, f2: d.vttp.length, c2: VTTP.destino });
  }

  const tablas: HojaCompuesta['tablas'] = [];
  const pendientes: { t: TablaDinamica; calc: TablaCalculada; pegadas: Pegada[]; extra: number; cuerpoViejo: number }[] = [];
  for (const t of h.tablas) {
    if (!seRecalcula(t)) continue;
    const origen = t.origen === 'DATA' ? d.registros
      : t.origen === h.nombre ? registrosDeRango(r.aFilas(), t.rangoOrigen)
        : (() => { const o = otras(t.origen); return o ? (o.nombre === 'DATA' ? registrosDeHoja(o) : registrosDeRango(o.filas, t.rangoOrigen)) : []; })();
    const calc = tablaDelLibro(libro as PlantillaLibro, h.nombre, t, origen, { elegidos: d.elegidos, atras: d.atras, dia: d.dia });
    tablas.push({ tabla: t, calculada: calc });
    const encabezados = calc.filas.filter(x => x.tipo === 'titulo' || x.tipo === 'encabezado').length;
    const f0 = t.fila - (t.filtros.length ? t.filtros.length + 1 : 0);
    const finViejo = t.fila + t.filas - 1;
    const cuerpo = t.fila + encabezados;

    // Columnas pegadas a la derecha (fórmulas que buscan el rótulo de cada fila): se guarda lo que daban.
    const pegadas: Pegada[] = [];
    const deOtra = (c: number) => h.tablas.some(o => o !== t && c >= o.col && c < o.col + o.cols && o.fila <= finViejo && o.fila + o.filas > t.fila);
    for (let c = t.col + t.cols; c < t.col + t.cols + 12 && !deOtra(c); c++) {
      let hay = false;
      for (let f = cuerpo; f <= finViejo && !hay; f++) hay = !vacio(r.valor(f, c));
      if (!hay) break;
      let formula: Buscarv | undefined;
      for (let f = cuerpo; f <= finViejo && !formula; f++) formula = h.buscarv?.[`${f},${c}`];
      // ¿Llega también a la fila del total? (si no, ahí queda vacía).
      const enTotal = !vacio(r.valor(finViejo, c)) || Boolean(h.buscarv?.[`${finViejo},${c}`]);
      pegadas.push({ c, formula, porBusqueda: new Map(), porRotulo: new Map(), estilos: [], enTotal });
    }
    let finPegadas = finViejo;
    if (pegadas.length) {
      while (pegadas.some(p => !vacio(r.valor(finPegadas + 1, p.c)))) finPegadas++;
      const rotulosViejos = llaves((f, c) => r.valor(f, c), cuerpo, finViejo, t.col, calc.rotulos, new Set([finViejo]));
      for (const p of pegadas) {
        for (let f = cuerpo; f <= finPegadas; f++) {
          p.estilos.push(r.estilo(f, p.c));
          const b = h.buscarv?.[`${f},${p.c}`];
          if (b && !b.entero && b.rango === null) { const k = String(r.valor(f, b.ref) ?? ''); if (!p.porBusqueda.has(k)) p.porBusqueda.set(k, r.valor(f, p.c)); }
        }
        for (const [k, f] of rotulosViejos) p.porRotulo.set(k, r.valor(f, p.c));
        for (let f = cuerpo; f <= finPegadas; f++) r.borrar(f, p.c);
      }
      pendientes.push({ t, calc, pegadas, extra: finPegadas - finViejo, cuerpoViejo: cuerpo });
    }

    // Lo viejo de la tabla se borra y se pinta la nueva (la fila en blanco bajo los filtros no es de la tabla).
    for (let f = f0; f <= finViejo; f++) {
      if (t.filtros.length && f === t.fila - 1) continue;
      for (let c = t.col; c < t.col + t.cols; c++) r.borrar(f, c);
    }
    let ancho = 0;
    calc.filas.forEach((fila, i) => {
      if (fila.tipo === 'vacia') return;
      const f = calc.fila + i;
      for (let k = 0; k < fila.celdas.length; k++) r.poner(f, calc.col + k, fila.celdas[k] ?? null, indice(estiloRol(t, fila.tipo, k, base)));
      ancho = Math.max(ancho, fila.celdas.length);
    });
    const finNuevo = calc.fila + calc.filas.length - 1;
    zonas.push({ tipo: 'tabla', nombre: t.nombre, f1: calc.fila, c1: calc.col, f2: finNuevo, c2: calc.col + Math.max(ancho, 1) - 1 });
  }

  // Las columnas pegadas, con las tablas ya pintadas: cada fila nueva busca su rótulo como su fórmula (en la misma hoja
  // se busca de nuevo; en otro archivo, se toma lo que daba ese mismo rótulo; si no estaba, lo que da SI.ERROR).
  for (const { calc, pegadas, extra, cuerpoViejo } of pendientes) {
    const desde = calc.fila + calc.filas.findIndex(x => x.tipo !== 'pagina' && x.tipo !== 'vacia' && x.tipo !== 'titulo' && x.tipo !== 'encabezado');
    const finNuevo = calc.fila + calc.filas.length - 1;
    const totales = new Set(calc.filas.flatMap((x, i) => (x.tipo === 'total' ? [calc.fila + i] : [])));
    const rotulos = llaves((f, c) => r.valor(f, c), desde, finNuevo, calc.col, calc.rotulos, totales);
    const rotuloDe = new Map([...rotulos].map(([k, f]) => [f, k]));
    for (let f = desde; f <= finNuevo + extra; f++) {
      for (const p of pegadas) {
        const b = p.formula;
        let v: ValorLibro;
        if (b?.entero) { const x = r.valor(f, b.ref); const n = typeof x === 'number' ? x : diaDeTexto(x); v = n !== null ? Math.floor(n) : vacio(x) ? 0 : '#¡VALOR!'; }
        else if (b?.rango) v = buscarEnRejilla(r, b, r.valor(f, b.ref));
        else if (b) { const k = String(r.valor(f, b.ref) ?? ''); v = p.porBusqueda.has(k) ? p.porBusqueda.get(k)! : b.siError; }
        else v = p.porRotulo.get(rotuloDe.get(f) ?? '') ?? null;
        if (totales.has(f) && !p.enTotal) v = null;
        const i = f - desde;
        const s = totales.has(f) ? p.estilos[p.estilos.length - 1 - extra] : p.estilos[Math.min(i, Math.max(0, finNuevo - desde - 1), p.estilos.length - 1)];
        r.poner(f, p.c, v, s ?? p.estilos[0] ?? 0);
      }
    }
    void cuerpoViejo;
  }

  // Fórmulas que cambian con el día: HOY(), una celda más una cifra y SUMA.
  const formulas = Object.entries(h.formulas).map(([k, f]) => ({ f: Number(k.split(',')[0]), c: Number(k.split(',')[1]), formula: f }));
  for (let vuelta = 0; vuelta < 2; vuelta++) {
    for (const x of formulas) {
      let v: ValorLibro = null;
      const suma = /^SUM\(([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)\)$/i.exec(x.formula), mas = /^([A-Z]{1,3}\d+)\s*([+-])\s*(\d+(?:\.\d+)?)$/i.exec(x.formula);
      if (/^TODAY\(\)$/i.test(x.formula)) v = d.dia;
      else if (mas) { const g = rangoDeRef(mas[1]); v = numero(r.valor(g.f1, g.c1)) + (mas[2] === '-' ? -1 : 1) * Number(mas[3]); }
      else if (suma) { const g = rangoDeRef(suma[1]); let s = 0; for (let f = g.f1; f <= g.f2; f++) for (let c = g.c1; c <= g.c2; c++) { const y = r.valor(f, c); if (typeof y === 'number') s += y; } v = s; }
      else continue;
      r.poner(x.f, x.c, v);
    }
  }

  const filas = r.aFilas();
  let ultimaFila = h.ultimaFila, ultimaColumna = h.ultimaColumna;
  for (const [f, v] of filas) { ultimaFila = Math.max(ultimaFila, f); ultimaColumna = Math.max(ultimaColumna, v.length - 1); }
  return { hoja: { ...h, filas, ultimaFila, ultimaColumna }, estilos, zonas, tablas };
}

/**
 * ¿La tabla da lo mismo que el archivo con los datos del mismo archivo? (para recalcular las tablas que salen de otras
 * hojas que ella llena a mano). Compara los valores de su lugar en la hoja.
 */
export function tablaComoArchivo(p: PlantillaLibro, h: HojaLibro, t: TablaDinamica, elegidos: Elegidos): boolean {
  const o = p.hojas.find(x => x.nombre === t.origen);
  if (!o) return false;
  const registros = o.nombre === 'DATA' ? registrosDeHoja(o) : registrosDeRango(o.filas, t.rangoOrigen);
  const calc = tablaDelLibro(p, h.nombre, t, registros, { elegidos, atras: null, dia: 0 });
  const filas = new Map(h.filas.map(f => [f[0], f[1]]));
  if (calc.filas.length !== t.filas + (calc.fila < t.fila ? t.fila - calc.fila : 0)) return false;
  return calc.filas.every((fila, i) => fila.tipo === 'vacia' || fila.celdas.every((v, k) => {
    const w = filas.get(calc.fila + i)?.[calc.col + k] ?? null;
    if (typeof v === 'number' && typeof w === 'number') return Math.abs(v - w) < 1e-6;
    return String(v ?? '').trim() === String(w ?? '').trim();
  }));
}

export { calcularTabla };

// ---------- Guardar el libro de la jefa como plantilla ----------

/** El día del archivo: lo que daba HOY() al guardarlo (o la fecha más reciente de DATA). */
export function diaDelArchivo(p: PlantillaLibro): number | null {
  for (const h of p.hojas) for (const [k, f] of Object.entries(h.formulas)) {
    if (!/^TODAY\(\)$/i.test(f)) continue;
    const [fi, c] = k.split(',').map(Number);
    const v = h.filas.find(x => x[0] === fi)?.[1][c];
    if (typeof v === 'number' && v > 40000) return Math.floor(v);
  }
  const data = p.hojas.find(h => h.nombre === 'DATA');
  let max = 0;
  for (const f of data?.filas ?? []) { const v = f[1][4]; if (typeof v === 'number' && v > max && v < 80000) max = v; }
  return max ? Math.floor(max) : null;
}

/**
 * El libro y sus hojas para guardar. Las tablas que la app recalcula: las de DATA y las que dan lo mismo que el archivo
 * con sus propios datos. Los colores de cada tabla (roles) se conservan de la plantilla anterior si esta no los trae.
 */
export function libroParaGuardar(p: PlantillaLibro, dia: number, ventanaArchivo: number[] | null, anterior?: { hojas: readonly HojaLibro[] }): { libro: LibroGuardado; hojas: HojaLibro[] } {
  const elegidos = new Map(p.filtros.map(f => [f.nombre, new Set(f.elementos.filter(e => e.elegido).map(e => e.nombre))]));
  const rolesPrevios = new Map<string, TablaDinamica['roles']>();
  for (const h of anterior?.hojas ?? []) for (const t of h.tablas) if (t.roles) rolesPrevios.set(`${h.nombre}!${t.nombre}`, t.roles);
  const hojas = p.hojas.map(h => ({
    ...h,
    tablas: h.tablas.map(t => ({
      ...t,
      roles: t.roles ?? rolesPrevios.get(`${h.nombre}!${t.nombre}`),
      recalcular: t.origen === 'DATA' || tablaComoArchivo(p, h, t, elegidos),
    })),
  }));
  return {
    libro: { version: 1, archivo: p.archivo, diaArchivo: dia, estilos: p.estilos, filtros: p.filtros, hojas: p.hojas.map(h => ({ nombre: h.nombre, oculta: h.oculta })), atras: ventanaArchivo },
    hojas,
  };
}

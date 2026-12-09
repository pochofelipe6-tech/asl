// Tránsitos (Carga de datos → Tránsitos). Salen de la hoja "Tránsitos" del Excel de datos del ZEXI, bloque ZLTIC
// (columnas A a D: Llave 2, Fecha, Llave Tránsitos, Hl): cada fila es lo que va en camino a un centro (Ce.) de un
// material en una fecha, en HL. La "Llave Tránsitos" es Ce. + material (AV112511 = centro AV11, material 2511); el CD
// sale de la hoja "Capacidades" (centro → CD) y la descripción del material, de la hoja ZEXI. Solo Regional Norte.
import { isoDeDia } from './t1.ts';
import { correctorFechas } from './fecha-volteada.ts';
import type { ValorCelda } from './hoja-xml.ts';

export const MAX_FILAS_TRANSITOS = 400_000;

export interface ColumnasTransitos {
  tipo: 'transitos'; version: 1;
  fecha: number[];
  cd: number[]; cds: string[];
  centro: number[]; centros: string[];
  /** "código|descripción" */
  material: number[]; materiales: string[];
  hl: number[];
}
const INDICES = { cd: 'cds', centro: 'centros', material: 'materiales' } as const;
export const ESQUEMA_TRANSITOS = { filas: ['fecha', 'hl'], indices: INDICES };

const texto = (v: unknown) => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const redondear = (v: number) => Math.round(v * 1e6) / 1e6 || 0;

/** «corregidas»: fechas con el día y el mes volteados al pegarlas que se corrigieron (fecha-volteada.ts). */
export interface LecturaTransitos { columnas: ColumnasTransitos; filas: number; desde: number | null; hasta: number | null; otrasRegionales: number; sinCentro: string[]; corregidas: number }

/**
 * Arma los tránsitos con las filas de la hoja (las entrega LectorHoja). Busca el encabezado del bloque ZLTIC (Fecha,
 * Llave Tránsitos, Hl) en las primeras filas y desde ahí lee las columnas de ese bloque.
 */
export function armadorTransitos(cdDeCentro: ReadonlyMap<string, string>, descripciones: ReadonlyMap<string, string>, hoy?: number) {
  const c: ColumnasTransitos = { tipo: 'transitos', version: 1, fecha: [], cd: [], cds: [], centro: [], centros: [], material: [], materiales: [], hl: [] };
  const dic = new Map<string, Map<string, number>>();
  const indice = (col: keyof typeof INDICES, valor: string) => {
    const lista = INDICES[col];
    let d = dic.get(lista);
    if (!d) { d = new Map(); dic.set(lista, d); }
    let i = d.get(valor);
    if (i === undefined) { i = d.size; d.set(valor, i); c[lista].push(valor); }
    return i;
  };
  let columnas: { fecha: number; llave: number; hl: number } | null = null;
  let otras = 0, desde: number | null = null, hasta: number | null = null;
  const sinCentro = new Set<string>();
  const fechas = correctorFechas(hoy);

  function agregar(fila: number, v: readonly ValorCelda[]) {
    if (!columnas) {
      if (fila > 12) return;
      const i = v.findIndex(x => texto(x) === 'llave transitos');
      if (i > 0 && texto(v[i - 1]) === 'fecha' && texto(v[i + 1]) === 'hl') columnas = { fecha: i - 1, llave: i, hl: i + 1 };
      return;
    }
    const dia = v[columnas.fecha], llave = v[columnas.llave], hl = v[columnas.hl];
    if (typeof dia !== 'number' || !Number.isFinite(dia) || dia <= 0 || typeof hl !== 'number' || !Number.isFinite(hl)) return;
    const clave = String(llave ?? '').trim();
    if (clave.length < 5) return;
    const centro = clave.slice(0, 4), codigo = clave.slice(4);
    // Las de centros que no son de la regional también se guardan (sin CD), como están en la hoja del Excel.
    const cd = cdDeCentro.get(centro) ?? '';
    if (!cd) { otras++; sinCentro.add(centro); }
    if (c.fecha.length >= MAX_FILAS_TRANSITOS) throw new Error('La hoja de tránsitos tiene demasiadas filas.');
    const d = fechas.dia(Math.floor(dia));
    c.fecha.push(d);
    c.cd.push(indice('cd', cd));
    c.centro.push(indice('centro', centro));
    c.material.push(indice('material', `${codigo}|${descripciones.get(codigo) ?? ''}`));
    c.hl.push(redondear(hl));
    desde = desde === null ? d : Math.min(desde, d);
    hasta = hasta === null ? d : Math.max(hasta, d);
  }
  function terminar(): LecturaTransitos | null {
    if (!columnas || !c.fecha.length) return null;
    return { columnas: c, filas: c.fecha.length, desde, hasta, otrasRegionales: otras, sinCentro: [...sinCentro].sort(), corregidas: fechas.corregidas };
  }
  return { agregar, terminar };
}

export function validarColumnasTransitos(datos: unknown): string | null {
  const d = datos as Partial<ColumnasTransitos> | null;
  if (!d || d.tipo !== 'transitos' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_TRANSITOS) return 'Las columnas no son válidas.';
  const numeros = (a: unknown) => Array.isArray(a) && a.length === n && a.every(v => typeof v === 'number' && Number.isFinite(v));
  if (!numeros(d.fecha) || !d.fecha!.every(Number.isInteger) || !numeros(d.hl)) return 'Las fechas o los HL no son válidos.';
  for (const [col, lista] of Object.entries(INDICES) as [keyof typeof INDICES, (typeof INDICES)[keyof typeof INDICES]][]) {
    const valores = d[lista];
    if (!Array.isArray(valores) || !valores.every(v => typeof v === 'string' && v.length <= 200)) return `La lista ${lista} no es válida.`;
    const idx = d[col];
    if (!Array.isArray(idx) || idx.length !== n || !idx.every(i => Number.isInteger(i) && i >= 0 && i < valores.length)) return `La columna ${col} no es válida.`;
  }
  return null;
}

/** Solo los días elegidos (las listas quedan con los valores que se usan). */
export function transitosDeDias(c: ColumnasTransitos, dias: ReadonlySet<number>): ColumnasTransitos {
  const filas: number[] = [];
  c.fecha.forEach((d, i) => { if (dias.has(d)) filas.push(i); });
  const r = { tipo: 'transitos', version: 1, fecha: filas.map(i => c.fecha[i]), hl: filas.map(i => c.hl[i]) } as ColumnasTransitos;
  for (const [col, lista] of Object.entries(INDICES) as [keyof typeof INDICES, (typeof INDICES)[keyof typeof INDICES]][]) {
    const nuevos: string[] = [];
    const pos = new Map<number, number>();
    r[col] = filas.map(i => { const v = c[col][i]; let p = pos.get(v); if (p === undefined) { p = nuevos.length; nuevos.push(c[lista][v]); pos.set(v, p); } return p; });
    r[lista] = nuevos;
  }
  return r;
}

export interface FilaTransito { fecha: number; mes: string; cd: string; centro: string; codigo: string; descripcion: string; hl: number }
export function filasTransitos(c: ColumnasTransitos): FilaTransito[] {
  const materiales = c.materiales.map(m => { const i = m.indexOf('|'); return [m.slice(0, i), m.slice(i + 1)]; });
  return c.fecha.map((fecha, i) => {
    const [codigo, descripcion] = materiales[c.material[i]];
    return { fecha, mes: isoDeDia(fecha).slice(0, 7), cd: c.cds[c.cd[i]], centro: c.centros[c.centro[i]], codigo, descripcion, hl: c.hl[i] };
  });
}

export interface FiltrosTransitos { fechas?: readonly number[]; meses?: readonly string[]; cds?: readonly string[] }
export interface ResultadoTransitos {
  total: number; registros: number; materiales: number; cds: number;
  porDia: { fecha: number; hl: number }[];
  porCd: { cd: string; hl: number; materiales: number }[];
  /** Por fecha, CD, centro y material (suma de lo que venga repetido), de más a menos HL. */
  detalle: (Omit<FilaTransito, 'mes'>)[];
}

const orden = new Intl.Collator('es').compare;
export function calcularTransitos(filas: readonly FilaTransito[], f: FiltrosTransitos = {}): ResultadoTransitos {
  const fechas = f.fechas?.length ? new Set(f.fechas) : null;
  const meses = f.meses?.length ? new Set(f.meses) : null;
  const cds = f.cds?.length ? new Set(f.cds) : null;
  const dia = new Map<number, number>(), cd = new Map<string, { hl: number; materiales: Set<string> }>();
  const detalle = new Map<string, Omit<FilaTransito, 'mes'>>();
  const materiales = new Set<string>();
  let total = 0, registros = 0;
  for (const x of filas) {
    if ((fechas && !fechas.has(x.fecha)) || (meses && !meses.has(x.mes)) || (cds && !cds.has(x.cd))) continue;
    registros++;
    total += x.hl;
    dia.set(x.fecha, (dia.get(x.fecha) ?? 0) + x.hl);
    const c = cd.get(x.cd) ?? { hl: 0, materiales: new Set<string>() };
    c.hl += x.hl; c.materiales.add(`${x.centro}|${x.codigo}`);
    cd.set(x.cd, c);
    materiales.add(`${x.centro}|${x.codigo}`);
    const k = `${x.fecha}|${x.centro}|${x.codigo}`;
    const d = detalle.get(k);
    if (d) d.hl += x.hl;
    else detalle.set(k, { fecha: x.fecha, cd: x.cd, centro: x.centro, codigo: x.codigo, descripcion: x.descripcion, hl: x.hl });
  }
  return {
    total, registros, materiales: materiales.size, cds: cd.size,
    porDia: [...dia].sort((a, b) => a[0] - b[0]).map(([fecha, hl]) => ({ fecha, hl })),
    porCd: [...cd].sort((a, b) => b[1].hl - a[1].hl || orden(a[0], b[0])).map(([nombre, c]) => ({ cd: nombre, hl: c.hl, materiales: c.materiales.size })),
    detalle: [...detalle.values()].sort((a, b) => b.fecha - a.fecha || b.hl - a.hl),
  };
}

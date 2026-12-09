// Las tablas que la jefa pega en la hoja «Tránsitos» del «1.1. Datos ZEXI» (formatos-carga.ts, TABLAS_JEFA): ZLTIC,
// TMS CD y TMS Plantas (Fecha, Llave y Hl) y FRC Semanal (Semana, Llave 3 y Forecast Semanal). Un archivo puede traer
// una o varias, en una hoja o en varias (también la hoja Tránsitos copiada entera). Se reconocen por los títulos de sus
// columnas, como en el Excel; si el archivo no los trae, por el contenido (solo con el botón de esa tabla).
import type { ValorCelda } from './hoja-xml.ts';
import { TABLAS_JEFA, TIPOS_TABLA_JEFA, lunesDeSemana, normal } from './formatos-carga.ts';
import type { LecturaTablaJefa, TipoTablaJefa } from './formatos-carga.ts';
import { diaDeIso } from './t1.ts';
import { correctorFechas } from './fecha-volteada.ts';

/** Columnas de una tabla en la hoja (desde 0) y la fila de sus títulos (−1 si no trae). */
export interface UbicacionTabla { tipo: TipoTablaJefa; titulos: number; periodo: number; llave: number; valor: number }

const tituloPeriodo = (t: TipoTablaJefa) => (TABLAS_JEFA[t].semanal ? 'semana' : 'fecha');
const tituloValor = (t: TipoTablaJefa) => (TABLAS_JEFA[t].semanal ? 'forecast semanal' : 'hl');

/** Las tablas que trae una hoja, por los títulos (en sus primeras filas): la columna de la llave y, junto a ella, la de la fecha (o semana) y la del valor. */
export function ubicarTablasJefa(filas: readonly (readonly ValorCelda[])[]): UbicacionTabla[] {
  const halladas = new Map<TipoTablaJefa, UbicacionTabla>();
  filas.slice(0, 15).forEach((v, r) => v.forEach((celda, i) => {
    const h = normal(celda);
    const tipo = TIPOS_TABLA_JEFA.find(t => TABLAS_JEFA[t].titulo === h);
    if (!tipo || halladas.has(tipo)) return;
    const cerca = (titulo: string, pasos: readonly number[]) => {
      for (const p of pasos) { const j = i + p; if (j >= 0 && j < v.length && normal(v[j]).startsWith(titulo)) return j; }
      return -1;
    };
    const periodo = cerca(tituloPeriodo(tipo), [-1, -2, -3, 1, 2, 3]);
    const valor = cerca(tituloValor(tipo), [1, 2, 3, -1, -2, -3]);
    if (periodo >= 0 && valor >= 0) halladas.set(tipo, { tipo, titulos: r, periodo, llave: i, valor });
  }));
  return [...halladas.values()];
}

/** Ce. + material (y semana): «AV112511», «AG0122221». */
const esLlave = (v: ValorCelda) => typeof v === 'string' && /^[a-z]{2}\d{2}\d{3,}$/i.test(v.trim());

/** Día de Excel de una fecha: número (2000 a 2099) o texto dd/mm/aaaa o aaaa-mm-dd. */
export function diaDeValor(v: ValorCelda): number | null {
  if (typeof v === 'number') return Number.isFinite(v) && v >= 36_526 && v < 73_051 ? Math.floor(v) : null;
  if (typeof v !== 'string') return null;
  const t = v.trim();
  let m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(t);
  if (m) return diaValido(Number(m[3]), Number(m[2]), Number(m[1]));
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  return m ? diaValido(Number(m[1]), Number(m[2]), Number(m[3])) : null;
}
function diaValido(a: number, m: number, d: number): number | null {
  if (a < 2000 || a > 2099 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const dia = diaDeIso(`${a}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`);
  return Number.isFinite(dia) ? dia : null;
}
const semanaDeValor = (v: ValorCelda): number | null => {
  const n = typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' ? Number(v.trim()) : NaN;
  return Number.isInteger(n) && n >= 1 && n <= 53 ? n : null;
};

/**
 * Sin títulos: la tabla de ese formato por el contenido de sus primeras filas (fecha o semana, llave y número en
 * columnas seguidas; en FRC Semanal la llave termina en la semana).
 */
export function ubicarPorContenido(filas: readonly (readonly ValorCelda[])[], tipo: TipoTablaJefa): UbicacionTabla | null {
  const semanal = TABLAS_JEFA[tipo].semanal;
  for (let r = 0; r < Math.min(filas.length, 40); r++) {
    const v = filas[r];
    for (let i = 0; i + 2 < v.length; i++) {
      const p = v[i], k = v[i + 1], x = v[i + 2];
      if (!esLlave(k) || typeof x !== 'number') continue;
      const s = semanal ? semanaDeValor(p) : null;
      if (semanal ? s !== null && String(k).trim().endsWith(String(s)) : diaDeValor(p) !== null) return { tipo, titulos: r - 1, periodo: i, llave: i + 1, valor: i + 2 };
    }
  }
  return null;
}

/**
 * Las filas de la tabla (después de sus títulos). El valor que no es número cuenta 0 (en el Excel, un texto o un error
 * en Hl da 0 en la hoja ZEXI); la fila sin fecha (o semana) o sin llave no se toma. FRC Semanal: cada semana se guarda
 * con su lunes, el de la semana con ese número más cercana a «referencia» (normalmente hoy).
 */
export function leerTablaJefa(filas: readonly (readonly ValorCelda[])[], u: UbicacionTabla, referencia: number, conTitulos: boolean): LecturaTablaJefa {
  const l: LecturaTablaJefa = { tipo: u.tipo, dia: [], clave: [], valor: [], repetidas: 0, descartadas: 0, enCero: 0, conTitulos };
  const semanal = TABLAS_JEFA[u.tipo].semanal;
  const lunes = new Map<number, number>();
  const vistas = new Set<string>();
  // Las fechas que Excel volteó al pegarlas (día y mes cambiados) se corrigen (fecha-volteada.ts).
  const fechas = correctorFechas(referencia);
  for (let r = u.titulos + 1; r < filas.length; r++) {
    const v = filas[r];
    const p = v[u.periodo] ?? null, k = v[u.llave] ?? null, x = v[u.valor] ?? null;
    if ([p, k, x].every(c => c === null || c === '')) continue;
    const clave = typeof k === 'string' || typeof k === 'number' ? String(k).trim() : '';
    let dia: number | null = null;
    if (semanal) {
      const s = semanaDeValor(p);
      if (s !== null) { dia = lunes.get(s) ?? lunesDeSemana(s, referencia); lunes.set(s, dia); }
    } else {
      dia = diaDeValor(p);
      if (dia !== null) dia = fechas.dia(dia);
    }
    if (dia === null || clave.length < 5) { l.descartadas++; continue; }
    const id = `${dia}|${normal(clave)}`;
    if (vistas.has(id)) { l.repetidas++; continue; }
    vistas.add(id);
    const valor = typeof x === 'number' && Number.isFinite(x) ? x : 0;
    if (typeof x !== 'number' && x !== null && x !== '') l.enCero++;
    l.dia.push(dia); l.clave.push(clave); l.valor.push(valor);
  }
  if (fechas.corregidas) l.corregidas = fechas.corregidas;
  return l;
}

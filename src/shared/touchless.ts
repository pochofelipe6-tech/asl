// «Operativa Touchless»: el pronóstico semanal (columna DP, en HL) por depósito, categoría y SKU. En Preventas (vista
// por canal) se suma a la preventa del día: cada tabla lleva una columna más con la preventa del CD más un día del
// Touchless (la semana que se elija dividida entre DIAS_TOUCHLESS). Los depósitos se pasan a CD con los mismos centros de la preventa (AG01 Barranquilla, AG03 y
// AV11 Santa Marta…); solo cuenta la Regional Norte.
import { catalogo } from './preventas-catalogo.ts';

export interface Touchless {
  archivo: string;
  /** Semanas en el orden del archivo (p. ej. 53, 2, 3…). */
  semanas: string[];
  /** HL por semana, CD y categoría. */
  porSemana: Record<string, Record<string, Record<string, number>>>;
  /** Depósitos de la Regional Norte que no tienen CD en la preventa (no se suman). */
  sinCd: string[];
}

/** Error cuando una hoja no tiene la cabecera del Touchless (el worker prueba con todas las hojas leídas). */
export const SIN_CABECERA_TOUCHLESS = 'No parece el archivo Operativa Touchless: falta la hoja con las columnas Deposito Codigo, Semana y DP.';

/** Días de venta de una semana (lunes a sábado): un día del Touchless es la semana dividida entre estos días. */
export const DIAS_TOUCHLESS = 6;

const llave = (v: unknown) => String(v ?? '').normalize('NFD').replace(/\p{M}/gu, '').toLowerCase().replace(/\s+/g, ' ').trim();

/** Lee la hoja de detalle (filas como las da sheet_to_json con header: 1). */
export function leerTouchless(filas: unknown[][], archivo: string, centros: Record<string, string> = catalogo.centers): Touchless {
  const inicio = filas.findIndex(f => Array.isArray(f) && ['deposito codigo', 'semana', 'dp'].every(n => f.some(v => llave(v) === n)));
  if (inicio < 0) throw new Error(SIN_CABECERA_TOUCHLESS);
  const cabecera = filas[inicio].map(llave);
  const deposito = cabecera.indexOf('deposito codigo'), semana = cabecera.indexOf('semana'), dp = cabecera.indexOf('dp');
  const regional = cabecera.indexOf('regional'), categoria = cabecera.indexOf('categoria');
  const porSemana: Touchless['porSemana'] = {}, semanas: string[] = [], sinCd = new Set<string>();
  for (const f of filas.slice(inicio + 1)) {
    if (!Array.isArray(f)) continue;
    const codigo = String(f[deposito] ?? '').trim().toUpperCase(), sem = String(f[semana] ?? '').trim(), valor = Number(f[dp]);
    if (!codigo || !/^\d+$/.test(sem) || !Number.isFinite(valor)) continue;
    if (regional >= 0 && llave(f[regional]) !== 'norte') continue;
    const cd = centros[codigo];
    if (!cd) { sinCd.add(codigo); continue; }
    const cat = String((categoria >= 0 ? f[categoria] : '') ?? '').trim() || 'Sin categoría';
    if (!porSemana[sem]) { porSemana[sem] = {}; semanas.push(sem); }
    const delCd = (porSemana[sem][cd] ??= {});
    delCd[cat] = (delCd[cat] ?? 0) + valor;
  }
  if (!semanas.length) throw new Error('El archivo Touchless no trae datos de la Regional Norte.');
  return { archivo, semanas, porSemana, sinCd: [...sinCd].sort() };
}

/**
 * HL del Touchless de cada CD en una semana; con "categoria", solo esa categoría; con "dias", el de un día (la semana
 * dividida entre esos días). Las llaves van sin tildes.
 */
export function touchlessPorCd(t: Touchless, semana: string, categoria = '', dias = 1): Map<string, { cd: string; hl: number }> {
  const salida = new Map<string, { cd: string; hl: number }>();
  for (const [cd, porCategoria] of Object.entries(t.porSemana[semana] ?? {})) {
    const hl = Object.entries(porCategoria).reduce((s, [cat, v]) => s + (!categoria || llave(cat) === llave(categoria) ? v : 0), 0) / dias;
    const clave = llave(cd), antes = salida.get(clave);
    salida.set(clave, { cd, hl: (antes?.hl ?? 0) + hl });
  }
  return salida;
}
export const llaveCd = llave;

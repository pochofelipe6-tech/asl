// Lo que WALL-E pide al abrir un módulo («abre inventario de Corozal», «abre bajas de noviembre en la pestaña…»): llega en
// la dirección (?walle=1&cd=Corozal&desde=2026-11-01&hasta=2026-11-30&pestana=Seg Día) y la página lo aplica una sola vez,
// cuando ya tiene sus listas. Enseguida se quita de la dirección: al recargar o cambiar un filtro ya no se vuelve a poner.
import { diaDeIso } from '../shared/t1';

export interface PedidoSora {
  /** Dimensión (cd, gerencia, motivo, planta, maquina, canal, categoria) → valores pedidos. */
  valores: Record<string, string[]>;
  desde: number | null;
  hasta: number | null;
  pestana: string | null;
}

const NO_VALORES = new Set(['walle', 'desde', 'hasta', 'pestana']);
function leer(): PedidoSora | null {
  const p = new URLSearchParams(location.search);
  if (p.get('walle') !== '1') return null;
  const valores: Record<string, string[]> = {};
  for (const [k, v] of p) if (!NO_VALORES.has(k) && v.trim()) (valores[k] ??= []).push(v.trim());
  const dia = (k: string) => { const v = p.get(k) ?? ''; return /^\d{4}-\d{2}-\d{2}$/.test(v) ? diaDeIso(v) : null; };
  const desde = dia('desde'), hasta = dia('hasta') ?? desde;
  history.replaceState(history.state, '', location.pathname + location.hash);
  return { valores, desde: desde ?? hasta, hasta, pestana: p.get('pestana')?.trim() || null };
}
let pendiente = leer();

/** Lo que pidió WALL-E (solo la primera vez: después da null). */
export function tomarPedidoSora(): PedidoSora | null {
  const p = pendiente;
  pendiente = null;
  return p;
}

/** Sin tildes, mayúsculas ni signos, para comparar nombres. */
export const comparable = (t: string) => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9ñ]+/g, ' ').trim();

/** Los de la lista que se pidieron (por su valor o por cualquiera de sus textos), sin repetir. */
export function elegirPedidos<T>(pedidos: readonly string[] | undefined, lista: readonly T[], textos: (x: T) => readonly string[] = x => [String(x)]): T[] {
  if (!pedidos?.length) return [];
  const buscados = new Set(pedidos.map(comparable));
  return lista.filter(x => textos(x).some(t => buscados.has(comparable(t))));
}

/** El rango pedido dentro de las fechas que hay (null si no se pidió fechas o quedan por fuera). */
export function rangoPedido(p: PedidoSora, min: number | null, max: number | null): { desde: number; hasta: number } | null {
  if (p.desde === null || p.hasta === null || min === null || max === null) return null;
  const desde = Math.max(min, Math.min(p.desde, p.hasta)), hasta = Math.min(max, Math.max(p.desde, p.hasta));
  return desde <= hasta ? { desde, hasta } : null;
}

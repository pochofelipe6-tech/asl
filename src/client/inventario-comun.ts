// Piezas compartidas por "Inventario Regional Norte" (inventario.ts) y "Carga de datos" (carga-datos.ts): formatos,
// creación de elementos y la descarga de los datos guardados (con copia en el navegador hasta que haya una carga nueva).
import { DIAS_SEMANA, MESES, diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';
import type { ColumnasInventario } from '../shared/inventario';
import type { ColumnasTransitos } from '../shared/transitos';
import type { ColumnasTablasTransitos } from '../shared/transitos-tablas';
import { TIPOS_FOTO } from '../shared/formatos-carga';
import type { ColumnasComplemento, ComplementosGuardados, TipoFoto } from '../shared/formatos-carga';
import type { ColumnasBaseDatos } from '../shared/base-datos';
import type { ColumnasViajes, ColumnasVttp } from '../shared/viajes';

export const SIN_CONEXION = 'Sin conexión con el servidor. Revisa tu red e inténtalo de nuevo.';

export const cifra = (n: number) => Math.round(n).toLocaleString('es-CO');
/** Hectolitros con un decimal. */
export const hl = (n: number) => n.toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const formatoPct = new Intl.NumberFormat('es-CO', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 });
export const pct = (n: number | null | undefined) => (n == null || !Number.isFinite(n) ? '—' : formatoPct.format(n));
export const dias = (n: number | null | undefined) => (n == null || !Number.isFinite(n) ? '—' : n.toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 }));
const formatoFecha = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' });
export const fecha = (dia: number) => formatoFecha.format(fechaDeDia(dia));
export const mayuscula = (t: string) => t.charAt(0).toUpperCase() + t.slice(1);
export const MES_CORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
export const fechaLarga = (dia: number) => `${mayuscula(DIAS_SEMANA[fechaDeDia(dia).getUTCDay()])}, ${fecha(dia)}`;
export const nombreMes = (mes: string) => `${mayuscula(MESES[Number(mes.slice(5, 7)) - 1])} ${mes.slice(0, 4)}`;
export const mesDeDia = (dia: number) => isoDeDia(dia).slice(0, 7);
export const plural = (n: number, uno: string, varios: string) => `${cifra(n)} ${n === 1 ? uno : varios}`;
export const formatoMomento = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
export const porTexto = new Intl.Collator('es', { numeric: true }).compare;

export function crear<K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] {
  const el = document.createElement(etiqueta);
  if (clase) el.className = clase;
  if (texto !== undefined) el.textContent = texto;
  return el;
}

/** Lo que dice el servidor de lo guardado: todas las cargas juntas y la última. */
export interface CargaInventario { archivo: string; filas: number; desde: string; hasta: string; usuario_nombre: string | null; creado_en: string; cargas?: number }

export interface EstadosInventario {
  inventario: CargaInventario | null; transitos: CargaInventario | null; tablas: CargaInventario | null; plantas: CargaInventario | null;
  /** Base Datos (los maestros que busca la hoja ZEXI). */
  baseDatos: CargaInventario | null;
  /** Los archivos que se guardan como foto (Capacidades País, Inventario Fiscal, Preventa, 4. Tránsitos) y las tablas de la jefa (ZLTIC, TMS CD, TMS Plantas, FRC Semanal). */
  complementos: Record<TipoFoto, CargaInventario | null>;
  /** Los viajes de cada Tran y los que mantiene la jefa (día 0), y el VTTP de cada día (viajes.ts). */
  viajes: CargaInventario | null; vttp: CargaInventario | null;
  /** El ZEXI que se sube en Productos bloqueados («Cargar ZEXI»): solo lo usa ese módulo. */
  bloqueados: CargaInventario | null;
}
export async function consultarEstados(): Promise<EstadosInventario> {
  const respuesta = await fetch('/api/inventario/estado');
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await respuesta.json().catch(() => ({}));
  if (!respuesta.ok) throw new Error(cuerpo.error || 'No se pudo consultar el inventario.');
  return {
    inventario: cuerpo.inventario ?? null, transitos: cuerpo.transitos ?? null, tablas: cuerpo.transitos_tablas ?? null, plantas: cuerpo.plantas ?? null, baseDatos: cuerpo.base_datos ?? null,
    complementos: Object.fromEntries(TIPOS_FOTO.map(t => [t, cuerpo[t] ?? null])) as Record<TipoFoto, CargaInventario | null>,
    viajes: cuerpo.viajes ?? null, vttp: cuerpo.vttp ?? null, bloqueados: cuerpo.bloqueados ?? null,
  };
}
export async function consultarEstado(): Promise<CargaInventario | null> {
  return (await consultarEstados()).inventario;
}

export const textoCarga = (c: CargaInventario | null) => c
  ? `Datos guardados: ${plural(c.filas, 'registro', 'registros')} del ${fecha(diaDeIso(c.desde))} al ${fecha(diaDeIso(c.hasta))}${c.cargas ? ` (${plural(c.cargas, 'carga', 'cargas')})` : ''} · última: ${c.archivo}, subida por ${c.usuario_nombre || 'sin nombre'} el ${formatoMomento.format(new Date(c.creado_en))}`
  : 'Aún no hay datos de inventario guardados.';

/** Copia de los datos en el navegador: se vuelven a descargar solo cuando alguien sube algo nuevo. */
const ALMACEN = 'inventario-datos';
export const pedirDatos = (carga: CargaInventario) => pedirColumnas<ColumnasInventario>('inventario', carga);
export const pedirTransitos = (carga: CargaInventario) => pedirColumnas<ColumnasTransitos>('transitos', carga);
export const pedirTablas = (carga: CargaInventario) => pedirColumnas<ColumnasTablasTransitos>('transitos_tablas', carga);
export const pedirPlantas = (carga: CargaInventario) => pedirColumnas<ColumnasInventario>('plantas', carga);
export const pedirComplemento = (tipo: TipoFoto, carga: CargaInventario) => pedirColumnas<ColumnasComplemento>(tipo, carga);
export const pedirBaseDatos = (carga: CargaInventario) => pedirColumnas<ColumnasBaseDatos>('base_datos', carga);
export const pedirViajes = (carga: CargaInventario) => pedirColumnas<ColumnasViajes>('viajes', carga);
export const pedirVttp = (carga: CargaInventario) => pedirColumnas<ColumnasVttp>('vttp', carga);
export const pedirBloqueados = (carga: CargaInventario) => pedirColumnas<ColumnasInventario>('bloqueados', carga);
/** Los archivos guardados como foto y las tablas de la jefa (los que fallan quedan sin datos: la página funciona con lo demás). */
export async function pedirComplementos(estados: EstadosInventario, tipos: readonly TipoFoto[] = TIPOS_FOTO): Promise<ComplementosGuardados> {
  const lista = await Promise.all(tipos.map(async t => {
    const c = estados.complementos[t];
    return [t, c ? await pedirComplemento(t, c).catch(() => null) : null] as const;
  }));
  return Object.fromEntries(lista);
}
async function pedirColumnas<T>(tipo: 'inventario' | 'bloqueados' | 'plantas' | 'transitos' | 'transitos_tablas' | 'base_datos' | 'viajes' | 'vttp' | TipoFoto, carga: CargaInventario): Promise<T> {
  const ruta = `/api/inventario/datos/${tipo}`;
  const url = `${ruta}?v=${encodeURIComponent(carga.creado_en)}`;
  const almacen = 'caches' in window ? await caches.open(ALMACEN).catch(() => null) : null;
  const guardada = await almacen?.match(url).catch(() => undefined);
  if (guardada) {
    try { return await guardada.json() as T; } catch { /* Copia dañada: se descarga de nuevo. */ }
  }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) {
    const cuerpo = await respuesta.json().catch(() => ({}));
    throw new Error(cuerpo.error || 'No se pudieron consultar los datos de inventario.');
  }
  if (almacen) {
    try {
      for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === ruta) await almacen.delete(vieja);
      await almacen.put(url, respuesta.clone());
    } catch { /* Sin espacio para la copia: la página funciona igual. */ }
  }
  return respuesta.json() as Promise<T>;
}

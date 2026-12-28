// Viajes en tránsito uno por uno, como la hoja DATA del «4. Tránsitos Regional Norte» de la jefa, y la regla con la que
// ella arma sus tránsitos (la tabla dinámica de la hoja Tránsitos, que pega como ZLTIC en el 1.1):
// - Su hoja DATA es el Tran de SAP del día (listado de tránsitos intercompañías) más unos viajes viejos que deja a mano
//   arriba, aunque el Tran ya no los traiga (el 04/12 y el 10/12/2026, los mismos 9: cinco de 2023, uno de 2024, uno de
//   agosto, uno de octubre y el 6110402579 del 03/11).
// - La tabla dinámica solo cuenta los meses del filtro Mes (noviembre y diciembre en diciembre: el mes del día y el
//   anterior). Por eso de esos 9 solo suma el del 03/11 (AV13 + 3617, 129,276 HL).
// - La hoja VTTP es lo que SAP devuelve al buscar las entregas de DATA: Entrega, Sec. y Transporte (el «Load»). Trae
//   justo las entregas de DATA que tienen transporte (216 de 225 el 10/12; ninguna de afuera), así que no dice si un
//   viaje sigue activo: da el transporte de cada viaje.
// Se guarda (t1_cargas, tipo «viajes») cada Tran del día con sus viajes, y en el día 0 la lista de viajes que la jefa
// mantiene (los de su DATA que no están en el Tran de ese día). El VTTP se guarda por día (tipo «vttp»).
import type { ValorCelda } from './hoja-xml.ts';
import { fechaDeDia } from './t1.ts';

/** Una fila del Tran (o de la hoja DATA): un material de una entrega. */
export interface Viaje {
  entrega: string; material: string; descripcion: string;
  /** FECHA S.M. (día de Excel): el día que salió. */
  salida: number | null;
  factura: string;
  /** Las columnas del Tran como las pega la jefa en DATA: CD Orig (DESTINO, «IAV13»), CD Origen (ALM, «BA35»), Alm Orig (Origen). */
  cdOrig: string; cdOrigen: string; almOrig: string;
  lote: string; cantidad: number; um: string; pedido: string;
  /** CD Dest (el segundo ALM: «AV13»; con el material es la llave) y Alm Dest (el segundo Destino). */
  cdDest: string; almDest: string; placa: string;
  /** Hectolitros (Cantidad × CC ÷ 100.000; en litros, ÷ 30 primero), como la columna AA de DATA. */
  hl: number;
  /** Nombres de origen y destino si el archivo los trae (la hoja DATA de la jefa). */
  origen: string; destino: string;
}
const TEXTOS = ['entrega', 'material', 'descripcion', 'factura', 'cdOrig', 'cdOrigen', 'almOrig', 'lote', 'um', 'pedido', 'cdDest', 'almDest', 'placa', 'origen', 'destino'] as const;
const NUMEROS = ['cantidad', 'hl'] as const;
const CAMPOS = [...TEXTOS, 'salida', ...NUMEROS] as const;
type Campo = (typeof CAMPOS)[number];

/** Llave del viaje en las tablas: Ce. destino + material. */
export const llaveViaje = (v: Pick<Viaje, 'cdDest' | 'material'>) => `${v.cdDest}${v.material}`.toUpperCase();
/** Entrega sin ceros a la izquierda ni espacios (SAP a veces la exporta con ceros). */
export function normalEntrega(x: unknown): string {
  const t = typeof x === 'number' && Number.isFinite(x) ? String(Math.round(x)) : String(x ?? '').trim();
  return /^\d+$/.test(t) ? t.replace(/^0+(?=\d)/, '') : t;
}

// ---------- Lo guardado: los viajes de cada Tran y la lista de los que mantiene la jefa (día 0) ----------

export type ColumnasViajes = { tipo: 'viajes'; version: 1; fecha: number[] } & { [K in Campo]: K extends 'salida' ? (number | null)[] : K extends (typeof NUMEROS)[number] ? number[] : string[] };
export const ESQUEMA_VIAJES = { filas: ['fecha', ...CAMPOS] } as const;
export const MAX_FILAS_VIAJES = 400_000;

/** Los viajes de un día (0: la lista de los que mantiene la jefa), para guardar. */
export function columnasViajes(dia: number, viajes: readonly Viaje[]): ColumnasViajes {
  const c = { tipo: 'viajes', version: 1, fecha: viajes.map(() => dia) } as Record<string, unknown>;
  for (const k of CAMPOS) c[k] = viajes.map(v => v[k]);
  return c as ColumnasViajes;
}

export function validarColumnasViajes(datos: unknown): string | null {
  const d = datos as Partial<ColumnasViajes> | null;
  if (!d || d.tipo !== 'viajes' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_VIAJES) return 'Las columnas no son válidas.';
  if (!d.fecha!.every(x => Number.isInteger(x) && x >= 0)) return 'Las fechas no son válidas.';
  for (const k of TEXTOS) { const col = d[k] as unknown[] | undefined; if (!Array.isArray(col) || col.length !== n || !col.every(x => typeof x === 'string' && x.length <= 200)) return `La columna ${k} no es válida.`; }
  for (const k of NUMEROS) { const col = d[k] as unknown[] | undefined; if (!Array.isArray(col) || col.length !== n || !col.every(x => typeof x === 'number' && Number.isFinite(x))) return `La columna ${k} no es válida.`; }
  const s = d.salida as unknown[] | undefined;
  if (!Array.isArray(s) || s.length !== n || !s.every(x => x === null || (Number.isInteger(x) && (x as number) > 0))) return 'La columna salida no es válida.';
  if (!d.entrega!.every(x => x.length > 0) || !d.material!.every(x => x.length > 0)) return 'Hay viajes sin entrega o sin material.';
  return null;
}

/** Los viajes guardados, por día (0 = los que mantiene la jefa). */
export function viajesPorDia(c: ColumnasViajes | null | undefined): Map<number, Viaje[]> {
  const r = new Map<number, Viaje[]>();
  if (!c) return r;
  c.fecha.forEach((dia, i) => {
    const v = Object.fromEntries(CAMPOS.map(k => [k, (c[k] as unknown[])[i]])) as unknown as Viaje;
    let lista = r.get(dia);
    if (!lista) { lista = []; r.set(dia, lista); }
    lista.push(v);
  });
  return r;
}

// ---------- VTTP ----------

/** Una fila del VTTP de SAP: la entrega, su posición (Sec.) en el transporte y el transporte («Load»). */
export interface FilaVttp { entrega: string; sec: string; transporte: string }
export interface ColumnasVttp { tipo: 'vttp'; version: 1; fecha: number[]; entrega: string[]; sec: string[]; transporte: string[] }
export const ESQUEMA_VTTP = { filas: ['fecha', 'entrega', 'sec', 'transporte'] } as const;
export const MAX_FILAS_VTTP = 200_000;

export function columnasVttp(dia: number, filas: readonly FilaVttp[]): ColumnasVttp {
  return { tipo: 'vttp', version: 1, fecha: filas.map(() => dia), entrega: filas.map(x => x.entrega), sec: filas.map(x => x.sec), transporte: filas.map(x => x.transporte) };
}
export function validarColumnasVttp(datos: unknown): string | null {
  const d = datos as Partial<ColumnasVttp> | null;
  if (!d || d.tipo !== 'vttp' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_VTTP) return 'Las columnas no son válidas.';
  if (!d.fecha!.every(x => Number.isInteger(x) && x > 0)) return 'Las fechas no son válidas.';
  for (const k of ['entrega', 'sec', 'transporte'] as const) { const col = d[k]; if (!Array.isArray(col) || col.length !== n || !col.every(x => typeof x === 'string' && x.length <= 40)) return `La columna ${k} no es válida.`; }
  if (!d.entrega!.every(x => x.length > 0)) return 'Hay filas sin entrega.';
  return null;
}
/** El VTTP de cada día, por entrega. */
export function vttpPorDia(c: ColumnasVttp | null | undefined): Map<number, Map<string, FilaVttp>> {
  const r = new Map<number, Map<string, FilaVttp>>();
  if (!c) return r;
  c.fecha.forEach((dia, i) => {
    let m = r.get(dia);
    if (!m) { m = new Map(); r.set(dia, m); }
    if (!m.has(c.entrega[i])) m.set(c.entrega[i], { entrega: c.entrega[i], sec: c.sec[i], transporte: c.transporte[i] });
  });
  return r;
}

const textoCelda = (x: unknown) => String(x ?? '').replace(/\s+/g, ' ').trim();
const titulo = (x: unknown) => textoCelda(x).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
/** Posiciones de Entrega, Sec. y Transporte en la fila de títulos (los de la hoja VTTP o los de SAP: VBELN, TPNUM, TKNUM). */
export function ubicarVttp(filas: readonly (readonly ValorCelda[])[]): { fila: number; entrega: number; sec: number; transporte: number } | null {
  for (let i = 0; i < Math.min(40, filas.length); i++) {
    const t = filas[i].map(titulo);
    const entrega = t.findIndex(x => /^(entrega|n[o°º.]*\s*entrega|vbeln)$/.test(x));
    if (entrega < 0) continue;
    // El transporte más cercano después de la entrega (la hoja VTTP de la jefa trae a la derecha una tabla dinámica con otra «Entrega»).
    const transporte = t.findIndex((x, k) => k > entrega && /^(transporte|n[o°º.]*\s*(de\s*)?transporte|tknum|load)$/.test(x));
    const antes = t.findIndex(x => /^(transporte|n[o°º.]*\s*(de\s*)?transporte|tknum)$/.test(x));
    const tr = transporte >= 0 && transporte - entrega <= 4 ? transporte : antes >= 0 && Math.abs(antes - entrega) <= 4 ? antes : -1;
    if (tr < 0) continue;
    const sec = t.findIndex((x, k) => Math.abs(k - entrega) <= 4 && /^(sec\.?|secuencia|pos\.?|posicion|tpnum)$/.test(x));
    return { fila: i, entrega, sec, transporte: tr };
  }
  return null;
}
/** Las filas del VTTP con entrega y transporte (la primera de cada entrega). */
export function leerVttp(filas: readonly (readonly ValorCelda[])[], u: NonNullable<ReturnType<typeof ubicarVttp>>): FilaVttp[] {
  const vistas = new Set<string>();
  const r: FilaVttp[] = [];
  for (const v of filas.slice(u.fila + 1)) {
    const entrega = normalEntrega(v[u.entrega]), transporte = normalEntrega(v[u.transporte]);
    if (!/^\d{5,}$/.test(entrega) || !/^\d+$/.test(transporte) || vistas.has(entrega)) continue;
    vistas.add(entrega);
    r.push({ entrega, sec: u.sec >= 0 ? textoCelda(v[u.sec]) : '', transporte });
  }
  return r;
}

// ---------- La hoja DATA del «4. Tránsitos» ----------

/** Columnas de la hoja DATA (B a P como el Tran, S y T los nombres, AA Hectolitros). */
const DATA = { material: 1, descripcion: 2, entrega: 3, fecha: 4, factura: 5, cdOrig: 6, cdOrigen: 7, almOrig: 8, lote: 9, cantidad: 10, um: 11, pedido: 12, cdDest: 13, almDest: 14, placa: 15, origen: 18, destino: 19, hl: 26 } as const;
const cifra = (x: unknown): number | null => (typeof x === 'number' && Number.isFinite(x) ? x : /^-?\d+(\.\d+)?$/.test(textoCelda(x)) ? Number(textoCelda(x)) : null);

/** Los viajes de la hoja DATA (fila 1 = títulos). Las filas sin entrega, material o Ce. destino no se toman. */
export function viajesDeData(filas: readonly (readonly ValorCelda[])[]): Viaje[] {
  const r: Viaje[] = [];
  for (const v of filas) {
    const entrega = normalEntrega(v[DATA.entrega]), material = textoCelda(v[DATA.material]), cdDest = textoCelda(v[DATA.cdDest]).toUpperCase();
    if (!/^\d{5,}$/.test(entrega) || !/^\d+$/.test(material) || !/^[A-Z]{2}\d{2}$/.test(cdDest)) continue;
    const salida = cifra(v[DATA.fecha]);
    r.push({
      entrega, material, descripcion: textoCelda(v[DATA.descripcion]), salida: salida && salida > 20000 && salida < 80000 ? Math.floor(salida) : null,
      factura: normalEntrega(v[DATA.factura]), cdOrig: textoCelda(v[DATA.cdOrig]), cdOrigen: textoCelda(v[DATA.cdOrigen]), almOrig: textoCelda(v[DATA.almOrig]),
      lote: textoCelda(v[DATA.lote]), cantidad: cifra(v[DATA.cantidad]) ?? 0, um: textoCelda(v[DATA.um]), pedido: normalEntrega(v[DATA.pedido]),
      cdDest, almDest: textoCelda(v[DATA.almDest]), placa: textoCelda(v[DATA.placa]), hl: cifra(v[DATA.hl]) ?? 0,
      origen: textoCelda(v[DATA.origen]).replace(/^#.*/, ''), destino: textoCelda(v[DATA.destino]).replace(/^#.*/, ''),
    });
  }
  return r;
}

/** Los viajes de DATA que la jefa mantiene a mano: los que no están en el Tran de ese día. */
export function mantenidosDeData(data: readonly Viaje[], tran: readonly Viaje[]): Viaje[] {
  const enTran = new Set(tran.map(v => v.entrega));
  return data.filter(v => !enTran.has(v.entrega));
}

// ---------- Los tránsitos de un día ----------

const mesNumero = (dia: number) => { const f = fechaDeDia(dia); return f.getUTCFullYear() * 12 + f.getUTCMonth(); };
/** ¿Lo cuenta la tabla dinámica de la jefa? Su filtro Mes deja el mes del día y el anterior. */
export const entraPorMes = (salida: number | null, dia: number) => salida !== null && mesNumero(salida) >= mesNumero(dia) - 1 && mesNumero(salida) <= mesNumero(dia);

export type EstadoViaje = 'tran' | 'mantenido' | 'fuera';
export interface ViajeDelDia extends Viaje { estado: EstadoViaje; transporte: string; sec: string }
export interface TransitosDelDia {
  dia: number;
  /** Los del Tran y los que mantiene la jefa (los que no suman por mes, con estado «fuera»), como su hoja DATA: primero los mantenidos. */
  viajes: ViajeDelDia[];
  /** El día del VTTP con que se sacó el transporte (null si no hay). */
  vttp: number | null;
  /** Llave → HL de lo que suma (Tran + mantenidos del mes), de mayor a menor: el ZLTIC del día. */
  zltic: { clave: string; valor: number }[];
}

/**
 * Los tránsitos de un día como la tabla dinámica de la jefa: los viajes del Tran de ese día más los que ella mantiene
 * (si no salen en ese Tran) que salieron en el mes del día o en el anterior. El transporte sale del VTTP de ese día o del
 * último antes (solo es informativo: no cambia lo que suma).
 */
export function transitosDelDia(dia: number, tran: readonly Viaje[], mantenidos: readonly Viaje[], vttp?: Map<number, Map<string, FilaVttp>>): TransitosDelDia {
  let diaVttp: number | null = null;
  for (const d of vttp?.keys() ?? []) if (d <= dia && (diaVttp === null || d > diaVttp)) diaVttp = d;
  const vt = diaVttp !== null ? vttp!.get(diaVttp)! : null;
  const enTran = new Set(tran.map(v => v.entrega));
  const con = (v: Viaje, estado: EstadoViaje): ViajeDelDia => ({ ...v, estado, transporte: vt?.get(v.entrega)?.transporte ?? '', sec: vt?.get(v.entrega)?.sec ?? '' });
  const viajes = [
    ...mantenidos.filter(v => !enTran.has(v.entrega)).map(v => con(v, entraPorMes(v.salida, dia) ? 'mantenido' : 'fuera')),
    ...tran.map(v => con(v, 'tran')),
  ];
  return { dia, viajes, vttp: diaVttp, zltic: zlticDeViajes(viajes.filter(v => v.estado !== 'fuera')) };
}

/** Llave (Ce. destino + material) → HL, de mayor a menor, como el ZLTIC. */
export function zlticDeViajes(viajes: readonly Viaje[]): { clave: string; valor: number }[] {
  const m = new Map<string, number>();
  for (const v of viajes) m.set(llaveViaje(v), (m.get(llaveViaje(v)) ?? 0) + v.hl);
  return [...m].map(([clave, valor]) => ({ clave, valor })).sort((a, b) => b.valor - a.valor);
}

// ---------- Los viajes mantenidos a mano que el 3.1 ya no cuenta ----------

/** Más HL que esto de diferencia no es redondeo: el 3.1 a veces trae los tránsitos de una llave en HL enteros. */
const MARGEN_HL = 1;

/**
 * Las entregas de la lista de viajes mantenidos a mano que el 3.1 ya no cuenta en su último día. Su hoja Llave TSO trae
 * los tránsitos de cada llave ese día, con los viajes que se mantienen a mano: si un viaje ya no suma ahí, se quitó de la
 * hoja DATA del «4. Tránsitos» y la lista guardada quedó vieja (el 28/12/2026, el 8922240001 del 20/11 a Montería, 9
 * productos y 186,6 HL: el 3.1 traía en 0 cinco de esas llaves). Solo se miran los viajes que sumarían ese día (no salen
 * en el Tran y entran por el filtro Mes) y las llaves que trae el 3.1 (las demás no dicen nada).
 * - Con el Tran de ese día: se quita el viaje si sin él sus llaves quedan más cerca del 3.1 que con él (por más de 1 HL).
 * - Sin el Tran: se quita si en alguna de sus llaves el 3.1 trae menos que el viaje solo (con 1 HL de margen). Si no,
 *   no se puede saber y se deja.
 */
export function mantenidosQueNoCuenta(dia: number, mantenidos: readonly Viaje[], llaves: ReadonlyMap<string, number>, tran: readonly Viaje[] | null): Set<string> {
  const enTran = new Set((tran ?? []).map(v => v.entrega));
  // Cada viaje que sumaría ese día: llave → HL.
  const viajes = new Map<string, Map<string, number>>();
  for (const v of mantenidos) {
    if (enTran.has(v.entrega) || !entraPorMes(v.salida, dia)) continue;
    let m = viajes.get(v.entrega);
    if (!m) viajes.set(v.entrega, m = new Map());
    m.set(llaveViaje(v), (m.get(llaveViaje(v)) ?? 0) + v.hl);
  }
  const fuera = new Set<string>();
  if (!tran?.length) {
    for (const [entrega, m] of viajes) if ([...m].some(([k, hl]) => llaves.has(k) && llaves.get(k)! + MARGEN_HL < hl)) fuera.add(entrega);
    return fuera;
  }
  // Lo que suma cada llave con el Tran y todos los viajes que siguen en la lista; se van quitando los que sobran.
  const suma = new Map<string, number>();
  const sumar = (k: string, hl: number) => suma.set(k, (suma.get(k) ?? 0) + hl);
  for (const v of tran) sumar(llaveViaje(v), v.hl);
  for (const m of viajes.values()) for (const [k, hl] of m) sumar(k, hl);
  for (const [entrega, m] of viajes) {
    let con = 0, sin = 0;
    for (const [k, hl] of m) {
      if (!llaves.has(k)) continue;
      const l = llaves.get(k)!, s = suma.get(k) ?? 0;
      con += Math.abs(l - s); sin += Math.abs(l - (s - hl));
    }
    if (con - sin > MARGEN_HL) { fuera.add(entrega); for (const [k, hl] of m) sumar(k, -hl); }
  }
  return fuera;
}

/**
 * El ZLTIC guardado de un día sin los viajes que se quitan de la lista de mantenidos a mano: a cada llave se le resta lo
 * que sumaba el viaje. Solo se restan los que ese día sí sumaban (no salen en su Tran, entran por el filtro Mes y sus
 * llaves traen al menos lo del viaje); si no se resta ninguno, null (ese día queda como está).
 */
export function zlticSinViajes(guardado: readonly { clave: string; valor: number }[], dia: number, tran: readonly Viaje[], mantenidos: readonly Viaje[], quitar: ReadonlySet<string>): { clave: string; valor: number }[] | null {
  const suma = new Map<string, number>();
  for (const x of guardado) { const k = x.clave.trim().toUpperCase(); suma.set(k, (suma.get(k) ?? 0) + x.valor); }
  const porEntrega = new Map<string, Map<string, number>>();
  for (const v of transitosDelDia(dia, tran, mantenidos).viajes) {
    if (v.estado !== 'mantenido' || !quitar.has(v.entrega)) continue;
    let m = porEntrega.get(v.entrega);
    if (!m) porEntrega.set(v.entrega, m = new Map());
    m.set(llaveViaje(v), (m.get(llaveViaje(v)) ?? 0) + v.hl);
  }
  let restados = 0;
  for (const m of porEntrega.values()) {
    if (![...m].every(([k, hl]) => (suma.get(k) ?? 0) >= hl - 0.01)) continue;
    for (const [k, hl] of m) suma.set(k, (suma.get(k) ?? 0) - hl);
    restados++;
  }
  if (!restados) return null;
  return [...suma].filter(([, valor]) => valor > 1e-6).map(([clave, valor]) => ({ clave, valor })).sort((a, b) => b.valor - a.valor);
}

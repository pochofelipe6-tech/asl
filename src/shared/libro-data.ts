// La hoja DATA del «4. Tránsitos Regional Norte» armada en la app para un día, con las mismas columnas y fórmulas que
// la de la jefa (A a AR):
// - A a P: los viajes (los que ella mantiene a mano arriba, después el Tran del día), como los pega de SAP.
// - Q a AR: lo que ella saca con fórmulas. De Base Datos: Factor, Presentación y HL (hoja Fuente), Origen, Destino y
//   Gerencia (hoja CDs), Categoria, Empaque y Categoría (hoja Data SKUs). De las hojas de su libro: Lead Time (Routes),
//   Agotados (Fuente!AJ) y Load, Fecha Load, Prioridad y Destino TMS (VTTP). Las demás son cuentas de la misma fila.
// - Lo que ella busca en otros archivos (Solicitud No Show, TSO; y en VTTP, lo del plan TMS) se toma de su última DATA
//   por entrega y material; si el viaje es nuevo, queda en 0 (lo mismo que da su BUSCARV cuando no encuentra).
// - Cada fila toma el formato (colores) de la misma entrega y material en su DATA; las nuevas, el de una fila del Tran.
// Con estas filas se recalculan todas sus tablas dinámicas (libro-tablas.ts).
import type { FilaLibro, HojaLibro, ValorLibro } from './libro-excel.ts';
import type { Registro } from './libro-tablas.ts';
import { titulosData } from './libro-transitos.ts';
import type { TablaBaseDatos } from './base-datos.ts';
import type { FilaVttp, ViajeDelDia } from './viajes.ts';
import { MESES, fechaDeDia } from './t1.ts';

export const NA = '#N/D';
const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const vacia = (v: unknown) => v === null || v === undefined || String(v).trim() === '';
/** Lo que devuelve BUSCARV: la celda vacía da 0. */
const buscado = (v: ValorLibro | undefined): ValorLibro => (vacia(v) ? 0 : v!);
/** Un código que en Excel es número (entrega, material, factura…) se deja como número, como lo pega ella. */
const comoEnExcel = (t: string): ValorLibro => (/^\d{1,15}$/.test(t) ? Number(t) : t);
const num = (v: ValorLibro | undefined) => (typeof v === 'number' ? v : typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim()) ? Number(v) : null);
const div = (a: ValorLibro, b: ValorLibro): ValorLibro => {
  const x = num(a), y = num(b);
  if (x === null || y === null) return typeof a === 'string' && a.startsWith('#') ? a : typeof b === 'string' && b.startsWith('#') ? b : '#¡VALOR!';
  return y === 0 ? '#¡DIV/0!' : x / y;
};

/** Columnas de DATA (desde 0). */
export const COL = {
  llave: 0, material: 1, descripcion: 2, entrega: 3, fecha: 4, factura: 5, cdOrig: 6, cdOrigen: 7, almOrig: 8, lote: 9, cantidad: 10, um: 11,
  pedido: 12, cdDest: 13, almDest: 14, placa: 15, factor: 16, cajas: 17, origen: 18, destino: 19, viajes: 20, mesNum: 21, mes: 22,
  presentacion: 23, hlUnidad: 24, barr: 25, hectolitros: 26, categoria: 27, gerencia: 28, diasTransito: 29, llave2: 30, llaveRuta: 31,
  leadTime: 32, empaque: 33, categoria2: 34, agotados: 35, load: 36, noShow: 37, fechaLoad: 38, anio: 39, focos: 40, tso: 41, destinoTms: 42, prioridad: 43,
} as const;
const ANCHO = 44;
const compararCodigo = (a: string, b: string) => (a.length - b.length) || (a < b ? -1 : a > b ? 1 : 0);
/** Columnas de la hoja VTTP que pega de SAP (K a M) y las que busca en el plan TMS (N a P). */
export const VTTP = { entrega: 10, sec: 11, transporte: 12, fecha: 13, prioridad: 14, destino: 15 } as const;

export interface FuentesData {
  /** La hoja DATA de la plantilla (su última DATA: títulos, formatos y lo que trae de otros archivos). */
  data: HojaLibro;
  /** Los viajes del día: primero los que ella mantiene, después los del Tran (transitosDelDia). */
  viajes: readonly ViajeDelDia[];
  dia: number;
  /** Las hojas de Base Datos guardada (Fuente, CDs y, si viene, Data SKUs). */
  base: readonly TablaBaseDatos[];
  /** Hojas de su libro: Routes, Fuente (Agotados en AJ) y VTTP (la que arma vttpDelDia). */
  routes?: HojaLibro; fuente?: HojaLibro; vttp?: readonly FilaLibro[];
}

/** Primera fila por llave (como BUSCARV). */
function indice(filas: Iterable<readonly (string | number | null)[]>, col: number): Map<string, readonly (string | number | null)[]> {
  const m = new Map<string, readonly (string | number | null)[]>();
  for (const v of filas) { const k = normal(v[col]); if (k && !m.has(k)) m.set(k, v); }
  return m;
}
const filasDe = (h: HojaLibro | undefined, desde = 1) => (h?.filas ?? []).filter(f => f[0] >= desde).map(f => f[1]);

/** Lo que su DATA ya trae, por entrega + material (formato y lo que viene de otros archivos) y por material o centro. */
function aprendido(data: HojaLibro) {
  const porViaje = new Map<string, FilaLibro>(), porMaterial = new Map<string, ValorLibro[]>(), porCentro = new Map<string, { nombre: ValorLibro; gerencia?: ValorLibro }>();
  let normal_: FilaLibro | null = null;
  for (const f of data.filas) {
    if (f[0] < 1) continue;
    const v = f[1];
    const entrega = String(v[COL.entrega] ?? '').trim(), material = String(v[COL.material] ?? '').trim();
    if (!entrega || !material) continue;
    const k = `${entrega}|${material}`;
    if (!porViaje.has(k)) porViaje.set(k, f);
    if (!porMaterial.has(normal(material))) porMaterial.set(normal(material), v);
    const cdOrigen = normal(v[COL.cdOrigen]), cdDest = normal(v[COL.cdDest]);
    if (cdOrigen && !porCentro.has(cdOrigen) && !String(v[COL.origen] ?? '').startsWith('#')) porCentro.set(cdOrigen, { nombre: v[COL.origen] ?? null });
    if (cdDest && !String(v[COL.destino] ?? '').startsWith('#')) porCentro.set(cdDest, { nombre: v[COL.destino] ?? null, gerencia: v[COL.gerencia] ?? null });
    normal_ = f;
  }
  return { porViaje, porMaterial, porCentro, estiloNormal: normal_?.[2] ?? [] };
}

/** La hoja VTTP del día: lo que trae SAP (K a M) y lo del plan TMS (N a P) de su última VTTP por entrega (si no, 0). */
export function vttpDelDia(plantilla: HojaLibro, filas: Iterable<FilaVttp>): FilaLibro[] {
  const previas = new Map<string, readonly ValorLibro[]>();
  let estilo: number[] = [];
  for (const f of plantilla.filas) {
    if (f[0] < 1 || vacia(f[1][VTTP.entrega])) continue;
    const k = String(f[1][VTTP.entrega]).trim();
    if (!previas.has(k)) previas.set(k, f[1]);
    if (!estilo.length) estilo = f[2];
  }
  const r: FilaLibro[] = [];
  let i = 1;
  for (const x of filas) {
    const p = previas.get(x.entrega);
    const v: ValorLibro[] = Array(VTTP.destino + 1).fill(null);
    v[VTTP.entrega] = comoEnExcel(x.entrega); v[VTTP.sec] = x.sec; v[VTTP.transporte] = comoEnExcel(x.transporte);
    v[VTTP.fecha] = buscado(p?.[VTTP.fecha]); v[VTTP.prioridad] = buscado(p?.[VTTP.prioridad]); v[VTTP.destino] = buscado(p?.[VTTP.destino]);
    r.push([i++, v, estilo.slice(0, VTTP.destino + 1)]);
  }
  return r;
}

/** Las filas de DATA del día (desde la fila 2) y sus registros para las tablas dinámicas. */
export function construirData(f: FuentesData): { filas: FilaLibro[]; registros: Registro[] } {
  const ap = aprendido(f.data);
  const hoja = (n: string) => f.base.find(h => normal(h.nombre) === n)?.filas.map(x => x.valores) ?? [];
  const fuente = indice(hoja('fuente'), 0), cds = indice(hoja('cds'), 1), skus = indice(hoja('data skus'), 0);
  const routes = indice(filasDe(f.routes, 0), 0);
  const agotados = new Set(filasDe(f.fuente, 1).map(v => normal(v[35])).filter(Boolean));
  const vttp = indice((f.vttp ?? []).map(x => x[1]), VTTP.entrega);
  const titulos = titulosData(f.data.filas.find(x => x[0] === 0)?.[1] ?? []);

  /** BUSCARV(material; hoja; col): Base Datos, o lo que ya traía su DATA, o #N/D. */
  const deMaterial = (m: string, tabla: Map<string, readonly (string | number | null)[]>, col: number, colData: number, siFalta: ValorLibro = NA): ValorLibro => {
    const fila = tabla.get(normal(m));
    if (fila) return buscado(fila[col]);
    const previa = ap.porMaterial.get(normal(m));
    return previa && !vacia(previa[colData]) ? previa[colData]! : siFalta;
  };
  const nombreCentro = (c: string): ValorLibro => { const x = cds.get(normal(c)); return x ? buscado(x[4]) : ap.porCentro.get(normal(c))?.nombre ?? NA; };
  const gerencia = (c: string): ValorLibro => { const x = cds.get(normal(c)); return x ? buscado(x[5]) : ap.porCentro.get(normal(c))?.gerencia ?? 0; };

  const filas: FilaLibro[] = [];
  const registros: Registro[] = [];
  let entregaAnterior: string | null = null;
  // Arriba los que ella mantiene, en su orden; después el Tran ordenado por fecha, como lo deja ella (y por entrega y
  // material dentro del mismo día).
  const tran = f.viajes.filter(x => x.estado === 'tran').sort((a, b) => (a.salida ?? 0) - (b.salida ?? 0) || compararCodigo(a.entrega, b.entrega) || compararCodigo(a.material, b.material));
  [...f.viajes.filter(x => x.estado !== 'tran'), ...tran].forEach((x, i) => {
    const v: ValorLibro[] = Array(ANCHO).fill(null);
    const previa = ap.porViaje.get(`${x.entrega}|${x.material}`);
    const p = previa?.[1];
    const salida = x.salida;
    const llave = `${x.cdDest}${x.material}`;
    v[COL.llave] = llave; v[COL.material] = comoEnExcel(x.material); v[COL.descripcion] = x.descripcion; v[COL.entrega] = comoEnExcel(x.entrega);
    v[COL.fecha] = salida; v[COL.factura] = comoEnExcel(x.factura); v[COL.cdOrig] = x.cdOrig; v[COL.cdOrigen] = x.cdOrigen; v[COL.almOrig] = x.almOrig;
    v[COL.lote] = x.lote; v[COL.cantidad] = x.cantidad; v[COL.um] = x.um; v[COL.pedido] = comoEnExcel(x.pedido); v[COL.cdDest] = x.cdDest;
    v[COL.almDest] = x.almDest; v[COL.placa] = x.placa;
    // Los que ella pega con otro tipo (texto en vez de número) se dejan como en su DATA.
    if (p) for (const c of [COL.material, COL.entrega, COL.factura, COL.pedido, COL.lote, COL.almOrig, COL.almDest]) if (p[c] !== null && String(p[c]) === String(v[c])) v[c] = p[c];
    v[COL.factor] = deMaterial(x.material, fuente, 4, COL.factor);
    v[COL.cajas] = div(v[COL.cantidad], v[COL.factor]);
    v[COL.origen] = nombreCentro(x.cdOrigen);
    v[COL.destino] = nombreCentro(x.cdDest);
    v[COL.viajes] = x.entrega === entregaAnterior ? 0 : 1;
    entregaAnterior = x.entrega;
    const fecha = salida !== null ? fechaDeDia(salida) : null;
    v[COL.mesNum] = fecha ? fecha.getUTCMonth() + 1 : '#¡VALOR!';
    v[COL.mes] = fecha ? MESES[fecha.getUTCMonth()] : '#¡VALOR!';
    v[COL.presentacion] = deMaterial(x.material, fuente, 5, COL.presentacion);
    v[COL.hlUnidad] = deMaterial(x.material, fuente, 8, COL.hlUnidad);
    v[COL.barr] = x.um === 'L' ? 30 : 1;
    const hl = num(v[COL.hlUnidad]);
    v[COL.hectolitros] = hl !== null ? (x.cantidad / (v[COL.barr] as number)) * hl : x.hl;
    v[COL.categoria] = deMaterial(x.material, skus, 7, COL.categoria);
    v[COL.gerencia] = gerencia(x.cdDest);
    v[COL.diasTransito] = salida !== null ? f.dia - salida : '#¡VALOR!';
    v[COL.llave2] = llave;
    v[COL.llaveRuta] = `${x.cdOrigen}${x.cdDest}`;
    const ruta = routes.get(normal(v[COL.llaveRuta]));
    v[COL.leadTime] = ruta ? buscado(ruta[10]) : NA;
    v[COL.empaque] = deMaterial(x.material, skus, 5, COL.empaque, 0);
    v[COL.categoria2] = deMaterial(x.material, skus, 2, COL.categoria2);
    v[COL.agotados] = agotados.has(normal(x.material)) ? v[COL.material] : 0;
    const vt = vttp.get(normal(x.entrega));
    v[COL.load] = vt ? buscado(vt[VTTP.transporte]) : 0;
    v[COL.noShow] = p ? p[COL.noShow] ?? 0 : 0;
    v[COL.fechaLoad] = vt ? buscado(vt[VTTP.fecha]) : 0;
    v[COL.anio] = fecha ? fecha.getUTCFullYear() : '#¡VALOR!';
    v[COL.focos] = p ? p[COL.focos] ?? 0 : 0;
    v[COL.tso] = p ? p[COL.tso] ?? 0 : 0;
    v[COL.destinoTms] = vt ? buscado(vt[VTTP.destino]) : 0;
    v[COL.prioridad] = vt ? buscado(vt[VTTP.prioridad]) : 0;
    filas.push([i + 1, v, (previa?.[2] ?? ap.estiloNormal).slice(0, ANCHO)]);
    registros.push(Object.fromEntries(titulos.map((t, k) => [t, v[k] ?? null])));
  });
  return { filas, registros };
}

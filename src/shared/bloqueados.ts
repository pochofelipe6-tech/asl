// Productos bloqueados (Warehouse → /bloqueados): el inventario del ZEXI que ya guarda la app en Service Level
// (Inventario Regional Norte) visto por condición de SAP, en HL y día por día:
// - Disponible para venta: libre utilización (PT Piso).
// - En calidad: in control-cal (novedad de calidad, reempaque, rentas o revisión de averías).
// - Bloqueado: no saldrá al mercado; queda pendiente de baja.
// Aquí solo van los cálculos; la página es src/client/bloqueados.ts. Los motivos de bloqueo y de calidad que se escriben
// en el detalle se guardan como una hoja manual (id «bloqueados:motivos», /api/inventario/hojas).
import { CDS_PLANTA } from './inventario.ts';
import type { ColumnasInventario, FilaInventario } from './inventario.ts';
import type { Linea } from './sora.ts';
import { isoDeDia } from './t1.ts';

export type Condicion = 'disponible' | 'calidad' | 'bloqueado';
export const CONDICIONES: readonly Condicion[] = ['disponible', 'calidad', 'bloqueado'];
export const NOMBRE_CONDICION: Record<Condicion, string> = { disponible: 'Disponible para venta', calidad: 'En calidad', bloqueado: 'Bloqueado' };
/** Cómo se llama cada condición en SAP (columnas del ZEXI). */
export const CONDICION_SAP: Record<Condicion, string> = { disponible: 'Libre utilización', calidad: 'In control-cal', bloqueado: 'Bloqueado' };

/** Un material en un almacén de un CD, un día. Cantidades en HL. */
export interface FilaBloqueo {
  fecha: number; cd: string; centro: string; alm: string; codigo: string; descripcion: string;
  disponible: number; calidad: number; bloqueado: number;
}

/** Las filas del inventario guardado (columnas) con lo que usa este módulo; deja fuera las que están en cero. */
export function filasBloqueos(c: ColumnasInventario): FilaBloqueo[] {
  const materiales = c.materiales.map(m => { const i = m.indexOf('|'); return i < 0 ? [m, ''] : [m.slice(0, i), m.slice(i + 1)]; });
  const filas: FilaBloqueo[] = [];
  for (let i = 0; i < c.fecha.length; i++) {
    const disponible = c.piso[i] || 0, calidad = c.calidad[i] || 0, bloqueado = c.bloqueado[i] || 0;
    if (!disponible && !calidad && !bloqueado) continue;
    const [codigo, descripcion] = materiales[c.material[i]];
    filas.push({
      fecha: c.fecha[i], cd: c.cds[c.cd[i]], centro: c.centros[c.centro[i]], alm: c.alm && c.alms ? c.alms[c.alm[i]] ?? '' : '',
      codigo, descripcion, disponible, calidad, bloqueado,
    });
  }
  return filas;
}

const porTexto = new Intl.Collator('es', { numeric: true }).compare;
const PLANTAS = new Set(CDS_PLANTA);

// ---------- Almacén virtual: por cómo termina el almacén ----------

/**
 * Los tipos de almacén virtual, por sus dos últimos dígitos: 01 producto, 22 envase, 23 multiempaque y 99 PFN. Otro
 * final (como los 28 de las plantas) sale aparte como «Otros (terminan en 28)».
 */
export const TIPOS_ALMACEN: readonly { tipo: string; nombre: string; terminan: readonly string[] }[] = [
  { tipo: '01', nombre: 'Producto', terminan: ['01'] },
  { tipo: '22', nombre: 'Envase', terminan: ['22'] },
  { tipo: '23', nombre: 'Multiempaque', terminan: ['23'] },
  { tipo: '99', nombre: 'PFN', terminan: ['99'] },
];
/** El filtro con que abre la página: solo Producto (lo que cuenta el Excel). */
export const ALMACEN_POR_DEFECTO = '01';
/** El tipo de un almacén («4101» → «01», «4199» → «99»; sin almacén, Producto, como la hoja ZEXI). */
export function tipoAlmacen(alm: string): string {
  const fin = alm.trim().slice(-2);
  if (!fin) return ALMACEN_POR_DEFECTO;
  return TIPOS_ALMACEN.find(t => t.terminan.includes(fin))?.tipo ?? fin;
}
export const nombreTipoAlmacen = (tipo: string) => TIPOS_ALMACEN.find(t => t.tipo === tipo)?.nombre ?? `Otros (terminan en ${tipo})`;
/** «terminan en 01». */
export const finesTipoAlmacen = (tipo: string) => `terminan en ${(TIPOS_ALMACEN.find(t => t.tipo === tipo)?.terminan ?? [tipo]).join(' o ')}`;

export interface OpcionesBloqueos { dias: number[]; cds: string[]; plantas: string[]; almacenes: string[]; skus: { codigo: string; descripcion: string }[] }
/**
 * Días con datos, CD (las plantas aparte, como en Inventario), tipos de almacén (los cuatro siempre; otros si salen) y
 * los SKU (por código, con su descripción más reciente).
 */
export function opcionesBloqueos(filas: readonly FilaBloqueo[]): OpcionesBloqueos {
  const dias = new Set<number>(), cds = new Set<string>(), tipos = new Set<string>(TIPOS_ALMACEN.map(t => t.tipo));
  const skus = new Map<string, { fecha: number; descripcion: string }>();
  const conocidos = tipos.size;
  for (const f of filas) {
    dias.add(f.fecha); cds.add(f.cd); tipos.add(tipoAlmacen(f.alm));
    const s = skus.get(f.codigo);
    if (!s || (f.fecha >= s.fecha && f.descripcion)) skus.set(f.codigo, { fecha: f.fecha, descripcion: f.descripcion || s?.descripcion || '' });
  }
  const lista = [...cds].sort(porTexto);
  return {
    dias: [...dias].sort((a, b) => a - b),
    cds: lista.filter(c => !PLANTAS.has(c)), plantas: lista.filter(c => PLANTAS.has(c)),
    almacenes: [...[...tipos].slice(0, conocidos), ...[...tipos].slice(conocidos).sort(porTexto)],
    skus: [...skus].map(([codigo, s]) => ({ codigo, descripcion: s.descripcion })).sort((a, b) => porTexto(a.codigo, b.codigo)),
  };
}

/**
 * Los filtros de la página. CD y almacén vacíos: todos (los CD sin las plantas, como en Inventario); almacén = tipos.
 * SKU vacío o sin dar: todos.
 */
export interface FiltrosBloqueos {
  dia: number; cds: readonly string[]; almacenes: readonly string[]; condicion: Condicion | null; skus?: readonly string[];
  /** Los días del seguimiento diario (p. ej. un mes); sin él, los últimos DIAS_SEGUIMIENTO días hasta «dia». */
  seguimiento?: { desde: number; hasta: number };
}
/** El filtro de SKU como conjunto (null: todos). */
const conjuntoSkus = (skus: readonly string[] | undefined) => (skus?.length ? new Set(skus) : null);

export interface Cantidades { disponible: number; calidad: number; bloqueado: number; total: number }
export interface ProductoBloqueo { codigo: string; descripcion: string; valor: number; porCd: { cd: string; valor: number }[] }
/** Una fila del detalle: el material en el CD (sumando sus almacenes), con lo que tiene en calidad y bloqueado. */
export interface DetalleBloqueo { clave: string; cd: string; codigo: string; descripcion: string; almacenes: string[]; calidad: number; bloqueado: number }
export interface ResultadoBloqueos {
  dia: number;
  /** Las tarjetas: día, CD y almacén (la condición no las cambia; solo resalta la suya). */
  tarjetas: Cantidades & { materiales: number };
  /** Por CD, con todos los filtros (con una condición, solo esa). De mayor a menor. */
  porCd: ({ cd: string } & Cantidades)[];
  /** Todos los productos con la condición elegida (sin condición, lo bloqueado), de mayor a menor. */
  productos: ProductoBloqueo[];
  /** La distribución: solo día y CD (no se mueve con el almacén ni la condición). */
  distribucion: Cantidades;
  /** Por tipo de almacén virtual: la condición elegida o, sin condición, calidad + bloqueado; con sus almacenes. */
  porAlmacen: { tipo: string; valor: number; calidad: number; bloqueado: number; almacenes: { alm: string; valor: number }[] }[];
  /** Día por día en los días del seguimiento (sin ellos, los últimos DIAS_SEGUIMIENTO hasta el día elegido): CD y almacén. */
  diario: ({ fecha: number } & Cantidades)[];
  /** Lo que está en calidad o bloqueado (con una condición de calidad o bloqueo, solo esa). De más a menos bloqueado. */
  detalle: DetalleBloqueo[];
}

/** Cuántos días de calendario muestra el seguimiento diario. */
export const DIAS_SEGUIMIENTO = 31;
export const claveDetalle = (cd: string, codigo: string) => `${cd}|${codigo}`;
const cero = (): Cantidades => ({ disponible: 0, calidad: 0, bloqueado: 0, total: 0 });
function sumar(a: Cantidades, f: Pick<FilaBloqueo, 'disponible' | 'calidad' | 'bloqueado'>) {
  a.disponible += f.disponible; a.calidad += f.calidad; a.bloqueado += f.bloqueado; a.total += f.disponible + f.calidad + f.bloqueado;
}
/** Lo de la condición elegida (sin condición, el total). */
export const deCondicion = (c: Pick<Cantidades, Condicion | 'total'>, condicion: Condicion | null) => (condicion ? c[condicion] : c.total);
/** Lo que se ve de una fila con la condición elegida: sin condición, todo; con una, solo esa. */
const soloCondicion = (f: Cantidades, condicion: Condicion | null): Cantidades => (condicion
  ? { ...cero(), [condicion]: f[condicion], total: f[condicion] }
  : f);

export function calcularBloqueos(filas: readonly FilaBloqueo[], filtro: FiltrosBloqueos): ResultadoBloqueos {
  const cds = filtro.cds.length ? new Set(filtro.cds) : null;
  const almacenes = filtro.almacenes.length ? new Set(filtro.almacenes) : null;
  const cdOk = (cd: string) => (cds ? cds.has(cd) : !PLANTAS.has(cd));
  const almOk = (alm: string) => !almacenes || almacenes.has(tipoAlmacen(alm));
  const skus = conjuntoSkus(filtro.skus);
  const { condicion, dia } = filtro;
  const desde = filtro.seguimiento?.desde ?? dia - DIAS_SEGUIMIENTO + 1, hasta = filtro.seguimiento?.hasta ?? dia;

  const tarjetas = cero(), distribucion = cero();
  const materiales = new Set<string>();
  const porCd = new Map<string, Cantidades>();
  const productos = new Map<string, ProductoBloqueo & { cds: Map<string, number> }>();
  const porAlmacen = new Map<string, { valor: number; calidad: number; bloqueado: number; almacenes: Map<string, number> }>();
  const diario = new Map<number, Cantidades>();
  const detalle = new Map<string, DetalleBloqueo>();

  for (const f of filas) {
    const enDiario = f.fecha >= desde && f.fecha <= hasta;
    if ((f.fecha !== dia && !enDiario) || !cdOk(f.cd) || (skus && !skus.has(f.codigo))) continue;
    if (f.fecha === dia) sumar(distribucion, f);
    if (!almOk(f.alm)) continue;
    if (enDiario) {
      let d = diario.get(f.fecha);
      if (!d) diario.set(f.fecha, d = cero());
      sumar(d, f);
    }
    if (f.fecha !== dia) continue;

    sumar(tarjetas, f);
    materiales.add(f.codigo);
    const visto = soloCondicion({ disponible: f.disponible, calidad: f.calidad, bloqueado: f.bloqueado, total: f.disponible + f.calidad + f.bloqueado }, condicion);
    if (condicion && !visto.total) continue;
    let c = porCd.get(f.cd);
    if (!c) porCd.set(f.cd, c = cero());
    sumar(c, visto);

    // Productos: la condición elegida (sin condición, lo bloqueado: lo que pide seguimiento).
    const valor = f[condicion ?? 'bloqueado'];
    if (valor > 0) {
      let p = productos.get(f.codigo);
      if (!p) productos.set(f.codigo, p = { codigo: f.codigo, descripcion: f.descripcion, valor: 0, porCd: [], cds: new Map() });
      p.valor += valor;
      p.cds.set(f.cd, (p.cds.get(f.cd) ?? 0) + valor);
    }

    const enAlm = condicion ? f[condicion] : f.calidad + f.bloqueado;
    if (enAlm > 0) {
      const tipo = tipoAlmacen(f.alm);
      const a = porAlmacen.get(tipo) ?? { valor: 0, calidad: 0, bloqueado: 0, almacenes: new Map() };
      a.valor += enAlm;
      if (!condicion || condicion === 'calidad') a.calidad += f.calidad;
      if (!condicion || condicion === 'bloqueado') a.bloqueado += f.bloqueado;
      if (f.alm) a.almacenes.set(f.alm, (a.almacenes.get(f.alm) ?? 0) + enAlm);
      porAlmacen.set(tipo, a);
    }

    const calidad = condicion === 'bloqueado' ? 0 : f.calidad, bloqueado = condicion === 'calidad' ? 0 : f.bloqueado;
    if (calidad > 0 || bloqueado > 0) {
      const clave = claveDetalle(f.cd, f.codigo);
      let x = detalle.get(clave);
      if (!x) detalle.set(clave, x = { clave, cd: f.cd, codigo: f.codigo, descripcion: f.descripcion, almacenes: [], calidad: 0, bloqueado: 0 });
      x.calidad += calidad;
      x.bloqueado += bloqueado;
      if (f.alm && !x.almacenes.includes(f.alm)) x.almacenes.push(f.alm);
    }
  }

  const deMayor = (a: number, b: number) => b - a;
  return {
    dia,
    tarjetas: { ...tarjetas, materiales: materiales.size },
    porCd: [...porCd].map(([cd, c]) => ({ cd, ...c })).sort((a, b) => deMayor(a.total, b.total) || porTexto(a.cd, b.cd)),
    productos: [...productos.values()]
      .map(({ cds: m, ...p }) => ({ ...p, porCd: [...m].map(([cd, valor]) => ({ cd, valor })).sort((a, b) => deMayor(a.valor, b.valor)) }))
      .sort((a, b) => deMayor(a.valor, b.valor) || porTexto(a.codigo, b.codigo)),
    distribucion,
    porAlmacen: [...porAlmacen]
      .map(([tipo, a]) => ({ tipo, ...a, almacenes: [...a.almacenes].map(([alm, valor]) => ({ alm, valor })).sort((x, y) => deMayor(x.valor, y.valor) || porTexto(x.alm, y.alm)) }))
      .sort((a, b) => deMayor(a.valor, b.valor) || porTexto(a.tipo, b.tipo)),
    diario: [...diario].map(([fecha, c]) => ({ fecha, ...c })).sort((a, b) => a.fecha - b.fecha),
    detalle: [...detalle.values()]
      .map(x => ({ ...x, almacenes: x.almacenes.sort(porTexto) }))
      .sort((a, b) => deMayor(a.bloqueado, b.bloqueado) || deMayor(a.calidad, b.calidad) || porTexto(a.cd, b.cd) || porTexto(a.codigo, b.codigo)),
  };
}

// ---------- En calidad y bloqueado frente al día anterior (por CD y por SKU) ----------

/** Una fila de las tablas: HL en calidad, HL bloqueados, el total (calidad + bloqueado) y ese total el día anterior. */
export interface FilaVsAnterior {
  calidad: number; bloqueado: number; total: number;
  /** El total del día anterior con datos (null si no hay día anterior). */
  antes: number | null;
  /** (total − antes) / antes; null si no hay día anterior o si antes era 0 (es nuevo). */
  cambio: number | null;
}
export interface TablasVsAnterior {
  dia: number; diaAntes: number | null;
  porCd: ({ cd: string } & FilaVsAnterior)[];
  porSku: ({ codigo: string; descripcion: string } & FilaVsAnterior)[];
  total: FilaVsAnterior;
}
const filaVs = (calidad: number, bloqueado: number, antes: number | null): FilaVsAnterior => {
  const total = calidad + bloqueado;
  return { calidad, bloqueado, total, antes, cambio: antes === null || antes <= 0 ? null : (total - antes) / antes };
};

/**
 * Las dos tablas del seguimiento: por CD y por SKU, lo que está en calidad y bloqueado el día elegido y cuánto cambió
 * el total frente al día anterior con datos (como «Vs día anterior (del total de HL)» del Excel). Usan la fecha, los CD,
 * los almacenes y los SKU de los filtros (no la condición). Quedan también las filas que ayer tenían y hoy no (bajan 100 %).
 */
export function tablasVsAnterior(filas: readonly FilaBloqueo[], filtro: Pick<FiltrosBloqueos, 'dia' | 'cds' | 'almacenes' | 'skus'>, diaAntes: number | null): TablasVsAnterior {
  const cds = filtro.cds.length ? new Set(filtro.cds) : null;
  const almacenes = filtro.almacenes.length ? new Set(filtro.almacenes) : null;
  const skus = conjuntoSkus(filtro.skus);
  const hoyCd = new Map<string, { calidad: number; bloqueado: number }>(), antesCd = new Map<string, number>();
  const hoySku = new Map<string, { descripcion: string; calidad: number; bloqueado: number }>(), antesSku = new Map<string, number>();
  const descripciones = new Map<string, string>();
  for (const f of filas) {
    if (!f.calidad && !f.bloqueado) continue;
    if (f.fecha !== filtro.dia && f.fecha !== diaAntes) continue;
    if (cds ? !cds.has(f.cd) : PLANTAS.has(f.cd)) continue;
    if (almacenes && !almacenes.has(tipoAlmacen(f.alm))) continue;
    if (skus && !skus.has(f.codigo)) continue;
    if (f.fecha === filtro.dia) {
      const c = hoyCd.get(f.cd) ?? { calidad: 0, bloqueado: 0 };
      c.calidad += f.calidad; c.bloqueado += f.bloqueado;
      hoyCd.set(f.cd, c);
      const s = hoySku.get(f.codigo) ?? { descripcion: f.descripcion, calidad: 0, bloqueado: 0 };
      s.calidad += f.calidad; s.bloqueado += f.bloqueado;
      hoySku.set(f.codigo, s);
    } else {
      antesCd.set(f.cd, (antesCd.get(f.cd) ?? 0) + f.calidad + f.bloqueado);
      antesSku.set(f.codigo, (antesSku.get(f.codigo) ?? 0) + f.calidad + f.bloqueado);
      if (!descripciones.has(f.codigo)) descripciones.set(f.codigo, f.descripcion);
    }
  }
  const hay = diaAntes !== null;
  const orden = (a: FilaVsAnterior, b: FilaVsAnterior) => b.total - a.total || (b.antes ?? 0) - (a.antes ?? 0);
  const porCd = [...new Set([...hoyCd.keys(), ...antesCd.keys()])]
    .map(cd => { const h = hoyCd.get(cd); return { cd, ...filaVs(h?.calidad ?? 0, h?.bloqueado ?? 0, hay ? antesCd.get(cd) ?? 0 : null) }; })
    .sort((a, b) => orden(a, b) || porTexto(a.cd, b.cd));
  const porSku = [...new Set([...hoySku.keys(), ...antesSku.keys()])]
    .map(codigo => {
      const h = hoySku.get(codigo);
      return { codigo, descripcion: h?.descripcion ?? descripciones.get(codigo) ?? '', ...filaVs(h?.calidad ?? 0, h?.bloqueado ?? 0, hay ? antesSku.get(codigo) ?? 0 : null) };
    })
    .sort((a, b) => orden(a, b) || porTexto(a.codigo, b.codigo));
  const suma = (k: 'calidad' | 'bloqueado') => porCd.reduce((s, x) => s + x[k], 0);
  return { dia: filtro.dia, diaAntes, porCd, porSku, total: filaVs(suma('calidad'), suma('bloqueado'), hay ? [...antesCd.values()].reduce((s, v) => s + v, 0) : null) };
}

// ---------- Bloqueado total por CD y fecha (la tabla dinámica «Bloqueado Total» del Excel) ----------

/** Cuántos días de calendario (hasta la fecha de corte) muestra la tabla por fecha. */
export const DIAS_POR_FECHA = 10;
export interface TablaPorFecha {
  /** Los días con datos, de más viejo a más nuevo (las columnas). */
  dias: number[];
  /** Por CD, los HL en calidad + bloqueados de cada día (0: nada ese día). De mayor a menor por la suma de los días. */
  filas: { cd: string; valores: number[] }[];
  /** El «Total general» de cada día. */
  total: number[];
}
/**
 * Por CD (filas) y día (columnas), lo que está en calidad y bloqueado en los días dados. Usa los CD, los almacenes y
 * los SKU de los filtros (no la condición), como las tablas frente al día anterior.
 */
export function tablaPorFecha(filas: readonly FilaBloqueo[], filtro: Pick<FiltrosBloqueos, 'cds' | 'almacenes' | 'skus'>, dias: readonly number[]): TablaPorFecha {
  const cds = filtro.cds.length ? new Set(filtro.cds) : null;
  const almacenes = filtro.almacenes.length ? new Set(filtro.almacenes) : null;
  const skus = conjuntoSkus(filtro.skus);
  const columna = new Map(dias.map((d, i) => [d, i]));
  const porCd = new Map<string, number[]>();
  for (const f of filas) {
    if (!f.calidad && !f.bloqueado) continue;
    const i = columna.get(f.fecha);
    if (i === undefined) continue;
    if (cds ? !cds.has(f.cd) : PLANTAS.has(f.cd)) continue;
    if (almacenes && !almacenes.has(tipoAlmacen(f.alm))) continue;
    if (skus && !skus.has(f.codigo)) continue;
    let v = porCd.get(f.cd);
    if (!v) porCd.set(f.cd, v = dias.map(() => 0));
    v[i] += f.calidad + f.bloqueado;
  }
  const suma = (v: readonly number[]) => v.reduce((s, x) => s + x, 0);
  const lista = [...porCd].map(([cd, valores]) => ({ cd, valores, n: suma(valores) }))
    .sort((a, b) => b.n - a.n || porTexto(a.cd, b.cd))
    .map(({ cd, valores }) => ({ cd, valores }));
  return { dias: [...dias], filas: lista, total: dias.map((_, i) => lista.reduce((s, x) => s + x.valores[i], 0)) };
}

// ---------- Motivos de bloqueo y de calidad (hoja manual «bloqueados:motivos») ----------

export const ID_MOTIVOS = 'bloqueados:motivos';
export const MAX_MOTIVO = 200;
export interface Motivo { bloqueo: string; calidad: string; usuario: string; actualizado: string }
export interface ListaMotivos { motivos: Record<string, Motivo> }

/** Lee lo guardado (lo que no tenga la forma esperada se ignora). */
export function leerMotivos(datos: unknown): ListaMotivos {
  const motivos: Record<string, Motivo> = {};
  const crudo = (datos as { motivos?: unknown } | null)?.motivos;
  if (crudo && typeof crudo === 'object' && !Array.isArray(crudo)) {
    for (const [clave, v] of Object.entries(crudo as Record<string, unknown>)) {
      if (!v || typeof v !== 'object') continue;
      const m = v as Record<string, unknown>;
      const texto = (x: unknown) => (typeof x === 'string' ? x.trim().slice(0, MAX_MOTIVO) : '');
      const motivo = { bloqueo: texto(m.bloqueo), calidad: texto(m.calidad), usuario: texto(m.usuario), actualizado: texto(m.actualizado) };
      if (motivo.bloqueo || motivo.calidad) motivos[clave] = motivo;
    }
  }
  return { motivos };
}

/** La lista con el motivo de ese material en ese CD cambiado (si quedan los dos vacíos, se quita). */
export function conMotivo(l: ListaMotivos, clave: string, cual: 'bloqueo' | 'calidad', texto: string, usuario: string, momento: string): ListaMotivos {
  const antes = l.motivos[clave] ?? { bloqueo: '', calidad: '', usuario: '', actualizado: '' };
  const limpio = texto.replace(/\s+/g, ' ').trim().slice(0, MAX_MOTIVO);
  if (antes[cual] === limpio) return l;
  const nuevo = { ...antes, [cual]: limpio, usuario, actualizado: momento };
  const motivos = { ...l.motivos };
  if (nuevo.bloqueo || nuevo.calidad) motivos[clave] = nuevo; else delete motivos[clave];
  return { motivos };
}

/** Los motivos ya escritos, de más a menos usados (para sugerirlos al escribir uno nuevo). */
export function motivosUsados(l: ListaMotivos, cual: 'bloqueo' | 'calidad'): string[] {
  const cuenta = new Map<string, number>();
  for (const m of Object.values(l.motivos)) if (m[cual]) cuenta.set(m[cual], (cuenta.get(m[cual]) ?? 0) + 1);
  return [...cuenta].sort((a, b) => b[1] - a[1] || porTexto(a[0], b[0])).map(([t]) => t);
}

// ---------- Causas de bloqueo (los motivos de bloqueo del detalle) ----------

export const SIN_MOTIVO = 'Sin motivo';
/** Las causas de bloqueo que se eligen en el detalle (las columnas de la tabla de motivos, en este orden). */
export const CAUSAS_BLOQUEO: readonly string[] = ['Averías', 'Rentas', 'Nativa', 'Calidad', 'Otros', 'Obsolescencia'];
const OTROS = 'Otros';
export interface CausaCd { cd: string; hl: number; skus: number }
export interface CausaBloqueo { causa: string; sinMotivo: boolean; hl: number; skus: number; porCd: CausaCd[] }
export interface CausasBloqueo { causas: CausaBloqueo[]; total: number; skus: number }
/** El motivo para comparar: sin importar mayúsculas, tildes ni espacios de más. */
export const llaveMotivo = (t: string) => t.normalize('NFD').replace(/\p{M}/gu, '').replace(/\s+/g, ' ').trim().toLocaleLowerCase('es');

/** Cuántas letras hay que cambiar, quitar o poner para pasar de un texto al otro. */
function distancia(a: string, b: string): number {
  let antes = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const fila = [i];
    for (let j = 1; j <= b.length; j++) fila[j] = Math.min(antes[j] + 1, fila[j - 1] + 1, antes[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    antes = fila;
  }
  return antes[b.length];
}
/**
 * La causa de la lista que corresponde a un motivo escrito, sin importar mayúsculas, tildes ni una o dos letras de
 * diferencia (los escritos a mano antes de la lista: «Averias», «Obsolesencia»). null si no se parece a ninguna.
 */
export function causaDeLista(texto: string): string | null {
  const k = llaveMotivo(texto);
  if (!k) return null;
  let mejor: string | null = null, menor = Infinity;
  for (const c of CAUSAS_BLOQUEO) {
    const d = distancia(k, llaveMotivo(c));
    if (d < menor) { menor = d; mejor = c; }
  }
  return menor <= (k.length >= 6 ? 2 : 1) ? mejor : null;
}
/** La causa con que cuenta un motivo guardado (de bloqueo o de calidad): la de la lista, «Otros» si es otro texto, null si no tiene. */
const causaDe = (l: ListaMotivos, clave: string, cual: 'bloqueo' | 'calidad' = 'bloqueo') => {
  const texto = l.motivos[clave]?.[cual].trim() ?? '';
  return texto ? causaDeLista(texto) ?? OTROS : null;
};

/**
 * Los HL bloqueados del detalle (con sus filtros) por causa de bloqueo y, en cada una, por CD. Un motivo escrito que no
 * se parece a ninguna causa de la lista cuenta en «Otros». De más a menos HL; lo que aún no tiene motivo va al final.
 */
export function causasBloqueo(detalle: readonly DetalleBloqueo[], l: ListaMotivos): CausasBloqueo {
  const grupos = new Map<string, { hl: number; skus: number; cds: Map<string, CausaCd> }>();
  let total = 0, skus = 0;
  for (const x of detalle) {
    if (!(x.bloqueado > 0)) continue;
    const causa = causaDe(l, x.clave) ?? SIN_MOTIVO;
    let g = grupos.get(causa);
    if (!g) grupos.set(causa, g = { hl: 0, skus: 0, cds: new Map() });
    g.hl += x.bloqueado;
    g.skus++;
    const c = g.cds.get(x.cd) ?? { cd: x.cd, hl: 0, skus: 0 };
    c.hl += x.bloqueado;
    c.skus++;
    g.cds.set(x.cd, c);
    total += x.bloqueado;
    skus++;
  }
  const causas = [...grupos].map(([causa, g]) => ({
    causa, sinMotivo: causa === SIN_MOTIVO, hl: g.hl, skus: g.skus,
    porCd: [...g.cds.values()].sort((a, b) => b.hl - a.hl || porTexto(a.cd, b.cd)),
  })).sort((a, b) => Number(a.sinMotivo) - Number(b.sinMotivo) || b.hl - a.hl || porTexto(a.causa, b.causa));
  return { causas, total, skus };
}

/** Una fila de la tabla de motivos: HL en calidad, bloqueados y total, y los de cada causa (orden de CAUSAS_BLOQUEO). */
export interface FilaMotivos { cd: string; calidad: number; bloqueado: number; total: number; porCausa: number[]; sinMotivo: number }
export interface TablaMotivos { filas: FilaMotivos[]; total: FilaMotivos }
/**
 * La tabla de HL por motivo y CD (como la del Excel): por CD, los HL en calidad, los bloqueados, el total y los HL de
 * cada motivo, sumando los bloqueados (por su motivo de bloqueo) y los en calidad (por su motivo de calidad), más los
 * que aún no tienen motivo; así cada fila de motivos suma el total. Con el detalle de la página (sus filtros).
 * De más a menos bloqueado.
 */
export function tablaMotivos(detalle: readonly DetalleBloqueo[], l: ListaMotivos): TablaMotivos {
  const nueva = (cd: string): FilaMotivos => ({ cd, calidad: 0, bloqueado: 0, total: 0, porCausa: CAUSAS_BLOQUEO.map(() => 0), sinMotivo: 0 });
  const porCd = new Map<string, FilaMotivos>();
  const total = nueva('Total');
  for (const x of detalle) {
    if (!(x.calidad > 0) && !(x.bloqueado > 0)) continue;
    let f = porCd.get(x.cd);
    if (!f) porCd.set(x.cd, f = nueva(x.cd));
    const partes = [{ hl: x.bloqueado, cual: 'bloqueo' as const }, { hl: x.calidad, cual: 'calidad' as const }]
      .filter(p => p.hl > 0).map(p => ({ hl: p.hl, causa: causaDe(l, x.clave, p.cual) }));
    for (const y of [f, total]) {
      y.calidad += x.calidad;
      y.bloqueado += x.bloqueado;
      y.total += x.calidad + x.bloqueado;
      for (const p of partes) if (p.causa) y.porCausa[CAUSAS_BLOQUEO.indexOf(p.causa)] += p.hl; else y.sinMotivo += p.hl;
    }
  }
  return { filas: [...porCd.values()].sort((a, b) => b.bloqueado - a.bloqueado || b.total - a.total || porTexto(a.cd, b.cd)), total };
}

// ---------- Para el resumen de Walle (Warehouse) ----------

const hlTexto = (n: number) => `${n.toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} HL`;
const pctTexto = (parte: number, total: number) => `${(total ? (parte / total) * 100 : 0).toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} %`;
const fechaTexto = (dia: number) => isoDeDia(dia).split('-').reverse().join('/');

/**
 * Lo principal de Productos bloqueados con el inventario que ya tiene Walle: lo bloqueado y en calidad del último día
 * (sin plantas), el cambio frente al día anterior con datos y dónde está lo más bloqueado. Para revisar si lo bloqueado
 * subió más de 2 %; va bien si bajó más de 2 %.
 */
export function resumenBloqueos(inventario: readonly FilaInventario[]): Linea[] {
  let dia = -Infinity, antes = -Infinity;
  for (const f of inventario) {
    if (f.fecha > dia) { antes = dia; dia = f.fecha; } else if (f.fecha < dia && f.fecha > antes) antes = f.fecha;
  }
  if (!Number.isFinite(dia)) return [];
  const filas: FilaBloqueo[] = [];
  for (const f of inventario) {
    if (f.fecha !== dia && f.fecha !== antes) continue;
    filas.push({ fecha: f.fecha, cd: f.cd, centro: f.centro, alm: f.zexi.alm, codigo: f.codigo, descripcion: f.descripcion, disponible: f.piso, calidad: f.calidad, bloqueado: f.bloqueado });
  }
  const r = calcularBloqueos(filas, { dia, cds: [], almacenes: [], condicion: null });
  const t = r.tarjetas;
  if (!t.total) return [];
  const previo = Number.isFinite(antes) ? calcularBloqueos(filas, { dia: antes, cds: [], almacenes: [], condicion: null }).tarjetas : null;
  const cambio = previo && previo.bloqueado ? (t.bloqueado - previo.bloqueado) / previo.bloqueado : null;
  const textoCambio = previo ? `; ${t.bloqueado - previo.bloqueado >= 0 ? '+' : '−'}${hlTexto(Math.abs(t.bloqueado - previo.bloqueado))} vs. el día anterior` : '';
  const masCd = [...r.porCd].sort((a, b) => b.bloqueado - a.bloqueado)[0];
  const masProducto = r.productos[0];
  const lineas: Linea[] = [
    { texto: `Bloqueado del ${fechaTexto(dia)}: ${hlTexto(t.bloqueado)} (${pctTexto(t.bloqueado, t.total)} del inventario sin plantas${textoCambio}).`, nivel: cambio === null ? 'info' : cambio > 0.02 ? 'alerta' : cambio < -0.02 ? 'bien' : 'info', principal: true },
    { texto: `En calidad: ${hlTexto(t.calidad)} (${pctTexto(t.calidad, t.total)}).`, nivel: 'info' },
  ];
  if (masCd?.bloqueado > 0) {
    lineas.push({ texto: `Más bloqueado en ${masCd.cd} (${hlTexto(masCd.bloqueado)})${masProducto ? `; el producto con más: ${masProducto.descripcion || masProducto.codigo} (${hlTexto(masProducto.valor)})` : ''}.`, nivel: 'info' });
  }
  // Las tablas de arriba de la página: calidad + bloqueado frente al día anterior, y el CD que más subió.
  if (Number.isFinite(antes)) {
    const vs = tablasVsAnterior(filas, { dia, cds: [], almacenes: [] }, antes);
    const pct = (c: number) => `${c >= 0 ? '+' : '−'}${Math.round(Math.abs(c) * 100).toLocaleString('es-CO')} %`;
    const sube = vs.porCd.filter(x => x.cambio !== null && x.cambio > 0).sort((a, b) => (b.cambio ?? 0) - (a.cambio ?? 0))[0];
    if (vs.total.cambio !== null) {
      lineas.push({
        texto: `En calidad y bloqueado: ${hlTexto(vs.total.total)} (${pct(vs.total.cambio)} vs. el día anterior)${sube ? `; el CD que más subió: ${sube.cd} (${pct(sube.cambio!)})` : '; ningún CD subió'}.`,
        nivel: vs.total.cambio > 0.02 ? 'alerta' : vs.total.cambio < -0.02 ? 'bien' : 'info',
      });
    }
  }
  return lineas;
}

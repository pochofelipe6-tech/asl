// Seguimiento de averías (Warehouse → /averias): las novedades en la recepción de vehículos de T1 que registran los CD
// con el formulario «REGISTRO DE AVERIAS - REGIONAL NORTE» (las mismas preguntas del Forms, src/shared/formularios.ts).
// Aquí se leen las respuestas guardadas (formularios_respuestas) y se calculan las tarjetas y los gráficos de la página.
import { CAUSAS_AVERIAS } from './formularios.ts';
import { diaDeIso, isoDeDia } from './t1.ts';

export interface FilaAveria {
  id: string;
  /** Día de la fecha de recepción (días desde 1899-12-30, como en el resto de la app). */
  dia: number;
  origen: string; cd: string; placa: string; trailer: string;
  /** «Si», «No» o vacío. */
  parales: string;
  transporte: string; sku: string;
  vencimiento: number | null;
  revisar: number | null; afectadas: number | null; unidades: number | null;
  causa: string; descripcion: string;
  usuario: string; creado: string;
}

export interface RegistroAveria { id: string; creado_en: string; usuario_nombre?: string | null; respuestas: Record<string, unknown> }

const texto = (v: unknown) => (typeof v === 'string' ? v.trim() : typeof v === 'number' ? String(v) : '');
const numero = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) && v >= 0 ? v : null);
const diaDe = (v: unknown) => (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) ? diaDeIso(v) : null);

/** Las respuestas guardadas, como filas. Las que no traen fecha de recepción se ubican en el día en que se registraron (Colombia). */
export function filasDeAverias(registros: readonly RegistroAveria[]): FilaAveria[] {
  const filas: FilaAveria[] = [];
  for (const x of registros) {
    const r = x.respuestas ?? {};
    const creado = Date.parse(x.creado_en);
    const dia = diaDe(r.fecha) ?? (Number.isFinite(creado) ? diaDeIso(new Date(creado - 5 * 3_600_000).toISOString().slice(0, 10)) : null);
    if (dia === null) continue;
    filas.push({
      id: x.id, dia, origen: texto(r.origen) || 'Sin origen', cd: texto(r.destino) || 'Sin CD',
      placa: texto(r.placa).toUpperCase(), trailer: texto(r.trailer).toUpperCase(), parales: texto(r.parales), transporte: texto(r.transporte),
      sku: texto(r.sku), vencimiento: diaDe(r.vencimiento),
      revisar: numero(r.estibas_revisar), afectadas: numero(r.estibas_afectadas), unidades: numero(r.unidades),
      causa: texto(r.causa) || 'Sin causa', descripcion: texto(r.descripcion), usuario: texto(x.usuario_nombre), creado: x.creado_en,
    });
  }
  return filas;
}

// ---------- Filtros y opciones ----------

/** Lo que miden los gráficos: cuántas novedades, o las unidades o estibas afectadas. */
export type MedidaAverias = 'novedades' | 'unidades' | 'afectadas';
export const NOMBRE_MEDIDA: Record<MedidaAverias, string> = { novedades: 'Novedades', unidades: 'Unidades afectadas', afectadas: 'Estibas afectadas' };
export interface FiltroAverias { desde: number; hasta: number; cds: readonly string[]; origenes: readonly string[]; causas: readonly string[] }
export interface OpcionesAverias { desde: number | null; hasta: number | null; cds: string[]; origenes: string[]; causas: string[] }

const porTexto = new Intl.Collator('es', { numeric: true }).compare;
const ordenCausa = (c: string) => { const i = (CAUSAS_AVERIAS as readonly string[]).indexOf(c); return i < 0 ? 99 : i; };

export function opcionesAverias(filas: readonly FilaAveria[]): OpcionesAverias {
  let desde: number | null = null, hasta: number | null = null;
  const cds = new Set<string>(), origenes = new Set<string>(), causas = new Set<string>();
  for (const f of filas) {
    desde = desde === null ? f.dia : Math.min(desde, f.dia);
    hasta = hasta === null ? f.dia : Math.max(hasta, f.dia);
    cds.add(f.cd); origenes.add(f.origen); causas.add(f.causa);
  }
  return {
    desde, hasta, cds: [...cds].sort(porTexto), origenes: [...origenes].sort(porTexto),
    causas: [...causas].sort((a, b) => ordenCausa(a) - ordenCausa(b) || porTexto(a, b)),
  };
}

// ---------- El cálculo ----------

export interface Totales { novedades: number; unidades: number; afectadas: number; revisar: number }
/** porCausa: lo mismo, por causa (para apilar las barras por causa con cualquier medida). */
export interface Grupo extends Totales { nombre: string; porCausa: Record<string, Totales> }
export interface DiaAverias extends Totales { dia: number }
export interface MesAverias extends Totales { mes: string; porCausa: Record<string, Totales> }
export interface ResultadoAverias {
  tarjetas: Totales & { conParales: number; sinParales: number; cds: number };
  porDia: DiaAverias[];
  porCausa: Grupo[];
  porCd: Grupo[];
  porOrigen: Grupo[];
  porSku: Grupo[];
  /** Todos los meses (no les afecta el rango de fechas, sí los demás filtros). */
  porMes: MesAverias[];
  /** Las novedades del periodo, de la más reciente a la más antigua. */
  detalle: FilaAveria[];
}

const ceros = (): Totales => ({ novedades: 0, unidades: 0, afectadas: 0, revisar: 0 });
function sumar(t: Totales, f: FilaAveria) {
  t.novedades++;
  t.unidades += f.unidades ?? 0;
  t.afectadas += f.afectadas ?? 0;
  t.revisar += f.revisar ?? 0;
}
/** El valor de la medida elegida. */
export const valorMedida = (t: Totales, medida: MedidaAverias) => t[medida];

function agrupar(filas: readonly FilaAveria[], clave: (f: FilaAveria) => string): Grupo[] {
  const grupos = new Map<string, Grupo>();
  for (const f of filas) {
    const nombre = clave(f);
    let g = grupos.get(nombre);
    if (!g) { g = { nombre, ...ceros(), porCausa: {} }; grupos.set(nombre, g); }
    sumar(g, f);
    sumar(g.porCausa[f.causa] ??= ceros(), f);
  }
  return [...grupos.values()].sort((a, b) => b.novedades - a.novedades || b.unidades - a.unidades || porTexto(a.nombre, b.nombre));
}

export function calcularAverias(filas: readonly FilaAveria[], filtro: FiltroAverias): ResultadoAverias {
  const pasa = (f: FilaAveria) => (!filtro.cds.length || filtro.cds.includes(f.cd))
    && (!filtro.origenes.length || filtro.origenes.includes(f.origen))
    && (!filtro.causas.length || filtro.causas.includes(f.causa));
  const conFiltros = filas.filter(pasa);
  const enRango = conFiltros.filter(f => f.dia >= filtro.desde && f.dia <= filtro.hasta);

  const tarjetas = { ...ceros(), conParales: 0, sinParales: 0, cds: new Set(enRango.map(f => f.cd)).size };
  for (const f of enRango) {
    sumar(tarjetas, f);
    if (f.parales) tarjetas.conParales++;
    if (f.parales === 'No') tarjetas.sinParales++;
  }

  // Todos los días del rango (los que no tienen novedades, en cero), para que la línea no se salte días.
  const dias = new Map<number, DiaAverias>();
  if (filtro.hasta >= filtro.desde && filtro.hasta - filtro.desde <= 1500) for (let d = filtro.desde; d <= filtro.hasta; d++) dias.set(d, { dia: d, ...ceros() });
  for (const f of enRango) {
    let d = dias.get(f.dia);
    if (!d) { d = { dia: f.dia, ...ceros() }; dias.set(f.dia, d); }
    sumar(d, f);
  }

  const meses = new Map<string, MesAverias>();
  for (const f of conFiltros) {
    const mes = isoDeDia(f.dia).slice(0, 7);
    let m = meses.get(mes);
    if (!m) { m = { mes, ...ceros(), porCausa: {} }; meses.set(mes, m); }
    sumar(m, f);
    sumar(m.porCausa[f.causa] ??= ceros(), f);
  }

  return {
    tarjetas,
    porDia: [...dias.values()].sort((a, b) => a.dia - b.dia),
    porCausa: agrupar(enRango, f => f.causa),
    porCd: agrupar(enRango, f => f.cd),
    porOrigen: agrupar(enRango, f => f.origen),
    porSku: agrupar(enRango.filter(f => f.sku), f => f.sku),
    porMes: [...meses.values()].sort((a, b) => a.mes.localeCompare(b.mes)),
    detalle: [...enRango].sort((a, b) => b.dia - a.dia || b.creado.localeCompare(a.creado)),
  };
}

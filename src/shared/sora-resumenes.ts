// Lo principal de los módulos que WALL-E no estudia completos, para su resumen general («dame un resumen»): Seguimiento
// T1, IF, Forecast, Preventas, Solicitudes de material, Control de inventarios (y activos) e Índice de frescura. Cada
// función recibe lo que devuelve la API del módulo y saca las mismas cifras que muestra la página arriba; el navegador
// (src/client/sora-resumenes.ts) las trae solo cuando se pide el resumen.
import { formatear, textoDia, textoMes } from './sora.ts';
import type { Linea, ResumenModulo } from './sora.ts';
import { calcularT1, filasAtct, filasEspera, horasATexto, opcionesT1 } from './t1.ts';
import type { ColumnasAtct, ColumnasEspera } from './t1.ts';
import { diaDeIso, isoDeDia } from './t1.ts';
import { filasIf, maestrosIf } from './if-cd.ts';
import type { ColumnasIf } from './if-cd.ts';
import type { ColumnasBaseDatos } from './base-datos.ts';
import { metricasPreventa } from './preventas.ts';
import type { FilaPreventa } from './preventas.ts';
import { CENTROS_DESTINO } from './solicitudes.ts';
import { CDS_REGIONAL_NORTE } from './formularios.ts';
import { diaColombia, resumirActivos, totalCajas, totalEstibas, totalIsotanques, ultimoDiaConConteos } from './activos.ts';
import type { Conteo } from './activos.ts';

/** Lo que devuelve GET /api/<módulo>/estado por cada tipo (src/server/cargas.ts). */
export interface EstadoCarga { filas: number; desde: string | null; hasta: string | null; archivo: string; creado_en: string }

const entero = (v: number) => formatear(v, 'entero');
const pct = (parte: number, total: number) => (total ? formatear(parte / total, 'pct') : '0 %');
const diaDeFecha = (texto: string) => diaDeIso(diaColombia(texto));
/** «hace N días» si el último dato es viejo (para avisar que falta subir archivos). */
function atrasado(ultimo: number, hoy: number, maximo: number, modulo: string, que: string): Linea | null {
  const dias = hoy - ultimo;
  return dias > maximo ? { texto: `${modulo} no tiene datos desde el ${textoDia(ultimo)} (hace ${dias} días): puede faltar subir ${que}.`, nivel: 'alerta' } : null;
}
const con = (...l: (Linea | null)[]) => l.filter((x): x is Linea => x !== null);

/** Seguimiento T1: vehículos atendidos y tiempos promedio de atención y espera del mes del último dato (como la página). */
export function resumenT1(atct: ColumnasAtct | null, espera: ColumnasEspera | null, hoy: number): Linea[] {
  if (!atct) return [];
  const datos = { atct: filasAtct(atct), espera: espera ? filasEspera(espera) : [] };
  const { hasta } = opcionesT1(datos);
  if (hasta === null) return [];
  const desde = diaDeIso(`${isoDeDia(hasta).slice(0, 7)}-01`);
  const r = calcularT1(datos, { desde, hasta });
  const t = r.tarjetas;
  const lenta = r.porCd.filter(c => c.atencion !== null).sort((a, b) => b.atencion! - a.atencion!)[0];
  return con(
    { texto: `${textoMes(isoDeDia(hasta).slice(0, 7))} (hasta el ${textoDia(hasta)}): ${entero(t.vehiculos)} vehículos atendidos · atención promedio ${horasATexto(t.atencion)} h${t.espera !== null ? ` · espera ${horasATexto(t.espera)} h` : ''}.`, nivel: 'info', principal: true },
    lenta ? { texto: `Atención más lenta: ${lenta.cd} con ${horasATexto(lenta.atencion)} h.`, nivel: 'info' } : null,
    atrasado(hasta, hoy, 3, 'Seguimiento T1', 'el reporte ATCT'),
  );
}

/** Rangos del IF que se ven como «menos de 30 días» en la página (src/client/if.ts). */
const EN_RIESGO = new Set(['0', '0-15 Dias', '15-30 Dias']);
/** IF: HL reportados del último día, CD que reportaron y HL vencidos y con menos de 30 días de vida. */
export function resumenIf(c: ColumnasIf | null, base: ColumnasBaseDatos | null, hoy: number): Linea[] {
  if (!c || !c.fecha.length) return [];
  const maestros = maestrosIf(base);
  const filas = filasIf(c, maestros);
  const dia = Math.max(...filas.map(f => f.fecha));
  const lista = filas.filter(f => f.fecha === dia);
  const total = lista.reduce((s, f) => s + f.hl, 0);
  const suma = (p: (r: string) => boolean) => lista.reduce((s, f) => s + (p(f.rango) ? f.hl : 0), 0);
  const vencido = suma(r => r === 'Vencido'), riesgo = suma(r => EN_RIESGO.has(r));
  const cds = new Set(lista.map(f => f.nombreCd));
  const faltan = CDS_REGIONAL_NORTE.length - CDS_REGIONAL_NORTE.filter(cd => [...cds].some(x => sinTildes(x) === sinTildes(cd))).length;
  if (!maestros.material.size) return [{ texto: `IF del ${textoDia(dia)}: ${entero(lista.length)} lotes de ${cds.size} CD; sin Base Datos guardada los HL quedan en 0.`, nivel: 'alerta', principal: true }];
  return con(
    { texto: `IF del ${textoDia(dia)}: ${formatear(total, 'hl')} reportados por ${cds.size} CD${faltan > 0 ? ` (faltan ${faltan})` : ''}.`, nivel: 'info', principal: true },
    { texto: `Vencido: ${formatear(vencido, 'hl')} (${pct(vencido, total)}) · menos de 30 días: ${formatear(riesgo, 'hl')} (${pct(riesgo, total)}).`, nivel: vencido > 0 ? 'alerta' : 'bien' },
    atrasado(dia, hoy, 3, 'El IF', 'los archivos de los CD'),
  );
}
const sinTildes = (t: string) => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

/** Forecast: cuándo se subió el libro y hasta qué día trae (se sube cada semana). */
export function resumenForecast(e: EstadoCarga | null, hoy: number): Linea[] {
  if (!e) return [];
  const subido = diaDeFecha(e.creado_en);
  return con(
    { texto: `Forecast subido el ${textoDia(subido)}${e.hasta ? `, con pronóstico hasta el ${textoDia(diaDeIso(e.hasta))}` : ''}.`, nivel: 'info', principal: true },
    atrasado(subido, hoy, 8, 'El Forecast', 'el libro de la semana («5. Forecast Diario»)'),
  );
}

/** Preventas: preventa, disponible y agotados (HL) del último corte, y el CD con más agotados (% SO), como la página. */
export function resumenPreventas(filas: readonly FilaPreventa[], hoy: number): Linea[] {
  const fechas = filas.map(f => Number(f[0])).filter(Number.isFinite);
  if (!fechas.length) return [];
  const dia = Math.max(...fechas);
  const delDia = filas.filter(f => Number(f[0]) === dia);
  const total = { preventa: 0, agotados: 0 };
  const porCd = new Map<string, { preventa: number; agotados: number }>();
  for (const f of delDia) {
    const m = metricasPreventa(f);
    total.preventa += m.preventa; total.agotados += m.agotados;
    const cd = String(f[21] ?? ''), x = porCd.get(cd) ?? { preventa: 0, agotados: 0 };
    x.preventa += m.preventa; x.agotados += m.agotados; porCd.set(cd, x);
  }
  const peor = [...porCd].filter(([cd, x]) => cd && x.preventa > 0 && x.agotados > 0).sort((a, b) => b[1].agotados / b[1].preventa - a[1].agotados / a[1].preventa)[0];
  return con(
    { texto: `Preventa del ${textoDia(dia)}: ${formatear(total.preventa, 'hl')} · disponible ${formatear(total.preventa - total.agotados, 'hl')} · agotados ${formatear(total.agotados, 'hl')} (${pct(total.agotados, total.preventa)} SO).`, nivel: 'info', principal: true },
    peor ? { texto: `CD con más agotados: ${peor[0]} (${pct(peor[1].agotados, peor[1].preventa)} de su preventa).`, nivel: 'alerta' } : null,
    atrasado(dia, hoy, 3, 'Preventas', 'el archivo de preventa'),
  );
}

export interface SolicitudGuardada { creado_en: string; respuestas: { centro?: unknown; cantidad?: unknown } }
/** Solicitudes de material: las de hoy (o del último día con solicitudes), sus unidades y cuántos centros pidieron. */
export function resumenSolicitudes(lista: readonly SolicitudGuardada[], hoy: number): Linea[] {
  if (!lista.length) return [];
  const dias = lista.map(s => diaDeFecha(s.creado_en)).filter(Number.isFinite);
  const dia = dias.includes(hoy) ? hoy : Math.max(...dias);
  const delDia = lista.filter((_, i) => dias[i] === dia);
  const unidades = delDia.reduce((s, x) => s + (Number(x.respuestas.cantidad) || 0), 0);
  const centros = new Set(delDia.map(x => String(x.respuestas.centro ?? '')).filter(Boolean));
  return [{ texto: `${dia === hoy ? 'Hoy' : `El ${textoDia(dia)}`}: ${entero(delDia.length)} ${delDia.length === 1 ? 'solicitud' : 'solicitudes'} de material, ${entero(unidades)} unidades, de ${centros.size} de ${CENTROS_DESTINO.length} centros.`, nivel: 'info', principal: true }];
}

/** Control de inventarios (e inventario de activos): el último día con conteos, cuántos CD contaron y lo contado. */
export function resumenControl(conteos: readonly Conteo[], hoy: number): Linea[] {
  const ultimo = ultimoDiaConConteos(conteos);
  if (!ultimo) return [];
  const r = resumirActivos(conteos, { desde: ultimo, hasta: ultimo });
  const t = r.total, dia = diaDeIso(ultimo), total = CDS_REGIONAL_NORTE.length;
  return con(
    { texto: `Conteo del ${textoDia(dia)}: ${r.porCd.size} de ${total} CD · ${entero(totalEstibas(t))} estibas · ${entero(totalCajas(t))} estibas plásticas · ${entero(totalIsotanques(t))} isotanques · ${formatear(t.hl_pendientes_verter, 'hl')} por verter.`, nivel: 'info', principal: true },
    r.porCd.size < total && dia < hoy ? { texto: `El ${textoDia(dia)} contaron ${r.porCd.size} de ${total} CD.`, nivel: 'alerta' } : null,
    atrasado(dia, hoy, 5, 'Control de inventarios', 'los conteos de los CD'),
  );
}

/** Índice de frescura: el último archivo subido (GET /api/excel/archivo). */
export function resumenFrescura(lote: { archivo?: string; filas?: number; cargado_en?: string } | null, hoy: number): Linea[] {
  if (!lote?.cargado_en) return [];
  const dia = diaDeFecha(lote.cargado_en);
  return con(
    { texto: `Último archivo: «${lote.archivo ?? ''}», subido el ${textoDia(dia)}${lote.filas ? ` (${entero(lote.filas)} filas)` : ''}.`, nivel: 'info', principal: true },
    atrasado(dia, hoy, 8, 'El Índice de frescura', 'el archivo de frescura'),
  );
}

/** Los módulos del resumen general, en el orden del menú (con sus nombres en PAGINAS de sora-modulos.ts). */
export const MODULOS_RESUMEN = [
  { id: 't1', modulo: 'Seguimiento T1', ruta: '/t1', claves: ['t1', 'seguimiento t1', 'atct'] },
  { id: 'preventas', modulo: 'Preventas', ruta: '/preventas', claves: ['preventas', 'preventa'] },
  { id: 'if', modulo: 'IF', ruta: '/if', claves: ['if', 'if frescura'] },
  { id: 'forecast', modulo: 'Forecast', ruta: '/forecast', claves: ['forecast', 'pronostico'] },
  { id: 'frescura', modulo: 'Índice de frescura', ruta: '/panel', claves: ['indice de frescura', 'frescura', 'panel'] },
  { id: 'control', modulo: 'Control de inventarios y activos', ruta: '/activos', claves: ['control de inventarios', 'activos', 'inventario de activos', 'conteos', 'formularios'] },
  { id: 'solicitudes', modulo: 'Solicitudes de material', ruta: '/solicitudes', claves: ['solicitudes', 'solicitudes de material'] },
] as const;
export type IdResumen = (typeof MODULOS_RESUMEN)[number]['id'];
export const resumenModulo = (id: IdResumen, lineas: Linea[]): ResumenModulo => {
  const m = MODULOS_RESUMEN.find(x => x.id === id)!;
  return { modulo: m.modulo, ruta: m.ruta, claves: [...m.claves], lineas };
};

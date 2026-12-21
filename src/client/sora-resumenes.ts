// Lo principal de los módulos que WALL-E no estudia completos (T1, IF, Forecast, Preventas, Solicitudes, Control de
// inventarios y activos, Índice de frescura), para su resumen general. Se trae solo cuando se pide el resumen (y se
// guarda unos minutos): los cálculos son los de src/shared/sora-resumenes.ts.
import { consultarEstados, pedirBaseDatos } from './inventario-comun';
import { MODULOS_RESUMEN, resumenControl, resumenForecast, resumenFrescura, resumenIf, resumenModulo, resumenPreventas, resumenSolicitudes, resumenT1 } from '../shared/sora-resumenes';
import type { EstadoCarga, IdResumen, SolicitudGuardada } from '../shared/sora-resumenes';
import type { Linea, ResumenModulo } from '../shared/sora';
import type { ColumnasAtct, ColumnasEspera } from '../shared/t1';
import type { ColumnasIf } from '../shared/if-cd';
import type { FilaPreventa } from '../shared/preventas';
import type { Conteo } from '../shared/activos';

/** Lo guardado de un módulo, con la copia del navegador que usa su página (se descarga solo si hay una carga nueva). */
export async function pedirGuardado<T>(ruta: string, version: string, almacenNombre: string): Promise<T> {
  const url = `${ruta}?v=${encodeURIComponent(version)}`;
  const almacen = 'caches' in window ? await caches.open(almacenNombre).catch(() => null) : null;
  const guardada = await almacen?.match(url).catch(() => undefined);
  if (guardada) {
    try { return await guardada.json() as T; } catch { /* Copia dañada: se descarga de nuevo. */ }
  }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) throw new Error((await respuesta.json().catch(() => ({}))).error || 'No se pudieron consultar los datos.');
  if (almacen) {
    try {
      for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === ruta) await almacen.delete(vieja);
      await almacen.put(url, respuesta.clone());
    } catch { /* Sin espacio para la copia: funciona igual. */ }
  }
  return respuesta.json() as Promise<T>;
}

async function json<T>(ruta: string): Promise<T> {
  const r = await fetch(ruta, { signal: AbortSignal.timeout(60_000) });
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!r.ok) throw new Error('No se pudo consultar.');
  return r.json() as Promise<T>;
}
type Estados = Record<string, EstadoCarga | null | undefined>;

/** Cómo se leen las cifras de cada módulo. */
const LECTORES: Record<IdResumen, (hoy: number) => Promise<Linea[]>> = {
  t1: async hoy => {
    const e = await json<Estados>('/api/t1/estado');
    const [atct, espera] = await Promise.all([
      e.atct ? pedirGuardado<ColumnasAtct>('/api/t1/datos/atct', e.atct.creado_en, 't1-datos') : null,
      e.espera ? pedirGuardado<ColumnasEspera>('/api/t1/datos/espera', e.espera.creado_en, 't1-datos') : null,
    ]);
    return resumenT1(atct, espera, hoy);
  },
  preventas: async hoy => resumenPreventas((await json<{ filas?: { valores: FilaPreventa }[] }>('/api/preventas/datos')).filas?.map(f => f.valores) ?? [], hoy),
  if: async hoy => {
    const [e, estados] = await Promise.all([json<Estados>('/api/if/estado'), consultarEstados()]);
    if (!e.if_cd) return [];
    const [datos, base] = await Promise.all([
      pedirGuardado<ColumnasIf>('/api/if/datos/if_cd', e.if_cd.creado_en, 'if-datos'),
      estados.baseDatos ? pedirBaseDatos(estados.baseDatos) : null,
    ]);
    return resumenIf(datos, base, hoy);
  },
  forecast: async hoy => resumenForecast((await json<Estados>('/api/forecast/estado')).forecast ?? null, hoy),
  frescura: async hoy => resumenFrescura(await json<{ archivo?: string; filas?: number; cargado_en?: string } | null>('/api/excel/archivo').catch(() => null), hoy),
  control: async hoy => resumenControl((await json<{ respuestas?: Conteo[] }>('/api/formularios/respuestas?formulario=control-inventarios')).respuestas ?? [], hoy),
  solicitudes: async hoy => resumenSolicitudes((await json<{ solicitudes?: SolicitudGuardada[] }>('/api/solicitudes')).solicitudes ?? [], hoy),
};

let guardado: { momento: number; hoy: number; resumenes: Promise<ResumenModulo[]> } | null = null;
/** Vale 10 minutos (lo mismo que tarda WALL-E en revisar si hay datos nuevos). */
const VIGENCIA = 10 * 60_000;

/** Los resúmenes de todos los módulos (el que falla queda sin datos y no tumba a los demás). */
export function leerResumenes(hoy: number): Promise<ResumenModulo[]> {
  if (guardado && guardado.hoy === hoy && Date.now() - guardado.momento < VIGENCIA) return guardado.resumenes;
  const resumenes = Promise.all(MODULOS_RESUMEN.map(async m => {
    try { return resumenModulo(m.id, await LECTORES[m.id](hoy)); } catch { return null; }
  })).then(l => l.filter((x): x is ResumenModulo => x !== null));
  guardado = { momento: Date.now(), hoy, resumenes };
  return resumenes;
}

import type pg from 'pg';
import {
  DIAS_HISTORIAL, DIAS_HISTORIAL_DEFECTO, NOMBRE_FORMULARIO, nombreCarga, nombreHoja, ordenarEventos,
  type EventoActividad, type HistorialUsuario,
} from '../shared/actividad.ts';

// Lo que hace cada usuario en la app, para el historial del panel de usuarios (lo ve cualquier administrador).
// - Los ingresos, las salidas y los módulos que abre van en public.usuarios_actividad (supabase/usuarios.sql). Se
//   guardan 90 días; un mismo módulo abierto otra vez antes de 10 minutos no se repite (recargar la página no cuenta).
// - Lo demás ya queda guardado en sus tablas y aquí solo se lee: cargas de datos (t1_cargas), preventas
//   (preventas_lotes), formularios, hojas editadas a mano, montacargas, el Excel de frescura y las preguntas a WALL-E.
// - Si falta la tabla nueva, la app sigue igual: solo no se anotan ni se ven los ingresos y los módulos.

/** Se crea a mano una sola vez (ver supabase/usuarios.sql); la app no cambia la base por su cuenta. */
export const TABLA_ACTIVIDAD = `create table if not exists public.usuarios_actividad (
  id bigserial primary key,
  usuario_id uuid not null references public.usuarios_acceso (id) on delete cascade,
  tipo text not null check (tipo in ('ingreso', 'salida', 'modulo')),
  detalle text not null default '',
  creado_en timestamptz not null default now()
)`;
export const INDICE_ACTIVIDAD = 'create index if not exists usuarios_actividad_usuario on public.usuarios_actividad (usuario_id, creado_en desc)';

export type TipoActividad = 'ingreso' | 'salida' | 'modulo';
const DIAS_GUARDADOS = 90;
const MINUTOS_REPETIDO = 10;
/** Anotar nunca demora la página más de esto. */
const ESPERA_MS = 1500;
const LIMPIAR_CADA_MS = 60 * 60_000;
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const faltaTabla = (error: unknown) => {
  const e = error as { code?: string; message?: string };
  return e.code === '42P01' && String(e.message).includes('usuarios_actividad');
};

export interface Actividad {
  anotar(usuarioId: string, tipo: TipoActividad, detalle?: string): Promise<void>;
  historial(usuarioId: string, dias: unknown): Promise<HistorialUsuario | null>;
}

export function crearActividad(pool: Pick<pg.Pool, 'query'> | null, ahora = () => Date.now()): Actividad {
  let limpiado = 0;
  let sinTabla = false;

  async function anotar(usuarioId: string, tipo: TipoActividad, detalle = '') {
    if (!pool || sinTabla || !UUID.test(usuarioId)) return;
    const trabajo = (async () => {
      if (tipo === 'modulo') {
        await pool.query(
          `insert into public.usuarios_actividad (usuario_id, tipo, detalle)
             select $1::uuid, 'modulo', $2::text
             where not exists (select 1 from public.usuarios_actividad
               where usuario_id = $1::uuid and tipo = 'modulo' and detalle = $2::text and creado_en > now() - interval '${MINUTOS_REPETIDO} minutes')`,
          [usuarioId, detalle]);
      } else await pool.query('insert into public.usuarios_actividad (usuario_id, tipo, detalle) values ($1::uuid, $2, $3)', [usuarioId, tipo, detalle]);
      if (ahora() - limpiado > LIMPIAR_CADA_MS) {
        limpiado = ahora();
        await pool.query(`delete from public.usuarios_actividad where creado_en < now() - interval '${DIAS_GUARDADOS} days'`);
      }
    })().catch(error => {
      if (faltaTabla(error)) { sinTabla = true; return; }
      console.error('Actividad:', (error as Error).message);
    });
    await Promise.race([trabajo, new Promise(r => setTimeout(r, ESPERA_MS))]);
  }

  async function historial(usuarioId: string, diasPedidos: unknown): Promise<HistorialUsuario | null> {
    if (!pool || !UUID.test(usuarioId)) return null;
    const dias = (DIAS_HISTORIAL as readonly number[]).includes(Number(diasPedidos)) ? Number(diasPedidos) : DIAS_HISTORIAL_DEFECTO;
    const cuenta = (await pool.query('select usuario, nombre, creado_en, aprobado_por, aprobado_en from public.usuarios_acceso where id = $1', [usuarioId])).rows[0];
    if (!cuenta) return null;
    const desde = `now() - interval '${dias} days'`;
    // Cada fuente por su lado: si una falla (o le falta la tabla), las demás salen igual.
    const leer = async <T>(nombre: string, sql: string, valores: unknown[], armar: (fila: Record<string, any>) => T | T[] | null): Promise<T[]> => {
      try {
        const { rows } = await pool.query(sql, valores);
        return rows.flatMap(f => armar(f) ?? []);
      } catch (error) {
        if (!faltaTabla(error)) console.error(`Historial (${nombre}):`, (error as Error).message);
        return [];
      }
    };
    const iso = (v: unknown) => new Date(v as string).toISOString();
    const usuario = String(cuenta.usuario ?? '');
    const partes = await Promise.all([
      leer<EventoActividad>('actividad', `select tipo, detalle, creado_en from public.usuarios_actividad where usuario_id = $1::uuid and creado_en > ${desde} order by creado_en desc limit 3000`, [usuarioId],
        f => ({
          tipo: f.tipo, momento: iso(f.creado_en),
          titulo: f.tipo === 'ingreso' ? 'Ingresó a la app' : f.tipo === 'salida' ? 'Cerró sesión' : `Abrió ${f.detalle}`,
        })),
      leer<EventoActividad>('cargas', `select tipo, archivo, filas, desde, hasta, creado_en from public.t1_cargas where usuario_id = $1 and creado_en > ${desde} order by creado_en desc limit 1000`, [usuarioId],
        f => ({
          tipo: 'carga', momento: iso(f.creado_en), titulo: `Cargó ${nombreCarga(String(f.tipo))}`,
          detalle: [f.archivo ? `«${f.archivo}»` : '', f.filas ? `${Number(f.filas).toLocaleString('es-CO')} filas` : '', rango(f.desde, f.hasta)].filter(Boolean).join(' · ') || undefined,
        })),
      leer<EventoActividad>('preventas', `select archivo, creado_en from public.preventas_lotes where usuario_id = $1 and creado_en > ${desde} order by creado_en desc limit 500`, [usuarioId],
        f => ({ tipo: 'carga', momento: iso(f.creado_en), titulo: 'Cargó la preventa', detalle: f.archivo ? `«${f.archivo}»` : undefined })),
      leer<EventoActividad>('frescura', `select archivo, filas, creado_en from public.frescura_importaciones where usuario_id = $1 and estado = 'completa' and creado_en > ${desde} order by creado_en desc limit 500`, [usuarioId],
        f => ({ tipo: 'carga', momento: iso(f.creado_en), titulo: 'Cargó el Excel del Índice de frescura', detalle: [f.archivo ? `«${f.archivo}»` : '', f.filas ? `${Number(f.filas).toLocaleString('es-CO')} filas` : ''].filter(Boolean).join(' · ') || undefined })),
      leer<EventoActividad>('formularios', `select formulario, respuestas->>'cd' as cd, creado_en from public.formularios_respuestas where usuario_id = $1 and creado_en > ${desde} order by creado_en desc limit 1000`, [usuarioId],
        f => ({ tipo: 'formulario', momento: iso(f.creado_en), titulo: `Envió ${NOMBRE_FORMULARIO[String(f.formulario)] ? `el formulario ${NOMBRE_FORMULARIO[String(f.formulario)]}` : `el formulario ${f.formulario}`}`, detalle: f.cd ? `CD ${f.cd}` : undefined })),
      leer<EventoActividad>('hojas', `select id, actualizado_en from public.t1_hojas_manuales where usuario_id = $1 and id not like 'sora:%' and actualizado_en > ${desde}`, [usuarioId],
        f => ({ tipo: 'hoja', momento: iso(f.actualizado_en), titulo: `Guardó cambios en ${nombreHoja(String(f.id))}`, detalle: 'Último cambio que hizo en esa hoja' })),
      leer<EventoActividad>('montacargas', `select placa, cd, chasis, actualizado_en from public.ofe_montacargas where usuario_id = $1 and actualizado_en > ${desde}`, [usuarioId],
        f => ({ tipo: 'montacargas', momento: iso(f.actualizado_en), titulo: 'Registró un montacargas', detalle: [f.placa ? `Placa ${f.placa}` : '', f.chasis ? `chasis ${f.chasis}` : '', f.cd ? `CD ${f.cd}` : ''].filter(Boolean).join(' · ') || undefined })),
      // Cuentas que aprobó (lo que se guarda es «Nombre (usuario)»).
      usuario ? leer<EventoActividad>('aprobaciones', `select nombre, aprobado_en from public.usuarios_acceso where aprobado_por like $1 and aprobado_en > ${desde}`, [`%(${usuario.replace(/[%_\\]/g, m => `\\${m}`)})`],
        f => ({ tipo: 'cuenta', momento: iso(f.aprobado_en), titulo: `Aprobó la cuenta de ${f.nombre}` })) : Promise.resolve([]),
      // Preguntas a WALL-E que se pensaron con Claude (se cuentan por día).
      leer<EventoActividad>('walle', `select id, (datos->'cuentas'->>$1)::int as n from public.t1_hojas_manuales where id like 'sora:uso:%' and id >= 'sora:uso:' || to_char((now() at time zone 'America/Bogota') - interval '${dias} days', 'YYYY-MM-DD') and datos->'cuentas' ? $1`, [usuarioId],
        f => {
          const dia = /^sora:uso:(\d{4}-\d{2}-\d{2})$/.exec(String(f.id))?.[1];
          return dia && f.n ? { tipo: 'walle', momento: `${dia}T23:59:00-05:00`, sinHora: true, titulo: `Le hizo ${f.n === 1 ? '1 pregunta' : `${f.n} preguntas`} a WALL-E que pensó con Claude` } : null;
        }),
      leer<string | null>('registro', 'select min(creado_en) as desde from public.usuarios_actividad', [], f => (f.desde ? iso(f.desde) : null)),
    ]);
    const registroDesde = (partes.pop() as (string | null)[])[0] ?? null;
    const eventos = (partes as EventoActividad[][]).flat();
    // La cuenta: cuándo se registró y quién la aprobó (si cae en el periodo).
    const limite = ahora() - dias * 86_400_000;
    if (cuenta.creado_en && Date.parse(iso(cuenta.creado_en)) > limite) eventos.push({ tipo: 'cuenta', momento: iso(cuenta.creado_en), titulo: 'Se registró en la app' });
    if (cuenta.aprobado_en && Date.parse(iso(cuenta.aprobado_en)) > limite) eventos.push({ tipo: 'cuenta', momento: iso(cuenta.aprobado_en), titulo: 'Le aprobaron la cuenta', detalle: cuenta.aprobado_por ? `Por ${cuenta.aprobado_por}` : undefined });
    return { ...ordenarEventos(eventos), dias, registroDesde };
  }

  return { anotar, historial };
}

const fechaCorta = (v: unknown) => {
  const d = new Date(v as string);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleDateString('es-CO', { timeZone: 'UTC', day: '2-digit', month: '2-digit', year: 'numeric' });
};
/** «del 01/12/2026 al 22/12/2026» (o un solo día). */
function rango(desde: unknown, hasta: unknown): string {
  const a = desde ? fechaCorta(desde) : '', b = hasta ? fechaCorta(hasta) : '';
  if (!a && !b) return '';
  return a && b && a !== b ? `del ${a} al ${b}` : `del ${a || b}`;
}

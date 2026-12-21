import express from 'express';
import type { Request, Response } from 'express';
import type pg from 'pg';

// Hojas que se editan a mano en la app (public.t1_hojas_manuales): el libro «4. Tránsitos Regional Norte» de la jefa
// como plantilla (una fila por hoja, más el libro con sus estilos y filtros) y lo que ella cambia en sus tablas a mano.
// Cada guardado sube la versión; si alguien guardó antes, responde 409 para no pisar su cambio. Las versiones anteriores
// quedan en public.t1_hojas_manuales_historial (las últimas 30 de cada hoja).
const TABLA_FALTANTE = 'Falta crear la tabla de hojas manuales. Ejecuta supabase/t1_schema.sql en Supabase.';
const ID = /^[\p{L}\p{N} ._:()-]{1,160}$/u;
const MAX_BYTES = 40 * 1024 * 1024;
const HISTORIAL = 30;

interface UsuarioSesion { sub: string; nombre: string }

/** Una hoja guardada como JSON. Los datos ya son JSON: se pegan sin volver a leerlos. */
const hojaJson = (r: { id: string; version: number | string; usuario_nombre: string; actualizado_en: Date; datos: string }) =>
  `{"id":${JSON.stringify(r.id)},"version":${Number(r.version)},"usuario_nombre":${JSON.stringify(r.usuario_nombre)},"actualizado_en":${JSON.stringify(r.actualizado_en)},"datos":${r.datos}}`;

/** Rutas bajo /api/inventario/hojas. La sesión y el control de origen ya los revisa el router de Inventario. */
export function rutasHojasManuales(pool: pg.Pool | null, sesion: (req: Request) => UsuarioSesion | null) {
  const router = express.Router();
  const fallo = (res: Response, error: unknown, mensaje: string) => {
    if ((error as { code?: string }).code === '42P01') { res.status(503).json({ error: TABLA_FALTANTE }); return; }
    console.error('Hojas manuales:', (error as Error).message);
    res.status(503).json({ error: mensaje });
  };
  const sinBase = (res: Response) => { res.status(503).json({ error: 'Configura la conexión de Supabase para guardar las hojas.' }); };

  // Las tablas se crean solas la primera vez (como t1_consolidado).
  let lista: Promise<void> | null = null;
  const crear = (db: pg.Pool) => (lista ??= (async () => {
    const client = await db.connect();
    try {
      await client.query('begin');
      await client.query('select pg_advisory_xact_lock(hashtext($1))', ['t1_hojas_manuales:crear']);
      await client.query(`create table if not exists public.t1_hojas_manuales (
        id text primary key, datos jsonb not null, version integer not null default 1,
        usuario_id text, usuario_nombre text not null, actualizado_en timestamptz not null default now())`);
      await client.query(`create table if not exists public.t1_hojas_manuales_historial (
        id bigserial primary key, hoja_id text not null, version integer not null, datos jsonb not null,
        usuario_nombre text not null, guardado_en timestamptz not null)`);
      await client.query('create index if not exists t1_hojas_manuales_historial_hoja on public.t1_hojas_manuales_historial (hoja_id, version desc)');
      for (const t of ['t1_hojas_manuales', 't1_hojas_manuales_historial']) {
        await client.query(`alter table public.${t} enable row level security`);
        await client.query(`revoke all on public.${t} from anon, authenticated`);
      }
      await client.query('commit');
    } catch (error) {
      await client.query('rollback').catch(() => undefined);
      lista = null;
      throw error;
    } finally { client.release(); }
  })());

  /**
   * Varias hojas de una vez (las que empiezan por «prefijo»), con sus datos tal cual están guardados. Con «lista=1», solo
   * cuáles hay y su versión: el libro completo pesa unos 7 MB y la página trae una por una las que no tenga.
   */
  router.get('/', async (req, res) => {
    if (!pool) { sinBase(res); return; }
    const prefijo = typeof req.query.prefijo === 'string' ? req.query.prefijo : '';
    if (!ID.test(prefijo)) { res.status(400).json({ error: 'Falta el prefijo de las hojas.' }); return; }
    try {
      await crear(pool);
      if (req.query.lista === '1') {
        const { rows } = await pool.query(
          `select id, version, usuario_nombre, actualizado_en from public.t1_hojas_manuales where starts_with(id, $1) order by id`, [prefijo]);
        res.json({ hojas: rows.map(r => ({ ...r, version: Number(r.version) })) });
        return;
      }
      const { rows } = await pool.query(
        `select id, version, usuario_nombre, actualizado_en, datos::text as datos from public.t1_hojas_manuales
          where starts_with(id, $1) order by id`, [prefijo]);
      res.type('application/json').send(`{"hojas":[${rows.map(hojaJson).join(',')}]}`);
    } catch (error) { fallo(res, error, 'No se pudieron consultar las hojas. Reintenta en un momento.'); }
  });

  /** Una hoja con sus datos tal cual están guardados. */
  router.get('/:id', async (req, res) => {
    if (!pool) { sinBase(res); return; }
    const id = String(req.params.id);
    if (!ID.test(id)) { res.status(400).json({ error: 'El nombre de la hoja no es válido.' }); return; }
    try {
      await crear(pool);
      const { rows } = await pool.query(
        `select id, version, usuario_nombre, actualizado_en, datos::text as datos from public.t1_hojas_manuales where id = $1`, [id]);
      if (!rows[0]) { res.status(404).json({ error: 'Esa hoja no está guardada.' }); return; }
      res.type('application/json').send(hojaJson(rows[0]));
    } catch (error) { fallo(res, error, 'No se pudo consultar la hoja. Reintenta en un momento.'); }
  });

  /** Guarda una hoja. Cuerpo: { version: la que se editó (0 si es nueva), datos }. */
  router.put('/:id', async (req, res) => {
    if (!pool) { sinBase(res); return; }
    const id = String(req.params.id);
    const { version, datos } = (req.body ?? {}) as { version?: unknown; datos?: unknown };
    if (!ID.test(id)) { res.status(400).json({ error: 'El nombre de la hoja no es válido.' }); return; }
    if (!Number.isInteger(version) || (version as number) < 0) { res.status(400).json({ error: 'Falta la versión que se editó.' }); return; }
    if (!datos || typeof datos !== 'object' || Array.isArray(datos)) { res.status(400).json({ error: 'Faltan los datos de la hoja.' }); return; }
    const texto = JSON.stringify(datos);
    if (texto.length > MAX_BYTES) { res.status(413).json({ error: 'La hoja es demasiado grande para guardarla.' }); return; }
    const usuario = sesion(req)!;
    try {
      await crear(pool);
      const client = await pool.connect();
      try {
        await client.query('begin');
        const { rows } = await client.query('select version, usuario_nombre, actualizado_en from public.t1_hojas_manuales where id = $1 for update', [id]);
        const actual = rows[0] ? Number(rows[0].version) : 0;
        if (actual !== version) {
          await client.query('rollback');
          res.status(409).json({ error: `${rows[0]?.usuario_nombre ?? 'Alguien'} guardó esta hoja mientras la editabas. Se recargó con su cambio: vuelve a hacer el tuyo.`, version: actual });
          return;
        }
        if (rows[0]) {
          await client.query(
            `insert into public.t1_hojas_manuales_historial (hoja_id, version, datos, usuario_nombre, guardado_en)
             select id, version, datos, usuario_nombre, actualizado_en from public.t1_hojas_manuales where id = $1`, [id]);
          await client.query(
            `delete from public.t1_hojas_manuales_historial where hoja_id = $1 and version <= $2`, [id, actual - HISTORIAL]);
        }
        // Solo sobre la versión que se editó: si la hoja era nueva y otro la creó en ese instante (el «for update» no
        // tenía fila que bloquear), no se pisa lo suyo.
        const r = await client.query(
          `insert into public.t1_hojas_manuales (id, datos, version, usuario_id, usuario_nombre) values ($1, $2::jsonb, $3, $4, $5)
           on conflict (id) do update set datos = excluded.datos, version = excluded.version, usuario_id = excluded.usuario_id,
             usuario_nombre = excluded.usuario_nombre, actualizado_en = now()
           where public.t1_hojas_manuales.version = $6
           returning version, usuario_nombre, actualizado_en`,
          [id, texto, actual + 1, usuario.sub, usuario.nombre, actual]);
        if (!r.rows[0]) {
          await client.query('rollback');
          res.status(409).json({ error: 'Alguien guardó esta hoja mientras la editabas. Se recargó con su cambio: vuelve a hacer el tuyo.', version: actual + 1 });
          return;
        }
        await client.query('commit');
        res.json(r.rows[0]);
      } catch (error) {
        await client.query('rollback').catch(() => undefined);
        throw error;
      } finally { client.release(); }
    } catch (error) { fallo(res, error, 'No se pudo guardar la hoja. Reintenta en un momento.'); }
  });

  return router;
}

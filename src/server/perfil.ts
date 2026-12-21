import express from 'express';
import type { Request, Response } from 'express';
import type pg from 'pg';
import { FOTO_MAX, errorNombre, normalizarNombre, tipoFoto, type Perfil, type Rol } from '../shared/usuarios.ts';
import type { SesionUsuario } from './usuarios.ts';

// Mi perfil (/api/perfil): al tocar su nombre, cada persona ve sus datos, cambia su nombre y pone o quita su foto, sea
// cual sea su rol. El usuario y el rol no se cambian aquí: el usuario es con lo que se entra y el rol lo da el
// administrador principal. La foto llega ya recortada y pequeña (src/client/mi-perfil.ts); el servidor confirma que sí
// sea una imagen. La ven su dueño y los administradores (en el panel de usuarios).

/** Las fotos van en su propia tabla para que la de usuarios siga liviana. Se crea con supabase/usuarios.sql. */
export const TABLA_FOTOS = `create table if not exists public.usuarios_fotos (
  usuario_id uuid primary key references public.usuarios_acceso (id) on delete cascade,
  foto bytea not null,
  tipo text not null check (tipo in ('image/jpeg', 'image/png', 'image/webp')),
  actualizado_en timestamptz not null default now()
)`;
const VERSION = '(extract(epoch from actualizado_en) * 1000)::bigint::text as version';
const SIN_TABLA = 'Las fotos de perfil todavía no están disponibles. Avísale al administrador.';
/** ¿El error es porque falta la tabla de fotos? Sin ella todo lo demás sigue funcionando. */
const faltaTabla = (error: unknown) => {
  const e = error as { code?: string; message?: string };
  return e.code === '42P01' && String(e.message).includes('usuarios_fotos');
};

/** Versión de la foto de cada usuario que tiene una (cambia al poner otra). */
export async function versionesFotos(pool: pg.Pool): Promise<Map<string, string>> {
  try {
    const { rows } = await pool.query(`select usuario_id, ${VERSION} from public.usuarios_fotos`);
    return new Map(rows.map(r => [String(r.usuario_id), String(r.version)]));
  } catch (error) {
    if (!faltaTabla(error)) console.error('Fotos de perfil:', (error as Error).message);
    return new Map();
  }
}

interface Acceso { vigente(id: string, fresco?: boolean): Promise<{ usuario: string; nombre: string; rol: Rol } | null>; olvidar(id: string): void }

export function crearPerfil(pool: pg.Pool | null, abrirSesion: (res: Response, s: SesionUsuario) => void, sesion: (req: Request) => SesionUsuario | null, acceso: Acceso) {
  /** Versión de la foto de una persona, o null si no tiene (o si no se pudo consultar: la foto es un extra). */
  async function versionFoto(id: string): Promise<string | null> {
    if (!pool) return null;
    try {
      return (await pool.query(`select ${VERSION} from public.usuarios_fotos where usuario_id = $1`, [id])).rows[0]?.version ?? null;
    } catch (error) {
      if (!faltaTabla(error)) console.error('Foto de perfil:', (error as Error).message);
      return null;
    }
  }

  const rutas = express.Router();
  rutas.use(async (req, res, next) => {
    const s = sesion(req);
    if (!s) { res.status(401).json({ error: 'Inicia sesión para ver tu perfil.' }); return; }
    if (req.method !== 'GET' && req.get('sec-fetch-site') === 'cross-site') { res.status(403).json({ error: 'Abre la aplicación para hacer cambios.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Falta la conexión con la base de datos.' }); return; }
    try {
      const yo = await acceso.vigente(s.sub);
      if (!yo) { res.status(401).json({ error: 'Tu sesión ya no está activa. Vuelve a entrar.' }); return; }
      res.locals.yo = { id: s.sub, ...yo };
      next();
    } catch (error) { fallo(res, error, 'No se pudo comprobar tu sesión.'); }
  });
  const fallo = (res: Response, error: unknown, mensaje: string) => {
    console.error('Perfil:', (error as Error).message);
    if (faltaTabla(error)) res.status(503).json({ error: SIN_TABLA });
    else res.status(503).json({ error: mensaje });
  };
  const miId = (res: Response) => (res.locals.yo as { id: string }).id;

  rutas.get('/', async (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    try {
      const [fila, foto] = await Promise.all([
        pool!.query('select id, usuario, nombre, rol, creado_en, ultimo_ingreso from public.usuarios_acceso where id = $1', [miId(res)]),
        versionFoto(miId(res)),
      ]);
      res.json({ ...fila.rows[0], foto } as Perfil);
    } catch (error) { fallo(res, error, 'No se pudo consultar tu perfil.'); }
  });

  rutas.post('/', async (req, res) => {
    const nombre = normalizarNombre(req.body?.nombre);
    const problema = errorNombre(nombre);
    if (problema) { res.status(400).json({ error: problema }); return; }
    try {
      const fila = (await pool!.query(
        "update public.usuarios_acceso set nombre = $2, actualizado_en = now() where id = $1 and estado = 'activo' returning usuario, nombre, rol", [miId(res), nombre])).rows[0];
      if (!fila) { res.status(401).json({ error: 'Tu sesión ya no está activa. Vuelve a entrar.' }); return; }
      acceso.olvidar(miId(res));
      // La sesión lleva el nombre (queda en lo que guarda cada módulo): se renueva con el nuevo.
      abrirSesion(res, { sub: miId(res), usuario: String(fila.usuario ?? ''), nombre: String(fila.nombre), rol: String(fila.rol) });
      res.json({ nombre: fila.nombre });
    } catch (error) { fallo(res, error, 'No se pudo guardar tu nombre. Inténtalo de nuevo.'); }
  });

  // { foto: "data:image/jpeg;base64,…" } la pone; { foto: null } la quita.
  rutas.post('/foto', async (req, res) => {
    const foto: unknown = req.body?.foto;
    try {
      if (foto === null) {
        await pool!.query('delete from public.usuarios_fotos where usuario_id = $1', [miId(res)]);
        res.json({ foto: null });
        return;
      }
      const base64 = typeof foto === 'string' ? /^data:image\/[a-z]+;base64,([A-Za-z0-9+/]+={0,2})$/.exec(foto)?.[1] : undefined;
      const bytes = Buffer.from(base64 ?? '', 'base64');
      const tipo = tipoFoto(bytes);
      if (!tipo) { res.status(400).json({ error: 'Esa foto no se puede usar. Prueba con una imagen JPG o PNG.' }); return; }
      if (bytes.length > FOTO_MAX) { res.status(413).json({ error: 'La foto pesa demasiado. Prueba con otra.' }); return; }
      const { rows } = await pool!.query(
        `insert into public.usuarios_fotos (usuario_id, foto, tipo) values ($1, $2, $3)
         on conflict (usuario_id) do update set foto = excluded.foto, tipo = excluded.tipo, actualizado_en = now() returning ${VERSION}`, [miId(res), bytes, tipo]);
      res.json({ foto: rows[0].version });
    } catch (error) { fallo(res, error, 'No se pudo guardar la foto. Inténtalo de nuevo.'); }
  });

  rutas.get('/foto/:id', async (req, res) => {
    const id = String(req.params.id);
    const yo = res.locals.yo as { id: string; rol: Rol };
    if (!/^[0-9a-f-]{36}$/i.test(id)) { res.sendStatus(404); return; }
    if (id !== yo.id && yo.rol !== 'administrador') { res.sendStatus(403); return; }
    try {
      const fila = (await pool!.query('select foto, tipo from public.usuarios_fotos where usuario_id = $1', [id])).rows[0];
      if (!fila) { res.sendStatus(404); return; }
      res.setHeader('Content-Type', String(fila.tipo));
      res.setHeader('X-Content-Type-Options', 'nosniff');
      // La dirección lleva la versión (?v=): al cambiar la foto cambia la dirección, así que esta se puede guardar.
      res.setHeader('Cache-Control', 'private, max-age=604800, immutable');
      res.end(Buffer.from(fila.foto as Uint8Array));
    } catch (error) {
      if (faltaTabla(error)) { res.sendStatus(404); return; }
      fallo(res, error, 'No se pudo consultar la foto.');
    }
  });

  return { rutas, versionFoto };
}

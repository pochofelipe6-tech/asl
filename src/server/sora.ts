import { randomUUID } from 'node:crypto';
import express from 'express';
import type { Request, Response } from 'express';
import type pg from 'pg';
import { esDeTema, normalizar } from '../shared/sora.ts';
import type { Ensenanza, Memoria, TipoEnsenanza } from '../shared/sora.ts';
import { rutasDescargas } from './sora-descargas.ts';

// La memoria de WALL-E (src/shared/sora.ts): lo que le enseñan los usuarios y las preguntas que no supo responder.
// Se guarda como una fila de public.t1_hojas_manuales (id «sora:memoria»), la misma tabla de las hojas que se editan a
// mano. Cualquier usuario con sesión puede enseñarle (lo pidió la operación), por eso estas rutas van antes del permiso
// «solo administradores escriben». Cada cambio se hace sobre lo último guardado (con la fila bloqueada), así dos
// personas que enseñan a la vez no se pisan.
const ID = 'sora:memoria';
const MAX_ENSENANZAS = 2000;
const MAX_PENDIENTES = 100;
const MAX_TEXTO = 600;
const TIPOS: readonly TipoEnsenanza[] = ['dato', 'sinonimo', 'respuesta'];
export const POR_SU_CUENTA = 'WALL-E (aprendió por su cuenta)';

type Sesion = { sub: string; nombre: string; rol: string } | null;
const vacia = (): Memoria => ({ ensenanzas: [], pendientes: [] });
const texto = (v: unknown) => (typeof v === 'string' ? v.trim().replace(/\s+/g, ' ') : '');
const valido = (t: string) => t.length > 0 && t.length <= MAX_TEXTO;

function leer(datos: unknown): Memoria {
  const d = (datos ?? {}) as Partial<Memoria>;
  return { ensenanzas: Array.isArray(d.ensenanzas) ? d.ensenanzas : [], pendientes: Array.isArray(d.pendientes) ? d.pendientes : [] };
}

/** Aplica un cambio pedido a la memoria. Devuelve el mensaje de error si el pedido no es válido. */
export function cambiarMemoria(m: Memoria, cuerpo: Record<string, unknown>, usuario: string, ahora = new Date()): string | null {
  const fecha = ahora.toISOString();
  switch (cuerpo.accion) {
    case 'ensenar': {
      const tipo = cuerpo.tipo as TipoEnsenanza, tema = texto(cuerpo.tema), dicho = texto(cuerpo.texto);
      if (!TIPOS.includes(tipo) || !valido(tema) || !valido(dicho)) return 'La enseñanza no es válida.';
      // Lo mismo enseñado otra vez reemplaza lo anterior.
      const igual = m.ensenanzas.findIndex(e => e.tipo === tipo && normalizar(e.tema) === normalizar(tema));
      // Lo que WALL-E aprende por su cuenta (de una pregunta reformulada) queda a su nombre.
      const nueva: Ensenanza = { id: randomUUID(), tipo, tema, texto: dicho, usuario: cuerpo.sola === true ? POR_SU_CUENTA : usuario, fecha };
      if (igual >= 0) m.ensenanzas.splice(igual, 1);
      m.ensenanzas.unshift(nueva);
      m.ensenanzas.length = Math.min(m.ensenanzas.length, MAX_ENSENANZAS);
      const resuelve = texto(cuerpo.resuelve);
      if (resuelve) m.pendientes = m.pendientes.filter(p => normalizar(p.pregunta) !== normalizar(resuelve));
      return null;
    }
    case 'olvidar': {
      const tema = texto(cuerpo.tema);
      if (!valido(tema)) return 'Falta qué olvidar.';
      m.ensenanzas = m.ensenanzas.filter(e => !esDeTema(e, tema));
      return null;
    }
    case 'borrar': {
      const id = texto(cuerpo.id);
      if (!id) return 'Falta cuál borrar.';
      m.ensenanzas = m.ensenanzas.filter(e => e.id !== id);
      return null;
    }
    case 'pendiente': {
      const pregunta = texto(cuerpo.pregunta);
      if (!valido(pregunta)) return 'La pregunta no es válida.';
      m.pendientes = [{ pregunta, usuario, fecha }, ...m.pendientes.filter(p => normalizar(p.pregunta) !== normalizar(pregunta))].slice(0, MAX_PENDIENTES);
      return null;
    }
    case 'quitar-pendiente': {
      const pregunta = texto(cuerpo.pregunta);
      m.pendientes = m.pendientes.filter(p => normalizar(p.pregunta) !== normalizar(pregunta));
      return null;
    }
    default: return 'No sé qué cambio es ese.';
  }
}

/** Rutas bajo /api/sora: leer la memoria y cambiarla (cualquier usuario con sesión activa). */
export function rutasSora(pool: pg.Pool | null, sesion: (req: Request, res: Response) => Promise<Sesion>) {
  const router = express.Router();
  router.use(async (req, res, next) => {
    const s = await sesion(req, res);
    if (!s) { res.status(401).json({ error: 'Inicia sesión para hablar con WALL-E.' }); return; }
    res.locals.sesion = s;
    next();
  });
  // La carpeta Descargas (solo con la app en el computador): para «sube los archivos del ZEXI».
  rutasDescargas(router);
  const fallo = (res: Response, error: unknown) => {
    console.error('WALL-E:', (error as Error).message);
    res.status(503).json({ error: 'No pude guardar en mi memoria. Reintenta en un momento.' });
  };

  // La tabla ya existe (la usan las hojas del 4. Tránsitos); si no, se crea igual que allá.
  let lista: Promise<void> | null = null;
  const crear = (db: pg.Pool) => (lista ??= db.query(`create table if not exists public.t1_hojas_manuales (
      id text primary key, datos jsonb not null, version integer not null default 1,
      usuario_id text, usuario_nombre text not null, actualizado_en timestamptz not null default now())`)
    .then(() => undefined, error => { lista = null; throw error; }));

  router.get('/memoria', async (_req, res) => {
    if (!pool) { res.json({ memoria: vacia(), sinBase: true }); return; }
    try {
      await crear(pool);
      const { rows } = await pool.query('select datos from public.t1_hojas_manuales where id = $1', [ID]);
      res.json({ memoria: leer(rows[0]?.datos) });
    } catch (error) { fallo(res, error); }
  });

  router.post('/memoria', async (req, res) => {
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para que WALL-E recuerde.' }); return; }
    const s = res.locals.sesion as NonNullable<Sesion>;
    const cuerpo = (req.body ?? {}) as Record<string, unknown>;
    try {
      await crear(pool);
      const client = await pool.connect();
      try {
        await client.query('begin');
        const { rows } = await client.query('select datos, version from public.t1_hojas_manuales where id = $1 for update', [ID]);
        const memoria = leer(rows[0]?.datos);
        const error = cambiarMemoria(memoria, cuerpo, s.nombre);
        if (error) { await client.query('rollback'); res.status(400).json({ error }); return; }
        await client.query(
          `insert into public.t1_hojas_manuales (id, datos, version, usuario_id, usuario_nombre) values ($1, $2::jsonb, 1, $3, $4)
           on conflict (id) do update set datos = excluded.datos, version = public.t1_hojas_manuales.version + 1,
             usuario_id = excluded.usuario_id, usuario_nombre = excluded.usuario_nombre, actualizado_en = now()`,
          [ID, JSON.stringify(memoria), s.sub, s.nombre]);
        await client.query('commit');
        res.json({ memoria });
      } catch (error) {
        await client.query('rollback').catch(() => undefined);
        throw error;
      } finally { client.release(); }
    } catch (error) { fallo(res, error); }
  });
  return router;
}

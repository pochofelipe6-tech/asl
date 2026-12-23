import express from 'express';
import type { Request, Response } from 'express';
import type pg from 'pg';
import { MAX_RESPUESTAS_LISTADO, buscarFormulario, normalizarRespuestas } from '../shared/formularios.ts';

const TABLA_FALTANTE = 'Falta crear la tabla de respuestas. Ejecuta supabase/formularios_schema.sql en Supabase.';
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
/** Lo que se guarda de una vez con POST /respuestas/varias (la plantilla de Estibas certificadas). */
const MAX_RESPUESTAS_POR_LOTE = 2000;

// Cualquier usuario con sesión puede registrar, editar y eliminar respuestas (decisión del usuario, 24/11/2026).
interface UsuarioSesion { sub: string; nombre: string }

export function rutasFormularios(pool: pg.Pool | null, sesion: (req: Request) => UsuarioSesion | null) {
  const router = express.Router();
  router.use((req, res, next) => {
    if (!sesion(req)) { res.status(401).json({ error: 'Inicia sesión para abrir los formularios.' }); return; }
    if (req.method !== 'GET' && req.get('sec-fetch-site') === 'cross-site') { res.status(403).json({ error: 'Abre la aplicación para guardar datos.' }); return; }
    res.setHeader('Cache-Control', 'no-store');
    next();
  });

  const fallo = (res: Response, error: unknown, accion: string, mensaje: string) => {
    if ((error as { code?: string }).code === '42P01') { res.status(503).json({ error: TABLA_FALTANTE }); return; }
    console.error(`${accion} de formularios:`, (error as Error).message);
    res.status(503).json({ error: mensaje });
  };

  router.get('/respuestas', async (req, res) => {
    const formulario = buscarFormulario(req.query.formulario);
    if (!formulario) { res.status(404).json({ error: 'El formulario no existe.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para consultar las respuestas.' }); return; }
    try {
      const { rows } = await pool.query(
        `select id, usuario_nombre, creado_en, respuestas from public.formularios_respuestas
         where formulario = $1 order by creado_en desc, id desc limit ${MAX_RESPUESTAS_LISTADO + 1}`,
        [formulario.id],
      );
      res.json({ respuestas: rows.slice(0, MAX_RESPUESTAS_LISTADO), truncado: rows.length > MAX_RESPUESTAS_LISTADO });
    } catch (error) {
      fallo(res, error, 'Consulta', 'No se pudieron consultar las respuestas. Reintenta en un momento.');
    }
  });

  router.post('/respuestas', async (req, res) => {
    const formulario = buscarFormulario(req.body?.formulario);
    if (!formulario) { res.status(404).json({ error: 'El formulario no existe.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para guardar.' }); return; }
    let respuestas;
    try { respuestas = normalizarRespuestas(formulario, req.body?.respuestas); }
    catch (error) { res.status(400).json({ error: (error as Error).message }); return; }
    const usuario = sesion(req)!;
    try {
      const { rows } = await pool.query(
        `insert into public.formularios_respuestas (formulario, respuestas, usuario_id, usuario_nombre)
         values ($1, $2, $3, $4) returning id, usuario_nombre, creado_en, respuestas`,
        [formulario.id, JSON.stringify(respuestas), usuario.sub, usuario.nombre],
      );
      res.status(201).json({ respuesta: rows[0] });
    } catch (error) {
      fallo(res, error, 'Guardado', 'No se pudo guardar la respuesta. Reintenta en un momento.');
    }
  });

  /**
   * Reemplaza todas las respuestas del formulario por las de un Excel (módulo Inventario activos): borra las guardadas
   * y guarda las nuevas en una sola transacción. «esperadas» es cuántas había cuando se revisó el archivo; si cambiaron
   * mientras tanto (por ejemplo, un CD envió un conteo), no se toca nada.
   */
  router.post('/respuestas/reemplazar', async (req, res) => {
    const formulario = buscarFormulario(req.body?.formulario);
    if (!formulario) { res.status(404).json({ error: 'El formulario no existe.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para guardar.' }); return; }
    const lista: unknown = req.body?.respuestas;
    if (!Array.isArray(lista) || !lista.length) { res.status(400).json({ error: 'El archivo no trae conteos para guardar.' }); return; }
    if (lista.length > MAX_RESPUESTAS_LISTADO) { res.status(400).json({ error: `Se pueden subir hasta ${MAX_RESPUESTAS_LISTADO.toLocaleString('es-CO')} conteos por archivo.` }); return; }
    const esperadas: unknown = req.body?.esperadas;
    if (esperadas !== undefined && (!Number.isInteger(esperadas) || (esperadas as number) < 0)) { res.status(400).json({ error: 'La solicitud no es válida.' }); return; }
    const filas: { creado_en: string; respuestas: unknown }[] = [];
    for (let i = 0; i < lista.length; i++) {
      const x = lista[i] as { creado_en?: unknown; respuestas?: unknown } | null;
      const ms = typeof x?.creado_en === 'string' ? Date.parse(x.creado_en) : NaN;
      const anio = new Date(ms).getUTCFullYear();
      if (!Number.isFinite(ms) || anio < 2000 || anio > 2100) { res.status(400).json({ error: `Conteo ${i + 1}: la fecha no es válida.` }); return; }
      try { filas.push({ creado_en: new Date(ms).toISOString(), respuestas: normalizarRespuestas(formulario, x?.respuestas) }); }
      catch (error) { res.status(400).json({ error: `Conteo ${i + 1}: ${(error as Error).message}` }); return; }
    }
    const usuario = sesion(req)!;
    let client: pg.PoolClient | null = null;
    try {
      client = await pool.connect();
      await client.query('begin');
      const borradas = await client.query('delete from public.formularios_respuestas where formulario = $1', [formulario.id]);
      if (esperadas !== undefined && borradas.rowCount !== esperadas) {
        await client.query('rollback');
        res.status(409).json({ error: 'Mientras revisabas el archivo cambiaron los conteos guardados (llegó o se borró alguno). No se borró nada: vuelve a subir el archivo para ver la información actual.' });
        return;
      }
      await client.query(
        `insert into public.formularios_respuestas (formulario, respuestas, usuario_id, usuario_nombre, creado_en)
         select $1, x.respuestas, $3, $4, x.creado_en from jsonb_to_recordset($2::jsonb) as x(respuestas jsonb, creado_en timestamptz)`,
        [formulario.id, JSON.stringify(filas), usuario.sub, `${usuario.nombre} (Excel)`],
      );
      await client.query('commit');
      res.json({ borradas: borradas.rowCount ?? 0, guardadas: filas.length });
    } catch (error) {
      await client?.query('rollback').catch(() => undefined);
      fallo(res, error, 'Reemplazo', 'No se pudo guardar el archivo. No se borró nada; reintenta en un momento.');
    } finally {
      client?.release();
    }
  });

  /**
   * Guarda varias respuestas de una vez (la plantilla de Estibas certificadas), sin tocar las que ya están: se guardan
   * todas o ninguna (si una no es válida, no se guarda nada y se dice cuál).
   */
  router.post('/respuestas/varias', async (req, res) => {
    const formulario = buscarFormulario(req.body?.formulario);
    if (!formulario) { res.status(404).json({ error: 'El formulario no existe.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para guardar.' }); return; }
    const lista: unknown = req.body?.respuestas;
    if (!Array.isArray(lista) || !lista.length) { res.status(400).json({ error: 'El archivo no trae respuestas para guardar.' }); return; }
    if (lista.length > MAX_RESPUESTAS_POR_LOTE) { res.status(400).json({ error: `Se pueden subir hasta ${MAX_RESPUESTAS_POR_LOTE.toLocaleString('es-CO')} respuestas por archivo.` }); return; }
    const filas: { respuestas: unknown }[] = [];
    for (let i = 0; i < lista.length; i++) {
      try { filas.push({ respuestas: normalizarRespuestas(formulario, lista[i]) }); }
      catch (error) { res.status(400).json({ error: `Respuesta ${i + 1}: ${(error as Error).message}` }); return; }
    }
    const usuario = sesion(req)!;
    try {
      await pool.query(
        `insert into public.formularios_respuestas (formulario, respuestas, usuario_id, usuario_nombre)
         select $1, x.respuestas, $3, $4 from jsonb_to_recordset($2::jsonb) as x(respuestas jsonb)`,
        [formulario.id, JSON.stringify(filas), usuario.sub, `${usuario.nombre} (plantilla)`],
      );
      res.status(201).json({ guardadas: filas.length });
    } catch (error) {
      fallo(res, error, 'Guardado en lote', 'No se pudo guardar el archivo. No se guardó nada; reintenta en un momento.');
    }
  });

  /** Busca la respuesta por su id. Si no existe, responde el error y devuelve null. */
  async function buscarRespuesta(req: Request, res: Response, db: pg.Pool) {
    const id = req.params.id;
    if (typeof id !== 'string' || !UUID.test(id)) { res.status(404).json({ error: 'La respuesta no existe.' }); return null; }
    const { rows } = await db.query('select id, formulario from public.formularios_respuestas where id = $1', [id]);
    const fila = rows[0] as { id: string; formulario: string } | undefined;
    if (!fila) { res.status(404).json({ error: 'La respuesta ya no existe. Actualiza la tabla.' }); return null; }
    return fila;
  }

  router.put('/respuestas/:id', async (req, res) => {
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para guardar.' }); return; }
    try {
      const fila = await buscarRespuesta(req, res, pool);
      if (!fila) return;
      const formulario = buscarFormulario(fila.formulario);
      if (!formulario) { res.status(404).json({ error: 'El formulario no existe.' }); return; }
      let respuestas;
      try { respuestas = normalizarRespuestas(formulario, req.body?.respuestas); }
      catch (error) { res.status(400).json({ error: (error as Error).message }); return; }
      // La fecha del reporte no cambia: corregir un conteo no lo vuelve más reciente.
      const { rows } = await pool.query(
        'update public.formularios_respuestas set respuestas = $2 where id = $1 returning id, usuario_nombre, creado_en, respuestas',
        [fila.id, JSON.stringify(respuestas)],
      );
      res.json({ respuesta: rows[0] });
    } catch (error) {
      fallo(res, error, 'Edición', 'No se pudo guardar el cambio. Reintenta en un momento.');
    }
  });

  router.delete('/respuestas/:id', async (req, res) => {
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para eliminar.' }); return; }
    try {
      const fila = await buscarRespuesta(req, res, pool);
      if (!fila) return;
      await pool.query('delete from public.formularios_respuestas where id = $1', [fila.id]);
      res.status(204).end();
    } catch (error) {
      fallo(res, error, 'Eliminación', 'No se pudo eliminar la respuesta. Reintenta en un momento.');
    }
  });

  return router;
}

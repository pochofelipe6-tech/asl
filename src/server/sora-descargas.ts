import { createReadStream } from 'node:fs';
import { readdir, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import type { Request, Router } from 'express';

// La carpeta Descargas del computador donde corre la app, para que WALL-E suba los archivos que llegan allí («sube los
// archivos del ZEXI»): solo la lista de las hojas de cálculo de esa carpeta (sin subcarpetas) y el archivo que se pida
// de esa lista. Solo con la app corriendo en el computador (npm start), nunca publicada (Vercel), y solo para pedidos
// del mismo computador con sesión iniciada (las rutas de WALL-E ya piden sesión).
const EXTENSIONES = /\.(xlsx|xlsm|xlsb|xls|csv)$/i;
const MAX_ARCHIVOS = 300;

/** La carpeta: CARPETA_DESCARGAS si se configuró, si no la Descargas del usuario. */
export const carpetaDescargas = () => resolve(process.env.CARPETA_DESCARGAS || join(homedir(), 'Downloads'));

const LOCALES = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1']);
/** Solo la app local y solo desde el mismo computador. */
export const puedeLeerDescargas = (req: Pick<Request, 'socket'>) => !process.env.VERCEL && LOCALES.has(req.socket.remoteAddress ?? '');

/** Un nombre de la carpeta (sin rutas ni «..») con extensión de hoja de cálculo, o null. */
export function nombreSeguro(nombre: unknown): string | null {
  if (typeof nombre !== 'string' || !nombre || nombre.length > 260) return null;
  if (basename(nombre) !== nombre || nombre.includes('/') || nombre.includes('\\') || nombre.startsWith('.')) return null;
  return EXTENSIONES.test(nombre) ? nombre : null;
}

export function rutasDescargas(router: Router) {
  const soloLocal = { error: 'Solo puedo entrar a tu carpeta Descargas con la app abierta en tu computador.', soloLocal: true };

  router.get('/descargas', async (req, res) => {
    if (!puedeLeerDescargas(req)) { res.status(403).json(soloLocal); return; }
    const carpeta = carpetaDescargas();
    try {
      const entradas = await readdir(carpeta, { withFileTypes: true });
      const archivos = (await Promise.all(entradas.filter(e => e.isFile() && nombreSeguro(e.name)).map(async e => {
        const s = await stat(join(carpeta, e.name)).catch(() => null);
        return s ? { nombre: e.name, tamano: s.size, modificado: s.mtimeMs } : null;
      }))).filter(a => a !== null).sort((a, b) => b.modificado - a.modificado).slice(0, MAX_ARCHIVOS);
      res.json({ archivos });
    } catch {
      res.status(404).json({ error: 'No encontré la carpeta Descargas en este computador.' });
    }
  });

  router.get('/descargas/archivo', async (req, res) => {
    if (!puedeLeerDescargas(req)) { res.status(403).json(soloLocal); return; }
    const nombre = nombreSeguro(req.query.nombre);
    if (!nombre) { res.status(400).json({ error: 'Ese archivo no se puede subir.' }); return; }
    const carpeta = carpetaDescargas();
    const ruta = resolve(carpeta, nombre);
    if (!ruta.startsWith(carpeta + sep)) { res.status(400).json({ error: 'Ese archivo no se puede subir.' }); return; }
    const s = await stat(ruta).catch(() => null);
    if (!s?.isFile()) { res.status(404).json({ error: `No encontré «${nombre}» en Descargas.` }); return; }
    res.setHeader('Content-Type', 'application/octet-stream');
    res.setHeader('Content-Length', String(s.size));
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('x-modificado', String(Math.round(s.mtimeMs)));
    createReadStream(ruta).on('error', () => res.destroy()).pipe(res);
  });
}

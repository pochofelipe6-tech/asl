// Quién puede cargar o cambiar datos. Desde el 15/12/2026, solo los administradores. Los demás usuarios solo ven y
// consultan: no suben archivos ni llenan formularios o solicitudes.
import type { NextFunction, Request, Response } from 'express';

/** La sesión confirmada en la base (null si no hay o ya no está activa). */
export type SesionConRol = { rol: string } | null;

export const SOLO_ADMINISTRADOR = 'Solo un administrador puede cargar o cambiar datos. Tu usuario puede ver y consultar la información.';

/**
 * Middleware para /api: deja pasar lo que solo lee (GET, HEAD, OPTIONS). Lo que escribe (POST, PUT, PATCH, DELETE…)
 * necesita una sesión activa con rol administrador, confirmado en la base: una cookie vieja no da permisos que ya
 * no tiene. Entrar, registrarse y salir se montan antes y no pasan por aquí.
 */
export function soloAdministradoresEscriben(sesion: (req: Request, res: Response) => Promise<SesionConRol>) {
  return async (req: Request, res: Response, next: NextFunction) => {
    if (req.method === 'GET' || req.method === 'HEAD' || req.method === 'OPTIONS') { next(); return; }
    const s = await sesion(req, res);
    if (!s) { res.status(401).json({ error: 'Inicia sesión para guardar datos.' }); return; }
    if (s.rol !== 'administrador') { res.status(403).json({ error: SOLO_ADMINISTRADOR }); return; }
    next();
  };
}

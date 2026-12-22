import express from 'express';
import type { Request, RequestHandler, Response } from 'express';
import type pg from 'pg';
import { createCipheriv, createDecipheriv, hkdfSync, randomBytes, randomInt, scrypt as scryptConCallback, timingSafeEqual } from 'node:crypto';
import { promisify } from 'node:util';
import {
  errorClave, errorNombre, errorUsuario, esPrincipal, esRol, normalizarNombre, normalizarUsuario,
  type Estado, type Rol, type UsuarioPanel,
} from '../shared/usuarios.ts';
import { TABLA_FOTOS, versionesFotos } from './perfil.ts';
import type { Actividad } from './actividad.ts';

// Acceso con usuario y contraseña (hasta diciembre de 2026 se entraba con la cédula).
// - Cada persona se registra con su usuario, su nombre y la contraseña que elija: queda "pendiente".
// - El administrador principal la aprueba (y le da un rol) o la rechaza; después puede editarla (nombre, usuario, rol,
//   activa o inactiva), restablecerle la contraseña o eliminarla.
// - Ya adentro, cada quien toca su nombre para ver su perfil, cambiar su nombre y su foto (src/server/perfil.ts) y
//   cambiar su contraseña (POST /api/clave).
// - Para entrar se compara contra un hash scrypt (sal propia por usuario). Además se guarda una copia que los
//   administradores pueden consultar en el panel (así lo pidió la operación): va cifrada con AES-256-GCM y una llave que
//   no está en la base (sale de JWT_SECRET). Quien pone su contraseña ve el aviso (AVISO_CLAVE). Las contraseñas de
//   antes de este cambio no tienen copia: solo se ven cuando la persona la cambia o se le restablece.
// - Tras 5 intentos fallidos con un usuario, ese usuario queda bloqueado 15 minutos (además del límite por IP).
// La tabla public.usuarios_acceso se crea sola la primera vez (ver supabase/usuarios.sql).

export interface SesionUsuario { sub: string; usuario: string; nombre: string; rol: string }
type Consulta = Pick<pg.PoolClient, 'query'>;

const scrypt = promisify(scryptConCallback) as (clave: string, sal: Buffer, largo: number, opciones: object) => Promise<Buffer>;
const SCRYPT = { N: 16384, r: 8, p: 1, maxmem: 64 * 1024 * 1024 };

/** Cifra una contraseña: "scrypt$N$r$p$sal$hash" (base64). */
export async function cifrarClave(clave: string): Promise<string> {
  const sal = randomBytes(16);
  const hash = await scrypt(clave.normalize('NFKC'), sal, 64, SCRYPT);
  return `scrypt$${SCRYPT.N}$${SCRYPT.r}$${SCRYPT.p}$${sal.toString('base64')}$${hash.toString('base64')}`;
}
export async function verificarClave(clave: string, guardada: string): Promise<boolean> {
  const partes = guardada.split('$');
  if (partes.length !== 6 || partes[0] !== 'scrypt') return false;
  const [, N, r, p, sal, hash] = partes;
  const esperado = Buffer.from(hash, 'base64');
  const obtenido = await scrypt(clave.normalize('NFKC'), Buffer.from(sal, 'base64'), esperado.length, { N: Number(N), r: Number(r), p: Number(p), maxmem: SCRYPT.maxmem });
  return obtenido.length === esperado.length && timingSafeEqual(obtenido, esperado);
}

/** Copia cifrada que los administradores pueden consultar: "v1$iv$sello$datos" (base64). */
export interface CofreClaves { cifrar(clave: string): string; descifrar(guardada: string | null): string | null }
export function crearCofre(secreto: string): CofreClaves {
  const llave = Buffer.from(hkdfSync('sha256', secreto, '', 'usuarios_acceso:clave_visible:v1', 32));
  return {
    cifrar(clave) {
      const iv = randomBytes(12);
      const c = createCipheriv('aes-256-gcm', llave, iv);
      const datos = Buffer.concat([c.update(clave, 'utf8'), c.final()]);
      return ['v1', iv.toString('base64'), c.getAuthTag().toString('base64'), datos.toString('base64')].join('$');
    },
    /** null si no hay copia o si se cifró con otra llave (otro JWT_SECRET). */
    descifrar(guardada) {
      const [version, iv, sello, datos] = (guardada ?? '').split('$');
      if (version !== 'v1' || !iv || !sello || !datos) return null;
      try {
        const d = createDecipheriv('aes-256-gcm', llave, Buffer.from(iv, 'base64'), { authTagLength: 16 });
        d.setAuthTag(Buffer.from(sello, 'base64'));
        return Buffer.concat([d.update(Buffer.from(datos, 'base64')), d.final()]).toString('utf8');
      } catch { return null; }
    },
  };
}

/** Contraseña temporal para un restablecimiento: 10 caracteres fáciles de dictar (sin 0/O ni 1/l/I), con letras y números. */
export function claveTemporal(): string {
  const letras = 'ABCDEFGHJKMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz', numeros = '23456789', todos = letras + numeros;
  const c = Array.from({ length: 10 }, () => todos[randomInt(todos.length)]);
  c[randomInt(5)] = letras[randomInt(letras.length)];
  c[5 + randomInt(5)] = numeros[randomInt(numeros.length)];
  return c.join('');
}

const TABLA = `create table if not exists public.usuarios_acceso (
  id uuid primary key default gen_random_uuid(),
  usuario text,
  cedula text unique,
  nombre text not null,
  clave text not null,
  clave_visible text,
  clave_inicial boolean not null default false,
  rol text not null default 'usuario' check (rol in ('administrador', 'usuario')),
  estado text not null default 'pendiente' check (estado in ('pendiente', 'activo', 'inactivo', 'rechazado')),
  debe_cambiar boolean not null default false,
  intentos_fallidos integer not null default 0,
  bloqueado_hasta timestamptz,
  ultimo_ingreso timestamptz,
  aprobado_por text,
  aprobado_en timestamptz,
  creado_en timestamptz not null default now(),
  actualizado_en timestamptz not null default now()
)`;
/** Un usuario por persona, sin distinguir mayúsculas («Pedro.av41» y «pedro.av41» son el mismo). */
const INDICE = 'create unique index if not exists usuarios_acceso_usuario on public.usuarios_acceso (lower(usuario))';
const COLUMNAS_PANEL = 'id, usuario, nombre, rol, estado, debe_cambiar, clave_inicial, (clave_visible is not null) as con_clave, creado_en, ultimo_ingreso, aprobado_por, aprobado_en';
const INCORRECTO = 'Usuario o contraseña incorrectos.';
const MAX_INTENTOS = 5;
const MINUTOS_BLOQUEO = 15;
/** Cada cuánto se vuelve a confirmar en la base que una sesión sigue activa (y con qué rol). */
const VIGENCIA_MS = 60_000;

export function crearAcceso(pool: pg.Pool | null, abrirSesion: (res: Response, s: SesionUsuario) => void, sesion: (req: Request) => SesionUsuario | null, cofre: CofreClaves, actividad?: Actividad) {
  let tablaLista: Promise<void> | null = null;
  const crearTabla = (db: pg.Pool) => (tablaLista ??= (async () => {
    const client = await db.connect();
    try {
      await client.query('begin');
      await client.query('select pg_advisory_xact_lock(hashtext($1))', ['usuarios_acceso:crear']);
      await client.query(TABLA);
      await client.query(INDICE);
      await client.query(TABLA_FOTOS);
      for (const tabla of ['usuarios_acceso', 'usuarios_fotos']) {
        await client.query(`alter table public.${tabla} enable row level security`);
        await client.query(`revoke all on public.${tabla} from anon, authenticated`);
      }
      await client.query('commit');
    } catch (error) {
      await client.query('rollback').catch(() => undefined);
      tablaLista = null;
      throw error;
    } finally { client.release(); }
  })());
  /** Corre "accion"; si falta la tabla, la crea y vuelve a intentar una vez. */
  const conTabla = async <T>(db: pg.Pool, accion: () => Promise<T>): Promise<T> => {
    try { return await accion(); } catch (error) {
      const e = error as { code?: string; message?: string };
      if (e.code !== '42P01' || !String(e.message).includes('usuarios_acceso')) throw error;
      await crearTabla(db);
      return accion();
    }
  };
  const fallo = (res: Response, error: unknown, mensaje: string) => {
    console.error('Usuarios:', (error as Error).message);
    res.status(503).json({ error: mensaje });
  };

  // Contraseña de mentira para comparar cuando el usuario no existe: así tarda lo mismo y no delata qué usuarios hay.
  let claveFalsa: Promise<string> | null = null;
  const falsa = () => (claveFalsa ??= cifrarClave(randomBytes(12).toString('hex')));

  // ¿La sesión sigue activa y con qué rol? (cada minuto se vuelve a mirar en la base; los cambios del panel la renuevan ya).
  interface Vigente { usuario: string; nombre: string; rol: Rol }
  const vigentes = new Map<string, { hasta: number; usuario: Vigente | null }>();
  async function vigente(id: string, fresco = false): Promise<Vigente | null> {
    const guardado = vigentes.get(id);
    if (!fresco && guardado && guardado.hasta > Date.now()) return guardado.usuario;
    if (!pool || !/^[0-9a-f-]{36}$/i.test(id)) return null;
    const { rows } = await conTabla(pool, () => pool.query('select usuario, nombre, rol, estado from public.usuarios_acceso where id = $1', [id]));
    const usuario = rows[0]?.estado === 'activo' ? { usuario: String(rows[0].usuario ?? ''), nombre: String(rows[0].nombre), rol: rows[0].rol as Rol } : null;
    vigentes.set(id, { hasta: Date.now() + VIGENCIA_MS, usuario });
    return usuario;
  }

  /** Minutos que le quedan de bloqueo a una cuenta por intentos fallidos (0 si no está bloqueada). */
  const minutosBloqueo = (hasta: string | Date | null) => {
    const ms = hasta ? new Date(hasta).getTime() - Date.now() : 0;
    return ms > 0 ? Math.max(1, Math.ceil(ms / 60_000)) : 0;
  };
  const bloqueada = (res: Response, minutos: number) =>
    res.status(429).json({ error: `Demasiados intentos fallidos con este usuario. Espera ${minutos} ${minutos === 1 ? 'minuto' : 'minutos'} e inténtalo de nuevo.` });
  async function anotarFallo(db: pg.Pool, fila: { id: unknown; intentos_fallidos: unknown }) {
    const intentos = Number(fila.intentos_fallidos) + 1;
    if (intentos >= MAX_INTENTOS) {
      await db.query(`update public.usuarios_acceso set intentos_fallidos = 0, bloqueado_hasta = now() + interval '${MINUTOS_BLOQUEO} minutes' where id = $1`, [fila.id]);
    } else await db.query('update public.usuarios_acceso set intentos_fallidos = $2 where id = $1', [fila.id, intentos]);
  }
  /** Guarda la contraseña que eligió la persona: el hash para entrar y la copia para el panel. */
  const guardarClave = async (db: pg.Pool, id: unknown, nueva: string) => {
    await db.query('update public.usuarios_acceso set clave = $2, clave_visible = $3, clave_inicial = false, debe_cambiar = false, intentos_fallidos = 0, bloqueado_hasta = null, actualizado_en = now() where id = $1',
      [id, await cifrarClave(nueva), cofre.cifrar(nueva)]);
  };

  const login: RequestHandler = async (req, res) => {
    if (!pool) { res.status(503).json({ error: 'El inicio de sesión no está disponible: falta la conexión con la base de datos.' }); return; }
    const usuario = normalizarUsuario(req.body?.usuario);
    const clave = String(req.body?.password ?? '');
    if (!usuario || !clave) { res.status(400).json({ error: 'Escribe tu usuario y tu contraseña.' }); return; }
    try {
      const fila = (await conTabla(pool, () => pool.query(
        'select id, usuario, nombre, clave, rol, estado, debe_cambiar, clave_inicial, intentos_fallidos, bloqueado_hasta from public.usuarios_acceso where lower(usuario) = lower($1)', [usuario]))).rows[0];
      if (!fila) { await verificarClave(clave, await falsa()); res.status(401).json({ error: INCORRECTO }); return; }
      const minutos = minutosBloqueo(fila.bloqueado_hasta);
      if (minutos) { bloqueada(res, minutos); return; }
      if (!(await verificarClave(clave, String(fila.clave)))) {
        await anotarFallo(pool, fila);
        res.status(401).json({ error: INCORRECTO });
        return;
      }
      // El estado solo se cuenta a quien ya dio la contraseña correcta.
      const estado = fila.estado as Estado;
      if (estado === 'pendiente') { res.status(403).json({ error: 'Tu registro está pendiente: un administrador debe aprobarlo antes de que puedas entrar.' }); return; }
      if (estado === 'rechazado') { res.status(403).json({ error: 'Tu registro no fue aprobado. Contacta con el administrador.' }); return; }
      if (estado === 'inactivo') { res.status(403).json({ error: 'Tu usuario está desactivado. Contacta con el administrador.' }); return; }
      await pool.query('update public.usuarios_acceso set intentos_fallidos = 0, bloqueado_hasta = null, ultimo_ingreso = now() where id = $1', [fila.id]);
      vigentes.set(String(fila.id), { hasta: Date.now() + VIGENCIA_MS, usuario: { usuario: String(fila.usuario), nombre: String(fila.nombre), rol: fila.rol as Rol } });
      abrirSesion(res, { sub: String(fila.id), usuario: String(fila.usuario), nombre: String(fila.nombre), rol: String(fila.rol) });
      await actividad?.anotar(String(fila.id), 'ingreso');
      // Con la contraseña asignada o la temporal se entra normal, y ya adentro se le pide cambiarla (hasta que la cambie).
      res.json({ nombre: fila.nombre, claveInicial: fila.clave_inicial === true || fila.debe_cambiar === true });
    } catch (error) {
      fallo(res, error, 'No se pudo iniciar sesión. Inténtalo más tarde.');
    }
  };

  /** La persona cambia su propia contraseña (tocando su nombre en el encabezado). Sirve para cualquier rol. */
  const cambiarClave: RequestHandler = async (req, res) => {
    const s = sesion(req);
    if (!s) { res.status(401).json({ error: 'Inicia sesión para cambiar tu contraseña.' }); return; }
    if (req.get('sec-fetch-site') === 'cross-site') { res.status(403).json({ error: 'Abre la aplicación para hacer cambios.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Falta la conexión con la base de datos.' }); return; }
    const actual = String(req.body?.actual ?? '');
    const nueva = String(req.body?.nueva ?? '');
    if (!actual) { res.status(400).json({ error: 'Escribe tu contraseña actual.' }); return; }
    try {
      const fila = (await conTabla(pool, () => pool.query(
        'select id, usuario, clave, estado, intentos_fallidos, bloqueado_hasta from public.usuarios_acceso where id = $1', [s.sub]))).rows[0];
      if (fila?.estado !== 'activo') { res.status(401).json({ error: 'Tu sesión ya no está activa. Vuelve a entrar.' }); return; }
      const minutos = minutosBloqueo(fila.bloqueado_hasta);
      if (minutos) { bloqueada(res, minutos); return; }
      if (!(await verificarClave(actual, String(fila.clave)))) {
        await anotarFallo(pool, fila);
        res.status(400).json({ code: 'ACTUAL', error: 'La contraseña actual no es correcta.' });
        return;
      }
      const problema = errorClave(nueva, String(fila.usuario ?? '')) ?? (nueva === actual ? 'La nueva contraseña debe ser distinta a la actual.' : null);
      if (problema) { res.status(400).json({ error: problema }); return; }
      await guardarClave(pool, fila.id, nueva);
      res.json({ mensaje: 'Contraseña cambiada. Úsala la próxima vez que entres.' });
    } catch (error) {
      fallo(res, error, 'No se pudo cambiar la contraseña. Inténtalo más tarde.');
    }
  };

  const registro: RequestHandler = async (req, res) => {
    if (!pool) { res.status(503).json({ error: 'El registro no está disponible: falta la conexión con la base de datos.' }); return; }
    const usuario = normalizarUsuario(req.body?.usuario);
    const nombre = normalizarNombre(req.body?.nombre);
    const clave = String(req.body?.password ?? '');
    const problema = errorUsuario(usuario) ?? errorNombre(nombre) ?? errorClave(clave, usuario);
    if (problema) { res.status(400).json({ error: problema }); return; }
    try {
      const hash = await cifrarClave(clave);
      const { rows } = await conTabla(pool, () => pool.query(
        'insert into public.usuarios_acceso (usuario, nombre, clave, clave_visible) values ($1, $2, $3, $4) on conflict (lower(usuario)) do nothing returning id', [usuario, nombre, hash, cofre.cifrar(clave)]));
      if (!rows[0]) { res.status(409).json({ error: 'Ese usuario ya existe: elige otro. Si es tuyo y olvidaste tu contraseña, pide al administrador que la restablezca.' }); return; }
      res.status(201).json({ mensaje: 'Registro enviado. Cuando un administrador lo apruebe podrás entrar con tu usuario y tu contraseña.' });
    } catch (error) {
      fallo(res, error, 'No se pudo registrar. Inténtalo más tarde.');
    }
  };

  // ---------- Panel de administración: /api/usuarios ----------
  // Cualquier administrador lo consulta; solo el principal (ADMIN_PRINCIPAL) cambia cuentas.
  const admin = express.Router();
  admin.use(async (req, res, next) => {
    const s = sesion(req);
    if (!s) { res.status(401).json({ error: 'Inicia sesión para administrar usuarios.' }); return; }
    if (req.method !== 'GET' && req.get('sec-fetch-site') === 'cross-site') { res.status(403).json({ error: 'Abre la aplicación para hacer cambios.' }); return; }
    if (!pool) { res.status(503).json({ error: 'Falta la conexión con la base de datos.' }); return; }
    res.setHeader('Cache-Control', 'no-store');
    try {
      // El rol se confirma en la base en cada petición: una sesión vieja no da permisos que ya no tiene.
      const yo = await vigente(s.sub, true);
      if (yo?.rol !== 'administrador') { res.status(403).json({ error: 'Solo un administrador puede administrar usuarios.' }); return; }
      res.locals.admin = { ...s, usuario: yo.usuario, nombre: yo.nombre };
      next();
    } catch (error) { fallo(res, error, 'No se pudo comprobar tu sesión.'); }
  });

  admin.get('/', async (_req, res) => {
    try {
      const [{ rows }, fotos] = await Promise.all([
        conTabla(pool!, () => pool!.query(`select ${COLUMNAS_PANEL} from public.usuarios_acceso order by (estado = 'pendiente') desc, creado_en desc, nombre`)),
        versionesFotos(pool!),
      ]);
      res.json({ usuarios: (rows as UsuarioPanel[]).map(u => ({ ...u, foto: fotos.get(u.id) ?? null })), puedeCambiar: esPrincipal((res.locals.admin as SesionUsuario).usuario) });
    } catch (error) { fallo(res, error, 'No se pudieron consultar los usuarios.'); }
  });

  // Lo que ha hecho una cuenta en la app (botón del reloj): cualquier administrador lo consulta (src/server/actividad.ts).
  admin.get('/:id/actividad', async (req, res) => {
    const id = String(req.params.id);
    if (!/^[0-9a-f-]{36}$/i.test(id) || !actividad) { res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
    try {
      const historial = await actividad.historial(id, req.query.dias);
      if (!historial) { res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
      res.json(historial);
    } catch (error) { fallo(res, error, 'No se pudo consultar el historial.'); }
  });

  // La contraseña de una cuenta, solo cuando el administrador toca «Ver» (no viaja en la lista).
  admin.get('/:id/clave', async (req, res) => {
    const id = String(req.params.id);
    if (!/^[0-9a-f-]{36}$/i.test(id)) { res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
    try {
      // Las contraseñas de los demás solo las ve un administrador que ya puso la suya: la asignada es fácil de adivinar.
      const sesionAdmin = res.locals.admin as SesionUsuario;
      const yo = (await pool!.query('select clave_inicial from public.usuarios_acceso where id = $1', [sesionAdmin.sub])).rows[0];
      if (yo?.clave_inicial) { res.status(409).json({ error: 'Para ver contraseñas, primero cambia la tuya: toca tu nombre.' }); return; }
      const fila = (await pool!.query('select usuario, clave_visible from public.usuarios_acceso where id = $1', [id])).rows[0];
      if (!fila) { res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
      if (esPrincipal(fila.usuario) && !esPrincipal(sesionAdmin.usuario)) { res.status(403).json({ error: 'La contraseña del administrador principal es privada.' }); return; }
      const clave = cofre.descifrar(fila.clave_visible);
      if (clave === null) { res.status(409).json({ error: 'Esta contraseña no se puede mostrar. Restablécela para darle una nueva.' }); return; }
      res.json({ clave });
    } catch (error) { fallo(res, error, 'No se pudo consultar la contraseña.'); }
  });

  admin.post('/:id', async (req, res) => {
    const id = String(req.params.id);
    const accion = String(req.body?.accion ?? '');
    const yo = res.locals.admin as SesionUsuario;
    if (!esPrincipal(yo.usuario)) { res.status(403).json({ error: 'Solo el administrador principal puede hacer cambios en los usuarios.' }); return; }
    if (!/^[0-9a-f-]{36}$/i.test(id)) { res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
    const client = await pool!.connect();
    try {
      await client.query('begin');
      // Un cambio a la vez: así dos administradores no dejan el sistema sin ninguno.
      await client.query('select pg_advisory_xact_lock(hashtext($1))', ['usuarios_acceso:cambios']);
      const fila = (await client.query(`select ${COLUMNAS_PANEL} from public.usuarios_acceso where id = $1 for update`, [id])).rows[0] as UsuarioPanel | undefined;
      if (!fila) { await client.query('rollback'); res.status(404).json({ error: 'Ese usuario no existe.' }); return; }
      const resultado = await aplicar(client, fila, accion, req.body ?? {}, yo);
      if ('error' in resultado) { await client.query('rollback'); res.status(resultado.estado).json({ error: resultado.error }); return; }
      await client.query('commit');
      vigentes.delete(id);
      res.json(resultado);
    } catch (error) {
      await client.query('rollback').catch(() => undefined);
      fallo(res, error, 'No se pudo guardar el cambio. Inténtalo de nuevo.');
    } finally { client.release(); }
  });

  type Resultado = { usuario: UsuarioPanel | null; temporal?: string } | { error: string; estado: number };
  async function aplicar(db: Consulta, u: UsuarioPanel, accion: string, cuerpo: Record<string, unknown>, yo: SesionUsuario): Promise<Resultado> {
    const rol = cuerpo.rol;
    const esYo = u.id === yo.sub;
    const otrosAdmins = async () => Number((await db.query(
      "select count(*)::int as n from public.usuarios_acceso where rol = 'administrador' and estado = 'activo' and id <> $1", [u.id])).rows[0].n);
    const dejaSinAdmins = async () => u.rol === 'administrador' && u.estado === 'activo' && (await otrosAdmins()) === 0;
    const guardar = async (sql: string, valores: unknown[] = []) =>
      (await db.query(`update public.usuarios_acceso set ${sql}, actualizado_en = now() where id = $1 returning ${COLUMNAS_PANEL}`, [u.id, ...valores])).rows[0] as UsuarioPanel;
    const no = (error: string, estado = 409): Resultado => ({ error, estado });

    switch (accion) {
      case 'aprobar':
        if (!esRol(rol)) return no('Elige el rol del usuario.', 400);
        if (u.estado !== 'pendiente' && u.estado !== 'rechazado') return no('Este usuario ya fue aprobado.');
        return { usuario: await guardar("estado = 'activo', rol = $2, aprobado_por = $3, aprobado_en = now()", [rol, `${yo.nombre} (${yo.usuario})`]) };
      case 'rechazar':
        if (u.estado !== 'pendiente') return no('Solo se puede rechazar un registro pendiente.');
        return { usuario: await guardar("estado = 'rechazado'") };
      case 'desactivar':
        if (esYo) return no('No puedes desactivarte a ti mismo.');
        if (u.estado !== 'activo') return no('Este usuario no está activo.');
        if (await dejaSinAdmins()) return no('Es el único administrador activo: aprueba o nombra otro antes de desactivarlo.');
        return { usuario: await guardar("estado = 'inactivo'") };
      case 'activar':
        if (u.estado !== 'inactivo') return no('Este usuario no está desactivado.');
        return { usuario: await guardar("estado = 'activo'") };
      case 'rol':
        if (!esRol(rol)) return no('Elige un rol válido.', 400);
        if (esYo) return no('No puedes cambiar tu propio rol.');
        if (u.estado !== 'activo' && u.estado !== 'inactivo') return no('Primero aprueba el registro.');
        if (rol !== 'administrador' && (await dejaSinAdmins())) return no('Es el único administrador activo: nombra otro antes de quitarle el rol.');
        return { usuario: await guardar('rol = $2', [rol]) };
      case 'editar': {
        if (esYo) return no('Tus datos se cambian en tu perfil: toca tu nombre.');
        if (u.estado !== 'activo' && u.estado !== 'inactivo') return no('Primero aprueba el registro.');
        const nombre = normalizarNombre(cuerpo.nombre), usuario = normalizarUsuario(cuerpo.usuario), estado = cuerpo.estado;
        const problema = errorNombre(nombre) ?? errorUsuario(usuario) ?? (esRol(rol) ? null : 'Elige un rol válido.')
          ?? (estado === 'activo' || estado === 'inactivo' ? null : 'Elige si la cuenta queda activa o inactiva.');
        if (problema) return no(problema, 400);
        if ((rol !== 'administrador' || estado !== 'activo') && (await dejaSinAdmins())) return no('Es el único administrador activo: nombra otro antes de quitarle el acceso.');
        if ((await db.query('select id from public.usuarios_acceso where lower(usuario) = lower($2) and id <> $1', [u.id, usuario])).rows[0]) return no('Ese usuario ya lo tiene otra persona: elige otro.');
        return { usuario: await guardar('nombre = $2, usuario = $3, rol = $4, estado = $5', [nombre, usuario, rol, estado]) };
      }
      case 'restablecer': {
        if (u.estado === 'pendiente' || u.estado === 'rechazado') return no('Primero aprueba el registro.');
        const temporal = claveTemporal();
        const usuario = await guardar('clave = $2, clave_visible = $3, clave_inicial = false, debe_cambiar = true, intentos_fallidos = 0, bloqueado_hasta = null', [await cifrarClave(temporal), cofre.cifrar(temporal)]);
        return { usuario, temporal };
      }
      case 'eliminar':
        if (esYo) return no('No puedes eliminar tu propia cuenta.');
        if (await dejaSinAdmins()) return no('Es el único administrador activo: nombra otro antes de eliminarlo.');
        await db.query('delete from public.usuarios_acceso where id = $1', [u.id]);
        return { usuario: null };
      default:
        return no('Acción desconocida.', 400);
    }
  }

  return { login, registro, cambiarClave, admin, vigente, olvidar: (id: string) => { vigentes.delete(id); } };
}

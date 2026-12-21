// Acceso con usuario y contraseña: reglas que comparten la página de ingreso, el panel de usuarios y el servidor.
// Cada persona se registra con su usuario (p. ej. «Maria.av10»), su nombre y la contraseña que elija; queda "pendiente"
// hasta que un administrador la apruebe y le asigne un rol (ver src/server/usuarios.ts).

export const ROLES = ['administrador', 'usuario'] as const;
export type Rol = (typeof ROLES)[number];
export const NOMBRE_ROL: Record<Rol, string> = { administrador: 'Administrador', usuario: 'Usuario' };
/** Qué puede hacer cada rol (se muestra en el panel al elegirlo). */
export const DETALLE_ROL: Record<Rol, string> = {
  administrador: 'Carga y cambia datos en todos los módulos, y consulta los usuarios y sus contraseñas.',
  usuario: 'Ve todos los módulos.',
};

/**
 * El administrador principal: el único que cambia cuentas (aprobar, rol, restablecer, desactivar, borrar). Los demás
 * administradores solo consultan el panel. Nadie más ve su contraseña: con ella podrían entrar como él y saltarse esto.
 */
export const ADMIN_PRINCIPAL = 'Andres.admin';
export const esPrincipal = (usuario: string | null | undefined) => (usuario ?? '').toLowerCase() === ADMIN_PRINCIPAL.toLowerCase();

export const ESTADOS = ['pendiente', 'activo', 'inactivo', 'rechazado'] as const;
export type Estado = (typeof ESTADOS)[number];
export const NOMBRE_ESTADO: Record<Estado, string> = { pendiente: 'Pendiente', activo: 'Activo', inactivo: 'Inactivo', rechazado: 'Rechazado' };

export const CLAVE_MIN = 8;
export const CLAVE_MAX = 72;

/** Aviso para quien pone su contraseña: los administradores la pueden consultar en el panel. */
export const AVISO_CLAVE = 'El administrador puede ver esta contraseña: no uses una que tengas en otro sitio.';

/** Usuario tal como se guarda: sin espacios ni tildes. Al entrar da igual escribirlo en mayúsculas o minúsculas. */
export const normalizarUsuario = (valor: unknown) => String(valor ?? '').normalize('NFD').replace(/\p{M}/gu, '').replace(/\s/g, '');

export function errorUsuario(usuario: string): string | null {
  if (!usuario) return 'Escribe tu usuario.';
  if (usuario.length < 3 || usuario.length > 40) return 'El usuario debe tener entre 3 y 40 caracteres.';
  if (!/^[A-Za-z][A-Za-z0-9._-]*$/.test(usuario)) return 'El usuario empieza por una letra y solo lleva letras, números, puntos y guiones.';
  return null;
}

/** Nombre completo: espacios de más fuera, letras (con tildes), espacios, puntos, apóstrofos y guiones. */
export const normalizarNombre = (valor: unknown) => String(valor ?? '').trim().replace(/\s+/g, ' ');
export function errorNombre(nombre: string): string | null {
  if (!nombre) return 'Escribe tu nombre completo.';
  if (nombre.length < 3 || nombre.length > 80) return 'El nombre debe tener entre 3 y 80 caracteres.';
  if (!/^[\p{L}][\p{L} .'\-]*$/u.test(nombre)) return 'El nombre solo puede llevar letras y espacios.';
  return null;
}

/** Contraseña: 8 a 72 caracteres, con al menos una letra y un número, y que no contenga el usuario. */
export function errorClave(clave: string, usuario = ''): string | null {
  if (!clave) return 'Escribe una contraseña.';
  if (clave.length < CLAVE_MIN) return `La contraseña debe tener al menos ${CLAVE_MIN} caracteres.`;
  if (clave.length > CLAVE_MAX) return `La contraseña puede tener máximo ${CLAVE_MAX} caracteres.`;
  if (!/\p{L}/u.test(clave) || !/\d/.test(clave)) return 'La contraseña debe tener letras y números.';
  if (usuario && clave.toLowerCase().includes(usuario.toLowerCase())) return 'La contraseña no puede contener tu usuario.';
  return null;
}

export const esRol = (v: unknown): v is Rol => typeof v === 'string' && (ROLES as readonly string[]).includes(v);

/**
 * Usuario tal como lo ve el panel de administración. La contraseña no viaja en la lista: "con_clave" dice si se puede
 * consultar (se pide una por una) y "clave_inicial", si todavía usa la que se le asignó al crear la cuenta.
 */
export interface UsuarioPanel {
  id: string; usuario: string | null; nombre: string; rol: Rol; estado: Estado; debe_cambiar: boolean;
  clave_inicial: boolean; con_clave: boolean;
  creado_en: string; ultimo_ingreso: string | null; aprobado_por: string | null; aprobado_en: string | null;
  /** Versión de su foto de perfil (solo viene en la lista; vacío si no tiene). */
  foto?: string | null;
}

/** Lo que cada persona ve de su propia cuenta al tocar su nombre. "foto" es la versión de su foto, o null. */
export interface Perfil { id: string; usuario: string | null; nombre: string; rol: Rol; creado_en: string; ultimo_ingreso: string | null; foto: string | null }

/** La foto se guarda cuadrada y pequeña: el navegador la recorta a este lado (en puntos) antes de enviarla. */
export const FOTO_LADO = 320;
export const FOTO_MAX = 300 * 1024;
export const urlFoto = (id: string, version: string) => `/api/perfil/foto/${encodeURIComponent(id)}?v=${encodeURIComponent(version)}`;
/** Qué imagen es según sus primeros bytes (no por lo que diga el archivo); null si no es una de las que se aceptan. */
export function tipoFoto(b: Uint8Array): 'image/jpeg' | 'image/png' | 'image/webp' | null {
  const empieza = (desde: number, ...bytes: number[]) => bytes.every((v, i) => b[desde + i] === v);
  if (empieza(0, 0xff, 0xd8, 0xff)) return 'image/jpeg';
  if (empieza(0, 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)) return 'image/png';
  if (empieza(0, 0x52, 0x49, 0x46, 0x46) && empieza(8, 0x57, 0x45, 0x42, 0x50)) return 'image/webp';
  return null;
}

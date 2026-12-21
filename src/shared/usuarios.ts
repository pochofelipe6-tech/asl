// Acceso con usuario y contraseña: reglas que comparten la página de ingreso, el panel de usuarios y el servidor.
// Cada persona se registra con su usuario (p. ej. «Maria.av10»), su nombre y la contraseña que elija; queda "pendiente"
// hasta que un administrador la apruebe y le asigne un rol (ver src/server/usuarios.ts).

export const ROLES = ['administrador', 'usuario'] as const;
export type Rol = (typeof ROLES)[number];
export const NOMBRE_ROL: Record<Rol, string> = { administrador: 'Administrador', usuario: 'Usuario' };
/** Qué puede hacer cada rol (se muestra en el panel al elegirlo). */
export const DETALLE_ROL: Record<Rol, string> = {
  administrador: 'Ve todos los módulos y administra usuarios (aprueba, desactiva, cambia roles y ve o restablece contraseñas).',
  usuario: 'Ve todos los módulos.',
};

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
}

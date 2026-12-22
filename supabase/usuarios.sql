-- =====================================================================
--  Comando Central · Usuarios (ingreso con usuario y contraseña)
-- =====================================================================
--  Ya no se usa Supabase Auth (el ingreso con correo se quitó).
--  - Cada persona se registra en la página («Regístrate») con su usuario, su nombre y la contraseña que elija.
--  - Queda "pendiente" hasta que un administrador la aprueba en /usuarios (panel de usuarios).
--  - Para entrar se compara con un hash scrypt (columna clave). La copia que consultan los administradores
--    (clave_visible) va cifrada con una llave que no está en la base (src/server/usuarios.ts); nunca en claro.
--  La aplicación crea esta tabla sola la primera vez. Si la tabla es de cuando se entraba con cédula, este archivo le
--  agrega lo que falta sin borrar nada (se puede ejecutar varias veces).
--
--  Primer administrador: regístrate en la página y luego, en el proyecto:
--     node --env-file=.env.local scripts/hacer-admin.ts <tu usuario>
-- =====================================================================

begin;
create table if not exists public.usuarios_acceso (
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
);
alter table public.usuarios_acceso add column if not exists usuario text;
alter table public.usuarios_acceso add column if not exists clave_visible text;
alter table public.usuarios_acceso add column if not exists clave_inicial boolean not null default false;
alter table public.usuarios_acceso alter column cedula drop not null;
create unique index if not exists usuarios_acceso_usuario on public.usuarios_acceso (lower(usuario));
alter table public.usuarios_acceso enable row level security;
revoke all on public.usuarios_acceso from anon, authenticated;

-- Fotos de perfil: cada persona pone la suya al tocar su nombre (src/server/perfil.ts).
create table if not exists public.usuarios_fotos (
  usuario_id uuid primary key references public.usuarios_acceso (id) on delete cascade,
  foto bytea not null,
  tipo text not null check (tipo in ('image/jpeg', 'image/png', 'image/webp')),
  actualizado_en timestamptz not null default now()
);
alter table public.usuarios_fotos enable row level security;
revoke all on public.usuarios_fotos from anon, authenticated;

-- Historial de cada usuario: ingresos, salidas y módulos que abre (src/server/actividad.ts). Se guardan 90 días.
create table if not exists public.usuarios_actividad (
  id bigserial primary key,
  usuario_id uuid not null references public.usuarios_acceso (id) on delete cascade,
  tipo text not null check (tipo in ('ingreso', 'salida', 'modulo')),
  detalle text not null default '',
  creado_en timestamptz not null default now()
);
create index if not exists usuarios_actividad_usuario on public.usuarios_actividad (usuario_id, creado_en desc);
alter table public.usuarios_actividad enable row level security;
revoke all on public.usuarios_actividad from anon, authenticated;
commit;


-- =====================================================================
--  Plantillas útiles (quita el "--" del principio para usarlas)
-- =====================================================================

-- Ver los usuarios con su estado y rol:
-- select usuario, nombre, rol, estado, ultimo_ingreso from public.usuarios_acceso order by creado_en;

-- Aprobar a alguien como administrador por SQL (lo mismo que scripts/hacer-admin.ts):
-- update public.usuarios_acceso set estado = 'activo', rol = 'administrador', aprobado_en = now() where lower(usuario) = lower('Maria.av10');

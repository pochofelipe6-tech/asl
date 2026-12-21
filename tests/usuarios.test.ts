import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import type pg from 'pg';
import { cifrarClave, claveTemporal, crearAcceso, crearCofre, verificarClave, type SesionUsuario } from '../src/server/usuarios.ts';
import { errorClave, errorNombre, errorUsuario, normalizarNombre, normalizarUsuario } from '../src/shared/usuarios.ts';

// Base de datos de mentira para public.usuarios_acceso: entiende solo las consultas de src/server/usuarios.ts.
interface Fila {
  id: string; usuario: string; nombre: string; clave: string; clave_visible: string | null; clave_inicial: boolean; rol: string; estado: string; debe_cambiar: boolean;
  intentos_fallidos: number; bloqueado_hasta: Date | null; ultimo_ingreso: Date | null; aprobado_por: string | null;
  aprobado_en: Date | null; creado_en: Date; actualizado_en: Date;
}
function baseFalsa() {
  const filas: Fila[] = [];
  let n = 0;
  const nuevoId = () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
  const panel = (f: Fila) => ({ id: f.id, usuario: f.usuario, nombre: f.nombre, rol: f.rol, estado: f.estado, debe_cambiar: f.debe_cambiar, clave_inicial: f.clave_inicial, con_clave: f.clave_visible !== null, creado_en: f.creado_en, ultimo_ingreso: f.ultimo_ingreso, aprobado_por: f.aprobado_por, aprobado_en: f.aprobado_en });
  const valor = (texto: string, params: unknown[]): unknown => {
    const t = texto.trim();
    if (/^\$\d+$/.test(t)) return params[Number(t.slice(1)) - 1];
    if (/^'.*'$/.test(t)) return t.slice(1, -1);
    if (t === 'now()') return new Date();
    const intervalo = /^now\(\) \+ interval '(\d+) minutes'$/.exec(t);
    if (intervalo) return new Date(Date.now() + Number(intervalo[1]) * 60_000);
    if (t === 'true' || t === 'false') return t === 'true';
    if (t === 'null') return null;
    return Number(t);
  };
  const consulta = async (sql: string, params: unknown[] = []) => {
    const s = sql.replace(/\s+/g, ' ').trim();
    if (/^(begin|commit|rollback)$/.test(s) || s.startsWith('select pg_advisory_xact_lock') || s.startsWith('create table') || s.startsWith('create unique index') || s.startsWith('alter table') || s.startsWith('revoke')) return { rows: [] };
    if (s.startsWith('select id, usuario, nombre, clave, rol, estado, debe_cambiar, clave_inicial, intentos_fallidos, bloqueado_hasta from public.usuarios_acceso where lower(usuario) = lower($1)')) {
      return { rows: filas.filter(f => f.usuario.toLowerCase() === String(params[0]).toLowerCase()) };
    }
    if (s.startsWith('select id, usuario, clave, estado, intentos_fallidos, bloqueado_hasta from public.usuarios_acceso where id = $1')) return { rows: filas.filter(f => f.id === params[0]) };
    if (s.startsWith('select clave_inicial from public.usuarios_acceso where id = $1')) return { rows: filas.filter(f => f.id === params[0]) };
    if (s.startsWith('select usuario, clave_visible from public.usuarios_acceso where id = $1')) return { rows: filas.filter(f => f.id === params[0]) };
    if (s.startsWith('select usuario, nombre, rol, estado from public.usuarios_acceso where id = $1')) return { rows: filas.filter(f => f.id === params[0]) };
    if (s.startsWith('insert into public.usuarios_acceso')) {
      if (filas.some(f => f.usuario.toLowerCase() === String(params[0]).toLowerCase())) return { rows: [] };
      const f: Fila = { id: nuevoId(), usuario: String(params[0]), nombre: String(params[1]), clave: String(params[2]), clave_visible: String(params[3]), clave_inicial: false, rol: 'usuario', estado: 'pendiente', debe_cambiar: false, intentos_fallidos: 0, bloqueado_hasta: null, ultimo_ingreso: null, aprobado_por: null, aprobado_en: null, creado_en: new Date(), actualizado_en: new Date() };
      filas.push(f);
      return { rows: [{ id: f.id }] };
    }
    if (s.startsWith('select id, usuario, nombre, rol, estado') && s.includes('order by')) return { rows: filas.map(panel) };
    if (s.startsWith('select id, usuario, nombre, rol, estado') && s.includes('where id = $1 for update')) return { rows: filas.filter(f => f.id === params[0]).map(panel) };
    if (s.startsWith("select count(*)::int as n from public.usuarios_acceso where rol = 'administrador' and estado = 'activo' and id <> $1")) {
      return { rows: [{ n: filas.filter(f => f.rol === 'administrador' && f.estado === 'activo' && f.id !== params[0]).length }] };
    }
    if (s.startsWith('select id from public.usuarios_acceso where lower(usuario) = lower($2) and id <> $1')) return { rows: filas.filter(f => f.id !== params[0] && f.usuario.toLowerCase() === String(params[1]).toLowerCase()) };
    // Todavía sin la tabla de fotos: el panel sigue funcionando.
    if (s.includes('public.usuarios_fotos')) throw Object.assign(new Error('relation "public.usuarios_fotos" does not exist'), { code: '42P01' });
    if (s.startsWith('delete from public.usuarios_acceso where id = $1')) { const i = filas.findIndex(f => f.id === params[0]); if (i >= 0) filas.splice(i, 1); return { rows: [] }; }
    const actualizar = /^update public\.usuarios_acceso set (.+?) where id = \$1( returning .*)?$/.exec(s);
    if (actualizar) {
      const f = filas.find(x => x.id === params[0]);
      if (!f) return { rows: [] };
      for (const asignacion of actualizar[1].split(/,\s*(?=\w+ = )/)) {
        const [columna, ...resto] = asignacion.split(' = ');
        (f as unknown as Record<string, unknown>)[columna.trim()] = valor(resto.join(' = '), params);
      }
      return { rows: actualizar[2] ? [panel(f)] : [] };
    }
    throw new Error('SQL inesperado: ' + s);
  };
  const pool = { query: consulta, connect: async () => ({ query: consulta, release() {} }) } as unknown as pg.Pool;
  return { pool, filas, nuevoId };
}

test('contraseñas cifradas con scrypt y reglas de usuario, nombre y contraseña', async () => {
  const hash = await cifrarClave('Camion2026');
  assert.match(hash, /^scrypt\$16384\$8\$1\$/);
  assert.ok(!hash.includes('Camion2026'), 'nunca en claro');
  assert.ok(await verificarClave('Camion2026', hash));
  assert.ok(!(await verificarClave('camion2026', hash)));
  assert.notEqual(await cifrarClave('Camion2026'), hash, 'cada una con su propia sal');
  assert.equal(normalizarUsuario(' Jesús.av13 '), 'Jesus.av13', 'sin tildes ni espacios');
  assert.equal(errorUsuario('Pedro.av41'), null);
  assert.match(errorUsuario('1234567')!, /empieza por una letra/);
  assert.match(errorUsuario('Pedro@av41')!, /solo lleva letras/);
  assert.match(errorUsuario('ab')!, /entre 3 y 40/);
  assert.equal(normalizarNombre('  Ana   María  Pérez '), 'Ana María Pérez');
  assert.equal(errorNombre('Ana María Pérez'), null);
  assert.match(errorNombre('Ana <script>')!, /letras/);
  assert.equal(errorClave('Camion2026', 'Pedro.av41'), null);
  assert.match(errorClave('corta1')!, /al menos 8/);
  assert.match(errorClave('sololetras')!, /letras y números/);
  assert.match(errorClave('xpedro.AV41x', 'Pedro.av41')!, /usuario/);
  const temporal = claveTemporal();
  assert.equal(temporal.length, 10);
  assert.equal(errorClave(temporal), null, 'la temporal cumple las reglas');
});

test('la copia de la contraseña va cifrada y solo se abre con su llave', () => {
  const cofre = crearCofre('secreto-uno');
  const guardada = cofre.cifrar('Camión 2026');
  assert.ok(!guardada.includes('Cami') && !Buffer.from(guardada.split('$')[3], 'base64').toString().includes('Cami'), 'nunca en claro');
  assert.notEqual(cofre.cifrar('Camión 2026'), guardada);
  assert.equal(cofre.descifrar(guardada), 'Camión 2026');
  assert.equal(crearCofre('secreto-dos').descifrar(guardada), null, 'con otra llave no se abre');
  assert.equal(cofre.descifrar(guardada.slice(0, -4) + 'AAA='), null, 'si la alteran no se abre');
  assert.equal(cofre.descifrar(null), null);
});

test('registro, aprobación, bloqueo por intentos, restablecer contraseña y panel', async () => {
  const { pool, filas, nuevoId } = baseFalsa();
  // Administrador ya aprobado.
  const idAdmin = nuevoId();
  filas.push({ id: idAdmin, usuario: 'Andres.admin', nombre: 'Andrés', clave: await cifrarClave('Admin2026x'), clave_visible: null, clave_inicial: false, rol: 'administrador', estado: 'activo', debe_cambiar: false, intentos_fallidos: 0, bloqueado_hasta: null, ultimo_ingreso: null, aprobado_por: null, aprobado_en: null, creado_en: new Date(), actualizado_en: new Date() });
  const abiertas: SesionUsuario[] = [];
  // En la prueba, la sesión viaja en una cabecera (en la aplicación va firmada en una cookie).
  const sesion = (req: express.Request) => { const v = req.get('x-sesion'); return v ? JSON.parse(v) as SesionUsuario : null; };
  const acceso = crearAcceso(pool, (_res, s) => { abiertas.push(s); }, sesion, crearCofre('prueba'));
  const app = express();
  app.use(express.json());
  app.post('/api/login', acceso.login);
  app.post('/api/registro', acceso.registro);
  app.post('/api/clave', acceso.cambiarClave);
  app.use('/api/usuarios', acceso.admin);
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  const base = `http://127.0.0.1:${(server.address() as { port: number }).port}/api`;
  const json = { 'Content-Type': 'application/json' };
  const enviar = (ruta: string, cuerpo: unknown, extra: Record<string, string> = {}) => fetch(`${base}${ruta}`, { method: 'POST', headers: { ...json, ...extra }, body: JSON.stringify(cuerpo) });
  const comoAdmin = { 'x-sesion': JSON.stringify({ sub: idAdmin, usuario: 'Andres.admin', nombre: 'Andrés', rol: 'administrador' }) };
  try {
    // Registro: queda pendiente; el mismo usuario no se registra dos veces (ni en minúsculas).
    assert.equal((await enviar('/registro', { usuario: ' Ana.av10 ', nombre: 'Ana Pérez', password: 'corta' })).status, 400);
    assert.equal((await enviar('/registro', { usuario: ' Ana.av10 ', nombre: 'Ana Pérez', password: 'Camion2026' })).status, 201);
    assert.equal((await enviar('/registro', { usuario: 'ana.AV10', nombre: 'Otra', password: 'Camion2026' })).status, 409);
    const ana = filas.find(f => f.usuario === 'Ana.av10')!;
    assert.equal(ana.estado, 'pendiente');
    assert.ok(!JSON.stringify(ana).includes('Camion2026'), 'en la base no queda en claro');

    // Ingreso: clave mala → genérico; buena pero pendiente → se le avisa.
    const malo = await enviar('/login', { usuario: 'ana.AV10', password: 'Otra2026xx' });
    assert.deepEqual([malo.status, (await malo.json()).error], [401, 'Usuario o contraseña incorrectos.']);
    assert.equal((await enviar('/login', { usuario: 'Nadie.av10', password: 'Camion2026' })).status, 401, 'usuario que no existe: mismo mensaje');
    const pendiente = await enviar('/login', { usuario: 'ana.AV10', password: 'Camion2026' });
    assert.equal(pendiente.status, 403);
    assert.match((await pendiente.json()).error, /pendiente/);

    // Panel: solo administradores.
    assert.equal((await fetch(`${base}/usuarios`)).status, 401);
    assert.equal((await fetch(`${base}/usuarios`, { headers: { 'x-sesion': JSON.stringify({ sub: ana.id, usuario: 'ana.AV10', nombre: 'Ana', rol: 'administrador' }) } })).status, 403, 'el rol se confirma en la base, no en la cookie');
    const lista = await (await fetch(`${base}/usuarios`, { headers: comoAdmin })).json();
    assert.deepEqual(lista.usuarios.map((u: { usuario: string }) => u.usuario).sort(), ['Ana.av10', 'Andres.admin']);
    assert.ok(lista.usuarios.every((u: Record<string, unknown>) => !('clave' in u) && !('clave_visible' in u)), 'la lista no lleva contraseñas');

    // La contraseña se consulta una por una y solo la ve un administrador.
    const ver = (id: string, extra = comoAdmin) => fetch(`${base}/usuarios/${id}/clave`, { headers: extra });
    assert.deepEqual(await (await ver(ana.id)).json(), { clave: 'Camion2026' });
    assert.equal((await ver(ana.id, { 'x-sesion': JSON.stringify({ sub: ana.id, usuario: 'Ana.av10', nombre: 'Ana', rol: 'administrador' }) })).status, 403);
    assert.equal((await fetch(`${base}/usuarios/${ana.id}/clave`)).status, 401);
    assert.equal((await ver(idAdmin)).status, 409, 'la de antes del cambio no quedó guardada');

    // Aprobar con rol y entrar.
    assert.equal((await enviar(`/usuarios/${ana.id}`, { accion: 'aprobar' }, comoAdmin)).status, 400, 'hay que elegir rol');
    const aprobada = await (await enviar(`/usuarios/${ana.id}`, { accion: 'aprobar', rol: 'usuario' }, comoAdmin)).json();
    assert.deepEqual([aprobada.usuario.estado, aprobada.usuario.rol, aprobada.usuario.aprobado_por], ['activo', 'usuario', 'Andrés (Andres.admin)']);
    assert.equal((await enviar('/login', { usuario: 'ana.AV10', password: 'Camion2026' })).status, 200);
    assert.deepEqual(abiertas.at(-1), { sub: ana.id, usuario: 'Ana.av10', nombre: 'Ana Pérez', rol: 'usuario' });

    // Con la contraseña asignada entra normal y se le avisa; la cambia ella misma, con la actual, aunque no sea administradora.
    const comoAna = { 'x-sesion': JSON.stringify({ sub: ana.id, usuario: 'Ana.av10', nombre: 'Ana Pérez', rol: 'usuario' }) };
    Object.assign(ana, { clave: await cifrarClave('asignada'), clave_inicial: true });
    assert.deepEqual(await (await enviar('/login', { usuario: 'Ana.av10', password: 'asignada' })).json(), { nombre: 'Ana Pérez', claveInicial: true });
    assert.equal((await enviar('/clave', { actual: 'asignada', nueva: 'Propia2026' })).status, 401, 'sin sesión no');
    assert.equal((await enviar('/clave', { actual: 'asignada', nueva: 'Propia2026' }, { ...comoAna, 'sec-fetch-site': 'cross-site' })).status, 403);
    const otra = await enviar('/clave', { actual: 'noes', nueva: 'Propia2026' }, comoAna);
    assert.deepEqual([otra.status, (await otra.json()).code, ana.intentos_fallidos], [400, 'ACTUAL', 1]);
    assert.equal((await enviar('/clave', { actual: 'asignada', nueva: 'corta' }, comoAna)).status, 400);
    assert.equal((await enviar('/clave', { actual: 'asignada', nueva: 'Propia2026' }, comoAna)).status, 200);
    assert.deepEqual([ana.clave_inicial, ana.intentos_fallidos], [false, 0]);
    assert.deepEqual(await (await ver(ana.id)).json(), { clave: 'Propia2026' }, 'el administrador ve la nueva');
    assert.deepEqual(await (await enviar('/login', { usuario: 'Ana.av10', password: 'Propia2026' })).json(), { nombre: 'Ana Pérez', claveInicial: false });
    assert.equal((await enviar('/clave', { actual: 'Propia2026', nueva: 'Camion2026' }, comoAna)).status, 200);

    // 5 intentos fallidos bloquean el usuario, aunque después llegue la contraseña correcta.
    for (let i = 0; i < 5; i++) assert.equal((await enviar('/login', { usuario: 'ana.AV10', password: 'Mala12345' })).status, 401);
    const bloqueada = await enviar('/login', { usuario: 'ana.AV10', password: 'Camion2026' });
    assert.equal(bloqueada.status, 429);
    assert.match((await bloqueada.json()).error, /Espera \d+ minutos/);

    // Restablecer: contraseña temporal (desbloquea); se entra con ella y adentro se pide cambiarla.
    const { temporal } = await (await enviar(`/usuarios/${ana.id}`, { accion: 'restablecer' }, comoAdmin)).json();
    assert.deepEqual(await (await ver(ana.id)).json(), { clave: temporal });
    for (let i = 0; i < 2; i++) assert.deepEqual(await (await enviar('/login', { usuario: 'ana.AV10', password: temporal })).json(), { nombre: 'Ana Pérez', claveInicial: true }, 'entra, y adentro se le pide mientras no la cambie');
    assert.equal((await enviar('/clave', { actual: temporal, nueva: 'Nueva2026x' }, comoAna)).status, 200);
    assert.equal((await enviar('/login', { usuario: 'ana.AV10', password: temporal })).status, 401, 'la temporal ya no sirve');
    assert.deepEqual(await (await enviar('/login', { usuario: 'ana.AV10', password: 'Nueva2026x' })).json(), { nombre: 'Ana Pérez', claveInicial: false }, 'ya la cambió: no se le pide más');

    // Un administrador entra igual con la asignada, pero no ve las contraseñas de los demás hasta que cambie la suya.
    Object.assign(ana, { clave: await cifrarClave('asignada'), clave_inicial: true });
    assert.equal((await enviar(`/usuarios/${ana.id}`, { accion: 'rol', rol: 'administrador' }, comoAdmin)).status, 200);
    assert.deepEqual(await (await enviar('/login', { usuario: 'ana.av10', password: 'asignada' })).json(), { nombre: 'Ana Pérez', claveInicial: true });
    const sinCambiar = await ver(ana.id, comoAna);
    assert.deepEqual([sinCambiar.status, (await sinCambiar.json()).error], [409, 'Para ver contraseñas, primero cambia la tuya: toca tu nombre.']);
    assert.equal((await enviar('/clave', { actual: 'asignada', nueva: 'Nueva2026x' }, comoAna)).status, 200);
    assert.deepEqual(await (await ver(ana.id, comoAna)).json(), { clave: 'Nueva2026x' });
    assert.deepEqual([ana.clave_inicial, ana.debe_cambiar], [false, false]);
    assert.equal((await enviar(`/usuarios/${ana.id}`, { accion: 'rol', rol: 'usuario' }, comoAdmin)).status, 200);

    // Solo el administrador principal cambia cuentas: otro administrador consulta la lista y las contraseñas, nada más.
    const idOtro = nuevoId();
    filas.push({ ...filas.find(f => f.id === idAdmin)!, id: idOtro, usuario: 'Otro.reg', nombre: 'Otro' });
    const comoOtro = { 'x-sesion': JSON.stringify({ sub: idOtro, usuario: 'Andres.admin', nombre: 'Otro', rol: 'administrador' }) }; // el usuario sale de la base, no de la cookie
    const deOtro = await (await fetch(`${base}/usuarios`, { headers: comoOtro })).json();
    assert.deepEqual([deOtro.puedeCambiar, deOtro.usuarios.length], [false, 3]);
    assert.equal((await (await fetch(`${base}/usuarios`, { headers: comoAdmin })).json()).puedeCambiar, true);
    for (const accion of ['aprobar', 'rechazar', 'rol', 'restablecer', 'editar', 'desactivar', 'activar', 'eliminar']) {
      for (const id of [ana.id, idAdmin]) assert.equal((await enviar(`/usuarios/${id}`, { accion, rol: 'usuario' }, comoOtro)).status, 403, accion);
    }
    assert.equal(ana.estado, 'activo');
    assert.equal((await ver(ana.id, comoOtro)).status, 200);
    assert.equal((await ver(idAdmin, comoOtro)).status, 403, 'la del principal es privada');
    filas.splice(filas.findIndex(f => f.id === idOtro), 1);

    // Desactivar: ya no entra y su sesión deja de valer.
    assert.equal((await enviar(`/usuarios/${idAdmin}`, { accion: 'desactivar' }, comoAdmin)).status, 409, 'no a sí mismo');
    assert.equal((await enviar(`/usuarios/${idAdmin}`, { accion: 'rol', rol: 'usuario' }, comoAdmin)).status, 409, 'no se quita su propio rol');
    assert.equal((await enviar(`/usuarios/${ana.id}`, { accion: 'desactivar' }, comoAdmin)).status, 200);
    assert.equal(await acceso.vigente(ana.id), null, 'la sesión de Ana deja de valer');
    const inactiva = await enviar('/login', { usuario: 'ana.AV10', password: 'Nueva2026x' });
    assert.deepEqual([inactiva.status, (await inactiva.json()).error], [403, 'Tu usuario está desactivado. Contacta con el administrador.']);

    // Editar (el lápiz): nombre, usuario, rol y estado de una vez, con las mismas reglas del registro.
    const datosAna = { accion: 'editar', nombre: ' Ana  María Pérez ', usuario: 'Ana.av12', rol: 'usuario', estado: 'activo' };
    const editar = async (id: string, cambio: object = {}) => { const r = await enviar(`/usuarios/${id}`, { ...datosAna, ...cambio }, comoAdmin); return [r.status, await r.json()] as const; };
    assert.equal((await editar(ana.id, { nombre: 'x' }))[0], 400);
    assert.equal((await editar(ana.id, { usuario: '1a' }))[0], 400);
    assert.equal((await editar(ana.id, { rol: 'jefe' }))[0], 400);
    assert.equal((await editar(ana.id, { estado: 'pendiente' }))[0], 400);
    assert.deepEqual([(await editar(ana.id, { usuario: 'andres.ADMIN' }))[0], ana.usuario], [409, 'Ana.av10'], 'el usuario de otra persona no');
    assert.equal((await editar(idAdmin))[0], 409, 'los propios se cambian en el perfil');
    assert.equal((await editar(ana.id))[0], 200);
    assert.deepEqual([ana.nombre, ana.usuario, ana.rol, ana.estado], ['Ana María Pérez', 'Ana.av12', 'usuario', 'activo']);
    assert.equal((await enviar('/login', { usuario: 'ana.av12', password: 'Nueva2026x' })).status, 200, 'activa otra vez, entra con el usuario nuevo');

    // Eliminar: cualquier cuenta menos la propia.
    assert.equal((await enviar(`/usuarios/${idAdmin}`, { accion: 'eliminar' }, comoAdmin)).status, 409, 'no a sí mismo');
    assert.equal((await enviar(`/usuarios/${ana.id}`, { accion: 'eliminar' }, comoAdmin)).status, 200);
    assert.equal(await acceso.vigente(ana.id), null, 'su sesión deja de valer');
    assert.equal((await enviar('/login', { usuario: 'ana.av12', password: 'Nueva2026x' })).status, 401);

    // Un registro rechazado se puede borrar (libera el usuario).
    await enviar('/registro', { usuario: 'Error.av10', nombre: 'Error Tipeo', password: 'Camion2026' });
    const id2 = filas.find(f => f.usuario === 'Error.av10')!.id;
    assert.equal((await enviar(`/usuarios/${id2}`, { accion: 'rechazar' }, comoAdmin)).status, 200);
    assert.equal((await enviar(`/usuarios/${id2}`, { accion: 'eliminar' }, comoAdmin)).status, 200);
    assert.ok(!filas.some(f => f.usuario === 'Error.av10'));
  } finally { server.close(); }
});

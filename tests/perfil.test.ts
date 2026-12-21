import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import type pg from 'pg';
import { crearPerfil } from '../src/server/perfil.ts';
import type { SesionUsuario } from '../src/server/usuarios.ts';
import { FOTO_MAX, tipoFoto, type Rol } from '../src/shared/usuarios.ts';

const JPG = Buffer.concat([Buffer.from([0xff, 0xd8, 0xff, 0xe0]), Buffer.alloc(200, 7)]);
const foto = (b: Buffer, tipo = 'image/jpeg') => ({ foto: `data:${tipo};base64,${b.toString('base64')}` });

test('la foto se reconoce por sus bytes, no por su nombre', () => {
  assert.equal(tipoFoto(JPG), 'image/jpeg');
  assert.equal(tipoFoto(Buffer.from('89504e470d0a1a0a00', 'hex')), 'image/png');
  assert.equal(tipoFoto(Buffer.from('RIFF1234WEBPVP8 ')), 'image/webp');
  assert.equal(tipoFoto(Buffer.from('<svg onload="alert(1)">')), null);
  assert.equal(tipoFoto(Buffer.alloc(0)), null);
});

test('mi perfil: ver, cambiar el nombre y la foto; cada quien solo lo suyo', async () => {
  const id = (n: number) => `00000000-0000-4000-8000-00000000000${n}`;
  const cuentas = new Map<string, { usuario: string; nombre: string; rol: Rol }>([
    [id(1), { usuario: 'Andres.admin', nombre: 'Andrés', rol: 'administrador' }], [id(2), { usuario: 'Ana.av10', nombre: 'Ana', rol: 'usuario' }], [id(3), { usuario: 'Leo.av10', nombre: 'Leo', rol: 'usuario' }],
  ]);
  const fotos = new Map<string, { foto: Buffer; tipo: string; version: string }>();
  let sinTabla = false, version = 0;
  const pool = { query: async (sql: string, p: unknown[] = []) => {
    const s = sql.replace(/\s+/g, ' ').trim(), yo = String(p[0]);
    if (s.includes('public.usuarios_fotos')) {
      if (sinTabla) throw Object.assign(new Error('relation "public.usuarios_fotos" does not exist'), { code: '42P01' });
      if (s.startsWith('insert')) { fotos.set(yo, { foto: p[1] as Buffer, tipo: String(p[2]), version: String(++version) }); return { rows: [{ version: String(version) }] }; }
      if (s.startsWith('delete')) { fotos.delete(yo); return { rows: [] }; }
      return { rows: fotos.has(yo) ? [fotos.get(yo)] : [] };
    }
    if (s.startsWith('select id, usuario, nombre, rol, creado_en')) return { rows: [{ id: yo, ...cuentas.get(yo), creado_en: 'x', ultimo_ingreso: null }] };
    if (s.startsWith('update public.usuarios_acceso set nombre = $2')) { const c = cuentas.get(yo)!; c.nombre = String(p[1]); return { rows: [c] }; }
    throw new Error('SQL inesperado: ' + s);
  } } as unknown as pg.Pool;
  const abiertas: SesionUsuario[] = [], olvidadas: string[] = [];
  const perfil = crearPerfil(pool, (_r, s) => { abiertas.push(s); }, req => { const v = req.get('x-yo'); return v ? { sub: v, usuario: '', nombre: '', rol: 'administrador' } : null; },
    { vigente: async quien => cuentas.get(quien) ?? null, olvidar: quien => { olvidadas.push(quien); } });
  const app = express();
  app.use(express.json({ limit: '600kb' }));
  app.use('/api/perfil', perfil.rutas);
  const server = app.listen(0);
  await new Promise<void>(r => server.once('listening', r));
  const base = `http://127.0.0.1:${(server.address() as { port: number }).port}/api/perfil`;
  const ver = (ruta: string, yo?: string) => fetch(base + ruta, { headers: yo ? { 'x-yo': yo } : {} });
  const enviar = (ruta: string, cuerpo: unknown, yo?: string, extra: Record<string, string> = {}) => fetch(base + ruta, { method: 'POST', headers: { 'Content-Type': 'application/json', ...(yo ? { 'x-yo': yo } : {}), ...extra }, body: JSON.stringify(cuerpo) });
  try {
    assert.equal((await ver('')).status, 401);
    assert.equal((await ver('', id(9))).status, 401, 'cuenta eliminada o inactiva');
    assert.deepEqual(await (await ver('', id(2))).json(), { id: id(2), usuario: 'Ana.av10', nombre: 'Ana', rol: 'usuario', creado_en: 'x', ultimo_ingreso: null, foto: null });

    // Nombre: solo el suyo; el usuario y el rol no se tocan aunque los mande. La sesión se renueva.
    assert.equal((await enviar('', { nombre: '<b>' }, id(2))).status, 400);
    assert.equal((await enviar('', { nombre: 'Ana Pérez' }, id(2), { 'sec-fetch-site': 'cross-site' })).status, 403);
    assert.deepEqual(await (await enviar('', { nombre: ' Ana  Pérez ', usuario: 'Andres.admin', rol: 'administrador', id: id(1) }, id(2))).json(), { nombre: 'Ana Pérez' });
    assert.deepEqual(cuentas.get(id(2)), { usuario: 'Ana.av10', nombre: 'Ana Pérez', rol: 'usuario' });
    assert.deepEqual([abiertas, olvidadas], [[{ sub: id(2), usuario: 'Ana.av10', nombre: 'Ana Pérez', rol: 'usuario' }], [id(2)]]);

    // Foto: se confirma que sea imagen y que no pese de más.
    assert.equal((await enviar('/foto', foto(Buffer.from('<svg onload="alert(1)">')), id(2))).status, 400);
    assert.equal((await enviar('/foto', { foto: 'https://otro.sitio/x.jpg' }, id(2))).status, 400);
    assert.equal((await enviar('/foto', foto(Buffer.concat([JPG, Buffer.alloc(FOTO_MAX)])), id(2))).status, 413);
    assert.deepEqual(await (await enviar('/foto', foto(JPG, 'image/png'), id(2))).json(), { foto: '1' });
    const puesta = await ver(`/foto/${id(2)}?v=1`, id(2));
    assert.deepEqual([puesta.status, puesta.headers.get('content-type'), puesta.headers.get('x-content-type-options')], [200, 'image/jpeg', 'nosniff']);
    assert.ok(Buffer.from(await puesta.arrayBuffer()).equals(JPG));
    assert.equal((await ver(`/foto/${id(2)}`, id(1))).status, 200, 'los administradores la ven en el panel');
    assert.equal((await ver(`/foto/${id(2)}`, id(3))).status, 403, 'otro usuario no; el rol sale de la base');
    assert.equal((await ver(`/foto/${id(2)}`)).status, 401);
    assert.equal((await ver(`/foto/${id(3)}`, id(3))).status, 404);
    assert.deepEqual(await (await enviar('/foto', { foto: null }, id(2))).json(), { foto: null });
    assert.equal(await perfil.versionFoto(id(2)), null);

    // Sin la tabla de fotos, lo demás sigue funcionando.
    sinTabla = true;
    assert.equal((await ver('', id(2))).status, 200);
    const nada = await enviar('/foto', foto(JPG), id(2));
    assert.deepEqual([nada.status, (await nada.json()).error], [503, 'Las fotos de perfil todavía no están disponibles. Avísale al administrador.']);
    assert.equal((await ver(`/foto/${id(2)}`, id(2))).status, 404);
  } finally { server.close(); }
});

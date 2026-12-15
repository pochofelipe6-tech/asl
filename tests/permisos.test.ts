import assert from 'node:assert/strict';
import test from 'node:test';
import type { Request, Response } from 'express';
import { SOLO_ADMINISTRADOR, soloAdministradoresEscriben } from '../src/server/permisos.ts';

// Una petición con su método y lo que respondió el middleware (o si dejó pasar).
async function probar(metodo: string, rol: string | null) {
  let estado = 0, cuerpo: unknown = null, paso = false, consultas = 0;
  const res = { status(s: number) { estado = s; return this; }, json(c: unknown) { cuerpo = c; return this; } } as unknown as Response;
  const mw = soloAdministradoresEscriben(async () => { consultas++; return rol === null ? null : { rol }; });
  await mw({ method: metodo } as Request, res, () => { paso = true; });
  return { estado, cuerpo, paso, consultas };
}

test('ver y consultar: cualquiera pasa sin mirar el rol', async () => {
  for (const m of ['GET', 'HEAD', 'OPTIONS']) {
    const r = await probar(m, 'usuario');
    assert.equal(r.paso, true, m);
    assert.equal(r.consultas, 0, `${m} no consulta la sesión`);
  }
});

test('cargar o cambiar datos: solo un administrador', async () => {
  for (const m of ['POST', 'PUT', 'PATCH', 'DELETE']) {
    assert.equal((await probar(m, 'administrador')).paso, true, `${m} administrador`);
    const u = await probar(m, 'usuario');
    assert.equal(u.paso, false, `${m} usuario`);
    assert.equal(u.estado, 403);
    assert.deepEqual(u.cuerpo, { error: SOLO_ADMINISTRADOR });
    const sin = await probar(m, null);
    assert.equal(sin.paso, false, `${m} sin sesión`);
    assert.equal(sin.estado, 401);
  }
});

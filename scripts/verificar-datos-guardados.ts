// Comprueba que lo que la app tiene guardado (lo juntado de todas las cargas, que es lo que ven las páginas) es lo mismo
// que traen los dos Excel: el inventario y las plantas del reporte «Inventario Regional Norte» (3.1) y los tránsitos,
// las tablas de la hoja Tránsitos y la copia de TD Unidades del «Datos ZEXI» (1.1). Solo lee: no cambia nada.
// Uso: node --env-file=.env.local scripts/verificar-datos-guardados.ts "D:/3.1. ….xlsx" "D:/1.1. ….xlsx"
import pg from 'pg';
import { readFileSync } from 'node:fs';
import { gunzipSync } from 'node:zlib';
import { leerExcelInventario } from '../src/shared/inventario-excel.ts';
import { filasInventario } from '../src/shared/inventario.ts';
import type { ColumnasInventario } from '../src/shared/inventario.ts';
import { filasTransitos } from '../src/shared/transitos.ts';
import type { ColumnasTransitos } from '../src/shared/transitos.ts';
import { tablasTransitos } from '../src/shared/transitos-tablas.ts';
import type { ColumnasTablasTransitos } from '../src/shared/transitos-tablas.ts';
import { isoDeDia } from '../src/shared/t1.ts';

const [reporte = 'D:/3.1. Inventario Regional Norte H2 2026.xlsx', zexi = 'D:/1.1. Datos ZEXI H2 2026.xlsx'] = process.argv.slice(2);
const pool = new pg.Pool({ connectionString: process.env.SUPABASE_DB_URL, connectionTimeoutMillis: 60000, max: 2 });
async function guardado<T>(tipo: string): Promise<T | null> {
  const { rows } = await pool.query("select encode(datos, 'base64') as d from public.t1_consolidado where tipo = $1", [tipo]);
  return rows[0] ? JSON.parse(gunzipSync(Buffer.from(String(rows[0].d).replace(/\s/g, ''), 'base64')).toString('utf8')) as T : null;
}
const [r, z] = await Promise.all([reporte, zexi].map(ruta => leerExcelInventario(new Blob([readFileSync(ruta)]))));
const cerca = (a: number, b: number) => Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(a));
let problemas = 0;
const informe = (titulo: string, errores: string[], detalle: string) => { problemas += errores.length; console.log(`${errores.length ? '✗' : '✓'} ${titulo}: ${detalle}${errores.length ? `\n    ${errores.slice(0, 8).join('\n    ')}` : ''}`); };

// Inventario y plantas: día por día, filas y sumas de las cifras.
for (const [tipo, excel] of [['inventario', r.columnas], ['plantas', r.plantas?.columnas]] as const) {
  const c = await guardado<ColumnasInventario>(tipo);
  if (!c || !excel) { informe(tipo, ['no hay datos guardados o el Excel no los trae'], ''); continue; }
  const resumen = (cols: ColumnasInventario) => {
    const m = new Map<number, number[]>();
    for (const f of filasInventario(cols)) { const x = m.get(f.fecha) ?? [0, 0, 0, 0, 0, 0, 0]; [1, f.piso, f.calidad, f.bloqueado, f.frc, f.transitos, f.unidades].forEach((v, i) => { x[i] += v; }); m.set(f.fecha, x); }
    return m;
  };
  const a = resumen(c), b = resumen(excel), errores: string[] = [];
  for (const [d, x] of b) { const y = a.get(d); if (!y || !x.every((v, i) => cerca(v, y[i]))) errores.push(`${isoDeDia(d)}: Excel ${x[0]} filas, guardado ${y?.[0] ?? 0}`); }
  const deMas = [...a.keys()].filter(d => !b.has(d));
  informe(tipo, errores, `${b.size} días del Excel iguales en lo guardado (filas, PT Piso, Calidad, Bloqueado, FRC, Tránsitos, unidades)${deMas.length ? `; lo guardado tiene además ${deMas.length} días de cargas anteriores (${isoDeDia(Math.min(...deMas))} a ${isoDeDia(Math.max(...deMas))})` : ''}`);
  if (tipo === 'inventario') {
    // Lo del último día que trae el reporte de otros archivos: segunda tabla de Ocupación, fechas de inventario, tránsitos por llave.
    const hoy = r.hasta!;
    const fg = filasInventario(c).filter(f => f.fecha === hoy), fe = filasInventario(excel).filter(f => f.fecha === hoy);
    const clave = (f: (typeof fg)[number]) => JSON.stringify([f.cd, f.hojaPiso, f.inventarioFiscal, f.preventaRegional, f.transitosLlave]);
    const ce = new Set(fe.map(clave)), cg = new Set(fg.map(clave));
    const faltan = [...ce].filter(x => !cg.has(x));
    informe(`inventario · lo que el reporte trae a mano o de otros archivos (${isoDeDia(hoy)})`, faltan.map(x => `falta ${x.slice(0, 120)}`), `${fg.filter(f => f.hojaPiso).length} filas con la segunda tabla de Ocupación, ${fg.filter(f => f.transitosLlave !== null).length} con tránsitos por llave`);
  }
}

// Tránsitos (ZLTIC): por día, filas y Hl.
{
  const c = await guardado<ColumnasTransitos>('transitos');
  const errores: string[] = [];
  const porDia = (fs: ReturnType<typeof filasTransitos>) => { const m = new Map<number, [number, number]>(); for (const f of fs) { const x = m.get(f.fecha) ?? [0, 0]; x[0]++; x[1] += f.hl; m.set(f.fecha, x); } return m; };
  const a = c ? porDia(filasTransitos(c)) : new Map(), b = porDia(z.transitos ? filasTransitos(z.transitos.columnas) : []);
  for (const [d, x] of b) { const y = a.get(d); if (!y || y[0] !== x[0] || !cerca(x[1], y[1])) errores.push(`${isoDeDia(d)}: Excel ${x[0]} filas, guardado ${y?.[0] ?? 0}`); }
  informe('tránsitos (ZLTIC)', errores, `${b.size} días, ${[...b.values()].reduce((s, x) => s + x[0], 0)} filas en el Excel`);
}

// Tablas de la hoja Tránsitos (y la copia de TD Unidades): por tabla, filas y suma de sus cifras.
{
  const c = await guardado<ColumnasTablasTransitos>('transitos_tablas');
  const resumen = (cols: ColumnasTablasTransitos | null | undefined) => new Map((cols ? tablasTransitos(cols) : []).map(t => [t.nombre, [t.filas.length, t.filas.reduce((s, f) => s + f.valores.reduce<number>((u, v) => u + (typeof v === 'number' ? v : 0), 0), 0)]]));
  const a = resumen(c), b = resumen(z.tablas?.columnas), errores: string[] = [];
  for (const [n, x] of b) { const y = a.get(n); if (!y || y[0] !== x[0] || !cerca(x[1], y[1])) errores.push(`${n}: Excel ${x[0]} filas, guardado ${y?.[0] ?? 0}`); }
  informe('tablas de la hoja Tránsitos y copia de TD Unidades', errores, `${b.size} tablas: ${[...b].map(([n, x]) => `${n} (${x[0]})`).join(', ')}`);
}
await pool.end();
console.log(problemas ? `\n${problemas} diferencias.` : '\nTodo lo guardado es igual a los dos Excel.');

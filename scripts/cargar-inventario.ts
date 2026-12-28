// Carga del Excel de inventario desde el computador (para historiales grandes): el mismo lector y el mismo formato que
// la página Carga de datos. Sirve el Excel «Datos ZEXI» (inventario con unidades + tránsitos) o el reporte «Inventario
// Regional Norte». Guarda una carga por mes y tipo (como la página), solo de los días que aún no tienen datos; con
// --todo guarda todos los días del archivo (los que ya estaban se reemplazan, nunca se duplican). Si algo falla no se
// guarda nada. Del reporte también guarda el inventario de las plantas (hoja Plantas). Uso:
//   node --env-file=.env.local scripts/cargar-inventario.ts "1.1. Datos ZEXI H2 2026.xlsx" [--todo] [--solo=tipo] [--desde=aaaa-mm-dd] [--hasta=aaaa-mm-dd]
// --solo deja un tipo (inventario, plantas, transitos, transitos_tablas); --desde y --hasta, solo los días entre esas fechas
// (por ejemplo, para dejar fuera el día de hoy, que se sube a mano).
import pg from 'pg';
import { readFileSync } from 'node:fs';
import { basename } from 'node:path';
import { gunzipSync, gzipSync } from 'node:zlib';
import { isoDeDia, MESES } from '../src/shared/t1.ts';
import { inventarioDeDias, validarColumnasInventario } from '../src/shared/inventario.ts';
import type { ColumnasInventario } from '../src/shared/inventario.ts';
import { transitosDeDias, validarColumnasTransitos } from '../src/shared/transitos.ts';
import type { ColumnasTransitos } from '../src/shared/transitos.ts';
import { tablasDeDias, validarColumnasTablas } from '../src/shared/transitos-tablas.ts';
import type { ColumnasTablasTransitos } from '../src/shared/transitos-tablas.ts';
import { leerExcelInventario } from '../src/shared/inventario-excel.ts';

const argumentos = process.argv.slice(2);
const todo = argumentos.includes('--todo');
const solo = argumentos.find(a => a.startsWith('--solo='))?.slice(7);
const desde = argumentos.find(a => a.startsWith('--desde='))?.slice(8);
const hasta = argumentos.find(a => a.startsWith('--hasta='))?.slice(8);
const ruta = argumentos.find(a => !a.startsWith('--'));
if (!ruta) throw new Error('Indica el Excel, por ejemplo "1.1. Datos ZEXI H2 2026.xlsx".');
if (!process.env.SUPABASE_DB_URL) throw new Error('Falta SUPABASE_DB_URL.');
const archivo = basename(ruta);
const nombreMes = (mes: string) => `${MESES[Number(mes.slice(5, 7)) - 1].replace(/^./, c => c.toUpperCase())} ${mes.slice(0, 4)}`;

console.log(`Leyendo ${archivo}…`);
const inicio = Date.now();
const lectura = await leerExcelInventario(new Blob([readFileSync(ruta)]));
const problema = validarColumnasInventario(lectura.columnas) ?? (lectura.transitos ? validarColumnasTransitos(lectura.transitos.columnas) : null) ?? (lectura.tablas ? validarColumnasTablas(lectura.tablas.columnas) : null);
if (problema) throw new Error(`${archivo}: ${problema}`);
console.log(`  ${((Date.now() - inicio) / 1000).toFixed(1)} s · inventario: ${lectura.filas} registros del ${isoDeDia(lectura.desde!)} al ${isoDeDia(lectura.hasta!)}`
  + (lectura.transitos ? ` · tránsitos: ${lectura.transitos.filas} registros del ${isoDeDia(lectura.transitos.desde!)} al ${isoDeDia(lectura.transitos.hasta!)}` : ' · sin tránsitos')
  + (lectura.tablas ? ` · tablas de la hoja Tránsitos: ${lectura.tablas.tablas.map(t => `${t.nombre} (${t.filas})`).join(', ')}` : ''));

const pool = new pg.Pool({ connectionString: process.env.SUPABASE_DB_URL, connectionTimeoutMillis: 60000, max: 4 });
/** Días que ya tienen datos de un tipo (leyendo sus cargas guardadas). */
async function diasGuardados(tipo: string): Promise<Set<number>> {
  const { rows } = await pool.query("select encode(datos, 'base64') as d from public.t1_cargas where tipo = $1", [tipo]);
  const dias = new Set<number>();
  for (const r of rows) for (const d of (JSON.parse(gunzipSync(Buffer.from(String(r.d).replace(/\s/g, ''), 'base64')).toString('utf8')) as { fecha: number[] }).fecha) dias.add(d);
  return dias;
}
interface Parte { tipo: 'inventario' | 'plantas' | 'transitos' | 'transitos_tablas'; nombre: string; columnas: ColumnasInventario | ColumnasTransitos | ColumnasTablasTransitos; dias: number[] }
function partes(tipo: Parte['tipo'], fechas: readonly number[], ya: ReadonlySet<number>, deDias: (s: Set<number>) => Parte['columnas']): Parte[] {
  const porMes = new Map<string, number[]>();
  for (const d of [...new Set(fechas)].sort((a, b) => a - b)) {
    // Las tablas sin fecha (día 0) se guardan siempre: el archivo trae su versión más reciente.
    if (!todo && ya.has(d) && d !== 0) continue;
    if (desde && d && isoDeDia(d) < desde) continue;
    if (hasta && d && isoDeDia(d) > hasta) continue;
    const mes = d ? isoDeDia(d).slice(0, 7) : 'sin fecha';
    porMes.set(mes, [...(porMes.get(mes) ?? []), d]);
  }
  const prefijo = tipo === 'transitos' ? 'Tránsitos ' : tipo === 'transitos_tablas' ? 'Tablas de Tránsitos ' : tipo === 'plantas' ? 'Plantas ' : '';
  return [...porMes].map(([mes, dias]) => ({ tipo, nombre: `${archivo} · ${prefijo}${mes === 'sin fecha' ? 'sin fecha' : nombreMes(mes)}`, columnas: deDias(new Set(dias)), dias }));
}

try {
  await pool.query(readFileSync('supabase/t1_schema.sql', 'utf8'));
  const [yaInv, yaTr, yaTb, yaPl] = await Promise.all([diasGuardados('inventario'), diasGuardados('transitos'), diasGuardados('transitos_tablas'), diasGuardados('plantas')]);
  const lista = [
    ...partes('inventario', lectura.columnas.fecha, yaInv, s => inventarioDeDias(lectura.columnas, s)),
    ...(lectura.plantas ? partes('plantas', lectura.plantas.columnas.fecha, yaPl, s => inventarioDeDias(lectura.plantas!.columnas, s)) : []),
    ...(lectura.transitos ? partes('transitos', lectura.transitos.columnas.fecha, yaTr, s => transitosDeDias(lectura.transitos!.columnas, s)) : []),
    ...(lectura.tablas ? partes('transitos_tablas', lectura.tablas.columnas.fecha, yaTb, s => tablasDeDias(lectura.tablas!.columnas, s)) : []),
  ];
  if (solo) lista.splice(0, lista.length, ...lista.filter(p => p.tipo === solo));
  if (!lista.length) { console.log('No hay días nuevos: no se guardó nada (usa --todo para reemplazar los que ya están).'); process.exit(0); }
  const cliente = await pool.connect();
  try {
    await cliente.query('begin');
    for (const tipo of new Set(lista.map(p => p.tipo))) await cliente.query('select pg_advisory_xact_lock(hashtext($1))', [`t1_cargas:${tipo}`]);
    for (const p of lista) {
      const gzip = gzipSync(JSON.stringify(p.columnas), { level: 9 });
      await cliente.query(
        'insert into public.t1_cargas (tipo, archivo, filas, desde, hasta, datos, usuario_id, usuario_nombre) values ($1, $2, $3, $4, $5, $6, null, $7)',
        [p.tipo, p.nombre, p.columnas.fecha.length, isoDeDia(p.dias[0]), isoDeDia(p.dias[p.dias.length - 1]), gzip, 'Carga del historial']);
      console.log(`  ${p.tipo}: ${p.nombre} · ${p.dias.length} días · ${p.columnas.fecha.length} registros · ${(gzip.length / 1024).toFixed(0)} KB`);
    }
    // Lo juntado de esos tipos se rehace en el servidor con todas sus cargas la próxima vez que se abra.
    await cliente.query('delete from public.t1_consolidado where tipo = any($1)', [[...new Set(lista.map(p => p.tipo))]]);
    await cliente.query('commit');
  } catch (error) {
    await cliente.query('rollback');
    throw error;
  } finally { cliente.release(); }
  console.log(`Guardado: ${lista.length} cargas (${lista.filter(p => p.tipo === 'inventario').length} de inventario, ${lista.filter(p => p.tipo === 'plantas').length} de plantas, ${lista.filter(p => p.tipo === 'transitos').length} de tránsitos, ${lista.filter(p => p.tipo === 'transitos_tablas').length} de tablas de la hoja Tránsitos).`);
} finally { await pool.end(); }

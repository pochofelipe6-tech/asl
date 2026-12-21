// Carga inicial de los módulos de Comando Central: crea o actualiza la tabla (supabase/t1_schema.sql) y guarda los
// archivos con el mismo lector de las páginas. Indica cada archivo con su tipo (atct, espera, wip, fms o bajas). Uso:
//   node --env-file=.env.local scripts/cargar-t1.ts atct=ATCT.xlsx espera=ESPERA.xlsx wip="Data WIP.xlsx" fms="Data FMS.xlsx"
import XLSX from 'xlsx';
import pg from 'pg';
import { readFileSync } from 'node:fs';
import { basename } from 'node:path';
import { gzipSync } from 'node:zlib';
import { diasReporte, isoDeDia, leerAtct, leerEspera, soloCdsApp, validarColumnas } from '../src/shared/t1.ts';
import type { ColumnasT1, Lectura as LecturaT1 } from '../src/shared/t1.ts';
import { leerWip, validarColumnasWip } from '../src/shared/wip.ts';
import { leerFms, validarColumnasFms } from '../src/shared/ofe.ts';
import { esEncabezadoBajas, leerBajas, validarColumnasBajas } from '../src/shared/bajas.ts';

const hoja = (archivo: string, nombre: string) => {
  const libro = XLSX.readFile(archivo, { dense: true, sheets: [nombre] });
  if (!libro.Sheets[nombre]) throw new Error(`${basename(archivo)} no tiene la hoja "${nombre}".`);
  return XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[nombre], { header: 1, raw: true, defval: null });
};
/** La primera hoja cuyo encabezado cumple (las bajas de SAP suelen venir en "Hoja1", pero no siempre). */
const hojaCon = (archivo: string, es: (cabecera: readonly unknown[]) => boolean) => {
  const libro = XLSX.readFile(archivo, { dense: true });
  for (const nombre of libro.SheetNames) {
    const filas = XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[nombre], { header: 1, raw: true, defval: null });
    if (es(filas[0] ?? [])) return filas;
  }
  throw new Error(`${basename(archivo)} no tiene una hoja con las columnas de bajas.`);
};
interface Lectura { columnas: unknown; filas: number; omitidas: unknown[]; desde: number | null; hasta: number | null }
/** Seguimiento T1: solo lo de los CD de la app, como en la página. */
const soloApp = (l: LecturaT1<ColumnasT1>): Lectura => {
  const { columnas, excluidas } = soloCdsApp(l.columnas);
  if (excluidas.length) console.log(`Se excluyen CD que la app no maneja: ${excluidas.map(x => `${x.ubicacion} (${x.filas})`).join(', ')}`);
  const dias = diasReporte(columnas);
  if (!dias.length) throw new Error('El archivo no trae información de los CD de la app.');
  return { columnas, filas: dias.length, omitidas: l.omitidas, desde: dias.reduce((a, b) => Math.min(a, b)), hasta: dias.reduce((a, b) => Math.max(a, b)) };
};
const LECTORES: Record<string, { leer(archivo: string): Lectura; validar(c: unknown): string | null }> = {
  atct: { leer: a => soloApp(leerAtct(hoja(a, 'Export'))), validar: c => validarColumnas(c, 'atct') },
  espera: { leer: a => soloApp(leerEspera(hoja(a, 'Export'))), validar: c => validarColumnas(c, 'espera') },
  wip: { leer: a => leerWip(hoja(a, 'Hoja1')), validar: validarColumnasWip },
  fms: { leer: a => leerFms(hoja(a, 'Data FMS')), validar: validarColumnasFms },
  bajas: { leer: a => leerBajas(hojaCon(a, esEncabezadoBajas)), validar: validarColumnasBajas },
};

const pedidos = process.argv.slice(2).map(arg => {
  const [tipo, ...resto] = arg.split('=');
  if (!LECTORES[tipo] || !resto.length) throw new Error(`Argumento no válido: ${arg}. Usa tipo=archivo (tipos: ${Object.keys(LECTORES).join(', ')}).`);
  return { tipo, archivo: resto.join('=') };
});
if (!pedidos.length) throw new Error('Indica los archivos, por ejemplo wip="Data WIP.xlsx".');
if (!process.env.SUPABASE_DB_URL) throw new Error('Falta SUPABASE_DB_URL.');

// Primero se leen y validan todos; si alguno falla no se guarda nada.
const cargas = pedidos.map(({ tipo, archivo }) => {
  const lectura = LECTORES[tipo].leer(archivo);
  const problema = LECTORES[tipo].validar(lectura.columnas);
  if (problema) throw new Error(`${basename(archivo)}: ${problema}`);
  return { tipo, archivo, lectura };
});
const pool = new pg.Pool({ connectionString: process.env.SUPABASE_DB_URL, connectionTimeoutMillis: 15000 });
try {
  await pool.query(readFileSync('supabase/t1_schema.sql', 'utf8'));
  for (const { tipo, archivo, lectura } of cargas) {
    const gzip = gzipSync(JSON.stringify(lectura.columnas), { level: 9 });
    await pool.query(
      `insert into public.t1_cargas (tipo, archivo, filas, desde, hasta, datos, usuario_id, usuario_nombre) values ($1, $2, $3, $4, $5, $6, null, $7)`,
      [tipo, basename(archivo), lectura.filas, isoDeDia(lectura.desde!), isoDeDia(lectura.hasta!), gzip, 'Carga inicial']);
    console.log(`${tipo}: ${basename(archivo)} · ${lectura.filas} filas (${lectura.omitidas.length} omitidas) · ${isoDeDia(lectura.desde!)} a ${isoDeDia(lectura.hasta!)} · ${(gzip.length / 1024 / 1024).toFixed(2)} MB comprimido`);
  }
  // Lo juntado de esos tipos se rehace en el servidor con todas sus cargas (incluidas las nuevas) la próxima vez que se abra.
  const tipos = [...new Set(cargas.map(c => c.tipo))];
  await pool.query('delete from public.t1_consolidado where tipo = any($1)', [tipos]).catch((e: { code?: string }) => { if (e.code !== '42P01') throw e; });
} finally { await pool.end(); }

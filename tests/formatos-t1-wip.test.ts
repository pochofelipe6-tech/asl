import assert from 'node:assert/strict';
import test from 'node:test';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';
import * as esbuild from 'esbuild';
import XLSX from 'xlsx';
import { COLUMNAS_ATCT, COLUMNAS_ESPERA, diaDeIso, leerAtct, leerEspera, soloCdsApp } from '../src/shared/t1.ts';
import { COLUMNAS_WIP, diaDeNombreArchivo, leerWip, leerWipCentro } from '../src/shared/wip.ts';
import type { RespuestaWorkerT1 } from '../src/client/t1-worker.ts';
import type { RespuestaWorkerCargas } from '../src/client/cargas-worker.ts';

// Seguimiento T1 y WIP aceptan .xlsx, .xlsm, .xlsb y .xls: de cada formato se debe leer lo mismo. Los archivos pasan por
// los workers del navegador (t1-worker y cargas-worker), empaquetados con esbuild como en scripts/build.ts, con la misma
// build de SheetJS que descarga el navegador.

const _ = null;
const d = diaDeIso('2026-11-02');
const hora = (h: number, m: number) => (h * 60 + m) / 1440;
const filaAtct = (registro: string, ubicacion: string) => [d, registro, 'AAA111', ubicacion, 'Zona de atención', '11/2/2026 7:10:00 AM', '11/2/2026 8:40:00 AM', 0, hora(1, 30)];
const atct: unknown[][] = [[...COLUMNAS_ATCT], filaAtct('1', 'GALAPA'), filaAtct('2', 'Montería'), filaAtct('3', 'Bogotá')];
const espera: unknown[][] = [[...COLUMNAS_ESPERA], ['AAA111', d + hora(6, 0), d + hora(5, 30), d + hora(7, 0), d + hora(8, 0), '00:30', '01:00', '01:30', 'Montería']];
const wip: unknown[][] = [[...COLUMNAS_WIP], [d, 'La Arenosa', 1, _, 0, 0, 2, 1, 1, 2, 3, 10], [d, 'Galapa', 5, _, _, _, _, _, _, _, _, 5]];
const wipCentro: unknown[][] = [
  ['centro', '0. Pendiente', '1. En Pausa', '2. Liberado', '3. Asignado', '4. Armado', '5. En verificacion', '6. Verificados', '7. En Cargue', '8. Finalizado', 'Total', 'Usabilidad.'],
  ['Caucasia', _, _, _, _, _, _, 8, _, _, 8, 1],
  ['Santa Marta', _, _, _, _, _, _, 11, _, 34, 45, 0.7556],
];

type Formato = 'xlsx' | 'xlsm' | 'xlsb' | 'biff8' | 'xlml' | 'html' | 'tsv-utf16' | 'tsv-utf8';
const EXTENSION: Record<Formato, string> = { xlsx: 'xlsx', xlsm: 'xlsm', xlsb: 'xlsb', biff8: 'xls', xlml: 'xls', html: 'xls', 'tsv-utf16': 'xls', 'tsv-utf8': 'xls' };

function libro(hojas: Record<string, unknown[][] | XLSX.WorkSheet>): XLSX.WorkBook {
  const l = XLSX.utils.book_new();
  for (const [nombre, h] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, Array.isArray(h) ? XLSX.utils.aoa_to_sheet(h) : h, nombre);
  return l;
}
/** El libro guardado en un formato, como lo elegiría alguien en el botón. Los de texto llevan solo la primera hoja. */
function archivo(nombre: string, l: XLSX.WorkBook, formato: Formato): File {
  const primera = l.Sheets[l.SheetNames[0]];
  const bytes = formato === 'html' ? Buffer.from(XLSX.write(l, { type: 'string', bookType: 'html' }), 'utf8')
    : formato === 'tsv-utf16' ? Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(XLSX.utils.sheet_to_csv(primera, { FS: '\t' }), 'utf16le')])
    : formato === 'tsv-utf8' ? Buffer.from(XLSX.utils.sheet_to_csv(primera, { FS: '\t' }), 'utf8')
    : XLSX.write(l, { type: 'buffer', bookType: formato, compression: true });
  return new File([bytes], `${nombre}.${EXTENSION[formato]}`);
}

// Los workers usan self.onmessage y self.postMessage: se les da un self falso y se les pasan los archivos uno a la vez.
const buzon: { responder?: (r: unknown) => void } = {};
const selfFalso = { onmessage: null as null | ((e: { data: unknown }) => unknown), postMessage(r: unknown) { const f = buzon.responder; buzon.responder = undefined; f?.(r); } };
(globalThis as Record<string, unknown>).self = selfFalso;
async function cargarWorker<R>(ruta: string): Promise<(datos: unknown) => Promise<R>> {
  const salida = await esbuild.build({ entryPoints: [fileURLToPath(new URL(ruta, import.meta.url))], bundle: true, format: 'esm', target: 'es2022', write: false, logLevel: 'silent' });
  await import(`data:text/javascript;base64,${Buffer.from(salida.outputFiles[0].text).toString('base64')}`);
  const manejador = selfFalso.onmessage!;
  return datos => new Promise<R>(resolver => { buzon.responder = r => resolver(r as R); void manejador({ data: datos }); });
}
const trabajadorT1 = await cargarWorker<RespuestaWorkerT1>('../src/client/t1-worker.ts');
const trabajadorCargas = await cargarWorker<RespuestaWorkerCargas>('../src/client/cargas-worker.ts');

/** Lo que mostraría la ventana de subida y lo que se subiría (el gzip descomprimido). */
async function leerT1(file: File) {
  const { gzip, ...resto } = await trabajadorT1({ file });
  return { ...resto, subida: gzip ? JSON.parse(gunzipSync(Buffer.from(gzip)).toString('utf8')) : undefined };
}

test('los botones de Seguimiento T1 y WIP ofrecen .xlsx, .xlsm, .xlsb y .xls', () => {
  for (const [vista, id] of [['t1', 't1Archivo'], ['wip', 'wipArchivo']]) {
    const html = readFileSync(new URL(`../views/${vista}.html`, import.meta.url), 'utf8');
    const accept = new RegExp(`id="${id}"[^>]*accept="([^"]*)"`).exec(html)?.[1].split(',') ?? [];
    assert.deepEqual(['.xlsx', '.xlsm', '.xlsb', '.xls'].filter(x => !accept.includes(x)), [], `${vista}.html`);
  }
});

for (const [nombre, filas, lector] of [['ATCT', atct, leerAtct], ['ESPERA', espera, leerEspera]] as const) {
  test(`T1: ${nombre} se lee igual en .xlsx, .xlsm, .xlsb, .xls y XML 2003`, async () => {
    const base = await leerT1(archivo(nombre, libro({ Export: filas }), 'xlsx'));
    assert.equal(base.error, undefined);
    assert.deepEqual(base.subida, JSON.parse(JSON.stringify(soloCdsApp(lector(filas).columnas).columnas)), 'se sube lo mismo que trae la hoja');
    for (const formato of ['xlsm', 'xlsb', 'biff8', 'xlml'] as const) {
      assert.deepEqual(await leerT1(archivo(nombre, libro({ Export: filas }), formato)), base, formato);
    }
  });

  test(`T1: un ${nombre}.xls que en realidad es texto no se sube (fechas corridas o tildes dañadas)`, async () => {
    for (const formato of ['html', 'tsv-utf16', 'tsv-utf8'] as const) {
      const r = await leerT1(archivo(nombre, libro({ Export: filas }), formato));
      assert.match(r.error ?? '', /^no es un libro de Excel sino texto guardado como Excel\. Ábrelo en Excel/, formato);
    }
  });
}

test('T1: un .xls binario antiguo (Excel 5.0 o anterior, sin contenedor) no se toma por texto', async () => {
  const r = await leerT1(new File([XLSX.write(libro({ Export: atct }), { type: 'buffer', bookType: 'biff2' })], 'ATCT.xls'));
  assert.doesNotMatch(r.error ?? '', /no es un libro de Excel/);
});

test('T1: un .xls que llega a la fila 65.536 (el límite de Excel 97-2003) es un reporte cortado y no se sube', async () => {
  const hojaHasta = (ultima: number) => {
    const h = XLSX.utils.aoa_to_sheet(atct);
    XLSX.utils.sheet_add_aoa(h, [filaAtct('9', 'GALAPA')], { origin: ultima - 1 });
    return h;
  };
  const lleno = await leerT1(archivo('ATCT', libro({ Export: hojaHasta(65_536) }), 'biff8'));
  assert.match(lleno.error ?? '', /^llega al límite de 65\.536 filas del formato \.xls \(Excel 97-2003\)/);
  // Una fila menos sí cabe completa en el .xls; en .xlsx la misma hoja se sube igual.
  const cabe = await leerT1(archivo('ATCT', libro({ Export: hojaHasta(65_535) }), 'biff8'));
  assert.equal(cabe.error, undefined);
  assert.equal(cabe.filas, 3, 'GALAPA, Montería y la última fila; Bogotá no es de la app');
  const xlsx = await leerT1(archivo('ATCT', libro({ Export: hojaHasta(65_536) }), 'xlsx'));
  assert.equal(xlsx.error, undefined);
});

test('WIP: Data WIP y el WIP por centro se leen igual en .xlsx, .xlsm, .xlsb, .xls y XML 2003', async () => {
  const leer = (formato: Formato) => trabajadorCargas({ file: archivo('Data WIP 27', libro({ Hoja1: wip, Validador: wipCentro }), formato), tipo: 'wip' });
  const base = await leer('xlsx');
  assert.equal(base.error, undefined);
  const [fechas, centro] = base.wip ?? [];
  assert.ok(fechas?.formato === 'fechas' && centro?.formato === 'centro' && base.wip?.length === 2);
  assert.deepEqual(fechas.columnas, leerWip(wip).columnas);
  assert.deepEqual(centro.centro, leerWipCentro(wipCentro));
  for (const formato of ['xlsm', 'xlsb', 'biff8', 'xlml'] as const) assert.deepEqual(await leer(formato), base, formato);
});

test('WIP: la fecha que dice el nombre del archivo sale igual con cualquier extensión de Excel', () => {
  for (const extension of ['xlsx', 'xlsm', 'xlsb', 'xls', 'XLS']) {
    assert.equal(diaDeNombreArchivo(`Data WIP 27.${extension}`, diaDeIso('2026-12-22')), diaDeIso('2026-11-27'), extension);
  }
});

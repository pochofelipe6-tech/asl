// Comprueba que Carga de datos muestra lo mismo que el Excel «1.1. Datos ZEXI»: la hoja ZEXI (un día, celda por
// celda, columnas A a AZ) y la tabla dinámica TD Unidades (General y Total HL por fecha). Usa el mismo lector que la
// página (src/shared/inventario-excel.ts) y los mismos cálculos (zexi.ts, inventario.ts).
// Uso: node scripts/comparar-carga-datos.ts "D:/1.1. Datos ZEXI H2 2026.xlsx" [día aaaa-mm-dd]
import { readFileSync } from 'node:fs';
import { leerExcelInventario } from '../src/shared/inventario-excel.ts';
import { calcularUnidades, filasInventario } from '../src/shared/inventario.ts';
import { COLUMNAS_ZEXI, valoresZexi } from '../src/shared/zexi.ts';
import { LectorHoja } from '../src/shared/hoja-xml.ts';
import { entradasZip, recorrerTexto } from '../src/shared/zip.ts';
import { isoDeDia } from '../src/shared/t1.ts';
import { abrirLibro, celdasHoja } from './libro-excel.ts';

const ruta = process.argv[2] ?? 'D:/1.1. Datos ZEXI H2 2026.xlsx';
const blob = new Blob([readFileSync(ruta)]);
// Con --datos=<otro Excel> los datos de la app salen de ese archivo (p. ej. el reporte 3.1, que es lo que hoy tiene guardado la app).
const otro = process.argv.find(a => a.startsWith('--datos='))?.slice(8);
const lectura = await leerExcelInventario(otro ? new Blob([readFileSync(otro)]) : blob);
const filas = filasInventario(lectura.columnas);
const dia = process.argv[3] && !process.argv[3].startsWith('--') ? Math.round(Date.parse(`${process.argv[3]}T00:00:00Z`) / 86_400_000) + 25_569 : lectura.hasta!;
const libro = await abrirLibro(ruta);
const parte = (nombre: string) => libro.hojas.find(h => h.nombre === nombre)!.parte;
const cerca = (a: unknown, b: unknown) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(a)) : String(a ?? '').trim() === String(b ?? '').trim());

// ---------- TD Unidades ----------
{
  const cel = celdasHoja(await libro.leer(parte('TD Unidades')), libro.compartidos, 1, 60);
  const dias = new Map<number, { general: number; hl: number }>();
  let total: { general: number; hl: number } | null = null;
  for (let f = 4; f <= 60; f++) {
    const a = cel.get(`A${f}`)?.v, b = cel.get(`B${f}`)?.v, c = cel.get(`C${f}`)?.v;
    if (typeof a === 'number') dias.set(a, { general: Number(b), hl: Number(c) });
    else if (a === 'Total general') { total = { general: Number(b), hl: Number(c) }; break; }
  }
  const mes = isoDeDia([...dias.keys()][0]).slice(0, 7);
  // Como la página: con la copia de datos de la tabla dinámica (viene con las tablas de la hoja Tránsitos).
  const { tablasTransitos } = await import('../src/shared/transitos-tablas.ts');
  const { TABLA_TD_UNIDADES } = await import('../src/shared/inventario-excel.ts');
  const copia = lectura.tablas ? tablasTransitos(lectura.tablas.columnas).find(t => t.nombre === TABLA_TD_UNIDADES) : undefined;
  const MESES_ = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const base = copia ? copia.filas.map(f => ({ fecha: Number(f.valores[0]), mes: MESES_.indexOf(String(f.valores[1])) >= 0 ? `${isoDeDia(Number(f.valores[0])).slice(0, 4)}-${String(MESES_.indexOf(String(f.valores[1])) + 1).padStart(2, '0')}` : '', cd: String(f.valores[2]), unidades: Number(f.valores[3]), total: Number(f.valores[4]) })) : filas;
  const u = calcularUnidades(base as unknown as typeof filas, { meses: [mes] });
  if (copia) console.log(`TD Unidades: con la copia de datos de la tabla dinámica (${copia.filas.length} filas)`);
  const errores: string[] = [];
  for (const [d, x] of dias) {
    const a = u.porDia.find(y => y.fecha === d);
    if (!a || !cerca(x.general, a.unidades) || !cerca(x.hl, a.hl)) errores.push(`${isoDeDia(d)}: Excel ${x.general} / ${x.hl}, app ${a?.unidades} / ${a?.hl}`);
  }
  const deMas = u.porDia.filter(y => !dias.has(y.fecha)).map(y => isoDeDia(y.fecha));
  console.log(`TD Unidades (${mes}): ${dias.size} fechas en el Excel; ${dias.size - errores.length} iguales en la app${errores.length ? `\n    ${errores.slice(0, 8).join('\n    ')}` : ''}`);
  if (deMas.length) console.log(`    La app tiene además ${deMas.length} fechas que la tabla del Excel no muestra (no se actualizó con esos días): ${deMas.join(', ')}`);
  if (total) console.log(`    Total del Excel ${total.general.toLocaleString('es-CO')} / ${total.hl.toLocaleString('es-CO')}`);
}

// ---------- ZEXI: un día, celda por celda ----------
{
  const partes = new Map((await entradasZip(blob)).map(e => [e.nombre, e]));
  const filasExcel: (string | number | boolean | null)[][] = [];
  const lector = new LectorHoja(libro.compartidos, (fila, v) => { if (fila > 1 && v[0] === dia) filasExcel.push(v.slice(0, 52)); }, 52);
  await recorrerTexto(blob, partes.get(parte('ZEXI'))!, t => lector.agregar(t));
  const app = filas.filter(f => f.fecha === dia).map(valoresZexi);
  const errores: string[] = [];
  if (app.length !== filasExcel.length) errores.push(`filas: Excel ${filasExcel.length}, app ${app.length}`);
  const porColumna = new Map<string, number>();
  for (let i = 0; i < Math.min(app.length, filasExcel.length); i++) {
    COLUMNAS_ZEXI.forEach((c, k) => {
      const e = filasExcel[i][k], a = app[i][k];
      const vacio = (x: unknown) => x === null || x === undefined || String(x).trim() === '' || String(x).trim() === '-';
      if (cerca(e, a) || (vacio(e) && vacio(a)) || (vacio(e) && a === 0) || (e === 0 && vacio(a))) return;
      porColumna.set(`${c.letra} ${c.titulo}`, (porColumna.get(`${c.letra} ${c.titulo}`) ?? 0) + 1);
      if (errores.length < 12) errores.push(`fila ${i + 1} (${app[i][1]} ${app[i][3]}) ${c.letra} ${c.titulo}: Excel ${e}, app ${a}`);
    });
  }
  console.log(`ZEXI ${isoDeDia(dia)}: ${filasExcel.length} filas en el Excel, ${app.length} en la app${porColumna.size ? `; columnas con diferencias: ${[...porColumna].map(([k, n]) => `${k} (${n})`).join(', ')}\n    ${errores.join('\n    ')}` : '; todas las celdas iguales'}`);
}

// ---------- Tránsitos: cada bloque de la hoja, fila por fila ----------
if (!process.argv.some(a => a.startsWith('--datos='))) {
  const partes = new Map((await entradasZip(blob)).map(e => [e.nombre, e]));
  let titulos: (string | number | boolean | null)[] = [];
  let encabezado: (string | number | boolean | null)[] | null = null;
  const filasHoja: (string | number | boolean | null)[][] = [];
  const lector = new LectorHoja(libro.compartidos, (fila, v) => {
    if (fila === 1) titulos = [...v];
    else if (fila === 3) encabezado = [...v];
    else if (fila > 3) filasHoja.push([...v]);
  }, 120);
  await recorrerTexto(blob, partes.get(parte('Tránsitos'))!, t => lector.agregar(t));
  const enc = encabezado as unknown as (string | number | boolean | null)[];
  const limpio = (x: unknown) => String(x ?? '').replace(/\s+/g, ' ').trim();
  const rangos: { desde: number; hasta: number }[] = [];
  let actual: { desde: number; hasta: number } | null = null;
  enc.forEach((h, i) => { if (h !== null && limpio(h) !== '') { if (!actual) { actual = { desde: i, hasta: i }; rangos.push(actual); } actual.hasta = i; } else actual = null; });
  const { tablasTransitos } = await import('../src/shared/transitos-tablas.ts');
  const { filasTransitos } = await import('../src/shared/transitos.ts');
  const tablas = lectura.tablas ? tablasTransitos(lectura.tablas.columnas) : [];
  const zltic = lectura.transitos ? filasTransitos(lectura.transitos.columnas) : [];
  for (const r of rangos) {
    const columnas = enc.slice(r.desde, r.hasta + 1).map(limpio);
    const titulo = limpio(titulos.slice(r.desde, r.hasta + 1).find(t => t !== null && limpio(t) !== '')) || columnas.join(' · ');
    const filasEx = filasHoja.map(v => v.slice(r.desde, r.hasta + 1)).filter(v => v.some(x => x !== null && x !== ''));
    const esZltic = titulo.toLowerCase() === 'zltic' || columnas.map(c => c.toLowerCase()).includes('llave transitos');
    let app: (string | number | null)[][];
    if (esZltic) app = zltic.map(x => [`${x.centro}${x.codigo}${x.fecha}`, x.fecha, `${x.centro}${x.codigo}`, x.hl]);
    else app = (tablas.find(t => t.columnas.join('|') === columnas.slice(0, 8).join('|'))?.filas ?? []).map(f => f.valores);
    let distintas = 0; const ejemplos: string[] = [];
    for (let i = 0; i < Math.min(app.length, filasEx.length); i++) {
      for (let k = 0; k < Math.min(columnas.length, 8); k++) {
        const e = filasEx[i][k], a = app[i]?.[k];
        const vacio = (x: unknown) => x === null || x === undefined || String(x).trim() === '' || String(x).trim() === '-';
        if (cerca(e, a) || (vacio(e) && vacio(a)) || (typeof e === 'number' && typeof a === 'number' && Math.abs(e - a) < 1e-6)) continue;
        distintas++;
        if (ejemplos.length < 3) ejemplos.push(`fila ${i + 4} ${columnas[k]}: Excel ${e}, app ${a}`);
      }
    }
    const nota = columnas.length > 8 ? ` (el bloque tiene ${columnas.length} columnas; la app guarda 8)` : '';
    console.log(`Tránsitos · ${titulo}: Excel ${filasEx.length} filas, app ${app.length}; ${distintas ? `${distintas} celdas distintas: ${ejemplos.join(' | ')}` : 'celdas iguales'}${nota}`);
  }
}

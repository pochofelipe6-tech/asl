// Lee el inventario de la Regional Norte de cualquiera de los dos Excel, sin abrirlos enteros:
// - "Datos ZEXI" (1.1. Datos ZEXI …): la hoja ZEXI (los datos de SAP, con unidades), la hoja "Capacidades" (capacidad de
//   cada CD y centro → CD) y la hoja "Tránsitos" (bloque ZLTIC: lo que va en camino; y sus demás tablas). Es la fuente más reciente.
// - "Inventario Regional Norte" (3.1. …): la caché de su tabla dinámica del ZEXI y las capacidades de la hoja "Ocupación".
// Sirve en el navegador (inventario-worker) y en Node (pruebas y scripts).
import { entradasZip, recorrerTexto, textoEntrada } from './zip.ts';
import type { EntradaZip } from './zip.ts';
import { LectorRegistrosCache, armadorInventario, capacidadesDeHoja, esCacheInventario, leerDefinicionCache, tablaCapacidades } from './inventario.ts';
import type { DefinicionCache, LecturaInventario } from './inventario.ts';
import { LectorHoja, textosCompartidos } from './hoja-xml.ts';
import { armadorTransitos } from './transitos.ts';
import type { LecturaTransitos } from './transitos.ts';
import { armadorTablasTransitos } from './transitos-tablas.ts';
import type { LecturaTablas } from './transitos-tablas.ts';

export interface LecturaExcelInventario extends LecturaInventario {
  /** De qué Excel salió: la hoja ZEXI (datos) o la tabla dinámica del reporte. */
  origen: 'zexi' | 'reporte';
  /** Cuándo se actualizó la tabla dinámica (solo el reporte; día de Excel con hora). */
  actualizado: number | null;
  /** Lo que va en camino (solo el Excel de datos del ZEXI). */
  transitos: LecturaTransitos | null;
  /** Las demás tablas de la hoja Tránsitos (TMS CD, TMS D+1, FRC Semanal, DOI…), tal como vienen. */
  tablas: LecturaTablas | null;
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();

/** Hojas del libro: nombre (sin tildes ni mayúsculas) → parte del ZIP. */
async function hojasDelLibro(archivo: Blob, partes: Map<string, EntradaZip>): Promise<Map<string, EntradaZip>> {
  const libro = partes.get('xl/workbook.xml'), rels = partes.get('xl/_rels/workbook.xml.rels');
  const hojas = new Map<string, EntradaZip>();
  if (!libro || !rels) return hojas;
  const [libroXml, relsXml] = await Promise.all([textoEntrada(archivo, libro), textoEntrada(archivo, rels)]);
  const destinos = new Map([...relsXml.matchAll(/<Relationship\b[^>]*?\bId="([^"]+)"[^>]*?\bTarget="([^"]+)"/g)].map(m => [m[1], m[2]]));
  for (const m of libroXml.matchAll(/<sheet\b[^>]*?\bname="([^"]+)"[^>]*?\br:id="([^"]+)"/g)) {
    const destino = destinos.get(m[2]);
    const parte = destino && partes.get(destino.startsWith('/') ? destino.slice(1) : `xl/${destino}`);
    if (parte) hojas.set(normal(m[1].replace(/&amp;/g, '&')), parte);
  }
  return hojas;
}

async function compartidos(archivo: Blob, partes: Map<string, EntradaZip>): Promise<string[]> {
  const parte = partes.get('xl/sharedStrings.xml');
  return parte ? textosCompartidos(await textoEntrada(archivo, parte)) : [];
}

// ---------- Excel de datos del ZEXI ----------

async function leerDatosZexi(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>, alAvance?: (f: number) => void): Promise<LecturaExcelInventario> {
  const textos = await compartidos(archivo, partes);
  const capsParte = hojas.get('capacidades');
  const caps = capsParte ? tablaCapacidades(await textoEntrada(archivo, capsParte), textos) : { porCd: new Map<string, number>(), cdDeCentro: new Map<string, string>() };
  const zexi = hojas.get('zexi')!;
  const transitos = hojas.get('transitos');
  const pesoZexi = transitos ? zexi.tamano / (zexi.tamano + transitos.tamano) : 1;

  // Hoja ZEXI: la fila de encabezado dice qué hay en cada columna; cada fila siguiente es un registro.
  let armador: ReturnType<typeof armadorInventario> | null = null;
  let colMaterial = -1, colDescripcion = -1, colCentro = -1, colCd = -1, colRegional = -1;
  const descripciones = new Map<string, string>();
  const cdDeCentro = new Map(caps.cdDeCentro);
  const lector = new LectorHoja(textos, (fila, v) => {
    if (!armador) {
      if (fila > 10) return;
      const nombres = v.map(x => (typeof x === 'string' ? x : ''));
      const def: DefinicionCache = { campos: nombres.map(nombre => ({ nombre, compartidos: [] })), actualizado: null, registros: null };
      if (!esCacheInventario(def)) return;
      armador = armadorInventario(def, caps.porCd);
      const col = (n: string) => nombres.findIndex(x => normal(x) === n);
      colMaterial = col('material'); colDescripcion = col('descripcion material'); colCentro = col('ce.'); colCd = col('cd'); colRegional = col('regional');
      return;
    }
    armador.agregar(v);
    const codigo = v[colMaterial];
    if (codigo !== null && colDescripcion >= 0 && typeof v[colDescripcion] === 'string' && !descripciones.has(String(codigo))) descripciones.set(String(codigo).trim(), String(v[colDescripcion]).trim());
    const centro = v[colCentro], cd = v[colCd];
    if (typeof centro === 'string' && typeof cd === 'string' && normal(v[colRegional]) === 'norte' && !cdDeCentro.has(centro.trim())) cdDeCentro.set(centro.trim(), cd.trim());
  }, 64);
  let ultimo = 0;
  const avisar = (f: number) => { if (alAvance && f - ultimo >= 0.01) { ultimo = f; alAvance(Math.min(1, f)); } };
  await recorrerTexto(archivo, zexi, (trozo, leidos) => { lector.agregar(trozo); avisar((leidos / Math.max(1, zexi.tamano)) * pesoZexi); });
  if (!armador) throw new Error('La hoja ZEXI no trae las columnas del inventario (Fecha, Material, CD, Regional, PT Piso, Calidad, Bloqueado, FRC).');
  const inventario = (armador as ReturnType<typeof armadorInventario>).terminar();

  // Hoja Tránsitos: el bloque ZLTIC.
  let lecturaTransitos: LecturaTransitos | null = null, lecturaTablas: LecturaTablas | null = null;
  if (transitos) {
    const arm = armadorTransitos(cdDeCentro, descripciones);
    const tablas = armadorTablasTransitos();
    const lectorT = new LectorHoja(textos, (fila, v) => { arm.agregar(fila, v); tablas.agregar(fila, v); }, 100);
    await recorrerTexto(archivo, transitos, (trozo, leidos) => { lectorT.agregar(trozo); avisar(pesoZexi + (leidos / Math.max(1, transitos.tamano)) * (1 - pesoZexi)); });
    lecturaTransitos = arm.terminar();
    lecturaTablas = tablas.terminar();
  }
  return { ...inventario, origen: 'zexi', actualizado: null, transitos: lecturaTransitos, tablas: lecturaTablas };
}

// ---------- Reporte "Inventario Regional Norte" (tabla dinámica) ----------

/**
 * La caché del inventario: entre las que traen los campos, la que usan más tablas dinámicas del reporte (la del ZEXI
 * alimenta casi todas las hojas; la de "Plantas" trae campos parecidos pero solo la usa una), y si empatan, la más reciente.
 */
async function cacheInventario(archivo: Blob, partes: Map<string, EntradaZip>): Promise<{ def: DefinicionCache; registros: EntradaZip }> {
  const usos = new Map<string, number>();
  for (const [nombre, entrada] of partes) {
    if (!/^xl\/pivotTables\/_rels\/pivotTable\d+\.xml\.rels$/.test(nombre)) continue;
    const def = (await textoEntrada(archivo, entrada)).match(/pivotCacheDefinition(\d+)\.xml/)?.[1];
    if (def) usos.set(def, (usos.get(def) ?? 0) + 1);
  }
  const candidatas: { def: DefinicionCache; registros: EntradaZip; usos: number }[] = [];
  for (const [nombre, entrada] of partes) {
    const m = nombre.match(/^xl\/pivotCache\/pivotCacheDefinition(\d+)\.xml$/);
    if (!m) continue;
    const def = leerDefinicionCache(await textoEntrada(archivo, entrada));
    if (!esCacheInventario(def)) continue;
    const relsParte = partes.get(`xl/pivotCache/_rels/pivotCacheDefinition${m[1]}.xml.rels`);
    const destino = relsParte && (await textoEntrada(archivo, relsParte)).match(/Target="(?:\/xl\/pivotCache\/)?([^"]*pivotCacheRecords\d+\.xml)"/)?.[1];
    const registros = destino && partes.get(`xl/pivotCache/${destino}`);
    if (registros) candidatas.push({ def, registros, usos: usos.get(m[1]) ?? 0 });
  }
  if (!candidatas.length) throw new Error('El Excel no trae la hoja ZEXI ni la tabla dinámica del inventario con sus datos guardados.');
  return candidatas.sort((a, b) => b.usos - a.usos || (b.def.actualizado ?? 0) - (a.def.actualizado ?? 0))[0];
}

/** Valores que la tabla de Ocupación trae de otros archivos y deja guardados en el libro. */
function datosOcupacionReporte(xml: string, compartidos: readonly string[]) {
  const porCd = new Map<string, { inventario: number | null; preventa: number | null }>();
  const lector = new LectorHoja(compartidos, (fila, v) => {
    if (fila < 14 || fila > 29 || typeof v[0] !== 'string') return;
    const cd = normal(v[0]);
    if (!cd) return;
    porCd.set(cd, {
      inventario: typeof v[13] === 'number' && Number.isFinite(v[13]) ? Math.floor(v[13]) : null,
      preventa: typeof v[14] === 'number' && Number.isFinite(v[14]) ? v[14] : null,
    });
  }, 16);
  lector.agregar(xml);
  return porCd;
}

async function leerReporte(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>, alAvance?: (f: number) => void): Promise<LecturaExcelInventario> {
  const ocupacion = hojas.get('ocupacion');
  const [{ def, registros }, textos, xml] = await Promise.all([
    cacheInventario(archivo, partes),
    compartidos(archivo, partes),
    ocupacion ? textoEntrada(archivo, ocupacion) : Promise.resolve(null),
  ]);
  const caps = xml ? capacidadesDeHoja(xml, textos) : new Map<string, number>();
  const datosHoja = xml ? datosOcupacionReporte(xml, textos) : null;
  const armador = armadorInventario(def, caps);
  const lector = new LectorRegistrosCache(def, armador.agregar);
  let ultimo = 0;
  await recorrerTexto(archivo, registros, (trozo, leidos) => {
    lector.agregar(trozo);
    const fraccion = registros.tamano ? leidos / registros.tamano : 0;
    if (alAvance && fraccion - ultimo >= 0.01) { ultimo = fraccion; alAvance(Math.min(1, fraccion)); }
  });
  const lectura = armador.terminar();
  if (datosHoja) {
    const { columnas } = lectura;
    columnas.inventarioFiscal = columnas.cd.map(i => datosHoja.get(normal(columnas.cds[i]))?.inventario ?? null);
    columnas.preventaRegional = columnas.cd.map(i => datosHoja.get(normal(columnas.cds[i]))?.preventa ?? null);
  }
  return { ...lectura, origen: 'reporte', actualizado: def.actualizado, transitos: null, tablas: null };
}

/** Lee el inventario del Excel. alAvance recibe la fracción leída (0 a 1). */
export async function leerExcelInventario(archivo: Blob, alAvance?: (fraccion: number) => void): Promise<LecturaExcelInventario> {
  const partes = new Map((await entradasZip(archivo)).map(e => [e.nombre, e]));
  if (!partes.has('xl/workbook.xml')) throw new Error('El archivo no es un Excel (.xlsx).');
  const hojas = await hojasDelLibro(archivo, partes);
  return hojas.has('zexi') ? leerDatosZexi(archivo, partes, hojas, alAvance) : leerReporte(archivo, partes, hojas, alAvance);
}

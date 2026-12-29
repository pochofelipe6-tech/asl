// Lee el inventario de la Regional Norte de cualquiera de los dos Excel, sin abrirlos enteros:
// - "Datos ZEXI" (1.1. Datos ZEXI …): la hoja ZEXI (los datos de SAP, con unidades), la hoja "Capacidades" (capacidad de
//   cada CD y centro → CD) y la hoja "Tránsitos" (bloque ZLTIC: lo que va en camino; y sus demás tablas). Es la fuente más reciente.
// - "Inventario Regional Norte" (3.1. …): la caché de su tabla dinámica del ZEXI y las capacidades de la hoja "Ocupación".
// Sirve en el navegador (inventario-worker) y en Node (pruebas y scripts).
import { entradasZip, recorrerTexto, textoEntrada } from './zip.ts';
import type { EntradaZip } from './zip.ts';
import { LectorRegistrosCache, armadorInventario, capacidadesDeHoja, esCacheInventario, leerDefinicionCache, tablaCapacidades } from './inventario.ts';
import type { DefinicionCache, LecturaInventario } from './inventario.ts';
import { LectorHoja, formatosLibro, textosCompartidos } from './hoja-xml.ts';
import type { ValorCelda as ValorCeldaHoja } from './hoja-xml.ts';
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
  /** El inventario de las plantas (la caché de la hoja «Plantas» del reporte, que sale de otro archivo). */
  plantas: LecturaInventario | null;
}

const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();

/** Hojas del libro: nombre (sin tildes ni mayúsculas) → parte del ZIP. */
export async function hojasDelLibro(archivo: Blob, partes: Map<string, EntradaZip>): Promise<Map<string, EntradaZip>> {
  const libro = partes.get('xl/workbook.xml'), rels = partes.get('xl/_rels/workbook.xml.rels');
  const hojas = new Map<string, EntradaZip>();
  if (!libro || !rels) return hojas;
  const [libroXml, relsXml] = await Promise.all([textoEntrada(archivo, libro), textoEntrada(archivo, rels)]);
  // Los atributos pueden venir en cualquier orden y las etiquetas con prefijo («<x:sheet>», como las exporta Power BI).
  const destinos = new Map([...relsXml.matchAll(/<(?:\w+:)?Relationship\b([^>]*)>/g)].map(m => [/\bId="([^"]+)"/.exec(m[1])?.[1], /\bTarget="([^"]+)"/.exec(m[1])?.[1]]));
  for (const m of libroXml.matchAll(/<(?:\w+:)?sheet\b[^>]*?\bname="([^"]+)"[^>]*?\br:id="([^"]+)"/g)) {
    const destino = destinos.get(m[2]);
    const parte = destino && partes.get(destino.startsWith('/') ? destino.slice(1) : `xl/${destino}`);
    if (parte) hojas.set(normal(m[1].replace(/&amp;/g, '&')), parte);
  }
  return hojas;
}

export async function compartidos(archivo: Blob, partes: Map<string, EntradaZip>): Promise<string[]> {
  const parte = partes.get('xl/sharedStrings.xml');
  return parte ? textosCompartidos(await textoEntrada(archivo, parte)) : [];
}

// ---------- Excel de datos del ZEXI ----------

/**
 * Con plantas, el archivo «2.1. Plantas»: su hoja ZEXI tiene las mismas columnas pero es de las plantas (sin regional):
 * se guarda entera, sin capacidades ni la hoja Tránsitos.
 */
async function leerDatosZexi(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>, alAvance?: (f: number) => void, plantas = false): Promise<LecturaExcelInventario> {
  const textos = await compartidos(archivo, partes);
  const capsParte = plantas ? undefined : hojas.get('capacidades');
  const caps = capsParte ? tablaCapacidades(await textoEntrada(archivo, capsParte), textos) : { porCd: new Map<string, number>(), cdDeCentro: new Map<string, string>() };
  const zexi = hojas.get('zexi')!;
  const transitos = plantas ? undefined : hojas.get('transitos');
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
      armador = armadorInventario(def, caps.porCd, !plantas);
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
  // Filas del Excel de la jefa: sus Tránsitos, TMS y FRC se quedan como en el Excel (ver ColumnasInventario.deExcel).
  inventario.columnas.deExcel = inventario.columnas.fecha.map(() => 1);

  // Hoja Tránsitos: el bloque ZLTIC.
  let lecturaTransitos: LecturaTransitos | null = null, lecturaTablas: LecturaTablas | null = null;
  if (transitos) {
    const arm = armadorTransitos(cdDeCentro, descripciones);
    // El fondo y la negrita de las celdas (para los bloques sin fecha, como Focos y Focos SAI).
    const estilosXml = partes.get('xl/styles.xml');
    const tablas = armadorTablasTransitos(estilosXml ? formatosLibro(await textoEntrada(archivo, estilosXml)) : undefined);
    const lectorT = new LectorHoja(textos, (fila, v, estilos) => { arm.agregar(fila, v); tablas.agregar(fila, v, estilos); }, 100, true);
    await recorrerTexto(archivo, transitos, (trozo, leidos) => { lectorT.agregar(trozo); avisar(pesoZexi + (leidos / Math.max(1, transitos.tamano)) * (1 - pesoZexi)); });
    lecturaTransitos = arm.terminar();
    lecturaTablas = tablas.terminar();
  }
  // TD Unidades: la tabla dinámica usa su propia copia de la hoja ZEXI (la de la última vez que se actualizó en el
  // Excel), no la hoja de hoy. Se guarda esa copia resumida (por fecha, mes y CD) como una tabla más, para que la app
  // muestre lo mismo que el Excel con cualquier filtro.
  const unidades = plantas ? null : await unidadesDeTabla(archivo, partes, hojas.get('td unidades'));
  if (unidades?.length && lecturaTablas) agregarTablaUnidades(lecturaTablas, unidades);
  return { ...inventario, origen: 'zexi', actualizado: null, transitos: lecturaTransitos, tablas: lecturaTablas, plantas: null };
}

/** Nombre de la tabla con la copia de TD Unidades entre las tablas de la hoja Tránsitos. */
export const TABLA_TD_UNIDADES = 'TD Unidades';
interface UnidadesTabla { fecha: number; mes: string; cd: string; unidades: number; hl: number }
/** La copia de datos de la tabla dinámica de TD Unidades, sumada por fecha, mes (el de la copia) y CD. */
async function unidadesDeTabla(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip | undefined): Promise<UnidadesTabla[] | null> {
  const cache = await cacheDeHoja(archivo, partes, hoja);
  if (!cache) return null;
  const col = (n: string) => cache.def.campos.findIndex(c => normal(c.nombre) === n);
  const [iFecha, iMes, iCd, iUnidades, iHl] = ['fecha', 'mes', 'cd', 'total general', 'total hl'].map(col);
  if (iFecha < 0 || iCd < 0 || iUnidades < 0 || iHl < 0) return null;
  const dia = (v: unknown) => (typeof v === 'number' && v > 0 ? Math.floor(v) : typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v) ? Math.round(Date.parse(`${v.slice(0, 10)}T00:00:00Z`) / 86_400_000) + 25_569 : null);
  const cifra = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : 0);
  const suma = new Map<string, UnidadesTabla>();
  const lector = new LectorRegistrosCache(cache.def, v => {
    const fecha = dia(v[iFecha]);
    if (fecha === null) return;
    const mes = iMes >= 0 ? normal(v[iMes]) : '', cd = String(v[iCd] ?? '').trim();
    const k = `${fecha}|${mes}|${cd}`;
    const x = suma.get(k) ?? { fecha, mes, cd, unidades: 0, hl: 0 };
    x.unidades += cifra(v[iUnidades]);
    x.hl += cifra(v[iHl]);
    suma.set(k, x);
  });
  await recorrerTexto(archivo, cache.registros, t => lector.agregar(t));
  return [...suma.values()].sort((a, b) => a.fecha - b.fecha || a.cd.localeCompare(b.cd));
}
/** La copia de TD Unidades como una tabla sin fecha (se reemplaza entera con cada carga): Fecha, Mes, CD, General, Total HL. */
function agregarTablaUnidades(l: LecturaTablas, filas: readonly UnidadesTabla[]) {
  const c = l.columnas;
  c.bloques.push(JSON.stringify({ titulo: TABLA_TD_UNIDADES, columnas: ['Fecha', 'Mes', 'CD', 'General', 'Total HL'], orden: 1e6 }));
  const bloque = c.bloques.length - 1;
  const r = c as unknown as Record<string, (string | number | null)[]>;
  for (const f of filas) {
    c.fecha.push(0);
    c.bloque.push(bloque);
    [f.fecha, f.mes, f.cd, Math.round(f.unidades * 1e6) / 1e6, Math.round(f.hl * 1e6) / 1e6, null, null, null].forEach((x, k) => r[`c${k}`].push(x));
    c.estilo?.push(null);
  }
  l.filas = c.fecha.length;
  l.tablas.push({ nombre: TABLA_TD_UNIDADES, filas: filas.length, desde: null, hasta: null, corregidas: 0 });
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

/**
 * Tránsitos por llave (Ce.+Material) del archivo «Tránsitos Regional Norte» enlazado al reporte: la hoja Llave TSO los
 * busca con BUSCARV en su hoja «Tránsitos» (columna A la llave, B el total) y el Excel guarda una copia de esos valores.
 */
async function transitosEnlazados(archivo: Blob, partes: Map<string, EntradaZip>): Promise<Map<string, number>> {
  for (const [nombre, entrada] of partes) {
    if (!/^xl\/externalLinks\/externalLink\d+\.xml$/.test(nombre)) continue;
    const xml = await textoEntrada(archivo, entrada);
    const hojas = [...xml.matchAll(/<sheetName val="([^"]*)"/g)].map(m => normal(m[1]));
    const i = hojas.indexOf('transitos');
    if (i < 0) continue;
    const datos = new RegExp(`<sheetData sheetId="${i}"[^>/]*>([\\s\\S]*?)</sheetData>`).exec(xml)?.[1];
    if (!datos) continue;
    const r = new Map<string, number>();
    let conTitulo = false;
    for (const fila of datos.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
      const celdas = new Map([...fila[1].matchAll(/<cell r="([A-Z]+)\d+"[^>]*>\s*<v>([^<]*)<\/v>/g)].map(m => [m[1], m[2]]));
      const a = celdas.get('A'), b = celdas.get('B');
      if (normal(a) === 'llave') { conTitulo = true; continue; }
      if (conTitulo && a && b !== undefined && Number.isFinite(Number(b))) r.set(a.trim(), Number(b));
    }
    if (r.size) return r;
  }
  return new Map();
}

/** La caché de las tablas dinámicas de una hoja (p. ej. «Plantas»), con sus registros, si los trae guardados. */
async function cacheDeHoja(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip | undefined): Promise<{ def: DefinicionCache; registros: EntradaZip } | null> {
  if (!hoja) return null;
  const rels = partes.get(hoja.nombre.replace(/([^/]+)$/, '_rels/$1.rels'));
  const tabla = rels && (await textoEntrada(archivo, rels)).match(/pivotTables\/(pivotTable\d+\.xml)/)?.[1];
  const relsTabla = tabla && partes.get(`xl/pivotTables/_rels/${tabla}.rels`);
  const n = relsTabla && (await textoEntrada(archivo, relsTabla)).match(/pivotCacheDefinition(\d+)\.xml/)?.[1];
  const parteDef = n && partes.get(`xl/pivotCache/pivotCacheDefinition${n}.xml`);
  if (!parteDef) return null;
  const def = leerDefinicionCache(await textoEntrada(archivo, parteDef));
  if (!esCacheInventario(def)) return null;
  const relsDef = partes.get(`xl/pivotCache/_rels/pivotCacheDefinition${n}.xml.rels`);
  const destino = relsDef && (await textoEntrada(archivo, relsDef)).match(/Target="(?:\/xl\/pivotCache\/)?([^"]*pivotCacheRecords\d+\.xml)"/)?.[1];
  const registros = destino && partes.get(`xl/pivotCache/${destino}`);
  return registros ? { def, registros } : null;
}

/** Una fila de la segunda tabla de la hoja Ocupación (PT Piso con las descargas del día), tal como está en el Excel. */
export interface FilaPisoHoja {
  piso: number | null; calidad: number | null; concepto: string; descargaT1: number | null; hl: number | null; preventa: number | null;
  descargaT1D1: number | null; noShow: number | null; noShowD1: number | null; inventario: number | null; capacidad: number | null;
  /** La fila pintada a mano con un color de fondo (como Turbaco en amarillo el 29/12/2026). */
  resaltada: boolean;
}
/** Lo que la hoja Ocupación del reporte tiene escrito o traído de otros archivos (no sale de la tabla dinámica). */
export interface DatosOcupacionHoja {
  /** Primera tabla: fecha del último inventario (Inventarios) y Preventa de cada CD. */
  tabla1: Map<string, { inventario: number | null; preventa: number | null }>;
  /** Segunda tabla (PT Piso con las descargas del día): lo que se pega o se escribe a mano en el Excel. */
  tabla2: Map<string, FilaPisoHoja>;
}
/**
 * Las tablas de la hoja empiezan con un título «CD» (en cualquier columna: la segunda, desde el 29/12/2026, va en la
 * BC, al lado de otras): la fila de títulos dice dónde está cada dato, y las filas de abajo (hasta «Regional») son los
 * CD. La primera tiene «Inventarios» y «Preventa»; la segunda «Descarga T1». Con «fondo», también si el CD está pintado.
 */
export function datosOcupacionReporte(xml: string, compartidos: readonly string[], fondo?: (estilo: number) => string | null): DatosOcupacionHoja {
  const filas: ValorCeldaHoja[][] = [], estilos: number[][] = [];
  const lector = new LectorHoja(compartidos, (fila, v, e) => { if (fila <= 120) { filas[fila] = [...v]; estilos[fila] = [...e]; } }, 100, true);
  lector.agregar(xml);
  const r: DatosOcupacionHoja = { tabla1: new Map(), tabla2: new Map() };
  const cifra = (v: ValorCeldaHoja | undefined) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
  for (let f = 1; f < filas.length; f++) {
    const fila = filas[f];
    if (!fila) continue;
    // Cada «CD» de la fila empieza una tabla, que llega hasta el siguiente «CD» (o al final).
    const inicios = fila.flatMap((x, c) => (normal(x) === 'cd' ? [c] : []));
    inicios.forEach((c0, k) => {
      const titulos = fila.slice(c0, inicios[k + 1] ?? fila.length).map(normal);
      const col = (nombre: string) => { const i = titulos.indexOf(nombre); return i < 0 ? -1 : c0 + i; };
      const esSegunda = col('descarga t1') >= 0;
      const esPrimera = !esSegunda && col('inventarios') >= 0;
      if (!esPrimera && !esSegunda) return;
      const ultimaPreventa = titulos.lastIndexOf('preventa');
      const [cInv, cPre] = [col('inventarios'), ultimaPreventa < 0 ? -1 : c0 + ultimaPreventa];
      const [cPiso, cCal, cCon, cD1, cHl, cD2, cNs, cNsd, cCap] = ['pt piso', 'calidad', 'concepto', 'descarga t1', 'hl', 'descarga t1 d+1', 'no show', 'no show tms d+1', 'capacidad'].map(col);
      const en = (v: readonly ValorCeldaHoja[], c: number) => (c >= 0 ? cifra(v[c]) : null);
      for (let g = f + 1; g < filas.length; g++) {
        const v = filas[g];
        const cd = typeof v?.[c0] === 'string' ? normal(v[c0]) : '';
        if (!cd || cd === 'regional' || cd === 'cd') break;
        if (esPrimera) { const inv = en(v, cInv); r.tabla1.set(cd, { inventario: inv === null ? null : Math.floor(inv), preventa: en(v, cPre) }); }
        if (esSegunda) {
          // La fecha del último inventario va en la columna de al lado de No Show TMS D+1 (en el Excel, sin título).
          const inv = cNsd >= 0 ? en(v, cNsd + 1) : null;
          const concepto = cCon >= 0 && v[cCon] !== null && v[cCon] !== undefined ? String(v[cCon]).trim() : '';
          const color = (fondo?.(estilos[g]?.[c0] ?? 0) ?? '').replace('*', '');
          // Su capacidad también se pega a mano: puede no ser la de la primera tabla (que la busca en Capacidades País).
          r.tabla2.set(cd, {
            piso: en(v, cPiso), calidad: en(v, cCal), concepto, descargaT1: en(v, cD1), hl: en(v, cHl), preventa: en(v, cPre),
            descargaT1D1: en(v, cD2), noShow: en(v, cNs), noShowD1: en(v, cNsd), inventario: inv === null || inv < 1 ? null : Math.floor(inv), capacidad: en(v, cCap),
            resaltada: color !== '' && color !== 'FFFFFF',
          });
        }
      }
    });
  }
  return r;
}

async function leerReporte(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>, alAvance?: (f: number) => void): Promise<LecturaExcelInventario> {
  const ocupacion = hojas.get('ocupacion');
  const estilosXml = partes.get('xl/styles.xml');
  const [{ def, registros }, textos, xml, cachePlantas, estilos] = await Promise.all([
    cacheInventario(archivo, partes),
    compartidos(archivo, partes),
    ocupacion ? textoEntrada(archivo, ocupacion) : Promise.resolve(null),
    cacheDeHoja(archivo, partes, hojas.get('plantas')),
    estilosXml ? textoEntrada(archivo, estilosXml) : Promise.resolve(null),
  ]);
  // La hoja Plantas usa otra caché (la de las plantas); si es la misma del inventario no hay nada más que leer.
  const plantas = cachePlantas && cachePlantas.registros.nombre !== registros.nombre ? cachePlantas : null;
  const total = registros.tamano + (plantas?.registros.tamano ?? 0);
  const caps = xml ? capacidadesDeHoja(xml, textos) : new Map<string, number>();
  const datosHoja = xml ? datosOcupacionReporte(xml, textos, estilos ? formatosLibro(estilos) : undefined) : null;
  const armador = armadorInventario(def, caps);
  const lector = new LectorRegistrosCache(def, armador.agregar);
  let ultimo = 0;
  const avisar = (leidos: number) => { const fraccion = total ? leidos / total : 0; if (alAvance && fraccion - ultimo >= 0.01) { ultimo = fraccion; alAvance(Math.min(1, fraccion)); } };
  await recorrerTexto(archivo, registros, (trozo, leidos) => { lector.agregar(trozo); avisar(leidos); });
  const lectura = armador.terminar();
  // Filas del 3.1: sus Tránsitos, TMS y FRC se quedan como en el Excel (ver ColumnasInventario.deExcel).
  lectura.columnas.deExcel = lectura.columnas.fecha.map(() => 1);
  let lecturaPlantas: LecturaInventario | null = null;
  if (plantas) {
    const armadorPlantas = armadorInventario(plantas.def, new Map(), false);
    const lectorPlantas = new LectorRegistrosCache(plantas.def, armadorPlantas.agregar);
    await recorrerTexto(archivo, plantas.registros, (trozo, leidos) => { lectorPlantas.agregar(trozo); avisar(registros.tamano + leidos); });
    try { lecturaPlantas = armadorPlantas.terminar(); } catch { lecturaPlantas = null; }
  }
  if (datosHoja) {
    const { columnas } = lectura;
    columnas.inventarioFiscal = columnas.cd.map(i => datosHoja.tabla1.get(normal(columnas.cds[i]))?.inventario ?? null);
    columnas.preventaRegional = columnas.cd.map(i => datosHoja.tabla1.get(normal(columnas.cds[i]))?.preventa ?? null);
    // La segunda tabla es la del día del reporte: va en las filas del último día del archivo.
    if (datosHoja.tabla2.size) {
      const de = (i: number) => (columnas.fecha[i] === lectura.hasta ? datosHoja.tabla2.get(normal(columnas.cds[columnas.cd[i]])) ?? null : null);
      columnas.hojaPiso = columnas.fecha.map((_, i) => de(i)?.piso ?? null);
      columnas.hojaDescargaT1 = columnas.fecha.map((_, i) => de(i)?.descargaT1 ?? null);
      columnas.hojaDescargaT1D1 = columnas.fecha.map((_, i) => de(i)?.descargaT1D1 ?? null);
      columnas.hojaNoShow = columnas.fecha.map((_, i) => de(i)?.noShow ?? null);
      columnas.hojaNoShowD1 = columnas.fecha.map((_, i) => de(i)?.noShowD1 ?? null);
      columnas.hojaInventario = columnas.fecha.map((_, i) => de(i)?.inventario ?? null);
      columnas.hojaCapacidad = columnas.fecha.map((_, i) => de(i)?.capacidad ?? null);
      columnas.hojaCalidad = columnas.fecha.map((_, i) => de(i)?.calidad ?? null);
      columnas.hojaHl = columnas.fecha.map((_, i) => de(i)?.hl ?? null);
      columnas.hojaPreventa = columnas.fecha.map((_, i) => de(i)?.preventa ?? null);
      columnas.hojaResaltada = columnas.fecha.map((_, i) => (de(i)?.resaltada ? 1 : null));
      // El Concepto es texto: va como índice en la lista (0: sin concepto).
      const conceptos = [''];
      columnas.hojaConcepto = columnas.fecha.map((_, i) => {
        const t = (de(i)?.concepto ?? '').slice(0, 200);
        let p = conceptos.indexOf(t);
        if (p < 0) { p = conceptos.length; conceptos.push(t); }
        return p;
      });
      columnas.hojaConceptos = conceptos;
    }
  }
  // Tránsitos por llave del archivo enlazado (hoja Llave TSO): en las filas del último día; la llave que no está, 0
  // (como el SI.ERROR(BUSCARV(…),0) del Excel).
  const transitosLlave = await transitosEnlazados(archivo, partes);
  if (transitosLlave.size) {
    const { columnas } = lectura;
    const materiales = columnas.materiales.map(m => m.slice(0, m.indexOf('|')));
    columnas.hojaTransitos = columnas.fecha.map((d, i) => (d === lectura.hasta ? transitosLlave.get(`${columnas.centros[columnas.centro[i]]}${materiales[columnas.material[i]]}`) ?? 0 : null));
  }
  return { ...lectura, origen: 'reporte', actualizado: def.actualizado, transitos: null, tablas: null, plantas: lecturaPlantas };
}

/** El inventario de las plantas del archivo «2.1. Plantas» (su hoja ZEXI, entera). */
export async function leerPlantasExcel(archivo: Blob, alAvance?: (fraccion: number) => void): Promise<LecturaInventario> {
  const partes = new Map((await entradasZip(archivo)).map(e => [e.nombre, e]));
  const hojas = await hojasDelLibro(archivo, partes);
  if (!hojas.has('zexi')) throw new Error('El archivo de plantas no trae la hoja ZEXI.');
  const { columnas, filas, desde, hasta, vacios, otrasRegionales, capacidades } = await leerDatosZexi(archivo, partes, hojas, alAvance, true);
  return { columnas, filas, desde, hasta, vacios, otrasRegionales, capacidades };
}

/** Lee el inventario del Excel. alAvance recibe la fracción leída (0 a 1). */
export async function leerExcelInventario(archivo: Blob, alAvance?: (fraccion: number) => void): Promise<LecturaExcelInventario> {
  const partes = new Map((await entradasZip(archivo)).map(e => [e.nombre, e]));
  if (!partes.has('xl/workbook.xml')) throw new Error('El archivo no es un Excel (.xlsx).');
  const hojas = await hojasDelLibro(archivo, partes);
  return hojas.has('zexi') ? leerDatosZexi(archivo, partes, hojas, alAvance) : leerReporte(archivo, partes, hojas, alAvance);
}

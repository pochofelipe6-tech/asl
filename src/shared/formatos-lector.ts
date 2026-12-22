// Lee un archivo de Carga de datos según su formato (ver formatos-carga.ts). Sirve en el navegador (inventario-worker)
// y en Node (pruebas y scripts).
import * as XLSX from 'xlsx';
import { EXCEL_CORTADO, bytesEntrada, entradasZip, recorrerTexto } from './zip.ts';
import type { EntradaZip } from './zip.ts';
import { LectorHoja } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';
import { compartidos, hojasDelLibro, leerExcelInventario, leerPlantasExcel } from './inventario-excel.ts';
import type { LecturaExcelInventario } from './inventario-excel.ts';
import type { LecturaInventario } from './inventario.ts';
import { COMPLEMENTOS, FORMATOS, esTablaJefa, identificarFormato, normal } from './formatos-carga.ts';
import type { FormatoPedido, LecturaComplemento, LecturaTablaJefa, TipoComplemento } from './formatos-carga.ts';
import { leerTablaJefa, ubicarPorContenido, ubicarTablasJefa } from './formato-tablas-jefa.ts';
import type { UbicacionTabla } from './formato-tablas-jefa.ts';
import { diaDeIso } from './t1.ts';
import { convertirFilasPlantas, lecturaPlantas, sonFilasPlantas } from './formato-plantas.ts';
import { convertirFilasTransitos, convertirListadoTransitos, esListadoTransitos, filasDeTexto, sonFilasTransitos } from './formato-transitos.ts';
import type { ConversionPlantas, ReferenciasPlantas } from './formato-plantas.ts';
import { esSapDePlantas, leerSap, ubicarSap, ubicarSapSinTitulos } from './formato-sap.ts';
import type { LecturaSap } from './formato-sap.ts';
import { HOJAS_BASE_DATOS, leerBaseDatos } from './base-datos.ts';
import { ACUMULADO_TMS, esAcumuladoTms, leerPlanTms, ubicarPlanTms } from './formato-tms.ts';
import type { LecturaBaseDatos } from './base-datos.ts';
import { leerVttp, ubicarVttp, viajesDeData } from './viajes.ts';
import type { FilaVttp, Viaje } from './viajes.ts';

export type LecturaFormato =
  /** El inventario de SAP (columnas A a J de la hoja ZEXI): las demás columnas se calculan al revisar (formato-sap.ts). */
  | { formato: 'sap'; sap: LecturaSap }
  /** El inventario de las plantas de SAP (archivo «ZEXI Plantas»): se arma el del 2.1 al revisar, con el día elegido. */
  | { formato: 'plantas_sap'; sap: LecturaSap }
  /** Base Datos: todas sus hojas (base-datos.ts). */
  | { formato: 'base_datos'; base: LecturaBaseDatos }
  | { formato: 'zexi' | 'reporte'; lectura: LecturaExcelInventario }
  /** Plantas: con conversion cuando el archivo llegó distinto al formato original y se convirtió. */
  | { formato: 'plantas'; lectura: LecturaInventario; conversion?: ConversionPlantas }
  /** En el «4. Tránsitos» de la jefa también sus hojas DATA (los viajes) y VTTP (entrega → transporte). */
  | { formato: TipoComplemento; complemento: LecturaComplemento; data?: Viaje[]; vttp?: FilaVttp[] }
  /** Las tablas de la jefa que trae el archivo (ZLTIC, TMS CD, TMS Plantas, FRC Semanal): una o varias. Del Tran, también sus viajes. */
  | { formato: 'tablas_jefa'; tablas: LecturaTablaJefa[]; datosRegional?: readonly (readonly ValorCelda[])[]; viajes?: Viaje[] }
  /** El VTTP de SAP (o una hoja con Entrega, Sec. y Transporte): el transporte de cada entrega. */
  | { formato: 'vttp'; vttp: FilaVttp[] };


const NO_RECONOCIDO = `No reconozco este archivo. Carga de datos recibe estos formatos: ${FORMATOS.map(f => `«${f.archivo}»`).join(', ')}.`;

export interface OpcionesLectura {
  /** El formato del botón con que se subió (si el archivo no se reconoce por sus hojas, se intenta con ese). */
  pedido?: FormatoPedido | null;
  /** Lo ya guardado, para completar los datos que le falten al archivo de Plantas (se pide solo si hace falta). */
  referencias?: () => Promise<ReferenciasPlantas | null>;
  /** Día de referencia para ubicar las semanas de FRC Semanal (que no traen año); por defecto, hoy. */
  hoy?: number;
}

/** Lee el archivo según su formato. alAvance recibe la fracción leída (0 a 1). */
export async function leerFormatoCarga(archivo: Blob, nombreArchivo: string, alAvance?: (fraccion: number) => void, opciones: OpcionesLectura = {}): Promise<LecturaFormato> {
  // Los listados de SAP se guardan como texto (con tabulaciones, «|» o «;») aunque digan .XLS, como HTML o como Excel
  // viejo (.xls): no son un Excel (ZIP). Se pasan a filas y se reconoce el listado de tránsitos o el inventario de SAP.
  const zip = await entradasZip(archivo).catch((error: Error) => { if (error.message === EXCEL_CORTADO) throw error; return null; });
  // Excel binario (.xlsb): así llega el plan TMS del correo, de donde salen TMS CD y TMS Plantas.
  const libroBinario = zip?.find(e => e.nombre === 'xl/workbook.bin');
  if (libroBinario) return leerXlsb(archivo, libroBinario, zip ?? [], nombreArchivo, opciones, alAvance);
  if (!zip || !zip.some(e => e.nombre === 'xl/workbook.xml')) {
    const datos = await archivo.arrayBuffer();
    const filas: ValorCelda[][] = esXlsOHtml(datos) ? filasConXlsx(datos) : filasDeTexto(datos);
    alAvance?.(1);
    if (esListadoTransitos(filas)) return zlticDeListado(convertirListadoTransitos(filas, (await opciones.referencias?.().catch(() => null)) ?? null));
    const v = ubicarVttp(filas);
    if (v) return vttpLeido(leerVttp(filas, v));
    const u = ubicarSap(filas) ?? (opciones.pedido === 'sap' ? ubicarSapSinTitulos(filas) : null);
    if (u) {
      const sap = leerSap(filas, u);
      if (sap.filas.length) return sapLeido(sap);
      throw new Error('El archivo tiene los títulos de SAP (Material, Ce., Alm., Libre Util, UM…) pero ninguna fila con material y centro.');
    }
    // Un Excel 97-2003 (.xls) que no es un listado de SAP (Base Datos, 4. Tránsitos, Capacidades, las tablas…): se pasa a
    // .xlsx y se lee como cualquier Excel.
    if (esXlsBinario(datos)) return leerFormatoCarga(await comoXlsx(archivo, '.xls'), nombreArchivo, despuesDeConvertir(alAvance), opciones);
    throw new Error(`El archivo no es un Excel (.xlsx, .xlsm, .xls o .xlsb) ni un listado de SAP que la app conozca. ${NO_RECONOCIDO}`);
  }
  const partes = new Map(zip.map(e => [e.nombre, e]));
  const hojas = await hojasDelLibro(archivo, partes);
  if (HOJAS_BASE_DATOS.every(h => hojas.has(h))) return { formato: 'base_datos', base: await leerBaseDatos(archivo, partes, alAvance) };
  // El plan TMS guardado como .xlsx (hoja Data TMS).
  const dataTms = hojas.get('data tms');
  if (dataTms) {
    if (esAcumuladoTms(hojas.keys())) throw new Error(ACUMULADO_TMS);
    return planTmsLeido(await todasLasFilas(archivo, partes, dataTms, COLUMNAS_PLAN_TMS, alAvance), opciones);
  }
  const formato = identificarFormato(new Set(hojas.keys()), nombreArchivo);
  // Lo de SAP (columnas A a J de la hoja ZEXI, sin las calculadas): por sus títulos o, sin títulos, si las filas solo
  // traen esas columnas. Puede venir en una hoja «ZEXI» sin la hoja Tránsitos (lo que si no se leería como el 2.1).
  if (formato === null || formato === 'plantas') {
    const hoja = hojas.get('zexi') ?? [...hojas.values()][0];
    const muestra = hoja ? await primerasFilas(archivo, partes, hoja) : [];
    const u = ubicarSap(muestra) ?? ubicarSapSinTitulos(muestra);
    if (hoja && u) {
      const sap = leerSap(await todasLasFilas(archivo, partes, hoja, Math.max(...Object.values(u.col)) + 1, alAvance), u);
      if (!sap.filas.length) throw new Error('El archivo tiene los títulos de SAP (Material, Ce., Alm., Libre Util, UM…) pero ninguna fila con material y centro.');
      return sapLeido(sap);
    }
  }
  // El 2.1 en su formato original (hoja ZEXI con títulos) se lee tal cual; si llega distinto, se convierte.
  const plantas = async (): Promise<LecturaFormato> => {
    try {
      return { formato: 'plantas', lectura: await leerPlantasExcel(archivo, alAvance) };
    } catch {
      return plantasConvertidas(archivo, partes, hojas.get('zexi') ?? [...hojas.values()][0], opciones, alAvance);
    }
  };
  if (formato === 'plantas') return plantas();
  if (formato === 'zexi') {
    try {
      return { formato, lectura: await leerExcelInventario(archivo, alAvance) };
    } catch (error) {
      // Un archivo de plantas con otro nombre y con hoja Tránsitos: su hoja ZEXI no trae la Regional Norte.
      if (!/Regional Norte/.test((error as Error).message)) throw error;
      return plantas();
    }
  }
  if (formato) {
    const c = COMPLEMENTOS[formato];
    const parte = hojas.get(normal(c.hoja))!;
    const complemento = await leerComplemento(archivo, partes, parte, formato, alAvance);
    if (formato !== 'transitos_llave') return { formato, complemento };
    // El «4. Tránsitos»: su hoja DATA (los viajes, con los que ella mantiene a mano) y su hoja VTTP.
    const data = hojas.get('data'), vttp = hojas.get('vttp');
    const viajes = data ? viajesDeData(await todasLasFilas(archivo, partes, data, 30)) : [];
    const filasVttp = vttp ? await todasLasFilas(archivo, partes, vttp, 20) : [];
    const u = ubicarVttp(filasVttp);
    return { formato, complemento, data: viajes.length ? viajes : undefined, vttp: u ? leerVttp(filasVttp, u) : undefined };
  }
  // Sin hojas conocidas: las tablas de la jefa (por los títulos de sus columnas), el archivo de Plantas como llega (sin
  // títulos, en «Hoja1»…), o el reporte «3.1» (su tabla dinámica del inventario), que también se puede subir.
  // Lo mismo con la hoja DATA del archivo de tránsitos (un viaje por fila): se convierte al resumen Llave → Total HL.
  const tablas = await tablasJefa(archivo, partes, hojas, opciones, alAvance);
  if (tablas) return { formato: 'tablas_jefa', tablas };
  const primera = [...hojas.values()][0];
  const muestra = primera ? await primerasFilas(archivo, partes, primera) : [];
  // El VTTP bajado de SAP a Excel (Entrega, Sec., Transporte).
  const uVttp = ubicarVttp(muestra);
  if (primera && uVttp) return vttpLeido(leerVttp(await todasLasFilas(archivo, partes, primera, Math.max(uVttp.entrega, uVttp.transporte, uVttp.sec) + 1, alAvance), uVttp));
  if (primera && (sonFilasTransitos(muestra) || esListadoTransitos(muestra))) return transitosConvertidos(archivo, partes, primera, opciones, alAvance);
  if (primera && (opciones.pedido === 'plantas' || sonFilasPlantas(muestra))) return plantasConvertidas(archivo, partes, primera, opciones, alAvance);
  // Una tabla de la jefa sin títulos: se reconoce por el contenido, solo si se subió con su botón.
  const pedido = opciones.pedido;
  if (primera && pedido && esTablaJefa(pedido)) {
    const u = ubicarPorContenido(muestra, pedido);
    if (u) {
      const l = leerTablaJefa(await todasLasFilas(archivo, partes, primera, columnasDe([u]), alAvance), u, diaReferencia(opciones), false);
      if (l.dia.length) return { formato: 'tablas_jefa', tablas: [l] };
    }
  }
  try {
    return { formato: 'reporte', lectura: await leerExcelInventario(archivo, alAvance) };
  } catch {
    throw new Error(NO_RECONOCIDO);
  }
}

async function leerComplemento(archivo: Blob, partes: Map<string, EntradaZip>, parte: EntradaZip, tipo: TipoComplemento, alAvance?: (f: number) => void): Promise<LecturaComplemento> {
  const c = COMPLEMENTOS[tipo];
  const textos = await compartidos(archivo, partes);
  const vistas = new Set<string>();
  const r: LecturaComplemento = { valores: [], titulo: '', repetidas: 0, fechaArchivo: null, canal: null };
  const lector = new LectorHoja(textos, (_fila, v: readonly ValorCelda[]) => {
    const clave = v[c.clave], valor = v[c.valor];
    const k = normal(clave);
    if (!k) return;
    // La fila de títulos (CD / Llave) da el nombre de la columna del valor.
    if ((k === 'cd' || k === 'llave') && !r.titulo) { r.titulo = typeof valor === 'string' ? valor.trim() : ''; return; }
    if (tipo === 'preventa_cd') {
      if (k === 'fecha' && r.fechaArchivo === null && typeof v[2] === 'number') r.fechaArchivo = Math.floor(v[2]);
      if (k === 'canal' && r.canal === null) r.canal = String(v[2] ?? '').trim();
    }
    if (typeof valor !== 'number' || !Number.isFinite(valor)) return;
    if (vistas.has(k)) { r.repetidas++; return; }
    vistas.add(k);
    r.valores.push({ clave: String(clave).trim(), valor: tipo === 'inventario_fiscal' ? Math.floor(valor) : valor });
  }, Math.max(c.clave, c.valor, 2) + 1);
  await recorrerTexto(archivo, parte, (trozo, leidos) => { lector.agregar(trozo); alAvance?.(Math.min(1, leidos / Math.max(1, parte.tamano))); });
  if (!r.valores.length) throw new Error(`La hoja «${c.hoja}» del archivo «${c.archivo}» no trae datos en las columnas ${c.columnas}.`);
  return r;
}

/** El inventario de SAP: el de la Regional (hoja ZEXI) o, si solo trae plantas, el de las plantas (2.1). */
const sapLeido = (sap: LecturaSap): LecturaFormato => (esSapDePlantas(sap) ? { formato: 'plantas_sap', sap } : { formato: 'sap', sap });

/**
 * El listado de SAP de tránsitos (archivo «Tran», transacción ZLTIC) es la tabla ZLTIC de la hoja Tránsitos: la llave
 * (Ce. destino + material) con sus HL en tránsito. No trae el día del ZLTIC: se elige al revisar.
 */
function zlticDeListado(c: LecturaComplemento): LecturaFormato {
  if (!c.valores.length) throw new Error('El listado de tránsitos de SAP no trae viajes (material, cantidad y destino).');
  const dia = c.conversion?.fechaListado ?? 0;
  const tabla: LecturaTablaJefa = {
    tipo: 'zltic', dia: c.valores.map(() => dia), clave: c.valores.map(x => x.clave), valor: c.valores.map(x => x.valor),
    repetidas: 0, descartadas: c.conversion?.descartadas ?? 0, enCero: 0, conTitulos: true, listado: c.conversion,
  };
  return { formato: 'tablas_jefa', tablas: [tabla], viajes: c.viajes };
}

function vttpLeido(filas: FilaVttp[]): LecturaFormato {
  if (!filas.length) throw new Error('El VTTP no trae filas con entrega y transporte.');
  return { formato: 'vttp', vttp: filas };
}

/** Hasta qué columna se lee la hoja Data TMS del plan (la última que se usa, Region, es la BI). */
const COLUMNAS_PLAN_TMS = 80;
const PLAN_DEL_CORREO = 'Sube el plan del día que llega por correo: asunto «Programa de Carga Cerveza T1 dd de <Mes> aaaa», adjunto «TMS Shipment Plan T1 dd de <Mes>.xlsb».';

/**
 * Un Excel binario (.xlsb). Así llega el plan TMS del correo: se lee solo su hoja Data TMS (con SheetJS, que abre el
 * libro entero; el plan pesa unos 10 MB). Los nombres de las hojas se sacan antes del libro (xl/workbook.bin) para no
 * abrir de más el acumulado «TMS H2 2026» (más de 100 MB) si lo suben por error. Cualquier otro .xlsb se pasa a .xlsx.
 */
async function leerXlsb(archivo: Blob, libro: EntradaZip, partes: readonly EntradaZip[], nombreArchivo: string, opciones: OpcionesLectura, alAvance?: (f: number) => void): Promise<LecturaFormato> {
  const hojas = nombresHojasXlsb(await bytesEntrada(archivo, libro));
  const dataTms = hojas.find(h => normal(h) === 'data tms');
  // Otro libro guardado como .xlsb (Base Datos, 4. Tránsitos, ZEXI…): se pasa a .xlsx y se lee como cualquier Excel.
  if (!dataTms) {
    const pesoHojas = partes.filter(e => /^xl\/worksheets\/[^/]+\.bin$/.test(e.nombre)).reduce((t, e) => t + e.tamano, 0);
    return leerFormatoCarga(await comoXlsx(archivo, '.xlsb', pesoHojas), nombreArchivo, despuesDeConvertir(alAvance), opciones);
  }
  if (esAcumuladoTms(hojas)) throw new Error(ACUMULADO_TMS);
  if (archivo.size > 60e6) throw new Error(`El archivo pesa ${Math.round(archivo.size / 1e6)} MB, mucho más que el plan TMS del día (unos 10 MB): parece el libro acumulado del TMS. ${PLAN_DEL_CORREO}`);
  alAvance?.(0.05);
  const leido = XLSX.read(new Uint8Array(await archivo.arrayBuffer()), { type: 'array', sheets: [dataTms], dense: true, cellDates: false, cellFormula: false, cellHTML: false, cellText: false, cellStyles: false });
  alAvance?.(0.8);
  const hoja = leido.Sheets[dataTms];
  if (!hoja) throw new Error('No se pudo leer la hoja Data TMS del plan.');
  const filas = XLSX.utils.sheet_to_json<ValorCelda[]>(hoja, { header: 1, raw: true, defval: null, blankrows: false });
  alAvance?.(1);
  return planTmsLeido(filas, opciones);
}

/**
 * Los nombres de las hojas de un .xlsb, en orden: los registros BrtBundleSh (tipo 156) de xl/workbook.bin. Cada
 * registro empieza con su tipo y su largo en bytes (de a 7 bits); el nombre es el segundo texto del registro (UTF-16).
 */
function nombresHojasXlsb(b: Uint8Array): string[] {
  const nombres: string[] = [];
  const vista = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const utf16 = new TextDecoder('utf-16le');
  let p = 0;
  const numero = (bytes: number) => {
    let v = 0;
    for (let i = 0; i < bytes && p < b.length; i++) { const x = b[p++]; v += (x & 0x7f) * 2 ** (7 * i); if (!(x & 0x80)) break; }
    return v;
  };
  while (p < b.length) {
    const tipo = numero(2), largo = numero(4), fin = p + largo;
    if (fin > b.length) break;
    if (tipo === 156 && largo >= 16) {
      let q = p + 8;
      const rel = vista.getUint32(q, true);
      q += 4 + (rel === 0xffffffff ? 0 : rel * 2);
      if (q + 4 <= fin) {
        const n = vista.getUint32(q, true);
        if (q + 4 + n * 2 <= fin) nombres.push(utf16.decode(b.subarray(q + 4, q + 4 + n * 2)));
      }
    }
    p = fin;
  }
  return nombres;
}

/** TMS CD y TMS Plantas del plan TMS (formato-tms.ts), con la regional de cada CD según Base Datos. */
async function planTmsLeido(filas: readonly (readonly ValorCelda[])[], opciones: OpcionesLectura): Promise<LecturaFormato> {
  const u = ubicarPlanTms(filas);
  if (!u) throw new Error('La hoja Data TMS no trae los títulos del plan TMS (Shipment Origin Location ID, Shipment Destination Location ID, SKU, Fecha, HL, TIPO…).');
  // El acumulado guardado de otra forma: muchos días en la columna Fecha (el plan trae su día y retornos de 1 o 2 días más).
  const dias = new Set<number>();
  for (let r = u.titulos + 1; r < filas.length && dias.size <= 10; r++) { const f = filas[r][u.col.fecha]; if (typeof f === 'number' && Number.isFinite(f)) dias.add(Math.floor(f)); }
  if (dias.size > 10) throw new Error(`La hoja Data TMS trae viajes de muchos días: no es el plan de un día. ${PLAN_DEL_CORREO}`);
  const referencias = (await opciones.referencias?.().catch(() => null)) ?? null;
  const tablas = leerPlanTms(filas, u, referencias);
  if (!tablas.length) throw new Error('El plan TMS no trae renglones de producto terminado (TIPO = PT) con origen, destino y SKU: no hay TMS CD ni TMS Plantas que montar.');
  return { formato: 'tablas_jefa', tablas };
}

/**
 * Hasta este tamaño de hojas (sin comprimir) un .xls o un .xlsb se pasa a .xlsx en el navegador: SheetJS arma el libro
 * entero en memoria y al escribirlo usa decenas de veces eso (el plan TMS del correo, 54 MB de hojas, pasó de 2,8 GB).
 */
const MAX_CONVERTIR = 10e6;
const GUARDAR_XLSX = 'Ábrelo en Excel, guárdalo como «Libro de Excel (.xlsx)» y súbelo de nuevo.';
/** Excel 97-2003 de verdad (archivo OLE2), no el texto ni el HTML que SAP guarda con extensión .XLS. */
const esXlsBinario = (d: ArrayBuffer) => { const b = new Uint8Array(d, 0, Math.min(4, d.byteLength)); return b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0; };
/** El avance de la lectura después de convertir: la conversión cuenta como la primera mitad. */
const despuesDeConvertir = (alAvance?: (f: number) => void) => (alAvance ? (f: number) => alAvance(0.5 + f / 2) : undefined);
/**
 * Un .xls o un .xlsb pasado a .xlsx en memoria con SheetJS, para leerlo con lo mismo que un .xlsx: valores y formatos
 * de número, sin colores ni tablas dinámicas (SheetJS no los escribe: el 3.1 y TD Unidades del 1.1 solo se leen de un
 * .xlsx o .xlsm). Sin comprimir: solo se usa aquí y así sale más rápido.
 */
async function comoXlsx(archivo: Blob, tipo: '.xls' | '.xlsb', pesoHojas = archivo.size): Promise<Blob> {
  if (pesoHojas > MAX_CONVERTIR) throw new Error(`Este Excel ${tipo} es muy grande para abrirlo en el navegador (${Math.round(pesoHojas / 1e6)} MB de datos). ${GUARDAR_XLSX}`);
  const datos = new Uint8Array(await archivo.arrayBuffer());
  const xlsx = (() => {
    try {
      const libro = XLSX.read(datos, { type: 'array', cellNF: true, cellFormula: false, cellHTML: false, cellText: false, cellStyles: false, cellDates: false });
      return XLSX.write(libro, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    } catch { return null; }
  })();
  if (!xlsx) throw new Error(`No se pudo abrir este Excel ${tipo} (¿tiene contraseña o está dañado?). ${GUARDAR_XLSX}`);
  return new Blob([xlsx]);
}

/** Excel viejo (.xls binario) o una tabla HTML guardada como .xls (así exporta SAP a veces). */
function esXlsOHtml(datos: ArrayBuffer): boolean {
  const b = new Uint8Array(datos.slice(0, 2048));
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return true;
  const inicio = new TextDecoder('latin1').decode(b).replace(/^﻿/, '').trimStart().toLowerCase();
  return inicio.startsWith('<') || inicio.startsWith('mime-version') || inicio.includes('<table');
}
/** Las filas de la hoja con más datos, como textos (sin adivinar números: se leen después con el separador del archivo). */
function filasConXlsx(datos: ArrayBuffer): ValorCelda[][] {
  let libro: XLSX.WorkBook;
  try {
    libro = XLSX.read(new Uint8Array(datos), { type: 'array', raw: true, cellDates: false, dense: true });
  } catch (error) {
    // Un archivo OLE2 que SheetJS no abre (un .xls dañado, o un Excel con contraseña): el aviso en español, no el suyo.
    if (esXlsBinario(datos)) throw new Error(`No se pudo abrir este Excel (¿tiene contraseña o está dañado?). ${GUARDAR_XLSX}`);
    throw error;
  }
  let mejor: ValorCelda[][] = [];
  for (const nombre of libro.SheetNames) {
    const filas = XLSX.utils.sheet_to_json<ValorCelda[]>(libro.Sheets[nombre], { header: 1, raw: true, defval: null, blankrows: false });
    if (filas.length > mejor.length) mejor = filas;
  }
  return mejor;
}

/** Las primeras filas de una hoja (para reconocer el formato por su contenido). */
async function primerasFilas(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip): Promise<ValorCelda[][]> {
  const textos = await compartidos(archivo, partes);
  const filas: ValorCelda[][] = [];
  const lector = new LectorHoja(textos, (_n, v) => { if (filas.length < 40) filas.push([...v]); }, 60);
  await recorrerTexto(archivo, hoja, t => { if (filas.length < 40) lector.agregar(t); });
  return filas;
}

/** Todas las filas de una hoja (hasta la columna «columnas»). */
async function todasLasFilas(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip, columnas: number, alAvance?: (f: number) => void): Promise<ValorCelda[][]> {
  const textos = await compartidos(archivo, partes);
  const filas: ValorCelda[][] = [];
  const lector = new LectorHoja(textos, (_n, v) => filas.push([...v]), columnas);
  await recorrerTexto(archivo, hoja, (t, leidos) => { lector.agregar(t); alAvance?.(Math.min(1, leidos / Math.max(1, hoja.tamano))); });
  return filas;
}

const columnasDe = (u: readonly UbicacionTabla[]) => Math.max(...u.flatMap(x => [x.periodo, x.llave, x.valor])) + 1;
const diaReferencia = (o: OpcionesLectura) => o.hoy ?? diaDeIso(new Date().toISOString().slice(0, 10));

/**
 * Las tablas de la jefa del archivo, por los títulos de sus columnas, en cualquiera de sus hojas (en un libro grande,
 * solo en la primera, para no leerlo entero). Si una tabla sale en dos hojas, vale la primera.
 */
async function tablasJefa(archivo: Blob, partes: Map<string, EntradaZip>, hojas: Map<string, EntradaZip>, opciones: OpcionesLectura, alAvance?: (f: number) => void): Promise<LecturaTablaJefa[] | null> {
  const lista = [...hojas.values()];
  const revisar = lista.reduce((t, h) => t + h.tamano, 0) <= 60e6 ? lista.slice(0, 12) : lista.slice(0, 1);
  const halladas: LecturaTablaJefa[] = [];
  for (const hoja of revisar) {
    const ubicadas = ubicarTablasJefa(await primerasFilas(archivo, partes, hoja)).filter(u => !halladas.some(l => l.tipo === u.tipo));
    if (!ubicadas.length) continue;
    const filas = await todasLasFilas(archivo, partes, hoja, columnasDe(ubicadas), alAvance);
    for (const u of ubicadas) { const l = leerTablaJefa(filas, u, diaReferencia(opciones), true); if (l.dia.length) halladas.push(l); }
  }
  return halladas.length ? halladas : null;
}

/** El archivo de Plantas como llega, convertido al formato original (formato-plantas.ts). */
async function plantasConvertidas(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip | undefined, opciones: OpcionesLectura, alAvance?: (f: number) => void): Promise<LecturaFormato> {
  if (!hoja) throw new Error('El archivo no tiene hojas.');
  const textos = await compartidos(archivo, partes);
  const filas: ValorCelda[][] = [];
  const lector = new LectorHoja(textos, (_n, v) => filas.push([...v]), 60);
  await recorrerTexto(archivo, hoja, (t, leidos) => { lector.agregar(t); alAvance?.(Math.min(1, leidos / Math.max(1, hoja.tamano))); });
  const referencias = (await opciones.referencias?.().catch(() => null)) ?? null;
  const { filas: convertidas, conversion } = convertirFilasPlantas(filas, referencias);
  if (!convertidas.length) throw new Error('El archivo no tiene registros con el formato de Plantas (Fecha, Material, Ce., CD, PT Piso…).');
  return { formato: 'plantas', lectura: lecturaPlantas(convertidas), conversion };
}

/** La hoja DATA del archivo de tránsitos, convertida al resumen que leía el 3.1 (formato-transitos.ts). */
async function transitosConvertidos(archivo: Blob, partes: Map<string, EntradaZip>, hoja: EntradaZip, opciones: OpcionesLectura, alAvance?: (f: number) => void): Promise<LecturaFormato> {
  const textos = await compartidos(archivo, partes);
  const filas: ValorCelda[][] = [];
  const lector = new LectorHoja(textos, (_n, v) => filas.push([...v]), 40);
  await recorrerTexto(archivo, hoja, (t, leidos) => { lector.agregar(t); alAvance?.(Math.min(1, leidos / Math.max(1, hoja.tamano))); });
  const referencias = (await opciones.referencias?.().catch(() => null)) ?? null;
  if (esListadoTransitos(filas)) return zlticDeListado(convertirListadoTransitos(filas, referencias));
  const complemento = convertirFilasTransitos(filas, referencias);
  if (!complemento.valores.length) throw new Error('El archivo no tiene viajes con el formato de tránsitos (llave, material, cantidad, Ce. destino…).');
  const conversion = complemento.conversion!;
  const zltic: LecturaTablaJefa = {
    tipo: 'zltic', dia: Array(complemento.valores.length).fill(0), clave: complemento.valores.map(x => x.clave), valor: complemento.valores.map(x => x.valor),
    repetidas: 0, descartadas: conversion.descartadas, enCero: 0, conTitulos: false,
    listado: { ...conversion, origen: 'data', fechaListado: null },
  };
  return { formato: 'tablas_jefa', tablas: [zltic], datosRegional: filas };
}

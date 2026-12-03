// Lee un archivo de Carga de datos según su formato (ver formatos-carga.ts). Sirve en el navegador (inventario-worker)
// y en Node (pruebas y scripts).
import { entradasZip, recorrerTexto } from './zip.ts';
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

export type LecturaFormato =
  | { formato: 'zexi' | 'reporte'; lectura: LecturaExcelInventario }
  /** Plantas: con conversion cuando el archivo llegó distinto al formato original y se convirtió. */
  | { formato: 'plantas'; lectura: LecturaInventario; conversion?: ConversionPlantas }
  | { formato: TipoComplemento; complemento: LecturaComplemento }
  /** Las tablas de la jefa que trae el archivo (ZLTIC, TMS CD, TMS Plantas, FRC Semanal): una o varias. */
  | { formato: 'tablas_jefa'; tablas: LecturaTablaJefa[] };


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
  // Los listados de SAP se guardan como texto con tabulaciones aunque digan .XLS: no son un Excel (ZIP).
  const zip = await entradasZip(archivo).catch(() => null);
  if (!zip || !zip.some(e => e.nombre === 'xl/workbook.xml')) {
    const filas = filasDeTexto(await archivo.arrayBuffer());
    if (esListadoTransitos(filas)) return { formato: 'transitos_llave', complemento: convertirListadoTransitos(filas, (await opciones.referencias?.().catch(() => null)) ?? null) };
    throw new Error(`El archivo no es un Excel (.xlsx) ni un listado de SAP que la app conozca. ${NO_RECONOCIDO}`);
  }
  const partes = new Map(zip.map(e => [e.nombre, e]));
  const hojas = await hojasDelLibro(archivo, partes);
  const formato = identificarFormato(new Set(hojas.keys()), nombreArchivo);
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
    return { formato, complemento: await leerComplemento(archivo, partes, parte, formato, alAvance) };
  }
  // Sin hojas conocidas: las tablas de la jefa (por los títulos de sus columnas), el archivo de Plantas como llega (sin
  // títulos, en «Hoja1»…), o el reporte «3.1» (su tabla dinámica del inventario), que también se puede subir.
  // Lo mismo con la hoja DATA del archivo de tránsitos (un viaje por fila): se convierte al resumen Llave → Total HL.
  const tablas = await tablasJefa(archivo, partes, hojas, opciones, alAvance);
  if (tablas) return { formato: 'tablas_jefa', tablas };
  const primera = [...hojas.values()][0];
  const muestra = primera ? await primerasFilas(archivo, partes, primera) : [];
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
  const complemento = esListadoTransitos(filas) ? convertirListadoTransitos(filas, referencias) : convertirFilasTransitos(filas, referencias);
  if (!complemento.valores.length) throw new Error('El archivo no tiene viajes con el formato de tránsitos (llave, material, cantidad, Ce. destino…).');
  return { formato: 'transitos_llave', complemento };
}

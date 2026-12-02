// Lee un archivo de Carga de datos según su formato (ver formatos-carga.ts). Sirve en el navegador (inventario-worker)
// y en Node (pruebas y scripts).
import { entradasZip, recorrerTexto } from './zip.ts';
import type { EntradaZip } from './zip.ts';
import { LectorHoja } from './hoja-xml.ts';
import type { ValorCelda } from './hoja-xml.ts';
import { compartidos, hojasDelLibro, leerExcelInventario, leerPlantasExcel } from './inventario-excel.ts';
import type { LecturaExcelInventario } from './inventario-excel.ts';
import type { LecturaInventario } from './inventario.ts';
import { COMPLEMENTOS, FORMATOS, identificarFormato, normal } from './formatos-carga.ts';
import type { LecturaComplemento, TipoComplemento } from './formatos-carga.ts';

export type LecturaFormato =
  | { formato: 'zexi' | 'reporte'; lectura: LecturaExcelInventario }
  | { formato: 'plantas'; lectura: LecturaInventario }
  | { formato: TipoComplemento; complemento: LecturaComplemento };


const NO_RECONOCIDO = `No reconozco este archivo. Carga de datos recibe estos formatos: ${FORMATOS.map(f => `«${f.archivo}»`).join(', ')}.`;

/** Lee el archivo según su formato. alAvance recibe la fracción leída (0 a 1). */
export async function leerFormatoCarga(archivo: Blob, nombreArchivo: string, alAvance?: (fraccion: number) => void): Promise<LecturaFormato> {
  const partes = new Map((await entradasZip(archivo)).map(e => [e.nombre, e]));
  if (!partes.has('xl/workbook.xml')) throw new Error('El archivo no es un Excel (.xlsx).');
  const hojas = await hojasDelLibro(archivo, partes);
  const formato = identificarFormato(new Set(hojas.keys()), nombreArchivo);
  if (formato === 'plantas') return { formato, lectura: await leerPlantasExcel(archivo, alAvance) };
  if (formato === 'zexi') {
    try {
      return { formato, lectura: await leerExcelInventario(archivo, alAvance) };
    } catch (error) {
      // Un archivo de plantas con otro nombre y con hoja Tránsitos: su hoja ZEXI no trae la Regional Norte.
      if (!/Regional Norte/.test((error as Error).message)) throw error;
      return { formato: 'plantas', lectura: await leerPlantasExcel(archivo, alAvance) };
    }
  }
  if (formato) {
    const c = COMPLEMENTOS[formato];
    const parte = hojas.get(normal(c.hoja))!;
    return { formato, complemento: await leerComplemento(archivo, partes, parte, formato, alAvance) };
  }
  // Sin hojas conocidas: el reporte «3.1» (su tabla dinámica del inventario), que también se puede subir.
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

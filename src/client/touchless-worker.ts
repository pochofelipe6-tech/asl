// Lee el «Operativa Touchless» fuera de la página (son unas 30.000 filas) y devuelve el total por semana, CD y categoría.
import * as XLSX from 'xlsx';
import { SIN_CABECERA_TOUCHLESS, leerTouchless } from '../shared/touchless';

self.onmessage = async (event: MessageEvent<File>) => {
  try {
    const buffer = await event.data.arrayBuffer();
    const nombres = XLSX.read(buffer, { bookSheets: true }).SheetNames;
    const libro = XLSX.read(buffer, { dense: true, sheets: nombres.includes('Detalle1') ? ['Detalle1'] : nombres, cellFormula: false, cellHTML: false, cellText: false });
    // Solo las hojas que se leyeron (con «sheets», SheetNames trae todas). Si una hoja sí tenía la cabecera del Touchless
    // pero falló por otra causa (p. ej. sin filas de la Regional Norte), se avisa esa causa y no la de «falta la hoja».
    let sinCabecera: Error | null = null, otraCausa: Error | null = null;
    for (const nombre of libro.SheetNames.filter(n => libro.Sheets[n])) {
      try {
        self.postMessage({ touchless: leerTouchless(XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[nombre], { header: 1, defval: null }), event.data.name) });
        return;
      } catch (error) {
        const e = error as Error;
        if (e.message === SIN_CABECERA_TOUCHLESS) sinCabecera ??= e; else otraCausa ??= e;
      }
    }
    throw otraCausa ?? sinCabecera ?? new Error('El archivo no tiene hojas.');
  } catch (error) { self.postMessage({ error: (error as Error).message }); }
};

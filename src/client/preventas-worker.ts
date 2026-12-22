import * as XLSX from 'xlsx';
import { COLUMNAS_PREVENTAS, MAX_PREVENTAS } from '../shared/preventas';
import { esBase, transformarBase } from '../shared/preventas-base';
import { completarDatosPreventas } from '../shared/preventas-completar';
import { numeroSap, separadorDecimal } from '../shared/numeros-sap';
import type { FilaPreventa } from '../shared/preventas';
import { mensajeSheetJs } from '../shared/hoja-sheetjs';

// Encabezado del archivo base: en la fila 1, como siempre. Si ninguna hoja lo tiene ahí, se busca en las primeras 30
// filas, y desde la columna B cuando la A está vacía (así lo deja SAP). Se conservan los números de fila del archivo.
function tablaBase(rows: unknown[][], buscar: boolean): unknown[][] | null {
  if (!buscar) return esBase(rows[0] ?? []) ? rows : null;
  for (let i = 0; i < Math.min(rows.length, 30); i++) {
    const c = String(rows[i]?.[0] ?? '').trim() === '' ? 1 : 0;
    if (esBase((rows[i] ?? []).slice(c))) return rows.map((r, j) => j === 0 ? rows[i].slice(c) : j <= i ? [] : (r ?? []).slice(c));
  }
  return null;
}

self.onmessage = async (event: MessageEvent<{file: File; fecha: string; referencias?: FilaPreventa[]}>) => {
  try {
    const crudo = await event.data.file.arrayBuffer();
    // El .XLS que guarda SAP («Hoja de cálculo») es texto UTF-16 con tabulaciones, y el SheetJS del navegador no trae
    // las tablas para leerlo: se decodifica aquí. Sus cifras («1,234.000» o «1.234,000», según el computador que
    // exporta) se leen con el separador decimal del archivo. Los libros de Excel se leen igual que siempre.
    const inicio = new Uint8Array(crudo, 0, Math.min(2, crudo.byteLength));
    const texto = inicio[0] === 0xff && inicio[1] === 0xfe;
    const buffer = texto ? new TextDecoder('utf-16le').decode(crudo) : crudo;
    const tipo = texto ? { type: 'string' as const, raw: true } : {};
    const nombres = XLSX.read(buffer, {...tipo, bookSheets: true}).SheetNames;
    if (!nombres.includes('Datos')) {
      const base = XLSX.read(buffer, {...tipo, dense: true, cellFormula: false, cellHTML: false, cellText: false});
      for (const buscar of [false, true]) for (const nombre of nombres) {
        let tabla = tablaBase(XLSX.utils.sheet_to_json<unknown[]>(base.Sheets[nombre], {header: 1, defval: null}), buscar);
        if (!tabla) continue;
        if (texto) {
          const decimal = separadorDecimal(tabla.slice(1).flatMap(r => r.slice(6, 14).map(v => String(v ?? ''))));
          tabla = tabla.map((r, j) => j === 0 ? r : r.map((v, k) => k >= 6 && k <= 13 && typeof v === 'string' ? numeroSap(v, decimal) ?? v : v));
        }
        self.postMessage(transformarBase(tabla, event.data.fecha, event.data.referencias)); return;
      }
      throw new Error('Selecciona el archivo base de 15 columnas o un Excel con la hoja Datos de 35 columnas.');
    }
    const libro = XLSX.read(buffer, { ...tipo, dense: true, sheets: ['Datos', 'SO', 'Fuentes'], cellFormula: false, cellHTML: false, cellText: false });
    const hoja = libro.Sheets.Datos as unknown as XLSX.CellObject[][];
    if (!hoja) throw new Error('El archivo debe incluir la hoja Datos.');
    for (let c = 0; c < 35; c++) if (String(hoja[0]?.[c]?.v ?? '').trim() !== COLUMNAS_PREVENTAS[c].trim()) throw new Error(`Columna ${c + 1}: se esperaba ${COLUMNAS_PREVENTAS[c]}. Usa la plantilla.`);
    const originales: unknown[][] = [];
    for (let i = 1; i < hoja.length; i++) {
      const row = hoja[i];
      if (!row || ![0, 2, 3, 4, 7, 13, 15].some(c => row[c]?.v !== undefined && row[c]?.v !== '')) continue;
      originales.push(Array.from({ length: 35 }, (_, c) => row[c]?.t === 'e' ? null : row[c]?.v ?? null));
      if (originales.length > MAX_PREVENTAS) throw new Error('Máximo 10.000 registros por archivo.');
    }
    if (!originales.length) throw new Error('La hoja Datos no contiene registros.');
    const fuentes = libro.Sheets.Fuentes ? XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets.Fuentes, { header: 1, defval: null }) : [];
    const filas = completarDatosPreventas(originales, fuentes, event.data.referencias);
    const so = libro.Sheets.SO as unknown as XLSX.CellObject[][] | undefined;
    const snapshot = [];
    if (so && typeof so[1]?.[1]?.v === 'number' && String(so[2]?.[0]?.v).includes('AGOTADOS')) {
      for (let r = 5; r < so.length; r++) {
        if (!/^\d+$/.test(String(so[r]?.[0]?.v ?? ''))) continue;
        for (let c = 2; c < 19; c++) {
          if (so[r][c]?.v === undefined || !so[4]?.[c]?.v) continue;
          snapshot.push({ fecha: so[1][1].v, material: String(so[r][0].v), descripcion: String(so[r][1]?.v ?? ''), cd: String(so[4][c].v), agotados: Number(so[r][c].v) });
        }
      }
    }
    self.postMessage({ filas, snapshot });
  } catch (error) { self.postMessage({ error: mensajeSheetJs(error) }); }
};

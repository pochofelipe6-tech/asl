// El archivo de tránsitos llega como la hoja DATA del «4. Tránsitos Regional Norte»: un viaje por fila, sin la fila de
// títulos, en «Hoja1», con textos con espacios, errores (#N/D) y los HL redondeados a entero (es una copia de lo que se
// ve). El reporte 3.1 no leía esa hoja sino su resumen (hoja «Tránsitos»: Llave → Total HL). Aquí se convierte a ese
// resumen: por cada llave (Ce. destino + Material) se suman los HL de sus viajes con todos sus decimales (Cantidad / Barr
// × HL por unidad; Barr = 30 para litros y 1 para unidades). Si a una fila le falta el HL por unidad, se saca de los cc (cc / 100000) o de lo ya guardado (CC del
// material).
// También llega el listado de SAP del que sale la hoja DATA («Listado de tránsitos intercompañías»: texto con
// tabulaciones guardado como .XLS, con encabezados de SAP, filas vacías y cantidades «86,400.000»). No trae HL: se
// calcula con el CC de cada material (de lo guardado o de la descripción: «330cc», «1.5L»), como el Excel: Cantidad ×
// CC / 100000 (en litros, Cantidad / 30 × CC / 100000; sin CC, litros / 100).
// Sirve en el navegador (inventario-worker) y en Node (pruebas).
import type { ValorCelda } from './hoja-xml.ts';
import type { LecturaComplemento, MaterialTransito } from './formatos-carga.ts';
import type { LecturaTablaJefa } from './formatos-carga.ts';
import type { ReferenciasPlantas } from './formato-plantas.ts';
import { numeroSap, separadorDecimal } from './numeros-sap.ts';
import { normalEntrega } from './viajes.ts';
import type { Viaje } from './viajes.ts';

/** Columnas de la hoja DATA que se usan (A, B, E, K, N, X, Y, AA). */
const COL = { llave: 0, material: 1, fecha: 4, cantidad: 10, destino: 13, um: 11, cc: 23, hlUnidad: 24, barr: 25, hl: 26 } as const;
const CENTRO = /^[A-Z]{2}\d{2}$/i;
const texto = (x: unknown) => String(x ?? '').replace(/\s+/g, ' ').trim();
const cifra = (x: unknown): number | null => {
  if (typeof x === 'number' && Number.isFinite(x)) return x;
  const t = texto(x);
  if (!t || t === '-' || t.startsWith('#')) return null;
  const n = Number(/^-?\d{1,3}(\.\d{3})*(,\d+)?$/.test(t) ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
};

/** ¿Es una fila de viaje de la hoja DATA? (la llave es el Ce. destino + el material, y trae cantidad). */
function esViaje(v: readonly ValorCelda[]): boolean {
  const destino = texto(v[COL.destino]), material = texto(v[COL.material]);
  return CENTRO.test(destino) && material !== '' && texto(v[COL.llave]).toUpperCase() === `${destino}${material}`.toUpperCase() && cifra(v[COL.cantidad]) !== null;
}

/** ¿Estas filas (las primeras de una hoja) son de la hoja DATA del archivo de tránsitos? */
export function sonFilasTransitos(primeras: readonly (readonly ValorCelda[])[]): boolean {
  return primeras.slice(0, 12).some(esViaje);
}

/** Convierte los viajes al resumen Llave → Total HL (en el orden en que aparece cada llave). */
export function convertirFilasTransitos(crudas: readonly (readonly ValorCelda[])[], refs: ReferenciasPlantas | null = null): LecturaComplemento {
  const totales = new Map<string, number>();
  const fechas = new Set<number>();
  const c: NonNullable<LecturaComplemento['conversion']> = { filas: 0, descartadas: 0, limpiadas: 0, redondeadas: 0, completadas: {}, sinFactor: 0, fechas: [], origen: 'data' };
  for (const v of crudas) {
    if (!esViaje(v)) { if (v.some(x => texto(x) !== '')) c.descartadas++; continue; }
    c.filas++;
    for (const x of v) if (typeof x === 'string' && (x !== x.trim() || /^\s*#/.test(x))) c.limpiadas++;
    const llave = texto(v[COL.llave]).toUpperCase();
    const cantidad = cifra(v[COL.cantidad]) ?? 0;
    let hlUnidad = cifra(v[COL.hlUnidad]);
    if (!(hlUnidad && hlUnidad > 0)) {
      const cc = cifra(v[COL.cc]);
      const guardado = refs?.materiales[texto(v[COL.material])]?.cc;
      if (cc && cc > 0) { hlUnidad = cc / 100000; c.completadas['HL por unidad (de los cc)'] = (c.completadas['HL por unidad (de los cc)'] ?? 0) + 1; }
      else if (guardado && guardado > 0) { hlUnidad = guardado / 100000; c.completadas['HL por unidad (de lo guardado)'] = (c.completadas['HL por unidad (de lo guardado)'] ?? 0) + 1; }
      else { hlUnidad = 0; c.sinFactor++; }
    }
    // DATA calcula Hectolitros = (Cantidad / Barr) × HL por unidad; Barr vale 30 cuando la UM es litros.
    const barr = cifra(v[COL.barr]) ?? (texto(v[COL.um]).toUpperCase() === 'L' ? 30 : 1);
    const hlCalculado = cantidad / (barr > 0 ? barr : 1) * hlUnidad;
    const hlArchivo = cifra(v[COL.hl]);
    const hl = hlArchivo ?? hlCalculado;
    if (hlArchivo !== null && Math.abs(hlArchivo - hlCalculado) > 1e-9 && Math.abs(hlArchivo - hlCalculado) <= 0.5 + 1e-9) c.redondeadas++;
    totales.set(llave, (totales.get(llave) ?? 0) + hl);
    const fecha = cifra(v[COL.fecha]);
    if (fecha && fecha > 20000 && fecha < 80000) fechas.add(Math.floor(fecha));
  }
  c.fechas = [...fechas].sort((a, b) => a - b);
  return {
    valores: [...totales].map(([clave, valor]) => ({ clave, valor })),
    titulo: 'Total HL (Cantidad × HL por unidad)',
    repetidas: 0, fechaArchivo: c.fechas.length === 1 ? c.fechas[0] : null, canal: null,
    conversion: c,
  };
}

// ---------- Listado de SAP («Listado de tránsitos intercompañías») ----------

/**
 * Las filas de un archivo de texto de SAP (lo guarda en UTF-16, UTF-8 o ANSI con extensión .XLS): separadas por
 * tabulación (lo normal), por «|» (la lista de SAP sin convertir) o por «;» (CSV).
 */
export function filasDeTexto(datos: ArrayBuffer): string[][] {
  const b = new Uint8Array(datos);
  const utf16 = (b[0] === 0xff && b[1] === 0xfe) || (b.length > 3 && b[1] === 0 && b[3] === 0);
  let textoArchivo = new TextDecoder(utf16 ? 'utf-16le' : 'utf-8').decode(b);
  // En ANSI (Windows-1252) «Costeñita» no se lee como UTF-8.
  if (!utf16 && textoArchivo.includes(String.fromCharCode(0xfffd))) textoArchivo = new TextDecoder('windows-1252').decode(b);
  if (textoArchivo.charCodeAt(0) === 0xfeff) textoArchivo = textoArchivo.slice(1);
  const lineas = textoArchivo.split(/\r?\n/);
  const muestra = lineas.slice(0, 80).join('\n');
  const cuantas = (c: string) => muestra.split(c).length - 1;
  if (!cuantas('\t') && cuantas('|') >= 10) {
    return lineas.map(l => { const p = l.split('|'); if (l.trim().startsWith('|')) p.shift(); if (l.trim().endsWith('|')) p.pop(); return p; });
  }
  if (!cuantas('\t') && cuantas(';') >= 10) return lineas.map(l => partirCsv(l, ';'));
  return lineas.map(l => l.split('\t'));
}
/** Una línea de CSV con comillas («"Poker; Lta"» es una sola celda). */
function partirCsv(linea: string, sep: string): string[] {
  const celdas: string[] = [];
  let actual = '', comillas = false;
  for (let i = 0; i < linea.length; i++) {
    const c = linea[i];
    if (c === '"') { if (comillas && linea[i + 1] === '"') { actual += '"'; i++; } else comillas = !comillas; continue; }
    if (c === sep && !comillas) { celdas.push(actual); actual = ''; continue; }
    actual += c;
  }
  celdas.push(actual);
  return celdas;
}

/** Posiciones de la fila de títulos del listado (MATERIAL, No ENTREGA, FECHA S.M., DESTINO, LOTE, CANTIDAD, UMB…). */
function titulosListado(filas: readonly (readonly ValorCelda[])[]): { fila: number; col: Record<string, number> } | null {
  for (let i = 0; i < Math.min(40, filas.length); i++) {
    const t = filas[i].map(x => texto(x).toLowerCase());
    if (!['material', 'no entrega', 'destino', 'cantidad'].every(n => t.includes(n))) continue;
    // DESTINO y ALM salen dos veces: el primer DESTINO es el cliente (IAV13) y el segundo el almacén destino; el primer
    // ALM es el centro origen (BA35) y el segundo el Ce. destino (AV13), como los pega la jefa en la hoja DATA.
    const todas = (n: string) => t.flatMap((x, k) => (x === n ? [k] : []));
    const [destino, almDest] = todas('destino'), [cdOrigen, cdDest] = todas('alm');
    return { fila: i, col: { material: t.indexOf('material'), descripcion: t.indexOf('descripcion'), entrega: t.indexOf('no entrega'), fecha: t.findIndex(x => /^fecha\s*s\s*[./]?\s*m\s*[./]?$/.test(x)), destino, lote: t.indexOf('lote'), cantidad: t.indexOf('cantidad'), um: t.indexOf('umb'),
      factura: t.indexOf('factura'), cdOrigen: cdOrigen ?? -1, almOrig: t.indexOf('origen'), pedido: t.indexOf('no pedido'), cdDest: cdDest ?? -1, almDest: almDest ?? -1, placa: t.indexOf('placa') } };
  }
  return null;
}

/** ¿Es el listado de SAP de tránsitos? */
export function esListadoTransitos(filas: readonly (readonly ValorCelda[])[]): boolean {
  return titulosListado(filas) !== null;
}

const FECHA_SAP = /^(\d{2})\.(\d{2})\.(\d{4})$/;
const diaSap = (x: unknown): number | null => {
  if (typeof x === 'number') return x > 20000 && x < 80000 ? Math.floor(x) : null;
  const m = texto(x).match(FECHA_SAP) ?? texto(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? Math.round(Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1])) / 86_400_000) + 25_569 : null;
};

/** Cantidad de SAP con el separador decimal del archivo: «86,400.000» o «6.912» (miles con punto). */
const cantidadSap = (x: unknown, decimal: ',' | '.' | null): number | null => {
  if (typeof x === 'number' && Number.isFinite(x)) return x;
  const t = texto(x);
  return /\d/.test(t) && /^-?[\d.,]+-?$/.test(t) ? numeroSap(t, decimal) : null;
};
/** CC de la descripción («Poker Lta 330cc X 6» → 330; «Pony Malta Pet 1.5LX 6» → 1500; «Barril 30L» → 30000). */
export function ccDeDescripcion(d: string): number | null {
  const cc = d.match(/(\d+(?:[.,]\d+)?)\s*cc/i);
  if (cc) return Number(cc[1].replace(',', '.'));
  // «1.5LX 6»: después de la L puede venir la X de la presentación.
  const l = d.match(/(\d+(?:[.,]\d+)?)\s*l(?![a-wyz])/i);
  return l ? Number(l[1].replace(',', '.')) * 1000 : null;
}

/** Las unidades con que se multiplica el CC: en litros (barriles), los litros ÷ 30 (Brr); si no, la cantidad. */
const unidadesTransito = (cantidad: number, um: string) => (um === 'L' ? cantidad / 30 : cantidad);
/** HL de una fila del listado: unidades × CC ÷ 100.000; sin CC, en litros, litros ÷ 100, y en unidades, 0. */
export function hlTransito(cantidad: number, um: string, cc: number | null): number {
  if (cc && cc > 0) return unidadesTransito(cantidad, um) * (cc / 100000);
  return um === 'L' ? cantidad / 100 : 0;
}

/**
 * Las llaves → HL del listado con el CC nuevo de los materiales que ahora lo tienen distinto (p. ej. recién registrados
 * en Base Datos): a cada llave se le cambian los HL que sumó el material por unidades × CC nuevo ÷ 100.000. Parte de
 * los valores de la conversión (valor, en el orden de clave). Devuelve los valores nuevos y el CC nuevo de cada
 * material que cambió.
 */
export function transitosConCc(clave: readonly string[], valor: readonly number[], materiales: readonly MaterialTransito[], ccDe: (material: string) => number | null): { valor: number[]; cambiados: Map<string, number> } {
  const nuevo = [...valor];
  const indice = new Map(clave.map((k, i) => [k, i]));
  const cambiados = new Map<string, number>();
  for (const m of materiales) {
    const cc = ccDe(m.material);
    if (!(cc && cc > 0) || cc === m.cc) continue;
    cambiados.set(m.material, cc);
    for (const [llave, unidades, hl] of m.llaves) {
      const i = indice.get(llave);
      if (i !== undefined) nuevo[i] += unidades * (cc / 100000) - hl;
    }
  }
  return { valor: nuevo, cambiados };
}

/**
 * Convierte el listado de SAP al resumen Llave → Total HL: la llave es el centro destino (DESTINO sin la «I»:
 * IAV29 → AV29) + el material; el HL, la cantidad × CC / 100000 (en litros, litros / 100). Las llaves van de mayor a
 * menor HL, como las pegaba la jefa en la tabla ZLTIC.
 */
export function convertirListadoTransitos(filas: readonly (readonly ValorCelda[])[], refs: ReferenciasPlantas | null = null): LecturaComplemento {
  const t = titulosListado(filas);
  if (!t) throw new Error('El archivo no es el listado de tránsitos de SAP.');
  const totales = new Map<string, number>();
  const fechas = new Set<number>();
  const c: NonNullable<LecturaComplemento['conversion']> = { filas: 0, descartadas: 0, limpiadas: 0, redondeadas: 0, completadas: {}, sinFactor: 0, fechas: [], origen: 'sap' };
  const completada = (dato: string) => { c.completadas[dato] = (c.completadas[dato] ?? 0) + 1; };
  // Cada fila como viaje (para la hoja DATA y los viajes que se mantienen): las que traen entrega.
  const viajes: Viaje[] = [];
  const celda = (v: readonly ValorCelda[], k: number) => (k >= 0 ? texto(v[k]) : '');
  // Cada material con lo que sumó en cada llave (para volver a calcularlo si se registra su CC en Base Datos).
  const materiales = new Map<string, MaterialTransito & { porLlave: Map<string, [number, number]> }>();
  // La fecha del listado (FECHA : 02.12.2026, arriba a la derecha).
  let fechaListado: number | null = null;
  for (const v of filas.slice(0, t.fila)) { const i = v.findIndex(x => /^fecha\s*:?$/i.test(texto(x))); if (i >= 0) fechaListado = v.slice(i + 1).map(diaSap).find(d => d !== null) ?? fechaListado; }
  // El separador decimal, por todas las cantidades del archivo (según el computador, «6.912» son miles o decimales).
  const decimal = separadorDecimal(filas.slice(t.fila + 1).flatMap(v => v.slice(Math.max(t.col.lote + 1, 0), t.col.cantidad + 2).map(texto)));
  for (const v of filas.slice(t.fila + 1)) {
    const material = texto(v[t.col.material]);
    // La cantidad viene corrida una columna respecto a su título: la primera cifra después del lote.
    const cantidad = v.slice(Math.max(t.col.lote + 1, 0), t.col.cantidad + 2).map(x => cantidadSap(x, decimal)).find(x => x !== null) ?? null;
    const destino = texto(v[t.col.destino]).toUpperCase().replace(/^I(?=[A-Z]{2}\d{2}$)/, '');
    if (!/^\d+$/.test(material) || cantidad === null || !CENTRO.test(destino)) { if (v.some(x => texto(x) !== '')) c.descartadas++; continue; }
    c.filas++;
    for (const x of v) if (typeof x === 'string' && x !== '' && x !== x.trim()) c.limpiadas++;
    const um = texto(v[t.col.um]).toUpperCase() || texto(v.find(x => /^(UN|L)$/i.test(texto(x)))).toUpperCase();
    // Como el Excel: en litros (barriles) primero se divide entre 30 (Brr) y después se multiplica por el CC.
    let cc = refs?.materiales[material]?.cc ?? null;
    let deCc: MaterialTransito['deCc'] = cc && cc > 0 ? 'guardado' : null;
    if (!(cc && cc > 0)) { cc = ccDeDescripcion(texto(v[t.col.descripcion])); if (cc) { completada('CC (de la descripción)'); deCc = 'descripcion'; } }
    const hl = hlTransito(cantidad, um, cc);
    if (!(cc && cc > 0) && um !== 'L') c.sinFactor++;
    const llave = `${destino}${material}`;
    totales.set(llave, (totales.get(llave) ?? 0) + hl);
    let m = materiales.get(material);
    if (!m) { m = { material, descripcion: celda(v, t.col.descripcion), filas: 0, cc: cc && cc > 0 ? cc : null, deCc, llaves: [], porLlave: new Map() }; materiales.set(material, m); }
    m.filas++;
    const x = m.porLlave.get(llave) ?? [0, 0];
    x[0] += unidadesTransito(cantidad, um); x[1] += hl;
    m.porLlave.set(llave, x);
    const dia = diaSap(v[t.col.fecha]);
    if (dia !== null) fechas.add(dia);
    const entrega = normalEntrega(v[t.col.entrega]);
    if (entrega) {
      viajes.push({
        entrega, material, descripcion: celda(v, t.col.descripcion), salida: dia, factura: normalEntrega(celda(v, t.col.factura)),
        cdOrig: celda(v, t.col.destino).toUpperCase(), cdOrigen: celda(v, t.col.cdOrigen), almOrig: celda(v, t.col.almOrig), lote: celda(v, t.col.lote),
        cantidad, um, pedido: normalEntrega(celda(v, t.col.pedido)), cdDest: destino, almDest: celda(v, t.col.almDest), placa: celda(v, t.col.placa),
        hl, origen: '', destino: '',
      });
    }
  }
  c.fechas = [...fechas].sort((a, b) => a - b);
  c.fechaListado = fechaListado;
  c.materiales = [...materiales.values()].map(({ porLlave, ...m }) => ({ ...m, llaves: [...porLlave].map(([llave, [unidades, hl]]) => [llave, unidades, hl] as [string, number, number]) }));
  return {
    valores: [...totales].map(([clave, valor]) => ({ clave, valor })).sort((a, b) => b.valor - a.valor),
    titulo: 'Total HL (Cantidad × CC / 100000)',
    repetidas: 0, fechaArchivo: fechaListado ?? c.fechas.at(-1) ?? null, canal: null,
    conversion: c, viajes,
  };
}

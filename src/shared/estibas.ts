// Control de facturación de estibas: lo facturado desde los CD hacia las plantas (Excel Z45 de SAP). Calca la lógica del
// tablero «control_facturacion_estibas_bavaria» (HTML suelto): lo usan el navegador (lectura del Excel y cálculos), el
// servidor (validación) y las pruebas.
//
// Reglas (por documento, Doc.mat.):
// - Envases → cajas requeridas: unidades ÷ unidades por caja, en la caja que les toca (CAJA_DE_ENVASE).
// - Estibas de envases: cajas requeridas ÷ cajas por estiba, hacia arriba.
// - Plástico cola: las cajas facturadas de más (o sin envases) ÷ cajas por estiba, hacia arriba. Las cajas que van con
//   sus envases no se cuentan dos veces.
// - Estibas vacías (madera suelta): estibas de madera facturadas − (estibas de envases + plástico cola), si sobran.
// - Las cantidades de SAP vienen en negativo: se usan en valor absoluto.
import { numeroSap, separadorDecimal } from './numeros-sap.ts';

/** Tipo de cada referencia del maestro. */
export type TipoMaterial = 'Barril' | 'Envase' | 'Caja' | 'Cilindro' | 'Madera' | 'Estiba plástica';
/** d: descripción; t: tipo; u: unidades por caja (envases); p: cajas por estiba (cajas) o unidades por estiba. */
export const MAESTRO: Readonly<Record<string, { d: string; t: TipoMaterial; u: number; p: number }>> = {
  '3500025': { d: 'Barril Acero INOX DIN 30 LT', t: 'Barril', u: 1, p: 1 },
  '3500587': { d: 'BBC BARRIL ACERO INOX DIN 30 LT', t: 'Barril', u: 1, p: 1 },
  '3500887': { d: 'BOTELLA FLINT 1000R', t: 'Envase', u: 13, p: 36 },
  '3501225': { d: 'BOTELLA FLINT 250 CC', t: 'Envase', u: 38, p: 45 },
  '3500888': { d: 'BOTELLA MARRON 1000CC', t: 'Envase', u: 13, p: 36 },
  '3500207': { d: 'BOTELLA MARRON 225R', t: 'Envase', u: 38, p: 54 },
  '3501226': { d: 'BOTELLA MARRON 250 CC', t: 'Envase', u: 38, p: 45 },
  '3501539': { d: 'BOTELLA MARRON 850 ML R', t: 'Envase', u: 13, p: 36 },
  '3503315': { d: 'CAJA PLASTICA AZUL CORONA REU 210cc x40', t: 'Caja', u: 1, p: 40 },
  '3500231': { d: 'Caja Plástica Café 225cc X 38', t: 'Caja', u: 1, p: 54 },
  '3500159': { d: 'Caja Plástica Café 330cc X 30', t: 'Caja', u: 1, p: 45 },
  '3501211': { d: 'CAJA PLASTICA MARRON 1000cc x13', t: 'Caja', u: 1, p: 36 },
  '3501224': { d: 'CAJA PLASTICA MARRON 250cc x38', t: 'Caja', u: 1, p: 45 },
  '3500374': { d: 'CAJA PLASTICA MARRON 750cc x16', t: 'Caja', u: 1, p: 36 },
  '3500028': { d: 'CANASTA PLÁSTICA PLEGABLE AZUL', t: 'Caja', u: 1, p: 50 },
  '3500024': { d: 'CILINDRO CO2 20 kg', t: 'Cilindro', u: 1, p: 18 },
  '3501430': { d: 'ENVASE COSTENA BACANA 320CC R', t: 'Envase', u: 30, p: 45 },
  '3500005': { d: 'Envase Costeñita 175R', t: 'Envase', u: 38, p: 54 },
  '3500472': { d: 'Envase Flint 175R', t: 'Envase', u: 38, p: 54 },
  '3500213': { d: 'Envase Flint 330R', t: 'Envase', u: 30, p: 45 },
  '3500383': { d: 'Envase Flint 750R', t: 'Envase', u: 16, p: 36 },
  '3500232': { d: 'Envase Green 330R', t: 'Envase', u: 30, p: 45 },
  '3500162': { d: 'Envase Marron 330R', t: 'Envase', u: 30, p: 45 },
  '3500373': { d: 'Envase Marron 750R', t: 'Envase', u: 16, p: 36 },
  '3503016': { d: 'ENVASE MARRON BUDWEISER 250cc R', t: 'Envase', u: 38, p: 54 },
  '3500446': { d: 'Envase Marron Club Col 330R', t: 'Envase', u: 30, p: 45 },
  '3503500': { d: 'ENVASE REDDS CITRUS 330CC R', t: 'Envase', u: 30, p: 45 },
  '3500163': { d: 'Estiba Cerv Madera 1280X1080X120', t: 'Madera', u: 1, p: 1 },
  '3501486': { d: 'Estiba plástica 100x120x13', t: 'Estiba plástica', u: 1, p: 1 },
  '3503496': { d: 'ESTIBA PLASTICA TRABAJO PESADO 128X108X', t: 'Estiba plástica', u: 1, p: 1 },
};
/** Envase → caja plástica en la que va. Los envases que no están aquí no piden cajas. */
export const CAJA_DE_ENVASE: Readonly<Record<string, string>> = {
  '3500162': '3500159', '3500005': '3500231', '3501430': '3500159', '3500446': '3500159', '3500213': '3500159',
  '3500887': '3501211', '3500888': '3501211', '3501539': '3501211', '3500373': '3500374', '3500383': '3500374',
  '3501225': '3501224', '3501226': '3501224',
};
/** Las cinco cajas plásticas que se siguen solas (gráficos por CD y por destino, y la matriz). */
export const CAJAS_SEGUIDAS: readonly { material: string; nombre: string }[] = [
  { material: '3500231', nombre: 'Caja Plástica Café 225cc X 38' },
  { material: '3500159', nombre: 'Caja Plástica Café 330cc X 30' },
  { material: '3501211', nombre: 'Caja Plástica Marrón 1000cc x13' },
  { material: '3501224', nombre: 'Caja Plástica Marrón 250cc x38' },
  { material: '3500374', nombre: 'Caja Plástica Marrón 750cc x16' },
];
/** Caja que muestra primero el gráfico por destino. */
export const CAJA_POR_DEFECTO = '3500159';

const NOMBRE_CD: Readonly<Record<string, string>> = {
  AV76: 'Galapa', AV10: 'Turbaco', AV20: 'Cúcuta', AV74: 'La Arenosa', AV11: 'Santa Marta', AV39: 'Montería', AV13: 'Corozal',
  AV12: 'Valledupar', AV30: 'Riohacha', AV40: 'Caucasia', AV41: 'Apartadó', AV32: 'Magangué', AV48: 'Cartagena KA',
  AV36: 'Fonseca', AV29: 'San Andrés', AV38: 'Curumaní',
};
const NOMBRE_PLANTA: Readonly<Record<string, string>> = {
  IAG01: 'Barranquilla', IBA02: 'Bucaramanga', IBA04: 'Tibasosa', IBA26: 'Tocancipá', IBA28: 'Atlántico', IUN01: 'Itagüí',
};
/** "Turbaco (AV10)"; un centro que no está en la lista, tal cual. */
export const nombreCentro = (codigo: string) => (NOMBRE_CD[codigo] ? `${NOMBRE_CD[codigo]} (${codigo})` : codigo || 'Sin dato');
/** El destinatario de SAP con el nombre de su planta (varios códigos pueden ser la misma planta). */
export const nombreDestino = (codigo: string) => NOMBRE_PLANTA[codigo] || codigo || 'Sin dato';

// ---------- Lectura del Excel ----------

/** Cada dato y los nombres con que puede venir su columna (se comparan sin tildes, puntos, espacios ni mayúsculas). */
const NOMBRES_COLUMNA = {
  documento: ['Doc.mat.', 'Documento material', 'Doc material', 'Documento'],
  material: ['Material', 'Referencia facturada', 'Código material'],
  descripcion: ['Texto breve de material', 'Descripción', 'Texto material'],
  centro: ['Ce.', 'Centro', 'Centro origen'],
  destino: ['Destinatario', 'Destino'],
  cantidad: ['Cantidad', 'Qty'],
  fecha: ['Fe.contab.', 'Fecha contabilización', 'Fecha'],
} as const;
type Dato = keyof typeof NOMBRES_COLUMNA;
/** Las que hacen falta (la descripción, si falta, sale del maestro). */
export const COLUMNAS_ESTIBAS = ['Doc.mat.', 'Material', 'Ce.', 'Destinatario', 'Cantidad', 'Fe.contab.'] as const;
const NECESARIOS: readonly Dato[] = ['documento', 'material', 'centro', 'destino', 'cantidad', 'fecha'];
export const MAX_FILAS_ESTIBAS = 300_000;

const clave = (v: unknown) => String(v ?? '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[.\s_]/g, '');
function columnasDe(cabecera: readonly unknown[]): Record<Dato, number> {
  const pos = new Map<string, number>();
  cabecera.forEach((c, i) => { const k = clave(c); if (k && !pos.has(k)) pos.set(k, i); });
  const busca = (nombres: readonly string[]) => { for (const n of nombres) { const i = pos.get(clave(n)); if (i !== undefined) return i; } return -1; };
  return Object.fromEntries(Object.entries(NOMBRES_COLUMNA).map(([dato, nombres]) => [dato, busca(nombres)])) as Record<Dato, number>;
}
export const esEncabezadoEstibas = (cabecera: readonly unknown[]) => { const c = columnasDe(cabecera); return NECESARIOS.every(d => c[d] >= 0); };

/**
 * Facturación en columnas. material guarda "código|descripción"; centro y destino, el código de SAP.
 * fecha: día de Excel (Fe.contab.); documento: Doc.mat.; cantidad: tal cual viene (negativa).
 */
export interface ColumnasEstibas {
  tipo: 'estibas'; version: 1;
  fecha: number[]; documento: string[]; cantidad: number[];
  material: number[]; materiales: string[];
  centro: number[]; centros: string[];
  destino: number[]; destinos: string[];
}
/** Cómo están armadas las columnas (para juntar cargas fila por fila en el servidor). */
export const ESQUEMA_ESTIBAS = {
  filas: ['fecha', 'documento', 'cantidad'],
  indices: { material: 'materiales', centro: 'centros', destino: 'destinos' },
} as const;

function indexador() {
  const lista: string[] = [];
  const mapa = new Map<string, number>();
  return { lista, indice(v: string) { let i = mapa.get(v); if (i === undefined) { i = lista.length; lista.push(v); mapa.set(v, i); } return i; } };
}
const cadena = (v: unknown) => (v === null || v === undefined ? '' : String(v).trim());
/** Número de una celda. Si llega como texto (.xls de texto o HTML de SAP, .csv), con el separador decimal del archivo:
 *  «-1.800», «54,000-», «-1800». */
const numero = (v: unknown, decimal: ',' | '.' | null = ','): number | null => {
  if (v === null || v === undefined || v === '') return null;
  const n = typeof v === 'number' ? v : numeroSap(String(v), decimal);
  return n !== null && Number.isFinite(n) ? n : null;
};
/** Día de Excel desde un número, una fecha o un texto "dd/mm/aaaa" (o "aaaa-mm-dd"). */
function diaExcel(v: unknown): number | null {
  if (typeof v === 'number' && Number.isFinite(v) && v > 0) return Math.floor(v);
  // La fecha contable llega como medianoche de Colombia (05:00 UTC): se toma el día en Colombia.
  if (v instanceof Date && !Number.isNaN(v.getTime())) return Math.floor((v.getTime() - 5 * 3_600_000 - Date.UTC(1899, 11, 30)) / 86_400_000);
  const t = typeof v === 'string' ? v.trim() : '';
  const dma = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})/.exec(t);
  const amd = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  const [a, m, d] = dma ? [dma[3], dma[2], dma[1]] : amd ? [amd[1], amd[2], amd[3]] : [];
  return a ? Math.round((Date.UTC(Number(a), Number(m) - 1, Number(d)) - Date.UTC(1899, 11, 30)) / 86_400_000) : null;
}

export interface Lectura<T> { columnas: T; filas: number; omitidas: { fila: number; motivo: string }[]; desde: number | null; hasta: number | null }

/** Lee la hoja del Z45 (filas crudas; la primera es el encabezado). Lanza un Error si el archivo no sirve. */
export function leerEstibas(filas: readonly (readonly unknown[])[]): Lectura<ColumnasEstibas> {
  const cabecera = filas[0] ?? [];
  if (!esEncabezadoEstibas(cabecera)) throw new Error(`El archivo no tiene las columnas del Z45: ${COLUMNAS_ESTIBAS.join(', ')}.`);
  const col = columnasDe(cabecera);
  const de = (r: readonly unknown[], i: number) => (i >= 0 ? r[i] : null);
  const materiales = indexador(), centros = indexador(), destinos = indexador();
  const c: ColumnasEstibas = {
    tipo: 'estibas', version: 1, fecha: [], documento: [], cantidad: [],
    material: [], materiales: materiales.lista, centro: [], centros: centros.lista, destino: [], destinos: destinos.lista,
  };
  // Separador decimal de las cantidades que llegan como texto (en .xlsx, .xlsm, .xlsb y .xls binario llegan como números).
  const textos: string[] = [];
  for (let i = 1; i < filas.length; i++) { const v = filas[i]?.[col.cantidad]; if (typeof v === 'string') textos.push(v); }
  const decimal = textos.length ? separadorDecimal(textos) : ',';
  const omitidas: { fila: number; motivo: string }[] = [];
  let desde: number | null = null, hasta: number | null = null;
  for (let i = 1; i < filas.length; i++) {
    const r = filas[i];
    if (!r) continue;
    const documento = cadena(de(r, col.documento)), material = cadena(de(r, col.material));
    // Como el tablero original: las filas sin documento o sin material (totales, renglones vacíos) no cuentan.
    if (!documento || !material) continue;
    const dia = diaExcel(de(r, col.fecha));
    const cantidad = numero(de(r, col.cantidad), decimal);
    if (dia === null) { omitidas.push({ fila: i + 1, motivo: 'Fecha contable no válida' }); continue; }
    if (cantidad === null) { omitidas.push({ fila: i + 1, motivo: 'Cantidad no válida' }); continue; }
    if (c.fecha.length >= MAX_FILAS_ESTIBAS) throw new Error(`El archivo supera ${MAX_FILAS_ESTIBAS.toLocaleString('es-CO')} filas.`);
    desde = desde === null ? dia : Math.min(desde, dia);
    hasta = hasta === null ? dia : Math.max(hasta, dia);
    c.fecha.push(dia);
    c.documento.push(documento.slice(0, 30));
    c.cantidad.push(cantidad);
    c.material.push(materiales.indice(`${material}|${cadena(de(r, col.descripcion))}`.slice(0, 160)));
    c.centro.push(centros.indice(cadena(de(r, col.centro)).slice(0, 40)));
    c.destino.push(destinos.indice(cadena(de(r, col.destino)).slice(0, 40)));
  }
  if (!c.fecha.length) throw new Error('El archivo no tiene filas con documento, material, fecha contable y cantidad válidos.');
  return { columnas: c, filas: c.fecha.length, omitidas, desde, hasta };
}

export function validarColumnasEstibas(datos: unknown): string | null {
  const d = datos as Partial<ColumnasEstibas> | null;
  if (!d || d.tipo !== 'estibas' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_ESTIBAS) return 'La cantidad de filas no es válida.';
  const numeros = (a: unknown) => Array.isArray(a) && a.length === n && a.every(v => typeof v === 'number' && Number.isFinite(v));
  if (!numeros(d.fecha) || !numeros(d.cantidad)) return 'Las columnas de fecha o cantidad no son válidas.';
  if (!Array.isArray(d.documento) || d.documento.length !== n || !d.documento.every(v => typeof v === 'string' && v.length <= 30)) return 'La columna de documento no es válida.';
  for (const [col, lista] of Object.entries(ESQUEMA_ESTIBAS.indices)) {
    const l = (d as Record<string, unknown>)[lista];
    const idx = (d as Record<string, unknown>)[col];
    if (!Array.isArray(l) || !l.every(v => typeof v === 'string' && v.length <= 160)) return `La lista ${lista} no es válida.`;
    if (!Array.isArray(idx) || idx.length !== n || !idx.every(i => Number.isInteger(i) && i >= 0 && i < l.length)) return `La columna ${col} no es válida.`;
  }
  return null;
}

// ---------- Documentos y estibas ----------

export interface LineaEstibas {
  material: string; descripcion: string;
  /** Cantidad de SAP en valor absoluto. */
  cantidad: number;
  centro: string; destino: string;
  tipo: TipoMaterial | 'Sin maestro';
  /** Estibas físicas de la línea (null: la referencia no pide estibas, como barriles, cilindros o sin maestro). */
  estibas: number | null;
  /** Caja plástica facturada sin envases que la usen (o con más cajas que las que piden sus envases). */
  cajaSola: boolean;
}
export interface DocumentoEstibas {
  documento: string; centro: string; destino: string; fecha: number;
  lineas: LineaEstibas[];
  estibasEnvases: number; plasticoCola: number;
  /** Estibas de madera facturadas, las que sobran (vacías) y las que faltan frente a la carga. */
  madera: number; maderaSuelta: number; maderaFaltante: number;
  estibasPlasticas: number;
  /** Estibas que pide la carga: envases + plástico cola. */
  requeridas: number;
  /** Plástico cola de cada caja (estibas), para seguir las cajas facturadas solas. */
  colaPorCaja: Record<string, number>;
  /** Envases que no tienen caja asociada (no piden estibas). */
  sinCaja: string[];
}

/** Las sumas de cajas son fracciones (unidades ÷ unidades por caja): se quita el ruido de los decimales antes de redondear hacia arriba. */
const arriba = (n: number) => Math.ceil(Math.round(n * 1e6) / 1e6);
const partir = (s: string): [string, string] => { const i = s.indexOf('|'); return i < 0 ? [s, ''] : [s.slice(0, i), s.slice(i + 1)]; };

/** Agrupa las filas por documento y calcula sus estibas (en el orden en que vienen). */
export function documentosEstibas(c: ColumnasEstibas): DocumentoEstibas[] {
  const materiales = c.materiales.map(partir);
  const grupos = new Map<string, DocumentoEstibas>();
  for (let i = 0; i < c.fecha.length; i++) {
    const [material, texto] = materiales[c.material[i]];
    const m = MAESTRO[material];
    const linea: LineaEstibas = {
      material, descripcion: texto || m?.d || 'Sin descripción', cantidad: Math.abs(c.cantidad[i]),
      centro: c.centros[c.centro[i]], destino: c.destinos[c.destino[i]], tipo: m?.t ?? 'Sin maestro', estibas: null, cajaSola: false,
    };
    let g = grupos.get(c.documento[i]);
    if (!g) {
      // Origen, destino y fecha del documento: los de su primera línea.
      g = { documento: c.documento[i], centro: linea.centro, destino: linea.destino, fecha: c.fecha[i], lineas: [], estibasEnvases: 0, plasticoCola: 0,
        madera: 0, maderaSuelta: 0, maderaFaltante: 0, estibasPlasticas: 0, requeridas: 0, colaPorCaja: {}, sinCaja: [] };
      grupos.set(c.documento[i], g);
    }
    g.lineas.push(linea);
  }
  for (const g of grupos.values()) calcularDocumento(g);
  return [...grupos.values()];
}

function calcularDocumento(g: DocumentoEstibas) {
  // Cajas que piden los envases, por caja.
  const pedidas: Record<string, number> = {};
  const facturadas: Record<string, number> = {};
  for (const l of g.lineas) {
    const m = MAESTRO[l.material];
    if (!m) continue;
    if (m.t === 'Envase') {
      const caja = CAJA_DE_ENVASE[l.material];
      if (caja && MAESTRO[caja]) pedidas[caja] = (pedidas[caja] ?? 0) + l.cantidad / m.u;
      else g.sinCaja.push(l.material);
    } else if (m.t === 'Caja') facturadas[l.material] = (facturadas[l.material] ?? 0) + l.cantidad;
    else if (m.t === 'Madera') g.madera += l.cantidad;
    else if (m.t === 'Estiba plástica') g.estibasPlasticas += l.cantidad;
  }
  const cola = (caja: string, cajas: number) => {
    if (cajas <= 0) return;
    const estibas = arriba(cajas / MAESTRO[caja].p);
    g.plasticoCola += estibas;
    g.colaPorCaja[caja] = (g.colaPorCaja[caja] ?? 0) + estibas;
  };
  for (const [caja, cajas] of Object.entries(pedidas)) {
    g.estibasEnvases += arriba(cajas / MAESTRO[caja].p);
    cola(caja, (facturadas[caja] ?? 0) - cajas);
  }
  for (const [caja, cajas] of Object.entries(facturadas)) if (!(caja in pedidas)) cola(caja, cajas);
  g.requeridas = g.estibasEnvases + g.plasticoCola;
  g.maderaSuelta = Math.max(0, g.madera - g.requeridas);
  g.maderaFaltante = Math.max(0, g.requeridas - g.madera);

  // Estibas de cada línea: las cajas van primero con sus envases (en el orden del documento); lo que sobra va solo.
  const porCubrir = { ...pedidas };
  for (const l of g.lineas) {
    const m = MAESTRO[l.material];
    if (!m) continue;
    if (m.t === 'Madera' || m.t === 'Estiba plástica') l.estibas = l.cantidad;
    else if (m.t === 'Envase') l.estibas = arriba(l.cantidad / m.u / m.p);
    else if (m.t === 'Caja') {
      const conEnvase = Math.min(l.cantidad, porCubrir[l.material] ?? 0);
      porCubrir[l.material] = (porCubrir[l.material] ?? 0) - conEnvase;
      const solas = Math.round((l.cantidad - conEnvase) * 1e6) / 1e6;
      l.cajaSola = solas > 0;
      l.estibas = arriba(solas / m.p);
    }
  }
}

// ---------- Cálculos del tablero ----------

export interface FiltrosEstibas { centro?: string; destino?: string; desde?: number; hasta?: number; buscar?: string }
export interface Valor { nombre: string; valor: number }
export interface ResultadoEstibas {
  documentos: DocumentoEstibas[];
  lineas: number;
  tarjetas: { documentos: number; estibasCarga: number; cajasSolas: number; maderaVacia: number };
  composicion: { envases: number; cola: number; maderaSuelta: number; plasticas: number };
  /** Estibas de madera vacías por CD (de mayor a menor; sin ceros). */
  maderaPorCd: Valor[];
  /** Por cada caja seguida: sus estibas facturadas solas por CD y por destino (de mayor a menor; sin ceros). */
  cajasPorCd: Record<string, Valor[]>;
  cajasPorDestino: Record<string, Valor[]>;
  /** Plantas (por nombre) × cajas seguidas: estibas facturadas solas. Solo las plantas con alguna. */
  matriz: { destino: string; valores: Record<string, number> }[];
  /** Cada día contable entre el primero y el último (con ceros si no hubo facturas). */
  porDia: Dia[];
  /** Por CD de origen: estibas de la carga y madera vacía (de mayor a menor por la suma). */
  porCentro: { nombre: string; carga: number; madera: number }[];
  /** Por planta destino: estibas de envases y de plástico cola (de mayor a menor por la suma). */
  porPlanta: { nombre: string; envases: number; cola: number }[];
}
export interface Dia { dia: number; facturas: number; envases: number; cola: number; madera: number }

/** CD y destinos (por nombre de planta) que hay en los datos, para los filtros. */
export function opcionesEstibas(docs: readonly DocumentoEstibas[]) {
  const centros = new Set<string>(), destinos = new Set<string>();
  let desde: number | null = null, hasta: number | null = null;
  for (const g of docs) for (const l of g.lineas) {
    if (l.centro) centros.add(l.centro);
    if (l.destino) destinos.add(nombreDestino(l.destino));
  }
  for (const g of docs) { desde = desde === null ? g.fecha : Math.min(desde, g.fecha); hasta = hasta === null ? g.fecha : Math.max(hasta, g.fecha); }
  const porTexto = (a: string, b: string) => a.localeCompare(b, 'es');
  return { centros: [...centros].sort(), destinos: [...destinos].sort(porTexto), desde, hasta };
}

const ordenar = (mapa: Map<string, number>, sinCeros: boolean): Valor[] =>
  [...mapa].filter(([, v]) => !sinCeros || v > 0).map(([nombre, valor]) => ({ nombre, valor }))
    .sort((a, b) => b.valor - a.valor || a.nombre.localeCompare(b.nombre, 'es'));
const sumar = (mapa: Map<string, number>, k: string, v: number) => mapa.set(k, (mapa.get(k) ?? 0) + v);

export function calcularEstibas(todos: readonly DocumentoEstibas[], filtro: FiltrosEstibas = {}): ResultadoEstibas {
  const buscar = filtro.buscar?.trim().toLowerCase() ?? '';
  const documentos = todos.filter(g => (!filtro.centro || g.centro === filtro.centro) && (!filtro.destino || nombreDestino(g.destino) === filtro.destino)
    && (filtro.desde === undefined || g.fecha >= filtro.desde) && (filtro.hasta === undefined || g.fecha <= filtro.hasta)
    && (!buscar || g.documento.toLowerCase().includes(buscar)));
  const tarjetas = { documentos: documentos.length, estibasCarga: 0, cajasSolas: 0, maderaVacia: 0 };
  const composicion = { envases: 0, cola: 0, maderaSuelta: 0, plasticas: 0 };
  const madera = new Map<string, number>();
  const porCd = new Map(CAJAS_SEGUIDAS.map(c => [c.material, new Map<string, number>()]));
  const porDestino = new Map(CAJAS_SEGUIDAS.map(c => [c.material, new Map<string, number>()]));
  const plantas = new Map<string, Record<string, number>>();
  const dias = new Map<number, Dia>();
  const centros = new Map<string, { nombre: string; carga: number; madera: number }>();
  const destinos = new Map<string, { nombre: string; envases: number; cola: number }>();
  let lineas = 0;
  for (const g of documentos) {
    lineas += g.lineas.length;
    const d = dias.get(g.fecha) ?? { dia: g.fecha, facturas: 0, envases: 0, cola: 0, madera: 0 };
    d.facturas++; d.envases += g.estibasEnvases; d.cola += g.plasticoCola; d.madera += g.maderaSuelta;
    dias.set(g.fecha, d);
    const c = centros.get(g.centro) ?? { nombre: nombreCentro(g.centro), carga: 0, madera: 0 };
    c.carga += g.requeridas; c.madera += g.maderaSuelta;
    centros.set(g.centro, c);
    const p = destinos.get(nombreDestino(g.destino)) ?? { nombre: nombreDestino(g.destino), envases: 0, cola: 0 };
    p.envases += g.estibasEnvases; p.cola += g.plasticoCola;
    destinos.set(p.nombre, p);
    tarjetas.estibasCarga += g.requeridas;
    tarjetas.cajasSolas += g.plasticoCola;
    tarjetas.maderaVacia += g.maderaSuelta;
    composicion.envases += g.estibasEnvases;
    composicion.cola += g.plasticoCola;
    composicion.maderaSuelta += g.maderaSuelta;
    composicion.plasticas += g.estibasPlasticas;
    sumar(madera, nombreCentro(g.centro), g.maderaSuelta);
    const planta = nombreDestino(g.destino);
    for (const { material } of CAJAS_SEGUIDAS) {
      const estibas = g.colaPorCaja[material] ?? 0;
      if (!estibas) continue;
      sumar(porCd.get(material)!, nombreCentro(g.centro), estibas);
      sumar(porDestino.get(material)!, planta, estibas);
      let fila = plantas.get(planta);
      if (!fila) { fila = Object.fromEntries(CAJAS_SEGUIDAS.map(c => [c.material, 0])); plantas.set(planta, fila); }
      fila[material] += estibas;
    }
  }
  return {
    documentos, lineas, tarjetas, composicion,
    maderaPorCd: ordenar(madera, true),
    cajasPorCd: Object.fromEntries([...porCd].map(([m, mapa]) => [m, ordenar(mapa, true)])),
    cajasPorDestino: Object.fromEntries([...porDestino].map(([m, mapa]) => [m, ordenar(mapa, true)])),
    matriz: [...plantas].map(([destino, valores]) => ({ destino, valores })).sort((a, b) => a.destino.localeCompare(b.destino, 'es')),
    porDia: completarDias(dias),
    porCentro: [...centros.values()].sort((a, b) => b.carga + b.madera - a.carga - a.madera || a.nombre.localeCompare(b.nombre, 'es')),
    porPlanta: [...destinos.values()].sort((a, b) => b.envases + b.cola - a.envases - a.cola || a.nombre.localeCompare(b.nombre, 'es')),
  };
}

function completarDias(dias: Map<number, Dia>): Dia[] {
  if (!dias.size) return [];
  const lista: Dia[] = [];
  const claves = [...dias.keys()];
  for (let d = Math.min(...claves), fin = Math.max(...claves); d <= fin; d++) lista.push(dias.get(d) ?? { dia: d, facturas: 0, envases: 0, cola: 0, madera: 0 });
  return lista;
}

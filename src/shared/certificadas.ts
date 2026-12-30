// Envío de estibas certificadas (Warehouse → /estibas-certificadas): las estibas que los CD envían certificadas a las
// plantas (Palmar, Barranquilla e Itagüí), con lo que responden en el Forms «ENVIO SIDER CERTIFICADOS / REGIONAL NORTE».
// Los envíos se registran en la app, uno a uno con el formulario o varios a la vez con la plantilla (que también acepta
// el Excel de respuestas del Forms), y la página los muestra como el Excel del equipo:
// - El cuadro de primero (hoja Regional): por CD y planta, Meta MTD, Real MTD y %; y el % General.
//   Meta día = Meta FM ÷ 30 (=L4/30); Meta MTD = Meta día × el día del mes (=BUSCARV(...)*DIA(HOY())); % = Real ÷ Meta.
// - El tablero (hoja Dashboard): estibas por día, por referencia, por CD, por mes y destinos.
// Las metas del mes (Meta FM por CD y planta) las cambian los administradores (hoja manual «certificadas:metas»).
import { CDS_REGIONAL_NORTE, DESTINOS_CERTIFICADAS, REFERENCIAS_CERTIFICADAS } from './formularios.ts';
import { numeroSap, separadorDecimal } from './numeros-sap.ts';
import { cdDeUbicacion, isoDeDia } from './t1.ts';

// ---------- Lectura del Excel de respuestas del Forms ----------

export const MAX_FILAS_CERTIFICADAS = 200_000;
export interface ColumnasCertificadas {
  tipo: 'certificadas'; version: 1;
  fecha: number[]; estibas: number[];
  /** El Id de la respuesta del Forms (o la fila del Excel si no trae Id). */
  respuesta: number[];
  cd: number[]; cds: string[];
  destino: number[]; destinos: string[];
  referencia: number[]; referencias: string[];
  /** La placa del vehículo (vacía si el Excel no la trae). */
  placa: number[]; placas: string[];
}
export const ESQUEMA_CERTIFICADAS = {
  filas: ['fecha', 'estibas', 'respuesta'],
  indices: { cd: 'cds', destino: 'destinos', referencia: 'referencias', placa: 'placas' },
} as const;
export interface Lectura<T> { columnas: T; filas: number; omitidas: { fila: number; motivo: string }[]; desde: number | null; hasta: number | null }

const normal = (v: unknown) => String(v ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const cadena = (v: unknown) => (v === null || v === undefined ? '' : String(v).trim());
function indexador() {
  const lista: string[] = [];
  const mapa = new Map<string, number>();
  return { lista, indice(v: string) { let i = mapa.get(v); if (i === undefined) { i = lista.length; lista.push(v); mapa.set(v, i); } return i; } };
}

/** Las columnas del Excel del Forms, por su encabezado (sin tildes ni mayúsculas). */
interface Columnas { id: number; fecha: number; cd: number; destino: number; referencia: number; placa: number; cantidades: { col: number; referencia: string }[]; horas: number[] }
const ES_CANTIDAD = /\bcantidad\b|\bnumero de estibas\b|\bestibas\b|\btotal de estibas\b/;
const ES_REFERENCIA = /\breferencia\b|\btipo de envase\b|\benvase\b|\bbotella\b|\bmaterial\b|\btipo de estiba\b/;
const NO_DATO = /^(id|hora de inicio|hora de finalizacion|correo electronico|nombre|hora de la ultima modificacion|correo|email)$/;
function columnasDe(cabecera: readonly unknown[]): Columnas | null {
  const h = cabecera.map(normal);
  const buscar = (prueba: (t: string) => boolean) => h.findIndex(t => !!t && prueba(t));
  const cd = buscar(t => /\bcd\b|centro de distribucion|\bcentro\b/.test(t) && !ES_CANTIDAD.test(t));
  const destino = buscar(t => /\bdestino\b|\bplanta\b/.test(t) && !ES_CANTIDAD.test(t));
  if (cd < 0 || destino < 0) return null;
  const preguntaFecha = buscar(t => /\bfecha\b/.test(t));
  const fin = buscar(t => t === 'hora de finalizacion'), inicio = buscar(t => t === 'hora de inicio');
  const fecha = preguntaFecha >= 0 ? preguntaFecha : fin >= 0 ? fin : inicio;
  if (fecha < 0) return null;
  const placa = buscar(t => /\bplaca\b/.test(t));
  const usadas = new Set([cd, destino, fecha, placa, buscar(t => t === 'id')]);
  const referencia = buscar(t => ES_REFERENCIA.test(t) && !ES_CANTIDAD.test(t) && !usadas.has(h.indexOf(t)));
  // Una columna de cantidad (con su referencia en otra columna), o una por referencia («Cantidad de estibas Envase Marron 330R»).
  const cantidades = h.map((t, col) => ({ t, col }))
    .filter(x => x.t && !usadas.has(x.col) && x.col !== referencia && !NO_DATO.test(x.t) && (ES_CANTIDAD.test(x.t) || (referencia < 0 && ES_REFERENCIA.test(x.t))))
    .map(x => ({ col: x.col, referencia: nombreReferencia(cadena(cabecera[x.col])) }));
  if (!cantidades.length) return null;
  return { id: buscar(t => t === 'id'), fecha, cd, destino, referencia: cantidades.length === 1 ? referencia : -1, placa, cantidades, horas: [inicio, fin].filter(i => i >= 0) };
}
/** «Cantidad de estibas certificadas de Envase Marron 330R» → «Envase Marron 330R»; si no queda nada, «Sin referencia». */
function nombreReferencia(encabezado: string): string {
  const t = encabezado.replace(/^\s*(?:cantidad|n[uú]mero|total)\s+(?:de\s+)?(?:estibas?\s+)?(?:certificadas?\s+)?(?:enviadas?\s+)?(?:de\s+|en\s+|tipo\s+)?/i, '').replace(/[:?¿]+/g, '').trim();
  return !t || /^estibas?(?: certificadas?)?$/i.test(t) ? 'Sin referencia' : t.charAt(0).toUpperCase() + t.slice(1);
}
/** ¿Es el encabezado del Excel del Forms de estibas certificadas? (CD, destino, una fecha y cantidades). */
export const esEncabezadoCertificadas = (fila: readonly unknown[]) => columnasDe(fila) !== null;

/** La planta con su nombre de siempre («planta palmar», «PALMAR» → «Planta Palmar»). */
export function nombreDestino(v: unknown): string {
  const t = normal(v);
  if (/barranquilla/.test(t)) return 'Planta Barranquilla';
  if (/palmar/.test(t)) return 'Planta Palmar';
  if (/itag/.test(t)) return 'Planta Itagüí';
  const c = cadena(v);
  return c ? c.charAt(0).toUpperCase() + c.slice(1) : '';
}
/** El CD como lo nombra la app (Gerencias); si no está, como venga, sin «CD» adelante. */
export function nombreCd(v: unknown): string {
  const c = cadena(v).replace(/^cd\s+/i, '');
  return cdDeUbicacion(c) || (c ? c.charAt(0).toUpperCase() + c.slice(1) : '');
}

const EPOCA = Date.UTC(1899, 11, 30);
/**
 * Día de Excel de una celda: número, fecha o texto. Los textos de hora del Forms («11/3/2026 13:44») vienen como
 * mes/día/año; los demás, día/mes/año, salvo que alguno de los dos pase de 12 y diga cuál es.
 */
function diaDe(v: unknown, mesPrimero: boolean): number | null {
  if (typeof v === 'number' && Number.isFinite(v) && v > 0) return Math.floor(v);
  if (v instanceof Date && !Number.isNaN(v.getTime())) return Math.floor((v.getTime() - 5 * 3_600_000 - EPOCA) / 86_400_000);
  const t = typeof v === 'string' ? v.trim() : '';
  const amd = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  if (amd) return Math.round((Date.UTC(+amd[1], +amd[2] - 1, +amd[3]) - EPOCA) / 86_400_000);
  const m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})/.exec(t);
  if (!m) return null;
  let [a, b] = [+m[1], +m[2]];
  const mesAntes = a > 12 ? false : b > 12 ? true : mesPrimero;
  const [dia, mes] = mesAntes ? [b, a] : [a, b];
  if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return null;
  return Math.round((Date.UTC(+m[3], mes - 1, dia) - EPOCA) / 86_400_000);
}

/** Una respuesta del archivo ya leída (una por cada cantidad de estibas de la fila), con su número de fila del Excel. */
interface RegistroArchivo { fila: number; id: number; dia: number; cd: string; cdTexto: string; destino: string; referencia: string; placa: string; estibas: number }

/**
 * Recorre las respuestas del archivo (la fila 0 es el encabezado): avisa cada registro y cada fila que no se puede
 * leer, con su número de fila del Excel. Lo usan el Excel del Forms y la plantilla.
 */
function recorrerArchivo(filas: readonly (readonly unknown[])[], col: Columnas, registro: (r: RegistroArchivo) => void, omitir: (fila: number, motivo: string) => void) {
  // El orden de las fechas escritas como texto, para todo el archivo: si alguna de la fecha trae más de 12 adelante, es
  // día/mes; si la trae en el medio, mes/día. Si ninguna lo dice, lo dicen la hora de inicio o de finalización del Forms
  // (que van en el mismo orden), y si tampoco, el Excel del Forms va en mes/día.
  const ordenDe = (j: number): boolean | null => {
    for (let i = 1; i < filas.length; i++) {
      const m = /^(\d{1,2})[/.-](\d{1,2})[/.-]\d{4}/.exec(typeof filas[i]?.[j] === 'string' ? String(filas[i][j]).trim() : '');
      if (m && +m[1] > 12) return false;
      if (m && +m[2] > 12) return true;
    }
    return null;
  };
  let mesPrimero = ordenDe(col.fecha);
  for (const j of col.horas) if (mesPrimero === null) mesPrimero = ordenDe(j);
  mesPrimero ??= col.horas.length > 0;
  const textos: string[] = [];
  for (let i = 1; i < filas.length; i++) for (const q of col.cantidades) { const v = filas[i]?.[q.col]; if (typeof v === 'string') textos.push(v); }
  const decimal = textos.length ? separadorDecimal(textos) : ',';
  for (let i = 1; i < filas.length; i++) {
    const r = filas[i];
    if (!r || r.every(v => v === null || v === undefined || v === '')) continue;
    const cd = nombreCd(r[col.cd]), destino = nombreDestino(r[col.destino]);
    const dia = diaDe(r[col.fecha], mesPrimero);
    if (!cd) { omitir(i + 1, 'Sin CD'); continue; }
    if (!destino) { omitir(i + 1, 'Sin destino'); continue; }
    if (dia === null) { omitir(i + 1, 'Fecha no válida'); continue; }
    const id = col.id >= 0 && Number.isFinite(Number(r[col.id])) && cadena(r[col.id]) ? Number(r[col.id]) : i + 1;
    const placa = col.placa >= 0 ? cadena(r[col.placa]).toUpperCase().replace(/\s+/g, '') : '';
    let alguna = false;
    for (const q of col.cantidades) {
      const v = r[q.col];
      const n = v === null || v === undefined || v === '' ? null : typeof v === 'number' ? v : numeroSap(String(v), decimal);
      if (n === null || !Number.isFinite(n) || n <= 0) continue;
      const referencia = col.referencia >= 0 ? cadena(r[col.referencia]) || 'Sin referencia' : q.referencia;
      registro({ fila: i + 1, id, dia, cd, cdTexto: cadena(r[col.cd]).replace(/^cd\s+/i, ''), destino, referencia, placa, estibas: n });
      alguna = true;
    }
    if (!alguna) omitir(i + 1, 'Sin cantidad de estibas');
  }
}

export function leerCertificadas(filas: readonly (readonly unknown[])[]): Lectura<ColumnasCertificadas> {
  const col = columnasDe(filas[0] ?? []);
  if (!col) throw new Error('El archivo no tiene las columnas del Forms de estibas certificadas: el CD, el destino (planta), una fecha y la cantidad de estibas.');
  const cds = indexador(), destinos = indexador(), referencias = indexador(), placas = indexador();
  const c: ColumnasCertificadas = {
    tipo: 'certificadas', version: 1, fecha: [], estibas: [], respuesta: [],
    cd: [], cds: cds.lista, destino: [], destinos: destinos.lista, referencia: [], referencias: referencias.lista, placa: [], placas: placas.lista,
  };
  const omitidas: { fila: number; motivo: string }[] = [];
  let desde: number | null = null, hasta: number | null = null;
  recorrerArchivo(filas, col, r => {
    if (c.fecha.length >= MAX_FILAS_CERTIFICADAS) throw new Error(`El archivo supera ${MAX_FILAS_CERTIFICADAS.toLocaleString('es-CO')} filas.`);
    c.fecha.push(r.dia);
    c.estibas.push(r.estibas);
    c.respuesta.push(r.id);
    c.cd.push(cds.indice(r.cd.slice(0, 60)));
    c.destino.push(destinos.indice(r.destino.slice(0, 60)));
    c.referencia.push(referencias.indice(r.referencia.slice(0, 120)));
    c.placa.push(placas.indice(r.placa.slice(0, 20)));
    desde = desde === null ? r.dia : Math.min(desde, r.dia);
    hasta = hasta === null ? r.dia : Math.max(hasta, r.dia);
  }, (fila, motivo) => omitidas.push({ fila, motivo }));
  if (!c.fecha.length) throw new Error('El archivo no tiene respuestas con CD, destino, fecha y cantidad de estibas.');
  return { columnas: c, filas: c.fecha.length, omitidas, desde, hasta };
}

// ---------- La plantilla: varios envíos a la vez ----------

/** Los encabezados de la plantilla (el lector también acepta el Excel que descarga el Forms, con sus preguntas). */
export const COLUMNAS_PLANTILLA = ['CD', 'Referencia', 'Cantidad de estibas', 'Destino', 'Placa', 'Fecha de envío'] as const;
export const MAX_ENVIOS_PLANTILLA = 2000;
/** Errores que se muestran (el total de filas con error sí se cuenta completo). */
const MAX_ERRORES_PLANTILLA = 20;
export interface EnvioPlantilla { fila: number; respuestas: { cd: string; referencia: string; estibas: number; destino: string; placa: string; fecha: string } }
export interface LecturaPlantilla { envios: EnvioPlantilla[]; errores: string[]; conError: number }

const compacto = (v: unknown) => normal(v).replace(/[\s.]/g, '');
/** La opción del Forms que corresponde al texto, sin importar tildes, mayúsculas, espacios ni puntos. */
const opcionDe = (lista: readonly string[], ...textos: string[]) => lista.find(o => textos.some(t => t && compacto(o) === compacto(t)));

/**
 * Lee la plantilla (o el Excel del Forms) de varias hojas: usa la primera que tenga los encabezados en sus primeras
 * filas. Cada fila es un envío con las respuestas del formulario de la app; las que tienen algo que el formulario no
 * acepta (un CD, una referencia o un destino que no está en sus listas, sin placa, una fecha después de hoy…) no se
 * suben, y se dice cuáles son. «hoy» va como "AAAA-MM-DD" (Colombia).
 */
export function leerPlantillaCertificadas(hojas: readonly (readonly (readonly unknown[])[])[], hoy: string): LecturaPlantilla {
  let datos: readonly (readonly unknown[])[] | null = null, col: Columnas | null = null, desfase = 0;
  for (const hoja of hojas) {
    const i = hoja.slice(0, 10).findIndex(f => columnasDe(f ?? []) !== null);
    if (i >= 0) { datos = hoja.slice(i); col = columnasDe(hoja[i]); desfase = i; break; }
  }
  if (!datos || !col) throw new Error(`El archivo no tiene las columnas de la plantilla: ${COLUMNAS_PLANTILLA.join(', ')}.`);
  const porFila = new Map<number, EnvioPlantilla[]>();
  const conError = new Set<number>();
  const errores: string[] = [];
  const error = (fila: number, motivo: string) => {
    if (conError.has(fila)) return;
    conError.add(fila);
    if (errores.length < MAX_ERRORES_PLANTILLA) errores.push(`Fila ${fila}: ${motivo}`);
  };
  recorrerArchivo(datos, col, r => {
    const fila = r.fila + desfase;
    const cd = opcionDe(CDS_REGIONAL_NORTE, r.cd, r.cdTexto);
    // «Envase Green 320R» era un error de la lista: es la 330R (material 3500232).
    const referencia = opcionDe(REFERENCIAS_CERTIFICADAS, r.referencia.replace(/green\s*320\s*r\b/i, 'Green 330R'));
    const destino = opcionDe(DESTINOS_CERTIFICADAS, r.destino);
    const fecha = isoDeDia(r.dia);
    if (!cd) return error(fila, `el CD «${r.cdTexto || r.cd}» no está en la lista.`);
    if (!referencia) return error(fila, `la referencia «${r.referencia}» no está en la lista.`);
    if (!destino) return error(fila, `el destino «${r.destino}» no está en la lista (Planta Barranquilla, Planta Palmar o Planta Itagüí).`);
    if (!Number.isInteger(r.estibas)) return error(fila, 'la cantidad de estibas debe ser un número entero.');
    if (!r.placa) return error(fila, 'falta la placa del vehículo.');
    if (r.placa.length > 20) return error(fila, 'la placa es demasiado larga.');
    if (fecha < '2000-01-01') return error(fila, 'la fecha de envío no es válida.');
    if (fecha > hoy) return error(fila, 'la fecha de envío es después de hoy.');
    const lista = porFila.get(fila) ?? [];
    lista.push({ fila, respuestas: { cd, referencia, estibas: r.estibas, destino, placa: r.placa, fecha } });
    porFila.set(fila, lista);
  }, (fila, motivo) => error(fila + desfase, `${motivo.charAt(0).toLowerCase()}${motivo.slice(1)}.`));
  // Una fila con algún error no se sube completa (en el Excel del Forms una fila puede traer varias referencias).
  const envios = [...porFila].filter(([fila]) => !conError.has(fila)).flatMap(([, lista]) => lista);
  if (envios.length > MAX_ENVIOS_PLANTILLA) throw new Error(`Se pueden subir hasta ${MAX_ENVIOS_PLANTILLA.toLocaleString('es-CO')} envíos por archivo.`);
  return { envios, errores, conError: conError.size };
}

/**
 * Los envíos de la plantilla que ya están en el módulo (mismo día, CD, referencia, estibas, destino y placa) no se
 * vuelven a guardar: así subir dos veces el mismo archivo no duplica nada.
 */
export function sinRepetidos(envios: readonly EnvioPlantilla[], registradas: readonly FilaCertificada[]): { nuevos: EnvioPlantilla[]; repetidos: number } {
  const clave = (f: FilaCertificada) => [f.fecha, compacto(f.cd), compacto(f.referencia), f.estibas, f.destino, f.placa].join('|');
  const ya = new Set(registradas.map(clave));
  const nuevos: EnvioPlantilla[] = [];
  let repetidos = 0;
  for (const e of envios) {
    const f = filasDeFormulario([{ id: '', creado_en: '', respuestas: e.respuestas }])[0];
    if (f && ya.has(clave(f))) repetidos++;
    else nuevos.push(e);
  }
  return { nuevos, repetidos };
}

export function validarColumnasCertificadas(datos: unknown): string | null {
  const d = datos as Partial<ColumnasCertificadas> | null;
  if (!d || d.tipo !== 'certificadas' || d.version !== 1) return 'El tipo de archivo no coincide.';
  const n = d.fecha?.length ?? 0;
  if (n < 1 || n > MAX_FILAS_CERTIFICADAS) return 'La cantidad de filas no es válida.';
  const numeros = (a: unknown) => Array.isArray(a) && a.length === n && a.every(v => typeof v === 'number' && Number.isFinite(v));
  if (!numeros(d.fecha) || !numeros(d.estibas) || !numeros(d.respuesta)) return 'Las columnas de fecha, estibas o respuesta no son válidas.';
  for (const [col, lista] of Object.entries(ESQUEMA_CERTIFICADAS.indices)) {
    const l = (d as Record<string, unknown>)[lista];
    const idx = (d as Record<string, unknown>)[col];
    if (!Array.isArray(l) || !l.every(v => typeof v === 'string' && v.length <= 120)) return `La lista ${lista} no es válida.`;
    if (!Array.isArray(idx) || idx.length !== n || !idx.every(i => Number.isInteger(i) && i >= 0 && i < l.length)) return `La columna ${col} no es válida.`;
  }
  return null;
}

// ---------- Filas, opciones y cálculos ----------

export interface FilaCertificada {
  fecha: number; cd: string; destino: string; referencia: string; estibas: number;
  /** El Id de la respuesta del Forms; las del formulario de la app van en negativo (-1, -2…) para no cruzarse. */
  respuesta: number;
  placa: string;
  /** De dónde salió: el Excel del Forms o el formulario de la app (este con el id con que se guardó, para borrarlo). */
  origen: 'forms' | 'app';
  id?: string;
}
export function filasCertificadas(c: ColumnasCertificadas): FilaCertificada[] {
  return c.fecha.map((fecha, i) => ({
    fecha, cd: c.cds[c.cd[i]], destino: c.destinos[c.destino[i]], referencia: c.referencias[c.referencia[i]], estibas: c.estibas[i], respuesta: c.respuesta[i],
    placa: c.placas?.[c.placa?.[i] ?? -1] ?? '', origen: 'forms' as const,
  }));
}

/** Las respuestas del formulario de la app (formularios_respuestas, «estibas-certificadas») como filas del módulo. */
export function filasDeFormulario(registros: readonly { id: string; creado_en: string; respuestas: Record<string, unknown> }[]): FilaCertificada[] {
  const filas: FilaCertificada[] = [];
  registros.forEach((x, i) => {
    const r = x.respuestas;
    const iso = typeof r.fecha === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(r.fecha) ? r.fecha : '';
    const estibas = Number(r.estibas);
    const cd = nombreCd(r.cd), destino = nombreDestino(r.destino);
    if (!iso || !cd || !destino || !Number.isFinite(estibas) || estibas <= 0) return;
    filas.push({
      fecha: Math.round((Date.parse(`${iso}T00:00:00Z`) - EPOCA) / 86_400_000), cd, destino, referencia: cadena(r.referencia) || 'Sin referencia', estibas,
      respuesta: -(i + 1), placa: cadena(r.placa).toUpperCase().replace(/\s+/g, ''), origen: 'app', id: x.id,
    });
  });
  return filas;
}

const porTexto = new Intl.Collator('es', { numeric: true }).compare;
/** Las plantas del cuadro (en el orden del Excel) y su orden en los gráficos. */
export const PLANTAS_CUADRO = ['Planta Palmar', 'Planta Barranquilla'] as const;
export type PlantaCuadro = (typeof PLANTAS_CUADRO)[number];
const ORDEN_DESTINOS = ['Planta Barranquilla', 'Planta Palmar', 'Planta Itagüí'];

export interface OpcionesCertificadas { desde: number | null; hasta: number | null; cds: string[]; destinos: string[]; referencias: string[] }
export function opcionesCertificadas(filas: readonly FilaCertificada[]): OpcionesCertificadas {
  let desde: number | null = null, hasta: number | null = null;
  const cds = new Set<string>(), destinos = new Set<string>(), referencias = new Set<string>();
  for (const f of filas) {
    desde = desde === null ? f.fecha : Math.min(desde, f.fecha);
    hasta = hasta === null ? f.fecha : Math.max(hasta, f.fecha);
    cds.add(f.cd); destinos.add(f.destino); referencias.add(f.referencia);
  }
  const orden = (a: string, b: string) => ((ORDEN_DESTINOS.indexOf(a) + 1 || 99) - (ORDEN_DESTINOS.indexOf(b) + 1 || 99)) || porTexto(a, b);
  return { desde, hasta, cds: [...cds].sort(porTexto), destinos: [...destinos].sort(orden), referencias: [...referencias].sort(porTexto) };
}

// Metas del mes: Meta FM (estibas en el mes) por CD y planta; la meta del día es la del mes ÷ 30.
export const ID_METAS = 'certificadas:metas';
export const DIAS_META = 30;
export type MetasCd = Record<PlantaCuadro, number | null>;
export interface ListaMetas { metas: Record<string, MetasCd> }
/** Las del Excel del equipo (hoja Regional, «Meta FM»), en su orden. */
export const METAS_INICIALES: ListaMetas = { metas: {
  'Galapa': { 'Planta Palmar': 240, 'Planta Barranquilla': 1300 },
  'Valledupar': { 'Planta Palmar': 40, 'Planta Barranquilla': 300 },
  'La Arenosa': { 'Planta Palmar': 40, 'Planta Barranquilla': 700 },
  'Riohacha': { 'Planta Palmar': 40, 'Planta Barranquilla': 220 },
  'Fonseca': { 'Planta Palmar': null, 'Planta Barranquilla': 40 },
  'Curumani': { 'Planta Palmar': null, 'Planta Barranquilla': 120 },
  'Corozal': { 'Planta Palmar': 160, 'Planta Barranquilla': 700 },
  'Monteria': { 'Planta Palmar': 120, 'Planta Barranquilla': 600 },
  'Santa Marta': { 'Planta Palmar': 200, 'Planta Barranquilla': 700 },
  'Magangue': { 'Planta Palmar': 40, 'Planta Barranquilla': 200 },
  'Turbaco': { 'Planta Palmar': 320, 'Planta Barranquilla': 700 },
} };
const metaValida = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) && v > 0 ? Math.round(v) : null);
/** Lee lo guardado; sin nada guardado, las del Excel. */
export function leerMetas(datos: unknown): ListaMetas {
  const crudo = (datos as { metas?: unknown } | null)?.metas;
  if (!crudo || typeof crudo !== 'object' || Array.isArray(crudo)) return METAS_INICIALES;
  const metas: Record<string, MetasCd> = {};
  for (const [cd, v] of Object.entries(crudo as Record<string, unknown>)) {
    if (!v || typeof v !== 'object') continue;
    const m = v as Record<string, unknown>;
    metas[cd.slice(0, 60)] = { 'Planta Palmar': metaValida(m['Planta Palmar']), 'Planta Barranquilla': metaValida(m['Planta Barranquilla']) };
  }
  return { metas };
}
/** Las metas con la de ese CD y planta cambiada (sin meta: null). */
export function conMeta(l: ListaMetas, cd: string, planta: PlantaCuadro, valor: number | null): ListaMetas {
  const antes = l.metas[cd] ?? { 'Planta Palmar': null, 'Planta Barranquilla': null };
  const nuevo = metaValida(valor);
  if (antes[planta] === nuevo) return l;
  return { metas: { ...l.metas, [cd]: { ...antes, [planta]: nuevo } } };
}

export interface FiltroCertificadas { desde: number; hasta: number; cds: readonly string[]; destinos: readonly string[]; referencias: readonly string[] }
export interface CeldaCuadro { metaFm: number | null; metaDia: number | null; metaMtd: number | null; real: number; pct: number | null }
export interface FilaCuadro { cd: string; plantas: Record<PlantaCuadro, CeldaCuadro>; general: number | null }
export interface ResultadoCertificadas {
  tarjetas: { estibas: number; respuestas: number; cds: number; cumplimiento: number | null };
  /** El cuadro de primero: el mes del último día elegido, hasta ese día (el CD lo filtra; las fechas y referencias no). */
  cuadro: { dia: number; diaDelMes: number; filas: FilaCuadro[]; regional: FilaCuadro };
  porDia: { fecha: number; estibas: number }[];
  porReferencia: { referencia: string; estibas: number }[];
  porCd: { cd: string; estibas: number; porDestino: Record<string, number> }[];
  /** Todos los meses (no le afecta el rango de fechas). */
  porMes: { mes: string; estibas: number; porDestino: Record<string, number> }[];
  porDestino: { destino: string; estibas: number }[];
  detalle: FilaCertificada[];
}

const celda = (metaFm: number | null, diaDelMes: number, real: number): CeldaCuadro => {
  const metaDia = metaFm === null ? null : metaFm / DIAS_META;
  const metaMtd = metaDia === null ? null : metaDia * diaDelMes;
  return { metaFm, metaDia, metaMtd, real, pct: metaMtd ? real / metaMtd : null };
};
const general = (p: Record<PlantaCuadro, CeldaCuadro>) => {
  const meta = (p['Planta Palmar'].metaMtd ?? 0) + (p['Planta Barranquilla'].metaMtd ?? 0);
  return meta ? (p['Planta Palmar'].real + p['Planta Barranquilla'].real) / meta : null;
};

export function calcularCertificadas(filas: readonly FilaCertificada[], f: FiltroCertificadas, metas: ListaMetas): ResultadoCertificadas {
  const cds = f.cds.length ? new Set(f.cds) : null, destinos = f.destinos.length ? new Set(f.destinos) : null, refs = f.referencias.length ? new Set(f.referencias) : null;
  const inicioMes = Math.round((Date.UTC(+isoDeDia(f.hasta).slice(0, 4), +isoDeDia(f.hasta).slice(5, 7) - 1, 1) - EPOCA) / 86_400_000);
  const diaDelMes = f.hasta - inicioMes + 1;
  const real = new Map<string, Record<PlantaCuadro, number>>();
  const porDia = new Map<number, number>(), porRef = new Map<string, number>(), porDestino = new Map<string, number>();
  const porCd = new Map<string, { estibas: number; porDestino: Record<string, number> }>();
  const porMes = new Map<string, { estibas: number; porDestino: Record<string, number> }>();
  const respuestas = new Set<number>(), cdsVistos = new Set<string>();
  const detalle: FilaCertificada[] = [];
  let total = 0;
  for (const x of filas) {
    if (cds && !cds.has(x.cd)) continue;
    // El cuadro: mes a la fecha del último día elegido, por planta.
    if (x.fecha >= inicioMes && x.fecha <= f.hasta && (x.destino === 'Planta Palmar' || x.destino === 'Planta Barranquilla')) {
      const r = real.get(x.cd) ?? { 'Planta Palmar': 0, 'Planta Barranquilla': 0 };
      r[x.destino] += x.estibas;
      real.set(x.cd, r);
    }
    if ((destinos && !destinos.has(x.destino)) || (refs && !refs.has(x.referencia))) continue;
    const mes = isoDeDia(x.fecha).slice(0, 7);
    const m = porMes.get(mes) ?? { estibas: 0, porDestino: {} };
    m.estibas += x.estibas; m.porDestino[x.destino] = (m.porDestino[x.destino] ?? 0) + x.estibas;
    porMes.set(mes, m);
    if (x.fecha < f.desde || x.fecha > f.hasta) continue;
    total += x.estibas;
    respuestas.add(x.respuesta); cdsVistos.add(x.cd);
    porDia.set(x.fecha, (porDia.get(x.fecha) ?? 0) + x.estibas);
    porRef.set(x.referencia, (porRef.get(x.referencia) ?? 0) + x.estibas);
    porDestino.set(x.destino, (porDestino.get(x.destino) ?? 0) + x.estibas);
    const c = porCd.get(x.cd) ?? { estibas: 0, porDestino: {} };
    c.estibas += x.estibas; c.porDestino[x.destino] = (c.porDestino[x.destino] ?? 0) + x.estibas;
    porCd.set(x.cd, c);
    detalle.push(x);
  }

  // Filas del cuadro: los CD con meta, en el orden de las metas (el del Excel), y después los que enviaron sin meta.
  const conMetas = Object.keys(metas.metas).filter(cd => !cds || cds.has(cd));
  const sinMeta = [...real.keys()].filter(cd => !metas.metas[cd]).sort(porTexto);
  const filasCuadro: FilaCuadro[] = [...conMetas, ...sinMeta].map(cd => {
    const m = metas.metas[cd] ?? { 'Planta Palmar': null, 'Planta Barranquilla': null };
    const r = real.get(cd) ?? { 'Planta Palmar': 0, 'Planta Barranquilla': 0 };
    const plantas = { 'Planta Palmar': celda(m['Planta Palmar'], diaDelMes, r['Planta Palmar']), 'Planta Barranquilla': celda(m['Planta Barranquilla'], diaDelMes, r['Planta Barranquilla']) };
    return { cd, plantas, general: general(plantas) };
  });
  const suma = (p: PlantaCuadro): CeldaCuadro => {
    const metaFm = filasCuadro.reduce((s, x) => s + (x.plantas[p].metaFm ?? 0), 0);
    return celda(metaFm || null, diaDelMes, filasCuadro.reduce((s, x) => s + x.plantas[p].real, 0));
  };
  const regionalPlantas = { 'Planta Palmar': suma('Planta Palmar'), 'Planta Barranquilla': suma('Planta Barranquilla') };
  const regional: FilaCuadro = { cd: 'Regional', plantas: regionalPlantas, general: general(regionalPlantas) };

  const deMayor = <T extends { estibas: number }>(a: T, b: T) => b.estibas - a.estibas;
  const dias: { fecha: number; estibas: number }[] = [];
  for (let d = f.desde; d <= f.hasta; d++) dias.push({ fecha: d, estibas: porDia.get(d) ?? 0 });
  return {
    tarjetas: { estibas: total, respuestas: respuestas.size, cds: cdsVistos.size, cumplimiento: regional.general },
    cuadro: { dia: f.hasta, diaDelMes, filas: filasCuadro, regional },
    porDia: dias,
    porReferencia: [...porRef].map(([referencia, estibas]) => ({ referencia, estibas })).sort((a, b) => deMayor(a, b) || porTexto(a.referencia, b.referencia)),
    porCd: [...porCd].map(([cd, v]) => ({ cd, ...v })).sort((a, b) => deMayor(a, b) || porTexto(a.cd, b.cd)),
    porMes: [...porMes].map(([mes, v]) => ({ mes, ...v })).sort((a, b) => a.mes.localeCompare(b.mes)),
    porDestino: [...porDestino].map(([destino, estibas]) => ({ destino, estibas })).sort((a, b) => (ORDEN_DESTINOS.indexOf(a.destino) + 1 || 99) - (ORDEN_DESTINOS.indexOf(b.destino) + 1 || 99) || deMayor(a, b)),
    detalle: detalle.sort((a, b) => b.fecha - a.fecha || b.respuesta - a.respuesta || porTexto(a.cd, b.cd)),
  };
}

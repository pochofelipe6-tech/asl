// Walle: el asistente de la operación. Hecha desde cero, sin servicios de afuera: entiende preguntas en español sobre los
// datos de la app (Inventario, Estibas, Bajas, WIP, OFE…), las calcula con las mismas fórmulas de cada módulo y responde
// con la cifra exacta, la fecha y de dónde sale. Aprende por su cuenta el vocabulario de los datos (CD, SKU, categorías, plantas,
// motivos…) y lo que le enseñan los usuarios (datos, sinónimos y respuestas), que se guarda en el servidor.
// Cada módulo se describe como una «vista» (src/shared/sora-modulos.ts); aquí está el motor, que no depende del navegador.
import { MESES, diaDeIso, fechaDeDia, isoDeDia } from './t1.ts';
import { semanaDeDia } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';
import { resumenBloqueos } from './bloqueados.ts';
import { tiposNombrados } from './sora-archivos.ts';
import { NOMBRE_GRUPO, grupoDeRuta, grupoPedido, ordenDeRuta } from './sora-explicacion.ts';
import type { DetalleResumen, GrupoModulo } from './sora-explicacion.ts';

// ---------- Texto ----------

/** Minúsculas, sin tildes ni signos; deja «/» entre números para las fechas y junta «d+1» en «d1». */
export function normalizar(texto: string): string {
  return texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
    .replace(/\bd\s*\+\s*1\b/g, 'd1')
    .replace(/(\d)\s*[-.]\s*(\d)/g, '$1/$2')
    .replace(/%/g, ' porciento ')
    // Su nombre, escrito o dictado: «Walle», «wall e», «Wally», «Guali»…
    .replace(/\b(?:wall[^a-z0-9]*e|wally|wallie|wali|guali|uoli)\b/g, 'walle')
    .replace(/[^a-z0-9/ñ]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}
/** Singular sencillo para comparar («tránsitos» = «tránsito», «CDs» = «CD»). */
export const raiz = (p: string) => (p.length > 3 && p.endsWith('s') && !/\d/.test(p) ? p.slice(0, -1) : p);
const palabras = (t: string) => t.split(' ').filter(Boolean);

/** Distancia de edición (para perdonar errores al escribir). */
export function distancia(a: string, b: string): number {
  if (a === b) return 0;
  if (Math.abs(a.length - b.length) > 2) return 3;
  let previa = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const fila = [i];
    for (let j = 1; j <= b.length; j++) fila[j] = Math.min(previa[j] + 1, fila[j - 1] + 1, previa[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    previa = fila;
  }
  return previa[b.length];
}
const tolerancia = (p: string) => (p.length >= 8 ? 2 : p.length >= 5 ? 1 : 0);

/** Palabras que no dicen qué dato se pide. */
// (Los renglones se juntan antes de partir: si no, la última palabra de cada renglón quedaba pegada al salto de línea.)
export const VACIAS = new Set(palabras(`de del la las el los en y o a al que cual cuales cuanto cuanta cuantos cuantas como es son hay tiene tienen tenemos
  tengo esta estan estamos estaba fue fueron hubo va van para por con sin me mi dime dame decime muestrame muestra ensename quiero saber
  sobre un una unos unas lo le les se su sus todo toda todos todas favor porfa porfavor walle sora oye hola buenas buenos dias tardes noches
  regional norte dato datos cifra numero cantidad cuanto cual hoy ahora actual actualmente total general hay tenia teniamos tuvo tuvimos
  ver puedes podrias puede necesito quisiera saberlo informacion info reporte valor nivel este esta ese esa eso esto ya bien mas menos
  mayor menor top primeros primeras ultimos ultimas dia fecha semana mes ano entre desde hasta cada respecto segun donde cuando quien
  please gracias ok okey bueno entonces tambien igual misma mismo aqui alla facturaron facturo facturamos facturado facturada
  salieron salio llegaron llego registraron registro dieron dio queda quedan quedo lleva llevamos llevan vamos ha han habia
  hubieron tuvieron tenian cerramos cerro manejamos maneja manejan muestran mirar revisar consultar dimelo porfis plis urgente rapido
  regalame regalanos pasame pasanos pasas das mandame mandanos enviame cuentame`.replace(/\s+/g, ' ')));

// ---------- Fechas ----------

const NOMBRES_MES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const MES_RE = '(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)';
const numeroMes = (m: string) => (m === 'setiembre' ? 8 : NOMBRES_MES.indexOf(m));
const DIAS = ['domingo', 'lunes', 'martes', 'miercoles', 'jueves', 'viernes', 'sabado'];

/** Un periodo pedido: un día o un rango (días de Excel, como en toda la app). */
export interface Periodo { desde: number; hasta: number; texto: string; unDia: boolean }

const formatoFecha = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' });
export const textoDia = (dia: number) => formatoFecha.format(fechaDeDia(dia));
export const textoMes = (mes: string) => `${MESES[Number(mes.slice(5, 7)) - 1]} ${mes.slice(0, 4)}`;
const dia = (anio: number, mes: number, d: number) => diaDeIso(`${anio}-${String(mes + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`);
const finDeMes = (anio: number, mes: number) => dia(anio, mes + 1, 1) - 1;
const partes = (d: number) => { const f = fechaDeDia(d); return { anio: f.getUTCFullYear(), mes: f.getUTCMonth(), dia: f.getUTCDate(), semana: f.getUTCDay() }; };
const lunesDe = (d: number) => d - ((partes(d).semana + 6) % 7);
const anioDe = (texto: string | undefined, hoy: number) => {
  if (!texto) return partes(hoy).anio;
  const n = Number(texto);
  return n < 100 ? 2000 + n : n;
};
/** Un mes sin año: el de este año, o el del año pasado si todavía no llega. */
const mesSinAnio = (mes: number, hoy: number) => { const p = partes(hoy); return mes > p.mes ? p.anio - 1 : p.anio; };

/** Busca en el texto (ya normalizado) un periodo y lo quita. hoy: el día de hoy (día de Excel). */
export function leerPeriodo(texto: string, hoy: number): { periodo: Periodo | null; resto: string } {
  let periodo: Periodo | null = null;
  let resto = ` ${texto} `;
  const probar = (re: RegExp, armar: (m: RegExpExecArray) => Periodo | null) => {
    if (periodo) return;
    const m = re.exec(resto);
    if (!m) return;
    const p = armar(m);
    if (!p) return;
    periodo = p;
    resto = resto.slice(0, m.index) + ' ' + resto.slice(m.index + m[0].length);
  };
  const unDia = (d: number, texto = textoDia(d)): Periodo => ({ desde: d, hasta: d, texto, unDia: true });
  const rango = (desde: number, hasta: number, texto: string): Periodo => ({ desde: Math.min(desde, hasta), hasta: Math.max(desde, hasta), texto, unDia: desde === hasta });
  /** «15/12», «15/12/2026», «15 de diciembre», «15 de diciembre de 2026», «15» (con el mes de otra fecha). */
  const FECHA = `(\\d{1,2})(?:/(\\d{1,2})(?:/(\\d{2,4}))?)?(?: de ${MES_RE}(?: (?:de |del )?(\\d{4}))?)?`;
  const fechaDe = (d: string, m?: string, a?: string, nombreMes?: string, a2?: string, mesPorDefecto?: { mes: number; anio: number }): number | null => {
    const n = Number(d);
    let mes: number, anio: number;
    if (m) { mes = Number(m) - 1; anio = a ? anioDe(a, hoy) : mesSinAnio(mes, hoy); }
    else if (nombreMes) { mes = numeroMes(nombreMes); anio = a2 ? Number(a2) : mesSinAnio(mes, hoy); }
    else if (mesPorDefecto) { mes = mesPorDefecto.mes; anio = mesPorDefecto.anio; }
    else { const p = partes(hoy); mes = n > p.dia ? (p.mes + 11) % 12 : p.mes; anio = n > p.dia && p.mes === 0 ? p.anio - 1 : p.anio; }
    if (mes < 0 || mes > 11 || n < 1 || n > 31) return null;
    const r = dia(anio, mes, n);
    return Number.isFinite(r) && partes(r).mes === mes ? r : null;
  };

  // Rangos: «del 1 al 15 de diciembre», «desde el 01/12 hasta el 15/12», «entre el 1/12 y el 10/12».
  probar(new RegExp(` (?:del|desde el|desde|entre el|entre) (?:dia )?${FECHA} (?:al|hasta el|hasta|y el|a) (?:dia )?${FECHA} `), m => {
    const hasta = fechaDe(m[6], m[7], m[8], m[9], m[10]);
    if (hasta === null) return null;
    const ph = partes(hasta);
    const desde = fechaDe(m[1], m[2], m[3], m[4], m[5], m[2] || m[4] ? undefined : { mes: ph.mes, anio: ph.anio });
    return desde === null ? null : rango(desde, hasta, `del ${textoDia(Math.min(desde, hasta))} al ${textoDia(Math.max(desde, hasta))}`);
  });
  probar(/ (?:en )?(?:los |las )?ultim[oa]s? (\d{1,3}) dias /, m => { const n = Math.max(1, Number(m[1])); return rango(hoy - n + 1, hoy, `últimos ${n} días (${textoDia(hoy - n + 1)} al ${textoDia(hoy)})`); });
  probar(/ (?:en )?(?:la )?ultima semana /, () => rango(hoy - 6, hoy, `últimos 7 días (${textoDia(hoy - 6)} al ${textoDia(hoy)})`));
  // Un día con su mes: «15/12», «15/12/2026», «15 de diciembre», «diciembre 15».
  probar(/ (?:el |del |dia |el dia )?(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))? /, m => { const d = fechaDe(m[1], m[2], m[3]); return d === null ? null : unDia(d); });
  probar(new RegExp(` (?:el |del |dia |el dia )?(\\d{1,2}) de ${MES_RE}(?: (?:de |del )?(\\d{4}))? `), m => { const d = fechaDe(m[1], undefined, undefined, m[2], m[3]); return d === null ? null : unDia(d); });
  probar(new RegExp(` ${MES_RE} (\\d{1,2})(?: (?:de |del )?(\\d{4}))? `), m => { const d = fechaDe(m[2], undefined, undefined, m[1], m[3]); return d === null ? null : unDia(d); });
  // Semanas.
  probar(/ (?:en )?(?:esta|la) semana(?: actual| en curso)? (?!pasada|anterior)/, () => { const l = lunesDe(hoy); return rango(l, hoy, `esta semana (${textoDia(l)} al ${textoDia(hoy)})`); });
  probar(/ (?:en )?(?:la )?semana (?:pasada|anterior) /, () => { const l = lunesDe(hoy) - 7; return rango(l, l + 6, `la semana pasada (${textoDia(l)} al ${textoDia(l + 6)})`); });
  probar(/ (?:en )?(?:la )?semana (\d{1,2})(?: (?:de |del )?(\d{4}))? /, m => {
    const n = Number(m[1]), anio = m[2] ? Number(m[2]) : partes(hoy).anio;
    if (n < 1 || n > 53) return null;
    const enero4 = dia(anio, 0, 4), lunes = lunesDe(enero4) + (n - 1) * 7;
    if (semanaDeDia(lunes) !== n) return null;
    return rango(lunes, lunes + 6, `la semana ${n} (${textoDia(lunes)} al ${textoDia(lunes + 6)})`);
  });
  // Meses.
  probar(/ (?:en )?(?:este|el) mes(?: actual| en curso)? (?!pasado|anterior)| en lo que va del mes | mtd /, () => {
    const p = partes(hoy), desde = dia(p.anio, p.mes, 1);
    return rango(desde, hoy, `este mes (${textoDia(desde)} al ${textoDia(hoy)})`);
  });
  probar(/ (?:en )?(?:el )?mes (?:pasado|anterior) /, () => {
    const p = partes(hoy), mes = (p.mes + 11) % 12, anio = p.mes === 0 ? p.anio - 1 : p.anio;
    return rango(dia(anio, mes, 1), finDeMes(anio, mes), `${NOMBRES_MES[mes]} ${anio}`);
  });
  probar(new RegExp(` (?:en |de |del |durante )?(?:el )?(?:mes de )?${MES_RE}(?: (?:de |del )?(\\d{4}))? `), m => {
    const mes = numeroMes(m[1]), anio = m[2] ? Number(m[2]) : mesSinAnio(mes, hoy);
    return rango(dia(anio, mes, 1), finDeMes(anio, mes), `${NOMBRES_MES[mes]} ${anio}`);
  });
  // Años.
  probar(/ (?:en )?(?:este|el) ano(?: actual| en curso)? | en lo que va del ano | ytd /, () => { const desde = dia(partes(hoy).anio, 0, 1); return rango(desde, hoy, `este año (${textoDia(desde)} al ${textoDia(hoy)})`); });
  probar(/ (?:en |del |de |durante )(?:el )?(?:ano )?(20\d{2}) /, m => { const a = Number(m[1]); return rango(dia(a, 0, 1), dia(a, 11, 31), `el año ${a}`); });
  // Días con nombre.
  probar(/ (?:hoy|ahorita|ahora|actualmente|en este momento|al dia de hoy) /, () => unDia(hoy, `hoy (${textoDia(hoy)})`));
  probar(/ (?:antier|anteayer|antes de ayer) /, () => unDia(hoy - 2, `antier (${textoDia(hoy - 2)})`));
  probar(/ ayer /, () => unDia(hoy - 1, `ayer (${textoDia(hoy - 1)})`));
  probar(/ (?:el |del )?(?:dia )?(?:pasado )?(lunes|martes|miercoles|jueves|viernes|sabado|domingo)(?: pasado)? /, m => {
    const objetivo = DIAS.indexOf(m[1]);
    let d = hoy - 1;
    while (partes(d).semana !== objetivo) d--;
    return unDia(d, `el ${m[1]} ${textoDia(d)}`);
  });
  probar(/ (?:el dia|el|del dia) (\d{1,2}) (?!dias|primeros|primeras|mejores|peores|sku|cd)/, m => { const d = fechaDe(m[1]); return d === null ? null : unDia(d); });
  return { periodo, resto: resto.replace(/\s+/g, ' ').trim() };
}

// ---------- Vistas: cómo se describe cada módulo ----------

export type Formato = 'hl' | 'entero' | 'pesos' | 'pct' | 'dias' | 'horas' | 'decimal';
/**
 * foto: se mide en un día (sin fecha, el último con datos; en un rango, el último día del rango).
 * flujo: se suma en el periodo (sin fecha, el mes más reciente con datos). promedio: igual que flujo, pero es un promedio.
 */
export type Tiempo = 'foto' | 'flujo' | 'promedio';
export interface Medida<T> {
  clave: string; nombre: string; sinonimos: string[]; formato: Formato; tiempo: Tiempo;
  calcular: (filas: readonly T[]) => number | null;
  /** Cómo sale la cifra (se muestra con la respuesta). */
  formula?: string;
  /** false si un valor alto es malo (para «mejor» y «peor»). */
  altoEsBueno?: boolean;
}
/** Las dimensiones con el mismo nombre en todas las vistas, para «por CD», «qué SKU», «cada planta»… */
export const DIMENSIONES: Record<string, string[]> = {
  cd: ['cd', 'centro', 'centro de distribucion', 'bodega', 'sede', 'origen', 'centro de origen', 'deposito'],
  planta: ['planta', 'destino', 'cerveceria', 'planta destino'],
  producto: ['sku', 'producto', 'material', 'referencia', 'item', 'articulo', 'codigo'],
  categoria: ['categoria'],
  canal: ['canal'],
  empaque: ['empaque', 'presentacion'],
  portafolio: ['portafolio'],
  gerencia: ['gerencia', 'zona'],
  dia: ['dia', 'fecha', 'diario', 'diaria'],
  semana: ['semana', 'semanal'],
  mes: ['mes', 'meses', 'mensual'],
  motivo: ['motivo', 'causa', 'razon'],
  grupo: ['grupo', 'tipo de baja', 'tipo'],
  maquina: ['maquina', 'montacarga', 'equipo', 'forklift'],
  turno: ['turno'],
  documento: ['factura', 'documento', 'doc'],
  ol: ['ol', 'operador logistico', 'operador'],
  almacen: ['almacen', 'alm'],
};
export interface Dimension<T> {
  clave: string; nombre: string; plural: string;
  valor: (f: T) => string;
  /** Otros nombres de un valor (normalizados), p. ej. el código de centro AV13 para Corozal. */
  alias?: Map<string, string>;
  /** Se reconoce por cualquier palabra de su nombre (descripciones de producto) y por su código. */
  porPalabras?: { codigo: (f: T) => string };
  /** Sus valores no se buscan en la pregunta (solo sirve para agrupar). */
  noBuscar?: boolean;
  /** Valores que son números y sí se buscan (códigos largos). */
  numerica?: boolean;
}
/** Una línea del seguimiento. «principal»: va también en el resumen general (además de las alertas). */
export interface Linea { texto: string; nivel?: 'alerta' | 'bien' | 'info'; principal?: boolean }
/**
 * Lo que se sabe de un módulo cuyos datos Walle no estudia completos (T1, IF, Forecast, Preventas…): sus líneas para el
 * resumen general, armadas en el navegador con lo liviano de cada módulo. Sin líneas: el módulo aún no tiene datos.
 */
export interface ResumenModulo { modulo: string; ruta: string; claves: string[]; lineas: Linea[] }
export interface EstadoVista { clave: string; nombre: string; sinonimos: string[]; explicacion: string }
export interface MaterialEstado { cd: string; codigo: string; descripcion: string; estado: string; columnas: (string | number | null)[] }
export interface Vista<T> {
  id: string; nombre: string; ruta: string;
  /** Palabras que nombran el módulo. */
  claves: string[];
  fuente: string;
  /** Texto de la última carga (lo pone la página). */
  carga?: string;
  filas: readonly T[];
  dia: (f: T) => number;
  medidas: Medida<T>[];
  dimensiones: Dimension<T>[];
  porDefecto: string;
  /** Si «cuántos X» cuenta en un día (inventario) o en el periodo. */
  conteo: Tiempo;
  /** Filtro de siempre según lo pedido (el inventario deja afuera las plantas si no se nombra un CD). */
  base?: (filtraCd: boolean) => ((f: T) => boolean) | null;
  /** Estados por SKU (cobertura del inventario: quiebre, bajo safety, sobre el máximo…). */
  estados?: EstadoVista[];
  materialesEnEstado?: (filasDelDia: readonly T[], dia: number, filtraCd: boolean) => MaterialEstado[];
  columnasEstado?: { titulo: string; formato: Formato }[];
  /** Lo que Walle ve por su cuenta en el seguimiento diario. */
  seguimiento?: () => Linea[];
  /** Medidas que Walle estudia por su cuenta día a día (por CD y en total) para aprender qué es lo normal. */
  vigilar?: string[];
}
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type VistaCualquiera = Vista<any>;

// ---------- Lo que Walle aprende por su cuenta (lo calcula src/shared/sora-autoestudio.ts) ----------

/** Lo normal de una medida en un CD (o en total), aprendido de su serie diaria. */
export interface Patron {
  vista: string; medida: string; nombre: string; formato: Formato; tiempo: Tiempo;
  /** El CD, o null para el total (la regional, sin plantas). */
  ambito: string | null;
  /** Días con dato que se estudiaron. */
  dias: number;
  /** Rango normal: percentil 10, mediana y percentil 90 de los días anteriores al último. */
  bajo: number; medio: number; alto: number;
  ultimo: { dia: number; valor: number };
  /** Promedio (o suma, si la medida se suma en el tiempo) de los últimos 7 días y de los 7 anteriores. */
  semana: number | null; semanaAntes: number | null;
  serie: [number, number][];
}
export type TipoHallazgo = 'fuera' | 'racha' | 'tendencia' | 'record' | 'semana' | 'lider' | 'rango' | 'sin-datos';
export interface Hallazgo {
  vista: string; modulo: string; ruta: string; tipo: TipoHallazgo;
  texto: string; nivel: 'alerta' | 'bien' | 'info';
  /** Qué tan importante es (para ordenar). */
  peso: number;
  /** La medida y el CD de los que habla (null: el total), si es de uno. */
  medida?: string; ambito?: string | null;
}
export interface Aprendizaje { hoy: number; patrones: Patron[]; hallazgos: Hallazgo[]; cifras: number; ms: number }

/** El patrón aprendido de una medida en un CD (o en total). */
export const patronDe = (a: Aprendizaje | null | undefined, vista: string, medida: string, ambito: string | null) =>
  a?.patrones.find(p => p.vista === vista && p.medida === medida && p.ambito === ambito) ?? null;

/**
 * Cuánto cambió la última semana frente a la anterior: en puntos si es un porcentaje, si no en %. null si no hay las
 * dos semanas.
 */
export function cambioSemanal(p: Patron): number | null {
  if (p.semana === null || p.semanaAntes === null) return null;
  if (p.formato === 'pct') return (p.semana - p.semanaAntes) * 100;
  return p.semanaAntes ? (p.semana - p.semanaAntes) / Math.abs(p.semanaAntes) * 100 : null;
}
/** Desde cuánto cambio semanal se dice que una cifra «viene subiendo» o «bajando». */
export const umbralTendencia = (p: Pick<Patron, 'formato' | 'tiempo'>) => (p.formato === 'pct' ? 3 : p.tiempo === 'flujo' ? 15 : 8);
/** «+4,8 %» o, en porcentajes, «+3,1 pts». */
export const textoCambio = (d: number, f: Formato) => `${d >= 0 ? '+' : '−'}${Math.abs(d).toLocaleString('es-CO', { maximumFractionDigits: 1 })}${f === 'pct' ? ' pts' : ' %'}`;

/** «dentro de lo normal», «por encima de lo normal»… según el rango aprendido. */
export function comparar(p: Patron, valor: number): 'dentro' | 'encima' | 'debajo' {
  return valor > p.alto ? 'encima' : valor < p.bajo ? 'debajo' : 'dentro';
}

// ---------- Formatos ----------

const num = (v: number, decimales: number) => v.toLocaleString('es-CO', { minimumFractionDigits: decimales, maximumFractionDigits: decimales });
export function formatear(v: number | null | undefined, f: Formato): string {
  if (v === null || v === undefined || !Number.isFinite(v)) return 'sin dato';
  switch (f) {
    case 'hl': return `${num(v, v !== 0 && Math.abs(v) < 1 ? 2 : 1)} HL`;
    case 'entero': return num(Math.round(v), 0);
    case 'pesos': return `${v < 0 ? '−' : ''}$${num(Math.abs(Math.round(v)), 0)}`;
    case 'pct': return `${num(v * 100, 1)} %`;
    case 'dias': return `${num(v, 1)} días`;
    case 'horas': return `${num(v, 1)} h`;
    default: return num(v, 2);
  }
}
const corto = (v: number | null, f: Formato) => (f === 'pesos' && v !== null && Math.abs(v) >= 1e6 ? `${v < 0 ? '−' : ''}$${num(Math.abs(v) / 1e6, 1)} M` : formatear(v, f));

// ---------- Índice de frases (con perdón de errores al escribir) ----------

interface Frase<D> { tokens: string[]; dato: D; difusa: boolean }
class Indice<D> {
  private porPrimera = new Map<string, Frase<D>[]>();
  private difusas: Frase<D>[] = [];
  /** Palabras de sus frases. */
  readonly vocabulario = new Set<string>();
  /** Palabras que ya significan algo exacto («planta»): nunca se leen como otra parecida («plata»). */
  conocidas: ReadonlySet<string> = new Set();
  agregar(frase: string, dato: D, difusa = false) {
    const tokens = palabras(normalizar(frase)).map(raiz);
    if (!tokens.length) return;
    for (const t of tokens) this.vocabulario.add(t);
    const f = { tokens, dato, difusa: difusa && tokens.some(t => tolerancia(t) > 0) };
    const lista = this.porPrimera.get(tokens[0]);
    if (lista) lista.push(f); else this.porPrimera.set(tokens[0], [f]);
    if (f.difusa) this.difusas.push(f);
  }
  /** Coincidencias que no se pisan, las más largas primero. usados marca las palabras ya tomadas. */
  buscar(tokens: readonly string[], usados: boolean[]): { inicio: number; fin: number; dato: D }[] {
    const candidatos: { inicio: number; fin: number; dato: D }[] = [];
    const encaja = (f: Frase<D>, i: number, difusa: boolean) => {
      if (i + f.tokens.length > tokens.length) return false;
      for (let k = 0; k < f.tokens.length; k++) {
        const a = tokens[i + k], b = f.tokens[k];
        if (usados[i + k]) return false;
        if (a !== b && !(difusa && tolerancia(b) > 0 && !/\d/.test(a) && !VACIAS.has(a) && !this.conocidas.has(a) && distancia(a, b) <= tolerancia(b))) return false;
      }
      return true;
    };
    for (let i = 0; i < tokens.length; i++) {
      for (const f of this.porPrimera.get(tokens[i]) ?? []) if (encaja(f, i, f.difusa)) candidatos.push({ inicio: i, fin: i + f.tokens.length, dato: f.dato });
      for (const f of this.difusas) if (f.tokens[0] !== tokens[i] && encaja(f, i, true)) candidatos.push({ inicio: i, fin: i + f.tokens.length, dato: f.dato });
    }
    candidatos.sort((a, b) => (b.fin - b.inicio) - (a.fin - a.inicio) || a.inicio - b.inicio);
    const elegidos: typeof candidatos = [];
    for (const c of candidatos) {
      let libre = true;
      for (let k = c.inicio; k < c.fin; k++) if (usados[k]) { libre = false; break; }
      if (!libre) continue;
      for (let k = c.inicio; k < c.fin; k++) usados[k] = true;
      elegidos.push(c);
    }
    return elegidos.sort((a, b) => a.inicio - b.inicio);
  }
}

// ---------- Lo que se sabe de cada vista (se arma una vez por carga) ----------

interface ValorDim { dim: string; valor: string }
interface Lexico {
  valores: Indice<ValorDim>;
  /** Palabra de producto → valores (claves de producto) que la tienen. */
  palabrasProducto: Map<string, Set<string>>;
  codigos: Map<string, string>;
  productoDim: string | null;
}
const lexicos = new WeakMap<VistaCualquiera, Lexico>();
function lexico(v: VistaCualquiera): Lexico {
  const listo = lexicos.get(v);
  if (listo) return listo;
  const valores = new Indice<ValorDim>();
  const palabrasProducto = new Map<string, Set<string>>();
  const codigos = new Map<string, string>();
  let productoDim: string | null = null;
  for (const d of v.dimensiones) {
    if (d.noBuscar) continue;
    if (d.porPalabras) {
      productoDim = d.clave;
      const vistos = new Set<string>();
      for (const f of v.filas) {
        const nombre = d.valor(f);
        if (vistos.has(nombre)) continue;
        vistos.add(nombre);
        const codigo = d.porPalabras.codigo(f);
        if (codigo) codigos.set(normalizar(codigo), nombre);
        for (const p of palabras(normalizar(nombre))) {
          if (p.length < 2 || VACIAS.has(p)) continue;
          const r = raiz(p);
          let s = palabrasProducto.get(r);
          if (!s) { s = new Set(); palabrasProducto.set(r, s); }
          s.add(nombre);
        }
      }
      continue;
    }
    const vistos = new Set<string>();
    for (const f of v.filas) {
      const valor = d.valor(f);
      if (!valor || vistos.has(valor)) continue;
      vistos.add(valor);
      const n = normalizar(valor);
      if (!n || (!d.numerica && /^\d+$/.test(n)) || n.length < 2) continue;
      valores.agregar(n, { dim: d.clave, valor }, n.length >= 5);
    }
    for (const [alias, valor] of d.alias ?? []) if (vistos.has(valor)) valores.agregar(alias, { dim: d.clave, valor });
  }
  const l = { valores, palabrasProducto, codigos, productoDim };
  lexicos.set(v, l);
  return l;
}

// ---------- Entender la pregunta ----------

export interface Filtro { dim: string; nombre: string; valores: Set<string>; texto: string }
export interface Consulta {
  vista: VistaCualquiera;
  medida: Medida<unknown>;
  filtros: Filtro[];
  periodo: Periodo | null;
  agrupar: string | null;
  orden: 'desc' | 'asc' | null;
  limite: number | null;
  /** Estado de cobertura pedido (inventario). */
  estado: EstadoVista | null;
  /** «cuántos SKU en quiebre» (cuenta) o la lista. */
  contar: boolean;
  /** Palabras que no se entendieron. */
  sinEntender: string[];
  /** Se nombró la medida (no es la de la vista por defecto ni la heredada). */
  medidaExplicita: boolean;
  /** La pregunta trae algo propio que se entendió (no solo lo heredado de la anterior). */
  claro: boolean;
}

const RE_DESC = /\b(mas alto|mas alta|mas altos|mas altas|mas|mayor|mayores|maximo|maxima|top|lider)\b/;
const RE_ASC = /\b(mas bajo|mas baja|mas bajos|mas bajas|menos|menor|menores|minimo|minima)\b/;
const RE_MEJOR = /\b(mejor|mejores)\b/;
const RE_PEOR = /\b(peor|peores)\b/;
/** Palabras antes de una dimensión que piden verla por partes: «por CD», «cada planta», «qué SKU», «top 5 SKU». */
const PIDE_GRUPOS = new Set(['por', 'cada', 'que', 'cual', 'cuales', 'segun', 'ranking', 'lista', 'listado', 'top', 'q']);

/** Índices de las frases de medidas, módulos, estados y dimensiones de todas las vistas. */
interface DatoMedida { vista: VistaCualquiera; medida: Medida<unknown> }
interface Indices { medidas: Indice<DatoMedida[]>; modulos: Indice<VistaCualquiera>; estados: Indice<{ vista: VistaCualquiera; estado: EstadoVista }>; dims: Indice<string>; conocidas: ReadonlySet<string> }
const indicesVistas = new WeakMap<readonly VistaCualquiera[], Indices>();
function indices(vistas: readonly VistaCualquiera[]): Indices {
  const listo = indicesVistas.get(vistas);
  if (listo) return listo;
  const medidas = new Indice<DatoMedida[]>(), modulos = new Indice<VistaCualquiera>(), estados = new Indice<{ vista: VistaCualquiera; estado: EstadoVista }>(), dims = new Indice<string>();
  // Una misma frase puede ser medida de varios módulos («unidades», «carga»): se guarda una vez con todos.
  const porFrase = new Map<string, DatoMedida[]>();
  for (const v of vistas) {
    for (const m of v.medidas) for (const s of m.sinonimos) {
      const k = palabras(normalizar(s)).map(raiz).join(' ');
      const l = porFrase.get(k);
      if (l) { if (!l.some(x => x.vista === v)) l.push({ vista: v, medida: m }); } else porFrase.set(k, [{ vista: v, medida: m }]);
    }
    for (const c of v.claves) modulos.agregar(c, v, true);
    for (const e of v.estados ?? []) for (const s of e.sinonimos) estados.agregar(s, { vista: v, estado: e }, true);
  }
  for (const [k, l] of porFrase) medidas.agregar(k, l, true);
  for (const [clave, sin] of Object.entries(DIMENSIONES)) for (const s of sin) dims.agregar(s, clave, true);
  const conocidas = new Set([...medidas.vocabulario, ...modulos.vocabulario, ...estados.vocabulario, ...dims.vocabulario]);
  for (const x of [medidas, modulos, estados, dims]) x.conocidas = conocidas;
  const r = { medidas, modulos, estados, dims, conocidas };
  indicesVistas.set(vistas, r);
  return r;
}

const conteoDe = (v: VistaCualquiera, d: Dimension<unknown>): Medida<unknown> => ({
  clave: `conteo:${d.clave}`, nombre: `Cantidad de ${d.plural}`, sinonimos: [], formato: 'entero', tiempo: v.conteo,
  calcular: filas => new Set(filas.map(f => d.valor(f)).filter(Boolean)).size,
});

/**
 * Convierte la pregunta (ya normalizada, sin la parte de fechas) en una consulta. previa: la consulta anterior de la
 * conversación, para entender «¿y en Santa Marta?» o «¿y ayer?».
 */
export function entender(texto: string, periodo: Periodo | null, vistas: readonly VistaCualquiera[], previa: Consulta | null): Consulta | null {
  const ix = indices(vistas);
  const crudas = palabras(texto);
  const tokens = crudas.map(raiz);
  const usados = tokens.map(() => false);
  let limite: number | null = null;
  const mLimite = /\b(?:top|los|las|primeros|primeras|mejores|peores)\s+(\d{1,3})\b|\b(\d{1,3})\s+(?:primeros|primeras|mejores|peores|mas|menos|cd|cds|sku|skus|producto|productos|centros|plantas|referencias|materiales|motivos|maquinas|montacargas)\b/.exec(texto);
  if (mLimite) {
    limite = Math.min(200, Math.max(1, Number(mLimite[1] ?? mLimite[2])));
    const n = mLimite[1] ?? mLimite[2];
    const i = crudas.indexOf(n);
    if (i >= 0) usados[i] = true;
  }

  // «más bajo/alta…» se lee antes que las medidas: si no, «baja» se tomaría por el módulo Bajas. «más bajas» es orden si
  // la pregunta nombra otra medida («las usabilidades más bajas»); si no, es el módulo («qué CD tiene más bajas»).
  let ordenPrevio: 'asc' | 'desc' | null = null;
  let tentativo = -1;
  for (let i = 0; i + 1 < crudas.length && ordenPrevio === null; i++) {
    if (crudas[i] !== 'mas' || usados[i] || usados[i + 1]) continue;
    const sig = crudas[i + 1];
    if (!/^(bajo|baja|bajos|bajas|alto|alta|altos|altas)$/.test(sig)) continue;
    ordenPrevio = sig.startsWith('baj') ? 'asc' : 'desc';
    usados[i] = usados[i + 1] = true;
    if (sig === 'bajas') tentativo = i;
  }
  // Estados de cobertura («en quiebre», «bajo safety»…), medidas, módulos y dimensiones nombradas.
  const estadoHallado = ix.estados.buscar(tokens, usados)[0]?.dato ?? null;
  let medidasHalladas = ix.medidas.buscar(tokens, usados).flatMap(m => m.dato);
  if (tentativo >= 0 && !medidasHalladas.length) {
    usados[tentativo] = usados[tentativo + 1] = false;
    ordenPrevio = null;
    medidasHalladas = ix.medidas.buscar(tokens, usados).flatMap(m => m.dato);
  }
  const modulos = ix.modulos.buscar(tokens, usados).map(m => m.dato);
  const dimsHalladas = ix.dims.buscar(tokens, usados);

  // Vista: la del módulo nombrado; si no, la de la medida (si está en varios módulos, la del estado o la conversación).
  let vista: VistaCualquiera | null = modulos[0] ?? null;
  let medida: Medida<unknown> | null = null;
  if (vista) medida = medidasHalladas.find(m => m.vista === vista)?.medida ?? null;
  else if (medidasHalladas.length) {
    const preferida = estadoHallado?.vista ?? previa?.vista ?? null;
    const elegida = (preferida && medidasHalladas.find(m => m.vista === preferida)) || medidasHalladas[0];
    vista = elegida.vista;
    medida = elegida.medida;
  } else if (estadoHallado) vista = estadoHallado.vista;

  // Valores («Corozal», «Cerveza», «AV13»…): en la vista elegida; si no hay, en la de la conversación y luego en todas.
  const buscarValores = (v: VistaCualquiera) => {
    const marcas = [...usados];
    const indice = lexico(v).valores;
    indice.conocidas = ix.conocidas;
    return { hallados: indice.buscar(tokens, marcas), marcas };
  };
  if (!vista) {
    for (const v of [...(previa ? [previa.vista] : []), ...vistas]) if (buscarValores(v).hallados.length) { vista = v; break; }
  }
  if (!vista && previa) vista = previa.vista;
  if (!vista && vistas.length && (dimsHalladas.length || periodo)) vista = vistas[0];
  if (!vista) return null;
  const v = vista;
  const { hallados: valores, marcas } = buscarValores(v);
  marcas.forEach((m, i) => { usados[i] = m; });
  const lx = lexico(v);

  const filtros: Filtro[] = [];
  const dimDe = (clave: string) => v.dimensiones.find(d => d.clave === clave) as Dimension<unknown> | undefined;
  const agregarFiltro = (clave: string, valor: string, texto: string) => {
    const d = dimDe(clave);
    if (!d) return;
    const f = filtros.find(x => x.dim === clave);
    if (f) { f.valores.add(valor); f.texto += `, ${texto}`; }
    else filtros.push({ dim: clave, nombre: d.nombre, valores: new Set([valor]), texto: clave === 'cd' || clave === 'producto' || clave === 'planta' ? texto : `${d.nombre} ${texto}` });
  };
  // «gerencia Barranquilla»: si justo antes del valor se nombra otra dimensión que lo tiene, se usa esa.
  const dimsLibres = [...dimsHalladas];
  for (const x of valores) {
    let clave = x.dato.dim;
    const antes = dimsLibres.find(d => d.fin === x.inicio);
    if (antes) {
      const otra = antes.dato !== clave ? dimDe(antes.dato) : undefined;
      if (otra && v.filas.some(f => otra.valor(f) === x.dato.valor)) clave = antes.dato;
      if (antes.dato === clave) dimsLibres.splice(dimsLibres.indexOf(antes), 1);
    }
    agregarFiltro(clave, x.dato.valor, x.dato.valor);
  }

  // Códigos de producto y palabras de su descripción («águila light»).
  const sinEntender: string[] = [];
  const palabrasDeProducto: string[] = [];
  tokens.forEach((t, i) => {
    if (usados[i] || VACIAS.has(crudas[i]) || VACIAS.has(t)) return;
    if (lx.productoDim && lx.codigos.has(t)) { agregarFiltro(lx.productoDim, lx.codigos.get(t)!, t); usados[i] = true; return; }
    if (/^\d+$/.test(t)) return;
    if (lx.productoDim && lx.palabrasProducto.has(t)) { palabrasDeProducto.push(t); usados[i] = true; return; }
    if (t.length > 2) sinEntender.push(crudas[i]);
  });
  if (palabrasDeProducto.length && lx.productoDim) {
    let conjunto: Set<string> = new Set(lx.palabrasProducto.get(palabrasDeProducto[0]));
    for (const p of palabrasDeProducto.slice(1)) {
      const s = lx.palabrasProducto.get(p)!;
      conjunto = new Set([...conjunto].filter(x => s.has(x)));
    }
    const d = dimDe(lx.productoDim)!;
    const previo = filtros.find(x => x.dim === d.clave);
    if (previo) for (const x of conjunto) previo.valores.add(x);
    else filtros.push({ dim: d.clave, nombre: d.nombre, valores: conjunto, texto: `SKU que dicen «${palabrasDeProducto.join(' ')}»` });
  }

  // Orden pedido, con las palabras que quedaron libres (así «ocupación más tránsitos» no cuenta como «más»).
  const libres = ` ${crudas.filter((_, i) => !usados[i]).join(' ')} `;
  let orden: 'desc' | 'asc' | null = ordenPrevio ?? (RE_ASC.test(libres) ? 'asc' : RE_DESC.test(libres) ? 'desc' : null);
  const mejor = RE_MEJOR.test(libres), peor = RE_PEOR.test(libres);

  // Agrupación: «por CD», «cada planta», «qué SKU…», «top 5 SKU», o varios valores de la misma dimensión.
  let agrupar: string | null = null;
  let plural = false;
  let medidaConteo: Medida<unknown> | null = null;
  let contar = /\b(cuantos|cuantas|numero de|cantidad de)\b/.test(texto);
  for (const d of dimsLibres) {
    const antes = crudas[d.inicio - 1] ?? '', antes2 = crudas[d.inicio - 2] ?? '';
    const dim = dimDe(d.dato);
    const esTiempo = TIEMPO_DIMS.has(d.dato);
    if (!dim && !esTiempo) continue;
    if (['cuantos', 'cuantas'].includes(antes) || (['numero', 'cantidad'].includes(antes2) && antes === 'de')) {
      if (dim) medidaConteo ??= conteoDe(v, dim);
      continue;
    }
    if (agrupar) continue;
    if (PIDE_GRUPOS.has(antes) || /^\d+$/.test(antes) || (antes === 'de' && PIDE_GRUPOS.has(antes2)) || (antes === 'que' && antes2 === 'en')) {
      agrupar = d.dato;
      plural = crudas[d.inicio] !== tokens[d.inicio] || crudas[d.inicio] === 'meses';
    }
  }
  const varios = filtros.find(f => f.valores.size > 1 && f.texto.includes(','));
  if (!agrupar && varios) agrupar = varios.dim;

  // Medida: la nombrada; si no, contar lo que se pidió contar; si no, la de la conversación o la de la vista.
  const medidaExplicita = medida !== null;
  const filtrosNuevos = filtros.length, agrupoNuevo = agrupar !== null, ordenNuevo = orden !== null || mejor || peor;
  const heredar = !medida && !medidaConteo && !estadoHallado && previa !== null && previa.vista === v;
  medida ??= medidaConteo ?? (heredar ? previa!.medida : null) ?? v.medidas.find(m => m.clave === v.porDefecto)!;
  if (!medidaConteo && !estadoHallado) contar = false;
  let estado = estadoHallado?.vista === v ? estadoHallado.estado : null;
  let periodoFinal = periodo;
  if (heredar) {
    const p = previa!;
    const choca = filtros.some(f => f.dim === p.agrupar);
    if (!agrupar && !choca) { agrupar = p.agrupar; if (!orden) { orden = p.orden; limite ??= p.limite; } }
    for (const f of p.filtros) if (!filtros.some(x => x.dim === f.dim) && f.dim !== agrupar) filtros.push(f);
    periodoFinal ??= p.periodo;
    estado ??= p.estado;
    contar ||= p.contar;
  }
  if (mejor || peor) orden = mejor === (medida.altoEsBueno !== false) ? 'desc' : 'asc';
  if (orden && !agrupar) {
    // «¿Qué tiene más inventario?» sin decir la dimensión: por CD (si no se eligió uno).
    agrupar = dimDe('cd') && !filtros.some(f => f.dim === 'cd') ? 'cd' : null;
  }
  if (agrupar && orden && limite === null && !plural && /\b(que|cual|quien|q)\b/.test(texto) && !/\b(cuales|los|las)\b/.test(texto)) limite = 1;
  // Clara: trae algo propio (no solo lo heredado). Si solo trae fecha, agrupación u orden, no debe tener palabras raras.
  const fuerte = medidaExplicita || estadoHallado !== null || filtrosNuevos > 0 || modulos.length > 0 || medidaConteo !== null;
  const claro = fuerte || ((agrupoNuevo || periodo !== null || ordenNuevo) && !sinEntender.length);
  return { vista: v, medida, filtros, periodo: periodoFinal, agrupar, orden, limite, estado, contar, sinEntender, medidaExplicita, claro };
}

// ---------- Calcular ----------

export interface Grupo { etiqueta: string; orden: number | string; valor: number | null; dia?: number }
export interface Resultado {
  valor: number | null;
  grupos: Grupo[] | null;
  /** Día de la foto o rango sumado. */
  desde: number | null; hasta: number | null;
  notas: string[];
  /** Total de los grupos (si se pueden sumar). */
  total: number | null;
}

const TIEMPO_DIMS = new Set(['dia', 'semana', 'mes']);
function claveTiempo(dim: string, d: number): { etiqueta: string; orden: number } {
  if (dim === 'dia') return { etiqueta: textoDia(d), orden: d };
  if (dim === 'semana') { const s = semanaDeDia(d); const anio = partes(d + 3 - ((partes(d).semana + 6) % 7)).anio; return { etiqueta: `Semana ${s} de ${anio}`, orden: anio * 100 + s }; }
  const iso = isoDeDia(d).slice(0, 7);
  return { etiqueta: textoMes(iso), orden: Number(iso.replace('-', '')) };
}

/** Las filas que cumplen los filtros (sin fechas). */
function filtrar(c: Consulta): unknown[] {
  const v = c.vista;
  const filtraCd = c.filtros.some(f => f.dim === 'cd');
  const base = v.base?.(filtraCd) ?? null;
  const pruebas = c.filtros.map(f => { const d = v.dimensiones.find(x => x.clave === f.dim)!; return (x: unknown) => f.valores.has(d.valor(x)); });
  if (base) pruebas.unshift(base);
  return pruebas.length ? v.filas.filter(x => pruebas.every(p => p(x))) : [...v.filas];
}
const ultimoDia = (v: VistaCualquiera, filas: readonly unknown[], hasta = Infinity, desde = -Infinity) => {
  let max = -Infinity;
  for (const f of filas) { const d = v.dia(f); if (d <= hasta && d >= desde && d > max) max = d; }
  return Number.isFinite(max) ? max : null;
};

const primerDia = (v: VistaCualquiera, filas: readonly unknown[]) => {
  let min = Infinity;
  for (const f of filas) { const d = v.dia(f); if (d < min) min = d; }
  return Number.isFinite(min) ? min : null;
};
/**
 * El día de un dato que es foto: el pedido; si se pidió hoy (o nada) y aún no hay datos de hoy, el último cargado; si se
 * pidió un rango, su último día con datos. nota explica si no es exactamente lo pedido.
 */
function diaDeFoto(c: Consulta, filas: readonly unknown[], hoy: number): { dia: number | null; nota: string | null } {
  const v = c.vista, p = c.periodo;
  const ultimo = ultimoDia(v, filas);
  let d = ultimoDia(v, filas, p?.hasta ?? hoy, p?.desde);
  if (d === null && (!p || (p.unDia && p.desde >= hoy))) d = ultimoDia(v, filas, hoy) ?? ultimo;
  if (d === null) return { dia: null, nota: `No hay datos de ${v.nombre} ${p?.unDia ? `del ${textoDia(p.desde)}` : `en ${p?.texto}`}${ultimo !== null ? `; el último día cargado es el ${textoDia(ultimo)}` : ''}.` };
  if (p?.unDia && d !== p.desde) return { dia: d, nota: `Aún no hay datos del ${textoDia(p.desde)}: te muestro el último día cargado, ${textoDia(d)}.` };
  if (p && !p.unDia) return { dia: d, nota: `Es un dato de un día: tomé el último del periodo con datos, ${textoDia(d)}.` };
  return { dia: d, nota: null };
}

export function calcular(c: Consulta, hoy: number): Resultado {
  const v = c.vista, m = c.medida;
  const notas: string[] = [];
  const filas = filtrar(c);
  const r: Resultado = { valor: null, grupos: null, desde: null, hasta: null, notas, total: null };
  if (!filas.length) return r;
  const porTiempo = c.agrupar !== null && TIEMPO_DIMS.has(c.agrupar);
  let desde: number, hasta: number;
  if (m.tiempo === 'foto' && !porTiempo) {
    const { dia: d, nota } = diaDeFoto(c, filas, hoy);
    if (nota) notas.push(nota);
    if (d === null) return r;
    desde = hasta = d;
  } else if (c.periodo) {
    desde = c.periodo.desde; hasta = c.periodo.hasta;
  } else {
    // Sin fecha: el mes más reciente con datos (o, si es por día/semana/mes, todo).
    const ultimo = ultimoDia(v, filas, Infinity)!;
    if (porTiempo) {
      desde = -Infinity; hasta = Infinity;
      if (c.agrupar === 'dia') { const p = partes(ultimo); desde = dia(p.anio, p.mes, 1); hasta = ultimo; }
    } else { const p = partes(ultimo); desde = dia(p.anio, p.mes, 1); hasta = ultimo; }
  }
  const enRango = filas.filter(f => { const d = v.dia(f); return d >= desde && d <= hasta; });
  r.desde = Number.isFinite(desde) ? Math.max(desde, primerDia(v, enRango) ?? desde) : primerDia(v, enRango);
  r.hasta = Number.isFinite(hasta) ? Math.min(hasta, ultimoDia(v, enRango) ?? hasta) : ultimoDia(v, enRango);
  if (!enRango.length) {
    const ultimo = ultimoDia(v, filas);
    notas.push(`No hay datos de ${v.nombre} ${c.periodo ? `en ${c.periodo.texto}` : ''}${ultimo !== null ? `; el último día cargado es el ${textoDia(ultimo)}` : ''}.`);
    return r;
  }
  if (!c.agrupar) { r.valor = m.calcular(enRango); return r; }

  const d = v.dimensiones.find(x => x.clave === c.agrupar) as Dimension<unknown> | undefined;
  const grupos = new Map<string, { etiqueta: string; orden: number | string; filas: unknown[] }>();
  for (const f of enRango) {
    let k: string, etiqueta: string, ord: number | string;
    if (porTiempo) { const t = claveTiempo(c.agrupar, v.dia(f)); k = etiqueta = t.etiqueta; ord = t.orden; }
    else if (d) { k = etiqueta = ord = d.valor(f) || 'Sin dato'; }
    else { notas.push(`${v.nombre} no se puede ver por ${c.agrupar}.`); r.valor = m.calcular(enRango); return r; }
    let g = grupos.get(k);
    if (!g) { g = { etiqueta, orden: ord, filas: [] }; grupos.set(k, g); }
    g.filas.push(f);
  }
  const lista: Grupo[] = [];
  for (const g of grupos.values()) {
    let filasGrupo = g.filas;
    let diaGrupo: number | undefined;
    if (m.tiempo === 'foto' && c.agrupar !== 'dia') {
      // En semanas o meses, una foto es la del último día de cada uno.
      diaGrupo = ultimoDia(v, g.filas)!;
      if (porTiempo) filasGrupo = g.filas.filter(f => v.dia(f) === diaGrupo);
    }
    lista.push({ etiqueta: g.etiqueta, orden: g.orden, valor: m.calcular(filasGrupo), dia: diaGrupo });
  }
  if (porTiempo && !c.orden) lista.sort((a, b) => (a.orden as number) - (b.orden as number));
  else {
    const signo = c.orden === 'asc' ? 1 : -1;
    lista.sort((a, b) => (a.valor === null ? 1 : b.valor === null ? -1 : signo * (a.valor - b.valor)) || String(a.etiqueta).localeCompare(String(b.etiqueta), 'es'));
  }
  r.grupos = c.limite ? lista.slice(0, c.limite) : lista;
  // El total: la suma de las partes si se pueden sumar; si no (porcentajes, días, promedios, conteos), la cifra de todo.
  // Fotos por día, semana o mes no se suman.
  if (!c.limite && !(m.tiempo === 'foto' && porTiempo)) {
    const sumable = m.formato !== 'pct' && m.formato !== 'dias' && m.tiempo !== 'promedio' && !m.clave.startsWith('conteo:');
    r.total = sumable ? lista.reduce((s, g) => s + (g.valor ?? 0), 0) : m.calcular(enRango);
  }
  return r;
}

// ---------- Respuestas ----------

export interface Tabla { columnas: string[]; numericas: boolean[]; filas: string[][]; pie?: string[] }
export interface Respuesta {
  /** Encabezado corto: qué se midió, de qué y cuándo. */
  titulo?: string;
  /** La cifra grande (cuando la respuesta es un solo valor). */
  valor?: string;
  texto: string[];
  tabla?: Tabla;
  enlace?: { texto: string; ruta: string };
  sugerencias?: string[];
  /** Lo que la página debe guardar en la memoria de Walle. */
  ensenanza?: Omit<Ensenanza, 'id' | 'usuario' | 'fecha'>;
  /** Ir a otra página de la app («abre inventario»). */
  ir?: { ruta: string; nombre: string; esperar?: boolean };
  /** Subir archivos de la carpeta Descargas («sube el ZEXI»): los tipos (sora-archivos.ts) y el día del mes pedido. */
  subir?: { tipos: string[]; diaDelMes: number | null };
  olvidar?: string;
  noEntendida?: boolean;
  /** Palabras de la pregunta que no entendió (para aprender sola si la reformulan). */
  desconocidas?: string[];
  /** La consulta que se respondió (para la siguiente pregunta). */
  consulta?: Consulta;
  /** Lo que dice en voz alta, si no es el encabezado con el primer texto (el resumen general). */
  voz?: string;
  /** Es el resumen general: la página trae lo de los demás módulos (Contexto.resumenes) antes de responder. */
  resumen?: boolean;
  /** El resumen general completo, módulo por módulo, para mostrarlo a pantalla completa (src/client/walle-resumen.ts). */
  detalleResumen?: DetalleResumen;
}

/** «Usabilidad WIP» → «usabilidad WIP» (las siglas se quedan en mayúscula). */
const enMinuscula = (t: string) => t.split(' ').map(p => (p.length > 1 && p === p.toUpperCase() && /[A-Z]/.test(p) ? p : p.toLowerCase())).join(' ');
const textoPeriodo = (r: Resultado) => (r.desde === null ? '' : r.desde === r.hasta ? textoDia(r.desde) : `${textoDia(r.desde)} al ${textoDia(r.hasta!)}`);
const contexto = (c: Consulta) => {
  const partesCtx = c.filtros.map(f => (f.texto.startsWith('SKU que dicen') ? `${f.valores.size.toLocaleString('es-CO')} ${f.texto}` : f.texto));
  if (!c.filtros.some(f => f.dim === 'cd' || f.dim === 'gerencia') && c.vista.base) partesCtx.unshift('Regional (sin plantas)');
  return partesCtx;
};

/** El CD de la consulta (si pide uno solo) o null (el total); undefined si tiene otros filtros y no hay patrón que sirva. */
function ambitoDe(c: Consulta): string | null | undefined {
  if (c.filtros.some(f => f.dim !== 'cd')) return undefined;
  const cd = c.filtros.find(f => f.dim === 'cd');
  return !cd ? null : cd.valores.size === 1 ? [...cd.valores][0] : undefined;
}
const COMO: Record<ReturnType<typeof comparar>, string> = { dentro: 'Normal', encima: 'Por encima', debajo: 'Por debajo' };
/** «Lo normal: de X a Y (aprendido de N días). Está dentro de lo normal.» */
function lineaNormal(p: Patron, valor: number): string {
  const como = comparar(p, valor);
  return `Lo normal${p.tiempo === 'flujo' ? ' en un día' : ''}: de ${formatear(p.bajo, p.formato)} a ${formatear(p.alto, p.formato)} (lo aprendí por mi cuenta de ${p.dias} días). ${como === 'dentro' ? 'Está dentro de lo normal.' : como === 'encima' ? 'Está por encima de lo normal.' : 'Está por debajo de lo normal.'}`;
}

function redactarDato(c: Consulta, r: Resultado, estudio?: Aprendizaje | null): Respuesta {
  const v = c.vista, m = c.medida;
  const ctx = contexto(c);
  const titulo = [m.nombre, ...ctx, textoPeriodo(r)].filter(Boolean).join(' · ');
  const texto: string[] = [...r.notas];
  // Lo normal de esa cifra (de un día), según lo que Walle aprendió por su cuenta.
  const unDia = r.desde !== null && r.desde === r.hasta;
  const ambito = ambitoDe(c);
  const patron = unDia && ambito !== undefined && !r.grupos && r.valor !== null ? patronDe(estudio, v.id, m.clave, ambito) : null;
  if (patron && patron.dias >= 10) texto.push(lineaNormal(patron, r.valor!));
  const desconocidas = c.sinEntender.length ? c.sinEntender : undefined;
  if (m.formula) texto.push(m.formula);
  texto.push(`Fuente: ${v.fuente}${v.carga ? ` · ${v.carga}` : ''}.`);
  if (c.sinEntender.length) texto.push(`No tuve en cuenta: «${c.sinEntender.join(' ')}». Si es importante, enséñame qué significa.`);
  if (r.valor === null && !r.grupos) {
    return { titulo, texto: r.notas.length ? texto : ['No encontré datos con eso.', ...texto], enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c, desconocidas };
  }
  if (!r.grupos) return { titulo, valor: formatear(r.valor, m.formato), texto, enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c, desconocidas };
  const d = v.dimensiones.find(x => x.clave === c.agrupar);
  const nombreDim = TIEMPO_DIMS.has(c.agrupar!) ? ({ dia: 'Día', semana: 'Semana', mes: 'Mes' } as Record<string, string>)[c.agrupar!] : d?.nombre ?? c.agrupar!;
  const g = r.grupos;
  if (c.limite === 1 && g[0]) {
    texto.unshift(`${g[0].etiqueta} es ${c.orden === 'asc' ? 'el de menor' : 'el de mayor'} ${enMinuscula(m.nombre)}: ${formatear(g[0].valor, m.formato)}.`);
    const p1 = unDia && c.agrupar === 'cd' && !c.filtros.some(f => f.dim !== 'cd') && g[0].valor !== null ? patronDe(estudio, v.id, m.clave, g[0].etiqueta) : null;
    if (p1 && p1.dias >= 10) texto.splice(1, 0, lineaNormal(p1, g[0].valor!));
    return { titulo: `${titulo} · por ${enMinuscula(nombreDim)}`, valor: `${g[0].etiqueta}: ${corto(g[0].valor, m.formato)}`, texto, enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c, desconocidas };
  }
  const conDia = g.some(x => x.dia !== undefined && x.dia !== r.hasta);
  // Por CD en un día: al lado de cada uno, si está dentro de lo normal que Walle aprendió.
  const normales = unDia && c.agrupar === 'cd' && !c.filtros.some(f => f.dim !== 'cd')
    ? g.map(x => { const p = patronDe(estudio, v.id, m.clave, x.etiqueta); return p && p.dias >= 10 && x.valor !== null ? COMO[comparar(p, x.valor)] : ''; })
    : null;
  const conNormal = normales !== null && normales.some(Boolean);
  const tabla: Tabla = {
    columnas: [nombreDim, m.nombre, ...(conDia ? ['Día del dato'] : []), ...(conNormal ? ['Frente a lo normal'] : [])],
    numericas: [false, true, ...(conDia ? [false] : []), ...(conNormal ? [false] : [])],
    filas: g.map((x, i) => [x.etiqueta, formatear(x.valor, m.formato), ...(conDia ? [x.dia !== undefined ? textoDia(x.dia) : ''] : []), ...(conNormal ? [normales![i]] : [])]),
  };
  if (r.total !== null && g.length > 1) tabla.pie = ['Total', formatear(r.total, m.formato), ...(conDia ? [''] : []), ...(conNormal ? [''] : [])];
  if (conNormal) {
    const fuera = normales!.filter(x => x && x !== 'Normal').length;
    texto.push(fuera ? `${fuera === 1 ? '1 CD está' : `${fuera} CD están`} fuera de lo normal que aprendí de sus últimos días.` : 'Todos los CD están dentro de lo normal que aprendí de sus últimos días.');
  }
  if (g.length && c.orden) texto.unshift(`${c.orden === 'asc' ? 'El más bajo' : 'El más alto'}: ${g[0].etiqueta} con ${formatear(g[0].valor, m.formato)}.`);
  else if (g.length > 1 && !TIEMPO_DIMS.has(c.agrupar!)) texto.unshift(`El más alto: ${g[0].etiqueta} con ${formatear(g[0].valor, m.formato)}; el más bajo: ${g[g.length - 1].etiqueta} con ${formatear(g[g.length - 1].valor, m.formato)}.`);
  return { titulo: `${titulo} · por ${enMinuscula(nombreDim)}`, texto, tabla, enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c, desconocidas };
}

/** SKU en un estado de cobertura (quiebre, bajo safety…) el día pedido. */
function responderEstado(c: Consulta, hoy: number): Respuesta {
  const v = c.vista, e = c.estado!;
  const filas = filtrar(c);
  const { dia: d, nota } = diaDeFoto(c, filas, hoy);
  if (d === null || !v.materialesEnEstado) return { texto: [nota ?? `No hay datos de ${v.nombre} para ese día.`], consulta: c };
  const notas: string[] = nota ? [nota] : [];
  const filtraCd = c.filtros.some(f => f.dim === 'cd');
  const todos = v.materialesEnEstado(filas.filter(f => v.dia(f) === d), d, filtraCd);
  const lista = todos.filter(x => x.estado === e.clave);
  const ctx = contexto(c);
  const titulo = [`SKU ${e.nombre.toLowerCase()}`, ...ctx, textoDia(d)].join(' · ');
  const texto = [...notas, e.explicacion, `Fuente: ${v.fuente}${v.carga ? ` · ${v.carga}` : ''}.`];
  const enlace = { texto: `Abrir ${v.nombre}`, ruta: v.ruta };
  if (!lista.length) return { titulo, valor: '0 SKU', texto: [`Ningún SKU ${e.nombre.toLowerCase()} de ${todos.length} revisados.`, ...texto], enlace, consulta: c };
  if (c.agrupar === 'cd' || (c.contar && !filtraCd)) {
    const porCd = new Map<string, number>();
    for (const x of lista) porCd.set(x.cd, (porCd.get(x.cd) ?? 0) + 1);
    const g = [...porCd].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'es'));
    return {
      titulo, valor: `${lista.length.toLocaleString('es-CO')} SKU`, texto: [`De ${todos.length.toLocaleString('es-CO')} SKU con inventario o pronóstico ese día. Más casos: ${g[0][0]} (${g[0][1]}).`, ...texto],
      tabla: { columnas: ['CD', 'SKU'], numericas: [false, true], filas: g.map(([cd, n]) => [cd, n.toLocaleString('es-CO')]), pie: ['Total', lista.length.toLocaleString('es-CO')] }, enlace, consulta: c,
    };
  }
  const cols = v.columnasEstado ?? [];
  const mostrados = c.limite ? lista.slice(0, c.limite) : lista.slice(0, 200);
  return {
    titulo, valor: `${lista.length.toLocaleString('es-CO')} SKU`, texto: [...(lista.length > mostrados.length ? [`Te muestro ${mostrados.length} de ${lista.length}.`] : []), ...texto],
    tabla: {
      columnas: ['CD', 'SKU', 'Descripción', ...cols.map(x => x.titulo)], numericas: [false, false, false, ...cols.map(() => true)],
      filas: mostrados.map(x => [x.cd, x.codigo, x.descripcion, ...x.columnas.map((val, i) => (typeof val === 'number' || val === null ? formatear(val, cols[i].formato) : val))]),
    },
    enlace, consulta: c,
  };
}

// ---------- Conocimiento: glosario y lo que enseñan ----------

export type TipoEnsenanza = 'dato' | 'sinonimo' | 'respuesta';
export interface Ensenanza {
  id: string; tipo: TipoEnsenanza;
  /** dato: de qué trata; sinonimo: la frase nueva; respuesta: la pregunta. */
  tema: string;
  /** dato: lo que se enseñó; sinonimo: lo que quiere decir; respuesta: la respuesta. */
  texto: string;
  usuario: string; fecha: string;
}
export interface Pendiente { pregunta: string; usuario: string; fecha: string }
export interface Memoria { ensenanzas: Ensenanza[]; pendientes: Pendiente[] }
export interface EntradaGlosario { terminos: string[]; texto: string; ruta?: string }

/** Palabras significativas (para comparar preguntas). */
const significativas = (t: string) => new Set(palabras(normalizar(t)).map(raiz).filter(p => p.length > 1 && !VACIAS.has(p)));
function parecido(a: string, b: string): number {
  const x = significativas(a), y = significativas(b);
  if (!x.size || !y.size) return 0;
  let comunes = 0;
  for (const p of x) if (y.has(p) || [...y].some(q => tolerancia(q) > 0 && distancia(p, q) <= tolerancia(q))) comunes++;
  return comunes / Math.max(x.size, y.size);
}

/** Lee una frase de enseñanza («aprende que…», «cuando diga X me refiero a Y», «si te preguntan X responde Y», «olvida X»). */
export function leerEnsenanza(original: string): { tipo: TipoEnsenanza; tema: string; texto: string } | { olvidar: string } | null {
  const pregunta = /[?¿]/.test(original);
  const limpio = original.trim().replace(/^(?:sora|walle|wally|wall[\s·.-]*e)[\s,:]+/i, '').replace(/[.!¡\s]+$/, '');
  const sinComillas = (t: string) => t.trim().replace(/^[«"'“]+|[»"'”]+$/g, '').trim();
  let m = /^(?:olvida|olvídate de|olvidate de|borra|elimina)\s+(?:lo de\s+|lo que (?:te )?(?:enseñ|ensen)\w+ (?:de|sobre)\s+|que\s+)?(.+)$/i.exec(limpio);
  if (m && !pregunta) return { olvidar: sinComillas(m[1]) };
  m = /^(?:si|cuando)\s+(?:te\s+)?(?:preguntan|pregunten|pregunto|pregunta|alguien pregunta|te pregunta)\s+(?:por\s+)?(.+?)[,;:]?\s+(?:responde|respondes|responder|di|dices|contesta|contestas|dile|le dices)\s+(?:que\s+)?(.+)$/i.exec(limpio);
  if (m) return { tipo: 'respuesta', tema: sinComillas(m[1].replace(/[?¿]/g, '')), texto: sinComillas(m[2]) };
  m = /^cuando\s+(?:diga|digo|escriba|escribo|hable de|mencione|digan|escriban|pongan|ponga)\s+(.+?)\s+(?:me refiero a|me refiero al|quiero decir|hablo de|es|significa)\s+(.+)$/i.exec(limpio);
  if (m && !pregunta) return { tipo: 'sinonimo', tema: sinComillas(m[1]), texto: sinComillas(m[2]) };
  m = /^(.+?)\s+(?:es lo mismo que|es igual a|equivale a|es sinónimo de|es sinonimo de)\s+(.+)$/i.exec(limpio);
  if (m && !pregunta) return { tipo: 'sinonimo', tema: sinComillas(m[1]), texto: sinComillas(m[2]) };
  m = /^(?:aprende|apréndete|aprendete|recuerda|ten en cuenta|anota|guarda|memoriza)\s+(?:que\s+)?(.+)$/i.exec(limpio);
  if (m && !pregunta) {
    const dato = sinComillas(m[1]);
    const tema = /^(.+?)\s+(?:es|son|significa|quiere decir|se refiere a|se calcula|equivale|tiene|tienen|está|esta|queda|maneja|atiende)\b/i.exec(dato)?.[1] ?? dato.split(/\s+/).slice(0, 4).join(' ');
    return { tipo: 'dato', tema: tema.replace(/^(el|la|los|las)\s+/i, ''), texto: dato.charAt(0).toUpperCase() + dato.slice(1) };
  }
  return null;
}

/** Si una enseñanza es la que se pidió olvidar. */
export function esDeTema(e: Ensenanza, tema: string): boolean {
  const t = normalizar(tema).replace(/^(el|la|los|las|lo) /, '');
  if (!t) return false;
  return normalizar(e.tema) === t || normalizar(e.tema).includes(t) || (t.length >= 4 && normalizar(e.texto).includes(t));
}

/** Cambia en el texto normalizado las frases que enseñaron como sinónimos por lo que quieren decir. */
export function aplicarSinonimos(texto: string, ensenanzas: readonly Ensenanza[]): string {
  let t = ` ${texto} `;
  const lista = ensenanzas.filter(e => e.tipo === 'sinonimo').map(e => ({ de: normalizar(e.tema), a: normalizar(e.texto) })).filter(x => x.de && x.de !== x.a).sort((a, b) => b.de.length - a.de.length);
  for (const { de, a } of lista) t = t.split(` ${de} `).join(` ${a} `);
  return t.trim();
}

// ---------- Responder ----------

export interface Contexto {
  vistas: readonly VistaCualquiera[];
  glosario: readonly EntradaGlosario[];
  memoria: Memoria;
  hoy: number;
  previa: Consulta | null;
  /** Lo que Walle aprendió por su cuenta de los datos (src/shared/sora-autoestudio.ts). */
  estudio?: Aprendizaje | null;
  /** Las páginas de la app a las que puede llevar, si el usuario es administrador y en qué página está. */
  paginas?: readonly Pagina[];
  esAdmin?: boolean;
  aqui?: string;
  /** Los demás módulos de la app, para el resumen general (ResumenModulo). */
  resumenes?: readonly ResumenModulo[];
}
/** Una página de la app a la que Walle puede llevar («abre inventario», «llévame a bajas»). */
export interface Pagina {
  nombre: string; ruta: string; claves: string[]; soloAdmin?: boolean;
  /** Pestañas que Walle puede abrir adentro («abre la pestaña Seg Día»). */
  pestanas?: string[];
  /** Filtros que la página pone al abrir (dimensiones de su vista: cd, gerencia, motivo…) y si se le puede pedir fechas. */
  filtros?: string[];
  fechas?: boolean;
}

// Navegar: «abre…», «llévame a…», «ve al…», con pestaña, filtros y fechas («abre inventario de Corozal en la pestaña
// Seg Día»): van en la dirección (?walle=1&cd=…) y la página los pone al abrir (src/client/pedido-sora.ts).
// Con verbos de mostrar («muéstrame…») solo si se nombra la página y nada más (o una pestaña),
// porque «muéstrame el inventario de Corozal» es una pregunta de datos.
const RE_IR = /^(?:(?:walle|sora) )?(?:por favor )?(abre|abreme|abrir|abrime|abra|ve a|ve al|vete a|vete al|vamos a|vamos al|ir a|ir al|llevame a|llevame al|lleveme a|lleveme al|llevanos a|entra a|entra al|entrar a|entrar al|ingresa a|ingresa al|navega a|navega al|pasa a|pasa al|pasame a|pasame al|regresa a|regresa al|devuelveme a|devuelveme al|vuelve a|vuelve al|volver a|volver al|cambia a|cambia al|dirigeme a|dirigeme al|muestrame|mostrame|ensename|quiero ver|quiero ir a|quiero ir al|quiero entrar a|quiero entrar al|necesito ir a|necesito ir al)\b ?(.*)$/;
const DEBILES = new Set(['muestrame', 'mostrame', 'ensename', 'quiero ver']);
const RELLENO = new Set(['el', 'la', 'los', 'las', 'lo', 'al', 'a', 'de', 'del', 'en', 'modulo', 'modulos', 'pagina', 'seccion', 'tablero', 'pantalla', 'por', 'favor', 'walle', 'sora', 'porfa', 'porfavor', 'me', 'mi', 'ahi', 'alla', 'ya', 'rapido', 'un', 'una']);

/** Palabras que acompañan un pedido de pestaña o filtro sin decir cuál («en la pestaña…», «filtrado por…»). */
const RELLENO_FILTRO = new Set(['pestana', 'pestanita', 'hoja', 'tab', 'filtro', 'filtrado', 'filtrada', 'filtrar', 'filtra', 'filtrando', 'con', 'solo', 'solamente', 'nada', 'mas', 'para', 'y', 'e', 'o', 'que', 'sea', 'muestre', 'salga', 'aparezca', 'puesto', 'puesta']);
const igualDifuso = (a: string, b: string) => a === b || (tolerancia(b) > 0 && !/\d/.test(a) && distancia(a, b) <= tolerancia(b));
/** Dónde aparece la frase en los tokens (cada vez que aparece). */
function buscarFrases(tokens: readonly string[], frase: string): number[] {
  const k = palabras(normalizar(frase)).map(raiz);
  const r: number[] = [];
  if (k.length) for (let i = 0; i + k.length <= tokens.length; i++) if (k.every((t, j) => igualDifuso(tokens[i + j], t))) r.push(i);
  return r;
}
const buscarFrase = (tokens: readonly string[], frase: string) => buscarFrases(tokens, frase)[0] ?? -1;
const largoFrase = (frase: string) => palabras(normalizar(frase)).length;

/** La página que se nombra en el texto (la de nombre más largo), dónde está y si el texto no trae nada más que eso. */
function paginaNombrada(texto: string, paginas: readonly Pagina[]): { pagina: Pagina; exacta: boolean; inicio: number; largo: number } | null {
  const tokens = palabras(texto).map(raiz);
  let mejor: { pagina: Pagina; largo: number; inicio: number } | null = null;
  for (const pagina of paginas) for (const clave of pagina.claves) {
    const i = buscarFrase(tokens, clave), largo = largoFrase(clave);
    if (i >= 0 && (!mejor || largo > mejor.largo)) mejor = { pagina, largo, inicio: i };
  }
  if (!mejor) return null;
  const resto = tokens.filter((t, i) => (i < mejor!.inicio || i >= mejor!.inicio + mejor!.largo) && !RELLENO.has(t) && !VACIAS.has(t));
  return { ...mejor, exacta: resto.length === 0 };
}

/**
 * La pestaña que se nombra (la de nombre más largo). No cuenta la que queda toda dentro del nombre de la página
 * («inventario regional norte» no es la pestaña Regional Norte), salvo que se diga «pestaña» justo antes.
 */
function pestanaNombrada(tokens: readonly string[], pagina: Pagina, dentroDe: [number, number] | null): { nombre: string; inicio: number; largo: number } | null {
  let mejor: { nombre: string; inicio: number; largo: number } | null = null;
  for (const nombre of pagina.pestanas ?? []) {
    const largo = largoFrase(nombre);
    if (mejor && largo <= mejor.largo) continue;
    const inicio = buscarFrases(tokens, nombre).find(i => {
      const adentro = dentroDe && i >= dentroDe[0] && i + largo <= dentroDe[1];
      return !adentro || ['pestana', 'pestanita', 'hoja', 'tab'].includes(tokens[i - 1] ?? '');
    });
    if (inicio !== undefined) mejor = { nombre, inicio, largo };
  }
  return mejor;
}

const unirLista = (l: readonly string[]) => (l.length <= 1 ? l.join('') : `${l.slice(0, -1).join(', ')} y ${l[l.length - 1]}`);
/** La página en la que está el usuario (con su pestaña, si la ruta la trae). */
function paginaDe(aqui: string | undefined, paginas: readonly Pagina[]): Pagina | null {
  if (!aqui) return null;
  return paginas.find(p => p.ruta === aqui) ?? paginas.find(p => !p.ruta.includes('#') && p.ruta === aqui.split('#')[0]) ?? null;
}

/** Primer y último día con datos de una vista (se calcula una vez por carga). */
const fechasVistas = new WeakMap<VistaCualquiera, { desde: number; hasta: number } | null>();
function fechasDe(v: VistaCualquiera): { desde: number; hasta: number } | null {
  if (fechasVistas.has(v)) return fechasVistas.get(v)!;
  let desde = Infinity, hasta = -Infinity;
  for (const f of v.filas) { const d = v.dia(f); if (d < desde) desde = d; if (d > hasta) hasta = d; }
  const r = Number.isFinite(desde) ? { desde, hasta } : null;
  fechasVistas.set(v, r);
  return r;
}

interface PedidoPagina { params: [string, string][]; partes: string[]; avisos: string[]; pestana: string | null; algo: boolean; esperar: boolean }
/**
 * Lo que se pide dentro de la página: pestaña, filtros (CD, gerencia, motivo… con el vocabulario de sus datos) y fechas.
 * tokens/crudas: la frase; libres: las palabras que no son el nombre de la página.
 */
function pedidoDe(crudas: readonly string[], libres: readonly boolean[], pagina: Pagina, ctx: Contexto, dentroDe: [number, number] | null): PedidoPagina {
  const tokens = crudas.map(raiz);
  const r: PedidoPagina = { params: [], partes: [], avisos: [], pestana: null, algo: false, esperar: false };
  const libre = [...libres];
  const pes = pestanaNombrada(tokens, pagina, dentroDe);
  if (pes) {
    r.pestana = pes.nombre;
    r.params.push(['pestana', pes.nombre]);
    r.partes.push(`en la pestaña ${pes.nombre}`);
    for (let i = pes.inicio; i < pes.inicio + pes.largo; i++) libre[i] = false;
  }
  const textoLibre = crudas.filter((_, i) => libre[i]).join(' ');
  const { periodo, resto } = leerPeriodo(textoLibre, ctx.hoy);
  const vista = ctx.vistas.find(v => v.ruta === pagina.ruta);
  if (periodo) {
    const fechas = vista ? fechasDe(vista) : null;
    // Sin los datos del módulo, se espera a tenerlos para saber si hay de esas fechas.
    if (!vista && pagina.fechas && pagina.filtros?.length) r.esperar = true;
    if (!pagina.fechas) r.avisos.push(`${pagina.nombre} no tiene filtro de fechas, así que esa no la puse.`);
    else if (fechas && (periodo.hasta < fechas.desde || periodo.desde > fechas.hasta)) {
      r.avisos.push(`${pagina.nombre} tiene datos del ${textoDia(fechas.desde)} al ${textoDia(fechas.hasta)}: de ${periodo.texto} no hay, así que dejé sus fechas de siempre.`);
    } else {
      r.params.push(['desde', isoDeDia(periodo.desde)], ['hasta', isoDeDia(periodo.hasta)]);
      r.partes.push(`con fecha ${periodo.texto}`);
    }
  }
  // Los valores de los datos del módulo («Corozal», «AV13», «Vencido», «Tibasosa»).
  const t2 = palabras(resto).map(raiz);
  const marcas = t2.map(() => false);
  const filtros = new Map<string, Set<string>>();
  if (vista) {
    const ix = indices(ctx.vistas);
    const indice = lexico(vista).valores;
    indice.conocidas = ix.conocidas;
    const permitidos = new Set(pagina.filtros ?? []);
    const sinFiltro = new Set<string>();
    for (const h of indice.buscar(t2, marcas)) {
      const { dim, valor } = h.dato;
      if (permitidos.has(dim)) { let s = filtros.get(dim); if (!s) filtros.set(dim, s = new Set()); s.add(valor); continue; }
      // Sin filtro de gerencia, se eligen sus CD.
      const dg = vista.dimensiones.find(d => d.clave === dim), dc = vista.dimensiones.find(d => d.clave === 'cd');
      if (dim === 'gerencia' && permitidos.has('cd') && dg && dc) {
        const cds = [...new Set(vista.filas.filter(f => dg.valor(f) === valor).map(f => dc.valor(f)).filter(Boolean))].sort();
        let s = filtros.get('cd');
        if (!s) filtros.set('cd', s = new Set());
        for (const cd of cds) s.add(cd);
        r.avisos.push(`Como ${pagina.nombre} no filtra por gerencia, elegí los CD de la gerencia ${valor}: ${unirLista(cds)}.`);
        continue;
      }
      sinFiltro.add(dg?.nombre ?? dim);
    }
    for (const nombre of sinFiltro) r.avisos.push(`${pagina.nombre} no tiene filtro de ${nombre.toLowerCase()}, así que ese no lo puse.`);
    ix.dims.buscar(t2, marcas);
  }
  const porFiltro: string[] = [];
  for (const [dim, valores] of filtros) {
    for (const v of valores) r.params.push([dim, v]);
    const nombre = vista?.dimensiones.find(d => d.clave === dim)?.nombre ?? dim;
    porFiltro.push(`${porFiltro.length ? enMinuscula(nombre) : nombre} ${unirLista([...valores])}`);
  }
  if (porFiltro.length) r.partes.push(`filtrado por ${unirLista(porFiltro)}`);
  const sueltas = t2.filter((t, i) => !marcas[i] && t.length > 2 && !RELLENO.has(t) && !VACIAS.has(t) && !RELLENO_FILTRO.has(t));
  if (sueltas.length) {
    // Sin los datos del módulo todavía, se espera a tenerlos para entender esas palabras.
    if (!vista && pagina.filtros?.length) r.esperar = true;
    r.avisos.push(pagina.filtros?.length ? `No entendí «${sueltas.join(' ')}», así que no puse ese filtro.` : `En ${pagina.nombre} todavía no sé poner filtros: te lo abro completo.`);
  }
  r.algo = r.params.length > 0;
  return r;
}

/** Ruta con lo pedido (?walle=1&cd=…&desde=…&pestana=…). Si no se pide pestaña y ya está en la página, conserva la suya. */
function rutaConPedido(pagina: Pagina, p: PedidoPagina, aqui: string | undefined): string {
  const [camino, hash] = pagina.ruta.split('#');
  if (!p.algo) return pagina.ruta;
  const q = new URLSearchParams([['walle', '1'], ...p.params]);
  const enLaMisma = aqui && aqui.split('#')[0] === camino;
  const marca = hash ? `#${hash}` : !p.pestana && enLaMisma && aqui!.includes('#') ? `#${aqui!.split('#')[1]}` : '';
  return `${camino}?${q.toString()}${marca}`;
}

const RE_FILTRAR = /^(?:(?:walle|sora) )?(?:por favor )?(?:filtra|filtrame|filtrar|filtralo|filtrala|pon|ponme|ponle|coloca|colocame|selecciona|seleccioname|elige|escoge|aplica|deja|dejame|cambia a|cambiame a)\b ?(.*)$/;

function navegar(n: string, ctx: Contexto): Respuesta | null {
  const paginas = ctx.paginas ?? [];
  if (!paginas.length) return null;
  const m = RE_IR.exec(n);
  // «Filtra por Corozal», «pon la pestaña OS»: en la página donde está.
  if (!m) {
    const f = RE_FILTRAR.exec(n);
    const aqui = paginaDe(ctx.aqui, paginas);
    if (!f || !aqui || !(aqui.filtros?.length || aqui.pestanas?.length)) return null;
    const crudas = palabras(f[1]);
    const p = pedidoDe(crudas, crudas.map(() => true), aqui, ctx, null);
    if (!p.algo) return null;
    return irCon(aqui, p, ctx);
  }
  const crudas = palabras(m[2]);
  const hallada = paginaNombrada(m[2], paginas);
  if (!hallada) {
    // «Abre la pestaña Seg Día»: la de la página donde está o la de otra que la tenga.
    const tokens = crudas.map(raiz);
    const actual = paginaDe(ctx.aqui, paginas);
    const conPestana = [...(actual ? [actual] : []), ...paginas].find(p => pestanaNombrada(tokens, p, null));
    if (conPestana) {
      const p = pedidoDe(crudas, crudas.map(() => true), conPestana, ctx, null);
      return irCon(conPestana, p, ctx);
    }
    // «Cambia a noviembre», «pasa a Corozal»: un filtro en la página donde está.
    if (actual?.filtros?.length) {
      const p = pedidoDe(crudas, crudas.map(() => true), actual, ctx, null);
      if (p.algo) return irCon(actual, p, ctx);
    }
    if (DEBILES.has(m[1])) return null;
    return { titulo: 'No encontré ese módulo', texto: ['Puedo llevarte a cualquiera de estos. Toca uno o dime «abre» y el nombre:'], sugerencias: paginas.filter(p => !p.soloAdmin || ctx.esAdmin).map(p => `Abre ${p.nombre}`) };
  }
  const { pagina, inicio, largo } = hallada;
  const libres = crudas.map((_, i) => i < inicio || i >= inicio + largo);
  const p = hallada.exacta ? null : pedidoDe(crudas, libres, pagina, ctx, [inicio, inicio + largo]);
  // «Muéstrame el inventario de Corozal» es una pregunta de datos; «muéstrame la pestaña OS», no.
  if (DEBILES.has(m[1]) && !hallada.exacta && !p?.pestana) return null;
  return irCon(pagina, p, ctx);
}
function irCon(pagina: Pagina, p: PedidoPagina | null, ctx: Contexto): Respuesta {
  if (pagina.soloAdmin && !ctx.esAdmin) return { titulo: pagina.nombre, texto: [`Solo los administradores pueden entrar a ${pagina.nombre}.`] };
  const avisos = p?.avisos ?? [];
  // En una página con pestañas, la marca (#seg-dia) es la pestaña: sigue siendo la misma página.
  const enEsta = !!ctx.aqui && (ctx.aqui === pagina.ruta || (!!pagina.pestanas?.length && ctx.aqui.split('#')[0] === pagina.ruta));
  if (!p?.algo && enEsta) return { titulo: pagina.nombre, texto: [`Ya estás en ${pagina.nombre}.`, ...avisos] };
  const ruta = p ? rutaConPedido(pagina, p, ctx.aqui) : pagina.ruta;
  const partes = p?.partes ?? [];
  const mismaPagina = !!ctx.aqui && ctx.aqui.split('#')[0] === pagina.ruta.split('#')[0];
  const texto = [mismaPagina && partes.length ? `Listo, ${partes.join(', ')}.` : `Te llevo a ${pagina.nombre}${partes.length ? `, ${partes.join(', ')}` : ''}.`, ...avisos];
  return { titulo: mismaPagina ? pagina.nombre : `Abriendo ${pagina.nombre}`, texto, ir: { ruta, nombre: pagina.nombre, esperar: p?.esperar || undefined } };
}
// «Sube los archivos del ZEXI», «sube el Tran de ayer», «sube los archivos de hoy»: los toma de la carpeta Descargas
// (la página los busca y los lleva a Carga de datos, src/client/subida-sora.ts).
const RE_SUBIR = /^(?:(?:walle|sora) )?(?:por favor )?(?:me )?(sube|subeme|subir|subelos|subelo|subemelos|subemelo|carga|cargame|cargar|cargalos|cargalo|monta|montame|montar|montalos|montalo)\b ?(.*)$/;
function subirDeDescargas(n: string, ctx: Contexto): Respuesta | null {
  const m = RE_SUBIR.exec(n);
  if (!m) return null;
  const { periodo } = leerPeriodo(m[2], ctx.hoy);
  const tipos = tiposNombrados(m[2]);
  if (!tipos.length) {
    // «Carga por CD» es una pregunta de datos (la carga de las estibas).
    if (m[1].startsWith('carg')) return null;
    return { titulo: 'Subir archivos', texto: ['¿Qué archivo de Descargas subo? Sé subir el ZEXI (con el ZEXI Plantas), el Tran, el plan TMS, el VTTP, el Forecast Diario y el 3.1 del inventario.'], sugerencias: ['Sube el ZEXI', 'Sube el Tran', 'Sube el plan TMS', 'Sube los archivos de hoy'] };
  }
  // «Del 16» (como en el nombre del archivo, «Tran 16»): el día del mes.
  const suelto = /\b(?:del|el|dia|de) (\d{1,2})\b/.exec(m[2]);
  const diaDelMes = periodo?.unDia ? fechaDeDia(periodo.desde).getUTCDate() : suelto && Number(suelto[1]) >= 1 && Number(suelto[1]) <= 31 ? Number(suelto[1]) : null;
  return {
    titulo: 'Subir archivos', subir: { tipos: tipos.map(t => t.clave), diaDelMes },
    texto: [`Busco en tus Descargas ${unirLista(tipos.map(t => t.nombre))}${diaDelMes ? ` del ${diaDelMes}` : ''}…`],
  };
}
function listarPaginas(ctx: Contexto): Respuesta {
  const paginas = (ctx.paginas ?? []).filter(p => !p.soloAdmin || ctx.esAdmin);
  return { titulo: 'Te llevo a cualquier módulo', texto: [`Tengo acceso a toda la app: ${paginas.map(p => p.nombre).join(', ')}. Toca uno o dime «abre» y el nombre. También abro pestañas y pongo filtros: «abre inventario de Corozal en la pestaña Seg Día».`], sugerencias: paginas.map(p => `Abre ${p.nombre}`) };
}

export const EJEMPLOS = [
  '¿Cuánto inventario hay en Corozal?',
  '¿Qué CD tiene más ocupación?',
  '¿Cuántos SKU hay en quiebre?',
  'DC por CD',
  'Tránsitos de Santa Marta ayer',
  '¿Cuántas estibas vacías se facturaron este mes?',
  'Bajas por motivo',
  '¿Qué CD tiene la usabilidad WIP más baja?',
  '¿Cómo vamos?',
  '¿Algo raro?',
  '¿Qué aprendiste?',
  '¿Cómo viene el inventario de Corozal?',
  'Llévame a Control de estibas',
  'Abre inventario de Corozal en la pestaña Seg Día',
  'Sube los archivos del ZEXI',
  '¿Qué es el DC?',
];

function seguimiento(ctx: Contexto, soloVista: VistaCualquiera | null): Respuesta {
  const filas: string[][] = [];
  for (const v of soloVista ? [soloVista] : ctx.vistas) {
    for (const l of v.seguimiento?.() ?? []) filas.push([v.nombre, l.texto, l.nivel === 'alerta' ? 'Revisar' : l.nivel === 'bien' ? 'Bien' : '']);
  }
  // Lo más importante que notó sola (fuera de lo normal, rachas, CD sin datos).
  const notado = (ctx.estudio?.hallazgos ?? []).filter(h => h.nivel === 'alerta' && (!soloVista || h.vista === soloVista.id) && h.tipo !== 'tendencia').slice(0, 6);
  for (const h of notado) filas.push([h.modulo, h.texto, 'Revisar']);
  const alertas = filas.filter(f => f[2] === 'Revisar').length;
  const texto = !filas.length ? ['Todavía no tengo datos cargados para hacer el seguimiento.']
    : [`Esto es lo que veo con los últimos datos de ${soloVista ? soloVista.nombre : 'cada módulo'}${alertas ? `: ${alertas === 1 ? 'hay 1 punto para revisar' : `hay ${alertas} puntos para revisar`}` : ''}.`];
  return {
    titulo: soloVista ? `Seguimiento de ${soloVista.nombre}` : 'Seguimiento de la operación', texto,
    tabla: filas.length ? { columnas: ['Módulo', 'Lo que veo', 'Estado'], numericas: [false, false, false], filas } : undefined,
    sugerencias: ['¿Algo raro?', '¿Qué aprendiste?', '¿Cuántos SKU hay en quiebre?', 'Ocupación por CD'],
  };
}

/** Revisar si alguna línea es alerta; Bien si alguna está bien; si no, nada. */
const estadoLineas = (l: readonly Linea[]) => (l.some(x => x.nivel === 'alerta') ? 'Revisar' : l.some(x => x.nivel === 'bien') ? 'Bien' : '');
const sinPunto = (t: string) => t.replace(/[.\s]+$/, '');

/** El seguimiento de un módulo que Walle no estudia completo (ResumenModulo), con todas sus líneas. */
function resumenDeModulo(r: ResumenModulo): Respuesta {
  if (!r.lineas.length) return { titulo: r.modulo, texto: [`${r.modulo} todavía no tiene datos cargados.`], enlace: { texto: `Abrir ${r.modulo}`, ruta: r.ruta } };
  return {
    titulo: `Seguimiento de ${r.modulo}`, texto: r.lineas.map(l => l.texto),
    enlace: { texto: `Abrir ${r.modulo}`, ruta: r.ruta }, sugerencias: ['Resumen general', '¿Algo raro?'],
  };
}

/**
 * Resumen general de toda la app: una fila por módulo con lo principal de sus últimos datos y lo que hay que revisar
 * (las alertas del seguimiento de cada módulo y lo que Walle notó fuera de lo normal), y primero lo más urgente.
 */
/**
 * grande: trae además el detalle para abrir el resumen en grande (src/client/walle-resumen.ts). grupo: solo los módulos de
 * Warehouse o de Service Level; sin grupo, toda la operación, primero Warehouse y después Service Level (como el menú).
 */
function resumenGeneral(ctx: Contexto, grande = true, grupo: GrupoModulo | null = null): Respuesta {
  const delGrupo = (ruta: string) => !grupo || grupoDeRuta(ruta) === grupo;
  const modulos: { modulo: string; ruta: string; lineas: Linea[] }[] = [];
  for (const v of ctx.vistas) {
    if (!delGrupo(v.ruta)) continue;
    let lineas: Linea[] = [];
    try { lineas = v.seguimiento?.() ?? []; } catch { /* Un módulo con datos raros no tumba el resumen. */ }
    if (!lineas.length) continue;
    // Lo que notó sola fuera de lo normal en ese módulo (lo más importante).
    const raro = (ctx.estudio?.hallazgos ?? []).find(h => h.vista === v.id && h.nivel === 'alerta' && h.tipo !== 'tendencia');
    modulos.push({ modulo: v.nombre, ruta: v.ruta, lineas: raro ? [...lineas, { texto: raro.texto, nivel: 'alerta' }] : lineas });
  }
  // Productos bloqueados (Warehouse) sale del mismo inventario que ya estudia Walle.
  const inventario = ctx.vistas.find(v => v.id === 'inventario');
  if (inventario && delGrupo('/bloqueados')) {
    let lineas: Linea[] = [];
    try { lineas = resumenBloqueos(inventario.filas as readonly FilaInventario[]); } catch { /* Igual que los demás módulos. */ }
    if (lineas.length) modulos.push({ modulo: 'Productos bloqueados', ruta: '/bloqueados', lineas });
  }
  const sinDatos: string[] = [], rutasSinDatos: string[] = [];
  for (const r of ctx.resumenes ?? []) {
    if (!delGrupo(r.ruta)) continue;
    if (r.lineas.length) modulos.push(r); else { sinDatos.push(r.modulo); rutasSinDatos.push(r.ruta); }
  }
  modulos.sort((a, b) => ordenDeRuta(a.ruta) - ordenDeRuta(b.ruta));
  const nombre = grupo ? NOMBRE_GRUPO[grupo] : '';
  if (!modulos.length) return { titulo: grupo ? `Resumen de ${nombre}` : 'Resumen general', texto: [`Todavía no tengo datos cargados${grupo ? ` de ${nombre}` : ''} para hacer el resumen.`], resumen: true };
  // De cada módulo: sus líneas principales (o la primera) y sus alertas, sin pasar de cuatro.
  const corto = (l: readonly Linea[]) => {
    const principales = l.some(x => x.principal) ? l.filter(x => x.principal) : l.slice(0, 1);
    return [...principales, ...l.filter(x => x.nivel === 'alerta' && !principales.includes(x))].slice(0, 4).map(x => x.texto).join(' ');
  };
  const revisar = modulos.filter(m => m.lineas.some(l => l.nivel === 'alerta'));
  const urgente = revisar.slice(0, 4).map(m => `${m.modulo}, ${sinPunto(m.lineas.find(l => l.nivel === 'alerta')!.texto)}`);
  const texto = [
    `Así va ${grupo ? nombre : 'la operación'} con los últimos datos de ${modulos.length === 1 ? '1 módulo' : `${modulos.length} módulos`}: ${revisar.length ? `${revisar.length === 1 ? '1 tiene' : `${revisar.length} tienen`} algo para revisar` : 'nada urgente para revisar'}.`,
    ...(urgente.length ? [`Lo más urgente: ${urgente.join('; ')}.`] : []),
    ...(sinDatos.length ? [`Sin datos cargados todavía: ${sinDatos.join(', ')}.`] : []),
  ];
  return {
    titulo: grupo ? `Resumen de ${nombre}` : 'Resumen general de la operación', texto, voz: [grupo ? `Resumen de ${nombre}` : 'Resumen general', ...texto].join('. '), resumen: true,
    ...(grande ? { detalleResumen: { modulos, sinDatos, rutasSinDatos, grupo } } : {}),
    tabla: { columnas: ['Módulo', 'Lo principal', 'Estado'], numericas: [false, false, false], filas: modulos.map(m => [m.modulo, corto(m.lineas), estadoLineas(m.lineas)]) },
    sugerencias: grupo === 'warehouse' ? ['Resumen de Service Level', 'Resumen general', '¿Algo raro?']
      : grupo ? ['Resumen de Warehouse', 'Resumen general', '¿Qué CD tiene más ocupación?']
        : ['Resumen de Warehouse', 'Resumen de Service Level', '¿Algo raro?', '¿Qué CD tiene más ocupación?'],
  };
}

const ESTADO_HALLAZGO = { alerta: 'Revisar', bien: 'Bien', info: '' } as const;
/** Lo que Walle aprendió por su cuenta estudiando los datos (soloRaro: solo lo que está fuera de lo normal). */
function aprendido(ctx: Contexto, soloVista: VistaCualquiera | null, soloRaro: boolean): Respuesta {
  const a = ctx.estudio;
  if (!a) return { titulo: 'Sigo estudiando', texto: ['Todavía no termino de estudiar los datos. Pregúntame en un momento.'] };
  let lista = a.hallazgos.filter(h => !soloVista || h.vista === soloVista.id);
  if (soloRaro) lista = lista.filter(h => h.tipo === 'fuera' || h.tipo === 'racha' || h.tipo === 'sin-datos');
  const modulos = new Set(a.patrones.map(p => p.vista)).size;
  const base = `Estudié por mi cuenta ${a.cifras.toLocaleString('es-CO')} cifras, día por día y CD por CD, de ${modulos === 1 ? '1 módulo' : `${modulos} módulos`}, y aprendí qué es lo normal en ${a.patrones.length.toLocaleString('es-CO')} de ellas.`;
  if (!lista.length) return { titulo: soloRaro ? 'Nada fuera de lo normal' : 'Lo que aprendí por mi cuenta', texto: [soloRaro ? 'Con los últimos datos no veo nada fuera de lo normal.' : 'Todavía no tengo suficientes días de datos para aprender patrones.', base] };
  const alertas = lista.filter(h => h.nivel === 'alerta').length;
  return {
    titulo: soloRaro ? 'Lo que está fuera de lo normal' : `Lo que aprendí por mi cuenta${soloVista ? ` de ${soloVista.nombre}` : ''}`,
    texto: [base, alertas ? `Hay ${alertas === 1 ? '1 cosa' : `${alertas} cosas`} para revisar; van primero las más importantes.` : 'No hay nada urgente para revisar.'],
    tabla: { columnas: ['Módulo', 'Lo que aprendí', 'Estado'], numericas: [false, false, false], filas: lista.map(h => [h.modulo, h.texto, ESTADO_HALLAZGO[h.nivel]]) },
    sugerencias: soloRaro ? ['¿Qué aprendiste?', '¿Cómo vamos?'] : ['¿Algo raro?', '¿Cómo viene el inventario?', '¿Es normal la ocupación de Corozal?'],
  };
}

/** «¿Es normal?»: la cifra frente a lo que Walle aprendió que es normal. */
function esNormal(c: Consulta, ctx: Contexto): Respuesta {
  const v = c.vista, m = c.medida;
  if (!ctx.estudio) return { titulo: 'Sigo estudiando', texto: ['Todavía no termino de estudiar los datos. Pregúntame en un momento.'], consulta: c };
  const ambito = ambitoDe(c);
  // Por CD: cada uno frente a lo suyo.
  if (c.agrupar === 'cd' || (ambito === undefined && c.filtros.every(f => f.dim === 'cd'))) {
    const cdFiltro = c.filtros.find(f => f.dim === 'cd');
    const pats = ctx.estudio.patrones.filter(p => p.vista === v.id && p.medida === m.clave && p.ambito !== null && p.dias >= 10 && (!cdFiltro || cdFiltro.valores.has(p.ambito)));
    if (!pats.length) return { titulo: `¿Es normal? · ${m.nombre}`, texto: ['Todavía no tengo suficientes días de esa cifra por CD para saber qué es lo normal.'], consulta: c };
    const filas = pats.map(p => ({ p, como: comparar(p, p.ultimo.valor) })).sort((a, b) => Number(a.como === 'dentro') - Number(b.como === 'dentro') || a.p.ambito!.localeCompare(b.p.ambito!, 'es'));
    const fuera = filas.filter(x => x.como !== 'dentro').length;
    return {
      titulo: `¿Es normal? · ${m.nombre} por CD`,
      valor: fuera ? `${fuera} de ${filas.length} CD fuera de lo normal` : 'Todos dentro de lo normal',
      texto: ['Comparo el último día de cada CD con lo que aprendí por mi cuenta de sus días anteriores.', `Fuente: ${v.fuente}.`],
      tabla: { columnas: ['CD', 'Último dato', 'Día', 'Lo normal', 'Frente a lo normal'], numericas: [false, true, false, false, false],
        filas: filas.map(({ p, como }) => [p.ambito!, formatear(p.ultimo.valor, p.formato), textoDia(p.ultimo.dia), `${formatear(p.bajo, p.formato)} a ${formatear(p.alto, p.formato)}`, COMO[como]]) },
      enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: { ...c, agrupar: 'cd' },
    };
  }
  const p = ambito !== undefined ? patronDe(ctx.estudio, v.id, m.clave, ambito) : null;
  if (!p || p.dias < 10) return { titulo: `¿Es normal? · ${m.nombre}`, texto: ['Todavía no tengo suficientes días de esa cifra para saber qué es lo normal. Lo aprendo por mi cuenta de la medida en total o por CD.'], consulta: c };
  const r = calcular(c, ctx.hoy);
  const dia = r.desde !== null && r.desde === r.hasta && r.valor !== null ? { d: r.desde, x: r.valor } : { d: p.ultimo.dia, x: p.ultimo.valor };
  const como = comparar(p, dia.x);
  const lugar = ambito ?? (v.base ? 'la regional' : 'total');
  const notas = (ctx.estudio.hallazgos ?? []).filter(h => h.vista === v.id && h.medida === m.clave && h.ambito === ambito && (h.tipo === 'racha' || h.tipo === 'tendencia' || h.tipo === 'semana')).map(h => h.texto);
  return {
    titulo: `¿Es normal? · ${m.nombre} · ${ambito ?? (v.base ? 'Regional (sin plantas)' : 'Total')} · ${textoDia(dia.d)}`,
    valor: como === 'dentro' ? 'Sí, es normal' : como === 'encima' ? 'Está por encima de lo normal' : 'Está por debajo de lo normal',
    texto: [
      `${m.nombre} en ${lugar} el ${textoDia(dia.d)}: ${formatear(dia.x, p.formato)}. Lo normal${p.tiempo === 'flujo' ? ' en un día' : ''} es de ${formatear(p.bajo, p.formato)} a ${formatear(p.alto, p.formato)} (lo típico, ${formatear(p.medio, p.formato)}), según ${p.dias} días que estudié por mi cuenta.`,
      ...notas,
      `Fuente: ${v.fuente}.`,
    ],
    enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c,
  };
}

/** «¿Cómo viene…?»: la última semana frente a la anterior y los últimos días frente a lo normal. */
function tendencia(c: Consulta, ctx: Contexto): Respuesta {
  const v = c.vista, m = c.medida;
  const ambito = ambitoDe(c);
  const p = ambito !== undefined ? patronDe(ctx.estudio, v.id, m.clave, ambito) : null;
  if (!p || p.serie.length < 5) {
    // Sin patrón (por ejemplo, de un SKU): la cifra día por día.
    const porDia: Consulta = { ...c, agrupar: 'dia', orden: null, limite: null };
    return redactarDato(porDia, calcular(porDia, ctx.hoy), ctx.estudio);
  }
  const cambio = cambioSemanal(p);
  const umbral = umbralTendencia(p);
  const sentido = cambio === null ? null : cambio >= umbral ? 'Subiendo' : cambio <= -umbral ? 'Bajando' : 'Estable';
  const lugar = ambito ?? (v.base ? 'la regional' : 'total');
  const ultimos = p.serie.slice(-14);
  return {
    titulo: `Cómo viene · ${m.nombre} · ${ambito ?? (v.base ? 'Regional (sin plantas)' : 'Total')}`,
    valor: sentido ?? formatear(p.ultimo.valor, p.formato),
    texto: [
      cambio !== null && p.semana !== null && p.semanaAntes !== null
        ? `${m.nombre} en ${lugar}: ${p.tiempo === 'flujo' ? 'la última semana sumó' : 'en la última semana promedió'} ${formatear(p.semana, p.formato)} frente a ${formatear(p.semanaAntes, p.formato)} la anterior (${textoCambio(cambio, p.formato)}).`
        : `No tengo dos semanas completas de ${m.nombre} en ${lugar} para comparar; te muestro los últimos días.`,
      ...(p.dias >= 10 ? [`Lo normal${p.tiempo === 'flujo' ? ' en un día' : ''}: de ${formatear(p.bajo, p.formato)} a ${formatear(p.alto, p.formato)}, aprendido de ${p.dias} días.`] : []),
      `Fuente: ${v.fuente}.`,
    ],
    tabla: { columnas: ['Día', m.nombre, ...(p.dias >= 10 ? ['Frente a lo normal'] : [])], numericas: [false, true, false],
      filas: ultimos.map(([d, x]) => [textoDia(d), formatear(x, p.formato), ...(p.dias >= 10 ? [COMO[comparar(p, x)]] : [])]) },
    enlace: { texto: `Abrir ${v.nombre}`, ruta: v.ruta }, consulta: c,
  };
}

/** «¿Quién eres?» */
function quienSoy(ctx: Contexto): Respuesta {
  const modulos = ctx.vistas.map(v => v.nombre).join(', ');
  return {
    titulo: 'Hola, soy Walle',
    texto: [
      'Hola, soy Walle, tu asistente más insano.',
      `Me sé la operación de memoria: estudio por mi cuenta los datos de la app${modulos ? ` (${modulos})` : ''} día por día y CD por CD, sé qué es lo normal y te aviso lo que se sale. Pregúntame lo que quieras, escribiendo o por voz.`,
    ],
    sugerencias: ['¿Cómo vamos?', '¿Algo raro?', '¿Qué aprendiste?'],
  };
}

function ayuda(ctx: Contexto): Respuesta {
  const modulos = ctx.vistas.map(v => v.nombre).join(', ');
  return {
    titulo: 'Soy Walle',
    texto: [
      `Respondo con los datos que ya están en la app (${modulos || 'aún los estoy estudiando'}), con las mismas fórmulas de cada módulo. Siempre te digo el día y de dónde sale la cifra.`,
      'Pregúntame por un dato (inventario, piso, tránsitos, FRC, TMS, DC, ocupación, SKU en quiebre, estibas, bajas, usabilidad WIP, OFE…) de un CD, SKU, categoría o planta, de un día, una semana o un mes. También «por CD», «por día», «top 5» o «el más bajo».',
      'Te doy un resumen general de toda la operación («dame un resumen»): cada módulo con lo principal de sus últimos datos y lo que hay que revisar, también T1, IF, Forecast, Preventas, Solicitudes y Control de inventarios.',
      'Aprendo por mi cuenta: estudio cada cifra día por día y CD por CD para saber qué es lo normal, y te aviso lo que se sale («¿algo raro?», «¿es normal?», «¿cómo viene…?»). Si no entiendo una palabra y me la dices de otra forma, aprendo qué significa.',
      'Te llevo a cualquier módulo de la app y lo dejo con la pestaña y los filtros que pidas: «abre inventario de Corozal en la pestaña Seg Día», «abre bajas de noviembre en Santa Marta». Si ya estás en el módulo, dime «filtra por Corozal» o «pon la pestaña OS».',
      'Subo los archivos que te llegan a Descargas: «sube los archivos del ZEXI» (el ZEXI y el ZEXI Plantas), «sube el Tran de ayer», «sube los archivos de hoy». Los llevo a Carga de datos y tú confirmas lo que se guarda.',
      'También me pueden enseñar: «aprende que…», «cuando diga X me refiero a Y», «si te preguntan X responde Y» y «olvida X». Lo que aprendo lo sabemos todos.',
    ],
    sugerencias: EJEMPLOS.slice(0, 6),
  };
}

const fechaCorta = (iso: string) => textoDia(diaDeIso(iso.slice(0, 10)));

/** Lo que enseñaron que se parece a la pregunta (respuestas) o que habla del tema (datos), y el glosario. */
function buscarConocimiento(pregunta: string, ctx: Contexto, tema: string | null): Respuesta | null {
  const n = normalizar(pregunta);
  let mejor: { e: Ensenanza; p: number } | null = null;
  for (const e of ctx.memoria.ensenanzas) {
    if (e.tipo !== 'respuesta') continue;
    const p = parecido(n, e.tema);
    if (p >= 0.6 && (!mejor || p > mejor.p)) mejor = { e, p };
  }
  if (mejor) return { titulo: 'Lo que me enseñaron', texto: [mejor.e.texto, `Me lo enseñó ${mejor.e.usuario} el ${fechaCorta(mejor.e.fecha)}.`] };
  if (!tema) return null;
  const t = normalizar(tema);
  const tRaiz = palabras(t).map(raiz).join(' ');
  const mismo = (x: string) => palabras(normalizar(x)).map(raiz).join(' ') === tRaiz;
  const datos = ctx.memoria.ensenanzas.filter(e => e.tipo === 'dato' && (mismo(e.tema) || parecido(e.tema, t) >= 0.6));
  let glosario = ctx.glosario.filter(g => g.terminos.some(mismo));
  if (!glosario.length) glosario = ctx.glosario.filter(g => g.terminos.some(x => parecido(x, t) >= 0.75));
  if (!datos.length && !glosario.length) return null;
  const texto = [...glosario.map(g => g.texto), ...datos.map(e => `${e.texto}. (Me lo enseñó ${e.usuario} el ${fechaCorta(e.fecha)}.)`.replace('.. (', '. ('))];
  const ruta = glosario.find(g => g.ruta)?.ruta;
  return { titulo: glosario[0]?.terminos[0] ?? tema.charAt(0).toUpperCase() + tema.slice(1), texto, enlace: ruta ? { texto: 'Ver en la app', ruta } : undefined };
}

/** La respuesta de Walle a un mensaje. */
export function responder(mensaje: string, ctx: Contexto): Respuesta {
  const original = mensaje.trim();
  if (!original) return { texto: ['Escríbeme una pregunta.'] };
  const leccion = leerEnsenanza(original);
  if (leccion) {
    if ('olvidar' in leccion) {
      const cuantas = ctx.memoria.ensenanzas.filter(e => esDeTema(e, leccion.olvidar)).length;
      return { titulo: 'Olvidar', texto: [cuantas ? `Listo, olvido ${cuantas === 1 ? 'lo que me enseñaron' : `las ${cuantas} cosas que me enseñaron`} sobre «${leccion.olvidar}».` : `No tengo nada enseñado sobre «${leccion.olvidar}».`], olvidar: cuantas ? leccion.olvidar : undefined };
    }
    if (leccion.tipo === 'sinonimo') return { titulo: 'Aprendí un sinónimo', texto: [`Entendido: cuando digan «${leccion.tema}» entenderé «${leccion.texto}».`], ensenanza: leccion };
    if (leccion.tipo === 'respuesta') return { titulo: 'Aprendí una respuesta', texto: [`Entendido: si preguntan «${leccion.tema}», responderé: «${leccion.texto}».`], ensenanza: leccion };
    return { titulo: 'Aprendí algo nuevo', texto: [`Entendido, lo recordaré: «${leccion.texto}».`, `Pregúntame «¿qué es ${leccion.tema}?» cuando quieras.`], ensenanza: leccion };
  }
  const n = aplicarSinonimos(normalizar(original), ctx.memoria.ensenanzas);
  const corta = palabras(n).length <= 6;
  if (/^(hola|buenas|buenos dias|buenas tardes|buenas noches|hey|ola|hi|que mas|quiubo)( walle| sora)?$/.test(n)) return { titulo: 'Hola', texto: ['Hola, soy Walle, tu asistente más insano. Pregúntame lo que quieras de la operación, escribiendo o por voz.'], sugerencias: EJEMPLOS.slice(0, 4) };
  // Subir archivos de Descargas.
  const sube = subirDeDescargas(n, ctx);
  if (sube) return sube;
  // Navegar por la app.
  const ir = navegar(n, ctx);
  if (ir) return ir;
  if ((ctx.paginas ?? []).length && /\b(que modulos hay|que modulos tiene|que modulos tienes|cuales son los modulos|a donde me puedes llevar|a donde me llevas|que paginas hay|lista de modulos|todos los modulos)\b/.test(n)) return listarPaginas(ctx);
  if (corta && /\b(quien eres|quien sos|quien es (?:walle|sora)|como te llamas|cual es tu nombre|tu nombre|que eres|presentate|de donde saliste)\b/.test(n)) return quienSoy(ctx);
  if (/^(gracias|muchas gracias|mil gracias|listo|ok|okey|perfecto|vale|excelente|genial)( walle| sora)?$/.test(n)) return { texto: ['Con gusto. Aquí estoy para lo que necesites.'] };
  const vistaNombrada = () => ctx.vistas.find(v => v.claves.some(k => ` ${n} `.includes(` ${normalizar(k)} `))) ?? null;
  if (/\b(que aprendiste|que has aprendido|que aprendio|lo que aprendiste|que sabes de la operacion|que descubriste|que notaste|que has notado|que patrones|patrones|que has visto|que viste)\b/.test(n)) return aprendido(ctx, vistaNombrada(), false);
  if (/\b(algo raro|que esta raro|que hay raro|cosas raras|anomalia|anomalias|fuera de lo normal|que ves raro|inusual|atipico|atipicos|algo fuera de lo comun)\b/.test(n)) return aprendido(ctx, vistaNombrada(), true);
  if (corta && /\b(ayuda|que sabes|que puedes|que haces|como funcionas|que te puedo preguntar)\b/.test(n)) return ayuda(ctx);
  if (/\b(como vamos|como va la operacion|como esta la operacion|como van las operaciones|resumen|resumeme|resume|panorama general|vision general|novedades|seguimiento|alertas|que hay de nuevo|como estamos|estado de la operacion|que debo revisar|que hay que revisar)\b/.test(n)) {
    // Solo cuando piden el resumen («dame un resumen», «¿cómo va la operación?») se abre en grande; las alertas, novedades
    // o «qué debo revisar» van en el chat.
    const grande = /\b(resumen|resumeme|resume|panorama general|vision general|como vamos|como va la operacion|como esta la operacion|como van las operaciones|como estamos|estado de la operacion)\b/.test(n);
    // «Resumen de Warehouse» o «de Service Level»: solo ese grupo (si nombra los dos, toda la operación).
    const grupo = grupoPedido(n);
    if (grupo) return resumenGeneral(ctx, grande, grupo);
    const vista = vistaNombrada();
    if (vista) return seguimiento(ctx, vista);
    const otro = (ctx.resumenes ?? []).find(r => r.claves.some(k => ` ${n} `.includes(` ${normalizar(k)} `)));
    return otro ? resumenDeModulo(otro) : resumenGeneral(ctx, grande);
  }

  // Respuestas enseñadas que se parecen mucho a la pregunta.
  const ensenada = buscarConocimiento(original, ctx, null);
  if (ensenada) return ensenada;

  // «¿Qué es el DC?», «qué significa OOR», «explícame la ocupación».
  const def = /^(?:que|q) (?:es|son|significa|significan|quiere decir) (?:el |la |los |las |un |una |lo )?(.+)$|^(?:explicame|explica|definicion de|como se calcula|de donde sale|que significa) (?:el |la |los |las )?(.+)$/.exec(n);
  const temaDef = def ? (def[1] ?? def[2]).trim() : null;
  if (temaDef) {
    const r = buscarConocimiento(original, ctx, temaDef);
    if (r) return r;
  }

  // «¿Es normal?» y «¿cómo viene…?»: sobre lo que se nombre o, si no, sobre lo último que se preguntó.
  const RE_NORMAL = /\b(es normal|son normales|esta normal|estan normales|lo normal|normalmente|es raro|esta raro|esta bien|es mucho|es poco|cual es el rango|rango normal)\b/;
  const RE_TENDENCIA = /\b(tendencia|como viene|como vienen|como ha venido|como va|como van|viene subiendo|viene bajando|va subiendo|va bajando|esta subiendo|esta bajando|evolucion|comportamiento|historico|sube o baja)\b/;
  for (const [re, responderCon] of [[RE_NORMAL, esNormal], [RE_TENDENCIA, tendencia]] as const) {
    if (!re.test(n)) continue;
    const sin = n.replace(re, ' ').replace(/\s+/g, ' ').trim();
    const { periodo: pe, resto: re2 } = leerPeriodo(sin, ctx.hoy);
    let c = sin ? entender(re2, pe, ctx.vistas, ctx.previa) : null;
    if (c && !c.claro) c = null;
    c ??= ctx.previa;
    if (c && !c.estado) return responderCon(c, ctx);
  }

  const { periodo, resto } = leerPeriodo(n, ctx.hoy);
  const c = entender(resto, periodo, ctx.vistas, ctx.previa);
  const desconocidas = c ? c.sinEntender : palabras(resto).filter(t => t.length > 2 && !VACIAS.has(t));
  if (!c) return temaDef ? noSe(temaDef, desconocidas) : noEntendi(original, ctx, desconocidas);
  // Sin nada propio reconocible (medida, estado, lugar, agrupación, fecha o módulo) no se adivina.
  if (!c.claro) return temaDef ? noSe(temaDef, desconocidas) : noEntendi(original, ctx, desconocidas);
  if (c.estado) return responderEstado(c, ctx.hoy);
  return redactarDato(c, calcular(c, ctx.hoy), ctx.estudio);
}

/**
 * Aprender sola de una reformulación: si no entendió unas palabras (antes) y enseguida le preguntan casi lo mismo con
 * otras palabras que sí entiende (ahora), esas palabras desconocidas quieren decir lo mismo que las nuevas. Solo lo
 * aprende si, con ese sinónimo, la pregunta de antes queda bien entendida.
 */
export function aprenderDeReformulacion(antes: { pregunta: string; desconocidas: readonly string[] }, ahora: string, r: Respuesta, ctx: Contexto): { tema: string; texto: string } | null {
  if (!antes.desconocidas.length || antes.desconocidas.length > 3 || r.noEntendida || !r.consulta || r.desconocidas?.length) return null;
  const sig = (t: string) => palabras(normalizar(t)).filter(x => x.length > 1 && !VACIAS.has(x));
  const igual = (x: string, y: string) => raiz(x) === raiz(y);
  const a = sig(antes.pregunta), b = sig(ahora);
  const desc = antes.desconocidas.map(normalizar).filter(Boolean);
  const posDesc = desc.map(d => a.findIndex(x => igual(x, d)));
  if (posDesc.some(i => i < 0) || posDesc.some((i, k) => k > 0 && i !== posDesc[k - 1] + 1)) return null;
  const nuevas = b.map((x, i) => ({ x, i })).filter(({ x }) => !a.some(y => igual(x, y)));
  const restoA = a.filter(x => !desc.some(d => igual(x, d)));
  const todoIgual = restoA.every(x => b.some(y => igual(x, y)));
  if (!nuevas.length || nuevas.length > 3 || !todoIgual || (!restoA.length && nuevas.length !== 1)) return null;
  if (nuevas.some(({ i }, k) => k > 0 && i !== nuevas[k - 1].i + 1)) return null;
  const tema = desc.join(' '), texto = nuevas.map(({ x }) => x).join(' ');
  if (tema === texto) return null;
  // Prueba: con el sinónimo nuevo, ¿la pregunta de antes queda entendida?
  const prueba: Ensenanza = { id: 'prueba', tipo: 'sinonimo', tema, texto, usuario: 'Walle', fecha: '' };
  const otra = responder(antes.pregunta, { ...ctx, previa: null, memoria: { ...ctx.memoria, ensenanzas: [prueba, ...ctx.memoria.ensenanzas] } });
  return otra.noEntendida || otra.desconocidas?.length || !otra.consulta ? null : { tema, texto };
}

const noSe = (tema: string, desconocidas: string[]): Respuesta => ({ titulo: 'Aún no lo sé', texto: [`Todavía no sé qué es «${tema}». Enséñame escribiendo: aprende que ${tema} es …`], noEntendida: true, desconocidas });

function noEntendi(original: string, ctx: Contexto, desconocidas: string[]): Respuesta {
  // Lo que enseñaron que hable de lo mismo, o lo más parecido del glosario.
  const n = normalizar(original);
  const dato = ctx.memoria.ensenanzas.filter(e => e.tipo === 'dato').map(e => ({ e, p: Math.max(parecido(n, e.texto), ` ${n} `.includes(` ${normalizar(e.tema)} `) ? 0.7 : 0) })).filter(x => x.p >= 0.5).sort((a, b) => b.p - a.p)[0];
  if (dato) return { titulo: 'Lo que me enseñaron', texto: [dato.e.texto, `Me lo enseñó ${dato.e.usuario} el ${fechaCorta(dato.e.fecha)}.`], desconocidas };
  const cercano = ctx.glosario.map(g => ({ g, p: Math.max(...g.terminos.map(t => parecido(original, t))) })).filter(x => x.p >= 0.5).sort((a, b) => b.p - a.p)[0];
  if (cercano) return { titulo: cercano.g.terminos[0], texto: [cercano.g.texto], enlace: cercano.g.ruta ? { texto: 'Ver en la app', ruta: cercano.g.ruta } : undefined, desconocidas };
  return {
    titulo: 'No entendí la pregunta',
    texto: [
      'Todavía no sé responder eso. Si me lo preguntas con otras palabras, aprendo por mi cuenta qué querías decir.',
      'Prueba con un dato y un lugar o una fecha, por ejemplo:',
    ],
    sugerencias: EJEMPLOS.slice(0, 5),
    noEntendida: true,
    desconocidas,
  };
}

/** El día de hoy en Colombia (día de Excel). */
export function hoyEnColombia(ahora = new Date()): number {
  const iso = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Bogota', year: 'numeric', month: '2-digit', day: '2-digit' }).format(ahora);
  return diaDeIso(iso);
}

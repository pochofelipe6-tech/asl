// Subir un Excel de conteos al módulo Inventario activos: cada fila es un conteo del formulario «Control de
// inventarios» (un CD con sus estibas, estibas plásticas, isotanques y HL). Al guardarlo, el archivo reemplaza
// todos los conteos guardados (ver POST /api/formularios/respuestas/reemplazar).
// Sirve el Excel que descarga Microsoft Forms (encabezados = las preguntas, fecha en «Hora de finalización») y uno
// armado a mano con los nombres cortos (CD, Fecha, Tipo A, 330cc x 30…). Las columnas se buscan por su título, sin
// importar mayúsculas, tildes ni el orden.
import { CDS_REGIONAL_NORTE, buscarFormulario, normalizarRespuestas, preguntasDe } from './formularios.ts';
import type { Pregunta, Respuestas } from './formularios.ts';

export const FORMULARIO_ACTIVOS = 'control-inventarios';
/** Lo mismo que lista la consulta de respuestas (MAX_RESPUESTAS_LISTADO): más no se vería en la página. */
export const MAX_CONTEOS_EXCEL = 5000;
/** Errores que se muestran (el total sí se cuenta completo). */
const MAX_ERRORES = 20;

export interface ConteoExcel { creado_en: string; respuestas: Respuestas }

export interface LecturaConteos {
  conteos: ConteoExcel[];
  /** Primeros errores, con el número de fila del Excel. */
  errores: string[];
  /** Filas con datos que no se pueden guardar. */
  filasConError: number;
  /** Preguntas obligatorias sin columna en el archivo. */
  faltan: string[];
  /** El archivo trae columna de fecha; si no, todos los conteos van con el día elegido. */
  conFecha: boolean;
  /** Primer y último día (Colombia) de los conteos, "AAAA-MM-DD". */
  desde: string | null;
  hasta: string | null;
}

// Sin tildes, mayúsculas ni espacios de sobra, y sin los signos del principio o del final: Microsoft Forms exporta
// algunas preguntas con punto («Cantidad de estibas tipo B.», «Necesidad de isotanques.», 15/12/2026).
const normal = (s: unknown) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ')
  .replace(/^[\s.,:;¿?¡!*]+|[\s.,:;¿?¡!*]+$/g, '').toLowerCase();

/** Encabezados de la fecha del conteo, en orden de preferencia (Microsoft Forms en español e inglés, o a mano). */
const COLUMNAS_FECHA = ['hora de finalizacion', 'completion time', 'fecha', 'fecha del conteo', 'fecha de envio', 'fecha envio', 'dia', 'hora de inicio', 'start time'];
const HORA = 3_600_000;
const DIA = 24 * HORA;

/** Nombres con que se reconoce la columna de cada pregunta. */
function nombresDe(p: Pregunta): string[] {
  const nombres = [p.titulo, p.id, p.id.replace(/_/g, ' '), ...(p.corto ? [p.corto] : [])];
  if (p.id === 'cd') nombres.push('centro de distribucion', 'centro');
  // La pregunta dice «Cantidad de cajas plásticas 330cc x 30», como en Microsoft Forms; un Excel hecho a mano puede
  // decir «estibas plásticas»: también se reconoce (en los dos casos se escriben cajas).
  const titulo = normal(p.titulo);
  if (titulo.includes('cajas plasticas')) nombres.push(titulo.replace('cajas plasticas', 'estibas plasticas'));
  if (titulo.includes('estibas plasticas')) nombres.push(titulo.replace('estibas plasticas', 'cajas plasticas'));
  return nombres.map(normal);
}

/**
 * Instante (ms) de una fecha del Excel, leída como hora de Colombia (UTC−5). Acepta el número de fecha de Excel y
 * los textos AAAA-MM-DD y DD/MM/AAAA, con hora opcional (también «2:30 p. m.»). Sin hora, mediodía. null si no es fecha.
 */
export function instanteDeFecha(valor: unknown): number | null {
  let pared: number | null = null; // la hora "de reloj" como si fuera UTC
  let conHora = false;
  if (typeof valor === 'number' && Number.isFinite(valor) && valor > 0) {
    pared = Math.round((valor - 25_569) * DIA / 1000) * 1000;
    conHora = !Number.isInteger(valor);
  } else if (typeof valor === 'string') {
    const t = normal(valor).replace(/\./g, '');
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[t ](\d{1,2}):(\d{2})(?::(\d{2}))?)?/.exec(t);
    let anio: number, mes: number, dia: number;
    if (m) [anio, mes, dia] = [Number(m[1]), Number(m[2]), Number(m[3])];
    else {
      m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})(?:,? (\d{1,2}):(\d{2})(?::(\d{2}))?)?/.exec(t);
      if (!m) return null;
      const [a, b] = [Number(m[1]), Number(m[2])];
      // En Colombia el día va primero; si el segundo número no puede ser mes, el archivo viene mes/día.
      [dia, mes] = b > 12 && a <= 12 ? [b, a] : [a, b];
      anio = Number(m[3]);
    }
    let hora = m[4] === undefined ? 12 : Number(m[4]);
    const minuto = m[5] === undefined ? 0 : Number(m[5]), segundo = m[6] === undefined ? 0 : Number(m[6]);
    conHora = m[4] !== undefined;
    if (conHora && /\bp ?m\b/.test(t) && hora < 12) hora += 12;
    if (conHora && /\ba ?m\b/.test(t) && hora === 12) hora = 0;
    if (mes < 1 || mes > 12 || dia < 1 || dia > 31 || hora > 23 || minuto > 59 || segundo > 59) return null;
    pared = Date.UTC(anio, mes - 1, dia, hora, minuto, segundo);
    if (new Date(pared).getUTCDate() !== dia) return null; // 31/02
    conHora = true; // ya trae la hora (o el mediodía)
  }
  if (pared === null) return null;
  if (!conHora) pared += 12 * HORA;
  const anio = new Date(pared).getUTCFullYear();
  if (anio < 2000 || anio > 2100) return null;
  return pared + 5 * HORA;
}

const diaDe = (ms: number) => new Date(ms - 5 * HORA).toISOString().slice(0, 10);

/**
 * Lee las filas de la primera hoja (como las da XLSX.utils.sheet_to_json con header: 1). diaSinFecha: el día
 * ("AAAA-MM-DD") de los conteos si el archivo no trae columna de fecha. Las filas se guardan en el orden del archivo:
 * si un CD tiene varias el mismo día, la de más abajo es la que cuenta (como el último envío del formulario).
 */
export function leerConteosExcel(filas: readonly (readonly unknown[])[], diaSinFecha: string): LecturaConteos {
  const formulario = buscarFormulario(FORMULARIO_ACTIVOS)!;
  const preguntas = preguntasDe(formulario);
  const vacia = (v: unknown) => v === null || v === undefined || (typeof v === 'string' && !v.trim());
  // Encabezado: la primera de las 10 primeras filas con la columna del CD y alguna cantidad.
  let filaTitulos = -1;
  let columnas = new Map<string, number>();
  for (let f = 0; f < Math.min(10, filas.length) && filaTitulos < 0; f++) {
    const titulos = (filas[f] ?? []).map(normal);
    const encontradas = new Map<string, number>();
    for (const p of preguntas) {
      const nombres = nombresDe(p);
      const i = titulos.findIndex(t => t && nombres.includes(t));
      if (i >= 0) encontradas.set(p.id, i);
    }
    if (encontradas.has('cd') && encontradas.size > 1) { filaTitulos = f; columnas = encontradas; }
  }
  const resultado: LecturaConteos = { conteos: [], errores: [], filasConError: 0, faltan: [], conFecha: false, desde: null, hasta: null };
  if (filaTitulos < 0) {
    resultado.faltan = ['la fila de títulos (con la columna CD y las cantidades)'];
    return resultado;
  }
  resultado.faltan = preguntas.filter(p => p.obligatoria && !columnas.has(p.id)).map(p => p.corto ?? p.titulo);
  const titulos = (filas[filaTitulos] ?? []).map(normal);
  const colFecha = COLUMNAS_FECHA.map(n => titulos.indexOf(n)).find(i => i >= 0) ?? -1;
  resultado.conFecha = colFecha >= 0;
  if (resultado.faltan.length) return resultado;

  const cdsPorNombre = new Map(CDS_REGIONAL_NORTE.map(cd => [normal(cd), cd]));
  const base = instanteDeFecha(diaSinFecha);
  const error = (texto: string) => { resultado.filasConError++; if (resultado.errores.length < MAX_ERRORES) resultado.errores.push(texto); };
  for (let f = filaTitulos + 1; f < filas.length; f++) {
    const fila = filas[f] ?? [];
    if ([...columnas.values(), colFecha].every(i => i < 0 || vacia(fila[i]))) continue;
    const numero = f + 1;
    const cdTexto = vacia(fila[columnas.get('cd')!]) ? '' : String(fila[columnas.get('cd')!]).trim();
    const donde = `Fila ${numero}${cdTexto ? ` (${cdTexto})` : ''}`;
    const entrada: Record<string, unknown> = {};
    for (const [id, i] of columnas) {
      const v = fila[i];
      entrada[id] = typeof v === 'string' ? v.trim() : v;
    }
    if (cdTexto) {
      const cd = cdsPorNombre.get(normal(cdTexto));
      if (!cd) { error(`${donde}: el CD «${cdTexto}» no es de la Regional Norte.`); continue; }
      entrada.cd = cd;
    }
    let ms: number | null;
    if (colFecha >= 0) {
      ms = instanteDeFecha(fila[colFecha]);
      if (ms === null) { error(`${donde}: la fecha «${String(fila[colFecha] ?? '')}» no es válida.`); continue; }
    } else ms = base;
    if (ms === null) { error(`${donde}: elige la fecha de los conteos.`); continue; }
    let respuestas: Respuestas;
    try { respuestas = normalizarRespuestas(formulario, entrada); }
    catch (e) { error(`${donde}: ${(e as Error).message}`); continue; }
    if (resultado.conteos.length >= MAX_CONTEOS_EXCEL) { error(`${donde}: el archivo pasa de ${MAX_CONTEOS_EXCEL.toLocaleString('es-CO')} conteos.`); continue; }
    // Un milisegundo por fila: así, entre conteos del mismo CD a la misma hora, el de más abajo es el último (sin
    // pasarlo nunca al día siguiente).
    const corrido = ms + resultado.conteos.length;
    const instante = diaDe(corrido) === diaDe(ms) ? corrido : ms;
    resultado.conteos.push({ creado_en: new Date(instante).toISOString(), respuestas });
    const dia = diaDe(ms);
    if (!resultado.desde || dia < resultado.desde) resultado.desde = dia;
    if (!resultado.hasta || dia > resultado.hasta) resultado.hasta = dia;
  }
  return resultado;
}

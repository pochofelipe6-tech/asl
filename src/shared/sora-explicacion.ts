// El resumen de la operación en pantalla completa (src/client/walle-resumen.ts): lo que WALL-E explica por su cuenta, sin
// Claude, y el resumen completo en texto, que se le pasa a Claude para que lo explique mejor cuando hay clave de la API.
import type { Linea } from './sora.ts';

/** Un módulo del resumen: todas sus líneas de seguimiento (con su nivel) y la página donde se abre. */
export interface ModuloResumen { modulo: string; ruta: string; lineas: Linea[] }
export interface DetalleResumen { modulos: ModuloResumen[]; sinDatos: string[] }
export type EstadoModulo = 'revisar' | 'bien' | 'normal';

export const estadoModulo = (m: ModuloResumen): EstadoModulo =>
  m.lineas.some(l => l.nivel === 'alerta') ? 'revisar' : m.lineas.some(l => l.nivel === 'bien') ? 'bien' : 'normal';
export const NOMBRE_ESTADO: Record<EstadoModulo, string> = { revisar: 'Para revisar', bien: 'Va bien', normal: 'Sin novedad' };

const sinPunto = (t: string) => t.trim().replace(/[.:;]+$/, '');
const cuantos = (n: number, uno: string, varios: string) => (n === 1 ? uno : varios.replace('#', String(n)));

// ---------- Las cifras de cada línea, para los indicadores de la ventana del resumen ----------

/** Cifras dentro de un texto (sin fechas, horas ni códigos como AV03): «26.595,2 HL», «73,4 %», «$12,5 M», «14». */
const CIFRA = /(?<![\p{L}\d/:.,$])[−+-]?\$?\d{1,3}(?:\.\d{3})*(?:,\d+)?(?![\d/:])(?:\s?(?:%|HL|M|h|días|pts)(?![\p{L}\d]))?/gu;
/** La cifra con la que empieza el valor de una línea («Inventario …: 26.595,2 HL (…)»), con su unidad si la tiene. */
const CIFRA_INICIAL = /^([−+-]?\$?\d{1,3}(?:\.\d{3})*(?:,\d+)?)(?![\d/:]|[.,]\d)(?:\s?(%|HL|M|h|días|pts)(?![\p{L}\d]))?/u;
const NO_UNIDAD = new Set(['del', 'las', 'los', 'por', 'con', 'sin', 'para', 'que', 'más', 'menos']);
const FECHA = /\d{1,2}\/\d{1,2}\/\d{2,4}/;

export interface CifraLinea { etiqueta: string; cifra: string; unidad: string; resto: string; fecha: string }
/** La cifra principal de una línea: lo que va antes de «: » es la etiqueta y el valor debe empezar por una cifra. */
export function cifraDeLinea(texto: string): CifraLinea | null {
  const i = texto.indexOf(': ');
  if (i < 0) return null;
  const antes = texto.slice(0, i);
  const valor = texto.slice(i + 2);
  const m = CIFRA_INICIAL.exec(valor);
  if (!m) return null;
  let unidad = m[2] ?? '';
  let resto = valor.slice(m[0].length);
  if (!unidad) {
    const u = /^\s(\p{L}{3,})(?=[\s,.;·)]|$)/u.exec(resto);
    if (u && !NO_UNIDAD.has(u[1].toLowerCase())) { unidad = u[1]; resto = resto.slice(u[0].length); }
  }
  const etiqueta = antes.replace(/\s*\(hasta el [^)]*\)/, '').replace(/\s+del\s+\d{1,2}\/\d{1,2}\/\d{2,4}/, '').trim();
  return {
    etiqueta: etiqueta || antes,
    cifra: m[1],
    unidad,
    resto: resto.replace(/^[\s,;·]+/, '').replace(/[.\s]+$/, ''),
    fecha: FECHA.exec(antes)?.[0] ?? '',
  };
}

/** El texto partido en trozos, marcando las cifras (para resaltarlas). */
export function partirCifras(texto: string): { texto: string; cifra: boolean }[] {
  const partes: { texto: string; cifra: boolean }[] = [];
  let desde = 0;
  for (const m of texto.matchAll(CIFRA)) {
    if (m.index! > desde) partes.push({ texto: texto.slice(desde, m.index), cifra: false });
    partes.push({ texto: m[0], cifra: true });
    desde = m.index! + m[0].length;
  }
  if (desde < texto.length) partes.push({ texto: texto.slice(desde), cifra: false });
  return partes;
}

/** La explicación de WALL-E por su cuenta: cómo va, qué revisar primero, qué va bien y por dónde empezar. */
export function explicarResumenLocal(d: DetalleResumen): string[] {
  if (!d.modulos.length) return ['Todavía no tengo datos cargados para explicarte la operación. Cuando subas los archivos del día, te hago el resumen.'];
  const revisar = d.modulos.filter(m => estadoModulo(m) === 'revisar');
  const bien = d.modulos.filter(m => estadoModulo(m) === 'bien');
  const p: string[] = [
    `Revisé los últimos datos de ${cuantos(d.modulos.length, '1 módulo', '# módulos')}: ${revisar.length ? cuantos(revisar.length, '1 tiene algo para revisar', '# tienen algo para revisar') : 'no hay nada urgente para revisar'}${bien.length ? ` y ${cuantos(bien.length, '1 va bien', '# van bien')}` : ''}.`,
  ];
  if (revisar.length) {
    p.push('Lo primero que revisaría:');
    for (const m of revisar.slice(0, 5)) p.push(`• ${m.modulo}: ${sinPunto(m.lineas.find(l => l.nivel === 'alerta')!.texto)}.`);
  }
  const buenas = d.modulos.flatMap(m => m.lineas.filter(l => l.nivel === 'bien').map(l => `• ${m.modulo}: ${sinPunto(l.texto)}.`)).slice(0, 4);
  if (buenas.length) p.push('Lo que va bien:', ...buenas);
  if (d.sinDatos.length) p.push(`Sin datos cargados todavía: ${d.sinDatos.join(', ')}. Cuando los subas, los incluyo.`);
  p.push(revisar.length
    ? `Mi recomendación: empieza por ${revisar[0].modulo}. En su tarjeta tienes el botón para abrirlo.`
    : 'Mi recomendación: sigue con la operación normal y vuelve a pedirme el resumen cuando subas datos nuevos.');
  return p;
}

/** Todo el resumen en texto, módulo por módulo, para que Claude lo explique (con el tope del borrador). */
export function textoResumen(d: DetalleResumen, max = 6_000): string {
  return [
    ...d.modulos.flatMap(m => [
      `${m.modulo} (${NOMBRE_ESTADO[estadoModulo(m)].toLowerCase()}):`,
      ...m.lineas.map(l => `- ${l.nivel === 'alerta' ? '[Revisar] ' : l.nivel === 'bien' ? '[Bien] ' : ''}${l.texto}`),
    ]),
    ...(d.sinDatos.length ? [`Sin datos cargados: ${d.sinDatos.join(', ')}.`] : []),
  ].join('\n').slice(0, max);
}

/** Lo que se le pide a Claude para explicar el resumen. */
export const PREGUNTA_EXPLICAR_RESUMEN = 'Explícame este resumen de la operación como a alguien que tiene que decidir hoy: qué va bien, qué preocupa y por qué, y qué conviene hacer primero. Usa solo estas cifras.';

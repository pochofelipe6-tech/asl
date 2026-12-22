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

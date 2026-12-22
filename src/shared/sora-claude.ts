// WALL-E con Claude: lo que comparten la página (src/client/sora.ts) y el servidor (src/server/sora-claude.ts).
// El motor de siempre (responder, src/shared/sora.ts) sigue haciendo las acciones (abrir, subir, enseñar) y las cifras
// exactas; Claude se piensa lo que el motor no entendió y las preguntas abiertas («¿por qué…?», «¿qué hago…?»), con los
// datos de la app que arma aquí la página. Sin clave de la API o si algo falla, queda la respuesta del motor.
import { normalizar, responder } from './sora.ts';
import type { Contexto, Respuesta, Tabla } from './sora.ts';

/** Topes de lo que la página manda (el servidor los vuelve a exigir). */
export const LIMITES_CLAUDE = { pregunta: 600, turnos: 8, turno: 1_500, contexto: 40_000, borrador: 6_000, aqui: 120, hoy: 60 } as const;

export type TurnoClaude = { rol: 'usuario' | 'walle'; texto: string };

/** Preguntas abiertas sobre un dato (para el motor «por» y «que» son palabras vacías, así que las «entiende»). */
const RE_ABIERTA = /\b(por que|porque|a que se debe|que paso con|que pasa con|que hago|que hacemos|que debo hacer|que deberia|deberiamos|recomiendas|recomiendame|recomendacion|como mejoro|como mejoramos|como podemos|analiza|analisis|compara|comparame|diferencia entre|conviene|opinas|explicame|explica)\b/;

/** Si se la piensa Claude: nunca las acciones; sí lo que el motor no supo o supo a medias, y las preguntas abiertas. */
export function pideClaude(pregunta: string, r: Respuesta): boolean {
  if (r.ir || r.subir || r.ensenanza || r.olvidar || r.resumen) return false;
  if (r.noEntendida || r.desconocidas?.length || r.consulta?.sinEntender.length) return true;
  return RE_ABIERTA.test(normalizar(pregunta));
}

const tablaEnTexto = (t: Tabla, max: number) => [t.columnas.join(' | '), ...t.filas.slice(0, max).map(f => f.join(' | ')),
  ...(t.filas.length > max ? [`(y ${t.filas.length - max} filas más)`] : []), ...(t.pie ? [t.pie.join(' | ')] : [])];

/**
 * Sin quién enseñó cada cosa: el motor pinta «Me lo enseñó <nombre> el <fecha>.» y ese nombre no debe salir de la app.
 * Aguanta nombres con puntos y la forma entre paréntesis.
 */
export const sinAutoria = (t: string) => t.replace(/\s*\(?Me lo enseñó .+? el \d{1,2}\/\d{1,2}\/\d{2,4}\.?\)?/g, '').trim();

/** Lo que respondió el motor, en texto: las cifras exactas que Claude debe respetar (sin quién enseñó qué). */
export function borradorLocal(r: Respuesta): string {
  const l = [r.titulo, r.valor, ...r.texto].filter((x): x is string => !!x).map(sinAutoria).filter(Boolean);
  if (r.tabla) l.push(...tablaEnTexto(r.tabla, 40));
  return l.join('\n').slice(0, LIMITES_CLAUDE.borrador);
}

/** Preguntas fijas que el motor responde con las fórmulas de cada módulo: sus tablas van como datos exactos. */
const BASE: Record<string, string[]> = {
  inventario: ['inventario por CD', 'ocupación por CD', 'DC por CD', 'tránsitos por CD', 'FRC por CD', 'cuántos SKU hay en quiebre por CD'],
  estibas: ['estibas por CD', 'estibas vacías por CD'],
  bajas: ['bajas por CD', 'bajas por motivo'],
  wip: ['usabilidad WIP por CD'],
  ofe: ['OFE por CD'],
};

/**
 * Los datos de la operación en texto compacto, para Claude. Sale igual mientras no cambien los datos (así el servidor lo
 * aprovecha en la caché de la API). Sin la memoria (las enseñanzas van aparte, sin quién las enseñó) ni nombres de
 * personas: solo cifras por CD, el seguimiento de cada módulo, los resúmenes de los demás y lo que WALL-E notó.
 */
export function contextoDeDatos(ctx: Contexto, max: number = LIMITES_CLAUDE.contexto): string {
  const l: string[] = [];
  const limpio: Contexto = { ...ctx, previa: null, memoria: { ensenanzas: [], pendientes: [] } };
  for (const v of ctx.vistas) {
    l.push('', `MÓDULO ${v.nombre} (${v.fuente}${v.carga ? `; ${v.carga}` : ''})`);
    try { for (const x of v.seguimiento?.() ?? []) l.push(`- ${x.texto}`); } catch { /* Un módulo raro no tumba el resto. */ }
    for (const p of BASE[v.id] ?? []) {
      try { const r = responder(p, limpio); if (r.tabla) l.push(`${r.titulo ?? p}:`, ...tablaEnTexto(r.tabla, 25)); } catch { /* Igual. */ }
    }
  }
  for (const r of ctx.resumenes ?? []) if (r.lineas.length) l.push('', `MÓDULO ${r.modulo}`, ...r.lineas.map(x => `- ${x.texto}`));
  const h = ctx.estudio?.hallazgos ?? [];
  if (h.length) l.push('', 'LO QUE WALL-E NOTÓ POR SU CUENTA', ...h.slice(0, 25).map(x => `- [${x.nivel === 'alerta' ? 'Revisar' : x.nivel === 'bien' ? 'Bien' : 'Info'}] ${x.modulo}: ${x.texto}`));
  return sinJefa(l.join('\n').trim()).slice(0, max);
}

/** La app nunca dice «jefa» (tampoco en lo que responde WALL-E): se cambia por «el Excel». */
export const sinJefa = (t: string) => t
  .replace(/\bde (?:la|su|tu|mi|nuestra) jefa\b/gi, 'del Excel')
  .replace(/\ba (?:la|su|tu|mi|nuestra) jefa\b/gi, 'al Excel')
  .replace(/\b(?:la|una|su|tu|mi|nuestra) jefa\b/gi, 'el Excel')
  .replace(/\bjefas?\b/gi, 'el Excel');

/**
 * El texto de Claude listo para pintar y decir: párrafos de texto plano (sin Markdown ni emojis), las listas con «• ».
 * Siempre se pinta con textContent: aquí no hay HTML que escapar.
 */
export function parrafosClaude(t: string): string[] {
  return sinJefa(t)
    .replace(/\r/g, '')
    .split('\n')
    .map(x => x
      .replace(/^\s*#{1,6}\s*/, '')
      .replace(/^\s*(?:[-*+]|\d+[.)])\s+/, '• ')
      .replace(/\*\*|__|`/g, '')
      .replace(/\p{Extended_Pictographic}\uFE0F?/gu, '')
      .replace(/[ \t]+/g, ' ')
      .trim())
    .filter(x => x && !/^[-—_=•]+$/.test(x));
}

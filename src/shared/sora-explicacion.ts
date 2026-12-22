// El resumen de la operación en pantalla completa (src/client/walle-resumen.ts): lo que WALL-E explica por su cuenta, sin
// Claude, y el resumen completo en texto, que se le pasa a Claude para que lo explique mejor cuando hay clave de la API.
// Va por grupos, como el menú principal: primero Warehouse con todos sus módulos y recomendaciones, y después Service Level.
import type { Linea } from './sora.ts';

/** Un módulo del resumen: todas sus líneas de seguimiento (con su nivel) y la página donde se abre. */
export interface ModuloResumen { modulo: string; ruta: string; lineas: Linea[] }
export interface DetalleResumen {
  modulos: ModuloResumen[];
  sinDatos: string[];
  /** La página de cada módulo sin datos (en el orden de sinDatos), para saber de qué grupo es. */
  rutasSinDatos?: string[];
  /** Solo ese grupo (cuando piden el resumen de Warehouse o de Service Level); sin grupo, toda la operación. */
  grupo?: GrupoModulo | null;
}
export type EstadoModulo = 'revisar' | 'bien' | 'normal';

export const estadoModulo = (m: ModuloResumen): EstadoModulo =>
  m.lineas.some(l => l.nivel === 'alerta') ? 'revisar' : m.lineas.some(l => l.nivel === 'bien') ? 'bien' : 'normal';
export const NOMBRE_ESTADO: Record<EstadoModulo, string> = { revisar: 'Para revisar', bien: 'Va bien', normal: 'Sin novedad' };

const sinPunto = (t: string) => t.trim().replace(/[.:;]+$/, '');
const cuantos = (n: number, uno: string, varios: string) => (n === 1 ? uno : varios.replace('#', String(n)));
const lista = (l: readonly string[]) => (l.length < 2 ? l.join('') : `${l.slice(0, -1).join(', ')} y ${l.at(-1)}`);

// ---------- Los grupos del menú principal (views/modulos.html) ----------

export type GrupoModulo = 'warehouse' | 'service-level';
/** Los grupos y sus páginas, en el orden del menú. */
export const GRUPOS: readonly { id: GrupoModulo; nombre: string; rutas: readonly string[] }[] = [
  { id: 'warehouse', nombre: 'Warehouse', rutas: ['/t1', '/wip', '/activos', '/formularios', '/ofe', '/bajas', '/estibas', '/solicitudes'] },
  { id: 'service-level', nombre: 'Service Level', rutas: ['/panel', '/preventas', '/inventario', '/carga-datos', '/if', '/forecast'] },
];
export const NOMBRE_GRUPO: Record<GrupoModulo, string> = { warehouse: 'Warehouse', 'service-level': 'Service Level' };
const rutaBase = (ruta: string) => ruta.split(/[?#]/)[0];
/** El grupo de una página (una que no esté en el menú va con Warehouse). */
export const grupoDeRuta = (ruta: string): GrupoModulo => GRUPOS.find(g => g.rutas.includes(rutaBase(ruta)))?.id ?? 'warehouse';
/** Para ordenar los módulos como en el menú: primero Warehouse y después Service Level. */
export function ordenDeRuta(ruta: string): number {
  const g = GRUPOS.findIndex(x => x.rutas.includes(rutaBase(ruta)));
  return g < 0 ? 99 : g * 20 + GRUPOS[g].rutas.indexOf(rutaBase(ruta));
}

/** Warehouse o Service Level si la pregunta nombra uno solo (con las formas mal escritas más comunes); si no, null. */
export function grupoPedido(n: string): GrupoModulo | null {
  const wh = /\bw\w{0,4} ?hou?se?\b|\balmacen(?:es)?\b|\bbodegas?\b/.test(n);
  const sl = /\bserv\w{0,6} ?l[ea]v[ea]l\b|\bnivel(?:es)? de servicio\b/.test(n);
  return wh === sl ? null : wh ? 'warehouse' : 'service-level';
}

/** Los grupos que trae el resumen, cada uno con sus módulos y los que no tienen datos. */
export function gruposDe(d: DetalleResumen): { id: GrupoModulo; nombre: string; modulos: ModuloResumen[]; sinDatos: string[] }[] {
  return GRUPOS.filter(g => !d.grupo || d.grupo === g.id).map(g => ({
    id: g.id, nombre: g.nombre,
    modulos: d.modulos.filter(m => grupoDeRuta(m.ruta) === g.id),
    sinDatos: d.sinDatos.filter((_, i) => grupoDeRuta(d.rutasSinDatos?.[i] ?? '') === g.id),
  })).filter(g => g.modulos.length || g.sinDatos.length);
}

// ---------- Recomendaciones ----------

/** Qué hacer según lo que hay que revisar: la primera regla del módulo que encaje con la alerta y, si ninguna, la general. */
const REGLAS: { rutas?: readonly string[]; si?: RegExp; hacer: string }[] = [
  { rutas: ['/inventario'], si: /ocupaci/i, hacer: 'Libera espacio en los CD con ocupación alta: adelanta despachos o mueve descargas a los CD que tienen capacidad.' },
  { rutas: ['/inventario'], si: /quiebre|safety/i, hacer: 'Prioriza el abastecimiento de los SKU en quiebre y bajo safety con el plan TMS del día.' },
  { rutas: ['/inventario'], si: /debajo de lo normal/i, hacer: 'Revisa con producción y el plan TMS por qué el inventario viene más bajo de lo normal.' },
  { rutas: ['/inventario'], hacer: 'Revisa la ocupación y la cobertura por CD antes de programar los despachos.' },
  { rutas: ['/estibas'], si: /vac[ií]a/i, hacer: 'Valida con los CD la madera adicional facturada (estibas vacías) y corrige la facturación donde no corresponda.' },
  { rutas: ['/estibas'], hacer: 'Revisa la facturación de estibas de los CD que se salen de lo normal.' },
  { rutas: ['/bajas'], hacer: 'Revisa los motivos que más pesan en las bajas y confirma que las bajas excepcionales tengan su soporte.' },
  { rutas: ['/wip'], si: /\bDT\b/, hacer: 'Revisa con el CD por qué bajaron los DT finalizados frente a lo normal.' },
  { rutas: ['/wip'], hacer: 'Refuerza el uso del WIP (armado, verificación y montacargas) en los CD que están por debajo de la meta.' },
  { rutas: ['/ofe'], hacer: 'Revisa los montacargas con OFE baja o mucho ralentí y reasigna equipos o turnos donde sobren.' },
  { rutas: ['/t1'], hacer: 'Revisa los tiempos de atención de vehículos (ATCT) en los CD que pasan la meta y su programación de citas.' },
  { rutas: ['/activos', '/formularios'], hacer: 'Programa los conteos pendientes en los CD que no tienen registro reciente.' },
  { rutas: ['/solicitudes'], hacer: 'Revisa y atiende las solicitudes de material pendientes de los centros.' },
  { rutas: ['/panel', '/if'], hacer: 'Prioriza la salida del producto más viejo (FEFO) en los CD con frescura baja.' },
  { rutas: ['/preventas'], hacer: 'Revisa la preventa de los CD que más se salen de lo normal y ajusta el abastecimiento.' },
  { rutas: ['/forecast'], si: /sin datos|no tiene datos|hasta el/i, hacer: 'Sube el forecast nuevo: el pronóstico se está quedando sin días.' },
  { si: /no tiene datos desde|hace \d+ d[ií]as/i, hacer: 'Sube los datos que faltan para que el seguimiento quede al día.' },
];
export interface Recomendacion { modulo: string; ruta: string; hacer: string; porque: string }
/** Una recomendación por cada módulo con algo para revisar: qué hacer y por qué (su primera alerta). */
export function recomendaciones(modulos: readonly ModuloResumen[]): Recomendacion[] {
  return modulos.filter(m => estadoModulo(m) === 'revisar').map(m => {
    const porque = sinPunto(m.lineas.find(l => l.nivel === 'alerta')!.texto);
    const regla = REGLAS.find(r => (!r.rutas || r.rutas.includes(rutaBase(m.ruta))) && (!r.si || r.si.test(porque)));
    return { modulo: m.modulo, ruta: m.ruta, hacer: regla?.hacer ?? `Abre ${m.modulo} y revisa lo que está fuera de lo normal.`, porque };
  });
}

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

/** La explicación de WALL-E por su cuenta: cómo va, y grupo por grupo (primero Warehouse) qué revisar, qué hacer y qué va bien. */
export function explicarResumenLocal(d: DetalleResumen): string[] {
  const alcance = d.grupo ? ` de ${NOMBRE_GRUPO[d.grupo]}` : '';
  if (!d.modulos.length) return [`Todavía no tengo datos cargados${alcance} para explicarte cómo va. Cuando subas los archivos del día, te hago el resumen.`];
  const grupos = gruposDe(d).filter(g => g.modulos.length);
  const conteo = (modulos: readonly ModuloResumen[], vacio: string) => {
    const revisar = modulos.filter(m => estadoModulo(m) === 'revisar').length, bien = modulos.filter(m => estadoModulo(m) === 'bien').length;
    return `${revisar ? cuantos(revisar, '1 tiene algo para revisar', '# tienen algo para revisar') : vacio}${bien ? ` y ${cuantos(bien, '1 va bien', '# van bien')}` : ''}`;
  };
  const de = d.grupo || grupos.length < 2 ? ` de ${grupos[0].nombre}` : ` (${grupos.map(g => `${g.modulos.length} de ${g.nombre}`).join(' y ')})`;
  const p: string[] = [`Revisé los últimos datos de ${cuantos(d.modulos.length, '1 módulo', '# módulos')}${de}: ${conteo(d.modulos, 'no hay nada urgente para revisar')}.`];
  const primeros: { grupo: string; modulo: string }[] = [];
  for (const g of grupos) {
    const rec = recomendaciones(g.modulos);
    const bien = g.modulos.filter(m => estadoModulo(m) === 'bien');
    p.push(`${g.nombre}:`);
    if (grupos.length > 1) p.push(`${cuantos(g.modulos.length, '1 módulo', '# módulos')}: ${conteo(g.modulos, 'ninguno tiene algo urgente')}.`);
    for (const r of rec.slice(0, 4)) p.push(`• ${r.modulo}: ${r.porque}. ${r.hacer}`);
    if (rec.length > 4) p.push(`• Para revisar también: ${lista(rec.slice(4).map(r => r.modulo))}.`);
    if (bien.length) p.push(`Va bien: ${lista(bien.map(m => `${m.modulo} (${sinPunto(m.lineas.find(l => l.nivel === 'bien')!.texto)})`))}.`);
    if (!rec.length && !bien.length) p.push('Sin novedades: todo dentro de lo normal.');
    if (rec.length) primeros.push({ grupo: g.nombre, modulo: rec[0].modulo });
  }
  if (d.sinDatos.length) p.push(`Sin datos cargados todavía: ${d.sinDatos.join(', ')}. Cuando los subas, los incluyo.`);
  const en = (x: { grupo: string; modulo: string }) => (grupos.length > 1 ? `${x.modulo} en ${x.grupo}` : x.modulo);
  p.push(!primeros.length ? 'Mi recomendación: sigue con la operación normal y vuelve a pedirme el resumen cuando subas datos nuevos.'
    : primeros.length === 1 ? `Mi recomendación: empieza por ${en(primeros[0])}. En su tarjeta tienes el botón para abrirlo.`
      : `Mi recomendación: empieza por ${en(primeros[0])} y después sigue con ${en(primeros[1])}. En cada tarjeta tienes el botón para abrirlo.`);
  return p;
}

/** Todo el resumen en texto, grupo por grupo y módulo por módulo, para que Claude lo explique (con el tope del borrador). */
export function textoResumen(d: DetalleResumen, max = 6_000): string {
  return gruposDe(d).flatMap(g => [
    `${g.nombre.toUpperCase()}:`,
    ...g.modulos.flatMap(m => [
      `${m.modulo} (${NOMBRE_ESTADO[estadoModulo(m)].toLowerCase()}):`,
      ...m.lineas.map(l => `- ${l.nivel === 'alerta' ? '[Revisar] ' : l.nivel === 'bien' ? '[Bien] ' : ''}${l.texto}`),
    ]),
    ...(g.sinDatos.length ? [`Sin datos cargados: ${g.sinDatos.join(', ')}.`] : []),
  ]).join('\n').slice(0, max);
}

/** Lo que se le pide a Claude para explicar el resumen: de toda la operación (primero Warehouse) o de un solo grupo. */
export function preguntaExplicarResumen(d: DetalleResumen): string {
  return d.grupo
    ? `Explícame este resumen de ${NOMBRE_GRUPO[d.grupo]} como a alguien que tiene que decidir hoy: qué va bien, qué preocupa y por qué, y tus recomendaciones para sus módulos, empezando por lo más urgente. Usa solo estas cifras.`
    : 'Explícame este resumen de la operación como a alguien que tiene que decidir hoy. Ve por partes: primero Warehouse (qué va bien, qué preocupa y por qué, y tus recomendaciones para sus módulos) y después Service Level, igual. Termina con qué conviene hacer primero. Usa solo estas cifras.';
}

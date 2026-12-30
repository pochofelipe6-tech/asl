// El resumen de la operación en pantalla completa (src/client/walle-resumen.ts): lo que Walle explica por su cuenta, sin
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
  { id: 'warehouse', nombre: 'Warehouse', rutas: ['/t1', '/wip', '/activos', '/formularios', '/ofe', '/bajas', '/estibas', '/estibas-certificadas', '/bloqueados', '/averias', '/solicitudes'] },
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

// ---------- Qué mide cada módulo, qué significa cada línea y qué hacer ----------

const CONTEOS = 'los conteos que registran los CD: estibas, estibas plásticas, isotanques y el producto por verter.';
/** Qué mide cada módulo, en palabras sencillas (lo primero que Walle explica de cada uno). */
const QUE_MIDE: Record<string, string> = {
  '/inventario': 'cuánto inventario hay en los CD de la regional (sin plantas), qué tan llenos están frente a su capacidad (ocupación), para cuántos días alcanza (DC) y cuántos SKU están en quiebre o fuera de rango.',
  '/estibas': 'las estibas que se facturan en el mes (Z45 de SAP) y las estibas vacías, que son madera facturada de más frente a la carga.',
  '/estibas-certificadas': 'las estibas que los CD envían certificadas a las plantas (Palmar y Barranquilla) frente a la meta del mes, con el Forms de envío de estibas certificadas.',
  '/bloqueados': 'el inventario por condición de SAP, en HL: disponible para venta, en calidad (revisión de calidad, reempaque, rentas o averías) y bloqueado, que no saldrá al mercado y queda pendiente de baja.',
  '/averias': 'las novedades en la recepción de vehículos de T1 (faltantes, fecha corta, estibas en mal estado, averías…) que registran los CD con el formulario de registro de averías: por día, causa, CD, origen, mes y SKU.',
  '/bajas': 'el valor neto en pesos de las bajas de producto del mes en SAP, por CD y por motivo (las anulaciones restan).',
  '/wip': 'qué tanto usan el WIP los CD: el promedio de armado, verificación y montacargas sobre los DT del día. La meta es 99 %.',
  '/ofe': 'cuánto trabajan los montacargas: las horas de movimiento y de carga sobre 24 h. El ralentí son las horas encendidos sin trabajar.',
  '/t1': 'los vehículos atendidos en los CD en el mes y cuánto tardan en promedio la atención y la espera (reporte ATCT).',
  '/activos': CONTEOS,
  '/formularios': CONTEOS,
  '/solicitudes': 'las solicitudes de material que hacen los centros: cuántas son, cuántas unidades piden y de cuántos centros.',
  '/panel': 'la frescura del producto en los CD, con el último archivo que se subió.',
  '/preventas': 'la preventa del día en HL: cuánto se puede despachar (disponible) y cuánto quedó agotado (SO).',
  '/if': 'la frescura del inventario que reportan los CD (IF): cuánto producto está vencido y cuánto tiene menos de 30 días de vida.',
  '/forecast': 'el pronóstico de venta (FRC) que se sube cada semana y hasta qué día alcanza.',
};

/** Qué significa cada línea del seguimiento: la primera regla que encaje con su texto. */
const SIGNIFICA: { si: RegExp; es: string }[] = [
  { si: /^Inventario regional/i, es: 'Es todo el inventario de los CD de la regional, sin contar las plantas.' },
  { si: /^Ocupación regional/i, es: 'Es qué tan llenos están los CD, sumados, frente a su capacidad.' },
  { si: /^CD en rojo de ocupación/i, es: 'Un CD en rojo está muy lleno: se le complica recibir más producto.' },
  { si: /^Ningún CD en rojo/i, es: 'Ningún CD está demasiado lleno.' },
  { si: /^DC regional/i, es: 'DC son los días de cobertura: para cuántos días alcanza el inventario según el pronóstico de venta.' },
  { si: /^SKU en quiebre/i, es: 'En quiebre es un SKU con venta pronosticada y sin producto en piso; bajo safety, uno con menos días de cobertura que su mínimo; y sobre el máximo, uno con más días de los que debería.' },
  { si: /^Tránsitos:/i, es: 'Tránsitos es el producto que va en camino a los CD, FRC es el pronóstico de venta del día y TMS es el plan de transporte.' },
  { si: /estibas facturadas/i, es: 'Es lo que va del mes hasta esa fecha.' },
  { si: /^Estibas vacías/i, es: 'Son estibas de madera facturadas de más frente a la carga (madera adicional).' },
  { si: /^Bloqueado del/i, es: 'Es el producto que no saldrá al mercado: queda pendiente de baja.' },
  { si: /^En calidad:/i, es: 'Es lo que está en revisión: novedad de calidad, reempaque, rentas o averías.' },
  { si: /^Más bloqueado en/i, es: 'Es el CD con más producto bloqueado y el producto que más pesa en toda la regional.' },
  { si: /netos en .*movimientos/i, es: 'Es el valor de las bajas que va del mes; las anulaciones ya están restadas.' },
  { si: /^CD con más bajas/i, es: 'Es el CD con más valor dado de baja en el mes; el motivo principal es el que más pesa en toda la regional.' },
  { si: /^Usabilidad WIP/i, es: 'Es el promedio de todos los CD ese día; la meta es 99 %.' },
  { si: /^CD por debajo de 99/i, es: 'Por debajo de la meta quiere decir que no todos sus DT pasaron por armado, verificación y montacargas.' },
  { si: /^Todos los CD en 99/i, es: 'Todos cumplen la meta.' },
  { si: /^OFE del/i, es: 'La OFE es el promedio de uso de los montacargas; el ralentí, las horas que estuvieron encendidos sin trabajar.' },
  { si: /^OFE más bajo/i, es: 'Es el CD con los montacargas menos aprovechados ese día.' },
  { si: /vehículos atendidos/i, es: 'Son los promedios del mes por vehículo.' },
  { si: /^Atención más lenta/i, es: 'Es el CD que más se demora en atender los vehículos en el mes.' },
  { si: /^IF del/i, es: 'Son los HL que reportaron los CD en el IF ese día.' },
  { si: /^Vencido:/i, es: 'Es el producto ya vencido y el que se vence en menos de 30 días: es el que hay que sacar primero.' },
  { si: /^Preventa del/i, es: 'Disponible es lo que se puede despachar; agotados (SO), lo que no tiene producto para cumplir.' },
  { si: /^CD con más agotados/i, es: 'Es el CD donde más pesa lo agotado frente a su preventa.' },
  { si: /^Forecast subido/i, es: 'El pronóstico se sube cada semana; cuando se acaba, el inventario se queda sin FRC para calcular la cobertura.' },
  { si: /^Conteo del/i, es: 'Es el último día en que los CD registraron conteos.' },
  { si: /contaron \d+ de \d+ CD/i, es: 'Faltaron CD por registrar su conteo ese día.' },
  { si: /no tiene datos de .+ el último que tiene/i, es: 'Ese CD no subió sus datos de ese día.' },
  { si: /no tiene datos desde/i, es: 'Mientras no se suba, este módulo sigue con datos viejos.' },
];

/** Lo que se sale de lo normal y el cambio frente al día anterior, dichos en palabras. */
function enPalabras(texto: string): string[] {
  const p: string[] = [];
  const normal = /por (debajo|encima) de lo normal \(([^()]+?) a ([^()]+?)\)/.exec(texto);
  if (normal) p.push(`Lo normal para este dato es entre ${normal[2]} y ${normal[3]}; está por ${normal[1]}.`);
  const dia = /\(([+−-])\s?([\d.,]+) (pts|%) vs\. el día anterior\)/.exec(texto);
  if (dia) {
    p.push(Number(dia[2].replace(/\./g, '').replace(',', '.')) === 0 ? 'Quedó igual que el día anterior.'
      : `Frente al día anterior ${dia[1] === '+' ? 'subió' : 'bajó'} ${dia[2]} ${dia[3] === 'pts' ? 'puntos' : '%'}.`);
  }
  return p;
}

/** Qué significa una línea del seguimiento, en una o dos frases (vacío si no hay nada que agregar). */
export function significado(texto: string): string {
  return [SIGNIFICA.find(r => r.si.test(texto))?.es, ...enPalabras(texto)].filter(Boolean).join(' ');
}

const NOMBRE = String.raw`[\p{Lu}][\p{L}.]*(?: [\p{L}.]+)*?`;
const EN_LISTA = new RegExp(String.raw`(?:^|, )(${NOMBRE}) \(?[−+-]?\$?\d`, 'gu');
const OTROS_LUGARES = [
  new RegExp(String.raw`más en (${NOMBRE}) \(`, 'u'),
  new RegExp(String.raw`\ben (${NOMBRE}) el \d`, 'u'),
  new RegExp(String.raw`^(${NOMBRE}) (?:subió|bajó|no tiene datos)`, 'u'),
];
/** Los CD que nombra una línea («…: Valledupar 102,7 %, Curumaní 99,1 %», «más en Turbaco (…)», «en Valledupar el …»). */
export function lugares(texto: string): string[] {
  const l: string[] = [];
  const i = texto.indexOf(': ');
  if (i >= 0) for (const m of texto.slice(i + 2).matchAll(EN_LISTA)) l.push(m[1]);
  for (const re of OTROS_LUGARES) { const m = re.exec(texto); if (m) l.push(m[1]); }
  return [...new Set(l)].slice(0, 4);
}

/** Qué hacer con cada alerta: la primera regla del módulo que encaje con su texto (con los CD que nombra, si los hay). */
const REGLAS: { rutas?: readonly string[]; si?: RegExp; hacer: (donde: string, texto: string) => string }[] = [
  { si: /puede faltar subir/i, hacer: (_, t) => `Sube ${/puede faltar subir (.+?)\.?$/.exec(t)?.[1] ?? 'los archivos que faltan'} para que el seguimiento quede al día.` },
  { si: /no tiene datos de .+ el último que tiene/i, hacer: d => `Confirma con ${d || 'el CD'} por qué no tiene datos de ese día y pídele que los suba.` },
  { rutas: ['/inventario'], si: /ocupaci/i, hacer: d => `Libera espacio en ${d || 'los CD con ocupación alta'}: adelanta despachos o mueve descargas a los CD que tienen capacidad.` },
  { rutas: ['/inventario'], si: /quiebre|safety/i, hacer: () => 'Prioriza el abastecimiento de los SKU en quiebre y bajo safety con el plan TMS del día; los ves en la pestaña Cobertura.' },
  { rutas: ['/inventario'], si: /debajo de lo normal/i, hacer: () => 'Revisa con producción y el plan TMS por qué el inventario viene más bajo de lo normal.' },
  { rutas: ['/inventario'], si: /encima de lo normal/i, hacer: () => 'Revisa por qué el inventario viene más alto de lo normal (menos despachos o más descargas) y cuida la ocupación de los CD.' },
  { rutas: ['/inventario'], hacer: () => 'Revisa la ocupación y la cobertura por CD antes de programar los despachos.' },
  { rutas: ['/estibas'], si: /vac[ií]a/i, hacer: d => `Valida con ${d || 'los CD'} la madera adicional facturada (estibas vacías) y corrige la facturación donde no corresponda.` },
  { rutas: ['/estibas'], hacer: () => 'Revisa la facturación de estibas de los CD que se salen de lo normal.' },
  { rutas: ['/bloqueados'], hacer: () => 'Gestiona la baja de lo bloqueado con los CD y deja escrito su motivo en Productos bloqueados.' },
  { rutas: ['/bajas'], hacer: d => `Revisa con ${d || 'los CD'} los motivos que más pesan en las bajas y confirma que las bajas excepcionales tengan su soporte.` },
  { rutas: ['/wip'], si: /\bDT\b.*debajo/, hacer: d => `Revisa con ${d || 'el CD'} por qué bajaron los DT finalizados frente a lo normal.` },
  { rutas: ['/wip'], si: /\bDT\b/, hacer: d => `Revisa con ${d || 'el CD'} por qué los DT finalizados se salen de lo normal.` },
  { rutas: ['/wip'], hacer: d => `Refuerza el uso del WIP (armado, verificación y montacargas) en ${d || 'los CD que están por debajo de la meta'}.` },
  { rutas: ['/ofe'], si: /ralent/i, hacer: d => `Revisa por qué los montacargas${d ? ` de ${d}` : ''} pasan tanto tiempo encendidos sin trabajar; apágalos o reasígnalos.` },
  { rutas: ['/ofe'], hacer: () => 'Revisa los montacargas con OFE baja o mucho ralentí y reasigna equipos o turnos donde sobren.' },
  { rutas: ['/t1'], hacer: d => `Revisa los tiempos de atención de vehículos en ${d || 'los CD que pasan la meta'} y su programación de citas.` },
  { rutas: ['/activos', '/formularios'], hacer: () => 'Pide a los CD que faltan que registren su conteo y programa los pendientes.' },
  { rutas: ['/solicitudes'], hacer: () => 'Revisa y atiende las solicitudes de material pendientes de los centros.' },
  { rutas: ['/if'], si: /Base Datos/i, hacer: () => 'Sube la Base Datos en IF para que los HL salgan bien.' },
  { rutas: ['/panel', '/if'], hacer: () => 'Prioriza la salida del producto más viejo (FEFO) y gestiona con calidad el vencido y el que tiene menos de 30 días.' },
  { rutas: ['/preventas'], si: /agotad/i, hacer: d => `Revisa el abastecimiento de ${d || 'los CD con más agotados'}: tránsitos, plan TMS e inventario disponible, para cumplir la preventa.` },
  { rutas: ['/preventas'], hacer: () => 'Revisa la preventa de los CD que más se salen de lo normal y ajusta el abastecimiento.' },
  { rutas: ['/forecast'], hacer: () => 'Sube el forecast nuevo: el pronóstico se está quedando sin días.' },
];
/** Qué hacer con una alerta de un módulo. */
export function consejo(m: { modulo: string; ruta: string }, texto: string): string {
  const regla = REGLAS.find(r => (!r.rutas || r.rutas.includes(rutaBase(m.ruta))) && (!r.si || r.si.test(texto)));
  return regla ? regla.hacer(lista(lugares(texto)), texto) : `Abre ${m.modulo} y revisa lo que está fuera de lo normal.`;
}

export interface Accion { hacer: string; porque: string }
export interface Recomendacion { modulo: string; ruta: string; acciones: Accion[] }
/** Lo que Walle recomienda en cada módulo con algo para revisar: qué hacer con cada alerta y por qué (las que piden lo mismo, juntas). */
export function recomendaciones(modulos: readonly ModuloResumen[]): Recomendacion[] {
  return modulos.filter(m => estadoModulo(m) === 'revisar').map(m => {
    const acciones: Accion[] = [];
    for (const l of m.lineas.filter(x => x.nivel === 'alerta')) {
      const hacer = consejo(m, l.texto), porque = sinPunto(l.texto), igual = acciones.find(a => a.hacer === hacer);
      if (igual) igual.porque += `; ${porque}`; else acciones.push({ hacer, porque });
    }
    return { modulo: m.modulo, ruta: m.ruta, acciones };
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

// ---------- La explicación de Walle ----------

const ORDEN_ESTADO: Record<EstadoModulo, number> = { revisar: 0, bien: 1, normal: 2 };
/** Los módulos como van en la ventana: primero los que tienen algo para revisar, después los que van bien y al final el resto. */
export const enOrden = (modulos: readonly ModuloResumen[]) => [...modulos].sort((a, b) => ORDEN_ESTADO[estadoModulo(a)] - ORDEN_ESTADO[estadoModulo(b)]);
/** El título de cada módulo en la explicación: «Seguimiento WIP (para revisar):». */
export const tituloModulo = (m: ModuloResumen) => `${m.modulo} (${NOMBRE_ESTADO[estadoModulo(m)].toLowerCase()}):`;

/** Todo lo que muestra un módulo, línea por línea: qué mide, qué significa cada dato y qué hacer con cada alerta. */
export function explicarModulo(m: ModuloResumen): string[] {
  const p = [tituloModulo(m)];
  const mide = QUE_MIDE[rutaBase(m.ruta)];
  if (mide) p.push(`Qué mide: ${mide}`);
  const dados = new Set<string>();
  for (const l of m.lineas) {
    const es = significado(l.texto);
    p.push(`• ${sinPunto(l.texto)}.${es ? ` ${es}` : ''}${l.nivel === 'bien' ? ' Esto va bien.' : ''}`);
    if (l.nivel !== 'alerta') continue;
    const c = consejo(m, l.texto);
    if (!dados.has(c)) { dados.add(c); p.push(`Consejo: ${c}`); }
  }
  const e = estadoModulo(m);
  if (e === 'bien') p.push('Consejo: Va bien; sigue así y vuelve a mirarlo con los datos nuevos.');
  if (e === 'normal') p.push('Consejo: Todo dentro de lo normal; por ahora no hace falta hacer nada aquí.');
  return p;
}

/**
 * La explicación de Walle por su cuenta, grupo por grupo (primero Warehouse): cada módulo con todo lo que muestra, qué
 * significa y un consejo por cada alerta; al final, por dónde empezar.
 */
export function explicarResumenLocal(d: DetalleResumen): string[] {
  const alcance = d.grupo ? ` de ${NOMBRE_GRUPO[d.grupo]}` : '';
  if (!d.modulos.length) return [`Todavía no tengo datos cargados${alcance} para explicarte cómo va. Cuando subas los archivos del día, te hago el resumen.`];
  const grupos = gruposDe(d), conModulos = grupos.filter(g => g.modulos.length);
  const conteo = (modulos: readonly ModuloResumen[], vacio: string) => {
    const revisar = modulos.filter(m => estadoModulo(m) === 'revisar').length, bien = modulos.filter(m => estadoModulo(m) === 'bien').length;
    return `${revisar ? cuantos(revisar, '1 tiene algo para revisar', '# tienen algo para revisar') : vacio}${bien ? ` y ${cuantos(bien, '1 va bien', '# van bien')}` : ''}`;
  };
  const de = d.grupo || conModulos.length < 2 ? ` de ${conModulos[0].nombre}` : ` (${conModulos.map(g => `${g.modulos.length} de ${g.nombre}`).join(' y ')})`;
  const p: string[] = [`Revisé los últimos datos de ${cuantos(d.modulos.length, '1 módulo', '# módulos')}${de}: ${conteo(d.modulos, 'no hay nada urgente para revisar')}. Te explico cada uno: qué mide, qué significa cada dato y qué hacer.`];
  const primeros: { grupo: string; modulo: string }[] = [];
  for (const g of grupos) {
    p.push(`${g.nombre}:`);
    if (conModulos.length > 1 && g.modulos.length) p.push(`${cuantos(g.modulos.length, '1 módulo', '# módulos')}: ${conteo(g.modulos, 'ninguno tiene algo urgente')}.`);
    for (const m of enOrden(g.modulos)) p.push(...explicarModulo(m));
    if (g.sinDatos.length) p.push(`Sin datos cargados todavía en ${g.nombre}: ${g.sinDatos.join(', ')}. Cuando los subas, los incluyo.`);
    const rec = recomendaciones(g.modulos);
    if (rec.length) primeros.push({ grupo: g.nombre, modulo: rec[0].modulo });
  }
  const en = (x: { grupo: string; modulo: string }) => (conModulos.length > 1 ? `${x.modulo} en ${x.grupo}` : x.modulo);
  p.push(!primeros.length ? 'Mi recomendación: sigue con la operación normal y vuelve a pedirme el resumen cuando subas datos nuevos.'
    : primeros.length === 1 ? `Mi recomendación: empieza por ${en(primeros[0])}. En su tarjeta tienes el botón para abrirlo.`
      : `Mi recomendación: empieza por ${en(primeros[0])} y después sigue con ${en(primeros[1])}. En cada tarjeta tienes el botón para abrirlo.`);
  return p;
}

/** Cómo se pinta cada párrafo de la explicación (la de Walle y la de Claude). */
export type TipoParrafo = 'grupo' | 'modulo' | 'vineta' | 'consejo' | 'mide' | 'texto';
/** El título que separa el análisis de Claude de la explicación de Walle. */
export const TITULO_ANALISIS = 'Mi análisis con más detalle:';
const TITULOS_GRUPO = new Set([...GRUPOS.map(g => `${g.nombre}:`), TITULO_ANALISIS].map(t => t.toLowerCase()));
export function tipoParrafo(t: string): TipoParrafo {
  const x = t.trim();
  if (TITULOS_GRUPO.has(x.toLowerCase())) return 'grupo';
  if (x.startsWith('• ')) return 'vineta';
  if (x.startsWith('Consejo:')) return 'consejo';
  if (x.startsWith('Qué mide:')) return 'mide';
  return x.endsWith(':') && x.length < 80 ? 'modulo' : 'texto';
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

/**
 * Lo que se le pide a Claude: Walle ya explicó todo módulo por módulo, así que Claude agrega un análisis corto de lo más
 * urgente y de cómo se relacionan los módulos (de toda la operación, primero Warehouse, o de un solo grupo).
 */
export function preguntaExplicarResumen(d: DetalleResumen): string {
  return d.grupo
    ? `Ya expliqué este resumen de ${NOMBRE_GRUPO[d.grupo]} módulo por módulo, con un consejo por cada alerta. Ahora dame tu análisis para decidir hoy: qué es lo más urgente y por qué, qué relación ves entre sus módulos y qué harías primero. Máximo 6 puntos que empiecen con «• ». Usa solo estas cifras.`
    : 'Ya expliqué este resumen de la operación módulo por módulo, con un consejo por cada alerta. Ahora dame tu análisis para decidir hoy, primero Warehouse y después Service Level: qué es lo más urgente y por qué, qué relación ves entre los módulos y qué harías primero. Máximo 8 puntos que empiecen con «• ». Usa solo estas cifras.';
}

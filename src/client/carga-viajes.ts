// Carga de datos → «4. Tránsitos»: el libro «4. Tránsitos Regional Norte» de la jefa armado para un día, hoja por hoja
// y en su orden, como se ve en su Excel: DATA con los viajes que ella mantiene a mano más el Tran de SAP del día, VTTP
// con el VTTP del día y todas sus tablas dinámicas recalculadas en su lugar, con sus colores y segmentaciones. Lo que
// ella llena a mano (sus hojas y celdas fijas, los viajes que mantiene) se escribe aquí, se pega desde Excel o se sube con
// su archivo. La plantilla (su libro) está en t1_hojas_manuales (src/server/hojas-manuales.ts); la regla de los viajes,
// en src/shared/viajes.ts; la DATA, en src/shared/libro-data.ts; cada hoja, en src/shared/libro-componer.ts.
import { porId } from './dom';
import { columnasViajes, entraPorMes, normalEntrega, transitosDelDia, viajesDeData, viajesPorDia, vttpPorDia } from '../shared/viajes';
import type { FilaVttp, Viaje } from '../shared/viajes';
import { hojasBaseDatos } from '../shared/base-datos';
import type { TablaBaseDatos } from '../shared/base-datos';
import { claveElemento, leerPlantillaLibro } from '../shared/libro-excel';
import type { FiltroLibro, HojaLibro, PlantillaLibro, ValorLibro } from '../shared/libro-excel';
import { ID_LIBRO, PREFIJO_TRANSITOS, componerHoja, diaDelArchivo, idHoja, libroParaGuardar } from '../shared/libro-componer';
import type { DatosDia, HojaCompuesta, LibroGuardado } from '../shared/libro-componer';
import { COL, construirData, vttpDelDia } from '../shared/libro-data';
import { mesesAtras, ventana, ventanaDelArchivo } from '../shared/libro-transitos';
import type { Registro } from '../shared/libro-tablas';
import { MESES } from '../shared/t1';
import { columnasTablaJefa } from '../shared/formatos-carga';
import { crear, fecha, hl, pedirBaseDatos, pedirViajes, pedirVttp, plural } from './inventario-comun';
import type { EstadosInventario } from './inventario-comun';
import { pintarLibro } from './libro-vista';
import type { Celda } from './libro-vista';

// ---------- Lo guardado ----------

interface Guardada<T> { version: number; datos: T; usuario_nombre?: string; actualizado_en?: string }
interface Libro { libro: Guardada<LibroGuardado>; hojas: Map<string, Guardada<HojaLibro>> }
interface Datos { version: string; porDia: Map<number, Viaje[]>; vttp: Map<number, Map<string, FilaVttp>>; base: TablaBaseDatos[] }

let libro: Libro | null = null;
let errorLibro = '';
let datos: Datos | null = null;
let diaElegido: number | null = null;
let hojaActiva: string | null = null;
const seleccionPorHoja = new Map<string, Celda | null>();
let aviso = '';

type HojaGuardada = { id: string } & Guardada<unknown>;
/**
 * Copia del libro en el navegador, hoja por hoja (unos 7 MB, más de un minuto con internet lento): solo se vuelve a
 * descargar la hoja que alguien cambió. La dirección de cada copia lleva la fecha de su último cambio.
 */
const COPIA_LIBRO = 'libro-transitos';
const rutaHoja = (id: string) => `/api/inventario/hojas/${encodeURIComponent(id)}`;
const abrirCopia = async () => ('caches' in window ? caches.open(COPIA_LIBRO).catch(() => null) : null);
async function guardarCopia(h: HojaGuardada) {
  if (!h.actualizado_en) return;
  try {
    const copia = await abrirCopia();
    if (!copia) return;
    const ruta = rutaHoja(h.id);
    for (const vieja of await copia.keys()) if (new URL(vieja.url).pathname === ruta) await copia.delete(vieja);
    await copia.put(`${ruta}?v=${encodeURIComponent(h.actualizado_en)}`, new Response(JSON.stringify(h), { headers: { 'Content-Type': 'application/json' } }));
  } catch { /* Sin espacio para la copia: la página funciona igual. */ }
}
/** Lo que responde el servidor, o un error con su mensaje. */
async function pedirJson<T>(url: string, mensaje: string): Promise<T> {
  const r = await fetch(url);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || mensaje);
  return cuerpo as T;
}
async function pedirHoja(id: string): Promise<HojaGuardada> {
  const h = await pedirJson<HojaGuardada>(rutaHoja(id), 'No se pudo traer el libro de tránsitos.');
  await guardarCopia(h);
  return h;
}

/** Trae el libro: de la copia del navegador lo que no ha cambiado y del servidor lo demás, avisando cuánto lleva. */
async function pedirLibro(avance: (texto: string) => void = () => undefined): Promise<Libro | null> {
  const { hojas: hay = [] } = await pedirJson<{ hojas?: { id: string; actualizado_en: string }[] }>(`/api/inventario/hojas?prefijo=${encodeURIComponent(PREFIJO_TRANSITOS)}&lista=1`, 'No se pudo traer el libro de tránsitos.');
  if (!hay.some(x => x.id === ID_LIBRO)) return null;
  const copia = await abrirCopia();
  const lista: HojaGuardada[] = [], faltan: string[] = [];
  await Promise.all(hay.map(async x => {
    const guardada = await copia?.match(`${rutaHoja(x.id)}?v=${encodeURIComponent(x.actualizado_en)}`).then(r => r?.json() as Promise<HojaGuardada> | undefined).catch(() => undefined);
    if (guardada?.datos) lista.push(guardada); else faltan.push(x.id);
  }));
  // De a dos (el servidor atiende pocas a la vez). Cada hoja que llega queda en la copia: si algo falla, al reintentar sigue desde ahí.
  const total = faltan.length;
  let listas = 0;
  const decir = () => avance(`Cargando el libro: ${listas} de ${plural(total, 'hoja', 'hojas')}… La primera vez puede tardar; después abre enseguida.`);
  const turno = async () => {
    for (let id = faltan.shift(); id; id = faltan.shift()) {
      const hoja = id;
      lista.push(await pedirHoja(hoja).catch(() => pedirHoja(hoja)));
      listas++;
      decir();
    }
  };
  if (total) { decir(); await Promise.all([turno(), turno()]); }
  const l = lista.find(x => x.id === ID_LIBRO) as Guardada<LibroGuardado> | undefined;
  if (!l) return null;
  const hojas = new Map<string, Guardada<HojaLibro>>();
  for (const x of lista) if (x.id.startsWith(idHoja(''))) hojas.set(x.id.slice(idHoja('').length), x as Guardada<HojaLibro>);
  return { libro: l, hojas };
}

/** Guarda una hoja (o el libro). Si alguien guardó antes, recarga y avisa. */
async function guardar(id: string, g: Guardada<unknown>): Promise<boolean> {
  const r = await fetch(`/api/inventario/hojas/${encodeURIComponent(id)}`, {
    method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ version: g.version, datos: g.datos }),
  });
  if (r.status === 401) { location.replace('/'); return false; }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) {
    aviso = cuerpo.error || 'No se pudo guardar el cambio.';
    if (r.status === 409) { libro = await pedirLibro().catch(() => libro); cacheDia = null; }
    alCambiar?.();
    return false;
  }
  g.version = Number(cuerpo.version);
  g.usuario_nombre = cuerpo.usuario_nombre;
  g.actualizado_en = cuerpo.actualizado_en;
  void guardarCopia({ id, ...g });
  return true;
}

/** Trae (o reutiliza) los viajes, el VTTP, Base Datos y el libro. false si aún no hay viajes guardados. */
export async function asegurarViajes(estados: EstadosInventario): Promise<boolean> {
  const version = [estados.viajes?.creado_en, estados.vttp?.creado_en, estados.baseDatos?.creado_en].join('|');
  try {
    if (!libro) {
      try { libro = await pedirLibro(cargandoLibro); errorLibro = ''; } catch (e) { errorLibro = e instanceof TypeError ? 'Sin conexión con el servidor.' : (e as Error).message; }
    }
    if (!estados.viajes) { datos = null; return Boolean(libro) || Boolean(errorLibro); }
    if (datos?.version === version) return true;
    cargandoLibro('Cargando los viajes…');
    const [v, t, b] = await Promise.all([
      pedirViajes(estados.viajes), estados.vttp ? pedirVttp(estados.vttp).catch(() => null) : null, estados.baseDatos ? pedirBaseDatos(estados.baseDatos).catch(() => null) : null,
    ]);
    datos = { version, porDia: viajesPorDia(v), vttp: vttpPorDia(t), base: hojasBaseDatos(b) };
    cacheDia = null;
    return true;
  } finally { cargandoLibro(''); }
}
/** Mientras llega el libro, dice en la pestaña qué se está cargando (antes quedaba en blanco). */
export function cargandoLibro(texto: string) { porId('cdViEstado').textContent = texto; }

// ---------- El día ----------

interface Dia { dia: number; datos: DatosDia; mantenidos: Viaje[]; tran: Viaje[]; total: number; diaVttp: number | null }
let cacheDia: { clave: string; d: Dia } | null = null;

function armarDia(l: Libro, d: Datos, dia: number): Dia {
  const mantenidos = d.porDia.get(0) ?? [];
  const tran = d.porDia.get(dia) ?? [];
  const clave = [d.version, dia, l.libro.version, ...[...l.hojas].map(([k, x]) => `${k}${x.version}`), JSON.stringify(l.libro.datos.atras), JSON.stringify(l.libro.datos.filtros.map(f => f.elementos.map(e => e.elegido)))].join('|');
  if (cacheDia?.clave === clave) return cacheDia.d;
  const t = transitosDelDia(dia, tran, mantenidos, d.vttp);
  const hoja = (n: string) => l.hojas.get(n)?.datos;
  const vttpPlantilla = hoja('VTTP');
  const vttp = t.vttp !== null && vttpPlantilla ? vttpDelDia(vttpPlantilla, d.vttp.get(t.vttp)!.values()) : null;
  const data = hoja('DATA');
  const { filas, registros } = data
    ? construirData({ data, viajes: t.viajes, dia, base: d.base, routes: hoja('Routes'), fuente: hoja('Fuente'), vttp: vttp ?? vttpPlantilla?.filas.filter(f => f[0] >= 1) })
    : { filas: [], registros: [] as Registro[] };
  const total = t.zltic.reduce((a, x) => a + x.valor, 0);
  const r: Dia = { dia, mantenidos, tran, total, diaVttp: t.vttp, datos: { dia, data: filas, registros, vttp, elegidos: elegidosDe(l.libro.datos), atras: l.libro.datos.atras } };
  cacheDia = { clave, d: r };
  return r;
}
const elegidosDe = (l: LibroGuardado) => new Map(l.filtros.map(f => [f.nombre, new Set(f.elementos.filter(e => e.elegido).map(e => e.nombre))]));

// ---------- Pintar ----------

let alCambiar: (() => void) | null = null;
let alReintentar: (() => void) | null = null;
/** Lo que hace la página al cambiar el día (volver a pintar) y al reintentar si el libro no llegó (volver a traerlo). */
export function alCambiarViajes(f: () => void, reintentar: () => void) {
  alCambiar = f;
  alReintentar = reintentar;
  porId<HTMLSelectElement>('cdViDia').addEventListener('change', e => { diaElegido = Number((e.target as HTMLSelectElement).value); f(); });
}

export function pintarViajes(resumen: HTMLElement) {
  const destino = porId('cdVi'), barra = porId('cdViBarra'), pestanas = porId('cdViHojas'), estado = porId('cdViEstado');
  const l = libro, d = datos;
  const dias = d ? [...d.porDia.keys()].filter(x => x > 0).sort((a, b) => b - a) : [];
  if (diaElegido === null || !dias.includes(diaElegido)) diaElegido = dias[0] ?? null;
  pintarSelector(dias);
  // El recuadro del resumen solo sale con un aviso (error o falta de datos); con todo en orden no se muestra.
  const avisar = (texto: string) => { resumen.textContent = texto; const caja = resumen.closest<HTMLElement>('.t1-filtros'); if (caja) caja.hidden = !texto; };
  if (!l && errorLibro) {
    // No se pudo traer (internet o servidor): se reintenta; no se pide volver a subir el archivo.
    avisar('');
    const reintentar = crear('button', 'pv-btn pv-btn-sec', 'Reintentar');
    reintentar.type = 'button';
    reintentar.addEventListener('click', () => { barra.replaceChildren(); destino.replaceChildren(); alReintentar?.(); });
    barra.replaceChildren(reintentar);
    pestanas.replaceChildren();
    estado.textContent = '';
    destino.replaceChildren(crear('p', 'xl-vacia', `No se pudo cargar el libro: ${errorLibro} Lo que ya se descargó queda guardado.`));
    return;
  }
  if (!l) {
    avisar('');
    barra.replaceChildren(botonSubirLibro('Subir su «4. Tránsitos» (.xlsx o .xlsm)'));
    pestanas.replaceChildren();
    estado.textContent = aviso;
    destino.replaceChildren(crear('p', 'xl-vacia', 'Sube su archivo «4. Tránsitos Regional Norte» para ver aquí sus hojas tal cual (la app lo guarda como plantilla).'));
    return;
  }
  const visibles = l.libro.datos.hojas.filter(h => !h.oculta && l.hojas.has(h.nombre));
  if (!hojaActiva || !l.hojas.has(hojaActiva)) hojaActiva = visibles[0]?.nombre ?? l.libro.datos.hojas[0]?.nombre ?? null;
  pintarPestanas(l, pestanas);
  if (!hojaActiva) return;
  const plantilla = l.hojas.get(hojaActiva)!.datos;
  const dia = diaElegido !== null && d ? armarDia(l, d, diaElegido) : null;
  const datosDia: DatosDia = dia?.datos ?? {
    dia: l.libro.datos.diaArchivo, data: l.hojas.get('DATA')?.datos.filas.filter(f => f[0] >= 1) ?? [], registros: [], vttp: null, elegidos: elegidosDe(l.libro.datos), atras: null,
  };
  const compuesta = componerHoja(l.libro.datos, plantilla, datosDia, n => l.hojas.get(n)?.datos);
  resumen.dataset.tipo = '';
  avisar(dia ? '' : 'Aún no hay ningún Tran guardado viaje por viaje: sube el Tran de SAP con la tarjeta Tránsito. Se ve el libro tal como se subió.');
  pintarBarra(l, barra, compuesta, dia);
  const nombreHoja = hojaActiva;
  const registrosDia = datosDia.registros;
  const conDatos = new Map<string, Set<string>>();
  const camposData = new Set(Object.keys(registrosDia[0] ?? {}));
  pintarLibro(destino, {
    compuesta, filtros: l.libro.datos.filtros, estado,
    seleccion: seleccionPorHoja.get(nombreHoja) ?? null,
    alSeleccionar: c => {
      const antes = seleccionPorHoja.get(nombreHoja);
      seleccionPorHoja.set(nombreHoja, c);
      aviso = '';
      // Los botones de la barra dependen de la fila elegida.
      if (!antes || antes.f !== c.f) pintarBarra(l, barra, compuesta, dia);
    },
    elegido: (f, n) => elegidoEnSegmentacion(l.libro.datos, f, n, datosDia.dia),
    conDatos: (f, n) => {
      if (!camposData.has(f.campo)) return f.elementos.find(e => e.nombre === n)?.conDatos ?? true;
      let s = conDatos.get(f.campo);
      if (!s) conDatos.set(f.campo, (s = new Set(registrosDia.map(r => claveElemento(r[f.campo] ?? null)))));
      return s.has(n);
    },
    alElegir: (f, nombres) => elegirEnSegmentacion(l, f, nombres, datosDia.dia),
    bloqueo: c => bloqueo(compuesta, plantilla, dia, c),
    alEditar: cambios => void editar(l, plantilla, dia, cambios),
    // En modo consulta pegar no hace nada (se da por atendido).
    alPegar: (desde, texto) => (document.documentElement.hasAttribute('data-solo-lectura') ? true : plantilla.nombre === 'DATA' && dia ? pegarEnData(l, dia, desde, texto) : false),
  });
  if (aviso) estado.textContent = aviso;
}

function pintarSelector(dias: readonly number[]) {
  const sel = porId<HTMLSelectElement>('cdViDia');
  if (sel.dataset.dias !== dias.join(',')) {
    sel.replaceChildren(...dias.map(x => { const o = crear('option', undefined, fecha(x)); o.value = String(x); return o; }));
    sel.dataset.dias = dias.join(',');
  }
  sel.value = String(diaElegido ?? '');
  sel.disabled = !dias.length;
}

/** Las pestañas de las hojas abajo, como en Excel (las ocultas, en una lista aparte). */
function pintarPestanas(l: Libro, caja: HTMLElement) {
  const enfocada = caja.contains(document.activeElement) ? (document.activeElement as HTMLElement).dataset.hoja : null;
  const botones = l.libro.datos.hojas.filter(h => !h.oculta && l.hojas.has(h.nombre)).map(h => {
    const b = crear('button', 'lb-pestana', h.nombre);
    b.type = 'button';
    b.setAttribute('role', 'tab');
    b.dataset.hoja = h.nombre;
    b.setAttribute('aria-selected', String(h.nombre === hojaActiva));
    b.addEventListener('click', () => { if (hojaActiva === h.nombre) return; hojaActiva = h.nombre; aviso = ''; alCambiar?.(); });
    return b;
  });
  const ocultas = l.libro.datos.hojas.filter(h => h.oculta && l.hojas.has(h.nombre));
  const elementos: HTMLElement[] = [...botones];
  if (ocultas.length) {
    const sel = crear('select', 'lb-ocultas');
    sel.setAttribute('aria-label', 'Hojas ocultas');
    const titulo = crear('option', undefined, `Hojas ocultas (${ocultas.length})`); titulo.value = '';
    sel.append(titulo, ...ocultas.map(h => { const o = crear('option', undefined, h.nombre); o.value = h.nombre; return o; }));
    sel.value = ocultas.some(h => h.nombre === hojaActiva) ? hojaActiva! : '';
    if (sel.value) sel.classList.add('lb-ocultas-activa');
    sel.addEventListener('change', () => { if (!sel.value) return; hojaActiva = sel.value; aviso = ''; alCambiar?.(); });
    elementos.push(sel);
  }
  caja.replaceChildren(...elementos);
  if (enfocada) [...caja.querySelectorAll<HTMLElement>('button')].find(x => x.dataset.hoja === enfocada)?.focus();
}

// ---------- Segmentaciones ----------

const NOMBRES_MES = MESES as readonly string[];
function elegidoEnSegmentacion(l: LibroGuardado, f: FiltroLibro, n: string, dia: number): boolean {
  if (l.atras && (f.campo === 'Mes' || f.campo === 'Año')) {
    for (const k of ventana(l.atras, dia)) {
      if (f.campo === 'Mes' ? NOMBRES_MES[k % 12] === n.toLowerCase() : String(Math.floor(k / 12)) === n) return true;
    }
    return false;
  }
  return f.elementos.find(e => e.nombre === n)?.elegido ?? false;
}

let esperaLibro = 0;
function elegirEnSegmentacion(l: Libro, f: FiltroLibro, nombres: string[] | null, dia: number) {
  const ld = l.libro.datos;
  if (ld.atras && f.campo === 'Año') { aviso = 'El año sale de los meses elegidos en Mes (el mes del día y los anteriores que dejes).'; alCambiar?.(); return; }
  if (ld.atras && f.campo === 'Mes') {
    // Los meses se guardan contando hacia atrás desde el día, como ella los corre cada mes; sin filtro, todos.
    ld.atras = nombres ? mesesAtras(nombres, dia) : Array.from({ length: 12 * 40 }, (_, i) => i);
    if (!ld.atras.length) ld.atras = [0];
  } else {
    for (const x of ld.filtros.filter(y => y.nombre === f.nombre)) for (const e of x.elementos) e.elegido = nombres ? nombres.includes(e.nombre) : true;
  }
  // Varios clics seguidos van en un solo guardado.
  clearTimeout(esperaLibro);
  esperaLibro = window.setTimeout(() => void guardar(ID_LIBRO, l.libro), 1200);
  alCambiar?.();
}

// ---------- Editar ----------

/** Lo que la app arma no se edita ahí: las tablas dinámicas, las filas del Tran en DATA y el VTTP de SAP. */
function bloqueo(c: HojaCompuesta, plantilla: HojaLibro, dia: Dia | null, x: Celda): string | null {
  // Modo consulta (no es administrador): se ve todo, pero no se escribe (el servidor tampoco lo guardaría).
  if (document.documentElement.hasAttribute('data-solo-lectura')) return 'solo un administrador puede cambiar datos; tu usuario puede ver y consultar.';
  for (const z of c.zonas) {
    if (x.f < z.f1 || x.f > z.f2 || x.c < z.c1 || x.c > z.c2) continue;
    if (z.tipo === 'tabla') return `es la tabla dinámica «${z.nombre}»: la calcula la app con la DATA del día.`;
    if (z.tipo === 'vttp') return 'sale del VTTP de SAP del día: súbelo en Carga de datos (tarjeta VTTP).';
    const arriba = dia ? dia.datos.data.length - dia.tran.length : 0;
    if (x.f <= arriba && x.c >= COL.material && x.c <= COL.placa) return null;
    if (x.f <= arriba) return 'esta columna es una fórmula de su DATA (la calcula la app); edita las columnas B a P.';
    return 'es una fila del Tran de SAP del día (la app la arma; las columnas Q a AR son sus fórmulas).';
  }
  if (plantilla.formulas[`${x.f},${x.c}`]) return 'es una fórmula con la fecha del día.';
  if (plantilla.nombre === 'DATA' && x.f >= 1) return 'en DATA se editan los viajes mantenidos a mano (arriba) o se pegan filas de la hoja DATA.';
  return null;
}

/** El texto escrito como lo guarda Excel: número (1.234,5), porcentaje, fecha (dd/mm/aaaa) o texto. */
export function valorEscrito(texto: string): ValorLibro {
  const t = texto.trim();
  if (!t) return null;
  if (/^-?\d+(,\d+)?$/.test(t)) return Number(t.replace(',', '.'));
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) return Number(t.replace(/\./g, '').replace(',', '.'));
  if (/^-?\d+\.\d+$/.test(t)) return Number(t);
  if (/^-?\d+(,\d+)?\s?%$/.test(t)) return Number(t.replace('%', '').replace(',', '.').trim()) / 100;
  const f = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/.exec(t);
  if (f && Number(f[2]) <= 12 && Number(f[1]) <= 31) { const anio = f[3].length === 2 ? 2000 + Number(f[3]) : Number(f[3]); return Date.UTC(anio, Number(f[2]) - 1, Number(f[1])) / 86400000 + 25569; }
  return texto;
}

/** Pone valores en la plantilla de una hoja (conserva el formato de cada celda). */
function ponerEnHoja(h: HojaLibro, cambios: readonly { f: number; c: number; v: ValorLibro }[]) {
  const porFila = new Map(h.filas.map(f => [f[0], f]));
  for (const x of cambios) {
    let fila = porFila.get(x.f);
    if (!fila) {
      if (x.v === null) continue;
      fila = [x.f, [], []];
      porFila.set(x.f, fila);
      h.filas.push(fila);
    }
    while (fila[1].length <= x.c) fila[1].push(null);
    while (fila[2].length <= x.c) fila[2].push(0);
    fila[1][x.c] = x.v;
    h.ultimaFila = Math.max(h.ultimaFila, x.f);
    h.ultimaColumna = Math.max(h.ultimaColumna, x.c);
  }
  h.filas.sort((a, b) => a[0] - b[0]);
}

const CAMPO_DATA: Partial<Record<number, keyof Viaje>> = {
  [COL.material]: 'material', [COL.descripcion]: 'descripcion', [COL.entrega]: 'entrega', [COL.fecha]: 'salida', [COL.factura]: 'factura', [COL.cdOrig]: 'cdOrig',
  [COL.cdOrigen]: 'cdOrigen', [COL.almOrig]: 'almOrig', [COL.lote]: 'lote', [COL.cantidad]: 'cantidad', [COL.um]: 'um', [COL.pedido]: 'pedido',
  [COL.cdDest]: 'cdDest', [COL.almDest]: 'almDest', [COL.placa]: 'placa',
};

/** Las filas de arriba de DATA (los viajes que ella mantiene), en su orden: cada una es un viaje de la lista. */
function viajesDeArriba(dia: Dia): (Viaje | undefined)[] {
  const arriba = dia.datos.data.slice(0, dia.datos.data.length - dia.tran.length);
  return arriba.map(f => dia.mantenidos.find(v => v.entrega === String(f[1][COL.entrega]) && v.material === String(f[1][COL.material])));
}

async function editar(l: Libro, plantilla: HojaLibro, dia: Dia | null, cambios: { f: number; c: number; texto: string }[]) {
  aviso = '';
  if (plantilla.nombre === 'DATA') {
    if (!dia) return;
    const arriba = viajesDeArriba(dia);
    const lista = dia.mantenidos.map(v => ({ ...v }));
    for (const x of cambios) {
      const original = arriba[x.f - 1];
      const v = original && lista[dia.mantenidos.indexOf(original)];
      const campo = CAMPO_DATA[x.c];
      if (!v || !campo) continue;
      const valor = valorEscrito(x.texto);
      if (campo === 'salida') v.salida = typeof valor === 'number' ? Math.floor(valor) : null;
      else if (campo === 'cantidad') v.cantidad = typeof valor === 'number' ? valor : 0;
      else if (campo === 'entrega' || campo === 'factura' || campo === 'pedido') v[campo] = normalEntrega(x.texto);
      else if (campo === 'cdDest' || campo === 'cdOrigen') v[campo] = x.texto.trim().toUpperCase();
      else (v as unknown as Record<string, string>)[campo] = x.texto.trim();
      if ((campo === 'entrega' || campo === 'material') && !v[campo]) { aviso = 'La entrega y el material no pueden quedar vacíos.'; alCambiar?.(); return; }
    }
    await guardarMantenidos(l, dia, lista);
    return;
  }
  const g = l.hojas.get(plantilla.nombre)!;
  ponerEnHoja(g.datos, cambios.map(x => ({ f: x.f, c: x.c, v: valorEscrito(x.texto) })));
  cacheDia = null;
  alCambiar?.();
  if (await guardar(idHoja(plantilla.nombre), g)) { aviso = `Guardado en «${plantilla.nombre}».`; alCambiar?.(); }
}

/** Filas copiadas de su hoja DATA (de la columna A en adelante): se agregan a los viajes que ella mantiene. */
function pegarEnData(l: Libro, dia: Dia, desde: Celda, texto: string): boolean {
  const filas = texto.replace(/\r\n?/g, '\n').split('\n').filter(Boolean).map(x => x.split('\t'));
  if (desde.c !== 0 || !filas.length || filas.some(f => f.length < 16)) return false;
  const nuevos = viajesDeData(filas.map(f => f.map(t => valorEscrito(t)) as (string | number | null)[]));
  if (!nuevos.length) { aviso = 'Lo pegado no trae viajes (entrega, material y CD destino en las columnas D, B y N).'; alCambiar?.(); return true; }
  const ya = new Set(dia.mantenidos.map(v => `${v.entrega}|${v.material}`));
  const agregar = nuevos.filter(v => !ya.has(`${v.entrega}|${v.material}`));
  if (!agregar.length) { aviso = 'Esos viajes ya están en la lista.'; alCambiar?.(); return true; }
  void guardarMantenidos(l, dia, [...dia.mantenidos, ...agregar]);
  return true;
}

async function comprimir(texto: string): Promise<ArrayBuffer> {
  return new Response(new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer();
}
async function subirCarga(tipo: string, nombre: string, columnas: unknown): Promise<void> {
  const r = await fetch(`/api/inventario/cargar/${tipo}`, {
    method: 'POST', body: await comprimir(JSON.stringify(columnas)),
    headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(nombre) },
  });
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar.');
}

/**
 * Guarda la lista de viajes que ella mantiene (el día 0 de los viajes) y vuelve a sacar el ZLTIC del último Tran con
 * esa lista (Tran del día + los que mantiene, del mes del día o del anterior), como lo arma su tabla dinámica.
 */
async function guardarMantenidos(l: Libro, dia: Dia, lista: Viaje[]) {
  if (!datos) return;
  if (!lista.length) { aviso = 'Debe quedar al menos un viaje en la lista (para vaciarla, sube su «4. Tránsitos» en Carga de datos).'; alCambiar?.(); return; }
  // Los HL de cada viaje, como la columna Hectolitros de su DATA.
  const { filas } = construirData({ data: l.hojas.get('DATA')!.datos, viajes: lista.map(v => ({ ...v, estado: 'mantenido' as const, transporte: '', sec: '' })), dia: dia.dia, base: datos.base });
  lista.forEach((v, i) => { const x = filas[i]?.[1][COL.hectolitros]; if (typeof x === 'number') v.hl = x; });
  try {
    aviso = 'Guardando los viajes que se mantienen…'; alCambiar?.();
    await subirCarga('viajes', 'Viajes que se mantienen (editado en la app)', columnasViajes(0, lista));
    datos.porDia.set(0, lista);
    const dias = [...datos.porDia.keys()].filter(x => x > 0);
    if (dias.length) {
      const ultimo = Math.max(...dias);
      const z = transitosDelDia(ultimo, datos.porDia.get(ultimo) ?? [], lista).zltic;
      await subirCarga('zltic', `Tránsito del ${fecha(ultimo)} con los viajes que se mantienen`, columnasTablaJefa({ tipo: 'zltic', dia: z.map(() => ultimo), clave: z.map(x => x.clave), valor: z.map(x => x.valor), repetidas: 0, descartadas: 0, enCero: 0, conTitulos: true }, new Set([ultimo])));
      const suman = lista.filter(v => entraPorMes(v.salida, ultimo)).length;
      aviso = `Guardado. Tránsito del ${fecha(ultimo)}: ${hl(z.reduce((a, x) => a + x.valor, 0))} HL (${plural(suman, 'fila mantenida suma', 'filas mantenidas suman')}).`;
    } else aviso = 'Guardado.';
    datos.version = `${datos.version}*`;
    cacheDia = null;
  } catch (e) { aviso = (e as Error).message; }
  alCambiar?.();
}

// ---------- Barra: filas, viajes y subir archivos ----------

const ICO = {
  subir: '<path d="M7 18.5a4.5 4.5 0 0 1-.6-9 6 6 0 0 1 11.6 1.4 3.8 3.8 0 0 1-.4 7.6z"/><path d="M12 16v-5.5M9.5 13 12 10.5l2.5 2.5"/>',
  agregar: '<path d="M12 5v14M5 12h14"/>',
  quitar: '<path d="M5 7h14M10 11v6M14 11v6M7 7l1 12.5h8L17 7M9.5 7V4.5h5V7"/>',
  insertar: '<rect x="3.5" y="4" width="17" height="6" rx="1.5"/><path d="M12 13v7M8.5 16.5h7"/>',
};
/** Botón con el diseño de la app: ícono, texto y la flecha en un círculo oscuro (amarillo si es la acción principal). */
function botonApp(texto: string, icono: string, principal = false): HTMLButtonElement {
  const b = crear('button', `lb-boton${principal ? ' lb-principal' : ''}`);
  b.type = 'button';
  b.innerHTML = `<svg class="lb-boton-ico" viewBox="0 0 24 24" aria-hidden="true">${icono}</svg><span></span><span class="lb-flecha" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="m10 7 5 5-5 5"/></svg></span>`;
  b.querySelector('span')!.textContent = texto;
  return b;
}

function pintarBarra(l: Libro, barra: HTMLElement, c: HojaCompuesta, dia: Dia | null) {
  const h = c.hoja;
  const elementos: HTMLElement[] = [];
  const sel = seleccionPorHoja.get(h.nombre) ?? null;
  if (h.nombre === 'DATA' && dia) {
    elementos.push(formularioViaje(l, dia));
    const arriba = viajesDeArriba(dia);
    const quitar = botonApp('Quitar viaje', ICO.quitar);
    quitar.type = 'button';
    quitar.title = 'Quita de la lista el viaje mantenido de la fila elegida';
    const elegido = sel && sel.f >= 1 ? arriba[sel.f - 1] : undefined;
    quitar.disabled = !elegido;
    quitar.addEventListener('click', () => {
      if (!elegido || !confirm(`¿Quitar de la lista el viaje ${elegido.entrega} (material ${elegido.material})? Deja de sumar en los tránsitos.`)) return;
      void guardarMantenidos(l, dia, dia.mantenidos.filter(v => v !== elegido));
    });
    elementos.push(quitar);
  } else if (!h.tablas.length && !h.segmentaciones.length) {
    const insertar = botonApp('Insertar fila', ICO.insertar);
    insertar.type = 'button'; insertar.title = 'Inserta una fila vacía arriba de la fila elegida';
    insertar.disabled = !sel;
    insertar.addEventListener('click', () => void moverFilas(l, h.nombre, 1));
    const eliminar = botonApp('Eliminar fila', ICO.quitar);
    eliminar.type = 'button'; eliminar.title = 'Elimina la fila elegida';
    eliminar.disabled = !sel;
    eliminar.addEventListener('click', () => void moverFilas(l, h.nombre, -1));
    elementos.push(insertar, eliminar);
  }
  // Todo lo de esta barra cambia datos: solo administradores (en modo consulta no se ve).
  for (const e of elementos) e.dataset.escribe = '';
  barra.replaceChildren(...elementos);
}

/** Inserta (1) una fila arriba de la elegida o elimina (-1) la elegida, corriendo lo de abajo. */
async function moverFilas(l: Libro, nombre: string, paso: 1 | -1) {
  const sel = seleccionPorHoja.get(nombre);
  const g = l.hojas.get(nombre);
  if (!sel || !g) return;
  const h = g.datos, f0 = sel.f;
  if (paso < 0 && !confirm(`¿Eliminar la fila ${f0 + 1} de «${nombre}»?`)) return;
  const mover = (f: number) => (f < f0 ? f : paso > 0 ? f + 1 : f === f0 ? -1 : f - 1);
  h.filas = h.filas.map(x => [mover(x[0]), x[1], x[2]] as typeof x).filter(x => x[0] >= 0);
  h.altos = Object.fromEntries(Object.entries(h.altos).map(([f, a]) => [mover(Number(f)), a] as const).filter(([f]) => f >= 0));
  h.filasOcultas = h.filasOcultas.map(mover).filter(f => f >= 0);
  h.combinadas = h.combinadas.filter(m => paso > 0 || m.f1 !== f0 || m.f2 !== f0)
    .map(m => ({ ...m, f1: m.f1 < f0 ? m.f1 : Math.max(f0, mover(m.f1)), f2: m.f2 < f0 ? m.f2 : Math.max(f0, mover(m.f2)) }));
  const claves = <T,>(o: Record<string, T> | undefined) => o && Object.fromEntries(Object.entries(o)
    .map(([k, x]) => { const [f, c] = k.split(',').map(Number); return [mover(f), c, x] as const; }).filter(([f]) => f >= 0).map(([f, c, x]) => [`${f},${c}`, x]));
  h.formulas = claves(h.formulas) ?? {};
  h.buscarv = claves(h.buscarv);
  for (const r of h.condicionales) for (const x of r.rangos) { if (x.f1 > f0) x.f1 = Math.max(f0, x.f1 + paso); if (x.f2 >= f0) x.f2 = Math.max(x.f1, x.f2 + paso); }
  h.ultimaFila = Math.max(0, h.ultimaFila + paso);
  cacheDia = null;
  alCambiar?.();
  if (await guardar(idHoja(nombre), g)) { aviso = paso > 0 ? `Fila insertada en «${nombre}».` : `Fila eliminada de «${nombre}».`; alCambiar?.(); }
}

function formularioViaje(l: Libro, dia: Dia): HTMLElement {
  const caja = crear('form', 'lb-agregar');
  caja.setAttribute('aria-label', 'Agregar un viaje que se mantiene');
  const entrega = crear('input'); entrega.placeholder = 'Entrega'; entrega.required = true; entrega.inputMode = 'numeric'; entrega.setAttribute('aria-label', 'Entrega');
  const material = crear('input'); material.placeholder = 'Material'; material.required = true; material.inputMode = 'numeric'; material.setAttribute('aria-label', 'Material');
  const boton = botonApp('Agregar viaje', ICO.agregar, true);
  boton.type = 'submit';
  boton.title = 'Agrega un viaje a los mantenidos a mano, arriba en DATA; lo demás se escribe en su fila (B a P). También se pueden pegar filas de la hoja DATA (desde la columna A).';
  caja.append(entrega, material, boton);
  caja.addEventListener('submit', ev => {
    ev.preventDefault();
    const e = normalEntrega(entrega.value), m = material.value.trim();
    if (!e || !m) return;
    if (dia.mantenidos.some(v => v.entrega === e && v.material === m)) { aviso = 'Ese viaje ya está en la lista.'; alCambiar?.(); return; }
    // Si salió en algún Tran guardado, se toma de ahí con todos sus datos.
    const delTran = [...(datos?.porDia.values() ?? [])].flat().find(v => v.entrega === e && v.material === m);
    const nuevo: Viaje = delTran ? { ...delTran } : { entrega: e, material: m, descripcion: '', salida: null, factura: '', cdOrig: '', cdOrigen: '', almOrig: '', lote: '', cantidad: 0, um: '', pedido: '', cdDest: '', almDest: '', placa: '', hl: 0, origen: '', destino: '' };
    void guardarMantenidos(l, dia, [...dia.mantenidos, nuevo]);
  });
  return caja;
}

const entradaArchivo = (alElegir: (archivo: File) => void) => {
  const input = crear('input');
  input.type = 'file';
  input.accept = '.xlsx,.xlsm,.xls,.xlsb,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12,application/vnd.ms-excel,application/vnd.ms-excel.sheet.binary.macroEnabled.12';
  input.hidden = true;
  input.addEventListener('change', () => { const a = input.files?.[0]; if (a) alElegir(a); input.value = ''; });
  return input;
};

/** Solo cuando aún no hay libro guardado: subir su «4. Tránsitos» como plantilla. */
function botonSubirLibro(texto: string): HTMLElement {
  const boton = botonApp(texto, ICO.subir, true);
  boton.type = 'button';
  boton.title = 'Toma su archivo «4. Tránsitos Regional Norte» completo como plantilla: todas las hojas, celdas, colores y tablas';
  const input = entradaArchivo(archivo => void subirLibro(archivo));
  boton.addEventListener('click', () => input.click());
  const caja = crear('span', 'lb-subir'); caja.append(boton, input);
  caja.dataset.escribe = ''; // Solo administradores.
  return caja;
}

async function subirLibro(archivo: File) {
  try {
    // De un .xls o un .xlsb la app no puede tomar las tablas dinámicas, segmentaciones ni colores que usa esta plantilla.
    if (/\.(xls|xlsb)$/i.test(archivo.name)) throw new Error(`«${archivo.name}» es un Excel ${/b$/i.test(archivo.name) ? 'binario (.xlsb)' : '97-2003 (.xls)'}: de ese formato la app no puede tomar las tablas dinámicas, segmentaciones ni colores de su «4. Tránsitos». Ábrelo en Excel, guárdalo como «Libro de Excel (.xlsx)» y súbelo de nuevo.`);
    aviso = `Leyendo ${archivo.name}…`; alCambiar?.();
    const p: PlantillaLibro = await leerPlantillaLibro(archivo, archivo.name);
    if (!p.hojas.some(h => h.nombre === 'DATA')) throw new Error(`${archivo.name} no tiene la hoja DATA: no parece su «4. Tránsitos».`);
    const dia = diaDelArchivo(p) ?? Math.floor(Date.now() / 86400000) + 25569;
    const previo = libro;
    const { libro: nuevo, hojas } = libroParaGuardar(p, dia, ventanaDelArchivo(p, dia), previo ? { hojas: [...previo.hojas.values()].map(x => x.datos) } : undefined);
    const l: Libro = { libro: { version: previo?.libro.version ?? 0, datos: nuevo }, hojas: new Map(hojas.map(h => [h.nombre, { version: previo?.hojas.get(h.nombre)?.version ?? 0, datos: h }])) };
    let i = 0;
    if (!await guardar(ID_LIBRO, l.libro)) return;
    for (const [n, g] of l.hojas) {
      aviso = `Guardando ${n} (${++i} de ${l.hojas.size})…`; alCambiar?.();
      if (!await guardar(idHoja(n), g)) return;
    }
    libro = l;
    cacheDia = null;
    aviso = `Se tomó ${archivo.name} como plantilla del «4. Tránsitos» (${plural(l.hojas.size, 'hoja', 'hojas')}).`;
  } catch (e) { aviso = (e as Error).message; }
  alCambiar?.();
}

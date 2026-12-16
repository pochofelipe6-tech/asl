// SKU pendientes por guardar (pestaña de Carga de datos): los productos que SAP trae y no están en Base Datos que se
// dejaron para después con «Guardar después» en la revisión de SAP (carga-datos.ts), porque aún no se sabían sus
// datos. Aquí se completan y se registran en Base Datos, o se quitan de la lista. La lista vive en el servidor como una
// hoja manual (id «sku:pendientes», src/shared/sku-pendientes.ts), así la ve todo el equipo.
import { ID_SKU_PENDIENTES, conPendiente, leerListaPendientes, sinPendientes } from '../shared/sku-pendientes';
import type { ListaSkuPendientes, NuevoPendiente, SkuPendiente } from '../shared/sku-pendientes';
import { catalogoFuente, problemasAlta } from '../shared/alta-fuente';
import type { AltaFuente, CatalogoFuente } from '../shared/alta-fuente';
import { maestrosBaseDatos } from '../shared/base-datos';
import { normal } from '../shared/formatos-carga';
import { porId } from './dom';
import { SIN_CONEXION, crear, fecha, formatoMomento, pedirBaseDatos, plural } from './inventario-comun';
import type { EstadosInventario } from './inventario-comun';
import { subirAltasFuente } from './alta-base-datos';
import { borradorFuente, camposFuente } from './formulario-fuente';
import type { BorradorFuente } from './formulario-fuente';

// ---------- La lista guardada ----------

const RUTA = '/api/inventario/hojas';
/** La última lista traída del servidor y su versión (para no pisar el cambio de otro). */
let conocida: { version: number; lista: ListaSkuPendientes } | null = null;
const avisos = new Set<() => void>();
/** Avisa cada vez que se trae o se cambia la lista. */
export function alCambiarPendientes(fn: () => void) { avisos.add(fn); }
const avisar = () => { for (const fn of avisos) fn(); };
/** La lista tal como se trajo la última vez (null si aún no se ha traído). */
export const pendientesConocidos = () => conocida?.lista ?? null;
/** El pendiente de ese material, si se conoce. */
export const pendienteDe = (material: string) => conocida?.lista.pendientes.find(x => normal(x.material) === normal(material)) ?? null;

async function traer(): Promise<{ version: number; lista: ListaSkuPendientes }> {
  const r = await fetch(`${RUTA}?prefijo=${encodeURIComponent(ID_SKU_PENDIENTES)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudo traer la lista de SKU pendientes.');
  const hoja = ((cuerpo.hojas ?? []) as { id: string; version: number; datos: unknown }[]).find(x => x.id === ID_SKU_PENDIENTES);
  const traida = { version: hoja ? Number(hoja.version) || 0 : 0, lista: leerListaPendientes(hoja?.datos) };
  // Un pedido que llega tarde no deja una lista más vieja que la que ya se conoce (p. ej. la recién guardada).
  if (!conocida || traida.version >= conocida.version) conocida = traida;
  return traida;
}
/** Trae la lista del servidor. */
export async function pedirPendientes(): Promise<ListaSkuPendientes> {
  const { lista } = await traer();
  avisar();
  return lista;
}

/** Los cambios de la lista, uno detrás de otro (dos clics seguidos no se pisan). */
let cola: Promise<unknown> = Promise.resolve();
/**
 * Cambia la lista partiendo de la del servidor. Si otro la guardó en medio (409), la vuelve a traer y repite el
 * cambio sobre la suya (hasta 3 veces).
 */
function cambiarPendientes(cambio: (l: ListaSkuPendientes) => ListaSkuPendientes): Promise<ListaSkuPendientes> {
  const hacer = async (): Promise<ListaSkuPendientes> => {
    for (let intento = 0; ; intento++) {
      const actual = await traer();
      const nueva = cambio(actual.lista);
      if (JSON.stringify(nueva) === JSON.stringify(actual.lista)) { avisar(); return nueva; }
      const r = await fetch(`${RUTA}/${encodeURIComponent(ID_SKU_PENDIENTES)}`, {
        method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ version: actual.version, datos: nueva }),
      });
      if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
      const cuerpo = await r.json().catch(() => ({}));
      if (r.status === 409 && intento < 3) continue;
      if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar la lista de SKU pendientes.');
      conocida = { version: Number(cuerpo.version) || actual.version + 1, lista: nueva };
      avisar();
      return nueva;
    }
  };
  const p = cola.then(hacer);
  cola = p.catch(() => undefined);
  return p;
}
/** Deja el producto para después (si ya estaba, queda con esta carga y con lo llenado ahora). */
export const dejarParaDespues = (nuevo: NuevoPendiente) => cambiarPendientes(l => conPendiente(l, nuevo, new Date().toISOString()));
/** Quita esos materiales de la lista. */
export const quitarDePendientes = (materiales: readonly string[]) => cambiarPendientes(l => sinPendientes(l, materiales));

/** La marca «En SKU pendientes» que llevan en la revisión de SAP los productos que ya están en la lista. */
export function marcaPendiente(): HTMLElement {
  const m = crear('span', 'cd-alta-chip', 'En SKU pendientes');
  m.title = 'Ya está en la pestaña «SKU pendientes» de Carga de datos';
  return m;
}

// ---------- La pestaña ----------

/** Base Datos con la que se arma el formulario (sus opciones) y se ve qué ya está en la hoja Fuente. */
let fuente: { version: string; catalogo: CatalogoFuente; materiales: { has(material: string): boolean } } | null = null;
let sinBase = '';
/** Lo que se va llenando de cada producto y de qué versión del pendiente salió (si el pendiente cambia, se rehace). */
const borradores = new Map<string, { borrador: BorradorFuente; ultima: string }>();
const errores = new Map<string, string>();
/** El producto que se está guardando y qué se hace con él. */
let guardando: { material: string; accion: 'registrar' | 'quitar' } | null = null;
let listo: { texto: string; tipo: 'ok' | 'aviso' } | null = null;

/** Trae la lista y Base Datos (la vigente). Los productos que ya están en la hoja Fuente salen de la lista. */
export async function asegurarPendientes(estados: EstadosInventario): Promise<void> {
  const [, base] = await Promise.all([
    traer(),
    estados.baseDatos && fuente?.version !== estados.baseDatos.creado_en ? pedirBaseDatos(estados.baseDatos).catch(() => null) : null,
  ]);
  if (!estados.baseDatos) { fuente = null; sinBase = 'Aún no hay Base Datos guardada: súbela con cualquier botón de «Formatos para cargar» (pestaña ZEXI).'; }
  else if (base) {
    fuente = { version: estados.baseDatos.creado_en, catalogo: catalogoFuente(base), materiales: maestrosBaseDatos(base)?.material ?? new Set() };
    sinBase = '';
  } else if (!fuente) sinBase = 'No se pudo traer Base Datos: vuelve a abrir la pestaña para registrar los productos.';
  avisar();
  const ya = fuente ? (conocida?.lista.pendientes ?? []).filter(x => fuente!.materiales.has(normal(x.material))) : [];
  if (ya.length) {
    try {
      await quitarDePendientes(ya.map(x => x.material));
      listo = { texto: `${enLista(ya.map(etiqueta))} ya ${ya.length > 1 ? 'están' : 'está'} en Base Datos: ${ya.length > 1 ? 'salieron' : 'salió'} de la lista.`, tipo: 'ok' };
    } catch { /* Se vuelve a intentar la próxima vez que se abra la pestaña. */ }
  }
}

const enLista = (xs: readonly string[]) => (xs.length > 1 ? `${xs.slice(0, -1).join(', ')} y ${xs.at(-1)}` : xs[0] ?? '');
const etiqueta = (x: { material: string; descripcion: string }) => `${x.material}${x.descripcion ? ` (${x.descripcion})` : ''}`;
const idDe = (material: string) => `cdPen${normal(material).replace(/[^a-z0-9]/g, '_')}`;
const textoError = (e: unknown) => (e instanceof TypeError ? SIN_CONEXION : (e as Error).message);
const deDonde = (x: SkuPendiente) => [
  `${plural(x.filas, 'fila', 'filas')} en «${x.archivo || 'sin archivo'}»`,
  `${x.de === 'plantas' ? 'inventario de las plantas' : x.de === 'transitos' ? 'tránsitos' : 'inventario de los CD'}${x.dia ? ` del ${fecha(x.dia)}` : ''}`,
  x.desde && !Number.isNaN(Date.parse(x.desde)) ? `pendiente desde el ${formatoMomento.format(new Date(x.desde))}` : '',
].filter(Boolean).join(' · ');

/** Pinta la pestaña con lo ya traído; foco: el id que queda con el foco. */
export function pintarPendientes(foco?: string) {
  const destino = porId('cdPen'), estado = porId('cdPenEstado');
  const lista = conocida?.lista.pendientes ?? [];
  if (estado.textContent !== (listo?.texto ?? '')) estado.textContent = listo?.texto ?? '';
  estado.dataset.tipo = listo?.tipo ?? '';
  porId('cdPenS').textContent = lista.length
    ? `${plural(lista.length, 'producto', 'productos')} de SAP que no ${lista.length > 1 ? 'están' : 'está'} en Base Datos y se ${lista.length > 1 ? 'dejaron' : 'dejó'} para después. Mientras no se registren, no se montan en el inventario (como en el Excel).`
    : 'Los productos de SAP que no están en Base Datos y se dejan para después con «Guardar después».';
  if (!lista.length) {
    destino.replaceChildren(crear('p', 'cd-pen-vacio', 'No hay SKU pendientes. Si al subir el inventario de SAP sale un producto que no está en Base Datos y aún no sabes sus datos, ábrelo con «Registrar» y pulsa «Guardar después»: queda aquí para completarlo luego.'));
    if (foco) document.getElementById(foco)?.focus();
    return;
  }
  const ul = crear('ul', 'cd-alta-lista cd-pen-lista');
  for (const x of lista) {
    const k = normal(x.material), id = idDe(x.material);
    const li = crear('li', 'cd-alta-item cd-pen-item');
    const cabeza = crear('div', 'cd-alta-cabeza');
    const nombre = crear('span', 'cd-alta-nombre');
    nombre.append(crear('b', undefined, x.material), ` ${x.descripcion || '(sin descripción)'} `, crear('small', undefined, `· ${deDonde(x)}`));
    cabeza.append(nombre);
    li.append(cabeza);
    if (fuente) {
      let b = borradores.get(k);
      if (!b || b.ultima !== x.ultima) { b = { borrador: borradorFuente(x.material, x.descripcion, fuente.catalogo, x.datos), ultima: x.ultima }; borradores.set(k, b); }
      const borrador = b.borrador;
      const f = crear('div', 'cd-alta-form');
      f.setAttribute('role', 'group');
      f.setAttribute('aria-label', `Registrar ${x.material} en Base Datos`);
      f.append(...camposFuente(borrador, fuente.catalogo, { prefijo: id, deshabilitado: guardando !== null, rehacer: pintarPendientes }));
      const error = errores.get(k);
      if (error) {
        const p = crear('p', 'wip-rev-nota cd-alta-error', error);
        p.id = `${id}Error`; p.tabIndex = -1; p.setAttribute('role', 'alert');
        f.append(p);
      }
      const acciones = crear('div', 'cd-alta-acciones');
      acciones.dataset.escribe = ''; // Guardar y quitar: solo administradores (en modo consulta no se ve).
      const ahora = guardando?.material === k ? guardando.accion : null;
      const quitar = crear('button', 'pv-btn fm-btn-sec', ahora === 'quitar' ? 'Quitando…' : 'Quitar de la lista');
      quitar.type = 'button'; quitar.id = `${id}Quitar`; quitar.disabled = guardando !== null;
      quitar.addEventListener('click', () => void quitarUno(x));
      const guardar = crear('button', 'pv-btn pv-btn-primary', ahora === 'registrar' ? 'Guardando…' : 'Guardar en Base Datos');
      guardar.type = 'button'; guardar.id = `${id}Guardar`; guardar.disabled = guardando !== null;
      guardar.addEventListener('click', () => void registrar(x, borrador));
      acciones.append(quitar, guardar);
      f.append(acciones);
      li.append(f);
    }
    ul.append(li);
  }
  const partes: HTMLElement[] = [];
  if (!fuente) {
    const p = crear('p', 'wip-rev-nota', sinBase || 'Cargando Base Datos…');
    p.dataset.tipo = 'aviso';
    partes.push(p);
  }
  destino.replaceChildren(...partes, ul);
  if (foco) document.getElementById(foco)?.focus();
}

/** Registra el producto en Base Datos y lo quita de la lista. */
async function registrar(x: SkuPendiente, borrador: BorradorFuente) {
  if (guardando) return;
  const k = normal(x.material), id = idDe(x.material);
  const alta = { ...borrador, material: x.material, descripcion: x.descripcion };
  const problemas = problemasAlta(alta);
  if (problemas.length) { errores.set(k, `Falta: ${problemas.join('; ')}.`); pintarPendientes(`${id}Error`); return; }
  guardando = { material: k, accion: 'registrar' }; errores.delete(k); listo = null;
  pintarPendientes();
  let foco = 'cdPenEstado';
  try {
    const { base, carga } = await subirAltasFuente([alta as AltaFuente]);
    fuente = { version: carga.creado_en, catalogo: catalogoFuente(base), materiales: maestrosBaseDatos(base)?.material ?? new Set() };
    borradores.delete(k);
    const volver = x.archivo ? ` Ya no hace falta dejarlo pendiente; para que cuente en el inventario${x.dia ? ` del ${fecha(x.dia)}` : ''}, vuelve a subir «${x.archivo}».` : '';
    listo = { texto: `Listo: ${etiqueta(x)} quedó en Base Datos (hoja Fuente) y se monta desde la próxima carga de SAP.${volver} Agrégalo también al Excel «Base Datos» de SharePoint.`, tipo: 'ok' };
    try { await quitarDePendientes([x.material]); }
    catch (e) { listo = { texto: `${listo.texto} No se pudo quitar de la lista (${textoError(e)}): sale sola la próxima vez que abras esta pestaña.`, tipo: 'aviso' }; }
  } catch (e) {
    errores.set(k, `No se guardó en Base Datos: ${textoError(e)}`);
    foco = `${id}Error`;
  } finally {
    guardando = null;
  }
  pintarPendientes(foco);
}

/** Quita el producto de la lista sin registrarlo (pide confirmación). */
async function quitarUno(x: SkuPendiente) {
  if (guardando) return;
  if (!confirm(`¿Quitar ${etiqueta(x)} de los SKU pendientes? No se registra en Base Datos; si SAP lo vuelve a traer, saldrá otra vez en la revisión.`)) return;
  const k = normal(x.material), id = idDe(x.material);
  guardando = { material: k, accion: 'quitar' }; errores.delete(k); listo = null;
  pintarPendientes();
  let foco = 'cdPenEstado';
  try {
    await quitarDePendientes([x.material]);
    borradores.delete(k);
    listo = { texto: `Se quitó ${etiqueta(x)} de la lista.`, tipo: 'ok' };
  } catch (e) {
    errores.set(k, `No se quitó de la lista: ${textoError(e)}`);
    foco = `${id}Error`;
  } finally {
    guardando = null;
  }
  pintarPendientes(foco);
}

// SKU pendientes por guardar: los productos que SAP trae y no están en la hoja Fuente de Base Datos, que el usuario
// dejó para registrar después (botón «Guardar después» de la revisión de SAP) porque aún no sabe sus datos. La lista
// se guarda en el servidor como una hoja manual (src/server/hojas-manuales.ts, id «sku:pendientes») y se ve en la
// pestaña «SKU pendientes» de Carga de datos, donde se completan y se registran en Base Datos (alta-fuente.ts).
// Mientras un producto esté pendiente no se monta en el inventario, como en el Excel (formato-sap.ts, sinFuente).
import { LINEAS_FUENTE } from './alta-fuente.ts';
import type { AltaFuente, LineaFuente } from './alta-fuente.ts';
import { normal } from './formatos-carga.ts';

export const ID_SKU_PENDIENTES = 'sku:pendientes';

/** Lo que se alcanzó a llenar del formulario de alta (lo demás se completa después). */
export type DatosAlta = Partial<Pick<AltaFuente, 'linea' | 'categoria' | 'factor' | 'cc' | 'empaque' | 'clase' | 'canal'>>;

export interface SkuPendiente {
  material: string; descripcion: string;
  datos: DatosAlta;
  /** La última carga en la que se dejó para después: el archivo, su día y si era el inventario de los CD, el de las plantas o los tránsitos. */
  archivo: string; dia: number | null; de: 'inventario' | 'plantas' | 'transitos';
  /** Cuántas filas del archivo trajo el producto. */
  filas: number;
  /** Cuándo se dejó para después la primera y la última vez (ISO). */
  desde: string; ultima: string;
}
export interface ListaSkuPendientes { pendientes: SkuPendiente[] }

/**
 * Lo que se pide para dejar un producto para después (las fechas las pone conPendiente). Lo llenado reemplaza lo de
 * antes (así se puede borrar un dato malo); con unir, solo se pone encima (cuando el formulario no partió de lo guardado).
 */
export type NuevoPendiente = Omit<SkuPendiente, 'desde' | 'ultima'> & { unir?: boolean };

const texto = (v: unknown, max: number) => (typeof v === 'string' ? v.trim().slice(0, max) : typeof v === 'number' && Number.isFinite(v) ? String(v) : '');
const entero = (v: unknown, minimo: number) => (typeof v === 'number' && Number.isInteger(v) && v >= minimo ? v : null);

/** Los datos de alta que valen (línea conocida, textos no vacíos, números mayores que 0); lo demás se descarta. */
export function datosAlta(v: unknown): DatosAlta {
  const o = v && typeof v === 'object' ? v as Record<string, unknown> : {};
  const d: DatosAlta = {};
  if ((LINEAS_FUENTE as readonly unknown[]).includes(o.linea)) d.linea = o.linea as LineaFuente;
  for (const k of ['categoria', 'empaque', 'clase', 'canal'] as const) {
    const t = texto(o[k], 120);
    if (t) d[k] = t;
  }
  for (const k of ['factor', 'cc'] as const) {
    const n = o[k];
    if (typeof n === 'number' && Number.isFinite(n) && n > 0) d[k] = n;
  }
  return d;
}

/** La lista tal como venga del servidor, revisada: sin productos repetidos ni campos raros (lo que no se entiende se descarta). */
export function leerListaPendientes(datos: unknown): ListaSkuPendientes {
  const lista = datos && typeof datos === 'object' && Array.isArray((datos as { pendientes?: unknown }).pendientes) ? (datos as { pendientes: unknown[] }).pendientes : [];
  const vistos = new Set<string>();
  const pendientes: SkuPendiente[] = [];
  for (const x of lista) {
    if (!x || typeof x !== 'object') continue;
    const o = x as Record<string, unknown>;
    const material = texto(o.material, 40);
    const k = normal(material);
    if (!k || vistos.has(k)) continue;
    vistos.add(k);
    const desde = texto(o.desde, 40);
    pendientes.push({
      material, descripcion: texto(o.descripcion, 200), datos: datosAlta(o.datos),
      archivo: texto(o.archivo, 200), dia: entero(o.dia, 1), de: o.de === 'plantas' || o.de === 'transitos' ? o.de : 'inventario', filas: entero(o.filas, 0) ?? 0,
      desde, ultima: texto(o.ultima, 40) || desde,
    });
  }
  return { pendientes };
}

/** ¿Ese material está en la lista? */
export const estaPendiente = (lista: ListaSkuPendientes, material: string) => lista.pendientes.some(x => normal(x.material) === normal(material));

/**
 * La lista con ese producto dejado para después (no cambia la que recibe). Si ya estaba, no se repite: queda con la
 * última carga y con lo llenado ahora (encima de lo de antes si nuevo.unir); conserva la fecha de la primera vez.
 */
export function conPendiente(lista: ListaSkuPendientes, nuevo: NuevoPendiente, ahora: string): ListaSkuPendientes {
  const k = normal(nuevo.material);
  if (!k) throw new Error('Falta el material.');
  const antes = lista.pendientes.find(x => normal(x.material) === k);
  const x: SkuPendiente = {
    material: nuevo.material.trim(), descripcion: nuevo.descripcion.trim() || antes?.descripcion || '',
    datos: nuevo.unir ? { ...antes?.datos, ...datosAlta(nuevo.datos) } : datosAlta(nuevo.datos),
    archivo: nuevo.archivo, dia: nuevo.dia, de: nuevo.de, filas: nuevo.filas,
    desde: antes?.desde || ahora, ultima: ahora,
  };
  return { pendientes: antes ? lista.pendientes.map(p => (p === antes ? x : p)) : [...lista.pendientes, x] };
}

/** La lista sin esos materiales (no cambia la que recibe). */
export function sinPendientes(lista: ListaSkuPendientes, materiales: Iterable<string>): ListaSkuPendientes {
  const quitar = new Set([...materiales].map(normal));
  return { pendientes: lista.pendientes.filter(x => !quitar.has(normal(x.material))) };
}

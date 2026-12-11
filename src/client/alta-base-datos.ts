// Registro de productos en Base Datos (hoja Fuente) desde la app: lo usan la revisión de SAP (carga-datos.ts) y la
// pestaña «SKU pendientes» (sku-pendientes.ts). Sube Base Datos completa con los productos al final de la hoja Fuente,
// como si se subiera el archivo, y avisa a quien lo pidió (alGuardarBaseDatos) para que no siga usando la anterior.
import { maestrosBaseDatos } from '../shared/base-datos';
import type { ColumnasBaseDatos } from '../shared/base-datos';
import { agregarAFuente } from '../shared/alta-fuente';
import type { AltaFuente } from '../shared/alta-fuente';
import { normal } from '../shared/formatos-carga';
import { consultarEstados, pedirBaseDatos } from './inventario-comun';
import type { CargaInventario } from './inventario-comun';

export async function comprimir(texto: string): Promise<ArrayBuffer> {
  return new Response(new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer();
}

const avisos = new Set<(carga: CargaInventario) => void>();
/** Avisa cada vez que se registra algo en Base Datos, con la carga de Base Datos que queda vigente. */
export function alGuardarBaseDatos(fn: (carga: CargaInventario) => void) { avisos.add(fn); }

/**
 * Sube Base Datos con esos productos al final de la hoja Fuente: reemplaza la guardada, como al subir el archivo. Parte
 * de la Base Datos vigente en el servidor (la que se tiene puede ser vieja si alguien subió otra después) y no vuelve a
 * agregar lo que ya esté. Devuelve la Base Datos que queda guardada y su carga.
 */
export async function subirAltasFuente(altas: readonly AltaFuente[]): Promise<{ base: ColumnasBaseDatos; carga: CargaInventario }> {
  const e = await consultarEstados();
  if (!e.baseDatos) throw new Error('No hay Base Datos guardada.');
  let carga = e.baseDatos;
  const vigente = await pedirBaseDatos(carga);
  const ya = maestrosBaseDatos(vigente)?.material;
  const faltan = altas.filter(a => !ya?.has(normal(a.material)));
  let base = vigente;
  if (faltan.length) {
    base = agregarAFuente(vigente, faltan);
    const nombre = `${carga.archivo.split(' · ')[0]} · ${faltan.map(a => a.material).join(', ')} agregado en la app`;
    const respuesta = await fetch('/api/inventario/cargar/base_datos', {
      method: 'POST', body: await comprimir(JSON.stringify(base)),
      headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(nombre) },
    });
    if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
    const cuerpo = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok) throw new Error(cuerpo.error || 'No se pudo guardar Base Datos.');
    // La carga nueva: lo siguiente que pida Base Datos ya no sale de la copia guardada de la anterior.
    if (cuerpo.creado_en) carga = { ...carga, archivo: nombre, creado_en: String(cuerpo.creado_en) };
  }
  for (const fn of avisos) fn(carga);
  return { base, carga };
}

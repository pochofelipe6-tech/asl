// Subir archivos de la carpeta Descargas cuando se lo piden a WALL-E («sube los archivos del ZEXI»). WALL-E (sora.ts) los
// busca en Descargas por medio del servidor (solo con la app en el computador: src/server/sora-descargas.ts), los trae
// y los deja en este navegador (IndexedDB); Carga de datos los toma al abrir y los sube con el botón de su tarjeta, con
// la revisión de siempre.
import { TIPOS_ARCHIVO, elegirArchivos } from '../shared/sora-archivos';
import { EXCEL_CORTADO, entradasZip } from '../shared/zip';
import type { ArchivoDescargas, Elegidos } from '../shared/sora-archivos';
import type { Respuesta } from '../shared/sora';

export interface GrupoSubida { formato: string; archivos: File[] }
interface Guardado { creado: number; grupos: GrupoSubida[] }

const BASE = 'sora', ALMACEN = 'subidas', CLAVE = 'pendiente';
/** Lo que se deja para Carga de datos vale unos minutos (si no se abrió, no se sube después por sorpresa). */
const VIGENCIA = 10 * 60_000;

function abrir(): Promise<IDBDatabase> {
  return new Promise((ok, mal) => {
    const r = indexedDB.open(BASE, 1);
    r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains(ALMACEN)) r.result.createObjectStore(ALMACEN); };
    r.onsuccess = () => ok(r.result);
    r.onerror = () => mal(r.error);
  });
}
async function usar<T>(modo: IDBTransactionMode, hacer: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const bd = await abrir();
  try {
    return await new Promise<T>((ok, mal) => {
      const t = bd.transaction(ALMACEN, modo);
      const r = hacer(t.objectStore(ALMACEN));
      t.oncomplete = () => ok(r.result);
      t.onerror = t.onabort = () => mal(t.error ?? r.error);
    });
  } finally { bd.close(); }
}

export const guardarSubida = (grupos: GrupoSubida[]) => usar('readwrite', s => s.put({ creado: Date.now(), grupos } satisfies Guardado, CLAVE));

/** Lo que dejó WALL-E para subir (una sola vez: se borra al tomarlo). */
export async function tomarSubida(): Promise<GrupoSubida[] | null> {
  try {
    const g = await usar<Guardado | undefined>('readonly', s => s.get(CLAVE));
    if (!g) return null;
    await usar('readwrite', s => s.delete(CLAVE));
    return Date.now() - g.creado <= VIGENCIA ? g.grupos : null;
  } catch { return null; }
}

const enLista = (l: readonly string[]) => (l.length <= 1 ? l.join('') : `${l.slice(0, -1).join(', ')} y ${l[l.length - 1]}`);
const comillas = (l: readonly string[]) => enLista(l.map(n => `«${n}»`));

/** Busca en Descargas lo que se pidió, lo trae y lo deja listo para Carga de datos. */
export async function prepararSubida(claves: readonly string[], diaDelMes: number | null): Promise<Respuesta> {
  const titulo = 'Subir archivos';
  const respuesta = await fetch('/api/sora/descargas');
  const cuerpo = await respuesta.json().catch(() => ({})) as { archivos?: ArchivoDescargas[]; error?: string; soloLocal?: boolean };
  if (cuerpo.soloLocal) {
    return { titulo, texto: ['Solo puedo entrar a tu carpeta Descargas con la app abierta en tu computador. Te llevo a Carga de datos para que elijas los archivos con el botón Subir.'], ir: { ruta: '/carga-datos', nombre: 'Carga de datos' } };
  }
  if (!respuesta.ok || !cuerpo.archivos) return { titulo, texto: [cuerpo.error || 'No pude revisar tu carpeta Descargas. Reintenta en un momento.'] };
  const tipos = TIPOS_ARCHIVO.filter(t => claves.includes(t.clave));
  const elegidos: Elegidos[] = tipos.map(t => elegirArchivos(cuerpo.archivos!, t, diaDelMes));
  const hallados = elegidos.filter(e => e.archivos.length);
  const noEstan = elegidos.filter(e => !e.archivos.length);
  const delDia = diaDelMes ? ` del ${diaDelMes}` : '';
  if (!hallados.length) {
    return { titulo, texto: [`No encontré en Descargas ${enLista(noEstan.map(e => e.tipo.nombre))}${delDia}. Busqué archivos como ${enLista(noEstan.map(e => e.tipo.ejemplo))}.`] };
  }
  // Se traen del computador y se dejan para Carga de datos.
  const grupos: GrupoSubida[] = [];
  for (const e of hallados) {
    const archivos: File[] = [];
    for (const a of e.archivos) {
      const r = await fetch(`/api/sora/descargas/archivo?nombre=${encodeURIComponent(a.nombre)}`);
      if (!r.ok) {
        const error = await r.json().catch(() => ({})) as { error?: string };
        return { titulo, texto: [error.error || `No pude traer «${a.nombre}» de Descargas.`] };
      }
      const archivo = new File([await r.blob()], a.nombre, { lastModified: a.modificado });
      // Un Excel que bajó cortado no se sube: se dice cuál es para bajarlo otra vez.
      if (/\.(xlsx|xlsm|xlsb)$/i.test(a.nombre) && await entradasZip(archivo).then(() => false, (error: Error) => error.message === EXCEL_CORTADO)) {
        return { titulo, texto: [`«${a.nombre}» está incompleto en Descargas: la descarga se cortó antes de terminar. Bájalo otra vez y me dices «sube ${e.tipo.nombre.replace(/ \(.*\)$/, '')}».`] };
      }
      archivos.push(archivo);
    }
    grupos.push({ formato: e.tipo.formato, archivos });
  }
  await guardarSubida(grupos);
  const nombres = hallados.flatMap(e => e.archivos.map(a => a.nombre));
  return {
    titulo,
    texto: [
      `Encontré en Descargas ${comillas(nombres)}.`,
      ...hallados.filter(e => e.falta).map(e => `Ojo: no está «${e.falta}» para subirlo junto con ${e.tipo.nombre}.`),
      ...(noEstan.length ? [`No encontré ${enLista(noEstan.map(e => e.tipo.nombre))}${delDia}.`] : []),
      'Te llevo a Carga de datos y los subo: revisa lo que se guarda y confirma.',
    ],
    ir: { ruta: '/carga-datos?walle=1&subir=1', nombre: 'Carga de datos' },
  };
}

// Los archivos que WALL-E sabe subir desde la carpeta Descargas («sube los archivos del ZEXI»): cómo se llaman allí y con
// qué botón de Carga de datos se suben. El servidor (src/server/sora-descargas.ts) solo da la lista de la carpeta y los
// archivos elegidos; aquí se elige cuáles son.

/** Sin tildes ni signos, en minúsculas (como compara WALL-E). */
const normalizar = (t: string) => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9ñ]+/g, ' ').trim();

export interface ArchivoDescargas { nombre: string; tamano: number; modificado: number }

export interface TipoArchivo {
  clave: string;
  /** Cómo lo nombra WALL-E («el ZEXI y el ZEXI Plantas»). */
  nombre: string;
  /** El botón de Carga de datos con el que se sube. */
  formato: 'sap' | 'zltic' | 'tms_cd' | 'vttp' | 'frc_semanal' | 'zexi';
  /** Palabras con las que lo piden. */
  claves: string[];
  /** Cómo se llama el archivo (sin extensión, sin tildes, minúsculas); el grupo 1, si lo hay, es el día del mes. */
  patron: RegExp;
  /** Cómo se llama en Descargas (para decirlo si no está). */
  ejemplo: string;
  /** Se sube a diario (entra en «sube los archivos de hoy»). */
  diario?: boolean;
}

export const TIPOS_ARCHIVO: readonly TipoArchivo[] = [
  // El de los CD y el de las plantas del mismo día (y si el de los CD viene en dos, KOPPS y Bavaria, los dos).
  { clave: 'sap', nombre: 'el ZEXI', formato: 'sap', claves: ['zexi', 'zexis', 'inventario sap', 'inventario de sap', 'sap', 'zexi plantas'], patron: /^zexi (\d{1,2})\b/, ejemplo: '«ZEXI dd.xlsx» y «ZEXI dd Plantas.xlsx»', diario: true },
  { clave: 'zltic', nombre: 'el Tran (Tránsito)', formato: 'zltic', claves: ['tran', 'transito', 'zltic', 'transitos de sap', 'listado de transitos', 'transito de sap'], patron: /^(?:tran|transitos) (\d{1,2})\b/, ejemplo: '«Tran dd.XLS»', diario: true },
  { clave: 'tms', nombre: 'el plan TMS', formato: 'tms_cd', claves: ['tms', 'plan tms', 'tms shipment plan', 'shipment plan', 'plan de cargue', 'programa de carga', 'tms cd', 'tms plantas'], patron: /^tms shipment plan(?: t1)? (\d{1,2})\b/, ejemplo: '«TMS Shipment Plan T1 dd de <Mes>.xlsb»', diario: true },
  { clave: 'vttp', nombre: 'el VTTP', formato: 'vttp', claves: ['vttp', 'zse16'], patron: /\bvttp\b/, ejemplo: '«ZSE16 VTTP.xlsx»' },
  { clave: 'frc', nombre: 'el Forecast Diario (FRC Semanal)', formato: 'frc_semanal', claves: ['forecast diario', 'frc semanal', 'forecast semanal', 'frc w', 'forecast'], patron: /^5 forecast diario\b|^forecast diario\b/, ejemplo: '«5. Forecast Diario 2026.xlsx»' },
  // El 3.1 de la jefa: al subirlo, los días que la app armó con SAP quedan con los números de ella (también el TMS
  // cuando ella lo pegó redondeado, que pasa algunos días sin patrón: el 11, el 16 y el 18/12/2026).
  { clave: 'inventario_jefa', nombre: 'el 3.1 (Inventario Regional Norte)', formato: 'zexi', claves: ['3 1', '3/1', 'inventario regional norte', 'inventario de la jefa', 'excel de la jefa', 'archivo de la jefa', 'libro de la jefa'], patron: /^3 1 inventario\b/, ejemplo: '«3.1. Inventario Regional Norte H2 2026.xlsx»' },
];

const EXTENSION = /\.(xlsx|xlsm|xlsb|xls|csv)$/i;
/** El nombre sin extensión ni «(1)» de copia, como se compara. */
export const nombreBase = (nombre: string) => normalizar(nombre.replace(EXTENSION, '').replace(/\s*\(\d+\)\s*$/, ''));
const esCopia = (nombre: string) => /\(\d+\)\s*(\.\w+)?$/.test(nombre);

export interface Elegidos { tipo: TipoArchivo; archivos: ArchivoDescargas[]; diaDelMes: number | null; falta?: string }

/**
 * Los archivos de un tipo que se suben: los del día del mes pedido o, si no se pide, los del más reciente. De cada
 * nombre, el más nuevo (y entre iguales, el que no es copia «(1)»). En el ZEXI, el de los CD y el de las plantas.
 */
export function elegirArchivos(lista: readonly ArchivoDescargas[], tipo: TipoArchivo, diaDelMes: number | null): Elegidos {
  const suyos = lista.filter(a => EXTENSION.test(a.nombre)).map(a => ({ a, base: nombreBase(a.nombre), dia: null as number | null }))
    .filter(x => { const m = tipo.patron.exec(x.base); if (!m) return false; x.dia = m[1] ? Number(m[1]) : null; return true; })
    .sort((x, y) => y.a.modificado - x.a.modificado || Number(esCopia(x.a.nombre)) - Number(esCopia(y.a.nombre)));
  // Sin día en el nombre (VTTP, Forecast): el más nuevo. Con día: los de ese día (el pedido o el del más nuevo).
  const conDia = suyos.some(x => x.dia !== null);
  const dia = conDia ? diaDelMes ?? suyos.find(x => x.dia !== null)!.dia : null;
  const delDia = conDia ? suyos.filter(x => x.dia === dia) : suyos.slice(0, 1);
  // Uno por nombre (el más nuevo).
  const vistos = new Set<string>();
  const finales: ArchivoDescargas[] = [];
  for (const x of delDia) if (!vistos.has(x.base)) { vistos.add(x.base); finales.push(x.a); }
  // Primero el de los CD y después el de las plantas («ZEXI 18» antes de «ZEXI 18 Plantas»).
  finales.sort((a, b) => nombreBase(a.nombre).localeCompare(nombreBase(b.nombre), 'es'));
  const r: Elegidos = { tipo, archivos: finales, diaDelMes: dia };
  if (tipo.formato === 'sap' && finales.length) {
    const plantas = finales.some(a => /\bplantas?\b/.test(nombreBase(a.nombre))), cds = finales.some(a => !/\bplantas?\b/.test(nombreBase(a.nombre)));
    if (!plantas) r.falta = `ZEXI ${dia} Plantas`;
    else if (!cds) r.falta = `ZEXI ${dia}`;
  }
  return r;
}

/** Los tipos que se nombran en el texto (ya normalizado); «todo», «los de hoy»: los diarios. */
export function tiposNombrados(texto: string): TipoArchivo[] {
  const t = ` ${texto} `;
  const nombrados = TIPOS_ARCHIVO.filter(tipo => tipo.claves.some(c => t.includes(` ${c} `)));
  if (nombrados.length) return nombrados;
  if (/ (todo|todos|archivos|archivo del dia|los de hoy|lo de hoy|los del dia|los diarios|lo del dia) /.test(t)) return TIPOS_ARCHIVO.filter(x => x.diario);
  return [];
}

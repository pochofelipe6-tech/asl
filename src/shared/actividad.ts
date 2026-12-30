// Historial de lo que hace cada usuario en la app (panel de usuarios → botón del reloj). Lo arma el servidor
// (src/server/actividad.ts) con sus ingresos y los módulos que abre (tabla usuarios_actividad) y con lo que ya queda
// guardado en las demás tablas: cargas de datos, preventas, formularios, hojas editadas y montacargas.

export const TIPOS_EVENTO = ['ingreso', 'salida', 'modulo', 'carga', 'formulario', 'hoja', 'montacargas', 'cuenta', 'walle'] as const;
export type TipoEvento = (typeof TIPOS_EVENTO)[number];

export interface EventoActividad {
  tipo: TipoEvento;
  /** ISO. */
  momento: string;
  titulo: string;
  detalle?: string;
  /** Solo se sabe el día (p. ej. las preguntas a Walle se cuentan por día). */
  sinHora?: boolean;
}

export interface HistorialUsuario {
  eventos: EventoActividad[];
  dias: number;
  /** Desde cuándo se guardan los ingresos y los módulos abiertos (ISO); null si todavía no hay ninguno. */
  registroDesde: string | null;
  /** Se cortó la lista por ser muy larga. */
  recortado: boolean;
}

export const DIAS_HISTORIAL = [7, 30, 90] as const;
export const DIAS_HISTORIAL_DEFECTO = 30;
/** Más de esto en un periodo se recorta (lo más reciente primero). */
export const MAX_EVENTOS = 1500;

/** Grupos del filtro del historial. */
export const GRUPOS_EVENTO: { id: string; nombre: string; tipos: readonly TipoEvento[] }[] = [
  { id: 'todo', nombre: 'Todo', tipos: TIPOS_EVENTO },
  { id: 'ingresos', nombre: 'Ingresos y salidas', tipos: ['ingreso', 'salida'] },
  { id: 'modulos', nombre: 'Módulos', tipos: ['modulo'] },
  { id: 'cargas', nombre: 'Cargas de datos', tipos: ['carga'] },
  { id: 'otros', nombre: 'Formularios y cambios', tipos: ['formulario', 'hoja', 'montacargas', 'cuenta', 'walle'] },
];

/** Nombre de cada página protegida en el historial (las que no están aquí no se anotan). */
export const MODULO_DE_PAGINA: Record<string, string> = {
  '/modulos': 'Inicio',
  '/panel': 'Índice de frescura',
  '/preventas': 'Preventas',
  '/formularios': 'Control de inventarios',
  '/solicitudes': 'Solicitudes de material',
  '/activos': 'Inventario de activos',
  '/t1': 'Seguimiento T1',
  '/wip': 'Seguimiento WIP',
  '/ofe': 'OFE',
  '/bajas': 'Bajas',
  '/estibas': 'Control de estibas',
  '/estibas-certificadas': 'Estibas certificadas',
  '/bloqueados': 'Productos bloqueados',
  '/averias': 'Seguimiento averías',
  '/if': 'IF',
  '/forecast': 'Forecast',
  '/inventario': 'Inventario Regional Norte',
  '/carga-datos': 'Carga de datos',
  '/wall-e': 'Walle',
  '/usuarios': 'Usuarios',
};

/** Nombre de cada tipo de archivo guardado en Carga de datos (t1_cargas). */
export const NOMBRE_CARGA: Record<string, string> = {
  atct: 'ATCT (Seguimiento T1)', espera: 'Tiempos de espera (Seguimiento T1)', bajas: 'Bajas', base_datos: 'Base Datos',
  certificadas: 'Estibas certificadas (Forms)', estibas: 'Estibas', fms: 'FMS (OFE)', forecast: 'Forecast', frc_dia: 'FRC del día', frc_semanal: 'FRC Semanal',
  if_cd: 'IF por CD', inventario: 'Inventario (ZEXI)', plantas: 'Inventario de plantas', tms_cd: 'TMS CD',
  tms_plantas: 'TMS Plantas', transitos: 'Tránsitos', transitos_llave: 'Llave de tránsitos', transitos_tablas: 'Tablas de tránsitos',
  viajes: 'Viajes', vttp: 'VTTP', wip: 'WIP', zltic: 'ZLTIC',
};
export const nombreCarga = (tipo: string) => NOMBRE_CARGA[tipo] ?? tipo.replace(/_/g, ' ').toUpperCase();

/** Nombre de cada formulario (formularios_respuestas). */
export const NOMBRE_FORMULARIO: Record<string, string> = {
  'control-inventarios': 'Control de inventarios',
  'solicitudes-material': 'Solicitud de material',
  'estibas-certificadas': 'Envío de estibas certificadas',
  averias: 'Registro de averías',
};

/** Nombre de una hoja editada a mano (t1_hojas_manuales). */
export function nombreHoja(id: string): string {
  if (id === 'sku:pendientes') return 'SKU pendientes (Inventario)';
  if (id === 'transitos:libro') return 'libro de Tránsitos';
  if (id === 'bloqueados:motivos') return 'motivos de Productos bloqueados';
  if (id === 'certificadas:metas') return 'metas de Estibas certificadas';
  const hoja = /^transitos:hoja:(.+)$/.exec(id);
  if (hoja) return `hoja ${hoja[1]} de Tránsitos`;
  return id;
}

/** Ordena lo más reciente primero y recorta. */
export function ordenarEventos(eventos: EventoActividad[], max = MAX_EVENTOS): { eventos: EventoActividad[]; recortado: boolean } {
  const lista = eventos.filter(e => Number.isFinite(Date.parse(e.momento))).sort((a, b) => Date.parse(b.momento) - Date.parse(a.momento));
  return { eventos: lista.slice(0, max), recortado: lista.length > max };
}

// Historial de un usuario (panel de usuarios → botón del reloj): sus ingresos, los módulos que abrió, las cargas de
// datos, los formularios y los demás cambios, del más reciente al más antiguo y agrupados por día. Lo arma el servidor
// (src/server/actividad.ts); aquí solo se pinta, con textContent.
import { ponerAvatar } from './avatar';
import {
  DIAS_HISTORIAL, DIAS_HISTORIAL_DEFECTO, GRUPOS_EVENTO,
  type EventoActividad, type HistorialUsuario, type TipoEvento,
} from '../shared/actividad';
import { NOMBRE_ROL, type UsuarioPanel } from '../shared/usuarios';

const ICONO: Record<TipoEvento, string> = {
  ingreso: '<path d="M10 17l5-5-5-5"/><path d="M15 12H3"/><path d="M14 3h5a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-5"/>',
  salida: '<path d="M15 17l5-5-5-5"/><path d="M20 12H8"/><path d="M10 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5"/>',
  modulo: '<rect x="3.5" y="3.5" width="7" height="7" rx="1.5"/><rect x="13.5" y="3.5" width="7" height="7" rx="1.5"/><rect x="3.5" y="13.5" width="7" height="7" rx="1.5"/><rect x="13.5" y="13.5" width="7" height="7" rx="1.5"/>',
  carga: '<path d="M12 16V4"/><path d="M7 9l5-5 5 5"/><path d="M4 16v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/>',
  formulario: '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V3h6v1M9 10h6M9 14h6M9 18h3"/>',
  hoja: '<rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 9.5h17M9.5 9.5V20"/>',
  montacargas: '<path d="M3 17V7h9v10M12 11h4l3 3v3h-7"/><circle cx="7" cy="18" r="2"/><circle cx="16" cy="18" r="2"/>',
  cuenta: '<circle cx="10" cy="8" r="4"/><path d="M3 20c.5-4 3.4-6 7-6 1.5 0 2.8.3 3.9 1"/><path d="m15.5 18 2 2 4-4"/>',
  walle: '<path d="M4 5h16v11H9l-5 4z"/><path d="M8.5 10.5h.01M12 10.5h.01M15.5 10.5h.01"/>',
};
const ICONO_CERRAR = '<path d="M6.5 6.5l11 11M17.5 6.5l-11 11"/>';

const ZONA = 'America/Bogota';
const formatoClave = new Intl.DateTimeFormat('en-CA', { timeZone: ZONA, year: 'numeric', month: '2-digit', day: '2-digit' });
const formatoDia = new Intl.DateTimeFormat('es-CO', { timeZone: ZONA, weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
const formatoHora = new Intl.DateTimeFormat('es-CO', { timeZone: ZONA, hour: 'numeric', minute: '2-digit' });
const formatoFecha = new Intl.DateTimeFormat('es-CO', { timeZone: ZONA, day: '2-digit', month: '2-digit', year: 'numeric' });
const diaDe = (iso: string) => formatoClave.format(new Date(iso));
const plural = (n: number, uno: string, varios: string) => `${n.toLocaleString('es-CO')} ${n === 1 ? uno : varios}`;

function crear<K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] {
  const el = document.createElement(etiqueta);
  if (clase) el.className = clase;
  if (texto !== undefined) el.textContent = texto;
  return el;
}
function icono(trazos: string, clase = 'us-ico'): SVGSVGElement {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('class', clase);
  svg.setAttribute('aria-hidden', 'true');
  svg.innerHTML = trazos;
  return svg;
}
/** «Hoy», «Ayer» o «lunes, 21 de diciembre de 2026». */
function tituloDia(clave: string, ejemplo: string): string {
  const hoy = formatoClave.format(new Date());
  const ayer = formatoClave.format(new Date(Date.now() - 86_400_000));
  const largo = formatoDia.format(new Date(ejemplo));
  if (clave === hoy) return `Hoy · ${largo}`;
  if (clave === ayer) return `Ayer · ${largo}`;
  return largo.charAt(0).toUpperCase() + largo.slice(1);
}

let ventana: HTMLDialogElement | null = null;
/** Cada vez que se abre o se cambia el periodo: así una respuesta vieja no pisa la nueva. */
let turno = 0;

/** Abre el historial de "u". */
export function abrirHistorial(u: UsuarioPanel): void {
  ventana?.remove();
  const yo = ++turno;
  const v = crear('dialog', 'us-historial');
  v.setAttribute('aria-labelledby', 'usHistTitulo');
  ventana = v;

  // Encabezado: la persona y el botón de cerrar.
  const cabeza = crear('header', 'us-h-cabeza');
  const avatar = crear('span', 'us-avatar');
  ponerAvatar(avatar, u.id, u.foto);
  const titulos = crear('div', 'us-h-titulos');
  const h3 = crear('h3', undefined, `Historial de ${u.nombre}`);
  h3.id = 'usHistTitulo';
  titulos.append(h3, crear('p', undefined, `${u.usuario ?? 'Sin usuario'} · ${NOMBRE_ROL[u.rol]}`));
  const cerrar = crear('button', 'us-icono us-i-gris us-h-cerrar');
  cerrar.type = 'button';
  cerrar.setAttribute('aria-label', 'Cerrar el historial');
  cerrar.append(icono(ICONO_CERRAR));
  cerrar.addEventListener('click', () => v.close());
  cabeza.append(avatar, titulos, cerrar);

  // Periodo y filtro.
  const controles = crear('div', 'us-h-controles');
  const periodos = crear('div', 'us-h-periodo');
  periodos.setAttribute('role', 'group');
  periodos.setAttribute('aria-label', 'Periodo');
  const filtros = crear('div', 'us-h-filtros');
  filtros.setAttribute('role', 'group');
  filtros.setAttribute('aria-label', 'Qué mostrar');
  controles.append(periodos, filtros);

  const resumen = crear('div', 'us-h-resumen');
  const lista = crear('div', 'us-h-lista');
  lista.setAttribute('aria-live', 'polite');
  const nota = crear('p', 'us-h-nota');
  const cuerpo = crear('div', 'us-h-cuerpo');
  cuerpo.append(resumen, lista, nota);
  v.append(cabeza, controles, cuerpo);
  document.body.append(v);

  let dias: number = DIAS_HISTORIAL_DEFECTO;
  let grupo = 'todo';
  let datos: HistorialUsuario | null = null;

  const pintarPeriodos = () => {
    periodos.replaceChildren(...DIAS_HISTORIAL.map(d => {
      const b = crear('button', 'us-h-opcion', `${d} días`);
      b.type = 'button';
      b.setAttribute('aria-pressed', String(d === dias));
      b.addEventListener('click', () => { if (d !== dias) { dias = d; void cargar(); } });
      return b;
    }));
  };
  const pintar = () => {
    const eventos = datos?.eventos ?? [];
    // Filtros con su conteo.
    filtros.replaceChildren(...GRUPOS_EVENTO.map(g => {
      const n = eventos.filter(e => g.tipos.includes(e.tipo)).length;
      const b = crear('button', 'us-h-filtro');
      b.type = 'button';
      b.setAttribute('aria-pressed', String(g.id === grupo));
      b.append(g.nombre, crear('span', 'us-h-num', n.toLocaleString('es-CO')));
      b.addEventListener('click', () => { grupo = g.id; pintar(); });
      return b;
    }));
    // Cifras del periodo.
    const contar = (t: TipoEvento) => eventos.filter(e => e.tipo === t).length;
    const modulos = new Map<string, number>();
    for (const e of eventos) if (e.tipo === 'modulo') modulos.set(e.titulo, (modulos.get(e.titulo) ?? 0) + 1);
    const masAbierto = [...modulos].sort((a, b) => b[1] - a[1])[0];
    const ultimo = eventos.find(e => !e.sinHora);
    const tarjeta = (clase: string, cifra: string, texto: string, extra?: string) => {
      const t = crear('div', `us-h-tarjeta ${clase}`);
      t.append(crear('b', undefined, cifra), crear('span', undefined, texto));
      if (extra) t.append(crear('small', undefined, extra));
      return t;
    };
    resumen.replaceChildren(
      tarjeta('us-h-t-ingreso', contar('ingreso').toLocaleString('es-CO'), contar('ingreso') === 1 ? 'Ingreso' : 'Ingresos'),
      tarjeta('us-h-t-modulo', contar('modulo').toLocaleString('es-CO'), 'Módulos abiertos', masAbierto ? `El que más: ${masAbierto[0].replace(/^Abrió /, '')} (${masAbierto[1]})` : undefined),
      tarjeta('us-h-t-carga', contar('carga').toLocaleString('es-CO'), contar('carga') === 1 ? 'Carga de datos' : 'Cargas de datos'),
      tarjeta('us-h-t-ultimo', ultimo ? formatoHora.format(new Date(ultimo.momento)).replace(/\s/g, '\u00a0') : '—', 'Último movimiento',
        ultimo ? formatoFecha.format(new Date(ultimo.momento)) : undefined),
    );
    // La lista, por día.
    const tipos = GRUPOS_EVENTO.find(g => g.id === grupo)?.tipos ?? [];
    const visibles = eventos.filter(e => tipos.includes(e.tipo));
    if (!visibles.length) {
      lista.replaceChildren(crear('p', 'us-h-vacio', eventos.length ? 'No hay movimientos de este tipo en el periodo.' : `No hay movimientos en los últimos ${dias} días.`));
    } else {
      const porDia = new Map<string, EventoActividad[]>();
      for (const e of visibles) {
        const clave = diaDe(e.momento);
        (porDia.get(clave) ?? porDia.set(clave, []).get(clave)!).push(e);
      }
      lista.replaceChildren(...[...porDia].map(([clave, del]) => {
        const seccion = crear('section', 'us-h-dia');
        const cab = crear('h4');
        cab.append(tituloDia(clave, del[0].momento), crear('span', undefined, plural(del.length, 'movimiento', 'movimientos')));
        const ul = crear('ul');
        for (const e of del) {
          const li = crear('li', `us-h-evento us-h-${e.tipo}`);
          const hora = crear('time', 'us-h-hora', e.sinHora ? 'En el día' : formatoHora.format(new Date(e.momento)).replace(/\s/g, '\u00a0'));
          hora.dateTime = e.momento;
          const marca = crear('span', 'us-h-marca');
          marca.append(icono(ICONO[e.tipo]));
          const texto = crear('span', 'us-h-texto');
          texto.append(crear('b', undefined, e.titulo));
          if (e.detalle) texto.append(crear('small', undefined, e.detalle));
          li.append(hora, marca, texto);
          ul.append(li);
        }
        seccion.append(cab, ul);
        return seccion;
      }));
    }
    if (datos?.recortado) lista.append(crear('p', 'us-h-vacio', 'Hay más movimientos: se muestran los más recientes. Elige un periodo más corto para verlos todos.'));
    nota.textContent = datos?.registroDesde
      ? `Los ingresos y los módulos abiertos se guardan desde el ${formatoFecha.format(new Date(datos.registroDesde))} (se conservan 90 días). Las cargas de datos y los formularios salen desde antes.`
      : 'Los ingresos y los módulos abiertos se empiezan a guardar desde hoy (se conservan 90 días). Las cargas de datos y los formularios salen desde antes.';
  };
  async function cargar() {
    const pedido = ++turno;
    pintarPeriodos();
    v.setAttribute('aria-busy', 'true');
    lista.replaceChildren(crear('p', 'us-h-vacio us-h-cargando', 'Cargando el historial…'));
    try {
      const r = await fetch(`/api/usuarios/${encodeURIComponent(u.id)}/actividad?dias=${dias}`, { cache: 'no-store' });
      const cuerpoR = await r.json().catch(() => ({})) as HistorialUsuario & { error?: string };
      if (pedido !== turno || !v.isConnected) return;
      if (!r.ok) throw new Error(cuerpoR.error || 'No se pudo consultar el historial.');
      datos = cuerpoR;
      pintar();
    } catch (error) {
      if (pedido !== turno || !v.isConnected) return;
      datos = null;
      resumen.replaceChildren();
      filtros.replaceChildren();
      lista.replaceChildren(crear('p', 'us-h-vacio us-h-error', error instanceof Error && error.message !== 'Failed to fetch' ? error.message : 'No se pudo consultar el historial. Revisa la conexión e intenta de nuevo.'));
      nota.textContent = '';
    } finally {
      if (pedido === turno) v.removeAttribute('aria-busy');
    }
  }

  v.addEventListener('click', ev => {
    if (ev.target !== v) return;
    const r = v.getBoundingClientRect();
    if (ev.clientX < r.left || ev.clientX > r.right || ev.clientY < r.top || ev.clientY > r.bottom) v.close();
  });
  v.addEventListener('close', () => { if (ventana === v) ventana = null; v.remove(); });
  v.showModal();
  cerrar.focus();
  if (yo === turno) void cargar();
}

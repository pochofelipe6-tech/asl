// Una hoja del libro de la jefa con el diseño de tablas de la app: arriba sus segmentaciones (cuadros de filtro) como
// botones, y cada tabla de la hoja (tablas dinámicas con sus columnas pegadas, DATA, VTTP y los grupos de celdas que ella
// llena) en su tarjeta, con la misma información, el mismo orden de filas y columnas y el formato de número de su Excel.
// Se elige una celda con clic o flechas; con doble clic, F2 o escribiendo se edita (si no la calcula la app); Supr la
// borra y Ctrl+V pega lo copiado de Excel desde esa celda. Bajo los grupos de celdas hay una fila vacía para agregar.
import { rangoDeRef } from '../shared/libro-excel';
import type { EstiloLibro, FiltroLibro, FormatoCondicional, ValorLibro } from '../shared/libro-excel';
import type { HojaCompuesta } from '../shared/libro-componer';
import { bloquesDeHoja } from '../shared/libro-bloques';
import type { Bloque } from '../shared/libro-bloques';
import { compararRotulos } from '../shared/libro-tablas';
import { formatoExcel } from '../shared/formato-excel';
import { MESES } from '../shared/t1';

export interface Celda { f: number; c: number }
/**
 * Celdas sueltas del «4. Tránsitos» que el usuario pidió no ver: por hoja, todas («*», solo quedan las tablas dinámicas)
 * o el grupo que empieza en esa celda (la fecha de A1 con su diferencia).
 */
const CELDAS_OCULTAS: Record<string, readonly string[]> = { 'San Andrés': ['*'], 'TD Tránsitos SKU': ['A1'], 'Validación ETA': ['A1'], 'Arribos': ['A1'] };

export interface VistaLibro {
  compuesta: HojaCompuesta;
  filtros: readonly FiltroLibro[];
  /** Lo que se ve elegido en cada segmentación y si el elemento tiene datos. */
  elegido: (f: FiltroLibro, nombre: string) => boolean;
  conDatos: (f: FiltroLibro, nombre: string) => boolean;
  /** Elegir en una segmentación (null: borrar el filtro). */
  alElegir: (f: FiltroLibro, nombres: string[] | null) => void;
  /** null si la celda se puede editar; si no, por qué no. */
  bloqueo: (c: Celda) => string | null;
  alEditar: (cambios: { f: number; c: number; texto: string }[]) => void;
  /** Pegar algo que la hoja trata aparte (p. ej. filas enteras de DATA); true si ya lo hizo. */
  alPegar?: (desde: Celda, texto: string) => boolean;
  seleccion: Celda | null;
  alSeleccionar: (c: Celda) => void;
  /** Texto para la barra de estado (qué es la celda elegida). */
  estado: HTMLElement;
}

const POR_TANDA = 200;
const letra = (c: number) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
export const nombreCelda = (x: Celda) => `${letra(x.c)}${x.f + 1}`;
const color = (x: string) => (x.startsWith('#') ? x : `#${x}`);
const vacio = (v: ValorLibro | undefined) => v === null || v === undefined || v === '';
const BLANCO = /^#?(ff)?ffffff$/i;
const cifra = (n: number) => n.toLocaleString('es-CO');
const plural = (n: number, uno: string, varios: string) => `${cifra(n)} ${n === 1 ? uno : varios}`;

/** ¿Cumple la regla del formato condicional? (las celdas vacías no se pintan). */
function cumple(r: FormatoCondicional, v: ValorLibro, valorDe: (f: number, c: number) => ValorLibro): boolean {
  if (vacio(v)) return false;
  const leer = (s: string | undefined): ValorLibro => {
    const t = (s ?? '').trim();
    if (/^".*"$/.test(t)) return t.slice(1, -1);
    if (/^-?\d+(\.\d+)?$/.test(t)) return Number(t);
    if (/^\$?[A-Z]{1,3}\$?\d+$/.test(t)) { const g = rangoDeRef(t); return valorDe(g.f1, g.c1); }
    return t;
  };
  const a = leer(r.formulas[0]), b = leer(r.formulas[1]);
  const cmp = (x: ValorLibro, y: ValorLibro) => (typeof x === 'number' && typeof y === 'number' ? x - y : String(x ?? '').toLowerCase().localeCompare(String(y ?? '').toLowerCase()));
  switch (r.operador) {
    case 'equal': return cmp(v, a) === 0;
    case 'notEqual': return cmp(v, a) !== 0;
    case 'greaterThan': return cmp(v, a) > 0;
    case 'lessThan': return cmp(v, a) < 0;
    case 'greaterThanOrEqual': return cmp(v, a) >= 0;
    case 'lessThanOrEqual': return cmp(v, a) <= 0;
    case 'between': return cmp(v, a) >= 0 && cmp(v, b) <= 0;
    case 'notBetween': return cmp(v, a) < 0 || cmp(v, b) > 0;
    default: return false;
  }
}

/** Orden de los elementos de una segmentación: los meses primero (en orden de calendario), como Excel. */
function ordenSegmentacion(a: string, b: string): number {
  const ma = (MESES as readonly string[]).indexOf(a.toLowerCase()), mb = (MESES as readonly string[]).indexOf(b.toLowerCase());
  if (ma >= 0 || mb >= 0) return ma < 0 ? 1 : mb < 0 ? -1 : ma - mb;
  return compararRotulos(a, b);
}

/** El texto de un elemento de segmentación (las fechas, como fecha). */
function textoElemento(campo: string, nombre: string): string {
  const n = Number(nombre);
  if (/fecha/i.test(campo) && nombre !== '' && Number.isFinite(n) && n > 20000 && n < 80000) return formatoExcel(n, 'dd/mm/yyyy');
  return nombre;
}

/** «Hectolitros por Destino, Origen y Fecha Fact»: lo que suma la tabla dinámica y por qué campos. */
function tituloTabla(b: Bloque): string {
  const t = b.tabla!;
  const valores = t.valores.map(v => v.nombre.trim()).filter(Boolean);
  const campos = t.camposFila.map(c => t.titulos[c] ?? c);
  const por = campos.length > 3 ? `${campos.slice(0, 3).join(', ')} y ${campos.length - 3} más`
    : campos.length > 1 ? `${campos.slice(0, -1).join(', ')} y ${campos[campos.length - 1]}` : campos[0] ?? '';
  return [valores.join(' y ') || 'Tabla dinámica', por].filter(Boolean).join(' por ');
}

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, clase?: string, texto?: string) => {
  const x = document.createElement(tag);
  if (clase) x.className = clase;
  if (texto !== undefined) x.textContent = texto;
  return x;
};

const FLECHA = { arriba: 'm7 14 5-5 5 5', abajo: 'm7 10 5 5 5-5', izquierda: 'm14 7-5 5 5 5', derecha: 'm10 7 5 5-5 5' } as const;
/**
 * La ventana de una tabla sin barras de desplazamiento: flechas a la derecha (arriba / abajo) y debajo (izquierda /
 * derecha) que mueven casi una pantalla de la tabla. Solo salen si hay más filas o columnas que ver.
 */
function conFlechas(ventana: HTMLElement, tabla: HTMLTableElement): HTMLElement {
  const marco = el('div', 'lb-marco');
  const boton = (lado: keyof typeof FLECHA, texto: string) => {
    const b = el('button', `lb-mover lb-mover-${lado}`);
    b.type = 'button';
    b.title = texto;
    b.setAttribute('aria-label', texto);
    b.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${FLECHA[lado]}"/></svg>`;
    return b;
  };
  const arriba = boton('arriba', 'Ver las filas de arriba'), abajo = boton('abajo', 'Ver más filas abajo');
  const izquierda = boton('izquierda', 'Ver las columnas de la izquierda'), derecha = boton('derecha', 'Ver más columnas a la derecha');
  const vertical = el('div', 'lb-flechas lb-flechas-v'), horizontal = el('div', 'lb-flechas lb-flechas-h');
  vertical.append(arriba, abajo);
  horizontal.append(izquierda, derecha);
  marco.append(ventana, vertical, horizontal);
  // Una pantalla menos el encabezado y el total (que quedan fijos), para no saltarse filas.
  const fijo = () => (tabla.tHead?.offsetHeight ?? 0) + (tabla.tFoot?.offsetHeight ?? 0);
  const mover = (dx: number, dy: number) => ventana.scrollBy({
    left: dx * Math.max(80, ventana.clientWidth * 0.8), top: dy * Math.max(48, (ventana.clientHeight - fijo()) * 0.85), behavior: 'smooth',
  });
  arriba.addEventListener('click', () => mover(0, -1));
  abajo.addEventListener('click', () => mover(0, 1));
  izquierda.addEventListener('click', () => mover(-1, 0));
  derecha.addEventListener('click', () => mover(1, 0));
  const actualizar = () => {
    const maxY = ventana.scrollHeight - ventana.clientHeight, maxX = ventana.scrollWidth - ventana.clientWidth;
    vertical.hidden = maxY <= 1;
    horizontal.hidden = maxX <= 1;
    arriba.disabled = ventana.scrollTop <= 1;
    abajo.disabled = ventana.scrollTop >= maxY - 1;
    izquierda.disabled = ventana.scrollLeft <= 1;
    derecha.disabled = ventana.scrollLeft >= maxX - 1;
  };
  ventana.addEventListener('scroll', actualizar, { passive: true });
  // Al cambiar de tamaño (o al dibujar más filas); se suelta cuando la tabla sale de la página.
  const obs = new ResizeObserver(() => { if (!marco.isConnected) { obs.disconnect(); return; } actualizar(); });
  obs.observe(ventana);
  obs.observe(tabla);
  return marco;
}

interface Pintado {
  b: Bloque;
  clave: string;
  ventana: HTMLElement;
  cuerpo: HTMLTableSectionElement;
  /** Filas del cuerpo (las que se dibujan por tandas) y cuántas van dibujadas. */
  cuerpoFilas: Bloque['filas'];
  hechas: number;
  /** Todas las filas en el orden en que se ven (títulos, cuerpo, la vacía para agregar y el total), para las flechas. */
  orden: number[];
  filasSet: Set<number>;
  colsSet: Set<number>;
  nueva: number | null;
  conNueva: boolean;
  tanda: () => void;
}

export function pintarLibro(destino: HTMLElement, v: VistaLibro) {
  const { hoja: h, estilos } = v.compuesta;
  const filas = new Map(h.filas.map(f => [f[0], f]));
  const valorDe = (f: number, c: number) => filas.get(f)?.[1][c] ?? null;
  const estiloDe = (f: number, c: number): EstiloLibro => estilos[filas.get(f)?.[2][c] ?? 0] ?? {};
  const textoDe = (f: number, c: number) => { const x = valorDe(f, c); return vacio(x) ? '' : formatoExcel(x, estiloDe(f, c).formato ?? 'General'); };

  // Lo que había antes (scroll de cada tabla y foco) para dejarlo igual al volver a pintar.
  const antes = new Map<string, { x: number; y: number }>();
  for (const w of destino.querySelectorAll<HTMLElement>('.lb-ventana')) antes.set(w.dataset.clave ?? '', { x: w.scrollLeft, y: w.scrollTop });
  const teniaFoco = destino.contains(document.activeElement);
  const abiertoAntes = destino.querySelector<HTMLElement>('.lb-filtros .t1-multi-panel:not([hidden])');
  const activo = document.activeElement as HTMLInputElement | null;
  const filtroAbierto = abiertoAntes ? {
    seg: abiertoAntes.dataset.seg ?? '', scroll: abiertoAntes.scrollTop, busca: abiertoAntes.querySelector<HTMLInputElement>('.t1-multi-buscar')?.value ?? '',
    foco: activo && abiertoAntes.contains(activo) && activo.tagName === 'INPUT' ? (activo.type === 'checkbox' ? activo.value : '') : null,
  } : null;

  const condicionalDe = (f: number, c: number, val: ValorLibro): EstiloLibro | null => {
    for (const r of h.condicionales) {
      if (!r.rangos.some(g => f >= g.f1 && f <= g.f2 && c >= g.c1 && c <= g.c2)) continue;
      if (cumple(r, val, valorDe)) return r.estilo;
    }
    return null;
  };

  let sel: Celda | null = v.seleccion;
  const raiz = el('div', 'lb-libro');
  raiz.tabIndex = 0;
  raiz.setAttribute('role', 'region');
  raiz.setAttribute('aria-label', `Hoja ${h.nombre}`);

  // ---------- Segmentaciones: arriba, como los filtros de la app (listas desplegables con casillas) ----------
  const segs = [...h.segmentaciones].sort((a, b) => a.y - b.y || a.x - b.x);
  let restaurarFiltro: (() => void) | null = null;
  if (segs.length) {
    const caja = el('section', 't1-filtros lb-filtros');
    caja.setAttribute('aria-label', `Filtros de ${h.nombre}`);
    const titulo = el('h4', 't1-filtros-titulo');
    titulo.innerHTML = '<span class="t1-filtros-titulo-ico"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3.5 5h17l-6.5 7.6V19l-4 2v-8.4z"/></svg></span>';
    titulo.append('Filtros');
    const fila = el('div', 't1-filtros-fila');
    const menus: { campo: HTMLElement; boton: HTMLButtonElement; panel: HTMLElement }[] = [];
    const abrir = (m: (typeof menus)[number], si: boolean) => { m.panel.hidden = !si; m.boton.setAttribute('aria-expanded', String(si)); };
    segs.forEach((sg, k) => {
      const f = v.filtros.find(x => x.nombre === sg.filtro);
      if (!f) return;
      const nombre = sg.titulo.trim();
      const campo = el('div', 't1-campo t1-multi lb-multi');
      const etiqueta = el('span', 't1-etiqueta', nombre);
      etiqueta.id = `lbSeg${k}Et`;
      const boton = el('button', 't1-multi-boton');
      boton.type = 'button';
      boton.setAttribute('aria-expanded', 'false');
      const valor = el('span', 't1-multi-valor');
      valor.id = `lbSeg${k}Valor`;
      boton.setAttribute('aria-labelledby', `${etiqueta.id} ${valor.id}`);
      boton.append(valor);
      boton.insertAdjacentHTML('beforeend', '<svg class="t1-ico" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>');
      const panel = el('div', 't1-multi-panel');
      panel.hidden = true;
      panel.dataset.seg = sg.nombre;
      panel.setAttribute('role', 'group');
      panel.setAttribute('aria-labelledby', etiqueta.id);
      const nombres = f.elementos.map(e => e.nombre);
      const con = nombres.filter(n => v.conDatos(f, n)).sort(ordenSegmentacion), sin = nombres.filter(n => !v.conDatos(f, n)).sort(ordenSegmentacion);
      const elegidos = new Set(nombres.filter(n => v.elegido(f, n)));
      const todos = elegidos.size === nombres.length || !elegidos.size;
      const buscador = el('input', 't1-multi-buscar');
      buscador.type = 'search'; buscador.placeholder = 'Buscar…'; buscador.setAttribute('aria-label', `Buscar en ${nombre}`);
      buscador.hidden = nombres.length <= 12;
      const todosBoton = el('button', 't1-multi-todos', `Todos (quitar el filtro de ${nombre})`);
      todosBoton.type = 'button';
      todosBoton.addEventListener('click', () => { if (!todos) v.alElegir(f, null); });
      const lista = el('div', 't1-multi-lista');
      lista.classList.toggle('t1-multi-lista-2', nombres.length > 8);
      for (const n of [...con, ...sin]) {
        const et = el('label', `t1-casilla${sin.includes(n) ? ' lb-sin' : ''}`);
        const c = el('input');
        c.type = 'checkbox'; c.value = n; c.checked = !todos && elegidos.has(n);
        const t = el('span', undefined, textoElemento(f.campo, n));
        if (sin.includes(n)) t.append(el('small', undefined, 'sin datos'));
        et.append(c, t);
        lista.append(et);
      }
      const filtrar = () => { const q = buscador.value.trim().toLowerCase(); for (const et of lista.children) (et as HTMLElement).hidden = !!q && !(et.textContent ?? '').toLowerCase().includes(q); };
      buscador.addEventListener('input', filtrar);
      // Marcar varios: cada casilla suma o quita (sin ninguna marcada, todos).
      lista.addEventListener('change', e => {
        const casilla = e.target as HTMLInputElement;
        const nuevos = (todos ? [] : [...elegidos]).filter(x => x !== casilla.value);
        if (casilla.checked) nuevos.push(casilla.value);
        v.alElegir(f, nuevos.length ? nuevos : null);
      });
      valor.textContent = todos ? 'Todos' : elegidos.size === 1 ? textoElemento(f.campo, [...elegidos][0]) : `${elegidos.size} elegidos`;
      boton.classList.toggle('t1-con-valor', !todos);
      panel.append(buscador, todosBoton, lista);
      campo.append(etiqueta, boton, panel);
      const m = { campo, boton, panel };
      menus.push(m);
      boton.addEventListener('click', () => {
        const si = panel.hidden === true;
        for (const o of menus) abrir(o, false);
        abrir(m, si);
        if (si) panel.querySelector<HTMLElement>('input:not([hidden]), button')?.focus();
      });
      panel.addEventListener('keydown', e => { if (e.key === 'Escape') { abrir(m, false); boton.focus(); } });
      fila.append(campo);
      // Si estaba abierta antes de volver a pintar (al marcar una casilla), sigue abierta donde iba.
      if (filtroAbierto?.seg === sg.nombre) {
        const a = filtroAbierto;
        restaurarFiltro = () => {
          abrir(m, true);
          buscador.value = a.busca; filtrar();
          panel.scrollTop = a.scroll;
          const foco = a.foco === null ? null : a.foco === '' ? buscador : [...lista.querySelectorAll('input')].find(i => i.value === a.foco);
          (foco ?? todosBoton).focus({ preventScroll: true });
        };
      }
    });
    const fuera = (e: PointerEvent) => {
      if (!caja.isConnected) { document.removeEventListener('pointerdown', fuera); return; }
      for (const m of menus) if (!m.panel.hidden && !m.campo.contains(e.target as Node)) abrir(m, false);
    };
    document.addEventListener('pointerdown', fuera);
    caja.append(titulo, fila);
    raiz.append(caja);
  }

  // ---------- Las tablas de la hoja ----------
  const ocultas = CELDAS_OCULTAS[v.compuesta.hoja.nombre] ?? [];
  const bloques = bloquesDeHoja(v.compuesta).filter(b => b.tipo !== 'celdas' || !ocultas.some(x => x === '*' || x === nombreCelda({ f: b.f1, c: b.c1 })));
  const ocupada = (f: number, c: number) => bloques.some(b => f >= b.f1 && f <= b.f2 && c >= b.c1 && c <= b.c2);
  const pintados: Pintado[] = [];
  const contenedor = el('div', 'lb-bloques');
  let nCeldas = 0;

  const pintarCelda = (b: Bloque, f: number, c: number, cabeza: boolean): HTMLTableCellElement => {
    const x = el(cabeza ? 'th' : 'td');
    x.dataset.f = String(f); x.dataset.c = String(c);
    const val = valorDe(f, c);
    if (vacio(val)) return x;
    const e = estiloDe(f, c);
    const texto = formatoExcel(val, e.formato ?? 'General');
    x.textContent = texto;
    if (texto.length > 28) x.title = texto;
    if (cabeza) return x;
    x.className = typeof val === 'number' ? 'xl-derecha' : String(val).startsWith('#') ? 'lb-err' : 'xl-izquierda';
    // Fuera de las tablas dinámicas se dejan los colores con que ella resalta celdas (como en las demás tablas de la app).
    if (b.tipo !== 'tabla') {
      if (e.fondo && !BLANCO.test(e.fondo)) { x.style.background = color(e.fondo); x.classList.add('xl-con-fondo'); if (e.texto) x.style.color = color(e.texto); }
      if (e.negrita) x.style.fontWeight = '700';
    }
    const cond = h.condicionales.length ? condicionalDe(f, c, val) : null;
    if (cond) {
      if (cond.fondo) { x.style.background = color(cond.fondo); x.classList.add('xl-con-fondo'); }
      if (cond.texto) x.style.color = color(cond.texto);
      if (cond.negrita) x.style.fontWeight = '700';
    }
    return x;
  };

  for (const b of bloques) {
    const clave = `${b.tipo}:${b.f1}:${b.c1}`;
    if (b.tipo === 'celdas' && b.filas.length === 1 && b.columnas.every(c => vacio(valorDe(b.f1, c)) || typeof valorDe(b.f1, c) === 'string')) {
      const nota = el('div', 'lb-nota');
      for (const c of b.columnas) {
        if (vacio(valorDe(b.f1, c))) continue;
        const x = el('span', undefined, textoDe(b.f1, c));
        x.dataset.f = String(b.f1); x.dataset.c = String(c);
        nota.append(x);
      }
      contenedor.append(nota);
      pintados.push({ b, clave, ventana: nota, cuerpo: el('tbody'), cuerpoFilas: [], hechas: 0, orden: [b.f1], filasSet: new Set([b.f1]), colsSet: new Set(b.columnas), nueva: null, conNueva: true, tanda: () => undefined });
      continue;
    }
    const seccion = el('section', `cd-bloque lb-bloque${b.tipo === 'data' || b.columnas.length > 12 ? ' lb-bloque-ancho' : ''}`);
    seccion.dataset.tipo = b.tipo;
    const cuerpoFilas = b.filas.filter(x => x.tipo === 'cuerpo' || x.tipo === 'subtotal');
    const titulo = b.tipo === 'tabla' ? tituloTabla(b) : b.tipo === 'data' ? 'DATA' : b.tipo === 'vttp' ? 'VTTP de SAP' : ++nCeldas > 1 ? `${h.nombre} (${nCeldas})` : h.nombre;
    const rango = `${nombreCelda({ f: b.f1, c: b.c1 })}:${nombreCelda({ f: b.f2, c: b.c2 })}`;
    const detalle = b.tipo === 'tabla'
      ? `${plural(cuerpoFilas.length, 'fila', 'filas')} · ${b.tabla?.recalcular ?? b.tabla?.origen === 'DATA' ? 'la calcula la app con la DATA del día' : 'como está en su archivo'}`
      : b.tipo === 'vttp' ? `${plural(cuerpoFilas.length, 'entrega', 'entregas')} con su transporte`
        : b.tipo === 'data' ? `${plural(cuerpoFilas.length, 'fila', 'filas')}: arriba los viajes mantenidos a mano y luego el Tran del día. En amarillo, los de meses anteriores`
        : `${plural(cuerpoFilas.length, 'fila', 'filas')} · celdas ${rango}`;
    const cabeza = el('div', 'cd-bloque-cabeza');
    cabeza.append(el('h4', undefined, titulo), el('p', undefined, detalle));
    if (b.tabla) cabeza.title = `${b.tabla.nombre} · ${rango}`;
    seccion.setAttribute('aria-label', titulo);
    seccion.append(cabeza);

    const paginas = b.filas.filter(x => x.tipo === 'pagina');
    if (paginas.length) {
      const caja = el('div', 'lb-paginas');
      for (const p of paginas) {
        const chip = el('span', 'lb-pagina');
        chip.append(el('b', undefined, textoDe(p.f, b.c1)), ` ${textoDe(p.f, b.c1 + 1) || '(Todas)'}`);
        caja.append(chip);
      }
      seccion.append(caja);
    }

    const ventana = el('div', 'xl-ventana lb-ventana');
    ventana.dataset.clave = clave;
    const tabla = el('table', 'xl-tabla lb-tabla');
    const thead = el('thead'), tbody = el('tbody'), tfoot = el('tfoot');
    for (const x of b.filas) {
      if (x.tipo !== 'titulo' && x.tipo !== 'encabezado') continue;
      const tr = el('tr', x.tipo === 'titulo' ? 'xl-titulo' : 'xl-encabezado');
      for (const c of b.columnas) tr.append(pintarCelda(b, x.f, c, true));
      thead.append(tr);
    }
    for (const x of b.filas) {
      if (x.tipo !== 'total') continue;
      const tr = el('tr');
      for (const c of b.columnas) tr.append(pintarCelda(b, x.f, c, false));
      tfoot.append(tr);
    }
    // Bajo los grupos de celdas, una fila vacía para agregar datos (si no choca con otra tabla y se puede editar).
    const sig = b.f2 + 1;
    const nueva = b.tipo === 'celdas' && b.filas.some(x => x.tipo === 'encabezado') && !b.columnas.some(c => ocupada(sig, c)) && !v.bloqueo({ f: sig, c: b.c1 }) ? sig : null;
    const p: Pintado = {
      b, clave, ventana, cuerpo: tbody, cuerpoFilas, hechas: 0,
      orden: [...b.filas.filter(x => x.tipo === 'titulo' || x.tipo === 'encabezado'), ...cuerpoFilas].map(x => x.f).concat(nueva !== null ? [nueva] : [], b.filas.filter(x => x.tipo === 'total').map(x => x.f)),
      filasSet: new Set([...b.filas.map(x => x.f), ...(nueva !== null ? [nueva] : [])]), colsSet: new Set(b.columnas), nueva, conNueva: false,
      tanda: () => {
        if (p.hechas >= cuerpoFilas.length && (nueva === null || p.conNueva)) return;
        const frag = document.createDocumentFragment();
        const hasta = Math.min(cuerpoFilas.length, p.hechas + POR_TANDA);
        for (let i = p.hechas; i < hasta; i++) {
          const x = cuerpoFilas[i];
          const tr = el('tr', x.tipo === 'subtotal' ? 'lb-subtotal' : undefined);
          for (const c of b.columnas) tr.append(pintarCelda(b, x.f, c, false));
          frag.append(tr);
        }
        p.hechas = hasta;
        if (p.hechas >= cuerpoFilas.length && nueva !== null && !p.conNueva) {
          p.conNueva = true;
          const tr = el('tr', 'lb-nueva');
          tr.title = 'Escribe aquí para agregar una fila';
          for (const c of b.columnas) { const td = el('td'); td.dataset.f = String(nueva); td.dataset.c = String(c); tr.append(td); }
          frag.append(tr);
        }
        tbody.append(frag);
        marcarSeleccion();
      },
    };
    tabla.append(thead, tbody, tfoot);
    ventana.append(tabla);
    // Las filas de más abajo se dibujan al bajar dentro de la tabla.
    if (cuerpoFilas.length > POR_TANDA) {
      const centinela = el('div', 'lb-centinela');
      ventana.append(centinela);
      const obs = new IntersectionObserver(es => { if (es.some(e => e.isIntersecting)) { p.tanda(); if (p.hechas >= cuerpoFilas.length) obs.disconnect(); } }, { root: ventana, rootMargin: '400px' });
      obs.observe(centinela);
    }
    seccion.append(conFlechas(ventana, tabla));
    contenedor.append(seccion);
    pintados.push(p);
  }
  if (!bloques.length) contenedor.append(el('p', 'xl-vacia', 'Esta hoja está vacía.'));
  raiz.append(contenedor);
  destino.replaceChildren(raiz);
  for (const p of pintados) {
    p.tanda();
    const s = antes.get(p.clave);
    if (s) { while (p.hechas < p.cuerpoFilas.length && s.y > p.cuerpo.offsetHeight - p.ventana.clientHeight) p.tanda(); p.ventana.scrollLeft = s.x; p.ventana.scrollTop = s.y; }
  }

  // ---------- Elegir y editar ----------

  function deCelda(x: Celda) { return pintados.find(p => p.filasSet.has(x.f) && p.colsSet.has(x.c)) ?? null; }
  function celdaDe(x: Celda) { return raiz.querySelector<HTMLTableCellElement>(`[data-f="${x.f}"][data-c="${x.c}"]`); }
  function marcarSeleccion() {
    raiz.querySelector('.lb-elegida')?.classList.remove('lb-elegida');
    if (!sel) { v.estado.textContent = ''; return; }
    celdaDe(sel)?.classList.add('lb-elegida');
    const val = valorDe(sel.f, sel.c);
    const motivo = v.bloqueo(sel);
    v.estado.textContent = `Celda ${nombreCelda(sel)}${vacio(val) ? '' : ` · ${textoDe(sel.f, sel.c)}`}${motivo ? ` · ${motivo}` : ''}`;
  }
  const elegir = (x: Celda, mover = true) => {
    const p = deCelda(x);
    if (!p) return;
    sel = x;
    while (p.hechas < p.cuerpoFilas.length && !celdaDe(x)) p.tanda();
    v.alSeleccionar(sel);
    marcarSeleccion();
    if (mover) celdaDe(x)?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  };
  const moverFila = (x: Celda, paso: number): Celda => {
    const p = deCelda(x);
    if (!p) return x;
    const i = p.orden.indexOf(x.f);
    return { f: p.orden[Math.max(0, Math.min(p.orden.length - 1, i + paso))] ?? x.f, c: x.c };
  };
  const moverCol = (x: Celda, paso: number): Celda => {
    const p = deCelda(x);
    if (!p) return x;
    const cols = p.b.columnas, i = cols.indexOf(x.c);
    return { f: x.f, c: cols[Math.max(0, Math.min(cols.length - 1, i + paso))] ?? x.c };
  };

  let editor: HTMLInputElement | null = null;
  const editar = (inicial?: string) => {
    if (!sel) return;
    const motivo = v.bloqueo(sel);
    if (motivo) { v.estado.textContent = `Celda ${nombreCelda(sel)} · ${motivo}`; return; }
    const td = celdaDe(sel);
    if (!td) return;
    const val = valorDe(sel.f, sel.c);
    const e = estiloDe(sel.f, sel.c);
    editor = el('input', 'lb-editor');
    editor.setAttribute('aria-label', `Editar la celda ${nombreCelda(sel)}`);
    editor.value = inicial ?? (vacio(val) ? '' : typeof val === 'number' ? (/d|y/i.test(e.formato ?? '') && val > 20000 && val < 80000 ? formatoExcel(val, 'dd/mm/yyyy') : String(val).replace('.', ',')) : String(val));
    const celda = sel;
    const mostrado = editor.value;
    let listo = false;
    const terminar = (guardar: boolean, paso?: Celda) => {
      if (listo || !editor) return;
      listo = true;
      const texto = editor.value;
      editor.remove(); editor = null;
      raiz.focus({ preventScroll: true });
      if (guardar && (inicial !== undefined || texto !== mostrado)) v.alEditar([{ f: celda.f, c: celda.c, texto }]);
      if (paso) elegir(paso);
    };
    editor.addEventListener('keydown', ev => {
      ev.stopPropagation();
      if (ev.key === 'Enter') { ev.preventDefault(); terminar(true, moverFila(celda, ev.shiftKey ? -1 : 1)); }
      else if (ev.key === 'Tab') { ev.preventDefault(); terminar(true, moverCol(celda, ev.shiftKey ? -1 : 1)); }
      else if (ev.key === 'Escape') { ev.preventDefault(); terminar(false); }
    });
    editor.addEventListener('blur', () => terminar(true));
    td.append(editor);
    editor.focus();
    if (inicial === undefined) editor.select();
  };

  raiz.addEventListener('mousedown', ev => {
    const t = ev.target as HTMLElement;
    if (t.classList.contains('lb-editor')) return;
    const td = t.closest<HTMLElement>('[data-f][data-c]');
    if (!td) return;
    elegir({ f: Number(td.dataset.f), c: Number(td.dataset.c) }, false);
    raiz.focus({ preventScroll: true });
    ev.preventDefault();
  });
  raiz.addEventListener('dblclick', ev => { if ((ev.target as HTMLElement).closest('[data-f][data-c]')) editar(); });
  raiz.addEventListener('keydown', ev => {
    if (editor || !sel || ev.target !== raiz) return;
    const k = ev.key;
    if (k === 'ArrowDown' || k === 'ArrowUp') { ev.preventDefault(); elegir(moverFila(sel, k === 'ArrowDown' ? 1 : -1)); }
    else if (k === 'ArrowRight' || k === 'ArrowLeft' || k === 'Tab') { ev.preventDefault(); elegir(moverCol(sel, k === 'ArrowLeft' || (k === 'Tab' && ev.shiftKey) ? -1 : 1)); }
    else if (k === 'Enter') { ev.preventDefault(); elegir(moverFila(sel, ev.shiftKey ? -1 : 1)); }
    else if (k === 'F2') { ev.preventDefault(); editar(); }
    else if (k === 'Delete' || k === 'Backspace') {
      ev.preventDefault();
      const motivo = v.bloqueo(sel);
      if (motivo) { v.estado.textContent = `Celda ${nombreCelda(sel)} · ${motivo}`; return; }
      if (!vacio(valorDe(sel.f, sel.c))) v.alEditar([{ f: sel.f, c: sel.c, texto: '' }]);
    } else if (k.length === 1 && !ev.ctrlKey && !ev.metaKey && !ev.altKey) { ev.preventDefault(); editar(k); }
    else if ((ev.ctrlKey || ev.metaKey) && k.toLowerCase() === 'c') void navigator.clipboard?.writeText(textoDe(sel.f, sel.c).trim()).catch(() => undefined);
  });
  // Pegar lo copiado de Excel (texto separado por tabulaciones) desde la celda elegida.
  raiz.addEventListener('paste', ev => {
    if (editor || !sel) return;
    const texto = ev.clipboardData?.getData('text/plain') ?? '';
    if (!texto) return;
    ev.preventDefault();
    if (v.alPegar?.(sel, texto)) return;
    const cols = deCelda(sel)?.b.columnas ?? [sel.c];
    const i0 = Math.max(0, cols.indexOf(sel.c));
    const lineas = texto.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n');
    const cambios: { f: number; c: number; texto: string }[] = [];
    const bloqueadas: string[] = [];
    lineas.forEach((l, i) => l.split('\t').forEach((t, j) => {
      const x = { f: sel!.f + i, c: cols[i0 + j] ?? cols[cols.length - 1] + (i0 + j - cols.length + 1) };
      if (v.bloqueo(x)) bloqueadas.push(nombreCelda(x)); else cambios.push({ ...x, texto: t });
    }));
    if (bloqueadas.length) v.estado.textContent = `No se pegó en ${bloqueadas.length === 1 ? bloqueadas[0] : `${bloqueadas.length} celdas`}: las calcula la app.`;
    if (cambios.length) v.alEditar(cambios);
  });
  marcarSeleccion();
  if (restaurarFiltro) (restaurarFiltro as () => void)();
  else if (teniaFoco) raiz.focus({ preventScroll: true });
}

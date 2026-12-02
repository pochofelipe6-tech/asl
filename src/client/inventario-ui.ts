// Piezas de pantalla para los submódulos de Carga de datos (Tránsitos y Unidades): ventanita de detalle, barras,
// columnas por día, indicadores, tablas con páginas y listas desplegables con casillas (como los segmentadores del
// Excel). Usan los estilos de t1.css, bajas.css (gráficos) e inventario.css (indicadores y tablas).
import { porId } from './dom';
import { crear } from './inventario-comun';

const SVG = 'http://www.w3.org/2000/svg';
const anchoTexto = (texto: string, tamano = 11.5) => texto.length * tamano * 0.58;
function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [nombre, valor] of Object.entries(atributos)) el.setAttribute(nombre, String(valor));
  if (texto !== undefined) el.textContent = texto;
  return el;
}
export function icono(trazos: string): SVGSVGElement {
  const svg = nodo('svg', { viewBox: '0 0 24 24', class: 't1-ico', 'aria-hidden': 'true' });
  svg.append(nodo('path', { d: trazos }));
  return svg;
}

// ---------- Ventanita de detalle ----------

export interface FilaTip { nombre: string; valor: string; color?: string; fuerte?: boolean }
let tip: HTMLElement | null = null;
export function usarTip(id: string) {
  tip = porId(id);
  addEventListener('scroll', ocultarTip, { passive: true });
}
export function mostrarTip(titulo: string, filas: readonly FilaTip[], x: number, y: number) {
  if (!tip) return;
  const lista = crear('dl', 't1-tip-filas');
  for (const f of filas) {
    const dt = crear('dt', f.fuerte ? 't1-tip-total' : undefined);
    if (f.color) { const i = crear('i', 't1-tip-clave'); i.style.setProperty('--c', f.color); dt.append(i); }
    dt.append(f.nombre);
    lista.append(dt, crear('dd', f.fuerte ? 't1-tip-total' : undefined, f.valor));
  }
  tip.replaceChildren(crear('strong', 't1-tip-titulo', titulo), lista);
  tip.hidden = false;
  const caja = tip.getBoundingClientRect();
  tip.style.left = `${Math.min(Math.max(8, x - caja.width / 2), innerWidth - caja.width - 8)}px`;
  tip.style.top = `${y - caja.height - 14 < 8 ? y + 18 : y - caja.height - 14}px`;
}
export function ocultarTip() { if (tip) tip.hidden = true; }

export const vacio = (texto = 'Sin datos con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

// ---------- Gráficos ----------

export interface Barra { etiqueta: string; titulo: string; valor: number; texto: string; color: string; filas: FilaTip[] }
/** Barras horizontales de mayor a menor. */
export function dibujarBarras(caja: HTMLElement, barras: Barra[]) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!barras.length) { caja.replaceChildren(vacio()); return; }
  const FILA = barras.length > 14 ? 24 : 28, GROSOR = barras.length > 14 ? 14 : 17;
  const IZQ = Math.round(Math.min(ancho * 0.4, Math.max(...barras.map(b => anchoTexto(b.etiqueta, 12))) + 16));
  const DER = Math.round(Math.max(...barras.map(b => anchoTexto(b.texto, 11.5))) + 12);
  const alto = barras.length * FILA + 8;
  const tope = Math.max(1e-9, ...barras.map(b => b.valor));
  const largo = Math.max(40, ancho - IZQ - DER);
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: 'bj-svg', role: 'img' });
  svg.setAttribute('aria-label', barras.map(b => `${b.titulo}: ${b.texto}`).join('. '));
  svg.append(nodo('line', { x1: IZQ, x2: IZQ, y1: 0, y2: alto, class: 'bj-base' }));
  barras.forEach((b, i) => {
    const y = 4 + i * FILA, centro = y + FILA / 2;
    const g = nodo('g', { class: 'bj-marca' });
    g.append(nodo('rect', { x: 0, y: y + 1, width: ancho, height: FILA - 2, rx: 6, class: 'bj-zona' }));
    g.append(nodo('text', { x: IZQ - 8, y: centro, 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje bj-eje-cat' }, b.etiqueta));
    const w = Math.max(b.valor > 0 ? 1.5 : 0, (b.valor / tope) * largo);
    g.append(nodo('rect', { x: IZQ, y: centro - GROSOR / 2, width: w, height: GROSOR, rx: 3, class: 'bj-barra', style: `--c:${b.color}` }));
    g.append(nodo('text', { x: IZQ + w + 6, y: centro, 'dominant-baseline': 'central', class: 'bj-cifra' }, b.texto));
    g.addEventListener('pointermove', e => mostrarTip(b.titulo, b.filas, e.clientX, e.clientY));
    g.addEventListener('pointerleave', ocultarTip);
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** Marcas "redondas" del eje (unas 4 o 5) de 0 al máximo. */
function marcasEje(max: number): number[] {
  const bruto = Math.max(max, 1) / 4;
  const potencia = 10 ** Math.floor(Math.log10(bruto));
  const paso = [1, 2, 2.5, 5, 10].map(f => f * potencia).find(p => p >= bruto) ?? 10 * potencia;
  const marcas = [0];
  while (marcas[marcas.length - 1] < max - 1e-9) marcas.push(marcas[marcas.length - 1] + paso);
  return marcas;
}
export interface ColumnaDia { etiqueta: string; titulo: string; valor: number; color: string; filas: FilaTip[] }
/** Columnas (una por día) con eje; "eje" da formato a las marcas. */
export function dibujarColumnas(caja: HTMLElement, columnas: ColumnaDia[], eje: (v: number) => string, alto = 210) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!columnas.length) { caja.replaceChildren(vacio()); return; }
  const marcas = marcasEje(Math.max(...columnas.map(c => c.valor)) * 1.06);
  const max = marcas[marcas.length - 1];
  const IZQ = Math.round(Math.max(...marcas.map(m => anchoTexto(eje(m)))) + 12), DER = 6, ARRIBA = 12, ABAJO = 26;
  const largo = Math.max(60, ancho - IZQ - DER), hueco = largo / columnas.length;
  const grosor = Math.max(2, Math.min(40, hueco * 0.66));
  const yDe = (v: number) => ARRIBA + ((max - v) / max) * alto;
  const svg = nodo('svg', { width: ancho, height: alto + ARRIBA + ABAJO, viewBox: `0 0 ${ancho} ${alto + ARRIBA + ABAJO}`, class: 'bj-svg', role: 'img' });
  svg.setAttribute('aria-label', columnas.map(c => `${c.titulo}: ${eje(c.valor)}`).join('. '));
  for (const m of marcas) {
    svg.append(nodo('line', { x1: IZQ, x2: ancho - DER, y1: yDe(m), y2: yDe(m), class: m === 0 ? 'bj-base' : 'bj-guia' }));
    svg.append(nodo('text', { x: IZQ - 7, y: yDe(m), 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje' }, eje(m)));
  }
  const saltar = Math.max(1, Math.ceil((Math.max(...columnas.map(c => anchoTexto(c.etiqueta))) + 8) / hueco));
  columnas.forEach((c, i) => {
    const centro = IZQ + hueco * (i + 0.5);
    const g = nodo('g', { class: 'bj-marca' });
    g.append(nodo('rect', { x: IZQ + hueco * i, y: ARRIBA - 8, width: Math.max(1, hueco), height: alto + 8, class: 'bj-zona' }));
    g.append(nodo('rect', { x: centro - grosor / 2, y: yDe(c.valor), width: grosor, height: Math.max(0.5, yDe(0) - yDe(c.valor)), rx: 2, class: 'bj-barra', style: `--c:${c.color}` }));
    if (i % saltar === 0) g.append(nodo('text', { x: centro, y: ARRIBA + alto + 16, 'text-anchor': 'middle', class: 'bj-eje bj-eje-x' }, c.etiqueta));
    g.addEventListener('pointermove', e => mostrarTip(c.titulo, c.filas, e.clientX, e.clientY));
    g.addEventListener('pointerleave', ocultarTip);
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

// Cada gráfico se vuelve a dibujar si cambia de ancho (también al mostrarse su pestaña).
const dibujos = new Map<HTMLElement, () => void>();
const vigia = new ResizeObserver(entradas => {
  for (const e of entradas) {
    const caja = e.target as HTMLElement;
    const ancho = Math.floor(caja.clientWidth);
    if (String(ancho) !== caja.dataset.ancho) { caja.dataset.ancho = String(ancho); dibujos.get(caja)?.(); }
  }
});
export function ponerDibujo(id: string, dibujo: () => void) {
  const caja = porId(id);
  if (!dibujos.has(caja)) vigia.observe(caja);
  dibujos.set(caja, dibujo);
  caja.dataset.ancho = String(Math.floor(caja.clientWidth));
  dibujo();
}

// ---------- Indicadores y tablas ----------

export interface Kpi { titulo: string; valor: string; nota?: string; color?: string }
export function pintarKpis(id: string, kpis: Kpi[]) {
  porId(id).replaceChildren(...kpis.map(k => {
    const el = crear('article', 'in-kpi');
    if (k.color) el.style.setProperty('--k', k.color);
    el.append(crear('span', 'in-kpi-titulo', k.titulo), crear('strong', 'in-kpi-valor', k.valor));
    if (k.nota) el.append(crear('span', 'in-kpi-nota', k.nota));
    return el;
  }));
}

export interface Columna<T> { titulo: string; num?: boolean; valor: (f: T) => string | Node; clase?: (f: T) => string }
export const TAMANO_PAGINA = 25;
/** Tabla con encabezado amarillo; con "pagina" muestra de a TAMANO_PAGINA filas con botones para avanzar. */
export function tabla<T>(columnas: Columna<T>[], lista: readonly T[], o: { titulo: string; pie?: T; vacia?: string; pagina?: { actual: number; ir: (p: number) => void } }): HTMLElement {
  const caja = crear('div');
  if (!lista.length) { caja.append(vacio(o.vacia)); return caja; }
  const total = Math.ceil(lista.length / TAMANO_PAGINA);
  const p = o.pagina ? Math.min(o.pagina.actual, total - 1) : 0;
  const desde = o.pagina ? p * TAMANO_PAGINA : 0, hasta = o.pagina ? Math.min(lista.length, desde + TAMANO_PAGINA) : lista.length;
  const t = crear('table', 't1-tabla in-tabla');
  t.createCaption().textContent = o.titulo;
  t.caption!.className = 'cc-oculto';
  t.createTHead().insertRow().append(...columnas.map(c => { const th = crear('th', c.num ? 'num' : undefined, c.titulo); th.scope = 'col'; return th; }));
  const fila = (sec: HTMLTableSectionElement, f: T) => {
    const tr = sec.insertRow();
    columnas.forEach((c, i) => {
      const celda = crear(i === 0 ? 'th' : 'td', [c.num ? 'num' : '', c.clase?.(f) ?? ''].filter(Boolean).join(' ') || undefined);
      if (i === 0) celda.setAttribute('scope', 'row');
      celda.append(c.valor(f));
      tr.append(celda);
    });
  };
  const cuerpo = t.createTBody();
  for (const f of lista.slice(desde, hasta)) fila(cuerpo, f);
  if (o.pie) fila(t.createTFoot(), o.pie);
  const envoltura = crear('div', 't1-tabla-caja');
  envoltura.append(t);
  caja.append(envoltura);
  if (o.pagina && total > 1) {
    const ir = o.pagina.ir;
    const nav = crear('div', 'bj-paginas');
    const boton = (texto: string, a: number, activo: boolean) => {
      const b = crear('button', 't1-boton-sec in-pagina', texto);
      b.type = 'button';
      b.disabled = !activo;
      b.addEventListener('click', () => ir(a));
      return b;
    };
    nav.append(crear('span', undefined, `${desde + 1}–${hasta} de ${lista.length.toLocaleString('es-CO')}`), boton('Anterior', p - 1, p > 0), boton('Siguiente', p + 1, p < total - 1));
    caja.append(nav);
  }
  return caja;
}

// ---------- Listas desplegables con casillas (segmentadores) ----------

export interface Multi { llenar(opciones: readonly { valor: string; texto: string; detalle?: string }[], elegidos: readonly string[], todos: string): void }

/** Al cambiar, avisa la lista elegida (vacía = todos). */
export function crearMulti(id: string, etiquetaId: string, todosTexto: string, alCambiar: (elegidos: string[]) => void): Multi {
  const raiz = porId(id);
  const boton = crear('button', 't1-multi-boton');
  boton.type = 'button';
  boton.setAttribute('aria-expanded', 'false');
  const valor = crear('span', 't1-multi-valor', 'Todos');
  valor.id = `${id}Valor`;
  boton.setAttribute('aria-labelledby', `${etiquetaId} ${valor.id}`);
  boton.append(valor, icono('m6 9 6 6 6-6'));
  const panel = crear('div', 't1-multi-panel');
  panel.hidden = true;
  panel.setAttribute('role', 'group');
  panel.setAttribute('aria-labelledby', etiquetaId);
  const todos = crear('button', 't1-multi-todos', todosTexto);
  todos.type = 'button';
  const lista = crear('div', 't1-multi-lista');
  // En las listas largas (materiales, descripciones…), un buscador arriba.
  const buscador = crear('input', 't1-multi-buscar');
  buscador.type = 'search';
  buscador.placeholder = 'Buscar…';
  buscador.setAttribute('aria-label', 'Buscar en la lista');
  buscador.hidden = true;
  const filtrar = () => { const q = buscador.value.trim().toLowerCase(); for (const et of lista.children) (et as HTMLElement).hidden = !!q && !(et.textContent ?? '').toLowerCase().includes(q); };
  buscador.addEventListener('input', filtrar);
  panel.append(buscador, todos, lista);
  raiz.append(boton, panel);
  let elegidos: string[] = [];
  let textos = new Map<string, string>();
  const abrir = (si: boolean) => {
    panel.hidden = !si;
    boton.setAttribute('aria-expanded', String(si));
    if (si) panel.querySelector<HTMLElement>('input, button')?.focus();
  };
  boton.addEventListener('click', () => abrir(panel.hidden !== false));
  todos.addEventListener('click', () => alCambiar([]));
  panel.addEventListener('keydown', e => { if (e.key === 'Escape') { abrir(false); boton.focus(); } });
  lista.addEventListener('change', e => {
    const casilla = e.target as HTMLInputElement;
    const nuevos = elegidos.filter(v => v !== casilla.value);
    if (casilla.checked) nuevos.push(casilla.value);
    alCambiar(nuevos);
  });
  document.addEventListener('pointerdown', e => { if (!panel.hidden && !raiz.contains(e.target as Node)) abrir(false); });
  return {
    llenar(opciones, elegidosAhora, todosTextoBoton) {
      elegidos = [...elegidosAhora];
      textos = new Map(opciones.map(o => [o.valor, o.texto]));
      lista.classList.toggle('t1-multi-lista-2', opciones.length > 8);
      const enfocada = lista.contains(document.activeElement) && document.activeElement instanceof HTMLInputElement ? document.activeElement.value : null;
      lista.replaceChildren(...opciones.map(o => {
        const et = crear('label', 't1-casilla');
        const c = crear('input');
        c.type = 'checkbox';
        c.value = o.valor;
        c.checked = elegidos.includes(o.valor);
        const t = crear('span', undefined, o.texto);
        if (o.detalle) t.append(crear('small', undefined, o.detalle));
        et.append(c, t);
        return et;
      }));
      buscador.hidden = opciones.length <= 12;
      filtrar();
      if (enfocada !== null) ([...lista.querySelectorAll('input')].find(i => i.value === enfocada) ?? todos).focus();
      valor.textContent = !elegidos.length ? todosTextoBoton : elegidos.length === 1 ? textos.get(elegidos[0]) ?? elegidos[0] : `${elegidos.length} elegidos`;
      boton.classList.toggle('t1-con-valor', elegidos.length > 0);
    },
  };
}

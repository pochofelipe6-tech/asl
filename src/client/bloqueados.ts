// Productos bloqueados (Warehouse → /bloqueados): el seguimiento del inventario por condición de SAP, en HL, con el
// inventario del ZEXI que ya guarda Service Level (Inventario Regional Norte) y, encima, el ZEXI que se sube aquí con
// «Cargar ZEXI» (solo para este módulo: bloqueados-zexi.ts; sus días reemplazan los del general). Filtros de fecha de
// corte, CD, almacén virtual (por tipo: Producto, Envase, Multiempaque y PFN; abre en Producto, lo que cuenta el
// Excel) y condición (sin el material); primero las tablas de calidad y bloqueado por CD y por SKU frente al día
// anterior (como las del Excel); tarjetas; inventario por CD; distribución (solo fecha y CD); seguimiento diario; todos
// los productos con su cantidad; por tipo de almacén; las causas de bloqueo (los HL bloqueados por motivo y por CD); y
// el detalle con los motivos de bloqueo y de calidad (de una lista), que escriben los administradores (hoja manual
// «bloqueados:motivos»). Los cálculos: src/shared/bloqueados.ts.
// Misma familia visual que Bajas (t1.css y bajas.css); tema, usuario y salida: modulos.ts.
import { porId } from './dom';
import { MES_CORTO, SIN_CONEXION, consultarEstados, crear, fecha, fechaLarga, formatoMomento, mesDeDia, nombreMes, pedirBloqueados, pedirDatos, plural, porTexto } from './inventario-comun';
import { cargarZexi } from './bloqueados-zexi';
import type { CargaInventario } from './inventario-comun';
import {
  ALMACEN_POR_DEFECTO, CAUSAS_BLOQUEO, CONDICIONES, CONDICION_SAP, DIAS_POR_FECHA, DIAS_SEGUIMIENTO, ID_MOTIVOS, NOMBRE_CONDICION, SIN_MOTIVO,
  calcularBloqueos, causaDeLista, causasBloqueo, conMotivo, deCondicion, filasBloqueos, finesTipoAlmacen, leerMotivos,
  nombreTipoAlmacen, opcionesBloqueos, tablaMotivos, tablaPorFecha, tablasVsAnterior,
} from '../shared/bloqueados';
import type {
  Cantidades, Condicion, DetalleBloqueo, FilaBloqueo, FilaMotivos, FilaVsAnterior, ListaMotivos, OpcionesBloqueos, ResultadoBloqueos, TablaPorFecha, TablasVsAnterior,
} from '../shared/bloqueados';
import { diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';

const SVG = 'http://www.w3.org/2000/svg';

// ---------- Formatos ----------

/** HL sin decimales; lo que no llega a medio HL sale «<1» (para que no parezca cero). */
const cantidad = (n: number) => (n > 0 && n < 0.5 ? '<1' : Math.round(n).toLocaleString('es-CO'));
const conHl = (n: number) => `${cantidad(n)} HL`;
const entero = (n: number) => Math.round(n).toLocaleString('es-CO');
const porcentaje = (parte: number, total: number) => (total ? `${(parte / total * 100).toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} %` : '0 %');
/** En el eje de los días va solo el número del día (sin «nov» ni «dic»); la fecha completa sale al pasar el cursor. */
const diaCorto = (dia: number) => String(fechaDeDia(dia).getUTCDate());
const anchoTexto = (texto: string, tamano = 11.5) => texto.length * tamano * 0.58;
const recortar = (t: string, n: number) => (t.length > n ? `${t.slice(0, n - 1)}…` : t);

function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [nombre, valor] of Object.entries(atributos)) el.setAttribute(nombre, String(valor));
  if (texto !== undefined) el.textContent = texto;
  return el;
}
function icono(trazos: string): SVGSVGElement {
  const svg = nodo('svg', { viewBox: '0 0 24 24', class: 't1-ico', 'aria-hidden': 'true' });
  svg.append(nodo('path', { d: trazos }));
  return svg;
}

// ---------- Colores (uno por condición, en todos los gráficos) ----------

const COLOR: Record<Condicion, string> = { disponible: '#3b82f6', calidad: '#f59e0b', bloqueado: '#ef4444' };

// ---------- Estado ----------

interface Filtro { dia: number; cds: string[]; almacenes: string[]; skus: string[]; condicion: Condicion | null }
let filas: FilaBloqueo[] | null = null;
let opciones: OpcionesBloqueos | null = null;
let carga: CargaInventario | null = null;
/** El ZEXI subido en este módulo («Cargar ZEXI»). */
let cargaPropia: CargaInventario | null = null;
let resultado: ResultadoBloqueos | null = null;
const filtro: Filtro = { dia: 0, cds: [], almacenes: [ALMACEN_POR_DEFECTO], skus: [], condicion: null };
let diaPorDefecto = true;
/** El mes que muestra el seguimiento diario («2026-12»); null: los últimos DIAS_SEGUIMIENTO días hasta la fecha de corte. */
let mesSeguimiento: string | null = null;
let cargando: Promise<void> | null = null;

const anuncio = porId('bqAnuncio');
const resumenTexto = porId('bqResumen');
const tablero = porId('bqTablero');
const campoFecha = porId<HTMLInputElement>('bqFecha');
const campoCondicion = porId<HTMLSelectElement>('bqCondicion');
const campoMes = porId<HTMLSelectElement>('bqMes');
/** Los días con datos del mes elegido para el seguimiento: del primero al último (null: sin mes o sin datos en él). */
function diasDelMes(): { desde: number; hasta: number } | null {
  const dias = mesSeguimiento ? (opciones?.dias ?? []).filter(d => mesDeDia(d) === mesSeguimiento) : [];
  return dias.length ? { desde: dias[0], hasta: dias[dias.length - 1] } : null;
}

/** Lo que muestra la página según la condición elegida (sin condición: el seguimiento es de lo bloqueado). */
const condicionVista = () => filtro.condicion ?? 'bloqueado';

// ---------- Ventanita de detalle ----------

const tip = porId('bqTip');
interface FilaTip { nombre: string; valor: string; color?: string; fuerte?: boolean }
function mostrarTip(titulo: string, filasTip: readonly FilaTip[], x: number, y: number, pista?: string) {
  const lista = crear('dl', 't1-tip-filas');
  for (const f of filasTip) {
    const dt = crear('dt', f.fuerte ? 't1-tip-total' : undefined);
    if (f.color) { const i = crear('i', 't1-tip-clave'); i.style.setProperty('--c', f.color); dt.append(i); }
    dt.append(f.nombre);
    lista.append(dt, crear('dd', f.fuerte ? 't1-tip-total' : undefined, f.valor));
  }
  tip.replaceChildren(crear('strong', 't1-tip-titulo', titulo), lista);
  if (pista) tip.append(crear('p', 't1-tip-pista', pista));
  tip.hidden = false;
  const caja = tip.getBoundingClientRect();
  tip.style.left = `${Math.min(Math.max(8, x - caja.width / 2), innerWidth - caja.width - 8)}px`;
  tip.style.top = `${y - caja.height - 14 < 8 ? y + 18 : y - caja.height - 14}px`;
}
const ocultarTip = () => { tip.hidden = true; };
addEventListener('scroll', ocultarTip, { passive: true });
document.addEventListener('scroll', ocultarTip, { passive: true, capture: true });

/** Las tres condiciones de unas cantidades, para la ventanita. */
const filasCantidades = (c: Cantidades, condicion: Condicion | null = null): FilaTip[] => [
  ...CONDICIONES.filter(k => !condicion || k === condicion).map(k => ({ nombre: NOMBRE_CONDICION[k], valor: `${conHl(c[k])} · ${porcentaje(c[k], c.total)}`, color: COLOR[k] })),
  ...(condicion ? [] : [{ nombre: 'Total', valor: conHl(c.total), fuerte: true }]),
];

// ---------- Gráficos (SVG propio) ----------

/** Marcas "redondas" del eje (unas 4 o 5) entre 0 y el máximo. */
function marcasEje(max: number): number[] {
  const bruto = Math.max(max, 1) / 4;
  const potencia = 10 ** Math.floor(Math.log10(bruto));
  const paso = [1, 2, 2.5, 5, 10].map(f => f * potencia).find(p => p >= bruto) ?? 10 * potencia;
  const marcas = [0];
  while (marcas[marcas.length - 1] < max - 1e-9) marcas.push(marcas[marcas.length - 1] + paso);
  return marcas;
}
const vacio = (texto = 'Sin inventario con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

interface Parte { valor: number; color: string }
interface Barra { clave: string; etiqueta: string; titulo: string; partes: Parte[]; total: number; filas: FilaTip[]; elegida?: boolean }
/**
 * Barras horizontales (apiladas si tienen varias partes) con la cantidad de HL al final de cada una, de mayor a menor.
 * Con "alTocar", un clic filtra la página por esa barra.
 */
function dibujarBarras(caja: HTMLElement, barras: Barra[], alTocar?: (b: Barra) => void, textoVacio?: string, conEje = false, pista?: (b: Barra) => string) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!barras.length) { caja.replaceChildren(vacio(textoVacio)); return; }
  const FILA = barras.length > 14 ? 24 : 30, GROSOR = barras.length > 14 ? 14 : 18;
  const IZQ = Math.round(Math.min(ancho * 0.45, Math.max(...barras.map(b => anchoTexto(b.etiqueta, 12))) + 18));
  const DER = Math.round(Math.max(...barras.map(b => anchoTexto(conHl(b.total), 11.5))) + 14);
  const filas = barras.length * FILA + 8;
  // Con eje: marcas redondas abajo (0, 5.000, 10.000…), sus guías y el título «HL».
  const marcas = conEje ? marcasEje(Math.max(1, ...barras.map(b => b.total))) : [];
  const tope = conEje ? marcas[marcas.length - 1] : Math.max(1e-9, ...barras.map(b => b.total));
  const alto = filas + (conEje ? 40 : 0);
  const largo = Math.max(40, ancho - IZQ - DER);
  const hayEleccion = barras.some(b => b.elegida);
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: `bj-svg${alTocar ? ' bj-filtra' : ''}`, role: 'img' });
  svg.setAttribute('aria-label', barras.map(b => `${b.titulo}: ${conHl(b.total)}`).join('. '));
  for (const m of marcas) {
    const x = IZQ + (m / tope) * largo;
    if (m) svg.append(nodo('line', { x1: x, x2: x, y1: 0, y2: filas, class: 'bj-guia' }));
    svg.append(nodo('text', { x, y: filas + 14, 'text-anchor': 'middle', class: 'bj-eje' }, entero(m)));
  }
  if (conEje) svg.append(nodo('text', { x: IZQ + largo / 2, y: filas + 33, 'text-anchor': 'middle', class: 'bq-eje-titulo' }, 'HL'));
  svg.append(nodo('line', { x1: IZQ, x2: IZQ, y1: 0, y2: filas, class: 'bj-base' }));
  if (conEje) svg.append(nodo('line', { x1: IZQ, x2: IZQ + largo, y1: filas, y2: filas, class: 'bj-base' }));
  barras.forEach((b, i) => {
    const y = 4 + i * FILA, centro = y + FILA / 2;
    const g = nodo('g', { class: `bj-marca${b.elegida ? ' bj-elegida' : ''}${hayEleccion && !b.elegida ? ' bj-atenuada' : ''}` });
    g.append(nodo('rect', { x: 0, y: y + 1, width: ancho, height: FILA - 2, rx: 6, class: 'bj-zona' }));
    g.append(nodo('text', { x: IZQ - 9, y: centro, 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje bj-eje-cat' }, b.etiqueta));
    let x = IZQ;
    for (const p of b.partes) {
      if (p.valor <= 0) continue;
      const w = Math.max(2, (p.valor / tope) * largo);
      g.append(nodo('rect', { x, y: centro - GROSOR / 2, width: w, height: GROSOR, rx: 3, class: 'bj-barra', style: `--c:${p.color}` }));
      x += w;
    }
    g.append(nodo('text', { x: x + 6, y: centro, 'dominant-baseline': 'central', class: 'bj-cifra' }, conHl(b.total)));
    g.addEventListener('pointermove', e => mostrarTip(b.titulo, b.filas, e.clientX, e.clientY, alTocar ? pista?.(b) ?? (b.elegida ? 'Clic para quitar este filtro' : 'Clic para filtrar toda la página') : undefined));
    g.addEventListener('pointerleave', ocultarTip);
    if (alTocar) g.addEventListener('click', () => { ocultarTip(); alTocar(b); });
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** Dona con la participación de cada condición, el total en el centro y la leyenda con HL y porcentaje. */
function dibujarDona(caja: HTMLElement, c: Cantidades) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!c.total) { caja.replaceChildren(vacio()); return; }
  const lado = 200, r = 76, grosor = 28, centro = lado / 2, vuelta = 2 * Math.PI * r;
  const svg = nodo('svg', { width: lado, height: lado, viewBox: `0 0 ${lado} ${lado}`, class: 'bj-svg bq-dona', role: 'img' });
  svg.setAttribute('aria-label', CONDICIONES.map(k => `${NOMBRE_CONDICION[k]}: ${conHl(c[k])} (${porcentaje(c[k], c.total)})`).join('. '));
  svg.append(nodo('circle', { cx: centro, cy: centro, r, class: 'bq-dona-fondo', 'stroke-width': grosor }));
  let recorrido = 0;
  for (const k of CONDICIONES) {
    if (c[k] <= 0) continue;
    // Una parte muy pequeña (p. ej. 1 %) se ve igual: mínimo 1,5 % del círculo.
    const largo = Math.max(vuelta * 0.015, (c[k] / c.total) * vuelta);
    const arco = nodo('circle', {
      cx: centro, cy: centro, r, fill: 'none', stroke: COLOR[k], 'stroke-width': grosor, class: 'bq-dona-parte',
      'stroke-dasharray': `${largo} ${vuelta - largo}`, 'stroke-dashoffset': -recorrido, transform: `rotate(-90 ${centro} ${centro})`,
    });
    arco.addEventListener('pointermove', e => mostrarTip(NOMBRE_CONDICION[k], [{ nombre: CONDICION_SAP[k], valor: conHl(c[k]), color: COLOR[k] }, { nombre: 'Del total', valor: porcentaje(c[k], c.total), fuerte: true }], e.clientX, e.clientY));
    arco.addEventListener('pointerleave', ocultarTip);
    svg.append(arco);
    recorrido += largo;
  }
  svg.append(nodo('text', { x: centro, y: centro - 4, 'text-anchor': 'middle', class: 'bq-dona-total' }, entero(c.total)));
  svg.append(nodo('text', { x: centro, y: centro + 16, 'text-anchor': 'middle', class: 'bq-dona-unidad' }, 'HL total'));
  const leyenda = crear('ul', 'bq-dona-leyenda');
  for (const k of CONDICIONES) {
    const li = crear('li');
    const m = crear('i', 't1-muestra');
    m.style.setProperty('--c', COLOR[k]);
    const texto = crear('span');
    texto.append(crear('b', undefined, NOMBRE_CONDICION[k]), crear('small', undefined, `${conHl(c[k])} · ${porcentaje(c[k], c.total)}`));
    li.append(m, texto);
    leyenda.append(li);
  }
  const todo = crear('div', 'bq-dona-todo');
  todo.append(svg, leyenda);
  caja.replaceChildren(todo);
}

interface Columna { dia: number; valor: number | null; filas: FilaTip[] }
/** Una columna por día del periodo (los días sin datos quedan vacíos), con su cantidad encima. */
function dibujarDias(caja: HTMLElement, columnas: Columna[], color: string, alto = 210) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!columnas.some(c => c.valor !== null)) { caja.replaceChildren(vacio()); return; }
  const marcas = marcasEje(Math.max(1, ...columnas.map(c => c.valor ?? 0)) * 1.12);
  const max = marcas[marcas.length - 1];
  const IZQ = Math.round(Math.max(...marcas.map(m => anchoTexto(entero(m)))) + 12), DER = 6, ARRIBA = 20;
  const largo = Math.max(60, ancho - IZQ - DER), hueco = largo / columnas.length;
  // Todas las fechas, sin saltarse ninguna: si no caben derechas, van inclinadas (y el eje gana alto para ellas); solo si
  // ni inclinadas caben (un periodo muy largo en una pantalla angosta), se salta las necesarias.
  const anchoEtiqueta = Math.max(...columnas.map(c => anchoTexto(diaCorto(c.dia))));
  const inclinar = anchoEtiqueta + 6 > hueco;
  const ABAJO = inclinar ? Math.round(16 + anchoEtiqueta * 0.77) : 26;
  const grosor = Math.max(3, Math.min(34, hueco * 0.64));
  const yDe = (v: number) => ARRIBA + ((max - v) / max) * alto;
  const svg = nodo('svg', { width: ancho, height: alto + ARRIBA + ABAJO, viewBox: `0 0 ${ancho} ${alto + ARRIBA + ABAJO}`, class: 'bj-svg', role: 'img' });
  svg.setAttribute('aria-label', columnas.filter(c => c.valor !== null).map(c => `${fecha(c.dia)}: ${conHl(c.valor!)}`).join('. '));
  for (const m of marcas) {
    svg.append(nodo('line', { x1: IZQ, x2: ancho - DER, y1: yDe(m), y2: yDe(m), class: m === 0 ? 'bj-base' : 'bj-guia' }));
    svg.append(nodo('text', { x: IZQ - 7, y: yDe(m), 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje' }, entero(m)));
  }
  const saltar = inclinar ? Math.max(1, Math.ceil(14 / hueco)) : 1;
  // La cantidad de cada día encima de su columna; si no caben todas, una sí y otra no.
  const cifras = columnas.every(c => c.valor === null || anchoTexto(entero(c.valor), 10.5) <= hueco + 2) ? 1 : 2;
  columnas.forEach((c, i) => {
    const centro = IZQ + hueco * (i + 0.5);
    const g = nodo('g', { class: 'bj-marca' });
    g.append(nodo('rect', { x: IZQ + hueco * i + 1, y: ARRIBA - 14, width: Math.max(1, hueco - 2), height: alto + 14 + ABAJO - 4, rx: 6, class: 'bj-zona' }));
    if (c.valor !== null) {
      const y = yDe(Math.max(0, c.valor));
      g.append(nodo('rect', { x: centro - grosor / 2, y, width: grosor, height: Math.max(0.5, ARRIBA + alto - y), rx: 3, class: 'bj-barra', style: `--c:${color}` }));
      if (i % cifras === (columnas.length - 1) % cifras) g.append(nodo('text', { x: centro, y: y - 6, 'text-anchor': 'middle', class: 'bj-cifra bj-cifra-col' }, entero(c.valor)));
    }
    if ((columnas.length - 1 - i) % saltar === 0) {
      g.append(inclinar
        ? nodo('text', { x: centro, y: ARRIBA + alto + 12, 'text-anchor': 'end', transform: `rotate(-50 ${centro} ${ARRIBA + alto + 12})`, class: 'bj-eje bj-eje-x' }, diaCorto(c.dia))
        : nodo('text', { x: centro, y: ARRIBA + alto + 16, 'text-anchor': 'middle', class: 'bj-eje bj-eje-x' }, diaCorto(c.dia)));
    }
    g.addEventListener('pointermove', e => mostrarTip(fechaLarga(c.dia), c.valor === null ? [{ nombre: 'Sin datos ese día', valor: '—' }] : c.filas, e.clientX, e.clientY));
    g.addEventListener('pointerleave', ocultarTip);
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

function leyenda(items: { nombre: string; color: string }[]): HTMLElement {
  const ul = crear('ul', 't1-leyenda');
  for (const it of items) {
    const li = crear('li');
    const m = crear('i', 't1-muestra');
    m.style.setProperty('--c', it.color);
    li.append(m, it.nombre);
    ul.append(li);
  }
  return ul;
}

// Cada gráfico se vuelve a dibujar si cambia de ancho.
const dibujos = new Map<HTMLElement, () => void>();
const vigia = new ResizeObserver(entradas => {
  for (const e of entradas) {
    const caja = e.target as HTMLElement;
    const ancho = Math.floor(caja.clientWidth);
    if (String(ancho) !== caja.dataset.ancho) { caja.dataset.ancho = String(ancho); dibujos.get(caja)?.(); }
  }
});
function ponerDibujo(id: string, dibujo: () => void) {
  const caja = porId(id);
  if (!dibujos.has(caja)) vigia.observe(caja);
  dibujos.set(caja, dibujo);
  caja.dataset.ancho = String(Math.floor(caja.clientWidth));
  dibujo();
}

// ---------- Pintar ----------

const tarjetas = [...document.querySelectorAll<HTMLElement>('.bq-kpi')];
/**
 * El cambio frente al día anterior con datos, con el porcentaje. En calidad y bloqueado, más es peor: roja si sube, verde
 * si baja y amarilla si queda en 0,0 % (como las tablas).
 */
function pintarCambio(el: HTMLElement, hoy: number, antes: number | null, diaAntes: number | null) {
  el.className = 'bq-t-cambio';
  if (antes === null || diaAntes === null) { el.textContent = 'Sin día anterior para comparar'; el.removeAttribute('title'); return; }
  const cambio = antes ? (hoy - antes) / antes : hoy ? 1 : 0;
  const sube = cambio >= 0;
  const empeora = cambio > 0;
  const igual = Math.round(Math.abs(cambio) * 1000) === 0; // se ve 0,0 %
  el.classList.add(igual ? 'bq-igual' : empeora ? 'bq-mal' : 'bq-bien');
  const flecha = nodo('svg', { viewBox: '0 0 20 20', class: 'bq-flecha', 'aria-hidden': 'true' });
  flecha.append(nodo('circle', { cx: 10, cy: 10, r: 10, fill: igual ? '#eab308' : empeora ? '#ef4444' : '#22c55e' }), nodo('path', { d: igual ? 'M6 10h8' : sube ? 'M10 15V5.5M6 9.5l4-4 4 4' : 'M10 5v9.5M6 10.5l4 4 4-4', fill: 'none', stroke: '#fff', 'stroke-width': 2.4, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' }));
  const pct = `${(Math.abs(cambio) * 100).toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`;
  el.replaceChildren(flecha, crear('b', undefined, pct), 'vs. día anterior');
  el.title = `Frente al ${fecha(diaAntes)}: ${conHl(antes)}`;
}
function pintarTarjetas(r: ResultadoBloqueos, previo: ResultadoBloqueos | null) {
  const t = r.tarjetas, p = previo?.tarjetas ?? null;
  const hay = t.total > 0;
  porId('bqKpiTotal').textContent = hay ? conHl(t.total) : '—';
  for (const k of CONDICIONES) {
    const id = k.charAt(0).toUpperCase() + k.slice(1);
    const valor = porId(`bqKpi${id}`);
    valor.textContent = hay ? conHl(t[k]) : '—';
    // En amarillo si queda en 0 HL, como el cambio en 0,0 % y las tablas.
    valor.classList.toggle('bq-t-cero', hay && cantidad(t[k]) === cantidad(0));
    // Inventario total y disponible para venta van sin el cambio frente al día anterior.
    if (k !== 'disponible') pintarCambio(porId(`bqKpi${id}Pie`), t[k], p ? p[k] : null, previo?.dia ?? null);
  }
  // Insights clave: la participación de cada condición (como la dona: fecha y CD).
  const d = r.distribucion;
  porId('bqInsDisponible').textContent = d.total ? porcentaje(d.disponible, d.total) : '—';
  porId('bqInsCalidad').textContent = d.total ? porcentaje(d.calidad, d.total) : '—';
  porId('bqInsBloqueado').textContent = d.total ? porcentaje(d.bloqueado, d.total) : '—';
  for (const tarjeta of tarjetas) {
    const elegida = (tarjeta.dataset.condicion || null) === filtro.condicion;
    tarjeta.classList.toggle('bq-kpi-elegida', elegida && filtro.condicion !== null);
    tarjeta.setAttribute('aria-pressed', String(elegida));
  }
}

const tituloCondicion = (c: Condicion) => (c === 'disponible' ? 'disponible para venta' : c === 'calidad' ? 'en calidad' : 'bloqueado');

function pintarGraficos(r: ResultadoBloqueos) {
  const c = filtro.condicion;

  // Inventario por CD: se mueve con todos los filtros; cada barra con su cantidad de HL.
  porId('bqGCdT').textContent = c ? `Inventario ${tituloCondicion(c)} por centro de distribución` : 'Inventario por centro de distribución';
  porId('bqGCdS').textContent = `${plural(r.porCd.length, 'CD', 'CD')} · ${c ? `solo ${CONDICION_SAP[c]}` : 'las tres condiciones de SAP'} · de mayor a menor`;
  ponerDibujo('bqGCd', () => {
    const caja = porId('bqGCd');
    const dibujo = crear('div');
    caja.replaceChildren(leyenda((c ? [c] : CONDICIONES).map(k => ({ nombre: NOMBRE_CONDICION[k], color: COLOR[k] }))), dibujo);
    dibujarBarras(dibujo, r.porCd.map(x => ({
      clave: x.cd, etiqueta: x.cd, titulo: x.cd, total: deCondicion(x, c),
      partes: (c ? [c] : CONDICIONES).map(k => ({ valor: x[k], color: COLOR[k] })),
      filas: filasCantidades(x, c), elegida: filtro.cds.includes(x.cd),
    })), b => alternar('cds', b.clave), undefined, true);
  });

  // Distribución: solo fecha y CD.
  porId('bqGDisS').textContent = 'Participación por condición de SAP · solo le afectan la fecha y el CD';
  ponerDibujo('bqGDis', () => dibujarDona(porId('bqGDis'), r.distribucion));

  // Seguimiento diario: lo bloqueado (o la condición elegida) de los últimos días, con CD y almacén.
  const vista = condicionVista();
  porId('bqGDiaT').textContent = vista === 'bloqueado' ? 'Seguimiento diario de bloqueo' : `Seguimiento diario · ${tituloCondicion(vista)}`;
  const delMes = diasDelMes();
  const desde = delMes?.desde ?? Math.max(filtro.dia - DIAS_SEGUIMIENTO + 1, opciones?.dias[0] ?? filtro.dia), hasta = delMes?.hasta ?? filtro.dia;
  const conDatos = r.diario.length;
  porId('bqGDiaS').textContent = `${NOMBRE_CONDICION[vista]} en HL, ${delMes ? `${nombreMes(mesSeguimiento!).toLocaleLowerCase('es')}: ` : ''}del ${fecha(desde)} al ${fecha(hasta)} · ${plural(conDatos, 'día con datos', 'días con datos')} · le afectan el CD y el almacén`;
  ponerDibujo('bqGDia', () => {
    const porDia = new Map(r.diario.map(d => [d.fecha, d]));
    const columnas: Columna[] = [];
    let anterior: number | null = null;
    for (let d = desde; d <= hasta; d++) {
      const x = porDia.get(d);
      const valor = x ? x[vista] : null;
      const filasTip: FilaTip[] = x ? [
        { nombre: NOMBRE_CONDICION[vista], valor: conHl(x[vista]), color: COLOR[vista], fuerte: true },
        ...(anterior !== null ? [{ nombre: 'Cambio vs. el día anterior con datos', valor: `${x[vista] - anterior >= 0 ? '+' : '−'}${conHl(Math.abs(x[vista] - anterior))}` }] : []),
        ...CONDICIONES.filter(k => k !== vista).map(k => ({ nombre: NOMBRE_CONDICION[k], valor: conHl(x[k]), color: COLOR[k] })),
      ] : [];
      if (valor !== null) anterior = valor;
      columnas.push({ dia: d, valor, filas: filasTip });
    }
    dibujarDias(porId('bqGDia'), columnas, COLOR[vista]);
  });

  // Todos los productos (no solo los 10 primeros), cada uno con su cantidad de HL.
  porId('bqGProT').textContent = vista === 'bloqueado' ? 'Productos bloqueados' : vista === 'calidad' ? 'Productos en calidad' : 'Productos disponibles para venta';
  const totalProductos = r.productos.reduce((s, p) => s + p.valor, 0);
  porId('bqGProS').textContent = r.productos.length ? `Todos: ${plural(r.productos.length, 'SKU', 'SKU')} · ${conHl(totalProductos)} · de mayor a menor` : '';
  ponerDibujo('bqGPro', () => dibujarBarras(porId('bqGPro'), r.productos.map(p => ({
    clave: p.codigo, etiqueta: recortar(p.descripcion || p.codigo, 34), titulo: `${p.codigo} · ${p.descripcion}`, total: p.valor,
    partes: [{ valor: p.valor, color: COLOR[vista] }],
    filas: [...p.porCd.slice(0, 8).map(x => ({ nombre: x.cd, valor: conHl(x.valor) })), ...(p.porCd.length > 8 ? [{ nombre: `y ${p.porCd.length - 8} CD más`, valor: '' }] : []), { nombre: 'Total', valor: conHl(p.valor), fuerte: true }],
  })), undefined, `Ningún producto ${tituloCondicion(vista)} con estos filtros.`));

  // Por tipo de almacén virtual: la condición elegida o, sin condición, calidad + bloqueado.
  porId('bqGAlmS').textContent = `${plural(r.porAlmacen.length, 'tipo de almacén', 'tipos de almacén')} · ${c ? `solo ${CONDICION_SAP[c]}` : 'en calidad + bloqueado'}`;
  ponerDibujo('bqGAlm', () => {
    const caja = porId('bqGAlm');
    const dibujo = crear('div');
    const partes: Condicion[] = c ? [c] : ['calidad', 'bloqueado'];
    caja.replaceChildren(leyenda(partes.map(k => ({ nombre: NOMBRE_CONDICION[k], color: COLOR[k] }))), dibujo);
    dibujarBarras(dibujo, r.porAlmacen.map(a => ({
      clave: a.tipo, etiqueta: nombreTipoAlmacen(a.tipo), titulo: `${nombreTipoAlmacen(a.tipo)} (${finesTipoAlmacen(a.tipo)})`, total: a.valor,
      partes: c ? [{ valor: a.valor, color: COLOR[c] }] : [{ valor: a.calidad, color: COLOR.calidad }, { valor: a.bloqueado, color: COLOR.bloqueado }],
      filas: [
        ...(c ? [{ nombre: NOMBRE_CONDICION[c], valor: conHl(a.valor), color: COLOR[c], fuerte: true }]
          : [{ nombre: 'En calidad', valor: conHl(a.calidad), color: COLOR.calidad }, { nombre: 'Bloqueado', valor: conHl(a.bloqueado), color: COLOR.bloqueado }, { nombre: 'Total', valor: conHl(a.valor), fuerte: true }]),
        ...a.almacenes.slice(0, 6).map(x => ({ nombre: `Alm. ${x.alm}`, valor: conHl(x.valor) })),
        ...(a.almacenes.length > 6 ? [{ nombre: `y ${a.almacenes.length - 6} almacenes más`, valor: '' }] : []),
      ],
      elegida: filtro.almacenes.includes(a.tipo),
    })), b => alternar('almacenes', b.clave), 'Ningún almacén con estos filtros.');
  });
}

// ---------- Detalle con los motivos ----------

const POR_PAGINA = 20;
let paginaDetalle = 0;
const buscar = porId<HTMLInputElement>('bqBuscar');
const notaDetalle = porId('bqDetNota');
/**
 * Lo pueden escribir solo los administradores (modulos.ts avisa con «solo-lectura» y deja el rol en <html data-rol>,
 * por si el aviso llegó antes de que cargara esta página; el servidor también lo exige).
 */
let puedeEscribir = document.documentElement.dataset.rol === 'administrador';
document.addEventListener('solo-lectura', e => { puedeEscribir = !(e as CustomEvent<boolean>).detail; pintarDetalle(); });

let motivos: ListaMotivos = { motivos: {} };
let motivosListos = false;
function celdaMotivo(x: DetalleBloqueo, cual: 'bloqueo' | 'calidad'): HTMLTableCellElement {
  const td = crear('td', 'bq-motivo');
  const cantidad = cual === 'bloqueo' ? x.bloqueado : x.calidad;
  const m = motivos.motivos[x.clave];
  const texto = m?.[cual] ?? '';
  if (m && texto) td.title = `Lo escribió ${m.usuario || 'alguien'}${momentoValido(m.actualizado)}`;
  if (!cantidad && !texto) { td.append(crear('span', 'bq-sin', '—')); return td; }
  if (!puedeEscribir || !motivosListos) { td.append(crear('span', texto ? 'bq-motivo-texto' : 'bq-sin', texto || 'Sin motivo')); return td; }
  // Los dos motivos (bloqueo y calidad) se eligen de la lista; un texto de antes que no esté en ella se conserva como otra opción.
  const lista = crear('select', 'bq-motivo-campo bq-motivo-lista');
  const deLista = causaDeLista(texto);
  lista.append(new Option('Elige el motivo', ''), ...CAUSAS_BLOQUEO.map(c => new Option(c)), ...(texto && !deLista ? [new Option(texto)] : []));
  lista.value = texto ? deLista ?? texto : '';
  lista.setAttribute('aria-label', `Motivo de ${cual === 'bloqueo' ? 'bloqueo' : 'calidad'} de ${x.descripcion} en ${x.cd}`);
  lista.addEventListener('change', () => void guardarMotivo(x, cual, lista));
  td.append(lista);
  return td;
}

function pintarDetalle() {
  const caja = porId('bqDetalle');
  if (!resultado) return;
  const texto = buscar.value.trim().toLocaleLowerCase('es');
  const lista = texto
    ? resultado.detalle.filter(f => {
      const m = motivos.motivos[f.clave];
      // También por la causa de la lista (un motivo escrito antes como «Obsolesencia» sale al buscar «Obsolescencia»).
      const causa = m?.bloqueo ? causaDeLista(m.bloqueo) ?? 'Otros' : '';
      return `${f.codigo} ${f.descripcion} ${f.cd} ${f.almacenes.join(' ')} ${m?.bloqueo ?? ''} ${causa} ${m?.calidad ?? ''}`.toLocaleLowerCase('es').includes(texto);
    })
    : resultado.detalle;
  const conMotivos = resultado.detalle.filter(f => { const m = motivos.motivos[f.clave]; return (f.bloqueado > 0 && m?.bloqueo) || (f.calidad > 0 && m?.calidad); }).length;
  porId('bqDetS').textContent = `${plural(lista.length, 'material', 'materiales')} por CD · de más a menos bloqueado${motivosListos ? ` · ${plural(conMotivos, 'con motivo', 'con motivo')}` : ''}`;
  if (!lista.length) { caja.replaceChildren(vacio(texto ? 'Ningún material coincide con la búsqueda.' : 'Nada en calidad ni bloqueado con estos filtros.')); return; }
  const paginas = Math.ceil(lista.length / POR_PAGINA);
  paginaDetalle = Math.min(paginaDetalle, paginas - 1);
  const tabla = crear('table', 'bj-detalle bq-detalle');
  const cabeza = tabla.createTHead().insertRow();
  for (const [t, num] of [['Material', false], ['Descripción', false], ['CD', false], ['Calidad (HL)', true], ['Bloqueado (HL)', true], ['Motivo de bloqueo', false], ['Motivo de calidad', false]] as const) {
    cabeza.append(crear('th', num ? 'num' : undefined, t));
  }
  const cuerpo = tabla.createTBody();
  for (const f of lista.slice(paginaDetalle * POR_PAGINA, (paginaDetalle + 1) * POR_PAGINA)) {
    const tr = cuerpo.insertRow();
    const material = crear('td', 'bq-codigo', f.codigo);
    if (f.almacenes.length) material.title = `Almacén ${f.almacenes.join(', ')}`;
    tr.append(
      material, crear('td', 'bq-descripcion', f.descripcion), crear('td', undefined, f.cd),
      crear('td', 'num bq-calidad', cantidad(f.calidad)),
      crear('td', `num ${f.bloqueado > 0 ? 'bq-bloqueado' : 'bq-cero'}`, cantidad(f.bloqueado)),
      celdaMotivo(f, 'bloqueo'), celdaMotivo(f, 'calidad'),
    );
  }
  const pie = tabla.createTFoot().insertRow();
  const total = crear('th', undefined, `Total · ${plural(lista.length, 'material', 'materiales')}`);
  total.colSpan = 3;
  pie.append(total, crear('td', 'num', cantidad(lista.reduce((s, f) => s + f.calidad, 0))), crear('td', 'num', cantidad(lista.reduce((s, f) => s + f.bloqueado, 0))), crear('td'), crear('td'));
  const paginacion = crear('div', 'bj-paginas');
  const info = crear('span', undefined, `${entero(paginaDetalle * POR_PAGINA + 1)}–${entero(Math.min(lista.length, (paginaDetalle + 1) * POR_PAGINA))} de ${entero(lista.length)}`);
  const flecha = (etiqueta: string, deshabilitada: boolean, ir: () => void, trazo: string) => {
    const b = crear('button', 't1-flecha');
    b.type = 'button';
    b.setAttribute('aria-label', etiqueta);
    b.disabled = deshabilitada;
    b.append(icono(trazo));
    b.addEventListener('click', () => { ir(); pintarDetalle(); });
    return b;
  };
  paginacion.append(info, flecha('Página anterior', paginaDetalle === 0, () => { paginaDetalle--; }, 'm14.5 6-6 6 6 6'), flecha('Página siguiente', paginaDetalle >= paginas - 1, () => { paginaDetalle++; }, 'm9.5 6 6 6-6 6'));
  const desliza = crear('div', 'bj-detalle-scroll');
  desliza.append(tabla);
  caja.replaceChildren(desliza, paginacion);
}
buscar.addEventListener('input', () => { paginaDetalle = 0; pintarDetalle(); });

function pintarNotaDetalle(error = '') {
  notaDetalle.dataset.tipo = error ? 'error' : '';
  notaDetalle.textContent = error || (!motivosListos ? 'Cargando los motivos…'
    : puedeEscribir ? 'Elige el motivo de bloqueo y el de calidad: se guarda al cambiarlo y lo ve todo el equipo.'
      : 'Los motivos los escriben los administradores.');
}

// Los motivos viven en el servidor como una hoja manual; dos personas pueden escribir a la vez sin pisarse.
const RUTA_HOJAS = '/api/inventario/hojas';
let versionMotivos = 0;
async function traerMotivos(): Promise<{ version: number; lista: ListaMotivos }> {
  const r = await fetch(`${RUTA_HOJAS}?prefijo=${encodeURIComponent(ID_MOTIVOS)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudieron traer los motivos.');
  const hoja = ((cuerpo.hojas ?? []) as { id: string; version: number; datos: unknown }[]).find(x => x.id === ID_MOTIVOS);
  const traida = { version: hoja ? Number(hoja.version) || 0 : 0, lista: leerMotivos(hoja?.datos) };
  // Un pedido que llega tarde no deja una lista más vieja que la que ya se conoce (p. ej. la recién guardada).
  if (traida.version >= versionMotivos) { versionMotivos = traida.version; motivos = traida.lista; }
  return traida;
}
async function cargarMotivos() {
  try {
    await traerMotivos();
    motivosListos = true;
    pintarNotaDetalle();
  } catch (error) {
    pintarNotaDetalle(error instanceof TypeError ? SIN_CONEXION : (error as Error).message);
  }
  pintarDetalle();
  pintarCausas();
}

/** Los guardados, uno detrás de otro (dos casillas seguidas no se pisan). */
let cola: Promise<unknown> = Promise.resolve();
function guardarMotivo(x: DetalleBloqueo, cual: 'bloqueo' | 'calidad', campo: HTMLSelectElement) {
  const texto = campo.value;
  const usuario = porId('userName').textContent?.trim() || 'Sin nombre';
  campo.classList.remove('bq-guardado', 'bq-con-error');
  campo.classList.add('bq-guardando');
  const hacer = async () => {
    for (let intento = 0; ; intento++) {
      const actual = await traerMotivos();
      const nueva = conMotivo(actual.lista, x.clave, cual, texto, usuario, new Date().toISOString());
      if (nueva === actual.lista) return;
      const r = await fetch(`${RUTA_HOJAS}/${encodeURIComponent(ID_MOTIVOS)}`, {
        method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ version: actual.version, datos: nueva }),
      });
      if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
      const cuerpo = await r.json().catch(() => ({}));
      if (r.status === 409 && intento < 3) continue;
      if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar el motivo.');
      versionMotivos = Number(cuerpo.version) || actual.version + 1;
      motivos = nueva;
      return;
    }
  };
  const p = cola.then(hacer).then(() => {
    campo.classList.remove('bq-guardando');
    campo.classList.add('bq-guardado');
    campo.value = motivos.motivos[x.clave]?.[cual] ?? '';
    anuncio.textContent = `Motivo de ${cual === 'bloqueo' ? 'bloqueo' : 'calidad'} guardado: ${x.descripcion} en ${x.cd}.`;
    pintarNotaDetalle();
    pintarCausas();
    setTimeout(() => campo.classList.remove('bq-guardado'), 1800);
  }, (error: unknown) => {
    campo.classList.remove('bq-guardando');
    campo.classList.add('bq-con-error');
    pintarNotaDetalle(`No se guardó el motivo de ${x.descripcion} (${x.cd}): ${error instanceof TypeError ? SIN_CONEXION : (error as Error).message}`);
  });
  cola = p.catch(() => undefined);
}

// ---------- Causas de bloqueo (los motivos de bloqueo del detalle, en HL y por CD) ----------

const COLOR_SIN_MOTIVO = '#94a3b8';
/** Un clic en una causa la busca en el detalle (sin motivo: el detalle completo, para escribirlos) y baja hasta él. */
function verCausa(causa: string) {
  buscar.value = causa === SIN_MOTIVO ? '' : causa;
  paginaDetalle = 0;
  pintarDetalle();
  porId('bqDetT').closest('article')?.scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
}
function pintarCausas() {
  if (!resultado) return;
  pintarTablaMotivos();
  const grafico = porId('bqGCau'), subGrafico = porId('bqGCauS');
  const aviso = filtro.condicion === 'calidad' || filtro.condicion === 'disponible'
    ? `Con la condición ${CONDICION_SAP[filtro.condicion]} no se ve lo bloqueado: elige Bloqueado o todas las condiciones.`
    : !motivosListos ? 'Cargando los motivos…' : '';
  if (aviso) {
    subGrafico.textContent = '';
    ponerDibujo('bqGCau', () => grafico.replaceChildren(vacio(aviso)));
    return;
  }
  const r = causasBloqueo(resultado.detalle, motivos);
  const sin = r.causas.find(c => c.sinMotivo);
  const conCausa = r.causas.length - (sin ? 1 : 0);
  subGrafico.textContent = r.total ? `${fecha(resultado.dia)} · ${plural(conCausa, 'causa', 'causas')} · ${conHl(r.total)} bloqueados · de mayor a menor${sin ? ' (sin motivo al final)' : ''}` : '';
  ponerDibujo('bqGCau', () => dibujarBarras(grafico, r.causas.map(c => ({
    clave: c.causa, etiqueta: recortar(c.causa, 34), titulo: c.causa, total: c.hl,
    partes: [{ valor: c.hl, color: c.sinMotivo ? COLOR_SIN_MOTIVO : COLOR.bloqueado }],
    filas: [
      ...c.porCd.slice(0, 8).map(x => ({ nombre: x.cd, valor: `${conHl(x.hl)} · ${plural(x.skus, 'SKU', 'SKU')}` })),
      ...(c.porCd.length > 8 ? [{ nombre: `y ${c.porCd.length - 8} CD más`, valor: '' }] : []),
      { nombre: 'Total', valor: `${conHl(c.hl)} · ${porcentaje(c.hl, r.total)}`, fuerte: true },
    ],
  })), b => verCausa(b.clave), 'Nada bloqueado con estos filtros.', false,
  b => (b.clave === SIN_MOTIVO ? 'Clic para ir al detalle y elegir los motivos' : 'Clic para ver sus materiales en el detalle')));
}

/** Cómo se ordena la tabla por motivo: por una columna de números (un motivo va por su posición); null: de más a menos bloqueado. */
type ColumnaMotivos = 'calidad' | 'bloqueado' | 'total' | 'sinMotivo' | number;
let ordenMotivos: { columna: ColumnaMotivos; mayorPrimero: boolean } | null = null;
const valorMotivos = (f: FilaMotivos, c: ColumnaMotivos) => (typeof c === 'number' ? f.porCausa[c] : f[c]);
const nombreColumnaMotivos = (c: ColumnaMotivos) => (typeof c === 'number' ? CAUSAS_BLOQUEO[c] : { calidad: 'Calidad', bloqueado: 'Bloqueado', total: 'Total HL', sinMotivo: SIN_MOTIVO }[c]);
/** Primer clic en una columna: de mayor a menor; otro clic en la misma: de menor a mayor, y así. */
function cambiarOrdenMotivos(columna: ColumnaMotivos) {
  const mayorPrimero = ordenMotivos?.columna === columna ? !ordenMotivos.mayorPrimero : true;
  ordenMotivos = { columna, mayorPrimero };
  anuncio.textContent = `Tabla por motivo ordenada por ${nombreColumnaMotivos(columna)}, de ${mayorPrimero ? 'mayor a menor' : 'menor a mayor'}.`;
  pintarTablaMotivos();
  document.querySelector<HTMLButtonElement>(`#bqMotivos button[data-columna="${columna}"]`)?.focus();
}
/** La tabla, como la del Excel: por CD, calidad, bloqueado, total y los HL de cada motivo (lo bloqueado más lo en calidad). */
function pintarTablaMotivos() {
  if (!resultado) return;
  const caja = porId('bqMotivos'), subTabla = porId('bqMotS');
  const aviso = filtro.condicion === 'disponible'
    ? `Con la condición ${CONDICION_SAP.disponible} no se ve lo que está en calidad ni lo bloqueado: elige otra condición.`
    : !motivosListos ? 'Cargando los motivos…' : '';
  if (aviso) { subTabla.textContent = ''; caja.replaceChildren(vacio(aviso)); return; }
  const t = tablaMotivos(resultado.detalle, motivos);
  if (!t.filas.length) { subTabla.textContent = ''; caja.replaceChildren(vacio('Nada en calidad ni bloqueado con estos filtros.')); return; }
  const orden = ordenMotivos;
  subTabla.textContent = `${fecha(resultado.dia)} · ${plural(t.filas.length, 'CD', 'CD')} · ${conHl(t.total.total)} en calidad y bloqueados${t.total.sinMotivo > 0 ? ` · ${conHl(t.total.sinMotivo)} aún sin motivo` : ''} · ${orden ? `por ${nombreColumnaMotivos(orden.columna)}, de ${orden.mayorPrimero ? 'mayor a menor' : 'menor a mayor'}` : 'de más a menos bloqueado'}`;
  const tabla = crear('table', 'bq-vs-tabla bq-motivos-tabla');
  const cabeza = tabla.createTHead();
  const grupos = cabeza.insertRow();
  const cd = crear('th', undefined, 'CD');
  cd.rowSpan = 2;
  const inventario = crear('th', undefined, 'Inventario (HL)');
  inventario.colSpan = 3;
  const porMotivo = crear('th', 'bq-mot-grupo bq-mot-borde', 'HL en calidad y bloqueados por motivo');
  porMotivo.colSpan = CAUSAS_BLOQUEO.length + 1;
  grupos.append(cd, inventario, porMotivo);
  const columnas = cabeza.insertRow();
  // Cada columna de números se ordena con un clic en su encabezado.
  const conOrden = (clase: string, columna: ColumnaMotivos) => {
    const th = crear('th', clase);
    th.scope = 'col';
    botonOrden(th, nombreColumnaMotivos(columna), String(columna), orden?.columna === columna, !!orden?.mayorPrimero, () => cambiarOrdenMotivos(columna));
    return th;
  };
  columnas.append(
    conOrden('num', 'calidad'), conOrden('num', 'bloqueado'), conOrden('num', 'total'),
    ...CAUSAS_BLOQUEO.map((_, i) => conOrden(`num bq-mot-causa${i ? '' : ' bq-mot-borde'}`, i)), conOrden('num bq-mot-sin', 'sinMotivo'),
  );
  const celdas = (f: FilaMotivos) => [
    crear('td', 'num bq-vs-calidad', cantidad(f.calidad)),
    crear('td', `num ${f.bloqueado > 0 ? 'bq-vs-bloqueado' : 'bq-cero'}`, cantidad(f.bloqueado)),
    crear('td', 'num bq-vs-total', cantidad(f.total)),
    ...f.porCausa.map((v, i) => crear('td', `num${v > 0 ? '' : ' bq-cero'}${i ? '' : ' bq-mot-borde'}`, cantidad(v))),
    crear('td', `num bq-mot-sin${f.sinMotivo > 0 ? '' : ' bq-cero'}`, cantidad(f.sinMotivo)),
  ];
  const cuerpo = tabla.createTBody();
  // Ordenadas por la columna elegida; los empates, como vienen (de más a menos bloqueado).
  const filasOrden = orden ? [...t.filas].sort((a, b) => (valorMotivos(b, orden.columna) - valorMotivos(a, orden.columna)) * (orden.mayorPrimero ? 1 : -1)) : t.filas;
  for (const f of filasOrden) cuerpo.insertRow().append(crear('td', 'bq-vs-codigo', f.cd), ...celdas(f));
  tabla.createTFoot().insertRow().append(crear('th', undefined, `Total · ${plural(t.filas.length, 'CD', 'CD')}`), ...celdas(t.total));
  const desliza = crear('div', 'bq-motivos-scroll');
  desliza.append(tabla);
  caja.replaceChildren(desliza);
}

// ---------- Resumen y pintado ----------

// ---------- En calidad y bloqueado frente al día anterior (por CD y por SKU) ----------

let tablasVs: TablasVsAnterior | null = null;
const SKU_POR_PAGINA = 15;
let paginaSku = 0;
const buscarSku = porId<HTMLInputElement>('bqVsBuscar');
/** Entero con su signo («+28», «-338»); con un decimal si es de menos de 1, y «0» si ni así se nota. */
function conSigno(n: number): string {
  const decimales = Math.abs(n) < 1 ? 1 : 0;
  const r = Math.round(n * 10 ** decimales) / 10 ** decimales || 0;
  return `${r > 0 ? '+' : ''}${r.toLocaleString('es-CO', { minimumFractionDigits: r ? decimales : 0, maximumFractionDigits: decimales })}`;
}
/**
 * «Vs día anterior (del total de HL)»: cuántos HL cambió el total (sin porcentaje). Verde si baja, rojo si sube y
 * amarillo si queda en 0 (como el formato condicional del Excel).
 */
function celdaCambio(x: FilaVsAnterior, diaAntes: number | null): HTMLTableCellElement {
  const td = crear('td', 'bq-vs-cambio');
  if (x.antes === null || diaAntes === null) { td.textContent = '—'; td.classList.add('bq-vs-igual'); td.title = 'Sin día anterior para comparar'; return td; }
  const dif = x.total - x.antes;
  td.title = `${fecha(diaAntes)}: ${conHl(x.antes)} · hoy: ${conHl(x.total)} · diferencia: ${conSigno(dif)} HL`;
  const hl = conSigno(dif);
  td.textContent = hl;
  td.classList.add(hl === '0' ? 'bq-vs-cero' : dif < 0 ? 'bq-vs-baja' : 'bq-vs-sube');
  return td;
}
/** Cómo se ordena cada tabla: por una de sus columnas de números, de mayor a menor o de menor a mayor (null: como el Excel). */
type ColumnaVs = 'calidad' | 'bloqueado' | 'total' | 'cambio';
interface OrdenVs { columna: ColumnaVs; mayorPrimero: boolean }
const COLUMNAS_VS: readonly ColumnaVs[] = ['calidad', 'bloqueado', 'total', 'cambio'];
const ordenVs: { cd: OrdenVs | null; sku: OrdenVs | null } = { cd: null, sku: null };
const NOMBRE_COLUMNA_VS: Record<ColumnaVs, string> = { calidad: 'HL en calidad', bloqueado: 'HL bloqueados', total: 'Total HL', cambio: 'Vs día anterior' };
/**
 * El valor con que se ordena una fila. «Vs día anterior»: cuántos HL cambió; sin día anterior no hay con qué ordenar
 * (NaN: va al final).
 */
function valorVs(x: FilaVsAnterior, columna: ColumnaVs): number {
  if (columna !== 'cambio') return x[columna];
  if (x.antes === null) return Number.NaN;
  return x.total - x.antes;
}
/** Las filas en el orden elegido (sin orden, como vienen). Las que no tienen valor, al final; los empates, como vienen. */
function ordenarVs<T extends FilaVsAnterior>(lista: readonly T[], orden: OrdenVs | null): T[] {
  if (!orden) return [...lista];
  const signo = orden.mayorPrimero ? -1 : 1;
  return [...lista].sort((a, b) => {
    const x = valorVs(a, orden.columna), y = valorVs(b, orden.columna);
    if (Number.isNaN(x) || Number.isNaN(y)) return Number(Number.isNaN(x)) - Number(Number.isNaN(y));
    return x === y ? 0 : x < y ? -signo : signo;
  });
}
/** Primer clic en una columna: de mayor a menor; otro clic en la misma: de menor a mayor, y así. */
function cambiarOrdenVs(tabla: 'cd' | 'sku', columna: ColumnaVs) {
  const antes = ordenVs[tabla];
  const mayorPrimero = antes?.columna === columna ? !antes.mayorPrimero : true;
  ordenVs[tabla] = { columna, mayorPrimero };
  anuncio.textContent = `Tabla por ${tabla === 'cd' ? 'CD' : 'SKU'} ordenada por ${NOMBRE_COLUMNA_VS[columna]}, de ${mayorPrimero ? 'mayor a menor' : 'menor a mayor'}.`;
  if (tabla === 'cd') pintarVsCd(); else { paginaSku = 0; pintarVsSku(); }
  document.querySelector<HTMLButtonElement>(`#${tabla === 'cd' ? 'bqVsCd' : 'bqVsSku'} button[data-columna="${columna}"]`)?.focus();
}
/** Pone en el encabezado el botón que ordena su columna (activa: la que manda ahora). */
function botonOrden(th: HTMLTableCellElement, texto: string, columna: string, activa: boolean, mayorPrimero: boolean, alClic: () => void) {
  th.setAttribute('aria-sort', activa ? (mayorPrimero ? 'descending' : 'ascending') : 'none');
  const b = crear('button', `bq-orden${activa ? ' bq-orden-activa' : ''}`);
  b.type = 'button';
  b.dataset.columna = columna;
  b.title = activa && mayorPrimero ? 'Ordenar de menor a mayor' : 'Ordenar de mayor a menor';
  b.append(crear('span', undefined, texto), icono(!activa ? 'm8 9.5 4-4 4 4M8 14.5l4 4 4-4' : mayorPrimero ? 'M12 5v14M6.5 13.5 12 19l5.5-5.5' : 'M12 19V5M6.5 10.5 12 5l5.5 5.5'));
  b.addEventListener('click', alClic);
  th.append(b);
}
/** Una celda de HL que en 0 va en gris (lo en calidad no la usa: va siempre en amarillo, también en 0). */
const celdaHl = (n: number, clase: string) => crear('td', `num ${n > 0 ? clase : 'bq-cero'}`, cantidad(n));
function tablaVs(cual: 'cd' | 'sku', columnas: readonly string[], filasTabla: readonly { primeras: (string | HTMLTableCellElement)[]; x: FilaVsAnterior }[], pie: { texto: string; x: FilaVsAnterior }, diaAntes: number | null) {
  const tabla = crear('table', 'bq-vs-tabla');
  const cabeza = tabla.createTHead().insertRow();
  const fijas = columnas.length - 4;
  const orden = ordenVs[cual];
  columnas.forEach((t, i) => {
    const th = crear('th', i >= fijas && i < columnas.length - 1 ? 'num' : undefined);
    th.scope = 'col';
    cabeza.append(th);
    if (i < fijas) { th.textContent = t; return; }
    // Las columnas de números se ordenan con un clic en su encabezado.
    const columna = COLUMNAS_VS[i - fijas];
    botonOrden(th, t, columna, orden?.columna === columna, !!orden?.mayorPrimero, () => cambiarOrdenVs(cual, columna));
  });
  const cuerpo = tabla.createTBody();
  for (const f of filasTabla) {
    const tr = cuerpo.insertRow();
    for (const p of f.primeras) tr.append(typeof p === 'string' ? crear('td', undefined, p) : p);
    tr.append(crear('td', 'num bq-vs-calidad', cantidad(f.x.calidad)), celdaHl(f.x.bloqueado, 'bq-vs-bloqueado'), crear('td', 'num bq-vs-total', cantidad(f.x.total)), celdaCambio(f.x, diaAntes));
  }
  const tr = tabla.createTFoot().insertRow();
  const total = crear('th', undefined, pie.texto);
  total.colSpan = fijas;
  tr.append(total, crear('td', 'num', cantidad(pie.x.calidad)), crear('td', 'num', cantidad(pie.x.bloqueado)), crear('td', 'num', cantidad(pie.x.total)), celdaCambio(pie.x, diaAntes));
  const desliza = crear('div', 'bq-vs-scroll');
  desliza.append(tabla);
  return desliza;
}
const textoComparacion = (t: TablasVsAnterior) => (t.diaAntes === null ? 'sin día anterior para comparar' : `vs. el ${fecha(t.diaAntes)}`);
function pintarVsCd() {
  const t = tablasVs;
  if (!t) return;
  porId('bqVsCdS').textContent = `${fecha(t.dia)} · ${plural(t.porCd.length, 'CD', 'CD')} · ${textoComparacion(t)}`;
  const caja = porId('bqVsCd');
  if (!t.porCd.length) { caja.replaceChildren(vacio('Nada en calidad ni bloqueado con estos filtros.')); return; }
  caja.replaceChildren(tablaVs(
    'cd', ['CD', 'HL en calidad', 'HL bloqueados', 'Total HL', 'Vs día anterior (del total de HL)'],
    ordenarVs(t.porCd, ordenVs.cd).map(x => ({ primeras: [crear('td', 'bq-vs-codigo', x.cd)], x })),
    { texto: 'Total', x: t.total }, t.diaAntes,
  ));
}
function pintarVsSku() {
  const t = tablasVs;
  if (!t) return;
  const texto = buscarSku.value.trim().toLocaleLowerCase('es');
  const lista = ordenarVs(texto ? t.porSku.filter(x => `${x.codigo} ${x.descripcion}`.toLocaleLowerCase('es').includes(texto)) : t.porSku, ordenVs.sku);
  porId('bqVsSkuS').textContent = `${fecha(t.dia)} · ${plural(lista.length, 'SKU', 'SKU')} · ${textoComparacion(t)}`;
  const caja = porId('bqVsSku');
  caja.classList.add('bq-vs-sku');
  if (!lista.length) { caja.replaceChildren(vacio(texto ? 'Ningún SKU coincide con la búsqueda.' : 'Nada en calidad ni bloqueado con estos filtros.')); return; }
  const paginas = Math.ceil(lista.length / SKU_POR_PAGINA);
  paginaSku = Math.min(paginaSku, paginas - 1);
  const suma = (k: 'calidad' | 'bloqueado') => lista.reduce((s, x) => s + x[k], 0);
  const antes = t.diaAntes === null ? null : lista.reduce((s, x) => s + (x.antes ?? 0), 0);
  const calidad = suma('calidad'), bloqueado = suma('bloqueado');
  const totalLista: FilaVsAnterior = texto
    ? { calidad, bloqueado, total: calidad + bloqueado, antes, cambio: antes ? (calidad + bloqueado - antes) / antes : null }
    : t.total;
  const tabla = tablaVs(
    'sku', ['SKU', 'Descripción SKU', 'HL en calidad', 'HL bloqueados', 'Total HL', 'Vs día anterior (del total de HL)'],
    lista.slice(paginaSku * SKU_POR_PAGINA, (paginaSku + 1) * SKU_POR_PAGINA).map(x => ({ primeras: [crear('td', 'bq-vs-codigo', x.codigo), x.descripcion], x })),
    { texto: `Total · ${plural(lista.length, 'SKU', 'SKU')}`, x: totalLista }, t.diaAntes,
  );
  const paginacion = crear('div', 'bj-paginas');
  const info = crear('span', undefined, `${entero(paginaSku * SKU_POR_PAGINA + 1)}–${entero(Math.min(lista.length, (paginaSku + 1) * SKU_POR_PAGINA))} de ${entero(lista.length)}`);
  const flecha = (etiqueta: string, deshabilitada: boolean, ir: () => void, trazo: string) => {
    const b = crear('button', 't1-flecha');
    b.type = 'button';
    b.setAttribute('aria-label', etiqueta);
    b.disabled = deshabilitada;
    b.append(icono(trazo));
    b.addEventListener('click', () => { ir(); pintarVsSku(); });
    return b;
  };
  paginacion.append(info, flecha('Página anterior de SKU', paginaSku === 0, () => { paginaSku--; }, 'm14.5 6-6 6 6 6'), flecha('Página siguiente de SKU', paginaSku >= paginas - 1, () => { paginaSku++; }, 'm9.5 6 6 6-6 6'));
  caja.replaceChildren(tabla, paginacion);
}
buscarSku.addEventListener('input', () => { paginaSku = 0; pintarVsSku(); });

// ---------- Bloqueado total por CD y fecha (como la tabla dinámica «Bloqueado Total» del Excel) ----------

let porFecha: TablaPorFecha | null = null;
/**
 * El orden de la tabla por fecha: por la columna de un día o por el Total general; null: como el Excel (de mayor a menor
 * por el Total general).
 */
let ordenFechas: { dia: number | 'total'; mayorPrimero: boolean } | null = null;
const suma = (v: readonly number[]) => v.reduce((s, x) => s + x, 0);
/** «16-sep», como los encabezados del Excel. */
const diaMes = (dia: number) => { const f = fechaDeDia(dia); return `${f.getUTCDate()}-${MES_CORTO[f.getUTCMonth()]}`; };
/** Para comparar con el día anterior sin el ruido de los decimales de las sumas. */
const milesimas = (n: number) => Math.round(n * 1000);
/** Lo que se ve en la celda, para comparar con el día anterior: 0 («-»), «<1» o el entero. */
const aLaVista = (n: number) => (milesimas(n) <= 0 ? 0 : n < 0.5 ? 0.5 : Math.round(n));
/**
 * Una celda frente al día anterior (más es peor): roja si sube, amarilla si se mantiene y verde si baja; el primer día
 * va sin color. En cero sale «-».
 */
function celdaFecha(v: number, antes: number | null, dia: number, diaAntes: number | null): HTMLTableCellElement {
  const hoy = aLaVista(v);
  const td = crear('td', `num${hoy ? '' : ' bq-fechas-cero'}`, hoy ? cantidad(v) : '-');
  const texto = (n: number) => (aLaVista(n) ? conHl(n) : 'en cero');
  td.title = `${fecha(dia)}: ${texto(v)}`;
  if (antes !== null && diaAntes !== null) {
    const ayer = aLaVista(antes);
    td.classList.add(hoy > ayer ? 'bq-vs-sube' : hoy < ayer ? 'bq-vs-baja' : 'bq-vs-cero');
    td.title += ` · ${fecha(diaAntes)}: ${texto(antes)}`;
  }
  return td;
}
/** Primer clic en un día (o en el Total general): de mayor a menor; otro clic en el mismo: de menor a mayor, y así. */
function cambiarOrdenFechas(dia: number | 'total') {
  const mayorPrimero = ordenFechas?.dia === dia ? !ordenFechas.mayorPrimero : true;
  ordenFechas = { dia, mayorPrimero };
  anuncio.textContent = `Tabla por fecha ordenada por ${dia === 'total' ? 'el Total general' : `el ${fecha(dia)}`}, de ${mayorPrimero ? 'mayor a menor' : 'menor a mayor'}.`;
  pintarFechas();
  document.querySelector<HTMLButtonElement>(`#bqFechas button[data-columna="${dia}"]`)?.focus();
}
function pintarFechas() {
  const t = porFecha;
  if (!t) return;
  const caja = porId('bqFechas'), sub = porId('bqFechasS');
  const rango = t.dias.length ? `del ${fecha(t.dias[0])} al ${fecha(t.dias[t.dias.length - 1])}` : '';
  if (!t.filas.length) { sub.textContent = rango; caja.replaceChildren(vacio('Nada en calidad ni bloqueado con estos filtros.')); return; }
  const orden = ordenFechas && (ordenFechas.dia === 'total' || t.dias.includes(ordenFechas.dia)) ? ordenFechas : null;
  const porQue = orden ? `por ${orden.dia === 'total' ? 'el Total general' : `el ${diaMes(orden.dia)}`}, de ${orden.mayorPrimero ? 'mayor a menor' : 'menor a mayor'}` : 'de mayor a menor por el Total general';
  sub.textContent = `HL en calidad + bloqueados · ${rango} · ${plural(t.filas.length, 'CD', 'CD')} · ${porQue}`;
  const tabla = crear('table', 'bq-vs-tabla bq-fechas-tabla');
  const cabeza = tabla.createTHead().insertRow();
  const cd = crear('th', undefined, 'CD');
  cd.scope = 'col';
  cabeza.append(cd);
  for (const d of t.dias) {
    // Cada día se ordena con un clic en su encabezado.
    const th = crear('th', 'num');
    th.scope = 'col';
    botonOrden(th, diaMes(d), String(d), orden?.dia === d, !!orden?.mayorPrimero, () => cambiarOrdenFechas(d));
    cabeza.append(th);
  }
  // Total general: la suma de los días de cada CD (como la columna del total en la tabla dinámica), sin color.
  const thTotal = crear('th', 'num bq-fechas-total');
  thTotal.scope = 'col';
  botonOrden(thTotal, 'Total general', 'total', orden?.dia === 'total', !!orden?.mayorPrimero, () => cambiarOrdenFechas('total'));
  cabeza.append(thTotal);
  const celdaTotal = (valores: readonly number[]) => {
    const n = suma(valores);
    const td = crear('td', 'num bq-fechas-total', aLaVista(n) ? cantidad(n) : '-');
    td.title = `Total general ${rango}: ${conHl(n)}`;
    return td;
  };
  const celdas = (valores: readonly number[]) => [...valores.map((v, i) => celdaFecha(v, i ? valores[i - 1] : null, t.dias[i], i ? t.dias[i - 1] : null)), celdaTotal(valores)];
  const valor = (f: { valores: readonly number[] }) => (orden?.dia === 'total' ? suma(f.valores) : f.valores[t.dias.indexOf(orden?.dia as number)]);
  // Ordenadas por la columna elegida; los empates, como vienen.
  const lista = orden ? [...t.filas].sort((a, b) => (valor(b) - valor(a)) * (orden.mayorPrimero ? 1 : -1)) : t.filas;
  const cuerpo = tabla.createTBody();
  for (const f of lista) cuerpo.insertRow().append(crear('td', 'bq-vs-codigo', f.cd), ...celdas(f.valores));
  tabla.createTFoot().insertRow().append(crear('th', undefined, 'Total general'), ...celdas(t.total));
  const desliza = crear('div', 'bq-vs-scroll');
  desliza.append(tabla);
  caja.replaceChildren(desliza);
}

function textoCds() {
  if (!filtro.cds.length) return `${plural(opciones?.cds.length ?? 0, 'CD', 'CD')} (sin plantas)`;
  return filtro.cds.length === 1 ? filtro.cds[0] : `${filtro.cds.length} CD`;
}
function pintarResumen(r: ResultadoBloqueos) {
  const partes = [fechaLarga(filtro.dia), textoCds()];
  if (filtro.almacenes.length) partes.push(filtro.almacenes.length === 1 ? `almacén ${nombreTipoAlmacen(filtro.almacenes[0])}` : `${filtro.almacenes.length} tipos de almacén`);
  if (filtro.skus.length) partes.push(filtro.skus.length === 1 ? `SKU ${filtro.skus[0]}` : `${filtro.skus.length} SKU`);
  partes.push(r.tarjetas.total ? `bloqueado ${conHl(r.tarjetas.bloqueado)} (${porcentaje(r.tarjetas.bloqueado, r.tarjetas.total)}) · en calidad ${conHl(r.tarjetas.calidad)}` : 'sin inventario');
  if (filtro.condicion) partes.push(`condición: ${CONDICION_SAP[filtro.condicion]}`);
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = partes.join(' · ');
}

function pintar() {
  if (!filas) return;
  resultado = calcularBloqueos(filas, { ...filtro, seguimiento: diasDelMes() ?? undefined });
  // El día anterior con datos, para el cambio de las tarjetas.
  const dias = opciones?.dias ?? [];
  const i = dias.indexOf(filtro.dia);
  const previo = i > 0 ? calcularBloqueos(filas, { ...filtro, dia: dias[i - 1] }) : null;
  tablasVs = tablasVsAnterior(filas, filtro, i > 0 ? dias[i - 1] : null);
  // La tabla por fecha: los días con datos de los últimos DIAS_POR_FECHA días hasta la fecha de corte.
  porFecha = tablaPorFecha(filas, filtro, dias.filter(d => d > filtro.dia - DIAS_POR_FECHA && d <= filtro.dia));
  pintarFechas();
  paginaSku = 0;
  pintarVsCd();
  pintarVsSku();
  pintarResumen(resultado);
  pintarTarjetas(resultado, previo);
  pintarGraficos(resultado);
  paginaDetalle = 0;
  pintarDetalle();
  pintarCausas();
}
let temporizador = 0;
function recalcular(espera = 80) {
  document.body.classList.add('t1-calculando');
  clearTimeout(temporizador);
  temporizador = window.setTimeout(() => {
    try { pintar(); } finally { document.body.classList.remove('t1-calculando'); }
  }, espera);
}

// ---------- Filtros ----------

type Lista = 'cds' | 'almacenes' | 'skus';
/** Lista desplegable con casillas (CD, almacén y SKU); la de SKU, con un buscador arriba. */
function crearMulti(id: string, etiquetaId: string, cual: Lista, todosTexto: string, conBuscador = false) {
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
  const buscador = crear('input', 't1-multi-buscar');
  buscador.type = 'search';
  buscador.placeholder = 'Buscar código o descripción…';
  buscador.setAttribute('aria-label', 'Buscar un SKU en la lista');
  const filtrar = () => {
    const q = buscador.value.trim().toLocaleLowerCase('es');
    for (const et of lista.children) (et as HTMLElement).hidden = !!q && !(et.textContent ?? '').toLocaleLowerCase('es').includes(q);
  };
  buscador.addEventListener('input', filtrar);
  panel.append(...(conBuscador ? [buscador] : []), todos, lista);
  raiz.append(boton, panel);
  const abrir = (si: boolean) => {
    panel.hidden = !si;
    boton.setAttribute('aria-expanded', String(si));
    if (si) panel.querySelector<HTMLElement>('input, button')?.focus();
  };
  boton.addEventListener('click', () => abrir(panel.hidden !== false));
  todos.addEventListener('click', () => { filtro[cual] = []; pintarFiltros(); recalcular(); });
  panel.addEventListener('keydown', e => { if (e.key === 'Escape') { abrir(false); boton.focus(); } });
  lista.addEventListener('change', e => {
    const casilla = e.target as HTMLInputElement;
    const elegidos = filtro[cual];
    const i = elegidos.indexOf(casilla.value);
    if (casilla.checked && i < 0) elegidos.push(casilla.value);
    if (!casilla.checked && i >= 0) elegidos.splice(i, 1);
    elegidos.sort(porTexto);
    pintarFiltros();
    recalcular();
  });
  document.addEventListener('pointerdown', e => { if (!panel.hidden && !raiz.contains(e.target as Node)) abrir(false); });
  return { boton, valor, lista, filtrar };
}
const multiCds = crearMulti('bqMultiCds', 'bqCdsEt', 'cds', 'Todos (sin plantas)');
const multiAlms = crearMulti('bqMultiAlms', 'bqAlmsEt', 'almacenes', 'Todos los almacenes');
const multiSkus = crearMulti('bqMultiSkus', 'bqSkusEt', 'skus', 'Todos los SKU', true);
/** La descripción de un SKU (para la lista y los filtros aplicados). */
const descripcionSku = (codigo: string) => opciones?.skus.find(s => s.codigo === codigo)?.descripcion ?? '';

function llenarMultis() {
  if (!opciones) return;
  const casilla = (valor: string, texto: string, elegido: boolean, detalle?: string) => {
    const et = crear('label', 't1-casilla');
    const c = crear('input');
    c.type = 'checkbox';
    c.value = valor;
    c.checked = elegido;
    const t = crear('span', undefined, texto);
    if (detalle) t.append(crear('small', undefined, detalle));
    et.append(c, t);
    return et;
  };
  multiCds.lista.classList.toggle('t1-multi-lista-2', opciones.cds.length + opciones.plantas.length > 8);
  multiCds.lista.replaceChildren(
    ...opciones.cds.map(cd => casilla(cd, cd, filtro.cds.includes(cd))),
    ...opciones.plantas.map(cd => casilla(cd, cd, filtro.cds.includes(cd), 'planta')),
  );
  multiAlms.lista.classList.toggle('t1-multi-lista-2', opciones.almacenes.length > 8);
  multiAlms.lista.replaceChildren(...opciones.almacenes.map(t => casilla(t, nombreTipoAlmacen(t), filtro.almacenes.includes(t), finesTipoAlmacen(t))));
  // SKU: los elegidos arriba; al marcar uno, el buscador sigue filtrando y la casilla queda enfocada.
  const enfocado = multiSkus.lista.contains(document.activeElement) && document.activeElement instanceof HTMLInputElement ? document.activeElement.value : null;
  const elegidos = new Set(filtro.skus);
  multiSkus.lista.replaceChildren(...[...opciones.skus.filter(s => elegidos.has(s.codigo)), ...opciones.skus.filter(s => !elegidos.has(s.codigo))]
    .map(s => casilla(s.codigo, s.codigo, elegidos.has(s.codigo), s.descripcion)));
  multiSkus.filtrar();
  if (enfocado !== null) [...multiSkus.lista.querySelectorAll('input')].find(i => i.value === enfocado)?.focus();
  const texto = (elegidos: string[], todos: string, nombre = (v: string) => v) => (!elegidos.length ? todos : elegidos.length === 1 ? nombre(elegidos[0]) : `${elegidos.length} elegidos`);
  multiCds.valor.textContent = texto(filtro.cds, 'Todos los CD');
  multiAlms.valor.textContent = texto(filtro.almacenes, 'Todos', nombreTipoAlmacen);
  multiSkus.valor.textContent = texto(filtro.skus, 'Todos los SKU');
  multiCds.boton.classList.toggle('t1-con-valor', filtro.cds.length > 0);
  multiAlms.boton.classList.toggle('t1-con-valor', filtro.almacenes.length > 0);
  multiSkus.boton.classList.toggle('t1-con-valor', filtro.skus.length > 0);
}

/** Pone o quita un CD, un almacén o un SKU del filtro (también desde un clic en una barra). */
function alternar(cual: Lista, valor: string) {
  const elegidos = filtro[cual];
  const i = elegidos.indexOf(valor);
  if (i >= 0) elegidos.splice(i, 1); else elegidos.push(valor);
  elegidos.sort(porTexto);
  const nombre = cual === 'cds' ? `CD ${valor}` : cual === 'skus' ? `SKU ${valor}` : `almacén ${nombreTipoAlmacen(valor)}`;
  anuncio.textContent = i >= 0 ? `Se quitó el filtro ${nombre}.` : `Filtro aplicado: ${nombre}.`;
  pintarFiltros();
  recalcular();
}
function ponerCondicion(condicion: Condicion | null) {
  filtro.condicion = condicion;
  anuncio.textContent = condicion ? `Condición aplicada: ${CONDICION_SAP[condicion]}.` : 'Se quitó el filtro de condición.';
  pintarFiltros();
  recalcular();
}

/** El día con datos más cercano (hacia atrás; si no hay, hacia adelante). */
function diaConDatos(dia: number): number {
  const dias = opciones?.dias ?? [];
  let elegido = dias[0] ?? dia;
  for (const d of dias) { if (d <= dia) elegido = d; else break; }
  return elegido;
}

function pintarFiltros() {
  if (!opciones || !opciones.dias.length) return;
  campoFecha.value = isoDeDia(filtro.dia);
  campoFecha.min = isoDeDia(opciones.dias[0]);
  campoFecha.max = isoDeDia(opciones.dias[opciones.dias.length - 1]);
  campoCondicion.value = filtro.condicion ?? '';
  // Los meses con datos, del más reciente al más viejo.
  const meses = [...new Set(opciones.dias.map(mesDeDia))].sort().reverse();
  if (mesSeguimiento && !meses.includes(mesSeguimiento)) mesSeguimiento = null;
  campoMes.replaceChildren(new Option('Últimos 31 días', ''), ...meses.map(m => new Option(nombreMes(m), m)));
  campoMes.value = mesSeguimiento ?? '';
  campoMes.classList.toggle('t1-con-valor', mesSeguimiento !== null);
  llenarMultis();
  // Filtros aplicados, cada uno con su botón para quitarlo.
  const lista = porId('bqActivos');
  const activos: [() => void, string][] = [
    ...filtro.cds.map(v => [() => alternar('cds', v), `CD: ${v}`] as [() => void, string]),
    ...filtro.almacenes.map(v => [() => alternar('almacenes', v), `Almacén: ${nombreTipoAlmacen(v)}`] as [() => void, string]),
    ...filtro.skus.map(v => { const d = descripcionSku(v); return [() => alternar('skus', v), `SKU: ${v}${d ? ` · ${recortar(d, 30)}` : ''}`] as [() => void, string]; }),
    ...(filtro.condicion ? [[() => ponerCondicion(null), `Condición: ${CONDICION_SAP[filtro.condicion]}`] as [() => void, string]] : []),
    ...(mesSeguimiento ? [[() => ponerMes(null), `Seguimiento: ${nombreMes(mesSeguimiento)}`] as [() => void, string]] : []),
  ];
  lista.hidden = !activos.length;
  lista.replaceChildren(...activos.map(([quitar, texto]) => {
    const li = crear('li');
    const b = crear('button', 't1-activo');
    b.type = 'button';
    b.setAttribute('aria-label', `Quitar filtro ${texto}`);
    b.append(crear('span', undefined, texto), icono('M7 7l10 10M17 7 7 17'));
    b.addEventListener('click', () => { quitar(); porId<HTMLButtonElement>('bqLimpiar').focus(); });
    li.append(b);
    return li;
  }));
}

campoFecha.addEventListener('change', () => {
  if (!campoFecha.value || !opciones?.dias.length) return;
  const pedido = diaDeIso(campoFecha.value);
  filtro.dia = diaConDatos(pedido);
  diaPorDefecto = false;
  anuncio.textContent = filtro.dia === pedido ? `Fecha de corte: ${fecha(filtro.dia)}.` : `El ${fecha(pedido)} no tiene datos: se muestra el ${fecha(filtro.dia)}.`;
  pintarFiltros();
  recalcular();
});
campoCondicion.addEventListener('change', () => ponerCondicion((campoCondicion.value || null) as Condicion | null));
/** El mes del seguimiento diario: solo mueve esa gráfica. */
function ponerMes(mes: string | null) {
  mesSeguimiento = mes;
  anuncio.textContent = mes ? `Seguimiento diario de ${nombreMes(mes)}.` : 'Seguimiento diario de los últimos 31 días.';
  pintarFiltros();
  recalcular();
}
campoMes.addEventListener('change', () => ponerMes(campoMes.value || null));
// Las tarjetas también filtran por su condición (la del total quita el filtro).
for (const tarjeta of tarjetas) {
  tarjeta.tabIndex = 0;
  tarjeta.setAttribute('role', 'button');
  const elegir = () => {
    const c = (tarjeta.dataset.condicion || null) as Condicion | null;
    ponerCondicion(c === filtro.condicion ? null : c);
  };
  tarjeta.addEventListener('click', elegir);
  tarjeta.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); elegir(); } });
}
porId('bqLimpiar').addEventListener('click', () => {
  filtro.cds = [];
  filtro.almacenes = [ALMACEN_POR_DEFECTO];
  filtro.skus = [];
  filtro.condicion = null;
  mesSeguimiento = null;
  if (opciones?.dias.length) filtro.dia = opciones.dias[opciones.dias.length - 1];
  diaPorDefecto = true;
  anuncio.textContent = 'Se quitaron los filtros (el almacén vuelve a Producto).';
  pintarFiltros();
  recalcular();
});

// ---------- Carga de datos ----------

/** «el 22/12/2026, 8:30 a. m.» si la fecha se puede leer. */
const momentoValido = (texto: string) => { const m = new Date(texto); return Number.isNaN(m.getTime()) ? '' : ` el ${formatoMomento.format(m)}`; };
const rango = (c: CargaInventario) => c.desde === c.hasta ? `del ${fecha(diaDeIso(c.desde))}` : `del ${fecha(diaDeIso(c.desde))} al ${fecha(diaDeIso(c.hasta))}`;
const ultima = (c: CargaInventario) => `${c.archivo}, subido por ${c.usuario_nombre || 'sin nombre'}${momentoValido(c.creado_en)}`;
function pintarCarga() {
  const c = carga, p = cargaPropia;
  porId('bqHeroDatos').textContent = [
    p ? `ZEXI de este módulo: ${rango(p)} · último: ${ultima(p)}` : '',
    c ? `Inventario de Service Level: ${rango(c)}${p ? '' : ` · última carga: ${ultima(c)}`}` : '',
  ].filter(Boolean).join(' · ') || 'Sin inventario guardado: usa «Cargar ZEXI».';
}

function mostrarVacio(sinDatos: boolean) {
  porId('bqVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('.bq-kpis')!.hidden = sinDatos;
  porId('bqVs').hidden = sinDatos;
  document.querySelector<HTMLElement>('#bqFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const estados = await consultarEstados();
      carga = estados.inventario;
      cargaPropia = estados.bloqueados;
      pintarCarga();
      if (!carga && !cargaPropia) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay inventario: súbelo con «Cargar ZEXI».';
        return;
      }
      resumenTexto.textContent = `Cargando ${plural((carga?.filas ?? 0) + (cargaPropia?.filas ?? 0), 'registro', 'registros')} del inventario…`;
      const [general, propio] = await Promise.all([carga ? pedirDatos(carga) : null, cargaPropia ? pedirBloqueados(cargaPropia) : null]);
      // Los días del ZEXI subido aquí reemplazan los del inventario general (solo en este módulo).
      const diasPropios = new Set(propio?.fecha ?? []);
      filas = [...(general ? filasBloqueos(general).filter(f => !diasPropios.has(f.fecha)) : []), ...(propio ? filasBloqueos(propio) : [])]
        .sort((a, b) => a.fecha - b.fecha);
      opciones = opcionesBloqueos(filas);
      if (!opciones.dias.length) { mostrarVacio(true); return; }
      filtro.cds = filtro.cds.filter(v => opciones!.cds.includes(v) || opciones!.plantas.includes(v));
      filtro.almacenes = filtro.almacenes.filter(v => opciones!.almacenes.includes(v));
      const hay = new Set(opciones.skus.map(s => s.codigo));
      filtro.skus = filtro.skus.filter(v => hay.has(v));
      filtro.dia = diaPorDefecto || !filtro.dia ? opciones.dias[opciones.dias.length - 1] : diaConDatos(filtro.dia);
      mostrarVacio(false);
      pintarFiltros();
      recalcular(0);
    } catch (error) {
      resumenTexto.dataset.tipo = 'error';
      resumenTexto.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    } finally {
      document.body.classList.remove('t1-cargando');
      cargando = null;
    }
  })();
  return cargando;
}

/** Si alguien sube inventario nuevo o escribe motivos mientras la página está abierta, se traen sin recargar. */
async function revisarCambios() {
  if (cargando || document.hidden) return;
  try {
    const estados = await consultarEstados();
    const cambio = (estados.inventario?.creado_en ?? null) !== (carga?.creado_en ?? null) || (estados.bloqueados?.creado_en ?? null) !== (cargaPropia?.creado_en ?? null);
    if (cambio && !cargando) await cargar();
    if (!document.querySelector('.bq-motivo-campo:focus, .bq-guardando')) await cargarMotivos();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCambios(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCambios(); });

// ---------- Cargar ZEXI (solo para este módulo) ----------

const botonZexi = porId<HTMLButtonElement>('bqCargarZexi');
const archivoZexi = porId<HTMLInputElement>('bqArchivoZexi');
let subiendoZexi = false;
let ocultarAviso = 0;
botonZexi.addEventListener('click', () => { if (!subiendoZexi) archivoZexi.click(); });
archivoZexi.addEventListener('change', async () => {
  const file = archivoZexi.files?.[0];
  archivoZexi.value = '';
  if (!file || subiendoZexi) return;
  subiendoZexi = true;
  botonZexi.disabled = true;
  porId('bqCargarZexiTexto').textContent = 'Cargando…';
  // El avance y el resultado van bajo el botón (el resumen de los filtros se vuelve a pintar con los datos nuevos).
  const aviso = porId('bqZexiAviso');
  clearTimeout(ocultarAviso);
  const avisar = (texto: string, tipo = '') => { aviso.hidden = false; aviso.dataset.tipo = tipo; aviso.textContent = texto; };
  let fin: { texto: string; tipo: string } | null = null;
  try {
    fin = await cargarZexi(file, texto => avisar(texto));
  } catch (error) {
    fin = { texto: `No se cargó ${file.name}: ${error instanceof TypeError ? SIN_CONEXION : (error as Error).message}`, tipo: 'error' };
  } finally {
    subiendoZexi = false;
    botonZexi.disabled = false;
    porId('bqCargarZexiTexto').textContent = 'Cargar ZEXI';
  }
  if (!fin) return;
  // Con un ZEXI nuevo se muestra su día (el más reciente).
  if (fin.tipo === 'ok') diaPorDefecto = true;
  avisar(fin.texto, fin.tipo);
  await cargar();
  if (fin.tipo !== 'error') ocultarAviso = window.setTimeout(() => { aviso.hidden = true; }, 20_000);
});

pintarNotaDetalle();
void cargar().then(() => cargarMotivos());

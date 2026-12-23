// Envío de estibas certificadas (Warehouse → /estibas-certificadas): las estibas que los CD envían certificadas a las
// plantas, registradas con «Registrar envío» (las preguntas del Forms «ENVIO SIDER CERTIFICADOS / REGIONAL NORTE») o
// varias a la vez con «Subir plantilla» (la de «Descargar plantilla», o el Excel del Forms); si queda un Excel del Forms
// cargado antes, se suma. Como el Excel del equipo: primero el cuadro del mes por CD y planta (Meta MTD, Real
// MTD, %, % General), las metas (Meta FM; las cambian los administradores, hoja manual «certificadas:metas») y el
// tablero: por día, destinos, por referencia, por CD, por mes y el detalle. Los cálculos: src/shared/certificadas.ts.
// Misma familia visual que Bajas (t1.css, bajas.css) y Productos bloqueados (bloqueados.css).
import * as XLSX from 'xlsx';
import { porId } from './dom';
import { SIN_CONEXION, crear, fecha, fechaLarga, formatoMomento, nombreMes, plural, porTexto } from './inventario-comun';
import {
  COLUMNAS_PLANTILLA, DIAS_META, ID_METAS, PLANTAS_CUADRO, calcularCertificadas, conMeta, filasCertificadas, filasDeFormulario, leerMetas,
  leerPlantillaCertificadas, opcionesCertificadas, sinRepetidos,
} from '../shared/certificadas';
import type { CeldaCuadro, ColumnasCertificadas, FilaCertificada, FilaCuadro, ListaMetas, OpcionesCertificadas, PlantaCuadro, ResultadoCertificadas } from '../shared/certificadas';
import { MESES, diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';
import { CDS_REGIONAL_NORTE, DESTINOS_CERTIFICADAS, REFERENCIAS_CERTIFICADAS, buscarFormulario, normalizarValor, preguntasDe } from '../shared/formularios';

const SVG = 'http://www.w3.org/2000/svg';

// ---------- Formatos ----------

const entero = (n: number) => Math.round(n).toLocaleString('es-CO');
const pctEntero = (p: number | null) => (p === null ? '' : `${Math.round(p * 100).toLocaleString('es-CO')}%`);
const porcentaje = (parte: number, total: number) => (total ? `${(parte / total * 100).toLocaleString('es-CO', { maximumFractionDigits: 0 })} %` : '0 %');
const MES_CORTO = MESES.map(m => m.slice(0, 3));
const mayuscula = (t: string) => t.charAt(0).toUpperCase() + t.slice(1);
const diaCorto = (dia: number) => { const f = fechaDeDia(dia); return `${f.getUTCDate()} ${MES_CORTO[f.getUTCMonth()]}`; };
const mesCorto = (mes: string) => mayuscula(MES_CORTO[Number(mes.slice(5, 7)) - 1]);
const mesDeDia = (dia: number) => isoDeDia(dia).slice(0, 7);
function finDeMes(mes: string): number {
  const [a, m] = mes.split('-').map(Number);
  return diaDeIso(`${mes}-01`) + new Date(Date.UTC(a, m, 0)).getUTCDate() - 1;
}
const primerDiaMes = (dia: number) => diaDeIso(`${mesDeDia(dia)}-01`);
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

// ---------- Colores (uno por planta, en todos los gráficos) ----------

const COLOR_DESTINO: Record<string, string> = { 'Planta Barranquilla': '#3b82f6', 'Planta Palmar': '#f59e0b', 'Planta Itagüí': '#22c55e' };
const OTROS = ['#a855f7', '#ec4899', '#14b8a6', '#94a3b8'];
const colorDestino = (d: string) => COLOR_DESTINO[d] ?? OTROS[Math.abs([...d].reduce((s, c) => s + c.charCodeAt(0), 0)) % OTROS.length];
const COLOR_ESTIBAS = '#c99700';
/** Como el tablero del Excel: la línea por día en amarillo y las barras de referencia y de CD en gris. */
const COLOR_LINEA = '#f2be00';
const COLOR_GRIS = '#a3a3a3';

// ---------- Estado ----------

interface Filtro { desde: number; hasta: number; cds: string[]; destinos: string[]; referencias: string[] }
interface Carga { archivo: string; filas: number; desde: string; hasta: string; usuario_nombre: string | null; creado_en: string; cargas?: number }
let filas: FilaCertificada[] | null = null;
let opciones: OpcionesCertificadas | null = null;
let carga: Carga | null = null;
let resultado: ResultadoCertificadas | null = null;
let metas: ListaMetas = leerMetas(null);
let versionMetas = 0;
let metasListas = false;
const filtro: Filtro = { desde: 0, hasta: 0, cds: [], destinos: [], referencias: [] };
let rangoPorDefecto = true;
let cargando: Promise<void> | null = null;
/**
 * Solo los administradores cambian datos (modulos.ts avisa con «solo-lectura» y deja el rol en <html data-rol>, por si
 * el aviso llegó antes de que cargara esta página; el servidor también lo exige).
 */
let puedeEscribir = document.documentElement.dataset.rol === 'administrador';

const anuncio = porId('ceAnuncio');
const resumenTexto = porId('ceResumen');
const tablero = porId('ceTablero');
const campoDesde = porId<HTMLInputElement>('ceDesde');
const campoHasta = porId<HTMLInputElement>('ceHasta');
const campoMes = porId<HTMLSelectElement>('ceMes');

// ---------- Ventanita de detalle ----------

const tip = porId('ceTip');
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
const filasDestinos = (porDestino: Record<string, number>, total: number): FilaTip[] => [
  ...Object.entries(porDestino).sort((a, b) => b[1] - a[1]).map(([d, v]) => ({ nombre: d, valor: `${entero(v)} · ${porcentaje(v, total)}`, color: colorDestino(d) })),
  { nombre: 'Total', valor: `${entero(total)} estibas`, fuerte: true },
];

// ---------- Gráficos (SVG propio) ----------

function marcasEje(max: number): number[] {
  const bruto = Math.max(max, 1) / 4;
  const potencia = 10 ** Math.floor(Math.log10(bruto));
  const paso = [1, 2, 2.5, 5, 10].map(f => f * potencia).find(p => p >= bruto) ?? 10 * potencia;
  const marcas = [0];
  while (marcas[marcas.length - 1] < max - 1e-9) marcas.push(marcas[marcas.length - 1] + paso);
  return marcas;
}
const vacio = (texto = 'Sin estibas con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

interface Parte { valor: number; color: string }
interface Barra { clave: string; etiqueta: string; titulo: string; partes: Parte[]; total: number; filas: FilaTip[]; elegida?: boolean }
/** Barras horizontales (apiladas por planta si tienen varias partes) con la cantidad al final, de mayor a menor. */
function dibujarBarras(caja: HTMLElement, barras: Barra[], alTocar?: (b: Barra) => void) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!barras.length) { caja.replaceChildren(vacio()); return; }
  const FILA = barras.length > 14 ? 24 : 30, GROSOR = barras.length > 14 ? 14 : 18;
  const IZQ = Math.round(Math.min(ancho * 0.45, Math.max(...barras.map(b => anchoTexto(b.etiqueta, 12))) + 18));
  const DER = Math.round(Math.max(...barras.map(b => anchoTexto(entero(b.total), 11.5))) + 14);
  const alto = barras.length * FILA + 8;
  const tope = Math.max(1e-9, ...barras.map(b => b.total));
  const largo = Math.max(40, ancho - IZQ - DER);
  const hayEleccion = barras.some(b => b.elegida);
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: `bj-svg${alTocar ? ' bj-filtra' : ''}`, role: 'img' });
  svg.setAttribute('aria-label', barras.map(b => `${b.titulo}: ${entero(b.total)} estibas`).join('. '));
  svg.append(nodo('line', { x1: IZQ, x2: IZQ, y1: 0, y2: alto, class: 'bj-base' }));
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
    g.append(nodo('text', { x: x + 6, y: centro, 'dominant-baseline': 'central', class: 'bj-cifra' }, entero(b.total)));
    g.addEventListener('pointermove', e => mostrarTip(b.titulo, b.filas, e.clientX, e.clientY, alTocar ? (b.elegida ? 'Clic para quitar este filtro' : 'Clic para filtrar toda la página') : undefined));
    g.addEventListener('pointerleave', ocultarTip);
    if (alTocar) g.addEventListener('click', () => { ocultarTip(); alTocar(b); });
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

interface Columna { etiqueta: string; titulo: string; partes: Parte[]; total: number; filas: FilaTip[] }
/** Columnas (apiladas por planta) con su cantidad encima; si no caben todas las cifras, una sí y otra no. */
function dibujarColumnas(caja: HTMLElement, columnas: Columna[], alto = 210) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!columnas.some(c => c.total > 0)) { caja.replaceChildren(vacio()); return; }
  const marcas = marcasEje(Math.max(1, ...columnas.map(c => c.total)) * 1.12);
  const max = marcas[marcas.length - 1];
  const IZQ = Math.round(Math.max(...marcas.map(m => anchoTexto(entero(m)))) + 12), DER = 6, ARRIBA = 20;
  const largo = Math.max(60, ancho - IZQ - DER), hueco = largo / columnas.length;
  // Todas las fechas, sin saltarse ninguna: si no caben derechas, van inclinadas (y el eje gana alto para ellas); solo si
  // ni inclinadas caben (un periodo muy largo en una pantalla angosta), se salta las necesarias.
  const anchoEtiqueta = Math.max(...columnas.map(c => anchoTexto(c.etiqueta)));
  const inclinar = anchoEtiqueta + 6 > hueco;
  const ABAJO = inclinar ? Math.round(16 + anchoEtiqueta * 0.77) : 26;
  const grosor = Math.max(3, Math.min(42, hueco * 0.64));
  const yDe = (v: number) => ARRIBA + ((max - v) / max) * alto;
  const svg = nodo('svg', { width: ancho, height: alto + ARRIBA + ABAJO, viewBox: `0 0 ${ancho} ${alto + ARRIBA + ABAJO}`, class: 'bj-svg', role: 'img' });
  svg.setAttribute('aria-label', columnas.map(c => `${c.titulo}: ${entero(c.total)} estibas`).join('. '));
  for (const m of marcas) {
    svg.append(nodo('line', { x1: IZQ, x2: ancho - DER, y1: yDe(m), y2: yDe(m), class: m === 0 ? 'bj-base' : 'bj-guia' }));
    svg.append(nodo('text', { x: IZQ - 7, y: yDe(m), 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje' }, entero(m)));
  }
  const saltar = inclinar ? Math.max(1, Math.ceil(14 / hueco)) : 1;
  const cifras = columnas.every(c => !c.total || anchoTexto(entero(c.total), 10.5) <= hueco + 2) ? 1 : 2;
  columnas.forEach((c, i) => {
    const centro = IZQ + hueco * (i + 0.5);
    const g = nodo('g', { class: 'bj-marca' });
    g.append(nodo('rect', { x: IZQ + hueco * i + 1, y: ARRIBA - 14, width: Math.max(1, hueco - 2), height: alto + 14 + ABAJO - 4, rx: 6, class: 'bj-zona' }));
    let sube = 0;
    for (const p of c.partes) {
      if (p.valor <= 0) continue;
      const y1 = yDe(sube + p.valor), y2 = yDe(sube);
      g.append(nodo('rect', { x: centro - grosor / 2, y: y1, width: grosor, height: Math.max(0.5, y2 - y1 - (sube ? 1 : 0)), rx: 2, class: 'bj-barra', style: `--c:${p.color}` }));
      sube += p.valor;
    }
    if (c.total && i % cifras === (columnas.length - 1) % cifras) g.append(nodo('text', { x: centro, y: yDe(c.total) - 6, 'text-anchor': 'middle', class: 'bj-cifra bj-cifra-col' }, entero(c.total)));
    if ((columnas.length - 1 - i) % saltar === 0) {
      g.append(inclinar
        ? nodo('text', { x: centro, y: ARRIBA + alto + 12, 'text-anchor': 'end', transform: `rotate(-50 ${centro} ${ARRIBA + alto + 12})`, class: 'bj-eje bj-eje-x' }, c.etiqueta)
        : nodo('text', { x: centro, y: ARRIBA + alto + 16, 'text-anchor': 'middle', class: 'bj-eje bj-eje-x' }, c.etiqueta));
    }
    g.addEventListener('pointermove', e => mostrarTip(c.titulo, c.filas, e.clientX, e.clientY));
    g.addEventListener('pointerleave', ocultarTip);
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

interface Punto { etiqueta: string; titulo: string; valor: number; filas: FilaTip[] }
/**
 * Línea suave (como «Estibas enviadas por día» del Excel) con la cantidad sobre cada punto y todas las etiquetas del
 * eje; si no caben derechas, inclinadas (y solo si ni así caben, se salta las necesarias).
 */
function dibujarLinea(caja: HTMLElement, puntos: Punto[], color: string, alto = 200) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!puntos.some(p => p.valor > 0)) { caja.replaceChildren(vacio()); return; }
  const marcas = marcasEje(Math.max(1, ...puntos.map(p => p.valor)) * 1.18);
  const max = marcas[marcas.length - 1];
  const IZQ = Math.round(Math.max(...marcas.map(m => anchoTexto(entero(m)))) + 12), DER = 10, ARRIBA = 22;
  const n = puntos.length, largo = Math.max(60, ancho - IZQ - DER), hueco = largo / n;
  const anchoEtiqueta = Math.max(...puntos.map(p => anchoTexto(p.etiqueta)));
  const inclinar = anchoEtiqueta + 6 > hueco;
  const ABAJO = inclinar ? Math.round(16 + anchoEtiqueta * 0.77) : 26;
  const saltar = inclinar ? Math.max(1, Math.ceil(14 / hueco)) : 1;
  const base = ARRIBA + alto;
  const xDe = (i: number) => IZQ + hueco * (i + 0.5);
  const yDe = (v: number) => ARRIBA + ((max - v) / max) * alto;
  const svg = nodo('svg', { width: ancho, height: base + ABAJO, viewBox: `0 0 ${ancho} ${base + ABAJO}`, class: 'bj-svg ce-linea', role: 'img' });
  svg.setAttribute('aria-label', puntos.map(p => `${p.titulo}: ${entero(p.valor)} estibas`).join('. '));
  for (const m of marcas) {
    svg.append(nodo('line', { x1: IZQ, x2: ancho - DER, y1: yDe(m), y2: yDe(m), class: m === 0 ? 'bj-base' : 'bj-guia' }));
    svg.append(nodo('text', { x: IZQ - 7, y: yDe(m), 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje' }, entero(m)));
  }
  // La curva: cada tramo como Bézier con las tangentes de sus vecinos (Catmull-Rom), sin bajar del cero ni pasar del tope.
  const p = puntos.map((x, i) => ({ x: xDe(i), y: yDe(x.valor) }));
  const dentro = (y: number) => Math.min(base, Math.max(ARRIBA, y));
  let d = `M${p[0].x} ${p[0].y}`;
  for (let i = 0; i < p.length - 1; i++) {
    const a = p[i - 1] ?? p[i], b = p[i], c = p[i + 1], e = p[i + 2] ?? c;
    d += ` C${b.x + (c.x - a.x) / 6} ${dentro(b.y + (c.y - a.y) / 6)} ${c.x - (e.x - b.x) / 6} ${dentro(c.y - (e.y - b.y) / 6)} ${c.x} ${c.y}`;
  }
  svg.append(nodo('path', { d, class: 'ce-curva', style: `--c:${color}` }));
  const cifras = puntos.every(x => anchoTexto(entero(x.valor), 11) <= hueco + 2) ? 1 : 2;
  puntos.forEach((x, i) => {
    const g = nodo('g', { class: 'bj-marca ce-punto' });
    g.append(nodo('rect', { x: IZQ + hueco * i, y: ARRIBA - 16, width: hueco, height: alto + 16 + ABAJO - 4, class: 'bj-zona' }));
    g.append(nodo('circle', { cx: p[i].x, cy: p[i].y, r: 4.5, class: 'ce-punto-marca', style: `--c:${color}` }));
    // La cifra va arriba del punto si es un pico o una subida, y abajo si es un valle (como en el Excel).
    const valle = i > 0 && i < n - 1 && x.valor < puntos[i - 1].valor && x.valor < puntos[i + 1].valor && p[i].y + 20 < base;
    if ((n - 1 - i) % cifras === 0) g.append(nodo('text', { x: p[i].x, y: valle ? p[i].y + 17 : p[i].y - 9, 'text-anchor': 'middle', class: 'bj-cifra bj-cifra-col' }, entero(x.valor)));
    if ((n - 1 - i) % saltar === 0) {
      g.append(inclinar
        ? nodo('text', { x: p[i].x, y: base + 12, 'text-anchor': 'end', transform: `rotate(-50 ${p[i].x} ${base + 12})`, class: 'bj-eje bj-eje-x' }, x.etiqueta)
        : nodo('text', { x: p[i].x, y: base + 17, 'text-anchor': 'middle', class: 'bj-eje bj-eje-x' }, x.etiqueta));
    }
    g.addEventListener('pointermove', e => mostrarTip(x.titulo, x.filas, e.clientX, e.clientY));
    g.addEventListener('pointerleave', ocultarTip);
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** Dona de los destinos con el total en el centro y la leyenda con estibas y porcentaje. */
function dibujarDona(caja: HTMLElement, partes: { nombre: string; valor: number; color: string }[]) {
  const total = partes.reduce((s, p) => s + p.valor, 0);
  if (!Math.floor(caja.clientWidth)) return;
  if (!total) { caja.replaceChildren(vacio()); return; }
  const lado = 200, r = 76, grosor = 28, centro = lado / 2, vuelta = 2 * Math.PI * r;
  const svg = nodo('svg', { width: lado, height: lado, viewBox: `0 0 ${lado} ${lado}`, class: 'bj-svg bq-dona', role: 'img' });
  svg.setAttribute('aria-label', partes.map(p => `${p.nombre}: ${entero(p.valor)} (${porcentaje(p.valor, total)})`).join('. '));
  svg.append(nodo('circle', { cx: centro, cy: centro, r, class: 'bq-dona-fondo', 'stroke-width': grosor }));
  let recorrido = 0;
  for (const p of partes) {
    if (p.valor <= 0) continue;
    const largo = Math.max(vuelta * 0.015, (p.valor / total) * vuelta);
    const arco = nodo('circle', { cx: centro, cy: centro, r, fill: 'none', stroke: p.color, 'stroke-width': grosor, class: 'bq-dona-parte', 'stroke-dasharray': `${largo} ${vuelta - largo}`, 'stroke-dashoffset': -recorrido, transform: `rotate(-90 ${centro} ${centro})` });
    arco.addEventListener('pointermove', e => mostrarTip(p.nombre, [{ nombre: 'Estibas', valor: entero(p.valor), color: p.color }, { nombre: 'Del total', valor: porcentaje(p.valor, total), fuerte: true }], e.clientX, e.clientY));
    arco.addEventListener('pointerleave', ocultarTip);
    svg.append(arco);
    recorrido += largo;
  }
  svg.append(nodo('text', { x: centro, y: centro - 4, 'text-anchor': 'middle', class: 'bq-dona-total' }, entero(total)));
  svg.append(nodo('text', { x: centro, y: centro + 16, 'text-anchor': 'middle', class: 'bq-dona-unidad' }, 'estibas'));
  const leyenda = crear('ul', 'bq-dona-leyenda');
  for (const p of partes) {
    const li = crear('li');
    const m = crear('i', 't1-muestra');
    m.style.setProperty('--c', p.color);
    const texto = crear('span');
    texto.append(crear('b', undefined, p.nombre), crear('small', undefined, `${entero(p.valor)} · ${porcentaje(p.valor, total)}`));
    li.append(m, texto);
    leyenda.append(li);
  }
  const todo = crear('div', 'bq-dona-todo');
  todo.append(svg, leyenda);
  caja.replaceChildren(todo);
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

// ---------- El cuadro de primero ----------

/** Verde si cumple (100 % o más), rojo si no; sin meta, sin color (como el Excel). */
const claseCumple = (p: number | null) => (p === null ? 'ce-sin-meta' : p >= 1 ? 'ce-cumple' : 'ce-no-cumple');
function pintarCuadro(r: ResultadoCertificadas) {
  const c = r.cuadro;
  porId('ceCuadroS').textContent = `${mayuscula(nombreMes(mesDeDia(c.dia)))} hasta el ${fecha(c.dia)} (día ${c.diaDelMes} del mes) · Meta MTD = Meta FM ÷ ${DIAS_META} × ${c.diaDelMes} · solo le afecta el CD`;
  const tabla = crear('table', 'ce-cuadro');
  const cabeza = tabla.createTHead();
  const f1 = cabeza.insertRow();
  const vacio1 = crear('th', 'ce-cd');
  vacio1.rowSpan = 2;
  vacio1.textContent = 'CD';
  f1.append(vacio1);
  for (const p of PLANTAS_CUADRO) { const th = crear('th', 'ce-planta', p); th.colSpan = 3; f1.append(th); }
  const general = crear('th', 'ce-general', '% General');
  general.rowSpan = 2;
  f1.append(general);
  const f2 = cabeza.insertRow();
  for (let i = 0; i < PLANTAS_CUADRO.length; i++) f2.append(crear('th', 'num', 'Meta MTD'), crear('th', 'num', 'Real MTD'), crear('th', 'num', '%'));
  const celdas = (x: CeldaCuadro) => [
    crear('td', 'num', x.metaMtd === null ? '-' : entero(x.metaMtd)),
    crear('td', 'num', x.metaMtd === null && !x.real ? '-' : entero(x.real)),
    crear('td', `num ce-pct ${claseCumple(x.pct)}`, pctEntero(x.pct)),
  ];
  const fila = (x: FilaCuadro, pie = false) => {
    const tr = crear('tr');
    tr.append(crear(pie ? 'th' : 'td', 'ce-cd', x.cd), ...PLANTAS_CUADRO.flatMap(p => celdas(x.plantas[p])), crear('td', `num ce-pct ${claseCumple(x.general)}`, pctEntero(x.general)));
    return tr;
  };
  const cuerpo = tabla.createTBody();
  for (const x of c.filas) cuerpo.append(fila(x));
  tabla.createTFoot().append(fila(c.regional, true));
  const desliza = crear('div', 'bj-detalle-scroll ce-cuadro-scroll');
  desliza.append(tabla);
  porId('ceCuadro').replaceChildren(desliza);
}

// ---------- Las metas (las cambian los administradores) ----------

const notaMetas = porId('ceMetasNota');
function pintarNotaMetas(error = '') {
  notaMetas.dataset.tipo = error ? 'error' : '';
  notaMetas.textContent = error || (!metasListas ? 'Cargando las metas…' : puedeEscribir ? 'Cambia la Meta FM en su casilla: se guarda al salir de ella (o con Enter) y la ve todo el equipo.' : 'Las metas las cambian los administradores.');
}
function pintarMetas() {
  const tabla = crear('table', 'ce-cuadro ce-metas');
  const cabeza = tabla.createTHead();
  const f1 = cabeza.insertRow();
  const cd = crear('th', 'ce-cd', 'CD');
  cd.rowSpan = 2;
  f1.append(cd);
  const plantas = [...PLANTAS_CUADRO].reverse();
  for (const p of plantas) { const th = crear('th', 'ce-planta', p); th.colSpan = 2; f1.append(th); }
  const f2 = cabeza.insertRow();
  for (let i = 0; i < plantas.length; i++) f2.append(crear('th', 'num', 'Meta FM'), crear('th', 'num', 'Meta día'));
  const cuerpo = tabla.createTBody();
  const lista = Object.keys(metas.metas);
  for (const nombre of lista) {
    const tr = cuerpo.insertRow();
    tr.append(crear('td', 'ce-cd', nombre));
    for (const p of plantas) {
      const valor = metas.metas[nombre][p];
      const td = crear('td', 'num');
      if (puedeEscribir && metasListas) {
        const campo = crear('input', 'ce-meta-campo');
        campo.type = 'number';
        campo.min = '0';
        campo.step = '1';
        campo.inputMode = 'numeric';
        campo.value = valor === null ? '' : String(valor);
        campo.placeholder = '-';
        campo.setAttribute('aria-label', `Meta FM de ${nombre} en ${p}`);
        campo.addEventListener('change', () => void guardarMeta(nombre, p, campo));
        campo.addEventListener('keydown', e => { if (e.key === 'Enter') campo.blur(); });
        td.append(campo);
      } else td.textContent = valor === null ? '-' : entero(valor);
      tr.append(td, crear('td', 'num ce-meta-dia', valor === null ? '-' : entero(valor / DIAS_META)));
    }
  }
  const pie = tabla.createTFoot().insertRow();
  pie.append(crear('th', 'ce-cd', 'Regional'));
  for (const p of plantas) {
    const suma = lista.reduce((s, n) => s + (metas.metas[n][p] ?? 0), 0);
    pie.append(crear('td', 'num', entero(suma)), crear('td', 'num', entero(suma / DIAS_META)));
  }
  const desliza = crear('div', 'bj-detalle-scroll ce-cuadro-scroll');
  desliza.append(tabla);
  porId('ceMetas').replaceChildren(desliza);
}

const RUTA_HOJAS = '/api/certificadas/hojas';
async function traerMetas(): Promise<{ version: number; lista: ListaMetas }> {
  const r = await fetch(`${RUTA_HOJAS}?prefijo=${encodeURIComponent(ID_METAS)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudieron traer las metas.');
  const hoja = ((cuerpo.hojas ?? []) as { id: string; version: number; datos: unknown }[]).find(x => x.id === ID_METAS);
  const traida = { version: hoja ? Number(hoja.version) || 0 : 0, lista: leerMetas(hoja?.datos) };
  if (traida.version >= versionMetas) { versionMetas = traida.version; metas = traida.lista; }
  return traida;
}
async function cargarMetas() {
  try { await traerMetas(); metasListas = true; pintarNotaMetas(); } catch (error) { pintarNotaMetas(error instanceof TypeError ? SIN_CONEXION : (error as Error).message); }
  pintarMetas();
  if (filas) recalcular(0);
}
let cola: Promise<unknown> = Promise.resolve();
function guardarMeta(cd: string, planta: PlantaCuadro, campo: HTMLInputElement) {
  const valor = campo.value.trim() === '' ? null : Number(campo.value);
  campo.classList.remove('bq-guardado', 'bq-con-error');
  campo.classList.add('bq-guardando');
  const hacer = async () => {
    for (let intento = 0; ; intento++) {
      const actual = await traerMetas();
      const nueva = conMeta(actual.lista, cd, planta, valor);
      if (nueva === actual.lista && actual.version) return;
      const r = await fetch(`${RUTA_HOJAS}/${encodeURIComponent(ID_METAS)}`, {
        method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ version: actual.version, datos: nueva }),
      });
      if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
      const cuerpo = await r.json().catch(() => ({}));
      if (r.status === 409 && intento < 3) continue;
      if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar la meta.');
      versionMetas = Number(cuerpo.version) || actual.version + 1;
      metas = nueva;
      return;
    }
  };
  const p = cola.then(hacer).then(() => {
    anuncio.textContent = `Meta FM de ${cd} en ${planta} guardada.`;
    pintarNotaMetas();
    pintarMetas();
    recalcular(0);
  }, (error: unknown) => {
    campo.classList.remove('bq-guardando');
    campo.classList.add('bq-con-error');
    pintarNotaMetas(`No se guardó la meta de ${cd} (${planta}): ${error instanceof TypeError ? SIN_CONEXION : (error as Error).message}`);
  });
  cola = p.catch(() => undefined);
}
document.addEventListener('solo-lectura', e => { puedeEscribir = !(e as CustomEvent<boolean>).detail; pintarNotaMetas(); pintarMetas(); });

// ---------- Pintar ----------

function pintarTarjetas(r: ResultadoCertificadas) {
  const t = r.tarjetas;
  porId('ceKpiEstibas').textContent = entero(t.estibas);
  porId('ceKpiEstibasPie').textContent = filtro.desde === filtro.hasta ? fecha(filtro.desde) : `Del ${fecha(filtro.desde)} al ${fecha(filtro.hasta)}`;
  porId('ceKpiRespuestas').textContent = entero(t.respuestas);
  porId('ceKpiCds').textContent = entero(t.cds);
  porId('ceKpiCumple').textContent = t.cumplimiento === null ? '—' : pctEntero(t.cumplimiento);
  porId('ceKpiCumplePie').textContent = `Palmar y Barranquilla, hasta el ${fecha(r.cuadro.dia)}`;
  porId('ceKpiCumple').classList.toggle('ce-kpi-mal', t.cumplimiento !== null && t.cumplimiento < 1);
}

function pintarGraficos(r: ResultadoCertificadas) {
  const destinosVistos = (opciones?.destinos ?? []).filter(d => r.porDestino.some(x => x.destino === d));
  porId('ceGDiaS').textContent = `${plural(r.porDia.length, 'día', 'días')} del periodo · suma de las respuestas`;
  ponerDibujo('ceGDia', () => dibujarLinea(porId('ceGDia'), r.porDia.map(d => ({
    etiqueta: String(fechaDeDia(d.fecha).getUTCDate()), titulo: fechaLarga(d.fecha), valor: d.estibas,
    filas: [{ nombre: 'Estibas enviadas', valor: entero(d.estibas), fuerte: true }],
  })), COLOR_LINEA));

  porId('ceGDesS').textContent = 'Participación de cada planta en el periodo';
  ponerDibujo('ceGDes', () => dibujarDona(porId('ceGDes'), r.porDestino.map(d => ({ nombre: d.destino, valor: d.estibas, color: colorDestino(d.destino) }))));

  porId('ceGRefS').textContent = `${plural(r.porReferencia.length, 'referencia', 'referencias')} · de mayor a menor`;
  ponerDibujo('ceGRef', () => dibujarBarras(porId('ceGRef'), r.porReferencia.map(x => ({
    clave: x.referencia, etiqueta: recortar(x.referencia, 30), titulo: x.referencia, total: x.estibas,
    partes: [{ valor: x.estibas, color: COLOR_GRIS }], filas: [{ nombre: 'Estibas', valor: entero(x.estibas), fuerte: true }],
    elegida: filtro.referencias.includes(x.referencia),
  })), b => alternar('referencias', b.clave)));

  porId('ceGCdS').textContent = `${plural(r.porCd.length, 'CD', 'CD')} · de mayor a menor (pasa el cursor para ver cada planta)`;
  ponerDibujo('ceGCd', () => dibujarBarras(porId('ceGCd'), r.porCd.map(x => ({
    clave: x.cd, etiqueta: x.cd, titulo: x.cd, total: x.estibas,
    partes: [{ valor: x.estibas, color: COLOR_GRIS }],
    filas: filasDestinos(x.porDestino, x.estibas), elegida: filtro.cds.includes(x.cd),
  })), b => alternar('cds', b.clave)));
  void destinosVistos;
  pintarCumplimientoCd(r);

  porId('ceGMesS').textContent = `${plural(r.porMes.length, 'mes', 'meses')} · por planta · no le afecta el rango de fechas`;
  ponerDibujo('ceGMes', () => {
    const caja = porId('ceGMes');
    const dibujo = crear('div');
    const todos = [...new Set(r.porMes.flatMap(m => Object.keys(m.porDestino)))].sort((a, b) => (opciones?.destinos.indexOf(a) ?? 0) - (opciones?.destinos.indexOf(b) ?? 0));
    caja.replaceChildren(leyenda(todos.map(d => ({ nombre: d, color: colorDestino(d) }))), dibujo);
    dibujarColumnas(dibujo, r.porMes.map(m => ({
      etiqueta: `${mesCorto(m.mes)} ${m.mes.slice(2, 4)}`, titulo: mayuscula(nombreMes(m.mes)), total: m.estibas,
      partes: todos.map(d => ({ valor: m.porDestino[d] ?? 0, color: colorDestino(d) })), filas: filasDestinos(m.porDestino, m.estibas),
    })), 200);
  });
}

const COLOR_CUMPLE = '#16a34a', COLOR_NO_CUMPLE = '#dc2626';
/** Barras del % de cumplimiento de cada CD (el % General del cuadro de primero) con la línea de la meta (100 %). */
function dibujarCumplimiento(caja: HTMLElement, filasCd: readonly FilaCuadro[]) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!filasCd.length) { caja.replaceChildren(vacio('Sin CD con meta para este mes.')); return; }
  const FILA = filasCd.length > 14 ? 24 : 28, GROSOR = filasCd.length > 14 ? 14 : 18, ARRIBA = 18;
  const IZQ = Math.round(Math.min(ancho * 0.4, Math.max(...filasCd.map(x => anchoTexto(x.cd, 12))) + 18));
  const DER = Math.round(Math.max(...filasCd.map(x => anchoTexto(pctEntero(x.general), 11.5))) + 14);
  const tope = Math.max(1, ...filasCd.map(x => x.general ?? 0));
  const largo = Math.max(40, ancho - IZQ - DER);
  const alto = ARRIBA + filasCd.length * FILA + 4;
  const hayEleccion = filtro.cds.length > 0;
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: 'bj-svg bj-filtra', role: 'img' });
  svg.setAttribute('aria-label', filasCd.map(x => `${x.cd}: ${pctEntero(x.general)} de cumplimiento`).join('. '));
  svg.append(nodo('line', { x1: IZQ, x2: IZQ, y1: ARRIBA - 4, y2: alto, class: 'bj-base' }));
  filasCd.forEach((x, i) => {
    const y = ARRIBA + i * FILA, centro = y + FILA / 2, pct = x.general ?? 0;
    const elegida = filtro.cds.includes(x.cd);
    const g = nodo('g', { class: `bj-marca${elegida ? ' bj-elegida' : ''}${hayEleccion && !elegida ? ' bj-atenuada' : ''}` });
    g.append(nodo('rect', { x: 0, y: y + 1, width: ancho, height: FILA - 2, rx: 6, class: 'bj-zona' }));
    g.append(nodo('text', { x: IZQ - 9, y: centro, 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje bj-eje-cat' }, x.cd));
    const w = pct > 0 ? Math.max(2, (pct / tope) * largo) : 0;
    if (w) g.append(nodo('rect', { x: IZQ, y: centro - GROSOR / 2, width: w, height: GROSOR, rx: 3, class: 'bj-barra', style: `--c:${pct >= 1 ? COLOR_CUMPLE : COLOR_NO_CUMPLE}` }));
    g.append(nodo('text', { x: IZQ + w + 6, y: centro, 'dominant-baseline': 'central', class: 'bj-cifra' }, pctEntero(x.general)));
    const filasTip: FilaTip[] = PLANTAS_CUADRO.filter(p => x.plantas[p].metaMtd !== null || x.plantas[p].real > 0).map(p => {
      const cel = x.plantas[p];
      return { nombre: p, valor: cel.metaMtd === null ? `${entero(cel.real)} (sin meta)` : `${entero(cel.real)} de ${entero(cel.metaMtd)} · ${pctEntero(cel.pct)}`, color: colorDestino(p) };
    });
    filasTip.push({ nombre: '% General', valor: pctEntero(x.general), fuerte: true });
    g.addEventListener('pointermove', e => mostrarTip(x.cd, filasTip, e.clientX, e.clientY, elegida ? 'Clic para quitar este filtro' : 'Clic para filtrar toda la página'));
    g.addEventListener('pointerleave', ocultarTip);
    g.addEventListener('click', () => { ocultarTip(); alternar('cds', x.cd); });
    svg.append(g);
  });
  // La meta: 100 % (encima de las barras, para que se vea dónde está).
  const xMeta = IZQ + largo / tope;
  svg.append(nodo('line', { x1: xMeta, x2: xMeta, y1: ARRIBA - 4, y2: alto, class: 'ce-meta-linea' }));
  svg.append(nodo('text', { x: Math.min(xMeta, ancho - 30), y: ARRIBA - 8, 'text-anchor': 'middle', class: 'bj-eje' }, 'Meta 100%'));
  caja.replaceChildren(svg);
}
/** «% de cumplimiento por CD» (en lugar de la cantidad por CD): de mayor a menor, con el % Regional al lado. */
function pintarCumplimientoCd(r: ResultadoCertificadas) {
  const c = r.cuadro;
  const conMeta = c.filas.filter(x => x.general !== null).sort((a, b) => (b.general ?? 0) - (a.general ?? 0) || porTexto(a.cd, b.cd));
  const sinMeta = c.filas.filter(x => x.general === null).map(x => x.cd);
  porId('ceTCdS').textContent = `${plural(conMeta.length, 'CD', 'CD')} · ${nombreMes(mesDeDia(c.dia))} hasta el ${fecha(c.dia)} · Palmar y Barranquilla${sinMeta.length ? ` · sin meta: ${sinMeta.join(', ')}` : ''}`;
  ponerDibujo('ceTCdG', () => dibujarCumplimiento(porId('ceTCdG'), conMeta));
  const regional = porId('ceTCdRegional');
  const valor = crear('strong', claseCumple(c.regional.general), c.regional.general === null ? '—' : pctEntero(c.regional.general));
  regional.replaceChildren(crear('span', undefined, 'Regional'), valor);
  regional.title = `Real MTD ${entero(PLANTAS_CUADRO.reduce((s, p) => s + c.regional.plantas[p].real, 0))} de una meta MTD de ${entero(PLANTAS_CUADRO.reduce((s, p) => s + (c.regional.plantas[p].metaMtd ?? 0), 0))} estibas`;
}

function pintarResumen(r: ResultadoCertificadas) {
  const partes = [filtro.desde === filtro.hasta ? fecha(filtro.desde) : `Del ${fecha(filtro.desde)} al ${fecha(filtro.hasta)}`];
  partes.push(r.tarjetas.estibas ? `${entero(r.tarjetas.estibas)} estibas en ${plural(r.tarjetas.respuestas, 'respuesta', 'respuestas')}` : 'sin estibas');
  if (r.tarjetas.cumplimiento !== null) partes.push(`cumplimiento del mes ${pctEntero(r.tarjetas.cumplimiento)}`);
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = partes.join(' · ');
}

function pintar() {
  if (!filas) return;
  resultado = calcularCertificadas(filas, filtro, metas);
  pintarResumen(resultado);
  pintarTarjetas(resultado);
  pintarCuadro(resultado);
  pintarGraficos(resultado);
}
let temporizador = 0;
function recalcular(espera = 100) {
  document.body.classList.add('t1-calculando');
  clearTimeout(temporizador);
  temporizador = window.setTimeout(() => { try { pintar(); } finally { document.body.classList.remove('t1-calculando'); } }, espera);
}

// ---------- Filtros ----------

type Lista = 'cds' | 'destinos' | 'referencias';
function crearMulti(id: string, etiquetaId: string, cual: Lista, todosTexto: string) {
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
  panel.append(todos, lista);
  raiz.append(boton, panel);
  const abrir = (si: boolean) => { panel.hidden = !si; boton.setAttribute('aria-expanded', String(si)); if (si) panel.querySelector<HTMLElement>('input, button')?.focus(); };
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
  return { boton, valor, lista };
}
const multis: Record<Lista, ReturnType<typeof crearMulti>> = {
  cds: crearMulti('ceMultiCds', 'ceCdsEt', 'cds', 'Todos los CD'),
  destinos: crearMulti('ceMultiDestinos', 'ceDestinosEt', 'destinos', 'Todos los destinos'),
  referencias: crearMulti('ceMultiRefs', 'ceRefsEt', 'referencias', 'Todas las referencias'),
};
function llenarMultis() {
  if (!opciones) return;
  const casilla = (valor: string, elegido: boolean) => {
    const et = crear('label', 't1-casilla');
    const c = crear('input');
    c.type = 'checkbox';
    c.value = valor;
    c.checked = elegido;
    et.append(c, crear('span', undefined, valor));
    return et;
  };
  for (const cual of ['cds', 'destinos', 'referencias'] as const) {
    const valores = opciones[cual];
    multis[cual].lista.classList.toggle('t1-multi-lista-2', valores.length > 8);
    multis[cual].lista.replaceChildren(...valores.map(v => casilla(v, filtro[cual].includes(v))));
    multis[cual].valor.textContent = !filtro[cual].length ? 'Todos' : filtro[cual].length === 1 ? filtro[cual][0] : `${filtro[cual].length} elegidos`;
    multis[cual].boton.classList.toggle('t1-con-valor', filtro[cual].length > 0);
  }
}
function alternar(cual: Lista, valor: string) {
  const elegidos = filtro[cual];
  const i = elegidos.indexOf(valor);
  if (i >= 0) elegidos.splice(i, 1); else elegidos.push(valor);
  elegidos.sort(porTexto);
  anuncio.textContent = i >= 0 ? `Se quitó el filtro ${valor}.` : `Filtro aplicado: ${valor}.`;
  pintarFiltros();
  recalcular();
}
function rangoInicial() {
  if (!opciones || opciones.hasta === null) return;
  filtro.hasta = opciones.hasta;
  filtro.desde = Math.max(opciones.desde ?? opciones.hasta, primerDiaMes(opciones.hasta));
}
function ponerRango(desde: number, hasta: number) {
  filtro.desde = Math.min(desde, hasta);
  filtro.hasta = Math.max(desde, hasta);
  rangoPorDefecto = false;
  pintarFiltros();
  recalcular();
}
function llenarMeses() {
  if (!opciones || opciones.desde === null || opciones.hasta === null) return;
  const meses: string[] = [];
  for (let mes = mesDeDia(opciones.desde); mes <= mesDeDia(opciones.hasta); mes = mesDeDia(finDeMes(mes) + 1)) meses.push(mes);
  campoMes.replaceChildren(new Option('Rango libre', ''), new Option('Todo el periodo', 'todo'), ...meses.reverse().map(m => new Option(mayuscula(nombreMes(m)), m)));
}
function pintarFiltros() {
  if (!opciones || opciones.desde === null || opciones.hasta === null) return;
  campoDesde.value = isoDeDia(filtro.desde);
  campoHasta.value = isoDeDia(filtro.hasta);
  campoDesde.min = campoHasta.min = isoDeDia(opciones.desde);
  campoDesde.max = campoHasta.max = isoDeDia(opciones.hasta);
  const mes = mesDeDia(filtro.desde);
  const esMes = filtro.desde === Math.max(opciones.desde, primerDiaMes(filtro.desde)) && filtro.hasta === Math.min(opciones.hasta, finDeMes(mes));
  campoMes.value = filtro.desde === opciones.desde && filtro.hasta === opciones.hasta ? 'todo' : esMes ? mes : '';
  llenarMultis();
  const lista = porId('ceActivos');
  const nombres: Record<Lista, string> = { cds: 'CD', destinos: 'Destino', referencias: 'Referencia' };
  const activos = (['cds', 'destinos', 'referencias'] as const).flatMap(cual => filtro[cual].map(v => [cual, v] as const));
  lista.hidden = !activos.length;
  lista.replaceChildren(...activos.map(([cual, valor]) => {
    const li = crear('li');
    const b = crear('button', 't1-activo');
    b.type = 'button';
    b.setAttribute('aria-label', `Quitar filtro ${nombres[cual]}: ${valor}`);
    b.append(crear('span', undefined, `${nombres[cual]}: ${valor}`), icono('M7 7l10 10M17 7 7 17'));
    b.addEventListener('click', () => { alternar(cual, valor); porId<HTMLButtonElement>('ceLimpiar').focus(); });
    li.append(b);
    return li;
  }));
}
function alCambiarFechas() {
  const desde = campoDesde.value || campoHasta.value;
  const hasta = campoHasta.value || campoDesde.value;
  if (!desde || !opciones || opciones.desde === null || opciones.hasta === null) return;
  const limitar = (d: number) => Math.min(opciones!.hasta!, Math.max(opciones!.desde!, d));
  ponerRango(limitar(diaDeIso(desde)), limitar(diaDeIso(hasta)));
}
campoDesde.addEventListener('change', alCambiarFechas);
campoHasta.addEventListener('change', alCambiarFechas);
campoMes.addEventListener('change', () => {
  if (!opciones || opciones.desde === null || opciones.hasta === null || !campoMes.value) return;
  if (campoMes.value === 'todo') { ponerRango(opciones.desde, opciones.hasta); return; }
  ponerRango(Math.max(opciones.desde, diaDeIso(`${campoMes.value}-01`)), Math.min(opciones.hasta, finDeMes(campoMes.value)));
});
porId('ceLimpiar').addEventListener('click', () => {
  filtro.cds = []; filtro.destinos = []; filtro.referencias = [];
  rangoInicial();
  rangoPorDefecto = true;
  anuncio.textContent = 'Se quitaron los filtros.';
  pintarFiltros();
  recalcular();
});

// ---------- Carga de datos ----------

const momentoValido = (texto: string) => { const m = new Date(texto); return Number.isNaN(m.getTime()) ? '' : ` el ${formatoMomento.format(m)}`; };
let enviosApp = 0;
function pintarCarga() {
  const c = carga;
  const app = enviosApp ? `${plural(enviosApp, 'envío registrado', 'envíos registrados')} en la app` : '';
  porId('ceHeroDatos').textContent = c
    ? `Excel del Forms: ${plural(c.filas, 'fila', 'filas')} del ${fecha(diaDeIso(c.desde))} al ${fecha(diaDeIso(c.hasta))} · último: ${c.archivo}, subido por ${c.usuario_nombre || 'sin nombre'}${momentoValido(c.creado_en)}${app ? ` · ${app}` : ''}`
    : app ? `${app[0].toUpperCase()}${app.slice(1)}` : 'Sin envíos registrados';
}

const ALMACEN = 'certificadas-datos';
async function pedirDatos(): Promise<ColumnasCertificadas> {
  const ruta = '/api/certificadas/datos/certificadas';
  const url = `${ruta}?v=${encodeURIComponent(carga?.creado_en ?? '')}`;
  const almacen = 'caches' in window ? await caches.open(ALMACEN).catch(() => null) : null;
  const guardada = await almacen?.match(url).catch(() => undefined);
  if (guardada) { try { return await guardada.json() as ColumnasCertificadas; } catch { /* Copia dañada: se descarga de nuevo. */ } }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) { const cuerpo = await respuesta.json().catch(() => ({})); throw new Error(cuerpo.error || 'No se pudieron consultar las estibas certificadas.'); }
  if (almacen) {
    try {
      for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === ruta) await almacen.delete(vieja);
      await almacen.put(url, respuesta.clone());
    } catch { /* Sin espacio para la copia: la página funciona igual. */ }
  }
  return respuesta.json() as Promise<ColumnasCertificadas>;
}

function mostrarVacio(sinDatos: boolean) {
  porId('ceVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('.ce-kpis')!.hidden = sinDatos;
  document.querySelector<HTMLElement>('#ceFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const respuesta = await fetch('/api/certificadas/estado');
      if (respuesta.status === 401) { location.replace('/'); return; }
      const estado = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) throw new Error(estado.error || 'No se pudo consultar Estibas certificadas.');
      carga = estado.certificadas ?? null;
      pintarCarga();
      resumenTexto.textContent = carga ? `Cargando ${plural(carga.filas, 'fila', 'filas')}…` : 'Cargando los envíos…';
      const [deExcel, deApp] = await Promise.all([
        carga ? pedirDatos().then(filasCertificadas) : Promise.resolve([] as FilaCertificada[]),
        pedirEnviosApp().catch(() => [] as FilaCertificada[]),
      ]);
      enviosApp = deApp.length;
      pintarCarga();
      if (!deExcel.length && !deApp.length) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay envíos: regístralos con «Registrar envío».';
        return;
      }
      filas = [...deExcel, ...deApp];
      opciones = opcionesCertificadas(filas);
      for (const cual of ['cds', 'destinos', 'referencias'] as const) filtro[cual] = filtro[cual].filter(v => opciones![cual].includes(v));
      if (rangoPorDefecto || !filtro.desde) rangoInicial();
      else if (opciones.desde !== null && opciones.hasta !== null) {
        filtro.desde = Math.min(opciones.hasta, Math.max(opciones.desde, filtro.desde));
        filtro.hasta = Math.min(opciones.hasta, Math.max(filtro.desde, filtro.hasta));
      }
      llenarMeses();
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

// El aviso de lo que pasó al registrar o borrar un envío.
const progreso = porId('ceProgreso');
const progresoTexto = porId('ceProgresoTexto');
function avance(texto: string, tipo: '' | 'ok' | 'error' = '') {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progresoTexto.textContent = texto;
}
async function revisarCambios() {
  if (cargando || document.hidden) return;
  try {
    const respuesta = await fetch('/api/certificadas/estado');
    if (!respuesta.ok) return;
    const estado = await respuesta.json() as { certificadas?: Carga | null };
    if ((estado.certificadas?.creado_en ?? null) !== (carga?.creado_en ?? null) && !cargando) await cargar();
    if (!document.querySelector('.ce-meta-campo:focus, .bq-guardando')) await cargarMetas();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCambios(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCambios(); });

// ---------- El formulario de envío (las mismas preguntas del Forms) ----------

const formularioEnvio = buscarFormulario('estibas-certificadas')!;
const preguntasEnvio = preguntasDe(formularioEnvio);
const dialogoEnvio = porId<HTMLDialogElement>('ceFormulario');
const formEnvio = porId<HTMLFormElement>('ceForm');
const listaPreguntas = porId('ceFPreguntas');
const estadoEnvio = porId('ceFEstado');
const botonEnviar = porId<HTMLButtonElement>('ceFEnviar');
porId('ceFTitulo').textContent = formularioEnvio.titulo;
porId('ceFDesc').textContent = formularioEnvio.descripcion ?? '';
const hoyColombia = () => new Date(Date.now() - 5 * 3_600_000).toISOString().slice(0, 10);

/** Arma las preguntas: listas desplegables, botones de opción, número, texto y fecha (como el Forms). */
function armarFormulario() {
  listaPreguntas.replaceChildren(...preguntasEnvio.map((p, i) => {
    const li = crear('li', 'ce-pregunta');
    li.dataset.id = p.id;
    const idControl = `ceF_${p.id}`;
    const titulo = crear(p.tipo === 'opcion' ? 'p' : 'label', 'ce-pregunta-titulo');
    if (titulo instanceof HTMLLabelElement) titulo.htmlFor = idControl;
    else titulo.id = `${idControl}Titulo`;
    titulo.append(crear('span', 'ce-num', `${i + 1}.`), ` ${p.titulo}`);
    if (p.obligatoria) titulo.append(crear('b', 'ce-oblig', ' *'));
    let control: HTMLElement;
    if (p.tipo === 'lista') {
      const s = crear('select', 'ce-control');
      s.id = idControl;
      s.append(new Option('Selecciona una opción', ''), ...(p.opciones ?? []).map(o => new Option(o, o)));
      control = s;
    } else if (p.tipo === 'opcion') {
      const grupo = crear('div', 'ce-opciones');
      grupo.setAttribute('role', 'radiogroup');
      grupo.setAttribute('aria-labelledby', `${idControl}Titulo`);
      for (const o of p.opciones ?? []) {
        const et = crear('label', 'ce-opcion');
        const r = crear('input');
        r.type = 'radio';
        r.name = idControl;
        r.value = o;
        et.append(r, crear('span', undefined, o));
        grupo.append(et);
      }
      control = grupo;
    } else {
      const e = crear('input', 'ce-control');
      e.id = idControl;
      e.type = p.tipo === 'numero' ? 'number' : p.tipo === 'fecha' ? 'date' : 'text';
      if (p.tipo === 'numero') { e.min = String(p.minimo ?? 0); e.step = p.entero ? '1' : 'any'; e.inputMode = 'numeric'; e.placeholder = 'Escribe un número'; }
      if (p.tipo === 'texto') { e.maxLength = 20; e.placeholder = p.id === 'placa' ? 'Ej.: ABC123' : 'Escribe tu respuesta'; e.autocomplete = 'off'; }
      if (p.tipo === 'fecha') e.max = hoyColombia();
      if (p.id === 'placa') e.addEventListener('input', () => { e.value = e.value.toUpperCase().replace(/\s+/g, ''); });
      control = e;
    }
    const error = crear('p', 'ce-pregunta-error');
    error.id = `${idControl}Error`;
    li.append(titulo, control, error);
    return li;
  }));
}
armarFormulario();

function valorDe(id: string): unknown {
  const radios = formEnvio.querySelectorAll<HTMLInputElement>(`input[name="ceF_${id}"]`);
  if (radios.length) return [...radios].find(r => r.checked)?.value ?? '';
  return (formEnvio.querySelector<HTMLInputElement | HTMLSelectElement>(`#ceF_${id}`))?.value ?? '';
}
function abrirFormulario() {
  formEnvio.reset();
  const fecha = formEnvio.querySelector<HTMLInputElement>('#ceF_fecha');
  if (fecha) { fecha.max = hoyColombia(); fecha.value = hoyColombia(); }
  // Si la página está filtrada por un solo CD, ya viene elegido.
  const cd = formEnvio.querySelector<HTMLSelectElement>('#ceF_cd');
  if (cd && filtro.cds.length === 1) cd.value = [...cd.options].find(o => nombreCdApp(o.value) === filtro.cds[0])?.value ?? '';
  for (const e of formEnvio.querySelectorAll('.ce-pregunta-error')) e.textContent = '';
  for (const e of formEnvio.querySelectorAll('.ce-pregunta')) e.classList.remove('ce-con-error');
  estadoEnvio.textContent = '';
  estadoEnvio.dataset.tipo = '';
  dialogoEnvio.showModal();
  formEnvio.querySelector<HTMLElement>('select, input')?.focus();
}
const nombreCdApp = (v: string) => filasDeFormulario([{ id: '', creado_en: '', respuestas: { cd: v, destino: 'Planta Palmar', estibas: 1, fecha: '2026-01-01' } }])[0]?.cd ?? v;
let enviando = false;
formEnvio.addEventListener('submit', async e => {
  e.preventDefault();
  if (enviando) return;
  const respuestas: Record<string, unknown> = {};
  let primero: HTMLElement | null = null;
  for (const p of preguntasEnvio) {
    const li = listaPreguntas.querySelector<HTMLElement>(`[data-id="${p.id}"]`)!;
    const error = li.querySelector<HTMLElement>('.ce-pregunta-error')!;
    try {
      const v = normalizarValor(p, valorDe(p.id));
      if (p.tipo === 'fecha' && typeof v === 'string' && v > hoyColombia()) throw new Error('La fecha de envío no puede ser después de hoy.');
      respuestas[p.id] = v;
      error.textContent = '';
      li.classList.remove('ce-con-error');
    } catch (falla) {
      error.textContent = (falla as Error).message;
      li.classList.add('ce-con-error');
      primero ??= li.querySelector<HTMLElement>('select, input');
    }
  }
  if (primero) { estadoEnvio.dataset.tipo = 'error'; estadoEnvio.textContent = 'Revisa las preguntas marcadas.'; primero.focus(); return; }
  enviando = true;
  botonEnviar.disabled = true;
  estadoEnvio.dataset.tipo = '';
  estadoEnvio.textContent = 'Enviando…';
  try {
    const r = await fetch('/api/formularios/respuestas', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ formulario: formularioEnvio.id, respuestas }) });
    if (r.status === 401) { location.replace('/'); return; }
    const cuerpo = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(cuerpo.error || 'No se pudo enviar. Reintenta en un momento.');
    dialogoEnvio.close();
    anuncio.textContent = `Envío registrado: ${respuestas.estibas} estibas de ${respuestas.cd} a ${respuestas.destino}.`;
    avance(`Envío registrado: ${respuestas.estibas} estibas de ${respuestas.cd} a ${respuestas.destino} (${respuestas.referencia}, placa ${respuestas.placa}).`, 'ok');
    await cargar();
  } catch (falla) {
    estadoEnvio.dataset.tipo = 'error';
    estadoEnvio.textContent = falla instanceof TypeError ? SIN_CONEXION : (falla as Error).message;
  } finally {
    enviando = false;
    botonEnviar.disabled = false;
  }
});
for (const id of ['ceRegistrar', 'ceVacioRegistrar']) porId(id).addEventListener('click', abrirFormulario);
for (const id of ['ceFCerrar', 'ceFCancelar']) porId(id).addEventListener('click', () => dialogoEnvio.close());

// ---------- La plantilla: varios envíos a la vez ----------

const archivoPlantilla = porId<HTMLInputElement>('ceArchivoPlantilla');
const botonesPlantilla = ['ceSubirPlantilla', 'ceVacioSubir'].map(id => porId<HTMLButtonElement>(id));
const MAX_ARCHIVO = 10 * 1024 * 1024;

/** El Excel con las columnas en la hoja «Envíos» y, en «Listas», los CD, las referencias y los destinos que acepta. */
function descargarPlantilla() {
  const libro = XLSX.utils.book_new();
  const envios = XLSX.utils.aoa_to_sheet([[...COLUMNAS_PLANTILLA]]);
  envios['!cols'] = [{ wch: 16 }, { wch: 36 }, { wch: 20 }, { wch: 22 }, { wch: 12 }, { wch: 16 }];
  XLSX.utils.book_append_sheet(libro, envios, 'Envíos');
  const n = Math.max(CDS_REGIONAL_NORTE.length, REFERENCIAS_CERTIFICADAS.length, DESTINOS_CERTIFICADAS.length);
  const listas = XLSX.utils.aoa_to_sheet([
    ['CD', 'Referencia', 'Destino'],
    ...Array.from({ length: n }, (_, i) => [CDS_REGIONAL_NORTE[i] ?? '', REFERENCIAS_CERTIFICADAS[i] ?? '', DESTINOS_CERTIFICADAS[i] ?? '']),
    [],
    ['Cómo llenarla: una fila por envío en la hoja «Envíos». El CD, la referencia y el destino como en estas listas; la cantidad de estibas en número entero; la placa del vehículo; y la fecha de envío (día/mes/año).'],
  ]);
  listas['!cols'] = [{ wch: 16 }, { wch: 36 }, { wch: 22 }];
  XLSX.utils.book_append_sheet(libro, listas, 'Listas');
  XLSX.writeFile(libro, 'Plantilla estibas certificadas.xlsx');
}

/** Las hojas del archivo, cada una como filas (el CSV, como texto: así «10/12/2026» sigue siendo 10 de diciembre). */
function hojasDelArchivo(bytes: Uint8Array): unknown[][][] {
  const opciones = { dense: true, cellFormula: false, cellHTML: false, raw: true };
  const libro = bytes[0] === 0xff && bytes[1] === 0xfe
    ? XLSX.read(new TextDecoder('utf-16le').decode(bytes.subarray(2)), { ...opciones, type: 'string' })
    : XLSX.read(bytes, { ...opciones, type: 'array' });
  return libro.SheetNames.map(n => XLSX.utils.sheet_to_json<unknown[]>(libro.Sheets[n], { header: 1, raw: true, defval: null, blankrows: false }));
}

let subiendo = false;
async function subirPlantilla(archivo: File) {
  if (subiendo) return;
  if (archivo.size > MAX_ARCHIVO) { avance(`El archivo pesa más de ${MAX_ARCHIVO / 1024 / 1024} MB.`, 'error'); return; }
  subiendo = true;
  for (const b of botonesPlantilla) b.disabled = true;
  avance(`Leyendo «${archivo.name}»…`);
  try {
    const lectura = leerPlantillaCertificadas(hojasDelArchivo(new Uint8Array(await archivo.arrayBuffer())), hoyColombia());
    const { nuevos, repetidos } = sinRepetidos(lectura.envios, filas ?? []);
    const conErrores = lectura.conError
      ? `${plural(lectura.conError, 'fila tiene', 'filas tienen')} errores y no se ${lectura.conError === 1 ? 'sube' : 'suben'}: ${lectura.errores.join(' · ')}${lectura.conError > lectura.errores.length ? ' · …' : ''}`
      : '';
    if (!nuevos.length) {
      const motivo = repetidos ? `${repetidos === 1 ? 'El envío del archivo ya estaba registrado' : `Los ${entero(repetidos)} envíos del archivo ya estaban registrados`}: no se guardó nada.` : 'El archivo no trae envíos para guardar.';
      avance(conErrores ? `${motivo} ${conErrores}` : motivo, 'error');
      return;
    }
    const resumen = `${plural(nuevos.length, 'envío', 'envíos')} (${entero(nuevos.reduce((s, e) => s + e.respuestas.estibas, 0))} estibas)`;
    const yaEstaban = repetidos ? `${plural(repetidos, 'envío ya estaba registrado', 'envíos ya estaban registrados')} y no se ${repetidos === 1 ? 'repite' : 'repiten'}.` : '';
    const avisos = [yaEstaban, conErrores.replace(/ · /g, '\n')].filter(Boolean);
    if (!confirm(`¿Guardar ${resumen} de «${archivo.name}»?${avisos.length ? `\n\n${avisos.join('\n\n')}` : ''}`)) { avance('No se guardó la plantilla.'); return; }
    avance(`Guardando ${resumen}…`);
    const r = await fetch('/api/formularios/respuestas/varias', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ formulario: formularioEnvio.id, respuestas: nuevos.map(e => e.respuestas) }),
    });
    if (r.status === 401) { location.replace('/'); return; }
    const cuerpo = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(cuerpo.error || 'No se pudo guardar. Reintenta en un momento.');
    anuncio.textContent = `Plantilla guardada: ${resumen}.`;
    avance([`Plantilla guardada: ${resumen}.`, yaEstaban, conErrores].filter(Boolean).join(' '), 'ok');
    await cargar();
  } catch (falla) {
    avance(`No se subió la plantilla: ${falla instanceof TypeError ? SIN_CONEXION : (falla as Error).message}`, 'error');
  } finally {
    subiendo = false;
    for (const b of botonesPlantilla) b.disabled = false;
  }
}
for (const b of botonesPlantilla) b.addEventListener('click', () => archivoPlantilla.click());
porId('ceBajarPlantilla').addEventListener('click', descargarPlantilla);
archivoPlantilla.addEventListener('change', () => {
  const archivo = archivoPlantilla.files?.[0];
  archivoPlantilla.value = '';
  if (archivo) void subirPlantilla(archivo);
});

/** Los envíos registrados en la app (formularios_respuestas). Sin la tabla o sin conexión, quedan los del Excel. */
async function pedirEnviosApp(): Promise<FilaCertificada[]> {
  const r = await fetch(`/api/formularios/respuestas?formulario=${encodeURIComponent(formularioEnvio.id)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudieron consultar los envíos registrados en la app.');
  return filasDeFormulario((cuerpo.respuestas ?? []) as { id: string; creado_en: string; respuestas: Record<string, unknown> }[]);
}

pintarNotaMetas();
pintarMetas();
void cargar().then(() => cargarMetas());

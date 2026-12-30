// Seguimiento de averías (Warehouse → /averias): las novedades en la recepción de vehículos de T1, registradas con
// «Registrar avería» (las preguntas del Forms «REGISTRO DE AVERIAS - REGIONAL NORTE», src/shared/formularios.ts) y
// guardadas en formularios_respuestas. El tablero: tarjetas, novedades por día, por causa, por CD, por origen, por mes,
// los SKU con más novedades y el detalle. Los cálculos: src/shared/averias.ts.
// Misma familia visual que Estibas certificadas (t1.css, bajas.css, bloqueados.css y certificadas.css).
import { porId } from './dom';
import { SIN_CONEXION, crear, fecha, fechaLarga, formatoMomento, nombreMes, plural, porTexto } from './inventario-comun';
import { NOMBRE_MEDIDA, calcularAverias, filasDeAverias, opcionesAverias, valorMedida } from '../shared/averias';
import type { FilaAveria, Grupo, MedidaAverias, OpcionesAverias, RegistroAveria, ResultadoAverias, Totales } from '../shared/averias';
import { MESES, diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';
import { CAUSAS_AVERIAS, ORIGENES_AVERIAS, buscarFormulario, normalizarValor, preguntasDe } from '../shared/formularios';

const SVG = 'http://www.w3.org/2000/svg';

// ---------- Formatos ----------

const entero = (n: number) => Math.round(n).toLocaleString('es-CO');
const porcentaje = (parte: number, total: number) => (total ? `${(parte / total * 100).toLocaleString('es-CO', { maximumFractionDigits: 0 })} %` : '0 %');
const MES_CORTO = MESES.map(m => m.slice(0, 3));
const mayuscula = (t: string) => t.charAt(0).toUpperCase() + t.slice(1);
const mesCorto = (mes: string) => mayuscula(MES_CORTO[Number(mes.slice(5, 7)) - 1]);
const mesDeDia = (dia: number) => isoDeDia(dia).slice(0, 7);
function finDeMes(mes: string): number {
  const [a, m] = mes.split('-').map(Number);
  return diaDeIso(`${mes}-01`) + new Date(Date.UTC(a, m, 0)).getUTCDate() - 1;
}
const primerDiaMes = (dia: number) => diaDeIso(`${mesDeDia(dia)}-01`);
const anchoTexto = (texto: string, tamano = 11.5) => texto.length * tamano * 0.58;
const recortar = (t: string, n: number) => (t.length > n ? `${t.slice(0, n - 1)}…` : t);
const hoyColombia = () => new Date(Date.now() - 5 * 3_600_000).toISOString().slice(0, 10);
/** La unidad de la medida, en minúscula y en plural («12 novedades», «340 unidades», «3 estibas»). */
const UNIDAD: Record<MedidaAverias, [string, string]> = { novedades: ['novedad', 'novedades'], unidades: ['unidad', 'unidades'], afectadas: ['estiba', 'estibas'] };
const conUnidad = (n: number, m: MedidaAverias) => `${entero(n)} ${Math.round(n) === 1 ? UNIDAD[m][0] : UNIDAD[m][1]}`;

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

// ---------- Colores: uno por causa y uno por origen, en todos los gráficos ----------

const COLOR_CAUSA: Record<string, string> = {
  Faltantes: '#3b82f6', 'Producto fecha corta': '#f59e0b', 'Estibas en mal estado': '#8b5cf6', 'Error de facturación': '#14b8a6',
  Averías: '#dc2626', Microperforación: '#ec4899', 'Novedad en cargue': '#22c55e',
};
const colorCausa = (c: string) => COLOR_CAUSA[c] ?? '#94a3b8';
const COLORES_ORIGEN = ['#3b82f6', '#f59e0b', '#22c55e', '#a855f7', '#ec4899', '#14b8a6', '#ef4444'];
const colorOrigen = (o: string) => { const i = (ORIGENES_AVERIAS as readonly string[]).indexOf(o); return i < 0 ? '#94a3b8' : COLORES_ORIGEN[i % COLORES_ORIGEN.length]; };
const COLOR_LINEA = '#dc2626';
const COLOR_GRIS = '#a3a3a3';

// ---------- Estado ----------

interface Filtro { desde: number; hasta: number; cds: string[]; origenes: string[]; causas: string[] }
let filas: FilaAveria[] | null = null;
let truncado = false;
let opciones: OpcionesAverias | null = null;
let resultado: ResultadoAverias | null = null;
const filtro: Filtro = { desde: 0, hasta: 0, cds: [], origenes: [], causas: [] };
let medida: MedidaAverias = 'novedades';
let rangoPorDefecto = true;
let cargando: Promise<void> | null = null;

const anuncio = porId('avAnuncio');
const resumenTexto = porId('avResumen');
const tablero = porId('avTablero');
const campoDesde = porId<HTMLInputElement>('avDesde');
const campoHasta = porId<HTMLInputElement>('avHasta');
const campoMes = porId<HTMLSelectElement>('avMes');
const campoMedida = porId<HTMLSelectElement>('avMedida');

// ---------- Ventanita de detalle ----------

const tip = porId('avTip');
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
/** Las tres cifras de un grupo (la de la medida elegida, en negrita). */
const filasTotales = (t: Totales): FilaTip[] => (['novedades', 'unidades', 'afectadas'] as const).map(m => ({ nombre: NOMBRE_MEDIDA[m], valor: entero(t[m]), fuerte: m === medida }));
/** Lo de un grupo, por causa (de mayor a menor en la medida elegida). */
const filasCausas = (porCausa: Record<string, Totales>, total: number): FilaTip[] => [
  ...Object.entries(porCausa).map(([c, t]) => [c, valorMedida(t, medida)] as const).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1])
    .map(([c, v]) => ({ nombre: c, valor: `${entero(v)} · ${porcentaje(v, total)}`, color: colorCausa(c) })),
  { nombre: 'Total', valor: conUnidad(total, medida), fuerte: true },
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
const vacio = (texto = 'Sin novedades con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

interface Parte { valor: number; color: string }
interface Barra { clave: string; etiqueta: string; titulo: string; partes: Parte[]; total: number; filas: FilaTip[]; elegida?: boolean }
/** Barras horizontales (apiladas por causa si tienen varias partes) con la cantidad al final, de mayor a menor. */
function dibujarBarras(caja: HTMLElement, barras: Barra[], alTocar?: (b: Barra) => void) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!barras.some(b => b.total > 0)) { caja.replaceChildren(vacio()); return; }
  const FILA = barras.length > 14 ? 24 : 30, GROSOR = barras.length > 14 ? 14 : 18;
  const IZQ = Math.round(Math.min(ancho * 0.45, Math.max(...barras.map(b => anchoTexto(b.etiqueta, 12))) + 18));
  const DER = Math.round(Math.max(...barras.map(b => anchoTexto(entero(b.total), 11.5))) + 14);
  const alto = barras.length * FILA + 8;
  const tope = Math.max(1e-9, ...barras.map(b => b.total));
  const largo = Math.max(40, ancho - IZQ - DER);
  const hayEleccion = barras.some(b => b.elegida);
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: `bj-svg${alTocar ? ' bj-filtra' : ''}`, role: 'img' });
  svg.setAttribute('aria-label', barras.map(b => `${b.titulo}: ${conUnidad(b.total, medida)}`).join('. '));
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
/** Columnas (apiladas por causa) con su cantidad encima. */
function dibujarColumnas(caja: HTMLElement, columnas: Columna[], alto = 200) {
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!columnas.some(c => c.total > 0)) { caja.replaceChildren(vacio()); return; }
  const marcas = marcasEje(Math.max(1, ...columnas.map(c => c.total)) * 1.12);
  const max = marcas[marcas.length - 1];
  const IZQ = Math.round(Math.max(...marcas.map(m => anchoTexto(entero(m)))) + 12), DER = 6, ARRIBA = 20;
  const largo = Math.max(60, ancho - IZQ - DER), hueco = largo / columnas.length;
  const anchoEtiqueta = Math.max(...columnas.map(c => anchoTexto(c.etiqueta)));
  const inclinar = anchoEtiqueta + 6 > hueco;
  const ABAJO = inclinar ? Math.round(16 + anchoEtiqueta * 0.77) : 26;
  const grosor = Math.max(3, Math.min(42, hueco * 0.64));
  const yDe = (v: number) => ARRIBA + ((max - v) / max) * alto;
  const svg = nodo('svg', { width: ancho, height: alto + ARRIBA + ABAJO, viewBox: `0 0 ${ancho} ${alto + ARRIBA + ABAJO}`, class: 'bj-svg', role: 'img' });
  svg.setAttribute('aria-label', columnas.map(c => `${c.titulo}: ${conUnidad(c.total, medida)}`).join('. '));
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
/** Línea suave por día con la cantidad sobre cada punto (si caben) y las fechas del eje (inclinadas si no caben derechas). */
function dibujarLinea(caja: HTMLElement, puntos: Punto[], color: string, alto = 190) {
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
  svg.setAttribute('aria-label', puntos.filter(p => p.valor > 0).map(p => `${p.titulo}: ${conUnidad(p.valor, medida)}`).join('. '));
  for (const m of marcas) {
    svg.append(nodo('line', { x1: IZQ, x2: ancho - DER, y1: yDe(m), y2: yDe(m), class: m === 0 ? 'bj-base' : 'bj-guia' }));
    svg.append(nodo('text', { x: IZQ - 7, y: yDe(m), 'text-anchor': 'end', 'dominant-baseline': 'central', class: 'bj-eje' }, entero(m)));
  }
  const p = puntos.map((x, i) => ({ x: xDe(i), y: yDe(x.valor) }));
  const dentro = (y: number) => Math.min(base, Math.max(ARRIBA, y));
  let d = `M${p[0].x} ${p[0].y}`;
  for (let i = 0; i < p.length - 1; i++) {
    const a = p[i - 1] ?? p[i], b = p[i], c = p[i + 1], e = p[i + 2] ?? c;
    d += ` C${b.x + (c.x - a.x) / 6} ${dentro(b.y + (c.y - a.y) / 6)} ${c.x - (e.x - b.x) / 6} ${dentro(c.y - (e.y - b.y) / 6)} ${c.x} ${c.y}`;
  }
  if (p.length === 1) d += ` L${p[0].x + 0.1} ${p[0].y}`;
  svg.append(nodo('path', { d, class: 'ce-curva', style: `--c:${color}` }));
  const cifras = puntos.every(x => anchoTexto(entero(x.valor), 11) <= hueco + 2) ? 1 : 0;
  puntos.forEach((x, i) => {
    const g = nodo('g', { class: 'bj-marca ce-punto' });
    g.append(nodo('rect', { x: IZQ + hueco * i, y: ARRIBA - 16, width: hueco, height: alto + 16 + ABAJO - 4, class: 'bj-zona' }));
    g.append(nodo('circle', { cx: p[i].x, cy: p[i].y, r: 4.5, class: 'ce-punto-marca', style: `--c:${color}` }));
    const valle = i > 0 && i < n - 1 && x.valor < puntos[i - 1].valor && x.valor < puntos[i + 1].valor && p[i].y + 20 < base;
    // Las cifras solo si caben todas (en un periodo largo se ven al pasar el cursor); los días en cero no la llevan.
    if (cifras && x.valor > 0) g.append(nodo('text', { x: p[i].x, y: valle ? p[i].y + 17 : p[i].y - 9, 'text-anchor': 'middle', class: 'bj-cifra bj-cifra-col' }, entero(x.valor)));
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

/** Dona con el total en el centro y la leyenda con la cantidad y el porcentaje de cada parte. */
function dibujarDona(caja: HTMLElement, partes: { nombre: string; valor: number; color: string; filas: FilaTip[] }[]) {
  const total = partes.reduce((s, p) => s + p.valor, 0);
  if (!Math.floor(caja.clientWidth)) return;
  if (!total) { caja.replaceChildren(vacio()); return; }
  const lado = 200, r = 76, grosor = 28, centro = lado / 2, vuelta = 2 * Math.PI * r;
  const svg = nodo('svg', { width: lado, height: lado, viewBox: `0 0 ${lado} ${lado}`, class: 'bj-svg bq-dona', role: 'img' });
  svg.setAttribute('aria-label', partes.map(p => `${p.nombre}: ${conUnidad(p.valor, medida)} (${porcentaje(p.valor, total)})`).join('. '));
  svg.append(nodo('circle', { cx: centro, cy: centro, r, class: 'bq-dona-fondo', 'stroke-width': grosor }));
  let recorrido = 0;
  for (const p of partes) {
    if (p.valor <= 0) continue;
    const largo = Math.max(vuelta * 0.015, (p.valor / total) * vuelta);
    const arco = nodo('circle', { cx: centro, cy: centro, r, fill: 'none', stroke: p.color, 'stroke-width': grosor, class: 'bq-dona-parte', 'stroke-dasharray': `${largo} ${vuelta - largo}`, 'stroke-dashoffset': -recorrido, transform: `rotate(-90 ${centro} ${centro})` });
    arco.addEventListener('pointermove', e => mostrarTip(p.nombre, [...p.filas, { nombre: 'Del total', valor: porcentaje(p.valor, total) }], e.clientX, e.clientY));
    arco.addEventListener('pointerleave', ocultarTip);
    svg.append(arco);
    recorrido += largo;
  }
  svg.append(nodo('text', { x: centro, y: centro - 4, 'text-anchor': 'middle', class: 'bq-dona-total' }, entero(total)));
  svg.append(nodo('text', { x: centro, y: centro + 16, 'text-anchor': 'middle', class: 'bq-dona-unidad' }, UNIDAD[medida][1]));
  const leyendaDona = crear('ul', 'bq-dona-leyenda');
  for (const p of partes) {
    if (p.valor <= 0) continue;
    const li = crear('li');
    const m = crear('i', 't1-muestra');
    m.style.setProperty('--c', p.color);
    const textoLi = crear('span');
    textoLi.append(crear('b', undefined, p.nombre), crear('small', undefined, `${entero(p.valor)} · ${porcentaje(p.valor, total)}`));
    li.append(m, textoLi);
    leyendaDona.append(li);
  }
  const todo = crear('div', 'bq-dona-todo');
  todo.append(svg, leyendaDona);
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

// ---------- Pintar ----------

const periodo = () => (filtro.desde === filtro.hasta ? fecha(filtro.desde) : `Del ${fecha(filtro.desde)} al ${fecha(filtro.hasta)}`);
function pintarTarjetas(r: ResultadoAverias) {
  const t = r.tarjetas;
  porId('avKpiNovedades').textContent = entero(t.novedades);
  porId('avKpiNovedadesPie').textContent = periodo();
  porId('avKpiUnidades').textContent = entero(t.unidades);
  porId('avKpiUnidadesPie').textContent = t.novedades ? `${(t.unidades / t.novedades).toLocaleString('es-CO', { maximumFractionDigits: 1 })} por novedad` : '';
  porId('avKpiAfectadas').textContent = entero(t.afectadas);
  porId('avKpiAfectadasPie').textContent = t.revisar ? `de ${entero(t.revisar)} revisadas · ${porcentaje(t.afectadas, t.revisar)}` : 'Sin estibas revisadas';
  porId('avKpiParales').textContent = entero(t.sinParales);
  porId('avKpiParalesPie').textContent = t.conParales ? `de ${plural(t.conParales, 'tráiler', 'tráilers')} con respuesta · ${porcentaje(t.sinParales, t.conParales)}` : 'Sin respuestas';
}

/** Las causas que aparecen en los grupos, en el orden del Forms. */
const causasDe = (grupos: readonly { porCausa: Record<string, Totales> }[]) => {
  const vistas = new Set(grupos.flatMap(g => Object.keys(g.porCausa).filter(c => valorMedida(g.porCausa[c], medida) > 0)));
  return [...vistas].sort((a, b) => ((CAUSAS_AVERIAS as readonly string[]).indexOf(a) + 1 || 99) - ((CAUSAS_AVERIAS as readonly string[]).indexOf(b) + 1 || 99));
};
const partesCausa = (g: { porCausa: Record<string, Totales> }, causas: readonly string[]) => causas.map(c => ({ valor: g.porCausa[c] ? valorMedida(g.porCausa[c], medida) : 0, color: colorCausa(c) }));
/** De mayor a menor en la medida elegida. */
const ordenar = (grupos: readonly Grupo[]) => [...grupos].sort((a, b) => valorMedida(b, medida) - valorMedida(a, medida) || porTexto(a.nombre, b.nombre));

function pintarGraficos(r: ResultadoAverias) {
  const nombre = NOMBRE_MEDIDA[medida];
  porId('avGDiaT').textContent = `${nombre} por día`;
  porId('avGDiaS').textContent = `${plural(r.porDia.length, 'día', 'días')} · por fecha de recepción · pasa el cursor para ver el detalle de cada día`;
  ponerDibujo('avGDia', () => dibujarLinea(porId('avGDia'), r.porDia.map(d => ({
    etiqueta: `${fechaDeDia(d.dia).getUTCDate()} ${MES_CORTO[fechaDeDia(d.dia).getUTCMonth()]}`, titulo: fechaLarga(d.dia), valor: valorMedida(d, medida), filas: filasTotales(d),
  })), COLOR_LINEA));

  const porCausa = ordenar(r.porCausa);
  porId('avGCausaT').textContent = `${nombre} por causa`;
  porId('avGCausaS').textContent = `${plural(porCausa.length, 'causa', 'causas')} · de mayor a menor · clic para filtrar`;
  ponerDibujo('avGCausa', () => dibujarBarras(porId('avGCausa'), porCausa.map(g => ({
    clave: g.nombre, etiqueta: recortar(g.nombre, 26), titulo: g.nombre, total: valorMedida(g, medida),
    partes: [{ valor: valorMedida(g, medida), color: colorCausa(g.nombre) }], filas: filasTotales(g), elegida: filtro.causas.includes(g.nombre),
  })), b => alternar('causas', b.clave)));

  const porCd = ordenar(r.porCd);
  porId('avGCdT').textContent = `${nombre} por CD`;
  porId('avGCdS').textContent = `${plural(porCd.length, 'CD', 'CD')} · por causa · clic para filtrar`;
  ponerDibujo('avGCd', () => {
    const caja = porId('avGCd');
    const dibujo = crear('div');
    const causas = causasDe(porCd);
    caja.replaceChildren(leyenda(causas.map(c => ({ nombre: c, color: colorCausa(c) }))), dibujo);
    dibujarBarras(dibujo, porCd.map(g => ({
      clave: g.nombre, etiqueta: g.nombre, titulo: g.nombre, total: valorMedida(g, medida), partes: partesCausa(g, causas),
      filas: filasCausas(g.porCausa, valorMedida(g, medida)), elegida: filtro.cds.includes(g.nombre),
    })), b => alternar('cds', b.clave));
  });

  const porOrigen = ordenar(r.porOrigen);
  porId('avGOrigenT').textContent = `${nombre} por origen`;
  porId('avGOrigenS').textContent = 'De qué planta venía el vehículo';
  ponerDibujo('avGOrigen', () => dibujarDona(porId('avGOrigen'), porOrigen.map(g => ({ nombre: g.nombre, valor: valorMedida(g, medida), color: colorOrigen(g.nombre), filas: filasTotales(g) }))));

  porId('avGMesT').textContent = `${nombre} por mes`;
  porId('avGMesS').textContent = `${plural(r.porMes.length, 'mes', 'meses')} · por causa · no le afecta el rango de fechas`;
  ponerDibujo('avGMes', () => {
    const caja = porId('avGMes');
    const dibujo = crear('div');
    const causas = causasDe(r.porMes);
    caja.replaceChildren(leyenda(causas.map(c => ({ nombre: c, color: colorCausa(c) }))), dibujo);
    dibujarColumnas(dibujo, r.porMes.map(m => ({
      etiqueta: `${mesCorto(m.mes)} ${m.mes.slice(2, 4)}`, titulo: mayuscula(nombreMes(m.mes)), total: valorMedida(m, medida),
      partes: partesCausa(m, causas), filas: filasCausas(m.porCausa, valorMedida(m, medida)),
    })));
  });

  const TOP = 10;
  const skus = ordenar(r.porSku).filter(g => valorMedida(g, medida) > 0);
  porId('avGSkuT').textContent = `SKU con más ${medida === 'novedades' ? 'novedades' : nombre.toLowerCase()}`;
  porId('avGSkuS').textContent = skus.length > TOP ? `Los ${TOP} primeros de ${plural(skus.length, 'SKU', 'SKU')} · por causa` : `${plural(skus.length, 'SKU', 'SKU')} · por causa`;
  ponerDibujo('avGSku', () => {
    const lista = skus.slice(0, TOP);
    const causas = causasDe(lista);
    dibujarBarras(porId('avGSku'), lista.map(g => ({
      clave: g.nombre, etiqueta: recortar(g.nombre, 18), titulo: `SKU ${g.nombre}`, total: valorMedida(g, medida),
      partes: causas.length ? partesCausa(g, causas) : [{ valor: valorMedida(g, medida), color: COLOR_GRIS }], filas: filasCausas(g.porCausa, valorMedida(g, medida)),
    })));
  });
}

// Detalle: las novedades del periodo, de la más reciente a la más antigua, con búsqueda y páginas.
const POR_PAGINA = 15;
let paginaDetalle = 0;
const buscar = porId<HTMLInputElement>('avBuscar');
const textoBuscable = (f: FilaAveria) => `${f.cd} ${f.origen} ${f.causa} ${f.placa} ${f.trailer} ${f.transporte} ${f.sku} ${f.descripcion} ${f.usuario}`.toLocaleLowerCase('es');
const cifraOVacio = (n: number | null) => (n === null ? '' : entero(n));
function pintarDetalle() {
  const caja = porId('avDetalle');
  if (!resultado) return;
  const texto = buscar.value.trim().toLocaleLowerCase('es');
  const lista = texto ? resultado.detalle.filter(f => textoBuscable(f).includes(texto)) : resultado.detalle;
  porId('avDetS').textContent = `${plural(lista.length, 'novedad', 'novedades')} del periodo · de la más reciente a la más antigua${truncado ? ' · solo las últimas 5.000 registradas' : ''}`;
  if (!lista.length) { caja.replaceChildren(vacio(texto ? 'Ninguna novedad coincide con la búsqueda.' : undefined)); return; }
  const paginas = Math.ceil(lista.length / POR_PAGINA);
  paginaDetalle = Math.min(paginaDetalle, paginas - 1);
  const tabla = crear('table', 'bj-detalle av-detalle');
  const cabeza = tabla.createTHead().insertRow();
  const columnas: [string, boolean][] = [
    ['Recepción', false], ['CD', false], ['Origen', false], ['Causa', false], ['SKU', false], ['Vencimiento', false], ['Estibas a revisar', true],
    ['Estibas afectadas', true], ['Unidades afectadas', true], ['Placa cabezote', false], ['Placa tráiler', false], ['Parales', false],
    ['Transporte', false], ['Descripción', false], ['Registró', false],
  ];
  for (const [t, num] of columnas) cabeza.append(crear('th', num ? 'num' : undefined, t));
  const thBorrar = crear('th', 'av-col-borrar');
  thBorrar.append(crear('span', 'cc-oculto', 'Eliminar'));
  cabeza.append(thBorrar);
  const cuerpo = tabla.createTBody();
  for (const f of lista.slice(paginaDetalle * POR_PAGINA, (paginaDetalle + 1) * POR_PAGINA)) {
    const tr = cuerpo.insertRow();
    const causa = crear('td');
    const marca = crear('span', 'av-causa');
    const i = crear('i');
    i.style.setProperty('--c', colorCausa(f.causa));
    marca.append(i, f.causa);
    causa.append(marca);
    const registrado = new Date(f.creado);
    const quien = crear('td', 'bj-doc', f.usuario || '—');
    if (!Number.isNaN(registrado.getTime())) quien.title = `Registrado el ${formatoMomento.format(registrado)}`;
    const borrar = crear('td', 'av-col-borrar');
    const boton = crear('button', 'av-borrar');
    boton.type = 'button';
    boton.dataset.escribe = '';
    boton.title = 'Eliminar esta novedad';
    boton.setAttribute('aria-label', `Eliminar la novedad de ${f.cd} del ${fecha(f.dia)}`);
    boton.append(icono('M4 7h16M9 7V4.5h6V7M6.5 7l1 13h9l1-13M10 11v5.5M14 11v5.5'));
    boton.addEventListener('click', () => void eliminar(f, boton));
    borrar.append(boton);
    tr.append(
      crear('td', 'bj-fecha', fecha(f.dia)), crear('td', undefined, f.cd), crear('td', undefined, f.origen), causa, crear('td', undefined, f.sku),
      crear('td', 'bj-fecha', f.vencimiento === null ? '' : fecha(f.vencimiento)), crear('td', 'num', cifraOVacio(f.revisar)),
      crear('td', 'num', cifraOVacio(f.afectadas)), crear('td', 'num', cifraOVacio(f.unidades)), crear('td', undefined, f.placa), crear('td', undefined, f.trailer),
      crear('td', f.parales === 'No' ? 'av-no' : undefined, f.parales), crear('td', undefined, f.transporte), crear('td', 'av-desc', f.descripcion), quien, borrar,
    );
  }
  const pie = crear('div', 'bj-paginas');
  const info = crear('span', undefined, `${entero(paginaDetalle * POR_PAGINA + 1)}–${entero(Math.min(lista.length, (paginaDetalle + 1) * POR_PAGINA))} de ${entero(lista.length)}`);
  const flecha = (textoBoton: string, deshabilitada: boolean, ir: () => void, trazo: string) => {
    const b = crear('button', 't1-flecha');
    b.type = 'button';
    b.setAttribute('aria-label', textoBoton);
    b.disabled = deshabilitada;
    b.append(icono(trazo));
    b.addEventListener('click', () => { ir(); pintarDetalle(); });
    return b;
  };
  pie.append(info, flecha('Página anterior', paginaDetalle === 0, () => { paginaDetalle--; }, 'm14.5 6-6 6 6 6'), flecha('Página siguiente', paginaDetalle >= paginas - 1, () => { paginaDetalle++; }, 'm9.5 6 6 6-6 6'));
  const desliza = crear('div', 'bj-detalle-scroll');
  desliza.append(tabla);
  caja.replaceChildren(desliza, pie);
}
buscar.addEventListener('input', () => { paginaDetalle = 0; pintarDetalle(); });

async function eliminar(f: FilaAveria, boton: HTMLButtonElement) {
  if (!confirm(`¿Eliminar la novedad de ${f.cd} del ${fecha(f.dia)} (${f.causa}${f.sku ? `, SKU ${f.sku}` : ''})?`)) return;
  boton.disabled = true;
  try {
    const r = await fetch(`/api/formularios/respuestas/${encodeURIComponent(f.id)}`, { method: 'DELETE' });
    if (r.status === 401) { location.replace('/'); return; }
    const cuerpo = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(cuerpo.error || 'No se pudo eliminar. Reintenta en un momento.');
    anuncio.textContent = 'Novedad eliminada.';
    avance(`Se eliminó la novedad de ${f.cd} del ${fecha(f.dia)}.`, 'ok');
    await cargar();
  } catch (falla) {
    boton.disabled = false;
    avance(`No se eliminó la novedad: ${falla instanceof TypeError ? SIN_CONEXION : (falla as Error).message}`, 'error');
  }
}

function pintarResumen(r: ResultadoAverias) {
  const t = r.tarjetas;
  const partes = [periodo(), t.novedades ? plural(t.novedades, 'novedad', 'novedades') : 'sin novedades'];
  if (t.unidades) partes.push(`${entero(t.unidades)} unidades afectadas`);
  if (t.afectadas) partes.push(`${entero(t.afectadas)} estibas afectadas`);
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = partes.join(' · ');
}

function pintar() {
  if (!filas) return;
  resultado = calcularAverias(filas, filtro);
  pintarResumen(resultado);
  pintarTarjetas(resultado);
  pintarGraficos(resultado);
  pintarDetalle();
}
let temporizador = 0;
function recalcular(espera = 100) {
  document.body.classList.add('t1-calculando');
  clearTimeout(temporizador);
  temporizador = window.setTimeout(() => { try { pintar(); } finally { document.body.classList.remove('t1-calculando'); } }, espera);
}

// ---------- Filtros ----------

type Lista = 'cds' | 'origenes' | 'causas';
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
  todos.addEventListener('click', () => { filtro[cual] = []; paginaDetalle = 0; pintarFiltros(); recalcular(); });
  panel.addEventListener('keydown', e => { if (e.key === 'Escape') { abrir(false); boton.focus(); } });
  lista.addEventListener('change', e => {
    const casilla = e.target as HTMLInputElement;
    const elegidos = filtro[cual];
    const i = elegidos.indexOf(casilla.value);
    if (casilla.checked && i < 0) elegidos.push(casilla.value);
    if (!casilla.checked && i >= 0) elegidos.splice(i, 1);
    elegidos.sort(porTexto);
    paginaDetalle = 0;
    pintarFiltros();
    recalcular();
  });
  document.addEventListener('pointerdown', e => { if (!panel.hidden && !raiz.contains(e.target as Node)) abrir(false); });
  return { boton, valor, lista };
}
const multis: Record<Lista, ReturnType<typeof crearMulti>> = {
  cds: crearMulti('avMultiCds', 'avCdsEt', 'cds', 'Todos los CD'),
  origenes: crearMulti('avMultiOrigenes', 'avOrigenesEt', 'origenes', 'Todos los orígenes'),
  causas: crearMulti('avMultiCausas', 'avCausasEt', 'causas', 'Todas las causas'),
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
  for (const cual of ['cds', 'origenes', 'causas'] as const) {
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
  paginaDetalle = 0;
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
  paginaDetalle = 0;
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
  const lista = porId('avActivos');
  const nombres: Record<Lista, string> = { cds: 'CD', origenes: 'Origen', causas: 'Causa' };
  const activos = (['cds', 'origenes', 'causas'] as const).flatMap(cual => filtro[cual].map(v => [cual, v] as const));
  lista.hidden = !activos.length;
  lista.replaceChildren(...activos.map(([cual, valor]) => {
    const li = crear('li');
    const b = crear('button', 't1-activo');
    b.type = 'button';
    b.setAttribute('aria-label', `Quitar filtro ${nombres[cual]}: ${valor}`);
    b.append(crear('span', undefined, `${nombres[cual]}: ${valor}`), icono('M7 7l10 10M17 7 7 17'));
    b.addEventListener('click', () => { alternar(cual, valor); porId<HTMLButtonElement>('avLimpiar').focus(); });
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
campoMedida.addEventListener('change', () => {
  medida = (['novedades', 'unidades', 'afectadas'] as const).find(m => m === campoMedida.value) ?? 'novedades';
  anuncio.textContent = `Los gráficos muestran ${NOMBRE_MEDIDA[medida].toLowerCase()}.`;
  recalcular(0);
});
porId('avLimpiar').addEventListener('click', () => {
  filtro.cds = []; filtro.origenes = []; filtro.causas = [];
  rangoInicial();
  rangoPorDefecto = true;
  paginaDetalle = 0;
  anuncio.textContent = 'Se quitaron los filtros.';
  pintarFiltros();
  recalcular();
});

// ---------- Carga de datos ----------

const formulario = buscarFormulario('averias')!;
const preguntas = preguntasDe(formulario);

function mostrarVacio(sinDatos: boolean) {
  porId('avVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('.av-kpis')!.hidden = sinDatos;
  document.querySelector<HTMLElement>('#avFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

let firma = '';
async function pedirRegistros(): Promise<{ registros: RegistroAveria[]; truncado: boolean }> {
  const r = await fetch(`/api/formularios/respuestas?formulario=${encodeURIComponent(formulario.id)}`);
  if (r.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  const cuerpo = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(cuerpo.error || 'No se pudieron consultar las averías registradas.');
  return { registros: (cuerpo.respuestas ?? []) as RegistroAveria[], truncado: cuerpo.truncado === true };
}
const firmaDe = (registros: readonly RegistroAveria[]) => `${registros.length}|${registros[0]?.id ?? ''}|${registros.at(-1)?.id ?? ''}`;

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const traidos = await pedirRegistros();
      firma = firmaDe(traidos.registros);
      truncado = traidos.truncado;
      const todas = filasDeAverias(traidos.registros);
      porId('avHeroDatos').textContent = todas.length ? `${plural(todas.length, 'novedad registrada', 'novedades registradas')} en la app` : 'Sin novedades registradas';
      if (!todas.length) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay novedades: regístralas con «Registrar avería».';
        return;
      }
      filas = todas;
      opciones = opcionesAverias(filas);
      for (const cual of ['cds', 'origenes', 'causas'] as const) filtro[cual] = filtro[cual].filter(v => opciones![cual].includes(v));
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

// El aviso de lo que pasó al registrar o eliminar una novedad.
const progreso = porId('avProgreso');
const progresoTexto = porId('avProgresoTexto');
function avance(textoAviso: string, tipo: '' | 'ok' | 'error' = '') {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progresoTexto.textContent = textoAviso;
}
/** Cada 2 minutos (y al volver a la pestaña), si otro CD registró algo, se vuelve a pintar. */
async function revisarCambios() {
  if (cargando || document.hidden || dialogo.open) return;
  try {
    const traidos = await pedirRegistros();
    if (firmaDe(traidos.registros) !== firma && !cargando) await cargar();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCambios(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCambios(); });

// ---------- El formulario (las mismas preguntas del Forms) ----------

const dialogo = porId<HTMLDialogElement>('avFormulario');
const form = porId<HTMLFormElement>('avForm');
const listaPreguntas = porId('avFPreguntas');
const estado = porId('avFEstado');
const botonEnviar = porId<HTMLButtonElement>('avFEnviar');
porId('avFTitulo').textContent = formulario.titulo;
porId('avFDesc').textContent = formulario.descripcion ?? '';
/** Largo máximo de cada respuesta de texto (las placas, sin espacios y en mayúscula). */
const LARGO: Record<string, number> = { placa: 10, trailer: 10, transporte: 30, sku: 30 };
const PISTA: Record<string, string> = { placa: 'Ej.: ABC123', trailer: 'Ej.: R12345', transporte: 'Número del transporte', sku: 'Código del SKU' };

/** Arma las preguntas: listas desplegables, botones de opción, número, texto, párrafo y fecha (como el Forms). */
function armarFormulario() {
  listaPreguntas.replaceChildren(...preguntas.map((p, i) => {
    const li = crear('li', 'ce-pregunta');
    li.dataset.id = p.id;
    const idControl = `avF_${p.id}`;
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
        et.append(r, crear('span', undefined, o === 'Si' ? 'Sí' : o));
        grupo.append(et);
      }
      control = grupo;
    } else if (p.tipo === 'parrafo') {
      const t = crear('textarea', 'ce-control');
      t.id = idControl;
      t.rows = 3;
      t.maxLength = 1000;
      t.placeholder = 'Escribe tu respuesta';
      control = t;
    } else {
      const e = crear('input', 'ce-control');
      e.id = idControl;
      e.type = p.tipo === 'numero' ? 'number' : p.tipo === 'fecha' ? 'date' : 'text';
      if (p.tipo === 'numero') { e.min = String(p.minimo ?? 0); e.step = p.entero ? '1' : 'any'; e.inputMode = 'numeric'; e.placeholder = 'Escribe un número'; }
      if (p.tipo === 'texto') { e.maxLength = LARGO[p.id] ?? 100; e.placeholder = PISTA[p.id] ?? 'Escribe tu respuesta'; e.autocomplete = 'off'; }
      if (p.id === 'fecha') e.max = hoyColombia();
      if (p.id === 'placa' || p.id === 'trailer') e.addEventListener('input', () => { e.value = e.value.toUpperCase().replace(/\s+/g, ''); });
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
  const radios = form.querySelectorAll<HTMLInputElement>(`input[name="avF_${id}"]`);
  if (radios.length) return [...radios].find(r => r.checked)?.value ?? '';
  return form.querySelector<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(`#avF_${id}`)?.value ?? '';
}
function abrirFormulario() {
  form.reset();
  const campoFecha = form.querySelector<HTMLInputElement>('#avF_fecha');
  if (campoFecha) { campoFecha.max = hoyColombia(); campoFecha.value = hoyColombia(); }
  // Si la página está filtrada por un solo CD, ya viene elegido.
  const cd = form.querySelector<HTMLSelectElement>('#avF_destino');
  if (cd && filtro.cds.length === 1 && [...cd.options].some(o => o.value === filtro.cds[0])) cd.value = filtro.cds[0];
  for (const e of form.querySelectorAll('.ce-pregunta-error')) e.textContent = '';
  for (const e of form.querySelectorAll('.ce-pregunta')) e.classList.remove('ce-con-error');
  estado.textContent = '';
  estado.dataset.tipo = '';
  dialogo.showModal();
  form.querySelector<HTMLElement>('select, input')?.focus();
}
let enviando = false;
form.addEventListener('submit', async e => {
  e.preventDefault();
  if (enviando) return;
  const respuestas: Record<string, unknown> = {};
  let primero: HTMLElement | null = null;
  const marcar = (id: string, mensaje: string) => {
    const li = listaPreguntas.querySelector<HTMLElement>(`[data-id="${id}"]`)!;
    li.querySelector<HTMLElement>('.ce-pregunta-error')!.textContent = mensaje;
    li.classList.toggle('ce-con-error', !!mensaje);
    if (mensaje) primero ??= li.querySelector<HTMLElement>('select, input, textarea');
  };
  for (const p of preguntas) {
    try {
      const v = normalizarValor(p, valorDe(p.id));
      if (p.id === 'fecha' && typeof v === 'string' && v > hoyColombia()) throw new Error('La fecha de recepción no puede ser después de hoy.');
      respuestas[p.id] = v;
      marcar(p.id, '');
    } catch (falla) {
      marcar(p.id, (falla as Error).message);
    }
  }
  const revisar = respuestas.estibas_revisar, afectadas = respuestas.estibas_afectadas;
  if (typeof revisar === 'number' && typeof afectadas === 'number' && afectadas > revisar) marcar('estibas_afectadas', 'Las estibas afectadas no pueden ser más que las estibas a revisar.');
  if (primero) { estado.dataset.tipo = 'error'; estado.textContent = 'Revisa las preguntas marcadas.'; (primero as HTMLElement).focus(); return; }
  enviando = true;
  botonEnviar.disabled = true;
  estado.dataset.tipo = '';
  estado.textContent = 'Enviando…';
  try {
    const r = await fetch('/api/formularios/respuestas', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ formulario: formulario.id, respuestas }) });
    if (r.status === 401) { location.replace('/'); return; }
    const cuerpo = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(cuerpo.error || 'No se pudo enviar. Reintenta en un momento.');
    dialogo.close();
    const textoAviso = `Avería registrada: ${respuestas.destino}, ${respuestas.causa}${respuestas.unidades ? ` (${entero(Number(respuestas.unidades))} unidades afectadas)` : ''}.`;
    anuncio.textContent = textoAviso;
    avance(textoAviso, 'ok');
    await cargar();
  } catch (falla) {
    estado.dataset.tipo = 'error';
    estado.textContent = falla instanceof TypeError ? SIN_CONEXION : (falla as Error).message;
  } finally {
    enviando = false;
    botonEnviar.disabled = false;
  }
});
for (const id of ['avRegistrar', 'avVacioRegistrar']) porId(id).addEventListener('click', abrirFormulario);
for (const id of ['avFCerrar', 'avFCancelar']) porId(id).addEventListener('click', () => dialogo.close());

void cargar();

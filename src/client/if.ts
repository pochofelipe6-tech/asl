// Módulo IF (Índice de Frescura por almacén): los archivos que manda cada CD con sus lotes (producto, cantidad y fecha
// de vencimiento). Se suben todos los de un día de una vez (se elige el día), quedan guardados juntos por día y se ven
// con indicadores y gráficas, en vez de abrir los archivos uno por uno. Las reglas (lectura de los archivos, rangos de
// días, HL y cajas con Base Datos) están en src/shared/if-cd.ts; aquí solo se dibuja. Tema, usuario y salida: modulos.ts.
import * as XLSX from 'xlsx';
import { porId } from './dom';
import { comprimir } from './alta-base-datos';
import { consultarEstados, pedirBaseDatos, SIN_CONEXION } from './inventario-comun';
import { DIAS_SEMANA, MESES, diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';
import { semanaDeDia } from '../shared/inventario';
import {
  RANGOS_IF, columnasDeDia, enUnidades, filasIf, juntarDia, leerArchivoIf, lecturasDelDia, maestrosIf, rangoIf,
} from '../shared/if-cd';
import type { ColumnasIf, FilaIf, LecturaIf, MaestrosIf, RangoIf } from '../shared/if-cd';
import { COLUMNAS_EXCEL } from '../shared/excel';

// ---------- Formatos ----------

const cifra = (n: number) => Math.round(n).toLocaleString('es-CO');
const hl = (n: number) => n.toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const pct = (parte: number, total: number) => (total ? `${(parte / total * 100).toLocaleString('es-CO', { maximumFractionDigits: 1 })} %` : '—');
const formatoFecha = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' });
const fecha = (dia: number) => formatoFecha.format(fechaDeDia(dia));
const mayuscula = (t: string) => t.charAt(0).toUpperCase() + t.slice(1);
const fechaLarga = (dia: number) => `${mayuscula(DIAS_SEMANA[fechaDeDia(dia).getUTCDay()])}, ${fecha(dia)}`;
const plural = (n: number, uno: string, varios: string) => `${cifra(n)} ${n === 1 ? uno : varios}`;
const formatoMomento = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
const porTexto = new Intl.Collator('es', { numeric: true }).compare;
const hoyComoDia = () => { const a = new Date(); return diaDeIso(`${a.getFullYear()}-${String(a.getMonth() + 1).padStart(2, '0')}-${String(a.getDate()).padStart(2, '0')}`); };

function crear<K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] {
  const el = document.createElement(etiqueta);
  if (clase) el.className = clase;
  if (texto !== undefined) el.textContent = texto;
  return el;
}
const SVG = 'http://www.w3.org/2000/svg';
function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [nombre, valor] of Object.entries(atributos)) el.setAttribute(nombre, String(valor));
  if (texto !== undefined) el.textContent = texto;
  return el;
}

// ---------- Rangos ----------

/** Del más urgente (rojo) al más fresco (verde). */
const COLOR_RANGO: Record<RangoIf, string> = {
  Vencido: '#b91c1c', '0': '#dc2626', '0-15 Dias': '#ef4444', '15-30 Dias': '#f97316', '30-35 Dias': '#f59e0b',
  '35-45 Dias': '#eab308', '45-60 Dias': '#84cc16', '60-90 Dias': '#22c55e', '>90 Dias': '#15803d',
};
const NOMBRE_RANGO: Record<RangoIf, string> = {
  Vencido: 'Vencido', '0': 'Vence hoy', '0-15 Dias': '1 a 14 días', '15-30 Dias': '15 a 29 días', '30-35 Dias': '30 a 34 días',
  '35-45 Dias': '35 a 45 días', '45-60 Dias': '46 a 59 días', '60-90 Dias': '60 a 89 días', '>90 Dias': '90 días o más',
};
/** Menos de 30 días para vencer (sin los vencidos): vence hoy, 1 a 14 y 15 a 29. */
const EN_RIESGO = new Set<RangoIf>(['0', '0-15 Dias', '15-30 Dias']);

// ---------- Estado ----------

interface Carga { archivo: string; filas: number; desde: string; hasta: string; usuario_nombre: string | null; creado_en: string; cargas?: number }
interface Filtro { dia: number | null; cd: string; linea: string; empaque: string; rango: string }

let carga: Carga | null = null;
let columnas: ColumnasIf | null = null;
let maestros: MaestrosIf = { material: new Map(), cd: new Map() };
let sinBaseDatos = false;
let filas: FilaIf[] = [];
let dias: number[] = [];
const filtro: Filtro = { dia: null, cd: '', linea: '', empaque: '', rango: '' };
let cargando: Promise<void> | null = null;

const resumenTexto = porId('ifResumen');
const anuncio = porId('ifAnuncio');
const tablero = porId('ifTablero');
const campo = {
  dia: porId<HTMLSelectElement>('ifDia'), cd: porId<HTMLSelectElement>('ifCd'), linea: porId<HTMLSelectElement>('ifLinea'),
  empaque: porId<HTMLSelectElement>('ifEmpaque'), rango: porId<HTMLSelectElement>('ifRango'),
};

// ---------- Datos ----------

const ALMACEN = 'if-datos';
async function pedirDatos(c: Carga): Promise<ColumnasIf> {
  const ruta = '/api/if/datos/if_cd';
  const url = `${ruta}?v=${encodeURIComponent(c.creado_en)}`;
  const almacen = 'caches' in window ? await caches.open(ALMACEN).catch(() => null) : null;
  const guardada = await almacen?.match(url).catch(() => undefined);
  if (guardada) { try { return await guardada.json() as ColumnasIf; } catch { /* Copia dañada: se descarga de nuevo. */ } }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) { const cuerpo = await respuesta.json().catch(() => ({})); throw new Error(cuerpo.error || 'No se pudo consultar el IF.'); }
  if (almacen) {
    try {
      for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === ruta) await almacen.delete(vieja);
      await almacen.put(url, respuesta.clone());
    } catch { /* Sin espacio para la copia: la página funciona igual. */ }
  }
  return respuesta.json() as Promise<ColumnasIf>;
}
/** Base Datos (Fuente y CDs): descripción, factor, HL por unidad, empaque, línea, vida útil y gerencia de cada CD. */
async function cargarMaestros() {
  try {
    const estados = await consultarEstados();
    const base = estados.baseDatos ? await pedirBaseDatos(estados.baseDatos) : null;
    maestros = maestrosIf(base);
    sinBaseDatos = !maestros.material.size;
  } catch { maestros = { material: new Map(), cd: new Map() }; sinBaseDatos = true; }
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const [respuesta] = await Promise.all([fetch('/api/if/estado'), maestros.material.size ? Promise.resolve() : cargarMaestros()]);
      if (respuesta.status === 401) { location.replace('/'); return; }
      const estado = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) throw new Error(estado.error || 'No se pudo consultar el IF.');
      carga = estado.if_cd ?? null;
      pintarCarga();
      if (!carga) { columnas = null; filas = []; dias = []; mostrarVacio(true); resumenTexto.textContent = 'Aún no hay IF guardado: sube los archivos de los CD.'; return; }
      columnas = await pedirDatos(carga);
      filas = filasIf(columnas, maestros);
      dias = [...new Set(columnas.fecha)].sort((a, b) => b - a);
      if (filtro.dia === null || !dias.includes(filtro.dia)) filtro.dia = dias[0];
      mostrarVacio(false);
      armarFiltros();
      pintar();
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

function pintarCarga() {
  porId('ifHeroDatos').textContent = carga
    ? `Guardado: ${plural(carga.filas, 'lote', 'lotes')} del ${fecha(diaDeIso(carga.desde))} al ${fecha(diaDeIso(carga.hasta))} · última carga: ${carga.archivo}, por ${carga.usuario_nombre || 'sin nombre'} el ${formatoMomento.format(new Date(carga.creado_en))}`
    : 'Sin datos cargados';
}
function mostrarVacio(sinDatos: boolean) {
  porId('ifVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('.if-kpis')!.hidden = sinDatos;
  document.querySelector<HTMLElement>('#ifFiltros .t1-filtros-fila')!.hidden = sinDatos;
  porId<HTMLButtonElement>('ifDescargar').disabled = sinDatos;
}

// ---------- Filtros ----------

function opciones(select: HTMLSelectElement, todas: string, valores: readonly [string, string][], actual: string) {
  select.replaceChildren(new Option(todas, ''), ...valores.map(([v, t]) => new Option(t, v)));
  select.value = valores.some(([v]) => v === actual) ? actual : '';
}
function armarFiltros() {
  campo.dia.replaceChildren(...dias.map(d => new Option(fechaLarga(d), String(d))));
  campo.dia.value = String(filtro.dia);
  const delDia = filas.filter(f => f.fecha === filtro.dia);
  const unicos = (k: keyof FilaIf) => [...new Set(delDia.map(f => String(f[k])).filter(Boolean))].sort(porTexto);
  const cds = [...new Set(delDia.map(f => f.nombreCd))].sort(porTexto).map(n => [n, n] as [string, string]);
  opciones(campo.cd, 'Todos los CD', cds, filtro.cd);
  opciones(campo.linea, 'Todas las líneas', unicos('linea').map(x => [x, x]), filtro.linea);
  opciones(campo.empaque, 'Todos los empaques', unicos('empaque').map(x => [x, x]), filtro.empaque);
  opciones(campo.rango, 'Todos los rangos', RANGOS_IF.map(r => [r, NOMBRE_RANGO[r]]), filtro.rango);
  filtro.cd = campo.cd.value; filtro.linea = campo.linea.value; filtro.empaque = campo.empaque.value; filtro.rango = campo.rango.value;
}
campo.dia.addEventListener('change', () => { filtro.dia = Number(campo.dia.value); armarFiltros(); pintar(); });
for (const k of ['cd', 'linea', 'empaque', 'rango'] as const) campo[k].addEventListener('change', () => { filtro[k] = campo[k].value; pintar(); });
porId('ifLimpiar').addEventListener('click', () => { filtro.cd = filtro.linea = filtro.empaque = filtro.rango = ''; armarFiltros(); pintar(); });
const elegir = (k: 'cd' | 'rango', valor: string) => { filtro[k] = filtro[k] === valor ? '' : valor; campo[k].value = filtro[k]; pintar(); };

/** Las filas del día con los filtros (sin el de rango, si sinRango: la barra de rangos los muestra todos). */
function filtradas(sinRango = false): FilaIf[] {
  return filas.filter(f => f.fecha === filtro.dia && (!filtro.cd || f.nombreCd === filtro.cd) && (!filtro.linea || f.linea === filtro.linea)
    && (!filtro.empaque || f.empaque === filtro.empaque) && (sinRango || !filtro.rango || f.rango === filtro.rango));
}

// ---------- Pintar ----------

function pintar() {
  if (filtro.dia === null) return;
  const lista = filtradas();
  const total = lista.reduce((s, f) => s + f.hl, 0);
  const suma = (p: (f: FilaIf) => boolean) => lista.reduce((s, f) => s + (p(f) ? f.hl : 0), 0);
  const vencido = suma(f => f.rango === 'Vencido'), riesgo = suma(f => EN_RIESGO.has(f.rango)), fresco = suma(f => f.rango === '>90 Dias');
  porId('ifKpiHl').textContent = hl(total);
  porId('ifKpiHlNota').textContent = `${plural(lista.length, 'lote', 'lotes')} · ${cifra(lista.reduce((s, f) => s + f.cajas, 0))} cajas`;
  const cdsDia = new Set(filas.filter(f => f.fecha === filtro.dia).map(f => f.nombreCd));
  porId('ifKpiCds').textContent = cifra(cdsDia.size);
  const faltan = cdsEsperados(filtro.dia).filter(cd => !cdsDia.has(cd));
  porId('ifKpiCdsNota').textContent = faltan.length ? `Faltan: ${faltan.join(', ')}` : 'No falta ninguno de los días anteriores';
  porId('ifKpiVencido').textContent = hl(vencido);
  porId('ifKpiVencidoNota').textContent = `${pct(vencido, total)} de los HL`;
  porId('ifKpiRiesgo').textContent = hl(riesgo);
  porId('ifKpiRiesgoNota').textContent = `${pct(riesgo, total)} de los HL`;
  porId('ifKpiFresco').textContent = hl(fresco);
  porId('ifKpiFrescoNota').textContent = `${pct(fresco, total)} de los HL`;
  resumenTexto.dataset.tipo = sinBaseDatos ? 'aviso' : '';
  resumenTexto.textContent = `${fechaLarga(filtro.dia)} · ${plural(cdsDia.size, 'CD', 'CD')} · ${plural(lista.length, 'lote', 'lotes')}`
    + (sinBaseDatos ? ' · Sin Base Datos guardada: los HL quedan en 0 (súbela en Carga de datos).' : '');
  pintarRangos();
  pintarTop(lista);
  pintarCds();
  pintarTablaCd();
  pintarLotes();
}
/** Los CD que reportaron en los 7 días guardados anteriores al elegido: si hoy no está alguno, se dice que falta. */
function cdsEsperados(dia: number): string[] {
  const antes = dias.filter(d => d < dia).slice(0, 7);
  return [...new Set(filas.filter(f => antes.includes(f.fecha)).map(f => f.nombreCd))].sort(porTexto);
}

/** Barras verticales: HL por rango (con los filtros, menos el de rango). Tocar una barra filtra por ese rango. */
function pintarRangos() {
  const caja = porId('ifGRango');
  const lista = filtradas(true);
  const valores = RANGOS_IF.map(r => ({ r, v: lista.reduce((s, f) => s + (f.rango === r ? f.hl : 0), 0) }));
  const total = valores.reduce((s, x) => s + x.v, 0);
  porId('ifGRangoS').textContent = `${hl(total)} HL en total`;
  const ancho = Math.max(320, Math.floor(caja.clientWidth || 560)), alto = 240, abajo = 44, arriba = 22;
  const tope = Math.max(1, ...valores.map(x => x.v));
  const paso = ancho / valores.length, barra = Math.min(46, paso * 0.62);
  const svg = nodo('svg', { viewBox: `0 0 ${ancho} ${alto}`, class: 'bj-svg if-svg', role: 'img', 'aria-label': 'HL por rango de días para vencer' });
  valores.forEach((x, i) => {
    const h = (alto - abajo - arriba) * (x.v / tope);
    const cx = paso * i + paso / 2;
    const g = nodo('g', { class: `if-barra${filtro.rango === x.r ? ' bj-elegida' : filtro.rango ? ' bj-atenuada' : ''}`, tabindex: 0, role: 'button', 'aria-label': `${NOMBRE_RANGO[x.r]}: ${hl(x.v)} HL (${pct(x.v, total)})` });
    g.append(nodo('title', {}, `${NOMBRE_RANGO[x.r]}: ${hl(x.v)} HL · ${pct(x.v, total)}`));
    g.append(nodo('rect', { x: cx - barra / 2, y: alto - abajo - h, width: barra, height: Math.max(h, x.v ? 2 : 0), rx: 4, fill: COLOR_RANGO[x.r] }));
    if (x.v) g.append(nodo('text', { x: cx, y: alto - abajo - h - 6, 'text-anchor': 'middle', class: 'bj-cifra' }, hl(x.v)));
    g.append(nodo('text', { x: cx, y: alto - abajo + 16, 'text-anchor': 'middle', class: 'bj-eje-cat' }, x.r === '>90 Dias' ? '≥ 90' : x.r === 'Vencido' ? 'Vencido' : x.r === '0' ? 'Hoy' : x.r.replace(' Dias', '')));
    g.append(nodo('text', { x: cx, y: alto - abajo + 31, 'text-anchor': 'middle', class: 'bj-eje-cat if-pct' }, pct(x.v, total)));
    g.addEventListener('click', () => elegir('rango', x.r));
    g.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); elegir('rango', x.r); } });
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** Barras horizontales: los 10 productos con más HL a menos de 30 días (con los filtros). */
function pintarTop(lista: readonly FilaIf[]) {
  const caja = porId('ifGTop');
  const por = new Map<string, { nombre: string; v: number; cds: Set<string> }>();
  for (const f of lista) {
    if (!EN_RIESGO.has(f.rango)) continue;
    const x = por.get(f.material) ?? { nombre: `${f.material} · ${f.descripcion || 'sin descripción'}`, v: 0, cds: new Set<string>() };
    x.v += f.hl; x.cds.add(f.nombreCd); por.set(f.material, x);
  }
  const top = [...por.values()].sort((a, b) => b.v - a.v).slice(0, 10);
  porId('ifGTopS').textContent = top.length ? 'Vencen hoy o en 1 a 29 días' : '';
  if (!top.length) { caja.replaceChildren(crear('p', 't1-grafico-vacio', 'Ningún lote vence en menos de 30 días con estos filtros.')); return; }
  const maximo = top[0].v;
  const ul = crear('ul', 'if-top');
  for (const x of top) {
    const li = crear('li');
    li.title = `${x.nombre}: ${hl(x.v)} HL · ${[...x.cds].sort(porTexto).join(', ')}`;
    const barra = crear('span', 'if-top-barra'); barra.style.width = `${Math.max(2, x.v / maximo * 100)}%`;
    li.append(crear('span', 'if-top-nombre', x.nombre), crear('span', 'if-top-pista', ''), crear('strong', 'if-top-valor', hl(x.v)));
    li.querySelector('.if-top-pista')!.append(barra);
    ul.append(li);
  }
  caja.replaceChildren(ul);
}

/** Una barra 100 % por CD con la parte de sus HL en cada rango (con los filtros, menos el de CD y rango). */
function pintarCds() {
  porId('ifLeyenda').replaceChildren(...RANGOS_IF.map(r => { const li = crear('li'); const i = crear('i'); i.style.background = COLOR_RANGO[r]; li.append(i, NOMBRE_RANGO[r]); return li; }));
  const base = filas.filter(f => f.fecha === filtro.dia && (!filtro.linea || f.linea === filtro.linea) && (!filtro.empaque || f.empaque === filtro.empaque));
  const por = new Map<string, { nombre: string; total: number; r: Map<RangoIf, number> }>();
  for (const f of base) {
    const x = por.get(f.nombreCd) ?? { nombre: f.nombreCd, total: 0, r: new Map<RangoIf, number>() };
    x.total += f.hl; x.r.set(f.rango, (x.r.get(f.rango) ?? 0) + f.hl); por.set(f.nombreCd, x);
  }
  const caja = porId('ifGCd');
  if (!por.size) { caja.replaceChildren(crear('p', 't1-grafico-vacio', 'Sin lotes con estos filtros.')); return; }
  const lista = [...por].sort((a, b) => {
    const malo = (x: typeof a[1]) => ((x.r.get('Vencido') ?? 0) + [...EN_RIESGO].reduce((s, r) => s + (x.r.get(r) ?? 0), 0)) / (x.total || 1);
    return malo(b[1]) - malo(a[1]);
  });
  const ul = crear('ul', 'if-cd-lista');
  for (const [cd, x] of lista) {
    const li = crear('li', `if-cd-fila${filtro.cd === cd ? ' bj-elegida' : filtro.cd ? ' bj-atenuada' : ''}`);
    const boton = crear('button', 'if-cd-boton');
    boton.type = 'button';
    boton.setAttribute('aria-label', `${x.nombre}: ${hl(x.total)} HL. ${RANGOS_IF.filter(r => x.r.get(r)).map(r => `${NOMBRE_RANGO[r]} ${pct(x.r.get(r)!, x.total)}`).join(', ')}. Filtrar por este CD.`);
    const pila = crear('span', 'if-pila');
    for (const r of RANGOS_IF) {
      const v = x.r.get(r) ?? 0;
      if (!v) continue;
      const parte = crear('span', 'if-pila-parte'); parte.style.width = `${v / (x.total || 1) * 100}%`; parte.style.background = COLOR_RANGO[r];
      parte.title = `${x.nombre} · ${NOMBRE_RANGO[r]}: ${hl(v)} HL (${pct(v, x.total)})`;
      pila.append(parte);
    }
    boton.append(crear('span', 'if-cd-nombre', x.nombre), pila, crear('span', 'if-cd-total', `${hl(x.total)} HL`));
    boton.addEventListener('click', () => elegir('cd', cd));
    li.append(boton);
    ul.append(li);
  }
  caja.replaceChildren(ul);
}

function tabla(titulos: readonly [string, string?][], filasTabla: readonly (readonly (string | Node)[])[], clase = 't1-tabla'): HTMLTableElement {
  const t = crear('table', clase);
  const tr = t.createTHead().insertRow();
  for (const [texto, cl] of titulos) { const th = crear('th', cl, texto); th.scope = 'col'; tr.append(th); }
  const cuerpo = t.createTBody();
  for (const f of filasTabla) {
    const r = cuerpo.insertRow();
    f.forEach((x, i) => { const td = r.insertCell(); if (titulos[i][1]) td.className = titulos[i][1]!; td.append(x); });
  }
  return t;
}

/** Resumen por CD: lotes, productos, HL, cajas, porcentajes por rango y días promedio (ponderados por HL). */
function pintarTablaCd() {
  const lista = filtradas();
  const por = new Map<string, FilaIf[]>();
  for (const f of lista) { let l = por.get(f.nombreCd); if (!l) { l = []; por.set(f.nombreCd, l); } l.push(f); }
  const filasTabla = [...por].map(([, l]) => {
    const cd = [...new Set(l.map(f => f.cd))].sort(porTexto).join(', ');
    const total = l.reduce((s, f) => s + f.hl, 0);
    const parte = (p: (f: FilaIf) => boolean) => pct(l.reduce((s, f) => s + (p(f) ? f.hl : 0), 0), total);
    const dias = total ? l.reduce((s, f) => s + f.dias * f.hl, 0) / total : 0;
    return { cd, nombre: l[0].nombreCd, total, celdas: [`${l[0].nombreCd} (${cd})`, l[0].gerencia || '—', cifra(l.length), cifra(new Set(l.map(f => f.material)).size), hl(total), cifra(l.reduce((s, f) => s + f.cajas, 0)),
      parte(f => f.rango === 'Vencido'), parte(f => EN_RIESGO.has(f.rango)), parte(f => f.rango === '>90 Dias'), cifra(dias)] };
  }).sort((a, b) => porTexto(a.nombre, b.nombre));
  porId('ifTablaCdS').textContent = `${plural(filasTabla.length, 'CD', 'CD')} · días promedio para vencer, ponderados por HL`;
  porId('ifTablaCd').replaceChildren(tabla([['CD'], ['Gerencia'], ['Lotes', 'num'], ['Productos', 'num'], ['HL', 'num'], ['Cajas', 'num'], ['Vencido', 'num'], ['Menos de 30 días', 'num'], ['90 días o más', 'num'], ['Días promedio', 'num']], filasTabla.map(f => f.celdas)));
}

const MAX_LOTES = 400;
const buscar = porId<HTMLInputElement>('ifBuscar');
buscar.addEventListener('input', () => pintarLotes());
/** Los lotes, del que vence primero al último (con los filtros y la búsqueda). */
function pintarLotes() {
  const q = buscar.value.normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
  const lista = filtradas().filter(f => !q || `${f.material} ${f.descripcion} ${f.nombreCd} ${f.cd}`.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().includes(q))
    .sort((a, b) => a.dias - b.dias || porTexto(a.nombreCd, b.nombreCd));
  porId('ifLotesS').textContent = lista.length > MAX_LOTES ? `Los ${cifra(MAX_LOTES)} primeros de ${cifra(lista.length)} (del que vence primero al último)` : `${plural(lista.length, 'lote', 'lotes')}, del que vence primero al último`;
  const chip = (r: RangoIf) => { const s = crear('span', 'if-chip', NOMBRE_RANGO[r]); s.style.setProperty('--c', COLOR_RANGO[r]); return s; };
  porId('ifLotes').replaceChildren(tabla([['CD'], ['Producto'], ['Descripción'], ['Cantidad', 'num'], ['HL', 'num'], ['Vence', 'num'], ['Días', 'num'], ['Rango']],
    lista.slice(0, MAX_LOTES).map(f => [f.nombreCd, f.material, f.descripcion || '—', cifra(f.cantidad), hl(f.hl), fecha(f.vencimiento), cifra(f.dias), chip(f.rango)])));
}

// ---------- Descargar la Data IF del día (41 columnas, hoja Data) ----------

porId('ifDescargar').addEventListener('click', () => {
  if (filtro.dia === null) return;
  const hoy = hoyComoDia();
  const lista = filas.filter(f => f.fecha === filtro.dia);
  const fila = (f: FilaIf): (string | number | null)[] => {
    const v = fechaDeDia(f.vencimiento), e = fechaDeDia(f.fecha), actual = f.vencimiento - hoy;
    const valores: Record<string, string | number | null> = {
      'Fecha envio información': f.fecha, Llave: `${f.cd}${f.material}`, 'Código CD': f.cd, 'Código Material': Number(f.material) || f.material, Cantidad: f.cantidad,
      'Fecha Vencimiento': f.vencimiento, Usuario: null, 'Fecha Modificación': null, Material: f.descripcion, CD: f.nombreCd, Factor: f.factor || null,
      HL: f.hlUnidad || null, Hectolitros: f.hl, Cajas: f.cajas, Mes: v.getUTCMonth() + 1, 'Días Vencimiento': f.dias, 'Rango Días 1': f.rango, Día: e.getUTCDate(),
      Empaque: f.empaque, Línea: f.linea, 'USD/HL': null, 'Costo USD': null, Gerencia: f.gerencia, Semana: semanaDeDia(f.fecha), TRM: null,
      'Clase Envase': f.clase, 'Vencimiento 2': f.rango, 'Vida Útil': f.vidaUtil, 'Dias Venc Actual': actual, 'Venc Actual': rangoIf(actual),
      Logística: f.logistica, Ventas: f.ventas, 'Valor UN': null, 'Valor total': null, Canal: f.canal, Politica_Min_Dias: 0, Politica_Max_Dias: 0,
      'Mes 1': MESES[v.getUTCMonth()], Año: v.getUTCFullYear(),
    };
    // «Venta» va dos veces en la Data IF: las dos quedan vacías (no hay de dónde sacarlas).
    return COLUMNAS_EXCEL.map(c => (c === 'Venta' ? null : valores[c] ?? null));
  };
  const hoja = XLSX.utils.aoa_to_sheet([[...COLUMNAS_EXCEL], ...lista.map(fila)]);
  // Las fechas como fechas de Excel (columnas A, F y no las demás).
  for (let r = 1; r <= lista.length; r++) for (const c of [0, 5]) { const celda = hoja[XLSX.utils.encode_cell({ r, c })]; if (celda) celda.z = 'dd/mm/yyyy'; }
  const libro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(libro, hoja, 'Data');
  XLSX.writeFile(libro, `Data IF ${isoDeDia(filtro.dia)}.xlsx`);
  anuncio.textContent = `Se descargó la Data IF del ${fecha(filtro.dia)} con ${plural(lista.length, 'lote', 'lotes')}.`;
});

// ---------- Subir los archivos de un día ----------

/** El factor (unidades por caja) de un producto en Base Datos, para pasar a unidades lo que llega en cajas. */
const factorDe = (material: string) => maestros.material.get(material)?.factor || undefined;

const entrada = porId<HTMLInputElement>('ifArchivo');
const dialogo = porId<HTMLDialogElement>('ifRevisar');
const cuerpoDialogo = porId('ifRevisarCuerpo');
const botonGuardar = porId<HTMLButtonElement>('ifRevisarGuardar');
const textoGuardar = porId('ifRevisarGuardarTexto');
const progreso = porId('ifProgreso'), progresoTexto = porId('ifProgresoTexto');
let subiendo = false;

for (const id of ['ifSubir', 'ifVacioSubir']) porId(id).addEventListener('click', () => { if (!subiendo) entrada.click(); });
entrada.addEventListener('change', () => { const lista = [...(entrada.files ?? [])]; entrada.value = ''; if (lista.length) void revisarArchivos(lista); });

function avance(texto: string, tipo: '' | 'ok' | 'error' = '') { progreso.hidden = !texto; progreso.dataset.tipo = tipo; progresoTexto.textContent = texto; }

/** El día que dicen los nombres de los archivos («14.12.26», «14.12.2026»), si todos dicen el mismo. */
function diaDeNombres(nombres: readonly string[]): number | null {
  const encontrados = new Set<number>();
  for (const n of nombres) {
    const m = /(\d{1,2})[.\-_/](\d{1,2})[.\-_/](\d{2,4})/.exec(n);
    if (!m) continue;
    const a = Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]);
    const d = Date.UTC(a, Number(m[2]) - 1, Number(m[1]));
    if (Number.isFinite(d) && new Date(d).getUTCDate() === Number(m[1])) encontrados.add(Math.round(d / 86_400_000) + 25_569);
  }
  return encontrados.size === 1 ? [...encontrados][0] : null;
}

async function revisarArchivos(archivos: File[]) {
  subiendo = true;
  const lecturas: LecturaIf[] = [], errores: string[] = [];
  try {
    for (const [i, a] of archivos.entries()) {
      avance(`Leyendo ${a.name} (${i + 1} de ${archivos.length})…`);
      try { lecturas.push(await leerArchivoIf(a, a.name)); } catch (e) { errores.push((e as Error).message); }
    }
  } finally { subiendo = false; avance(''); }
  if (!lecturas.length) { avance(errores.join(' ') || 'No se pudo leer ningún archivo.', 'error'); return; }
  // Si dos archivos traen el mismo CD (San Andrés manda dos versiones), por defecto solo cuenta el primero.
  const incluir = lecturas.map(() => true);
  const vistos = new Set<string>();
  lecturas.forEach((l, i) => { if (l.cds.some(cd => vistos.has(cd))) incluir[i] = false; else l.cds.forEach(cd => vistos.add(cd)); });
  const v = { dia: diaDeNombres(archivos.map(a => a.name)) ?? hoyComoDia() - 1 };

  porId('ifRevisarDetalle').textContent = `${plural(lecturas.length, 'archivo', 'archivos')} · nada se guarda hasta que confirmes.`;
  const pintarRevision = () => {
    const zona = crear('div', 'wip-rev-fecha');
    const etiqueta = crear('label', 't1-campo');
    const campoDia = crear('input'); campoDia.type = 'date'; campoDia.id = 'ifRevDia'; campoDia.value = isoDeDia(v.dia); campoDia.required = true;
    campoDia.addEventListener('change', () => { if (campoDia.value) { v.dia = diaDeIso(campoDia.value); pintarRevision(); porId('ifRevDia').focus(); } });
    etiqueta.append(crear('span', 't1-etiqueta', 'Día del IF (fecha de envío de la información)'), campoDia);
    const guardadosDia = lecturasDelDia(columnas, v.dia);
    const cdsGuardados = new Set(guardadosDia.flatMap(l => l.registros.map(r => r.cd)));
    const elegidos = lecturas.filter((_, i) => incluir[i]);
    const cdsNuevos = new Set(elegidos.flatMap(l => l.cds));
    const nota = crear('p', 'wip-rev-nota', cdsGuardados.size
      ? `Ese día ya tiene ${plural(cdsGuardados.size, 'CD guardado', 'CD guardados')}: ${[...cdsGuardados].filter(cd => cdsNuevos.has(cd)).length ? `se reemplazan los que vuelven a venir (${[...cdsGuardados].filter(cd => cdsNuevos.has(cd)).join(', ')}) y ` : ''}se conservan los demás.`
      : 'Ese día aún no tiene IF guardado.');
    zona.append(etiqueta, nota);

    const lista = crear('ul', 'if-rev-lista');
    const repetidos = new Map<string, number>();
    lecturas.forEach((l, i) => { if (incluir[i]) for (const cd of l.cds) repetidos.set(cd, (repetidos.get(cd) ?? 0) + 1); });
    lecturas.forEach((l, i) => {
      const li = crear('li', 'if-rev-item');
      const marca = crear('label', 'wip-rev-check');
      const casilla = crear('input'); casilla.type = 'checkbox'; casilla.checked = incluir[i]; casilla.id = `ifRevArchivo${i}`;
      casilla.addEventListener('change', () => { incluir[i] = casilla.checked; pintarRevision(); porId(`ifRevArchivo${i}`).focus(); });
      const u = enUnidades(l, factorDe);
      const unidades = u.registros.reduce((s, r) => s + r.cantidad, 0);
      const hlArchivo = u.registros.reduce((s, r) => s + r.cantidad * (maestros.material.get(r.material)?.hl ?? 0), 0);
      const nombres = l.cds.map(cd => `${maestros.cd.get(cd)?.nombre || cd} (${cd})`).join(', ');
      marca.append(casilla, crear('strong', undefined, l.archivo));
      const detalle = crear('p', 'wip-rev-nota', `${nombres} · ${plural(l.registros.length, 'lote', 'lotes')} · ${cifra(unidades)} unidades · ${hl(hlArchivo)} HL${l.descartadas ? ` · ${plural(l.descartadas, 'fila no sirve', 'filas no sirven')} (${l.ejemplos[0]})` : ''}`);
      li.append(marca, detalle);
      if (l.enCajas) li.append(crear('p', 'wip-rev-nota', `La cantidad viene en cajas (columna «stock_quantity_sku»): se pasa a unidades con el factor de Base Datos${u.sinFactor ? `; ${plural(u.sinFactor, 'lote no tiene', 'lotes no tienen')} factor y queda${u.sinFactor === 1 ? '' : 'n'} como venía${u.sinFactor === 1 ? '' : 'n'}` : ''}.`));
      if (incluir[i] && l.cds.some(cd => (repetidos.get(cd) ?? 0) > 1)) {
        const aviso = crear('p', 'wip-rev-nota'); aviso.dataset.tipo = 'aviso';
        aviso.textContent = 'Otro archivo marcado trae el mismo CD: se contaría dos veces. Deja marcado solo uno.';
        li.append(aviso);
      } else if (!incluir[i] && l.cds.some(cd => lecturas.some((x, k) => k !== i && incluir[k] && x.cds.includes(cd)))) {
        li.append(crear('p', 'wip-rev-nota', 'No se guarda: otro archivo marcado trae el mismo CD. Márcalo si es este el que vale (y desmarca el otro).'));
      }
      lista.append(li);
    });
    for (const e of errores) { const p = crear('p', 'wip-rev-nota', e); p.dataset.tipo = 'aviso'; lista.append(p); }
    if (sinBaseDatos) { const p = crear('p', 'wip-rev-nota', 'No hay Base Datos guardada: los lotes se guardan, pero los HL y las descripciones salen cuando la subas en Carga de datos.'); p.dataset.tipo = 'aviso'; lista.append(p); }
    cuerpoDialogo.replaceChildren(zona, lista);
    const hayRepetidos = [...repetidos.values()].some(n => n > 1);
    botonGuardar.disabled = !elegidos.length || hayRepetidos;
    textoGuardar.textContent = hayRepetidos ? 'Hay CD repetidos' : `Guardar ${plural(cdsNuevos.size, 'CD', 'CD')} del ${fecha(v.dia)}`;
  };
  pintarRevision();

  const guardar = async () => {
    const elegidos = lecturas.filter((_, i) => incluir[i]);
    if (!elegidos.length) return;
    botonGuardar.disabled = true; textoGuardar.textContent = 'Guardando…';
    try {
      const dia = juntarDia(lecturasDelDia(columnas, v.dia), elegidos.map(l => ({ archivo: l.archivo, registros: enUnidades(l, factorDe).registros })));
      const datos = columnasDeDia(v.dia, dia);
      const cuerpo = await comprimir(JSON.stringify(datos));
      const respuesta = await fetch('/api/if/cargar/if_cd', {
        method: 'POST', body: cuerpo,
        headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(`IF ${fecha(v.dia)} · ${plural(elegidos.length, 'archivo', 'archivos')}`) },
      });
      if (respuesta.status === 401) { location.replace('/'); return; }
      const r = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) throw new Error(r.error || 'No se pudo guardar.');
      dialogo.close();
      filtro.dia = v.dia;
      avance(`Listo: IF del ${fecha(v.dia)} guardado (${plural(new Set(datos.cds).size, 'CD', 'CD')}, ${plural(datos.fecha.length, 'lote', 'lotes')}).`, 'ok');
      await cargar();
    } catch (error) {
      textoGuardar.textContent = 'Reintentar';
      botonGuardar.disabled = false;
      const p = crear('p', 'wip-rev-nota', error instanceof TypeError ? SIN_CONEXION : (error as Error).message); p.dataset.tipo = 'aviso';
      cuerpoDialogo.append(p);
    }
  };
  botonGuardar.onclick = () => void guardar();
  dialogo.showModal();
}
for (const id of ['ifRevisarX', 'ifRevisarCancelar']) porId(id).addEventListener('click', () => dialogo.close());

void cargar();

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
import { CDS_REGIONAL_NORTE } from '../shared/formularios';
import { fotoDeCd } from './fotos-cd';
import type { FotoCd } from './fotos-cd';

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
const sinTildes = (t: string) => t.normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const SVG = 'http://www.w3.org/2000/svg';
function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [nombre, valor] of Object.entries(atributos)) el.setAttribute(nombre, String(valor));
  if (texto !== undefined) el.textContent = texto;
  return el;
}

// ---------- Ventanita de detalle (al pasar el mouse) ----------

interface FilaTip { nombre: string; valor: string; color?: string; fuerte?: boolean }
const tip = porId('ifTip');
function mostrarTip(titulo: string, filasTip: readonly FilaTip[], x: number, y: number, pista?: string) {
  const lista = crear('dl', 't1-tip-filas');
  for (const f of filasTip) {
    const dt = crear('dt', f.fuerte ? 't1-tip-total' : undefined);
    if (f.color) { const i = crear('i', 'if-tip-clave'); i.style.setProperty('--c', f.color); dt.append(i); }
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
/** La ventanita sale al pasar el mouse y también al llegar con el teclado (Tab), encima del elemento. */
function conTip(el: Element, datos: () => [string, readonly FilaTip[], string?]) {
  el.addEventListener('pointermove', e => { const [t, f, p] = datos(); mostrarTip(t, f, (e as PointerEvent).clientX, (e as PointerEvent).clientY, p); });
  el.addEventListener('pointerleave', ocultarTip);
  el.addEventListener('focus', () => { const r = el.getBoundingClientRect(); const [t, f, p] = datos(); mostrarTip(t, f, r.left + r.width / 2, r.top, p); });
  el.addEventListener('blur', ocultarTip);
}

// ---------- Panel de detalle (CD que reportaron y detalle por rango) ----------

const panel = porId<HTMLDialogElement>('ifPanel');
const ICONO_PIN = '<path d="M12 21s-6.5-5.6-6.5-11a6.5 6.5 0 0 1 13 0c0 5.4-6.5 11-6.5 11z"/><circle cx="12" cy="10" r="2.4"/>';
const ICONO_BARRAS = '<path d="M6 20V11M12 20V5M18 20v-6"/>';
function abrirPanel(titulo: string, detalle: string, icono: string, ...contenido: Node[]) {
  ocultarTip();
  porId('ifPanelTitulo').textContent = titulo;
  porId('ifPanelDetalle').textContent = detalle;
  porId('ifPanelIcono').innerHTML = `<svg viewBox="0 0 24 24">${icono}</svg>`;
  const cuerpo = porId('ifPanelCuerpo');
  cuerpo.replaceChildren(...contenido);
  cuerpo.scrollTop = 0;
  if (!panel.open) panel.showModal();
}
for (const id of ['ifPanelX', 'ifPanelCerrar']) porId(id).addEventListener('click', () => panel.close());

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
  const { reportaron, faltan } = cdsDelDia(filtro.dia);
  const todos = reportaron.length + faltan.length;
  porId('ifKpiCdsNota').textContent = faltan.length
    ? `${cifra(faltan.length)} de ${cifra(todos)} sin reportar: ${faltan.map(c => c.nombre).join(', ')}`
    : `Reportaron los ${cifra(todos)} CD`;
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
interface CdDelDia { nombre: string; codigos: string[]; lotes: number; hl: number; riesgo: number; ultimo: number | null }
/**
 * Todos los CD: los de la regional (lista del formulario de inventarios) y los que alguna vez mandaron IF, comparados
 * por nombre sin tildes. Los que mandaron archivo ese día (con lotes y HL) y los que no (con su último IF anterior).
 */
function cdsDelDia(dia: number): { reportaron: CdDelDia[]; faltan: CdDelDia[] } {
  const todos = new Map<string, CdDelDia>();
  const de = (nombre: string) => {
    const k = sinTildes(nombre);
    let x = todos.get(k);
    if (!x) { x = { nombre, codigos: [], lotes: 0, hl: 0, riesgo: 0, ultimo: null }; todos.set(k, x); }
    return x;
  };
  for (const f of filas) {
    const x = de(f.nombreCd);
    if (!x.codigos.includes(f.cd)) x.codigos.push(f.cd);
    if (f.fecha === dia) { x.lotes += 1; x.hl += f.hl; if (f.rango === 'Vencido' || EN_RIESGO.has(f.rango)) x.riesgo += f.hl; }
    else if (f.fecha < dia && (x.ultimo === null || f.fecha > x.ultimo)) x.ultimo = f.fecha;
  }
  for (const nombre of CDS_REGIONAL_NORTE) {
    if (todos.has(sinTildes(nombre))) continue;
    // El nombre con tildes y los códigos, de la tabla de CD de Base Datos si está.
    const deBase = [...maestros.cd].filter(([, c]) => sinTildes(c.nombre) === sinTildes(nombre));
    const x = de(deBase[0]?.[1].nombre || nombre);
    x.codigos.push(...deBase.map(([codigo]) => codigo));
  }
  const lista = [...todos.values()].map(x => ({ ...x, codigos: x.codigos.sort(porTexto) })).sort((a, b) => porTexto(a.nombre, b.nombre));
  return { reportaron: lista.filter(x => x.lotes), faltan: lista.filter(x => !x.lotes) };
}

/** El panel de la tarjeta «CD que reportaron»: todos los CD, los que reportaron ese día y los que no. */
function abrirPanelCds() {
  if (filtro.dia === null) return;
  const { reportaron, faltan } = cdsDelDia(filtro.dia);
  const seccion = (titulo: string, clase: string, cds: readonly CdDelDia[], vacio: string) => {
    const s = crear('section', `if-panel-grupo ${clase}`);
    const h = crear('h3', 'if-panel-subtitulo');
    h.append(crear('span', 'if-panel-punto'), `${titulo} `, crear('span', 'if-panel-cuenta', cifra(cds.length)));
    s.append(h);
    if (!cds.length) { s.append(crear('p', 'if-panel-vacio', vacio)); return s; }
    const ul = crear('ul', 'if-panel-cds');
    for (const x of cds) {
      const li = crear('li');
      const codigos = x.codigos.length ? x.codigos.join(', ') : 'Sin código';
      const tarjeta = x.lotes ? crear('button', 'if-panel-cd if-panel-cd-ok') : crear('div', 'if-panel-cd if-panel-cd-falta');
      // De fondo, una foto de la ciudad del CD (si hay); si no, un degradado.
      const foto = fotoDeCd(x.nombre);
      if (foto) { tarjeta.style.setProperty('--foto', `url("${foto.archivo}")`); usadas.set(foto.archivo, { cd: x.nombre, ...foto }); }
      const marca = crear('span', 'if-panel-cd-marca', x.lotes ? 'Reportó' : 'Sin reporte');
      const texto = crear('span', 'if-panel-cd-texto');
      texto.append(crear('strong', 'if-panel-cd-nombre', x.nombre), crear('span', 'if-panel-cd-codigo', codigos));
      if (x.lotes) {
        texto.append(crear('span', 'if-panel-cd-dato', `${hl(x.hl)} HL · ${plural(x.lotes, 'lote', 'lotes')}`),
          crear('span', 'if-panel-cd-dato', `< 30 días o vencido: ${pct(x.riesgo, x.hl)}`));
        const b = tarjeta as HTMLButtonElement;
        b.type = 'button';
        b.setAttribute('aria-label', `${x.nombre} (${codigos}): ${hl(x.hl)} HL en ${plural(x.lotes, 'lote', 'lotes')}. Filtrar la página por este CD.`);
        b.addEventListener('click', () => { panel.close(); filtro.cd = x.nombre; campo.cd.value = x.nombre; pintar(); });
      } else {
        texto.append(crear('span', 'if-panel-cd-dato', x.ultimo === null ? 'Sin IF antes de este día' : `Último IF: ${fecha(x.ultimo)}`));
      }
      tarjeta.append(marca, texto);
      li.append(tarjeta);
      ul.append(li);
    }
    s.append(ul);
    return s;
  };
  const usadas = new Map<string, FotoCd & { cd: string }>();
  const grupos = [
    seccion('Reportaron', 'if-panel-ok', reportaron, 'Ningún CD mandó archivo este día.'),
    seccion('No reportaron', 'if-panel-falta', faltan, 'Todos los CD mandaron su archivo este día.'),
  ];
  // Créditos de las fotos (Wikimedia Commons, licencias libres): plegados al final.
  const creditos = crear('details', 'if-panel-creditos');
  creditos.append(crear('summary', undefined, 'Créditos de las fotos'));
  const lista = crear('ul');
  for (const f of [...usadas.values()].sort((a, b) => porTexto(a.cd, b.cd))) {
    const li = crear('li');
    const enlace = crear('a', undefined, f.lugar); enlace.href = f.fuente; enlace.target = '_blank'; enlace.rel = 'noopener noreferrer';
    li.append(`${f.cd}: `, enlace, ` · ${f.autor} · ${f.licencia}`);
    lista.append(li);
  }
  creditos.append(lista);
  abrirPanel('CD del IF', `${fechaLarga(filtro.dia)} · ${plural(reportaron.length, 'reportó', 'reportaron')} · ${cifra(faltan.length)} sin reportar`, ICONO_PIN,
    ...grupos,
    crear('p', 'if-panel-nota', 'Toca un CD que reportó para ver la página solo con ese CD. La lista junta los CD de la regional y los que alguna vez mandaron IF.'),
    ...(usadas.size ? [creditos] : []));
}
porId('ifKpiCdsBoton').addEventListener('click', abrirPanelCds);

/**
 * Las demás tarjetas («HL reportados», «HL vencidos», «menos de 30 días», «más de 90 días»): al tocarlas, de qué CD
 * sale la cifra (con los mismos filtros de la página): HL, lotes, parte de la cifra y parte de los HL del CD.
 */
const TARJETAS_POR_CD: Record<string, { titulo: string; color: string; es: (f: FilaIf) => boolean }> = {
  ifKpiHlBoton: { titulo: 'HL reportados', color: '#2f7bff', es: () => true },
  ifKpiVencidoBoton: { titulo: 'HL vencidos', color: COLOR_RANGO.Vencido, es: f => f.rango === 'Vencido' },
  ifKpiRiesgoBoton: { titulo: 'HL que vencen en menos de 30 días', color: COLOR_RANGO['15-30 Dias'], es: f => EN_RIESGO.has(f.rango) },
  ifKpiFrescoBoton: { titulo: 'HL con más de 90 días', color: COLOR_RANGO['>90 Dias'], es: f => f.rango === '>90 Dias' },
};
function abrirPanelTarjeta(id: string) {
  if (filtro.dia === null) return;
  const t = TARJETAS_POR_CD[id];
  const por = new Map<string, { nombre: string; codigos: Set<string>; hl: number; lotes: number; delCd: number }>();
  for (const f of filtradas()) {
    const x = por.get(f.nombreCd) ?? { nombre: f.nombreCd, codigos: new Set<string>(), hl: 0, lotes: 0, delCd: 0 };
    x.codigos.add(f.cd); x.delCd += f.hl;
    if (t.es(f)) { x.hl += f.hl; x.lotes += 1; }
    por.set(f.nombreCd, x);
  }
  const con = [...por.values()].filter(x => x.lotes).sort((a, b) => b.hl - a.hl || porTexto(a.nombre, b.nombre));
  const sin = [...por.values()].filter(x => !x.lotes).map(x => x.nombre).sort(porTexto);
  const total = con.reduce((s, x) => s + x.hl, 0);
  const maximo = con[0]?.hl || 1;
  const filasTabla = con.map(x => {
    const b = crear('button', 'if-panel-rango if-panel-cd-fila');
    b.type = 'button';
    b.append(crear('strong', undefined, x.nombre), crear('span', 'if-panel-codigos', ` (${[...x.codigos].sort(porTexto).join(', ')})`));
    b.setAttribute('aria-label', `${x.nombre}: filtrar la página por este CD`);
    b.addEventListener('click', () => { panel.close(); filtro.cd = x.nombre; campo.cd.value = x.nombre; pintar(); });
    const barra = crear('span', 'if-panel-parte'); const relleno = crear('i'); relleno.style.width = `${x.hl / maximo * 100}%`; relleno.style.background = t.color; barra.append(relleno);
    const parte = crear('span', 'if-panel-pct'); parte.append(barra, pct(x.hl, total));
    return [b, cifra(x.lotes), hl(x.hl), parte, pct(x.hl, x.delCd)];
  });
  const contenido: Node[] = [];
  if (con.length) {
    const tablaCd = tabla([['CD'], ['Lotes', 'num'], ['HL', 'num'], [`De los ${t.titulo}`, 'num'], ['De los HL del CD', 'num']], filasTabla);
    const pie = tablaCd.createTFoot().insertRow();
    for (const [texto, num] of [['Total', false], [cifra(con.reduce((s, x) => s + x.lotes, 0)), true], [hl(total), true], ['100 %', true], [pct(total, [...por.values()].reduce((s, x) => s + x.delCd, 0)), true]] as const) {
      const td = pie.insertCell(); td.textContent = texto; if (num) td.className = 'num';
    }
    const caja = crear('div', 't1-tabla-caja'); caja.append(tablaCd);
    contenido.push(caja);
  } else contenido.push(crear('p', 'if-panel-vacio', 'Ningún CD tiene HL en esto con los filtros de la página.'));
  if (sin.length) contenido.push(crear('p', 'if-panel-nota', `${plural(sin.length, 'CD no tiene', 'CD no tienen')} HL en esto: ${sin.join(', ')}.`));
  contenido.push(crear('p', 'if-panel-nota', 'Toca un CD para ver la página solo con ese CD. Las cifras usan los mismos filtros de la página.'));
  const filtros = [filtro.cd, filtro.linea, filtro.empaque, filtro.rango && NOMBRE_RANGO[filtro.rango as RangoIf]].filter(Boolean);
  abrirPanel(t.titulo, `${fechaLarga(filtro.dia)}${filtros.length ? ` · ${filtros.join(' · ')}` : ''} · ${hl(total)} HL de ${plural(con.length, 'CD', 'CD')}`,
    porId(id).querySelector('.if-kpi-icono svg')?.innerHTML ?? ICONO_PIN, ...contenido);
}
for (const id of Object.keys(TARJETAS_POR_CD)) porId(id).addEventListener('click', () => abrirPanelTarjeta(id));

/** Lo de cada rango con los filtros (menos el de rango): HL, lotes, cajas, productos y CD. */
function porRango() {
  const lista = filtradas(true);
  const valores = RANGOS_IF.map(r => {
    const l = lista.filter(f => f.rango === r);
    return { r, v: l.reduce((s, f) => s + f.hl, 0), lotes: l.length, cajas: l.reduce((s, f) => s + f.cajas, 0),
      productos: new Set(l.map(f => f.material)).size, cds: new Set(l.map(f => f.nombreCd)).size };
  });
  return { lista, valores, total: valores.reduce((s, x) => s + x.v, 0) };
}
const etiquetaRango = (r: RangoIf) => (r === '>90 Dias' ? '≥ 90' : r === '0' ? 'Hoy' : r.replace(' Dias', ''));
/** Cifras del eje: 50K, 1,5M… */
const cifraEje = (n: number) => (n >= 1e6 ? `${(n / 1e6).toLocaleString('es-CO', { maximumFractionDigits: 1 })}M`
  : n >= 1000 ? `${(n / 1000).toLocaleString('es-CO', { maximumFractionDigits: 1 })}K` : n.toLocaleString('es-CO', { maximumFractionDigits: 1 }));
/** Un paso redondo (1, 2, 2,5 o 5 por una potencia de 10) para unas 5 líneas de guía. */
function pasoEje(maximo: number) {
  const crudo = maximo / 5, base = 10 ** Math.floor(Math.log10(crudo));
  return ([1, 2, 2.5, 5, 10].find(m => m * base >= crudo) ?? 10) * base;
}
/** El color mezclado con blanco (t de 0 a 1): la parte de arriba de cada barra, más clara. */
function aclarar(hex: string, t: number) {
  const n = parseInt(hex.slice(1), 16);
  return `rgb(${[16, 8, 0].map(c => Math.round(((n >> c) & 255) + (255 - ((n >> c) & 255)) * t)).join(',')})`;
}

/** Barras verticales: HL por rango (con los filtros, menos el de rango). Tocar una barra filtra por ese rango. */
function pintarRangos() {
  const caja = porId('ifGRango');
  const { valores, total } = porRango();
  porId('ifGRangoS').textContent = `Distribución de los HL por días para vencer · ${hl(total)} HL en total`;
  const ancho = Math.max(340, Math.floor(caja.clientWidth || 620)), alto = 280, izq = 46, abajo = 46, arriba = 28;
  const plano = alto - abajo - arriba;
  const maximo = Math.max(...valores.map(x => x.v));
  const paso = maximo > 0 ? pasoEje(maximo) : 1;
  const tope = Math.max(paso, Math.ceil(maximo / paso) * paso);
  const y = (v: number) => arriba + plano * (1 - v / tope);
  const columna = (ancho - izq) / valores.length, barra = Math.min(54, columna * 0.6);
  const svg = nodo('svg', { viewBox: `0 0 ${ancho} ${alto}`, class: 'bj-svg if-svg if-rangos', role: 'img', 'aria-label': `HL por rango de días para vencer: ${valores.map(x => `${NOMBRE_RANGO[x.r]} ${hl(x.v)} HL`).join(', ')}` });
  const defs = nodo('defs', {});
  valores.forEach((x, i) => {
    const g = nodo('linearGradient', { id: `ifDegradado${i}`, x1: 0, y1: 0, x2: 0, y2: 1 });
    g.append(nodo('stop', { offset: 0, 'stop-color': aclarar(COLOR_RANGO[x.r], 0.28) }), nodo('stop', { offset: 1, 'stop-color': COLOR_RANGO[x.r] }));
    defs.append(g);
  });
  svg.append(defs);
  // Líneas de guía y cifras del eje.
  for (let v = 0; v <= tope + paso / 2; v += paso) {
    svg.append(nodo('line', { x1: izq, x2: ancho, y1: y(v), y2: y(v), class: v ? 'if-guia' : 'if-guia if-guia-base' }));
    svg.append(nodo('text', { x: izq - 10, y: y(v) + 4, 'text-anchor': 'end', class: 'if-eje-y' }, v ? cifraEje(v) : '0'));
  }
  valores.forEach((x, i) => {
    // Los valores muy chicos igual se ven (4 px), para que se puedan tocar; la cifra de arriba dice cuánto es.
    const h = x.v ? Math.max(4, plano * x.v / tope) : 0;
    const cx = izq + columna * i + columna / 2, base = arriba + plano, arribaBarra = base - h;
    const g = nodo('g', { class: `if-barra${filtro.rango === x.r ? ' bj-elegida' : filtro.rango ? ' bj-atenuada' : ''}`, tabindex: 0, role: 'button', 'aria-label': `${NOMBRE_RANGO[x.r]}: ${hl(x.v)} HL (${pct(x.v, total)}). Filtrar por este rango.` });
    g.append(nodo('rect', { x: cx - columna / 2, y: arriba - 20, width: columna, height: plano + abajo + 20, class: 'if-golpe' }));
    if (h) {
      const r = Math.min(7, h, barra / 2), x0 = cx - barra / 2, x1 = cx + barra / 2;
      const forma = nodo('path', { d: `M${x0},${base}V${arribaBarra + r}Q${x0},${arribaBarra} ${x0 + r},${arribaBarra}H${x1 - r}Q${x1},${arribaBarra} ${x1},${arribaBarra + r}V${base}Z`, fill: `url(#ifDegradado${i})`, class: 'if-barra-forma' });
      forma.style.setProperty('--sombra', `${COLOR_RANGO[x.r]}59`);
      g.append(forma);
      g.append(nodo('text', { x: cx, y: arribaBarra - 8, 'text-anchor': 'middle', class: 'if-cifra' }, hl(x.v)));
    }
    g.append(nodo('text', { x: cx, y: base + 19, 'text-anchor': 'middle', class: 'if-eje-x' }, etiquetaRango(x.r)));
    g.append(nodo('text', { x: cx, y: base + 36, 'text-anchor': 'middle', class: 'if-eje-x if-pct' }, pct(x.v, total)));
    conTip(g, () => [NOMBRE_RANGO[x.r], [
      { nombre: 'HL', valor: hl(x.v), color: COLOR_RANGO[x.r], fuerte: true },
      { nombre: 'De los HL', valor: pct(x.v, total) },
      { nombre: 'Lotes', valor: cifra(x.lotes) },
      { nombre: 'Cajas', valor: cifra(x.cajas) },
      { nombre: 'Productos', valor: cifra(x.productos) },
      { nombre: 'CD', valor: cifra(x.cds) },
    ], filtro.rango === x.r ? 'Clic para quitar este filtro' : 'Clic para filtrar la página por este rango']);
    g.addEventListener('click', () => { ocultarTip(); elegir('rango', x.r); });
    g.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); elegir('rango', x.r); } });
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** «Ver detalle»: la tabla por rango (lotes, productos, CD, cajas, HL y parte de los HL). Tocar un rango filtra la página. */
porId('ifRangoDetalle').addEventListener('click', () => {
  if (filtro.dia === null) return;
  const { lista, valores, total } = porRango();
  const filtros = [filtro.cd, filtro.linea, filtro.empaque].filter(Boolean);
  const filasTabla = valores.map(x => {
    const b = crear('button', 'if-panel-rango');
    b.type = 'button';
    const chip = crear('span', 'if-chip', NOMBRE_RANGO[x.r]); chip.style.setProperty('--c', COLOR_RANGO[x.r]);
    b.append(chip);
    b.setAttribute('aria-label', `${NOMBRE_RANGO[x.r]}: filtrar la página por este rango`);
    b.addEventListener('click', () => { panel.close(); filtro.rango = x.r; campo.rango.value = x.r; pintar(); });
    const barra = crear('span', 'if-panel-parte'); const relleno = crear('i'); relleno.style.width = `${total ? x.v / total * 100 : 0}%`; relleno.style.background = COLOR_RANGO[x.r]; barra.append(relleno);
    const parte = crear('span', 'if-panel-pct'); parte.append(barra, pct(x.v, total));
    return [b, cifra(x.lotes), cifra(x.productos), cifra(x.cds), cifra(x.cajas), hl(x.v), parte];
  });
  const t = tabla([['Rango'], ['Lotes', 'num'], ['Productos', 'num'], ['CD', 'num'], ['Cajas', 'num'], ['HL', 'num'], ['De los HL', 'num']], filasTabla);
  const pie = t.createTFoot().insertRow();
  for (const [texto, num] of [['Total', false], [cifra(lista.length), true], [cifra(new Set(lista.map(f => f.material)).size), true], [cifra(new Set(lista.map(f => f.nombreCd)).size), true],
    [cifra(lista.reduce((s, f) => s + f.cajas, 0)), true], [hl(total), true], [total ? '100 %' : '—', true]] as const) {
    const td = pie.insertCell(); td.textContent = texto; if (num) td.className = 'num';
  }
  const caja = crear('div', 't1-tabla-caja'); caja.append(t);
  abrirPanel('HL por rango de días para vencer', `${fechaLarga(filtro.dia)}${filtros.length ? ` · ${filtros.join(' · ')}` : ' · todos los CD'} · ${hl(total)} HL`, ICONO_BARRAS,
    caja, crear('p', 'if-panel-nota', 'Toca un rango para ver la página solo con ese rango. Los productos y los CD se cuentan una vez por rango.'));
});

/** Barras horizontales: los 10 productos con más HL a menos de 30 días (con los filtros). */
function pintarTop(lista: readonly FilaIf[]) {
  const caja = porId('ifGTop');
  const por = new Map<string, { nombre: string; v: number; lotes: number; cds: Map<string, number> }>();
  for (const f of lista) {
    if (!EN_RIESGO.has(f.rango)) continue;
    const x = por.get(f.material) ?? { nombre: `${f.material} - ${f.descripcion || 'sin descripción'}`, v: 0, lotes: 0, cds: new Map<string, number>() };
    x.v += f.hl; x.lotes += 1; x.cds.set(f.nombreCd, (x.cds.get(f.nombreCd) ?? 0) + f.hl); por.set(f.material, x);
  }
  const top = [...por.values()].sort((a, b) => b.v - a.v).slice(0, 10);
  porId('ifGTopS').textContent = top.length ? `Top ${top.length} productos por volumen · vencen hoy o en 1 a 29 días` : 'Vencen hoy o en 1 a 29 días';
  if (!top.length) { caja.replaceChildren(crear('p', 't1-grafico-vacio', 'Ningún lote vence en menos de 30 días con estos filtros.')); return; }
  const maximo = top[0].v;
  const ol = crear('ol', 'if-top');
  top.forEach((x, i) => {
    const li = crear('li', 'if-top-fila');
    // De la primera a la última, la barra va de naranja fuerte a durazno claro.
    li.style.setProperty('--k', String(top.length > 1 ? i / (top.length - 1) : 0));
    const pista = crear('span', 'if-top-pista');
    const barra = crear('span', 'if-top-barra'); barra.style.width = `${Math.max(3, x.v / maximo * 100)}%`;
    pista.append(barra);
    li.append(crear('span', 'if-top-num', `${i + 1}.`), crear('span', 'if-top-nombre', x.nombre), pista, crear('strong', 'if-top-valor', hl(x.v)));
    const cds = [...x.cds].sort((a, b) => b[1] - a[1]);
    conTip(li, () => [x.nombre, [
      ...cds.map(([cd, v]) => ({ nombre: cd, valor: `${hl(v)} HL` })),
      { nombre: `Total · ${plural(x.lotes, 'lote', 'lotes')}`, valor: `${hl(x.v)} HL`, fuerte: true },
    ]]);
    ol.append(li);
  });
  caja.replaceChildren(ol);
}

/** Una barra 100 % por CD con la parte de sus HL en cada rango (con los filtros, menos el de CD y rango). */
function pintarCds() {
  porId('ifLeyenda').replaceChildren(...RANGOS_IF.map(r => { const li = crear('li'); const i = crear('i'); i.style.background = COLOR_RANGO[r]; li.append(i, NOMBRE_RANGO[r]); return li; }));
  const base = filas.filter(f => f.fecha === filtro.dia && (!filtro.linea || f.linea === filtro.linea) && (!filtro.empaque || f.empaque === filtro.empaque));
  const por = new Map<string, { nombre: string; total: number; lotes: number; codigos: Set<string>; r: Map<RangoIf, number> }>();
  for (const f of base) {
    const x = por.get(f.nombreCd) ?? { nombre: f.nombreCd, total: 0, lotes: 0, codigos: new Set<string>(), r: new Map<RangoIf, number>() };
    x.total += f.hl; x.lotes += 1; x.codigos.add(f.cd); x.r.set(f.rango, (x.r.get(f.rango) ?? 0) + f.hl); por.set(f.nombreCd, x);
  }
  const caja = porId('ifGCd');
  if (!por.size) { caja.replaceChildren(crear('p', 't1-grafico-vacio', 'Sin lotes con estos filtros.')); return; }
  const lista = [...por].sort((a, b) => {
    const malo = (x: typeof a[1]) => ((x.r.get('Vencido') ?? 0) + [...EN_RIESGO].reduce((s, r) => s + (x.r.get(r) ?? 0), 0)) / (x.total || 1);
    return malo(b[1]) - malo(a[1]);
  });
  // Columnas 100 %: una por CD, los rangos apilados desde la base (Vencido abajo, 90 días o más arriba).
  const grafico = crear('div', 'if-cols');
  grafico.style.setProperty('--n', String(lista.length));
  const eje = crear('div', 'if-cols-eje');
  eje.setAttribute('aria-hidden', 'true');
  eje.append(...['100 %', '75 %', '50 %', '25 %', '0 %'].map(t => crear('span', undefined, t)));
  const ul = crear('ul', 'if-cols-lista');
  for (const [cd, x] of lista) {
    const li = crear('li', `if-col${filtro.cd === cd ? ' bj-elegida' : filtro.cd ? ' bj-atenuada' : ''}`);
    const boton = crear('button', 'if-col-boton');
    boton.type = 'button';
    boton.setAttribute('aria-label', `${x.nombre}: ${hl(x.total)} HL. ${RANGOS_IF.filter(r => x.r.get(r)).map(r => `${NOMBRE_RANGO[r]} ${pct(x.r.get(r)!, x.total)}`).join(', ')}. Filtrar por este CD.`);
    const pila = crear('span', 'if-col-pila');
    for (const r of RANGOS_IF) {
      const v = x.r.get(r) ?? 0;
      if (!v) continue;
      const parte = crear('span', 'if-col-parte'); parte.style.flexGrow = String(v); parte.style.background = COLOR_RANGO[r];
      pila.append(parte);
    }
    boton.append(crear('span', 'if-col-total', hl(x.total)), pila, crear('span', 'if-col-nombre', x.nombre));
    // Al pasar el mouse: los 9 rangos de la leyenda con sus HL y su parte del CD, y el total, redondeados (sin decimales).
    const pctEntero = (v: number) => (x.total ? `${Math.round(v / x.total * 100).toLocaleString('es-CO')} %` : '—');
    conTip(boton, () => [`${x.nombre} (${[...x.codigos].sort(porTexto).join(', ')})`, [
      ...RANGOS_IF.map(r => ({ nombre: NOMBRE_RANGO[r], valor: `${cifra(x.r.get(r) ?? 0)} HL · ${pctEntero(x.r.get(r) ?? 0)}`, color: COLOR_RANGO[r] })),
      { nombre: `Total · ${plural(x.lotes, 'lote', 'lotes')}`, valor: `${cifra(x.total)} HL`, fuerte: true },
    ], filtro.cd === cd ? 'Clic para quitar este filtro' : 'Clic para filtrar la página por este CD']);
    boton.addEventListener('click', () => { ocultarTip(); elegir('cd', cd); });
    li.append(boton);
    ul.append(li);
  }
  grafico.append(eje, ul);
  caja.replaceChildren(grafico, crear('p', 'if-cols-nota', 'Cifra de arriba: HL del CD. Pasa el mouse por una columna para ver los HL de cada rango; tócala para filtrar por ese CD.'));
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

/** La tabla de lotes muestra 18 por página; las flechas pasan a los siguientes. */
const POR_PAGINA_LOTES = 18;
let paginaLotes = 0;
/** Filtros y búsqueda con que se pintó la página actual: si cambian, se vuelve a la primera página. */
let claveLotes = '';
const buscar = porId<HTMLInputElement>('ifBuscar');
buscar.addEventListener('input', () => pintarLotes());
porId('ifLotesAnt').addEventListener('click', () => { paginaLotes -= 1; pintarLotes(); });
porId('ifLotesSig').addEventListener('click', () => { paginaLotes += 1; pintarLotes(); });
/** Los lotes, del que vence primero al último (con los filtros y la búsqueda). */
function pintarLotes() {
  const q = buscar.value.normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
  const lista = filtradas().filter(f => !q || `${f.material} ${f.descripcion} ${f.nombreCd} ${f.cd}`.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().includes(q))
    .sort((a, b) => a.dias - b.dias || porTexto(a.nombreCd, b.nombreCd));
  const clave = JSON.stringify([filtro, q]);
  if (clave !== claveLotes) { claveLotes = clave; paginaLotes = 0; }
  const paginas = Math.max(1, Math.ceil(lista.length / POR_PAGINA_LOTES));
  paginaLotes = Math.min(Math.max(paginaLotes, 0), paginas - 1);
  const desde = paginaLotes * POR_PAGINA_LOTES;
  const pagina = lista.slice(desde, desde + POR_PAGINA_LOTES);
  porId('ifLotesS').textContent = `${plural(lista.length, 'lote', 'lotes')}, del que vence primero al último`;
  const chip = (r: RangoIf) => { const s = crear('span', 'if-chip', NOMBRE_RANGO[r]); s.style.setProperty('--c', COLOR_RANGO[r]); return s; };
  porId('ifLotes').replaceChildren(tabla([['CD'], ['Producto'], ['Descripción'], ['Cantidad', 'num'], ['HL', 'num'], ['Vence', 'num'], ['Días', 'num'], ['Rango']],
    pagina.map(f => [f.nombreCd, f.material, f.descripcion || '—', cifra(f.cantidad), hl(f.hl), fecha(f.vencimiento), cifra(f.dias), chip(f.rango)])));
  porId('ifLotesPaginas').hidden = lista.length <= POR_PAGINA_LOTES;
  porId('ifLotesRango').textContent = `${cifra(desde + 1)}–${cifra(desde + pagina.length)} de ${cifra(lista.length)} · página ${cifra(paginaLotes + 1)} de ${cifra(paginas)}`;
  porId<HTMLButtonElement>('ifLotesAnt').disabled = paginaLotes === 0;
  porId<HTMLButtonElement>('ifLotesSig').disabled = paginaLotes >= paginas - 1;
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
/** Mientras la revisión está abierta, los archivos que se escojan o se arrastren se suman a la lista. */
let agregarArchivos: ((lista: File[]) => Promise<void>) | null = null;
const botonAgregar = porId<HTMLButtonElement>('ifRevisarAgregar');

for (const id of ['ifSubir', 'ifVacioSubir']) porId(id).addEventListener('click', () => { if (!subiendo) entrada.click(); });
entrada.addEventListener('change', () => {
  const lista = [...(entrada.files ?? [])]; entrada.value = '';
  if (!lista.length) return;
  if (dialogo.open && agregarArchivos) void agregarArchivos(lista); else void revisarArchivos(lista);
});
botonAgregar.addEventListener('click', () => { if (!subiendo) entrada.click(); });
// También se pueden arrastrar archivos a la ventana de revisión.
const esExcel = (a: File) => /\.(xlsx|xlsm|xlsb|xls)$/i.test(a.name);
dialogo.addEventListener('dragover', e => { if (agregarArchivos && e.dataTransfer?.types.includes('Files')) { e.preventDefault(); dialogo.classList.add('if-soltar'); } });
dialogo.addEventListener('dragleave', e => { if (!dialogo.contains(e.relatedTarget as Node | null)) dialogo.classList.remove('if-soltar'); });
dialogo.addEventListener('drop', e => {
  dialogo.classList.remove('if-soltar');
  if (!agregarArchivos || !e.dataTransfer?.files.length) return;
  e.preventDefault();
  void agregarArchivos([...e.dataTransfer.files].filter(esExcel));
});
dialogo.addEventListener('close', () => { agregarArchivos = null; dialogo.classList.remove('if-soltar'); });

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

  const pintarRevision = () => {
    porId('ifRevisarDetalle').textContent = `${plural(lecturas.length, 'archivo', 'archivos')} · puedes agregar más · nada se guarda hasta que confirmes.`;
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

  // «Agregar más archivos» (o arrastrarlos): se leen y se suman a la lista, con el mismo día.
  agregarArchivos = async (nuevos: File[]) => {
    if (subiendo || !nuevos.length) return;
    subiendo = true; botonAgregar.disabled = true; botonGuardar.disabled = true;
    try {
      for (const [i, a] of nuevos.entries()) {
        textoGuardar.textContent = `Leyendo ${i + 1} de ${nuevos.length}…`;
        if (lecturas.some(l => l.archivo === a.name)) { errores.push(`${a.name} ya está en la lista.`); continue; }
        try {
          const l = await leerArchivoIf(a, a.name);
          // Si trae un CD que ya viene en otro archivo marcado, entra sin marcar (se elige cuál vale).
          incluir.push(!lecturas.some((x, k) => incluir[k] && x.cds.some(cd => l.cds.includes(cd))));
          lecturas.push(l);
        } catch (e) { errores.push((e as Error).message); }
      }
    } finally { subiendo = false; botonAgregar.disabled = false; }
    pintarRevision();
    cuerpoDialogo.lastElementChild?.scrollIntoView({ block: 'end', behavior: 'smooth' });
  };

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

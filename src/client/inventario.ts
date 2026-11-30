// Inventario Regional Norte (Service level). Trae del servidor el inventario guardado (todas las cargas juntas, en
// columnas) y calcula TODO en el navegador (las reglas del Excel viven en src/shared). Las pestañas son las hojas del
// Excel «Inventario Regional Norte»: Ocupación (sus tablas, aquí abajo) y las demás (OS, Seg Día, Regional,
// Inventarios…), que son tablas dinámicas definidas en src/shared/hojas-inventario-definiciones.ts y dibujadas por
// inventario-hojas.ts. Los datos se suben en Carga de datos → ZEXI. Tema, usuario y salida: modulos.ts.
import { porId } from './dom';
import { isoDeDia } from '../shared/t1';
import {
  CDS_PLANTA, GERENCIA_DE_CD, LIMITES_OCUPACION, LIMITES_OCUPACION_PISO, calcularInventario, filasInventario, hlPorCd, luz, opcionesInventario, ordenOcupacion, semanaDeDia,
} from '../shared/inventario';
import type { FilaInventario, Luz, OcupacionCd, ResultadoInventario } from '../shared/inventario';
import { HOJAS } from '../shared/hojas-inventario-definiciones';
import { dimension, normal } from '../shared/pivote';
import type { Dato } from '../shared/pivote';
import { tablaDinamica } from './inventario-hojas';
import { crearMulti as crearMultiHoja } from './inventario-ui';
import {
  SIN_CONEXION, consultarEstado, crear, dias, fecha, fechaLarga, hl, mesDeDia, nombreMes, pct, pedirDatos, plural, porTexto, textoCarga,
} from './inventario-comun';
import type { CargaInventario } from './inventario-comun';

const SVG = 'http://www.w3.org/2000/svg';
const anchoTexto = (texto: string, tamano = 11.5) => texto.length * tamano * 0.58;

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

// ---------- Estado ----------

/** 'ocupacion' o el nombre de una hoja del Excel. */
type Pestana = string;
type Lista = 'gerencias' | 'cds' | 'canales' | 'categorias';
/** mes ('' = todos) y semana (0 = todas) solo acotan las fechas que se pueden elegir, como los segmentadores del Excel. */
interface Filtro { dia: number; mes: string; semana: number; gerencias: string[]; cds: string[]; canales: string[]; categorias: string[] }

let filas: FilaInventario[] | null = null;
let opciones: ReturnType<typeof opcionesInventario> | null = null;
let carga: CargaInventario | null = null;
let resultado: ResultadoInventario | null = null;
let cargando: Promise<void> | null = null;
const filtro: Filtro = { dia: 0, mes: '', semana: 0, gerencias: [], cds: [], canales: [], categorias: [] };
let diaPorDefecto = true;
let pestana: Pestana = 'ocupacion';

const anuncio = porId('inAnuncio');
const resumenTexto = porId('inResumen');
const tablero = porId('inTablero');
const campoDia = porId<HTMLSelectElement>('inDia');
const campoMes = porId<HTMLSelectElement>('inMes');
const campoSemana = porId<HTMLSelectElement>('inSemana');

// ---------- Ventanita de detalle ----------

const tip = porId('inTip');
interface FilaTip { nombre: string; valor: string; color?: string; fuerte?: boolean }
function mostrarTip(titulo: string, filasTip: readonly FilaTip[], x: number, y: number) {
  const lista = crear('dl', 't1-tip-filas');
  for (const f of filasTip) {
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
const ocultarTip = () => { tip.hidden = true; };
addEventListener('scroll', ocultarTip, { passive: true });

const vacio = (texto = 'Sin datos con estos filtros.') => crear('p', 't1-grafico-vacio', texto);

// ---------- Pestaña: ocupación (las tablas de la hoja «Ocupación» del Excel) ----------

// Lo que en el Excel se escribe a mano o sale de otros archivos (Preventa Regional Norte, Inventario Fiscal, descargas
// del día) aquí se escribe en la misma tabla y se guarda en este navegador: por día y CD, y la fecha del último
// inventario por CD.
interface ValoresDia { preventa?: number; descargaT1?: number; descargaT1D1?: number; noShow?: number; noShowD1?: number }
type CampoManual = keyof ValoresDia;
interface Manual { dias: Record<string, Record<string, ValoresDia>>; inventarios: Record<string, number> }
const CLAVE_MANUAL = 'inventario-ocupacion-manual';
function leerManual(): Manual {
  try {
    const g = JSON.parse(localStorage.getItem(CLAVE_MANUAL) ?? 'null') as Partial<Manual> | null;
    if (g && typeof g === 'object') return { dias: g.dias && typeof g.dias === 'object' ? g.dias : {}, inventarios: g.inventarios && typeof g.inventarios === 'object' ? g.inventarios : {} };
  } catch { /* Datos dañados: se empieza de cero. */ }
  return { dias: {}, inventarios: {} };
}
const manual = leerManual();
function guardarManual() { try { localStorage.setItem(CLAVE_MANUAL, JSON.stringify(manual)); } catch { /* Sin espacio: queda solo en la página. */ } }
const valoresDe = (dia: number, cd: string): ValoresDia => manual.dias[dia]?.[cd] ?? {};
function ponerValor(dia: number, cd: string, campo: CampoManual, v: number | undefined) {
  const delDia = (manual.dias[dia] ??= {});
  const delCd = (delDia[cd] ??= {});
  if (v === undefined) delete delCd[campo]; else delCd[campo] = v;
  if (!Object.keys(delCd).length) delete delDia[cd];
  if (!Object.keys(delDia).length) delete manual.dias[dia];
  guardarManual();
}

/** Lee una celda escrita como en el Excel: "1.576", "1576,5" o una cuenta como "=6055+3671" o "=6*200". */
function leerCifra(texto: string): number | null | undefined {
  const t = texto.trim().replace(/^=/, '').replace(/\s+/g, '');
  if (!t) return undefined;
  const x = t.replace(/(\d)\.(?=\d{3}(?!\d))/g, '$1').replace(/,/g, '.');
  if (!/^[\d.+\-*/()]+$/.test(x)) return null;
  let i = 0;
  const suma = (): number => { let v = producto(); while (x[i] === '+' || x[i] === '-') { const op = x[i++]; const w = producto(); v = op === '+' ? v + w : v - w; } return v; };
  const producto = (): number => { let v = unario(); while (x[i] === '*' || x[i] === '/') { const op = x[i++]; const w = unario(); v = op === '*' ? v * w : v / w; } return v; };
  const unario = (): number => {
    if (x[i] === '-') { i++; return -unario(); }
    if (x[i] === '(') { i++; const v = suma(); if (x[i++] !== ')') throw new Error('paréntesis'); return v; }
    const m = /^(\d+(\.\d+)?|\.\d+)/.exec(x.slice(i));
    if (!m) throw new Error('número');
    i += m[0].length;
    return Number(m[0]);
  };
  try { const v = suma(); return i === x.length && Number.isFinite(v) ? v : null; } catch { return null; }
}

/** Cifras con el formato contable del Excel: sin decimales y «-» para el cero. */
const num = (v: number | null | undefined) => (v == null || !Number.isFinite(v) ? '' : Math.round(v) === 0 ? '-' : Math.round(v).toLocaleString('es-CO'));
const porc = (v: number | null) => (v === null || !Number.isFinite(v) ? '' : `${Math.round(v * 100)}%`);
const diaDeIso = (iso: string) => Math.round(Date.parse(`${iso}T00:00:00Z`) / 86_400_000) + 25_569;
function hoyComoDia(): number { const a = new Date(); return Math.round(Date.UTC(a.getFullYear(), a.getMonth(), a.getDate()) / 86_400_000) + 25_569; }

function conLuz(v: number | null, limites: readonly [number, number]): HTMLElement {
  const s = crear('span', 'oc-con-luz');
  const l: Luz | null = luz(v, limites);
  if (l) { const i = crear('i', `oc-luz oc-luz-${l}`); i.setAttribute('role', 'img'); i.setAttribute('aria-label', `semáforo ${l}`); i.title = `Semáforo ${l}`; s.append(i); }
  s.append(crear('span', 'oc-cifra', porc(v)));
  return s;
}

// Al escribir en una celda, la tabla se vuelve a pintar y el cursor sigue en la celda en la que estaba (Enter baja
// a la de abajo, como en el Excel).
let repinte = 0;
function programarRepinte() {
  clearTimeout(repinte);
  repinte = window.setTimeout(() => {
    const activa = document.activeElement instanceof HTMLInputElement ? document.activeElement.dataset.clave : undefined;
    pintarPestana();
    if (activa) { const el = document.querySelector<HTMLInputElement>(`input[data-clave="${CSS.escape(activa)}"]`); el?.focus(); if (el?.type === 'text') el.select(); }
  }, 0);
}
function bajar(i: HTMLInputElement, paso = 1) {
  const tabla = i.closest('table');
  const lista = [...(tabla?.querySelectorAll<HTMLInputElement>(`input[data-columna="${i.dataset.columna}"]`) ?? [])];
  const otra = lista[lista.indexOf(i) + paso];
  if (otra) otra.focus(); else i.blur();
}
function entrada(clave: string, columna: string, valor: number | undefined, etiqueta: string, alGuardar: (v: number | undefined) => void): HTMLInputElement {
  const i = crear('input', 'oc-entrada');
  i.type = 'text';
  i.inputMode = 'decimal';
  i.autocomplete = 'off';
  i.value = valor === undefined ? '' : Math.round(valor) === 0 ? '0' : num(valor);
  i.dataset.clave = clave;
  i.dataset.columna = columna;
  i.setAttribute('aria-label', etiqueta);
  i.addEventListener('focus', () => i.select());
  i.addEventListener('change', () => {
    const v = leerCifra(i.value);
    if (v === null) {
      i.setAttribute('aria-invalid', 'true');
      i.title = 'Escribe un número (por ejemplo 1.576) o una cuenta como =6*200.';
      anuncio.textContent = `${etiqueta}: no es un número.`;
      return;
    }
    i.removeAttribute('aria-invalid');
    alGuardar(v);
    programarRepinte();
  });
  i.addEventListener('keydown', e => {
    if (e.key === 'Enter') { e.preventDefault(); bajar(i, e.shiftKey ? -1 : 1); }
    if (e.key === 'Escape') { i.value = valor === undefined ? '' : num(valor); i.removeAttribute('aria-invalid'); i.blur(); }
  });
  return i;
}
/** Fecha del último inventario del CD (en el Excel sale del archivo Inventario Fiscal): verde si ya pasó, amarillo si es hoy y rojo si es más adelante. */
function celdaInventario(td: HTMLTableCellElement, cd: string, tablaId: string) {
  const d = manual.inventarios[cd];
  const hoy = hoyComoDia();
  if (d) td.classList.add(d === hoy ? 'oc-inv-hoy' : d > hoy ? 'oc-inv-futuro' : 'oc-inv-pasado');
  const i = crear('input', 'oc-entrada oc-entrada-fecha');
  i.type = 'date';
  if (d) i.value = isoDeDia(d); else i.classList.add('oc-vacia');
  i.dataset.clave = `inv|${tablaId}|${cd}`;
  i.dataset.columna = `inv${tablaId}`;
  i.setAttribute('aria-label', `Fecha del último inventario de ${cd}`);
  i.addEventListener('change', () => {
    if (i.value) manual.inventarios[cd] = diaDeIso(i.value); else delete manual.inventarios[cd];
    guardarManual();
    programarRepinte();
  });
  td.append(i);
}

function celda(tr: HTMLTableRowElement, contenido: string | Node, clase?: string, cabecera = false): HTMLTableCellElement {
  const c = crear(cabecera ? 'th' : 'td', clase);
  if (c instanceof HTMLTableCellElement && cabecera) c.scope = 'row';
  c.append(contenido);
  tr.append(c);
  return c as HTMLTableCellElement;
}
function encabezados(fila: HTMLTableRowElement, titulos: readonly (string | [string, string, string?])[]) {
  for (const t of titulos) {
    const [texto, clase, detalle] = typeof t === 'string' ? [t, ''] : t;
    const th = crear('th', clase || undefined, texto);
    th.scope = 'col';
    if (detalle) th.title = detalle;
    fila.append(th);
  }
}

/** Tabla «OCUPACIÓN CDS REGIONAL NORTE» (filas 12 a 30 de la hoja). */
function tablaOcupacion(r: ResultadoInventario, porCd: readonly OcupacionCd[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-tabla-1');
  t.createCaption().textContent = `Ocupación CDs Regional Norte, ${fecha(r.dia)}`;
  t.caption!.className = 'cc-oculto';
  const cab = t.createTHead();
  const filaTitulo = cab.insertRow();
  const titulo = crear('th', 'oc-titulo', 'OCUPACIÓN CDS REGIONAL NORTE');
  titulo.colSpan = 8;
  titulo.scope = 'colgroup';
  filaTitulo.append(titulo);
  for (let k = 0; k < 4; k++) filaTitulo.append(crear('td', 'oc-sin-borde'));
  encabezados(cab.insertRow(), [
    'CD', 'HL', 'Tránsitos', ['FRC', '', 'Pronóstico de venta del día'], 'TMS', 'Capacidad',
    ['% Ocupación', '', 'HL ÷ Capacidad'], ['% Ocupación + Tránsitos', '', '(HL + Tránsitos) ÷ Capacidad'], ['DC', '', 'HL ÷ FRC (días)'],
    ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario (en el Excel sale del archivo Inventario Fiscal)'], ['Preventa', 'oc-cab-gris', 'HL de preventa (en el Excel sale del archivo Preventa Regional Norte)'], ['Variación', 'oc-cab-gris', 'Preventa − FRC'],
  ]);
  const cuerpo = t.createTBody();
  let preventa = 0, conPreventa = false;
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const v = valoresDe(r.dia, o.cd);
    const amarilla = luz(o.ocupacion, LIMITES_OCUPACION) === 'rojo' ? 'oc-amarilla' : '';
    celda(tr, o.cd, `oc-cd ${amarilla}`, true);
    for (const x of [o.total, o.transitos, o.frc, o.tms, o.capacidad]) celda(tr, num(x), amarilla);
    celda(tr, conLuz(o.ocupacion, LIMITES_OCUPACION), amarilla);
    celda(tr, conLuz(o.ocupacionTransitos, LIMITES_OCUPACION), amarilla);
    celda(tr, num(o.dc), `oc-negrita ${amarilla}`);
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '1');
    celda(tr, entrada(`pre|${o.cd}`, 'pre', v.preventa, `Preventa de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'preventa', x)), 'oc-escribir');
    const variacion = v.preventa === undefined ? null : v.preventa - o.frc;
    celda(tr, num(variacion), variacion !== null && variacion < -1 ? 'oc-negativo' : '');
    if (v.preventa !== undefined) { preventa += v.preventa; conPreventa = true; }
  }
  const reg = r.ocupacion.regional;
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  for (const x of [reg.total, reg.transitos, reg.frc, reg.tms, reg.capacidad]) celda(pie, num(x));
  celda(pie, conLuz(reg.ocupacion, LIMITES_OCUPACION));
  celda(pie, conLuz(reg.ocupacionTransitos, LIMITES_OCUPACION));
  celda(pie, num(reg.dc));
  celda(pie, '');
  celda(pie, conPreventa ? num(preventa) : '');
  const variacion = conPreventa ? preventa - reg.frc : null;
  celda(pie, num(variacion), `oc-pie-claro ${variacion !== null && variacion < -1 ? 'oc-negativo' : ''}`);
  return t;
}

/** Tabla de PT Piso con las descargas del día (filas 40 a 57 de la hoja): la segunda ocupación suma lo que se descarga y resta el No Show. */
function tablaPiso(r: ResultadoInventario, porCd: readonly OcupacionCd[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-tabla-2');
  t.createCaption().textContent = `Ocupación con PT Piso y descargas, ${fecha(r.dia)}`;
  t.caption!.className = 'cc-oculto';
  encabezados(t.createTHead().insertRow(), [
    'CD', 'PT Piso', 'Descarga T1', 'Descarga T1 D+1', 'No Show', 'Capacidad',
    ['% Ocupación', '', 'PT Piso ÷ Capacidad'], ['% Ocupación', '', '(PT Piso + Descarga T1 + Descarga T1 D+1 − No Show) ÷ Capacidad'],
    ['No Show TMS D+1', 'oc-cab-negra'], ['Inventarios', 'oc-cab-gris', 'Fecha del último inventario'],
  ]);
  const cuerpo = t.createTBody();
  const s = { piso: 0, d1: 0, d2: 0, ns: 0, cap: 0, nsd: 0 };
  for (const o of porCd) {
    const tr = cuerpo.insertRow();
    const v = valoresDe(r.dia, o.cd);
    const [d1, d2, ns, nsd] = [v.descargaT1 ?? 0, v.descargaT1D1 ?? 0, v.noShow ?? 0, v.noShowD1 ?? 0];
    celda(tr, o.cd, 'oc-cd', true);
    celda(tr, num(o.piso));
    celda(tr, entrada(`d1|${o.cd}`, 'd1', v.descargaT1, `Descarga T1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'descargaT1', x)), 'oc-escribir');
    celda(tr, entrada(`d2|${o.cd}`, 'd2', v.descargaT1D1, `Descarga T1 D+1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'descargaT1D1', x)), 'oc-escribir');
    celda(tr, entrada(`ns|${o.cd}`, 'ns', v.noShow, `No Show de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'noShow', x)), 'oc-escribir');
    celda(tr, num(o.capacidad));
    const ocup = o.capacidad ? o.piso / o.capacidad : null;
    const conDescargas = o.capacidad ? (o.piso + d1 + d2 - ns) / o.capacidad : null;
    celda(tr, conLuz(ocup, LIMITES_OCUPACION_PISO), 'oc-negrita');
    celda(tr, conLuz(conDescargas, LIMITES_OCUPACION_PISO), 'oc-negrita');
    celda(tr, entrada(`nsd|${o.cd}`, 'nsd', v.noShowD1, `No Show TMS D+1 de ${o.cd}`, x => ponerValor(r.dia, o.cd, 'noShowD1', x)), 'oc-escribir');
    celdaInventario(celda(tr, '', 'oc-inv'), o.cd, '2');
    s.piso += o.piso; s.d1 += d1; s.d2 += d2; s.ns += ns; s.cap += o.capacidad; s.nsd += nsd;
  }
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  for (const x of [s.piso, s.d1, s.d2, s.ns, s.cap]) celda(pie, num(x));
  celda(pie, conLuz(s.cap ? s.piso / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, conLuz(s.cap ? (s.piso + s.d1 + s.d2 - s.ns) / s.cap : null, LIMITES_OCUPACION_PISO));
  celda(pie, num(s.nsd), 'oc-pie-negro');
  celda(pie, '', 'oc-sin-borde');
  return t;
}

/** Tabla CD | HL de la derecha de la hoja: todos los CD con las plantas, de mayor a menor; los 3 más pequeños en amarillo claro. */
function tablaRanking(lista: readonly { cd: string; hl: number }[]): HTMLTableElement {
  const t = crear('table', 'oc-tabla oc-ranking');
  t.createCaption().textContent = 'HL por CD con las plantas';
  t.caption!.className = 'cc-oculto';
  encabezados(t.createTHead().insertRow(), ['CD', 'HL']);
  const cuerpo = t.createTBody();
  lista.forEach((x, i) => {
    const tr = cuerpo.insertRow();
    const suave = lista.length > 3 && i >= lista.length - 3 ? 'oc-amarilla-suave' : '';
    celda(tr, x.cd, `oc-cd ${suave}`, true);
    celda(tr, num(x.hl), suave);
  });
  const pie = t.createTFoot().insertRow();
  celda(pie, 'Regional', 'oc-cd', true);
  celda(pie, num(lista.reduce((s, x) => s + x.hl, 0)));
  return t;
}

function pintarOcupacion(r: ResultadoInventario) {
  porId('ocFecha').textContent = fecha(r.dia);
  const porCd = [...r.ocupacion.porCd].sort((a, b) => ordenOcupacion(a.cd, b.cd));
  if (!porCd.length) {
    for (const id of ['ocTabla1', 'ocTabla2', 'ocRanking']) porId(id).replaceChildren(vacio());
  } else {
    porId('ocTabla1').replaceChildren(tablaOcupacion(r, porCd));
    porId('ocTabla2').replaceChildren(tablaPiso(r, porCd));
    porId('ocRanking').replaceChildren(tablaRanking(hlPorCd(filas ?? [], { dia: r.dia, cds: cdsRanking(), canales: filtro.canales, categorias: filtro.categorias })));
  }
  porId('ocNota').textContent = 'Semáforo como en el Excel: en la primera tabla, verde por debajo de 85 %, amarillo de 85 % a 90 % y rojo desde 90 % (esas filas van en amarillo); en la segunda, 90 % y 95 %. '
    + 'Inventarios, Preventa, Descarga T1, Descarga T1 D+1, No Show y No Show TMS D+1 se escriben en la tabla (en el Excel también se escriben a mano o vienen de otros archivos); aceptan cuentas como =6*200 y se guardan en este navegador.';
}

// ---------- Pintar ----------

function pintarPestana() {
  if (!resultado) return;
  ocultarTip();
  if (pestana === 'ocupacion') pintarOcupacion(resultado);
  else pintarHoja();
}
function pintarResumen(r: ResultadoInventario) {
  const cds = r.ocupacion.porCd.length;
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = r.ocupacion.porCd.length
    ? `${fechaLarga(r.dia)} · semana ${semanaDeDia(r.dia)} · ${plural(cds, 'CD', 'CD')}${filtro.cds.length ? '' : filtro.gerencias.length ? ` de ${filtro.gerencias.length === 1 ? `la gerencia ${filtro.gerencias[0]}` : `${filtro.gerencias.length} gerencias`} (sin las plantas)` : ' de la regional (sin las plantas)'} · ${plural(r.cobertura.materiales.length, 'material', 'materiales')}`
    : `${fechaLarga(r.dia)}: sin datos con estos filtros.`;
}

/** CD de una gerencia elegida (si no se eligió ninguna, todos). */
const enGerencias = (cd: string) => !filtro.gerencias.length || filtro.gerencias.includes(GERENCIA_DE_CD[cd] ?? '');
/** CD con los que se calcula: los elegidos o, si no hay, la regional sin las plantas; siempre dentro de las gerencias elegidas. */
function cdsParaCalculo(): string[] {
  if (!filtro.gerencias.length) return filtro.cds;
  const lista = (filtro.cds.length ? filtro.cds : opciones?.cds ?? []).filter(enGerencias);
  return lista.length ? lista : ['(ningún CD)'];
}
/** CD de la tabla CD | HL: como en el Excel, con las plantas (salvo que se elijan CD). */
function cdsRanking(): string[] | null {
  const base = filtro.cds.length ? filtro.cds : [...(opciones?.cds ?? []), ...(opciones?.plantas ?? CDS_PLANTA)];
  return filtro.cds.length || filtro.gerencias.length ? base.filter(enGerencias) : null;
}

function recalcular() {
  if (!filas || !filtro.dia) return;
  try {
    resultado = calcularInventario(filas, { dia: filtro.dia, cds: cdsParaCalculo(), canales: filtro.canales, categorias: filtro.categorias });
    pintarResumen(resultado);
    pintarPestana();
  } catch (error) {
    resumenTexto.dataset.tipo = 'error';
    resumenTexto.textContent = `No se pudo calcular: ${(error as Error).message}`;
  }
}

// ---------- Pestañas: las hojas del Excel ----------

const barraHojas = porId('inHojas');
const botones = new Map<Pestana, HTMLButtonElement>([['ocupacion', porId<HTMLButtonElement>('inTabOcupacion')]]);
const enlace = (nombre: string) => normal(nombre).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
for (const h of HOJAS) {
  const b = crear('button', 't1-chip in-hoja-pestana', h.nombre);
  b.type = 'button';
  b.id = `inTab-${enlace(h.nombre)}`;
  b.setAttribute('role', 'tab');
  b.setAttribute('aria-controls', 'inPanelHoja');
  b.setAttribute('aria-selected', 'false');
  b.tabIndex = -1;
  b.title = h.descripcion;
  // El color de la pestaña en el Excel (rojo en Regional Res, Regional Norte y Llave TSO; verde en Portafolio).
  if (h.color) b.style.setProperty('--pestana', h.color);
  barraHojas.append(b);
  botones.set(h.nombre, b);
}
const ordenPestanas: Pestana[] = [...botones.keys()];
function elegirPestana(p: Pestana, foco = false) {
  pestana = botones.has(p) ? p : 'ocupacion';
  for (const [k, b] of botones) { const activa = k === pestana; b.setAttribute('aria-selected', String(activa)); b.tabIndex = activa ? 0 : -1; }
  porId('inPanelOcupacion').hidden = pestana !== 'ocupacion';
  const panel = porId('inPanelHoja');
  panel.hidden = pestana === 'ocupacion';
  panel.setAttribute('aria-labelledby', botones.get(pestana)!.id);
  if (foco) botones.get(pestana)!.focus();
  history.replaceState(history.state, '', pestana === 'ocupacion' ? location.pathname : `#${enlace(pestana)}`);
  pintarPestana();
}
// Con flechas del teclado, como pide el patrón de pestañas.
for (const [p, boton] of botones) {
  boton.addEventListener('click', () => elegirPestana(p));
  boton.addEventListener('keydown', e => {
    const i = ordenPestanas.indexOf(p), n = ordenPestanas.length;
    const otra = e.key === 'ArrowRight' ? ordenPestanas[(i + 1) % n] : e.key === 'ArrowLeft' ? ordenPestanas[(i + n - 1) % n] : e.key === 'Home' ? ordenPestanas[0] : e.key === 'End' ? ordenPestanas[n - 1] : null;
    if (otra) { e.preventDefault(); elegirPestana(otra, true); }
  });
}
pestana = ordenPestanas.find(p => p !== 'ocupacion' && enlace(p) === location.hash.slice(1)) ?? 'ocupacion';

// ---------- Hojas de tablas dinámicas ----------

/** Campos que ya filtra la barra de arriba (los demás segmentadores de cada hoja van dentro de la hoja). */
const FILTROS_GENERALES = new Set(['fecha', 'mes', 'semana', 'gerencia', 'cd', 'categorias', 'canal']);
/** Lo elegido en los segmentadores propios de cada hoja: hoja → campo → ítems. */
const elegidosHoja = new Map<string, Record<string, string[]>>();
const multisHoja = new Map<string, { campo: string; llenar: (opciones: { valor: string; texto: string }[], elegidos: string[], todos: string) => void }[]>();
/** Filas de cada día (para no recorrer todo el inventario en cada tabla). */
let porFecha = new Map<number, FilaInventario[]>();
function agruparPorFecha() {
  porFecha = new Map();
  for (const f of filas ?? []) { let l = porFecha.get(f.fecha); if (!l) { l = []; porFecha.set(f.fecha, l); } l.push(f); }
}
const textoItem = (d: Dato, campo: string) => (typeof d === 'number' && normal(campo) === 'fecha' ? fecha(d) : String(d));

/** Los segmentadores propios de la hoja (los que no están arriba), como listas con casillas. */
function segmentadoresHoja(hoja: (typeof HOJAS)[number], filasHoja: readonly FilaInventario[]) {
  const caja = porId('inHojaFiltros');
  const campos = hoja.segmentadores.filter(c => !FILTROS_GENERALES.has(normal(c)));
  caja.hidden = !campos.length;
  if (!campos.length) { caja.replaceChildren(); return; }
  const elegidos = elegidosHoja.get(hoja.nombre) ?? {};
  elegidosHoja.set(hoja.nombre, elegidos);
  let multis = multisHoja.get(hoja.nombre);
  if (!multis || caja.dataset.hoja !== hoja.nombre) {
    caja.replaceChildren();
    caja.dataset.hoja = hoja.nombre;
    multis = campos.map((campo, i) => {
      const id = `inSeg${i}`;
      const raiz = crear('div', 't1-campo t1-multi');
      raiz.id = id;
      const etiqueta = crear('span', 't1-etiqueta', campo);
      etiqueta.id = `${id}Et`;
      raiz.append(etiqueta);
      caja.append(raiz);
      const m = crearMultiHoja(id, etiqueta.id, `Todos (${campo})`, lista => { elegidos[campo] = lista; pintarHoja(); });
      return { campo, llenar: m.llenar };
    });
    multisHoja.set(hoja.nombre, multis);
  }
  for (const m of multis) {
    const items = new Map<string, Dato>();
    for (const f of filasHoja) { const d = dimension(f, m.campo); items.set(String(d), d); }
    const opciones = [...items.values()].sort((a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : String(a).localeCompare(String(b), 'es', { numeric: true }))).map(d => ({ valor: String(d), texto: textoItem(d, m.campo) || '(en blanco)' }));
    elegidos[m.campo] = (elegidos[m.campo] ?? []).filter(v => items.has(v));
    m.llenar(opciones, elegidos[m.campo], 'Todos');
  }
}

function pintarHoja() {
  const hoja = HOJAS.find(h => h.nombre === pestana);
  if (!hoja || !filas) return;
  porId('inHojaT').textContent = hoja.nombre;
  porId('inHojaS').textContent = hoja.descripcion;
  const nota = porId('inHojaNota');
  nota.hidden = !hoja.faltan?.length;
  nota.textContent = hoja.faltan?.length ? `Esta hoja también usa datos que la app aún no tiene: ${hoja.faltan.join('; ')}.` : '';
  // Fechas: un día (la elegida arriba) o las fechas visibles (Mes y Semana de arriba) para las tablas por fecha.
  const delDia = porFecha.get(filtro.dia) ?? [];
  const rango = fechasVisibles().flatMap(d => porFecha.get(d) ?? []);
  const usaRango = hoja.tablas.some(t => t.fecha === 'rango');
  segmentadoresHoja(hoja, usaRango ? rango : delDia);
  const q = porId<HTMLInputElement>('inHojaBuscar').value.trim().toLowerCase();
  const buscar = (l: readonly FilaInventario[]) => (q ? l.filter(f => `${f.codigo} ${f.descripcion} ${f.cd} ${f.centro}`.toLowerCase().includes(q)) : l);
  const base: Record<string, readonly Dato[]> = {};
  const cds = cdsParaCalculo();
  if (cds.length) base.CD = cds;
  if (filtro.categorias.length) base['Categorías'] = filtro.categorias;
  if (filtro.canales.length) base.Canal = filtro.canales;
  for (const [campo, lista] of Object.entries(elegidosHoja.get(hoja.nombre) ?? {})) if (lista.length) base[campo] = lista;
  porId('inHojaTablas').replaceChildren(...hoja.tablas.map(t => tablaDinamica(t, buscar(t.fecha === 'rango' ? rango : t.fecha === 'dia' ? delDia : filas!), base)));
}
let esperaHoja = 0;
porId('inHojaBuscar').addEventListener('input', () => { clearTimeout(esperaHoja); esperaHoja = window.setTimeout(pintarHoja, 200); });

// ---------- Filtros ----------

/** Lista desplegable con casillas (CD, canal y categoría). */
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
  return { boton, valor, lista };
}
const multis: Record<Lista, ReturnType<typeof crearMulti>> = {
  gerencias: crearMulti('inMultiGerencias', 'inGerenciasEt', 'gerencias', 'Todas las gerencias'),
  cds: crearMulti('inMultiCds', 'inCdsEt', 'cds', 'La regional (todos los CD sin las plantas)'),
  categorias: crearMulti('inMultiCategorias', 'inCategoriasEt', 'categorias', 'Todas las categorías'),
  canales: crearMulti('inMultiCanales', 'inCanalesEt', 'canales', 'Todos los canales'),
};
const NOMBRE_LISTA: Record<Lista, string> = { gerencias: 'Gerencia', cds: 'CD', canales: 'Canal', categorias: 'Categoría' };

function pintarFiltros() {
  if (!opciones) return;
  // Como los segmentadores del Excel: al elegir gerencias, la lista de CD muestra solo los suyos.
  filtro.cds = filtro.cds.filter(enGerencias);
  llenarFechas();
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
  const valores: Record<Lista, { valor: string; detalle?: string }[]> = {
    gerencias: [...new Set([...opciones.cds, ...opciones.plantas].map(cd => GERENCIA_DE_CD[cd]).filter(Boolean))].sort(porTexto).map(valor => ({ valor })),
    cds: [...opciones.cds.filter(enGerencias).map(valor => ({ valor })), ...opciones.plantas.filter(enGerencias).map(valor => ({ valor, detalle: 'planta' }))],
    canales: opciones.canales.map(valor => ({ valor })),
    categorias: opciones.categorias.map(valor => ({ valor })),
  };
  for (const cual of Object.keys(multis) as Lista[]) {
    const m = multis[cual];
    m.lista.classList.toggle('t1-multi-lista-2', valores[cual].length > 8);
    m.lista.replaceChildren(...valores[cual].map(v => casilla(v.valor, v.valor, filtro[cual].includes(v.valor), v.detalle)));
    const elegidos = filtro[cual];
    m.valor.textContent = !elegidos.length ? (cual === 'cds' ? 'Regional' : 'Todos') : elegidos.length === 1 ? elegidos[0] : `${elegidos.length} elegidos`;
    m.boton.classList.toggle('t1-con-valor', elegidos.length > 0);
  }
  const lista = porId('inActivos');
  const activos = (Object.keys(multis) as Lista[]).flatMap(cual => filtro[cual].map(v => [cual, v] as const));
  lista.hidden = !activos.length;
  lista.replaceChildren(...activos.map(([cual, valor]) => {
    const li = crear('li');
    const b = crear('button', 't1-activo');
    b.type = 'button';
    const texto = `${NOMBRE_LISTA[cual]}: ${valor}`;
    b.setAttribute('aria-label', `Quitar filtro ${texto}`);
    b.append(crear('span', undefined, texto), icono('M7 7l10 10M17 7 7 17'));
    b.addEventListener('click', () => {
      filtro[cual] = filtro[cual].filter(x => x !== valor);
      anuncio.textContent = `Se quitó el filtro ${texto}.`;
      pintarFiltros(); recalcular();
      porId<HTMLButtonElement>('inLimpiar').focus();
    });
    li.append(b);
    return li;
  }));
}
/** Fechas que se pueden elegir con el mes y la semana elegidos. */
const fechasVisibles = () => (opciones?.dias ?? []).filter(d => (!filtro.mes || mesDeDia(d) === filtro.mes) && (!filtro.semana || semanaDeDia(d) === filtro.semana));
/** Mes, Fecha y Semana se acotan entre sí como los segmentadores del Excel; la fecha elegida siempre es una de las visibles. */
function llenarFechas() {
  if (!opciones) return;
  const meses = [...new Set(opciones.dias.map(mesDeDia))].reverse();
  campoMes.replaceChildren(new Option('Todos', ''), ...meses.map(m => new Option(nombreMes(m), m)));
  campoMes.value = filtro.mes;
  const semanas = [...new Set(opciones.dias.filter(d => !filtro.mes || mesDeDia(d) === filtro.mes).map(semanaDeDia))].sort((a, b) => b - a);
  campoSemana.replaceChildren(new Option('Todas', '0'), ...semanas.map(s => new Option(`Semana ${s}`, String(s))));
  campoSemana.value = String(filtro.semana);
  const fechas = fechasVisibles();
  campoDia.replaceChildren(...[...fechas].reverse().map(d => new Option(fechaLarga(d), String(d))));
  campoDia.value = String(filtro.dia);
}
/** Al cambiar el mes o la semana, si la fecha elegida queda por fuera, se pasa a la última que queda. */
function ajustarFecha() {
  const fechas = fechasVisibles();
  if (fechas.length && !fechas.includes(filtro.dia)) filtro.dia = fechas[fechas.length - 1];
  diaPorDefecto = false;
  pintarFiltros();
  recalcular();
}
campoMes.addEventListener('change', () => {
  filtro.mes = campoMes.value;
  if (filtro.semana && !(opciones?.dias ?? []).some(d => mesDeDia(d) === filtro.mes && semanaDeDia(d) === filtro.semana)) filtro.semana = 0;
  ajustarFecha();
});
campoSemana.addEventListener('change', () => { filtro.semana = Number(campoSemana.value); ajustarFecha(); });
campoDia.addEventListener('change', () => { filtro.dia = Number(campoDia.value); diaPorDefecto = false; recalcular(); });
porId('inLimpiar').addEventListener('click', () => {
  filtro.mes = ''; filtro.semana = 0; filtro.gerencias = []; filtro.cds = []; filtro.canales = []; filtro.categorias = [];
  if (opciones?.dias.length) filtro.dia = opciones.dias[opciones.dias.length - 1];
  diaPorDefecto = true;
  anuncio.textContent = 'Se quitaron los filtros.';
  pintarFiltros(); recalcular();
});

// ---------- Carga de datos ----------

function mostrarVacio(sinDatos: boolean) {
  porId('inVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('#inFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      carga = await consultarEstado();
      porId('inHeroDatos').textContent = textoCarga(carga);
      if (!carga) {
        filas = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay datos: súbelos en Carga de datos.';
        return;
      }
      resumenTexto.textContent = `Cargando ${plural(carga.filas, 'registro', 'registros')} de inventario…`;
      filas = filasInventario(await pedirDatos(carga));
      agruparPorFecha();
      opciones = opcionesInventario(filas);
      const todosCds = [...opciones.cds, ...opciones.plantas];
      filtro.cds = filtro.cds.filter(v => todosCds.includes(v));
      filtro.canales = filtro.canales.filter(v => opciones!.canales.includes(v));
      filtro.categorias = filtro.categorias.filter(v => opciones!.categorias.includes(v));
      if (!fechasVisibles().length) { filtro.mes = ''; filtro.semana = 0; }
      const visibles = fechasVisibles();
      if (diaPorDefecto || !visibles.includes(filtro.dia)) filtro.dia = visibles[visibles.length - 1];
      mostrarVacio(false);
      pintarFiltros();
      elegirPestana(pestana);
      recalcular();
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

/** Si alguien sube datos mientras la página está abierta, se cargan sin recargar. */
async function revisarCargasNuevas() {
  if (cargando || document.hidden) return;
  try {
    const nueva = await consultarEstado();
    if ((nueva?.creado_en ?? null) !== (carga?.creado_en ?? null) && !cargando) await cargar();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCargasNuevas(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCargasNuevas(); });

void cargar();

import * as XLSX from 'xlsx';
import { COLUMNAS_PREVENTAS, metricasPreventa, normalizarPreventa } from '../shared/preventas';
import type { FilaPreventa } from '../shared/preventas';
import { avisosCorte } from '../shared/preventas-revision';
import type { CortePreventa } from '../shared/preventas-revision';
import { DIAS_TOUCHLESS, llaveCd, touchlessPorCd, type Touchless } from '../shared/touchless';

type Snapshot = { fecha: number; material: string; descripcion: string; cd: string; agotados: number };
type Datos = { lote: { id: string | null; archivo: string }; filas: { id: number; valores: FilaPreventa }[]; snapshot: Snapshot[]; cortes?: CortePreventa[]; persistido: boolean };
type Vista = 'datos' | 'canal' | 'so';
type Filtros = { fechas: number[]; cds: string[]; canal: string; categoria: string; texto: string };
type Celda = string | number | null;
type Resumen = { cd: string; preventa: number; disponible: number; agotados: number; so: number };
type Bloque = { filas: Resumen[]; total: Resumen };
type FilaMatriz = { cd: string; valores: (number | null)[]; total: number };
// Las 6 tablas de la hoja "Preventa Regional Norte": total por CD, dos matrices CD × canal y una tabla por canal.
type TablaResumen = { tipo: 'total' | 'canal'; fecha: number; canal: string } & Bloque;
type TablaMatriz = { tipo: 'disponible' | 'preventa'; fecha: number; canales: string[]; filas: FilaMatriz[]; totales: number[]; total: number };
type Tabla = TablaResumen | TablaMatriz;
const esMatriz = (t: Tabla): t is TablaMatriz => t.tipo === 'disponible' || t.tipo === 'preventa';

const el = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const select = (id: string) => el<HTMLSelectElement>(id);
const campo = (id: string) => el<HTMLInputElement>(id);
const numero = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 2 });
const entero = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 0 });
const porcentaje = new Intl.NumberFormat('es-CO', { style: 'percent', maximumFractionDigits: 2 });
const fechaIso = (n: number) => new Date((n - 25569) * 86400000).toISOString().slice(0, 10);
const fechaTexto = (n: number) => fechaIso(n).split('-').reverse().join('/');
const esc = (v: unknown) => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!));
const sinTildes = (v: string) => v.normalize('NFD').replace(/[̀-ͯ]/g, '').toLocaleLowerCase('es');
const ordenTexto = (a: string, b: string) => a.localeCompare(b, 'es');
const plural = (n: number, uno: string, varios: string) => `${n} ${n === 1 ? uno : varios}`;
// Canales de la hoja Preventa Regional Norte, en su orden. Cualquier otro valor se marca para revisar en origen.
const CANALES = ['TAT', 'KA', 'T4'];
const CALENDARIO = '<svg class="pv-ico" viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>';
const TITULOS = { total: 'Preventa total', disponible: 'Preventa disponible por canal', preventa: 'Preventa por canal' } as const;
const MEDIDAS = { disponible: 'HL Disp Prev', preventa: 'HL Preventa' } as const;
const TEXTOS: Record<Vista, { titulo: string; resalte: string }> = {
  datos: { titulo: 'Datos de ', resalte: 'preventa' },
  canal: { titulo: 'Preventa por ', resalte: 'canal' },
  so: { titulo: 'SO · ', resalte: 'Agotados' },
};

let datos: Datos | null = null;
let vista: Vista = 'canal', pagina = 0, ocupado = false;
// Filtros aplicados; el panel lateral es un borrador hasta pulsar Aplicar.
let aplicados: Filtros = { fechas: [], cds: [], canal: '', categoria: '', texto: '' };
const fechasVista: Partial<Record<Vista, number[]>> = {};
let cabeceras: string[] = [], tabla: Celda[][] = [], totales: Celda[] = [];
let mostrarTodosSo = false, totalMaterialesSo = 0;
let tablasCanal: Tabla[] = [];
let pendiente: { archivo: string; filas: FilaPreventa[]; snapshot: Snapshot[] } | null = null;
let exportarDatos: FilaPreventa[] = [];

// ---------- Touchless ----------
// El pronóstico semanal «Operativa Touchless» se suma a la preventa del día en una columna más de cada tabla (vista por
// canal): se suma un día, la semana elegida dividida entre DIAS_TOUCHLESS (lunes a sábado).
// Se guarda en este navegador (solo los totales por semana, CD y categoría) para no tener que subirlo cada vez.
const GUARDADO_TL = 'preventa-touchless';
let touchless: (Touchless & { semana: string }) | null = (() => {
  try { const t = JSON.parse(localStorage.getItem(GUARDADO_TL) ?? 'null'); return t?.semanas?.length ? t : null; } catch { return null; }
})();
const guardarTouchless = () => { try { if (touchless) localStorage.setItem(GUARDADO_TL, JSON.stringify(touchless)); else localStorage.removeItem(GUARDADO_TL); } catch { /* Sin almacenamiento: queda hasta recargar. */ } };
/** Preventa de cada CD por corte, con los filtros de CD y categoría pero sin el de canal: con ella se reparte el Touchless. */
let preventaPorCd = new Map<number, Map<string, number>>();
/** Un día del Touchless de la semana elegida, por CD (llave sin tildes), o null si no aplica (sin archivo o con filtro de material). */
function touchlessActual(): Map<string, { cd: string; hl: number }> | null {
  if (!touchless || !touchless.porSemana[touchless.semana] || efectivos().texto) return null;
  return touchlessPorCd(touchless, touchless.semana, efectivos().categoria, DIAS_TOUCHLESS);
}
/** «un día de la semana 53 (la semana entre 6)» */
const unDiaTl = () => `un día de la semana ${touchless?.semana ?? ''} (la semana entre ${DIAS_TOUCHLESS})`;
const TITULO_TL = { resumen: 'Preventa + Touchless', matriz: 'Total + Touchless' } as const;
/**
 * Columna nueva de una tabla: la preventa de cada fila más su parte del Touchless del CD. La parte es el peso de la fila
 * en la preventa del CD (en TAT, KA y T4 se reparte por canal); el Touchless completo va en Preventa total y en las
 * matrices, que llevan toda la preventa del CD. Un CD sin preventa en el corte no suma en ninguna tabla (la nota lo
 * nombra). null si no hay Touchless.
 */
function columnaTouchless(t: Tabla): { filas: number[]; partes: number[]; total: number } | null {
  const tl = touchlessActual();
  if (!tl) return null;
  const delCorte = preventaPorCd.get(t.fecha) ?? new Map<string, number>();
  const matrizPreventa = tablasCanal.find((x): x is TablaMatriz => x.tipo === 'preventa' && x.fecha === t.fecha);
  const filas = esMatriz(t) ? t.filas.map(g => ({ cd: g.cd, base: g.total, preventa: matrizPreventa?.filas.find(m => m.cd === g.cd)?.total ?? g.total }))
    : t.filas.map(g => ({ cd: g.cd, base: g.preventa, preventa: g.preventa }));
  const partes = filas.map(({ cd, preventa }) => {
    const hl = tl.get(llaveCd(cd))?.hl ?? 0, delCd = delCorte.get(llaveCd(cd)) ?? 0;
    if (!hl) return 0;
    return delCd > 1e-9 ? hl * Math.min(1, preventa / delCd) : 0;
  });
  const valores = filas.map((f, i) => f.base + partes[i]);
  return { filas: valores, partes, total: valores.reduce((a, b) => a + b, 0) };
}
// El aviso de canales por revisar se marca para ocultarlo en Preventa por canal, donde ya lo explica la nota de las tablas.
// Indicador de carga en pantalla (el mismo del Índice de frescura), además del aviso de estado.
let cargas = 0;
function mostrarCarga(titulo: string, detalle = 'Un momento, por favor') {
  cargas++; el('loadingTitle').textContent = titulo; el('loadingDetail').textContent = detalle; el('loadingIndicator').hidden = false;
}
function ocultarCarga() { cargas = Math.max(0, cargas - 1); if (!cargas) el('loadingIndicator').hidden = true; }
const reducido = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
// Al cambiar de vista se reinician las animaciones de entrada (portada, filtros, indicadores y tablas).
let vistaAnimada: Vista | null = null;
function reiniciarAnimaciones() {
  const principal = document.querySelector<HTMLElement>('.preventa-app');
  if (!principal) return;
  principal.classList.remove('pv-anim'); void principal.offsetWidth; principal.classList.add('pv-anim');
}
const estado = (mensaje: string, tipo = '') => { const aviso = el('preventaStatus'); aviso.textContent = mensaje; if (tipo) aviso.dataset.tipo = tipo; else delete aviso.dataset.tipo; };

const filasDatos = () => (datos?.filas ?? []).map(f => f.valores);
const unicos = (valores: unknown[]) => [...new Set(valores.map(v => String(v ?? '')).filter(Boolean))].sort(ordenTexto);
function fechasDisponibles(v: Vista) {
  const fechas = new Set(filasDatos().map(f => Number(f[0])));
  if (v === 'so') for (const s of datos?.snapshot ?? []) fechas.add(s.fecha);
  return [...fechas].filter(Number.isFinite).sort((a, b) => a - b);
}
function fechasPorDefecto(v: Vista) {
  const fechas = fechasDisponibles(v);
  return fechas.length ? [fechas[fechas.length - 1]] : [];
}
function fechasValidas(v: Vista, fechas: number[] | undefined) {
  const disponibles = new Set(fechasDisponibles(v)), validas = (fechas ?? []).filter(f => disponibles.has(f));
  if (!validas.length) return fechasPorDefecto(v);
  return v === 'canal' ? validas : [validas[validas.length - 1]];
}
// Las fechas que solo existen en la hoja SO son cortes históricos sin canal ni categoría.
const esHistorico = (fecha: number) => vista === 'so' && !filasDatos().some(f => Number(f[0]) === fecha);

function opciones(id: string, valores: string[], valor: string) {
  const control = select(id);
  control.replaceChildren(new Option('Todos', ''), ...valores.map(v => new Option(v, v)));
  control.value = valores.includes(valor) ? valor : '';
}
function cdsDisponibles(fecha: number) {
  return esHistorico(fecha) ? unicos((datos?.snapshot ?? []).filter(s => s.fecha === fecha).map(s => s.cd)) : unicos(filasDatos().map(f => f[21]));
}
function filtrarListaCds() {
  const texto = sinTildes(campo('pvCdSearch').value.trim());
  for (const item of el('pvCds').querySelectorAll<HTMLElement>('.pv-check')) item.hidden = !!texto && !(item.dataset.buscar ?? '').includes(texto);
  el('pvCds').scrollTop = 0;
}
function resumenCds() {
  const total = el('pvCds').querySelectorAll('input[name="pvCd"]').length, marcados = el('pvCds').querySelectorAll('input[name="pvCd"]:checked').length;
  el('pvCdHint').textContent = !total ? '' : marcados ? `${marcados} de ${total} CD seleccionados.` : `Sin selección: se incluyen los ${total} CD.`;
}
// Los CD se comparan sin tildes: la hoja SO escribe "La Arenosa" y la hoja Datos "La Árenosa".
const mismaCd = (seleccion: string[]) => { const claves = new Set(seleccion.map(sinTildes)); return (cd: string) => claves.has(sinTildes(cd)); };
const canalesDisponibles = () => unicos(filasDatos().map(f => f[15]));
const categoriasDisponibles = () => unicos(filasDatos().map(f => f[29]));
function dibujarCds(fecha: number, seleccion: string[]) {
  const cds = cdsDisponibles(fecha), marcado = mismaCd(seleccion);
  el('pvCds').innerHTML = cds.length ? cds.map(cd => `<label class="pv-check" data-buscar="${esc(sinTildes(cd))}"><input type="checkbox" name="pvCd" value="${esc(cd)}"${marcado(cd) ? ' checked' : ''}><span>${esc(cd)}</span></label>`).join('') : '<p class="pv-empty-list">Sin centros para esta fecha.</p>';
  filtrarListaCds(); resumenCds();
}
// Filtros que realmente aplican en la vista y la fecha actuales. `aplicados` conserva lo que eligió la persona;
// aquí solo se ajusta a lo que existe (el corte histórico de SO no tiene canal ni categoría), sin borrar la elección.
function efectivos(f: Filtros = aplicados): Filtros {
  const fechas = f.fechas.length ? f.fechas : vista === 'canal' ? fechasDisponibles(vista) : fechasPorDefecto(vista);
  const fecha = fechas[0] ?? NaN, historico = esHistorico(fecha);
  return {
    fechas,
    cds: f.cds.length ? cdsDisponibles(fecha).filter(mismaCd(f.cds)) : [],
    canal: !historico && canalesDisponibles().includes(f.canal) ? f.canal : '',
    categoria: !historico && categoriasDisponibles().includes(f.categoria) ? f.categoria : '',
    texto: f.texto,
  };
}
function estadoHistorico(fecha: number) {
  const historico = esHistorico(fecha), f = efectivos({ ...aplicados, fechas: [fecha] });
  for (const [id, valor] of [['pvCanal', f.canal], ['pvCategoria', f.categoria]] as const) { select(id).disabled = historico; select(id).value = historico ? '' : valor; }
}
function leerBorrador(): Filtros {
  const marcados = (name: string) => [...el('pvFilters').querySelectorAll<HTMLInputElement>(`input[name="${name}"]:checked`)].map(i => i.value);
  return {
    fechas: marcados('pvFecha').map(Number),
    cds: marcados('pvCd'),
    // Con el corte histórico de SO los selects quedan bloqueados: se conserva el canal y la categoría elegidos.
    canal: select('pvCanal').disabled ? aplicados.canal : select('pvCanal').value,
    categoria: select('pvCategoria').disabled ? aplicados.categoria : select('pvCategoria').value,
    texto: campo('pvSearch').value.trim(),
  };
}
const clave = (f: Filtros) => { const e = efectivos(f); return JSON.stringify([[...e.fechas].sort((a, b) => a - b), e.cds.map(sinTildes).sort(), e.canal, e.categoria, e.texto]); };
function marcarPendiente() {
  const hay = !!datos && clave(leerBorrador()) !== clave(aplicados);
  el('pvPending').hidden = !hay; el('applyPvFilters').classList.toggle('pv-pendiente', hay);
}
function sincronizarFiltros() {
  const tipo = vista === 'canal' ? 'checkbox' : 'radio';
  el('pvFechas').innerHTML = fechasDisponibles(vista).map(n => `<label class="pv-check"><input type="${tipo}" name="pvFecha" value="${n}"${aplicados.fechas.includes(n) ? ' checked' : ''}><span>${fechaTexto(n)}</span>${vista === 'so' && esHistorico(n) ? '<small>Hoja SO</small>' : ''}</label>`).join('') || '<p class="pv-empty-list">Sin fechas disponibles.</p>';
  const f = efectivos();
  opciones('pvCanal', canalesDisponibles(), f.canal);
  opciones('pvCategoria', categoriasDisponibles(), f.categoria);
  campo('pvSearch').value = aplicados.texto;
  const fecha = aplicados.fechas[0] ?? NaN;
  dibujarCds(fecha, f.cds);
  estadoHistorico(fecha);
  marcarPendiente();
}
function aplicar() {
  if (!datos) return;
  const borrador = leerBorrador();
  // Sin fechas marcadas en Preventa por canal se muestran todas; en las demás vistas siempre hay una.
  aplicados = { ...borrador, fechas: borrador.fechas.length ? borrador.fechas : vista === 'canal' ? fechasDisponibles(vista) : fechasPorDefecto(vista) };
  fechasVista[vista] = aplicados.fechas; pagina = 0;
  sincronizarFiltros(); render();
}

function filtrar(f: Filtros) {
  const texto = f.texto.toLocaleLowerCase('es');
  return filasDatos().filter(r => f.fechas.includes(Number(r[0])) && (!f.cds.length || f.cds.includes(String(r[21]))) && (!f.canal || String(r[15]) === f.canal) && (!f.categoria || String(r[29] ?? '') === f.categoria) && (!texto || `${r[3]} ${r[4]}`.toLocaleLowerCase('es').includes(texto)));
}
function sumar(filas: FilaPreventa[]) {
  return filas.reduce((a, f) => { const m = metricasPreventa(f); a.preventa += m.preventa; a.disponible += m.disponible; a.agotados += m.agotados; return a; }, { preventa: 0, disponible: 0, agotados: 0 });
}
// Los indicadores cuentan hasta su valor; con "reducir movimiento" se muestran directamente.
const valoresKpi = new Map<string, number>(), turnoKpi = new Map<string, number>();
function kpi(id: string, valor: number | null, formato: (n: number) => string = n => numero.format(n), unidad = 'HL') {
  const nodo = el(id), turno = (turnoKpi.get(id) ?? 0) + 1;
  turnoKpi.set(id, turno); nodo.classList.remove('pv-kpi-texto');
  if (valor === null) { valoresKpi.delete(id); nodo.textContent = '—'; return; }
  const pintar = (n: number) => { nodo.innerHTML = `${formato(n)}${unidad ? `<small>${unidad}</small>` : ''}`; };
  const desde = valoresKpi.get(id) ?? 0;
  valoresKpi.set(id, valor);
  if (reducido() || desde === valor) { pintar(valor); return; }
  const inicio = performance.now(), duracion = 1000;
  const paso = () => {
    if (turnoKpi.get(id) !== turno) return;
    // Se mide con el mismo reloj que el inicio y se limita a 0–1: así nunca se muestra un valor fuera del rango.
    const p = Math.min(1, Math.max(0, (performance.now() - inicio) / duracion));
    pintar(p < 1 ? desde + (valor - desde) * (1 - Math.pow(1 - p, 3)) : valor);
    if (p < 1) requestAnimationFrame(paso);
  };
  requestAnimationFrame(paso);
  // Respaldo: si el navegador pausa las animaciones (pestaña en segundo plano), el valor exacto queda igual al terminar.
  setTimeout(() => { if (turnoKpi.get(id) === turno) { turnoKpi.set(id, turno + 1); pintar(valor); } }, duracion + 150);
}
function kpiTexto(id: string, texto: string, detalle: string) {
  turnoKpi.set(id, (turnoKpi.get(id) ?? 0) + 1); valoresKpi.delete(id);
  el(id).classList.add('pv-kpi-texto');
  el(id).innerHTML = `${esc(texto)}${detalle ? `<small>${esc(detalle)}</small>` : ''}`;
}
// Solo en SO · Agotados: la hoja SO no trae pedidos ni inventario, así que en lugar de los indicadores de preventa
// (que quedarían en "—") se muestran indicadores de agotados, con datos en los dos cortes. Las demás vistas no cambian.
const ETIQUETAS_SO = ['Agotados totales', 'Materiales con agotados', 'CD con agotados', 'CD más afectado'];
const ICONOS_SO = [
  '<svg class="pv-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3.5 2.5 20h19z"/><path d="M12 10v4.5M12 17.2v.3"/></svg>',
  '<svg class="pv-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="m12 2.5 8.5 4.75v9.5L12 21.5l-8.5-4.75v-9.5z"/><path d="m3.5 7.25 8.5 4.75 8.5-4.75M12 12v9.5"/></svg>',
  '<svg class="pv-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M19 10c0 5-7 11.5-7 11.5S5 15 5 10a7 7 0 1 1 14 0Z"/><circle cx="12" cy="10" r="2.5"/></svg>',
  '<svg class="pv-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="m3 7 6 6 4-4 8 8"/><path d="M21 11v6h-6"/></svg>',
];
const tarjetasKpi = [...document.querySelectorAll<HTMLElement>('.pv-kpi')].map(tarjeta => {
  const etiqueta = tarjeta.querySelector<HTMLElement>('div > span')!, icono = tarjeta.querySelector<HTMLElement>('.pv-kpi-icon')!;
  return { etiqueta, icono, base: { etiqueta: etiqueta.textContent ?? '', icono: icono.innerHTML } };
});
function configurarKpis() {
  const so = vista === 'so';
  tarjetasKpi.forEach((t, i) => {
    const etiqueta = so ? ETIQUETAS_SO[i] : t.base.etiqueta;
    if (t.etiqueta.textContent !== etiqueta) { t.etiqueta.textContent = etiqueta; t.icono.innerHTML = so ? ICONOS_SO[i] : t.base.icono; }
  });
}
// Agrupa por CD con TODOS los centros que tienen registros, ordenados por participación SO como en el Excel.
function resumir(filas: FilaPreventa[]): Bloque {
  const grupos = new Map<string, Resumen>();
  for (const f of filas) {
    const cd = String(f[21]), m = metricasPreventa(f), g = grupos.get(cd) ?? { cd, preventa: 0, disponible: 0, agotados: 0, so: 0 };
    g.preventa += m.preventa; g.disponible += m.disponible; g.agotados += m.agotados; grupos.set(cd, g);
  }
  const lista = [...grupos.values()].map(g => ({ ...g, so: g.preventa ? g.agotados / g.preventa : 0 }))
    .sort((a, b) => b.so - a.so || b.agotados - a.agotados || b.preventa - a.preventa || ordenTexto(a.cd, b.cd));
  const total = lista.reduce((t, g) => ({ ...t, preventa: t.preventa + g.preventa, disponible: t.disponible + g.disponible, agotados: t.agotados + g.agotados }), { cd: 'Total general', preventa: 0, disponible: 0, agotados: 0, so: 0 });
  total.so = total.preventa ? total.agotados / total.preventa : 0;
  return { filas: lista, total };
}
// Matriz CD × canal (columnas TAT, KA, T4 y Total general), ordenada por el total como la tabla dinámica.
function matriz(filas: FilaPreventa[], canales: string[], medida: (m: ReturnType<typeof metricasPreventa>) => number): Omit<TablaMatriz, 'tipo' | 'fecha'> {
  const porCd = new Map<string, FilaMatriz>();
  for (const f of filas) {
    const i = canales.indexOf(String(f[15]));
    if (i < 0) continue;
    const cd = String(f[21]), valor = medida(metricasPreventa(f)), g = porCd.get(cd) ?? { cd, valores: canales.map((): number | null => null), total: 0 };
    g.valores[i] = (g.valores[i] ?? 0) + valor; g.total += valor; porCd.set(cd, g);
  }
  const lista = [...porCd.values()].sort((a, b) => b.total - a.total || ordenTexto(a.cd, b.cd));
  const totales = canales.map((_, i) => lista.reduce((s, g) => s + (g.valores[i] ?? 0), 0));
  return { canales, filas: lista, totales, total: lista.reduce((s, g) => s + g.total, 0) };
}
function construirTablas(filas: FilaPreventa[], fechas: number[]) {
  const tablas: Tabla[] = [];
  for (const fecha of [...fechas].sort((a, b) => a - b)) {
    const delCorte = filas.filter(f => Number(f[0]) === fecha);
    if (!delCorte.length) continue;
    const resumen = resumir(delCorte);
    tablas.push({ tipo: 'total', fecha, canal: '', ...resumen });
    // Como en el Excel, las matrices y las tablas por canal solo usan TAT, KA y T4; los demás canales se suman en el total.
    const canales = CANALES.filter(c => delCorte.some(f => String(f[15]) === c));
    if (!canales.length) continue;
    const disponible = matriz(delCorte, canales, m => m.disponible);
    const preventa = matriz(delCorte, canales, m => m.preventa);
    tablas.push({ tipo: 'disponible', fecha, ...disponible });
    tablas.push({ tipo: 'preventa', fecha, ...preventa });
    for (const canal of canales) tablas.push({ tipo: 'canal', fecha, canal, ...resumir(delCorte.filter(f => String(f[15]) === canal)) });
  }
  return tablas;
}
const celdaHl = (v: number) => Math.abs(v) < 1e-9 ? '-' : entero.format(Math.round(v) === 0 ? 0 : v);
const celdaSo = (v: number) => `${entero.format(v * 100)}%`;
// Semáforo del % de participación SO como el formato condicional del Excel: verde (mínimo), amarillo (mediana), rojo (máximo).
const VERDE = [61, 184, 120], AMARILLO = [242, 201, 76], ROJO = [239, 68, 68];
// Colores por defecto de la escala de tres colores de Excel, para la imagen exportada.
const COLORES_EXCEL: [number[], number[], number[]] = [[99, 190, 123], [255, 235, 132], [248, 105, 107]];
const mezcla = (a: number[], b: number[], t: number) => a.map((v, i) => Math.round(v + (b[i] - v) * Math.min(1, Math.max(0, t))));
function escalaSo(valores: number[], [bajo, medio, alto] = [VERDE, AMARILLO, ROJO]) {
  const orden = [...valores].sort((a, b) => a - b), n = orden.length;
  const min = orden[0] ?? 0, max = orden[n - 1] ?? 0, mediana = n ? (n % 2 ? orden[(n - 1) / 2] : (orden[n / 2 - 1] + orden[n / 2]) / 2) : 0;
  return (v: number) => max - min < 1e-12 ? (v > 0 ? medio : bajo) : v >= max ? alto : v <= min ? bajo
    : v <= mediana ? mezcla(bajo, medio, (v - min) / (mediana - min)) : mezcla(medio, alto, (v - mediana) / (max - mediana));
}
const encabezadoTarjeta = (t: Tabla) => `<header class="pv-card-head">${t.tipo === 'canal' ? `<span class="pv-pill">${esc(t.canal)}</span>` : `<span class="pv-card-title">${TITULOS[t.tipo]}</span>`}<span class="pv-card-count">${plural(t.filas.length, 'CD', 'CD')}</span><span class="pv-card-date">${CALENDARIO}${fechaTexto(t.fecha)}</span></header>`;
function tarjeta(t: Tabla, indice = 0) {
  const orden = ` style="--c:${indice};--n:${t.filas.length}"`;
  const corte = fechaTexto(t.fecha);
  const tl = columnaTouchless(t), semana = touchless?.semana ?? '';
  const celdaTl = (r: number | null) => !tl ? '' : r === null
    ? `<td class="pv-tl" title="${numero.format(tl.total)} HL">${celdaHl(tl.total)}</td>`
    : `<td class="pv-tl" title="${numero.format(tl.filas[r] - tl.partes[r])} HL + Touchless de un día (semana ${esc(semana)}): ${numero.format(tl.partes[r])} HL">${celdaHl(tl.filas[r])}</td>`;
  const cabeceraTl = (tipo: keyof typeof TITULO_TL) => tl ? `<th scope="col" class="pv-tl" title="Suma ${esc(unDiaTl())}">${TITULO_TL[tipo]}</th>` : '';
  if (esMatriz(t)) {
    // En el Excel la matriz de disponible muestra "-" donde no hay canal y la de preventa deja la celda vacía.
    const vacio = t.tipo === 'disponible' ? '-' : '';
    const fila = (cd: string, valores: (number | null)[], total: number, pie = false, r = 0) => `<tr${pie ? ' class="pv-total"' : ` style="--i:${r}"`}><th scope="row">${esc(cd)}</th>${valores.map(v => v === null ? `<td>${vacio}</td>` : `<td title="${numero.format(v)} HL">${celdaHl(v)}</td>`).join('')}<td class="pv-col-total" title="${numero.format(total)} HL">${celdaHl(total)}</td>${celdaTl(pie ? null : r)}</tr>`;
    return `<article class="pv-card pv-card-matriz"${orden}>${encabezadoTarjeta(t)}<div class="pv-card-scroll"><table class="pv-mini"><caption class="pv-sr">${TITULOS[t.tipo]} (${MEDIDAS[t.tipo]}) por centro de distribución, corte ${corte}</caption><thead><tr><th scope="col">CD</th>${t.canales.map(c => `<th scope="col">${esc(c)}</th>`).join('')}<th scope="col">Total general</th>${cabeceraTl('matriz')}</tr></thead><tbody>${t.filas.map((g, r) => fila(g.cd, g.valores, g.total, false, r)).join('')}</tbody><tfoot>${fila('Total general', t.totales, t.total, true)}</tfoot></table></div></article>`;
  }
  const color = escalaSo(t.filas.map(g => g.so));
  const fila = (g: Resumen, pie = false, r = 0) => `<tr${pie ? ' class="pv-total"' : ` style="--i:${r}"`}><th scope="row">${esc(g.cd)}</th>${[g.preventa, g.disponible].map(v => `<td title="${numero.format(v)} HL">${celdaHl(v)}</td>`).join('')}<td class="pv-ago" title="${numero.format(g.agotados)} HL">${celdaHl(g.agotados)}</td><td class="pv-so"${pie ? '' : ` style="--so:${color(g.so).join(' ')}"`} title="${porcentaje.format(g.so)}">${celdaSo(g.so)}</td>${celdaTl(pie ? null : r)}</tr>`;
  const nombre = t.tipo === 'canal' ? `Preventa del canal ${esc(t.canal)}` : TITULOS.total;
  return `<article class="pv-card"${orden}>${encabezadoTarjeta(t)}<div class="pv-card-scroll"><table class="pv-mini"><caption class="pv-sr">${nombre} por centro de distribución, corte ${corte}</caption><thead><tr><th scope="col">CD</th><th scope="col">HL Preventa</th><th scope="col">HL Disp Prev</th><th scope="col">Agotados</th><th scope="col">% Participación SO</th>${cabeceraTl('resumen')}</tr></thead><tbody>${t.filas.map((g, r) => fila(g, false, r)).join('')}</tbody><tfoot>${fila(t.total, true)}</tfoot></table></div></article>`;
}
// El archivo con que quedó el corte y cuándo se subió, para compararlo con el que se pegó en el Excel.
const subido = new Intl.DateTimeFormat('es-CO', { timeZone: 'America/Bogota', day: '2-digit', month: '2-digit', hour: 'numeric', minute: '2-digit' });
function origenCorte(fechas: number[]) {
  if (fechas.length !== 1) return '';
  const c = datos?.cortes?.find(x => x.fecha === fechas[0]);
  if (!c) return '';
  const cuando = new Date(c.creado_en);
  return ` (archivo «${c.archivo}»${Number.isNaN(cuando.getTime()) ? '' : `, subido el ${subido.format(cuando)}`})`;
}
function renderCanal(filas: FilaPreventa[]) {
  tablasCanal = construirTablas(filas, aplicados.fechas);
  preventaPorCd = new Map();
  for (const f of filtrar({ ...efectivos(), canal: '', texto: '' })) {
    const fecha = Number(f[0]), porCd = preventaPorCd.get(fecha) ?? new Map<string, number>(), cd = llaveCd(String(f[21]));
    porCd.set(cd, (porCd.get(cd) ?? 0) + metricasPreventa(f).preventa);
    preventaPorCd.set(fecha, porCd);
  }
  pintarControlesTouchless();
  const porFecha = new Map<number, Tabla[]>();
  for (const t of tablasCanal) porFecha.set(t.fecha, [...(porFecha.get(t.fecha) ?? []), t]);
  el('pvChannelTables').innerHTML = tablasCanal.length
    ? [...porFecha.values()].map(grupo => `<div class="pv-channel-grid${touchlessActual() ? ' pv-con-tl' : ''}">${grupo.map((t, i) => tarjeta(t, i)).join('')}</div>`).join('')
    : '<p class="pv-empty">No hay registros para los filtros seleccionados.</p>';
  const n = tablasCanal.length;
  el('pvTablesCount').textContent = !n ? 'Sin tablas' : `${plural(n, 'tabla', 'tablas')}${porFecha.size > 1 ? ` · ${plural(porFecha.size, 'fecha', 'fechas')}` : ''}`;
  const cortes = aplicados.fechas.map(fechaTexto).join(', '), filtro = efectivos();
  el('canalHelp').textContent = `Hoja Datos · ${aplicados.fechas.length === 1 ? 'corte' : 'cortes'} ${cortes}${origenCorte(aplicados.fechas)} · ${filtro.cds.length ? plural(filtro.cds.length, 'CD seleccionado', 'CD seleccionados') : 'todos los CD'}${filtro.canal ? ` · canal ${filtro.canal}` : ''}${filtro.categoria ? ` · categoría ${filtro.categoria}` : ''}${filtro.texto ? ` · material «${filtro.texto}»` : ''} · valores en HL. Los resúmenes se ordenan por participación SO y las matrices por el total de cada CD.`;
  // Los canales fuera de TAT, KA y T4 (p. ej. "x`º") solo se suman en Preventa total, igual que en el Excel.
  const otros = filas.filter(f => !CANALES.includes(String(f[15])));
  const avisos: string[] = [];
  const tl = touchlessActual();
  if (touchless && !tl && efectivos().texto) avisos.push('El Touchless no viene por material: quita el filtro de material para ver la columna Preventa + Touchless.');
  if (tl && touchless) {
    // Por corte, con la preventa de cada CD en todos los canales (con filtro de canal, lo de los otros canales no falta).
    const fechas = [...new Set(tablasCanal.map(t => t.fecha))], cds = efectivos().cds, enFiltro = cds.length ? mismaCd(cds) : () => true;
    const fuera = fechas.flatMap(fecha => {
      const delCorte = preventaPorCd.get(fecha) ?? new Map<string, number>();
      const sin = [...tl.values()].filter(x => x.hl > 0.5 && enFiltro(x.cd) && !((delCorte.get(llaveCd(x.cd)) ?? 0) > 1e-9));
      return sin.length ? [`${fechas.length > 1 ? `${fechaTexto(fecha)}: ` : ''}${sin.map(x => `${x.cd} (${entero.format(x.hl)} HL)`).join(', ')}`] : [];
    });
    avisos.push(`Touchless («${touchless.archivo}»): la columna nueva de cada tabla es la preventa del día más ${unDiaTl()}, de lunes a sábado; en TAT, KA y T4 se reparte según lo que pesa cada canal en la preventa del CD.`
      + (fuera.length ? ` No se suma porque el CD no tiene preventa en ${fechas.length > 1 ? 'ese corte' : 'este corte'}: ${fuera.join('; ')}.` : ''));
  }
  el('canalNota').hidden = !otros.length && !avisos.length;
  el('canalNota').textContent = [...avisos, ...(otros.length ? [`El canal ${unicos(otros.map(f => f[15])).join(', ')} (${plural(otros.length, 'registro', 'registros')}, ${numero.format(sumar(otros).preventa)} HL) se suma en Preventa total y en los indicadores, pero no tiene columna en las matrices ni tabla propia, igual que en el Excel. Revísalo en el archivo de origen.`] : [])].join(' ');
  el<HTMLButtonElement>('exportCanal').disabled = !n;
  el<HTMLButtonElement>('exportImagen').disabled = !n;
}
function render() {
  if (!datos) return;
  const fecha = aplicados.fechas[0] ?? NaN, historico = vista === 'so' && esHistorico(fecha);
  const f = efectivos(), filas = filtrar(f);
  exportarDatos = filas;
  const texto = f.texto.toLocaleLowerCase('es');
  const snapshot = historico ? datos.snapshot.filter(s => s.fecha === fecha && (!f.cds.length || f.cds.includes(s.cd)) && (!texto || `${s.material} ${s.descripcion}`.toLocaleLowerCase('es').includes(texto))) : [];
  if (vistaAnimada !== vista) {
    if (vistaAnimada !== null) { valoresKpi.clear(); reiniciarAnimaciones(); }
    vistaAnimada = vista;
  }
  const metricas = sumar(filas);
  configurarKpis();
  // En SO · Agotados los indicadores se calculan más abajo, con la misma fuente que la tabla de agotados.
  if (vista !== 'so') {
    kpi('kpiPreventa', metricas.preventa);
    kpi('kpiDisponible', metricas.disponible);
    kpi('kpiAgotados', metricas.agotados);
    kpi('kpiSo', metricas.preventa ? metricas.agotados / metricas.preventa : null, n => porcentaje.format(n), '');
  }
  const varias = vista === 'canal' && aplicados.fechas.length > 1;
  el('kpiNote').hidden = !varias; el('kpiNote').textContent = varias ? `Indicadores acumulados de ${aplicados.fechas.length} fechas de corte.` : '';
  const textos = TEXTOS[vista];
  // El título solo se reemplaza al cambiar de vista; así la palabra resaltada no parpadea al aplicar filtros.
  if (el('viewTitle').textContent !== textos.titulo + textos.resalte) {
    const resalte = document.createElement('em');
    resalte.textContent = textos.resalte;
    el('viewTitle').replaceChildren(textos.titulo, resalte);
  }
  document.title = `${textos.titulo}${textos.resalte} · Bavaria`;
  document.body.dataset.vista = vista;
  el('datosActions').hidden = vista !== 'datos'; el('canalView').hidden = vista !== 'canal'; el('tableView').hidden = vista === 'canal';
  el('toggleSoRows').hidden = vista !== 'so';
  el('exportImagenSo').hidden = vista !== 'so';
  el('formulaNote').textContent = historico ? 'Corte conservado de la hoja SO del Excel. Solo contiene agotados por material y CD (sin canal ni categoría); por eso esos filtros no aplican a esta fecha.' :'Fórmulas del Excel: total disponible = stock + planta + tránsito − entregas pendientes. Preventa HL = pedidos × factor × HL. Agotados = máximo(preventa − inventario, 0). Preventa disponible = preventa − agotados. Se calcula por registro antes de consolidar; no se compensan faltantes entre materiales o canales.';
  if (vista === 'canal') { renderCanal(filas); return; }
  el('tableHelp').textContent = historico ? `Hoja SO · corte ${fechaTexto(fecha)} · valores en HL.` : `Hoja Datos · corte ${fechaTexto(fecha)} · valores en HL. Los filtros se aplican a toda la vista.`;
  if (vista === 'datos') {
    cabeceras = ['Fecha', 'Centro', 'CD', 'Material', 'Descripción', 'Canal', 'Categoría', 'Stock', 'Planta', 'Tránsito', 'Entrega pendiente', 'Pedidos', 'Factor', 'HL/unidad', 'Preventa HL', 'Inventario HL', 'Disponible HL', 'Agotados HL'];
    tabla = filas.map(f => [fechaTexto(Number(f[0])), f[2], f[21], f[3], f[4], f[15], f[29], f[7], f[8], f[9], f[10], f[13], f[16], f[17], f[18], f[19], metricasPreventa(f).disponible, f[20]]);
    totales = []; el('pvTableTitle').textContent = 'Registros guardados · hoja Datos';
  } else {
    const fuente = historico ? snapshot : filas.map(f => ({ material: String(f[3]), descripcion: String(f[4]), cd: String(f[21]), agotados: Number(f[20]) }));
    const impactoCd = new Map<string, number>();
    for (const f of fuente) impactoCd.set(f.cd, (impactoCd.get(f.cd) ?? 0) + f.agotados);
    const cds = [...impactoCd.keys()].filter(cd => impactoCd.get(cd)! > 0)
      .sort((a, b) => impactoCd.get(b)! - impactoCd.get(a)! || ordenTexto(a, b));
    const grupos = new Map<string, { descripcion: string; valores: Map<string, number> }>();
    for (const f of fuente) {
      let grupo = grupos.get(f.material);
      if (!grupo) { grupo = { descripcion: f.descripcion, valores: new Map() }; grupos.set(f.material, grupo); }
      grupo.valores.set(f.cd, (grupo.valores.get(f.cd) ?? 0) + f.agotados);
    }
    cabeceras = ['Material', 'Descripción', ...cds, 'Total agotados HL'];
    tabla = [...grupos].map(([material, g]) => { const v = cds.map(c => g.valores.get(c) ?? 0); return [material, g.descripcion, ...v, v.reduce((a, b) => a + b, 0)]; }).filter(r => Number(r.at(-1)) > 0).sort((a, b) => Number(b.at(-1)) - Number(a.at(-1)));
    totales = ['Total general', '', ...cds.map((_, c) => tabla.reduce((s, r) => s + Number(r[c + 2]), 0)), tabla.reduce((s, r) => s + Number(r.at(-1)), 0)];
    el('pvTableTitle').textContent = `Agotados Regional Norte · ${fechaTexto(fecha)}`;
    el('tableHelp').textContent += ' CD de mayor a menor impacto. Valores redondeados; pasa sobre una cifra para ver los HL exactos.';
    // Indicadores de SO, con la misma fuente y filtros que la tabla (hoja SO o corte calculado desde Datos).
    const porCd = new Map<string, number>();
    for (const f of fuente) porCd.set(f.cd, (porCd.get(f.cd) ?? 0) + f.agotados);
    const totalAgotados = [...porCd.values()].reduce((a, b) => a + b, 0), peor = [...porCd].sort((a, b) => b[1] - a[1])[0];
    totalMaterialesSo = tabla.length;
    kpi('kpiPreventa', totalAgotados);
    kpi('kpiDisponible', tabla.length, n => entero.format(n), tabla.length === 1 ? 'material' : 'materiales');
    kpi('kpiAgotados', [...porCd.values()].filter(v => v > 0.0005).length, n => entero.format(n), `de ${porCd.size} CD`);
    if (peor && peor[1] > 0.0005) kpiTexto('kpiSo', peor[0], `${numero.format(peor[1])} HL · ${porcentaje.format(peor[1] / totalAgotados)}`);
    else kpi('kpiSo', null);
    // El resumen inicial replica el filtro Top 10 del Excel. Totales y CD
    // corresponden a los materiales visibles; los indicadores conservan el corte completo.
    const visibles = mostrarTodosSo ? tabla : tabla.slice(0, 10);
    const columnas = cds.map((cd, i) => ({ cd, i: i + 2, total: visibles.reduce((s, r) => s + Number(r[i + 2]), 0) }))
      .filter(c => c.total > 0).sort((a, b) => b.total - a.total || ordenTexto(a.cd, b.cd));
    tabla = visibles.map(r => [r[0], r[1], ...columnas.map(c => r[c.i]), r.at(-1)!]);
    cabeceras = ['Material', 'Descripción', ...columnas.map(c => c.cd), 'Total agotados HL'];
    totales = ['Total general', '', ...columnas.map(c => c.total), tabla.reduce((s, r) => s + Number(r.at(-1)), 0)];
    const boton = el<HTMLButtonElement>('toggleSoRows');
    boton.textContent = mostrarTodosSo ? 'Ver los 10 principales' : 'Ver todos los datos';
    boton.setAttribute('aria-expanded', String(mostrarTodosSo));
    boton.disabled = totalMaterialesSo <= 10;
    el('tableHelp').textContent += mostrarTodosSo ? ' Mostrando todos los materiales con agotados.' : ' Resumen de los 10 materiales con mayor agotado. Totales de las filas visibles; indicadores superiores del corte completo.';
  }
  dibujarTabla();
}
// Tabla de Datos y SO: un número fijo de registros por página y flechas para ver los demás, sin desplazamiento.
const POR_PAGINA = 15;
const decimales5 = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 5 });
const iconoSo = (tipo: 'material' | 'descripcion' | 'cd' | 'total' | 'capas') => {
  const trazos = {
    material: '<path d="m12 3 9 5-9 5-9-5 9-5Zm-9 5v9l9 5 9-5V8M12 13v9M7.5 5.5l9 5"/>',
    descripcion: '<path d="M14 3H5v18h14V8l-5-5Zm0 0v6h5M8 13h8M8 17h6"/>',
    cd: '<path d="M20 10c0 6-8 12-8 12S4 16 4 10a8 8 0 1 1 16 0Z"/><circle cx="12" cy="10" r="3"/>',
    total: '<path d="M5 15h2v6H5zM11 9h2v12h-2zM17 3h2v18h-2z"/>',
    capas: '<path d="m12 3 10 5-10 5L2 8l10-5Zm-10 9 10 5 10-5M2 16l10 5 10-5"/>',
  };
  return `<svg class="so-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true">${trazos[tipo]}</svg>`;
};
function dibujarMatrizSo() {
  const nivel = (v: number) => v >= 200 ? 'muy-alto' : v >= 100 ? 'alto' : v >= 50 ? 'medio-alto' : v >= 10 ? 'medio' : 'bajo';
  const formato = (v: Celda) => Number(v) === 0 ? '<span class="so-cero">–</span>' : esc(entero.format(Number(v)));
  const fila = (r: Celda[], pie = false) => `<tr>${r.map((v, i) => {
    if (i === 0) return pie ? `<th scope="row" colspan="2" class="so-resumen">${iconoSo('capas')}Total general <span>HL</span></th>` : `<th scope="row" class="so-material"><span>${esc(v)}</span></th>`;
    if (i === 1) return pie ? '' : `<td class="so-descripcion" title="${esc(v)}">${esc(v)}</td>`;
    const total = i === cabeceras.length - 1;
    const calor = !total && Number(v) > 0;
    const contenido = total && !pie ? `<span class="so-total-pill">${formato(v)}</span>` : formato(v);
    return `<td class="${total ? 'so-total' : 'so-valor'}${calor ? ` so-calor so-nivel-${nivel(Number(v))}` : ''}" title="${esc(cabeceras[i])}: ${esc(numero.format(Number(v)))} HL">${contenido}</td>`;
  }).join('')}</tr>`;
  const cds = cabeceras.slice(2, -1);
  el('pvTable').style.setProperty('--so-columnas', String(cds.length));
  el('pvTable').innerHTML = `<caption class="pv-sr">Agotados en HL por material y centro de distribución. ${esc(el('pvTableTitle').textContent)}</caption><colgroup><col class="so-col-material"><col class="so-col-descripcion">${cds.map(() => '<col class="so-col-cd">').join('')}<col class="so-col-total"></colgroup><thead><tr class="so-grupo"><th scope="col" rowspan="2" class="so-material">Material</th><th scope="col" rowspan="2" class="so-descripcion">Descripción del material</th>${cds.length ? `<th scope="colgroup" colspan="${cds.length}" class="so-grupo-cds">Centros de distribución <span>· Agotados HL</span></th>` : ''}<th scope="col" rowspan="2" class="so-total">Total<span class="so-unidad">HL</span></th></tr><tr class="so-centros">${cds.map(c => `<th scope="col" class="so-cd"><span>${esc(c)}</span></th>`).join('')}</tr></thead><tbody>${tabla.length ? tabla.map(r => fila(r)).join('') : `<tr><td colspan="${cabeceras.length}" class="so-vacio">Sin agotados para los filtros seleccionados.</td></tr>`}</tbody>${totales.length ? `<tfoot>${fila(totales, true)}</tfoot>` : ''}`;
  for (const [selector, icono] of [['thead .so-material', 'material'], ['thead .so-descripcion', 'descripcion'], ['.so-grupo-cds', 'cd'], ['thead .so-total', 'total']] as const) {
    el('pvTable').querySelector(selector)?.insertAdjacentHTML('afterbegin', iconoSo(icono));
  }
  el('pvCount').innerHTML = `${iconoSo('capas')}${entero.format(tabla.length)} de ${entero.format(totalMaterialesSo)} materiales con agotados · ${Math.max(0, cabeceras.length - 3)} CD · HL`;
  el('pvPage').textContent = `Corte ${fechaTexto(aplicados.fechas[0])} · Mayor impacto primero · HL`;
  let leyenda = document.getElementById('soLegend');
  if (!leyenda) {
    leyenda = document.createElement('div');
    leyenda.id = 'soLegend';
    leyenda.className = 'so-leyenda';
    el('pvTable').closest('.pv-scroll')?.insertAdjacentElement('afterend', leyenda);
  }
  leyenda.innerHTML = '<strong>Escala de agotamiento (HL)</strong>' + [
    ['bajo', '0 < HL < 10', 'Bajo'], ['medio', '10 ≤ HL < 50', 'Medio'],
    ['medio-alto', '50 ≤ HL < 100', 'Medio alto'], ['alto', '100 ≤ HL < 200', 'Alto'],
    ['muy-alto', '≥ 200', 'Muy alto'], ['cero', '—', 'Sin agotamiento'],
  ].map(([clase, rango, etiqueta]) => `<span><i class="so-nivel-${clase}"></i><b>${rango}</b> ${etiqueta}</span>`).join('');
  actualizarColumnas();
}
let busquedaDatos = '', tamanoDatos = 15, ordenDatos = -1, ascDatos = true;
function dibujarDatos() {
  el('pvPrevious').hidden = el('pvNext').hidden = true;
  let buscador = document.getElementById('pvDataSearch') as HTMLInputElement | null;
  if (!buscador) {
    const etiqueta = document.createElement('label');
    etiqueta.className = 'pv-data-search';
    etiqueta.innerHTML = '<span aria-hidden="true">&#9906;</span><input id="pvDataSearch" type="search" placeholder="Buscar en la tabla?" aria-label="Buscar en la tabla">';
    el('tableView').querySelector('.pv-row-bar')!.prepend(etiqueta);
    buscador = etiqueta.querySelector('input')!;
    buscador.addEventListener('input', () => { busquedaDatos = buscador!.value; pagina = 0; dibujarDatos(); });
  }
  let pie = document.getElementById('pvDataFooter');
  if (!pie) {
    pie = document.createElement('div'); pie.id = 'pvDataFooter'; pie.className = 'pv-data-footer';
    el('tableView').append(pie);
  }
  const texto = (v: Celda, i: number) => typeof v === 'number' ? (cabeceras[i] === 'HL/unidad' ? decimales5 : numero).format(v) : String(v ?? '');
  const consulta = sinTildes(busquedaDatos.trim());
  const registros = tabla.filter(r => !consulta || r.some((v, i) => sinTildes(texto(v, i)).includes(consulta)));
  if (ordenDatos >= 0) registros.sort((a,b) => (typeof a[ordenDatos] === 'number' && typeof b[ordenDatos] === 'number' ? Number(a[ordenDatos])-Number(b[ordenDatos]) : String(a[ordenDatos] ?? '').localeCompare(String(b[ordenDatos] ?? ''), 'es', {numeric:true})) * (ascDatos ? 1 : -1));
  const paginas = Math.max(1, Math.ceil(registros.length / tamanoDatos));
  pagina = Math.max(0, Math.min(pagina, paginas - 1));
  const desde = pagina * tamanoDatos, hasta = Math.min(desde + tamanoDatos, registros.length);
  const celda = (v: Celda, i: number) => {
    const c = cabeceras[i], contenido = esc(texto(v,i));
    if (c === 'Centro') return '<span class="pv-centro-pill">' + contenido + '</span>';
    if (c === 'Categoría') return '<span class="pv-category-pill ' + (sinTildes(String(v)).includes('malta') ? 'pv-malta' : 'pv-cerveza') + '">' + contenido + '</span>';
    if (c === 'Agotados HL' && Number(v) > 0) return '<span class="pv-shortage-pill">' + contenido + '</span>';
    return contenido;
  };
  el('pvTable').innerHTML = '<caption class="pv-sr">Registros guardados de Preventas</caption><thead><tr>' + cabeceras.map((c,i) => '<th scope="col" aria-sort="' + (ordenDatos === i ? ascDatos ? 'ascending' : 'descending' : 'none') + '"><button type="button" data-sort="'+i+'">'+esc(c)+'<span aria-hidden="true">'+(ordenDatos === i ? ascDatos ? '&#8593;' : '&#8595;' : '&#8597;')+'</span></button></th>').join('') + '</tr></thead><tbody>' + (registros.slice(desde,hasta).map(r => '<tr>'+r.map((v,i) => '<td class="'+(i < 7 ? 'txt ' : '')+(cabeceras[i] === 'Material' ? 'pv-material-code ' : '')+(cabeceras[i] === 'Descripción' ? 'pv-desc ' : '')+(cabeceras[i] === 'Stock' ? Number(v) >= 10000 ? 'pv-stock-good' : Number(v) >= 2000 ? 'pv-stock-mid' : 'pv-stock-low' : '')+'" title="'+esc(texto(v,i))+'">'+celda(v,i)+'</td>').join('')+'</tr>').join('') || '<tr><td colspan="'+cabeceras.length+'">No hay registros para esta búsqueda.</td></tr>')+'</tbody>';
  el('pvTable').querySelectorAll<HTMLButtonElement>('[data-sort]').forEach(b => b.addEventListener('click', () => { const i=Number(b.dataset.sort); ascDatos=ordenDatos === i ? !ascDatos : true; ordenDatos=i; pagina=0; dibujarDatos(); }));
  el('pvCount').textContent = registros.length ? 'Mostrando '+(desde+1)+'–'+hasta+' de '+entero.format(registros.length)+' registros' : '0 registros';
  el('pvPage').textContent = 'Página '+(pagina+1)+' de '+paginas;
  const candidatas = [...new Set([0,1,2,3,4,pagina-1,pagina,pagina+1,paginas-1])].filter(n => n>=0 && n<paginas).sort((a,b)=>a-b);
  const boton = (n: number, label: string, disabled = false) => '<button type="button" data-page="'+n+'" '+(disabled ? 'disabled ' : '')+(n === pagina && label === String(n+1) ? 'aria-current="page" ' : '')+'aria-label="'+(label === String(n+1) ? 'Página '+label : esc(label))+'">'+label+'</button>';
  pie.innerHTML = '<label><span class="pv-sr">Registros por página</span><select id="pvDataSize">'+[15,30,50,100].map(n=>'<option '+(tamanoDatos===n ? 'selected ' : '')+'value="'+n+'">'+n+' por página</option>').join('')+'</select></label><nav aria-label="Paginación de registros">'+boton(0,'«',pagina===0)+boton(pagina-1,'‹',pagina===0)+candidatas.map((n,i)=>(i && n>candidatas[i-1]+1 ? '<span>…</span>' : '')+boton(n,String(n+1))).join('')+boton(pagina+1,'›',pagina===paginas-1)+boton(paginas-1,'»',pagina===paginas-1)+'</nav>';
  pie.querySelector('select')!.addEventListener('change', e => { tamanoDatos=Number((e.target as HTMLSelectElement).value); pagina=0; dibujarDatos(); });
  pie.querySelectorAll<HTMLButtonElement>('[data-page]').forEach(b=>b.addEventListener('click',()=>{pagina=Number(b.dataset.page);dibujarDatos();}));
  actualizarColumnas();
}
function dibujarTabla() {
  el('pvPrevious').hidden = el('pvNext').hidden = vista === 'so';
  if (vista === 'so') { dibujarMatrizSo(); return; }
  if (vista === 'datos') { dibujarDatos(); return; }
}

async function cargar() {
  el<HTMLButtonElement>('refreshData').disabled = true;
  estado('Consultando datos…');
  mostrarCarga('Consultando datos de preventa'); document.body.classList.add('pv-cargando');
  try {
    const res = await fetch('/api/preventas/datos');
    if (res.status === 401) { location.replace('/'); return; }
    const body = await res.json(); if (!res.ok) throw new Error(body.error);
    datos = body;
    const diasGuardados = new Set(datos!.filas.map(f => Number(f.valores[0]))).size;
    el('sourceInfo').textContent = `Último archivo: ${datos!.lote.archivo} · ${datos!.filas.length} registros en ${diasGuardados} día(s) · ${datos!.persistido ? 'Guardado en Supabase' : 'Vista inicial del Excel'}`;
    el('saveNotice').hidden = datos!.persistido;
    el('saveNotice').textContent = 'Estás viendo los datos del Excel entregado. Para habilitar el guardado permanente, ejecuta los dos archivos SQL de Preventas en Supabase. Los datos de esta vista todavía no están guardados allí.';
    const filas = filasDatos();
    for (const [id, c] of [['centrosList', 2], ['cdsList', 21], ['materialesList', 3], ['canalesList', 15], ['categoriasList', 29]] as const) {
      el(id).innerHTML = unicos(filas.map(f => f[c])).map(v => `<option value="${esc(v)}"></option>`).join('');
    }
    aplicados = { ...aplicados, fechas: fechasValidas(vista, aplicados.fechas), canal: canalesDisponibles().includes(aplicados.canal) ? aplicados.canal : '', categoria: categoriasDisponibles().includes(aplicados.categoria) ? aplicados.categoria : '' };
    fechasVista[vista] = aplicados.fechas;
    sincronizarFiltros(); render();
    const raros = [...new Set(filas.map(f => String(f[15])))].filter(c => !CANALES.includes(c));
    estado(raros.length ? `Revisar en origen: canal ${raros.join(', ')}. Se conserva el valor del Excel.` : '', raros.length ? 'origen' : '');
  } catch (error) { estado((error as Error).message || 'No se pudo consultar la información.'); }
  finally { el<HTMLButtonElement>('refreshData').disabled = false; ocultarCarga(); document.body.classList.remove('pv-cargando'); }
}
for (const boton of document.querySelectorAll<HTMLButtonElement>('button[data-view]')) boton.addEventListener('click', () => {
  const destino = boton.dataset.view as Vista;
  if (destino === vista) return;
  fechasVista[vista] = aplicados.fechas;
  vista = destino; pagina = 0;
  for (const b of document.querySelectorAll<HTMLElement>('button[data-view]')) { const activa = b === boton; b.classList.toggle('active', activa); if (activa) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); }
  if (!datos) return;
  // Agotados sigue el corte que se está consultando, en lugar de rescatar una
  // fecha anterior de esa pestaña. Si hay varias fechas, toma la más reciente.
  aplicados = { ...aplicados, fechas: fechasValidas(vista, destino === 'so' ? aplicados.fechas : fechasVista[vista]) };
  sincronizarFiltros(); render();
});
// Sin barras de desplazamiento: las listas de fechas y CD y las columnas de la tabla se recorren con flechas,
// igual que en el Índice de frescura. La rueda del mouse y el teclado siguen funcionando.
const movimiento = (): ScrollBehavior => matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth';
for (const contenedor of document.querySelectorAll<HTMLElement>('.pv-lista')) {
  const lista = contenedor.querySelector<HTMLElement>('.pv-scroll-list')!;
  const [arriba, abajo] = contenedor.querySelectorAll<HTMLButtonElement>('.pv-flecha');
  const actualizar = () => {
    const maximo = lista.scrollHeight - lista.clientHeight;
    contenedor.classList.toggle('con-flechas', contenedor.dataset.flechas === 'siempre' || maximo > 1);
    arriba.disabled = lista.scrollTop <= 1; abajo.disabled = lista.scrollTop >= maximo - 1;
  };
  const mover = (sentido: number) => lista.scrollBy({ top: sentido * Math.max(30, lista.clientHeight - 30), behavior: movimiento() });
  arriba.addEventListener('click', () => mover(-1)); abajo.addEventListener('click', () => mover(1));
  lista.addEventListener('scroll', actualizar);
  new ResizeObserver(actualizar).observe(lista);
  new MutationObserver(actualizar).observe(lista, { childList: true, subtree: true, attributes: true, attributeFilter: ['hidden'] });
  actualizar();
}
const scrollTabla = document.querySelector<HTMLElement>('#tableView .pv-scroll')!;
function actualizarColumnas() {
  const maximo = scrollTabla.scrollWidth - scrollTabla.clientWidth;
  el('pvColumnas').hidden = maximo <= 1;
  el<HTMLButtonElement>('colAnterior').disabled = scrollTabla.scrollLeft <= 1;
  el<HTMLButtonElement>('colSiguiente').disabled = scrollTabla.scrollLeft >= maximo - 1;
}
el('colAnterior').addEventListener('click', () => scrollTabla.scrollBy({ left: -300, behavior: movimiento() }));
el('colSiguiente').addEventListener('click', () => scrollTabla.scrollBy({ left: 300, behavior: movimiento() }));
scrollTabla.addEventListener('scroll', actualizarColumnas);
const observadorTabla = new ResizeObserver(actualizarColumnas);
observadorTabla.observe(scrollTabla); observadorTabla.observe(el('pvTable'));
addEventListener('resize', actualizarColumnas);
const formFiltros = el<HTMLFormElement>('pvFilters');
formFiltros.addEventListener('submit', event => { event.preventDefault(); aplicar(); });
formFiltros.addEventListener('change', event => {
  const objetivo = event.target as HTMLInputElement;
  if (objetivo.id === 'pvCdSearch') return;
  if (objetivo.name === 'pvFecha' && vista === 'so') { const borrador = leerBorrador(), fecha = borrador.fechas[0] ?? NaN; dibujarCds(fecha, borrador.cds); estadoHistorico(fecha); }
  if (objetivo.name === 'pvCd') resumenCds();
  marcarPendiente();
});
formFiltros.addEventListener('input', event => {
  const objetivo = event.target as HTMLInputElement;
  if (objetivo.id === 'pvCdSearch') filtrarListaCds(); else if (objetivo.id === 'pvSearch') marcarPendiente();
});
// Enter en el buscador de CD solo filtra la lista; no aplica los filtros.
campo('pvCdSearch').addEventListener('keydown', event => { if (event.key === 'Enter') event.preventDefault(); });
el('clearPvFilters').addEventListener('click', () => {
  if (!datos) return;
  aplicados = { fechas: fechasPorDefecto(vista), cds: [], canal: '', categoria: '', texto: '' };
  fechasVista[vista] = aplicados.fechas; campo('pvCdSearch').value = ''; pagina = 0;
  sincronizarFiltros(); render();
});
el('pvPrevious').addEventListener('click', () => { pagina--; dibujarTabla(); });
el('pvNext').addEventListener('click', () => { pagina++; dibujarTabla(); });
el('refreshData').addEventListener('click', () => { if (!ocupado) void cargar(); });
function exportar() {
  if (!datos) return;
  const libro = XLSX.utils.book_new();
  if (vista === 'canal') {
    // Las mismas 6 tablas por corte, una debajo de otra, con valores exactos y formato numérico.
    const filas: Celda[][] = [], formatos: [number, number, string][] = [];
    const agregar = (fila: Celda[], formato?: (c: number) => string) => {
      if (formato) fila.forEach((v, c) => { if (typeof v === 'number') formatos.push([filas.length, c, formato(c)]); });
      filas.push(fila);
    };
    for (const t of tablasCanal) {
      agregar([`${t.tipo === 'canal' ? `Canal ${t.canal}` : TITULOS[t.tipo]} · corte ${fechaTexto(t.fecha)}`]);
      const tl = columnaTouchless(t), conTl = (i: number) => tl ? [i < 0 ? tl.total : tl.filas[i]] : [];
      const tituloTl = (tipo: keyof typeof TITULO_TL) => tl ? [`${TITULO_TL[tipo]} (1 día, semana ${touchless?.semana})`] : [];
      if (esMatriz(t)) {
        agregar([`CD (${MEDIDAS[t.tipo]})`, ...t.canales, 'Total general', ...tituloTl('matriz')]);
        t.filas.forEach((g, i) => agregar([g.cd, ...g.valores, g.total, ...conTl(i)], () => '#,##0.00'));
        agregar(['Total general', ...t.totales, t.total, ...conTl(-1)], () => '#,##0.00');
      } else {
        agregar(['CD', 'HL Preventa', 'HL Disp Prev', 'Agotados', '% Participación SO', ...tituloTl('resumen')]);
        [...t.filas, t.total].forEach((g, i) => agregar([g.cd, g.preventa, g.disponible, g.agotados, g.so, ...conTl(i < t.filas.length ? i : -1)], c => c === 4 ? '0.0%' : '#,##0.00'));
      }
      agregar([]);
    }
    const hoja = XLSX.utils.aoa_to_sheet(filas.length ? filas : [['No hay registros para los filtros seleccionados.']]);
    for (const [r, c, z] of formatos) { const celda = hoja[XLSX.utils.encode_cell({ r, c })]; if (celda) celda.z = z; }
    hoja['!cols'] = [{ wch: 20 }, { wch: 14 }, { wch: 14 }, { wch: 12 }, { wch: 20 }, { wch: 22 }];
    XLSX.utils.book_append_sheet(libro, hoja, 'Preventa por canal');
  } else XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([cabeceras, ...tabla, ...(totales.length ? [totales] : [])]), 'Reporte');
  if (exportarDatos.length) XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([COLUMNAS_PREVENTAS, ...exportarDatos]), 'Datos');
  const fechas = [...aplicados.fechas].sort((a, b) => a - b).map(fechaIso);
  XLSX.writeFile(libro, `Preventas_${vista}_${fechas.length > 1 ? `${fechas[0]}_a_${fechas[fechas.length - 1]}` : fechas[0] ?? 'sin-fecha'}.xlsx`);
}
// Imagen JPG de las 6 tablas, dibujada con los datos (no es una captura de pantalla): sale completa, con todos
// los CD y en alta resolución, con el estilo de la hoja "Preventa Regional Norte" del Excel.
const FUENTE = 'Calibri, "Segoe UI", Arial, sans-serif';
const TITULOS_EXCEL = { total: 'Preventa Total', disponible: 'Preventa Disponible por Canal', preventa: 'Preventa por Canal' } as const;
const IMG = { margen: 32, ancho: 480, separacionX: 26, separacionY: 30, encabezado: 64, titulo: 30, cabecera: 26, fila: 22, escala: 2 };
const altoTablaImagen = (t: Tabla) => IMG.titulo + IMG.cabecera + (t.filas.length + 1) * IMG.fila;
/** Con Touchless cada tabla lleva una columna más. */
const ANCHO_TL = 132;
const anchoTablaImagen = () => IMG.ancho + (touchlessActual() ? ANCHO_TL : 0);
function escribir(ctx: CanvasRenderingContext2D, texto: string, x: number, y: number, ancho: number, alinear: 'left' | 'right' | 'center', tamano: number, estilo = '400', color = '#1f1f1f') {
  let t = tamano;
  ctx.font = `${estilo} ${t}px ${FUENTE}`;
  while (t > 8 && ctx.measureText(texto).width > ancho) { t -= .5; ctx.font = `${estilo} ${t}px ${FUENTE}`; }
  ctx.fillStyle = color; ctx.textAlign = alinear; ctx.textBaseline = 'middle';
  ctx.fillText(texto, alinear === 'left' ? x : alinear === 'right' ? x + ancho : x + ancho / 2, y);
}
function linea(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number, color: string, grosor = 1, punteada = false) {
  ctx.save(); ctx.strokeStyle = color; ctx.lineWidth = grosor; ctx.setLineDash(punteada ? [1.5, 2] : []);
  ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke(); ctx.restore();
}
function dibujarTablaImagen(ctx: CanvasRenderingContext2D, t: Tabla, x: number, y: number) {
  const { titulo, cabecera, fila } = IMG, relleno = 6, ancho = anchoTablaImagen(), tl = columnaTouchless(t);
  const columnas = esMatriz(t) ? ['CD', ...t.canales, 'Total general'] : ['CD', 'HL Preventa', 'HL Disp Prev', 'Agotados', '% Participación SO'];
  const resto = (IMG.ancho - 128 - 112) / Math.max(1, columnas.length - 2);
  const anchos = columnas.map((_, i) => i === 0 ? 128 : i === columnas.length - 1 ? 112 : resto);
  if (tl) { columnas.push(TITULO_TL[esMatriz(t) ? 'matriz' : 'resumen']); anchos.push(ANCHO_TL); }
  const xs = anchos.map((_, i) => x + anchos.slice(0, i).reduce((a, b) => a + b, 0));
  const alto = altoTablaImagen(t), cuerpo = y + titulo + cabecera;
  let filas: string[][], pie: string[], pintar: (r: number, ry: number) => void = () => {};
  if (esMatriz(t)) {
    const vacio = t.tipo === 'disponible' ? '-' : '';
    filas = t.filas.map(g => [g.cd, ...g.valores.map(v => v === null ? vacio : celdaHl(v)), celdaHl(g.total)]);
    pie = ['Total general', ...t.totales.map(celdaHl), celdaHl(t.total)];
  } else {
    const color = escalaSo(t.filas.map(g => g.so), COLORES_EXCEL), lista = t.filas;
    filas = lista.map(g => [g.cd, celdaHl(g.preventa), celdaHl(g.disponible), celdaHl(g.agotados), celdaSo(g.so)]);
    pie = ['Total general', celdaHl(t.total.preventa), celdaHl(t.total.disponible), celdaHl(t.total.agotados), celdaSo(t.total.so)];
    pintar = (r, ry) => {
      ctx.fillStyle = '#fff59d'; ctx.fillRect(xs[3], ry, anchos[3], fila);
      ctx.fillStyle = `rgb(${color(lista[r].so).join(',')})`; ctx.fillRect(xs[4], ry, anchos[4], fila);
    };
  }
  // La columna del Touchless, en azul claro para que se distinga de lo que ya traía la tabla.
  const ultima = columnas.length - 1;
  if (tl) {
    filas.forEach((valores, r) => valores.push(celdaHl(tl.filas[r])));
    pie.push(celdaHl(tl.total));
    const antes = pintar;
    pintar = (r, ry) => { antes(r, ry); ctx.fillStyle = '#ddebf7'; ctx.fillRect(xs[ultima], ry, anchos[ultima], fila); };
  }
  ctx.fillStyle = '#f2f2f2'; ctx.fillRect(x, y, ancho, titulo);
  escribir(ctx, `${t.tipo === 'canal' ? t.canal : TITULOS_EXCEL[t.tipo]} ${fechaTexto(t.fecha)}`, x + relleno, y + titulo / 2, ancho - relleno * 2, 'center', 16, '700', '#111');
  ctx.fillStyle = '#e8e8e8'; ctx.fillRect(x, y + titulo, ancho, cabecera);
  if (tl) { ctx.fillStyle = '#bdd7ee'; ctx.fillRect(xs[ultima], y + titulo, anchos[ultima], cabecera); }
  columnas.forEach((c, i) => escribir(ctx, c, xs[i] + relleno, y + titulo + cabecera / 2, anchos[i] - relleno * 2, i ? 'right' : 'left', 12.5, '700', '#111'));
  filas.forEach((valores, r) => {
    const ry = cuerpo + r * fila;
    pintar(r, ry);
    valores.forEach((v, i) => escribir(ctx, v, xs[i] + relleno, ry + fila / 2, anchos[i] - relleno * 2, i ? 'right' : 'left', 12.5, (tl && i === ultima) || (esMatriz(t) && i === columnas.length - (tl ? 2 : 1)) ? '700' : '400'));
    linea(ctx, x, ry + fila, x + ancho, ry + fila, '#c9c9c9', 1, true);
  });
  const piey = cuerpo + filas.length * fila;
  ctx.fillStyle = '#fff2cc'; ctx.fillRect(x, piey, ancho, fila);
  if (tl) { ctx.fillStyle = '#bdd7ee'; ctx.fillRect(xs[ultima], piey, anchos[ultima], fila); }
  pie.forEach((v, i) => escribir(ctx, v, xs[i] + relleno, piey + fila / 2, anchos[i] - relleno * 2, i ? 'right' : 'left', 12.5, '700', '#111'));
  for (let i = 1; i < xs.length; i++) linea(ctx, xs[i], y + titulo, xs[i], y + alto, '#d4d4d4', 1, true);
  linea(ctx, x, y + titulo + cabecera, x + ancho, y + titulo + cabecera, '#bf9000', 2);
  linea(ctx, x, piey, x + ancho, piey, '#bf9000', 2);
  linea(ctx, x, y + alto, x + ancho, y + alto, '#bf9000', 2);
  ctx.strokeStyle = '#d0d0d0'; ctx.lineWidth = 1; ctx.strokeRect(x + .5, y + .5, ancho - 1, alto - 1);
}
function exportarImagenSo() {
  if (!datos || !tabla.length) { estado('No hay agotados para exportar con los filtros seleccionados.'); return; }
  const anchos = cabeceras.map((_, i) => i === 0 ? 100 : i === 1 ? 280 : i === cabeceras.length - 1 ? 80 : 48);
  const xs = anchos.map((_, i) => 4 + anchos.slice(0, i).reduce((a, b) => a + b, 0));
  const W = anchos.reduce((a, b) => a + b, 0) + 8, cuerpo = 180, fila = 24;
  const H = cuerpo + (tabla.length + 1) * fila + 6;
  const escala = Math.min(2, 16000 / W, 16000 / H);
  const lienzo = document.createElement('canvas'); lienzo.width = Math.ceil(W * escala); lienzo.height = Math.ceil(H * escala);
  const ctx = lienzo.getContext('2d');
  if (!ctx) { estado('No se pudo generar la imagen en este navegador.'); return; }
  ctx.scale(escala, escala); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
  ctx.fillStyle = '#f2f1ef'; ctx.fillRect(4, 4, W - 8, cuerpo - 4);
  ctx.fillStyle = '#d9d9d9'; ctx.fillRect(4, 4, 380, 24);
  const fecha = fechaTexto(aplicados.fechas[0]);
  escribir(ctx, 'Fecha', 12, 16, 80, 'center', 12);
  escribir(ctx, fecha, 110, 16, 240, 'left', 12);
  escribir(ctx, `AGOTADOS REGIONAL NORTE ${fecha}`, 4, 49, W - 8, 'center', 20, '700', '#111');
  escribir(ctx, 'Agotados', 12, 78, 90, 'center', 12, '700');
  escribir(ctx, 'CD', xs[2], 78, 48, 'center', 12, '700');
  cabeceras.forEach((c, i) => {
    if (i < 2) escribir(ctx, c, xs[i] + 4, 133, anchos[i] - 8, 'center', 13, '700');
    else {
      ctx.save(); ctx.translate(xs[i] + anchos[i] / 2, cuerpo - 12); ctx.rotate(-Math.PI / 2);
      escribir(ctx, i === cabeceras.length - 1 ? 'Total general' : c, 0, 0, 88, 'left', 12, '700'); ctx.restore();
    }
    if (i) linea(ctx, xs[i], 66, xs[i], H - 6, '#b4aaa0', 1, true);
  });
  const pintarFila = (valores: Celda[], y: number, total = false) => {
    if (total) { ctx.fillStyle = '#e4e4e4'; ctx.fillRect(4, y, W - 8, fila); }
    valores.forEach((v, i) => {
      const n = Number(v);
      if (!total && i >= 2 && n >= 200) { ctx.fillStyle = '#ffc7ce'; ctx.fillRect(xs[i], y, anchos[i], fila); }
      const texto = i < 2 ? String(v ?? '') : n === 0 ? '-' : entero.format(n);
      escribir(ctx, texto, xs[i] + 5, y + fila / 2, anchos[i] - 10, i === 1 || total && i === 0 ? 'left' : i === 0 ? 'center' : 'right', 13, total || i === 0 ? '700' : '400', !total && i >= 2 && n >= 200 ? '#9c0006' : '#111');
    });
    linea(ctx, 4, y + fila, W - 4, y + fila, '#d4d4d4');
  };
  linea(ctx, 4, cuerpo, W - 4, cuerpo, '#aaa');
  tabla.forEach((r, i) => pintarFila(r, cuerpo + i * fila));
  pintarFila(totales, cuerpo + tabla.length * fila, true);
  lienzo.toBlob(blob => {
    if (!blob) { estado('No se pudo generar la imagen.'); return; }
    const url = URL.createObjectURL(blob), enlace = document.createElement('a');
    enlace.href = url; enlace.download = `Agotados_Regional_Norte_${fechaIso(aplicados.fechas[0])}.png`;
    document.body.append(enlace); enlace.click(); enlace.remove(); setTimeout(() => URL.revokeObjectURL(url), 4000);
  }, 'image/png');
}
function exportarImagen() {
  if (!datos || !tablasCanal.length) return;
  const porFecha = new Map<number, Tabla[]>();
  for (const t of tablasCanal) porFecha.set(t.fecha, [...(porFecha.get(t.fecha) ?? []), t]);
  // Tres tablas por fila, como en la hoja: arriba el resumen y abajo TAT, KA y T4.
  const filasTablas: Tabla[][] = [];
  for (const grupo of porFecha.values()) for (let i = 0; i < grupo.length; i += 3) filasTablas.push(grupo.slice(i, i + 3));
  const leyendaTl = touchlessActual() ? `Columna azul: preventa + 1 día de Touchless (semana ${touchless?.semana} ÷ ${DIAS_TOUCHLESS})` : '';
  const { margen, separacionX, separacionY, escala } = IMG, ancho = anchoTablaImagen(), encabezado = IMG.encabezado + (leyendaTl ? 22 : 0);
  const columnas = Math.max(...filasTablas.map(f => f.length)), altos = filasTablas.map(f => Math.max(...f.map(altoTablaImagen)));
  const W = margen * 2 + columnas * ancho + (columnas - 1) * separacionX;
  const H = margen + encabezado + altos.reduce((a, b) => a + b, 0) + separacionY * (altos.length - 1) + margen;
  const lienzo = document.createElement('canvas'); lienzo.width = W * escala; lienzo.height = H * escala;
  const ctx = lienzo.getContext('2d');
  if (!ctx) { estado('No se pudo generar la imagen en este navegador.'); return; }
  ctx.scale(escala, escala);
  ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, W, H);
  ctx.fillStyle = '#f2f2f2'; ctx.fillRect(margen, margen, W - margen * 2, 42);
  escribir(ctx, 'PREVENTA REGIONAL NORTE', margen, margen + 21, W - margen * 2, 'center', 23, 'italic 700', '#111');
  if (leyendaTl) escribir(ctx, leyendaTl, margen, margen + 42 + 14, W - margen * 2, 'center', 12.5, '600', '#1f4e79');
  let y = margen + encabezado;
  filasTablas.forEach((grupo, i) => { grupo.forEach((t, j) => dibujarTablaImagen(ctx, t, margen + j * (ancho + separacionX), y)); y += altos[i] + separacionY; });
  const fechas = [...porFecha.keys()].map(fechaIso).join('_');
  lienzo.toBlob(blob => {
    if (!blob) { estado('No se pudo generar la imagen. Intenta de nuevo.'); return; }
    const url = URL.createObjectURL(blob), enlace = document.createElement('a');
    enlace.href = url; enlace.download = `Preventa_Regional_Norte_${fechas}.jpg`;
    document.body.append(enlace); enlace.click(); enlace.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }, 'image/jpeg', 0.95);
}
const accionesSo = document.createElement('div'); accionesSo.className = 'actions so-table-actions';
const toggleSo = document.createElement('button'); toggleSo.id = 'toggleSoRows'; toggleSo.type = 'button'; toggleSo.className = 'pv-btn pv-btn-primary pv-btn-sm'; toggleSo.hidden = true;
toggleSo.setAttribute('aria-controls', 'pvTable');
toggleSo.addEventListener('click', () => { mostrarTodosSo = !mostrarTodosSo; render(); });
el('exportPv').before(accionesSo); accionesSo.append(toggleSo, el('exportPv'));
const imagenSo = document.createElement('button'); imagenSo.type = 'button'; imagenSo.className = 'pv-btn pv-btn-sm';
imagenSo.textContent = 'Descargar imagen'; imagenSo.id = 'exportImagenSo'; imagenSo.hidden = true;
imagenSo.addEventListener('click', exportarImagenSo); accionesSo.append(imagenSo);
el('exportPv').addEventListener('click', exportar);
el('exportCanal').addEventListener('click', exportar);
el('exportImagen').addEventListener('click', exportarImagen);

// Subir el Touchless, elegir la semana o quitarlo.
const entradaTl = el<HTMLInputElement>('pvTouchless'), semanaTl = select('pvTlSemana');
function pintarControlesTouchless() {
  el('pvTlControles').hidden = !touchless;
  el('pvTlSubir').title = touchless ? `Cargado: ${touchless.archivo}. Toca para cambiarlo.` : 'Sube el «Operativa Touchless» para sumarlo a la preventa';
  el('pvTlTexto').textContent = touchless ? 'Cambiar Touchless' : 'Sumar Touchless';
  if (!touchless) return;
  semanaTl.replaceChildren(...touchless.semanas.map(s => {
    const total = Object.values(touchless!.porSemana[s] ?? {}).reduce((a, cats) => a + Object.values(cats).reduce((x, y) => x + y, 0), 0);
    return new Option(`Semana ${s} · ${entero.format(total / DIAS_TOUCHLESS)} HL por día`, s, false, s === touchless!.semana);
  }));
}
entradaTl.addEventListener('change', () => {
  const archivo = entradaTl.files?.[0];
  entradaTl.value = '';
  if (!archivo) return;
  mostrarCarga('Leyendo el Touchless', archivo.name);
  const worker = new Worker('/js/touchless-worker.js', { type: 'module' });
  const terminar = () => { worker.terminate(); ocultarCarga(); };
  worker.onmessage = (event: MessageEvent<{ touchless?: Touchless; error?: string }>) => {
    terminar();
    const t = event.data.touchless;
    if (!t) { estado(`No se pudo leer el Touchless «${archivo.name}»: ${event.data.error ?? 'el archivo no se pudo abrir.'}`, 'error'); return; }
    touchless = { ...t, semana: t.semanas.includes(touchless?.semana ?? '') ? touchless!.semana : t.semanas[0] };
    guardarTouchless();
    estado(`Touchless cargado: se suma ${unDiaTl()} a la preventa.${t.sinCd.length ? ` Sin CD en la preventa (no se suman): ${t.sinCd.join(', ')}.` : ''}`);
    render();
  };
  worker.onerror = () => { terminar(); estado('No se pudo leer el archivo Touchless.', 'error'); };
  worker.postMessage(archivo);
});
semanaTl.addEventListener('change', () => { if (!touchless) return; touchless.semana = semanaTl.value; guardarTouchless(); render(); });
el('pvTlQuitar').addEventListener('click', () => { touchless = null; guardarTouchless(); estado('Se quitó el Touchless: las tablas quedan solo con la preventa.'); render(); });
el('pvTemplate').addEventListener('click', () => {
  const libro = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet([COLUMNAS_PREVENTAS]), 'Datos'); XLSX.writeFile(libro, 'Plantilla_Preventas.xlsx');
});
async function guardar(payload: { archivo: string; filas: FilaPreventa[]; snapshot?: Snapshot[]; modo: string }) {
  if (!datos || ocupado) throw new Error('Espera a que termine la operación actual.');
  ocupado = true; mostrarCarga('Guardando en Supabase', 'No cierres esta página');
  try {
    const res = await fetch('/api/preventas/guardar', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...payload, loteBase: datos.lote.id }) });
    const body = await res.json(); if (!res.ok) throw new Error(body.error);
    return body;
  } finally { ocupado = false; ocultarCarga(); }
}
const alertaImportacion = el<HTMLDialogElement>('importAlertDialog');
el('closeImportAlert').addEventListener('click', () => alertaImportacion.close());
function mostrarAlertaImportacion(mensaje: string, archivo: string, guardado = false) {
  const [resumen, ...registros] = mensaje.split('\n');
  const bloqueada = mensaje.startsWith('Importación bloqueada:');
  el('importAlertTitle').textContent = bloqueada ? 'Faltan referencias para importar' : guardado ? 'No se pudo guardar el corte' : 'Revisa el archivo de importación';
  el('importAlertSummary').textContent = resumen;
  el('importAlertFile').textContent = `Archivo: ${archivo}`;
  const detalles = el('importAlertDetails');
  detalles.replaceChildren();
  for (const texto of registros.filter(r => r.trim())) {
    const registro = document.createElement('p');
    registro.textContent = texto;
    detalles.append(registro);
  }
  detalles.hidden = !detalles.childElementCount;
  el('importAlertHelp').textContent = bloqueada
    ? 'No se guardó ningún dato. Los cortes anteriores se conservan. Completa las referencias indicadas y vuelve a importar el archivo.'
    : guardado ? 'No se confirmó el guardado. Puedes volver a intentarlo; si el aviso indica que los datos cambiaron, recarga la página primero.'
    : 'No se importó este archivo. Revisa el detalle y vuelve a seleccionarlo cuando esté corregido.';
  estado(bloqueada ? 'Importación bloqueada: revisa las referencias indicadas en la alerta.' : resumen);
  if (!alertaImportacion.open) alertaImportacion.showModal();
}
el<HTMLInputElement>('pvFile').addEventListener('change', async event => {
  const control = event.target as HTMLInputElement, file = control.files?.[0]; control.value = '';
  if (!file) return;
  if (ocupado) { estado('Espera a que termine la operación actual.'); return; }
  if (!/\.(xlsx|xlsm|xlsb|xls)$/i.test(file.name) || file.size > 60 * 1024 * 1024) { mostrarAlertaImportacion('Selecciona un Excel (.xlsx, .xlsm, .xls o .xlsb) de hasta 60 MB.', file.name); return; }
  pendiente = null; el('importPreview').hidden = true; ocupado = true;
  el<HTMLInputElement>('acceptExcluded').checked = false;
  el('excludedConsent').hidden = true;
  el('excludedDetails').hidden = true;
  el('baseNotice').hidden = true;
  el('pvAvisoCorte').hidden = el('pvAvisoConsent').hidden = true;
  campo('pvAceptarAviso').checked = false;
  el<HTMLButtonElement>('confirmImport').disabled = false;
  estado('Leyendo y validando el Excel. Puedes seguir consultando los reportes…');
  mostrarCarga('Validando el Excel', file.name);
  const worker = new Worker('/js/preventas-worker.js', { type: 'module' });
  worker.onmessage = event => {
    worker.terminate(); ocupado = false; ocultarCarga();
    if (event.data.error) { mostrarAlertaImportacion(String(event.data.error), file.name); return; }
    pendiente = { archivo: file.name, filas: event.data.filas, snapshot: event.data.snapshot ?? [] };
    if (event.data.base) {
      const excluidas: {fila:number;material:string;descripcion:string;motivo:string}[] = event.data.excluidas;
      el('baseNotice').hidden = false;
      el('baseNotice').textContent = `Archivo base ajustado para ${event.data.fecha}: ${pendiente.filas.length} filas listas y ${excluidas.length} excluidas. Factor y HL se completan con referencias existentes o se calculan a partir del volumen y las unidades de la presentación (${event.data.completadas?.length ?? 0} filas calculadas). Cuando planta viene vacía, se recupera del total disponible si concuerda con el disponible final y los pedidos. Tránsitos adicionales, TMS y FRC quedan en cero porque este archivo no los contiene. No incluye un corte histórico de SO.`;
      el('excludedDetails').hidden = el('excludedConsent').hidden = !excluidas.length;
      el('excludedRows').textContent = excluidas.map(r => `Fila ${r.fila}: ${r.material} · ${r.descripcion} · ${r.motivo}`).join('\n');
    }
    // Archivo viejo con fecha nueva, o día del nombre distinto a la fecha: se avisa y se pide confirmar antes de guardar.
    const avisos = avisosCorte(file.name, pendiente.filas, filasDatos(), datos?.cortes ?? []);
    el('pvAvisoCorte').textContent = avisos.join(' ');
    el('pvAvisoCorte').hidden = el('pvAvisoConsent').hidden = !avisos.length;
    el<HTMLButtonElement>('confirmImport').disabled = !puedeGuardar();
    el('importSummary').textContent = `${file.name}: ${pendiente!.filas.length} registros válidos. Este reporte reemplazará el de las mismas fechas sin sumar el corte anterior. Los demás días se conservan. Se usa la fecha del corte del Excel o la seleccionada para el archivo base.`;
    el('importPreview').hidden = false; estado('Archivo validado. Revisa y pulsa Guardar nuevo corte.');
  };
  worker.onerror = () => { worker.terminate(); ocupado = false; ocultarCarga(); mostrarAlertaImportacion('No se pudo leer el archivo. Verifica el formato y vuelve a intentar.', file.name); };
  worker.postMessage({file, fecha: el<HTMLInputElement>('baseDate').value, referencias: datos?.filas.map(f => f.valores) ?? []});
});
// Se guarda solo con cada confirmación visible marcada (registros excluidos y aviso de fecha o archivo repetido).
function puedeGuardar() {
  return (el('excludedConsent').hidden || campo('acceptExcluded').checked) && (el('pvAvisoConsent').hidden || campo('pvAceptarAviso').checked);
}
for (const id of ['acceptExcluded', 'pvAceptarAviso']) el(id).addEventListener('change', () => { el<HTMLButtonElement>('confirmImport').disabled = !puedeGuardar(); });
el('cancelImport').addEventListener('click', () => { pendiente = null; el('importPreview').hidden = true; estado('Importación cancelada.'); });
el('confirmImport').addEventListener('click', async () => {
  if (!pendiente || ocupado) return;
  if (!puedeGuardar()) return;
  const boton = el<HTMLButtonElement>('confirmImport'); boton.disabled = true;
  try { await guardar({ ...pendiente, modo: 'importar' }); pendiente = null; el('importPreview').hidden = true; await cargar(); estado('Nuevo corte guardado en Supabase.'); }
  catch (error) { mostrarAlertaImportacion((error as Error).message, pendiente?.archivo ?? 'Corte de preventa', true); }
  finally { boton.disabled = false; }
});
const dialog = el<HTMLDialogElement>('recordDialog'), form = el<HTMLFormElement>('recordForm');
dialog.addEventListener('cancel', event => { if (ocupado) event.preventDefault(); });
el('pvNew').addEventListener('click', () => { if (ocupado) return; form.reset(); el('recordStatus').textContent = ''; const field = form.elements.namedItem('fecha') as HTMLInputElement; const fecha = aplicados.fechas[0]; field.value = fecha === undefined ? '' : fechaIso(fecha); dialog.showModal(); });
for (const id of ['closeRecord', 'cancelRecord']) el(id).addEventListener('click', () => { if (!ocupado) dialog.close(); });
form.addEventListener('change', event => {
  const field = event.target as HTMLInputElement;
  const set = (name: string, value: unknown) => { (form.elements.namedItem(name) as HTMLInputElement).value = String(value ?? ''); };
  if (field.name === 'material') { const f = datos?.filas.find(f => String(f.valores[3]) === field.value)?.valores; if (f) { set('descripcion', f[4]); set('factor', f[16]); set('hl', f[17]); set('categoria', f[29]); set('um', f[5]); } }
  if (field.name === 'centro') { const f = datos?.filas.find(f => f.valores[2] === field.value)?.valores; if (f) set('cd', f[21]); }
});
form.addEventListener('submit', async event => {
  event.preventDefault(); if (ocupado) return;
  const fields = new FormData(form), f: FilaPreventa = Array(35).fill(null);
  const map: [number, string][] = [[0, 'fecha'], [2, 'centro'], [3, 'material'], [4, 'descripcion'], [5, 'um'], [7, 'stock'], [8, 'planta'], [9, 'transito'], [10, 'pendiente'], [12, 'numeroPedidos'], [13, 'pedidos'], [15, 'canal'], [16, 'factor'], [17, 'hl'], [21, 'cd'], [29, 'categoria']];
  for (const [c, name] of map) f[c] = String(fields.get(name) ?? '');
  f[1] = 'TODAS';
  const boton = el<HTMLButtonElement>('saveRecord'); boton.disabled = true;
  try {
    const fila = normalizarPreventa(f); await guardar({ archivo: 'Ingreso manual', filas: [fila], modo: 'agregar' }); dialog.close(); await cargar();
    aplicados = { ...aplicados, fechas: fechasValidas(vista, [Number(fila[0])]) }; fechasVista[vista] = aplicados.fechas; pagina = 0;
    sincronizarFiltros(); render(); estado('Registro guardado en Supabase.');
  }
  catch (error) { el('recordStatus').textContent = (error as Error).message; }
  finally { boton.disabled = false; }
});
void cargar();

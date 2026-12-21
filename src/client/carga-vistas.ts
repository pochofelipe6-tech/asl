// Submódulos de Carga de datos con las hojas del Excel «Datos ZEXI», con sus mismos nombres, colores y datos:
// ZEXI (la hoja tal cual, columnas A a AZ, con sus fórmulas), Tránsitos (los bloques de la hoja, de a 2 o 3 tablas por
// vista: ZLTIC, TMS CD y TMS D+1; Venta, No Show y SO…) y TD Unidades (la tabla dinámica: General = suma de Total
// General, y Total HL, por día). Los tres tienen los filtros Fecha, Mes y CD (como los segmentadores del Excel; vacío
// = todos). Las tablas no tienen barras de desplazamiento: se recorren con flechas (hoja-excel.ts). Los cálculos viven
// en src/shared (zexi.ts, transitos.ts e inventario.ts). Base Datos (base-datos.ts): el libro de maestros que busca la
// hoja ZEXI, con todas sus hojas tal cual (un botón por hoja, sin filtros). Lo que sube la jefa suelto (ZLTIC, TMS CD, TMS Plantas y FRC
// Semanal) reemplaza en sus días las filas de su tabla en Tránsitos y se pone en la hoja ZEXI con sus fórmulas.
import { porId } from './dom';
import { MESES, fechaDeDia } from '../shared/t1';
import { CDS_PLANTA, calcularUnidades, filasInventario } from '../shared/inventario';
import type { FilaInventario } from '../shared/inventario';
import { filasTransitos } from '../shared/transitos';
import type { FilaTransito } from '../shared/transitos';
import { tablasTransitos } from '../shared/transitos-tablas';
import { TABLA_TD_UNIDADES } from '../shared/inventario-excel';
import type { TablaTransitos } from '../shared/transitos-tablas';
import { COLUMNAS_ZEXI, textoZexi, valoresZexi } from '../shared/zexi';
import { TABLAS_JEFA, TIPOS_TABLA_JEFA, TIPOS_ZEXI, aplicarComplementos, semanaDeDia } from '../shared/formatos-carga';
import type { ComplementosGuardados, TipoTablaJefa } from '../shared/formatos-carga';
import type { ColorEncabezado, FormatoZexi, ValorZexi } from '../shared/zexi';
import { SIN_CONEXION, cifra, consultarEstados, crear, fecha, fechaLarga, formatoMomento, mesDeDia, nombreMes, pedirBaseDatos, pedirComplementos, pedirDatos, pedirTablas, pedirTransitos, plural, porTexto } from './inventario-comun';
import { crearMulti, ocultarTip, usarTip } from './inventario-ui';
import { hojaExcel } from './hoja-excel';
import type { ColumnaHoja, EstiloCelda } from './hoja-excel';
import { letraColumna } from './hoja-excel';
import { hojasBaseDatos } from '../shared/base-datos';
import type { FilaBaseDatos, TablaBaseDatos } from '../shared/base-datos';
import { formatoExcel } from '../shared/formato-excel';
import { alCambiarViajes, asegurarViajes, cargandoLibro, pintarViajes } from './carga-viajes';
import { alCambiarPendientes, asegurarPendientes, pedirPendientes, pendientesConocidos, pintarPendientes } from './sku-pendientes';

type Vista = 'zexi' | 'transitos' | 'unidades' | 'base' | 'viajes' | 'pendientes';
type Datos = Vista;
interface Filtro { fechas: string[]; meses: string[]; cds: string[] }

usarTip('cdTip');
const vacioFiltro = (): Filtro => ({ fechas: [], meses: [], cds: [] });
const filtros: Record<Datos, Filtro> = { zexi: vacioFiltro(), transitos: vacioFiltro(), unidades: vacioFiltro(), base: vacioFiltro(), viajes: vacioFiltro(), pendientes: vacioFiltro() };
const porDefecto: Record<Datos, boolean> = { zexi: true, transitos: true, unidades: true, base: true, viajes: true, pendientes: true };
let vista: Vista = 'zexi';
let inventario: FilaInventario[] | null = null, transitos: FilaTransito[] | null = null;
const version = { inventario: '', transitos: '' };
/** Bloques de la hoja Tránsitos (además de ZLTIC) y la vista (grupo de 2 o 3 bloques) que se está viendo. */
let tablas: TablaTransitos[] | null = null;
let versionTablas = '';
/** Las tablas que la jefa sube sueltas (ZLTIC, TMS CD, TMS Plantas y FRC Semanal). */
let jefa: ComplementosGuardados = {};
let versionJefa = '';
/** El bloque ZLTIC del Excel, con el nombre que tiene en la app («Tránsito»). */
const ZLTIC: string = TABLAS_JEFA.zltic.archivo;
let grupoElegido = '';
/** Para el filtro de CD de los bloques: CD y descripción a partir de las llaves (Ce. + material). */
const centroACd = new Map<string, string>(), materialADesc = new Map<string, string>();
const resumen = porId('cdResumen');
const plantas = new Set(CDS_PLANTA);

// ---------- Pestañas ----------

const PESTANAS: Record<Vista, [string, string]> = {
  zexi: ['cdTabZexi', 'cdPanelZexi'], transitos: ['cdTabTransitos', 'cdPanelTransitos'], unidades: ['cdTabUnidades', 'cdPanelUnidades'], base: ['cdTabBase', 'cdPanelBase'],
  viajes: ['cdTabViajes', 'cdPanelViajes'], pendientes: ['cdTabPendientes', 'cdPanelPendientes'],
};
const ORDEN: Vista[] = ['zexi', 'transitos', 'unidades', 'base', 'pendientes', 'viajes'];
const filtrosPanel = porId('cdFiltros');
const filtrosAncla = porId('cdFiltrosAncla');
const filtrosUnidades = porId('cdFiltrosUnidades');
function elegir(v: Vista, foco = false) {
  vista = v;
  if (v === 'unidades') filtrosUnidades.append(filtrosPanel);
  else filtrosAncla.after(filtrosPanel);
  // ZEXI, Base Datos y 4. Tránsitos no tienen filtros (en ZEXI y 4. Tránsitos ni el recuadro: solo sale si hay un aviso).
  filtrosPanel.classList.toggle('cd-sin-filtros', v === 'base' || v === 'zexi' || v === 'viajes' || v === 'pendientes');
  filtrosPanel.hidden = v === 'zexi' || v === 'viajes' || v === 'pendientes';
  for (const k of ORDEN) {
    const [tab, panel] = PESTANAS[k];
    porId(tab).setAttribute('aria-selected', String(k === v));
    porId(tab).tabIndex = k === v ? 0 : -1;
    porId(panel).hidden = k !== v;
  }
  if (foco) porId(PESTANAS[v][0]).focus();
  history.replaceState(history.state, '', v === 'zexi' ? location.pathname : `#${v}`);
  ocultarTip();
  void mostrar(v);
}
for (const v of ORDEN) {
  const tab = porId(PESTANAS[v][0]);
  tab.addEventListener('click', () => elegir(v));
  tab.addEventListener('keydown', e => {
    const i = ORDEN.indexOf(v), n = ORDEN.length;
    const otra = e.key === 'ArrowRight' ? ORDEN[(i + 1) % n] : e.key === 'ArrowLeft' ? ORDEN[(i + n - 1) % n] : e.key === 'Home' ? ORDEN[0] : e.key === 'End' ? ORDEN[n - 1] : null;
    if (otra) { e.preventDefault(); elegir(otra, true); }
  });
}

// ---------- Datos ----------

/** Trae (o reutiliza) los datos de la vista. Devuelve false si aún no hay nada guardado. */
async function asegurar(v: Datos): Promise<boolean> {
  const estados = await consultarEstados();
  if (v === 'viajes') return asegurarViajes(estados);
  if (v === 'pendientes') { await asegurarPendientes(estados); return true; }
  if (v === 'base') {
    if (!estados.baseDatos) { base = null; versionBase = ''; return false; }
    if (versionBase !== estados.baseDatos.creado_en || !base) {
      base = hojasBaseDatos(await pedirBaseDatos(estados.baseDatos));
      versionBase = estados.baseDatos.creado_en;
      cargaBase = estados.baseDatos;
    }
    return true;
  }
  const hayJefa = TIPOS_ZEXI.some(t => estados.complementos[t]);
  const firmaJefa = JSON.stringify(TIPOS_ZEXI.map(t => estados.complementos[t]?.creado_en ?? ''));
  if (versionJefa !== firmaJefa) {
    jefa = hayJefa ? await pedirComplementos(estados, TIPOS_ZEXI) : {};
    versionJefa = firmaJefa;
    // La hoja ZEXI se rehace con las tablas nuevas.
    version.inventario = '';
    bloques.clear();
  }
  if (v !== 'transitos' || estados.inventario) {
    if (estados.inventario && (version.inventario !== estados.inventario.creado_en || !inventario)) {
      inventario = aplicarComplementos(filasInventario(await pedirDatos(estados.inventario)), jefa);
      version.inventario = estados.inventario.creado_en;
    }
  }
  if (v === 'zexi') return !!estados.inventario;
  if (v === 'unidades') {
    // TD Unidades sale de la copia de datos de la tabla dinámica, que viene con las tablas de la hoja Tránsitos.
    if (!estados.tablas) { tablas = null; versionTablas = ''; }
    else if (versionTablas !== estados.tablas.creado_en) { tablas = tablasTransitos(await pedirTablas(estados.tablas)); versionTablas = estados.tablas.creado_en; bloques.clear(); }
    return !!estados.inventario || !!filasUnidadesExcel();
  }
  if (!estados.transitos && !estados.tablas && !hayJefa) return false;
  if (estados.transitos && (version.transitos !== estados.transitos.creado_en || !transitos)) {
    transitos = filasTransitos(await pedirTransitos(estados.transitos));
    version.transitos = estados.transitos.creado_en;
  }
  if (!estados.tablas) { tablas = null; versionTablas = ''; }
  else if (versionTablas !== estados.tablas.creado_en) { tablas = tablasTransitos(await pedirTablas(estados.tablas)); versionTablas = estados.tablas.creado_en; }
  bloques.clear();
  for (const x of [...(inventario ?? []), ...(transitos ?? [])]) {
    if (x.centro && x.cd) centroACd.set(x.centro, x.cd);
    if (x.codigo && x.descripcion && !materialADesc.has(x.codigo)) materialADesc.set(x.codigo, x.descripcion);
  }
  return true;
}

/** Después de subir un archivo: lo visible se vuelve a cargar. Con dia (lo recién montado de SAP), se pasa a la pestaña ZEXI. */
export function recargarVistas(dia: number | null = null) {
  version.inventario = version.transitos = versionTablas = versionJefa = versionBase = '';
  if (dia === null || vista === 'zexi') { void mostrar(vista); return; }
  elegir('zexi');
}

/** Botón «Ver» de las tarjetas de «Formatos para cargar»: abre la pestaña (y la tabla) donde se ve ese formato. */
export function verFormato(formato: string) {
  const tabla = (TIPOS_TABLA_JEFA as readonly string[]).includes(formato) ? TABLAS_JEFA[formato as TipoTablaJefa].archivo : null;
  if (formato === 'vttp') { elegir('viajes'); porId(PESTANAS.viajes[0]).scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
  if (tabla) {
    const g = gruposDisponibles().find(x => x.bloques.includes(tabla));
    if (g) grupoElegido = g.nombre;
    porDefecto.transitos = true;
  }
  elegir(tabla ? 'transitos' : 'zexi');
  porId(PESTANAS[vista][0]).scrollIntoView({ behavior: 'smooth', block: 'start' });
}

async function mostrar(v: Datos) {
  document.body.classList.add('t1-cargando');
  resumen.dataset.tipo = '';
  resumen.textContent = 'Cargando…';
  if (v === 'viajes') cargandoLibro('Cargando…');
  try {
    const hay = await asegurar(v);
    if (vista !== v) return;
    const hojaZexi = porId('cdZexiT').closest('article') as HTMLElement;
    if (!hay) {
      resumen.textContent = v === 'viajes'
        ? 'Aún no hay viajes guardados: sube el Tran de SAP con la tarjeta Tránsito (la app guarda cada viaje) y, para los viajes mantenidos a mano, el «4. Tránsitos».'
        : v === 'base'
        ? 'Aún no hay Base Datos guardada: súbela con cualquier botón de «Formatos para cargar» (pestaña ZEXI); la app la reconoce.'
        : v === 'transitos'
        ? 'Aún no hay tránsitos guardados: sube el Excel «Datos ZEXI» (trae la hoja Tránsitos) con «Subir Excel» en la pestaña ZEXI.'
        : 'Aún no hay inventario guardado: súbelo con «Subir Excel» (arriba, en la pestaña ZEXI).';
      if (v === 'zexi') { hojaZexi.hidden = true; filtrosPanel.hidden = false; }
      else porId(PESTANAS[v][1]).hidden = true;
      if (v === 'viajes') filtrosPanel.hidden = false;
      return;
    }
    porId(PESTANAS[v][1]).hidden = false;
    if (v === 'zexi') hojaZexi.hidden = false;
    if (porDefecto[v]) ponerPorDefecto(v);
    pintar();
  } catch (error) {
    resumen.dataset.tipo = 'error';
    resumen.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    filtrosPanel.hidden = false;
    if (v === 'viajes') cargandoLibro('');
  } finally {
    document.body.classList.remove('t1-cargando');
  }
}

type FilaFiltro = { fecha: number; mes: string; cd: string };
/**
 * Como en el Excel: TD Unidades en el último mes (el filtro Mes de la tabla dinámica); ZEXI y Tránsitos con todas sus
 * fechas (las hojas no tienen filtro: cada bloque de Tránsitos llega hasta su propia fecha, p. ej. TMS D+1 al 21/11).
 */
function ponerPorDefecto(v: Datos) {
  const filas = filasFiltro(v);
  if (!filas.length) return;
  const ultimo = filas.reduce((m, x) => Math.max(m, x.fecha), 0);
  filtros[v] = v === 'unidades' ? { fechas: [], meses: [mesDeDia(ultimo)], cds: [] } : vacioFiltro();
}

// ---------- Filtros ----------

const multis = {
  fechas: crearMulti('cdMultiFechas', 'cdFechasEt', 'Todas las fechas', e => cambiarFiltro('fechas', e)),
  meses: crearMulti('cdMultiMeses', 'cdMesesEt', 'Todos los meses', e => cambiarFiltro('meses', e)),
  cds: crearMulti('cdMultiCds', 'cdCdsEt', 'Todos los CD', e => cambiarFiltro('cds', e)),
};
function cambiarFiltro(cual: keyof Filtro, elegidos: string[]) {
  filtros[vista][cual] = elegidos;
  porDefecto[vista] = false;
  pintar();
}
porId('cdLimpiar').addEventListener('click', () => {
  filtros[vista] = vacioFiltro();
  porDefecto[vista] = false;
  pintar();
});

/**
 * TD Unidades como en el Excel: la tabla dinámica no lee la hoja ZEXI de hoy sino su propia copia de datos (la de la
 * última vez que se actualizó en el Excel). Esa copia viene resumida por fecha, mes y CD con las tablas de la hoja
 * Tránsitos; si no está (cargas anteriores), se usa el inventario.
 */
type FilaUnidades = FilaFiltro & { unidades: number; total: number };
let unidadesExcel: { version: string; filas: FilaUnidades[] | null } = { version: '', filas: null };
function filasUnidadesExcel(): FilaUnidades[] | null {
  if (unidadesExcel.version === versionTablas) return unidadesExcel.filas;
  const t = tablas?.find(x => x.nombre === TABLA_TD_UNIDADES);
  const filas = t ? t.filas.map(f => {
    const [fecha, mesTexto, cd, unidades, hl] = f.valores;
    const dia = Number(fecha);
    const m = MESES.indexOf(normal(String(mesTexto ?? '')) as (typeof MESES)[number]);
    return { fecha: dia, mes: m >= 0 ? `${fechaDeDia(dia).getUTCFullYear()}-${String(m + 1).padStart(2, '0')}` : '', cd: String(cd ?? ''), unidades: Number(unidades) || 0, total: Number(hl) || 0 };
  }) : null;
  unidadesExcel = { version: versionTablas, filas };
  return filas;
}

/** Filas para las listas de los filtros: las del inventario o las de los bloques de la vista elegida de Tránsitos. */
function filasFiltro(v: Datos): readonly FilaFiltro[] {
  if (v === 'base' || v === 'viajes' || v === 'pendientes') return [];
  if (v === 'unidades') return filasUnidadesExcel() ?? inventario ?? [];
  if (v !== 'transitos') return inventario ?? [];
  return (grupoActual()?.bloques ?? []).flatMap(b => datosBloque(b)?.filas ?? []);
}

function pintarFiltros(v: Datos) {
  const filas = filasFiltro(v);
  const f = filtros[v];
  const meses = [...new Set(filas.map(x => x.mes).filter(Boolean))].sort().reverse();
  // Como en el Excel, la lista de fechas muestra las de los meses elegidos.
  const enMeses = f.meses.length ? new Set(f.meses) : null;
  const dias = [...new Set(filas.filter(x => x.fecha > 0 && (!enMeses || enMeses.has(x.mes))).map(x => x.fecha))].sort((a, b) => b - a);
  f.fechas = f.fechas.filter(d => dias.includes(Number(d)));
  const cds = [...new Set(filas.map(x => x.cd).filter(Boolean))].sort(porTexto);
  multis.fechas.llenar(dias.map(d => ({ valor: String(d), texto: fecha(d) })), f.fechas, 'Todas');
  multis.meses.llenar(meses.map(m => ({ valor: m, texto: nombreMes(m) })), f.meses, 'Todos');
  multis.cds.llenar(cds.map(c => ({ valor: c, texto: c, detalle: plantas.has(c) ? 'planta' : undefined })), f.cds, 'Todos');
}
/** ¿La fila pasa los filtros? (vacío = todos; una fila sin fecha pasa el de fecha, y sin mes, el de mes). */
function pasaFiltro(f: Filtro) {
  const fechas = new Set(f.fechas.map(Number)), meses = new Set(f.meses), cds = new Set(f.cds);
  return (x: FilaFiltro) => (!fechas.size || x.fecha === 0 || fechas.has(x.fecha)) && (!meses.size || !x.mes || meses.has(x.mes)) && (!cds.size || cds.has(x.cd));
}

function textoResumen(f: Filtro, dias: number, cds: number) {
  const partes: string[] = [];
  if (f.fechas.length === 1) partes.push(fechaLarga(Number(f.fechas[0])));
  else if (f.fechas.length) partes.push(plural(f.fechas.length, 'fecha', 'fechas'));
  if (f.meses.length) partes.push(f.meses.map(nombreMes).join(', '));
  if (!f.fechas.length && !f.meses.length) partes.push('Todo el periodo');
  partes.push(plural(dias, 'día', 'días'), f.cds.length ? plural(f.cds.length, 'CD elegido', 'CD elegidos') : plural(cds, 'CD', 'CD'));
  return partes.join(' · ');
}

// ---------- Pintar ----------

function pintar() {
  if (vista === 'base') { ocultarTip(); pintarBase(); return; }
  if (vista === 'viajes') { ocultarTip(); pintarViajes(resumen); return; }
  if (vista === 'pendientes') { ocultarTip(); pintarPendientes(); return; }
  if (vista === 'transitos') pintarSelectorTablas();
  pintarFiltros(vista);
  ocultarTip();
  if (vista === 'zexi') pintarZexi();
  else if (vista === 'unidades') pintarUnidades();
  else pintarGrupo();
}

// ---------- ZEXI ----------

/** Colores del encabezado de la hoja ZEXI. */
const CABEZA: Record<ColorEncabezado, EstiloCelda> = {
  amarillo: { fondo: '#ffff00', texto: '#222a35' },
  oliva: { fondo: '#806000', texto: '#ffffff' },
  dorado: { fondo: '#ffe699', texto: '#222a35' },
  naranja: { fondo: '#f4b183', texto: '#222a35' },
};
const derecha = (formato: FormatoZexi) => formato !== 'texto';

function pintarZexi() {
  if (!inventario) return;
  const f = filtros.zexi;
  const pasa = pasaFiltro(f);
  const q = porId<HTMLInputElement>('cdZexiBuscar').value.trim().toLowerCase();
  const filas = inventario.filter(x => pasa(x) && (!q || `${x.codigo} ${x.descripcion} ${x.centro} ${x.cd}`.toLowerCase().includes(q)));
  const dias = new Set(filas.map(x => x.fecha)).size, cds = new Set(filas.map(x => x.cd)).size;
  resumen.dataset.tipo = '';
  resumen.textContent = textoResumen(f, dias, cds);
  const sinColumnas = filas.length > 0 && filas.every(x => x.zexi.um === '' && x.zexi.libre === null);
  porId('cdZexiS').textContent = `${plural(filas.length, 'fila', 'filas')} de la Regional Norte · columnas A a AZ como en el Excel (las que allá son fórmulas, aquí se calculan igual)`
    + (sinColumnas ? ' · estos días se subieron antes de guardar Alm., Libre Util, UM, Factor, CC…: vuelve a subir el Excel para verlas' : '');
  type Fila = { x: FilaInventario; v: ValorZexi[] };
  const lista: Fila[] = filas.map(x => ({ x, v: [] }));
  const columnas: ColumnaHoja<Fila>[] = COLUMNAS_ZEXI.map((c, i) => ({
    titulo: c.titulo, ancho: c.ancho, cabeza: CABEZA[c.encabezado],
    alinear: c.centrado ? 'centro' : derecha(c.formato) ? 'derecha' : 'izquierda',
    celda: c.crema ? { fondo: '#ffff99', texto: '#0d0d0d' } : undefined,
    valor: fila => {
      if (!fila.v.length) fila.v = valoresZexi(fila.x);
      const v = fila.v[i];
      return textoZexi(v, typeof v === 'string' ? 'texto' : c.formato);
    },
  }));
  porId('cdZexi').replaceChildren(hojaExcel({ titulo: 'Hoja ZEXI', columnas, filas: lista, clase: 'xl-zexi', fijas: 0, letras: false, vacia: 'Sin filas con estos filtros.' }));
}
let esperaZexi = 0;
porId('cdZexiBuscar').addEventListener('input', () => { clearTimeout(esperaZexi); esperaZexi = window.setTimeout(pintar, 200); });

// ---------- Tránsitos ----------

/** Los bloques de la hoja Tránsitos de a 2 o 3 por vista, en el orden del Excel (en vez de un botón por bloque). */
const GRUPOS: readonly { nombre: string; bloques: readonly string[] }[] = [
  { nombre: ZLTIC, bloques: [ZLTIC] },
  { nombre: 'TMS D+1', bloques: ['TMS D+1'] },
  { nombre: 'Otros datos operativos', bloques: ['FRC Semanal', 'DOI (Min, Máx, TGT)'] },
  // Como en el Excel: las dos tablas de focos una al lado de la otra.
  { nombre: 'Focos', bloques: ['Focos', 'Focos SAI'] },
  // Arriba No Show MTD, SO MTD y Bajas YTD; debajo el detalle de portafolio (ancho, ocupa dos columnas) y su resumen.
  { nombre: 'Cierres y portafolio', bloques: ['No Show MTD', 'SO MTD', 'Bajas YTD', 'Portafolio por gerencia', 'Portafolio por CD'] },
];
function gruposDisponibles(): { nombre: string; bloques: string[] }[] {
  const hay = new Set([...(transitos ? [ZLTIC] : []), ...(tablas ?? []).map(t => t.nombre), ...TIPOS_TABLA_JEFA.filter(t => jefa[t]?.fecha.length).map(t => TABLAS_JEFA[t].archivo)]);
  const grupos = GRUPOS.map(g => ({ nombre: g.nombre, bloques: g.bloques.filter(b => hay.has(b)) })).filter(g => g.bloques.length);
  // Si el Excel trae otros bloques, van al final de a 3.
  const conocidos = new Set([...GRUPOS.flatMap(g => g.bloques), 'Portafolio por CD', 'Venta', 'No Show', 'SO', TABLA_TD_UNIDADES]);
  const otros = [...hay].filter(b => !conocidos.has(b));
  for (let i = 0; i < otros.length; i += 3) { const b = otros.slice(i, i + 3); grupos.push({ nombre: b.join(', '), bloques: b }); }
  return grupos;
}
/** La vista elegida (si ya no existe, la primera). */
function grupoActual() {
  const grupos = gruposDisponibles();
  const g = grupos.find(x => x.nombre === grupoElegido) ?? grupos[0];
  grupoElegido = g?.nombre ?? '';
  return g;
}
function pintarSelectorTablas() {
  const grupos = gruposDisponibles();
  grupoActual();
  const caja = porId('cdTrTablas');
  const enfocado = caja.contains(document.activeElement) ? document.activeElement?.textContent : null;
  caja.replaceChildren(...grupos.map(g => {
    const b = crear('button', 't1-chip', g.nombre);
    b.type = 'button';
    b.title = `Tablas: ${g.bloques.join(', ')}`;
    b.setAttribute('aria-pressed', String(g.nombre === grupoElegido));
    b.addEventListener('click', () => {
      if (grupoElegido === g.nombre) return;
      grupoElegido = g.nombre;
      porId<HTMLInputElement>('cdTrOtraBuscar').value = '';
      // Cada vista vuelve a mostrar todas sus fechas, como el Excel.
      porDefecto.transitos = true;
      ponerPorDefecto('transitos');
      pintar();
    });
    return b;
  }));
  if (enfocado) [...caja.querySelectorAll('button')].find(b => b.textContent === enfocado)?.focus();
}

const normal = (s: string) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
/**
 * CD de cada fila a partir de su llave (Ce. + material, como «AV112511»), o de sus columnas CD y SKU (para el filtro
 * de CD). En FRC Semanal la llave termina en la semana, que se quita.
 */
function decodificador(columnas: readonly string[]) {
  const n = columnas.map(normal);
  const iLlave = n.findIndex(h => (h.startsWith('llave') && h !== 'llave 2') || h === 'so');
  const iSku = n.indexOf('sku'), iCd = n.indexOf('cd'), iSemana = n.indexOf('semana');
  return (v: readonly (string | number | null)[]) => {
    let centro = '', material = '';
    const llave = iLlave >= 0 ? v[iLlave] : null;
    if (typeof llave === 'string' && llave.length >= 5) {
      centro = llave.slice(0, 4); material = llave.slice(4);
      const semana = iSemana >= 0 && v[iSemana] !== null ? String(v[iSemana]) : '';
      if (semana && material.length > semana.length && material.endsWith(semana)) material = material.slice(0, -semana.length);
    } else {
      if (iSku >= 0 && v[iSku] !== null) material = String(v[iSku]);
      if (iCd >= 0 && typeof v[iCd] === 'string') centro = v[iCd] as string;
    }
    return { cd: centroACd.get(centro) ?? '', descripcion: materialADesc.get(material) ?? '' };
  };
}

// Colores de la hoja Tránsitos: títulos de bloque amarillos (No Show MTD, SO MTD y Bajas YTD en dorado); en el
// encabezado, Llave 2 / Fecha / Mes en amarillo, las llaves de cada bloque en café con letra blanca, Hl en crema; DOI
// en amarillo claro, Portafolio en azul claro y Focos sin color. Fechas, Semana y Forecast con fondo crema.
const SIN_TITULO = new Set(['Focos', 'Focos SAI', 'DOI (Min, Máx, TGT)', 'Portafolio por gerencia', 'Portafolio por CD']);
const TITULO_DORADO = new Set(['No Show MTD', 'SO MTD', 'Bajas YTD']);
const HL_OSCURO = new Set([ZLTIC, 'TMS CD', 'TMS Plantas']);
const UN_DECIMAL = new Set(['SO', 'SO MTD', 'Bajas YTD']);
const etiquetaBloque = (nombre: string) => nombre === 'Portafolio por gerencia' ? 'Detalle de portafolio por CD' : nombre === 'Portafolio por CD' ? 'Resumen de portafolio por CD' : nombre;
function estiloEncabezado(bloque: string, titulo: string): EstiloCelda {
  const h = normal(titulo);
  if (bloque.startsWith('Portafolio')) return { fondo: '#deebf7', texto: '#0d0d0d', negrita: true };
  if (bloque.startsWith('DOI')) return { fondo: '#fcfab4', texto: '#0d0d0d', negrita: true };
  if (bloque.startsWith('Focos')) return { negrita: true };
  if (h === 'hl') return { fondo: HL_OSCURO.has(bloque) ? '#eee28a' : '#eee56e', texto: '#0d0d0d', negrita: true };
  if (h === 'semana' || h === 'llave 3') return { fondo: '#eee56e', texto: '#0d0d0d', negrita: true };
  if ((h.startsWith('llave') && h !== 'llave 2') || h === 'so' || h === 'forecast semanal') return { fondo: '#843c0c', texto: '#ffffff', negrita: true };
  return { fondo: '#ffff00', texto: '#0d0d0d', negrita: true };
}
const anchoDe = (h: string) => (h === 'bps' ? 34 : h.startsWith('gerencia') ? 20 : h.startsWith('llave') ? 17 : h.startsWith('fecha') ? 12 : h === 'nombre cd' ? 14 : 11.5);

/** «estilos»: fondo y negrita de cada celda como en el Excel (en los bloques pequeños sin fecha: Focos, DOI…). */
interface FilaBloque extends FilaFiltro { valores: (string | number | null)[]; estilos?: (string | null)[] | null }
interface DatosBloque { nombre: string; columnas: string[]; filas: FilaBloque[] }
/** Filas de cada bloque con su fecha, mes y CD (para los filtros); se rehacen al traer datos nuevos. */
const bloques = new Map<string, DatosBloque>();
/** Los bloques que la jefa sube sueltos y sus columnas como en la hoja Tránsitos. */
const BLOQUE_JEFA: Readonly<Record<string, TipoTablaJefa>> = Object.fromEntries(TIPOS_TABLA_JEFA.map(t => [TABLAS_JEFA[t].archivo, t]));
const COLUMNAS_JEFA: Readonly<Record<TipoTablaJefa, string[]>> = {
  zltic: ['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl'], tms_cd: ['Llave 2', 'Fecha', 'Llave TMS', 'Hl'],
  tms_plantas: ['Llave 2', 'Fecha', 'Llave TMS Plantas', 'Hl'], frc_semanal: ['Semana', 'Llave 3', 'Forecast Semanal'],
};
/** Las filas subidas sueltas de un bloque, con sus días (y semanas), que reemplazan las del 1.1 en esos días. */
function filasJefa(t: TipoTablaJefa | undefined): { filas: FilaBloque[]; dias: Set<number>; semanas: Set<number> } | null {
  const c = t ? jefa[t] : null;
  if (!t || !c?.fecha.length) return null;
  const semanal = TABLAS_JEFA[t].semanal;
  const filas = c.fecha.map((d, i): FilaBloque => {
    const clave = c.clave[i], cd = centroACd.get(clave.slice(0, 4)) ?? '';
    // FRC Semanal no tiene fecha en la hoja (el filtro de fecha no aplica): va con su número de semana.
    return semanal ? { fecha: 0, mes: '', cd, valores: [semanaDeDia(d), clave, c.valor[i]] } : { fecha: d, mes: mesDeDia(d), cd, valores: [`${clave}${d}`, d, clave, c.valor[i]] };
  });
  return { filas, dias: new Set(c.fecha), semanas: new Set(semanal ? c.fecha.map(semanaDeDia) : []) };
}
/** Lo del 1.1 sin los días (o semanas) que se subieron sueltos, más lo subido suelto, por fecha. */
const unir = (base: FilaBloque[], extra: ReturnType<typeof filasJefa>) => (extra ? [...base, ...extra.filas].sort((a, b) => a.fecha - b.fecha) : base);
function datosBloque(nombre: string): DatosBloque | null {
  const guardado = bloques.get(nombre);
  if (guardado) return guardado;
  let d: DatosBloque | null = null;
  const tipoJefa = BLOQUE_JEFA[nombre];
  const extra = filasJefa(tipoJefa);
  if (nombre === ZLTIC) {
    // ZLTIC: Llave 2 (=Llave Tránsitos & Fecha), Fecha, Llave Tránsitos y Hl.
    if (!transitos && !extra) return null;
    const base = (transitos ?? []).filter(x => !extra?.dias.has(x.fecha)).map((x): FilaBloque => ({ fecha: x.fecha, mes: x.mes, cd: x.cd, valores: [`${x.centro}${x.codigo}${x.fecha}`, x.fecha, `${x.centro}${x.codigo}`, x.hl] }));
    // Cada día, de mayor a menor HL (como la jefa ordenaba el ZLTIC en el Excel).
    const hl = (x: FilaBloque) => Number(x.valores[3]) || 0;
    d = { nombre, columnas: COLUMNAS_JEFA.zltic, filas: unir(base, extra).sort((a, b) => a.fecha - b.fecha || hl(b) - hl(a)) };
  } else {
    const t = tablas?.find(x => x.nombre === nombre) ?? (extra && tipoJefa ? { nombre, columnas: COLUMNAS_JEFA[tipoJefa], filas: [] } : null);
    if (!t) return null;
    const decodificar = decodificador(t.columnas);
    const iMes = t.columnas.map(normal).indexOf('mes');
    const iSemana = t.columnas.map(normal).indexOf('semana');
    const queda = (x: { fecha: number; valores: readonly (string | number | null)[] }) => !extra || (iSemana >= 0 && extra.semanas.size ? !extra.semanas.has(Number(x.valores[iSemana])) : !extra.dias.has(x.fecha));
    // Los bloques por mes (No Show MTD, SO MTD) solo traen el nombre del mes: es del año de los datos más recientes.
    let ultimo = 0;
    for (const x of transitos ?? []) if (x.fecha > ultimo) ultimo = x.fecha;
    const referencia = ultimo ? fechaDeDia(ultimo) : new Date();
    const anio = referencia.getUTCFullYear(), mesReferencia = referencia.getUTCMonth();
    d = {
      nombre, columnas: t.columnas,
      filas: unir(t.filas.filter(queda).map((x): FilaBloque => {
        const m = iMes >= 0 ? MESES.indexOf(normal(String(x.valores[iMes] ?? '')) as (typeof MESES)[number]) : -1;
        return { fecha: x.fecha, mes: x.fecha > 0 ? mesDeDia(x.fecha) : m >= 0 ? `${m > mesReferencia ? anio - 1 : anio}-${String(m + 1).padStart(2, '0')}` : '', cd: decodificar(x.valores).cd, valores: x.valores, estilos: x.estilos };
      }), extra),
    };
  }
  bloques.set(nombre, d);
  return d;
}

/** La vista elegida de la hoja Tránsitos: sus 2 o 3 bloques uno al lado del otro, cada uno con sus flechas. */
function pintarGrupo() {
  const g = grupoActual();
  const destino = porId('cdTrOtraTabla');
  if (!g) { destino.replaceChildren(crear('p', 'xl-vacia', 'Aún no hay tablas de la hoja Tránsitos guardadas.')); return; }
  const f = filtros.transitos;
  const pasa = pasaFiltro(f);
  const q = porId<HTMLInputElement>('cdTrOtraBuscar').value.trim().toLowerCase();
  const dias = new Set<number>(), cds = new Set<string>();
  const secciones = g.bloques.map(nombre => {
    const d = datosBloque(nombre);
    if (!d) return null;
    const n = d.columnas.map(normal);
    const formatos: FormatoZexi[] = n.map(h => (h.startsWith('fecha') ? 'fecha' : h === 'hl' ? (UN_DECIMAL.has(nombre) ? 'decimal' : 'entero') : /doi|forecast/.test(h) ? 'entero' : 'general'));
    const texto = (v: string | number | null, i: number) => textoZexi(v, typeof v === 'string' ? 'texto' : formatos[i]);
    const lista = d.filas.filter(x => pasa(x) && (!q || x.valores.map(texto).join(' ').toLowerCase().includes(q)));
    for (const x of lista) { if (x.fecha > 0) dias.add(x.fecha); if (x.cd) cds.add(x.cd); }
    const conFecha = d.filas.some(x => x.fecha > 0);
    let desde = Infinity, hasta = 0;
    for (const x of d.filas) if (x.fecha > 0) { if (x.fecha < desde) desde = x.fecha; if (x.fecha > hasta) hasta = x.fecha; }
    const iHl = n.indexOf('hl');
    const totalHl = iHl >= 0 ? lista.reduce((s, x) => s + (typeof x.valores[iHl] === 'number' ? x.valores[iHl] as number : 0), 0) : null;
    // Cada columna tan ancha como lo que muestra (mirando hasta 3.000 filas) y el título en dos renglones si hace
    // falta, para que las tablas de la vista quepan una al lado de la otra con todas sus columnas (p. ej. Fecha Plan en
    // TMS D+1).
    const muestra = d.filas.length > 3000 ? d.filas.slice(0, 1500).concat(d.filas.slice(-1500)) : d.filas;
    const anchoColumna = (i: number) => {
      // Los títulos y las fechas van en negrita (más anchos): se les deja más espacio por letra.
      const negrita = n[i].startsWith('fecha') || n[i] === 'semana';
      let largo = Math.max(4, ...d.columnas[i].split(/\s+/).map(p => p.length * 1.25));
      for (const x of muestra) largo = Math.max(largo, texto(x.valores[i], i).length * (negrita ? 1.3 : 1.12));
      return Math.min(anchoDe(n[i]) + 8, largo + 1.5);
    };
    const seccion = crear('section', nombre === 'Portafolio por gerencia' ? 'cd-bloque cd-bloque-ancho' : 'cd-bloque');
    const etiqueta = etiquetaBloque(nombre);
    seccion.setAttribute('aria-label', etiqueta);
    const cabeza = crear('div', 'cd-bloque-cabeza');
    cabeza.append(crear('h4', undefined, etiqueta), crear('p', undefined, [
      `${plural(lista.length, 'fila', 'filas')} de ${cifra(d.filas.length)}`,
      totalHl !== null && lista.length ? `Hl ${textoZexi(totalHl, formatos[iHl])}` : '',
      conFecha ? `va del ${fecha(desde)} al ${fecha(hasta)}` : 'sin fecha: el filtro de fecha no aplica',
    ].filter(Boolean).join(' · ')));
    seccion.append(cabeza, hojaExcel<FilaBloque>({
      titulo: `${etiqueta} (hoja Tránsitos)`,
      tituloBloque: SIN_TITULO.has(nombre) ? undefined : { texto: nombre, fondo: TITULO_DORADO.has(nombre) ? '#ffc000' : '#ffff00' },
      columnas: d.columnas.map((titulo, i) => ({
        titulo, ancho: anchoColumna(i), cabeza: estiloEncabezado(nombre, titulo),
        alinear: formatos[i] === 'general' && !d.filas.some(x => typeof x.valores[i] === 'number') ? 'izquierda' : 'derecha',
        celda: (x: FilaBloque): EstiloCelda | undefined => {
          const base = n[i].startsWith('fecha') || n[i] === 'semana' ? { fondo: '#fff2cc', texto: '#0d0d0d', negrita: true } : n[i] === 'forecast semanal' ? { fondo: '#fff2cc', texto: '#0d0d0d' } : undefined;
          // El fondo y la negrita de la celda en el Excel (p. ej. los SKU resaltados en amarillo en Focos SAI).
          const codigo = x.estilos?.[i];
          if (!codigo) return base;
          const fondo = codigo.replace('*', '');
          return { ...base, ...(fondo ? { fondo: `#${fondo}`, texto: '#0d0d0d' } : {}), ...(codigo.endsWith('*') ? { negrita: true } : {}) };
        },
        valor: x => texto(x.valores[i], i),
      })),
      // Las tablas pequeñas (Focos, Focos SAI…) se ven completas, sin páginas.
      filas: lista, porPagina: d.filas.length <= 60 ? Math.max(1, lista.length) : undefined,
      clase: `xl-transitos${nombre.startsWith('Portafolio por') ? ' xl-portafolio-cd' : ''}`, letras: false,
      // Llena todo el ancho de su tarjeta (sin espacios en blanco al lado); si no cabe por poco, se achica entera.
      encoger: () => seccion.clientWidth, estirar: true,
      vacia: conFecha && (f.fechas.length || f.meses.length) ? `Sin filas con estos filtros (este bloque va del ${fecha(desde)} al ${fecha(hasta)}).` : 'Sin filas con estos filtros.',
    }));
    return seccion;
  }).filter((x): x is HTMLElement => x !== null);
  resumen.dataset.tipo = '';
  const conFechas = g.bloques.some(b => datosBloque(b)?.filas.some(x => x.fecha > 0));
  resumen.textContent = conFechas ? textoResumen(f, dias.size, cds.size) : `${g.nombre}: tablas sin fecha (el filtro de fecha no aplica)`;
  porId('cdTrOtraT').textContent = g.nombre;
  porId('cdTrOtraS').textContent = `${plural(g.bloques.length, 'tabla', 'tablas')} de la hoja Tránsitos: ${g.bloques.map(etiquetaBloque).join(', ')}`;
  destino.replaceChildren(...secciones);
}
let esperaOtra = 0;
porId('cdTrOtraBuscar').addEventListener('input', () => { clearTimeout(esperaOtra); esperaOtra = window.setTimeout(pintar, 180); });

// ---------- TD Unidades ----------

/** La tabla dinámica de la hoja «TD Unidades»: Fecha | General | Total HL, con Total general. */
function pintarUnidades() {
  const copia = filasUnidadesExcel();
  const base = copia ?? inventario;
  if (!base) return;
  const f = filtros.unidades;
  // calcularUnidades solo usa fecha, mes, CD, unidades y total: la copia trae esos campos.
  const u = calcularUnidades(base as unknown as readonly FilaInventario[], { fechas: f.fechas.map(Number), meses: f.meses, cds: f.cds });
  resumen.dataset.tipo = '';
  resumen.textContent = textoResumen(f, u.porDia.length, u.porCd.length);
  const ultima = copia?.reduce((m, x) => Math.max(m, x.fecha), 0);
  porId('cdTUnS').textContent = `General = suma de Total General (unidades) · Total HL = PT Piso + Calidad + Bloqueado${ultima ? ` · como la tabla dinámica del Excel: sus datos llegan al ${fecha(ultima)} (la última vez que se actualizó)` : ''}`;
  type Dia = (typeof u.porDia)[number];
  porId('cdTUn').replaceChildren(hojaExcel<Dia>({
    titulo: 'TD Unidades', clase: 'xl-pivote', letras: false,
    columnas: [
      { titulo: 'Fecha', ancho: 12, cabeza: {}, alinear: 'derecha', valor: d => textoZexi(d.fecha, 'fecha') },
      { titulo: 'General', ancho: 14.6, cabeza: {}, alinear: 'derecha', valor: d => textoZexi(d.unidades, 'contable') },
      { titulo: 'Total HL', ancho: 10.9, cabeza: {}, alinear: 'derecha', valor: d => textoZexi(d.hl, 'contable') },
    ],
    filas: u.porDia, porPagina: 40,
    pie: { valores: ['Total general', textoZexi(u.total.unidades, 'contable'), textoZexi(u.total.hl, 'contable')] },
    vacia: 'Sin días con estos filtros.',
  }));
}

// ---------- Base Datos ----------

let base: TablaBaseDatos[] | null = null;
let versionBase = '';
let cargaBase: { archivo: string; creado_en: string; usuario_nombre: string | null } | null = null;
let hojaElegida = 'Fuente';
/** Lo que la hoja ZEXI busca en cada hoja (con BUSCARV), para decirlo arriba de la tabla. */
const USOS_BASE: Readonly<Record<string, string>> = {
  fuente: 'La hoja ZEXI busca aquí cada Material (columna A): Categorías (C), Factor (E), CC (F), Empaque (G) y Canal (Q).',
  cds: 'La hoja ZEXI busca aquí cada Ce. (columna B): Regional (D), CD (E) y Gerencia (F). Solo se guarda la Regional Norte.',
  'produccion skus': 'La hoja ZEXI busca aquí cada Material (columna B): Producción (D); si no está, pone 0.',
  semanas: 'La hoja ZEXI busca aquí cada Fecha (columna A): Semana (B), con la que arma la Llave 3 del FRC Semanal.',
};
const CABEZA_BASE: EstiloCelda = { fondo: '#ddebf7', texto: '#0d0d0d', negrita: true };

function pintarBase() {
  const hojas = base ?? [];
  const h = hojas.find(x => x.nombre === hojaElegida) ?? hojas.find(x => normal(x.nombre) === 'fuente') ?? hojas[0];
  if (!h) return;
  hojaElegida = h.nombre;
  const caja = porId('cdBdHojas');
  const enfocado = caja.contains(document.activeElement) ? (document.activeElement as HTMLElement).dataset.hoja : null;
  caja.replaceChildren(...hojas.map(x => {
    const b = crear('button', 't1-chip', x.nombre);
    b.type = 'button';
    b.dataset.hoja = x.nombre;
    if (x.oculta) { b.append(crear('small', undefined, 'oculta')); b.title = 'Hoja oculta en el Excel'; }
    b.setAttribute('aria-pressed', String(x.nombre === hojaElegida));
    b.addEventListener('click', () => {
      if (hojaElegida === x.nombre) return;
      hojaElegida = x.nombre;
      porId<HTMLInputElement>('cdBdBuscar').value = '';
      pintarBase();
    });
    return b;
  }));
  if (enfocado) [...caja.querySelectorAll<HTMLElement>('button')].find(b => b.dataset.hoja === enfocado)?.focus();

  // La fila 1 son los títulos (como el encabezado de la hoja); las demás, los datos.
  const titulos = h.filas[0]?.fila === 1 ? h.filas[0] : null;
  const datos = titulos ? h.filas.slice(1) : h.filas;
  const texto = (f: FilaBaseDatos, i: number) => { const v = f.valores[i]; return typeof v === 'number' ? formatoExcel(v, f.formatos[i] ?? 'General') : v ?? ''; };
  const q = porId<HTMLInputElement>('cdBdBuscar').value.trim().toLowerCase();
  const lista = q ? datos.filter(f => f.valores.some((_, i) => texto(f, i).toLowerCase().includes(q))) : datos;
  const n = h.columnas;
  const muestra = datos.length > 3000 ? datos.slice(0, 1500).concat(datos.slice(-1500)) : datos;
  const columnas: ColumnaHoja<FilaBaseDatos>[] = Array.from({ length: n }, (_, i) => {
    const titulo = titulos ? texto(titulos, i) : '';
    let largo = Math.max(4, titulo.length * 1.15), numeros = 0, textos = 0;
    for (const f of muestra) {
      const v = f.valores[i];
      if (typeof v === 'number') numeros++; else if (v) textos++;
      largo = Math.max(largo, texto(f, i).length * 1.08);
    }
    return { titulo, ancho: Math.min(42, largo + 1.5), cabeza: CABEZA_BASE, alinear: numeros > textos ? 'derecha' : 'izquierda', valor: f => texto(f, i) };
  });
  porId('cdBdT').textContent = h.nombre;
  const subida = cargaBase ? ` · subida el ${formatoMomento.format(new Date(cargaBase.creado_en))}${cargaBase.usuario_nombre ? ` por ${cargaBase.usuario_nombre}` : ''} (${cargaBase.archivo})` : '';
  porId('cdBdS').textContent = `${USOS_BASE[normal(h.nombre)] ?? 'La hoja ZEXI no busca en esta hoja.'}${subida}`;
  resumen.dataset.tipo = '';
  resumen.textContent = `Base Datos · hoja «${h.nombre}»${h.oculta ? ' (oculta en el Excel)' : ''}: ${plural(lista.length, 'fila', 'filas')}${q ? ` de ${cifra(datos.length)}` : ''} · columnas A a ${letraColumna(n - 1)}`;
  const destino = porId('cdBd');
  destino.replaceChildren(hojaExcel<FilaBaseDatos>({
    titulo: `Hoja ${h.nombre} de Base Datos`, columnas, filas: lista, clase: 'xl-transitos',
    encoger: () => destino.clientWidth, estirar: true,
    vacia: q ? 'Ninguna fila tiene ese texto.' : 'La hoja no tiene filas.',
  }));
}
let esperaBase = 0;
porId('cdBdBuscar').addEventListener('input', () => { clearTimeout(esperaBase); esperaBase = window.setTimeout(pintar, 180); });

alCambiarViajes(() => { if (vista === 'viajes') pintar(); }, () => { if (vista === 'viajes') void mostrar('viajes'); });

// SKU pendientes: la pestaña lleva cuántos hay (se trae al abrir la página y cada vez que cambia la lista).
const cuentaPendientes = porId('cdPenCuenta');
alCambiarPendientes(() => {
  const n = pendientesConocidos()?.pendientes.length ?? 0;
  cuentaPendientes.textContent = String(n);
  cuentaPendientes.hidden = !n;
  porId(PESTANAS.pendientes[0]).title = n ? `${plural(n, 'SKU pendiente', 'SKU pendientes')} por registrar en Base Datos` : '';
  if (vista === 'pendientes' && !document.body.classList.contains('t1-cargando')) pintar();
});
void pedirPendientes().catch(() => undefined);

// Pestaña inicial (la dirección puede traer #zexi, #transitos, #unidades, #base, #pendientes o #viajes).
const inicial = location.hash.slice(1) as Vista;
elegir(ORDEN.includes(inicial) ? inicial : 'zexi');

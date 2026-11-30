// Carga de datos (Service level): aquí se sube el Excel que alimenta el módulo Inventario Regional Norte y los
// submódulos Tránsitos y Unidades (carga-vistas.ts). Sirve el Excel «Datos ZEXI» (hoja ZEXI, Capacidades y Tránsitos) o
// el reporte «Inventario Regional Norte» (su tabla dinámica). Se lee en el navegador (inventario-worker), se revisa en
// una ventana (fechas y ocupación por CD) y se sube por partes, una por mes, para no pasar el límite de tamaño del
// servidor. Cada parte llena sus días; nada de lo guardado se borra.
import { porId } from './dom';
import { diaDeIso, isoDeDia } from '../shared/t1';
import { CDS_PLANTA, calcularInventario, filasInventario, inventarioDeDias } from '../shared/inventario';
import type { ColumnasInventario, FilaInventario } from '../shared/inventario';
import { transitosDeDias } from '../shared/transitos';
import type { ColumnasTransitos } from '../shared/transitos';
import { tablasDeDias } from '../shared/transitos-tablas';
import type { ColumnasTablasTransitos } from '../shared/transitos-tablas';
import type { LecturaExcelInventario } from '../shared/inventario-excel';
import type { MensajeWorkerInventario } from './inventario-worker';
import {
  SIN_CONEXION, consultarEstados, crear, fecha, fechaLarga, formatoMomento, hl, mesDeDia, nombreMes, pct, pedirDatos, pedirTablas, pedirTransitos, plural, porTexto, textoCarga,
} from './inventario-comun';
import { recargarVistas } from './carga-vistas';
import type { CargaInventario } from './inventario-comun';

/** Cada parte que se sube debe quedar por debajo de esto (el servidor en línea acepta ~4,5 MB por envío). */
const MAX_PARTE = 3.5 * 1024 * 1024;

let carga: CargaInventario | null = null;
let cargaTransitos: CargaInventario | null = null;
let cargaTablas: CargaInventario | null = null;
let subiendo = false;

const estadoTexto = porId('cdEstado');
const progreso = porId('cdProgreso');
const progresoTexto = porId('cdProgresoTexto');
const barra = porId('cdBarra');
const botonSubir = porId<HTMLButtonElement>('cdSubir');
const entradaArchivo = porId<HTMLInputElement>('cdArchivo');

function avance(texto: string, tipo: '' | 'ok' | 'error' = '', fraccion?: number) {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progreso.classList.toggle('cd-medida', fraccion !== undefined);
  if (fraccion !== undefined) barra.style.setProperty('--cd-avance', `${Math.round(fraccion * 100)}%`);
  progresoTexto.textContent = texto;
}

// ---------- Lo guardado ----------

interface FilaHistorial { tipo: 'inventario' | 'transitos' | 'transitos_tablas'; archivo: string; filas: number; desde: string | null; hasta: string | null; usuario_nombre: string | null; creado_en: string }
async function pintarHistorial() {
  const caja = porId('cdHistorial');
  try {
    const respuesta = await fetch('/api/inventario/historial');
    if (respuesta.status === 401) { location.replace('/'); return; }
    const cuerpo = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok) throw new Error(cuerpo.error || 'No se pudo consultar el historial.');
    const cargas = (cuerpo.cargas ?? []) as FilaHistorial[];
    if (!cargas.length) { caja.replaceChildren(crear('p', 'cd-vacio', 'Aún no se ha subido ningún archivo.')); return; }
    const tabla = crear('table', 't1-tabla cd-tabla');
    tabla.createCaption().textContent = 'Archivos subidos, del más reciente al más antiguo';
    tabla.caption!.className = 'cc-oculto';
    const th = (t: string, clase?: string) => { const e = crear('th', clase, t); e.scope = 'col'; return e; };
    tabla.createTHead().insertRow().append(th('Archivo'), th('Datos'), th('Días'), th('Registros', 'num'), th('Subido por'), th('Cuándo'));
    const cuerpoTabla = tabla.createTBody();
    for (const c of cargas) {
      const tr = cuerpoTabla.insertRow();
      // Las tablas sin fecha se guardan en el día 0 (30/12/1899 para la base).
      const sinFecha = (iso: string | null) => !iso || iso < '1900-01-01';
      const dias = sinFecha(c.desde) && sinFecha(c.hasta) ? 'Sin fecha' : c.desde && c.hasta ? (c.desde === c.hasta ? fecha(diaDeIso(c.desde)) : `${fecha(diaDeIso(c.desde))} a ${fecha(diaDeIso(c.hasta))}`) : '—';
      tr.append(crear('td', 'cd-archivo', c.archivo), crear('td', undefined, c.tipo === 'transitos' ? 'Tránsitos' : c.tipo === 'transitos_tablas' ? 'Tablas de Tránsitos' : 'Inventario'), crear('td', undefined, dias), crear('td', 'num', plural(c.filas, 'registro', 'registros')),
        crear('td', undefined, c.usuario_nombre || 'sin nombre'), crear('td', undefined, formatoMomento.format(new Date(c.creado_en))));
    }
    const envoltura = crear('div', 't1-tabla-caja');
    envoltura.append(tabla);
    caja.replaceChildren(envoltura);
  } catch (error) {
    caja.replaceChildren(crear('p', 'cd-vacio', error instanceof TypeError ? SIN_CONEXION : (error as Error).message));
  }
}

async function refrescar() {
  try {
    ({ inventario: carga, transitos: cargaTransitos, tablas: cargaTablas } = await consultarEstados());
    estadoTexto.replaceChildren(crear('span', 'cd-estado-linea', `Inventario · ${textoCarga(carga)}`),
      crear('span', 'cd-estado-linea', cargaTransitos
        ? `Tránsitos · ${plural(cargaTransitos.filas, 'registro', 'registros')} del ${fecha(diaDeIso(cargaTransitos.desde))} al ${fecha(diaDeIso(cargaTransitos.hasta))}`
        : 'Tránsitos · aún no hay datos (vienen en el Excel «Datos ZEXI», hoja Tránsitos).'),
      crear('span', 'cd-estado-linea', cargaTablas
        ? `Tablas de la hoja Tránsitos (TMS CD, TMS D+1, FRC Semanal, DOI…) · ${plural(cargaTablas.filas, 'fila', 'filas')}`
        : 'Tablas de la hoja Tránsitos · aún no hay datos.'));
    estadoTexto.dataset.tipo = '';
  } catch (error) {
    estadoTexto.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    estadoTexto.dataset.tipo = 'error';
  }
  await pintarHistorial();
}

/** Días que ya tienen datos (para "solo días nuevos"), del inventario y de los tránsitos. */
async function diasGuardados(): Promise<{ inventario: Set<number>; transitos: Set<number>; tablas: Set<number> }> {
  const [inv, tr, tb] = await Promise.all([carga ? pedirDatos(carga) : null, cargaTransitos ? pedirTransitos(cargaTransitos) : null, cargaTablas ? pedirTablas(cargaTablas) : null]);
  return { inventario: new Set(inv?.fecha ?? []), transitos: new Set(tr?.fecha ?? []), tablas: new Set(tb?.fecha ?? []) };
}

// ---------- Lectura del Excel ----------

function leerEnSegundoPlano(file: File, alAvance: (fraccion: number) => void): Promise<LecturaExcelInventario> {
  return new Promise((resolver, rechazar) => {
    const trabajador = new Worker('/js/inventario-worker.js', { type: 'module' });
    trabajador.onmessage = (e: MessageEvent<MensajeWorkerInventario>) => {
      if (e.data.avance !== undefined) { alAvance(e.data.avance); return; }
      trabajador.terminate();
      if (e.data.lectura) resolver(e.data.lectura); else rechazar(new Error(e.data.error || 'No se pudo leer el archivo.'));
    };
    trabajador.onerror = () => { trabajador.terminate(); rechazar(new Error('No se pudo leer el archivo. Verifica que sea el Excel «Inventario Regional Norte» y vuelve a intentar.')); };
    trabajador.postMessage({ file });
  });
}

// ---------- Ventana "Revisa antes de guardar" ----------

const dialogo = porId<HTMLDialogElement>('cdRevisar');
const cuerpoDialogo = porId('cdRevisarCuerpo');
const botonGuardar = porId<HTMLButtonElement>('cdRevisarGuardar');
const textoGuardar = porId('cdRevisarGuardarTexto');
/** Días que se guardan de cada tipo. */
interface Eleccion { inventario: number[]; transitos: number[]; tablas: number[] }
let terminar: ((dias: Eleccion | null) => void) | null = null;
let elegirDias: (() => Eleccion) | null = null;
function cerrarRevision(dias: Eleccion | null) {
  const fin = terminar;
  terminar = null;
  elegirDias = null;
  if (dialogo.open) dialogo.close();
  fin?.(dias);
}
porId('cdRevisarX').addEventListener('click', () => cerrarRevision(null));
porId('cdRevisarCancelar').addEventListener('click', () => cerrarRevision(null));
dialogo.addEventListener('close', () => cerrarRevision(null));
botonGuardar.addEventListener('click', () => { const d = elegirDias?.(); if (d && (d.inventario.length || d.transitos.length || d.tablas.length)) cerrarRevision(d); });

/** Ocupación por CD de un día (como la hoja "Ocupación" del Excel), para comparar antes de guardar. */
function tablaOcupacion(filas: readonly FilaInventario[], dia: number, cds: readonly string[]): HTMLElement {
  const r = calcularInventario(filas, { dia, cds });
  const plantas = new Set(CDS_PLANTA);
  const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-tabla');
  tabla.createCaption().textContent = `Ocupación por CD del ${fecha(dia)}`;
  tabla.caption!.className = 'cc-oculto';
  const th = (t: string, clase?: string) => { const e = crear('th', clase, t); e.scope = 'col'; return e; };
  tabla.createTHead().insertRow().append(th('CD'), th('Total HL', 'num'), th('PT Piso', 'num'), th('Calidad', 'num'), th('Bloqueado', 'num'), th('Tránsitos', 'num'), th('FRC', 'num'), th('Capacidad', 'num'), th('% Ocupación', 'num'));
  const fila = (cuerpo: HTMLTableSectionElement, o: (typeof r.ocupacion.porCd)[number], nombre: string) => {
    const tr = cuerpo.insertRow();
    const cd = crear('th', undefined, nombre);
    cd.scope = 'row';
    if (plantas.has(o.cd)) cd.append(crear('small', undefined, 'planta: no suma a la regional'));
    const ocupacion = crear('td', `num${o.ocupacion !== null && o.ocupacion > 1 ? ' cd-sobre' : ''}`, pct(o.ocupacion));
    tr.append(cd, ...[o.total, o.piso, o.calidad, o.bloqueado, o.transitos, o.frc, o.capacidad].map(v => crear('td', 'num', hl(v))), ocupacion);
  };
  const cuerpo = tabla.createTBody();
  for (const o of r.ocupacion.porCd) fila(cuerpo, o, o.cd);
  // La regional, como en el Excel: sin las plantas.
  const sinPlantas = calcularInventario(filas, { dia, cds: cds.filter(c => !plantas.has(c)) }).ocupacion.regional;
  fila(tabla.createTFoot(), sinPlantas, 'Regional Norte');
  const caja = crear('div', 't1-tabla-caja wip-rev-caja');
  caja.append(tabla);
  return caja;
}

function revisar(nombre: string, lectura: LecturaExcelInventario, guardadosTodos: { inventario: ReadonlySet<number>; transitos: ReadonlySet<number>; tablas: ReadonlySet<number> }): Promise<Eleccion | null> {
  const filas = filasInventario(lectura.columnas);
  const guardados = guardadosTodos.inventario;
  const todos = [...new Set(lectura.columnas.fecha)].sort((a, b) => b - a);
  const tr = lectura.transitos;
  const tb = lectura.tablas;
  const todosTb = tb ? [...new Set(tb.columnas.fecha)].sort((a, b) => b - a) : [];
  const todosTr = tr ? [...new Set(tr.columnas.fecha)].sort((a, b) => b - a) : [];
  const cdsArchivo = [...new Set(lectura.columnas.cds)].sort(porTexto);
  const min = Math.min(todos.at(-1)!, todosTr.at(-1) ?? Infinity), max = Math.max(todos[0], todosTr[0] ?? -Infinity);
  const v = { desde: min, hasta: max, soloNuevos: guardados.size > 0 || guardadosTodos.transitos.size > 0 || guardadosTodos.tablas.size > 0, ver: todos[0] };
  const elegidos = () => todos.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardados.has(d)));
  const elegidosTr = () => todosTr.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardadosTodos.transitos.has(d)));
  const registrosDe = (dias: readonly number[]) => { const s = new Set(dias); return lectura.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0); };
  // Las tablas sin fecha (día 0) se guardan siempre: cada archivo trae la versión más reciente.
  const elegidosTb = () => todosTb.filter(d => d === 0 || (d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardadosTodos.tablas.has(d))));
  const registrosTbDe = (dias: readonly number[]) => { const s = new Set(dias); return tb ? tb.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0) : 0; };
  const registrosTrDe = (dias: readonly number[]) => { const s = new Set(dias); return tr ? tr.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0) : 0; };
  const fuente = lectura.origen === 'zexi' ? 'hoja ZEXI' : `tabla dinámica${lectura.actualizado ? ` actualizada el ${formatoMomento.format(new Date(Date.UTC(1899, 11, 30) + (lectura.actualizado + 5 / 24) * 86_400_000))}` : ''}`;

  porId('cdRevisarDetalle').textContent = `${nombre} · ${fuente} · solo se guarda la Regional Norte y nada se guarda hasta que confirmes.`;

  function pintar() {
    const dias = elegidos(), diasTr = elegidosTr(), diasTb = elegidosTb();
    if (dias.length && !dias.includes(v.ver)) v.ver = dias[0];
    cuerpoDialogo.replaceChildren();
    const zona = crear('div', 'wip-rev-fecha');
    const campoFecha = (id: string, valor: number, etiqueta: string, alCambiar: (dia: number) => void) => {
      const e = crear('input');
      e.type = 'date'; e.id = id; e.min = isoDeDia(min); e.max = isoDeDia(max); e.value = isoDeDia(valor);
      e.setAttribute('aria-label', etiqueta);
      // Se aplica al salir del campo o con Enter (Chrome avisa «change» con cada tecla en un campo de fecha).
      let aplicado = e.value;
      const aplicar = () => {
        if (e.value === aplicado) return;
        aplicado = e.value;
        const d = e.value ? diaDeIso(e.value) : NaN;
        alCambiar(Number.isFinite(d) ? Math.min(max, Math.max(min, d)) : (id === 'cdRevDesde' ? min : max));
        pintar();
        porId(id).focus();
      };
      e.addEventListener('blur', aplicar);
      e.addEventListener('keydown', ev => { if (ev.key === 'Enter') { ev.preventDefault(); aplicar(); } });
      return e;
    };
    const rango = crear('div', 't1-campo');
    rango.setAttribute('role', 'group');
    rango.setAttribute('aria-label', 'Fechas que se guardan');
    const campos = crear('span', 'wip-rev-rango-campos');
    campos.append(campoFecha('cdRevDesde', v.desde, 'Guardar desde', d => { v.desde = d; if (v.hasta < d) v.hasta = d; }), crear('span', 't1-rango-a', 'a'),
      campoFecha('cdRevHasta', v.hasta, 'Guardar hasta', d => { v.hasta = d; if (v.desde > d) v.desde = d; }));
    rango.append(crear('span', 't1-etiqueta', 'Fechas que se guardan'), campos);
    const marca = crear('label', 'wip-rev-check');
    const casilla = crear('input');
    casilla.type = 'checkbox'; casilla.id = 'cdRevNuevos'; casilla.checked = v.soloNuevos;
    casilla.addEventListener('change', () => { v.soloNuevos = casilla.checked; pintar(); porId('cdRevNuevos').focus(); });
    marca.append(casilla, 'Solo días que aún no tienen datos (no reemplazar lo guardado)');

    const delArchivo = crear('p', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo: '), `inventario del ${fecha(todos.at(-1)!)} al ${fecha(todos[0])} · ${plural(todos.length, 'día', 'días')} · ${plural(lectura.filas, 'registro', 'registros')} de la Regional Norte en ${plural(cdsArchivo.length, 'CD', 'CD')}`
      + (tr ? `; tránsitos del ${fecha(todosTr.at(-1)!)} al ${fecha(todosTr[0])} · ${plural(todosTr.length, 'día', 'días')} · ${plural(tr.filas, 'registro', 'registros')}` : '')
      + (tb ? `; ${plural(tb.tablas.length, 'tabla', 'tablas')} más de la hoja Tránsitos (${tb.tablas.map(t => t.nombre).join(', ')}).` : '.'));
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    const parte = (que: string, lista: readonly number[], ya: ReadonlySet<number>, registros: number) => {
      const nuevos = lista.filter(d => !ya.has(d)).length, reemplazan = lista.length - nuevos;
      return `${que}: ${plural(lista.length, 'día', 'días')} (${plural(registros, 'registro', 'registros')}${lista.length ? `; ${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')}` : ''})`;
    };
    if (dias.length || diasTr.length || diasTb.length) {
      seleccion.append(crear('b', undefined, 'Se guarda: '), [parte('inventario', dias, guardados, registrosDe(dias)), tr ? parte('tránsitos', diasTr, guardadosTodos.transitos, registrosTrDe(diasTr)) : '', tb ? `tablas de la hoja Tránsitos: ${plural(registrosTbDe(diasTb), 'fila', 'filas')}` : ''].filter(Boolean).join(' · ') + '. Los demás días no se tocan.');
    } else {
      seleccion.dataset.tipo = 'aviso';
      seleccion.textContent = v.soloNuevos ? 'Con esta selección no se guarda nada: todos esos días ya tienen datos. Desmarca «Solo días que aún no tienen datos» para actualizarlos.' : 'Con esta selección no se guarda ningún día.';
    }
    zona.append(rango, marca, delArchivo, seleccion);
    cuerpoDialogo.append(zona);

    if (dias.length) {
      const campo = crear('label', 't1-campo');
      const elegir = crear('select');
      elegir.id = 'cdRevVer';
      for (const d of dias) { const o = crear('option', undefined, `${fechaLarga(d)}${guardados.has(d) ? ' · reemplaza' : ' · nuevo'}`); o.value = String(d); elegir.append(o); }
      elegir.value = String(v.ver);
      elegir.addEventListener('change', () => { v.ver = Number(elegir.value); pintar(); porId('cdRevVer').focus(); });
      campo.append(crear('span', 't1-etiqueta', 'Ver la ocupación de un día'), elegir);
      const fila = crear('div', 'wip-rev-fecha');
      fila.append(campo, crear('p', 'wip-rev-nota', 'Compárala con la hoja «Ocupación» del Excel: deben dar igual.'));
      cuerpoDialogo.append(fila, tablaOcupacion(filas, v.ver, cdsArchivo));
    }

    const notas = crear('div', 'wip-rev-notas');
    const nota = (texto: string) => notas.append(crear('p', 'wip-rev-nota', texto));
    const deCampo = lectura.capacidades.filter(c => c.origen === 'campo').map(c => c.cd);
    if (lectura.origen === 'zexi') nota(`Capacidad de cada CD: hoja «Capacidades» del Excel${deCampo.length ? ` (${deCampo.join(', ')}: del campo «Capacidad» del ZEXI)` : ''}.`);
    else if (deCampo.length) nota(`Capacidad tomada del campo «Capacidad» del ZEXI (no está en la hoja «Ocupación»): ${deCampo.join(', ')}.`);
    if (lectura.origen === 'zexi' && !tr) nota('El Excel no trae la hoja «Tránsitos» (bloque ZLTIC): no se guardan tránsitos.');
    if (tr?.otrasRegionales) nota(`Tránsitos: no se guardan ${plural(tr.otrasRegionales, 'registro de centros de otras regionales', 'registros de centros de otras regionales')} (${tr.sinCentro.join(', ')}).`);
    if (lectura.vacios || lectura.otrasRegionales) nota(`No se guardan ${[lectura.vacios ? plural(lectura.vacios, 'fila vacía', 'filas vacías') : '', lectura.otrasRegionales ? plural(lectura.otrasRegionales, 'registro de otras regionales', 'registros de otras regionales') : ''].filter(Boolean).join(' ni ')} de la ${lectura.origen === 'zexi' ? 'hoja ZEXI' : 'tabla dinámica'}.`);
    cuerpoDialogo.append(notas);

    botonGuardar.disabled = !dias.length && !diasTr.length && !diasTb.length;
    textoGuardar.textContent = !dias.length && !diasTr.length && !diasTb.length ? 'No hay días para guardar'
      : tr ? `Guardar ${[dias.length ? plural(dias.length, 'día de inventario', 'días de inventario') : '', diasTr.length ? plural(diasTr.length, 'día de tránsitos', 'días de tránsitos') : ''].filter(Boolean).join(' y ')}`
        : dias.length === 1 ? `Guardar el ${fecha(dias[0])}` : `Guardar ${plural(dias.length, 'día', 'días')}`;
  }

  elegirDias = () => ({ inventario: elegidos(), transitos: elegidosTr(), tablas: elegidosTb() });
  pintar();
  return new Promise(resolver => {
    terminar = resolver;
    dialogo.showModal();
    botonGuardar.focus();
  });
}

// ---------- Subir ----------

async function comprimir(texto: string): Promise<ArrayBuffer> {
  return new Response(new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer();
}

interface Parte { tipo: 'inventario' | 'transitos' | 'transitos_tablas'; nombre: string; gzip: ArrayBuffer; dias: number[] }
/** Una parte por mes; si un mes pesa demasiado, se parte en dos (y así hasta que quepa). */
async function armarPartes(tipo: Parte['tipo'], dias: readonly number[], deDias: (dias: Set<number>) => ColumnasInventario | ColumnasTransitos | ColumnasTablasTransitos): Promise<Parte[]> {
  const porMes = new Map<string, number[]>();
  for (const d of [...dias].sort((a, b) => a - b)) { const m = d ? mesDeDia(d) : 'sin fecha'; porMes.set(m, [...(porMes.get(m) ?? []), d]); }
  const partes: Parte[] = [];
  const armar = async (nombre: string, lista: number[]): Promise<void> => {
    const gzip = await comprimir(JSON.stringify(deDias(new Set(lista))));
    if (gzip.byteLength <= MAX_PARTE || lista.length === 1) { partes.push({ tipo, nombre, gzip, dias: lista }); return; }
    const mitad = Math.ceil(lista.length / 2);
    await armar(`${nombre} (1)`, lista.slice(0, mitad));
    await armar(`${nombre} (2)`, lista.slice(mitad));
  };
  for (const [mes, lista] of porMes) await armar(`${tipo === 'transitos' ? 'Tránsitos ' : tipo === 'transitos_tablas' ? 'Tablas de Tránsitos ' : ''}${mes === 'sin fecha' ? 'sin fecha' : nombreMes(mes)}`, lista);
  return partes;
}

async function subir(archivo: File | undefined) {
  if (subiendo || !archivo) return;
  subiendo = true;
  botonSubir.disabled = true;
  let problema = '', listo = '', cancelado = false;
  const guardadas: string[] = [];
  try {
    avance(`Leyendo ${archivo.name}… 0 %`, '', 0);
    const [lectura, guardados] = await Promise.all([
      leerEnSegundoPlano(archivo, f => avance(`Leyendo ${archivo.name}… ${Math.round(f * 100)} %`, '', f)),
      diasGuardados(),
    ]);
    avance(`Revisa lo que se va a guardar de ${archivo.name}…`);
    const dias = await revisar(archivo.name, lectura, guardados);
    if (!dias) cancelado = true;
    else {
      avance('Preparando los datos…');
      const partes = [
        ...await armarPartes('inventario', dias.inventario, s => inventarioDeDias(lectura.columnas, s)),
        ...(lectura.transitos ? await armarPartes('transitos', dias.transitos, s => transitosDeDias(lectura.transitos!.columnas, s)) : []),
        ...(lectura.tablas ? await armarPartes('transitos_tablas', dias.tablas, s => tablasDeDias(lectura.tablas!.columnas, s)) : []),
      ];
      for (const [i, p] of partes.entries()) {
        avance(`Subiendo ${p.nombre} (parte ${i + 1} de ${partes.length})…`, '', i / partes.length);
        const respuesta = await fetch(`/api/inventario/cargar/${p.tipo}`, {
          method: 'POST', body: p.gzip,
          headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(partes.length > 1 ? `${archivo.name} · ${p.nombre}` : archivo.name) },
        });
        if (respuesta.status === 401) { location.replace('/'); return; }
        const cuerpo = await respuesta.json().catch(() => ({}));
        if (!respuesta.ok) { problema = `${cuerpo.error || 'no se pudo guardar.'}${guardadas.length ? ` Sí quedaron guardados: ${guardadas.join(', ')}.` : ''}`; break; }
        guardadas.push(p.nombre);
      }
      if (!problema) {
        const rango = (lista: number[]) => { const o = [...lista].sort((a, b) => a - b); return o.length > 1 ? `del ${fecha(o[0])} al ${fecha(o.at(-1)!)}` : o.length ? fecha(o[0]) : ''; };
        listo = `${archivo.name}: ${[dias.inventario.length ? `inventario ${plural(dias.inventario.length, 'día', 'días')} (${rango(dias.inventario)})` : '', dias.transitos.length ? `tránsitos ${plural(dias.transitos.length, 'día', 'días')} (${rango(dias.transitos)})` : '', dias.tablas.length ? 'las tablas de la hoja Tránsitos' : ''].filter(Boolean).join(', ')}`;
      }
    }
  } catch (error) {
    problema = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
  } finally {
    subiendo = false;
    botonSubir.disabled = false;
    // El foco vuelve al botón (se había deshabilitado mientras tenía el foco).
    if (!document.activeElement || document.activeElement === document.body) botonSubir.focus();
    entradaArchivo.value = '';
  }
  await refrescar();
  if (!cancelado) recargarVistas();
  if (problema) avance(`No se guardó ${archivo.name}: ${problema}`, 'error');
  else if (cancelado) avance(`No se guardó nada de ${archivo.name}: cancelaste la revisión.`, 'ok');
  else if (listo) avance(`Guardado. ${listo}. Los demás días se conservan.`, 'ok');
}
botonSubir.addEventListener('click', () => entradaArchivo.click());
entradaArchivo.addEventListener('change', () => void subir(entradaArchivo.files?.[0]));

void refrescar();

// Carga de datos (Service level): aquí se suben los archivos que alimentan el módulo Inventario Regional Norte y los
// submódulos Tránsitos y Unidades (carga-vistas.ts). La página pide, cada una con su botón, las tablas que carga la
// jefa (formatos-carga.ts): ZLTIC, TMS CD y TMS Plantas a diario y FRC Semanal cada lunes. Los demás formatos (1.1.
// Datos ZEXI, 2.1. Plantas, el reporte 3.1, 4. Tránsitos, Capacidades País, Inventario Fiscal y Preventa) no se piden,
// pero se reconocen y se guardan si se suben con cualquier botón. El archivo se lee en el navegador (inventario-worker), que reconoce su formato;
// una ventana muestra qué formato es y qué información se guarda, y se sube (el inventario, por partes, una por mes,
// para no pasar el límite de tamaño del servidor). Cada carga llena sus días; nada de lo guardado se borra.
import { porId } from './dom';
import { diaDeIso, isoDeDia } from '../shared/t1';
import { CDS_PLANTA, calcularInventario, filasInventario, inventarioDeDias } from '../shared/inventario';
import type { ColumnasInventario, FilaInventario, LecturaInventario } from '../shared/inventario';
import { transitosDeDias } from '../shared/transitos';
import type { ColumnasTransitos } from '../shared/transitos';
import { tablasDeDias } from '../shared/transitos-tablas';
import type { ColumnasTablasTransitos } from '../shared/transitos-tablas';
import type { LecturaExcelInventario } from '../shared/inventario-excel';
import {
  ACTUALIZA, COMPLEMENTOS, FORMATOS, TABLAS_JEFA, TIPOS_TABLA_JEFA, aplicarComplementos, columnasComplemento, columnasTablaJefa, esTablaJefa,
  lunesDe, normal, semanaDeDia,
} from '../shared/formatos-carga';
import type { ActualizaInventario, ColumnasComplemento, ComplementosGuardados, FormatoPedido, LecturaComplemento, LecturaTablaJefa, TipoComplemento, TipoTablaJefa } from '../shared/formatos-carga';
import type { LecturaFormato } from '../shared/formatos-lector';
import { referenciasPlantas } from '../shared/formato-plantas';
import type { ConversionPlantas, ReferenciasPlantas } from '../shared/formato-plantas';
import type { MensajeWorkerInventario, PedidoWorkerInventario } from './inventario-worker';
import {
  SIN_CONEXION, cifra, consultarEstados, crear, fecha, fechaLarga, formatoMomento, hl, mesDeDia, nombreMes, pct, pedirComplementos, pedirDatos, pedirPlantas, pedirTablas, pedirTransitos,
  plural, porTexto,
} from './inventario-comun';
import { recargarVistas } from './carga-vistas';
import type { CargaInventario, EstadosInventario } from './inventario-comun';

/** Cada parte que se sube debe quedar por debajo de esto (el servidor en línea acepta ~4,5 MB por envío). */
const MAX_PARTE = 3.5 * 1024 * 1024;

let carga: CargaInventario | null = null;
let cargaTransitos: CargaInventario | null = null;
let cargaTablas: CargaInventario | null = null;
let cargaPlantas: CargaInventario | null = null;
let estados: EstadosInventario | null = null;
let subiendo = false;
/** El formato del botón que se usó para subir (para avisar si el archivo es de otro). */
let pedido: FormatoPedido | null = null;

const estadoTexto = porId('cdEstado');
const progreso = porId('cdProgreso');
const progresoTexto = porId('cdProgresoTexto');
const barra = porId('cdBarra');
const listaFormatos = porId<HTMLOListElement>('cdFormatos');
const entradaArchivo = porId<HTMLInputElement>('cdArchivo');
const nombreFormato = (f: FormatoPedido | 'reporte') => (f === 'reporte' ? '3.1. Inventario Regional Norte (formato anterior)' : FORMATOS.find(x => x.formato === f)!.archivo);

function avance(texto: string, tipo: '' | 'ok' | 'error' = '', fraccion?: number) {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progreso.classList.toggle('cd-medida', fraccion !== undefined);
  if (fraccion !== undefined) barra.style.setProperty('--cd-avance', `${Math.round(fraccion * 100)}%`);
  progresoTexto.textContent = texto;
}

// ---------- Lo guardado ----------

/** Los formatos que pide la página: los que carga la jefa. */
const PEDIDOS = FORMATOS.filter(f => f.jefa);

/** Cada formato de la jefa con su última carga (o «Falta») y su botón. */
function pintarFormatos() {
  const momento = (c: CargaInventario) => `${c.archivo} (${formatoMomento.format(new Date(c.creado_en))}${c.usuario_nombre ? `, ${c.usuario_nombre}` : ''})`;
  listaFormatos.replaceChildren(...PEDIDOS.map((f, i) => {
    const c = !estados ? null : f.formato === 'zexi' ? estados.inventario : f.formato === 'plantas' ? estados.plantas : estados.complementos[f.formato];
    const li = crear('li', `cd-formato${f.jefa ? ' cd-formato-jefa' : ''}`);
    li.dataset.estado = c ? 'ok' : 'falta';
    const texto = crear('div', 'cd-formato-texto');
    const estado = !estados ? 'Consultando…'
      : !c ? 'Falta: aún no se ha subido.'
        : f.formato === 'frc_semanal' ? `Guardado de la semana ${semanaDeDia(diaDeIso(c.desde))} a la ${semanaDeDia(diaDeIso(c.hasta))} · último: ${momento(c)}`
        : f.formato === 'zexi' || f.formato === 'plantas' || esTablaJefa(f.formato) ? `Guardado del ${fecha(diaDeIso(c.desde))} al ${fecha(diaDeIso(c.hasta))} · último: ${momento(c)}`
          : `Vale desde el ${fecha(diaDeIso(c.hasta))} · último: ${momento(c)}`;
    texto.append(crear('strong', undefined, f.archivo), crear('span', undefined, f.que), crear('small', undefined, estado));
    const boton = crear('button', 't1-boton-sec cd-formato-subir', 'Subir');
    boton.type = 'button';
    boton.disabled = subiendo;
    boton.setAttribute('aria-label', `Subir el archivo «${f.archivo}»`);
    boton.addEventListener('click', () => { pedido = f.formato; entradaArchivo.click(); });
    li.append(crear('span', 'cd-formato-num', String(i + 1)), texto, boton);
    li.title = resumenActualiza(ACTUALIZA[f.formato]);
    return li;
  }));
}
const resumenActualiza = (l: readonly ActualizaInventario[]) => `Actualiza en el inventario:\n${l.map(x => `• ${x.pestana}: ${x.datos}`).join('\n')}`;

async function refrescar() {
  try {
    estados = await consultarEstados();
    ({ inventario: carga, transitos: cargaTransitos, tablas: cargaTablas, plantas: cargaPlantas } = estados);
    pintarFormatos();
    const ultimaFecha = [carga, cargaTransitos, cargaTablas]
      .map(c => c?.hasta)
      .filter((dia): dia is string => Boolean(dia && dia >= '1900-01-01'))
      .sort()
      .at(-1);
    estadoTexto.textContent = ultimaFecha
      ? `Último registro cargado: ${fecha(diaDeIso(ultimaFecha))}`
      : 'Aún no hay datos cargados.';
    estadoTexto.dataset.tipo = '';
  } catch (error) {
    estadoTexto.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    estadoTexto.dataset.tipo = 'error';
  }
}

/** Días que ya tienen datos (para "solo días nuevos"), del inventario y de los tránsitos. */
interface Guardados { inventario: Set<number>; transitos: Set<number>; tablas: Set<number>; plantas: Set<number>; columnas: ColumnasInventario | null; columnasPlantas: ColumnasInventario | null }
async function diasGuardados(): Promise<Guardados> {
  const [inv, tr, tb, pl] = await Promise.all([carga ? pedirDatos(carga) : null, cargaTransitos ? pedirTransitos(cargaTransitos) : null, cargaTablas ? pedirTablas(cargaTablas) : null, cargaPlantas ? pedirPlantas(cargaPlantas) : null]);
  return { inventario: new Set(inv?.fecha ?? []), transitos: new Set(tr?.fecha ?? []), tablas: new Set(tb?.fecha ?? []), plantas: new Set(pl?.fecha ?? []), columnas: inv, columnasPlantas: pl };
}

// ---------- Lectura del Excel ----------

/**
 * Lee el archivo en el trabajador. Le dice con qué botón se subió y, cuando la página lo tiene, lo ya guardado (para
 * completar los datos que le falten al archivo de Plantas).
 */
function leerEnSegundoPlano(file: File, alAvance: (fraccion: number) => void, referencias: Promise<ReferenciasPlantas | null>): Promise<LecturaFormato> {
  return new Promise((resolver, rechazar) => {
    const trabajador = new Worker('/js/inventario-worker.js', { type: 'module' });
    const mandar = (m: PedidoWorkerInventario) => trabajador.postMessage(m);
    void referencias.catch(() => null).then(r => mandar({ referencias: r }));
    trabajador.onmessage = (e: MessageEvent<MensajeWorkerInventario>) => {
      if (e.data.avance !== undefined) { alAvance(e.data.avance); return; }
      trabajador.terminate();
      if (e.data.lectura) resolver(e.data.lectura); else rechazar(new Error(e.data.error || 'No se pudo leer el archivo.'));
    };
    trabajador.onerror = () => { trabajador.terminate(); rechazar(new Error('No se pudo leer el archivo. Verifica que sea uno de los formatos de la lista y vuelve a intentar.')); };
    mandar({ file, pedido });
  });
}

// ---------- Ventana "Revisa antes de guardar" ----------

const dialogo = porId<HTMLDialogElement>('cdRevisar');
const cuerpoDialogo = porId('cdRevisarCuerpo');
const botonGuardar = porId<HTMLButtonElement>('cdRevisarGuardar');
const textoGuardar = porId('cdRevisarGuardarTexto');
/** Días que se guardan de cada tipo (jefa: de cada tabla de la jefa; FRC Semanal, los lunes de sus semanas). */
interface Eleccion { inventario: number[]; transitos: number[]; tablas: number[]; plantas: number[]; foto?: number; jefa?: Partial<Record<TipoTablaJefa, number[]>> }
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
const hayQueGuardar = (d: Eleccion) => Boolean(d.inventario.length || d.transitos.length || d.tablas.length || d.plantas.length || d.foto !== undefined || Object.values(d.jefa ?? {}).some(x => x.length));
botonGuardar.addEventListener('click', () => { const d = elegirDias?.(); if (d && hayQueGuardar(d)) cerrarRevision(d); });

/** El formato reconocido, qué se toma de él y, si se subió con el botón de otro formato, el aviso. */
function bloqueFormato(formato: string, como: string, aviso: string, actualiza?: readonly ActualizaInventario[]): HTMLElement {
  const caja = crear('div', 'cd-rev-formato');
  const nombre = crear('p', 'cd-rev-formato-nombre');
  nombre.append(crear('b', undefined, 'Formato reconocido: '), formato);
  caja.append(nombre, crear('p', 'wip-rev-nota', como));
  if (aviso) { const a = crear('p', 'wip-rev-nota', aviso); a.dataset.tipo = 'aviso'; caja.append(a); }
  if (actualiza?.length) caja.append(tablaActualiza(actualiza));
  return caja;
}

/** Pestañas del inventario y datos que cambian al guardar este formato. */
function tablaActualiza(l: readonly ActualizaInventario[]): HTMLElement {
  const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-actualiza');
  tabla.createCaption().textContent = 'Qué se actualiza en el inventario';
  const fila = tabla.createTHead().insertRow();
  for (const t of ['Pestaña', 'Datos que se actualizan']) { const th = crear('th', undefined, t); th.scope = 'col'; fila.append(th); }
  const cuerpo = tabla.createTBody();
  for (const x of l) {
    const tr = cuerpo.insertRow();
    const th = crear('th', undefined, x.pestana);
    th.scope = 'row';
    tr.append(th, crear('td', undefined, x.datos));
  }
  return tabla;
}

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

function revisar(nombre: string, lectura: LecturaExcelInventario, guardadosTodos: Guardados, aviso: string): Promise<Eleccion | null> {
  const filas = filasInventario(lectura.columnas);
  const guardados = guardadosTodos.inventario;
  const todos = [...new Set(lectura.columnas.fecha)].sort((a, b) => b - a);
  const tr = lectura.transitos;
  const tb = lectura.tablas;
  const todosTb = tb ? [...new Set(tb.columnas.fecha)].sort((a, b) => b - a) : [];
  const todosTr = tr ? [...new Set(tr.columnas.fecha)].sort((a, b) => b - a) : [];
  // El inventario de las plantas (hoja Plantas del reporte): sus días se guardan con el mismo rango de fechas.
  const pl = lectura.plantas;
  const todosPl = pl ? [...new Set(pl.columnas.fecha)].sort((a, b) => b - a) : [];
  const cdsArchivo = [...new Set(lectura.columnas.cds)].sort(porTexto);
  const min = Math.min(todos.at(-1)!, todosTr.at(-1) ?? Infinity, todosPl.at(-1) ?? Infinity), max = Math.max(todos[0], todosTr[0] ?? -Infinity, todosPl[0] ?? -Infinity);
  const v = { desde: min, hasta: max, soloNuevos: guardados.size > 0 || guardadosTodos.transitos.size > 0 || guardadosTodos.tablas.size > 0, ver: todos[0] };
  const elegidos = () => todos.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardados.has(d)));
  const elegidosTr = () => todosTr.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardadosTodos.transitos.has(d)));
  const elegidosPl = () => todosPl.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardadosTodos.plantas.has(d)));
  const registrosPlDe = (dias: readonly number[]) => { const s = new Set(dias); return pl ? pl.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0) : 0; };
  const registrosDe = (dias: readonly number[]) => { const s = new Set(dias); return lectura.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0); };
  // Las tablas sin fecha (día 0) se guardan siempre: cada archivo trae la versión más reciente.
  const elegidosTb = () => todosTb.filter(d => d === 0 || (d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardadosTodos.tablas.has(d))));
  const registrosTbDe = (dias: readonly number[]) => { const s = new Set(dias); return tb ? tb.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0) : 0; };
  const registrosTrDe = (dias: readonly number[]) => { const s = new Set(dias); return tr ? tr.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0) : 0; };
  const fuente = lectura.origen === 'zexi' ? 'hoja ZEXI' : `tabla dinámica${lectura.actualizado ? ` actualizada el ${formatoMomento.format(new Date(Date.UTC(1899, 11, 30) + (lectura.actualizado + 5 / 24) * 86_400_000))}` : ''}`;

  porId('cdRevisarDetalle').textContent = `${nombre} · ${fuente} · solo se guarda la Regional Norte y nada se guarda hasta que confirmes.`;

  function pintar() {
    const dias = elegidos(), diasTr = elegidosTr(), diasTb = elegidosTb(), diasPl = elegidosPl();
    if (dias.length && !dias.includes(v.ver)) v.ver = dias[0];
    cuerpoDialogo.replaceChildren(lectura.origen === 'zexi'
      ? bloqueFormato(nombreFormato('zexi'), 'Se toma la hoja ZEXI (inventario de la Regional Norte, columnas A a AZ), la hoja Capacidades, la hoja Tránsitos (el bloque ZLTIC y sus demás tablas) y la copia de TD Unidades.', aviso, ACTUALIZA.zexi)
      : bloqueFormato(nombreFormato('reporte'), 'Se toma la tabla dinámica del inventario, las tablas de la hoja Ocupación, la de Plantas y los tránsitos de Llave TSO que el Excel guardó de sus archivos enlazados.', aviso, ACTUALIZA.reporte));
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
      + (tb ? `; ${plural(tb.tablas.length, 'tabla', 'tablas')} más de la hoja Tránsitos (${tb.tablas.map(t => t.nombre).join(', ')})` : '')
      + (pl ? `; plantas del ${fecha(todosPl.at(-1)!)} al ${fecha(todosPl[0])} · ${plural(pl.filas, 'registro', 'registros')} (${pl.columnas.cds.join(', ')})` : '') + '.');
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    const parte = (que: string, lista: readonly number[], ya: ReadonlySet<number>, registros: number) => {
      const nuevos = lista.filter(d => !ya.has(d)).length, reemplazan = lista.length - nuevos;
      return `${que}: ${plural(lista.length, 'día', 'días')} (${plural(registros, 'registro', 'registros')}${lista.length ? `; ${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')}` : ''})`;
    };
    if (dias.length || diasTr.length || diasTb.length || diasPl.length) {
      seleccion.append(crear('b', undefined, 'Se guarda: '), [parte('inventario', dias, guardados, registrosDe(dias)), tr ? parte('tránsitos', diasTr, guardadosTodos.transitos, registrosTrDe(diasTr)) : '', tb ? `tablas de la hoja Tránsitos: ${plural(registrosTbDe(diasTb), 'fila', 'filas')}` : '', pl ? parte('plantas', diasPl, guardadosTodos.plantas, registrosPlDe(diasPl)) : ''].filter(Boolean).join(' · ') + '. Los demás días no se tocan.');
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
    if (tr?.otrasRegionales) nota(`Tránsitos: ${plural(tr.otrasRegionales, 'registro es', 'registros son')} de centros de otras regionales (${tr.sinCentro.join(', ')}): se guardan como en el Excel, sin CD.`);
    if (lectura.vacios || lectura.otrasRegionales) nota(`No se guardan ${[lectura.vacios ? plural(lectura.vacios, 'fila vacía', 'filas vacías') : '', lectura.otrasRegionales ? plural(lectura.otrasRegionales, 'registro de otras regionales', 'registros de otras regionales') : ''].filter(Boolean).join(' ni ')} de la ${lectura.origen === 'zexi' ? 'hoja ZEXI' : 'tabla dinámica'}.`);
    cuerpoDialogo.append(notas);

    botonGuardar.disabled = !dias.length && !diasTr.length && !diasTb.length && !diasPl.length;
    textoGuardar.textContent = !dias.length && !diasTr.length && !diasTb.length && !diasPl.length ? 'No hay días para guardar'
      : tr ? `Guardar ${[dias.length ? plural(dias.length, 'día de inventario', 'días de inventario') : '', diasTr.length ? plural(diasTr.length, 'día de tránsitos', 'días de tránsitos') : ''].filter(Boolean).join(' y ')}`
        : dias.length === 1 ? `Guardar el ${fecha(dias[0])}` : `Guardar ${plural(dias.length, 'día', 'días')}`;
  }

  elegirDias = () => ({ inventario: elegidos(), transitos: elegidosTr(), tablas: elegidosTb(), plantas: elegidosPl() });
  pintar();
  return abrirRevision();
}

// ---------- Ventana para el archivo de plantas ----------

function revisarPlantas(nombre: string, lectura: LecturaInventario, guardados: ReadonlySet<number>, aviso: string, conversion?: ConversionPlantas): Promise<Eleccion | null> {
  const todos = [...new Set(lectura.columnas.fecha)].sort((a, b) => a - b);
  const cds = [...new Set(lectura.columnas.cds)].sort(porTexto);
  const v = { soloNuevos: guardados.size > 0 };
  const elegidos = () => todos.filter(d => !v.soloNuevos || !guardados.has(d));
  const registrosDe = (dias: readonly number[]) => { const s = new Set(dias); return lectura.columnas.fecha.reduce((n, d) => n + (s.has(d) ? 1 : 0), 0); };
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;
  function pintar() {
    const dias = elegidos();
    const zona = crear('div', 'wip-rev-fecha');
    const marca = crear('label', 'wip-rev-check');
    const casilla = crear('input');
    casilla.type = 'checkbox'; casilla.id = 'cdRevNuevos'; casilla.checked = v.soloNuevos;
    casilla.addEventListener('change', () => { v.soloNuevos = casilla.checked; pintar(); porId('cdRevNuevos').focus(); });
    marca.append(casilla, 'Solo días que aún no tienen datos (no reemplazar lo guardado)');
    const delArchivo = crear('p', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo: '), `plantas del ${fecha(todos[0])} al ${fecha(todos.at(-1)!)} · ${plural(todos.length, 'día', 'días')} · ${plural(lectura.filas, 'registro', 'registros')} de ${plural(cds.length, 'planta', 'plantas')}: ${cds.join(', ')}.`);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    if (dias.length) {
      const nuevos = dias.filter(d => !guardados.has(d)).length, reemplazan = dias.length - nuevos;
      seleccion.append(crear('b', undefined, 'Se guarda: '), `inventario de las plantas, ${plural(dias.length, 'día', 'días')} (${plural(registrosDe(dias), 'registro', 'registros')}; ${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')}). Los demás días no se tocan.`);
    } else {
      seleccion.dataset.tipo = 'aviso';
      seleccion.textContent = 'Con esta selección no se guarda nada: todos esos días ya tienen datos. Desmarca «Solo días que aún no tienen datos» para actualizarlos.';
    }
    zona.append(marca, delArchivo, seleccion);
    cuerpoDialogo.replaceChildren(bloqueFormato(nombreFormato('plantas'), conversion
      ? 'El archivo llegó distinto al formato original del 2.1 y se convirtió: queda con sus 43 columnas (de Fecha a Semana), como si se hubiera pegado en la hoja ZEXI. Alimenta la pestaña Plantas.'
      : 'Se toma la hoja ZEXI del archivo (inventario de las plantas: PT Piso, Calidad, Bloqueado, FRC…). Alimenta la pestaña Plantas.', aviso, ACTUALIZA.plantas), zona);
    if (conversion) cuerpoDialogo.append(notasConversion(conversion));
    botonGuardar.disabled = !dias.length;
    textoGuardar.textContent = dias.length ? `Guardar ${plural(dias.length, 'día de plantas', 'días de plantas')}` : 'No hay días para guardar';
  }
  elegirDias = () => ({ inventario: [], transitos: [], tablas: [], plantas: elegidos() });
  pintar();
  return abrirRevision();
}

/** Qué se hizo para dejar el archivo de Plantas en el formato original. */
function notasConversion(c: ConversionPlantas): HTMLElement {
  const lista = crear('ul', 'cd-rev-conversion');
  const punto = (texto: string, aviso = false) => { const li = crear('li', undefined, texto); if (aviso) li.dataset.tipo = 'aviso'; lista.append(li); };
  punto(c.conTitulos ? 'Las columnas se tomaron por sus títulos y se pusieron en el orden del formato original.' : 'El archivo no trae la fila de títulos: se le pusieron los del formato original (Fecha, Material, Descripción Material, Ce., Alm.…).');
  if (c.limpiadas) punto(`Se limpiaron ${plural(c.limpiadas, 'celda', 'celdas')}: los «-» y los errores (#¡REF!) quedan en 0, y se quitaron los espacios de más.`);
  if (c.descartadas) punto(`No se guardan ${plural(c.descartadas, 'fila', 'filas')} sin fecha, material o centro (vacías, totales u otros datos).`);
  punto(`Se recalcularon Hl, PT Piso, Calidad, Bloqueado y Total HL con todos sus decimales (unidades ÷ Brr × CC ÷ 100.000), como las fórmulas del Excel${c.recalculadas ? `: en ${plural(c.recalculadas, 'fila venía redondeada', 'filas venían redondeadas')}` : ''}.`);
  const completadas = Object.entries(c.completadas);
  punto(completadas.length ? `Se completaron datos que faltaban (con el mismo archivo y con lo ya guardado): ${completadas.map(([dato, n]) => `${dato} en ${plural(n, 'fila', 'filas')}`).join(', ')}.` : 'No faltaba ningún factor (Factor, CC, CD, Canal, Categoría, Empaque).');
  if (c.sinFactor) punto(`${plural(c.sinFactor, 'fila no tiene', 'filas no tienen')} CC ni en el archivo ni en lo guardado: quedan en 0 HL.`, true);
  return lista;
}

/** Qué se hizo para pasar la hoja DATA de tránsitos al resumen por llave. */
function notasConversionTransitos(c: NonNullable<LecturaComplemento['conversion']>): HTMLElement {
  const lista = crear('ul', 'cd-rev-conversion');
  const punto = (texto: string, aviso = false) => { const li = crear('li', undefined, texto); if (aviso) li.dataset.tipo = 'aviso'; lista.append(li); };
  const dias = c.fechas.length > 3 ? ` con salida del ${fecha(c.fechas[0])} al ${fecha(c.fechas.at(-1)!)}` : c.fechas.length ? ` del ${c.fechas.map(fecha).join(', ')}` : '';
  punto(`Se tomaron ${plural(c.filas, 'viaje', 'viajes')}${dias} y se sumaron por llave (Ce. destino + Material${c.origen === 'sap' ? ': DESTINO sin la «I», p. ej. IAV29 → AV29' : ''}).`);
  punto(c.origen === 'sap'
    ? 'El listado de SAP no trae HL: se calcula con el CC de cada producto, como el Excel (Cantidad × CC ÷ 100.000; en litros, Cantidad ÷ 30 × CC ÷ 100.000).'
    : `El HL de cada viaje se recalculó con todos sus decimales (Cantidad × HL por unidad)${c.redondeadas ? `: en ${plural(c.redondeadas, 'fila', 'filas')} el archivo lo traía redondeado` : ''}.`);
  if (c.limpiadas) punto(`Se limpiaron ${plural(c.limpiadas, 'celda', 'celdas')} con espacios de más o errores (#N/D).`);
  if (c.descartadas) punto(`No se usan ${plural(c.descartadas, 'fila', 'filas')} sin el formato de viaje (encabezados de SAP, títulos, totales u otros datos).`);
  const completadas = Object.entries(c.completadas);
  if (completadas.length) punto(`Se completaron datos que faltaban: ${completadas.map(([dato, n]) => `${dato} en ${plural(n, 'fila', 'filas')}`).join(', ')}.`);
  if (c.sinFactor) punto(`${plural(c.sinFactor, 'viaje no tiene', 'viajes no tienen')} CC (ni guardado ni en la descripción): cuentan 0 HL.`, true);
  return lista;
}

// ---------- Ventana para los archivos que se guardan como foto ----------

/**
 * Capacidades País, Inventario Fiscal, Preventa y 4. Tránsitos: qué trae el archivo para los CD de la Regional Norte
 * (o, en los tránsitos, por CD según el centro de cada llave) y desde qué día vale.
 */
function revisarComplemento(nombre: string, tipo: TipoComplemento, lectura: LecturaComplemento, inventario: ColumnasInventario | null, aviso: string): Promise<Eleccion | null> {
  const c = COMPLEMENTOS[tipo];
  const ultimoDia = carga?.hasta && carga.hasta >= '1900-01-01' ? diaDeIso(carga.hasta) : diaDeIso(new Date().toISOString().slice(0, 10));
  // Los tránsitos convertidos de la hoja DATA traen su fecha: valen desde ese día.
  const diaArchivo = lectura.conversion && lectura.fechaArchivo !== null ? lectura.fechaArchivo : null;
  const v = { dia: diaArchivo ?? ultimoDia };
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;
  const cdsNorte = inventario ? [...new Set(inventario.cds)].sort(porTexto) : [];
  const plantas = new Set(CDS_PLANTA);
  const valor = (x: number) => (c.unidad === 'fecha' ? fecha(x) : hl(x));
  const th = (t: string, clase?: string) => { const e = crear('th', clase, t); e.scope = 'col'; return e; };

  function tablaPorCd(): HTMLElement {
    const porClave = new Map(lectura.valores.map(x => [normal(x.clave), x.valor]));
    const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-tabla');
    tabla.createCaption().textContent = `${c.que} según el archivo`;
    tabla.caption!.className = 'cc-oculto';
    tabla.createTHead().insertRow().append(th('CD'), th(lectura.titulo || c.archivo, 'num'));
    const cuerpo = tabla.createTBody();
    for (const cd of cdsNorte) {
      const tr = cuerpo.insertRow();
      const celdaCd = crear('th', undefined, cd);
      celdaCd.scope = 'row';
      const x = porClave.get(normal(cd));
      if (tipo === 'capacidades' && plantas.has(cd)) celdaCd.append(crear('small', undefined, 'planta: su capacidad sigue saliendo del ZEXI'));
      tr.append(celdaCd, crear('td', 'num', x === undefined ? 'No está en el archivo' : valor(x)));
    }
    const caja = crear('div', 't1-tabla-caja wip-rev-caja');
    caja.append(tabla);
    return caja;
  }

  function tablaTransitos(): HTMLElement {
    // El centro de cada llave (sus 4 primeros caracteres: AV20, BA28…) dice de qué CD es.
    const cdDeCentro = new Map<string, string>();
    if (inventario) inventario.centro.forEach((ce, i) => { const centro = inventario.centros[ce]; if (!cdDeCentro.has(centro)) cdDeCentro.set(centro, inventario.cds[inventario.cd[i]]); });
    const porCd = new Map<string, { llaves: number; hl: number }>();
    for (const x of lectura.valores) {
      const cd = cdDeCentro.get(x.clave.slice(0, 4)) ?? 'Otros centros';
      const s = porCd.get(cd) ?? { llaves: 0, hl: 0 };
      s.llaves++; s.hl += x.valor;
      porCd.set(cd, s);
    }
    const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-tabla');
    tabla.createCaption().textContent = 'Tránsitos del archivo por CD';
    tabla.caption!.className = 'cc-oculto';
    tabla.createTHead().insertRow().append(th('CD'), th('Llaves', 'num'), th('Hl', 'num'));
    const cuerpo = tabla.createTBody();
    for (const [cd, s] of [...porCd].sort((a, b) => b[1].hl - a[1].hl)) {
      const tr = cuerpo.insertRow();
      const celdaCd = crear('th', undefined, cd);
      celdaCd.scope = 'row';
      tr.append(celdaCd, crear('td', 'num', cifra(s.llaves)), crear('td', 'num', hl(s.hl)));
    }
    const pie = tabla.createTFoot().insertRow();
    const total = crear('th', undefined, 'Total');
    total.scope = 'row';
    pie.append(total, crear('td', 'num', cifra(lectura.valores.length)), crear('td', 'num', hl(lectura.valores.reduce((t, x) => t + x.valor, 0))));
    const caja = crear('div', 't1-tabla-caja wip-rev-caja');
    caja.append(tabla);
    return caja;
  }

  function pintar() {
    const zona = crear('div', 'wip-rev-fecha');
    const campo = crear('label', 't1-campo');
    const entrada = crear('input');
    entrada.type = 'date'; entrada.id = 'cdRevFoto'; entrada.value = isoDeDia(v.dia); entrada.required = true;
    let aplicado = entrada.value;
    const aplicar = () => {
      if (entrada.value === aplicado || !entrada.value) return;
      aplicado = entrada.value;
      v.dia = diaDeIso(entrada.value);
      pintar();
      porId('cdRevFoto').focus();
    };
    entrada.addEventListener('blur', aplicar);
    entrada.addEventListener('keydown', ev => { if (ev.key === 'Enter') { ev.preventDefault(); aplicar(); } });
    campo.append(crear('span', 't1-etiqueta', 'Vale desde el día'), entrada);
    zona.append(campo, crear('p', 'wip-rev-nota', `Por defecto, ${diaArchivo !== null ? `la fecha de los viajes del archivo (${fecha(diaArchivo)})` : `el último día del inventario guardado (${fecha(ultimoDia)})`}. La app usa estos datos desde ese día hasta que subas otro archivo de este formato; los días anteriores se quedan con lo que tenían.`));

    const delArchivo = crear('p', 'wip-rev-rango');
    const enNorte = lectura.valores.filter(x => cdsNorte.some(cd => normal(cd) === normal(x.clave))).length;
    const extra = tipo === 'preventa_cd' && lectura.fechaArchivo !== null ? ` La tabla del archivo está filtrada en la fecha ${fecha(lectura.fechaArchivo)}${lectura.canal ? ` y el canal «${lectura.canal}»` : ''}.` : '';
    delArchivo.append(crear('b', undefined, 'En el archivo: '), tipo === 'transitos_llave'
      ? `${plural(lectura.valores.length, 'llave', 'llaves')} (Ce. + Material) con ${hl(lectura.valores.reduce((t, x) => t + x.valor, 0))} Hl.`
      : `${plural(lectura.valores.length, 'CD', 'CD')}, ${cifra(enNorte)} de la Regional Norte${lectura.valores.length > enNorte ? ' (los demás se guardan pero no se usan)' : ''}.${extra}`);
    if (lectura.repetidas) delArchivo.append(` ${plural(lectura.repetidas, 'fila repetida no se toma', 'filas repetidas no se toman')}: como el BUSCARV del Excel, vale la primera.`);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    seleccion.append(crear('b', undefined, 'Se guarda: '), `${c.que.replace(/ \(hoja [^)]+\)$/, '').toLowerCase()}, desde el ${fecha(v.dia)}. ${tipo === 'transitos_llave' ? 'Las llaves que no están en el archivo quedan en 0 (como en el Excel).' : 'Los CD que no están en el archivo se quedan con lo que tenían.'}`);
    zona.append(delArchivo, seleccion);
    cuerpoDialogo.replaceChildren(
      bloqueFormato(c.archivo, lectura.conversion
        ? `${lectura.conversion.origen === 'sap' ? 'El archivo es el listado de SAP «Listado de tránsitos intercompañías»' : 'El archivo llegó como la hoja DATA (un viaje por fila)'} y se convirtió al resumen que leía el reporte 3.1 (hoja «${c.hoja}»: llave → total HL). Alimenta: ${c.que}.`
        : `Se toma la hoja «${c.hoja}», columnas ${c.columnas}${lectura.titulo ? ` («${lectura.titulo}»)` : ''}: lo mismo que el reporte 3.1 buscaba con BUSCARV. Alimenta: ${c.que}.`, aviso, ACTUALIZA[tipo]),
      zona,
    );
    if (lectura.conversion) cuerpoDialogo.append(notasConversionTransitos(lectura.conversion));
    cuerpoDialogo.append(tipo === 'transitos_llave' ? tablaTransitos() : tablaPorCd());
    botonGuardar.disabled = false;
    textoGuardar.textContent = `Guardar desde el ${fecha(v.dia)}`;
  }
  elegirDias = () => ({ inventario: [], transitos: [], tablas: [], plantas: [], foto: v.dia });
  pintar();
  return abrirRevision();
}

// ---------- Ventana para las tablas de la jefa ----------

/** Dato de la hoja ZEXI que llena cada tabla (TMS Plantas no llena ninguno). */
const CAMPO_JEFA: Partial<Record<TipoTablaJefa, { campo: 'transitos' | 'tms' | 'frcW'; titulo: string }>> = {
  zltic: { campo: 'transitos', titulo: 'Tránsitos' }, tms_cd: { campo: 'tms', titulo: 'TMS' }, frc_semanal: { campo: 'frcW', titulo: 'FRC W' },
};
const valorCampo = (f: FilaInventario, campo: 'transitos' | 'tms' | 'frcW') => (campo === 'frcW' ? f.zexi.frcW ?? 0 : f[campo]);
/** Las fechas de una lista de días, cortas: «el 03/12/2026», «del 01/12/2026 al 03/12/2026 (3 días)». */
const textoDias = (dias: readonly number[]) => (!dias.length ? 'ningún día' : dias.length === 1 ? `el ${fecha(dias[0])}` : `del ${fecha(Math.min(...dias))} al ${fecha(Math.max(...dias))} (${plural(dias.length, 'día', 'días')})`);
const textoSemanas = (lunes: readonly number[]) => {
  if (!lunes.length) return 'ninguna semana';
  const s = [...lunes].sort((a, b) => a - b);
  return s.length === 1 ? `la semana ${semanaDeDia(s[0])} (del ${fecha(s[0])} al ${fecha(s[0] + 6)})` : `${plural(s.length, 'semana', 'semanas')}: de la ${semanaDeDia(s[0])} a la ${semanaDeDia(s.at(-1)!)} (del ${fecha(s[0])} al ${fecha(s.at(-1)! + 6)})`;
};

/**
 * ZLTIC, TMS CD, TMS Plantas y FRC Semanal: qué trae cada tabla, qué días se guardan (nuevos o reemplazan lo guardado)
 * y, para el último día que ya tiene inventario, cómo quedan Tránsitos, TMS y FRC W por CD frente a lo que hoy
 * muestra la app (con las mismas fórmulas de la hoja ZEXI).
 */
async function revisarTablasJefa(nombre: string, tablas: readonly LecturaTablaJefa[], guardados: Guardados, aviso: string): Promise<Eleccion | null> {
  const jefaGuardadas: ComplementosGuardados = estados ? await pedirComplementos(estados, TIPOS_TABLA_JEFA) : {};
  const ya = (t: TipoTablaJefa) => new Set(jefaGuardadas[t]?.fecha ?? []);
  const diasDe = (l: LecturaTablaJefa) => [...new Set(l.dia)].sort((a, b) => a - b);
  const v = { soloNuevos: false };
  const elegidos = (l: LecturaTablaJefa) => { const s = ya(l.tipo); return diasDe(l).filter(d => !v.soloNuevos || !s.has(d)); };
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;
  const diasInventario = [...guardados.inventario].sort((a, b) => a - b);

  /** Para cada tabla con dato en el ZEXI: el último día elegido que ya tiene inventario. */
  function diaComparar(l: LecturaTablaJefa, dias: readonly number[]): number | null {
    const lunes = new Set(dias);
    const con = TABLAS_JEFA[l.tipo].semanal ? diasInventario.filter(d => lunes.has(lunesDe(d))) : dias.filter(d => guardados.inventario.has(d));
    return con.length ? Math.max(...con) : null;
  }
  /** Por CD: lo que hoy muestra la app y lo que queda con el archivo (solo los días que se comparan, más el siguiente para la regla del TMS). */
  const comparaciones = new Map<string, HTMLElement | null>();
  function tablaComparacion(elegidas: readonly { l: LecturaTablaJefa; dias: number[] }[]): HTMLElement | null {
    const cols = guardados.columnas;
    const casos = elegidas.flatMap(({ l, dias }) => { const c = CAMPO_JEFA[l.tipo]; const d = diaComparar(l, dias); return c && d !== null ? [{ l, dias, d, ...c }] : []; });
    if (!cols || !casos.length) return null;
    const llave = JSON.stringify(casos.map(x => [x.l.tipo, x.dias]));
    if (comparaciones.has(llave)) return comparaciones.get(llave)!;
    const usados = new Set<number>();
    for (const x of casos) { usados.add(x.d); const i = diasInventario.indexOf(x.d); if (i >= 0 && i + 1 < diasInventario.length) usados.add(diasInventario[i + 1]); }
    const parte = inventarioDeDias(cols, usados);
    const antes = aplicarComplementos(filasInventario(parte), jefaGuardadas);
    const nuevas: ComplementosGuardados = Object.fromEntries(casos.map(x => [x.l.tipo, columnasTablaJefa(x.l, new Set(x.dias))]));
    const despues = aplicarComplementos(filasInventario(parte), nuevas);
    const suma = (filas: readonly FilaInventario[], dia: number, campo: 'transitos' | 'tms' | 'frcW') => {
      const m = new Map<string, number>();
      for (const f of filas) if (f.fecha === dia) m.set(f.cd, (m.get(f.cd) ?? 0) + valorCampo(f, campo));
      return m;
    };
    const datos = casos.map(x => ({ ...x, antes: suma(antes, x.d, x.campo), despues: suma(despues, x.d, x.campo) }));
    const cds = [...new Set(datos.flatMap(x => [...x.antes.keys()]))].sort(porTexto);
    const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-tabla cd-rev-comparar');
    tabla.createCaption().textContent = 'Por CD: lo que hoy muestra la app y lo que queda con el archivo';
    const th = (t: string, clase?: string, alcance: 'col' | 'colgroup' = 'col') => { const e = crear('th', clase, t); e.scope = alcance; return e; };
    const cabeza = tabla.createTHead();
    const arriba = cabeza.insertRow();
    arriba.append(crear('td'));
    for (const x of datos) { const e = th(`${x.titulo} del ${fecha(x.d)} (${TABLAS_JEFA[x.l.tipo].archivo})`, 'num', 'colgroup'); e.colSpan = 2; arriba.append(e); }
    const abajo = cabeza.insertRow();
    abajo.append(th('CD'));
    for (let i = 0; i < datos.length; i++) abajo.append(th('Hoy en la app', 'num'), th('Con el archivo', 'num'));
    const celdas = (tr: HTMLTableRowElement, a: number, b: number) => {
      const distinto = Math.abs(a - b) >= 0.05;
      const nueva = crear('td', `num${distinto ? ' cd-rev-cambia' : ''}`, hl(b));
      if (distinto) nueva.title = `Cambia ${b > a ? '+' : ''}${hl(b - a)} Hl`;
      tr.append(crear('td', 'num', hl(a)), nueva);
    };
    const cuerpo = tabla.createTBody();
    for (const cd of cds) {
      const tr = cuerpo.insertRow();
      const celda = crear('th', undefined, cd);
      celda.scope = 'row';
      tr.append(celda);
      for (const x of datos) celdas(tr, x.antes.get(cd) ?? 0, x.despues.get(cd) ?? 0);
    }
    const pie = tabla.createTFoot().insertRow();
    const total = crear('th', undefined, 'Total');
    total.scope = 'row';
    pie.append(total);
    const sumar = (m: Map<string, number>) => [...m.values()].reduce((a, b) => a + b, 0);
    for (const x of datos) celdas(pie, sumar(x.antes), sumar(x.despues));
    const caja = crear('div', 't1-tabla-caja wip-rev-caja');
    caja.append(tabla);
    comparaciones.set(llave, caja);
    return caja;
  }

  function pintar() {
    const elegidas = tablas.map(l => ({ l, dias: elegidos(l) }));
    const nombres = tablas.map(l => TABLAS_JEFA[l.tipo].archivo);
    const como = `Se toma${tablas.length > 1 ? 'n las tablas' : ' la tabla'} ${tablas.map(l => `«${TABLAS_JEFA[l.tipo].archivo}» (${l.conTitulos ? `columnas ${TABLAS_JEFA[l.tipo].columnas}` : `sin títulos: se reconoció por el contenido, ${TABLAS_JEFA[l.tipo].columnas}`})`).join(', ')}: lo mismo que se pegaba en la hoja Tránsitos del 1.1. La app las pone en la hoja ZEXI con las mismas fórmulas del Excel, solo en los días que traen.`;
    const actualiza = tablas.flatMap(l => ACTUALIZA[l.tipo].map(x => (tablas.length > 1 ? { pestana: x.pestana, datos: `${TABLAS_JEFA[l.tipo].archivo}: ${x.datos}` } : x)));
    const zona = crear('div', 'wip-rev-fecha');
    const marca = crear('label', 'wip-rev-check');
    const casilla = crear('input');
    casilla.type = 'checkbox'; casilla.id = 'cdRevNuevos'; casilla.checked = v.soloNuevos;
    casilla.addEventListener('change', () => { v.soloNuevos = casilla.checked; pintar(); porId('cdRevNuevos').focus(); });
    marca.append(casilla, 'Solo días que aún no tienen datos (no reemplazar lo guardado)');
    const delArchivo = crear('div', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo:'));
    const lista = crear('ul', 'cd-rev-conversion');
    for (const l of tablas) {
      const total = l.valor.reduce((a, b) => a + b, 0);
      const extras = [
        l.repetidas ? `${plural(l.repetidas, 'fila repetida no se toma', 'filas repetidas no se toman')} (como el BUSCARV, vale la primera)` : '',
        l.enCero ? `${plural(l.enCero, 'valor con texto cuenta', 'valores con texto cuentan')} 0, como en el Excel` : '',
        l.descartadas ? `no se usan ${plural(l.descartadas, 'fila', 'filas')} sin ${TABLAS_JEFA[l.tipo].semanal ? 'semana' : 'fecha'} o sin llave` : '',
      ].filter(Boolean);
      lista.append(crear('li', undefined, `${TABLAS_JEFA[l.tipo].archivo}: ${TABLAS_JEFA[l.tipo].semanal ? textoSemanas(diasDe(l)) : textoDias(diasDe(l))} · ${plural(l.dia.length, 'llave', 'llaves')} · ${hl(total)} ${TABLAS_JEFA[l.tipo].semanal ? 'de forecast' : 'Hl'}${extras.length ? ` · ${extras.join(' · ')}` : ''}.`));
    }
    delArchivo.append(lista);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    if (elegidas.some(x => x.dias.length)) {
      seleccion.append(crear('b', undefined, 'Se guarda: '), elegidas.map(({ l, dias }) => {
        const s = ya(l.tipo), nuevos = dias.filter(d => !s.has(d)).length, reemplazan = dias.length - nuevos;
        const unidad = TABLAS_JEFA[l.tipo].semanal ? ['semana', 'semanas'] as const : ['día', 'días'] as const;
        return `${TABLAS_JEFA[l.tipo].archivo} ${plural(dias.length, unidad[0], unidad[1])}${dias.length ? ` (${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')})` : ''}`;
      }).join(' · ') + '. Los demás días no se tocan.');
    } else {
      seleccion.dataset.tipo = 'aviso';
      seleccion.textContent = 'Con esta selección no se guarda nada: todos esos días ya tienen datos. Desmarca «Solo días que aún no tienen datos» para actualizarlos.';
    }
    zona.append(marca, delArchivo, seleccion);
    cuerpoDialogo.replaceChildren(bloqueFormato(nombres.join(', '), como, aviso, actualiza), zona);

    // En qué días del inventario se ve (el día que aún no tiene ZEXI se actualiza cuando se suba).
    const notas = crear('div', 'wip-rev-notas');
    const nota = (texto: string, tipo = '') => { const p = crear('p', 'wip-rev-nota', texto); if (tipo) p.dataset.tipo = tipo; notas.append(p); };
    const diarios = [...new Set(elegidas.filter(x => CAMPO_JEFA[x.l.tipo] && !TABLAS_JEFA[x.l.tipo].semanal).flatMap(x => x.dias))].sort((a, b) => a - b);
    const conInventario = diarios.filter(d => guardados.inventario.has(d)), sinInventario = diarios.filter(d => !guardados.inventario.has(d));
    if (conInventario.length) nota(`El inventario de ${conInventario.length === 1 ? 'ese día ya está' : 'esos días ya está'} guardado (${conInventario.map(fecha).join(', ')}): se actualiza al guardar.`);
    if (sinInventario.length) nota(`${sinInventario.map(fecha).join(', ')}: aún no tiene inventario (ZEXI). Estos datos se ponen en cuanto se suba ese día.`, 'aviso');
    const semanas = elegidas.find(x => x.l.tipo === 'frc_semanal');
    if (semanas?.dias.length) nota(`FRC W: se pone en todos los días de ${textoSemanas(semanas.dias)}, en los que ya tienen inventario y en los que se suban después.`);
    if (tablas.some(l => l.tipo === 'tms_plantas')) nota('TMS Plantas no cambia ninguna pestaña del inventario: la hoja ZEXI del Excel no usa esta tabla (el TMS de las plantas sale en 0). Se guarda y se ve en Carga de datos → Tránsitos.');
    if (notas.childElementCount) cuerpoDialogo.append(notas);
    const comparacion = tablaComparacion(elegidas);
    if (comparacion) {
      cuerpoDialogo.append(crear('p', 'wip-rev-nota', 'Compara con el Excel: «Con el archivo» es lo que mostrará la app. En rojo, lo que cambia frente a lo que muestra hoy.'), comparacion);
    }
    const hay = elegidas.filter(x => x.dias.length);
    botonGuardar.disabled = !hay.length;
    textoGuardar.textContent = hay.length ? `Guardar ${hay.map(x => TABLAS_JEFA[x.l.tipo].archivo).join(' y ')}` : 'No hay días para guardar';
  }
  elegirDias = () => ({ inventario: [], transitos: [], tablas: [], plantas: [], jefa: Object.fromEntries(tablas.map(l => [l.tipo, elegidos(l)])) });
  pintar();
  return abrirRevision();
}

function abrirRevision(): Promise<Eleccion | null> {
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

interface Parte { tipo: 'inventario' | 'plantas' | 'transitos' | 'transitos_tablas' | TipoComplemento | TipoTablaJefa; nombre: string; gzip: ArrayBuffer; dias: number[] }
/** Una parte por mes; si un mes pesa demasiado, se parte en dos (y así hasta que quepa). */
async function armarPartes(tipo: Parte['tipo'], dias: readonly number[], deDias: (dias: Set<number>) => ColumnasInventario | ColumnasTransitos | ColumnasTablasTransitos | ColumnasComplemento): Promise<Parte[]> {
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
  const prefijo = tipo === 'transitos' ? 'Tránsitos ' : tipo === 'transitos_tablas' ? 'Tablas de Tránsitos ' : tipo === 'plantas' ? 'Plantas ' : esTablaJefa(tipo) ? `${TABLAS_JEFA[tipo].archivo} ` : '';
  for (const [mes, lista] of porMes) await armar(`${prefijo}${mes === 'sin fecha' ? 'sin fecha' : nombreMes(mes)}`, lista);
  return partes;
}

/** Lo que se sube de cada formato, según lo elegido en la revisión. */
async function partesDe(l: LecturaFormato, dias: Eleccion): Promise<Parte[]> {
  if ('complemento' in l) {
    const columnas = columnasComplemento(l.formato, dias.foto!, l.complemento);
    return [{ tipo: l.formato, nombre: COMPLEMENTOS[l.formato].archivo, gzip: await comprimir(JSON.stringify(columnas)), dias: [dias.foto!] }];
  }
  if (l.formato === 'tablas_jefa') {
    const partes: Parte[] = [];
    for (const t of l.tablas) {
      const elegidos = dias.jefa?.[t.tipo] ?? [];
      if (elegidos.length) partes.push(...await armarPartes(t.tipo, elegidos, s => columnasTablaJefa(t, s)));
    }
    return partes;
  }
  if (l.formato === 'plantas') {
    const plantas = l.lectura;
    return armarPartes('plantas', dias.plantas, s => inventarioDeDias(plantas.columnas, s));
  }
  const lectura = l.lectura;
  return [
    ...await armarPartes('inventario', dias.inventario, s => inventarioDeDias(lectura.columnas, s)),
    ...(lectura.transitos ? await armarPartes('transitos', dias.transitos, s => transitosDeDias(lectura.transitos!.columnas, s)) : []),
    ...(lectura.tablas ? await armarPartes('transitos_tablas', dias.tablas, s => tablasDeDias(lectura.tablas!.columnas, s)) : []),
    ...(lectura.plantas ? await armarPartes('plantas', dias.plantas, s => inventarioDeDias(lectura.plantas!.columnas, s)) : []),
  ];
}

async function subir(archivo: File | undefined) {
  if (subiendo || !archivo) return;
  subiendo = true;
  pintarFormatos();
  let problema = '', listo = '', cancelado = false;
  const guardadas: string[] = [];
  try {
    avance(`Leyendo ${archivo.name}… 0 %`, '', 0);
    const guardadosP = diasGuardados();
    const referencias = guardadosP.then(g => referenciasPlantas(g.columnasPlantas, g.columnas));
    const [lectura, guardados] = await Promise.all([
      leerEnSegundoPlano(archivo, f => avance(`Leyendo ${archivo.name}… ${Math.round(f * 100)} %`, '', f), referencias),
      guardadosP,
    ]);
    const nombreLeido = lectura.formato === 'tablas_jefa' ? lectura.tablas.map(t => TABLAS_JEFA[t.tipo].archivo).join(', ') : nombreFormato(lectura.formato);
    const trae = (f: FormatoPedido) => (lectura.formato === 'tablas_jefa' ? lectura.tablas.some(t => t.tipo === f) : lectura.formato === f);
    const aviso = pedido && !trae(pedido) ? `Lo subiste con el botón de «${nombreFormato(pedido)}», pero este archivo es «${nombreLeido}»: se guarda como «${nombreLeido}». Si no es lo que querías, cancela.` : '';
    avance(`Revisa lo que se va a guardar de ${archivo.name} (${nombreLeido})…`);
    const dias = 'complemento' in lectura ? await revisarComplemento(archivo.name, lectura.formato, lectura.complemento, guardados.columnas, aviso)
      : lectura.formato === 'tablas_jefa' ? await revisarTablasJefa(archivo.name, lectura.tablas, guardados, aviso)
        : lectura.formato === 'plantas' ? await revisarPlantas(archivo.name, lectura.lectura, guardados.plantas, aviso, lectura.conversion)
          : await revisar(archivo.name, lectura.lectura, guardados, aviso);
    if (!dias) cancelado = true;
    else {
      avance('Preparando los datos…');
      const partes = await partesDe(lectura, dias);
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
      if (!problema) listo = `Se guardó ${archivo.name} como «${nombreLeido}».`;
    }
  } catch (error) {
    problema = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
  } finally {
    subiendo = false;
    pedido = null;
    entradaArchivo.value = '';
  }
  await refrescar();
  if (!cancelado) recargarVistas();
  if (problema) avance(`No se guardó ${archivo.name}: ${problema}`, 'error');
  else if (cancelado) avance(`No se guardó nada de ${archivo.name}: cancelaste la revisión.`, 'ok');
  else if (listo) avance(listo, 'ok');
}
entradaArchivo.addEventListener('change', () => void subir(entradaArchivo.files?.[0]));
// Si se abre el selector y se cierra sin elegir archivo, el próximo archivo no queda atado a ese botón.
entradaArchivo.addEventListener('cancel', () => { pedido = null; });

void refrescar();

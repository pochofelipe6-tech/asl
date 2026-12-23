// Productos bloqueados → «Cargar ZEXI»: el ZEXI de SAP de los CD («ZEXI dd.xlsx») que se sube solo para este módulo.
// Se lee en el mismo trabajador de Carga de datos y se calcula igual que allá (src/shared/formato-sap.ts: los HL de cada
// material con Base Datos y lo guardado de Service Level), pero se guarda aparte, en el tipo «bloqueados»: Inventario y
// los demás módulos no lo ven. En la página, sus días van encima de los del inventario general. Como allá, se quitan los
// SKU de marketplace (los que no están en la hoja Fuente de Base Datos); sin Base Datos no se carga. Y solo van los
// almacenes que lleva la hoja ZEXI del Excel (los que terminan en 01 o 28): el ZEXI completo trae también 4199, 4122…
import { almacenZexi } from '../shared/bloqueados';
import { diaDelNombre } from '../shared/fecha-nombre';
import { calcularZexiSap } from '../shared/formato-sap';
import type { FilaSap } from '../shared/formato-sap';
import type { LecturaFormato } from '../shared/formatos-lector';
import { inventarioDeDias } from '../shared/inventario';
import { diaDeIso } from '../shared/t1';
import { consultarEstados, fecha, pedirBaseDatos, pedirDatos, pedirPlantas, plural } from './inventario-comun';
import type { MensajeWorkerInventario, PedidoWorkerInventario } from './inventario-worker';

export interface ResultadoZexi { texto: string; tipo: 'ok' | 'aviso' | 'error' }

const dos = (n: number) => String(n).padStart(2, '0');
/** Hoy en la hora del navegador (Colombia), como día de Excel. */
const hoyLocal = () => { const d = new Date(); return diaDeIso(`${d.getFullYear()}-${dos(d.getMonth() + 1)}-${dos(d.getDate())}`); };

/** Lee el archivo en el trabajador de Carga de datos, como el botón «ZEXI y ZEXI Plantas (SAP)». */
function leerEnSegundoPlano(file: File, alAvance: (fraccion: number) => void): Promise<LecturaFormato> {
  return new Promise((resolver, rechazar) => {
    const trabajador = new Worker('/js/inventario-worker.js', { type: 'module' });
    const mandar = (m: PedidoWorkerInventario) => trabajador.postMessage(m);
    trabajador.onmessage = (e: MessageEvent<MensajeWorkerInventario>) => {
      if (e.data.avance !== undefined) { alAvance(e.data.avance); return; }
      trabajador.terminate();
      if (e.data.lectura) resolver(e.data.lectura); else rechazar(new Error(e.data.error || 'No se pudo leer el archivo.'));
    };
    trabajador.onerror = () => { trabajador.terminate(); rechazar(new Error('No se pudo leer el archivo. Verifica que sea el ZEXI de SAP y vuelve a intentar.')); };
    mandar({ referencias: null });
    mandar({ file, pedido: 'sap' });
  });
}

const comprimir = (texto: string) => new Response(new Blob([texto]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer();

/**
 * Lee, calcula, pide confirmación y guarda el ZEXI para Productos bloqueados. null: la sesión terminó (ya se mandó a
 * entrar de nuevo). Los errores salen como excepción con el mensaje para el usuario.
 */
export async function cargarZexi(file: File, alAvance: (texto: string) => void): Promise<ResultadoZexi | null> {
  alAvance(`Leyendo ${file.name}… 0 %`);
  // Mientras se lee el archivo se trae lo guardado con lo que se calculan los HL (como en Carga de datos).
  const fuentes = consultarEstados().then(async e => {
    const [guardado, plantas, baseDatos] = await Promise.all([
      e.inventario ? pedirDatos(e.inventario) : null,
      e.plantas ? pedirPlantas(e.plantas).catch(() => null) : null,
      e.baseDatos ? pedirBaseDatos(e.baseDatos).catch(() => null) : null,
    ]);
    // Sin Base Datos no se sabe qué SKU son de marketplace (los que no están en su hoja Fuente): no se carga nada.
    if (!baseDatos) throw new Error('no se pudo traer Base Datos (la hoja Fuente con los SKU que van), y sin ella no se pueden quitar los SKU de marketplace. Reintenta en un momento.');
    // Tránsitos, TMS y FRC no se usan en este módulo: sin sus tablas quedan en 0.
    return { guardado, plantas, baseDatos, tablas: null, zltic: null, jefa: {} };
  });
  fuentes.catch(() => undefined);
  const lectura = await leerEnSegundoPlano(file, f => alAvance(`Leyendo ${file.name}… ${Math.round(f * 100)} %`));
  if (lectura.formato === 'plantas_sap') throw new Error(`${file.name} es el ZEXI de las plantas; aquí va el de los CD («ZEXI dd»).`);
  if (lectura.formato !== 'sap') throw new Error(`${file.name} no es el ZEXI de SAP (Fecha, Material, Descripción, Ce., Alm., Libre Util, In control-cal, Bloqueado 1, Total General y UM).`);
  // Solo los almacenes que lleva la hoja ZEXI del Excel (los que terminan en 01 o 28), como el inventario de Service Level.
  const quitadas = lectura.sap.filas.filter(f => !almacenZexi(f.alm));
  const sap = { ...lectura.sap, filas: lectura.sap.filas.filter(f => almacenZexi(f.alm)) };
  if (!sap.filas.length) throw new Error(`${file.name} no trae almacenes que terminen en 01 o 28 (los de la hoja ZEXI).`);
  const almacenes = [...new Set(quitadas.map(f => f.alm))].sort();
  alAvance(`Calculando los HL de ${file.name}…`);
  // Un archivo de un solo día (o sin fecha) va en su fecha, o en la del nombre («ZEXI 23» → el 23), o en la de hoy.
  const fechas = [...new Set(sap.filas.map(f => f.fecha).filter((d): d is number => d !== null))].sort((a, b) => a - b);
  const dia = fechas[0] ?? diaDelNombre(file.name, hoyLocal()) ?? hoyLocal();
  const filas: FilaSap[] = fechas.length <= 1 ? sap.filas.map(f => ({ ...f, fecha: dia })) : sap.filas;
  const calculo = calcularZexiSap({ ...sap, filas }, await fuentes, dia);
  const dias = [...new Set(calculo.lectura.columnas.fecha)].sort((a, b) => a - b);
  if (!dias.length) throw new Error(`${file.name} no trae inventario de la Regional Norte.`);
  const columnas = inventarioDeDias(calculo.lectura.columnas, new Set(dias));
  const cuando = dias.length === 1 ? `del ${fecha(dias[0])}` : `del ${fecha(dias[0])} al ${fecha(dias.at(-1)!)}`;
  const enCero = calculo.nuevos.filter(n => !n.de).length;
  const avisos = [
    enCero ? `${plural(enCero, 'material no está', 'materiales no están')} en Base Datos y ${enCero === 1 ? 'queda' : 'quedan'} en 0 HL.` : '',
    quitadas.length ? `Se ${quitadas.length === 1 ? 'quita' : 'quitan'} ${plural(quitadas.length, 'fila', 'filas')} de almacenes que no van en la hoja ZEXI (solo van los que terminan en 01 o 28): ${almacenes.slice(0, 8).join(', ')}${almacenes.length > 8 ? '…' : ''}.` : '',
    calculo.sinFuente.length ? `Se ${calculo.sinFuente.length === 1 ? 'quita' : 'quitan'} ${plural(calculo.sinFuente.length, 'SKU de marketplace', 'SKU de marketplace')} (no están en la hoja Fuente de Base Datos), igual que en Service Level → Carga de datos.` : '',
  ].filter(Boolean);
  const pregunta = `¿Cargar ${file.name} en Productos bloqueados?\n\nInventario ${cuando}: ${plural(columnas.fecha.length, 'registro', 'registros')} de la Regional Norte.`
    + `\nSolo alimenta este módulo: Inventario y los demás módulos no cambian.${avisos.length ? `\n\n${avisos.join('\n')}` : ''}`;
  if (!confirm(pregunta)) return { texto: `No se cargó ${file.name}: cancelaste.`, tipo: 'aviso' };
  alAvance(`Guardando ${file.name}…`);
  const respuesta = await fetch('/api/inventario/cargar/bloqueados', {
    method: 'POST', body: await comprimir(JSON.stringify(columnas)),
    headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(file.name) },
  });
  if (respuesta.status === 401) { location.replace('/'); return null; }
  const cuerpo = await respuesta.json().catch(() => ({}));
  if (!respuesta.ok) throw new Error(cuerpo.error || 'No se pudo guardar el archivo. Reintenta.');
  return { texto: `Se cargó ${file.name} (inventario ${cuando}) solo para Productos bloqueados.`, tipo: 'ok' };
}

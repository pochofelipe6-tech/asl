// Carga de datos (Service level): aquí se suben los archivos que alimentan el módulo Inventario Regional Norte y los
// submódulos Tránsitos y Unidades (carga-vistas.ts). La página pide, cada uno con su botón (formatos-carga.ts), el
// inventario de SAP (columnas A a J de la hoja ZEXI: la app calcula las demás, formato-sap.ts) y las tablas que carga
// la jefa: ZLTIC, TMS CD y TMS Plantas a diario y FRC Semanal cada lunes. Base Datos (los maestros que busca la hoja
// ZEXI: base-datos.ts) ya está guardada y no se pide: si cambia, se sube con cualquier botón. Los demás formatos (1.1. Datos ZEXI, 2.1.
// Plantas, el reporte 3.1, 4. Tránsitos, Capacidades País, Inventario Fiscal y Preventa) no se piden, pero se
// reconocen y se guardan si se suben con cualquier botón. El archivo se lee en el navegador (inventario-worker), que reconoce su formato;
// una ventana muestra qué formato es y qué información se guarda, y se sube (el inventario, por partes, una por mes,
// para no pasar el límite de tamaño del servidor). Cada carga llena sus días; nada de lo guardado se borra.
import * as XLSX from 'xlsx';
import { porId } from './dom';
import { tomarPedidoSora } from './pedido-sora';
import { tomarSubida } from './subida-sora';
import { diaDeIso, isoDeDia } from '../shared/t1';
import { diaDelNombre } from '../shared/fecha-nombre';
import { CDS_PLANTA, calcularInventario, diasArmadosConSap, diasDelExcel, filasInventario, formaTransitosTms, inventarioDeDias, textoForma } from '../shared/inventario';
import type { ColumnasInventario, FilaInventario, LecturaInventario } from '../shared/inventario';
import { transitosDeDias } from '../shared/transitos';
import type { ColumnasTransitos } from '../shared/transitos';
import { tablasDeDias, tablasTransitos } from '../shared/transitos-tablas';
import type { ColumnasTablasTransitos } from '../shared/transitos-tablas';
import type { LecturaExcelInventario } from '../shared/inventario-excel';
import {
  ACTUALIZA, COMPLEMENTOS, FORMATOS, TABLAS_JEFA, TIPOS_TABLA_JEFA, aplicarComplementos, columnasComplemento, columnasTablaJefa, esTablaJefa,
  lunesDe, normal, semanaDeDia,
} from '../shared/formatos-carga';
import { hlTransito, transitosConCc } from '../shared/formato-transitos';
import type { ActualizaInventario, ColumnasComplemento, ComplementosGuardados, FormatoPedido, LecturaComplemento, LecturaTablaJefa, MaterialTransito, TipoComplemento, TipoTablaJefa } from '../shared/formatos-carga';
import type { LecturaFormato } from '../shared/formatos-lector';
import { referenciasPlantas } from '../shared/formato-plantas';
import type { ConversionPlantas, ReferenciasPlantas } from '../shared/formato-plantas';
import { calcularPlantasSap, calcularZexiSap, sinFuenteDe } from '../shared/formato-sap';
import type { CalculoPlantasSap, CalculoSap, FilaSap, LecturaSap, SinFuente } from '../shared/formato-sap';
import { COLUMNAS_ZEXI, textoZexi } from '../shared/zexi';
import { maestrosBaseDatos } from '../shared/base-datos';
import type { ColumnasBaseDatos, LecturaBaseDatos } from '../shared/base-datos';
import { catalogoFuente, conservarEnFuente, faltanEnFuente, problemasAlta, sugerirFuente } from '../shared/alta-fuente';
import type { AltaFuente, CatalogoFuente } from '../shared/alta-fuente';
import type { NuevoPendiente } from '../shared/sku-pendientes';
import { alGuardarBaseDatos, comprimir, subirAltasFuente } from './alta-base-datos';
import { borradorFuente, camposFuente, datosDeBorrador } from './formulario-fuente';
import type { BorradorFuente } from './formulario-fuente';
import { dejarParaDespues, marcaPendiente, pedirPendientes, pendienteDe, pendientesConocidos, quitarDePendientes } from './sku-pendientes';
import type { MensajeWorkerInventario, PedidoWorkerInventario } from './inventario-worker';
import { columnasViajes, columnasVttp, llaveViaje, mantenidosDeData, mantenidosQueNoCuenta, transitosDelDia, viajesPorDia, zlticSinViajes } from '../shared/viajes';
import type { ColumnasViajes, ColumnasVttp, FilaVttp, Viaje, ViajeDelDia } from '../shared/viajes';
import {
  SIN_CONEXION, cifra, consultarEstados, crear, fecha, fechaLarga, formatoMomento, hl, mesDeDia, nombreMes, pct, pedirBaseDatos, pedirComplementos, pedirDatos, pedirPlantas, pedirTablas, pedirTransitos,
  pedirViajes, plural, porTexto,
} from './inventario-comun';
import { recargarVistas, verFormato } from './carga-vistas';
import { mostrarTip, ocultarTip } from './inventario-ui';
import type { FilaTip } from './inventario-ui';
import type { CargaInventario, EstadosInventario } from './inventario-comun';

/** Cada parte que se sube debe quedar por debajo de esto (el servidor en línea acepta ~4,5 MB por envío). */
const MAX_PARTE = 3.5 * 1024 * 1024;

let carga: CargaInventario | null = null;
let cargaTransitos: CargaInventario | null = null;
let cargaTablas: CargaInventario | null = null;
let cargaPlantas: CargaInventario | null = null;
let cargaBase: CargaInventario | null = null;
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

type TipoAviso = '' | 'ok' | 'aviso' | 'error';
/** «a», «a y b», «a, b y c». */
const enLista = (xs: readonly string[]) => (xs.length > 1 ? `${xs.slice(0, -1).join(', ')} y ${xs.at(-1)}` : xs[0] ?? '');
function avance(texto: string, tipo: TipoAviso = '', fraccion?: number) {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progreso.classList.toggle('cd-medida', fraccion !== undefined);
  if (fraccion !== undefined) barra.style.setProperty('--cd-avance', `${Math.round(fraccion * 100)}%`);
  progresoTexto.textContent = texto;
}

// ---------- Lo guardado ----------

/**
 * Los formatos que pide la página, uno por tarjeta: el inventario de SAP (los dos archivos: el de los CD y el de las
 * plantas), el listado de tránsitos (ZLTIC) a diario y FRC Semanal cada semana.
 */
const PEDIDOS = FORMATOS.filter(f => f.pedido);

/** Dónde se ve cada formato pedido después de subirlo. */
const SE_MONTA: Partial<Record<FormatoPedido, string>> = {
  sap: 'Hoja ZEXI, Inventario y pestaña Plantas',
  plantas: 'Inventario · pestaña Plantas',
  zltic: 'Pestaña Tránsitos · Tránsito',
  tms_cd: 'Tránsitos · TMS CD',
  tms_plantas: 'Tránsitos · TMS Plantas',
  frc_semanal: 'Tránsitos · FRC Semanal',
  vttp: '4. Tránsitos · VTTP',
};

/**
 * Qué archivo se sube en cada tarjeta (se ve bajo su nombre). El plan TMS del correo es uno solo: llena TMS CD y TMS
 * Plantas a la vez, con el botón de cualquiera de las dos.
 */
const PLAN_TMS = 'Plan TMS del correo («TMS Shipment Plan T1 dd de <Mes>.xlsb», asunto «Programa de Carga Cerveza T1…»)';
const ARCHIVO_TARJETA: Partial<Record<FormatoPedido, { corto: string; largo: string }>> = {
  sap: { corto: 'ZEXI y ZEXI Plantas (SAP)', largo: '«ZEXI dd» y «ZEXI dd Plantas» de SAP' },
  zltic: { corto: 'Tran de SAP', largo: '«Tran dd» de SAP (listado de tránsitos)' },
  tms_cd: { corto: 'Plan TMS del correo · llena también TMS Plantas', largo: `${PLAN_TMS}. El mismo archivo llena TMS CD y TMS Plantas` },
  tms_plantas: { corto: 'Plan TMS del correo · llena también TMS CD', largo: `${PLAN_TMS}. El mismo archivo llena TMS CD y TMS Plantas` },
  vttp: { corto: 'VTTP de SAP', largo: 'VTTP de SAP con Entrega, Sec. y Transporte (lo que se pega en la hoja VTTP del «4. Tránsitos»). Da el transporte de cada viaje; no cambia los tránsitos' },
};

/** El nombre corto de cada tarjeta (los demás, el nombre del archivo). */
const NOMBRE_TARJETA: Partial<Record<FormatoPedido, string>> = { sap: 'Inventario SAP', plantas: 'Inventario Plantas', zltic: 'Tránsito', tms_cd: 'TMS CD', tms_plantas: 'TMS Plantas', vttp: 'VTTP' };

/** Ícono SVG decorativo. Los trazos son fijos del código, nunca datos de usuarios. */
function icono(trazos: string, clase: string, caja = '0 0 24 24'): SVGSVGElement {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', caja);
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('class', clase);
  svg.innerHTML = trazos;
  return svg;
}
/** La hoja (documento) de los íconos de archivo. */
const HOJA = '<path d="M13 5h16l9 9v26a3 3 0 0 1-3 3H13a3 3 0 0 1-3-3V8a3 3 0 0 1 3-3z"/><path d="M29 5v9h9"/>';
/** El dibujo de cada formato pedido (caja de 48). */
const DIBUJOS: Partial<Record<FormatoPedido, string>> = {
  plantas: '<path d="M5 41V21l10 6v-6l10 6v-6l10 6V8h6v33z"/><path d="M5 41h38M11 34h4M19 34h4M27 34h4"/>',
};
/**
 * Íconos a color de las tarjetas (caja de 48), con el estilo de los módulos de la app: caja, documentos, impresora y
 * camión con relleno degradado. «§» se cambia por un id propio de cada ícono para que sus degradados no choquen.
 */
const DOC_COLOR = '<path d="M11 4h17.5L37 12.5V41a3 3 0 0 1-3 3H11a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3z" fill="url(#§p)" stroke="#2b3447" stroke-width="2" stroke-linejoin="round"/><path d="M28.5 4.5v6a2 2 0 0 0 2 2h6" fill="#d3dae9" stroke="#2b3447" stroke-width="2" stroke-linejoin="round"/>';
const PAPEL = '<linearGradient id="§p" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#ffffff"/><stop offset="1" stop-color="#e2e8f4"/></linearGradient>';
const NARANJA = '<linearGradient id="§o" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#ffd166"/><stop offset="1" stop-color="#f59e0b"/></linearGradient>';
const AZUL = '<linearGradient id="§b" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#5b9bff"/><stop offset="1" stop-color="#1d4ed8"/></linearGradient>';
const SOMBRA = (rx: number) => `<ellipse cx="24" cy="45" rx="${rx}" ry="1.9" fill="#1b2a4a" opacity=".16"/>`;
const LINEAS = (d: string) => `<path d="${d}" fill="none" stroke="#8f9bb5" stroke-width="2.2" stroke-linecap="round"/>`;
const ICONOS_COLOR: Partial<Record<FormatoPedido, string>> = {
  // Caja de cartón (inventario).
  sap: `<defs><linearGradient id="§t" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#ffdc8f"/><stop offset="1" stop-color="#f7b23f"/></linearGradient><linearGradient id="§l" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fbae3c"/><stop offset="1" stop-color="#e8861a"/></linearGradient><linearGradient id="§r" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#e2881e"/><stop offset="1" stop-color="#c6690c"/></linearGradient></defs>${SOMBRA(16)}`
    + '<path d="M6 14 24 6l18 8-18 8z" fill="url(#§t)" stroke="#c06a0c" stroke-width=".9" stroke-linejoin="round"/>'
    + '<path d="M6 14l18 8v21L6 35z" fill="url(#§l)" stroke="#c06a0c" stroke-width=".9" stroke-linejoin="round"/>'
    + '<path d="M24 22l18-8v21l-18 8z" fill="url(#§r)" stroke="#c06a0c" stroke-width=".9" stroke-linejoin="round"/>'
    + '<path d="M13.2 10.8 16.8 9.2l18 8-3.6 1.6z" fill="#fde7b4"/><path d="M31.2 18.8l3.6-1.6v6l-3.6 1.6z" fill="#efb35c"/>'
    + '<path d="M28.5 34.9 38 30.7v5.2l-9.5 4.2z" fill="#fff"/><path d="M30 35.1v3.6M31.4 34.5v3.6M33.1 33.7v3.6M34.4 33.2v3.6M36.2 32.4v3.6" stroke="#3a3f4b" stroke-width=".8"/>',
  // Documento con monedas (Tránsito).
  zltic: `<defs>${PAPEL}${NARANJA}</defs>${SOMBRA(13)}${DOC_COLOR}<text x="22.5" y="23.5" text-anchor="middle" font-size="8" font-weight="900" fill="#263043" font-family="inherit">TRAN</text>${LINEAS('M13 29h12')}`
    + '<ellipse cx="34" cy="41.3" rx="7.5" ry="2.8" fill="#c9650c"/><path d="M26.5 38.5h15v2.8h-15z" fill="#e98410"/><ellipse cx="34" cy="38.5" rx="7.5" ry="2.8" fill="#ffb547"/>'
    + '<ellipse cx="34" cy="36" rx="7.5" ry="2.8" fill="#c9650c"/><path d="M26.5 33h15v3h-15z" fill="#e98410"/><ellipse cx="34" cy="33" rx="7.5" ry="2.8" fill="url(#§o)"/>',
  // Documento con reloj (TMS CD).
  tms_cd: `<defs>${PAPEL}${NARANJA}</defs>${SOMBRA(13)}${DOC_COLOR}${LINEAS('M13 15h10M13 21h14M13 27h9')}`
    + '<circle cx="33" cy="35" r="9" fill="url(#§o)" stroke="#2b3447" stroke-width="2"/><path d="M33 30.3V35h3.6" fill="none" stroke="#2b3447" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>',
  // Documento con lapicero (TMS Plantas).
  tms_plantas: `<defs>${PAPEL}${AZUL}</defs>${SOMBRA(13)}${DOC_COLOR}${LINEAS('M13 15h12M13 21h14M13 27h8')}`
    + '<g transform="rotate(40 31 25)"><rect x="28" y="10" width="7" height="21" rx="1.5" fill="url(#§b)" stroke="#1e2b4a" stroke-width="1.6"/><path d="M28 10h7v4h-7z" fill="#1e3a8a"/><path d="M28 31h7l-3.5 6z" fill="#f6d7a7" stroke="#1e2b4a" stroke-width="1.6" stroke-linejoin="round"/><path d="M30.4 34.6h2.2l-1.1 2.2z" fill="#1e2b4a"/></g>',
  // Impresora con visto (FRC Semanal).
  frc_semanal: `<defs><linearGradient id="§g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#5b6577"/><stop offset="1" stop-color="#262d3a"/></linearGradient>${NARANJA}</defs>${SOMBRA(16)}`
    + '<rect x="14" y="5" width="20" height="14" rx="1.5" fill="#fff" stroke="#2b3447" stroke-width="2"/><path d="M18 10h12M18 14h8" stroke="#9aa6bf" stroke-width="2" stroke-linecap="round"/>'
    + '<rect x="5" y="17" width="38" height="17" rx="4.5" fill="url(#§g)"/><rect x="8.5" y="19.5" width="31" height="3" rx="1.5" fill="#fff" opacity=".22"/><circle cx="37.5" cy="26" r="1.6" fill="#ffd166"/><rect x="11" y="28.5" width="26" height="3" rx="1.5" fill="#11151c"/>'
    + '<path d="M13 30.5h22V42a2 2 0 0 1-2 2H15a2 2 0 0 1-2-2z" fill="#fff" stroke="#2b3447" stroke-width="2" stroke-linejoin="round"/><path d="M17 35h10M17 39h6" stroke="#9aa6bf" stroke-width="2" stroke-linecap="round"/>'
    + '<circle cx="37" cy="37.5" r="7.5" fill="url(#§o)" stroke="#fff" stroke-width="2"/><path d="M33.8 37.6l2.2 2.2 4.2-4.4" fill="none" stroke="#fff" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>',
  // Camión (VTTP).
  vttp: `<defs>${AZUL}<linearGradient id="§c" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#3b82f6"/><stop offset="1" stop-color="#1e40af"/></linearGradient></defs>${SOMBRA(18)}`
    + '<path d="M2 17h6M1 22h7M3 27h5" stroke="#f59e0b" stroke-width="2.4" stroke-linecap="round"/>'
    + '<rect x="9" y="11" width="22" height="22" rx="2.5" fill="url(#§b)" stroke="#1e3a8a" stroke-width="1.6"/><rect x="12" y="14" width="16" height="3" rx="1.5" fill="#fff" opacity=".28"/>'
    + '<path d="M31 17h7.5a2 2 0 0 1 1.7 1l3.3 5.5a2 2 0 0 1 .3 1V33H31z" fill="url(#§c)" stroke="#1e3a8a" stroke-width="1.6" stroke-linejoin="round"/><path d="M33 19.5h5l2.8 4.8H33z" fill="#cfe3ff"/>'
    + '<rect x="8" y="31.5" width="36" height="3" rx="1.5" fill="#1e2b4a"/>'
    + '<circle cx="16" cy="35.5" r="4.6" fill="#1f2937" stroke="#fff" stroke-width="1.4"/><circle cx="16" cy="35.5" r="1.8" fill="#cbd5e1"/><circle cx="36" cy="35.5" r="4.6" fill="#1f2937" stroke="#fff" stroke-width="1.4"/><circle cx="36" cy="35.5" r="1.8" fill="#cbd5e1"/>',
};
let iconosColor = 0;
/** El ícono a color de un formato (o null si no tiene), con ids propios para sus degradados. */
function iconoColor(formato: FormatoPedido): SVGSVGElement | null {
  const dibujo = ICONOS_COLOR[formato];
  return dibujo ? icono(dibujo.split('§').join(`cdi${++iconosColor}`), 'cd-formato-icono', '0 0 48 48') : null;
}
/** La flecha en un círculo oscuro al final de los botones (diseño de la app). */
function flechaBoton(): HTMLElement {
  const s = crear('span', 'cd-flecha');
  s.setAttribute('aria-hidden', 'true');
  s.append(icono('<path d="m10 7 5 5-5 5"/>', 'cd-flecha-ico'));
  return s;
}
const ICO_HECHO = '<path d="M6.5 12.5l3.5 3.5 7.5-8"/>';
const ICO_PENDIENTE = '<circle cx="12" cy="12" r="7"/><path d="M12 8.5V12l2.5 1.5"/>';
const ICO_VER = '<path class="cd-ico-lleno" d="M1.5 12S5.3 5 12 5s10.5 7 10.5 7-3.8 7-10.5 7S1.5 12 1.5 12z"/><circle class="cd-ico-pupila" cx="12" cy="12" r="3.2"/>';
const ICO_SUBIR = '<path class="cd-ico-lleno" d="M7 19a4.6 4.6 0 0 1-.6-9.2 6 6 0 0 1 11.6 1.4A3.9 3.9 0 0 1 17.6 19z"/><path class="cd-ico-flecha" d="M12 17v-5.5M9.4 14 12 11.4l2.6 2.6"/>';

/**
 * Cada formato pedido como tarjeta: su dibujo, su nombre, la marca (✓ verde si ya se montó el de hoy; en FRC Semanal, el
 * de la semana, o si se subió esta semana, también desde el módulo Forecast al subir el cubo o el forecast; lista, queda
 * en amarillo como las demás) y su botón (Ver o Subir). Al pasar el mouse por la marca sale si se montó o no.
 */
function pintarFormatos() {
  const hoy = hoyLocal();
  listaFormatos.replaceChildren(...PEDIDOS.map(f => {
    const semanal = f.formato === 'frc_semanal';
    // Lo guardado de la tarjeta. La de Inventario SAP es la de los dos archivos de SAP: el de los CD (hoja ZEXI) y el
    // de las plantas; la de Tránsitos, ZLTIC, TMS CD y TMS Plantas (subidos sueltos o en la hoja Tránsitos del 1.1).
    // Queda lista cuando están todas sus partes.
    const partes: { etiqueta: string; que: string; c: CargaInventario | null; hoja?: number | null }[] = !estados ? []
      : f.formato === 'sap' ? [{ etiqueta: 'CD', que: 'el de los CD', c: estados.inventario }, { etiqueta: 'Plantas', que: 'el de las plantas', c: estados.plantas }]
        : f.formato === 'zltic' ? [{ etiqueta: '', que: '', c: estados.complementos.zltic, hoja: estados.transitos ? diaDeIso(estados.transitos.hasta) : null }]
          : f.formato === 'tms_cd' ? [{ etiqueta: '', que: '', c: estados.complementos.tms_cd, hoja: hojaTablas?.hasta.tms_cd ?? null }]
            : f.formato === 'tms_plantas' ? [{ etiqueta: '', que: '', c: estados.complementos.tms_plantas, hoja: hojaTablas?.hasta.tms_plantas ?? null }]
        : [{ etiqueta: '', que: '', c: f.formato === 'zexi' ? estados.inventario : f.formato === 'plantas' ? estados.plantas : f.formato === 'base_datos' ? estados.baseDatos : f.formato === 'vttp' ? estados.vttp : estados.complementos[f.formato] }];
    const cargas = partes.map(p => {
      const subida = p.c ? diaDeIso(p.c.hasta) : null, hoja = p.hoja ?? null;
      const hasta = subida === null ? hoja : hoja === null ? subida : Math.max(subida, hoja);
      const subidoEl = p.c ? hoyLocalDe(new Date(p.c.creado_en)) : null;
      const subidoHoy = subidoEl === hoy;
      // Diario: ya hay datos de hoy (o se subió hoy). Semanal: ya está el de esta semana (o se subió esta semana, también
      // desde el módulo Forecast, que lo guarda al subir el cubo o el forecast).
      const subidoEstaSemana = subidoEl !== null && lunesDe(subidoEl) >= lunesDe(hoy);
      const conLaSemana = hasta !== null && lunesDe(hasta) >= lunesDe(hoy);
      return { ...p, hasta, conLaSemana, listo: hasta !== null && (semanal ? conLaSemana || subidoEstaSemana : hasta >= hoy || subidoHoy) };
    });
    // FRC Semanal también está listo si la semana de hoy vino en la hoja Tránsitos del 1.1 (la app la usa igual).
    const enHoja = semanal && !!hojaTablas?.semanasFrc.has(semanaDeDia(hoy));
    const listo = (cargas.length > 0 && cargas.every(x => x.listo)) || enHoja;
    // Semanal lista porque se subió esta semana, aunque lo guardado aún no llegue a la semana de hoy.
    const soloSubido = semanal && listo && !enHoja && cargas.some(x => !x.conLaSemana);
    const faltan = cargas.length > 1 && cargas.some(x => x.listo) ? cargas.filter(x => !x.listo).map(x => x.que) : [];
    const li = crear('li', `cd-formato${semanal ? ' cd-formato-semanal' : ''}`);
    li.dataset.estado = !estados ? 'consultando' : listo ? 'ok' : 'falta';
    const monta = SE_MONTA[f.formato] ?? 'Inventario';
    const nombre = NOMBRE_TARJETA[f.formato] ?? f.archivo;
    const periodo = semanal ? `el de esta semana (semana ${semanaDeDia(hoy)})` : `el de hoy (${fecha(hoy)})`;
    const estado = !estados ? 'Consultando…' : soloSubido ? `Ya se subió esta semana (semana ${semanaDeDia(hoy)})` : listo ? `Ya se montó ${periodo}` : faltan.length ? `Falta montar ${enLista(faltan)} de hoy (${fecha(hoy)})` : `Falta montar ${periodo}`;
    const filas: FilaTip[] = [
      { nombre: 'Estado', valor: !estados ? 'Consultando…' : soloSubido ? '✓ Subido esta semana' : listo ? '✓ Montado' : faltan.length ? `Falta ${enLista(faltan)}` : 'Falta subir', color: listo ? '#16a34a' : '#9ca3af', fuerte: true },
      ...cargas.flatMap(({ etiqueta, c, hasta }) => {
        const de = etiqueta ? `${etiqueta} · ` : '';
        return [
          { nombre: `${de}${etiqueta ? 'guardado hasta' : 'Guardado hasta'}`, valor: hasta === null ? 'Nada aún' : semanal ? `Semana ${semanaDeDia(hasta)}` : fecha(hasta) },
          ...(c ? [
            { nombre: `${de}${etiqueta ? 'último archivo' : 'Último archivo'}`, valor: c.archivo },
            { nombre: `${de}${etiqueta ? 'subido' : 'Subido'}`, valor: `${formatoMomento.format(new Date(c.creado_en))}${c.usuario_nombre ? ` · ${c.usuario_nombre}` : ''}` },
          ] : []),
        ];
      }),
      ...(enHoja ? [{ nombre: 'En la hoja Tránsitos (1.1)', valor: `Semana ${semanaDeDia(hoy)}` }] : []),
      ...(ARCHIVO_TARJETA[f.formato] ? [{ nombre: 'Archivo que se sube', valor: ARCHIVO_TARJETA[f.formato]!.largo }] : []),
      { nombre: 'Se monta en', valor: monta },
    ];
    const marca = crear('span', 'cd-formato-marca');
    marca.append(icono(listo ? ICO_HECHO : ICO_PENDIENTE, 'cd-formato-marca-ico'));
    marca.tabIndex = 0;
    marca.setAttribute('role', 'img');
    marca.setAttribute('aria-label', `${nombre}: ${estado}. ${filas.slice(1).map(x => `${x.nombre}: ${x.valor}`).join('. ')}.`);
    const verTip = (x: number, y: number) => mostrarTip(`${nombre}: ${estado.charAt(0).toLowerCase()}${estado.slice(1)}`, filas, x, y);
    marca.addEventListener('pointerenter', e => verTip(e.clientX, e.clientY));
    marca.addEventListener('pointermove', e => verTip(e.clientX, e.clientY));
    marca.addEventListener('pointerleave', ocultarTip);
    marca.addEventListener('focus', () => { const r = marca.getBoundingClientRect(); verTip(r.left + r.width / 2, r.top); });
    marca.addEventListener('blur', ocultarTip);
    const subir = (clase: string, texto: string | null) => {
      const b = crear('button', clase);
      b.type = 'button';
      b.disabled = subiendo;
      b.dataset.escribe = ''; // Solo administradores (en modo consulta no se ve).
      b.append(icono(ICO_SUBIR, 'cd-formato-boton-ico'));
      if (texto) b.append(crear('span', 'cd-formato-texto', texto), flechaBoton());
      b.setAttribute('aria-label', `${listo ? 'Subir otro archivo' : 'Subir el archivo'} «${nombre}»`);
      b.title = f.formato === 'sap' ? 'Subir el inventario de SAP: el archivo de los CD y el de las plantas (puedes elegir los dos juntos)'
        : f.formato === 'tms_cd' || f.formato === 'tms_plantas' ? `Subir el plan TMS del correo («TMS Shipment Plan T1 dd de <Mes>.xlsb»): llena TMS CD y TMS Plantas a la vez${listo ? ' (otro día)' : ''}`
          : listo ? 'Subir otro archivo (otro día)' : `Subir «${nombre}»`;
      b.addEventListener('click', () => { pedido = f.formato; entradaArchivo.click(); });
      return b;
    };
    const botones = crear('div', 'cd-formato-botones');
    if (listo) {
      const ver = crear('button', 'cd-formato-boton cd-formato-ver');
      ver.type = 'button';
      ver.append(icono(ICO_VER, 'cd-formato-boton-ico'), crear('span', 'cd-formato-texto', 'Ver'), flechaBoton());
      ver.title = `Ver en: ${monta}`;
      ver.setAttribute('aria-label', `Ver «${nombre}» en ${monta}`);
      // Las plantas se ven en el Inventario (pestaña Plantas); lo demás, en las pestañas de esta página.
      ver.addEventListener('click', () => { if (f.formato === 'plantas') location.assign('/inventario#plantas'); else verFormato(f.formato); });
      botones.append(ver, subir('cd-formato-boton cd-formato-otro', null));
    } else botones.append(subir('cd-formato-boton cd-formato-subir', 'Subir'));
    const archivoTarjeta = ARCHIVO_TARJETA[f.formato];
    const recuadro = crear('span', 'cd-formato-recuadro');
    recuadro.append(iconoColor(f.formato) ?? icono(DIBUJOS[f.formato] ?? HOJA, 'cd-formato-dibujo', '0 0 48 48'));
    li.append(marca, recuadro, crear('strong', 'cd-formato-nombre', nombre),
      ...(archivoTarjeta ? [crear('small', 'cd-formato-archivo', archivoTarjeta.corto)] : []), botones);
    return li;
  }));
}
/**
 * Lo que trae la hoja Tránsitos guardada (vino con el 1.1), según la carga de la que salió: las semanas de FRC Semanal y
 * el último día de TMS CD y de TMS Plantas.
 */
let hojaTablas: { version: string; semanasFrc: Set<number>; hasta: { tms_cd: number | null; tms_plantas: number | null } } | null = null;
/** Lo lee (de la copia del navegador si no cambió nada) y vuelve a pintar las tarjetas. */
async function leerHojaTablas() {
  const c = estados?.tablas;
  if (!c || hojaTablas?.version === c.creado_en) return;
  try {
    const tablas = tablasTransitos(await pedirTablas(c));
    const filas = (nombre: string) => tablas.find(x => x.nombre === nombre)?.filas ?? [];
    const ultimo = (nombre: string) => filas(nombre).reduce<number | null>((m, f) => (f.fecha > 0 && (m === null || f.fecha > m) ? f.fecha : m), null);
    hojaTablas = {
      version: c.creado_en,
      semanasFrc: new Set(filas('FRC Semanal').map(f => Number(f.valores[0])).filter(Number.isFinite)),
      hasta: { tms_cd: ultimo('TMS CD'), tms_plantas: ultimo('TMS Plantas') },
    };
    pintarFormatos();
  } catch { /* Sin la hoja, las tarjetas dependen solo de lo subido. */ }
}

/** El día (de Excel) de una fecha y hora, en la hora del navegador. */
const hoyLocalDe = (d: Date) => diaDeIso(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`);

/**
 * Recordatorio del plan TMS del domingo: el TMS D+1 se llena solo los sábados, con el plan del domingo (como la jefa).
 * Sale el sábado, el domingo y el lunes mientras ese plan no esté guardado.
 */
let pedidoRecordatorio = 0;
async function pintarRecordatorio() {
  const caja = porId('cdRecordatorio');
  const hoy = hoyLocal();
  const sabado = hoy - (((hoy + 5) % 7) + 2) % 7, domingo = sabado + 1;
  const n = ++pedidoRecordatorio;
  let falta = !!estados && hoy - sabado <= 2;
  const plan = estados?.complementos.tms_cd;
  if (falta && estados && plan && diaDeIso(plan.hasta) >= domingo) {
    const g = await pedirComplementos(estados, ['tms_cd']).catch(() => null);
    if (g?.tms_cd) falta = !g.tms_cd.fecha.includes(domingo);
  }
  if (n !== pedidoRecordatorio) return;
  caja.textContent = !falta ? '' : hoy === sabado
    ? `Hoy es sábado: sube también el plan TMS del domingo ${fecha(domingo)}. Con él se llena el TMS D+1 del sábado, como en el Excel.`
    : `Falta el plan TMS del domingo ${fecha(domingo)}: súbelo para que se llene el TMS D+1 del sábado ${fecha(sabado)}.`;
  caja.hidden = !falta;
}

async function refrescar() {
  try {
    estados = await consultarEstados();
    ({ inventario: carga, transitos: cargaTransitos, tablas: cargaTablas, plantas: cargaPlantas, baseDatos: cargaBase } = estados);
    pintarFormatos();
    void pintarRecordatorio();
    void leerHojaTablas();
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

/** Días que ya tienen datos (para "solo días nuevos"), del inventario y de los tránsitos, y lo guardado (para calcular lo de SAP). */
interface Guardados {
  inventario: Set<number>; transitos: Set<number>; tablas: Set<number>; plantas: Set<number>;
  columnas: ColumnasInventario | null; columnasPlantas: ColumnasInventario | null; columnasTransitos: ColumnasTransitos | null; columnasTablas: ColumnasTablasTransitos | null;
  /** Base Datos guardada (si falla al traerla, el inventario de SAP se calcula con lo último guardado). */
  columnasBase: ColumnasBaseDatos | null;
}
/** Si «Base Datos» está guardada pero no se pudo traer: el inventario de SAP no se guarda así (saldría distinto al Excel). */
function sinBaseDatos(guardados: Guardados): string {
  return cargaBase && !guardados.columnasBase ? 'No se pudo traer «Base Datos» guardada y sin ella el inventario no sale como el Excel: no se guarda nada. Cancela y vuelve a subir el archivo.' : '';
}
async function diasGuardados(): Promise<Guardados> {
  const [inv, tr, tb, pl, bd] = await Promise.all([carga ? pedirDatos(carga) : null, cargaTransitos ? pedirTransitos(cargaTransitos) : null, cargaTablas ? pedirTablas(cargaTablas) : null, cargaPlantas ? pedirPlantas(cargaPlantas) : null,
    cargaBase ? pedirBaseDatos(cargaBase).catch(() => null) : null]);
  return {
    inventario: new Set(inv?.fecha ?? []), transitos: new Set(tr?.fecha ?? []), tablas: new Set(tb?.fecha ?? []), plantas: new Set(pl?.fecha ?? []),
    columnas: inv, columnasPlantas: pl, columnasTransitos: tr, columnasTablas: tb, columnasBase: bd,
  };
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
/**
 * Días que se guardan de cada tipo (jefa: de cada tabla de la jefa; FRC Semanal, los lunes de sus semanas). sap: el
 * inventario calculado con lo de SAP (de él se guardan los días de «inventario»).
 */
interface Eleccion {
  inventario: number[]; transitos: number[]; tablas: number[]; plantas: number[]; foto?: number; jefa?: Partial<Record<TipoTablaJefa, number[]>>; sap?: ColumnasInventario; base?: boolean;
  /** Base Datos con los productos de la guardada que el archivo no trae (si se eligió conservarlos). */
  baseColumnas?: ColumnasBaseDatos;
  /** El inventario de las plantas armado con lo de SAP (archivo «ZEXI Plantas») para el día elegido. */
  plantasSap?: ColumnasInventario;
  /** «4. Tránsitos Regional Norte»: guardar también su hoja Tránsitos como el ZLTIC del día elegido (foto). */
  zlticDelArchivo?: boolean;
  /** Viajes que se guardan: los del Tran de un día, o en el día 0 la lista de los que la jefa mantiene a mano. */
  viajes?: { dia: number; filas: Viaje[] }[];
  /** El VTTP de un día (entrega → transporte). */
  vttp?: { dia: number; filas: FilaVttp[] };
  /** Los Tránsitos (ZLTIC) de días ya guardados, armados otra vez sin los viajes mantenidos que el 3.1 ya no cuenta. */
  zlticRearmados?: { dia: number; valores: { clave: string; valor: number }[] }[];
  /** El mensaje de confirmación al terminar de guardar (qué se montó y de qué día) y el día que se muestra después. */
  confirmacion?: string; verDia?: number;
}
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
const hayQueGuardar = (d: Eleccion) => Boolean(d.base || d.inventario.length || d.transitos.length || d.tablas.length || d.plantas.length || d.foto !== undefined || Object.values(d.jefa ?? {}).some(x => x.length) || d.viajes?.length || d.vttp);

/** Los viajes guardados por día (0 = los que la jefa mantiene a mano); vacío si no hay o no se pudieron traer. */
async function viajesGuardados(): Promise<Map<number, Viaje[]>> {
  if (!estados?.viajes) return new Map();
  return viajesPorDia(await pedirViajes(estados.viajes).catch(() => null));
}
/** «6110402579 (03/11/2026, AV133617, 129,276 Hl)», por entrega. */
function textoViajes(viajes: readonly Viaje[]): string {
  const porEntrega = new Map<string, Viaje[]>();
  for (const v of viajes) porEntrega.set(v.entrega, [...(porEntrega.get(v.entrega) ?? []), v]);
  return [...porEntrega].map(([e, l]) => `${e} (${l[0].salida ? fecha(l[0].salida) : 'sin fecha'}, ${[...new Set(l.map(llaveViaje))].join(' + ')}, ${l.reduce((a, v) => a + v.hl, 0).toLocaleString('es-CO', { maximumFractionDigits: 3 })} Hl)`).join('; ');
}
const entregas = (viajes: readonly Viaje[]) => new Set(viajes.map(v => v.entrega)).size;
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

/** Lo que cambia en los viajes mantenidos a mano al subir un 3.1: los que ya no cuenta, la lista sin ellos y los Tránsitos que se rearman. */
interface AjusteMantenidos { dia: number; quitados: Viaje[]; lista: Viaje[]; zltic: { dia: number; valores: { clave: string; valor: number }[] }[] }
/**
 * Del 3.1 (su hoja Llave TSO, los tránsitos de cada llave en su último día): los viajes de la lista de mantenidos a mano
 * que ya no cuenta salen de la lista, y los Tránsitos ya guardados desde ese día que los sumaban se arman sin ellos (el
 * 28/12/2026, Montería quedaba con 186,6 HL de más). Así la lista no se queda vieja aunque no se suba el «4. Tránsitos».
 */
async function ajusteMantenidos(lectura: LecturaExcelInventario): Promise<AjusteMantenidos | null> {
  const c = lectura.columnas, dia = lectura.hasta;
  if (lectura.origen !== 'reporte' || !c.hojaTransitos || dia === null || !estados?.viajes) return null;
  const llaves = new Map<string, number>();
  c.fecha.forEach((d, i) => {
    const x = c.hojaTransitos![i];
    if (d === dia && x !== null) llaves.set(`${c.centros[c.centro[i]]}${c.materiales[c.material[i]].split('|')[0]}`.toUpperCase(), x);
  });
  if (!llaves.size) return null;
  const guardados = await viajesGuardados();
  const mant = guardados.get(0) ?? [];
  const fuera = mant.length ? mantenidosQueNoCuenta(dia, mant, llaves, guardados.get(dia) ?? null) : new Set<string>();
  if (!fuera.size) return null;
  const quedan = mant.filter(v => !fuera.has(v.entrega));
  // Cada carga trae al menos un viaje: si el 3.1 no cuenta ninguno, quedan sin fecha de salida, así ya no suman.
  const lista = quedan.length ? quedan : mant.map(v => ({ ...v, salida: null }));
  const zltic: AjusteMantenidos['zltic'] = [];
  const z = (await pedirComplementos(estados, ['zltic']).catch(() => ({} as ComplementosGuardados))).zltic;
  if (z) {
    for (const [d, tran] of [...guardados].sort((a, b) => a[0] - b[0])) {
      if (d < dia || !tran.length) continue;
      const guardado = z.fecha.flatMap((f, i) => (f === d ? [{ clave: z.clave[i], valor: z.valor[i] }] : []));
      const valores = zlticSinViajes(guardado, d, tran, mant, fuera);
      if (valores) zltic.push({ dia: d, valores });
    }
  }
  return { dia, quitados: mant.filter(v => fuera.has(v.entrega)), lista, zltic };
}
/** «8922240001 (salió el 20/11/2026, a AV39, 186,6 Hl)», por entrega. */
function textoQuitados(viajes: readonly Viaje[]): string {
  const porEntrega = new Map<string, Viaje[]>();
  for (const v of viajes) porEntrega.set(v.entrega, [...(porEntrega.get(v.entrega) ?? []), v]);
  return [...porEntrega].map(([e, l]) => `${e} (${l[0].salida ? `salió el ${fecha(l[0].salida)}, ` : ''}a ${[...new Set(l.map(v => v.cdDest))].join(' y ')}, ${hl(l.reduce((a, v) => a + v.hl, 0))} Hl)`).join('; ');
}

async function revisar(nombre: string, lectura: LecturaExcelInventario, guardadosTodos: Guardados, aviso: string): Promise<Eleccion | null> {
  const ajuste = await ajusteMantenidos(lectura).catch(() => null);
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
  // Los días que la app armó con el ZEXI de SAP se reemplazan con los de este Excel aunque esté marcado «solo nuevos»:
  // así quedan con los números de la jefa tal cual (Tránsitos y TMS enteros o con decimales, como ella los pegó, la
  // capacidad de su hoja Ocupación y su segunda tabla).
  const g = guardadosTodos.columnas;
  const deSap = g ? diasArmadosConSap(g) : new Set<number>();
  // El último día del archivo, si ya está guardado y ninguna fila suya vino de un Excel de la jefa, también es de SAP
  // (aunque no se pueda saber por las marcas: p. ej. si aún no hay ningún día guardado desde su Excel).
  const hasta = todos[0];
  if (g && hasta !== undefined && guardados.has(hasta) && !diasDelExcel(g).has(hasta)) deSap.add(hasta);
  // Lo que hizo la jefa en su Excel, para decirlo antes de guardar: cómo pegó los Tránsitos y el TMS de cada día (en
  // entero o con decimales) y qué capacidades cambió contra las guardadas. La app guarda sus números tal cual.
  const porDia = new Map<number, FilaInventario[]>();
  for (const f of filas) { let l = porDia.get(f.fecha); if (!l) porDia.set(f.fecha, l = []); l.push(f); }
  const formas = new Map<number, ReturnType<typeof formaTransitosTms>>();
  const formaDe = (d: number) => { let x = formas.get(d); if (!x) formas.set(d, x = formaTransitosTms(porDia.get(d) ?? [])); return x; };
  const capGuardada = new Map<string, { dia: number; cap: number }>();
  if (g) g.fecha.forEach((d, i) => { const cd = g.cds[g.cd[i]]; const x = capGuardada.get(cd); if (!x || d >= x.dia) capGuardada.set(cd, { dia: d, cap: g.capacidad[i] }); });
  const cambiosCapacidad = lectura.capacidades.filter(c => c.origen === 'hoja')
    .map(c => ({ cd: c.cd, nueva: c.capacidad, antes: capGuardada.get(c.cd)?.cap }))
    .filter((c): c is { cd: string; nueva: number; antes: number } => c.antes !== undefined && Math.abs(c.antes - c.nueva) > 0.5);
  const elegidos = () => todos.filter(d => d >= v.desde && d <= v.hasta && (!v.soloNuevos || !guardados.has(d) || deSap.has(d)));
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
    marca.append(casilla, 'Solo días que aún no tienen datos (no reemplazar lo guardado; los días que la app armó con SAP sí se reemplazan, para que queden como este Excel)');

    const delArchivo = crear('p', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo: '), `inventario del ${fecha(todos.at(-1)!)} al ${fecha(todos[0])} · ${plural(todos.length, 'día', 'días')} · ${plural(lectura.filas, 'registro', 'registros')} de la Regional Norte en ${plural(cdsArchivo.length, 'CD', 'CD')}`
      + (tr ? `; tránsitos del ${fecha(todosTr.at(-1)!)} al ${fecha(todosTr[0])} · ${plural(todosTr.length, 'día', 'días')} · ${plural(tr.filas, 'registro', 'registros')}` : '')
      + (tb ? `; ${plural(tb.tablas.length, 'tabla', 'tablas')} más de la hoja Tránsitos (${tb.tablas.map(t => t.nombre).join(', ')})` : '')
      + (pl ? `; plantas del ${fecha(todosPl.at(-1)!)} al ${fecha(todosPl[0])} · ${plural(pl.filas, 'registro', 'registros')} (${pl.columnas.cds.join(', ')})` : '') + '.');
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    const parte = (que: string, lista: readonly number[], ya: ReadonlySet<number>, registros: number, armados: ReadonlySet<number> = new Set()) => {
      const nuevos = lista.filter(d => !ya.has(d)).length, sap = lista.filter(d => ya.has(d) && armados.has(d)).length, reemplazan = lista.length - nuevos - sap;
      return `${que}: ${plural(lista.length, 'día', 'días')} (${plural(registros, 'registro', 'registros')}${lista.length ? `; ${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', sap ? plural(sap, 'reemplaza lo que la app armó con SAP', 'reemplazan lo que la app armó con SAP') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')}` : ''})`;
    };
    if (dias.length || diasTr.length || diasTb.length || diasPl.length) {
      seleccion.append(crear('b', undefined, 'Se guarda: '), [parte('inventario', dias, guardados, registrosDe(dias), deSap), tr ? parte('tránsitos', diasTr, guardadosTodos.transitos, registrosTrDe(diasTr)) : '', tb ? `tablas de la hoja Tránsitos: ${plural(registrosTbDe(diasTb), 'fila', 'filas')}` : '', pl ? parte('plantas', diasPl, guardadosTodos.plantas, registrosPlDe(diasPl)) : ''].filter(Boolean).join(' · ') + '. Los demás días no se tocan.');
    } else {
      seleccion.dataset.tipo = 'aviso';
      seleccion.textContent = v.soloNuevos ? 'Con esta selección no se guarda nada: todos esos días ya tienen datos. Desmarca «Solo días que aún no tienen datos» para actualizarlos.' : 'Con esta selección no se guarda ningún día.';
    }
    zona.append(rango, marca, delArchivo, seleccion);
    // Lo que hizo la jefa: cómo pegó los Tránsitos y el TMS de los días que se guardan y las capacidades que cambió.
    if (dias.length) {
      const deteccion = crear('p', 'wip-rev-rango cd-rev-jefa');
      const cuales = dias.slice(0, 5).map(d => { const x = formaDe(d); return `el ${fecha(d)}, los Tránsitos ${textoForma(x.transitos)} y el TMS ${textoForma(x.tms)}`; });
      const capacidades = cambiosCapacidad.map(c => `${c.cd} (de ${cifra(c.antes)} a ${cifra(c.nueva)})`);
      deteccion.append(crear('b', undefined, 'Lo que trae este Excel: '),
        `${cuales.join('; ')}${dias.length > 5 ? `; y ${plural(dias.length - 5, 'día más', 'días más')}` : ''}. La app guarda esos números tal cual, así queda igual al Excel.`
        + (capacidades.length ? ` Cambia la capacidad de ${capacidades.join(', ')} (del archivo Capacidades País): la app toma la nueva, también para los días que se armen después con SAP.` : ''));
      zona.append(deteccion);
    }
    cuerpoDialogo.append(zona);

    if (dias.length) {
      const campo = crear('label', 't1-campo');
      const elegir = crear('select');
      elegir.id = 'cdRevVer';
      for (const d of dias) { const o = crear('option', undefined, `${fechaLarga(d)}${!guardados.has(d) ? ' · nuevo' : deSap.has(d) ? ' · reemplaza lo armado con SAP' : ' · reemplaza'}`); o.value = String(d); elegir.append(o); }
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
    // Fechas que Excel volteó al pegarlas (día y mes cambiados: 08/12 quedó como 12/08): se guardan corregidas.
    const volteadas = [...(tr?.corregidas ? [`Tránsito ${tr.corregidas}`] : []), ...(tb?.tablas ?? []).filter(t => t.corregidas).map(t => `${t.nombre} ${t.corregidas}`)];
    if (volteadas.length) nota(`Hoja Tránsitos: se corrigieron fechas con el día y el mes volteados al pegarlas en Excel (por ejemplo, 08/12 había quedado como 12/08): ${volteadas.join(', ')}. Se guardan con su fecha correcta.`);
    if (ajuste) nota(`Viajes mantenidos a mano: este 3.1 ya no cuenta ${ajuste.quitados.length && new Set(ajuste.quitados.map(v => v.entrega)).size === 1 ? 'el viaje' : 'los viajes'} ${textoQuitados(ajuste.quitados)} en sus tránsitos del ${fecha(ajuste.dia)}. Se ${new Set(ajuste.quitados.map(v => v.entrega)).size === 1 ? 'quita' : 'quitan'} de la lista guardada${ajuste.zltic.length ? ` y se ${ajuste.zltic.length === 1 ? 'vuelve a armar el Tránsito' : 'vuelven a armar los Tránsitos'} del ${enLista(ajuste.zltic.map(x => fecha(x.dia)))} sin ${new Set(ajuste.quitados.map(v => v.entrega)).size === 1 ? 'él' : 'ellos'}` : ''}.`);
    if (lectura.vacios || lectura.otrasRegionales) nota(`No se guardan ${[lectura.vacios ? plural(lectura.vacios, 'fila vacía', 'filas vacías') : '', lectura.otrasRegionales ? plural(lectura.otrasRegionales, 'registro de otras regionales', 'registros de otras regionales') : ''].filter(Boolean).join(' ni ')} de la ${lectura.origen === 'zexi' ? 'hoja ZEXI' : 'tabla dinámica'}.`);
    cuerpoDialogo.append(notas);

    botonGuardar.disabled = !dias.length && !diasTr.length && !diasTb.length && !diasPl.length && !ajuste;
    textoGuardar.textContent = !dias.length && !diasTr.length && !diasTb.length && !diasPl.length ? (ajuste ? 'Guardar la lista de viajes mantenidos' : 'No hay días para guardar')
      : tr ? `Guardar ${[dias.length ? plural(dias.length, 'día de inventario', 'días de inventario') : '', diasTr.length ? plural(diasTr.length, 'día de tránsitos', 'días de tránsitos') : ''].filter(Boolean).join(' y ')}`
        : dias.length === 1 ? `Guardar el ${fecha(dias[0])}` : `Guardar ${plural(dias.length, 'día', 'días')}`;
  }

  elegirDias = () => ({
    inventario: elegidos(), transitos: elegidosTr(), tablas: elegidosTb(), plantas: elegidosPl(),
    ...(ajuste ? { viajes: [{ dia: 0, filas: ajuste.lista }], zlticRearmados: ajuste.zltic } : {}),
  });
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
async function revisarComplemento(nombre: string, tipo: TipoComplemento, lectura: LecturaComplemento, inventario: ColumnasInventario | null, aviso: string, hojas4: { data?: Viaje[]; vttp?: FilaVttp[] } = {}): Promise<Eleccion | null> {
  const c = COMPLEMENTOS[tipo];
  // Del «4. Tránsitos»: los viajes de su hoja DATA que no están en el Tran de ese día son los que ella mantiene a mano.
  const guardadosViajes = hojas4.data?.length ? await viajesGuardados() : new Map<number, Viaje[]>();
  const mantenidosDelDia = (dia: number) => { const tran = guardadosViajes.get(dia); return tran?.length && hojas4.data ? mantenidosDeData(hojas4.data, tran) : null; };
  const ultimoDia = carga?.hasta && carga.hasta >= '1900-01-01' ? diaDeIso(carga.hasta) : diaDeIso(new Date().toISOString().slice(0, 10));
  // Los tránsitos convertidos de la hoja DATA traen su fecha: valen desde ese día.
  const diaArchivo = lectura.conversion && lectura.fechaArchivo !== null ? lectura.fechaArchivo : null;
  const v = { dia: diaArchivo ?? ultimoDia, zltic: true };
  // El «4. Tránsitos» de la jefa: su hoja Tránsitos es el mismo bloque ZLTIC que ella pega en el 1.1, con los viajes que
  // suma aparte porque siguen activos para ella (VTTP), aunque el Tran de SAP ya no los traiga (el 10/12/2026, AV13 + 3617
  // con el viaje 6110402579 del 03/11). Se puede guardar también como el ZLTIC de ese día.
  const comoZltic = tipo === 'transitos_llave' && !lectura.conversion;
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
    if (comoZltic) {
      const marca = crear('label', 'wip-rev-check');
      const casilla = crear('input');
      casilla.type = 'checkbox'; casilla.id = 'cdRevZltic'; casilla.checked = v.zltic;
      casilla.addEventListener('change', () => { v.zltic = casilla.checked; pintar(); porId('cdRevZltic').focus(); });
      marca.append(casilla, `Usar también como el Tránsito del ${fecha(v.dia)} (Tránsitos de la hoja ZEXI), igual que en el 1.1, con los viajes que se suman a mano. Si después subes el Tran de ese día, se cambia por el del Tran.`);
      zona.append(marca);
      if (v.zltic) seleccion.append(` También el Tránsito del ${fecha(v.dia)}: ${plural(zlticDeTransitos(lectura, v.dia).clave.length, 'llave', 'llaves')}.`);
    }
    if (hojas4.data?.length) {
      const mant = mantenidosDelDia(v.dia);
      const nota = crear('p', 'wip-rev-nota');
      if (mant === null) {
        nota.dataset.tipo = 'aviso';
        nota.textContent = `Hoja DATA: ${plural(entregas(hojas4.data), 'viaje', 'viajes')}. No está guardado el Tran del ${fecha(v.dia)} viaje por viaje, así que no se sabe cuáles se mantienen a mano: sube primero el Tran de ese día (tarjeta Tránsito) y después este archivo.`;
      } else if (!mant.length) nota.textContent = `Hoja DATA: todos sus viajes salen en el Tran del ${fecha(v.dia)}; no hay ninguno mantenido a mano. La lista guardada no cambia.`;
      else {
        const suman = mant.filter(x => transitosDelDia(v.dia, [], [x]).viajes[0]?.estado === 'mantenido');
        nota.textContent = `Hoja DATA: ${plural(entregas(mant), 'viaje no sale', 'viajes no salen')} en el Tran del ${fecha(v.dia)} y ${entregas(mant) === 1 ? 'se mantiene' : 'se mantienen'} a mano. Se guarda como la lista de viajes que se mantienen (reemplaza la anterior): cada Tran que subas después les suma ${suman.length ? `los del mes del día o del anterior (hoy: ${textoViajes(suman)})` : 'los del mes del día o del anterior (hoy ninguno)'}.`;
        seleccion.append(` También la lista de ${plural(entregas(mant), 'viaje mantenido', 'viajes mantenidos')} a mano.`);
      }
      zona.append(nota);
    }
    if (hojas4.vttp?.length) {
      zona.append(crear('p', 'wip-rev-nota', `Hoja VTTP: ${plural(hojas4.vttp.length, 'entrega', 'entregas')} con su transporte. Se guarda como el VTTP del ${fecha(v.dia)} (da el Load de cada viaje en Carga de datos → 4. Tránsitos; no cambia los tránsitos).`));
      seleccion.append(` También el VTTP del ${fecha(v.dia)}.`);
    }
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
  elegirDias = () => {
    const mant = mantenidosDelDia(v.dia);
    return {
      inventario: [], transitos: [], tablas: [], plantas: [], foto: v.dia, zlticDelArchivo: comoZltic && v.zltic,
      viajes: mant?.length ? [{ dia: 0, filas: mant }] : undefined,
      vttp: hojas4.vttp?.length ? { dia: v.dia, filas: hojas4.vttp } : undefined,
    };
  };
  pintar();
  return abrirRevision();
}

/** El VTTP de SAP (Entrega, Sec., Transporte): de qué día es y cómo cruza con los viajes guardados de ese día. */
async function revisarVttp(nombre: string, filas: readonly FilaVttp[], aviso: string): Promise<Eleccion | null> {
  const guardadosViajes = await viajesGuardados();
  const delNombre = diaDelNombre(nombre, hoyLocal());
  const v = { dia: delNombre ?? hoyLocal() };
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;
  const porEntrega = new Set(filas.map(f => f.entrega));
  function pintar() {
    const zona = crear('div', 'wip-rev-fecha');
    zona.append(campoFecha('cdRevDiaVttp', 'Día del VTTP', v.dia, dia => { v.dia = dia; pintar(); }), notaFecha(null, delNombre, v.dia, 'El VTTP', ''));
    const lista = crear('ul', 'cd-rev-conversion');
    lista.append(crear('li', undefined, `${plural(filas.length, 'entrega', 'entregas')} con su transporte (${plural(new Set(filas.map(f => f.transporte)).size, 'transporte', 'transportes')}).`));
    const tran = guardadosViajes.get(v.dia);
    if (tran?.length) {
      const con = new Set(tran.filter(x => porEntrega.has(x.entrega)).map(x => x.entrega)).size, total = entregas(tran);
      lista.append(crear('li', undefined, `Del Tran del ${fecha(v.dia)}: ${cifra(con)} de ${plural(total, 'viaje tiene', 'viajes tienen')} transporte en este VTTP${total > con ? ` (${cifra(total - con)} sin transporte aún)` : ''}.`));
    } else {
      const x = crear('li', undefined, `Aún no hay Tran del ${fecha(v.dia)} guardado viaje por viaje: el VTTP se guarda igual y se cruza cuando lo subas.`);
      x.dataset.tipo = 'aviso';
      lista.append(x);
    }
    const mant = guardadosViajes.get(0) ?? [];
    if (mant.length) lista.append(crear('li', undefined, `De los ${plural(entregas(mant), 'viaje mantenido', 'viajes mantenidos')} a mano, ${cifra(new Set(mant.filter(x => porEntrega.has(x.entrega)).map(x => x.entrega)).size)} ${'están'} en este VTTP.`));
    const delArchivo = crear('div', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo:'), lista);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    seleccion.append(crear('b', undefined, 'Se guarda: '), `el VTTP del ${fecha(v.dia)} (si ese día ya tenía uno, se cambia por este).`);
    zona.append(delArchivo, seleccion);
    cuerpoDialogo.replaceChildren(bloqueFormato('VTTP (SAP)', 'Se toman las columnas Entrega, Sec. y Transporte, como se pegan en la hoja VTTP del «4. Tránsitos». Con ellas la app pone el transporte (Load) de cada viaje. El VTTP trae las entregas que se buscaron en SAP, no dice si un viaje sigue activo: no cambia lo que suma en tránsitos.', aviso, ACTUALIZA.vttp), zona);
    botonGuardar.disabled = false;
    textoGuardar.textContent = `Guardar el VTTP del ${fecha(v.dia)}`;
  }
  elegirDias = () => ({ inventario: [], transitos: [], tablas: [], plantas: [], vttp: { dia: v.dia, filas: [...filas] }, confirmacion: `Listo: se montó el VTTP del ${fechaLarga(v.dia)}. Se ve en Carga de datos → 4. Tránsitos.` });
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
async function revisarTablasJefa(nombre: string, tablas: readonly LecturaTablaJefa[], guardados: Guardados, aviso: string, datosRegional?: readonly (readonly unknown[])[], viajesTran?: readonly Viaje[]): Promise<Eleccion | null> {
  const jefaGuardadas: ComplementosGuardados = estados ? await pedirComplementos(estados, TIPOS_TABLA_JEFA) : {};
  const ya = (t: TipoTablaJefa) => new Set(jefaGuardadas[t]?.fecha ?? []);
  const diasDe = (l: LecturaTablaJefa) => [...new Set(l.dia)].sort((a, b) => a - b);
  const v = { soloNuevos: false };
  // El ZLTIC del listado de SAP (archivo «Tran») no trae su día: se elige (por defecto, el del encabezado o hoy).
  const listados = tablas.filter(l => l.listado);
  // Las llaves y HL de cada listado tal como salieron de la conversión (antes de sumar los viajes mantenidos o de
  // cambiar el CC de un material registrado en esta revisión).
  const listadoOriginal = new Map(listados.map(l => [l, { clave: [...l.clave], valor: [...l.valor] }]));
  const fechaListado = listados[0]?.listado?.fechaListado ?? null;
  const listadoDelNombre = fechaListado === null ? diaDelNombre(nombre, hoyLocal()) : null;
  const diaListado = { dia: fechaListado ?? listadoDelNombre ?? hoyLocal() };
  // TMS CD y TMS Plantas del plan TMS del correo: todas sus filas van con la fecha del plan (la de su primera fila PT,
  // como hace la jefa); se puede elegir otra.
  const planes = tablas.filter(l => l.plan);
  const plan = planes[0]?.plan ?? null;
  const planDelNombre = plan ? diaDelNombre(nombre, hoyLocal()) : null;
  const diaPlan = { dia: plan?.fechaPlan ?? planDelNombre ?? hoyLocal() };
  // El HL del plan se guarda siempre con todos sus decimales: es el valor real. Los días que la jefa pega la tabla
  // dinámica redondeada (desde otra ventana de Excel con «Coincidir con formato de destino», videos del 09/12/2026) no
  // se pueden reconocer desde el plan, que es igual esos días.
  // El Tran de SAP viaje por viaje: se guarda (Carga de datos → 4. Tránsitos) y al ZLTIC se le suman los viajes que la
  // jefa mantiene a mano y este Tran ya no trae, si salieron en el mes del día o en el anterior (como su tabla dinámica).
  const tranSap = viajesTran?.length ? listados.find(l => l.tipo === 'zltic' && l.listado?.origen === 'sap') ?? null : null;
  const mantenidos = tranSap ? (await viajesGuardados()).get(0) ?? [] : [];
  const delTran = tranSap ? { clave: [...tranSap.clave], valor: [...tranSap.valor] } : null;
  // Los viajes del Tran con su HL (cambia si se registra en Base Datos el CC de un material que no estaba).
  let viajes = viajesTran ?? [];
  let sumados: ViajeDelDia[] = [], noSuman: ViajeDelDia[] = [];
  const ponerMantenidos = () => {
    if (!tranSap || !delTran || !viajes.length) return;
    const t = transitosDelDia(diaListado.dia, viajes, mantenidos);
    sumados = t.viajes.filter(x => x.estado === 'mantenido');
    noSuman = t.viajes.filter(x => x.estado === 'fuera');
    const m = new Map(delTran.clave.map((k, i) => [k, delTran.valor[i]]));
    for (const x of sumados) m.set(llaveViaje(x), (m.get(llaveViaje(x)) ?? 0) + x.hl);
    const orden = [...m].sort((a, b) => b[1] - a[1]);
    tranSap.clave = orden.map(x => x[0]); tranSap.valor = orden.map(x => x[1]); tranSap.dia = orden.map(() => diaListado.dia);
  };
  const ponerDia = () => { for (const l of listados) l.dia.fill(diaListado.dia); for (const l of planes) l.dia.fill(diaPlan.dia); ponerMantenidos(); };
  ponerDia();
  /**
   * Con Base Datos nueva (se registró un material en esta revisión): los materiales que ahora tienen su CC en Base Datos
   * se vuelven a pasar a HL con él (transitosConCc), en las llaves del ZLTIC y en sus viajes.
   */
  const ponerCcNuevo = () => {
    const m = maestrosBaseDatos(guardados.columnasBase);
    const ccDe = (material: string) => m?.material.get(normal(material))?.cc ?? null;
    const cambiados = new Map<string, number>();
    for (const l of listados) {
      const o = listadoOriginal.get(l)!;
      const r = transitosConCc(o.clave, o.valor, l.listado?.materiales ?? [], ccDe);
      for (const [material, cc] of r.cambiados) cambiados.set(material, cc);
      if (l === tranSap && delTran) delTran.valor = r.valor;
      else l.valor = r.valor;
    }
    viajes = (viajesTran ?? []).map(x => { const cc = cambiados.get(x.material); return cc ? { ...x, hl: hlTransito(x.cantidad, x.um, cc) } : x; });
    comparaciones.clear();
    ponerMantenidos();
  };
  // Los materiales del listado que no están en la hoja Fuente de Base Datos, para registrarlos (seccionSinFuente).
  const altas = altasNuevas();
  const hlMaterial = (x: MaterialTransito) => x.llaves.reduce((t, [, , h]) => t + h, 0);
  const textoHl = (n: number) => n.toLocaleString('es-CO', { maximumFractionDigits: 3 });
  const sinFuenteTransitos = (base: ColumnasBaseDatos): ProductoSinFuente[] => {
    const m = maestrosBaseDatos(base);
    const porMaterial = new Map<string, MaterialTransito>();
    for (const x of listados.flatMap(l => l.listado?.materiales ?? [])) if (!m?.material.has(normal(x.material)) && !porMaterial.has(x.material)) porMaterial.set(x.material, x);
    return [...porMaterial.values()].sort((a, b) => b.filas - a.filas || a.material.localeCompare(b.material)).map(x => ({
      material: x.material, descripcion: x.descripcion, filas: x.filas,
      detalle: `${x.cc ? `CC ${cifra(x.cc)} ${x.deCc === 'descripcion' ? 'de la descripción' : 'de lo ya guardado'}` : 'sin CC'} · ${textoHl(hlMaterial(x))} Hl`,
    }));
  };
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
    const como = plan
      ? 'Se toma la hoja Data TMS del plan de cargue del día (correo «Programa de Carga Cerveza T1 …», adjunto «TMS Shipment Plan T1 …»), como en el libro TMS H2 2026: todas las filas con la fecha del plan y solo producto terminado (TIPO = PT). TMS CD es la tabla dinámica DRYS (HL por destino + SKU, solo CD de la Regional Norte) y TMS Plantas la tabla Plantas (HL por origen + SKU, todas las regionales). La app las pone en la hoja ZEXI con las mismas fórmulas del Excel.'
      : listados.length && listados[0].listado?.origen === 'data'
      ? 'Se toma la hoja DATA del libro Tránsito Regional Norte. Tránsito suma Hectolitros por CD Destino + Material y deja elegir el día del reporte.'
      : listados.length ? 'Se toma el listado de tránsitos de SAP (MATERIAL, DESCRIPCION, DESTINO, CANTIDAD, UMB…) y se convierte a la tabla Tránsito (el bloque ZLTIC de la hoja Tránsitos del 1.1: Fecha, Llave Tránsitos y Hl). La app la pone en la hoja ZEXI con las mismas fórmulas del Excel.'
        : `Se toma${tablas.length > 1 ? 'n las tablas' : ' la tabla'} ${tablas.map(l => `«${TABLAS_JEFA[l.tipo].archivo}» (${l.conTitulos ? `columnas ${TABLAS_JEFA[l.tipo].columnas}` : `sin títulos: se reconoció por el contenido, ${TABLAS_JEFA[l.tipo].columnas}`})`).join(', ')}: lo mismo que se pegaba en la hoja Tránsitos del 1.1. La app las pone en la hoja ZEXI con las mismas fórmulas del Excel, solo en los días que traen.`;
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
    const avisoLista = (texto: string) => { const x = crear('li', undefined, texto); x.dataset.tipo = 'aviso'; lista.append(x); };
    if (plan) {
      lista.append(crear('li', undefined, `Es el plan TMS${plan.fechaPlan !== null ? ` del ${fecha(plan.fechaPlan)}` : ''}: ${plural(plan.filas, 'renglón', 'renglones')}, ${plural(plan.pt, 'de producto terminado (PT)', 'de producto terminado (PT)')}. Los demás (envase, EVSE…) no suman, como en las tablas dinámicas del Excel.`));
      if (plan.otraFecha) lista.append(crear('li', undefined, `${plural(plan.otraFecha, 'renglón PT trae', 'renglones PT traen')} otra fecha o ninguna (viajes de los días siguientes): como en el Excel, van con la fecha del plan.`));
      if (!plan.baseDatos) {
        avisoLista(cargaBase && !guardados.columnasBase ? 'No se pudo traer «Base Datos» guardada: la regional de cada destino se tomó de la columna Region del plan. Para usar la de Base Datos (como el Excel), cancela y vuelve a subir el archivo.'
          : guardados.columnasBase ? '«Base Datos» no trae la regional de los CD (hoja CDs): la regional de cada destino se tomó de la columna Region del plan.'
            : 'No hay «Base Datos» guardada: la regional de cada destino se tomó de la columna Region del plan.');
      }
      if (plan.regionalDelPlan.length) avisoLista(`No ${plan.regionalDelPlan.length > 1 ? 'están' : 'está'} en Base Datos (hoja CDs): ${enLista(plan.regionalDelPlan)}. Su regional se tomó de la columna Region del plan.`);
      if (plan.sinRegional.length) avisoLista(`Sin regional (no ${plan.sinRegional.length > 1 ? 'están' : 'está'} en Base Datos y el plan no la trae): ${enLista(plan.sinRegional)}. Sus renglones no entran en TMS CD.`);
    }
    for (const l of tablas) {
      const total = l.valor.reduce((a, b) => a + b, 0);
      const extras = [
        l.repetidas ? `${plural(l.repetidas, 'fila repetida no se toma', 'filas repetidas no se toman')} (como el BUSCARV, vale la primera)` : '',
        l.enCero ? `${plural(l.enCero, l.plan ? 'HL con texto cuenta' : 'valor con texto cuenta', l.plan ? 'HL con texto cuentan' : 'valores con texto cuentan')} 0, como en el Excel` : '',
        l.descartadas ? `no se usan ${plural(l.descartadas, 'fila', 'filas')} sin ${l.plan ? 'origen, destino o SKU' : TABLAS_JEFA[l.tipo].semanal ? 'semana' : 'fecha'}${l.plan ? '' : ' o sin llave'}` : '',
        l.corregidas ? `${plural(l.corregidas, 'fecha con el día y el mes volteados (al pegarla en Excel) se corrigió', 'fechas con el día y el mes volteados (al pegarlas en Excel) se corrigieron')}` : '',
        l.plan ? (l.tipo === 'tms_cd' ? `PT a CD de la Regional Norte (${plural(l.plan.ptNorte, 'renglón', 'renglones')}), por destino + SKU` : 'PT de todas las regionales, por origen + SKU') : '',
      ].filter(Boolean);
      const li = l.listado;
      if (li) {
        const viajes = li.fechas.length ? ` (salieron del ${fecha(li.fechas[0])} al ${fecha(li.fechas.at(-1)!)})` : '';
        const fuenteListado = li.origen === 'sap' ? 'listado de tránsitos de SAP' : 'hoja DATA de Tránsito Regional Norte';
        lista.append(crear('li', undefined, `Es el ${fuenteListado} (Tránsito): ${plural(li.filas, 'producto en tránsito', 'productos en tránsito')}${viajes}. Se suman por llave (Ce. destino + material) y se pasan a HL con el CC de cada material (Cantidad × CC ÷ 100.000; en litros, ÷ 30 primero), como el Excel: ${plural(l.dia.length, 'llave', 'llaves')} · ${hl(total)} Hl.`));
        if (li.sinFactor) { const x = crear('li', undefined, `${plural(li.sinFactor, 'fila sin CC cuenta', 'filas sin CC cuentan')} 0 HL.`); x.dataset.tipo = 'aviso'; lista.append(x); }
        if (l === tranSap && viajesTran) {
          lista.append(crear('li', undefined, `Se guardan sus ${plural(entregas(viajesTran), 'viaje', 'viajes')} uno por uno (${plural(viajesTran.length, 'fila', 'filas')}): se ven en Carga de datos → 4. Tránsitos, como la hoja DATA.`));
          if (sumados.length) lista.append(crear('li', undefined, `Se suman ${plural(entregas(sumados), 'viaje mantenido', 'viajes mantenidos')} a mano aunque este Tran ya no ${entregas(sumados) === 1 ? 'lo' : 'los'} trae, como en la tabla dinámica del «4. Tránsitos»: ${textoViajes(sumados)}. Ya están en las ${plural(l.dia.length, 'llave', 'llaves')} y los ${hl(total)} Hl de arriba.`));
          if (noSuman.length) lista.append(crear('li', undefined, `${plural(entregas(noSuman), 'viaje mantenido no suma', 'viajes mantenidos no suman')}: salieron antes del mes anterior (el filtro Mes de su tabla dinámica).`));
          if (!mantenidos.length) { const x = crear('li', undefined, 'Aún no está la lista de viajes mantenidos a mano: sube el «4. Tránsitos» (después de este Tran) para tomarlos.'); x.dataset.tipo = 'aviso'; lista.append(x); }
        }
        continue;
      }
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
    if (listados.length) {
      marca.hidden = listados.length === tablas.length;
      zona.append(campoFecha('cdRevDiaListado', 'Fecha para la que se montan los datos', diaListado.dia, dia => { diaListado.dia = dia; ponerDia(); pintar(); }),
        notaFecha(fechaListado, listadoDelNombre, diaListado.dia, 'El listado', ya('zltic').has(diaListado.dia) ? 'Ese día ya tiene Tránsito: se cambia por el de este archivo (los demás días no se tocan).' : ''));
      // El bloque ZLTIC como va en la hoja Tránsitos del 1.1 (Llave 2, Fecha, Llave Tránsitos, Hl), sacado directo del
      // Tran. Pegarlo así evita armarlo a mano (copiar el Tran a la hoja DATA y resumirlo con la tabla dinámica), que es
      // donde se cuelan viajes repetidos o de días anteriores (el 10/12/2026, AV13 + 3617 con un viaje de más).
      if (listados.some(l => l.listado?.origen === 'sap')) {
        const descargar = crear('button', 'pv-btn pv-btn-sec', 'Descargar ZLTIC (para el 1.1)');
        descargar.type = 'button';
        descargar.addEventListener('click', () => {
          const libro = XLSX.utils.book_new();
          listados.forEach((t, n) => {
            const hoja = XLSX.utils.aoa_to_sheet([['Llave 2', 'Fecha', 'Llave Tránsitos', 'Hl'], ...t.clave.map((k, i) => [`${k}${t.dia[i]}`, t.dia[i], k, t.valor[i]])]);
            for (let i = 0; i < t.clave.length; i++) { const celda = hoja[XLSX.utils.encode_cell({ r: i + 1, c: 1 })]; if (celda) celda.z = 'dd/mm/yyyy'; }
            hoja['!cols'] = [{ wch: 18 }, { wch: 12 }, { wch: 18 }, { wch: 12 }];
            XLSX.utils.book_append_sheet(libro, hoja, n ? `ZLTIC ${n + 1}` : 'ZLTIC');
          });
          XLSX.writeFile(libro, `ZLTIC ${isoDeDia(diaListado.dia)}.xlsx`, { compression: true });
        });
        zona.append(descargar);
      }
    }
    if (plan) {
      marca.hidden = listados.length + planes.length === tablas.length;
      const otroNombre = planDelNombre !== null && plan.fechaPlan !== null && planDelNombre !== plan.fechaPlan ? `Ojo: el nombre del archivo dice el ${fecha(planDelNombre)} y los renglones PT del plan, el ${fecha(plan.fechaPlan)}.` : '';
      const reemplaza = planes.some(l => ya(l.tipo).has(diaPlan.dia)) ? 'Ese día ya tiene TMS: se cambia por el de este plan (los demás días no se tocan).' : '';
      const nota = notaFecha(plan.fechaPlan, planDelNombre, diaPlan.dia, 'El plan', [otroNombre, reemplaza].filter(Boolean).join(' '));
      if (otroNombre) nota.dataset.tipo = 'aviso';
      zona.append(campoFecha('cdRevDiaPlan', 'Fecha del plan TMS', diaPlan.dia, dia => { diaPlan.dia = dia; ponerDia(); pintar(); }), nota);
      // Las dos tablas como van en la hoja Tránsitos del 1.1 (Llave 2, Fecha, Llave, Hl), con la fecha como fecha de
      // verdad: así no se voltean el día y el mes al pegarlas en el Excel.
      const descargar = crear('button', 'pv-btn pv-btn-sec', 'Descargar TMS CD y TMS Plantas (para el 1.1)');
      descargar.type = 'button';
      descargar.addEventListener('click', () => {
        const libro = XLSX.utils.book_new();
        for (const t of planes) {
          const titulo = t.tipo === 'tms_cd' ? 'Llave TMS' : 'Llave TMS Plantas';
          const hoja = XLSX.utils.aoa_to_sheet([['Llave 2', 'Fecha', titulo, 'Hl'], ...t.clave.map((k, i) => [`${k}${t.dia[i]}`, t.dia[i], k, t.valor[i]])]);
          for (let i = 0; i < t.clave.length; i++) { const celda = hoja[XLSX.utils.encode_cell({ r: i + 1, c: 1 })]; if (celda) celda.z = 'dd/mm/yyyy'; }
          hoja['!cols'] = [{ wch: 18 }, { wch: 12 }, { wch: 18 }, { wch: 12 }];
          XLSX.utils.book_append_sheet(libro, hoja, TABLAS_JEFA[t.tipo].archivo);
        }
        XLSX.writeFile(libro, `TMS ${isoDeDia(diaPlan.dia)}.xlsx`, { compression: true });
      });
      zona.append(descargar);
    }
    if (datosRegional?.length && listados.some(l => l.listado?.origen === 'data')) {
      const descargar = crear('button', 'pv-btn pv-btn-sec', 'Descargar plantilla depurada');
      descargar.type = 'button';
      descargar.addEventListener('click', () => {
        const limpia = datosRegional.map(f => f.map(x => typeof x === 'string' ? x.replace(/\s+/g, ' ').trim() : x));
        const encabezado = limpia[0] ?? [];
        const detalle = limpia.slice(1).filter(f => f.some(x => x !== null && x !== undefined && x !== ''));
        const libro = XLSX.utils.book_new();
        const hojaData = XLSX.utils.aoa_to_sheet([encabezado, ...detalle]);
        hojaData['!cols'] = encabezado.map(x => ({ wch: Math.min(36, Math.max(12, String(x ?? '').length + 2)) }));
        XLSX.utils.book_append_sheet(libro, hojaData, 'DATA');
        for (const tipo of ['zltic', 'tms_cd', 'tms_plantas'] as const) {
          const t = tablas.find(x => x.tipo === tipo);
          if (!t) continue;
          const encabezados = tipo === 'zltic' ? ['Fecha', 'Llave Tránsitos', 'Hl'] : tipo === 'tms_cd' ? ['Fecha', 'Llave TMS', 'Hl'] : ['Fecha', 'Llave TMS Plantas', 'Hl'];
          const filas = t.dia.map((d, i) => [d, t.clave[i], t.valor[i]]);
          const hoja = XLSX.utils.aoa_to_sheet([encabezados, ...filas]);
          hoja['!cols'] = [{ wch: 14 }, { wch: 24 }, { wch: 16 }];
          XLSX.utils.book_append_sheet(libro, hoja, tipo === 'zltic' ? 'ZLTIC' : tipo === 'tms_cd' ? 'TMS CD' : 'TMS Plantas');
        }
        XLSX.writeFile(libro, `Transito_Regional_Norte_${fecha(hoyLocal())}.xlsx`, { compression: true });
      });
      zona.append(descargar);
    }
    zona.append(marca, delArchivo, seleccion);
    cuerpoDialogo.replaceChildren(bloqueFormato(plan ? 'TMS CD y TMS Plantas (plan TMS del correo)' : listados.length ? 'Tránsito (listado de tránsitos de SAP)' : nombres.join(', '), como, aviso, actualiza), zona);
    // Los materiales del listado que no están en Base Datos, con su formulario para registrarlos.
    const seccion = listados.length && !sinBaseDatos(guardados)
      ? seccionSinFuente(sinFuenteTransitos, guardados, altas, baseNueva => { if (baseNueva) ponerCcNuevo(); pintar(); }, () => ({ archivo: nombre, dia: diaListado.dia, de: 'transitos' }), TEXTOS_TRANSITOS)
      : null;
    if (seccion) cuerpoDialogo.append(seccion);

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
    botonGuardar.disabled = !hay.length || altas.guardando || altas.guardandoDespues;
    textoGuardar.textContent = hay.length ? `Guardar ${hay.map(x => TABLAS_JEFA[x.l.tipo].archivo).join(' y ')}` : 'No hay días para guardar';
  }
  elegirDias = () => {
    const elegidas = tablas.map(l => ({ l, dias: elegidos(l) })).filter(x => x.dias.length);
    const que = elegidas.map(({ l, dias }) => `${TABLAS_JEFA[l.tipo].archivo} ${TABLAS_JEFA[l.tipo].semanal ? textoSemanas(dias) : dias.length === 1 ? `del ${fechaLarga(dias[0])}` : textoDias(dias)}`);
    const conViajes = tranSap && viajes.length && elegidos(tranSap).includes(diaListado.dia);
    return {
      inventario: [], transitos: [], tablas: [], plantas: [], jefa: Object.fromEntries(tablas.map(l => [l.tipo, elegidos(l)])),
      viajes: conViajes ? [{ dia: diaListado.dia, filas: [...viajes] }] : undefined,
      confirmacion: `Listo: se montó ${que.join(' y ')}${sumados.length ? ` (con ${plural(entregas(sumados), 'viaje mantenido', 'viajes mantenidos')} a mano)` : ''}. Ya se ve en la pestaña Tránsitos, en 4. Tránsitos y en el Inventario.${textoAgregados(altas.agregados)}`,
    };
  };
  pintar();
  return abrirRevision();
}

// ---------- Ventana para el inventario de SAP ----------

/** Hoy en la hora de Colombia (la del navegador), como día de Excel. */
function hoyLocal(): number {
  return hoyLocalDe(new Date());
}

/**
 * La nota bajo la fecha de las revisiones: de dónde salió la fecha propuesta (lo que dice el archivo, su nombre o hoy) y
 * un aviso si se eligió otro día distinto del que dice el archivo.
 */
function notaFecha(delArchivo: number | null, delNombre: number | null, elegido: number, quien: string, extra: string): HTMLElement {
  const propuesto = delArchivo ?? delNombre;
  const origen = delArchivo !== null ? `${quien} dice que es del ${fecha(delArchivo)}; puedes cambiarla.`
    : delNombre !== null ? `${quien} no trae fecha: se tomó la del nombre del archivo (${fecha(delNombre)}); puedes cambiarla.`
      : `${quien} no trae fecha y el nombre no dice el día: elige de qué día es (por defecto, hoy).`;
  const distinto = propuesto !== null && elegido !== propuesto ? ` Ojo: elegiste el ${fecha(elegido)}, distinto del día que dice ${delArchivo !== null ? 'el archivo' : 'el nombre'}.` : '';
  const p = crear('p', 'wip-rev-nota', [origen + distinto, extra].filter(Boolean).join(' '));
  if (distinto) p.dataset.tipo = 'aviso';
  return p;
}

/**
 * Lo de SAP (columnas A a J de la hoja ZEXI): la app arma las demás columnas con las fórmulas del Excel
 * (formato-sap.ts) y muestra de dónde salió cada dato y la ocupación por CD del día, para compararla.
 */
async function revisarSap(nombre: string, sap: LecturaSap, guardados: Guardados, aviso: string): Promise<Eleccion | null> {
  const jefa: ComplementosGuardados = estados ? await pedirComplementos(estados, TIPOS_TABLA_JEFA) : {};
  const fuentes = { guardado: guardados.columnas, plantas: guardados.columnasPlantas, tablas: guardados.columnasTablas, zltic: guardados.columnasTransitos, jefa, baseDatos: guardados.columnasBase };
  const ya = guardados.inventario;
  // Si el archivo es de un solo día (o no trae fecha), la fecha se elige: por defecto la del archivo o, si no trae, hoy.
  const fechasArchivo = [...new Set(sap.filas.map(f => f.fecha).filter((d): d is number => d !== null))].sort((a, b) => a - b);
  const unDia = fechasArchivo.length <= 1;
  const delNombre = fechasArchivo.length ? null : diaDelNombre(nombre, hoyLocal());
  const v = { dia: fechasArchivo[0] ?? delNombre ?? hoyLocal(), soloNuevos: false, ver: 0 };
  const filasDelDia = (): FilaSap[] => (unDia ? sap.filas.map(f => ({ ...f, fecha: v.dia })) : sap.filas);
  let calculo: CalculoSap | null = null, calculadoPara = NaN, error = '';
  const altas = altasNuevas();
  const calcular = () => {
    const para = unDia ? v.dia : 0;
    if (calculo && calculadoPara === para) return;
    try { calculo = calcularZexiSap({ ...sap, filas: filasDelDia() }, fuentes, v.dia); error = ''; } catch (e) { calculo = null; error = (e as Error).message; }
    calculadoPara = para;
  };
  calcular();
  const todos = () => (calculo ? calculo.dias.map(d => d.dia).sort((a, b) => b - a) : []);
  // Si el archivo trae días ya guardados (p. ej. del 1.1), por defecto solo se guardan los nuevos.
  v.soloNuevos = !unDia && todos().some(d => ya.has(d)) && todos().some(d => !ya.has(d));
  // Los días que ya vienen del Excel de la jefa (3.1 o 1.1) tienen sus números tal cual: por defecto SAP no los pisa,
  // ni siquiera con un archivo de un solo día.
  const g = guardados.columnas;
  const conExcel = g ? diasDelExcel(g) : new Set<number>();
  let respetarExcel = true;
  const elegidos = () => todos().filter(d => (!v.soloNuevos || !ya.has(d)) && (!respetarExcel || !conExcel.has(d)));
  porId('cdRevisarDetalle').textContent = `${nombre} · solo se guarda la Regional Norte y nada se guarda hasta que confirmes.`;

  function pintar() {
    calcular();
    const dias = elegidos();
    if (!dias.includes(v.ver)) v.ver = dias[0] ?? todos()[0] ?? 0;
    cuerpoDialogo.replaceChildren(bloqueFormato(nombreFormato('sap'),
      `Se toman las columnas de SAP (A a J de la hoja ZEXI: Fecha, Material, Descripción Material, Ce., Alm., Libre Util, In control-cal, Bloqueado 1, Total General y UM)${sap.conTitulos ? ', por sus títulos' : ', en ese orden (el archivo no trae títulos)'}. La app calcula las demás columnas de la hoja ZEXI con las mismas fórmulas del Excel.`,
      aviso, ACTUALIZA.sap));
    const zona = crear('div', 'wip-rev-fecha');
    if (unDia) {
      const campo = crear('label', 't1-campo');
      const entrada = crear('input');
      entrada.type = 'date'; entrada.id = 'cdRevDiaSap'; entrada.value = isoDeDia(v.dia); entrada.required = true;
      let aplicado = entrada.value;
      const aplicar = () => {
        if (entrada.value === aplicado || !entrada.value) return;
        aplicado = entrada.value;
        v.dia = diaDeIso(entrada.value);
        pintar();
        porId('cdRevDiaSap').focus();
      };
      entrada.addEventListener('blur', aplicar);
      entrada.addEventListener('keydown', ev => { if (ev.key === 'Enter') { ev.preventDefault(); aplicar(); } });
      campo.append(crear('span', 't1-etiqueta', 'Fecha para la que se montan los datos'), entrada);
      zona.append(campo, notaFecha(fechasArchivo[0] ?? null, delNombre, v.dia, 'El archivo', conExcel.has(v.dia) && respetarExcel
        ? 'Ese día ya tiene el Excel del inventario (con sus Tránsitos y TMS tal como venían): no se cambia por SAP, para que siga igual al Excel.'
        : conExcel.has(v.dia)
          ? 'Ese día tiene el Excel del inventario: se cambia entero por SAP. De la otra sociedad solo se conservan las cantidades de SAP; sus Tránsitos, TMS y la segunda tabla de Ocupación ya no quedan como en el Excel.'
        : ya.has(v.dia) ? 'Ese día ya tiene inventario: se cambia por el de este archivo en los centros de su sociedad (KOPPS o Bavaria); lo de la otra sociedad ya guardado se conserva. Los demás días no se tocan.' : ''));
    }
    const sinBase = sinBaseDatos(guardados);
    // Los productos que no están en la hoja Fuente, con su formulario para registrarlos en Base Datos.
    const alCambiar = (baseNueva: boolean) => {
      if (baseNueva) {
        const sinDias = !todos().length;
        fuentes.baseDatos = guardados.columnasBase; calculo = null;
        if (sinDias) { calcular(); v.soloNuevos = !unDia && todos().some(d => ya.has(d)) && todos().some(d => !ya.has(d)); }
      }
      pintar();
    };
    const seccion = sinBase ? null : seccionSinFuente(base => sinFuenteDe(sap.filas, base), guardados, altas, alCambiar, () => ({ archivo: nombre, dia: unDia ? v.dia : elegidos()[0] ?? todos()[0] ?? null, de: 'inventario' }));
    if (sinBase || error || !calculo) {
      const p = crear('p', 'wip-rev-rango wip-rev-seleccion', sinBase || error || 'No se pudo calcular el inventario.');
      p.dataset.tipo = 'aviso';
      zona.append(p);
      cuerpoDialogo.append(zona, ...(seccion ? [seccion] : []));
      botonGuardar.disabled = true;
      textoGuardar.textContent = 'No hay días para guardar';
      return;
    }
    const c = calculo;
    const marca = crear('label', 'wip-rev-check');
    const casilla = crear('input');
    casilla.type = 'checkbox'; casilla.id = 'cdRevNuevos'; casilla.checked = v.soloNuevos;
    casilla.addEventListener('change', () => { v.soloNuevos = casilla.checked; pintar(); porId('cdRevNuevos').focus(); });
    marca.append(casilla, 'Solo días que aún no tienen datos (no reemplazar lo guardado)');
    marca.hidden = unDia;
    const marcaExcel = crear('label', 'wip-rev-check');
    const casillaExcel = crear('input');
    casillaExcel.type = 'checkbox'; casillaExcel.id = 'cdRevExcel'; casillaExcel.checked = respetarExcel;
    casillaExcel.addEventListener('change', () => { respetarExcel = casillaExcel.checked; pintar(); porId('cdRevExcel').focus(); });
    marcaExcel.append(casillaExcel, 'No reemplazar los días que ya tienen el Excel del inventario (sus números son los que cuadran con el Excel)');
    marcaExcel.hidden = !todos().some(d => conExcel.has(d));
    const cds = [...new Set(c.lectura.columnas.cds)].sort(porTexto);
    const delArchivo = crear('p', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo: '), `${plural(sap.filas.length, 'fila', 'filas')} de SAP · ${textoDias(c.dias.map(d => d.dia))} · ${plural(c.lectura.filas, 'registro', 'registros')} de la Regional Norte en ${plural(cds.length, 'CD', 'CD')}.`);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    if (dias.length) {
      const nuevos = dias.filter(d => !ya.has(d)).length, reemplazan = dias.length - nuevos;
      const registros = c.dias.filter(d => dias.includes(d.dia)).reduce((t, d) => t + d.filas, 0);
      seleccion.append(crear('b', undefined, 'Se guarda: '), `inventario, ${plural(dias.length, 'día', 'días')} (${plural(registros, 'registro', 'registros')}; ${[nuevos ? plural(nuevos, 'nuevo', 'nuevos') : '', reemplazan ? plural(reemplazan, 'reemplaza lo guardado', 'reemplazan lo guardado') : ''].filter(Boolean).join(', ')}). Los demás días no se tocan.`);
    } else {
      seleccion.dataset.tipo = 'aviso';
      const porExcel = respetarExcel ? todos().filter(d => conExcel.has(d) && (!v.soloNuevos || !ya.has(d))).length : 0;
      seleccion.textContent = porExcel
        ? `Con esta selección no se guarda nada: ${porExcel > 1 ? 'esos días ya tienen el Excel del inventario y quedan iguales a él' : 'ese día ya tiene el Excel del inventario y queda igual a él'}. Desmarca «No reemplazar los días que ya tienen el Excel del inventario» solo si de verdad quieres ${porExcel > 1 ? 'cambiarlos' : 'cambiarlo'} por SAP.`
        : 'Con esta selección no se guarda nada: todos esos días ya tienen datos. Desmarca «Solo días que aún no tienen datos» para actualizarlos.';
    }
    zona.append(marca, marcaExcel, delArchivo, seleccion);
    cuerpoDialogo.append(zona, ...(seccion ? [seccion] : []), vistaPrevia(filasDelDia()), notasConversionSap(sap, unDia ? v.dia : null));

    // De dónde salió cada dato, como lo buscaba el Excel.
    const lista = crear('ul', 'cd-rev-conversion');
    lista.setAttribute('aria-label', 'De dónde sale cada columna');
    const punto = (texto: string, avisar = false) => { const li = crear('li', undefined, texto); if (avisar) li.dataset.tipo = 'aviso'; lista.append(li); };
    punto('Hl, PT Piso, Calidad, Bloqueado y Total HL: unidades ÷ Brr (30 en litros) × CC ÷ 100.000, como las fórmulas del Excel.');
    punto(c.baseDatos
      ? 'Factor, CC, Canal, Categoría y Empaque de cada producto (hoja Fuente), Producción (Producción SKUs), CD y Regional de cada centro (CDs) y la semana de cada día (Semanas): de «Base Datos» guardada, como las fórmulas del Excel. La capacidad de cada centro: la última guardada (el Excel la busca en su hoja Capacidades).'
      : 'Factor, CC, Canal, Categoría, Empaque y Producción de cada producto, y el CD y la capacidad de cada centro: los últimos guardados (aún no se ha subido «Base Datos»; súbela para tomarlos de ahí, como el Excel).', !c.baseDatos);
    const origen = (o: 'jefa' | 'hoja' | null, tabla: string) => (o === 'jefa' ? `la tabla ${tabla} que se subió` : o === 'hoja' ? `la tabla ${tabla} de la hoja Tránsitos guardada` : '');
    for (const d of c.dias) {
      const faltan = [d.zltic ? '' : 'Tránsito', d.tms ? '' : 'TMS CD', d.frcW ? '' : 'FRC Semanal'].filter(Boolean);
      const de = [d.zltic ? `Tránsitos de ${origen(d.zltic, 'Tránsito')}` : '', d.tms ? `TMS de ${origen(d.tms, 'TMS CD')}` : '', d.frcW ? `FRC W de ${origen(d.frcW, 'FRC Semanal')}` : ''].filter(Boolean);
      const frc = d.peso !== null ? `FRC = FRC W × ${pct(d.peso)} (el reparto por día de la semana de los días guardados, como el archivo «5. Forecast Diario»)` : 'FRC en 0: no hay días guardados con qué repartir el FRC W';
      punto(`${fechaLarga(d.dia)}: ${[...de, frc].join('; ')}.${faltan.length ? ` Aún no hay ${faltan.join(', ')} de ese día: queda en 0 y se llena solo cuando se suba.` : ''}`, faltan.length > 0 || d.peso === null);
    }
    // KOPPS y Bavaria llegan en archivos distintos: cada uno reemplaza solo los centros de su sociedad.
    for (const d of c.dias) {
      if (!d.sociedades.length) continue;
      const conservadas = d.conservadas.map(x => `${plural(x.filas, 'fila', 'filas')} de ${x.sociedad}`);
      punto(`${fechaLarga(d.dia)}: este archivo trae ${d.sociedades.join(' y ')}${conservadas.length ? `; se conservan ${conservadas.join(' y ')} ya guardadas` : ''}.${d.faltan.length ? ` Aún falta el archivo de ${d.faltan.join(' y ')} de ese día: súbelo cuando lo tengas (no borra lo de este).` : ''}`, d.faltan.length > 0);
    }
    punto('TMS D+1: solo los sábados, con el plan TMS del domingo, como en el Excel.');
    punto('Safety Stock, Stock Máx, Preventa, No Show, SO, Bajas YTD, Portafolio y Focos SAI: de las tablas de la hoja Tránsitos guardada, con las mismas llaves del Excel.');
    const nuevos = c.nuevos;
    if (nuevos.length) {
      const grupo = (de: 'guardado' | 'plantas' | 'descripcion' | null) => nuevos.filter(n => n.de === de).map(n => `${n.material}${n.descripcion ? ` (${n.descripcion})` : ''}`);
      const [gu, pl, desc, sin] = [grupo('guardado'), grupo('plantas'), grupo('descripcion'), grupo(null)];
      if (gu.length) punto(`Productos que no están en la hoja Fuente de Base Datos (en el Excel saldrían con #N/D): sus datos se tomaron de lo último guardado: ${gu.join(', ')}.`, true);
      if (pl.length) punto(`Productos que aún no salen en el inventario: sus datos se tomaron del inventario de las plantas: ${pl.join(', ')}.`);
      if (desc.length) punto(`Productos nuevos sin datos guardados: el CC se tomó de la descripción (Canal, Categoría y Empaque quedan vacíos): ${desc.join(', ')}.`, true);
      if (sin.length) punto(`Productos nuevos sin CC (ni guardado ni en la descripción): quedan en 0 HL: ${sin.join(', ')}.`, true);
    }
    if (c.sinFuente.length) punto(textoSinFuente(c.sinFuente));
    if (c.fuera.length) punto(`No se guardan ${plural(c.fuera.reduce((t, x) => t + x.filas, 0), 'fila', 'filas')} de centros que no son de la Regional Norte ${c.baseDatos ? '(según la hoja CDs de Base Datos)' : 'o que la app aún no conoce (no sabe de qué CD son)'}: ${c.fuera.map(x => `${x.centro} (${cifra(x.filas)})`).join(', ')}.`, c.fuera.some(x => x.filas > 0));
    cuerpoDialogo.append(crear('p', 'cd-rev-subtitulo', 'De dónde sale cada columna de la hoja ZEXI'), lista);

    if (dias.length) {
      const campo = crear('label', 't1-campo');
      const elegir = crear('select');
      elegir.id = 'cdRevVer';
      for (const d of dias) { const o = crear('option', undefined, `${fechaLarga(d)}${!ya.has(d) ? ' · nuevo' : conExcel.has(d) ? ' · reemplaza el Excel del inventario' : ' · reemplaza'}`); o.value = String(d); elegir.append(o); }
      elegir.value = String(v.ver);
      elegir.addEventListener('change', () => { v.ver = Number(elegir.value); pintar(); porId('cdRevVer').focus(); });
      campo.append(crear('span', 't1-etiqueta', 'Ver la ocupación de un día'), elegir);
      const fila = crear('div', 'wip-rev-fecha');
      fila.append(campo, crear('p', 'wip-rev-nota', 'Así queda la hoja «Ocupación» con este inventario.'));
      cuerpoDialogo.append(fila, tablaOcupacion(filasInventario(inventarioDeDias(c.lectura.columnas, new Set([v.ver]))), v.ver, cds));
    }
    botonGuardar.disabled = !dias.length || altas.guardando || altas.guardandoDespues;
    textoGuardar.textContent = !dias.length ? 'No hay días para guardar' : dias.length === 1 ? `Guardar el ${fecha(dias[0])}` : `Guardar ${plural(dias.length, 'día', 'días')}`;
  }
  elegirDias = () => {
    const dias = elegidos();
    const c = calculo;
    const sel = c ? c.dias.filter(d => dias.includes(d.dia)) : [];
    const registros = sel.reduce((t, d) => t + d.filas, 0);
    const sociedades = [...new Set(sel.flatMap(d => d.sociedades))];
    const conservadas = sel.flatMap(d => d.conservadas);
    const faltan = [...new Set(sel.flatMap(d => d.faltan))];
    const sinTabla = (t: 'zltic' | 'tms' | 'frcW', nombre: string) => (sel.some(d => !d[t]) ? [nombre] : []);
    const sinTablas = [...sinTabla('zltic', 'Tránsito'), ...sinTabla('tms', 'TMS CD'), ...sinTabla('frcW', 'FRC Semanal')];
    const confirmacion = `Listo: se montaron en la hoja ZEXI los datos de SAP${sociedades.length ? ` de ${sociedades.join(' y ')}` : ''} ${dias.length === 1 ? `del ${fechaLarga(dias[0])}` : textoDias(dias)}: ${plural(registros, 'registro', 'registros')} de la Regional Norte`
      + `${conservadas.length ? ` (se conservaron ${conservadas.map(x => `${plural(x.filas, 'fila', 'filas')} de ${x.sociedad}`).join(' y ')} ya guardadas)` : ''}.`
      + `${faltan.length ? ` Falta subir el archivo de ${faltan.join(' y ')} de ese día.` : ''}`
      + `${sinTablas.length ? ` Aún no hay ${sinTablas.join(', ')} de ${dias.length === 1 ? 'ese día' : 'algunos de esos días'}: queda en 0 y se llena solo cuando se suba.` : ''} Ya se ve en la pestaña ZEXI y en el Inventario.${textoAgregados(altas.agregados)}`;
    return { inventario: dias, transitos: [], tablas: [], plantas: [], sap: c?.lectura.columnas, confirmacion, verDia: dias.length === 1 ? dias[0] : undefined };
  };
  pintar();
  return abrirRevision();
}

/** Los productos de SAP que no se montan porque no están en la hoja Fuente (la hoja ZEXI del Excel nunca los trae). */
function textoSinFuente(l: readonly SinFuente[]): string {
  const filas = l.reduce((t, x) => t + x.filas, 0);
  const ejemplos = l.slice(0, 6).map(x => `${x.material}${x.descripcion ? ` (${x.descripcion})` : ''}`).join(', ');
  return `No se montan ${plural(filas, 'fila', 'filas')} de ${plural(l.length, 'producto', 'productos')} que no están en la hoja Fuente de Base Datos (licores y otros que trae SAP; la hoja ZEXI del Excel nunca los tiene): ${ejemplos}${l.length > 6 ? '…' : ''}. Si alguno es cerveza o malta, regístralo arriba, en «Productos que no están en Base Datos».`;
}

/** Lo que el formulario de los productos sin Fuente recuerda entre repintadas de la revisión. */
interface AltasSap {
  /** El material con el formulario abierto. */
  abierto: string | null;
  borradores: Map<string, BorradorFuente>;
  error: string; guardando: boolean;
  /** Si se está guardando un producto en «SKU pendientes». */
  guardandoDespues: boolean;
  /** Los productos que ya se agregaron a Base Datos en esta revisión. */
  agregados: string[];
  /** Los productos que se dejaron para después (en «SKU pendientes») en esta revisión. */
  despues: string[];
  /** Los productos cuyo formulario se armó sin conocer aún la lista de pendientes (al guardarlos para después, se une con lo de antes). */
  sinLista: Set<string>;
  /** Si ya se pidió la lista de SKU pendientes (para marcar los que ya están en ella). */
  pidioPendientes: boolean;
  /** Si está abierta la lista de los productos que no parecen cerveza ni malta. */
  verOtros: boolean;
  calculado: { base: ColumnasBaseDatos; catalogo: CatalogoFuente; sinFuente: ProductoSinFuente[]; parecen: Set<string> } | null;
}
/** Un producto que no está en la hoja Fuente y, si hace falta, qué decir de él en la lista (p. ej. cómo salió su HL). */
type ProductoSinFuente = SinFuente & { detalle?: string };
/** Lo que dice la sección según la revisión: el inventario de SAP (el producto no se monta) o los tránsitos (su HL). */
interface TextosSinFuente {
  /** El párrafo de arriba: cuántos productos faltan y cuántos parecen cerveza o malta. */
  explicacion: (faltan: number, deCerveza: number) => string;
  /** Lo que se dice de los que ya se registraron. */
  listo: (agregados: readonly string[]) => string;
}
const TEXTOS_SAP: TextosSinFuente = {
  explicacion: (n, deCerveza) => `SAP trae ${plural(n, 'producto que no está', 'productos que no están')} en la hoja Fuente y no se ${n > 1 ? 'montan' : 'monta'}, como en el Excel. ${deCerveza ? `${plural(deCerveza, 'parece', 'parecen')} cerveza o malta por su descripción.` : 'Por su descripción, ninguno parece cerveza o malta.'} Si alguno lo es, regístralo: queda guardado en Base Datos y se monta en esta misma carga. Si aún no sabes sus datos, ábrelo con «Registrar» y pulsa «Guardar después»: queda en la pestaña «SKU pendientes». Los licores y demás no se registran.`,
  listo: agregados => `Ya se ${agregados.length > 1 ? 'montan' : 'monta'}: ${agregados.join(', ')}. Quedó en Base Datos (hoja Fuente); agrégalo también al Excel «Base Datos» de SharePoint (si subes uno sin ese producto, la app pregunta si lo conserva).`,
};
const TEXTOS_TRANSITOS: TextosSinFuente = {
  explicacion: n => `El listado trae ${plural(n, 'material que no está', 'materiales que no están')} en la hoja Fuente de Base Datos. En el Excel su HL sale con el CC de Base Datos; aquí, mientras no ${n > 1 ? 'estén' : 'esté'}, sale con el CC de la descripción (o en 0 si no lo trae). Regístra${n > 1 ? 'los' : 'lo'} con su CC: queda en Base Datos y su HL se vuelve a calcular en esta misma carga. Si aún no sabes sus datos, ábrelo con «Registrar» y pulsa «Guardar después»: queda en la pestaña «SKU pendientes».`,
  listo: agregados => `Ya se ${agregados.length > 1 ? 'calculan' : 'calcula'} con su CC de Base Datos: ${agregados.join(', ')}. Agréga${agregados.length > 1 ? 'los' : 'lo'} también al Excel «Base Datos» de SharePoint (si subes uno sin ese producto, la app pregunta si lo conserva).`,
};
const altasNuevas = (): AltasSap => ({ abierto: null, borradores: new Map(), error: '', guardando: false, guardandoDespues: false, agregados: [], despues: [], sinLista: new Set(), pidioPendientes: false, verOtros: false, calculado: null });
const textoAgregados = (agregados: readonly string[]) => (agregados.length
  ? ` ${agregados.length > 1 ? 'Se agregaron' : 'Se agregó'} a Base Datos (hoja Fuente): ${agregados.join(', ')}; agréga${agregados.length > 1 ? 'los' : 'lo'} también al Excel «Base Datos» de SharePoint.` : '');
const textoDespues = (despues: readonly string[]) => (despues.length
  ? ` ${despues.length > 1 ? 'Quedaron' : 'Quedó'} en «SKU pendientes» (no se ${despues.length > 1 ? 'montan' : 'monta'} hasta registrar${despues.length > 1 ? 'los' : 'lo'}): ${despues.join(', ')}.` : '');

/** Los productos registrados en Base Datos durante la subida en curso (para el mensaje final, aunque se cancele la revisión). */
let altasDeLaSubida: string[] = [];
/** Los productos dejados para después durante la subida en curso (para el mensaje final). */
let despuesDeLaSubida: string[] = [];
/** Los que no se pudieron dejar para después (el aviso sale al final aunque la ventana ya se haya cerrado). */
let fallosDeLaSubida: string[] = [];
/** El registro en Base Datos en curso: la subida lo espera antes de terminar (y de pasar al siguiente archivo). */
let guardandoBase: Promise<void> = Promise.resolve();
/** Lo mismo con el guardado en «SKU pendientes». */
let guardandoPendiente: Promise<void> = Promise.resolve();

// Si se registra algo en Base Datos (aquí o en la pestaña «SKU pendientes»), lo que se suba después usa la nueva.
alGuardarBaseDatos(c => { cargaBase = c; if (estados) estados = { ...estados, baseDatos: c }; });
const guardarAltasFuente = async (altas: readonly AltaFuente[]): Promise<ColumnasBaseDatos> => (await subirAltasFuente(altas)).base;

/**
 * Los productos del archivo de SAP (o del listado de tránsitos) que no están en la hoja Fuente (productos(base)), cada
 * uno con su formulario para registrarlo en Base Datos (solo cerveza o malta) o dejarlo para después («SKU pendientes»)
 * si aún no se saben sus datos. Arriba van los que parecen cerveza o malta; los demás (licores, aguas, snacks…), en una
 * lista plegada. Al guardarlo, Base Datos queda con el producto (guardados.columnasBase) y alCambiar(true) recalcula la
 * revisión con él; alCambiar(false) solo la repinta. origen: el archivo, el día y lo que se está revisando (el
 * inventario de los CD o de las plantas, o los tránsitos). textos: lo que dice la sección en esa revisión.
 */
function seccionSinFuente(productos: (base: ColumnasBaseDatos) => ProductoSinFuente[], guardados: Guardados, estado: AltasSap, alCambiar: (baseNueva: boolean) => void,
  origen: () => Pick<NuevoPendiente, 'archivo' | 'dia' | 'de'>, textos: TextosSinFuente = TEXTOS_SAP): HTMLElement | null {
  const base = guardados.columnasBase;
  if (!base) return null;
  if (estado.calculado?.base !== base) {
    const catalogo = catalogoFuente(base);
    const sinFuente = productos(base);
    const parecen = new Set(sinFuente.filter(x => sugerirFuente(x.descripcion, catalogo).pareceCerveza).map(x => x.material));
    estado.calculado = { base, catalogo, sinFuente, parecen };
  }
  const { catalogo, sinFuente, parecen } = estado.calculado;
  if (!sinFuente.length && !estado.agregados.length) return null;
  // Los que ya están en «SKU pendientes» llevan su marca: se trae la lista sin esperar y se marcan al llegar.
  if (!estado.pidioPendientes && sinFuente.length) {
    estado.pidioPendientes = true;
    const revision = elegirDias;
    void pedirPendientes().then(() => {
      if (!dialogo.open || elegirDias !== revision) return;
      for (const li of cuerpoDialogo.querySelectorAll<HTMLElement>('.cd-alta-item[data-material]')) {
        if (pendienteDe(li.dataset.material!) && !li.querySelector('.cd-alta-chip')) li.querySelector('.cd-alta-nombre')?.append(marcaPendiente());
      }
    }).catch(() => undefined);
  }

  let caja = armar();
  function rehacer(foco?: string) {
    const nueva = armar();
    caja.replaceWith(nueva);
    caja = nueva;
    if (foco) document.getElementById(foco)?.focus();
  }
  function armar(): HTMLElement {
    const s = crear('section', 'cd-alta');
    s.setAttribute('aria-labelledby', 'cdAltaTitulo');
    const titulo = crear('p', 'cd-rev-subtitulo', 'Productos que no están en Base Datos');
    titulo.id = 'cdAltaTitulo';
    s.append(titulo);
    if (estado.agregados.length) {
      const listo = crear('p', 'wip-rev-nota cd-alta-listo', textos.listo(estado.agregados));
      listo.id = 'cdAltaListo'; listo.tabIndex = -1; listo.setAttribute('role', 'status');
      s.append(listo);
    }
    if (estado.despues.length) {
      const despues = crear('p', 'wip-rev-nota cd-alta-listo', `${estado.despues.length > 1 ? 'Quedaron' : 'Quedó'} en «SKU pendientes»: ${estado.despues.join(', ')}. No se ${estado.despues.length > 1 ? 'montan' : 'monta'} en esta carga; ${estado.despues.length > 1 ? 'complétalos' : 'complétalo'} después en la pestaña «SKU pendientes» de Carga de datos.`);
      despues.id = 'cdAltaDespuesListo'; despues.tabIndex = -1; despues.setAttribute('role', 'status');
      s.append(despues);
    }
    if (!sinFuente.length) return s;
    const deCerveza = sinFuente.filter(x => parecen.has(x.material)), otros = sinFuente.filter(x => !parecen.has(x.material));
    s.append(crear('p', 'wip-rev-nota', textos.explicacion(sinFuente.length, deCerveza.length)));
    if (deCerveza.length) s.append(lista(deCerveza, 0));
    if (otros.length) {
      const plegable = crear('details', 'cd-alta-otros');
      plegable.open = estado.verOtros || otros.some(x => x.material === estado.abierto);
      plegable.addEventListener('toggle', () => { estado.verOtros = plegable.open; });
      plegable.append(crear('summary', undefined, `${plural(otros.length, 'producto que no parece', 'productos que no parecen')} cerveza ni malta (licores, aguas, snacks…)`), lista(otros, deCerveza.length));
      s.append(plegable);
    }
    return s;
  }
  function lista(productos: readonly ProductoSinFuente[], desde: number): HTMLElement {
    const ul = crear('ul', 'cd-alta-lista');
    for (const [i, x] of productos.entries()) {
      const abierto = estado.abierto === x.material;
      const li = crear('li', 'cd-alta-item');
      li.dataset.material = x.material;
      const cabeza = crear('div', 'cd-alta-cabeza');
      const nombre = crear('span', 'cd-alta-nombre');
      nombre.append(crear('b', undefined, x.material), ` ${x.descripcion || '(sin descripción)'} `, crear('small', undefined, `· ${plural(x.filas, 'fila', 'filas')}${x.detalle ? ` · ${x.detalle}` : ''}`));
      if (pendienteDe(x.material)) nombre.append(marcaPendiente());
      const boton = crear('button', 'pv-btn fm-btn-sec cd-alta-abrir', abierto ? 'Cerrar' : 'Registrar');
      boton.type = 'button'; boton.id = `cdAltaAbrir${desde + i}`; boton.disabled = estado.guardando || estado.guardandoDespues;
      boton.setAttribute('aria-expanded', String(abierto));
      boton.addEventListener('click', () => { estado.abierto = abierto ? null : x.material; estado.error = ''; rehacer(abierto ? boton.id : 'cdAltaLineaCervezas'); });
      cabeza.append(nombre, boton);
      li.append(cabeza);
      if (abierto) li.append(formulario(x, boton.id));
      ul.append(li);
    }
    return ul;
  }
  function formulario(x: SinFuente, idBoton: string): HTMLElement {
    let b = estado.borradores.get(x.material);
    if (!b) {
      // Si ya estaba en «SKU pendientes» con algo llenado, se parte de eso.
      b = borradorFuente(x.material, x.descripcion, catalogo, pendienteDe(x.material)?.datos);
      if (!pendientesConocidos()) estado.sinLista.add(x.material);
      estado.borradores.set(x.material, b);
    }
    const borrador = b;
    const ocupado = estado.guardando || estado.guardandoDespues;
    const f = crear('div', 'cd-alta-form');
    f.setAttribute('role', 'group');
    f.setAttribute('aria-label', `Registrar ${x.material} en Base Datos`);
    const acciones = crear('div', 'cd-alta-acciones');
    const cancelar = crear('button', 'pv-btn fm-btn-sec', 'Cancelar');
    cancelar.type = 'button'; cancelar.disabled = ocupado;
    cancelar.addEventListener('click', () => { estado.abierto = null; estado.error = ''; rehacer(idBoton); });
    // Guardar después: queda en «SKU pendientes» con lo llenado hasta ahora (no se monta en esta carga).
    const despues = crear('button', 'pv-btn fm-btn-sec', estado.guardandoDespues ? 'Guardando…' : 'Guardar después');
    despues.type = 'button'; despues.id = 'cdAltaDespues'; despues.disabled = ocupado;
    despues.title = 'Aún no sé sus datos: dejarlo en la pestaña «SKU pendientes» para registrarlo luego';
    despues.addEventListener('click', () => {
      if (estado.guardando || estado.guardandoDespues) return;
      const revision = elegirDias;
      const sigue = () => dialogo.open && elegirDias === revision;
      const etiqueta = `${x.material}${x.descripcion ? ` (${x.descripcion})` : ''}`;
      const nuevo: NuevoPendiente = { material: x.material, descripcion: x.descripcion, datos: datosDeBorrador(borrador), filas: x.filas, ...origen(), unir: estado.sinLista.has(x.material) };
      estado.guardandoDespues = true; estado.error = '';
      botonGuardar.disabled = true;
      rehacer();
      guardandoPendiente = (async () => {
        try {
          await dejarParaDespues(nuevo);
          if (!despuesDeLaSubida.includes(etiqueta)) despuesDeLaSubida.push(etiqueta);
          estado.guardandoDespues = false;
          if (!sigue()) return;
          if (!estado.despues.includes(etiqueta)) estado.despues.push(etiqueta);
          if (estado.abierto === x.material) estado.abierto = null;
          alCambiar(false);
          document.getElementById('cdAltaDespuesListo')?.focus();
        } catch (e) {
          estado.guardandoDespues = false;
          const motivo = e instanceof TypeError ? SIN_CONEXION : (e as Error).message;
          if (!sigue()) { fallosDeLaSubida.push(`${etiqueta}: ${motivo}`); return; }
          estado.error = `No se guardó en «SKU pendientes»: ${motivo}`;
          alCambiar(false);
          document.getElementById('cdAltaError')?.focus();
        }
      })();
    });
    const guardar = crear('button', 'pv-btn pv-btn-primary', estado.guardando ? 'Guardando…' : 'Guardar en Base Datos');
    guardar.type = 'button'; guardar.id = 'cdAltaGuardar'; guardar.disabled = ocupado;
    guardar.addEventListener('click', () => {
      if (estado.guardando || estado.guardandoDespues) return;
      const alta = { ...borrador, material: x.material, descripcion: x.descripcion };
      const problemas = problemasAlta(alta);
      if (problemas.length) { estado.error = `Falta: ${problemas.join('; ')}.`; rehacer('cdAltaError'); return; }
      // La revisión de este archivo: si se cierra (o se abre la de otro) mientras se guarda, no se toca la ventana.
      const revision = elegirDias;
      const sigue = () => dialogo.open && elegirDias === revision;
      const etiqueta = `${x.material}${x.descripcion ? ` (${x.descripcion})` : ''}`;
      estado.guardando = true; estado.error = '';
      botonGuardar.disabled = true;
      rehacer();
      guardandoBase = (async () => {
        try {
          guardados.columnasBase = await guardarAltasFuente([alta as AltaFuente]);
          altasDeLaSubida.push(etiqueta);
          despuesDeLaSubida = despuesDeLaSubida.filter(d => d !== etiqueta);
          // Si estaba en «SKU pendientes», sale de la lista (si falla, sale sola al abrir la pestaña).
          if (pendienteDe(x.material)) void quitarDePendientes([x.material]).catch(() => undefined);
          estado.guardando = false;
          if (!sigue()) return;
          estado.agregados.push(etiqueta);
          estado.despues = estado.despues.filter(d => d !== etiqueta);
          estado.abierto = null;
          estado.borradores.delete(x.material);
          alCambiar(true);
          document.getElementById('cdAltaListo')?.focus();
        } catch (e) {
          estado.guardando = false;
          if (!sigue()) return;
          estado.error = `No se guardó en Base Datos: ${e instanceof TypeError ? SIN_CONEXION : (e as Error).message}`;
          alCambiar(false);
          document.getElementById('cdAltaError')?.focus();
        }
      })();
    });
    acciones.append(cancelar, despues, guardar);
    f.append(...camposFuente(borrador, catalogo, { prefijo: 'cdAlta', deshabilitado: ocupado, rehacer }));
    if (estado.error) {
      const error = crear('p', 'wip-rev-nota cd-alta-error', estado.error);
      error.id = 'cdAltaError'; error.tabIndex = -1; error.setAttribute('role', 'alert');
      f.append(error);
    }
    f.append(acciones);
    return f;
  }
  return caja;
}

/** El campo de fecha de las ventanas de revisión (aplica al salir del campo o con Enter). */
function campoFecha(id: string, etiqueta: string, valor: number, alCambiar: (dia: number) => void): HTMLLabelElement {
  const campo = crear('label', 't1-campo');
  const entrada = crear('input');
  entrada.type = 'date'; entrada.id = id; entrada.value = isoDeDia(valor); entrada.required = true;
  let aplicado = entrada.value;
  const aplicar = () => {
    if (entrada.value === aplicado || !entrada.value) return;
    aplicado = entrada.value;
    alCambiar(diaDeIso(entrada.value));
    porId(id).focus();
  };
  entrada.addEventListener('blur', aplicar);
  entrada.addEventListener('keydown', ev => { if (ev.key === 'Enter') { ev.preventDefault(); aplicar(); } });
  campo.append(crear('span', 't1-etiqueta', etiqueta), entrada);
  return campo;
}

/**
 * El inventario de las plantas de SAP (archivo «ZEXI Plantas», sin fecha): se elige el día y la app arma la hoja ZEXI
 * del 2.1 con las fórmulas del Excel (calcularPlantasSap). Ese día queda con lo de este archivo.
 */
async function revisarPlantasSap(nombre: string, sap: LecturaSap, guardados: Guardados, aviso: string, referencias: Promise<ReferenciasPlantas | null>): Promise<Eleccion | null> {
  let refs = await referencias;
  const fuentes = { guardado: guardados.columnas, plantas: guardados.columnasPlantas, tablas: guardados.columnasTablas, baseDatos: guardados.columnasBase };
  const altas = altasNuevas();
  const ya = guardados.plantas;
  const fechasArchivo = [...new Set(sap.filas.map(f => f.fecha).filter((d): d is number => d !== null))].sort((a, b) => a - b);
  const delNombre = fechasArchivo.length ? null : diaDelNombre(nombre, hoyLocal());
  const v = { dia: fechasArchivo.at(-1) ?? delNombre ?? hoyLocal() };
  let calculo: CalculoPlantasSap | null = null, calculadoPara = NaN, error = '';
  const calcular = () => {
    if (calculadoPara === v.dia) return;
    try { calculo = calcularPlantasSap(sap, fuentes, v.dia, refs); error = ''; } catch (e) { calculo = null; error = (e as Error).message; }
    calculadoPara = v.dia;
  };
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;

  function pintar() {
    calcular();
    cuerpoDialogo.replaceChildren(bloqueFormato('Inventario de las plantas de SAP (ZEXI Plantas)',
      `Se toman las columnas de SAP (Material, Descripción, Ce., Alm., Libre utiliz., In control-cal, Bloqueado, Total General y UMB) de las plantas${sap.conTitulos ? ', por sus títulos' : ''}. La app arma la hoja ZEXI del «2.1. Plantas» con las mismas fórmulas del Excel.`,
      aviso, ACTUALIZA.plantas));
    const zona = crear('div', 'wip-rev-fecha');
    zona.append(campoFecha('cdRevDiaPlantas', 'Fecha para la que se montan los datos', v.dia, dia => { v.dia = dia; pintar(); }),
      notaFecha(fechasArchivo.at(-1) ?? null, delNombre, v.dia, 'El archivo', ya.has(v.dia) ? 'Ese día ya tiene inventario de plantas: se cambia por el de este archivo (los demás días no se tocan).' : ''));
    const sinBase = sinBaseDatos(guardados);
    // Los productos que no están en la hoja Fuente, con su formulario para registrarlos en Base Datos.
    const alCambiar = (baseNueva: boolean) => {
      if (baseNueva) { fuentes.baseDatos = guardados.columnasBase; refs = refs ? conBaseDatos(refs, guardados.columnasBase) : refs; calculadoPara = NaN; }
      pintar();
    };
    const seccion = sinBase ? null : seccionSinFuente(base => sinFuenteDe(sap.filas, base), guardados, altas, alCambiar, () => ({ archivo: nombre, dia: v.dia, de: 'plantas' }));
    if (sinBase || error || !calculo) {
      const p = crear('p', 'wip-rev-rango wip-rev-seleccion', sinBase || error || 'No se pudo armar el inventario de las plantas.');
      p.dataset.tipo = 'aviso';
      zona.append(p);
      cuerpoDialogo.append(zona, ...(seccion ? [seccion] : []));
      botonGuardar.disabled = true;
      textoGuardar.textContent = 'No hay nada para guardar';
      return;
    }
    const c = calculo;
    const filas = filasInventario(c.lectura.columnas);
    const centros = [...new Set(filas.map(x => `${x.centro} ${x.cd}`))].sort(porTexto);
    const total = filas.reduce((t, x) => t + x.total, 0);
    const delArchivo = crear('p', 'wip-rev-rango');
    delArchivo.append(crear('b', undefined, 'En el archivo: '), `${plural(sap.filas.length, 'fila', 'filas')} de SAP de ${plural(centros.length, 'planta', 'plantas')} (${centros.join(', ')}) · ${hl(total)} HL en total.`);
    const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
    seleccion.append(crear('b', undefined, 'Se guarda: '), `inventario de las plantas del ${fechaLarga(v.dia)} (${plural(c.lectura.filas, 'registro', 'registros')}; ${ya.has(v.dia) ? 'reemplaza lo guardado de ese día' : 'día nuevo'}). Los demás días no se tocan.`);
    zona.append(delArchivo, seleccion);
    const lista = crear('ul', 'cd-rev-conversion');
    lista.setAttribute('aria-label', 'De dónde sale cada columna');
    const punto = (texto: string, avisar = false) => { const li = crear('li', undefined, texto); if (avisar) li.dataset.tipo = 'aviso'; lista.append(li); };
    punto('Hl, PT Piso, Calidad, Bloqueado y Total HL: unidades ÷ Brr (30 en litros) × CC ÷ 100.000, como las fórmulas del Excel.');
    punto(c.baseDatos
      ? 'Factor, CC, Canal, Categoría, Empaque y Producción de cada producto, CD y Regional de cada planta y la semana del día: de «Base Datos» guardada. La capacidad de cada planta: la última guardada.'
      : 'Factor, CC, Canal, Categoría, Empaque y Producción de cada producto, y el CD y la capacidad de cada planta: los últimos guardados (aún no se ha subido «Base Datos»).', !c.baseDatos);
    punto('Safety Stock y Stock Máx: de la tabla DOI de la hoja Tránsitos guardada. Tránsitos, FRC, TMS, Preventa, No Show y SO quedan en 0, como en el 2.1.');
    const completadas = Object.entries(c.conversion.completadas);
    if (completadas.length) punto(`Datos que faltaban y se completaron con lo ya guardado: ${completadas.map(([d, n]) => `${d} en ${plural(n, 'fila', 'filas')}`).join(', ')}.`);
    if (c.sinFuente.length) punto(textoSinFuente(c.sinFuente));
    if (c.conversion.sinFactor) punto(`${plural(c.conversion.sinFactor, 'fila sin CC queda', 'filas sin CC quedan')} en 0 HL (en el Excel saldrían con #N/D).`, true);
    cuerpoDialogo.append(zona, ...(seccion ? [seccion] : []), crear('p', 'cd-rev-subtitulo', 'De dónde sale cada columna de la hoja ZEXI del 2.1'), lista);
    botonGuardar.disabled = altas.guardando || altas.guardandoDespues;
    textoGuardar.textContent = `Guardar el ${fecha(v.dia)}`;
  }
  elegirDias = () => ({
    inventario: [], transitos: [], tablas: [], plantas: [v.dia], plantasSap: calculo?.lectura.columnas,
    confirmacion: `Listo: se montó el inventario de las plantas del ${fechaLarga(v.dia)}: ${plural(calculo?.lectura.filas ?? 0, 'registro', 'registros')}. Ya se ve en el Inventario, pestaña Plantas.${textoAgregados(altas.agregados)}`,
  });
  pintar();
  return abrirRevision();
}

/** Las primeras filas del archivo ya convertidas a las columnas A a J de la hoja ZEXI, con sus colores. */
function vistaPrevia(filas: readonly FilaSap[]): HTMLElement {
  const MAX = 12;
  const caja = crear('div', 'cd-rev-zexi');
  caja.append(crear('p', 'cd-rev-subtitulo', 'Así queda en la hoja ZEXI (columnas A a J)'));
  const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-zexi-tabla');
  tabla.createCaption().textContent = 'Vista previa de la hoja ZEXI';
  tabla.caption!.className = 'cc-oculto';
  const columnas = COLUMNAS_ZEXI.slice(0, 10);
  const cab = tabla.createTHead().insertRow();
  for (const c of columnas) {
    const th = crear('th', undefined, c.titulo);
    th.scope = 'col';
    th.style.background = c.encabezado === 'amarillo' ? '#ffff00' : '#806000';
    th.style.color = c.encabezado === 'amarillo' ? '#222a35' : '#ffffff';
    cab.append(th);
  }
  const cuerpo = tabla.createTBody();
  for (const f of filas.slice(0, MAX)) {
    const tr = cuerpo.insertRow();
    const valores = [f.fecha, f.material, f.descripcion, f.centro, f.alm, f.libre, f.inControl, f.bloqueado1, f.total, f.um];
    valores.forEach((x, i) => {
      const c = columnas[i];
      const td = crear('td', c.formato === 'contable' ? 'num' : undefined, textoZexi(x, typeof x === 'string' ? 'texto' : c.formato));
      if (c.crema) { td.style.background = '#ffff99'; td.style.color = '#0d0d0d'; }
      if (c.centrado) td.style.textAlign = 'center';
      tr.append(td);
    });
  }
  const contenedor = crear('div', 't1-tabla-caja wip-rev-caja');
  contenedor.append(tabla);
  caja.append(contenedor);
  if (filas.length > MAX) caja.append(crear('p', 'wip-rev-nota', `…y ${plural(filas.length - MAX, 'fila más', 'filas más')} (${plural(filas.length, 'fila', 'filas')} en total).`));
  return caja;
}

/** Qué se le arregló al archivo de SAP para dejarlo como la hoja ZEXI (lo que la jefa hacía a mano). */
function notasConversionSap(sap: LecturaSap, dia: number | null): HTMLElement {
  const lista = crear('ul', 'cd-rev-conversion');
  lista.setAttribute('aria-label', 'Cómo se convirtió el archivo');
  const punto = (texto: string) => lista.append(crear('li', undefined, texto));
  const c = sap.conversion;
  if (!sap.conTitulos) punto('El archivo no trae títulos: se tomó el orden de la hoja ZEXI (A Fecha … J UM).');
  else if (c) punto(`Títulos de SAP en la fila ${c.filaTitulos}${c.encabezado ? `: se quitaron ${plural(c.encabezado, 'fila', 'filas')} de encabezado del reporte` : ''}.`);
  if (dia !== null) punto(`Fecha: ${fecha(dia)} en todas las filas (columna A).`);
  if (sap.descartadas) punto(`Se quitaron ${plural(sap.descartadas, 'fila', 'filas')} que no son inventario: totales, líneas, títulos repetidos o filas sin material o centro.`);
  if (c) {
    const sep = c.separadorDecimal;
    if (c.numerosTexto) punto(`${plural(c.numerosTexto, 'número venía', 'números venían')} como texto y se ${c.numerosTexto === 1 ? 'pasó' : 'pasaron'} a número${sep ? ` (decimales con ${sep === ',' ? 'coma' : 'punto'} y miles con ${sep === ',' ? 'punto' : 'coma'})` : ' (los puntos o comas eran de miles)'}.`);
    if (c.guiones) punto(`${plural(c.guiones, 'celda', 'celdas')} con «-» o errores (#N/D) quedan en 0.`);
    if (c.ceros) punto(`Se quitaron los ceros a la izquierda del Material en ${plural(c.ceros, 'fila', 'filas')} (000000000000001428 → 1428).`);
    if (c.codigos) punto(`${plural(c.codigos, 'Ce. o Alm. venía', 'Ce. o Alm. venían')} con el nombre pegado: queda solo el código (AV10 CD Turbaco → AV10).`);
    if (c.rellenadas) punto(`${plural(c.rellenadas, 'fila', 'filas')} sin Material o Ce. ${c.rellenadas === 1 ? 'tomó' : 'tomaron'} los de la fila de arriba (como una tabla dinámica).`);
    if (c.sumadas) punto(`${plural(c.sumadas, 'fila repetida', 'filas repetidas')} (mismo Material, Ce. y Alm.) se ${c.sumadas === 1 ? 'sumó' : 'sumaron'} en una, como en la hoja ZEXI.`);
    if (c.totalCalculado) punto(`Total General = Libre Util + In control-cal + Bloqueado 1 en ${plural(c.totalCalculado, 'fila', 'filas')} (el archivo no lo traía).`);
    if (c.espacios) punto(`Se quitaron espacios de más en ${plural(c.espacios, 'texto', 'textos')}.`);
  }
  if (lista.children.length <= 1) punto('El archivo ya venía con el formato de la hoja ZEXI: no hubo que cambiar nada más.');
  const caja = crear('div');
  caja.append(crear('p', 'cd-rev-subtitulo', 'Cómo se convirtió el archivo (lo que antes se hacía a mano)'), lista);
  return caja;
}

/**
 * Base Datos: sus hojas y cuántas filas trae cada una; reemplaza entera la guardada. Si la hoja Fuente guardada tiene
 * productos que el archivo no trae (los registrados en la app desde la revisión de SAP), se elige si se conservan.
 */
function revisarBaseDatos(nombre: string, base: LecturaBaseDatos, aviso: string, guardada: ColumnasBaseDatos | null): Promise<Eleccion | null> {
  porId('cdRevisarDetalle').textContent = `${nombre} · nada se guarda hasta que confirmes.`;
  cuerpoDialogo.replaceChildren(bloqueFormato(nombreFormato('base_datos'),
    'Se toman todas sus hojas tal cual (con sus nombres, también las ocultas). La hoja ZEXI del inventario de SAP busca aquí, como en el Excel: Fuente (Factor, CC, Canal, Categoría y Empaque de cada material), CDs (CD y Regional de cada centro), Producción SKUs y Semanas.',
    aviso, ACTUALIZA.base_datos));
  const zona = crear('div', 'wip-rev-fecha');
  const faltan = faltanEnFuente(base.columnas, guardada);
  const v = { conservar: faltan.length > 0 };
  const seleccion = crear('p', 'wip-rev-rango wip-rev-seleccion');
  const pintarSeleccion = () => {
    const filas = base.columnas.fecha.length + (v.conservar ? faltan.length : 0);
    seleccion.replaceChildren(crear('b', undefined, 'Se guarda: '), `${plural(base.hojas.filter(h => h.filas).length, 'hoja', 'hojas')} (${plural(filas, 'fila', 'filas')}${v.conservar ? `, con ${plural(faltan.length, 'producto conservado', 'productos conservados')} en la hoja Fuente` : ''}).${cargaBase ? ` Reemplaza la Base Datos guardada (${cargaBase.archivo}, ${formatoMomento.format(new Date(cargaBase.creado_en))}).` : ''}`);
  };
  pintarSeleccion();
  if (faltan.length) {
    const ejemplos = faltan.slice(0, 8).map(x => `${x.material}${x.descripcion ? ` (${x.descripcion})` : ''}`).join(', ');
    const nota = crear('p', 'wip-rev-rango wip-rev-seleccion', `Este archivo no trae ${faltan.length > 1 ? `${faltan.length} productos que se registraron` : 'un producto que se registró'} en la app desde la revisión de SAP (aún no ${faltan.length > 1 ? 'están' : 'está'} en el Excel): ${ejemplos}${faltan.length > 8 ? '…' : ''}. Si no se conservan, SAP deja de montarlos hasta que estén en el Excel.`);
    nota.dataset.tipo = 'aviso';
    const marca = crear('label', 'wip-rev-check');
    const casilla = crear('input');
    casilla.type = 'checkbox'; casilla.id = 'cdRevConservar'; casilla.checked = v.conservar;
    casilla.addEventListener('change', () => { v.conservar = casilla.checked; pintarSeleccion(); });
    marca.append(casilla, `Conservar ${faltan.length > 1 ? 'esos productos' : 'ese producto'} en la hoja Fuente`);
    zona.append(nota, marca);
  } else if (cargaBase && !guardada) {
    const nota = crear('p', 'wip-rev-rango wip-rev-seleccion', 'No se pudo traer la Base Datos guardada para ver si tiene productos registrados en la app que este archivo no trae: si los hay, se pierden. Si no estás seguro, cancela y vuelve a subirlo.');
    nota.dataset.tipo = 'aviso';
    zona.append(nota);
  }
  zona.append(seleccion);
  const tabla = crear('table', 't1-tabla wip-rev-tabla cd-rev-actualiza');
  tabla.createCaption().textContent = 'Hojas de Base Datos';
  const cab = tabla.createTHead().insertRow();
  for (const [t, clase] of [['Hoja', ''], ['Filas', 'num'], ['Columnas', 'num']] as const) { const th = crear('th', clase || undefined, t); th.scope = 'col'; cab.append(th); }
  const cuerpo = tabla.createTBody();
  for (const h of base.hojas) {
    const tr = cuerpo.insertRow();
    const th = crear('th', undefined, h.nombre);
    th.scope = 'row';
    if (h.oculta) th.append(crear('small', undefined, 'oculta en el Excel'));
    tr.append(th, crear('td', 'num', cifra(h.filas)), crear('td', 'num', cifra(h.columnas)));
  }
  cuerpoDialogo.append(zona, tabla);
  botonGuardar.disabled = false;
  textoGuardar.textContent = 'Guardar Base Datos';
  elegirDias = () => ({ inventario: [], transitos: [], tablas: [], plantas: [], base: true, baseColumnas: v.conservar && faltan.length ? conservarEnFuente(base.columnas, faltan) : undefined });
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

interface Parte { tipo: 'inventario' | 'plantas' | 'transitos' | 'transitos_tablas' | 'base_datos' | 'viajes' | 'vttp' | TipoComplemento | TipoTablaJefa; nombre: string; gzip: ArrayBuffer; dias: number[] }
/** Una parte por mes; si un mes pesa demasiado, se parte en dos (y así hasta que quepa). */
async function armarPartes(tipo: Parte['tipo'], dias: readonly number[], deDias: (dias: Set<number>) => ColumnasInventario | ColumnasTransitos | ColumnasTablasTransitos | ColumnasComplemento | ColumnasViajes | ColumnasVttp): Promise<Parte[]> {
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
  const prefijo = tipo === 'transitos' ? 'Tránsitos ' : tipo === 'transitos_tablas' ? 'Tablas de Tránsitos ' : tipo === 'plantas' ? 'Plantas ' : tipo === 'viajes' ? 'Viajes ' : tipo === 'vttp' ? 'VTTP ' : esTablaJefa(tipo) ? `${TABLAS_JEFA[tipo].archivo} ` : '';
  for (const [mes, lista] of porMes) await armar(tipo === 'viajes' && mes === 'sin fecha' ? 'Viajes mantenidos a mano' : `${prefijo}${mes === 'sin fecha' ? 'sin fecha' : nombreMes(mes)}`, lista);
  return partes;
}

/**
 * La tabla llave → Hl de la hoja Tránsitos del «4. Tránsitos» como el bloque ZLTIC de un día: solo las llaves
 * (Ce. + material); la fila «Total general» de la tabla dinámica no se toma.
 */
const LLAVE_TRANSITO = /^[A-Z]{2}\d{2}\d+$/i;
function zlticDeTransitos(c: LecturaComplemento, dia: number): LecturaTablaJefa {
  const valores = c.valores.filter(x => LLAVE_TRANSITO.test(x.clave.trim()));
  return { tipo: 'zltic', dia: valores.map(() => dia), clave: valores.map(x => x.clave.trim().toUpperCase()), valor: valores.map(x => x.valor), repetidas: 0, descartadas: 0, enCero: 0, conTitulos: true };
}

/** Lo que se sube de cada formato, según lo elegido en la revisión, más los viajes y el VTTP si los hay. */
async function partesDe(l: LecturaFormato, dias: Eleccion): Promise<Parte[]> {
  const partes = await partesDelFormato(l, dias);
  for (const x of dias.viajes ?? []) if (x.filas.length) partes.push(...await armarPartes('viajes', [x.dia], () => columnasViajes(x.dia, x.filas)));
  const vt = dias.vttp;
  if (vt?.filas.length) partes.push(...await armarPartes('vttp', [vt.dia], () => columnasVttp(vt.dia, vt.filas)));
  for (const z of dias.zlticRearmados ?? []) {
    const l: LecturaTablaJefa = { tipo: 'zltic', dia: z.valores.map(() => z.dia), clave: z.valores.map(x => x.clave), valor: z.valores.map(x => x.valor), repetidas: 0, descartadas: 0, enCero: 0, conTitulos: true };
    if (z.valores.length) partes.push(...await armarPartes('zltic', [z.dia], s => columnasTablaJefa(l, s)));
  }
  return partes;
}
async function partesDelFormato(l: LecturaFormato, dias: Eleccion): Promise<Parte[]> {
  if (l.formato === 'vttp') return [];
  if ('complemento' in l) {
    const columnas = columnasComplemento(l.formato, dias.foto!, l.complemento);
    const partes: Parte[] = [{ tipo: l.formato, nombre: COMPLEMENTOS[l.formato].archivo, gzip: await comprimir(JSON.stringify(columnas)), dias: [dias.foto!] }];
    // La hoja Tránsitos del «4. Tránsitos» también como el ZLTIC de ese día (lo que la jefa pega en el 1.1).
    if (l.formato === 'transitos_llave' && dias.zlticDelArchivo) partes.push(...await armarPartes('zltic', [dias.foto!], s => columnasTablaJefa(zlticDeTransitos(l.complemento, dias.foto!), s)));
    return partes;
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
  if (l.formato === 'base_datos') return dias.base ? [{ tipo: 'base_datos', nombre: 'Base Datos', gzip: await comprimir(JSON.stringify(dias.baseColumnas ?? l.base.columnas)), dias: [0] }] : [];
  if (l.formato === 'sap') {
    const calculado = dias.sap;
    return calculado ? armarPartes('inventario', dias.inventario, s => inventarioDeDias(calculado, s)) : [];
  }
  if (l.formato === 'plantas_sap') {
    const calculado = dias.plantasSap;
    return calculado ? armarPartes('plantas', dias.plantas, s => inventarioDeDias(calculado, s)) : [];
  }
  const lectura = l.lectura;
  return [
    ...await armarPartes('inventario', dias.inventario, s => inventarioDeDias(lectura.columnas, s)),
    ...(lectura.transitos ? await armarPartes('transitos', dias.transitos, s => transitosDeDias(lectura.transitos!.columnas, s)) : []),
    ...(lectura.tablas ? await armarPartes('transitos_tablas', dias.tablas, s => tablasDeDias(lectura.tablas!.columnas, s)) : []),
    ...(lectura.plantas ? await armarPartes('plantas', dias.plantas, s => inventarioDeDias(lectura.plantas!.columnas, s)) : []),
  ];
}

/**
 * Lo guardado como referencia, con los datos de cada material de Base Datos (hoja Fuente) por encima, como el Excel, y
 * la regional de cada centro (hoja CDs), con la que el plan TMS sabe qué destinos son de la Regional Norte.
 */
function conBaseDatos(r: ReferenciasPlantas, base: ColumnasBaseDatos | null): ReferenciasPlantas {
  const m = maestrosBaseDatos(base);
  if (!m) return r;
  const regionales: Record<string, string> = {};
  for (const [k, x] of m.centro) if (x.regional) regionales[k.toUpperCase()] = x.regional;
  const materiales = { ...r.materiales };
  for (const [k, x] of m.material) {
    const y = { ...materiales[k] };
    if (x.factor) y.factor = x.factor;
    if (x.cc) y.cc = x.cc;
    if (x.canal) y.canal = x.canal;
    if (x.categoria) y.categoria = x.categoria;
    if (x.empaque) y.empaque = x.empaque;
    materiales[k] = y;
  }
  return { ...r, materiales, regionales };
}

/** Sube un archivo (con su revisión) y devuelve el mensaje de cómo terminó. */
/** Lo que dejó una subida: el mensaje y, si fue un archivo de SAP, los días que guardó y los que ya había. */
interface ResultadoSubida {
  texto: string; tipo: TipoAviso;
  sap?: { inventario: number[]; plantas: number[]; ya: { inventario: Set<number>; plantas: Set<number> } };
}
/** Las tablas del día de la tarjeta de Tránsitos. */
const TABLAS_DEL_DIA = ['zltic', 'tms_cd', 'tms_plantas'] as const;

async function subir(archivo: File | undefined): Promise<ResultadoSubida | null> {
  if (subiendo || !archivo) return null;
  subiendo = true;
  altasDeLaSubida = [];
  despuesDeLaSubida = [];
  fallosDeLaSubida = [];
  pintarFormatos();
  const boton = pedido;
  let problema = '', listo = '', faltante = '', cancelado = false;
  let sap: ResultadoSubida['sap'];
  let verDia: number | null = null;
  const guardadas: string[] = [];
  try {
    if (!estados) await refrescar();
    if (!estados) throw new Error('no se pudo consultar lo que ya está guardado. Revisa la conexión y vuelve a intentar.');
    avance(`Leyendo ${archivo.name}… 0 %`, '', 0);
    const guardadosP = diasGuardados();
    const referencias = guardadosP.then(g => conBaseDatos(referenciasPlantas(g.columnasPlantas, g.columnas), g.columnasBase));
    const [lectura, guardados] = await Promise.all([
      leerEnSegundoPlano(archivo, f => avance(`Leyendo ${archivo.name}… ${Math.round(f * 100)} %`, '', f), referencias),
      guardadosP,
    ]);
    const nombreLeido = lectura.formato === 'tablas_jefa' ? lectura.tablas.map(t => TABLAS_JEFA[t.tipo].archivo).join(', ') : nombreFormato(lectura.formato === 'plantas_sap' ? 'plantas' : lectura.formato);
    // Con el botón de Inventario SAP se suben los dos archivos de SAP (el de los CD y el de las plantas).
    const trae = (f: FormatoPedido) => (lectura.formato === 'tablas_jefa' ? lectura.tablas.some(t => t.tipo === f)
      : lectura.formato === 'plantas_sap' || lectura.formato === 'plantas' ? f === 'plantas' || f === 'sap' : lectura.formato === f);
    const aviso = pedido && !trae(pedido) ? `Lo subiste con el botón de «${nombreFormato(pedido)}», pero este archivo es «${nombreLeido}»: se guarda como «${nombreLeido}». Si no es lo que querías, cancela.` : '';
    avance(`Revisa lo que se va a guardar de ${archivo.name} (${nombreLeido})…`);
    const dias = 'complemento' in lectura ? await revisarComplemento(archivo.name, lectura.formato, lectura.complemento, guardados.columnas, aviso, { data: lectura.data, vttp: lectura.vttp })
      : lectura.formato === 'vttp' ? await revisarVttp(archivo.name, lectura.vttp, aviso)
      : lectura.formato === 'tablas_jefa' ? await revisarTablasJefa(archivo.name, lectura.tablas, guardados, aviso, lectura.datosRegional, lectura.viajes)
        : lectura.formato === 'sap' ? await revisarSap(archivo.name, lectura.sap, guardados, aviso)
        : lectura.formato === 'plantas_sap' ? await revisarPlantasSap(archivo.name, lectura.sap, guardados, aviso, referencias)
        : lectura.formato === 'base_datos' ? await revisarBaseDatos(archivo.name, lectura.base, aviso, guardados.columnasBase)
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
        if (respuesta.status === 401) { location.replace('/'); return null; }
        const cuerpo = await respuesta.json().catch(() => ({}));
        if (!respuesta.ok) { problema = `${cuerpo.error || 'no se pudo guardar.'}${guardadas.length ? ` Sí quedaron guardados: ${guardadas.join(', ')}.` : ''}`; break; }
        guardadas.push(p.nombre);
      }
      if (!problema) {
        listo = dias.confirmacion ?? `Se guardó ${archivo.name} como «${nombreLeido}».`;
        // Tránsitos: avisa qué tabla del día no quedó (ZLTIC, TMS CD o TMS Plantas).
        if (lectura.formato === 'tablas_jefa' && (boton === 'zltic' || lectura.tablas.some(t => (TABLAS_DEL_DIA as readonly string[]).includes(t.tipo)))) {
          const trae = new Set(lectura.tablas.map(t => t.tipo));
          const noTrae = TABLAS_DEL_DIA.filter(t => !trae.has(t)).map(t => TABLAS_JEFA[t].archivo);
          const sinDias = TABLAS_DEL_DIA.filter(t => trae.has(t) && !dias.jefa?.[t]?.length).map(t => TABLAS_JEFA[t].archivo);
          faltante = [
            noTrae.length ? `No se guardó ${enLista(noTrae)}: este archivo no ${noTrae.length > 1 ? 'las trae' : 'la trae'}${lectura.tablas.some(t => t.listado) ? ' (el Tran de SAP solo trae Tránsito; TMS CD y TMS Plantas salen del plan TMS del correo, «TMS Shipment Plan T1 dd de <Mes>.xlsb»)' : lectura.tablas.some(t => t.plan) ? ' (el plan TMS trae TMS CD y TMS Plantas; Tránsito sale del Tran de SAP)' : ''}. Súbe${noTrae.length > 1 ? 'las' : 'la'} con ${noTrae.length > 1 ? 'sus botones' : 'su botón'} cuando ${noTrae.length > 1 ? 'las tengas' : 'la tengas'}.` : '',
            sinDias.length ? `No se guardó ${enLista(sinDias)}: esos días ya tenían datos y elegiste no reemplazarlos.` : '',
          ].filter(Boolean).join(' ');
        }
        if (lectura.formato === 'sap' || lectura.formato === 'plantas_sap') sap = { inventario: dias.inventario, plantas: dias.plantas, ya: { inventario: guardados.inventario, plantas: guardados.plantas } };
      }
      verDia = dias.verDia ?? null;
    }
  } catch (error) {
    problema = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
  } finally {
    subiendo = false;
    pedido = null;
    entradaArchivo.value = '';
  }
  await Promise.all([guardandoBase, guardandoPendiente]);
  const enBase = textoAgregados(altasDeLaSubida), enPendientes = textoDespues(despuesDeLaSubida)
    + (fallosDeLaSubida.length ? ` No ${fallosDeLaSubida.length > 1 ? 'quedaron' : 'quedó'} en «SKU pendientes» (vuelve a subir el archivo para dejar${fallosDeLaSubida.length > 1 ? 'los' : 'lo'} para después): ${fallosDeLaSubida.join('; ')}.` : '');
  await refrescar();
  if (!cancelado || enBase) recargarVistas(problema || cancelado ? null : verDia);
  return problema ? { texto: `No se guardó ${archivo.name}: ${problema}${enBase}${enPendientes}`, tipo: 'error' }
    : cancelado ? { texto: `No se guardó ${enBase ? 'el inventario de' : 'nada de'} ${archivo.name}: cancelaste la revisión.${enBase}${enPendientes}`, tipo: 'aviso' }
      : listo ? { texto: `${[listo, faltante].filter(Boolean).join(' ')}${enPendientes}`, tipo: faltante ? 'aviso' : 'ok', sap } : null;
}

/**
 * Sube los archivos elegidos uno tras otro, cada uno con su revisión y con el botón de la tarjeta que se usó (en la de
 * Inventario SAP se eligen juntos el de los CD y el de las plantas). Al final quedan los mensajes de todos.
 */
async function subirArchivos(archivos: readonly File[]) {
  const boton = pedido;
  const resultados: ResultadoSubida[] = [];
  const mostrar = () => avance(resultados.map(x => x.texto).join(' '),
    resultados.some(x => x.tipo === 'error') ? 'error' : resultados.some(x => x.tipo === 'aviso') ? 'aviso' : 'ok');
  // Inventario SAP: cada día lleva el archivo de los CD y el de las plantas; si queda uno solo, se avisa.
  const sapCd = new Set<number>(), sapPlantas = new Set<number>();
  let ya: { inventario: Set<number>; plantas: Set<number> } | null = null;
  for (const archivo of archivos) {
    pedido = boton;
    const r = await subir(archivo);
    if (!r) continue;
    resultados.push(r);
    if (r.sap) { ya ??= r.sap.ya; r.sap.inventario.forEach(d => sapCd.add(d)); r.sap.plantas.forEach(d => sapPlantas.add(d)); }
    mostrar();
  }
  if (ya) {
    const sinPlantas = [...sapCd].filter(d => !sapPlantas.has(d) && !ya.plantas.has(d)).sort((a, b) => a - b);
    const sinCd = [...sapPlantas].filter(d => !sapCd.has(d) && !ya.inventario.has(d)).sort((a, b) => a - b);
    if (sinPlantas.length) resultados.push({ texto: `No se ha guardado el inventario de las plantas (ZEXI Plantas) del ${enLista(sinPlantas.map(fecha))}: súbelo con el botón de Inventario SAP.`, tipo: 'aviso' });
    if (sinCd.length) resultados.push({ texto: `No se ha guardado el inventario de los CD (ZEXI) del ${enLista(sinCd.map(fecha))}: súbelo con el botón de Inventario SAP.`, tipo: 'aviso' });
    if (sinPlantas.length || sinCd.length) mostrar();
  }
  pedido = null;
}
entradaArchivo.addEventListener('change', () => void subirArchivos([...(entradaArchivo.files ?? [])]));
// Si se abre el selector y se cierra sin elegir archivo, el próximo archivo no queda atado a ese botón.
entradaArchivo.addEventListener('cancel', () => { pedido = null; });

/** Lo que Walle trajo de Descargas («sube el ZEXI»): se sube con el botón de su tarjeta y la revisión de siempre. */
async function subirLoDeSora() {
  if (!tomarPedidoSora()?.valores.subir) return;
  const grupos = await tomarSubida();
  if (!grupos?.length) { avance('Walle no alcanzó a dejar los archivos de Descargas: pídeselo otra vez.', 'aviso'); return; }
  for (const g of grupos) {
    const formato = FORMATOS.find(f => f.formato === g.formato)?.formato;
    if (!formato) continue;
    pedido = formato;
    await subirArchivos(g.archivos);
  }
}

void refrescar().then(subirLoDeSora);

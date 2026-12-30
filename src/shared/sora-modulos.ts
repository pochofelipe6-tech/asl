// Los módulos de la app vistos por Walle (src/shared/sora.ts): qué datos tiene cada uno, cómo se llaman (con sus
// sinónimos) y cómo se calculan, con las mismas fórmulas de cada página. Las filas son las mismas que arma cada módulo.
import { CDS_PLANTA, GERENCIA_DE_CD, LIMITES_OCUPACION, calcularInventario } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';
import { nombreCentro, nombreDestino } from './estibas.ts';
import type { DocumentoEstibas } from './estibas.ts';
import { NOMBRE_GRUPO } from './bajas.ts';
import type { FilaBaja } from './bajas.ts';
import type { FilaWip } from './wip.ts';
import type { FilaFms } from './ofe.ts';
import { formatear, normalizar, textoDia, textoMes } from './sora.ts';
import type { EntradaGlosario, Linea, Medida, MaterialEstado, Pagina, Vista } from './sora.ts';
import { diaDeIso, isoDeDia } from './t1.ts';

// ---------- Ayudas ----------

const suma = <T>(valor: (f: T) => number | null) => (filas: readonly T[]) => { let s = 0; for (const f of filas) s += valor(f) ?? 0; return s; };
const promedio = <T>(valor: (f: T) => number | null) => (filas: readonly T[]) => {
  let s = 0, n = 0;
  for (const f of filas) { const v = valor(f); if (v !== null && Number.isFinite(v)) { s += v; n++; } }
  return n ? s / n : null;
};
const entre = (a: number, b: number) => (b ? a / b : null);
/** Último día con datos y el anterior. */
function ultimosDias<T>(filas: readonly T[], dia: (f: T) => number): [number | null, number | null] {
  let u = -Infinity, a = -Infinity;
  for (const f of filas) { const d = dia(f); if (d > u) { a = u; u = d; } else if (d < u && d > a) a = d; }
  return [Number.isFinite(u) ? u : null, Number.isFinite(a) ? a : null];
}
const inicioMes = (d: number) => diaDeIso(`${isoDeDia(d).slice(0, 7)}-01`);
const variacion = (hoy: number, antes: number | null, f: 'hl' | 'pct') => {
  if (antes === null || !antes) return '';
  if (f === 'pct') { const p = (hoy - antes) * 100; return ` (${p >= 0 ? '+' : '−'}${Math.abs(p).toLocaleString('es-CO', { maximumFractionDigits: 1 })} pts vs. el día anterior)`; }
  const p = (hoy - antes) / antes * 100;
  return ` (${p >= 0 ? '+' : '−'}${Math.abs(p).toLocaleString('es-CO', { maximumFractionDigits: 1 })} % vs. el día anterior)`;
};
const millones = (v: number) => `${v < 0 ? '−' : ''}$${(Math.abs(v) / 1e6).toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} M`;

// ---------- Inventario Regional Norte ----------

const PLANTAS = new Set(CDS_PLANTA);
/** Capacidad: una por CD y día (la mayor de sus filas), sumada entre CD y días, como la hoja Ocupación. */
function capacidad(filas: readonly FilaInventario[]): number {
  const porCd = new Map<string, number>();
  for (const f of filas) { const k = `${f.cd}|${f.fecha}`; porCd.set(k, Math.max(porCd.get(k) ?? 0, f.capacidad)); }
  let s = 0;
  for (const c of porCd.values()) s += c;
  return s;
}
/** TSO por SKU (PT Piso − FRC) con las filas sumadas por CD, centro y material, como la pestaña TSO. */
function tso(filas: readonly FilaInventario[], signo: 'faltante' | 'sobrante'): number {
  const g = new Map<string, number>();
  for (const f of filas) { const k = `${f.fecha}|${f.cd}|${f.centro}|${f.codigo}`; g.set(k, (g.get(k) ?? 0) + f.piso - f.frc); }
  let s = 0;
  for (const v of g.values()) if (signo === 'faltante' ? v < 0 : v > 0) s += v;
  return s;
}

export function vistaInventario(filas: readonly FilaInventario[]): Vista<FilaInventario> {
  // Los códigos de centro (AV13…) también nombran su CD.
  const alias = new Map<string, string>();
  for (const f of filas) if (f.centro && !alias.has(normalizar(f.centro))) alias.set(normalizar(f.centro), f.cd);
  const total = suma<FilaInventario>(f => f.total);
  const medidas: Medida<FilaInventario>[] = [
    { clave: 'inventario', nombre: 'Inventario total', formato: 'hl', tiempo: 'foto', calcular: total, formula: 'Total HL = PT Piso + Calidad + Bloqueado.',
      sinonimos: ['inventario', 'inventario total', 'total hl', 'hl', 'hectolitros', 'stock', 'existencias', 'existencia', 'cuanto producto', 'mercancia', 'producto terminado'] },
    { clave: 'piso', nombre: 'PT Piso', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.piso), formula: 'PT Piso: libre utilización del ZEXI, en HL.',
      sinonimos: ['piso', 'pt piso', 'inventario en piso', 'producto en piso', 'libre utilizacion', 'libre', 'disponible', 'inventario disponible'] },
    { clave: 'calidad', nombre: 'Calidad', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.calidad), altoEsBueno: false, formula: 'Calidad: inventario en control de calidad del ZEXI, en HL.',
      sinonimos: ['calidad', 'control de calidad', 'en calidad', 'retenido', 'inventario en calidad'] },
    { clave: 'bloqueado', nombre: 'Bloqueado', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.bloqueado), altoEsBueno: false, formula: 'Bloqueado: inventario bloqueado del ZEXI, en HL.',
      sinonimos: ['bloqueado', 'bloqueados', 'inventario bloqueado', 'bloqueo'] },
    { clave: 'transitos', nombre: 'Tránsitos', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.transitos), formula: 'Tránsitos: producto en camino al CD (sale del Tran de SAP), en HL.',
      sinonimos: ['transitos', 'transito', 'en transito', 'en camino', 'inventario en transito', 'zltic'] },
    { clave: 'frc', nombre: 'FRC', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.frc), formula: 'FRC: pronóstico de venta del día, en HL.',
      sinonimos: ['frc', 'forecast', 'pronostico', 'demanda', 'venta proyectada', 'venta esperada', 'proyeccion'] },
    { clave: 'tms', nombre: 'TMS', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.tms), formula: 'TMS: lo programado en el plan TMS del día, en HL.',
      sinonimos: ['tms', 'plan tms', 'programado', 'programacion', 'plan de transporte'] },
    { clave: 'tmsD1', nombre: 'TMS D+1', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.tmsD1), formula: 'TMS D+1: el plan TMS del día siguiente, en HL.',
      sinonimos: ['tms d1', 'tms de manana', 'tms del dia siguiente', 'tms manana', 'plan de manana'] },
    { clave: 'so', nombre: 'SO (sell out)', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.so), formula: 'SO: sell out (venta) del día.',
      sinonimos: ['so', 'sell out', 'sellout', 'venta', 'ventas', 'venta del dia', 'vendido', 'se vendio'] },
    { clave: 'soMtd', nombre: 'SO MTD', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.soMtd), formula: 'SO MTD: sell out acumulado del mes.',
      sinonimos: ['so mtd', 'sell out mtd', 'venta del mes', 'ventas del mes', 'venta acumulada', 'ventas acumuladas', 'so acumulado'] },
    { clave: 'noShow', nombre: 'No Show', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.noShow), altoEsBueno: false, formula: 'No Show del día (columna AJ de la hoja ZEXI).',
      sinonimos: ['no show', 'noshow', 'no shows'] },
    { clave: 'noShowMtd', nombre: 'No Show MTD', formato: 'hl', tiempo: 'foto', calcular: suma(f => f.noShowMtd), altoEsBueno: false, formula: 'No Show acumulado del mes.',
      sinonimos: ['no show mtd', 'no show del mes', 'no show acumulado', 'noshow mtd'] },
    { clave: 'capacidad', nombre: 'Capacidad', formato: 'hl', tiempo: 'foto', calcular: capacidad, formula: 'Capacidad de cada CD (Capacidades País), sumada.',
      sinonimos: ['capacidad', 'capacidad de almacenamiento', 'espacio', 'capacidad instalada'] },
    { clave: 'ocupacion', nombre: 'Ocupación', formato: 'pct', tiempo: 'foto', altoEsBueno: false,
      calcular: f => entre(total(f), capacidad(f)), formula: `Ocupación = Total HL ÷ capacidad del CD, como la hoja Ocupación (verde por debajo de ${LIMITES_OCUPACION[0] * 100} %, rojo desde ${LIMITES_OCUPACION[1] * 100} %).`,
      sinonimos: ['ocupacion', 'porcentaje de ocupacion', 'porciento de ocupacion', 'ocupado', 'que tan lleno', 'llenura', 'nivel de ocupacion', 'ocupacion de bodega'] },
    { clave: 'ocupacionTransitos', nombre: 'Ocupación con tránsitos', formato: 'pct', tiempo: 'foto', altoEsBueno: false,
      calcular: f => entre(total(f) + suma<FilaInventario>(x => x.transitos)(f), capacidad(f)), formula: 'Ocupación con tránsitos = (Total HL + Tránsitos) ÷ capacidad.',
      sinonimos: ['ocupacion con transitos', 'ocupacion mas transitos', 'ocupacion incluyendo transitos'] },
    { clave: 'dc', nombre: 'DC (días de cobertura)', formato: 'dias', tiempo: 'foto',
      calcular: f => entre(total(f), suma<FilaInventario>(x => x.frc)(f)), formula: 'DC = Total HL ÷ FRC del día, como la hoja Ocupación.',
      sinonimos: ['dc', 'dias de cobertura', 'cobertura', 'dias de inventario', 'dias de venta', 'cobertura en dias'] },
    { clave: 'dcPiso', nombre: 'DC piso', formato: 'dias', tiempo: 'foto',
      calcular: f => entre(suma<FilaInventario>(x => x.piso)(f), suma<FilaInventario>(x => x.frc)(f)), formula: 'DC piso = PT Piso ÷ FRC, como la pestaña Cobertura.',
      sinonimos: ['dc piso', 'cobertura de piso', 'cobertura piso', 'dias de piso'] },
    { clave: 'safety', nombre: 'Safety Stock', formato: 'dias', tiempo: 'foto', calcular: promedio(f => f.safety), formula: 'Safety Stock: días de cobertura mínimos (promedio de los SKU).',
      sinonimos: ['safety', 'safety stock', 'stock de seguridad', 'inventario de seguridad', 'stock minimo'] },
    { clave: 'maximo', nombre: 'Stock Máx', formato: 'dias', tiempo: 'foto', calcular: promedio(f => f.maximo), formula: 'Stock Máx: días de cobertura máximos (promedio de los SKU).',
      sinonimos: ['stock maximo', 'stock max', 'inventario maximo', 'maximo de inventario'] },
    { clave: 'faltante', nombre: 'Faltante TSO', formato: 'hl', tiempo: 'foto', calcular: f => tso(f, 'faltante'), altoEsBueno: true, formula: 'TSO = PT Piso − FRC por SKU; el faltante suma los negativos (pestaña TSO).',
      sinonimos: ['faltante', 'faltantes', 'faltante tso', 'tso faltante', 'lo que falta', 'deficit'] },
    { clave: 'sobrante', nombre: 'Sobrante TSO', formato: 'hl', tiempo: 'foto', calcular: f => tso(f, 'sobrante'), altoEsBueno: false, formula: 'TSO = PT Piso − FRC por SKU; el sobrante suma los positivos (pestaña TSO).',
      sinonimos: ['sobrante', 'sobrantes', 'sobrante tso', 'tso sobrante', 'lo que sobra'] },
    { clave: 'tso', nombre: 'TSO neto', formato: 'hl', tiempo: 'foto', calcular: f => tso(f, 'faltante') + tso(f, 'sobrante'), formula: 'TSO neto = PT Piso − FRC (faltantes y sobrantes).',
      sinonimos: ['tso', 'tso neto'] },
    { clave: 'unidades', nombre: 'Unidades', formato: 'entero', tiempo: 'foto', calcular: suma(f => f.unidades), formula: 'Unidades: Total General del ZEXI en su unidad de medida.',
      sinonimos: ['unidades', 'unidad', 'total general'] },
  ];
  const vista: Vista<FilaInventario> = {
    id: 'inventario', nombre: 'Inventario Regional Norte', ruta: '/inventario',
    claves: ['inventario', 'inventario regional', 'inventario regional norte', 'zexi', 'modulo de inventario'],
    fuente: 'Inventario Regional Norte (ZEXI, Tran, TMS y forecast cargados)',
    filas, dia: f => f.fecha, medidas, porDefecto: 'inventario', conteo: 'foto',
    vigilar: ['inventario', 'piso', 'transitos', 'frc', 'tms', 'ocupacion', 'dc'],
    dimensiones: [
      { clave: 'cd', nombre: 'CD', plural: 'CD', valor: f => f.cd, alias },
      { clave: 'producto', nombre: 'SKU', plural: 'SKU', valor: f => `${f.codigo} · ${f.descripcion}`, porPalabras: { codigo: f => f.codigo } },
      { clave: 'categoria', nombre: 'Categoría', plural: 'categorías', valor: f => f.categoria },
      { clave: 'canal', nombre: 'Canal', plural: 'canales', valor: f => f.canal },
      { clave: 'empaque', nombre: 'Empaque', plural: 'empaques', valor: f => f.empaque },
      { clave: 'portafolio', nombre: 'Portafolio', plural: 'portafolios', valor: f => f.portafolio },
      { clave: 'gerencia', nombre: 'Gerencia', plural: 'gerencias', valor: f => GERENCIA_DE_CD[f.cd] ?? '' },
    ],
    base: filtraCd => (filtraCd ? null : f => !PLANTAS.has(f.cd)),
    estados: [
      { clave: 'quiebre', nombre: 'En quiebre', explicacion: 'Quiebre: SKU con FRC y sin PT Piso ese día (pestaña Cobertura).',
        sinonimos: ['quiebre', 'quiebres', 'en quiebre', 'quebrado', 'quebrados', 'agotado', 'agotados', 'sin inventario', 'stock out', 'en cero', 'sin piso'] },
      { clave: 'bajo', nombre: 'Bajo safety', explicacion: 'Bajo safety: DC piso (PT Piso ÷ FRC) menor que su Safety Stock (en el ZEXI, OOR «SO»).',
        sinonimos: ['bajo safety', 'bajo el safety', 'por debajo del safety', 'debajo del safety', 'bajo safety stock', 'bajo stock de seguridad', 'por debajo del stock de seguridad', 'en so', 'estado so', 'bajo el minimo', 'por debajo del minimo', 'bajo minimo'] },
      { clave: 'sobre', nombre: 'Sobre el máximo', explicacion: 'Sobre el máximo: DC piso mayor que su Stock Máx (en el ZEXI, OOR «OS»).',
        sinonimos: ['sobre el maximo', 'sobre maximo', 'por encima del maximo', 'encima del maximo', 'sobre stock', 'sobrestock', 'sobreinventario', 'sobre inventario', 'en os', 'estado os', 'exceso de inventario', 'excedido', 'excedidos'] },
      { clave: 'rango', nombre: 'En rango', explicacion: 'En rango: DC piso entre el Safety Stock y el Stock Máx (en el ZEXI, OOR «OT»).',
        sinonimos: ['en rango', 'dentro del rango', 'en ot', 'estado ot', 'en objetivo'] },
      { clave: 'sinFrc', nombre: 'Sin FRC', explicacion: 'Sin FRC: SKU sin pronóstico ese día.', sinonimos: ['sin frc', 'sin forecast', 'sin pronostico'] },
    ],
    columnasEstado: [{ titulo: 'PT Piso', formato: 'hl' }, { titulo: 'FRC', formato: 'hl' }, { titulo: 'DC piso', formato: 'dias' }, { titulo: 'Safety', formato: 'dias' }, { titulo: 'Stock máx', formato: 'dias' }],
    materialesEnEstado: (filasDia, dia, filtraCd): MaterialEstado[] => {
      const cds = filtraCd ? [...new Set(filasDia.map(f => f.cd))] : undefined;
      return calcularInventario(filasDia, { dia, cds }).cobertura.materiales.map(m => ({
        cd: m.cd, codigo: m.codigo, descripcion: m.descripcion, estado: m.estado, columnas: [m.piso, m.frc, m.dcPiso, m.safety, m.maximo],
      }));
    },
    seguimiento: () => {
      const [d, antes] = ultimosDias(filas, f => f.fecha);
      if (d === null) return [];
      const r = calcularInventario(filas, { dia: d });
      const p = antes !== null ? calcularInventario(filas, { dia: antes }) : null;
      const reg = r.ocupacion.regional;
      const lineas: Linea[] = [
        { texto: `Inventario regional (sin plantas) del ${textoDia(d)}: ${formatear(reg.total, 'hl')}${variacion(reg.total, p?.ocupacion.regional.total ?? null, 'hl')}.`, nivel: 'info', principal: true },
      ];
      if (reg.ocupacion !== null) lineas.push({ texto: `Ocupación regional: ${formatear(reg.ocupacion, 'pct')}${variacion(reg.ocupacion, p?.ocupacion.regional.ocupacion ?? null, 'pct')}.`, nivel: reg.ocupacion >= LIMITES_OCUPACION[1] ? 'alerta' : 'info', principal: true });
      const rojos = r.ocupacion.porCd.filter(o => o.ocupacion !== null && o.ocupacion >= LIMITES_OCUPACION[1]).sort((a, b) => b.ocupacion! - a.ocupacion!);
      lineas.push(rojos.length
        ? { texto: `CD en rojo de ocupación (desde ${LIMITES_OCUPACION[1] * 100} %): ${rojos.map(o => `${o.cd} ${formatear(o.ocupacion, 'pct')}`).join(', ')}.`, nivel: 'alerta' }
        : { texto: `Ningún CD en rojo de ocupación (desde ${LIMITES_OCUPACION[1] * 100} %).`, nivel: 'bien' });
      if (reg.dc !== null) {
        const conDc = r.ocupacion.porCd.filter(o => o.dc !== null).sort((a, b) => a.dc! - b.dc!);
        lineas.push({ texto: `DC regional: ${formatear(reg.dc, 'dias')}${conDc[0] ? `; el más bajo, ${conDc[0].cd} con ${formatear(conDc[0].dc, 'dias')}` : ''}.`, nivel: 'info' });
      }
      const c = r.cobertura.conteo;
      lineas.push({ texto: `SKU en quiebre: ${c.quiebre} · bajo safety: ${c.bajo} · sobre el máximo: ${c.sobre} · en rango: ${c.rango}.`, nivel: c.quiebre ? 'alerta' : 'bien' });
      lineas.push({ texto: `Tránsitos: ${formatear(reg.transitos, 'hl')} · FRC del día: ${formatear(reg.frc, 'hl')} · TMS: ${formatear(reg.tms, 'hl')}.`, nivel: 'info' });
      // Un dato en 0 que el día anterior sí tenía suele ser un archivo que aún no se sube.
      const pr = p?.ocupacion.regional;
      const faltan = pr ? ([['transitos', 'Tránsitos', 'el Tran de SAP (tarjeta Tránsito)'], ['frc', 'FRC', 'el forecast'], ['tms', 'TMS', 'el plan TMS']] as const)
        .filter(([k]) => !reg[k] && pr[k]) : [];
      for (const [, nombre, archivo] of faltan) lineas.push({ texto: `${nombre} en 0 el ${textoDia(d)} (el día anterior sí tenía): puede faltar subir ${archivo} en Carga de datos.`, nivel: 'alerta' });
      return lineas;
    },
  };
  return vista;
}

// ---------- Control de estibas ----------

const nombreCd = (codigo: string) => nombreCentro(codigo).replace(/\s*\([^)]*\)$/, '');
export function vistaEstibas(documentos: readonly DocumentoEstibas[]): Vista<DocumentoEstibas> {
  const alias = new Map<string, string>();
  for (const g of documentos) if (g.centro) alias.set(normalizar(g.centro), nombreCd(g.centro));
  return {
    id: 'estibas', nombre: 'Control de estibas', ruta: '/estibas',
    claves: ['estibas', 'control de estibas', 'control estibas', 'z45', 'facturacion de estibas'],
    fuente: 'Control de estibas (Z45 de SAP)',
    filas: documentos, dia: g => g.fecha, porDefecto: 'estibasCarga', conteo: 'flujo',
    vigilar: ['facturas', 'estibasCarga', 'vacias'],
    medidas: [
      { clave: 'facturas', nombre: 'Facturas', formato: 'entero', tiempo: 'flujo', calcular: g => g.length, formula: 'Facturas únicas (Doc. mat.) registradas en SAP.',
        sinonimos: ['facturas', 'factura', 'facturas generadas', 'documentos', 'documentos facturados', 'numero de facturas', 'cantidad de facturas'] },
      { clave: 'estibasCarga', nombre: 'Estibas facturadas', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.requeridas), formula: 'Estibas facturadas = estibas de envases + plástico cola.',
        sinonimos: ['estibas', 'estibas facturadas', 'estibas de carga', 'total de estibas', 'carga facturada', 'estibas requeridas'] },
      { clave: 'cajasSolas', nombre: 'Estibas de cajas plásticas', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.plasticoCola), formula: 'Cajas plásticas facturadas sin envases asociados (plástico cola), en estibas.',
        sinonimos: ['cajas plasticas', 'estibas de cajas plasticas', 'plastico cola', 'cola', 'cajas solas', 'cajas facturadas solas', 'estibas de cola'] },
      { clave: 'vacias', nombre: 'Estibas vacías', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.maderaSuelta), altoEsBueno: false, formula: 'Estibas de madera facturadas de más frente a la carga.',
        sinonimos: ['vacias', 'estibas vacias', 'estibas vacias facturadas', 'madera vacia', 'madera suelta', 'estibas de madera vacias', 'madera adicional'] },
      { clave: 'envases', nombre: 'Estibas de envases', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.estibasEnvases), formula: 'Estibas que piden los envases facturados.',
        sinonimos: ['envases', 'estibas de envases', 'envase'] },
      { clave: 'madera', nombre: 'Estibas de madera', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.madera), formula: 'Estibas de madera facturadas.',
        sinonimos: ['madera', 'estibas de madera', 'madera facturada'] },
      { clave: 'maderaFaltante', nombre: 'Estibas de madera faltantes', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.maderaFaltante), altoEsBueno: false, formula: 'Estibas de madera que faltan frente a la carga.',
        sinonimos: ['madera faltante', 'estibas faltantes', 'faltante de madera'] },
      { clave: 'plasticas', nombre: 'Estibas plásticas', formato: 'entero', tiempo: 'flujo', calcular: suma(g => g.estibasPlasticas),
        sinonimos: ['estibas plasticas', 'estiba plastica'] },
    ],
    dimensiones: [
      { clave: 'cd', nombre: 'CD de origen', plural: 'CD', valor: g => nombreCd(g.centro), alias },
      { clave: 'planta', nombre: 'Planta destino', plural: 'plantas', valor: g => nombreDestino(g.destino) },
      { clave: 'documento', nombre: 'Factura', plural: 'facturas', valor: g => g.documento, numerica: true },
    ],
    seguimiento: () => {
      const [d] = ultimosDias(documentos, g => g.fecha);
      if (d === null) return [];
      const desde = inicioMes(d);
      const mes = documentos.filter(g => g.fecha >= desde && g.fecha <= d);
      const porCd = new Map<string, number>();
      for (const g of mes) porCd.set(nombreCd(g.centro), (porCd.get(nombreCd(g.centro)) ?? 0) + g.maderaSuelta);
      const top = [...porCd].sort((a, b) => b[1] - a[1])[0];
      return [
        { texto: `${textoMes(isoDeDia(d).slice(0, 7))} (hasta el ${textoDia(d)}): ${mes.length.toLocaleString('es-CO')} facturas, ${formatear(suma<DocumentoEstibas>(g => g.requeridas)(mes), 'entero')} estibas facturadas.`, nivel: 'info' },
        { texto: `Estibas vacías: ${formatear(suma<DocumentoEstibas>(g => g.maderaSuelta)(mes), 'entero')}${top && top[1] ? `; más en ${top[0]} (${formatear(top[1], 'entero')})` : ''}.`, nivel: top && top[1] ? 'alerta' : 'bien' },
      ];
    },
  };
}

// ---------- Bajas ----------

export function vistaBajas(filas: readonly FilaBaja[]): Vista<FilaBaja> {
  const alias = new Map<string, string>();
  for (const f of filas) if (f.centro && f.cd) alias.set(normalizar(f.centro), f.cd);
  const valor = suma<FilaBaja>(f => f.valor);
  return {
    id: 'bajas', nombre: 'Bajas', ruta: '/bajas',
    claves: ['bajas', 'modulo de bajas', 'dadas de baja'],
    fuente: 'Bajas (movimientos de SAP; las anulaciones restan)',
    filas, dia: f => f.fecha, porDefecto: 'valor', conteo: 'flujo',
    vigilar: ['valor', 'movimientos'],
    medidas: [
      { clave: 'valor', nombre: 'Valor de bajas', formato: 'pesos', tiempo: 'flujo', calcular: valor, altoEsBueno: false, formula: 'Valor neto en pesos: las anulaciones y entradas restan.',
        sinonimos: ['bajas', 'baja', 'valor', 'valor de bajas', 'valor de las bajas', 'perdida', 'perdidas', 'plata', 'dinero', 'pesos', 'costo', 'monto', 'cuanto se perdio', 'valor neto'] },
      { clave: 'unidades', nombre: 'Unidades dadas de baja', formato: 'entero', tiempo: 'flujo', calcular: suma(f => f.unidades), altoEsBueno: false, formula: 'Unidades netas (las anulaciones restan).',
        sinonimos: ['unidades', 'unidades de baja', 'unidades dadas de baja', 'unidades de bajas'] },
      { clave: 'movimientos', nombre: 'Movimientos de baja', formato: 'entero', tiempo: 'flujo', calcular: f => f.length, altoEsBueno: false, formula: 'Cada línea de movimiento cuenta una vez.',
        sinonimos: ['movimientos', 'cuantas bajas', 'numero de bajas', 'cantidad de bajas', 'registros de bajas', 'lineas de bajas'] },
      { clave: 'anulado', nombre: 'Valor anulado', formato: 'pesos', tiempo: 'flujo', calcular: f => -suma<FilaBaja>(x => (x.anulacion ? x.valor : 0))(f), formula: 'Lo que restaron las anulaciones.',
        sinonimos: ['anulado', 'anulaciones', 'valor anulado', 'bajas anuladas'] },
    ],
    dimensiones: [
      { clave: 'cd', nombre: 'CD', plural: 'CD', valor: f => f.cd, alias },
      { clave: 'gerencia', nombre: 'Gerencia', plural: 'gerencias', valor: f => f.gerencia },
      { clave: 'motivo', nombre: 'Motivo', plural: 'motivos', valor: f => f.nombreMotivo },
      { clave: 'grupo', nombre: 'Grupo', plural: 'grupos', valor: f => NOMBRE_GRUPO[f.grupo] },
      { clave: 'producto', nombre: 'Material', plural: 'materiales', valor: f => `${f.material} · ${f.descripcion}`, porPalabras: { codigo: f => f.material } },
      { clave: 'ol', nombre: 'OL', plural: 'OL', valor: f => f.ol },
      { clave: 'almacen', nombre: 'Almacén', plural: 'almacenes', valor: f => f.almacen, noBuscar: true },
    ],
    seguimiento: () => {
      const [d] = ultimosDias(filas, f => f.fecha);
      if (d === null) return [];
      const desde = inicioMes(d);
      const mes = filas.filter(f => f.fecha >= desde && f.fecha <= d);
      const porCd = new Map<string, number>(), porMotivo = new Map<string, number>();
      for (const f of mes) { porCd.set(f.cd, (porCd.get(f.cd) ?? 0) + f.valor); porMotivo.set(f.nombreMotivo, (porMotivo.get(f.nombreMotivo) ?? 0) + f.valor); }
      const cd = [...porCd].sort((a, b) => b[1] - a[1])[0], motivo = [...porMotivo].sort((a, b) => b[1] - a[1])[0];
      return [
        { texto: `${textoMes(isoDeDia(d).slice(0, 7))} (hasta el ${textoDia(d)}): ${millones(valor(mes))} netos en ${mes.length.toLocaleString('es-CO')} movimientos.`, nivel: 'info' },
        ...(cd ? [{ texto: `CD con más bajas: ${cd[0]} (${millones(cd[1])}); motivo principal: ${motivo[0]} (${millones(motivo[1])}).`, nivel: 'alerta' as const }] : []),
      ];
    },
  };
}

// ---------- Seguimiento WIP ----------

export function vistaWip(filas: readonly FilaWip[]): Vista<FilaWip> {
  const uso = (k: 'wip' | 'armado' | 'verificacion' | 'montacargas', nombre: string, sinonimos: string[], formula: string): Medida<FilaWip> => ({
    clave: k, nombre, formato: 'pct', tiempo: 'promedio', calcular: promedio(f => f[k]), formula, sinonimos,
  });
  const conCd = filas.filter(f => f.cd);
  return {
    id: 'wip', nombre: 'Seguimiento WIP', ruta: '/wip',
    claves: ['wip', 'seguimiento wip'],
    fuente: 'Seguimiento WIP (estados de los DT por CD y día)',
    filas: conCd, dia: f => f.fecha, porDefecto: 'wip', conteo: 'flujo',
    vigilar: ['wip', 'finalizados'],
    medidas: [
      uso('wip', 'Usabilidad WIP', ['wip', 'usabilidad', 'usabilidad wip', 'usabilidad general', 'uso wip'], 'Usabilidad WIP = promedio de las usabilidades de armado, verificación y montacargas (promedio de los registros CD-día).'),
      uso('armado', 'Usabilidad de armado', ['armado', 'usabilidad de armado', 'usabilidad armado'], 'Usabilidad de armado: DT desde armado ÷ total de DT.'),
      uso('verificacion', 'Usabilidad de verificación', ['verificacion', 'verificado', 'usabilidad de verificacion', 'usabilidad verificacion'], 'Usabilidad de verificación: DT desde verificación ÷ total de DT.'),
      uso('montacargas', 'Usabilidad de montacargas', ['usabilidad de montacargas', 'usabilidad montacargas', 'montacargas wip'], 'Usabilidad de montacargas: DT en cargue o finalizados ÷ total de DT.'),
      { clave: 'finalizados', nombre: 'DT finalizados', formato: 'entero', tiempo: 'flujo', calcular: suma(f => f.finalizados), sinonimos: ['finalizados', 'dt finalizados', 'dts finalizados', 'documentos finalizados'] },
      { clave: 'total', nombre: 'DT en total', formato: 'entero', tiempo: 'flujo', calcular: suma(f => f.total), sinonimos: ['total de dt', 'dts', 'dt', 'total dts', 'documentos de transporte'] },
    ],
    dimensiones: [
      { clave: 'cd', nombre: 'CD', plural: 'CD', valor: f => f.cd },
      { clave: 'gerencia', nombre: 'Gerencia', plural: 'gerencias', valor: f => f.gerencia },
      { clave: 'ol', nombre: 'OL', plural: 'OL', valor: f => f.ol },
    ],
    seguimiento: () => {
      const [d] = ultimosDias(conCd, f => f.fecha);
      if (d === null) return [];
      const dia = conCd.filter(f => f.fecha === d);
      const prom = promedio<FilaWip>(f => f.wip);
      const porCd = new Map<string, FilaWip[]>();
      for (const f of dia) { const l = porCd.get(f.cd); if (l) l.push(f); else porCd.set(f.cd, [f]); }
      const bajos = [...porCd].map(([cd, l]) => ({ cd, v: prom(l) })).filter(x => x.v !== null && x.v < 0.99).sort((a, b) => a.v! - b.v!);
      return [
        { texto: `Usabilidad WIP del ${textoDia(d)}: ${formatear(prom(dia), 'pct')}.`, nivel: 'info' },
        bajos.length ? { texto: `CD por debajo de 99 %: ${bajos.slice(0, 6).map(x => `${x.cd} ${formatear(x.v, 'pct')}`).join(', ')}${bajos.length > 6 ? '…' : ''}.`, nivel: 'alerta' } : { texto: 'Todos los CD en 99 % o más.', nivel: 'bien' },
      ];
    },
  };
}

// ---------- OFE ----------

export function vistaOfe(filas: readonly FilaFms[]): Vista<FilaFms> {
  const conCd = filas.filter(f => f.cd);
  const ofe = promedio<FilaFms>(f => f.ofe);
  return {
    id: 'ofe', nombre: 'OFE', ruta: '/ofe',
    claves: ['ofe', 'fms', 'data fms'],
    fuente: 'OFE (Data FMS de los montacargas)',
    filas: conCd, dia: f => f.fecha, porDefecto: 'ofe', conteo: 'flujo',
    vigilar: ['ofe', 'ralenti'],
    medidas: [
      { clave: 'ofe', nombre: 'OFE', formato: 'pct', tiempo: 'promedio', calcular: ofe, formula: 'OFE = (horas de movimiento + carga) ÷ 24 h, promedio de los registros.',
        sinonimos: ['ofe', 'eficiencia', 'eficiencia de montacargas', 'uso de montacargas', 'eficiencia operativa'] },
      { clave: 'ralenti', nombre: 'Horas de ralentí', formato: 'horas', tiempo: 'flujo', calcular: suma(f => f.ralenti), altoEsBueno: false, formula: 'Horas encendido sin movimiento ni carga (suma).',
        sinonimos: ['ralenti', 'horas de ralenti', 'tiempo en ralenti', 'tiempo muerto', 'horas muertas'] },
      { clave: 'carga', nombre: 'Horas de carga', formato: 'horas', tiempo: 'flujo', calcular: suma(f => f.carga), sinonimos: ['carga', 'horas de carga', 'horas cargando'] },
      { clave: 'movimiento', nombre: 'Horas de movimiento', formato: 'horas', tiempo: 'flujo', calcular: suma(f => f.movimiento), sinonimos: ['movimiento', 'horas de movimiento', 'horas en movimiento'] },
      { clave: 'encendido', nombre: 'Horas encendido', formato: 'horas', tiempo: 'flujo', calcular: suma(f => f.encendido), formula: 'Encendido = carga + movimiento + ralentí.', sinonimos: ['encendido', 'horas encendido', 'horas de encendido', 'horas prendido'] },
    ],
    dimensiones: [
      { clave: 'cd', nombre: 'CD', plural: 'CD', valor: f => f.cd },
      { clave: 'gerencia', nombre: 'Gerencia', plural: 'gerencias', valor: f => f.gerencia },
      { clave: 'maquina', nombre: 'Montacargas', plural: 'montacargas', valor: f => f.maquina },
      { clave: 'turno', nombre: 'Turno', plural: 'turnos', valor: f => f.turno, noBuscar: true },
    ],
    seguimiento: () => {
      const [d] = ultimosDias(conCd, f => f.fecha);
      if (d === null) return [];
      const dia = conCd.filter(f => f.fecha === d);
      const porCd = new Map<string, FilaFms[]>();
      for (const f of dia) { const l = porCd.get(f.cd); if (l) l.push(f); else porCd.set(f.cd, [f]); }
      const peor = [...porCd].map(([cd, l]) => ({ cd, v: ofe(l) })).filter(x => x.v !== null).sort((a, b) => a.v! - b.v!)[0];
      return [
        { texto: `OFE del ${textoDia(d)}: ${formatear(ofe(dia), 'pct')} · ralentí: ${formatear(suma<FilaFms>(f => f.ralenti)(dia), 'horas')}.`, nivel: 'info' },
        ...(peor ? [{ texto: `OFE más bajo: ${peor.cd} con ${formatear(peor.v, 'pct')}.`, nivel: 'info' as const }] : []),
      ];
    },
  };
}

// ---------- Lo que Walle sabe de la operación (glosario) ----------

const cdsDeGerencia = Object.entries(GERENCIA_DE_CD).reduce<Record<string, string[]>>((r, [cd, g]) => { (r[g] ??= []).push(cd); return r; }, {});
export const GLOSARIO: readonly EntradaGlosario[] = [
  { terminos: ['DC', 'días de cobertura', 'cobertura'], ruta: '/inventario',
    texto: 'DC son los días de cobertura: cuántos días alcanza el inventario para el pronóstico. En la hoja Ocupación es Total HL ÷ FRC del día (por CD y regional); en la pestaña Cobertura, por SKU, es PT Piso ÷ FRC (DC piso); y en la hoja ZEXI (columna AX) es (PT Piso + Calidad + TMS) ÷ FRC.' },
  { terminos: ['OOR', 'SO OS OT', 'rango'], ruta: '/inventario',
    texto: 'OOR (columna AY de la hoja ZEXI) compara el DC con el Safety Stock y el Stock Máx: «SO» si el DC está por debajo del Safety Stock, «OS» si está por encima del Stock Máx y «OT» si está en rango. En la pestaña Cobertura se ven como Bajo safety, Sobre el máximo y En rango, más Quiebre (FRC sin PT Piso) y Sin FRC.' },
  { terminos: ['quiebre', 'quiebres'], ruta: '/inventario', texto: 'Un SKU está en quiebre cuando tiene pronóstico (FRC) para el día y no tiene PT Piso.' },
  { terminos: ['ocupación'], ruta: '/inventario',
    texto: `Ocupación = Total HL ÷ capacidad del CD (hoja Ocupación). Semáforo: verde por debajo de ${LIMITES_OCUPACION[0] * 100} %, amarillo hasta ${LIMITES_OCUPACION[1] * 100} % y rojo desde ahí. La ocupación con tránsitos suma los tránsitos al inventario.` },
  { terminos: ['Total HL', 'inventario total', 'HL', 'hectolitros'], ruta: '/inventario', texto: 'Total HL = PT Piso + Calidad + Bloqueado, en hectolitros (la hoja ZEXI pasa las unidades a HL con el factor de cada SKU).' },
  { terminos: ['PT Piso', 'piso'], ruta: '/inventario', texto: 'PT Piso es el producto terminado en libre utilización del ZEXI (lo que se puede despachar), en HL.' },
  { terminos: ['FRC', 'forecast', 'pronóstico'], ruta: '/forecast', texto: 'FRC es el pronóstico de venta del día en HL (hoja FRC Día del «5. Forecast Diario»). FRC W es el pronóstico semanal (bloque FRC Semanal). El forecast se toma del cubo de Power BI (Pronóstico Norte, semana en curso).' },
  { terminos: ['TMS', 'TMS D+1'], ruta: '/carga-datos', texto: 'TMS es el plan de transporte del día (TMS CD y TMS Plantas del plan TMS que llega por correo). TMS D+1 es el plan del día siguiente. La app los maneja siempre con decimales.' },
  { terminos: ['tránsitos', 'ZLTIC', 'Tran'], ruta: '/carga-datos', texto: 'Tránsitos es el producto que va en camino al CD. Salen del Tran de SAP (tarjeta Tránsito), por llave (CD + material).' },
  { terminos: ['ZEXI'], ruta: '/carga-datos', texto: 'El ZEXI es el reporte de inventario de SAP: por material, centro y almacén trae libre utilización, control de calidad y bloqueado. La hoja ZEXI de la app calca la del Excel (columnas A a AZ) con sus fórmulas.' },
  { terminos: ['TSO', 'faltante', 'sobrante'], ruta: '/inventario', texto: 'TSO = PT Piso − FRC por SKU: si es negativo hay faltante y si es positivo, sobrante (pestaña TSO).' },
  { terminos: ['Safety Stock', 'stock de seguridad'], ruta: '/inventario', texto: 'Safety Stock son los días de cobertura mínimos de cada SKU; si el DC queda por debajo, el SKU está bajo safety («SO» en el OOR).' },
  { terminos: ['Stock Máx', 'stock máximo'], ruta: '/inventario', texto: 'Stock Máx son los días de cobertura máximos de cada SKU; si el DC queda por encima, está sobre el máximo («OS» en el OOR).' },
  { terminos: ['SO', 'sell out', 'SO MTD'], ruta: '/inventario', texto: 'SO es el sell out (venta) del día; SO MTD es el acumulado del mes. Ojo: en el OOR, «SO» significa bajo safety.' },
  { terminos: ['plantas'], ruta: '/inventario', texto: `Las plantas son ${CDS_PLANTA.join(' y ')}. En el tablero de Inventario no cuentan en la regional, salvo que se elijan.` },
  { terminos: ['gerencias', 'gerencia'], ruta: '/inventario', texto: `Gerencias y sus CD: ${Object.entries(cdsDeGerencia).map(([g, cds]) => `${g} (${cds.join(', ')})`).join('; ')}.` },
  { terminos: ['estibas facturadas', 'estibas'], ruta: '/estibas', texto: 'En Control de estibas (Z45 de SAP), las estibas facturadas son las de envases más el plástico cola. Las cajas asociadas a envases no se cuentan dos veces y toda fracción se redondea hacia arriba.' },
  { terminos: ['estibas vacías', 'vacías', 'madera vacía'], ruta: '/estibas', texto: 'Estibas vacías son las de madera facturadas de más frente a la carga (madera adicional).' },
  { terminos: ['plástico cola', 'cajas plásticas', 'cola'], ruta: '/estibas', texto: 'Plástico cola son las cajas plásticas facturadas sin envases asociados, convertidas a estibas.' },
  { terminos: ['bajas'], ruta: '/bajas', texto: 'Bajas muestra el valor neto en pesos de los movimientos de baja de SAP, por CD, gerencia, motivo y material; las anulaciones restan.' },
  { terminos: ['usabilidad WIP', 'WIP', 'usabilidad'], ruta: '/wip', texto: 'La usabilidad WIP es el promedio de tres usabilidades: armado, verificación y montacargas (cada una, los DT que pasaron por esa etapa ÷ total de DT). Se promedia por registro CD-día; verde desde 99 %.' },
  { terminos: ['OFE'], ruta: '/ofe', texto: 'OFE = (horas de movimiento + horas de carga) ÷ 24 h por montacargas, con la Data FMS. El ralentí son las horas encendido sin moverse ni cargar.' },
  { terminos: ['ralentí'], ruta: '/ofe', texto: 'Ralentí: horas que el montacargas estuvo encendido sin movimiento ni carga.' },
  { terminos: ['carga de datos', 'que archivos subo', 'archivos'], ruta: '/carga-datos',
    texto: 'En Carga de datos se suben los archivos del día: el ZEXI de SAP (y el de plantas), el Tran de SAP (tarjeta Tránsito), el plan TMS del correo y el forecast. Con eso la app arma el inventario igual que el Excel 3.1.' },
  { terminos: ['Walle', 'WALL-E'], texto: 'Soy Walle, el asistente de la operación: respondo con los datos de la app y aprendo de lo que me enseñan.' },
];

// ---------- Las páginas de la app (para «abre…», «llévame a…») ----------

/** Todas las páginas a las que Walle puede llevar, con las formas de nombrarlas. Usuarios es solo para administradores. */
export const PAGINAS: Pagina[] = [
  { nombre: 'Inicio', ruta: '/modulos', claves: ['inicio', 'menu', 'menu principal', 'pagina principal', 'principal', 'home', 'comando central', 'torre control', 'torre de control', 'menu de modulos', 'lista de modulos'] },
  { nombre: 'Seguimiento T1', ruta: '/t1', claves: ['t1', 'seguimiento t1', 'atct', 'seguimiento atct', 'tiempos de atencion', 'atencion de vehiculos'] },
  { nombre: 'Seguimiento WIP', ruta: '/wip', claves: ['wip', 'seguimiento wip', 'usabilidad wip', 'usabilidad'], filtros: ['cd'], fechas: true },
  { nombre: 'Inventario de activos', ruta: '/activos', claves: ['activos', 'inventario activos', 'inventario de activos', 'conteo de activos'] },
  { nombre: 'OFE', ruta: '/ofe', claves: ['ofe', 'fms', 'montacargas', 'eficiencia de montacargas'], filtros: ['cd', 'maquina'], fechas: true },
  { nombre: 'Bajas', ruta: '/bajas', claves: ['bajas', 'baja'], filtros: ['cd', 'motivo'], fechas: true },
  { nombre: 'Control de estibas', ruta: '/estibas', claves: ['estibas', 'control estibas', 'control de estibas', 'z45', 'facturacion de estibas'], filtros: ['cd', 'planta'], fechas: true },
  { nombre: 'Estibas certificadas', ruta: '/estibas-certificadas', claves: ['estibas certificadas', 'envio de estibas certificadas', 'envio de estibas', 'estibas certificadas enviadas', 'sider', 'envio sider', 'sider certificados'] },
  { nombre: 'Productos bloqueados', ruta: '/bloqueados', claves: ['productos bloqueados', 'producto bloqueado', 'seguimiento de productos bloqueados', 'seguimiento de bloqueados', 'seguimiento bloqueados', 'inventario bloqueado', 'pendiente de baja', 'pendientes de baja', 'motivos de bloqueo'] },
  { nombre: 'Seguimiento averías', ruta: '/averias', claves: ['averias', 'averia', 'seguimiento averias', 'seguimiento de averias', 'registro de averias', 'novedades de recepcion', 'novedades en recepcion'] },
  { nombre: 'Solicitudes de material', ruta: '/solicitudes', claves: ['solicitudes', 'solicitudes de material', 'solicitud de material', 'pedidos de material'] },
  { nombre: 'Warehouse', ruta: '/modulos#warehouse', claves: ['warehouse', 'almacen', 'modulos de almacen', 'bodega'] },
  { nombre: 'Service Level', ruta: '/modulos#service-level', claves: ['service level', 'nivel de servicio'] },
  { nombre: 'Índice de frescura', ruta: '/panel', claves: ['indice de frescura', 'frescura', 'panel de frescura', 'panel'] },
  { nombre: 'Preventas', ruta: '/preventas', claves: ['preventas', 'preventa', 'preventa por canal'] },
  { nombre: 'Inventario Regional Norte', ruta: '/inventario', claves: ['inventario', 'inventario regional', 'inventario regional norte', 'inventario norte', 'zexi', 'ocupacion', 'cobertura'],
    // Las pestañas son las hojas del Excel (HOJAS de hojas-inventario-definiciones.ts, que la prueba compara) más Ocupación.
    pestanas: ['Ocupación', 'Ocupación CDs', 'Inv Inicial', 'OS', 'Seg Día', 'Regional', 'Inventarios', 'Plantas', 'Nativa', 'Regional Res', 'Regional Norte', 'Llave TSO', 'Bloqueados', 'Portafolio P', 'Portafolio SAI'],
    filtros: ['cd', 'gerencia', 'canal', 'categoria'], fechas: true },
  { nombre: 'Carga de datos', ruta: '/carga-datos', claves: ['carga de datos', 'cargar datos', 'cargue de datos', 'subir archivos', 'subir datos', 'cargar archivos', 'carga'] },
  { nombre: 'IF', ruta: '/if', claves: ['if', 'if frescura', 'frescura por cd', 'indice if'] },
  { nombre: 'Forecast', ruta: '/forecast', claves: ['forecast', 'pronostico', 'frc'] },
  { nombre: 'Control de inventarios', ruta: '/formularios', claves: ['formularios', 'formulario', 'control de inventarios', 'formulario de inventario', 'llenar formulario', 'conteos'] },
  { nombre: 'Usuarios', ruta: '/usuarios', claves: ['usuarios', 'administrar usuarios', 'gestion de usuarios', 'aprobar usuarios'], soloAdmin: true },
  { nombre: 'Walle en pantalla completa', ruta: '/wall-e', claves: ['walle', 'walle en grande', 'sora', 'pantalla completa', 'chat en grande'] },
];

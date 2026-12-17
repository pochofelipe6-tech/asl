// El plan de cargue del día (TMS), de donde salen las tablas TMS CD y TMS Plantas de la hoja Tránsitos del 1.1. Llega
// por correo (asunto «Programa de Carga Cerveza T1 dd de <Mes> aaaa», adjunto «TMS Shipment Plan T1 dd de <Mes>.xlsb»).
// Su hoja Data TMS trae un renglón por SKU de cada viaje. Lo que hace la jefa con él, a mano:
//   1. Pega la hoja Data TMS (A2:BN) como valores al final de la hoja Data TMS del libro «TMS H2 2026».
//   2. Copia la fecha del plan en toda la columna Fecha (también en los retornos que traen otro día). Es la de los
//      renglones PT: la primera fila a veces es un envase vacío (EVSE) de otro día, como en el plan del 17/12/2026.
//   3. Arrastra las fórmulas: LLAVE = destino & SKU (H & AD), llave 2 = origen & SKU (F & AD) y Region = la regional
//      del destino (H).
//   4. Actualiza dos tablas dinámicas de la hoja Llave y las pega en la hoja Tránsitos del 1.1:
//      · DRYS → TMS CD (ella le cambió el título a «TMS DRY»): suma de HL por Fecha y LLAVE, con TIPO = PT y
//        Region = Norte.
//      · Plantas → TMS Plantas: suma de HL por Fecha y llave 2, con TIPO = PT (todas las regionales).
// Aquí se hace lo mismo directamente con la hoja Data TMS del plan. La regional del destino sale de Base Datos (hoja
// CDs, la misma que usa la hoja ZEXI); si el destino no está ahí, de la columna Region del plan, que también es la del
// destino. Comparado con el libro de la jefa del 26/11 al 04/12/2026: mismas llaves y mismos HL en las dos tablas.
import type { ValorCelda } from './hoja-xml.ts';
import { normal } from './formatos-carga.ts';
import type { LecturaTablaJefa, PlanTms } from './formatos-carga.ts';
import { diaDeValor } from './formato-tablas-jefa.ts';
import type { ReferenciasPlantas } from './formato-plantas.ts';

/** Los títulos de las columnas que se usan (fila de títulos de Data TMS) y su letra en el plan. */
const TITULOS = {
  origen: { titulo: 'shipment origin location id', letra: 'F', nombre: 'Shipment Origin Location ID' },
  destino: { titulo: 'shipment destination location id', letra: 'H', nombre: 'Shipment Destination Location ID' },
  sku: { titulo: 'sku', letra: 'AD', nombre: 'SKU' },
  fecha: { titulo: 'fecha', letra: 'AN', nombre: 'Fecha' },
  hl: { titulo: 'hl', letra: 'BD', nombre: 'HL' },
  tipo: { titulo: 'tipo', letra: 'BF', nombre: 'TIPO' },
  region: { titulo: 'region', letra: 'BI', nombre: 'Region' },
} as const;
type ColumnaPlan = keyof typeof TITULOS;

/** Dónde están las columnas en la hoja (desde 0); la fila de títulos y, si no trae Region, −1. */
export interface UbicacionPlanTms { titulos: number; col: Record<ColumnaPlan, number> }

/**
 * La fila de títulos de Data TMS (en sus primeras filas) y sus columnas. Se reconoce por los títulos del origen y del
 * destino del viaje; si falta otra columna que se necesita, se dice cuál.
 */
export function ubicarPlanTms(filas: readonly (readonly ValorCelda[])[]): UbicacionPlanTms | null {
  for (let r = 0; r < Math.min(filas.length, 10); r++) {
    const t = filas[r].map(normal);
    const col = Object.fromEntries((Object.keys(TITULOS) as ColumnaPlan[]).map(k => [k, t.indexOf(TITULOS[k].titulo)])) as Record<ColumnaPlan, number>;
    if (col.origen < 0 || col.destino < 0) continue;
    const faltan = (['sku', 'fecha', 'hl', 'tipo'] as const).filter(k => col[k] < 0);
    if (faltan.length) throw new Error(`La hoja Data TMS del plan no trae ${faltan.length > 1 ? 'las columnas' : 'la columna'} ${faltan.map(k => `«${TITULOS[k].nombre}» (columna ${TITULOS[k].letra})`).join(', ')}: sin ${faltan.length > 1 ? 'ellas' : 'ella'} no se pueden armar TMS CD ni TMS Plantas.`);
    return { titulos: r, col };
  }
  return null;
}

/** Que el valor de la celda sea texto útil: sin vacíos ni errores de Excel (#N/D, #N/A…). */
const textoCelda = (v: ValorCelda | undefined) => {
  if (v === null || v === undefined || typeof v === 'boolean') return '';
  const t = String(v).trim();
  return t.startsWith('#') ? '' : t;
};
const redondear = (v: number) => Math.round(v * 1e6) / 1e6 || 0;

/**
 * TMS CD y TMS Plantas del plan, como las tablas dinámicas DRYS y Plantas de la jefa: todas con la fecha del plan (la
 * de su primera fila de producto terminado: arriba a veces viene un envase vacío, EVSE, con la fecha de otro día).
 * Las llaves salen en orden (como en la tabla dinámica); una llave que suma 0 también se guarda.
 */
export function leerPlanTms(filas: readonly (readonly ValorCelda[])[], u: UbicacionPlanTms, refs: ReferenciasPlantas | null): LecturaTablaJefa[] {
  const c = u.col;
  const plan: PlanTms = { filas: 0, pt: 0, ptNorte: 0, fechaPlan: null, otraFecha: 0, sinRegional: [], regionalDelPlan: [], baseDatos: !!refs?.regionales && Object.keys(refs.regionales).length > 0 };
  const cd = new Map<string, number>(), plantas = new Map<string, number>();
  const sinRegional = new Set<string>(), delPlan = new Set<string>();
  const fechasPt: (number | null)[] = [];
  let sinLlave = 0, hlTexto = 0, primeraFecha: number | null = null;
  /** La regional del destino: la de Base Datos o, si no está, la del plan. */
  const regionalDe = (destino: string, delArchivo: ValorCelda | undefined): string => {
    const base = refs?.regionales?.[destino.toUpperCase()];
    if (base) return normal(base);
    const propia = normal(textoCelda(delArchivo));
    if (propia && propia !== '0') { if (plan.baseDatos) delPlan.add(destino); return propia; }
    sinRegional.add(destino);
    return '';
  };
  for (let r = u.titulos + 1; r < filas.length; r++) {
    const v = filas[r];
    const origen = textoCelda(v[c.origen]), destino = textoCelda(v[c.destino]), sku = textoCelda(v[c.sku]);
    if (!origen && !destino && !sku) continue;
    if (!origen || !destino || !sku) { sinLlave++; continue; }
    plan.filas++;
    const dia = diaDeValor(v[c.fecha] ?? null);
    if (primeraFecha === null && dia !== null) primeraFecha = dia;
    if (normal(v[c.tipo]) !== 'pt') continue;
    if (plan.fechaPlan === null && dia !== null) plan.fechaPlan = dia;
    plan.pt++;
    fechasPt.push(dia);
    const x = v[c.hl];
    const numero = typeof x === 'number' && Number.isFinite(x);
    // Como en la tabla dinámica: el HL vacío o con texto no suma (cuenta 0).
    if (!numero && x !== null && x !== undefined && x !== '') hlTexto++;
    const hl = numero ? x : 0;
    const enPlanta = `${origen}${sku}`;
    plantas.set(enPlanta, (plantas.get(enPlanta) ?? 0) + hl);
    if (regionalDe(destino, c.region >= 0 ? v[c.region] : undefined) !== 'norte') continue;
    plan.ptNorte++;
    const enCd = `${destino}${sku}`;
    cd.set(enCd, (cd.get(enCd) ?? 0) + hl);
  }
  // Sin renglones PT con fecha, queda la de la primera fila.
  plan.fechaPlan ??= primeraFecha;
  plan.otraFecha = fechasPt.filter(d => d !== plan.fechaPlan).length;
  plan.sinRegional = [...sinRegional].sort();
  plan.regionalDelPlan = [...delPlan].sort();
  const dia = plan.fechaPlan ?? 0;
  const tabla = (tipo: 'tms_cd' | 'tms_plantas', m: Map<string, number>): LecturaTablaJefa => {
    const claves = [...m.keys()].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
    return { tipo, dia: claves.map(() => dia), clave: claves, valor: claves.map(k => redondear(m.get(k)!)), repetidas: 0, descartadas: sinLlave, enCero: hlTexto, conTitulos: true, plan };
  };
  return [tabla('tms_cd', cd), tabla('tms_plantas', plantas)].filter(t => t.clave.length);
}

/** Las hojas que dicen que el libro es el acumulado «TMS H2 2026» de la jefa y no el plan del día. */
const HOJAS_ACUMULADO = ['llave', 'consolidado', 'vttp', 'plan diario', 'loads tms', 'facturacion'];
export const esAcumuladoTms = (hojas: Iterable<string>) => [...hojas].map(normal).filter(h => HOJAS_ACUMULADO.includes(h)).length >= 2;
export const ACUMULADO_TMS = 'Este es el libro acumulado del TMS («TMS H2 2026»), con todos los días del semestre. Sube el plan del día que llega por correo: asunto «Programa de Carga Cerveza T1 dd de <Mes> aaaa», adjunto «TMS Shipment Plan T1 dd de <Mes>.xlsb». Con él la app arma TMS CD y TMS Plantas como las tablas dinámicas DRYS y Plantas, sin pegar nada en el acumulado.';

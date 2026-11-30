// La hoja ZEXI del Excel «Datos ZEXI», columna por columna (A a AZ), para mostrarla igual en Carga de datos → ZEXI:
// mismos encabezados, colores, formatos de número y las mismas fórmulas para las columnas que en el Excel se calculan
// (Brr, Hl, Llaves, Total HL, DC, OOR…). Los valores que el Excel trae de otros archivos (Factor, CC, FRC, Safety
// Stock…) salen de lo que se guardó al subir el archivo.
import { GERENCIA_DE_CD, semanaDeDia } from './inventario.ts';
import type { FilaInventario } from './inventario.ts';
import { MESES } from './t1.ts';

/** Colores del encabezado como en el Excel. */
export type ColorEncabezado = 'amarillo' | 'oliva' | 'dorado' | 'naranja';
/**
 * Formato de la celda como en el Excel: fecha (dd/mm/yyyy), texto, contable (#,##0 con «-» para el cero y negativos
 * entre paréntesis), entero (#,##0 con «-» para el cero), decimal (#,##0.0 con «-» para el cero) o general.
 */
export type FormatoZexi = 'fecha' | 'texto' | 'contable' | 'entero' | 'decimal' | 'general';
export interface ColumnaZexi { letra: string; titulo: string; encabezado: ColorEncabezado; formato: FormatoZexi; centrado?: boolean; crema?: boolean; ancho: number }
export type ValorZexi = string | number | null;

// Anchos en caracteres de Excel (los de la hoja), para que las columnas midan lo mismo.
export const COLUMNAS_ZEXI: readonly ColumnaZexi[] = [
  { letra: 'A', titulo: 'Fecha', encabezado: 'amarillo', formato: 'fecha', ancho: 11.6 },
  { letra: 'B', titulo: 'Material', encabezado: 'oliva', formato: 'texto', crema: true, ancho: 9.4 },
  { letra: 'C', titulo: 'Descripción Material', encabezado: 'oliva', formato: 'texto', crema: true, ancho: 42.3 },
  { letra: 'D', titulo: 'Ce.', encabezado: 'oliva', formato: 'texto', crema: true, ancho: 6.1 },
  { letra: 'E', titulo: 'Alm.', encabezado: 'oliva', formato: 'texto', crema: true, ancho: 6 },
  { letra: 'F', titulo: 'Libre Util', encabezado: 'oliva', formato: 'contable', ancho: 13.6 },
  { letra: 'G', titulo: 'In control0cal', encabezado: 'oliva', formato: 'contable', ancho: 13.3 },
  { letra: 'H', titulo: 'Bloqueado 1', encabezado: 'oliva', formato: 'contable', ancho: 12.4 },
  { letra: 'I', titulo: 'Total General', encabezado: 'oliva', formato: 'contable', ancho: 14 },
  { letra: 'J', titulo: 'UM', encabezado: 'oliva', formato: 'texto', centrado: true, ancho: 4.7 },
  { letra: 'K', titulo: 'Brr', encabezado: 'amarillo', formato: 'general', ancho: 9.4 },
  { letra: 'L', titulo: 'Hl', encabezado: 'amarillo', formato: 'entero', ancho: 12.3 },
  { letra: 'M', titulo: 'control-cal', encabezado: 'amarillo', formato: 'entero', ancho: 12 },
  { letra: 'N', titulo: 'Bloqueado 2', encabezado: 'amarillo', formato: 'entero', ancho: 13.6 },
  { letra: 'O', titulo: 'Total General', encabezado: 'amarillo', formato: 'entero', ancho: 14.6 },
  { letra: 'P', titulo: 'Factor', encabezado: 'amarillo', formato: 'general', centrado: true, ancho: 6.7 },
  { letra: 'Q', titulo: 'CC', encabezado: 'amarillo', formato: 'general', ancho: 9.9 },
  { letra: 'R', titulo: 'PT Piso', encabezado: 'amarillo', formato: 'entero', ancho: 8.9 },
  { letra: 'S', titulo: 'Calidad', encabezado: 'amarillo', formato: 'entero', ancho: 9.1 },
  { letra: 'T', titulo: 'Bloqueado', encabezado: 'amarillo', formato: 'entero', ancho: 12 },
  { letra: 'U', titulo: 'Total HL', encabezado: 'amarillo', formato: 'entero', ancho: 8.6 },
  { letra: 'V', titulo: 'CD', encabezado: 'amarillo', formato: 'texto', ancho: 20.4 },
  { letra: 'W', titulo: 'Regional', encabezado: 'amarillo', formato: 'texto', ancho: 13.3 },
  { letra: 'X', titulo: 'Llave In', encabezado: 'amarillo', formato: 'texto', ancho: 11.4 },
  { letra: 'Y', titulo: 'Llave', encabezado: 'amarillo', formato: 'texto', ancho: 16.7 },
  { letra: 'Z', titulo: 'Llave 3', encabezado: 'amarillo', formato: 'texto', ancho: 13.1 },
  { letra: 'AA', titulo: 'Capacidad', encabezado: 'dorado', formato: 'contable', ancho: 16.7 },
  { letra: 'AB', titulo: 'Canal', encabezado: 'dorado', formato: 'texto', ancho: 13.1 },
  { letra: 'AC', titulo: 'Tránsitos', encabezado: 'dorado', formato: 'entero', ancho: 10.7 },
  { letra: 'AD', titulo: 'FRC', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AE', titulo: 'TMS', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AF', titulo: 'TMS D+1', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AG', titulo: 'Safety Stock', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AH', titulo: 'Stock Máx', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AI', titulo: 'Preventa', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AJ', titulo: 'No Show', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AK', titulo: 'Producción', encabezado: 'dorado', formato: 'texto', ancho: 12.4 },
  { letra: 'AL', titulo: 'Categorías', encabezado: 'dorado', formato: 'texto', ancho: 11.4 },
  { letra: 'AM', titulo: 'SO', encabezado: 'dorado', formato: 'decimal', ancho: 11.4 },
  { letra: 'AN', titulo: 'FRC W', encabezado: 'dorado', formato: 'decimal', ancho: 11.4 },
  { letra: 'AO', titulo: 'Mes', encabezado: 'dorado', formato: 'texto', ancho: 12.1 },
  { letra: 'AP', titulo: 'Empaque', encabezado: 'dorado', formato: 'texto', ancho: 12.1 },
  { letra: 'AQ', titulo: 'Semana', encabezado: 'dorado', formato: 'general', ancho: 11.4 },
  { letra: 'AR', titulo: 'Portafolio', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AS', titulo: 'Focos SAI', encabezado: 'dorado', formato: 'entero', ancho: 11.4 },
  { letra: 'AT', titulo: 'Llave Mes', encabezado: 'naranja', formato: 'texto', ancho: 20.9 },
  { letra: 'AU', titulo: 'No Show MTD', encabezado: 'naranja', formato: 'entero', ancho: 13.7 },
  { letra: 'AV', titulo: 'SO MTD', encabezado: 'naranja', formato: 'entero', ancho: 8.7 },
  { letra: 'AW', titulo: 'Bajas YTD', encabezado: 'naranja', formato: 'entero', ancho: 8.7 },
  { letra: 'AX', titulo: 'DC', encabezado: 'naranja', formato: 'entero', ancho: 8.7 },
  { letra: 'AY', titulo: 'OOR', encabezado: 'naranja', formato: 'entero', ancho: 8.7 },
  { letra: 'AZ', titulo: 'Gerencia', encabezado: 'dorado', formato: 'texto', ancho: 11.7 },
];

/** Los valores de una fila de la hoja ZEXI (columnas A a AZ), con las fórmulas del Excel. */
export function valoresZexi(f: FilaInventario): ValorZexi[] {
  const z = f.zexi;
  const brr = z.brr ?? (z.um === 'L' ? 30 : 1); // K: =IF(J2="L",30,1) (en algunas filas del Excel quedó escrito 1)
  const hl = z.libre === null ? null : z.libre / brr; // L: =F2/K2
  const controlCal = z.inControl === null ? null : z.inControl / brr; // M: =G2/K2
  const bloqueado2 = z.bloqueado1 === null ? null : z.bloqueado1 / brr; // N: =H2/K2
  const totalGeneral2 = hl === null || controlCal === null || bloqueado2 === null ? null : hl + controlCal + bloqueado2; // O: =L2+M2+N2
  const semana = semanaDeDia(f.fecha);
  const mes = MESES[Number(f.mes.slice(5, 7)) - 1];
  const llaveIn = `${f.centro}${f.codigo}`; // X: =D2&B2
  const dc = f.frc ? (f.piso + f.calidad + f.tms) / f.frc : 0; // AX: =IFERROR((R2+S2+AE2)/AD2,0)
  const oor = dc < (f.safety ?? 0) ? 'SO' : dc > (f.maximo ?? 0) ? 'OS' : 'OT'; // AY: =IF(AX2<AG2,"SO",IF(AX2>AH2,"OS","OT"))
  return [
    f.fecha, f.codigo, f.descripcion, f.centro, z.alm, z.libre, z.inControl, z.bloqueado1, f.unidades, z.um,
    brr, hl, controlCal, bloqueado2, totalGeneral2, z.factor, z.cc, f.piso, f.calidad, f.bloqueado, f.total,
    f.cd, 'Norte', llaveIn, `${llaveIn}${f.fecha}`, `${llaveIn}${semana}`, z.capacidadZexi ?? f.capacidad, f.canal,
    f.transitos, f.frc, f.tms, f.tmsD1, f.safety ?? 0, f.maximo ?? 0, z.preventa, f.noShow, z.produccion, f.categoria,
    f.so, z.frcW, mes, f.empaque, semana, f.portafolio || 0, z.focosSai === '0' || z.focosSai === '' ? 0 : z.focosSai,
    `${mes}${llaveIn}`, f.noShowMtd, f.soMtd, z.bajasYtd, dc, oor, GERENCIA_DE_CD[f.cd] ?? '',
  ];
}

const miles = (v: number, decimales: number) => Math.abs(v).toLocaleString('es-CO', { minimumFractionDigits: decimales, maximumFractionDigits: decimales });
/** El texto que muestra el Excel con el formato de la columna. */
export function textoZexi(v: ValorZexi, formato: FormatoZexi): string {
  if (v === null || v === '') return '';
  if (typeof v === 'string') return v;
  if (formato === 'fecha') { const d = new Date(Date.UTC(1899, 11, 30) + v * 86_400_000); return `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${d.getUTCFullYear()}`; }
  if (formato === 'general' || formato === 'texto') return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e9) / 1e9).replace('.', ',');
  const decimales = formato === 'decimal' ? 1 : 0;
  const redondeado = Math.round(Math.abs(v) * 10 ** decimales) / 10 ** decimales;
  if (redondeado === 0) return '-';
  if (v < 0) return formato === 'contable' ? `(${miles(v, decimales)})` : `-${miles(v, decimales)}`;
  return miles(v, decimales);
}

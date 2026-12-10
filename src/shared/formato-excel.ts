// Formatos de número de Excel (los códigos de las hojas, p. ej. «_-* #,##0_-;\-* #,##0_-;_-* "-"??_-;_-@_-», «0%»,
// «0.0», «dd/mm/yyyy») para mostrar cada celda como en el Excel, con separadores de Colombia (miles con punto y
// decimales con coma).

export type ValorCelda = number | string | null | undefined;

const MESES_CORTOS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
/** Formatos de número que trae Excel de fábrica (numFmtId 0-49). */
export const FORMATOS_BASE: Readonly<Record<number, string>> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 14: 'dd/mm/yyyy',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 49: '@',
};

/** Divide en secciones (positivo;negativo;cero;texto) sin cortar dentro de comillas. */
function secciones(codigo: string): string[] {
  const r: string[] = [];
  let actual = '', comillas = false;
  for (let i = 0; i < codigo.length; i++) {
    const c = codigo[i];
    if (c === '\\') { actual += c + (codigo[i + 1] ?? ''); i++; continue; }
    if (c === '"') comillas = !comillas;
    if (c === ';' && !comillas) { r.push(actual); actual = ''; continue; }
    actual += c;
  }
  r.push(actual);
  return r;
}
/** Quita lo que no se ve: relleno (_x), repetición (*x), colores ([Red]) y deja el texto entre comillas. */
function limpiar(seccion: string): string {
  return seccion.replace(/\[[^\]]*\]/g, '').replace(/_./g, '').replace(/\*./g, '').replace(/\\(.)/g, '$1');
}
function numero(v: number, seccion: string): string {
  const s = limpiar(seccion);
  const porcentaje = s.includes('%');
  const cuerpo = s.replace(/"[^"]*"/g, '');
  const decimales = (cuerpo.split('.')[1]?.match(/[0#?]/g) ?? []).length;
  const miles = /[0#?],[0#?]/.test(cuerpo);
  const x = porcentaje ? v * 100 : v;
  const texto = Math.abs(x).toLocaleString('es-CO', { minimumFractionDigits: decimales, maximumFractionDigits: decimales, useGrouping: miles });
  // Lo que hay antes y después del número (texto entre comillas, %, paréntesis, signo).
  const partes = s.split(/[#0?.,]+/);
  const antes = (partes[0] ?? '').replace(/"([^"]*)"/g, '$1');
  const despues = (partes.slice(1).join('') ?? '').replace(/"([^"]*)"/g, '$1');
  return `${antes}${texto}${despues}`.trim();
}

/** El texto que muestra Excel para el valor con el código de formato. */
export function formatoExcel(v: ValorCelda, codigo = 'General'): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'string') return v;
  if (!Number.isFinite(v)) return '';
  const c = codigo.trim();
  if (/^(dd|d)[/.-]m|^m[/.-]d|yyyy|yy/i.test(c) && !/[#0]/.test(c.replace(/yyyy|yy|dd|d|mm|m/gi, ''))) {
    // Como Excel: el 0 es «00/01/1900» y antes del 1/03/1900 cuenta el 29/02/1900 que no existió.
    const n = Math.floor(v);
    const d = new Date(Date.UTC(1899, 11, n > 60 ? 30 : 31) + n * 86_400_000);
    const dia = String(n === 0 ? 0 : n === 60 ? 29 : d.getUTCDate()).padStart(2, '0');
    const mes = String(n === 0 ? 1 : n === 60 ? 2 : d.getUTCMonth() + 1).padStart(2, '0'), anio = String(n <= 60 ? 1900 : d.getUTCFullYear());
    return c.replace(/yyyy/gi, anio).replace(/yy/gi, anio.slice(2)).replace(/mmm/gi, MESES_CORTOS[d.getUTCMonth()]).replace(/mm|m/gi, mes).replace(/dd|d/gi, dia).replace(/;@$/, '');
  }
  if (c === 'General' || c === '' || c === '@') {
    if (Number.isInteger(v)) return v.toLocaleString('es-CO', { useGrouping: false });
    return String(Math.round(v * 1e9) / 1e9).replace('.', ',');
  }
  const s = secciones(c);
  const decimalesDe = (sec: string) => (limpiar(sec).replace(/"[^"]*"/g, '').split('.')[1]?.match(/[0#?]/g) ?? []).length;
  const pct = limpiar(s[0]).includes('%');
  const redondeado = Math.round(Math.abs(pct ? v * 100 : v) * 10 ** decimalesDe(s[0])) / 10 ** decimalesDe(s[0]);
  // Cero: la tercera sección (por ejemplo «-»), si la hay. Como en Excel, solo para el cero exacto: 0,11 se ve «0».
  if (v === 0 && s.length >= 3) {
    const cero = limpiar(s[2]);
    if (!/[#0]/.test(cero.replace(/"[^"]*"/g, ''))) return cero.replace(/"([^"]*)"/g, '$1').replace(/\?/g, '').trim();
  }
  if (v < 0 && s.length >= 2) return numero(-v, s[1]).replace(/^\\-/, '-');
  const texto = numero(v, s[0]);
  return v < 0 && redondeado !== 0 ? `-${texto}` : texto;
}

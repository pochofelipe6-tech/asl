// Números escritos como texto en los archivos de SAP: «1.568.640,000», «86,400.000», «6.912», «12-», «(12)». El
// separador decimal cambia según el computador que exporta: se adivina por archivo, mirando todas sus cifras.
// Sirve en el navegador y en Node.

/** Un número escrito como texto, sin signo ni espacios: «1.568.640», «(12)», «12-» → { cuerpo, negativo }. */
export function partesNumero(t: string): { cuerpo: string; negativo: boolean } | null {
  let s = t.replace(/[\s\u00a0]/g, ''), negativo = false;
  if (/^\(.*\)$/.test(s)) { negativo = true; s = s.slice(1, -1); }
  if (s.endsWith('-')) { negativo = !negativo; s = s.slice(0, -1); }
  if (s.startsWith('-')) { negativo = !negativo; s = s.slice(1); }
  return /^[\d.,]*\d[\d.,]*$/.test(s) ? { cuerpo: s, negativo } : null;
}
/**
 * El separador decimal del archivo, por sus números escritos como texto: el último de los dos si una cifra trae coma y
 * punto («1.234,5»), el otro si uno se repite («1.568.640»), ese mismo si no le siguen 3 cifras («12,5»). null si solo
 * hay grupos de miles («19,656»): ahí son miles (las cantidades de SAP en unidades son enteras).
 */
export function separadorDecimal(textos: Iterable<string>): ',' | '.' | null {
  let coma = 0, punto = 0;
  for (const t of textos) {
    const p = partesNumero(t);
    if (!p) continue;
    const ic = p.cuerpo.lastIndexOf(','), ip = p.cuerpo.lastIndexOf('.');
    if (ic >= 0 && ip >= 0) { if (ic > ip) coma += 10; else punto += 10; continue; }
    const sep = ic >= 0 ? ',' : ip >= 0 ? '.' : null;
    if (!sep) continue;
    const grupos = p.cuerpo.split(sep);
    if (grupos.length > 2) { if (sep === ',') punto += 10; else coma += 10; } else if (grupos[1].length !== 3) { if (sep === ',') coma++; else punto++; }
  }
  return coma > punto ? ',' : punto > coma ? '.' : null;
}

/** Un número de texto con el separador decimal del archivo (null: solo miles). null si no es un número. */
export function numeroSap(t: string, decimal: ',' | '.' | null): number | null {
  const p = partesNumero(t.trim());
  if (!p) return null;
  const limpio = decimal === ',' ? p.cuerpo.replace(/\./g, '').replace(',', '.') : decimal === '.' ? p.cuerpo.replace(/,/g, '') : p.cuerpo.replace(/[.,]/g, '');
  const n = Number(limpio);
  return Number.isFinite(n) ? (p.negativo ? -n : n) : null;
}

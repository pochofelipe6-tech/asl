// Lector en flujo de una hoja de Excel (xl/worksheets/sheetN.xml) para hojas enormes (la hoja ZEXI pesa ~800 MB por
// dentro): recibe el XML de a trozos y entrega cada fila con sus valores por columna, sin juntar la hoja en memoria.
// Sirve en el navegador y en Node.

export type ValorCelda = string | number | boolean | null;

const desescapar = (s: string) => (s.indexOf('&') < 0 ? s : s.replace(/&(amp|lt|gt|quot|apos|#(\d+)|#x([0-9a-f]+));/gi, (_, e: string, d?: string, h?: string) =>
  d ? String.fromCodePoint(Number(d)) : h ? String.fromCodePoint(parseInt(h, 16)) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()]));

/** "AB12" → 27 (columna desde 0). */
export function columnaDeRef(ref: string): number {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    if (c < 65 || c > 90) break;
    n = n * 26 + (c - 64);
  }
  return n - 1;
}

/** Textos compartidos del libro (xl/sharedStrings.xml), con los de formato enriquecido unidos. */
export function textosCompartidos(xml: string): string[] {
  return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => desescapar([...m[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join('')));
}

/**
 * Color de fondo (RGB) y negrita de cada estilo del libro (xl/styles.xml), como código corto: «FFFF00», «FFFF00*» o «*»
 * (negrita sin fondo); null si no tiene ninguno. Solo colores fijos (los de tema no se leen).
 */
export function formatosLibro(xml: string): (estilo: number) => string | null {
  const fondos = [...(/<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? '').matchAll(/<fill>([\s\S]*?)<\/fill>/g)]
    .map(m => (/patternType="solid"/.test(m[1]) ? /<fgColor rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"/.exec(m[1])?.[1]?.toUpperCase() ?? '' : ''));
  const negritas = [...(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] ?? '').matchAll(/<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g)]
    .map(m => /<b\/>|<b val="(1|true)"\/>/.test(m[1] ?? ''));
  const xfs = [...(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '').matchAll(/<xf\b([^>]*?)(?:\/>|>)/g)].map(m => {
    const fondo = fondos[Number(/fillId="(\d+)"/.exec(m[1])?.[1] ?? 0)] ?? '';
    const negrita = negritas[Number(/fontId="(\d+)"/.exec(m[1])?.[1] ?? 0)] ?? false;
    return fondo || negrita ? `${fondo}${negrita ? '*' : ''}` : null;
  });
  return estilo => xfs[estilo] ?? null;
}

/** Formatos de número de fábrica que no salen en styles.xml (los de fecha, con el orden de Colombia). */
const NUMERO_BASE: Readonly<Record<number, string>> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 14: 'dd/mm/yyyy', 15: 'd-mmm-yy',
  16: 'd-mmm', 17: 'mmm-yy', 22: 'dd/mm/yyyy', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 49: '@',
};
/** El código de formato de número de cada estilo del libro (xl/styles.xml), p. ej. «dd/mm/yyyy» o «0.0%»; «General» si no tiene. */
export function codigosNumero(xml: string): (estilo: number) => string {
  const propios = new Map([...xml.matchAll(/<numFmt\b([^>]*?)\/?>/g)].map(m => [Number(/numFmtId="(\d+)"/.exec(m[1])?.[1] ?? -1), desescapar(/formatCode="([^"]*)"/.exec(m[1])?.[1] ?? 'General')]));
  const xfs = [...(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '').matchAll(/<xf\b([^>]*?)(?:\/>|>)/g)].map(m => {
    const id = Number(/numFmtId="(\d+)"/.exec(m[1])?.[1] ?? 0);
    return propios.get(id) ?? NUMERO_BASE[id] ?? 'General';
  });
  return estilo => xfs[estilo] ?? 'General';
}

/**
 * Recorre las filas de una hoja. alFila recibe el número de fila (desde 1) y los valores por columna (hasta "columnas");
 * el arreglo se reutiliza: hay que copiar lo que se necesite.
 */
export class LectorHoja {
  private resto = '';
  private readonly valores: ValorCelda[];
  private readonly compartidos: readonly string[];
  private readonly alFila: (fila: number, valores: readonly ValorCelda[], estilos: readonly number[]) => void;
  private readonly columnas: number;
  /** Con conEstilos, también el estilo (atributo s) de cada celda, para leer colores y negritas. */
  private readonly estilos: number[] | null;
  /**
   * Prefijo de las etiquetas («x» en los Excel que exporta Power BI: <x:row>, <x:c>…), que se quita para leerlas como
   * las demás; null si no tiene y undefined mientras no se sabe.
   */
  private prefijo: RegExp | null | undefined = undefined;
  /** Número de la última fila leída, para las filas que no lo traen (Power BI no pone r="…"). */
  private ultimaFila = 0;
  constructor(compartidos: readonly string[], alFila: (fila: number, valores: readonly ValorCelda[], estilos: readonly number[]) => void, columnas = 80, conEstilos = false) {
    this.compartidos = compartidos;
    this.alFila = alFila;
    this.columnas = columnas;
    this.valores = new Array(columnas).fill(null);
    this.estilos = conEstilos ? new Array(columnas).fill(0) : null;
  }

  agregar(trozo: string) {
    let t = this.resto ? this.resto + trozo : trozo;
    if (this.prefijo === undefined) {
      const m = /<(?:(\w+):)?worksheet\b/.exec(t);
      if (m) this.prefijo = m[1] ? new RegExp(`<(/?)${m[1]}:`, 'g') : null;
      else if (t.length > 4096) this.prefijo = null;
      // Mientras no se sabe, se guarda todo hasta que llegue la etiqueta completa.
      else { this.resto = t; return; }
    }
    if (this.prefijo) t = t.replace(this.prefijo, '<$1');
    let pos = 0;
    for (;;) {
      const ini = t.indexOf('<row', pos);
      if (ini < 0) { pos = Math.max(pos, t.length - 4); break; }
      const finEtiqueta = t.indexOf('>', ini);
      if (finEtiqueta < 0) { pos = ini; break; }
      if (t.charCodeAt(finEtiqueta - 1) === 47) { pos = finEtiqueta + 1; continue; } // <row …/> vacía
      const fin = t.indexOf('</row>', finEtiqueta);
      if (fin < 0) { pos = ini; break; }
      this.fila(t, ini, finEtiqueta, fin);
      pos = fin + 6;
    }
    this.resto = t.slice(pos);
  }

  private fila(t: string, ini: number, finEtiqueta: number, fin: number) {
    const r = t.indexOf(' r="', ini);
    // Sin r="…" (Power BI), la fila es la siguiente a la anterior y cada celda va en la columna siguiente.
    const numero = r > 0 && r < finEtiqueta ? Number(t.slice(r + 4, t.indexOf('"', r + 4))) : this.ultimaFila + 1;
    this.ultimaFila = numero;
    const v = this.valores;
    v.fill(null);
    this.estilos?.fill(0);
    let p = finEtiqueta + 1;
    let siguiente = 0;
    for (;;) {
      const c = t.indexOf('<c ', p);
      if (c < 0 || c >= fin) break;
      const finC = t.indexOf('>', c);
      const atributos = t.slice(c + 3, finC);
      const ref = atributos.search(/(?:^|\s)r="/);
      const col = ref >= 0 ? columnaDeRef(atributos.slice(atributos.indexOf('r="', ref) + 3)) : siguiente;
      siguiente = col + 1;
      if (this.estilos && col >= 0 && col < this.columnas) { const sp = atributos.indexOf(' s="'); this.estilos[col] = sp >= 0 ? Number(atributos.slice(sp + 4, atributos.indexOf('"', sp + 4))) : 0; }
      if (t.charCodeAt(finC - 1) === 47) { p = finC + 1; continue; } // <c …/> sin valor
      const cierre = t.indexOf('</c>', finC);
      p = cierre + 4;
      if (col < 0 || col >= this.columnas) continue;
      const tipoPos = atributos.indexOf('t="');
      const tipo = tipoPos >= 0 ? atributos.slice(tipoPos + 3, atributos.indexOf('"', tipoPos + 3)) : '';
      if (tipo === 'inlineStr') {
        const cuerpo = t.slice(finC + 1, cierre);
        v[col] = desescapar([...cuerpo.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
        continue;
      }
      // <v> puede traer atributos (<v xml:space="preserve"> en textos con espacios al inicio o al final).
      const iv = t.indexOf('<v', finC);
      if (iv < 0 || iv > cierre) continue;
      const inicioValor = t.indexOf('>', iv) + 1;
      // <v/>: valor vacío (así quedan las fórmulas de texto sin resultado en algunos libros). Sin esto se tomaba como
      // valor todo lo que seguía hasta el próximo </v>, o hasta el final de la hoja.
      if (t.charCodeAt(inicioValor - 2) === 47) { v[col] = tipo === 'str' ? '' : null; continue; }
      const crudo = t.slice(inicioValor, t.indexOf('</v>', inicioValor));
      v[col] = tipo === 's' ? this.compartidos[Number(crudo)] ?? null
        : tipo === 'str' ? desescapar(crudo)
          : tipo === 'b' ? crudo === '1'
            : tipo === 'e' ? null
              : Number(crudo);
    }
    this.alFila(numero, v, this.estilos ?? []);
  }
}

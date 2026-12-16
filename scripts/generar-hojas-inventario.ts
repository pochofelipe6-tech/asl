// Genera src/shared/hojas-inventario-definiciones.ts leyendo el Excel «Inventario Regional Norte»: cada hoja con sus
// tablas dinámicas tal como están armadas (campos de filas y columnas, valores con su función y formato, filtros,
// orden, filtros de valor, subtotales, totales, columnas ocultas y anchos) y sus segmentadores con lo que el Excel
// tiene elegido. Así la app muestra las mismas tablas y, con los mismos filtros, los mismos números.
// Uso: node scripts/generar-hojas-inventario.ts "D:/3.1. Inventario Regional Norte H2 2026.xlsx"
// Después: node scripts/comparar-hojas-inventario.ts "<el mismo Excel>" para comprobar tabla por tabla.
import { writeFileSync } from 'node:fs';
import { abrirLibro, atributos, celdasHoja, columnasHoja, estadoTabla, leerCampos, leerEstilos, leerSegmentadores, leerTabla, rango } from './libro-excel.ts';
import type { Celda, Valor } from './libro-excel.ts';
import { compararItems, normal } from '../src/shared/pivote.ts';
import { MESES } from '../src/shared/t1.ts';
import { formatoExcel } from '../src/shared/formato-excel.ts';
import { create } from 'node:domain';

const ruta = process.argv[2] ?? 'D:/3.1. Inventario Regional Norte H2 2026.xlsx';
const libro = await abrirLibro(ruta);
const estilos = await leerEstilos(libro);
const segmentadores = await leerSegmentadores(libro);

/** Hojas del Excel que se replican (Ocupación se dibuja aparte; las demás ocultas no las usa el equipo). */
const HOJAS_APP = ['Ocupación CDs', 'Inv Inicial', 'OS', 'Seg Día', 'Regional', 'Inventarios', 'Plantas', 'Nativa', 'Regional Res', 'Regional Norte', 'Llave TSO', 'Bloqueados', 'Portafolio P', 'Portafolio SAI'];
const DESCRIPCIONES: Record<string, string> = {
  'Ocupación CDs': 'Total HL por fecha y CD',
  'Inv Inicial': 'Inventario del primer día de cada mes, por material y por CD',
  OS: 'Inventario por CD, material y canal: los 7 materiales con más PT Piso de cada CD con 10 o más días de cobertura',
  'Seg Día': 'Seguimiento día a día de un material en un CD',
  Regional: 'Inventario de Nativa por centro, CD, material y canal',
  Inventarios: 'Inventario por CD, material, canal y producción',
  Plantas: 'Inventario de las plantas por CD, fecha y material',
  Nativa: 'PT Piso de Nativa por centro, CD y material en las fechas del mes',
  'Regional Res': 'Inventario por llave, centro, CD y material',
  'Regional Norte': 'Inventario de la regional por material y canal',
  'Llave TSO': 'TSO (PT Piso − FRC) por llave y por CD',
  Bloqueados: 'Bloqueado y Calidad por CD y material',
  'Portafolio P': 'Inventario por gerencia, centro, CD, portafolio y material',
  'Portafolio SAI': 'Inventario por gerencia, centro, CD, portafolio y material (SAI)',
};
/** Hojas en las que la app repite la etiqueta en cada fila (p. ej. la fecha en Ocupación CDs), aunque el Excel la deje en blanco. */
const REPETIR_ETIQUETAS = new Set(['Ocupación CDs']);
/** Hojas con varias tablas que la app acomoda en dos columnas parejas, sin huecos (en el Excel van una al lado de la otra). */
const EN_COLUMNAS = new Set(['Bloqueados']);
/** Título de una tabla cuando la hoja tiene varias: «Bloqueado y Calidad por CD y material». */
function tituloTabla(valores: readonly { titulo: string }[], filas: readonly string[]): string {
  const lista = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} y ${xs.at(-1)}`);
  const nombre: Record<string, string> = { CD: 'CD', 'Llave In': 'llave', 'Descripción Material': '', Material: 'material', Mes: 'mes', Fecha: 'fecha', 'Ce.': 'centro' };
  const que = valores.length > 3 ? 'Inventario' : lista(valores.map(v => v.titulo.trim()));
  return `${que} por ${lista(filas.map(f => nombre[f] ?? f.toLowerCase()).filter(Boolean))}`;
}
/** Campos de valores (cifras): sus segmentadores no se muestran salvo que tengan algo elegido. */
const CIFRAS = new Set(['PT Piso', 'Calidad', 'Bloqueado', 'Total HL', 'Tránsitos', 'FRC', 'TMS', 'TMS D+1', 'SO', 'No Show', 'SO MTD', 'No Show MTD', 'Bajas YTD', 'Preventa', 'FRC W', 'Safety Stock', 'Stock Máx', 'Capacidad']);

// Caché principal: la que más tablas usan (la del ZEXI).
const usos = new Map<string, number>();
const cacheDeTabla = new Map<string, string>();
for (const h of libro.hojas) {
  for (const destino of (await libro.rels(h.parte)).values()) {
    if (!/pivotTables\/pivotTable\d+\.xml$/.test(destino)) continue;
    const def = [...(await libro.rels(destino)).values()].find(d => /pivotCacheDefinition\d+\.xml$/.test(d))!;
    cacheDeTabla.set(destino, def);
    usos.set(def, (usos.get(def) ?? 0) + 1);
  }
}


const principal = [...usos].sort((a, b) => b[1] - a[1])[0][0];
const camposPrincipal = leerCampos(await libro.leer(principal));
let cachePlantas: string | null = null;
let camposPlantas: ReturnType<typeof leerCampos> | undefined;
const fechas = [...new Set(camposPrincipal.find(c => c.nombre === 'Fecha')!.items.filter((x): x is number => typeof x === 'number'))].sort((a, b) => a - b);
const mesesDatos: string[] = [...new Set(fechas.map(d => MESES[new Date((d - 25_569) * 86_400_000).getUTCMonth()]))];
const calculados = Object.fromEntries(camposPrincipal.filter(c => c.formula).map(c => [c.nombre, c.formula!]));

type Inicial = { items: Valor[] } | { ultimas: number } | { ultimosMeses: number } | { mesActual: true };
const mesDeFecha = (d: number) => new Date((d - 25_569) * 86_400_000).toISOString().slice(0, 7);
/**
 * Lo elegido, relativo a los datos cuando son todas las fechas del último mes, las últimas fechas o los últimos meses
 * (así sigue al día con datos nuevos). Con una sola fecha va como «la última»: es lo que se ve en las hojas del día.
 */
function inicial(campo: string, items: Valor[]): Inicial {
  if (campo === 'Fecha' && items.length && items.every(x => typeof x === 'number')) {
    const delMes = fechas.filter(d => mesDeFecha(d) === mesDeFecha(fechas[fechas.length - 1]));
    if (items.length > 1 && items.length === delMes.length && delMes.every(d => items.includes(d))) return { mesActual: true };
    const ultimas = fechas.slice(-items.length);
    if ([...items].sort((a, b) => Number(a) - Number(b)).every((x, i) => x === ultimas[i])) return { ultimas: items.length };
  }
  if (campo === 'Mes' && items.length) {
    const ultimos = mesesDatos.slice(-items.length);
    if (items.every(x => ultimos.includes(String(x)))) return { ultimosMeses: items.length };
  }
  return { items };
}
const OPERADORES: Record<string, string> = { greaterThanOrEqual: '>=', greaterThan: '>', lessThan: '<', lessThanOrEqual: '<=' };
const textoCelda = (c: Celda | undefined) => (c?.v === null || c?.v === undefined ? '' : String(c.v));
/** La fórmula de una celda (sin el igual), o null. */
function formulaCelda(xml: string, celda: string): string | null {
  const i = xml.indexOf(`<c r="${celda}"`);
  if (i < 0) return null;
  const fin = xml.indexOf('</c>', i), cierre = xml.indexOf('/>', i);
  if (fin < 0 || (cierre >= 0 && cierre < xml.indexOf('>', i) + 1)) return null;
  const f = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(xml.slice(i, fin))?.[1];
  return f ? f.replace(/&amp;/g, '&').replace(/&quot;/g, '"') : null;
}
/** Fórmulas compartidas de una hoja (si → texto de la celda que la define). */
const compartidasDe = new Map<string, Map<string, string>>();
/** Como formulaCelda, pero si la celda usa una fórmula compartida da el texto de la que la define (las columnas son las mismas). */
function formulaConCompartidas(xml: string, celda: string): string | null {
  const propia = formulaCelda(xml, celda);
  if (propia) return propia;
  let mapa = compartidasDe.get(xml.slice(0, 200) + xml.length);
  if (!mapa) {
    mapa = new Map([...xml.matchAll(/<f t="shared" ref="[^"]*" si="(\d+)">([^<]*)<\/f>/g)].map(m => [m[1], m[2].replace(/&amp;/g, '&').replace(/&quot;/g, '"')]));
    compartidasDe.set(xml.slice(0, 200) + xml.length, mapa);
  }
  const i = xml.indexOf(`<c r="${celda}"`);
  if (i < 0) return null;
  const fin = xml.indexOf('</c>', i);
  const si = /<f t="shared" si="(\d+)"\/>/.exec(xml.slice(i, fin))?.[1];
  return si ? mapa.get(si) ?? null : null;
}
const ref = (fila: number, col: number) => { let s = '', n = col + 1; while (n) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return `${s}${fila}`; };

const salida: { hojas: unknown[] } = { hojas: [] };
  const ordenExcel: Record<string, Valor[]> = {};
  const avisos: string[] = [];

  for (const nombreHoja of HOJAS_APP) {
    const hoja = libro.hojas.find(h => h.nombre === nombreHoja);
    if (!hoja) { avisos.push(`No está la hoja ${nombreHoja}`); continue; }
    const xmlHoja = await libro.leer(hoja.parte);
    const color = /<tabColor\b([^>]*)\/>/.exec(xmlHoja.slice(0, 5000))?.[1];
    const columnas = columnasHoja(xmlHoja);
    const tablas: unknown[] = [];
    const faltan: string[] = [];
    const fijas: unknown[] = [];
    /** Campo → tablas de la hoja que lo tienen filtrado; y lo que tiene elegido cada tabla. */
    const elegidosHoja = new Map<string, Set<string>>();
    const estadoPorTabla = new Map<string, ReturnType<typeof estadoTabla>>();
    const destinos = [...(await libro.rels(hoja.parte)).values()].filter(d => /pivotTables\/pivotTable\d+\.xml$/.test(d));
    const leidas = await Promise.all(destinos.map(async d => ({ destino: d, t: leerTabla(await libro.leer(d)) })));
    leidas.sort((a, b) => { const ra = rango(a.t.ubicacion.ref), rb = rango(b.t.ubicacion.ref); return ra.col1 - rb.col1 || ra.fila1 - rb.fila1; });
    // La hoja Plantas usa la caché de las plantas (otro archivo que el reporte guarda); la app la guarda aparte.
    const dePlantas = nombreHoja === 'Plantas';
    if (dePlantas) cachePlantas ??= leidas.length ? cacheDeTabla.get(leidas[0].destino) ?? null : null;
    for (const { destino, t } of leidas) {
      const nombre = t.atr.name;
      const cache = dePlantas ? cachePlantas : principal;
      const campos = cache === principal ? camposPrincipal : camposPlantas ??= leerCampos(await libro.leer(cache!));
      if (cacheDeTabla.get(destino) !== cache) {
        // Sale de otro archivo que el reporte no guarda (p. ej. «13. Datos ZEXI H2 2025»): el Excel tampoco la puede
        // actualizar y muestra lo que quedó la última vez. Se copia tal como se ve: sus filtros, títulos y filas.
        const def = cacheDeTabla.get(destino)!;
        const origen = decodeURIComponent([...(await libro.rels(def)).values()].find(x => /\.xls[xmb]?$/i.test(x))?.replace(/^.*[\\/]/, '') ?? 'otro archivo');
        const r = rango(t.ubicacion.ref);
        const paginas = Number(t.ubicacion.rowPageCount ?? 0);
        const celdas = celdasHoja(xmlHoja, libro.compartidos, r.fila1 - paginas - 2, r.fila2);
        const texto = (f: number, c: number) => { const x = celdas.get(ref(f, c)); return x?.v === null || x?.v === undefined ? '' : typeof x.v === 'number' ? formatoExcel(x.v, estilos.formato(x.estilo)) : String(x.v).trim(); };
        const filtrosFila: string[][] = [];
        for (let f = r.fila1 - paginas - 1; f < r.fila1; f++) { const a = texto(f, r.col1), b = texto(f, r.col1 + 1); if (a) filtrosFila.push([a, b]); }
        const filaTitulos = r.fila1 + Number(t.ubicacion.firstDataRow ?? 1) - 1;
        const cols = Array.from({ length: r.col2 - r.col1 + 1 }, (_, k) => r.col1 + k).filter(c => !columnas.get(c)?.oculta);
        const nEtiq = t.filas.length;
        fijas.push({
          nombre, origen, filtros: filtrosFila,
          encabezados: cols.map(c => texto(filaTitulos, c)),
          filas: Array.from({ length: r.fila2 - filaTitulos }, (_, k) => cols.map(c => texto(filaTitulos + 1 + k, c))),
          derecha: cols.map(c => c >= r.col1 + nEtiq),
        });
        continue;
      }
      const r = rango(t.ubicacion.ref);
      const celdas = celdasHoja(xmlHoja, libro.compartidos, r.fila1, r.fila2);
      const nombreCampo = (i: number) => campos[i].nombre;
      const filas = t.filas.map(nombreCampo);
      const columna = t.columnas[0] !== undefined ? nombreCampo(t.columnas[0]) : undefined;
      const compacto = t.filas.some(i => t.campos[i].atr.compact !== '0');
      const nEtiquetas = compacto ? 1 : filas.length;
      // Fila de encabezados: la primera fila del rango cuya primera celda es el título del primer campo de filas.
      const filasEncabezado = Number(t.ubicacion.firstDataRow ?? 1);
      const filaTitulos = r.fila1 + filasEncabezado - 1;
      const titulosFilas = Array.from({ length: nEtiquetas }, (_, i) => textoCelda(celdas.get(ref(filaTitulos, r.col1 + i))) || filas[i]);
      const primeraDato = filaTitulos + 1;
      const valores = t.datos.map((d, i) => {
        const col = r.col1 + nEtiquetas + i;
        const celda = celdas.get(ref(primeraDato, col));
        const formato = d.formato !== undefined ? (d.formato === 9 ? '0%' : d.formato === 10 ? '0.00%' : d.formato === 3 ? '#,##0' : estilos.formato(celda?.estilo ?? 0)) : estilos.formato(celda?.estilo ?? 0);
        if (d.mostrarComo) avisos.push(`${nombreHoja}/${nombre}: ${d.nombre} se muestra como ${d.mostrarComo} (no soportado)`);
        return { titulo: d.nombre, campo: nombreCampo(d.fld), ...(d.funcion && d.funcion !== 'sum' ? { funcion: d.funcion } : {}), formato };
      });
      const estado = estadoTabla(t, campos);
      // Orden de los campos de filas y columnas.
      const orden: Record<string, unknown> = {};
      const ordenPorValor: Record<string, unknown> = {};
      for (const i of [...t.filas, ...t.columnas]) {
        const c = t.campos[i];
        const sentido = c.atr.sortType === 'descending' ? 'desc' : 'asc';
        if (c.ordenPorDato !== undefined) { ordenPorValor[nombreCampo(i)] = { valor: t.datos[c.ordenPorDato].nombre, sentido }; continue; }
        if (c.atr.sortType === 'ascending') continue;
        if (c.atr.sortType === 'descending') { orden[nombreCampo(i)] = 'desc'; continue; }
        // Manual: el orden de los ítems en la tabla (si es el alfabético no hace falta).
        const lista = c.items.map(x => campos[i].items[x.x]).filter(x => x !== '');
        const ordenada = [...lista].sort(compararItems);
        if (lista.every((x, k) => x === ordenada[k])) continue;
        // Cada lista va una sola vez en ORDEN_EXCEL (varias tablas comparten el mismo orden) y la tabla la nombra.
        const campo = nombreCampo(i);
        let clave = Object.keys(ordenExcel).find(k => k.startsWith(`${campo}#`) && ordenExcel[k].length === lista.length && ordenExcel[k].every((x, n) => x === lista[n]));
        if (!clave) { clave = `${campo}#${Object.keys(ordenExcel).filter(k => k.startsWith(`${campo}#`)).length + 1}`; ordenExcel[clave] = lista; }
        orden[campo] = `excel:${clave}`;
      }
      const filtrosValor = t.filtros.map(f => {
        const base = { campo: nombreCampo(f.fld), valor: t.datos[f.dato].nombre };
        if (f.top !== undefined) {
          if (!f.arriba || f.tipo !== 'count') avisos.push(`${nombreHoja}/${nombre}: filtro ${f.tipo} ${f.arriba ? 'superior' : 'inferior'} no soportado del todo`);
          return { ...base, top: f.top };
        }
        const operador = OPERADORES[f.operador ?? ''] ?? OPERADORES[f.tipo.replace(/^value/, '').replace(/^./, x => x.toLowerCase())];
        if (!operador) { avisos.push(`${nombreHoja}/${nombre}: filtro ${f.tipo} no soportado`); return null; }
        return { ...base, operador, umbral: f.valor ?? 0 };
      }).filter(Boolean);
      // Columnas de fórmula pegadas a la derecha de la tabla (las que la app sabe calcular): la capacidad del CD
      // (BUSCARV a Capacidades), la ocupación (Total HL ÷ esa capacidad) y la variación del PT Piso contra la fila de
      // arriba (+E22-E23).
      // Además: BUSCARV a otra tabla del libro por una etiqueta de la fila (Calidad de Bloqueados por Llave In), los
      // tránsitos por llave del archivo de tránsitos enlazado, cuentas con columnas de la misma fila (+P8-L8) y valores
      // escritos a mano (Min, TG… en la primera fila). Se recorren las columnas de la derecha mientras no empiece otra
      // tabla dinámica; las que no tienen título solo cuentan si van pegadas a la tabla.
      const extras: unknown[] = [];
      const letra = (c: number) => ref(1, c).replace(/\d+$/, '');
      const colTotalHl = valores.findIndex(v => v.campo === 'Total HL'), colPiso = valores.findIndex(v => v.campo === 'PT Piso');
      const otrasTablas = leidas.filter(x => x.t !== t).map(x => rango(x.t.ubicacion.ref));
      const formatoCol = (c: number) => estilos.formato(celdas.get(ref(primeraDato, c))?.estilo ?? 0);
      /** Título (sin espacios de más) de la columna de esta tabla o de una columna extra ya reconocida, por su letra. */
      const tituloColumna = (l: string): string | null => {
        const c = rango(`${l}1`).col1;
        if (c >= r.col1 + nEtiquetas && c <= r.col2 && !columna) return valores[c - (r.col1 + nEtiquetas)].titulo.trim();
        const e = extras.find(x => typeof x === 'object' && (x as { col: string }).col === l) as { titulo: string } | undefined;
        return e?.titulo ?? null;
      };
      for (let c = r.col2 + 1; c <= r.col2 + 16; c++) {
        if (otrasTablas.some(o => c >= o.col1 && c <= o.col2 && o.fila2 >= primeraDato && o.fila1 <= r.fila2)) break;
        if (columnas.get(c)?.oculta) continue;
        const titulo = textoCelda(celdas.get(ref(filaTitulos, c))).trim();
        const pegada = c === r.col2 + 1;
        const f1 = formulaCelda(xmlHoja, ref(primeraDato, c))?.replace(/^\+/, ''), f2 = formulaCelda(xmlHoja, ref(primeraDato + 1, c))?.replace(/^\+/, '');
        if (f1 && /VLOOKUP\(.*Capacidades/i.test(f1)) { extras.push('capacidad'); continue; }
        if (f1 && colTotalHl >= 0 && extras.includes('capacidad') && f1 === `${letra(r.col1 + nEtiquetas + colTotalHl)}${primeraDato}/${letra(c - 1)}${primeraDato}`) { extras.push('ocupacion'); continue; }
        const piso = colPiso >= 0 ? letra(r.col1 + nEtiquetas + colPiso) : '';
        if (f2 && piso && f2 === `${piso}${primeraDato}-${piso}${primeraDato + 1}`) { extras.push('variacionPiso'); continue; }
        // Copia de una columna de la tabla en la misma fila (=+T22 en OS: el % Ocupación, que la tabla tiene oculto).
        const copia = !columna && f1 ? valores.findIndex((_, k) => f1 === `${letra(r.col1 + nEtiquetas + k)}${primeraDato}`) : -1;
        if (copia >= 0) { extras.push(`copia:${valores[copia].titulo}`); continue; }
        const formula = f1 ?? f2;
        // BUSCARV(llave de la fila; Hoja!X:AA; n; 0) o al archivo de tránsitos ([n]Tránsitos!A:B).
        const bv = formula && /VLOOKUP\(\$?([A-Z]+)\$?\d+,\s*(?:\[(\d+)\])?'?([^'!\]]+)'?!\$?([A-Z]+):\$?([A-Z]+),\s*(\d+),\s*0\)/.exec(formula);
        if (bv) {
          const k = rango(`${bv[1]}1`).col1 - r.col1;
          const clave = k >= 0 && k < nEtiquetas ? filas[k] : null;
          if (!clave) continue;
          // Hasta qué fila llega la fórmula: si la tabla creció y no se arrastró, las filas de abajo están vacías en la
          // hoja (en Llave TSO, Calidad y Tránsitos llegan a la fila 109 y la tabla a la 143).
          let n = 0;
          while (primeraDato + n < r.fila2 && formulaConCompartidas(xmlHoja, ref(primeraDato + n, c))) n++;
          const hasta = n < r.fila2 - primeraDato ? { hasta: n } : {};
          if (bv[2] && normal(bv[3]) === 'transitos') { extras.push({ titulo: titulo || 'Tránsitos', col: letra(c), formato: formatoCol(c), ...hasta, transitos: clave }); continue; }
          // La tabla dinámica de la otra hoja que empieza en esa columna, y su columna de valores número n.
          const otra = libro.hojas.find(h => h.nombre === bv[3]);
          if (!otra) continue;
          const xmlOtra = await libro.leer(otra.parte);
          const desde = rango(`${bv[4]}1`).col1;
          for (const d of [...(await libro.rels(otra.parte)).values()].filter(x => /pivotTables\/pivotTable\d+\.xml$/.test(x))) {
            const o = leerTabla(await libro.leer(d));
            if (rango(o.ubicacion.ref).col1 !== desde) continue;
            const kValor = Number(bv[6]) - 1 - o.filas.length;
            const llave = camposPrincipal[o.filas[0]]?.nombre;
            if (kValor >= 0 && kValor < o.datos.length && llave) extras.push({ titulo: titulo || o.datos[kValor].nombre.trim(), col: letra(c), formato: formatoCol(c), ...hasta, buscar: { hoja: otra.nombre, tabla: o.atr.name, valor: o.datos[kValor].nombre, llave, clave } });
          }
          void xmlOtra;
          continue;
        }
        // Cuenta con columnas de la misma fila: +P8-L8, +Z8/L8, +L8*4.
        const esCuenta = (fx: string) => /^[A-Z]+\d+([-+*/]([A-Z]+\d+|\d+(\.\d+)?))+$/.test(fx);
        if (formula && titulo && esCuenta(formula)) {
          // Fila por fila, como está en la hoja: en Llave TSO la Solicitud es FRC×4 en unas filas, FRC×8 en otras y
          // vacía en otras. Si todas las filas tienen la misma, va una sola.
          const traducir = (fx: string) => { let ok = true; const e = fx.replace(/([A-Z]+)\d+/g, (_, l: string) => { const n = tituloColumna(l); if (!n) ok = false; return `'${n}'`; }); return ok ? e : null; };
          const porFila: (string | null)[] = [];
          for (let f = primeraDato; f <= r.fila2; f++) { const fx = formulaConCompartidas(xmlHoja, ref(f, c))?.replace(/^\+/, ''); porFila.push(fx && esCuenta(fx) ? traducir(fx) : null); }
          while (porFila.length && porFila.at(-1) === null) porFila.pop();
          if (porFila.some(x => x !== null)) {
            // Una sola fórmula solo si llega hasta la última fila de datos (la de abajo es la del total).
            const unica = porFila.length >= r.fila2 - primeraDato && porFila.every(x => x !== null && x === porFila[0]);
            extras.push(unica ? { titulo, col: letra(c), formato: formatoCol(c), formula: porFila[0] } : { titulo, col: letra(c), formato: formatoCol(c), formulas: porFila });
            continue;
          }
        }
        // Valores escritos a mano debajo de un título (Min, TG, Máx…): los de las filas de datos, como están.
        if (titulo && !formula) {
          const fijos: (string | number | null)[] = [];
          for (let f = primeraDato; f <= r.fila2; f++) { const v = celdas.get(ref(f, c))?.v ?? null; fijos.push(typeof v === 'number' || typeof v === 'string' ? v : null); }
          while (fijos.length && fijos.at(-1) === null) fijos.pop();
          if (fijos.length) { extras.push({ titulo, col: letra(c), formato: formatoCol(c), fijos }); continue; }
        }
        if (!titulo && !pegada) continue;
        if (!titulo) break;
      }
      // Formato condicional de la hoja sobre la tabla: colores de las cifras según otra columna de la fila (DC Piso
      // contra Safety Stock y Stock Máx) o un número, y de las etiquetas iguales a un texto. El orden es la prioridad.
      const condicional: unknown[] = [];
      const reglas: { prioridad: number; regla: unknown }[] = [];
      const OPS: Record<string, string> = { greaterThanOrEqual: '>=', greaterThan: '>', lessThan: '<', lessThanOrEqual: '<=', equal: '=', notEqual: '<>' };
      const columnaValor = (col: number) => { const k = col - (r.col1 + nEtiquetas); return k >= 0 && col <= r.col2 ? valores[k % valores.length].titulo : null; };
      for (const m of xmlHoja.matchAll(/<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g)) {
        const zona = rango((atributos(m[1]).sqref ?? '').split(' ')[0]);
        // También las columnas extra de al lado (p. ej. Calidad > 1 en rojo en Llave TSO).
        const extraDeZona = extras.find(x => typeof x === 'object' && (x as { col: string }).col === letra(zona.col1)) as { titulo: string } | undefined;
        if (zona.fila2 < primeraDato || zona.fila1 > r.fila2 || zona.col2 < r.col1 || (zona.col1 > r.col2 && !extraDeZona)) continue;
        for (const x of m[2].matchAll(/<cfRule\b([^>]*)>([\s\S]*?)<\/cfRule>/g)) {
          const a = atributos(x[1]);
          const operador = OPS[a.operator ?? ''];
          const formula = /<formula>([\s\S]*?)<\/formula>/.exec(x[2])?.[1]?.replace(/&quot;/g, '"');
          if (a.type !== 'cellIs' || !operador || !formula || a.dxfId === undefined) continue;
          const d = estilos.dxf(Number(a.dxfId));
          const estilo = { ...(d.fondo ? { fondo: d.fondo } : {}), ...(d.texto ? { texto: d.texto } : {}), ...(d.negrita ? { negrita: true } : {}) };
          const prioridad = Number(a.priority ?? 0);
          if (zona.col1 < r.col1 + nEtiquetas) {
            // Etiquetas iguales a un texto (p. ej. CD = Barranquilla en verde).
            const texto = /^"(.*)"$/.exec(formula)?.[1];
            const campo = filas[zona.col1 - r.col1];
            if (texto !== undefined && operador === '=' && campo) reglas.push({ prioridad, regla: { tipo: 'etiqueta', campo, valores: [texto], estilo } });
            continue;
          }
          const columnaRegla = extraDeZona?.titulo ?? columnaValor(zona.col1);
          const ref1 = /^\$?([A-Z]+)\$?\d+$/.exec(formula)?.[1];
          const con = ref1 ? columnaValor(rango(`${ref1}1`).col1) : /^-?\d+(\.\d+)?(E-?\d+)?$/i.test(formula) ? Number(formula) : null;
          if (columnaRegla && con !== null) reglas.push({ prioridad, regla: { tipo: 'comparar', columna: columnaRegla, operador, con, estilo } });
        }
      }
      reglas.sort((a, b) => a.prioridad - b.prioridad);
      // Las etiquetas iguales con el mismo estilo van en una sola regla.
      for (const { regla } of reglas) {
        const e = regla as { tipo: string; campo?: string; valores?: string[]; estilo: unknown };
        const igual = e.tipo === 'etiqueta' ? (condicional as typeof e[]).find(o => o.tipo === 'etiqueta' && o.campo === e.campo && JSON.stringify(o.estilo) === JSON.stringify(e.estilo)) : undefined;
        if (igual) igual.valores!.push(...e.valores!); else condicional.push(regla);
      }
      // Columnas ocultas de la hoja dentro de la tabla.
      const titulosColumnas = [...titulosFilas, ...valores.map(v => v.titulo)];
      const ocultas = titulosColumnas.filter((_, k) => columnas.get(r.col1 + k)?.oculta);
    const anchos = titulosColumnas.map((_, k) => Math.round((columnas.get(r.col1 + k)?.ancho ?? 10) * 10) / 10);
    const ultimo = t.filas.length - 1;
    const conSubtotal = t.filas.slice(0, ultimo).filter(i => t.campos[i].atr.defaultSubtotal !== '0').map(nombreCampo);
    const tabular = t.filas.every(i => t.campos[i].atr.outline === '0');
    // Estilos que la hoja tiene puestos en las celdas: encabezado, primera fila de datos y total.
    const estiloDe = (c: Celda | undefined) => {
      if (!c) return undefined;
      const fondo = estilos.relleno(c.estilo), letra = estilos.letra(c.estilo);
      const e = { ...(fondo ? { fondo } : {}), ...(letra.color && letra.color !== '#000000' ? { texto: letra.color } : {}), ...(letra.negrita ? { negrita: true } : {}) };
      return Object.keys(e).length ? e : undefined;
    };
    let filaTotal = 0;
    for (let f = r.fila2; f > primeraDato; f--) if (textoCelda(celdas.get(ref(f, r.col1))).trim() === (t.atr.grandTotalCaption ?? 'Total general').trim()) { filaTotal = f; break; }
    const encabezado = estiloDe(celdas.get(ref(filaTitulos, r.col1 + nEtiquetas))) ?? estiloDe(celdas.get(ref(filaTitulos, r.col1))) ?? { negrita: true };
    const total = filaTotal ? estiloDe(celdas.get(ref(filaTotal, r.col1 + nEtiquetas))) ?? estiloDe(celdas.get(ref(filaTotal, r.col1))) : undefined;
    const tabla = {
      nombre, ...(leidas.length > 1 ? { titulo: tituloTabla(valores, filas) } : {}), rango: `'${nombreHoja}'!${t.ubicacion.ref}`, filas, titulosFilas,
      ...(columna ? { columna } : {}),
      valores,
      ...(Object.keys(orden).length ? { orden } : {}),
      ...(Object.keys(ordenPorValor).length ? { ordenPorValor } : {}),
      ...(filtrosValor.length ? { filtrosValor } : {}),
      ...(ocultas.length ? { ocultas } : {}),
      ...(t.atr.grandTotalCaption ? { totalTitulo: t.atr.grandTotalCaption.trim() } : {}),
      ...(extras.length ? { extras } : {}),
      ...(condicional.length ? { condicional } : {}),
      diseno: compacto ? 'compacto' : tabular ? 'tabular' : 'esquema',
      ...(t.rellenarPorDefecto || t.filas.every(i => t.campos[i].rellenarEtiquetas) || REPETIR_ETIQUETAS.has(nombreHoja) ? { repetirEtiquetas: true } : {}),
      subtotales: conSubtotal.length === ultimo ? ultimo > 0 : conSubtotal.length ? conSubtotal : false,
      // En el Excel, rowGrandTotals es la fila de total de abajo y colGrandTotals la columna de total de la derecha.
      ...(columna ? { totalColumnas: t.atr.colGrandTotals !== '0' } : {}),
      totalGeneral: t.atr.rowGrandTotals !== '0',
      fecha: 'ninguna',
      estilos: { encabezado, ...(total ? { total } : {}) },
      anchos,
    };
    tablas.push(tabla);
    estadoPorTabla.set(nombre, estado);
    for (const campo of Object.keys(estado)) {
      const m = elegidosHoja.get(campo) ?? new Set<string>();
      m.add(nombre);
      elegidosHoja.set(campo, m);
    }
  }
  // Segmentadores: los del Excel en esta hoja (sin los de cifras que no tienen nada elegido) y los campos de texto que
  // alguna tabla tiene filtrados a mano desde la tabla. Lo elegido al abrir es lo que tiene el Excel. Las cifras con
  // ítems ocultos (p. ej. algunos valores de Bloqueado) quedan como filtro fijo de su tabla.
  const nombresTablas = new Set((tablas as { nombre: string }[]).map(t => t.nombre));
  const camposSeg = new Map<string, Set<string>>();
  for (const s of segmentadores) {
    const enHoja = s.tablas.filter(x => x.sheetId === hoja.sheetId && nombresTablas.has(x.tabla));
    if (!enHoja.length) continue;
    if (CIFRAS.has(s.campo) && !enHoja.some(x => elegidosHoja.get(s.campo)?.has(x.tabla) && (estadoPorTabla.get(x.tabla)![s.campo].visibles.length <= 50))) continue;
    const set = camposSeg.get(s.campo) ?? new Set<string>();
    enHoja.forEach(x => set.add(x.tabla));
    camposSeg.set(s.campo, set);
  }
  for (const [campo, porTabla] of elegidosHoja) if (!camposSeg.has(campo) && !CIFRAS.has(campo)) camposSeg.set(campo, new Set(porTabla));
  const listaSeg = [...camposSeg].map(([campo, tablasSeg]) => {
    const elegidos = [...tablasSeg].map(n => estadoPorTabla.get(n)?.[campo]?.visibles).find(x => x) ?? null;
    return {
      campo,
      ...(tablasSeg.size < nombresTablas.size ? { tablas: [...tablasSeg] } : {}),
      ...(elegidos ? { inicial: CIFRAS.has(campo) ? { items: elegidos } : inicial(campo, elegidos) } : {}),
    };
  });
  const ordenCampos = ['Mes', 'Semana', 'Fecha', 'Gerencia', 'Ce.', 'CD', 'Alm.', 'Categorías', 'Canal', 'Empaque', 'Portafolio', 'Producción', 'Material', 'Descripción Material', 'CC'];
  listaSeg.sort((a, b) => ((ordenCampos.indexOf(a.campo) + 1) || 99) - ((ordenCampos.indexOf(b.campo) + 1) || 99));
  // Lo filtrado que no tiene segmentador en la tabla queda fijo: la lista más corta (los que se ven o los que no).
  // En las cifras (Calidad, Bloqueado…) solo queda oculto el 0: con un filtro a mano, el Excel deja ocultas las cifras
  // nuevas de cada actualización sin que la jefa lo pida (el 3.1 del 15/12 escondía así las del 15/12 y el del 16/12
  // ya no), así que la lista de ese día no sirve para los demás.
  for (const tabla of tablas as { nombre: string; filtrosFijos?: Record<string, Valor[]>; ocultos?: Record<string, Valor[]> }[]) {
    for (const [campo, e] of Object.entries(estadoPorTabla.get(tabla.nombre) ?? {})) {
      if (camposSeg.get(campo)?.has(tabla.nombre)) continue;
      if (CIFRAS.has(campo)) {
        if (e.ocultos.some(x => x === 0)) (tabla.ocultos ??= {})[campo] = [0];
        continue;
      }
      const corta = (l: Valor[]) => l.map(x => (typeof x === 'number' ? Math.round(x * 1e9) / 1e9 : x));
      if (e.visibles.length <= e.ocultos.length) (tabla.filtrosFijos ??= {})[campo] = corta(e.visibles);
      else (tabla.ocultos ??= {})[campo] = corta(e.ocultos);
    }
  }
  salida.hojas.push({
    nombre: nombreHoja,
    ...(color ? { color: `#${atributos(color).rgb?.slice(-6)}` } : {}),
    descripcion: DESCRIPCIONES[nombreHoja] ?? '',
    ...(dePlantas ? { datos: 'plantas' } : {}),
    ...(EN_COLUMNAS.has(nombreHoja) ? { enColumnas: true } : {}),
    segmentadores: listaSeg,
    tablas,
    ...(faltan.length ? { faltan } : {}),
    ...(fijas.length ? { fijas } : {}),
  });
}

const json = (x: unknown) => JSON.stringify(x, null, 1).replace(/\n\s*/g, ' ').replace(/\[ /g, '[').replace(/ \]/g, ']').replace(/\{ /g, '{ ').replace(/ \}/g, ' }');
const lineas = [
  '// GENERADO por scripts/generar-hojas-inventario.ts a partir del Excel «Inventario Regional Norte» (no editar a mano:',
  '// si el Excel cambia, se vuelve a generar). Las hojas que se replican en el módulo de inventario, en el orden de sus',
  '// pestañas (Ocupación se dibuja aparte, en src/client/inventario.ts): cada tabla dinámica como está armada en el Excel y',
  '// los segmentadores de la hoja con lo que el Excel tiene elegido.',
  "import type { HojaInventario } from './hojas-inventario.ts';",
  "import type { Dato } from './pivote.ts';",
  '',
  `/** Campos calculados de la caché del Excel. */`,
  `export const CALCULADOS_EXCEL: Readonly<Record<string, string>> = ${JSON.stringify(calculados, null, 2)};`,
  '',
  '/** Orden manual de los ítems en las tablas del Excel (campo#n): cada tabla con orden «excel:campo#n» usa su lista. */',
  `export const ORDEN_EXCEL: Readonly<Record<string, readonly Dato[]>> = {`,
  ...Object.entries(ordenExcel).map(([k, v]) => `  ${JSON.stringify(k)}: ${JSON.stringify(v)},`),
  '};',
  '',
  `export const HOJAS: readonly HojaInventario[] = [`,
  ...salida.hojas.map(h => `  ${json(h)},`),
  '];',
  '',
];
writeFileSync('src/shared/hojas-inventario-definiciones.ts', lineas.join('\n'));
console.log(`Listo: ${salida.hojas.length} hojas, ${salida.hojas.reduce<number>((s, h) => s + (h as { tablas: unknown[] }).tablas.length, 0)} tablas.`);
for (const a of avisos) console.log(`Aviso: ${a}`);
  

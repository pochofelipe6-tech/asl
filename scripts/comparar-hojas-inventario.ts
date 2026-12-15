// Comprueba que las hojas del módulo de inventario muestran lo mismo que el Excel «Inventario Regional Norte»: para
// cada tabla dinámica de src/shared/hojas-inventario-definiciones.ts calcula la tabla con los datos del Excel y con los
// filtros que el Excel tiene puestos, y la compara celda por celda con lo que el Excel guarda en la hoja.
// Uso: node scripts/comparar-hojas-inventario.ts "D:/3.1. Inventario Regional Norte H2 2026.xlsx" [hoja]
import { readFileSync } from 'node:fs';
import { abrirLibro, celdasHoja, estadoTabla, leerCampos, leerTabla, rango } from './libro-excel.ts';
import type { Celda } from './libro-excel.ts';
import { HOJAS } from '../src/shared/hojas-inventario-definiciones.ts';
import { configTabla } from '../src/shared/hojas-inventario.ts';
import { textoCelda, textoDato, vistaTabla } from '../src/shared/hojas-inventario-texto.ts';
import { calcularPivote } from '../src/shared/pivote.ts';
import type { Dato } from '../src/shared/pivote.ts';
import { leerExcelInventario } from '../src/shared/inventario-excel.ts';
import { filasInventario } from '../src/shared/inventario.ts';
import { formatoExcel } from '../src/shared/formato-excel.ts';
import { calcularExtras, tituloExtra } from '../src/shared/hojas-inventario-extras.ts';

const ruta = process.argv[2] ?? 'D:/3.1. Inventario Regional Norte H2 2026.xlsx';
const soloHoja = process.argv[3];
const libro = await abrirLibro(ruta);
const lectura = await leerExcelInventario(new Blob([readFileSync(ruta)]));
const datosInventario = filasInventario(lectura.columnas);
const datosPlantas = lectura.plantas ? filasInventario(lectura.plantas.columnas) : [];
console.log(`Datos del Excel: ${datosInventario.length} registros del inventario y ${datosPlantas.length} de las plantas.`);

const ref = (fila: number, col: number) => { let s = '', n = col + 1; while (n) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return `${s}${fila}`; };
const normal = (s: string) => s.replace(/\s+/g, ' ').trim();
let tablasBien = 0, tablasMal = 0;

/** Una tabla de la app con lo que el Excel tiene elegido en sus segmentadores (como la ve el Excel hoy). */
async function vistaConEstadoExcel(hoja: (typeof HOJAS)[number], t: (typeof HOJAS)[number]['tablas'][number]) {
  const h = libro.hojas.find(x => x.nombre === hoja.nombre)!;
  for (const d of [...(await libro.rels(h.parte)).values()].filter(x => /pivotTables\/pivotTable\d+\.xml$/.test(x))) {
    const x = leerTabla(await libro.leer(d));
    if (x.atr.name !== t.nombre) continue;
    const def = [...(await libro.rels(d)).values()].find(y => /pivotCacheDefinition\d+\.xml$/.test(y))!;
    const estado = estadoTabla(x, leerCampos(await libro.leer(def)));
    const conectados = hoja.segmentadores.filter(sg => !sg.tablas || sg.tablas.includes(t.nombre)).map(sg => sg.campo);
    const filtros: Record<string, readonly Dato[]> = Object.fromEntries(Object.entries(estado).filter(([k]) => conectados.includes(k)).map(([k, v]) => [k, v.visibles]));
    return vistaTabla(t, calcularPivote(hoja.datos === 'plantas' ? datosPlantas : datosInventario, configTabla(t, filtros)));
  }
  throw new Error(`No está la tabla ${t.nombre} de ${hoja.nombre}`);
}

for (const hoja of HOJAS) {
  if (soloHoja && hoja.nombre !== soloHoja) continue;
  const h = libro.hojas.find(x => x.nombre === hoja.nombre)!;
  const xml = await libro.leer(h.parte);
  const destinos = [...(await libro.rels(h.parte)).values()].filter(d => /pivotTables\/pivotTable\d+\.xml$/.test(d));
  for (const t of hoja.tablas) {
    let excel = null;
    for (const d of destinos) { const x = leerTabla(await libro.leer(d)); if (x.atr.name === t.nombre) { excel = { x, d }; break; } }
    if (!excel) { console.log(`✗ ${hoja.nombre} · ${t.nombre}: no está en el Excel`); tablasMal++; continue; }
    const def = [...(await libro.rels(excel.d)).values()].find(d => /pivotCacheDefinition\d+\.xml$/.test(d))!;
    const campos = leerCampos(await libro.leer(def));
    const estado = estadoTabla(excel.x, campos);
    // Como la app con lo elegido igual que el Excel: los segmentadores de la tabla con lo que el Excel tiene elegido; lo
    // demás lo filtra la tabla con sus filtros fijos.
    const conectados = hoja.segmentadores.filter(sg => !sg.tablas || sg.tablas.includes(t.nombre)).map(sg => sg.campo);
    const filtros: Record<string, readonly Dato[]> = Object.fromEntries(Object.entries(estado).filter(([k]) => conectados.includes(k)).map(([k, v]) => [k, v.visibles]));
    const r = calcularPivote(hoja.datos === 'plantas' ? datosPlantas : datosInventario, configTabla(t, filtros));
    const v = vistaTabla(t, r);
    // Lo que muestra la app: etiquetas y celdas de cada fila, y el total.
    const app: { etiquetas: string[]; celdas: (Dato | null)[]; tipo: string }[] = v.filas.map(f => ({ etiquetas: f.etiquetas.map(x => normal(x)), celdas: v.valores.map(c => f.celdas[c.indice]), tipo: f.tipo }));
    if (v.total) app.push({ etiquetas: Array.from({ length: v.nEtiquetas }, (_, i) => (i === 0 ? t.totalTitulo ?? 'Total general' : '')), celdas: v.valores.map(c => v.total![c.indice]), tipo: 'total' });
    // Lo que muestra el Excel: desde la primera fila de datos hasta el final del rango.
    const rg = rango(excel.x.ubicacion.ref);
    const primera = rg.fila1 + Number(excel.x.ubicacion.firstDataRow ?? 1);
    const celdas = celdasHoja(xml, libro.compartidos, rg.fila1, rg.fila2);
    const ex: { etiquetas: string[]; celdas: (Celda | undefined)[] }[] = [];
    for (let f = primera; f <= rg.fila2; f++) {
      ex.push({
        etiquetas: Array.from({ length: v.nEtiquetas }, (_, i) => { const c = celdas.get(ref(f, rg.col1 + i)); return c?.v === null || c?.v === undefined ? '' : typeof c.v === 'number' && /fecha/i.test(t.filas[i] ?? '') ? textoDato(c.v, 'Fecha') : normal(String(c.v)); }),
        celdas: v.valores.map((_, k) => celdas.get(ref(f, rg.col1 + v.nEtiquetas + k))),
      });
    }
    const errores: string[] = [];
    if (ex.length !== app.length) errores.push(`filas: Excel ${ex.length}, app ${app.length}`);
    // Columnas: los títulos del Excel (fila anterior a los datos) contra los de la app.
    const titulosEx = v.valores.map((_, k) => normal(String(celdas.get(ref(primera - 1, rg.col1 + v.nEtiquetas + k))?.v ?? '')));
    v.valores.forEach((c, k) => { if (normal(c.titulo) !== titulosEx[k] && !(t.columna && /^\d+$/.test(titulosEx[k]))) errores.push(`columna ${k + 1}: Excel «${titulosEx[k]}», app «${normal(c.titulo)}»`); });
    // Cada fila con su camino completo (las etiquetas que no se repiten se toman de la fila de arriba). En un subtotal
    // («Total …») lo que va después no se hereda: si no, arrastraría el material de la fila de arriba, que en un empate
    // de orden puede ser otro.
    const caminos = (filas: { etiquetas: string[] }[]) => {
      let antes: string[] = [];
      return filas.map(f => {
        let enTotal = f.etiquetas[0].startsWith('Total');
        const c = f.etiquetas.map((x, i) => {
          if (enTotal) return x;
          if (/^total /i.test(x)) { enTotal = true; return x; }
          return x === '' ? antes[i] ?? '' : x;
        });
        antes = c;
        return c.join(' | ').toLowerCase();
      });
    };
    const camE = caminos(ex), camA = caminos(app);
    const igual = (x: Dato | null, c: Celda | undefined) => {
      const ve = c?.v ?? null;
      return (typeof ve === 'number' && typeof x === 'number') ? Math.abs(ve - x) <= 1e-6 * Math.max(1, Math.abs(ve))
        : (ve === null || ve === '') ? x === null || x === '' || x === 0
          : typeof ve === 'string' && typeof x === 'string' ? ve.replace(/[¡!]/g, '') === x.replace(/[¡!]/g, '')
            : false;
    };
    const muestra = (x: unknown) => (x === null || x === undefined ? '(vacía)' : typeof x === 'number' ? formatoExcel(x, '0.####') : String(x));
    // Filas con el mismo valor de orden (empates) pueden salir en otro orden: Excel no garantiza cuál va primero.
    const columnaOrden = Object.values(t.ordenPorValor ?? {})[0]?.valor;
    const kOrden = columnaOrden ? v.valores.findIndex(c => c.tituloValor === columnaOrden) : -1;
    let empates = 0, sinFormula = 0;
    const porCaminoA = new Map(camA.map((c, i) => [c, i]));
    for (let i = 0; i < Math.min(ex.length, app.length) && errores.length < 12; i++) {
      let a = app[i];
      if (camE[i] !== camA[i]) {
        const j = porCaminoA.get(camE[i]);
        const empate = j !== undefined && kOrden >= 0 && igual(app[i].celdas[kOrden], ex[i].celdas[kOrden]);
        if (!empate) { errores.push(`fila ${primera + i}: Excel «${camE[i]}», app «${camA[i]}»`); continue; }
        empates++;
        a = app[j];
      }
      a.celdas.forEach((x, k) => { if (!igual(x, ex[i].celdas[k])) errores.push(`fila ${primera + i} (${camE[i]}) ${normal(v.valores[k].titulo)}: Excel ${muestra(ex[i].celdas[k]?.v)}, app ${muestra(x)}`); });
    }
    // Columnas de fórmula al lado de la tabla (como las calcula inventario-hojas.ts): capacidad del CD, ocupación y
    // variación del PT Piso contra la fila de arriba. Solo en las filas de datos (no en subtotales ni en el total).
    if (t.extras?.length && ex.length === app.length) {
      const datos = hoja.datos === 'plantas' ? datosPlantas : datosInventario;
      const capacidad = new Map<string, number>();
      for (const f of datos) if (f.capacidad > (capacidad.get(f.cd) ?? 0)) capacidad.set(f.cd, f.capacidad);
      // Las tablas que buscan (BUSCARV), calculadas con lo que el Excel tiene elegido en su hoja.
      const busquedas = new Map<string, Map<string, number>>();
      for (const e of t.extras) {
        if (typeof e !== 'object' || !('buscar' in e)) continue;
        const otra = HOJAS.find(x => x.nombre === e.buscar.hoja)!, to = otra.tablas.find(x => x.nombre === e.buscar.tabla)!;
        const vo = await vistaConEstadoExcel(otra, to);
        const k = to.filas.indexOf(e.buscar.llave), c = vo.valores.find(x => x.tituloValor === e.buscar.valor)!;
        const m = new Map<string, number>();
        let ultima = '';
        for (const f of vo.filas) { if (f.tipo !== 'hoja') continue; const et = (f.etiquetas[k] ?? '').trim() || ultima; ultima = et; const x = f.celdas[c.indice]; if (et && !m.has(et) && typeof x === 'number') m.set(et, x); }
        busquedas.set(`${e.buscar.hoja}|${e.buscar.tabla}|${e.buscar.valor}`, m);
      }
      const fechas = new Set((filtros.Fecha ?? []).map(Number));
      const transitos = new Map<string, number>();
      for (const f of datos) if ((!fechas.size || fechas.has(f.fecha)) && f.transitosLlave !== null && !transitos.has(`${f.centro}${f.codigo}`)) transitos.set(`${f.centro}${f.codigo}`, f.transitosLlave);
      const valoresExtras = calcularExtras(t, v, {
        capacidad: cd => capacidad.get(cd) ?? null,
        buscar: (b, clave) => busquedas.get(`${b.hoja}|${b.tabla}|${b.valor}`)?.get(clave) ?? null,
        transitos: llave => (transitos.size ? transitos.get(llave) ?? 0 : null),
      });
      // Columna del Excel de cada extra: las de siempre van pegadas a la tabla; las demás dicen su letra.
      let pegadas = 0;
      const columnaExcel = t.extras.map(e => (typeof e === 'string' ? rg.col2 + 1 + pegadas++ : rango(`${e.col}1`).col1));
      for (let i = 0; i < v.filas.length && errores.length < 20; i++) {
        if (v.filas[i].tipo !== 'hoja') continue;
        t.extras.forEach((e, k) => {
          const x = valoresExtras[i][k];
          const c = celdas.get(ref(primera + i, columnaExcel[k]));
          // Una fórmula que en el Excel no se arrastró hasta el final de la tabla (o un valor escrito solo arriba) no es
          // una diferencia de datos.
          if ((typeof e === 'string' && e.startsWith('copia:')) && (c === undefined || c.v === null)) { sinFormula++; return; }
          if (!igual(x, c)) errores.push(`fila ${primera + i} (${camE[i]}) ${tituloExtra(e)}: Excel ${muestra(c?.v)}, app ${muestra(x)}`);
        });
      }
    }
    if (errores.length) { tablasMal++; console.log(`✗ ${hoja.nombre} · ${t.nombre} (${excel.x.ubicacion.ref}):\n    ${errores.slice(0, 12).join('\n    ')}`); }
    else { tablasBien++; console.log(`✓ ${hoja.nombre} · ${t.nombre}: ${app.length} filas × ${v.valores.length} columnas iguales al Excel${empates ? ` (${empates} filas con el mismo valor de orden salen en otro orden)` : ''}${sinFormula ? ` (${sinFormula} filas sin la fórmula de la columna de al lado en el Excel)` : ''}`); }
  }
}
console.log(`\n${tablasBien} tablas iguales, ${tablasMal} con diferencias.`);
void textoCelda;

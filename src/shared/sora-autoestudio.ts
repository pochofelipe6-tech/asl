// WALL-E estudia por su cuenta la operación (nadie tiene que entrenarla): con los datos de cada módulo arma la serie diaria de sus
// cifras clave (las «vigilar» de cada vista), en total y por CD, y aprende qué es lo normal en cada una (el rango de los
// últimos 60 días). Con eso nota lo que se sale: valores fuera de lo normal, rachas, tendencias, récords, el día de la
// semana en que más se mueve cada cifra, qué CD suele liderar y qué CD dejó de reportar. Se recalcula cada vez que llega
// una carga nueva, así que siempre aprende de lo último.
import { cambioSemanal, formatear, textoCambio, textoDia, umbralTendencia } from './sora.ts';
import type { Aprendizaje, Hallazgo, Medida, Patron, VistaCualquiera } from './sora.ts';
import { diaSemana } from './t1.ts';

/** Días hacia atrás que se estudian. */
const VENTANA = 60;
/** Días con dato que hacen falta para saber qué es lo normal. */
const MIN_DIAS = 10;
const NOMBRE_DIA = ['domingos', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábados'];

function cuantil(ordenados: readonly number[], q: number): number {
  const i = (ordenados.length - 1) * q;
  const a = Math.floor(i), b = Math.ceil(i);
  return ordenados[a] + (ordenados[b] - ordenados[a]) * (i - a);
}
/** Cuánto se mueve la cifra un día normal (desviación robusta: no la dañan los días raros). */
function escala(valores: readonly number[], medio: number, bajo: number, alto: number): number {
  const desv = valores.map(v => Math.abs(v - medio)).sort((a, b) => a - b);
  return cuantil(desv, 0.5) * 1.4826 || (alto - bajo) / 2.56 || Math.abs(medio) * 0.1 || 1;
}
/** Si subir es bueno (true), malo (false) o ni lo uno ni lo otro (null). */
const subirEs = (m: Medida<unknown>) => (m.altoEsBueno === undefined ? null : m.altoEsBueno);

type Nuevo = (h: Omit<Hallazgo, 'vista' | 'modulo' | 'ruta'>) => void;

/** El patrón de una serie diaria (null si tiene muy pocos días). */
function analizar(v: VistaCualquiera, m: Medida<unknown>, ambito: string | null, serie: [number, number][]): Patron | null {
  if (serie.length < 3) return null;
  const [ud, ux] = serie[serie.length - 1];
  const previos = serie.slice(0, -1).map(x => x[1]).sort((a, b) => a - b);
  const acum = m.tiempo === 'flujo';
  const ventana = (a: number, b: number) => {
    const xs = serie.filter(([d]) => d > a && d <= b).map(x => x[1]);
    if (acum) return serie[0][0] <= a + 1 ? xs.reduce((s, x) => s + x, 0) : null;
    return xs.length >= 4 ? xs.reduce((s, x) => s + x, 0) / xs.length : null;
  };
  return {
    vista: v.id, medida: m.clave, nombre: m.nombre, formato: m.formato, tiempo: m.tiempo, ambito, dias: serie.length,
    bajo: cuantil(previos, 0.1), medio: cuantil(previos, 0.5), alto: cuantil(previos, 0.9),
    ultimo: { dia: ud, valor: ux }, semana: ventana(ud - 7, ud), semanaAntes: ventana(ud - 14, ud - 7), serie,
  };
}

/**
 * Lo que se nota en un patrón: fuera de lo normal, rachas, tendencias, récords y días de la semana. callarCero: el total
 * ya quedó en cero (falta un archivo), así que no se repite CD por CD. Devuelve true si la cifra quedó en cero.
 */
function notar(v: VistaCualquiera, m: Medida<unknown>, p: Patron, nuevo: Nuevo, callarCero = false): boolean {
  const total = p.ambito === null;
  const sujeto = `${m.nombre} ${p.ambito ? `en ${p.ambito}` : v.base ? 'en la regional' : 'en total'}`;
  const f = m.formato;
  const [ud, ux] = [p.ultimo.dia, p.ultimo.valor];
  const nivel = (sube: boolean): Hallazgo['nivel'] => { const b = subirEs(m); return b === null ? 'alerta' : b === sube ? 'bien' : 'alerta'; };
  const previos = p.serie.slice(0, -1).map(x => x[1]);
  const extra = total ? 3 : 0;
  let cero = false;
  const nota: Nuevo = h => nuevo({ ...h, medida: m.clave, ambito: p.ambito });

  // Rachas: varios días seguidos fuera de lo que era normal antes de la última semana.
  let racha = false;
  if (p.serie.length >= 21) {
    const antes = p.serie.slice(0, -7).map(x => x[1]).sort((a, b) => a - b);
    const b10 = cuantil(antes, 0.1), b90 = cuantil(antes, 0.9);
    const arriba = ux > b90;
    let k = 0;
    for (let i = p.serie.length - 1; i >= 0 && (arriba ? p.serie[i][1] > b90 : p.serie[i][1] < b10); i--) k++;
    const rel = Math.abs(ux - cuantil(antes, 0.5)) / (Math.abs(cuantil(antes, 0.5)) || 1);
    if (k >= 3 && (f === 'pct' ? Math.abs(ux - cuantil(antes, 0.5)) >= 0.03 : rel >= 0.05)) {
      racha = true;
      nota({ tipo: 'racha', nivel: nivel(arriba), peso: 4 + Math.min(k, 10) + extra,
        texto: `${sujeto} lleva ${k} días seguidos por ${arriba ? 'encima' : 'debajo'} de lo normal (${formatear(b10, f)} a ${formatear(b90, f)}); el ${textoDia(ud)} va en ${formatear(ux, f)}.` });
    }
  }

  // El último día fuera de lo normal (y si es récord).
  if (!racha && previos.length >= MIN_DIAS) {
    const z = (ux - p.medio) / escala(previos, p.medio, p.bajo, p.alto);
    const dif = Math.abs(ux - p.medio);
    const grande = f === 'pct' ? dif >= 0.03 : dif / (Math.abs(p.medio) || 1) >= 0.05;
    if (Math.abs(z) >= 3 && (ux > p.alto || ux < p.bajo) && grande) {
      const arriba = ux > p.medio;
      const record = previos.length >= 20 && (arriba ? ux > Math.max(...previos) : ux < Math.min(...previos));
      const vacio = ux === 0 && p.medio > 0 && m.tiempo === 'foto';
      cero = vacio;
      if (!(vacio && callarCero)) nota({ tipo: 'fuera', nivel: nivel(arriba), peso: Math.min(Math.abs(z), 12) + extra + (vacio ? 6 : 0),
        texto: `${sujeto} el ${textoDia(ud)}: ${formatear(ux, f)}, ${arriba ? 'por encima' : 'por debajo'} de lo normal (${formatear(p.bajo, f)} a ${formatear(p.alto, f)})`
          + `${record ? `; es el ${arriba ? 'más alto' : 'más bajo'} de los últimos ${p.dias} días` : ''}.${vacio ? ` ¿Faltó subir el archivo de ese día?${total ? ' Está en cero en todos los CD.' : ''}` : ''}` });
    } else if (total && previos.length >= 20 && (ux > Math.max(...previos) || ux < Math.min(...previos))) {
      const arriba = ux > Math.max(...previos);
      nota({ tipo: 'record', nivel: 'info', peso: 2 + extra, texto: `${sujeto} el ${textoDia(ud)} (${formatear(ux, f)}) es el ${arriba ? 'más alto' : 'más bajo'} de los últimos ${p.dias} días con datos.` });
    }
  }

  // Tendencia: la última semana frente a la anterior.
  const rel = cambioSemanal(p);
  if (rel !== null && p.semana !== null && p.semanaAntes !== null) {
    const umbral = umbralTendencia(p);
    if (Math.abs(rel) >= umbral) {
      const sube = rel > 0;
      const b = subirEs(m);
      nota({ tipo: 'tendencia', nivel: b === null ? 'info' : b === sube ? 'bien' : 'alerta', peso: (total ? 4 : 1) + Math.min(Math.abs(rel) / (f === 'pct' ? 3 : 10), 4),
        texto: `${sujeto} viene ${sube ? 'subiendo' : 'bajando'}: ${m.tiempo === 'flujo' ? 'la última semana sumó' : 'en la última semana promedió'} ${formatear(p.semana, f)} frente a ${formatear(p.semanaAntes, f)} la anterior (${textoCambio(rel, f)}).` });
    }
  }

  if (!total) return cero;
  // Lo normal en total y el día de la semana en que más (o menos) se mueve.
  if (previos.length >= MIN_DIAS) {
    nota({ tipo: 'rango', nivel: 'info', peso: 0.5,
      texto: `Lo normal de ${m.nombre} ${v.base ? 'en la regional' : 'en total'}${m.tiempo === 'flujo' ? ' por día' : ''}: de ${formatear(p.bajo, f)} a ${formatear(p.alto, f)} (lo típico, ${formatear(p.medio, f)}), según ${p.dias} días.` });
  }
  if (p.serie.length >= 21) {
    const porDia = new Map<number, number[]>();
    const agregar = (d: number, x: number) => { const w = diaSemana(d); const l = porDia.get(w); if (l) l.push(x); else porDia.set(w, [x]); };
    if (m.tiempo === 'flujo') {
      // Los días sin movimiento también cuentan (en cero).
      const valores = new Map(p.serie);
      for (let d = p.serie[0][0]; d <= ud; d++) agregar(d, valores.get(d) ?? 0);
    } else for (const [d, x] of p.serie) agregar(d, x);
    const medias = [...porDia].filter(([, l]) => l.length >= 2).map(([w, l]) => ({ w, x: l.reduce((s, y) => s + y, 0) / l.length }));
    if (medias.length >= 5) {
      const general = medias.reduce((s, y) => s + y.x, 0) / medias.length;
      medias.sort((a, b) => b.x - a.x);
      const alto = medias[0], bajo = medias[medias.length - 1];
      if (general > 0 && alto.x >= general * 1.2) {
        const tambien = bajo.x <= general * 0.6 ? `; los ${NOMBRE_DIA[bajo.w]}, ${formatear(bajo.x, f)}` : '';
        nota({ tipo: 'semana', nivel: 'info', peso: 1.5,
          texto: `${sujeto} suele ser más alto los ${NOMBRE_DIA[alto.w]}: ${formatear(alto.x, f)} en promedio, frente a ${formatear(general, f)} un día cualquiera${tambien}.` });
      }
    }
  }
  return cero;
}

/** Estudia todos los módulos y devuelve lo que aprendió. hoy: el día de hoy (no se mira el futuro, como el plan TMS). */
export function estudiarOperacion(vistas: readonly VistaCualquiera[], hoy: number): Aprendizaje {
  const t0 = Date.now();
  const patrones: Patron[] = [], hallazgos: Hallazgo[] = [];
  let cifras = 0;
  for (const v of vistas) {
    const medidas = (v.vigilar ?? []).map(k => v.medidas.find(m => m.clave === k)).filter((m): m is Medida<unknown> => m !== undefined);
    if (!medidas.length || !v.filas.length) continue;
    const nuevo: Nuevo = h => { hallazgos.push({ vista: v.id, modulo: v.nombre, ruta: v.ruta, ...h }); };
    const dimCd = v.dimensiones.find(d => d.clave === 'cd');
    let ultimo = -Infinity;
    for (const f of v.filas) { const d = v.dia(f); if (d > ultimo && d <= hoy) ultimo = d; }
    if (!Number.isFinite(ultimo)) continue;
    const desde = ultimo - VENTANA + 1;
    const base = v.base?.(false) ?? null;
    const total = new Map<number, unknown[]>(), porCd = new Map<string, Map<number, unknown[]>>();
    const plantas = new Set<string>();
    const poner = (m: Map<number, unknown[]>, d: number, f: unknown) => { const l = m.get(d); if (l) l.push(f); else m.set(d, [f]); };
    for (const f of v.filas) {
      const d = v.dia(f);
      if (d < desde || d > ultimo) continue;
      const enTotal = !base || base(f);
      if (enTotal) poner(total, d, f);
      const cd = dimCd?.valor(f);
      if (!cd) continue;
      if (!enTotal) plantas.add(cd);
      let m = porCd.get(cd);
      if (!m) porCd.set(cd, m = new Map());
      poner(m, d, f);
    }

    // Un CD que siempre reporta y el último día no tiene datos (solo en módulos de fotos diarias, como el inventario).
    if (medidas[0].tiempo === 'foto') {
      for (const [cd, dias] of porCd) {
        if (dias.has(ultimo)) continue;
        let recientes = 0;
        for (let d = ultimo - 14; d < ultimo; d++) if (dias.has(d)) recientes++;
        const suyo = Math.max(...dias.keys());
        if (recientes >= 10) nuevo({ tipo: 'sin-datos', nivel: 'alerta', peso: 9, ambito: cd, texto: `${cd} no tiene datos de ${v.nombre} del ${textoDia(ultimo)}; el último que tiene es del ${textoDia(suyo)}.` });
      }
    }

    for (const m of medidas) {
      const deCd: Patron[] = [];
      let totalEnCero = false;
      for (const [ambito, dias] of [[null, total] as const, ...porCd]) {
        const serie: [number, number][] = [];
        for (const [d, filas] of [...dias].sort((a, b) => a[0] - b[0])) {
          const x = m.calcular(filas);
          if (x !== null && Number.isFinite(x)) serie.push([d, x]);
        }
        cifras += serie.length;
        const p = analizar(v, m, ambito, serie);
        if (!p) continue;
        patrones.push(p);
        if (ambito !== null && !plantas.has(ambito) && p.dias >= MIN_DIAS) deCd.push(p);
        const cero = notar(v, m, p, nuevo, totalEnCero);
        if (ambito === null) totalEnCero = cero;
      }
      // Qué CD suele tener la cifra más alta y cuál la más baja.
      if (deCd.length >= 3) {
        deCd.sort((a, b) => b.medio - a.medio);
        const a = deCd[0], b = deCd[deCd.length - 1];
        nuevo({ tipo: 'lider', nivel: 'info', peso: 1,
          texto: `${m.nombre}: normalmente el CD más alto es ${a.ambito} (${formatear(a.medio, m.formato)}) y el más bajo ${b.ambito} (${formatear(b.medio, m.formato)}).` });
      }
    }
  }
  const orden = { alerta: 0, bien: 1, info: 2 };
  hallazgos.sort((a, b) => orden[a.nivel] - orden[b.nivel] || b.peso - a.peso);
  return { hoy, patrones, hallazgos, cifras, ms: Date.now() - t0 };
}

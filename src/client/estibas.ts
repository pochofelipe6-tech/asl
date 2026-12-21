// Control de facturación de estibas (/estibas): el Z45 de SAP. Trae del servidor todas las cargas juntas (en columnas) y
// calcula todo en el navegador con src/shared/estibas.ts (ahí viven las reglas del tablero original; aquí solo se dibuja).
// Misma familia visual que Bajas y Seguimiento T1 (usa t1.css), con el diseño del boceto 1 (todo en una pantalla).
// Tema, usuario y salida: modulos.ts.
import { porId } from './dom';
import { elegirPedidos, rangoPedido, tomarPedidoSora } from './pedido-sora';
import { diaDeIso, fechaDeDia, isoDeDia } from '../shared/t1';
import { CAJAS_SEGUIDAS, CAJA_POR_DEFECTO, calcularEstibas, documentosEstibas, nombreDestino, nombreCentro, opcionesEstibas } from '../shared/estibas';
import type { ColumnasEstibas, Dia, DocumentoEstibas, FiltrosEstibas, ResultadoEstibas } from '../shared/estibas';
import type { RespuestaWorkerCargas } from './cargas-worker';

const SIN_CONEXION = 'Sin conexión con el servidor. Revisa tu red e inténtalo de nuevo.';

// ---------- Formatos ----------

const cifra = (n: number) => Math.round(n).toLocaleString('es-CO');
const formatoFecha = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', timeZone: 'UTC' });
const fecha = (dia: number) => formatoFecha.format(fechaDeDia(dia));
const formatoMomento = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
const plural = (n: number, uno: string, varios: string) => `${cifra(n)} ${n === 1 ? uno : varios}`;

function crear<K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] {
  const el = document.createElement(etiqueta);
  if (clase) el.className = clase;
  if (texto !== undefined) el.textContent = texto;
  return el;
}

// ---------- Estado ----------

interface Carga { archivo: string; filas: number; desde: string; hasta: string; usuario_nombre: string | null; creado_en: string; cargas?: number }

let documentos: DocumentoEstibas[] | null = null;
let carga: Carga | null = null;
let resultado: ResultadoEstibas | null = null;
let cargando: Promise<void> | null = null;
let pagina = 0;

const anuncio = porId('esAnuncio');
const resumenTexto = porId('esResumen');
const tablero = porId('esTablero');
const campoCentro = porId<HTMLSelectElement>('esCentro');
const campoDestino = porId<HTMLSelectElement>('esDestino');
const campoDesde = porId<HTMLInputElement>('esDesde');
const campoHasta = porId<HTMLInputElement>('esHasta');
const campoBuscar = porId<HTMLInputElement>('esBuscar');

function filtroActual(): FiltrosEstibas {
  return {
    centro: campoCentro.value || undefined,
    destino: campoDestino.value || undefined,
    desde: campoDesde.value ? diaDeIso(campoDesde.value) : undefined,
    hasta: campoHasta.value ? diaDeIso(campoHasta.value) : undefined,
    buscar: campoBuscar.value.trim() || undefined,
  };
}

/** Llena un desplegable y conserva lo elegido si sigue existiendo. */
function llenar(campo: HTMLSelectElement, primero: string, valores: readonly string[], etiqueta: (v: string) => string) {
  const antes = campo.value;
  campo.replaceChildren(new Option(primero, ''), ...valores.map(v => new Option(etiqueta(v), v)));
  campo.value = valores.includes(antes) ? antes : '';
}

// ---------- Dibujo (diseño del boceto 1) ----------

const SVG = 'http://www.w3.org/2000/svg';
function nodo<K extends keyof SVGElementTagNameMap>(etiqueta: K, atributos: Record<string, string | number>, texto?: string): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG, etiqueta);
  for (const [k, v] of Object.entries(atributos)) el.setAttribute(k, String(v));
  if (texto !== undefined) el.textContent = texto;
  return el;
}
const vacio = (texto: string) => crear('p', 't1-grafico-vacio', texto);
const COLOR = { envases: '#ffd100', cola: '#338ced', madera: '#a3abb8', plasticas: '#6b7585' } as const;
const diaMes = (dia: number) => fecha(dia).slice(0, 5);
const corta = (n: number) => (Math.abs(n) >= 10_000 ? `${(n / 1000).toLocaleString('es-CO', { maximumFractionDigits: 1 })}k` : cifra(n));

/** Línea chiquita de la tendencia diaria, al pie de cada KPI. */
function pintarChispas(dias: readonly Dia[]) {
  const series: Record<string, { valores: number[]; color: string }> = {
    facturas: { valores: dias.map(d => d.facturas), color: COLOR.envases },
    carga: { valores: dias.map(d => d.envases + d.cola), color: COLOR.envases },
    cola: { valores: dias.map(d => d.cola), color: COLOR.cola },
    madera: { valores: dias.map(d => d.madera), color: COLOR.madera },
  };
  for (const art of document.querySelectorAll<HTMLElement>('.es-kpis [data-serie]')) {
    art.querySelector('.es-chispa')?.remove();
    const s = series[art.dataset.serie ?? ''];
    if (!s || s.valores.length < 2) continue;
    const W = 120, H = 38, max = Math.max(1, ...s.valores);
    const puntos = s.valores.map((v, i) => `${(i / (s.valores.length - 1)) * W},${H - 3 - (v / max) * (H - 8)}`).join(' ');
    const svg = nodo('svg', { viewBox: `0 0 ${W} ${H}`, class: 'es-chispa', 'aria-hidden': 'true', preserveAspectRatio: 'none' });
    svg.append(nodo('polyline', { points: `0,${H} ${puntos} ${W},${H}`, fill: s.color, opacity: 0.16, stroke: 'none' }),
      nodo('polyline', { points: puntos, fill: 'none', stroke: s.color, 'stroke-width': 2, 'vector-effect': 'non-scaling-stroke' }));
    art.append(svg);
  }
}

/** Leyenda: muestra de color, nombre y cifra (con el porcentaje si se da el total). */
function leyenda(caja: HTMLElement, items: { nombre: string; valor: number; color: string }[], total?: number) {
  caja.replaceChildren(...items.map(it => {
    const item = crear('div', 'es-leyenda-item');
    const muestra = crear('i');
    muestra.style.background = it.color;
    const texto = crear('span', undefined, it.nombre);
    const b = crear('b', undefined, cifra(it.valor));
    if (total) b.append(crear('small', undefined, ` ${Math.round((it.valor / (total || 1)) * 100)}%`));
    texto.append(b);
    item.append(muestra, texto);
    return item;
  }));
}

const SERIES_DIA = [{ clave: 'envases', nombre: 'Envases', color: COLOR.envases }, { clave: 'cola', nombre: 'Plástico cola', color: COLOR.cola }, { clave: 'madera', nombre: 'Madera vacía', color: COLOR.madera }] as const;
/** Columnas apiladas por día (envases, plástico cola y madera vacía) con el total arriba. */
function pintarPorDia(dias: readonly Dia[]) {
  const caja = porId('esPorDia');
  const ancho = Math.floor(caja.clientWidth);
  if (!ancho) return;
  if (!dias.length) { caja.replaceChildren(vacio('Sin facturas con los filtros elegidos.')); return; }
  const ALTO = 240, ARRIBA = 22, ABAJO = 26;
  const tope = Math.max(1, ...dias.map(d => d.envases + d.cola + d.madera));
  const paso = ancho / dias.length, grosor = Math.min(38, paso * 0.66);
  const y = (v: number) => ARRIBA + (ALTO - ARRIBA - ABAJO) * (1 - v / tope);
  const svg = nodo('svg', { width: ancho, height: ALTO, viewBox: `0 0 ${ancho} ${ALTO}`, class: 'es-svg', role: 'img', 'aria-label': 'Estibas facturadas por día' });
  svg.append(nodo('line', { x1: 0, x2: ancho, y1: ALTO - ABAJO, y2: ALTO - ABAJO, class: 'es-base' }));
  const cadaCuanto = Math.ceil(dias.length / Math.max(1, Math.floor(ancho / 46)));
  dias.forEach((d, i) => {
    const x = paso * i + (paso - grosor) / 2;
    const g = nodo('g', {});
    g.append(nodo('title', {}, `${fecha(d.dia)} · ${plural(d.facturas, 'factura', 'facturas')} · ${SERIES_DIA.map(s => `${s.nombre}: ${cifra(d[s.clave])}`).join(' · ')}`));
    let acumulado = 0;
    for (const s of SERIES_DIA) {
      const v = d[s.clave];
      if (v > 0) g.append(nodo('rect', { x, width: grosor, y: y(acumulado + v), height: y(acumulado) - y(acumulado + v), fill: s.color, rx: 2 }));
      acumulado += v;
    }
    if (acumulado > 0 && paso >= 34) g.append(nodo('text', { x: x + grosor / 2, y: y(acumulado) - 6, 'text-anchor': 'middle', class: 'es-cifra' }, corta(acumulado)));
    if (i % cadaCuanto === 0) g.append(nodo('text', { x: x + grosor / 2, y: ALTO - 8, 'text-anchor': 'middle', class: 'es-eje' }, diaMes(d.dia)));
    svg.append(g);
  });
  caja.replaceChildren(svg);
}

/** Dona con la composición y el total en el centro. */
function pintarComposicion(r: ResultadoEstibas) {
  const c = r.composicion;
  const items = [{ nombre: 'Estibas de envases', valor: c.envases, color: COLOR.envases }, { nombre: 'Plástico cola', valor: c.cola, color: COLOR.cola }, { nombre: 'Madera suelta', valor: c.maderaSuelta, color: COLOR.madera }];
  const total = c.envases + c.cola + c.maderaSuelta;
  const R = 70, G = 22, largo = 2 * Math.PI * R;
  const svg = nodo('svg', { viewBox: '0 0 200 200', class: 'es-dona', role: 'img', 'aria-label': `Composición de la carga: ${cifra(total)} estibas` });
  svg.append(nodo('circle', { cx: 100, cy: 100, r: R, fill: 'none', class: 'es-dona-fondo', 'stroke-width': G }));
  let inicio = 0;
  for (const it of items) {
    const l = total ? (it.valor / total) * largo : 0;
    if (l > 0) svg.append(nodo('circle', { cx: 100, cy: 100, r: R, fill: 'none', stroke: it.color, 'stroke-width': G, 'stroke-dasharray': `${l} ${largo - l}`, 'stroke-dashoffset': -inicio, transform: 'rotate(-90 100 100)' }));
    inicio += l;
  }
  svg.append(nodo('text', { x: 100, y: 100, 'text-anchor': 'middle', class: 'es-dona-valor' }, cifra(total)), nodo('text', { x: 100, y: 122, 'text-anchor': 'middle', class: 'es-dona-sub' }, 'estibas'));
  porId('esDona').replaceChildren(svg);
  leyenda(porId('esLeyenda'), [...items, { nombre: 'Estibas plásticas facturadas', valor: c.plasticas, color: COLOR.plasticas }], total);
}

interface FilaBarra { nombre: string; partes: { valor: number; color: string }[]; cifras?: number[] }
/** Barras horizontales (apiladas si hay varias partes). Con "titulos", una cifra por parte en su columna. */
function barras(caja: HTMLElement, filas: readonly FilaBarra[], sinDatos: string, titulos?: { nombre: string; color: string }[]) {
  if (!filas.length) { caja.replaceChildren(vacio(sinDatos)); return; }
  const tope = Math.max(1, ...filas.map(f => f.partes.reduce((s, p) => s + p.valor, 0)));
  const columnas = titulos?.length ?? 1;
  caja.style.setProperty('--es-cifras', String(columnas));
  const lista: HTMLElement[] = [];
  if (titulos) {
    const cabeza = crear('div', 'es-barra es-barra-cabeza');
    cabeza.append(crear('span'), crear('span'), ...titulos.map(t => { const s = crear('span', 'es-barra-valor'); const i = crear('i'); i.style.background = t.color; s.append(i, t.nombre); return s; }));
    lista.push(cabeza);
  }
  for (const f of filas) {
    const total = f.partes.reduce((s, p) => s + p.valor, 0);
    const fila = crear('div', 'es-barra');
    fila.title = `${f.nombre}: ${titulos ? titulos.map((t, i) => `${t.nombre} ${cifra(f.partes[i]?.valor ?? 0)}`).join(' · ') : plural(total, 'estiba', 'estibas')}`;
    const pista = crear('span', 'es-barra-pista');
    for (const p of f.partes) { const i = crear('i'); i.style.width = `${(Math.max(0, p.valor) / tope) * 100}%`; i.style.background = p.color; pista.append(i); }
    fila.append(crear('span', 'es-barra-nombre', f.nombre), pista, ...(f.cifras ?? [total]).map(v => crear('span', 'es-barra-valor', cifra(v))));
    lista.push(fila);
  }
  caja.replaceChildren(...lista);
}

interface GrupoColumnas { nombre: string; valores: number[] }
const medidor = document.createElement('canvas').getContext('2d');
function anchoTexto(texto: string, letra: string) {
  if (!medidor) return texto.length * 7;
  medidor.font = letra;
  return medidor.measureText(texto).width;
}
/** Columnas agrupadas (una por serie, lado a lado) con su cifra encima. Si no caben, la gráfica se desplaza de lado. */
function columnas(caja: HTMLElement, grupos: readonly GrupoColumnas[], series: readonly { nombre: string; color: string }[], alto: number, maxBarra: number) {
  const visible = Math.floor(caja.clientWidth);
  if (!visible) return;
  if (!grupos.length) { caja.replaceChildren(vacio('Sin facturas con los filtros elegidos.')); return; }
  const k = series.length, separa = 3, ARRIBA = 24, ABAJO = 40;
  // Cada grupo necesita al menos el ancho de su nombre; si no caben todos, la gráfica se alarga y se desplaza de lado.
  const letra = getComputedStyle(caja).fontFamily;
  const nombreMasLargo = Math.max(...grupos.map(g => {
    const partes = /^(.*?)\s*(\([^)]*\))$/.exec(g.nombre);
    return Math.max(anchoTexto(partes ? partes[1] : g.nombre, `700 11.5px ${letra}`), partes ? anchoTexto(partes[2], `600 10.5px ${letra}`) : 0);
  }));
  // Si falta poco, los nombres se achican un poco (hasta 70 %); si falta más, la gráfica se alarga y se desplaza de lado.
  const libre = (visible - 16) / grupos.length, escala = Math.min(1, (libre - 4) / nombreMasLargo);
  const cabe = libre >= 44 && escala >= 0.7;
  const ancho = cabe ? visible : Math.ceil(grupos.length * (Math.max(62, nombreMasLargo + 4) + 6) + 16);
  const letraNombre = `${(cabe ? 11.5 * escala : 11.5).toFixed(1)}px`, letraCodigo = `${(cabe ? 10.5 * escala : 10.5).toFixed(1)}px`;
  const tope = Math.max(1, ...grupos.flatMap(g => g.valores));
  const bruto = 10 ** Math.floor(Math.log10(tope / 5));
  const paso = [1, 2, 2.5, 5, 10, 20].map(m => m * bruto).find(v => Math.ceil(tope / v) <= 5) ?? tope;
  const max = Math.ceil(tope / paso) * paso;
  const y = (v: number) => ARRIBA + (alto - ARRIBA - ABAJO) * (1 - v / max);
  const porGrupo = (ancho - 16) / grupos.length;
  const barra = Math.min(maxBarra, (porGrupo * 0.78 - separa * (k - 1)) / k), bloque = barra * k + separa * (k - 1);
  // Cifras completas siempre; con columnas angostas, en letra más chica.
  const letraCifra = barra >= 26 ? '' : '9px';
  const svg = nodo('svg', { width: ancho, height: alto, viewBox: `0 0 ${ancho} ${alto}`, class: 'es-svg', role: 'img', 'aria-label': series.map(s => s.nombre).join(' y ') });
  for (let v = paso; v <= max; v += paso) svg.append(nodo('line', { x1: 8, x2: ancho - 8, y1: y(v), y2: y(v), class: 'es-guia' }));
  svg.append(nodo('line', { x1: 8, x2: ancho - 8, y1: y(0), y2: y(0), class: 'es-base' }));
  grupos.forEach((g, i) => {
    const centro = 8 + porGrupo * (i + 0.5), x0 = centro - bloque / 2;
    const el = nodo('g', {});
    el.append(nodo('title', {}, `${g.nombre} · ${series.map((s, j) => `${s.nombre}: ${cifra(g.valores[j] ?? 0)}`).join(' · ')}`));
    g.valores.forEach((v, j) => {
      const x = x0 + j * (barra + separa), arriba = y(v), r = Math.min(5, barra / 2, y(0) - arriba);
      if (v > 0) el.append(nodo('path', { fill: series[j].color, d: `M${x},${y(0)}V${arriba + r}Q${x},${arriba} ${x + r},${arriba}H${x + barra - r}Q${x + barra},${arriba} ${x + barra},${arriba + r}V${y(0)}Z` }));
      if (v > 0) { const t = nodo('text', { x: x + barra / 2, y: arriba - 5, 'text-anchor': 'middle', class: 'es-cifra' }, cifra(v)); t.style.fontSize = letraCifra; el.append(t); }
    });
    // El nombre en una línea y el código del CD (si lo tiene) debajo.
    const partes = /^(.*?)\s*(\([^)]*\))$/.exec(g.nombre);
    const nombre = nodo('text', { x: centro, y: y(0) + 17, 'text-anchor': 'middle', class: 'es-col-nombre' }, partes ? partes[1] : g.nombre);
    nombre.style.fontSize = letraNombre;
    el.append(nombre);
    if (partes) { const codigo = nodo('text', { x: centro, y: y(0) + 31, 'text-anchor': 'middle', class: 'es-col-codigo' }, partes[2]); codigo.style.fontSize = letraCodigo; el.append(codigo); }
    svg.append(el);
  });
  caja.replaceChildren(svg);
}

function pintarCentrosYPlantas(r: ResultadoEstibas) {
  columnas(porId('esCentros'), r.porCentro.map(c => ({ nombre: c.nombre, valores: [c.carga, c.madera] })), [{ nombre: 'Carga', color: COLOR.envases }, { nombre: 'Vacías', color: COLOR.madera }], 300, 30);
  columnas(porId('esPlantas'), r.porPlanta.map(p => ({ nombre: p.nombre, valores: [p.envases, p.cola] })), [{ nombre: 'Envases', color: COLOR.envases }, { nombre: 'Cola', color: COLOR.cola }], 270, 44);
}

// Cajas plásticas solas: una ficha por referencia; la elegida muestra sus CD y sus plantas.
let cajaElegida = CAJA_POR_DEFECTO;
const fichas = porId('esFichas');
function pintarFichas(r: ResultadoEstibas) {
  fichas.replaceChildren(...CAJAS_SEGUIDAS.map(c => {
    const total = (r.cajasPorCd[c.material] ?? []).reduce((s, v) => s + v.valor, 0);
    const b = crear('button', 'es-ficha');
    b.type = 'button';
    b.dataset.caja = c.material;
    b.setAttribute('aria-pressed', String(c.material === cajaElegida));
    b.append(crear('span', 'es-ficha-nombre', c.nombre), crear('strong', undefined, cifra(total)), crear('small', undefined, total === 1 ? 'estiba sola' : 'estibas solas'));
    b.addEventListener('click', () => { cajaElegida = c.material; pintarFichas(r); });
    return b;
  }));
  const nombre = CAJAS_SEGUIDAS.find(c => c.material === cajaElegida)?.nombre ?? '';
  porId('esCajaCdT').textContent = `${nombre} · por CD de origen`;
  porId('esCajaDestT').textContent = `${nombre} · por planta destino`;
  const sinDatos = 'Sin estibas facturadas solas de esta referencia con los filtros elegidos.';
  barras(porId('esCajaCd'), (r.cajasPorCd[cajaElegida] ?? []).map(v => ({ nombre: v.nombre, partes: [{ valor: v.valor, color: COLOR.cola }] })), sinDatos);
  barras(porId('esCajaDestino'), (r.cajasPorDestino[cajaElegida] ?? []).map(v => ({ nombre: v.nombre, partes: [{ valor: v.valor, color: COLOR.cola }] })), sinDatos);
}

function pintarMatriz(r: ResultadoEstibas) {
  const caja = porId('esMatriz');
  if (!r.matriz.length) { caja.replaceChildren(vacio('No hay estibas de estas referencias facturadas solas con los filtros elegidos.')); return; }
  const tabla = crear('table', 'es-tabla es-matriz');
  const cabeza = tabla.createTHead().insertRow();
  for (const t of ['Destino', ...CAJAS_SEGUIDAS.map(c => c.nombre)]) cabeza.append(crear('th', undefined, t));
  const cuerpo = tabla.createTBody();
  for (const f of r.matriz) {
    const fila = cuerpo.insertRow();
    fila.append(crear('th', undefined, f.destino));
    for (const { material } of CAJAS_SEGUIDAS) fila.append(crear('td', 'num', f.valores[material] ? cifra(f.valores[material]) : '—'));
  }
  const totales = CAJAS_SEGUIDAS.map(({ material }) => r.matriz.reduce((s, f) => s + f.valores[material], 0));
  const pie = tabla.createTFoot().insertRow();
  pie.append(crear('th', undefined, 'Total'), ...totales.map(t => crear('td', 'num', t ? cifra(t) : '—')));
  const desliza = crear('div', 'es-tabla-caja');
  desliza.setAttribute('role', 'region');
  desliza.setAttribute('aria-label', 'Estibas de cajas plásticas facturadas solas por destino');
  desliza.tabIndex = 0;
  desliza.append(tabla);
  const total = totales.reduce((a, b) => a + b, 0);
  caja.replaceChildren(desliza, crear('p', 'es-pie', `${plural(r.matriz.length, 'planta', 'plantas')} · ${plural(total, 'estiba', 'estibas')} de cajas plásticas facturadas solas.`));
}

/** Documentos por página en el detalle (cada uno con todas sus referencias). */
const POR_PAGINA = 100;
const COLUMNAS_DETALLE = ['Doc.mat.', 'Referencia facturada', 'Descripción de referencia', 'Cantidad SAP', 'Cantidad de estibas', 'Destino', 'Tipo'];
function pintarDetalle(r: ResultadoEstibas) {
  const caja = porId('esDetalle');
  porId('esDetResumen').textContent = `${plural(r.documentos.length, 'factura', 'facturas')} · ${plural(r.lineas, 'línea', 'líneas')}`;
  porId('esDetS').textContent = `${plural(r.documentos.length, 'documento', 'documentos')} · ${plural(r.lineas, 'línea', 'líneas')} de material · cantidades de SAP en valor absoluto. En amarillo, las cajas plásticas facturadas sin envases asociados.`;
  porId<HTMLButtonElement>('esExportar').disabled = !r.documentos.length;
  if (!r.documentos.length) { caja.replaceChildren(vacio('No hay documentos que coincidan con los filtros.')); return; }
  const paginas = Math.ceil(r.documentos.length / POR_PAGINA);
  pagina = Math.min(pagina, paginas - 1);
  const tabla = crear('table', 'es-tabla es-detalle');
  const cabeza = tabla.createTHead().insertRow();
  COLUMNAS_DETALLE.forEach((t, i) => cabeza.append(crear('th', i === 3 || i === 4 ? 'num' : undefined, t)));
  const cuerpo = tabla.createTBody();
  for (const g of r.documentos.slice(pagina * POR_PAGINA, (pagina + 1) * POR_PAGINA)) {
    g.lineas.forEach((l, i) => {
      const fila = cuerpo.insertRow();
      if (l.cajaSola) { fila.className = 'es-caja-sola'; fila.title = 'Caja plástica facturada sin envases asociados'; }
      if (i === 0) {
        const doc = crear('th', 'es-doc', g.documento);
        doc.rowSpan = g.lineas.length;
        doc.scope = 'rowgroup';
        fila.append(doc);
      }
      const tipo = crear('span', `es-tipo${l.tipo === 'Madera' ? ' es-tipo-madera' : l.tipo === 'Sin maestro' ? ' es-tipo-sin' : ''}`, l.tipo);
      const celdaTipo = crear('td');
      celdaTipo.append(tipo);
      fila.append(crear('td', 'es-material', l.material), crear('td', undefined, l.descripcion), crear('td', 'num', cifra(l.cantidad)),
        crear('td', 'num', l.estibas === null ? '—' : cifra(l.estibas)), crear('td', undefined, nombreDestino(l.destino)), celdaTipo);
    });
  }
  const desliza = crear('div', 'es-tabla-caja es-detalle-caja');
  desliza.setAttribute('role', 'region');
  desliza.setAttribute('aria-label', 'Facturación por documento y referencia');
  desliza.tabIndex = 0;
  desliza.append(tabla);
  const partes: HTMLElement[] = [desliza];
  if (paginas > 1) {
    const nav = crear('div', 'es-paginas');
    const boton = (texto: string, destino: number, apagado: boolean) => {
      const b = crear('button', 't1-boton-sec', texto);
      b.type = 'button';
      b.disabled = apagado;
      b.addEventListener('click', () => { pagina = destino; pintarDetalle(r); desliza.scrollTop = 0; });
      return b;
    };
    nav.append(crear('span', undefined, `Documentos ${cifra(pagina * POR_PAGINA + 1)}–${cifra(Math.min(r.documentos.length, (pagina + 1) * POR_PAGINA))} de ${cifra(r.documentos.length)}`),
      boton('Anterior', pagina - 1, pagina === 0), boton('Siguiente', pagina + 1, pagina >= paginas - 1));
    partes.push(nav);
  }
  caja.replaceChildren(...partes);
}

function pintarResumen(r: ResultadoEstibas) {
  const f = filtroActual();
  const fechas = r.documentos.map(g => g.fecha);
  const rango = fechas.length ? ` · del ${fecha(Math.min(...fechas))} al ${fecha(Math.max(...fechas))}` : '';
  const partes = [f.centro && nombreCentro(f.centro), f.destino, f.buscar && `factura «${f.buscar}»`].filter(Boolean);
  resumenTexto.dataset.tipo = '';
  resumenTexto.textContent = `${plural(r.tarjetas.documentos, 'factura', 'facturas')}${rango}${partes.length ? ` · ${partes.join(' · ')}` : ''}`;
}

function recalcular() {
  if (!documentos) return;
  resultado = calcularEstibas(documentos, filtroActual());
  const r = resultado;
  porId('esKpiDocs').textContent = cifra(r.tarjetas.documentos);
  porId('esKpiCarga').textContent = cifra(r.tarjetas.estibasCarga);
  porId('esKpiCajas').textContent = cifra(r.tarjetas.cajasSolas);
  porId('esKpiVacias').textContent = cifra(r.tarjetas.maderaVacia);
  pintarChispas(r.porDia);
  leyenda(porId('esLeyendaDia'), SERIES_DIA.map(s => ({ nombre: s.nombre, valor: r.porDia.reduce((n, d) => n + d[s.clave], 0), color: s.color })));
  pintarPorDia(r.porDia);
  pintarComposicion(r);
  pintarCentrosYPlantas(r);
  pintarFichas(r);
  pintarMatriz(r);
  pintarDetalle(r);
  pintarResumen(r);
}

// ---------- Filtros ----------

const alCambiar = () => { pagina = 0; recalcular(); };
for (const campo of [campoCentro, campoDestino, campoDesde, campoHasta]) campo.addEventListener('change', alCambiar);
let espera = 0;
campoBuscar.addEventListener('input', () => { clearTimeout(espera); espera = window.setTimeout(alCambiar, 200); });
porId('esLimpiar').addEventListener('click', () => {
  campoCentro.value = '';
  campoDestino.value = '';
  campoDesde.value = '';
  campoHasta.value = '';
  campoBuscar.value = '';
  anuncio.textContent = 'Se quitaron los filtros.';
  alCambiar();
});

// ---------- Exportar ----------

porId('esExportar').addEventListener('click', () => {
  if (!resultado?.documentos.length) return;
  const filas: (string | number)[][] = [['Doc.mat.', 'Referencia facturada', 'Descripción de referencia', 'Cantidad SAP', 'Cantidad de estibas', 'Origen', 'Destino', 'Tipo']];
  for (const g of resultado.documentos) for (const l of g.lineas) filas.push([g.documento, l.material, l.descripcion, l.cantidad, l.estibas ?? '', l.centro, l.destino, l.tipo]);
  const csv = `﻿${filas.map(f => f.map(v => `"${String(v).replace(/"/g, '""')}"`).join(';')).join('\n')}`;
  const enlace = crear('a');
  enlace.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  enlace.download = 'detalle_facturacion_estibas.csv';
  enlace.click();
  setTimeout(() => URL.revokeObjectURL(enlace.href), 1000);
});

// ---------- Carga de datos ----------

function pintarCarga() {
  const c = carga;
  porId('esHeroDatos').textContent = c ? `Última carga: ${formatoMomento.format(new Date(c.creado_en))}` : 'Sin datos cargados';
}

/** Copia de los datos en el navegador: se vuelven a descargar solo cuando alguien sube un archivo nuevo. */
const ALMACEN = 'estibas-datos';
async function pedirDatos(): Promise<ColumnasEstibas> {
  const ruta = '/api/estibas/datos/estibas';
  const url = `${ruta}?v=${encodeURIComponent(carga?.creado_en ?? '')}`;
  const almacen = 'caches' in window ? await caches.open(ALMACEN).catch(() => null) : null;
  const guardada = await almacen?.match(url).catch(() => undefined);
  if (guardada) {
    try { return await guardada.json() as ColumnasEstibas; } catch { /* Copia dañada: se descarga de nuevo. */ }
  }
  const respuesta = await fetch(url);
  if (respuesta.status === 401) { location.replace('/'); throw new Error('La sesión terminó.'); }
  if (!respuesta.ok) {
    const cuerpo = await respuesta.json().catch(() => ({}));
    throw new Error(cuerpo.error || 'No se pudo consultar la facturación de estibas.');
  }
  if (almacen) {
    try {
      for (const vieja of await almacen.keys()) if (new URL(vieja.url).pathname === ruta) await almacen.delete(vieja);
      await almacen.put(url, respuesta.clone());
    } catch { /* Sin espacio para la copia: la página funciona igual. */ }
  }
  return respuesta.json() as Promise<ColumnasEstibas>;
}

function mostrarVacio(sinDatos: boolean) {
  porId('esVacio').hidden = !sinDatos;
  tablero.hidden = sinDatos;
  document.querySelector<HTMLElement>('.es-kpis')!.hidden = sinDatos;
  document.querySelector<HTMLElement>('#esFiltros .t1-filtros-fila')!.hidden = sinDatos;
}

function cargar(): Promise<void> {
  cargando ??= (async () => {
    document.body.classList.add('t1-cargando');
    try {
      const respuesta = await fetch('/api/estibas/estado');
      if (respuesta.status === 401) { location.replace('/'); return; }
      const estado = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) throw new Error(estado.error || 'No se pudo consultar el control de estibas.');
      carga = estado.estibas ?? null;
      pintarCarga();
      if (!carga) {
        documentos = null;
        mostrarVacio(true);
        resumenTexto.dataset.tipo = '';
        resumenTexto.textContent = 'Aún no hay datos: sube el Excel Z45 de SAP.';
        return;
      }
      resumenTexto.textContent = `Cargando ${plural(carga.filas, 'línea', 'líneas')}…`;
      documentos = documentosEstibas(await pedirDatos());
      const opciones = opcionesEstibas(documentos);
      llenar(campoCentro, 'Todos los CD', opciones.centros, nombreCentro);
      llenar(campoDestino, 'Todas las plantas', opciones.destinos, v => v);
      for (const campo of [campoDesde, campoHasta]) {
        campo.min = opciones.desde === null ? '' : isoDeDia(opciones.desde);
        campo.max = opciones.hasta === null ? '' : isoDeDia(opciones.hasta);
      }
      // Lo que pidió WALL-E al abrir («abre estibas de Barranquilla a Tibasosa en noviembre»).
      const pedido = tomarPedidoSora();
      if (pedido) {
        const opcion = (campo: HTMLSelectElement, pedidos: string[] | undefined) => elegirPedidos(pedidos, [...campo.options].filter(o => o.value), o => [o.value, o.text])[0]?.value ?? '';
        campoCentro.value = opcion(campoCentro, pedido.valores.cd);
        campoDestino.value = opcion(campoDestino, pedido.valores.planta);
        const rango = rangoPedido(pedido, opciones.desde, opciones.hasta);
        if (rango) { campoDesde.value = isoDeDia(rango.desde); campoHasta.value = isoDeDia(rango.hasta); }
      }
      mostrarVacio(false);
      recalcular();
    } catch (error) {
      resumenTexto.dataset.tipo = 'error';
      resumenTexto.textContent = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
    } finally {
      document.body.classList.remove('t1-cargando');
      cargando = null;
    }
  })();
  return cargando;
}

// Subir un Z45: se lee en segundo plano (cargas-worker), se sube comprimido y se vuelve a cargar.
const entradaArchivo = porId<HTMLInputElement>('esArchivo');
const progreso = porId('esProgreso');
const progresoTexto = porId('esProgresoTexto');
const botonesSubir = ['esSubir', 'esVacioSubir'].map(id => porId<HTMLButtonElement>(id));
let subiendo = false;
function avance(texto: string, tipo: '' | 'ok' | 'error' = '') {
  progreso.hidden = false;
  progreso.dataset.tipo = tipo;
  progresoTexto.textContent = texto;
}
function leerEnSegundoPlano(file: File): Promise<RespuestaWorkerCargas> {
  return new Promise(resolver => {
    const trabajador = new Worker('/js/cargas-worker.js', { type: 'module' });
    trabajador.onmessage = (e: MessageEvent<RespuestaWorkerCargas>) => { trabajador.terminate(); resolver(e.data); };
    trabajador.onerror = () => { trabajador.terminate(); resolver({ error: 'No se pudo leer el archivo. Verifica que sea el Excel Z45 de SAP y vuelve a intentar.' }); };
    trabajador.postMessage({ file, tipo: 'estibas' });
  });
}
async function subir(archivo: File | undefined) {
  if (subiendo || !archivo) return;
  subiendo = true;
  botonesSubir.forEach(b => { b.disabled = true; });
  let listo = '', problema = '';
  try {
    avance(`Leyendo ${archivo.name}…`);
    const lectura = await leerEnSegundoPlano(archivo);
    if (lectura.error || !lectura.gzip) problema = lectura.error ?? 'no se pudo leer.';
    else {
      avance(`Subiendo ${archivo.name} · ${plural(lectura.filas ?? 0, 'línea', 'líneas')}…`);
      const respuesta = await fetch('/api/estibas/cargar/estibas', {
        method: 'POST', body: lectura.gzip,
        headers: { 'Content-Type': 'application/octet-stream', 'x-archivo': encodeURIComponent(archivo.name) },
      });
      if (respuesta.status === 401) { location.replace('/'); return; }
      const cuerpo = await respuesta.json().catch(() => ({}));
      if (!respuesta.ok) problema = cuerpo.error || 'no se pudo guardar.';
      else {
        const omitidas = lectura.omitidas?.length ?? 0;
        listo = `${archivo.name}: ${plural(lectura.filas ?? 0, 'línea', 'líneas')}${lectura.desde != null && lectura.hasta != null ? `, del ${fecha(lectura.desde)} al ${fecha(lectura.hasta)}` : ''}`
          + (omitidas ? ` · ${plural(omitidas, 'fila omitida', 'filas omitidas')} (fila ${lectura.omitidas![0].fila}: ${lectura.omitidas![0].motivo.toLowerCase()})` : '');
        avance('Listo. Actualizando la página con los datos nuevos…');
        await cargar();
      }
    }
  } catch (error) {
    problema = error instanceof TypeError ? SIN_CONEXION : (error as Error).message;
  } finally {
    subiendo = false;
    botonesSubir.forEach(b => { b.disabled = false; });
    entradaArchivo.value = '';
  }
  if (problema) avance(`No se cargó ${archivo.name}: ${problema}`, 'error');
  else if (listo) avance(`Guardado en sus fechas; lo de otras fechas se conserva. ${listo}.`, 'ok');
}
for (const b of botonesSubir) b.addEventListener('click', () => entradaArchivo.click());
entradaArchivo.addEventListener('change', () => void subir(entradaArchivo.files?.[0]));

/** Si alguien sube un archivo mientras la página está abierta, se cargan los datos nuevos sin recargar. */
async function revisarCargasNuevas() {
  if (cargando || subiendo || document.hidden) return;
  try {
    const respuesta = await fetch('/api/estibas/estado');
    if (!respuesta.ok) return;
    const estado = await respuesta.json() as { estibas?: Carga | null };
    if ((estado.estibas?.creado_en ?? null) !== (carga?.creado_en ?? null) && !cargando) await cargar();
  } catch { /* Sin conexión: se intenta en la próxima revisión. */ }
}
setInterval(() => void revisarCargasNuevas(), 120_000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) void revisarCargasNuevas(); });

void cargar();

// El gráfico por día se ajusta al ancho de su tarjeta.
let anchoDia = 0;
new ResizeObserver(([e]) => {
  const ancho = Math.round(e.contentRect.width);
  if (ancho && ancho !== anchoDia && resultado) { anchoDia = ancho; pintarPorDia(resultado.porDia); }
}).observe(porId('esPorDia'));
// Las columnas por CD y por planta también.
let anchoColumnas = 0;
new ResizeObserver(([e]) => {
  const ancho = Math.round(e.contentRect.width);
  if (ancho && ancho !== anchoColumnas && resultado) { anchoColumnas = ancho; pintarCentrosYPlantas(resultado); }
}).observe(porId('esCentros'));

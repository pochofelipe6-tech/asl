// Tablas con el aspecto de una hoja de Excel (Carga de datos → ZEXI, Tránsitos y TD Unidades): letras de columna,
// encabezado con los colores de la hoja, anchos de columna del Excel y celdas sin cuadrícula, con Calibri 10.
// Sin barras de desplazamiento: se muestran las filas que caben en la pantalla y se avanza con flechas (botones o
// teclado: ↑ ↓ por filas, ← → por columnas, Inicio/Fin). Si la tabla es más ancha que el espacio, las columnas se
// recorren con ← →, dejando fijas las primeras (p. ej. Fecha, Material y Descripción en ZEXI). Con la opción «barra»,
// las columnas se corren con una barra de desplazamiento debajo de la tabla, en lugar de las flechas (hoja Nativa).
import { crear } from './inventario-comun';

export interface EstiloCelda { fondo?: string; texto?: string; negrita?: boolean }
export interface ColumnaHoja<T> {
  titulo: string;
  /** Ancho en caracteres de Excel (como en la hoja). */
  ancho: number;
  cabeza: EstiloCelda;
  valor: (fila: T) => string;
  /** Alineación como en el Excel: los números a la derecha, los textos a la izquierda. */
  alinear?: 'izquierda' | 'centro' | 'derecha';
  celda?: EstiloCelda | ((fila: T) => EstiloCelda | undefined);
  /** Ícono de semáforo a la izquierda de la cifra (color), como los conjuntos de íconos del Excel. */
  icono?: (fila: T) => string | undefined;
}
export interface OpcionesHoja<T> {
  titulo: string;
  columnas: readonly ColumnaHoja<T>[];
  filas: readonly T[];
  /** Fila de título encima del encabezado (como «ZLTIC» en la fila 1 de la hoja Tránsitos). */
  tituloBloque?: { texto: string; fondo: string };
  /** Fila final (Total general). */
  pie?: { valores: readonly string[]; estilo?: EstiloCelda };
  vacia?: string;
  /** Clase extra para la tabla (estilos propios de una hoja). */
  clase?: string;
  letras?: boolean;
  /** Columnas que quedan fijas a la izquierda al recorrer las columnas con las flechas. */
  fijas?: number;
  /** Filas por página; sin esto, las que caben en la pantalla. */
  porPagina?: number;
  /**
   * Espacio disponible (px). Con esto, si la tabla no cabe pero le falta poco (hasta un 30 %), se achica entera para
   * verla completa sin correr columnas, como el zoom del Excel; si le falta más, se recorre con las flechas.
   */
  encoger?: () => number;
  /** Si cabe, la tabla llena todo el ancho de su lugar (las columnas se reparten lo que sobra). */
  estirar?: boolean;
  /**
   * Las columnas se recorren con una barra de desplazamiento debajo de la tabla, sin flechas de columnas y sin achicar
   * la tabla (las fijas siguen fijas). Las flechas ← → del teclado también la corren.
   */
  barra?: boolean;
}

/** Letra de la columna de Excel (0 → A, 26 → AA). */
export function letraColumna(i: number): string {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
/** Ancho de Excel (caracteres) a píxeles, con la fuente de la hoja. */
const px = (ancho: number) => Math.round(ancho * 7 + 5);
const ALTO_FILA = 20;
/** Filas que caben en la pantalla con el encabezado de la página, los títulos de la tabla y sus flechas. */
export function filasQueCaben(): number {
  return Math.max(8, Math.min(40, Math.floor((window.innerHeight - 290) / ALTO_FILA)));
}

// Una sola escucha del tamaño de la ventana para todas las tablas; las que ya no están en la página se descartan.
const tablasVivas = new Set<{ caja: HTMLElement; ajustar: () => void }>();
let esperaTamano = 0;
function podar() { for (const t of tablasVivas) if (!t.caja.isConnected) tablasVivas.delete(t); }
addEventListener('resize', () => {
  clearTimeout(esperaTamano);
  esperaTamano = window.setTimeout(() => { podar(); for (const t of tablasVivas) t.ajustar(); }, 150);
});

const SVG = 'http://www.w3.org/2000/svg';
const TRAZOS = {
  primera: 'M7 16l5-5 5 5M7 7h10', arriba: 'M7 14.5l5-5 5 5', abajo: 'M7 9.5l5 5 5-5', ultima: 'M7 8l5 5 5-5M7 17h10',
  izquierda: 'M14.5 7l-5 5 5 5', derecha: 'M9.5 7l5 5-5 5',
} as const;
function flecha(trazo: keyof typeof TRAZOS, etiqueta: string, alTocar: () => void): HTMLButtonElement {
  const b = crear('button', 'xl-flecha');
  b.type = 'button';
  b.setAttribute('aria-label', etiqueta);
  b.title = etiqueta;
  const svg = document.createElementNS(SVG, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('aria-hidden', 'true');
  const p = document.createElementNS(SVG, 'path');
  p.setAttribute('d', TRAZOS[trazo]);
  svg.append(p);
  b.append(svg);
  b.addEventListener('click', alTocar);
  return b;
}
function aplicar(el: HTMLElement, e: EstiloCelda | undefined) {
  if (!e) return;
  if (e.fondo) { el.style.background = e.fondo; el.classList.add('xl-con-fondo'); }
  if (e.texto) el.style.color = e.texto;
  if (e.negrita) el.style.fontWeight = '700';
}
const miles = (n: number) => n.toLocaleString('es-CO');
const sinMovimiento = () => matchMedia('(prefers-reduced-motion: reduce)').matches;

export function hojaExcel<T>(o: OpcionesHoja<T>): HTMLElement {
  const caja = crear('div', 'xl-caja');
  if (!o.filas.length) { caja.append(crear('p', 'xl-vacia', o.vacia ?? 'Sin filas con estos filtros.')); return caja; }
  const anchos = o.columnas.map(c => px(c.ancho));
  const inicio: number[] = [];
  let anchoTotal = 0;
  for (const w of anchos) { inicio.push(anchoTotal); anchoTotal += w; }
  const fijasPedidas = Math.max(0, Math.min(o.fijas ?? 0, o.columnas.length - 1));
  // Las columnas fijas quedan pegadas a la izquierda (position: sticky) mientras las demás se corren. Si en el ancho
  // disponible no dejan al menos MIN_MOVIL px para las demás, se sueltan (ver ajustarColumnas).
  let fijas = fijasPedidas;
  const anchoFijas = () => inicio[fijas] ?? 0;
  const clase = (i: number, base: string) => (i < fijasPedidas ? `${base} xl-fija${i === fijasPedidas - 1 ? ' xl-fija-ultima' : ''}` : base);
  const fijar = (el: HTMLElement, i: number) => { if (i < fijasPedidas) el.style.left = `${inicio[i]}px`; };
  const nombreColumna = (i: number) => (o.letras === false ? String(i + 1) : letraColumna(i));

  const t = crear('table', ['xl-tabla', o.clase].filter(Boolean).join(' '));
  t.createCaption().textContent = o.titulo;
  t.caption!.className = 'cc-oculto';
  const grupo = crear('colgroup');
  for (const w of anchos) { const col = crear('col'); col.style.width = `${w}px`; grupo.append(col); }
  t.append(grupo);
  t.style.width = `${anchoTotal}px`;
  const cab = t.createTHead();
  if (o.letras !== false) {
    const tr = cab.insertRow();
    tr.className = 'xl-letras';
    o.columnas.forEach((_, i) => { const td = crear('td', clase(i, ''), letraColumna(i)); td.setAttribute('aria-hidden', 'true'); fijar(td, i); tr.append(td); });
  }
  if (o.tituloBloque) {
    const tr = cab.insertRow();
    tr.className = 'xl-titulo';
    const th = crear('th', clase(0, ''), o.tituloBloque.texto);
    th.scope = 'colgroup';
    fijar(th, 0);
    aplicar(th, { fondo: o.tituloBloque.fondo, texto: '#0d0d0d', negrita: true });
    tr.append(th);
    for (let i = 1; i < o.columnas.length; i++) { const td = crear('td', clase(i, 'xl-vacio')); fijar(td, i); tr.append(td); }
  }
  const encabezado = cab.insertRow();
  encabezado.className = 'xl-encabezado';
  o.columnas.forEach((c, i) => {
    const th = crear('th', clase(i, `xl-${c.alinear ?? 'centro'}-cab`), c.titulo);
    th.scope = 'col';
    th.title = c.titulo;
    fijar(th, i);
    aplicar(th, c.cabeza);
    encabezado.append(th);
  });
  let cuerpo = t.createTBody();
  if (o.pie) {
    const tr = t.createTFoot().insertRow();
    o.columnas.forEach((c, i) => {
      const td = crear('td', clase(i, `xl-${c.alinear ?? 'izquierda'}`), o.pie!.valores[i] ?? '');
      fijar(td, i);
      aplicar(td, o.pie!.estilo);
      tr.append(td);
    });
  }

  // La ventana muestra la tabla sin barras: las filas y las columnas se recorren con las flechas.
  const ventana = crear('div', o.barra ? 'xl-ventana xl-ventana-barra' : 'xl-ventana');
  ventana.tabIndex = 0;
  ventana.setAttribute('role', 'region');
  ventana.setAttribute('aria-label', o.barra
    ? `${o.titulo}. Se recorre a los lados con la barra de abajo o con las flechas del teclado; arriba y abajo, por filas.`
    : `${o.titulo}. Se recorre con las flechas: arriba y abajo por filas, a los lados por columnas.`);
  ventana.append(t);

  let pagina = 0;
  let porPagina = o.porPagina ?? filasQueCaben();
  /** Primera fila que se está viendo: al cambiar el tamaño de la ventana se sigue viendo. */
  let ancla = 0;
  const totalPaginas = () => Math.max(1, Math.ceil(o.filas.length / porPagina));
  const textoFilas = crear('span', 'xl-estado');
  const bPrimera = flecha('primera', 'Primeras filas', () => irFilas(0));
  const bArriba = flecha('arriba', 'Filas anteriores', () => irFilas(pagina - 1));
  const bAbajo = flecha('abajo', 'Filas siguientes', () => irFilas(pagina + 1));
  const bUltima = flecha('ultima', 'Últimas filas', () => irFilas(totalPaginas() - 1));
  const navFilas = crear('div', 'xl-nav');
  navFilas.append(bPrimera, bArriba, textoFilas, bAbajo, bUltima);
  const textoColumnas = crear('span', 'xl-estado');
  const bIzquierda = flecha('izquierda', 'Columnas a la izquierda', () => moverColumnas(-1));
  const bDerecha = flecha('derecha', 'Columnas a la derecha', () => moverColumnas(1));
  const navColumnas = crear('div', 'xl-nav');
  navColumnas.append(bIzquierda, textoColumnas, bDerecha);
  navColumnas.hidden = true;
  const barra = crear('div', 'xl-barra');
  const aviso = crear('span', 'cc-oculto');
  aviso.setAttribute('aria-live', 'polite');
  barra.append(navFilas, navColumnas, aviso);
  caja.append(barra, ventana);

  function pintarFilas() {
    pagina = Math.min(Math.max(0, pagina), totalPaginas() - 1);
    const desde = pagina * porPagina, hasta = Math.min(o.filas.length, desde + porPagina);
    const nuevo = crear('tbody');
    for (const f of o.filas.slice(desde, hasta)) {
      const tr = nuevo.insertRow();
      o.columnas.forEach((c, i) => {
        const td = crear('td', clase(i, `xl-${c.alinear ?? 'izquierda'}`));
        const color = c.icono?.(f);
        if (color) {
          const caja = crear('span', 'xl-con-luz');
          const luz = crear('i', 'xl-luz');
          luz.style.setProperty('--c', color);
          caja.append(luz, crear('span', undefined, c.valor(f)));
          td.append(caja);
        } else td.textContent = c.valor(f);
        fijar(td, i);
        aplicar(td, typeof c.celda === 'function' ? c.celda(f) : c.celda);
        tr.append(td);
      });
    }
    cuerpo.replaceWith(nuevo);
    cuerpo = nuevo;
    const n = o.filas.length, varias = n > porPagina;
    textoFilas.textContent = varias ? `Filas ${miles(desde + 1)}–${miles(hasta)} de ${miles(n)}` : `${miles(n)} ${n === 1 ? 'fila' : 'filas'}`;
    for (const b of [bPrimera, bArriba, bAbajo, bUltima]) b.hidden = !varias;
    bPrimera.disabled = bArriba.disabled = pagina === 0;
    bAbajo.disabled = bUltima.disabled = pagina >= totalPaginas() - 1;
  }
  /** Si la flecha que tenía el foco se deshabilitó o se ocultó, el foco pasa a la tabla (no se pierde). */
  function cuidarFoco() {
    const activo = document.activeElement;
    if (activo instanceof HTMLButtonElement && barra.contains(activo) && (activo.disabled || activo.hidden || activo.closest('[hidden]'))) ventana.focus();
  }
  function irFilas(p: number) {
    const antes = pagina;
    pagina = p;
    pintarFilas();
    ancla = pagina * porPagina;
    if (pagina !== antes) aviso.textContent = textoFilas.textContent ?? '';
    cuidarFoco();
  }

  // Columnas: inicio y ancho de las que se corren (sin las fijas), medidos desde el borde de las fijas.
  const MIN_MOVIL = 140;
  const calcularMoviles = () => inicio.slice(fijas).map((x, k) => ({ desde: x - anchoFijas(), ancho: anchos[fijas + k] }));
  let moviles = calcularMoviles();
  let izquierda = 0;
  const visible = () => Math.max(1, ventana.clientWidth - anchoFijas());
  const maximo = () => Math.max(0, (o.barra || t.classList.contains('xl-zexi') || t.classList.contains('xl-portafolio-cd') ? ventana.scrollWidth : t.scrollWidth) - ventana.clientWidth);
  function rotularColumnas() {
    const fin = izquierda + visible();
    let primera = moviles.findIndex(c => c.desde + c.ancho > izquierda + 0.5);
    if (primera < 0) primera = moviles.length - 1;
    let ultima = primera;
    moviles.forEach((c, k) => { if (k > primera && c.desde + c.ancho <= fin + 0.5) ultima = k; });
    const fijasTexto = fijas ? ` (fijas ${nombreColumna(0)}${fijas > 1 ? `–${nombreColumna(fijas - 1)}` : ''})` : '';
    if (moviles[primera] && moviles[primera].ancho > visible()) { textoColumnas.textContent = `Columna ${nombreColumna(fijas + primera)} de ${o.columnas.length}${fijasTexto}`; bIzquierda.disabled = izquierda <= 0.5; bDerecha.disabled = izquierda >= maximo() - 0.5; return; }
    textoColumnas.textContent = `Columnas ${nombreColumna(fijas + primera)}–${nombreColumna(fijas + ultima)} de ${o.columnas.length}${fijasTexto}`;
    bIzquierda.disabled = izquierda <= 0.5;
    bDerecha.disabled = izquierda >= maximo() - 0.5;
  }
  function ponerIzquierda(x: number, suave: boolean) {
    izquierda = Math.min(Math.max(0, x), maximo());
    ventana.scrollTo({ left: izquierda, behavior: suave && !sinMovimiento() ? 'smooth' : 'auto' });
    rotularColumnas();
  }
  /**
   * A la derecha: la primera columna que no se ve completa pasa a ser la primera. A la izquierda, al revés: la columna
   * que quedaba cortada a la izquierda pasa a ser la última que se ve. Una columna más ancha que el espacio se recorre
   * por tramos.
   */
  function moverColumnas(dir: 1 | -1) {
    if (!ventana.classList.contains('xl-ventana-corre')) return;
    const ancho = visible();
    let x = izquierda;
    if (dir > 0) {
      const k = moviles.findIndex(c => c.desde + c.ancho > izquierda + ancho + 0.5);
      x = k < 0 || k === moviles.length - 1 ? maximo() : moviles[k].desde;
      // La columna cortada empieza donde ya se está (es más ancha que el espacio): se avanza un tramo dentro de ella.
      if (x <= izquierda + 0.5) x = Math.min(izquierda + ancho, k >= 0 ? moviles[k].desde + moviles[k].ancho : maximo());
    } else {
      // Columna cortada por la izquierda (o la anterior): se busca que termine en el borde derecho.
      const k = moviles.findIndex(c => c.desde + c.ancho > izquierda - 0.5) - (moviles.some(c => Math.abs(c.desde - izquierda) < 0.5) ? 1 : 0);
      const c = moviles[Math.max(0, k)];
      x = c ? Math.max(0, c.desde + c.ancho - ancho) : 0;
      // Que la nueva primera columna quede entera (si cabe).
      const primera = moviles.find(m => m.desde + m.ancho > x + 0.5);
      if (primera && primera.desde < x && primera.ancho <= ancho) x = primera.desde + primera.ancho <= x + ancho ? primera.desde : x;
      if (x >= izquierda - 0.5) x = Math.max(0, izquierda - ancho);
    }
    ponerIzquierda(x, true);
    aviso.textContent = textoColumnas.textContent ?? '';
    cuidarFoco();
  }
  function ajustarColumnas() {
    if (!ventana.clientWidth) return;
    // Las fijas se sueltan si no dejan espacio para ver las demás.
    const quedan = ventana.clientWidth - (inicio[fijasPedidas] ?? 0) >= MIN_MOVIL ? fijasPedidas : 0;
    if (quedan !== fijas) {
      fijas = quedan;
      moviles = calcularMoviles();
      t.classList.toggle('xl-sin-fijas', fijas === 0 && fijasPedidas > 0);
    }
    let escala = 1;
    // En una tarjeta (estirar) el espacio es el de la ventana de la tabla, que ocupa toda la tarjeta, y la tabla se achica
    // lo que haga falta para verse completa (sin flechas de columnas); fuera de tarjetas, solo si le falta poco.
    // Con barra no se achica: se ve a tamaño completo y se corre con la barra.
    const disponible = o.barra ? 0 : o.estirar ? ventana.clientWidth : o.encoger?.() ?? 0;
    const minimo = o.estirar ? 0.45 : 0.7;
    if (disponible > 0 && anchoTotal > disponible + 1 && disponible / anchoTotal >= minimo) escala = Math.floor((disponible / anchoTotal) * 1000) / 1000;
    t.style.zoom = escala < 1 ? String(escala) : '';
    t.style.width = o.estirar && escala === 1 && anchoTotal <= ventana.clientWidth + 1 ? '100%' : `${anchoTotal}px`;
    const sobra = anchoTotal * escala > ventana.clientWidth + 1;
    navColumnas.hidden = !sobra || !!o.barra;
    ventana.classList.toggle('xl-ventana-corre', sobra);
    ponerIzquierda(sobra ? izquierda : 0, false);
    cuidarFoco();
  }
  // Si el navegador corre la tabla (buscar con Ctrl+F, lector de pantalla), las flechas siguen desde ahí.
  ventana.addEventListener('scroll', () => { if (Math.abs(ventana.scrollLeft - izquierda) > 1) { izquierda = ventana.scrollLeft; rotularColumnas(); } });

  // Teclado: con la tabla enfocada, las flechas la recorren (no mueven la página).
  ventana.addEventListener('keydown', e => {
    const acciones: Record<string, () => void> = {
      ArrowDown: () => irFilas(pagina + 1), PageDown: () => irFilas(pagina + 1),
      ArrowUp: () => irFilas(pagina - 1), PageUp: () => irFilas(pagina - 1),
      Home: () => irFilas(0), End: () => irFilas(totalPaginas() - 1),
      ArrowRight: () => moverColumnas(1), ArrowLeft: () => moverColumnas(-1),
    };
    const accion = acciones[e.key];
    if (accion && !e.altKey && !e.ctrlKey && !e.metaKey) { e.preventDefault(); accion(); }
  });

  pintarFilas();
  podar();
  tablasVivas.add({
    caja,
    ajustar: () => {
      if (!o.porPagina) {
        // Se sigue viendo la primera fila que se estaba viendo.
        porPagina = filasQueCaben();
        pagina = Math.floor(ancla / porPagina);
        pintarFilas();
      }
      ajustarColumnas();
    },
  });
  requestAnimationFrame(() => { if (caja.isConnected) ajustarColumnas(); });
  return caja;
}

// Entrada de las tablas del Inventario: cada tabla sube y aparece, los títulos de las columnas caen con rebote, las filas
// entran en cascada desde la izquierda, los semáforos saltan, la fila del total llega al final y un brillo amarillo
// cruza la tabla. Las cifras se «descifran»: sus dígitos giran al azar y se van fijando de izquierda a derecha.
//
// Para que no se ponga lenta:
// - Solo se mueve con transform y opacity, que los hace la tarjeta de video sin volver a calcular la página.
// - Las cifras cambian en una sola vuelta de requestAnimationFrame, a unos 30 cuadros por segundo, y siempre con el
//   mismo número de caracteres. La letra de las tablas tiene todas las cifras del mismo ancho, así que las columnas no
//   se mueven.
// - Solo entran en cascada las primeras filas (las tablas largas van por páginas), y hay un tope de cifras.
// - Se anima al cargar, al cambiar filtros o de pestaña. No al escribir en una celda ni al buscar.
// - Con «reducir movimiento» del sistema no se anima nada.

const quieto = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
const SUAVE = 'cubic-bezier(.16,1,.3,1)';
const REBOTE = 'cubic-bezier(.34,1.56,.64,1)';
/** Filas por tabla que entran una tras otra (las demás entran con la última). */
const MAX_FILAS = 32;
/** Textos con cifras que se descifran, entre todas las tablas. */
const MAX_CIFRAS = 1800;
/** Milisegundos entre una fila y la siguiente, y entre una tabla y la siguiente. */
const PASO_FILA = 18;
const PASO_TABLA = 110;

interface Cifra { nodo: Text; final: string; digitos: number; desde: number; dura: number }

let animaciones: Animation[] = [];
let ronda = 0;

function animar(el: Element, cuadros: Keyframe[], dura: number, espera: number, curva: string) {
  animaciones.push(el.animate(cuadros, { duration: dura, delay: espera, easing: curva, fill: 'backwards' }));
}

/** El texto con los dígitos que aún no se fijan cambiados al azar (los demás caracteres quedan igual). */
function revolver(texto: string, fijos: number): string {
  let s = '';
  let k = 0;
  for (let i = 0; i < texto.length; i++) {
    const c = texto.charCodeAt(i);
    s += c >= 48 && c <= 57 && k++ >= fijos ? String.fromCharCode(48 + ((Math.random() * 10) | 0)) : texto[i];
  }
  return s;
}

/** Junta los textos con cifras de la fila; cada columna se fija un poco después que la anterior. */
function juntarCifras(fila: HTMLTableRowElement, desde: number, lista: Cifra[]) {
  let columna = 0;
  for (const celda of fila.cells) {
    const recorrer = document.createTreeWalker(celda, NodeFilter.SHOW_TEXT);
    for (let n = recorrer.nextNode() as Text | null; n; n = recorrer.nextNode() as Text | null) {
      if (lista.length >= MAX_CIFRAS) return;
      const digitos = n.data.replace(/\D/g, '').length;
      if (!digitos) continue;
      lista.push({ nodo: n, final: n.data, digitos, desde: desde + Math.min(columna, 14) * 22, dura: 430 });
      n.data = revolver(n.data, 0);
    }
    columna++;
  }
}

/** Un brillo amarillo que cruza el bloque una vez. */
function brillo(bloque: HTMLElement, espera: number) {
  bloque.querySelector(':scope > .in-brillo')?.remove();
  const luz = document.createElement('span');
  luz.className = 'in-brillo';
  luz.setAttribute('aria-hidden', 'true');
  bloque.classList.add('in-brillando');
  bloque.append(luz);
  const a = luz.animate([{ transform: 'translateX(-110%) skewX(-18deg)' }, { transform: 'translateX(620%) skewX(-18deg)' }], { duration: 950, delay: espera, easing: 'cubic-bezier(.45,0,.25,1)', fill: 'both' });
  animaciones.push(a);
  const quitar = () => { luz.remove(); if (!bloque.querySelector(':scope > .in-brillo')) bloque.classList.remove('in-brillando'); };
  a.finished.then(quitar, quitar);
}

/** Anima la entrada de cada bloque (una tabla con lo que la rodea), en orden. */
export function entradaTablas(bloques: readonly HTMLElement[]) {
  for (const a of animaciones) a.cancel();
  animaciones = [];
  const miRonda = ++ronda;
  if (quieto() || !bloques.length) return;
  const cifras: Cifra[] = [];

  bloques.forEach((bloque, b) => {
    const base = Math.min(b, 6) * PASO_TABLA;
    animar(bloque, [{ opacity: 0, transform: 'translateY(28px) scale(.985)' }, { opacity: 1, transform: 'none' }], 620, base, SUAVE);
    brillo(bloque, base + 420);
    const tabla = bloque.querySelector('table');
    if (!tabla) return;

    // Títulos: el de la tabla entra desde la izquierda y los de las columnas caen con rebote, uno tras otro.
    let j = 0;
    for (const fila of tabla.tHead?.rows ?? []) {
      for (const c of fila.cells) {
        if (!c.textContent?.trim()) continue;
        if (c.colSpan > 3) animar(c, [{ opacity: 0, transform: 'translateX(-40px)' }, { opacity: 1, transform: 'none' }], 520, base + 90, SUAVE);
        else animar(c, [{ opacity: 0, transform: 'translateY(-14px)' }, { opacity: 1, transform: 'none' }], 420, base + 110 + Math.min(j++, 24) * 20, REBOTE);
      }
    }

    // Filas en cascada, con sus semáforos saltando y sus cifras descifrándose.
    const inicio = base + 240;
    const filas = [...tabla.tBodies].flatMap(c => [...c.rows]);
    filas.forEach((tr, i) => {
      const espera = inicio + Math.min(i, MAX_FILAS) * PASO_FILA;
      animar(tr, [{ opacity: 0, transform: 'translateX(-22px)' }, { opacity: 1, transform: 'none' }], 440, espera, SUAVE);
      for (const luz of tr.querySelectorAll('.oc-luz, .xl-luz')) animar(luz, [{ transform: 'scale(0)' }, { transform: 'scale(1.4)', offset: 0.6 }, { transform: 'scale(1)' }], 380, espera + 200, 'ease-out');
      juntarCifras(tr, espera, cifras);
    });

    // El total llega al final, con un pequeño rebote.
    const fin = inicio + Math.min(filas.length, MAX_FILAS) * PASO_FILA + 80;
    for (const tr of tabla.tFoot?.rows ?? []) {
      animar(tr, [{ opacity: 0, transform: 'translateY(14px) scale(.97)' }, { opacity: 1, transform: 'none' }], 520, fin, REBOTE);
      for (const luz of tr.querySelectorAll('.oc-luz, .xl-luz')) animar(luz, [{ transform: 'scale(0)' }, { transform: 'scale(1.4)', offset: 0.6 }, { transform: 'scale(1)' }], 380, fin + 200, 'ease-out');
      juntarCifras(tr, fin, cifras);
    }
  });

  if (!cifras.length) return;
  for (const bloque of bloques) bloque.setAttribute('aria-busy', 'true');
  const vivas = new Set(cifras);
  const t0 = performance.now();
  let ultimo = 0;
  const terminar = () => {
    for (const c of vivas) c.nodo.data = c.final;
    vivas.clear();
    for (const bloque of bloques) bloque.removeAttribute('aria-busy');
  };
  const paso = (ahora: number) => {
    // Otra entrada empezó (o se repintó la tabla): las cifras quedan como son.
    if (miRonda !== ronda) { terminar(); return; }
    if (ahora - ultimo >= 33) {
      ultimo = ahora;
      const t = ahora - t0;
      for (const c of vivas) {
        const p = (t - c.desde) / c.dura;
        if (p < 0) continue;
        if (p >= 1) { c.nodo.data = c.final; vivas.delete(c); continue; }
        c.nodo.data = revolver(c.final, Math.floor((1 - (1 - p) ** 2) * c.digitos));
      }
    }
    if (vivas.size) requestAnimationFrame(paso);
    else terminar();
  };
  requestAnimationFrame(paso);
}

/** Si se repinta sin animar mientras las cifras giran, se dejan quietas. */
export function detenerEntrada() {
  ronda++;
}

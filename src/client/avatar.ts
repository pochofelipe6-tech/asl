// La imagen de cada persona: su foto de perfil o, si no ha puesto una, un dibujo con casco y chaleco (el mismo siempre
// para la misma cuenta; solo cambian los colores).
import { urlFoto } from '../shared/usuarios';

/** Fondo, ropa y casco de cada variante del dibujo. */
const VARIANTES = [
  ['#f9a8b4', '#4b3a8c', '#ffd100'], ['#ffe3b3', '#2456c7', '#ffffff'], ['#e6d46a', '#1f6f5c', '#f97316'],
  ['#bfe3f7', '#31406b', '#ffd100'], ['#cdeccb', '#7a2f3a', '#ffffff'], ['#dccff5', '#2b4a5e', '#f97316'],
] as const;

export function dibujo(id: string): SVGSVGElement {
  let n = 0;
  for (const c of id) n = (n * 31 + c.charCodeAt(0)) >>> 0;
  const [fondo, ropa, casco] = VARIANTES[n % VARIANTES.length];
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 48 48');
  svg.setAttribute('aria-hidden', 'true');
  svg.innerHTML = `<rect width="48" height="48" fill="${fondo}"/><path d="M6 48c.6-9.5 7.6-14.5 18-14.5S41.4 38.5 42 48z" fill="${ropa}"/>`
    // Chaleco con su franja reflectiva, cuello y cara.
    + '<path d="M14.5 35.6 19 34l5 7.5 5-7.5 4.5 1.6V48h-19z" fill="#f59e0b"/><path d="M14.5 42.3h19v2.6h-19z" fill="#fff6c9"/>'
    + '<path d="M19.8 28h8.4v6.5c0 1-1.8 4.3-4.2 6.5-2.4-2.2-4.2-5.5-4.2-6.5z" fill="#e39f78"/><path d="M15.7 20h16.6v2.5c0 5.5-3.6 9.8-8.3 9.8s-8.3-4.3-8.3-9.8z" fill="#f6bd98"/>'
    // Casco.
    + `<path d="M14 19.5C14 12.5 18.3 8 24 8s10 4.5 10 11.5z" fill="${casco}"/><path d="M22 7h4l.6 9h-5.2z" fill="#00000024"/><rect x="11.5" y="18.5" width="25" height="3.2" rx="1.6" fill="${casco}"/><path d="M13 21.7h22c-.6.6-1 .8-1.9.8H14.9c-.9 0-1.3-.2-1.9-.8z" fill="#0000002e"/>`;
  return svg;
}

/** Pone en "marco" (un círculo) la foto de la persona o su dibujo. Si la foto no carga, queda el dibujo. */
export function ponerAvatar(marco: HTMLElement, id: string, foto: string | null | undefined, alt = '') {
  if (!foto) { marco.replaceChildren(dibujo(id)); return; }
  const img = new Image();
  img.alt = alt;
  img.decoding = 'async';
  img.addEventListener('error', () => marco.replaceChildren(dibujo(id)));
  img.src = urlFoto(id, foto);
  marco.replaceChildren(img);
}

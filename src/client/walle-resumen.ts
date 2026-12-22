// El resumen de la operación a pantalla completa: lo abre WALL-E (src/client/sora.ts) cuando le piden el resumen general.
// Si WALL-E está en el chat flotante, la ventana se pone en la página de afuera (mismo origen) para cubrir toda la
// pantalla. Arriba va la explicación (la de WALL-E por su cuenta, y la de Claude cuando hay clave de la API) y abajo una
// tarjeta por módulo con todas sus líneas y el botón para abrirlo. Todo se pinta con textContent.
import { NOMBRE_ESTADO, estadoModulo, type DetalleResumen, type EstadoModulo } from '../shared/sora-explicacion';

export interface DatosResumen { fecha: string; detalle: DetalleResumen; explicacion: string[] }
export interface VentanaResumen {
  /** Cambia la explicación (p. ej. por la de Claude cuando llega). */
  ponerExplicacion(parrafos: string[]): void;
  /** Muestra u oculta el aviso de que la explicación se está pensando con más detalle. */
  pensando(si: boolean): void;
  abierta(): boolean;
  cerrar(): void;
}

const ESTILO = `.wr-ventana{--wr-fondo:#0b0c0f;--wr-tarjeta:#15161a;--wr-borde:#2a2c33;--wr-texto:#f5f6f8;--wr-suave:#aeb3bf;--wr-rojo:#ff6b6f;--wr-verde:#4fd189;--wr-gris:#9aa0ab;
  position:fixed;inset:0;width:100vw;height:100dvh;max-width:none;max-height:none;margin:0;padding:0;border:0;background:var(--wr-fondo);color:var(--wr-texto);font-family:inherit;overflow:hidden;box-sizing:border-box}
html[data-tema="claro"] .wr-ventana{--wr-fondo:#f6f5f0;--wr-tarjeta:#fff;--wr-borde:#e3e1d8;--wr-texto:#17181c;--wr-suave:#5b606b;--wr-rojo:#d13b40;--wr-verde:#1f8f4e;--wr-gris:#6b707a}
.wr-ventana::backdrop{background:#000000d9}
.wr-ventana *{box-sizing:border-box}
.wr-marco{height:100%;overflow-y:auto;padding:clamp(16px,3vw,40px) clamp(14px,4vw,56px) 40px}
.wr-cabeza{display:flex;align-items:center;gap:clamp(12px,2vw,22px);padding-bottom:18px;border-bottom:3px solid #ffd100}
.wr-cara{flex:none;width:clamp(54px,7vw,84px);height:clamp(54px,7vw,84px);border-radius:50%;object-fit:cover;background:#1d1e22;box-shadow:0 0 0 3px #ffd100}
.wr-titulos{flex:1;min-width:0}
.wr-antes{margin:0;color:#ffd100;font-size:13px;font-weight:800;letter-spacing:.08em;text-transform:uppercase}
.wr-titulos h2{margin:2px 0 0;font-size:clamp(24px,3.4vw,42px);font-weight:900;line-height:1.05;color:inherit}
.wr-fecha{margin:6px 0 0;color:var(--wr-suave);font-size:14px;font-weight:600}
.wr-botones{display:flex;flex:none;align-items:center;gap:10px}
.wr-boton,.wr-cerrar{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:44px;padding:0 18px;border:1px solid var(--wr-borde);border-radius:999px;background:var(--wr-tarjeta);color:var(--wr-texto);font:inherit;font-size:14px;font-weight:800;cursor:pointer}
.wr-boton:hover,.wr-cerrar:hover{border-color:#ffd100}
.wr-cerrar{width:44px;padding:0;font-size:22px;line-height:1}
.wr-ventana :is(button,a):focus-visible{outline:3px solid #ffd100;outline-offset:2px}
.wr-ico{width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.wr-estado{display:flex;flex-wrap:wrap;gap:10px;margin:20px 0}
.wr-chip{display:inline-flex;align-items:center;gap:8px;padding:8px 16px;border-radius:999px;background:var(--wr-tarjeta);border:1px solid var(--wr-borde);font-size:14px;font-weight:800}
.wr-chip::before{content:'';width:10px;height:10px;border-radius:50%;background:currentColor}
.wr-c-revisar{color:var(--wr-rojo)}.wr-c-bien{color:var(--wr-verde)}.wr-c-normal,.wr-c-vacio{color:var(--wr-gris)}
.wr-explica{padding:clamp(16px,2.4vw,28px);border:1px solid var(--wr-borde);border-left:5px solid #ffd100;border-radius:18px;background:var(--wr-tarjeta)}
.wr-explica h3{margin:0 0 10px;font-size:18px;font-weight:900;color:inherit}
.wr-parrafos p{margin:0 0 8px;font-size:clamp(15px,1.25vw,17px);line-height:1.55}
.wr-parrafos .wr-vineta{padding-left:18px;text-indent:-14px}
.wr-pensando{display:flex;align-items:center;gap:10px;margin:12px 0 0;color:var(--wr-suave);font-size:14px;font-weight:700}
.wr-pensando[hidden]{display:none}
.wr-puntos{display:inline-flex;gap:4px}.wr-puntos i{width:7px;height:7px;border-radius:50%;background:#ffd100;animation:wr-punto 1s infinite ease-in-out}
.wr-puntos i:nth-child(2){animation-delay:.15s}.wr-puntos i:nth-child(3){animation-delay:.3s}
@keyframes wr-punto{0%,80%,100%{opacity:.25}40%{opacity:1}}
.wr-subtitulo{margin:28px 0 12px;font-size:18px;font-weight:900;color:inherit}
.wr-modulos{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,320px),1fr));gap:14px}
.wr-modulo{display:flex;flex-direction:column;padding:16px 18px;border:1px solid var(--wr-borde);border-top:4px solid var(--wr-gris);border-radius:16px;background:var(--wr-tarjeta)}
.wr-m-revisar{border-top-color:var(--wr-rojo)}.wr-m-bien{border-top-color:var(--wr-verde)}
.wr-modulo header{display:flex;align-items:flex-start;justify-content:space-between;gap:10px;margin-bottom:10px}
.wr-modulo h4{margin:0;font-size:16px;font-weight:900;color:inherit}
.wr-pill{flex:none;padding:4px 10px;border-radius:999px;font-size:12px;font-weight:800;background:color-mix(in srgb,currentColor 14%,transparent)}
.wr-modulo ul{flex:1;margin:0 0 12px;padding:0;list-style:none}
.wr-modulo li{position:relative;margin:0 0 7px;padding-left:16px;font-size:14px;line-height:1.45;color:var(--wr-suave)}
.wr-modulo li::before{content:'';position:absolute;left:0;top:.55em;width:7px;height:7px;border-radius:50%;background:var(--wr-gris)}
.wr-modulo li.wr-principal{color:var(--wr-texto);font-weight:700}
.wr-modulo li.wr-l-alerta{color:var(--wr-rojo);font-weight:700}.wr-modulo li.wr-l-alerta::before{background:var(--wr-rojo)}
.wr-modulo li.wr-l-bien{color:var(--wr-verde)}.wr-modulo li.wr-l-bien::before{background:var(--wr-verde)}
.wr-abrir{align-self:flex-start;color:var(--wr-texto);font-size:14px;font-weight:800;text-decoration:none;border-bottom:2px solid #ffd100}
.wr-pie{margin:22px 0 0;color:var(--wr-suave);font-size:14px}
@media(max-width:640px){.wr-cabeza{flex-wrap:wrap}.wr-botones{width:100%}.wr-boton{flex:1}}
@media(prefers-reduced-motion:no-preference){.wr-ventana[open]{animation:wr-entrar .35s cubic-bezier(.16,1,.3,1)}}
@keyframes wr-entrar{from{opacity:0;transform:scale(.985)}}
@media print{.wr-ventana{display:none}}`;

const ORDEN: Record<EstadoModulo, number> = { revisar: 0, bien: 1, normal: 2 };
const ICONO_VOZ = '<path d="M4 9.5h3.5L12 5.5v13l-4.5-4H4z"/><path d="M15.5 9a4 4 0 0 1 0 6M18 6.5a7.5 7.5 0 0 1 0 11"/>';

/** Abre la ventana del resumen en "doc" (la página de afuera si WALL-E está en el chat flotante). Solo hay una a la vez. */
export function abrirResumen(doc: Document, datos: DatosResumen, al: { escuchar: (texto: string) => void; callar: () => void }): VentanaResumen {
  if (!doc.getElementById('wrEstilo')) {
    const s = doc.createElement('style');
    s.id = 'wrEstilo';
    s.textContent = ESTILO;
    doc.head.append(s);
  }
  const anterior = doc.getElementById('wrResumen') as HTMLDialogElement | null;
  if (anterior?.open) anterior.close();
  anterior?.remove();
  const el = <K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] => {
    const e = doc.createElement(etiqueta);
    if (clase) e.className = clase;
    if (texto !== undefined) e.textContent = texto;
    return e;
  };
  const icono = (trazos: string) => {
    const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('class', 'wr-ico');
    svg.setAttribute('aria-hidden', 'true');
    svg.innerHTML = trazos;
    return svg;
  };

  const v = el('dialog', 'wr-ventana');
  v.id = 'wrResumen';
  v.setAttribute('aria-labelledby', 'wrTitulo');
  const marco = el('div', 'wr-marco');

  // Encabezado: WALL-E, el título, la fecha y los botones.
  const cabeza = el('header', 'wr-cabeza');
  const cara = el('img', 'wr-cara');
  cara.src = '/img/wall-e/cara.png';
  cara.alt = '';
  const titulos = el('div', 'wr-titulos');
  const h2 = el('h2', undefined, 'Resumen de la operación');
  h2.id = 'wrTitulo';
  titulos.append(el('p', 'wr-antes', 'WALL-E te explica'), h2, el('p', 'wr-fecha', `Con los últimos datos de la app · ${datos.fecha}`));
  const escuchar = el('button', 'wr-boton');
  escuchar.type = 'button';
  escuchar.append(icono(ICONO_VOZ), el('span', undefined, 'Escuchar'));
  const cerrar = el('button', 'wr-cerrar', '×');
  cerrar.type = 'button';
  cerrar.setAttribute('aria-label', 'Cerrar el resumen');
  const botones = el('div', 'wr-botones');
  botones.append(escuchar, cerrar);
  cabeza.append(cara, titulos, botones);

  // Cómo va, en cifras.
  const { modulos, sinDatos } = datos.detalle;
  const cuenta = { revisar: 0, bien: 0, normal: 0 } as Record<EstadoModulo, number>;
  for (const m of modulos) cuenta[estadoModulo(m)]++;
  const estado = el('section', 'wr-estado');
  estado.setAttribute('aria-label', 'Cómo va la operación');
  const chip = (clase: string, texto: string) => estado.append(el('span', `wr-chip ${clase}`, texto));
  chip('wr-c-revisar', cuenta.revisar === 1 ? '1 módulo para revisar' : `${cuenta.revisar} módulos para revisar`);
  chip('wr-c-bien', cuenta.bien === 1 ? '1 va bien' : `${cuenta.bien} van bien`);
  if (cuenta.normal) chip('wr-c-normal', cuenta.normal === 1 ? '1 sin novedad' : `${cuenta.normal} sin novedad`);
  if (sinDatos.length) chip('wr-c-vacio', sinDatos.length === 1 ? '1 sin datos' : `${sinDatos.length} sin datos`);

  // La explicación.
  const explica = el('section', 'wr-explica');
  explica.setAttribute('aria-live', 'polite');
  const parrafos = el('div', 'wr-parrafos');
  const aviso = el('p', 'wr-pensando');
  const puntos = el('span', 'wr-puntos');
  puntos.append(el('i'), el('i'), el('i'));
  aviso.append(puntos, el('span', undefined, 'Lo estoy pensando con más detalle…'));
  aviso.hidden = true;
  explica.append(el('h3', undefined, 'Lo que te explico'), parrafos, aviso);
  let explicacion: string[] = [];
  const ponerExplicacion = (lista: string[]) => {
    explicacion = lista;
    parrafos.replaceChildren(...lista.map(t => el('p', t.startsWith('• ') ? 'wr-vineta' : undefined, t)));
  };
  ponerExplicacion(datos.explicacion);

  // Una tarjeta por módulo: primero lo que hay que revisar.
  const lista = el('section', 'wr-modulos');
  lista.setAttribute('aria-label', 'Módulos');
  for (const m of [...modulos].sort((a, b) => ORDEN[estadoModulo(a)] - ORDEN[estadoModulo(b)])) {
    const e = estadoModulo(m);
    const tarjeta = el('article', `wr-modulo wr-m-${e}`);
    const cab = el('header');
    cab.append(el('h4', undefined, m.modulo), el('span', `wr-pill wr-c-${e}`, NOMBRE_ESTADO[e]));
    const ul = el('ul');
    for (const l of m.lineas) ul.append(el('li', [l.nivel === 'alerta' ? 'wr-l-alerta' : l.nivel === 'bien' ? 'wr-l-bien' : '', l.principal ? 'wr-principal' : ''].filter(Boolean).join(' '), l.texto));
    const abrir = el('a', 'wr-abrir', `Abrir ${m.modulo} →`);
    abrir.href = m.ruta;
    abrir.target = '_top';
    tarjeta.append(cab, ul, abrir);
    lista.append(tarjeta);
  }
  marco.append(cabeza, estado, explica, el('h3', 'wr-subtitulo', 'Módulo por módulo'), lista);
  if (sinDatos.length) marco.append(el('p', 'wr-pie', `Sin datos cargados todavía: ${sinDatos.join(', ')}.`));
  v.append(marco);
  doc.body.append(v);

  escuchar.addEventListener('click', () => al.escuchar(explicacion.join(' ').replace(/•\s*/g, '')));
  cerrar.addEventListener('click', () => v.close());
  v.addEventListener('close', () => { al.callar(); v.remove(); });
  v.showModal();
  cerrar.focus();
  return {
    ponerExplicacion,
    pensando: si => { aviso.hidden = !si; },
    abierta: () => v.isConnected && v.open,
    cerrar: () => { if (v.open) v.close(); },
  };
}

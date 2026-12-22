// El resumen de la operación en grande: lo abre WALL-E (src/client/sora.ts) cuando le piden el resumen general. Es una
// ventana centrada sobre la página (si WALL-E está en el chat flotante, va en la página de afuera, mismo origen). Arriba
// van las cifras de cómo va todo y los indicadores clave de cada módulo; después, la explicación (la de WALL-E por su
// cuenta, y la de Claude cuando hay clave de la API) y el detalle completo de cada módulo. Todo se pinta con textContent.
import { NOMBRE_ESTADO, cifraDeLinea, estadoModulo, partirCifras, type DetalleResumen, type EstadoModulo, type ModuloResumen } from '../shared/sora-explicacion';

export interface DatosResumen { fecha: string; detalle: DetalleResumen; explicacion: string[] }
export interface VentanaResumen {
  /** Cambia la explicación (p. ej. por la de Claude cuando llega). */
  ponerExplicacion(parrafos: string[]): void;
  /** Muestra u oculta el aviso de que la explicación se está pensando con más detalle. */
  pensando(si: boolean): void;
  abierta(): boolean;
  cerrar(): void;
}

const ESTILO = `.wr-ventana{--wr-fondo:#0d0e12;--wr-tarjeta:#16171c;--wr-tarjeta2:#1c1d23;--wr-borde:#2a2c34;--wr-texto:#f5f6f8;--wr-suave:#a9aebb;--wr-rojo:#ff6b6f;--wr-verde:#4fd189;--wr-gris:#9aa0ab;--wr-marca:#ffd100;
  position:fixed;inset:0;width:min(1380px,calc(100vw - 40px));height:min(calc(100dvh - 40px),1080px);max-width:none;max-height:none;margin:auto;padding:0;border:1px solid var(--wr-borde);border-radius:26px;background:var(--wr-fondo);color:var(--wr-texto);font-family:inherit;overflow:hidden;box-sizing:border-box;box-shadow:0 40px 120px #000000a6}
html[data-tema="claro"] .wr-ventana{--wr-fondo:#f7f6f1;--wr-tarjeta:#fff;--wr-tarjeta2:#fbfaf6;--wr-borde:#e3e1d8;--wr-texto:#17181c;--wr-suave:#5b606b;--wr-rojo:#cf3a40;--wr-verde:#1d8a4b;--wr-gris:#6b707a;--wr-marca:#e0b400;box-shadow:0 40px 120px #0000004d}
.wr-ventana::backdrop{background:#05060acc;backdrop-filter:blur(6px);-webkit-backdrop-filter:blur(6px)}
.wr-ventana *{box-sizing:border-box}
.wr-ventana :where(p){color:inherit;font-size:inherit;line-height:1.5}
.wr-marco{display:flex;flex-direction:column;height:100%}
.wr-cabeza{flex:none;display:flex;align-items:center;gap:clamp(12px,2vw,20px);padding:clamp(14px,2vw,22px) clamp(16px,3vw,36px);border-bottom:1px solid var(--wr-borde);background:linear-gradient(180deg,color-mix(in srgb,var(--wr-marca) 9%,transparent),transparent)}
.wr-cara{flex:none;width:clamp(50px,5.5vw,68px);height:clamp(50px,5.5vw,68px);border-radius:50%;object-fit:cover;background:#1d1e22;box-shadow:0 0 0 3px var(--wr-marca)}
.wr-titulos{flex:1;min-width:0}
.wr-antes{margin:0;color:var(--wr-marca);font-size:12.5px;font-weight:800;letter-spacing:.09em;text-transform:uppercase}
.wr-titulos h2{margin:2px 0 0;font-size:clamp(22px,2.8vw,36px);font-weight:900;line-height:1.08;color:inherit}
.wr-fecha{margin:4px 0 0;color:var(--wr-suave);font-size:14px;font-weight:600}
.wr-botones{display:flex;flex:none;align-items:center;gap:10px}
.wr-boton,.wr-cerrar{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:44px;padding:0 18px;border:1px solid var(--wr-borde);border-radius:999px;background:var(--wr-tarjeta);color:var(--wr-texto);font:inherit;font-size:14px;font-weight:800;cursor:pointer}
.wr-boton:hover,.wr-cerrar:hover{border-color:var(--wr-marca)}
.wr-cerrar{width:44px;padding:0;font-size:24px;line-height:1}
.wr-ventana :is(button,a,summary):focus-visible{outline:3px solid var(--wr-marca);outline-offset:2px}
.wr-ico{width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.wr-cuerpo{flex:1;min-height:0;overflow-y:auto;padding:clamp(16px,2.4vw,30px) clamp(16px,3vw,36px) 36px;scrollbar-gutter:stable}
.wr-subtitulo{display:flex;align-items:baseline;gap:10px;margin:30px 0 14px;font-size:clamp(17px,1.5vw,20px);font-weight:900;color:inherit}
.wr-subtitulo small{color:var(--wr-suave);font-size:13px;font-weight:600}
.wr-subtitulo:first-child{margin-top:0}
.wr-cifras{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px}
.wr-cifra{position:relative;padding:18px 20px;border:1px solid var(--wr-borde);border-radius:18px;background:var(--wr-tarjeta);overflow:hidden}
.wr-cifra::after{content:'';position:absolute;inset:auto 0 0;height:4px;background:currentColor;opacity:.9}
.wr-cifra b{display:block;font-size:clamp(34px,3.6vw,50px);font-weight:900;line-height:1;font-variant-numeric:tabular-nums}
.wr-cifra span{display:block;margin-top:8px;color:var(--wr-suave);font-size:14px;font-weight:700}
.wr-c-revisar{color:var(--wr-rojo)}.wr-c-bien{color:var(--wr-verde)}.wr-c-normal,.wr-c-vacio{color:var(--wr-gris)}
.wr-indicadores{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,300px),1fr));gap:14px}
.wr-tile{display:flex;flex-direction:column;gap:12px;padding:18px 20px;border:1px solid var(--wr-borde);border-radius:18px;background:var(--wr-tarjeta)}
.wr-t-revisar{border-color:color-mix(in srgb,var(--wr-rojo) 55%,var(--wr-borde));background:linear-gradient(180deg,color-mix(in srgb,var(--wr-rojo) 9%,var(--wr-tarjeta)),var(--wr-tarjeta) 60%)}
.wr-t-bien{border-color:color-mix(in srgb,var(--wr-verde) 40%,var(--wr-borde))}
.wr-tile header{display:flex;align-items:flex-start;justify-content:space-between;gap:10px}
.wr-tile h4{margin:0;font-size:16px;font-weight:900;color:inherit}
.wr-dato{margin:3px 0 0;color:var(--wr-suave);font-size:12.5px;font-weight:600}
.wr-pill{flex:none;display:inline-flex;align-items:center;gap:6px;padding:4px 10px;border-radius:999px;font-size:12px;font-weight:800;background:color-mix(in srgb,currentColor 14%,transparent)}
.wr-pill::before{content:'';width:7px;height:7px;border-radius:50%;background:currentColor}
.wr-grande{margin:0}
.wr-etiqueta{display:block;color:var(--wr-suave);font-size:12px;font-weight:800;letter-spacing:.06em;text-transform:uppercase}
.wr-valor{display:flex;align-items:baseline;flex-wrap:wrap;gap:6px;margin-top:4px}
.wr-valor b{font-size:clamp(30px,2.8vw,40px);font-weight:900;line-height:1.05;font-variant-numeric:tabular-nums}
.wr-valor em{font-style:normal;font-size:16px;font-weight:800;color:var(--wr-suave)}
.wr-resto{display:block;margin-top:4px;color:var(--wr-suave);font-size:13.5px;line-height:1.45}
.wr-tile ul,.wr-det ul{margin:0;padding:0;list-style:none}
.wr-tile li,.wr-det li{position:relative;margin:0 0 7px;padding-left:16px;font-size:14px;line-height:1.45;color:var(--wr-suave)}
.wr-tile li::before,.wr-det li::before{content:'';position:absolute;left:0;top:.55em;width:7px;height:7px;border-radius:50%;background:var(--wr-gris)}
.wr-l-alerta{color:var(--wr-rojo)!important;font-weight:700}.wr-l-alerta::before{background:var(--wr-rojo)!important}
.wr-l-bien{color:var(--wr-verde)!important}.wr-l-bien::before{background:var(--wr-verde)!important}
.wr-principal{color:var(--wr-texto)!important;font-weight:700}
.wr-num{color:var(--wr-texto);font-weight:800;font-variant-numeric:tabular-nums}
.wr-l-alerta .wr-num{color:inherit}.wr-l-bien .wr-num{color:inherit}
.wr-abrir{margin-top:auto;align-self:flex-start;color:var(--wr-texto);font-size:14px;font-weight:800;text-decoration:none;border-bottom:2px solid var(--wr-marca)}
.wr-abrir:hover{color:var(--wr-marca)}
.wr-dos{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.15fr);gap:20px;align-items:start;margin-top:30px}
.wr-dos .wr-subtitulo{margin-top:0}
.wr-explica{position:sticky;top:0;padding:clamp(18px,2.2vw,28px);border:1px solid var(--wr-borde);border-left:5px solid var(--wr-marca);border-radius:18px;background:var(--wr-tarjeta)}
.wr-explica h3{margin:0 0 12px;font-size:18px;font-weight:900;color:inherit}
.wr-parrafos p{margin:0 0 9px;font-size:clamp(15px,1.15vw,16.5px);line-height:1.6}
.wr-parrafos .wr-vineta{padding-left:18px;text-indent:-14px}
.wr-parrafos .wr-encabezado{margin-top:14px;font-weight:900}
.wr-pensando{display:flex;align-items:center;gap:10px;margin:12px 0 0;color:var(--wr-suave);font-size:14px;font-weight:700}
.wr-pensando[hidden]{display:none}
.wr-puntos{display:inline-flex;gap:4px}.wr-puntos i{width:7px;height:7px;border-radius:50%;background:var(--wr-marca);animation:wr-punto 1s infinite ease-in-out}
.wr-puntos i:nth-child(2){animation-delay:.15s}.wr-puntos i:nth-child(3){animation-delay:.3s}
@keyframes wr-punto{0%,80%,100%{opacity:.25}40%{opacity:1}}
.wr-detalles{display:flex;flex-direction:column;gap:10px}
.wr-det{border:1px solid var(--wr-borde);border-radius:16px;background:var(--wr-tarjeta)}
.wr-det summary{display:flex;align-items:center;gap:10px;padding:14px 18px;cursor:pointer;list-style:none;font-weight:900}
.wr-det summary::-webkit-details-marker{display:none}
.wr-det summary::after{content:'';width:9px;height:9px;margin-left:4px;border-right:2px solid var(--wr-suave);border-bottom:2px solid var(--wr-suave);transform:rotate(45deg) translateY(-2px);transition:transform .2s}
.wr-det[open] summary::after{transform:rotate(-135deg) translateY(-2px)}
.wr-det summary span:first-child{flex:1;min-width:0}
.wr-det-cuerpo{display:flex;flex-direction:column;gap:6px;padding:0 18px 16px}
.wr-pie{margin:24px 0 0;color:var(--wr-suave);font-size:14px}
@media(max-width:1000px){.wr-dos{grid-template-columns:1fr}.wr-explica{position:static}}
@media(max-width:760px){.wr-ventana{width:100vw;height:100dvh;border:0;border-radius:0}.wr-cifras{grid-template-columns:repeat(2,minmax(0,1fr))}.wr-boton span{display:none}.wr-boton{width:44px;padding:0}}
@media(prefers-reduced-motion:no-preference){.wr-ventana[open]{animation:wr-entrar .4s cubic-bezier(.16,1,.3,1)}.wr-ventana[open]::backdrop{animation:wr-fondo .3s ease-out}
  .wr-tile,.wr-cifra{animation:wr-subir .5s cubic-bezier(.16,1,.3,1) backwards;animation-delay:calc(var(--i,0) * 45ms + 80ms)}}
@keyframes wr-entrar{from{opacity:0;transform:translateY(14px) scale(.98)}}
@keyframes wr-fondo{from{opacity:0}}
@keyframes wr-subir{from{opacity:0;transform:translateY(10px)}}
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
  } else doc.getElementById('wrEstilo')!.textContent = ESTILO;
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
  /** El texto con sus cifras resaltadas. */
  const conCifras = (destino: HTMLElement, texto: string) => {
    for (const p of partirCifras(texto)) destino.append(p.cifra ? el('strong', 'wr-num', p.texto) : p.texto);
    return destino;
  };
  const claseLinea = (l: ModuloResumen['lineas'][number]) =>
    [l.nivel === 'alerta' ? 'wr-l-alerta' : l.nivel === 'bien' ? 'wr-l-bien' : '', l.principal ? 'wr-principal' : ''].filter(Boolean).join(' ') || undefined;
  const enlace = (m: ModuloResumen) => {
    const a = el('a', 'wr-abrir', `Abrir ${m.modulo} →`);
    a.href = m.ruta;
    a.target = '_top';
    return a;
  };

  const v = el('dialog', 'wr-ventana');
  v.id = 'wrResumen';
  v.setAttribute('aria-labelledby', 'wrTitulo');
  const marco = el('div', 'wr-marco');
  const { modulos, sinDatos } = datos.detalle;
  const ordenados = [...modulos].sort((a, b) => ORDEN[estadoModulo(a)] - ORDEN[estadoModulo(b)]);

  // Encabezado: WALL-E, el título, la fecha y los botones (queda fijo arriba).
  const cabeza = el('header', 'wr-cabeza');
  const cara = el('img', 'wr-cara');
  cara.src = '/img/wall-e/cara.png';
  cara.alt = '';
  const titulos = el('div', 'wr-titulos');
  const h2 = el('h2', undefined, 'Resumen de la operación');
  h2.id = 'wrTitulo';
  titulos.append(el('p', 'wr-antes', 'WALL-E te explica'), h2,
    el('p', 'wr-fecha', `${datos.fecha} · con los últimos datos de ${modulos.length === 1 ? '1 módulo' : `${modulos.length} módulos`}`));
  const escuchar = el('button', 'wr-boton');
  escuchar.type = 'button';
  escuchar.setAttribute('aria-label', 'Escuchar la explicación');
  escuchar.append(icono(ICONO_VOZ), el('span', undefined, 'Escuchar'));
  const cerrar = el('button', 'wr-cerrar', '×');
  cerrar.type = 'button';
  cerrar.setAttribute('aria-label', 'Cerrar el resumen');
  const botones = el('div', 'wr-botones');
  botones.append(escuchar, cerrar);
  cabeza.append(cara, titulos, botones);

  const cuerpo = el('div', 'wr-cuerpo');

  // Cómo va todo, en cuatro cifras.
  const cuenta = { revisar: 0, bien: 0, normal: 0 } as Record<EstadoModulo, number>;
  for (const m of modulos) cuenta[estadoModulo(m)]++;
  const cifras = el('section', 'wr-cifras');
  cifras.setAttribute('aria-label', 'Cómo va la operación');
  ([
    ['wr-c-revisar', cuenta.revisar, cuenta.revisar === 1 ? 'Módulo para revisar' : 'Módulos para revisar'],
    ['wr-c-bien', cuenta.bien, cuenta.bien === 1 ? 'Va bien' : 'Van bien'],
    ['wr-c-normal', cuenta.normal, 'Sin novedad'],
    ['wr-c-vacio', sinDatos.length, 'Sin datos cargados'],
  ] as const).forEach(([clase, n, texto], i) => {
    const c = el('div', `wr-cifra ${clase}`);
    c.style.setProperty('--i', String(i));
    c.append(el('b', undefined, String(n)), el('span', undefined, texto));
    cifras.append(c);
  });

  // Indicadores clave: una tarjeta por módulo con su cifra principal, lo urgente y el botón para abrirlo.
  const indicadores = el('section', 'wr-indicadores');
  indicadores.setAttribute('aria-label', 'Indicadores clave por módulo');
  ordenados.forEach((m, i) => {
    const e = estadoModulo(m);
    const tile = el('article', `wr-tile wr-t-${e}`);
    tile.style.setProperty('--i', String(i + 4));
    const cab = el('header');
    const nombre = el('div');
    nombre.append(el('h4', undefined, m.modulo));
    const conCifra = [...m.lineas.filter(l => l.principal), ...m.lineas].map(l => ({ l, c: cifraDeLinea(l.texto) })).find(x => x.c);
    if (conCifra?.c?.fecha) nombre.append(el('p', 'wr-dato', `Datos del ${conCifra.c.fecha}`));
    cab.append(nombre, el('span', `wr-pill wr-c-${e}`, NOMBRE_ESTADO[e]));
    tile.append(cab);
    if (conCifra?.c) {
      const { etiqueta, cifra, unidad, resto } = conCifra.c;
      const grande = el('p', 'wr-grande');
      const valor = el('span', 'wr-valor');
      valor.append(el('b', undefined, cifra));
      if (unidad) valor.append(el('em', undefined, unidad));
      // La etiqueta solo si dice algo más que el nombre del módulo («OFE» en la tarjeta de OFE sobra).
      if (etiqueta.toLowerCase() !== m.modulo.toLowerCase()) grande.append(el('span', 'wr-etiqueta', etiqueta));
      grande.append(valor);
      if (resto) grande.append(conCifras(el('span', 'wr-resto'), resto));
      tile.append(grande);
    }
    // Además de la cifra: lo que hay que revisar primero, luego lo principal y lo que va bien (máximo tres líneas).
    const usada = conCifra?.l;
    const extra = [
      ...m.lineas.filter(l => l.nivel === 'alerta'),
      ...m.lineas.filter(l => l.principal && l.nivel !== 'alerta'),
      ...m.lineas.filter(l => l.nivel === 'bien' && !l.principal),
      ...(usada ? [] : m.lineas.slice(0, 1)),
    ].filter((l, j, todas) => l !== usada && todas.indexOf(l) === j).slice(0, 3);
    if (extra.length) {
      const ul = el('ul');
      for (const l of extra) ul.append(conCifras(el('li', claseLinea(l)), l.texto));
      tile.append(ul);
    }
    tile.append(enlace(m));
    indicadores.append(tile);
  });

  // La explicación (fija a la izquierda al bajar) y el detalle completo de cada módulo.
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
    parrafos.replaceChildren(...lista.map(t => conCifras(
      el('p', t.startsWith('• ') ? 'wr-vineta' : /:$/.test(t.trim()) && t.length < 60 ? 'wr-encabezado' : undefined), t)));
  };
  ponerExplicacion(datos.explicacion);

  const detalles = el('div', 'wr-detalles');
  for (const m of ordenados) {
    const e = estadoModulo(m);
    const det = el('details', 'wr-det');
    det.open = e === 'revisar';
    const resumen = el('summary');
    resumen.append(el('span', undefined, m.modulo), el('span', `wr-pill wr-c-${e}`, NOMBRE_ESTADO[e]));
    const contenido = el('div', 'wr-det-cuerpo');
    const ul = el('ul');
    for (const l of m.lineas) ul.append(conCifras(el('li', claseLinea(l)), l.texto));
    contenido.append(ul, enlace(m));
    det.append(resumen, contenido);
    detalles.append(det);
  }
  const izquierda = el('div');
  izquierda.append(explica);
  const derecha = el('div');
  const tituloDetalle = el('h3', 'wr-subtitulo', 'Detalle por módulo');
  tituloDetalle.append(el('small', undefined, 'todas las líneas de cada uno'));
  derecha.append(tituloDetalle, detalles);
  const dos = el('div', 'wr-dos');
  dos.append(izquierda, derecha);

  const tituloIndicadores = el('h3', 'wr-subtitulo', 'Indicadores clave');
  tituloIndicadores.append(el('small', undefined, 'primero lo que hay que revisar'));
  cuerpo.append(cifras, tituloIndicadores, indicadores, dos);
  if (sinDatos.length) cuerpo.append(el('p', 'wr-pie', `Sin datos cargados todavía: ${sinDatos.join(', ')}.`));
  marco.append(cabeza, cuerpo);
  v.append(marco);
  doc.body.append(v);

  escuchar.addEventListener('click', () => al.escuchar(explicacion.join(' ').replace(/•\s*/g, '')));
  cerrar.addEventListener('click', () => v.close());
  // Clic en el fondo oscuro (fuera de la ventana): se cierra.
  v.addEventListener('click', ev => {
    if (ev.target !== v) return;
    const r = v.getBoundingClientRect();
    if (ev.clientX < r.left || ev.clientX > r.right || ev.clientY < r.top || ev.clientY > r.bottom) v.close();
  });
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

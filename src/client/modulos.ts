import { activarMiCuenta } from './mi-cuenta';

const nombre = document.getElementById('userName');
const estado = document.getElementById('sessionStatus');
const tema = document.getElementById('themeToggle');
const etiquetaTema = document.getElementById('themeLabel');
function aplicarTema() {
  const claro = document.documentElement.dataset.tema === 'claro';
  const texto = claro ? 'Modo oscuro' : 'Modo claro';
  tema?.setAttribute('aria-pressed', String(claro));
  if (etiquetaTema) etiquetaTema.textContent = texto;
  else if (tema) tema.textContent = texto;
}
aplicarTema();
if (tema) {
  tema.addEventListener('click', () => {
    const claro = document.documentElement.dataset.tema !== 'claro';
    // Misma animación del bombillo que en el índice de frescura.
    const bombillo = tema.querySelector<HTMLElement>('.theme-bulb');
    if (bombillo) {
      bombillo.classList.remove('bulb-turning-on', 'bulb-turning-off');
      void bombillo.offsetWidth;
      bombillo.classList.add(claro ? 'bulb-turning-on' : 'bulb-turning-off');
    }
    document.documentElement.dataset.tema = claro ? 'claro' : 'oscuro';
    try { localStorage.setItem('frescura-tema', claro ? 'claro' : 'oscuro'); } catch { /* Almacenamiento opcional. */ }
    aplicarTema();
  });
}
// Brillo que sigue al puntero sobre cada tarjeta de módulo.
for (const tarjeta of document.querySelectorAll<HTMLElement>('.module-card')) {
  tarjeta.addEventListener('pointermove', evento => {
    const caja = tarjeta.getBoundingClientRect();
    tarjeta.style.setProperty('--mx', `${evento.clientX - caja.left}px`);
    tarjeta.style.setProperty('--my', `${evento.clientY - caja.top}px`);
  });
}
document.getElementById('logout')?.addEventListener('click', async () => {
  try {
    const respuesta = await fetch('/api/logout', { method: 'POST' });
    if (!respuesta.ok) throw new Error();
    location.href = '/';
  } catch {
    if (estado) estado.textContent = 'No se pudo cerrar sesión. Inténtalo de nuevo.';
  }
});
/**
 * Modo consulta: <html data-solo-lectura> esconde (con CSS) lo marcado con data-escribe, y las páginas que editan en
 * su lugar (celdas, tablas) lo miran antes de dejar escribir. Se avisa con el evento «solo-lectura» por si ya pintaron.
 */
function marcarSoloLectura(solo: boolean) {
  document.documentElement.toggleAttribute('data-solo-lectura', solo);
  document.dispatchEvent(new CustomEvent('solo-lectura', { detail: solo }));
}
async function cargarUsuario() {
  try {
    const respuesta = await fetch('/api/me');
    if (respuesta.status === 401) { location.replace('/'); return; }
    if (!respuesta.ok) throw new Error();
    const usuario = await respuesta.json();
    if (nombre) nombre.textContent = usuario.nombre;
    activarMiCuenta(usuario);
    // Solo los administradores cargan o cambian datos (el servidor lo exige): a los demás se les esconde todo lo marcado
    // con data-escribe (subir archivos, guardar, editar, eliminar, llenar formularios). Ver y consultar sigue igual.
    // El rol queda en <html data-rol>: la página que termina de cargar después del aviso lo lee al arrancar.
    document.documentElement.dataset.rol = String(usuario.rol ?? '');
    marcarSoloLectura(usuario.rol !== 'administrador');
    if (usuario.rol === 'administrador') void mostrarPanelUsuarios();
  } catch {
    if (estado) estado.textContent = 'No se pudo consultar la sesión. Recarga la página para reintentar.';
  }
}
/** Inicio, solo administradores: botón "Usuarios" con los registros pendientes de aprobar. */
async function mostrarPanelUsuarios() {
  const enlace = document.getElementById('ccUsuarios');
  if (!enlace) return;
  enlace.hidden = false;
  try {
    const respuesta = await fetch('/api/usuarios');
    if (!respuesta.ok) return;
    const { usuarios = [], puedeCambiar } = await respuesta.json() as { usuarios?: { estado: string }[]; puedeCambiar?: boolean };
    // El aviso es para quien los aprueba: el administrador principal.
    if (!puedeCambiar) return;
    const pendientes = usuarios.filter(u => u.estado === 'pendiente').length;
    const marca = document.getElementById('ccPendientes');
    if (marca && pendientes) {
      marca.textContent = String(pendientes);
      marca.hidden = false;
      enlace.title = `${pendientes} ${pendientes === 1 ? 'registro pendiente' : 'registros pendientes'} de aprobación`;
    }
  } catch { /* El número es un extra: sin él, el botón sigue sirviendo. */ }
}
void cargarUsuario();

/** Walle en toda la app: un botón flotante abre el asistente (menos en su propia página). */
function ponerSora() {
  if (location.pathname === '/wall-e' || document.querySelector('.sora-lanzador')) return;
  // El personaje de Walle (sin fondo) flota en la esquina. Al tocarlo abre la conversación en un chat pequeño, en la misma
  // página (la página /wall-e en modo burbuja, dentro de un marco); se carga la primera vez que se abre. Se puede arrastrar
  // a cualquier parte de la pantalla: el lugar se recuerda en este equipo y el chat se abre a su lado.
  const estilo = document.createElement('style');
  estilo.textContent = `.sora-lanzador{position:fixed;right:14px;bottom:10px;z-index:60;display:block;line-height:0;text-decoration:none;touch-action:none;user-select:none;-webkit-user-select:none;cursor:grab;filter:drop-shadow(0 8px 14px #000a) drop-shadow(0 0 10px #ffb02059);transition:transform .18s ease,filter .18s ease}
.sora-lanzador img{display:block;width:auto;height:96px;animation:sora-flota 3.4s ease-in-out infinite}
.sora-lanzador:hover{transform:translateY(-3px) scale(1.05);filter:drop-shadow(0 10px 16px #000a) drop-shadow(0 0 16px #ffb020a6)}
.sora-lanzador:focus-visible{outline:3px solid #ffba48;outline-offset:4px;border-radius:14px}
.sora-globo{position:absolute;right:calc(100% + 2px);bottom:56px;padding:7px 12px;border-radius:14px 14px 4px 14px;background:#33240a;color:#fff;font:700 13px/1.2 system-ui,sans-serif;white-space:nowrap;box-shadow:0 0 0 1px #ffb02073,0 10px 24px -10px #000c;opacity:0;transform:translateX(6px);transition:opacity .18s ease,transform .18s ease;pointer-events:none}
.sora-lanzador:hover .sora-globo,.sora-lanzador:focus-visible .sora-globo{opacity:1;transform:none}
.sora-lanzador[aria-expanded="true"] .sora-globo{display:none}
.sora-lanzador.arrastrando{cursor:grabbing;transition:none;transform:scale(1.06)}
.sora-lanzador.arrastrando .sora-globo{display:none}
.sora-lanzador img{-webkit-user-drag:none;pointer-events:none}
.sora-lanzador.globo-derecha .sora-globo{right:auto;left:calc(100% + 2px);border-radius:14px 14px 14px 4px;transform:translateX(-6px)}
.sora-lanzador.globo-derecha:hover .sora-globo,.sora-lanzador.globo-derecha:focus-visible .sora-globo{transform:none}
.sora-panel{position:fixed;right:18px;bottom:116px;z-index:61;display:flex;flex-direction:column;width:min(400px,calc(100vw - 24px));height:min(600px,calc(100vh - 136px));border:1px solid #ffb02040;border-radius:18px;overflow:hidden;background:#111214;box-shadow:0 24px 60px -20px #000e,0 0 32px -12px #ffb02080;opacity:0;transform:translateY(12px) scale(.97);transform-origin:bottom right;transition:opacity .18s ease,transform .18s ease}
.sora-panel.abierto{opacity:1;transform:none}
.sora-panel[hidden]{display:none}
.sora-panel-cabeza{display:flex;align-items:center;gap:10px;padding:8px 8px 8px 12px;background:linear-gradient(135deg,#4a3208,#1b1408);border-bottom:1px solid #ffb02033;color:#fff}
.sora-panel-cabeza img{width:40px;height:40px;object-fit:contain}
.sora-panel-cabeza span{display:flex;flex:1;flex-direction:column;min-width:0;line-height:1.25}
.sora-panel-cabeza strong{font:800 15px/1.2 system-ui,sans-serif}
.sora-panel-cabeza small{color:#e2d3b4;font:500 12px/1.2 system-ui,sans-serif}
.sora-panel-boton{display:grid;place-items:center;width:34px;height:34px;border:0;border-radius:10px;background:transparent;color:#efe6d2;cursor:pointer}
.sora-panel-boton:hover{background:#ffffff17;color:#fff}
.sora-panel-boton:focus-visible{outline:2px solid #ffba48;outline-offset:1px}
.sora-panel-boton svg{width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.sora-panel iframe{flex:1;width:100%;min-height:0;border:0;background:#111214}
.sora-lanzador.sin-imagen img{display:none}
.sora-lanzador.sin-imagen::after{content:"Walle";display:grid;place-items:center;width:64px;height:64px;border-radius:50%;background:radial-gradient(circle at 50% 30%,#343947,#0f1117 70%);color:#fff;font:800 15px/1 system-ui,sans-serif;box-shadow:0 0 0 3px #ffb02059}
@keyframes sora-flota{0%,100%{transform:translateY(0)}50%{transform:translateY(-4px)}}
@media print{.sora-lanzador,.sora-panel{display:none}}
@media (max-width:560px){.sora-lanzador img{height:74px}.sora-globo{display:none}.sora-panel{right:8px;bottom:92px;width:calc(100vw - 16px);height:calc(100vh - 104px)}}
@media (prefers-reduced-motion:reduce){.sora-lanzador img{animation:none}.sora-lanzador,.sora-globo,.sora-panel{transition:none}}`;
  const enlace = document.createElement('a');
  enlace.className = 'sora-lanzador';
  enlace.href = '/wall-e';
  enlace.title = 'Pregúntale a Walle, el asistente de la operación. Arrástralo para moverlo a donde quieras.';
  enlace.draggable = false;
  enlace.setAttribute('aria-label', 'Abrir el chat con Walle, el asistente de la operación');
  enlace.setAttribute('aria-expanded', 'false');
  enlace.setAttribute('aria-controls', 'soraPanel');
  const imagen = document.createElement('img');
  imagen.src = '/img/wall-e/boton.png?v=walle2';
  imagen.alt = '';
  imagen.decoding = 'async';
  imagen.draggable = false;
  imagen.addEventListener('error', () => enlace.classList.add('sin-imagen'));
  const globo = document.createElement('span');
  globo.className = 'sora-globo';
  globo.textContent = 'Pregúntale a Walle';
  enlace.append(globo, imagen);

  const panel = document.createElement('section');
  panel.className = 'sora-panel';
  panel.id = 'soraPanel';
  panel.hidden = true;
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', 'Chat con Walle');
  panel.innerHTML = '<header class="sora-panel-cabeza"><img src="/img/wall-e/cara.png?v=walle2" alt=""><span><strong>Walle</strong><small>Asistente de la operación</small></span>'
    + '<a class="sora-panel-boton" href="/wall-e" title="Abrir en pantalla completa" aria-label="Abrir Walle en pantalla completa"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M14 4h6v6M10 20H4v-6M20 4l-7 7M4 20l7-7"/></svg></a>'
    + '<button class="sora-panel-boton" type="button" title="Cerrar" aria-label="Cerrar el chat con Walle"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 6l12 12M18 6 6 18"/></svg></button></header>';
  // ---- Moverlo: el lugar es la esquina de arriba a la izquierda, en fracciones de la ventana (sigue bien al cambiar de tamaño).
  const CLAVE_LUGAR = 'walle-lugar';
  const MARGEN = 6;
  let lugar: { x: number; y: number } | null = null;
  try {
    const guardado = JSON.parse(localStorage.getItem(CLAVE_LUGAR) ?? 'null') as { x?: unknown; y?: unknown } | null;
    if (guardado && typeof guardado.x === 'number' && typeof guardado.y === 'number' && Number.isFinite(guardado.x) && Number.isFinite(guardado.y)) lugar = { x: guardado.x, y: guardado.y };
  } catch { /* Sin almacenamiento: queda en la esquina. */ }
  const colocar = (izquierda: number, arriba: number) => {
    const ancho = enlace.offsetWidth, alto = enlace.offsetHeight;
    const x = Math.round(Math.min(Math.max(MARGEN, izquierda), innerWidth - ancho - MARGEN));
    const y = Math.round(Math.min(Math.max(MARGEN, arriba), innerHeight - alto - MARGEN));
    enlace.style.left = `${x}px`;
    enlace.style.top = `${y}px`;
    enlace.style.right = 'auto';
    enlace.style.bottom = 'auto';
    // El globo «Pregúntale a Walle» sale hacia el lado donde hay espacio.
    enlace.classList.toggle('globo-derecha', x + ancho / 2 < innerWidth / 2);
  };
  /** El chat se abre al lado de Walle (en el celular ocupa casi toda la pantalla, como siempre). */
  const ubicarPanel = () => {
    if (!lugar || innerWidth <= 560) {
      panel.style.left = panel.style.top = panel.style.right = panel.style.bottom = panel.style.transformOrigin = '';
      return;
    }
    const r = enlace.getBoundingClientRect();
    const ancho = panel.offsetWidth || Math.min(400, innerWidth - 24), alto = panel.offsetHeight || Math.min(600, innerHeight - 136);
    const derecha = r.left + r.width / 2 > innerWidth / 2;
    const arriba = r.top - alto - 10 >= 8;
    const x = Math.min(Math.max(8, derecha ? r.right - ancho : r.left), innerWidth - ancho - 8);
    const y = Math.min(Math.max(8, arriba ? r.top - alto - 10 : r.bottom + 10), innerHeight - alto - 8);
    panel.style.left = `${Math.round(x)}px`;
    panel.style.top = `${Math.round(y)}px`;
    panel.style.right = 'auto';
    panel.style.bottom = 'auto';
    panel.style.transformOrigin = `${arriba ? 'bottom' : 'top'} ${derecha ? 'right' : 'left'}`;
  };
  const aplicarLugar = () => {
    if (lugar) colocar(lugar.x * innerWidth, lugar.y * innerHeight);
    ubicarPanel();
  };
  let arrastre: { id: number; dx: number; dy: number; x0: number; y0: number; movio: boolean } | null = null;
  // Al soltarlo después de moverlo no se abre el chat.
  let recienMovido = false;
  enlace.addEventListener('pointerdown', e => {
    recienMovido = false;
    if (e.button !== 0) return;
    const r = enlace.getBoundingClientRect();
    arrastre = { id: e.pointerId, dx: e.clientX - r.left, dy: e.clientY - r.top, x0: e.clientX, y0: e.clientY, movio: false };
    // Desde que lo toca, los movimientos le llegan a Walle aunque el puntero salga de él (o pase sobre el chat).
    try { enlace.setPointerCapture(e.pointerId); } catch { /* Sin captura: igual se mueve mientras esté encima. */ }
  });
  enlace.addEventListener('pointermove', e => {
    if (!arrastre || e.pointerId !== arrastre.id) return;
    if (!arrastre.movio) {
      if (Math.hypot(e.clientX - arrastre.x0, e.clientY - arrastre.y0) < 6) return;
      arrastre.movio = true;
      enlace.classList.add('arrastrando');
    }
    e.preventDefault();
    colocar(e.clientX - arrastre.dx, e.clientY - arrastre.dy);
    if (!panel.hidden) ubicarPanel();
  });
  const soltar = (e: PointerEvent) => {
    if (!arrastre || e.pointerId !== arrastre.id) return;
    if (arrastre.movio) {
      const r = enlace.getBoundingClientRect();
      lugar = { x: r.left / innerWidth, y: r.top / innerHeight };
      try { localStorage.setItem(CLAVE_LUGAR, JSON.stringify(lugar)); } catch { /* Sin almacenamiento: se queda ahí hasta recargar. */ }
      enlace.classList.remove('arrastrando');
      recienMovido = true;
      ubicarPanel();
    }
    arrastre = null;
  };
  enlace.addEventListener('pointerup', soltar);
  enlace.addEventListener('pointercancel', soltar);
  enlace.addEventListener('dragstart', e => e.preventDefault());
  window.addEventListener('resize', aplicarLugar);
  imagen.addEventListener('load', aplicarLugar);

  let marco: HTMLIFrameElement | null = null;
  // Si Walle trajo al usuario a esta página (o dejó el chat abierto), el chat sigue abierto aquí.
  const recordar = (estado: string) => { try { sessionStorage.setItem('sora-chat', estado); } catch { /* Sin almacenamiento. */ } };
  const abrir = () => {
    if (!marco) {
      marco = document.createElement('iframe');
      marco.src = '/wall-e?burbuja=1';
      marco.title = 'Conversación con Walle';
      // Para hablarle por voz desde el chat.
      marco.allow = 'microphone';
      panel.append(marco);
    }
    panel.hidden = false;
    ubicarPanel();
    enlace.setAttribute('aria-expanded', 'true');
    recordar('abierto');
    requestAnimationFrame(() => { panel.classList.add('abierto'); marco?.focus(); });
  };
  const cerrar = () => {
    // Que deje de hablar si estaba diciendo una respuesta.
    marco?.contentWindow?.postMessage({ sora: 'callar' }, location.origin);
    panel.classList.remove('abierto');
    panel.hidden = true;
    recordar('cerrado');
    enlace.setAttribute('aria-expanded', 'false');
    enlace.focus();
  };
  enlace.addEventListener('click', e => {
    if (recienMovido) { e.preventDefault(); recienMovido = false; return; }
    if (e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
    e.preventDefault();
    if (panel.hidden) abrir(); else cerrar();
  });
  panel.querySelector('button')!.addEventListener('click', cerrar);
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !panel.hidden) cerrar(); });
  // Escape dentro de la conversación (el marco avisa).
  window.addEventListener('message', e => { if (e.origin === location.origin && (e.data as { sora?: string } | null)?.sora === 'cerrar' && !panel.hidden) cerrar(); });
  document.head.append(estilo);
  document.body.append(panel, enlace);
  aplicarLugar();
  let seguia = false;
  try { seguia = sessionStorage.getItem('sora-chat') === 'abierto'; } catch { /* Empieza cerrado. */ }
  if (seguia) abrir();
}
if (document.body) ponerSora(); else document.addEventListener('DOMContentLoaded', ponerSora);

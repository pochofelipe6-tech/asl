// Mi perfil: la ventana que se abre al tocar tu nombre en el encabezado. Muestra tus datos y deja cambiar tu nombre, tu
// foto y (en su propia ventana, src/client/mi-cuenta.ts) tu contraseña. El usuario y el rol solo se muestran.
// La foto se recorta cuadrada y pequeña aquí mismo antes de enviarla (así tampoco viaja la ubicación que traen las del celular).
import { ponerAvatar } from './avatar';
import { FOTO_LADO, FOTO_MAX, NOMBRE_ROL, errorNombre, normalizarNombre, type Perfil } from '../shared/usuarios';

/** Lo que cambió en el perfil; lo escuchan el encabezado y el panel de usuarios. */
export type CambioPerfil = Pick<Perfil, 'id' | 'nombre' | 'foto'>;
export const EVENTO_PERFIL = 'perfil-cambiado';

export const ESTILO_PERFIL = `.mp-ventana{padding:0;width:min(460px,calc(100vw - 28px))}
.mp-ventana form{display:block;margin:0}
.mp-cabeza{position:relative;display:flex;align-items:center;gap:18px;padding:24px 22px;background:linear-gradient(120deg,#141416,#26262b);color:#fff;border-bottom:3px solid #ffd100}
.mp-ventana .mp-foto{position:relative;flex:none;width:104px;height:104px;margin:0;border-radius:50%;cursor:pointer}
.mp-circulo{display:grid;place-items:center;width:100%;height:100%;box-sizing:border-box;border:3px solid #ffd100;border-radius:50%;background:#2c2d33;overflow:hidden}
.mp-circulo :is(img,svg){display:block;width:100%;height:100%;object-fit:cover}
.mp-camara{position:absolute;right:-2px;bottom:-2px;display:grid;place-items:center;width:36px;height:36px;border:3px solid #1d1d20;border-radius:50%;background:#ffd100;color:#111}
.mp-camara svg{width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.mp-foto:hover .mp-circulo{border-color:#ffe566}
.mp-foto input{position:absolute;width:1px;height:1px;opacity:0}
.mp-foto:focus-within{outline:3px solid #ffd100;outline-offset:4px}
.mp-foto[aria-busy=true]{opacity:.6;cursor:wait}
.mp-quien{min-width:0;flex:1}
.mp-quien h2{padding-right:34px;font-size:20px;line-height:1.2;overflow-wrap:anywhere}
.mp-quien .mp-rol{display:inline-block;margin-top:8px;padding:4px 12px;border-radius:999px;background:#ffd100;color:#111;font-size:12px;font-weight:800}
.mp-foto-botones{display:flex;flex-wrap:wrap;gap:4px 14px;margin-top:10px}
.mp-foto-botones button{padding:2px 0;border:0;background:none;color:#ffd100;font-family:inherit;font-size:13px;font-weight:700;line-height:1.4;text-decoration:underline;text-underline-offset:3px;cursor:pointer}
.mp-foto-botones .mp-quitar{color:#ffb3b5}
.mp-cerrar{position:absolute;top:12px;right:12px;display:grid;place-items:center;width:34px;height:34px;padding:0;border:0;border-radius:50%;background:#ffffff1f;color:#fff;cursor:pointer}
.mp-cerrar:hover{background:#ffffff38}
.mp-cerrar svg{width:16px;height:16px;fill:none;stroke:currentColor;stroke-width:2.4;stroke-linecap:round}
.mp-cuerpo{padding:18px 22px 22px}
.mp-cuerpo label{margin-top:0}
.mp-datos{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:16px 0 0}
.mp-datos div{min-width:0;padding:10px 12px;border:1px solid var(--mc-borde);border-radius:12px;background:var(--mc-campo)}
.mp-datos dt{color:var(--mc-suave);font-size:11.5px;font-weight:700}
.mp-datos dd{margin:3px 0 0;font-size:13.5px;font-weight:800;overflow-wrap:anywhere}
.mp-cuerpo .mc-botones{flex-wrap:wrap}
.mp-cuerpo .mc-botones .mp-clave{margin-right:auto}
.mp-cuerpo .mc-botones button:disabled{opacity:.5;cursor:default}
@media(max-width:420px){.mp-cabeza{gap:14px;padding:20px 16px}.mp-ventana .mp-foto{width:84px;height:84px}.mp-cuerpo{padding:16px}.mp-cuerpo .mc-botones button{flex:1 1 auto}}`;

const formato = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
const momento = (v: string | null) => (v ? formato.format(new Date(v)).replace(/(\d)\s+([ap])\.\s+m\./, '$1\u00a0$2.\u00a0m.') : '—');

/** Recorta el centro de la imagen a un cuadrado de FOTO_LADO puntos y la deja en JPG. */
async function recortar(archivo: File): Promise<string> {
  const imagen = await createImageBitmap(archivo).catch(() => { throw new Error('No se pudo abrir esa imagen. Prueba con una foto JPG o PNG.'); });
  const lado = Math.min(imagen.width, imagen.height);
  const lienzo = document.createElement('canvas');
  lienzo.width = lienzo.height = FOTO_LADO;
  const dibujo = lienzo.getContext('2d')!;
  // Fondo blanco: los PNG transparentes en JPG quedarían negros.
  dibujo.fillStyle = '#fff';
  dibujo.fillRect(0, 0, FOTO_LADO, FOTO_LADO);
  dibujo.imageSmoothingQuality = 'high';
  dibujo.drawImage(imagen, (imagen.width - lado) / 2, (imagen.height - lado) / 2, lado, lado, 0, 0, FOTO_LADO, FOTO_LADO);
  imagen.close();
  for (const calidad of [0.88, 0.7, 0.5]) {
    const datos = lienzo.toDataURL('image/jpeg', calidad);
    if (datos.length * 0.75 < FOTO_MAX) return datos;
  }
  throw new Error('La foto pesa demasiado. Prueba con otra.');
}

async function pedir<T>(ruta: string, cuerpo?: unknown): Promise<T> {
  const r = await fetch(`/api/perfil${ruta}`, cuerpo === undefined ? { cache: 'no-store' } : { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(cuerpo) })
    .catch(() => { throw new Error('No hay conexión con el servidor. Revisa tu red e inténtalo de nuevo.'); });
  if (r.status === 401) { location.replace('/'); throw new Error('Tu sesión ya no está activa.'); }
  const datos = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(datos.error || 'No se pudo guardar el cambio.');
  return datos as T;
}

let ventana: { abrir(p: Perfil): void; abierta(): boolean } | null = null;
function crearVentana(cambiarClave: () => void) {
  const v = document.createElement('dialog');
  v.className = 'mc-ventana mp-ventana';
  v.setAttribute('aria-labelledby', 'mpNombreVista');
  v.innerHTML = `<form novalidate>
<div class="mp-cabeza">
<label class="mp-foto" title="Cambiar mi foto"><span class="mp-circulo" id="mpCirculo"></span><span class="mp-camara"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 8.5h3.2L9 6h6l1.8 2.5H20a1.5 1.5 0 0 1 1.5 1.5v8a1.5 1.5 0 0 1-1.5 1.5H4A1.5 1.5 0 0 1 2.5 18v-8A1.5 1.5 0 0 1 4 8.5z"/><circle cx="12" cy="13.6" r="3.4"/></svg></span><input id="mpArchivo" type="file" accept="image/*" aria-label="Elegir mi foto de perfil"></label>
<div class="mp-quien"><h2 id="mpNombreVista"></h2><span class="mp-rol" id="mpRol"></span><div class="mp-foto-botones"><button type="button" id="mpSubir"></button><button type="button" class="mp-quitar" id="mpQuitar">Quitar foto</button></div></div>
<button type="button" class="mp-cerrar" id="mpCerrar" aria-label="Cerrar"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 5l14 14M19 5 5 19"/></svg></button>
</div>
<div class="mp-cuerpo">
<label for="mpNombre">Nombre completo</label><input id="mpNombre" type="text" maxlength="80" autocomplete="name">
<dl class="mp-datos"><div><dt>Usuario</dt><dd id="mpUsuario"></dd></div><div><dt>Rol</dt><dd id="mpRolDato"></dd></div><div><dt>Registro</dt><dd id="mpRegistro"></dd></div><div><dt>Último ingreso</dt><dd id="mpIngreso"></dd></div></dl>
<p id="mpAviso" class="mc-aviso" role="status"></p>
<div class="mc-botones"><button type="button" class="mp-clave" id="mpClave">Cambiar contraseña</button><button type="submit" class="mc-si" id="mpGuardar">Guardar</button></div>
</div>
</form>`;
  document.body.append(v);
  const uno = <T extends HTMLElement>(id: string) => v.querySelector<T>('#' + id)!;
  const nombre = uno<HTMLInputElement>('mpNombre'), archivo = uno<HTMLInputElement>('mpArchivo'), guardar = uno<HTMLButtonElement>('mpGuardar');
  const aviso = uno('mpAviso'), marco = v.querySelector<HTMLElement>('.mp-foto')!;
  let perfil: Perfil;
  const decir = (texto: string, ok = false) => { aviso.textContent = texto; aviso.dataset.tipo = ok ? 'ok' : 'error'; };
  const revisar = () => { guardar.disabled = normalizarNombre(nombre.value) === perfil.nombre; };
  function pintar() {
    uno('mpNombreVista').textContent = perfil.nombre;
    uno('mpRol').textContent = uno('mpRolDato').textContent = NOMBRE_ROL[perfil.rol];
    uno('mpUsuario').textContent = perfil.usuario ?? '—';
    uno('mpRegistro').textContent = momento(perfil.creado_en);
    uno('mpIngreso').textContent = momento(perfil.ultimo_ingreso);
    ponerAvatar(uno('mpCirculo'), perfil.id, perfil.foto, 'Mi foto de perfil');
    uno('mpSubir').textContent = perfil.foto ? 'Cambiar foto' : 'Subir foto';
    uno('mpQuitar').hidden = !perfil.foto;
    revisar();
  }
  function cambio(nuevo: Partial<CambioPerfil>) {
    perfil = { ...perfil, ...nuevo };
    pintar();
    document.dispatchEvent(new CustomEvent<CambioPerfil>(EVENTO_PERFIL, { detail: { id: perfil.id, nombre: perfil.nombre, foto: perfil.foto } }));
  }
  /** Un cambio de foto a la vez; el resultado se dice en la ventana. */
  async function guardarFoto(preparar: () => Promise<string | null>, hecho: string) {
    if (marco.getAttribute('aria-busy') === 'true') return;
    marco.setAttribute('aria-busy', 'true');
    decir('Guardando la foto…', true);
    try {
      cambio(await pedir<{ foto: string | null }>('/foto', { foto: await preparar() }));
      decir(hecho, true);
    } catch (error) { decir((error as Error).message); }
    marco.removeAttribute('aria-busy');
  }
  archivo.addEventListener('change', () => {
    const elegido = archivo.files?.[0];
    archivo.value = '';
    if (elegido) void guardarFoto(() => recortar(elegido), 'Foto guardada.');
  });
  uno('mpSubir').addEventListener('click', () => archivo.click());
  uno('mpQuitar').addEventListener('click', () => void guardarFoto(async () => null, 'Se quitó la foto.'));
  uno('mpCerrar').addEventListener('click', () => v.close());
  uno('mpClave').addEventListener('click', cambiarClave);
  nombre.addEventListener('input', () => { decir(''); revisar(); });
  v.addEventListener('close', () => decir(''));
  v.querySelector('form')!.addEventListener('submit', async e => {
    e.preventDefault();
    const nuevo = normalizarNombre(nombre.value);
    const problema = errorNombre(nuevo);
    if (problema) { decir(problema); nombre.focus(); return; }
    guardar.disabled = true;
    guardar.textContent = 'Guardando…';
    try {
      cambio(await pedir<{ nombre: string }>('', { nombre: nuevo }));
      nombre.value = perfil.nombre;
      decir('Nombre guardado.', true);
    } catch (error) { decir((error as Error).message); }
    guardar.textContent = 'Guardar';
    revisar();
  });
  return {
    abierta: () => v.open,
    abrir(p: Perfil) {
      perfil = p;
      nombre.value = p.nombre;
      pintar();
      v.showModal();
      uno('mpCerrar').focus();
    },
  };
}

let abriendo = false;
/** Abre "Mi perfil" con los datos del momento. "cambiarClave" abre la ventana de la contraseña encima de esta. */
export async function abrirPerfil(cambiarClave: () => void, alFallar: (texto: string) => void) {
  ventana ??= crearVentana(cambiarClave);
  if (abriendo || ventana.abierta()) return;
  abriendo = true;
  try { ventana.abrir(await pedir<Perfil>('')); } catch (error) { alFallar((error as Error).message); }
  abriendo = false;
}

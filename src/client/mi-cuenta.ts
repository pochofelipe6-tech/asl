// Mi cuenta: tu nombre y tu foto en el encabezado (en cualquier página). Al tocarlos se abre tu perfil (mi-perfil.ts) y
// desde ahí, la ventana para cambiar tu contraseña, que está aquí. Quien entra con la contraseña asignada o una temporal
// la ve abierta al entrar, hasta que la cambie; puede dejarla para después.
import { AVISO_CLAVE, errorClave, urlFoto } from '../shared/usuarios';
import { ESTILO_PERFIL, EVENTO_PERFIL, abrirPerfil, type CambioPerfil } from './mi-perfil';

const ESTILO = `.mc-usuario{border-radius:999px;cursor:pointer;transition:background .16s ease,box-shadow .16s ease}
.mc-usuario:not(.account-user){padding:6px 8px;margin:-6px -8px}
.mc-usuario:hover{background:#ffffff1a;box-shadow:inset 0 0 0 1px #ffd10080}
html[data-tema='claro'] .mc-usuario:hover{background:#0000000d;box-shadow:inset 0 0 0 1px #b78a0080}
.mc-usuario:focus-visible{outline:3px solid #ffd100;outline-offset:2px}
.mc-usuario .mc-foto{flex:none;width:32px;height:32px;border:2px solid #ffd100;border-radius:50%;object-fit:cover;box-sizing:border-box}
.mc-con-foto>svg,.mc-con-foto>.user-avatar{display:none!important}
.mc-ventana{--mc-fondo:#15181f;--mc-texto:#f7f8fc;--mc-suave:#abb6c9;--mc-borde:#343c4c;--mc-campo:#0d1017;--mc-error:#ff8a8d;width:min(430px,calc(100vw - 28px));max-height:calc(100dvh - 28px);box-sizing:border-box;padding:22px;border:1px solid var(--mc-borde);border-radius:18px;background:var(--mc-fondo);color:var(--mc-texto);font-family:'Segoe UI',Arial,sans-serif;box-shadow:0 30px 80px -20px #000c;overflow-y:auto}
html[data-tema='claro'] .mc-ventana{--mc-fondo:#fff;--mc-texto:#1b2230;--mc-suave:#566072;--mc-borde:#d5dbe5;--mc-campo:#f6f8fb;--mc-error:#c62f35}
.mc-ventana::backdrop{background:#000000a6;backdrop-filter:blur(3px)}
.mc-ventana h2{margin:0;font-size:18px;font-weight:800;color:inherit}
.mc-ventana p{margin:8px 0 0;color:var(--mc-suave);font-size:13.5px;line-height:1.5}
.mc-quien{font-weight:700}
.mc-ventana label{display:block;margin:14px 0 6px;font-size:13px;font-weight:700}
.mc-ventana input[type=password],.mc-ventana input[type=text]{width:100%;height:44px;box-sizing:border-box;padding:0 14px;border:1px solid var(--mc-borde);border-radius:12px;background:var(--mc-campo);color:var(--mc-texto);font-family:inherit;font-size:15px;font-weight:600}
.mc-ventana input:focus-visible,.mc-ventana button:focus-visible{outline:3px solid #ffd100;outline-offset:1px}
.mc-ventana .mc-ver{display:flex;align-items:center;gap:8px;margin:12px 0 0;font-weight:600;color:var(--mc-suave);cursor:pointer}
.mc-ver input{width:17px;height:17px;margin:0;accent-color:#d6a900}
.mc-ventana .mc-aviso{min-height:0;color:var(--mc-error);font-weight:700}
.mc-ventana .mc-aviso:empty{display:none}
.mc-ventana .mc-aviso[data-tipo=ok]{color:#2fae61}
.mc-botones{display:flex;justify-content:flex-end;gap:9px;margin-top:18px}
.mc-botones button{min-height:42px;padding:0 18px;border:1px solid var(--mc-borde);border-radius:12px;background:transparent;color:var(--mc-texto);font-family:inherit;font-size:13.5px;font-weight:800;line-height:1;cursor:pointer}
.mc-botones .mc-si{border-color:#ffd100;background:#ffd100;color:#111}
.mc-botones button:disabled{opacity:.6;cursor:wait}
@media print{.mc-ventana{display:none}}
${ESTILO_PERFIL}`;

const recordar = () => { try { return sessionStorage.getItem('cambiar-clave') === '1'; } catch { return false; } };
const olvidar = () => { try { sessionStorage.removeItem('cambiar-clave'); } catch { /* Sin almacenamiento. */ } };

let ventana: HTMLDialogElement | null = null;
function crearVentana(): HTMLDialogElement {
  const v = document.createElement('dialog');
  v.className = 'mc-ventana';
  v.setAttribute('aria-labelledby', 'mcTitulo');
  v.innerHTML = `<form novalidate>
<h2 id="mcTitulo">Cambiar contraseña</h2>
<p id="mcTexto"></p>
<input id="mcUsuario" name="username" type="text" autocomplete="username" hidden>
<label for="mcActual">Contraseña actual</label><input id="mcActual" type="password" autocomplete="current-password" required>
<label for="mcNueva">Contraseña nueva</label><input id="mcNueva" type="password" autocomplete="new-password" required aria-describedby="mcReglas">
<label for="mcRepite">Repite la contraseña nueva</label><input id="mcRepite" type="password" autocomplete="new-password" required>
<label class="mc-ver"><input id="mcVer" type="checkbox">Mostrar lo que escribo</label>
<p id="mcReglas">Mínimo 8 caracteres, con letras y números. ${AVISO_CLAVE}</p>
<p id="mcAviso" class="mc-aviso" role="alert"></p>
<div class="mc-botones"><button type="button" id="mcNo">Cancelar</button><button type="submit" class="mc-si" id="mcSi">Guardar</button></div>
</form>`;
  document.body.append(v);
  const uno = <T extends HTMLElement>(id: string) => v.querySelector<T>('#' + id)!;
  const actual = uno<HTMLInputElement>('mcActual'), nueva = uno<HTMLInputElement>('mcNueva'), repite = uno<HTMLInputElement>('mcRepite');
  const ver = uno<HTMLInputElement>('mcVer'), aviso = uno('mcAviso'), si = uno<HTMLButtonElement>('mcSi'), no = uno<HTMLButtonElement>('mcNo');
  const decir = (texto: string, ok = false) => { aviso.textContent = texto; aviso.dataset.tipo = ok ? 'ok' : 'error'; };
  const mostrar = () => { for (const c of [actual, nueva, repite]) c.type = ver.checked ? 'text' : 'password'; };
  ver.addEventListener('change', mostrar);
  for (const c of [actual, nueva, repite]) c.addEventListener('input', () => decir(''));
  no.addEventListener('click', () => v.close());
  v.addEventListener('close', () => {
    // Nada de lo escrito se queda en la página.
    v.querySelector('form')!.reset();
    mostrar();
    decir('');
    si.hidden = false;
  });
  v.querySelector('form')!.addEventListener('submit', async e => {
    e.preventDefault();
    if (si.hidden) { v.close(); return; }
    const problema = !actual.value ? ['Escribe tu contraseña actual.', actual] as const
      : errorClave(nueva.value, uno<HTMLInputElement>('mcUsuario').value) ? [errorClave(nueva.value, uno<HTMLInputElement>('mcUsuario').value)!, nueva] as const
        : nueva.value === actual.value ? ['La nueva contraseña debe ser distinta a la actual.', nueva] as const
          : nueva.value !== repite.value ? ['Las contraseñas no coinciden.', repite] as const : null;
    if (problema) { decir(problema[0]); problema[1].focus(); return; }
    si.disabled = true;
    si.textContent = 'Guardando…';
    try {
      const r = await fetch('/api/clave', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ actual: actual.value, nueva: nueva.value }) });
      if (r.status === 401) { location.replace('/'); return; }
      const datos: { error?: string; mensaje?: string; code?: string } = await r.json().catch(() => ({}));
      if (r.ok) {
        for (const c of [actual, nueva, repite]) c.value = '';
        decir(datos.mensaje ?? 'Contraseña cambiada.', true);
        si.hidden = true;
        no.textContent = 'Cerrar';
        no.focus();
      } else { decir(datos.error ?? 'No se pudo cambiar la contraseña.'); (datos.code === 'ACTUAL' ? actual : nueva).focus(); }
    } catch { decir('No hay conexión con el servidor. Revisa tu red e inténtalo de nuevo.'); }
    si.disabled = false;
    si.textContent = 'Guardar';
  });
  return v;
}

function abrir(yo: { usuario?: string; nombre: string }, primeraVez: boolean) {
  ventana ??= crearVentana();
  if (ventana.open) return;
  const uno = (id: string) => ventana!.querySelector<HTMLElement>('#' + id)!;
  uno('mcTitulo').textContent = primeraVez ? 'Cambia tu contraseña' : 'Cambiar contraseña';
  const quien = document.createElement('span');
  quien.className = 'mc-quien';
  quien.textContent = yo.usuario ? `${yo.nombre} (${yo.usuario})` : yo.nombre;
  uno('mcTexto').replaceChildren(quien, primeraVez ? '. Entraste con la contraseña que te asignaron: pon una tuya. Si la dejas para después, toca tu nombre y luego «Cambiar contraseña».' : '');
  (uno('mcUsuario') as HTMLInputElement).value = yo.usuario ?? '';
  uno('mcNo').textContent = primeraVez ? 'Ahora no' : 'Cancelar';
  ventana.showModal();
  uno('mcActual').focus();
}

/** Vuelve botón el nombre del encabezado y le pone la foto. "yo" es lo que respondió /api/me. */
export function activarMiCuenta(yo: { id?: string; usuario?: string; nombre: string; foto?: string | null }) {
  const texto = document.getElementById('userName');
  const caja = texto?.closest<HTMLElement>('.pv-user, .account-user') ?? texto?.parentElement;
  if (!caja || caja.classList.contains('mc-usuario')) return;
  const estilo = document.createElement('style');
  estilo.textContent = ESTILO;
  document.head.append(estilo);
  caja.classList.add('mc-usuario');
  caja.setAttribute('role', 'button');
  caja.tabIndex = 0;
  caja.title = 'Mi perfil';
  caja.setAttribute('aria-haspopup', 'dialog');
  const foto = new Image();
  foto.className = 'mc-foto';
  foto.alt = '';
  // Si la foto no carga, queda el ícono de siempre.
  foto.addEventListener('error', () => { foto.remove(); caja.classList.remove('mc-con-foto'); });
  const pintar = () => {
    texto!.textContent = yo.nombre;
    caja.setAttribute('aria-label', `${yo.nombre}: mi perfil`);
    caja.classList.toggle('mc-con-foto', !!(yo.id && yo.foto));
    if (yo.id && yo.foto) { foto.src = urlFoto(yo.id, yo.foto); caja.prepend(foto); } else foto.remove();
  };
  pintar();
  document.addEventListener(EVENTO_PERFIL, e => { yo = { ...yo, ...(e as CustomEvent<CambioPerfil>).detail }; pintar(); });
  const perfil = () => void abrirPerfil(() => abrir(yo, false), problema => { caja.title = problema; abrir(yo, false); });
  caja.addEventListener('click', perfil);
  caja.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); perfil(); } });
  // (No en el chat pequeño de WALL-E, que carga su propia página dentro de esta.)
  if (window.top === window && recordar()) { olvidar(); abrir(yo, true); }
}

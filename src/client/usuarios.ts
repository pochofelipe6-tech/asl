// Panel de usuarios (solo administradores): aprobar registros, asignar roles, desactivar y ver o restablecer contraseñas.
// Los datos y las reglas están en el servidor (src/server/usuarios.ts); aquí solo se muestran y se piden los cambios.
import { porId } from './dom';
import { DETALLE_ROL, NOMBRE_ESTADO, NOMBRE_ROL, ROLES, type Estado, type Rol, type UsuarioPanel } from '../shared/usuarios';

type Filtro = Estado | 'todos';
const TITULOS: Record<Filtro, string> = {
  pendiente: 'Pendientes de aprobación', activo: 'Usuarios activos', inactivo: 'Usuarios desactivados', rechazado: 'Registros rechazados', todos: 'Todos los usuarios',
};

const cuerpo = porId<HTMLTableSectionElement>('usCuerpo');
const buscar = porId<HTMLInputElement>('usBuscar');
const mensaje = porId('usMensaje');
const vacio = porId('usVacio');
let usuarios: UsuarioPanel[] = [];
let filtro: Filtro = 'pendiente';
let miId = '';
/** Contraseñas que se están mostrando (se piden una por una al tocar «Ver» y se olvidan al ocultarlas). */
const vistas = new Map<string, string>();
let cargado = false;

function crear<K extends keyof HTMLElementTagNameMap>(etiqueta: K, clase?: string, texto?: string): HTMLElementTagNameMap[K] {
  const el = document.createElement(etiqueta);
  if (clase) el.className = clase;
  if (texto !== undefined) el.textContent = texto;
  return el;
}
const formatoMomento = new Intl.DateTimeFormat('es-CO', { day: '2-digit', month: '2-digit', year: 'numeric', hour: 'numeric', minute: '2-digit', timeZone: 'America/Bogota' });
const momento = (v: string | null) => (v ? formatoMomento.format(new Date(v)).replace(/(\d+:\d+)\s+([ap])\.\s*m\./, '$1\u00a0$2.\u00a0m.') : '—');

let ocultarMensaje = 0;
function avisar(texto: string, tipo: 'ok' | 'error' = 'ok') {
  mensaje.textContent = texto;
  mensaje.dataset.tipo = tipo;
  mensaje.hidden = false;
  clearTimeout(ocultarMensaje);
  ocultarMensaje = window.setTimeout(() => { mensaje.hidden = true; }, tipo === 'ok' ? 6000 : 9000);
}

// ---------- Ventana de confirmación ----------
const dialogo = porId<HTMLDialogElement>('usDialogo');
const temporalCaja = porId('usTemporal');
const temporalClave = porId('usTemporalClave');
function confirmar(titulo: string, texto: string, si = 'Confirmar', peligro = false): Promise<boolean> {
  porId('usDialogoTitulo').textContent = titulo;
  porId('usDialogoTexto').textContent = texto;
  temporalCaja.hidden = true;
  const botonSi = porId<HTMLButtonElement>('usDialogoSi');
  botonSi.textContent = si;
  botonSi.classList.toggle('us-peligro', peligro);
  porId('usDialogoNo').hidden = false;
  dialogo.returnValue = '';
  dialogo.showModal();
  return new Promise(resolver => dialogo.addEventListener('close', () => resolver(dialogo.returnValue === 'si'), { once: true }));
}
function mostrarTemporal(nombre: string, clave: string) {
  porId('usDialogoTitulo').textContent = 'Contraseña temporal';
  porId('usDialogoTexto').textContent = `Entrégasela a ${nombre}. Al entrar con su usuario y esta contraseña, la app le pide cambiarla.`;
  temporalClave.textContent = clave;
  temporalCaja.hidden = false;
  const botonSi = porId<HTMLButtonElement>('usDialogoSi');
  botonSi.textContent = 'Listo';
  botonSi.classList.remove('us-peligro');
  porId('usDialogoNo').hidden = true;
  dialogo.showModal();
}
porId('usCopiar').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(temporalClave.textContent ?? '');
    porId('usCopiar').textContent = 'Copiada';
  } catch {
    getSelection()?.selectAllChildren(temporalClave);
  }
});
dialogo.addEventListener('close', () => { porId('usCopiar').textContent = 'Copiar'; });

// ---------- Datos ----------
async function cargar() {
  const boton = porId<HTMLButtonElement>('usActualizar');
  boton.disabled = true;
  try {
    const [yo, lista] = await Promise.all([fetch('/api/me'), fetch('/api/usuarios')]);
    if (yo.status === 401 || lista.status === 401) { location.replace('/'); return; }
    if (lista.status === 403) { location.replace('/modulos'); return; }
    const datos = await lista.json().catch(() => ({}));
    if (!lista.ok) throw new Error(datos.error || 'No se pudieron consultar los usuarios.');
    miId = String((await yo.json().catch(() => ({}))).id ?? '');
    usuarios = datos.usuarios ?? [];
    vistas.clear();
    // La primera vez se abren los pendientes si hay; si no, los activos.
    if (!cargado) filtro = usuarios.some(u => u.estado === 'pendiente') ? 'pendiente' : 'activo';
    cargado = true;
    pintar();
  } catch (error) {
    avisar(error instanceof TypeError ? 'No hay conexión con el servidor. Revisa tu red.' : (error as Error).message, 'error');
  } finally {
    boton.disabled = false;
  }
}

async function cambiar(u: UsuarioPanel, accion: string, rol?: Rol) {
  try {
    const respuesta = await fetch(`/api/usuarios/${encodeURIComponent(u.id)}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ accion, ...(rol ? { rol } : {}) }),
    });
    if (respuesta.status === 401) { location.replace('/'); return; }
    const datos = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok) { avisar(datos.error || 'No se pudo guardar el cambio.', 'error'); pintar(); return; }
    vistas.delete(u.id);
    const i = usuarios.findIndex(x => x.id === u.id);
    if (datos.usuario) usuarios[i] = datos.usuario; else usuarios.splice(i, 1);
    const hecho: Record<string, string> = {
      aprobar: `${u.nombre} quedó aprobado como ${NOMBRE_ROL[rol ?? 'usuario']}. Ya puede entrar con su usuario.`,
      rechazar: `Se rechazó el registro de ${u.nombre}.`,
      desactivar: `${u.nombre} quedó desactivado: ya no puede entrar.`,
      activar: `${u.nombre} puede volver a entrar.`,
      rol: `${u.nombre} ahora es ${NOMBRE_ROL[rol ?? 'usuario']}.`,
      eliminar: `Se borró el registro de ${u.nombre}; ese usuario queda libre.`,
      restablecer: `Se restableció la contraseña de ${u.nombre}.`,
    };
    avisar(hecho[accion] ?? 'Cambio guardado.');
    pintar();
    if (accion === 'restablecer' && datos.temporal) mostrarTemporal(u.nombre, datos.temporal);
  } catch {
    avisar('No hay conexión con el servidor. Revisa tu red e inténtalo de nuevo.', 'error');
  }
}

/** Muestra u oculta la contraseña de una cuenta. */
async function verClave(u: UsuarioPanel) {
  if (vistas.delete(u.id)) { pintar(); return; }
  try {
    const respuesta = await fetch(`/api/usuarios/${encodeURIComponent(u.id)}/clave`);
    if (respuesta.status === 401) { location.replace('/'); return; }
    const datos: { clave?: string; error?: string } = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok || typeof datos.clave !== 'string') { avisar(datos.error || 'No se pudo consultar la contraseña.', 'error'); return; }
    vistas.set(u.id, datos.clave);
    pintar();
    cuerpo.querySelector<HTMLButtonElement>(`[data-ver="${u.id}"]`)?.focus();
  } catch {
    avisar('No hay conexión con el servidor. Revisa tu red e inténtalo de nuevo.', 'error');
  }
}

// ---------- Pintar ----------
function selectorRol(u: UsuarioPanel, alCambiar?: (rol: Rol) => void): HTMLSelectElement {
  const select = crear('select', 'us-rol');
  select.setAttribute('aria-label', `Rol de ${u.nombre}`);
  for (const r of ROLES) {
    const opcion = new Option(NOMBRE_ROL[r], r, false, r === u.rol);
    opcion.title = DETALLE_ROL[r];
    select.append(opcion);
  }
  if (alCambiar) select.addEventListener('change', () => alCambiar(select.value as Rol));
  return select;
}
// Íconos de las acciones (trazos de 24 × 24).
const ICONOS = {
  restablecer: '<path d="M20 12a8 8 0 1 1-2.4-5.7"/><path d="M20 4.5v4h-4"/>',
  desactivar: '<circle class="us-ico-lleno" cx="12" cy="12" r="9"/><path class="us-ico-marca" d="M8 12h8"/>',
  activar: '<circle cx="12" cy="12" r="9"/><path d="m8 12.4 2.8 2.8L16.2 9.6"/>',
  aprobar: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  rechazar: '<path d="M6.5 6.5l11 11M17.5 6.5l-11 11"/>',
  borrar: '<path d="M4.5 7h15M9.5 7V4.8h5V7M6.5 7l1 13h9l1-13"/>',
  ver: '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="3"/>',
  ocultar: '<path d="M4 4l16 16M9.9 5.8A9.6 9.6 0 0 1 12 5.5c6 0 9.5 6.5 9.5 6.5a16 16 0 0 1-3 3.7M6.3 7.6A15.7 15.7 0 0 0 2.5 12S6 18.5 12 18.5a9.5 9.5 0 0 0 4.2-1M9.9 9.9a3 3 0 0 0 4.2 4.2"/>',
  tuCuenta: '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="3"/>',
} as const;
function icono(trazos: string, clase = 'us-ico'): SVGSVGElement {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('class', clase);
  svg.setAttribute('aria-hidden', 'true');
  svg.innerHTML = trazos;
  return svg;
}
function boton(texto: string, clase: string, accion: () => void, ico?: keyof typeof ICONOS): HTMLButtonElement {
  const b = crear('button', clase);
  b.type = 'button';
  if (ico) b.append(icono(ICONOS[ico]));
  b.append(crear('span', undefined, texto));
  b.addEventListener('click', accion);
  return b;
}

function accionesDe(u: UsuarioPanel, esYo: boolean): { rol: Node; acciones: Node[] } {
  if (u.estado === 'pendiente' || u.estado === 'rechazado') {
    const rol = selectorRol({ ...u, rol: 'usuario' });
    const acciones = [boton('Aprobar', 'aa-boton us-accion', () => void cambiar(u, 'aprobar', rol.value as Rol), 'aprobar')];
    if (u.estado === 'pendiente') acciones.push(boton('Rechazar', 'aa-boton-sec us-accion us-peligro-sec', async () => {
      if (await confirmar('Rechazar registro', `${u.nombre} (${u.usuario ?? 'sin usuario'}) no podrá entrar. Después puedes aprobarlo o borrar el registro.`, 'Rechazar', true)) void cambiar(u, 'rechazar');
    }, 'rechazar'));
    else acciones.push(boton('Borrar registro', 'aa-boton-sec us-accion us-peligro-sec', async () => {
      if (await confirmar('Borrar registro', `Se borra el registro de ${u.nombre}. Ese usuario queda libre.`, 'Borrar', true)) void cambiar(u, 'eliminar');
    }, 'borrar'));
    return { rol, acciones };
  }
  if (esYo) {
    // Tu propio rol se ve como los demás, pero no se puede cambiar (así nunca te quitas el acceso de administrador).
    const rol = selectorRol(u);
    rol.disabled = true;
    rol.title = 'No puedes cambiar tu propio rol';
    const tu = crear('span', 'us-tu');
    tu.append(icono(ICONOS.tuCuenta), crear('span', undefined, 'Esta es tu cuenta'));
    return { rol, acciones: [tu] };
  }
  const rol = selectorRol(u, async nuevo => {
    if (await confirmar('Cambiar rol', `${u.nombre} pasará a ser ${NOMBRE_ROL[nuevo]}. ${DETALLE_ROL[nuevo]}`, 'Cambiar rol')) void cambiar(u, 'rol', nuevo);
    else pintar();
  });
  const acciones = [boton('Restablecer contraseña', 'aa-boton-sec us-accion', async () => {
    if (await confirmar('Restablecer contraseña', `Se creará una contraseña temporal para ${u.nombre}. La actual dejará de funcionar.`, 'Restablecer')) void cambiar(u, 'restablecer');
  }, 'restablecer')];
  acciones.push(u.estado === 'activo'
    ? boton('Desactivar', 'aa-boton-sec us-accion us-peligro-sec', async () => {
      if (await confirmar('Desactivar usuario', `${u.nombre} no podrá entrar y su sesión abierta se cerrará en menos de un minuto. Puedes volver a activarlo cuando quieras.`, 'Desactivar', true)) void cambiar(u, 'desactivar');
    }, 'desactivar')
    : boton('Activar', 'aa-boton us-accion', () => void cambiar(u, 'activar'), 'activar'));
  return { rol, acciones };
}

/** Celda de la contraseña: tapada, con el botón para verla. Las de antes de guardar la copia no se pueden mostrar. */
function celdaClave(u: UsuarioPanel): HTMLTableCellElement {
  const td = crear('td', 'us-clave');
  if (!u.con_clave) {
    const nada = crear('span', 'us-sin-clave', 'La puso antes');
    nada.title = 'La puso antes de este cambio y no quedó guardada. Se verá cuando la cambie o se la restablezcas.';
    td.append(nada);
    return td;
  }
  const vista = vistas.get(u.id);
  const ver = crear('button', 'us-ver');
  ver.type = 'button';
  ver.dataset.ver = u.id;
  ver.title = vista === undefined ? 'Ver la contraseña' : 'Ocultar la contraseña';
  ver.setAttribute('aria-label', `${ver.title} de ${u.nombre}`);
  ver.append(icono(ICONOS[vista === undefined ? 'ver' : 'ocultar']));
  ver.addEventListener('click', () => void verClave(u));
  const texto = crear('code', vista === undefined ? 'us-tapada' : undefined, vista ?? '••••••••');
  if (vista === undefined) texto.setAttribute('aria-hidden', 'true');
  td.append(texto, ver);
  return td;
}

function pintar() {
  const cuentas = { pendiente: 0, activo: 0, inactivo: 0, rechazado: 0 } as Record<Estado, number>;
  for (const u of usuarios) cuentas[u.estado]++;
  for (const e of ['pendiente', 'activo', 'inactivo', 'rechazado'] as const) {
    porId(`usCuenta${e[0].toUpperCase()}${e.slice(1)}`).textContent = String(cuentas[e]);
  }
  porId('usCuentaPendiente').classList.toggle('us-cuenta-alerta', cuentas.pendiente > 0);
  for (const b of document.querySelectorAll<HTMLButtonElement>('.us-pestanas [data-estado]')) b.setAttribute('aria-pressed', String(b.dataset.estado === filtro));

  const texto = buscar.value.trim().toLocaleLowerCase('es').normalize('NFD').replace(/\p{M}/gu, '');
  const visibles = usuarios.filter(u => (filtro === 'todos' || u.estado === filtro)
    && (!texto || u.nombre.toLocaleLowerCase('es').normalize('NFD').replace(/\p{M}/gu, '').includes(texto) || (u.usuario ?? '').toLowerCase().includes(texto)));
  porId('usTitulo').textContent = TITULOS[filtro];
  porId('usSub').textContent = `${visibles.length} de ${usuarios.length} ${usuarios.length === 1 ? 'usuario' : 'usuarios'}`;

  cuerpo.replaceChildren(...visibles.map(u => {
    const esYo = u.id === miId;
    const tr = crear('tr');
    const nombre = crear('td', 'us-nombre');
    const avatar = crear('span', `us-avatar${esYo ? ' us-avatar-yo' : ''}`);
    avatar.append(icono('<circle cx="12" cy="8.2" r="4"/><path d="M4.5 20.5c.4-4.1 3.6-6.6 7.5-6.6s7.1 2.5 7.5 6.6z"/>', 'us-avatar-ico'));
    const datos = crear('span', 'us-nombre-datos');
    datos.append(crear('b', undefined, u.nombre));
    if (u.aprobado_por) datos.append(crear('small', undefined, `Aprobado por ${u.aprobado_por}`));
    if (u.clave_inicial) datos.append(crear('small', 'us-nota', 'Contraseña sin cambiar'));
    else if (u.debe_cambiar) datos.append(crear('small', 'us-nota', 'Con contraseña temporal'));
    nombre.append(avatar, datos);
    const estado = crear('td');
    estado.append(crear('span', `us-estado us-estado-${u.estado}`, NOMBRE_ESTADO[u.estado]));
    const { rol, acciones } = accionesDe(u, esYo);
    const celdaRol = crear('td');
    celdaRol.append(rol);
    const celdaAcciones = crear('td', 'us-acciones');
    celdaAcciones.append(...acciones);
    tr.append(crear('td', 'us-usuario', u.usuario ?? '—'), nombre, celdaClave(u), estado, celdaRol, crear('td', 'us-fecha', momento(u.creado_en)), crear('td', 'us-fecha', momento(u.ultimo_ingreso)), celdaAcciones);
    return tr;
  }));
  vacio.hidden = visibles.length > 0;
  vacio.textContent = texto ? 'Nadie coincide con la búsqueda.'
    : filtro === 'pendiente' ? 'No hay registros pendientes. Cuando alguien se registre, aparecerá aquí para que lo apruebes.'
      : 'No hay usuarios en esta lista.';
}

for (const b of document.querySelectorAll<HTMLButtonElement>('.us-pestanas [data-estado]')) {
  b.addEventListener('click', () => { filtro = b.dataset.estado as Filtro; pintar(); });
}
buscar.addEventListener('input', () => pintar());
porId('usActualizar').addEventListener('click', () => void cargar());
void cargar();

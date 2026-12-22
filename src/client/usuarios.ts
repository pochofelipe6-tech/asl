// Panel de usuarios (solo administradores). Todos consultan las cuentas, sus contraseñas y el historial de cada una (el
// botón del reloj); solo el administrador principal ve los botones para aprobar, cambiar el rol, restablecer, editar o
// eliminar (el servidor lo exige igual).
// Los datos y las reglas están en el servidor (src/server/usuarios.ts); aquí solo se muestran y se piden los cambios.
import { ponerAvatar } from './avatar';
import { porId } from './dom';
import { abrirHistorial } from './usuarios-historial';
import { EVENTO_PERFIL, type CambioPerfil } from './mi-perfil';
import { DETALLE_ROL, NOMBRE_ESTADO, NOMBRE_ROL, ROLES, errorNombre, errorUsuario, esPrincipal, normalizarNombre, normalizarUsuario, type Estado, type Rol, type UsuarioPanel } from '../shared/usuarios';

type Filtro = Estado | 'todos';
const TITULOS: Record<Filtro, string> = {
  pendiente: 'Pendientes de aprobación', activo: 'Usuarios activos', inactivo: 'Usuarios inactivos', rechazado: 'Registros rechazados', todos: 'Todos los usuarios',
};

const cuerpo = porId<HTMLTableSectionElement>('usCuerpo');
const buscar = porId<HTMLInputElement>('usBuscar');
const mensaje = porId('usMensaje');
const vacio = porId('usVacio');
let usuarios: UsuarioPanel[] = [];
let filtro: Filtro = 'todos';
/** Cuántas cuentas se ven por página, y en cuál se está (desde 1). */
const POR_PAGINA = 5;
let pagina = 1;
let miId = '';
/** Si esta cuenta puede hacer cambios (solo el administrador principal). */
let puedeCambiar = false;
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
/** Fecha y hora por separado: «21/12/2026,» y «3:06 p. m.». */
function momento(v: string | null): [string, string] {
  if (!v) return ['—', ''];
  const [dia, hora = ''] = formatoMomento.format(new Date(v)).split(/,\s*/);
  return [dia + ',', hora.replace(/\s/g, '\u00a0')];
}
const formatoDia = new Intl.DateTimeFormat('es-CO', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'America/Bogota' });
/** «21 dic. 2026» */
function diaCorto(v: string): string {
  const p = Object.fromEntries(formatoDia.formatToParts(new Date(v)).map(x => [x.type, x.value]));
  return `${p.day} ${p.month.replace('.', '')}. ${p.year}`;
}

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
    puedeCambiar = datos.puedeCambiar === true;
    document.body.classList.toggle('us-solo-ver', !puedeCambiar);
    vistas.clear();
    // La primera vez se abren los pendientes si hay; si no, todos.
    if (!cargado) filtro = puedeCambiar && usuarios.some(u => u.estado === 'pendiente') ? 'pendiente' : 'todos';
    cargado = true;
    pintar();
  } catch (error) {
    avisar(error instanceof TypeError ? 'No hay conexión con el servidor. Revisa tu red.' : (error as Error).message, 'error');
  } finally {
    boton.disabled = false;
  }
}

interface Datos { nombre?: string; usuario?: string; rol?: Rol; estado?: Estado }
/** Pide el cambio al servidor. Devuelve el problema (o null si se guardó); si no se da "alFallar", lo avisa en la página. */
async function cambiar(u: UsuarioPanel, accion: string, extra: Datos = {}, alFallar = (texto: string) => { avisar(texto, 'error'); pintar(); }): Promise<boolean> {
  const { rol } = extra;
  try {
    const respuesta = await fetch(`/api/usuarios/${encodeURIComponent(u.id)}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ accion, ...extra }),
    });
    if (respuesta.status === 401) { location.replace('/'); return false; }
    const datos = await respuesta.json().catch(() => ({}));
    if (!respuesta.ok) { alFallar(datos.error || 'No se pudo guardar el cambio.'); return false; }
    vistas.delete(u.id);
    const i = usuarios.findIndex(x => x.id === u.id);
    if (datos.usuario) usuarios[i] = { ...datos.usuario, foto: u.foto }; else usuarios.splice(i, 1);
    const hecho: Record<string, string> = {
      aprobar: `${u.nombre} quedó aprobado como ${NOMBRE_ROL[rol ?? 'usuario']}. Ya puede entrar con su usuario.`,
      rechazar: `Se rechazó el registro de ${u.nombre}.`,
      editar: extra.estado === u.estado ? `Se guardaron los datos de ${extra.nombre}.`
        : extra.estado === 'inactivo' ? `${extra.nombre} quedó inactivo: ya no puede entrar.` : `${extra.nombre} quedó activo: puede volver a entrar.`,
      rol: `${u.nombre} ahora es ${NOMBRE_ROL[rol ?? 'usuario']}.`,
      eliminar: `Se eliminó la cuenta de ${u.nombre}; ese usuario queda libre.`,
      restablecer: `Se restableció la contraseña de ${u.nombre}.`,
    };
    avisar(hecho[accion] ?? 'Cambio guardado.');
    pintar();
    if (accion === 'restablecer' && datos.temporal) mostrarTemporal(u.nombre, datos.temporal);
    return true;
  } catch {
    alFallar('No hay conexión con el servidor. Revisa tu red e inténtalo de nuevo.');
    return false;
  }
}

// ---------- Editar una cuenta ----------
const editor = porId<HTMLDialogElement>('usEditar');
const campo = { nombre: porId<HTMLInputElement>('usEditarNombre'), usuario: porId<HTMLInputElement>('usEditarUsuario'), rol: porId<HTMLSelectElement>('usEditarRol'), estado: porId<HTMLSelectElement>('usEditarEstado') };
campo.rol.append(...ROLES.map(r => new Option(NOMBRE_ROL[r], r)));
let editando: UsuarioPanel | null = null;
const avisoEditor = (texto: string) => { porId('usEditarAviso').textContent = texto; };
function editar(u: UsuarioPanel) {
  editando = u;
  ponerAvatar(porId('usEditarAvatar'), u.id, u.foto);
  porId('usEditarQuien').textContent = u.nombre;
  campo.nombre.value = u.nombre;
  campo.usuario.value = u.usuario ?? '';
  campo.rol.value = u.rol;
  campo.estado.value = u.estado;
  avisoEditor('');
  editor.showModal();
}
porId('usEditarNo').addEventListener('click', () => editor.close());
porId<HTMLFormElement>('usEditarForma').addEventListener('submit', async e => {
  e.preventDefault();
  if (!editando) return;
  const nombre = normalizarNombre(campo.nombre.value), usuario = normalizarUsuario(campo.usuario.value);
  const problema = errorNombre(nombre) ?? errorUsuario(usuario);
  if (problema) { avisoEditor(problema); return; }
  const guardar = porId<HTMLButtonElement>('usEditarSi');
  guardar.disabled = true;
  if (await cambiar(editando, 'editar', { nombre, usuario, rol: campo.rol.value as Rol, estado: campo.estado.value as Estado }, avisoEditor)) editor.close();
  guardar.disabled = false;
});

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
  historial: '<path d="M3.5 12a8.5 8.5 0 1 0 2.6-6.1"/><path d="M3.5 4.5v4h4"/><path d="M12 7.5V12l3 2"/>',
  editar: '<path class="us-ico-lleno" d="M3.5 20.5l1-4.6L15.4 5l3.6 3.6L8.1 19.5zM16.7 3.7l.9-.9a1.7 1.7 0 0 1 2.4 0l1.2 1.2a1.7 1.7 0 0 1 0 2.4l-.9.9z"/>',
  eliminar: '<path d="M4.5 6.5h15M9 6.5V4h6v2.5M6.5 6.5l.9 13.5h9.2l.9-13.5M10 10.5v6M14 10.5v6"/>',
  aprobar: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  rechazar: '<path d="M6.5 6.5l11 11M17.5 6.5l-11 11"/>',
  ver: '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="3"/>',
  ocultar: '<path d="M4 4l16 16M9.9 5.8A9.6 9.6 0 0 1 12 5.5c6 0 9.5 6.5 9.5 6.5a16 16 0 0 1-3 3.7M6.3 7.6A15.7 15.7 0 0 0 2.5 12S6 18.5 12 18.5a9.5 9.5 0 0 0 4.2-1M9.9 9.9a3 3 0 0 0 4.2 4.2"/>',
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

/** Botón de solo ícono; "texto" sale al pasar el mouse y lo dicen los lectores de pantalla. */
function botonIcono(texto: string, clase: string, ico: keyof typeof ICONOS, accion: () => void): HTMLButtonElement {
  const b = crear('button', `us-icono ${clase}`);
  b.type = 'button';
  b.title = texto;
  b.setAttribute('aria-label', texto);
  b.append(icono(ICONOS[ico]));
  b.addEventListener('click', accion);
  return b;
}
async function eliminar(u: UsuarioPanel) {
  const pendiente = u.estado === 'pendiente' || u.estado === 'rechazado';
  const texto = pendiente ? `Se borra el registro de ${u.nombre} y ese usuario queda libre.`
    : `La cuenta de ${u.nombre} (${u.usuario ?? 'sin usuario'}) se elimina para siempre y ya no podrá entrar. Si solo quieres quitarle el acceso por un tiempo, usa el lápiz y déjala inactiva.`;
  if (await confirmar(pendiente ? 'Borrar registro' : 'Eliminar usuario', texto, pendiente ? 'Borrar' : 'Eliminar', true)) void cambiar(u, 'eliminar');
}

function accionesDe(u: UsuarioPanel, esYo: boolean): { rol: Node; acciones: Node[] } {
  if (u.estado === 'pendiente' || u.estado === 'rechazado') {
    const rol = selectorRol({ ...u, rol: 'usuario' });
    const acciones: Node[] = [boton('Aprobar', 'us-aprobar', () => void cambiar(u, 'aprobar', { rol: rol.value as Rol }), 'aprobar')];
    if (u.estado === 'pendiente') acciones.push(botonIcono(`Rechazar a ${u.nombre}`, 'us-i-gris', 'rechazar', async () => {
      if (await confirmar('Rechazar registro', `${u.nombre} (${u.usuario ?? 'sin usuario'}) no podrá entrar. Después puedes aprobarlo o borrar el registro.`, 'Rechazar', true)) void cambiar(u, 'rechazar');
    }));
    else acciones.push(botonIcono(`Borrar el registro de ${u.nombre}`, 'us-i-rojo', 'eliminar', () => void eliminar(u)));
    return { rol, acciones };
  }
  const rol = selectorRol(u, async nuevo => {
    if (await confirmar('Cambiar rol', `${u.nombre} pasará a ser ${NOMBRE_ROL[nuevo]}. ${DETALLE_ROL[nuevo]}`, 'Cambiar rol')) void cambiar(u, 'rol', { rol: nuevo });
    else pintar();
  });
  const restablecer = botonIcono(`Restablecer la contraseña de ${u.nombre}`, 'us-i-gris', 'restablecer', async () => {
    if (await confirmar('Restablecer contraseña', `Se creará una contraseña temporal para ${u.nombre}. La actual dejará de funcionar.`, 'Restablecer')) void cambiar(u, 'restablecer');
  });
  // El lápiz de tu propia cuenta abre tu perfil (lo mismo que tocar tu nombre arriba).
  const lapiz = botonIcono(esYo ? 'Editar mi perfil' : `Editar a ${u.nombre}`, 'us-i-amarillo', 'editar', () => {
    if (esYo) document.querySelector<HTMLElement>('.mc-usuario')?.click(); else editar(u);
  });
  const caneca = botonIcono(`Eliminar a ${u.nombre}`, 'us-i-rojo', 'eliminar', () => void eliminar(u));
  if (esYo) {
    // Tu propia cuenta no se restablece, no se elimina ni cambia de rol desde aquí: así nunca te quedas sin acceso.
    rol.disabled = restablecer.disabled = caneca.disabled = true;
    rol.title = 'No puedes cambiar tu propio rol';
    restablecer.title = 'Tu contraseña se cambia en tu perfil';
    caneca.title = 'No puedes eliminar tu propia cuenta';
  }
  return { rol, acciones: [botonHistorial(u), restablecer, lapiz, caneca] };
}
/** El reloj: lo que ha hecho esa cuenta en la app (lo ve cualquier administrador). */
const botonHistorial = (u: UsuarioPanel) => botonIcono(`Ver lo que ha hecho ${u.nombre} en la app`, 'us-i-azul', 'historial', () => abrirHistorial(u));

/** Celda de la contraseña: tapada, con el botón para verla. Las de antes de guardar la copia no se pueden mostrar. */
function celdaClave(u: UsuarioPanel): HTMLTableCellElement {
  const td = crear('td', 'us-clave');
  const caja = crear('span', 'us-clave-caja');
  td.append(caja);
  if (!puedeCambiar && esPrincipal(u.usuario)) {
    caja.append(crear('span', 'us-sin-clave', 'Privada'));
    return td;
  }
  if (!u.con_clave) {
    const nada = crear('span', 'us-sin-clave', 'La puso antes');
    nada.title = 'La puso antes de este cambio y no quedó guardada. Se verá cuando la cambie o se la restablezcas.';
    caja.append(nada);
    return td;
  }
  if (u.clave_inicial) td.title = 'Todavía usa la contraseña que se le asignó';
  else if (u.debe_cambiar) td.title = 'Tiene una contraseña temporal';
  const vista = vistas.get(u.id);
  const ver = crear('button', 'us-ver');
  ver.type = 'button';
  ver.dataset.ver = u.id;
  ver.title = vista === undefined ? 'Ver la contraseña' : 'Ocultar la contraseña';
  ver.setAttribute('aria-label', `${ver.title} de ${u.nombre}`);
  ver.append(icono(ICONOS[vista === undefined ? 'ver' : 'ocultar']));
  ver.addEventListener('click', () => void verClave(u));
  const texto = crear('span', vista === undefined ? 'us-tapada' : 'us-destapada', vista ?? '••••••••');
  if (vista === undefined) texto.setAttribute('aria-hidden', 'true');
  caja.append(texto, ver);
  return td;
}

function celdaFecha(v: string | null): HTMLTableCellElement {
  const [dia, hora] = momento(v);
  const td = crear('td', 'us-fecha');
  td.append(crear('span', undefined, dia));
  if (hora) td.append(' ', crear('span', undefined, hora));
  return td;
}

function fila(u: UsuarioPanel): HTMLTableRowElement {
  const esYo = u.id === miId;
  const tr = crear('tr');
  const nombre = crear('td', 'us-nombre');
  const caja = crear('span', 'us-nombre-caja');
  const avatar = crear('span', `us-avatar${esYo ? ' us-avatar-yo' : ''}`);
  ponerAvatar(avatar, u.id, u.foto);
  const datos = crear('span', 'us-nombre-datos');
  datos.append(crear('b', undefined, u.nombre));
  if (esYo) datos.append(crear('small', undefined, 'Esta es tu cuenta'));
  else if (u.aprobado_por) datos.append(crear('small', undefined, `Aprobado por ${u.aprobado_por}`));
  caja.append(avatar, datos);
  nombre.append(caja);
  const estado = crear('td');
  estado.append(crear('span', `us-estado us-estado-${u.estado}`, NOMBRE_ESTADO[u.estado]));
  const celdaRol = crear('td');
  const celdaAcciones = crear('td', 'us-acciones');
  if (puedeCambiar) {
    const { rol, acciones } = accionesDe(u, esYo);
    celdaRol.append(rol);
    const grupo = crear('span', 'us-acciones-caja');
    grupo.append(...acciones);
    celdaAcciones.append(grupo);
  } else {
    celdaRol.append(crear('span', 'us-rol-fijo', NOMBRE_ROL[u.rol]));
    // Los demás administradores no hacen cambios, pero sí ven el historial de las cuentas.
    if (u.estado === 'activo' || u.estado === 'inactivo') {
      const grupo = crear('span', 'us-acciones-caja');
      grupo.append(botonHistorial(u));
      celdaAcciones.append(grupo);
    }
  }
  tr.append(crear('td', 'us-usuario', u.usuario ?? '—'), nombre, celdaClave(u), estado, celdaRol, celdaFecha(u.creado_en), celdaFecha(u.ultimo_ingreso), celdaAcciones);
  return tr;
}

/** Botones de página: todas si caben; si son muchas, la primera, la última y las vecinas de la actual. */
function pintarPaginas(paginas: number) {
  const ir = (n: number) => { pagina = n; pintar(); porId('usPaginas').querySelector<HTMLButtonElement>('[aria-current]')?.focus({ preventScroll: true }); };
  const flecha = (texto: string, trazos: string, n: number) => {
    const b = crear('button', 'us-flecha');
    b.type = 'button';
    b.setAttribute('aria-label', texto);
    b.append(icono(trazos));
    b.disabled = n < 1 || n > paginas;
    b.addEventListener('click', () => ir(n));
    return b;
  };
  const numeros: Node[] = [];
  let anterior = 0;
  for (let n = 1; n <= paginas; n++) {
    if (paginas > 7 && n !== 1 && n !== paginas && Math.abs(n - pagina) > 1) continue;
    if (n - anterior > 1) numeros.push(crear('span', 'us-puntos', '…'));
    anterior = n;
    const b = crear('button', undefined, String(n));
    b.type = 'button';
    b.setAttribute('aria-label', `Página ${n}`);
    if (n === pagina) b.setAttribute('aria-current', 'page');
    b.addEventListener('click', () => ir(n));
    numeros.push(b);
  }
  porId('usPaginas').replaceChildren(flecha('Página anterior', '<path d="M19 12H5M11 6l-6 6 6 6"/>', pagina - 1), ...numeros, flecha('Página siguiente', '<path d="M5 12h14M13 6l6 6-6 6"/>', pagina + 1));
  porId('usPaginas').hidden = paginas < 2;
}

/** Las tarjetas de arriba: cuántas cuentas hay y el ingreso más reciente. */
function pintarTarjetas(cuentas: Record<Estado, number>) {
  porId('usTotal').textContent = String(usuarios.length);
  porId('usActivos').textContent = String(cuentas.activo);
  porId('usInactivos').textContent = String(cuentas.inactivo);
  const ultimo = usuarios.filter(u => u.ultimo_ingreso).sort((a, b) => Date.parse(b.ultimo_ingreso!) - Date.parse(a.ultimo_ingreso!))[0];
  porId('usIngresoFecha').textContent = ultimo ? diaCorto(ultimo.ultimo_ingreso!) : '—';
  porId('usIngresoHora').textContent = ultimo ? momento(ultimo.ultimo_ingreso)[1] : 'Nadie ha entrado';
  porId('usIngreso').title = ultimo ? `Entró ${ultimo.nombre}` : '';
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

  const paginas = Math.max(1, Math.ceil(visibles.length / POR_PAGINA));
  pagina = Math.min(Math.max(1, pagina), paginas);
  const desde = (pagina - 1) * POR_PAGINA;
  const enPagina = visibles.slice(desde, desde + POR_PAGINA);
  cuerpo.replaceChildren(...enPagina.map(fila));
  pintarTarjetas(cuentas);
  pintarPaginas(paginas);
  porId('usSub').textContent = `Mostrando ${desde + 1} – ${desde + enPagina.length} de ${visibles.length} ${visibles.length === 1 ? 'usuario' : 'usuarios'}`;
  porId('usPie').hidden = !visibles.length;
  vacio.hidden = visibles.length > 0;
  vacio.textContent = texto ? 'Nadie coincide con la búsqueda.'
    : filtro === 'pendiente' ? 'No hay registros pendientes. Cuando alguien se registre, aparecerá aquí.'
      : 'No hay usuarios en esta lista.';
}

for (const b of document.querySelectorAll<HTMLButtonElement>('.us-pestanas [data-estado]')) {
  b.addEventListener('click', () => { filtro = b.dataset.estado as Filtro; pagina = 1; pintar(); });
}
buscar.addEventListener('input', () => { pagina = 1; pintar(); });
// Cambiaste tu nombre o tu foto en tu perfil: se ve de una vez en la tabla.
document.addEventListener(EVENTO_PERFIL, e => {
  const { id, nombre, foto } = (e as CustomEvent<CambioPerfil>).detail;
  usuarios = usuarios.map(u => (u.id === id ? { ...u, nombre, foto } : u));
  pintar();
});
porId('usActualizar').addEventListener('click', () => void cargar());
void cargar();

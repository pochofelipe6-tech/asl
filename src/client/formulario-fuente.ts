// El formulario para registrar un producto en Base Datos (hoja Fuente): ¿cerveza o malta?, Categoría, Factor, CC,
// Empaque, Clase de envase y Canal, con las opciones que ya tiene la hoja Fuente (alta-fuente.ts). Lo usan la revisión
// de SAP (carga-datos.ts) y la pestaña «SKU pendientes» (sku-pendientes.ts); cada uno pone sus botones.
import { LINEAS_FUENTE, sugerirFuente } from '../shared/alta-fuente';
import type { AltaFuente, CatalogoFuente, LineaFuente } from '../shared/alta-fuente';
import type { DatosAlta } from '../shared/sku-pendientes';
import { crear } from './inventario-comun';

/** Un producto a medio registrar: lo que lleva el formulario, de qué producto de la hoja Fuente se sugirieron los datos y si la descripción dice que no es cerveza ni malta. */
export type BorradorFuente = Partial<AltaFuente> & { parecido: string; noEsCerveza: boolean };
type CampoLista = 'categoria' | 'empaque' | 'clase' | 'canal';
const LISTAS: readonly CampoLista[] = ['categoria', 'empaque', 'clase', 'canal'];

/** Las opciones de una lista en esa línea (sin línea, las de las dos). */
export const opcionesFuente = (catalogo: CatalogoFuente, linea: LineaFuente | undefined, k: CampoLista) =>
  (linea ? catalogo.opciones[linea][k] : [...new Set(LINEAS_FUENTE.flatMap(l => catalogo.opciones[l][k]))].sort((a, b) => a.localeCompare(b, 'es')));

/** Lo llenado del borrador, para guardarlo como pendiente. */
export const datosDeBorrador = (b: BorradorFuente): DatosAlta => ({ linea: b.linea, categoria: b.categoria, factor: b.factor, cc: b.cc, empaque: b.empaque, clase: b.clase, canal: b.canal });

/**
 * El borrador de un producto: lo que se sugiere por su descripción y, encima, lo que ya se había llenado (de un
 * pendiente). Lo que no exista en su línea queda por elegir.
 */
export function borradorFuente(material: string, descripcion: string, catalogo: CatalogoFuente, llenado: DatosAlta = {}): BorradorFuente {
  const g = sugerirFuente(descripcion, catalogo);
  const b: BorradorFuente = {
    material, descripcion, linea: g.linea || undefined, categoria: g.categoria, factor: g.factor ?? undefined, cc: g.cc ?? undefined,
    empaque: g.empaque, clase: g.clase, canal: g.canal, parecido: g.parecido, noEsCerveza: g.noEsCerveza,
  };
  for (const [k, v] of Object.entries(llenado)) if (v !== undefined && v !== '') Object.assign(b, { [k]: v });
  if (b.linea) for (const k of LISTAS) if (b[k] && !opcionesFuente(catalogo, b.linea, k).includes(b[k]!)) b[k] = '';
  return b;
}

/**
 * Los campos del formulario (sin botones): el aviso si no parece cerveza ni malta, la línea, las listas y números, y la
 * nota de dónde salió lo sugerido. Los ids van con el prefijo (para que haya varios en la página). Al cambiar de línea
 * se vuelve a pintar con rehacer (pasándole el id que debe quedar con el foco).
 */
export function camposFuente(borrador: BorradorFuente, catalogo: CatalogoFuente, o: { prefijo: string; deshabilitado: boolean; rehacer: (foco?: string) => void }): HTMLElement[] {
  const partes: HTMLElement[] = [];
  if (borrador.noEsCerveza) {
    const ojo = crear('p', 'wip-rev-nota', 'Por la descripción no parece cerveza ni malta (dice licor, agua, energizante, envase…): regístralo solo si lo es.');
    ojo.dataset.tipo = 'aviso';
    partes.push(ojo);
  }
  const grupo = crear('fieldset', 'cd-alta-linea');
  grupo.append(crear('legend', 't1-etiqueta', '¿Es cerveza o malta?'));
  for (const [valor, etiqueta] of [['Cervezas', 'Cerveza'], ['Maltas', 'Malta']] as const) {
    const l = crear('label', 'cd-alta-opcion');
    const r = crear('input');
    r.type = 'radio'; r.name = `${o.prefijo}Linea`; r.value = valor; r.id = `${o.prefijo}Linea${valor}`; r.checked = borrador.linea === valor; r.disabled = o.deshabilitado;
    r.addEventListener('change', () => {
      borrador.linea = valor;
      // Lo que no exista en esa línea se vuelve a elegir (las maltas son NABs).
      for (const k of LISTAS) if (borrador[k] && !opcionesFuente(catalogo, valor, k).includes(borrador[k]!)) borrador[k] = '';
      if (!borrador.categoria && valor === 'Maltas' && opcionesFuente(catalogo, valor, 'categoria').includes('NABs')) borrador.categoria = 'NABs';
      o.rehacer(r.id);
    });
    l.append(r, etiqueta);
    grupo.append(l);
  }
  const campos = crear('div', 'cd-alta-campos');
  const desplegable = (id: string, etiqueta: string, k: CampoLista) => {
    const campo = crear('label', 't1-campo');
    const sel = crear('select');
    sel.id = `${o.prefijo}${id}`; sel.required = true; sel.disabled = o.deshabilitado;
    const vacia = crear('option', undefined, 'Elige…');
    vacia.value = '';
    sel.append(vacia);
    for (const x of opcionesFuente(catalogo, borrador.linea, k)) { const op = crear('option', undefined, x); op.value = x; sel.append(op); }
    sel.value = borrador[k] ?? '';
    sel.addEventListener('change', () => { borrador[k] = sel.value; });
    campo.append(crear('span', 't1-etiqueta', etiqueta), sel);
    campos.append(campo);
  };
  const numero = (id: string, etiqueta: string, k: 'factor' | 'cc', paso: string) => {
    const campo = crear('label', 't1-campo');
    const e = crear('input');
    e.type = 'number'; e.id = `${o.prefijo}${id}`; e.min = paso === '1' ? '1' : '0'; e.step = paso; e.required = true; e.inputMode = paso === '1' ? 'numeric' : 'decimal'; e.disabled = o.deshabilitado;
    e.value = borrador[k] === undefined ? '' : String(borrador[k]);
    e.addEventListener('input', () => { borrador[k] = e.value === '' ? undefined : Number(e.value); });
    campo.append(crear('span', 't1-etiqueta', etiqueta), e);
    campos.append(campo);
  };
  desplegable('Categoria', 'Categoría', 'categoria');
  numero('Factor', 'Factor (unidades por empaque)', 'factor', '1');
  numero('Cc', 'CC (de cada unidad)', 'cc', 'any');
  desplegable('Empaque', 'Empaque', 'empaque');
  desplegable('Clase', 'Clase de envase', 'clase');
  desplegable('Canal', 'Canal', 'canal');
  const nota = crear('p', 'wip-rev-nota', `${borrador.parecido ? `Sugerido con la descripción y con lo de «${borrador.parecido}», que es de la misma marca. ` : 'Factor, CC y empaque, sugeridos de la descripción. '}El canal lo eliges tú. Revísalo antes de guardar: el HL por unidad queda en CC ÷ 100.000, como en la hoja Fuente.`);
  partes.push(grupo, campos, nota);
  return partes;
}

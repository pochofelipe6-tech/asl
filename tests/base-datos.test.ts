import assert from 'node:assert/strict';
import test from 'node:test';
import XLSX from 'xlsx';
import { leerFormatoCarga } from '../src/shared/formatos-lector.ts';
import { ESQUEMA_BASE_DATOS, hojasBaseDatos, maestrosBaseDatos, validarColumnasBaseDatos } from '../src/shared/base-datos.ts';
import type { ColumnasBaseDatos } from '../src/shared/base-datos.ts';
import { combinarColumnas } from '../src/server/cargas.ts';
import { calcularZexiSap, sinFuenteDe } from '../src/shared/formato-sap.ts';
import { agregarAFuente, catalogoFuente, conservarEnFuente, faltanEnFuente, problemasAlta, sugerirFuente } from '../src/shared/alta-fuente.ts';
import type { AltaFuente } from '../src/shared/alta-fuente.ts';
import { filasInventario } from '../src/shared/inventario.ts';
import { diaDeIso } from '../src/shared/t1.ts';

type Celda = string | number | null;
/** Un libro como Base Datos: Fuente, CDs, Producción SKUs, Semanas y una hoja oculta. */
function baseDatos(extra: Record<string, Celda[][]> = {}): Blob {
  const l = XLSX.utils.book_new();
  const hojas: Record<string, Celda[][]> = {
    Categorías: [['Cdgo_Prdcto', 'Categoria'], [1428, 'Core']],
    Fuente: [
      ['IdMaterial', 'Material', 'Categoria', 'Línea', 'Factor', 'Cm Cúb/Size', 'Empaque', 'ClaseEnvase', 'HL', 'Vida Útil', 'Mes', 'Marca', 'Vol (mL)', 'Presentación', 'xx', 'Estiba', 'Canal'],
      [1428, 'Poker Lta 330cc X 6', 'Core', 'Cervezas', '6', 330, 'Latas', 'No Retornable', 0.0033, 180, 6, 'Poker', 'CAN', 'Cervezas', null, 130, 'Trad'],
      [1428, 'Repetido (BUSCARV usa la primera)', 'Otra', null, 99, 1, 'Otra', null, null, null, null, null, null, null, null, null, 'KA'],
      [26, 'Aguila Brr 50L X 1', 'Core', 'Cervezas', 1, 50000, 'Barril', 'Retornable', 0.5, 60, 2, 'Aguila', '50.0 L', 'Cervezas', null, 9, 'HE'],
    ],
    Semanas: [['Día', 'Semana'], [diaDeIso('2026-12-04'), 49], [diaDeIso('2026-12-25'), 51]],
    'Producción SKUs': [['CD', 'Material', 'Descripcion del material', 'Producción'], ['Barranquilla', 1428, 'Poker', 'SI']],
    CDs: [['Nombre CD', 'CD', 'Sociedad', 'Regional', 'Nombre CD', 'Gerencia'], ['Valledupar', 'AV12', 'KOPPS', 'Norte', 'Valledupar', 'Valledupar'], ['Valledupar', 'AG04', 'Bavaria', 'Norte', 'Valledupar', 'Valledupar'], ['Medellín', 'AV50', 'KOPPS', 'Antioquia', 'Medellín', 'Medellín']],
    ...extra,
  };
  for (const [nombre, filas] of Object.entries(hojas)) XLSX.utils.book_append_sheet(l, XLSX.utils.aoa_to_sheet(filas), nombre);
  l.Workbook = { Sheets: Object.keys(hojas).map(name => ({ name, Hidden: name === 'Categorías' ? 1 : 0 })) } as never;
  // La columna A de Semanas con formato de fecha, como en el Excel.
  l.Sheets.Semanas.A2.z = 'dd/mm/yyyy';
  return new Blob([XLSX.write(l, { type: 'buffer', bookType: 'xlsx', compression: true, cellStyles: true })]);
}

async function leer(blob = baseDatos()): Promise<ColumnasBaseDatos> {
  const l = await leerFormatoCarga(blob, 'Base Datos.xlsx');
  assert.equal(l.formato, 'base_datos');
  if (l.formato !== 'base_datos') throw new Error('no es Base Datos');
  return l.base.columnas;
}

test('Base Datos se reconoce por sus hojas y se guarda entera: nombres, ocultas y formatos', async () => {
  const c = await leer();
  assert.equal(validarColumnasBaseDatos(c), null);
  const hojas = hojasBaseDatos(c);
  assert.deepEqual(hojas.map(h => h.nombre), ['Categorías', 'Fuente', 'Semanas', 'Producción SKUs', 'CDs']);
  assert.deepEqual(hojas.map(h => h.oculta), [true, false, false, false, false]);
  const fuente = hojas[1];
  assert.equal(fuente.columnas, 17);
  assert.deepEqual(fuente.filas[1].valores.slice(0, 6), [1428, 'Poker Lta 330cc X 6', 'Core', 'Cervezas', '6', 330]);
  assert.equal(hojas[2].filas[1].formatos[0], 'dd/mm/yyyy');
});

test('lo que busca la hoja ZEXI: la primera fila de cada llave, como BUSCARV, y el Factor escrito como texto vale', async () => {
  const m = maestrosBaseDatos(await leer())!;
  assert.deepEqual(m.material.get('1428'), { categoria: 'Core', factor: 6, cc: 330, empaque: 'Latas', canal: 'Trad' });
  assert.deepEqual(m.centro.get('ag04'), { sociedad: 'Bavaria', regional: 'Norte', cd: 'Valledupar', gerencia: 'Valledupar' });
  assert.equal(m.produccion.get('1428'), 'SI');
  assert.equal(m.semana.get(diaDeIso('2026-12-25')), 51);
});

test('una Base Datos nueva reemplaza entera la guardada al juntar cargas', async () => {
  const vieja = await leer(), nueva = await leer(baseDatos({ TRM: [['Country'], ['Colombia']] }));
  const juntado = combinarColumnas(ESQUEMA_BASE_DATOS, vieja, vieja.fecha, nueva, nueva.fecha) as unknown as ColumnasBaseDatos;
  assert.equal(juntado.fecha.length, nueva.fecha.length);
  assert.equal(validarColumnasBaseDatos(juntado), null);
  assert.deepEqual(hojasBaseDatos(juntado).map(h => h.nombre), ['Categorías', 'Fuente', 'Semanas', 'Producción SKUs', 'CDs', 'TRM']);
});

test('el inventario de SAP toma de Base Datos los datos de cada material y centro, y solo guarda la Regional Norte', async () => {
  const dia = diaDeIso('2026-12-04');
  const fila = (material: string, centro: string, alm: string, libre: number, um = 'UN') => ({ fecha: dia, material, descripcion: '', centro, alm, libre, inControl: 0, bloqueado1: 0, total: libre, um });
  const sap = { conTitulos: true, sinFecha: false, descartadas: 0, limpiadas: 0, filas: [fila('1428', 'AG04', 'AG01', 600), fila('26', 'AV12', 'AV01', 60, 'L'), fila('1428', 'AV50', 'AV01', 10), fila('777', 'AV12', 'AV01', 5)] };
  const r = calcularZexiSap(sap, { guardado: null, tablas: null, zltic: null, jefa: {}, baseDatos: await leer() });
  assert.equal(r.baseDatos, true);
  const filas = filasInventario(r.lectura.columnas);
  assert.equal(filas.length, 2, 'AV50 es de otra regional y 777 no está en Fuente');
  assert.deepEqual(r.fuera, [{ centro: 'AV50', filas: 1 }]);
  const [poker, barril] = filas;
  assert.equal(poker.cd, 'Valledupar');
  assert.equal(poker.canal, 'Trad');
  assert.equal(poker.zexi.factor, 6);
  assert.equal(poker.zexi.produccion, 'SI');
  assert.ok(Math.abs(poker.piso - 600 * 330 / 100000) < 1e-9);
  assert.equal(barril.zexi.brr, 30);
  assert.ok(Math.abs(barril.piso - 2 * 50000 / 100000) < 1e-9);
  assert.equal(barril.zexi.produccion, '0', 'si no está en Producción SKUs, 0 (SI.ERROR)');
  // Como la hoja ZEXI del Excel (que nunca trae productos fuera de Fuente: licores y otros que SAP sí trae).
  assert.deepEqual(r.sinFuente, [{ material: '777', descripcion: '', filas: 1 }], 'un material que no está en Fuente no se monta');
  assert.deepEqual(r.nuevos, []);
});

test('KOPPS y Bavaria en archivos distintos: cada uno reemplaza solo los centros de su sociedad en su día', async () => {
  const bd = await leer();
  const dia = diaDeIso('2026-12-04');
  const fila = (material: string, centro: string, alm: string, libre: number, fecha = dia) => ({ fecha, material, descripcion: '', centro, alm, libre, inControl: 0, bloqueado1: 0, total: libre, um: 'UN' });
  const sap = (filas: ReturnType<typeof fila>[]) => ({ conTitulos: true, sinFecha: false, descartadas: 0, limpiadas: 0, filas });
  const fuentes = (guardado: ReturnType<typeof calcularZexiSap>['lectura']['columnas'] | null) => ({ guardado, tablas: null, zltic: null, jefa: {}, baseDatos: bd });
  // Primero Bavaria (AG04) y después KOPPS (AV12) del mismo día: queda el día completo.
  const bavaria = calcularZexiSap(sap([fila('1428', 'AG04', 'VL01', 100)]), fuentes(null));
  const kopps = calcularZexiSap(sap([fila('1428', 'AV12', '1201', 300)]), fuentes(bavaria.lectura.columnas));
  assert.deepEqual(kopps.dias[0].sociedades, ['KOPPS']);
  assert.deepEqual(kopps.dias[0].conservadas, [{ sociedad: 'Bavaria', filas: 1 }]);
  assert.deepEqual(kopps.dias[0].faltan, []);
  assert.deepEqual(filasInventario(kopps.lectura.columnas).map(f => [f.centro, f.zexi.libre]), [['AG04', 100], ['AV12', 300]], 'ordenado por Ce., como la hoja ZEXI');
  // Al día siguiente llega solo KOPPS: avisa que falta Bavaria (no hay nada guardado de ese día que conservar).
  const siguiente = calcularZexiSap(sap([fila('1428', 'AV12', '1201', 50, dia + 1)]), fuentes(kopps.lectura.columnas));
  assert.deepEqual(siguiente.dias[0].faltan, ['Bavaria']);
  assert.equal(filasInventario(siguiente.lectura.columnas).length, 1);
});

// ---------- Registrar en la hoja Fuente los productos de SAP que no están (cerveza o malta) ----------

const FUENTE_CON_MALTAS: Celda[][] = [
  ['IdMaterial', 'Material', 'Categoria', 'Línea', 'Factor', 'Cm Cúb/Size', 'Empaque', 'ClaseEnvase', 'HL', 'Vida Útil', 'Mes', 'Marca', 'Vol (mL)', 'Presentación', 'xx', 'Estiba', 'Canal'],
  [1428, 'Poker Lta 330cc X 6', 'Core', 'Cervezas', '6', 330, 'Latas', 'No Retornable', 0.0033, 180, 6, 'Poker', 'CAN', 'Cervezas', null, 130, 'Trad'],
  [26, 'Aguila Brr 50L X 1', 'Core', 'Cervezas', 1, 50000, 'Barril', 'Retornable', 0.5, 60, 2, 'Aguila', '50.0 L', 'Cervezas', null, 9, 'HE'],
  [2183, 'Pony Malta R 225cc X 38', 'NABs', 'Maltas', 38, 225, 'Botellas', 'Retornable', 0.00225, 365, 12, null, 'RB', 'Maltas', null, 54, 'Trad'],
  [3810, 'Pony Malta Pet 200ccX30', 'NABs', 'Maltas', 30, 200, 'Pet', 'No Retornable', 0.002, 120, 4, null, 'PET', 'Maltas', null, 128, 'Ambos'],
];

test('el formulario sugiere los datos: de la descripción y del producto más parecido de la hoja Fuente', async () => {
  const cat = catalogoFuente(await leer(baseDatos({ Fuente: FUENTE_CON_MALTAS })));
  assert.deepEqual(cat.opciones.Maltas, { categoria: ['NABs'], empaque: ['Botellas', 'Pet'], clase: ['No Retornable', 'Retornable'], canal: ['Ambos', 'Trad'] });
  assert.deepEqual(cat.opciones.Cervezas.categoria, ['Core']);
  assert.deepEqual(sugerirFuente('Poker Lta 269cc X 24', cat),
    { linea: 'Cervezas', categoria: 'Core', factor: 24, cc: 269, empaque: 'Latas', clase: 'No Retornable', canal: '', parecido: '1428 Poker Lta 330cc X 6', noEsCerveza: false, pareceCerveza: true });
  assert.deepEqual(sugerirFuente('PONY MALTA PET 1.5L X 6', cat),
    { linea: 'Maltas', categoria: 'NABs', factor: 6, cc: 1500, empaque: 'Pet', clase: 'No Retornable', canal: '', parecido: '3810 Pony Malta Pet 200ccX30', noEsCerveza: false, pareceCerveza: true });
  // Un licor no se parece a nada: no se sugiere línea, categoría ni canal (hay que elegirlos o no registrarlo).
  const licor = sugerirFuente('AGUARDIENTE ANTIOQUEÑO 750ML X 12', cat);
  assert.equal(licor.linea, '');
  assert.equal(licor.categoria, '');
  assert.equal(licor.canal, '');
  assert.equal(licor.parecido, '');
  assert.equal(licor.noEsCerveza, true);
  assert.equal(licor.pareceCerveza, false);
  // Comparte una palabra con una cerveza, pero no la marca (la primera palabra): no se toma nada de ella.
  for (const d of ['Havana Club Ron 3 anos 700 ml', 'Four Loko Sandia 473ml x 6un', 'Nectar Club Aguardiente 750 ml', 'Advil Ultra Poker 200mg x 20']) {
    const s = sugerirFuente(d, cat);
    assert.deepEqual([s.linea, s.categoria, s.parecido, s.pareceCerveza], ['', '', '', false], d);
  }
  // Una cerveza de marca nueva con «cc» se muestra con las que parecen cerveza, aunque no se sepa su línea.
  const nueva = sugerirFuente('PILSENER LIGHT LTA 330CC X6 EXPORT EC', cat);
  assert.deepEqual([nueva.linea, nueva.categoria, nueva.empaque, nueva.clase, nueva.pareceCerveza], ['', '', 'Latas', 'No Retornable', true]);
  assert.equal(sugerirFuente('Pilsener Nr330ccX24', cat).pareceCerveza, true);
  assert.equal(sugerirFuente('Cuernavaca reposado Agave 1L', cat).pareceCerveza, false);
  // «30 LT» son litros (barril), no lata; «BR 29.7L» también es barril por el tamaño.
  for (const [d, cc] of [['Aguila BARRIL 30 LT X1', 30000], ['POKER BR 29.7L X1', 29700]] as const) {
    const s = sugerirFuente(d, cat);
    assert.deepEqual([s.cc, s.empaque, s.clase], [cc, 'Barril', 'Retornable'], d);
  }
});

test('solo se registra cerveza o malta, con todos sus datos', () => {
  const bien: AltaFuente = { material: '777', descripcion: 'Club Colombia Lta 330cc X 6', linea: 'Cervezas', categoria: 'Premium', factor: 6, cc: 330, empaque: 'Latas', clase: 'No Retornable', canal: 'Ambos' };
  assert.deepEqual(problemasAlta(bien), []);
  assert.equal(problemasAlta({ ...bien, linea: 'Licores' as never }).length, 1);
  assert.equal(problemasAlta({ ...bien, factor: 0 }).length, 1);
  assert.equal(problemasAlta({ ...bien, factor: 2.5 }).length, 1);
  assert.equal(problemasAlta({ ...bien, cc: undefined }).length, 1);
  assert.equal(problemasAlta({ material: '777' }).length, 7);
});

test('el producto registrado queda al final de la hoja Fuente y SAP lo monta', async () => {
  const base = await leer();
  const dia = diaDeIso('2026-12-04');
  const fila = (material: string, descripcion: string) => ({ fecha: dia, material, descripcion, centro: 'AV12', alm: 'AV01', libre: 12, inControl: 0, bloqueado1: 0, total: 12, um: 'UN' });
  const sap = { conTitulos: true, sinFecha: false, descartadas: 0, limpiadas: 0, filas: [fila('1428', 'Poker Lta 330cc X 6'), fila('777', 'Club Colombia Lta 330cc X 6'), fila('0099', 'Licor')] };
  assert.deepEqual(sinFuenteDe(sap.filas, base).map(x => x.material), ['0099', '777']);

  const alta: AltaFuente = { material: '777', descripcion: 'Club Colombia Lta 330cc X 6', linea: 'Cervezas', categoria: 'Premium', factor: 6, cc: 330, empaque: 'Latas', clase: 'No Retornable', canal: 'Ambos' };
  const nueva = agregarAFuente(base, [alta]);
  assert.equal(validarColumnasBaseDatos(nueva), null);
  assert.equal(base.fecha.length + 1, nueva.fecha.length, 'no cambia la que recibe');
  const fuente = hojasBaseDatos(nueva).find(h => h.nombre === 'Fuente')!;
  const ultima = fuente.filas.at(-1)!;
  assert.equal(ultima.fila, 5);
  assert.deepEqual(ultima.valores, [777, 'Club Colombia Lta 330cc X 6', 'Premium', 'Cervezas', 6, 330, 'Latas', 'No Retornable', 0.0033, null, null, null, null, null, null, null, 'Ambos']);
  assert.deepEqual(maestrosBaseDatos(nueva)!.material.get('777'), { categoria: 'Premium', factor: 6, cc: 330, empaque: 'Latas', canal: 'Ambos' });
  // Un material con ceros a la izquierda queda como texto (si no, no se encontraría con la llave de SAP).
  assert.equal(hojasBaseDatos(agregarAFuente(base, [{ ...alta, material: '0099' }])).find(h => h.nombre === 'Fuente')!.filas.at(-1)!.valores[0], '0099');
  assert.throws(() => agregarAFuente(nueva, [alta]), /ya está en la hoja Fuente/);
  assert.throws(() => agregarAFuente(base, [{ ...alta, linea: 'Licores' as never }]), /cerveza o malta/);

  assert.deepEqual(sinFuenteDe(sap.filas, nueva).map(x => x.material), ['0099']);
  const r = calcularZexiSap(sap, { guardado: null, tablas: null, zltic: null, jefa: {}, baseDatos: nueva });
  const club = filasInventario(r.lectura.columnas).find(f => f.codigo === '777');
  assert.ok(club, 'se monta el producto registrado');
  assert.deepEqual(r.sinFuente.map(x => x.material), ['0099']);
});

test('al subir un Excel de Base Datos sin los productos registrados en la app, se pueden conservar', async () => {
  const original = await leer();
  const alta: AltaFuente = { material: '777', descripcion: 'Club Colombia Lta 330cc X 6', linea: 'Cervezas', categoria: 'Premium', factor: 6, cc: 330, empaque: 'Latas', clase: 'No Retornable', canal: 'Ambos' };
  const guardada = agregarAFuente(original, [alta]);
  const archivo = await leer(baseDatos({ TRM: [['Country'], ['Colombia']] }));
  const faltan = faltanEnFuente(archivo, guardada);
  assert.deepEqual(faltan.map(x => [x.material, x.descripcion]), [['777', 'Club Colombia Lta 330cc X 6']]);
  assert.deepEqual(faltanEnFuente(guardada, guardada), []);
  assert.deepEqual(faltanEnFuente(archivo, null), []);
  // Lo que se quitó del Excel (el 26, que vino del Excel) no se ofrece: el Excel manda sobre sus filas.
  const sinBarril = await leer(baseDatos({ Fuente: [FUENTE_CON_MALTAS[0], FUENTE_CON_MALTAS[1]] }));
  assert.deepEqual(faltanEnFuente(sinBarril, guardada).map(x => x.material), ['777']);
  const juntada = conservarEnFuente(archivo, faltan);
  assert.equal(validarColumnasBaseDatos(juntada), null);
  assert.equal(maestrosBaseDatos(juntada)!.material.get('777')?.categoria, 'Premium');
  assert.deepEqual(hojasBaseDatos(juntada).map(h => h.nombre), ['Categorías', 'Fuente', 'Semanas', 'Producción SKUs', 'CDs', 'TRM']);
  assert.equal(archivo.fecha.length + 1, juntada.fecha.length);
});

import assert from 'node:assert/strict';
import test from 'node:test';
import { LectorHoja } from '../src/shared/hoja-xml.ts';

test('LectorHoja: <v/> es un valor vacío y no se come el resto de la hoja', () => {
  const xml = '<worksheet><sheetData><row r="1"><c r="A1" t="str"><f>B1&amp;""</f><v/></c><c r="B1"><v>5</v></c><c r="C1"><f>A9</f><v /></c></row><row r="2"><c r="A2" t="str"><v>x</v></c></row></sheetData></worksheet>';
  const leer = (trozos: string[]) => {
    const filas: unknown[][] = [];
    const lector = new LectorHoja([], (_n, v) => filas.push([...v]), 3);
    for (const t of trozos) lector.agregar(t);
    return filas;
  };
  const esperado = [['', 5, null], ['x', null, null]];
  assert.deepEqual(leer([xml]), esperado);
  // Igual si la hoja llega de a trozos (así la entrega recorrerTexto), cortada en cualquier punto.
  for (let corte = 1; corte < xml.length; corte++) assert.deepEqual(leer([xml.slice(0, corte), xml.slice(corte)]), esperado, `cortada en ${corte}`);
});

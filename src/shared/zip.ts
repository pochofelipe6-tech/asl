// Lector mínimo de archivos ZIP (un .xlsx es un ZIP) que abre solo las partes que se piden, sin cargar el archivo
// entero en memoria: lee el directorio central del final del archivo y descomprime cada parte en flujo
// (DecompressionStream "deflate-raw"). Sirve en el navegador (File/Blob) y en Node (Blob), para archivos grandes como
// el Excel de inventario (≈50 MB comprimido, ≈400 MB adentro).

export interface EntradaZip { nombre: string; metodo: number; comprimido: number; tamano: number; inicioLocal: number }

const FIRMA_FIN = 0x06054b50, FIRMA_FIN64 = 0x06064b50, FIRMA_LOCALIZADOR64 = 0x07064b50, FIRMA_CENTRAL = 0x02014b50, FIRMA_LOCAL = 0x04034b50;
const MAX32 = 0xffffffff;

async function bytes(archivo: Blob, inicio: number, fin: number): Promise<DataView> {
  return new DataView(await archivo.slice(inicio, fin).arrayBuffer());
}
const n64 = (v: DataView, p: number) => Number(v.getBigUint64(p, true));

/**
 * Un Excel que empieza bien pero no tiene el final: la descarga se cortó (así llegaron a Descargas el 3.1 del 16 y del
 * 18/12/2026 y el 1.1 del 16/12: les faltaban los datos del inventario).
 */
export const EXCEL_CORTADO = 'El Excel está incompleto: la descarga se cortó antes de terminar. Bájalo otra vez y súbelo.';

/** Partes del ZIP (nombre, tamaños y dónde empiezan). */
export async function entradasZip(archivo: Blob): Promise<EntradaZip[]> {
  const cola = Math.min(archivo.size, 22 + 0xffff + 20);
  const fin = await bytes(archivo, archivo.size - cola, archivo.size);
  let p = -1;
  for (let i = fin.byteLength - 22; i >= 0; i--) if (fin.getUint32(i, true) === FIRMA_FIN) { p = i; break; }
  if (p < 0) {
    const inicio = archivo.size >= 4 ? await bytes(archivo, 0, 4) : null;
    throw new Error(inicio?.getUint32(0, true) === FIRMA_LOCAL ? EXCEL_CORTADO : 'El archivo no es un Excel válido (.xlsx).');
  }
  let total = fin.getUint16(p + 10, true);
  let tamanoCentral = fin.getUint32(p + 12, true);
  let inicioCentral = fin.getUint32(p + 16, true);
  // ZIP64: los datos verdaderos están en el registro de fin ZIP64, que señala el localizador justo antes.
  if ((inicioCentral === MAX32 || tamanoCentral === MAX32 || total === 0xffff) && p >= 20 && fin.getUint32(p - 20, true) === FIRMA_LOCALIZADOR64) {
    const donde = n64(fin, p - 20 + 8);
    const r = await bytes(archivo, donde, donde + 56);
    if (r.getUint32(0, true) !== FIRMA_FIN64) throw new Error('El archivo no es un Excel válido (.xlsx).');
    total = n64(r, 32); tamanoCentral = n64(r, 40); inicioCentral = n64(r, 48);
  }
  const central = await bytes(archivo, inicioCentral, inicioCentral + tamanoCentral);
  const texto = new TextDecoder();
  const entradas: EntradaZip[] = [];
  let q = 0;
  for (let k = 0; k < total && q + 46 <= central.byteLength; k++) {
    if (central.getUint32(q, true) !== FIRMA_CENTRAL) break;
    const metodo = central.getUint16(q + 10, true);
    let comprimido = central.getUint32(q + 20, true), tamano = central.getUint32(q + 24, true), inicioLocal = central.getUint32(q + 42, true);
    const largoNombre = central.getUint16(q + 28, true), largoExtra = central.getUint16(q + 30, true), largoComentario = central.getUint16(q + 32, true);
    const nombre = texto.decode(new Uint8Array(central.buffer, central.byteOffset + q + 46, largoNombre));
    // Extra ZIP64 (id 1): trae, en orden, los valores que quedaron en 0xFFFFFFFF.
    let e = q + 46 + largoNombre;
    const finExtra = e + largoExtra;
    while (e + 4 <= finExtra) {
      const id = central.getUint16(e, true), largo = central.getUint16(e + 2, true);
      if (id === 1) {
        let r = e + 4;
        if (tamano === MAX32) { tamano = n64(central, r); r += 8; }
        if (comprimido === MAX32) { comprimido = n64(central, r); r += 8; }
        if (inicioLocal === MAX32) inicioLocal = n64(central, r);
      }
      e += 4 + largo;
    }
    entradas.push({ nombre, metodo, comprimido, tamano, inicioLocal });
    q = finExtra + largoComentario;
  }
  return entradas;
}

/** El contenido de una parte, descomprimido en flujo. */
export async function flujoEntrada(archivo: Blob, e: EntradaZip): Promise<ReadableStream<Uint8Array>> {
  const local = await bytes(archivo, e.inicioLocal, e.inicioLocal + 30);
  if (local.getUint32(0, true) !== FIRMA_LOCAL) throw new Error(`No se pudo abrir ${e.nombre} dentro del Excel.`);
  const datos = e.inicioLocal + 30 + local.getUint16(26, true) + local.getUint16(28, true);
  const crudo = archivo.slice(datos, datos + e.comprimido).stream() as ReadableStream<Uint8Array>;
  if (e.metodo === 0) return crudo;
  if (e.metodo !== 8) throw new Error(`${e.nombre} usa una compresión que no se puede leer.`);
  return crudo.pipeThrough(new DecompressionStream('deflate-raw') as unknown as TransformStream<Uint8Array, Uint8Array>);
}

/** Una parte completa como bytes (para las pequeñas, como el libro de un .xlsb). */
export async function bytesEntrada(archivo: Blob, e: EntradaZip): Promise<Uint8Array> {
  return new Uint8Array(await new Response(await flujoEntrada(archivo, e)).arrayBuffer());
}

/** Una parte completa como texto (para las pequeñas: libro, hojas, textos compartidos). */
export async function textoEntrada(archivo: Blob, e: EntradaZip): Promise<string> {
  return new Response(await flujoEntrada(archivo, e)).text();
}

/** Recorre una parte grande como texto, de a trozos (sin juntarla entera en memoria). */
export async function recorrerTexto(archivo: Blob, e: EntradaZip, alTrozo: (texto: string, leidos: number) => void): Promise<void> {
  const lector = (await flujoEntrada(archivo, e)).getReader();
  const decodificador = new TextDecoder('utf-8');
  let leidos = 0;
  for (;;) {
    const { value, done } = await lector.read();
    if (done) break;
    leidos += value.byteLength;
    alTrozo(decodificador.decode(value, { stream: true }), leidos);
  }
  const resto = decodificador.decode();
  if (resto) alTrozo(resto, leidos);
}

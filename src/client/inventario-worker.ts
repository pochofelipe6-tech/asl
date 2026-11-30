// Lee el Excel "Inventario Regional Norte" en segundo plano (ver src/shared/inventario-excel.ts) y devuelve las
// columnas de la Regional Norte. Mientras lee, avisa cuánto lleva.
import { leerExcelInventario } from '../shared/inventario-excel';
import type { LecturaExcelInventario } from '../shared/inventario-excel';

export interface MensajeWorkerInventario {
  avance?: number;
  error?: string;
  lectura?: LecturaExcelInventario;
}

self.onmessage = async (evento: MessageEvent<{ file: File }>) => {
  const responder = (m: MensajeWorkerInventario) => (self as unknown as Worker).postMessage(m);
  try {
    if (typeof DecompressionStream === 'undefined') throw new Error('Este navegador no puede abrir el Excel. Usa Chrome o Edge actualizados.');
    const lectura = await leerExcelInventario(evento.data.file, avance => responder({ avance }));
    responder({ lectura });
  } catch (error) {
    responder({ error: (error as Error).message || 'No se pudo leer el archivo.' });
  }
};

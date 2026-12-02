// Lee en segundo plano un Excel de Carga de datos: reconoce su formato (ver src/shared/formatos-lector.ts) y devuelve
// lo que trae. Mientras lee, avisa cuánto lleva.
import { leerFormatoCarga } from '../shared/formatos-lector';
import type { LecturaFormato } from '../shared/formatos-lector';

export interface MensajeWorkerInventario {
  avance?: number;
  error?: string;
  lectura?: LecturaFormato;
}

self.onmessage = async (evento: MessageEvent<{ file: File }>) => {
  const responder = (m: MensajeWorkerInventario) => (self as unknown as Worker).postMessage(m);
  try {
    if (typeof DecompressionStream === 'undefined') throw new Error('Este navegador no puede abrir el Excel. Usa Chrome o Edge actualizados.');
    const lectura = await leerFormatoCarga(evento.data.file, evento.data.file.name, avance => responder({ avance }));
    responder({ lectura });
  } catch (error) {
    responder({ error: (error as Error).message || 'No se pudo leer el archivo.' });
  }
};

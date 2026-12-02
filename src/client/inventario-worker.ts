// Lee en segundo plano un Excel de Carga de datos: reconoce su formato (ver src/shared/formatos-lector.ts) y devuelve
// lo que trae. Mientras lee, avisa cuánto lleva. Lo ya guardado (para completar el archivo de Plantas) llega en un
// segundo mensaje, cuando la página lo tiene; solo se espera si hace falta.
import { leerFormatoCarga } from '../shared/formatos-lector';
import type { LecturaFormato } from '../shared/formatos-lector';
import type { FormatoPedido } from '../shared/formatos-carga';
import type { ReferenciasPlantas } from '../shared/formato-plantas';

export interface MensajeWorkerInventario {
  avance?: number;
  error?: string;
  lectura?: LecturaFormato;
}
export type PedidoWorkerInventario = { file: File; pedido: FormatoPedido | null } | { referencias: ReferenciasPlantas | null };

let darReferencias: (r: ReferenciasPlantas | null) => void = () => undefined;
const referencias = new Promise<ReferenciasPlantas | null>(r => { darReferencias = r; });

self.onmessage = async (evento: MessageEvent<PedidoWorkerInventario>) => {
  if ('referencias' in evento.data) { darReferencias(evento.data.referencias); return; }
  const responder = (m: MensajeWorkerInventario) => (self as unknown as Worker).postMessage(m);
  try {
    if (typeof DecompressionStream === 'undefined') throw new Error('Este navegador no puede abrir el Excel. Usa Chrome o Edge actualizados.');
    const { file, pedido } = evento.data;
    const lectura = await leerFormatoCarga(file, file.name, avance => responder({ avance }), { pedido, referencias: () => referencias });
    responder({ lectura });
  } catch (error) {
    responder({ error: (error as Error).message || 'No se pudo leer el archivo.' });
  }
};

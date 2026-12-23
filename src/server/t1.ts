import type { Request } from 'express';
import type pg from 'pg';
import { rutasCargas } from './cargas.ts';
import { rutasMontacargas } from './montacargas.ts';
import { rutasHojasManuales } from './hojas-manuales.ts';
import { diasReporteEspera, problemaCds, validarColumnas } from '../shared/t1.ts';
import type { ColumnasAtct, ColumnasEspera } from '../shared/t1.ts';
import { validarColumnasWip } from '../shared/wip.ts';
import type { ColumnasWip } from '../shared/wip.ts';
import { validarColumnasFms } from '../shared/ofe.ts';
import type { ColumnasFms } from '../shared/ofe.ts';
import { ESQUEMA_BAJAS, validarColumnasBajas } from '../shared/bajas.ts';
import type { ColumnasBajas } from '../shared/bajas.ts';
import { ESQUEMA_ESTIBAS, validarColumnasEstibas } from '../shared/estibas.ts';
import type { ColumnasEstibas } from '../shared/estibas.ts';
import { ESQUEMA_CERTIFICADAS, validarColumnasCertificadas } from '../shared/certificadas.ts';
import type { ColumnasCertificadas } from '../shared/certificadas.ts';
import { ESQUEMA_IF, validarColumnasIf } from '../shared/if-cd.ts';
import type { ColumnasIf } from '../shared/if-cd.ts';
import { diasForecast, validarColumnasForecast } from '../shared/forecast.ts';
import type { ColumnasForecast } from '../shared/forecast.ts';
import { ESQUEMA_INVENTARIO, validarColumnasInventario } from '../shared/inventario.ts';
import type { ColumnasInventario } from '../shared/inventario.ts';
import { ESQUEMA_TRANSITOS, validarColumnasTransitos } from '../shared/transitos.ts';
import type { ColumnasTransitos } from '../shared/transitos.ts';
import { ESQUEMA_TABLAS_TRANSITOS, validarColumnasTablas } from '../shared/transitos-tablas.ts';
import type { ColumnasTablasTransitos } from '../shared/transitos-tablas.ts';
import { ESQUEMA_COMPLEMENTO, TIPOS_FOTO, validarColumnasComplemento } from '../shared/formatos-carga.ts';
import type { ColumnasComplemento } from '../shared/formatos-carga.ts';
import { ESQUEMA_BASE_DATOS, validarColumnasBaseDatos } from '../shared/base-datos.ts';
import type { ColumnasBaseDatos } from '../shared/base-datos.ts';
import { ESQUEMA_VIAJES, ESQUEMA_VTTP, validarColumnasViajes, validarColumnasVttp } from '../shared/viajes.ts';
import type { ColumnasViajes, ColumnasVttp } from '../shared/viajes.ts';

// Rutas de datos de los módulos de Comando Central. Todas guardan en public.t1_cargas (ver src/server/cargas.ts).
interface UsuarioSesion { sub: string; nombre: string }
type Sesion = (req: Request) => UsuarioSesion | null;

// Cada tipo dice cómo están armadas sus columnas (ver Columnas* en src/shared): así las cargas se juntan día por día.

/** Seguimiento T1: ATCT.xlsx y ESPERA.xlsx. Son reportes mensuales (del 1 a hoy): cada uno reemplaza su mes completo.
 *  En ESPERA el mes de cada fila es el de su Hora programada (por ella filtra el mes el Power BI): unas pocas filas
 *  del reporte de noviembre tienen enturnamiento en octubre, y no deben borrar el octubre guardado.
 *  Solo se admite lo de los 17 CD de la app (la página ya quita los demás antes de subir). */
export const rutasT1 = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'Seguimiento T1', {
  atct: {
    validar: d => validarColumnas(d, 'atct') ?? problemaCds(d as ColumnasAtct), dias: (d: ColumnasAtct) => d.fecha, reemplazo: 'mes',
    esquema: { filas: ['fecha', 'registro', 'ingreso', 'salida', 'dias', 'minutos'], indices: { placa: 'placas', ubicacion: 'ubicaciones', zona: 'zonas' } },
  },
  espera: {
    validar: d => validarColumnas(d, 'espera') ?? problemaCds(d as ColumnasEspera), dias: (d: ColumnasEspera) => diasReporteEspera(d), reemplazo: 'mes',
    esquema: { filas: ['programada', 'enturnamiento', 'inicio', 'fin', 'espera', 'atencion', 'ftct'], indices: { placa: 'placas', ubi: 'ubis' } },
  },
});

/** Seguimiento WIP: Data WIP.xlsx. */
export const rutasWip = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'Seguimiento WIP', {
  wip: { validar: validarColumnasWip, dias: (d: ColumnasWip) => d.fecha, esquema: { filas: ['fecha', 'total'], grupos: ['estados'], indices: { cd: 'cds' } } },
});

/** OFE: Data FMS.xlsx y la lista de montacargas que se edita desde la página (/api/ofe/montacargas). */
export const rutasOfe = (pool: pg.Pool | null, sesion: Sesion) => {
  const router = rutasCargas(pool, sesion, 'OFE', {
    fms: { validar: validarColumnasFms, dias: (d: ColumnasFms) => d.fecha, esquema: { filas: ['ralenti', 'carga', 'movimiento', 'fecha', 'turno'], indices: { forklift: 'forklifts' } } },
  });
  router.use('/montacargas', rutasMontacargas(pool, sesion));
  return router;
};

/** IF (Índice de Frescura por almacén): los archivos de los CD de un día, juntos; cada carga es un día (src/shared/if-cd.ts). */
export const rutasIf = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'IF', {
  if_cd: { validar: validarColumnasIf, dias: (d: ColumnasIf) => d.fecha, esquema: ESQUEMA_IF },
});

/**
 * Forecast: el «5. Forecast Diario» completo (FRC Día, Validación diaria y CuboW, src/shared/forecast.ts). Cada carga
 * trae todo y reemplaza lo anterior (la página junta lo nuevo con lo guardado antes de subir).
 */
export const rutasForecast = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'Forecast', {
  forecast: { validar: validarColumnasForecast, dias: (d: ColumnasForecast) => diasForecast(d), esquema: { filas: [] }, reemplazo: 'todo' },
});

/** Bajas: un Excel de SAP por mes; cada archivo llena las fechas contables que trae. */
export const rutasBajas = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'Bajas', {
  bajas: { validar: validarColumnasBajas, dias: (d: ColumnasBajas) => d.fecha, esquema: ESQUEMA_BAJAS },
});

/** Control de estibas: el Z45 de SAP (estibas facturadas de los CD a las plantas); cada archivo llena las fechas contables que trae. */
export const rutasEstibas = (pool: pg.Pool | null, sesion: Sesion) => rutasCargas(pool, sesion, 'Control de estibas', {
  estibas: { validar: validarColumnasEstibas, dias: (d: ColumnasEstibas) => d.fecha, esquema: ESQUEMA_ESTIBAS },
});

/**
 * Envío de estibas certificadas: el Excel de respuestas del Forms «ENVIO SIDER CERTIFICADOS / REGIONAL NORTE». Trae
 * todas las respuestas, así que cada archivo reemplaza lo guardado. Las metas son una hoja manual (/api/certificadas/hojas).
 */
export const rutasCertificadas = (pool: pg.Pool | null, sesion: Sesion) => {
  const router = rutasCargas(pool, sesion, 'Estibas certificadas', {
    certificadas: { validar: validarColumnasCertificadas, dias: (d: ColumnasCertificadas) => d.fecha, esquema: ESQUEMA_CERTIFICADAS, reemplazo: 'todo' },
  });
  router.use('/hojas', rutasHojasManuales(pool, sesion));
  return router;
};

/**
 * Inventario Regional Norte (Service level) y sus tránsitos: se suben desde "Carga de datos" (el Excel del ZEXI, leído en el navegador)
 * y lo muestra el módulo Inventario Regional Norte. Un archivo grande se sube por partes (una por mes); cada parte
 * llena sus días. /historial lista lo subido (sin los datos).
 */
export const rutasInventario = (pool: pg.Pool | null, sesion: Sesion) => {
  const router = rutasCargas(pool, sesion, 'Inventario Regional Norte', {
    inventario: { validar: validarColumnasInventario, dias: (d: ColumnasInventario) => d.fecha, esquema: ESQUEMA_INVENTARIO },
    // El inventario de las plantas (la hoja Plantas del reporte): mismas columnas, guardado aparte.
    plantas: { validar: validarColumnasInventario, dias: (d: ColumnasInventario) => d.fecha, esquema: ESQUEMA_INVENTARIO },
    transitos: { validar: validarColumnasTransitos, dias: (d: ColumnasTransitos) => d.fecha, esquema: ESQUEMA_TRANSITOS },
    // Las demás tablas de la hoja Tránsitos; las que no tienen fecha van en el día 0 (se reemplazan con la más reciente).
    transitos_tablas: { validar: validarColumnasTablas, dias: (d: ColumnasTablasTransitos) => d.fecha, esquema: ESQUEMA_TABLAS_TRANSITOS },
    // Lo que el reporte buscaba en otros archivos (Capacidades País, Inventario Fiscal, Preventa, 4. Tránsitos): una foto
    // por día, desde el que vale; y las tablas de la jefa (ZLTIC, TMS CD, TMS Plantas, FRC Semanal), con el día que
    // traen (src/shared/formatos-carga.ts).
    ...Object.fromEntries(TIPOS_FOTO.map(t => [t, { validar: validarColumnasComplemento(t), dias: (d: ColumnasComplemento) => d.fecha, esquema: ESQUEMA_COMPLEMENTO }])),
    // Base Datos (los maestros que busca la hoja ZEXI): todas sus hojas en el día 0; cada archivo reemplaza el anterior.
    base_datos: { validar: validarColumnasBaseDatos, dias: (d: ColumnasBaseDatos) => d.fecha, esquema: ESQUEMA_BASE_DATOS },
    // Los viajes de cada Tran (uno por fila, como la hoja DATA del «4. Tránsitos») y, en el día 0, los que la jefa
    // mantiene a mano; y el VTTP de cada día (entrega → transporte). src/shared/viajes.ts.
    viajes: { validar: validarColumnasViajes, dias: (d: ColumnasViajes) => d.fecha, esquema: ESQUEMA_VIAJES },
    vttp: { validar: validarColumnasVttp, dias: (d: ColumnasVttp) => d.fecha, esquema: ESQUEMA_VTTP },
    // El ZEXI de SAP que se sube en Productos bloqueados («Cargar ZEXI»): mismas columnas que el inventario, pero solo lo
    // lee ese módulo (sus días van encima de los del inventario general, solo allí).
    bloqueados: { validar: validarColumnasInventario, dias: (d: ColumnasInventario) => d.fecha, esquema: ESQUEMA_INVENTARIO },
  });
  // Las hojas del «4. Tránsitos» que se editan a mano (src/server/hojas-manuales.ts).
  router.use('/hojas', rutasHojasManuales(pool, sesion));
  router.get('/historial', async (_req, res) => {
    if (!pool) { res.status(503).json({ error: 'Configura la conexión de Supabase para consultar el inventario.' }); return; }
    try {
      const { rows } = await pool.query(
        `select tipo, archivo, filas, to_char(desde, 'YYYY-MM-DD') as desde, to_char(hasta, 'YYYY-MM-DD') as hasta, usuario_nombre, creado_en
           from public.t1_cargas where tipo = any($1) order by creado_en desc, id desc limit 200`, [['inventario', 'plantas', 'transitos', 'transitos_tablas', 'base_datos', 'viajes', 'vttp', ...TIPOS_FOTO]]);
      res.json({ cargas: rows });
    } catch (error) {
      if ((error as { code?: string }).code === '42P01') { res.json({ cargas: [] }); return; }
      console.error('Historial de inventario:', error);
      res.status(500).json({ error: 'No se pudo consultar el historial de cargas.' });
    }
  });
  return router;
};

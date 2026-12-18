/**
 * ART_01_Config.gs — Configuración central y mapeo dinámico de columnas
 */
const ART_CONFIG = {
  ART_SPREADSHEET_ID: "1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184",
  NOMINA_SPREADSHEET_ID: "11XY3O-qswyG-4Y_wsA1v1MgWBT6g2TI3t8a4EqQIifQ",
  HOJA_ACTIVA: "Respuestas de formulario 3",
  HOJA_AUDITORIA: "Log_Auditoria_ART",
  HOJA_ART_VIVO: "ART_Sin_Alta_Vivo",
  HOJA_SYNC_ESTADO: "Sync_Estado_ART",
  ESTADOS_CERRADOS: ["ALTA", "RECHAZO", "DUPLICADO"],
  HTTP_MAX_REINTENTOS: 3,
  HTTP_BACKOFF_MS: 1500,
  PAUSA_ENTRE_CUIL_MS: 400,
  VENTANA_DUPLICADO_HORAS: 24
};

function obtenerMapaColumnas(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const findIdx = (patron, fallbackIdx) => {
    const idx = headers.findIndex(h => String(h).trim().toLowerCase().includes(patron));
    return idx !== -1 ? idx : fallbackIdx;
  };
  return {
    marcaTemporal: 0,
    email: findIdx("correo", 1),
    legajo: findIdx("legajo", 2),
    nombre: findIdx("apellido y nombre", 3),
    cuil: findIdx("cuil", 4),
    areaPrincipal: 13,   // Col N
    areaFallback: 27,    // Col AB
    fechaResolucion: 35, // Col AJ
    estado: 36,          // Col AK
    detalles: 37,        // Col AL
    logMailEmp: 38,      // Col AM
    logMailJefe: 39,     // Col AN
    logReloj: 40         // Col AO
  };
}

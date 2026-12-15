/**
 * ART_04_Processor.gs — Normalización en lote, deduplicación y auditoría de calidad
 */
function ejecutarSaneamientoYAuditoria() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ART_CONFIG.HOJA_ACTIVA);
  const cols = obtenerMapaColumnas(sheet);
  const values = sheet.getDataRange().getValues();
  const vistos = {};
  const hallazgos = [];

  for (let r = 1; r < values.length; r++) {
    const fila = r + 1;
    const row = values[r];
    const cuilInfo = normalizarCuil(row[cols.cuil]);
    if (!cuilInfo.valido) hallazgos.push(`Fila ${fila}: CUIL inválido (${cuilInfo.cuil}) - ${cuilInfo.error}`);

    const emailInfo = sanearEmail(row[cols.email]);
    if (!emailInfo.valido) hallazgos.push(`Fila ${fila}: Email inválido (${row[cols.email]})`);

    const akRaw = String(row[cols.estado] || "");
    const akClean = akRaw.trim().toUpperCase();
    if (akRaw !== akClean && akClean) {
      sheet.getRange(fila, cols.estado + 1).setValue(akClean);
    }

    const alText = String(row[cols.detalles] || "").trim();
    if (alText && (!String(row[cols.fechaResolucion] || "").trim() || !akClean || akClean === "PENDIENTE")) {
      const mapaAL = parsearDetallesProvincia(alText);
      const res = inferirEstadoConsistente(mapaAL);
      sheet.getRange(fila, cols.fechaResolucion + 1).setValue(res.fechaResolucion);
      sheet.getRange(fila, cols.estado + 1).setValue(res.estado);
      hallazgos.push(`Fila ${fila}: AJ/AK normalizados automáticamente desde AL -> ${res.estado} (${res.fechaResolucion})`);
    }

    const fechaMarca = new Date(row[cols.marcaTemporal]);
    if (cuilInfo.cuil && !ART_CONFIG.ESTADOS_CERRADOS.includes(akClean)) {
      if (vistos[cuilInfo.cuil]) {
        const diffHoras = Math.abs(fechaMarca - vistos[cuilInfo.cuil].fecha) / 36e5;
        if (diffHoras <= ART_CONFIG.VENTANA_DUPLICADO_HORAS) {
          hallazgos.push(`Fila ${fila}: Posible duplicado de Fila ${vistos[cuilInfo.cuil].fila} (CUIL ${cuilInfo.cuil}, Δ=${diffHoras.toFixed(1)}h)`);
        }
      }
      vistos[cuilInfo.cuil] = { fila, fecha: fechaMarca };
    }
  }

  registrarLogAuditoria(ss, hallazgos);
  return hallazgos;
}

function registrarLogAuditoria(ss, hallazgos) {
  let logSheet = ss.getSheetByName(ART_CONFIG.HOJA_AUDITORIA);
  if (!logSheet) {
    logSheet = ss.insertSheet(ART_CONFIG.HOJA_AUDITORIA);
    logSheet.appendRow(["Timestamp", "Cantidad Hallazgos", "Detalle"]);
  }
  logSheet.appendRow([new Date(), hallazgos.length, hallazgos.join(" | ") || "Sin anomalías"]);
}

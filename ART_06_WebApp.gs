/**
 * ART_06_WebApp.gs — Backend de la Web App de consulta y seguimiento ART
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Seguimiento ART — PAMI II")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

function apiObtenerTableroART() {
  const ss = SpreadsheetApp.openById("1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184");
  const sheet = ss.getSheetByName(ART_CONFIG.HOJA_ACTIVA);
  const cols = obtenerMapaColumnas(sheet);
  let values = sheet.getDataRange().getValues();

  // Detectar si hay registros nuevos (sin estado o PENDIENTE y sin detalle AL) para auditar y consultar ART
  let hayNuevos = false;
  for (let r = 1; r < values.length; r++) {
    const cuilRow = String(values[r][cols.cuil] || "").replace(/\D/g, "");
    const estRow = String(values[r][cols.estado] || "").trim().toUpperCase();
    const detRow = String(values[r][cols.detalles] || "").trim();
    if (cuilRow && (!estRow || (estRow === "PENDIENTE" && !detRow))) {
      hayNuevos = true;
      break;
    }
  }

  if (typeof ejecutarSaneamientoYAuditoria === "function") {
    try { ejecutarSaneamientoYAuditoria(); } catch (e) {}
  }
  if (hayNuevos && typeof actualizarSiniestrosContinuos === "function") {
    try { actualizarSiniestrosContinuos(); } catch (e) { Logger.log("Sync auto WebApp: " + e.message); }
    values = sheet.getDataRange().getValues();
  } else {
    values = sheet.getDataRange().getValues();
  }
  const hoy = new Date();
  const tz = "America/Argentina/Buenos_Aires";

  const resumen = {
    total: 0,
    continua: 0,
    pendiente: 0,
    alta: 0,
    rechazo: 0,
    duplicado: 0,
    vencidos: 0
  };
  const casos = [];

  for (let r = 1; r < values.length; r++) {
    const fila = r + 1;
    const row = values[r];
    const nombre = String(row[cols.nombre] || "").trim();
    const cuil = String(row[cols.cuil] || "").trim();
    if (!nombre && !cuil) continue;

    const ak = String(row[cols.estado] || "").trim().toUpperCase() || "PENDIENTE";
    const aj = formatearFechaCelda(row[cols.fechaResolucion]);
    const alTexto = String(row[cols.detalles] || "").trim();
    const alMapa = parsearDetallesProvincia(alTexto);
    const probableAlta = limpiarNotaProbableAlta(alMapa["Fecha Probable de Alta"]);
    const alertaVencimiento = (ak === "CONTINUA" || ak === "PENDIENTE")
      ? evaluarVencimiento(probableAlta, hoy)
      : "";

    resumen.total++;
    if (ak === "CONTINUA") resumen.continua++;
    else if (ak === "PENDIENTE") resumen.pendiente++;
    else if (ak === "ALTA") resumen.alta++;
    else if (ak === "RECHAZO") resumen.rechazo++;
    else if (ak === "DUPLICADO") resumen.duplicado++;

    if (alertaVencimiento) resumen.vencidos++;

    casos.push({
      fila: fila,
      fechaDenuncia: formatearFechaCelda(row[cols.marcaTemporal]),
      legajo: String(row[cols.legajo] || "").trim(),
      nombre: nombre,
      cuil: cuil,
      email: String(row[cols.email] || "").trim(),
      area: obtenerAreaReal(row, cols) || "-",
      estado: ak,
      fechaResolucion: aj || "-",
      diagnostico: alMapa["Diagnóstico"] || "-",
      prestador: alMapa["Prestador"] || "-",
      bajaMedica: alMapa["Baja Médica"] || "-",
      ultimoControl: alMapa["Fecha Último Control"] || "-",
      proximaConsulta: alMapa["Fecha Próxima Consulta"] || "-",
      probableAlta: probableAlta,
      alertaVencimiento: alertaVencimiento,
      motivoRechazo: alMapa["Motivo Rechazo"] || "",
      camposProvincia: alMapa,
      detalleRaw: alTexto
    });
  }

  return {
    ok: true,
    ultimaActualizacion: Utilities.formatDate(hoy, tz, "dd/MM/yyyy HH:mm:ss"),
    sheetUrl: ss.getUrl(),
    resumen: resumen,
    casos: casos.reverse()
  };
}

function apiActualizarYRefrescarART() {
  let syncInfo = { ok: true, mensaje: "Actualizado desde Google Sheets." };
  if (typeof actualizarSiniestrosContinuos === "function") {
    try {
      const r = actualizarSiniestrosContinuos();
      if (r && r.mensaje) syncInfo = r;
    } catch (e) {
      syncInfo = { ok: false, mensaje: "Aviso sync ART: " + e.message };
    }
  }
  if (typeof ejecutarSaneamientoYAuditoria === "function") {
    ejecutarSaneamientoYAuditoria();
  }
  const tablero = apiObtenerTableroART();
  tablero.syncAviso = syncInfo.mensaje;
  tablero.syncOk = syncInfo.ok;
  return tablero;
}

function apiEnviarReporteAhora() {
  enviarReporteEvolucionART();
  return {
    ok: true,
    mensaje: "Reporte enviado a " + REPORTE_CONFIG.DESTINATARIO
  };
}

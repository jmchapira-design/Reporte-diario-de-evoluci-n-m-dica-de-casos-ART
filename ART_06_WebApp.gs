/**
 * ART_06_WebApp.gs — Backend de la Web App de consulta, seguimiento y auditoría en vivo ART
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Seguimiento ART — PAMI II")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}


function leerEstadoSyncBot_(ss) {
  try {
    const sh = ss.getSheetByName(ART_CONFIG.HOJA_SYNC_ESTADO || "Sync_Estado_ART");
    if (!sh || sh.getLastRow() < 2) return null;
    const row = sh.getRange(2, 1, 1, 7).getValues()[0];
    return {
      ultimaEjecucion: formatearFechaCelda(row[0]) || String(row[0] || "").trim(),
      procesados: Number(row[1] || 0),
      alta: Number(row[2] || 0),
      rechazo: Number(row[3] || 0),
      continua: Number(row[4] || 0),
      errores: Number(row[5] || 0),
      mensaje: String(row[6] || "").trim()
    };
  } catch (e) {
    return null;
  }
}

function apiObtenerTableroART() {
  const ss = SpreadsheetApp.openById(ART_CONFIG.ART_SPREADSHEET_ID);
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
  values = sheet.getDataRange().getValues();
  const hoy = new Date();
  const tz = "America/Argentina/Buenos_Aires";

  const resumen = {
    total: 0,
    continua: 0,
    pendiente: 0,
    alta: 0,
    rechazo: 0,
    duplicado: 0,
    suspendidos: 0,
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
    const estadoProvincia = String(alMapa["Estado"] || "").trim();
    const suspendidoPlazos = (ak === "CONTINUA" || ak === "PENDIENTE")
      && /SUSPEND/i.test(estadoProvincia + " " + alTexto);
    const alertaVencimiento = (ak === "CONTINUA" || ak === "PENDIENTE")
      ? evaluarVencimiento(probableAlta, hoy)
      : "";

    resumen.total++;
    if (ak === "CONTINUA") resumen.continua++;
    else if (ak === "PENDIENTE") resumen.pendiente++;
    else if (ak === "ALTA") resumen.alta++;
    else if (ak === "RECHAZO") resumen.rechazo++;
    else if (ak === "DUPLICADO") resumen.duplicado++;

    if (suspendidoPlazos) resumen.suspendidos++;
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
      estadoProvincia: estadoProvincia || "-",
      suspendidoPlazos: suspendidoPlazos,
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
    syncEstado: leerEstadoSyncBot_(ss),
    resumen: resumen,
    casos: casos.reverse()
  };
}

function apiActualizarYRefrescarART() {
  if (typeof ejecutarSaneamientoYAuditoria === "function") {
    try { ejecutarSaneamientoYAuditoria(); } catch (e) {}
  }
  const tablero = apiObtenerTableroART();
  tablero.syncAviso = "Datos actualizados en vivo desde Google Sheets (" + tablero.ultimaActualizacion + ").";
  tablero.syncOk = true;
  return tablero;
}

function apiEnviarReporteAhora() {
  enviarReporteEvolucionART();
  return {
    ok: true,
    mensaje: "Reporte enviado a " + REPORTE_CONFIG.DESTINATARIO
  };
}

function obtenerOCrearHojaArtVivo_(ssArt) {
  const nombreHoja = ART_CONFIG.HOJA_ART_VIVO || "ART_Sin_Alta_Vivo";
  let sh = ssArt.getSheetByName(nombreHoja);
  if (!sh) {
    sh = ssArt.insertSheet(nombreHoja);
    sh.getRange(1, 1, 1, 6).setValues([[
      "SINIESTRO", "APELLIDO Y NOMBRE", "C.U.I.L.", "F. SINIESTRO", "ESTADO", "ACTUALIZADO_EL"
    ]]);
  }
  return sh;
}

function leerMapaNominaYPlanilla_() {
  const ssNomina = SpreadsheetApp.openById(ART_CONFIG.NOMINA_SPREADSHEET_ID);
  const shNomina = ssNomina.getSheets()[0];
  const nomValues = shNomina.getDataRange().getValues();

  let headerIdx = -1;
  for (let r = 0; r < Math.min(10, nomValues.length); r++) {
    const rowStr = nomValues[r].map(c => String(c || "").trim().toUpperCase());
    if (rowStr.includes("CUIL") && rowStr.includes("LEGAJO")) {
      headerIdx = r;
      break;
    }
  }
  if (headerIdx === -1) {
    throw new Error("No se encontraron los encabezados LEGAJO/CUIL en la Nómina.");
  }

  const nomHeaders = nomValues[headerIdx].map(c => String(c || "").trim().toUpperCase());
  const idxLeg = nomHeaders.indexOf("LEGAJO");
  const idxApe = nomHeaders.indexOf("APELLIDO");
  const idxNom = nomHeaders.indexOf("NOMBRE");
  const idxFunc = nomHeaders.indexOf("FUNCION");
  const idxDep = nomHeaders.indexOf("DEPENDENCIA REAL");
  const idxSContr = nomHeaders.indexOf("S. CONTR.");
  const idxCuil = nomHeaders.indexOf("CUIL");

  const mapaNomina = {};
  let totalNomina = 0;
  let totalPerm = 0;

  for (let r = headerIdx + 1; r < nomValues.length; r++) {
    const row = nomValues[r];
    const cuil = String(row[idxCuil] || "").replace(/\D/g, "");
    if (!cuil || cuil.length < 10) continue;
    totalNomina++;
    const sContr = String(row[idxSContr] || "").trim().toUpperCase();
    // Auditar exclusivamente Planta Permanente (P. PERM.)
    if (!sContr.includes("PERM")) continue;
    totalPerm++;
    mapaNomina[cuil] = {
      legajo: String(row[idxLeg] || "").trim(),
      nombre: (String(row[idxApe] || "").trim() + " " + String(row[idxNom] || "").trim()).trim(),
      funcion: String(row[idxFunc] || "").trim(),
      dependencia: String(row[idxDep] || "").trim(),
      sContr: sContr || "-"
    };
  }

  const ssArt = SpreadsheetApp.openById(ART_CONFIG.ART_SPREADSHEET_ID);
  const shArt = ssArt.getSheetByName(ART_CONFIG.HOJA_ACTIVA);
  const cols = obtenerMapaColumnas(shArt);
  const artValues = shArt.getDataRange().getValues();

  const mapaPlanilla = {};
  for (let r = 1; r < artValues.length; r++) {
    const row = artValues[r];
    const cuil = String(row[cols.cuil] || "").replace(/\D/g, "");
    if (!cuil) continue;
    const estado = String(row[cols.estado] || "").trim().toUpperCase() || "PENDIENTE";
    if (!mapaPlanilla[cuil]) mapaPlanilla[cuil] = [];
    mapaPlanilla[cuil].push({
      fila: r + 1,
      estado: estado,
      legajo: String(row[cols.legajo] || "").trim(),
      nombre: String(row[cols.nombre] || "").trim(),
      fechaDenuncia: formatearFechaCelda(row[cols.marcaTemporal]),
      fechaResolucion: formatearFechaCelda(row[cols.fechaResolucion])
    });
  }

  return { ssArt, mapaNomina, totalNomina, totalPerm, mapaPlanilla };
}

function ejecutarCruceAuditoria_(ctx, registrosArt, fuente) {
  const { mapaNomina, totalNomina, totalPerm, mapaPlanilla } = ctx;
  const vistos = {};
  const hallazgos = [];
  const cuilsActivosArtNomina = {};
  let totalArt = 0;
  let enNomina = 0;
  let fueraDeNomina = 0;
  let noDenunciados = 0;
  let cerradosEnPlanilla = 0;
  let ok = 0;

  (registrosArt || []).forEach(reg => {
    const cuil = String(reg.cuil || "").replace(/\D/g, "");
    const siniestro = String(reg.siniestro || "").trim();
    if (!cuil) return;
    const clave = siniestro || (cuil + "|" + (reg.fSiniestro || ""));
    if (vistos[clave]) return;
    vistos[clave] = true;
    totalArt++;

    const persona = mapaNomina[cuil];
    if (!persona) {
      fueraDeNomina++;
      return;
    }

    enNomina++;
    cuilsActivosArtNomina[cuil] = true;
    const registrosSheet = mapaPlanilla[cuil] || [];
    const tieneAbierto = registrosSheet.some(x => x.estado === "CONTINUA" || x.estado === "PENDIENTE");

    let categoria = "OK";
    const filasStr = registrosSheet.map(x => "Fila " + x.fila + " (" + x.estado + ")").join(", ") || "Sin registro";

    if (!registrosSheet.length) {
      categoria = "NO_DENUNCIADO";
      noDenunciados++;
    } else if (!tieneAbierto) {
      categoria = "CERRADO_EN_PLANILLA";
      cerradosEnPlanilla++;
    } else {
      ok++;
    }

    hallazgos.push({
      categoria: categoria,
      siniestro: siniestro || "-",
      cuil: cuil,
      legajo: persona.legajo,
      nombre: reg.apellidoNombre || persona.nombre,
      sContr: persona.sContr,
      dependencia: persona.dependencia,
      fSiniestro: reg.fSiniestro || "-",
      estadoArt: reg.estado || "Activo",
      estadoPlanilla: filasStr
    });
  });

  // Detectar casos CONTINUA en planilla que ya no están en Sin Alta (solo si hay registros ART cargados)
  const posiblesAltas = [];
  if (totalArt > 0) {
    Object.keys(mapaPlanilla).forEach(cuil => {
      if (!mapaNomina[cuil] || cuilsActivosArtNomina[cuil]) return;
      mapaPlanilla[cuil].forEach(x => {
        if (x.estado === "CONTINUA") {
          posiblesAltas.push({
            fila: x.fila,
            cuil: cuil,
            nombre: mapaNomina[cuil].nombre,
            legajo: mapaNomina[cuil].legajo,
            dependencia: mapaNomina[cuil].dependencia
          });
        }
      });
    });
  }

  const orden = { NO_DENUNCIADO: 0, CERRADO_EN_PLANILLA: 1, OK: 2 };
  hallazgos.sort((a, b) => orden[a.categoria] - orden[b.categoria]);

  const tz = "America/Argentina/Buenos_Aires";
  return {
    ok: true,
    fuente: fuente,
    fechaAuditoria: Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm"),
    resumen: {
      totalNomina: totalNomina,
      totalPerm: totalPerm,
      totalArt: totalArt,
      enNomina: enNomina,
      fueraDeNomina: fueraDeNomina,
      noDenunciados: noDenunciados,
      cerradosEnPlanilla: cerradosEnPlanilla,
      ok: ok,
      posiblesAltas: posiblesAltas.length
    },
    hallazgos: hallazgos,
    posiblesAltas: posiblesAltas
  };
}

/**
 * Lee en vivo Nómina Dotación Pol. Pami II, Respuestas de formulario 3 y la pestaña puente ART_Sin_Alta_Vivo
 */
function apiAuditarEnVivoDesdeSheets() {
  const ctx = leerMapaNominaYPlanilla_();
  const shVivo = obtenerOCrearHojaArtVivo_(ctx.ssArt);
  const vivoValues = shVivo.getDataRange().getValues();
  const registros = [];
  let fechaSnapshot = "";

  for (let r = 1; r < vivoValues.length; r++) {
    const row = vivoValues[r];
    const cuil = String(row[2] || "").replace(/\D/g, "");
    if (!cuil || cuil.length < 10) continue;
    if (!fechaSnapshot && row[5]) fechaSnapshot = formatearFechaCelda(row[5]) || String(row[5]);
    registros.push({
      siniestro: String(row[0] || "").trim(),
      apellidoNombre: String(row[1] || "").trim(),
      cuil: cuil,
      fSiniestro: formatearFechaCelda(row[3]) || String(row[3] || "").trim(),
      estado: String(row[4] || "").trim()
    });
  }

  const res = ejecutarCruceAuditoria_(ctx, registros, "Google Sheets en vivo (solo P. PERM. + Respuestas + ART_Sin_Alta_Vivo)");
  res.fechaSnapshot = fechaSnapshot || "Sin datos cargados aún en ART_Sin_Alta_Vivo";
  return res;
}

/**
 * Cruza los siniestros "Sin Alta" exportados desde Provincia ART y los guarda en la pestaña puente ART_Sin_Alta_Vivo
 */
function apiAuditarNominaSinAlta(registrosArt) {
  if (!Array.isArray(registrosArt) || !registrosArt.length) {
    throw new Error("No se recibieron registros del archivo de Provincia ART.");
  }

  const ctx = leerMapaNominaYPlanilla_();
  const shVivo = obtenerOCrearHojaArtVivo_(ctx.ssArt);
  const tz = "America/Argentina/Buenos_Aires";
  const ahora = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm");

  if (shVivo.getLastRow() > 1) {
    shVivo.getRange(2, 1, shVivo.getLastRow() - 1, 6).clearContent();
  }
  const filasGuardar = registrosArt.map(r => [
    String(r.siniestro || ""),
    String(r.apellidoNombre || ""),
    String(r.cuil || "").replace(/\D/g, ""),
    String(r.fSiniestro || ""),
    String(r.estado || ""),
    ahora
  ]);
  if (filasGuardar.length) {
    shVivo.getRange(2, 1, filasGuardar.length, 6).setValues(filasGuardar);
  }

  const res = ejecutarCruceAuditoria_(ctx, registrosArt, "Excel Provincia ART guardado en ART_Sin_Alta_Vivo (solo P. PERM.)");
  res.fechaSnapshot = ahora;
  return res;
}

/**
 * Solicita al vigilante local en Windows ejecutar una sincronización en vivo con Provincia ART.
 * Escribe 'PENDIENTE|<fecha>' en Sync_Estado_ART!H2.
 */
function apiSolicitarSyncProvinciaArt() {
  const ss = SpreadsheetApp.openById(ART_CONFIG.ART_SPREADSHEET_ID);
  const nombre = ART_CONFIG.HOJA_SYNC_ESTADO || "Sync_Estado_ART";
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, 8).setValues([[
      "ULTIMA_EJECUCION", "PROCESADOS", "ALTA", "RECHAZO", "CONTINUA", "ERRORES", "MENSAJE", "SOLICITUD_WEB"
    ]]);
  } else if (String(sh.getRange(1, 8).getValue() || "").trim() === "") {
    sh.getRange(1, 8).setValue("SOLICITUD_WEB");
  }
  const tz = "America/Argentina/Buenos_Aires";
  const ahora = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");
  const valor = "PENDIENTE|" + ahora;
  sh.getRange(2, 8).setValue(valor);
  return { ok: true, solicitud: valor, fecha: ahora };
}

/**
 * Consulta el estado actual de sincronización y de la solicitud web (Sync_Estado_ART!A2:H2).
 */
function apiLeerEstadoSyncArt() {
  const ss = SpreadsheetApp.openById(ART_CONFIG.ART_SPREADSHEET_ID);
  const nombre = ART_CONFIG.HOJA_SYNC_ESTADO || "Sync_Estado_ART";
  const sh = ss.getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) {
    return { ok: true, existe: false, solicitudWeb: "" };
  }
  const row = sh.getRange(2, 1, 1, 8).getValues()[0];
  return {
    ok: true,
    existe: true,
    ultimaEjecucion: formatearFechaCelda(row[0]) || String(row[0] || "").trim(),
    procesados: Number(row[1] || 0),
    alta: Number(row[2] || 0),
    rechazo: Number(row[3] || 0),
    continua: Number(row[4] || 0),
    errores: Number(row[5] || 0),
    mensaje: String(row[6] || "").trim(),
    solicitudWeb: String(row[7] || "").trim()
  };
}

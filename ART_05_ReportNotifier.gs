/**
 * ART_05_ReportNotifier.gs — Reporte diario de evolución médica de casos ART (09:00 y 14:00)
 */
const REPORTE_CONFIG = {
  DESTINATARIO: "jmaguilera@pami.org.ar",
  PROP_SNAPSHOT: "ART_ULTIMO_SNAPSHOT_EVOLUCION_V1",
  SOLO_DIAS_HABILES: true
};

function enviarReporteEvolucionART() {
  const hoy = new Date();
  if (REPORTE_CONFIG.SOLO_DIAS_HABILES && (hoy.getDay() === 0 || hoy.getDay() === 6)) {
    return;
  }

  if (typeof actualizarSiniestrosContinuos === "function") {
    try {
      actualizarSiniestrosContinuos();
    } catch (e) {
      Logger.log("Aviso sync ART previo al reporte: " + e.message);
    }
  }

  if (typeof ejecutarSaneamientoYAuditoria === "function") {
    ejecutarSaneamientoYAuditoria();
  }

  const ss = SpreadsheetApp.openById("1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184");
  const sheet = ss.getSheetByName(ART_CONFIG.HOJA_ACTIVA);
  const cols = obtenerMapaColumnas(sheet);
  const values = sheet.getDataRange().getValues();

  const props = PropertiesService.getScriptProperties();
  const prevRaw = props.getProperty(REPORTE_CONFIG.PROP_SNAPSHOT);
  const previo = prevRaw ? JSON.parse(prevRaw) : {};

  const snapshotActual = {};
  const cambios = [];
  const activos = [];
  const conteo = { ALTA: 0, RECHAZO: 0, CONTINUA: 0, DUPLICADO: 0, PENDIENTE: 0 };

  for (let r = 1; r < values.length; r++) {
    const fila = r + 1;
    const row = values[r];
    const nombre = String(row[cols.nombre] || "").trim();
    const cuil = String(row[cols.cuil] || "").trim();
    if (!nombre && !cuil) continue;

    const aj = formatearFechaCelda(row[cols.fechaResolucion]);
    const ak = String(row[cols.estado] || "").trim().toUpperCase() || "PENDIENTE";
    const alTexto = String(row[cols.detalles] || "").trim();
    const alMapa = parsearDetallesProvincia(alTexto);

    conteo[ak] = (conteo[ak] || 0) + 1;

    const alHash = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, alTexto)
    );

    const registro = {
      fila,
      nombre,
      cuil,
      area: obtenerAreaReal(row, cols),
      aj,
      ak,
      alHash,
      diagnostico: alMapa["Diagnóstico"] || "-",
      prestador: alMapa["Prestador"] || "-",
      bajaMedica: alMapa["Baja Médica"] || "-",
      ultimoControl: alMapa["Fecha Último Control"] || "-",
      proximaConsulta: alMapa["Fecha Próxima Consulta"] || "-",
      probableAlta: limpiarNotaProbableAlta(alMapa["Fecha Probable de Alta"]),
      motivoRechazo: alMapa["Motivo Rechazo"] || ""
    };

    snapshotActual[fila] = {
      ak: registro.ak,
      aj: registro.aj,
      alHash: registro.alHash
    };

    const prev = previo[fila];
    if (prev && (prev.ak !== registro.ak || prev.aj !== registro.aj || prev.alHash !== registro.alHash)) {
      cambios.push({ estadoAnterior: prev.ak, actual: registro });
    }

    if (ak === "CONTINUA" || ak === "PENDIENTE") {
      activos.push(registro);
    }
  }

  props.setProperty(REPORTE_CONFIG.PROP_SNAPSHOT, JSON.stringify(snapshotActual));

  const fechaStr = Utilities.formatDate(hoy, "America/Argentina/Buenos_Aires", "dd/MM/yyyy HH:mm");
  const asunto = `[PAMI II - ART] Evolución diaria (${activos.length} activos / ${cambios.length} cambios) — ${fechaStr}`;

  MailApp.sendEmail({
    to: REPORTE_CONFIG.DESTINATARIO,
    subject: asunto,
    htmlBody: construirHtmlEvolucion(fechaStr, ss.getUrl(), cambios, activos, conteo, hoy)
  });
}

function construirHtmlEvolucion(fechaStr, urlPlanilla, cambios, activos, conteo, hoy) {
  const bloqueCambios = cambios.length
    ? `<h3>Modificaciones desde el último reporte (${cambios.length})</h3>
       <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;width:100%;font-size:13px;">
         <tr style="background:#fff2cc;">
           <th>Fila</th><th>Trabajador</th><th>Estado</th><th>Resolución (AJ)</th><th>Detalle actualizado</th>
         </tr>
         ${cambios.map(c => `
           <tr>
             <td>${c.actual.fila}</td>
             <td><b>${c.actual.nombre}</b><br><small>${c.actual.cuil} · ${c.actual.area}</small></td>
             <td>${c.estadoAnterior} → <b>${c.actual.ak}</b></td>
             <td>${c.actual.aj || "-"}</td>
             <td>${c.actual.diagnostico} | Últ. ctrl: ${c.actual.ultimoControl} | Próx: ${c.actual.proximaConsulta}${c.actual.motivoRechazo ? "<br><i>" + c.actual.motivoRechazo + "</i>" : ""}</td>
           </tr>`).join("")}
       </table>`
    : `<p style="color:#555;">Sin modificaciones de estado ni partes médicos nuevos respecto al corte anterior.</p>`;

  const filasActivos = activos.map(a => {
    const alerta = evaluarVencimiento(a.probableAlta, hoy);
    const estiloFila = alerta ? ` style="background:#fce8e6;"` : "";
    return `
      <tr${estiloFila}>
        <td>${a.fila}</td>
        <td><b>${a.nombre}</b><br><small>${a.area}</small></td>
        <td>${a.diagnostico}</td>
        <td>${a.bajaMedica}</td>
        <td>${a.ultimoControl}</td>
        <td>${a.proximaConsulta}</td>
        <td><b>${a.probableAlta}</b>${alerta ? " <small>(" + alerta + ")</small>" : ""}</td>
        <td><b>${a.ak}</b></td>
      </tr>`;
  }).join("");

  return `
    <div style="font-family:Arial,sans-serif;color:#222;max-width:920px;">
      <h2 style="color:#0b5394;margin-bottom:4px;">Evaluación Diaria de Siniestros ART — ${fechaStr}</h2>
      <p style="margin-top:0;">
        <b>Totales:</b> ${conteo.CONTINUA} CONTINUA | ${conteo.PENDIENTE} Pendientes | ${conteo.ALTA} ALTA | ${conteo.RECHAZO} RECHAZO | ${conteo.DUPLICADO} Duplicados
      </p>
      ${bloqueCambios}
      <h3 style="margin-top:20px;">Seguimiento activo caso por caso (${activos.length})</h3>
      <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;width:100%;font-size:12.5px;">
        <tr style="background:#eef4fa;">
          <th>Fila</th><th>Trabajador</th><th>Diagnóstico</th><th>Baja Médica</th><th>Últ. Control</th><th>Próx. Consulta</th><th>Probable Alta</th><th>Estado</th>
        </tr>
        ${filasActivos}
      </table>
      <p style="margin-top:14px;"><a href="${urlPlanilla}">Abrir planilla en Google Sheets</a></p>
    </div>
  `;
}

function limpiarNotaProbableAlta(valor) {
  if (!valor) return "-";
  return String(valor).split("*")[0].trim() || "-";
}

function evaluarVencimiento(fechaTexto, hoy) {
  const m = String(fechaTexto || "").match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return "";
  const dt = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  const base = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
  const diffDias = Math.round((dt - base) / 86400000);
  if (diffDias < 0) return "plazo vencido";
  if (diffDias === 0) return "vence hoy";
  if (diffDias <= 3) return `vence en ${diffDias}d`;
  return "";
}

function formatearFechaCelda(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "America/Argentina/Buenos_Aires", "dd/MM/yyyy");
  }
  return String(val || "").trim();
}

function instalarTriggersReporteART() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (["enviarReporteNovedadesART", "enviarReporteEvolucionART"].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });

  [9, 14].forEach(hora => {
    ScriptApp.newTrigger("enviarReporteEvolucionART")
      .timeBased()
      .everyDays(1)
      .atHour(hora)
      .nearMinute(0)
      .inTimezone("America/Argentina/Buenos_Aires")
      .create();
  });
}

/**
 * ============================================================================
 * SISTEMA INTEGRAL DE DENUNCIAS Y SEGUIMIENTO ART - PAMI II
 * Hoja activa exclusiva: "Respuestas de formulario 3"
 * ID Planilla: 1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184
 * ============================================================================
 * Columnas:
 * A (1, idx 0)  -> Marca temporal / Fecha denuncia
 * B (2, idx 1)  -> Correo electrónico del trabajador
 * C (3, idx 2)  -> Legajo
 * D (4, idx 3)  -> Apellido y Nombre
 * E (5, idx 4)  -> CUIL
 * N (14, idx 13)-> Área de Trabajo
 * AJ (36, idx 35)-> Fecha de Alta / Rechazo
 * AK (37, idx 36)-> Estado del siniestro (ALTA | RECHAZO | CONTINUA)
 * AL (38, idx 37)-> Detalles de provincia (Novedades ART)
 * AM (39)       -> Log Mail Empleado
 * AN (40)       -> Log Mail Jefe
 * AO (41)       -> Log Tarjeta Reloj
 * ============================================================================
 */

const SPREADSHEET_ID = "1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184";
const NOMBRE_HOJA = "Respuestas de formulario 3";

// ============================================================
// MENÚ SUPERIOR PERSONALIZADO
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏥 ART Automatización')
    .addItem('Sincronizar Casos CONTINUA con ART', 'actualizarSiniestrosContinuos')
    .addSeparator()
    .addItem('Configurar Credenciales ART', 'configurarCredenciales')
    .addToUi();
}

// ============================================================
// FLUJO 1: Envío de Formulario (Nueva Denuncia)
// ============================================================
function alEnviarFormulario(e) {
  if (!e) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== NOMBRE_HOJA) return;

  const row = e.range.getRow();
  const fecha = e.range.getValues()[0][0]; // Col A (Fecha)
  const emailTrab = e.values[1];           // Col B (Correo)
  const legajo = e.values[2];              // Col C (Legajo)
  const nombre = e.values[3];              // Col D (Nombre)
  const area = e.values[13];               // Col N (Área de Trabajo)

  procesarEnvioDenuncia(sheet, row, nombre, emailTrab, area);
  marcarTarjetaReloj(sheet, legajo, fecha, fecha, "Código 97 ART", row);
  auditarYConsultarFila_(sheet, row);
}

// ============================================================
// FLUJO 2: Edición Manual en Planilla (Alta / Rechazo)
// ============================================================
function onEditInstalable(e) {
  if (!e) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== NOMBRE_HOJA) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row <= 1) return; // Omitir encabezados

  const data = sheet.getRange(row, 1, 1, 42).getValues()[0];

  // Re-envío si se edita el correo (Col B = 2)
  if (col === 2) {
    procesarEnvioDenuncia(sheet, row, data[3], data[1], data[13]);
  }

  // Si se ingresa o modifica CUIL (Col E = 5) en una fila nueva o pendiente, auditar y consultar ART
  if (col === 5) {
    auditarYConsultarFila_(sheet, row);
  }

  // Columnas AJ (36) o AK (37)
  if (col === 36 || col === 37) {
    const estado = String(data[36] || '').trim().toUpperCase(); // Col AK
    const fechaAlta = data[35];                                 // Col AJ
    if (!fechaAlta || fechaAlta === "NO") return;

    const legajo = data[2];       // Col C (Legajo)
    const fechaInicio = data[0];  // Col A (Fecha de la denuncia)

    const tz = SpreadsheetApp.openById(SPREADSHEET_ID).getSpreadsheetTimeZone();
    const fechaAltaStr = Utilities.formatDate(new Date(fechaAlta), tz, "dd/MM/yyyy");

    if (estado === "ALTA") {
      marcarTarjetaReloj(sheet, legajo, fechaInicio, fechaAlta, "97 ART hasta " + fechaAltaStr, row);
      procesarEstado(sheet, row, data);
    } else if (estado === "RECHAZO") {
      marcarTarjetaReloj(sheet, legajo, fechaInicio, fechaAlta, "Rechazo ART hasta " + fechaAltaStr, row);
      procesarEstado(sheet, row, data);
    }
  }
}

// ============================================================
// MARCACIÓN EN TARJETA RELOJ (Archivos externos mensuales)
// ============================================================
function marcarTarjetaReloj(sheet, legajo, fechaInicio, fechaFin, leyenda, row) {
  const ssActual = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ssActual.getSpreadsheetTimeZone();

  const hojaConfig = ssActual.getSheetByName("Config_meses");
  if (!hojaConfig) {
    if (row) registrarLog(sheet, row, 41, "ERROR: falta hoja 'Config_meses'");
    return;
  }
  const datosConfig = hojaConfig.getDataRange().getValues();

  const fInicio = new Date(fechaInicio);
  const fFin = new Date(fechaFin);
  const legajoNorm = String(legajo).trim().replace(/^0+/, "");

  let celdasMarcadas = 0;
  let archivosFaltantes = [];
  let legajoNoEncontrado = false;
  const cacheArchivos = {};

  let fechaActual = new Date(fInicio);
  fechaActual.setHours(0, 0, 0, 0);
  const fFinNorm = new Date(fFin);
  fFinNorm.setHours(0, 0, 0, 0);

  while (fechaActual <= fFinNorm) {
    const m = fechaActual.getMonth() + 1;
    const a = fechaActual.getFullYear();
    const strDia = Utilities.formatDate(fechaActual, tz, "yyyy-MM-dd");

    for (let i = 1; i < datosConfig.length; i++) {
      if (datosConfig[i][0] != m || datosConfig[i][1] != a) continue;

      const ssId = extraerSpreadsheetId(datosConfig[i][2]);
      let hojaMes = cacheArchivos[ssId];

      if (hojaMes === undefined) {
        try {
          const ssExterno = SpreadsheetApp.openById(ssId);
          hojaMes = ssExterno.getSheetByName("Otras Causales");
          if (!hojaMes) {
            archivosFaltantes.push(ssId + " (sin pestaña 'Otras Causales')");
            cacheArchivos[ssId] = null;
            continue;
          }
          cacheArchivos[ssId] = hojaMes;
        } catch (err) {
          archivosFaltantes.push(ssId + " (" + err.message + ")");
          cacheArchivos[ssId] = null;
          continue;
        }
      }
      if (!hojaMes) continue;

      const datos = hojaMes.getDataRange().getValues();
      let filaLegajo = -1;
      for (let f = 0; f < datos.length; f++) {
        const legajoHoja = String(datos[f][0]).trim().replace(/^0+/, "");
        if (legajoHoja === legajoNorm) { filaLegajo = f; break; }
      }
      if (filaLegajo === -1) { legajoNoEncontrado = true; continue; }

      for (let c = 2; c < datos[0].length; c++) {
        const celda = datos[0][c];
        if (!(celda instanceof Date) && isNaN(new Date(celda).getTime())) continue;
        const strCol = Utilities.formatDate(new Date(celda), tz, "yyyy-MM-dd");
        if (strCol === strDia) {
          hojaMes.getRange(filaLegajo + 1, c + 1).setValue(leyenda);
          celdasMarcadas++;
        }
      }
    }
    fechaActual.setDate(fechaActual.getDate() + 1);
  }

  if (!row) return;

  if (celdasMarcadas > 0) {
    registrarLog(sheet, row, 41, leyenda + " (" + celdasMarcadas + " día/s marcados)");
  } else if (archivosFaltantes.length > 0) {
    registrarLog(sheet, row, 41, "ERROR: no se pudo abrir tarjeta reloj: " + archivosFaltantes.join(" | "));
  } else if (legajoNoEncontrado) {
    registrarLog(sheet, row, 41, "ERROR: legajo " + legajo + " no encontrado en 'Otras Causales'");
  } else {
    registrarLog(sheet, row, 41, "ERROR: 0 días marcados - revisar Config_meses/fechas");
  }
}

// ============================================================
// CORREOS: Recepción de Denuncia (Empleado y Jefe)
// ============================================================
function procesarEnvioDenuncia(sheet, row, nombre, emailTrab, area) {
  const emailJefe = buscarEmailJefe(area);

  const htmlEmpleado = `
    <div style="max-width:600px;font-family:Arial,sans-serif;">
      <div style="background:#1a5276;color:#fff;padding:14px 20px;">
        <h2 style="margin:0;font-size:18px;">Recepción de Denuncia</h2>
      </div>
      <div style="padding:20px;border:1px solid #ddd;border-top:none;">
        <p>Estimado/a <strong>${nombre}</strong>,</p>
        <p>Hemos recibido tu denuncia de accidente de trabajo o enfermedad profesional.</p>
        <p>Recordá que la realización de la denuncia implica una <strong>baja laboral</strong> hasta que la ART te realice los estudios correspondientes, te evalúe y/o te otorgue el alta médica.</p>
        <p>Por ello, te sugerimos que te comuniques cuanto antes con la ART al <strong>0800-333-1278</strong>, para que te deriven con un prestador.</p>
        <p>Saludos cordiales.<br><strong>Departamento de Recursos Humanos – PAMI</strong></p>
      </div>
    </div>`;

  const htmlJefe = `
    <div style="max-width:600px;font-family:Arial,sans-serif;">
      <div style="background:#1a5276;color:#fff;padding:14px 20px;">
        <h2 style="margin:0;font-size:18px;">Notificación de Denuncia</h2>
      </div>
      <div style="padding:20px;border:1px solid #ddd;border-top:none;">
        <p>Estimado/a responsable,</p>
        <p>Te informamos que el trabajador <strong>${nombre}</strong> ha realizado una denuncia de accidente de trabajo o enfermedad profesional.</p>
        <p>Recordá que, a partir de esta denuncia, el trabajador se encuentra en <strong>baja laboral</strong> hasta que la ART le realice los estudios correspondientes, lo evalúe y/o le otorgue el alta médica.</p>
        <p>Cuando la ART nos comunique las novedades del siniestro, recibirás otro correo con el alta o el rechazo, para que puedas volver a programar a tu colaborador.</p>
        <p>Saludos cordiales.<br><strong>Departamento de Recursos Humanos – PAMI</strong></p>
      </div>
    </div>`;

  try {
    if (!emailTrab) throw new Error("Email vacío");
    MailApp.sendEmail({
      to: emailTrab,
      subject: `Recepción de denuncia de accidente de trabajo / enfermedad profesional – ${nombre} – del día de hoy.`,
      htmlBody: htmlEmpleado
    });
    registrarLog(sheet, row, 39, "Mail a empleado enviado");
  } catch (err) {
    registrarLog(sheet, row, 39, "ERROR: " + err.message);
  }

  try {
    if (!emailJefe) throw new Error("Sin jefe/s configurado/s para área: " + area);
    MailApp.sendEmail({
      to: emailJefe,
      subject: `Notificación de denuncia de accidente de trabajo / enfermedad profesional – ${nombre}`,
      htmlBody: htmlJefe
    });
    registrarLog(sheet, row, 40, "Mail jefe enviado");
  } catch (err) {
    registrarLog(sheet, row, 40, "ERROR: " + err.message);
  }
}

// ============================================================
// CORREOS: Resolución (ALTA / RECHAZO)
// ============================================================
function procesarEstado(sheet, row, data) {
  const estado = String(data[36]).trim().toUpperCase(); // Col AK
  const nombre = data[3];                               // Col D
  const emailTrab = data[1];                            // Col B
  const area = data[13];                                // Col N
  const emailJefe = buscarEmailJefe(area);

  const tz = SpreadsheetApp.openById(SPREADSHEET_ID).getSpreadsheetTimeZone();
  const fechaAlta = new Date(data[35]);                 // Col AJ
  const fechaAltaStr = Utilities.formatDate(fechaAlta, tz, "dd/MM/yyyy");

  const fechaReintegro = new Date(fechaAlta);
  fechaReintegro.setDate(fechaReintegro.getDate() + 1);
  const fechaReintegroStr = Utilities.formatDate(fechaReintegro, tz, "dd/MM/yyyy");

  const esAlta = estado === "ALTA";
  const color = esAlta ? "#1e8449" : "#c0392b";
  const etiqueta = esAlta ? "ALTA" : "RECHAZO";

  let htmlEmpleado, subjectEmpleado;
  if (esAlta) {
    subjectEmpleado = `Alta de denuncia de accidente de trabajo / enfermedad profesional – ${nombre}`;
    htmlEmpleado = `
      <div style="max-width:600px;font-family:Arial,sans-serif;">
        <div style="background:${color};color:#fff;padding:14px 20px;">
          <h2 style="margin:0;font-size:18px;">Alta de Denuncia</h2>
        </div>
        <div style="padding:20px;border:1px solid #ddd;border-top:none;">
          <p>Estimado/a <strong>${nombre}</strong>,</p>
          <p>Hemos recibido el <strong>ALTA</strong> de tu denuncia de accidente de trabajo o enfermedad profesional.</p>
          <p>Tu cobertura por parte de la ART es hasta el día <strong>${fechaAltaStr}</strong> inclusive, por lo que deberás reintegrarte al trabajo el día <strong>${fechaReintegroStr}</strong>.</p>
          <p>Saludos cordiales.<br><strong>Departamento de Recursos Humanos – PAMI</strong></p>
        </div>
      </div>`;
  } else {
    subjectEmpleado = `Rechazo de denuncia de accidente de trabajo / enfermedad profesional – ${nombre}`;
    htmlEmpleado = `
      <div style="max-width:600px;font-family:Arial,sans-serif;">
        <div style="background:${color};color:#fff;padding:14px 20px;">
          <h2 style="margin:0;font-size:18px;">Rechazo de Denuncia</h2>
        </div>
        <div style="padding:20px;border:1px solid #ddd;border-top:none;">
          <p>Estimado/a <strong>${nombre}</strong>,</p>
          <p>Hemos recibido el <strong>RECHAZO</strong> de tu denuncia de accidente de trabajo o enfermedad profesional.</p>
          <p>Tu cobertura por parte de la ART es hasta el día <strong>${fechaAltaStr}</strong> inclusive, por lo que deberás reintegrarte al trabajo el día <strong>${fechaReintegroStr}</strong>.</p>
          <p>Si no estás en condiciones de hacerlo, deberás solicitar parte por enfermedad.</p>
          <p>Al ser tu denuncia rechazada, lamentablemente tus ausencias y días no serán reconocidos ni abonados por la ART. Te sugerimos consultar en la <strong>Superintendencia de Riesgos del Trabajo</strong> para impugnar el rechazo impuesto por la ART.</p>
          <p>Para justificar tus días de ausencia en PAMI, te sugerimos que nos envíes certificados médicos, constancias de atención, indicaciones de rehabilitación y/o resultados de estudios realizados durante este período de ausencia.</p>
          <p>Saludos cordiales.<br><strong>Departamento de Recursos Humanos – PAMI</strong></p>
        </div>
      </div>`;
  }

  try {
    if (!emailTrab) throw new Error("Email vacío");
    MailApp.sendEmail({ to: emailTrab, subject: subjectEmpleado, htmlBody: htmlEmpleado });
    registrarLog(sheet, row, 39, "Mail a empleado enviado");
  } catch (err) {
    registrarLog(sheet, row, 39, "ERROR: " + err.message);
  }

  const subjectJefe = `Notificación de ${etiqueta} – ${nombre} – Reintegro al trabajo ${fechaReintegroStr}`;
  const htmlJefe = `
    <div style="max-width:600px;font-family:Arial,sans-serif;">
      <div style="background:${color};color:#fff;padding:14px 20px;">
        <h2 style="margin:0;font-size:18px;">Notificación de ${etiqueta}</h2>
      </div>
      <div style="padding:20px;border:1px solid #ddd;border-top:none;">
        <p>Estimado/a responsable,</p>
        <p>Te informamos que el trabajador <strong>${nombre}</strong> ha recibido el <strong>${etiqueta}</strong> de su denuncia de accidente de trabajo o enfermedad profesional.</p>
        <p>Su cobertura por parte de la ART es hasta el día <strong>${fechaAltaStr}</strong> inclusive, por lo que deberá reintegrarse al trabajo el día <strong>${fechaReintegroStr}</strong>.</p>
        <p>Saludos cordiales.<br><strong>Departamento de Recursos Humanos – PAMI</strong></p>
      </div>
    </div>`;

  try {
    if (!emailJefe) throw new Error("Sin jefe/s configurado/s para área: " + area);
    MailApp.sendEmail({ to: emailJefe, subject: subjectJefe, htmlBody: htmlJefe });
    registrarLog(sheet, row, 40, "Mail jefe enviado");
  } catch (err) {
    registrarLog(sheet, row, 40, "ERROR: " + err.message);
  }
}

// ============================================================
// AUTOMATIZACIÓN PROVINCIA ART (Consulta Web en la hoja nueva)
// ============================================================
function actualizarSiniestrosContinuos() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(NOMBRE_HOJA);
  
  if (!sheet) {
    const msg = `Error: No se encontró la hoja '${NOMBRE_HOJA}'.`;
    try { if (SpreadsheetApp.getActiveSpreadsheet()) SpreadsheetApp.getUi().alert(msg); } catch (e) {}
    return { ok: false, procesados: 0, mensaje: msg };
  }

  const data = sheet.getDataRange().getValues();
  const props = PropertiesService.getUserProperties();
  const usuario = props.getProperty('ART_USER') || "jmaguilera@pami.org.ar";
  const password = props.getProperty('ART_PASS');

  if (!usuario || !password) {
    const msg = "Sin credenciales ART_PASS guardadas en UserProperties (menú 🏥 ART Automatización → Configurar Credenciales ART).";
    try { if (SpreadsheetApp.getActiveSpreadsheet()) SpreadsheetApp.getUi().alert(msg); } catch (e) {}
    return { ok: false, procesados: 0, mensaje: msg };
  }

  const cookies = loginART(usuario, password);
  if (!cookies) {
    const msg = "No se pudo autenticar en Provincia ART desde Apps Script (el portal web no expone /login REST o rechazó la sesión).";
    try { if (SpreadsheetApp.getActiveSpreadsheet()) SpreadsheetApp.getUi().alert(msg); } catch (e) {}
    return { ok: false, procesados: 0, mensaje: msg };
  }

  let procesados = 0;

  for (let i = 1; i < data.length; i++) {
    const cuil = String(data[i][4] || '').replace(/\D/g, ''); // Col E (CUIL)
    const estadoActual = String(data[i][36] || '').trim().toUpperCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");

    // Omitir si ya está cerrado o duplicado
    if (!cuil || estadoActual === 'ALTA' || estadoActual === 'RECHAZO' || estadoActual === 'DUPLICADO') {
      continue;
    }

    // Filtrar solo casos en CONTINUA o filas nuevas sin estado
    if (estadoActual.includes('CONTINUA') || estadoActual === 'PENDIENTE' || estadoActual === '') {
      const resultado = consultarSiniestroPorCUIL(cuil, cookies);
      if (resultado) {
        // AJ (36): Fecha resolución
        if (resultado.fechaResolucion) {
          sheet.getRange(i + 1, 36).setValue(resultado.fechaResolucion);
        } else {
          sheet.getRange(i + 1, 36).setValue("NO");
        }

        // AK (37): Estado normalizado
        sheet.getRange(i + 1, 37).setValue(resultado.estadoNormalizado);

        // AL (38): Novedades detalladas
        sheet.getRange(i + 1, 38).setValue(resultado.novedadesDetalladas);

        // Si se determinó Alta o Rechazo, disparar avisos y tarjeta reloj
        if (resultado.estadoNormalizado === 'ALTA' || resultado.estadoNormalizado === 'RECHAZO') {
          const rowData = sheet.getRange(i + 1, 1, 1, 42).getValues()[0];
          const legajo = rowData[2];       // Col C
          const fechaInicio = rowData[0];  // Col A
          const tz = ss.getSpreadsheetTimeZone();
          const fStr = Utilities.formatDate(new Date(resultado.fechaResolucion), tz, "dd/MM/yyyy");
          const etiqueta = resultado.estadoNormalizado === 'ALTA' ? "97 ART hasta " : "Rechazo ART hasta ";

          marcarTarjetaReloj(sheet, legajo, fechaInicio, resultado.fechaResolucion, etiqueta + fStr, i + 1);
          procesarEstado(sheet, i + 1, rowData);
        }

        procesados++;
      }
      Utilities.sleep(500);
    }
  }

  const msgOk = `Sincronización finalizada. Casos actualizados: ${procesados}`;
  try {
    if (SpreadsheetApp.getActiveSpreadsheet()) {
      SpreadsheetApp.getActiveSpreadsheet().toast(msgOk, "Completado", 6);
    }
  } catch (e) {}
  return { ok: true, procesados: procesados, mensaje: msgOk };
}

// ============================================================
// FUNCIONES AUXILIARES
// ============================================================
function buscarEmailJefe(area) {
  const hoja = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Config_areas");
  if (!hoja) return null;

  const datos = hoja.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim().toLowerCase() === String(area).trim().toLowerCase()) {
      return datos[i][1];
    }
  }
  return null;
}

function registrarLog(sheet, row, col, msg) {
  if (sheet) sheet.getRange(row, col).setValue(msg);
}

function extraerSpreadsheetId(valor) {
  const str = String(valor).trim();
  const match = str.match(/[-\w]{25,}/);
  return match ? match[0] : str;
}

function configurarCredenciales() {
  const ui = SpreadsheetApp.getUi();
  const userResp = ui.prompt('Usuario ART', 'Ingresá tu usuario de Provincia ART:', ui.ButtonSet.OK_CANCEL);
  if (userResp.getSelectedButton() !== ui.Button.OK) return;

  const passResp = ui.prompt('Contraseña ART', 'Ingresá tu contraseña de Provincia ART:', ui.ButtonSet.OK_CANCEL);
  if (passResp.getSelectedButton() !== ui.Button.OK) return;

  const props = PropertiesService.getUserProperties();
  props.setProperty('ART_USER', userResp.getResponseText().trim());
  props.setProperty('ART_PASS', passResp.getResponseText().trim());

  ui.alert('Credenciales guardadas correctamente.');
}

function loginART(user, pass) {
  const urlLogin = 'https://www.provinciart.com.ar/login';
  try {
    const response = UrlFetchApp.fetch(urlLogin, {
      method: 'post',
      payload: { usuario: user, password: pass },
      followRedirects: false,
      muteHttpExceptions: true
    });
    const headers = response.getAllHeaders();
    if (headers['Set-Cookie']) {
      const cookies = headers['Set-Cookie'];
      return Array.isArray(cookies) ? cookies.join('; ') : cookies;
    }
    return null;
  } catch (e) {
    Logger.log('Error login ART: ' + e);
    return null;
  }
}

function consultarSiniestroPorCUIL(cuil, cookies) {
  const urlConsulta = `https://www.provinciart.com.ar/api/siniestros?cuil=${cuil}`;
  try {
    const response = UrlFetchApp.fetch(urlConsulta, {
      method: 'get',
      headers: { Cookie: cookies, 'User-Agent': 'Mozilla/5.0' },
      muteHttpExceptions: true
    });
    if (response.getResponseCode() !== 200) return null;

    const data = JSON.parse(response.getContentText());
    if (!data.siniestros || data.siniestros.length === 0) return null;

    data.siniestros.sort((a, b) => new Date(b.fechaSiniestro) - new Date(a.fechaSiniestro));
    const ultimo = data.siniestros[0];

    const fechaAlta = ultimo.fechaAlta || '';
    const fechaRechazo = ultimo.fechaRechazo || '';
    const estadoRaw = String(ultimo.estadoSiniestro || '').toUpperCase();

    let estadoFinal = 'CONTINUA';
    if (estadoRaw.includes('ALTA') || Boolean(fechaAlta)) estadoFinal = 'ALTA';
    else if (estadoRaw.includes('RECHAZ') || Boolean(fechaRechazo)) estadoFinal = 'RECHAZO';

    return {
      fechaResolucion: fechaAlta || fechaRechazo || '',
      estadoNormalizado: estadoFinal,
      novedadesDetalladas: [
        `Diagnóstico: ${ultimo.diagnostico || '-'}`,
        `Baja Médica: ${ultimo.fechaBaja || '-'}`,
        `Tratamiento: ${ultimo.tratamiento || '-'}`,
        `Gravedad: ${ultimo.gravedad || '-'}`,
        `Último Control: ${ultimo.ultimoControl || '-'}`,
        `Probable Alta: ${ultimo.fechaProbableAlta || '-'}`
      ].join(' | ')
    };
  } catch (e) {
    Logger.log(`Error CUIL ${cuil}: ` + e);
    return null;
  }
}

function test_Autorizacion() {
  Logger.log("Permisos verificados correctamente.");
}

function auditarYConsultarFila_(sheet, row) {
  try {
    if (typeof ejecutarSaneamientoYAuditoria === "function") {
      ejecutarSaneamientoYAuditoria();
    }
    const cuil = String(sheet.getRange(row, 5).getValue() || '').replace(/\D/g, '');
    const estadoActual = String(sheet.getRange(row, 37).getValue() || '').trim().toUpperCase();
    if (!cuil || ['ALTA', 'RECHAZO', 'DUPLICADO'].includes(estadoActual)) return;

    const props = PropertiesService.getUserProperties();
    const usuario = props.getProperty('ART_USER') || "jmaguilera@pami.org.ar";
    const password = props.getProperty('ART_PASS');
    if (!usuario || !password) return;

    const cookies = loginART(usuario, password);
    if (!cookies) return;

    const resultado = consultarSiniestroPorCUIL(cuil, cookies);
    if (resultado) {
      sheet.getRange(row, 36).setValue(resultado.fechaResolucion || "NO");
      sheet.getRange(row, 37).setValue(resultado.estadoNormalizado);
      sheet.getRange(row, 38).setValue(resultado.novedadesDetalladas);
    }
  } catch (err) {
    Logger.log("Error en auditarYConsultarFila_ (fila " + row + "): " + err.message);
  }
}

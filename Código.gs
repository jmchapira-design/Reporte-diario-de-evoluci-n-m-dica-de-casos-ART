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
 * Actualización 22/12/2026 (Opción B — Seguimiento provisorio + limpieza):
 * - Parser estricto parsearFechaAR() (soporta Date, DD/MM/YYYY y YYYY-MM-DD).
 * - Optimización en lote (1 lectura + 1 escritura por mes) en marcarTarjetaReloj().
 * - Casos CONTINUA se marcan día a día (inicio..hoy) con "ART en curso (pend.)"
 *   sin pisar anotaciones manuales de RRHH.
 * - Al cerrar como ALTA o RECHAZO se sobrescribe inicio..fechaCierre con la
 *   leyenda definitiva y se limpian automáticamente días posteriores (hasta hoy)
 *   que hayan quedado con marcas provisorias de ART.
 * - Trigger horario sincronizarCierresATarjetaReloj() idempotente para cubrir
 *   cierres escritos por API externa (sync_provincia_art.py).
 * ============================================================================
 */

const SPREADSHEET_ID = "1K_BZQS-7CfsygD9d8V8UudWN6gMqaCdnfufA9D5P184";
const NOMBRE_HOJA = "Respuestas de formulario 3";
const LEYENDA_EN_CURSO = "ART en curso (pend.)";

// ============================================================
// MENÚ SUPERIOR PERSONALIZADO
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏥 ART Automatización')
    .addItem('Sincronizar Casos a Tarjeta Reloj', 'sincronizarCierresATarjetaReloj')
    .addItem('Instalar Trigger Horario Tarjeta Reloj', 'instalarTriggerTarjetaReloj')
    .addSeparator()
    .addItem('Sincronizar Casos CONTINUA con ART', 'actualizarSiniestrosContinuos')
    .addSeparator()
    .addItem('Configurar Credenciales ART', 'configurarCredenciales')
    .addToUi();
}

// ============================================================
// UTILIDADES DE FECHA, LEGAJO Y ETIQUETAS PROVISORIAS
// ============================================================
function parsearFechaAR(valor) {
  if (valor === null || valor === undefined || valor === "") return null;

  if (valor instanceof Date) {
    if (isNaN(valor.getTime())) return null;
    return new Date(valor.getFullYear(), valor.getMonth(), valor.getDate());
  }

  const s = String(valor).trim();
  if (!s || /^no$/i.test(s) || /^sin_fecha$/i.test(s) || s === "-") return null;

  // Formato DD/MM/YYYY (con hora opcional)
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s.*)?$/);
  if (m) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10) - 1;
    const y = parseInt(m[3], 10);
    const dt = new Date(y, mo, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo && dt.getDate() === d) return dt;
    return null;
  }

  // Formato YYYY-MM-DD (ISO, con T/hora opcional)
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (m) {
    const y = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10) - 1;
    const d = parseInt(m[3], 10);
    const dt = new Date(y, mo, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo && dt.getDate() === d) return dt;
    return null;
  }

  // Fallback seguro
  const dt = new Date(s);
  if (isNaN(dt.getTime())) return null;
  return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
}

function normalizarLegajo_(val) {
  return String(val === null || val === undefined ? "" : val)
    .trim()
    .replace(/\.0+$/, "")
    .replace(/^0+/, "");
}

function esCeldaProvisoriaART_(valor) {
  const s = String(valor === null || valor === undefined ? "" : valor).trim();
  if (!s) return false;
  return /^ART en curso/i.test(s) || /^C[oó]digo 97 ART$/i.test(s);
}

function obtenerHoySinHora_() {
  const ahora = new Date();
  return new Date(ahora.getFullYear(), ahora.getMonth(), ahora.getDate());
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
  marcarTarjetaReloj(sheet, legajo, fecha, fecha, LEYENDA_EN_CURSO, row, null, { soloSiVacioOProvisorio: true });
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
    const fAlta = parsearFechaAR(data[35]);                     // Col AJ
    if (!fAlta) return;

    const legajo = data[2];       // Col C (Legajo)
    const fechaInicio = data[0];  // Col A (Fecha de la denuncia)

    const tz = SpreadsheetApp.openById(SPREADSHEET_ID).getSpreadsheetTimeZone();
    const fechaAltaStr = Utilities.formatDate(fAlta, tz, "dd/MM/yyyy");

    if (estado === "ALTA") {
      marcarTarjetaReloj(sheet, legajo, fechaInicio, fAlta, "97 ART hasta " + fechaAltaStr, row, null, { limpiarPosteriores: true });
      procesarEstado(sheet, row, data);
    } else if (estado === "RECHAZO") {
      marcarTarjetaReloj(sheet, legajo, fechaInicio, fAlta, "Rechazo ART hasta " + fechaAltaStr, row, null, { limpiarPosteriores: true });
      procesarEstado(sheet, row, data);
    }
  }
}

// ============================================================
// RECONCILIADOR IDEMPOTENTE (Opción B: Cierres + CONTINUA provisorio)
// ============================================================
function sincronizarCierresATarjetaReloj() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(NOMBRE_HOJA);
  if (!sheet) {
    Logger.log("ERROR: No se encontró la hoja '" + NOMBRE_HOJA + "'.");
    return { ok: false, revisados: 0, actualizados: 0, continuaActualizados: 0, errores: 1 };
  }

  const tz = ss.getSpreadsheetTimeZone();
  const hoy = obtenerHoySinHora_();
  const hoyStr = Utilities.formatDate(hoy, tz, "dd/MM/yyyy");
  const data = sheet.getDataRange().getValues();
  const cacheHojas = {};

  let revisados = 0;
  let actualizados = 0;
  let continuaActualizados = 0;
  let errores = 0;

  for (let i = 1; i < data.length; i++) {
    const rowNum = i + 1;
    const row = data[i];
    const legajo = row[2];       // Col C
    const fechaInicio = row[0];  // Col A
    const estado = String(row[36] || "").trim().toUpperCase(); // Col AK
    const logActual = String(row[40] || "").trim(); // Col AO

    // 1. Casos cerrados: ALTA / RECHAZO
    if (estado === "ALTA" || estado === "RECHAZO") {
      revisados++;
      const prefijoEsperado = estado === "ALTA" ? "97 ART hasta " : "Rechazo ART hasta ";
      if (logActual.indexOf(prefijoEsperado) === 0 && !logActual.includes("ERROR")) {
        continue; // Ya consolidado en Tarjeta Reloj
      }

      const fFin = parsearFechaAR(row[35]); // Col AJ
      if (!fFin) continue;

      const fFinStr = Utilities.formatDate(fFin, tz, "dd/MM/yyyy");
      const leyenda = prefijoEsperado + fFinStr;

      const res = marcarTarjetaReloj(
        sheet, legajo, fechaInicio, fFin, leyenda, rowNum, cacheHojas,
        { limpiarPosteriores: true }
      );
      if (res && res.ok) actualizados++;
      else errores++;
      continue;
    }

    // 2. Casos abiertos: CONTINUA (provisorio inicio..hoy sin pisar cargas manuales)
    if (estado === "CONTINUA") {
      const marcaDia = `${LEYENDA_EN_CURSO} al ${hoyStr}`;
      if (logActual.indexOf(marcaDia) === 0 && !logActual.includes("ERROR")) {
        continue; // Ya actualizado hoy
      }

      const res = marcarTarjetaReloj(
        sheet, legajo, fechaInicio, hoy, LEYENDA_EN_CURSO, rowNum, cacheHojas,
        { soloSiVacioOProvisorio: true, etiquetaLog: marcaDia }
      );
      if (res && res.ok) continuaActualizados++;
      else errores++;
    }
  }

  const resumen = `Tarjeta Reloj: ${actualizados} cierre/s, ${continuaActualizados} CONTINUA provisorio/s, ${errores} error/es (de ${revisados} cerrado/s).`;
  Logger.log(resumen);
  try {
    if (SpreadsheetApp.getActiveSpreadsheet()) {
      SpreadsheetApp.getActiveSpreadsheet().toast(resumen, "Tarjeta Reloj", 6);
    }
  } catch (e) {}

  return { ok: errores === 0, revisados, actualizados, continuaActualizados, errores, mensaje: resumen };
}

function instalarTriggerTarjetaReloj() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "sincronizarCierresATarjetaReloj") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("sincronizarCierresATarjetaReloj")
    .timeBased()
    .everyHours(1)
    .create();

  const msg = "Trigger horario instalado para sincronizarCierresATarjetaReloj() (Opción B: provisorios CONTINUA + limpieza al cierre).";
  Logger.log(msg);
  try {
    if (SpreadsheetApp.getActiveSpreadsheet()) {
      SpreadsheetApp.getUi().alert(msg);
    }
  } catch (e) {}
}

// ============================================================
// CARGA / CACHÉ DE HOJAS "Otras Causales"
// ============================================================
function cargarMapaMesId_(ssActual) {
  const hojaConfig = ssActual.getSheetByName("Config_meses");
  if (!hojaConfig) return null;
  const datosConfig = hojaConfig.getDataRange().getValues();
  const mapaMesId = {};
  for (let i = 1; i < datosConfig.length; i++) {
    const mes = Number(datosConfig[i][0]);
    const anio = Number(datosConfig[i][1]);
    const id = extraerSpreadsheetId(datosConfig[i][2]);
    if (mes && anio && id) {
      mapaMesId[`${anio}-${mes}`] = id;
    }
  }
  return mapaMesId;
}

function obtenerEntradaMes_(ssId, cache, tz, archivosFaltantes) {
  let entrada = cache[ssId];
  if (entrada !== undefined) return entrada;

  try {
    const ssExterno = SpreadsheetApp.openById(ssId);
    const hojaMes = ssExterno.getSheetByName("Otras Causales");
    if (!hojaMes) {
      archivosFaltantes.push(ssId + " (sin pestaña 'Otras Causales')");
      cache[ssId] = null;
      return null;
    }
    const datos = hojaMes.getDataRange().getValues();
    const mapaLegajoFila = {};
    for (let f = 1; f < datos.length; f++) {
      const leg = normalizarLegajo_(datos[f][0]);
      if (leg && mapaLegajoFila[leg] === undefined) {
        mapaLegajoFila[leg] = f; // 0-based
      }
    }
    const mapaFechaCol = {};
    for (let c = 2; c < datos[0].length; c++) {
      const dtCol = parsearFechaAR(datos[0][c]);
      if (!dtCol) continue;
      const strCol = Utilities.formatDate(dtCol, tz, "yyyy-MM-dd");
      mapaFechaCol[strCol] = c; // 0-based
    }
    entrada = { hojaMes, datos, mapaLegajoFila, mapaFechaCol };
    cache[ssId] = entrada;
    return entrada;
  } catch (err) {
    archivosFaltantes.push(ssId + " (" + err.message + ")");
    cache[ssId] = null;
    return null;
  }
}

function agruparDiasPorMes_(fDesde, fHasta, tz) {
  const diasPorMes = {};
  const cursor = new Date(fDesde.getFullYear(), fDesde.getMonth(), fDesde.getDate());
  while (cursor <= fHasta) {
    const claveMes = `${cursor.getFullYear()}-${cursor.getMonth() + 1}`;
    const strDia = Utilities.formatDate(cursor, tz, "yyyy-MM-dd");
    if (!diasPorMes[claveMes]) diasPorMes[claveMes] = [];
    diasPorMes[claveMes].push(strDia);
    cursor.setDate(cursor.getDate() + 1);
  }
  return diasPorMes;
}

// Limpia celdas provisorias ("ART en curso..." o "Código 97 ART") posteriores a fechaCierre hasta hoy
function limpiarProvisoriosPosteriores_(tz, mapaMesId, legajoNorm, fCierre, cache, archivosFaltantes) {
  const hoy = obtenerHoySinHora_();
  const desde = new Date(fCierre.getFullYear(), fCierre.getMonth(), fCierre.getDate() + 1);
  if (desde > hoy) return 0;

  const diasPorMes = agruparDiasPorMes_(desde, hoy, tz);
  let limpiadas = 0;

  Object.keys(diasPorMes).forEach(claveMes => {
    const ssId = mapaMesId[claveMes];
    if (!ssId) return;

    const entrada = obtenerEntradaMes_(ssId, cache, tz, archivosFaltantes);
    if (!entrada) return;

    const filaIdx = entrada.mapaLegajoFila[legajoNorm];
    if (filaIdx === undefined) return;

    const colsALimpiar = [];
    diasPorMes[claveMes].forEach(strDia => {
      const colIdx = entrada.mapaFechaCol[strDia];
      if (colIdx !== undefined && esCeldaProvisoriaART_(entrada.datos[filaIdx][colIdx])) {
        colsALimpiar.push(colIdx);
      }
    });

    if (colsALimpiar.length === 0) return;

    const minCol = Math.min.apply(null, colsALimpiar);
    const maxCol = Math.max.apply(null, colsALimpiar);
    const ancho = maxCol - minCol + 1;
    const filaActual = entrada.datos[filaIdx].slice(minCol, maxCol + 1);

    colsALimpiar.forEach(cIdx => {
      filaActual[cIdx - minCol] = "";
      entrada.datos[filaIdx][cIdx] = "";
      limpiadas++;
    });

    entrada.hojaMes.getRange(filaIdx + 1, minCol + 1, 1, ancho).setValues([filaActual]);
  });

  return limpiadas;
}

// ============================================================
// MARCACIÓN EN TARJETA RELOJ (Optimizada: 1 lectura + 1 escritura por mes)
// ============================================================
function marcarTarjetaReloj(sheet, legajo, fechaInicio, fechaFin, leyenda, row, cacheExterno, opciones) {
  const opts = opciones || {};
  const soloSiVacioOProvisorio = Boolean(opts.soloSiVacioOProvisorio);
  const limpiarPosteriores = Boolean(opts.limpiarPosteriores);
  const etiquetaLog = opts.etiquetaLog || leyenda;

  const ssActual = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ssActual.getSpreadsheetTimeZone();

  const mapaMesId = cargarMapaMesId_(ssActual);
  if (!mapaMesId) {
    if (row) registrarLog(sheet, row, 41, "ERROR: falta hoja 'Config_meses'");
    return { ok: false, celdas: 0, limpiadas: 0 };
  }

  const fInicio = parsearFechaAR(fechaInicio);
  const fFin = parsearFechaAR(fechaFin);
  if (!fInicio || !fFin) {
    if (row) registrarLog(sheet, row, 41, `ERROR: fecha inválida (inicio=${fechaInicio}, fin=${fechaFin})`);
    return { ok: false, celdas: 0, limpiadas: 0 };
  }

  if (fFin < fInicio) {
    if (row) registrarLog(sheet, row, 41, `ERROR: fecha fin menor a inicio (${Utilities.formatDate(fInicio, tz, "dd/MM/yyyy")} > ${Utilities.formatDate(fFin, tz, "dd/MM/yyyy")})`);
    return { ok: false, celdas: 0, limpiadas: 0 };
  }

  const legajoNorm = normalizarLegajo_(legajo);
  if (!legajoNorm) {
    if (row) registrarLog(sheet, row, 41, "ERROR: legajo vacío");
    return { ok: false, celdas: 0, limpiadas: 0 };
  }

  const diasPorMes = agruparDiasPorMes_(fInicio, fFin, tz);
  const cache = cacheExterno || {};
  let celdasMarcadas = 0;
  let celdasRespetadas = 0;
  const archivosFaltantes = [];
  let legajoNoEncontrado = false;

  Object.keys(diasPorMes).forEach(claveMes => {
    const ssId = mapaMesId[claveMes];
    if (!ssId) {
      archivosFaltantes.push(claveMes + " (sin configurar en Config_meses)");
      return;
    }

    const entrada = obtenerEntradaMes_(ssId, cache, tz, archivosFaltantes);
    if (!entrada) return;

    const filaIdx = entrada.mapaLegajoFila[legajoNorm];
    if (filaIdx === undefined) {
      legajoNoEncontrado = true;
      return;
    }

    const colsAMarcar = [];
    diasPorMes[claveMes].forEach(strDia => {
      const colIdx = entrada.mapaFechaCol[strDia];
      if (colIdx === undefined) return;
      const valActual = String(entrada.datos[filaIdx][colIdx] || "").trim();
      if (soloSiVacioOProvisorio && valActual !== "" && !esCeldaProvisoriaART_(valActual)) {
        celdasRespetadas++;
        return; // Preservar cargas manuales de RRHH (Parte Enf., ACA, etc.)
      }
      colsAMarcar.push(colIdx);
    });

    if (colsAMarcar.length === 0) return;

    const minCol = Math.min.apply(null, colsAMarcar);
    const maxCol = Math.max.apply(null, colsAMarcar);
    const ancho = maxCol - minCol + 1;
    const filaActual = entrada.datos[filaIdx].slice(minCol, maxCol + 1);

    colsAMarcar.forEach(cIdx => {
      filaActual[cIdx - minCol] = leyenda;
      entrada.datos[filaIdx][cIdx] = leyenda;
      celdasMarcadas++;
    });

    entrada.hojaMes.getRange(filaIdx + 1, minCol + 1, 1, ancho).setValues([filaActual]);
  });

  // Limpieza automática de marcas provisorias posteriores a cierre retroactivo
  let limpiadas = 0;
  if (limpiarPosteriores) {
    limpiadas = limpiarProvisoriosPosteriores_(tz, mapaMesId, legajoNorm, fFin, cache, archivosFaltantes);
  }

  if (!row) return { ok: (celdasMarcadas > 0 || celdasRespetadas > 0), celdas: celdasMarcadas, limpiadas };

  if (celdasMarcadas > 0 || celdasRespetadas > 0) {
    const extras = [];
    if (limpiadas > 0) extras.push(`${limpiadas} prov. limpiado/s`);
    if (celdasRespetadas > 0) extras.push(`${celdasRespetadas} manual/es respetada/s`);
    if (archivosFaltantes.length > 0) extras.push("Aviso: " + archivosFaltantes.join(" | "));
    const sufijo = extras.length > 0 ? " | " + extras.join(" | ") : "";
    registrarLog(sheet, row, 41, `${etiquetaLog} (${celdasMarcadas} día/s marcados)${sufijo}`);
    return { ok: true, celdas: celdasMarcadas, limpiadas };
  } else if (archivosFaltantes.length > 0) {
    registrarLog(sheet, row, 41, "ERROR: no se pudo abrir tarjeta reloj: " + archivosFaltantes.join(" | "));
  } else if (legajoNoEncontrado) {
    registrarLog(sheet, row, 41, "ERROR: legajo " + legajo + " no encontrado en 'Otras Causales'");
  } else {
    registrarLog(sheet, row, 41, "ERROR: 0 días marcados - revisar Config_meses/fechas");
  }
  return { ok: false, celdas: 0, limpiadas: 0 };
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
  const fechaAlta = parsearFechaAR(data[35]);           // Col AJ
  if (!fechaAlta) return;
  const fechaAltaStr = Utilities.formatDate(fechaAlta, tz, "dd/MM/yyyy");

  const fechaReintegro = new Date(fechaAlta.getFullYear(), fechaAlta.getMonth(), fechaAlta.getDate());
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

    if (!cuil || estadoActual === 'ALTA' || estadoActual === 'RECHAZO' || estadoActual === 'DUPLICADO') {
      continue;
    }

    if (estadoActual.includes('CONTINUA') || estadoActual === 'PENDIENTE' || estadoActual === '') {
      const resultado = consultarSiniestroPorCUIL(cuil, cookies);
      if (resultado) {
        if (resultado.fechaResolucion) {
          sheet.getRange(i + 1, 36).setValue(resultado.fechaResolucion);
        } else {
          sheet.getRange(i + 1, 36).setValue("NO");
        }

        sheet.getRange(i + 1, 37).setValue(resultado.estadoNormalizado);
        sheet.getRange(i + 1, 38).setValue(resultado.novedadesDetalladas);

        if (resultado.estadoNormalizado === 'ALTA' || resultado.estadoNormalizado === 'RECHAZO') {
          const fRes = parsearFechaAR(resultado.fechaResolucion);
          if (fRes) {
            const rowData = sheet.getRange(i + 1, 1, 1, 42).getValues()[0];
            const legajo = rowData[2];       // Col C
            const fechaInicio = rowData[0];  // Col A
            const tz = ss.getSpreadsheetTimeZone();
            const fStr = Utilities.formatDate(fRes, tz, "dd/MM/yyyy");
            const etiqueta = resultado.estadoNormalizado === 'ALTA' ? "97 ART hasta " : "Rechazo ART hasta ";

            marcarTarjetaReloj(sheet, legajo, fechaInicio, fRes, etiqueta + fStr, i + 1, null, { limpiarPosteriores: true });
            procesarEstado(sheet, i + 1, rowData);
          }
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

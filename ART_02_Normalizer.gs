/**
 * ART_02_Normalizer.gs — Validación, parsing de detalles ART y saneamiento
 */
function normalizarCuil(rawCuil) {
  const digits = String(rawCuil || "").replace(/\D/g, "");
  if (digits.length !== 11) return { valido: false, cuil: digits, error: "Longitud != 11" };
  const mult = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2];
  let sum = 0;
  for (let i = 0; i < 10; i++) sum += parseInt(digits[i], 10) * mult[i];
  const mod = 11 - (sum % 11);
  const dv = mod === 11 ? 0 : (mod === 10 ? 9 : mod);
  const valido = dv === parseInt(digits[10], 10);
  return { valido, cuil: digits, error: valido ? null : "Dígito verificador inválido" };
}

function sanearEmail(rawEmail) {
  let email = String(rawEmail || "").trim().replace(/\s+/g, "");
  if (email.includes("#") && !email.includes("@")) email = email.replace("#", "@");
  const valido = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
  return { valido, email };
}

function obtenerAreaReal(row, cols) {
  const n = String(row[cols.areaPrincipal] || "").trim();
  if (n && !/^(fijo|rotativo)$/i.test(n)) return n;
  return String(row[cols.areaFallback] || "").trim();
}

function parsearDetallesProvincia(textoAL) {
  const mapa = {};
  String(textoAL || "").split(/\r?\n/).forEach(linea => {
    const idx = linea.indexOf("\t");
    if (idx > 0) {
      const clave = linea.slice(0, idx).trim();
      const valor = linea.slice(idx + 1).trim();
      mapa[clave] = valor;
    }
  });
  return mapa;
}

function inferirEstadoConsistente(mapaAL) {
  if (mapaAL["Fecha Rechazo"]) {
    return { estado: "RECHAZO", fechaResolucion: mapaAL["Fecha Rechazo"].trim() };
  }
  const altaFlag = String(mapaAL["Alta"] || "").trim().toUpperCase();
  if (altaFlag === "SI" || mapaAL["Alta Médica"]) {
    const fecha = String(mapaAL["Alta Médica"] || "").trim();
    return { estado: "ALTA", fechaResolucion: fecha || "SIN_FECHA" };
  }
  return { estado: "CONTINUA", fechaResolucion: "NO" };
}

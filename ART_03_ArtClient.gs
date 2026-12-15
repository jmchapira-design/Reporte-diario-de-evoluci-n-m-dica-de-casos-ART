/**
 * ART_03_ArtClient.gs — Solicitudes resilientes con backoff y control de sesión
 */
function fetchConReintento(url, options) {
  const opts = Object.assign({ muteHttpExceptions: true, followRedirects: true }, options || {});
  for (let intento = 1; intento <= ART_CONFIG.HTTP_MAX_REINTENTOS; intento++) {
    try {
      const resp = UrlFetchApp.fetch(url, opts);
      const code = resp.getResponseCode();
      if (code >= 200 && code < 300) return { ok: true, code, body: resp.getContentText() };
      if (code === 401 || code === 403) {
        return { ok: false, code, error: "Sesión expirada o acceso denegado (requiere re-autenticación autorizada)" };
      }
      if (code >= 500 || code === 429) {
        Utilities.sleep(ART_CONFIG.HTTP_BACKOFF_MS * Math.pow(2, intento - 1));
        continue;
      }
      return { ok: false, code, error: "HTTP " + code };
    } catch (err) {
      if (intento === ART_CONFIG.HTTP_MAX_REINTENTOS) return { ok: false, code: 0, error: err.message };
      Utilities.sleep(ART_CONFIG.HTTP_BACKOFF_MS * intento);
    }
  }
  return { ok: false, code: 0, error: "Máximo de reintentos alcanzado" };
}

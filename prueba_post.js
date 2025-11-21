function crearRegistroPruebaAPI() {
  // 1. Login y extracción de cookie
  const urlLogin = "https://unisono.creatio.com/ServiceModel/AuthService.svc/Login";
  const user = "E00034718 BO";
  const pass = "FranyLorraine2024";
  const loginRes = UrlFetchApp.fetch(urlLogin, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ UserName: user, UserPassword: pass }),
    muteHttpExceptions: true
  });
  let headers = loginRes.getAllHeaders();
  let cookie = headers["Set-Cookie"] || "";
  cookie = Array.isArray(cookie)
    ? cookie.map(c => c.split(";")[0]).join("; ")
    : cookie.split(";")[0];

  // 2. Extraer valor BPMCSRF de la cookie:
  let csrf = "";
  const match = cookie.match(/BPMCSRF=([^;]+)/);
  if (match) csrf = match[1];

  Logger.log("Cookie: " + cookie);
  Logger.log("CSRF (extraído de cookie): " + csrf);
  if (!csrf) {
    Logger.log("❌ No se pudo extraer el token CSRF de la cookie.");
    return;
  }

  // 3. Construir el registro
  const nuevoRegistro = {
    YuFechaInicio: "2025-06-03T10:00:00Z",
    YuFechaFin:    "2025-06-03T12:00:00Z",
    YuName:        "prueba API2"
  };

  // 4. POST
  const res = UrlFetchApp.fetch("https://unisono.creatio.com/0/odata/YuCalendarioRecepcion", {
    method: "post",
    contentType: "application/json; charset=utf-8",
    payload: JSON.stringify(nuevoRegistro),
    headers: {
      Cookie:   cookie,
      BPMCSRF:  csrf,
      Accept:   "application/json;odata=nometadata",
      Prefer:   "return=representation",
      "OData-Version":    "4.0",
      "OData-MaxVersion": "4.0"
    },
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  Logger.log(`HTTP ${code}`);
  Logger.log(res.getContentText());
}

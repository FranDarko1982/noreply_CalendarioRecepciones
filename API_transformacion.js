/*******************************************************
 * 1) UTILIDADES GENERALES                             
 *******************************************************/

/**
 * Realiza una petición UrlFetchApp.fetch con reintentos y backoff progresivo.
 * @param {{url: string, method: string, headers?: object, payload?: string, contentType?: string}} params 
 * @param {number} maxRetries 
 * @returns {HTTPResponse}
 */
function fetchWithRetry(params, maxRetries = 3) {
  let attempt = 0;
  while (attempt < maxRetries) {
    try {
      const res = UrlFetchApp.fetch(params.url, {
        method: params.method,
        headers: params.headers,
        payload: params.payload,
        contentType: params.contentType,
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      if (code >= 200 && code < 300) {
        return res;
      }
      Logger.log(`HTTP ${code} en ${params.url} – reintentando (${attempt + 1}/${maxRetries})`);
    } catch (e) {
      Logger.log(`Error en fetch '${params.url}': ${e} – reintentando (${attempt + 1}/${maxRetries})`);
    }
    attempt++;
    Utilities.sleep(500 * attempt); // 500 ms, 1000 ms, 1500 ms...
  }
  throw new Error(`No se pudo completar la petición tras ${maxRetries} intentos: ${params.url}`);
}

/**
 * 1.1) OAuth2 (client_credentials) para Creatio
 * Requiere Script Properties: CREATIO_BASE, IDENTITY_BASE, CLIENT_ID, CLIENT_SECRET
 */
function getBearerToken() {
  const props = PropertiesService.getScriptProperties();
  const idBase = props.getProperty('IDENTITY_BASE'); // p.ej. https://id.tu-dominio
  const clientId = props.getProperty('CLIENT_ID');
  const clientSecret = props.getProperty('CLIENT_SECRET');
  if (!idBase || !clientId || !clientSecret) {
    throw new Error('Faltan ScriptProperties: IDENTITY_BASE, CLIENT_ID o CLIENT_SECRET');
  }
  const res = UrlFetchApp.fetch(idBase + '/connect/token', {
    method: 'post',
    payload: {
      grant_type: 'client_credentials',
      client_id: clientId,
      client_secret: clientSecret
    },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Token OAuth2 falló: ' + res.getResponseCode() + ' ' + res.getContentText());
  }
  const data = JSON.parse(res.getContentText());
  const until = Date.now() + (Math.max(60, data.expires_in) - 60) * 1000; // margen de 60s
  props.setProperty('OAUTH_TOKEN', JSON.stringify({ access_token: data.access_token, until }));
  return data.access_token;
}

function getValidToken() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('OAUTH_TOKEN');
  if (raw) {
    try {
      const { access_token, until } = JSON.parse(raw);
      if (access_token && until && Date.now() < until) return access_token;
    } catch (e) {}
  }
  return getBearerToken();
}

/** Devuelve header Authorization con token vigente */
function buildAuthHeader() {
  const token = getValidToken();
  return { Authorization: 'Bearer ' + token };
}

/** Wrapper para llamadas a Creatio con Bearer y retry 401 una vez */
function creatioFetch(pathOrUrl, options = {}) {
  const props = PropertiesService.getScriptProperties();
  const base = props.getProperty('CREATIO_BASE'); // p.ej. https://unisono.creatio.com
  if (!base) throw new Error('Falta ScriptProperty CREATIO_BASE');
  const isAbsolute = /^https?:\/\//i.test(pathOrUrl);
  const url = isAbsolute ? pathOrUrl : (base + pathOrUrl);
  const headers = Object.assign({}, options.headers || {}, buildAuthHeader());
  let res = UrlFetchApp.fetch(url, Object.assign({}, options, { headers, muteHttpExceptions: true }));
  if (res.getResponseCode() === 401) {
    // refrescamos token y reintentamos una vez
    const fresh = getBearerToken();
    const headers2 = Object.assign({}, options.headers || {}, { Authorization: 'Bearer ' + fresh });
    res = UrlFetchApp.fetch(url, Object.assign({}, options, { headers: headers2, muteHttpExceptions: true }));
  }
  return res;
}

/*******************************************************
 * 2) EVENTOS – Incremental cada 5 minutos             
 *******************************************************/

/**
 * Importa los registros de YuCalendarioRecepcion en modo incremental.
 * Cada 5 minutos solo trae los eventos con YuFechaInicio posteriores
 * a la última marca guardada en PropertiesService. Los datos nuevos
 * se añaden al final de la hoja "YuCalendarioRecepcion".
 */
function importaYuCalendarioRecepcion_SemanaMas30() {
  const PROPS = PropertiesService.getScriptProperties();
  const HOJA_NOMBRE = "YuCalendarioRecepcion";
  const COLUMNAS = ["YuFechaInicio", "YuFechaFin", "YuCentroTrabajoId", "YuTipoDeSolicitudId"];
  const SELECT = COLUMNAS.join(",");

  // --- 0) LIMPIAR o RECREAR la hoja YuCalendarioRecepcion ---
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HOJA_NOMBRE);
  if (sheet) {
    // Si existe, borramos todo su contenido
    sheet.clearContents();
  } else {
    // Si no existe, la creamos
    sheet = ss.insertSheet(HOJA_NOMBRE);
  }
  // Añadir la fila de cabecera
  sheet.appendRow(COLUMNAS);

  // --- 1) CALCULAR RANGO “inicio de semana” → “hoy + 30 días” ---
  const hoy = new Date();
  const diaSemana = hoy.getDay(); // 0=domingo, 1=lunes, ..., 6=sábado
  let diasAMenos;
  if (diaSemana === 0) {
    diasAMenos = 6;
  } else {
    diasAMenos = diaSemana - 1;
  }
  const inicioSemana = new Date(hoy);
  inicioSemana.setDate(hoy.getDate() - diasAMenos);
  inicioSemana.setHours(0, 0, 0, 0);
  const inicioSemanaIso = inicioSemana.toISOString().replace(/\.\d{3}Z$/, "Z");

  // 1.2) Fin de periodo: hoy + 30 días
  const finPeriodo = new Date(hoy.getTime() + 30 * 24 * 60 * 60 * 1000);
  finPeriodo.setHours(23, 59, 59, 999);
  const finPeriodoIso = finPeriodo.toISOString().replace(/\.\d{3}Z$/, "Z");

  // --- 2) Preparar autenticación OAuth2 (Bearer) ---
  const authHeader = buildAuthHeader();

  // --- 3) Construir filtro OData: “YuFechaInicio ge inicioSemanaIso y YuFechaInicio le finPeriodoIso” ---
  const filterRaw = `YuFechaInicio ge ${inicioSemanaIso} and YuFechaInicio le ${finPeriodoIso}`;
  const filter = encodeURIComponent(filterRaw);
  const baseUrl = "https://unisono.creatio.com/0/odata/YuCalendarioRecepcion";
  const orderBy = encodeURIComponent('YuFechaInicio asc');

  // --- 4) Obtener conteo total de registros en ese rango ---
  const countUrl = `${baseUrl}?$filter=${filter}&$count=true&$top=1`;
  const countRes = creatioFetch(countUrl, { method: 'get' });
  const countData = JSON.parse(countRes.getContentText());
  const totalNuevos = countData['@odata.count'] || 0;
  if (totalNuevos === 0) {
    // No hay datos en todo el rango: salimos sin añadir filas
    return;
  }

  // --- 5) Paginación de registros en lotes (top=100) ---
  const top = 100;
  const pages = Math.ceil(totalNuevos / top);
  const todos = [];
  const requests = [];
  for (let i = 0; i < pages; i++) {
    const skip = i * top;
    const pageUrl = `${baseUrl}`
      + `?$filter=${filter}`
      + `&$select=${encodeURIComponent(SELECT)}`
      + `&$orderby=${orderBy}`
      + `&$top=${top}`
      + `&$skip=${skip}`;
    requests.push({
      url: pageUrl,
      method: 'get',
      headers: authHeader,
      muteHttpExceptions: true
    });
  }
  // Ejecutar todas las peticiones en paralelo
  const responses = UrlFetchApp.fetchAll(requests);
  responses.forEach(res => {
    try {
      const lote = JSON.parse(res.getContentText()).value || [];
      todos.push(...lote);
    } catch (e) {
      Logger.log(`Error parseando lote de YuCalendarioRecepcion: ${e}`);
    }
  });
  if (todos.length === 0) {
    return;
  }

  // --- 6) Ordenar por YuFechaInicio ascendente y volcarlos en la hoja ---
  todos.sort((a, b) => new Date(a.YuFechaInicio) - new Date(b.YuFechaInicio));
  const values = todos.map(r => COLUMNAS.map(c => r[c]));
  sheet.getRange(2, 1, values.length, COLUMNAS.length)
       .setValues(values);
  SpreadsheetApp.flush();

  // --- 7) (Opcional) Guardar “marca” para sincronización incremental ---
  const ultimaFecha = todos[todos.length - 1].YuFechaInicio;
  PROPS.setProperty('LAST_CALENDARIO_FETCH', ultimaFecha);
}


/*******************************************************
 * 3) CENTROS    
 *******************************************************/

/**
 * Importa los centros filtrados por nombre. Usa $count y fetchAll
 * para paginar en lotes de 100. La hoja se sobrescribe por completo
 * en cada ejecución (se asume que los centros cambian poco a poco).
 */
function importaYuCentroHorariosFiltrados() {
  const HOJA_NOMBRE = "YuCentro_Horarios";
  const NOMBRES_FILTRADOS = [
    "A CORUÑA","BARCELONA","BLIMALES",
    "MADRID EM","MADRID OM","PUERTO CHICO",
    "VALENCIA","VIGO I","VIGO II","VIGO III"
  ];
  const COLUMNAS = [
    "Id", "Name",
    "YuHoraInicioManana", "YuHoraFinManana",
    "YuHoraInicioTarde", "YuHoraFinTarde"
  ];
  const SELECT = COLUMNAS.join(",");

  // Construir filtro con cláusulas OR, escapando apóstrofos
  const filtroRaw = NOMBRES_FILTRADOS
    .map(n => `Name eq '${n.replace(/'/g, "''")}'`)
    .join(" or ");
  const filtro = encodeURIComponent(filtroRaw);

  // Autenticación OAuth2 (Bearer)
  const authHeader = buildAuthHeader();

  const baseUrl = "https://unisono.creatio.com/0/odata/YuCentro";

  // 1) Obtener conteo total de registros que cumplen el filtro
  const countUrl = `${baseUrl}?$filter=${filtro}&$count=true&$top=1`;
  let totalCentros = 0;
  try {
    const countRes = creatioFetch(countUrl, { method: 'get' });
    const countData = JSON.parse(countRes.getContentText());
    totalCentros = countData['@odata.count'] || 0;
  } catch (e) {
    Logger.log(`Error obteniendo count de YuCentro: ${e}`);
    totalCentros = 0;
  }

  if (totalCentros === 0) {
    // Si no hay resultados, limpiamos la hoja y salimos
    const ssEmpty = SpreadsheetApp.getActiveSpreadsheet();
    const sheetEmpty = ssEmpty.getSheetByName(HOJA_NOMBRE) || ssEmpty.insertSheet(HOJA_NOMBRE);
    sheetEmpty.clearContents();
    sheetEmpty.appendRow(COLUMNAS);
    return;
  }

  // 2) Paginación en lotes de 100
  const top = 100;
  const pages = Math.ceil(totalCentros / top);
  const todos = [];
  const requests = [];

  for (let i = 0; i < pages; i++) {
    const skip = i * top;
    const orderBy = encodeURIComponent('Name asc');
    const pageUrl = `${baseUrl}`
      + `?$filter=${filtro}`
      + `&$select=${encodeURIComponent(SELECT)}`
      + `&$orderby=${orderBy}`
      + `&$top=${top}`
      + `&$skip=${skip}`;
    requests.push({
      url: pageUrl,
      method: 'get',
      headers: authHeader,
      muteHttpExceptions: true
    });
  }

  const responses = UrlFetchApp.fetchAll(requests);
  responses.forEach(res => {
    try {
      const lote = JSON.parse(res.getContentText()).value || [];
      todos.push(...lote);
    } catch (e) {
      Logger.log(`Error parseando lote de YuCentro: ${e}`);
    }
  });

  // 3) Escribir en la hoja (borramos todo y reescribimos)
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(HOJA_NOMBRE) || ss.insertSheet(HOJA_NOMBRE);
  sheet.clearContents();
  sheet.appendRow(COLUMNAS);

  if (todos.length) {
    const values = todos.map(r => COLUMNAS.map(c => r[c]));
    sheet.getRange(2, 1, values.length, COLUMNAS.length)
         .setValues(values);
  }
  SpreadsheetApp.flush();
}



/*******************************************************
 * 4) CRUCE 1 – Añade columna 'centro' -----------------
 *******************************************************/
function cruzaCentrosCalendario() {
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const hojaEvt     = ss.getSheetByName("YuCalendarioRecepcion");
  const hojaCentros = ss.getSheetByName("YuCentro_Horarios");
  if (!hojaEvt || !hojaCentros) return Logger.log("Primero importa eventos y centros.");

  /* diccionario Id → Name */
  const centros = hojaCentros.getDataRange().getValues();
  const idxId   = centros[0].indexOf("Id");
  const idxName = centros[0].indexOf("Name");
  const mapa = Object.fromEntries(
    centros.slice(1).map(r => [ (r[idxId]||"").toString().toLowerCase(), r[idxName] ])
  );

  /* eventos */
  const evtRange = hojaEvt.getDataRange();
  const evtData  = evtRange.getValues();
  const hdr      = evtData[0];
  const idxCentroId = hdr.indexOf("YuCentroTrabajoId");
  if (idxCentroId === -1) return Logger.log("Falta YuCentroTrabajoId en hoja de eventos.");

  /* crear/identificar columna 'centro' */
  let idxCentro = hdr.indexOf("centro");
  if (idxCentro === -1) {
    idxCentro = hdr.length;
    hojaEvt.getRange(1, idxCentro+1).setValue("centro");
  }

  const salida = evtData.slice(1).map(fila => {
    const id = (fila[idxCentroId]||"").toString().toLowerCase();
    return [ mapa[id] || "" ];
  });
  hojaEvt.getRange(2, idxCentro+1, salida.length, 1).setValues(salida);
  SpreadsheetApp.flush();
}

/*******************************************************
 * 5) CRUCE 2 – Añade 'Evento' (columna F) -------------
 *******************************************************/
function cruzaTipoSolicitud() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const hojaEvt   = ss.getSheetByName("YuCalendarioRecepcion");
  const hojaTipo  = ss.getSheetByName("YuTipoSolicitud");
  if (!hojaEvt || !hojaTipo) return Logger.log("Importa antes Eventos y YuTipoSolicitud.");

  /* diccionario idTipoSolicitud → Evento */
  const tipo = hojaTipo.getDataRange().getValues();
  const idxId  = tipo[0].indexOf("idTipoSolicitud");
  const idxSol = tipo[0].indexOf("Evento") !== -1
    ? tipo[0].indexOf("Evento")
    : tipo[0].indexOf("Solicitud");
  const mapa = Object.fromEntries(
    tipo.slice(1).map(r => [ (r[idxId]||"").toString().toLowerCase(), r[idxSol] ])
  );

  /* eventos */
  const evtRange = hojaEvt.getDataRange();
  const evtData  = evtRange.getValues();
  const hdr      = evtData[0];
  const idxTipoId = hdr.indexOf("YuTipoDeSolicitudId");
  if (idxTipoId === -1) return Logger.log("Falta YuTipoDeSolicitudId en hoja de eventos.");

  /* columna F (6) => 'Evento' */
  hojaEvt.getRange(1, 6).setValue("Evento");
  const vals = evtData.slice(1).map(fila => {
    const id = (fila[idxTipoId]||"").toString().toLowerCase();
    return [ mapa[id] || "" ];
  });
  hojaEvt.getRange(2, 6, vals.length, 1).setValues(vals);
  SpreadsheetApp.flush();
}

/*******************************************************
 * 6) RESUMEN – Hoja 'Entregas y devoluciones' ---------
 *******************************************************/
function generaEntregasDevoluciones() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const src     = ss.getSheetByName("YuCalendarioRecepcion");
  if (!src) return Logger.log("Primero genera YuCalendarioRecepcion.");

  const destName = "Entregas y devoluciones";
  let dest = ss.getSheetByName(destName);
  if (!dest) {
    // Si no existe, la creamos
    dest = ss.insertSheet(destName);
  }
  // Borramos TODO contenido previo (cabeceras, datos, etc.)
  dest.clear();

  // Escribimos la cabecera fija
  const headers = [
    "Fecha de inicio", "Fecha de fin", "Centro de trabajo",
    "Tipo de evento", "Hora inicio", "Hora fin"
  ];
  dest.appendRow(headers);

  const dataSrc = src.getDataRange().getValues();
  if (dataSrc.length < 2) return Logger.log("Sin datos fuente.");

  const hdrSrc    = dataSrc[0];
  const idxIni    = hdrSrc.indexOf("YuFechaInicio");
  const idxFin    = hdrSrc.indexOf("YuFechaFin");
  const idxCentro = hdrSrc.indexOf("centro");
  const idxSol    = hdrSrc.indexOf("Evento") !== -1
    ? hdrSrc.indexOf("Evento")
    : hdrSrc.indexOf("Solicitud");
  if ([idxIni, idxFin, idxCentro, idxSol].some(i => i === -1)) {
    return Logger.log("Faltan columnas necesarias en YuCalendarioRecepcion.");
  }

  const tz = Session.getScriptTimeZone();
  const filas = dataSrc.slice(1).map(f => {
    const dIni   = new Date(f[idxIni]);
    const dFin   = new Date(f[idxFin]);
    const iniFmt = Utilities.formatDate(dIni, tz, "dd/MM/yyyy HH:mm");
    const finFmt = Utilities.formatDate(dFin, tz, "dd/MM/yyyy HH:mm");
    const horaIni= Utilities.formatDate(dIni, tz, "HH:mm");
    const horaFin= Utilities.formatDate(dFin, tz, "HH:mm");
    return [ iniFmt, finFmt, f[idxCentro], f[idxSol], horaIni, horaFin ];
  });

  if (filas.length) {
    dest.getRange(2, 1, filas.length, headers.length).setValues(filas);
  }
  SpreadsheetApp.flush();
}

/*******************************************************
 * 7) FUNCIÓN LANZADERA – todo el flujo en orden -------
 *******************************************************/
function ejecutarTodoCreatio() {
  try {
    Logger.log("1) Importando eventos…");
    importaYuCalendarioRecepcion_SemanaMas30();

    Logger.log("2) Importando centros…");
    importaYuCentroHorariosFiltrados();

    Logger.log("3) Cruzando centros…");
    cruzaCentrosCalendario();

    Logger.log("4) Cruzando tipos de evento…");
    cruzaTipoSolicitud();

    Logger.log("5) Generando hoja Entregas y devoluciones…");
    generaEntregasDevoluciones();

    Logger.log("✅ ¡Proceso completo, compae! 💃");
  } catch (err) {
    Logger.log("⚠️ Se ha liao parda:\n" + err);
    throw err;
  }
}

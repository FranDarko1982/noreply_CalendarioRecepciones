/* ===  Config: ID de la Hoja (standalone) =============================== */
const SS_ID = '1X5f9qc0FX1FVggfPN7NwisnmFlxxEG71CxTRUT6EAfc';

function getSS() {
  // Siempre abre el Spreadsheet por ID (proyecto standalone)
  return SpreadsheetApp.openById(SS_ID);
}

/* ===  Acceso y HTML  =================================================== */
function doGet(e) {
  if (!isUserAllowed()) {
    return HtmlService.createHtmlOutput(
      "<div style='font-family:sans-serif;color:#e1006a;padding:48px;text-align:center;font-size:1em;'>"+
      "Acceso denegado.<br>Tu usuario no está autorizado para ver este calendario.<br>"+
      "Si crees que es un error, contacta con el administrador."+
      "</div>"
    );
  }
  const template = HtmlService.createTemplateFromFile('index');
  return template.evaluate();
}

/* ===  Eventos de entregas / devoluciones  ============================== */
function getEventosEntregasDevoluciones() {
  const ss    = getSS();
  const sheet = ss.getSheetByName("Entregas y devoluciones");
  const data  = sheet.getDataRange().getValues();

  const IDX_FECHA     = 0;   // A
  const IDX_HORA_INI  = 4;   // E
  const IDX_HORA_FIN  = 5;   // F
  const IDX_EVENTO    = 3;   // D
  const IDX_CENTRO    = 2;   // C

  const eventos = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[IDX_FECHA] || !row[IDX_HORA_INI] || !row[IDX_HORA_FIN]) continue;

    const fechaObj = row[IDX_FECHA] instanceof Date ? row[IDX_FECHA] : new Date(row[IDX_FECHA]);
    const fechaISO = Utilities.formatDate(fechaObj, Session.getScriptTimeZone(), "yyyy-MM-dd");

    const horaIni  = formatHoraFullCalendar(row[IDX_HORA_INI]);
    const horaFin  = formatHoraFullCalendar(row[IDX_HORA_FIN]);
    const tipoEvt  = row[IDX_EVENTO] ? String(row[IDX_EVENTO]) : '';
    const centro   = row[IDX_CENTRO] ? String(row[IDX_CENTRO]) : '';

    eventos.push({
      title : tipoEvt,
      start : `${fechaISO}T${horaIni}:00`,
      end   : `${fechaISO}T${horaFin}:00`,
      color : tipoEvt.toLowerCase().includes('devolución') ? '#1c9900' : undefined,
      centro,
      extendedProps: { centro }
    });
  }
  return eventos;
}

/* ===  Centros  ========================================================= */
function getCentros() {
  const ss    = getSS();
  const sheet = ss.getSheetByName("Entregas y devoluciones");
  const data  = sheet.getDataRange().getValues();
  const IDX_CENTRO = 2;   // C

  const centros = new Set();
  for (let i = 1; i < data.length; i++) {
    const c = data[i][IDX_CENTRO];
    if (c && c.toString().trim() !== '') centros.add(c.toString().trim());
  }
  return Array.from(centros).sort();
}

/* ===  Eventos de un centro concreto  =================================== */
function getEventosCentro(centroSeleccionado) {
  const ss    = getSS();
  const sheet = ss.getSheetByName("Entregas y devoluciones");
  const data  = sheet.getDataRange().getValues();

  const IDX_FECHA     = 0;   // A
  const IDX_HORA_INI  = 4;   // E
  const IDX_HORA_FIN  = 5;   // F
  const IDX_EVENTO    = 3;   // D
  const IDX_CENTRO    = 2;   // C

  const eventos = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[IDX_FECHA] || !row[IDX_HORA_INI] || !row[IDX_HORA_FIN]) continue;
    if (row[IDX_CENTRO] != centroSeleccionado) continue;

    const fechaObj = row[IDX_FECHA] instanceof Date ? row[IDX_FECHA] : new Date(row[IDX_FECHA]);
    const fechaISO = Utilities.formatDate(fechaObj, Session.getScriptTimeZone(), "yyyy-MM-dd");

    const horaIni  = formatHoraFullCalendar(row[IDX_HORA_INI]);
    const horaFin  = formatHoraFullCalendar(row[IDX_HORA_FIN]);
    const tipoEvt  = row[IDX_EVENTO] ? String(row[IDX_EVENTO]) : '';
    const centro   = row[IDX_CENTRO] ? String(row[IDX_CENTRO]) : '';

    eventos.push({
      title : tipoEvt,
      start : `${fechaISO}T${horaIni}:00`,
      end   : `${fechaISO}T${horaFin}:00`,
      color : tipoEvt.toLowerCase().includes('devolución') ? '#1c9900' : '#e1006a',
      centro,
      extendedProps: { centro }
    });
  }
  return eventos;
}

/* ===  Utilidad para formatear horas  =================================== */
function formatHoraFullCalendar(valor) {
  if (valor instanceof Date) {
    const h = valor.getHours().toString().padStart(2, '0');
    const m = valor.getMinutes().toString().padStart(2, '0');
    return `${h}:${m}`;
  }
  if (typeof valor === 'string') {
    const p = valor.split(':');
    if (p.length >= 2) {
      return p[0].padStart(2, '0') + ':' + p[1].padStart(2, '0');
    }
  }
  return '09:00';
}

/* ===  Tramos NO disponibles de un centro  ============================== */
/**
 * Devuelve eventos tipo background con:
 *   • fin de semana completo
 *   • tramos fuera de horario
 *   • festivos del centro (fondo naranja)
 *
 * @param {string} centro
 * @param {string} fechaInicioISO - inclusive
 * @param {string} fechaFinISO    - exclusiva
 * @returns {Array<Object>}
 */
function getNoDisponiblesCentro(centro, fechaInicioISO, fechaFinISO) {
  const slotMin = 8;   // 08:00 (hora más temprana visible)
  const slotMax = 23;  // 23:59 (hora más tardía visible)

  /* --- Datos horarios -------------------------------------------------- */
  const ss    = getSS();
  const sheet = ss.getSheetByName('YuCentro_Horarios');
  const data  = sheet.getDataRange().getValues();
  const hdr   = data[0];

  // Índices de columna
  const idx = {
    centro : hdr.indexOf('Name'),
    iniMan : hdr.indexOf('YuHoraInicioManana'),
    finMan : hdr.indexOf('YuHoraFinManana'),
    iniTar : hdr.indexOf('YuHoraInicioTarde'),
    finTar : hdr.indexOf('YuHoraFinTarde'),
  };

  // Fila del centro
  const row = data.find(r =>
    r[idx.centro] &&
    r[idx.centro].toString().trim().toUpperCase() === centro.trim().toUpperCase()
  );
  if (!row) return [];

  /* --- Helpers --------------------------------------------------------- */
  const parseHora = (v, fallbackHour) => {
    if (v instanceof Date && !isNaN(v)) {
      return { h: v.getHours(), m: v.getMinutes() };
    }
    if (typeof v === 'string' && v.trim() !== '' && !v.startsWith('0001-01-01')) {
      const m = v.match(/T?(\d{2}):(\d{2})/);
      if (m) return { h: Number(m[1]), m: Number(m[2]) };
    }
    return { h: fallbackHour, m: 0 };
  };

  const setHoraLocal = (d, h, m) =>
    new Date(d.getFullYear(), d.getMonth(), d.getDate(), h, m, 0, 0);

  /* --- Horarios día laborable ----------------------------------------- */
  const hIniMan = parseHora(row[idx.iniMan], slotMin);
  const hFinMan = parseHora(row[idx.finMan], hIniMan.h + 4);
  const hIniTar = parseHora(row[idx.iniTar], 16);
  const hFinTar = parseHora(row[idx.finTar], slotMax);

  /* --- Construcción de eventos ---------------------------------------- */
  const res       = [];
  const fechaIni  = new Date(fechaInicioISO);
  const fechaFin  = new Date(fechaFinISO);

  for (let d = new Date(fechaIni); d < fechaFin; d.setDate(d.getDate() + 1)) {

    /* 1. Fin de semana completo ---------------------------------------- */
    const day = d.getDay();            // 0 = domingo, 6 = sábado
    if (day === 0 || day === 6) {
      res.push({
        start   : setHoraLocal(d, 0, 0).toISOString(),             // 00:00 del mismo día
        end     : setHoraLocal(new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1), 0, 0).toISOString(),
        display : 'background',
        classNames : ['fin-semana']
      });
      continue;                         // no evaluamos más tramos para ese día
    }

    /* 2. Antes de apertura mañana ------------------------------------- */
    if (hIniMan.h > slotMin || (hIniMan.h === slotMin && hIniMan.m > 0)) {
      res.push({
        start   : setHoraLocal(d, slotMin, 0).toISOString(),
        end     : setHoraLocal(d, hIniMan.h, hIniMan.m).toISOString(),
        display : 'background',
      });
    }

    /* 3. Entre mañana y tarde ----------------------------------------- */
    if (hFinMan.h < hIniTar.h || (hFinMan.h === hIniTar.h && hFinMan.m < hIniTar.m)) {
      res.push({
        start   : setHoraLocal(d, hFinMan.h, hFinMan.m).toISOString(),
        end     : setHoraLocal(d, hIniTar.h, hIniTar.m).toISOString(),
        display : 'background',
      });
    }

    /* 4. Después de cierre tarde --------------------------------------- */
    if (hFinTar.h < slotMax || (hFinTar.h === slotMax && hFinTar.m < 59)) {
      res.push({
        start   : setHoraLocal(d, hFinTar.h, hFinTar.m).toISOString(),
        end     : setHoraLocal(d, slotMax, 59).toISOString(),
        display : 'background',
      });
    }
  }

  /* --- Festivos -------------------------------------------------------- */
  const sheetF = ss.getSheetByName('Festivos');
  if (sheetF) {
    const dataF = sheetF.getDataRange().getValues();
    const hdrF  = dataF[0];
    const idxF  = {
      fecha  : hdrF.indexOf('Fecha'),
      centro : hdrF.indexOf('Centro'),   // vacío ⇒ festivo común
    };

    dataF.slice(1).forEach(r => {
      if (!r[idxF.fecha]) return;

      const f = r[idxF.fecha] instanceof Date ? r[idxF.fecha] : new Date(r[idxF.fecha]);

      // rango solicitado
      if (f < fechaIni || f >= fechaFin) return;

      // festivo específico del centro
      if (r[idxF.centro] &&
          r[idxF.centro].toString().trim().toUpperCase() !== centro.trim().toUpperCase()) {
        return;
      }

      res.push({
        start      : setHoraLocal(f, 0, 0).toISOString(),
        end        : setHoraLocal(new Date(f.getFullYear(), f.getMonth(), f.getDate() + 1), 0, 0).toISOString(),
        display    : 'background',
        classNames : ['festivo'],
      });
    });
  }

  return res;
}

/* ===  Control de acceso por email  ==================================== */
function isUserAllowed() {
  const ss    = getSS();
  const sheet = ss.getSheetByName('Usuarios');
  if (!sheet) return false;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    // Solo hay cabecera o la hoja está vacía
    return false;
  }

  // Leemos la primera columna (donde deben estar los emails, sin cabecera)
  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  // Intentamos obtener el email del usuario activo; si viene vacío, usamos el efectivo
  const emailActive    = Session.getActiveUser().getEmail() || '';
  const emailEffective = Session.getEffectiveUser().getEmail() || '';
  const rawEmail       = emailActive || emailEffective;
  if (!rawEmail) {
    // No hemos podido obtener ningún email del contexto
    return false;
  }

  const email = rawEmail.trim().toLowerCase();

  return data.some(r => {
    const cell = (r[0] || '').toString().trim().toLowerCase();
    return cell === email;
  });
}

function debugAuth() {
  const ss    = getSS();
  const sheet = ss.getSheetByName('Usuarios');
  const lastRow = sheet ? sheet.getLastRow() : 0;
  const data = (sheet && lastRow >= 2)
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    : [];

  const emailActive    = Session.getActiveUser().getEmail();
  const emailEffective = Session.getEffectiveUser().getEmail();

  Logger.log('Active user email: %s', emailActive);
  Logger.log('Effective user email: %s', emailEffective);
  Logger.log('Emails en hoja Usuarios (columna A, sin cabecera):');
  data.forEach((r, i) => Logger.log('Fila %s: "%s"', i + 2, r[0]));

  return {
    emailActive,
    emailEffective,
    usuarios: data.map((r, i) => ({ fila: i + 2, email: r[0] }))
  };
}

/* ===  Datos del usuario actual  ======================================= */
function getCurrentUserInfo() {
  const ss    = getSS();
  const sheet = ss.getSheetByName('Usuarios');

  const emailActive    = Session.getActiveUser().getEmail() || '';
  const emailEffective = Session.getEffectiveUser().getEmail() || '';
  const email          = emailActive || emailEffective;

  if (!sheet || !email) {
    return { email: email || '', role: '' };
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    return { email, role: '' };
  }

  const headersRaw = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  const normalize = value =>
    (value || '')
      .toString()
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');

  const headers = headersRaw.map(normalize);

  let emailCol = headers.findIndex(h =>
    h === 'email' ||
    h === 'correo' ||
    h === 'mail' ||
    h.includes('correo') ||
    h.includes('email')
  );
  let roleCol = headers.findIndex(h =>
    h === 'rol' ||
    h === 'role' ||
    h === 'perfil' ||
    h.includes('rol') ||
    h.includes('profile')
  );

  if (emailCol === -1) emailCol = 0; // fallback primera columna
  if (roleCol === -1) roleCol = 1 < headers.length ? 1 : emailCol; // fallback segunda columna si existe

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const emailNormalized = normalize(email);

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rowEmail = row[emailCol];
    if (!rowEmail) continue;

    if (normalize(rowEmail) === emailNormalized) {
      const roleValue = row[roleCol];
      return {
        email: rowEmail.toString().trim(),
        role : roleValue ? roleValue.toString().trim() : ''
      };
    }
  }

  return { email, role: '' };
}


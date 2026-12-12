/**
 * L. Wagt Systems - Persoonlijk Dashboard Backend (Code.gs)
 * Plak deze volledige code in Google Apps Script (Extensies > Apps Script)
 * en implementeer als Web-app (Uitvoeren als: Ik / Toegang: Iedereen).
 */

const SHEET_CONFIG = {
  Instellingen: ['Sleutel', 'Waarde'],
  Categorieen: ['id', 'name', 'color', 'visible', 'locked'],
  Agenda: ['id', 'title', 'date', 'allDay', 'startTime', 'endTime', 'repeat', 'categoryId', 'notes'],
  Vocht: ['id', 'date', 'time', 'naam', 'ml'],
  Voeding: ['id', 'date', 'time', 'text', 'gewicht'],
  Vervoer: ['id', 'date', 'time', 'type', 'bedrijf', 'vervoerder', 'route', 'startTime', 'stopTime', 'tussenstopsJson'],
  Dialyse: ['id', 'date', 'time', 'sys', 'dia', 'pulse', 'note'],
  Medicatie: ['id', 'naam', 'tijd', 'ingenomenDatum'],
  Archief: ['id', 'date', 'title', 'body'],
  Geluid: ['id', 'date', 'time', 'naam', 'driveUrl']
};

/**
 * Zorgt dat alle benodigde tabbladen en kolomkoppen aanwezig zijn,
 * zonder bestaande gegevens te verwijderen.
 */
function ensureSheetsExist_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_CONFIG).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headers = SHEET_CONFIG[sheetName];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e8f0fe');
      sheet.setFrozenRows(1);
    }
  });
  return ss;
}

/**
 * Leest alle gegevens uit de Google Spreadsheet voor de app (GET-verzoek).
 */
function doGet(e) {
  try {
    const ss = ensureSheetsExist_();

    // 1. Instellingen uitlezen
    const settingsSheet = ss.getSheetByName('Instellingen');
    const settings = {};
    const sLast = settingsSheet.getLastRow();
    if (sLast >= 2) {
      const sRows = settingsSheet.getRange(2, 1, sLast - 1, 2).getValues();
      sRows.forEach(r => {
        const key = String(r[0] || '').trim();
        if (key) {
          settings[key] = r[1];
        }
      });
    }

    // 2. Categorieën uitlezen
    const categories = readObjectsFromSheet_(ss.getSheetByName('Categorieen'), SHEET_CONFIG.Categorieen).map(c => ({
      id: String(c.id || ''),
      name: String(c.name || ''),
      color: String(c.color || '#1a73e8'),
      visible: c.visible === true || String(c.visible).toLowerCase() === 'true',
      locked: c.locked === true || String(c.locked).toLowerCase() === 'true'
    }));

    // 3. Agenda uitlezen
    const events = readObjectsFromSheet_(ss.getSheetByName('Agenda'), SHEET_CONFIG.Agenda).map(ev => ({
      id: String(ev.id || ''),
      title: String(ev.title || ''),
      date: formatDateStr_(ev.date),
      allDay: ev.allDay === true || String(ev.allDay).toLowerCase() === 'true',
      startTime: formatTimeStr_(ev.startTime),
      endTime: formatTimeStr_(ev.endTime),
      repeat: String(ev.repeat || 'geen'),
      categoryId: String(ev.categoryId || 'cat_agenda'),
      notes: String(ev.notes || '')
    }));

    // 4. Vocht uitlezen
    const vocht = readObjectsFromSheet_(ss.getSheetByName('Vocht'), SHEET_CONFIG.Vocht).map(v => ({
      id: Number(v.id) || Date.now(),
      date: formatDateStr_(v.date),
      time: formatTimeStr_(v.time),
      naam: String(v.naam || ''),
      ml: Number(v.ml) || 0
    }));

    // 5. Voeding uitlezen
    const voeding = readObjectsFromSheet_(ss.getSheetByName('Voeding'), SHEET_CONFIG.Voeding).map(v => ({
      id: Number(v.id) || Date.now(),
      date: formatDateStr_(v.date),
      time: formatTimeStr_(v.time),
      text: String(v.text || ''),
      gewicht: v.gewicht !== '' && v.gewicht !== null ? String(v.gewicht) : ''
    }));

    // 6. Vervoer uitlezen
    const vervoer = readObjectsFromSheet_(ss.getSheetByName('Vervoer'), SHEET_CONFIG.Vervoer).map(r => {
      let tussenstops = [];
      if (r.tussenstopsJson) {
        try {
          const parsed = JSON.parse(String(r.tussenstopsJson));
          if (Array.isArray(parsed)) tussenstops = parsed;
        } catch (err) {}
      }
      const bedrijf = String(r.bedrijf || r.type || 'Prive');
      return {
        id: Number(r.id) || Date.now(),
        date: formatDateStr_(r.date),
        time: formatTimeStr_(r.time || r.startTime),
        type: bedrijf,
        bedrijf: bedrijf,
        vervoerder: String(r.vervoerder || ''),
        route: String(r.route || ''),
        startTime: formatTimeStr_(r.startTime || r.time),
        stopTime: formatTimeStr_(r.stopTime),
        tussenstops: tussenstops
      };
    });

    // 7. Dialyse Bloeddruk uitlezen
    const dialyse = readObjectsFromSheet_(ss.getSheetByName('Dialyse'), SHEET_CONFIG.Dialyse).map(m => ({
      id: Number(m.id) || Date.now(),
      date: formatDateStr_(m.date),
      time: formatTimeStr_(m.time),
      sys: String(m.sys || ''),
      dia: String(m.dia || ''),
      pulse: String(m.pulse || ''),
      note: String(m.note || '')
    }));

    // 8. Medicatie uitlezen
    const medicatie = readObjectsFromSheet_(ss.getSheetByName('Medicatie'), SHEET_CONFIG.Medicatie).map(m => ({
      id: Number(m.id) || Date.now(),
      naam: String(m.naam || ''),
      tijd: formatTimeStr_(m.tijd),
      ingenomenDatum: formatDateStr_(m.ingenomenDatum)
    }));

    // 9. Archief uitlezen
    const archief = readObjectsFromSheet_(ss.getSheetByName('Archief'), SHEET_CONFIG.Archief).map(a => ({
      id: Number(a.id) || Date.now(),
      date: formatDateStr_(a.date),
      title: String(a.title || ''),
      body: String(a.body || '')
    }));

    // 10. Geluid uitlezen
    const geluid = readObjectsFromSheet_(ss.getSheetByName('Geluid'), SHEET_CONFIG.Geluid).map(g => ({
      id: Number(g.id) || Date.now(),
      date: formatDateStr_(g.date),
      time: formatTimeStr_(g.time),
      naam: String(g.naam || ''),
      driveUrl: String(g.driveUrl || '')
    }));

    return jsonResponse_({
      status: 'ok',
      data: {
        settings,
        categories,
        events,
        vocht,
        voeding,
        vervoer,
        dialyse,
        medicatie,
        archief,
        geluid
      }
    });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

/**
 * Verwerkt alle POST-verzoeken vanuit de web-app:
 * - saveSettings: schrijft ALLEEN naar het tabblad 'Instellingen'
 * - syncAll: werkt tabbladen bij zonder gevulde tabbladen te wissen bij lege lijsten
 * - uploadAudio: slaat audio op in Google Drive map 'LWagt_Audio'
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = ensureSheetsExist_();
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action || '';

    if (action === 'saveSettings') {
      const incomingSettings = body.settings || {};
      upsertSettings_(ss.getSheetByName('Instellingen'), incomingSettings);
      return jsonResponse_({ status: 'ok', message: 'Instellingen veilig opgeslagen' });
    }

    if (action === 'syncAll') {
      const d = body.data || {};

      if (d.settings && typeof d.settings === 'object') {
        upsertSettings_(ss.getSheetByName('Instellingen'), d.settings);
      }

      if (Array.isArray(d.categories) && d.categories.length > 0) {
        writeObjectsToSheet_(ss.getSheetByName('Categorieen'), SHEET_CONFIG.Categorieen, d.categories, true);
      }

      if (Array.isArray(d.events)) {
        writeObjectsToSheet_(ss.getSheetByName('Agenda'), SHEET_CONFIG.Agenda, d.events, false);
      }

      if (Array.isArray(d.vocht)) {
        writeObjectsToSheet_(ss.getSheetByName('Vocht'), SHEET_CONFIG.Vocht, d.vocht, false);
      }

      if (Array.isArray(d.voeding)) {
        writeObjectsToSheet_(ss.getSheetByName('Voeding'), SHEET_CONFIG.Voeding, d.voeding, false);
      }

      if (Array.isArray(d.vervoer)) {
        const mappedVervoer = d.vervoer.map(r => ({
          id: r.id || Date.now(),
          date: r.date || '',
          time: r.startTime || r.time || '',
          type: r.bedrijf || r.type || 'Prive',
          bedrijf: r.bedrijf || r.type || 'Prive',
          vervoerder: r.vervoerder || '',
          route: r.route || '',
          startTime: r.startTime || r.time || '',
          stopTime: r.stopTime || '',
          tussenstopsJson: JSON.stringify(Array.isArray(r.tussenstops) ? r.tussenstops : [])
        }));
        writeObjectsToSheet_(ss.getSheetByName('Vervoer'), SHEET_CONFIG.Vervoer, mappedVervoer, false);
      }

      if (Array.isArray(d.dialyse)) {
        writeObjectsToSheet_(ss.getSheetByName('Dialyse'), SHEET_CONFIG.Dialyse, d.dialyse, false);
      }

      if (Array.isArray(d.medicatie) && d.medicatie.length > 0) {
        writeObjectsToSheet_(ss.getSheetByName('Medicatie'), SHEET_CONFIG.Medicatie, d.medicatie, false);
      }

      if (Array.isArray(d.archief)) {
        writeObjectsToSheet_(ss.getSheetByName('Archief'), SHEET_CONFIG.Archief, d.archief, false);
      }

      if (Array.isArray(d.geluid)) {
        writeObjectsToSheet_(ss.getSheetByName('Geluid'), SHEET_CONFIG.Geluid, d.geluid, false);
      }

      return jsonResponse_({ status: 'ok', message: 'Gegevens gesynchroniseerd' });
    }

    if (action === 'uploadAudio') {
      const fileName = body.fileName || ('Opname_' + Date.now() + '.webm');
      const mimeType = body.mimeType || 'audio/webm';
      const base64 = body.base64 || '';

      if (!base64) {
        return jsonResponse_({ status: 'error', message: 'Geen audiogegevens ontvangen' });
      }

      const folderName = 'LWagt_Audio';
      const folders = DriveApp.getFoldersByName(folderName);
      const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

      const bytes = Utilities.base64Decode(base64);
      const blob = Utilities.newBlob(bytes, mimeType, fileName);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      return jsonResponse_({
        status: 'ok',
        fileUrl: file.getUrl(),
        fileId: file.getId()
      });
    }

    return jsonResponse_({ status: 'error', message: 'Onbekende actie: ' + action });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function upsertSettings_(sheet, newSettings) {
  const existingMap = {};
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) existingMap[k] = r[1];
    });
  }

  Object.keys(newSettings).forEach(key => {
    const val = newSettings[key];
    if (key === 'scriptUrl' && !val && existingMap[key]) return;
    existingMap[key] = val !== undefined && val !== null ? String(val) : '';
  });

  const keys = Object.keys(existingMap);
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 2).clearContent();
  }
  if (keys.length > 0) {
    const output = keys.map(k => [k, existingMap[k]]);
    sheet.getRange(2, 1, output.length, 2).setValues(output);
  }
}

function writeObjectsToSheet_(sheet, headers, items, allowClear) {
  const lastRow = sheet.getLastRow();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  if (!items || items.length === 0) {
    if (allowClear && lastRow >= 2) {
      sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
    }
    return;
  }

  const rows = items.map(obj => headers.map(h => {
    const val = obj[h];
    return val !== undefined && val !== null ? val : '';
  }));

  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), headers.length)).clearContent();
  }
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function readObjectsFromSheet_(sheet, fallbackHeaders) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const lastCol = Math.max(sheet.getLastColumn(), fallbackHeaders.length);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map((h, idx) => {
    const clean = String(h || '').trim();
    return clean || fallbackHeaders[idx] || ('col_' + idx);
  });

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return values
    .filter(row => row.some(cell => cell !== '' && cell !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        obj[h] = row[i];
      });
      return obj;
    });
}

function formatDateStr_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function formatTimeStr_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'HH:mm');
  }
  const s = String(val).trim();
  if (s.length >= 5 && s.indexOf(':') > -1) {
    return s.slice(0, 5);
  }
  return s;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

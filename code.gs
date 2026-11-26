const WA_DEFAULT_PHONE_LOCAL = '0895422436629';
const WA_DEFAULT_PHONE_INTL  = '62895422436629';

function normalizeWaPhone_(phone) {
  const digits = String(phone || WA_DEFAULT_PHONE_INTL).replace(/\D/g, '');
  if (!digits) return WA_DEFAULT_PHONE_INTL;
  if (digits.startsWith('0')) return '62' + digits.slice(1);
  return digits;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAllData';
    let data = null;

    if (action === 'getAllData') {
      data = getAllSheetData_();
    } else if (action === 'getCurrentTTEToken') {
      data = getCurrentTTEToken_();
    } else {
      throw new Error('Action GET tidak dikenal: ' + action);
    }

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';
    let data = null;

    if (action === 'verifyLogin') {
      data = verifyLogin_(body.username || '');
    } else if (action === 'verifyPin') {
      data = verifyPin_(body.pin || '');
    } else if (action === 'saveRecord') {
      data = saveRecord_(body.sheetName, body.record || {});
    } else if (action === 'deleteRecord') {
      data = deleteRecord_(body.sheetName, body.id);
    } else if (action === 'saveNotulensi') {
      data = saveNotulensi_(body.record || {});
    } else if (action === 'verifyTTEToken') {
      data = verifyTTEToken_(body.token || '');
    } else if (action === 'sendTestWhatsAppNotification' || action === 'sendTestNotification') {
      data = sendTestWhatsAppNotification_(body.jenis, body.namaItem, body.phone);
    } else if (action === 'checkAndSendWhatsAppReminders' || action === 'checkAndSendGmailReminders') {
      data = checkAndSendWhatsAppReminders_(body.phone);
    } else {
      throw new Error('Action POST tidak dikenal: ' + action);
    }

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const sheetId = props.getProperty('SPREADSHEET_ID');
  return sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.getActiveSpreadsheet();
}

function verifyLogin_(username) {
  const props = PropertiesService.getScriptProperties();
  const expected = props.getProperty('ADMIN_PASSWORD') || 'admin123';
  const ok = String(username || '').trim() === String(expected).trim();
  return { success: ok, message: ok ? 'Login berhasil' : 'Username/kode akses salah.' };
}

function verifyPin_(pin) {
  const props = PropertiesService.getScriptProperties();
  const expected = props.getProperty('ADMIN_PIN') || '1234';
  return { valid: String(pin || '').trim() === String(expected).trim() };
}

function getCurrentTTEToken_() {
  const now = new Date();
  const slotSec = 60;
  const epochSec = Math.floor(now.getTime() / 1000);
  const slot = Math.floor(epochSec / slotSec);
  const secondsLeft = slotSec - (epochSec % slotSec);
  const secret = PropertiesService.getScriptProperties().getProperty('TTE_SECRET') || 'MUSAFA_TTE_SECRET_2026';
  const rawHash = Utilities.computeDigest(Utilities.MacAlgorithm.HMAC_SHA_256, `${secret}:${slot}`, Utilities.Charset.UTF_8);
  const hex = rawHash.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('').toUpperCase();
  const token = hex.slice(0, 6);
  return { token: token, secondsLeft: secondsLeft };
}

function verifyTTEToken_(token) {
  const clean = String(token || '').trim().toUpperCase();
  if (!clean) return { valid: false, message: 'Token kosong.' };

  const curr = getCurrentTTEToken_();
  const now = new Date();
  const prevEpoch = Math.floor(now.getTime() / 1000) - 60;
  const prevSlot = Math.floor(prevEpoch / 60);
  const secret = PropertiesService.getScriptProperties().getProperty('TTE_SECRET') || 'MUSAFA_TTE_SECRET_2026';
  const prevHash = Utilities.computeDigest(Utilities.MacAlgorithm.HMAC_SHA_256, `${secret}:${prevSlot}`, Utilities.Charset.UTF_8);
  const prevToken = prevHash.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('').toUpperCase().slice(0, 6);

  if (clean === curr.token || clean === prevToken) {
    return {
      valid: true,
      signer: 'Muhammad Sufyan Fahriza',
      verifiedAt: Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy, HH:mm:ss') + ' WIB'
    };
  }
  return { valid: false, message: 'Token TTE tidak cocok atau sudah kedaluwarsa.' };
}

function getSheetRowsAsObjects_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (!values || values.length < 2) return [];
  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(c => c === '' || c === null)) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      let val = row[idx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, 'Asia/Jakarta', "yyyy-MM-dd'T'HH:mm");
      }
      obj[h] = val;
    });
    rows.push(obj);
  }
  return rows;
}

function getAllSheetData_() {
  const ss = getSpreadsheet_();
  return {
    agenda: getSheetRowsAsObjects_(ss, 'Agenda'),
    pelajaran: getSheetRowsAsObjects_(ss, 'Pelajaran'),
    ujian: getSheetRowsAsObjects_(ss, 'Ujian'),
    tugas: getSheetRowsAsObjects_(ss, 'Tugas'),
    notulensi: getSheetRowsAsObjects_(ss, 'Notulensi')
  };
}

function saveRecord_(sheetName, record) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);

  const values = sheet.getDataRange().getValues();
  let headers = values.length > 0 ? values[0].map(h => String(h || '').trim()) : [];

  const normalized = { ...record };
  if (!normalized.ID) {
    normalized.ID = 'ID-' + Date.now() + '-' + Math.floor(100 + Math.random() * 900);
  }
  if (sheetName === 'Pelajaran') {
    if (normalized.NamaMapel && !normalized.MataPelajaran) normalized.MataPelajaran = normalized.NamaMapel;
    if (normalized.NamaGuru && !normalized.GuruMapel) normalized.GuruMapel = normalized.NamaGuru;
  }
  if (sheetName === 'Ujian' && normalized.NamaMapel && !normalized.MataPelajaran) {
    normalized.MataPelajaran = normalized.NamaMapel;
  }
  if (sheetName === 'Tugas') {
    if (normalized.NamaMapel && !normalized.MataPelajaran) normalized.MataPelajaran = normalized.NamaMapel;
    if (normalized.NamaGuru && !normalized.GuruMapel) normalized.GuruMapel = normalized.NamaGuru;
  }

  if (headers.length === 0) {
    headers = Object.keys(normalized);
    sheet.appendRow(headers);
  } else {
    Object.keys(normalized).forEach(k => {
      if (headers.indexOf(k) === -1) {
        headers.push(k);
        sheet.getRange(1, headers.length).setValue(k);
      }
    });
  }

  const idColIdx = headers.indexOf('ID');
  let targetRowIndex = -1;
  if (idColIdx !== -1 && record.ID) {
    for (let r = 1; r < values.length; r++) {
      if (String(values[r][idColIdx]).trim() === String(record.ID).trim()) {
        targetRowIndex = r + 1;
        break;
      }
    }
  }

  const rowArr = headers.map(h => normalized[h] !== undefined ? normalized[h] : '');
  if (targetRowIndex > 0) {
    sheet.getRange(targetRowIndex, 1, 1, rowArr.length).setValues([rowArr]);
  } else {
    sheet.appendRow(rowArr);
  }

  return getAllSheetData_();
}

function deleteRecord_(sheetName, id) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return getAllSheetData_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return getAllSheetData_();
  const idColIdx = values[0].map(h => String(h || '').trim()).indexOf('ID');
  if (idColIdx === -1) return getAllSheetData_();

  for (let r = values.length - 1; r >= 1; r--) {
    if (String(values[r][idColIdx]).trim() === String(id).trim()) {
      sheet.deleteRow(r + 1);
      break;
    }
  }
  return getAllSheetData_();
}

function saveNotulensi_(record) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName('Notulensi');
  if (!sheet) sheet = ss.insertSheet('Notulensi');
  const values = sheet.getDataRange().getValues();
  const now = new Date();
  const tgl = record.Tanggal || (Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy, HH:mm:ss') + ' WIB');
  const tok = getCurrentTTEToken_().token;
  const judul = record.JudulRapat || record.Judul || 'Notulensi';
  const isi = record.IsiNotulensi || record.Isi || '';

  if (values.length === 0) {
    sheet.appendRow(['ID', 'Tanggal', 'JudulRapat', 'IsiNotulensi', 'TokenTTE']);
  }
  sheet.appendRow(['NOT-' + Date.now(), tgl, judul, isi, tok]);
  return getAllSheetData_();
}

function sendWhatsAppMessage_(phone, message) {
  const cleanPhone = normalizeWaPhone_(phone);
  const props = PropertiesService.getScriptProperties();
  const webhookUrl = String(props.getProperty('WA_WEBHOOK_URL') || '').trim();
  const apiToken = String(props.getProperty('WA_API_TOKEN') || '').trim();

  if (!webhookUrl) {
    return {
      sent: false,
      recipient: WA_DEFAULT_PHONE_LOCAL,
      phoneIntl: cleanPhone,
      statusText: 'Webhook WA belum diatur (WA_WEBHOOK_URL kosong)'
    };
  }

  const payload = {
    phone: cleanPhone,
    target: cleanPhone,
    to: cleanPhone,
    message: message,
    text: message
  };

  const headers = { 'Content-Type': 'application/json' };
  if (apiToken) {
    headers['Authorization'] = 'Bearer ' + apiToken;
  }

  const resp = UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    headers: headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  const ok = code >= 200 && code < 300;
  return {
    sent: ok,
    recipient: WA_DEFAULT_PHONE_LOCAL,
    phoneIntl: cleanPhone,
    httpCode: code,
    statusText: ok ? 'Terkirim otomatis ke WhatsApp' : ('Gagal kirim WA (HTTP ' + code + ')')
  };
}

function sendTestWhatsAppNotification_(jenis, namaItem, phone) {
  const isTugas = String(jenis || '').toLowerCase() === 'tugas';
  const labelItem = String(namaItem || (isTugas ? 'Tugas Sekolah' : 'Agenda Kegiatan')).trim();
  const msg = isTugas
    ? `🔔 *Pengingat MUSAFA Mobile*\nTugas *${labelItem}* akan segera dikumpulkan.`
    : `🔔 *Pengingat MUSAFA Mobile*\n1 jam lagi agenda *${labelItem}* akan segera dimulai.`;

  const waRes = sendWhatsAppMessage_(phone || WA_DEFAULT_PHONE_INTL, msg);
  return {
    ...waRes,
    message: msg
  };
}

function checkAndSendWhatsAppReminders_(phone) {
  const data = getAllSheetData_();
  const props = PropertiesService.getScriptProperties();
  const now = new Date();
  const oneHourMs = 60 * 60 * 1000;
  const oneDayMs = 24 * 60 * 60 * 1000;
  const sentMessages = [];

  (data.agenda || []).forEach(a => {
    if (a.Status !== 'Selesai' && a.JatuhTempo) {
      const target = new Date(String(a.JatuhTempo).replace(' ', 'T'));
      const diff = target.getTime() - now.getTime();
      const key = 'WA_AG_' + (a.ID || a.Judul) + '_' + String(a.JatuhTempo);
      if (diff > 0 && diff <= oneHourMs && !props.getProperty(key)) {
        const msg = `🔔 *Pengingat Agenda MUSAFA Mobile*\n1 jam lagi agenda *${a.Judul}* akan segera dimulai (Lokasi: ${a.Lokasi || '-'}).`;
        const res = sendWhatsAppMessage_(phone || WA_DEFAULT_PHONE_INTL, msg);
        if (res.sent) {
          props.setProperty(key, 'SENT');
          sentMessages.push(msg);
        }
      }
    }
  });

  (data.tugas || []).forEach(t => {
    if (t.Deadline) {
      const target = new Date(String(t.Deadline).replace(' ', 'T'));
      const diff = target.getTime() - now.getTime();
      const mapel = t.MataPelajaran || t.NamaMapel || 'Tugas';
      const detail = String(t.DetailTugas || '').split('\n')[0] || mapel;
      const key = 'WA_TG_' + (t.ID || detail) + '_' + String(t.Deadline);
      if (diff > 0 && diff <= oneDayMs && !props.getProperty(key)) {
        const msg = `🔔 *Pengingat Tugas MUSAFA Mobile*\nTugas *${detail}* (${mapel}) akan dikumpulkan pada ${String(t.Deadline).replace('T', ' ')}.`;
        const res = sendWhatsAppMessage_(phone || WA_DEFAULT_PHONE_INTL, msg);
        if (res.sent) {
          props.setProperty(key, 'SENT');
          sentMessages.push(msg);
        }
      }
    }
  });

  return {
    recipient: WA_DEFAULT_PHONE_LOCAL,
    sentCount: sentMessages.length,
    sentMessages: sentMessages
  };
}

function scheduledWhatsAppReminderTick() {
  checkAndSendWhatsAppReminders_(WA_DEFAULT_PHONE_INTL);
}

function installWhatsAppReminderTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(tr => {
    if (tr.getHandlerFunction() === 'scheduledWhatsAppReminderTick') {
      ScriptApp.deleteTrigger(tr);
    }
  });
  ScriptApp.newTrigger('scheduledWhatsAppReminderTick')
    .timeBased()
    .everyMinutes(15)
    .create();
}
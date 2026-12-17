const CONFIG = {
  sheetName: 'Registrations',
  eventName: '[EVENT NAME]',
  eventDateTime: '[DATE & TIME]',
  venue: '[VENUE]',
  fee: '[FEE AMOUNT]'
};

const COL = {
  timestamp: 1,
  name: 2,
  phone: 3,
  email: 4,
  batch: 5,
  paymentStatus: 6,
  token: 7,
  qrSent: 8,
  djEntry: 9,
  foodStatus: 10
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Event QR')
    .addItem('Send / Resend QR for Selected Row', 'sendQrForSelectedRow')
    .addItem('Bulk Send Missing QRs (All Paid Rows)', 'bulkSendMissingQrs')
    .addToUi();
}

function installEditTrigger() {
  const ss = SpreadsheetApp.getActive();
  const existing = ScriptApp.getProjectTriggers().some(function(trigger) {
    return trigger.getHandlerFunction() === 'handleSheetEdit';
  });

  if (!existing) {
    ScriptApp.newTrigger('handleSheetEdit')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  }
}

function handleSheetEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.sheetName ||
      e.range.getColumn() !== COL.paymentStatus ||
      e.range.getRow() < 2 ||
      String(e.value || '').trim().toLowerCase() !== 'paid') {
    return;
  }

  const sentAt = sheet.getRange(e.range.getRow(), COL.qrSent).getValue();
  if (sentAt) return;

  sendQrForRow_(sheet, e.range.getRow(), true);
}

function sendQrForSelectedRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const row = sheet.getActiveRange().getRow();

  if (sheet.getName() !== CONFIG.sheetName || row < 2) {
    throw new Error('Select a student row in the Registrations tab first.');
  }

  sendQrForRow_(sheet, row);
}

function bulkSendMissingQrs() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.sheetName);
  if (!sheet) throw new Error('Sheet tab "' + CONFIG.sheetName + '" was not found.');

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const rows = sheet.getRange(2, 1, lastRow - 1, COL.foodStatus).getValues();
  let sentCount = 0;
  rows.forEach(function(values, index) {
    const paid = String(values[COL.paymentStatus - 1]).trim().toLowerCase() === 'paid';
    const qrSent = values[COL.qrSent - 1];
    if (paid && !qrSent) {
      if (sendQrForRow_(sheet, index + 2, true)) sentCount++;
    }
  });

  SpreadsheetApp.getActive().toast('Sent ' + sentCount + ' QR email(s).', 'Event QR');
}

function sendQrForRow_(sheet, row, onlyIfMissing) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const values = sheet.getRange(row, 1, 1, COL.foodStatus).getValues()[0];
    if (onlyIfMissing && values[COL.qrSent - 1]) return false;
    if (String(values[COL.paymentStatus - 1]).trim().toLowerCase() !== 'paid') {
      throw new Error('Only students with Payment Status "Paid" can receive a QR ticket.');
    }

    const recipient = String(values[COL.email - 1]).trim();
    if (!recipient) throw new Error('The selected row has no email address.');

    let token = String(values[COL.token - 1]).trim();
    if (!token) {
      token = generateToken_();
      sheet.getRange(row, COL.token).setValue(token);
      SpreadsheetApp.flush();
    }

    const qrUrl = 'https://quickchart.io/qr?size=350&margin=2&text=' +
      encodeURIComponent(token);
    const response = UrlFetchApp.fetch(qrUrl, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) {
      throw new Error('QR image request failed (HTTP ' + response.getResponseCode() + ').');
    }

    const qrBlob = response.getBlob().setName('event-ticket-' + token + '.png');
    const name = String(values[COL.name - 1] || 'Guest');
    const subject = CONFIG.eventName + ' - Your event ticket';
    const htmlBody = '<p>Hello ' + escapeHtml_(name) + ',</p>' +
      '<p>Your payment is confirmed. Show the QR code below at the gate.</p>' +
      '<p><strong>' + escapeHtml_(CONFIG.eventName) + '</strong><br>' +
      escapeHtml_(CONFIG.eventDateTime) + '<br>' +
      escapeHtml_(CONFIG.venue) + '<br>Fee: ' + escapeHtml_(CONFIG.fee) + '</p>' +
      '<p>Pass ID: <strong>' + escapeHtml_(token) + '</strong></p>' +
      '<p><img src="cid:eventQr" alt="Event ticket QR code"></p>' +
      '<p>The QR code is also attached to this email. Keep it private; food entry can be used once.</p>';

    MailApp.sendEmail({
      to: recipient,
      subject: subject,
      htmlBody: htmlBody,
      inlineImages: { eventQr: qrBlob },
      attachments: [qrBlob]
    });

    sheet.getRange(row, COL.qrSent).setValue(new Date());
    return true;
  } finally {
    lock.releaseLock();
  }
}

function generateToken_() {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let token = '';
  for (let i = 0; i < 8; i++) {
    token += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return token;
}

function doGet(e) {
  let result;
  try {
    const token = e && e.parameter ? String(e.parameter.token || '').trim() : '';
    const gate = e && e.parameter ? String(e.parameter.gate || '').trim().toLowerCase() : '';
    result = verifyScan(token, gate);
  } catch (error) {
    result = { ok: false, title: 'System error', detail: error.message || String(error) };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function verifyScan(token, gate) {
  if (!token) return { ok: false, title: 'Pass ID required', detail: 'Scan a QR code or enter a Pass ID.' };
  if (gate !== 'dj' && gate !== 'food') {
    return { ok: false, title: 'Invalid gate', detail: 'Use the DJ or food scanner link.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.sheetName);
    if (!sheet) throw new Error('Sheet tab "' + CONFIG.sheetName + '" was not found.');

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false, title: 'Pass not found', detail: 'No registrations are available.' };

    const found = sheet.getRange(2, COL.token, lastRow - 1, 1)
      .createTextFinder(token)
      .matchEntireCell(true)
      .matchCase(false)
      .findNext();

    if (!found) return { ok: false, title: 'Pass not found', detail: 'This Pass ID is not in the registration sheet.' };

    const row = found.getRow();
    const values = sheet.getRange(row, 1, 1, COL.foodStatus).getValues()[0];
    if (String(values[COL.paymentStatus - 1]).trim().toLowerCase() !== 'paid') {
      return { ok: false, title: 'Payment pending', detail: 'This registration is not marked Paid.' };
    }

    const name = String(values[COL.name - 1] || 'Guest');
    const now = new Date();
    if (gate === 'dj') {
      const time = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd hh:mm:ss a');
      const existing = String(values[COL.djEntry - 1] || '').trim();
      sheet.getRange(row, COL.djEntry).setValue(existing ? existing + '\n' + time : time);
      SpreadsheetApp.flush();
      return { ok: true, title: 'DJ entry approved', detail: name + ' - entry recorded at ' + time + '.' };
    }

    const foodStatus = String(values[COL.foodStatus - 1] || '').trim();
    if (foodStatus.indexOf('USED at ') === 0) {
      return { ok: false, title: 'Food already used', detail: name + ' - ' + foodStatus + '.' };
    }

    const time = Utilities.formatDate(now, Session.getScriptTimeZone(), 'hh:mm a');
    const usedStatus = 'USED at ' + time;
    sheet.getRange(row, COL.foodStatus).setValue(usedStatus);
    SpreadsheetApp.flush();
    return { ok: true, title: 'Food entry approved', detail: name + ' - food pass recorded at ' + time + '.' };
  } finally {
    lock.releaseLock();
  }
}

function escapeHtml_(value) {
  return String(value).replace(/[&<>"']/g, function(character) {
    return {
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    }[character];
  });
}

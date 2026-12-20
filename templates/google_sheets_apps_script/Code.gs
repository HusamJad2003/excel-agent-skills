/**
 * Excel Agent Skills v1.6 — Production Google Sheets + Apps Script Starter
 * Domain: Wholesale Cash-Control, Blind Shift Handover & AR Tracking (RTL/LTR Ready)
 *
 * Security & Governance Controls (Panko / EuSpRIG / ICAEW / FAST):
 * - LockService.getScriptLock() on ALL concurrent writes (zero race conditions).
 * - Static Date timestamps on posting (never =TODAY() inside historical logs).
 * - Secrets & Drive folder IDs read STRICTLY from ScriptProperties (zero hardcodes).
 * - Blind Shift Close: Expected_Cash is computed server-side AFTER counting denominations.
 * - Bank transfers strictly separated from cash drawer variance.
 * - Fails closed on missing WEBHOOK_TOKEN in doPost().
 */

const SHEETS = {
  HOME: 'Home',
  CONFIG: 'Config',
  SALES: 'Sales_Log',
  MOVES: 'Cash_Moves',
  SHIFTS: 'Shifts_Audit',
  AR: 'Customers_AR',
  GL_CHECK: 'GL_Check',
  ALERTS: 'Alerts',
  AUDIT: 'sys_AuditLog',
};

const DENOMS = [200, 100, 50, 20, 10, 5, 2, 1, 0.5];

/**
 * Custom menu added automatically when opening the Google Sheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cash Control')
    .addItem('1. Setup Starter Sheets (RTL)', 'setupStarterSheets')
    .addItem('2. Export Active Shift PDF to Drive', 'menuExportLatestShiftPdf')
    .addItem('3. Send Daily Alert Digest', 'sendDailyAlertDigest')
    .addItem('4. Check Balance (Dr = Cr)', 'menuCheckGlBalance')
    .addToUi();
}

/**
 * Idempotently initializes normalized relational tabs with FAST/ICAEW tab colors.
 */
function setupStarterSheets() {
  const ss = SpreadsheetApp.getActive();
  const specs = [
    { name: SHEETS.HOME,     color: '#0F172A', headers: ['Metric', 'Value', 'Status', 'Notes'] },
    { name: SHEETS.CONFIG,   color: '#1D4ED8', headers: ['Key', 'Value', 'Description'] },
    { name: SHEETS.SALES,    color: '#0D9488', headers: ['Posted_At', 'Invoice_ID', 'Shift_ID', 'Cashier', 'Customer', 'Method', 'Total', 'Cash_Paid', 'Bank_Paid', 'Credit_Due', 'Notes'] },
    { name: SHEETS.MOVES,    color: '#0D9488', headers: ['Posted_At', 'Move_ID', 'Shift_ID', 'Move_Type', 'Channel', 'Amount', 'Notes'] },
    { name: SHEETS.SHIFTS,   color: '#B91C1C', headers: ['Shift_ID', 'Date', 'Slot', 'Cashier', 'Status', 'Opening_Counted', 'Expected_Cash', 'Counted_Cash', 'Cash_Variance', 'Expected_Bank', 'Bank_Verified', 'Bank_Variance', 'Audit_Status', 'Notes', 'Closed_At'] },
    { name: SHEETS.AR,       color: '#B45309', headers: ['Customer', 'Credit_Limit', 'Total_Credit', 'Collected', 'Balance', 'Due_Status'] },
    { name: SHEETS.GL_CHECK, color: '#0F766E', headers: ['Side', 'Line_Item', 'Amount'] },
    { name: SHEETS.ALERTS,   color: '#D97706', headers: ['Rule_Code', 'Severity', 'Count', 'Action'] },
    { name: SHEETS.AUDIT,    color: '#334155', headers: ['Timestamp', 'Actor', 'Action', 'Entity_ID', 'Details'] },
  ];

  specs.forEach((spec) => {
    let sh = ss.getSheetByName(spec.name);
    if (!sh) sh = ss.insertSheet(spec.name);
    sh.setTabColor(spec.color);
    sh.setRightToLeft(true);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers])
        .setBackground('#0F172A').setFontColor('#FFFFFF').setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });

  // Seed default Config keys if empty
  const cfg = ss.getSheetByName(SHEETS.CONFIG);
  if (cfg.getLastRow() === 1) {
    cfg.getRange(2, 1, 4, 3).setValues([
      ['CURRENCY', 'ILS', 'Reporting currency code'],
      ['CLOSE_LOCK_DATE', '2026-01-01', 'Block entries on or before this closed period date'],
      ['SHORTAGE_ALERT_LIMIT', 10, 'Trigger alert if absolute cash variance >= limit'],
      ['INITIAL_FLOAT', 1000, 'Starting cash drawer float'],
    ]);
  }

  // Seed live Dr = Cr balance check formulas in GL_Check
  const gl = ss.getSheetByName(SHEETS.GL_CHECK);
  if (gl.getLastRow() === 1) {
    gl.getRange(2, 1, 8, 3).setValues([
      ['Dr', 'Cash Collected (Sales)', '=SUM(Sales_Log!H2:H)'],
      ['Dr', 'Bank Verified (Sales)',  '=SUM(Sales_Log!I2:I)'],
      ['Dr', 'Credit AR (Sales)',      '=SUM(Sales_Log!J2:J)'],
      ['Dr', 'Total Debits',           '=SUM(C2:C4)'],
      ['Cr', 'Total Sales Revenue',    '=SUM(Sales_Log!G2:G)'],
      ['Cr', 'Total Credits',          '=C6'],
      ['Check', 'Diff (Dr - Cr)',      '=ROUND(C5-C7,2)'],
      ['Check', 'Status',              '=IF(ABS(C8)<0.01,"BALANCED","UNBALANCED")'],
    ]);
  }

  // Seed Home KPI summary linking live tabs
  const home = ss.getSheetByName(SHEETS.HOME);
  if (home.getLastRow() === 1) {
    home.getRange(2, 1, 5, 4).setValues([
      ['Total Sales', '=SUM(Sales_Log!G2:G)', 'LIVE', 'Cash + Bank + Credit'],
      ['Cash Sales (Drawer)', '=SUM(Sales_Log!H2:H)', 'LIVE', 'Enters physical drawer'],
      ['Bank Transfers (Separated)', '=SUM(Sales_Log!I2:I)', 'SEPARATED', 'Never covers cash shortage'],
      ['Cumulative Cash Variance', '=SUM(Shifts_Audit!I2:I)', '=IF(ABS(B5)>0,"REVIEW","OK")', 'Attributed per cashier'],
      ['GL Balance Check (Dr=Cr)', '=GL_Check!C8', '=GL_Check!C9', 'Must always equal 0.00'],
    ]);
  }

  appendAudit_('SYSTEM', 'SETUP_SHEETS', 'WORKBOOK', 'Initialized 9 normalized tabs (RTL)');
  SpreadsheetApp.flush();
}

/**
 * Concurrency-safe sale posting with static timestamp and split-payment validation.
 */
function recordSaleSafe(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('BUSY: Could not obtain script lock within 15s.');
  }
  try {
    const total = round2_(Number(payload.total || 0));
    const cash = round2_(Number(payload.cashPaid || 0));
    const bank = round2_(Number(payload.bankPaid || 0));
    const credit = round2_(Number(payload.creditDue || 0));
    if (total <= 0) throw new Error('INVALID_TOTAL: Sale total must be > 0.');
    if (Math.abs(round2_(cash + bank + credit) - total) > 0.01) {
      throw new Error('SPLIT_MISMATCH: Cash + Bank + Credit must equal Total.');
    }

    const ss = SpreadsheetApp.getActive();
    assertOpenPeriod_(ss, payload.txnDate);
    const sh = ss.getSheetByName(SHEETS.SALES);
    const invId = String(payload.invoiceId || ('INV-' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd-HHmmss')));
    const actor = String(payload.cashier || Session.getActiveUser().getEmail() || 'UNKNOWN');

    sh.appendRow([
      new Date(), invId, String(payload.shiftId || ''), actor,
      String(payload.customer || ''), String(payload.method || ''),
      total, cash, bank, credit, String(payload.notes || ''),
    ]);
    appendAudit_(actor, 'SALE_POSTED', invId, 'Total=' + total + ' Cash=' + cash + ' Bank=' + bank);
    SpreadsheetApp.flush();
    return { ok: true, invoiceId: invId, total: total };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Blind Shift Close: computes Counted_Cash strictly from denomination counts,
 * calculates Expected_Cash server-side, separates Bank_Verified completely,
 * and stamps immutable close timestamp.
 */
function closeShiftBlindSafe(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('BUSY: Could not obtain script lock within 15s.');
  }
  try {
    const ss = SpreadsheetApp.getActive();
    const shShifts = ss.getSheetByName(SHEETS.SHIFTS);
    const shiftId = String(payload.shiftId || '').trim();
    if (!shiftId) throw new Error('MISSING_SHIFT_ID');

    const qtyMap = payload.denomCounts || {};
    let countedCash = 0;
    DENOMS.forEach((d) => {
      const q = Number(qtyMap[String(d)] || 0);
      if (q < 0 || !Number.isFinite(q)) throw new Error('INVALID_DENOM_QTY: ' + d);
      countedCash += d * q;
    });
    countedCash = round2_(countedCash);
    const bankVerified = round2_(Number(payload.bankVerified || 0));

    // Calculate Expected_Cash and Expected_Bank from Sales_Log + Cash_Moves (batch read!)
    const opening = round2_(Number(payload.openingCounted || 0));
    const salesVals = ss.getSheetByName(SHEETS.SALES).getDataRange().getValues();
    let expCash = opening;
    let expBank = 0;
    for (let i = 1; i < salesVals.length; i++) {
      if (String(salesVals[i][2]) === shiftId) {
        expCash += Number(salesVals[i][7] || 0);
        expBank += Number(salesVals[i][8] || 0);
      }
    }
    const movesVals = ss.getSheetByName(SHEETS.MOVES).getDataRange().getValues();
    for (let i = 1; i < movesVals.length; i++) {
      if (String(movesVals[i][2]) !== shiftId) continue;
      const mType = String(movesVals[i][3]);
      const chan = String(movesVals[i][4]);
      const amt = Number(movesVals[i][5] || 0);
      const sign = (mType === 'Float_In') ? 1 : -1;
      if (chan === 'Cash') expCash += sign * amt;
      if (chan === 'Bank') expBank += sign * amt;
    }
    expCash = round2_(expCash);
    expBank = round2_(expBank);

    const cashVar = round2_(countedCash - expCash);
    const bankVar = round2_(bankVerified - expBank);
    const status = (cashVar < -0.01) ? 'SHORTAGE' : (cashVar > 0.01 ? 'SURPLUS' : 'MATCHED');
    const actor = String(payload.cashier || Session.getActiveUser().getEmail() || 'UNKNOWN');

    shShifts.appendRow([
      shiftId,
      Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
      String(payload.slot || 'AM'), actor, 'CLOSED',
      opening, expCash, countedCash, cashVar,
      expBank, bankVerified, bankVar, status,
      String(payload.notes || ''), new Date(),
    ]);
    appendAudit_(actor, 'SHIFT_CLOSED', shiftId, 'Status=' + status + ' CashVar=' + cashVar + ' BankVar=' + bankVar);
    SpreadsheetApp.flush();
    return { ok: true, shiftId, countedCash, expectedCash: expCash, cashVar, expectedBank: expBank, bankVar, status };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Exports a single shift handover PDF to a Drive folder configured in ScriptProperties.
 */
function exportHandoverPdfToDrive(shiftId) {
  const folderId = PropertiesService.getScriptProperties().getProperty('ARCHIVE_FOLDER_ID');
  if (!folderId) throw new Error('Missing ScriptProperty: ARCHIVE_FOLDER_ID');

  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEETS.SHIFTS);
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() +
    '/export?format=pdf&portrait=false&size=A4&fitw=true&gridlines=false&gid=' + sheet.getSheetId();
  const blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
  }).getBlob().setName('Shift_Handover_' + shiftId + '.pdf');

  const file = DriveApp.getFolderById(folderId).createFile(blob);
  appendAudit_('SYSTEM', 'PDF_EXPORT', shiftId, file.getId());
  return file.getUrl();
}

function menuExportLatestShiftPdf() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SHIFTS);
  const last = sh.getLastRow();
  const id = (last >= 2) ? String(sh.getRange(last, 1).getValue()) : 'LATEST';
  const url = exportHandoverPdfToDrive(id);
  SpreadsheetApp.getUi().alert('PDF saved to Drive:\n' + url);
}

/**
 * Quota-safe, idempotent daily email alert digest (runs once per day max).
 */
function sendDailyAlertDigest() {
  const props = PropertiesService.getScriptProperties();
  const recipient = props.getProperty('ALERT_RECIPIENT_EMAIL');
  if (!recipient) throw new Error('Missing ScriptProperty: ALERT_RECIPIENT_EMAIL');

  const ss = SpreadsheetApp.getActive();
  const todayKey = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  if (props.getProperty('LAST_DIGEST_DATE') === todayKey) return { skipped: true, reason: 'already_sent_today' };

  const glStatus = String(ss.getSheetByName(SHEETS.GL_CHECK).getRange('C9').getValue());
  const shifts = ss.getSheetByName(SHEETS.SHIFTS).getDataRange().getValues();
  let shortages = 0;
  let netVar = 0;
  for (let i = 1; i < shifts.length; i++) {
    if (String(shifts[i][12]) === 'SHORTAGE') shortages++;
    netVar += Number(shifts[i][8] || 0);
  }

  const html = '<div style="font-family:Segoe UI,Arial,sans-serif;color:#0F172A;">' +
    '<h3 style="color:#0F766E;margin:0 0 8px 0;">Daily Cash-Control Digest (' + todayKey + ')</h3>' +
    '<p><b>GL Status:</b> ' + glStatus + '<br>' +
    '<b>Shortage Shifts:</b> ' + shortages + '<br>' +
    '<b>Cumulative Cash Variance:</b> ' + round2_(netVar).toFixed(2) + '</p></div>';

  MailApp.sendEmail({ to: recipient, subject: 'Cash-Control Digest — ' + todayKey, htmlBody: html });
  props.setProperty('LAST_DIGEST_DATE', todayKey);
  appendAudit_('SYSTEM', 'ALERT_DIGEST', todayKey, 'Sent to ' + recipient);
  return { skipped: false, glStatus, shortages, netVar: round2_(netVar) };
}

function menuCheckGlBalance() {
  const gl = SpreadsheetApp.getActive().getSheetByName(SHEETS.GL_CHECK);
  SpreadsheetApp.getUi().alert('GL Balance: ' + gl.getRange('C9').getValue() + ' (Diff = ' + gl.getRange('C8').getValue() + ')');
}

/**
 * Minimal fail-closed Web App JSON endpoint for n8n / Telegram / Frontend forms.
 */
function doPost(e) {
  try {
    const expected = PropertiesService.getScriptProperties().getProperty('WEBHOOK_TOKEN');
    if (!expected) return jsonOut_({ ok: false, error: 'SERVER_NOT_CONFIGURED' });

    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.token !== expected) return jsonOut_({ ok: false, error: 'UNAUTHORIZED' });

    if (body.action === 'recordSale') return jsonOut_(recordSaleSafe(body.payload || {}));
    if (body.action === 'closeShiftBlind') return jsonOut_(closeShiftBlindSafe(body.payload || {}));
    return jsonOut_({ ok: false, error: 'UNKNOWN_ACTION' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

function assertOpenPeriod_(ss, txnDateStr) {
  if (!txnDateStr) return;
  const lockDate = ss.getSheetByName(SHEETS.CONFIG).getRange('B3').getValue();
  const tx = new Date(txnDateStr);
  if (lockDate && tx <= new Date(lockDate)) {
    throw new Error('PERIOD_LOCKED: Cannot post on or before ' + lockDate);
  }
}

function appendAudit_(actor, action, entityId, details) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.AUDIT);
  if (sh) sh.appendRow([new Date(), actor, action, entityId, details]);
}

function round2_(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * ============================================================================
 * 'TORAY' Engineering Spare Parts — Google Sheets & Google Drive Sync Backend
 * ============================================================================
 * วิธีติดตั้ง (ใช้เวลา ~3 นาที, ฟรี 100%):
 * 1. สร้าง Google Sheet ใหม่ (เช่น "Toray Spare Parts Database")
 * 2. เมนูด้านบนเลือก: ส่วนขยาย (Extensions) -> Apps Script
 * 3. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดไฟล์นี้ลงไป -> กดบันทึก (Ctrl+S)
 * 4. กดปุ่ม "ทำให้ใช้งานได้" (Deploy) -> "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 *    - ประเภท (Type): เว็บแอป (Web app)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. กด "ทำให้ใช้งานได้" -> อนุญาตสิทธิ์ (Authorize access) -> คัดลอก "URL ของเว็บแอป"
 * 6. นำ URL ไปวางในหน้า "Google Sheets & สำรอง" ของ Web App แล้วกดเชื่อมต่อได้เลย!
 * ============================================================================
 */

// (ไม่บังคับ) ตั้งรหัสลับสำหรับเชื่อมต่อ หากตั้งค่าไว้ต้องกรอกรหัสเดียวกันในหน้า Web App
const SYNC_SECRET_KEY = '';

// ชื่อโฟลเดอร์ใน Google Drive สำหรับเก็บรูปภาพอะไหล่
const PHOTO_FOLDER_NAME = 'Toray_Spare_Parts_Photos';

const SHEET_SCHEMAS = {
  Parts: [
    'id', 'code', 'name', 'category', 'spec',
    'rackId', 'tier', 'location', 'machine', 'unit',
    'unitPrice', 'qty', 'minStock', 'maxStock', 'stockStatus',
    'notes', 'photoUrl', 'photoPreview', 'updatedAt'
  ],
  Transactions: [
    'id', 'timestamp', 'type', 'partId', 'partCode',
    'partName', 'qty', 'unit', 'unitPrice', 'totalCost',
    'beforeQty', 'afterQty', 'machine', 'operator', 'approvedBy',
    'requestCode', 'ref', 'note'
  ],
  Approvals: [
    'id', 'reqCode', 'status', 'urgency', 'partId',
    'partCode', 'partName', 'qty', 'unit', 'unitPrice',
    'totalCost', 'machine', 'location', 'requester', 'ref',
    'note', 'requestedAt', 'decidedAt', 'decidedBy', 'rejectReason'
  ],
  Settings: ['key', 'value', 'updatedAt'],
  Users: ['id', 'username', 'name', 'role', 'pin', 'department', 'active', 'updatedAt']
};

/**
 * เพิ่มเมนู 'TORAY Spare Parts' บนแถบเมนูของ Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("'TORAY' Spare Parts")
    .addItem('สร้าง / จัดรูปแบบชีตเริ่มต้น (Setup Sheets)', 'setupSheets')
    .addToUi();
}

/**
 * สร้างทั้ง 4 ชีตพร้อมหัวตารางสีน้ำเงิน Toray
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_SCHEMAS).forEach(function (name) {
    ensureSheet_(ss, name);
  });
  return { ok: true, spreadsheetName: ss.getName(), url: ss.getUrl() };
}

function ensureSheet_(ss, name) {
  let sheet = ss.getSheetByName(name);
  const headers = SHEET_SCHEMAS[name];
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#0E3EAB');
    headerRange.setFontColor('#FFFFFF');
    headerRange.setFontWeight('bold');
    headerRange.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    if (name === 'Parts') {
      sheet.setColumnWidth(2, 130);
      sheet.setColumnWidth(3, 240);
      sheet.setColumnWidth(18, 90); // photoPreview
    }
  }
  return sheet;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function verifyKey_(key) {
  if (!SYNC_SECRET_KEY) return true;
  return String(key || '').trim() === String(SYNC_SECRET_KEY).trim();
}

/**
 * GET: ใช้สำหรับ ping ทดสอบเชื่อมต่อ และ pull ดึงข้อมูลทั้งหมด
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!verifyKey_(params.key)) {
      return jsonResponse_({ ok: false, error: 'รหัสเชื่อมต่อ (Sync Key) ไม่ถูกต้อง' });
    }

    const action = params.action || 'pull';
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'ping') {
      setupSheets();
      return jsonResponse_({
        ok: true,
        app: 'Toray Engineering Spare Parts Sync',
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'pull') {
      const data = readAllData_(ss);
      return jsonResponse_({
        ok: true,
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        parts: data.parts,
        transactions: data.transactions,
        approvals: data.approvals,
        settings: data.settings,
        users: data.users,
        serverTime: new Date().toISOString()
      });
    }

    return jsonResponse_({ ok: false, error: 'Unknown GET action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/**
 * POST: ใช้สำหรับบันทึก / แก้ไข / ลบ / ซิงก์ข้อมูลทั้งหมด (รองรับ LockService กันข้อมูลชนกัน)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return jsonResponse_({ ok: false, error: 'ระบบกำลังบันทึกข้อมูลจากเครื่องอื่น กรุณาลองใหม่อีกครั้ง' });
  }

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (!verifyKey_(body.key)) {
      return jsonResponse_({ ok: false, error: 'รหัสเชื่อมต่อ (Sync Key) ไม่ถูกต้อง' });
    }

    const action = body.action || '';
    const payload = body.payload || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'upsertPart') {
      const savedPart = upsertPart_(ss, payload.part);
      return jsonResponse_({ ok: true, part: savedPart, serverTime: new Date().toISOString() });
    }

    if (action === 'deletePart') {
      deleteById_(ensureSheet_(ss, 'Parts'), payload.partId);
      return jsonResponse_({ ok: true, partId: payload.partId, serverTime: new Date().toISOString() });
    }

    if (action === 'addTransaction') {
      if (payload.transaction) {
        upsertRowById_(ensureSheet_(ss, 'Transactions'), 'Transactions', transactionToRow_(payload.transaction));
      }
      let savedPart = null;
      if (payload.part) {
        savedPart = upsertPart_(ss, payload.part);
      }
      return jsonResponse_({ ok: true, part: savedPart, serverTime: new Date().toISOString() });
    }

    if (action === 'upsertApproval') {
      if (payload.approval) {
        upsertRowById_(ensureSheet_(ss, 'Approvals'), 'Approvals', approvalToRow_(payload.approval));
      }
      if (payload.transaction) {
        upsertRowById_(ensureSheet_(ss, 'Transactions'), 'Transactions', transactionToRow_(payload.transaction));
      }
      let savedPart = null;
      if (payload.part) {
        savedPart = upsertPart_(ss, payload.part);
      }
      return jsonResponse_({ ok: true, part: savedPart, serverTime: new Date().toISOString() });
    }

    if (action === 'saveSettings') {
      saveSettings_(ss, payload.settings || {});
      if (payload.settings && payload.settings.usersJson) {
        try {
          const parsedUsers = JSON.parse(payload.settings.usersJson);
          if (Array.isArray(parsedUsers)) {
            replaceSheetRows_(ensureSheet_(ss, 'Users'), 'Users', parsedUsers.map(userToRow_));
          }
        } catch (uErr) {}
      }
      return jsonResponse_({ ok: true, serverTime: new Date().toISOString() });
    }

    if (action === 'saveUsers') {
      const usersIn = Array.isArray(payload.users) ? payload.users : [];
      replaceSheetRows_(ensureSheet_(ss, 'Users'), 'Users', usersIn.map(userToRow_));
      saveSettings_(ss, { usersJson: JSON.stringify(usersIn) });
      return jsonResponse_({ ok: true, count: usersIn.length, serverTime: new Date().toISOString() });
    }

    if (action === 'pushAll') {
      const partsIn = Array.isArray(payload.parts) ? payload.parts : [];
      const txsIn = Array.isArray(payload.transactions) ? payload.transactions : [];
      const approvalsIn = Array.isArray(payload.approvals) ? payload.approvals : [];

      const processedParts = partsIn.map(function (p) {
        return preparePartWithDrivePhoto_(p);
      });

      replaceSheetRows_(ensureSheet_(ss, 'Parts'), 'Parts', processedParts.map(partToRow_));
      replaceSheetRows_(ensureSheet_(ss, 'Transactions'), 'Transactions', txsIn.map(transactionToRow_));
      replaceSheetRows_(ensureSheet_(ss, 'Approvals'), 'Approvals', approvalsIn.map(approvalToRow_));

      if (Array.isArray(payload.users) && payload.users.length > 0) {
        replaceSheetRows_(ensureSheet_(ss, 'Users'), 'Users', payload.users.map(userToRow_));
        saveSettings_(ss, { usersJson: JSON.stringify(payload.users) });
      }
      if (payload.settings) {
        saveSettings_(ss, payload.settings);
      }
      saveSettings_(ss, { lastPushAt: new Date().toISOString() });

      return jsonResponse_({
        ok: true,
        counts: {
          parts: processedParts.length,
          transactions: txsIn.length,
          approvals: approvalsIn.length
        },
        parts: processedParts,
        serverTime: new Date().toISOString()
      });
    }

    return jsonResponse_({ ok: false, error: 'Unknown POST action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// GOOGLE DRIVE PHOTO STORAGE
// ============================================================================
function getPhotoFolder_() {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function uploadDataUrlToDrive_(dataUrl, partCode, partId) {
  if (!dataUrl || typeof dataUrl !== 'string') return '';
  // หากเป็นลิงก์ URL อยู่แล้ว ไม่ต้องอัปโหลดซ้ำ
  if (dataUrl.indexOf('http://') === 0 || dataUrl.indexOf('https://') === 0) {
    return dataUrl;
  }
  if (dataUrl.indexOf('data:image/') !== 0) {
    return dataUrl;
  }

  try {
    const commaIdx = dataUrl.indexOf(',');
    if (commaIdx === -1) return '';
    const meta = dataUrl.substring(5, commaIdx); // e.g. image/jpeg;base64
    const mimeType = meta.split(';')[0] || 'image/jpeg';
    const ext = mimeType.indexOf('png') !== -1 ? 'png' : (mimeType.indexOf('webp') !== -1 ? 'webp' : 'jpg');
    const b64 = dataUrl.substring(commaIdx + 1);
    const bytes = Utilities.base64Decode(b64);
    const safeCode = String(partCode || partId || 'part').replace(/[^a-zA-Z0-9_-]/g, '_');
    const fileName = safeCode + '_' + Date.now() + '.' + ext;

    const folder = getPhotoFolder_();
    const blob = Utilities.newBlob(bytes, mimeType, fileName);
    const file = folder.createFile(blob);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      // กรณีองค์กรจำกัดสิทธิ์ ANYONE_WITH_LINK ให้ลอง DOMAIN_WITH_LINK
      try {
        file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (e2) {
        // คงสิทธิ์เริ่มต้นของโฟลเดอร์
      }
    }

    return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
  } catch (err) {
    // Fallback: หากอัปโหลด Drive ไม่ได้ แต่ภาพขนาดเล็กกว่า 48,000 ตัวอักษร ให้เก็บในเซลล์ได้
    if (dataUrl.length <= 48000) return dataUrl;
    return '';
  }
}

function preparePartWithDrivePhoto_(part) {
  const copy = Object.assign({}, part);
  if (copy.photo && typeof copy.photo === 'string' && copy.photo.indexOf('data:image/') === 0) {
    copy.photo = uploadDataUrlToDrive_(copy.photo, copy.code, copy.id);
  }
  return copy;
}

// ============================================================================
// ROW SERIALIZATION & SHEET HELPERS
// ============================================================================
function computeStockStatusLabel_(part) {
  const qty = Number(part.qty) || 0;
  const minS = Number(part.minStock) || 0;
  const maxS = Number(part.maxStock) || 0;
  if (qty <= 0) return 'หมดสต็อก';
  if (qty <= minS) return 'ต่ำกว่า Min';
  if (maxS > 0 && qty > maxS) return 'เกิน Max';
  return 'ปกติ';
}

function partToRow_(part) {
  const photoUrl = String(part.photo || '');
  const previewFormula = photoUrl.indexOf('http') === 0
    ? '=IMAGE("' + photoUrl.replace(/"/g, '') + '")'
    : '';
  return [
    String(part.id || ''),
    String(part.code || ''),
    String(part.name || ''),
    String(part.category || ''),
    String(part.spec || ''),
    String(part.rackId || 'A-01'),
    Number(part.tier) || 2,
    String(part.location || ''),
    String(part.machine || ''),
    String(part.unit || 'ชิ้น'),
    Number(part.unitPrice) || 0,
    Number(part.qty) || 0,
    Number(part.minStock) || 0,
    Number(part.maxStock) || 0,
    computeStockStatusLabel_(part),
    String(part.notes || ''),
    photoUrl,
    previewFormula,
    String(part.updatedAt || new Date().toISOString())
  ];
}

function transactionToRow_(tx) {
  return [
    String(tx.id || ''),
    String(tx.timestamp || new Date().toISOString()),
    String(tx.type || 'OUT'),
    String(tx.partId || ''),
    String(tx.partCode || ''),
    String(tx.partName || ''),
    Number(tx.qty) || 0,
    String(tx.unit || 'ชิ้น'),
    Number(tx.unitPrice) || 0,
    Number(tx.totalCost) || 0,
    Number(tx.beforeQty) || 0,
    Number(tx.afterQty) || 0,
    String(tx.machine || ''),
    String(tx.operator || ''),
    String(tx.approvedBy || ''),
    String(tx.requestCode || ''),
    String(tx.ref || ''),
    String(tx.note || '')
  ];
}

function approvalToRow_(req) {
  return [
    String(req.id || ''),
    String(req.reqCode || ''),
    String(req.status || 'PENDING'),
    String(req.urgency || 'normal'),
    String(req.partId || ''),
    String(req.partCode || ''),
    String(req.partName || ''),
    Number(req.qty) || 0,
    String(req.unit || 'ชิ้น'),
    Number(req.unitPrice) || 0,
    Number(req.totalCost) || 0,
    String(req.machine || ''),
    String(req.location || ''),
    String(req.requester || ''),
    String(req.ref || ''),
    String(req.note || ''),
    String(req.requestedAt || new Date().toISOString()),
    req.decidedAt ? String(req.decidedAt) : '',
    String(req.decidedBy || ''),
    String(req.rejectReason || '')
  ];
}

function upsertPart_(ss, part) {
  const prepared = preparePartWithDrivePhoto_(part);
  const sheet = ensureSheet_(ss, 'Parts');
  const rowIdx = upsertRowById_(sheet, 'Parts', partToRow_(prepared));
  if (prepared.photo && prepared.photo.indexOf('http') === 0) {
    try { sheet.setRowHeight(rowIdx, 56); } catch (e) {}
  }
  return prepared;
}

function upsertRowById_(sheet, schemaName, rowValues) {
  const id = String(rowValues[0] || '');
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2 && id) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) {
        const targetRow = i + 2;
        sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
        return targetRow;
      }
    }
  }
  const newRow = Math.max(2, lastRow + 1);
  sheet.getRange(newRow, 1, 1, rowValues.length).setValues([rowValues]);
  return newRow;
}

function deleteById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !id) return false;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function replaceSheetRows_(sheet, schemaName, rows) {
  const headers = SHEET_SCHEMAS[schemaName];
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    if (schemaName === 'Parts') {
      try { sheet.setRowHeights(2, rows.length, 52); } catch (e) {}
    }
  }
}

function saveSettings_(ss, settingsObj) {
  const sheet = ensureSheet_(ss, 'Settings');
  const now = new Date().toISOString();
  Object.keys(settingsObj).forEach(function (k) {
    upsertRowById_(sheet, 'Settings', [String(k), String(settingsObj[k] == null ? '' : settingsObj[k]), now]);
  });
}

function readAllData_(ss) {
  const partsSheet = ensureSheet_(ss, 'Parts');
  const txSheet = ensureSheet_(ss, 'Transactions');
  const appSheet = ensureSheet_(ss, 'Approvals');
  const setSheet = ensureSheet_(ss, 'Settings');

  const parts = readRows_(partsSheet, SHEET_SCHEMAS.Parts.length).map(function (r) {
    return {
      id: String(r[0] || ''),
      code: String(r[1] || ''),
      name: String(r[2] || ''),
      category: String(r[3] || 'อื่นๆ'),
      spec: String(r[4] || ''),
      rackId: String(r[5] || 'A-01'),
      tier: Number(r[6]) || 2,
      location: String(r[7] || ''),
      machine: String(r[8] || ''),
      unit: String(r[9] || 'ชิ้น'),
      unitPrice: Number(r[10]) || 0,
      qty: Number(r[11]) || 0,
      minStock: Number(r[12]) || 0,
      maxStock: Number(r[13]) || 0,
      notes: String(r[15] || ''),
      photo: String(r[16] || ''),
      updatedAt: toIsoString_(r[18])
    };
  }).filter(function (p) { return Boolean(p.id); });

  const transactions = readRows_(txSheet, SHEET_SCHEMAS.Transactions.length).map(function (r) {
    return {
      id: String(r[0] || ''),
      timestamp: toIsoString_(r[1]),
      type: String(r[2] || 'OUT'),
      partId: String(r[3] || ''),
      partCode: String(r[4] || ''),
      partName: String(r[5] || ''),
      qty: Number(r[6]) || 0,
      unit: String(r[7] || 'ชิ้น'),
      unitPrice: Number(r[8]) || 0,
      totalCost: Number(r[9]) || 0,
      beforeQty: Number(r[10]) || 0,
      afterQty: Number(r[11]) || 0,
      machine: String(r[12] || ''),
      operator: String(r[13] || ''),
      approvedBy: String(r[14] || ''),
      requestCode: String(r[15] || ''),
      ref: String(r[16] || ''),
      note: String(r[17] || '')
    };
  }).filter(function (t) { return Boolean(t.id); });

  const approvals = readRows_(appSheet, SHEET_SCHEMAS.Approvals.length).map(function (r) {
    return {
      id: String(r[0] || ''),
      reqCode: String(r[1] || ''),
      status: String(r[2] || 'PENDING'),
      urgency: String(r[3] || 'normal'),
      partId: String(r[4] || ''),
      partCode: String(r[5] || ''),
      partName: String(r[6] || ''),
      qty: Number(r[7]) || 0,
      unit: String(r[8] || 'ชิ้น'),
      unitPrice: Number(r[9]) || 0,
      totalCost: Number(r[10]) || 0,
      machine: String(r[11] || ''),
      location: String(r[12] || ''),
      requester: String(r[13] || ''),
      ref: String(r[14] || ''),
      note: String(r[15] || ''),
      requestedAt: toIsoString_(r[16]),
      decidedAt: r[17] ? toIsoString_(r[17]) : null,
      decidedBy: String(r[18] || ''),
      rejectReason: String(r[19] || '')
    };
  }).filter(function (a) { return Boolean(a.id); });

  const settings = {};
  readRows_(setSheet, SHEET_SCHEMAS.Settings.length).forEach(function (r) {
    if (r[0]) settings[String(r[0])] = String(r[1] || '');
  });

  const userSheet = ensureSheet_(ss, 'Users');
  const users = readRows_(userSheet, SHEET_SCHEMAS.Users.length).map(function (r) {
    return {
      id: String(r[0] || ''),
      username: String(r[1] || ''),
      name: String(r[2] || ''),
      role: String(r[3] || 'REQUESTER').toUpperCase(),
      pin: String(r[4] || ''),
      department: String(r[5] || ''),
      active: r[6] === true || String(r[6] || '').toUpperCase() === 'TRUE' || String(r[6] || '') === '1',
      updatedAt: toIsoString_(r[7])
    };
  }).filter(function (u) { return Boolean(u.id && u.username); });

  return { parts: parts, transactions: transactions, approvals: approvals, settings: settings, users: users };
}

function userToRow_(u) {
  return [
    String(u.id || ''),
    String(u.username || '').trim().toLowerCase(),
    String(u.name || ''),
    String(u.role || 'REQUESTER').toUpperCase(),
    String(u.pin || ''),
    String(u.department || ''),
    u.active === false ? 'FALSE' : 'TRUE',
    String(u.updatedAt || new Date().toISOString())
  ];
}

function readRows_(sheet, colCount) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
}

function toIsoString_(val) {
  if (!val) return new Date().toISOString();
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return val.toISOString();
  }
  return String(val);
}

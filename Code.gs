// ─────────────────────────────────────────────────────────────
// Learning Agility Simulation — Google Apps Script Backend
// วิธีใช้:
//   1. เปิด Google Sheet → Extensions → Apps Script
//   2. วางโค้ดนี้ทั้งหมดแทน Code.gs เดิม
//   3. Deploy → New deployment → Web App
//      Execute as: Me | Who has access: Anyone
//   4. คัดลอก URL → วางใน LA_Sim_v2.html ที่ GAS_URL = '...'
// ─────────────────────────────────────────────────────────────

const SHEET_NAME = 'Results';

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ชื่อ-นามสกุล', 'รหัสพนักงาน', 'วันที่',
      'Change Agility %', 'วิเคราะห์ Change Agility',
      'Mental Agility %', 'วิเคราะห์ Mental Agility',
      'People Agility %', 'วิเคราะห์ People Agility',
      'Results Agility %', 'วิเคราะห์ Results Agility',
      'AI Mindset %', 'วิเคราะห์ AI Mindset',
      'จุดแข็ง'
    ]);
    // Style header row
    const hdr = sheet.getRange(1, 1, 1, 15);
    hdr.setBackground('#1a1a2e').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ── รับข้อมูลจาก Simulation (POST) ──────────────────────────
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getOrCreateSheet();
    const ip = data.interp || {};
    sheet.appendRow([
      data.name     || '-',
      data.empId    || '-',
      data.date     || new Date().toLocaleString('th-TH'),
      (data.ca || 0) + '%',  ip.CA || '-',
      (data.ma || 0) + '%',  ip.MA || '-',
      (data.pa || 0) + '%',  ip.PA || '-',
      (data.ra || 0) + '%',  ip.RA || '-',
      (data.ai || 0) + '%',  ip.AI || '-',
      data.strongest || '-'
    ]);
    return jsonResponse({ status: 'ok' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

// ── ส่งข้อมูลให้ Admin Panel (GET) ──────────────────────────
function doGet(e) {
  const action = (e.parameter && e.parameter.action) || 'get';

  if (action === 'clear') {
    const sheet = getOrCreateSheet();
    if (sheet.getLastRow() > 1) {
      sheet.deleteRows(2, sheet.getLastRow() - 1);
    }
    return jsonResponse({ status: 'cleared' });
  }

  // action === 'get'
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return jsonResponse([]);

  const values = sheet.getRange(2, 1, lastRow - 1, 15).getValues();
  const results = values.map(row => ({
    name:     row[0],
    empId:    row[1],
    date:     row[2],
    ca:       parseInt(row[3])  || 0,
    ma:       parseInt(row[5])  || 0,
    pa:       parseInt(row[7])  || 0,
    ra:       parseInt(row[9])  || 0,
    ai:       parseInt(row[11]) || 0,
    strongest: row[14],
    interp: {
      CA: row[4],  MA: row[6],
      PA: row[8],  RA: row[10], AI: row[12]
    }
  }));

  return jsonResponse(results);
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

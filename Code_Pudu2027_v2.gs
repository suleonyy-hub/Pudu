/**
 * 鳳子普庵宮 - 2027 普渡報名登記、智慧配桌與 A4 列印系統 (第二階段完整版)
 * 對應試算表分頁：
 * 1. 2027_普渡報名總表 (新增第13欄 M欄: 桌號)
 * 2. 2026_歷史續報底稿
 * 3. 系統參數設定
 * 4. 已作廢紀錄
 */

function doGet(e) {
  const action = (e.parameter && e.parameter.action) || 'getData';
  const pin = (e.parameter && e.parameter.pin) || '';
  if (action === 'getData') {
    return jsonResponse({ status: 'success', data: buildDashboardData(pin) });
  }
  return jsonResponse({ status: 'error', message: '未知的 GET 請求' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const pin = payload.pin || '';

    if (action === 'verifyPin') {
      if (checkAdminPin(pin)) {
        return jsonResponse({ status: 'success', data: buildDashboardData(pin) });
      }
      return jsonResponse({ status: 'error', message: '幹部 PIN 碼錯誤！' });
    }

    if (!checkAdminPin(pin)) {
      return jsonResponse({ status: 'error', message: '權限不足，請先解鎖幹部密碼！' });
    }

    if (action === 'addRegistrations') {
      const result = addBatchRegistrations(payload);
      return jsonResponse({ status: 'success', data: result });
    }

    if (action === 'togglePayStatus') {
      togglePaymentStatus(payload.regId, payload.payStatus, payload.payMethod);
      return jsonResponse({ status: 'success', data: buildDashboardData(pin) });
    }

    if (action === 'voidRegistration') {
      voidSingleRegistration(payload.regId);
      return jsonResponse({ status: 'success', data: buildDashboardData(pin) });
    }

    if (action === 'saveTableAssignments') {
      saveTableAssignments(payload.assignments || []);
      return jsonResponse({ status: 'success', data: buildDashboardData(pin) });
    }

    return jsonResponse({ status: 'error', message: '未知的 POST 操作' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function getConfigMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('系統參數設定');
  const map = {
    '法會年度': '2027',
    '每份報名金額': '1500',
    '四大分配子宮': '紫授宮,綠荷宮,龍虎福德宮,藏庵宮',
    '幹部管理PIN碼': '1688',
    '每桌預估容納份數': '4.5'
  };
  if (!sheet) return map;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    const v = String(rows[i][1] || '').trim();
    if (k) map[k] = v;
  }
  return map;
}

function checkAdminPin(inputPin) {
  if (!inputPin) return false;
  const cfg = getConfigMap();
  return String(inputPin).trim() === String(cfg['幹部管理PIN碼'] || '1688').trim();
}

function ensureTableHeader(sheet) {
  if (!sheet) return;
  const m1 = sheet.getRange(1, 13).getValue();
  if (!m1) {
    sheet.getRange(1, 13).setValue('桌號');
  }
}

function buildDashboardData(pin) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfigMap();
  const isAdmin = checkAdminPin(pin);
  const palaces = (cfg['四大分配子宮'] || '紫授宮,綠荷宮,龍虎福德宮,藏庵宮')
    .split(',').map(s => s.trim()).filter(Boolean);
  const unitPrice = Number(cfg['每份報名金額']) || 1500;
  const perTableCap = Number(cfg['每桌預估容納份數']) || 4.5;

  const regSheet = ss.getSheetByName('2027_普渡報名總表');
  ensureTableHeader(regSheet);
  const regRows = regSheet ? regSheet.getDataRange().getValues() : [];
  const registrations = [];

  const palaceStats = {};
  palaces.forEach(p => {
    palaceStats[p] = { palace: p, ancestorCount: 0, spiritCount: 0, totalCount: 0 };
  });

  const contactMap = {};
  let ancestorTotal = 0;
  let spiritTotal = 0;
  let paidAmountTotal = 0;
  let unpaidAmountTotal = 0;

  for (let i = 1; i < regRows.length; i++) {
    const r = regRows[i];
    if (!r[0]) continue;
    const item = {
      id: String(r[0]).trim(),
      date: formatDateStr(r[1]),
      category: String(r[2] || '').trim(),
      applicant: String(r[3] || '').trim(),
      target: String(r[4] || '').trim(),
      address: String(r[5] || '').trim(),
      palace: String(r[6] || '').trim(),
      contact: String(r[7] || '未指定').trim(),
      amount: Number(r[8]) || unitPrice,
      payStatus: String(r[9] || '未繳').trim(),
      payMethod: String(r[10] || '').trim(),
      note: String(r[11] || '').trim(),
      tableNo: String(r[12] || '').trim()
    };
    registrations.push(item);

    const isAncestor = item.category.indexOf('祖先') !== -1 || item.category.indexOf('先靈') !== -1;
    if (isAncestor) ancestorTotal++;
    else spiritTotal++;

    if (item.payStatus === '已繳') paidAmountTotal += item.amount;
    else unpaidAmountTotal += item.amount;

    if (item.palace) {
      if (!palaceStats[item.palace]) {
        palaceStats[item.palace] = { palace: item.palace, ancestorCount: 0, spiritCount: 0, totalCount: 0 };
      }
      if (isAncestor) palaceStats[item.palace].ancestorCount++;
      else palaceStats[item.palace].spiritCount++;
      palaceStats[item.palace].totalCount++;
    }

    const cKey = item.contact || '未指定';
    if (!contactMap[cKey]) {
      contactMap[cKey] = { contact: cKey, totalCount: 0, paidCount: 0, unpaidCount: 0, totalAmount: 0, paidAmount: 0 };
    }
    contactMap[cKey].totalCount++;
    contactMap[cKey].totalAmount += item.amount;
    if (item.payStatus === '已繳') {
      contactMap[cKey].paidCount++;
      contactMap[cKey].paidAmount += item.amount;
    } else {
      contactMap[cKey].unpaidCount++;
    }
  }

  const histSheet = ss.getSheetByName('2026_歷史續報底稿');
  const histRows = histSheet ? histSheet.getDataRange().getValues() : [];
  const historyList = [];
  const renewedSet = new Set(registrations.map(x => `${x.category}|${x.applicant}|${x.target}`));

  for (let i = 1; i < histRows.length; i++) {
    const h = histRows[i];
    if (!h[2] && !h[3]) continue;
    const cat = String(h[1] || '').trim();
    const app = String(h[2] || '').trim();
    const tgt = String(h[3] || '').trim();
    historyList.push({
      oldNo: String(h[0] || '').trim(),
      category: cat,
      applicant: app,
      target: tgt,
      address: String(h[4] || '').trim(),
      palace: String(h[5] || '').trim(),
      contact: String(h[6] || '').trim(),
      isRenewed2027: renewedSet.has(`${cat}|${app}|${tgt}`)
    });
  }

  const palaceList = Object.values(palaceStats);
  let recommendedPalace = palaces[0] || '紫授宮';
  if (palaceList.length > 0) {
    const sorted = [...palaceList].sort((a, b) => a.totalCount - b.totalCount);
    recommendedPalace = sorted[0].palace;
  }

  const contactSet = new Set();
  historyList.forEach(h => { if (h.contact) contactSet.add(h.contact.replace(/x$/i, '')); });
  registrations.forEach(r => { if (r.contact && r.contact !== '未指定') contactSet.add(r.contact); });

  return {
    isAdmin,
    year: cfg['法會年度'] || '2027',
    unitPrice,
    perTableCap,
    palaces,
    recommendedPalace,
    summary: {
      totalCount: registrations.length,
      ancestorTotal,
      spiritTotal,
      grandAmount: registrations.reduce((s, x) => s + x.amount, 0),
      paidAmountTotal,
      unpaidAmountTotal
    },
    palaceList,
    contactList: Object.values(contactMap).sort((a, b) => b.totalCount - a.totalCount),
    allContacts: Array.from(contactSet),
    registrations: registrations.reverse(),
    historyList
  };
}

function addBatchRegistrations(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('2027_普渡報名總表');
  ensureTableHeader(sheet);
  const cfg = getConfigMap();
  const unitPrice = Number(cfg['每份報名金額']) || 1500;
  const items = payload.items || [];
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

  const lastRow = sheet.getLastRow();
  let seq = lastRow;

  const rowsToAppend = items.map(it => {
    const regId = 'PD27-' + String(seq++).padStart(3, '0');
    return [
      regId,
      todayStr,
      it.category || '歷代祖先/先靈',
      it.applicant || '',
      it.target || '',
      it.address || '',
      it.palace || '',
      it.contact || '',
      unitPrice,
      it.payStatus || '未繳',
      it.payStatus === '已繳' ? (it.payMethod || '現金') : '',
      it.note || '',
      it.tableNo || ''
    ];
  });

  if (rowsToAppend.length > 0) {
    sheet.getRange(lastRow + 1, 1, rowsToAppend.length, 13).setValues(rowsToAppend);
  }
  return buildDashboardData(payload.pin);
}

function saveTableAssignments(assignments) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('2027_普渡報名總表');
  ensureTableHeader(sheet);
  const rows = sheet.getDataRange().getValues();
  const assignMap = {};
  assignments.forEach(a => {
    if (a.id) assignMap[String(a.id).trim()] = String(a.tableNo || '').trim();
  });
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim();
    if (id && Object.prototype.hasOwnProperty.call(assignMap, id)) {
      sheet.getRange(i + 1, 13).setValue(assignMap[id]);
    }
  }
}

function togglePaymentStatus(regId, payStatus, payMethod) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('2027_普渡報名總表');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(regId).trim()) {
      sheet.getRange(i + 1, 10).setValue(payStatus);
      sheet.getRange(i + 1, 11).setValue(payStatus === '已繳' ? (payMethod || '現金') : '');
      break;
    }
  }
}

function voidSingleRegistration(regId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('2027_普渡報名總表');
  const voidSheet = ss.getSheetByName('已作廢紀錄');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(regId).trim()) {
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
      voidSheet.appendRow([nowStr, ...rows[i]]);
      sheet.deleteRow(i + 1);
      break;
    }
  }
}

function formatDateStr(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

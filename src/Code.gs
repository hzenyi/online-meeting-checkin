/**
 * 線上會議／研習簽到系統（Google Apps Script 版）
 * 後端核心：Code.gs
 * 支援：多研習／會議並行管理、欄位選填說明、PDF 簽到表生成與 Drive 歸檔、doPost JSON API（供 GitHub Pages 串接）
 */

const SHEET_NAMES = {
  CONFIG: 'Config_會議設定',
  EVENTS: 'Events_活動清單',
  FIELDS: 'Fields_欄位設定',
  LOGS: 'Logs_簽到紀錄'
};

const DEFAULT_EVENT_ID = 'EVT-001';

const DEFAULT_CONFIG_ROWS = [
  ['meetingName', '會議名稱', '校務發展會議', '預設活動名稱（已遷移至 Events_活動清單）'],
  ['meetingDate', '會議日期', '', '預設活動日期（已遷移至 Events_活動清單）'],
  ['checkinMode', '簽到模式', 'dual', 'single = 僅簽到（1次）；dual = 簽到＋簽退（2次）'],
  ['openStatus', '開放狀態', 'open', 'open = 開放簽到中；closed = 已截止'],
  ['driveFolderId', 'Drive資料夾ID', '', '預設活動 Drive 資料夾 ID'],
  ['parentFolderId', '母資料夾ID', '', '留空則預設建立於「此試算表所在的同一資料夾」'],
  ['adminPassword', '管理員密碼', 'admin1234', '後台登入密碼（建議部署後於後台修改）'],
  ['defaultEventId', '預設活動ID', DEFAULT_EVENT_ID, '未指定 ?event= 時的預設活動']
];

const DEFAULT_FIELDS = [
  { id: 'name', label: '姓名', type: 'text', required: true, options: '', order: 1, description: '' },
  { id: 'title', label: '職稱', type: 'text', required: false, options: '', order: 2, description: '' },
  { id: 'signature', label: '手寫簽名', type: 'signature', required: true, options: '', order: 3, description: '' }
];

function getTodayTaipei_() {
  return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
}

function getNowTaipei_() {
  return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
}

function sanitizeName_(str, fallback) {
  const cleaned = String(str == null ? '' : str)
    .replace(/[\\/:*?"<>|\r\n\t]+/g, '_')
    .trim();
  return cleaned || (fallback || '未命名');
}

function escapeHtmlServer_(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * 首次啟動或升級初始化四個標準工作表
 */
function setupInitialSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('找不到綁定的 Google 試算表。');
  }

  const today = getTodayTaipei_();

  // 1. Config_會議設定
  let configSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  if (!configSheet) {
    configSheet = ss.insertSheet(SHEET_NAMES.CONFIG);
    configSheet.appendRow(['參數鍵', '參數名稱', '參數值', '說明']);
    configSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#e8f0fe');
    configSheet.setFrozenRows(1);

    const rows = DEFAULT_CONFIG_ROWS.map(function (row) {
      const copy = row.slice();
      if (copy[0] === 'meetingDate') copy[2] = today;
      return copy;
    });
    configSheet.getRange(2, 1, rows.length, 4).setValues(rows);
    configSheet.autoResizeColumns(1, 4);
  } else if (configSheet.getLastRow() < 2) {
    const rows = DEFAULT_CONFIG_ROWS.map(function (row) {
      const copy = row.slice();
      if (copy[0] === 'meetingDate') copy[2] = today;
      return copy;
    });
    configSheet.getRange(2, 1, rows.length, 4).setValues(rows);
  }

  const globalCfg = readGlobalConfig_(true);

  // 2. Events_活動清單（14 欄：含 活動介紹、附件清單JSON、活動起迄時間、簽到起迄時間）
  let eventsSheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (!eventsSheet) {
    eventsSheet = ss.insertSheet(SHEET_NAMES.EVENTS);
    eventsSheet.appendRow([
      '活動ID', '活動類別', '活動名稱', '活動日期', '簽到模式', '開放狀態', 'Drive資料夾ID', '建立時間',
      '活動介紹', '附件清單JSON', '活動開始時間', '活動結束時間', '簽到開始時間', '簽到結束時間'
    ]);
    eventsSheet.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#dff6ee');
    eventsSheet.setFrozenRows(1);

    const firstRow = [
      DEFAULT_EVENT_ID,
      '會議',
      globalCfg.meetingName || '校務發展會議',
      globalCfg.meetingDate || today,
      globalCfg.checkinMode || 'dual',
      globalCfg.openStatus || 'open',
      globalCfg.driveFolderId || '',
      getNowTaipei_(),
      '',
      '[]',
      '', '', '', ''
    ];
    eventsSheet.getRange(2, 1, 1, 14).setValues([firstRow]);
    eventsSheet.getRange(2, 4).setNumberFormat('@');
    eventsSheet.autoResizeColumns(1, 14);
  } else {
    ensureEventsColumns_(eventsSheet);
  }

  // 3. Fields_欄位設定（8 欄：含 欄位說明 與 活動ID）
  let fieldsSheet = ss.getSheetByName(SHEET_NAMES.FIELDS);
  if (!fieldsSheet) {
    fieldsSheet = ss.insertSheet(SHEET_NAMES.FIELDS);
    fieldsSheet.appendRow(['欄位ID', '顯示名稱', '欄位類型', '是否必填', '選項清單', '排序權重', '欄位說明', '活動ID']);
    fieldsSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#e8f0fe');
    fieldsSheet.setFrozenRows(1);

    const fieldRows = DEFAULT_FIELDS.map(function (f) {
      return [f.id, f.label, f.type, f.required ? 'TRUE' : 'FALSE', f.options, f.order, f.description || '', DEFAULT_EVENT_ID];
    });
    fieldsSheet.getRange(2, 1, fieldRows.length, 8).setValues(fieldRows);
    fieldsSheet.autoResizeColumns(1, 8);
  } else {
    ensureFieldsColumns_(fieldsSheet);
  }

  // 4. Logs_簽到紀錄
  let logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_NAMES.LOGS);
    const firstFields = readFieldsForEvent_(DEFAULT_EVENT_ID, fieldsSheet);
    const headers = buildLogHeadersFromFields_(firstFields);
    logsSheet.appendRow(headers);
    logsSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e6f4ea');
    logsSheet.setFrozenRows(1);
  }

  return { ok: true, message: '試算表初始化／升級完成' };
}

function ensureInitialized_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const c = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const ev = ss.getSheetByName(SHEET_NAMES.EVENTS);
  const f = ss.getSheetByName(SHEET_NAMES.FIELDS);
  const l = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (!c || !ev || !f || !l) {
    setupInitialSheets();
  } else {
    ensureEventsColumns_(ev);
    ensureFieldsColumns_(f);
  }
}

/**
 * 確保 Events_活動清單 具備第 9～14 欄（活動介紹、附件清單JSON、活動與簽到起迄時間）
 */
function ensureEventsColumns_(sheet) {
  if (!sheet) return;
  const cols = [
    [9, '活動介紹'],
    [10, '附件清單JSON'],
    [11, '活動開始時間'],
    [12, '活動結束時間'],
    [13, '簽到開始時間'],
    [14, '簽到結束時間']
  ];
  cols.forEach(function (pair) {
    const val = String(sheet.getRange(1, pair[0]).getValue() || '').trim();
    if (!val) {
      sheet.getRange(1, pair[0]).setValue(pair[1]).setFontWeight('bold').setBackground('#dff6ee');
    }
  });
}

/**
 * 確保 Fields_欄位設定 具備第 7 欄「欄位說明」與第 8 欄「活動ID」
 */
function ensureFieldsColumns_(sheet) {
  if (!sheet) return;
  const col7 = String(sheet.getRange(1, 7).getValue() || '').trim();
  if (!col7) {
    sheet.getRange(1, 7).setValue('欄位說明').setFontWeight('bold').setBackground('#e8f0fe');
  }
  const col8 = String(sheet.getRange(1, 8).getValue() || '').trim();
  if (!col8) {
    sheet.getRange(1, 8).setValue('活動ID').setFontWeight('bold').setBackground('#e8f0fe');
    if (sheet.getLastRow() >= 2) {
      const count = sheet.getLastRow() - 1;
      const vals = sheet.getRange(2, 8, count, 1).getValues();
      let changed = false;
      for (let i = 0; i < vals.length; i++) {
        if (!String(vals[i][0] || '').trim()) {
          vals[i][0] = DEFAULT_EVENT_ID;
          changed = true;
        }
      }
      if (changed) {
        sheet.getRange(2, 8, count, 1).setValues(vals);
      }
    }
  }
}

function buildLogHeadersFromFields_(fields) {
  const headers = ['紀錄ID', '活動ID', '活動名稱', '動作類型', '提交時間'];
  fields.forEach(function (f) {
    if (f.type !== 'signature') {
      headers.push(f.label);
    }
  });
  headers.push('簽名圖', '簽名圖原始連結');
  return headers;
}

function readGlobalConfig_(includeSecret) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const config = {
    meetingName: '校務發展會議',
    meetingDate: getTodayTaipei_(),
    checkinMode: 'dual',
    openStatus: 'open',
    driveFolderId: '',
    parentFolderId: '',
    adminPassword: 'admin1234',
    defaultEventId: DEFAULT_EVENT_ID
  };

  if (sheet && sheet.getLastRow() >= 2) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    data.forEach(function (row) {
      const key = String(row[0] || '').trim();
      if (!key) return;
      let val = row[2];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
      } else {
        val = val == null ? '' : String(val).trim();
      }
      config[key] = val;
    });
  }

  if (!includeSecret) {
    delete config.adminPassword;
  }
  return config;
}

function writeConfigMap_(updates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const lastRow = sheet.getLastRow();
  const keyToRow = {};

  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      const k = String(keys[i][0] || '').trim();
      if (k) keyToRow[k] = i + 2;
    }
  }

  Object.keys(updates).forEach(function (key) {
    const val = updates[key] == null ? '' : String(updates[key]);
    if (keyToRow[key]) {
      const cell = sheet.getRange(keyToRow[key], 3);
      if (key === 'meetingDate' || key === 'adminPassword') {
        cell.setNumberFormat('@');
      }
      cell.setValue(val);
    } else {
      sheet.appendRow([key, key, val, '系統自動新增']);
    }
  });
}

function formatTimeCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'HH:mm');
  }
  const s = String(val == null ? '' : val).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) {
    return m[1].padStart(2, '0') + ':' + m[2];
  }
  return s;
}

function normalizeOpenStatus_(val, defaultVal) {
  const s = String(val == null || val === '' ? (defaultVal || 'open') : val).trim();
  if (s === 'closed') return 'closed';
  if (s === 'auto') return 'auto';
  return 'open';
}

function computeEffectiveStatus_(ev) {
  if (ev.openStatus === 'open') {
    return { isOpen: true, effectiveStatus: 'open', statusReason: '開放簽到中（手動開啟）' };
  }
  if (ev.openStatus === 'closed') {
    return { isOpen: false, effectiveStatus: 'closed', statusReason: '已截止（手動關閉）' };
  }

  const d = ev.meetingDate || getTodayTaipei_();
  const startT = ev.checkinStartTime || '';
  const endT = ev.checkinEndTime || '';
  if (!startT && !endT) {
    return { isOpen: true, effectiveStatus: 'open', statusReason: '開放簽到中（未設起迄時間）' };
  }

  const now = new Date();
  if (startT && /^\d{2}:\d{2}$/.test(startT)) {
    const startDt = new Date(d + 'T' + startT + ':00+08:00');
    if (!isNaN(startDt.getTime()) && now < startDt) {
      return {
        isOpen: false,
        effectiveStatus: 'not_started',
        statusReason: '尚未開放（開放時間：' + d + ' ' + startT + (endT ? ' ~ ' + endT : '') + '）'
      };
    }
  }
  if (endT && /^\d{2}:\d{2}$/.test(endT)) {
    const endDt = new Date(d + 'T' + endT + ':00+08:00');
    if (!isNaN(endDt.getTime()) && now > endDt) {
      return {
        isOpen: false,
        effectiveStatus: 'closed',
        statusReason: '已超過簽到時間（截止：' + d + ' ' + endT + '）'
      };
    }
  }
  return {
    isOpen: true,
    effectiveStatus: 'open',
    statusReason: '開放簽到中（依時間 ' + (startT || '00:00') + ' ~ ' + (endT || '23:59') + '）'
  };
}

/**
 * 讀取所有活動清單
 */
function readAllEvents_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }
  const numCols = Math.max(sheet.getLastColumn(), 14);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  const events = [];
  values.forEach(function (row) {
    const eventId = String(row[0] || '').trim();
    const meetingName = String(row[2] || '').trim();
    if (!eventId || !meetingName) return;

    let meetingDate = row[3];
    if (meetingDate instanceof Date) {
      meetingDate = Utilities.formatDate(meetingDate, 'Asia/Taipei', 'yyyy-MM-dd');
    } else {
      meetingDate = String(meetingDate || getTodayTaipei_()).trim();
    }

    const checkinMode = String(row[4] || 'dual').trim() === 'single' ? 'single' : 'dual';
    const openStatus = normalizeOpenStatus_(row[5]);
    const driveFolderId = String(row[6] || '').trim();
    let createdAt = row[7];
    if (createdAt instanceof Date) {
      createdAt = Utilities.formatDate(createdAt, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    } else {
      createdAt = String(createdAt || '').trim();
    }
    const description = String(row[8] || '').trim();
    let attachments = [];
    try {
      const rawAtt = String(row[9] || '').trim();
      if (rawAtt) {
        const parsed = JSON.parse(rawAtt);
        if (Array.isArray(parsed)) attachments = parsed;
      }
    } catch (err) {
      attachments = [];
    }

    const evObj = {
      eventId: eventId,
      eventType: String(row[1] || '會議').trim() || '會議',
      meetingName: meetingName,
      meetingDate: meetingDate,
      checkinMode: checkinMode,
      openStatus: openStatus,
      driveFolderId: driveFolderId,
      createdAt: createdAt,
      description: description,
      attachments: attachments,
      eventStartTime: formatTimeCell_(row[10]),
      eventEndTime: formatTimeCell_(row[11]),
      checkinStartTime: formatTimeCell_(row[12]),
      checkinEndTime: formatTimeCell_(row[13])
    };
    const eff = computeEffectiveStatus_(evObj);
    evObj.isOpen = eff.isOpen;
    evObj.effectiveStatus = eff.effectiveStatus;
    evObj.statusReason = eff.statusReason;

    events.push(evObj);
  });
  return events;
}

function getEventById_(eventId) {
  const events = readAllEvents_();
  if (events.length === 0) return null;
  if (eventId) {
    for (let i = 0; i < events.length; i++) {
      if (events[i].eventId === eventId) return events[i];
    }
  }
  return events[0];
}

function updateEventRow_(eventId, updates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  ensureEventsColumns_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const rows = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === eventId) {
      const r = i + 2;
      if (updates.eventType != null) sheet.getRange(r, 2).setValue(updates.eventType);
      if (updates.meetingName != null) sheet.getRange(r, 3).setValue(updates.meetingName);
      if (updates.meetingDate != null) sheet.getRange(r, 4).setNumberFormat('@').setValue(updates.meetingDate);
      if (updates.checkinMode != null) sheet.getRange(r, 5).setValue(updates.checkinMode);
      if (updates.openStatus != null) sheet.getRange(r, 6).setValue(updates.openStatus);
      if (updates.driveFolderId != null) sheet.getRange(r, 7).setValue(updates.driveFolderId);
      if (updates.description != null) sheet.getRange(r, 9).setValue(updates.description);
      if (updates.attachments != null) {
        sheet.getRange(r, 10).setNumberFormat('@').setValue(JSON.stringify(updates.attachments));
      }
      if (updates.eventStartTime != null) sheet.getRange(r, 11).setNumberFormat('@').setValue(updates.eventStartTime);
      if (updates.eventEndTime != null) sheet.getRange(r, 12).setNumberFormat('@').setValue(updates.eventEndTime);
      if (updates.checkinStartTime != null) sheet.getRange(r, 13).setNumberFormat('@').setValue(updates.checkinStartTime);
      if (updates.checkinEndTime != null) sheet.getRange(r, 14).setNumberFormat('@').setValue(updates.checkinEndTime);
      break;
    }
  }
}

/**
 * 讀取指定活動的欄位設定
 */
function readFieldsForEvent_(eventId, optionalSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = optionalSheet || ss.getSheetByName(SHEET_NAMES.FIELDS);
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }
  const targetEventId = String(eventId || DEFAULT_EVENT_ID).trim();
  const numCols = Math.max(sheet.getLastColumn(), 8);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  const fields = [];

  values.forEach(function (row, idx) {
    const id = String(row[0] || '').trim();
    const label = String(row[1] || '').trim();
    if (!id || !label) return;
    const rowEventId = String(row[7] || DEFAULT_EVENT_ID).trim() || DEFAULT_EVENT_ID;
    if (rowEventId !== targetEventId) return;

    const type = String(row[2] || 'text').trim();
    const reqRaw = String(row[3] || '').trim().toUpperCase();
    const required = reqRaw === 'TRUE' || reqRaw === '是' || reqRaw === '1' || row[3] === true;
    const options = String(row[4] || '').trim();
    const order = Number(row[5]) || (idx + 1);
    const description = String(row[6] || '').trim();

    fields.push({
      id: id,
      label: label,
      type: type,
      required: required,
      options: options,
      order: order,
      description: description,
      eventId: rowEventId
    });
  });

  fields.sort(function (a, b) {
    return a.order - b.order;
  });
  return fields;
}

/**
 * 網頁進入點：預設前台 Index.html，?page=admin 進入後台，?page=portal 進入一頁式介紹與 QR Code 頁
 */
function doGet(e) {
  ensureInitialized_();
  const page = e && e.parameter && e.parameter.page ? String(e.parameter.page).trim() : '';
  let templateName = 'Index';
  let title = '線上會議／研習簽到系統';
  if (page === 'admin') {
    templateName = 'Admin';
    title = '後台管理｜線上會議／研習簽到系統';
  } else if (page === 'portal') {
    templateName = 'Portal';
    title = '活動介紹、附件與 QR Code｜線上會議／研習簽到系統';
  }

  return HtmlService.createHtmlOutputFromFile(templateName)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 外部網頁（如 GitHub Pages）免 CORS 預檢之 JSON API 入口
 */
function doPost(e) {
  try {
    ensureInitialized_();
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '').trim();
    const payload = req.payload || {};
    let result = null;

    switch (action) {
      case 'getPublicInitData':
        result = getPublicInitData(payload);
        break;
      case 'submitCheckin':
        result = submitCheckin(payload);
        break;
      case 'verifyAdminPassword':
        result = verifyAdminPassword(payload);
        break;
      case 'getAdminDashboardData':
        result = getAdminDashboardData(payload);
        break;
      case 'createEvent':
        result = createEvent(payload);
        break;
      case 'saveConfig':
        result = saveConfig(payload);
        break;
      case 'saveFields':
        result = saveFields(payload);
        break;
      case 'exportEventPdf':
        result = exportEventPdf(payload);
        break;
      case 'uploadEventAttachment':
        result = uploadEventAttachment(payload);
        break;
      case 'saveAttachments':
        result = saveAttachments(payload);
        break;
      case 'deleteLogRecord':
        result = deleteLogRecord(payload);
        break;
      case 'deleteEvent':
        result = deleteEvent(payload);
        break;
      case 'updateAdminPassword':
        result = updateAdminPassword(payload);
        break;
      default:
        throw new Error('未知的 API 動作：' + action);
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, apiError: err && err.message ? err.message : String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 取得目前綁定試算表所在的 Google Drive 資料夾（若無則回傳 null）
 */
function getSpreadsheetParentFolder_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return null;
    const file = DriveApp.getFileById(ss.getId());
    const parents = file.getParents();
    if (parents.hasNext()) {
      const folder = parents.next();
      if (folder && !folder.isTrashed()) {
        return folder;
      }
    }
  } catch (err) {
    // 無法讀取父資料夾時安全略過
  }
  return null;
}

/**
 * 取得或建立指定活動的 Drive 資料夾：YYYY-MM-DD_活動名稱
 * 優先順序：Config_會議設定 的 parentFolderId → 此試算表所在的資料夾 → 雲端硬碟根目錄
 */
function getOrCreateMeetingFolder_(eventObj) {
  const globalCfg = readGlobalConfig_(false);
  const folderName =
    sanitizeName_(eventObj.meetingDate || getTodayTaipei_(), getTodayTaipei_()) +
    '_' +
    sanitizeName_(eventObj.meetingName || '未命名活動', '未命名活動');

  let parentFolder = null;
  if (globalCfg.parentFolderId) {
    try {
      const candidate = DriveApp.getFolderById(globalCfg.parentFolderId);
      if (candidate && !candidate.isTrashed()) {
        parentFolder = candidate;
      }
    } catch (err) {
      parentFolder = null;
    }
  }
  if (!parentFolder) {
    parentFolder = getSpreadsheetParentFolder_();
  }
  if (!parentFolder) {
    parentFolder = DriveApp.getRootFolder();
  }

  if (eventObj.driveFolderId) {
    try {
      const existing = DriveApp.getFolderById(eventObj.driveFolderId);
      if (existing && !existing.isTrashed() && existing.getName() === folderName) {
        return existing;
      }
    } catch (err) {
      // ignore
    }
  }

  const iter = parentFolder.getFoldersByName(folderName);
  let targetFolder = null;
  while (iter.hasNext()) {
    const f = iter.next();
    if (!f.isTrashed()) {
      targetFolder = f;
      break;
    }
  }

  if (!targetFolder) {
    targetFolder = parentFolder.createFolder(folderName);
  }

  const folderId = targetFolder.getId();
  if (folderId !== eventObj.driveFolderId) {
    updateEventRow_(eventObj.eventId, { driveFolderId: folderId });
    eventObj.driveFolderId = folderId;
  }

  return targetFolder;
}

function saveSignatureToDrive_(folder, dataUrl, actionType, fillerName) {
  const match = String(dataUrl || '').match(/^data:image\/png;base64,(.+)$/);
  if (!match) {
    throw new Error('簽名圖片格式無效，請重新簽名後送出。');
  }

  const bytes = Utilities.base64Decode(match[1]);
  const timeStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'HHmmss');
  const safeAction = sanitizeName_(actionType, '簽到');
  const safeName = sanitizeName_(fillerName, '與會者');
  const fileName = timeStr + '_' + safeAction + '_' + safeName + '.png';

  const blob = Utilities.newBlob(bytes, 'image/png', fileName);
  const file = folder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // 網域政策限制時略過
  }

  const fileId = file.getId();
  const fileUrl = file.getUrl();
  const directImgUrl = 'https://lh3.googleusercontent.com/d/' + fileId;

  return {
    fileId: fileId,
    fileUrl: fileUrl,
    imageUrl: directImgUrl,
    imageFormula: '=IMAGE("' + directImgUrl + '")'
  };
}

function extractDriveFileId_(url) {
  const s = String(url || '').trim();
  if (!s) return '';
  const m1 = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (m1) return m1[1];
  const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2) return m2[1];
  return '';
}

/**
 * 取得前台初始資料（支援單活動與多活動清單）
 */
function getPublicInitData(req) {
  ensureInitialized_();
  let requestedId = '';
  if (typeof req === 'string') {
    requestedId = req.trim();
  } else if (req && typeof req === 'object' && req.eventId) {
    requestedId = String(req.eventId).trim();
  }

  const allEvents = readAllEvents_();
  const openEvents = allEvents.filter(function (ev) {
    return ev.isOpen === true;
  });

  let activeEvent = null;
  if (requestedId) {
    activeEvent = allEvents.filter(function (ev) { return ev.eventId === requestedId; })[0] || null;
  } else if (openEvents.length === 1) {
    activeEvent = openEvents[0];
  } else if (allEvents.length === 1) {
    activeEvent = allEvents[0];
  }

  const fields = activeEvent ? readFieldsForEvent_(activeEvent.eventId) : [];

  let webAppUrl = '';
  try {
    webAppUrl = ScriptApp.getService().getUrl() || '';
  } catch (err) {
    webAppUrl = '';
  }

  return {
    ok: true,
    requestedEventId: requestedId,
    config: activeEvent,
    event: activeEvent,
    fields: fields,
    openEvents: openEvents.map(function (ev) {
      return {
        eventId: ev.eventId,
        eventType: ev.eventType,
        meetingName: ev.meetingName,
        meetingDate: ev.meetingDate,
        checkinMode: ev.checkinMode,
        openStatus: ev.openStatus,
        isOpen: ev.isOpen,
        effectiveStatus: ev.effectiveStatus,
        statusReason: ev.statusReason,
        eventStartTime: ev.eventStartTime,
        eventEndTime: ev.eventEndTime,
        checkinStartTime: ev.checkinStartTime,
        checkinEndTime: ev.checkinEndTime
      };
    }),
    webAppUrl: webAppUrl
  };
}

/**
 * 提交簽到／簽退資料
 */
function submitCheckin(payload) {
  ensureInitialized_();
  if (!payload || typeof payload !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('目前提交人數較多，系統忙碌中，請稍候再試。');
  }

  try {
    const eventObj = getEventById_(payload.eventId);
    if (!eventObj) {
      throw new Error('找不到指定的活動，請重新整理頁面。');
    }
    if (!eventObj.isOpen) {
      throw new Error('「' + eventObj.meetingName + '」' + (eventObj.statusReason || '目前未開放簽到。'));
    }

    const fields = readFieldsForEvent_(eventObj.eventId);
    let actionType = String(payload.actionType || '簽到').trim();
    if (eventObj.checkinMode === 'single') {
      actionType = '簽到';
    } else if (actionType !== '簽到' && actionType !== '簽退') {
      actionType = '簽到';
    }

    const values = payload.values && typeof payload.values === 'object' ? payload.values : {};
    const signatures = payload.signatures && typeof payload.signatures === 'object' ? payload.signatures : {};

    let fillerName = '';
    let firstSignatureDataUrl = '';

    for (let i = 0; i < fields.length; i++) {
      const f = fields[i];
      if (f.type === 'signature') {
        const sigData = String(signatures[f.id] || '').trim();
        if (f.required && !sigData) {
          throw new Error('請完成「' + f.label + '」手寫簽名後再送出。');
        }
        if (sigData && !firstSignatureDataUrl) {
          firstSignatureDataUrl = sigData;
        }
      } else {
        const val = values[f.id] == null ? '' : String(values[f.id]).trim();
        if (f.required && !val) {
          throw new Error('請填寫必填欄位：「' + f.label + '」。');
        }
        if (f.type === 'birthday' && val && !/^\d{4}-\d{2}-\d{2}$/.test(val)) {
          throw new Error('「' + f.label + '」日期格式須為西元年 YYYY-MM-DD。');
        }
        if (!fillerName && (f.id === 'name' || f.label.indexOf('姓名') !== -1) && val) {
          fillerName = val;
        }
      }
    }

    if (!fillerName) {
      for (let i = 0; i < fields.length; i++) {
        const f = fields[i];
        if (f.type !== 'signature' && values[f.id]) {
          fillerName = String(values[f.id]).trim();
          break;
        }
      }
    }
    if (!fillerName) fillerName = '與會者';

    let sigResult = { fileUrl: '', imageFormula: '', imageUrl: '' };
    if (firstSignatureDataUrl) {
      const folder = getOrCreateMeetingFolder_(eventObj);
      sigResult = saveSignatureToDrive_(folder, firstSignatureDataUrl, actionType, fillerName);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
    const lastCol = Math.max(logsSheet.getLastColumn(), 1);
    let headers = logsSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h || '').trim();
    });

    const requiredHeaders = ['紀錄ID', '活動ID', '活動名稱', '動作類型', '提交時間'];
    fields.forEach(function (f) {
      if (f.type !== 'signature') {
        requiredHeaders.push(f.label);
      }
    });
    requiredHeaders.push('簽名圖', '簽名圖原始連結');

    requiredHeaders.forEach(function (h) {
      if (headers.indexOf(h) === -1) {
        headers.push(h);
        logsSheet.getRange(1, headers.length).setValue(h).setFontWeight('bold').setBackground('#e6f4ea');
      }
    });

    const now = new Date();
    const recordId = 'REC-' + Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    const timestampStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

    const rowMap = {
      '紀錄ID': recordId,
      '活動ID': eventObj.eventId,
      '活動名稱': eventObj.meetingName,
      '動作類型': actionType,
      '提交時間': timestampStr,
      '簽名圖': sigResult.imageFormula,
      '簽名圖原始連結': sigResult.fileUrl
    };

    fields.forEach(function (f) {
      if (f.type !== 'signature') {
        rowMap[f.label] = values[f.id] == null ? '' : String(values[f.id]).trim();
      }
    });

    const rowValues = headers.map(function (h) {
      return rowMap[h] != null ? rowMap[h] : '';
    });

    const newRowIndex = logsSheet.getLastRow() + 1;
    for (let c = 0; c < headers.length; c++) {
      const h = headers[c];
      const cell = logsSheet.getRange(newRowIndex, c + 1);
      if (h === '簽名圖') {
        if (rowValues[c]) {
          cell.setFormula(rowValues[c]);
        } else {
          cell.setValue('');
        }
      } else {
        cell.setNumberFormat('@');
        cell.setValue(rowValues[c]);
      }
    }

    if (sigResult.imageFormula) {
      logsSheet.setRowHeight(newRowIndex, 64);
    }

    return {
      ok: true,
      eventId: eventObj.eventId,
      recordId: recordId,
      timestamp: timestampStr,
      actionType: actionType,
      fillerName: fillerName,
      meetingName: eventObj.meetingName
    };
  } finally {
    lock.releaseLock();
  }
}

function verifyAdminPassword(passwordOrObj) {
  ensureInitialized_();
  const config = readGlobalConfig_(true);
  const raw = (passwordOrObj && typeof passwordOrObj === 'object') ? passwordOrObj.password : passwordOrObj;
  const input = String(raw == null ? '' : raw);
  if (!input || input !== config.adminPassword) {
    return { ok: false, message: '管理員密碼錯誤，請重新輸入。' };
  }
  return { ok: true };
}

function assertAdmin_(password) {
  const res = verifyAdminPassword(password);
  if (!res.ok) {
    throw new Error(res.message || '管理員驗證失敗');
  }
}

/**
 * 讀取指定活動的簽到紀錄與統計
 */
function readLogsForEvent_(eventObj, fields) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);

  let headers = [];
  const logs = [];
  let totalCheckin = 0;
  let totalCheckout = 0;

  if (logsSheet && logsSheet.getLastRow() >= 1 && logsSheet.getLastColumn() >= 1) {
    const allValues = logsSheet.getDataRange().getValues();
    const sheetHeaders = allValues[0].map(function (h) {
      return String(h || '').trim();
    });

    const idxEventId = sheetHeaders.indexOf('活動ID');
    const idxAction = sheetHeaders.indexOf('動作類型');
    const idxLink = sheetHeaders.indexOf('簽名圖原始連結');

    // 組裝適合該活動檢視的欄位順序
    headers = ['紀錄ID', '動作類型', '提交時間'];
    fields.forEach(function (f) {
      if (f.type !== 'signature' && headers.indexOf(f.label) === -1) {
        headers.push(f.label);
      }
    });
    headers.push('簽名圖');

    for (let r = allValues.length - 1; r >= 1; r--) {
      const row = allValues[r];
      const rowEventId = idxEventId >= 0 ? (String(row[idxEventId] || '').trim() || DEFAULT_EVENT_ID) : DEFAULT_EVENT_ID;
      if (rowEventId !== eventObj.eventId) continue;

      const record = {};
      let hasAny = false;
      for (let c = 0; c < sheetHeaders.length; c++) {
        const h = sheetHeaders[c];
        if (!h) continue;
        let v = row[c];
        if (v instanceof Date) {
          v = Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
        } else {
          v = v == null ? '' : String(v);
        }
        if (v) hasAny = true;
        record[h] = v;
      }
      if (!hasAny) continue;

      const act = idxAction >= 0 ? String(row[idxAction] || '').trim() : '';
      if (act === '簽退') {
        totalCheckout++;
      } else if (act === '簽到') {
        totalCheckin++;
      }

      const rawLink = idxLink >= 0 ? String(row[idxLink] || '').trim() : '';
      const fileId = extractDriveFileId_(rawLink);
      record._signatureFileId = fileId;
      record._signatureImageUrl = fileId ? 'https://lh3.googleusercontent.com/d/' + fileId : '';
      logs.push(record);
    }
  }

  return {
    headers: headers,
    logs: logs,
    stats: {
      totalCheckin: totalCheckin,
      totalCheckout: totalCheckout,
      total: logs.length
    }
  };
}

/**
 * 取得後台儀表板完整資料
 */
function getAdminDashboardData(passwordOrObj, optEventId) {
  ensureInitialized_();
  let password = passwordOrObj;
  let eventId = optEventId;
  if (passwordOrObj && typeof passwordOrObj === 'object') {
    password = passwordOrObj.password;
    eventId = passwordOrObj.eventId;
  }
  assertAdmin_(password);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const events = readAllEvents_();
  const activeEvent = getEventById_(eventId);
  const fields = activeEvent ? readFieldsForEvent_(activeEvent.eventId) : [];
  const logData = activeEvent ? readLogsForEvent_(activeEvent, fields) : { headers: [], logs: [], stats: { totalCheckin: 0, totalCheckout: 0, total: 0 } };

  // 計算每個活動的人次摘要
  const countsMap = {};
  const logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (logsSheet && logsSheet.getLastRow() >= 2) {
    const allValues = logsSheet.getDataRange().getValues();
    const sh = allValues[0].map(function (h) { return String(h || '').trim(); });
    const idxEv = sh.indexOf('活動ID');
    for (let r = 1; r < allValues.length; r++) {
      const evId = idxEv >= 0 ? (String(allValues[r][idxEv] || '').trim() || DEFAULT_EVENT_ID) : DEFAULT_EVENT_ID;
      countsMap[evId] = (countsMap[evId] || 0) + 1;
    }
  }

  const enrichedEvents = events.map(function (ev) {
    return Object.assign({}, ev, { recordCount: countsMap[ev.eventId] || 0 });
  });

  let webAppUrl = '';
  try {
    webAppUrl = ScriptApp.getService().getUrl() || '';
  } catch (err) {
    webAppUrl = '';
  }

  let driveFolderUrl = '';
  if (activeEvent) {
    if (activeEvent.driveFolderId) {
      driveFolderUrl = 'https://drive.google.com/drive/folders/' + activeEvent.driveFolderId;
    } else {
      try {
        const folder = getOrCreateMeetingFolder_(activeEvent);
        driveFolderUrl = folder.getUrl();
      } catch (err) {
        driveFolderUrl = '';
      }
    }
  }

  const isDefaultPassword = readGlobalConfig_(true).adminPassword === 'admin1234';

  return {
    ok: true,
    isDefaultPassword: isDefaultPassword,
    events: enrichedEvents,
    config: activeEvent,
    activeEvent: activeEvent,
    fields: fields,
    headers: logData.headers,
    logs: logData.logs,
    stats: logData.stats,
    sheetUrl: ss.getUrl(),
    driveFolderUrl: driveFolderUrl,
    webAppUrl: webAppUrl
  };
}

/**
 * 開闢新的研習／會議活動
 */
function createEvent(passwordOrObj, optEventObj) {
  ensureInitialized_();
  let password = passwordOrObj;
  let evObj = optEventObj;
  if (passwordOrObj && typeof passwordOrObj === 'object' && !optEventObj) {
    password = passwordOrObj.password;
    evObj = passwordOrObj.event || passwordOrObj;
  }
  assertAdmin_(password);

  if (!evObj || typeof evObj !== 'object') {
    throw new Error('新活動資料格式錯誤。');
  }

  const eventType = String(evObj.eventType || '研習').trim() || '研習';
  const meetingName = String(evObj.meetingName || '').trim();
  if (!meetingName) {
    throw new Error('請輸入活動／會議名稱。');
  }
  const meetingDate = String(evObj.meetingDate || getTodayTaipei_()).trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(meetingDate)) {
    throw new Error('活動日期格式須為西元年 YYYY-MM-DD。');
  }
  const checkinMode = evObj.checkinMode === 'single' ? 'single' : 'dual';
  const openStatus = normalizeOpenStatus_(evObj.openStatus, 'auto');
  const copyFromEventId = String(evObj.copyFromEventId || '').trim();
  const eventStartTime = formatTimeCell_(evObj.eventStartTime);
  const eventEndTime = formatTimeCell_(evObj.eventEndTime);
  const checkinStartTime = formatTimeCell_(evObj.checkinStartTime);
  const checkinEndTime = formatTimeCell_(evObj.checkinEndTime);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const eventsSheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  ensureEventsColumns_(eventsSheet);
  const existingEvents = readAllEvents_();

  const dateTag = meetingDate.replace(/-/g, '');
  let seq = existingEvents.length + 1;
  let newEventId = 'EVT-' + dateTag + '-' + String(seq).padStart(2, '0');
  const existingIds = existingEvents.map(function (e) { return e.eventId; });
  while (existingIds.indexOf(newEventId) !== -1) {
    seq++;
    newEventId = 'EVT-' + dateTag + '-' + String(seq).padStart(2, '0');
  }

  const newEvent = {
    eventId: newEventId,
    eventType: eventType,
    meetingName: meetingName,
    meetingDate: meetingDate,
    checkinMode: checkinMode,
    openStatus: openStatus,
    driveFolderId: '',
    createdAt: getNowTaipei_(),
    description: String(evObj.description || '').trim(),
    attachments: [],
    eventStartTime: eventStartTime,
    eventEndTime: eventEndTime,
    checkinStartTime: checkinStartTime,
    checkinEndTime: checkinEndTime
  };

  eventsSheet.appendRow([
    newEvent.eventId,
    newEvent.eventType,
    newEvent.meetingName,
    newEvent.meetingDate,
    newEvent.checkinMode,
    newEvent.openStatus,
    '',
    newEvent.createdAt,
    newEvent.description,
    '[]',
    newEvent.eventStartTime,
    newEvent.eventEndTime,
    newEvent.checkinStartTime,
    newEvent.checkinEndTime
  ]);
  const newRowIdx = eventsSheet.getLastRow();
  eventsSheet.getRange(newRowIdx, 4).setNumberFormat('@');
  eventsSheet.getRange(newRowIdx, 10).setNumberFormat('@');
  eventsSheet.getRange(newRowIdx, 11, 1, 4).setNumberFormat('@');

  // 建立 Drive 資料夾
  getOrCreateMeetingFolder_(newEvent);

  // 初始化欄位（複製指定活動或使用預設）
  const sourceFields = copyFromEventId ? readFieldsForEvent_(copyFromEventId) : DEFAULT_FIELDS;
  const fieldsToSave = (sourceFields && sourceFields.length > 0 ? sourceFields : DEFAULT_FIELDS).map(function (f, i) {
    return {
      id: f.id,
      label: f.label,
      type: f.type,
      required: f.required,
      options: f.options || '',
      order: i + 1,
      description: f.description || ''
    };
  });
  saveFields(password, newEventId, fieldsToSave);

  return {
    ok: true,
    event: newEvent,
    message: '已成功開闢「' + eventType + '｜' + meetingName + '」（' + newEventId + '）。'
  };
}

/**
 * 儲存活動設定（並可選更新全域管理員密碼）
 */
function saveConfig(passwordOrObj, optConfig) {
  ensureInitialized_();
  let password = passwordOrObj;
  let newConfig = optConfig;
  if (passwordOrObj && typeof passwordOrObj === 'object' && !optConfig) {
    password = passwordOrObj.password;
    newConfig = passwordOrObj.config || passwordOrObj;
  }
  assertAdmin_(password);

  if (!newConfig || typeof newConfig !== 'object') {
    throw new Error('設定資料格式錯誤。');
  }

  const eventId = String(newConfig.eventId || DEFAULT_EVENT_ID).trim();
  const eventType = String(newConfig.eventType || '會議').trim() || '會議';
  const meetingName = String(newConfig.meetingName || '').trim() || '未命名活動';
  const meetingDate = String(newConfig.meetingDate || '').trim() || getTodayTaipei_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(meetingDate)) {
    throw new Error('活動日期格式必須為西元年 YYYY-MM-DD。');
  }

  const checkinMode = newConfig.checkinMode === 'single' ? 'single' : 'dual';
  const openStatus = normalizeOpenStatus_(newConfig.openStatus);

  const updatePayload = {
    eventType: eventType,
    meetingName: meetingName,
    meetingDate: meetingDate,
    checkinMode: checkinMode,
    openStatus: openStatus
  };
  if (newConfig.description !== undefined) {
    updatePayload.description = String(newConfig.description || '').trim();
  }
  if (newConfig.eventStartTime !== undefined) updatePayload.eventStartTime = formatTimeCell_(newConfig.eventStartTime);
  if (newConfig.eventEndTime !== undefined) updatePayload.eventEndTime = formatTimeCell_(newConfig.eventEndTime);
  if (newConfig.checkinStartTime !== undefined) updatePayload.checkinStartTime = formatTimeCell_(newConfig.checkinStartTime);
  if (newConfig.checkinEndTime !== undefined) updatePayload.checkinEndTime = formatTimeCell_(newConfig.checkinEndTime);
  updateEventRow_(eventId, updatePayload);

  if (newConfig.newPassword && String(newConfig.newPassword).trim()) {
    writeConfigMap_({ adminPassword: String(newConfig.newPassword).trim() });
  }

  const refreshed = getEventById_(eventId);
  const folder = getOrCreateMeetingFolder_(refreshed);

  return {
    ok: true,
    config: refreshed,
    driveFolderUrl: folder.getUrl(),
    message: '活動設定已儲存，Drive 資料夾已同步。'
  };
}

/**
 * 儲存指定活動的欄位設定（不影響其他活動）
 */
function saveFields(passwordOrObj, optEventId, optFields) {
  ensureInitialized_();
  let password = passwordOrObj;
  let eventId = optEventId;
  let fieldsArray = optFields;
  if (passwordOrObj && typeof passwordOrObj === 'object' && optEventId === undefined) {
    password = passwordOrObj.password;
    eventId = passwordOrObj.eventId;
    fieldsArray = passwordOrObj.fields;
  } else if (Array.isArray(optEventId) && optFields === undefined) {
    // 向下相容舊呼叫 saveFields(password, fieldsArray)
    fieldsArray = optEventId;
    eventId = DEFAULT_EVENT_ID;
  }
  assertAdmin_(password);

  const targetEventId = String(eventId || DEFAULT_EVENT_ID).trim();
  if (!Array.isArray(fieldsArray) || fieldsArray.length === 0) {
    throw new Error('至少須保留一個表單欄位。');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.FIELDS);
  ensureFieldsColumns_(sheet);

  // 保留其他活動的欄位列
  const keptRows = [];
  if (sheet.getLastRow() >= 2) {
    const numCols = Math.max(sheet.getLastColumn(), 8);
    const existing = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
    existing.forEach(function (row) {
      const rowEv = String(row[7] || DEFAULT_EVENT_ID).trim() || DEFAULT_EVENT_ID;
      if (rowEv !== targetEventId && String(row[0] || '').trim()) {
        keptRows.push([
          row[0], row[1], row[2], row[3], row[4], row[5], row[6] || '', rowEv
        ]);
      }
    });
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).clearContent();
  }

  const newRows = [];
  fieldsArray.forEach(function (f, idx) {
    const id = String(f.id || ('field_' + (idx + 1))).trim();
    const label = String(f.label || '').trim();
    if (!label) return;
    const type = String(f.type || 'text').trim();
    const required = f.required ? 'TRUE' : 'FALSE';
    const options = String(f.options || '').trim();
    const order = idx + 1;
    const description = String(f.description || '').trim();
    newRows.push([id, label, type, required, options, order, description, targetEventId]);
  });

  if (newRows.length === 0) {
    throw new Error('沒有有效的欄位可儲存。');
  }

  const finalRows = keptRows.concat(newRows);
  sheet.getRange(2, 1, finalRows.length, 8).setValues(finalRows);

  return {
    ok: true,
    fields: readFieldsForEvent_(targetEventId, sheet),
    message: '欄位設定已更新。'
  };
}

function buildSigCellHtml_(rec, imgStyle) {
  if (!rec) return '—';
  let imgHtml = '';
  const styleAttr = imgStyle || 'max-width:150px;max-height:55px;object-fit:contain;display:block;margin:0 auto;';
  if (rec._signatureFileId) {
    try {
      const bytes = DriveApp.getFileById(rec._signatureFileId).getBlob().getBytes();
      const b64 = Utilities.base64Encode(bytes);
      imgHtml = '<img src="data:image/png;base64,' + b64 + '" style="' + styleAttr + '" />';
    } catch (err) {
      imgHtml = '<span style="font-size:10pt;">圖檔失效</span>';
    }
  } else {
    imgHtml = '<span style="font-size:10pt;">（已簽）</span>';
  }
  return imgHtml;
}

/**
 * 產生指定活動的 A4 直式簽名手冊 PDF（支援 1 / 2 / 3 欄排版，並於標頭顯示日期與上課／活動時間），存入 Drive 並回傳 Base64 與下載連結
 */
function exportEventPdf(passwordOrObj, optEventId, optFilter) {
  ensureInitialized_();
  let password = passwordOrObj;
  let eventId = optEventId;
  let actionFilter = optFilter || 'ALL';
  let includeNationalId = false;
  let pdfColumns = 1;
  if (passwordOrObj && typeof passwordOrObj === 'object' && optEventId === undefined) {
    password = passwordOrObj.password;
    eventId = passwordOrObj.eventId;
    actionFilter = passwordOrObj.actionFilter || 'ALL';
    includeNationalId = Boolean(passwordOrObj.includeNationalId);
    const parsedCols = parseInt(passwordOrObj.pdfColumns, 10);
    if (parsedCols === 2 || parsedCols === 3) {
      pdfColumns = parsedCols;
    }
  }
  assertAdmin_(password);

  const eventObj = getEventById_(eventId);
  if (!eventObj) {
    throw new Error('找不到指定的活動。');
  }

  const fields = readFieldsForEvent_(eventObj.eventId);
  const logData = readLogsForEvent_(eventObj, fields);

  // 依提交時間正序排列，符合紙本簽到冊順序
  let rawRows = logData.logs.slice().reverse();
  if (actionFilter === '簽到' || actionFilter === '簽退') {
    rawRows = rawRows.filter(function (rec) { return rec['動作類型'] === actionFilter; });
  }

  const dynamicCols = [];
  const allNonSigCols = [];
  fields.forEach(function (f) {
    if (f.type === 'signature') return;
    if (allNonSigCols.indexOf(f.label) === -1) allNonSigCols.push(f.label);
    const isNationalId = f.id === 'nationalId' || f.label.indexOf('身分證') !== -1;
    if (!includeNationalId && isNationalId) return;
    if (dynamicCols.indexOf(f.label) === -1) {
      dynamicCols.push(f.label);
    }
  });

  const isDual = eventObj.checkinMode === 'dual';

  // 組合簽名手冊列：dual 模式下依與會者配對合併「簽到」與「簽退」於同一列
  const mergedRows = [];
  if (!isDual) {
    rawRows.forEach(function (rec) {
      mergedRows.push({ base: rec, checkinRec: rec, checkoutRec: null });
    });
  } else {
    const keyCols = [];
    ['身分證字號', '姓名', '學校', '單位／科別', '職稱'].forEach(function (k) {
      if (allNonSigCols.indexOf(k) !== -1) keyCols.push(k);
    });
    if (keyCols.length === 0 && allNonSigCols.length > 0) {
      keyCols.push(allNonSigCols[0]);
      if (allNonSigCols[1]) keyCols.push(allNonSigCols[1]);
    }

    function getAttendeeKey(rec) {
      return keyCols.map(function (c) { return String(rec[c] || '').trim(); }).join('||');
    }

    rawRows.forEach(function (rec) {
      const act = String(rec['動作類型'] || '簽到').trim();
      const key = getAttendeeKey(rec);
      if (act === '簽退') {
        let matched = null;
        if (key.replace(/\|/g, '')) {
          for (let i = mergedRows.length - 1; i >= 0; i--) {
            if (getAttendeeKey(mergedRows[i].base) === key && !mergedRows[i].checkoutRec) {
              matched = mergedRows[i];
              break;
            }
          }
        }
        if (matched) {
          matched.checkoutRec = rec;
        } else {
          mergedRows.push({ base: rec, checkinRec: null, checkoutRec: rec });
        }
      } else {
        mergedRows.push({ base: rec, checkinRec: rec, checkoutRec: null });
      }
    });
  }

  // 依欄數決定表格留白、欄寬與簽名圖尺寸（表格內文字統一 14pt，簽名圖放大顯示）
  const layoutCfg = {
    1: {
      pad: '6px 6px',
      idxW: '54px',
      sigW: isDual ? '145px' : '180px',
      imgStyle: 'max-width:' + (isDual ? '130px;max-height:52px;' : '165px;max-height:58px;') + 'object-fit:contain;display:block;margin:0 auto;'
    },
    2: {
      pad: '5px 4px',
      idxW: '44px',
      sigW: isDual ? '78px' : '115px',
      imgStyle: 'max-width:' + (isDual ? '72px;max-height:40px;' : '105px;max-height:48px;') + 'object-fit:contain;display:block;margin:0 auto;'
    },
    3: {
      pad: '4px 2px',
      idxW: '34px',
      sigW: isDual ? '54px' : '82px',
      imgStyle: 'max-width:' + (isDual ? '50px;max-height:32px;' : '76px;max-height:40px;') + 'object-fit:contain;display:block;margin:0 auto;'
    }
  }[pdfColumns];

  const singleUnitColsCount = 1 + dynamicCols.length + (isDual ? 2 : 1);
  const totalColsCount = singleUnitColsCount * pdfColumns;

  function buildBlockHeaderHtml(isGroupStart) {
    const startCls = isGroupStart ? ' class="group-start"' : '';
    let h = '<th' + startCls + ' style="width:' + layoutCfg.idxW + ';">序號</th>';
    dynamicCols.forEach(function (col) {
      h += '<th>' + escapeHtmlServer_(col) + '</th>';
    });
    if (isDual) {
      h += '<th style="width:' + layoutCfg.sigW + ';">簽到</th>' +
           '<th style="width:' + layoutCfg.sigW + ';">簽退</th>';
    } else {
      h += '<th style="width:' + layoutCfg.sigW + ';">簽到</th>';
    }
    return h;
  }

  function buildBlockCellsHtml(entry, seqNo, isGroupStart) {
    const startCls = isGroupStart ? ' group-start' : '';
    if (!entry) {
      let emptyHtml = '<td class="empty-cell' + startCls + '"></td>';
      for (let i = 1; i < singleUnitColsCount; i++) {
        emptyHtml += '<td class="empty-cell"></td>';
      }
      return emptyHtml;
    }
    const cells = dynamicCols.map(function (col) {
      return '<td>' + escapeHtmlServer_(entry.base[col] || '') + '</td>';
    }).join('');
    const sigCells = isDual
      ? '<td>' + buildSigCellHtml_(entry.checkinRec, layoutCfg.imgStyle) + '</td>' +
        '<td>' + buildSigCellHtml_(entry.checkoutRec, layoutCfg.imgStyle) + '</td>'
      : '<td>' + buildSigCellHtml_(entry.checkinRec, layoutCfg.imgStyle) + '</td>';
    return '<td class="seq-cell' + startCls + '">' + seqNo + '</td>' + cells + sigCells;
  }

  let thHtml = '';
  for (let c = 0; c < pdfColumns; c++) {
    thHtml += buildBlockHeaderHtml(c > 0);
  }

  let rowsHtml = '';
  if (mergedRows.length === 0) {
    rowsHtml = '<tr><td colspan="' + totalColsCount + '" style="padding:20pt;">尚無符合條件的簽到／簽退紀錄</td></tr>';
  } else {
    for (let i = 0; i < mergedRows.length; i += pdfColumns) {
      let trCells = '';
      for (let c = 0; c < pdfColumns; c++) {
        const idx = i + c;
        const entry = idx < mergedRows.length ? mergedRows[idx] : null;
        trCells += buildBlockCellsHtml(entry, idx + 1, c > 0);
      }
      rowsHtml += '<tr>' + trCells + '</tr>';
    }
  }

  const evTypeRaw = String(eventObj.eventType || '').trim();
  const labelPrefix = (evTypeRaw === '研習' || evTypeRaw === '會議' || evTypeRaw === '座談') ? evTypeRaw : '活動';
  const dateLabel = labelPrefix + '日期';
  const timeLabel = labelPrefix + '時間';
  const startT = eventObj.eventStartTime || '';
  const endT = eventObj.eventEndTime || '';
  let timeText = '未設定';
  if (startT && endT) {
    timeText = startT + ' - ' + endT;
  } else if (startT) {
    timeText = startT + ' 起';
  } else if (endT) {
    timeText = '至 ' + endT;
  }

  const html =
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    '@page { size: A4 portrait; margin: 2cm; }' +
    'body { font-family: "Noto Sans TC", "Microsoft JhengHei", sans-serif; color: #000000; margin: 0; padding: 0; }' +
    '.header { margin-bottom: 12pt; }' +
    '.title { font-size: 20pt; font-weight: bold; text-align: center; margin: 0 0 10pt 0; color: #000000; line-height: 1.35; }' +
    '.meta { font-size: 18pt; font-weight: normal; text-align: left; margin: 0; color: #000000; line-height: 1.45; }' +
    'table { width: 100%; border-collapse: collapse; table-layout: auto; }' +
    'thead { display: table-header-group; }' +
    'tr { page-break-inside: avoid; }' +
    'th, td { border: 1px solid #000000; padding: ' + layoutCfg.pad + '; font-size: 14pt; text-align: center; vertical-align: middle; color: #000000; word-break: break-word; }' +
    'th { background: #ffffff; font-weight: bold; }' +
    'td { background: #ffffff; font-weight: normal; }' +
    'th.group-start, td.group-start { border-left: 2px solid #000000; }' +
    '</style></head><body>' +
    '<div class="header">' +
      '<div class="title">' + escapeHtmlServer_(eventObj.meetingName) + '</div>' +
      '<div class="meta">' +
        dateLabel + '：' + escapeHtmlServer_(eventObj.meetingDate) +
        '&#12288;&#12288;' +
        timeLabel + '：' + escapeHtmlServer_(timeText) +
      '</div>' +
    '</div>' +
    '<table><thead><tr>' + thHtml + '</tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
    '</body></html>';

  const fileName = '簽名手冊_' + sanitizeName_(eventObj.meetingDate, getTodayTaipei_()) + '_' + sanitizeName_(eventObj.meetingName, '活動') + '_' + pdfColumns + '欄.pdf';
  const pdfBlob = Utilities.newBlob(html, 'text/html', fileName).getAs('application/pdf').setName(fileName);
  const folder = getOrCreateMeetingFolder_(eventObj);
  const pdfFile = folder.createFile(pdfBlob);

  try {
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // 忽略網域限制
  }

  return {
    ok: true,
    fileName: fileName,
    pdfUrl: pdfFile.getUrl(),
    pdfDownloadUrl: 'https://drive.google.com/uc?export=download&id=' + pdfFile.getId(),
    pdfBase64: Utilities.base64Encode(pdfBlob.getBytes()),
    count: mergedRows.length
  };
}

/**
 * 上傳活動附件至該活動 Drive 資料夾下的「附件」子資料夾，並寫入附件清單JSON
 */
function uploadEventAttachment(req) {
  ensureInitialized_();
  if (!req || typeof req !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }
  assertAdmin_(req.password);

  const eventId = String(req.eventId || DEFAULT_EVENT_ID).trim();
  const eventObj = getEventById_(eventId);
  if (!eventObj) {
    throw new Error('找不到指定的活動。');
  }

  const fileName = sanitizeName_(req.fileName || '附件檔案', '附件檔案');
  const mimeType = String(req.mimeType || 'application/octet-stream').trim();
  const base64Data = String(req.base64Data || '').trim();
  if (!base64Data) {
    throw new Error('檔案內容不可為空。');
  }

  const folder = getOrCreateMeetingFolder_(eventObj);
  let attFolder = null;
  const iter = folder.getFoldersByName('附件');
  while (iter.hasNext()) {
    const f = iter.next();
    if (!f.isTrashed()) {
      attFolder = f;
      break;
    }
  }
  if (!attFolder) {
    attFolder = folder.createFolder('附件');
  }

  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const file = attFolder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // 網域政策限制時略過
  }

  const fileId = file.getId();
  const newAttachment = {
    id: 'ATT-' + Date.now(),
    name: req.fileName || fileName,
    type: 'drive',
    fileId: fileId,
    url: file.getUrl(),
    downloadUrl: 'https://drive.google.com/uc?export=download&id=' + fileId
  };

  const attachments = Array.isArray(eventObj.attachments) ? eventObj.attachments.slice() : [];
  attachments.push(newAttachment);
  updateEventRow_(eventObj.eventId, { attachments: attachments });

  return {
    ok: true,
    attachment: newAttachment,
    attachments: attachments,
    message: '附件「' + newAttachment.name + '」已上傳至 Google Drive。'
  };
}

/**
 * 儲存／更新活動附件清單（新增外部連結或刪除附件）
 */
function saveAttachments(req) {
  ensureInitialized_();
  if (!req || typeof req !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }
  assertAdmin_(req.password);

  const eventId = String(req.eventId || DEFAULT_EVENT_ID).trim();
  const eventObj = getEventById_(eventId);
  if (!eventObj) {
    throw new Error('找不到指定的活動。');
  }

  const rawList = Array.isArray(req.attachments) ? req.attachments : [];
  const cleaned = rawList
    .filter(function (a) { return a && a.name && a.url; })
    .map(function (a, idx) {
      return {
        id: String(a.id || ('ATT-' + Date.now() + '-' + idx)),
        name: String(a.name).trim(),
        type: String(a.type || 'link').trim(),
        fileId: String(a.fileId || '').trim(),
        url: String(a.url).trim(),
        downloadUrl: String(a.downloadUrl || a.url).trim()
      };
    });

  updateEventRow_(eventObj.eventId, { attachments: cleaned });

  return {
    ok: true,
    attachments: cleaned,
    message: '附件清單已更新。'
  };
}

/**
 * 刪除單筆簽到／簽退紀錄（同步刪除試算表列與 Google Drive 簽名圖檔）
 */
function deleteLogRecord(req) {
  ensureInitialized_();
  if (!req || typeof req !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }
  assertAdmin_(req.password);

  const recordId = String(req.recordId || '').trim();
  if (!recordId) {
    throw new Error('缺少紀錄編號。');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (!logsSheet || logsSheet.getLastRow() < 2) {
    throw new Error('找不到該筆簽到紀錄。');
  }

  const allValues = logsSheet.getDataRange().getValues();
  const headers = allValues[0].map(function (h) { return String(h || '').trim(); });
  const idxId = headers.indexOf('紀錄ID');
  const idxLink = headers.indexOf('簽名圖原始連結');
  if (idxId < 0) {
    throw new Error('紀錄工作表缺少「紀錄ID」欄。');
  }

  let deleted = false;
  for (let r = allValues.length - 1; r >= 1; r--) {
    if (String(allValues[r][idxId] || '').trim() === recordId) {
      if (idxLink >= 0) {
        const rawLink = String(allValues[r][idxLink] || '').trim();
        const fileId = extractDriveFileId_(rawLink);
        if (fileId) {
          try {
            DriveApp.getFileById(fileId).setTrashed(true);
          } catch (err) {
            // 檔案若已移除則忽略
          }
        }
      }
      logsSheet.deleteRow(r + 1);
      deleted = true;
      break;
    }
  }

  if (!deleted) {
    throw new Error('找不到紀錄編號「' + recordId + '」。');
  }

  return {
    ok: true,
    message: '已刪除紀錄「' + recordId + '」及其雲端簽名圖檔。'
  };
}

/**
 * 刪除整場研習／會議（同步刪除 Events_活動清單、Fields_欄位設定、Logs_簽到紀錄 與整個 Google Drive 資料夾）
 */
function deleteEvent(req) {
  ensureInitialized_();
  if (!req || typeof req !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }
  assertAdmin_(req.password);

  const eventId = String(req.eventId || '').trim();
  if (!eventId) {
    throw new Error('缺少活動編號。');
  }

  const eventObj = getEventById_(eventId);
  if (!eventObj || eventObj.eventId !== eventId) {
    throw new Error('找不到指定的活動。');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 移除 Google Drive 整個活動資料夾（含簽名圖、附件、PDF）
  if (eventObj.driveFolderId) {
    try {
      DriveApp.getFolderById(eventObj.driveFolderId).setTrashed(true);
    } catch (err) {
      // 忽略資料夾已不存在
    }
  }

  // 補清理附件清單中的 Drive 檔案（以防曾搬移）
  if (Array.isArray(eventObj.attachments)) {
    eventObj.attachments.forEach(function (att) {
      if (att && att.fileId) {
        try {
          DriveApp.getFileById(att.fileId).setTrashed(true);
        } catch (err) {}
      }
    });
  }

  // 2. 由下往上刪除 Logs_簽到紀錄 中該活動所有列（並補刪簽名圖）
  const logsSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (logsSheet && logsSheet.getLastRow() >= 2) {
    const logVals = logsSheet.getDataRange().getValues();
    const logHeaders = logVals[0].map(function (h) { return String(h || '').trim(); });
    const idxEv = logHeaders.indexOf('活動ID');
    const idxLink = logHeaders.indexOf('簽名圖原始連結');
    for (let r = logVals.length - 1; r >= 1; r--) {
      const rowEv = idxEv >= 0 ? (String(logVals[r][idxEv] || '').trim() || DEFAULT_EVENT_ID) : DEFAULT_EVENT_ID;
      if (rowEv === eventId) {
        if (idxLink >= 0) {
          const fid = extractDriveFileId_(logVals[r][idxLink]);
          if (fid) {
            try { DriveApp.getFileById(fid).setTrashed(true); } catch (err) {}
          }
        }
        logsSheet.deleteRow(r + 1);
      }
    }
  }

  // 3. 由下往上刪除 Fields_欄位設定 中該活動所有列
  const fieldsSheet = ss.getSheetByName(SHEET_NAMES.FIELDS);
  if (fieldsSheet && fieldsSheet.getLastRow() >= 2) {
    const numCols = Math.max(fieldsSheet.getLastColumn(), 8);
    const fldVals = fieldsSheet.getRange(2, 1, fieldsSheet.getLastRow() - 1, numCols).getValues();
    for (let r = fldVals.length - 1; r >= 0; r--) {
      const rowEv = String(fldVals[r][7] || DEFAULT_EVENT_ID).trim() || DEFAULT_EVENT_ID;
      if (rowEv === eventId) {
        fieldsSheet.deleteRow(r + 2);
      }
    }
  }

  // 4. 刪除 Events_活動清單 中該活動列
  const eventsSheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (eventsSheet && eventsSheet.getLastRow() >= 2) {
    const evVals = eventsSheet.getRange(2, 1, eventsSheet.getLastRow() - 1, 1).getValues();
    for (let r = evVals.length - 1; r >= 0; r--) {
      if (String(evVals[r][0] || '').trim() === eventId) {
        eventsSheet.deleteRow(r + 2);
      }
    }
  }

  const remaining = readAllEvents_();
  return {
    ok: true,
    nextEventId: remaining.length > 0 ? remaining[0].eventId : '',
    message: '已刪除「' + eventObj.meetingName + '」及其所有試算表資料與雲端硬碟檔案。'
  };
}

/**
 * 獨立更新全域管理員密碼
 */
function updateAdminPassword(req) {
  ensureInitialized_();
  if (!req || typeof req !== 'object') {
    throw new Error('傳入資料格式錯誤。');
  }
  assertAdmin_(req.password);

  const newPwd = String(req.newPassword || '').trim();
  if (!newPwd) {
    throw new Error('請輸入新的管理員密碼。');
  }

  writeConfigMap_({ adminPassword: newPwd });
  return {
    ok: true,
    message: '全域管理員密碼已更新。'
  };
}

/**
 * 開啟試算表時自動於上方建立「📌 簽到系統」自訂選單，方便初次設定與維護
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📌 簽到系統')
    .addItem('1. 初始化／升級工作表', 'menuSetupSheets')
    .addItem('2. 設定歸檔母資料夾（貼網址或 ID）', 'menuSetParentFolder')
    .addItem('3. 重設管理員密碼', 'menuResetAdminPassword')
    .addSeparator()
    .addItem('查看前台／後台／介紹頁網址', 'menuShowWebAppUrls')
    .addToUi();
}

function menuSetupSheets() {
  const res = setupInitialSheets();
  SpreadsheetApp.getUi().alert('初始化完成', res.message || '四張工作表已就緒。', SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuSetParentFolder() {
  ensureInitialized_();
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    '設定歸檔母資料夾',
    '請貼上 Google 雲端硬碟資料夾網址（或資料夾 ID）；留空按確定則預設存放在「此試算表所在的同一資料夾」：',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const raw = String(res.getResponseText() || '').trim();
  if (!raw) {
    writeConfigMap_({ parentFolderId: '' });
    ui.alert('已重設', '已清空母資料夾 ID，未來新活動將預設建立在「此試算表所在的同一資料夾」。', ui.ButtonSet.OK);
    return;
  }

  let folderId = raw;
  const m = raw.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (m) {
    folderId = m[1];
  }

  try {
    const folder = DriveApp.getFolderById(folderId);
    if (!folder || folder.isTrashed()) {
      ui.alert('找不到資料夾', '該資料夾不存在或已在垃圾桶中，請重新確認網址或 ID。', ui.ButtonSet.OK);
      return;
    }
    writeConfigMap_({ parentFolderId: folderId });
    ui.alert('設定完成', '已將歸檔母資料夾設定為：「' + folder.getName() + '」\n（ID：' + folderId + '）', ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('設定失敗', '無法讀取該資料夾，請確認網址／ID 正確且您擁有存取權限。\n錯誤：' + err.message, ui.ButtonSet.OK);
  }
}

function menuResetAdminPassword() {
  ensureInitialized_();
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    '重設管理員密碼',
    '請輸入新的後台管理員密碼（建議至少 8 碼英數混合）：',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const newPwd = String(res.getResponseText() || '').trim();
  if (!newPwd) {
    ui.alert('密碼不可為空白。');
    return;
  }
  writeConfigMap_({ adminPassword: newPwd });
  ui.alert('密碼已更新', '後台管理員密碼已成功更新，請使用新密碼登入後台。', ui.ButtonSet.OK);
}

function menuShowWebAppUrls() {
  const ui = SpreadsheetApp.getUi();
  let url = '';
  try {
    url = ScriptApp.getService().getUrl() || '';
  } catch (err) {
    url = '';
  }
  if (!url) {
    ui.alert(
      '尚未部署網頁應用程式',
      '請先前往上方「擴充功能 → Apps Script → 部署 → 新增部署作業 → 網頁應用程式」完成部署後，再查看網址。',
      ui.ButtonSet.OK
    );
    return;
  }
  ui.alert(
    '系統網頁連結（純 GAS 版）',
    '【前台簽到頁】\n' + url + '\n\n' +
    '【後台管理頁】\n' + url + '?page=admin\n\n' +
    '【活動介紹與 QR Code 頁】\n' + url + '?page=portal',
    ui.ButtonSet.OK
  );
}

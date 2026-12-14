/**
 * ============================================================================
 *  APP THEO DÕI THIẾT BỊ SẢN XUẤT – XƯỞNG BỘT GIẶT
 *  Google Apps Script backend (Web App)
 * ----------------------------------------------------------------------------
 *  - Đọc dữ liệu thiết bị + đề nghị sửa chữa/mua vật tư từ Google Sheets
 *  - Ghi lịch sử sửa chữa/bảo dưỡng, cập nhật "Bảo trì gần nhất"/"Trạng thái"
 *  - Đăng nhập bằng Email + Mật khẩu (danh sách email được cấp quyền nằm trong
 *    một Google Sheet RIÊNG TƯ do setupApp() tạo ra)
 *  - Lưu sơ đồ mặt bằng (layout) do quản trị viên chỉnh sửa
 * ============================================================================
 */

const CONFIG = {
  APP_TITLE: 'Theo dõi thiết bị – Xưởng Bột Giặt',

  // Google Sheet theo dõi thiết bị (danh sách, mã thiết bị)
  DEVICE_SHEET_ID: '11TVWCJnwC1T1VlYnH9qzL8ZxwCgmY4BTySEoPnzRHZk',
  DEVICE_TAB: 'DS TB',
  HISTORY_TAB: 'LICH_SU_SC_BD',   // tab lịch sử SC-BD (tự tạo trong file thiết bị)
  LAYOUT_TAB: 'APP_SO_DO',        // tab lưu sơ đồ mặt bằng (tự tạo trong file thiết bị)

  // Google Sheet theo dõi đề nghị sửa chữa / mua vật tư
  REQUEST_SHEET_ID: '1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI',
  REQUEST_TAB: 'Theo dõi đề xuất',
  MATERIAL_TAB: 'Theo dõi vật tư đề nghị',
  REPAIR_TAB: 'Theo dõi SC-BD',

  SESSION_HOURS: 6,               // thời gian giữ phiên đăng nhập (tối đa 6h)
  MAX_LOGIN_FAILS: 5,             // số lần nhập sai trước khi khoá tạm
  LOCK_MINUTES: 15
};

const HISTORY_HEADERS = [
  'Thời điểm ghi', 'Mã thiết bị', 'Tên thiết bị', 'Nhóm / Loại thiết bị', 'Loại công việc', 'Ngày bắt đầu',
  'Ngày hoàn thành', 'Nội dung thực hiện', 'Vật tư thay thế', 'Người/Bộ phận thực hiện',
  'Trạng thái sau', 'Chi phí (VNĐ)', 'Ghi chú', 'Người ghi'
];
const USER_HEADERS = [
  'Email', 'Mật khẩu', 'Họ tên', 'Quyền (admin/lead_tech/editor/pkt_tech/viewer)',
  'Kích hoạt (TRUE/FALSE)', 'Bộ phận', 'Chức vụ', 'Đổi MK lần đầu'
];

/* ------------------------------------------------------------------------ */
/*  WEB APP ENTRY & JSON API BRIDGE (cho Vercel / Web App tên miền riêng)   */
/* ------------------------------------------------------------------------ */
function doGet() {
  try {
    return HtmlService.createTemplateFromFile('Index').evaluate()
      .setTitle(CONFIG.APP_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  } catch (e) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      service: CONFIG.APP_TITLE,
      mode: 'api-bridge'
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expectedSecret = PropertiesService.getScriptProperties().getProperty('API_SECRET');
    if (!expectedSecret) throw new Error('Chưa chạy setupApp() trong Google Apps Script.');
    if (body.secret !== expectedSecret) throw new Error('Sai mã bảo mật API_SECRET.');

    const handlers = {
      apiLogin: apiLogin,
      apiLogout: apiLogout,
      apiMe: apiMe,
      apiChangePassword: apiChangePassword,
      apiGetData: apiGetData,
      apiAddHistory: apiAddHistory,
      apiSaveLayout: apiSaveLayout,
      apiGetUsers: apiGetUsers,
      apiSaveUser: apiSaveUser,
      apiDeleteUser: apiDeleteUser,
      apiSaveRequest: apiSaveRequest,
      apiSaveMaterial: apiSaveMaterial,
      apiSaveRepair: apiSaveRepair,
      apiMigrateRequestSheet: apiMigrateRequestSheet
    };
    const fn = handlers[body.action];
    if (!fn) throw new Error('Không hỗ trợ API: ' + body.action);
    const args = Array.isArray(body.args) ? body.args : [];
    const result = fn.apply(null, args);
    return ContentService.createTextOutput(JSON.stringify({ result: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: err && err.message ? err.message : String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ------------------------------------------------------------------------ */
/*  CÀI ĐẶT LẦN ĐẦU – chạy 1 lần trong trình soạn thảo Apps Script            */
/* ------------------------------------------------------------------------ */
function setupApp() {
  const props = PropertiesService.getScriptProperties();
  let usersId = props.getProperty('USERS_SHEET_ID');
  let ss;
  if (usersId) {
    try { ss = SpreadsheetApp.openById(usersId); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('APP THEO DÕI THIẾT BỊ – DANH SÁCH NGƯỜI DÙNG (RIÊNG TƯ)');
    const sh = ss.getSheets()[0];
    sh.setName('USERS');
    sh.getRange(1, 1, 1, USER_HEADERS.length).setValues([USER_HEADERS]).setFontWeight('bold').setBackground('#dbeafe');
    const owner = 'minhtu104000@gmail.com';
    sh.getRange(2, 1, 1, 5).setValues([[owner, '281048', 'Minh Tú (Quản trị)', 'admin', true]]);
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, 5);
    sh.getRange('A1').setNote('Chỉ những email có trong danh sách này (Kích hoạt = TRUE) mới đăng nhập được.\n' +
      'Mật khẩu nhập dạng chữ thường; sau lần đăng nhập đầu tiên hệ thống tự mã hoá (sha256:...).\n' +
      'Muốn đặt lại mật khẩu: xoá ô và nhập mật khẩu mới.');
    props.setProperty('USERS_SHEET_ID', ss.getId());
  }
  let secret = props.getProperty('API_SECRET');
  if (!secret) {
    secret = 'BG-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('API_SECRET', secret);
  }
  getHistorySheet_();
  getLayoutSheet_();
  Logger.log('====================================================');
  Logger.log('ĐÃ CÀI ĐẶT XONG!');
  Logger.log('1. File danh sách người dùng: ' + ss.getUrl());
  Logger.log('2. Mã bảo mật APPS_SCRIPT_SECRET (dán vào Vercel): ' + secret);
  Logger.log('====================================================');
  return { usersUrl: ss.getUrl(), secret: secret };
}

/* ------------------------------------------------------------------------ */
/*  API – gọi từ giao diện qua google.script.run                            */
/* ------------------------------------------------------------------------ */
function apiLogin(email, password) {
  email = String(email || '').trim().toLowerCase();
  password = String(password || '');
  if (!email || !password) throw new Error('Vui lòng nhập email và mật khẩu.');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + email;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= CONFIG.MAX_LOGIN_FAILS) {
    throw new Error('Tài khoản tạm khoá ' + CONFIG.LOCK_MINUTES + ' phút do nhập sai nhiều lần.');
  }

  const sh = getUsersSheet_();
  const values = sh.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[0]).trim().toLowerCase() !== email) continue;
    const active = String(row[4]).toUpperCase() !== 'FALSE' && row[4] !== false;
    if (!active) throw new Error('Tài khoản đã bị vô hiệu hoá.');
    if (!checkPassword_(password, String(row[1]))) break;
    // Mã hoá mật khẩu dạng chữ thường sau lần đăng nhập thành công đầu tiên
    if (String(row[1]).indexOf('sha256:') !== 0) sh.getRange(r + 1, 2).setValue(hashPassword_(password));
    cache.remove(failKey);
    const user = {
      email: email,
      name: String(row[2] || email),
      role: normRole_(row[3]),
      department: String(row[5] || '').trim(),
      position: String(row[6] || '').trim(),
      mustChangePw: row[7] === true || String(row[7] || '').toUpperCase() === 'TRUE'
    };
    const token = signToken_(user);
    cache.put('sess_' + token.slice(-32), JSON.stringify(user), CONFIG.SESSION_HOURS * 3600);
    return { token: token, user: user };
  }
  cache.put(failKey, String(fails + 1), CONFIG.LOCK_MINUTES * 60);
  throw new Error('Email không có quyền truy cập hoặc mật khẩu không đúng.');
}

function apiLogout(token) {
  if (token) {
    const cache = CacheService.getScriptCache();
    cache.remove('sess_' + token);
    cache.remove('sess_' + String(token).slice(-32));
  }
  return true;
}

function apiMe(token) {
  return requireUser_(token);
}

function apiChangePassword(token, oldPw, newPw) {
  const user = requireUser_(token);
  oldPw = String(oldPw || '');
  newPw = String(newPw || '');
  if (newPw.length < 6) throw new Error('Mật khẩu mới phải có ít nhất 6 ký tự.');
  if (newPw === oldPw) throw new Error('Mật khẩu mới phải khác mật khẩu hiện tại.');
  const sh = getUsersSheet_();
  ensureUserExtraCols_(sh);
  const values = sh.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim().toLowerCase() === user.email) {
      if (!checkPassword_(oldPw, String(values[r][1]))) throw new Error('Mật khẩu hiện tại không đúng.');
      sh.getRange(r + 1, 2).setValue(hashPassword_(newPw));
      sh.getRange(r + 1, 8).setValue(false); // Đánh dấu đã đổi mật khẩu lần đầu
      CacheService.getScriptCache().remove('ucheck_' + user.email);
      return true;
    }
  }
  throw new Error('Không tìm thấy tài khoản.');
}

/** Lấy toàn bộ dữ liệu cho giao diện */
function apiGetData(token) {
  const user = requireUser_(token);
  const oauth = ScriptApp.getOAuthToken();
  const out = {
    user: user,
    mode: 'apps-script',
    writesSheet: true,
    serverTime: new Date().toISOString(),
    links: {
      devices: 'https://docs.google.com/spreadsheets/d/' + CONFIG.DEVICE_SHEET_ID + '/edit',
      requests: 'https://docs.google.com/spreadsheets/d/' + getRequestSheetId_() + '/edit'
    },
    errors: {}
  };

  // Đọc DS TB qua gviz nhanh
  try {
    const devRes = UrlFetchApp.fetch(
      'https://docs.google.com/spreadsheets/d/' + CONFIG.DEVICE_SHEET_ID + '/gviz/tq?tqx=out:json&headers=1&sheet=' + encodeURIComponent(CONFIG.DEVICE_TAB),
      { headers: { Authorization: 'Bearer ' + oauth }, muteHttpExceptions: true }
    );
    const text = devRes.getContentText('UTF-8');
    if (devRes.getResponseCode() !== 200 || text.indexOf('google.visualization.Query.setResponse') < 0) {
      out.errors.devices = 'Không đọc được sheet "' + CONFIG.DEVICE_TAB + '" (HTTP ' + devRes.getResponseCode() + ')';
      out.devices = null;
    } else {
      out.devices = text;
    }
  } catch (e) {
    out.devices = null;
    out.errors.devices = e.message;
  }

  // Đọc trực tiếp 3 sheet đề nghị / vật tư / SC-BD để có chính xác số dòng thực (_sheetRow) và tên cột chuẩn
  try {
    const reqSS = SpreadsheetApp.openById(getRequestSheetId_());
    out.requests = readTableWithRows_(reqSS.getSheetByName(CONFIG.REQUEST_TAB));
    out.materials = readTableWithRows_(reqSS.getSheetByName(CONFIG.MATERIAL_TAB));
    out.repairs = readTableWithRows_(reqSS.getSheetByName(CONFIG.REPAIR_TAB));
  } catch (e) {
    out.errors.requests = e.message;
  }

  // Danh sách nhân sự kỹ thuật để Trưởng phòng KT phân công nhanh
  try { out.techStaff = readTechStaff_(); } catch (e) { out.techStaff = []; }
  try { out.history = readHistory_(); } catch (e) { out.history = []; out.errors.history = e.message; }
  try { out.historyFiles = readHistoryFilesMap_(); } catch (e) { out.historyFiles = {}; }
  try { out.layout = readLayout_(); } catch (e) { out.layout = null; out.errors.layout = e.message; }
  if (user.role === 'admin') {
    out.requestSheetInfo = getSheetAccessInfo_(getRequestSheetId_());
  }
  return out;
}

function getRequestSheetId_() {
  return PropertiesService.getScriptProperties().getProperty('REQUEST_SHEET_ID') || CONFIG.REQUEST_SHEET_ID;
}

/** Chuyển đổi file Excel (.xlsx) Đề nghị sang Google Sheet gốc 1 lần duy nhất (chỉ Admin) */
function apiMigrateRequestSheet(token, editors) {
  const admin = requireUser_(token);
  if (admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được thực hiện.');
  const srcId = CONFIG.REQUEST_SHEET_ID;
  const info = getSheetAccessInfo_(srcId);
  if (!info.isExcel) {
    return { alreadyNative: true, id: srcId, url: 'https://docs.google.com/spreadsheets/d/' + srcId + '/edit', name: info.name };
  }
  const url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(srcId) + '/copy?supportsAllDrives=true';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify({
      name: 'Theo dõi tờ trình đề nghị – Xưởng Bột Giặt',
      mimeType: 'application/vnd.google-apps.spreadsheet'
    }),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = JSON.parse(res.getContentText('UTF-8') || '{}');
  if (code < 200 || code >= 300 || !body.id) {
    throw new Error('Không chuyển đổi được file Excel (HTTP ' + code + '): ' + (body.error && body.error.message ? body.error.message : res.getContentText()));
  }
  const newId = body.id;
  const newFile = DriveApp.getFileById(newId);
  const shareList = Array.isArray(editors) ? editors : ['nguyenttin0909@gmail.com'];
  shareList.forEach(function (em) {
    try { if (em) newFile.addEditor(em); } catch (e) {}
  });
  try { newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

  // Xác minh mở được đủ 3 tab
  const ss = SpreadsheetApp.openById(newId);
  const tabs = ss.getSheets().map(function (s) { return s.getName(); });
  PropertiesService.getScriptProperties().setProperty('REQUEST_SHEET_ID', newId);
  return {
    ok: true,
    id: newId,
    url: ss.getUrl(),
    name: newFile.getName(),
    mimeType: newFile.getMimeType(),
    tabs: tabs,
    sharedEditors: shareList
  };
}

function getSheetAccessInfo_(fileId) {
  try {
    const f = DriveApp.getFileById(fileId);
    let owner = '';
    try { owner = f.getOwner() ? f.getOwner().getEmail() : ''; } catch (e) {}
    let access = '';
    try { access = String(f.getAccess(Session.getEffectiveUser())); } catch (e) {}
    return {
      name: f.getName(),
      mimeType: f.getMimeType(),
      owner: owner,
      access: access,
      isExcel: f.getMimeType() !== MimeType.GOOGLE_SHEETS
    };
  } catch (e) {
    return { error: e && e.message ? e.message : String(e) };
  }
}

function explainWriteError_(err, fileId) {
  const msg = err && err.message ? err.message : String(err);
  if (/permission|protected|access|read-only|not supported/i.test(msg)) {
    const info = getSheetAccessInfo_(fileId);
    if (info && info.isExcel) {
      return new Error('File "' + info.name + '" đang ở định dạng Excel (.xlsx) nên Google Apps Script không được ghi trực tiếp. Hãy mở file đó trên Google Sheets -> Tệp -> "Lưu dưới dạng Google Trang tính" để chuyển sang Google Sheet gốc, rồi cập nhật lại ID file.');
    }
    if (info && info.access && info.access !== 'OWNER' && info.access !== 'EDIT') {
      return new Error('Tài khoản chạy App chưa có quyền Chỉnh sửa (Editor) trên file "' + (info.name || fileId) + '" (hiện tại: ' + info.access + ', chủ sở hữu: ' + (info.owner || 'khác') + '). Hãy chia sẻ quyền Người chỉnh sửa (Editor) cho minhtu104000@gmail.com.');
    }
  }
  return err;
}

/** Tạo mới hoặc cập nhật Phiếu đề xuất sửa chữa / mua mới (sheet "Theo dõi đề xuất") */
function apiSaveRequest(token, rec) {
  const user = requireUser_(token);
  if (user.role === 'viewer') throw new Error('Tài khoản chỉ có quyền xem.');

  const isPktOnly = user.role === 'pkt_tech';
  if (isPktOnly && (!rec || !rec._sheetRow)) {
    throw new Error('Tài khoản NV Kỹ thuật PKT chỉ có quyền cập nhật "Tiến độ - Nguyên nhân" cho phiếu đã có.');
  }
  if (!isPktOnly && (!rec || (!rec.item && !rec.id))) {
    throw new Error('Vui lòng nhập Tên vật tư / Hạng mục đề nghị.');
  }

  const canAssign = user.role === 'admin' || user.role === 'lead_tech';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(getRequestSheetId_());
    const sh = ss.getSheetByName(CONFIG.REQUEST_TAB);
    if (!sh) throw new Error('Không tìm thấy sheet "' + CONFIG.REQUEST_TAB + '".');
    const colMap = getHeaderMap_(sh);
    const rowNum = rec._sheetRow ? Number(rec._sheetRow) : findNextDataRow_(sh, [0, 1, 2]);
    const cReason = findColIdx_(colMap, ['tien do - nguyen nhan', 'tien do nguyen nhan', 'nguyen nhan', 'hien trang', 'tien do']);

    // NV Kỹ thuật PKT: chỉ được cập nhật duy nhất cột "Tiến độ - Nguyên nhân"
    if (isPktOnly) {
      setCell_(sh, rowNum, cReason, rec.reason || '');
      return { ok: true, rowNum: rowNum, requests: readTableWithRows_(sh) };
    }

    const cId = findColIdx_(colMap, ['ma phieu', 'so phieu']);
    const cItem = findColIdx_(colMap, ['ten vat tu', 'vat tu', 'hang muc']);
    const cCode = findColIdx_(colMap, ['ma thiet bi', 'ma tb']);
    const cWs = findColIdx_(colMap, ['xuong', 'bo phan de nghi']);
    const cKind = findColIdx_(colMap, ['noi dung de xuat', 'noi dung de nghi', 'loai de nghi', 'noi dung']);
    const cDate = findColIdx_(colMap, ['ngay tiep nhan', 'ngay de nghi', 'ngay lap']);
    const cRecv = findColIdx_(colMap, ['nguoi tiep nhan']);
    const cPos = findColIdx_(colMap, ['chuc vu']);
    const cStatus = findColIdx_(colMap, ['tinh trang', 'trang thai']);
    const cDoneDate = findColIdx_(colMap, ['ngay nhan', 'ngay hoan thanh']);

    setCell_(sh, rowNum, cId, rec.id || '');
    setCell_(sh, rowNum, cItem, rec.item || '');
    setCell_(sh, rowNum, cCode, rec.code || '');
    setCell_(sh, rowNum, cWs, rec.workshop || '');
    setCell_(sh, rowNum, cKind, rec.kind || 'Sửa chữa');
    if (rec.date !== undefined) setDateCell_(sh, rowNum, cDate, rec.date);

    // Chỉ Trưởng phòng Kỹ thuật (lead_tech) hoặc Admin mới có quyền phân công Người tiếp nhận
    if (canAssign) {
      if (rec.receiver !== undefined) setCell_(sh, rowNum, cRecv, rec.receiver);
      if (rec.position !== undefined) setCell_(sh, rowNum, cPos, rec.position);
    }

    setCell_(sh, rowNum, cStatus, rec.statusText || 'Chưa hoàn thành');
    setCell_(sh, rowNum, cReason, rec.reason || '');
    if (rec.doneDate !== undefined) setDateCell_(sh, rowNum, cDoneDate, rec.doneDate);

    return { ok: true, rowNum: rowNum, requests: readTableWithRows_(sh) };
  } catch (err) {
    throw explainWriteError_(err, getRequestSheetId_());
  } finally {
    lock.releaseLock();
  }
}

/** Tạo mới hoặc cập nhật Vật tư đề nghị (sheet "Theo dõi vật tư đề nghị") – tự bổ sung cột "Số lượng duyệt" */
function apiSaveMaterial(token, rec) {
  const user = requireUser_(token);
  if (user.role === 'viewer' || user.role === 'pkt_tech') {
    throw new Error('Tài khoản của bạn không có quyền cập nhật mục Vật tư đề nghị.');
  }
  if (!rec || !rec.item) throw new Error('Vui lòng nhập Tên vật tư.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(getRequestSheetId_());
    const sh = ss.getSheetByName(CONFIG.MATERIAL_TAB);
    if (!sh) throw new Error('Không tìm thấy sheet "' + CONFIG.MATERIAL_TAB + '".');

    // Tự động thêm cột "Số lượng duyệt" nếu trên Google Sheet chưa có
    ensureHeaderColumn_(sh, ['so luong duyet', 'sl duyet', 'duyet mua'], 'Số lượng duyệt');
    const colMap = getHeaderMap_(sh);
    const isNew = !rec._sheetRow;
    const rowNum = isNew ? findNextDataRow_(sh, [1, 2]) : Number(rec._sheetRow);

    const cStt = findColIdx_(colMap, ['stt']);
    const cItem = findColIdx_(colMap, ['ten vat tu', 'loai vat tu', 'vat tu']);
    const cSpec = findColIdx_(colMap, ['quy cach', 'thong so', 'model']);
    const cUnit = findColIdx_(colMap, ['don vi', 'dvt']);
    const cQty = findColIdx_(colMap, ['so luong de nghi', 'so luong', 'sl']);
    const cAppQty = findColIdx_(colMap, ['so luong duyet', 'sl duyet', 'duyet mua']);
    const cDate = findColIdx_(colMap, ['ngay de nghi', 'ngay lap']);
    const cWhStatus = findColIdx_(colMap, ['tinh trang', 'trang thai kho', 'trang thai']);
    const cWhDate = findColIdx_(colMap, ['ngay nhap kho', 'ngay ve kho']);
    const cConfirm = findColIdx_(colMap, ['xac nhan', 'nhan ve xuong', 'xac nhan xuong']);

    if (isNew && cStt >= 0) {
      const nextStt = getNextSequentialNumber_(sh, cStt);
      setCell_(sh, rowNum, cStt, nextStt);
    }
    setCell_(sh, rowNum, cItem, rec.item || '');
    setCell_(sh, rowNum, cSpec, rec.spec || '');
    if (cUnit >= 0 && rec.unit !== undefined) setCell_(sh, rowNum, cUnit, rec.unit || '');
    setCell_(sh, rowNum, cQty, rec.qty || '');
    if (cAppQty >= 0 && rec.approvedQty !== undefined) setCell_(sh, rowNum, cAppQty, rec.approvedQty);
    if (rec.date !== undefined) setDateCell_(sh, rowNum, cDate, rec.date);
    setCell_(sh, rowNum, cWhStatus, rec.warehouseStatus || 'Chưa về');
    if (rec.warehouseDate !== undefined) setDateCell_(sh, rowNum, cWhDate, rec.warehouseDate);
    setCell_(sh, rowNum, cConfirm, rec.workshopConfirm || 'Chưa nhận về xưởng');

    return { ok: true, rowNum: rowNum, materials: readTableWithRows_(sh) };
  } catch (err) {
    throw explainWriteError_(err, getRequestSheetId_());
  } finally {
    lock.releaseLock();
  }
}

/** Tạo mới hoặc cập nhật Sửa chữa – Bảo dưỡng (sheet "Theo dõi SC-BD") */
function apiSaveRepair(token, rec) {
  const user = requireUser_(token);
  if (user.role === 'viewer' || user.role === 'pkt_tech') {
    throw new Error('Tài khoản của bạn không có quyền cập nhật mục Theo dõi SC-BD.');
  }
  if (!rec || (!rec.code && !rec.name)) throw new Error('Vui lòng nhập Mã thiết bị hoặc Tên thiết bị.');

  const canAssign = user.role === 'admin' || user.role === 'lead_tech';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(getRequestSheetId_());
    const sh = ss.getSheetByName(CONFIG.REPAIR_TAB);
    if (!sh) throw new Error('Không tìm thấy sheet "' + CONFIG.REPAIR_TAB + '".');
    const colMap = getHeaderMap_(sh);
    const isNew = !rec._sheetRow;
    const rowNum = isNew ? findNextDataRow_(sh, [1, 2, 3]) : Number(rec._sheetRow);

    const cTt = findColIdx_(colMap, ['tt', 'stt']);
    const cCode = findColIdx_(colMap, ['ma thiet bi']);
    const cName = findColIdx_(colMap, ['ten thiet bi']);
    const cTask = findColIdx_(colMap, ['hang muc bao tri', 'hang muc']);
    const cOwner = findColIdx_(colMap, ['nguoi phu trach']);
    const cContent = findColIdx_(colMap, ['noi dung thuc hien']);
    const cProg = findColIdx_(colMap, ['tien do bao tri', 'tien do']);
    const cStart = findColIdx_(colMap, ['ngay thuc hien', 'ngay bat dau']);
    const cDue = findColIdx_(colMap, ['thoi han hoan thanh', 'han hoan thanh']);
    const cDone = findColIdx_(colMap, ['ngay hoan thanh', 'ngay xong']);
    const cRev = findColIdx_(colMap, ['nguoi danh gia']);
    const cNote = findColIdx_(colMap, ['ghi chu']);

    if (isNew && cTt >= 0) setCell_(sh, rowNum, cTt, getNextSequentialNumber_(sh, cTt));
    setCell_(sh, rowNum, cCode, rec.code || '');
    setCell_(sh, rowNum, cName, rec.name || '');
    setCell_(sh, rowNum, cTask, rec.task || '');
    if (canAssign && rec.owner !== undefined) setCell_(sh, rowNum, cOwner, rec.owner || '');
    setCell_(sh, rowNum, cContent, rec.content || '');
    setCell_(sh, rowNum, cProg, rec.progress || '');
    if (rec.start !== undefined) setDateCell_(sh, rowNum, cStart, rec.start);
    if (rec.due !== undefined) setDateCell_(sh, rowNum, cDue, rec.due);
    if (rec.doneDate !== undefined) setDateCell_(sh, rowNum, cDone, rec.doneDate);
    if (rec.reviewer !== undefined) setCell_(sh, rowNum, cRev, rec.reviewer || '');
    setCell_(sh, rowNum, cNote, rec.note || '');

    return { ok: true, rowNum: rowNum, repairs: readTableWithRows_(sh) };
  } catch (err) {
    throw explainWriteError_(err, getRequestSheetId_());
  } finally {
    lock.releaseLock();
  }
}

/** Ghi 1 dòng lịch sử sửa chữa / bảo dưỡng (lưu vào cả sheet tổng + file Google Sheet riêng theo từng loại thiết bị) */
function apiAddHistory(token, rec) {
  const user = requireUser_(token);
  if (user.role === 'viewer' || user.role === 'pkt_tech') {
    throw new Error('Tài khoản của bạn không có quyền ghi nhận lịch sử sửa chữa – bảo dưỡng.');
  }
  if (!rec || !rec.code) throw new Error('Thiếu mã thiết bị.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getHistorySheet_();
    const start = parseDate_(rec.startDate);
    const end = parseDate_(rec.endDate);
    const category = rec.category || detectDeviceCategory_(rec.code, rec.name);
    const rowValues = [
      new Date(), rec.code, rec.name || '', category, rec.type || '', start || '', end || '',
      rec.content || '', rec.parts || '', rec.performer || '', rec.statusAfter || '',
      rec.cost ? Number(rec.cost) : '', rec.note || '', user.email
    ];
    sh.appendRow(rowValues);
    const last = sh.getLastRow();
    sh.getRange(last, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(last, 6, 1, 2).setNumberFormat('dd/MM/yyyy');

    // Tự động ghi vào 1 file Google Sheet RIÊNG cho từng loại thiết bị
    const catFile = appendToCategorySpreadsheet_(category, rec.code, rec.name, rowValues);

    // Cập nhật sheet DS TB
    const updates = {};
    const isMaint = /bảo dưỡng|bảo trì|bao duong|bao tri/i.test(rec.type || '') && !!end;
    if (isMaint && (end || start)) updates.lastMaint = end || start;
    if (rec.statusAfter) updates.status = rec.statusAfter;
    if (Object.keys(updates).length) updateDeviceRow_(rec.code, updates);
    return {
      ok: true,
      history: readHistory_(),
      historyFiles: readHistoryFilesMap_(),
      categoryFile: catFile
    };
  } finally {
    lock.releaseLock();
  }
}

/** Lưu sơ đồ mặt bằng (chỉ admin) */
function apiSaveLayout(token, layoutJson) {
  const user = requireUser_(token);
  if (user.role !== 'admin') throw new Error('Chỉ quản trị viên được chỉnh sửa sơ đồ.');
  JSON.parse(layoutJson); // kiểm tra hợp lệ
  const sh = getLayoutSheet_();
  sh.clearContents();
  const chunks = [];
  for (let i = 0; i < layoutJson.length; i += 40000) chunks.push([layoutJson.substr(i, 40000)]);
  sh.getRange(1, 1).setValue('LAYOUT_JSON (không chỉnh sửa tay) – cập nhật ' + new Date().toLocaleString('vi-VN') + ' bởi ' + user.email);
  sh.getRange(2, 1, chunks.length, 1).setValues(chunks);
  return true;
}

function ensureUserExtraCols_(sh) {
  if (sh.getLastColumn() < 6 || !String(sh.getRange(1, 6).getValue() || '').trim()) {
    sh.getRange(1, 6).setValue('Bộ phận').setFontWeight('bold').setBackground('#dbeafe');
  }
  if (sh.getLastColumn() < 7 || !String(sh.getRange(1, 7).getValue() || '').trim()) {
    sh.getRange(1, 7).setValue('Chức vụ').setFontWeight('bold').setBackground('#dbeafe');
  }
  if (sh.getLastColumn() < 8 || !String(sh.getRange(1, 8).getValue() || '').trim()) {
    sh.getRange(1, 8).setValue('Đổi MK lần đầu').setFontWeight('bold').setBackground('#dbeafe');
  }
}

/** Quản lý danh sách người dùng và phân quyền trực tiếp trên App (chỉ Admin) */
function apiGetUsers(token) {
  const user = requireUser_(token);
  if (user.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được xem danh sách phân quyền.');
  const sh = getUsersSheet_();
  ensureUserExtraCols_(sh);
  const values = sh.getDataRange().getValues();
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (!row[0]) continue;
    out.push({
      email: String(row[0]).trim().toLowerCase(),
      name: String(row[2] || '').trim(),
      role: normRole_(row[3]),
      active: String(row[4]).toUpperCase() !== 'FALSE' && row[4] !== false,
      department: String(row[5] || '').trim(),
      position: String(row[6] || '').trim(),
      mustChangePw: row[7] === true || String(row[7] || '').toUpperCase() === 'TRUE'
    });
  }
  return out;
}

function apiSaveUser(token, u) {
  const admin = requireUser_(token);
  if (admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được phân quyền người dùng.');
  const email = String(u && u.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') < 1) throw new Error('Địa chỉ Email không hợp lệ.');
  const name = String(u.name || email.split('@')[0]).trim();
  const role = normRole_(u.role);
  const active = u.active !== false && String(u.active).toUpperCase() !== 'FALSE';
  const department = String(u.department || '').trim();
  const position = String(u.position || '').trim();
  const pw = String(u.password || '').trim();

  const sh = getUsersSheet_();
  ensureUserExtraCols_(sh);
  const values = sh.getDataRange().getValues();
  const cache = CacheService.getScriptCache();
  cache.remove('ucheck_' + email);

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim().toLowerCase() === email) {
      sh.getRange(r + 1, 3).setValue(name);
      sh.getRange(r + 1, 4).setValue(role);
      sh.getRange(r + 1, 5).setValue(active);
      sh.getRange(r + 1, 6).setValue(department);
      sh.getRange(r + 1, 7).setValue(position);
      if (pw) {
        sh.getRange(r + 1, 2).setValue(hashPassword_(pw));
        if (email !== admin.email) sh.getRange(r + 1, 8).setValue(true); // Gợi ý đổi MK khi đăng nhập lại
      }
      return apiGetUsers(token);
    }
  }
  if (!pw) throw new Error('Vui lòng đặt mật khẩu cho tài khoản mới.');
  sh.appendRow([email, hashPassword_(pw), name, role, active, department, position, true]);
  return apiGetUsers(token);
}

function apiDeleteUser(token, email) {
  const admin = requireUser_(token);
  if (admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được xoá người dùng.');
  email = String(email || '').trim().toLowerCase();
  if (email === admin.email) throw new Error('Không thể tự xoá tài khoản Quản trị đang đăng nhập.');
  const sh = getUsersSheet_();
  const values = sh.getDataRange().getValues();
  CacheService.getScriptCache().remove('ucheck_' + email);
  for (let r = values.length - 1; r >= 1; r--) {
    if (String(values[r][0]).trim().toLowerCase() === email) {
      sh.deleteRow(r + 1);
      break;
    }
  }
  return apiGetUsers(token);
}

/* ------------------------------------------------------------------------ */
/*  HELPERS                                                                  */
/* ------------------------------------------------------------------------ */
function getTokenSecret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('API_SECRET');
  if (!s) {
    s = 'BG-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('API_SECRET', s);
  }
  return s;
}

function signToken_(user) {
  const payload = {
    email: user.email,
    name: user.name,
    role: user.role,
    exp: Date.now() + 7 * 86400 * 1000 // 7 ngày
  };
  const b64 = Utilities.base64EncodeWebSafe(JSON.stringify(payload)).replace(/=+$/, '');
  const sig = Utilities.computeHmacSha256Signature(b64, getTokenSecret_())
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  return 'gas1.' + b64 + '.' + sig;
}

function requireUser_(token) {
  if (!token) throw new Error('SESSION_EXPIRED');
  const cache = CacheService.getScriptCache();
  // Tương thích token kiểu cũ trong cache
  const cached = cache.get('sess_' + token);
  if (cached) {
    cache.put('sess_' + token, cached, CONFIG.SESSION_HOURS * 3600);
    return JSON.parse(cached);
  }
  // Xác thực token đã ký HMAC (gas1.<b64>.<sig>)
  const parts = String(token).split('.');
  if (parts.length !== 3 || parts[0] !== 'gas1') throw new Error('SESSION_EXPIRED');
  const expectedSig = Utilities.computeHmacSha256Signature(parts[1], getTokenSecret_())
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  if (parts[2] !== expectedSig) throw new Error('SESSION_EXPIRED');
  const payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[1])).getDataAsString('UTF-8'));
  if (!payload || !payload.email || Date.now() > payload.exp) throw new Error('SESSION_EXPIRED');

  // Kiểm tra trạng thái tài khoản mới nhất từ USERS sheet (cache 60s để vừa nhanh vừa kịp thời khi thu hồi quyền)
  const uCacheKey = 'ucheck_' + payload.email;
  const uCached = cache.get(uCacheKey);
  if (uCached) {
    const uObj = JSON.parse(uCached);
    if (!uObj.active) throw new Error('SESSION_EXPIRED');
    return uObj.user;
  }
  const sh = getUsersSheet_();
  const values = sh.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim().toLowerCase() === payload.email) {
      const active = String(values[r][4]).toUpperCase() !== 'FALSE' && values[r][4] !== false;
      const u = {
        email: payload.email,
        name: String(values[r][2] || payload.email),
        role: normRole_(values[r][3]),
        department: String(values[r][5] || '').trim(),
        position: String(values[r][6] || '').trim(),
        mustChangePw: values[r][7] === true || String(values[r][7] || '').toUpperCase() === 'TRUE'
      };
      cache.put(uCacheKey, JSON.stringify({ active: active, user: u }), 60);
      if (!active) throw new Error('SESSION_EXPIRED');
      return u;
    }
  }
  throw new Error('SESSION_EXPIRED');
}

function normRole_(v) {
  v = normText_(v);
  if (v === 'admin' || v === 'quan tri' || v === 'quan tri vien') return 'admin';
  if (v === 'lead_tech' || v === 'truong phong' || v === 'truong phong ky thuat' || v === 'tpkt' || v === 'tp ky thuat') return 'lead_tech';
  if (v === 'pkt_tech' || v === 'nv ky thuat pkt' || v === 'ky thuat pkt' || v === 'pkt') return 'pkt_tech';
  if (v === 'editor' || v === 'sua' || v === 'nhap lieu' || v === 'ky thuat' || v === 'nv ky thuat' || v === 'nv ky thuat xi nghiep') return 'editor';
  return 'viewer';
}

function detectHeaderRowIndex_(vals) {
  const limit = Math.min(vals.length, 10);
  const kw = ['stt', 'tt', 'ma phieu', 'ten vat tu', 'ma thiet bi', 'quy cach', 'don vi', 'so luong', 'tinh trang', 'hang muc', 'ngay de nghi', 'ngay tiep nhan'];
  let bestIdx = -1;
  let bestScore = 0;
  for (let r = 0; r < limit; r++) {
    let nonEmpty = 0;
    let hits = 0;
    for (let c = 0; c < vals[r].length; c++) {
      const t = normText_(vals[r][c]);
      if (!t) continue;
      nonEmpty++;
      for (let k = 0; k < kw.length; k++) {
        if (t === kw[k] || (kw[k].length >= 4 && t.indexOf(kw[k]) >= 0)) { hits++; break; }
      }
    }
    if (nonEmpty >= 3 && hits > bestScore) {
      bestScore = hits;
      bestIdx = r;
    }
  }
  if (bestIdx >= 0) return bestIdx;
  for (let r = 0; r < limit; r++) {
    let nonEmpty = 0;
    for (let c = 0; c < vals[r].length; c++) if (String(vals[r][c] || '').trim()) nonEmpty++;
    if (nonEmpty >= 3) return r;
  }
  return 0;
}

function getHeaderRowNum_(sh) {
  const lastR = Math.min(sh.getLastRow(), 10);
  const lastC = Math.max(1, Math.min(sh.getLastColumn(), 25));
  if (lastR < 1) return 1;
  const vals = sh.getRange(1, 1, lastR, lastC).getDisplayValues();
  return detectHeaderRowIndex_(vals) + 1;
}

function readTableWithRows_(sh) {
  if (!sh) return { headers: [], rows: [], rowNums: [] };
  const lastR = Math.min(sh.getLastRow(), 500);
  const lastC = Math.min(sh.getLastColumn(), 25);
  if (lastR < 1 || lastC < 1) return { headers: [], rows: [], rowNums: [] };
  const vals = sh.getRange(1, 1, lastR, lastC).getDisplayValues();
  const hdrIdx = detectHeaderRowIndex_(vals);
  const headers = vals[hdrIdx].map(function (h, i) {
    return String(h || '').trim() || ('Cột ' + String.fromCharCode(65 + i));
  });
  const rows = [];
  const rowNums = [];
  for (let r = hdrIdx + 1; r < vals.length; r++) {
    if (vals[r].some(function (v) { return String(v || '').trim() !== ''; })) {
      rows.push(vals[r]);
      rowNums.push(r + 1); // 1-based row number trên Google Sheet
    }
  }
  return { headers: headers, rows: rows, rowNums: rowNums };
}

function readTechStaff_() {
  const sh = getUsersSheet_();
  const vals = sh.getDataRange().getDisplayValues();
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const active = String(vals[r][4]).toUpperCase() !== 'FALSE';
    const role = normRole_(vals[r][3]);
    if (active && (role === 'editor' || role === 'pkt_tech' || role === 'lead_tech' || role === 'admin')) {
      const name = String(vals[r][2] || vals[r][0] || '').trim();
      if (name && out.indexOf(name) < 0) out.push(name);
    }
  }
  return out;
}

function getHeaderMap_(sh) {
  const lastC = Math.max(1, Math.min(sh.getLastColumn(), 25));
  const hdrRow = getHeaderRowNum_(sh);
  return sh.getRange(hdrRow, 1, 1, lastC).getDisplayValues()[0].map(normText_);
}

function findColIdx_(headersNorm, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const k = headersNorm.indexOf(aliases[i]);
    if (k >= 0) return k;
  }
  for (let i = 0; i < aliases.length; i++) {
    if (aliases[i].length < 5) continue;
    for (let j = 0; j < headersNorm.length; j++) {
      if (headersNorm[j].indexOf(aliases[i]) >= 0) return j;
    }
  }
  return -1;
}

function ensureHeaderColumn_(sh, aliases, title) {
  const hdrRow = getHeaderRowNum_(sh);
  const map = getHeaderMap_(sh);
  if (findColIdx_(map, aliases) >= 0) return;
  let lastNonEmptyCol = 0;
  for (let i = map.length - 1; i >= 0; i--) {
    if (map[i]) { lastNonEmptyCol = i + 1; break; }
  }
  const newCol = lastNonEmptyCol + 1;
  const cell = sh.getRange(hdrRow, newCol);
  cell.setValue(title).setFontWeight('bold').setBackground('#dbeafe');
}

function findNextDataRow_(sh, keyCols) {
  const lastR = Math.min(sh.getLastRow(), 500);
  const lastC = Math.max(1, Math.min(sh.getLastColumn(), 15));
  const hdrRow = getHeaderRowNum_(sh);
  if (lastR <= hdrRow) return hdrRow + 1;
  const vals = sh.getRange(1, 1, lastR, lastC).getDisplayValues();
  let lastData = hdrRow;
  for (let r = hdrRow; r < vals.length; r++) {
    const has = keyCols.some(function (c) { return c < vals[r].length && String(vals[r][c] || '').trim() !== ''; });
    if (has) lastData = r + 1;
  }
  return lastData + 1;
}

function getNextSequentialNumber_(sh, colIdx) {
  const lastR = Math.min(sh.getLastRow(), 500);
  const hdrRow = getHeaderRowNum_(sh);
  if (lastR <= hdrRow) return 1;
  const vals = sh.getRange(hdrRow + 1, colIdx + 1, lastR - hdrRow, 1).getValues();
  let maxN = 0;
  for (let i = 0; i < vals.length; i++) {
    const n = Number(vals[i][0]);
    if (!isNaN(n) && n > maxN) maxN = n;
  }
  return maxN + 1;
}

function setCell_(sh, rowNum, colIdx, val) {
  if (colIdx < 0) return;
  sh.getRange(rowNum, colIdx + 1).setValue(val);
}

function setDateCell_(sh, rowNum, colIdx, val) {
  if (colIdx < 0) return;
  const cell = sh.getRange(rowNum, colIdx + 1);
  if (!val) { cell.setValue(''); return; }
  const d = parseDate_(val);
  if (d) cell.setValue(d).setNumberFormat('dd/MM/yyyy');
  else cell.setValue(String(val));
}

function hashPassword_(pw) {
  const salt = Utilities.getUuid().slice(0, 8);
  return 'sha256:' + salt + ':' + sha256Hex_(salt + pw);
}

function checkPassword_(pw, stored) {
  if (!stored) return false;
  if (stored.indexOf('sha256:') === 0) {
    const parts = stored.split(':');
    return parts.length === 3 && sha256Hex_(parts[1] + pw) === parts[2];
  }
  return stored === pw;
}

function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function getUsersSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('USERS_SHEET_ID');
  if (!id) throw new Error('Chưa cài đặt danh sách người dùng. Hãy chạy hàm setupApp() trong Apps Script.');
  return SpreadsheetApp.openById(id).getSheets()[0];
}

function getHistorySheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.DEVICE_SHEET_ID);
  let sh = ss.getSheetByName(CONFIG.HISTORY_TAB);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.HISTORY_TAB);
    sh.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]).setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getLayoutSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.DEVICE_SHEET_ID);
  let sh = ss.getSheetByName(CONFIG.LAYOUT_TAB);
  if (!sh) { sh = ss.insertSheet(CONFIG.LAYOUT_TAB); sh.hideSheet(); }
  return sh;
}

function readHistory_() {
  const sh = getHistorySheet_();
  const values = sh.getDataRange().getDisplayValues();
  if (!values.length) return [];
  const hasCat = values[0].length >= 14;
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const v = values[r];
    if (!v[1]) continue;
    if (hasCat) {
      out.push({
        loggedAt: v[0], code: v[1], name: v[2], category: v[3], type: v[4], startDate: v[5], endDate: v[6],
        content: v[7], parts: v[8], performer: v[9], statusAfter: v[10], cost: v[11], note: v[12], by: v[13]
      });
    } else {
      out.push({
        loggedAt: v[0], code: v[1], name: v[2], category: detectDeviceCategory_(v[1], v[2]), type: v[3], startDate: v[4], endDate: v[5],
        content: v[6], parts: v[7], performer: v[8], statusAfter: v[9], cost: v[10], note: v[11], by: v[12]
      });
    }
  }
  return out;
}

/** Phân loại thiết bị theo nhóm để lưu vào file Google Sheet / Excel riêng */
function detectDeviceCategory_(code, name) {
  const c = normText_(code).toUpperCase().replace(/\s+/g, '');
  const n = normText_(name);
  if (/^B-CA/.test(c) || n.indexOf('bom cao ap') >= 0) return 'Bơm cao áp';
  if (/^B-/.test(c) || n.indexOf('bom ') >= 0) return 'Hệ thống Bơm';
  if (/^BT-/.test(c) || n.indexOf('bang tai') >= 0) return 'Băng tải';
  if (/^TĐ-|^TD-|^BTĐ|^BTD/.test(c) || n.indexOf('dong goi') >= 0 || n.indexOf('dan tui') >= 0 || n.indexOf('ban tu dong') >= 0) return 'Máy đóng gói';
  if (/^HL\d/.test(c) || n.indexOf('thung quay') >= 0) return 'Thùng quay';
  if (/^BK-/.test(c) || n.indexOf('khuay') >= 0 || /^MN-/.test(c) || n.indexOf('nghien') >= 0) return 'Máy khuấy & Nghiền';
  if (/^QH/.test(c) || n.indexOf('quat') >= 0) return 'Hệ thống Quạt';
  if (/^PL-/.test(c) || n.indexOf('palang') >= 0 || n.indexOf('toi') >= 0) return 'Palang & Thiết bị nâng';
  if (/^SANG/.test(c) || n.indexOf('sang rung') >= 0) return 'Sàng rung';
  return 'Thiết bị phụ trợ & Nhiệt';
}

function readHistoryFilesMap_() {
  const raw = PropertiesService.getScriptProperties().getProperty('CATEGORY_HISTORY_FILES');
  if (!raw) return {};
  try { return JSON.parse(raw); } catch (e) { return {}; }
}

/** Tự động tạo hoặc mở file Google Sheet riêng cho từng loại thiết bị (kèm sheet riêng của từng mã máy) */
function appendToCategorySpreadsheet_(category, code, name, rowValues) {
  const props = PropertiesService.getScriptProperties();
  const map = readHistoryFilesMap_();
  let folderId = props.getProperty('HISTORY_FOLDER_ID');
  let folder = null;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (e) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder('LỊCH SỬ BẢO TRÌ - SỬA CHỮA THEO LOẠI THIẾT BỊ (XƯỞNG BỘT GIẶT)');
    props.setProperty('HISTORY_FOLDER_ID', folder.getId());
  }

  let ss = null;
  if (map[category] && map[category].id) {
    try { ss = SpreadsheetApp.openById(map[category].id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Lịch sử SC-BD – Nhóm: ' + category);
    try {
      const file = DriveApp.getFileById(ss.getId());
      folder.addFile(file);
      DriveApp.getRootFolder().removeFile(file);
    } catch (e) {}
    const mainSh = ss.getSheets()[0];
    mainSh.setName('TỔNG HỢP');
    mainSh.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]).setFontWeight('bold').setBackground('#dbeafe');
    mainSh.setFrozenRows(1);
    map[category] = { id: ss.getId(), url: ss.getUrl(), category: category, folderUrl: folder.getUrl() };
    props.setProperty('CATEGORY_HISTORY_FILES', JSON.stringify(map));
  }

  // 1. Ghi vào sheet TỔNG HỢP của loại thiết bị
  let sumSh = ss.getSheetByName('TỔNG HỢP') || ss.getSheets()[0];
  sumSh.appendRow(rowValues);
  const lastSum = sumSh.getLastRow();
  sumSh.getRange(lastSum, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sumSh.getRange(lastSum, 6, 1, 2).setNumberFormat('dd/MM/yyyy');

  // 2. Ghi vào tab riêng của Mã thiết bị đó (VD: "B-CA-B - Bơm Cao áp B")
  const tabName = String(code || 'TB').replace(/[:\\/?*\[\]]/g, '-').slice(0, 30);
  let devSh = ss.getSheetByName(tabName);
  if (!devSh) {
    devSh = ss.insertSheet(tabName);
    devSh.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]).setFontWeight('bold').setBackground('#dcfce7');
    devSh.setFrozenRows(1);
  }
  devSh.appendRow(rowValues);
  const lastDev = devSh.getLastRow();
  devSh.getRange(lastDev, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  devSh.getRange(lastDev, 6, 1, 2).setNumberFormat('dd/MM/yyyy');

  return map[category];
}

function readLayout_() {
  const sh = getLayoutSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const json = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return r[0]; }).join('');
  return json || null;
}

function normText_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

function updateDeviceRow_(code, updates) {
  const sh = SpreadsheetApp.openById(CONFIG.DEVICE_SHEET_ID).getSheetByName(CONFIG.DEVICE_TAB);
  const data = sh.getDataRange().getDisplayValues();
  const headers = data[0].map(normText_);
  const col = function (names) {
    for (let i = 0; i < names.length; i++) { const k = headers.indexOf(names[i]); if (k >= 0) return k; }
    return -1;
  };
  const cCode = col(['ma thiet bi', 'ma tb']);
  const cStatus = col(['trang thai', 'tinh trang']);
  const cLast = col(['bao tri gan nhat', 'ngay bao tri gan nhat']);
  if (cCode < 0) return;
  const target = normText_(code).replace(/[^a-z0-9]/g, '');
  for (let r = 1; r < data.length; r++) {
    if (normText_(data[r][cCode]).replace(/[^a-z0-9]/g, '') !== target) continue;
    if (updates.lastMaint && cLast >= 0) {
      sh.getRange(r + 1, cLast + 1).setValue(updates.lastMaint).setNumberFormat('dd/MM/yyyy');
    }
    if (updates.status && cStatus >= 0) sh.getRange(r + 1, cStatus + 1).setValue(updates.status);
    return;
  }
}

function parseDate_(s) {
  if (!s) return null;
  if (s instanceof Date) return s;
  let m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = String(s).match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) return new Date(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[2] - 1, +m[1]);
  return null;
}

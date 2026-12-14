const crypto = require('crypto');
let XLSX = null;
try { XLSX = require('xlsx'); } catch (e) {}

const DEVICE_SHEET_ID = process.env.DEVICE_SHEET_ID || '11TVWCJnwC1T1VlYnH9qzL8ZxwCgmY4BTySEoPnzRHZk';
const REQUEST_SHEET_ID = process.env.REQUEST_SHEET_ID || '1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI';
const APPS_SCRIPT_URL = (process.env.APPS_SCRIPT_URL || '').trim();
const APPS_SCRIPT_SECRET = (process.env.APPS_SCRIPT_SECRET || '').trim();
const TOKEN_SECRET = process.env.TOKEN_SECRET || 'xnpbhc-bg-default-secret-change-in-vercel';

const DEFAULT_USERS = [
  { email: 'minhtu104000@gmail.com', password: '281048', name: 'Minh Tú (Quản trị)', role: 'admin', active: true },
  { email: 'kythuat@congty.com', password: '123456', name: 'Phụ trách Kỹ thuật (Cập nhật)', role: 'editor', active: true },
  { email: 'xem@congty.com', password: '123456', name: 'Nhân sự Theo dõi (Chỉ xem)', role: 'viewer', active: true }
];

function getFallbackUsers() {
  if (process.env.APP_USERS_JSON) {
    try {
      const arr = JSON.parse(process.env.APP_USERS_JSON);
      if (Array.isArray(arr) && arr.length) return arr;
    } catch (e) {}
  }
  return DEFAULT_USERS;
}

function signToken(user) {
  const payload = {
    email: user.email,
    name: user.name,
    role: user.role,
    exp: Date.now() + 7 * 86400 * 1000
  };
  const b64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const sig = crypto.createHmac('sha256', TOKEN_SECRET).update(b64).digest('hex');
  return 'vcl1.' + b64 + '.' + sig;
}

function verifyToken(token) {
  if (!token) throw new Error('SESSION_EXPIRED');
  const parts = String(token).split('.');
  if (parts.length !== 3 || parts[0] !== 'vcl1') throw new Error('SESSION_EXPIRED');
  const expected = crypto.createHmac('sha256', TOKEN_SECRET).update(parts[1]).digest('hex');
  if (parts[2] !== expected) throw new Error('SESSION_EXPIRED');
  const payload = JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8'));
  if (!payload || !payload.email || Date.now() > payload.exp) throw new Error('SESSION_EXPIRED');
  const u = getFallbackUsers().find(x => x.email.toLowerCase() === payload.email.toLowerCase() && x.active !== false);
  if (!u) throw new Error('SESSION_EXPIRED');
  return { email: u.email.toLowerCase(), name: u.name, role: u.role };
}

async function callAppsScript(action, args) {
  const res = await fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ secret: APPS_SCRIPT_SECRET, action, args }),
    redirect: 'follow'
  });
  const text = await res.text();
  let json;
  try {
    json = JSON.parse(text);
  } catch (e) {
    throw new Error('Phản hồi từ Google Apps Script không hợp lệ (HTTP ' + res.status + '). Hãy kiểm tra lại APPS_SCRIPT_URL và quyền triển khai "Anyone".');
  }
  if (json.error) throw new Error(json.error);
  return json.result;
}

async function fetchSheetGviz(sheetId, tabName) {
  const url = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:json&headers=1&sheet=${encodeURIComponent(tabName)}`;
  const res = await fetch(url);
  if (!res.ok) throw new Error(`Không đọc được sheet "${tabName}" (HTTP ${res.status})`);
  return res.text();
}

async function readBody(req) {
  if (req.body !== undefined) {
    return typeof req.body === 'string' ? JSON.parse(req.body || '[]') : req.body;
  }
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString('utf8');
  return raw ? JSON.parse(raw) : [];
}

const HISTORY_HEADERS = [
  'Thời điểm ghi', 'Mã thiết bị', 'Tên thiết bị', 'Nhóm / Loại thiết bị', 'Loại công việc', 'Ngày bắt đầu',
  'Ngày hoàn thành', 'Nội dung thực hiện', 'Vật tư thay thế', 'Người/Bộ phận thực hiện',
  'Trạng thái sau', 'Chi phí (VNĐ)', 'Ghi chú', 'Người ghi'
];

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method === 'OPTIONS') {
    res.statusCode = 204;
    res.end();
    return;
  }

  const action = (req.query && req.query.action) || new URL(req.url, 'http://localhost').pathname.split('/').pop();

  try {
    const body = await readBody(req);

    // Xuất file Excel .xlsx nhiều sheet (TỔNG HỢP + từng mã thiết bị)
    if (action === 'exportExcel') {
      if (!XLSX) throw new Error('Thiếu thư viện xuất Excel (xlsx).');
      const { category, records } = body || {};
      const wb = XLSX.utils.book_new();
      const rows = (records || []).map(h => [
        h.loggedAt || '', h.code || '', h.name || '', h.category || category || '', h.type || '',
        h.startDate || '', h.endDate || '', h.content || '', h.parts || '', h.performer || '',
        h.statusAfter || '', h.cost ? Number(h.cost) : '', h.note || '', h.by || ''
      ]);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([HISTORY_HEADERS, ...rows]), 'TỔNG HỢP');
      const byCode = {};
      rows.forEach(r => {
        const c = String(r[1] || 'TB').replace(/[:\\/?*\[\]]/g, '-').slice(0, 30);
        if (!byCode[c]) byCode[c] = [];
        byCode[c].push(r);
      });
      Object.entries(byCode).forEach(([c, list]) => {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([HISTORY_HEADERS, ...list]), c);
      });
      const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
      const safe = String(category || 'Thiet_bi').replace(/[\\/:*?"<>|]/g, '-');
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent('Lich_su_' + safe + '.xlsx')}`);
      res.statusCode = 200;
      res.end(buf);
      return;
    }

    const args = Array.isArray(body) ? body : [];

    // CHẾ ĐỘ 1: Đã kết nối Google Apps Script Bridge -> đọc & ghi trực tiếp 2 chiều vào Google Sheets & Google Drive
    if (APPS_SCRIPT_URL) {
      const result = await callAppsScript(action, args);
      if (action === 'apiGetData' && result && typeof result === 'object') {
        result.mode = 'vercel-cloud';
        result.cloudConnected = true;
      }
      res.statusCode = 200;
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.end(JSON.stringify({ result }));
      return;
    }

    // CHẾ ĐỘ 2: Chạy trực tiếp trên Vercel (chưa gắn APPS_SCRIPT_URL) -> vẫn xem & theo dõi LIVE 100% từ Google Sheets
    let result = null;
    if (action === 'apiLogin') {
      const [email, password] = args;
      const u = getFallbackUsers().find(x => x.email.toLowerCase() === String(email || '').trim().toLowerCase());
      if (!u || u.password !== String(password || '')) {
        throw new Error('Email không có quyền truy cập hoặc mật khẩu không đúng.');
      }
      if (u.active === false) throw new Error('Tài khoản đã bị vô hiệu hoá.');
      const user = { email: u.email.toLowerCase(), name: u.name, role: u.role };
      result = { token: signToken(user), user };
    } else if (action === 'apiMe') {
      result = verifyToken(args[0]);
    } else if (action === 'apiLogout') {
      result = true;
    } else if (action === 'apiGetData') {
      const user = verifyToken(args[0]);
      const [devices, requests, materials, repairs] = await Promise.all([
        fetchSheetGviz(DEVICE_SHEET_ID, 'DS TB'),
        fetchSheetGviz(REQUEST_SHEET_ID, 'Theo dõi đề xuất'),
        fetchSheetGviz(REQUEST_SHEET_ID, 'Theo dõi vật tư đề nghị'),
        fetchSheetGviz(REQUEST_SHEET_ID, 'Theo dõi SC-BD')
      ]);
      result = {
        user,
        mode: 'vercel-readonly',
        cloudConnected: false,
        writesSheet: false,
        serverTime: new Date().toISOString(),
        devices,
        requests,
        materials,
        repairs,
        history: [],
        historyFiles: {},
        layout: null,
        links: {
          devices: `https://docs.google.com/spreadsheets/d/${DEVICE_SHEET_ID}/edit`,
          requests: `https://docs.google.com/spreadsheets/d/${REQUEST_SHEET_ID}/edit`
        },
        errors: {}
      };
    } else if (action === 'apiGetUsers') {
      const admin = verifyToken(args[0]);
      if (admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được xem danh sách phân quyền.');
      result = getFallbackUsers().map(u => ({ email: u.email, name: u.name, role: u.role, active: u.active !== false }));
    } else if (['apiAddHistory', 'apiSaveLayout', 'apiSaveUser', 'apiDeleteUser', 'apiChangePassword', 'apiSaveRequest', 'apiSaveMaterial', 'apiSaveRepair'].includes(action)) {
      throw new Error('Web App chưa nối Cầu nối ghi Google Sheets (APPS_SCRIPT_URL). Hãy hoàn tất Bước 3 trong file HUONG_DAN_DEPLOY_WEB.md (mất 2 phút) để lưu dữ liệu vĩnh viễn lên Google Sheets & Google Drive.');
    } else {
      throw new Error('Không hỗ trợ API: ' + action);
    }

    res.statusCode = 200;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ result }));
  } catch (err) {
    res.statusCode = 200;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ error: err && err.message ? err.message : String(err) }));
  }
};

const http = require('http');
const fs = require('fs');
const path = require('path');
const https = require('https');
let XLSX = null;
try { XLSX = require('xlsx'); } catch (e) {}

const PORT = 3000;
const DIR = __dirname;
const APPS_SCRIPT_DIR = path.join(DIR, 'apps-script');
const HISTORY_DIR = path.join(DIR, 'Lịch sử thiết bị');
if (!fs.existsSync(HISTORY_DIR)) {
  try { fs.mkdirSync(HISTORY_DIR, { recursive: true }); } catch (e) {}
}

// Danh sách người dùng mặc định khi khởi tạo lần đầu
const DEFAULT_USERS = [
  { email: 'minhtu104000@gmail.com', password: '281048', name: 'Minh Tú (Quản trị)', role: 'admin', active: true },
  { email: 'kythuat@congty.com', password: '123456', name: 'Phụ trách Kỹ thuật (Cập nhật)', role: 'editor', active: true },
  { email: 'xem@congty.com', password: '123456', name: 'Nhân sự Theo dõi (Chỉ xem)', role: 'viewer', active: true }
];

// File lưu trữ cục bộ cho Lịch sử, Sơ đồ và Phân quyền người dùng
const LOCAL_STORE_FILE = path.join(DIR, 'local_store.json');
let localStore = { history: [], layout: null, historyFiles: {}, users: DEFAULT_USERS };
if (fs.existsSync(LOCAL_STORE_FILE)) {
  try {
    const parsed = JSON.parse(fs.readFileSync(LOCAL_STORE_FILE, 'utf8'));
    localStore = Object.assign({ history: [], layout: null, historyFiles: {}, users: DEFAULT_USERS }, parsed);
    if (!Array.isArray(localStore.users) || !localStore.users.length) localStore.users = DEFAULT_USERS;
  } catch(e){}
}
function saveLocalStore() {
  fs.writeFileSync(LOCAL_STORE_FILE, JSON.stringify(localStore, null, 2), 'utf8');
}
function getUsersList() {
  return localStore.users || DEFAULT_USERS;
}

function normText(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

function detectDeviceCategory(code, name) {
  const c = normText(code).toUpperCase().replace(/\s+/g, '');
  const n = normText(name);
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

const HISTORY_HEADERS = [
  'Thời điểm ghi', 'Mã thiết bị', 'Tên thiết bị', 'Nhóm / Loại thiết bị', 'Loại công việc', 'Ngày bắt đầu',
  'Ngày hoàn thành', 'Nội dung thực hiện', 'Vật tư thay thế', 'Người/Bộ phận thực hiện',
  'Trạng thái sau', 'Chi phí (VNĐ)', 'Ghi chú', 'Người ghi'
];

function appendToLocalExcel(category, item) {
  const safeName = category.replace(/[\\/:*?"<>|]/g, '-');
  const fileName = `Lich_su_${safeName}.xlsx`;
  const filePath = path.join(HISTORY_DIR, fileName);
  const row = [
    item.loggedAt, item.code, item.name, category, item.type, item.startDate,
    item.endDate, item.content, item.parts, item.performer, item.statusAfter,
    item.cost ? Number(item.cost) : '', item.note, item.by
  ];

  if (XLSX) {
    let wb;
    if (fs.existsSync(filePath)) {
      try { wb = XLSX.readFile(filePath); } catch (e) { wb = XLSX.utils.book_new(); }
    } else {
      wb = XLSX.utils.book_new();
    }

    // 1. Sheet TỔNG HỢP của nhóm thiết bị
    let sumRows = [HISTORY_HEADERS];
    if (wb.Sheets['TỔNG HỢP']) {
      sumRows = XLSX.utils.sheet_to_json(wb.Sheets['TỔNG HỢP'], { header: 1, defval: '' });
      if (!sumRows.length) sumRows = [HISTORY_HEADERS];
    }
    sumRows.push(row);
    const sumWs = XLSX.utils.aoa_to_sheet(sumRows);
    wb.Sheets['TỔNG HỢP'] = sumWs;
    if (!wb.SheetNames.includes('TỔNG HỢP')) wb.SheetNames.unshift('TỔNG HỢP');

    // 2. Sheet riêng cho từng Mã thiết bị
    const devSheetName = String(item.code || 'TB').replace(/[:\\/?*\[\]]/g, '-').slice(0, 30);
    let devRows = [HISTORY_HEADERS];
    if (wb.Sheets[devSheetName]) {
      devRows = XLSX.utils.sheet_to_json(wb.Sheets[devSheetName], { header: 1, defval: '' });
      if (!devRows.length) devRows = [HISTORY_HEADERS];
    }
    devRows.push(row);
    const devWs = XLSX.utils.aoa_to_sheet(devRows);
    wb.Sheets[devSheetName] = devWs;
    if (!wb.SheetNames.includes(devSheetName)) wb.SheetNames.push(devSheetName);

    XLSX.writeFile(wb, filePath);
  } else {
    // Fallback CSV nếu không có thư viện xlsx
    const csvPath = path.join(HISTORY_DIR, `Lich_su_${safeName}.csv`);
    const exists = fs.existsSync(csvPath);
    const line = (exists ? '' : '\ufeff' + HISTORY_HEADERS.map(v => `"${v}"`).join(',') + '\r\n') +
      row.map(v => `"${String(v == null ? '' : v).replace(/"/g, '""')}"`).join(',') + '\r\n';
    fs.appendFileSync(csvPath, line, 'utf8');
  }

  const info = {
    category,
    fileName,
    filePath,
    url: '/history-files/' + encodeURIComponent(fileName),
    folderPath: HISTORY_DIR
  };
  localStore.historyFiles = localStore.historyFiles || {};
  localStore.historyFiles[category] = info;
  return info;
}

// Fetch helper
function fetchUrl(url) {
  return new Promise((resolve, reject) => {
    https.get(url, (res) => {
      let data = '';
      res.on('data', chunk => data += chunk);
      res.on('end', () => resolve(data));
    }).on('error', reject);
  });
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);

  if (url.pathname === '/' || url.pathname === '/index.html') {
    // Ghép template HTML giả lập Google Apps Script
    let html = fs.readFileSync(path.join(APPS_SCRIPT_DIR, 'Index.html'), 'utf8');
    const styles = fs.readFileSync(path.join(APPS_SCRIPT_DIR, 'Styles.html'), 'utf8');
    const jsCore = fs.readFileSync(path.join(APPS_SCRIPT_DIR, 'JsCore.html'), 'utf8');
    const jsLayout = fs.readFileSync(path.join(APPS_SCRIPT_DIR, 'JsLayout.html'), 'utf8');
    const jsViews = fs.readFileSync(path.join(APPS_SCRIPT_DIR, 'JsViews.html'), 'utf8');

    html = html.replace("<?!= include('Styles'); ?>", () => styles);
    html = html.replace("<?!= include('JsCore'); ?>", () => jsCore);
    html = html.replace("<?!= include('JsLayout'); ?>", () => jsLayout);
    html = html.replace("<?!= include('JsViews'); ?>", () => jsViews);

    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end(html);
    return;
  }

  if (url.pathname === '/manifest.json' || url.pathname === '/icon.svg') {
    const fpath = path.join(DIR, 'public', path.basename(url.pathname));
    if (fs.existsSync(fpath)) {
      res.writeHead(200, { 'Content-Type': url.pathname.endsWith('.svg') ? 'image/svg+xml' : 'application/manifest+json; charset=utf-8' });
      fs.createReadStream(fpath).pipe(res);
      return;
    }
  }

  // Cho phép tải trực tiếp file Excel lịch sử của từng loại thiết bị
  if (url.pathname.startsWith('/history-files/')) {
    const fname = path.basename(decodeURIComponent(url.pathname.replace('/history-files/', '')));
    const fpath = path.join(HISTORY_DIR, fname);
    if (fs.existsSync(fpath)) {
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(fname)}`
      });
      fs.createReadStream(fpath).pipe(res);
      return;
    }
    res.writeHead(404);
    res.end('File not found');
    return;
  }

  // API Router cho local mock
  if (url.pathname.startsWith('/api/')) {
    const action = url.pathname.replace('/api/', '');
    let body = '';
    req.on('data', chunk => body += chunk);
    req.on('end', async () => {
      let args = [];
      try { args = JSON.parse(body || '[]'); } catch(e){}

      if (action === 'exportExcel') {
        try {
          if (!XLSX) throw new Error('Thiếu thư viện xlsx');
          const { category, records } = args || {};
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
          res.writeHead(200, {
            'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent('Lich_su_' + safe + '.xlsx')}`
          });
          res.end(buf);
        } catch (err) {
          res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end(err.message);
        }
        return;
      }

      try {
        let result = null;
        if (action === 'apiLogin') {
          const [email, password] = args;
          const u = getUsersList().find(x => x.email.toLowerCase() === (email||'').trim().toLowerCase());
          if (!u || u.password !== password) throw new Error('Email không được cấp quyền truy cập hoặc mật khẩu không đúng.');
          if (u.active === false) throw new Error('Tài khoản này đã bị tạm khoá quyền truy cập.');
          result = { token: 'mock-token-' + u.email, user: { email: u.email, name: u.name, role: u.role, department: u.department || '', position: u.position || '', mustChangePw: !!u.mustChangePw } };
        } else if (action === 'apiMe') {
          const [token] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const u = getUsersList().find(x => x.email.toLowerCase() === email && x.active !== false);
          if (!u) throw new Error('SESSION_EXPIRED');
          result = { email: u.email, name: u.name, role: u.role, department: u.department || '', position: u.position || '', mustChangePw: !!u.mustChangePw };
        } else if (action === 'apiGetUsers') {
          const [token] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const admin = getUsersList().find(x => x.email.toLowerCase() === email);
          if (!admin || admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được xem danh sách phân quyền.');
          result = getUsersList().map(u => ({ email: u.email, name: u.name, role: u.role, active: u.active !== false, department: u.department || '', position: u.position || '', mustChangePw: !!u.mustChangePw }));
        } else if (action === 'apiSaveUser') {
          const [token, uIn] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const admin = getUsersList().find(x => x.email.toLowerCase() === email);
          if (!admin || admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được phân quyền.');
          const targetEmail = String(uIn && uIn.email || '').trim().toLowerCase();
          if (!targetEmail || !targetEmail.includes('@')) throw new Error('Địa chỉ Email không hợp lệ.');
          const list = getUsersList();
          const existing = list.find(x => x.email.toLowerCase() === targetEmail);
          if (existing) {
            existing.name = String(uIn.name || existing.name).trim();
            existing.role = uIn.role || existing.role;
            existing.department = String(uIn.department || '').trim();
            existing.position = String(uIn.position || '').trim();
            existing.active = uIn.active !== false;
            if (uIn.password) {
              existing.password = String(uIn.password);
              if (targetEmail !== email) existing.mustChangePw = true;
            }
          } else {
            if (!uIn.password) throw new Error('Vui lòng đặt mật khẩu cho Email mới.');
            list.push({
              email: targetEmail,
              password: String(uIn.password),
              name: String(uIn.name || targetEmail.split('@')[0]).trim(),
              role: uIn.role || 'viewer',
              department: String(uIn.department || '').trim(),
              position: String(uIn.position || '').trim(),
              active: uIn.active !== false,
              mustChangePw: true
            });
          }
          localStore.users = list;
          saveLocalStore();
          result = list.map(u => ({ email: u.email, name: u.name, role: u.role, active: u.active !== false, department: u.department || '', position: u.position || '', mustChangePw: !!u.mustChangePw }));
        } else if (action === 'apiDeleteUser') {
          const [token, targetEmail] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const admin = getUsersList().find(x => x.email.toLowerCase() === email);
          if (!admin || admin.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được xoá người dùng.');
          const t = String(targetEmail || '').trim().toLowerCase();
          if (t === email) throw new Error('Không thể tự xoá tài khoản Quản trị đang đăng nhập.');
          localStore.users = getUsersList().filter(x => x.email.toLowerCase() !== t);
          saveLocalStore();
          result = localStore.users.map(u => ({ email: u.email, name: u.name, role: u.role, active: u.active !== false }));
        } else if (action === 'apiGetData') {
          // Kéo dữ liệu thực từ 2 Google Sheets công khai
          const devUrl = 'https://docs.google.com/spreadsheets/d/11TVWCJnwC1T1VlYnH9qzL8ZxwCgmY4BTySEoPnzRHZk/gviz/tq?tqx=out:json&headers=1&sheet=DS%20TB';
          const reqUrl = 'https://docs.google.com/spreadsheets/d/1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI/gviz/tq?tqx=out:json&headers=1&sheet=' + encodeURIComponent('Theo dõi đề xuất');
          const matUrl = 'https://docs.google.com/spreadsheets/d/1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI/gviz/tq?tqx=out:json&headers=1&sheet=' + encodeURIComponent('Theo dõi vật tư đề nghị');
          const repUrl = 'https://docs.google.com/spreadsheets/d/1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI/gviz/tq?tqx=out:json&headers=1&sheet=' + encodeURIComponent('Theo dõi SC-BD');

          const [devices, requests, materials, repairs] = await Promise.all([
            fetchUrl(devUrl),
            fetchUrl(reqUrl),
            fetchUrl(matUrl),
            fetchUrl(repUrl)
          ]);

          result = {
            devices,
            requests,
            materials,
            repairs,
            history: localStore.history,
            historyFiles: localStore.historyFiles || {},
            historyDir: HISTORY_DIR,
            layout: localStore.layout,
            links: {
              devices: 'https://docs.google.com/spreadsheets/d/11TVWCJnwC1T1VlYnH9qzL8ZxwCgmY4BTySEoPnzRHZk/edit',
              requests: 'https://docs.google.com/spreadsheets/d/1YImSxEONSsHESkadmh5idd325X2OThFOcu1BUWhQGmI/edit'
            }
          };
        } else if (action === 'apiAddHistory') {
          const [token, rec] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const u = getUsersList().find(x => x.email.toLowerCase() === email && x.active !== false);
          if (!u) throw new Error('SESSION_EXPIRED');
          if (u.role === 'viewer') throw new Error('Tài khoản của bạn chỉ có quyền Xem (Theo dõi), không có quyền thao tác cập nhật.');
          const category = rec.category || detectDeviceCategory(rec.code, rec.name);
          const item = {
            loggedAt: new Date().toLocaleString('vi-VN'),
            code: rec.code,
            name: rec.name,
            category,
            type: rec.type,
            startDate: rec.startDate,
            endDate: rec.endDate,
            content: rec.content,
            parts: rec.parts,
            performer: rec.performer,
            statusAfter: rec.statusAfter,
            cost: rec.cost,
            note: rec.note,
            by: email
          };
          localStore.history.unshift(item);
          const categoryFile = appendToLocalExcel(category, item);
          saveLocalStore();
          result = {
            ok: true,
            history: localStore.history,
            historyFiles: localStore.historyFiles,
            categoryFile
          };
        } else if (action === 'apiSaveLayout') {
          const [token, layoutJson] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const u = getUsersList().find(x => x.email.toLowerCase() === email && x.active !== false);
          if (!u || u.role !== 'admin') throw new Error('Chỉ Quản trị viên mới được phép chỉnh sửa sơ đồ.');
          localStore.layout = layoutJson;
          saveLocalStore();
          result = true;
        } else if (action === 'apiChangePassword') {
          const [token, oldPw, newPw] = args;
          const email = (token||'').replace('mock-token-', '').toLowerCase();
          const list = getUsersList();
          const u = list.find(x => x.email.toLowerCase() === email);
          if (!u) throw new Error('SESSION_EXPIRED');
          if (u.password !== oldPw) throw new Error('Mật khẩu hiện tại không đúng.');
          u.password = String(newPw);
          u.mustChangePw = false;
          localStore.users = list;
          saveLocalStore();
          result = true;
        } else if (action === 'apiLogout') {
          result = true;
        }

        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ result }));
      } catch (err) {
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: err.message }));
      }
    });
    return;
  }

  res.writeHead(404);
  res.end('Not Found');
});

const os = require('os');
function getLanIPs() {
  const nets = os.networkInterfaces();
  const ips = [];
  for (const name of Object.keys(nets)) {
    for (const net of nets[name]) {
      if (net.family === 'IPv4' && !net.internal) ips.push(net.address);
    }
  }
  return ips;
}

server.listen(PORT, '0.0.0.0', () => {
  const ips = getLanIPs();
  console.log(`====================================================`);
  console.log(`  WEB APP THEO DOI THIET BI DANG CHAY:`);
  console.log(`  - Tren may nay:        http://localhost:${PORT}`);
  ips.forEach(ip => console.log(`  - Chia se mang LAN/WiFi: http://${ip}:${PORT}`));
  console.log(`====================================================`);
});

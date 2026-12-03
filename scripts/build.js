const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const SRC = path.join(ROOT, 'apps-script');
const OUT = path.join(ROOT, 'public');

if (!fs.existsSync(OUT)) fs.mkdirSync(OUT, { recursive: true });

let html = fs.readFileSync(path.join(SRC, 'Index.html'), 'utf8');
const styles = fs.readFileSync(path.join(SRC, 'Styles.html'), 'utf8');
const jsCore = fs.readFileSync(path.join(SRC, 'JsCore.html'), 'utf8');
const jsLayout = fs.readFileSync(path.join(SRC, 'JsLayout.html'), 'utf8');
const jsViews = fs.readFileSync(path.join(SRC, 'JsViews.html'), 'utf8');

// Chèn thẻ PWA để cài đặt lên màn hình chính điện thoại (iOS/Android)
const pwaHead = `  <link rel="manifest" href="/manifest.json">
  <link rel="icon" type="image/svg+xml" href="/icon.svg">
  <link rel="apple-touch-icon" href="/icon.svg">
  <meta name="theme-color" content="#0b1220">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <meta name="apple-mobile-web-app-title" content="Thiết bị BG">
`;

html = html.replace('<base target="_top">\r\n', '').replace('<base target="_top">\n', '');
html = html.replace('</head>', () => pwaHead + '</head>');
html = html.replace("<?!= include('Styles'); ?>", () => styles);
html = html.replace("<?!= include('JsCore'); ?>", () => jsCore);
html = html.replace("<?!= include('JsLayout'); ?>", () => jsLayout);
html = html.replace("<?!= include('JsViews'); ?>", () => jsViews);

// Kiểm tra cú pháp JS trước khi xuất file
const scripts = [...html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/gi)]
  .filter(m => !m[0].includes('src='))
  .map(m => m[1]);
scripts.forEach((code, idx) => {
  try {
    new Function(code);
  } catch (err) {
    console.error(`Lỗi cú pháp trong khối <script> #${idx + 1}:`, err.message);
    process.exit(1);
  }
});

const outFile = path.join(OUT, 'index.html');
fs.writeFileSync(outFile, html, 'utf8');
console.log(`Build thành công: ${outFile} (${(html.length / 1024).toFixed(1)} KB, ${scripts.length} script OK)`);

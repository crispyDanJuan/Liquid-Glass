// 驱动演示页逐帧出图（JPEG），供 enctest 编码。
// 用本地 http 服务起页面：@font-face 才能加载系统里的字体文件（file:// 会被 CORS 拦）。
// 用法: node shoot.cjs tools/animtest/demo.html <outDir> <frames> [--bg]
const puppeteer = require('G:/AI/WBD_LiquidGlass/node_modules/puppeteer-core');
const http = require('http');
const fs = require('fs');
const path = require('path');

const ROOT = 'G:/AI/WBD_LiquidGlass';
const FONT_DIRS = [
  'C:/Windows/Fonts',
  'C:/Users/Dai/AppData/Local/Microsoft/Windows/Fonts'
];

const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css', '.png': 'image/png', '.jpg': 'image/jpeg',
  '.ttf': 'font/ttf', '.otf': 'font/otf', '.woff2': 'font/woff2'
};

function findFont(name) {
  for (const d of FONT_DIRS) {
    const p = path.join(d, name);
    if (fs.existsSync(p)) return p;
  }
  return null;
}

function serve() {
  return new Promise((resolve) => {
    const srv = http.createServer((req, res) => {
      let url = decodeURIComponent(req.url.split('?')[0]);
      try {
        if (url.startsWith('/__font/')) {
          const p = findFont(url.slice('/__font/'.length));
          if (!p) { res.writeHead(404); res.end('no font'); return; }
          res.writeHead(200, { 'Content-Type': 'font/ttf' });
          fs.createReadStream(p).pipe(res);
          return;
        }
        const p = path.resolve(ROOT, '.' + url);
        const rel2 = path.relative(path.resolve(ROOT), p);
        if (rel2.startsWith('..') || !fs.existsSync(p) || fs.statSync(p).isDirectory()) {
          res.writeHead(404); res.end('404'); return;
        }
        res.writeHead(200, { 'Content-Type': MIME[path.extname(p).toLowerCase()] || 'application/octet-stream' });
        fs.createReadStream(p).pipe(res);
      } catch (e) { res.writeHead(500); res.end(String(e)); }
    });
    srv.listen(0, '127.0.0.1', () => resolve(srv));
  });
}

(async () => {
  const rel = (process.argv[2] || 'tools/animtest/demo.html').replace(/\\/g, '/').replace(/^\/+/, '');
  const outDir = process.argv[3] || 'G:/AI/WBD_LiquidGlass/tools/animtest/frames';
  const frames = parseInt(process.argv[4] || '120', 10);
  const wantBg = process.argv.includes('--bg');

  fs.rmSync(outDir, { recursive: true, force: true });
  fs.mkdirSync(outDir, { recursive: true });

  const srv = await serve();
  const port = srv.address().port;

  const browser = await puppeteer.launch({
    executablePath: 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    headless: 'new',
    args: ['--enable-unsafe-swiftshader', '--disable-gpu-sandbox', '--force-device-scale-factor=1',
           '--hide-scrollbars', '--font-render-hinting=none']
  });
  const page = await browser.newPage();
  await page.setViewport({ width: 1920, height: 1080 });
  page.on('console', m => { if (m.type() === 'error') console.log('PAGE-ERR ' + m.text().slice(0, 300)); });
  await page.goto('http://127.0.0.1:' + port + '/' + rel, { waitUntil: 'load' });
  await page.waitForFunction('window.__ready === true', { timeout: 20000 });
  await page.evaluate(() => document.fonts.ready);

  if (wantBg) {
    const url = await page.evaluate(() => window.__bg());
    fs.writeFileSync(path.join(outDir, 'bg.png'), Buffer.from(url.split(',')[1], 'base64'));
    console.log('BG ' + path.join(outDir, 'bg.png'));
  }

  const t0 = Date.now();
  for (let i = 0; i < frames; i++) {
    const t = frames === 1 ? 0 : i / (frames - 1);
    const url = await page.evaluate((t) => window.__frame(t), t);
    fs.writeFileSync(path.join(outDir, 'f' + String(i).padStart(4, '0') + '.jpg'),
                     Buffer.from(url.slice(url.indexOf(',') + 1), 'base64'));
    if (i % 20 === 0) process.stdout.write('.');
  }
  console.log('\nframes=' + frames + ' render=' + (Date.now() - t0) + 'ms');

  await browser.close();
  srv.close();
})().catch(e => { console.error('ERR ' + e.message); process.exit(1); });

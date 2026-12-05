// 逐帧驱动真实引擎，把液态玻璃动画导出成 JPEG 帧序列（供 enctest 编码成 MP4）
const puppeteer = require('G:/AI/WBD_LiquidGlass/node_modules/puppeteer-core');
const fs = require('fs');
const path = require('path');

(async () => {
  const outDir = process.argv[2] || 'G:/AI/WBD_LiquidGlass/tools/animtest/frames';
  const frames = parseInt(process.argv[3] || '90', 10);
  fs.rmSync(outDir, { recursive: true, force: true });
  fs.mkdirSync(outDir, { recursive: true });

  const browser = await puppeteer.launch({
    executablePath: 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    headless: 'new',
    args: ['--enable-unsafe-swiftshader', '--disable-gpu-sandbox', '--allow-file-access-from-files',
           '--force-device-scale-factor=1', '--hide-scrollbars']
  });
  const page = await browser.newPage();
  await page.setViewport({ width: 1920, height: 1080 });
  page.on('console', m => { if (m.type() === 'error') console.log('PAGE-ERR ' + m.text().slice(0, 300)); });
  await page.goto('file:///G:/AI/WBD_LiquidGlass/tools/animtest/proof.html', { waitUntil: 'load' });
  await page.waitForFunction('window.__ready === true', { timeout: 20000 });

  const t0 = Date.now();
  for (let i = 0; i < frames; i++) {
    const t = frames === 1 ? 0 : i / (frames - 1);
    const dataUrl = await page.evaluate((t) => window.__frame(t), t);
    const b64 = dataUrl.slice(dataUrl.indexOf(',') + 1);
    fs.writeFileSync(path.join(outDir, 'f' + String(i).padStart(4, '0') + '.jpg'), Buffer.from(b64, 'base64'));
    if (i % 15 === 0) process.stdout.write('.');
  }
  const ms = Date.now() - t0;
  console.log('\nframes=' + frames + ' render=' + ms + 'ms (' + (ms / frames).toFixed(1) + 'ms/frame)');
  await browser.close();
})().catch(e => { console.error('ERR ' + e.message); process.exit(1); });

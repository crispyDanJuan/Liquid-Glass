// 用无头 Edge 验证生成的 MP4：能解码吗？尺寸/时长对不对？画面朝向对不对？
const puppeteer = require('G:/AI/WBD_LiquidGlass/node_modules/puppeteer-core');
const path = require('path');

(async () => {
  const mp4 = process.argv[2];
  const shots = (process.argv[3] || '0.1,2.5').split(',').map(Number);
  const exe = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
  const browser = await puppeteer.launch({
    executablePath: exe,
    headless: 'new',
    args: ['--autoplay-policy=no-user-gesture-required', '--allow-file-access-from-files',
           '--disable-gpu-sandbox', '--enable-unsafe-swiftshader', '--mute-audio']
  });
  const page = await browser.newPage();
  await page.setViewport({ width: 1300, height: 760 });
  const url = 'file:///' + mp4.replace(/\\/g, '/');
  await page.goto('file:///G:/AI/WBD_LiquidGlass/tools/enctest/play.html');
  await page.evaluate((u) => { document.getElementById('v').src = u; }, url);

  const meta = await page.evaluate(() => new Promise((res, rej) => {
    const v = document.getElementById('v');
    const t = setTimeout(() => rej(new Error('timeout, readyState=' + v.readyState + ' err=' + (v.error && v.error.message))), 15000);
    v.onloadeddata = () => { clearTimeout(t); res({ w: v.videoWidth, h: v.videoHeight, d: v.duration }); };
    v.onerror = () => { clearTimeout(t); rej(new Error('video error ' + (v.error && v.error.code + ' ' + v.error.message))); };
  }));
  console.log('META ' + JSON.stringify(meta));

  for (const t of shots) {
    await page.evaluate((t) => new Promise((res) => {
      const v = document.getElementById('v'), c = document.getElementById('c');
      v.onseeked = () => {
        c.width = v.videoWidth; c.height = v.videoHeight;
        c.getContext('2d').drawImage(v, 0, 0);
        res();
      };
      v.currentTime = Math.min(t, (v.duration || 3) - 0.05);
    }), t);
    const out = path.join(path.dirname(mp4), 'frame_' + t + '.png');
    await page.evaluate(() => { const c = document.getElementById('c'); c.style.display = 'block'; document.getElementById('v').style.display = 'none'; });
    await page.screenshot({ path: out, clip: await page.evaluate(() => {
      const c = document.getElementById('c');
      return { x: 0, y: 0, width: c.width, height: c.height };
    }) });
    console.log('SHOT ' + out);
  }
  await browser.close();
})().catch(e => { console.error('ERR ' + e.message); process.exit(1); });

/* ============================================================
 * PPTX 合成器
 * 把「背景 + 液态玻璃」合成为可移植、可直接播放的 .pptx
 *  - 第 1 页：动态玻璃（内嵌 MP4，自动播放）
 *  - 第 2 页：静态玻璃层（透明 PNG，可叠加在任意背景上）
 * ============================================================ */
(function (global) {
  'use strict';

  const IN = px => px / 144;             // 1920px = 13.333in
  const SLIDE_W = 13.333, SLIDE_H = 7.5;

  function buildPPTX(cfg) {
    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: 'LG16x9', width: SLIDE_W, height: SLIDE_H });
    pptx.layout = 'LG16x9';
    pptx.author = 'Liquid Glass Studio';
    pptx.title = 'Liquid Glass';

    const k = SLIDE_W / cfg.W;   // px → inch

    /* ---------------- 第 1 页：动态玻璃 ---------------- */
    const s1 = pptx.addSlide();
    s1.background = { color: '070B18' };

    s1.addMedia({
      type: 'video',
      data: 'video/' + cfg.ext + ';base64,' + cfg.videoB64,
      cover: cfg.posterURL,
      x: 0, y: 0, w: SLIDE_W, h: SLIDE_H,
      objectName: 'LiquidGlassVideo'
    });

    addCardText(s1, cfg, k, 0);

    /* ---------------- 第 2 页：静态玻璃层 ---------------- */
    const s2 = pptx.addSlide();
    s2.background = { color: '070B18' };
    s2.addImage({ data: cfg.bgURL, x: 0, y: 0, w: SLIDE_W, h: SLIDE_H });
    s2.addImage({ data: cfg.glassURL, x: 0, y: 0, w: SLIDE_W, h: SLIDE_H });
    addCardText(s2, cfg, k, 1);

    /* ---------------- 第 3 页：使用说明 ---------------- */
    const s3 = pptx.addSlide();
    s3.background = { color: '0E0E12' };
    s3.addText([
      { text: '怎么用这套玻璃素材\n', options: { fontSize: 34, bold: true, color: 'FFFFFF' } },
      { text: '第 1 页的玻璃是一段内嵌视频：背景与折射已经烘进去，所以换电脑、换 PowerPoint / WPS 都能原样播放，不需要任何插件。\n\n', options: { fontSize: 16, color: 'B8BCC8', breakLine: true } },
      { text: '文字是独立的文本框，直接双击就能改成你的内容，玻璃本身不会动。\n\n', options: { fontSize: 16, color: 'B8BCC8', breakLine: true } },
      { text: '第 2 页是透明 PNG 玻璃层：它铺在背景图上，你可以换成自己的图片或纯色背景，玻璃会保持同样的折射质感（静态）。\n\n', options: { fontSize: 16, color: 'B8BCC8', breakLine: true } },
      { text: '想要更多玻璃样式，回到 Liquid Glass Studio 调好参数后重新生成即可。', options: { fontSize: 16, color: '8A90A0' } }
    ], { x: 0.9, y: 0.85, w: 11.5, h: 5.6, valign: 'top', lineSpacingMultiple: 1.35 });

    return pptx.write({ outputType: 'blob' }).then(blob => {
      if (cfg.noTiming) return blob;
      return patchAutoplay(blob, pptx);
    });
  }

  /* 文字全部是可编辑文本框：大标题在玻璃外，正文在玻璃内 */
  function addCardText(slide, cfg, k, variant) {
    const cards = (cfg.cards || []).slice().sort((a, b) => b.w * b.h - a.w * a.h);
    const c = cards[0];
    const big = variant === 0 ? '液态玻璃' : '透明玻璃层';
    const sub = variant === 0 ? 'Liquid Glass / iOS 26' : 'Liquid Glass / Static';

    slide.addText([
      { text: big + '\n', options: { fontSize: 58, bold: true, color: 'FFFFFF', charSpacing: -1 } },
      { text: sub, options: { fontSize: 17, color: 'DCE6F5' } }
    ], {
      x: 0.92, y: 1.28, w: 6.0, h: 2.1, valign: 'top', align: 'left',
      lineSpacingMultiple: 1.05,
      shadow: { type: 'outer', blur: 18, offset: 0, angle: 90, color: '0A1A2A', opacity: 0.35 }
    });

    if (!c) return;
    const gx = k * (c.x - c.w / 2), gy = k * (c.y - c.h / 2);
    const gw = k * c.w, gh = k * c.h;

    slide.addText([
      { text: '实时折射 · 色散 · 边缘高光', options: { fontSize: 19, bold: true, color: 'FFFFFF', breakLine: true } },
      { text: '\n背景与玻璃已经烘进这段视频，换任何一台电脑都能原样播放；\n这行字是普通文本框，双击即可改成你的内容。', options: { fontSize: 13, color: 'EEF2FA' } }
    ], {
      x: gx + 0.62, y: gy + 0.55, w: gw - 1.24, h: gh - 1.1,
      valign: 'middle', align: 'left', lineSpacingMultiple: 1.45,
      shadow: { type: 'outer', blur: 14, offset: 0, angle: 90, color: '000814', opacity: 0.45 }
    });

    /* 胶囊里的按钮文案 */
    const pill = cards[1];
    if (pill && pill.w / pill.h > 2.4) {
      slide.addText('查看动态演示  ›', {
        x: k * (pill.x - pill.w / 2), y: k * (pill.y - pill.h / 2),
        w: k * pill.w, h: k * pill.h,
        align: 'center', valign: 'middle', fontSize: 15, bold: true, color: 'FFFFFF',
        shadow: { type: 'outer', blur: 8, offset: 0, angle: 90, color: '001020', opacity: 0.5 }
      });
    }
  }

  /* 让内嵌视频「自动播放 + 循环」，做到一进放映就有玻璃动效 */
  function patchAutoplay(blob, pptx) {
    return blob.arrayBuffer().then(buf => JSZip.loadAsync(buf)).then(zip => {
      const file = zip.file('ppt/slides/slide1.xml');
      if (!file) return blob;
      return file.async('string').then(xml => {
        // 找到视频形状的 shape id
        const m = xml.match(/<p:cNvPr id="(\d+)" name="LiquidGlassVideo"/);
        const spid = m ? m[1] : '2';
        const timing = timingXML(spid);
        if (/<p:timing>/.test(xml)) {
          xml = xml.replace(/<p:timing>[\s\S]*?<\/p:timing>/, timing);
        } else {
          xml = xml.replace(/<\/p:sld>/, timing + '</p:sld>');
        }
        zip.file('ppt/slides/slide1.xml', xml);
        return zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
      });
    });
  }

  /* 时间轴结构直接取自 PowerPoint 自身输出的 XML（PlayOnEntry + 循环），
     保证严格合法、不触发修复提示 */
  const TIMING_TPL = '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{{SPID}}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq><p:video><p:cMediaNode vol="80000"><p:cTn id="7" repeatCount="indefinite" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{{SPID}}"/></p:tgtEl></p:cMediaNode></p:video><p:seq concurrent="1" nextAc="seek"><p:cTn id="8" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{{SPID}}"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="9" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="10" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="11" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr><p:cTn id="12" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{{SPID}}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{{SPID}}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';

  function timingXML(spid) {
    return TIMING_TPL.replace(/\{\{SPID\}\}/g, spid);
  }

  global.buildPPTX = buildPPTX;
})(window);

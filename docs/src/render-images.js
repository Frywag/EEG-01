'use strict';
// 产品图（第二版）：整机、采集电极帽、总控系统的渲染图，结构标注图，数据流转图，
// 以及佩戴近景、沟通交互屏、使用场景三张分块图（假人坐在护理椅上看摇臂屏），输出到 docs/产品图/。
// 三维模型见 product/devices.mjs；标注图和数据流转图用 HTML 排版后截图。
// 用法：node render-images.js [场景名 ...]（只重渲染指定场景；排版类图片总是重新生成）
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');
const { GOOGLE_FONTS } = require('./theme');
const { LIFE, DEMO_PROB } = require('./corpus');
const { HEADBAND_LABELS, WORKSTATION_LABELS } = require('./product/labels');

const OUT = path.join(__dirname, '..', '产品图');
const CACHE = path.join(__dirname, 'build', 'images');
const THREE_DIR = path.join(path.dirname(require.resolve('three', { paths: [__dirname] })), '..');
// 场景名 → 输出宽度（像素）
const SCENES = { system: 3600, systemSlide: 3200, headbandHero: 3000, headband: 2600, workstation: 3000, workstationThumb: 1400, tabletThumb: 1000, wearerScene: 2400, terminalHero: 2200, usage: 3000 };

async function main() {
  fs.mkdirSync(OUT, { recursive: true });
  fs.mkdirSync(CACHE, { recursive: true });
  const browser = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] });
  const page = await browser.newPage();
  page.on('pageerror', (e) => console.error('page error:', e.message));
  page.on('console', (m) => m.type() === 'error' && console.error('console:', m.text()));
  const html = `<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>html,body{margin:0;background:transparent}</style>
<script type="importmap">{"imports":{"three":"http://local/three/build/three.module.js","three/addons/":"http://local/three/examples/jsm/"}}</script>
</head><body><span style="font-family:'Noto Sans SC';font-weight:700">字</span><span style="font-family:'Noto Sans SC'">字</span>
<script type="module">import { renderDevice } from 'http://local/product/devices.mjs'; window.renderDevice = renderDevice; window.ready = true;</script>
</body></html>`;
  await page.route('http://local/**', (route) => {
    const rel = decodeURIComponent(new URL(route.request().url()).pathname.slice(1));
    if (rel === 'index.html') return route.fulfill({ body: html, contentType: 'text/html' });
    const file = rel.startsWith('three/') ? path.join(THREE_DIR, rel.slice(6)) : path.join(__dirname, rel);
    route.fulfill({ body: fs.readFileSync(file), contentType: 'text/javascript' });
  });
  await page.goto('http://local/index.html', { waitUntil: 'networkidle' });
  await page.waitForFunction(() => window.ready);
  await page.evaluate(async () => {
    await document.fonts.load('700 40px "Noto Sans SC"');
    await document.fonts.load('400 40px "Noto Sans SC"');
  });
  const only = process.argv.slice(2);
  const metaFile = path.join(CACHE, 'meta.json');
  const meta = fs.existsSync(metaFile) ? JSON.parse(fs.readFileSync(metaFile, 'utf8')) : {};
  for (const [name, width] of Object.entries(SCENES)) {
    if (only.length && !only.includes(name)) continue;
    const t0 = Date.now();
    const r = await page.evaluate(([n, w, d]) => window.renderDevice(n, w, d), [name, width, { life: LIFE, prob: DEMO_PROB }]);
    fs.writeFileSync(path.join(CACHE, `${name}.png`), Buffer.from(r.url.split(',')[1], 'base64'));
    meta[name] = { w: r.w, h: r.h, anchors: r.anchors };
    console.log('rendered', name, `${r.w}×${r.h}`, `${((Date.now() - t0) / 1000).toFixed(0)} s`);
  }
  fs.writeFileSync(metaFile, JSON.stringify(meta, null, 2));

  // 渲染图直接输出
  [['system', '01-整机'], ['headbandHero', '02-采集电极帽'], ['workstation', '04-总控系统'],
    ['wearerScene', '07-佩戴近景'], ['terminalHero', '08-沟通交互屏'], ['usage', '09-使用场景']].forEach(([n, f]) => {
    if (fs.existsSync(path.join(CACHE, `${n}.png`))) fs.copyFileSync(path.join(CACHE, `${n}.png`), path.join(OUT, `${f}.png`));
  });
  // 标注图与数据流转图
  const img = (n) => ({ src: 'data:image/png;base64,' + fs.readFileSync(path.join(CACHE, `${n}.png`)).toString('base64'), ...meta[n] });
  await shoot(page, annotated(img('headband'), HEADBAND_LABELS, { W: 3000, H: 1980, x: 760, y: 150, w: 1480, bg: '#FFFFFF' }), path.join(OUT, '03-采集电极帽-结构标注.png'));
  await shoot(page, annotated(img('workstation'), WORKSTATION_LABELS, { W: 3000, H: 2040, x: 820, y: 60, w: 1360, bg: 'sample' }), path.join(OUT, '05-总控系统-结构标注.png'));
  await shoot(page, dataFlow(img('headband'), img('workstationThumb'), img('tabletThumb')), path.join(OUT, '06-数据流转图.png'));
  // PPT 用的影棚图（四边淡出），各图的背景色写入 meta.bg
  meta.bg = {};
  for (const n of ['system', 'headbandHero', 'workstation']) {
    const { w, h } = meta[n];
    await shoot(page, PAGE(w, h, '#FFFFFF', `<img id="main" class="abs" src="${img(n).src}" style="left:0;top:0;width:${w}px;${FADE(5)}">${SAMPLE_BG}`), path.join(CACHE, `ppt-${n}.png`));
    meta.bg[n] = await page.evaluate(() => window.bg);
  }
  delete meta.studioBg;
  fs.writeFileSync(metaFile, JSON.stringify(meta, null, 2));
  console.log('已输出', fs.readdirSync(OUT).join('、'), '；PPT 用图在 build/images/ppt-*.png');
  await browser.close();
}

// ───────── 排版 ─────────
const PAGE = (W, H, bg, body) => `<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>*{box-sizing:border-box}html,body{margin:0;width:${W}px;height:${H}px;background:${bg};font-family:'Noto Sans SC',sans-serif;color:#16202B}
.abs{position:absolute}.t{font-weight:700}.m{color:#566475}</style></head><body><div class="abs" style="left:0;top:0;width:${W}px;height:${H}px">${body}</div></body></html>`;
async function shoot(page, html, file) {
  const W = +html.match(/width:(\d+)px/)[1], H = +html.match(/height:(\d+)px/)[1];
  await page.setViewportSize({ width: W, height: H });
  await page.setContent(html, { waitUntil: 'networkidle' });
  await page.evaluate(() => document.fonts.ready);
  await page.waitForFunction(() => window.bgReady !== false);
  await page.screenshot({ path: file, clip: { x: 0, y: 0, width: W, height: H } });
}

// 取图片左上角的颜色作页面底色（影棚背景），写入 window.bg
const SAMPLE_BG = `<script>{ window.bgReady = false; const im = document.getElementById('main');
  const go = () => { const c = document.createElement('canvas'); c.width = c.height = 4; const g = c.getContext('2d');
    g.drawImage(im, 0, 0, 4, 4, 0, 0, 4, 4); const d = g.getImageData(1, 1, 1, 1).data;
    window.bg = [d[0], d[1], d[2]].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
    document.documentElement.style.background = document.body.style.background = '#' + window.bg; window.bgReady = true; };
  im.complete ? go() : (im.onload = go); }</script>`;
// 四边淡出：影棚图的地面比墙面亮，淡出后放在同色底上看不出图片边界
const FADE = (f) => `mask-image:linear-gradient(to right,transparent,#000 ${f}%,#000 ${100 - f}%,transparent),linear-gradient(to bottom,transparent,#000 ${f}%,#000 ${100 - f}%,transparent);mask-composite:intersect`;

// 结构标注：图放中间，标注分左右两列，按标注点高低排开，引线从文字指向标注点
function annotated(im, labels, { W, H, x, y, w, bg }) {
  // 图太高时按高度缩小，水平居中
  const fit = Math.min(w, ((H - y - 30) * im.w) / im.h);
  x += (w - fit) / 2; w = fit;
  const s = w / im.w, ih = im.h * s;
  const at = (k) => [x + im.anchors[k][0] * w, y + im.anchors[k][1] * ih];
  const LW = 600, M = 70, GAP = 128;
  const out = [];
  const svg = [];
  for (const side of ['L', 'R']) {
    const items = labels.filter((l) => l[1] === side).map(([k, , t, sub]) => ({ k, t, sub, a: at(k) })).sort((p, q) => p.a[1] - q.a[1]);
    let last = -Infinity;
    items.forEach((it) => { it.y = Math.max(it.a[1], last + GAP); last = it.y; });
    const over = last - (H - 90);
    if (over > 0) items.forEach((it) => { it.y -= over; });
    for (let i = 1; i < items.length; i++) items[i].y = Math.max(items[i].y, items[i - 1].y + GAP);
    items.forEach((it) => {
      const lx = side === 'L' ? M : W - M - LW;
      const ex = side === 'L' ? M + LW + 14 : W - M - LW - 14;
      out.push(`<div class="abs" style="left:${lx}px;top:${it.y - 30}px;width:${LW}px;text-align:${side === 'L' ? 'right' : 'left'}">
        <div class="t" style="font-size:38px;line-height:1.25">${it.t}</div>${it.sub ? `<div class="m" style="font-size:28px;line-height:1.35">${it.sub}</div>` : ''}</div>`);
      svg.push(`<polyline points="${ex},${it.y} ${ex + (side === 'L' ? 30 : -30)},${it.y} ${it.a[0]},${it.a[1]}" fill="none" stroke="#5B6979" stroke-width="2.5"/>`,
        `<circle cx="${it.a[0]}" cy="${it.a[1]}" r="8" fill="#16202B" stroke="#FFFFFF" stroke-width="3"/>`);
    });
  }
  // bg 为 sample 时取图片左上角的颜色作底色、图片四边淡出，让渲染图的影棚背景和页面连成一片
  const sample = bg === 'sample';
  return PAGE(W, H, sample ? '#FFFFFF' : bg, `<img id="main" class="abs" src="${im.src}" style="left:${x}px;top:${y}px;width:${w}px;${sample ? FADE(6) : ''}">${sample ? SAMPLE_BG : ''}${out.join('')}
    <svg class="abs" style="left:0;top:0" width="${W}" height="${H}">${svg.join('')}</svg>`);
}

// 数据流转图：四个模块（③ 监测主控屏装在总控系统上）+ 可选的云服务器；箭头上写传输内容（黑）和连接方式（灰）
function dataFlow(hb, ws, tab) {
  const W = 3200, H = 1720;
  const box = (x, y, w, h, dash = false) => `<div class="abs" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px;border:3px ${dash ? 'dashed' : 'solid'} #404040;background:#FFFFFF"></div>`;
  const txt = (x, y, w, html, style = '') => `<div class="abs" style="left:${x}px;top:${y}px;width:${w}px;${style}">${html}</div>`;
  const head = (x, y, w, t, sub) => txt(x, y, w, `<div class="t" style="font-size:44px;line-height:1.25">${t}</div><div class="m" style="font-size:30px;line-height:1.4">${sub}</div>`);
  const tag = (x, y, w, t) => `<div class="abs t" style="left:${x}px;top:${y}px;width:${w}px;height:72px;border:2px solid #7F8B99;background:#ECF0F4;font-size:32px;display:flex;align-items:center;justify-content:center">${t}</div>`;
  const pic = (im, x, y, h) => `<img class="abs" src="${im.src}" style="left:${x - (h * im.w) / im.h / 2}px;top:${y}px;height:${h}px">`;
  const lab = (cx, cy, w, lines) => txt(cx - w / 2, cy, w, lines.map(([t, k]) => `<div style="font-size:${k === 'b' ? 34 : 28}px;line-height:1.35;${k === 'b' ? 'font-weight:700' : 'color:#566475'}">${t}</div>`).join(''), 'text-align:center');
  const svg = [];
  const arrow = (x1, y1, x2, y2, o = {}) => svg.push(`<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="#404040" stroke-width="3.5" ${o.dash ? 'stroke-dasharray="16 10"' : ''} marker-end="url(#ah)" ${o.both ? 'marker-start="url(#ah)"' : ''}/>`);
  const els = [];
  // ① 采集系统
  els.push(box(60, 330, 780, 1060), head(100, 360, 700, '① 采集系统', '电极帽 · 放大器集成在后部核心模块'), pic(hb, 450, 520, 640), tag(150, 1270, 600, '信号采集'));
  // ② 总控系统（左：整机图；右：解码主机 + 按键、③ 监测主控屏）
  els.push(box(1270, 300, 1110, 1150), head(1310, 330, 1040, '② 总控系统（推车式一体机）', '解码主机（工控机）+ 按键操作台 + 监测主控屏'), pic(ws, 1500, 480, 880));
  const sx = 1730, sw = 610;
  els.push(`<div class="abs" style="left:${sx}px;top:470px;width:${sw}px;height:520px;border:2.5px solid #404040"></div>`,
    txt(sx + 24, 486, sw - 48, `<div class="t" style="font-size:36px">解码主机 + 按键</div><div class="m" style="font-size:28px">按键：开始一轮识别</div>`));
  ['预处理', '特征提取', '解码模型'].forEach((t, i) => {
    els.push(tag(sx + 105, 610 + i * 125, 400, t));
    if (i < 2) arrow(sx + 305, 682 + i * 125, sx + 305, 735 + i * 125);
  });
  els.push(`<div class="abs" style="left:${sx}px;top:1190px;width:${sw}px;height:230px;border:2.5px solid #404040"></div>`,
    txt(sx + 24, 1204, sw - 48, `<div class="t" style="font-size:36px">③ 监测主控屏</div><div class="m" style="font-size:28px">实时脑电与操控（触摸屏）</div>`),
    tag(sx + 105, 1330, 400, '输出'));
  svg.push(`<line x1="${sx + 120}" y1="990" x2="${sx + 120}" y2="1190" stroke="#404040" stroke-width="3.5" marker-end="url(#ah)" marker-start="url(#ah)"/>`);
  els.push(txt(sx + 150, 1010, sw - 150, `<div style="font-size:28px;line-height:1.35;font-weight:700">↓ 实时波形、电极状态、概率</div><div style="font-size:28px;line-height:1.35;font-weight:700">↑ 操控指令</div><div class="m" style="font-size:26px;line-height:1.35">主机内部连接</div>`));
  // ④ 平板
  els.push(box(2780, 330, 380, 1060), head(2805, 360, 340, '④ 沟通交互屏', '平板，使用者面前'), pic(tab, 2970, 540, 640), tag(2820, 1270, 300, '输出'));
  // 云服务器（可选）
  els.push(box(1530, 20, 760, 150, true), txt(1560, 38, 700, `<div class="t" style="font-size:38px">云服务器（可选）</div><div class="m" style="font-size:28px">可在云端完成预处理到解码</div>`));
  // 箭头与说明
  arrow(840, 860, 1262, 860);
  els.push(lab(1052, 700, 410, [['用户脑电信号', 'b'], ['已放大、数字化，带时间戳', 'm']]), lab(1052, 880, 410, [['无线：蓝牙', 'b'], ['电极帽没有数据线接口', 'm']]));
  arrow(2380, 860, 2772, 860);
  els.push(lab(2577, 660, 390, [['提示语句、提示音', 'b'], ['前 3 条选项、确认问题、结果', 'b']]), lab(2577, 880, 390, [['Wi-Fi', 'b'], ['主机热点或院内局域网', 'm']]));
  svg.push(`<line x1="1700" y1="300" x2="1700" y2="170" stroke="#404040" stroke-width="3.5" stroke-dasharray="14 9" marker-end="url(#ah)" marker-start="url(#ah)"/>`);
  els.push(txt(1730, 178, 560, `<div style="font-size:28px;line-height:1.3;font-weight:700">↑ 脑电数据（加密） ↓ 解码结果</div><div class="m" style="font-size:26px;line-height:1.3">4G / 5G 或院内网络</div>`));
  // 图例
  els.push(txt(60, 1470, 3100, `<div style="font-size:30px;line-height:1.6">流程：<b>信号采集</b>（①）→ <b>预处理 → 特征提取 → 解码模型</b>（②）→ <b>输出</b>（③ ④）</div>
    <div class="m" style="font-size:28px;line-height:1.6">箭头上方：传输内容；下方灰字：连接方式。实线为必选连接，虚线为可选的云端处理。</div>`));
  return PAGE(W, H, '#FFFFFF', `${els.join('')}<svg class="abs" style="left:0;top:0" width="${W}" height="${H}">
    <defs><marker id="ah" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="#404040"/></marker></defs>${svg.join('')}</svg>`);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});

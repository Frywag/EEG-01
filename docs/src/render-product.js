'use strict';
// 用 three.js 渲染产品图（整机、采集头环、信号单元爆炸图、电极爆炸图）和两块屏的界面，输出透明底 PNG 到 ./build/，
// 并把各标注点在图片上的位置（0–1）写入 build/product.json，供 build-pptx.js 引出标注线。
// 用法：node render-product.js [场景名 ...]
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');
const { GOOGLE_FONTS } = require('./theme');
const { LIFE, DEMO_PROB } = require('./corpus');

const OUT = path.join(__dirname, 'build');
// three 的 build/three.cjs 位于包目录下一层
const THREE_DIR = path.join(path.dirname(require.resolve('three', { paths: [__dirname] })), '..');
// 场景名 → 输出宽度（像素）；ui 开头的是屏幕界面，按界面原尺寸输出
const SCENES = { system: 3200, headband: 2600, unit: 2200, electrode: 1200, uiMonitor: 0, uiPick: 0, uiConfirm: 0 };

async function main() {
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] });
  const page = await browser.newPage();
  page.on('pageerror', (e) => console.error('page error:', e.message));
  page.on('console', (m) => m.type() === 'error' && console.error('console:', m.text()));
  const html = `<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>html,body{margin:0;background:transparent}</style>
<script type="importmap">{"imports":{"three":"http://local/three/build/three.module.js","three/addons/":"http://local/three/examples/jsm/"}}</script>
</head><body><span style="font-family:'Noto Sans SC';font-weight:700">字</span><span style="font-family:'Noto Sans SC'">字</span>
<script type="module">import { renderScene } from 'http://local/product/scenes.mjs'; window.renderScene = renderScene; window.ready = true;</script>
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
  const metaFile = path.join(OUT, 'product.json');
  const meta = fs.existsSync(metaFile) ? JSON.parse(fs.readFileSync(metaFile, 'utf8')) : {};
  for (const [name, width] of Object.entries(SCENES)) {
    if (only.length && !only.includes(name)) continue;
    const r = await page.evaluate(([n, w, d]) => window.renderScene(n, w, d), [name, width, { life: LIFE, prob: DEMO_PROB }]);
    const file = path.join(OUT, `product-${name}.png`);
    fs.writeFileSync(file, Buffer.from(r.url.split(',')[1], 'base64'));
    meta[name] = { w: r.w, h: r.h, anchors: r.anchors };
    console.log('rendered', path.relative(process.cwd(), file), `${r.w}×${r.h}`);
  }
  fs.writeFileSync(metaFile, JSON.stringify(meta, null, 2));
  await browser.close();
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});

'use strict';
// 把 figures.js 中的 SVG、界面稿和图标渲染为高清 PNG（浅色主题），供 Word 与 PPT 嵌入
// 用法：node render-figures.js [--dark]   输出到 ./build/

const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');
const { figures, FIG_CSS } = require('./figures');
const { SCREENS, DEVICE, SCREEN_CSS, screenHtml } = require('./screens');
const { light, dark, fonts, GOOGLE_FONTS, vars } = require('./theme');

const OUT = path.join(__dirname, 'build');
const PAD = 16;
const SCALE = 2.5;

async function main() {
  const useDark = process.argv.includes('--dark');
  const tokens = useDark ? dark : light;
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch();
  const page = await browser.newPage({ deviceScaleFactor: SCALE });
  const sizes = {};
  for (const [name, fn] of Object.entries(figures)) {
    const svg = fn();
    const w = +svg.match(/viewBox="0 0 (\d+) (\d+)"/)[1];
    const h = +svg.match(/viewBox="0 0 (\d+) (\d+)"/)[2];
    const html = `<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>:root{${vars(tokens)}--font-body:${fonts.body};}
html,body{margin:0;background:var(--fig-bg)}#f{width:${w}px;padding:${PAD}px;background:var(--fig-bg)}${FIG_CSS}</style></head>
<body><div id="f">${svg}</div></body></html>`;
    await page.setViewportSize({ width: w + PAD * 2, height: h + PAD * 2 });
    await page.setContent(html, { waitUntil: 'networkidle' });
    await page.evaluate(() => document.fonts.ready);
    const file = path.join(OUT, `${name}${useDark ? '-dark' : ''}.png`);
    await page.locator('#f').screenshot({ path: file });
    sizes[name] = { w: w + PAD * 2, h: h + PAD * 2 };
    console.log('rendered', file);
  }
  // 界面设计稿：按设计稿原尺寸渲染（含设备边框）
  const BORDER = { bed: 12, phone: 9, desk: 10 };
  const jobs = Object.keys(SCREENS).flatMap((id) => [[id, true], [id, false]]);
  for (const [id, markers] of jobs) {
    const d = DEVICE[SCREENS[id].device];
    const w = d.w + BORDER[SCREENS[id].device] * 2;
    const html = `<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>html,body{margin:0;background:#fff}#f{padding:${PAD}px;width:${w}px;box-sizing:content-box}${SCREEN_CSS}.dev{max-width:none!important;width:${w}px;box-sizing:border-box;box-shadow:none}</style></head>
<body><div id="f">${screenHtml(id, { markers })}</div></body></html>`;
    await page.setViewportSize({ width: w + PAD * 2, height: 1200 });
    await page.setContent(html, { waitUntil: 'networkidle' });
    await page.evaluate(() => document.fonts.ready);
    const key = `scr-${id}${markers ? '' : '-clean'}`;
    const file = path.join(OUT, `${key}.png`);
    const box = await page.locator('#f').boundingBox();
    await page.locator('#f').screenshot({ path: file });
    sizes[key] = { w: Math.round(box.width), h: Math.round(box.height) };
    console.log('rendered', file);
  }
  // 图标（icons/ 下的 Lucide 图标，ISC 许可）：按色调渲染成透明底 PNG，供 PPT 使用
  const ICON_DIR = path.join(__dirname, 'icons');
  const TONES = { accent: tokens.accent, crit: tokens.crit, muted: tokens.muted, ondark: dark.accent };
  await page.setViewportSize({ width: 96, height: 96 });
  for (const f of fs.readdirSync(ICON_DIR).filter((x) => x.endsWith('.svg'))) {
    const svg = fs.readFileSync(path.join(ICON_DIR, f), 'utf8').replace(/<!--[\s\S]*?-->/, '');
    for (const [tone, color] of Object.entries(TONES)) {
      await page.setContent(`<!doctype html><html><head><style>html,body{margin:0;background:transparent}#f{width:96px;height:96px;color:${color}}#f svg{display:block;width:96px;height:96px}</style></head><body><div id="f">${svg}</div></body></html>`);
      const file = path.join(OUT, `icon-${path.basename(f, '.svg')}-${tone}${useDark ? '-dark' : ''}.png`);
      await page.locator('#f').screenshot({ path: file, omitBackground: true });
    }
  }
  console.log('rendered icons');
  if (!useDark) fs.writeFileSync(path.join(OUT, 'sizes.json'), JSON.stringify(sizes, null, 2));
  await browser.close();
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});

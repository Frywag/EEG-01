'use strict';
// 产品图 PPT（docs/产品图.pptx）：“硬件系统 · 组成与数据流转”，两页。版式、字体、配色与主方案 PPT 一致，主方案不受影响。
// 左：使用场景示意图（外部提供：docs/产品图/10-使用场景示意图-竖版.png、11-使用场景示意图-横版.png，各用一页）；
// 右：系统连接图（各系统的部件清单；每个传输方向一支箭头，旁边用色块标出传什么、怎么传；
// 总控系统分本地解码、云端解码两种方案，云端链路为虚线）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const OUT = path.join(__dirname, '..', '产品图.pptx');

const K = {
  ink: '16202B', muted: '566475', strong: '94A3B4', edge: '5B6979', white: 'FFFFFF', surface2: 'ECF0F4',
  accent: '1D58A6', new: '0A7A60', warn: '98600E', darkAccent: '7DA9EE', line: '404040',
};
const FONT = 'Microsoft YaHei';
const THEME = {
  name: '脑机接口产品方案',
  colors: {
    dk1: K.ink, lt1: K.white, dk2: K.muted, lt2: K.surface2, accent1: K.accent, accent2: K.new,
    accent3: K.warn, accent4: K.edge, accent5: K.strong, accent6: K.darkAccent, hlink: K.accent, folHlink: K.muted,
  },
};

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.333 × 7.5 英寸
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = '脑机接口辅助沟通产品 · 组成与数据流转';

const SW = 13.333;
const M = 0.5;
const CW = SW - 2 * M;
pres.defineSlideMaster({
  title: 'CONTENT',
  background: { color: K.white },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: M, y: 0.35, w: CW, h: 0.6, fontSize: 26, bold: true, color: K.ink, align: 'left', valign: 'middle', margin: 0 }, text: '' } }],
  slideNumber: { x: SW - 1.0, y: 7.1, w: 0.5, h: 0.28, fontSize: 9, color: K.muted, align: 'right' },
});

// ───────── 系统连接图（只画物理部件和它们之间的连接，不画内部算法），从 X0 画到右边距 ─────────
function systemDiagram(s, X0) {
  // 每个系统一个大框：标题 + 部件清单；每个传输方向单独一支箭头，旁边用色块列出传什么（数据 / 指令）和怎么传（连接方式）
  const XR = SW - M, W2 = XR - X0;
  const frame = (x, y, w, h, o = {}) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: K.white }, line: { color: o.color || K.line, width: o.lw || 1.25, dashType: o.dash ? 'dash' : 'solid' } });
  const block = (x, y, w, h, title, rows, o = {}) => s.addText([
    { text: title, options: { fontSize: o.size || 14, bold: true, color: K.ink, breakLine: rows.length > 0 } },
    ...rows.map((t, i) => ({ text: t, options: { fontSize: 11.5, color: K.ink, breakLine: i < rows.length - 1 } })),
  ], { x, y, w, h, fontFace: FONT, align: 'center', valign: o.valign || 'middle', margin: 0, lineSpacingMultiple: 1.12, isTextBox: true });
  // 色块：data 数据（蓝）、cmd 指令（橙）、link 连接方式（灰）
  const TAG = { data: { fill: 'DCE8F8', color: '1D4E8F' }, cmd: { fill: 'FBE6C8', color: '7A4E08' }, link: { fill: 'E6E9ED', color: '4A5664' } };
  const tw = (t) => [...t].reduce((a, c) => a + (/[\u0000-\u00ff]/.test(c) ? 0.077 : 0.148), 0) + 0.2;
  const TH = 0.25, TG = 0.06;
  const chip = (x, y, t, kind) => s.addText(t, { shape: pres.shapes.RECTANGLE, x, y, w: tw(t), h: TH, fill: { color: TAG[kind].fill }, line: { color: TAG[kind].fill, width: 0.5 },
    fontFace: FONT, fontSize: 10.5, bold: kind !== 'link', color: TAG[kind].color, align: 'center', valign: 'middle', margin: 0 });
  // 单向箭头：在 x 处从 y1 指向 y2（向上或向下），旁边一列色块 [[文字, 类型], ...]
  const arrow = (x, yTop, yBot, dir, tags, o = {}) => {
    s.addShape(pres.shapes.LINE, { x, y: yTop, w: 0, h: yBot - yTop, line: { color: K.line, width: 1.5, dashType: o.dash ? 'dash' : 'solid', ...(dir === 'down' ? { endArrowType: 'triangle' } : { beginArrowType: 'triangle' }) } });
    const hh = tags.length * TH + (tags.length - 1) * TG;
    let y = (yTop + yBot) / 2 - hh / 2;
    tags.forEach(([t, k]) => { chip(x + 0.1, y, t, k); y += TH + TG; });
  };
  const ENGINE = '自研「思语」解码引擎';

  // 第一行：① 采集系统、云服务器（可选，虚线）
  const yA = 1.15, hA = 0.85, wC = Math.max(2.0, W2 * 0.3), wA = W2 - wC - 0.4;
  frame(X0, yA, wA, hA);
  block(X0 + 0.12, yA + 0.05, wA - 0.24, hA - 0.1, '① 采集系统（电极帽）', ['10-20 标准电极帽 ＋ 脑电放大器 ＋', '蓝牙发射模块 ＋ 锂电池']);
  const xC = X0 + wA + 0.4;
  frame(xC, yA, wC, hA, { dash: true, lw: 1 });
  block(xC + 0.12, yA + 0.05, wC - 0.24, hA - 0.1, '云服务器（可选）', ['GPU 计算服务器']);

  // 第二行：② 总控系统（推车式一体机），内含方案 A、方案 B
  const yB = yA + hA + 0.9, hB = 1.6;
  frame(X0, yB, W2, hB);
  block(X0 + 0.12, yB + 0.09, W2 - 0.24, 0.76, '② 总控系统（推车式一体机）', ['解码主机（工控机）＋ 按键操作台 ＋ 蓝牙接收模块 ＋', 'Wi-Fi 热点模块 ＋ 4G/5G 通信模组（含天线）'], { valign: 'top' });
  const yS = yB + 0.94, hS = hB - 1.06, wS = (W2 - 0.24 - 0.15) / 2, xSB = X0 + 0.12 + wS + 0.15;
  frame(X0 + 0.12, yS, wS, hS, { lw: 1, color: K.edge });
  block(X0 + 0.18, yS + 0.03, wS - 0.12, hS - 0.06, '方案 A · 本地解码', [`本地部署${ENGINE}`], { size: 12.5 });
  frame(xSB, yS, wS, hS, { lw: 1, color: K.edge, dash: true });
  block(xSB + 0.06, yS + 0.03, wS - 0.12, hS - 0.06, '方案 B · 云端解码', [`云端部署${ENGINE}`], { size: 12.5 });

  // ① ⇄ ②：蓝牙
  const g1 = yA + hA, g2 = yB;
  arrow(X0 + 0.3, g1, g2, 'down', [['脑电数据', 'data'], ['设备状态', 'data'], ['蓝牙 5.x', 'link']]);
  arrow(X0 + 1.55, g1, g2, 'up', [['采集指令', 'cmd'], ['蓝牙 5.x', 'link']]);
  // 云服务器 ⇄ ②：4G/5G（虚线）
  arrow(xC + 0.08, g1, g2, 'up', [['脑电数据', 'data'], ['4G/5G', 'link']], { dash: true });
  arrow(XR - 0.92, g1, g2, 'down', [['解码结果', 'data'], ['4G/5G', 'link']], { dash: true });

  // 第三行：③ 监测主控屏（医护端）——装在一体机上、内部有线连接，紧接在总控系统下面
  // 第四行：④ 沟通交互屏（使用者端）——链路的最后一环；② → ④ 的箭头从右侧绕过 ③ 直达（Wi-Fi，不经过 ③）
  const a4 = XR - 1.38, g3 = yB + hB;
  const yD = g3 + 0.9, hD = 0.66, wD3 = a4 - 0.25 - X0;
  frame(X0, yD, wD3, hD);
  block(X0 + 0.12, yD + 0.04, wD3 - 0.24, hD - 0.08, '③ 监测主控屏 · 医护端', ['触摸显示屏 ＋ 视频 / 触摸接口']);
  arrow(X0 + 0.3, g3, yD, 'down', [['实时脑电', 'data'], ['解码结果', 'data'], ['视频线', 'link']]);
  arrow(X0 + 1.55, g3, yD, 'up', [['操控指令', 'cmd'], ['USB 线', 'link']]);
  const yE = yD + hD + 0.22, hE = 0.66;
  frame(X0, yE, W2, hE);
  block(X0 + 0.12, yE + 0.04, W2 - 0.24, hE - 0.08, '④ 沟通交互屏 · 使用者端', ['沟通显示屏 ＋ 提示扬声器 ＋ Wi-Fi 接收模块 ＋ 落地摇臂支架']);
  arrow(a4, g3, yE, 'down', [['解码结果', 'data'], ['提示音', 'data'], ['Wi-Fi 局域网', 'link']]);

  // 图例：放在标题行右侧
  const legend = [['数据', 'data'], ['指令', 'cmd'], ['连接方式', 'link']];
  const note = '虚线：可选的云端链路', nw = 2.0;
  let lx = XR - nw - legend.reduce((a, [t]) => a + tw(t) + 0.12, 0);
  const yL = 0.66 - TH / 2;
  legend.forEach(([t, k]) => { chip(lx, yL, t, k); lx += tw(t) + 0.12; });
  s.addText(note, { x: lx + 0.04, y: yL, w: nw - 0.04, h: TH, fontFace: FONT, fontSize: 10.5, color: K.muted, valign: 'middle', margin: 0 });
}

// ───────── 本页：左为使用场景示意图（外部提供，docs/产品图/），右为系统连接图；竖版、横版各一页 ─────────
// 框图从图片右侧 0.45 英寸处画到右边距
function systemPage(file, alt) {
  const s = pres.addSlide({ masterName: 'CONTENT' });
  s.addText('硬件系统 · 组成与数据流转', { placeholder: 'title' });
  const img = path.join(__dirname, '..', '产品图', file);
  const b = fs.readFileSync(img);
  const iw = b.readUInt32BE(16), ih = b.readUInt32BE(20);
  const tall = ih > iw;
  let w;
  if (tall) {
    // 竖图：裁掉上下留白（上 3.5%、下 6.5%，不碰到标注），显示高度与右侧框图一致，这样同样高度下更宽
    const cutT = 0.035, cutB = 0.065, hd = 5.82, hf = hd / (1 - cutT - cutB), wf = (hf * iw) / ih;
    s.addImage({ path: img, x: M, y: 1.13, w: wf, h: hf, sizing: { type: 'crop', x: 0, y: cutT * hf, w: wf, h: hd }, altText: alt });
    w = wf;
  } else {
    // 横图：宽 6.2 英寸，与右侧框图上下居中
    w = 6.2;
    const h = (w * ih) / iw;
    s.addImage({ path: img, x: M, y: (1.15 + 6.95) / 2 - h / 2, w, h, altText: alt });
  }
  systemDiagram(s, M + w + 0.4);
}
const ALT = '使用场景：使用者坐在护理躺椅上佩戴电极帽，看面前的沟通交互屏；后方是总控系统与监测主控屏，图上标注各系统之间的连接';
systemPage('10-使用场景示意图-竖版.png', `${ALT}（竖版）`);
systemPage('11-使用场景示意图-横版.png', `${ALT}（横版）`);

// ───────────────────────── 写出并写入主题 ─────────────────────────
// 与 build-pptx.js 相同：补上方案配色，把中文字体设为微软雅黑，删掉段落里多余的 <a:pPr>
async function finish() {
  await pres.writeFile({ fileName: OUT });
  const JSZip = require(require.resolve('jszip', { paths: [require.resolve('pptxgenjs')] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  const part = 'ppt/theme/theme1.xml';
  let xml = await zip.file(part).async('string');
  const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const scheme = `<a:clrScheme name="${THEME.name}">` + slots.map((k) => `<a:${k}><a:srgbClr val="${THEME.colors[k]}"/></a:${k}>`).join('') + '</a:clrScheme>';
  xml = xml
    .replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, scheme)
    .replace(/<a:ea typeface=""\/>/g, '<a:ea typeface="微软雅黑"/>')
    .replace(/<a:font script="Hans" typeface="[^"]*"\/>/g, '<a:font script="Hans" typeface="微软雅黑"/>')
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, `$1${THEME.name}"`);
  zip.file(part, xml);
  const pPr = /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>/g;
  for (const name of Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))) {
    const src = await zip.file(name).async('string');
    zip.file(name, src.replace(/<a:p>([\s\S]*?)<\/a:p>/g, (_, inner) => `<a:p>${inner.replace(pPr, (m, off) => (off === 0 ? m : ''))}</a:p>`));
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`已生成 ${path.relative(process.cwd(), OUT)}（${pres.slides.length} 页）`);
}

finish().catch((e) => {
  console.error(e);
  process.exit(1);
});

'use strict';
// 产品图 PPT（docs/产品图.pptx）：一页“硬件系统 · 组成与数据流转”。版式、字体、配色与主方案 PPT 一致，主方案不受影响。
// 左：整机渲染图（白底），引线指向四个模块的简介；右：系统连接图（各系统的部件清单；每个传输方向一支箭头，
// 旁边用色块标出传什么、怎么传；总控系统分本地解码、云端解码两种方案，云端链路为虚线）。
// 依赖：先运行 render-images.js（渲染图和标注点位置在 build/images/）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const IMG = path.join(__dirname, 'build', 'images');
const OUT = path.join(__dirname, '..', '产品图.pptx');
const META = JSON.parse(fs.readFileSync(path.join(IMG, 'meta.json'), 'utf8'));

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

// 放图（build/images/<name>.png，给 w 或 h 之一）；返回图框和把标注点换算到页面坐标的 at()
function pic(s, name, x, y, o) {
  const file = path.join(IMG, `${name}.png`);
  const b = fs.readFileSync(file);
  const iw = b.readUInt32BE(16), ih = b.readUInt32BE(20); // PNG 头
  const w = o.w ?? (o.h * iw) / ih, h = o.h ?? (o.w * ih) / iw;
  s.addImage({ path: file, x, y, w, h, altText: o.alt || '' });
  const anchors = (META[name] || {}).anchors || {};
  return { x, y, w, h, at: (k) => [x + anchors[k][0] * w, y + anchors[k][1] * h] };
}
function line(s, [x1, y1], [x2, y2], o = {}) {
  s.addShape(pres.shapes.LINE, {
    x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipV: (x2 - x1) * (y2 - y1) < 0,
    line: { color: o.color || K.edge, width: o.width || 1, dashType: o.dash || 'solid', ...(o.head ? { endArrowType: 'triangle' } : {}), ...(o.both ? { beginArrowType: 'triangle' } : {}) },
  });
}
function dot(s, [x, y]) {
  s.addShape(pres.shapes.OVAL, { x: x - 0.045, y: y - 0.045, w: 0.09, h: 0.09, fill: { color: K.ink }, line: { color: K.white, width: 1 } });
}
// 两行文字（粗体标题 + 灰色说明）
function lines(s, x, y, w, h, t, sub, o = {}) {
  const rs = [{ text: t, options: { fontSize: o.size || 13, bold: true, color: K.ink, breakLine: !!sub } }];
  if (sub) sub.split('\n').forEach((l, i, a) => rs.push({ text: l, options: { fontSize: o.sub || 10.5, color: K.muted, breakLine: i < a.length - 1 } }));
  s.addText(rs, { x, y, w, h, fontFace: FONT, align: o.align || 'left', valign: o.valign || 'top', margin: 0, lineSpacingMultiple: 1.08, isTextBox: true });
}

{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  s.addText('硬件系统 · 组成与数据流转', { placeholder: 'title' });

  // ───────── 左：整机图与模块简介（④ ① 在各自上方，③ 在图上方，② 在图下方） ─────────
  const im = pic(s, 'systemSlide', 0.6, 1.95, { h: 4.7, alt: '整机：电极帽、沟通交互屏、推车式一体机（总控系统与监测主控屏）' });
  // 标注：[模块, 说明, 文字框 x, y, w, 引线起点（文字框边上）, 标注点]
  const tag = (t, sub, x, y, w, from, to) => {
    lines(s, x, y, w, 0.62, t, sub);
    line(s, from, to);
    dot(s, to);
  };
  tag('④ 沟通交互屏', '平板，放在使用者面前', 0.5, 2.95, 1.6, [0.7, 3.52], im.at('tablet'));
  tag('① 采集系统', '电极帽，放大器集成在内', 1.75, 2.28, 2.0, [2.1, 2.86], im.at('headband'));
  tag('③ 监测主控屏', '一体机上：实时脑电与操控', 4.3, 1.15, 2.3, [4.5, 1.72], im.at('monitor'));
  tag('② 总控系统', '推车式一体机：解码主机＋按键操作台', 3.05, 6.72, 3.6, [3.25, 6.74], im.at('host'));

  // ───────── 右：系统连接图（只画物理部件和它们之间的连接，不画内部算法） ─────────
  // 每个系统一个大框：标题 + 部件清单；每个传输方向单独一支箭头，旁边用色块列出传什么（数据 / 指令）和怎么传（连接方式）
  const X0 = 6.45, XR = SW - M, W2 = XR - X0;
  const frame = (x, y, w, h, o = {}) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: K.white }, line: { color: o.color || K.line, width: o.lw || 1.25, dashType: o.dash ? 'dash' : 'solid' } });
  const block = (x, y, w, h, title, rows, o = {}) => s.addText([
    { text: title, options: { fontSize: o.size || 13, bold: true, color: K.ink, breakLine: rows.length > 0 } },
    ...rows.map((t, i) => ({ text: t, options: { fontSize: 10.5, color: K.ink, breakLine: i < rows.length - 1 } })),
  ], { x, y, w, h, fontFace: FONT, align: 'left', valign: 'top', margin: 0, lineSpacingMultiple: 1.12, isTextBox: true });
  // 色块：data 数据（蓝）、cmd 指令（橙）、link 连接方式（灰）
  const TAG = { data: { fill: 'DCE8F8', color: '1D4E8F' }, cmd: { fill: 'FBE6C8', color: '7A4E08' }, link: { fill: 'E6E9ED', color: '4A5664' } };
  const tw = (t) => [...t].reduce((a, c) => a + (/[\u0000-\u00ff]/.test(c) ? 0.072 : 0.138), 0) + 0.18;
  const TH = 0.23, TG = 0.06;
  const chip = (x, y, t, kind) => s.addText(t, { shape: pres.shapes.RECTANGLE, x, y, w: tw(t), h: TH, fill: { color: TAG[kind].fill }, line: { color: TAG[kind].fill, width: 0.5 },
    fontFace: FONT, fontSize: 10, bold: kind !== 'link', color: TAG[kind].color, align: 'center', valign: 'middle', margin: 0 });
  // 单向箭头：在 x 处从 y1 指向 y2（向上或向下），旁边一列色块 [[文字, 类型], ...]
  const arrow = (x, yTop, yBot, dir, tags, o = {}) => {
    s.addShape(pres.shapes.LINE, { x, y: yTop, w: 0, h: yBot - yTop, line: { color: K.line, width: 1.5, dashType: o.dash ? 'dash' : 'solid', ...(dir === 'down' ? { endArrowType: 'triangle' } : { beginArrowType: 'triangle' }) } });
    const hh = tags.length * TH + (tags.length - 1) * TG;
    let y = (yTop + yBot) / 2 - hh / 2;
    tags.forEach(([t, k]) => { chip(x + 0.1, y, t, k); y += TH + TG; });
  };
  const ENGINE = '自研「思语」解码引擎';

  // 第一行：① 采集系统、云服务器（可选，虚线）
  const yA = 1.15, hA = 0.86, wA = 4.0;
  frame(X0, yA, wA, hA);
  block(X0 + 0.12, yA + 0.09, wA - 0.24, hA - 0.12, '① 采集系统（电极帽）', ['10-20 标准电极帽 ＋ 脑电放大器 ＋', '蓝牙发射模块 ＋ 锂电池']);
  const xC = X0 + wA + 0.4, wC = XR - xC;
  frame(xC, yA, wC, hA, { dash: true, lw: 1 });
  block(xC + 0.12, yA + 0.09, wC - 0.24, hA - 0.12, '云服务器（可选）', ['GPU 计算服务器'], { size: 12.5 });

  // 第二行：② 总控系统（推车式一体机），内含方案 A、方案 B
  const yB = yA + hA + 1.0, hB = 1.6;
  frame(X0, yB, W2, hB);
  block(X0 + 0.12, yB + 0.09, W2 - 0.24, 0.7, '② 总控系统（推车式一体机）', ['解码主机（工控机）＋ 按键操作台 ＋ 蓝牙接收模块 ＋', 'Wi-Fi 热点模块 ＋ 4G/5G 通信模组（含天线）']);
  const yS = yB + 0.86, hS = hB - 0.98, wS = (W2 - 0.24 - 0.15) / 2, xSB = X0 + 0.12 + wS + 0.15;
  frame(X0 + 0.12, yS, wS, hS, { lw: 1, color: K.edge });
  block(X0 + 0.24, yS + 0.07, wS - 0.24, hS - 0.1, '方案 A · 本地解码', [`本地部署${ENGINE}`], { size: 11.5 });
  frame(xSB, yS, wS, hS, { lw: 1, color: K.edge, dash: true });
  block(xSB + 0.12, yS + 0.07, wS - 0.24, hS - 0.1, '方案 B · 云端解码', [`云端部署${ENGINE}`], { size: 11.5 });

  // ① ⇄ ②：蓝牙
  const g1 = yA + hA, g2 = yB;
  arrow(X0 + 0.3, g1, g2, 'down', [['脑电数据', 'data'], ['设备状态', 'data'], ['蓝牙 5.x', 'link']]);
  arrow(X0 + 1.55, g1, g2, 'up', [['采集指令', 'cmd'], ['蓝牙 5.x', 'link']]);
  // 云服务器 ⇄ ②：4G/5G（虚线）
  arrow(xC + 0.2, g1, g2, 'up', [['脑电数据', 'data'], ['4G/5G', 'link']], { dash: true });
  arrow(xC + 1.12, g1, g2, 'down', [['解码结果', 'data'], ['4G/5G', 'link']], { dash: true });

  // 第三行：③ 监测主控屏、④ 沟通交互屏
  const yD = yB + hB + 1.0, hD = 0.86, gD = 0.2, wD = (W2 - gD) / 2, xD4 = X0 + wD + gD;
  frame(X0, yD, wD, hD);
  block(X0 + 0.12, yD + 0.09, wD - 0.24, hD - 0.12, '③ 监测主控屏', ['触摸显示屏 ＋ 视频 / 触摸接口'], { size: 12.5 });
  frame(xD4, yD, wD, hD);
  block(xD4 + 0.12, yD + 0.09, wD - 0.24, hD - 0.12, '④ 沟通交互屏', ['沟通显示屏 ＋ 提示扬声器 ＋', 'Wi-Fi 接收模块 ＋ 落地摇臂支架'], { size: 12.5 });
  const g3 = yB + hB, g4 = yD;
  arrow(X0 + 0.3, g3, g4, 'down', [['实时脑电', 'data'], ['解码结果', 'data'], ['视频线', 'link']]);
  arrow(X0 + 1.55, g3, g4, 'up', [['操控指令', 'cmd'], ['USB 线', 'link']]);
  arrow(xD4 + 0.3, g3, g4, 'down', [['解码结果', 'data'], ['提示音', 'data'], ['Wi-Fi 局域网', 'link']]);

  // 图例
  const yL = yD + hD + 0.2;
  let lx = X0;
  [['数据', 'data'], ['指令', 'cmd'], ['连接方式', 'link']].forEach(([t, k]) => { chip(lx, yL, t, k); lx += tw(t) + 0.12; });
  s.addText('虚线：可选的云端链路', { x: lx + 0.05, y: yL, w: 2.4, h: TH, fontFace: FONT, fontSize: 10, color: K.muted, valign: 'middle', margin: 0 });
}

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

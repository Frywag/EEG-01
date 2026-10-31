'use strict';
// 产品图 PPT（docs/产品图.pptx）：一页“硬件系统 · 组成与数据流转”。版式、字体、配色与主方案 PPT 一致，主方案不受影响。
// 左：整机渲染图（白底），引线指向四个模块的简介；右：数据流转图（传统框图，箭头上写传输内容和连接方式，虚线为可选）。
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

  // ───────── 右：数据流转图 ─────────
  const X0 = 6.8, W2 = 4.1, cx = X0 + W2 / 2, X2 = X0 + W2;
  const frame = (x, y, w, h, o = {}) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: K.white }, line: { color: K.line, width: o.lw || 1.25, dashType: o.dash ? 'dash' : 'solid' } });
  const step = (x, y, w, t) => s.addText(t, { shape: pres.shapes.RECTANGLE, x, y, w, h: 0.34, fill: { color: K.surface2 }, line: { color: '7F8B99', width: 0.75 },
    fontFace: FONT, fontSize: 12, bold: true, color: K.ink, align: 'center', valign: 'middle', margin: 0 });
  // 箭头上的说明：白底盖住线段；黑字为传输内容，灰字为连接方式
  const say = (x, y, w, what, how, align = 'left') => s.addText([
    ...what.map((t) => ({ text: t, options: { fontSize: 10.5, bold: true, color: K.ink, breakLine: true } })),
    { text: how, options: { fontSize: 10.5, color: K.muted } },
  ], { x, y, w, h: 0.19 * (what.length + 1) + 0.06, fontFace: FONT, align, valign: 'middle', margin: 0, lineSpacingMultiple: 1.0, isTextBox: true, ...(align === 'center' ? { fill: { color: K.white } } : {}) });
  const ink = { color: K.line, width: 1.5 };

  // ① 采集系统 → ② 总控系统
  frame(X0, 1.15, W2, 0.68);
  lines(s, X0 + 0.12, 1.15, W2 - 1.55, 0.68, '① 采集系统', '电极帽 · 放大器集成在后部', { valign: 'middle' });
  step(X2 - 1.37, 1.15 + 0.17, 1.25, '信号采集');
  line(s, [cx, 1.83], [cx, 2.5], { ...ink, head: true });
  say(cx + 0.14, 1.9, 2.4, ['用户脑电信号'], '蓝牙无线（电极帽不接线）');

  // ② 总控系统（推车式一体机）：解码主机 + 按键操作台
  const y2 = 2.5, h2 = 1.45, y2b = y2 + h2;
  frame(X0, y2, W2, h2);
  lines(s, X0 + 0.12, y2 + 0.08, W2 - 0.24, 0.55, '② 总控系统（推车式一体机）', '解码主机（工控机）＋按键操作台（开始键启动一轮识别）', { size: 14 });
  const sw = 1.1, sg = (W2 - 0.3 - 3 * sw) / 2;
  ['预处理', '特征提取', '解码模型'].forEach((t, i) => {
    const x = X0 + 0.15 + i * (sw + sg);
    step(x, y2b - 0.5, sw, t);
    if (i < 2) line(s, [x + sw, y2b - 0.33], [x + sw + sg, y2b - 0.33], { ...ink, head: true });
  });

  // 云服务器（可选）
  const cX = 11.55, cW = SW - M - cX;
  frame(cX, y2, cW, h2, { dash: true, lw: 1 });
  lines(s, cX + 0.1, y2 + 0.08, cW - 0.18, h2 - 0.12, '云服务器', '可选：云端完成\n预处理到解码\n\n4G / Wi-Fi', { size: 12.5, sub: 10 });
  const ay = y2 + h2 / 2;
  line(s, [X2, ay], [cX, ay], { ...ink, dash: 'dash', head: true, both: true });
  lines(s, X2, ay - 0.27, cX - X2, 0.24, '脑电数据', null, { size: 10, align: 'center', valign: 'middle' });
  lines(s, X2, ay + 0.04, cX - X2, 0.24, '解码结果', null, { size: 10, align: 'center', valign: 'middle' });

  // 两块屏：③ 监测主控屏、④ 沟通交互屏（各自接 ② 的输出）
  const y3 = 5.5, h3 = 1.3, g3 = 0.2, w3 = (W2 - g3) / 2;
  const screen = (x, t, sub) => {
    frame(x, y3, w3, h3);
    lines(s, x + 0.1, y3 + 0.08, w3 - 0.2, 0.55, t, sub, { size: 12.5 });
    step(x + 0.2, y3 + h3 - 0.46, w3 - 0.4, '输出');
  };
  const c3 = X0 + w3 / 2, c4 = X2 - w3 / 2;
  line(s, [c3, y2b], [c3, y3], { ...ink, head: true, both: true });
  line(s, [c4, y2b], [c4, y3], { ...ink, head: true });
  say(c3 - w3 / 2 - 0.05, y2b + 0.3, w3 + 0.1, ['↓ 实时波形、电极状态、概率', '↑ 操控指令'], '一体机内部连接', 'center');
  say(c4 - w3 / 2 - 0.05, y2b + 0.3, w3 + 0.1, ['语句与提示音', '前 3 条选项、确认问题、结果'], 'Wi-Fi 局域网', 'center');
  screen(X0, '③ 监测主控屏', '大屏 · 实时脑电与操控');
  screen(X2 - w3, '④ 沟通交互屏', '平板 · 在使用者面前');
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

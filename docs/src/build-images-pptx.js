'use strict';
// 把产品图（docs/产品图/ 的六张）做成 PPT 页，输出 docs/产品图.pptx；版式、字体、配色与主方案 PPT 一致，主方案不受影响。
// 影棚渲染图用四边淡出的版本，页面底色与图片背景相同，图和页面连成一片；
// 结构标注和数据流转两页在同样的渲染图上用 PPT 原生文字和线条重画，字更大，也可直接修改。
// 依赖：先运行 render-images.js（渲染图和标注点位置在 build/images/）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const { HEADBAND_LABELS, WORKSTATION_LABELS } = require('./product/labels');

const IMG = path.join(__dirname, 'build', 'images');
const OUT = path.join(__dirname, '..', '产品图.pptx');
const META = JSON.parse(fs.readFileSync(path.join(IMG, 'meta.json'), 'utf8'));

const K = {
  ink: '16202B', muted: '566475', strong: '94A3B4', edge: '5B6979', white: 'FFFFFF', surface2: 'ECF0F4',
  accent: '1D58A6', new: '0A7A60', warn: '98600E', darkAccent: '7DA9EE',
};
const BG = META.bg || {}; // 各影棚渲染图的背景色（render-images.js 取样）
const studio = BG.system || 'E5E8EB';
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
pres.title = '脑机接口辅助沟通产品 · 产品图';

const SW = 13.333;
const M = 0.5;
const CW = SW - 2 * M;
const title = { placeholder: { options: { name: 'title', type: 'title', x: M, y: 0.35, w: CW, h: 0.6, fontSize: 26, bold: true, color: K.ink, align: 'left', valign: 'middle', margin: 0 }, text: '' } };
const slideNumber = { x: SW - 1.0, y: 7.1, w: 0.5, h: 0.28, fontSize: 9, color: K.muted, align: 'right' };
const darkTitle = { placeholder: { options: { ...title.placeholder.options, color: K.white }, text: '' } };
pres.defineSlideMaster({ title: 'CONTENT', background: { color: K.white }, objects: [title], slideNumber });
pres.defineSlideMaster({ title: 'STUDIO', background: { color: studio }, objects: [title], slideNumber });
pres.defineSlideMaster({ title: 'DARK', background: { color: BG.headbandHero || '0C1016' }, objects: [darkTitle], slideNumber: { ...slideNumber, color: K.strong } });

// master：CONTENT 白底；STUDIO 与浅色影棚图同底色；DARK 与深色影棚图同底色
function addSlide(t, master = 'CONTENT') {
  const s = pres.addSlide({ masterName: master });
  s.addText(t, { placeholder: 'title' });
  return s;
}
// 放图（build/images/<name>.png；给 w 或 h 之一，cx 给出时水平居中）；返回图框和把标注点换算到页面坐标的 at()
function pic(s, name, x, y, o) {
  const file = path.join(IMG, `${name}.png`);
  const b = fs.readFileSync(file);
  const iw = b.readUInt32BE(16), ih = b.readUInt32BE(20); // PNG 头
  const w = o.w ?? (o.h * iw) / ih, h = o.h ?? (o.w * ih) / iw;
  if (o.cx !== undefined) x = o.cx - w / 2;
  s.addImage({ path: file, x, y, w, h, altText: o.alt || '' });
  const anchors = (META[o.meta || name] || {}).anchors || {};
  return { x, y, w, h, at: (k) => [x + anchors[k][0] * w, y + anchors[k][1] * h] };
}
// 中文按字号计宽，西文按 0.55 倍（英寸）
function textWidth(str, pt) {
  let w = 0;
  for (const ch of String(str)) w += /[\u0000-ÿ]/.test(ch) ? pt * 0.55 : pt;
  return w / 72;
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
// 结构标注：标注分左右两列（labels 见 product/labels.js），按标注点高低排开、互不重叠；引线从文字指向标注点
function callouts(s, im, labels, { L, R, top, bottom }) {
  const T = 13, S = 10.5;
  for (const side of ['L', 'R']) {
    const [x0, x1] = side === 'L' ? L : R, cw = x1 - x0;
    const items = labels.filter((l) => l[1] === side).map(([k, , t, sub]) => {
      const n = sub ? Math.ceil((textWidth(sub, S) * 1.04) / cw) : 0;
      return { t, sub, a: im.at(k), h: 0.27 + n * 0.2 };
    }).sort((p, q) => p.a[1] - q.a[1]);
    // 标题中线放在标注点高度，往下推开避免重叠；超出底边则整体上移
    let last = top;
    items.forEach((it) => { it.y = Math.max(it.a[1], last); last = it.y + it.h + 0.08; });
    const over = last - 0.08 - bottom;
    if (over > 0) {
      items[items.length - 1].y -= over;
      for (let i = items.length - 2; i >= 0; i--) items[i].y = Math.min(items[i].y, items[i + 1].y - items[i].h - 0.08);
    }
    items.forEach((it) => {
      const runs = [{ text: it.t, options: { fontSize: T, bold: true, color: K.ink, breakLine: !!it.sub } }];
      if (it.sub) runs.push({ text: it.sub, options: { fontSize: S, color: K.muted } });
      s.addText(runs, { x: x0, y: it.y - 0.135, w: cw, h: it.h, fontFace: FONT, align: side === 'L' ? 'right' : 'left', valign: 'top', margin: 0, lineSpacingMultiple: 1.05, isTextBox: true });
      const ex = side === 'L' ? x1 + 0.08 : x0 - 0.08, ex2 = ex + (side === 'L' ? 0.18 : -0.18);
      line(s, [ex, it.y], [ex2, it.y]);
      line(s, [ex2, it.y], it.a);
      dot(s, it.a);
    });
  }
}
// 要点列表：每条为 [标题, 说明]，标题加粗
function points(s, items, x, y, w, h, o = {}) {
  const runs = [];
  items.forEach(([t, d], i) => {
    runs.push({ text: t, options: { fontSize: o.size || 15, bold: true, color: o.head || K.ink, breakLine: true, paraSpaceAfter: 2 } });
    runs.push({ text: d, options: { fontSize: o.sub || 12.5, color: o.color || K.ink, breakLine: i < items.length - 1, paraSpaceAfter: o.gap ?? 14 } });
  });
  s.addText(runs, { x, y, w, h, fontFace: FONT, valign: 'top', margin: 0, lineSpacingMultiple: 1.12, isTextBox: true });
}
function circle(s, cx, cy, d, label) {
  s.addText(label, {
    shape: pres.shapes.OVAL, x: cx - d / 2, y: cy - d / 2, w: d, h: d, fill: { color: K.accent }, line: { color: K.white, width: 1.5 },
    fontFace: FONT, fontSize: 13, bold: true, color: K.white, align: 'center', valign: 'middle', margin: 0,
  });
}

// ───────────────────────── 1 整机 ─────────────────────────
{
  const s = addSlide('硬件系统 · 整机', 'STUDIO');
  const im = pic(s, 'ppt-system', 0.45, 1.2, { h: 5.85, meta: 'system' });
  [['1', 'headband'], ['2', 'host'], ['3', 'monitor'], ['4', 'tablet']].forEach(([n, k]) => {
    const [x, y] = im.at(k);
    s.addShape(pres.shapes.LINE, { x, y: y - 0.3, w: 0, h: 0.3, line: { color: K.ink, width: 1 } });
    s.addShape(pres.shapes.OVAL, { x: x - 0.04, y: y - 0.04, w: 0.08, h: 0.08, fill: { color: K.ink }, line: { color: K.white, width: 0.75 } });
    circle(s, x, y - 0.48, 0.38, n);
  });
  const lx = 7.6, lw = SW - M - lx;
  [
    ['采集系统', '电极帽，放大器集成在后部核心模块；用蓝牙无线连接总控系统，没有数据线'],
    ['总控系统', '推车式工作站：底部是解码主机（工控机），台面是按键操控区，按开始键开始一轮识别'],
    ['一体屏', '装在总控系统上，实时显示脑电并用来操控（触摸屏）'],
    ['平板', '装在移动支架上，放在使用者面前，显示语句、确认问题和结果'],
  ].forEach(([t, d], i) => {
    const y = 1.45 + i * 1.32;
    circle(s, lx + 0.19, y + 0.2, 0.38, String(i + 1));
    points(s, [[t, d]], lx + 0.55, y, lw - 0.55, 1.2, { size: 16, sub: 13 });
  });
}

// ───────────────────────── 2 采集电极帽 ─────────────────────────
{
  const s = addSlide('硬件系统 · 采集电极帽', 'DARK');
  pic(s, 'ppt-headbandHero', 0.45, 1.2, { h: 5.85 });
  points(s, [
    ['碳纤维帽壳 + 陶瓷外骨架', '帽壳贴合头型；白色陶瓷支架（香槟金包边）把各电极连成网，主干嵌青色导光条'],
    ['19 个电极舱', '按国际 10-20 系统排布；外侧透镜发光表示接触良好，内侧是弹簧多针干电极，不用导电膏'],
    ['后部核心模块', '放大器、模数转换、无线发送、电池都在里面；下方是调节旋钮'],
    ['耳部模块', '两侧各一个，作参考 / 接地电极，内置无线天线'],
    ['前额状态窗', '透明外壳下可见电路，灯条显示整体信号质量'],
    ['无线与充电', '蓝牙连接总控系统；USB-C 充电，也可挂在总控系统的充电支架上'],
  ], 7.35, 1.3, SW - M - 7.35, 5.7, { gap: 12, head: K.white, color: 'C9D3DE' });
}

// ───────────────────────── 3 采集电极帽结构 ─────────────────────────
{
  const s = addSlide('硬件系统 · 采集电极帽结构');
  const im = pic(s, 'headband', 0, 1.15, { h: 5.9, cx: SW / 2 });
  callouts(s, im, HEADBAND_LABELS, { L: [M, im.x - 0.45], R: [im.x + im.w + 0.45, SW - M], top: 1.2, bottom: 7.0 });
}

// ───────────────────────── 4 总控系统 ─────────────────────────
{
  const s = addSlide('硬件系统 · 总控系统', 'STUDIO');
  pic(s, 'ppt-workstation', 0.9, 1.2, { h: 5.85 });
  points(s, [
    ['推车式工作站', '带刹车的脚轮，可推到床旁；四周有把手'],
    ['解码主机（工控机）', '在底部机箱里，运行预处理、特征提取、解码模型；内置蓝牙接收和 Wi-Fi'],
    ['按键操控台', '开始键：开始一轮识别；功能键：校准、暂停、结束、记录；另有旋钮和状态小屏'],
    ['一体屏', '脑电实时显示与操控（触摸屏）'],
    ['电极帽充电支架', '不用时挂放电极帽并充电'],
  ], 6.3, 1.45, SW - M - 6.3, 5.5, { gap: 16 });
}

// ───────────────────────── 5 总控系统结构 ─────────────────────────
{
  const s = addSlide('硬件系统 · 总控系统结构', 'STUDIO');
  const im = pic(s, 'ppt-workstation', 0, 1.1, { h: 5.95, cx: SW / 2, meta: 'workstation' });
  callouts(s, im, WORKSTATION_LABELS, { L: [M, im.x - 0.35], R: [im.x + im.w + 0.35, SW - M], top: 1.2, bottom: 7.0 });
}

// ───────────────────────── 6 数据流转 ─────────────────────────
// 四个模块（③ 一体屏在总控系统里）+ 可选的云服务器；箭头上方写传输内容（黑），下方写连接方式（灰）；虚线为可选
{
  const s = addSlide('硬件系统 · 数据流转');
  const frame = (x, y, w, h, dash) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: K.white }, line: { color: '404040', width: dash ? 1 : 1.25, dashType: dash ? 'dash' : 'solid' } });
  const head = (x, y, w, t, sub, size = 14) => s.addText([
    { text: t, options: { fontSize: size, bold: true, color: K.ink, breakLine: true } },
    { text: sub, options: { fontSize: 10.5, color: K.muted } },
  ], { x, y, w, h: 0.55, fontFace: FONT, valign: 'top', margin: 0, lineSpacingMultiple: 1.05, isTextBox: true });
  const tag = (x, y, w, t) => s.addText(t, { shape: pres.shapes.RECTANGLE, x, y, w, h: 0.32, fill: { color: K.surface2 }, line: { color: '7F8B99', width: 0.75 },
    fontFace: FONT, fontSize: 12, bold: true, color: K.ink, align: 'center', valign: 'middle', margin: 0 });
  // 箭头说明：lines 为 [文字, 'b' 黑 / 'm' 灰]
  const say = (x, y, w, h, lines, align = 'center', valign = 'bottom') => s.addText(lines.map(([t, k], i) => ({
    text: t, options: { fontSize: k === 'b' ? 11.5 : 10.5, bold: k === 'b', color: k === 'b' ? K.ink : K.muted, breakLine: i < lines.length - 1 },
  })), { x, y, w, h, fontFace: FONT, align, valign, margin: 0, lineSpacingMultiple: 1.05, isTextBox: true });
  const ink = { color: '404040', width: 1.5 };

  const top = 2.15, bot = 6.35, mid = 4.2;
  const A = [M, 2.85], B = [A[0] + A[1] + 1.45, 4.45], D = [B[0] + B[1] + 1.45, 2.13]; // [x, w]
  // ① 采集系统
  frame(A[0], top, A[1], bot - top);
  head(A[0] + 0.12, top + 0.1, A[1] - 0.24, '① 采集系统', '电极帽 · 放大器集成在后部核心模块');
  pic(s, 'headband', 0, 2.95, { h: 2.55, cx: A[0] + A[1] / 2 });
  tag(A[0] + 0.3, bot - 0.5, A[1] - 0.6, '信号采集');
  // ② 总控系统
  frame(B[0], top, B[1], bot - top);
  head(B[0] + 0.12, top + 0.1, B[1] - 0.24, '② 总控系统（推车式工作站）', '解码主机（工控机）+ 按键 + 一体屏');
  pic(s, 'workstationThumb', 0, 2.95, { h: 3.25, cx: B[0] + 0.95 });
  const ix = B[0] + 1.85, iw = B[0] + B[1] - 0.12 - ix;
  const h1 = 2.78, h1b = 4.52, h2 = 5.15;
  s.addShape(pres.shapes.RECTANGLE, { x: ix, y: h1, w: iw, h: h1b - h1, fill: { type: 'none' }, line: { color: '404040', width: 1 } });
  head(ix + 0.1, h1 + 0.06, iw - 0.2, '解码主机 + 按键', '按键：开始一轮识别', 12.5);
  ['预处理', '特征提取', '解码模型'].forEach((t, i) => {
    const y = h1 + 0.58 + i * 0.38;
    tag(ix + 0.35, y, iw - 0.7, t);
    if (i < 2) line(s, [ix + iw / 2, y + 0.32], [ix + iw / 2, y + 0.38], { ...ink, head: true });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: ix, y: h2, w: iw, h: bot - 0.1 - h2, fill: { type: 'none' }, line: { color: '404040', width: 1 } });
  head(ix + 0.1, h2 + 0.05, iw - 0.2, '③ 一体屏', '脑电实时显示与操控（触摸屏）', 12.5);
  tag(ix + 0.35, bot - 0.48, iw - 0.7, '输出');
  line(s, [ix + 0.25, h1b], [ix + 0.25, h2], { ...ink, head: true, both: true });
  say(ix + 0.4, h1b + 0.02, iw - 0.4, h2 - h1b - 0.04, [['↓ 波形、电极状态、概率', 'b'], ['↑ 操控指令', 'b'], ['主机内部连接', 'm']], 'left', 'middle');
  // ④ 平板
  frame(D[0], top, D[1], bot - top);
  head(D[0] + 0.12, top + 0.1, D[1] - 0.24, '④ 解码结果显示', '平板，给使用者看');
  pic(s, 'tabletThumb', 0, 2.95, { h: 2.6, cx: D[0] + D[1] / 2 });
  tag(D[0] + 0.3, bot - 0.5, D[1] - 0.6, '输出');
  // 箭头：① → ②、② → ④
  line(s, [A[0] + A[1], mid], [B[0], mid], { ...ink, head: true });
  say(A[0] + A[1] + 0.05, mid - 0.9, 1.35, 0.82, [['用户脑电信号', 'b'], ['已放大、数字化，', 'm'], ['带时间戳', 'm']]);
  say(A[0] + A[1] + 0.05, mid + 0.1, 1.35, 0.6, [['无线：蓝牙', 'b'], ['电极帽没有数据线', 'm']], 'center', 'top');
  line(s, [B[0] + B[1], mid], [D[0], mid], { ...ink, head: true });
  say(B[0] + B[1] + 0.05, mid - 1.1, 1.35, 1.02, [['提示语句、提示音', 'b'], ['前 3 条选项', 'b'], ['确认问题、结果', 'b']]);
  say(B[0] + B[1] + 0.05, mid + 0.1, 1.35, 0.6, [['Wi-Fi', 'b'], ['主机热点或院内网', 'm']], 'center', 'top');
  // 云服务器（可选）
  const cx = B[0] + B[1] / 2;
  frame(cx - 1.7, 1.12, 3.4, 0.56, true);
  s.addText([{ text: '云服务器（可选）', options: { fontSize: 13, bold: true, color: K.ink, breakLine: true } }, { text: '可在云端完成预处理到解码', options: { fontSize: 10.5, color: K.muted } }],
    { x: cx - 1.6, y: 1.14, w: 3.2, h: 0.52, fontFace: FONT, align: 'center', valign: 'middle', margin: 0, lineSpacingMultiple: 1.0, isTextBox: true });
  line(s, [cx - 0.9, 1.68], [cx - 0.9, top], { ...ink, dash: 'dash', head: true, both: true });
  say(cx - 0.75, 1.7, 3.6, 0.44, [['↑ 脑电数据（加密）　↓ 解码结果', 'b'], ['4G / 5G 或院内网络', 'm']], 'left', 'middle');
  // 说明
  s.addText([
    { text: '流程：', options: { fontSize: 11.5, color: K.ink } },
    { text: '信号采集', options: { fontSize: 11.5, bold: true, color: K.ink } },
    { text: '（①）→ ', options: { fontSize: 11.5, color: K.ink } },
    { text: '预处理 → 特征提取 → 解码模型', options: { fontSize: 11.5, bold: true, color: K.ink } },
    { text: '（②）→ ', options: { fontSize: 11.5, color: K.ink } },
    { text: '输出', options: { fontSize: 11.5, bold: true, color: K.ink } },
    { text: '（③ ④）', options: { fontSize: 11.5, color: K.ink, breakLine: true } },
    { text: '箭头上方为传输内容，下方灰字为连接方式；实线为必选连接，虚线为可选的云端处理。', options: { fontSize: 10.5, color: K.muted } },
  ], { x: M, y: 6.48, w: CW, h: 0.5, fontFace: FONT, valign: 'top', margin: 0, lineSpacingMultiple: 1.1, isTextBox: true });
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

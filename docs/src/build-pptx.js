'use strict';
// 生成产品方案 PPT：硬件系统（组成、采集头环、放大器、PC 端与照护按键）→ 运行机制 → 功能 → 版本规划。
// 产品图由 render-product.js 用三维模型渲染（build/product-*.png，标注点位置在 build/product.json）；
// 其余图形用原生形状绘制，可在 PowerPoint 中直接修改。
// 依赖：先运行 render-figures.js（图标）和 render-product.js（产品图）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const OUT = path.join(__dirname, '..', '脑机接口产品方案.pptx');
const BUILD = path.join(__dirname, 'build');
const ART = JSON.parse(fs.readFileSync(path.join(BUILD, 'product.json'), 'utf8'));

const DECK = {
  title: '脑机接口辅助沟通产品方案',
  subtitle: '硬件系统 · 运行机制 · 功能 · 版本规划',
  tagline: 'EEG + 言语想象',
  date: '2026 年 10 月 29 日',
};

// 第一期需求语句：按“基本、优先”排序，取前 4–6 条
const NEEDS = ['我身体不舒服', '我想上厕所', '我渴了', '我饿了', '我要坐起来', '我要吃药', '我累了', '我困了'];

// 配色取自 theme.js（浅色），十六进制不带 #
const K = {
  ink: '16202B', muted: '566475', line: 'D5DCE4', strong: '94A3B4', edge: '5B6979', white: 'FFFFFF',
  surface2: 'ECF0F4', accent: '1D58A6', accentSoft: 'E1EAF7', warn: '98600E', warnSoft: 'F7ECD8',
  new: '0A7A60', newSoft: 'DEF2EA', crit: 'B3302A', dark: '16202B', darkPanel: '1E2A38', darkAccent: '7DA9EE',
  ok: '18B07A', screen: 'F3F5F8',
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
pres.title = DECK.title;
pres.subject = DECK.subtitle;

const SW = 13.333;
const M = 0.5; // 左右边距
const CW = SW - 2 * M;

// ───────────────────────── 版式 ─────────────────────────
pres.defineSlideMaster({
  title: 'COVER',
  background: { color: K.dark },
  objects: [
    { placeholder: { options: { name: 'title', type: 'title', x: 0.9, y: 2.75, w: 7.0, h: 1.0, fontSize: 40, bold: true, color: K.white, align: 'left', valign: 'middle', margin: 0 }, text: '' } },
    { placeholder: { options: { name: 'subtitle', type: 'body', x: 0.9, y: 3.8, w: 7.0, h: 0.55, fontSize: 20, color: 'C9D3DE', align: 'left', valign: 'middle', margin: 0 }, text: '' } },
  ],
});
pres.defineSlideMaster({
  title: 'CONTENT',
  background: { color: K.white },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: M, y: 0.35, w: CW, h: 0.6, fontSize: 26, bold: true, color: K.ink, align: 'left', valign: 'middle', margin: 0 }, text: '' } }],
  slideNumber: { x: SW - 1.0, y: 7.1, w: 0.5, h: 0.28, fontSize: 9, color: K.strong, align: 'right' },
});

function addSlide(title) {
  const s = pres.addSlide({ masterName: 'CONTENT' });
  s.addText(title, { placeholder: 'title' });
  return s;
}

// ───────────────────────── 文字 ─────────────────────────
// 行内标记：**加粗**
function runs(str, o = {}) {
  const base = { fontSize: o.size || 14, color: o.color || K.ink };
  if (o.bold) base.bold = true;
  const out = [];
  const re = /\*\*(.+?)\*\*/g;
  let last = 0, m;
  while ((m = re.exec(str))) {
    if (m.index > last) out.push({ text: str.slice(last, m.index), options: { ...base } });
    out.push({ text: m[1], options: { ...base, bold: true, color: o.boldColor || K.ink } });
    last = re.lastIndex;
  }
  if (last < str.length) out.push({ text: str.slice(last), options: { ...base } });
  return out;
}

// 多段落：items 为字符串或 [字符串, 段落选项]。项目符号只能写在段落的第一个 run 上，
// 否则 pptxgenjs 会把同一段拆成几段
function paras(items, o = {}) {
  const out = [];
  items.forEach((it, i) => {
    const [str, po] = Array.isArray(it) ? it : [it, {}];
    const rs = runs(str, { ...o, ...po });
    rs.forEach((r) => (r.options.paraSpaceAfter = o.gap ?? 6));
    const bullet = po.bullet ?? o.bullet;
    if (bullet) rs[0].options.bullet = bullet === true ? { indent: 14 } : bullet;
    if (i < items.length - 1) rs[rs.length - 1].options.breakLine = true;
    out.push(...rs);
  });
  return out;
}

function text(slide, str, x, y, w, h, o = {}) {
  const content = Array.isArray(str) ? paras(str, o) : runs(str, o);
  slide.addText(content, {
    x, y, w, h, margin: o.margin ?? 0, valign: o.valign || 'top', align: o.align || 'left',
    isTextBox: true, lineSpacingMultiple: o.lh || 1.15, objectName: o.name,
  });
}

// 估算文字宽度（英寸）：中文按字号计，西文按 0.55 倍
function textWidth(str, pt) {
  let w = 0;
  for (const ch of String(str)) w += /[\u0000-ÿ]/.test(ch) ? pt * 0.55 : pt;
  return w / 72;
}

// ───────────────────────── 图形 ─────────────────────────
const STYLE = {
  plain: { fill: K.white, line: K.strong, lw: 1 },
  accent: { fill: K.accentSoft, line: K.accent, lw: 1.5 },
  note: { fill: K.surface2, line: K.line, lw: 1 },
  solid: { fill: K.accent, line: K.accent, lw: 1, ink: K.white, sub: 'D6E2F3' },
  care: { fill: K.warnSoft, line: K.warn, lw: 1.25 }, // 照护者操作
  user: { fill: K.newSoft, line: K.new, lw: 1.25 }, // 新增或变化
};

// lines：字符串（主文字）或 {t, sub:true, color, bold, size}
function lineRuns(lines, st, o) {
  const arr = [].concat(lines);
  return arr.map((l, i) => {
    const d = typeof l === 'string' ? { t: l } : l;
    return {
      text: d.t,
      options: {
        fontSize: d.size || (d.sub ? o.subSize || 10.5 : o.size || 12.5),
        color: d.color || (d.sub ? st.sub || K.muted : st.ink || K.ink),
        bold: d.bold ?? (!d.sub && o.bold !== false),
        breakLine: i < arr.length - 1,
      },
    };
  });
}

function box(slide, x, y, w, h, lines, o = {}) {
  const st = STYLE[o.kind || 'plain'];
  slide.addText(lineRuns(lines, st, o), {
    shape: pres.shapes.ROUNDED_RECTANGLE, x, y, w, h, rectRadius: o.pill ? h / 2 : o.r ?? 0.08,
    fill: { color: st.fill }, line: { color: st.line, width: st.lw },
    align: o.align || 'center', valign: 'middle', margin: o.margin ?? 4, lineSpacingMultiple: 1.08,
    objectName: o.name,
  });
}

// 折线箭头：pts 为 [[x,y],...]，只走水平 / 竖直线段，箭头画在最后一段末端
function arrow(slide, pts, o = {}) {
  const color = o.color || K.edge;
  for (let i = 0; i < pts.length - 1; i++) {
    const [x1, y1] = pts[i], [x2, y2] = pts[i + 1];
    const lastSeg = i === pts.length - 2 && o.head !== false;
    const fwd = x2 > x1 || y2 > y1; // 向右或向下
    const line = { color, width: o.width || 1.25, dashType: o.dashed ? 'dash' : 'solid' };
    if (lastSeg) line[fwd ? 'endArrowType' : 'beginArrowType'] = 'triangle';
    slide.addShape(pres.shapes.LINE, {
      x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), line,
    });
  }
}

// 任意方向的直线（标注引线）
function seg(slide, [x1, y1], [x2, y2], o = {}) {
  slide.addShape(pres.shapes.LINE, {
    x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    flipV: (x2 - x1) * (y2 - y1) < 0,
    line: { color: o.color || K.edge, width: o.width || 0.75 },
  });
}

// 连线旁的小字标签；bg 为真时带白底，压在线上也能看清
function tag(slide, str, x, y, o = {}) {
  const size = o.size || 10.5;
  const w = o.w || textWidth(str, size) + 0.1;
  const h = size / 72 + 0.08;
  const left = o.align === 'right' ? x - w : o.align === 'left' ? x : x - w / 2;
  slide.addText(str, {
    x: left, y: y - h / 2, w, h, fontSize: size, color: o.color || K.muted, bold: !!o.bold,
    align: o.align || 'center', valign: 'middle', margin: 0, isTextBox: true,
    fill: o.bg ? { color: o.bg === true ? K.white : o.bg } : undefined,
  });
}

function circle(slide, x, y, d, label, o = {}) {
  slide.addText(label, {
    shape: pres.shapes.OVAL, x, y, w: d, h: d, fill: { color: o.fill || K.accent }, line: { color: o.fill || K.accent, width: 0.75 },
    fontSize: o.size || 13, bold: true, color: o.color || K.white, align: 'center', valign: 'middle', margin: 0,
  });
}

function rect(slide, x, y, w, h, o = {}) {
  slide.addShape(o.r ? pres.shapes.ROUNDED_RECTANGLE : pres.shapes.RECTANGLE, {
    x, y, w, h, rectRadius: o.r, fill: o.fill ? { color: o.fill } : { type: 'none' },
    line: o.line ? { color: o.line, width: o.lw || 1, dashType: o.dash || 'solid' } : { type: 'none' },
    objectName: o.name,
  });
}

function chip(slide, label, x, y, o = {}) {
  const [fg, bg] = o.colors;
  const size = o.size || 10.5;
  const w = o.w || textWidth(label, size) + 0.26;
  const h = o.h || 0.28;
  slide.addText(label, {
    shape: pres.shapes.ROUNDED_RECTANGLE, x, y, w, h, rectRadius: h / 2, fill: { color: bg },
    line: { color: o.line || bg, width: 0.75 }, fontSize: size, bold: true, color: fg, align: 'center', valign: 'middle', margin: 0,
  });
  return w;
}

// 图标（由 render-figures.js 渲染为 build/icon-<名称>-<色调>.png）
function icon(slide, name, x, y, s, tone = 'accent') {
  slide.addImage({ path: path.join(BUILD, `icon-${name}-${tone}.png`), x, y, w: s, h: s, altText: '' });
}

// 示意波形：f(t) 取值约在 [-1, 1]，t ∈ [0, 1]
function trace(slide, x, y, w, h, f, o = {}) {
  const n = o.n || 160, pts = [];
  for (let k = 0; k <= n; k++) {
    const t = k / n;
    pts.push({ x: +(t * w).toFixed(3), y: +Math.max(0, Math.min(h, h / 2 - (f(t) * h) / 2)).toFixed(3) });
  }
  slide.addShape(pres.shapes.CUSTOM_GEOMETRY, { x, y, w, h, points: pts, line: { color: o.color || K.accent, width: o.width || 1 }, fill: { type: 'none' } });
}
const wave = (t, a = 1) => a * (0.45 * Math.sin(t * 61) + 0.3 * Math.sin(t * 137 + 1) + 0.2 * Math.sin(t * 23 + 2));

// ───────────────────────── 产品图与标注 ─────────────────────────
// 放置渲染图（给 w 或 h 之一），返回图框和把标注点换算到页面坐标的 at()
function art(slide, name, x, y, o) {
  const { w: pw, h: ph, anchors } = ART[name];
  const w = o.w ?? (o.h * pw) / ph, h = o.h ?? (o.w * ph) / pw;
  slide.addImage({ path: path.join(BUILD, `product-${name}.png`), x, y, w, h, altText: o.alt || '' });
  return {
    x, y, w, h,
    at(k) {
      const a = anchors[k];
      if (!a) throw new Error(`${name} 没有标注点 ${k}`);
      return [x + a[0] * w, y + a[1] * h];
    },
  };
}

// 引线起点的小圆点
function dot(slide, [x, y]) {
  const d = 0.075;
  slide.addShape(pres.shapes.OVAL, { x: x - d / 2, y: y - d / 2, w: d, h: d, fill: { color: K.ink }, line: { color: K.white, width: 0.75 } });
}

// 标注：从部件上的点引线到文字端点 end；side 为 'left' 时文字在端点左侧，'above' 时在端点上方，否则在右侧
// lines 同 box()；from 可以是一个点或几个点（同一标注指向几处）
function callout(slide, from, end, lines, o = {}) {
  const pts = Array.isArray(from[0]) ? from : [from];
  pts.forEach((p) => {
    seg(slide, p, end);
    dot(slide, p);
  });
  const w = o.w || 1.8, h = o.h || 0.5;
  const left = o.side === 'left' ? end[0] - 0.06 - w : o.side === 'above' ? end[0] : end[0] + 0.06;
  const top = o.side === 'above' ? end[1] - 0.04 - h : end[1] - h / 2;
  slide.addText(lineRuns(lines, { ink: K.ink }, { size: o.size || 12, subSize: o.subSize || 10 }), {
    x: left, y: top, w, h, margin: 0, align: o.side === 'left' ? 'right' : 'left', valign: o.side === 'above' ? 'bottom' : 'middle',
    isTextBox: true, lineSpacingMultiple: 1.05,
  });
}

// 表格：只画横线；cells 为字符串或 [字符串, 单元格选项]
const RULE = { type: 'solid', pt: 0.75, color: K.line };
const NONE = { type: 'none' };
function table(slide, rows, x, y, w, colW, o = {}) {
  const size = o.size || 11.5;
  const cell = (c) => {
    const [t, opt = {}] = Array.isArray(c) ? c : [c];
    return { text: t, options: { fontFace: FONT, fontSize: size, color: K.ink, valign: 'middle', margin: [0.04, 0.08, 0.04, 0.08], border: [NONE, NONE, RULE, NONE], ...opt } };
  };
  slide.addTable(rows.map((r) => r.map(cell)), { x, y, w, colW, rowH: o.rowH || 0.42, autoPage: false });
}
const HEAD = { bold: true, color: K.muted, fill: { color: K.surface2 } };

// 参数表：rows 为 [项目, 要求] 或 {group: '分组名'}
function specTable(slide, rows, x, y, w, o = {}) {
  const data = [[['项目', HEAD], ['我们至少需要', HEAD]]];
  rows.forEach((r) => {
    if (r.group) data.push([[r.group, { colspan: 2, bold: true, color: K.accent, fontSize: (o.size || 11.5) + 1 }]]);
    else data.push([[r[0], { bold: true }], r[1]]);
  });
  table(slide, data, x, y, w, [1.3, w - 1.3], o);
}

// ───────────────────────── 1 封面 ─────────────────────────
{
  const s = pres.addSlide({ masterName: 'COVER' });
  s.addText(DECK.date, { x: 0.9, y: 2.15, w: 6, h: 0.4, fontSize: 14, color: K.darkAccent, bold: true, margin: 0, isTextBox: true });
  s.addText(DECK.title, { placeholder: 'title' });
  s.addText(DECK.subtitle, { placeholder: 'subtitle' });
  s.addText(DECK.tagline, { x: 0.9, y: 4.45, w: 6, h: 0.4, fontSize: 14, color: K.strong, margin: 0, isTextBox: true });
  art(s, 'system', 7.75, 1.55, { w: 5.25 });
}

// ───────────────────────── 2 硬件系统 · 组成与连接 ─────────────────────────
{
  const s = addSlide('硬件系统 · 组成与连接');
  const img = art(s, 'system', 0.3, 1.05, { w: 7.95 });
  [
    ['1', img.at('headband'), [2.95, 1.2]],
    ['2', img.at('amp'), [1.45, 6.55]],
    ['3', img.at('laptop'), [4.25, 1.2]],
    ['4', img.at('button'), [4.95, 6.75]],
  ].forEach(([n, from, end]) => {
    seg(s, from, end);
    dot(s, from);
    circle(s, end[0] - 0.18, end[1] - 0.18, 0.36, n, { size: 13 });
  });

  // 右侧：部件清单
  const lx = 8.55, lw = SW - M - lx;
  [
    ['采集头环', '戴在头上，电极贴合头皮，拾取脑电'],
    ['放大器', '把微弱的脑电放大、转成数字信号，实时传给 PC 端'],
    ['PC 端', '运行识别软件：显示结果、语音播报、保存记录'],
    ['照护按键', '照护者按下，开始一次识别'],
  ].forEach(([t, d], i) => {
    const y = 1.15 + i * 0.86;
    circle(s, lx, y + 0.02, 0.36, String(i + 1), { size: 13 });
    text(s, t, lx + 0.5, y, lw - 0.5, 0.36, { size: 15, bold: true, valign: 'middle' });
    text(s, d, lx + 0.5, y + 0.38, lw - 0.5, 0.42, { size: 11.5, color: K.muted });
  });
  // 连接与数据
  text(s, '连接与数据', lx, 4.72, lw, 0.34, { size: 13, bold: true, valign: 'middle' });
  const b = { bold: true };
  table(s, [
    [['连接', HEAD], ['方式', HEAD], ['传输内容', HEAD]],
    [['头环 → 放大器', b], '屏蔽导线 + 插头', '各电极的信号'],
    [['放大器 → PC 端', b], 'USB，或蓝牙 / Wi-Fi', '原始脑电，每个采样点带时间戳'],
    [['按键 → PC 端', b], 'USB 或蓝牙', '按键时刻，与脑电对齐'],
    [['PC 端 → 照护者', b], '屏幕、扬声器', '识别结果'],
  ], lx, 5.1, lw, [1.28, 1.35, lw - 2.63], { size: 10.5, rowH: 0.36 });
}

// ───────────────────────── 3 硬件系统 · 采集头环 ─────────────────────────
{
  const s = addSlide('硬件系统 · 采集头环');
  const img = art(s, 'headband', 0.3, 1.2, { w: 5.4 });
  callout(s, img.at('arch'), [4.3, 1.35], ['顶部绑带', { t: '过头顶，压住中央区电极', sub: true }], { w: 1.75 });
  callout(s, [img.at('pod_a0'), img.at('pod_r1.95')], [1.85, 2.05], ['电极', { t: '头带和绑带内侧', sub: true }], { side: 'left', w: 1.4 });
  callout(s, img.at('dial'), [0.45, 3.55], ['调节旋钮', { t: '转动调松紧', sub: true }], { side: 'above', w: 1.1 });
  callout(s, img.at('plug'), [0.75, 5.75], ['导线与插头', { t: '接放大器', sub: true }], { w: 1.4 });
  callout(s, img.at('clip2'), [4.25, 6.15], ['耳夹电极', { t: '参考 / 接地，夹在耳垂', sub: true }], { w: 1.9 });
  callout(s, img.at('ring_8'), [4.4, 5.15], ['头带', { t: '软质内衬，亲肤可清洁', sub: true }], { w: 1.65 });

  // 电极单元分解
  const ex = 6.4;
  text(s, '电极单元（分解）', ex - 0.1, 1.15, 2.5, 0.32, { size: 12, bold: true, valign: 'middle' });
  const el = art(s, 'electrode', ex, 1.55, { w: 0.95 });
  const small = { w: 1.15, size: 11, subSize: 9.5 };
  callout(s, el.at('housing'), [7.5, 1.9], ['电极座', { t: '装在头带内侧', sub: true }], small);
  callout(s, el.at('spring'), [7.5, 2.55], ['弹簧', { t: '保持贴合压力', sub: true }], small);
  callout(s, el.at('pins'), [7.5, 3.2], ['多针电极', { t: '穿过头发贴合头皮', sub: true }], { ...small, h: 0.62 });

  // 佩戴步骤
  const py = 3.85, ph = 2.6, pw = 2.3;
  rect(s, ex - 0.1, py, pw, ph, { fill: K.surface2, r: 0.1 });
  text(s, '佩戴', ex + 0.1, py + 0.12, pw - 0.3, 0.32, { size: 12.5, bold: true, valign: 'middle' });
  ['套上头带，转旋钮调紧', '把两个耳夹夹在耳垂', '看 PC 端的电极状态，全部接触良好即可开始'].forEach((t, i) => {
    const y = py + 0.58 + i * 0.66;
    circle(s, ex + 0.1, y + 0.02, 0.26, String(i + 1), { size: 10 });
    text(s, t, ex + 0.48, y, pw - 0.68, 0.62, { size: 11, lh: 1.15 });
  });

  specTable(s, [
    ['电极', '干电极或半干电极，不用导电膏'],
    ['覆盖脑区', '额区、颞区和中央区（言语想象相关脑区）'],
    ['接触检测', '每个电极的接触状态实时上传'],
    ['参考 / 接地', '耳夹电极，夹在耳垂'],
    ['尺寸', '可调，适配头围约 52–62 cm'],
    ['重量', '≤ 300 g（不含放大器）'],
    ['材料', '接触皮肤处亲肤，可清洁消毒'],
    ['电极更换', '单个电极可拆换'],
    ['连接放大器', '屏蔽导线，插头连接'],
  ], 8.9, 1.2, SW - M - 8.9, { rowH: 0.5 });
}

// ───────────────────────── 4 硬件系统 · 放大器 ─────────────────────────
{
  const s = addSlide('硬件系统 · 放大器');
  const img = art(s, 'amplifier', 2.05, 1.1, { h: 5.8 });
  const L = img.x - 0.1, R = img.x + img.w + 0.05;
  callout(s, img.at('leds'), [L, 1.95], ['上壳', { t: '电源、信号、无线指示灯', sub: true }], { side: 'left', w: 1.55 });
  callout(s, img.at('afe'), [L, 3.2], ['前端芯片', { t: '放大 + 模数转换', sub: true }], { side: 'left', w: 1.55 });
  callout(s, img.at('conn'), [L, 4.1], ['电极线插座', { t: '接头环导线', sub: true }], { side: 'left', w: 1.55 });
  callout(s, [img.at('ports'), img.at('usb')], [L, 6.1], ['下壳', { t: '电极线插口、USB-C 口', sub: true }], { side: 'left', w: 1.55 });
  callout(s, img.at('power'), [R, 2.55], ['电源键'], { w: 1.5 });
  callout(s, img.at('mcu'), [R, 3.25], ['主控', { t: '打时间戳、打包数据', sub: true }], { w: 1.6 });
  callout(s, img.at('radio'), [R, 3.95], ['无线模块', { t: '蓝牙 / Wi-Fi', sub: true }], { w: 1.6 });
  callout(s, img.at('battery'), [R, 4.95], ['锂电池', { t: '可充电', sub: true }], { w: 1.6 });

  specTable(s, [
    ['采样率', '≥ 500 Hz'],
    ['模数转换', '24 位'],
    ['输入噪声', '≤ 1 µV（均方根）'],
    ['共模抑制比', '≥ 100 dB'],
    ['输入阻抗', '≥ 1 GΩ，适配干电极'],
    ['通频带', '至少 0.5–100 Hz'],
    ['时间戳', '每个采样点带时间戳，可接收按键事件'],
    ['数据输出', '原始数据实时输出，开放数据接口'],
    ['传输', 'USB，或蓝牙 / Wi-Fi；延迟 ≤ 100 ms'],
    ['供电', '内置电池，连续工作 ≥ 8 小时'],
    ['固件', '采集、打时间戳、接触检测、打包传输'],
  ], 8.75, 1.2, SW - M - 8.75, { rowH: 0.45 });
}

// ───────────────────────── 5 硬件系统 · PC 端与照护按键 ─────────────────────────
{
  const s = addSlide('硬件系统 · PC 端与照护按键');
  const lap = art(s, 'laptop', 0.3, 1.15, { w: 4.55 });
  const btn = art(s, 'button', 0.4, 5.5, { w: 2.2 });
  text(s, [
    ['照护按键', { bold: true, size: 13 }],
    ['**「回答」**：问完是 / 否问题后按', { size: 10.5 }],
    ['**「说需求」**：要表达需求时按', { size: 10.5 }],
  ], btn.x + btn.w + 0.12, 5.55, 2.4, 1.25, { gap: 3, valign: 'middle' });

  // PC 端软件
  const sx = 5.25, sw = 3.2;
  text(s, 'PC 端软件', sx, 1.15, sw, 0.36, { size: 13, bold: true, valign: 'middle' });
  [
    ['数据接收', '接收脑电和按键事件，按时间戳对齐'],
    ['信号处理', '滤波、去伪迹、检查电极接触'],
    ['识别', '个人模型打分，按规则判定'],
    ['显示与播报', '大字显示结果，语音播报'],
    ['使用记录', '保存每次结果、时间和脑电数据'],
    ['个人校准', '引导采集校准数据，训练个人模型'],
  ].forEach(([t, d], i) => {
    const y = 1.6 + i * 0.86;
    rect(s, sx, y, sw, 0.74, { fill: i === 2 ? K.accentSoft : K.surface2, r: 0.08 });
    text(s, t, sx + 0.15, y, 1.05, 0.74, { size: 12, bold: true, valign: 'middle', color: i === 2 ? K.accent : K.ink });
    text(s, d, sx + 1.2, y, sw - 1.3, 0.74, { size: 10.5, color: K.muted, valign: 'middle' });
  });

  specTable(s, [
    { group: 'PC 端' },
    ['处理器', '4 核及以上'],
    ['内存', '≥ 8 GB'],
    ['存储', '≥ 256 GB，保存脑电数据与记录'],
    ['屏幕', '≥ 13 英寸'],
    ['声音', '内置或外接扬声器'],
    ['接口', 'USB ≥ 2 个，支持蓝牙'],
    ['识别耗时', '采集结束后 1 秒内出结果；本机运行，不依赖网络'],
    { group: '照护按键' },
    ['按键', '「回答」「说需求」两个键'],
    ['反馈', '按下时指示灯亮，PC 端响提示音'],
    ['连接', 'USB 或蓝牙'],
    ['对时', '按键时刻与脑电对齐，误差 ≤ 20 ms'],
  ], 8.75, 1.15, SW - M - 8.75, { rowH: 0.41, size: 11 });
}

// ───────────────────────── 6 运行机制 ─────────────────────────
// 从脑电采集到结果输出：头环 + 放大器采集，PC 端截取、预处理、提取特征、打分、判定、输出；
// 上方为触发（第一期按键，第二期起增加任务态检测），下方为使用前校准
{
  const s = addSlide('运行机制 · 从脑电采集到结果输出');
  const g = 0.2, cw = (12.73 - 0.92 - 5 * g) / 7;
  const X = (i) => (i === 0 ? 0.6 : 0.92 + cw + (i - 1) * (cw + g));
  const cy = 2.38, ch = 2.62, vy = 2.78, vh = 0.92;
  const zy = 1.98, zh = 3.15;
  // 分区：头环 + 放大器 / PC 端
  rect(s, 0.5, zy, cw + 0.2, zh, { fill: K.surface2, r: 0.1 });
  rect(s, X(1) - 0.1, zy, 12.83 - X(1) + 0.1, zh, { fill: K.surface2, r: 0.1 });
  text(s, '头环 + 放大器', 0.62, zy + 0.03, cw, 0.32, { size: 11, bold: true, color: K.muted, valign: 'middle' });
  text(s, 'PC 端', 11.6, zy + 0.03, 1.1, 0.32, { size: 11, bold: true, color: K.muted, valign: 'middle', align: 'right' });

  const stages = [
    ['脑电采集', '电极拾取头皮电位，放大器放大、转成数字信号，连续传给 PC 端'],
    ['截取片段', '收到触发后，从提示音起截取约 3 秒脑电'],
    ['预处理', '带通滤波，去除 50 Hz 工频干扰、眼动和肌电伪迹，重参考；剔除接触不良的电极'],
    ['特征提取', '时域、频域、时频、空域及电极间连接等特征；也可由神经网络直接学习'],
    ['识别打分', '个人模型给每条语句打分；常用线性判别、支持向量机、黎曼几何、卷积神经网络等'],
    ['判定', '最高分超过设定标准，且明显高于第二名，才输出；否则判不出'],
    ['结果输出', '屏幕大字显示，语音播报，写入使用记录'],
  ];
  stages.forEach(([t, d], i) => {
    const x = X(i);
    rect(s, x, cy, cw, ch, { fill: K.white, line: K.strong, lw: 1, r: 0.08, name: t });
    text(s, t, x, cy + 0.06, cw, 0.32, { size: 12.5, bold: true, align: 'center', valign: 'middle' });
    text(s, d, x + 0.1, vy + vh + 0.1, cw - 0.2, cy + ch - (vy + vh + 0.1) - 0.05, { size: 9.5, color: K.muted, lh: 1.12 });
    if (i < stages.length - 1) arrow(s, [[x + cw, vy + vh / 2], [X(i + 1), vy + vh / 2]], { color: K.accent, width: 1.5 });
  });

  // 各环节的示意图
  const vx = (i) => X(i) + 0.08, vw = cw - 0.16;
  // 0 采集：头环与放大器
  art(s, 'headband', vx(0), vy + 0.02, { h: 0.74 });
  art(s, 'ampSmall', vx(0) + vw - 0.55, vy + 0.5, { w: 0.55 });
  // 1 截取：提示音时刻与截取窗口
  {
    const x = vx(1), t0 = x + 0.28, t1 = x + vw - 0.06;
    rect(s, t0, vy + 0.2, t1 - t0, 0.5, { fill: K.accentSoft });
    trace(s, x, vy + 0.22, vw, 0.46, (t) => wave(t, 0.8), { color: K.edge, width: 0.75 });
    s.addShape(pres.shapes.LINE, { x: t0, y: vy + 0.1, w: 0, h: 0.66, line: { color: K.warn, width: 1.25 } });
    tag(s, '提示音', t0, vy + 0.05, { size: 8, color: K.warn, bold: true });
    tag(s, '约 3 秒', (t0 + t1) / 2, vy + 0.82, { size: 8.5, color: K.accent, bold: true });
  }
  // 2 预处理：处理前后
  {
    const x = vx(2);
    const noisy = (t) => wave(t, 0.45) + 0.25 * Math.sin(t * 310) + (t > 0.55 && t < 0.72 ? 0.9 * Math.sin(((t - 0.55) / 0.17) * Math.PI) : 0);
    trace(s, x, vy + 0.02, vw, 0.38, noisy, { color: K.strong, width: 0.75, n: 240 });
    tag(s, '↓', x + vw / 2, vy + 0.47, { size: 9, color: K.muted });
    trace(s, x, vy + 0.54, vw, 0.38, (t) => wave(t, 0.6), { color: K.accent, width: 0.9 });
  }
  // 3 特征：电极间连接矩阵 + 频带能量
  {
    const x = vx(3), n = 6, c = 0.125;
    const shade = ['1D58A6', '4F7FBF', '8AA9D6', 'C3D3EA', 'E1EAF7'];
    for (let i = 0; i < n; i++) {
      for (let j = 0; j < n; j++) {
        const v = i === j ? 0 : Math.min(4, 1 + ((i * 7 + j * 7 + i * j) % 4));
        rect(s, x + j * c, vy + 0.08 + i * c, c - 0.01, c - 0.01, { fill: shade[v] });
      }
    }
    const bars = [0.55, 0.8, 0.45, 0.3, 0.6];
    const bx = x + n * c + 0.1, bw = (vw - n * c - 0.12) / bars.length;
    bars.forEach((v, k) => rect(s, bx + k * bw, vy + 0.83 - v * 0.7, bw - 0.03, v * 0.7, { fill: k === 1 ? K.accent : K.strong }));
  }
  // 4 识别打分：各条语句的得分
  {
    const x = vx(4), lab = 0.62, bmax = vw - lab - 0.02;
    [['我渴了', 0.7], ['我饿了', 0.18], ['我累了', 0.1], ['我困了', 0.06]].forEach(([t, v], k) => {
      const y = vy + 0.06 + k * 0.2;
      text(s, t, x, y, lab - 0.05, 0.18, { size: 8, color: K.muted, align: 'right', valign: 'middle' });
      rect(s, x + lab, y + 0.03, v * bmax, 0.12, { fill: k === 0 ? K.accent : K.strong });
    });
    const tx = x + lab + 0.5 * bmax;
    s.addShape(pres.shapes.LINE, { x: tx, y: vy + 0.02, w: 0, h: 0.84, line: { color: K.crit, width: 1, dashType: 'dash' } });
  }
  // 5 判定
  {
    const x = vx(5);
    s.addText([{ text: '够高且', options: { breakLine: true } }, { text: '明显领先？' }], {
      shape: pres.shapes.DIAMOND, x: x + 0.05, y: vy + 0.06, w: vw - 0.1, h: 0.8, fill: { color: K.accentSoft }, line: { color: K.accent, width: 1 },
      fontSize: 8.5, bold: true, color: K.accent, align: 'center', valign: 'middle', margin: 0,
    });
    tag(s, '是', X(6) - 0.1, vy + vh / 2 - 0.14, { size: 9, color: K.accent, bold: true });
  }
  // 6 输出
  art(s, 'laptop', vx(6) + (vw - 0.95) / 2, vy - 0.02, { w: 0.95 });

  // 触发
  const c1 = X(1) + cw / 2, ty = 1.18, th = 0.56, tm = ty + th / 2;
  text(s, '触发', M, ty, 0.6, th, { size: 12.5, bold: true, valign: 'middle' });
  box(s, 1.05, ty, 1.7, th, ['照护者按键', { t: '第一期起', sub: true }], { kind: 'care', size: 11.5, subSize: 9.5 });
  const tw = 3.0;
  box(s, c1 + 0.45, ty, tw, th, ['任务态检测', { t: '第二期起：持续分析脑电，发现“在想”', sub: true }], { kind: 'user', size: 11.5, subSize: 9.5 });
  arrow(s, [[2.75, tm], [c1, tm], [c1, cy]], { color: K.warn, width: 1.5 });
  arrow(s, [[c1 + 0.45, tm], [c1, tm]], { color: K.new, width: 1.5, head: false });
  // 判不出 → 重新开始
  const c5 = X(5) + cw / 2;
  box(s, 8.75, ty, 12.73 - 8.75, th, ['判不出', { t: '提示再想一次；需求判不出时改为逐条问是 / 否', sub: true }], { kind: 'note', size: 11.5, subSize: 9.5 });
  arrow(s, [[c5, vy + 0.06], [c5, ty + th]], { color: K.muted });
  tag(s, '否', c5 + 0.12, cy - 0.12, { size: 9, color: K.muted, bold: true });
  arrow(s, [[8.75, tm], [c1 + 0.45 + tw, tm]], { color: K.muted, dashed: true });
  tag(s, '重新开始一次', (8.75 + c1 + 0.45 + tw) / 2, tm, { size: 9.5, bg: true });

  // 使用前校准
  const by = 5.5, bh = 0.68;
  text(s, [['使用前校准', { bold: true, size: 12.5 }], ['首次使用前', { size: 9.5, color: K.muted }]], M + 0.1, by, 1.6, bh, { gap: 0, valign: 'middle' });
  box(s, X(1), by, X(2) + cw - X(1), bh, ['按提示依次想每条语句', { t: '每条若干次，记下对应的脑电', sub: true }], { kind: 'accent', size: 11.5, subSize: 9.5 });
  box(s, X(3), by, cw, bh, ['预处理、提取特征', { t: '与使用中相同', sub: true }], { kind: 'accent', size: 11.5, subSize: 9.5 });
  box(s, X(4), by, cw, bh, ['训练个人模型'], { kind: 'accent', size: 11.5 });
  arrow(s, [[X(2) + cw, by + bh / 2], [X(3), by + bh / 2]], { color: K.accent });
  arrow(s, [[X(3) + cw, by + bh / 2], [X(4), by + bh / 2]], { color: K.accent });
  const c4 = X(4) + cw / 2;
  arrow(s, [[c4, by], [c4, cy + ch]], { color: K.accent, width: 1.5 });
  tag(s, '个人模型', c4 + 0.08, (by + cy + ch) / 2, { align: 'left', size: 10, color: K.accent, bold: true });
  text(s, '图中波形与得分为示意。', M, 6.55, 6, 0.3, { size: 9.5, color: K.strong, valign: 'middle' });
}

// ───────────────────────── 7 功能 ─────────────────────────
{
  const s = addSlide('功能');
  // 界面（PC 端屏幕）
  const fx = 0.5, fy = 1.15, fw = 7.4, fh = 4.75;
  rect(s, fx, fy, fw, fh, { fill: K.dark, r: 0.12 });
  const x0 = fx + 0.12, y0 = fy + 0.12, w0 = fw - 0.24, h0 = fh - 0.24;
  rect(s, x0, y0, w0, h0, { fill: K.screen });
  rect(s, x0, y0, w0, 0.46, { fill: K.dark });
  text(s, '辅助沟通', x0 + 0.18, y0, 1.5, 0.46, { size: 13, bold: true, color: K.white, valign: 'middle' });
  s.addShape(pres.shapes.OVAL, { x: x0 + 3.55, y: y0 + 0.17, w: 0.12, h: 0.12, fill: { color: K.ok }, line: { color: K.ok } });
  text(s, '头环已连接 · 信号良好', x0 + 3.72, y0, 2.0, 0.46, { size: 10, color: 'C9D3DE', valign: 'middle' });
  chip(s, '个人校准', x0 + w0 - 1.05, y0 + 0.09, { colors: [K.white, K.darkPanel], line: '52606F', size: 9.5, w: 0.9 });
  const card = (x, y, w, h) => rect(s, x, y, w, h, { fill: K.white, r: 0.08 });
  const cy0 = y0 + 0.62, chh = h0 - 0.78;
  // 电极状态
  const ax = x0 + 0.16, aw = 1.6;
  card(ax, cy0, aw, chh);
  text(s, '电极状态', ax + 0.15, cy0 + 0.1, aw, 0.3, { size: 10.5, bold: true, valign: 'middle' });
  const hx = ax + aw / 2, hy = cy0 + 1.5;
  s.addShape(pres.shapes.OVAL, { x: hx - 0.6, y: hy - 0.75, w: 1.2, h: 1.5, fill: { type: 'none' }, line: { color: K.strong, width: 1.25 } });
  [[0, -0.6], [-0.33, -0.42], [0.33, -0.42], [-0.48, 0], [0.48, 0], [-0.33, 0.42], [0.33, 0.42], [0, 0], [0, -0.3], [-0.18, 0.2], [0.18, 0.2]].forEach(([dx, dy], i) => {
    const d = 0.14;
    s.addShape(pres.shapes.OVAL, { x: hx + dx - d / 2, y: hy + dy - d / 2, w: d, h: d, fill: { color: i === 5 ? 'E2AB55' : K.ok }, line: { color: K.white, width: 0.5 } });
  });
  text(s, '接触良好', ax + 0.15, cy0 + chh - 0.45, aw, 0.3, { size: 9.5, color: K.muted, valign: 'middle' });
  // 识别结果
  const bx = ax + aw + 0.14, bw = 3.5;
  card(bx, cy0, bw, chh);
  text(s, '识别结果', bx + 0.18, cy0 + 0.1, 2, 0.3, { size: 10.5, color: K.muted, valign: 'middle' });
  text(s, '我渴了', bx, cy0 + 0.75, bw, 0.9, { size: 44, bold: true, align: 'center', valign: 'middle' });
  icon(s, 'volume-2', bx + bw / 2 - 0.62, cy0 + 1.78, 0.3, 'accent');
  text(s, '已语音播报', bx + bw / 2 - 0.27, cy0 + 1.76, 1.3, 0.34, { size: 11, bold: true, color: K.accent, valign: 'middle' });
  const py = cy0 + chh - 0.62;
  chip(s, '是 / 否应答', bx + 0.42, py, { colors: [K.accent, K.white], line: K.accent, size: 10, w: 1.25, h: 0.34 });
  chip(s, '需求表达', bx + bw - 0.42 - 1.25, py, { colors: [K.white, K.accent], size: 10, w: 1.25, h: 0.34 });
  // 使用记录
  const rx = bx + bw + 0.14, rw = x0 + w0 - 0.16 - rx;
  card(rx, cy0, rw, chh);
  text(s, '使用记录', rx + 0.15, cy0 + 0.1, rw, 0.3, { size: 10.5, bold: true, valign: 'middle' });
  [['10:42', '我渴了'], ['10:15', '是'], ['09:58', '否'], ['09:30', '我想上厕所']].forEach(([t, v], i) => {
    const y = cy0 + 0.5 + i * 0.68;
    text(s, t, rx + 0.15, y, rw - 0.2, 0.24, { size: 9, color: K.strong, valign: 'middle' });
    text(s, v, rx + 0.15, y + 0.24, rw - 0.2, 0.3, { size: 11, bold: true, valign: 'middle' });
  });
  // 判不出时的提示
  const ny = fy + fh + 0.2;
  rect(s, fx, ny, 3.9, 0.62, { fill: K.screen, line: K.line, r: 0.08 });
  text(s, '没有识别出来，请再想一次', fx + 0.2, ny, 3.5, 0.62, { size: 12, bold: true, color: K.warn, valign: 'middle' });
  text(s, '判不出时的屏幕提示', fx + 4.05, ny, 2.5, 0.62, { size: 10.5, color: K.muted, valign: 'middle' });

  // 界面上的编号
  const num = (n, x, y) => circle(s, x - 0.15, y - 0.15, 0.3, n, { size: 11, fill: K.warn });
  num('1', ax + aw - 0.05, cy0 + 0.05);
  num('2', bx + 0.42, py);
  num('3', bx + bw - 0.42 - 1.25, py);
  num('4', bx + bw - 0.25, cy0 + 0.95);
  num('5', fx + 0.02, ny + 0.02);
  num('6', rx + rw - 0.05, cy0 + 0.05);
  num('7', x0 + w0 - 1.05, y0 + 0.1);

  // 右侧：功能说明
  const lx = 8.25, lw = SW - M - lx;
  [
    ['信号检查', '显示每个电极的接触状态，全部良好再开始'],
    ['是 / 否应答', '照护者问完按「回答」，识别使用者想的“是”或“否”'],
    ['需求表达', '按「说需求」，从需求语句中识别使用者想的那一条'],
    ['显示与播报', '结果大字显示，同时语音播报'],
    ['判不出时', '提示再想一次；需求判不出时，改为逐条问是 / 否'],
    ['使用记录', '保存每次的结果和时间，可回看'],
    ['个人校准', '首次使用前校准，之后可随时重新校准'],
  ].forEach(([t, d], i) => {
    const y = 1.15 + i * 0.73;
    circle(s, lx, y + 0.04, 0.3, String(i + 1), { size: 11, fill: K.warn });
    text(s, t, lx + 0.42, y, lw - 0.42, 0.34, { size: 13, bold: true, valign: 'middle' });
    text(s, d, lx + 0.42, y + 0.33, lw - 0.42, 0.36, { size: 10.5, color: K.muted, valign: 'top' });
  });
  box(s, lx, 6.35, lw, 0.5, [{ t: '第二期起：自动发现使用者想表达，见版本规划', size: 11, color: K.new }], { kind: 'user', margin: 6 });
}

// ───────────────────────── 8 版本规划 ─────────────────────────
// 每一期是一次版本更新：硬件不变，更新 PC 端软件和语料；重点是触发方式的变化
{
  const s = addSlide('版本规划');
  const top = 1.15, colW = 3.9, gap = (CW - 3 * colW) / 2, bottom = 6.45;
  const X = (i) => M + i * (colW + gap);
  const fx = (i) => X(i) + 0.25, fw = colW - 0.5;
  const label = (t, x, y) => text(s, t, x, y, 2, 0.28, { size: 11, bold: true, color: K.muted, valign: 'middle' });
  const fb = (x, y, w, h, lines, kind) => box(s, x, y, w, h, lines, { kind, size: 11.5, subSize: 9.5 });
  [
    ['V1.0', '第一期', '按键触发'],
    ['V2.0', '第二期', '自动检测 + 按键确认'],
    ['V3.0', '第三期', '自动触发，保留按键'],
  ].forEach(([v, p, sub], i) => {
    const x = X(i);
    rect(s, x, top, colW, bottom - top, { fill: K.surface2, r: 0.12 });
    text(s, v, x + 0.25, top + 0.12, 1.0, 0.5, { size: 22, bold: true, color: K.accent, valign: 'middle' });
    text(s, [[p, { bold: true, size: 13 }], [sub, { size: 11, color: K.muted }]], x + 1.25, top + 0.1, colW - 1.4, 0.56, { gap: 0, valign: 'middle' });
    label('触发方式', fx(i), 1.88);
    label('语料', fx(i), 4.3);
    label('本版变化', fx(i), 5.62);
    if (i < 2) arrow(s, [[x + colW + 0.03, top + 0.4], [X(i + 1) - 0.03, top + 0.4]], { color: K.accent, width: 1.5 });
  });

  // 触发方式的小流程
  const fy0 = 2.2, fh = 0.38, fg = 0.14, row = (k) => fy0 + k * (fh + fg);
  const flow = (x, w, steps) => steps.forEach(([lines, kind], k) => {
    fb(x, row(k), w, fh, lines, kind);
    if (k < steps.length - 1) arrow(s, [[x + w / 2, row(k) + fh], [x + w / 2, row(k + 1)]]);
  });
  flow(fx(0), fw, [
    [['照护者按「回答」或「说需求」'], 'care'],
    [['提示音'], 'plain'],
    [['截取约 3 秒脑电'], 'plain'],
    [['识别并输出'], 'solid'],
  ]);
  flow(fx(1), fw, [
    [['持续分析脑电'], 'user'],
    [['发现使用者“在想”'], 'user'],
    [['提醒照护者，按键确认'], 'care'],
    [['识别并输出'], 'solid'],
  ]);
  // V3：自动路径为主，按键路径保留并行
  const mw = 1.95, kx = fx(2) + mw + 0.22, kw = fw - mw - 0.22;
  flow(fx(2), mw, [
    [['持续分析脑电'], 'plain'],
    [['发现使用者“在想”'], 'plain'],
    [['直接识别'], 'user'],
    [['输出'], 'solid'],
  ]);
  fb(kx, row(1), kw, row(2) + fh - row(1), ['照护者按键', { t: '保留，可随时发起', sub: true }], 'care');
  arrow(s, [[kx, row(2) + fh / 2], [fx(2) + mw, row(2) + fh / 2]], { color: K.warn });

  // 语料
  text(s, '是 / 否 + 需求语句前 4–6 条（深色优先）', fx(0), 4.6, fw, 0.3, { size: 11, bold: true, valign: 'middle' });
  let cx = fx(0), ry = 4.98;
  NEEDS.slice(0, 6).forEach((t, k) => {
    const w = textWidth(t, 9.5) + 0.22;
    if (cx + w > fx(0) + fw) { cx = fx(0); ry += 0.32; }
    chip(s, t, cx, ry, { colors: k < 4 ? [K.white, K.accent] : [K.accent, K.white], line: K.accent, size: 9.5, h: 0.26 });
    cx += w + 0.08;
  });
  [[1, '第二批'], [2, '第三批']].forEach(([i, b]) => {
    text(s, `沿用上一版，新增${b}需求语句`, fx(i), 4.6, fw, 0.3, { size: 11, bold: true, valign: 'middle' });
    text(s, '（暂不讨论）', fx(i), 4.92, fw, 0.28, { size: 10, color: K.muted, valign: 'middle' });
  });

  // 本版变化
  [
    '首个版本：按键触发的是 / 否应答和需求表达',
    '新增任务态检测：发现使用者“在想”，提醒照护者',
    '发现“在想”后直接识别，不用等照护者确认',
  ].forEach((t, i) => text(s, t, fx(i), 5.92, fw, 0.42, { size: 11, bold: true, color: i ? K.new : K.ink, valign: 'top' }));

  text(s, '三个版本硬件相同，每次更新为 PC 端软件升级和语料扩充。橙色为照护者操作，绿色为相比上一版的变化。', M, 6.6, CW, 0.32, { size: 11, color: K.muted, valign: 'middle' });
}

// ───────────────────────── 写出并写入主题 ─────────────────────────
// pptxgenjs 只写主题的西文字体和 Office 默认配色：这里补上方案配色，并把中文（ea / Hans）字体设为微软雅黑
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
  // pptxgenjs 会在同一段落的后续 run 前重复写 <a:pPr>，不符合 OOXML（pPr 只能是段落第一个子元素），这里删掉多余的
  const pPr = /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>/g;
  for (const name of Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))) {
    const src = await zip.file(name).async('string');
    const fixed = src.replace(/<a:p>([\s\S]*?)<\/a:p>/g, (_, inner) =>
      `<a:p>${inner.replace(pPr, (m, off) => (off === 0 ? m : ''))}</a:p>`);
    zip.file(name, fixed);
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`已生成 ${path.relative(process.cwd(), OUT)}（${pres.slides.length} 页）`);
}

finish().catch((e) => {
  console.error(e);
  process.exit(1);
});

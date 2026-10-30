'use strict';
// 生成产品方案 PPT：硬件系统（组成与连接、采集头环、放大器）→ 运行机制（解码流程、特征匹配原理、
// 各模块的算法模型与预测任务）→ 功能 → 分期产品。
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
  subtitle: '硬件系统 · 运行机制 · 功能 · 分期产品',
  tagline: 'EEG + 言语想象',
  date: '2026 年 10 月 29 日',
};

// 各期语料（每个解码器均为 4 分类）
const LIFE = ['我身体不舒服', '我想上厕所', '我渴了', '我饿了']; // 第一期 · 生活需求
const FEELINGS = ['我想吐', '我浑身酸痛', '我身体麻了', '我好冷']; // 第二期 · 感受表达
// 第三期 · 紧急需求：开头各不相同，便于区分
const URGENT = ['快来人！', '喘不上气了', '要吸痰', '好痛！'];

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
  slideNumber: { x: SW - 1.0, y: 7.1, w: 0.5, h: 0.28, fontSize: 9, color: K.muted, align: 'right' },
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


function hline(slide, x, y, w, o = {}) {
  slide.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color: o.color || K.line, width: o.width || 0.75, dashType: o.dash || 'solid' } });
}

// 传统框图：直角方框、细黑线，箭头只向右或向下
const T = { line: '404040' };
function tbox(slide, x, y, w, h, lines, o = {}) {
  slide.addText(lineRuns(lines, { ink: K.ink, sub: K.muted }, { size: o.size || 11.5, subSize: o.subSize || 9.5 }), {
    shape: pres.shapes.RECTANGLE, x, y, w, h, fill: { color: K.white }, line: { color: T.line, width: 1 },
    align: 'center', valign: 'middle', margin: 3, lineSpacingMultiple: 1.05,
  });
}
const tarrow = (slide, pts) => arrow(slide, pts, { color: T.line, width: 1 });
// 分段括线：横线两端带短竖线，文字在下方
function bracket(slide, x1, x2, y, label) {
  hline(slide, x1, y, x2 - x1, { color: T.line });
  [x1, x2].forEach((x) => slide.addShape(pres.shapes.LINE, { x, y: y - 0.12, w: 0, h: 0.12, line: { color: T.line, width: 0.75 } }));
  text(slide, label, x1, y + 0.06, x2 - x1, 0.3, { size: 10.5, bold: true, color: K.muted, align: 'center', valign: 'middle' });
}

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

// 表格：外框深色、内线浅色，每格都有边框。单元格为字符串（支持 **加粗**）、[字符串, 单元格选项]，
// 或几行（字符串或 {t, color, bold, size}；“＋”开头的行标绿，表示新增）
const GRID = { type: 'solid', pt: 0.75, color: 'A9B4C0' };
const FRAME = { type: 'solid', pt: 1.25, color: K.edge };
function table(slide, rows, x, y, w, colW, o = {}) {
  const size = o.size || 11.5;
  const rich = (lines) => lines.flatMap((line, i) => {
    const d = typeof line === 'string' ? { t: line } : line;
    const green = d.t.startsWith('＋');
    const rs = runs(d.t, { size: d.size || size, color: d.color || (green ? K.new : K.ink), bold: d.bold, boldColor: d.color || (green ? K.new : K.ink) });
    rs.forEach((r) => (r.options.paraSpaceAfter = 3));
    if (i < lines.length - 1) rs[rs.length - 1].options.breakLine = true;
    return rs;
  });
  const mk = (content, opt = {}) => ({ text: content, options: { fontFace: FONT, fontSize: size, color: K.ink, valign: o.valign || 'middle', margin: o.margin || [0.06, 0.1, 0.06, 0.1], ...opt } });
  const cell = (c) => {
    if (Array.isArray(c) && Array.isArray(c[0])) return mk(rich(c[0]), c[1]); // [几行, 单元格选项]
    const lines = Array.isArray(c) && c.every((v) => typeof v === 'string' || (v && typeof v.t === 'string'));
    if (lines) return mk(rich(c));
    const [t, opt] = Array.isArray(c) ? c : [c];
    return mk(t.includes('**') ? runs(t, { size }) : t, opt);
  };
  // 边框：贴着表格外沿的边用深色外框，其余用浅色内线（按 colspan 推算每格所在的列）
  const data = rows.map((r, ri) => {
    let ci = 0;
    return r.map((c) => {
      const d = cell(c);
      const span = d.options.colspan || 1;
      d.options.border = [ri === 0 ? FRAME : GRID, ci + span === colW.length ? FRAME : GRID, ri === rows.length - 1 ? FRAME : GRID, ci === 0 ? FRAME : GRID];
      ci += span;
      return d;
    });
  });
  slide.addTable(data, { x, y, w, colW, rowH: o.rowH || 0.42, autoPage: false });
}
const HEAD = { bold: true, color: K.ink, fill: { color: 'E3E8EE' } };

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
  const img = art(s, 'system', 0.3, 1.1, { w: 6.6 });
  [
    ['1', img.at('headband'), [2.55, 1.2]],
    ['2', img.at('amp'), [0.9, 5.55]],
    ['3', img.at('laptop'), [5.0, 1.2]],
    ['4', img.at('button'), [4.4, 5.85]],
  ].forEach(([n, from, end]) => {
    seg(s, from, end);
    dot(s, from);
    circle(s, end[0] - 0.17, end[1] - 0.17, 0.34, n, { size: 12 });
  });

  // 右侧：部件与要求、连接方式
  const lx = 7.2, lw = SW - M - lx;
  const b = { bold: true };
  table(s, [
    [['部件', HEAD], ['作用', HEAD], ['我们至少需要', HEAD]],
    [['① 采集头环', b], '拾取头皮脑电', '干电极或半干电极，覆盖额、颞、中央区（见下页）'],
    [['② 放大器', b], '放大、数字化，实时传给 PC 端', '24 位，≥ 500 Hz，原始数据实时输出（见第 4 页）'],
    [['③ PC 端', b], '运行解码软件；显示、播报、记录', '4 核以上，内存 ≥ 8 GB，存储 ≥ 256 GB，屏幕 ≥ 13 英寸，带扬声器；本机运行，1 秒内出结果'],
    [['④ 照护按键', b], '照护者发起一次识别', '第一期两键：「回答」「说需求」，第二期起加「说感受」；按下亮灯、响提示音；对时误差 ≤ 20 ms'],
  ], lx, 1.15, lw, [1.1, 1.55, lw - 2.65], { size: 10.5, rowH: [0.34, 0.55, 0.55, 0.8, 0.8] });
  text(s, '连接方式', lx, 4.45, lw, 0.32, { size: 12.5, bold: true, valign: 'middle' });
  table(s, [
    [['连接', HEAD], ['方式', HEAD], ['传输内容', HEAD]],
    [['头环 → 放大器', b], '屏蔽导线 + 插头', '各电极的信号'],
    [['放大器 → PC 端', b], 'USB，或蓝牙 / Wi-Fi', '原始脑电，每个采样点带时间戳'],
    [['按键 → PC 端', b], 'USB 或蓝牙', '按键时刻，与脑电对齐'],
    [['PC 端 → 照护者', b], '屏幕、扬声器', '识别结果'],
  ], lx, 4.82, lw, [1.4, 1.75, lw - 3.15], { size: 10.5, rowH: 0.36 });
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

// ───────────────────────── 5 运行机制 · 解码流程 ─────────────────────────
// 主线从左到右：采集 → 截取 → 预处理 → 特征提取 → 解码器（打分 + 判定）→ 输出；
// 上方两路输入（触发、使用前校准得到的个人模型）都向下接入主线
{
  const s = addSlide('运行机制 · 解码流程');
  const ws = [1.3, 1.35, 1.3, 1.45, 1.45, 2.45, 1.3];
  const g = (CW - ws.reduce((a, b) => a + b, 0)) / (ws.length - 1);
  const xs = [];
  ws.reduce((x, w) => (xs.push(x), x + w + g), M);
  const cxOf = (i) => xs[i] + ws[i] / 2;
  const my = 2.8, mh = 0.75, mid = my + mh / 2;
  [['采集头环'], ['放大器'], ['截取片段'], ['预处理'], ['特征提取'], ['解码器', { t: '打分 + 判定', sub: true }], ['输出']].forEach((t, i) => {
    tbox(s, xs[i], my, ws[i], mh, t, { size: 12.5, subSize: 10 });
    if (i < ws.length - 1) tarrow(s, [[xs[i] + ws[i], mid], [xs[i + 1], mid]]);
  });
  // 每一步的做法
  [
    ['干电极或半干电极', '拾取头皮电位'],
    ['放大，24 位模数转换', '采样率 ≥ 500 Hz', '每个采样点打时间戳'],
    ['按触发时刻截取', '取提示音后 3 秒'],
    ['0.5–100 Hz 带通滤波', '50 Hz 陷波', 'ICA 去眼电、肌电', '共平均参考', '剔除接触不良的电极'],
    ['时域：幅值、方差', '频域：δ θ α β γ 能量', '时频：小波系数', '空域：协方差矩阵', '电极间连接：相干'],
    ['按触发类型选用：', '是 / 否：2 分类（一期）', '生活需求：4 分类（一期）', '感受表达：4 分类（二期）', '紧急需求：4 分类（三期）',
      '打分：给每一类打分', '判定：最高分够高、且明显领先第二名才输出，否则判不出'],
    ['屏幕显示', '语音播报', '写入使用记录', '判不出时提示再想一次'],
  ].forEach((lines, i) => {
    const dy = my + mh + 0.15, dh = 1.82;
    rect(s, xs[i], dy, ws[i], dh, { line: 'A9B4C0', lw: 0.75 });
    text(s, lines, xs[i] + 0.08, dy + 0.07, ws[i] - 0.14, dh - 0.12, { size: 10, gap: 2 });
  });

  // 上方：触发
  const ty = 1.5, th = 0.72;
  text(s, '触发', xs[1], 1.12, 2, 0.3, { size: 11, bold: true, color: K.muted, valign: 'middle' });
  tbox(s, xs[1], ty, xs[2] + ws[2] - xs[1], th, ['照护者按键（一期起）', { t: '任务态检测发现“在想”（二期起）', sub: true }], { size: 11 });
  tarrow(s, [[cxOf(2), ty + th], [cxOf(2), my]]);
  // 上方：使用前校准 → 个人模型
  text(s, '使用前校准', xs[3], 1.12, 2, 0.3, { size: 11, bold: true, color: K.muted, valign: 'middle' });
  tbox(s, xs[3], ty, ws[3], th, ['想每条语句', { t: '每类约 40 次', sub: true }], { size: 11 });
  tbox(s, xs[4], ty, ws[4], th, ['预处理', '提取特征'], { size: 11 });
  tbox(s, xs[5], ty, ws[5], th, ['训练个人模型', { t: '每类得到一个特征模板', sub: true }], { size: 11 });
  tarrow(s, [[xs[3] + ws[3], ty + th / 2], [xs[4], ty + th / 2]]);
  tarrow(s, [[xs[4] + ws[4], ty + th / 2], [xs[5], ty + th / 2]]);
  tarrow(s, [[cxOf(5), ty + th], [cxOf(5), my]]);

  // 硬件 / 软件分界
  const by = 5.95;
  bracket(s, xs[0], xs[1] + ws[1], by, '头环 + 放大器（硬件）');
  bracket(s, xs[2], xs[6] + ws[6], by, 'PC 端（软件）');
  text(s, '各解码器都是个人模型，用本人校准时采集的数据训练。第二期起，任务态检测器在后台持续分析脑电，发现“在想”时发出触发。',
    M, 6.55, CW, 0.4, { size: 11, color: K.muted, valign: 'middle' });
}

// ───────────────────────── 第一期 · 识别与确认流程 ─────────────────────────
// 仿传统理论模型图：自上而下分层，层间用空心箭头；分支用大括号展开成并列的几栏；
// 方框内粗体标题 + 括号说明；解码部分用虚线框围起，右侧竖排括号标出各层
{
  const s = addSlide('第一期 · 识别与确认流程');
  const ink = K.ink;
  // 方框：粗体标题 + 括号说明（说明可多行，字符串或 {t, color, bold}）
  const fbox = (x, y, w, h, title, notes = [], o = {}) => {
    const rs = [{ text: title, options: { fontSize: o.size || 14, bold: true, color: ink, breakLine: notes.length > 0 } }];
    notes.forEach((n, i) => {
      const d = typeof n === 'string' ? { t: n } : n;
      rs.push({ text: d.t, options: { fontSize: o.noteSize || 11.5, color: d.color || ink, bold: !!d.bold, breakLine: i < notes.length - 1 } });
    });
    s.addText(rs, {
      shape: pres.shapes.RECTANGLE, x, y, w, h, fill: { color: K.white }, line: { color: T.line, width: o.lw || 1 },
      align: 'center', valign: 'middle', margin: 4, lineSpacingMultiple: 1.08,
    });
  };
  // 空心向下箭头
  const down = (cx, y1, y2) => s.addShape(pres.shapes.DOWN_ARROW, {
    x: cx - 0.16, y: y1, w: 0.32, h: y2 - y1, fill: { color: K.white }, line: { color: T.line, width: 1 },
  });
  // 横向大括号（尖朝上，向下展开到 x1…x2），可在尖的两侧写字
  const brace = (x1, x2, y, h, left, right) => {
    const cx = (x1 + x2) / 2, w = x2 - x1;
    s.addShape(pres.shapes.LEFT_BRACE, { x: cx - h / 2, y: y + h / 2 - w / 2, w: h, h: w, rotate: 90, line: { color: T.line, width: 1 } });
    const lab = (t, mid) => {
      const lw = textWidth(t, 11) + 0.16;
      s.addText(t, {
        x: mid - lw / 2, y: y + h / 2 - 0.12, w: lw, h: 0.24, fontFace: FONT, fontSize: 11, bold: true, color: ink,
        align: 'center', valign: 'middle', margin: 0, fill: { color: K.white },
      });
    };
    if (left) lab(left, (x1 + cx) / 2);
    if (right) lab(right, (cx + x2) / 2);
  };

  // 第一层：三路输入
  const ay = 1.12, ah = 0.8;
  const A1 = [M, 3.05], A2 = [4.25, 4.7], A3 = [10.05, 2.05]; // [x, w]
  fbox(A1[0], ay, A1[1], ah, '脑电采集', ['（头环 + 放大器：拾取并放大脑电）']);
  fbox(A2[0], ay, A2[1], ah, '照护者按键', ['（按「回答」或「说需求」；亮灯、响提示音，使用者开始想）']);
  fbox(A3[0], ay, A3[1], ah, '个人特征模板', ['（使用前校准：每类想约 40 次，取平均）']);
  const cx = A2[0] + A2[1] / 2; // 主线中轴

  // 第二层：截取与特征提取
  const by = 2.32, bh = 0.62, bx = 3.45, bw = 2 * (cx - bx);
  down(cx, ay + ah + 0.06, by - 0.05);
  fbox(bx, by, bw, bh, '截取脑电，提取特征指标', ['（提示音后 3 秒；滤波、去除眼电和肌电干扰后提取）']);
  tarrow(s, [[A1[0] + A1[1] / 2, ay + ah], [A1[0] + A1[1] / 2, by + bh / 2], [bx, by + bh / 2]]);

  // 解码（PC 端）：虚线框，从截取到判定
  const fx = 1.0, fy = by - 0.14, fw = A3[0] + A3[1] - fx, fh = 5.74 - fy;
  rect(s, fx, fy, fw, fh, { line: T.line, lw: 1, dash: 'sysDash' });
  tarrow(s, [[A3[0] + A3[1] / 2, ay + ah], [A3[0] + A3[1] / 2, fy]]);

  // 第三层：按所按的键选用模型
  const cw = 4.6, c1 = cx - 3.0, c2 = cx + 3.0; // 两栏中线
  const cy = 3.5, ch = 0.92;
  brace(c1, c2, by + bh + 0.02, 0.34, '按 所 按 的 键', '选 用 模 型');
  fbox(c1 - cw / 2, cy, cw, ch, '是 / 否二分类模型', ['（按「回答」时用）', '和“是”“否”两个特征模板比，看更像哪个']);
  fbox(c2 - cw / 2, cy, cw, ch, '生活需求四分类模型', ['（按「说需求」时用）', '和 4 条语句的特征模板比，看最像哪条', { t: LIFE.join(' · '), color: K.accent, bold: true }]);

  // 第四层：判定
  const dw = 2.2, dy = 4.68, dh = 0.68, off = 1.2;
  [c1, c2].forEach((c) => brace(c - off, c + off, cy + ch + 0.02, 0.26, '判', '定'));
  const D = [
    [c1 - off, '判不出', '（提示再想一次，重新截取）'],
    [c1 + off, '识别出', '（输出“是”或“否”）'],
    [c2 - off, '识别出', '（输出这条需求）'],
    [c2 + off, '判不出', '（先提示再想一次；仍判不出，转确认模式）'],
  ];
  D.forEach(([x, t, n]) => fbox(x - dw / 2, dy, dw, dh, t, [n], { size: 13, noteSize: 11 }));
  text(s, '判定标准：足够像，且明显比其他类更像，才算识别出；否则判不出', fx, dy + dh + 0.06, fw, 0.24, { size: 11, bold: true, align: 'center', valign: 'middle' });

  // 第五层：输出与确认模式
  const ey = 6.12, eh = 0.78;
  [1, 2, 3].forEach((k) => down(D[k][0], fy + fh + 0.04, ey - 0.04));
  fbox(D[1][0] - dw / 2, ey, D[2][0] + dw / 2 - (D[1][0] - dw / 2), eh, '输出', ['（屏幕大字显示 · 语音播报 · 写入使用记录）']);
  fbox(D[3][0] - dw / 2, ey, A3[0] + A3[1] - (D[3][0] - dw / 2), eh, '确认模式', ['（照护者逐条问“是不是想……”，使用者用是 / 否回答）'], { noteSize: 11 });

  // 右侧竖排括号：标出各层
  const rx = A3[0] + A3[1] + 0.12;
  [[ay, ah, '输入'], [fy, fh, '解码'], [ey, eh, '输出']].forEach(([y, h, t]) => {
    s.addShape(pres.shapes.RIGHT_BRACE, { x: rx, y, w: 0.16, h, line: { color: T.line, width: 1 } });
    text(s, t.split(''), rx + 0.2, y, 0.42, h, { size: 13, bold: true, align: 'center', valign: 'middle', gap: 0, lh: 1.0 });
  });
}

// ───────────────────────── 6 运行机制 · 特征匹配原理 ─────────────────────────
// 解码就是模板匹配：校准时把每类的特征指标求平均得到模板，使用时看新的一段脑电离哪个模板近
{
  const s = addSlide('运行机制 · 特征匹配原理（以是 / 否为例）');
  const cx = [1.6, 3.33, 4.9, 6.67], cw = [1.45, 1.3, 1.5, 1.15];
  const r1 = 1.35, r2 = 2.2, rh = 0.62, tplH = r2 + rh - r1, r3 = 3.6, r3h = 0.7;
  text(s, ['使用前', '（校准）'], M, r1, 1.0, tplH, { size: 12, bold: true, valign: 'middle', gap: 0 });
  text(s, ['使用中', '（解码）'], M, r3, 1.0, r3h, { size: 12, bold: true, valign: 'middle', gap: 0 });
  hline(s, M, 3.22, cx[3] + cw[3] - M, { color: K.line, dash: 'dash' });
  [[r1, '想“是”'], [r2, '想“否”']].forEach(([y, t]) => {
    tbox(s, cx[0], y, cw[0], rh, [t, { t: '每次 3 秒，约 40 次', sub: true }]);
    tbox(s, cx[1], y, cw[1], rh, ['提取特征指标']);
    tarrow(s, [[cx[0] + cw[0], y + rh / 2], [cx[1], y + rh / 2]]);
    tarrow(s, [[cx[1] + cw[1], y + rh / 2], [cx[2], y + rh / 2]]);
  });
  tbox(s, cx[2], r1, cw[2], tplH, [{ t: '每类求平均', sub: true }, '「是」模板', '「否」模板'], { size: 12 });
  tbox(s, cx[0], r3, cw[0], r3h, ['新的一段脑电', { t: '按键后 3 秒', sub: true }]);
  tbox(s, cx[1], r3, cw[1], r3h, ['提取特征指标']);
  tbox(s, cx[2], r3, cw[2], r3h, ['和两个模板', '比距离']);
  tbox(s, cx[3], r3, cw[3], r3h, ['判定']);
  rect(s, cx[2] - 0.1, r3 - 0.3, cx[3] + cw[3] - cx[2] + 0.2, r3h + 0.4, { line: T.line, lw: 0.75, dash: 'dash' });
  text(s, '解码器', cx[2] - 0.02, r3 - 0.29, 0.8, 0.26, { size: 10, bold: true, color: K.muted, valign: 'middle' });
  [0, 1, 2].forEach((i) => tarrow(s, [[cx[i] + cw[i], r3 + r3h / 2], [cx[i + 1], r3 + r3h / 2]]));
  tarrow(s, [[cx[2] + cw[2] / 2, r1 + tplH], [cx[2] + cw[2] / 2, r3]]);

  // 判定规则与对应算法
  const lw = cx[3] + cw[3] - M;
  rect(s, M, 4.6, lw, 1.18, { line: T.line, lw: 0.75 });
  text(s, [
    ['**判定规则**（距离越小越像）', { size: 12 }],
    ['① 最近的模板，距离 ≤ 设定标准：匹配上了', {}],
    ['② 最近与次近的距离相差 ≥ 设定差值：明显更像这一类', {}],
    ['两条都满足，解码为这一类；否则判不出', {}],
  ], M + 0.15, 4.68, lw - 0.3, 1.05, { size: 11, gap: 2 });
  text(s, [
    '**对应的算法**：线性判别分析（LDA）用多域特征指标，按马氏距离比远近；黎曼最小距离分类（MDM）以电极间协方差矩阵为特征，模板是每类协方差矩阵的平均，按黎曼距离比远近。',
    '生活需求、感受表达、紧急需求解码器做法相同，只是各有 4 个模板，找最近的那个。',
  ], M, 5.92, lw, 1.0, { size: 10.5, color: K.ink, gap: 3 });

  // 右：数值示例
  const ex = 8.15, ew = SW - M - ex;
  text(s, '示例：一次“是”的解码', ex, 1.15, ew, 0.32, { size: 12.5, bold: true, valign: 'middle' });
  const b = { bold: true };
  const c = { align: 'center' };
  table(s, [
    [['特征指标', HEAD], ['「是」模板', { ...HEAD, ...c }], ['「否」模板', { ...HEAD, ...c }], ['新样本', { ...HEAD, ...c }]],
    ['时域：左颞区信号方差', ['1.8', c], ['1.1', c], ['1.7', c]],
    ['频域：左额区 θ 能量', ['0.62', c], ['0.41', c], ['0.59', c]],
    ['时频：γ 能量变化', ['+12%', c], ['+2%', c], ['+10%', c]],
    ['空域：左额–左颞协方差', ['0.45', c], ['0.20', c], ['0.42', c]],
    ['连接：额–颞相干', ['0.38', c], ['0.22', c], ['0.36', c]],
    [['新样本到模板的距离', b], ['0.6', { ...b, ...c, color: K.accent }], ['2.4', { ...b, ...c }], ['—', c]],
  ], ex, 1.52, ew, [1.86, 0.94, 0.94, ew - 3.74], { size: 10.5, rowH: 0.42, margin: [0.06, 0.08, 0.06, 0.08] });
  text(s, [
    '**离「是」模板 0.6、离「否」模板 2.4**：足够近，且明显更近 → 解码为“是”',
    '**若两个距离是 1.9 和 2.1**：都不够近，也分不出 → 判不出，提示再想一次',
  ], ex, 4.62, ew, 1.2, { size: 11, gap: 6 });
  text(s, '数值为示意。实际每段脑电有几十到几百个特征指标，各指标先标准化再算距离。', ex, 5.92, ew, 0.6, { size: 10, color: K.muted });
}

// ───────────────────────── 7 运行机制 · 算法模型与预测任务 ─────────────────────────
{
  const s = addSlide('运行机制 · 各模块的算法模型与预测任务');
  const b = { bold: true };
  const c = { align: 'center' };
  table(s, [
    [['模块', HEAD], ['输入', HEAD], ['预测任务', HEAD], ['首选模型', HEAD], ['备选模型', HEAD], ['上线', { ...HEAD, ...c }]],
    [['电极接触检测', b], '各电极阻抗与信号', '每个电极：良好 / 不良（规则判断）', '阻抗阈值 + 信号幅值检查', '—', ['一期', c]],
    [['信号预处理', b], '原始脑电', '不做预测，输出干净的脑电', '带通滤波、陷波、ICA、共平均参考', 'ASR 自动去伪迹', ['一期', c]],
    [['是 / 否解码器', b], '按键后 3 秒脑电', '**2 分类**：是 / 否，另可判不出', '黎曼最小距离分类（MDM）', '多域特征 + LDA；EEGNet', ['一期', c]],
    [['生活需求解码器', b], '按键后 3 秒脑电', '**4 分类**：每条生活需求一类，另可判不出', 'MDM', '切空间特征 + 逻辑回归 / SVM；EEGNet', ['一期', c]],
    [['任务态检测器', b], '连续脑电，1 秒一窗，每 0.5 秒判一次', '**2 分类**：在想 / 空闲；连续 3 窗为“在想”才触发', '频带能量 + LDA', 'MDM', ['二期', c]],
    [['感受表达解码器', b], '按键后 3 秒脑电', '**4 分类**：每条感受一类，另可判不出', 'MDM', '同生活需求解码器', ['二期', c]],
    [['紧急需求解码器', b], '自动触发后 3 秒脑电', '**4 分类**：每条一类，另可判不出；标准更严，减少误报', 'MDM', '同生活需求解码器', ['三期', c]],
  ], M, 1.15, CW, [1.6, 2.05, 3.2, 2.25, 2.33, 0.9], { size: 11, rowH: [0.42, 0.56, 0.56, 0.56, 0.56, 0.64, 0.56, 0.64] });
  text(s, [
    '**个人模型**：每个解码器都按使用者本人单独训练。校准时每类约 40 次、每次 3 秒；是 / 否约 7 分钟，4 条语句约 13 分钟（含提示与间隔）。',
    '**评估**：交叉验证准确率要明显高于随机水平（2 分类 50%，4 分类 25%），同时统计判不出的比例。',
    '**先传统、后深度**：先用 MDM、LDA 等传统方法（数据少也能训练，快，可解释）；数据积累后再试 EEGNet 等深度模型。',
  ], M, 5.92, CW, 1.1, { size: 11, gap: 5 });
}

// ───────────────────────── 8 功能 ─────────────────────────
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
  chip(s, '生活需求', bx + bw - 0.42 - 1.25, py, { colors: [K.white, K.accent], size: 10, w: 1.25, h: 0.34 });
  // 使用记录
  const rx = bx + bw + 0.14, rw = x0 + w0 - 0.16 - rx;
  card(rx, cy0, rw, chh);
  text(s, '使用记录', rx + 0.15, cy0 + 0.1, rw, 0.3, { size: 10.5, bold: true, valign: 'middle' });
  [['10:42', '我渴了'], ['10:15', '是'], ['09:58', '否'], ['09:30', '我想上厕所']].forEach(([t, v], i) => {
    const y = cy0 + 0.5 + i * 0.68;
    text(s, t, rx + 0.15, y, rw - 0.2, 0.24, { size: 9, color: K.muted, valign: 'middle' });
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
    ['生活需求', '按「说需求」，识别使用者想的是哪一条生活需求'],
    ['显示与播报', '结果大字显示，同时语音播报'],
    ['判不出时', '提示再想一次；生活需求判不出时，改为逐条问是 / 否'],
    ['使用记录', '保存每次的结果和时间，可回看'],
    ['个人校准', '首次使用前校准，之后可随时重新校准'],
  ].forEach(([t, d], i) => {
    const y = 1.15 + i * 0.73;
    circle(s, lx, y + 0.04, 0.3, String(i + 1), { size: 11, fill: K.warn });
    text(s, t, lx + 0.42, y, lw - 0.42, 0.34, { size: 13, bold: true, valign: 'middle' });
    text(s, d, lx + 0.42, y + 0.33, lw - 0.42, 0.36, { size: 10.5, color: K.muted, valign: 'top' });
  });
  box(s, lx, 6.35, lw, 0.5, [{ t: '二期起：感受表达、自动发现想表达；三期：紧急需求自动识别', size: 11, color: K.new }], { kind: 'user', margin: 6 });
}

// ───────────────────────── 9 分期产品 ─────────────────────────
// 每一期都是能单独使用的完整产品。上方一排写每期重点；表里每一项单独一个框：第一期写全（灰框），
// 第二、三期只列本期新增（绿框，标“＋”），沿用的部分用一行灰字带过，每期加了几项一数便知
{
  const s = addSlide('分期产品');
  const hw = 1.15, pw = (CW - hw) / 3;
  const colX = (i) => M + hw + i * pw;
  text(s, '每一期都包含前一期的全部内容，单独拿出来就能用；绿框为本期新增，一框一项。',
    M + 3, 0.35, CW - 3, 0.6, { size: 12, color: K.muted, align: 'right', valign: 'middle' });
  // 每期重点
  const hy = 1.08, hh = 0.68;
  text(s, '本期重点', M, hy, hw - 0.1, hh, { size: 13.5, bold: true, valign: 'middle' });
  [
    ['第一期 · V1.0', '照护者按键，能回答是 / 否、说生活需求'],
    ['第二期 · V2.0', '系统能发现使用者“在想”，新增感受表达'],
    ['第三期 · V3.0', '紧急需求自动识别，不用等照护者'],
  ].forEach(([t, d], i) => {
    const x = colX(i) + 0.08, w = pw - 0.3;
    tbox(s, x, hy, w, hh, [{ t, size: 14.5, color: K.accent }, { t: d, size: 12.5, bold: true, color: i ? K.new : K.ink }]);
    if (i < 2) tarrow(s, [[x + w, hy + hh / 2], [colX(i + 1) + 0.08, hy + hh / 2]]);
  });

  // 每格是几排，每排几项（同排的项等宽并列）。项为字符串（第一期，\n 处换行）、add()（本期新增）、
  // corpus()（语料：左边类别，右边语句）；keep() 是沿用说明，只写灰字不加框
  const keep = (t) => ({ keep: t });
  const add = (t) => ({ t: `＋${t}`, add: true });
  const corpus = (label, words, isNew) => ({ label, words, add: isNew });
  const grid = [
    ['物理模块', [
      [['采集头环', '放大器', 'PC 端'], ['照护按键：「回答」「说需求」两键']],
      [[keep('沿用第一期')], [add('照护按键加「说感受」键')]],
      [[keep('沿用第二期，无新增')]],
    ]],
    ['运行机制', [
      [['触发：照护者按键'], ['是 / 否解码器\n（2 分类）', '生活需求解码器\n（4 分类）'], ['判不出：提示再想一次\n生活需求判不出时，改为逐条问是 / 否']],
      [[keep('沿用第一期')], [add('任务态检测器（2 分类）\n发现“在想”，提醒照护者按键')], [add('感受表达解码器（4 分类）')]],
      [[keep('沿用第二期')], [add('发现“在想”后直接识别\n识别出即紧急播报，否则提醒照护者')], [add('紧急需求解码器（4 分类）')]],
    ]],
    ['搭载功能', [
      [['信号检查', '个人校准'], ['是 / 否应答', '生活需求表达'], ['显示与语音播报', '使用记录']],
      [[keep('沿用第一期')], [add('感受表达')], [add('自动发现想表达，提醒照护者')]],
      [[keep('沿用第二期')], [add('紧急需求自动识别，紧急播报')]],
    ]],
    ['语料', [
      [[corpus('是 / 否', ['是', '否'])], [corpus('生活需求', LIFE)]],
      [[keep('沿用第一期')], [corpus('＋感受表达', FEELINGS, true)]],
      [[keep('沿用第二期')], [corpus('＋紧急需求', URGENT, true)]],
    ]],
  ];

  // 尺寸：先按字数估出每项的高度，再定每行行高
  const PAD = 0.08, GAP = 0.06, SIZE = 13, LABEL = 1.05;
  const cw = pw - 2 * PAD;
  const pairs = (a) => (a.length > 2 ? [a.slice(0, 2), a.slice(2)] : [a]).map((p) => p.join('　'));
  const itemH = (it, w) => {
    if (it.keep) return 0.24;
    if (it.words) return 0.1 + pairs(it.words).length * 0.27;
    const t = typeof it === 'string' ? it : it.t;
    const n = t.split('\n').reduce((sum, l) => sum + Math.ceil((textWidth(l, SIZE) * 1.06) / (w - 0.14)), 0);
    return 0.1 + n * 0.23;
  };
  const layout = (rows) => {
    let y = 0;
    const out = rows.map((items) => {
      const iw = (cw - (items.length - 1) * GAP) / items.length;
      const h = Math.max(...items.map((it) => itemH(it, iw)));
      const r = { y, h, iw, items };
      y += h + GAP;
      return r;
    });
    return { rows: out, h: y - GAP };
  };
  const laid = grid.map(([, cells]) => cells.map(layout));
  const rowH = laid.map((cells) => Math.max(...cells.map((c) => c.h)) + 2 * PAD);

  // 底表：只有行名和边框，各项画在上面
  const gy = hy + hh + 0.14;
  const tint = { fill: { color: 'EEF3FA' } };
  const rowHead = (t, fill = K.surface2, color = K.ink) => [t, { bold: true, fontSize: 14, color, fill: { color: fill }, align: 'center' }];
  table(s, grid.map(([name], ri) => {
    const isCorpus = name === '语料';
    return [isCorpus ? rowHead(name, K.accentSoft, K.accent) : rowHead(name), ...[0, 1, 2].map(() => ['', isCorpus ? tint : {}])];
  }), M, gy, CW, [hw, pw, pw, pw], { rowH });

  const BASE = { fill: K.white, line: '7F8B99', lw: 0.75, color: K.ink, bold: false };
  const NEW = { fill: 'EAF6F0', line: K.new, lw: 1, color: K.new, bold: true };
  let ry = gy;
  laid.forEach((cells, ri) => {
    cells.forEach((cell, ci) => {
      const x0 = colX(ci) + PAD, y0 = ry + PAD;
      cell.rows.forEach(({ y, h, iw, items }) => items.forEach((it, k) => {
        const x = x0 + k * (iw + GAP);
        if (it.keep) return text(s, it.keep, x, y0 + y, iw, h, { size: 12, color: K.muted, valign: 'middle' });
        const st = it.add ? NEW : BASE;
        if (it.words) {
          rect(s, x, y0 + y, iw, h, { fill: K.white, line: st.line, lw: st.lw });
          text(s, it.label, x + 0.1, y0 + y, LABEL - 0.1, h, { size: 12, bold: true, color: it.add ? K.new : K.muted, valign: 'middle' });
          text(s, pairs(it.words), x + LABEL, y0 + y, iw - LABEL - 0.08, h, { size: 14, bold: true, color: K.accent, valign: 'middle', gap: 0, lh: 1.1 });
          return;
        }
        const lines = (typeof it === 'string' ? it : it.t).split('\n');
        s.addText(lines.map((l, i) => ({ text: l, options: { breakLine: i < lines.length - 1 } })), {
          shape: pres.shapes.RECTANGLE, x, y: y0 + y, w: iw, h, fill: { color: st.fill }, line: { color: st.line, width: st.lw },
          fontFace: FONT, fontSize: SIZE, color: st.color, bold: st.bold, align: 'left', valign: 'middle', margin: 5, lineSpacingMultiple: 1.05,
        });
      }));
    });
    ry += rowH[ri];
  });
  console.log(`分期产品：表格到 ${ry.toFixed(2)} 英寸，行高 ${rowH.map((h) => h.toFixed(2)).join(' / ')}`);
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

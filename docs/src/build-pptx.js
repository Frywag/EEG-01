'use strict';
// 生成产品方案 PPT：硬件系统（组成与数据流转、采集头环）→ 运行机制（解码流程、第一期识别与确认流程、
// 特征匹配原理、各模块的算法模型与预测任务）→ 功能 → 分期产品。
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

// 各期语料见 corpus.js（第一期生活需求 5 条；第二、三期各 4 条）
const { LIFE, FEELINGS, URGENT } = require('./corpus');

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

// ───────────────────────── 1 封面 ─────────────────────────
{
  const s = pres.addSlide({ masterName: 'COVER' });
  s.addText(DECK.date, { x: 0.9, y: 2.15, w: 6, h: 0.4, fontSize: 14, color: K.darkAccent, bold: true, margin: 0, isTextBox: true });
  s.addText(DECK.title, { placeholder: 'title' });
  s.addText(DECK.subtitle, { placeholder: 'subtitle' });
  s.addText(DECK.tagline, { x: 0.9, y: 4.45, w: 6, h: 0.4, fontSize: 14, color: K.strong, margin: 0, isTextBox: true });
  art(s, 'system', 7.05, 1.9, { w: 5.95 });
}

// ───────────────────────── 2 硬件系统 · 组成与数据流转 ─────────────────────────
// 左：整机渲染图，标出四个模块；右：数据流转图（系统之间传什么、怎么连）
{
  const s = addSlide('硬件系统 · 组成与数据流转');
  const img = art(s, 'system', 0.3, 1.75, { w: 6.1 });
  const tag = { size: 12, subSize: 10.5 };
  callout(s, img.at('userScreen'), [0.5, 1.7], ['④ 解码结果显示屏', { t: '小屏，给使用者看', sub: true }], { ...tag, side: 'above', w: 2.0 });
  callout(s, img.at('headband'), [2.75, 1.7], ['① 采集系统', { t: '头环，放大器集成在内', sub: true }], { ...tag, side: 'above', w: 2.0 });
  callout(s, img.at('monitor'), [4.9, 2.3], ['③ 脑电显示与操控屏', { t: '大屏，公共查看与操控', sub: true }], { ...tag, side: 'above', w: 1.75 });
  callout(s, img.at('hub'), [3.4, 5.75], ['② 总控系统', { t: '解码主机，顶部按键开始识别', sub: true }], { ...tag, w: 2.6 });

  // 右：数据流转图（传统框图：方框、细黑线；箭头上写传输内容，灰字为连接方式）
  const sysBox = (x, y, w, h, title, sub, steps, o = {}) => {
    rect(s, x, y, w, h, { line: T.line, lw: o.dash ? 1 : 1.25, dash: o.dash ? 'dash' : undefined, fill: K.white });
    text(s, [[title, { size: 12.5, bold: true }], ...sub.split('\n').map((t) => [t, { size: 10.5, color: K.muted }])], x + 0.12, y + 0.08, w - 0.24, 0.6, { gap: 1, lh: 1.05 });
    if (!steps) return;
    const sw = (w - 0.24 - (steps.length - 1) * 0.28) / steps.length, sy = y + h - 0.5;
    steps.forEach((t, i) => {
      const sx = x + 0.12 + i * (sw + 0.28);
      s.addText(t, { shape: pres.shapes.RECTANGLE, x: sx, y: sy, w: sw, h: 0.38, fill: { color: K.surface2 }, line: { color: '7F8B99', width: 0.75 },
        fontFace: FONT, fontSize: 11, bold: true, color: K.ink, align: 'center', valign: 'middle', margin: 0 });
      if (i < steps.length - 1) tarrow(s, [[sx + sw, sy + 0.19], [sx + sw + 0.28, sy + 0.19]]);
    });
  };
  // 箭头上的说明：白底盖住线段，黑字为数据，灰字为连接方式
  const label = (cx, cy, w, lines, how) => {
    const rs = lines.map((t, i) => ({ text: t, options: { fontSize: 11, bold: true, color: K.ink, breakLine: true } }));
    rs.push({ text: how, options: { fontSize: 10.5, color: K.muted } });
    const h = 0.2 * (lines.length + 1) + 0.08;
    s.addText(rs, { x: cx - w / 2, y: cy - h / 2, w, h, fill: { color: K.white }, align: 'center', valign: 'middle', margin: 0, lineSpacingMultiple: 1.0, fontFace: FONT });
  };
  const X0 = 6.7, X1 = 10.55, cx = (X0 + X1) / 2;
  // 采集系统
  sysBox(cx - 1.4, 1.15, 2.8, 1.0, '① 采集系统', '头环 · 放大器集成在后部', ['信号采集']);
  // 总控系统
  const y2 = 2.95, h2 = 1.3;
  sysBox(X0, y2, X1 - X0, h2, '② 总控系统', '解码主机 · 顶部按键开始一轮识别', ['预处理', '特征提取', '解码模型']);
  tarrow(s, [[cx, 2.15], [cx, y2]]);
  label(cx, 2.55, 1.9, ['用户脑电信号'], '蓝牙无线');
  // 云服务器（可选）
  const cX = 11.4;
  sysBox(cX, y2, SW - M - cX, h2, '云服务器', '可选：在云端完成\n预处理到解码', null, { dash: true });
  text(s, '4G / Wi-Fi', cX + 0.12, y2 + h2 - 0.38, SW - M - cX - 0.24, 0.28, { size: 10.5, color: K.muted, valign: 'middle' });
  const cy = y2 + 0.62;
  s.addShape(pres.shapes.LINE, { x: X1, y: cy, w: cX - X1, h: 0, line: { color: T.line, width: 1, dashType: 'dash', beginArrowType: 'triangle', endArrowType: 'triangle' } });
  text(s, '脑电数据', X1, cy - 0.3, cX - X1, 0.26, { size: 10.5, bold: true, align: 'center', valign: 'middle' });
  text(s, '解码结果', X1, cy + 0.05, cX - X1, 0.26, { size: 10.5, bold: true, align: 'center', valign: 'middle' });
  // 两块显示屏
  const y3 = 5.35, h3 = 1.15, w3 = 1.95;
  const c3 = X0 + w3 / 2, c4 = X1 - w3 / 2;
  sysBox(X0, y3, w3, h3, '③ 脑电显示与操控屏', '大屏 · 公共', ['输出']);
  sysBox(X1 - w3, y3, w3, h3, '④ 解码结果显示屏', '小屏 · 给使用者看', ['输出']);
  s.addShape(pres.shapes.LINE, { x: c3, y: y2 + h2, w: 0, h: y3 - y2 - h2, line: { color: T.line, width: 1, beginArrowType: 'triangle', endArrowType: 'triangle' } });
  label(c3, (y2 + h2 + y3) / 2, 1.85, ['↓ 实时波形、电极状态', '↑ 操控指令'], 'USB-C 有线');
  tarrow(s, [[c4, y2 + h2], [c4, y3]]);
  label(c4, (y2 + h2 + y3) / 2, 1.85, ['语句与提示音', '前 3 条选项、结果'], 'Wi-Fi 局域网');
  text(s, '方框下部为各系统承担的流程：信号采集 → 预处理 → 特征提取 → 解码模型 → 输出。虚线为可选的云端处理。',
    X0, 6.62, SW - M - X0, 0.4, { size: 10.5, color: K.muted, valign: 'middle' });
}

// ───────────────────────── 3 硬件系统 · 采集头环 ─────────────────────────
// 放大器集成在头环后部的信号单元里：电极 → 柔性排线（走在头带和弓里）→ 信号单元 → 蓝牙发到总控系统
{
  const s = addSlide('硬件系统 · 采集头环');
  const img = art(s, 'headband', 1.6, 1.25, { w: 4.6 });
  const t = { size: 11.5, subSize: 9.5 };
  const L = 1.5, Rx = 6.3;
  callout(s, img.at('cor'), [L, 2.2], ['两道弓', { t: '冠状、矢状交叉，弹性贴合头顶', sub: true }], { ...t, side: 'left', w: 1.0, h: 0.8 });
  callout(s, [img.at('pod'), img.at('podL')], [L, 3.7], ['多针干电极', { t: '头带和弓的内侧，不用导电膏', sub: true }], { ...t, side: 'left', w: 1.0, h: 0.8 });
  callout(s, img.at('ref'), [L, 5.55], ['耳后参考电极', { t: '参考 / 接地', sub: true }], { ...t, side: 'left', w: 1.0, h: 0.62 });
  callout(s, img.at('crown'), [Rx, 1.45], ['头顶中心盖', { t: '光环显示工作状态', sub: true }], { ...t, w: 1.1, h: 0.62 });
  callout(s, img.at('capS'), [Rx, 2.35], ['电极指示灯', { t: '接触良好亮绿灯', sub: true }], { ...t, w: 1.1, h: 0.62 });
  callout(s, img.at('light'), [Rx, 3.25], ['头带与光带', { t: '软质内衬；光带显示连接', sub: true }], { ...t, w: 1.1, h: 0.8 });
  callout(s, img.at('unit'), [Rx, 4.55], ['信号单元', { t: '放大器集成在这里（见右）', sub: true }], { ...t, w: 1.1, h: 0.8 });
  callout(s, img.at('usb'), [Rx, 5.75], ['充电口', { t: 'USB-C', sub: true }], { ...t, w: 1.1, h: 0.62 });

  // 右上：信号单元分解
  const ux = 7.6;
  text(s, '信号单元（分解）· 放大器集成在头环后部', ux, 1.12, SW - M - ux, 0.34, { size: 13, bold: true, valign: 'middle' });
  const u = art(s, 'unit', ux, 1.5, { w: 3.05 });
  const R = 10.7, tu = { size: 11.5, subSize: 10 };
  callout(s, u.at('ring'), [R, 1.85], ['外壳与状态光环', { t: '电量、连接状态', sub: true }], { ...tu, w: 2.1 });
  callout(s, u.at('radio'), [R, 2.6], ['信号板', { t: '前端放大、模数转换、蓝牙', sub: true }], { ...tu, w: 2.1 });
  callout(s, u.at('battery'), [R, 3.35], ['锂电池', { t: 'USB-C 充电', sub: true }], { ...tu, w: 2.1 });
  callout(s, u.at('flex'), [R, 4.1], ['内壳与柔性排线', { t: '两端接各电极', sub: true }], { ...tu, w: 2.1 });

  // 右下：电极单元分解 + 信号怎么走
  const ey = 4.6;
  text(s, '电极单元（分解）', ux, ey, 2.2, 0.3, { size: 12, bold: true, valign: 'middle' });
  const el = art(s, 'electrode', ux + 0.05, ey + 0.4, { h: 1.9 });
  const te = { size: 10.5, subSize: 9.5, w: 1.15 };
  callout(s, el.at('flex'), [9.25, ey + 0.65], ['电极座', { t: '接柔性排线', sub: true }], te);
  callout(s, el.at('spring'), [9.25, ey + 1.3], ['弹簧', { t: '保持贴合压力', sub: true }], te);
  callout(s, el.at('pins'), [9.25, ey + 1.95], ['多针电极', { t: '穿过头发贴合头皮', sub: true }], te);
  const bx = 10.55, bw = SW - M - bx;
  rect(s, bx, ey, bw, 2.25, { fill: K.surface2, line: 'A9B4C0', lw: 0.75 });
  text(s, [
    ['**信号怎么走**', { size: 12 }],
    '电极 → 柔性排线（走在头带和弓里）→ 信号单元',
    '信号单元放大、数字化后，用蓝牙发到总控系统',
    '整个头环没有外接导线',
  ], bx + 0.14, ey + 0.1, bw - 0.26, 2.05, { size: 10.5, gap: 4 });
}

// ───────────────────────── 5 运行机制 · 解码流程 ─────────────────────────
// 主线五步：信号采集 → 预处理 → 特征提取 → 解码模型 → 输出；
// 上方两路输入（触发、使用前校准得到的个人模型）都向下接入主线；下方括线标出各步在哪个系统
{
  const s = addSlide('运行机制 · 解码流程');
  const ws = [2.0, 2.3, 2.15, 2.5, 2.1];
  const g = (CW - ws.reduce((a, b) => a + b, 0)) / (ws.length - 1);
  const xs = [];
  ws.reduce((x, w) => (xs.push(x), x + w + g), M);
  const cxOf = (i) => xs[i] + ws[i] / 2;
  const my = 2.85, mh = 0.75, mid = my + mh / 2;
  [['信号采集'], ['预处理'], ['特征提取'], ['解码模型', { t: '算出各类概率', sub: true }], ['输出']].forEach((t, i) => {
    tbox(s, xs[i], my, ws[i], mh, t, { size: 14, subSize: 10.5 });
    if (i < ws.length - 1) tarrow(s, [[xs[i] + ws[i], mid], [xs[i + 1], mid]]);
  });
  // 每一步的做法
  [
    ['头环电极拾取脑电', '信号单元放大、数字化', '每个采样点带时间戳', '蓝牙发到总控系统'],
    ['按提示音截取，每次 3 秒，共 5 段', '0.5–100 Hz 带通滤波', '50 Hz 陷波', 'ICA 去除眼电、肌电', '共平均参考', '剔除接触不良的电极'],
    ['时域：幅值、方差', '频域：δ θ α β γ 能量', '时频：小波系数', '空域：协方差矩阵', '电极间连接：相干'],
    ['生活需求五分类：算出 5 条语句各自的概率', '5 段取平均，按概率取前 3 条', '是 / 否二分类：逐条确认时用', '二期起加感受表达，三期加紧急需求'],
    ['小屏显示前 3 条，逐条问是 / 否', '答“是”即输出：大字显示、语音播报', '大屏同步显示，写入使用记录'],
  ].forEach((lines, i) => {
    const dy = my + mh + 0.15, dh = 1.95;
    rect(s, xs[i], dy, ws[i], dh, { line: 'A9B4C0', lw: 0.75 });
    text(s, lines, xs[i] + 0.1, dy + 0.08, ws[i] - 0.18, dh - 0.14, { size: 11, gap: 3 });
  });

  // 上方：触发
  const ty = 1.5, th = 0.9;
  text(s, '触发', xs[0], 1.12, 2, 0.3, { size: 11.5, bold: true, color: K.muted, valign: 'middle' });
  tbox(s, xs[0], ty, xs[1] + ws[1] - xs[0], th, ['总控系统按键，开始一轮（一期起）', { t: '小屏显示语句，提示音引导使用者想 5 次', sub: true }, { t: '任务态检测发现“在想”时触发（二期起）', sub: true }], { size: 12, subSize: 10.5 });
  tarrow(s, [[cxOf(1), ty + th], [cxOf(1), my]]);
  // 上方：使用前校准 → 个人模型
  text(s, '使用前校准', xs[2], 1.12, 2, 0.3, { size: 11.5, bold: true, color: K.muted, valign: 'middle' });
  tbox(s, xs[2], ty, ws[2], th, ['想每条语句', { t: '每类约 40 次', sub: true }], { size: 12, subSize: 10.5 });
  tbox(s, xs[3], ty, ws[3], th, ['训练个人模型', { t: '每类得到一个特征模板', sub: true }], { size: 12, subSize: 10.5 });
  tarrow(s, [[xs[2] + ws[2], ty + th / 2], [xs[3], ty + th / 2]]);
  tarrow(s, [[cxOf(3), ty + th], [cxOf(3), my]]);

  // 各步在哪个系统
  const by = 6.05;
  bracket(s, xs[0], xs[0] + ws[0], by, '① 采集系统');
  bracket(s, xs[1], xs[3] + ws[3], by, '② 总控系统（可选：放到云端）');
  bracket(s, xs[4], xs[4] + ws[4], by, '③ ④ 两块显示屏');
  text(s, '各模型都是个人模型，用本人校准时采集的数据训练。第二期起，任务态检测在后台持续分析脑电，发现“在想”时发出触发。',
    M, 6.62, CW, 0.36, { size: 11, color: K.muted, valign: 'middle' });
}

// ───────────────────────── 第一期 · 识别与确认流程 ─────────────────────────
// 仿传统理论模型图：自上而下分层（输入 → 识别 → 确认 → 输出），层间用空心箭头；
// 每层是一个大方框，框内分栏写细节；右侧竖排括号标出各层
{
  const s = addSlide('第一期 · 识别与确认流程');
  const ink = K.ink;
  const fbox = (x, y, w, h, title, notes = [], o = {}) => {
    const rs = [{ text: title, options: { fontSize: o.size || 14, bold: true, color: ink, breakLine: notes.length > 0 } }];
    notes.forEach((n, i) => {
      const d = typeof n === 'string' ? { t: n } : n;
      rs.push({ text: d.t, options: { fontSize: o.noteSize || 11.5, color: d.color || ink, bold: !!d.bold, breakLine: i < notes.length - 1 } });
    });
    s.addText(rs, {
      shape: pres.shapes.RECTANGLE, x, y, w, h, fill: { color: K.white }, line: { color: T.line, width: 1 },
      align: 'center', valign: 'middle', margin: 4, lineSpacingMultiple: 1.08,
    });
  };
  const down = (cx, y1, y2) => s.addShape(pres.shapes.DOWN_ARROW, {
    x: cx - 0.16, y: y1, w: 0.32, h: y2 - y1, fill: { color: K.white }, line: { color: T.line, width: 1 },
  });
  // 栏：标题 + 说明，居中
  const cell = (x, y, w, h, title, note, o = {}) => text(s, [[title, { size: o.size || 13.5, bold: true }], [note, { size: o.noteSize || 11.5 }]],
    x + 0.3, y, w - 0.6, h, { align: 'center', valign: 'middle', gap: 3, lh: 1.08 });
  const vline = (x, y, h) => s.addShape(pres.shapes.LINE, { x, y, w: 0, h, line: { color: 'A9B4C0', width: 0.75 } });
  const right = 12.1, cols = [M, 5.0, 8.55, right]; // 三栏分界（与第一层三个输入对齐）

  // 第一层：输入
  const ay = 1.1, ah = 1.0;
  fbox(cols[0], ay, cols[1] - cols[0] - 0.2, ah, '总控系统 · 按键开始', ['（小屏显示 5 条语句，提示音引导使用者想其中一句）', { t: LIFE.join('、'), color: K.accent, bold: true }], { noteSize: 10.5 });
  fbox(cols[1] + 0.2, ay, cols[2] - cols[1] - 0.4, ah, '采集系统', ['（头环，放大器集成在内：拾取、放大脑电，蓝牙传到总控系统）'], { noteSize: 11 });
  fbox(cols[2] + 0.2, ay, right - cols[2] - 0.2, ah, '个人特征模板', ['（使用前校准：每条想约 40 次，取平均）'], { noteSize: 11 });
  const mids = [0, 1, 2].map((i) => (cols[i] + cols[i + 1]) / 2);
  const by = 2.42, bh = 1.25;
  mids.forEach((x) => down(x, ay + ah + 0.05, by - 0.04));

  // 第二层：识别（三栏，栏间箭头向右）
  rect(s, M, by, right - M, bh, { line: T.line, lw: 1.25 });
  [1, 2].forEach((i) => { vline(cols[i], by, bh); tarrow(s, [[cols[i] - 0.17, by + bh / 2], [cols[i] + 0.17, by + bh / 2]]); });
  cell(cols[0], by, cols[1] - cols[0], bh, '① 想 5 次', '每听到一次提示音，在心里想同一句，共 5 次');
  cell(cols[1], by, cols[2] - cols[1], bh, '② 截取脑电，提取特征指标', '每次提示音后 3 秒，共 5 段；滤波、去除干扰后提取');
  cell(cols[2], by, right - cols[2], bh, '③ 生活需求五分类模型', '和 5 条语句的特征模板比，算出每条的概率；5 段取平均，按概率取前 3 条');

  // 第三层：确认模式（按概率逐条问，栏间箭头写“否”）
  const cy = 4.1, ch = 1.45, hh = 0.42;
  down((M + right) / 2, by + bh + 0.05, cy - 0.04);
  rect(s, M, cy, right - M, ch, { line: T.line, lw: 1.25 });
  text(s, '**确认模式**　小屏显示这 3 条，按概率从高到低逐条问“是不是想……”；提示音后使用者想“是”或“否”，由是 / 否二分类模型判定',
    M + 0.15, cy, right - M - 0.3, hh, { size: 11.5, valign: 'middle' });
  hline(s, M, cy + hh, right - M, { color: 'A9B4C0' });
  const qw = (right - M) / 4, qx = (k) => M + k * qw;
  [['问第 1 条', '概率最高的一条'], ['问第 2 条', '第 1 条答“否”时'], ['问第 3 条', '第 2 条答“否”时'], ['三条都答“否”', '回到①，重新想一轮']].forEach(([t, n], k) => {
    cell(qx(k), cy + hh, qw, ch - hh, t, n, { size: 13.5, noteSize: 11 });
    if (k < 3) {
      vline(qx(k + 1), cy + hh, ch - hh);
      tarrow(s, [[qx(k + 1) - 0.2, cy + hh + (ch - hh) / 2], [qx(k + 1) + 0.2, cy + hh + (ch - hh) / 2]]);
      text(s, '否', qx(k + 1) - 0.2, cy + hh + (ch - hh) / 2 - 0.32, 0.4, 0.26, { size: 11, bold: true, align: 'center', valign: 'middle' });
    }
  });

  // 第四层：输出（任何一问答“是”）
  const oy = 5.98, oh = 0.72;
  [0, 1, 2].forEach((k) => {
    const x = qx(k) + qw / 2;
    down(x, cy + ch + 0.05, oy - 0.04);
    text(s, '是', x + 0.22, cy + ch + 0.08, 0.4, 0.3, { size: 12, bold: true, valign: 'middle' });
  });
  fbox(qx(0), oy, qx(3) - qx(0), oh, '输出', ['（小屏大字显示 · 语音播报 · 大屏同步显示 · 写入使用记录）']);

  // 右侧竖排括号：标出各层
  const rx = right + 0.1;
  [[ay, ah, '输入'], [by, bh, '识别'], [cy, ch, '确认'], [oy, oh, '输出']].forEach(([y, h, t]) => {
    s.addShape(pres.shapes.RIGHT_BRACE, { x: rx, y, w: 0.15, h, line: { color: T.line, width: 1 } });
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
  tbox(s, cx[0], r3, cw[0], r3h, ['新的一段脑电', { t: '提示音后 3 秒', sub: true }]);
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
    '生活需求解码器做法相同：5 条语句各有一个模板，离得越近概率越高；5 段取平均后按概率取前 3 条，再用是 / 否逐条确认。',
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
    [['是 / 否解码器', b], '确认时，提示音后 3 秒脑电', '**2 分类**：是 / 否，另可判不出', '黎曼最小距离分类（MDM）', '多域特征 + LDA；EEGNet', ['一期', c]],
    [['生活需求解码器', b], '提示音后 3 秒脑电，共 5 段', '**5 分类**：算出每条语句的概率，5 段取平均，取前 3 条', 'MDM', '切空间特征 + 逻辑回归 / SVM；EEGNet', ['一期', c]],
    [['任务态检测器', b], '连续脑电，1 秒一窗，每 0.5 秒判一次', '**2 分类**：在想 / 空闲；连续 3 窗为“在想”才触发', '频带能量 + LDA', 'MDM', ['二期', c]],
    [['感受表达解码器', b], '提示音后 3 秒脑电', '**4 分类**：每条感受一类，另可判不出', 'MDM', '同生活需求解码器', ['二期', c]],
    [['紧急需求解码器', b], '自动触发后 3 秒脑电', '**4 分类**：每条一类，另可判不出；标准更严，减少误报', 'MDM', '同生活需求解码器', ['三期', c]],
  ], M, 1.15, CW, [1.55, 2.4, 3.3, 2.1, 2.1, 0.88], { size: 11, rowH: [0.42, 0.56, 0.56, 0.56, 0.56, 0.64, 0.56, 0.64] });
  text(s, [
    '**个人模型**：每个解码器都按使用者本人单独训练。校准时每类约 40 次、每次 3 秒；是 / 否约 7 分钟，5 条语句约 17 分钟（含提示与间隔）。',
    '**评估**：交叉验证准确率要明显高于随机水平（2 分类 50%，4 分类 25%，5 分类 20%）；生活需求另看想的那句落在前 3 条的比例。',
    '**先传统、后深度**：先用 MDM、LDA 等传统方法（数据少也能训练，快，可解释）；数据积累后再试 EEGNet 等深度模型。',
  ], M, 5.92, CW, 1.1, { size: 11, gap: 5 });
}

// ───────────────────────── 8 功能 ─────────────────────────
// 两块屏的界面：左为大屏（脑电实时显示与操控），右为小屏（给使用者看：想其中一句、逐条确认）；编号对应右下功能
{
  const s = addSlide('功能');
  const num = (n, x, y) => circle(s, x - 0.16, y - 0.16, 0.32, n, { size: 11.5, fill: K.warn });
  const screen = (name, x, y, w, caption) => {
    const b = 0.09;
    const { h } = (() => { const a = ART[name]; return { h: (w * a.h) / a.w }; })();
    rect(s, x - b, y - b, w + 2 * b, h + 2 * b, { fill: '2A3039', r: 0.1 });
    const img = art(s, name, x, y, { w });
    text(s, caption, x - b, y + h + b + 0.06, w + 2 * b, 0.32, { size: 12, bold: true, valign: 'middle' });
    return img;
  };
  const mon = screen('uiMonitor', 0.6, 1.25, 6.0, '③ 大屏：脑电实时显示与操控（公共查看，操作人员使用）');
  const pick = screen('uiPick', 7.05, 1.25, 2.75, '④ 小屏：想其中一句');
  const conf = screen('uiConfirm', 10.0, 1.25, 2.75, '④ 小屏：逐条确认');
  const at = (img, fx, fy) => [img.x + fx * img.w, img.y + fy * img.h];
  num('1', ...at(mon, 0.155, 0.142));
  num('2', ...at(mon, 0.44, 0.142));
  num('3', ...at(mon, 0.95, 0.142));
  num('4', ...at(mon, 0.955, 0.55));
  num('5', ...at(pick, 0.84, 0.19));
  num('6', ...at(conf, 0.85, 0.5));
  num('7', ...at(conf, 0.86, 0.3));

  // 功能说明（两栏）
  const items = [
    ['信号检查', '显示每个电极的接触状态，全部良好再开始'],
    ['实时脑电', '实时显示各通道波形，标出正在截取的 3 秒'],
    ['操控', '开始识别、个人校准、暂停 / 结束；总控系统的按键也可开始'],
    ['解码概率', '显示 5 条语句各自的概率，前 3 条高亮'],
    ['想其中一句', '小屏显示 5 条语句，提示音引导使用者想 5 次'],
    ['逐条确认', '按概率逐条问“是不是想……”，使用者想“是”或“否”'],
    ['显示与播报', '答“是”后大字显示、语音播报，并写入使用记录'],
  ];
  const lx = 7.0, colW = (SW - M - lx - 0.25) / 2, ly = 3.5, rowH = 0.78;
  items.forEach(([t, d], i) => {
    const x = lx + (i < 4 ? 0 : colW + 0.25), y = ly + (i % 4) * rowH;
    circle(s, x, y + 0.03, 0.3, String(i + 1), { size: 11, fill: K.warn });
    text(s, t, x + 0.4, y, colW - 0.4, 0.32, { size: 13, bold: true, valign: 'middle' });
    text(s, d, x + 0.4, y + 0.32, colW - 0.4, 0.44, { size: 10.5, color: K.ink, valign: 'top' });
  });
  box(s, lx + colW + 0.25, ly + 3 * rowH + 0.02, colW, 0.62, [{ t: '二期起：感受表达、自动发现想表达', size: 11, color: K.new }, { t: '三期：紧急需求自动识别', size: 11, color: K.new }], { kind: 'user', margin: 4 });
  text(s, '界面为示意；示例中解码结果前 3 条为“我渴了”“我饿了”“我想上厕所”，正在确认第 1 条。', M + 0.1, 6.7, 6.2, 0.3, { size: 10.5, color: K.muted, valign: 'middle' });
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
    ['第一期 · V1.0', '按键开始，识别生活需求并逐条确认'],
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
      [['采集系统（头环）', '总控系统（按键）'], ['两块显示屏：大屏、小屏']],
      [[keep('沿用第一期')], [add('总控系统加「说感受」键')]],
      [[keep('沿用第二期，无新增')]],
    ]],
    ['运行机制', [
      [['触发：按键开始，提示音引导想 5 次'], ['生活需求五分类\n按概率取前 3 条', '是 / 否二分类\n逐条确认'], ['确认：按概率逐条问，答“是”即输出\n三条都答“否”，重新想一轮']],
      [[keep('沿用第一期')], [add('任务态检测器（2 分类）\n发现“在想”，提醒照护者按键')], [add('感受表达解码器（4 分类）')]],
      [[keep('沿用第二期')], [add('发现“在想”后直接识别\n识别出即紧急播报，否则提醒照护者')], [add('紧急需求解码器（4 分类）')]],
    ]],
    ['搭载功能', [
      [['信号检查', '个人校准'], ['实时脑电与操控', '生活需求识别'], ['逐条确认', '显示播报与记录']],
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
    if (it.words) return 0.1 + pairs(it.words).length * 0.26;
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
          text(s, pairs(it.words), x + LABEL, y0 + y, iw - LABEL - 0.08, h, { size: 13, bold: true, color: K.accent, valign: 'middle', gap: 0, lh: 1.1 });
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

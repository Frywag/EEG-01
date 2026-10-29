'use strict';
// 生成汇报用 PPT：先用系统架构图给出产品全貌，再按期介绍（每期都是能独立使用的产品）：
// 产品架构、硬件需求、使用流程、算法原理、开发流程。
// 图形全部用原生形状绘制，可在 PowerPoint 中直接修改。
// 依赖：先运行 render-figures.js（生成 build/icon-*.png 图标）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const OUT = path.join(__dirname, '..', '脑机接口产品方案.pptx');
const BUILD = path.join(__dirname, 'build');

const DECK = {
  title: '脑机接口辅助沟通产品方案',
  subtitle: 'EEG + 言语想象 · 产品组成、功能模块与分期规划',
  date: '2026 年 10 月 29 日',
};

// 第一期需求语句：按“基本、优先”排序，取前 4–6 条
const NEEDS = [
  ['我身体不舒服', '关系到安全，各种不适都从这里报'],
  ['我想上厕所', '生理需求，等不了'],
  ['我渴了', '生理需求'],
  ['我饿了', '生理需求'],
  ['我要坐起来', '体位与舒适'],
  ['我要吃药', '用药'],
  ['我累了', '休息'],
  ['我困了', '休息'],
];

// 配色取自 theme.js（浅色），十六进制不带 #
const K = {
  ink: '16202B', muted: '566475', line: 'D5DCE4', strong: '94A3B4', edge: '5B6979', white: 'FFFFFF',
  surface2: 'ECF0F4', accent: '1D58A6', accentSoft: 'E1EAF7', warn: '98600E', warnSoft: 'F7ECD8',
  new: '0A7A60', newSoft: 'DEF2EA', crit: 'B3302A', dark: '16202B', darkPanel: '1E2A38', darkAccent: '7DA9EE',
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
    { placeholder: { options: { name: 'title', type: 'title', x: 0.9, y: 2.75, w: 8.4, h: 1.0, fontSize: 40, bold: true, color: K.white, align: 'left', valign: 'middle', margin: 0 }, text: '' } },
    { placeholder: { options: { name: 'subtitle', type: 'body', x: 0.9, y: 3.8, w: 8.4, h: 0.55, fontSize: 20, color: 'C9D3DE', align: 'left', valign: 'middle', margin: 0 }, text: '' } },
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
  // 运行流程里按“谁来做”区分颜色
  care: { fill: K.warnSoft, line: K.warn, lw: 1.25 },
  user: { fill: K.newSoft, line: K.new, lw: 1.25 },
  host: { fill: K.accentSoft, line: K.accent, lw: 1.25 },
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

function hline(slide, x, y, w, o = {}) {
  slide.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color: o.color || K.line, width: o.width || 0.75, dashType: o.dash || 'solid' } });
}

function chip(slide, label, x, y, o = {}) {
  const [fg, bg] = o.colors;
  const size = o.size || 10.5;
  const w = o.w || textWidth(label, size) + 0.26;
  const h = o.h || 0.28;
  slide.addText(label, {
    shape: pres.shapes.ROUNDED_RECTANGLE, x, y, w, h, rectRadius: h / 2, fill: { color: bg },
    line: { color: bg, width: 0.5 }, fontSize: size, bold: true, color: fg, align: 'center', valign: 'middle', margin: 0,
  });
  return w;
}

// 圆形底色上的图标（图标由 render-figures.js 渲染为 build/icon-<名称>-<色调>.png）
function iconDisc(slide, name, x, y, d, tone = 'accent', bg = K.accentSoft) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg, width: 0.5 } });
  const s = d * 0.56;
  slide.addImage({ path: path.join(BUILD, `icon-${name}-${tone}.png`), x: x + (d - s) / 2, y: y + (d - s) / 2, w: s, h: s, altText: '' });
}

// ───────────────────────── 系统架构图（全貌与各期共用） ─────────────────────────
// 按使用顺序画：使用前校准 → 使用者佩戴设备 → 原始脑电进入解码模块（信号层 → 特征层 → 解码层）→ 输出；
// 照护者通过交互层按键触发解码。phase 为 0 时画全貌，模块按上线期着色。
const A = {
  bigX: 3.6, bigW: 6.6, bigY: 2.3, bigH: 2.35, layY: 2.78, layH: 1.72,
  calY: 1.2, calH: 0.68, keyY: 4.95, keyH: 0.6, outX: 10.65,
};
A.L = [[A.bigX + 0.175, 1.95], [A.bigX + 0.175 + 1.95 + 0.3, 1.7], [A.bigX + 0.175 + 1.95 + 0.3 + 1.7 + 0.3, 2.0]];
A.midY = A.layY + A.layH / 2;

function archDiagram(s, phase) {
  const overview = phase === 0;
  const shown = (p) => overview || p <= phase;
  // 新增模块：全貌里第二期的模块用绿色，各期页里本期新增的用绿色
  const fresh = (p) => (overview ? p === 2 : p === phase && phase > 1);
  const chipBox = (x, y, w, t, isNew) =>
    box(s, x, y, w, 0.36, [{ t, size: 11.5, bold: false, color: isNew ? K.new : K.ink }], { kind: isNew ? 'user' : 'plain', margin: 2 });

  // 使用前：校准
  tag(s, '使用前', M, A.calY + A.calH / 2, { align: 'left', size: 12, bold: true, color: K.accent });
  rect(s, A.bigX, A.calY, A.bigW, A.calH, { fill: K.accentSoft, r: 0.1, name: '使用前校准' });
  text(s, '使用前校准', A.bigX + 0.2, A.calY, 1.5, A.calH, { size: 13.5, bold: true, valign: 'middle' });
  const calStep = phase >= 2 || overview ? '按提示依次想各类语句，并记录静息状态' : '按提示依次想各类语句，每类若干次';
  box(s, A.bigX + 1.75, A.calY + 0.14, 3.0, 0.4, [{ t: calStep, size: 11, bold: false, color: fresh(2) && phase === 2 ? K.new : K.ink }],
    { kind: phase === 2 ? 'user' : 'plain', margin: 2 });
  arrow(s, [[A.bigX + 4.75, A.calY + A.calH / 2], [A.bigX + 5.05, A.calY + A.calH / 2]]);
  box(s, A.bigX + 5.05, A.calY + 0.14, 1.4, 0.4, [{ t: '训练个人模型', size: 11 }], { margin: 2 });
  const [dx, dw] = A.L[2];
  const modelX = dx + dw / 2;
  arrow(s, [[modelX, A.calY + A.calH], [modelX, A.layY]], { color: K.accent });
  tag(s, '个人模型', modelX + 0.08, (A.calY + A.calH + A.bigY) / 2, { align: 'left', color: K.accent, bold: true });

  // 使用中：使用者 → 采集设备 → 解码模块 → 输出
  tag(s, '使用中', M, A.bigY + 0.2, { align: 'left', size: 12, bold: true, color: K.accent });
  iconDisc(s, 'user-round', 0.6, A.midY - 0.42, 0.85, 'accent', K.accentSoft);
  text(s, '使用者', 0.45, A.midY + 0.5, 1.15, 0.3, { size: 12, bold: true, align: 'center', valign: 'middle' });
  box(s, 1.72, A.midY - 0.5, 1.08, 1.0, [{ t: '脑电采集', size: 12 }, { t: '设备', size: 12 }]);
  arrow(s, [[1.45, A.midY], [1.72, A.midY]]);
  arrow(s, [[2.8, A.midY], [A.bigX, A.midY]], { color: K.accent, width: 1.75 });
  tag(s, '原始脑电', 3.2, A.midY - 0.2, { color: K.accent, bold: true, size: 10.5 });

  rect(s, A.bigX, A.bigY, A.bigW, A.bigH, { fill: K.white, line: K.accent, lw: 1.5, r: 0.12, name: '解码模块' });
  text(s, '解码模块（运行在主机上）', A.bigX + 0.2, A.bigY + 0.08, 4, 0.36, { size: 13, bold: true, color: K.accent, valign: 'middle' });
  const layers = [
    ['信号层', [['数据接收', 1], ['信号检查', 1], ['预处理', 1]]],
    ['特征层', [['特征提取', 1]]],
    ['解码层', [['是 / 否模型', 1], [phase >= 2 ? `需求模型（+第${phase === 2 ? '二' : '三'}批）` : '需求模型', phase >= 2 ? phase : 1], ['任务态检测', 2]]],
  ];
  layers.forEach(([name, mods], i) => {
    const [x, w] = A.L[i];
    rect(s, x, A.layY, w, A.layH, { fill: K.surface2, r: 0.08, name });
    text(s, name, x, A.layY + 0.06, w, 0.32, { size: 12.5, bold: true, align: 'center', valign: 'middle' });
    mods.filter(([, p]) => shown(p)).forEach(([t, p], j) => chipBox(x + 0.12, A.layY + 0.45 + j * 0.42, w - 0.24, t, fresh(p)));
    if (i < 2) arrow(s, [[x + w, A.midY], [A.L[i + 1][0], A.midY]]);
  });
  const [fx, fw] = A.L[1];
  text(s, ['时域 · 频域 · 时频', '空域 · 电极间连接'], fx + 0.1, A.layY + 0.9, fw - 0.2, 0.7, { size: 10.5, color: K.muted, align: 'center', gap: 2 });

  // 输出
  arrow(s, [[A.bigX + A.bigW, A.midY], [A.outX, A.midY]], { color: K.accent, width: 1.75 });
  const ow = SW - M - A.outX;
  rect(s, A.outX, A.bigY, ow, A.bigH, { fill: K.surface2, r: 0.12, name: '输出' });
  text(s, '输出', A.outX, A.bigY + 0.12, ow, 0.36, { size: 13, bold: true, align: 'center', valign: 'middle' });
  ['屏幕显示', '语音播报', '使用记录'].forEach((t, j) => chipBox(A.outX + 0.2, A.layY + 0.45 + j * 0.42, ow - 0.4, t, false));

  // 照护者 → 交互层 → 触发解码
  const kx = dx, kw = dw;
  box(s, kx, A.keyY, kw, A.keyH, [{ t: '交互层', size: 12 }, { t: '按键：回答 / 说需求', sub: true, size: 10.5 }], { kind: 'care' });
  arrow(s, [[kx + kw / 2, A.keyY], [kx + kw / 2, A.layY + A.layH]], { color: K.warn });
  tag(s, '触发', kx + kw / 2 + 0.08, (A.keyY + A.layY + A.layH) / 2 + 0.04, { align: 'left', color: K.warn, bold: true });
  iconDisc(s, 'user-round', kx - 1.05, A.keyY, 0.6, 'muted', K.warnSoft);
  tag(s, '照护者', kx - 1.15, A.keyY + 0.3, { align: 'right', size: 12, bold: true, color: K.ink });
  arrow(s, [[kx - 0.45, A.keyY + A.keyH / 2], [kx, A.keyY + A.keyH / 2]], { color: K.warn });
}

// 底部横条：标题在左，内容在右
function strip(s, title, y = 5.85, h = 1.1) {
  rect(s, M, y, CW, h, { fill: K.surface2, r: 0.1 });
  text(s, title, M + 0.2, y, 1.4, h, { size: 13, bold: true, valign: 'middle' });
  return { x: M + 1.65, y, h };
}

// ───────────────────────── 1 封面 ─────────────────────────
{
  const s = pres.addSlide({ masterName: 'COVER' });
  s.addText(DECK.date, { x: 0.9, y: 2.15, w: 6, h: 0.4, fontSize: 14, color: K.darkAccent, bold: true, margin: 0, isTextBox: true });
  s.addText(DECK.title, { placeholder: 'title' });
  s.addText(DECK.subtitle, { placeholder: 'subtitle' });
  iconDisc(s, 'brain', 9.75, 2.0, 2.6, 'ondark', K.darkPanel);
}

// ───────────────────────── 2 产品全貌 ─────────────────────────
{
  const s = addSlide('产品全貌');
  archDiagram(s, 0);
  // 图例
  let lx = SW - M;
  [['第二期新增', 'user'], ['第一期', 'plain']].forEach(([t, k]) => {
    const tw = textWidth(t, 11) + 0.05;
    lx -= tw;
    text(s, t, lx, 0.5, tw, 0.3, { size: 11, color: K.muted, valign: 'middle' });
    lx -= 0.32;
    rect(s, lx, 0.56, 0.24, 0.18, { fill: STYLE[k].fill, line: STYLE[k].line, lw: 1 });
    lx -= 0.3;
  });
  // 分期路线
  const { x, y, h } = strip(s, '分期路线');
  const items = [
    ['第一期 · 原型机', '按键触发：是 / 否应答（1a）、需求表达（1b）'],
    ['第二期', '自由表达：任务态检测自动触发；第二批语料'],
    ['第三期', '第三批语料'],
  ];
  const ws = [4.35, 3.9, 1.85], g = 0.25;
  let cx = x;
  items.forEach(([t, d], i) => {
    rect(s, cx, y + 0.15, ws[i], h - 0.3, { fill: K.white, r: 0.08 });
    text(s, [[t, { bold: true, size: 12.5, color: K.accent }], [d, { size: 11.5 }]], cx + 0.15, y + 0.15, ws[i] - 0.25, h - 0.3, { gap: 2, valign: 'middle' });
    if (i < items.length - 1) arrow(s, [[cx + ws[i], y + h / 2], [cx + ws[i] + g, y + h / 2]]);
    cx += ws[i] + g;
  });
}

// ───────────────────────── 3 第一期 · 产品架构 ─────────────────────────
{
  const s = addSlide('第一期 · 产品架构');
  archDiagram(s, 1);
  const { x, y, h } = strip(s, '本期语料');
  text(s, '应答语句：是 / 否　　需求语句：按优先级取前 4–6 条', x, y + 0.08, 8, 0.4, { size: 12.5, bold: true, valign: 'middle' });
  let cx = x;
  NEEDS.forEach(([t], i) => {
    const label = `${'①②③④⑤⑥⑦⑧'[i]} ${t}`;
    const colors = i < 4 ? [K.white, K.accent] : i < 6 ? [K.accent, K.accentSoft] : [K.muted, K.white];
    cx += chip(s, label, cx, y + 0.56, { colors, size: 11, h: 0.34 }) + 0.1;
  });
}

// ───────────────────────── 4 第一期 · 硬件需求 ─────────────────────────
{
  const s = addSlide('第一期 · 硬件需求');
  text(s, '第一期需要一套脑电采集设备和一台带屏幕的主机，以下为两者的最低要求，后续各期沿用。',
    M, 1.05, CW, 0.4, { size: 14 });
  const top = 1.75, ch = 4.95, cw = 5.6, gap = CW - 2 * cw;
  const card = (x, icon, title, who, items) => {
    rect(s, x, top, cw, ch, { fill: K.surface2, r: 0.12, name: title });
    iconDisc(s, icon, x + 0.3, top + 0.28, 0.8, 'accent', K.white);
    text(s, title, x + 1.3, top + 0.28, cw - 1.5, 0.45, { size: 19, bold: true, valign: 'middle' });
    text(s, who, x + 1.3, top + 0.72, cw - 1.5, 0.32, { size: 12, color: K.muted, valign: 'middle' });
    text(s, '至少需要：', x + 0.32, top + 1.3, 2, 0.32, { size: 13, bold: true, color: K.accent, valign: 'middle' });
    text(s, items, x + 0.32, top + 1.72, cw - 0.6, ch - 1.85, { size: 14, gap: 9, bullet: true, lh: 1.2 });
  };
  card(M, 'brain', '脑电采集设备', '使用者佩戴', [
    '稳定采集头皮脑电，电极位置能覆盖解码需要的脑区',
    '**实时输出原始脑电数据，开放数据接口**，不能只给处理后的指标',
    '能反馈每个电极的接触状态',
    '轻便舒适，适合卧床长时间佩戴，戴起来简单',
    '与主机之间传输稳定、延迟低，续航够连续使用',
  ]);
  const bx = M + cw + gap;
  card(bx, 'tablet', '主机（含屏幕）', '放在床旁，照护者操作', [
    '实时接收采集设备的数据',
    '算力够实时运行解码模型，几秒内出结果',
    '屏幕能清楚显示识别结果和需求清单',
    '扬声器能语音播报',
    '照护者能方便地按键操作（实体键或触屏均可）',
    '能安装运行我们开发的软件，能存储使用记录和脑电数据',
  ]);
  const ay = top + ch / 2;
  arrow(s, [[M + cw, ay], [bx, ay]], { color: K.accent, width: 1.75 });
  tag(s, '原始脑电', M + cw + gap / 2, ay - 0.22, { size: 11, color: K.accent, bold: true });
  tag(s, '实时传输', M + cw + gap / 2, ay + 0.22);
}

// ───────────────────────── 5 第一期 · 使用流程 ─────────────────────────
// 按“谁来做”区分颜色的流程行；返回列坐标函数，供各期使用流程页共用
function actorLegend(s) {
  let lx = SW - M;
  [['主机', 'host'], ['使用者', 'user'], ['照护者', 'care']].forEach(([t, k]) => {
    const tw = textWidth(t, 11.5) + 0.05;
    lx -= tw;
    text(s, t, lx, 0.5, tw, 0.3, { size: 11.5, color: K.muted, valign: 'middle' });
    lx -= 0.32;
    rect(s, lx, 0.56, 0.24, 0.18, { fill: STYLE[k].fill, line: STYLE[k].line, lw: 1 });
    lx -= 0.3;
  });
}
const FLOW = { cx0: 1.75, g: 0.3 };
FLOW.w = (SW - M - FLOW.cx0 - 5 * FLOW.g) / 6;
FLOW.X = (i) => FLOW.cx0 + i * (FLOW.w + FLOW.g);
function flowRow(s, label, y, h, steps) {
  const { X, w } = FLOW;
  text(s, label, M, y, FLOW.cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle' });
  steps.forEach(([col, kind, lines, span = 1], j) => {
    const bw = span * w + (span - 1) * FLOW.g;
    box(s, X(col), y, bw, h, lines, { kind, size: 12.5, subSize: 10.5, pill: kind === 'solid' });
    if (j < steps.length - 1) arrow(s, [[X(col) + bw, y + h / 2], [X(steps[j + 1][0]), y + h / 2]]);
  });
}

{
  const s = addSlide('第一期 · 使用流程');
  actorLegend(s);
  const { X, w } = FLOW;
  flowRow(s, '使用前', 1.2, 0.65, [
    [0, 'care', ['佩戴采集设备']],
    [1, 'host', ['信号检查']],
    [2, 'user', ['使用前校准', { t: '按提示想几遍', sub: true }]],
    [3, 'solid', ['开始使用']],
  ]);
  const y1 = 2.45, h = 0.9;
  flowRow(s, '1a 应答', y1, h, [
    [0, 'care', ['照护者提问']],
    [1, 'care', ['按“回答”键']],
    [2, 'host', ['提示音']],
    [3, 'user', ['想“是”或“否”', { t: '约 3 秒', sub: true }]],
    [4, 'host', ['是 / 否识别']],
    [5, 'host', ['显示并播报结果']],
  ]);
  const yl = y1 + h + 0.42;
  arrow(s, [[X(4) + w / 2, y1 + h], [X(4) + w / 2, yl], [X(1) + w / 2, yl], [X(1) + w / 2, y1 + h]]);
  tag(s, '判不出：提示再问一次', (X(1) + X(4) + w) / 2, yl, { bg: true, size: 11 });
  const y2 = 4.55;
  flowRow(s, '1b 需求表达', y2, h, [
    [1, 'care', ['按“说需求”键']],
    [2, 'host', ['提示音']],
    [3, 'user', ['想一条需求', { t: '约 3 秒', sub: true }]],
    [4, 'host', ['需求识别']],
    [5, 'host', ['显示并播报该需求']],
  ]);
  const yb = 6.05;
  arrow(s, [[X(4) + w / 2, y2 + h], [X(4) + w / 2, yb]]);
  tag(s, '判不出', X(4) + w / 2 + 0.08, (y2 + h + yb) / 2, { align: 'left' });
  box(s, X(3), yb, 2 * w + FLOW.g, 0.7, ['转为逐条问是 / 否', { t: '照护者按清单逐条问，按 1a 的方式回答', sub: true }], { kind: 'care', size: 12.5 });
}

// ───────────────────────── 6 第一期 · 模型训练与识别流程 ─────────────────────────
{
  const s = addSlide('第一期 · 模型训练与识别流程');
  const cx0 = 1.6, g = 0.3, w = (SW - M - cx0 - 5 * g) / 6;
  const X = (i) => cx0 + i * (w + g);
  const yA = 1.3, yB = 3.1, h = 0.95;
  text(s, '使用前\n（训练）', M, yA, cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle', color: K.accent });
  text(s, '使用中\n（识别）', M, yB, cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle', color: K.accent });
  box(s, X(0), yA, w, h, ['按提示想各类语句', { t: '每类若干次，带标签', sub: true }], { kind: 'user' });
  box(s, X(0), yB, w, h, ['按键后截取', { t: '几秒脑电', sub: false, size: 12.5 }], { kind: 'care' });
  // 预处理、特征提取两条路径共用
  box(s, X(1), yA, w, yB + h - yA, ['预处理'], { size: 14 });
  box(s, X(2), yA, w, yB + h - yA, ['特征提取'], { size: 14 });
  [yA, yB].forEach((y) => {
    arrow(s, [[X(0) + w, y + h / 2], [X(1), y + h / 2]]);
    arrow(s, [[X(1) + w, y + h / 2], [X(2), y + h / 2]]);
    arrow(s, [[X(2) + w, y + h / 2], [X(3), y + h / 2]]);
  });
  box(s, X(3), yA, w, h, ['训练分类模型', { t: '学习每一类的特征规律', sub: true }], { kind: 'accent' });
  box(s, X(3), yB, w, h, ['个人模型', { t: '算出各类的匹配得分', sub: true }], { kind: 'accent' });
  arrow(s, [[X(3) + w / 2, yA + h], [X(3) + w / 2, yB]], { color: K.accent });
  tag(s, '得到本人的个人模型', X(3) + w / 2 + 0.08, (yA + h + yB) / 2, { align: 'left', color: K.accent, bold: true });
  box(s, X(4), yB, w, h, ['判定规则', { t: '最高分够高且明显领先', sub: true }], { kind: 'host' });
  arrow(s, [[X(3) + w, yB + h / 2], [X(4), yB + h / 2]]);
  box(s, X(5), yB, w, h * 0.42, [{ t: '输出结果', size: 12.5, color: K.white }], { kind: 'solid' });
  box(s, X(5), yB + h * 0.58, w, h * 0.42, [{ t: '判不出', size: 12.5 }], { kind: 'note' });
  arrow(s, [[X(4) + w, yB + h * 0.21], [X(5), yB + h * 0.21]]);
  arrow(s, [[X(4) + w, yB + h * 0.79], [X(5), yB + h * 0.79]]);

  // 各环节的常用方法
  const my = 4.45, mh = 1.85;
  text(s, '常用方法', M, my, cx0 - M - 0.1, 0.4, { size: 13, bold: true, valign: 'middle' });
  hline(s, cx0, my - 0.12, X(5) + w - cx0);
  [
    [1, '带通滤波、去除工频干扰、去除眼动和肌电伪迹'],
    [2, '时域、频域、时频、空域及电极间连接等多类特征；也可由神经网络直接从数据中学习特征'],
    [3, '传统方法：线性判别分析、支持向量机、黎曼几何分类等\n深度学习：卷积神经网络等'],
    [4, '最高得分超过设定标准，且比第二名高出足够多，才输出；否则判不出'],
  ].forEach(([i, t]) => {
    rect(s, X(i), my, w, mh, { fill: K.surface2, r: 0.08 });
    text(s, t.split('\n'), X(i) + 0.12, my + 0.12, w - 0.24, mh - 0.2, { size: 11.5, color: K.ink, gap: 6, lh: 1.2 });
  });
}

// ───────────────────────── 7 第一期 · 判定原理 ─────────────────────────
{
  const s = addSlide('第一期 · 判定原理');
  // 左：是 / 否模型——特征空间里两类样本各成一团
  const lx = M, lw = 5.75, top = 1.2, ph = 5.7;
  rect(s, lx, top, lw, ph, { fill: K.surface2, r: 0.12, name: '是 / 否模型' });
  text(s, '是 / 否模型', lx + 0.25, top + 0.15, 3, 0.4, { size: 16, bold: true, valign: 'middle' });
  text(s, '特征空间（示意）', lx + 0.25, top + 0.55, 3, 0.3, { size: 11, color: K.muted, valign: 'middle' });
  const px = lx + 0.35, py = top + 1.0, pw = lw - 0.7, phh = 3.35;
  rect(s, px, py, pw, phh, { fill: K.white, r: 0.06 });
  const dots = (cx, cy, color, seed) => {
    const pts = [[-0.45, -0.2], [-0.2, 0.25], [0.1, -0.35], [0.3, 0.1], [-0.05, 0.05], [0.45, -0.15], [-0.35, 0.35], [0.2, 0.38], [-0.15, -0.45], [0.05, 0.25]];
    pts.forEach(([dx, dy], i) => {
      const d = 0.13;
      s.addShape(pres.shapes.OVAL, { x: cx + dx * (1 + (seed + i) % 3 * 0.1) - d / 2, y: cy + dy - d / 2, w: d, h: d, fill: { color }, line: { color, width: 0.5 } });
    });
    s.addShape(pres.shapes.OVAL, { x: cx - 0.8, y: cy - 0.75, w: 1.6, h: 1.5, fill: { type: 'none' }, line: { color, width: 1, dashType: 'dash' } });
  };
  const yesC = [px + 1.35, py + 1.15], noC = [px + 3.6, py + 2.15];
  dots(yesC[0], yesC[1], K.accent, 0);
  dots(noC[0], noC[1], K.warn, 1);
  tag(s, '“是”的样本', yesC[0], yesC[1] - 0.95, { color: K.accent, bold: true, size: 11.5 });
  tag(s, '“否”的样本', noC[0], noC[1] + 0.95, { color: K.warn, bold: true, size: 11.5 });
  // 新样本 A：靠近“是”；新样本 B：离两类都远
  const a = [px + 2.35, py + 1.45], b = [px + 3.85, py + 0.5];
  const star = (p, color) => s.addShape(pres.shapes.STAR_5_POINT || 'star5', { x: p[0] - 0.14, y: p[1] - 0.14, w: 0.28, h: 0.28, fill: { color }, line: { color: K.white, width: 0.75 } });
  s.addShape(pres.shapes.LINE, { x: yesC[0], y: Math.min(yesC[1], a[1]), w: a[0] - yesC[0], h: Math.abs(a[1] - yesC[1]), line: { color: K.accent, width: 1, dashType: 'dash' } });
  star(a, K.ink);
  star(b, K.strong);
  tag(s, '新样本 A', a[0] + 0.2, a[1] + 0.02, { align: 'left', bold: true, color: K.ink, size: 11 });
  tag(s, '新样本 B', b[0] - 0.2, b[1], { align: 'right', bold: true, color: K.muted, size: 11 });
  text(s, [
    ['**A** 离“是”更近 → 判为“是”', {}],
    ['**B** 离两类都远 → 判不出，提示再问一次', {}],
  ], px, py + phh + 0.2, pw, 0.8, { size: 12.5, gap: 4 });

  // 右：需求模型——各条需求的匹配得分
  const rx = lx + lw + 0.35, rw = SW - M - rx;
  rect(s, rx, top, rw, ph, { fill: K.surface2, r: 0.12, name: '需求模型' });
  text(s, '需求模型', rx + 0.25, top + 0.15, 3, 0.4, { size: 16, bold: true, valign: 'middle' });
  text(s, '各条需求的匹配得分（示意）', rx + 0.25, top + 0.55, 4, 0.3, { size: 11, color: K.muted, valign: 'middle' });
  const names = NEEDS.slice(0, 5).map(([t]) => t);
  const cases = [
    ['例一', [0.06, 0.08, 0.66, 0.12, 0.08], '“我渴了”得分最高且明显领先 → 输出“我渴了”', 2],
    ['例二', [0.07, 0.06, 0.40, 0.37, 0.10], '“渴”“饿”得分接近 → 判不出，转为逐条问是 / 否', -1],
  ];
  const lab = 1.45, bx0 = rx + 0.3 + lab, bmax = rw - lab - 0.75, rowH = 0.27;
  cases.forEach(([t, vals, verdict, win], k) => {
    const cy = top + 1.0 + k * 2.4;
    rect(s, rx + 0.2, cy, rw - 0.4, 2.2, { fill: K.white, r: 0.08 });
    text(s, t, rx + 0.35, cy + 0.08, 1, 0.3, { size: 12, bold: true, color: K.accent, valign: 'middle' });
    vals.forEach((v, i) => {
      const y = cy + 0.45 + i * rowH;
      text(s, names[i], rx + 0.3, y, lab - 0.1, rowH, { size: 10.5, color: K.muted, align: 'right', valign: 'middle' });
      const color = i === win ? K.accent : i === 2 || i === 3 ? (win < 0 ? K.warn : K.strong) : K.strong;
      rect(s, bx0, y + 0.05, Math.max(0.04, v * bmax), rowH - 0.1, { fill: color });
    });
    // 设定标准
    const tx = bx0 + 0.5 * bmax;
    s.addShape(pres.shapes.LINE, { x: tx, y: cy + 0.4, w: 0, h: 5 * rowH + 0.1, line: { color: K.crit, width: 1.25, dashType: 'dash' } });
    tag(s, '设定标准', tx, cy + 0.3, { size: 9.5, color: K.crit });
    text(s, verdict, rx + 0.35, cy + 1.85, rw - 0.7, 0.3, { size: 11.5, bold: true, color: win >= 0 ? K.accent : K.warn, valign: 'middle' });
  });
}

// ───────────────────────── 8 第一期 · 开发流程 ─────────────────────────
// 开发流程页的列：准备 → 采集数据 → 建立模型 → 主机软件 → 联调测试 → 结果
function devHeader(s) {
  const { X, w } = FLOW;
  ['准备', '采集数据', '建立模型', '主机软件', '联调测试'].forEach((t, i) => {
    text(s, t, X(i), 1.2, w, 0.35, { size: 12.5, bold: true, color: K.muted, align: 'center', valign: 'middle' });
  });
  hline(s, FLOW.cx0, 1.62, X(5) + w - FLOW.cx0, { color: K.line });
}
function devLine(s, label, y, steps, done, h = 0.95) {
  const { X, w } = FLOW;
  text(s, label, M, y, FLOW.cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle' });
  steps.forEach(([col, lines], i) => {
    box(s, X(col), y, w, h, lines, { size: 12, subSize: 10.5 });
    const next = i < steps.length - 1 ? steps[i + 1][0] : done ? 5 : null;
    if (next !== null && next === col + 1) arrow(s, [[X(col) + w, y + h / 2], [X(next), y + h / 2]]);
  });
  if (done) box(s, FLOW.X(5), y + 0.15, w, h - 0.3, [{ t: done, size: 13 }], { kind: 'solid', pill: true });
}

{
  const s = addSlide('第一期 · 开发流程');
  devHeader(s);
  const { X, w } = FLOW;
  const yd = 1.95, hd = 0.75;
  text(s, '设备', M, yd, FLOW.cx0 - M - 0.1, hd, { size: 13, bold: true, valign: 'middle' });
  box(s, X(0), yd, X(2) + w - X(0), hd, ['按硬件需求选定采集设备和主机'], { kind: 'note', size: 12.5 });
  const ya = 3.25, yb = 4.95, h = 0.95;
  devLine(s, '1a', ya, [
    [0, ['设计采集流程', { t: '提示方式、每类次数', sub: true }]],
    [1, ['采集是 / 否数据', { t: '含静息状态', sub: true }]],
    [2, ['是 / 否模型', { t: '训练并离线测试', sub: true }]],
    [3, ['主机软件', { t: '校准、是 / 否识别、显示播报', sub: true }]],
    [4, ['实时联调测试']],
  ], '1a 可以使用');
  devLine(s, '1b', yb, [
    [0, ['确定第一期语料', { t: '4–6 条', sub: true }]],
    [1, ['采集需求语句数据']],
    [2, ['需求模型', { t: '训练并离线测试', sub: true }]],
    [3, ['主机软件', { t: '加入需求识别', sub: true }]],
    [4, ['实时联调测试']],
  ], '1b 可以使用');
  const ex = X(4) + w / 2, ey = yd + hd / 2;
  arrow(s, [[X(2) + w, ey], [ex, ey], [ex, ya]]);
  tag(s, '设备到位', (X(2) + w + ex) / 2, ey, { bg: true });
  arrow(s, [[X(3) + w / 2, ya + h], [X(3) + w / 2, yb]]);
  tag(s, '在 1a 基础上增加', X(3) + w / 2 + 0.08, (ya + h + yb) / 2, { align: 'left' });
  text(s, '采集数据、建立模型可先在实验室现有设备上进行，与设备选型同时推进；是 / 否和需求语句的数据可在同一批采集中完成。',
    M, 6.3, CW, 0.6, { size: 12.5, color: K.muted });
}

// ───────────────────────── 9 第二期 · 产品架构 ─────────────────────────
{
  const s = addSlide('第二期 · 产品架构');
  archDiagram(s, 2);
  const { x, y, h } = strip(s, '本期新增');
  text(s, [
    '**任务态检测**：使用者想说时不用等按键，主机自动发现并识别（自由表达）',
    '**需求模型**扩充第二批语料（待定）；校准时增加一段静息记录；硬件沿用第一期',
  ], x, y + 0.12, CW - 1.85, h - 0.2, { size: 12.5, gap: 4, valign: 'middle' });
}

// ───────────────────────── 10 第二期 · 使用流程 ─────────────────────────
{
  const s = addSlide('第二期 · 使用流程');
  actorLegend(s);
  const { X, w } = FLOW;
  flowRow(s, '使用前', 1.2, 0.65, [
    [0, 'care', ['佩戴采集设备']],
    [1, 'host', ['信号检查']],
    [2, 'user', ['使用前校准', { t: '另录一段静息', sub: true, color: K.new }]],
    [3, 'solid', ['开始使用']],
  ]);
  const y1 = 2.45, h = 0.9;
  flowRow(s, '自由表达', y1, h, [
    [0, 'user', ['想说一条需求', { t: '不用等按键', sub: true }]],
    [1, 'host', ['任务态检测', { t: '发现使用者在想', sub: true }]],
    [2, 'host', ['自动截取', { t: '这段脑电', sub: false, size: 12.5 }]],
    [3, 'host', ['需求识别']],
    [4, 'host', ['显示并播报该需求']],
  ]);
  const yb = 3.95;
  arrow(s, [[X(3) + w / 2, y1 + h], [X(3) + w / 2, yb]]);
  tag(s, '判不出', X(3) + w / 2 + 0.08, (y1 + h + yb) / 2, { align: 'left' });
  box(s, X(2), yb, 2 * w + FLOW.g, 0.7, ['转为逐条问是 / 否', { t: '照护者按清单逐条问，按应答方式回答', sub: true }], { kind: 'care', size: 12.5 });
  flowRow(s, '应答', 5.25, 0.9, [
    [0, 'care', ['照护者提问并按“回答”键', { t: '与第一期相同', sub: true }], 2],
    [2, 'user', ['想“是”或“否”']],
    [3, 'host', ['是 / 否识别']],
    [4, 'host', ['显示并播报结果']],
  ]);
}

// ───────────────────────── 11 第二期 · 任务态检测原理 ─────────────────────────
{
  const s = addSlide('第二期 · 任务态检测原理');
  const x0 = 2.1, x1 = SW - M - 0.1, n = 20, step = (x1 - x0) / n;
  const think = (i) => i >= 9 && i <= 14; // 第 9–14 个窗口对应“在想”
  // 行标签
  [['脑电', 1.7], ['滑动窗口', 2.88], ['“在想”得分', 5.1]].forEach(([t, y]) => text(s, t, M, y - 0.2, x0 - M - 0.15, 0.4, { size: 13, bold: true, valign: 'middle' }));
  // 示意脑电：空闲时起伏小，在想时变化明显
  const pts = [];
  const W = x1 - x0, baseY = 0.55;
  for (let k = 0; k <= 240; k++) {
    const t = k / 240, i = Math.floor(t * n);
    const amp = think(i) ? 0.42 : 0.14;
    const y = baseY - amp * (0.6 * Math.sin(k * 0.9) + 0.4 * Math.sin(k * 2.3 + 1)) ;
    pts.push({ x: +(t * W).toFixed(3), y: +Math.max(0.02, Math.min(1.08, y)).toFixed(3) });
  }
  s.addShape(pres.shapes.CUSTOM_GEOMETRY, { x: x0, y: 1.15, w: W, h: 1.1, points: pts, line: { color: K.accent, width: 1.25 }, fill: { type: 'none' } });
  rect(s, x0 + 9 * step, 1.13, 6 * step, 1.14, { line: K.new, lw: 1.25, dash: 'dash' });
  tag(s, '使用者开始想一条需求', x0 + 12 * step, 1.07, { color: K.new, bold: true, size: 11, bg: true });
  // 滑动窗口：每步向后移动半个窗口
  for (let i = 0; i < n - 1; i++) {
    const y = 2.65 + (i % 2) * 0.22;
    rect(s, x0 + i * step, y, 2 * step - 0.04, 0.16, { fill: think(i) ? K.newSoft : K.surface2, line: think(i) ? K.new : K.strong, lw: 0.75 });
  }
  text(s, '每个窗口约 1 秒，每次向后移动约 0.5 秒；每个窗口都与本人静息状态的特征比对，差别越大，“在想”得分越高',
    x0, 3.2, x1 - x0, 0.35, { size: 11.5, color: K.muted, valign: 'middle' });
  // 得分柱：空闲时偶有单个窗口超过标准，不触发；连续 3 个窗口超过才判定在想
  const by = 5.5, bmax = 1.6, thr = 0.55;
  const score = (i) => (think(i) ? [0.62, 0.78, 0.86, 0.84, 0.8, 0.7][i - 9] : i === 4 ? 0.6 : [0.18, 0.24, 0.15, 0.3, 0, 0.2, 0.27, 0.16, 0.33][i] ?? 0.2);
  for (let i = 0; i < n; i++) {
    const v = score(i);
    const over = v >= thr;
    rect(s, x0 + i * step + step * 0.2, by - v * bmax, step * 0.6, v * bmax, { fill: over ? (think(i) ? K.accent : K.warn) : K.strong });
  }
  hline(s, x0, by - thr * bmax, x1 - x0, { color: K.crit, dash: 'dash', width: 1.25 });
  tag(s, '设定标准', x0 - 0.08, by - thr * bmax, { align: 'right', size: 10.5, color: K.crit, bold: true });
  hline(s, x0, by, x1 - x0, { color: K.edge, width: 1 });
  tag(s, '单个窗口偶然超过：不触发', x0 + 4.5 * step, by - 0.6 * bmax - 0.2, { size: 10.5, color: K.warn, bold: true, bg: true });
  // 连续 3 个窗口超过 → 判定在想 → 触发需求识别
  const cxA = x0 + 9 * step, cxB = x0 + 12 * step;
  rect(s, cxA + 0.03, by - 0.95 * bmax, cxB - cxA - 0.06, 0.95 * bmax + 0.05, { line: K.accent, lw: 1.25, dash: 'dash' });
  const nx = x0 + 15.5 * step;
  arrow(s, [[cxB, by - 0.9 * bmax], [nx, by - 0.9 * bmax]], { color: K.accent });
  box(s, nx, by - 0.9 * bmax - 0.36, x1 - nx, 0.72, ['连续 3 个窗口超过标准', { t: '判定在想 → 自动触发需求识别', sub: true, color: K.accent }], { kind: 'accent', size: 12.5 });
  text(s, '时间 →', x1 - 0.8, by + 0.08, 0.8, 0.3, { size: 10.5, color: K.muted, align: 'right' });
  text(s, '要求“连续几个窗口”是为了避免偶然波动造成误触发；窗口长短、标准高低和连续个数都在开发中按测试结果确定。',
    M, 6.35, CW, 0.5, { size: 12.5, color: K.muted });
}

// ───────────────────────── 12 第二期 · 开发流程 ─────────────────────────
{
  const s = addSlide('第二期 · 开发流程');
  devHeader(s);
  const { X, w } = FLOW;
  const ya = 2.0, yb = 3.9, h = 0.95;
  devLine(s, '任务态检测', ya, [
    [0, ['设计采集流程', { t: '静息与想语句交替', sub: true }]],
    [1, ['采集两类数据', { t: '任务态和空闲态，含日常干扰', sub: true }]],
    [2, ['任务态检测模型', { t: '训练并离线测试', sub: true }]],
    [3, ['主机软件', { t: '加入自由表达', sub: true }]],
    [4, ['实时联调测试', { t: '重点看误触发', sub: true }]],
  ], '第二期可以使用');
  devLine(s, '第二批语料', yb, [
    [0, ['确定第二批语料']],
    [1, ['采集语句数据']],
    [2, ['需求模型扩充', { t: '重新训练并测试', sub: true }]],
  ], null);
  arrow(s, [[X(2) + w, yb + h / 2], [X(3) + w / 2, yb + h / 2], [X(3) + w / 2, ya + h]]);
  text(s, '硬件沿用第一期；主机软件在第一期基础上增加任务态检测和第二批语料。', M, 5.4, CW, 0.4, { size: 12.5, color: K.muted });
}

// ───────────────────────── 13 第三期 ─────────────────────────
{
  const s = addSlide('第三期 · 产品架构与开发');
  archDiagram(s, 3);
  const { x, y, h } = strip(s, '本期开发');
  const steps = ['确定第三批语料', '采集第三批语句数据', '需求模型扩充', '实时联调测试'];
  const sw = 1.95, g = 0.3;
  steps.forEach((t, i) => {
    box(s, x + i * (sw + g), y + 0.22, sw, h - 0.44, [{ t, size: 12 }]);
    arrow(s, [[x + i * (sw + g) + sw, y + h / 2], [x + (i + 1) * (sw + g), y + h / 2]]);
  });
  box(s, x + 4 * (sw + g), y + 0.27, 1.65, h - 0.54, [{ t: '第三期可以使用', size: 12.5 }], { kind: 'solid', pill: true });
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

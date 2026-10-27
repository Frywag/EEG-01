'use strict';
// 生成汇报用 PPT：以五期流程图为骨架，并入确认模式。
// 流程图、示意图全部用原生形状绘制，可在 PowerPoint 中直接修改；床旁显示屏用 render-figures.js 渲染的界面图。
// 依赖：先运行 render-figures.js（生成 build/scr-*.png 界面图与 build/icon-*.png 图标）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');
const { meta, PHASES, REFS } = require('./content');
const { citeRanges } = require('./inline');

const OUT = path.join(__dirname, '..', '脑机接口五期方案.pptx');
const BUILD = path.join(__dirname, 'build');

// 配色取自 theme.js（浅色），十六进制不带 #
const K = {
  ink: '16202B', muted: '566475', line: 'D5DCE4', strong: '94A3B4', edge: '5B6979', white: 'FFFFFF',
  surface2: 'ECF0F4', accent: '1D58A6', accentSoft: 'E1EAF7', crit: 'B3302A', critSoft: 'FAE5E2',
  warn: '98600E', warnSoft: 'F7ECD8', new: '0A7A60', newSoft: 'DEF2EA', dark: '16202B', darkMuted: '97A4B3',
  darkAccent: '7DA9EE',
};
const FONT = 'Microsoft YaHei';
const THEME = {
  name: '脑机接口五期方案',
  colors: {
    dk1: K.ink, lt1: K.white, dk2: K.muted, lt2: K.surface2, accent1: K.accent, accent2: K.crit,
    accent3: K.warn, accent4: K.new, accent5: K.edge, accent6: K.strong, hlink: K.accent, folHlink: K.muted,
  },
};

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.333 × 7.5 英寸，与原骨架一致
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = meta.title;
pres.subject = `${meta.stack} · ${meta.subtitle}`;

const SW = 13.333;
const M = 0.5; // 左右边距
const CW = SW - 2 * M;

// ───────────────────────── 版式 ─────────────────────────
const slideNo = { x: SW - 1.0, y: 7.1, w: 0.5, h: 0.28, fontSize: 9, color: K.strong, align: 'right' };
const titleOpts = { fontSize: 26, bold: true, color: K.ink, align: 'left', valign: 'middle', margin: 0 };

pres.defineSlideMaster({
  title: 'COVER',
  background: { color: K.dark },
  objects: [
    { placeholder: { options: { name: 'title', type: 'title', x: 0.9, y: 2.35, w: 11.5, h: 1.0, fontSize: 40, bold: true, color: K.white, align: 'left', valign: 'middle', margin: 0 }, text: '' } },
    { placeholder: { options: { name: 'subtitle', type: 'body', x: 0.9, y: 3.4, w: 11.5, h: 0.55, fontSize: 20, color: 'C9D3DE', align: 'left', valign: 'middle', margin: 0 }, text: '' } },
  ],
});
pres.defineSlideMaster({
  title: 'CONTENT',
  background: { color: K.white },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: M, y: 0.35, w: CW, h: 0.6, ...titleOpts }, text: '' } }],
  slideNumber: slideNo,
});
pres.defineSlideMaster({
  title: 'PHASE',
  background: { color: K.white },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 1.95, y: 0.35, w: 4.6, h: 0.6, ...titleOpts }, text: '' } }],
  slideNumber: slideNo,
});

// ───────────────────────── 文献编号 ─────────────────────────
// 按幻灯片中首次出现的顺序编号；完整条目写在引用页的备注里
const citeNum = {};
let citeCount = 0;
function cite(keys) {
  const nums = keys.map((k) => {
    if (!REFS[k]) throw new Error(`未定义的文献：${k}`);
    if (!citeNum[k]) citeNum[k] = ++citeCount;
    if (!slideCites.has(curSlide)) slideCites.set(curSlide, new Set());
    slideCites.get(curSlide).add(k);
    return citeNum[k];
  });
  return '[' + citeRanges(nums).map(([a, b]) => (a === b ? `${a}` : b === a + 1 ? `${a},${b}` : `${a}–${b}`)).join(',') + ']';
}

// ───────────────────────── 文字 ─────────────────────────
// 行内标记：**加粗**、[@key1,key2] 文献引用（上标）
function runs(str, o = {}) {
  const base = { fontSize: o.size || 14, color: o.color || K.ink };
  if (o.bold) base.bold = true;
  const out = [];
  const re = /\*\*(.+?)\*\*|\[@([\w,]+)\]/g;
  let last = 0, m;
  while ((m = re.exec(str))) {
    if (m.index > last) out.push({ text: str.slice(last, m.index), options: { ...base } });
    if (m[1]) out.push({ text: m[1], options: { ...base, bold: true, color: o.boldColor || K.ink } });
    else out.push({ text: cite(m[2].split(',')), options: { ...base, superscript: true, color: K.accent } });
    last = re.lastIndex;
  }
  if (last < str.length) out.push({ text: str.slice(last), options: { ...base } });
  return out;
}

// 多段落：items 为字符串或 [字符串, 段落选项]；段落选项会写到该段每个 run 上
function paras(items, o = {}) {
  const out = [];
  items.forEach((it, i) => {
    const [str, po] = Array.isArray(it) ? it : [it, {}];
    const rs = runs(str, { ...o, ...po });
    const pOpts = { paraSpaceAfter: o.gap ?? 6, ...(po.para || {}) };
    rs.forEach((r) => Object.assign(r.options, pOpts));
    if (i < items.length - 1) rs[rs.length - 1].options.breakLine = true;
    out.push(...rs);
  });
  return out;
}

function text(slide, str, x, y, w, h, o = {}) {
  const content = Array.isArray(str) ? paras(str, o) : runs(str, o);
  slide.addText(content, {
    x, y, w, h, margin: o.margin ?? 0, valign: o.valign || 'top', align: o.align || 'left',
    isTextBox: true, fill: o.fill ? { color: o.fill } : undefined, lineSpacingMultiple: o.lh || 1.15,
    objectName: o.name,
  });
}

// ───────────────────────── 图形（沿用原文档流程图样式） ─────────────────────────
const STYLE = {
  plain: { fill: K.white, line: K.strong, lw: 1 },
  accent: { fill: K.accentSoft, line: K.accent, lw: 1.5 },
  crit: { fill: K.critSoft, line: K.crit, lw: 1.5 },
  new: { fill: K.newSoft, line: K.new, lw: 1.5 },
  note: { fill: K.surface2, line: K.line, lw: 1 },
  ghost: { fill: K.white, line: K.strong, lw: 1, dash: 'dash', ink: K.strong, sub: K.strong },
  term: { fill: K.surface2, line: K.strong, lw: 1 },
  solid: { fill: K.accent, line: K.accent, lw: 1, ink: K.white, sub: 'D6E2F3' },
  gate: { fill: K.warnSoft, line: K.warn, lw: 1.25 },
};

// lines：字符串（主文字）或 {t, sub:true, color, bold, size}
function lineRuns(lines, st, o) {
  const arr = [].concat(lines);
  return arr.map((l, i) => {
    const d = typeof l === 'string' ? { t: l } : l;
    const isSub = d.sub;
    const opt = {
      fontSize: d.size || (isSub ? o.subSize || 10 : o.size || 12),
      color: d.color || (isSub ? st.sub || K.muted : st.ink || K.ink),
      bold: d.bold ?? (!isSub && o.bold !== false),
      breakLine: i < arr.length - 1,
    };
    return { text: d.t, options: opt };
  });
}

function box(slide, x, y, w, h, lines, o = {}) {
  const st = STYLE[o.kind || 'plain'];
  slide.addText(lineRuns(lines, st, o), {
    shape: o.pill ? pres.shapes.ROUNDED_RECTANGLE : pres.shapes.ROUNDED_RECTANGLE,
    x, y, w, h, rectRadius: o.pill ? h / 2 : o.r ?? 0.08,
    fill: { color: st.fill }, line: { color: st.line, width: st.lw, dashType: st.dash || 'solid' },
    align: o.align || 'center', valign: 'middle', margin: o.margin ?? 3, lineSpacingMultiple: 1.05,
    objectName: o.name,
  });
}

// 菱形：形状与文字分开放，文字框比菱形内接矩形宽，避免中文被挤成竖排
function dia(slide, cx, cy, w, h, lines, o = {}) {
  const st = STYLE[o.kind || 'plain'];
  slide.addShape(pres.shapes.DIAMOND, {
    x: cx - w / 2, y: cy - h / 2, w, h, fill: { color: st.fill }, line: { color: st.line, width: st.lw },
    objectName: o.name,
  });
  slide.addText(lineRuns(lines, st, o), {
    x: cx - w * 0.36, y: cy - h * 0.32, w: w * 0.72, h: h * 0.64, align: 'center', valign: 'middle',
    margin: 0, isTextBox: true, lineSpacingMultiple: 1.0,
  });
}

// 折线箭头：pts 为 [[x,y],...]，只走水平/竖直线段，箭头画在最后一段末端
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
  const size = o.size || 10;
  const w = o.w || textWidth(str, size) + 0.08;
  const h = size / 72 + 0.08;
  const left = o.align === 'right' ? x - w : o.align === 'left' ? x : x - w / 2;
  slide.addText(str, {
    x: left, y: y - h / 2, w, h, fontSize: size, color: o.color || K.muted, bold: !!o.bold,
    align: o.align || 'center', valign: 'middle', margin: 0, isTextBox: true,
    fill: o.bg ? { color: o.bg === true ? K.white : o.bg } : undefined,
  });
}

// 估算文字宽度（英寸）：中文按字号计，西文按 0.55 倍
function textWidth(str, pt) {
  let w = 0;
  for (const ch of String(str)) w += /[\u0000-ÿ]/.test(ch) ? pt * 0.55 : pt;
  return w / 72;
}

function circle(slide, x, y, d, label, o = {}) {
  slide.addText(label, {
    shape: pres.shapes.OVAL, x, y, w: d, h: d, fill: { color: o.fill || K.accent }, line: { color: o.fill || K.accent, width: 0.75 },
    fontSize: o.size || 14, bold: true, color: o.color || K.white, align: 'center', valign: 'middle', margin: 0,
  });
}

function rect(slide, x, y, w, h, o = {}) {
  slide.addShape(o.r ? pres.shapes.ROUNDED_RECTANGLE : pres.shapes.RECTANGLE, {
    x, y, w, h, rectRadius: o.r, fill: o.fill ? { color: o.fill, transparency: o.transparency || 0 } : { type: 'none' },
    line: o.line ? { color: o.line, width: o.lw || 1, dashType: o.dash || 'solid' } : { type: 'none' },
    objectName: o.name,
  });
}

function pngSize(file) {
  const b = fs.readFileSync(file);
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
}

const PCOLOR = { P0: [K.crit, K.critSoft], P1: [K.warn, K.warnSoft], P2: [K.muted, K.surface2] };
function chip(slide, label, x, y, o = {}) {
  const [fg, bg] = o.colors || PCOLOR[label];
  const size = o.size || 10;
  const w = o.w || textWidth(label, size) + 0.24;
  const h = o.h || 0.26;
  slide.addText(label, {
    shape: pres.shapes.ROUNDED_RECTANGLE, x, y, w, h, rectRadius: h / 2, fill: { color: bg },
    line: o.line ? { color: o.line, width: 1, dashType: o.dash || 'solid' } : { color: bg, width: 0.5 },
    fontSize: size, bold: true, color: fg, align: 'center', valign: 'middle', margin: 0,
  });
  return w;
}

// 圆形底色上的图标（图标由 render-figures.js 渲染为 build/icon-<名称>-<色调>.png）
function iconDisc(slide, name, x, y, d, tone = 'accent', bg) {
  const soft = { accent: K.accentSoft, crit: K.critSoft, muted: K.surface2 }[tone];
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg || soft }, line: { color: bg || soft, width: 0.5 } });
  const s = d * 0.56;
  slide.addImage({ path: path.join(BUILD, `icon-${name}-${tone}.png`), x: x + (d - s) / 2, y: y + (d - s) / 2, w: s, h: s, altText: '' });
}

// 语料按紧急等级 P0 → P2 排列（同级保持原顺序）
const LEVEL = { P0: 0, P1: 1, P2: 2 };
const byLevel = (items) => [...items].sort((a, b) => LEVEL[a[1]] - LEVEL[b[1]]);

// 每页引用过的文献，构建结束时写进该页备注
const slideCites = new Map();
let curSlide = null;

function addSlide(layout, title, section) {
  const s = pres.addSlide({ masterName: layout, sectionTitle: section });
  if (title) s.addText(title, { placeholder: 'title' });
  curSlide = s;
  return s;
}

// ───────────────────────── 1 封面 ─────────────────────────
pres.addSection({ title: '封面' });
{
  const s = pres.addSlide({ masterName: 'COVER', sectionTitle: '封面' });
  s.addText(`${meta.eyebrow} · ${meta.date}`, {
    x: 0.9, y: 1.75, w: 8, h: 0.4, fontSize: 14, color: K.darkAccent, bold: true, margin: 0, isTextBox: true,
  });
  s.addText(meta.title, { placeholder: 'title' });
  s.addText(`${meta.stack} · 识别逻辑、确认模式与研发路线`, { placeholder: 'subtitle' });
  // 五期递进：每期新增 4 条需求语句
  const y = 5.55, x0 = 1.5, x1 = 11.8;
  s.addShape(pres.shapes.LINE, { x: x0, y, w: x1 - x0, h: 0, line: { color: '3A4757', width: 1.5 } });
  PHASES.forEach((p, i) => {
    const cx = x0 + ((x1 - x0) * i) / 4;
    const d = 0.2 + i * 0.05;
    s.addShape(pres.shapes.OVAL, {
      x: cx - d / 2, y: y - d / 2, w: d, h: d, fill: { color: K.darkAccent, transparency: 60 - i * 15 }, line: { color: K.darkAccent, width: 1 },
    });
    s.addText([
      { text: p.n, options: { fontSize: 14, bold: true, color: K.white, breakLine: true } },
      { text: `需求语句累计 ${4 * (i + 1)} 条`, options: { fontSize: 11, color: K.darkMuted } },
    ], { x: cx - 1.1, y: y + 0.25, w: 2.2, h: 0.65, align: 'center', valign: 'top', margin: 0, isTextBox: true });
  });
}

// ───────────────────────── 2 系统组成 ─────────────────────────
pres.addSection({ title: '系统与语料' });
{
  const s = addSlide('CONTENT', '系统组成', '系统与语料');
  const midY = 3.6;

  // 使用者 → EEG 采集设备
  const card = (x, w, icon, title, sub) => {
    rect(s, x, 2.35, w, 2.5, { fill: K.surface2, r: 0.12, name: title });
    iconDisc(s, icon, x + (w - 0.85) / 2, 2.6, 0.85);
    text(s, title, x + 0.1, 3.6, w - 0.2, 0.4, { size: 15, bold: true, align: 'center', valign: 'middle' });
    text(s, sub, x + 0.15, 4.05, w - 0.3, 0.6, { size: 11, color: K.muted, align: 'center', lh: 1.2 });
  };
  card(M, 1.9, 'user-round', '使用者', '在心里想象说出语句');
  card(3.1, 1.9, 'brain', 'EEG 采集设备', '头皮 EEG · 实时采集');
  arrow(s, [[M + 1.9, midY], [3.1, midY]]);
  tag(s, '言语想象', 2.75, midY - 0.17);

  // 解码：本地与云端两种部署方案并列（尚未确定）
  const dx = 5.6, dw = 3.75, dy = 1.3, dh = 4.6;
  arrow(s, [[5.0, midY], [dx, midY]]);
  tag(s, 'EEG', 5.3, midY - 0.17);
  rect(s, dx, dy, dw, dh, { fill: K.white, line: K.accent, lw: 1.25, dash: 'dash', r: 0.12, name: '解码' });
  text(s, '解码', dx + 0.2, dy + 0.12, 1.0, 0.38, { size: 15, bold: true, valign: 'middle' });
  chip(s, '部署位置待定', dx + dw - 1.45, dy + 0.18, { colors: [K.warn, K.warnSoft], size: 10.5, w: 1.25, h: 0.28 });
  text(s, '任务态监测 → 分组 → 语句分类 → 确认模式', dx + 0.2, dy + 0.55, dw - 0.4, 0.3, { size: 10, color: K.muted, valign: 'middle' });
  const option = (y, icon, title, where, pro, con) => {
    rect(s, dx + 0.2, y, dw - 0.4, 1.4, { fill: K.accentSoft, r: 0.1, name: title });
    iconDisc(s, icon, dx + 0.35, y + 0.2, 0.62, 'accent', K.white);
    text(s, title, dx + 1.1, y + 0.13, dw - 1.4, 0.34, { size: 13, bold: true, valign: 'middle' });
    s.addText([
      { text: where, options: { fontSize: 10.5, color: K.muted, breakLine: true } },
      { text: '＋ ', options: { fontSize: 10.5, color: K.new, bold: true } },
      { text: pro, options: { fontSize: 10.5, color: K.ink, breakLine: true } },
      { text: '－ ', options: { fontSize: 10.5, color: K.crit, bold: true } },
      { text: con, options: { fontSize: 10.5, color: K.ink } },
    ], { x: dx + 1.1, y: y + 0.5, w: dw - 1.35, h: 0.8, valign: 'top', margin: 0, isTextBox: true, lineSpacingMultiple: 1.15 });
  };
  option(2.4, 'cpu', '方案 A · 本地解码', '床旁主机运行模型', '实时、不依赖网络', '算力有限，模型逐台更新');
  tag(s, '或', dx + dw / 2, 4.0, { size: 11, color: K.accent, bold: true });
  option(4.2, 'cloud', '方案 B · 云端解码', '云端服务器运行模型', '算力充足，模型集中更新', '依赖网络，有传输延迟');

  // 输出：床旁显示屏、声光报警、照护端 App
  const ox = 9.85, ow = SW - M - ox, oh = 1.25;
  const outs = [
    ['monitor', 'accent', '床旁显示屏', ['显示结果、语音播报', '第一、二期也在此操作'], ''],
    ['bell-ring', 'crit', '声光报警', ['P0 语句触发', '通知护士站和家属'], '第三期上线'],
    ['smartphone', 'accent', '照护端 App', ['远程提问、开始作答', '接收结果与报警'], '第三期上线'],
  ];
  const oy = (i) => dy + i * ((dh - oh) / 2);
  arrow(s, [[dx + dw, midY], [9.6, midY]], { head: false });
  arrow(s, [[9.6, oy(0) + oh / 2], [9.6, oy(2) + oh / 2]], { head: false });
  outs.forEach(([icon, tone, title, sub, when], i) => {
    const y = oy(i);
    arrow(s, [[9.6, y + oh / 2], [ox, y + oh / 2]]);
    rect(s, ox, y, ow, oh, { fill: K.surface2, r: 0.1, name: title });
    iconDisc(s, icon, ox + 0.15, y + (oh - 0.62) / 2, 0.62, tone, K.white);
    text(s, title, ox + 0.9, y + 0.12, ow - 1.0, 0.32, { size: 14, bold: true, valign: 'middle' });
    text(s, sub, ox + 0.9, y + 0.46, ow - 1.0, 0.42, { size: 10.5, color: K.muted, lh: 1.1, gap: 0 });
    if (when) chip(s, when, ox + 0.9, y + 0.92, { colors: [K.new, K.newSoft], size: 9.5, w: 0.95, h: 0.24 });
  });

  // 闭环：照护者操作与确认结果回到解码端
  const appX = ox + ow / 2, loopY = 6.4;
  arrow(s, [[appX, oy(2) + oh], [appX, loopY], [dx + dw / 2, loopY], [dx + dw / 2, dy + dh]], { dashed: true });
  tag(s, '照护者操作 · 确认结果回传，用于个人模型持续更新', (appX + dx + dw / 2) / 2, loopY, { size: 10.5, bg: true });
}

// ───────────────────────── 3 五期语料 ─────────────────────────
{
  const s = addSlide('CONTENT', '五期语料', '系统与语料');
  text(s, '每期新增 4 条需求语句，逐期累加；“是 / 否”两条应答语句各期共用。',
    M, 1.1, CW, 0.62, { size: 14, lh: 1.25 });
  const gw = 0.25, cw = (CW - 4 * gw) / 5, top = 1.95, ch = 3.05;
  PHASES.forEach((p, i) => {
    const x = M + i * (cw + gw);
    rect(s, x, top, cw, ch, { fill: K.white, line: K.line, r: 0.1, name: p.n });
    text(s, p.n, x + 0.2, top + 0.18, 1.2, 0.4, { size: 17, bold: true, valign: 'middle' });
    text(s, `累计 ${4 * (i + 1)} 条`, x + cw - 1.2, top + 0.18, 1.0, 0.4, { size: 11, color: K.muted, align: 'right', valign: 'middle' });
    byLevel(p.items).forEach(([t, lv], j) => {
      const ry = top + 0.78 + j * 0.54;
      text(s, t, x + 0.2, ry, cw - 0.85, 0.4, { size: 15, valign: 'middle' });
      chip(s, lv, x + cw - 0.62, ry + 0.07, { w: 0.44 });
    });
  });
  // 共用应答语句
  rect(s, M, 5.2, CW, 0.55, { fill: K.surface2, r: 0.1 });
  s.addText([
    { text: '应答语句（各期共用）', options: { fontSize: 14, bold: true, color: K.ink } },
    { text: '　是　·　否', options: { fontSize: 15, bold: true, color: K.accent } },
    { text: '　　回答照护者提问，也用于确认模式', options: { fontSize: 12, color: K.muted } },
  ], { x: M + 0.2, y: 5.2, w: CW - 0.4, h: 0.55, valign: 'middle', margin: 0, isTextBox: true });
  // 图例
  let lx = M;
  [['P0', '紧急，触发报警'], ['P1', '身体不适，需尽快处理'], ['P2', '日常需求']].forEach(([lv, d]) => {
    const w = chip(s, lv, lx, 6.0, { w: 0.44 });
    text(s, d, lx + w + 0.1, 5.97, 2.4, 0.32, { size: 12, color: K.muted, valign: 'middle' });
    lx += w + 0.1 + textWidth(d, 12) + 0.45;
  });
}

// ───────────────────────── 4–8 五期流程 ─────────────────────────
// 每期同一张流程图：骨架为“任务态 / 空闲态监测 + 环形缓冲 → 触发解码 → 三档阈值”，确认模式接在“无法确定”之后。
// 每期只变语料与新增功能，变化处用绿色标出。
const FEATURES = [
  { from: 2, key: 'calib' }, // 几分钟的快速校准
  { from: 3, key: 'alarm' }, // 声光报警
  { from: 3, key: 'app' }, // 远程控制的照护端 App
];
const has = (n, key) => n >= FEATURES.find((f) => f.key === key).from;

pres.addSection({ title: '五期流程' });
PHASES.forEach((p, idx) => {
  const n = idx + 1;
  const total = 4 * n;
  const s = addSlide('PHASE', '识别与确认流程', '五期流程');
  if (n === 1) s.addNotes('第一期语料选取原则：紧迫性，且语义主观上感觉差别很大。');

  // 期别标签
  s.addText(p.n, {
    shape: pres.shapes.ROUNDED_RECTANGLE, x: M, y: 0.4, w: 1.3, h: 0.52, rectRadius: 0.08,
    fill: { color: K.accent }, line: { color: K.accent, width: 1 }, fontSize: 18, bold: true, color: K.white,
    align: 'center', valign: 'middle', margin: 0,
  });
  // 本期新增
  const adds = [n === 1 ? '需求语句 4 条 + 是 / 否' : `需求语句 +4（累计 ${total} 条）`];
  if (n === 1) adds.push('确认模式');
  if (n === 2) adds.push('几分钟的快速校准');
  if (n === 3) adds.push('照护端 App（远程控制）', '声光报警');
  let cx = SW - M;
  [...adds].reverse().forEach((a) => {
    const w = textWidth(a, 11) + 0.3;
    cx -= w;
    chip(s, a, cx, 0.52, { colors: [K.new, K.newSoft], size: 11, w, h: 0.32 });
    cx -= 0.12;
  });
  tag(s, '本期新增', cx - 0.05, 0.68, { align: 'right', size: 11, color: K.muted });

  // 列与行（英寸）
  const c2 = 3.1, c2w = 2.4, c2c = c2 + c2w / 2; // 4.3
  const c3 = 6.0, c3w = 2.2, c3c = c3 + c3w / 2; // 7.1
  const c4 = 8.7, c4w = 1.55, c4c = c4 + c4w / 2;
  const yU = 1.75, yL = 2.85, yB = 3.95, yO = 5.15;

  // 输入与预处理
  box(s, M, 1.6, 0.65, 1.4, ['EEG', '输入'], { kind: 'term', size: 12 });
  box(s, 1.4, 1.85, 1.3, 0.9, ['预处理', { t: '滤波 · 去伪迹', sub: true }, { t: '信号质量检查', sub: true }]);
  arrow(s, [[M + 0.65, 2.3], [1.4, 2.3]]);
  arrow(s, [[2.7, 2.3], [2.9, 2.3]], { head: false });
  arrow(s, [[2.9, 2.3], [2.9, yU], [c2, yU]]);
  arrow(s, [[2.9, 2.3], [2.9, yL], [c2, yL]]);

  // 第一级：任务态 / 空闲态监测（持续运行）
  box(s, c2, yU - 0.375, c2w, 0.75, ['任务态 / 空闲态监测', { t: '0.5–1 秒短窗滑动', sub: true }, { t: '持续输出言语想象证据值', sub: true }]);
  arrow(s, [[c2 + c2w, yU], [c3, yU]]);
  dia(s, c3c, yU, c3w, 0.86, ['达到触发阈值？', { t: '状态机累积证据', sub: true }], { size: 11.5 });
  arrow(s, [[c3 + c3w, yU], [c4, yU]]);
  tag(s, '否', (c3 + c3w + c4) / 2, yU - 0.14);
  box(s, c4, yU - 0.35, c4w, 0.7, ['空闲态：不输出', { t: '继续监测下一窗口', sub: true }], { size: 11.5 });
  arrow(s, [[c4c, yU - 0.35], [c4c, 1.17], [c2c, 1.17], [c2c, yU - 0.375]]);

  // 环形缓冲与解码窗
  box(s, c2, yL - 0.35, c2w, 0.7, ['环形缓冲区', { t: '保留最近几秒 EEG 与特征', sub: true }]);
  box(s, c3, yL - 0.35, c3w, 0.7, ['回溯截取解码窗', { t: '2–3 秒 EEG', sub: true }]);
  arrow(s, [[c2 + c2w, yL], [c3, yL]]);
  arrow(s, [[c3c, yU + 0.43], [c3c, yL - 0.35]]);
  tag(s, '是：触发解码', c3c + 0.1, (yU + 0.43 + yL - 0.35) / 2, { align: 'left' });

  // 第二级：需求类 / 应答类
  arrow(s, [[c3c, yL + 0.35], [c3c, yB - 0.45]]);
  dia(s, c3c, yB, c3w, 0.9, ['需求类 / 应答类？'], { size: 11.5 });
  arrow(s, [[c3 + c3w, yB], [c4, yB]]);
  tag(s, '应答类', (c3 + c3w + c4) / 2, yB - 0.15);
  box(s, c4, yB - 0.375, c4w, 0.75, ['是 / 否二分类', { t: '直接输出 是 / 否', sub: true }], { size: 11.5 });
  arrow(s, [[c3, yB], [c2 + c2w, yB]]);
  tag(s, '需求类', (c3 + c2 + c2w) / 2, yB - 0.15);

  // 第三级：需求语句 N+1 分类
  box(s, c2, yB - 0.425, c2w, 0.85, [
    { t: `需求语句 ${total}+1 分类`, color: n > 1 ? K.new : undefined },
    { t: `累计 ${total} 条 + 无法确定`, sub: true },
    { t: '输出各类概率', sub: true },
  ], { kind: 'accent' });

  // 快速校准（第二期起）
  const calib = has(n, 'calib');
  box(s, M, yB - 0.375, 2.2, 0.75, calib
    ? ['几分钟的快速校准', { t: '每次使用前 · 微调个人模型', sub: true }]
    : ['快速校准', { t: '第二期上线', sub: true }],
  { kind: calib ? (n === 2 ? 'new' : 'plain') : 'ghost', size: 11.5 });
  arrow(s, [[M + 2.2, yB], [c2, yB]], { dashed: true, color: calib ? (n === 2 ? K.new : K.edge) : K.strong });

  // 三档阈值
  const yTop = yO - 0.375, yBus = 4.58;
  arrow(s, [[3.5, yB + 0.425], [3.5, yBus], [1.6, yBus], [1.6, yTop]]);
  arrow(s, [[c2c, yB + 0.425], [c2c, yTop]]);
  arrow(s, [[5.1, yB + 0.425], [5.1, yBus], [6.6, yBus], [6.6, yTop]]);
  box(s, M, yTop, 2.2, 0.75, [{ t: '最大概率 < 低阈值', sub: true }, '无效解码', { t: '不输出 · 轻音提示', sub: true }]);
  const app = has(n, 'app');
  box(s, c2, yTop, c2w, 0.75, [{ t: '介于两阈值之间 · 或语料外', sub: true }, '重新解码一次', { t: '截取新的解码窗再分类', sub: true }]);
  box(s, c3, yTop, c3w, 0.75, [
    { t: '最大概率 ≥ 高阈值', sub: true }, '输出需求语句',
    { t: app ? '语音 · 床旁屏 · 照护端 App' : '语音 · 床旁屏', sub: true, color: n === 3 ? K.new : undefined },
  ], { kind: 'accent' });

  // 声光报警（第三期起）
  const alarm = has(n, 'alarm');
  arrow(s, [[c3 + c3w, yO], [c4, yO]], { color: alarm ? K.crit : K.strong, dashed: !alarm });
  tag(s, 'P0', (c3 + c3w + c4) / 2, yO - 0.15, { color: alarm ? K.crit : K.strong, bold: true });
  box(s, c4, yTop, c4w, 0.75, alarm
    ? [{ t: '声光报警 + 推送', color: K.crit }, { t: '护士站 / 家属手机', sub: true }]
    : ['声光报警', { t: '第三期上线', sub: true }],
  { kind: alarm ? (n === 3 ? 'new' : 'crit') : 'ghost', size: 11.5 });

  // 无法确定 → 确认模式
  const cy0 = 5.8;
  arrow(s, [[c2c, yO + 0.375], [c2c, cy0]], { color: K.accent });
  tag(s, '仍不确定：判为“无法确定”', c2c + 0.1, (yO + 0.375 + cy0) / 2, { align: 'left', color: K.accent, bold: true });

  // 右栏与三档结果行底端对齐：语料在上，应答语句和返回说明固定在底部
  const px = 10.5, pw = SW - M - px, py = yU - 0.375, pb = yO + 0.375;
  rect(s, px, py, pw, pb - py, { fill: K.surface2, r: 0.1, name: '本期语料' });
  text(s, [[`需求语句 · 累计 ${total} 条`, { bold: true, size: 12 }]], px + 0.15, py + 0.12, pw - 0.3, 0.3, { size: 12 });
  // 每期一组：编号单独一列，语句两行、每行两句；本期新增的一组用绿色
  PHASES.slice(0, n).forEach((q, i) => {
    const t = byLevel(q.items).map(([x]) => x);
    const o = { size: 10.5, color: i === n - 1 ? K.new : K.ink, bold: i === n - 1 };
    const gy = py + 0.5 + i * 0.47;
    text(s, '①②③④⑤'[i], px + 0.15, gy, 0.25, 0.2, o);
    const join = (a, b) => (/[！？]$/.test(a) ? a + b : `${a}、${b}`); // 句末已有标点时不再加顿号
    text(s, [join(t[0], t[1]), join(t[2], t[3])], px + 0.42, gy, pw - 0.5, 0.42, { ...o, gap: 0, lh: 1.05 });
  });
  text(s, [['应答语句：是 / 否', { size: 11, bold: true, color: K.accent }]], px + 0.15, pb - 1.12, pw - 0.3, 0.3, { size: 11 });
  s.addShape(pres.shapes.LINE, { x: px + 0.15, y: pb - 0.76, w: pw - 0.3, h: 0, line: { color: K.line, width: 0.75 } });
  text(s, '输出或丢弃后都返回监测；每次输出后设不应期，防止同一意图被重复输出。', px + 0.15, pb - 0.68, pw - 0.3, 0.6, { size: 10, color: K.muted, lh: 1.15 });

  // 确认模式
  const cx0 = M, cw0 = CW, ch0 = 1.25;
  rect(s, cx0, cy0, cw0, ch0, { fill: K.accentSoft, line: K.accent, lw: 1.25, r: 0.1, name: '确认模式' });
  s.addText([
    { text: '确认模式', options: { fontSize: 12.5, bold: true, color: K.accent } },
    { text: '　把多分类换成由照护者提问、使用者只答是 / 否的二分类', options: { fontSize: 10.5, color: K.muted } },
  ], { x: cx0 + 0.15, y: cy0 + 0.06, w: 8, h: 0.3, valign: 'middle', margin: 0, isTextBox: true });
  const steps = [
    ['① 切换是 / 否模型', '自动触发'],
    ['② 显示 Top-2 候选', app ? '照护端 · 先问最可能的' : '床旁屏 · 先问最可能的'],
    ['③ 照护者提问', '“你是不是想……？”'],
    ['④ 点击“开始作答”', '锁定作答时间窗'],
    ['⑤ 使用者作答', '想象是 / 否 · 新数据'],
  ];
  const sx0 = cx0 + 0.15, sw = 1.75, sg = 0.25, sy = cy0 + 0.4, sh = 0.72;
  steps.forEach(([a, b], i) => {
    const x = sx0 + i * (sw + sg);
    box(s, x, sy, sw, sh, [a, { t: b, sub: true, color: i === 1 && n === 3 ? K.new : undefined }], { size: 11, kind: 'plain' });
    arrow(s, [[x + sw, sy + sh / 2], [x + sw + sg, sy + sh / 2]]);
  });
  const ox = sx0 + 5 * sw + 5 * sg;
  s.addText([
    { text: '是', options: { fontSize: 11, bold: true, color: K.accent } },
    { text: ' → 确认输出 · 记录标签', options: { fontSize: 11, color: K.ink, breakLine: true } },
    { text: '否', options: { fontSize: 11, bold: true, color: K.accent } },
    { text: ' → 回到 ③ 问下一个候选', options: { fontSize: 11, color: K.ink, breakLine: true } },
    { text: '未作答', options: { fontSize: 11, bold: true, color: K.accent } },
    { text: ' → 再问，不算“否”', options: { fontSize: 11, color: K.ink } },
  ], { x: ox + 0.05, y: sy - 0.02, w: cx0 + cw0 - ox - 0.1, h: sh + 0.04, valign: 'middle', margin: 0, isTextBox: true, lineSpacingMultiple: 1.2 });
});

// ───────────────────────── 9 “无法确定”如何判定 ─────────────────────────
// 两种“无法确定”分两步判：先查是否语料外（开集识别 / “其他”类），再看置信度（三档阈值）
pres.addSection({ title: '关键设计' });
{
  const s = addSlide('CONTENT', '“无法确定”如何判定', '关键设计');
  text(s, '“无法确定”有两种情况：想的根本不在语料里，或者想的是语料之一但信号不清。前一种分类器仍可能给出很高的概率，必须先单独检测；后一种看概率就能发现。所以分两步判定，任一步判为“无法确定”都进入确认模式。',
    M, 1.05, CW, 0.7, { size: 14, lh: 1.25 });

  const top = 2.0, ch = 3.65, midY = top + ch / 2;
  box(s, M, midY - 0.5, 1.5, 1.0, ['需求语句分类', { t: '输出各类概率', sub: true }], { kind: 'accent', size: 12 });

  // 第一步：是否语料外
  const ax = 2.4, aw = 4.05;
  arrow(s, [[M + 1.5, midY], [ax, midY]]);
  rect(s, ax, top, aw, ch, { fill: K.surface2, r: 0.12, name: '第一步' });
  text(s, [['第一步 · 是否语料外', { bold: true, size: 15 }], ['针对：想的根本不在语料里', { bold: true, size: 11, color: K.accent }]],
    ax + 0.25, top + 0.15, aw - 0.5, 0.65, { gap: 2 });
  text(s, '分类器只会在已知语句里挑，遇到语料外的想法也可能给出很高的概率，所以先单独把关。',
    ax + 0.25, top + 0.85, aw - 0.5, 0.5, { size: 11.5, color: K.muted, lh: 1.2 });
  [
    ['开集识别', '当前 EEG 与语料中任何语句都不像[@scheirer2013]'],
    ['“其他”类', '用语料外数据训练的“其他”类得分最高[@hendrycks2019]'],
  ].forEach(([t, d], i) => {
    const y = top + 1.45 + i * 0.86;
    rect(s, ax + 0.25, y, aw - 0.5, 0.76, { fill: K.white, r: 0.08 });
    circle(s, ax + 0.38, y + 0.2, 0.34, String(i + 1), { size: 11 });
    text(s, [[t, { bold: true, size: 12.5 }], [d, { size: 10.5, color: K.muted }]], ax + 0.85, y + 0.07, aw - 1.2, 0.66, { gap: 0, lh: 1.1 });
  });
  text(s, [['任一成立 → 判为“无法确定”', { bold: true, size: 12.5, color: K.accent }]], ax + 0.25, top + ch - 0.45, aw - 0.5, 0.32, { valign: 'middle' });

  // 第二步：置信度拒识（三档阈值）
  const bx = ax + aw + 0.5, bw = SW - M - bx;
  arrow(s, [[ax + aw, midY], [bx, midY]]);
  tag(s, '否', ax + aw + 0.25, midY - 0.16);
  rect(s, bx, top, bw, ch, { fill: K.surface2, r: 0.12, name: '第二步' });
  text(s, [['第二步 · 置信度拒识', { bold: true, size: 15 }], ['针对：想的是语料之一，但信号不清', { bold: true, size: 11, color: K.accent }]],
    bx + 0.25, top + 0.15, bw - 0.5, 0.65, { gap: 2 });
  text(s, '看标定后的最大类别概率落在哪一档[@geifman2017]：', bx + 0.25, top + 0.85, bw - 0.5, 0.3, { size: 11.5, color: K.muted });
  const barX = bx + 0.3, barW = bw - 0.6, barY = top + 1.75, barH = 0.45;
  const lo = barX + barW * 0.3, hi = barX + barW * 0.7, p0 = barX + barW * 0.58;
  rect(s, barX, barY, lo - barX, barH, { fill: K.white, line: K.strong, lw: 0.75 });
  rect(s, lo, barY, hi - lo, barH, { fill: K.accentSoft, line: K.accent, lw: 0.75 });
  rect(s, hi, barY, barX + barW - hi, barH, { fill: K.accent, line: K.accent, lw: 0.75 });
  tag(s, '低阈值', lo, barY - 0.15, { size: 10.5, color: K.ink, bold: true });
  tag(s, '高阈值', hi, barY - 0.15, { size: 10.5, color: K.ink, bold: true });
  tag(s, '0', barX, barY + barH + 0.14, { size: 10 });
  tag(s, '1', barX + barW, barY + barH + 0.14, { size: 10 });
  s.addShape(pres.shapes.LINE, { x: p0, y: barY - 0.06, w: 0, h: barH + 0.12, line: { color: K.crit, width: 2, dashType: 'dash' } });
  tag(s, 'P0 语句的高阈值单独放低', p0, barY + barH + 0.16, { size: 10, color: K.crit, bold: true });
  const zone = (x, w, t, d, color) => text(s, [[t, { bold: true, size: 12.5, color }], [d, { size: 11, color: K.muted }]], x, barY + barH + 0.42, w, 0.65, { gap: 1 });
  zone(barX, lo - barX - 0.1, '无效解码', '不输出，轻音提示', K.ink);
  zone(lo + 0.08, hi - lo - 0.16, '无法确定', '前两名差距太小也算', K.accent);
  zone(hi + 0.08, barX + barW - hi - 0.08, '确定 → 输出', 'P0 同时报警', K.accent);

  text(s, [
    '判为“无法确定”后先重新解码一次，仍不确定再进入确认模式。',
    '阈值在“输出准确率”和“无法确定比例”之间权衡[@geifman2017]，原则是宁可多问一句，也不输出错的。',
  ], M, 5.95, CW, 0.75, { size: 13, gap: 3 });
}

// ───────────────────────── 10 确认模式 ─────────────────────────
{
  const s = addSlide('CONTENT', '确认模式', '关键设计');
  text(s, '确认模式把困难的多分类问题，换成由照护者提问、使用者只答是 / 否的二分类问题。',
    M, 1.05, CW, 0.4, { size: 14 });
  // 交互时序（原文档图 3）
  const U = 1.35, S = 4.15, Cg = 6.95, top = 1.65, bottom = 6.62;
  [[U, '使用者'], [S, '系统'], [Cg, '照护者']].forEach(([x, nme]) => {
    s.addShape(pres.shapes.LINE, { x, y: top + 0.4, w: 0, h: bottom - top - 0.4, line: { color: K.strong, width: 1, dashType: 'sysDash' } });
    box(s, x - 0.65, top, 1.3, 0.4, [nme], { kind: nme === '系统' ? 'accent' : 'plain', size: 12 });
  });
  const msg = (from, to, y, label, o = {}) => {
    arrow(s, [[from, y], [to, y]], o);
    tag(s, label, (from + to) / 2, y - 0.14, { size: 10.5, color: o.lc || K.ink, bg: true });
  };
  msg(U, S, 2.4, '① 想象需求语句（信号不清 / 语料外）');
  box(s, S - 1.45, 2.66, 2.9, 0.34, ['② 判为“无法确定”，切换为是 / 否模型'], { kind: 'note', size: 10.5, bold: false });
  msg(S, Cg, 3.38, '③ 提示提问，显示 Top-2 候选');
  tag(s, '如“我饿了？”', (S + Cg) / 2, 3.53, { size: 10, bg: true });
  msg(Cg, U, 3.95, '④ “你是不是想……？”');
  msg(Cg, S, 4.42, '⑤ 点击“开始作答”，锁定作答时间窗');
  msg(U, S, 4.89, '⑥ 想象“是”或“否”（新数据）');
  msg(S, Cg, 5.36, '⑦ 播报结果：是 / 否');
  // 分支框
  const fx = 0.55, fw = 7.2, fy = 5.58, fh = 1.12;
  rect(s, fx, fy, fw, fh, { line: K.strong, lw: 1 });
  s.addText('分支', { x: fx, y: fy, w: 0.55, h: 0.24, fontSize: 9.5, color: K.muted, fill: { color: K.surface2 }, line: { color: K.strong, width: 1 }, align: 'center', valign: 'middle', margin: 0 });
  const rows = [fy + 0.42, fy + 0.68, fy + 0.94];
  tag(s, '[答“否”]', fx + 0.08, rows[0], { size: 10, align: 'left' });
  arrow(s, [[Cg, rows[0]], [U, rows[0]]], { dashed: true });
  tag(s, '照护者继续问下一个候选（回到 ④）', (S + Cg) / 2, rows[0], { size: 10, bg: true });
  tag(s, '[未作答]', fx + 0.08, rows[1], { size: 10, align: 'left' });
  tag(s, '提示再问一次，不当作“否”', S, rows[1], { size: 10.5, color: K.ink, bg: true });
  tag(s, '[答“是”]', fx + 0.08, rows[2], { size: 10, align: 'left' });
  box(s, S - 1.6, rows[2] - 0.13, 3.2, 0.26, ['需求确认 · 记录标签 · 退出确认模式'], { kind: 'note', size: 10.5, bold: false });
  tag(s, '无人操作超时：自动退出确认模式，回到自由识别', (fx + fx + fw) / 2, 6.88, { size: 10 });

  // 右栏：四条关键设计
  const P = [
    ['先问最可能的', '系统把可能性最高的 2 个候选推给照护者，避免盲猜；都不是时再从大类问到具体。'],
    ['问完再锁定作答时间窗', '照护者问完点击“开始作答”，系统只在随后几秒内识别。知道任务何时开始的同步识别，比随时自主发起的异步识别容易得多[@townsend2004]。'],
    ['“否”必须主动作答', '时间窗内没有检测到作答时提示再问一次，不当作“否”。'],
    ['确认结果转化为标注数据', '答“是”的那段 EEG 带上了可信标签，可用于个人模型的持续更新；EEG 跨天不稳定，使用中的自适应更新能明显提升性能[@shenoy2006]。'],
  ];
  const rx = 8.25, rw = SW - M - rx;
  let ry = 1.65;
  const hs = [1.05, 1.32, 0.82, 1.32];
  P.forEach(([t, d], i) => {
    rect(s, rx, ry, rw, hs[i], { fill: K.surface2, r: 0.08 });
    text(s, [[t, { bold: true, size: 14 }], [d, { size: 12, color: K.muted }]], rx + 0.18, ry + 0.1, rw - 0.36, hs[i] - 0.15, { gap: 3, lh: 1.2 });
    ry += hs[i] + 0.12;
  });
}

// ───────────────────────── 11 床旁显示屏 ─────────────────────────
{
  const s = addSlide('CONTENT', '床旁显示屏', '关键设计');
  text(s, [
    '床旁显示屏随识别状态切换，面向使用者，也让床旁的人看清结果。',
    '提问、开始作答、解除报警等操作由照护者完成：第一、二期在床旁操作，第三期起可用照护端 App 远程操作。使用者不需要任何动作。',
  ], M, 1.15, 3.55, 3.2, { size: 14, lh: 1.3, gap: 10 });
  const items = [
    ['bedIdle', '待机', '提示可以说的需求语句'],
    ['bedOutput', '识别结果', '大字显示并语音播报'],
    ['bedConfirm', '确认模式', '显示问题，倒计时作答'],
    ['bedAlarm', '紧急报警', '第三期起；全屏红色，到场确认后解除'],
  ];
  const gx = 4.35, gy = 1.1, gw = 0.3, gh = 0.22;
  const iw = (SW - M - gx - gw) / 2;
  const { w: pw, h: ph } = pngSize(path.join(BUILD, 'scr-bedIdle-clean.png'));
  const ih = (iw * ph) / pw;
  items.forEach(([id, t, d], i) => {
    const x = gx + (i % 2) * (iw + gw);
    const y = gy + Math.floor(i / 2) * (ih + 0.42 + gh);
    s.addImage({ path: path.join(BUILD, `scr-${id}-clean.png`), x, y, w: iw, h: ih, altText: `床旁显示屏：${t}。${d}。` });
    s.addText([
      { text: t, options: { fontSize: 12, bold: true, color: K.ink } },
      { text: `　${d}`, options: { fontSize: 11, color: K.muted } },
    ], { x, y: y + ih + 0.04, w: iw, h: 0.32, margin: 0, valign: 'middle', isTextBox: true });
  });
}

// ───────────────────────── 写出并写入主题 ─────────────────────────
// pptxgenjs 只写主题的西文字体和 Office 默认配色：这里补上方案配色，并把中文（ea / Hans）字体设为微软雅黑
async function finish() {
  // 引用过文献的页，在备注里列出完整条目
  for (const [slide, keys] of slideCites) {
    const lines = [...keys].sort((a, b) => citeNum[a] - citeNum[b])
      .map((k) => `[${citeNum[k]}] ${REFS[k].text}${REFS[k].doi ? ` DOI: ${REFS[k].doi}.` : ''}`);
    slide.addNotes(`参考文献\n${lines.join('\n')}`);
  }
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
  console.log(`已生成 ${path.relative(process.cwd(), OUT)}（${pres.slides.length} 页，文献 ${citeCount} 条）`);
}

finish().catch((e) => {
  console.error(e);
  process.exit(1);
});

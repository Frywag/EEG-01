'use strict';
// 生成汇报用 PPT：以五期流程图为骨架，并入确认模式。
// 流程图、示意图全部用原生形状绘制，可在 PowerPoint 中直接修改；床旁显示屏用 render-figures.js 渲染的界面图。
// 依赖：先运行 render-figures.js（生成 build/scr-*.png）。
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
// 按幻灯片中首次出现的顺序编号；构建结束时检查未定义和未引用的条目
const citeNum = {};
let citeCount = 0;
function cite(keys) {
  const nums = keys.map((k) => {
    if (!REFS[k]) throw new Error(`未定义的文献：${k}`);
    if (!citeNum[k]) citeNum[k] = ++citeCount;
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

function addSlide(layout, title, section) {
  const s = pres.addSlide({ masterName: layout, sectionTitle: section });
  if (title) s.addText(title, { placeholder: 'title' });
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

// ───────────────────────── 2 设计思路 ─────────────────────────
pres.addSection({ title: '设计思路与语料' });
{
  const s = addSlide('CONTENT', '设计思路', '设计思路与语料');
  text(s, '需求是明确的：机械通气患者普遍存在沟通困难，现有辅助沟通工具在 ICU 中却使用不多[@tenhoorn2016]；ALS 潜在使用者对脑机接口有明确需求，同时对准确率和误触发提出了具体要求[@huggins2011]。难点在技术上：EEG 信噪比低，实时可用的言语想象脑机接口仍处于早期阶段[@panachakel2021,lopez2022]。因此方案不追求“想什么都能识别”，而是围绕四条原则设计：',
    M, 1.1, CW, 1.0, { size: 15, lh: 1.25 });
  const P = [
    ['少而准', '每期只新增 4 条需求语句。类别越多，言语想象的识别准确率越低[@lee2020]。'],
    ['识别不了也能沟通', '设“无法确定”出口，转入只问是 / 否的确认模式，由照护者提问兜底。'],
    ['宁可不说，不能说错', '使用者没有进行言语想象时系统保持安静；把握不足时宁可转入确认，也不输出错误语句。'],
    ['紧急不漏', '“快来人！”“我呼吸困难”“我要吸痰”单独分级，识别后立即报警。'],
  ];
  const gw = 0.3, cw = (CW - 3 * gw) / 4, cy = 2.35, ch = 2.85;
  P.forEach(([t, d], i) => {
    const x = M + i * (cw + gw);
    rect(s, x, cy, cw, ch, { fill: K.surface2, r: 0.1, name: `原则${i + 1}` });
    circle(s, x + 0.25, cy + 0.28, 0.46, String(i + 1));
    text(s, t, x + 0.25, cy + 0.92, cw - 0.5, 0.42, { size: 17, bold: true });
    text(s, d, x + 0.25, cy + 1.42, cw - 0.5, ch - 1.55, { size: 14, color: K.muted, lh: 1.25 });
  });
  // 系统组成
  const sy = 5.55, bh = 0.78;
  text(s, '系统组成', M, sy, 1.3, bh, { size: 15, bold: true, valign: 'middle' });
  const parts = [
    [1.9, 2.5, ['EEG 采集设备', { t: '头皮 EEG 实时采集', sub: true }]],
    [5.0, 3.3, ['床旁主机', { t: '本地实时识别，不依赖网络', sub: true }]],
    [8.9, 1.8, ['床旁显示屏', { t: '面向使用者', sub: true }]],
    [10.95, 1.88, ['照护端 App', { t: '提问 · 作答 · 报警', sub: true }]],
  ];
  parts.forEach(([x, w, l], i) => box(s, x, sy, w, bh, l, { kind: i === 1 ? 'accent' : 'plain', size: 13, subSize: 11 }));
  arrow(s, [[4.4, sy + bh / 2], [5.0, sy + bh / 2]]);
  arrow(s, [[8.3, sy + bh / 2], [8.9, sy + bh / 2]]);
  tag(s, '+', 10.825, sy + bh / 2, { size: 14, bold: true });
}

// ───────────────────────── 3 五期语料 ─────────────────────────
{
  const s = addSlide('CONTENT', '五期语料', '设计思路与语料');
  text(s, '每期新增 4 条需求语句，逐期累加；“是 / 否”两条应答语句各期共用。同类研究也以患者沟通短语作为言语想象语料，如 help me、pain、toilet、yes 等[@lee2020,jeong2022]。',
    M, 1.1, CW, 0.62, { size: 14, lh: 1.25 });
  const gw = 0.25, cw = (CW - 4 * gw) / 5, top = 1.95, ch = 3.05;
  PHASES.forEach((p, i) => {
    const x = M + i * (cw + gw);
    rect(s, x, top, cw, ch, { fill: K.white, line: K.line, r: 0.1, name: p.n });
    text(s, p.n, x + 0.2, top + 0.18, 1.2, 0.4, { size: 17, bold: true, valign: 'middle' });
    text(s, `累计 ${4 * (i + 1)} 条`, x + cw - 1.2, top + 0.18, 1.0, 0.4, { size: 11, color: K.muted, align: 'right', valign: 'middle' });
    p.items.forEach(([t, lv], j) => {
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
  // 建议
  text(s, [
    '**建议：**“我呼吸困难”“我要吸痰”属于 P0，却分别在第二、三期上线；若首个落地场景是 ICU 或呼吸科，建议提前到第一期。P0 语句第一期就有，声光报警也建议随第一期上线（原计划第三期）。',
  ], M, 6.42, CW, 0.62, { size: 12, color: K.muted, boldColor: K.ink, lh: 1.2 });
}

// ───────────────────────── 4–8 五期流程 ─────────────────────────
// 每期同一张流程图：骨架为“任务态 / 空闲态监测 + 环形缓冲 → 触发解码 → 三档阈值”，确认模式接在“无法确定”之后。
// 每期只变语料与新增功能，变化处用绿色标出。
const FEATURES = [
  { from: 2, key: 'calib' }, // 几分钟的快速校准
  { from: 3, key: 'alarm' }, // 声光报警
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
  if (n === 3) adds.push('声光报警');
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
  box(s, c2, yTop, c2w, 0.75, [{ t: '介于高低阈值之间', sub: true }, '重新解码一次', { t: '截取新的解码窗再分类', sub: true }]);
  box(s, c3, yTop, c3w, 0.75, [{ t: '最大概率 ≥ 高阈值', sub: true }, '输出需求语句', { t: '语音 · 屏幕 · 照护端', sub: true }], { kind: 'accent' });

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
    const t = q.items.map(([x]) => x);
    const o = { size: 10.5, color: i === n - 1 ? K.new : K.ink, bold: i === n - 1 };
    const gy = py + 0.5 + i * 0.47;
    text(s, '①②③④⑤'[i], px + 0.15, gy, 0.25, 0.2, o);
    text(s, [`${t[0]}、${t[1]}`, `${t[2]}、${t[3]}`], px + 0.42, gy, pw - 0.5, 0.42, { ...o, gap: 0, lh: 1.05 });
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
    ['② 显示 Top-2 候选', '照护端 · 先问最可能的'],
    ['③ 照护者提问', '“你是不是想……？”'],
    ['④ 点击“开始作答”', '锁定作答时间窗'],
    ['⑤ 使用者作答', '想象是 / 否 · 新数据'],
  ];
  const sx0 = cx0 + 0.15, sw = 1.75, sg = 0.25, sy = cy0 + 0.4, sh = 0.72;
  steps.forEach(([a, b], i) => {
    const x = sx0 + i * (sw + sg);
    box(s, x, sy, sw, sh, [a, { t: b, sub: true }], { size: 11, kind: 'plain' });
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
pres.addSection({ title: '关键设计' });
{
  const s = addSlide('CONTENT', '“无法确定”如何判定', '关键设计');
  text(s, '“无法确定”包含两种情况：想的是语料之一但信号不清，或者想的根本不在语料里。两种情况都采不到“标准”样本，所以不单独训练这一类。',
    M, 1.1, CW, 0.62, { size: 14, lh: 1.25 });
  // 三档阈值示意
  const bx = 1.0, bw = 11.35, by = 2.45, bh = 0.5;
  const lo = bx + bw * 0.3, hi = bx + bw * 0.7, p0hi = bx + bw * 0.58;
  text(s, '最大类别概率（标定后）', bx, 1.9, 4, 0.3, { size: 11, color: K.muted });
  rect(s, bx, by, lo - bx, bh, { fill: K.surface2, line: K.strong, lw: 0.75 });
  rect(s, lo, by, hi - lo, bh, { fill: K.accentSoft, line: K.accent, lw: 0.75 });
  rect(s, hi, by, bx + bw - hi, bh, { fill: K.accent, line: K.accent, lw: 0.75 });
  tag(s, '0', bx, by + bh + 0.18, { size: 10 });
  tag(s, '1', bx + bw, by + bh + 0.18, { size: 10 });
  tag(s, '低阈值', lo, by - 0.16, { size: 11, color: K.ink, bold: true });
  tag(s, '高阈值', hi, by - 0.16, { size: 11, color: K.ink, bold: true });
  s.addShape(pres.shapes.LINE, { x: p0hi, y: by - 0.06, w: 0, h: bh + 0.12, line: { color: K.crit, width: 2, dashType: 'dash' } });
  tag(s, 'P0 语句的高阈值单独放低，宁可误报', p0hi, by + bh + 0.2, { size: 10, color: K.crit, bold: true });
  const zone = (x, w, t, d, color) => text(s, [[t, { bold: true, size: 13, color }], [d, { size: 12, color: K.muted }]], x, by + bh + 0.45, w, 0.75, { gap: 2 });
  zone(bx, lo - bx - 0.2, '无效解码', '不输出，轻音提示，使用者可再想一次', K.ink);
  zone(lo + 0.1, hi - lo - 0.2, '无法确定 → 确认模式', '先重新解码一次，仍落在这一档才进入确认模式', K.accent);
  zone(hi + 0.1, bx + bw - hi - 0.1, '确定 → 输出', '输出需求语句；P0 同时报警', K.accent);

  // 判定条件
  text(s, [['满足任一条件即判为“无法确定”', { bold: true, size: 15 }]], M, 4.45, CW, 0.35, {});
  const C = [
    ['置信度拒识', '最高类别概率不够高，或前两名差距太小[@geifman2017]。'],
    ['开集识别', '当前 EEG 与语料中任何语句都不像[@scheirer2013]。'],
    ['“其他”类', '用语料外言语想象数据专门训练的“其他”类得分最高[@hendrycks2019]。'],
  ];
  const gw = 0.3, cw = (CW - 2 * gw) / 3;
  C.forEach(([t, d], i) => {
    const x = M + i * (cw + gw);
    rect(s, x, 4.9, cw, 1.3, { fill: K.surface2, r: 0.1 });
    circle(s, x + 0.2, 5.05, 0.36, String(i + 1), { size: 12 });
    text(s, t, x + 0.7, 5.03, cw - 0.9, 0.4, { size: 15, bold: true, valign: 'middle' });
    text(s, d, x + 0.2, 5.5, cw - 0.4, 0.65, { size: 12.5, color: K.muted, lh: 1.2 });
  });
  text(s, '阈值在“输出准确率”和“无法确定比例”之间权衡[@geifman2017]，原则是宁可多问一句，也不输出错的。',
    M, 6.45, CW, 0.4, { size: 13, color: K.ink });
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
    ['“否”必须主动作答', '时间窗内没有检测到作答时提示再问一次，不当作“否”，否则空闲状态会被误判为否定。'],
    ['确认结果就是标注数据', '答“是”的那段 EEG 带上了可信标签，可用于个人模型的持续更新；EEG 跨天不稳定，使用中的自适应更新能明显提升性能[@shenoy2006]。'],
  ];
  const rx = 8.25, rw = SW - M - rx;
  let ry = 1.65;
  const hs = [1.05, 1.32, 1.05, 1.32];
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
    '提问、开始作答、解除报警等操作都由照护者在照护端 App 上完成，使用者不需要任何动作。',
    ['示例为第一期界面。', { size: 12, color: K.muted }],
  ], M, 1.15, 3.55, 3.2, { size: 14, lh: 1.3, gap: 10 });
  const items = [
    ['bedIdle', '待机', '提示可以说的需求语句'],
    ['bedOutput', '识别结果', '大字显示并语音播报'],
    ['bedConfirm', '确认模式', '显示问题，倒计时作答'],
    ['bedAlarm', '紧急报警', '全屏红色，照护者到场确认后解除'],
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

// ───────────────────────── 12 研发路线 ─────────────────────────
pres.addSection({ title: '研发与评估' });
{
  const s = addSlide('CONTENT', '研发路线', '研发与评估');
  const P = [
    ['平台先行，语料叠加', '第一期建成采集、实时识别、显示屏、照护端和是 / 否确认模块；之后每期主要新增 4 条语句的模型。'],
    ['先同步，后异步', '每期先用“提示后作答”的同步范式验证识别能力，再接入任务态 / 空闲态监测，开放随时自主表达[@mason2000,townsend2004]。'],
    ['先健康被试，后目标使用者', '用健康被试打磨范式和算法，但第一期就纳入目标使用者，以他们的实际效果为准[@kubler2014]。'],
  ];
  const gw = 0.3, cw = (CW - 2 * gw) / 3;
  P.forEach(([t, d], i) => {
    const x = M + i * (cw + gw);
    rect(s, x, 1.1, cw, 1.55, { fill: K.surface2, r: 0.1 });
    text(s, [[t, { bold: true, size: 15 }], [d, { size: 12, color: K.muted }]], x + 0.2, 1.2, cw - 0.4, 1.4, { gap: 4, lh: 1.2 });
  });

  // 五期路线图（原文档图 8，平台里程碑并入骨架中的新增功能）
  const x0 = 2.3, x1 = 12.6, units = 12.5;
  const X = (u) => x0 + ((x1 - x0) * u) / units;
  const segNames = ['定义', '数据', '模型', '验证'];
  const segColors = ['D3DFEF', 'A2BBDD', '6A93C9', '2862AD'];
  const rows = [
    { start: 0, segs: [0.75, 1.5, 1.5, 1.25] },
    { start: 3.75, segs: [0.5, 0.75, 0.75, 0.75] },
    { start: 5.75, segs: [0.5, 0.75, 0.75, 0.75] },
    { start: 7.75, segs: [0.5, 0.75, 0.75, 0.75] },
    { start: 9.75, segs: [0.5, 0.75, 0.75, 0.75] },
  ];
  const short = [
    '手脚麻 · 饿了 · 头痛 · 快来人', '坐起来 · 休息 · 呼吸困难 · 冷', '吸痰 · 痒 · 洗澡 · 太吵',
    '按摩 · 刺眼 · 大便 · 关门', '探望致谢 · 电视 · 肚子疼 · 透气',
  ];
  const milestones = [
    [3.75, '平台 MVP · 是 / 否 · 确认模式'],
    [5.75, '快速校准'],
    [7.75, '声光报警 · 数据闭环 · 在线自适应'],
    [9.75, '跨被试预训练'],
    [12.5, '五期语料全部上线'],
  ];
  // 图例
  let lx = x0;
  segNames.forEach((nme, i) => {
    rect(s, lx, 2.95, 0.26, 0.15, { fill: segColors[i] });
    text(s, nme, lx + 0.32, 2.9, 0.6, 0.25, { size: 10, color: K.muted, valign: 'middle' });
    lx += 0.95;
  });
  s.addShape(pres.shapes.DIAMOND, { x: lx, y: 2.94, w: 0.17, h: 0.17, fill: { color: K.accent }, line: { color: K.accent, width: 0.5 } });
  text(s, '平台里程碑', lx + 0.25, 2.9, 1.2, 0.25, { size: 10, color: K.muted, valign: 'middle' });

  const py = 3.72;
  text(s, '平台与公共能力', M, py - 0.17, 1.75, 0.34, { size: 12, bold: true, valign: 'middle' });
  rows.slice(1).forEach((r) => s.addShape(pres.shapes.LINE, { x: X(r.start), y: py + 0.15, w: 0, h: 2.6, line: { color: K.line, width: 0.75, dashType: 'dash' } }));
  rect(s, x0, py - 0.06, x1 - x0, 0.12, { fill: K.surface2, line: K.strong, lw: 0.75, r: 0.06 });
  // 里程碑标签上下交错，避免相邻标签挤在一起
  milestones.forEach(([u, t], i) => {
    const x = X(u);
    s.addShape(pres.shapes.DIAMOND, { x: x - 0.11, y: py - 0.11, w: 0.22, h: 0.22, fill: { color: K.accent }, line: { color: K.white, width: 0.75 } });
    tag(s, t, x, i % 2 ? py + 0.27 : py - 0.28, { size: 10, color: K.ink, bg: true, align: i === milestones.length - 1 ? 'right' : 'center' });
  });
  rows.forEach((r, i) => {
    const y = 4.42 + i * 0.5;
    text(s, PHASES[i].n, M, y - 0.17, 1.2, 0.34, { size: 12, bold: true, valign: 'middle' });
    let u = r.start;
    r.segs.forEach((len, k) => {
      rect(s, X(u), y - 0.08, X(u + len) - X(u), 0.16, { fill: segColors[k] });
      u += len;
    });
    const label = `${'①②③④⑤'[i]} ${short[i]}`;
    const fits = X(r.start) + textWidth(label, 10) <= x1;
    tag(s, label, fits ? X(r.start) : X(u), y - 0.22, { size: 10, align: fits ? 'left' : 'right' });
  });
  arrow(s, [[x0, 6.75], [x1, 6.75]]);
  tag(s, '时间（示意：相邻两期交叠推进，具体周期按团队资源排定）', (x0 + x1) / 2, 6.95, { size: 10 });
}

// ───────────────────────── 13 单期研发流程 ─────────────────────────
{
  const s = addSlide('CONTENT', '单期研发流程', '研发与评估');
  const rows = [
    ['定义', ['① 语料与范式定义', '语料 · 言语想象指导语 · 范式'], ['② 采集方案与伦理审查', '被试标准 · 知情同意 · 数据安全'], ['G1', '方案评审', '未通过：修改方案']],
    ['数据', ['③ 数据采集', '健康被试 → 目标使用者'], ['④ 数据质控与预处理', '坏导 · 伪迹 · 不合格试次剔除'], ['G2', '数据评审', '未通过：补采数据']],
    ['模型', ['⑤ 模型开发与离线评估', '四级模型 · 阈值标定'], ['⑥ 在线闭环测试', '伪在线回放 → 实时在线'], ['G3', '性能评审', '未通过：返回 ③ 或 ⑤']],
    ['交付', ['⑦ 系统集成与可用性测试', '实时引擎 · 照护端联调'], ['⑧ 场景验证', '真实病房 / 居家试用'], ['G4', '发布评审', '未通过：修复后复验']],
  ];
  const ax = 2.1, aw = 2.9, bx = 5.6, bw = 2.9, gx = 9.4, bh = 0.72;
  const loopTop = 1.42;
  rows.forEach(([stage, a, b, g], i) => {
    const y = 2.1 + i * 1.08;
    box(s, M, y - 0.22, 1.1, 0.44, [stage], { kind: 'term', pill: true, size: 13 });
    box(s, ax, y - bh / 2, aw, bh, [a[0], { t: a[1], sub: true }], { size: 12.5, subSize: 10.5 });
    box(s, bx, y - bh / 2, bw, bh, [b[0], { t: b[1], sub: true }], { size: 12.5, subSize: 10.5 });
    arrow(s, [[ax + aw, y], [bx, y]]);
    arrow(s, [[bx + bw, y], [gx - 0.5, y]]);
    dia(s, gx, y, 1.0, 0.7, [g[0]], { kind: 'gate', size: 12.5 });
    text(s, [[g[1], { bold: true, size: 13 }], [g[2], { size: 11, color: K.muted }]], gx + 0.65, y - 0.3, 2.6, 0.62, { gap: 1 });
    if (i < rows.length - 1) {
      arrow(s, [[gx, y + 0.35], [gx, y + 0.56], [ax + aw / 2, y + 0.56], [ax + aw / 2, y + 1.08 - bh / 2]]);
      tag(s, '通过', gx + 0.08, y + 0.45, { size: 10, align: 'left' });
    }
  });
  const yLast = 2.1 + 3 * 1.08;
  arrow(s, [[gx, yLast + 0.35], [gx, 6.0]]);
  tag(s, '通过', gx + 0.08, yLast + 0.48, { size: 10, align: 'left' });
  box(s, gx - 1.05, 6.0, 2.1, 0.46, ['发布本期语料包'], { kind: 'solid', pill: true, size: 13 });
  arrow(s, [[gx + 1.05, 6.23], [12.55, 6.23], [12.55, loopTop], [ax + aw / 2, loopTop], [ax + aw / 2, 2.1 - bh / 2]], { dashed: true });
  tag(s, '下一期：复用平台、数据与模型', 7.3, loopTop, { size: 10.5, bg: true });
  text(s, '每一期按相同的 8 个环节推进，每个阶段末设评审门；相邻两期交叠进行。', M, 6.72, 8, 0.32, { size: 12, color: K.muted });
}

// ───────────────────────── 14 数据与模型要点 ─────────────────────────
{
  const s = addSlide('CONTENT', '数据与模型要点', '研发与评估');
  const P = [
    ['采四类数据', '需求语句、是 / 否、空闲态（包括交谈、看电视等真实干扰），以及语料外的“其他”。中文可参考 Chisco 言语想象数据集[@zhang2024]。'],
    ['随机呈现语句', '按语句分块采集时，模型会学到时间相关的伪迹而非语句本身；随机呈现后识别率降到随机水平[@porbadnigk2009]。'],
    ['不发声、不动嘴', '言语想象时的轻微发音动作会产生肌电[@goncharova2003]，指导语和对照实验都要控制这一点。'],
    ['一个主干，多个输出头', '各级判定共用特征提取主干，每期只在需求语句输出头上增加 4 类；方法从黎曼几何[@barachant2012]等基线起步，再到 EEGNet[@lawhern2018] 等轻量网络。'],
    ['个体化与标定', '跨被试预训练加个人快速校准，缩短校准时间[@wu2022]；输出概率先标定（如温度缩放[@guo2017]）再设高低阈值。'],
  ];
  const top = 1.2, rh = 1.12;
  P.forEach(([t, d], i) => {
    const y = top + i * rh;
    if (i > 0) s.addShape(pres.shapes.LINE, { x: M, y: y - 0.08, w: CW, h: 0, line: { color: K.line, width: 0.75 } });
    circle(s, M, y + 0.22, 0.44, String(i + 1));
    text(s, t, M + 0.7, y + 0.2, 2.6, 0.48, { size: 16, bold: true, valign: 'middle' });
    text(s, d, 3.7, y, SW - M - 3.7, 0.88, { size: 14, color: K.ink, valign: 'middle', lh: 1.25 });
  });
}

// ───────────────────────── 15 评估重点 ─────────────────────────
{
  const s = addSlide('CONTENT', '评估重点', '研发与评估');
  // 左：用户调查数据
  const lw = 4.3;
  rect(s, M, 1.15, lw, 5.35, { fill: K.surface2, r: 0.1 });
  text(s, [['ALS 潜在使用者调查', { bold: true, size: 14 }]], M + 0.3, 1.35, lw - 0.6, 0.35, {});
  const stat = (y, num, d) => {
    text(s, num, M + 0.3, y, lw - 0.6, 0.85, { size: 54, bold: true, color: K.accent, valign: 'middle' });
    text(s, d, M + 0.3, y + 0.9, lw - 0.6, 0.8, { size: 13, color: K.ink, lh: 1.25 });
  };
  stat(1.85, '84%', '的受访者可接受：待机时误触发不超过每 2–4 小时一次');
  stat(3.75, '84%', '的受访者可接受：识别准确率不低于 90%');
  text(s, `来源：Huggins 等，2011[@huggins2011]`, M + 0.3, 5.95, lw - 0.6, 0.3, { size: 10.5, color: K.muted });
  // 右：指标
  const rx = M + lw + 0.45, rw = SW - M - rx;
  const P = [
    ['空闲态误触发率（次 / 小时）', '每期发布的硬门槛。'],
    ['输出准确率', '优先于覆盖率，要与“无法确定”比例一起看。'],
    ['是 / 否准确率', '要求最高，它是整个系统的兜底。'],
    ['P0 召回率', '单独统计，紧急需求不能漏。'],
    ['端到端沟通成功率与耗时', '含确认轮次，最能反映实际价值。'],
  ];
  P.forEach(([t, d], i) => {
    const y = 1.15 + i * 0.98;
    circle(s, rx, y + 0.12, 0.4, String(i + 1), { size: 13 });
    text(s, [[t, { bold: true, size: 15 }], [d, { size: 13, color: K.muted }]], rx + 0.6, y + 0.05, rw - 0.6, 0.85, { gap: 2 });
  });
  text(s, '具体目标值在第一期取得基线数据后确定。', rx, 6.15, rw, 0.35, { size: 13, color: K.ink, bold: true });
}

// ───────────────────────── 16 主要风险 ─────────────────────────
{
  const s = addSlide('CONTENT', '主要风险', '研发与评估');
  const R = [
    ['识别率达不到预期[@lopez2022]', '每期少量新增、确认模式兜底、同步范式先行、个体化校准。'],
    ['跨天、跨人的信号漂移', '每次使用前快速校准，使用中在线自适应[@shenoy2006,wu2022]。'],
    ['模型学到的是伪迹而不是言语想象', '随机呈现、伪迹检测和对照实验。'],
    ['紧急需求漏报', 'P0 单独分级、低阈值报警；本系统是辅助沟通工具，不替代医疗监护设备。'],
    ['合规', '尽早开展医疗器械分类界定[@nmpa2024]，研究阶段做伦理审查[@nhc2023,most2024]，EEG 与健康数据按敏感个人信息管理[@pipl2021]。'],
  ];
  const lw = 4.2, top = 1.2, rh = 1.0;
  text(s, [['风险', { bold: true, size: 12, color: K.muted }]], M + 0.2, top, lw, 0.3, {});
  text(s, [['对策', { bold: true, size: 12, color: K.muted }]], M + lw + 0.6, top, 4, 0.3, {});
  R.forEach(([r, d], i) => {
    const y = top + 0.42 + i * rh;
    rect(s, M, y, lw, rh - 0.16, { fill: K.critSoft, r: 0.08 });
    text(s, r, M + 0.2, y, lw - 0.4, rh - 0.16, { size: 15, bold: true, valign: 'middle', color: K.ink });
    arrow(s, [[M + lw + 0.08, y + (rh - 0.16) / 2], [M + lw + 0.45, y + (rh - 0.16) / 2]]);
    text(s, d, M + lw + 0.6, y, CW - lw - 0.6, rh - 0.16, { size: 14, valign: 'middle', lh: 1.25 });
  });
}

// ───────────────────────── 17–18 参考文献 ─────────────────────────
pres.addSection({ title: '参考文献' });
{
  const unused = Object.keys(REFS).filter((k) => !citeNum[k]);
  if (unused.length) throw new Error(`未被引用的文献：${unused.join(', ')}`);
  const list = Object.entries(citeNum).sort((a, b) => a[1] - b[1]).map(([k, nn]) => {
    const r = REFS[k];
    return `[${nn}] ${r.text}${r.doi ? ` DOI: ${r.doi}.` : ''}`;
  });
  const half = Math.ceil(list.length / 2);
  [list.slice(0, half), list.slice(half)].forEach((chunk, i) => {
    const s = addSlide('CONTENT', i === 0 ? '参考文献' : '参考文献（续）', '参考文献');
    s.addText(chunk.map((t, j) => ({
      text: t, options: { fontSize: 11, color: K.ink, paraSpaceAfter: 5, breakLine: j < chunk.length - 1 },
    })), { x: M, y: 1.15, w: CW, h: 5.85, valign: 'top', margin: 0, isTextBox: true, lineSpacingMultiple: 1.1 });
  });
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
  console.log(`已生成 ${path.relative(process.cwd(), OUT)}（${pres.slides.length} 页，文献 ${citeCount} 条）`);
}

finish().catch((e) => {
  console.error(e);
  process.exit(1);
});

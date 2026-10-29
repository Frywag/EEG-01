'use strict';
// 生成汇报用 PPT：产品组成、软件模块、识别判定方式、分期功能规划，以及第一期的语料、运行流程和工作流程。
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
  new: '0A7A60', newSoft: 'DEF2EA', dark: '16202B', darkPanel: '1E2A38', darkAccent: '7DA9EE',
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

// ───────────────────────── 1 封面 ─────────────────────────
{
  const s = pres.addSlide({ masterName: 'COVER' });
  s.addText(DECK.date, { x: 0.9, y: 2.15, w: 6, h: 0.4, fontSize: 14, color: K.darkAccent, bold: true, margin: 0, isTextBox: true });
  s.addText(DECK.title, { placeholder: 'title' });
  s.addText(DECK.subtitle, { placeholder: 'subtitle' });
  iconDisc(s, 'brain', 9.75, 2.0, 2.6, 'ondark', K.darkPanel);
}

// ───────────────────────── 2 产品组成（硬件需求与对应软件） ─────────────────────────
{
  const s = addSlide('产品组成');
  text(s, '产品由一套脑电采集设备和一台带屏幕的主机组成。下面是对两者的最低要求，以及主机上要运行的软件。',
    M, 1.05, CW, 0.4, { size: 14 });
  const top = 1.7, ch = 3.55, cw = 5.6, gap = CW - 2 * cw;
  const card = (x, icon, title, who, items) => {
    rect(s, x, top, cw, ch, { fill: K.surface2, r: 0.12, name: title });
    iconDisc(s, icon, x + 0.28, top + 0.22, 0.72, 'accent', K.white);
    text(s, title, x + 1.18, top + 0.2, cw - 1.4, 0.42, { size: 18, bold: true, valign: 'middle' });
    text(s, who, x + 1.18, top + 0.6, cw - 1.4, 0.3, { size: 11.5, color: K.muted, valign: 'middle' });
    text(s, '至少需要：', x + 0.3, top + 1.1, 2, 0.3, { size: 12, bold: true, color: K.accent, valign: 'middle' });
    text(s, items, x + 0.3, top + 1.45, cw - 0.55, ch - 1.55, { size: 13, gap: 5, bullet: true });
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
    '算力够实时运行识别模型，几秒内出结果',
    '屏幕能清楚显示识别结果和需求清单',
    '扬声器能语音播报',
    '照护者能方便地按键操作（实体键或触屏均可）',
    '能安装运行我们开发的软件，能存储使用记录和脑电数据',
  ]);
  const ay = top + ch / 2;
  arrow(s, [[M + cw, ay], [bx, ay]], { color: K.accent, width: 1.75 });
  tag(s, '原始脑电', M + cw + gap / 2, ay - 0.22, { size: 11, color: K.accent, bold: true });
  tag(s, '实时传输', M + cw + gap / 2, ay + 0.22);

  const sy = 5.6;
  text(s, '主机上运行的软件（我们开发，见下页）', M, sy, 6, 0.35, { size: 13, bold: true, valign: 'middle' });
  const mods = ['数据接收', '信号检查', '预处理', '特征提取', '使用前校准', '识别模型', '显示与播报', '记录'];
  const mg = 0.15, mw = (CW - 7 * mg) / 8;
  mods.forEach((m, i) => box(s, M + i * (mw + mg), sy + 0.5, mw, 0.6, [m], { kind: m === '识别模型' ? 'accent' : 'plain', size: 12.5 }));
}

// ───────────────────────── 3 软件模块划分 ─────────────────────────
{
  const s = addSlide('软件模块划分');
  text(s, '脑电从采集设备进入主机后，依次经过以下模块，最后输出结果。识别模型是核心，下页单独说明。',
    M, 1.05, CW, 0.4, { size: 14 });
  const chain = [
    ['数据接收', '实时接收采集设备的原始脑电'],
    ['信号检查', '检查电极接触和干扰，不合格时提示重新佩戴'],
    ['预处理', '滤掉工频、眼动、肌电等干扰'],
    ['特征提取', '计算各频段的脑电能量、各电极之间的协同关系'],
    ['识别模型', '与使用者本人的特征模式比对，得出结果'],
    ['显示与播报', '屏幕显示结果，同时语音播报'],
  ];
  const g = 0.36, w = (CW - 5 * g) / 6, y0 = 1.85, h = 1.55;
  const X = (i) => M + i * (w + g);
  chain.forEach(([t, d], i) => {
    box(s, X(i), y0, w, h, [{ t, size: 14 }, { t: ' ', size: 5 }, { t: d, sub: true, size: 11 }], { kind: i === 4 ? 'accent' : 'plain', margin: 6 });
    if (i < chain.length - 1) arrow(s, [[X(i) + w, y0 + h / 2], [X(i + 1), y0 + h / 2]]);
  });

  // 辅助模块：校准提供特征模式，按键触发识别，显示后记录
  const y1 = 4.35, h1 = 1.15, yb = y0 + h, yk = 3.9;
  [
    [3, '使用前校准', '使用前几分钟，记下使用者本人的特征模式'],
    [4, '按键操作', '照护者按“回答”或“说需求”，触发一次识别'],
    [5, '记录', '保存每次结果和对应的脑电数据'],
  ].forEach(([i, t, d]) => box(s, X(i), y1, w, h1, [{ t, size: 13 }, { t: d, sub: true, size: 10.5 }], { kind: 'note', margin: 6 }));
  const calX = X(3) + w / 2, inCal = X(4) + w * 0.28, inKey = X(4) + w * 0.72;
  arrow(s, [[calX, y1], [calX, yk], [inCal, yk], [inCal, yb]]);
  tag(s, '特征模式', (calX + inCal) / 2, yk, { bg: true });
  arrow(s, [[inKey, y1], [inKey, yb]]);
  tag(s, '触发', inKey + 0.08, yk, { align: 'left' });
  arrow(s, [[X(5) + w / 2, yb], [X(5) + w / 2, y1]]);
  tag(s, '保存', X(5) + w / 2 + 0.08, yk, { align: 'left' });

  text(s, '第一期：识别模型包括是 / 否识别（1a）和需求识别（1b），都由按键触发。第二期加入任务态检测，使用者想说时不用等按键。',
    M, 6.05, CW, 0.6, { size: 13, color: K.muted });
}

// ───────────────────────── 4 识别模型怎么判定 ─────────────────────────
{
  const s = addSlide('识别模型怎么判定');
  s.addNotes('“与特征模式比对”对应常用的模板匹配类方法，例如黎曼几何最小距离分类（Barachant 等，2012）：校准时求出每一类的平均特征，使用时看新数据离哪一类最近。换成神经网络等模型时，判定逻辑相同：模型从校准数据中学出每一类的特征，再看新数据最像哪一类。');

  // 原理示意：把这段脑电的特征与本人的“是”“否”特征模式比对
  const py = 1.25, mid = py + 0.85;
  box(s, M, mid - 0.5, 2.6, 1.0, [{ t: '这段脑电的特征', size: 14 }, { t: '按键后几秒内采到', sub: true, size: 11 }], { kind: 'accent' });
  const tx = 4.15, tw = 2.6, t1 = py + 0.3, t2 = py + 1.4;
  box(s, tx, t1 - 0.3, tw, 0.6, [{ t: '“是”的特征模式', size: 13 }]);
  box(s, tx, t2 - 0.3, tw, 0.6, [{ t: '“否”的特征模式', size: 13 }]);
  tag(s, '使用前校准时记下', tx + tw / 2, mid);
  const fx = M + 2.6 + 0.35;
  arrow(s, [[M + 2.6, mid], [fx, mid]], { head: false });
  arrow(s, [[fx, t1], [fx, t2]], { head: false });
  arrow(s, [[fx, t1], [tx, t1]]);
  arrow(s, [[fx, t2], [tx, t2]]);
  tag(s, '比对', fx + 0.36, mid, { color: K.accent, bold: true, size: 11.5 });
  const mx = tx + tw + 0.35, rx = mx + 0.35;
  arrow(s, [[tx + tw, t1], [mx, t1]], { head: false });
  arrow(s, [[tx + tw, t2], [mx, t2]], { head: false });
  arrow(s, [[mx, t1], [mx, t2]], { head: false });
  arrow(s, [[mx, mid], [rx, mid]]);
  rect(s, rx, py + 0.15, SW - M - rx, 1.4, { fill: K.surface2, r: 0.1 });
  s.addText([
    { text: '更接近“是” → 判为“是”；更接近“否” → 判为“否”', options: { fontSize: 14, bold: true, color: K.ink, breakLine: true, paraSpaceAfter: 6 } },
    { text: '两个都不够接近 → 判不出，提示再来一次', options: { fontSize: 14, bold: true, color: K.accent } },
  ], { x: rx + 0.3, y: py + 0.15, w: SW - M - rx - 0.5, h: 1.4, valign: 'middle', margin: 0, isTextBox: true });
  text(s, '需求识别同理：比对的模式从 2 个变成 4–6 个（每条需求一个），取最接近的一条。',
    M, py + 1.95, CW, 0.35, { size: 12.5, color: K.muted });

  // 四个识别相关的模块
  const C = [
    ['第一期', '使用前校准', '每次开始使用前，几分钟', '怎么做', '按屏幕提示，使用者依次想“是”“否”和各条需求，每类想几遍；主机记下本人每一类的特征模式。'],
    ['1a', '是 / 否识别', '照护者按“回答”键后的几秒', '怎么判定', '与“是”“否”两个模式比对，取更接近的；都不够接近就判不出，提示再问一次。'],
    ['1b', '需求识别', '照护者按“说需求”键后的几秒', '怎么判定', '与各条需求的模式逐一比对，取最接近的一条；最接近的也不够接近，或前两条差不多，就判不出，转为逐条问是 / 否。'],
    ['第二期', '任务态检测', '一直运行，不用按键', '怎么判定', '对比当前脑电与静息时的差别，连续几秒都明显不同，就判定使用者正在想，自动开始一次需求识别。'],
  ];
  const g = 0.25, cw = (CW - 3 * g) / 4, cy = 3.75, ch = 3.15;
  C.forEach(([when, t, trig, label, how], i) => {
    const x = M + i * (cw + g);
    rect(s, x, cy, cw, ch, { fill: K.surface2, r: 0.1, name: t });
    chip(s, when, x + 0.2, cy + 0.2, { colors: i === 3 ? [K.white, K.edge] : [K.white, K.accent] });
    text(s, t, x + 0.2, cy + 0.58, cw - 0.4, 0.4, { size: 16, bold: true, valign: 'middle' });
    text(s, [
      ['何时运行', { bold: true, size: 11, color: K.muted }], [trig, { size: 12.5 }],
      [label, { bold: true, size: 11, color: K.muted }], [how, { size: 12.5 }],
    ], x + 0.2, cy + 1.05, cw - 0.4, ch - 1.15, { gap: 3 });
  });
}

// ───────────────────────── 5 分期功能规划 ─────────────────────────
{
  const s = addSlide('分期功能规划');
  text(s, '每一期都能单独使用，后一期在前一期基础上增加功能。', M, 1.02, CW, 0.35, { size: 14 });
  const g = 0.265, w1 = 5.6, w2 = (CW - w1 - 2 * g) / 2;
  const cols = [[M, w1], [M + w1 + g, w2], [M + w1 + g + w2 + g, w2]];
  const hy = 1.55, top = 2.2, bottom = 6.95, rowB = 5.0, rowC = 5.62;
  // 表头：三期之间用一条箭头线串起来
  arrow(s, [[M + 0.2, hy + 0.25], [SW - M - 0.05, hy + 0.25]], { color: K.strong });
  ['第一期 · 原型机', '第二期', '第三期'].forEach((t, i) => {
    const [x, w] = cols[i];
    const pw = textWidth(t, 15) + 0.7;
    box(s, x + (w - pw) / 2, hy, pw, 0.5, [{ t, size: 15, color: K.white }], { kind: 'solid', pill: true });
  });
  cols.forEach(([x, w]) => {
    rect(s, x, top, w, bottom - top, { fill: K.surface2, r: 0.1 });
    hline(s, x + 0.2, rowB - 0.08, w - 0.4);
    hline(s, x + 0.2, rowC - 0.08, w - 0.4);
  });

  // 第一期：1a、1b 两块
  const [x1] = cols[0];
  const sw = (w1 - 0.6) / 2;
  [
    ['1a 是 / 否应答', ['照护者提问并按“回答”键，使用者想是或否，主机显示并播报', '屏幕列出需求清单，照护者逐条问，使用者答是 / 否']],
    ['1b 需求表达', ['照护者按“说需求”键，使用者直接想一条需求，主机识别并播报', '判不出时转为逐条问是 / 否']],
  ].forEach(([t, items], i) => {
    const x = x1 + 0.2 + i * (sw + 0.2);
    rect(s, x, top + 0.2, sw, rowB - top - 0.45, { fill: K.white, r: 0.08 });
    text(s, t, x + 0.18, top + 0.32, sw - 0.36, 0.36, { size: 14, bold: true, color: K.accent, valign: 'middle' });
    text(s, items, x + 0.18, top + 0.8, sw - 0.3, rowB - top - 1.15, { size: 12, gap: 6, bullet: true });
  });
  // 第二、三期：能做什么
  const can = [
    ['增加第二批需求语料（待定）', '**自由表达**：使用者想说时直接想，不用等按键，主机自动识别', '是 / 否应答仍由按键触发'],
    ['增加第三批需求语料（待定）'],
  ];
  can.forEach((items, i) => {
    const [x, w] = cols[i + 1];
    text(s, '能做什么', x + 0.2, top + 0.25, w - 0.4, 0.32, { size: 12, bold: true, color: K.accent, valign: 'middle' });
    text(s, items, x + 0.2, top + 0.65, w - 0.4, rowB - top - 0.9, { size: 12.5, gap: 6, bullet: true });
  });
  // 语料与新增模块
  const corpus = ['是 / 否 + 4–6 条需求（从 8 条中按优先级取）', '+ 第二批需求语料（待定）', '+ 第三批需求语料（待定）'];
  const modsAdded = [
    '数据接收、信号检查、预处理、特征提取、使用前校准、是 / 否识别、需求识别、显示与播报、记录',
    '任务态检测；需求识别增加类别',
    '需求识别增加类别',
  ];
  cols.forEach(([x, w], i) => {
    text(s, `**语料**　${corpus[i]}`, x + 0.2, rowB, w - 0.4, 0.55, { size: 12, valign: 'middle' });
    text(s, `**新增模块**　${modsAdded[i]}`, x + 0.2, rowC, w - 0.4, bottom - rowC - 0.12, { size: 12, lh: 1.2 });
  });
}

// ───────────────────────── 6 第一期语料 ─────────────────────────
{
  const s = addSlide('第一期语料');
  s.addNotes('“我饿了 / 我渴了”“我累了 / 我困了”句式和意思都接近，机器较难区分；1b 判不出时会自动转为逐条问是 / 否，不影响使用。');
  text(s, '是 / 否用于应答（1a）。需求语句按“基本、优先”排序，第一期取前 4–6 条（1b）。', M, 1.05, CW, 0.4, { size: 14 });

  // 左：应答语句
  const top = 1.75, lw = 2.9;
  rect(s, M, top, lw, 4.95, { fill: K.surface2, r: 0.12, name: '应答语句' });
  text(s, '应答语句', M + 0.25, top + 0.2, lw - 0.5, 0.4, { size: 16, bold: true, valign: 'middle' });
  text(s, '1a · 各期共用', M + 0.25, top + 0.62, lw - 0.5, 0.3, { size: 11.5, color: K.muted, valign: 'middle' });
  ['是', '否'].forEach((t, i) => box(s, M + 0.35, top + 1.2 + i * 1.75, lw - 0.7, 1.45, [{ t, size: 40, color: K.accent }], { kind: 'plain', r: 0.12 }));

  // 右：需求语句排序
  const rx = M + lw + 0.4, rw = SW - M - rx, rh = 0.58;
  let y = top;
  NEEDS.forEach(([t, why], i) => {
    if (i === 4 || i === 6) {
      hline(s, rx, y + 0.06, rw, { color: K.accent, dash: 'dash', width: 1.25 });
      tag(s, i === 4 ? '取 4 条' : '取 6 条', SW - M, y + 0.06, { align: 'right', color: K.accent, bold: true, bg: true, size: 11 });
      y += 0.14;
    }
    const band = i < 4 ? K.accentSoft : i < 6 ? K.surface2 : K.white;
    rect(s, rx, y, rw, rh - 0.06, { fill: band, r: 0.06, line: i >= 6 ? K.line : undefined, lw: 0.75 });
    circle(s, rx + 0.15, y + 0.07, 0.38, String(i + 1), { fill: i < 4 ? K.accent : K.strong, size: 12 });
    text(s, t, rx + 0.75, y, 2.8, rh - 0.06, { size: 16, bold: true, valign: 'middle' });
    text(s, why, rx + 3.6, y, rw - 3.8, rh - 0.06, { size: 12.5, color: K.muted, valign: 'middle' });
    y += rh;
  });
}

// ───────────────────────── 7 第一期运行流程 ─────────────────────────
{
  const s = addSlide('第一期运行流程');
  // 图例：谁来做
  let lx = SW - M;
  [['主机', 'host'], ['使用者', 'user'], ['照护者', 'care']].forEach(([t, k]) => {
    const tw = textWidth(t, 11.5) + 0.05;
    lx -= tw;
    text(s, t, lx, 0.5, tw, 0.3, { size: 11.5, color: K.muted, valign: 'middle' });
    lx -= 0.32;
    rect(s, lx, 0.56, 0.24, 0.18, { fill: STYLE[k].fill, line: STYLE[k].line, lw: 1 });
    lx -= 0.3;
  });

  const cx0 = 1.75, g = 0.3, w = (SW - M - cx0 - 5 * g) / 6;
  const X = (i) => cx0 + i * (w + g);
  const row = (label, y, h, steps) => {
    text(s, label, M, y, cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle' });
    steps.forEach(([col, kind, lines], j) => {
      box(s, X(col), y, w, h, lines, { kind, size: 12.5, subSize: 10.5, pill: kind === 'solid' });
      if (j < steps.length - 1) arrow(s, [[X(col) + w, y + h / 2], [X(steps[j + 1][0]), y + h / 2]]);
    });
  };

  row('使用前', 1.2, 0.65, [
    [0, 'care', ['佩戴采集设备']],
    [1, 'host', ['信号检查']],
    [2, 'user', ['使用前校准', { t: '按提示想几遍', sub: true }]],
    [3, 'solid', ['开始使用']],
  ]);

  const y1 = 2.45, h = 0.9;
  row('1a 应答', y1, h, [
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
  row('1b 需求表达', y2, h, [
    [1, 'care', ['按“说需求”键']],
    [2, 'host', ['提示音']],
    [3, 'user', ['想一条需求', { t: '约 3 秒', sub: true }]],
    [4, 'host', ['需求识别']],
    [5, 'host', ['显示并播报该需求']],
  ]);
  const yb = 6.05;
  arrow(s, [[X(4) + w / 2, y2 + h], [X(4) + w / 2, yb]]);
  tag(s, '判不出', X(4) + w / 2 + 0.08, (y2 + h + yb) / 2, { align: 'left' });
  box(s, X(3), yb, 2 * w + g, 0.7, ['转为逐条问是 / 否', { t: '照护者按清单逐条问，按 1a 的方式回答', sub: true }], { kind: 'care', size: 12.5 });
}

// ───────────────────────── 8 第一期工作流程 ─────────────────────────
{
  const s = addSlide('第一期工作流程');
  const cx0 = 1.6, g = 0.3, w = (SW - M - cx0 - 5 * g) / 6;
  const X = (i) => cx0 + i * (w + g);
  ['准备', '采集数据', '建立模型', '主机软件', '联调测试'].forEach((t, i) => {
    text(s, t, X(i), 1.2, w, 0.35, { size: 12.5, bold: true, color: K.muted, align: 'center', valign: 'middle' });
  });
  hline(s, cx0, 1.62, X(5) + w - cx0, { color: K.line });

  const label = (t, y, h) => text(s, t, M, y, cx0 - M - 0.1, h, { size: 13, bold: true, valign: 'middle' });
  // 设备选型与数据、模型开发同时进行
  const yd = 1.95, hd = 0.75;
  label('设备', yd, hd);
  box(s, X(0), yd, X(2) + w - X(0), hd, ['按“产品组成”中的需求，选定采集设备和主机'], { kind: 'note', size: 12.5 });

  const h = 0.95;
  const line = (lbl, y, steps, done) => {
    label(lbl, y, h);
    steps.forEach((lines, i) => {
      box(s, X(i), y, w, h, lines, { size: 12, subSize: 10.5 });
      arrow(s, [[X(i) + w, y + h / 2], [X(i + 1), y + h / 2]]);
    });
    box(s, X(5), y + 0.15, w, h - 0.3, [{ t: done, size: 13 }], { kind: 'solid', pill: true });
  };
  const ya = 3.25, yb = 4.95;
  line('1a', ya, [
    ['设计采集流程', { t: '提示方式、每类次数', sub: true }],
    ['采集是 / 否数据', { t: '含静息状态', sub: true }],
    ['是 / 否识别模型', { t: '建立并离线测试', sub: true }],
    ['主机软件', { t: '校准、是 / 否识别、显示播报', sub: true }],
    ['实时联调测试'],
  ], '1a 可以使用');
  line('1b', yb, [
    ['确定第一期语料', { t: '4–6 条', sub: true }],
    ['采集需求语句数据'],
    ['需求识别模型', { t: '建立并离线测试', sub: true }],
    ['主机软件', { t: '加入需求识别', sub: true }],
    ['实时联调测试'],
  ], '1b 可以使用');

  // 设备到位后联调；1b 的主机软件在 1a 基础上增加
  const ex = X(4) + w / 2, ey = yd + hd / 2;
  arrow(s, [[X(2) + w, ey], [ex, ey], [ex, ya]]);
  tag(s, '设备到位', (X(2) + w + ex) / 2, ey, { bg: true });
  arrow(s, [[X(3) + w / 2, ya + h], [X(3) + w / 2, yb]]);
  tag(s, '在 1a 基础上增加', X(3) + w / 2 + 0.08, (ya + h + yb) / 2, { align: 'left' });

  text(s, '采集数据、建立模型可先在实验室现有设备上进行，与设备选型同时推进；是 / 否和需求语句的数据可在同一批采集中完成。',
    M, 6.3, CW, 0.6, { size: 12.5, color: K.muted });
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

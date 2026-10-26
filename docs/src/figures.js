'use strict';
// 方案文档中的全部流程图。手写 SVG，颜色只引用 CSS 变量（样式见 FIG_CSS），
// 因此同一份 SVG 既能内嵌进 HTML（随明暗主题变色），也能由 render-figures.js 渲染成 PNG 放进 Word。

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

// 粗略估算文字宽度（中文按字号计，西文按 0.58 倍字号计），用于避免标签越界
function textWidth(str, size) {
  let w = 0;
  for (const ch of String(str)) w += /[\u0000-ÿ]/.test(ch) ? size * 0.58 : size;
  return w;
}

function defs(id) {
  const m = (suffix, cls) =>
    `<marker id="${id}-${suffix}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" class="fg-head ${cls}"/></marker>`;
  return `<defs>${m('a', '')}${m('i', 'is-improve')}${m('c', 'is-crit')}</defs>`;
}

// lines: 字符串或 {t, cls}，多行垂直居中
function label(cx, cy, lines, { cls = 'fg-t', lh = 19, anchor = 'middle' } = {}) {
  const arr = [].concat(lines);
  const y0 = cy - ((arr.length - 1) * lh) / 2;
  return arr
    .map((l, i) => {
      const o = typeof l === 'object' ? l : { t: l };
      return `<text x="${cx}" y="${y0 + i * lh}" class="${o.cls || cls}" text-anchor="${anchor}" dominant-baseline="central">${esc(o.t)}</text>`;
    })
    .join('');
}

const kindCls = (kind) => (kind ? ` is-${kind}` : '');
const sub = (t, extra = '') => ({ t, cls: `fg-ts${extra ? ' ' + extra : ''}` });

function box(cx, cy, w, h, lines, { kind = '', r = 8 } = {}) {
  return `<rect x="${cx - w / 2}" y="${cy - h / 2}" width="${w}" height="${h}" rx="${r}" class="fg-box${kindCls(kind)}"/>` + label(cx, cy, lines);
}

function pill(cx, cy, w, h, lines, { kind = '' } = {}) {
  return box(cx, cy, w, h, lines, { kind: kind || 'term', r: h / 2 });
}

function dia(cx, cy, w, h, lines, { kind = '' } = {}) {
  const pts = `${cx},${cy - h / 2} ${cx + w / 2},${cy} ${cx},${cy + h / 2} ${cx - w / 2},${cy}`;
  return `<polygon points="${pts}" class="fg-dia${kindCls(kind)}"/>` + label(cx, cy, lines);
}

function edge(id, pts, { kind = '', dashed = false, head = true } = {}) {
  const d = 'M' + pts.map((p) => p.join(' ')).join(' L');
  const mk = kind === 'improve' ? 'i' : kind === 'crit' ? 'c' : 'a';
  return `<path d="${d}" class="fg-edge${kindCls(kind)}${dashed ? ' is-dashed' : ''}"${head ? ` marker-end="url(#${id}-${mk})"` : ''}/>`;
}

function curve(id, d, { kind = '', dashed = false } = {}) {
  const mk = kind === 'improve' ? 'i' : kind === 'crit' ? 'c' : 'a';
  return `<path d="${d}" class="fg-edge${kindCls(kind)}${dashed ? ' is-dashed' : ''}" marker-end="url(#${id}-${mk})"/>`;
}

// 连线上的说明文字，带底色描边以免压线
function tag(x, y, t, { anchor = 'middle', kind = '' } = {}) {
  return `<text x="${x}" y="${y}" class="fg-lbl${kindCls(kind)}" text-anchor="${anchor}" dominant-baseline="central">${esc(t)}</text>`;
}

function legend(x, y, items) {
  let cx = x;
  return items
    .map(({ kind, text }) => {
      const s = `<rect x="${cx}" y="${y - 7}" width="22" height="14" rx="3" class="fg-box${kindCls(kind)}"/><text x="${cx + 30}" y="${y}" class="fg-ts" dominant-baseline="central">${esc(text)}</text>`;
      cx += 30 + textWidth(text, 12) + 26;
      return s;
    })
    .join('');
}

function svg(id, w, h, aria, body) {
  return `<svg class="fg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" role="img" aria-label="${esc(aria)}" data-fig="${id}">${defs(id)}${body}</svg>`;
}

// ───────────────────────── 图 1 端到端使用流程（泳道） ─────────────────────────
function fig1() {
  const id = 'f1';
  const cols = [175, 325, 475, 625, 775, 925];
  const lanes = [
    { name: '照护者', y: 90 },
    { name: '使用者', y: 190 },
    { name: '系统', y: 290 },
  ];
  const steps = ['① 佩戴设备', '② 信号检查', '③ 加载档案', '④ 快速校准', '⑤ 实时沟通', '⑥ 结束使用'];
  const W = 1000, H = 380, bw = 120, bh = 54;
  let b = '';
  lanes.forEach((l, i) => {
    b += `<rect x="0" y="${l.y - 50}" width="${W}" height="100" class="fg-lane${i % 2 ? ' is-alt' : ''}"/>`;
    b += label(48, l.y, l.name, { cls: 'fg-th' });
  });
  steps.forEach((s, i) => (b += label(cols[i], 20, s, { cls: 'fg-th' })));
  const [C, U, S] = lanes.map((l) => l.y);
  b += box(cols[0], C, bw, bh, ['为使用者', '佩戴 EEG 设备']);
  b += box(cols[1], S, bw, bh, ['阻抗与', '信号质量检测'], { kind: 'improve' });
  b += label(cols[1], S + 40, sub('不合格 → 返回 ①', 'is-improve'));
  b += box(cols[2], C, bw, bh, ['选择使用者档案', '与本期语料包']);
  b += box(cols[2], S, bw, bh, ['加载', '个人模型']);
  b += box(cols[3], U, bw, bh, ['按提示言语想象', '是/否与语句'], { kind: 'improve' });
  b += box(cols[3], S, bw, bh, ['微调', '个人模型'], { kind: 'improve' });
  b += box(757, U, 100, bh, ['言语想象', '需求或作答']);
  b += box(cols[4], S, bw, bh, ['识别与输出', sub('详见图 2')], { kind: 'accent' });
  b += box(cols[4], C, bw, bh, ['接收输出', '必要时提问']);
  b += box(cols[5], C, bw, bh, ['摘下设备']);
  b += box(cols[5], S, bw, bh, ['保存日志', '脱敏同步']);
  b += edge(id, [[235, C], [250, C], [250, S], [265, S]]);
  b += edge(id, [[385, S], [400, S], [400, C], [415, C]]);
  b += tag(406, U, '合格', { anchor: 'start' });
  b += edge(id, [[475, C + 27], [475, S - 27]]);
  b += edge(id, [[535, S], [550, S], [550, U], [565, U]]);
  b += edge(id, [[625, U + 27], [625, S - 27]]);
  b += tag(631, 240, 'EEG', { anchor: 'start' });
  b += edge(id, [[685, S], [715, S]]);
  b += edge(id, [[757, U + 27], [757, S - 27]]);
  b += tag(763, 240, 'EEG', { anchor: 'start' });
  b += edge(id, [[757, C + 27], [757, U - 27]]);
  b += tag(763, 140, '提问', { anchor: 'start' });
  b += edge(id, [[820, S - 27], [820, C + 27]]);
  b += tag(826, U, '输出', { anchor: 'start' });
  b += edge(id, [[835, C], [865, C]]);
  b += tag(850, C - 16, '结束');
  b += edge(id, [[925, C + 27], [925, S - 27]]);
  b += legend(115, 362, [{ kind: 'improve', text: '建议新增的环节' }, { kind: 'accent', text: '核心识别（见图 2）' }]);
  return svg(id, W, H, '端到端使用流程：照护者佩戴设备，系统检查信号，加载个人档案与语料包，使用者完成快速校准，随后进入实时沟通，结束后保存日志。', b);
}

// ───────────────────────── 图 2 核心识别决策流程 ─────────────────────────
function fig2() {
  const id = 'f2';
  const L = 170, C = 470, R = 780, W = 940, H = 1045;
  let b = '';
  b += `<g>${legend(24, 24, [{ kind: '', text: '原方案流程' }])}${legend(24, 48, [{ kind: 'improve', text: '建议新增 / 优化' }])}${legend(24, 72, [{ kind: 'crit', text: '紧急处理' }])}</g>`;
  b += pill(C, 40, 280, 40, '佩戴完成 · EEG 数据实时流入');
  b += edge(id, [[C, 60], [C, 92]]);
  b += box(C, 120, 240, 56, ['预处理与分窗', sub('滤波 · 去伪迹 · 滑动窗口')]);
  b += edge(id, [[C, 148], [C, 192]]);
  // 信号质量门控（新增）
  b += dia(C, 235, 230, 86, '信号质量合格？', { kind: 'improve' });
  b += edge(id, [[C + 115, 235], [R - 100, 235]], { kind: 'improve' });
  b += tag(632, 223, '否', { kind: 'improve' });
  b += box(R, 235, 200, 56, ['暂停识别', sub('提示检查电极佩戴')], { kind: 'improve' });
  b += edge(id, [[R, 207], [R, 120], [C + 120, 120]], { kind: 'improve' });
  b += tag(R + 6, 165, '调整后重检', { anchor: 'start', kind: 'improve' });
  b += edge(id, [[C, 278], [C, 321]]);
  b += tag(C + 8, 300, '是', { anchor: 'start' });
  // 任务态 / 空闲态
  b += dia(C, 365, 250, 88, '任务态 / 空闲态？');
  b += edge(id, [[C - 125, 365], [L + 110, 365]]);
  b += tag(312, 353, '空闲态');
  b += box(L, 365, 220, 56, ['不输出', sub('继续监测下一窗口')]);
  b += edge(id, [[L, 337], [L, 120], [C - 120, 120]]);
  b += tag(L - 6, 230, '下一窗口', { anchor: 'end' });
  b += edge(id, [[C, 409], [C, 456]]);
  b += tag(C + 8, 424, '任务态', { anchor: 'start' });
  b += tag(C + 8, 442, '＋连续多窗确认，防误触发', { anchor: 'start', kind: 'improve' });
  // 一级分组
  b += dia(C, 500, 250, 88, ['需求类 / 应答类？', sub('一级分组')]);
  b += edge(id, [[C + 125, 500], [R, 500], [R, 842]]);
  b += tag(688, 488, '应答类（是 / 否）');
  b += edge(id, [[C, 544], [C, 596]]);
  b += tag(C + 8, 570, '需求类', { anchor: 'start' });
  // 4+1 分类
  b += box(C, 625, 250, 58, ['需求语句 4+1 分类', sub('4 条需求语句 + 无法确定')], { kind: 'accent' });
  b += edge(id, [[C, 654], [C, 707]]);
  b += dia(C, 750, 230, 86, '结果确定？');
  b += tag(C + 122, 742, '组合判定：', { anchor: 'start', kind: 'improve' });
  b += tag(C + 122, 760, '置信度 + 语料外检测', { anchor: 'start', kind: 'improve' });
  // 确定 → 输出
  b += edge(id, [[C - 115, 750], [L + 110, 750]]);
  b += tag(318, 738, '确定');
  b += box(L, 750, 220, 56, ['输出需求语句', sub('语音 · 屏幕 · 照护端')], { kind: 'accent' });
  b += edge(id, [[L, 778], [L, 822]], { kind: 'crit' });
  b += tag(L + 8, 800, '若为 P0 紧急语句', { anchor: 'start', kind: 'crit' });
  b += box(L, 850, 220, 56, ['声光报警 + 推送', sub('护士站 / 家属手机')], { kind: 'crit' });
  b += label(L, 900, sub('每次输出后设不应期，再返回监测', 'is-improve'));
  // 无法确定 → 确认模式
  b += edge(id, [[C, 793], [C, 832]]);
  b += tag(C + 8, 812, '无法确定', { anchor: 'start' });
  b += box(C, 870, 250, 76, ['确认模式', sub('模型切换为是/否 · 提示照护者提问'), sub('＋ Top-2 候选 · 开始作答', 'is-improve')], { kind: 'accent' });
  b += edge(id, [[C + 125, 870], [R - 100, 870]]);
  b += tag(637, 858, '新数据');
  b += box(R, 870, 200, 56, '是 / 否 二分类');
  b += edge(id, [[R, 898], [R, 953]]);
  b += pill(R, 975, 200, 44, '输出：是 / 否', { kind: 'accent-term' });
  b += edge(id, [[R - 100, 975], [C, 975], [C, 908]], { dashed: true });
  b += tag(575, 963, '答“否”：继续提问');
  b += label(R, 1020, sub('确认模式下答“是”：需求确认，退出'));
  return svg(id, W, H, '核心识别决策流程：EEG 数据经预处理和信号质量检查后，先判断任务态或空闲态，空闲态不输出；任务态再分为需求类和应答类，应答类直接进行是否分类并输出；需求类进行四加一分类，确定则输出语句，紧急语句同时报警，无法确定则进入确认模式，由照护者提问、使用者答是或否。', b);
}

// ───────────────────────── 图 3 确认模式交互时序 ─────────────────────────
function fig3() {
  const id = 'f3';
  const U = 150, S = 450, Cg = 750, W = 900, H = 640;
  let b = '';
  [[U, '使用者'], [S, '系统'], [Cg, '照护者']].forEach(([x, n]) => {
    b += `<line x1="${x}" y1="56" x2="${x}" y2="600" class="fg-life"/>`;
    b += box(x, 36, 140, 40, n, { kind: n === '系统' ? 'accent' : '' });
  });
  b += edge(id, [[U, 110], [S - 2, 110]]);
  b += tag(300, 96, '① 言语想象需求（信号不清或为语料外）');
  b += box(S, 160, 280, 38, '② 判为“无法确定”，切换为是/否模型', { kind: 'note' });
  b += edge(id, [[S, 220], [Cg - 2, 220]]);
  b += tag(600, 206, '③ 提示“请向使用者提问”');
  b += tag(600, 236, '＋显示 Top-2 候选，如“我饿了？”', { kind: 'improve' });
  b += edge(id, [[Cg, 285], [U + 2, 285]]);
  b += tag(600, 271, '④ “你是不是想……？”');
  b += edge(id, [[Cg, 340], [S + 2, 340]], { kind: 'improve' });
  b += tag(600, 326, '⑤ 点击“开始作答”', { kind: 'improve' });
  b += tag(600, 354, '锁定作答时间窗', { kind: 'improve' });
  b += edge(id, [[U, 400], [S - 2, 400]]);
  b += tag(300, 386, '⑥ 言语想象“是”或“否”（新数据）');
  b += edge(id, [[S, 455], [Cg - 2, 455]]);
  b += tag(600, 441, '⑦ 播报结果：是 / 否');
  // 分支框
  b += `<rect x="60" y="482" width="780" height="110" class="fg-frame"/>`;
  b += `<path d="M60 482 H124 V498 L114 506 H60 Z" class="fg-frame-tab"/>`;
  b += `<text x="70" y="494" class="fg-ts" dominant-baseline="central">分支</text>`;
  b += label(84, 524, sub('[答“否”]'), { anchor: 'start' });
  b += edge(id, [[Cg, 524], [U + 2, 524]], { dashed: true });
  b += tag(600, 512, '照护者继续提问（回到 ④）');
  b += `<line x1="60" y1="546" x2="840" y2="546" class="fg-divider"/>`;
  b += label(84, 569, sub('[答“是”]'), { anchor: 'start' });
  b += box(S, 569, 320, 32, '需求确认 · 记录标签 · 退出确认模式', { kind: 'note' });
  b += label(S, 620, sub('无人操作超时：系统自动退出确认模式，回到自由识别'));
  return svg(id, W, H, '确认模式交互时序：系统判为无法确定后提示照护者提问并给出候选，照护者提问后点击开始作答，使用者言语想象是或否，系统播报结果；答否则继续提问，答是则确认需求并退出确认模式。', b);
}

// ───────────────────────── 图 4 系统运行状态 ─────────────────────────
function fig4() {
  const id = 'f4';
  const W = 980, H = 420;
  let b = '';
  b += `<circle cx="130" cy="34" r="7" class="fg-dot"/>`;
  b += edge(id, [[130, 41], [130, 92]]);
  b += tag(138, 66, '开机', { anchor: 'start' });
  b += box(130, 130, 200, 72, ['信号检查 / 暂停', sub('提示调整电极，不输出')], { kind: 'improve' });
  b += box(490, 130, 220, 72, ['自由识别模式', sub('监测任务态，识别需求或是/否')], { kind: 'accent' });
  b += box(850, 130, 200, 72, ['确认模式', sub('只识别 是 / 否')]);
  b += box(490, 330, 220, 72, ['紧急报警', sub('声光报警 · 推送 · 持续提醒')], { kind: 'crit' });
  b += edge(id, [[230, 115], [378, 115]]);
  b += tag(305, 103, '信号合格');
  b += edge(id, [[380, 147], [232, 147]]);
  b += tag(305, 163, '信号异常');
  b += edge(id, [[600, 115], [748, 115]]);
  b += tag(675, 103, '无法确定');
  b += tag(675, 85, '＋照护者手动提问', { kind: 'improve' });
  b += edge(id, [[750, 147], [602, 147]]);
  b += tag(675, 163, '答“是” / 超时');
  b += tag(675, 181, '照护者结束');
  b += curve(id, 'M 825 94 C 825 46, 875 46, 875 92');
  b += tag(850, 34, '答“否”：继续提问');
  b += curve(id, 'M 465 94 C 465 46, 515 46, 515 92');
  b += tag(490, 34, '输出结果，不应期后继续');
  b += edge(id, [[470, 166], [470, 292]], { kind: 'crit' });
  b += tag(462, 230, '识别到 P0 语句', { anchor: 'end', kind: 'crit' });
  b += edge(id, [[510, 294], [510, 168]]);
  b += tag(518, 230, '照护者到场确认', { anchor: 'start' });
  b += edge(id, [[850, 166], [850, 395], [130, 395], [130, 168]], { dashed: true });
  b += tag(700, 409, '信号异常');
  return svg(id, W, H, '系统运行状态：信号检查与暂停、自由识别模式、确认模式和紧急报警四种状态之间的切换条件。', b);
}

// ───────────────────────── 图 5 数据闭环 ─────────────────────────
function fig5() {
  const id = 'f5';
  const W = 1000, H = 300;
  let b = '';
  b += box(140, 70, 190, 60, ['日常使用', sub('自由识别 + 确认模式')], { kind: 'accent' });
  b += box(420, 70, 190, 60, ['确认结果自动标注', sub('答“是” = 带标签样本')]);
  b += box(700, 70, 190, 60, ['数据平台汇聚', sub('脱敏 · 质控 · 入库')]);
  b += box(700, 250, 190, 60, ['模型再训练', sub('个人模型 + 公共模型')]);
  b += box(420, 250, 190, 60, ['评估后灰度部署', sub('版本管理 · 可回退')]);
  b += box(895, 160, 180, 60, ['下一期语料选择', sub('依据真实语料外需求')], { kind: 'improve' });
  b += edge(id, [[235, 70], [323, 70]]);
  b += tag(279, 56, '照护者确认');
  b += edge(id, [[515, 70], [603, 70]]);
  b += tag(559, 56, '样本 + 标签');
  b += edge(id, [[700, 100], [700, 218]]);
  b += tag(706, 160, '定期 / 每期', { anchor: 'start' });
  b += edge(id, [[605, 250], [517, 250]]);
  b += tag(561, 236, '离线评估通过');
  b += edge(id, [[325, 250], [140, 250], [140, 102]]);
  b += tag(232, 236, '更新模型');
  b += edge(id, [[795, 70], [895, 70], [895, 128]], { kind: 'improve' });
  b += tag(845, 56, '语料外需求', { kind: 'improve' });
  b += `<text x="420" y="160" class="fg-big" text-anchor="middle" dominant-baseline="central">数据闭环</text>`;
  return svg(id, W, H, '数据闭环：日常使用中确认的结果自动成为带标签样本，汇聚到数据平台后用于模型再训练，评估通过后灰度部署回设备；确认过程中问到的语料外需求用于下一期语料选择。', b);
}

// ───────────────────────── 图 6 系统架构 ─────────────────────────
function fig6() {
  const id = 'f6';
  const W = 1000, H = 500;
  let b = '';
  b += label(115, 70, '采集端', { cls: 'fg-th' });
  b += box(115, 120, 150, 76, ['EEG 采集设备', sub('电极 · 放大器'), sub('无线 / 有线传输')]);
  b += `<rect x="250" y="40" width="340" height="340" rx="12" class="fg-group"/>`;
  b += label(420, 64, '实时识别引擎', { cls: 'fg-th' });
  b += label(420, 84, sub('床旁主机 / 边缘设备'));
  b += box(420, 125, 260, 44, '预处理与分窗');
  b += box(420, 187, 260, 44, '信号质量门控', { kind: 'improve' });
  b += box(420, 255, 260, 56, ['识别模型', sub('任务/空闲 · 分组 · 4+1 · 是/否')], { kind: 'accent' });
  b += box(420, 329, 260, 56, ['交互决策', sub('状态机 · 置信度策略 · 报警')]);
  b += edge(id, [[420, 147], [420, 165]]);
  b += edge(id, [[420, 209], [420, 227]]);
  b += edge(id, [[420, 283], [420, 301]]);
  b += edge(id, [[190, 125], [290, 125]]);
  b += tag(220, 111, '原始 EEG');
  b += label(830, 100, '应用端', { cls: 'fg-th' });
  b += box(830, 150, 230, 52, ['使用者侧屏幕', sub('大字显示 · 语音播报')]);
  b += box(830, 240, 230, 52, ['护士站 / 家属手机', sub('消息与紧急报警推送')]);
  b += box(830, 329, 230, 52, ['照护端 App', sub('候选提示 · 开始作答')]);
  b += edge(id, [[550, 329], [715, 329]]);
  b += `<path d="M650 329 V150" class="fg-edge"/>`;
  b += edge(id, [[650, 150], [715, 150]]);
  b += edge(id, [[650, 240], [715, 240]]);
  b += tag(600, 315, '识别结果');
  b += edge(id, [[830, 355], [830, 410], [420, 410], [420, 359]], { dashed: true });
  b += tag(625, 396, '开始作答 · 手动提问 · 解除报警');
  b += box(680, 455, 380, 50, ['数据平台', sub('日志 · 标注 · 训练 · 模型版本管理')]);
  b += edge(id, [[300, 380], [300, 445], [488, 445]]);
  b += tag(394, 431, '日志 + 确认标签（脱敏）');
  b += edge(id, [[490, 466], [270, 466], [270, 382]]);
  b += tag(380, 482, '模型更新');
  return svg(id, W, H, '系统架构：EEG 采集设备把原始 EEG 数据送入床旁实时识别引擎，经预处理、信号质量门控、识别模型和交互决策后，把结果推送到使用者屏幕、护士站和照护端；照护端的操作回传给引擎；引擎把脱敏日志和确认标签上传数据平台，数据平台下发模型更新。', b);
}

// ───────────────────────── 图 7 单期研发流程 ─────────────────────────
function fig7() {
  const id = 'f7';
  const W = 1000, H = 600;
  const rows = [
    { y: 100, stage: '定义', a: ['① 语料与范式定义', '语料 · 言语想象指导语 · 范式'], b: ['② 采集方案与伦理审查', '被试标准 · 知情同意 · 数据安全'], g: ['G1 方案评审', '未通过：修改方案'] },
    { y: 220, stage: '数据', a: ['③ 数据采集', '健康被试 → 目标使用者'], b: ['④ 数据质控与预处理', '坏导 · 伪迹 · 不合格试次剔除'], g: ['G2 数据评审', '未通过：补采数据'] },
    { y: 340, stage: '模型', a: ['⑤ 模型开发与离线评估', '四级模型 · 阈值标定'], b: ['⑥ 在线闭环测试', '伪在线回放 → 实时在线'], g: ['G3 性能评审', '未通过：返回 ③ 或 ⑤'] },
    { y: 460, stage: '交付', a: ['⑦ 系统集成与可用性测试', '实时引擎 · 照护端联调'], b: ['⑧ 场景验证', '真实病房 / 居家试用'], g: ['G4 发布评审', '未通过：修复后复验'] },
  ];
  let b = '';
  rows.forEach((r, i) => {
    const y = r.y;
    b += `<rect x="26" y="${y - 18}" width="88" height="36" rx="18" class="fg-stage"/>`;
    b += label(70, y, r.stage, { cls: 'fg-th' });
    b += box(270, y, 210, 64, [r.a[0], sub(r.a[1])]);
    b += box(530, y, 210, 64, [r.b[0], sub(r.b[1])]);
    b += edge(id, [[375, y], [423, y]]);
    b += edge(id, [[635, y], [691, y]]);
    b += dia(735, y, 84, 56, r.g[0].slice(0, 2), { kind: 'gate' });
    b += label(790, y - 10, r.g[0].slice(3), { cls: 'fg-t fg-strong', anchor: 'start' });
    b += label(790, y + 10, sub(r.g[1]), { anchor: 'start' });
    if (i < rows.length - 1) {
      b += edge(id, [[735, y + 28], [735, y + 60], [270, y + 60], [270, y + 86]]);
      b += tag(741, y + 46, '通过', { anchor: 'start' });
    }
  });
  b += edge(id, [[735, 488], [735, 528]]);
  b += tag(741, 506, '通过', { anchor: 'start' });
  b += pill(735, 550, 160, 40, '发布本期语料包', { kind: 'accent-term' });
  b += edge(id, [[815, 550], [970, 550], [970, 40], [270, 40], [270, 66]], { dashed: true });
  b += tag(620, 24, '下一期：复用平台、数据与模型');
  return svg(id, W, H, '单期研发流程：定义、数据、模型、交付四个阶段共八个环节，每个阶段末设评审门，通过后进入下一阶段，发布后数据与经验进入下一期。', b);
}

// ───────────────────────── 图 8 五期路线图 ─────────────────────────
function fig8() {
  const id = 'f8';
  const W = 1000, H = 430, x0 = 160, x1 = 975, units = 12.5;
  const X = (u) => +(x0 + ((x1 - x0) * u) / units).toFixed(1);
  const segNames = ['定义', '数据', '模型', '验证'];
  const phases = [
    { name: '第一期', start: 0, segs: [0.75, 1.5, 1.5, 1.25], text: '语料包 1：手脚麻 · 饿了 · 头痛 · 快来人' },
    { name: '第二期', start: 3.75, segs: [0.5, 0.75, 0.75, 0.75], text: '语料包 2：坐起来 · 休息 · 呼吸困难 · 冷' },
    { name: '第三期', start: 5.75, segs: [0.5, 0.75, 0.75, 0.75], text: '语料包 3：吸痰 · 痒 · 洗澡 · 太吵' },
    { name: '第四期', start: 7.75, segs: [0.5, 0.75, 0.75, 0.75], text: '语料包 4：按摩 · 刺眼 · 大便 · 关门' },
    { name: '第五期', start: 9.75, segs: [0.5, 0.75, 0.75, 0.75], text: '语料包 5：探望致谢 · 电视 · 肚子疼 · 透气' },
  ];
  const milestones = [
    [3.75, '平台 MVP · 是/否 v1'],
    [5.75, '异步自主模式'],
    [7.75, '数据闭环 · 在线自适应'],
    [9.75, '跨被试预训练'],
    [12.5, '语料包切换'],
  ];
  let b = '';
  // 图例
  let lx = x0;
  segNames.forEach((n, i) => {
    b += `<rect x="${lx}" y="16" width="20" height="12" rx="2" class="fg-seg s${i + 1}"/>`;
    b += `<text x="${lx + 26}" y="22" class="fg-ts" dominant-baseline="central">${n}</text>`;
    lx += 76;
  });
  b += `<polygon points="${lx + 6},16 ${lx + 12},22 ${lx + 6},28 ${lx},22" class="fg-mile"/>`;
  b += `<text x="${lx + 20}" y="22" class="fg-ts" dominant-baseline="central">平台里程碑</text>`;
  // 网格线：每期开始处
  phases.slice(1).forEach((p) => (b += `<line x1="${X(p.start)}" y1="96" x2="${X(p.start)}" y2="388" class="fg-grid"/>`));
  // 平台行
  const py = 80;
  b += label(24, py, '平台与公共能力', { cls: 'fg-th', anchor: 'start' });
  b += `<rect x="${x0}" y="${py - 6}" width="${x1 - x0}" height="12" rx="6" class="fg-plat"/>`;
  milestones.forEach(([u, t], i) => {
    const x = X(u);
    b += `<polygon points="${x},${py - 9} ${x + 9},${py} ${x},${py + 9} ${x - 9},${py}" class="fg-mile"/>`;
    b += tag(i === milestones.length - 1 ? x : x, py - 22, t, { anchor: i === milestones.length - 1 ? 'end' : 'middle' });
  });
  // 各期
  phases.forEach((p, i) => {
    const y = 150 + i * 55;
    b += label(24, y, p.name, { cls: 'fg-th', anchor: 'start' });
    let u = p.start;
    p.segs.forEach((len, k) => {
      b += `<rect x="${X(u)}" y="${y - 8}" width="${(X(u + len) - X(u)).toFixed(1)}" height="16" class="fg-seg s${k + 1}"/>`;
      u += len;
    });
    const sx = X(p.start), ex = X(u);
    const fits = sx + textWidth(p.text, 12) <= x1;
    b += tag(fits ? sx : ex, y - 20, p.text, { anchor: fits ? 'start' : 'end' });
  });
  b += edge(id, [[x0, 404], [x1, 404]]);
  b += tag((x0 + x1) / 2, 420, '时间（示意：相邻两期交叠推进，具体周期按团队资源排定）');
  return svg(id, W, H, '五期路线图：第一期周期最长，负责建成平台；之后每期在上一期进入验证时启动，形成交叠推进；平台层依次完成平台 MVP、异步自主模式、数据闭环、跨被试预训练和语料包切换。', b);
}

// 图的样式：只用 CSS 变量，HTML 与 PNG 渲染共用
const FIG_CSS = `
.fg{display:block;width:100%;height:auto;font-family:var(--font-body);overflow:visible}
.fg text{font-family:var(--font-body)}
.fg-t{font-size:14px;fill:var(--ink);font-weight:500}
.fg-strong{font-weight:700}
.fg-ts{font-size:12px;fill:var(--muted);font-weight:400}
.fg-ts.is-improve{fill:var(--improve);font-weight:500}
.fg-th{font-size:14px;fill:var(--ink);font-weight:700}
.fg-big{font-size:22px;fill:var(--line-strong);font-weight:700;letter-spacing:.2em}
.fg-lbl{font-size:12px;fill:var(--muted);stroke:var(--fig-bg);stroke-width:5px;stroke-linejoin:round;paint-order:stroke}
.fg-lbl.is-improve{fill:var(--improve);font-weight:500}
.fg-lbl.is-crit{fill:var(--crit);font-weight:500}
.fg-box{fill:var(--fig-bg);stroke:var(--line-strong);stroke-width:1.2}
.fg-box.is-improve{fill:var(--improve-soft);stroke:var(--improve);stroke-dasharray:5 3}
.fg-box.is-crit{fill:var(--crit-soft);stroke:var(--crit);stroke-width:1.6}
.fg-box.is-accent{fill:var(--accent-soft);stroke:var(--accent);stroke-width:1.6}
.fg-box.is-term{fill:var(--surface-2);stroke:var(--line-strong)}
.fg-box.is-accent-term{fill:var(--accent);stroke:var(--accent)}
.fg-box.is-accent-term + text{fill:var(--on-accent);font-weight:700}
.fg-box.is-note{fill:var(--surface-2);stroke:var(--line)}
.fg-dia{fill:var(--fig-bg);stroke:var(--line-strong);stroke-width:1.2}
.fg-dia.is-improve{fill:var(--improve-soft);stroke:var(--improve);stroke-dasharray:5 3}
.fg-dia.is-gate{fill:var(--warn-soft);stroke:var(--warn)}
.fg-edge{fill:none;stroke:var(--edge);stroke-width:1.5}
.fg-edge.is-improve{stroke:var(--improve)}
.fg-edge.is-crit{stroke:var(--crit)}
.fg-edge.is-dashed{stroke-dasharray:6 4}
.fg-head{fill:var(--edge)}
.fg-head.is-improve{fill:var(--improve)}
.fg-head.is-crit{fill:var(--crit)}
.fg-lane{fill:var(--fig-bg)}
.fg-lane.is-alt{fill:var(--surface-2)}
.fg-life{stroke:var(--line-strong);stroke-width:1.2;stroke-dasharray:4 4}
.fg-frame{fill:none;stroke:var(--line-strong);stroke-width:1.2}
.fg-frame-tab{fill:var(--surface-2);stroke:var(--line-strong);stroke-width:1.2}
.fg-divider{stroke:var(--line-strong);stroke-width:1;stroke-dasharray:5 4}
.fg-dot{fill:var(--ink)}
.fg-group{fill:var(--surface-2);stroke:var(--line-strong);stroke-width:1.2;stroke-dasharray:2 3}
.fg-stage{fill:var(--surface-2);stroke:var(--line)}
.fg-grid{stroke:var(--line);stroke-width:1;stroke-dasharray:3 4}
.fg-plat{fill:var(--surface-2);stroke:var(--line-strong)}
.fg-mile{fill:var(--accent)}
.fg-seg{fill:var(--accent)}
.fg-seg.s1{fill-opacity:.2}.fg-seg.s2{fill-opacity:.42}.fg-seg.s3{fill-opacity:.66}.fg-seg.s4{fill-opacity:.95}
`;

const figures = { fig1, fig2, fig3, fig4, fig5, fig6, fig7, fig8 };
module.exports = { figures, FIG_CSS, textWidth };

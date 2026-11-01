'use strict';
// 产品图 PPT（docs/产品图.pptx）：“硬件系统 · 组成与数据流转”，两页。版式、字体、配色与主方案 PPT 一致，主方案不受影响。
// 左：使用场景示意图（底图 docs/产品图/12-使用场景底图-竖版.png、13-使用场景底图-横版.png，各用一页；标注用 PPT 原生形状画在底图上）；
// 右：系统连接图（各系统的部件清单；每个传输方向一支箭头，旁边用色块标出传什么、怎么传；
// 总控系统分本地解码、云端解码两种方案，云端链路为虚线）。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const OUT = path.join(__dirname, '..', '产品图.pptx');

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

// ───────── 系统连接图（只画物理部件和它们之间的连接，不画内部算法），从 X0 画到右边距 ─────────
function systemDiagram(s, X0) {
  // 每个系统一个大框：标题 + 部件清单；每个传输方向单独一支箭头，旁边用色块列出传什么（数据 / 指令）和怎么传（连接方式）
  const XR = SW - M, W2 = XR - X0;
  const frame = (x, y, w, h, o = {}) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: K.white }, line: { color: o.color || K.line, width: o.lw || 1.25, dashType: o.dash ? 'dash' : 'solid' } });
  const block = (x, y, w, h, title, rows, o = {}) => s.addText([
    { text: title, options: { fontSize: o.size || 14, bold: true, color: K.ink, breakLine: rows.length > 0 } },
    ...rows.map((t, i) => ({ text: t, options: { fontSize: 11.5, color: K.ink, breakLine: i < rows.length - 1 } })),
  ], { x, y, w, h, fontFace: FONT, align: 'center', valign: o.valign || 'middle', margin: 0, lineSpacingMultiple: 1.12, isTextBox: true });
  // 色块：data 数据（蓝）、cmd 指令（橙）、link 连接方式（灰）
  const TAG = { data: { fill: 'DCE8F8', color: '1D4E8F' }, cmd: { fill: 'FBE6C8', color: '7A4E08' }, link: { fill: 'E6E9ED', color: '4A5664' } };
  const tw = (t) => [...t].reduce((a, c) => a + (/[\u0000-\u00ff]/.test(c) ? 0.077 : 0.148), 0) + 0.2;
  const TH = 0.25, TG = 0.06;
  const chip = (x, y, t, kind) => s.addText(t, { shape: pres.shapes.RECTANGLE, x, y, w: tw(t), h: TH, fill: { color: TAG[kind].fill }, line: { color: TAG[kind].fill, width: 0.5 },
    fontFace: FONT, fontSize: 10.5, bold: kind !== 'link', color: TAG[kind].color, align: 'center', valign: 'middle', margin: 0 });
  // 单向箭头：在 x 处从 y1 指向 y2（向上或向下），旁边一列色块 [[文字, 类型], ...]
  const arrow = (x, yTop, yBot, dir, tags, o = {}) => {
    s.addShape(pres.shapes.LINE, { x, y: yTop, w: 0, h: yBot - yTop, line: { color: K.line, width: 1.5, dashType: o.dash ? 'dash' : 'solid', ...(dir === 'down' ? { endArrowType: 'triangle' } : { beginArrowType: 'triangle' }) } });
    const hh = tags.length * TH + (tags.length - 1) * TG;
    let y = (yTop + yBot) / 2 - hh / 2;
    tags.forEach(([t, k]) => { chip(x + 0.1, y, t, k); y += TH + TG; });
  };
  const ENGINE = '自研「思语」解码引擎';

  // 第一行：① 采集系统、云服务器（可选，虚线）
  const yA = 1.15, hA = 0.85, wC = Math.max(2.0, W2 * 0.3), wA = W2 - wC - 0.4;
  frame(X0, yA, wA, hA);
  block(X0 + 0.12, yA + 0.05, wA - 0.24, hA - 0.1, '① 采集系统（电极帽）', ['10-20 标准电极帽 ＋ 脑电放大器 ＋', '蓝牙发射模块 ＋ 锂电池']);
  const xC = X0 + wA + 0.4;
  frame(xC, yA, wC, hA, { dash: true, lw: 1 });
  block(xC + 0.12, yA + 0.05, wC - 0.24, hA - 0.1, '云服务器（可选）', ['GPU 计算服务器']);

  // 第二行：② 总控系统（推车式一体机），内含方案 A、方案 B
  const yB = yA + hA + 0.9, hB = 1.6;
  frame(X0, yB, W2, hB);
  block(X0 + 0.12, yB + 0.09, W2 - 0.24, 0.76, '② 总控系统（推车式一体机）', ['解码主机（工控机）＋ 按键操作台 ＋ 蓝牙接收模块 ＋', 'Wi-Fi 热点模块 ＋ 4G/5G 通信模组（含天线）'], { valign: 'top' });
  const yS = yB + 0.94, hS = hB - 1.06, wS = (W2 - 0.24 - 0.15) / 2, xSB = X0 + 0.12 + wS + 0.15;
  frame(X0 + 0.12, yS, wS, hS, { lw: 1, color: K.edge });
  block(X0 + 0.18, yS + 0.03, wS - 0.12, hS - 0.06, '方案 A · 本地解码', [`本地部署${ENGINE}`], { size: 12.5 });
  frame(xSB, yS, wS, hS, { lw: 1, color: K.edge, dash: true });
  block(xSB + 0.06, yS + 0.03, wS - 0.12, hS - 0.06, '方案 B · 云端解码', [`云端部署${ENGINE}`], { size: 12.5 });

  // ① ⇄ ②：蓝牙
  const g1 = yA + hA, g2 = yB;
  arrow(X0 + 0.3, g1, g2, 'down', [['脑电数据', 'data'], ['设备状态', 'data'], ['蓝牙 5.x', 'link']]);
  arrow(X0 + 1.55, g1, g2, 'up', [['采集指令', 'cmd'], ['蓝牙 5.x', 'link']]);
  // 云服务器 ⇄ ②：4G/5G（虚线）
  arrow(xC + 0.08, g1, g2, 'up', [['脑电数据', 'data'], ['4G/5G', 'link']], { dash: true });
  arrow(XR - 0.92, g1, g2, 'down', [['解码结果', 'data'], ['4G/5G', 'link']], { dash: true });

  // 第三行：③ 监测主控屏（医护端）——装在一体机上、内部有线连接，紧接在总控系统下面
  // 第四行：④ 沟通交互屏（使用者端）——链路的最后一环；② → ④ 的箭头从右侧绕过 ③ 直达（Wi-Fi，不经过 ③）
  const a4 = XR - 1.38, g3 = yB + hB;
  const yD = g3 + 0.9, hD = 0.66, wD3 = a4 - 0.25 - X0;
  frame(X0, yD, wD3, hD);
  block(X0 + 0.12, yD + 0.04, wD3 - 0.24, hD - 0.08, '③ 监测主控屏 · 医护端', ['触摸显示屏 ＋ 视频 / 触摸接口']);
  arrow(X0 + 0.3, g3, yD, 'down', [['实时脑电', 'data'], ['解码结果', 'data'], ['视频线', 'link']]);
  arrow(X0 + 1.55, g3, yD, 'up', [['操控指令', 'cmd'], ['USB 线', 'link']]);
  const yE = yD + hD + 0.22, hE = 0.66;
  frame(X0, yE, W2, hE);
  block(X0 + 0.12, yE + 0.04, W2 - 0.24, hE - 0.08, '④ 沟通交互屏 · 使用者端', ['沟通显示屏 ＋ 提示扬声器 ＋ Wi-Fi 接收模块 ＋ 落地摇臂支架']);
  arrow(a4, g3, yE, 'down', [['解码结果', 'data'], ['提示音', 'data'], ['Wi-Fi 局域网', 'link']]);

  // 图例：放在标题行右侧
  const legend = [['数据', 'data'], ['指令', 'cmd'], ['连接方式', 'link']];
  const note = '虚线：可选的云端链路', nw = 2.0;
  let lx = XR - nw - legend.reduce((a, [t]) => a + tw(t) + 0.12, 0);
  const yL = 0.66 - TH / 2;
  legend.forEach(([t, k]) => { chip(lx, yL, t, k); lx += tw(t) + 0.12; });
  s.addText(note, { x: lx + 0.04, y: yL, w: nw - 0.04, h: TH, fontFace: FONT, fontSize: 10.5, color: K.muted, valign: 'middle', margin: 0 });
}

// ───────── 使用场景示意图：底图 + PPT 原生标注（系统标签、色块、箭头、图标都能直接改字、挪位置）─────────
// 底图是不带标注的原图（docs/产品图/12、13）；标注仿照原先带标注的版本（10、11）重画。
// 坐标一律按底图像素给出（竖版 1086×1448、横版 1672×941），em 是字号（以像素计），画的时候按图片在页面上的位置和缩放换算。
// 标注与底图在 finish() 里编成一组，整组可一起移动；双击进组即可改单个标注。
const SC = {
  navy: '0E2546', rim: '9FD8FF', glow: '3FA9FF', num: '0B1F45', ink: '15305A',
  // 色块：data 传的数据（蓝）、cmd 指令（黄）、link 连接方式（灰）——与右侧框图的图例同一套含义
  data: { fill: '0A5FD6', line: '86C5FF', color: 'FFFFFF', bold: true, glow: '2E8BFF' },
  cmd: { fill: 'FEE195', line: 'F2B035', color: '5C3A00', bold: true, glow: 'F5A300' },
  link: { fill: '4A5566', alpha: 12, line: 'C5CFDC', color: 'FFFFFF', bold: false },
  // 连线：solid 指向设备 / 有线（白芯蓝光）、dash 无线或网络（蓝虚线）、cmd 指令（黄虚线）、thin 细括线
  stroke: {
    solid: { color: 'E2F2FF', w: 3, glow: ['1E88FF', 7, 0.85] },
    dash: { color: '3E9EFF', w: 2.4, dash: 'dash', glow: ['1E88FF', 5, 0.5] },
    cmd: { color: 'FFC53D', w: 2.4, dash: 'dash', glow: ['F59E00', 5, 0.5] },
    thin: { color: '7CC0FF', w: 1.4 },
  },
  cloud: '5EB8FA', // 云朵的占位填充色，finish() 里换成上浅下深的渐变
};
const SCENE_NAME = '使用场景图';

function sceneOverlay(s, P, draw) {
  const L = (px) => px * P.k; // 像素 → 英寸
  const X = (px) => P.x + px * P.k;
  const Y = (py) => P.y + (py - P.top) * P.k;
  const pt = (px) => px * P.k * 72; // 像素 → 磅
  const lw = (px) => Math.max(0.5, pt(px));
  const glow = (color, blurPx, opacity) => ({ type: 'outer', color, blur: pt(blurPx), offset: 0.001, angle: 0, opacity });
  let n = 0;
  const name = (t) => `标注 ${++n} ${t}`;
  const runs = (lines, em, bold) => lines.map((t, i) => {
    const [text, size, b] = Array.isArray(t) ? t : [t, em, bold];
    return { text, options: { fontSize: pt(size), bold: b, breakLine: i < lines.length - 1 } };
  });
  const box = ([x0, y0, x1, y1]) => ({ x: X(x0), y: Y(y0), w: L(x1 - x0), h: L(y1 - y0) });

  const o = {
    // 深蓝面板（发光描边），可带文字：o.text = [行...]，o.left = 文字左缩进（像素）
    panel(b, label, opt = {}) {
      const base = {
        ...box(b), rectRadius: L(opt.r || 10), fill: { color: opt.fill || SC.navy, transparency: opt.alpha ?? 8 },
        line: { color: opt.line || SC.rim, width: lw(opt.lw || 2) }, shadow: opt.glow === false ? undefined : glow(SC.glow, 8, 0.55),
        objectName: name(label),
      };
      if (!opt.text) return s.addShape(pres.shapes.ROUNDED_RECTANGLE, base);
      s.addText(runs(opt.text, opt.em, opt.bold ?? true), {
        shape: pres.shapes.ROUNDED_RECTANGLE, ...base, fontFace: FONT, color: 'FFFFFF', align: opt.align || 'left', valign: opt.valign || 'middle',
        margin: [pt(opt.left || 0), 0, 0, pt(opt.top || 0)], wrap: false, ...(opt.pitch ? { lineSpacing: pt(opt.pitch) } : {}),
      });
    },
    // 白底圆形序号
    badge(cx, cy, r, num) {
      s.addText(String(num), {
        shape: pres.shapes.OVAL, x: X(cx - r), y: Y(cy - r), w: L(2 * r), h: L(2 * r), fill: { color: 'FFFFFF' }, line: { color: 'D6ECFF', width: lw(1.2) },
        fontFace: FONT, fontSize: pt(r * 1.45), bold: true, color: SC.num, align: 'center', valign: 'middle', margin: 0, objectName: name(`序号 ${num}`),
      });
    },
    // 系统标签：深蓝面板 + 序号 + 标题
    label(b, num, title, em) {
      const [x0, y0, , y1] = b, r = (y1 - y0) * 0.34;
      o.panel(b, `${num} ${title}`, { text: [title], em, left: 30 + r + 17 });
      o.badge(x0 + 30, (y0 + y1) / 2, r, num);
    },
    // 色块
    chip(b, kind, lines, em, opt = {}) {
      const c = SC[kind];
      s.addText(runs(lines, em, c.bold), {
        shape: pres.shapes.ROUNDED_RECTANGLE, ...box(b), rectRadius: L(opt.r || 7),
        fill: { color: c.fill, transparency: c.alpha || 0 }, line: { color: c.line, width: lw(1.4) }, shadow: c.glow ? glow(c.glow, 6, 0.5) : undefined,
        fontFace: FONT, color: c.color, align: opt.align || 'center', valign: 'middle', margin: opt.align === 'left' ? [pt(opt.pad || 16), 0, 0, 0] : 0,
        wrap: false, ...(lines.length > 1 ? { lineSpacing: pt(opt.pitch || em * 1.42) } : {}), objectName: name(lines.join('')),
      });
    },
    // 无底框的文字
    text(b, lines, em, opt = {}) {
      s.addText(runs(lines, em, opt.bold ?? true), {
        ...box(b), fontFace: FONT, color: opt.color || SC.ink, align: opt.align || 'center', valign: 'middle', margin: 0, wrap: false,
        ...(lines.length > 1 ? { lineSpacing: pt(opt.pitch || em * 1.35) } : {}), objectName: name(lines.join('')),
      });
    },
    // 折线（拐角为圆角），默认末端带箭头；pts 为 [[x, y], ...]
    path(pts, style = 'solid', opt = {}) {
      const st = SC.stroke[style];
      const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
      let [bx0, by0, bx1, by1] = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
      if (bx1 - bx0 < 4) [bx0, bx1] = [(bx0 + bx1) / 2 - 2, (bx0 + bx1) / 2 + 2];
      if (by1 - by0 < 4) [by0, by1] = [(by0 + by1) / 2 - 2, (by0 + by1) / 2 + 2];
      const rel = (p) => ({ x: L(p[0] - bx0), y: L(p[1] - by0) });
      const out = [rel(pts[0])];
      for (let i = 1; i < pts.length - 1; i++) {
        const [a, c, d] = [pts[i - 1], pts[i], pts[i + 1]];
        const d1 = Math.hypot(c[0] - a[0], c[1] - a[1]), d2 = Math.hypot(d[0] - c[0], d[1] - c[1]);
        const r = Math.min(opt.r ?? 9, d1 / 2, d2 / 2);
        out.push(rel([c[0] + ((a[0] - c[0]) * r) / d1, c[1] + ((a[1] - c[1]) * r) / d1]));
        const q = rel(c);
        out.push({ ...rel([c[0] + ((d[0] - c[0]) * r) / d2, c[1] + ((d[1] - c[1]) * r) / d2]), curve: { type: 'quadratic', x1: q.x, y1: q.y } });
      }
      out.push(rel(pts[pts.length - 1]));
      s.addShape(pres.shapes.CUSTOM_GEOMETRY, {
        ...box([bx0, by0, bx1, by1]), points: out,
        line: { color: st.color, width: lw(st.w), dashType: st.dash, endArrowType: opt.arrow === false ? undefined : 'triangle' },
        shadow: st.glow ? glow(...st.glow) : undefined, objectName: name(opt.label || '连线'),
      });
    },
    // 蓝色圆形图标底
    disc(cx, cy, r, label) {
      s.addShape(pres.shapes.OVAL, {
        x: X(cx - r), y: Y(cy - r), w: L(2 * r), h: L(2 * r), fill: { color: '1590F5' }, line: { color: 'A8DEFF', width: lw(1.6) },
        shadow: glow(SC.glow, 7, 0.7), objectName: name(label),
      });
    },
    // 白色线条图形（按 24×24 的图标网格给点，u 为每格像素；segs 为若干段折线，arcs 为圆弧 [cx, cy, R, 起始角, 扫过角]）
    glyph(cx, cy, u, segs, arcs, label, cxu = 12, cyu = 12) {
      const pts = [];
      const g = (px, py) => ({ x: L((px - cxu + 12) * u), y: L((py - cyu + 12) * u) });
      segs.forEach((seg) => seg.forEach(([px, py], i) => pts.push({ ...g(px, py), ...(i === 0 ? { moveTo: true } : {}) })));
      arcs.forEach(([ax, ay, R, st, sw]) => {
        const a = (st * Math.PI) / 180;
        pts.push({ ...g(ax + R * Math.cos(a), ay + R * Math.sin(a)), moveTo: true });
        pts.push({ x: 0, y: 0, curve: { type: 'arc', wR: L(R * u), hR: L(R * u), stAng: st, swAng: sw } });
      });
      s.addShape(pres.shapes.CUSTOM_GEOMETRY, {
        x: X(cx - 12 * u), y: Y(cy - 12 * u), w: L(24 * u), h: L(24 * u), points: pts,
        line: { color: 'FFFFFF', width: lw(2.1 * u) }, objectName: name(label),
      });
    },
    bluetooth(cx, cy, r) {
      o.disc(cx, cy, r, '蓝牙图标');
      o.glyph(cx, cy, r * 0.058, [[[7, 7], [17, 17], [12, 22], [12, 2], [17, 7], [7, 17]]], [], '蓝牙符号');
    },
    wifi(cx, cy, r) {
      o.disc(cx, cy, r, 'Wi-Fi 图标');
      const u = r * 0.05;
      o.glyph(cx, cy, u, [], [[12, 20, 15, 225, 90], [12, 20, 10, 225, 90], [12, 20, 5, 225, 90]], 'Wi-Fi 符号', 12, 13.5);
      s.addShape(pres.shapes.OVAL, { x: X(cx - 1.6 * u), y: Y(cy + 6.5 * u - 1.6 * u), w: L(3.2 * u), h: L(3.2 * u), fill: { color: 'FFFFFF' }, objectName: name('Wi-Fi 符号') });
    },
    // 云服务器图标：渐变云朵 + 右下角的服务器面板
    cloudIcon([x0, y0, x1, y1]) {
      const w = x1 - x0, h = y1 - y0;
      s.addShape(pres.shapes.CLOUD, {
        ...box([x0, y0, x0 + w * 0.8, y1]), fill: { color: SC.cloud }, line: { color: 'C9ECFF', width: lw(2) }, shadow: glow(SC.glow, 10, 0.8), objectName: name('云朵'),
      });
      const sx = x0 + w * 0.5, sy = y0 + h * 0.44, sw = x1 - sx, sh = y1 - sy, rh = sh / 3;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        ...box([sx, sy, x1, y1]), rectRadius: L(6), fill: { color: '0E2A55' }, line: { color: '5FD8FF', width: lw(1.6) }, shadow: glow(SC.glow, 6, 0.6), objectName: name('服务器面板'),
      });
      for (let i = 0; i < 3; i++) {
        const cy = sy + rh * (i + 0.5);
        if (i) s.addShape(pres.shapes.LINE, { x: X(sx + 3), y: Y(sy + rh * i), w: L(sw - 6), h: 0, line: { color: '3FB8E8', width: lw(0.8) }, objectName: name('服务器面板') });
        s.addShape(pres.shapes.LINE, { x: X(sx + sw * 0.14), y: Y(cy), w: L(sw * (0.38 + 0.12 * (i % 2))), h: 0, line: { color: '5FE3FF', width: lw(2.2) }, objectName: name('服务器面板') });
        s.addShape(pres.shapes.OVAL, { x: X(sx + sw * 0.82 - 2.2), y: Y(cy - 2.2), w: L(4.4), h: L(4.4), fill: { color: 'FFFFFF' }, objectName: name('服务器面板') });
      }
    },
  };
  draw(o);
}

// 竖版底图（1086×1448）上的标注
function sceneTall(o) {
  // 四个系统标签，实线指向对应设备
  o.label([29, 172, 330, 224], 1, '采集系统（电极帽）', 24.5);
  o.path([[107, 224], [107, 582]]);
  o.label([410, 68, 635, 120], 3, '监测主控屏', 25);
  o.path([[527, 120], [527, 275]]);
  o.label([574, 494, 889, 546], 2, '总控系统（推车式一体机）', 20);
  o.path([[632, 546], [632, 641], [588, 641]]);
  o.label([664, 775, 905, 826], 4, '沟通交互屏', 25);
  o.path([[703, 826], [703, 890]]);
  o.panel([829, 104, 1055, 248], '云服务器（可选）', { text: ['云服务器（可选）'], em: 22, align: 'center', valign: 'top', top: 12 });
  o.cloudIcon([873, 158, 1012, 238]);

  // ② → ③：实时脑电、解码结果、电极状态（视频线）；③ → ②：操控指令（USB 线）
  o.path([[632, 494], [632, 258]]);
  o.chip([647, 257, 737, 293], 'data', ['实时脑电'], 16);
  o.chip([647, 299, 737, 335], 'data', ['解码结果'], 16);
  o.chip([647, 341, 737, 377], 'data', ['电极状态'], 16);
  o.chip([647, 383, 737, 419], 'link', ['视频线'], 16);
  o.path([[750, 258], [750, 492]], 'cmd');
  o.chip([765, 299, 855, 335], 'cmd', ['操控指令'], 16);
  o.chip([765, 341, 855, 377], 'link', ['USB 线'], 16);

  // ① → ②：脑电数据、设备状态（蓝牙）；② → ①：采集指令（蓝牙）
  o.chip([285, 551, 512, 608], 'data', ['脑电数据', '设备状态（已放大、数字化）'], 15.5, { align: 'left', pad: 20 });
  o.bluetooth(267, 575, 24);
  o.chip([300, 618, 487, 652], 'link', ['蓝牙 5.x 低功耗无线'], 16);
  o.path([[287, 665], [444, 665]], 'dash');
  o.path([[450, 695], [287, 695]], 'cmd');
  o.chip([300, 729, 525, 785], 'cmd', ['采集指令', '（开始 / 校准 / 暂停 / 结束）'], 15.5, { align: 'left', pad: 14 });
  o.chip([303, 795, 492, 830], 'link', ['蓝牙 5.x 低功耗无线'], 16);

  // ② → 云服务器：脑电数据；云服务器 → ②：解码结果（4G/5G，虚线）
  o.text([846, 266, 966, 314], ['4G/5G 移动网络', '或院内网络'], 15, { align: 'right' });
  o.path([[889, 508], [977, 508], [977, 251]], 'dash');
  o.chip([922, 405, 1032, 462], 'data', ['脑电数据', '（加密上传）'], 16);
  o.chip([922, 467, 1032, 498], 'link', ['4G/5G'], 16);
  o.path([[1043, 251], [1043, 600], [851, 600], [851, 549]], 'dash');
  o.chip([922, 571, 1032, 628], 'data', ['解码结果', '（加密返回）'], 16);
  o.chip([922, 636, 1032, 668], 'link', ['4G/5G'], 16);

  // ② → ④：Wi-Fi 局域网
  o.path([[801, 546], [801, 745], [875, 745], [875, 886]], 'dash', { arrow: false });
  o.chip([893, 884, 1071, 938], 'link', ['Wi-Fi 局域网', '（由主机热点模块发出）'], 15, { align: 'left', pad: 14 });
  o.wifi(871, 911, 25);
  o.path([[993, 938], [993, 1308]], 'dash', { arrow: false });
  o.path([[993, 990], [917, 990]], 'dash');
  o.path([[993, 1083], [917, 1083]], 'dash');
  o.chip([949, 1205, 1038, 1238], 'data', ['解码结果'], 16);
  o.chip([955, 1243, 1031, 1277], 'data', ['提示音'], 16);
  o.chip([868, 1308, 1080, 1342], 'link', ['待选语句、确认问题、最终结果'], 14);
}

// 横版底图（1672×941）上的标注
function sceneWide(o) {
  o.label([41, 82, 345, 136], 1, '采集系统（电极帽）', 24);
  o.path([[121, 136], [121, 310]]);
  o.label([593, 48, 826, 98], 3, '监测主控屏', 24.5);
  o.path([[666, 98], [666, 176]]);
  // ② 总控系统：标题 + 方案 A / 方案 B
  o.panel([788, 281, 1266, 459], '2 总控系统（推车式一体机）', { text: ['总控系统（推车式一体机）'], em: 23, valign: 'top', left: 65, top: 11 });
  o.badge(821, 307, 17, 2);
  const scheme = (b, title, lines, label) => o.panel(b, label, {
    text: [[title, 19, true], ...lines], em: 16.5, bold: false, fill: '021B33', alpha: 10, line: 'C4D3E6', lw: 1.4, r: 8, glow: false, left: 20, pitch: 24,
  });
  scheme([806, 334, 1025, 447], '方案 A · 本地解码', ['本地部署自研「思语」', '解码引擎', '（不需要联网）'], '方案 A · 本地解码');
  scheme([1036, 334, 1251, 447], '方案 B · 云端解码', ['云端部署自研「思语」', '解码引擎', '（4G/5G 加密连接）'], '方案 B · 云端解码');
  o.path([[786, 389], [743, 389]]);
  o.label([1355, 648, 1642, 701], 4, '沟通交互屏', 24);
  o.panel([1372, 54, 1641, 249], '云服务器（可选）', {
    text: [['云服务器（可选）', 22, true], ['GPU 计算服务器', 16, false], ['部署自研「思语」解码引擎', 16, false]], align: 'center', valign: 'top', top: 16, pitch: 28,
  });
  o.cloudIcon([1442, 162, 1573, 237]);

  // ② → ③ / ③ → ②
  o.path([[822, 281], [822, 124]]);
  o.chip([837, 122, 942, 155], 'data', ['实时脑电'], 17);
  o.chip([837, 160, 942, 193], 'data', ['解码结果'], 17);
  o.chip([837, 198, 942, 231], 'data', ['电极状态'], 17);
  o.chip([837, 236, 942, 268], 'link', ['视频线'], 17);
  o.path([[966, 124], [966, 279]], 'cmd');
  o.chip([979, 160, 1085, 194], 'cmd', ['操控指令'], 17);
  o.chip([979, 199, 1085, 231], 'link', ['USB 线'], 17);

  // ① ⇄ ②：蓝牙
  o.chip([342, 306, 548, 360], 'data', ['脑电数据', '设备状态（已放大、数字化）'], 14.5, { align: 'left', pad: 19 });
  o.bluetooth(324, 326, 22);
  o.chip([347, 368, 528, 399], 'link', ['蓝牙 5.x 低功耗无线'], 16);
  o.path([[307, 411], [547, 411]], 'dash');
  o.path([[570, 433], [307, 433]], 'cmd');
  o.chip([352, 448, 569, 503], 'cmd', ['采集指令', '（开始 / 校准 / 暂停 / 结束）'], 15, { align: 'left', pad: 14 });
  o.chip([354, 510, 535, 540], 'link', ['蓝牙 5.x 低功耗无线'], 16);

  // ② ⇄ 云服务器（4G/5G，虚线）
  o.text([1212, 158, 1358, 206], ['4G/5G 移动网络', '或院内网络'], 16.5);
  o.path([[1222, 281], [1222, 214], [1368, 214]], 'dash', { arrow: false });
  o.path([[1266, 322], [1481, 322], [1481, 251]], 'dash');
  o.chip([1336, 265, 1441, 318], 'data', ['脑电数据', '（加密上传）'], 15.5);
  o.chip([1337, 326, 1438, 355], 'link', ['4G/5G'], 17);
  o.path([[1530, 251], [1530, 431], [1268, 431]], 'dash');
  o.chip([1395, 373, 1500, 427], 'data', ['解码结果', '（加密返回）'], 15.5);
  o.chip([1397, 435, 1497, 464], 'link', ['4G/5G'], 17);

  // ② → ④：Wi-Fi 局域网
  o.path([[1222, 459], [1222, 497], [1315, 497], [1315, 593]], 'dash', { arrow: false });
  o.chip([1222, 593, 1428, 648], 'link', ['Wi-Fi 局域网', '（由主机热点模块发出）'], 16, { align: 'left', pad: 21 });
  o.wifi(1199, 621, 24);
  o.path([[1333, 648], [1333, 841], [1368, 841]], 'dash', { arrow: false });
  o.path([[1333, 668], [1159, 668]], 'dash');
  o.path([[1333, 759], [1244, 759]], 'dash');
  o.path([[1384, 804], [1368, 804], [1368, 877], [1384, 877]], 'thin', { arrow: false, r: 6 });
  o.path([[1368, 841], [1384, 841]], 'thin', { arrow: false });
  o.chip([1384, 789, 1473, 820], 'data', ['解码结果'], 15);
  o.chip([1384, 826, 1460, 857], 'data', ['提示音'], 15);
  o.chip([1384, 862, 1638, 892], 'link', ['待选语句、确认问题、最终结果'], 16);
}

// ───────── 本页：左为使用场景示意图（底图 + 原生标注），右为系统连接图；竖版、横版各一页 ─────────
// 框图从图片右侧 0.4 英寸处画到右边距
function systemPage(file, scene, alt) {
  const s = pres.addSlide({ masterName: 'CONTENT' });
  s.addText('硬件系统 · 组成与数据流转', { placeholder: 'title' });
  const img = path.join(__dirname, '..', '产品图', file);
  const b = fs.readFileSync(img);
  const iw = b.readUInt32BE(16), ih = b.readUInt32BE(20);
  const tall = ih > iw;
  let w, place;
  if (tall) {
    // 竖图：裁掉上下留白（上 3.5%、下 6.5%，不碰到标注），显示高度与右侧框图一致，这样同样高度下更宽
    const cutT = 0.035, cutB = 0.065, hd = 5.82, hf = hd / (1 - cutT - cutB), wf = (hf * iw) / ih;
    s.addImage({ path: img, x: M, y: 1.13, w: wf, h: hf, sizing: { type: 'crop', x: 0, y: cutT * hf, w: wf, h: hd }, altText: alt, objectName: SCENE_NAME });
    w = wf;
    place = { x: M, y: 1.13, k: wf / iw, top: cutT * ih };
  } else {
    // 横图：宽 6.2 英寸，与右侧框图上下居中
    w = 6.2;
    const h = (w * ih) / iw, y = (1.15 + 6.95) / 2 - h / 2;
    s.addImage({ path: img, x: M, y, w, h, altText: alt, objectName: SCENE_NAME });
    place = { x: M, y, k: w / iw, top: 0 };
  }
  sceneOverlay(s, place, scene);
  systemDiagram(s, M + w + 0.4);
}
const ALT = '使用场景：使用者坐在护理躺椅上佩戴电极帽，看面前的沟通交互屏；后方是总控系统与监测主控屏';
systemPage('12-使用场景底图-竖版.png', sceneTall, `${ALT}（竖版）`);
systemPage('13-使用场景底图-横版.png', sceneWide, `${ALT}（横版）`);

// 使用场景底图和它上面的标注编成一组（整组移动、缩放；双击进组改单个标注）；
// 组内箭头加大（与原标注图的箭头大小相当），云朵换成上浅下深的渐变。
function groupScene(xml) {
  const items = [...xml.matchAll(/<p:(sp|pic|cxnSp)>[\s\S]*?<\/p:\1>/g)];
  const first = items.findIndex((m) => m[0].includes(`name="${SCENE_NAME}"`));
  if (first < 0) return xml;
  let last = first;
  items.forEach((m, i) => { if (i > first && m[0].includes('name="标注 ')) last = i; });
  const start = items[first].index, end = items[last].index + items[last][0].length;
  let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const m of items.slice(first, last + 1)) {
    const f = m[0].match(/<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\/>/);
    const [x, y, cx, cy] = f.slice(1).map(Number);
    [x0, y0, x1, y1] = [Math.min(x0, x), Math.min(y0, y), Math.max(x1, x + cx), Math.max(y1, y + cy)];
  }
  const id = Math.max(...[...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
  const grad = '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="DDF3FF"/></a:gs><a:gs pos="55000"><a:srgbClr val="7CC6FA"/></a:gs>'
    + '<a:gs pos="100000"><a:srgbClr val="2A7FD8"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>';
  const body = xml.slice(start, end)
    .replace(/<a:tailEnd type="triangle"\/>/g, '<a:tailEnd type="triangle" w="lg" len="lg"/>')
    .replace(new RegExp(`<a:solidFill><a:srgbClr val="${SC.cloud}"/></a:solidFill>`, 'g'), grad);
  const xfrm = `<a:xfrm><a:off x="${x0}" y="${y0}"/><a:ext cx="${x1 - x0}" cy="${y1 - y0}"/><a:chOff x="${x0}" y="${y0}"/><a:chExt cx="${x1 - x0}" cy="${y1 - y0}"/></a:xfrm>`;
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="使用场景示意图（底图＋标注）"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm}</p:grpSpPr>${body}</p:grpSp>`;
  return xml.slice(0, start) + group + xml.slice(end);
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
    const cleaned = src.replace(/<a:p>([\s\S]*?)<\/a:p>/g, (_, inner) => `<a:p>${inner.replace(pPr, (m, off) => (off === 0 ? m : ''))}</a:p>`);
    zip.file(name, groupScene(cleaned));
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`已生成 ${path.relative(process.cwd(), OUT)}（${pres.slides.length} 页）`);
}

finish().catch((e) => {
  console.error(e);
  process.exit(1);
});

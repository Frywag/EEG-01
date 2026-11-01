'use strict';
// 部件介绍 PPT（docs/部件介绍.pptx）：三个部件各一页。整页铺产品特写底图（docs/产品图/14～16），
// 右侧留白处从上到下：系统名称 → 组成（每个部件一个标签）→ 功能与作用（每条一行，前面是加粗的关键词）。
// 编号沿用系统连接图：① 采集系统、② 总控系统（车上装有 ③ 监测主控屏）、④ 沟通交互屏。
// 注意：docs/部件介绍.pptx 现以作者手工修改的四页版为准，本脚本只生成最初的三页草稿，运行会覆盖它。
const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');

const OUT = path.join(__dirname, '..', '部件介绍.pptx');
const IMG = (f) => path.join(__dirname, '..', '产品图', f);

const K = { ink: '16202B', muted: '566475', accent: '1D58A6', white: 'FFFFFF', pillLine: 'B9C6D8', surface2: 'ECF0F4', new: '0A7A60', warn: '98600E', edge: '5B6979', strong: '94A3B4', darkAccent: '7DA9EE' };
const FONT = 'Microsoft YaHei';
const THEME = {
  name: '脑机接口产品方案',
  colors: {
    dk1: K.ink, lt1: K.white, dk2: K.muted, lt2: K.surface2, accent1: K.accent, accent2: K.new,
    accent3: K.warn, accent4: K.edge, accent5: K.strong, accent6: K.darkAccent, hlink: K.accent, folHlink: K.muted,
  },
};

const PARTS = [
  {
    img: '14-采集系统特写.png', no: '1', name: '采集系统', sub: '头戴式脑电采集',
    parts: ['10-20 标准电极帽', '放大器', '蓝牙发射模块', '锂电池'],
    roles: [
      ['拾取脑电', '按 10-20 标准位置贴合头皮，采集默念时的脑电'],
      ['放大传输', '就地放大、数字化，经蓝牙实时送往总控系统'],
      ['无线佩戴', '锂电池供电，不拖线缆，摘戴方便'],
    ],
  },
  {
    img: '15-总控系统特写.png', no: '2', name: '总控系统', sub: '推车式一体机',
    parts: ['解码主机（工控机）', '按键操作台', '蓝牙接收模块', 'Wi-Fi 热点模块', '4G/5G 通信模组（含天线）', '③ 监测主控屏（触摸显示屏）'],
    roles: [
      ['解码识别', '接收脑电数据并解码，可在本机或云端完成'],
      ['结果下发', '经 Wi-Fi 把解码结果和提示指令发给沟通交互屏'],
      ['照护操作', '在监测主控屏上看实时脑电，用按键操作台控制采集'],
    ],
  },
  {
    img: '16-沟通交互屏特写.png', no: '4', name: '沟通交互屏', sub: '用户端',
    parts: ['沟通显示屏', '提示扬声器', 'Wi-Fi 接收模块', '落地摇臂支架'],
    roles: [
      ['任务提示', '显示提示语、播放提示音，引导使用者开始想象'],
      ['传达结果', '解码出的话以文字显示并播报，身边的人马上明白'],
      ['灵活摆放', '落地摇臂支架可调高度和角度，屏幕正对使用者'],
    ],
  },
];

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.333 × 7.5 英寸
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = '脑机接口辅助沟通产品 · 部件介绍';
const SW = 13.333, SH = 7.5;

// 右侧文字区
const X0 = 7.35, W = 5.55;
// 文字宽度估算（英寸）：汉字和全角符号 1 个字宽，西文按字形大致宽度
const em = (c) => (/[①-⓿⺀-￿]/.test(c) ? 1 : c === ' ' ? 0.3 : /[A-Z]/.test(c) ? (c === 'W' ? 0.9 : 0.66) : /[0-9]/.test(c) ? 0.56 : /[a-z]/.test(c) ? 0.52 : 0.42);
const textW = (t, pt) => [...t].reduce((a, c) => a + em(c), 0) * pt / 72;

function section(s, y, label) {
  s.addShape(pres.shapes.RECTANGLE, { x: X0, y: y + 0.05, w: 0.06, h: 0.24, fill: { color: K.accent }, line: { type: 'none' } });
  s.addText(label, { x: X0 + 0.16, y, w: 3, h: 0.34, fontFace: FONT, fontSize: 15, bold: true, color: K.ink, valign: 'middle', margin: 0 });
}

// 组成：每个部件一个圆角标签，按宽度自动换行
const PILL = { pt: 14, h: 0.42, pad: 0.18, gap: 0.14, pitch: 0.54 };
function pills(s, y0, items) {
  let x = X0, y = y0;
  items.forEach((t) => {
    const w = textW(t, PILL.pt) + 2 * PILL.pad;
    if (x > X0 && x + w > X0 + W) { x = X0; y += PILL.pitch; }
    s.addText(t, {
      shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x, y, w, h: PILL.h,
      fill: { color: K.white, transparency: 15 }, line: { color: K.pillLine, width: 0.75 },
      fontFace: FONT, fontSize: PILL.pt, color: K.ink, align: 'center', valign: 'middle', margin: 0, wrap: false,
    });
    x += w + PILL.gap;
  });
}

PARTS.forEach((p) => {
  const s = pres.addSlide();
  s.background = { color: 'D3DCF2' };
  s.addImage({ path: IMG(p.img), x: 0, y: 0, w: SW, h: SH });

  // 系统名称
  s.addText('硬件系统', { x: X0, y: 0.82, w: 3, h: 0.3, fontFace: FONT, fontSize: 13, bold: true, color: K.accent, charSpacing: 2, valign: 'middle', margin: 0 });
  s.addText(p.no, { shape: pres.shapes.OVAL, x: X0, y: 1.3, w: 0.62, h: 0.62, fill: { color: K.accent }, line: { type: 'none' },
    fontFace: FONT, fontSize: 20, bold: true, color: K.white, align: 'center', valign: 'middle', margin: 0 });
  s.addText(p.name, { x: X0 + 0.8, y: 1.23, w: W - 0.8, h: 0.76, fontFace: FONT, fontSize: 34, bold: true, color: K.ink, valign: 'middle', margin: 0 });
  s.addText(p.sub, { x: X0, y: 2.08, w: W, h: 0.36, fontFace: FONT, fontSize: 16, color: K.muted, valign: 'middle', margin: 0 });

  // 组成
  section(s, 2.8, '组成');
  pills(s, 3.22, p.parts);

  // 功能与作用
  section(s, 5.1, '功能与作用');
  s.addText(p.roles.map(([k, t], i) => [
    { text: k, options: { bold: true, color: K.accent } },
    { text: '　' + t, options: { color: K.ink, breakLine: i < p.roles.length - 1 } },
  ]).flat(), { x: X0, y: 5.55, w: W, h: 1.4, fontFace: FONT, fontSize: 14, valign: 'top', margin: 0, paraSpaceAfter: 12 });
});

// ───────────────────────── 写出并写入主题 ─────────────────────────
// 与 build-images-pptx.js 相同：补上方案配色，把中文字体设为微软雅黑，删掉段落里多余的 <a:pPr>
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

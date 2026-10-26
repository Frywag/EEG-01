'use strict';
// 生成 Word 方案文档：先运行 render-figures.js 生成图片，再 node build-docx.js
// 输出：docs/脑机接口五期产品方案.docx

const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, AlignmentType, Table, TableRow, TableCell, WidthType, ShadingType,
  BorderStyle, ImageRun, Header, Footer, PageNumber, LevelFormat, Bookmark, InternalHyperlink, HeadingLevel, VerticalAlign, LineRuleType, BookmarkStart, BookmarkEnd, ExternalHyperlink,
} = require('docx');
const { meta, blocks, PHASES, PLABEL, REFS } = require('./content');
const { parseInline, numberCitations, citeRanges, numberFigures } = require('./inline');
const { SCREENS, markerCount } = require('./screens');

const CITES = numberCitations(blocks, REFS);
const FIGS = numberFigures(blocks);
const { light } = require('./theme');

const OUT = path.join(__dirname, '..', '脑机接口五期产品方案.docx');
const BUILD = path.join(__dirname, 'build');

const hex = (k) => light[k].replace('#', '');
const C = {
  ink: hex('ink'), muted: hex('muted'), line: hex('line'), lineStrong: hex('line-strong'), surface2: hex('surface-2'),
  accent: hex('accent'), accentSoft: hex('accent-soft'), improve: hex('improve'), improveSoft: hex('improve-soft'),
  crit: hex('crit'), critSoft: hex('crit-soft'), warn: hex('warn'), warnSoft: hex('warn-soft'),
};
const FONT = { ascii: 'Calibri', hAnsi: 'Calibri', cs: 'Calibri', eastAsia: '微软雅黑' };

// A4，左右上下 2 cm
const PAGE_W = 11906, PAGE_H = 16838, MARGIN = 1134;
const CONTENT_W = PAGE_W - MARGIN * 2;
const FIG_MAX_PX = 640;

const CHIP = {
  必须: { color: 'FFFFFF', fill: '1D58A6' },
  应该: { color: '1D58A6', fill: 'E1EAF7' },
  可以: { color: '566475', fill: 'ECF0F4' },
  P0: { color: C.crit, fill: C.critSoft },
  P1: { color: C.warn, fill: C.warnSoft },
  P2: { color: C.muted, fill: C.surface2 },
  必做: { color: 'FFFFFF', fill: C.accent },
  建议: { color: C.accent, fill: C.accentSoft },
  可选: { color: C.muted, fill: C.surface2 },
  待决策: { color: C.muted, fill: C.surface2 },
};

const bm = (id) => 'sec_' + id.replace(/-/g, '_');

// docx 9.x 给每个书签都分配 w:id=1，这里改用递增编号，避免 Word 中书签互相覆盖
let bookmarkSeq = 0;
function bookmark(id, children) {
  const b = new Bookmark({ id: bm(id), children });
  const n = ++bookmarkSeq;
  b.start = new BookmarkStart(bm(id), n);
  b.end = new BookmarkEnd(n);
  return b;
}

// 引文上标，每个编号链接到文末对应条目；连续三个及以上编号写成 1–3
function citeRuns(keys) {
  const sup = (text) => new TextRun({ text, superScript: true, color: C.accent });
  const link = (n) => new InternalHyperlink({ anchor: bm(`ref-${n}`), children: [sup(String(n))] });
  const out = [sup('[')];
  citeRanges(keys.map((k) => CITES.num[k])).forEach(([a, b], i) => {
    if (i) out.push(sup(', '));
    if (b - a >= 2) out.push(link(a), sup('–'), link(b));
    else if (b > a) out.push(link(a), sup(', '), link(b));
    else out.push(link(a));
  });
  out.push(sup(']'));
  return out;
}

function runs(str, base = {}) {
  return parseInline(str).flatMap((tk) => {
    if (tk.cite) return citeRuns(tk.cite);
    if (tk.figref) {
      if (!FIGS[tk.figref]) throw new Error('未定义的图：' + tk.figref);
      return [new InternalHyperlink({ anchor: bm(`fig-${tk.figref}`), children: [new TextRun({ text: `图 ${FIGS[tk.figref]}`, color: C.accent, ...base })] })];
    }
    if (tk.improve)
      return new TextRun({ text: ` ${tk.text} `, bold: true, color: C.improve, size: 17, shading: { type: ShadingType.CLEAR, fill: C.improveSoft, color: 'auto' } });
    if (tk.chip) {
      const c = CHIP[tk.chip];
      return new TextRun({ text: ` ${tk.text} `, bold: true, color: c.color, size: 17, shading: { type: ShadingType.CLEAR, fill: c.fill, color: 'auto' } });
    }
    return new TextRun({ text: tk.text, ...base, bold: tk.bold || base.bold });
  });
}

const para = (str, opts = {}, base = {}) => new Paragraph({ children: runs(str, base), ...opts });

let olInstance = 0;
function list(items, ordered, { inCell = false } = {}) {
  const inst = ordered ? ++olInstance : 0;
  return items.map(
    (it) =>
      new Paragraph({
        children: runs(it),
        numbering: ordered ? { reference: 'num', level: 0, instance: inst } : { reference: 'bullet', level: 0 },
        spacing: { after: inCell ? 60 : 80, line: 320 },
      })
  );
}

// 列宽按比例换算为 DXA，并保证总和等于表宽
function colWidths(fracs, total = CONTENT_W) {
  const w = fracs.map((f) => Math.round(f * total));
  w[w.length - 1] += total - w.reduce((a, b) => a + b, 0);
  return w;
}

const BORDER = { style: BorderStyle.SINGLE, size: 4, color: C.line };
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const CELL_MARGIN = { top: 70, bottom: 70, left: 110, right: 110 };

function cell(children, width, opts = {}) {
  return new TableCell({
    children,
    width: { size: width, type: WidthType.DXA },
    margins: CELL_MARGIN,
    borders: { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER },
    verticalAlign: VerticalAlign.TOP,
    ...opts,
  });
}

const cellPara = (str, base = {}) => new Paragraph({ children: runs(str, { size: 19, ...base }), spacing: { after: 0, line: 300 } });

function table(b) {
  const widths = colWidths(b.widths);
  const header = new TableRow({
    tableHeader: true,
    children: b.head.map((h, i) => cell([cellPara(h, { bold: true, color: C.muted, size: 18 })], widths[i], { shading: { type: ShadingType.CLEAR, fill: C.surface2, color: 'auto' } })),
  });
  const rows = b.rows.map((r) => {
    if (r.group)
      return new TableRow({
        children: [cell([cellPara(r.group, { bold: true, color: C.accent, size: 18 })], CONTENT_W, { columnSpan: b.head.length, shading: { type: ShadingType.CLEAR, fill: C.accentSoft, color: 'auto' } })],
      });
    return new TableRow({ cantSplit: true, children: r.map((c, i) => cell([cellPara(c, i === 0 ? { bold: true } : {})], widths[i])) });
  });
  return [new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [header, ...rows] }), spacer()];
}

// 表格后的空段；若紧跟章标题（章标题另起一页），生成时会删掉，避免出现空白页
const SPACERS = new Set();
const H1S = new Set();
const spacer = (after = 120) => {
  const p = new Paragraph({ children: [], spacing: { after, line: 240 } });
  SPACERS.add(p);
  return p;
};

function callout(b) {
  const kind = b.kind === 'improve' ? { fill: C.improveSoft, color: C.improve } : { fill: C.surface2, color: C.ink };
  const children = [new Paragraph({ children: [new TextRun({ text: b.title, bold: true, color: kind.color })], spacing: { after: 100 } })];
  b.body.forEach((x) => {
    if (typeof x === 'string') children.push(para(x));
    else children.push(...list(x.ol || x.ul, !!x.ol, { inCell: true }));
  });
  return [
    new Table({
      width: { size: CONTENT_W, type: WidthType.DXA },
      columnWidths: [CONTENT_W],
      rows: [
        new TableRow({
          children: [
            new TableCell({
              children,
              width: { size: CONTENT_W, type: WidthType.DXA },
              margins: { top: 160, bottom: 100, left: 220, right: 220 },
              shading: { type: ShadingType.CLEAR, fill: kind.fill, color: 'auto' },
              borders: { top: NONE, bottom: NONE, left: NONE, right: NONE },
            }),
          ],
        }),
      ],
    }),
    spacer(160),
  ];
}

function facts(b) {
  const w = colWidths([0.25, 0.25, 0.25, 0.25]);
  return [
    new Table({
      width: { size: CONTENT_W, type: WidthType.DXA },
      columnWidths: w,
      rows: [
        new TableRow({
          children: b.items.map(([n, l], i) =>
            cell(
              [
                new Paragraph({ children: [new TextRun({ text: n, bold: true, size: 44, color: C.accent })], spacing: { after: 0, line: 280 } }),
                new Paragraph({ children: [new TextRun({ text: l, size: 18, color: C.muted })], spacing: { after: 0 } }),
              ],
              w[i],
              { margins: { top: 140, bottom: 140, left: 180, right: 120 } }
            )
          ),
        }),
      ],
    }),
    spacer(160),
  ];
}

function phases() {
  const w = colWidths([0.11, 0.2, 0.2, 0.2, 0.2, 0.09]);
  const head = new TableRow({
    tableHeader: true,
    children: ['期次', '需求语句 1', '需求语句 2', '需求语句 3', '需求语句 4', '应答'].map((h, i) =>
      cell([cellPara(h, { bold: true, color: C.muted, size: 18 })], w[i], { shading: { type: ShadingType.CLEAR, fill: C.surface2, color: 'auto' } })
    ),
  });
  const rows = PHASES.map(
    (p) =>
      new TableRow({
        cantSplit: true,
        children: [
          cell([cellPara(p.n, { bold: true })], w[0]),
          ...p.items.map(([t, lv], i) =>
            cell([new Paragraph({ children: [new TextRun({ text: t, size: 20 }), new TextRun({ text: '  ' }), ...runs(`[${lv}]`)], spacing: { after: 0, line: 300 } })], w[i + 1])
          ),
          cell([cellPara('是 / 否', { color: C.muted })], w[5]),
        ],
      })
  );
  return [
    new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: w, rows: [head, ...rows] }),
    para(`紧急等级：P0 ${PLABEL.P0}　P1 ${PLABEL.P1}　P2 ${PLABEL.P2}`, { spacing: { before: 60, after: 160 } }, { size: 18, color: C.muted }),
  ];
}

const sizes = JSON.parse(fs.readFileSync(path.join(BUILD, 'sizes.json'), 'utf8'));
function figure(b) {
  const s = sizes[b.fig];
  const w = Math.min(FIG_MAX_PX, s.w);
  const h = Math.round((w * s.h) / s.w);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      keepNext: true,
      // 行距必须为“自动”，否则部分阅读器会按固定行高裁掉图片
      spacing: { before: 120, after: 60, line: 240, lineRule: LineRuleType.AUTO },
      children: [
        new ImageRun({
          type: 'png',
          data: fs.readFileSync(path.join(BUILD, `${b.fig}.png`)),
          transformation: { width: w, height: h },
          altText: { title: `图 ${FIGS[b.fig]}`, description: b.caption, name: b.fig },
        }),
      ],
    }),
    caption(b.fig, b.caption),
  ];
}

function caption(id, text) {
  return new Paragraph({
    style: 'Caption',
    children: [bookmark(`fig-${id}`, [new TextRun({ text: `图 ${FIGS[id]}　`, bold: true, color: C.ink })]), new TextRun({ text })],
  });
}

// 界面设计稿：横屏稿（床旁屏、护士站）图在上、说明在下；竖屏稿（照护端）图在左、说明在右
let noteInstance = 0;
function screen(b) {
  if (markerCount(b.screen) !== b.notes.length) throw new Error(`界面 ${b.screen} 的标注数与说明条数不一致`);
  const s = sizes['scr-' + b.screen];
  const phone = SCREENS[b.screen].device === 'phone';
  // 尺寸让每页能放下两张界面稿
  const w = phone ? 205 : 520;
  const h = Math.round((w * s.h) / s.w);
  const img = new ImageRun({
    type: 'png',
    data: fs.readFileSync(path.join(BUILD, `scr-${b.screen}.png`)),
    transformation: { width: w, height: h },
    altText: { title: `图 ${FIGS[b.screen]}`, description: b.caption, name: b.screen },
  });
  const inst = ++noteInstance;
  const notes = b.notes.map(
    // keepNext 让说明与图注留在同一页
    (n) => new Paragraph({ children: runs(n, { size: 19 }), numbering: { reference: 'note', level: 0, instance: inst }, keepNext: true, spacing: { after: 80, line: 300 } })
  );
  if (!phone) {
    // 说明分两栏排列，按行从左到右编号
    const half = CONTENT_W / 2;
    const cellOf = (p) => new TableCell({ width: { size: half, type: WidthType.DXA }, borders: { top: NONE, bottom: NONE, left: NONE, right: NONE }, margins: { left: 60, right: 120 }, children: p ? [p] : [new Paragraph({ children: [], keepNext: true })] });
    const rows = [];
    for (let i = 0; i < notes.length; i += 2) rows.push(new TableRow({ cantSplit: true, children: [cellOf(notes[i]), cellOf(notes[i + 1])] }));
    return [
      new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 80, line: 240, lineRule: LineRuleType.AUTO }, children: [img] }),
      new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [half, half], rows }),
      caption(b.screen, b.caption),
    ];
  }
  const lw = 4200;
  return [
    new Table({
      width: { size: CONTENT_W, type: WidthType.DXA },
      columnWidths: [lw, CONTENT_W - lw],
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({ width: { size: lw, type: WidthType.DXA }, borders: { top: NONE, bottom: NONE, left: NONE, right: NONE }, children: [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { line: 240, lineRule: LineRuleType.AUTO }, children: [img] })] }),
            new TableCell({ width: { size: CONTENT_W - lw, type: WidthType.DXA }, borders: { top: NONE, bottom: NONE, left: NONE, right: NONE }, margins: { top: 200, left: 120 }, children: notes }),
          ],
        }),
      ],
    }),
    caption(b.screen, b.caption),
  ];
}

function heading(b) {
  if (b.t === 'h1') {
    const text = b.no && !b.text.startsWith('附录') ? `${b.no}　${b.text}` : b.text;
    const h = new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [bookmark(b.id, [new TextRun(text)])] });
    H1S.add(h);
    return h;
  }
  if (b.t === 'h2')
    return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [bookmark(b.id, [new TextRun(`${b.no}　${b.text}`)])] });
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(b.text)] });
}

function renderBlock(b) {
  switch (b.t) {
    case 'h1':
    case 'h2':
    case 'h3':
      return [heading(b)];
    case 'p':
      return [para(b.text)];
    case 'ul':
      return list(b.items, false);
    case 'ol':
      return list(b.items, true);
    case 'facts':
      return facts(b);
    case 'callout':
      return callout(b);
    case 'table':
      return table(b);
    case 'fig':
      return figure(b);
    case 'screen':
      return screen(b);
    case 'phases':
      return phases();
    case 'refs':
      return CITES.order.map((k, i) => {
        const r = REFS[k];
        const children = [bookmark(`ref-${i + 1}`, [new TextRun({ text: `[${i + 1}]`, color: C.muted, size: 19 })]), new TextRun({ text: `\t${r.text}`, size: 19 })];
        if (r.doi)
          children.push(
            new TextRun({ text: ' DOI: ', size: 19 }),
            new ExternalHyperlink({ link: `https://doi.org/${r.doi}`, children: [new TextRun({ text: r.doi, color: C.accent, size: 19 })] }),
            new TextRun({ text: '.', size: 19 })
          );
        return new Paragraph({ children, indent: { left: 620, hanging: 620 }, tabStops: [{ type: 'left', position: 620 }], spacing: { after: 80, line: 300 } });
      });
    default:
      throw new Error('unknown block ' + b.t);
  }
}

function cover() {
  const metaRows = [['版本', meta.version], ['日期', meta.date], ['范围', meta.scope], ['技术路线', meta.stack], ['状态', meta.status]];
  const w = colWidths([0.2, 0.8], 6000);
  return [
    new Paragraph({ spacing: { before: 2800, after: 240 }, children: [new TextRun({ text: `${meta.eyebrow} ${meta.version}`, color: C.accent, size: 22, bold: true, characterSpacing: 40 })] }),
    new Paragraph({ spacing: { after: 300, line: 360 }, children: [new TextRun({ text: meta.title, bold: true, size: 56, color: C.ink })] }),
    new Paragraph({ spacing: { after: 720 }, children: [new TextRun({ text: meta.subtitle, size: 26, color: C.muted })] }),
    new Table({
      width: { size: 6000, type: WidthType.DXA },
      columnWidths: w,
      rows: metaRows.map(
        ([k, v]) =>
          new TableRow({
            children: [
              new TableCell({ width: { size: w[0], type: WidthType.DXA }, margins: CELL_MARGIN, borders: { top: NONE, left: NONE, right: NONE, bottom: BORDER }, children: [cellPara(k, { color: C.muted })] }),
              new TableCell({ width: { size: w[1], type: WidthType.DXA }, margins: CELL_MARGIN, borders: { top: NONE, left: NONE, right: NONE, bottom: BORDER }, children: [cellPara(v)] }),
            ],
          })
      ),
    }),
    new Paragraph({
      spacing: { before: 3600 },
      children: [
        new TextRun({ text: '阅读说明：', bold: true, size: 18, color: C.muted }),
        new TextRun({ text: '文中上标 [n] 为参考文献编号，图号和文献编号均可点击跳转；界面设计稿中的橙色圆形编号为标注，对应图下说明。', size: 18, color: C.muted }),
      ],
    }),
  ];
}

function tocPage() {
  const out = [new Paragraph({ pageBreakBefore: true, spacing: { after: 320 }, children: [new TextRun({ text: '目录', bold: true, size: 36 })] })];
  for (const b of blocks) {
    if (b.t === 'h1') {
      const text = b.no && !b.text.startsWith('附录') ? `${b.no}　${b.text}` : b.text;
      out.push(new Paragraph({ spacing: { before: 150, after: 30, line: 280 }, children: [new InternalHyperlink({ anchor: bm(b.id), children: [new TextRun({ text, bold: true, size: 22, color: C.ink })] })] }));
    } else if (b.t === 'h2') {
      out.push(
        new Paragraph({
          indent: { left: 420 },
          spacing: { after: 0, line: 270 },
          children: [new InternalHyperlink({ anchor: bm(b.id), children: [new TextRun({ text: `${b.no}　${b.text}`, size: 20, color: C.muted })] })],
        })
      );
    }
  }
  return out;
}

function build() {
  const body = blocks.flatMap(renderBlock).filter((el, i, arr) => !(SPACERS.has(el) && H1S.has(arr[i + 1])));
  const doc = new Document({
    creator: '产品团队',
    title: meta.title,
    description: meta.subtitle,
    styles: {
      default: { document: { run: { font: FONT, size: 21, color: C.ink }, paragraph: { spacing: { line: 340, lineRule: LineRuleType.AUTO, after: 120 } } } },
      paragraphStyles: [
        {
          id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { font: FONT, size: 34, bold: true, color: C.ink },
          paragraph: { spacing: { before: 120, after: 280, line: 360 }, outlineLevel: 0, keepNext: true, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: C.ink, space: 8 } } },
        },
        {
          id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { font: FONT, size: 27, bold: true, color: C.accent },
          paragraph: { spacing: { before: 400, after: 140, line: 340 }, outlineLevel: 1, keepNext: true },
        },
        {
          id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { font: FONT, size: 23, bold: true, color: C.ink },
          paragraph: { spacing: { before: 240, after: 100 }, outlineLevel: 2, keepNext: true },
        },
        {
          id: 'Caption', name: 'Caption', basedOn: 'Normal', next: 'Normal',
          run: { font: FONT, size: 18, color: C.muted },
          paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 0, after: 280, line: 300 } },
        },
      ],
    },
    numbering: {
      config: [
        { reference: 'bullet', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 440, hanging: 280 } }, run: { color: C.muted } } }] },
        { reference: 'note', levels: [{ level: 0, format: LevelFormat.DECIMAL_ENCLOSED_CIRCLE, text: '%1', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 400, hanging: 400 } }, run: { color: 'FF5A1F', bold: true } } }] },
        { reference: 'num', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 440, hanging: 340 } }, run: { color: C.accent, bold: true } } }] },
      ],
    },
    sections: [
      {
        properties: { titlePage: true, page: { size: { width: PAGE_W, height: PAGE_H }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN, header: 560, footer: 560 } } },
        headers: {
          first: new Header({ children: [new Paragraph({ children: [] })] }),
          default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: `${meta.title} · ${meta.version}`, size: 16, color: C.muted })] })] }),
        },
        footers: {
          first: new Footer({ children: [new Paragraph({ children: [] })] }),
          default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: ['第 ', PageNumber.CURRENT, ' 页'], size: 16, color: C.muted })] })] }),
        },
        children: [...cover(), ...tocPage(), ...body],
      },
    ],
  });
  return Packer.toBuffer(doc).then((buf) => {
    fs.writeFileSync(OUT, buf);
    console.log('wrote', OUT, (buf.length / 1024).toFixed(0) + ' KB');
  });
}

build().catch((e) => {
  console.error(e);
  process.exit(1);
});

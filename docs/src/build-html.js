'use strict';
// 生成单文件 HTML 方案文档：node build-html.js
// 输出：docs/脑机接口五期产品方案.html（样式、流程图全部内嵌，可离线打开）

const fs = require('fs');
const path = require('path');
const { figures, FIG_CSS } = require('./figures');
const { meta, blocks, PHASES, PLABEL, REFS } = require('./content');
const { parseInline, numberCitations, citeRanges, numberFigures } = require('./inline');
const { SCREENS, SCREEN_CSS, screenHtml, markerCount } = require('./screens');
const { light, dark, fonts, GOOGLE_FONTS, vars } = require('./theme');

const OUT = path.join(__dirname, '..', '脑机接口五期产品方案.html');

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const CHIP_CLS = { P0: 'p0', P1: 'p1', P2: 'p2', 必须: 'must', 应该: 'should', 可以: 'could', 必做: 'must', 建议: 'should', 可选: 'could', 待决策: 'tbd' };
const FIGS = numberFigures(blocks);

const CITES = numberCitations(blocks, REFS);
const refLink = (n) => `<a href="#ref-${n}">${n}</a>`;
// 引文上标：连续三个及以上编号写成 1–3，其余用逗号分隔
function cite(keys) {
  const parts = citeRanges(keys.map((k) => CITES.num[k])).flatMap(([a, b]) =>
    b - a >= 2 ? [`${refLink(a)}–${refLink(b)}`] : b > a ? [refLink(a), refLink(b)] : [refLink(a)]
  );
  return `<sup class="cite">[${parts.join(', ')}]</sup>`;
}

function inline(str) {
  return parseInline(str)
    .map((tk) => {
      if (tk.improve) return `<span class="tag">${esc(tk.text)}</span>`;
      if (tk.chip) return `<span class="chip ${CHIP_CLS[tk.chip]}">${esc(tk.text)}</span>`;
      if (tk.cite) return cite(tk.cite);
      if (tk.figref) {
        if (!FIGS[tk.figref]) throw new Error('未定义的图：' + tk.figref);
        return `<a class="figref" href="#fig-${tk.figref}">图 ${FIGS[tk.figref]}</a>`;
      }
      return tk.bold ? `<strong>${esc(tk.text)}</strong>` : esc(tk.text);
    })
    .join('');
}

// 头图中的示意 EEG：高亮段为任务态（言语想象），波形节律随之改变；仅为示意，不代表真实信号特征
function eegTrace() {
  const W = 720, H = 92, mid = 52;
  const task = (x) => {
    const rise = (a, b) => Math.min(1, Math.max(0, (x - a) / (b - a)));
    return rise(250, 290) - rise(500, 540);
  };
  const y = (x) => {
    const t = task(x);
    const slow = Math.sin(x * 0.23) * (0.8 + 0.2 * Math.sin(x * 0.031));
    const fast = (Math.sin(x * 1.13) + 0.6 * Math.sin(x * 1.91 + 1)) / 1.6;
    return mid + (11 - 7 * t) * slow + (2 + 4 * t) * fast + 3 * Math.sin(x * 0.05);
  };
  let d = '';
  for (let x = 40; x <= W; x += 2) d += `${x === 40 ? 'M' : 'L'}${x} ${y(x).toFixed(1)}`;
  return `<svg class="trace" viewBox="0 0 ${W} ${H}" role="img" aria-label="示意 EEG 波形：高亮段为任务态，即使用者正在进行言语想象，系统只在任务态进行识别；其余为空闲态，不输出。">
<rect x="270" y="14" width="250" height="${H - 14}" rx="4" class="trace-band"/>
<text x="150" y="8" class="trace-lbl" text-anchor="middle" dominant-baseline="hanging">空闲态 · 不输出</text>
<text x="395" y="20" class="trace-lbl is-task" text-anchor="middle" dominant-baseline="hanging">任务态 · 言语想象</text>
<text x="625" y="8" class="trace-lbl" text-anchor="middle" dominant-baseline="hanging">空闲态 · 不输出</text>
<text x="4" y="${mid}" class="trace-ch" dominant-baseline="central">Cz</text>
<path d="${d}" class="trace-line"/>
</svg>`;
}

function renderBlock(b) {
  switch (b.t) {
    case 'h1':
      return `<h2 id="${b.id}" class="sec">${b.no ? `<span class="no">${esc(b.no)}</span>` : ''}${esc(b.text.replace(/^附录 [AB]　/, ''))}</h2>`;
    case 'h2':
      return `<h3 id="${b.id}" class="sub"><span class="no">${esc(b.no)}</span>${esc(b.text)}</h3>`;
    case 'h3':
      return `<h4 class="minor">${esc(b.text)}</h4>`;
    case 'p':
      return `<p>${inline(b.text)}</p>`;
    case 'ul':
      return `<ul class="list">${b.items.map((i) => `<li>${inline(i)}</li>`).join('')}</ul>`;
    case 'ol':
      return `<ol class="list steps">${b.items.map((i) => `<li>${inline(i)}</li>`).join('')}</ol>`;
    case 'facts':
      return `<dl class="facts">${b.items.map(([n, l]) => `<div><dt>${esc(n)}</dt><dd>${esc(l)}</dd></div>`).join('')}</dl>`;
    case 'callout': {
      const body = b.body
        .map((x) => (typeof x === 'string' ? `<p>${inline(x)}</p>` : x.ol ? renderBlock({ t: 'ol', items: x.ol }) : renderBlock({ t: 'ul', items: x.ul })))
        .join('');
      return `<aside class="callout is-${b.kind}"><p class="callout-title">${esc(b.title)}</p>${body}</aside>`;
    }
    case 'table': {
      const cols = b.widths.map((w) => `<col style="width:${(w * 100).toFixed(1)}%">`).join('');
      const head = `<tr>${b.head.map((h) => `<th scope="col">${esc(h)}</th>`).join('')}</tr>`;
      const rows = b.rows
        .map((r) => (r.group ? `<tr class="grp"><th colspan="${b.head.length}" scope="colgroup">${esc(r.group)}</th></tr>` : `<tr>${r.map((c, i) => (i === 0 ? `<th scope="row">${inline(c)}</th>` : `<td>${inline(c)}</td>`)).join('')}</tr>`))
        .join('');
      return `<div class="tbl"><table><colgroup>${cols}</colgroup><thead>${head}</thead><tbody>${rows}</tbody></table></div>`;
    }
    case 'fig':
      return `<figure class="fig" id="fig-${b.fig}"><div class="fig-scroll"><div class="fig-inner" style="min-width:${b.minw}px">${figures[b.fig]()}</div></div><figcaption><span class="fig-no">图 ${FIGS[b.fig]}</span>${esc(b.caption)}</figcaption></figure>`;
    case 'screen': {
      // 界面设计稿：设备稿 + 编号说明（编号与稿中橙色标注一一对应）
      if (markerCount(b.screen) !== b.notes.length) throw new Error(`界面 ${b.screen} 的标注数与说明条数不一致`);
      const dev = SCREENS[b.screen].device;
      const notes = b.notes.map((n) => `<li>${inline(n)}</li>`).join('');
      return `<figure class="fig scr-fig is-${dev}" id="fig-${b.screen}"><div class="scr-wrap"><div class="scr-stage">${screenHtml(b.screen)}</div><ol class="scr-notes">${notes}</ol></div><figcaption><span class="fig-no">图 ${FIGS[b.screen]}</span>${esc(b.caption)}</figcaption></figure>`;
    }
    case 'phases':
      return `<div class="phases">${PHASES.map(
        (p) => `<article class="phase"><h5>${esc(p.n)}</h5><ul>${p.items
          .map(([t, lv]) => `<li><span class="phrase">${esc(t)}</span><span class="chip ${CHIP_CLS[lv]}" title="${PLABEL[lv]}">${lv}</span></li>`)
          .join('')}</ul><p class="phase-yn">＋ 是 / 否</p></article>`
      ).join('')}</div>`;
    case 'refs':
      return `<ol class="refs">${CITES.order
        .map((k, i) => {
          const r = REFS[k];
          const doi = r.doi ? ` DOI: <a href="https://doi.org/${esc(r.doi)}" rel="noopener">${esc(r.doi)}</a>.` : '';
          return `<li id="ref-${i + 1}"><span class="ref-no">[${i + 1}]</span><span>${esc(r.text)}${doi}</span></li>`;
        })
        .join('')}</ol>`;
    default:
      throw new Error('unknown block ' + b.t);
  }
}

function toc() {
  let html = '';
  let open = false;
  for (const b of blocks) {
    if (b.t === 'h1') {
      if (open) html += '</ol></li>';
      html += `<li><a href="#${b.id}">${b.no ? `<span class="no">${esc(b.no)}</span>` : ''}${esc(b.text.replace(/^附录 [AB]　/, ''))}</a><ol>`;
      open = true;
    } else if (b.t === 'h2') {
      html += `<li><a href="#${b.id}"><span class="no">${esc(b.no)}</span>${esc(b.text.replace(/（.*?）$/, ''))}</a></li>`;
    }
  }
  if (open) html += '</ol></li>';
  return `<nav class="toc" aria-label="目录"><p class="toc-title">目录</p><ol>${html}</ol></nav>`;
}

const CSS = `
:root{
  /* 版式：左侧固定目录 + 右侧单栏正文，图表可宽于正文行宽；色彩上蓝色标示核心流程，绿色标示建议新增，红色只用于紧急 */
  ${vars(light)}
  --font-display:${fonts.display};
  --font-body:${fonts.body};
  --font-mono:${fonts.mono};
  --measure:44em;
}
@media (prefers-color-scheme: dark){:root:not([data-theme="light"]){${vars(dark)}color-scheme:dark}}
:root[data-theme="dark"]{${vars(dark)}color-scheme:dark}
@media print{:root,:root:not([data-theme="light"]),:root[data-theme="dark"]{${vars(light)}color-scheme:light}}

*,*::before,*::after{box-sizing:border-box}
html{scroll-behavior:smooth;-webkit-text-size-adjust:100%}
@media (prefers-reduced-motion: reduce){html{scroll-behavior:auto}}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.8 var(--font-body);font-feature-settings:"palt" 0}
a{color:var(--accent);text-decoration:none}
a:hover{text-decoration:underline}
a:focus-visible{outline:2px solid var(--accent);outline-offset:2px;border-radius:2px}
strong{font-weight:700;color:var(--ink)}

.page{max-width:1280px;margin:0 auto;padding-left:max(16px,env(safe-area-inset-left,0px));padding-right:max(16px,env(safe-area-inset-right,0px));padding-block:0 72px;display:grid;grid-template-columns:232px minmax(0,1fr);column-gap:56px}

/* 头部 */
.hero{grid-column:1/-1;padding-block:56px 36px;border-bottom:1px solid var(--line);margin-bottom:8px;display:grid;gap:18px}
.eyebrow{margin:0;font:500 12.5px/1.4 var(--font-mono);letter-spacing:.14em;color:var(--accent)}
.hero h1{margin:0;font:700 clamp(30px,4.4vw,46px)/1.25 var(--font-display);letter-spacing:.02em;text-wrap:balance}
.hero .lead{margin:0;font-size:17.5px;color:var(--muted);max-width:var(--measure)}
.hero-meta{display:flex;flex-wrap:wrap;gap:8px 32px;margin:6px 0 0;padding:0}
.hero-meta div{display:flex;gap:10px;align-items:baseline}
.hero-meta dt{font:500 12px/1.4 var(--font-mono);letter-spacing:.08em;color:var(--muted)}
.hero-meta dd{margin:0;font-size:14.5px}
.trace{display:block;width:100%;max-width:720px;height:auto;margin-top:8px}
.trace-band{fill:var(--accent-soft)}
.trace-line{fill:none;stroke:var(--accent);stroke-width:1.4;stroke-linejoin:round}
.trace-lbl{font:500 11.5px var(--font-body);fill:var(--muted)}
.trace-lbl.is-task{fill:var(--accent)}
.trace-ch{font:500 12px var(--font-mono);fill:var(--muted)}

/* 目录 */
.toc{position:sticky;top:env(safe-area-inset-top,0px);align-self:start;max-height:100vh;overflow:auto;padding-block:32px;font-size:14px;line-height:1.5}
.toc-title{margin:0 0 12px;font:500 12px/1.4 var(--font-mono);letter-spacing:.14em;color:var(--muted)}
.toc ol{list-style:none;margin:0;padding:0}
.toc > ol > li{margin-bottom:12px}
.toc > ol > li > a{font-weight:700;color:var(--ink)}
.toc li li a{color:var(--muted)}
.toc a{display:flex;gap:8px;padding:3px 0}
.toc a:hover{color:var(--accent);text-decoration:none}
.toc li ol{margin-top:2px}
.toc .no{font-family:var(--font-mono);font-size:12px;color:var(--muted);min-width:2.2em;padding-top:1px}

main{min-width:0;max-width:940px;padding-top:24px}
main > p,main > .list,main > .callout{max-width:var(--measure)}

/* 标题 */
.sec{margin:72px 0 20px;padding-top:20px;border-top:2px solid var(--ink);font:700 28px/1.35 var(--font-display);display:flex;gap:16px;align-items:baseline;text-wrap:balance;scroll-margin-top:16px}
.sec:first-child{margin-top:24px}
.sec .no{font:500 15px/1 var(--font-mono);color:var(--accent);letter-spacing:.06em}
.sub{margin:48px 0 14px;font-size:20px;line-height:1.45;font-weight:700;display:flex;gap:12px;align-items:baseline;scroll-margin-top:16px}
.sub .no{font:500 14px/1 var(--font-mono);color:var(--muted)}
.minor{margin:28px 0 8px;font-size:16.5px;font-weight:700}
p{margin:0 0 14px}

/* 列表 */
.list{margin:0 0 18px;padding-left:1.4em}
.list li{margin-bottom:8px;padding-left:4px}
.list li::marker{color:var(--muted)}
.steps{counter-reset:none}
.steps li::marker{font:500 13.5px var(--font-mono);color:var(--accent)}

/* 行内标签 */
.tag{display:inline-block;margin:0 2px;padding:0 6px;border-radius:4px;font-size:12px;line-height:20px;font-weight:700;color:var(--improve);background:var(--improve-soft);vertical-align:1px;white-space:nowrap}
.chip{display:inline-block;padding:0 7px;border-radius:999px;font:500 11.5px/20px var(--font-mono);letter-spacing:.04em;white-space:nowrap;vertical-align:1px}
.chip.p0{color:var(--crit);background:var(--crit-soft)}
.chip.p1{color:var(--warn);background:var(--warn-soft)}
.chip.p2{color:var(--muted);background:var(--surface-2)}
.chip.must{color:var(--on-accent);background:var(--accent);font-family:var(--font-body);font-weight:700}
.chip.should{color:var(--accent);background:var(--accent-soft);font-family:var(--font-body);font-weight:700}
.chip.could,.chip.tbd{color:var(--muted);background:var(--surface-2);font-family:var(--font-body);font-weight:700}

/* 摘要数字 */
.facts{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:1px;margin:22px 0 8px;background:var(--line);border:1px solid var(--line);border-radius:10px;overflow:hidden;max-width:var(--measure)}
.facts div{background:var(--surface);padding:14px 16px}
.facts dt{font:700 30px/1.1 var(--font-display);color:var(--accent);font-variant-numeric:tabular-nums}
.facts dd{margin:6px 0 0;font-size:13.5px;line-height:1.45;color:var(--muted)}

/* 提示框 */
.callout{margin:22px 0;padding:18px 22px 8px;border-radius:10px;background:var(--surface);border:1px solid var(--line)}
.callout.is-improve{background:var(--improve-soft);border-color:transparent}
.callout-title{margin:0 0 10px;font-weight:700;font-size:15px}
.callout.is-improve .callout-title{color:var(--improve)}
.callout .list{margin-bottom:10px}

/* 表格 */
.tbl{margin:18px 0 24px;overflow-x:auto;border:1px solid var(--line);border-radius:10px;background:var(--surface)}
table{width:100%;min-width:560px;border-collapse:collapse;font-size:14.5px;line-height:1.65}
th,td{padding:10px 14px;text-align:left;vertical-align:top;border-bottom:1px solid var(--line)}
thead th{font-size:13px;font-weight:700;color:var(--muted);background:var(--surface-2);letter-spacing:.02em}
tbody th{font-weight:700}
tbody tr:last-child > *{border-bottom:0}
tr.grp th{padding-top:14px;font:500 12.5px var(--font-mono);letter-spacing:.06em;color:var(--accent);background:var(--surface)}

/* 五期语料卡片 */
.phases{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px;margin:18px 0 26px}
.phase{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:14px 14px 12px;display:flex;flex-direction:column}
.phase h5{margin:0 0 10px;font:700 17px/1.3 var(--font-display)}
.phase ul{list-style:none;margin:0;padding:0;display:grid;gap:6px;flex:1}
.phase li{display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:14.5px;line-height:1.5;padding-bottom:6px;border-bottom:1px dashed var(--line)}
.phase-yn{margin:10px 0 0;font-size:13px;color:var(--muted)}

/* 图 */
.fig{margin:22px 0 30px;background:var(--fig-bg);border:1px solid var(--line);border-radius:12px;overflow:hidden}
.fig-scroll{overflow-x:auto;padding:18px 18px 8px}
.fig figcaption{padding:10px 18px 14px;font-size:13.5px;line-height:1.6;color:var(--muted);border-top:1px solid var(--line)}
.fig-no{font-weight:700;color:var(--ink);margin-right:10px}

.cite{font:500 11px/1 var(--font-mono);margin-left:1px;white-space:nowrap}
.cite a{color:var(--accent)}
.refs{list-style:none;margin:16px 0 0;padding:0;display:grid;gap:10px;font-size:14px;line-height:1.65;max-width:var(--measure)}
.refs li{display:grid;grid-template-columns:3.2em minmax(0,1fr);scroll-margin-top:16px}
.refs li:target{background:var(--accent-soft);border-radius:6px}
.ref-no{font:500 13px/1.65 var(--font-mono);color:var(--muted)}
.refs a{overflow-wrap:anywhere}
.figref{white-space:nowrap}
.scr-fig{background:var(--surface-2)}
.scr-wrap{display:grid;gap:22px;padding:24px}
.scr-stage{min-width:0}
.is-phone .scr-wrap{grid-template-columns:300px minmax(0,1fr);align-items:start;gap:32px}
.scr-notes{list-style:none;counter-reset:note;margin:0;padding:0;display:grid;gap:10px;font-size:14.5px;line-height:1.65}
.is-bed .scr-notes,.is-desk .scr-notes{grid-template-columns:repeat(2,minmax(0,1fr));column-gap:28px}
.scr-notes li{counter-increment:note;display:grid;grid-template-columns:24px minmax(0,1fr);gap:10px}
.scr-notes li::before{content:counter(note);width:22px;height:22px;margin-top:2px;border-radius:50%;background:#FF5A1F;color:#fff;font:700 12px/22px var(--font-body);text-align:center}
@media (max-width:720px){.is-phone .scr-wrap{grid-template-columns:minmax(0,1fr)}.is-phone .dev{max-width:280px}.is-bed .scr-notes,.is-desk .scr-notes{grid-template-columns:minmax(0,1fr)}.scr-wrap{padding:14px}}
.doc-foot{margin-top:72px;padding-top:18px;border-top:1px solid var(--line);font-size:13px;color:var(--muted)}

@media (max-width:1080px){
  .page{grid-template-columns:minmax(0,1fr)}
  .toc{position:static;max-height:none;padding-block:20px 0;border-bottom:1px solid var(--line)}
  .toc > ol{columns:2;column-gap:24px}
  .toc > ol > li{break-inside:avoid;margin-bottom:6px}
  .toc li ol{display:none}
  .phases{grid-template-columns:repeat(5,minmax(150px,1fr));overflow-x:auto;padding-bottom:6px}
}
@media (max-width:640px){
  body{font-size:15.5px}
  .hero{padding-block:36px 26px}
  .toc > ol{columns:1}
  .facts{grid-template-columns:repeat(2,minmax(0,1fr))}
  .phases{grid-template-columns:minmax(0,1fr);overflow:visible}
  .sec{font-size:24px;margin-top:56px}
  .fig-scroll{padding:12px 12px 6px}
}
@media print{
  body{background:#fff}
  .toc{display:none}
  .page{display:block;max-width:none}
  .fig,.tbl,.phase,.callout{break-inside:avoid}
  .fig-inner{min-width:0!important}
  .sec{break-before:page}
}
${FIG_CSS}
${SCREEN_CSS}
`;

function build() {
  const body = blocks.map(renderBlock).join('\n');
  const html = `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>${esc(meta.shortTitle)}</title>
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="claude:viewport-fit-sides" content="cover">
<meta name="description" content="${esc(meta.subtitle)}">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="${GOOGLE_FONTS}">
<style>${CSS}</style>
</head>
<body>
<div class="page">
<header class="hero">
<p class="eyebrow">${esc(meta.eyebrow)} ${esc(meta.version)}</p>
<h1>${esc(meta.title)}</h1>
<p class="lead">${esc(meta.subtitle)}</p>
<dl class="hero-meta">
<div><dt>版本</dt><dd>${esc(meta.version)}</dd></div>
<div><dt>日期</dt><dd>${esc(meta.date)}</dd></div>
<div><dt>范围</dt><dd>${esc(meta.scope)}</dd></div>
<div><dt>技术路线</dt><dd>${esc(meta.stack)}</dd></div>
<div><dt>状态</dt><dd>${esc(meta.status)}</dd></div>
</dl>
${eegTrace()}
</header>
${toc()}
<main>
${body}
<p class="doc-foot">${esc(meta.title)} · ${esc(meta.version)} · ${esc(meta.date)}。上标 [n] 为参考文献编号；界面设计稿中的橙色圆形编号为标注，对应图中说明。</p>
</main>
</div>
</body>
</html>
`;
  fs.writeFileSync(OUT, html);
  console.log('wrote', OUT, (html.length / 1024).toFixed(1) + ' KB');
}

build();

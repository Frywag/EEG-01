'use strict';
// 行内标记解析：**加粗**、{+标签}、[P0]/[必须] 等标签、[@key1,key2] 文献引用、[#id] 图号引用
// 返回 [{ text, bold, improve, chip, cite, figref }]

const TOKEN = /\{\+(.+?)\}|\[(P[012]|必须|应该|可以|必做|建议|可选|待决策)\]|\[@([\w,]+)\]|\[#(\w+)\]/g;

function parseInline(str) {
  const out = [];
  String(str)
    .split(/(\*\*.+?\*\*)/)
    .forEach((seg) => {
      if (!seg) return;
      const bold = seg.startsWith('**') && seg.endsWith('**');
      const body = bold ? seg.slice(2, -2) : seg;
      let last = 0;
      for (const m of body.matchAll(TOKEN)) {
        if (m.index > last) out.push({ text: body.slice(last, m.index), bold });
        if (m[1]) out.push({ text: m[1], improve: true });
        else if (m[2]) out.push({ text: m[2], chip: m[2] });
        else if (m[3]) out.push({ cite: m[3].split(',') });
        else out.push({ figref: m[4] });
        last = m.index + m[0].length;
      }
      if (last < body.length) out.push({ text: body.slice(last), bold });
    });
  return out;
}

// 按正文首次出现的顺序给文献编号（顺序编码制）
function numberCitations(blocks, refs) {
  const order = [];
  const visit = (str) => {
    for (const tk of parseInline(str)) {
      if (!tk.cite) continue;
      for (const k of tk.cite) {
        if (!refs[k]) throw new Error('未定义的文献：' + k);
        if (!order.includes(k)) order.push(k);
      }
    }
  };
  const walk = (b) => {
    if (typeof b === 'string') return visit(b);
    if (Array.isArray(b)) return b.forEach(walk);
    if (!b || typeof b !== 'object') return;
    if (b.text) visit(b.text);
    if (b.items) b.items.forEach(walk);
    if (b.rows) b.rows.forEach((r) => Array.isArray(r) && r.forEach(walk));
    if (b.body) b.body.forEach((x) => (typeof x === 'string' ? visit(x) : walk(x.ol || x.ul)));
    if (b.notes) b.notes.forEach(walk);
  };
  blocks.forEach(walk);
  const unused = Object.keys(refs).filter((k) => !order.includes(k));
  if (unused.length) throw new Error('未被引用的文献：' + unused.join(', '));
  const num = Object.fromEntries(order.map((k, i) => [k, i + 1]));
  return { order, num };
}

// [1,2,3,5] → [[1,3],[5,5]]，用于把连续编号写成 1–3
function citeRanges(nums) {
  const s = [...new Set(nums)].sort((a, b) => a - b);
  const out = [];
  for (const n of s) {
    const last = out[out.length - 1];
    if (last && n === last[1] + 1) last[1] = n;
    else out.push([n, n]);
  }
  return out;
}

// 图号：流程图与界面稿统一按出现顺序编号
function numberFigures(blocks) {
  const num = {};
  let n = 0;
  for (const b of blocks) {
    if (b.t === 'fig') num[b.fig] = ++n;
    else if (b.t === 'screen') num[b.screen] = ++n;
    else if (b.t === 'screens') num[b.id] = ++n;
  }
  return num;
}

module.exports = { parseInline, numberCitations, citeRanges, numberFigures };

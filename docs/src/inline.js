'use strict';
// 行内标记解析：**加粗**、{+标签}、[P0]/[必做] 等等级标签
// 返回 [{ text, bold, improve, chip }]

const CHIP = /\{\+(.+?)\}|\[(P[012]|必做|建议|可选|待决策)\]/g;

function parseInline(str) {
  const out = [];
  String(str)
    .split(/(\*\*.+?\*\*)/)
    .forEach((seg) => {
      if (!seg) return;
      const bold = seg.startsWith('**') && seg.endsWith('**');
      const body = bold ? seg.slice(2, -2) : seg;
      let last = 0;
      for (const m of body.matchAll(CHIP)) {
        if (m.index > last) out.push({ text: body.slice(last, m.index), bold });
        if (m[1]) out.push({ text: m[1], improve: true });
        else out.push({ text: m[2], chip: m[2] });
        last = m.index + m[0].length;
      }
      if (last < body.length) out.push({ text: body.slice(last), bold });
    });
  return out;
}

module.exports = { parseInline };

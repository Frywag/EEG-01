'use strict';
// 界面设计稿：床旁显示屏、照护端 App、护士站看板。
// 用 HTML/CSS 绘制；所有尺寸以 --u 为单位（设计稿中 1u = 16px），随容器宽度等比缩放。
// HTML 文档直接内嵌；Word 文档由 render-figures.js 截图为 PNG。
// 稿中的橙色圆形编号是标注，与正文中的界面说明一一对应，不属于界面本身。

const u = (n) => `calc(var(--u) * ${n})`;
const mk = (n, pos = '') => `<mark class="mk${pos ? ' ' + pos : ''}">${n}</mark>`;

// ───────────── 图标 ─────────────
const ICON = {
  speaker: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 9h4l5-4v14l-5-4H3z" fill="currentColor"/><path d="M15.5 8.5a5 5 0 0 1 0 7M18 6a8.5 8.5 0 0 1 0 12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>',
  bell: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 16v-5a6 6 0 0 1 12 0v5l1.6 2.2H4.4z" fill="currentColor"/><path d="M9.8 20a2.2 2.2 0 0 0 4.4 0z" fill="currentColor"/></svg>',
  check: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12.5l4.2 4.2L19 7" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  pause: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="6" y="5" width="4" height="14" rx="1" fill="currentColor"/><rect x="14" y="5" width="4" height="14" rx="1" fill="currentColor"/></svg>',
  chat: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 5h16v11H9l-5 4z" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg>',
  list: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M8 7h12M8 12h12M8 17h12M4 7h.01M4 12h.01M4 17h.01" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/></svg>',
  head: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="13" r="8" fill="none" stroke="currentColor" stroke-width="2"/><path d="M10 4.6L12 2l2 2.6" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg>',
  gear: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3.2" fill="none" stroke="currentColor" stroke-width="2"/><path d="M12 2.5v3M12 18.5v3M2.5 12h3M18.5 12h3M5.3 5.3l2.1 2.1M16.6 16.6l2.1 2.1M5.3 18.7l2.1-2.1M16.6 7.4l2.1-2.1" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>',
  phone: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6.6 3h3l1.5 4-2 1.3a11 11 0 0 0 6.6 6.6l1.3-2 4 1.5v3A2.6 2.6 0 0 1 18.4 20 15.4 15.4 0 0 1 4 5.6 2.6 2.6 0 0 1 6.6 3z" fill="currentColor"/></svg>',
};
const signalBars = (n, cls = '') =>
  `<span class="bars ${cls}" aria-hidden="true">${[1, 2, 3, 4].map((i) => `<i class="${i <= n ? 'on' : ''}" style="height:${25 * i}%"></i>`).join('')}</span>`;

// 头部电极示意（国际 10-20 系统，俯视，鼻尖朝上）
const ELECTRODES = (() => {
  const R = 34, cx = 50, cy = 55;
  const ring = { Fp1: -18, Fp2: 18, F8: 54, T8: 90, P8: 126, O2: 162, O1: -162, P7: -126, T7: -90, F7: -54 };
  const pos = {};
  for (const [k, a] of Object.entries(ring)) {
    const r = (a * Math.PI) / 180;
    pos[k] = [cx + R * Math.sin(r), cy - R * Math.cos(r)];
  }
  Object.assign(pos, { Fz: [50, 38], F3: [35.5, 37.5], F4: [64.5, 37.5], C3: [33, 55], Cz: [50, 55], C4: [67, 55], P3: [35.5, 72.5], Pz: [50, 72], P4: [64.5, 72.5] });
  return pos;
})();
function headMap(state = {}) {
  const dots = Object.entries(ELECTRODES)
    .map(([k, [x, y]]) => `<g class="el ${state[k] || 'ok'}"><circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="5"/><text x="${x.toFixed(1)}" y="${(y + 0.2).toFixed(1)}">${k}</text></g>`)
    .join('');
  return `<svg class="headmap" viewBox="0 0 100 108" aria-hidden="true"><path d="M45 14 L50 7 L55 14" class="hm-line"/><ellipse cx="7" cy="55" rx="3" ry="8" class="hm-line"/><ellipse cx="93" cy="55" rx="3" ry="8" class="hm-line"/><circle cx="50" cy="55" r="42" class="hm-head"/>${dots}</svg>`;
}

// ───────────── 床旁显示屏（1280 × 800，深色）─────────────
const PHASE1 = [
  ['我手脚麻', 'p1', '不适'],
  ['我饿了', 'p2', '日常'],
  ['我头痛', 'p1', '不适'],
  ['快来人！', 'p0', '紧急'],
];

function bedTop(state, stateCls, extra = '') {
  return `<header class="b-top">
<span class="b-who">3 床 · 张××</span><span class="b-pack">第一期语料包</span>
<span class="sp"></span>
<span class="pill ${stateCls}"><i></i>${state}</span>
<span class="b-sig">${signalBars(4, 'b')}信号良好</span>
<span class="b-time">14:32</span>${extra}
</header>`;
}

const SCREENS = {
  bedIdle: {
    device: 'bed',
    html: () => `<div class="scr bed">
${bedTop('监测中', 'st-ok', mk(1, 'mk-top'))}
<main class="b-main">
  <p class="b-hint">需要帮助时，请在心里想象说出下面的话</p>
  <div class="b-cards rel">${PHASE1.map(([t, c, l]) => `<div class="b-card ${c === 'p0' ? 'is-p0' : ''}"><span class="lv ${c}">${l}</span><b>${t}</b></div>`).join('')}${mk(2)}</div>
  <div class="b-yn"><div>是</div><div class="rel">否${mk(3)}</div><span>回答照护者提问时使用</span></div>
</main>
<footer class="b-foot rel"><span class="dot ok"></span>最近一条：14:05　我饿了　·　已处理${mk(4, 'mk-in')}</footer>
</div>`,
  },

  bedOutput: {
    device: 'bed',
    html: () => `<div class="scr bed">
${bedTop('识别结果', 'st-blue')}
<main class="b-main center">
  <p class="b-label">使用者说</p>
  <div class="b-result rel">我饿了${mk(1)}</div>
  <div class="b-meta rel"><span class="spk">${ICON.speaker}正在语音播报</span><span class="sep"></span><span>${ICON.check}已推送照护端　14:32:05</span>${mk(2, 'mk-r')}</div>
  <div class="b-strip rel">${PHASE1.map(([t]) => `<span class="${t === '我饿了' ? 'on' : ''}">${t}</span>`).join('')}${mk(3, 'mk-r')}</div>
  <div class="b-cool rel"><div class="bar"><i style="width:62%"></i></div><span>3 秒后继续监测</span>${mk(4, 'mk-r')}</div>
</main>
</div>`,
  },

  bedAlarm: {
    device: 'bed',
    html: () => `<div class="scr bed alarm">
<header class="b-top"><span class="b-who">3 床 · 张××</span><span class="b-pack">第一期语料包</span><span class="sp"></span><span class="pill st-white"><i></i>紧急报警</span><span class="b-time">14:32</span></header>
<main class="b-main center">
  <div class="a-icon rel">${ICON.bell}${mk(1)}</div>
  <div class="a-text">快来人！</div>
  <div class="a-sent rel">已呼叫护士站　·　已通知家属 王女士${mk(2, 'mk-r')}</div>
  <div class="a-timer rel">报警已持续　00:42${mk(3, 'mk-r')}</div>
</main>
<footer class="b-foot alarm rel">照护者到场后，请在照护端点击“我已到场”解除报警${mk(4, 'mk-in')}</footer>
</div>`,
  },

  bedConfirm: {
    device: 'bed',
    html: () => `<div class="scr bed">
${bedTop('确认模式', 'st-teal', mk(1, 'mk-top'))}
<main class="b-main">
  <div class="q-bubble rel"><span>照护者提问</span><b>你是不是想说“我饿了”？</b>${mk(2)}</div>
  <p class="b-hint">听到“嘀”声后，请想象说出　是　或　否</p>
  <div class="q-opts rel"><div>是</div><div>否</div>${mk(4)}</div>
  <div class="q-timer rel"><div class="bar teal"><i style="width:58%"></i></div><span>作答中　剩余 3 秒</span>${mk(3, 'mk-r')}</div>
</main>
<footer class="b-foot">答“是”：确认需求　·　答“否”：照护者继续提问</footer>
</div>`,
  },

  bedCalib: {
    device: 'bed',
    html: () => {
      const items = [['是', 4], ['否', 4], ['我手脚麻', 4], ['我饿了', 4], ['我头痛', 2], ['快来人！', 0]];
      return `<div class="scr bed">
${bedTop('快速校准', 'st-blue')}
<main class="b-main row">
  <aside class="c-side rel"><p class="c-h">校准进度　18 / 24</p>${items
    .map(([t, n]) => `<div class="c-item ${n === 4 ? 'done' : n ? 'cur' : ''}"><span>${t}</span><span class="c-dots">${[0, 1, 2, 3].map((i) => `<i class="${i < n ? 'on' : ''}"></i>`).join('')}</span></div>`)
    .join('')}${mk(1)}</aside>
  <section class="c-main">
    <div class="c-steps rel"><span>准备</span><span>提示</span><span class="on">言语想象</span><span>休息</span>${mk(3, 'mk-r')}</div>
    <p class="c-say">请想象说出</p>
    <div class="c-word rel">我头痛${mk(2)}</div>
    <div class="c-count"><div class="bar"><i style="width:40%"></i></div><span>3</span></div>
    <div class="c-rules rel"><span>不发声</span><span>不动嘴唇和舌头</span><span>保持放松</span>${mk(4, 'mk-r')}</div>
  </section>
</main>
</div>`;
    },
  },

  bedSignal: {
    device: 'bed',
    html: () => `<div class="scr bed">
${bedTop('已暂停', 'st-amber', mk(1, 'mk-top'))}
<main class="b-main row s-row">
  <div class="s-map rel">${headMap({ T7: 'bad', C3: 'warn' })}${mk(2)}</div>
  <section class="s-info">
    <h3>信号不佳，已暂停识别</h3>
    <p>请照护者检查标红的电极，信号恢复后自动继续。</p>
    <ul class="s-list rel"><li><i class="dot bad"></i><b>T7</b>接触不良　·　调整电极帽位置</li><li><i class="dot warn"></i><b>C3</b>阻抗偏高　·　补充导电膏</li>${mk(3)}</ul>
    <div class="s-legend"><span><i class="dot ok"></i>良好</span><span><i class="dot warn"></i>偏高</span><span><i class="dot bad"></i>脱落</span></div>
  </section>
</main>
</div>`,
  },

  // ───────────── 照护端 App（390 × 844，浅色）─────────────
  appHome: {
    device: 'phone',
    html: () => `<div class="scr phone">
<div class="p-status"><span>14:32</span><span>5G　86%</span></div>
<header class="p-head rel"><div><div class="p-title">3 床 · 张××</div><div class="p-sub">第一期语料包　·　EEG 已连接</div></div><span class="pill st-ok light"><i></i>监测中</span>${mk(1)}</header>
<div class="p-body">
  <div class="p-card p-sigcard rel">${signalBars(4, 'p')}<div><b>信号良好</b><span>19 / 19 电极合格</span></div><span class="p-link">详情 ›</span>${mk(2)}</div>
  <p class="p-sec">最近消息</p>
  <div class="p-card p-list rel">
    <div class="msg"><span class="t">14:32</span><span class="c p0">紧急</span><b>快来人！</b><span class="s ok">已处理 · 王护士</span></div>
    <div class="msg"><span class="t">14:05</span><span class="c p2">日常</span><b>我饿了</b><span class="s ok">已处理</span></div>
    <div class="msg rel"><span class="t">13:40</span><span class="c cf">确认</span><b>想喝水</b><span class="s">语料外 · 已记录</span>${mk(4)}</div>
    <div class="msg"><span class="t">13:12</span><span class="c p1">不适</span><b>我头痛</b><span class="s todo">待处理</span></div>
    ${mk(3)}
  </div>
  <div class="p-actions rel"><span class="btn pri">${ICON.chat}发起提问</span><span class="btn alt">${ICON.pause}暂停识别</span>${mk(5)}</div>
</div>
<nav class="p-tabs"><span class="on">${ICON.chat}实时</span><span>${ICON.list}记录</span><span>${ICON.head}设备</span><span>${ICON.gear}设置</span></nav>
</div>`,
  },

  appAsk: {
    device: 'phone',
    html: () => `<div class="scr phone">
<div class="p-status"><span>14:36</span><span>5G　85%</span></div>
<header class="p-head"><div><div class="p-title">‹　提问助手</div><div class="p-sub">3 床 · 张××</div></div><span class="pill st-teal light"><i></i>确认模式</span></header>
<div class="p-body">
  <div class="p-card p-warn"><b>未能识别清楚</b><span>请向使用者提问，使用者只需回答 是 / 否</span></div>
  <p class="p-sec">建议先问</p>
  <div class="p-cands rel">
    <div class="cand"><span class="k">候选 1</span><b>你是不是想说“我饿了”？</b><span class="say">${ICON.speaker}代问</span></div>
    <div class="cand"><span class="k">候选 2</span><b>你是不是想说“我头痛”？</b><span class="say">${ICON.speaker}代问</span></div>
    ${mk(1)}
  </div>
  <div class="p-guide rel">都不是？查看提问指引 ›${mk(2)}</div>
  <div class="p-go rel"><span class="btn pri big">开始作答</span><span class="p-note">问完后点击　·　作答时间 4 秒</span>${mk(3)}</div>
  <div class="p-card p-result rel"><div><span>上一次回答</span><b class="no">否</b></div><span>问：你是不是想说“我头痛”？</span>${mk(4)}</div>
  <span class="btn alt rel">结束提问${mk(5)}</span>
</div>
</div>`,
  },

  appAlarm: {
    device: 'phone',
    html: () => `<div class="scr phone alarm">
<div class="p-status"><span>14:32</span><span>5G　86%</span></div>
<div class="pa-body">
  <div class="pa-icon rel">${ICON.bell}${mk(1)}</div>
  <p class="pa-tag">紧急报警</p>
  <p class="pa-who">3 床 · 张××</p>
  <div class="pa-text rel">快来人！${mk(2)}</div>
  <p class="pa-time">14:32:10　·　已持续 00:42</p>
  <p class="pa-note">床旁屏正在声光报警　·　护士站已收到</p>
  <div class="pa-btns rel"><span class="btn white big">我已到场</span><span class="btn ghost">${ICON.phone}联系护士站</span>${mk(3)}</div>
</div>
</div>`,
  },

  appSignal: {
    device: 'phone',
    html: () => `<div class="scr phone">
<div class="p-status"><span>08:15</span><span>5G　92%</span></div>
<header class="p-head"><div><div class="p-title">‹　佩戴与信号检查</div><div class="p-sub">3 床 · 张××</div></div></header>
<div class="p-body">
  <div class="p-card p-sum rel"><b>17 / 19</b><span>电极合格</span>${mk(1)}</div>
  <div class="p-card p-map rel">${headMap({ T7: 'bad', C3: 'warn' })}<div class="s-legend sm"><span><i class="dot ok"></i>良好</span><span><i class="dot warn"></i>偏高</span><span><i class="dot bad"></i>脱落</span></div>${mk(2)}</div>
  <div class="p-card p-issues rel">
    <div class="iss"><i class="dot bad"></i><b>T7</b><span>接触不良<br>调整电极帽位置</span></div>
    <div class="iss"><i class="dot warn"></i><b>C3</b><span>阻抗偏高（42 kΩ）<br>补充导电膏</span></div>
    ${mk(3)}
  </div>
  <div class="p-actions rel"><span class="btn alt">重新检测</span><span class="btn pri off">开始校准</span>${mk(4)}</div>
</div>
</div>`,
  },

  // ───────────── 护士站看板（1440 × 900，浅色）─────────────
  nurse: {
    device: 'desk',
    html: () => {
      const beds = [
        ['1 床', '李××', '监测中', 'st-ok', '13:50　我想休息了', 'p2', '', '12:31　我要坐起来', '信号良好　·　今日 4 条'],
        ['2 床', '王××', '确认模式', 'st-teal', '照护者正在提问', '', '', '13:58　确认：是　想翻身', '信号良好　·　今日 6 条'],
        ['3 床', '张××', '紧急报警', 'st-red', '14:32　快来人！', 'p0', 'is-alarm', '14:05　我饿了　已处理', '信号良好　·　今日 5 条'],
        ['5 床', '赵××', '已暂停', 'st-amber', '信号不佳，等待检查电极', '', 'is-warn', '14:12　T7 接触不良', '已暂停 20 分钟'],
        ['6 床', '陈××', '监测中', 'st-ok', '14:20　我很冷', 'p1', 'has-todo', '11:47　谢谢你来看我', '信号良好　·　今日 3 条'],
        ['8 床', '—', '未佩戴', 'st-off', '设备离线', '', 'is-off', '上次使用：昨天 21:10', '—'],
      ];
      const log = [
        ['14:32', 'p0', '3 床', '快来人！'],
        ['14:20', 'p1', '6 床', '我很冷　待处理'],
        ['14:12', '', '5 床', '信号异常，已暂停'],
        ['14:05', 'p2', '3 床', '我饿了　已处理'],
        ['13:58', '', '2 床', '确认：是　想翻身'],
        ['13:50', 'p2', '1 床', '我想休息了　已处理'],
      ];
      return `<div class="scr desk">
<header class="d-top"><b>护士站　脑机接口沟通看板</b><span>在线 5 床　·　未佩戴 1 床</span><span class="sp"></span><span>2026-10-26　14:32</span></header>
<div class="d-alert rel">${ICON.bell}<b>3 床 张××　快来人！</b><span>已持续 00:42　·　照护端未确认</span><span class="sp"></span><span class="btn white">已安排处理</span>${mk(1)}</div>
<div class="d-main">
  <div class="d-grid rel">${beds
    .map(
      ([bed, name, st, cls, last, lv, extra, prev, foot], i) => `<div class="d-bed ${extra}${i === 4 ? ' rel' : ''}"><div class="d-bh"><b>${bed}</b><span>${name}</span><span class="pill ${cls} light"><i></i>${st}</span></div><div class="d-last">${lv ? `<span class="c ${lv}">${{ p0: '紧急', p1: '不适', p2: '日常' }[lv]}</span>` : ''}${last}</div><div class="d-prev">${prev}</div><div class="d-foot">${foot}${extra === 'has-todo' ? `<span class="d-todo">待处理</span>${mk(3)}` : ''}</div></div>`
    )
    .join('')}${mk(2)}</div>
  <aside class="d-log rel"><p class="d-lh">今日事件</p>${log
    .map(([t, lv, bed, txt]) => `<div class="d-li"><span class="t">${t}</span>${lv ? `<span class="c ${lv}">${{ p0: '紧急', p1: '不适', p2: '日常' }[lv]}</span>` : '<span class="c sys">系统</span>'}<b>${bed}</b><span>${txt}</span></div>`)
    .join('')}${mk(4)}</aside>
</div>
</div>`;
    },
  },
};

// 设计稿尺寸：设计宽度（px）与 1u 对应的格数
const DEVICE = {
  bed: { w: 1280, h: 800, units: 80 },
  phone: { w: 390, h: 844, units: 24.375 },
  desk: { w: 1440, h: 900, units: 90 },
};

const SCREEN_CSS = `
.dev{container-type:inline-size;margin:0 auto;background:#11161C;box-shadow:0 10px 30px rgba(15,23,32,.18)}
.dev-bed{max-width:860px;border:12px solid #11161C;border-radius:20px}
.dev-phone{max-width:300px;border:9px solid #11161C;border-radius:40px}
.dev-desk{max-width:900px;border:10px solid #2B323B;border-radius:10px}
.scr{position:relative;overflow:hidden;width:100%;font-family:"Noto Sans SC","PingFang SC","Microsoft YaHei","WenQuanYi Zen Hei",sans-serif;font-size:var(--u);line-height:1.35;text-align:left;-webkit-font-smoothing:antialiased}
.scr *{box-sizing:border-box}
.scr svg{display:block}
.scr .sp{flex:1}
.scr .rel{position:relative}
.scr-bed,.bed{--u:calc(100cqw / ${DEVICE.bed.units});aspect-ratio:${DEVICE.bed.w} / ${DEVICE.bed.h}}
.phone{--u:calc(100cqw / ${DEVICE.phone.units});aspect-ratio:${DEVICE.phone.w} / ${DEVICE.phone.h};border-radius:31px}
.desk{--u:calc(100cqw / ${DEVICE.desk.units});aspect-ratio:${DEVICE.desk.w} / ${DEVICE.desk.h}}

/* 标注编号 */
.mk{position:absolute;z-index:9;top:${u(-0.9)};right:${u(-0.9)};width:${u(2)};height:${u(2)};border-radius:50%;background:#FF5A1F;color:#fff;font:700 ${u(1.1)}/${u(2)} "Noto Sans SC",sans-serif;text-align:center;box-shadow:0 0 0 ${u(0.22)} #fff,0 2px 6px rgba(0,0,0,.35);letter-spacing:0}
.phone .mk{width:${u(1.7)};height:${u(1.7)};font-size:${u(0.95)};line-height:${u(1.7)};top:${u(-0.7)};right:${u(-0.5)}}
.mk.mk-top{top:${u(0.4)};right:${u(0.4)}}
.mk.mk-in{top:50%;right:${u(1.2)};transform:translateY(-50%)}
.mk.mk-r{top:50%;right:${u(-2.8)};transform:translateY(-50%)}
.phone .mk.mk-r{right:${u(-2.2)}}
mark.mk{margin:0;padding:0;border:0}

/* 通用状态胶囊 */
.pill{display:inline-flex;align-items:center;gap:${u(0.55)};padding:${u(0.35)} ${u(1.05)};border-radius:999px;font-weight:700;font-size:${u(1.3)};white-space:nowrap}
.pill i{width:${u(0.65)};height:${u(0.65)};border-radius:50%;background:currentColor}
.st-ok{color:#3FCB86;background:rgba(63,203,134,.14)}
.st-blue{color:#6EA8FF;background:rgba(110,168,255,.16)}
.st-teal{color:#37C9B6;background:rgba(55,201,182,.16)}
.st-amber{color:#F2B13D;background:rgba(242,177,61,.16)}
.st-red{color:#E5484D;background:rgba(229,72,77,.14)}
.st-off{color:#8B97A5;background:rgba(139,151,165,.14)}
.st-white{color:#fff;background:rgba(255,255,255,.18)}
.pill.light{font-size:${u(0.85)};padding:${u(0.25)} ${u(0.7)}}
.light.st-ok{color:#14864F;background:#DDF4E8}.light.st-teal{color:#0E8576;background:#D9F3EF}.light.st-red{color:#B3302A;background:#FBE4E2}.light.st-amber{color:#94600F;background:#F8ECD6}.light.st-off{color:#66727F;background:#E9EDF1}
.bars{display:inline-flex;align-items:flex-end;gap:${u(0.15)};height:${u(1.1)}}
.bars i{width:${u(0.32)};border-radius:2px;background:rgba(255,255,255,.22)}
.bars.b i.on{background:#3FCB86}.bars.p i{background:#D4DCE4}.bars.p i.on{background:#14864F}
.dot{display:inline-block;width:${u(0.8)};height:${u(0.8)};border-radius:50%;flex:none}
.dot.ok{background:#3FCB86}.dot.warn{background:#F2B13D}.dot.bad{background:#E5484D}
.bar{height:${u(0.6)};border-radius:999px;background:rgba(255,255,255,.12);overflow:hidden}
.bar i{display:block;height:100%;border-radius:inherit;background:#6EA8FF}
.bar.teal i{background:#37C9B6}

/* 床旁屏 */
.bed{background:#0E141B;color:#F1F4F7;display:flex;flex-direction:column}
.b-top{position:relative;display:flex;align-items:center;gap:${u(1.8)};height:${u(5)};padding:0 ${u(3)};background:#141C25;border-bottom:1px solid #263241;font-size:${u(1.35)};flex:none}
.b-who{font-weight:700}.b-pack{color:#93A1B1}
.b-sig{display:inline-flex;align-items:center;gap:${u(0.6)};color:#B9C5D1}
.b-time{font-variant-numeric:tabular-nums;color:#B9C5D1}
.b-main{flex:1;display:flex;flex-direction:column;justify-content:center;gap:${u(2.2)};padding:${u(2)} ${u(4)};min-height:0}
.b-main.center{align-items:center;text-align:center}
.b-main.row{flex-direction:row;align-items:stretch}
.b-hint{margin:0;text-align:center;font-size:${u(1.7)};color:#A9B6C4}
.b-cards{display:grid;grid-template-columns:repeat(4,1fr);gap:${u(1.5)}}
.b-card{display:flex;flex-direction:column;justify-content:space-between;gap:${u(2)};min-height:${u(12)};padding:${u(1.5)} ${u(1.6)} ${u(1.8)};border-radius:${u(1.1)};background:#18212C;border:${u(0.14)} solid #263241}
.b-card b{font-size:${u(2.9)};font-weight:700;letter-spacing:.02em}
.b-card.is-p0{border-color:rgba(229,72,77,.65)}
.lv{align-self:flex-start;padding:${u(0.2)} ${u(0.75)};border-radius:${u(0.45)};font-size:${u(1.1)};font-weight:700}
.lv.p0{color:#FF8589;background:rgba(229,72,77,.18)}.lv.p1{color:#F5C064;background:rgba(242,177,61,.17)}.lv.p2{color:#B8C4D0;background:rgba(147,161,177,.16)}
.b-yn{display:flex;align-items:center;justify-content:center;gap:${u(1.5)}}
.b-yn div{width:${u(9)};height:${u(4.6)};display:grid;place-items:center;border-radius:${u(0.9)};background:#18212C;border:${u(0.14)} solid #263241;font-size:${u(2.3)};font-weight:700}
.b-yn span{margin-left:${u(0.8)};font-size:${u(1.3)};color:#93A1B1}
.b-foot{display:flex;align-items:center;gap:${u(1)};height:${u(4.2)};padding:0 ${u(3)};background:#141C25;border-top:1px solid #263241;font-size:${u(1.35)};color:#B3BFCB;flex:none}
.b-label{margin:0;font-size:${u(1.6)};color:#93A1B1;letter-spacing:.2em}
.b-result{padding:${u(1.2)} ${u(5)};border-radius:${u(1.6)};background:#16253A;border:${u(0.2)} solid #3C6FB8;font-size:${u(8)};font-weight:800;letter-spacing:.06em;line-height:1.15}
.b-meta{display:flex;align-items:center;gap:${u(1.4)};font-size:${u(1.5)};color:#C5D0DB}
.b-meta span{display:inline-flex;align-items:center;gap:${u(0.6)}}
.b-meta svg{width:${u(1.7)};height:${u(1.7)}}
.b-meta .spk{color:#6EA8FF}
.b-meta .sep{width:1px;height:${u(1.6)};background:#334153}
.b-strip{display:flex;gap:${u(1)}}
.b-strip span{padding:${u(0.6)} ${u(1.6)};border-radius:${u(0.7)};background:#18212C;border:${u(0.14)} solid #263241;font-size:${u(1.5)};color:#93A1B1}
.b-strip span.on{color:#fff;border-color:#3C6FB8;background:#16253A;font-weight:700}
.b-cool{display:flex;align-items:center;gap:${u(1)};width:${u(30)};font-size:${u(1.3)};color:#93A1B1}
.b-cool .bar{flex:1}
.alarm.bed{background:#9E1A20}
.alarm .b-top{background:#841419;border-color:#B33A40}
.alarm .b-pack{color:#F3C3C5}
.alarm .b-main{gap:${u(1.4)}}
.a-icon{display:grid;place-items:center;width:${u(7)};height:${u(7)};border-radius:50%;background:rgba(255,255,255,.16);box-shadow:0 0 0 ${u(1)} rgba(255,255,255,.08)}
.a-icon svg{width:${u(3.8)};height:${u(3.8)};color:#fff}
.a-text{font-size:${u(9.5)};font-weight:800;line-height:1.1;letter-spacing:.06em}
.a-sent{font-size:${u(2)};color:#FFE3E4}
.a-timer{padding:${u(0.5)} ${u(1.6)};border-radius:999px;background:rgba(0,0,0,.22);font-size:${u(1.6)};font-variant-numeric:tabular-nums}
.b-foot.alarm{justify-content:center;background:#841419;border-color:#B33A40;color:#FFE3E4}
.q-bubble{align-self:center;display:flex;flex-direction:column;align-items:center;gap:${u(0.5)};padding:${u(1.2)} ${u(3)};border-radius:${u(1.4)};background:#14302E;border:${u(0.15)} solid #2B8C80}
.q-bubble span{font-size:${u(1.3)};color:#7FD9CC}
.q-bubble b{font-size:${u(2.6)}}
.q-opts{display:grid;grid-template-columns:1fr 1fr;gap:${u(2.4)};width:${u(52)};align-self:center}
.q-opts div{display:grid;place-items:center;height:${u(12)};border-radius:${u(1.6)};background:#18212C;border:${u(0.18)} solid #2E5F5A;font-size:${u(6.5)};font-weight:800}
.q-timer{display:flex;align-items:center;gap:${u(1.2)};width:${u(52)};align-self:center;font-size:${u(1.4)};color:#7FD9CC}
.q-timer .bar{flex:1}
.c-side{width:${u(20)};flex:none;padding:${u(1.6)};border-radius:${u(1.2)};background:#141C25;border:${u(0.14)} solid #263241;display:flex;flex-direction:column;gap:${u(0.9)}}
.c-h{margin:0 0 ${u(0.4)};font-size:${u(1.35)};color:#93A1B1}
.c-item{display:flex;justify-content:space-between;align-items:center;font-size:${u(1.45)};color:#8D9AA8}
.c-item.done{color:#C5D0DB}.c-item.cur{color:#fff;font-weight:700}
.c-dots{display:flex;gap:${u(0.35)}}
.c-dots i{width:${u(0.75)};height:${u(0.75)};border-radius:50%;background:#2C3948}
.c-dots i.on{background:#6EA8FF}
.c-main{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:${u(1.6)}}
.c-steps{display:flex;gap:${u(0.6)}}
.c-steps span{padding:${u(0.45)} ${u(1.3)};border-radius:999px;font-size:${u(1.3)};color:#93A1B1;background:#18212C}
.c-steps span.on{color:#0E141B;background:#6EA8FF;font-weight:700}
.c-say{margin:0;font-size:${u(1.9)};color:#A9B6C4}
.c-word{font-size:${u(7.5)};font-weight:800;letter-spacing:.06em;line-height:1.1}
.c-count{display:flex;align-items:center;gap:${u(1)};width:${u(26)}}
.c-count .bar{flex:1}
.c-count span{font-size:${u(2)};font-weight:700;color:#6EA8FF;font-variant-numeric:tabular-nums}
.c-rules{display:flex;gap:${u(0.8)}}
.c-rules span{padding:${u(0.45)} ${u(1.2)};border-radius:${u(0.6)};border:${u(0.12)} solid #334153;font-size:${u(1.3)};color:#C5D0DB}
.s-row{gap:${u(4)};align-items:center;justify-content:center}
.s-map{width:${u(27)};flex:none}
.headmap{width:100%;height:auto}
.hm-head{fill:none;stroke:#5E6D7D;stroke-width:1.2}
.hm-line{fill:none;stroke:#5E6D7D;stroke-width:1.2}
.el circle{fill:#1F3A2E;stroke:#3FCB86;stroke-width:1}
.el text{font:700 3.4px "Noto Sans SC",sans-serif;fill:#BFEBD3;text-anchor:middle;dominant-baseline:central}
.el.warn circle{fill:#3D3014;stroke:#F2B13D}.el.warn text{fill:#FBE0A8}
.el.bad circle{fill:#4A1A1D;stroke:#E5484D;stroke-width:1.6}.el.bad text{fill:#FFC7C9}
.s-info{display:flex;flex-direction:column;gap:${u(1.4)};max-width:${u(34)}}
.s-info h3{margin:0;font-size:${u(3)};font-weight:800;color:#F5C064}
.s-info p{margin:0;font-size:${u(1.6)};color:#C5D0DB}
.s-list{list-style:none;margin:0;padding:${u(1.2)} ${u(1.4)};display:flex;flex-direction:column;gap:${u(0.9)};border-radius:${u(1)};background:#141C25;border:${u(0.14)} solid #263241}
.s-list li{display:flex;align-items:center;gap:${u(0.8)};font-size:${u(1.5)};color:#C5D0DB}
.s-list b{color:#fff;width:${u(2.6)}}
.s-legend{display:flex;gap:${u(1.4)};font-size:${u(1.2)};color:#93A1B1}
.s-legend span{display:inline-flex;align-items:center;gap:${u(0.4)}}

/* 照护端 App */
.phone{background:#F2F4F7;color:#16202B;display:flex;flex-direction:column}
.p-status{display:flex;justify-content:space-between;align-items:center;height:${u(2.6)};padding:0 ${u(1.6)};font-size:${u(0.85)};font-weight:700;flex:none}
.p-head{display:flex;align-items:flex-start;justify-content:space-between;gap:${u(0.6)};padding:${u(0.5)} ${u(1.2)} ${u(0.9)};flex:none}
.p-title{font-size:${u(1.35)};font-weight:800}
.p-sub{margin-top:${u(0.2)};font-size:${u(0.78)};color:#5B6979}
.p-body{flex:1;display:flex;flex-direction:column;gap:${u(0.75)};padding:0 ${u(1.2)} ${u(1)};min-height:0}
.p-card{background:#fff;border-radius:${u(0.9)};padding:${u(0.85)} ${u(0.95)};box-shadow:0 1px 2px rgba(16,24,40,.06)}
.p-sec{margin:${u(0.3)} 0 0;font-size:${u(0.8)};font-weight:700;color:#5B6979}
.p-sigcard{display:flex;align-items:center;gap:${u(0.8)}}
.p-sigcard div{display:flex;flex-direction:column;flex:1}
.p-sigcard b{font-size:${u(0.95)}}.p-sigcard span{font-size:${u(0.75)};color:#5B6979}
.p-link{font-size:${u(0.78)};color:#1D58A6}
.p-list{padding:${u(0.2)} ${u(0.95)}}
.msg{display:grid;grid-template-columns:${u(2.5)} auto 1fr auto;align-items:center;gap:${u(0.5)};padding:${u(0.7)} 0;border-bottom:1px solid #EDF0F3;font-size:${u(0.85)}}
.msg:last-of-type{border-bottom:0}
.msg .t{color:#7A8794;font-variant-numeric:tabular-nums}
.msg b{font-size:${u(0.95)}}
.msg .s{font-size:${u(0.72)};color:#7A8794;text-align:right}
.msg .s.ok{color:#14864F}.msg .s.todo{color:#fff;background:#C27C0E;padding:${u(0.15)} ${u(0.5)};border-radius:${u(0.4)};font-weight:700}
.c{display:inline-block;padding:${u(0.1)} ${u(0.45)};border-radius:${u(0.35)};font-size:${u(0.7)};font-weight:700;white-space:nowrap}
.c.p0{color:#B3302A;background:#FBE4E2}.c.p1{color:#94600F;background:#F8ECD6}.c.p2{color:#4F5D6C;background:#ECF0F4}.c.cf{color:#0E8576;background:#D9F3EF}.c.sys{color:#4F5D6C;background:#ECF0F4}
.p-actions{display:grid;grid-template-columns:1fr 1fr;gap:${u(0.7)};margin-top:auto}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:${u(0.4)};height:${u(2.9)};border-radius:${u(0.75)};font-size:${u(0.95)};font-weight:700}
.btn svg{width:${u(1.1)};height:${u(1.1)}}
.btn.pri{background:#1D58A6;color:#fff}.btn.alt{background:#E3EBF6;color:#1D58A6}
.btn.big{height:${u(3.6)};font-size:${u(1.2)}}
.btn.off{background:#C9D2DC;color:#F5F7F9}
.btn.white{background:#fff;color:#B3302A}
.btn.ghost{border:${u(0.1)} solid rgba(255,255,255,.7);color:#fff}
.p-tabs{display:grid;grid-template-columns:repeat(4,1fr);height:${u(4)};background:#fff;border-top:1px solid #E3E8EE;flex:none}
.p-tabs span{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:${u(0.2)};font-size:${u(0.7)};color:#7A8794}
.p-tabs svg{width:${u(1.2)};height:${u(1.2)}}
.p-tabs .on{color:#1D58A6;font-weight:700}
.p-warn{display:flex;flex-direction:column;gap:${u(0.25)};background:#E3F6F2;box-shadow:none}
.p-warn b{font-size:${u(1.05)};color:#0E6E62}.p-warn span{font-size:${u(0.8)};color:#2F6F67}
.p-cands{display:flex;flex-direction:column;gap:${u(0.6)}}
.cand{display:grid;grid-template-columns:1fr auto;grid-template-rows:auto auto;column-gap:${u(0.6)};padding:${u(0.8)} ${u(0.95)};border-radius:${u(0.9)};background:#fff;border:${u(0.1)} solid #CFE0F3}
.cand .k{font-size:${u(0.7)};color:#5B6979}
.cand b{grid-row:2;font-size:${u(0.98)}}
.cand .say{grid-row:1 / 3;grid-column:2;align-self:center;display:inline-flex;align-items:center;gap:${u(0.25)};padding:${u(0.35)} ${u(0.6)};border-radius:${u(0.6)};background:#E3EBF6;color:#1D58A6;font-size:${u(0.75)};font-weight:700}
.cand .say svg{width:${u(0.95)};height:${u(0.95)}}
.p-guide{font-size:${u(0.82)};color:#1D58A6;padding-left:${u(0.2)}}
.p-go{display:flex;flex-direction:column;gap:${u(0.35)};margin-top:${u(0.3)}}
.p-note{text-align:center;font-size:${u(0.75)};color:#5B6979}
.p-result{display:flex;flex-direction:column;gap:${u(0.2)}}
.p-result div{display:flex;align-items:baseline;gap:${u(0.8)}}
.p-result span{font-size:${u(0.75)};color:#5B6979}
.p-result b{font-size:${u(1.3)}}.p-result b.no{color:#B3302A}
.alarm.phone{background:#A51C22;color:#fff}
.pa-body{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:${u(0.6)};padding:0 ${u(1.6)} ${u(2)};text-align:center}
.pa-icon{display:grid;place-items:center;width:${u(5)};height:${u(5)};border-radius:50%;background:rgba(255,255,255,.18);box-shadow:0 0 0 ${u(0.8)} rgba(255,255,255,.08);margin-bottom:${u(0.6)}}
.pa-icon svg{width:${u(2.6)};height:${u(2.6)}}
.pa-tag{margin:0;font-size:${u(0.9)};letter-spacing:.3em;color:#FFD0D2}
.pa-who{margin:0;font-size:${u(1.2)};font-weight:700}
.pa-text{font-size:${u(3.6)};font-weight:800;line-height:1.15}
.pa-time{margin:0;font-size:${u(0.9)};font-variant-numeric:tabular-nums}
.pa-note{margin:0 0 ${u(1.4)};font-size:${u(0.8)};color:#FFD0D2}
.pa-btns{display:flex;flex-direction:column;gap:${u(0.7)};width:100%}
.p-sum{display:flex;align-items:baseline;gap:${u(0.5)}}
.p-sum b{font-size:${u(1.8)};font-variant-numeric:tabular-nums}.p-sum span{font-size:${u(0.85)};color:#5B6979}
.p-map{display:flex;flex-direction:column;align-items:center;gap:${u(0.5)};padding:${u(0.6)} ${u(1.6)}}
.p-map .headmap{width:${u(15)}}
.phone .hm-head,.phone .hm-line{stroke:#9AA7B5}
.phone .el circle{fill:#DDF4E8;stroke:#14864F}.phone .el text{fill:#0F5C37}
.phone .el.warn circle{fill:#F8ECD6;stroke:#C27C0E}.phone .el.warn text{fill:#7A4E08}
.phone .el.bad circle{fill:#FBE4E2;stroke:#C8352D}.phone .el.bad text{fill:#8E2520}
.s-legend.sm{font-size:${u(0.72)};color:#5B6979;gap:${u(0.9)}}
.p-issues{display:flex;flex-direction:column;gap:${u(0.6)}}
.iss{display:grid;grid-template-columns:auto ${u(2)} 1fr;align-items:center;gap:${u(0.5)};font-size:${u(0.8)};color:#3E4B59}
.iss b{font-size:${u(0.95)}}

/* 护士站看板 */
.desk{background:#EEF1F5;color:#16202B;display:flex;flex-direction:column}
.d-top{display:flex;align-items:center;gap:${u(2)};height:${u(4)};padding:0 ${u(2)};background:#16202B;color:#E2E8EF;font-size:${u(1.1)};flex:none}
.d-top b{font-size:${u(1.25)}}
.d-alert{display:flex;align-items:center;gap:${u(1.2)};margin:${u(1.2)} ${u(1.6)} 0;padding:${u(0.9)} ${u(1.4)};border-radius:${u(0.8)};background:#B01E25;color:#fff;font-size:${u(1.1)};flex:none}
.d-alert svg{width:${u(1.6)};height:${u(1.6)}}
.d-alert b{font-size:${u(1.35)}}
.d-alert .btn{height:${u(2.4)};padding:0 ${u(1.2)};font-size:${u(1)}}
.d-main{flex:1;display:grid;grid-template-columns:1fr ${u(25)};gap:${u(1.4)};padding:${u(1.2)} ${u(1.6)} ${u(1.6)};min-height:0}
.d-grid{display:grid;grid-template-columns:repeat(3,1fr);grid-template-rows:repeat(2,1fr);gap:${u(1)}}
.d-bed{position:relative;display:flex;flex-direction:column;gap:${u(0.8)};padding:${u(1.2)} ${u(1.3)};border-radius:${u(0.9)};background:#fff;border:${u(0.12)} solid #DDE3EA}
.d-bed.is-alarm{border:${u(0.2)} solid #C8352D;background:#FFF5F4}
.d-bed.is-warn{border-color:#E3B35C}
.d-bed.is-off{background:#F4F6F8;color:#8B97A5}
.d-bh{display:flex;align-items:center;gap:${u(0.7)};font-size:${u(1.05)}}
.d-bh b{font-size:${u(1.6)}}
.d-bh .pill{margin-left:auto}
.d-last{display:flex;align-items:center;gap:${u(0.5)};font-size:${u(1.15)}}
.d-prev{font-size:${u(0.95)};color:#7A8794}
.d-foot{position:relative;display:flex;align-items:center;justify-content:space-between;margin-top:auto;padding-top:${u(0.8)};border-top:1px solid #EEF1F4;font-size:${u(0.9)};color:#7A8794}
.d-todo{padding:${u(0.15)} ${u(0.6)};border-radius:${u(0.4)};background:#C27C0E;color:#fff;font-size:${u(0.85)};font-weight:700}
.d-log{display:flex;flex-direction:column;gap:${u(0.2)};padding:${u(1.1)} ${u(1.2)};border-radius:${u(0.9)};background:#fff;border:${u(0.12)} solid #DDE3EA}
.d-lh{margin:0 0 ${u(0.5)};font-size:${u(1.05)};font-weight:700;color:#5B6979}
.d-li{display:grid;grid-template-columns:${u(3.2)} auto ${u(2.6)} 1fr;align-items:center;gap:${u(0.5)};padding:${u(0.55)} 0;border-bottom:1px solid #EEF1F4;font-size:${u(0.9)}}
.d-li .t{color:#7A8794;font-variant-numeric:tabular-nums}
.desk .c{font-size:${u(0.75)}}
`;

// markers: false 时去掉橙色标注编号（用于不带说明的状态示意）
function screenHtml(id, { markers = true } = {}) {
  const s = SCREENS[id];
  if (!s) throw new Error('未定义的界面：' + id);
  const html = markers ? s.html() : s.html().replace(/<mark class="mk[^"]*">\d+<\/mark>/g, '');
  return `<div class="dev dev-${s.device}">${html}</div>`;
}
const markerCount = (id) => (SCREENS[id].html().match(/class="mk/g) || []).length;

module.exports = { SCREENS, DEVICE, SCREEN_CSS, screenHtml, markerCount };

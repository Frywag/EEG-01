// 产品图（第二版）共用的工具：材质、几何辅助、电极单元、头模、两块屏的界面绘制。
// 由 devices.mjs 引用；PPT 用的产品图仍由 scenes.mjs 渲染，两者互不影响。单位为厘米，y 轴向上。
import * as THREE from 'three';
import { RoundedBoxGeometry } from 'three/addons/geometries/RoundedBoxGeometry.js';

const V = (x, y, z) => new THREE.Vector3(x, y, z);
const UP = V(0, 1, 0);
const FONT = '"Noto Sans SC","WenQuanYi Zen Hei",sans-serif';

// ───────── 材质：石墨色亮面外壳、深空灰铝、银色铝、青色光带 ─────────
const phys = (color, o = {}) => new THREE.MeshPhysicalMaterial({ color, roughness: 0.4, metalness: 0, side: THREE.DoubleSide, ...o });
const lit = (color, opacity = 1) => new THREE.MeshBasicMaterial({
  color, toneMapped: false, side: THREE.DoubleSide, transparent: opacity < 1, opacity, depthWrite: opacity >= 1,
});
const MAT = {
  shell: phys(0x2a2f37, { roughness: 0.26, metalness: 0.3, clearcoat: 1, clearcoatRoughness: 0.06 }),
  matte: phys(0x262a31, { roughness: 0.62, metalness: 0.2 }),
  liner: phys(0x16191d, { roughness: 0.92, sheen: 0.6, sheenColor: 0x454b55, sheenRoughness: 0.7 }),
  alu: phys(0xdde1e6, { metalness: 1, roughness: 0.2 }),
  aluDark: phys(0x5b616a, { metalness: 1, roughness: 0.3 }),
  glass: phys(0x05070a, { roughness: 0.04, clearcoat: 1, clearcoatRoughness: 0.02 }),
  pin: phys(0xc8cdd4, { metalness: 1, roughness: 0.22 }),
  gold: phys(0xd8b25c, { metalness: 1, roughness: 0.22 }),
  pcb: phys(0x101317, { roughness: 0.45, clearcoat: 0.7, clearcoatRoughness: 0.25 }),
  chip: phys(0x1b1e23, { roughness: 0.4 }),
  smd: phys(0x8a7a66, { roughness: 0.55 }),
  flex: phys(0xc98322, { roughness: 0.3, clearcoat: 0.9, clearcoatRoughness: 0.1 }),
  battery: phys(0xb9c1ca, { metalness: 0.7, roughness: 0.32 }),
  head: phys(0xeef0f3, { roughness: 0.55, clearcoat: 0.35, clearcoatRoughness: 0.45 }),
  black: phys(0x0b0d10, { roughness: 0.45 }),
  cyan: lit(0x4ddcff),
  glow: lit(0x4ddcff, 0.2),
  green: lit(0x3be6a0),
  greenGlow: lit(0x3be6a0, 0.28),
  dim: lit(0x3a4049),
};

function add(parent, geo, mat, pos = [0, 0, 0], rot = [0, 0, 0]) {
  const m = new THREE.Mesh(geo, mat);
  m.position.set(...pos);
  m.rotation.set(...rot);
  m.castShadow = !mat.transparent && !mat.isMeshBasicMaterial;
  parent.add(m);
  return m;
}
const orientY = (o, dir) => o.quaternion.setFromUnitVectors(UP, dir.clone().normalize());
const rbox = (w, h, d, r, seg = 5) => new RoundedBoxGeometry(w, h, d, seg, r);

// 圆角矩形轮廓
function rrShape(W, D, R) {
  const s = new THREE.Shape();
  s.moveTo(-W / 2 + R, -D / 2);
  s.lineTo(W / 2 - R, -D / 2); s.quadraticCurveTo(W / 2, -D / 2, W / 2, -D / 2 + R);
  s.lineTo(W / 2, D / 2 - R); s.quadraticCurveTo(W / 2, D / 2, W / 2 - R, D / 2);
  s.lineTo(-W / 2 + R, D / 2); s.quadraticCurveTo(-W / 2, D / 2, -W / 2, D / 2 - R);
  s.lineTo(-W / 2, -D / 2 + R); s.quadraticCurveTo(-W / 2, -D / 2, -W / 2 + R, -D / 2);
  return s;
}

// 圆角板：平面 W × D（x × z），高 H（y 从 0 到 H），边缘倒圆 bevel
function slab(W, D, H, R, bevel = 0.3, seg = 6) {
  const geo = new THREE.ExtrudeGeometry(rrShape(W - 2 * bevel, D - 2 * bevel, Math.max(0.05, R - bevel)), {
    depth: Math.max(0.005, H - 2 * bevel), bevelEnabled: true, bevelThickness: bevel, bevelSize: bevel, bevelSegments: seg, curveSegments: 32,
  });
  geo.rotateX(-Math.PI / 2);
  geo.translate(0, bevel, 0);
  return geo;
}

// ───────── 扫掠体：沿路径扫出截面（头带、弓形支架） ─────────
// 截面为圆角矩形，坐标 (a, b)：a 沿路径法向 N，b 沿副方向 B
function rr(wa, hb, r, da = 0, db = 0, seg = 4) {
  const pts = [];
  const cs = [[wa / 2 - r, hb / 2 - r, 0], [-wa / 2 + r, hb / 2 - r, 90], [-wa / 2 + r, -hb / 2 + r, 180], [wa / 2 - r, -hb / 2 + r, 270]];
  for (const [cx, cy, a0] of cs) {
    for (let k = 0; k <= seg; k++) {
      const a = ((a0 + (90 * k) / seg) * Math.PI) / 180;
      pts.push([cx + r * Math.cos(a) + da, cy + r * Math.sin(a) + db]);
    }
  }
  return pts;
}

// ───────── 贴图 ─────────
function canvasTex(w, h, draw) {
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  draw(c.getContext('2d'), w, h);
  const t = new THREE.CanvasTexture(c);
  t.colorSpace = THREE.SRGBColorSpace;
  t.anisotropy = 8;
  t.userData.canvas = c;
  return t;
}

function rng(seed) {
  let s = seed;
  return () => ((s = (s * 16807) % 2147483647) - 1) / 2147483646;
}

// ───────── 电极单元：外壳 + 多针干电极（+y 朝向头皮） ─────────
function pod() {
  const g = new THREE.Group();
  add(g, new THREE.CylinderGeometry(0.7, 0.76, 0.5, 40), MAT.matte, [0, 0.25, 0]);
  add(g, new THREE.CylinderGeometry(0.6, 0.6, 0.06, 40), MAT.alu, [0, 0.52, 0]);
  const pinG = new THREE.CylinderGeometry(0.075, 0.075, 0.38, 12);
  const tipG = new THREE.SphereGeometry(0.075, 12, 8);
  const pins = [[0, 0]];
  for (let k = 0; k < 8; k++) pins.push([0.4 * Math.cos((k * Math.PI) / 4), 0.4 * Math.sin((k * Math.PI) / 4)]);
  for (const [px, pz] of pins) {
    add(g, pinG, MAT.pin, [px, 0.72, pz]);
    add(g, tipG, MAT.pin, [px, 0.91, pz]);
  }
  return g;
}

// ───────── 展示用头模（抽象人头，左右略窄） ─────────
function bust() {
  const g = new THREE.Group();
  const pts = [[0.01, 10], [3.6, 9.35], [6.3, 7.7], [8.3, 4.9], [9.4, 1.8], [9.65, -1.0], [9.35, -3.9], [8.4, -6.6], [6.9, -8.9],
    [5.1, -10.6], [4.1, -11.9], [3.8, -13.3], [3.95, -14.5], [4.8, -15.5], [6.3, -16.2], [6.9, -16.65], [7.0, -17]];
  const prof = new THREE.SplineCurve(pts.map(([r, y]) => new THREE.Vector2(r, y))).getPoints(160);
  prof.unshift(new THREE.Vector2(0, 10));
  prof.push(new THREE.Vector2(0, -17));
  const m = add(g, new THREE.LatheGeometry(prof, 180), MAT.head);
  m.scale.set(0.803, 1, 1);
  m.receiveShadow = true;
  return g;
}

// ───────── 屏幕界面 ─────────
// 大屏：脑电实时显示与操控（深色界面）
function drawMonitor(g, W, H, life, prob) {
  const grad = g.createLinearGradient(0, 0, 0, H);
  grad.addColorStop(0, '#0B1320'); grad.addColorStop(1, '#0E1828');
  g.fillStyle = grad; g.fillRect(0, 0, W, H);
  g.textBaseline = 'middle';
  g.fillStyle = '#0F1B2C'; g.fillRect(0, 0, W, 96);
  g.fillStyle = '#EAF2FB'; g.font = `700 42px ${FONT}`; g.fillText('脑电实时显示与操控', 44, 50);
  g.fillStyle = '#3BE6A0'; g.beginPath(); g.arc(W - 640, 50, 11, 0, 7); g.fill();
  g.fillStyle = '#9DB2C7'; g.font = `400 30px ${FONT}`; g.fillText('采集系统已连接 · 蓝牙 · 信号良好', W - 615, 50);
  const card = (x, y, w, h) => {
    g.fillStyle = '#111E31'; g.strokeStyle = '#1D2C43'; g.lineWidth = 2;
    g.beginPath(); g.roundRect(x, y, w, h, 18); g.fill(); g.stroke();
  };
  const L = [28, 124, 360, H - 152], C = [408, 124, 1060, H - 152], R = [1488, 124, W - 1516, H - 152];
  // 左：电极状态
  card(...L);
  g.fillStyle = '#EAF2FB'; g.font = `700 34px ${FONT}`; g.fillText('电极状态', L[0] + 30, L[1] + 50);
  const hx = L[0] + L[2] / 2, hy = L[1] + 330;
  g.strokeStyle = '#41536D'; g.lineWidth = 5;
  g.beginPath(); g.ellipse(hx, hy, 130, 160, 0, 0, 7); g.stroke();
  g.beginPath(); g.moveTo(hx - 18, hy - 158); g.lineTo(hx, hy - 186); g.lineTo(hx + 18, hy - 158); g.stroke();
  const el = [[0, -120], [-55, -100], [55, -100], [-95, -45], [-45, -45], [0, -45], [45, -45], [95, -45], [-110, 15], [-50, 15], [0, 15], [50, 15], [110, 15],
    [-75, 80], [0, 80], [75, 80], [-38, 130], [38, 130]];
  el.forEach(([dx, dy], i) => {
    g.fillStyle = i === 12 ? '#F2B84B' : '#3BE6A0';
    g.beginPath(); g.arc(hx + dx, hy + dy, 13, 0, 7); g.fill();
  });
  g.font = `400 28px ${FONT}`; g.fillStyle = '#9DB2C7';
  g.fillText('接触良好 17 · 待调整 1', L[0] + 30, L[1] + 560);
  [['电量', '82%'], ['采样', '正常'], ['连接', '蓝牙']].forEach(([k, v], i) => {
    const y = L[1] + 650 + i * 64;
    g.fillStyle = '#7F93A8'; g.fillText(k, L[0] + 30, y);
    g.fillStyle = '#EAF2FB'; g.font = `700 28px ${FONT}`; g.fillText(v, L[0] + 140, y); g.font = `400 28px ${FONT}`;
  });
  // 中：多通道波形
  card(...C);
  g.fillStyle = '#EAF2FB'; g.font = `700 34px ${FONT}`; g.fillText('实时脑电 · 18 通道', C[0] + 30, C[1] + 50);
  g.fillStyle = '#7F93A8'; g.font = `400 26px ${FONT}`; g.textAlign = 'right'; g.fillText('10 秒 / 屏', C[0] + C[2] - 30, C[1] + 50); g.textAlign = 'left';
  const names = ['Fp1', 'Fp2', 'F7', 'F3', 'Fz', 'F4', 'F8', 'T3', 'C3', 'Cz', 'C4', 'T4', 'T5', 'P3', 'Pz', 'P4', 'T6', 'O1'];
  const x0 = C[0] + 110, x1 = C[0] + C[2] - 30, top = C[1] + 100, rowH = (C[3] - 130) / names.length;
  // 当前截取的 3 秒
  const sx0 = x0 + (x1 - x0) * 0.58, sx1 = x0 + (x1 - x0) * 0.88;
  g.fillStyle = 'rgba(77,220,255,0.09)'; g.fillRect(sx0, top - 10, sx1 - sx0, rowH * names.length + 10);
  g.strokeStyle = 'rgba(77,220,255,0.55)'; g.setLineDash([10, 8]); g.lineWidth = 2;
  [sx0, sx1].forEach((x) => { g.beginPath(); g.moveTo(x, top - 10); g.lineTo(x, top + rowH * names.length); g.stroke(); });
  g.setLineDash([]);
  g.fillStyle = '#4DDCFF'; g.font = `700 24px ${FONT}`; g.fillText('第 3 次 · 截取 3 秒', sx0 + 14, top + 8);
  g.strokeStyle = '#17243A'; g.lineWidth = 1;
  for (let x = x0; x <= x1; x += (x1 - x0) / 10) { g.beginPath(); g.moveTo(x, top - 10); g.lineTo(x, top + rowH * names.length); g.stroke(); }
  const rand = rng(5);
  names.forEach((n, i) => {
    const y = top + rowH * (i + 0.5);
    g.fillStyle = '#8FA3B8'; g.font = `400 22px ${FONT}`; g.fillText(n, C[0] + 32, y);
    g.strokeStyle = i % 2 ? '#4DDCFF' : '#7EE8FF'; g.lineWidth = 2;
    g.beginPath();
    const ph = [rand() * 6, rand() * 6, rand() * 6];
    let nz = 0;
    for (let x = x0; x <= x1; x += 2) {
      const t = (x - x0) / 90;
      nz = nz * 0.7 + (rand() - 0.5) * 0.9;
      const a = Math.sin(t * 6.3 + ph[0]) * (0.55 + 0.45 * Math.sin(t * 0.7 + ph[1])) + 0.35 * Math.sin(t * 2.1 + ph[2]) + nz;
      const yy = y + a * rowH * 0.28;
      x === x0 ? g.moveTo(x, yy) : g.lineTo(x, yy);
    }
    g.stroke();
  });
  // 右：操控与解码结果
  card(...R);
  g.fillStyle = '#EAF2FB'; g.font = `700 34px ${FONT}`; g.fillText('操控', R[0] + 30, R[1] + 50);
  const btn = (y, t, on) => {
    g.fillStyle = on ? '#4DDCFF' : 'rgba(0,0,0,0)'; g.strokeStyle = on ? '#4DDCFF' : '#41536D'; g.lineWidth = 3;
    g.beginPath(); g.roundRect(R[0] + 30, y, R[2] - 60, 70, 35); g.fill(); g.stroke();
    g.fillStyle = on ? '#08111C' : '#DCE6F0'; g.font = `700 30px ${FONT}`; g.textAlign = 'center';
    g.fillText(t, R[0] + R[2] / 2, y + 36); g.textAlign = 'left';
  };
  btn(R[1] + 100, '开始识别', true);
  btn(R[1] + 190, '个人校准');
  btn(R[1] + 280, '暂停 / 结束');
  g.fillStyle = '#7F93A8'; g.font = `400 28px ${FONT}`; g.fillText('本轮进度', R[0] + 30, R[1] + 410);
  g.fillStyle = '#EAF2FB'; g.font = `700 30px ${FONT}`; g.fillText('第 3 / 5 次想象', R[0] + 30, R[1] + 456);
  for (let k = 0; k < 5; k++) {
    g.fillStyle = k < 3 ? '#4DDCFF' : '#23324A';
    g.beginPath(); g.arc(R[0] + 46 + k * 52, R[1] + 506, 14, 0, 7); g.fill();
  }
  g.fillStyle = '#7F93A8'; g.font = `400 28px ${FONT}`; g.fillText('解码概率（上一轮）', R[0] + 30, R[1] + 590);
  const order = life.map((t, i) => [t, prob[i]]).sort((a, b) => b[1] - a[1]);
  order.forEach(([t, p], i) => {
    const y = R[1] + 640 + i * 72;
    g.fillStyle = i < 3 ? '#EAF2FB' : '#7F93A8'; g.font = `${i < 3 ? 700 : 400} 26px ${FONT}`;
    g.fillText(t, R[0] + 30, y);
    g.textAlign = 'right'; g.fillText(`${Math.round(p * 100)}%`, R[0] + R[2] - 30, y); g.textAlign = 'left';
    g.fillStyle = '#1C2A40'; g.fillRect(R[0] + 30, y + 22, R[2] - 60, 10);
    g.fillStyle = i < 3 ? '#4DDCFF' : '#41536D'; g.fillRect(R[0] + 30, y + 22, (R[2] - 60) * p / order[0][1], 10);
  });
  sheen(g, W, H, 0.05);
}

// 小屏：给使用者看（浅色界面，大字）。stage：pick 想其中一句；confirm 逐条确认
function drawUser(g, W, H, life, prob, stage) {
  g.fillStyle = '#F4F6F9'; g.fillRect(0, 0, W, H);
  g.textBaseline = 'middle';
  g.fillStyle = '#FFFFFF'; g.fillRect(0, 0, W, 104);
  g.fillStyle = '#16202B'; g.font = `700 44px ${FONT}`; g.fillText('辅助沟通', 48, 54);
  const order = life.map((t, i) => [t, prob[i]]).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([t]) => t);
  if (stage === 'pick') {
    g.fillStyle = '#566475'; g.font = `400 34px ${FONT}`; g.textAlign = 'right'; g.fillText('第 3 / 5 次', W - 48, 54); g.textAlign = 'left';
    g.fillStyle = '#16202B'; g.font = `700 56px ${FONT}`; g.textAlign = 'center';
    g.fillText('请在心里想其中一句', W / 2, 190);
    const cw = (W - 3 * 40) / 2, ch = 132;
    life.forEach((t, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = i === 4 ? (W - cw) / 2 : 40 + col * (cw + 40), y = 270 + row * (ch + 26);
      g.fillStyle = '#FFFFFF'; g.strokeStyle = '#D5DCE4'; g.lineWidth = 3;
      g.beginPath(); g.roundRect(x, y, cw, ch, 24); g.fill(); g.stroke();
      g.fillStyle = '#16202B'; g.font = `700 60px ${FONT}`; g.fillText(t, x + cw / 2, y + ch / 2 + 2);
    });
    // 提示音
    const py = H - 70;
    g.fillStyle = '#1D58A6'; g.font = `700 38px ${FONT}`; g.fillText('听到提示音后开始想', W / 2 + 30, py);
    g.textAlign = 'left';
    const ix = W / 2 - 230;
    g.beginPath(); g.moveTo(ix, py - 12); g.lineTo(ix + 16, py - 12); g.lineTo(ix + 36, py - 30); g.lineTo(ix + 36, py + 30); g.lineTo(ix + 16, py + 12); g.lineTo(ix, py + 12); g.closePath(); g.fill();
    g.strokeStyle = '#1D58A6'; g.lineWidth = 6;
    [22, 40].forEach((r) => { g.beginPath(); g.arc(ix + 40, py, r, -0.8, 0.8); g.stroke(); });
  } else {
    g.fillStyle = '#566475'; g.font = `400 34px ${FONT}`; g.textAlign = 'right'; g.fillText('确认第 1 / 3 条', W - 48, 54);
    g.textAlign = 'center';
    g.fillStyle = '#566475'; g.font = `400 46px ${FONT}`; g.fillText('您是想说：', W / 2, 200);
    g.fillStyle = '#16202B'; g.font = `700 150px ${FONT}`; g.fillText(order[0], W / 2, 350);
    g.fillStyle = '#1D58A6'; g.font = `700 44px ${FONT}`; g.fillText('请在心里想“是”或“否”', W / 2, 500);
    [['是', W / 2 - 190], ['否', W / 2 + 190]].forEach(([t, x]) => {
      g.strokeStyle = '#1D58A6'; g.lineWidth = 5; g.fillStyle = '#FFFFFF';
      g.beginPath(); g.roundRect(x - 140, 560, 280, 120, 60); g.fill(); g.stroke();
      g.fillStyle = '#1D58A6'; g.font = `700 64px ${FONT}`; g.fillText(t, x, 622);
    });
    g.fillStyle = '#FFFFFF'; g.fillRect(0, H - 150, W, 150);
    g.textAlign = 'left';
    g.fillStyle = '#566475'; g.font = `400 34px ${FONT}`; g.fillText('候选（按概率）', 48, H - 75);
    let x = 330;
    order.forEach((t, i) => {
      g.fillStyle = i === 0 ? '#1D58A6' : '#566475'; g.font = `${i === 0 ? 700 : 400} 38px ${FONT}`;
      const s = `${'①②③'[i]} ${t}`;
      g.fillText(s, x, H - 75);
      x += g.measureText(s).width + 56;
    });
  }
  g.textAlign = 'left';
  sheen(g, W, H, 0.035);
}

// 屏幕玻璃的斜向反光
function sheen(g, W, H, a) {
  const s = g.createLinearGradient(0, 0, W, H);
  s.addColorStop(0, `rgba(255,255,255,${a})`); s.addColorStop(0.45, 'rgba(255,255,255,0)'); s.addColorStop(1, 'rgba(255,255,255,0)');
  g.fillStyle = s; g.fillRect(0, 0, W, H);
}

export { V, UP, FONT, phys, lit, MAT, add, orientY, rbox, rrShape, slab, rr, canvasTex, rng, pod, bust, drawMonitor, drawUser };

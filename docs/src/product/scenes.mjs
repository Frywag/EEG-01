// 产品渲染图：采集头环、放大器、PC 端、照护按键的三维模型，以及爆炸图与整机图。
// 在浏览器里用 three.js 渲染（由 render-product.js 调用）。单位约为厘米，y 轴向上。
// 每个场景返回 { scene, anchors }：anchors 为需要在 PPT 上引出标注的三维点，渲染后换算成图片上的位置。
import * as THREE from 'three';
import { RoundedBoxGeometry } from 'three/addons/geometries/RoundedBoxGeometry.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';

const V = (x, y, z) => new THREE.Vector3(x, y, z);
const UP = V(0, 1, 0);
// 统一的观察方向：右前上方的轴测视角
const CAM = V(1, 0.82, 1).normalize();
const FONT = '"Noto Sans SC","WenQuanYi Zen Hei",sans-serif';

const std = (color, o = {}) => new THREE.MeshStandardMaterial({ color, roughness: 0.5, metalness: 0, side: THREE.DoubleSide, ...o });
const MAT = {
  shell: std(0xeef1f5, { roughness: 0.4 }),
  liner: std(0x3b4553, { roughness: 0.85 }),
  slate: std(0x2b3440, { roughness: 0.5 }),
  knurl: std(0x2b3440, { roughness: 0.55, flatShading: true }),
  accent: std(0x1d58a6, { roughness: 0.38 }),
  amber: std(0xc9861e, { roughness: 0.4 }),
  metal: std(0xc9cfd6, { roughness: 0.26, metalness: 0.92 }),
  silver: std(0xb8c0c9, { roughness: 0.35, metalness: 0.8 }),
  agcl: std(0xaab2bb, { roughness: 0.32, metalness: 0.75 }),
  gold: std(0xc8a24a, { roughness: 0.3, metalness: 0.9 }),
  pcb: std(0x1e5248, { roughness: 0.55 }),
  chip: std(0x1b2027, { roughness: 0.6 }),
  smd: std(0x8a6a4a, { roughness: 0.6 }),
  battery: std(0xbfd0e4, { roughness: 0.5 }),
  dark: std(0x1e242c, { roughness: 0.6 }),
  cavity: std(0xd3d9e0, { roughness: 0.7 }),
  head: std(0xdce1e7, { roughness: 0.85 }),
  red: std(0xb3302a, { roughness: 0.5 }),
  black: std(0x22272e, { roughness: 0.5 }),
  ledG: std(0x18b07a, { emissive: 0x18b07a, emissiveIntensity: 0.9 }),
  ledB: std(0x3b82f6, { emissive: 0x3b82f6, emissiveIntensity: 0.9 }),
  ledA: std(0xf0a830, { emissive: 0xf0a830, emissiveIntensity: 0.9 }),
};

function add(parent, geo, mat, pos = [0, 0, 0], rot = [0, 0, 0]) {
  const m = new THREE.Mesh(geo, mat);
  m.position.set(...pos);
  m.rotation.set(...rot);
  m.castShadow = true;
  parent.add(m);
  return m;
}
const orientY = (o, dir) => o.quaternion.setFromUnitVectors(UP, dir.clone().normalize());
const rbox = (w, h, d, r, seg = 5) => new RoundedBoxGeometry(w, h, d, seg, r);

// ───────── 扫掠体：沿路径扫出截面（头带、绑带） ─────────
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
function sweep({ P, N, B }, profile, closed) {
  const n = P.length, m = profile.length, pos = [], idx = [];
  for (let i = 0; i < n; i++) {
    for (const [a, b] of profile) pos.push(P[i].x + N[i].x * a + B[i].x * b, P[i].y + N[i].y * a + B[i].y * b, P[i].z + N[i].z * a + B[i].z * b);
  }
  const rows = closed ? n : n - 1;
  for (let i = 0; i < rows; i++) {
    const i2 = (i + 1) % n;
    for (let j = 0; j < m; j++) {
      const j2 = (j + 1) % m;
      idx.push(i * m + j, i2 * m + j, i * m + j2, i2 * m + j, i2 * m + j2, i * m + j2);
    }
  }
  const g = new THREE.BufferGeometry();
  g.setAttribute('position', new THREE.Float32BufferAttribute(pos, 3));
  g.setIndex(idx);
  g.computeVertexNormals();
  return g;
}
function tube(parent, pts, r, mat) {
  const curve = new THREE.CatmullRomCurve3(pts);
  add(parent, new THREE.TubeGeometry(curve, 96, r, 16, false), mat);
  return curve;
}

// ───────── 文字贴图 ─────────
function canvasTex(w, h, draw) {
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  draw(c.getContext('2d'), w, h);
  const t = new THREE.CanvasTexture(c);
  t.colorSpace = THREE.SRGBColorSpace;
  t.anisotropy = 8;
  return t;
}

// ───────── 电极单元：外壳 + 多针干电极 ─────────
function pod() {
  const g = new THREE.Group();
  add(g, new THREE.CylinderGeometry(0.78, 0.84, 0.45, 36), MAT.slate, [0, 0.225, 0]);
  add(g, new THREE.CylinderGeometry(0.66, 0.66, 0.06, 36), MAT.metal, [0, 0.48, 0]);
  const pinG = new THREE.CylinderGeometry(0.075, 0.075, 0.4, 12);
  const tipG = new THREE.SphereGeometry(0.075, 12, 8);
  const pins = [[0, 0]];
  for (let k = 0; k < 8; k++) pins.push([0.42 * Math.cos((k * Math.PI) / 4), 0.42 * Math.sin((k * Math.PI) / 4)]);
  for (const [px, pz] of pins) {
    add(g, pinG, MAT.metal, [px, 0.71, pz]);
    add(g, tipG, MAT.metal, [px, 0.91, pz]);
  }
  return g;
}

// ───────── 采集头环 ─────────
// 环形头带（前额 +z）+ 过头顶的绑带 + 内侧电极 + 后部尺寸调节旋钮 + 引出导线 + 耳夹参考电极
const HB = { A: 10, B: 8.2 };
function headband({ cableEnd, cableDir, plug = true } = {}) {
  const g = new THREE.Group();
  const { A, B } = HB;
  const ringAt = (t) => ({ p: V(B * Math.sin(t), 0, A * Math.cos(t)), n: V(Math.sin(t) / B, 0, Math.cos(t) / A).normalize() });
  const rf = { P: [], N: [], B: [] };
  for (let i = 0; i < 200; i++) {
    const r = ringAt((2 * Math.PI * i) / 200);
    rf.P.push(r.p); rf.N.push(r.n); rf.B.push(UP);
  }
  add(g, sweep(rf, rr(0.4, 3.0, 0.16, 0.2), true), MAT.shell);
  add(g, sweep(rf, rr(0.52, 2.6, 0.2, -0.25), true), MAT.liner);

  // 过头顶的绑带（冠状面）
  const z0 = -0.6, bw = B * Math.sqrt(1 - (z0 / A) ** 2), c = 10.5, y0 = 0.9;
  const archAt = (s) => ({ p: V(bw * Math.cos(s), y0 + c * Math.sin(s), z0), n: V(Math.cos(s) / bw, Math.sin(s) / c, 0).normalize() });
  const af = { P: [], N: [], B: [] };
  for (let i = 0; i <= 140; i++) {
    const r = archAt((Math.PI * i) / 140);
    af.P.push(r.p); af.N.push(r.n); af.B.push(V(0, 0, 1));
  }
  add(g, sweep(af, rr(0.36, 2.6, 0.15, 0.19), false), MAT.shell);
  add(g, sweep(af, rr(0.46, 2.2, 0.18, -0.22), false), MAT.liner);
  // 绑带上的蓝色饰条
  add(g, sweep(af, rr(0.06, 0.5, 0.02, 0.39), false), MAT.accent);

  // 电极：头带内侧与绑带内侧
  const pods = {};
  const place = (key, p, n, inset) => {
    const o = pod();
    o.position.copy(p.clone().addScaledVector(n, -inset));
    orientY(o, n.clone().negate());
    g.add(o);
    pods[key] = o;
  };
  [0.3, 0.75, 1.2, 1.95, 2.45].forEach((t) => {
    [t, -t].forEach((tt) => { const r = ringAt(tt); place(`r${tt.toFixed(2)}`, r.p, r.n, 0.5); });
  });
  [0.62, 1.1, Math.PI / 2, 2.04, 2.52].forEach((s, i) => { const r = archAt(s); place(`a${i}`, r.p, r.n, 0.44); });

  // 后部：调节旋钮
  const back = new THREE.Group();
  back.position.set(0, 0, -A);
  g.add(back);
  add(back, rbox(4.4, 3.4, 1.3, 0.45), MAT.shell, [0, 0, -0.45]);
  add(back, new THREE.CylinderGeometry(1.3, 1.3, 0.7, 40), MAT.knurl, [0, 0, -1.45], [Math.PI / 2, 0, 0]);
  add(back, new THREE.CylinderGeometry(0.95, 0.95, 0.1, 48), MAT.accent, [0, 0, -1.84], [Math.PI / 2, 0, 0]);
  add(back, new THREE.BoxGeometry(0.14, 0.62, 0.04), MAT.shell, [0, 0.5, -1.9]);

  // 导线：从后部引出，接放大器
  const start = V(1.1, -1.65, -A - 0.55);
  const end = cableEnd || V(10.5, -9.6, -A - 1.2);
  const mid1 = V(1.4, -4.2, -A - 1.5);
  const mid2 = V((start.x + end.x) / 2 + 1, end.y + 0.6, (start.z + end.z) / 2 - 1.2);
  const pts = [start, mid1, mid2];
  if (cableDir) pts.push(end.clone().addScaledVector(cableDir, -2.5));
  pts.push(end);
  const cable = tube(g, pts, 0.2, MAT.slate);
  if (plug) {
    const tan = cableDir ? cableDir.clone() : cable.getTangent(1);
    const pg = new THREE.Group();
    pg.position.copy(end);
    orientY(pg, tan);
    add(pg, new THREE.CylinderGeometry(0.42, 0.42, 2.0, 32), MAT.slate, [0, 1.0, 0]);
    add(pg, new THREE.CylinderGeometry(0.44, 0.44, 0.3, 32), MAT.accent, [0, 0.55, 0]);
    add(pg, new THREE.CylinderGeometry(0.3, 0.3, 0.6, 32), MAT.metal, [0, 2.3, 0]);
    g.add(pg);
  }

  // 耳夹参考 / 接地电极
  const clip = (side) => {
    const t = side * (Math.PI / 2 + 0.28);
    const r = ringAt(t);
    const top = r.p.clone().add(V(0, -1.45, 0));
    const at = top.clone().add(V(side * 0.35, -3.6, 0));
    tube(g, [top, top.clone().add(V(side * 0.2, -1.6, 0.1)), at], 0.09, MAT.slate);
    const cg = new THREE.Group();
    cg.position.copy(at);
    cg.lookAt(at.clone().add(r.n));
    add(cg, rbox(1.0, 1.8, 0.32, 0.14), MAT.shell, [0, -0.9, 0.22]);
    add(cg, rbox(1.0, 1.8, 0.32, 0.14), MAT.shell, [0, -0.9, -0.22]);
    add(cg, new THREE.CylinderGeometry(0.16, 0.16, 1.05, 16), MAT.slate, [0, -0.2, 0], [0, 0, Math.PI / 2]);
    g.add(cg);
    return at.clone().add(V(0, -1.0, 0));
  };
  const clipR = clip(1);
  const clipL = clip(-1);

  g.updateMatrixWorld(true);
  const anchors = {
    band: ringAt(2.25).p.clone().addScaledVector(ringAt(2.25).n, 0.42).add(V(0, 0.6, 0)),
    arch: archAt(Math.PI / 2 - 0.15).p.clone().addScaledVector(archAt(Math.PI / 2 - 0.15).n, 0.4),
    podRing: pods['r-0.75'].localToWorld(V(0, 0.5, 0)),
    podArch: pods.a4.localToWorld(V(0, 0.5, 0)),
    dial: V(0, 0, -A - 1.9),
    cable: cable.getPoint(0.45),
    plug: end.clone(),
    clip: clipR,
    clip2: clipL,
  };
  for (const [k, o] of Object.entries(pods)) anchors[`pod_${k}`] = o.localToWorld(V(0, 0.5, 0));
  for (let k = 0; k < 12; k++) { const t = (k * Math.PI) / 6, r = ringAt(t); anchors[`ring_${k}`] = r.p.clone().addScaledVector(r.n, 0.42); }
  return { group: g, anchors, archTop: archAt(Math.PI / 2).p };
}

// ───────── 放大器 ─────────
// 上壳（电源键、指示灯）/ 主板（前端放大与模数转换、主控、无线、电极线插座、USB-C）/ 电池 / 下壳（接口开孔）
const AMP = { w: 9, d: 6 };
function trayGeo(w, d, h, wall, r) {
  const shape = (W, D, R) => {
    const s = new THREE.Shape();
    s.moveTo(-W / 2 + R, -D / 2);
    s.lineTo(W / 2 - R, -D / 2); s.quadraticCurveTo(W / 2, -D / 2, W / 2, -D / 2 + R);
    s.lineTo(W / 2, D / 2 - R); s.quadraticCurveTo(W / 2, D / 2, W / 2 - R, D / 2);
    s.lineTo(-W / 2 + R, D / 2); s.quadraticCurveTo(-W / 2, D / 2, -W / 2, D / 2 - R);
    s.lineTo(-W / 2, -D / 2 + R); s.quadraticCurveTo(-W / 2, -D / 2, -W / 2 + R, -D / 2);
    return s;
  };
  const outer = shape(w, d, r);
  outer.holes.push(shape(w - 2 * wall, d - 2 * wall, Math.max(0.05, r - wall)));
  const geo = new THREE.ExtrudeGeometry(outer, { depth: h, bevelEnabled: true, bevelThickness: 0.06, bevelSize: 0.06, bevelSegments: 3, curveSegments: 12 });
  geo.rotateX(-Math.PI / 2);
  return geo;
}
function rng(seed) {
  let s = seed;
  return () => ((s = (s * 16807) % 2147483647) - 1) / 2147483646;
}
function amplifier({ exploded = false, gap = 2.2 } = {}) {
  const g = new THREE.Group();
  const { w, d } = AMP;
  const anchors = {};
  const yBot = 0, hBot = 1.25;
  const yBat = exploded ? hBot + gap * 0.55 : 0.35;
  const yPcb = exploded ? yBat + gap * 0.9 : 0.95;
  const yTop = exploded ? yPcb + gap * 1.6 : hBot;

  // 下壳：托盘
  add(g, trayGeo(w, d, hBot - 0.2, 0.3, 0.6), MAT.shell, [0, yBot + 0.2, 0]);
  add(g, rbox(w, 0.4, d, 0.2), MAT.shell, [0, yBot + 0.2, 0]);
  add(g, rbox(w - 0.7, 0.04, d - 0.7, 0.3, 2), MAT.cavity, [0, yBot + 0.41, 0]);
  // 前面板开孔：电极线插座、USB-C
  add(g, rbox(3.2, 0.5, 0.06, 0.12, 2), MAT.dark, [-1.5, yBot + 0.78, d / 2 + 0.04]);
  add(g, rbox(1.0, 0.36, 0.06, 0.17, 2), MAT.dark, [2.2, yBot + 0.78, d / 2 + 0.04]);
  anchors.bottom = V(w / 2 - 0.2, yBot + 0.6, -d / 2 + 0.6);
  anchors.ports = V(-1.5, yBot + 0.78, d / 2 + 0.05);
  anchors.usb = V(2.2, yBot + 0.78, d / 2 + 0.05);

  if (exploded) {
    // 电池（锂电池）与引线
    add(g, rbox(7.2, 0.55, 4.4, 0.2), MAT.battery, [-0.3, yBat, -0.2]);
    add(g, rbox(2.2, 0.02, 1.4, 0.08, 2), std(0xe8eef6), [-1.4, yBat + 0.28, -0.4]);
    anchors.battery = V(1.6, yBat - 0.05, 1.9);
    // 主板
    const pcbTop = yPcb + 0.08;
    add(g, rbox(w - 0.8, 0.16, d - 0.8, 0.05, 2), MAT.pcb, [0, yPcb, 0]);
    [[-1, -1], [1, -1], [-1, 1], [1, 1]].forEach(([sx, sz]) =>
      add(g, new THREE.RingGeometry(0.12, 0.22, 24), MAT.gold, [sx * (w / 2 - 0.75), pcbTop + 0.005, sz * (d / 2 - 0.75)], [-Math.PI / 2, 0, 0]));
    // 前端放大与模数转换芯片（四边引脚）
    const afe = [-1.6, pcbTop, -0.5];
    add(g, new THREE.BoxGeometry(1.6, 0.2, 1.6), MAT.chip, [afe[0], pcbTop + 0.1, afe[2]]);
    const leg = new THREE.BoxGeometry(0.06, 0.05, 0.2);
    for (let k = 0; k < 12; k++) {
      const o = -0.66 + (k * 1.32) / 11;
      add(g, leg, MAT.metal, [afe[0] + o, pcbTop + 0.03, afe[2] - 0.9]);
      add(g, leg, MAT.metal, [afe[0] + o, pcbTop + 0.03, afe[2] + 0.9]);
      add(g, leg, MAT.metal, [afe[0] - 0.9, pcbTop + 0.03, afe[2] + o], [0, Math.PI / 2, 0]);
      add(g, leg, MAT.metal, [afe[0] + 0.9, pcbTop + 0.03, afe[2] + o], [0, Math.PI / 2, 0]);
    }
    anchors.afe = V(afe[0] - 0.5, pcbTop + 0.2, afe[2] - 0.5);
    // 主控
    add(g, new THREE.BoxGeometry(1.1, 0.16, 1.1), MAT.chip, [0.9, pcbTop + 0.08, -1.1]);
    anchors.mcu = V(0.9, pcbTop + 0.16, -1.1);
    // 无线模块（屏蔽罩 + 天线走线）
    add(g, rbox(1.8, 0.3, 1.25, 0.04, 2), MAT.silver, [2.75, pcbTop + 0.15, -1.0]);
    add(g, new THREE.BoxGeometry(1.5, 0.02, 0.12), MAT.gold, [2.75, pcbTop + 0.01, -2.0]);
    add(g, new THREE.BoxGeometry(0.12, 0.02, 0.5), MAT.gold, [3.44, pcbTop + 0.01, -1.8]);
    add(g, new THREE.BoxGeometry(0.12, 0.02, 0.5), MAT.gold, [2.06, pcbTop + 0.01, -1.8]);
    anchors.radio = V(3.4, pcbTop + 0.3, -1.0);
    // 电极线插座与 USB-C（前沿）
    add(g, rbox(3.1, 0.55, 0.85, 0.06, 2), MAT.slate, [-1.5, pcbTop + 0.27, d / 2 - 0.85]);
    for (let k = 0; k < 10; k++) {
      for (let r2 = 0; r2 < 2; r2++) add(g, new THREE.BoxGeometry(0.12, 0.1, 0.03), MAT.dark, [-2.75 + k * 0.28, pcbTop + 0.2 + r2 * 0.18, d / 2 - 0.42]);
    }
    anchors.conn = V(-2.6, pcbTop + 0.55, d / 2 - 0.85);
    add(g, rbox(0.95, 0.34, 0.8, 0.12, 3), MAT.metal, [2.2, pcbTop + 0.17, d / 2 - 0.8]);
    // 晶振与贴片元件
    add(g, rbox(0.6, 0.14, 0.3, 0.05, 2), MAT.silver, [0.2, pcbTop + 0.07, 0.6]);
    const rand = rng(7);
    const keep = (x, z) => !(Math.abs(x - afe[0]) < 1.25 && Math.abs(z - afe[2]) < 1.25) && !(Math.abs(x - 0.9) < 0.8 && Math.abs(z + 1.1) < 0.8) &&
      !(Math.abs(x - 2.75) < 1.2 && z < -0.2) && !(z > d / 2 - 1.5) && !(Math.abs(x - 0.2) < 0.5 && Math.abs(z - 0.6) < 0.3);
    const smd = new THREE.BoxGeometry(0.22, 0.08, 0.12);
    for (let k = 0, placed = 0; k < 400 && placed < 46; k++) {
      const x = (rand() - 0.5) * (w - 1.6), z = (rand() - 0.5) * (d - 1.6);
      if (!keep(x, z)) continue;
      add(g, smd, placed % 3 ? MAT.smd : MAT.chip, [x, pcbTop + 0.04, z], [0, rand() < 0.5 ? 0 : Math.PI / 2, 0]);
      placed++;
    }
    // 电池引线（红 / 黑）
    tube(g, [V(-3.9, yBat + 0.1, 0.8), V(-4.3, (yBat + yPcb) / 2, 1.0), V(-3.8, pcbTop, 1.4)], 0.05, MAT.red);
    tube(g, [V(-3.9, yBat + 0.1, 0.5), V(-4.4, (yBat + yPcb) / 2, 0.7), V(-3.8, pcbTop, 1.1)], 0.05, MAT.black);
    anchors.pcb = V(w / 2 - 0.5, pcbTop, 0.6);
  }

  // 上壳
  const top = new THREE.Group();
  top.position.set(0, yTop, 0);
  g.add(top);
  add(top, rbox(w, 0.95, d, 0.42), MAT.shell, [0, 0.475, 0]);
  add(top, new THREE.CylinderGeometry(0.42, 0.42, 0.1, 40), MAT.accent, [3.1, 0.97, 1.7]);
  add(top, new THREE.CylinderGeometry(0.3, 0.3, 0.12, 40), MAT.shell, [3.1, 1.0, 1.7]);
  [MAT.ledG, MAT.ledB, MAT.ledA].forEach((m, i) => add(top, new THREE.CylinderGeometry(0.12, 0.12, 0.05, 24), m, [-3.5 + i * 0.5, 0.96, 2.2]));
  add(top, rbox(3.6, 0.03, 1.3, 0.1, 2), std(0xdfe4ea, { roughness: 0.6 }), [-1.0, 0.95, -0.6]);
  anchors.top = V(-w / 2 + 0.6, yTop + 0.95, -d / 2 + 0.8);
  anchors.power = V(3.1, yTop + 1.0, 1.7);
  anchors.leds = V(-3.0, yTop + 0.98, 2.2);
  anchors.center = V(0, yTop + 0.95, 0);

  // 爆炸图的对齐虚线
  if (exploded) {
    const dashed = new THREE.LineDashedMaterial({ color: 0x94a3b4, dashSize: 0.22, gapSize: 0.14 });
    [[-w / 2 + 0.5, d / 2 - 0.5], [w / 2 - 0.5, d / 2 - 0.5], [w / 2 - 0.5, -d / 2 + 0.5]].forEach(([x, z]) => {
      const l = new THREE.Line(new THREE.BufferGeometry().setFromPoints([V(x, yBot + 1.2, z), V(x, yTop, z)]), dashed);
      l.computeLineDistances();
      g.add(l);
    });
  }
  return { group: g, anchors, connector: V(-1.5, yBot + 0.78, d / 2) };
}

// ───────── PC 端（笔记本示意）与界面 ─────────
function drawUI(g, W, H) {
  g.fillStyle = '#F3F5F8';
  g.fillRect(0, 0, W, H);
  g.fillStyle = '#16202B';
  g.fillRect(0, 0, W, 110);
  g.fillStyle = '#FFFFFF';
  g.font = `700 46px ${FONT}`;
  g.textBaseline = 'middle';
  g.fillText('辅助沟通', 48, 56);
  g.fillStyle = '#18B07A';
  g.beginPath(); g.arc(W - 560, 56, 12, 0, Math.PI * 2); g.fill();
  g.fillStyle = '#C9D3DE';
  g.font = `400 34px ${FONT}`;
  g.fillText('头环已连接 · 信号良好', W - 535, 56);
  const card = (x, y, w, h) => { g.fillStyle = '#FFFFFF'; g.beginPath(); g.roundRect(x, y, w, h, 22); g.fill(); };
  // 左：电极状态
  card(40, 150, 380, 810);
  g.fillStyle = '#16202B'; g.font = `700 36px ${FONT}`; g.fillText('电极状态', 80, 210);
  g.strokeStyle = '#94A3B4'; g.lineWidth = 5;
  g.beginPath(); g.ellipse(230, 520, 140, 170, 0, 0, Math.PI * 2); g.stroke();
  const dots = [[230, 380], [150, 420], [310, 420], [110, 520], [350, 520], [150, 620], [310, 620], [230, 520], [230, 450], [190, 560], [270, 560]];
  dots.forEach(([x, y], i) => { g.fillStyle = i === 5 ? '#E2AB55' : '#18B07A'; g.beginPath(); g.arc(x, y, 16, 0, Math.PI * 2); g.fill(); });
  g.fillStyle = '#566475'; g.font = `400 30px ${FONT}`; g.fillText('接触良好', 80, 790);
  // 中：识别结果
  card(460, 150, 720, 810);
  g.fillStyle = '#566475'; g.font = `400 34px ${FONT}`; g.fillText('识别结果', 510, 210);
  g.fillStyle = '#16202B'; g.font = `700 150px ${FONT}`; g.textAlign = 'center';
  g.fillText('我渴了', 820, 470);
  g.fillStyle = '#1D58A6';
  g.beginPath(); g.moveTo(700, 640); g.lineTo(730, 640); g.lineTo(770, 605); g.lineTo(770, 715); g.lineTo(730, 680); g.lineTo(700, 680); g.closePath(); g.fill();
  g.strokeStyle = '#1D58A6'; g.lineWidth = 8;
  [24, 46].forEach((r) => { g.beginPath(); g.arc(780, 660, r, -0.8, 0.8); g.stroke(); });
  g.font = `700 44px ${FONT}`; g.textAlign = 'left'; g.fillText('已播报', 850, 662);
  g.textAlign = 'left';
  // 右：使用记录
  card(1220, 150, 340, 810);
  g.fillStyle = '#16202B'; g.font = `700 36px ${FONT}`; g.fillText('使用记录', 1260, 210);
  [['10:42', '我渴了'], ['10:15', '是'], ['09:58', '否'], ['09:30', '我想上厕所']].forEach(([t, v], i) => {
    const y = 300 + i * 120;
    g.fillStyle = '#94A3B4'; g.font = `400 28px ${FONT}`; g.fillText(t, 1260, y);
    g.fillStyle = '#16202B'; g.font = `700 34px ${FONT}`; g.fillText(v, 1260, y + 44);
  });
}
function laptop() {
  const g = new THREE.Group();
  const W = 30, D = 21, T = 1.5;
  add(g, rbox(W, T, D, 0.5), MAT.shell, [0, T / 2, 0]);
  add(g, rbox(26.5, 0.04, 9.6, 0.4, 2), MAT.cavity, [0, T + 0.01, -4.6]);
  const keyG = rbox(1.72, 0.2, 1.62, 0.12, 2);
  for (let r = 0; r < 4; r++) for (let k = 0; k < 13; k++) add(g, keyG, MAT.dark, [-11.7 + k * 1.95, T + 0.08, -8.2 + r * 1.95]);
  for (const x of [-11.7, -9.75, 9.75, 11.7]) add(g, keyG, MAT.dark, [x, T + 0.08, -0.4]);
  add(g, rbox(13.5, 0.2, 1.62, 0.12, 2), MAT.dark, [0, T + 0.08, -0.4]);
  add(g, rbox(10, 0.04, 5.8, 0.4, 2), MAT.cavity, [0, T + 0.01, 5.6]);
  // 屏幕
  const lid = new THREE.Group();
  lid.position.set(0, T, -D / 2 + 0.3);
  lid.rotation.x = -0.24;
  g.add(lid);
  add(lid, rbox(W, 20, 0.7, 0.35), MAT.shell, [0, 10, -0.35]);
  add(lid, rbox(W - 0.5, 19.5, 0.06, 0.3, 2), MAT.dark, [0, 10, 0.02]);
  const tex = canvasTex(1600, 1000, drawUI);
  const screen = add(lid, new THREE.PlaneGeometry(27.6, 17.25), new THREE.MeshBasicMaterial({ map: tex, toneMapped: false }), [0, 10.3, 0.06]);
  screen.castShadow = false;
  g.updateMatrixWorld(true);
  return { group: g, anchors: { screen: lid.localToWorld(V(0, 10.3, 0.1)), top: lid.localToWorld(V(-W / 2 + 1, 20, -0.35)), keys: V(-9, T + 0.2, -6) } };
}

// ───────── 照护按键 ─────────
function keyLabel(text, size) {
  return canvasTex(256, 256, (g, w, h) => {
    g.clearRect(0, 0, w, h);
    g.fillStyle = '#FFFFFF';
    g.font = `700 ${size}px ${FONT}`;
    g.textAlign = 'center';
    g.textBaseline = 'middle';
    g.fillText(text, w / 2, h / 2 + 4);
  });
}
function caregiverButton() {
  const g = new THREE.Group();
  add(g, rbox(10, 1.8, 5.4, 0.75), MAT.shell, [0, 0.9, 0]);
  const cap = (x, mat, label, size) => {
    const prof = [V(0, 0), V(1.45, 0), V(1.5, 0.08), V(1.5, 0.42), V(1.38, 0.58), V(1.0, 0.64), V(0, 0.66)].map((p) => new THREE.Vector2(p.x, p.y));
    add(g, new THREE.LatheGeometry(prof, 64), mat, [x, 1.75, 0.15]);
    add(g, new THREE.CircleGeometry(1.15, 48), new THREE.MeshBasicMaterial({ map: keyLabel(label, size), transparent: true, toneMapped: false }), [x, 2.42, 0.15], [-Math.PI / 2, 0, 0]);
  };
  cap(-2.3, MAT.accent, '回答', 78);
  cap(2.3, MAT.amber, '说需求', 62);
  add(g, new THREE.CylinderGeometry(0.14, 0.14, 0.05, 24), MAT.ledG, [0, 1.81, -1.9]);
  return { group: g, anchors: { keyA: V(-2.3, 2.45, 0.15), keyB: V(2.3, 2.45, 0.15), led: V(0, 1.82, -1.9), body: V(4.3, 1.2, 2.7) } };
}

// ───────── 电极单元爆炸图 ─────────
function electrodeExploded() {
  const g = new THREE.Group();
  // 电极座
  const hy = 4.2;
  const prof = [V(0, 0), V(1.0, 0), V(1.05, 0.08), V(1.05, 0.7), V(0.95, 0.85), V(0.5, 0.9), V(0, 0.9)].map((p) => new THREE.Vector2(p.x, p.y));
  add(g, new THREE.LatheGeometry(prof, 64), MAT.slate, [0, hy, 0]);
  add(g, new THREE.CylinderGeometry(0.22, 0.22, 0.5, 24), MAT.slate, [0.55, hy + 1.05, 0]);
  tube(g, [V(0.55, hy + 1.25, 0), V(0.8, hy + 1.8, 0), V(2.0, hy + 2.0, 0)], 0.1, MAT.slate);
  add(g, new THREE.SphereGeometry(0.1, 16, 12), MAT.slate, [2.0, hy + 2.0, 0]);
  // 弹簧
  const sy = 2.35, turns = 4.5, R = 0.5, Hs = 1.0;
  const pts = [];
  for (let k = 0; k <= 200; k++) {
    const a = (k / 200) * turns * Math.PI * 2;
    pts.push(V(R * Math.cos(a), sy - Hs / 2 + (k / 200) * Hs, R * Math.sin(a)));
  }
  add(g, new THREE.TubeGeometry(new THREE.CatmullRomCurve3(pts), 400, 0.055, 10, false), MAT.metal);
  // 电极头：底座 + 多针
  const ey = 0.6;
  add(g, new THREE.CylinderGeometry(0.85, 0.85, 0.2, 48), MAT.agcl, [0, ey, 0]);
  add(g, new THREE.CylinderGeometry(0.3, 0.3, 0.35, 32), MAT.agcl, [0, ey + 0.27, 0]);
  const pinG = new THREE.CylinderGeometry(0.085, 0.085, 0.7, 14);
  const tipG = new THREE.SphereGeometry(0.085, 14, 10);
  const pins = [[0, 0]];
  for (let k = 0; k < 8; k++) pins.push([0.55 * Math.cos((k * Math.PI) / 4), 0.55 * Math.sin((k * Math.PI) / 4)]);
  for (const [px, pz] of pins) {
    add(g, pinG, MAT.agcl, [px, ey - 0.45, pz]);
    add(g, tipG, MAT.agcl, [px, ey - 0.8, pz]);
  }
  const dashed = new THREE.LineDashedMaterial({ color: 0x94a3b4, dashSize: 0.16, gapSize: 0.1 });
  const l = new THREE.Line(new THREE.BufferGeometry().setFromPoints([V(0, hy + 1.3, 0), V(0, -0.6, 0)]), dashed);
  l.computeLineDistances();
  g.add(l);
  return { group: g, anchors: { housing: V(1.05, hy + 0.45, 0), spring: V(R, sy, 0), head: V(0.85, ey, 0), pins: V(0.55, ey - 0.75, 0), cable: V(2.0, hy + 2.0, 0) } };
}

// ───────── 展示用头模 ─────────
function headForm() {
  const g = new THREE.Group();
  const s = add(g, new THREE.SphereGeometry(1, 96, 64), MAT.head, [0, -1, 0]);
  s.scale.set(7.75, 11, 9.65);
  add(g, new THREE.CylinderGeometry(3.7, 4.4, 6, 64), MAT.head, [0, -13.2, -0.8]);
  add(g, new THREE.CylinderGeometry(6.2, 6.6, 1.0, 64), MAT.head, [0, -16.5, -0.6]);
  return g;
}

// ───────── 场景 ─────────
function toWorld(group, anchors) {
  group.updateMatrixWorld(true);
  const out = {};
  for (const [k, v] of Object.entries(anchors)) out[k] = group.localToWorld(v.clone());
  return out;
}
const BUILDERS = {
  headband() {
    const scene = new THREE.Scene();
    const hb = headband();
    hb.group.rotation.y = Math.PI * 0.75 + 0.35;
    scene.add(hb.group);
    return { scene, anchors: toWorld(hb.group, hb.anchors) };
  },
  electrode() {
    const scene = new THREE.Scene();
    const e = electrodeExploded();
    e.group.rotation.y = 0.5;
    scene.add(e.group);
    return { scene, anchors: toWorld(e.group, e.anchors) };
  },
  amplifier() {
    const scene = new THREE.Scene();
    const a = amplifier({ exploded: true, gap: 2.4 });
    a.group.rotation.y = 0.25;
    scene.add(a.group);
    return { scene, anchors: toWorld(a.group, a.anchors) };
  },
  laptop() {
    const scene = new THREE.Scene();
    const l = laptop();
    l.group.rotation.y = 0.3;
    scene.add(l.group);
    return { scene, anchors: toWorld(l.group, l.anchors) };
  },
  button() {
    const scene = new THREE.Scene();
    const b = caregiverButton();
    b.group.rotation.y = 0.3;
    scene.add(b.group);
    return { scene, anchors: toWorld(b.group, b.anchors) };
  },
  ampSmall() {
    const scene = new THREE.Scene();
    const a = amplifier();
    a.group.rotation.y = 0.25;
    scene.add(a.group);
    return { scene, anchors: toWorld(a.group, a.anchors) };
  },
  // 整机：头模上戴好头环，导线接放大器；PC 端与照护按键放在旁边
  system() {
    const scene = new THREE.Scene();
    const ground = -17;
    const head = headForm();
    scene.add(head);
    const amp = amplifier();
    amp.group.position.set(10.5, ground, 6.5);
    amp.group.rotation.y = -0.35;
    scene.add(amp.group);
    amp.group.updateMatrixWorld(true);
    const conn = amp.group.localToWorld(amp.connector.clone());
    // 头环朝向：后部朝向观察者偏右；导线末端接到放大器前面板的插座
    const rotY = Math.PI * 0.75 + 0.55;
    const tmp = new THREE.Group();
    tmp.rotation.y = rotY;
    tmp.updateMatrixWorld(true);
    const nrm = V(0, 0, 1).applyQuaternion(amp.group.quaternion);
    const inv = tmp.quaternion.clone().invert();
    const hb2 = headband({
      plug: true,
      cableEnd: tmp.worldToLocal(conn.clone().addScaledVector(nrm, 2.6)),
      cableDir: nrm.clone().negate().applyQuaternion(inv),
    });
    hb2.group.rotation.y = rotY;
    scene.add(hb2.group);
    const lap = laptop();
    lap.group.position.set(22, ground, -14);
    lap.group.rotation.y = 0.15;
    scene.add(lap.group);
    const btn = caregiverButton();
    btn.group.position.set(25, ground, 7);
    btn.group.rotation.y = 0.3;
    scene.add(btn.group);
    const anchors = {
      ...Object.fromEntries(Object.entries(toWorld(hb2.group, { headband: hb2.anchors.arch, cable: hb2.anchors.cable, clip: hb2.anchors.clip }))),
      ...Object.fromEntries(Object.entries(toWorld(amp.group, { amp: amp.anchors.center, ampPort: amp.anchors.ports }))),
      ...Object.fromEntries(Object.entries(toWorld(lap.group, { laptop: lap.anchors.top, screen: lap.anchors.screen }))),
      ...Object.fromEntries(Object.entries(toWorld(btn.group, { button: btn.anchors.keyB, buttonBody: btn.anchors.body }))),
    };
    return { scene, anchors, ground };
  },
};

// ───────── 渲染 ─────────
let renderer, envTex;
function setup() {
  if (renderer) return;
  renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true, preserveDrawingBuffer: true });
  renderer.setPixelRatio(1);
  renderer.toneMapping = THREE.NeutralToneMapping;
  renderer.toneMappingExposure = 1.0;
  renderer.shadowMap.enabled = true;
  renderer.shadowMap.type = THREE.PCFSoftShadowMap;
  document.body.appendChild(renderer.domElement);
  const pmrem = new THREE.PMREMGenerator(renderer);
  envTex = pmrem.fromScene(new RoomEnvironment(), 0.04).texture;
}

export async function renderScene(name, width, opts = {}) {
  setup();
  await document.fonts.ready;
  const { scene, anchors, ground } = BUILDERS[name]();
  scene.environment = envTex;
  scene.environmentIntensity = 0.85;
  scene.add(new THREE.HemisphereLight(0xffffff, 0xaab4c0, 0.35));
  const key = new THREE.DirectionalLight(0xffffff, 1.5);
  key.position.set(-14, 30, 18);
  scene.add(key);
  const rim = new THREE.DirectionalLight(0xffffff, 0.45);
  rim.position.set(20, 8, -16);
  scene.add(rim);
  if (ground !== undefined) {
    key.castShadow = true;
    key.shadow.mapSize.set(4096, 4096);
    Object.assign(key.shadow.camera, { left: -50, right: 50, top: 50, bottom: -50, near: 1, far: 150 });
    key.shadow.bias = -0.0005;
    const plane = new THREE.Mesh(new THREE.PlaneGeometry(400, 400), new THREE.ShadowMaterial({ opacity: 0.14 }));
    plane.rotation.x = -Math.PI / 2;
    plane.position.y = ground;
    plane.receiveShadow = true;
    plane.userData.noFrame = true;
    scene.add(plane);
  }

  // 正交相机，按物体在画面上的范围取景
  const cam = new THREE.OrthographicCamera(-1, 1, 1, -1, 0.1, 1000);
  cam.position.copy(CAM.clone().multiplyScalar(300));
  cam.up.copy(UP);
  cam.lookAt(0, 0, 0);
  cam.updateMatrixWorld(true);
  scene.updateMatrixWorld(true);
  const inv = cam.matrixWorldInverse;
  let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity;
  const v = new THREE.Vector3();
  scene.traverse((o) => {
    if (!(o.isMesh || o.isLine) || o.userData.noFrame) return;
    const pos = o.geometry.attributes.position;
    for (let i = 0; i < pos.count; i++) {
      v.fromBufferAttribute(pos, i).applyMatrix4(o.matrixWorld).applyMatrix4(inv);
      x0 = Math.min(x0, v.x); x1 = Math.max(x1, v.x); y0 = Math.min(y0, v.y); y1 = Math.max(y1, v.y);
    }
  });
  const pad = (opts.pad ?? 0.03) * Math.max(x1 - x0, y1 - y0);
  Object.assign(cam, { left: x0 - pad, right: x1 + pad, top: y1 + pad, bottom: y0 - pad });
  cam.updateProjectionMatrix();
  const W = width, H = Math.round((width * (cam.top - cam.bottom)) / (cam.right - cam.left));
  renderer.setSize(W, H);
  renderer.render(scene, cam);
  const out = {};
  for (const [k, p] of Object.entries(anchors)) {
    const q = p.clone().applyMatrix4(inv);
    out[k] = [+((q.x - cam.left) / (cam.right - cam.left)).toFixed(4), +((cam.top - q.y) / (cam.top - cam.bottom)).toFixed(4)];
  }
  return { url: renderer.domElement.toDataURL('image/png'), w: W, h: H, anchors: out };
}

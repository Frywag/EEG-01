// 产品渲染图：采集系统（头环，放大器集成在后部的信号单元里）、总控系统（解码主机 + 按键）、
// 两块显示屏（脑电实时显示与操控的大屏、给使用者看的解码结果小屏），以及信号单元爆炸图、电极爆炸图、整机图。
// 在浏览器里用 three.js 渲染（由 render-product.js 调用）。单位约为厘米，y 轴向上。
// 每个场景返回 { scene, anchors }：anchors 为需要在 PPT 上引出标注的三维点，渲染后换算成图片上的位置。
// 名字以 ui 开头的“场景”不是三维模型，直接输出屏幕界面图。
import * as THREE from 'three';
import { RoundedBoxGeometry } from 'three/addons/geometries/RoundedBoxGeometry.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';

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
// 托盘（有底无盖）
function trayGeo(W, D, H, wall, R) {
  const outer = rrShape(W, D, R);
  outer.holes.push(rrShape(W - 2 * wall, D - 2 * wall, Math.max(0.05, R - wall)));
  const geo = new THREE.ExtrudeGeometry(outer, { depth: H, bevelEnabled: true, bevelThickness: 0.05, bevelSize: 0.05, bevelSegments: 3, curveSegments: 32 });
  geo.rotateX(-Math.PI / 2);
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
function frames(fn, n, t0, t1, bDir) {
  const f = { P: [], N: [], B: [] };
  for (let i = 0; i <= n; i++) {
    const r = fn(t0 + ((t1 - t0) * i) / n);
    f.P.push(r.p); f.N.push(r.n); f.B.push(bDir);
  }
  return f;
}
function tube(parent, pts, r, mat) {
  const curve = new THREE.CatmullRomCurve3(pts);
  add(parent, new THREE.TubeGeometry(curve, 96, r, 16, false), mat);
  return curve;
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
// 电极在外侧的顶盖：铝圈 + 接触指示灯
function cap(parent, p, n) {
  const o = new THREE.Group();
  o.position.copy(p);
  orientY(o, n);
  parent.add(o);
  add(o, new THREE.CylinderGeometry(0.46, 0.52, 0.16, 40), MAT.alu, [0, 0.06, 0]);
  add(o, new THREE.CylinderGeometry(0.15, 0.15, 0.03, 24), MAT.green, [0, 0.15, 0]);
  add(o, new THREE.CylinderGeometry(0.3, 0.3, 0.01, 24), MAT.greenGlow, [0, 0.148, 0]);
  return o;
}

// ───────── 信号单元（放大器集成在头环后部）─────────
// 局部坐标：+y 朝外（离开头部），平面 W × D；exploded 时各层沿 +y 拉开
const SU = { W: 7.6, D: 5.2, R: 2.3, H: 1.85 };
function signalUnit({ exploded = false, gap = 2.0 } = {}) {
  const g = new THREE.Group();
  const { W, D, R, H } = SU;
  const anchors = {};
  // 外壳上的铝盖与光环（盖在外壳顶面 y = top）
  const lid = (top) => {
    add(g, slab(6.4, 4.0, 0.06, 1.75, 0.02, 2), MAT.glow, [0, top - 0.05, 0]);
    add(g, slab(5.7, 3.3, 0.14, 1.45, 0.04, 3), MAT.cyan, [0, top - 0.06, 0]);
    add(g, slab(5.3, 2.9, 0.24, 1.25, 0.08, 4), MAT.alu, [0, top - 0.04, 0]);
    // 电量指示：四个小灯
    [-0.6, -0.2, 0.2, 0.6].forEach((x, i) => add(g, new THREE.CylinderGeometry(0.07, 0.07, 0.02, 16), i < 3 ? MAT.cyan : MAT.dim, [x, top + 0.005, D / 2 - 0.62]));
    anchors.lid = V(-1.4, top + 0.2, -0.6);
    anchors.ring = V(2.75, top + 0.05, -0.2);
    anchors.leds = V(0.6, top + 0.02, D / 2 - 0.62);
  };
  if (!exploded) {
    add(g, slab(W, D, H, R, 0.68, 16), MAT.shell);
    lid(H);
    // 侧面 USB-C 充电口（朝下）
    add(g, rbox(1.0, 0.34, 0.12, 0.16, 3), MAT.black, [1.7, H * 0.45, -D / 2 + 0.03]);
    anchors.usb = V(1.7, H * 0.45, -D / 2);
    anchors.body = V(-W / 2 + 0.3, H * 0.5, 0);
    return { group: g, anchors };
  }
  // 内壳（贴头一侧）+ 软垫 + 两端接电极的柔性排线
  add(g, slab(W - 0.4, D - 0.4, 0.2, R - 0.2, 0.08), MAT.liner, [0, -0.2, 0]);
  add(g, slab(W, D, 0.3, R, 0.12), MAT.matte, [0, 0, 0]);
  add(g, trayGeo(W, D, 0.65, 0.26, R), MAT.matte, [0, 0.28, 0]);
  [-1, 1].forEach((s) => {
    add(g, rbox(0.9, 0.3, 1.3, 0.06, 2), MAT.chip, [s * (W / 2 - 0.85), 0.45, 0]);
    add(g, new THREE.BoxGeometry(2.9, 0.025, 1.0), MAT.flex, [s * (W / 2 + 1.1), 0.5, 0]);
    add(g, rbox(0.7, 0.18, 1.1, 0.05, 2), MAT.chip, [s * (W / 2 + 2.6), 0.5, 0]);
  });
  anchors.tray = V(-W / 2 + 0.6, 0.6, D / 2 - 0.9);
  anchors.flex = V(W / 2 + 1.6, 0.52, 0.5);
  // 锂电池
  const yBat = gap * 0.85;
  add(g, slab(6.0, 3.7, 0.45, 1.4, 0.12), MAT.battery, [0, yBat, 0]);
  add(g, slab(2.0, 1.1, 0.02, 0.3, 0.005, 1), phys(0xe9edf2, { roughness: 0.6 }), [-1.2, yBat + 0.45, 0.3]);
  anchors.battery = V(2.4, yBat + 0.3, 1.4);
  // 信号板：前端放大与模数转换、主控、蓝牙 / Wi-Fi、USB-C、排线座
  const yPcb = yBat + gap * 0.95;
  const top = yPcb + 0.12;
  add(g, slab(7.1, 4.7, 0.12, 2.0, 0.03, 2), MAT.pcb, [0, yPcb, 0]);
  const leg = new THREE.BoxGeometry(0.05, 0.04, 0.16);
  const afe = (x, z) => {
    add(g, new THREE.BoxGeometry(1.15, 0.16, 1.15), MAT.chip, [x, top + 0.08, z]);
    for (let k = 0; k < 9; k++) {
      const o = -0.44 + (k * 0.88) / 8;
      add(g, leg, MAT.pin, [x + o, top + 0.02, z - 0.65]);
      add(g, leg, MAT.pin, [x + o, top + 0.02, z + 0.65]);
      add(g, leg, MAT.pin, [x - 0.65, top + 0.02, z + o], [0, Math.PI / 2, 0]);
      add(g, leg, MAT.pin, [x + 0.65, top + 0.02, z + o], [0, Math.PI / 2, 0]);
    }
  };
  afe(-1.7, -0.75);
  afe(-1.7, 0.85);
  anchors.afe = V(-2.2, top + 0.16, -1.2);
  add(g, new THREE.BoxGeometry(0.9, 0.12, 0.9), MAT.chip, [0.3, top + 0.06, 0.1]);
  add(g, rbox(1.7, 0.28, 1.2, 0.04, 2), MAT.alu, [2.1, top + 0.14, -0.85]);
  add(g, new THREE.BoxGeometry(1.6, 0.015, 0.1), MAT.gold, [2.1, top + 0.01, -1.85]);
  anchors.radio = V(2.85, top + 0.28, -0.85);
  add(g, rbox(0.95, 0.32, 0.75, 0.12, 3), MAT.alu, [1.7, top + 0.16, 1.95]);
  [-1, 1].forEach((s) => add(g, rbox(0.55, 0.22, 1.0, 0.04, 2), MAT.chip, [s * 3.0, top + 0.11, 0]));
  [[-1, -1], [1, -1], [-1, 1], [1, 1]].forEach(([sx, sz]) =>
    add(g, new THREE.RingGeometry(0.1, 0.19, 24), MAT.gold, [sx * 2.6, top + 0.004, sz * 1.65], [-Math.PI / 2, 0, 0]));
  const rand = rng(11);
  const smd = new THREE.BoxGeometry(0.2, 0.07, 0.11);
  const free = (x, z) => !(x < -0.9 && Math.abs(z) < 1.7) && !(Math.abs(x - 0.3) < 0.7 && Math.abs(z - 0.1) < 0.7) &&
    !(x > 1.1 && z < -0.1) && !(Math.abs(x - 1.7) < 0.7 && z > 1.4) && Math.abs(x) < 2.7 && (x * x) / 9.5 + (z * z) / 4.4 < 1;
  for (let k = 0, placed = 0; k < 500 && placed < 40; k++) {
    const x = (rand() - 0.5) * 6, z = (rand() - 0.5) * 4;
    if (!free(x, z)) continue;
    add(g, smd, placed % 3 ? MAT.smd : MAT.chip, [x, top + 0.035, z], [0, rand() < 0.5 ? 0 : Math.PI / 2, 0]);
    placed++;
  }
  anchors.pcb = V(3.3, top, 0.6);
  // 外壳（亮面）+ 铝盖 + 光环
  const yTop = yPcb + gap * 1.05;
  const hShell = 1.15;
  add(g, slab(W, D, hShell, R, 0.55, 16), MAT.shell, [0, yTop, 0]);
  lid(yTop + hShell);
  anchors.shell = V(-W / 2 + 0.25, yTop + 0.6, 0.6);
  // 对齐虚线
  const dashed = new THREE.LineDashedMaterial({ color: 0x8a96a5, dashSize: 0.2, gapSize: 0.13 });
  [[-2.6, 1.6], [2.6, 1.6], [2.6, -1.6]].forEach(([x, z]) => {
    const l = new THREE.Line(new THREE.BufferGeometry().setFromPoints([V(x, 0.95, z), V(x, yTop, z)]), dashed);
    l.computeLineDistances();
    g.add(l);
  });
  return { group: g, anchors };
}

// ───────── 采集头环：头带 + 冠状 / 矢状两道弓 + 头顶中心盖 + 后部信号单元 + 耳后参考电极 ─────────
const HB = { A: 10, B: 8.2 };
function headband() {
  const g = new THREE.Group();
  const { A, B } = HB;
  const ringAt = (t) => ({ p: V(B * Math.sin(t), 0, A * Math.cos(t)), n: V(Math.sin(t) / B, 0, Math.cos(t) / A).normalize() });
  const rf = frames(ringAt, 240, 0, 2 * Math.PI, UP);
  rf.P.pop(); rf.N.pop(); rf.B.pop();
  // 头带：亮面外壳、内衬软垫、上下铝边、外侧光带
  add(g, sweep(rf, rr(0.42, 2.1, 0.18, 0.21), true), MAT.shell);
  add(g, sweep(rf, rr(0.4, 1.9, 0.16, -0.16), true), MAT.liner);
  [-1, 1].forEach((s) => add(g, sweep(rf, rr(0.12, 0.06, 0.025, 0.36, s * 1.04), true), MAT.alu));
  add(g, sweep(rf, rr(0.04, 0.13, 0.02, 0.43), true), MAT.cyan);
  add(g, sweep(rf, rr(0.06, 0.42, 0.03, 0.44), true), MAT.glow);

  // 两道弓：冠状（左右）与矢状（前后），在头顶交叉
  const y0 = 0.9, c = 10.5;
  const cor = (s) => ({ p: V(B * Math.cos(s), y0 + c * Math.sin(s), 0), n: V(Math.cos(s) / B, Math.sin(s) / c, 0).normalize() });
  const sag = (s) => ({ p: V(0, y0 + c * Math.sin(s), A * Math.cos(s)), n: V(0, Math.sin(s) / c, Math.cos(s) / A).normalize() });
  const arch = (fn, bDir) => {
    const f = frames(fn, 160, 0, Math.PI, bDir);
    add(g, sweep(f, rr(0.32, 1.45, 0.14, 0.16), false), MAT.shell);
    add(g, sweep(f, rr(0.28, 1.25, 0.12, -0.13), false), MAT.liner);
    add(g, sweep(f, rr(0.03, 0.28, 0.012, 0.33), false), MAT.alu);
  };
  arch(cor, V(0, 0, 1));
  arch(sag, V(1, 0, 0));
  // 头顶中心盖（下面是 Cz 电极）
  const crown = new THREE.Group();
  crown.position.set(0, y0 + c + 0.3, 0);
  g.add(crown);
  add(crown, new THREE.CylinderGeometry(1.25, 1.4, 0.34, 64), MAT.shell, [0, 0, 0]);
  add(crown, new THREE.CylinderGeometry(0.95, 0.95, 0.12, 64), MAT.alu, [0, 0.2, 0]);
  add(crown, new THREE.TorusGeometry(1.1, 0.045, 12, 96), MAT.cyan, [0, 0.19, 0], [Math.PI / 2, 0, 0]);
  add(crown, new THREE.TorusGeometry(1.1, 0.16, 12, 96), MAT.glow, [0, 0.19, 0], [Math.PI / 2, 0, 0]);

  // 电极：内侧电极单元，弓上在外侧有铝盖和指示灯
  const pods = {};
  const place = (key, r, inset, withCap = true, capOff = 0.32) => {
    const o = pod();
    o.position.copy(r.p.clone().addScaledVector(r.n, -inset));
    orientY(o, r.n.clone().negate());
    g.add(o);
    pods[key] = o;
    if (withCap) cap(g, r.p.clone().addScaledVector(r.n, capOff), r.n);
  };
  [0.32, 0.8, 1.27, 1.9, 2.42].forEach((t) => [t, -t].forEach((tt) => place(`r${tt.toFixed(2)}`, ringAt(tt), 0.5, false)));
  [0.6, 1.08, 2.06, 2.54].forEach((s, i) => place(`c${i}`, cor(s), 0.45));
  [0.5, 1.05, 2.09, 2.6].forEach((s, i) => place(`s${i}`, sag(s), 0.45));
  place('cz', sag(Math.PI / 2), 0.45, false);

  // 耳后参考电极：从头带向下伸出的短臂
  const refs = {};
  [1, -1].forEach((side) => {
    const t = side * (Math.PI / 2 + 0.62);
    const r = ringAt(t);
    const tan = V(B * Math.cos(t), 0, -A * Math.sin(t)).normalize();
    const f = { P: [], N: [], B: [] };
    for (let i = 0; i <= 20; i++) {
      const k = i / 20;
      f.P.push(r.p.clone().add(V(0, -0.6 - 3.2 * k, 0)).addScaledVector(r.n, -0.25 * k * k));
      f.N.push(r.n.clone()); f.B.push(tan.clone());
    }
    add(g, sweep(f, rr(0.34, 1.25, 0.15, 0.17), false), MAT.shell);
    const end = f.P[20];
    const e = new THREE.Group();
    e.position.copy(end);
    orientY(e, r.n);
    g.add(e);
    add(e, new THREE.CylinderGeometry(0.68, 0.68, 0.42, 48), MAT.shell, [0, 0.12, 0]);
    add(e, new THREE.CylinderGeometry(0.42, 0.42, 0.06, 48), MAT.alu, [0, 0.35, 0]);
    const o = pod();
    o.position.copy(end.clone().addScaledVector(r.n, -0.45));
    orientY(o, r.n.clone().negate());
    g.add(o);
    refs[side] = end.clone().addScaledVector(r.n, 0.4);
  });

  // 后部信号单元（放大器、模数转换、无线、电池都在里面），局部 +y 朝后（-z）
  const su = signalUnit();
  su.group.rotation.x = -Math.PI / 2;
  su.group.position.set(0, -0.55, -A + 0.15);
  g.add(su.group);

  g.updateMatrixWorld(true);
  const w = (o, v) => o.localToWorld(v.clone());
  const anchors = {
    band: ringAt(0.55).p.clone().addScaledVector(ringAt(0.55).n, 0.42).add(V(0, 0.75, 0)),
    light: ringAt(-1.05).p.clone().addScaledVector(ringAt(-1.05).n, 0.45),
    cor: cor(0.85).p.clone().addScaledVector(cor(0.85).n, 0.32),
    sag: sag(0.78).p.clone().addScaledVector(sag(0.78).n, 0.32),
    crown: crown.localToWorld(V(0.6, 0.27, 0.6)),
    cap: cor(1.08).p.clone().addScaledVector(cor(1.08).n, 0.48),
    capS: sag(2.09).p.clone().addScaledVector(sag(2.09).n, 0.48),
    pod: pods['r0.80'].localToWorld(V(0, 0.55, 0)),
    podL: pods['r-0.80'].localToWorld(V(0, 0.55, 0)),
    ref: refs[1],
    ref2: refs[-1],
    unit: w(su.group, su.anchors.lid),
    unitRing: w(su.group, su.anchors.ring),
    unitBody: w(su.group, su.anchors.body),
    usb: w(su.group, su.anchors.usb),
    leds: w(su.group, su.anchors.leds),
  };
  return { group: g, anchors };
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

// ───────── 总控系统：解码主机 + 按键（顶部铝制圆键带光环） ─────────
function playIcon() {
  return canvasTex(256, 256, (g, w, h) => {
    g.clearRect(0, 0, w, h);
    g.fillStyle = 'rgba(40,46,54,0.85)';
    g.beginPath(); g.moveTo(100, 78); g.lineTo(100, 178); g.lineTo(184, 128); g.closePath(); g.fill();
  });
}
function hub() {
  const g = new THREE.Group();
  const W = 15, H = 4.2, R = 3.4;
  add(g, slab(W, W, H, R, 0.5, 8), MAT.aluDark);
  add(g, slab(W - 1.4, W - 1.4, 0.05, R - 0.7, 0.015, 2), MAT.glass, [0, H - 0.02, 0]);
  const prof = [[0, 0], [2.5, 0], [2.58, 0.06], [2.58, 0.46], [2.48, 0.58], [2.15, 0.62], [0, 0.6]].map(([x, y]) => new THREE.Vector2(x, y));
  add(g, new THREE.LatheGeometry(prof, 96), MAT.alu, [0, H + 0.03, 0]);
  add(g, new THREE.CircleGeometry(1.5, 48), new THREE.MeshBasicMaterial({ map: playIcon(), transparent: true }), [0, H + 0.64, 0], [-Math.PI / 2, 0, 0]);
  add(g, new THREE.TorusGeometry(2.88, 0.055, 14, 128), MAT.cyan, [0, H + 0.05, 0], [Math.PI / 2, 0, 0]);
  add(g, new THREE.TorusGeometry(2.88, 0.2, 14, 128), MAT.glow, [0, H + 0.05, 0], [Math.PI / 2, 0, 0]);
  // 正面状态光条，侧面接口
  add(g, rbox(5.2, 0.14, 0.06, 0.03, 2), MAT.cyan, [0, 1.25, W / 2 + 0.005]);
  add(g, rbox(6.0, 0.4, 0.04, 0.1, 2), MAT.glow, [0, 1.25, W / 2 + 0.01]);
  [[-3.2, 0.9], [-1.6, 0.9]].forEach(([z, w]) => add(g, rbox(0.08, 0.34, w, 0.12, 2), MAT.black, [W / 2 + 0.005, 2.0, z]));
  add(g, rbox(0.08, 0.6, 1.6, 0.1, 2), MAT.black, [W / 2 + 0.005, 2.0, 0.6]);
  return { group: g, anchors: { button: V(1.4, H + 0.62, -1.4), body: V(W / 2 - 1.5, H * 0.55, W / 2), light: V(2.6, 1.25, W / 2) } };
}

// ───────── 平板显示屏（深空灰铝边框，玻璃屏幕）与支架 ─────────
function tablet({ w, h, tex, stand }) {
  const g = new THREE.Group();
  const dev = new THREE.Group();
  g.add(dev);
  const T = 0.62;
  const body = add(dev, slab(w, h, T, 1.1, 0.22, 6), MAT.aluDark);
  body.rotation.x = Math.PI / 2; // 顶面（屏幕一侧）朝 +z
  body.position.z = -T;
  const glass = add(dev, slab(w - 0.24, h - 0.24, 0.04, 1.0, 0.015, 2), MAT.glass);
  glass.rotation.x = Math.PI / 2;
  glass.position.z = -0.03;
  const scr = add(dev, new THREE.PlaneGeometry(w - 1.3, h - 1.3), new THREE.MeshBasicMaterial({ map: tex, toneMapped: false }), [0, 0, 0.015]);
  scr.castShadow = false;
  const anchors = { screen: V(-w / 2 + 2.2, h / 2 - 2.2, 0.02), corner: V(w / 2 - 0.6, h / 2 - 0.3, 0.02), edge: V(w / 2, 0, -T / 2) };
  if (stand === 'easel') {
    // 斜靠式底座：底板 + 后撑
    const tilt = 0.2, lift = 1.3;
    dev.rotation.x = -tilt;
    dev.position.set(0, lift + (h / 2) * Math.cos(tilt), -(h / 2) * Math.sin(tilt) + 1.6);
    add(g, slab(w * 0.42, 9, 0.55, 1.4, 0.2), MAT.aluDark, [0, 0, -1.2]);
    add(g, rbox(w * 0.42 - 0.6, 0.9, 0.7, 0.2), MAT.aluDark, [0, 0.95, 2.6]);
    const arm = add(g, rbox(5.0, h * 0.62, 0.55, 0.25), MAT.aluDark, [0, h * 0.3, -3.4]);
    arm.rotation.x = 0.3;
    anchors.base = V(w * 0.21 - 0.5, 0.4, 3.0);
  } else if (stand === 'pole') {
    // 立杆支架：圆底座 + 立杆 + 关节，屏幕在使用者眼前
    const top = 15.2;
    add(g, new THREE.CylinderGeometry(5.6, 6.0, 0.9, 64), MAT.aluDark, [0, 0.45, 0]);
    add(g, new THREE.CylinderGeometry(0.45, 0.45, top - 0.9, 32), MAT.alu, [0, 0.9 + (top - 0.9) / 2, -0.8]);
    add(g, new THREE.SphereGeometry(0.85, 32, 24), MAT.aluDark, [0, top, -0.8]);
    add(g, rbox(4.5, 3.2, 0.7, 0.3), MAT.aluDark, [0, top, -0.95]);
    dev.rotation.x = -0.1;
    dev.position.set(0, top + 0.4, 0);
    anchors.base = V(4.5, 0.6, 3.0);
  }
  g.updateMatrixWorld(true);
  for (const k of ['screen', 'corner', 'edge']) anchors[k] = dev.localToWorld(anchors[k]);
  return { group: g, anchors };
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
const UI = {
  uiMonitor: [1920, 1200, (g, w, h, d) => drawMonitor(g, w, h, d.life, d.prob)],
  uiPick: [1600, 1000, (g, w, h, d) => drawUser(g, w, h, d.life, d.prob, 'pick')],
  uiConfirm: [1600, 1000, (g, w, h, d) => drawUser(g, w, h, d.life, d.prob, 'confirm')],
};

// ───────── 电极单元爆炸图 ─────────
function electrodeExploded() {
  const g = new THREE.Group();
  const hy = 4.2;
  const prof = [V(0, 0), V(1.0, 0), V(1.05, 0.08), V(1.05, 0.7), V(0.95, 0.85), V(0.5, 0.9), V(0, 0.9)].map((p) => new THREE.Vector2(p.x, p.y));
  add(g, new THREE.LatheGeometry(prof, 64), MAT.matte, [0, hy, 0]);
  add(g, new THREE.CylinderGeometry(0.62, 0.62, 0.08, 48), MAT.alu, [0, hy + 0.92, 0]);
  add(g, new THREE.BoxGeometry(2.2, 0.025, 0.7), MAT.flex, [1.9, hy + 0.55, 0]);
  const sy = 2.35, turns = 4.5, R = 0.5, Hs = 1.0;
  const pts = [];
  for (let k = 0; k <= 200; k++) {
    const a = (k / 200) * turns * Math.PI * 2;
    pts.push(V(R * Math.cos(a), sy - Hs / 2 + (k / 200) * Hs, R * Math.sin(a)));
  }
  add(g, new THREE.TubeGeometry(new THREE.CatmullRomCurve3(pts), 400, 0.055, 10, false), MAT.pin);
  const ey = 0.6;
  add(g, new THREE.CylinderGeometry(0.85, 0.85, 0.2, 48), MAT.pin, [0, ey, 0]);
  add(g, new THREE.CylinderGeometry(0.3, 0.3, 0.35, 32), MAT.pin, [0, ey + 0.27, 0]);
  const pinG = new THREE.CylinderGeometry(0.085, 0.085, 0.7, 14);
  const tipG = new THREE.SphereGeometry(0.085, 14, 10);
  const pins = [[0, 0]];
  for (let k = 0; k < 8; k++) pins.push([0.55 * Math.cos((k * Math.PI) / 4), 0.55 * Math.sin((k * Math.PI) / 4)]);
  for (const [px, pz] of pins) {
    add(g, pinG, MAT.pin, [px, ey - 0.45, pz]);
    add(g, tipG, MAT.pin, [px, ey - 0.8, pz]);
  }
  const dashed = new THREE.LineDashedMaterial({ color: 0x8a96a5, dashSize: 0.16, gapSize: 0.1 });
  const l = new THREE.Line(new THREE.BufferGeometry().setFromPoints([V(0, hy + 1.3, 0), V(0, -0.6, 0)]), dashed);
  l.computeLineDistances();
  g.add(l);
  return { group: g, anchors: { housing: V(1.05, hy + 0.45, 0), spring: V(R, sy, 0), head: V(0.85, ey, 0), pins: V(0.55, ey - 0.75, 0), flex: V(2.9, hy + 0.56, 0) } };
}

// ───────── 场景 ─────────
function toWorld(group, anchors) {
  group.updateMatrixWorld(true);
  const out = {};
  for (const [k, v] of Object.entries(anchors)) out[k] = group.localToWorld(v.clone());
  return out;
}
const BUILDERS = {
  // 头环单独展示：从右后方看，后部信号单元朝向右侧
  headband() {
    const scene = new THREE.Scene();
    const hb = headband();
    hb.group.rotation.y = -Math.PI / 2 - 0.2;
    scene.add(hb.group);
    return { scene, anchors: toWorld(hb.group, hb.anchors), view: { dir: V(1, 0.7, 1), fov: 26 } };
  },
  unit() {
    const scene = new THREE.Scene();
    const u = signalUnit({ exploded: true, gap: 2.7 });
    u.group.rotation.y = 0.32;
    scene.add(u.group);
    return { scene, anchors: toWorld(u.group, u.anchors), view: { dir: V(1, 1.05, 1) } };
  },
  electrode() {
    const scene = new THREE.Scene();
    const e = electrodeExploded();
    e.group.rotation.y = 0.5;
    scene.add(e.group);
    return { scene, anchors: toWorld(e.group, e.anchors), view: { dir: V(1, 0.82, 1) } };
  },
  // 整机：头模戴好头环（脸朝左后方），面前立着使用者看的小屏；右侧是总控系统和脑电实时显示的大屏
  system(d) {
    const scene = new THREE.Scene();
    const ground = -17;
    const face = -Math.PI / 2;
    const head = bust();
    head.rotation.y = face;
    scene.add(head);
    const hb = headband();
    hb.group.rotation.y = face;
    scene.add(hb.group);
    const small = tablet({ w: 25, h: 16.5, tex: canvasTex(...UI.uiConfirm.slice(0, 2), (g, w, h) => UI.uiConfirm[2](g, w, h, d)), stand: 'pole' });
    small.group.position.set(-24, ground, 2);
    small.group.rotation.y = 1.2;
    scene.add(small.group);
    const big = tablet({ w: 34, h: 21.3, tex: canvasTex(...UI.uiMonitor.slice(0, 2), (g, w, h) => UI.uiMonitor[2](g, w, h, d)), stand: 'easel' });
    big.group.position.set(22, ground, -17);
    big.group.rotation.y = 0.58;
    scene.add(big.group);
    const h = hub();
    h.group.position.set(21, ground, 8);
    h.group.rotation.y = 0.5;
    scene.add(h.group);
    const anchors = {
      ...toWorld(hb.group, { headband: hb.anchors.crown, unit: hb.anchors.unit, arch: hb.anchors.cor }),
      ...toWorld(h.group, { hub: h.anchors.button, hubBody: h.anchors.body }),
      ...toWorld(big.group, { monitor: big.anchors.screen }),
      ...toWorld(small.group, { userScreen: small.anchors.screen }),
    };
    return { scene, anchors, ground, view: { dir: V(1, 0.62, 1.05), fov: 24 } };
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
  renderer.shadowMap.type = THREE.VSMShadowMap;
  document.body.appendChild(renderer.domElement);
  const pmrem = new THREE.PMREMGenerator(renderer);
  envTex = pmrem.fromScene(new RoomEnvironment(), 0.04).texture;
}

export async function renderScene(name, width, data = {}) {
  await document.fonts.ready;
  if (UI[name]) {
    const [w, h, draw] = UI[name];
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    draw(c.getContext('2d'), w, h, data);
    return { url: c.toDataURL('image/png'), w, h, anchors: {} };
  }
  setup();
  const { scene, anchors, ground, view = {} } = BUILDERS[name](data);
  scene.environment = envTex;
  scene.environmentIntensity = 1.0;
  scene.add(new THREE.HemisphereLight(0xffffff, 0xaab4c0, 0.3));
  const key = new THREE.DirectionalLight(0xffffff, 1.6);
  key.position.set(-16, 34, 20);
  scene.add(key);
  const rim = new THREE.DirectionalLight(0xdfeaff, 0.7);
  rim.position.set(24, 10, -22);
  scene.add(rim);
  if (ground !== undefined) {
    key.castShadow = true;
    key.shadow.mapSize.set(4096, 4096);
    Object.assign(key.shadow.camera, { left: -60, right: 60, top: 60, bottom: -60, near: 1, far: 160 });
    key.shadow.radius = 14;
    key.shadow.blurSamples = 24;
    key.shadow.bias = -0.0004;
    const plane = new THREE.Mesh(new THREE.PlaneGeometry(400, 400), new THREE.ShadowMaterial({ opacity: 0.2 }));
    plane.rotation.x = -Math.PI / 2;
    plane.position.y = ground;
    plane.receiveShadow = true;
    plane.userData.noFrame = true;
    scene.add(plane);
  }
  scene.updateMatrixWorld(true);
  const dir = (view.dir || V(1, 0.82, 1)).clone().normalize();

  // 取景：先求物体包围球，再按投影范围裁出画面（正交或透视）
  const box = new THREE.Box3();
  scene.traverse((o) => { if ((o.isMesh || o.isLine) && !o.userData.noFrame) box.expandByObject(o); });
  const sph = box.getBoundingSphere(new THREE.Sphere());
  let cam;
  if (view.fov) {
    const dist = sph.radius / Math.sin(THREE.MathUtils.degToRad(view.fov / 2));
    cam = new THREE.PerspectiveCamera(view.fov, 1, dist * 0.1, dist * 4);
  } else {
    cam = new THREE.OrthographicCamera(-sph.radius, sph.radius, sph.radius, -sph.radius, 0.1, sph.radius * 8);
  }
  cam.position.copy(sph.center).addScaledVector(dir, view.fov ? sph.radius / Math.sin(THREE.MathUtils.degToRad(view.fov / 2)) : sph.radius * 3);
  cam.up.copy(UP);
  cam.lookAt(sph.center);
  cam.updateMatrixWorld(true);
  cam.updateProjectionMatrix();
  let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity;
  const v = new THREE.Vector3();
  scene.traverse((o) => {
    if (!(o.isMesh || o.isLine) || o.userData.noFrame) return;
    const pos = o.geometry.attributes.position;
    for (let i = 0; i < pos.count; i++) {
      v.fromBufferAttribute(pos, i).applyMatrix4(o.matrixWorld).project(cam);
      x0 = Math.min(x0, v.x); x1 = Math.max(x1, v.x); y0 = Math.min(y0, v.y); y1 = Math.max(y1, v.y);
    }
  });
  const pad = (view.pad ?? 0.025) * Math.max(x1 - x0, y1 - y0);
  x0 -= pad; x1 += pad; y0 -= pad; y1 += pad;
  const out = {};
  for (const [k, p] of Object.entries(anchors)) {
    const q = p.clone().project(cam);
    out[k] = [+((q.x - x0) / (x1 - x0)).toFixed(4), +((y1 - q.y) / (y1 - y0)).toFixed(4)];
  }
  const W = width, H = Math.round((width * (y1 - y0)) / (x1 - x0));
  const full = (2 * W) / (x1 - x0);
  cam.setViewOffset(full, full, ((x0 + 1) / 2) * full, ((1 - y1) / 2) * full, W, H);
  renderer.setSize(W, H);
  renderer.render(scene, cam);
  return { url: renderer.domElement.toDataURL('image/png'), w: W, h: H, anchors: out };
}

// 供 devices.mjs（产品图第二版）复用
export { V, UP, FONT, phys, lit, MAT, add, orientY, rbox, rrShape, slab, rr, sweep, frames, tube, canvasTex, rng, pod, bust, drawMonitor, drawUser };

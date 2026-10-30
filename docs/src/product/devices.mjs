// 产品图（第二版）：采集电极帽（碳纤维帽壳 + 陶瓷外骨架，放大器集成在后部核心模块）、推车式总控系统
// （解码主机 + 按键 + 一体屏）、移动支架上的平板（给使用者看），在影棚里渲染：地面反射、柔和阴影、灯光辉光。
// 由 render-images.js 调用；共用的材质、头模和屏幕界面在 kit.mjs。单位为厘米，y 轴向上。每个场景返回 { scene, anchors, view }。
import * as THREE from 'three';
import { Reflector } from 'three/addons/objects/Reflector.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';
import { EffectComposer } from 'three/addons/postprocessing/EffectComposer.js';
import { RenderPass } from 'three/addons/postprocessing/RenderPass.js';
import { UnrealBloomPass } from 'three/addons/postprocessing/UnrealBloomPass.js';
import { OutputPass } from 'three/addons/postprocessing/OutputPass.js';
import { V, UP, FONT, phys, MAT, add, orientY, rbox, slab, rr, canvasTex, drawMonitor, drawUser } from './kit.mjs';

// ───────── 发光材质：有辉光时把亮度调高，让辉光只出现在灯上 ─────────
const glowMats = [];
function light(hex, opacity = 1) {
  const m = new THREE.MeshBasicMaterial({ color: hex, toneMapped: false, side: THREE.DoubleSide, transparent: opacity < 1, opacity, depthWrite: opacity >= 1 });
  m.userData.base = m.color.clone();
  glowMats.push(m);
  return m;
}
function setGain(k) {
  for (const m of glowMats) m.color.copy(m.userData.base).multiplyScalar(m.transparent ? 1 : k);
}

function carbonTex() {
  const t = canvasTex(256, 256, (g, w, h) => {
    g.fillStyle = '#16191d'; g.fillRect(0, 0, w, h);
    const s = 16;
    for (let y = 0; y < h; y += s) {
      for (let x = 0; x < w; x += s) {
        const k = (x / s + y / s) % 4 < 2; // 斜纹
        const grd = k ? g.createLinearGradient(x, y, x + s, y) : g.createLinearGradient(x, y, x, y + s);
        grd.addColorStop(0, k ? '#262a30' : '#1f2328'); grd.addColorStop(0.5, k ? '#3b4148' : '#2b3036'); grd.addColorStop(1, k ? '#262a30' : '#1f2328');
        g.fillStyle = grd; g.fillRect(x + 1, y + 1, s - 2, s - 2);
      }
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  return t;
}
const D = {
  shell: MAT.shell,
  matte: MAT.matte,
  liner: MAT.liner,
  glass: MAT.glass,
  alu: MAT.alu,
  aluDark: MAT.aluDark,
  ti: phys(0xc4c9cf, { metalness: 1, roughness: 0.26 }),
  carbon: phys(0xffffff, { map: carbonTex(), roughness: 0.32, metalness: 0.25, clearcoat: 1, clearcoatRoughness: 0.06 }),
  white: phys(0xf1f3f5, { roughness: 0.3, clearcoat: 0.8, clearcoatRoughness: 0.12 }),
  whiteMatte: phys(0xe9ecef, { roughness: 0.55 }),
  panel: phys(0x14171b, { roughness: 0.18, metalness: 0.1, clearcoat: 1, clearcoatRoughness: 0.04 }),
  rubber: phys(0x16181b, { roughness: 0.85 }),
  slot: phys(0x0a0c0e, { roughness: 0.7 }),
  cyan: light(0x4ddcff),
  glow: light(0x4ddcff, 0.16),
  green: light(0x3be6a0),
  greenGlow: light(0x3be6a0, 0.25),
  amber: light(0xf2b84b),
};

// 带贴图坐标的扫掠体（u 沿路径长度，v 沿截面）
function sweepUV({ P, N, B }, profile, closed, uScale = 0.5) {
  const n = P.length, m = profile.length, pos = [], uv = [], idx = [];
  let len = 0;
  for (let i = 0; i < n; i++) {
    if (i) len += P[i].distanceTo(P[i - 1]);
    profile.forEach(([a, b], j) => {
      pos.push(P[i].x + N[i].x * a + B[i].x * b, P[i].y + N[i].y * a + B[i].y * b, P[i].z + N[i].z * a + B[i].z * b);
      uv.push(len * uScale, j / (m - 1));
    });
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
  g.setAttribute('uv', new THREE.Float32BufferAttribute(uv, 2));
  g.setIndex(idx);
  g.computeVertexNormals();
  return g;
}
// 按三个方向摆放物体：x 轴沿 bx，y 轴沿 by（会与 bx 正交化）
function placeBasis(o, p, bx, by) {
  const x = bx.clone().normalize();
  const y = by.clone().addScaledVector(x, -by.dot(x)).normalize();
  const z = new THREE.Vector3().crossVectors(x, y);
  o.quaternion.setFromRotationMatrix(new THREE.Matrix4().makeBasis(x, y, z));
  o.position.copy(p);
  return o;
}
function label(text, { w = 256, h = 128, size = 64, color = '#ffffff', weight = 700 } = {}) {
  return canvasTex(w, h, (g) => {
    g.clearRect(0, 0, w, h);
    g.fillStyle = color; g.font = `${weight} ${size}px ${FONT}`;
    g.textAlign = 'center'; g.textBaseline = 'middle';
    g.fillText(text, w / 2, h / 2 + 4);
  });
}

// ───────── 头模：用有符号距离函数拼出颅顶、面部、下颌、鼻、颈，再把球面网格的顶点沿射线推到表面上 ─────────
const HC = V(0, -2.5, 0); // 射线起点（头内）
function sdEll(x, y, z, cx, cy, cz, rx, ry, rz) {
  const a = (x - cx) / rx, b = (y - cy) / ry, c = (z - cz) / rz;
  const k0 = Math.sqrt(a * a + b * b + c * c);
  const k1 = Math.sqrt((a / rx) ** 2 + (b / ry) ** 2 + (c / rz) ** 2);
  return (k0 * (k0 - 1)) / Math.max(k1, 1e-6);
}
function sdCapsule(x, y, z, ay, by, cz, r) { // 竖直胶囊体（x = 0）
  const h = Math.min(Math.max((y - ay) / (by - ay), 0), 1);
  return Math.sqrt(x * x + (y - ay - (by - ay) * h) ** 2 + (z - cz) ** 2) - r;
}
function sdSeg(x, y, z, ax, ay, az, bx, by, bz, r) { // 线段胶囊体
  const px = x - ax, py = y - ay, pz = z - az, dx = bx - ax, dy = by - ay, dz = bz - az;
  const h = Math.min(Math.max((px * dx + py * dy + pz * dz) / (dx * dx + dy * dy + dz * dz), 0), 1);
  return Math.sqrt((px - dx * h) ** 2 + (py - dy * h) ** 2 + (pz - dz * h) ** 2) - r;
}
const smin = (a, b, k) => { const h = Math.max(k - Math.abs(a - b), 0) / k; return Math.min(a, b) - h * h * k * 0.25; };
const smax = (a, b, k) => -smin(-a, -b, k);
function headSdf(x, y, z) {
  let d = sdEll(x, y, z, 0, 1.6, -0.9, 7.4, 9.1, 9.7); // 颅顶
  d = smin(d, sdEll(x, y, z, 0, -3.4, 2.0, 5.9, 7.6, 7.0), 3.4); // 面部
  d = smin(d, sdEll(x, y, z, 0, -9.0, 4.0, 4.2, 3.3, 4.2), 2.8); // 下颌
  d = smin(d, sdEll(x, y, z, 4.3, -2.4, 5.2, 2.2, 1.7, 2.2), 2.2); // 颧骨
  d = smin(d, sdEll(x, y, z, -4.3, -2.4, 5.2, 2.2, 1.7, 2.2), 2.2);
  d = smin(d, sdEll(x, y, z, 0, 0.5, 6.7, 5.4, 1.4, 2.2), 2.2); // 眉弓
  d = smin(d, sdSeg(x, y, z, 0, -1.0, 8.6, 0, -4.4, 10.0, 0.85), 1.4); // 鼻梁到鼻尖
  d = smin(d, sdEll(x, y, z, 0, -4.9, 9.3, 1.5, 0.75, 1.0), 1.0); // 鼻翼
  d = smin(d, sdEll(x, y, z, 0, -6.9, 7.9, 2.1, 0.75, 0.9), 1.0); // 唇
  d = smax(d, -sdEll(x, y, z, 2.8, -1.2, 8.2, 1.8, 1.1, 1.3), 1.8); // 眼窝
  d = smax(d, -sdEll(x, y, z, -2.8, -1.2, 8.2, 1.8, 1.1, 1.3), 1.8);
  d = smin(d, sdCapsule(x, y, z, -7, -24, -1.2, 4.5), 3.4); // 颈
  return smax(d, -(y + 17), 0.6); // 颈部平切
}
// 从 HC 沿方向 d 射向头模，返回表面点
function headHit(d) {
  const f = (t) => headSdf(HC.x + d.x * t, HC.y + d.y * t, HC.z + d.z * t);
  let t = 34, prev = t, s = f(t);
  for (let i = 0; i < 500 && s > 0.002; i++) { prev = t; t -= Math.max(s * 0.8, 0.003); s = f(t); }
  if (s < 0) {
    let a = t, b = prev;
    for (let i = 0; i < 24; i++) { const m = (a + b) / 2; if (f(m) < 0) a = m; else b = m; }
    t = (a + b) / 2;
  }
  return V(HC.x + d.x * t, HC.y + d.y * t, HC.z + d.z * t);
}
function headNormal(p) {
  const e = 0.01;
  return V(headSdf(p.x + e, p.y, p.z) - headSdf(p.x - e, p.y, p.z), headSdf(p.x, p.y + e, p.z) - headSdf(p.x, p.y - e, p.z), headSdf(p.x, p.y, p.z + e) - headSdf(p.x, p.y, p.z - e)).normalize();
}
function headMesh(mat) {
  const geo = new THREE.SphereGeometry(1, 240, 180);
  const pos = geo.attributes.position, nrm = geo.attributes.normal, v = new THREE.Vector3();
  for (let i = 0; i < pos.count; i++) {
    v.fromBufferAttribute(pos, i).normalize();
    const p = headHit(v), n = headNormal(p);
    pos.setXYZ(i, p.x, p.y, p.z);
    nrm.setXYZ(i, n.x, n.y, n.z);
  }
  const m = new THREE.Mesh(geo, mat);
  m.castShadow = m.receiveShadow = true;
  return m;
}
// 带肩部的人台（展示用）；头模面朝 +z
function mannequin(mat = C.mannequin) {
  const g = new THREE.Group();
  g.add(headMesh(mat));
  const pts = [[3.0, -15.5], [4.2, -16.6], [6.2, -17.5], [8.7, -18.3], [10.6, -19.5], [11.8, -21.1], [12.3, -22.9], [12.2, -25.4], [11.6, -28.4], [10.6, -31.4], [10.2, -32.8]];
  const prof = new THREE.SplineCurve(pts.map(([r, y]) => new THREE.Vector2(r, y))).getPoints(120);
  prof.push(new THREE.Vector2(0, -32.8));
  const sh = add(g, new THREE.LatheGeometry(prof, 160), mat, [0, 0, -0.9]);
  sh.scale.set(1.55, 1, 0.85);
  sh.receiveShadow = true;
  sh.userData.shoulder = true;
  return g;
}

// ───────── 采集电极帽 ─────────
// 贴合头型的碳纤维帽壳；白色陶瓷外骨架（香槟金包边）把 19 个电极连成网，主干嵌青色导光条；
// 电极为带发光透镜的叠层圆舱（内侧弹簧多针干电极）；两侧耳部模块（拉丝金属面 + 光环），
// 前额透明状态窗，后部核心模块（放大器、模数转换、无线、电池），下颌固定带；电极之间走金色细线
const dirOf = (el, az) => V(Math.cos(el) * Math.sin(az), Math.sin(el), Math.cos(el) * Math.cos(az));
function surf(d, off) {
  const P = headHit(d.clone().normalize()), n = headNormal(P);
  return { p: P.clone().addScaledVector(n, off), n };
}
// 帽沿高度：前额高、耳上略低、后颈最低（余弦级数，左右对称）
const rimY = (az) => -1.3 + 5.225 * Math.cos(az) - 0.8 * Math.cos(2 * az) + 0.275 * Math.cos(3 * az);
const elRimCache = new Map();
function elRim(az) {
  const key = az.toFixed(5);
  if (elRimCache.has(key)) return elRimCache.get(key);
  let a = -1.1, b = 1.3;
  for (let i = 0; i < 26; i++) { const m = (a + b) / 2; if (headHit(dirOf(m, az)).y < rimY(az)) a = m; else b = m; }
  elRimCache.set(key, (a + b) / 2);
  return (a + b) / 2;
}
const OFF = 0.55; // 帽壳外表面离头皮的距离

function brushedTex() {
  return canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#9aa1a8'; g.fillRect(0, 0, w, h);
    for (let r = 2; r < 256; r += 1.2) {
      const v = 140 + Math.floor(Math.random() * 80);
      g.strokeStyle = `rgba(${v},${v + 4},${v + 8},0.55)`; g.lineWidth = 1;
      g.beginPath(); g.arc(256, 256, r, 0, Math.PI * 2); g.stroke();
    }
  });
}
const C = {
  ceramic: phys(0xf5f3ef, { roughness: 0.2, clearcoat: 1, clearcoatRoughness: 0.06, sheen: 0.3, sheenColor: 0xffffff }),
  gold: phys(0xdcb67c, { metalness: 1, roughness: 0.2 }),
  chrome: phys(0xe8ebee, { metalness: 1, roughness: 0.1 }),
  lens: phys(0xffffff, { roughness: 0.02, clearcoat: 1, transparent: true, opacity: 0.28 }),
  lensGlow: light(0xd8f2ff),
  lensHalo: light(0x8fd8ff, 0.35),
  smoke: phys(0x0d1724, { roughness: 0.04, clearcoat: 1, transparent: true, opacity: 0.42 }),
  brushed: phys(0xffffff, { map: brushedTex(), metalness: 1, roughness: 0.32 }),
  strap: phys(0x202429, { roughness: 0.8, sheen: 0.6, sheenColor: 0x50565e }),
  headGrey: phys(0xdde1e6, { roughness: 0.6 }),
  mannequin: phys(0xe1e4e8, { roughness: 0.5, clearcoat: 0.25, clearcoatRoughness: 0.4 }),
};

// 沿头面的带状扫掠：dirs 为方向序列，layers 为 [截面, 材质]
function ribbon(g, dirs, off, layers, closed = false) {
  const f = { P: [], N: [], B: [] };
  dirs.forEach((d) => { const s = surf(d, off); f.P.push(s.p); f.N.push(s.n); });
  const n = f.P.length;
  for (let i = 0; i < n; i++) {
    const a = f.P[closed ? (i - 1 + n) % n : Math.max(i - 1, 0)], b = f.P[closed ? (i + 1) % n : Math.min(i + 1, n - 1)];
    const T = b.clone().sub(a).normalize();
    f.B.push(new THREE.Vector3().crossVectors(T, f.N[i]).normalize());
  }
  layers.forEach(([prof, mat]) => add(g, sweepUV(f, prof, closed), mat));
  return f;
}
// 两个方向之间的弧线（带一点侧弯，显得有机）
function arc(d1, d2, n, bend = 0) {
  const ax = new THREE.Vector3().crossVectors(d1, d2).normalize();
  const out = [];
  for (let i = 0; i <= n; i++) {
    const t = i / n;
    out.push(d1.clone().multiplyScalar(1 - t).addScaledVector(d2, t).normalize().addScaledVector(ax, bend * Math.sin(Math.PI * t)).normalize());
  }
  return out;
}
const STRUT = [[rr(0.34, 1.0, 0.15, 0.17, 0), C.ceramic], [rr(0.12, 0.07, 0.03, 0.3, -0.5), C.gold], [rr(0.12, 0.07, 0.03, 0.3, 0.5), C.gold]];
const INLAY = [[rr(0.04, 0.14, 0.02, 0.345, 0), D.cyan], [rr(0.05, 0.42, 0.025, 0.36, 0), D.glow]];

// 电极舱：陶瓷底座、金圈、镀铬筒、透镜（内有发光芯）；+y 朝外
function lensPod(g, p, n, s = 1) {
  const o = new THREE.Group();
  o.position.copy(p);
  orientY(o, n);
  o.scale.setScalar(s);
  g.add(o);
  const prof = [[0, 0], [1.05, 0], [1.12, 0.08], [1.12, 0.36], [1.03, 0.46], [0.9, 0.49], [0, 0.49]].map(([x, y]) => new THREE.Vector2(x, y));
  add(o, new THREE.LatheGeometry(prof, 64), C.ceramic);
  add(o, new THREE.TorusGeometry(0.97, 0.05, 12, 64), C.gold, [0, 0.47, 0], [Math.PI / 2, 0, 0]);
  add(o, new THREE.CylinderGeometry(0.74, 0.8, 0.42, 64), C.chrome, [0, 0.69, 0]);
  add(o, new THREE.CylinderGeometry(0.82, 0.82, 0.07, 64), C.gold, [0, 0.92, 0]);
  add(o, new THREE.CircleGeometry(0.42, 48), C.lensGlow, [0, 0.965, 0], [-Math.PI / 2, 0, 0]);
  add(o, new THREE.RingGeometry(0.44, 0.66, 48), C.lensHalo, [0, 0.96, 0], [-Math.PI / 2, 0, 0]);
  const dome = add(o, new THREE.SphereGeometry(0.66, 48, 16, 0, Math.PI * 2, 0, Math.PI / 2), C.lens, [0, 0.955, 0]);
  dome.scale.y = 0.48;
  dome.castShadow = false;
  return o;
}

function earModule(g, side) {
  const d = new THREE.Vector3(side * 7.6, 0.5, -0.5).normalize();
  const s = surf(d, 0.3);
  const o = new THREE.Group();
  placeBasis(o, s.p, V(0, 0, side), s.n); // 局部 x 朝前（对右侧为后），y 朝外，z 朝上
  g.add(o);
  const prof = [[0, 0], [2.75, 0], [2.9, 0.15], [2.9, 0.78], [2.66, 1.02], [2.36, 1.08], [0, 1.08]].map(([x, y]) => new THREE.Vector2(x, y));
  add(o, new THREE.LatheGeometry(prof, 96), C.ceramic);
  add(o, new THREE.TorusGeometry(2.4, 0.1, 14, 96), C.gold, [0, 1.06, 0], [Math.PI / 2, 0, 0]);
  add(o, new THREE.CylinderGeometry(2.28, 2.28, 0.1, 96), C.brushed, [0, 1.08, 0]);
  add(o, new THREE.TorusGeometry(1.7, 0.06, 12, 96), D.cyan, [0, 1.15, 0], [Math.PI / 2, 0, 0]);
  add(o, new THREE.TorusGeometry(1.7, 0.22, 12, 96), D.glow, [0, 1.15, 0], [Math.PI / 2, 0, 0]);
  add(o, new THREE.CylinderGeometry(0.62, 0.66, 0.22, 48), C.chrome, [0, 1.22, 0]);
  add(o, new THREE.CylinderGeometry(0.16, 0.16, 0.03, 24), D.cyan, [0, 1.345, 0]);
  // 上方连接帽沿的陶瓷支架，侧面三道指示灯
  add(o, rbox(1.5, 0.75, 3.2, 0.3, 3), C.ceramic, [0, 0.55, 3.2]);
  [0, 1, 2].forEach((k) => add(o, rbox(0.7, 0.06, 0.12, 0.03, 2), D.cyan, [0, 0.94, 2.4 + k * 0.32]));
  g.updateMatrixWorld(true);
  return { o, face: o.localToWorld(V(0.9, 1.2, -0.9)), ring: o.localToWorld(V(-1.2, 1.16, 1.2)), low: o.localToWorld(V(0, 0.5, -2.6)) };
}

function foreheadWindow(g) {
  const d = dirOf(elRim(0) + 0.2, 0);
  const s = surf(d, OFF + 0.05);
  const o = new THREE.Group();
  placeBasis(o, s.p, V(1, 0, 0), s.n);
  g.add(o);
  add(o, slab(3.0, 2.0, 0.22, 0.45, 0.08), C.ceramic);
  add(o, slab(2.7, 1.7, 0.08, 0.35, 0.03), C.gold, [0, 0.2, 0]);
  add(o, rbox(2.3, 0.06, 1.3, 0.08, 2), MAT.pcb, [0, 0.32, 0]);
  [[-0.65, 0.1, 0.55], [0.2, -0.2, 0.42], [0.75, 0.25, 0.3]].forEach(([x, z, w]) => add(o, rbox(w, 0.1, w, 0.03, 2), MAT.chip, [x, 0.4, z]));
  for (let k = 0; k < 6; k++) add(o, rbox(0.12, 0.05, 0.38, 0.02, 2), k < 5 ? D.cyan : D.slot, [-0.9 + k * 0.26, 0.38, -0.42]);
  add(o, slab(2.6, 1.6, 0.42, 0.32, 0.14, 6), C.smoke, [0, 0.24, 0]);
  g.updateMatrixWorld(true);
  return o.localToWorld(V(-0.6, 0.6, 0.2));
}

function coreModule(g) {
  const d = dirOf(elRim(Math.PI) + 0.12, Math.PI);
  const s = surf(d, OFF + 0.85);
  const o = new THREE.Group();
  placeBasis(o, s.p, V(-1, 0, 0), s.n); // x 横向，y 朝外，z 朝上
  g.add(o);
  add(o, slab(7.4, 5.0, 1.0, 2.0, 0.45, 12), C.ceramic, [0, -0.9, 0]);
  add(o, slab(7.5, 5.1, 0.12, 2.05, 0.04, 3), C.gold, [0, 0.06, 0]);
  add(o, slab(7.2, 4.8, 0.55, 1.9, 0.25, 10), C.ceramic, [0, 0.12, 0]);
  add(o, slab(5.2, 2.6, 0.1, 1.0, 0.03, 3), D.glow, [0, 0.62, 0.55]);
  add(o, slab(4.9, 2.3, 0.12, 0.9, 0.04, 3), D.cyan, [0, 0.62, 0.55]);
  add(o, slab(4.6, 2.0, 0.16, 0.8, 0.06, 3), D.panel, [0, 0.62, 0.55]);
  for (let k = 0; k < 11; k++) add(o, rbox(0.14, 0.28, 1.5, 0.05, 2), C.chrome, [-1.75 + k * 0.35, 0.86, 0.55]);
  // 调节旋钮（下部）
  add(o, new THREE.CylinderGeometry(0.85, 0.9, 0.5, 48), C.chrome, [0, 0.9, -1.5]);
  for (let k = 0; k < 28; k++) {
    const a = (k / 28) * Math.PI * 2;
    add(o, new THREE.BoxGeometry(0.06, 0.4, 0.12), D.aluDark, [0.87 * Math.cos(a), 0.9, -1.5 + 0.87 * Math.sin(a)], [0, -a, 0]);
  }
  add(o, new THREE.CylinderGeometry(0.12, 0.12, 0.03, 16), D.cyan, [0.45, 1.16, -1.5]);
  [0, 1, 2, 3].forEach((k) => add(o, new THREE.CylinderGeometry(0.07, 0.07, 0.03, 16), k < 3 ? D.cyan : D.slot, [2.0 + k * 0.3, 0.68, -1.6]));
  g.updateMatrixWorld(true);
  return { panel: o.localToWorld(V(-1.2, 0.86, 0.9)), knob: o.localToWorld(V(0, 1.15, -1.5)), leds: o.localToWorld(V(2.3, 0.7, -1.6)), body: o.localToWorld(V(3.6, 0.2, -0.8)) };
}

function headband() {
  const g = new THREE.Group();
  const A = {};
  // 帽壳：外表面碳纤维，内表面软衬，帽沿封边
  const NA = 240, NR = 90;
  const outer = [], inner = [], uv = [];
  for (let i = 0; i <= NA; i++) {
    const az = -Math.PI + (2 * Math.PI * i) / NA, e0 = elRim(az);
    for (let k = 0; k <= NR; k++) {
      const el = e0 + (Math.PI / 2 - e0) * (k / NR);
      const P = headHit(dirOf(el, az)), n = headNormal(P);
      outer.push(P.clone().addScaledVector(n, OFF));
      inner.push(P.clone().addScaledVector(n, OFF - 0.3));
      uv.push((i / NA) * 14, (k / NR) * 5);
    }
  }
  const grid = (pts, flip) => {
    const geo = new THREE.BufferGeometry(), idx = [];
    geo.setAttribute('position', new THREE.Float32BufferAttribute(pts.flatMap((p) => [p.x, p.y, p.z]), 3));
    geo.setAttribute('uv', new THREE.Float32BufferAttribute(uv, 2));
    for (let i = 0; i < NA; i++) {
      for (let k = 0; k < NR; k++) {
        const a = i * (NR + 1) + k, b = (i + 1) * (NR + 1) + k;
        flip ? idx.push(a, a + 1, b, b, a + 1, b + 1) : idx.push(a, b, a + 1, b, b + 1, a + 1);
      }
    }
    geo.setIndex(idx);
    geo.computeVertexNormals();
    return geo;
  };
  add(g, grid(outer, false), D.carbon);
  add(g, grid(inner, true), D.liner);

  // 电极位置：外圈（帽沿上方）10 个，其余由相邻电极的方向取中点
  const ring = (deg) => {
    const az = (deg * Math.PI) / 180;
    const back = Math.max(0, -Math.cos(az)) ** 3;
    return dirOf(elRim(az) + 0.17 + 0.1 * Math.abs(Math.sin(az)) + 0.35 * back, az);
  };
  const mid = (a, b) => a.clone().add(b).normalize();
  const E = { Cz: V(0, 1, 0) };
  [['Fp1', 18], ['Fp2', -18], ['F7', 54], ['F8', -54], ['T3', 90], ['T4', -90], ['T5', 126], ['T6', -126], ['O1', 162], ['O2', -162]].forEach(([k, a]) => { E[k] = ring(a); });
  const Fpz = ring(0), Oz = ring(180);
  E.Fz = mid(E.Cz, Fpz); E.Pz = mid(E.Cz, Oz); E.C3 = mid(E.Cz, E.T3); E.C4 = mid(E.Cz, E.T4);
  E.F3 = mid(E.Fz, E.F7); E.F4 = mid(E.Fz, E.F8); E.P3 = mid(E.Pz, E.T5); E.P4 = mid(E.Pz, E.T6);
  E.F3 = mid(E.F3, E.C3).add(E.F3).normalize(); E.F4 = mid(E.F4, E.C4).add(E.F4).normalize();
  E.P3 = mid(E.P3, E.C3).add(E.P3).normalize(); E.P4 = mid(E.P4, E.C4).add(E.P4).normalize();

  // 外骨架：主干（中线与冠状线）嵌导光条，其余为陶瓷网
  const MAIN = ['Cz-Fz', 'Cz-Pz', 'Cz-C3', 'Cz-C4', 'C3-T3', 'C4-T4', 'Fz-Fp1', 'Fz-Fp2', 'Pz-O1', 'Pz-O2'];
  const NET = ['Fz-F3', 'Fz-F4', 'F3-Fp1', 'F4-Fp2', 'F3-F7', 'F4-F8', 'F3-C3', 'F4-C4', 'C3-P3', 'C4-P4', 'P3-Pz', 'P4-Pz',
    'P3-T5', 'P4-T6', 'P3-O1', 'P4-O2', 'Fp1-Fp2', 'Fp1-F7', 'Fp2-F8', 'F7-T3', 'F8-T4', 'T3-T5', 'T4-T6', 'T5-O1', 'T6-O2', 'O1-O2'];
  const paths = {};
  [...MAIN, ...NET].forEach((e, i) => {
    const [a, b] = e.split('-');
    const isMain = MAIN.includes(e);
    const dirs = arc(E[a], E[b], 48, isMain ? 0 : (i % 2 ? 0.035 : -0.035));
    paths[e] = ribbon(g, dirs, OFF, isMain ? [...STRUT, ...INLAY] : STRUT);
  });
  // 金色细线：沿每段网格支架的一侧蜿蜒，像电路走线
  NET.forEach((e, i) => {
    const f = paths[e], side = i % 2 ? 1 : -1, n = f.P.length, pts = [];
    for (let j = Math.round(n * 0.14); j <= Math.round(n * 0.86); j++) {
      const t = j / (n - 1);
      const q = f.P[j].clone().addScaledVector(f.B[j], side * (1.1 + 0.14 * Math.sin(t * Math.PI * 2)));
      pts.push(surf(q.sub(HC), OFF + 0.04).p);
    }
    add(g, new THREE.TubeGeometry(new THREE.CatmullRomCurve3(pts), 96, 0.055, 8, false), C.gold);
    [pts[0], pts[pts.length - 1]].forEach((p) => add(g, new THREE.SphereGeometry(0.1, 12, 8), C.gold, [p.x, p.y, p.z]));
    if (e === 'C4-P4') A.wire = pts[Math.floor(pts.length / 2)];
  });
  // 帽沿：一圈陶瓷封边（金边、导光条）
  const rimDirs = [];
  for (let i = 0; i < 240; i++) { const az = -Math.PI + (2 * Math.PI * i) / 240; rimDirs.push(dirOf(elRim(az) + 0.04, az)); }
  ribbon(g, rimDirs, OFF, [[rr(0.4, 1.3, 0.18, 0.15, 0), C.ceramic], [rr(0.12, 0.07, 0.03, 0.32, -0.66), C.gold], [rr(0.12, 0.07, 0.03, 0.32, 0.66), C.gold], INLAY[0]], true);

  // 电极舱
  const pods = {};
  Object.entries(E).forEach(([k, d]) => {
    const s = surf(d, OFF + 0.24);
    pods[k] = lensPod(g, s.p, s.n, k === 'Cz' ? 1.45 : 1);
  });
  // 头顶：中心舱外加一圈导光环
  const cz = surf(E.Cz, OFF + 0.26);
  const halo = new THREE.Group(); halo.position.copy(cz.p); orientY(halo, cz.n); g.add(halo);
  add(halo, new THREE.TorusGeometry(2.05, 0.06, 12, 96), D.cyan, [0, 0.12, 0], [Math.PI / 2, 0, 0]);
  add(halo, new THREE.TorusGeometry(2.05, 0.22, 12, 96), D.glow, [0, 0.12, 0], [Math.PI / 2, 0, 0]);
  add(halo, new THREE.TorusGeometry(2.3, 0.07, 12, 96), C.gold, [0, 0.1, 0], [Math.PI / 2, 0, 0]);

  // 耳部模块、前额状态窗、后部核心模块
  const ears = [1, -1].map((s) => earModule(g, s));
  const fh = foreheadWindow(g);
  const core = coreModule(g);
  // 下颌固定带：从两侧耳部模块下方绕过下巴
  const strapPts = [V(7.0, -5.8, 1.2), V(6.3, -8.4, 3.0), V(4.6, -10.9, 4.4), V(2.2, -12.5, 4.9), V(0, -12.9, 4.9)];
  const strap = [...strapPts, ...strapPts.slice(0, -1).reverse().map((p) => V(-p.x, p.y, p.z))].map((p) => p.sub(HC).normalize());
  const smooth = new THREE.CatmullRomCurve3(strap.map((d) => d.clone())).getPoints(80).map((d) => d.normalize());
  ribbon(g, smooth, 0.22, [[rr(0.24, 1.05, 0.11, 0.12, 0), C.strap], [rr(0.06, 0.05, 0.02, 0.25, -0.46), C.gold], [rr(0.06, 0.05, 0.02, 0.25, 0.46), C.gold]]);
  [1, -1].forEach((s) => {
    const q = surf(V(s * 7.0, -5.8, 1.2).sub(HC), 0.42);
    const o = new THREE.Group(); placeBasis(o, q.p, V(0, -1, 0.3), q.n); g.add(o);
    add(o, rbox(1.3, 0.4, 1.0, 0.18, 3), C.ceramic);
    add(o, rbox(0.8, 0.06, 0.12, 0.03, 2), C.gold, [0, 0.21, 0]);
  });

  g.updateMatrixWorld(true);
  const top = (k, h = 1.0) => pods[k].localToWorld(V(0, h, 0));
  const onPath = (e, t, up = 0.34) => { const f = paths[e], j = Math.round(t * (f.P.length - 1)); return f.P[j].clone().addScaledVector(f.N[j], up); };
  const shellAt = (d) => surf(d, OFF).p;
  Object.assign(A, {
    crown: top('Cz', 0.97), lens: top('P4'), strut: onPath('Cz-C4', 0.5), lattice: onPath('P4-T6', 0.5),
    shell: shellAt(E.Pz.clone().add(E.P4).add(E.O2).normalize()), rim: surf(dirOf(elRim(-1.2) + 0.04, -1.2), OFF + 0.4).p,
    ear: ears[1].face, earRing: ears[1].ring, forehead: fh, core: core.panel, knob: core.knob, coreLeds: core.leds,
    strap: surf(V(-5.6, -9.9, 3.9).sub(HC), 0.46).p, lightLine: onPath('Pz-O2', 0.55, 0.35),
  });
  return { group: g, anchors: A };
}

// ───────── 总控系统：推车式工作站（底部为工控机 / 解码主机，台面为按键操控区，上方为一体屏） ─────────
function caster(parent, x, z) {
  const c = new THREE.Group();
  c.position.set(x, 0, z);
  parent.add(c);
  add(c, new THREE.CylinderGeometry(4.3, 4.3, 2.6, 48), D.rubber, [0, 4.3, 0], [0, 0, Math.PI / 2]);
  add(c, new THREE.CylinderGeometry(2.0, 2.0, 2.9, 32), D.ti, [0, 4.3, 0], [0, 0, Math.PI / 2]);
  [-1, 1].forEach((s) => add(c, rbox(0.7, 6.0, 4.4, 0.3), D.shell, [s * 1.75, 6.0, -0.6]));
  add(c, new THREE.CylinderGeometry(1.2, 1.2, 1.8, 24), D.ti, [0, 9.4, -0.6]);
  return c;
}
function keycap(parent, x, z, text, y) {
  add(parent, rbox(4.4, 1.3, 4.0, 0.55, 4), D.shell, [x, y + 0.65, z]);
  add(parent, new THREE.PlaneGeometry(3.6, 1.8), new THREE.MeshBasicMaterial({ map: label(text, { size: 70 }), transparent: true }), [x, y + 1.32, z], [-Math.PI / 2, 0, 0]);
}
function workstation({ uiTex }) {
  const g = new THREE.Group();
  const A = {};
  // 脚轮与底座
  [[-24, -26], [24, -26], [-24, 26], [24, 26]].forEach(([x, z]) => caster(g, x, z));
  add(g, slab(60, 66, 6.5, 11, 1.8, 10), D.shell, [0, 10, 0]);
  add(g, slab(60.6, 66.6, 0.5, 11.2, 0.2, 4), D.ti, [0, 16.3, 0]);
  A.caster = V(24, 7, 28.5);
  // 工控机（解码主机）
  const hy = 16.8, hH = 44;
  add(g, slab(46, 40, hH, 6, 2.2, 12), D.white, [0, hy, -2]);
  add(g, rbox(38, 30, 0.7, 1.6, 4), D.panel, [0, hy + 22, 18.2]);
  add(g, rbox(24, 0.45, 0.2, 0.2, 2), D.cyan, [-3, hy + 34.5, 18.62]);
  add(g, rbox(26, 1.2, 0.1, 0.5, 2), D.glow, [-3, hy + 34.5, 18.66]);
  add(g, new THREE.CylinderGeometry(1.4, 1.4, 0.5, 40), D.ti, [14, hy + 34.5, 18.7], [Math.PI / 2, 0, 0]);
  add(g, new THREE.TorusGeometry(1.75, 0.12, 12, 48), D.cyan, [14, hy + 34.5, 18.62]);
  for (let k = 0; k < 9; k++) add(g, rbox(30, 0.55, 0.2, 0.2, 2), D.slot, [0, hy + 10 + k * 2.2, 18.62]);
  [-1, 1].forEach((s) => { for (let k = 0; k < 12; k++) add(g, rbox(0.2, 22, 0.6, 0.2, 2), D.slot, [s * 23.05, hy + 22, -14 + k * 2.2]); });
  A.host = V(-17, hy + 22, 18.6);
  A.power = V(14, hy + 34.5, 18.9);
  A.status = V(-12, hy + 34.5, 18.7);
  A.vents = V(23.1, hy + 30, 8);
  // 立柱（带光条和升降环）
  const cy0 = hy + hH, cH = 44;
  add(g, slab(20, 16, cH, 4, 1.2, 8), D.white, [0, cy0, -6]);
  add(g, rbox(21.6, 2.6, 17.6, 1.0, 3), D.ti, [0, cy0 + 3, -6]);
  add(g, rbox(0.6, 30, 0.2, 0.25, 2), D.cyan, [0, cy0 + 24, 2.06]);
  add(g, rbox(1.6, 31, 0.1, 0.6, 2), D.glow, [0, cy0 + 24, 2.12]);
  A.column = V(-10, cy0 + 22, 2);
  // 操控台面（前倾）：开始键、功能键、旋钮
  const deckY = cy0 + cH;
  const deck = new THREE.Group();
  deck.position.set(0, deckY, 2);
  deck.rotation.x = 0.16;
  g.add(deck);
  add(deck, slab(64, 42, 5.5, 6, 1.6, 10), D.white);
  add(deck, slab(56, 28, 0.35, 3, 0.1, 3), D.panel, [0, 5.4, 3]);
  const kt = 5.75;
  const prof = [[0, 0], [3.5, 0], [3.6, 0.1], [3.6, 0.9], [3.45, 1.1], [3.0, 1.18], [0, 1.12]].map(([x, y]) => new THREE.Vector2(x, y));
  add(deck, new THREE.LatheGeometry(prof, 96), D.alu, [15, kt, 4]);
  add(deck, new THREE.CircleGeometry(2.6, 48), new THREE.MeshBasicMaterial({ map: label('开始', { size: 76, color: '#2a3038' }), transparent: true }), [15, kt + 1.14, 4], [-Math.PI / 2, 0, 0]);
  add(deck, new THREE.TorusGeometry(4.1, 0.13, 14, 96), D.cyan, [15, kt + 0.05, 4], [Math.PI / 2, 0, 0]);
  add(deck, new THREE.TorusGeometry(4.1, 0.45, 14, 96), D.glow, [15, kt + 0.05, 4], [Math.PI / 2, 0, 0]);
  ['校准', '暂停', '结束', '记录'].forEach((t, i) => keycap(deck, -21 + i * 5.6, 0.5, t, kt - 0.3));
  add(deck, new THREE.CylinderGeometry(2.3, 2.4, 2.0, 48), D.ti, [2.5, kt + 0.9, 7]);
  for (let k = 0; k < 40; k++) {
    const a = (k / 40) * Math.PI * 2;
    add(deck, new THREE.BoxGeometry(0.12, 1.7, 0.3), D.aluDark, [2.5 + 2.36 * Math.cos(a), kt + 0.9, 7 + 2.36 * Math.sin(a)], [0, -a, 0]);
  }
  add(deck, new THREE.CylinderGeometry(1.7, 1.7, 0.1, 48), D.panel, [2.5, kt + 1.95, 7]);
  // 小状态屏
  add(deck, new THREE.PlaneGeometry(12, 4.2), new THREE.MeshBasicMaterial({ map: canvasTex(600, 210, (c, w, h) => {
    c.fillStyle = '#0B1320'; c.fillRect(0, 0, w, h);
    c.fillStyle = '#4DDCFF'; c.font = `700 52px ${FONT}`; c.textBaseline = 'middle'; c.fillText('第 3 / 5 次', 26, 70);
    c.fillStyle = '#9DB2C7'; c.font = `400 40px ${FONT}`; c.fillText('电极帽已连接 · 信号良好', 26, 150);
  }), toneMapped: false }), [-15, kt + 0.02, 9], [-Math.PI / 2, 0, 0]);
  // 把手
  const hp = new THREE.CurvePath();
  const pts = [V(-34.5, 2.5, -16), V(-34.5, 2.5, 18), V(-30.5, 2.5, 23), V(30.5, 2.5, 23), V(34.5, 2.5, 18), V(34.5, 2.5, -16)];
  hp.add(new THREE.LineCurve3(pts[0], pts[1]));
  hp.add(new THREE.QuadraticBezierCurve3(pts[1], V(-34.5, 2.5, 23), pts[2]));
  hp.add(new THREE.LineCurve3(pts[2], pts[3]));
  hp.add(new THREE.QuadraticBezierCurve3(pts[3], V(34.5, 2.5, 23), pts[4]));
  hp.add(new THREE.LineCurve3(pts[4], pts[5]));
  add(deck, new THREE.TubeGeometry(hp, 160, 0.9, 20, false), D.ti);
  [[-34.5, -12], [-34.5, 10], [34.5, -12], [34.5, 10]].forEach(([x, z]) => add(deck, new THREE.CylinderGeometry(0.7, 0.7, 3.0, 20), D.ti, [x - Math.sign(x) * 1.4, 2.5, z], [0, 0, Math.PI / 2]));
  deck.updateMatrixWorld(true);
  const dw = (v) => deck.localToWorld(v);
  A.start = dw(V(15, kt + 1.2, 4));
  A.keys = dw(V(-18, kt + 1.3, 0.5));
  A.knob = dw(V(2.5, kt + 1.95, 7));
  A.lcd = dw(V(-10, kt, 9));
  A.handle = dw(V(-20, 2.5, 23));
  // 一体屏（脑电实时显示与操控）：立杆 + 屏幕
  const mY = deckY + 8;
  add(g, new THREE.CylinderGeometry(1.8, 1.8, 12, 32), D.ti, [0, mY + 2, -14]);
  add(g, rbox(10, 4, 4, 1, 3), D.shell, [0, mY + 9, -14]);
  const mon = new THREE.Group();
  mon.position.set(0, mY + 26.5, -13);
  mon.rotation.x = -0.1;
  g.add(mon);
  const mw = 58, mh = 37;
  const body = add(mon, slab(mw, mh, 3.4, 1.6, 0.6, 8), D.shell);
  body.rotation.x = Math.PI / 2; body.position.z = -3.4;
  const gl = add(mon, slab(mw - 0.6, mh - 0.6, 0.06, 1.3, 0.02, 2), D.glass);
  gl.rotation.x = Math.PI / 2; gl.position.z = -0.04;
  const scr = add(mon, new THREE.PlaneGeometry(55.2, 34.5), new THREE.MeshBasicMaterial({ map: uiTex, toneMapped: false }), [0, 0.4, 0.03]);
  scr.castShadow = false;
  add(mon, rbox(16, 0.3, 0.15, 0.12, 2), D.cyan, [0, -mh / 2 + 0.55, 0.05]);
  mon.updateMatrixWorld(true);
  A.monitor = mon.localToWorld(V(-mw / 2 + 4, mh / 2 - 3, 0.1));
  A.monitorEdge = mon.localToWorld(V(mw / 2, 4, -1.7));
  // 电极帽充电支架（台面右侧）
  const cr = new THREE.Group();
  cr.position.set(37.5, deckY + 2, -10);
  g.add(cr);
  add(cr, rbox(5, 3, 7, 1, 3), D.shell, [-1.5, 0, 0]);
  add(cr, new THREE.CylinderGeometry(0.9, 1.0, 16, 24), D.ti, [0, 9, 0]);
  const cap = add(cr, new THREE.SphereGeometry(5.6, 48, 24, 0, Math.PI * 2, 0, Math.PI / 2), D.shell, [0, 17, 0]);
  cap.scale.set(0.82, 0.62, 1);
  add(cr, new THREE.TorusGeometry(4.0, 0.12, 12, 64), D.cyan, [0, 17.1, 0], [Math.PI / 2, 0, 0]);
  A.cradle = cr.localToWorld(V(3.5, 19.5, 2));
  return { group: g, anchors: A };
}

// ───────── 平板（给使用者看）与移动支架 ─────────
function tabletStand({ uiTex }) {
  const g = new THREE.Group();
  const A = {};
  for (let k = 0; k < 5; k++) {
    const a = (k / 5) * Math.PI * 2 + 0.3;
    add(g, rbox(2.2, 1.6, 24, 0.7, 3), D.shell, [Math.sin(a) * 12, 5.6, Math.cos(a) * 12], [0, a, 0]);
    const c = new THREE.Group();
    c.position.set(Math.sin(a) * 23.5, 0, Math.cos(a) * 23.5);
    g.add(c);
    add(c, new THREE.CylinderGeometry(2.4, 2.4, 1.8, 32), D.rubber, [0, 2.4, 0], [0, 0, Math.PI / 2]);
    add(c, rbox(1.2, 3.4, 2.8, 0.3, 2), D.shell, [0, 4.4, 0]);
  }
  add(g, new THREE.CylinderGeometry(5.2, 5.6, 4, 48), D.shell, [0, 6.4, 0]);
  add(g, new THREE.CylinderGeometry(1.5, 1.5, 98, 32), D.alu, [0, 57, 0]);
  add(g, new THREE.CylinderGeometry(2.4, 2.4, 4.5, 32), D.ti, [0, 62, 0]);
  add(g, new THREE.CylinderGeometry(2.5, 2.5, 0.25, 32), D.cyan, [0, 64.4, 0]);
  add(g, new THREE.SphereGeometry(2.2, 32, 24), D.shell, [0, 107, 0]);
  add(g, rbox(8, 6, 1.6, 0.6, 3), D.shell, [0, 109, 1.2]);
  const tab = new THREE.Group();
  tab.position.set(0, 110, 2.6);
  tab.rotation.x = -0.12;
  g.add(tab);
  const w = 30, h = 20.5;
  const body = add(tab, slab(w, h, 0.75, 1.6, 0.25, 6), D.aluDark);
  body.rotation.x = Math.PI / 2; body.position.z = -0.75;
  const gl = add(tab, slab(w - 0.3, h - 0.3, 0.05, 1.45, 0.02, 2), D.glass);
  gl.rotation.x = Math.PI / 2; gl.position.z = -0.03;
  const scr = add(tab, new THREE.PlaneGeometry(w - 1.6, h - 1.6), new THREE.MeshBasicMaterial({ map: uiTex, toneMapped: false }), [0, 0, 0.045]);
  scr.castShadow = false;
  tab.updateMatrixWorld(true);
  A.tablet = tab.localToWorld(V(-w / 2 + 3, h / 2 - 2.5, 0.05));
  A.stand = V(1.5, 70, 1.5);
  A.base = V(0, 6, 10);
  return { group: g, anchors: A };
}

// ───────── 场景 ─────────
const toWorld = (group, anchors) => {
  group.updateMatrixWorld(true);
  return Object.fromEntries(Object.entries(anchors).map(([k, v]) => [k, group.localToWorld(v.clone())]));
};
const UIs = (d) => ({
  monitor: canvasTex(1920, 1200, (g, w, h) => drawMonitor(g, w, h, d.life, d.prob)),
  user: canvasTex(1600, 1000, (g, w, h) => drawUser(g, w, h, d.life, d.prob, 'confirm')),
});
const BUILDERS = {
  // 电极帽戴在灰色头模上（透明底，用于标注图）：从右后侧看，耳部模块、后部核心模块、头顶网格都在画面里
  headband() {
    const scene = new THREE.Scene();
    const turn = -2.2;
    const h = headMesh(C.headGrey);
    h.rotation.y = turn;
    scene.add(h);
    const hb = headband();
    hb.group.rotation.y = turn;
    scene.add(hb.group);
    return { scene, anchors: toWorld(hb.group, hb.anchors), view: { dir: V(1, 0.3, 0.25), fov: 24 } };
  },
  // 电极帽戴在人台上（影棚），从右前侧看，露出面部
  headbandHero() {
    const scene = new THREE.Scene();
    const turn = 0.75;
    const y = 33;
    const b = mannequin();
    b.position.y = y;
    b.rotation.y = turn;
    b.traverse((o) => { if (o.userData.shoulder) o.userData.noFrame = true; }); // 肩部可以出画
    scene.add(b);
    const hb = headband();
    hb.group.position.y = y;
    hb.group.rotation.y = turn;
    scene.add(hb.group);
    // 头后的金色光环（参考图的做法），不参与取景
    const dir = V(1, 0.3, 0.55).normalize();
    const halo = new THREE.Group();
    halo.position.set(0, y + 1.5, 0).addScaledVector(dir, -16);
    halo.quaternion.setFromUnitVectors(V(0, 0, 1), dir);
    add(halo, new THREE.TorusGeometry(17, 0.09, 12, 240), light(0xffd9a8));
    add(halo, new THREE.TorusGeometry(17, 0.5, 12, 240), light(0xffc98a, 0.08));
    halo.traverse((o) => { o.userData.noFrame = true; });
    scene.add(halo);
    return { scene, anchors: toWorld(hb.group, hb.anchors), studio: true, ground: 0, bg: 0x0c1016, dark: true, view: { dir, fov: 24, pad: 0.08, ratio: 1.0 } };
  },
  // 总控系统单独（影棚）
  workstation(d) {
    const scene = new THREE.Scene();
    const ws = workstation({ uiTex: UIs(d).monitor });
    ws.group.rotation.y = -0.45;
    scene.add(ws.group);
    return { scene, anchors: toWorld(ws.group, ws.anchors), studio: true, ground: 0, view: { dir: V(1, 0.5, 1.6), fov: 26, pad: 0.05, ratio: 1.25 } };
  },
  // 用于数据流转图的缩略图（透明底）
  workstationThumb(d) {
    const scene = new THREE.Scene();
    const ws = workstation({ uiTex: UIs(d).monitor });
    ws.group.rotation.y = -0.45;
    scene.add(ws.group);
    return { scene, anchors: {}, view: { dir: V(1, 0.45, 1.6), fov: 26 } };
  },
  tabletThumb(d) {
    const scene = new THREE.Scene();
    const t = tabletStand({ uiTex: UIs(d).user });
    t.group.rotation.y = -0.35;
    scene.add(t.group);
    return { scene, anchors: {}, view: { dir: V(1, 0.4, 1.6), fov: 26 } };
  },
  system(d) { return systemScene(d); },
  // PPT 组成页用：白底，三件摆得更紧凑
  systemSlide(d) { return { ...systemScene(d, { bg: 0xffffff, tab: [-30, 0, 12], ws: [46, 0, -52], dir: V(1, 0.26, 1.25) }), white: true }; },
};
// 整机：人台（立杆上）戴电极帽，面前是平板；后方是总控系统
function systemScene(d, o = {}) {
  const scene = new THREE.Scene();
  const ui = UIs(d);
  const face = -Math.PI / 2;
  const plinthH = 98;
  add(scene, new THREE.CylinderGeometry(18, 19, 2.4, 96), D.whiteMatte, [0, 1.2, 0]).receiveShadow = true;
  add(scene, new THREE.CylinderGeometry(2.6, 3.4, plinthH - 12, 48), D.ti, [0, (plinthH - 12) / 2 + 2.4, 0]);
  const headY = plinthH - 12 + 2.4 + 32.6; // 肩部底面落在立杆顶上
  const b = mannequin();
  b.position.y = headY;
  b.rotation.y = face;
  scene.add(b);
  const hb = headband();
  hb.group.position.y = headY;
  hb.group.rotation.y = face;
  scene.add(hb.group);
  const tab = tabletStand({ uiTex: ui.user });
  tab.group.position.set(...(o.tab || [-40, 0, 8]));
  tab.group.rotation.y = 1.25;
  scene.add(tab.group);
  const ws = workstation({ uiTex: ui.monitor });
  ws.group.position.set(...(o.ws || [62, 0, -80]));
  ws.group.rotation.y = -0.25;
  scene.add(ws.group);
  const anchors = {
    ...toWorld(hb.group, { headband: hb.anchors.crown, core: hb.anchors.core }),
    ...toWorld(tab.group, { tablet: tab.anchors.tablet }),
    ...toWorld(ws.group, { monitor: ws.anchors.monitor, start: ws.anchors.start, host: ws.anchors.host, deck: ws.anchors.keys }),
  };
  return { scene, anchors, studio: true, ground: 0, bg: o.bg, view: { dir: o.dir || V(1, 0.3, 1.2), fov: 24, pad: 0.04 } };
}

// ───────── 白底 ─────────
// 色调映射会把白色背景压成浅灰。另渲一张只有物体的透明图作蒙版：物体处保持原样，
// 背景和地面（含阴影、倒影）按背景色等比提亮，背景正好变成纯白，阴影和倒影的深浅不变
const loadImg = (src) => new Promise((ok) => { const i = new Image(); i.onload = () => ok(i); i.src = src; });
async function whiten(url, scene, cam) {
  const bg = scene.background;
  scene.background = null;
  scene.traverse((o) => { if (o.userData.floor) o.visible = false; });
  renderer.setClearColor(0x000000, 0);
  renderer.render(scene, cam);
  const [a, b] = await Promise.all([loadImg(url), loadImg(renderer.domElement.toDataURL('image/png'))]);
  scene.background = bg;
  scene.traverse((o) => { if (o.userData.floor) o.visible = true; });
  const c = document.createElement('canvas');
  c.width = a.width; c.height = a.height;
  const g = c.getContext('2d');
  g.drawImage(b, 0, 0);
  const mask = g.getImageData(0, 0, c.width, c.height).data;
  g.drawImage(a, 0, 0);
  const img = g.getImageData(0, 0, c.width, c.height), px = img.data;
  const k = [0, 1, 2].map((i) => 255 / Math.max(px[i], 1)); // 左上角是背景
  // 靠近图片四边时，背景里的阴影、倒影渐隐到白色，不留截断的边
  const W = c.width, H = c.height, f = 0.06 * Math.min(W, H);
  for (let i = 0; i < px.length; i += 4) {
    const m = mask[i + 3] / 255, x = (i / 4) % W, y = Math.floor(i / 4 / W);
    const e = Math.min(1, Math.min(x, y, W - 1 - x, H - 1 - y) / f);
    for (let j = 0; j < 3; j++) {
      const back = 255 - (255 - Math.min(255, px[i + j] * k[j])) * e;
      px[i + j] = Math.round(px[i + j] * m + back * (1 - m));
    }
  }
  g.putImageData(img, 0, 0);
  return c.toDataURL('image/png');
}

// ───────── 渲染 ─────────
let renderer, envTex;
function setup() {
  if (renderer) return;
  renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true, preserveDrawingBuffer: true });
  renderer.setPixelRatio(1);
  renderer.toneMapping = THREE.NeutralToneMapping;
  renderer.shadowMap.enabled = true;
  renderer.shadowMap.type = THREE.VSMShadowMap;
  document.body.appendChild(renderer.domElement);
  envTex = new THREE.PMREMGenerator(renderer).fromScene(new RoomEnvironment(), 0.04).texture;
}
const BG = 0xeef1f4;

export async function renderDevice(name, width, data = {}) {
  await document.fonts.ready;
  setup();
  const built = BUILDERS[name](data);
  const { scene, anchors, view = {}, studio } = built;
  const ground = built.ground ?? 0;
  const bg = built.bg ?? BG;
  const dark = !!built.dark;
  setGain(studio ? (dark ? 3.2 : 5) : 1);
  scene.environment = envTex;
  scene.environmentIntensity = 0.85;
  scene.add(new THREE.HemisphereLight(0xffffff, 0xb8c2cc, 0.3));
  scene.updateMatrixWorld(true);
  const box = new THREE.Box3();
  scene.traverse((o) => { if ((o.isMesh || o.isLine) && !o.userData.noFrame) box.expandByObject(o); });
  const sph = box.getBoundingSphere(new THREE.Sphere());
  const R = sph.radius;
  const key = new THREE.DirectionalLight(0xffffff, 1.4);
  key.position.copy(sph.center).add(V(-0.6 * R, 1.5 * R, 0.9 * R));
  key.target.position.copy(sph.center);
  scene.add(key, key.target);
  const rim = new THREE.DirectionalLight(0xdfeaff, dark ? 2.2 : 0.8);
  rim.position.copy(sph.center).add(V(1.2 * R, 0.5 * R, -1.1 * R));
  rim.target.position.copy(sph.center);
  scene.add(rim, rim.target);
  if (studio) {
    scene.background = new THREE.Color(bg);
    key.castShadow = true;
    key.shadow.mapSize.set(4096, 4096);
    Object.assign(key.shadow.camera, { left: -1.4 * R, right: 1.4 * R, top: 1.4 * R, bottom: -1.4 * R, near: 0.1 * R, far: 4 * R });
    key.shadow.radius = 10;
    key.shadow.blurSamples = 24;
    key.shadow.bias = -0.0003;
    // 地面：镜面反射 + 半透明同色覆盖（只留淡淡的倒影）+ 阴影
    const mirror = new Reflector(new THREE.PlaneGeometry(40 * R, 40 * R), { textureWidth: 2048, textureHeight: 2048, color: 0xb0b4b8 });
    mirror.rotation.x = -Math.PI / 2;
    mirror.position.y = ground;
    const veil = new THREE.Mesh(new THREE.PlaneGeometry(40 * R, 40 * R), new THREE.MeshBasicMaterial({ color: bg, transparent: true, opacity: 0.86, depthWrite: false }));
    veil.rotation.x = -Math.PI / 2;
    veil.position.y = ground + 0.02;
    const shadow = new THREE.Mesh(new THREE.PlaneGeometry(40 * R, 40 * R), new THREE.ShadowMaterial({ opacity: 0.22 }));
    shadow.rotation.x = -Math.PI / 2;
    shadow.position.y = ground + 0.04;
    shadow.receiveShadow = true;
    for (const m of [mirror, veil, shadow]) { m.userData.noFrame = m.userData.floor = true; scene.add(m); }
  }

  // 透视相机，按画面范围裁切
  const dir = (view.dir || V(1, 0.6, 1)).clone().normalize();
  const fov = view.fov || 26;
  const dist = R / Math.sin(THREE.MathUtils.degToRad(fov / 2));
  const cam = new THREE.PerspectiveCamera(fov, 1, dist * 0.05, dist * 6);
  cam.position.copy(sph.center).addScaledVector(dir, dist);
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
  if (view.ratio && (y1 - y0) / (x1 - x0) > view.ratio) {
    const extra = ((y1 - y0) / view.ratio - (x1 - x0)) / 2;
    x0 -= extra; x1 += extra;
  }
  const out = {};
  for (const [k, p] of Object.entries(anchors)) {
    const q = p.clone().project(cam);
    out[k] = [+((q.x - x0) / (x1 - x0)).toFixed(4), +((y1 - q.y) / (y1 - y0)).toFixed(4)];
  }
  const W = width, H = Math.round((width * (y1 - y0)) / (x1 - x0));
  const full = (2 * W) / (x1 - x0);
  cam.setViewOffset(full, full, ((x0 + 1) / 2) * full, ((1 - y1) / 2) * full, W, H);
  renderer.setSize(W, H);
  if (studio) {
    const rt = new THREE.WebGLRenderTarget(W, H, { type: THREE.HalfFloatType, samples: 4 });
    const composer = new EffectComposer(renderer, rt);
    composer.setSize(W, H);
    composer.addPass(new RenderPass(scene, cam));
    composer.addPass(new UnrealBloomPass(new THREE.Vector2(W, H), 0.5, 0.35, 2.8));
    composer.addPass(new OutputPass());
    composer.render();
    rt.dispose();
  } else {
    renderer.setClearColor(0x000000, 0);
    renderer.render(scene, cam);
  }
  let url = renderer.domElement.toDataURL('image/png');
  if (built.white) url = await whiten(url, scene, cam);
  return { url, w: W, h: H, anchors: out };
}

// 产品图（第二版）：采集电极帽（透气网布帽体 + 柔性支架，放大器集成在后部无线模块）、推车式总控系统
// （解码主机 + 按键 + 一体屏）、移动支架上的平板（给使用者看），在影棚里渲染：地面反射、柔和阴影、灯光辉光。
// 由 render-images.js 调用；共用的材质、头模和屏幕界面在 kit.mjs。单位为厘米，y 轴向上。每个场景返回 { scene, anchors, view }。
import * as THREE from 'three';
import { Reflector } from 'three/addons/objects/Reflector.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';
import { EffectComposer } from 'three/addons/postprocessing/EffectComposer.js';
import { RenderPass } from 'three/addons/postprocessing/RenderPass.js';
import { UnrealBloomPass } from 'three/addons/postprocessing/UnrealBloomPass.js';
import { OutputPass } from 'three/addons/postprocessing/OutputPass.js';
import { GTAOPass } from 'three/addons/postprocessing/GTAOPass.js';
import { BokehPass } from 'three/addons/postprocessing/BokehPass.js';
import { V, UP, FONT, phys, MAT, add, orientY, rbox, slab, rr, canvasTex, drawMonitor, drawUser } from './kit.mjs';
import { headHit, headNormal, HC } from './sdf.mjs';
import { figure } from './figure.mjs';
import { terminal, terminalGain, drawUserPro } from './terminal.mjs';
import { room, chair, sideTable, floorPlant } from './room.mjs';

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
  terminalGain(k);
}

const D = {
  shell: MAT.shell,
  matte: MAT.matte,
  liner: MAT.liner,
  glass: MAT.glass,
  alu: MAT.alu,
  aluDark: MAT.aluDark,
  ti: phys(0xc4c9cf, { metalness: 1, roughness: 0.26 }),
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

// ───────── 头模：有符号距离函数在 sdf.mjs，这里把球面网格的顶点沿射线推到表面上 ─────────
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
// 黑色透气网布帽体；深石墨色柔性支架（TPU）把各电极连成大格子的网；电极为低矮圆形节点（拉丝金属面 + 蓝色光圈，
// 内侧干电极 / 半干电极）；后部是小巧的黑色无线模块（放大器、模数转换、无线、电池），蓝色指示灯；下颌带配调节扣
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
const OFF = 0.28; // 网布帽体离头皮的距离
const FR = OFF + 0.06; // 支架贴在网布上

// 透气网布：深色针织底 + 交错排列的透气孔
function meshTex() {
  const t = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#1d2024'; g.fillRect(0, 0, w, h);
    for (let y = 0; y < h; y += 2) { g.fillStyle = y % 4 ? 'rgba(255,255,255,0.025)' : 'rgba(0,0,0,0.12)'; g.fillRect(0, y, w, 1); }
    const p = 32;
    for (let r = 0; r < h / p; r++) {
      for (let c = 0; c < w / p; c++) {
        const x = c * p + (r % 2 ? p / 2 : 0) + p / 4, y = r * p + p / 2;
        g.fillStyle = 'rgba(255,255,255,0.06)'; g.beginPath(); g.arc(x, y + 1.5, 7.5, 0, 7); g.fill();
        g.fillStyle = '#060708'; g.beginPath(); g.arc(x, y, 6.5, 0, 7); g.fill();
      }
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  return t;
}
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
const MESH = meshTex();
const C = {
  mesh: phys(0xffffff, { map: MESH, bumpMap: MESH, bumpScale: 1.2, roughness: 0.92, sheen: 0.5, sheenColor: 0x6a7078, sheenRoughness: 0.6 }),
  frame: phys(0x34383d, { roughness: 0.5, metalness: 0.15, clearcoat: 0.35, clearcoatRoughness: 0.35 }),
  frameEdge: phys(0x4a4f56, { roughness: 0.4, metalness: 0.3 }),
  metal: phys(0xb4bac2, { map: brushedTex(), metalness: 1, roughness: 0.42 }),
  gunmetal: phys(0x5d636b, { metalness: 1, roughness: 0.32 }),
  module: phys(0x1a1c1f, { roughness: 0.55, clearcoat: 0.25, clearcoatRoughness: 0.5 }),
  blue: light(0x3d9dff),
  blueGlow: light(0x3d9dff, 0.22),
  strap: phys(0x1c1e21, { roughness: 0.85, sheen: 0.6, sheenColor: 0x50565e }),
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
const STRUT = [[rr(0.2, 0.78, 0.09, 0.1, 0), C.frame]];

// 电极节点：支架圆垫、拉丝金属面、蓝色光圈；+y 朝外
function node(g, p, n, s = 1) {
  const o = new THREE.Group();
  o.position.copy(p);
  orientY(o, n);
  o.scale.setScalar(s);
  g.add(o);
  const pad = [[0, 0], [1.08, 0], [1.12, 0.06], [1.08, 0.2], [0.96, 0.26], [0, 0.26]].map(([x, y]) => new THREE.Vector2(x, y));
  add(o, new THREE.LatheGeometry(pad, 64), C.frame);
  const cap = [[0, 0], [0.8, 0], [0.84, 0.05], [0.84, 0.3], [0.78, 0.38], [0.66, 0.42], [0, 0.42]].map(([x, y]) => new THREE.Vector2(x, y));
  add(o, new THREE.LatheGeometry(cap, 64), C.gunmetal, [0, 0.2, 0]);
  add(o, new THREE.CircleGeometry(0.64, 64), C.metal, [0, 0.625, 0], [-Math.PI / 2, 0, 0]);
  add(o, new THREE.TorusGeometry(0.74, 0.035, 10, 64, Math.PI * 1.25), C.blue, [0, 0.6, 0], [Math.PI / 2, 0, 0.6]);
  add(o, new THREE.TorusGeometry(0.74, 0.12, 10, 64, Math.PI * 1.25), C.blueGlow, [0, 0.6, 0], [Math.PI / 2, 0, 0.6]);
  add(o, new THREE.CylinderGeometry(0.05, 0.05, 0.02, 16), C.gunmetal, [0, 0.635, 0]);
  return o;
}

// 后部无线模块（放大器、模数转换、无线、电池）：圆角方盒，蓝色指示灯条；+y 朝外，z 朝上
function wirelessModule(g, d) {
  const s = surf(d, FR + 0.05);
  const o = new THREE.Group();
  placeBasis(o, s.p, V(-1, 0, 0), s.n);
  g.add(o);
  add(o, slab(5.6, 4.4, 1.25, 1.35, 0.5, 12), C.module);
  add(o, slab(5.9, 4.7, 0.3, 1.45, 0.12, 6), C.frame, [0, -0.1, 0]);
  add(o, rbox(1.2, 0.06, 0.14, 0.05, 2), C.blue, [0, 1.25, -1.35]);
  add(o, rbox(1.5, 0.04, 0.4, 0.15, 2), C.blueGlow, [0, 1.26, -1.35]);
  g.updateMatrixWorld(true);
  return { face: o.localToWorld(V(-1.2, 1.25, 0.5)), led: o.localToWorld(V(0.3, 1.27, -1.35)) };
}

function headband() {
  const g = new THREE.Group();
  const A = {};
  // 网布帽体：外表面透气网布，内表面软衬
  const NA = 240, NR = 90;
  const outer = [], inner = [], uv = [];
  for (let i = 0; i <= NA; i++) {
    const az = -Math.PI + (2 * Math.PI * i) / NA, e0 = elRim(az);
    for (let k = 0; k <= NR; k++) {
      const el = e0 + (Math.PI / 2 - e0) * (k / NR);
      const P = headHit(dirOf(el, az)), n = headNormal(P);
      outer.push(P.clone().addScaledVector(n, OFF));
      inner.push(P.clone().addScaledVector(n, OFF - 0.15));
      uv.push((i / NA) * 22, (k / NR) * 8);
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
  add(g, grid(outer, false), C.mesh);
  add(g, grid(inner, true), D.liner);
  // 帽沿包边
  const rimDirs = [];
  for (let i = 0; i < 240; i++) { const az = -Math.PI + (2 * Math.PI * i) / 240; rimDirs.push(dirOf(elRim(az) + 0.025, az)); }
  ribbon(g, rimDirs, OFF + 0.02, [[rr(0.12, 0.42, 0.05, 0.06, 0), C.frame]], true);

  // 电极位置：四圈加头顶，每圈从帽沿往头顶按比例取高度
  const deg = Math.PI / 180;
  const at = (azDeg, f) => { const az = azDeg * deg, e0 = elRim(az) + 0.2; return dirOf(e0 + (Math.PI / 2 - e0) * f, az); };
  const rings = [
    { n: 12, a0: 15, f: 0 },
    { n: 10, a0: 0, f: 0.3 },
    { n: 8, a0: 22.5, f: 0.58 },
    { n: 4, a0: 0, f: 0.82 },
  ].map(({ n, a0, f }) => Array.from({ length: n }, (_, k) => ({ az: a0 + (360 / n) * k, d: at(a0 + (360 / n) * k, f) })));
  const top = { az: 0, d: V(0, 1, 0) };
  // 支架：最外圈和第三圈成环；每个电极向下连最近的两个；头顶连第四圈
  const edges = [];
  [0, 2].forEach((r) => rings[r].forEach((p, k, a) => edges.push([p, a[(k + 1) % a.length]])));
  for (let r = 1; r < 4; r++) {
    rings[r].forEach((p) => {
      const near = rings[r - 1].map((q) => [q, p.d.angleTo(q.d)]).sort((x, y) => x[1] - y[1]).slice(0, 2);
      near.forEach(([q]) => edges.push([p, q]));
    });
  }
  rings[3].forEach((p) => edges.push([top, p]));
  edges.forEach(([p, q], i) => ribbon(g, arc(p.d, q.d, 40, i % 2 ? 0.02 : -0.02), FR, STRUT));
  // 两侧支架往下接到耳前的下颌带
  const strapTop = (s) => V(s * 7.0, -5.8, 1.2).sub(HC).normalize();
  [1, -1].forEach((s) => {
    const from = rings[0].find((p) => Math.abs(p.az - (s > 0 ? 75 : 285)) < 1).d;
    ribbon(g, arc(from, strapTop(s), 30), FR, [[rr(0.22, 0.9, 0.1, 0.11, 0), C.frame]]);
  });

  // 电极节点
  const nodes = [];
  [...rings.flat(), top].forEach((p) => {
    const s = surf(p.d, FR + 0.08);
    nodes.push({ ...p, o: node(g, s.p, s.n, p === top ? 1.1 : 1) });
  });

  // 后部无线模块：在后颈上方，接最外圈后面的两个电极和第二圈正后方的电极
  const md = dirOf(elRim(Math.PI) + 0.32, Math.PI);
  const mod = wirelessModule(g, md);
  [165, 195].forEach((a) => ribbon(g, arc(rings[0].find((p) => Math.abs(p.az - a) < 1).d, md, 20), FR, STRUT));

  // 下颌带：从两侧耳前绕过下巴，一侧有调节扣
  const strapPts = [V(7.0, -5.8, 1.2), V(6.3, -8.4, 3.0), V(4.6, -10.9, 4.4), V(2.2, -12.5, 4.9), V(0, -12.9, 4.9)];
  const strap = [...strapPts, ...strapPts.slice(0, -1).reverse().map((p) => V(-p.x, p.y, p.z))].map((p) => p.sub(HC).normalize());
  const smooth = new THREE.CatmullRomCurve3(strap.map((d) => d.clone())).getPoints(80).map((d) => d.normalize());
  ribbon(g, smooth, 0.2, [[rr(0.16, 1.0, 0.07, 0.08, 0), C.strap]]);
  const bq = surf(V(-5.4, -10.0, 3.9).sub(HC), 0.38);
  const buckle = new THREE.Group();
  placeBasis(buckle, bq.p, V(-0.55, -0.6, 0.55), bq.n);
  g.add(buckle);
  add(buckle, rbox(1.5, 0.24, 1.35, 0.12, 3), C.gunmetal);
  add(buckle, rbox(0.9, 0.26, 0.85, 0.08, 2), C.strap);

  g.updateMatrixWorld(true);
  const nodeTop = (az, r) => { const p = (r === undefined ? top : rings[r].find((q) => Math.abs(q.az - az) < 1)); return nodes.find((x) => x.d === p.d).o.localToWorld(V(0, 0.64, 0)); };
  const onEdge = (p, q, t, up = 0.12) => surf(arc(p.d, q.d, 40)[Math.round(t * 40)], FR + up).p;
  const ring = (r, a) => rings[r].find((p) => Math.abs(p.az - a) < 1);
  // 网布：取后侧一个大格子（第一、二圈与最外圈围成）的中心
  const cell = [ring(1, 180), ring(2, 202.5), ring(1, 216), ring(0, 195)].reduce((v, p) => v.add(p.d), V(0, 0, 0)).normalize();
  Object.assign(A, {
    crown: nodeTop(0), node: nodeTop(202.5, 2),
    frame: onEdge(ring(2, 157.5), ring(2, 202.5), 0.5),
    mesh: surf(cell, OFF).p,
    module: mod.face, led: mod.led, core: mod.face,
    strap: surf(V(-6.0, -8.9, 3.3).sub(HC), 0.3).p, buckle: buckle.localToWorld(V(0, 0.14, 0)),
    rim: surf(dirOf(elRim(-1.9) + 0.025, -1.9), OFF + 0.12).p,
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
function tabletStand({ uiTex, top = 110 }) {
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
  add(g, new THREE.CylinderGeometry(1.5, 1.5, top - 12, 32), D.alu, [0, (top - 4) / 2 + 2, 0]);
  const ring = 8 + (top - 12) * 0.55;
  add(g, new THREE.CylinderGeometry(2.4, 2.4, 4.5, 32), D.ti, [0, ring, 0]);
  add(g, new THREE.CylinderGeometry(2.5, 2.5, 0.25, 32), D.cyan, [0, ring + 2.4, 0]);
  add(g, new THREE.SphereGeometry(2.2, 32, 24), D.shell, [0, top - 3, 0]);
  add(g, rbox(8, 6, 1.6, 0.6, 3), D.shell, [0, top - 1, 1.2]);
  const tab = new THREE.Group();
  tab.position.set(0, top, 2.6);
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
  A.stand = V(1.5, ring - 6, 1.5);
  A.base = V(0, 6, 10);
  return { group: g, anchors: A };
}

// ───────── 场景 ─────────
const toWorld = (group, anchors) => {
  group.updateMatrixWorld(true);
  return Object.fromEntries(Object.entries(anchors).map(([k, v]) => [k, group.localToWorld(v.clone())]));
};
const UIs = (d) => ({
  pro: canvasTex(1600, 1000, (g, w, h) => drawUserPro(g, w, h, d.life, d.prob)),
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
    const dir = V(1, 0.3, 0.55).normalize();
    return { scene, anchors: toWorld(hb.group, hb.anchors), studio: true, ground: 0, view: { dir, fov: 24, pad: 0.08, ratio: 1.0 } };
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
  // 沟通交互屏单独（影棚）：屏幕朝右前方，摇臂伸向后方的立柱
  terminalHero(d) {
    const scene = new THREE.Scene();
    const t = terminal({ uiTex: UIs(d).pro, center: V(0, 108, 0), yaw: d.tyaw ?? 0.55, tilt: 0.12, column: d.column || [34, -62], elbow: d.elbow || [50, -22], baseYaw: 0.5 });
    scene.add(t.group);
    return { scene, anchors: t.anchors, studio: true, ground: 0, bg: 0xffffff, white: true, view: { dir: V(...(d.dir || [1.05, 0.3, 1.2])), fov: 24, pad: 0.05 } };
  },
  // 使用场景：假人坐在护理躺椅上，看面前摇臂上的沟通交互屏；机位在使用者左后方偏高（过肩）
  usage(d) { return usageScene(d); },
  // 佩戴近景：同一场景，机位在左前方、与眼睛差不多高，背景轻微虚化
  wearerScene(d) {
    const s = usageScene({ camPos: [-64, 138, 70], camTarget: [3, 114, -6], fov: 25, aspect: 1, ...d });
    const dist = s.cam.pos.distanceTo(V(0, 112, -4));
    s.post.dof = { focus: dist, aperture: d.aperture ?? 0.0001, maxblur: d.maxblur ?? 0.005 };
    return s;
  },
  // 佩戴者近景（影棚）：假人戴电极帽，右前侧略高的机位
  wearer(d) {
    const scene = new THREE.Scene();
    const fig = figure({ legs: false });
    scene.add(fig.group);
    const hb = headband();
    hb.group.position.copy(fig.head.pos);
    hb.group.quaternion.copy(fig.head.quat);
    scene.add(hb.group);
    const target = V(...(d.target || [0, -3.5, 1])).applyMatrix4(fig.headMatrix);
    const pos = target.clone().add(V(...(d.off || [48, 10, 70])));
    if (d.noCap) hb.group.visible = false;
    return { scene, anchors: toWorld(hb.group, hb.anchors), studio: true, floor: false, cam: { pos, target, fov: d.fov || 26, aspect: 1 } };
  },
  // PPT 组成页用：白底，三件摆得更紧凑
  systemSlide(d) { return { ...systemScene(d, { bg: 0xffffff, tab: [-30, 0, 12], ws: [46, 0, -52], dir: V(1, 0.26, 1.25) }), white: true }; },
};
const deg = Math.PI / 180;
function usageScene(d) {
  const scene = new THREE.Scene();
  const recline = 14 * deg;
  const seatY = 44, sink = 2;
  const fig = figure({ recline, armX: 31, armY: 64.6 - (seatY - sink) - 3.2 + 3.6 - 3.2, legs: true });
  fig.group.position.set(0, seatY - sink, 0);
  scene.add(fig.group);
  const hb = headband();
  hb.group.position.copy(fig.head.pos);
  hb.group.quaternion.copy(fig.head.quat);
  fig.group.add(hb.group);
  scene.add(room().group);
  scene.add(chair({ recline, seatY, pelvis: V(0, seatY - sink + 11, 0) }).group);
  scene.add(sideTable({ x: 74, z: -44 }).group);
  scene.add(floorPlant({ x: d.plantX ?? 104, z: d.plantZ ?? 196 }).group);
  // 交互屏：在双眼前方约 58 厘米、视线略向下处，屏幕朝向眼睛，再朝机位偏一点
  fig.group.updateMatrixWorld(true);
  const eye = fig.group.localToWorld(V(0, -1.2, 8.4).applyMatrix4(fig.headMatrix));
  const down = (d.down ?? 15) * deg;
  const center = eye.clone().add(V(0, -Math.sin(down), Math.cos(down)).multiplyScalar(d.dist ?? 60));
  const term = terminal({ uiTex: UIs(d).pro, center, yaw: Math.PI + (d.yaw ?? 0.42), tilt: down, column: d.column || [54, 40], elbow: d.elbow || [40, 84], baseYaw: 0.5 });
  scene.add(term.group);
  // 灯光：窗外阳光从后方斜射（给头部和电极帽勾边），机位一侧柔和补光，屏幕本身照亮面部
  const target = V(0, 80, 10);
  const sun = new THREE.DirectionalLight(0xffe4c4, d.sun ?? 2.6);
  sun.position.copy(target).add(V(-90, 230, -300));
  sun.target.position.copy(target);
  sun.castShadow = true;
  sun.shadow.mapSize.set(4096, 4096);
  Object.assign(sun.shadow.camera, { left: -200, right: 200, top: 200, bottom: -200, near: 10, far: 900 });
  sun.shadow.radius = 9; sun.shadow.blurSamples = 20; sun.shadow.bias = -0.0004;
  const fill = new THREE.DirectionalLight(0xeef3ff, d.fill ?? 0.8);
  fill.position.copy(target).add(V(-260, 140, 160));
  fill.target.position.copy(target);
  scene.add(sun, sun.target, fill, fill.target, new THREE.HemisphereLight(0xfff8f0, 0x8a7a68, 0.25));
  // 屏幕的蓝白光照到脸上（聚光灯，从屏幕中心射向双眼）
  term.head.updateMatrixWorld(true);
  const sl = new THREE.SpotLight(0xa6dcff, d.screenLight ?? 2600, 0, 0.75, 1, 2);
  sl.position.copy(term.head.localToWorld(V(0, 0, 4)));
  sl.target.position.copy(eye);
  scene.add(sl, sl.target);
  const cam = { pos: V(...(d.camPos || [-136, 174, -74])), target: V(...(d.camTarget || [18, 96, 36])), fov: d.fov || 29, aspect: d.aspect || 1.5 };
  const anchors = {
    ...toWorld(hb.group, { headband: hb.anchors.crown, module: hb.anchors.module }),
    screen: term.anchors.screen, speaker: term.anchors.speaker, arm: term.anchors.arm, column: term.anchors.column,
  };
  return { scene, anchors, room: true, lights: false, envIntensity: d.env ?? 0.45, gain: 3.2, cam, post: { ao: d.ao === false ? null : { radius: 10, thickness: 5, intensity: 1 }, bloom: 0.45 } };
}

// 整机：人台（立杆上）戴电极帽，面前是平板；后方是总控系统
function systemScene(d, o = {}) {
  const scene = new THREE.Scene();
  const ui = UIs(d);
  const face = -Math.PI / 2;
  const plinthH = o.plinth ?? 62; // 人台立杆高度
  const [hx, , hz] = o.head || [0, 0, 0];
  add(scene, new THREE.CylinderGeometry(18, 19, 2.4, 96), D.whiteMatte, [hx, 1.2, hz]).receiveShadow = true;
  add(scene, new THREE.CylinderGeometry(2.6, 3.4, plinthH - 12, 48), D.ti, [hx, (plinthH - 12) / 2 + 2.4, hz]);
  const headY = plinthH - 12 + 2.4 + 32.6; // 肩部底面落在立杆顶上
  const b = mannequin();
  b.position.set(hx, headY, hz);
  b.rotation.y = face;
  scene.add(b);
  const hb = headband();
  hb.group.position.set(hx, headY, hz);
  hb.group.rotation.y = face;
  scene.add(hb.group);
  const tab = tabletStand({ uiTex: ui.user, top: o.tabTop ?? 84 });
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
  return { scene, anchors, studio: true, ground: 0, bg: o.bg, view: { dir: o.dir || V(1, 0.3, 1.2), fov: o.fov || 24, pad: 0.04 } };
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
  setGain(built.gain ?? (studio ? (dark ? 3.2 : 5) : 1));
  scene.environment = built.env ?? envTex;
  scene.environmentIntensity = built.envIntensity ?? 0.85;
  if (built.lights !== false) scene.add(new THREE.HemisphereLight(0xffffff, 0xb8c2cc, 0.3));
  scene.updateMatrixWorld(true);
  const box = new THREE.Box3();
  scene.traverse((o) => { if ((o.isMesh || o.isLine) && !o.userData.noFrame) box.expandByObject(o); });
  const sph = box.getBoundingSphere(new THREE.Sphere());
  const R = sph.radius;
  const key = new THREE.DirectionalLight(0xffffff, 1.4);
  if (built.lights !== false) {
    key.position.copy(sph.center).add(V(-0.6 * R, 1.5 * R, 0.9 * R));
    key.target.position.copy(sph.center);
    scene.add(key, key.target);
    const rim = new THREE.DirectionalLight(0xdfeaff, dark ? 2.2 : 0.8);
    rim.position.copy(sph.center).add(V(1.2 * R, 0.5 * R, -1.1 * R));
    rim.target.position.copy(sph.center);
    scene.add(rim, rim.target);
  }
  if (studio) scene.background = new THREE.Color(bg);
  if (studio && built.lights !== false) {
    key.castShadow = true;
    key.shadow.mapSize.set(4096, 4096);
    Object.assign(key.shadow.camera, { left: -1.4 * R, right: 1.4 * R, top: 1.4 * R, bottom: -1.4 * R, near: 0.1 * R, far: 4 * R });
    key.shadow.radius = 10;
    key.shadow.blurSamples = 24;
    key.shadow.bias = -0.0003;
  }
  if (studio && built.floor !== false) {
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

  let cam, W, H;
  const out = {};
  if (built.cam) {
    // 指定机位：位置、目标点、视角、画幅比例（宽 / 高）
    const c = built.cam;
    W = width; H = Math.round(width / (c.aspect || 1));
    cam = new THREE.PerspectiveCamera(c.fov || 30, W / H, c.near || 2, c.far || 4000);
    cam.position.copy(c.pos);
    cam.lookAt(c.target);
    cam.updateMatrixWorld(true);
    cam.updateProjectionMatrix();
    for (const [k, p] of Object.entries(anchors)) {
      const q = p.clone().project(cam);
      out[k] = [+((q.x + 1) / 2).toFixed(4), +((1 - q.y) / 2).toFixed(4)];
    }
  } else {
    // 透视相机，按画面范围裁切
    const dir = (view.dir || V(1, 0.6, 1)).clone().normalize();
    const fov = view.fov || 26;
    const dist = R / Math.sin(THREE.MathUtils.degToRad(fov / 2));
    cam = new THREE.PerspectiveCamera(fov, 1, dist * 0.05, dist * 6);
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
    for (const [k, p] of Object.entries(anchors)) {
      const q = p.clone().project(cam);
      out[k] = [+((q.x - x0) / (x1 - x0)).toFixed(4), +((y1 - q.y) / (y1 - y0)).toFixed(4)];
    }
    W = width; H = Math.round((width * (y1 - y0)) / (x1 - x0));
    const full = (2 * W) / (x1 - x0);
    cam.setViewOffset(full, full, ((x0 + 1) / 2) * full, ((1 - y1) / 2) * full, W, H);
  }
  renderer.setSize(W, H);
  if (studio || built.room) {
    const post = built.post || {};
    const rt = new THREE.WebGLRenderTarget(W, H, { type: THREE.HalfFloatType, samples: 4 });
    const composer = new EffectComposer(renderer, rt);
    composer.setSize(W, H);
    composer.addPass(new RenderPass(scene, cam));
    if (post.ao) {
      const ao = new GTAOPass(scene, cam, W, H);
      ao.output = GTAOPass.OUTPUT.Default;
      ao.updateGtaoMaterial({ radius: post.ao.radius ?? 6, distanceExponent: 1, thickness: post.ao.thickness ?? 3, scale: post.ao.scale ?? 1, samples: 16 });
      ao.blendIntensity = post.ao.intensity ?? 1;
      composer.addPass(ao);
    }
    if (post.dof) composer.addPass(new BokehPass(scene, cam, { focus: post.dof.focus, aperture: post.dof.aperture, maxblur: post.dof.maxblur ?? 0.006 }));
    composer.addPass(new UnrealBloomPass(new THREE.Vector2(W, H), post.bloom ?? 0.5, 0.35, post.threshold ?? 2.8));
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

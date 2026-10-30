// 产品图（第二版）：采集头环（测地线式框架，放大器集成在后部核心模块）、推车式总控系统
// （解码主机 + 按键 + 一体屏）、移动支架上的平板（给使用者看），在影棚里渲染：地面反射、柔和阴影、灯光辉光。
// 由 render-images.js 调用；共用的材质、头模和屏幕界面在 kit.mjs。单位为厘米，y 轴向上。每个场景返回 { scene, anchors, view }。
import * as THREE from 'three';
import { Reflector } from 'three/addons/objects/Reflector.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';
import { EffectComposer } from 'three/addons/postprocessing/EffectComposer.js';
import { RenderPass } from 'three/addons/postprocessing/RenderPass.js';
import { UnrealBloomPass } from 'three/addons/postprocessing/UnrealBloomPass.js';
import { OutputPass } from 'three/addons/postprocessing/OutputPass.js';
import { V, UP, FONT, phys, MAT, add, orientY, rbox, slab, rr, canvasTex, pod, bust, drawMonitor, drawUser } from './kit.mjs';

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

// ───────── 采集头环 ─────────
// 外框在一个包住头部的椭球面上：头带（仰角 0）、两道纬环、八道经向双轨臂、头顶核心；
// 电极节点在交点上（外侧六边形顶盖 + 指示灯，内侧弹簧多针电极）；后部核心模块内含放大器、模数转换、无线与电池
const SH = { Bx: 8.45, Bz: 10.25, H: 11.3 };
const sP = (el, az) => V(SH.Bx * Math.cos(el) * Math.sin(az), SH.H * Math.sin(el), SH.Bz * Math.cos(el) * Math.cos(az));
const sN = (el, az) => { const p = sP(el, az); return V(p.x / SH.Bx ** 2, p.y / SH.H ** 2, p.z / SH.Bz ** 2).normalize(); };
const tAz = (az) => V(SH.Bx * Math.cos(az), 0, -SH.Bz * Math.sin(az)).normalize();
const tEl = (el, az) => V(-SH.Bx * Math.sin(el) * Math.sin(az), SH.H * Math.cos(el), -SH.Bz * Math.sin(el) * Math.cos(az)).normalize();
const fr = (n, t0, t1, fn) => {
  const f = { P: [], N: [], B: [] };
  for (let i = 0; i <= n; i++) { const r = fn(t0 + ((t1 - t0) * i) / n); f.P.push(r[0]); f.N.push(r[1]); f.B.push(r[2]); }
  return f;
};

function node(parent, p, n, spin = 0) {
  const o = new THREE.Group();
  o.position.copy(p);
  orientY(o, n);
  o.rotateY(spin);
  parent.add(o);
  add(o, new THREE.CylinderGeometry(0.8, 0.88, 0.34, 6), D.shell, [0, 0.17, 0]);
  add(o, new THREE.CylinderGeometry(0.66, 0.7, 0.12, 6), D.ti, [0, 0.39, 0]);
  add(o, new THREE.CylinderGeometry(0.5, 0.5, 0.05, 6), D.glass, [0, 0.47, 0]);
  add(o, new THREE.CylinderGeometry(0.15, 0.15, 0.03, 24), D.green, [0, 0.5, 0]);
  add(o, new THREE.CylinderGeometry(0.34, 0.34, 0.01, 24), D.greenGlow, [0, 0.497, 0]);
  return o;
}
function electrode(parent, p, n, inset) {
  const o = pod();
  o.position.copy(p.clone().addScaledVector(n, -inset));
  orientY(o, n.clone().negate());
  parent.add(o);
  return o;
}

function coreModule() {
  // 局部坐标：+y 朝外（离开头部），x 横向，z 竖向（装到头环上后朝上）
  const g = new THREE.Group();
  const W = 9.0, Dp = 6.6, H = 2.3;
  add(g, slab(W, Dp, H, 2.7, 0.8, 16), D.shell);
  // 散热鳍片区：外圈光环 + 石墨底板 + 钛合金鳍片
  const top = H;
  add(g, slab(6.6, 3.7, 0.08, 1.3, 0.02, 2), D.glow, [0, top - 0.07, 0.95]);
  add(g, slab(6.2, 3.3, 0.12, 1.15, 0.03, 3), D.cyan, [0, top - 0.06, 0.95]);
  add(g, slab(5.85, 2.95, 0.2, 1.0, 0.05, 3), D.panel, [0, top - 0.04, 0.95]);
  for (let k = 0; k < 13; k++) add(g, rbox(0.17, 0.42, 2.3, 0.07, 2), D.ti, [-2.4 + k * 0.4, top + 0.18, 0.95]);
  // 调节旋钮（棘轮）
  const knob = new THREE.Group();
  knob.position.set(0, top - 0.1, -2.05);
  g.add(knob);
  add(knob, new THREE.CylinderGeometry(1.15, 1.2, 0.85, 48), D.ti, [0, 0.42, 0]);
  for (let k = 0; k < 32; k++) {
    const a = (k / 32) * Math.PI * 2;
    add(knob, new THREE.BoxGeometry(0.1, 0.7, 0.2), D.aluDark, [1.19 * Math.cos(a), 0.42, 1.19 * Math.sin(a)], [0, -a, 0]);
  }
  add(knob, new THREE.CylinderGeometry(0.85, 0.85, 0.08, 48), D.shell, [0, 0.87, 0]);
  add(knob, new THREE.CylinderGeometry(0.12, 0.12, 0.03, 16), D.cyan, [0.55, 0.92, 0]);
  // 状态灯
  [0, 1, 2, 3].forEach((k) => add(g, new THREE.CylinderGeometry(0.07, 0.07, 0.03, 16), k < 3 ? D.cyan : D.slot, [2.9, top + 0.0, -1.3 - k * 0.32]));
  // USB-C（朝下）
  add(g, rbox(1.0, 0.34, 0.12, 0.16, 3), D.slot, [1.9, H * 0.45, -Dp / 2 + 0.03]);
  return { group: g, anchors: { fins: V(1.6, top + 0.4, 1.4), ring: V(-3.1, top, 0.2), knob: V(0, top + 0.8, -2.05), leds: V(2.9, top, -1.6), usb: V(1.9, H * 0.45, -Dp / 2), body: V(-W / 2 + 0.4, H * 0.6, -1.5) } };
}

function sidePod(side) {
  // 局部 +y 朝外，z 朝上
  const g = new THREE.Group();
  add(g, slab(3.3, 4.6, 1.05, 1.5, 0.4, 12), D.shell);
  add(g, new THREE.CylinderGeometry(1.0, 1.05, 0.3, 48), D.ti, [0, 1.15, 0.35]);
  add(g, new THREE.CylinderGeometry(0.7, 0.7, 0.06, 48), D.panel, [0, 1.32, 0.35]);
  add(g, new THREE.TorusGeometry(1.28, 0.05, 10, 64, Math.PI * 1.5), D.cyan, [0, 1.06, 0.35], [Math.PI / 2, 0, side > 0 ? 0.8 : 2.3]);
  for (let k = 0; k < 5; k++) add(g, rbox(1.6, 0.06, 0.12, 0.04, 2), D.slot, [0, 1.05, -1.05 - k * 0.22]);
  return g;
}

function headband() {
  const g = new THREE.Group();
  const A = {};
  // 头带：外壳、内衬、上下钛边、光带
  const band = fr(240, 0, 2 * Math.PI, (az) => [sP(0, az), sN(0, az), UP]);
  band.P.pop(); band.N.pop(); band.B.pop();
  add(g, sweepUV(band, rr(0.5, 2.5, 0.2, 0.25), true), D.shell);
  add(g, sweepUV(band, rr(0.45, 2.3, 0.18, -0.2), true), D.liner);
  [-1, 1].forEach((s) => add(g, sweepUV(band, rr(0.14, 0.08, 0.03, 0.46, s * 1.22), true), D.ti));
  add(g, sweepUV(band, rr(0.05, 0.16, 0.02, 0.52), true), D.cyan);
  add(g, sweepUV(band, rr(0.07, 0.6, 0.03, 0.53), true), D.glow);
  // 前额：信号质量显示条（黑玻璃 + 分段灯）
  const front = fr(60, -0.42, 0.42, (az) => [sP(0, az), sN(0, az), UP]);
  add(g, sweepUV(front, rr(0.06, 0.62, 0.025, 0.52, 0.66), false), D.panel);
  for (let k = 0; k < 14; k++) {
    const az = -0.36 + (k * 0.72) / 13;
    const o = add(g, new THREE.BoxGeometry(0.3, 0.3, 0.04), k < 11 ? D.cyan : D.slot);
    placeBasis(o, sP(0, az).addScaledVector(sN(0, az), 0.57).add(V(0, 0.66, 0)), tAz(az), UP);
  }
  A.display = sP(0, 0.2).addScaledVector(sN(0, 0.2), 0.58).add(V(0, 0.66, 0));
  A.light = sP(0, -1.0).addScaledVector(sN(0, -1.0), 0.55);
  A.band = sP(0, 0.75).addScaledVector(sN(0, 0.75), 0.5).add(V(0, -0.9, 0));

  // 八道经向双轨臂（碳纤维）+ 中间光芯 + 横档；与头带连接处有钛合金卡座
  const elTop = 1.37;
  for (let k = 0; k < 8; k++) {
    const az = (k * Math.PI) / 4;
    const e0 = k === 4 ? 0.16 : 0.1;
    const f = fr(90, e0, elTop, (el) => [sP(el, az), sN(el, az), tAz(az)]);
    [-1, 1].forEach((s) => add(g, sweepUV(f, rr(0.3, 0.34, 0.1, 0.15, s * 0.43), false), D.carbon));
    add(g, sweepUV(f, rr(0.04, 0.1, 0.02, 0.17), false), D.cyan);
    add(g, sweepUV(f, rr(0.05, 0.36, 0.025, 0.18), false), D.glow);
    for (let el = e0 + 0.12; el < elTop - 0.05; el += 0.17) {
      if (Math.abs(el - 0.66) < 0.08 || Math.abs(el - 1.12) < 0.08) continue;
      placeBasis(add(g, rbox(1.15, 0.12, 0.22, 0.05, 2), D.ti), sP(el, az).addScaledVector(sN(el, az), 0.12), tAz(az), sN(el, az));
    }
    if (k !== 4) {
      const c = add(g, rbox(1.55, 0.75, 1.0, 0.25, 3), D.ti);
      placeBasis(c, sP(0.1, az).addScaledVector(sN(0.1, az), 0.42), tAz(az), sN(0.1, az));
    }
    if (k === 1) A.rail = sP(0.4, az).addScaledVector(sN(0.4, az), 0.3).addScaledVector(tAz(az), 0.43);
    if (k === 1) A.clamp = sP(0.1, az).addScaledVector(sN(0.1, az), 0.8);
    if (k === 3) A.lightCore = sP(0.9, az).addScaledVector(sN(0.9, az), 0.2);
  }
  // 两道纬环
  [0.66, 1.12].forEach((el, i) => {
    const f = fr(200, 0, 2 * Math.PI, (az) => [sP(el, az), sN(el, az), tEl(el, az)]);
    f.P.pop(); f.N.pop(); f.B.pop();
    add(g, sweepUV(f, rr(0.28, 0.8, 0.12, 0.14), true), D.shell);
    add(g, sweepUV(f, rr(0.03, 0.24, 0.012, 0.29), true), D.ti);
    if (i === 0) A.ring = sP(el, 2.6).addScaledVector(sN(el, 2.6), 0.3);
  });
  // 头顶核心
  const crown = new THREE.Group();
  crown.position.copy(sP(Math.PI / 2, 0)).add(V(0, 0.15, 0));
  g.add(crown);
  add(crown, new THREE.CylinderGeometry(2.45, 2.7, 0.6, 72), D.shell, [0, 0.1, 0]);
  add(crown, new THREE.CylinderGeometry(2.1, 2.1, 0.2, 72), D.ti, [0, 0.48, 0]);
  const dome = add(crown, new THREE.SphereGeometry(1.45, 64, 24, 0, Math.PI * 2, 0, Math.PI / 2), D.glass, [0, 0.56, 0]);
  dome.scale.y = 0.38;
  add(crown, new THREE.TorusGeometry(1.68, 0.055, 12, 96), D.cyan, [0, 0.6, 0], [Math.PI / 2, 0, 0]);
  add(crown, new THREE.TorusGeometry(1.68, 0.2, 12, 96), D.glow, [0, 0.6, 0], [Math.PI / 2, 0, 0]);
  for (let k = 0; k < 12; k++) {
    const a = (k / 12) * Math.PI * 2;
    add(crown, rbox(0.55, 0.08, 0.16, 0.03, 2), D.slot, [2.35 * Math.cos(a), 0.41, 2.35 * Math.sin(a)], [0, -a, 0]);
  }
  A.crown = crown.localToWorld(V(1.2, 0.7, 1.0));

  // 电极节点：纬环与经臂交点、头带上，以及头顶中心
  const nodeAt = (el, az, off, inset) => {
    const p = sP(el, az), n = sN(el, az);
    const o = node(g, p.clone().addScaledVector(n, off), n, az);
    electrode(g, p, n, inset);
    return o;
  };
  for (let k = 0; k < 8; k++) {
    const az = (k * Math.PI) / 4;
    nodeAt(0.66, az, 0.28, 0.55);
    nodeAt(1.12, az, 0.28, 0.55);
  }
  [0.38, 1.18, 1.98].forEach((az) => [az, -az].forEach((a) => nodeAt(0, a, 0.5, 0.6)));
  electrode(g, sP(Math.PI / 2, 0), UP, 0.55);
  A.node = sP(0.66, (3 * Math.PI) / 4).addScaledVector(sN(0.66, (3 * Math.PI) / 4), 0.8);
  A.node2 = sP(1.12, -Math.PI / 4).addScaledVector(sN(1.12, -Math.PI / 4), 0.8);
  A.pins = sP(0, 1.18).addScaledVector(sN(0, 1.18), -1.0);

  // 后部核心模块（放大器集成在内）
  const core = coreModule();
  core.group.rotation.x = -Math.PI / 2;
  core.group.position.set(0, -0.9, -SH.Bz + 0.2);
  g.add(core.group);

  // 两侧太阳穴模块 + 耳挂参考电极
  [1, -1].forEach((side) => {
    const az = side * Math.PI / 2;
    const p = sP(0, az).addScaledVector(sN(0, az), 0.45).add(V(0, -0.2, -0.3));
    const sp = sidePod(side);
    placeBasis(sp, p, V(0, 0, side), sN(0, az));
    // 局部 x 沿前后方向、y 沿外法向，于是局部 z 朝上
    g.add(sp);
    const a0 = V(side * 8.95, -1.9, -0.9), a1 = V(side * 9.0, -3.9, -2.0), a2 = V(side * 8.35, -5.5, -3.2);
    const curve = new THREE.CatmullRomCurve3([a0, a1, a2]);
    add(g, new THREE.TubeGeometry(curve, 48, 0.34, 20, false), D.shell);
    const n = V(side, 0.05, -0.32).normalize();
    const pad = new THREE.Group();
    pad.position.copy(a2);
    orientY(pad, n);
    g.add(pad);
    add(pad, new THREE.CylinderGeometry(0.85, 0.85, 0.5, 48), D.shell, [0, 0, 0]);
    add(pad, new THREE.CylinderGeometry(0.55, 0.55, 0.08, 48), D.ti, [0, 0.27, 0]);
    add(pad, new THREE.CylinderGeometry(0.12, 0.12, 0.03, 16), D.green, [0, 0.32, 0]);
    electrode(g, a2, n, 0.55);
    if (side > 0) { A.pod = sp.localToWorld(V(0, 1.3, 0.35)); A.ref = a2.clone().addScaledVector(n, 0.4); }
  });
  g.updateMatrixWorld(true);
  const cw = (k) => core.group.localToWorld(core.anchors[k].clone());
  Object.assign(A, { core: cw('fins'), coreRing: cw('ring'), knob: cw('knob'), leds: cw('leds'), usb: cw('usb'), coreBody: cw('body') });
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
    c.fillStyle = '#9DB2C7'; c.font = `400 40px ${FONT}`; c.fillText('头环已连接 · 信号良好', 26, 150);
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
  // 头环充电支架（台面右侧）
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

// ───────── 带肩部的人台（头模 + 肩） ─────────
function mannequin() {
  const g = bust();
  const pts = [[3.9, -12.6], [4.3, -14.0], [6.0, -15.3], [8.6, -16.4], [10.6, -17.6], [11.8, -19.2], [12.3, -21.0], [12.2, -23.5], [11.6, -26.5], [10.6, -29.5], [10.2, -31.0]];
  const prof = new THREE.SplineCurve(pts.map(([r, y]) => new THREE.Vector2(r, y))).getPoints(120);
  prof.push(new THREE.Vector2(0, -31.0));
  const sh = add(g, new THREE.LatheGeometry(prof, 160), MAT.head, [0, 0, -0.6]);
  sh.scale.set(1.55, 1, 0.85);
  sh.receiveShadow = true;
  return g;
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
  // 头环单独（透明底，用于标注图）
  headband() {
    const scene = new THREE.Scene();
    const hb = headband();
    hb.group.rotation.y = -Math.PI / 2 - 0.35;
    scene.add(hb.group);
    return { scene, anchors: toWorld(hb.group, hb.anchors), view: { dir: V(1, 0.62, 1), fov: 24 } };
  },
  // 头环戴在头模上（影棚）
  headbandHero() {
    const scene = new THREE.Scene();
    const face = -Math.PI / 2 - 0.25;
    const y = 30.5;
    const b = mannequin();
    b.position.y = y;
    b.rotation.y = face;
    b.traverse((o) => { o.userData.noFrame = true; }); // 只按头环取景，肩部可以出画
    scene.add(b);
    const hb = headband();
    hb.group.position.y = y;
    hb.group.rotation.y = face;
    scene.add(hb.group);
    return { scene, anchors: toWorld(hb.group, hb.anchors), studio: true, ground: 0, view: { dir: V(1, 0.42, 0.95), fov: 24, pad: 0.16, ratio: 0.9 } };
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
  // 整机：头模（台座上）戴头环，面前是平板；后方是总控系统
  system(d) {
    const scene = new THREE.Scene();
    const ui = UIs(d);
    const face = -Math.PI / 2;
    const plinthH = 98;
    add(scene, new THREE.CylinderGeometry(18, 19, 2.4, 96), D.whiteMatte, [0, 1.2, 0]).receiveShadow = true;
    add(scene, new THREE.CylinderGeometry(2.6, 3.4, plinthH - 12, 48), D.ti, [0, (plinthH - 12) / 2 + 2.4, 0]);
    const b = mannequin();
    b.position.y = plinthH + 17;
    b.rotation.y = face;
    scene.add(b);
    const hb = headband();
    hb.group.position.y = plinthH + 17;
    hb.group.rotation.y = face;
    scene.add(hb.group);
    const tab = tabletStand({ uiTex: ui.user });
    tab.group.position.set(-40, 0, 8);
    tab.group.rotation.y = 1.25;
    scene.add(tab.group);
    const ws = workstation({ uiTex: ui.monitor });
    ws.group.position.set(62, 0, -80);
    ws.group.rotation.y = -0.25;
    scene.add(ws.group);
    const anchors = {
      ...toWorld(hb.group, { headband: hb.anchors.crown, core: hb.anchors.core }),
      ...toWorld(tab.group, { tablet: tab.anchors.tablet }),
      ...toWorld(ws.group, { monitor: ws.anchors.monitor, start: ws.anchors.start, host: ws.anchors.host }),
    };
    return { scene, anchors, studio: true, ground: 0, view: { dir: V(1, 0.3, 1.2), fov: 24, pad: 0.05 } };
  },
};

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
  setGain(studio ? 6 : 1);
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
  const rim = new THREE.DirectionalLight(0xdfeaff, 0.8);
  rim.position.copy(sph.center).add(V(1.2 * R, 0.5 * R, -1.1 * R));
  rim.target.position.copy(sph.center);
  scene.add(rim, rim.target);
  if (studio) {
    scene.background = new THREE.Color(BG);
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
    const veil = new THREE.Mesh(new THREE.PlaneGeometry(40 * R, 40 * R), new THREE.MeshBasicMaterial({ color: BG, transparent: true, opacity: 0.86, depthWrite: false }));
    veil.rotation.x = -Math.PI / 2;
    veil.position.y = ground + 0.02;
    const shadow = new THREE.Mesh(new THREE.PlaneGeometry(40 * R, 40 * R), new THREE.ShadowMaterial({ opacity: 0.22 }));
    shadow.rotation.x = -Math.PI / 2;
    shadow.position.y = ground + 0.04;
    shadow.receiveShadow = true;
    for (const m of [mirror, veil, shadow]) { m.userData.noFrame = true; scene.add(m); }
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
  return { url: renderer.domElement.toDataURL('image/png'), w: W, h: H, anchors: out };
}

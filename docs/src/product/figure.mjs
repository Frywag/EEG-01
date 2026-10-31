// 佩戴者假人：坐姿（靠在护理椅上），头部用 sdf.mjs 的头模（电极帽贴合在它上面），加耳朵、颈部、针织上衣、长裤、手和鞋。
// 各部分用有符号距离函数描述，再用表面网格法转成光滑网格。坐标原点在坐面上两髋之间，面朝 +z，单位厘米。
import * as THREE from 'three';
import { sdEll, sdSeg, sdCone, smin, smax, noise3, headCore, EYES, EYE_R, surfaceNets } from './sdf.mjs';
import { V, phys, canvasTex } from './kit.mjs';

const deg = Math.PI / 180;

// ───────── 材质 ─────────
function knitTex() {
  // 平针织物：一列列 V 形线圈
  const t = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#707070'; g.fillRect(0, 0, w, h);
    const cw = 16, rh = 12;
    for (let x = 0; x < w; x += cw) {
      for (let y = 0; y < h; y += rh) {
        g.fillStyle = '#a8a8a8';
        g.beginPath(); g.ellipse(x + cw * 0.3, y + rh / 2, cw * 0.22, rh * 0.62, -0.55, 0, 7); g.fill();
        g.beginPath(); g.ellipse(x + cw * 0.7, y + rh / 2, cw * 0.22, rh * 0.62, 0.55, 0, 7); g.fill();
      }
      g.fillStyle = '#4a4a4a'; g.fillRect(x + cw - 1, 0, 2, h);
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  t.colorSpace = THREE.NoColorSpace;
  return t;
}
const KNIT = knitTex();
const F = {
  skin: phys(0xd4cbc2, { roughness: 0.52, clearcoat: 0.18, clearcoatRoughness: 0.45, sheen: 0.25, sheenColor: 0xffffff, sheenRoughness: 0.5 }),
  eye: phys(0xeceae6, { roughness: 0.15, clearcoat: 1, clearcoatRoughness: 0.03 }),
  top: phys(0x3e4a5a, { roughness: 0.9, bumpMap: KNIT, bumpScale: 0.9, roughnessMap: KNIT, sheen: 1, sheenColor: 0x8a9ab0, sheenRoughness: 0.55 }),
  iris: phys(0xd2cbc3, { roughness: 0.15, clearcoat: 1, clearcoatRoughness: 0.03 }),
  pupil: phys(0x8a837c, { roughness: 0.15, clearcoat: 1, clearcoatRoughness: 0.03 }),
  pants: phys(0x2a2d32, { roughness: 0.85, sheen: 0.6, sheenColor: 0x5a5f68, sheenRoughness: 0.6 }),
  shoe: phys(0x1b1c1f, { roughness: 0.45, clearcoat: 0.4, clearcoatRoughness: 0.3 }),
  sole: phys(0xe6e2dc, { roughness: 0.7 }),
};

// 按法线主方向投影出贴图坐标（针织纹理用）
function planarUV(geo, s = 0.55) {
  const p = geo.attributes.position, n = geo.attributes.normal, uv = new Float32Array(p.count * 2);
  for (let i = 0; i < p.count; i++) {
    const ax = Math.abs(n.getX(i)), ay = Math.abs(n.getY(i)), az = Math.abs(n.getZ(i));
    const [u, v] = ax > ay && ax > az ? [p.getZ(i), p.getY(i)] : ay > az ? [p.getX(i), p.getZ(i)] : [p.getX(i), p.getY(i)];
    uv[2 * i] = u * s; uv[2 * i + 1] = v * s;
  }
  geo.setAttribute('uv', new THREE.BufferAttribute(uv, 2));
  return geo;
}

// 耳朵（头模局部坐标）：略向后倾，外侧挖出耳甲腔
function ear(x, y, z) {
  const ax = Math.abs(x), c = Math.cos(14 * deg), s = Math.sin(14 * deg);
  const yy = y + 3.5, zz = z + 2.3;
  const y2 = yy * c - zz * s, z2 = yy * s + zz * c;
  let d = sdEll(ax, y2, z2, 6.75, 0, 0, 0.8, 3.0, 1.75);
  d = smax(d, -sdEll(ax, y2, z2, 7.5, -0.35, 0.25, 0.62, 2.1, 1.15), 0.35);
  d = smin(d, sdEll(ax, y2, z2, 6.9, -0.6, 1.25, 0.6, 0.75, 0.45), 0.4); // 耳屏
  return d;
}

const lerp3 = (a, b, t) => a.clone().lerp(b, t);
const arr = (v) => [v.x, v.y, v.z];

// pose：recline 靠背后仰角；pitch 头部低头角（相对竖直）；arms 'rest' 手放在扶手上
export function figure({ recline = 14 * deg, pitch = 7 * deg, yaw = 0, legs = true, armY = 23, armX = 23.5, seatFloor = 44, h = 0.12 } = {}) {
  const g = new THREE.Group();
  const P0 = V(0, 11, 0);
  const u = V(0, Math.cos(recline), -Math.sin(recline)), f = V(0, Math.sin(recline), Math.cos(recline));
  const T = (x, b, c) => P0.clone().add(V(x, 0, 0)).addScaledVector(u, b).addScaledVector(f, c);
  // 颈：从躯干颈根向前上方
  const NB = T(0, 50, -2.5);
  const nd = V(0, 1, 0.3).normalize();
  const HP = NB.clone().addScaledVector(nd, 7.8);
  const R = new THREE.Quaternion().setFromEuler(new THREE.Euler(pitch, yaw, 0, 'YXZ'));
  const headPos = HP.clone().sub(V(0, -8.5, -1.6).applyQuaternion(R));
  const Ri = R.clone().invert();
  const m = new THREE.Matrix4().compose(headPos, R, V(1, 1, 1)), mi = m.clone().invert();
  const e = mi.elements;
  const toHead = (x, y, z) => [e[0] * x + e[4] * y + e[8] * z + e[12], e[1] * x + e[5] * y + e[9] * z + e[13], e[2] * x + e[6] * y + e[10] * z + e[14]];
  const neckTop = V(0, -5, -1.6).applyMatrix4(m), neckBot = NB.clone().addScaledVector(nd, -6);
  // 领口：过颈根上方的斜面（前低后高），罗纹圈半径取该处颈部半径
  const CN = nd.clone().addScaledVector(f, -0.6).normalize();
  const CP = NB.clone().addScaledVector(nd, 1.0);
  const CR = 5.45;
  const torsoL = (x, y, z) => { const dx = x - P0.x, dy = y - P0.y, dz = z - P0.z; return [dx, dy * u.y + dz * u.z, dy * f.y + dz * f.z]; };

  // ── 皮肤：头、耳、颈 ──
  const skin = (x, y, z) => {
    const [a, b, c] = toHead(x, y, z);
    let d = smin(headCore(a, b, c), ear(a, b, c), 0.5);
    d = smin(d, sdCone(x, y, z, arr(neckTop), arr(neckBot), 4.45, 5.4), 3.0);
    const lb = torsoL(x, y, z)[1];
    return smax(d, 42 - lb, 0.5);
  };
  // ── 上衣：躯干、肩、上臂、前臂；圆领、袖口、下摆 ──
  const side = [1, -1].map((s) => {
    const S = T(s * 17.4, 43.4, -1.2);
    const E = V(s * armX, armY + 3.2, -5);
    const W = V(s * (armX + 0.3), armY + 3.4, 18);
    const fd = W.clone().sub(E).normalize();
    return { s, S, E, W, fd };
  });
  const top = (x, y, z) => {
    const [a, b, c] = torsoL(x, y, z);
    let d = sdEll(a, b, c, 0, 6, -0.5, 16.2, 10, 11.2);
    d = smin(d, sdEll(a, b, c, 0, 20, 0.6, 14.6, 11, 10.6), 6);
    d = smin(d, sdEll(a, b, c, 0, 34.5, 1.2, 16.4, 12, 11), 6);
    d = smin(d, sdSeg(Math.abs(a), b, c, 0, 45.5, -1.2, 13.2, 43.6, -1.2, 5.6), 6); // 肩
    d = smin(d, sdSeg(Math.abs(a), b, c, 0, 49.5, -2.6, 11.5, 45.4, -1.6, 4.4), 4); // 斜方肌
    for (const { S, E, W, fd } of side) {
      let arm = smin(sdCone(x, y, z, arr(S), arr(E), 5.3, 4.3), sdCone(x, y, z, arr(E), arr(W), 4.3, 3.2), 1.5);
      arm = smax(arm, (x - W.x) * fd.x + (y - W.y) * fd.y + (z - W.z) * fd.z + 1.2, 0.5); // 袖口
      d = smin(d, arm, 3.0);
    }
    // 颈部也包进上衣，再用前低后高的斜面切出圆领，领口加一圈罗纹
    d = smin(d, sdCone(x, y, z, arr(neckTop), arr(neckBot), 4.45, 5.4), 3.0);
    d -= 0.45 + 0.12 * noise3(x * 0.11, y * 0.26, z * 0.11); // 褶皱
    const px = x - CP.x, py = y - CP.y, pz = z - CP.z;
    const t = px * CN.x + py * CN.y + pz * CN.z;
    d = smax(d, t, 0.5);
    const rad = Math.hypot(px - CN.x * t, py - CN.y * t, pz - CN.z * t);
    d = smin(d, Math.hypot(rad - CR, t + 0.55) - 0.62, 0.35);
    return smax(d, -(b + 1.5), 0.8); // 下摆
  };
  // ── 长裤与鞋 ──
  const legPts = [1, -1].map((s) => ({ H: V(s * 9.4, 9.5, 2), K: V(s * 10.6, 12.5, 44), A: V(s * 11.2, -seatFloor + 13, 50) }));
  const pants = (x, y, z) => {
    const [a, b, c] = torsoL(x, y, z);
    let d = sdEll(a, b, c, 0, 5.5, -0.5, 16, 9.6, 11);
    for (const { H, K, A } of legPts) d = smin(d, smin(sdCone(x, y, z, arr(H), arr(K), 7.2, 5.3), sdCone(x, y, z, arr(K), arr(A), 4.9, 3.9), 2), 4);
    d -= 0.4;
    return smax(d, -(y - (-seatFloor + 10.5)), 0.6);
  };
  const shoes = (x, y, z) => {
    let d = 1e9;
    for (const { A } of legPts) {
      let s = sdEll(x, y, z, A.x, -seatFloor + 4.6, A.z + 6.5, 4.6, 4.2, 12.5);
      s = smin(s, sdCone(x, y, z, [A.x, -seatFloor + 4, A.z - 1], [A.x, A.y + 1, A.z - 0.5], 4.6, 4.3), 2);
      d = Math.min(d, s);
    }
    return smax(d, -(y + seatFloor), 0.3);
  };
  // ── 手：手掌朝下搭在扶手上，四指在扶手前端自然下垂，拇指在内侧 ──
  const hands = (x, y, z) => {
    let d = 1e9;
    for (const { s, W, fd } of side) {
      const C = W.clone().addScaledVector(fd, 5.2);
      let hnd = sdEll(x, y, z, C.x, C.y - 0.5, C.z, 3.9, 1.45, 4.6); // 手掌
      hnd = smin(hnd, sdCone(x, y, z, arr(W.clone().addScaledVector(fd, -3)), arr(W.clone().addScaledVector(fd, 1.5).add(V(0, -0.3, 0))), 2.55, 2.3), 1.2); // 手腕
      [[-2.55, 0.86, 0.85], [-0.85, 0.94, 1.0], [0.85, 0.9, 0.95], [2.45, 0.78, 0.75]].forEach(([dx, r, k]) => {
        const K = C.clone().add(V(s * dx, -0.35, 0)).addScaledVector(fd, 3.9);
        const M1 = K.clone().addScaledVector(fd, 3.6 * k).add(V(0, -0.5, 0));
        const M2 = M1.clone().addScaledVector(fd, 1.9 * k).add(V(0, -1.6, 0));
        const tip = M2.clone().addScaledVector(fd, 0.6 * k).add(V(0, -1.7 * k, 0));
        hnd = smin(hnd, Math.min(sdCone(x, y, z, arr(K), arr(M1), r, r * 0.92), sdCone(x, y, z, arr(M1), arr(M2), r * 0.92, r * 0.84), sdCone(x, y, z, arr(M2), arr(tip), r * 0.84, r * 0.74)), 0.35);
      });
      hnd = smin(hnd, sdCone(x, y, z, [W.x - s * 2.4, W.y - 0.5, W.z + 2.6], [W.x - s * 3.9, W.y - 1.0, W.z + 6.4], 1.15, 0.95), 0.8); // 拇指
      hnd = smin(hnd, sdCone(x, y, z, [W.x - s * 3.9, W.y - 1.0, W.z + 6.4], [W.x - s * 4.3, W.y - 1.6, W.z + 9.0], 0.95, 0.82), 0.3);
      d = Math.min(d, hnd);
    }
    return d;
  };
  const box = (pts, pad) => {
    const b = new THREE.Box3().setFromPoints(pts);
    return [arr(b.min.subScalar(pad)), arr(b.max.addScalar(pad))];
  };
  const mesh = (sdf, [lo, hi], step, mat, uv) => {
    const geo = surfaceNets(sdf, lo, hi, step);
    if (uv) planarUV(geo, uv);
    const o = new THREE.Mesh(geo, mat);
    o.castShadow = o.receiveShadow = true;
    g.add(o);
    return o;
  };
  const headPts = [];
  for (const sx of [-9, 9]) for (const sy of [-18, 12]) for (const sz of [-12, 12]) headPts.push(V(sx, sy, sz).applyMatrix4(m));
  mesh(skin, box([...headPts, NB, T(0, 42, 0)], 1), h, F.skin);
  mesh(top, box([T(-23, -3, 0), T(23, 62, 0), T(0, 30, -14), T(0, 30, 14), ...side.flatMap((q) => [q.S, q.E, q.W])], 7), 0.34, F.top, 0.1);
  mesh(hands, box(side.flatMap((q) => [q.W, q.W.clone().addScaledVector(q.fd, 17)]), 5), 0.11, F.skin);
  if (legs) {
    mesh(pants, box([T(-18, -2, -12), T(18, 15, 12), ...legPts.flatMap((q) => [q.H, q.K, q.A])], 9), 0.45, F.pants);
    mesh(shoes, box(legPts.flatMap((q) => [q.A, q.A.clone().add(V(0, -14, 20))]), 6), 0.3, F.shoe);
  }
  // 眼球：浅色亮面，虹膜是一圈略深的浅灰，目光略向下看屏幕
  const look = new THREE.Quaternion().setFromEuler(new THREE.Euler(Math.PI / 2 + 0.16, 0, 0));
  for (const c of EYES) {
    const eye = new THREE.Group();
    eye.position.copy(V(...c).applyMatrix4(m));
    eye.quaternion.copy(R).multiply(look);
    g.add(eye);
    eye.add(new THREE.Mesh(new THREE.SphereGeometry(EYE_R, 64, 40), F.eye));
    eye.add(new THREE.Mesh(new THREE.SphereGeometry(EYE_R + 0.004, 64, 12, 0, Math.PI * 2, 0, 0.5), F.iris));
  }
  return { group: g, head: { pos: headPos, quat: R }, headMatrix: m, points: { NB, chest: T(0, 36, 11), lap: V(0, 14, 30), hands: side.map((q) => q.W.clone().addScaledVector(q.fd, 8)) } };
}

export { F as FIGURE_MAT };

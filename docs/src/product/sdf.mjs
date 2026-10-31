// 有符号距离函数（SDF）工具：基本形体、平滑并集、头模，以及把任意 SDF 转成网格的表面网格法（surface nets）。
// 头模给电极帽贴合用（devices.mjs），也是佩戴者假人的头部（figure.mjs）。单位为厘米，y 轴向上，面朝 +z。
import * as THREE from 'three';

const V = (x, y, z) => new THREE.Vector3(x, y, z);

// ───────── 基本形体 ─────────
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
// 两端半径不同的圆锥胶囊（a 端半径 r1，b 端半径 r2）
function sdCone(x, y, z, a, b, r1, r2) {
  const bax = b[0] - a[0], bay = b[1] - a[1], baz = b[2] - a[2];
  const pax = x - a[0], pay = y - a[1], paz = z - a[2];
  const l2 = bax * bax + bay * bay + baz * baz, rr = r1 - r2, a2 = l2 - rr * rr, il2 = 1 / l2;
  const yy = pax * bax + pay * bay + paz * baz, zz = yy - l2;
  const cx = pax * l2 - bax * yy, cy = pay * l2 - bay * yy, cz = paz * l2 - baz * yy;
  const x2 = cx * cx + cy * cy + cz * cz, y2 = yy * yy * l2, z2 = zz * zz * l2;
  const k = Math.sign(rr) * rr * rr * x2;
  if (Math.sign(zz) * a2 * z2 > k) return Math.sqrt(x2 + z2) * il2 - r2;
  if (Math.sign(yy) * a2 * y2 < k) return Math.sqrt(x2 + y2) * il2 - r1;
  return (Math.sqrt(x2 * a2 * il2) + yy * rr) * il2 - r1;
}
// 平滑的值噪声，返回 -1 到 1（衣物褶皱用）
function hash3(i, j, k) {
  let h = Math.imul(i, 374761393) ^ Math.imul(j, 668265263) ^ Math.imul(k, 1440662683);
  h = Math.imul(h ^ (h >>> 13), 1274126177);
  return ((h ^ (h >>> 16)) >>> 0) / 4294967295;
}
function noise3(x, y, z) {
  const i = Math.floor(x), j = Math.floor(y), k = Math.floor(z);
  const fx = x - i, fy = y - j, fz = z - k;
  const u = fx * fx * (3 - 2 * fx), v = fy * fy * (3 - 2 * fy), w = fz * fz * (3 - 2 * fz);
  const L = (a, b, t) => a + (b - a) * t;
  const c = (di, dj, dk) => hash3(i + di, j + dj, k + dk);
  return 2 * L(L(L(c(0, 0, 0), c(1, 0, 0), u), L(c(0, 1, 0), c(1, 1, 0), u), v), L(L(c(0, 0, 1), c(1, 0, 1), u), L(c(0, 1, 1), c(1, 1, 1), u), v), w) - 1;
}
const smin = (a, b, k) => { const h = Math.max(k - Math.abs(a - b), 0) / k; return Math.min(a, b) - h * h * k * 0.25; };
const smax = (a, b, k) => -smin(-a, -b, k);

// ───────── 头模 ─────────
// 颅顶、面部、下颌决定电极帽的贴合面；眼、鼻、唇、下巴只在面部，不影响帽子
function headCore(x, y, z) {
  const ax = Math.abs(x);
  let d = sdEll(x, y, z, 0, 1.6, -0.9, 7.4, 9.1, 9.7); // 颅顶
  d = smin(d, sdEll(x, y, z, 0, -3.4, 2.0, 5.9, 7.6, 7.0), 3.4); // 面部
  d = smin(d, sdEll(x, y, z, 0, -9.0, 4.0, 4.2, 3.3, 4.2), 2.8); // 下颌
  d = smin(d, sdEll(ax, y, z, 4.2, -2.6, 5.0, 2.3, 1.6, 2.4), 2.4); // 颧骨
  d = smin(d, sdEll(ax, y, z, 4.9, -8.2, 0.6, 1.3, 2.6, 2.6), 2.6); // 下颌角
  d = smin(d, sdEll(x, y, z, 0, -10.5, 6.6, 2.0, 1.5, 1.5), 1.6); // 下巴
  d = smin(d, sdEll(x, y, z, 0, 0.55, 6.8, 5.2, 1.25, 2.1), 2.0); // 眉弓
  d = smin(d, sdEll(ax, y, z, 4.5, -6.4, 3.4, 2.0, 3.2, 2.8), 2.6); // 咬肌，下半脸宽一些
  // 眼：浅眼窝里嵌眼球（眼球另做网格），上眼睑盖住眼球上缘，下眼睑一道细棱
  const ex = 3.05, ey = -1.25;
  d = smax(d, -sdEll(ax, y, z, ex, ey + 0.05, 8.2, 1.8, 1.08, 1.0), 0.9);
  d = smin(d, sdEll(ax, y + 0.06 * (ax - ex), z, ex, ey + 0.86, 7.62, 1.66, 0.52, 0.86), 0.35); // 上眼睑
  d = smin(d, sdEll(ax, y - 0.05 * (ax - ex), z, ex, ey - 0.8, 7.45, 1.45, 0.32, 0.66), 0.3); // 下眼睑
  // 鼻：鼻梁细、鼻尖圆、两侧鼻翼、鼻孔
  d = smin(d, sdCone(x, y, z, [0, -0.6, 8.55], [0, -4.25, 9.95], 0.55, 0.85), 1.0);
  d = smin(d, sdEll(x, y, z, 0, -4.55, 9.75, 0.76, 0.72, 0.75), 0.7);
  d = smin(d, sdEll(ax, y, z, 0.95, -4.95, 8.95, 0.5, 0.46, 0.56), 0.55);
  d = smax(d, -sdEll(ax, y, z, 0.55, -5.3, 9.3, 0.34, 0.28, 0.5), 0.32);
  // 唇：上下唇之间留一道自然的唇缝，再和面部平滑相接
  const lips = smin(sdEll(x, y, z, 0, -6.95, 8.15, 1.5, 0.5, 0.72), sdEll(x, y, z, 0, -7.8, 7.98, 1.32, 0.58, 0.72), 0.16);
  d = smin(d, lips, 0.7);
  d = smax(d, -sdEll(x, y, z, 0, -6.05, 9.05, 0.32, 0.55, 0.22), 0.3); // 人中
  return d;
}
// 眼球（单独的网格，亮一点）：中心和半径
const EYES = [[3.05, -1.2, 6.88], [-3.05, -1.2, 6.88]];
const EYE_R = 1.1;
function headSdf(x, y, z) {
  const d = smin(headCore(x, y, z), sdCapsule(x, y, z, -7, -24, -1.2, 4.5), 3.4); // 颈
  return smax(d, -(y + 17), 0.6); // 颈部平切
}
// 头模局部坐标里的旋转中心（射线起点）
const HC = V(0, -2.5, 0);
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

// ───────── 表面网格法：在规则网格上取 SDF 的零等值面 ─────────
// 先在粗网格上求值，只在靠近表面的粗格子里细分求值；每个跨表面的格子放一个顶点，再沿梯度投影到表面上
function surfaceNets(f, [x0, y0, z0], [x1, y1, z1], h) {
  const nx = Math.ceil((x1 - x0) / h) + 1, ny = Math.ceil((y1 - y0) / h) + 1, nz = Math.ceil((z1 - z0) / h) + 1;
  const F = new Float32Array(nx * ny * nz);
  const id = (i, j, k) => i + nx * (j + ny * k);
  // 粗网格：步长 4h
  const S = 4, cx = Math.ceil((nx - 1) / S) + 1, cy = Math.ceil((ny - 1) / S) + 1, cz = Math.ceil((nz - 1) / S) + 1;
  const G = new Float32Array(cx * cy * cz);
  for (let k = 0; k < cz; k++) for (let j = 0; j < cy; j++) for (let i = 0; i < cx; i++) G[i + cx * (j + cy * k)] = f(x0 + i * S * h, y0 + j * S * h, z0 + k * S * h);
  const band = S * h * 4;
  for (let K = 0; K < cz - 1; K++) for (let J = 0; J < cy - 1; J++) for (let I = 0; I < cx - 1; I++) {
    let near = false, sum = 0;
    for (let c = 0; c < 8; c++) {
      const g = G[(I + (c & 1)) + cx * ((J + ((c >> 1) & 1)) + cy * (K + (c >> 2)))];
      sum += g;
      if (Math.abs(g) < band) near = true;
    }
    const fill = sum < 0 ? -band : band;
    for (let k = K * S; k <= Math.min(K * S + S, nz - 1); k++) for (let j = J * S; j <= Math.min(J * S + S, ny - 1); j++) for (let i = I * S; i <= Math.min(I * S + S, nx - 1); i++) {
      const n = id(i, j, k);
      if (near) F[n] = f(x0 + i * h, y0 + j * h, z0 + k * h);
      else if (F[n] === 0) F[n] = fill;
    }
  }
  // 每个跨表面的格子放一个顶点（各棱上零点的平均）
  const cell = new Int32Array((nx - 1) * (ny - 1) * (nz - 1)).fill(-1);
  const cid = (i, j, k) => i + (nx - 1) * (j + (ny - 1) * k);
  const pos = [];
  const E = [[0, 1], [2, 3], [4, 5], [6, 7], [0, 2], [1, 3], [4, 6], [5, 7], [0, 4], [1, 5], [2, 6], [3, 7]];
  const val = new Float32Array(8);
  for (let k = 0; k < nz - 1; k++) for (let j = 0; j < ny - 1; j++) for (let i = 0; i < nx - 1; i++) {
    let neg = 0;
    for (let c = 0; c < 8; c++) { val[c] = F[id(i + (c & 1), j + ((c >> 1) & 1), k + (c >> 2))]; if (val[c] < 0) neg++; }
    if (neg === 0 || neg === 8) continue;
    let sx = 0, sy = 0, sz = 0, m = 0;
    for (const [a, b] of E) {
      if ((val[a] < 0) === (val[b] < 0)) continue;
      const t = val[a] / (val[a] - val[b]);
      sx += (a & 1) + t * ((b & 1) - (a & 1)); sy += ((a >> 1) & 1) + t * (((b >> 1) & 1) - ((a >> 1) & 1)); sz += (a >> 2) + t * ((b >> 2) - (a >> 2));
      m++;
    }
    cell[cid(i, j, k)] = pos.length / 3;
    pos.push(x0 + (i + sx / m) * h, y0 + (j + sy / m) * h, z0 + (k + sz / m) * h);
  }
  // 每条跨表面的网格棱，连接周围四个格子的顶点成四边形（三角化放到最后）
  const quads = [];
  const quad = (a, b, c, d) => { if (a >= 0 && b >= 0 && c >= 0 && d >= 0) quads.push(a, b, c, d); };
  for (let k = 0; k < nz; k++) for (let j = 0; j < ny; j++) for (let i = 0; i < nx; i++) {
    const a = F[id(i, j, k)];
    if (i < nx - 1 && j > 0 && k > 0 && (a < 0) !== (F[id(i + 1, j, k)] < 0))
      quad(cell[cid(i, j - 1, k - 1)], cell[cid(i, j, k - 1)], cell[cid(i, j, k)], cell[cid(i, j - 1, k)]);
    if (j < ny - 1 && i > 0 && k > 0 && (a < 0) !== (F[id(i, j + 1, k)] < 0))
      quad(cell[cid(i - 1, j, k - 1)], cell[cid(i, j, k - 1)], cell[cid(i, j, k)], cell[cid(i - 1, j, k)]);
    if (k < nz - 1 && i > 0 && j > 0 && (a < 0) !== (F[id(i, j, k + 1)] < 0))
      quad(cell[cid(i - 1, j - 1, k)], cell[cid(i, j - 1, k)], cell[cid(i, j, k)], cell[cid(i - 1, j, k)]);
  }
  // 顶点投影到表面，法线取梯度
  const nrm = new Float32Array(pos.length), e = h * 0.15;
  for (let v = 0; v < pos.length; v += 3) {
    let x = pos[v], y = pos[v + 1], z = pos[v + 2], gx = 0, gy = 0, gz = 0;
    for (let it = 0; it < 3; it++) {
      const d = f(x, y, z);
      gx = f(x + e, y, z) - f(x - e, y, z); gy = f(x, y + e, z) - f(x, y - e, z); gz = f(x, y, z + e) - f(x, y, z - e);
      const g2 = (gx * gx + gy * gy + gz * gz) / (4 * e * e);
      if (g2 < 1e-8) break;
      const s = Math.max(-0.5 * h, Math.min(0.5 * h, d / g2)) / (2 * e);
      if (it < 2) { x -= gx * s; y -= gy * s; z -= gz * s; }
    }
    pos[v] = x; pos[v + 1] = y; pos[v + 2] = z;
    const l = Math.hypot(gx, gy, gz) || 1;
    nrm[v] = gx / l; nrm[v + 1] = gy / l; nrm[v + 2] = gz / l;
  }
  // 三角化：每个四边形取两种对角线中与表面法线更一致的一种；每个三角形的绕向按法线方向定（双面材质靠绕向判断正反面）
  const idx = [];
  const tri = (a, b, c) => {
    const ux = pos[3 * b] - pos[3 * a], uy = pos[3 * b + 1] - pos[3 * a + 1], uz = pos[3 * b + 2] - pos[3 * a + 2];
    const vx = pos[3 * c] - pos[3 * a], vy = pos[3 * c + 1] - pos[3 * a + 1], vz = pos[3 * c + 2] - pos[3 * a + 2];
    const tx = uy * vz - uz * vy, ty = uz * vx - ux * vz, tz = ux * vy - uy * vx, l = Math.hypot(tx, ty, tz) || 1e-12;
    const mx = nrm[3 * a] + nrm[3 * b] + nrm[3 * c], my = nrm[3 * a + 1] + nrm[3 * b + 1] + nrm[3 * c + 1], mz = nrm[3 * a + 2] + nrm[3 * b + 2] + nrm[3 * c + 2];
    return (tx * mx + ty * my + tz * mz) / (l * (Math.hypot(mx, my, mz) || 1));
  };
  const emit = (a, b, c, sc) => { if (sc >= 0) idx.push(a, b, c); else idx.push(a, c, b); };
  for (let q = 0; q < quads.length; q += 4) {
    const [a, b, c, d] = [quads[q], quads[q + 1], quads[q + 2], quads[q + 3]];
    const s1 = [tri(a, b, c), tri(a, c, d)], s2 = [tri(a, b, d), tri(b, c, d)];
    // 同一四边形里两个三角形应同向；取两个三角形法线一致性更好的切法
    const k1 = Math.min(Math.abs(s1[0]), Math.abs(s1[1])) * (Math.sign(s1[0]) === Math.sign(s1[1]) ? 1 : -1);
    const k2 = Math.min(Math.abs(s2[0]), Math.abs(s2[1])) * (Math.sign(s2[0]) === Math.sign(s2[1]) ? 1 : -1);
    if (k1 >= k2) { emit(a, b, c, s1[0]); emit(a, c, d, s1[1]); } else { emit(a, b, d, s2[0]); emit(b, c, d, s2[1]); }
  }
  const geo = new THREE.BufferGeometry();
  geo.setAttribute('position', new THREE.Float32BufferAttribute(pos, 3));
  geo.setAttribute('normal', new THREE.Float32BufferAttribute(nrm, 3));
  geo.setIndex(idx);
  return geo;
}

export { sdEll, sdCapsule, sdSeg, sdCone, smin, smax, noise3, headCore, headSdf, headHit, headNormal, HC, EYES, EYE_R, surfaceNets };

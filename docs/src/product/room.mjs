// 使用场景：安静、偏家居感的高端病房 / 康复室。浅橡木地板、暖白墙面、胡桃木格栅墙、窗边纱帘，
// 中间是一张护理躺椅，旁边一张小边桌（水杯、小盆栽），墙角一棵落地绿植。单位为厘米，y 轴向上。
import * as THREE from 'three';
import { V, phys, add, rbox, slab, canvasTex, rng } from './kit.mjs';

// ───────── 贴图 ─────────
function oakTex() {
  const r = rng(11);
  const t = canvasTex(1024, 1024, (g, w, h) => {
    const pw = w / 8; // 八条地板，每条约 18 厘米
    for (let i = 0; i < 8; i++) {
      const base = 196 + r() * 22;
      let y = -r() * h;
      while (y < h) {
        const len = h * (0.55 + r() * 0.5);
        const tone = base + (r() - 0.5) * 14;
        g.fillStyle = `rgb(${tone},${tone * 0.82},${tone * 0.62})`;
        g.fillRect(i * pw, y, pw, len);
        for (let k = 0; k < 26; k++) {
          const x = i * pw + r() * pw, a = 0.04 + r() * 0.08;
          g.strokeStyle = `rgba(120,80,45,${a})`; g.lineWidth = 0.6 + r() * 1.6;
          g.beginPath(); g.moveTo(x, y); g.bezierCurveTo(x + (r() - 0.5) * 8, y + len / 3, x + (r() - 0.5) * 8, y + (2 * len) / 3, x + (r() - 0.5) * 6, y + len); g.stroke();
        }
        g.fillStyle = 'rgba(70,45,25,0.35)'; g.fillRect(i * pw, y, pw, 1.5);
        y += len;
      }
      g.fillStyle = 'rgba(70,45,25,0.3)'; g.fillRect(i * pw, 0, 1.5, h);
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  return t;
}
function walnutTex() {
  const r = rng(5);
  const t = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#6a4a33'; g.fillRect(0, 0, w, h);
    for (let k = 0; k < 160; k++) {
      const x = r() * w;
      g.strokeStyle = `rgba(${r() < 0.5 ? '40,24,14' : '140,100,70'},${0.08 + r() * 0.12})`; g.lineWidth = 0.6 + r() * 2;
      g.beginPath(); g.moveTo(x, 0); g.bezierCurveTo(x + (r() - 0.5) * 20, h / 3, x + (r() - 0.5) * 20, (2 * h) / 3, x + (r() - 0.5) * 10, h); g.stroke();
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  return t;
}
function bucleTex() {
  const r = rng(3);
  const t = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#9a9a9a'; g.fillRect(0, 0, w, h);
    for (let k = 0; k < 9000; k++) {
      const v = 110 + r() * 110;
      g.fillStyle = `rgba(${v},${v},${v},0.6)`;
      g.beginPath(); g.arc(r() * w, r() * h, 1 + r() * 2.2, 0, 7); g.fill();
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  t.repeat.set(3, 3);
  t.colorSpace = THREE.NoColorSpace;
  return t;
}
const OAK = oakTex(), WAL = walnutTex(), BUC = bucleTex();
const M = {
  oak: phys(0xffffff, { map: OAK, roughness: 0.5, clearcoat: 0.3, clearcoatRoughness: 0.35, side: THREE.FrontSide }),
  plaster: phys(0xe9e3da, { roughness: 0.95, side: THREE.FrontSide }),
  walnut: phys(0xffffff, { map: WAL, roughness: 0.45, clearcoat: 0.5, clearcoatRoughness: 0.25 }),
  slat: phys(0xffffff, { map: WAL, roughness: 0.55 }),
  fabric: phys(0xc9c0b4, { roughness: 0.95, bumpMap: BUC, bumpScale: 1.4, sheen: 0.8, sheenColor: 0xf3ede4, sheenRoughness: 0.6 }),
  fabricDark: phys(0x8e857a, { roughness: 0.95, bumpMap: BUC, bumpScale: 1.2, sheen: 0.6, sheenColor: 0xd8d0c4 }),
  bronze: phys(0x5a4a3a, { metalness: 1, roughness: 0.35 }),
  base: phys(0x24262a, { roughness: 0.6 }),
  ceramic: phys(0xece8e2, { roughness: 0.6, clearcoat: 0.3 }),
  soil: phys(0x2e2620, { roughness: 1 }),
  leaf: phys(0x4f7a46, { roughness: 0.55, clearcoat: 0.3, clearcoatRoughness: 0.4 }),
  leafDark: phys(0x3a5f36, { roughness: 0.55, clearcoat: 0.3, clearcoatRoughness: 0.4 }),
  stem: phys(0x5b4a35, { roughness: 0.8 }),
  glass: phys(0xf4f8fb, { roughness: 0.04, transparent: true, opacity: 0.22, clearcoat: 1, depthWrite: false }),
  water: phys(0xdcebf3, { roughness: 0.02, transparent: true, opacity: 0.28, depthWrite: false }),
  sheer: phys(0xf7f3ec, { roughness: 1, transparent: true, opacity: 0.72, side: THREE.DoubleSide, depthWrite: false }),
  outside: new THREE.MeshBasicMaterial({ color: 0xfff8ee, toneMapped: false }),
  cove: new THREE.MeshBasicMaterial({ color: 0xffe2b8, toneMapped: false }),
};

// ───────── 房间：地面、两面墙（远处侧墙 x = farX，后墙 z = backZ） ─────────
export function room({ farX = 165, backZ = -170, frontZ = 215 } = {}) {
  const g = new THREE.Group();
  OAK.repeat.set(4, 4);
  const floor = add(g, new THREE.PlaneGeometry(720, 720), M.oak, [0, 0, 0], [-Math.PI / 2, 0, Math.PI / 2]);
  floor.receiveShadow = true;
  // 远处侧墙（朝 -x）：暖白墙面，中间一段胡桃木格栅，顶部暗藏灯带
  const wall = add(g, new THREE.PlaneGeometry(720, 320), M.plaster, [farX, 160, 0], [0, -Math.PI / 2, 0]);
  wall.receiveShadow = true;
  const z0 = -150, z1 = 120;
  for (let z = z0; z <= z1; z += 4.2) {
    const s = add(g, rbox(1.8, 262, 2.6, 0.5, 2), M.slat, [farX - 1.3, 131, z]);
    s.receiveShadow = true;
  }
  add(g, rbox(3, 2, z1 - z0 + 8, 0.4, 2), M.base, [farX - 2.2, 263, (z0 + z1) / 2]);
  add(g, new THREE.PlaneGeometry(z1 - z0, 1.2), M.cove, [farX - 3.75, 261.5, (z0 + z1) / 2], [0, -Math.PI / 2, 0]);
  // 踢脚线
  add(g, rbox(1.2, 8, 720, 0.3, 2), M.plaster, [farX - 0.6, 4, 0]);
  // 后墙（朝 +z）：一扇落地窗，挂纱帘
  const back = new THREE.Group();
  back.position.set(0, 0, backZ);
  g.add(back);
  const ww = 150, wx = -40;
  const shape = new THREE.Shape();
  shape.moveTo(-360, 0); shape.lineTo(360, 0); shape.lineTo(360, 320); shape.lineTo(-360, 320); shape.closePath();
  const hole = new THREE.Path();
  hole.moveTo(wx - ww / 2, 20); hole.lineTo(wx + ww / 2, 20); hole.lineTo(wx + ww / 2, 250); hole.lineTo(wx - ww / 2, 250); hole.closePath();
  shape.holes.push(hole);
  add(back, new THREE.ShapeGeometry(shape), M.plaster).receiveShadow = true;
  add(back, new THREE.PlaneGeometry(ww, 230), M.outside, [wx, 135, -12]);
  // 纱帘：竖向褶皱
  const cg = new THREE.PlaneGeometry(ww * 0.75, 250, 120, 1);
  const p = cg.attributes.position;
  for (let i = 0; i < p.count; i++) p.setZ(i, 3.2 * Math.sin(p.getX(i) * 0.42) + 1.6 * Math.sin(p.getX(i) * 1.13 + 1));
  cg.computeVertexNormals();
  add(back, cg, M.sheer, [wx - ww * 0.3, 134, 6]);
  // 前墙（朝 -z）：大落地窗，纱帘半拉
  const front = new THREE.Group();
  front.position.set(0, 0, frontZ);
  front.rotation.y = Math.PI;
  g.add(front);
  const fw = 190, fx = 30; // 前墙局部坐标里 x 取反
  const fs = new THREE.Shape();
  fs.moveTo(-360, 0); fs.lineTo(360, 0); fs.lineTo(360, 320); fs.lineTo(-360, 320); fs.closePath();
  const fh = new THREE.Path();
  fh.moveTo(fx - fw / 2, 12); fh.lineTo(fx + fw / 2, 12); fh.lineTo(fx + fw / 2, 262); fh.lineTo(fx - fw / 2, 262); fh.closePath();
  fs.holes.push(fh);
  add(front, new THREE.ShapeGeometry(fs), M.plaster).receiveShadow = true;
  add(front, new THREE.PlaneGeometry(fw, 250), M.outside, [fx, 137, -14]);
  // 窗框（细黑框，竖向分格）
  [[fx - fw / 2, 0], [fx + fw / 2, 0], [fx, 0]].forEach(([x]) => add(front, rbox(2.4, 250, 4, 0.4, 2), M.base, [x, 137, -2]));
  add(front, rbox(fw + 2.4, 2.4, 4, 0.4, 2), M.base, [fx, 12, -2]);
  add(front, rbox(fw + 2.4, 2.4, 4, 0.4, 2), M.base, [fx, 262, -2]);
  const cg2 = new THREE.PlaneGeometry(fw * 0.42, 262, 140, 1);
  const p2 = cg2.attributes.position;
  for (let i = 0; i < p2.count; i++) p2.setZ(i, 3.4 * Math.sin(p2.getX(i) * 0.45) + 1.4 * Math.sin(p2.getX(i) * 1.21 + 2));
  cg2.computeVertexNormals();
  add(front, cg2, M.sheer, [fx + fw * 0.33, 136, 7]);
  return { group: g, window: V(wx, 135, backZ), frontWindow: V(-fx, 137, frontZ) };
}

// ───────── 护理躺椅：椅面中心在 (0, seatY, 0)，面朝 +z，靠背后仰 recline ─────────
export function chair({ recline = 0.24, seatY = 44, pelvis = V(0, 53, 0), armTop = 64.6 } = {}) {
  const g = new THREE.Group();
  const u = V(0, Math.cos(recline), -Math.sin(recline)), f = V(0, Math.sin(recline), Math.cos(recline));
  const T = (x, b, c) => pelvis.clone().add(V(x, 0, 0)).addScaledVector(u, b).addScaledVector(f, c);
  add(g, rbox(52, 8, 52, 2, 3), M.base, [0, 4, -2]);
  add(g, rbox(64, 30, 68, 6, 5), M.fabric, [0, 23, 0]);
  add(g, rbox(55, 12, 64, 5, 5), M.fabric, [0, seatY - 6, 3]);
  // 靠背与头枕
  const bk = add(g, rbox(56, 76, 15, 6, 6), M.fabric);
  bk.position.copy(T(0, 34, -19.5)); bk.rotation.x = -recline;
  const hr = add(g, rbox(38, 17, 10, 4.8, 6), M.fabric);
  hr.position.copy(T(0, 73, -15.5)); hr.rotation.x = -recline;
  // 靠背外壳：胡桃木，包住靠背的背面和两侧，上沿托住头枕
  const sh = add(g, rbox(60, 84, 4, 2, 5), M.walnut);
  sh.position.copy(T(0, 38, -28.5)); sh.rotation.x = -recline;
  [1, -1].forEach((s) => {
    const w = add(g, rbox(3, 80, 16, 1.4, 4), M.walnut);
    w.position.copy(T(s * 29.5, 37, -21)); w.rotation.x = -recline;
  });
  const hs = add(g, rbox(6, 30, 4, 1.8, 4), M.bronze);
  hs.position.copy(T(0, 70, -24.5)); hs.rotation.x = -recline;
  // 扶手：布面 + 胡桃木扶手面 + 外侧胡桃木条
  [1, -1].forEach((s) => {
    const x = s * 33;
    add(g, rbox(11, armTop - 1.8 - 34, 70, 4, 4), M.fabric, [x, (armTop - 1.8 + 34) / 2, 1]);
    add(g, slab(12.4, 68, 1.8, 4.5, 0.6, 6), M.walnut, [x, armTop - 1.8, 2]);
    add(g, rbox(1.2, 22, 66, 0.5, 2), M.walnut, [x + s * 5.9, 24, 1]);
  });
  return { group: g };
}

// ───────── 边桌：胡桃木圆桌面、古铜色立柱，桌上一杯水和一小盆植物 ─────────
// 叶片：两段弧围成的长卵形，沿中脉对折、沿长度方向下弯
const leafGeos = new Map();
function leafGeo(L, W) {
  const key = `${L}|${W}`;
  if (leafGeos.has(key)) return leafGeos.get(key);
  const s = new THREE.Shape();
  s.moveTo(0, 0);
  s.bezierCurveTo(L * 0.25, W * 0.62, L * 0.75, W * 0.55, L, 0);
  s.bezierCurveTo(L * 0.75, -W * 0.55, L * 0.25, -W * 0.62, 0, 0);
  const g = new THREE.ShapeGeometry(s, 16);
  const p = g.attributes.position;
  for (let i = 0; i < p.count; i++) {
    const x = p.getX(i), y = p.getY(i);
    p.setZ(i, 0.22 * Math.abs(y) - 0.18 * L * (x / L) ** 2);
  }
  g.computeVertexNormals();
  leafGeos.set(key, g);
  return g;
}
function leaves(parent, center, n, size, seed, mats = [M.leaf, M.leafDark], spread = 1) {
  const r = rng(seed);
  for (let k = 0; k < n; k++) {
    const a = r() * Math.PI * 2, up = 0.25 + r() * 0.9, len = size * (0.6 + r() * 0.5);
    const dir = V(Math.cos(a) * spread, up, Math.sin(a) * spread).normalize();
    const tip = center.clone().addScaledVector(dir, len);
    const stem = new THREE.CatmullRomCurve3([center, center.clone().lerp(tip, 0.5).add(V(0, len * 0.12, 0)), tip]);
    add(parent, new THREE.TubeGeometry(stem, 12, size * 0.014, 6), M.leafDark); // 叶柄
    const L = size * (0.55 + r() * 0.25);
    const lf = add(parent, leafGeo(+L.toFixed(1), +(L * 0.62).toFixed(1)), mats[k % mats.length]);
    lf.position.copy(tip);
    // 叶片沿茎的方向向外伸，略微下垂
    lf.rotation.set(0, -a, 0);
    lf.rotateZ(-0.15 - r() * 0.45);
    lf.rotateX(Math.PI / 2 + (r() - 0.5) * 0.6);
  }
}
export function sideTable({ x = 64, z = -24, h = 56 } = {}) {
  const g = new THREE.Group();
  g.position.set(x, 0, z);
  add(g, new THREE.CylinderGeometry(15, 16, 1.4, 64), M.bronze, [0, 0.7, 0]);
  add(g, new THREE.CylinderGeometry(1.7, 1.7, h - 2, 32), M.bronze, [0, h / 2, 0]);
  add(g, new THREE.CylinderGeometry(22, 22, 2.4, 96), M.walnut, [0, h, 0]);
  // 水杯
  add(g, new THREE.CylinderGeometry(3.3, 3.0, 10.5, 48, 1, true), M.glass, [-8, h + 1.2 + 5.25, 5]);
  add(g, new THREE.CylinderGeometry(3.05, 2.85, 6.5, 48), M.water, [-8, h + 1.2 + 3.4, 5]);
  // 小盆栽
  const pot = [[0, 0], [4.2, 0], [4.8, 1], [5.4, 8.5], [5.6, 9.2], [5.2, 9.2], [5.0, 8.8], [0, 8.8]].map(([a, b]) => new THREE.Vector2(a, b));
  add(g, new THREE.LatheGeometry(pot, 48), M.ceramic, [7, h + 1.2, -4]);
  add(g, new THREE.CircleGeometry(5.0, 32), M.soil, [7, h + 1.2 + 8.6, -4], [-Math.PI / 2, 0, 0]);
  leaves(g, V(7, h + 1.2 + 8.6, -4), 16, 13, 7);
  // 一本书
  add(g, rbox(15, 2.2, 21, 0.3, 2), M.fabricDark, [-2, h + 1.2 + 1.1, -9], [0, 0.35, 0]);
  return { group: g };
}
// 落地绿植：高花盆 + 细枝 + 叶片
export function floorPlant({ x = 128, z = -128 } = {}) {
  const g = new THREE.Group();
  g.position.set(x, 0, z);
  const pot = [[0, 0], [10, 0], [11.5, 1.5], [13.5, 32], [13.8, 34], [13.1, 34], [12.8, 32.5], [0, 32.5]].map(([a, b]) => new THREE.Vector2(a, b));
  add(g, new THREE.LatheGeometry(pot, 64), M.ceramic);
  add(g, new THREE.CircleGeometry(12.8, 48), M.soil, [0, 32, 0], [-Math.PI / 2, 0, 0]);
  const r = rng(21);
  for (let k = 0; k < 5; k++) {
    const top = V((r() - 0.5) * 40, 70 + r() * 34, (r() - 0.5) * 40);
    const trunk = new THREE.CatmullRomCurve3([V(0, 32, 0), V(top.x * 0.3, 60, top.z * 0.3), top]);
    add(g, new THREE.TubeGeometry(trunk, 24, 0.8, 8), M.stem);
    leaves(g, top, 16, 26, 30 + k, [M.leaf, M.leafDark], 1.3);
  }
  return { group: g };
}

export { M as ROOM_MAT };

// 沟通交互屏（第三版）：窄边框触摸屏 + 底部织物音箱条 + 背部光环，装在落地式多关节摇臂上，
// 可以从椅旁 / 床旁转到使用者面前。外观语言与总控系统一致：白色亮面外壳、钛色金属件、青色光带。
// 单位为厘米，y 轴向上。terminal() 在场景坐标里直接搭建：给定屏幕中心、朝向和立柱位置。
import * as THREE from 'three';
import { V, FONT, phys, MAT, add, rbox, slab, canvasTex } from './kit.mjs';

const T = {
  white: phys(0xf1f3f5, { roughness: 0.28, clearcoat: 0.9, clearcoatRoughness: 0.1 }),
  satin: phys(0xe8ebee, { roughness: 0.5, clearcoat: 0.4, clearcoatRoughness: 0.3 }),
  ti: phys(0xb9bec4, { metalness: 1, roughness: 0.28 }),
  champagne: phys(0xc9bba4, { metalness: 1, roughness: 0.24 }),
  graphite: phys(0x2b2f35, { roughness: 0.35, metalness: 0.4, clearcoat: 0.6, clearcoatRoughness: 0.2 }),
  glass: phys(0x05070a, { roughness: 0.03, clearcoat: 1, clearcoatRoughness: 0.02 }),
  black: phys(0x0c0e11, { roughness: 0.5 }),
  rubber: phys(0x1a1c1f, { roughness: 0.85 }),
};
function fabricTex() {
  const t = canvasTex(512, 512, (g, w, h) => {
    g.fillStyle = '#8c8a86'; g.fillRect(0, 0, w, h);
    for (let y = 0; y < h; y += 4) for (let x = 0; x < w; x += 4) {
      const v = 120 + ((x * 7 + y * 13) % 23) * 2 + (((x >> 2) + (y >> 2)) % 2) * 22;
      g.fillStyle = `rgb(${v},${v - 2},${v - 5})`; g.fillRect(x, y, 3, 3);
    }
  });
  t.wrapS = t.wrapT = THREE.RepeatWrapping;
  t.repeat.set(10, 1);
  return t;
}
const FAB = fabricTex();
T.fabric = phys(0xffffff, { map: FAB, bumpMap: FAB, bumpScale: 0.8, roughness: 0.95, sheen: 0.6, sheenColor: 0xd8d4cc });
const glowMats = [];
function light(hex, opacity = 1) {
  const m = new THREE.MeshBasicMaterial({ color: hex, toneMapped: false, side: THREE.DoubleSide, transparent: opacity < 1, opacity, depthWrite: opacity >= 1 });
  m.userData.base = m.color.clone();
  glowMats.push(m);
  return m;
}
T.cyan = light(0x4ddcff);
T.glow = light(0x4ddcff, 0.18);
export function terminalGain(k) { for (const m of glowMats) m.color.copy(m.userData.base).multiplyScalar(m.transparent ? 1 : k); }

// 沿线段放一根圆角方管（截面 w × h，竖直方向为 h）
function link(parent, a, b, w, h, r, mat) {
  const d = b.clone().sub(a), L = d.length();
  const o = add(parent, rbox(w, h, L + w * 0.2, r, 4), mat);
  o.position.copy(a).add(b).multiplyScalar(0.5);
  o.rotation.y = Math.atan2(d.x, d.z);
  return o;
}
function joint(parent, p, r, h, accent = true) {
  add(parent, new THREE.CylinderGeometry(r, r, h, 48), T.white, [p.x, p.y, p.z]);
  add(parent, new THREE.CylinderGeometry(r * 0.78, r * 0.78, 0.4, 48), T.ti, [p.x, p.y + h / 2 + 0.2, p.z]);
  add(parent, new THREE.CylinderGeometry(r * 0.78, r * 0.78, 0.4, 48), T.ti, [p.x, p.y - h / 2 - 0.2, p.z]);
  if (accent) add(parent, new THREE.TorusGeometry(r + 0.02, 0.09, 10, 64), T.cyan, [p.x, p.y + h / 2 - 0.6, p.z], [Math.PI / 2, 0, 0]);
}

// 屏幕本体：正面朝本地 +z，中心在原点（显示区中心）
function screenHead(uiTex) {
  const g = new THREE.Group();
  const A = {};
  const W = 46, H = 29.2, R = 1.5;
  // 外框：香槟色金属窄边 + 前玻璃
  const frame = add(g, slab(W, H, 1.3, R, 0.35, 6), T.champagne);
  frame.rotation.x = Math.PI / 2; frame.position.z = -1.3;
  const gl = add(g, slab(W - 0.5, H - 0.5, 0.08, R - 0.2, 0.03, 2), T.glass);
  gl.rotation.x = Math.PI / 2; gl.position.z = -0.06;
  const scr = add(g, new THREE.PlaneGeometry(W - 2.6, H - 2.6), new THREE.MeshBasicMaterial({ map: uiTex, toneMapped: false }), [0, 0, 0.03]);
  scr.castShadow = false;
  // 顶部摄像头与环境光传感器
  add(g, new THREE.CircleGeometry(0.32, 32), T.black, [0, H / 2 - 0.62, 0.032]);
  add(g, new THREE.RingGeometry(0.32, 0.42, 32), T.graphite, [0, H / 2 - 0.62, 0.032]);
  add(g, new THREE.CircleGeometry(0.12, 24), light(0x3be6a0), [1.4, H / 2 - 0.62, 0.033]);
  // 背壳：白色亮面，中央凸起的安装座
  const back = add(g, slab(W - 1.2, H - 1.2, 1.2, R - 0.4, 0.5, 8), T.white);
  back.rotation.x = Math.PI / 2; back.position.z = -2.3;
  const pod = add(g, slab(28, 18, 2.6, 7, 1.1, 10), T.white);
  pod.rotation.x = Math.PI / 2; pod.position.set(0, 0.5, -4.8);
  // 背部光环（安装座外圈）
  add(g, new THREE.TorusGeometry(6.2, 0.14, 12, 96), T.cyan, [0, 0.5, -4.9]);
  add(g, new THREE.TorusGeometry(6.2, 0.6, 12, 96), T.glow, [0, 0.5, -4.88]);
  add(g, new THREE.CylinderGeometry(5.6, 5.6, 0.5, 64), T.ti, [0, 0.5, -5.0], [Math.PI / 2, 0, 0]);
  // 顶部钛色把手（护理人员移动屏幕）
  const hp = new THREE.CatmullRomCurve3([V(-15, H / 2 - 4, -2.4), V(-14, H / 2 + 1.6, -3.2), V(14, H / 2 + 1.6, -3.2), V(15, H / 2 - 4, -2.4)], false, 'catmullrom', 0.2);
  add(g, new THREE.TubeGeometry(hp, 96, 0.55, 20, false), T.ti);
  // 底部织物音箱条：比屏幕略窄，包住下边缘
  add(g, rbox(W - 3, 3.4, 3.8, 1.4, 6), T.fabric, [0, -H / 2 - 1.5, -1.1]);
  add(g, rbox(4.2, 0.5, 0.12, 0.2, 2), T.champagne, [0, -H / 2 - 1.5, 0.82]);
  A.screen = V(-W / 2 + 6, H / 2 - 5, 0.2);
  A.speaker = V(-W / 4, -H / 2 - 1.5, 0.8);
  A.handle = V(10, H / 2 + 1.6, -3.2);
  A.halo = V(-6.2, 0.5, -5.2);
  return { group: g, anchors: A, W, H };
}

// terminal({ uiTex, center, yaw, tilt, column:[x, z], elbow:[x, z] })
// center 屏幕中心；yaw 屏幕法线绕 y 的角度（0 朝 +z）；tilt 后仰角（正值时屏幕朝上）
export function terminal({ uiTex, center, yaw = Math.PI, tilt = 0.25, column = [46, 72], elbow = [24, 82], baseYaw = 0 }) {
  const g = new THREE.Group();
  const A = {};
  const sh = screenHead(uiTex);
  const head = sh.group;
  head.position.copy(center);
  head.rotation.set(-tilt, yaw, 0, 'YXZ');
  g.add(head);
  head.updateMatrixWorld(true);
  const hw = (v) => head.localToWorld(v.clone());
  // 安装座后面：倾仰铰链 + 竖直转轴
  const mount = hw(V(0, 0.5, -5.4));
  const n = hw(V(0, 0, 1)).sub(hw(V(0, 0, 0)));
  const yokeP = mount.clone().addScaledVector(V(n.x, 0, n.z).normalize(), -3.2);
  const armY = yokeP.y + 1.5;
  add(g, new THREE.CylinderGeometry(1.6, 1.6, 7.5, 32), T.ti, [mount.x, mount.y, mount.z], [0, yaw, Math.PI / 2]);
  link(g, mount.clone().setY(mount.y), yokeP, 3.2, 3.2, 1.4, T.white);
  joint(g, V(yokeP.x, armY - 0.5, yokeP.z), 2.4, 6, false);
  // 两节水平摇臂
  const C = V(column[0], armY, column[1]), E = V(elbow[0], armY + 0.2, elbow[1]);
  link(g, E, V(yokeP.x, armY + 0.2, yokeP.z), 4.2, 3.4, 1.5, T.white);
  joint(g, E, 3.0, 5.4);
  link(g, C.clone().setY(armY - 1.2), E.clone().setY(armY - 1.2), 4.6, 3.8, 1.6, T.white);
  joint(g, C.clone().setY(armY - 1), 3.4, 6.2);
  // 立柱：椭圆截面，正面一道青色光条，中段升降环
  const top = armY - 4.5;
  const col = new THREE.Group();
  col.position.set(column[0], 0, column[1]);
  col.rotation.y = baseYaw;
  g.add(col);
  add(col, rbox(7.6, top - 3, 5.6, 2.6, 6), T.white, [0, (top - 3) / 2 + 3, 0]);
  add(col, rbox(8.4, 2.4, 6.4, 1.0, 3), T.ti, [0, top * 0.55, 0]);
  add(col, rbox(0.45, top * 0.32, 0.2, 0.2, 2), T.cyan, [0, top * 0.78, 2.82]);
  add(col, rbox(1.4, top * 0.33, 0.1, 0.5, 2), T.glow, [0, top * 0.78, 2.88]);
  // 底座：低矮圆角板，钛色边带，四个隐藏脚轮
  add(col, slab(44, 34, 3.2, 12, 1.2, 10), T.white, [0, 1.6, 0]);
  add(col, slab(44.6, 34.6, 0.5, 12.2, 0.2, 4), T.ti, [0, 2.0, 0]);
  [[-17, -12], [17, -12], [-17, 12], [17, 12]].forEach(([x, z]) => {
    add(col, new THREE.CylinderGeometry(1.6, 1.6, 1.4, 24), T.rubber, [x, 1.6, z], [0, 0, Math.PI / 2]);
  });
  g.updateMatrixWorld(true);
  for (const [k, v] of Object.entries(sh.anchors)) A[k] = hw(v);
  A.arm = E.clone().add(V(0, 2.8, 0));
  A.column = V(column[0], top * 0.62, column[1]);
  A.base = V(column[0], 3.4, column[1]);
  return { group: g, anchors: A, head };
}

// ───────── 沟通交互屏界面（深色、大字，确认阶段） ─────────
export function drawUserPro(g, W, H, life, prob) {
  const bg = g.createLinearGradient(0, 0, W, H);
  bg.addColorStop(0, '#0A1424'); bg.addColorStop(1, '#0E1E33');
  g.fillStyle = bg; g.fillRect(0, 0, W, H);
  const halo = g.createRadialGradient(W * 0.5, H * 0.42, 40, W * 0.5, H * 0.42, W * 0.55);
  halo.addColorStop(0, 'rgba(77,220,255,0.16)'); halo.addColorStop(1, 'rgba(77,220,255,0)');
  g.fillStyle = halo; g.fillRect(0, 0, W, H);
  g.textBaseline = 'middle';
  // 顶栏
  g.fillStyle = '#EAF2FB'; g.font = `700 46px ${FONT}`; g.fillText('辅助沟通', 64, 70);
  g.fillStyle = '#3BE6A0'; g.beginPath(); g.arc(300, 70, 10, 0, 7); g.fill();
  g.fillStyle = '#8FA6BF'; g.font = `400 32px ${FONT}`; g.fillText('电极帽已连接', 322, 70);
  g.textAlign = 'right'; g.fillText('确认第 1 / 3 条', W - 64, 70); g.textAlign = 'left';
  g.fillStyle = 'rgba(255,255,255,0.08)'; g.fillRect(64, 124, W - 128, 2);
  const order = life.map((t, i) => [t, prob[i]]).sort((a, b) => b[1] - a[1]).slice(0, 3);
  // 中央：确认问题
  g.textAlign = 'center';
  g.fillStyle = '#8FA6BF'; g.font = `400 50px ${FONT}`; g.fillText('您是想说', W / 2, 250);
  g.fillStyle = '#FFFFFF'; g.font = `700 190px ${FONT}`; g.fillText(order[0][0], W / 2, 420);
  g.fillStyle = '#4DDCFF'; g.font = `700 46px ${FONT}`; g.fillText('请在心里想 “是” 或 “否”', W / 2, 580);
  // 是 / 否
  [['是', W / 2 - 230, true], ['否', W / 2 + 230, false]].forEach(([t, x, on]) => {
    if (on) {
      g.shadowColor = 'rgba(77,220,255,0.7)'; g.shadowBlur = 50;
      const grd = g.createLinearGradient(x - 170, 640, x + 170, 780);
      grd.addColorStop(0, '#5BE3FF'); grd.addColorStop(1, '#2E9BFF');
      g.fillStyle = grd;
    } else g.fillStyle = 'rgba(255,255,255,0.06)';
    g.beginPath(); g.roundRect(x - 170, 640, 340, 136, 68); g.fill();
    g.shadowBlur = 0;
    if (!on) { g.strokeStyle = 'rgba(255,255,255,0.35)'; g.lineWidth = 4; g.stroke(); }
    g.fillStyle = on ? '#06121F' : '#EAF2FB'; g.font = `700 70px ${FONT}`; g.fillText(t, x, 710);
  });
  g.textAlign = 'left';
  // 底部：候选（按概率）
  const y0 = H - 170;
  g.fillStyle = 'rgba(255,255,255,0.05)'; g.beginPath(); g.roundRect(64, y0, W - 128, 120, 26); g.fill();
  g.fillStyle = '#8FA6BF'; g.font = `400 32px ${FONT}`; g.fillText('候选', 100, y0 + 60);
  const cw = (W - 128 - 190) / 3;
  order.forEach(([t, p], i) => {
    const x = 64 + 170 + i * cw;
    g.fillStyle = i === 0 ? '#FFFFFF' : '#A9BACC'; g.font = `${i === 0 ? 700 : 400} 38px ${FONT}`;
    g.fillText(`${'①②③'[i]} ${t}`, x, y0 + 46);
    g.fillStyle = 'rgba(255,255,255,0.1)'; g.fillRect(x, y0 + 84, cw - 60, 8);
    g.fillStyle = i === 0 ? '#4DDCFF' : '#5A7391'; g.fillRect(x, y0 + 84, (cw - 60) * p / order[0][1], 8);
  });
  const s = g.createLinearGradient(0, 0, W, H);
  s.addColorStop(0, 'rgba(255,255,255,0.05)'); s.addColorStop(0.4, 'rgba(255,255,255,0)');
  g.fillStyle = s; g.fillRect(0, 0, W, H);
}

// What each layer is made of, as real parts in inches: x along the wall, y up, z out towards the exterior face at 0
import { BoxGeometry, CanvasTexture, IcosahedronGeometry, RepeatWrapping, SRGBColorSpace } from "three";
import { mergeGeometries } from "three/examples/jsm/utils/BufferGeometryUtils.js";

const A = window.ST.assembly, L = window.ST.assemblyLib, TILE = 24;
export const isLine = l => A.soft(L.M[l.m].k) && L.M[l.m].k !== "gap";
export const depthOf = l => isLine(l) ? 0.12 : l.t;

// The same speckle every time, so the drawing does not shimmer when it is rebuilt
function dice(seed) { return () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647; }; }

// One mesh from many boxes [x, y, z, w, h, d, tilt], x y z the low left front corner. The pattern runs on across boxes
function boxes(list) {
  return mergeGeometries(list.map(([x, y, z, w, h, d, tilt = 0]) => {
    const g = new BoxGeometry(w, h, d), p = g.attributes.position, n = g.attributes.normal, uv = g.attributes.uv;
    for (let i = 0; i < p.count; i++) {
      const X = p.getX(i) + x + w / 2, Y = p.getY(i) + y + h / 2, Z = p.getZ(i) + z - d / 2;
      uv.setXY(i, (Math.abs(n.getX(i)) > 0.5 ? Z : X) / TILE, (Math.abs(n.getY(i)) > 0.5 ? Z : Y) / TILE);
    }
    return g.rotateX(tilt).translate(x + w / 2, y + h / 2, z - d / 2);
  }));
}
const every = (step, end, start = 0) => Array.from({ length: Math.max(0, Math.ceil((end - start) / step)) }, (_, i) => start + i * step);

function members(fx, w, h, d) {
  const sp = fx.sp || 16, row = Math.min(3.5, d), at = every(sp, w - 1.4);
  if (fx.mat === "steel") return at.flatMap(x => [[x, 0, 0, 0.12, h, d], ...[0, 0.12 - d].flatMap(z => [[x, 0, z, 1.6, h, 0.12]]), [x + 1.5, 0, 0, 0.1, h, 0.5], [x + 1.5, 0, 0.5 - d, 0.1, h, 0.5]]);
  if (fx.mat === "ijoist") return at.flatMap(x => [[x, 0, 0, 2.5, h, 1.5], [x, 0, 1.5 - d, 2.5, h, 1.5], [x + 1.05, 0, -1.5, 0.4, h, d - 3]]);
  if (fx.ft === "stag") return [...at.map(x => [x, 0, 0, 1.5, h, row]), ...every(sp, w - 1.4, sp / 2).map(x => [x, 0, row - d, 1.5, h, row])];
  if (fx.ft === "dbl") return at.flatMap(x => [[x, 0, 0, 1.5, h, row], [x, 0, row - d, 1.5, h, row]]);
  return at.map(x => [x, 0, 0, 1.5, h, d]);
}

function gravel(w, h, d) {
  const r = dice(7), stone = () => {
    const s = 0.7 + r() * 0.7, side = r() * (w * h + w * d + h * d);
    const at = side < w * h ? [r() * w, r() * h, -s] : side < w * h + w * d ? [r() * w, s, -r() * d] : [w - s, r() * h, -r() * d];
    return new IcosahedronGeometry(s, 0).scale(1, 0.8, 0.9).rotateZ(r() * 6).translate(...at);
  };
  return mergeGeometries(Array.from({ length: Math.round((w * h + w * d + h * d) / 3) }, stone));
}

// The parts of layer l, w by h: a list of { look, geo, soft }. before = the depth of the cavity in front of l
export function partsOf(l, w, h, flat, before) {
  const m = L.M[l.m], k = m.k, d = depthOf(l), solid = look => [{ look, geo: boxes([[0, 0, 0, w, h, d]]) }], one = (look, list) => [{ look, geo: boxes(list) }];
  const wool = depth => ({ look: "batt", geo: boxes([[0.02, 0.4, -0.08, w - 0.4, h - 0.8, Math.max(0.2, depth - 0.16)]]) });
  const fx = l.fx || A.parseFrame(l.frame);
  if (k === "joist") {
    const f = { sp: +(l.sp || m.sp || 16), mat: /i-?joist/i.test(l.text || "") ? "ijoist" : "wood" };
    return [{ look: "wood", geo: boxes(members(f, w, h, d)) }, ...(/batt/i.test(l.m) ? [wool(d)] : [])];
  }
  if (fx) {
    const D = Math.max(fx.d || l.t, l.t), geo = boxes(members(fx, w, h, D).map(([x, y, z, ...r]) => [x, y, z + before, ...r]));
    return [{ look: fx.mat === "steel" ? "metal" : "wood", geo }, ...(k === "batt" ? [wool(d)] : [])];
  }
  if (l.m === "strap") return one("wood", flat ? every(16, h - 2.9).map(y => [0, y, 0, w, 3, d]) : every(16, w - 2.2, -0.75).map(x => [Math.max(0, x), 0, 0, x < 0 ? 2.25 : 3, h, d]));
  if (k === "gap") return [];
  if (k === "rc") return one("metal", every(+(l.sp || m.sp || 24), h - 2, 3).flatMap(y => [[0, y, 0, w, 1.2, 0.06], [0, y + 1.1, 0, w, 0.06, d], [0, y + 1.1, 0.06 - d, w, 1.3, 0.06]]));
  if (k === "lap") return one("siding", every(6, h - 0.5).map(y => [0, y, 0, w, Math.min(6.6, h - y), Math.max(0.3, d * 0.6), -0.06]));
  if (k === "shingle") return one("shingle", every(5.6, h - 0.5).flatMap((y, r) => every(12, w, r % 2 ? -6 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 11.8, w) - x0, Math.min(6, h - y), 0.2 + (x * 7 + r * 13) % 3 * 0.05, -0.02]; }).filter(q => q[3] > 0.2)));
  if (k === "brick") return [{ look: "mortar", geo: boxes([[0, 0, -0.3, w - 0.1, h - 0.1, d - 0.4]]) }, { look: "brick", geo: boxes(every(8 / 3, h - 1).flatMap((y, r) => every(8, w, r % 2 ? -4 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 7.6, w) - x0, Math.min(2.27, h - y), d]; }).filter(q => q[3] > 0.4))) }];
  if (k === "profile" || k === "rpanel") return one("metal", [[0, 0, 0.1 - d, w, h, 0.1], ...every(k === "rpanel" ? 12 : 4, w - 1.5, 1).map(x => [x, 0, 0, 1.5, h, d])]);
  if (k === "gravel") return [{ look: "concrete", geo: boxes([[0, 0.8, -0.8, w - 0.8, h - 0.8, d - 0.8]]) }, { look: "stone", geo: gravel(w, h, d), soft: true }];
  if (isLine(l)) return solid(/poly|vcl/.test(l.m) ? "poly" : k === "abi" ? "abi" : "membrane");
  return solid({ board: "board", cavity: "board", batt: "batt", ply: "ply", conc: "concrete", cmp: "metal", stucco: "stucco", foam: "foam", egyp: "sheath", dots: "sheath" }[k] || "gypsum");
}

// Surfaces, in the Material colours of the drawing: colour, roughness, metalness, then what is drawn on the pattern
const fibres = (n, tone) => (g, r) => { for (let i = 0; i < n; i++) { g.strokeStyle = `rgba(${tone},${0.05 + r() * 0.13})`; g.beginPath(); const x = r() * 256, y = r() * 256; g.moveTo(x, y); g.quadraticCurveTo(x + r() * 20, y + r() * 12 - 6, x + 12 + r() * 26, y + r() * 14 - 7); g.stroke(); } };
const specks = (n, size, tone) => (g, r) => { for (let i = 0; i < n; i++) { g.fillStyle = `rgba(${tone},${r() * 0.22})`; g.fillRect(r() * 256, r() * 256, size * r() + 0.6, size * r() + 0.6); } };
const grain = (g, r) => { for (let x = 0; x < 256; x += 3 + r() * 6) { g.strokeStyle = `rgba(120,80,20,${0.08 + r() * 0.2})`; g.beginPath(); g.moveTo(x, 0); g.bezierCurveTo(x + 4, 80, x - 4, 170, x, 256); g.stroke(); } };
const flakes = (g, r) => { for (let i = 0; i < 700; i++) { g.save(); g.translate(r() * 256, r() * 256); g.rotate(r() * 6.3); g.fillStyle = r() < 0.5 ? `rgba(120,78,24,${r() * 0.28})` : `rgba(255,238,196,${r() * 0.35})`; g.fillRect(0, 0, 8 + r() * 16, 2 + r() * 5); g.restore(); } };
export const LOOKS = {
  batt: ["#DDDDC1", 1, 0, fibres(900, "95,90,40")], board: ["#BCBC83", 1, 0, fibres(1300, "70,66,20")],
  wood: ["#E6CC8D", 0.8, 0, grain], ply: ["#D9B976", 0.85, 0, flakes], siding: ["#6E6257", 0.7, 0, (g, r) => specks(500, 5, "0,0,0")(g, r)],
  brick: ["#9A5B47", 0.95, 0, specks(1500, 5, "40,10,0")], mortar: ["#CFC7BB", 1, 0], stucco: ["#E4DCCB", 1, 0, specks(3000, 4, "90,80,60")],
  metal: ["#C3C8CB", 0.35, 0.75], concrete: ["#BDBAB3", 0.95, 0, specks(1800, 5, "50,50,50")], stone: ["#A39E94", 0.95, 0],
  shingle: ["#55534F", 1, 0, specks(4000, 3, "255,255,255")], gypsum: ["#F1EFEA", 0.95, 0], sheath: ["#C9CDBB", 0.95, 0, specks(900, 3, "0,0,0")],
  foam: ["#EFE3B4", 1, 0, specks(900, 9, "160,130,40")], membrane: ["#8D9189", 0.6, 0], abi: ["#4E5450", 0.5, 0], poly: ["#CBD3D4", 0.25, 0]
};
const made = {};
export function pattern(look) {
  const [colour, , , draw] = LOOKS[look];
  if (!draw) return null;
  if (made[look]) return made[look];
  const c = document.createElement("canvas"); c.width = c.height = 256;
  const g = c.getContext("2d"); g.fillStyle = colour; g.fillRect(0, 0, 256, 256); draw(g, dice(look.length * 991 + 17));
  const t = new CanvasTexture(c); t.wrapS = t.wrapT = RepeatWrapping; t.colorSpace = SRGBColorSpace; t.anisotropy = 8;
  return made[look] = t;
}

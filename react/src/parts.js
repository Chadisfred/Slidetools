// What each layer is made of, as real parts in inches: x along the wall, y up, z out towards the exterior face at 0
import { BufferGeometry, CanvasTexture, Float32BufferAttribute, IcosahedronGeometry, RepeatWrapping, SRGBColorSpace } from "three";
import { mergeGeometries } from "three/examples/jsm/utils/BufferGeometryUtils.js";

const A = window.ST.assembly, L = window.ST.assemblyLib, TILE = 24;
export const isLine = l => A.soft(L.M[l.m].k) && L.M[l.m].k !== "gap";
export const depthOf = l => isLine(l) ? 0.12 : l.t;

// The same speckle every time, so the drawing does not shimmer when it is rebuilt
export function dice(seed) { return () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647; }; }

// A box seen from the front, cut along the diagonal x + slope * y = c when there is one: its corners in order, anticlockwise
function outline([x, y, , w, h], cut) {
  const all = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]];
  if (!cut) return all;
  const long = w > h ? 0 : 1, thin = Math.max(w, h) > 12 * Math.min(w, h), past = ([X, Y]) => X + cut.slope * Y - cut.c;
  const left = all.flatMap((p, i) => {
    const q = all[(i + 1) % 4], a = past(p), b = past(q), t = a / (a - b);
    return [...(a <= 0 ? [p] : []), ...(a * b < 0 ? [[p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t]] : [])];
  });
  // The last few inches of a stud, strap or rib would be a loose splinter, so it is left out
  const along = left.map(p => p[long]);
  return thin && Math.max(...along) - Math.min(...along) < 5 ? [] : left;
}

// One mesh from many boxes [x, y, z, w, h, d, tilt], x y z the low left front corner. The pattern runs on across boxes
function boxes(list, cut) {
  const at = [], n = [], uv = [];
  for (const box of list) {
    const [x, y, z, , h, d, tilt = 0] = box, edge = outline(box, cut), Z = z - d, cy = y + h / 2, cz = z - d / 2, C = Math.cos(tilt), S = Math.sin(tilt);
    if (edge.length < 3) continue;
    const turn = (v, w) => [v * C - w * S, v * S + w * C];
    const put = (nx, ny, nz, ...pts) => pts.forEach(([X, Y, D]) => {
      const [v, q] = turn(Y - cy, D - cz), [ny2, nz2] = turn(ny, nz);
      at.push(X, v + cy, q + cz); n.push(nx, ny2, nz2); uv.push((Math.abs(nx) > 0.5 ? D : X) / TILE, (Math.abs(ny) > 0.5 && Math.abs(nx) <= 0.5 ? D : Y) / TILE);
    });
    edge.forEach((a, i) => {
      const b = edge[(i + 1) % edge.length], far = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1, p = [...a, z], q = [...b, z], P = [...a, Z], Q = [...b, Z];
      put((b[1] - a[1]) / far, (a[0] - b[0]) / far, 0, p, P, Q, p, Q, q);
      if (i > 0 && i < edge.length - 1) { put(0, 0, 1, [...edge[0], z], p, q); put(0, 0, -1, [...edge[0], Z], Q, P); }
    });
  }
  return at.length ? new BufferGeometry().setAttribute("position", new Float32BufferAttribute(at, 3)).setAttribute("normal", new Float32BufferAttribute(n, 3)).setAttribute("uv", new Float32BufferAttribute(uv, 2)) : null;
}
const every = (step, end, start = 0) => Array.from({ length: Math.max(0, Math.ceil((end - start) / step)) }, (_, i) => start + i * step);

// near = where along the wall one member should stand, so it shows where the layer is cut back
function members(fx, w, h, d, near = 0) {
  const sp = fx.sp || 16, row = Math.min(3.5, d), from = near % sp, at = every(sp, w - 1.4, from);
  if (fx.mat === "steel") return at.flatMap(x => [[x, 0, 0, 0.12, h, d], ...[0, 0.12 - d].flatMap(z => [[x, 0, z, 1.6, h, 0.12]]), [x + 1.5, 0, 0, 0.1, h, 0.5], [x + 1.5, 0, 0.5 - d, 0.1, h, 0.5]]);
  if (fx.mat === "ijoist") return at.flatMap(x => [[x, 0, 0, 2.5, h, 1.5], [x, 0, 1.5 - d, 2.5, h, 1.5], [x + 1.05, 0, -1.5, 0.4, h, d - 3]]);
  if (fx.ft === "stag") return [...at.map(x => [x, 0, 0, 1.5, h, row]), ...every(sp, w - 1.4, (from + sp / 2) % sp).map(x => [x, 0, row - d, 1.5, h, row])];
  if (fx.ft === "dbl") return at.flatMap(x => [[x, 0, 0, 1.5, h, row], [x, 0, row - d, 1.5, h, row]]);
  return at.map(x => [x, 0, 0, 1.5, h, d]);
}

function gravel(w, h, d, cut) {
  const r = dice(7), stone = () => {
    const s = 0.7 + r() * 0.7, side = r() * (w * h + w * d + h * d);
    const at = side < w * h ? [r() * w, r() * h, -s] : side < w * h + w * d ? [r() * w, s, -r() * d] : [w - s, r() * h, -r() * d];
    return cut && at[0] + cut.slope * at[1] > cut.c ? [] : new IcosahedronGeometry(s, 0).scale(1, 0.8, 0.9).rotateZ(r() * 6).translate(...at);
  };
  return mergeGeometries(Array.from({ length: Math.round((w * h + w * d + h * d) / 3) }, stone).flat());
}

// ---------- Lines only the guide's style draws, as runs of [x, y, z, x2, y2, z2] ----------
// The sides of a box as [from, to] in x and y, each running left to right or bottom to top
const sides = (box, cut) => outline(box, cut).map((a, i, all) => [a, all[(i + 1) % all.length]]).map(([a, b]) => (Math.abs(a[1] - b[1]) < 0.01 ? a[0] > b[0] : a[1] > b[1]) ? [b, a] : [a, b]);
// An X on every cut end of each length of timber
const ends = (list, cut) => list.flatMap(box => {
  const [, , z, w, h, d] = box, Z = z - d, along = Math.max(w, h, d), way = along === h ? 0 : along === w ? 1 : -1;
  if (Math.min(w, h, d) < 0.7 || way < 0) return [];
  return sides(box, cut).filter(([a, b]) => Math.abs(a[way] - b[way]) > 0.7).flatMap(([a, b]) => [...a, z, ...b, Z, ...a, Z, ...b, z]);
});
// The insulation patterns of the 2D drawing (layerSvg in js/assembly.js) on a cut a to b long and D deep, as runs of [v, u, v2, u2]:
// v along the cut, u into the depth. up = 1 or -1 keeps the hatches leaning right on the page. fit = a whole number of loops
function pattern2d(kind, a, b, D, up, fit) {
  const out = [], line = (...p) => p.slice(1).forEach((q, i) => out.push([...p[i], ...q]));
  if (D < 0.2) return out; // too thin to show, and endless loops to draw
  if (kind === "batt") {
    const step = fit ? (b - a) / Math.max(1, Math.round((b - a) / (D / 4))) : D / 4, r = D / 8;
    const arc = (v, u, way) => line(...Array.from({ length: 9 }, (_, k) => { const t = Math.PI * k / 8; return [v + step / 2 - step / 2 * Math.cos(t), u + way * r * Math.sin(t)]; }));
    for (let v = a - step; v < b + step; v += step) { arc(v, r, -1); arc(v + step / 2, D - r, 1); line([v, r], [v + step / 2, D - r], [v + step, r]); }
  }
  if (kind === "board") for (let v = a - D, i = 0; v < b + D; v += D, i++) line([v, i % 2 ? D : 0], [v + D, i % 2 ? 0 : D]);
  if (kind === "cavity" || kind === "foam") {
    const gap = (kind === "foam" ? 0.375 : 0.5) * Math.SQRT2, at = (n, u) => [a + n * gap + (up > 0 ? u - D : -u), u];
    for (let n = 0; n * gap < b - a + D; n++) {
      if (kind === "foam" || n % 2 === 0) line(at(n, 0), at(n, D));
      else for (let u = 0; u < D; u += 0.75 / Math.SQRT2) line(at(n, u), at(n, Math.min(D, u + 0.5 / Math.SQRT2)));
    }
  }
  return out.flatMap(([v, u, v2, u2]) => { // cut at both ends
    let s = 0, e = 1; const d = v2 - v;
    if (!d) return v < a || v > b ? [] : [[v, u, v2, u2]];
    const p = (a - v) / d, q = (b - v) / d; s = Math.max(s, Math.min(p, q)); e = Math.min(e, Math.max(p, q));
    return s < e ? [[v + d * s, u + (u2 - u) * s, v + d * e, u + (u2 - u) * e]] : [];
  });
}
// The guide's membrane line, long dash then dot, round the edge of a sheet
const dashDot = edges => edges.flatMap(([p, q]) => {
  const n = Math.hypot(q[0] - p[0], q[1] - p[1]), at = t => [0, 1].map(i => p[i] + (q[i] - p[i]) * Math.min(1, t / n)), out = [];
  for (let t = 0; t < n; t += 3.6) for (const [a, b] of [[t, t + 2.4], [t + 2.85, t + 3.15]]) if (a < n) out.push(...at(a), 0.02, ...at(b), 0.02);
  return out;
});

// The parts of layer l, w by h: a list of { look, list or geo, soft, many, plain, ink }. before = the depth of the cavity in front
// of l, cut = where a diagonal cut runs. near is given for the guide's style only, which also gets the lines above
export function partsOf(l, w, h, flat, before, near, cut) {
  const k = L.M[l.m].k, parts = shapes(l, w, h, flat, before, near, cut), posts = parts.find(p => p.look === "wood" || p.look === "metal")?.list.filter(p => p[4] === h && p[3] > 1) || [];
  for (const p of parts) {
    const { list } = p, own = cut && /batt|mortar/.test(p.look) ? { ...cut, c: cut.c - 0.03 } : cut; // batts and mortar run through the framing and bricks, a hair short so those show in the cut
    p.geo ??= boxes(list, own);
    if (near === undefined) continue;
    p.many = /siding|shingle|brick/.test(p.look);
    if (p.look === "wood") p.ink = [[0.42, ends(list, cut)]];
    if (isLine(l)) p.ink = [[0.84, dashDot(sides(list[0], cut))]];
    const kind = p.look === "batt" ? "batt" : /^(board|cavity|foam)$/.test(k) && k;
    if (kind) {
      const [x, , z, , , D] = list[0];
      p.ink = [[0.36, sides(list[0], own).filter(([a, b]) => a[0] > x + 0.1 || b[0] > x + 0.1).flatMap(([a, b]) => {
        const n = Math.hypot(b[0] - a[0], b[1] - a[1]), level = Math.abs(a[1] - b[1]) < 0.01, dx = (b[0] - a[0]) / n, dy = (b[1] - a[1]) / n;
        // Just clear of the face. A level cut may be the top or the bottom, the others all face right
        const off = 0.02, nx = level ? 0 : dy * off, ny = level ? (a[1] < h / 2 ? -off : off) : -dx * off, at = (v, u) => [a[0] + dx * v + nx, a[1] + dy * v + ny, z - u];
        // Loops fill each bay between the framing, as they do in the 2D plan
        const gaps = kind !== "batt" || Math.abs(dx) < 0.01 ? [] : posts.map(q => [(q[0] - a[0]) / dx, (q[0] + q[3] - a[0]) / dx].sort((s, e) => s - e)).sort((s, e) => s[0] - e[0]);
        let from = 0; const bays = [...gaps, [n, n]].map(([s, e]) => { const bay = [from, Math.min(s, n)]; from = Math.max(from, e); return bay; }).filter(([s, e]) => e - s > 0.5);
        return bays.flatMap(([s, e]) => pattern2d(kind, s, e, D, level ? -1 : 1, gaps.length > 0)).flatMap(([v, u, v2, u2]) => [...at(v, u), ...at(v2, u2)]);
      })]];
      p.plain = k === "joist" && flat === "roof" || /^optional/i.test(l.text || ""); // left white, as in the 2D drawing
    }
  }
  return parts.filter(p => p.geo); // nothing when no member falls in the width
}
function shapes(l, w, h, flat, before, near, cut) {
  const m = L.M[l.m], k = m.k, d = depthOf(l), solid = look => [{ look, list: [[0, 0, 0, w, h, d]] }], one = (look, list) => [{ look, list }];
  const wool = depth => ({ look: "batt", list: [[0.02, 0.4, -0.08, w - 0.4, h - 0.8, Math.max(0.2, depth - 0.16)]] });
  const fx = l.fx || A.parseFrame(l.frame);
  if (k === "joist") {
    const f = { sp: +(l.sp || m.sp || 16), mat: /i-?joist/i.test(l.text || "") ? "ijoist" : "wood" };
    return [{ look: "wood", list: members(f, w, h, d, near) }, ...(/batt/i.test(l.m) ? [wool(d)] : [])];
  }
  if (fx) {
    const D = Math.max(fx.d || l.t, l.t), list = members(fx, w, h, D, near).map(([x, y, z, ...r]) => [x, y, z + before, ...r]);
    return [{ look: fx.mat === "steel" ? "metal" : "wood", list }, ...(k === "batt" ? [wool(d)] : [])];
  }
  if (l.m === "strap") return one("wood", flat ? every(16, h - 2.9).map(y => [0, y, 0, w, 3, d]) : every(16, w - (near ? 1 : 2.2), near ? near % 16 - 16 : -0.75).filter(x => x > -2).map(x => [Math.max(0, x), 0, 0, x < 0 ? 3 + x : Math.min(3, w - x), h, d]));
  if (k === "gap") return [];
  if (k === "rc") return one("metal", every(+(l.sp || m.sp || 24), h - 2, 3).flatMap(y => [[0, y, 0, w, 1.2, 0.06], [0, y + 1.1, 0, w, 0.06, d], [0, y + 1.1, 0.06 - d, w, 1.3, 0.06]]));
  if (k === "lap") return one("siding", every(6, h - 0.5).map(y => [0, y, 0, w, Math.min(6.6, h - y), Math.max(0.3, d * 0.6), -0.06]));
  if (k === "shingle") return one("shingle", every(5.6, h - 0.5).flatMap((y, r) => every(12, w, r % 2 ? -6 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 11.8, w) - x0, Math.min(6, h - y), 0.2 + (x * 7 + r * 13) % 3 * 0.05, -0.02]; }).filter(q => q[3] > 0.2)));
  if (k === "brick") return [{ look: "mortar", list: [[0, 0, -0.3, w - 0.1, h - 0.1, d - 0.4]] }, { look: "brick", list: every(8 / 3, h - 1).flatMap((y, r) => every(8, w, r % 2 ? -4 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 7.6, w) - x0, Math.min(2.27, h - y), d]; }).filter(q => q[3] > 0.4)) }];
  if (k === "profile" || k === "rpanel") return one("metal", [[0, 0, 0.1 - d, w, h, 0.1], ...every(k === "rpanel" ? 12 : 4, w - 1.5, 1).map(x => [x, 0, 0, 1.5, h, d])]);
  if (k === "gravel") return near !== undefined ? solid("stone") : [{ look: "concrete", list: [[0, 0.8, -0.8, w - 0.8, h - 0.8, d - 0.8]] }, { look: "stone", geo: gravel(w, h, d, cut), soft: true }];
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
  const g = c.getContext("2d"); g.fillStyle = colour; g.fillRect(0, 0, 256, 256); 
  // Drawn over each edge as well, so the tiles join without a seam
  for (const x of [-256, 0, 256]) for (const y of [-256, 0, 256]) { g.save(); g.translate(x, y); draw(g, dice(look.length * 991 + 17)); g.restore(); }
  const t = new CanvasTexture(c); t.wrapS = t.wrapT = RepeatWrapping; t.colorSpace = SRGBColorSpace; t.anisotropy = 8;
  return made[look] = t;
}

// What each layer is made of, as real parts in inches: x along the wall, y up, z out towards the exterior face at 0
import { BufferGeometry, CylinderGeometry, Float32BufferAttribute } from "three";
import { mergeGeometries } from "three/examples/jsm/utils/BufferGeometryUtils.js";

const A = window.ST.assembly, L = window.ST.assemblyLib, TILE = 24;
export const isLine = l => A.soft(L.M[l.m].k) && L.M[l.m].k !== "gap";
export const depthOf = l => isLine(l) ? 0.12 : l.t;

// The same speckle every time, so the drawing does not shimmer when it is rebuilt
export function dice(seed) { return () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647; }; }

// Where a curved cut crosses the height y: upright at the bottom and the top, sweeping back between
export const curveAt = (cut, y) => { const t = Math.min(1, Math.max(0, y / cut.h)); return cut.c - cut.curve * (t - Math.sin(t * Math.PI * 2) / (Math.PI * 2)); };
// A box cut along a curve, as rows of [y, left, right] going up. A thin part can come out in more than one piece
function rows([x, y, , w, h], cut) {
  const n = Math.max(2, Math.ceil(h / 1)), ys = Array.from({ length: n + 1 }, (_, i) => y + h * i / n), at = Y => curveAt(cut, Y);
  for (let i = 0; i < n; i++) for (const edge of [x, x + w]) { // the exact corners
    let a = y + h * i / n, b = y + h * (i + 1) / n;
    if ((at(a) - edge) * (at(b) - edge) >= 0) continue;
    for (let k = 0; k < 24; k++) { const m = (a + b) / 2; if ((at(a) - edge) * (at(m) - edge) <= 0) b = m; else a = m; }
    ys.push(a);
  }
  const out = [[]];
  for (const Y of ys.sort((a, b) => a - b)) { const right = Math.min(x + w, at(Y)); if (right >= x - 1e-4) out.at(-1).push([Y, x, Math.max(x, right)]); else if (out.at(-1).length) out.push([]); }
  return out.filter(r => r.length > 1);
}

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
// and turns with a part that lies on its side. vary = how far parts differ in shade.
// warm = sides in shade go browner, not only darker
function boxes(list, cut, vary = 0, along = false, warm = false) {
  const at = [], n = [], uv = [], tone = [], r = dice(list.length * 37 + 5);
  for (const box of list) {
    const [x, y, z, w, h, d, tilt = 0] = box, bent = cut?.curve, edge = bent ? [] : outline(box, cut), Z = z - d, cy = y + h / 2, cz = z - d / 2, C = Math.cos(tilt), S = Math.sin(tilt), shade = 1 - r() * vary, lies = along === "always" || along && w > h;
    if (!bent && edge.length < 3) continue;
    const turn = (v, w) => [v * C - w * S, v * S + w * C];
    const put = (nx, ny, nz, ...pts) => pts.forEach(([X, Y, D]) => {
      const [v, q] = turn(Y - cy, D - cz), [ny2, nz2] = turn(ny, nz);
      const U = (Math.abs(nx) > 0.5 ? D : X) / TILE, V = (Math.abs(ny) > 0.5 && Math.abs(nx) <= 0.5 ? D : Y) / TILE;
      at.push(X, v + cy, q + cz); n.push(nx, ny2, nz2); uv.push(...(lies ? [V, U] : [U, V])); tone.push(shade * (warm && nx > 0.3 ? 0.92 : 1), ...(warm && nx > 0.3 ? [shade * 0.86, shade * 0.62] : [shade, shade]));
    });
    for (const run of bent ? rows(box, cut) : []) {
      const top = run.at(-1), [b0, l0, r0] = run[0], [t0, l1, r1] = top;
      put(0, -1, 0, [l0, b0, z], [l0, b0, Z], [r0, b0, Z], [l0, b0, z], [r0, b0, Z], [r0, b0, z]);
      put(0, 1, 0, [l1, t0, z], [r1, t0, z], [r1, t0, Z], [l1, t0, z], [r1, t0, Z], [l1, t0, Z]);
      run.slice(1).forEach(([Y2, L2, R2], i) => {
        const [Y, L1, R1] = run[i], far = Math.hypot(R2 - R1, Y2 - Y) || 1, a = [L1, Y], b = [R1, Y], e = [R2, Y2], f = [L2, Y2];
        const wide = [R1 - L1 > 1e-3, R2 - L2 > 1e-3]; // no slivers where the curve leaves the part
        if (wide[0]) { put(0, 0, 1, [...a, z], [...b, z], [...(wide[1] ? e : f), z]); put(0, 0, -1, [...a, Z], [...(wide[1] ? e : f), Z], [...b, Z]); }
        if (wide[1]) { put(0, 0, 1, [...a, z], [...e, z], [...f, z]); put(0, 0, -1, [...a, Z], [...f, Z], [...e, Z]); }
        put((Y2 - Y) / far, (R1 - R2) / far, 0, [...b, z], [...b, Z], [...e, Z], [...b, z], [...e, Z], [...e, z]);
        put(-1, 0, 0, [...a, z], [...f, z], [...f, Z], [...a, z], [...f, Z], [...a, Z]);
      });
    }
    edge.forEach((a, i) => {
      const b = edge[(i + 1) % edge.length], far = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1, p = [...a, z], q = [...b, z], P = [...a, Z], Q = [...b, Z];
      put((b[1] - a[1]) / far, (a[0] - b[0]) / far, 0, p, P, Q, p, Q, q);
      if (i > 0 && i < edge.length - 1) { put(0, 0, 1, [...edge[0], z], p, q); put(0, 0, -1, [...edge[0], Z], Q, P); }
    });
  }
  return at.length ? new BufferGeometry().setAttribute("position", new Float32BufferAttribute(at, 3)).setAttribute("normal", new Float32BufferAttribute(n, 3)).setAttribute("uv", new Float32BufferAttribute(uv, 2)).setAttribute("color", new Float32BufferAttribute(tone, 3)) : null;
}
// Where a cut of either kind crosses the height y
const edgeAt = (cut, y) => cut.curve ? curveAt(cut, y) : cut.c - cut.slope * y;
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
    p.geo = boxes(list, own);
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
  const wool = (depth, down = 0) => ({ look: "batt", list: [[0.02, 0.4, -0.08 - down, w - 0.4, h - 0.8, Math.max(0.2, depth - 0.16)]] });
  const fx = l.fx || A.parseFrame(l.frame);
  if (k === "joist") {
    const f = { sp: +(l.sp || m.sp || 16), mat: /i-?joist/i.test(l.text || "") ? "ijoist" : "wood" };
    return [{ look: "wood", list: members(f, w, h, d, near) }, ...(/batt/i.test(l.m) ? [wool(d)] : l.fill === "sns" ? [wool(6, d - 6)] : [])]; // Safe'n'Sound lies low between the joists
  }
  if (fx) {
    const D = Math.max(fx.d || l.t, l.t), list = members(fx, w, h, D, near).map(([x, y, z, ...r]) => [x, y, z + before, ...r]);
    return [{ look: fx.mat === "steel" ? "metal" : "wood", list }, ...(k === "batt" ? [wool(d)] : [])];
  }
  if (l.m === "strap") return one("wood", flat ? every(16, h - 2.4).map(y => [0, y, 0, w, 2.5, d]) : every(16, w - (near ? 1 : 2.2), near ? near % 16 - 16 : -0.5).filter(x => x > -2).map(x => [Math.max(0, x), 0, 0, x < 0 ? 2.5 + x : Math.min(2.5, w - x), h, d]));
  if (k === "gap") return [];
  if (k === "rc") return one("metal", every(+(l.sp || m.sp || 24), h - 2, 3).flatMap(y => [[0, y, 0, w, 1.2, 0.06], [0, y + 1.1, 0, w, 0.06, d], [0, y + 1.1, 0.06 - d, w, 1.3, 0.06]]));
  if (k === "lap") return one("siding", every(6, h - 0.5).map(y => [0, y, 0, w, Math.min(6.6, h - y), Math.max(0.3, d * 0.6), -0.06]));
  if (k === "shingle") return one("shingle", every(5.6, h - 0.5).flatMap((y, r) => every(13.1, w, r % 2 ? -6.55 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 12.9, w) - x0, Math.min(6, h - y), 0.2 + (x * 7 + r * 13) % 3 * 0.05, -0.02]; }).filter(q => q[3] > 0.2)));
  if (k === "brick") return [{ look: "mortar", list: [[0, 0, -0.3, w - 0.1, h - 0.1, d - 0.4]] }, { look: "brick", list: every(8 / 3, h - 1).flatMap((y, r) => every(8, w, r % 2 ? -4 : 0).map(x => { const x0 = Math.max(0, x); return [x0, y, 0, Math.min(x + 7.6, w) - x0, Math.min(2.27, h - y), d]; }).filter(q => q[3] > 0.4)) }];
  if (k === "profile" || k === "rpanel") return one("metal", [[0, 0, 0.1 - d, w, h, 0.1], ...every(k === "rpanel" ? 12 : 4, w - 1.5, 1).map(x => [x, 0, 0, 1.5, h, d])]);
  if (k === "gravel") return solid("stone");
  if (isLine(l)) return solid(/poly|vcl/.test(l.m) ? "poly" : k === "abi" ? "abi" : "membrane");
  return solid({ board: "board", cavity: "board", batt: "batt", ply: "ply", conc: "concrete", cmp: "metal", stucco: "stucco", foam: "foam", egyp: "sheath", dots: "sheath" }[k] || "gypsum");
}

// ---------- Material colours ----------
// What each layer is painted as, where it differs from its part
const PAINT = { ply: "ply", subfl: "plywood", zip: "zip", egyp: "glassmat", xsheath: "sheath", ncdeck: "deck", wrb: "wrb", bpaper: "bpaper", abi: "abi", under: "under", vcl: "vcl", poly: "poly", cmp: "panel", steel: "cladding", metal: "roofing" };
const VARY = { brick: 0.2, shingle: 0.3, wood: 0.07, siding: 0.05 }, 
  // How tall a sheet is, how long, and where its first end falls. Sheathing ends on a stud, in the lower row of a wall
  SHEET = { batt: [48], board: [24, 48, 12.75], roofboard: [48, 48, 12.75], ply: [48, 96, 32.75], plywood: [48, 96, 32.75], glassmat: [48, 96, 32.75], sheath: [48, 96, 32.75], deck: [48, 96, 32.75], bpaper: [40] };
// The soft shade a layer drops on the one behind it, along its cut: a wash that fades out, as a strip w by h stopping at the cut end when given. far = how wide it is,
// dark = how strong at the cut, core = the darker line in the corner where there is a gap behind the layer, back = how far under it that starts
export function shade(cut, w, h, far, dark, core = 0, back = 0, end) {
  const at = [], tone = [], n = Math.ceil(h), edge = y => edgeAt(cut, y), steps = [back ? -0.5 : 0, 0, 0.02, 0.05, 0.1, 0.18, 0.3, 0.45, 0.65, 0.82, 1];
  const point = (y, k) => { // measured square to the cut, not along the wall
    const lean = (edge(y + 0.1) - edge(y - 0.1)) / 0.2, x = edge(y) - back + k * far * Math.hypot(1, lean), q = Math.max(0, k), t = (1 - dark * (1 - q) ** 2) * (1 - core * Math.exp(-q * far / 0.3));
    at.push(Math.max(0, Math.min(w, end ? edgeAt(end, y) : w, x)), y, 0.03); tone.push(1, 1, 1, 1 - t);
  };
  for (let i = 0; i < n; i++) for (let j = 1; j < steps.length; j++) {
    const y = h * i / n, Y = h * (i + 1) / n, k = steps[j - 1], K = steps[j];
    point(y, k); point(y, K); point(Y, K); point(y, k); point(Y, K); point(Y, k);
  }
  return new BufferGeometry().setAttribute("position", new Float32BufferAttribute(at, 3)).setAttribute("color", new Float32BufferAttribute(tone, 4));
}
// The round washers that hold insulation boards, two rows to a board: between the straps, or on the studs where there are none
function washers(w, h, cut, over, first) {
  const at = every(24, h, 0).flatMap(y => [y + 6, y + 18]).filter(y => y < h - 2).flatMap(y => every(16, w - 2, first).filter(x => x + 2.2 < (!cut ? w : Math.min(edgeAt(cut, y - 1.4), edgeAt(cut, y + 1.4))))
    .filter(x => !over || x + 0.3 - edgeAt(over, y) > 2.6).map(x => [x, y])); // not under a sheet lying on them
  if (!at.length) return [];
  const geo = mergeGeometries(at.map(([x, y]) => new CylinderGeometry(1.25, 1.25, 0.06, 28).rotateX(Math.PI / 2).translate(x, y, 0.03)));
  geo.setAttribute("color", new Float32BufferAttribute(Array(geo.attributes.position.count * 3).fill(1), 3));
  return [{ look: "washer", geo, joints: [] }];
}
// The lines between the sheets of a layer, on its face and its cut side. over = the cut of a layer lying on it, second = that one has the same boards
function jointLines([x, , z, w, , d], look, h, cut, over, second) {
  const [tall, long, first] = SHEET[look] || [], out = [], front = z + 0.01, edge = y => Math.min(x + w, cut ? edgeAt(cut, y) : x + w), start = y => over ? Math.max(x, edgeAt(over, y)) : x;
  if (!tall) return out;
  const from = second ? tall / 2 : tall, one = long === 96 && h < 50.5, tops = every(tall, h - 2, from);
  for (const y of tops) { const from = start(y), end = edge(y); if (end > from) out.push(from, y, front, end + 0.03, y, front, end + 0.03, y, front, end + 0.03, y, z - d); }
  // Ends of the sheets, moved half a sheet along in every other row. A floor or roof shows one row of sheathing, whose ends are out of view
  if (long && !one) [0, ...tops].forEach((y, r, rows) => every(long, x + w - 1, (first + (r % 2 ? long / 2 : 0) + (second ? long / 4 : 0)) % long).forEach(X => {
    let Y = rows[r + 1] ?? h;
    while (Y > y && edge(Y) < X) Y -= 0.25;
    while (Y > y && start(y) > X) y += 0.25;
    if (Y > y) out.push(X, y, front, X, Y, front);
  }));
  return out;
}
// The parts of layer l for Material colours. held = show the washers of an insulation board. short = how far the batt stops before its framing does. over = the cut of a layer lying on it
// Where the layer is: behind = on the room side of the framing, out = outside it, where no membrane is clear, second = under another layer of the same boards,
// straps = under strapping, rails = an air space with metal cladding on it
export function paintedParts(l, w, h, flat, before, cut, short, held, over, { behind, out, second, straps, rails }) {
  const list = rails ? [{ look: "metal", list: every(24, h - 2, 12).map(y => [0, y, 0, w, 1.5, l.t]) }] : shapes(l, w, h, flat, before, undefined, cut);
  const parts = list.map(p => {
    const framing = /wood|metal/.test(p.look) && (l.fx || l.frame || rails || L.M[l.m].k === "joist"), look = framing || p.look === "mortar" ? p.look : p.look === "gypsum" && behind ? "kraft" : p.look === "batt" || l.m === "strap" ? p.look : out && /^(vcl|poly)$/.test(l.m) ? "wrb" : PAINT[l.m] || p.look;
    const own = cut && p.look === "batt" ? { ...cut, c: cut.c - short } : cut && p.look === "mortar" ? { ...cut, c: cut.c - 0.03 } : cut;
    if (p.look === "batt" && p.list[0][2] < 0) p.list = p.list.map(([x, y, z, W, H, D]) => [x, y, z - 0.15, W, H, D - 0.15]); // clear of the framing, whose lines would show through
    const geo = boxes(p.list, own, VARY[look], look === "plywood" ? "always" : look === "wood", /batt|board|wood|ply/.test(look)), joints = geo ? jointLines(p.list[0], l.m === "toprock" ? "roofboard" : look, h, own, over, second) : [];
    // Between two rows of studs the insulation is three batts deep
    if (geo && look === "batt" && l.fx?.ft === "dbl") {
      const side = y => Math.min(p.list[0][0] + p.list[0][3], own ? edgeAt(own, y) : w) + 0.03;
      for (const z of [-3.5, 3.5 - l.t]) for (let y = 1; y < h - 1; y++) joints.push(side(y), y, z, side(y + 1), y + 1, z);
    }
    return { look, geo, joints };
  }).filter(p => p.geo);
  // Tape over the seams of sheathing with a membrane, 3 3/4 inches wide
  const seam = SHEET.ply[2], tape = l.m === "zip" && h > 50 && boxes([[0, 46.1, 0.05, w, 3.8, 0.04], ...(w > seam + 1.9 ? [[seam - 1.9, 0, 0.05, 3.8, 46.1, 0.04]] : [])], cut);
  if (tape) parts.unshift({ look: "tape", geo: tape, joints: [] });
  return held && /^(board|cavity)$/.test(L.M[l.m].k) ? [...parts, ...washers(w, h, cut, over, straps ? 8.75 : 16.75)] : parts;
}

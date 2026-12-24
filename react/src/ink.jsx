// The 3D view drawn like the 3D details in the ROCKWOOL guides: black lines on white, insulation tinted, membranes hatched,
// timber ends crossed, batts looped, and named leaders down the right side. Line weights are the guide's, in points
import { useEffect, useMemo, useRef } from "react";
import { useFrame, useThree } from "@react-three/fiber";
import { CanvasTexture, EdgesGeometry, MeshBasicMaterial, RepeatWrapping, SRGBColorSpace, Vector3 } from "three";
import { LineMaterial } from "three/examples/jsm/lines/LineMaterial.js";
import { LineSegments2 } from "three/examples/jsm/lines/LineSegments2.js";
import { LineSegmentsGeometry } from "three/examples/jsm/lines/LineSegmentsGeometry.js";
import { dice } from "./parts.js";

const SMALL = 560, scaleOf = width => width < SMALL ? 1.1 : 1.6, HOT = "#FFE0A3", TINT = { batt: "#E1E3C6", board: "#E1E3C6" }, HATCH = { membrane: 9, poly: 9, abi: 3.6 }; // hatch spacing in points
const pens = {}, pen = (px, color = 0) => pens[px + "/" + color] ??= new LineMaterial({ color, linewidth: px });
// Lines of an even width on the page, from runs of [x, y, z, x2, y2, z2]
export const strokes = (at, px, color) => { const o = new LineSegments2(new LineSegmentsGeometry().setPositions(at), pen(px, color)); o.raycast = () => null; return o; };

// Light grey marks on white, one tile being 24 inches
const marks = {
  stucco: g => { const r = dice(41); g.strokeStyle = g.fillStyle = "#BDBDBD"; for (let i = 0; i < 26; i++) { const x = r() * 490, y = r() * 490, s = 6 + r() * 7; g.beginPath(); g.moveTo(x, y); g.lineTo(x + s, y + s * 0.3); g.lineTo(x + s * 0.4, y + s); g.closePath(); g.stroke(); } for (let i = 0; i < 160; i++) g.fillRect(r() * 512, r() * 512, 2, 2); },
  sheath: g => { g.fillStyle = "#9A9A9A"; for (let y = 4; y < 512; y += 16) for (let x = 4; x < 512; x += 16) g.fillRect(x + (y % 32 > 8 ? 8 : 0), y, 2, 2); }
};
marks.stone = g => { // pebbles, two rows out of step so the tile repeats
  const r = dice(23); g.strokeStyle = "#000";
  for (let i = 0; i < 12; i++) for (let j = 0; j < 12; j++) {
    const s = 512 / 12, x = s * (i + 0.5 + (j % 2) / 2), y = s * (j + 0.5), a = s * (0.3 + r() * 0.2), b = s * (0.26 + r() * 0.18), turn = r() * 3;
    for (const X of [x, x - 512]) { g.beginPath(); g.ellipse(X, y, a, b, turn, 0, 7); g.stroke(); }
  }
};
marks.concrete = marks.stucco;
const tiles = {};
function tile(look) {
  if (!marks[look]) return null;
  if (tiles[look]) return tiles[look];
  const c = document.createElement("canvas"); c.width = c.height = 512;
  const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, 512, 512); g.lineWidth = 1.5; marks[look](g);
  const t = new CanvasTexture(c); t.wrapS = t.wrapT = RepeatWrapping; t.colorSpace = SRGBColorSpace; t.anisotropy = 8;
  return tiles[look] = t;
}

// Flat colour with no light on it, pushed back a little so the lines on it stay whole. Membrane hatch keeps 45 degrees on the page
function fill(look) {
  const m = new MeshBasicMaterial({ map: tile(look), polygonOffset: true, polygonOffsetFactor: 1.5, polygonOffsetUnits: 2, toneMapped: false }), gap = HATCH[look];
  if (gap) {
    m.onBeforeCompile = s => {
      s.uniforms.px = m.userData.px = { value: 1 };
      s.fragmentShader = "uniform float px;\n" + s.fragmentShader.replace("#include <dithering_fragment>", `
        float d = abs(mod(gl_FragCoord.x - gl_FragCoord.y, ${gap.toFixed(1)} * px) - ${(gap / 2).toFixed(2)} * px) * 0.7071;
        gl_FragColor.rgb = mix(vec3(0.07), gl_FragColor.rgb, smoothstep(-0.6, 0.6, d - 0.36 * px));`);
    };
    m.customProgramCacheKey = () => "hatch" + gap;
  }
  return m;
}

export function Ink({ part, hot }) {
  const dpr = useThree(s => s.viewport.dpr), scale = useThree(s => scaleOf(s.size.width)), mat = useMemo(() => fill(part.look), [part.look]);
  const lines = useMemo(() => {
    const own = part.ink || [], edges = part.look in HATCH ? null : new EdgesGeometry(part.geo, 20);
    const all = [...(edges ? [[part.look in TINT || part.many ? 0.42 : 0.84, edges.attributes.position.array]] : []), ...own];
    edges?.dispose();
    return all.filter(q => q[1].length).map(([pt, at]) => strokes(at, pt * scale));
  }, [part, scale]);
  useEffect(() => () => lines.forEach(o => o.geometry.dispose()), [lines]);
  useEffect(() => () => mat.dispose(), [mat]);
  useFrame(() => { if (mat.userData.px) mat.userData.px.value = scale * dpr; });
  return <mesh geometry={part.geo}><primitive object={mat} attach="material" color={hot ? HOT : !part.plain && TINT[part.look] || "#fff"} />{lines.map(o => <primitive key={o.uuid} object={o} />)}</mesh>;
}

// ---------- Leaders ----------
export const room = width => width < SMALL ? width * 0.36 : 216; // kept clear for the names
const crosses = (a, b) => { // a and b are [x, y, x2, y2]
  const side = (p, x, y) => Math.sign((p[2] - p[0]) * (y - p[1]) - (p[3] - p[1]) * (x - p[0]));
  return side(a, b[0], b[1]) !== side(a, b[2], b[3]) && side(b, a[0], a[1]) !== side(b, a[2], a[3]);
};

// Finds each name's point on the page and draws the arrows to them. box holds an svg, then one element per name
export function Leaders({ names, groups, box }) {
  const { camera, size, invalidate } = useThree(), at = useMemo(() => new Vector3(), []);
  useEffect(() => { invalidate(); });
  useFrame(() => {
    const [svg, ...tags] = box.current?.children || [], { width, height } = size;
    if (tags.length !== names.length) return;
    const left = width - room(width), small = width < SMALL, elbow = left - (small ? 8 : 14);
    let list = names.flatMap((q, k) => {
      const g = groups.current[q.key];
      if (!g) return [];
      g.updateWorldMatrix(true, false); g.localToWorld(at.set(q.x, q.y, 0)).project(camera);
      return [{ el: tags[k], x: (at.x + 1) / 2 * width, y: (1 - at.y) / 2 * height, h: tags[k].offsetHeight }];
    }).sort((a, b) => a.y - b.y);
    // Names spread down the page, then any two whose arrows cross change places
    const place = () => { const free = Math.max(0, height - 16 - list.reduce((n, q) => n + q.h, 0)), gap = Math.min(free / list.length, small ? 14 : 30); let y = (height - list.reduce((n, q) => n + q.h + gap, -gap)) / 2; list.forEach(q => { q.top = y; q.mid = y + (small ? 7 : 8); y += q.h + gap; }); };
    place();
    for (let turn = 0, moved = true; moved && turn < 40; turn++) {
      moved = false;
      for (let i = 0; i < list.length - 1; i++) { const a = list[i], b = list[i + 1]; if (crosses([a.x, a.y, elbow, a.mid], [b.x, b.y, elbow, b.mid])) { list[i] = b; list[i + 1] = a; place(); moved = true; } }
    }
    let d = "", heads = "";
    for (const q of list) {
      q.el.style.transform = `translate(${left}px,${q.top}px)`;
      const n = Math.hypot(q.x - elbow, q.y - q.mid) || 1, ux = (elbow - q.x) / n, uy = (q.mid - q.y) / n, L = small ? 9 : 14, B = L / 6; // the guide's 9 by 3 arrow
      d += `M${left - 4},${q.mid}H${elbow}L${q.x + ux * L},${q.y + uy * L}`;
      heads += `M${q.x},${q.y}L${q.x + ux * L - uy * B},${q.y + uy * L + ux * B}L${q.x + ux * L + uy * B},${q.y + uy * L - ux * B}Z`;
    }
    svg.children[0].setAttribute("d", d); svg.children[1].setAttribute("d", heads);
  });
  return null;
}

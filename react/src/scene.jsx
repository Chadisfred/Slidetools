// The assembly as solid layers in 3D, cut back one behind the other. Drag to turn it, slide to pull it apart
import { useEffect, useRef, useState } from "react";
import { motion, useMotionValue, useSpring, useTransform } from "motion/react";
import { Slider } from "radix-ui";
import { GridPattern } from "./magic.jsx";

const ST = window.ST, A = ST.assembly, L = ST.assemblyLib;
const IN = 5, W = 60 * IN, H = 48 * IN; // px per inch, the piece of wall shown
// Faces by the kind of symbol, in the Material colours of the drawing. s = the cut edge, darker than the face
const FACE = {
  batt: ["#DDDDC1", "repeating-linear-gradient(92deg, #0000 0 7px, #0000000d 7px 8px)"],
  board: ["#BCBC83", "radial-gradient(#0000000f 1px, #0000 1.5px) 0 0 / 7px 7px"],
  wood: ["#E6CC8D", "repeating-linear-gradient(3deg, #0000 0 9px, #8a6a2a2b 9px 10px)"],
  strap: ["#0000", `repeating-linear-gradient(90deg, #E6CC8D 0 ${3 * IN}px, #0000 ${3 * IN}px ${16 * IN}px)`], // strips, with air between
  siding: ["#6E6257", `repeating-linear-gradient(180deg, #ffffff26 0 1px, #0000 2px ${6 * IN - 4}px, #00000059 ${6 * IN}px)`],
  brick: ["#A8583F", `linear-gradient(90deg, #d9cfc4 2px, #0000 2px) 0 0 / ${8 * IN}px ${5.4 * IN}px, linear-gradient(90deg, #d9cfc4 2px, #0000 2px) ${4 * IN}px ${2.7 * IN}px / ${8 * IN}px ${5.4 * IN}px, repeating-linear-gradient(180deg, #d9cfc4 0 2px, #0000 2px ${2.7 * IN}px)`],
  metal: ["#B9BEC1", `repeating-linear-gradient(90deg, #ffffff66 0 3px, #0000 6px ${8 * IN}px, #0003 ${8 * IN + 2}px)`],
  concrete: ["#BDBAB3", "radial-gradient(#00000026 1px, #0000 1.6px) 0 0 / 11px 13px"],
  gypsum: ["#EFEDE7", "none"],
  membrane: ["#A9A79F", "repeating-linear-gradient(135deg, #ffffff2e 0 6px, #0000 6px 12px)"]
};
function faceOf(l) {
  const m = L.M[l.m], name = (l.m + " " + m.n).toLowerCase(), k = m.k;
  if (/batt/.test(k)) return FACE.batt;
  if (/^(board|cavity)$/.test(k)) return FACE.board;
  if (/brick/.test(k)) return FACE.brick;
  if (/steel|metal|channel/.test(name) || /profile|rpanel|rc/.test(k)) return FACE.metal;
  if (/conc|gravel/.test(k)) return FACE.concrete;
  if (/lap|shingle/.test(k)) return FACE.siding;
  if (/strap|furr/.test(name)) return FACE.strap;
  if (/osb|plywood|wood|strap|joist|deck|subfloor/.test(name)) return FACE.wood;
  if (/gyp|stucco|plaster|cement/.test(name)) return FACE.gypsum;
  return A.soft(k) && k !== "gap" ? FACE.membrane : k === "gap" ? null : FACE.gypsum;
}
const VIEW = { wall: [-16, -38], floor: [58, -34], roof: [44, -34] };

export function Scene({ b }) {
  const { S } = b, flat = S.type !== "wall", [gap, setGap] = useState(0.35);
  const rx = useMotionValue(VIEW[S.type][0]), ry = useMotionValue(VIEW[S.type][1]);
  useEffect(() => { rx.set(VIEW[S.type][0]); ry.set(VIEW[S.type][1]); }, [S.type]);
  // The piece is drawn at one size and scaled to the room there is
  const room = useRef(null), scale = useMotionValue(1);
  useEffect(() => { const o = new ResizeObserver(([e]) => scale.set(Math.min(e.contentRect.width / 460, e.contentRect.height / 340))); o.observe(room.current); return () => o.disconnect(); }, []);
  const soft = { stiffness: 140, damping: 20 }, sx = useSpring(rx, soft), sy = useSpring(ry, soft);
  const turn = useTransform([sx, sy, scale], ([x, y, k]) => `scale3d(${k}, ${k}, ${k}) rotateX(${x}deg) rotate${flat ? "Z" : "Y"}(${y}deg)`);
  const depth = l => A.soft(L.M[l.m].k) && L.M[l.m].k !== "gap" ? 1.5 : Math.max(l.t * IN, 2);
  const n = S.layers.length, total = S.layers.reduce((t, l) => t + depth(l), 0) + (n - 1) * gap * 34;
  let z = total / 2;
  const layers = S.layers.map((l, i) => { const d = depth(l), at = z; z -= d + gap * 34; return { l, i, d, z: at }; });

  return <div id="asScene" className="relative grid h-full w-full touch-pan-y grid-rows-[minmax(0,1fr)_auto] select-none">
    <GridPattern width={24} height={24} className="stroke-line" />
    <motion.div ref={room} className="relative min-h-0 cursor-grab overflow-hidden active:cursor-grabbing" style={{ perspective: 1500 }}
      onPan={(e, p) => { ry.set(ry.get() + p.delta.x * 0.4); if (e.pointerType !== "touch") rx.set(Math.max(-80, Math.min(80, rx.get() - p.delta.y * 0.3))); }}>
      <motion.div className="absolute top-1/2 left-1/2" style={{ width: W, height: H, marginLeft: -W / 2, marginTop: -H / 2, transformStyle: "preserve-3d", transform: turn }}>
        {layers.map(({ l, i, d, z }) => <Slab key={l.key} l={l} d={d} z={z} on={i === S.sel} w={W * (0.42 + 0.58 * (n > 1 ? i / (n - 1) : 1))} onPick={() => b.select(i)} i={i} />)}
      </motion.div>
    </motion.div>
    <div className="mx-auto flex w-full max-w-sm items-center gap-3 px-4 pb-2 text-xs text-muted">Together
      <Range label="Pull the layers apart" min={0} max={1} step={0.01} value={gap} onChange={setGap} />Apart</div>
  </div>;
}

function Slab({ l, d, z, w, on, i, onPick }) {
  const face = faceOf(l), spring = { type: "spring", stiffness: 170, damping: 24 };
  const fx = l.fx || A.parseFrame(l.frame), stud = (fx && fx.mat === "steel" ? FACE.metal : FACE.wood)[0], step = ((fx && fx.sp) || 16) * IN;
  // Studs or joists stand between the batts at their spacing
  const studs = fx ? `repeating-linear-gradient(90deg, ${stud} 0 ${1.5 * IN}px, #0000 ${1.5 * IN}px ${step}px)` : "none";
  const base = { position: "absolute", background: face ? `${face[1]}, ${face[0]}`.replace(/^none, /, "") : "#0000", outline: on ? "2px solid #171715" : "0.5px solid #0000004d" };
  const cover = fx && <span className="pointer-events-none absolute inset-0" style={{ background: studs }} />;
  if (!face && !fx) return null; // an air space is the gap itself
  return <motion.div data-i={i} initial={{ opacity: 0, z: z + 160 }} animate={{ opacity: 1, z, width: w }} transition={spring} onTap={onPick}
    className="absolute top-0 left-0 cursor-pointer" style={{ height: H, transformStyle: "preserve-3d" }}>
    <motion.div style={{ ...base, inset: 0 }}>{cover}</motion.div>
    <motion.div animate={{ width: d }} transition={spring} style={{ ...base, top: 0, right: 0, height: "100%", transformOrigin: "right", rotateY: -90, filter: "brightness(0.82)" }} />
    <motion.div animate={{ width: d }} transition={spring} style={{ ...base, top: 0, left: 0, height: "100%", transformOrigin: "left", rotateY: 90, filter: "brightness(0.76)" }} />
    <motion.div animate={{ height: d }} transition={spring} style={{ ...base, top: 0, left: 0, width: "100%", transformOrigin: "top", rotateX: -90, filter: "brightness(1.06)" }}>{cover}</motion.div>
    <motion.div animate={{ height: d }} transition={spring} style={{ ...base, bottom: 0, left: 0, width: "100%", transformOrigin: "bottom", rotateX: 90, filter: "brightness(0.7)" }} />
  </motion.div>;
}

export const Range = ({ label, value, onChange, onStart, ...p }) => <Slider.Root {...p} value={[value]} onPointerDown={onStart} onValueChange={([v]) => onChange(v)} className="relative flex h-8 flex-1 touch-none items-center">
  <Slider.Track className="relative h-1 grow rounded-full bg-field-line"><Slider.Range className="absolute h-full rounded-full bg-accent" /></Slider.Track>
  <Slider.Thumb aria-label={label} className="block size-5 cursor-grab rounded-full border-2 border-accent bg-card transition-transform hover:scale-110 active:scale-95 active:cursor-grabbing" />
</Slider.Root>;

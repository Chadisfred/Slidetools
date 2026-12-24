// The assembly in 3D with three.js: each layer built from its real parts and cut back to show the next.
// Drag to turn it, pinch or scroll to zoom, slide to pull it apart, click a layer to select it.
// It is drawn like the guide's 3D details, or in real materials with Material colours on
import { useEffect, useMemo, useRef, useState } from "react";
import { Canvas, useFrame, useThree } from "@react-three/fiber";
// Taken one by one: the package's index would add video and face tracking files to the build
import { Environment } from "@react-three/drei/core/Environment.js";
import { Lightformer } from "@react-three/drei/core/Lightformer.js";
import { OrbitControls } from "@react-three/drei/core/OrbitControls.js";
import { Html } from "@react-three/drei/web/Html.js";
import { EdgesGeometry, MathUtils } from "three";
import { GridPattern } from "./magic.jsx";
import { Ink, Leaders, room } from "./ink.jsx";
import { depthOf, isLine, LOOKS, partsOf, pattern } from "./parts.js";
import { Range, Seg } from "./ui.jsx";

const ST = window.ST, A = ST.assembly;
const APART = 7, SLOPE = 0.8; // inches, and how far a diagonal cut leans
const AMBER = "#FFB52E", VIEW = { wall: [0.62, 0.32, 1], floor: [0.55, 0.62, 1], roof: [0.75, 0.4, 1] };

const INK = { wall: { size: [50, 58], eye: [1.45, 0.24, 1], fov: 42, back: 1.72 }, floor: { size: [54, 42], eye: [0.75, 0.62, 1], fov: 34, back: 2.2 }, roof: { size: [54, 42], eye: [0.85, 0.3, 1], fov: 34, back: 2.25 } };

export default function Scene({ b, light }) {
  const { S } = b, ink = !S.colour, [gap, setGap] = useState(ink ? 0 : 0.35), [slope, setSlope] = useState(0), groups = useRef({}), box = useRef(null), [W, H] = ink ? INK[S.type].size : [64, 48], [lit, setLit] = useState(null), flat = S.type !== "wall" && S.type, n = S.layers.length;
  useEffect(() => { const f = e => setLit(e.detail === null ? null : +e.detail); addEventListener("lit", f); return () => removeEventListener("lit", f); }, []);
  // The cavity and its air space stay together, as the framing runs through both
  const [c0, c1] = A.coreRange(S.layers), stay = i => i >= c0 && i < c1;
  // How far each layer runs past the one in front. In the guide's style the cavity gets the most, to show its framing
  const run = S.layers.map((l, i) => !ink ? (i ? 0.6 / (n - 1) : n > 1 ? 0.4 : 1) : i === c0 ? 3.4 : ST.assemblyLib.M[l.m].k === "gap" ? 0 : i ? 1 : 2.2), whole = run.reduce((a, b) => a + b, 0) || 1;
  // A diagonal cut leans back up the wall. c is where each one meets the bottom, spread so every layer still shows
  let z = 0, cavity = 0, to = 0;
  const span = W + slope * H;
  const layers = S.layers.map((l, i) => {
    const from = to; to += run[i] / whole * span;
    const w = Math.min(W, to), it = { l, i, z, w, from, to, slope, near: ink ? Math.min(slope ? W * 0.7 : W - 3, Math.max(0, memberAt(from, to) - slope * H / 2)) : undefined, h: ink ? H : H * (0.82 + 0.18 * (n > 1 ? i / (n - 1) : 1)), before: i > c0 && i <= c1 ? cavity : 0 };
    if (i >= c0 && i <= c1) cavity += depthOf(l);
    z -= depthOf(l) + (stay(i) || i === n - 1 ? 0 : gap * APART);
    return it;
  });
  const tilt = S.type === "wall" ? 0 : S.type === "floor" ? -Math.PI / 2 : -Math.PI / 2 + Math.atan(8 / 12);
  const ground = S.type === "wall" ? -H / 2 : S.type === "floor" ? z / 2 : -H / 2;

  // What to name and where to point: on the part of each layer left showing, outermost lowest, framing on its member
  const names = !ink ? [] : layers.flatMap(({ l, i, from, to, near }) => [[l.text, from + (to - from) * (l.frame ? 0.8 : 0.5)], [l.frame, memberAt(from, to) + 0.7, near + 0.7]].filter(q => String(q[0] || "").trim()).map(([text, p, x]) => ({ text, p, x, i, key: l.key })));
  names.forEach((q, k) => {
    const y = H * (0.1 + 0.8 * (names.length > 1 ? k / (names.length - 1) : 0.5)), low = Math.max(0, (q.p - W) / SLOPE), high = Math.min(H, q.p / SLOPE);
    q.y = !slope ? y : q.x !== undefined ? (q.p - q.x) / slope : low + (high - low) * (0.15 + 0.7 * y / H);
    q.x = q.p - slope * q.y;
  });

  return <div id="asScene" className="relative grid h-full w-full grid-rows-[minmax(0,1fr)_auto] select-none">
    {!ink && <GridPattern width={24} height={24} className="stroke-line" />}
    <div className={"relative min-h-0 " + (ink ? "overflow-hidden rounded-lg bg-white shadow-lift" : "")}>
      <Canvas frameloop="demand" shadows="percentage" dpr={[1, 2]} camera={{ fov: 28, near: 5, far: 900 }} className="cursor-grab active:cursor-grabbing"
        fallback={<p className="p-6 text-sm text-muted">This device can't show 3D. The drawing still works.</p>} onPointerMissed={() => b.select(-1)}>
        <ambientLight intensity={0.55} />
        <directionalLight position={[70, 110, 90]} intensity={1.9} castShadow shadow-mapSize={[2048, 2048]} shadow-bias={-0.0006} shadow-normalBias={0.05}
          shadow-camera-left={-70} shadow-camera-right={70} shadow-camera-top={70} shadow-camera-bottom={-70} shadow-camera-far={320} />
        {/* Something for the metal to mirror, made here so nothing is downloaded */}
        <Environment frames={1} resolution={64}><Lightformer intensity={2.2} position={[0, 6, 4]} scale={[12, 4, 1]} /><Lightformer intensity={0.9} position={[-6, 1, 2]} scale={[4, 8, 1]} /></Environment>
        <Eye type={S.type} ink={ink} />
        <group rotation-x={tilt}><group position={[-W / 2, -H / 2, -z / 2]}>
          {layers.map(({ l, i, from, ...at }) => <Layer key={l.key} l={l} {...at} groups={groups} flat={flat} on={i === S.sel} lit={i === lit} onPick={() => b.select(i)} onPoint={v => light(v ? String(i) : null)} />)}
        </group></group>
        {ink && <Leaders names={names} groups={groups} box={box} />}
        {!ink && <mesh rotation-x={-Math.PI / 2} position-y={ground - 0.5} receiveShadow><planeGeometry args={[400, 400]} /><shadowMaterial opacity={0.16} /></mesh>}
      </Canvas>
      {ink && <div ref={box} id="asNames" className="pointer-events-none absolute inset-0 text-black" style={{ fontFamily: "Arial, Helvetica, sans-serif" }}>
        <svg className="absolute inset-0 h-full w-full" aria-hidden="true"><path fill="none" stroke="#000" strokeWidth="1" /><path /></svg>
        {names.map((q, k) => <button key={k} type="button" className={"pointer-events-auto absolute top-0 left-0 w-[calc(36%-6px)] cursor-pointer text-left text-[10px] leading-[1.15] min-[761px]:w-52 min-[761px]:text-[13px] " + (q.i === S.sel || q.i === lit ? "bg-[#FFE0A3]" : "")} onClick={() => b.select(q.i)} onPointerOver={() => light(String(q.i))} onPointerOut={() => light(null)}>{q.text}</button>)}
      </div>}
    </div>
    <div className="z-10 mx-auto flex w-full max-w-lg items-center gap-3 px-4 pt-1 pb-2 text-xs text-muted max-phone:px-0">
      <Seg id="asCut" label="Cut" title="How the layers are cut back" small options={[["straight", "Straight cut"], ["diagonal", "Diagonal cut"]]} value={slope ? "diagonal" : "straight"} onPick={v => setSlope(v === "diagonal" ? SLOPE : 0)} />
      <span className="ml-auto max-phone:hidden">Together</span><Range label="Pull the layers apart" min={0} max={1} step={0.01} value={gap} onChange={setGap} />Apart</div>
  </div>;
}

// Where a stud should stand in the part of a layer left showing
const memberAt = (from, to) => from + (to - from) * 0.3;

// Looks from the same corner for each type, far enough back for the room there is
function Eye({ type, ink }) {
  const { camera, size, invalidate } = useThree(), { width, height } = size;
  useEffect(() => {
    const look = INK[type], [x, y, z] = ink ? look.eye : VIEW[type], names = ink ? room(width) : 0, aspect = (width - names) / height;
    const far = (ink ? look.size[1] * look.back * Math.max(1, look.size[0] / look.size[1] / aspect) : 146 * Math.max(1, 1.3 / aspect)) / Math.hypot(x, y, z);
    camera.fov = ink ? look.fov : 28;
    if (ink) camera.setViewOffset(width, height, names / 2, 0, width, height); else camera.clearViewOffset();
    camera.updateProjectionMatrix();
    camera.position.set(x * far, y * far, z * far); camera.lookAt(0, 0, 0); invalidate();
  }, [type, ink, width, height]);
  // The names point at the outer side, so the guide's style can't be turned right round
  if (ink) return <OrbitControls key="ink" makeDefault enablePan={false} minDistance={60} maxDistance={500} minAzimuthAngle={-1.3} maxAzimuthAngle={1.45} maxPolarAngle={type === "wall" ? 2.4 : 1.5} />;
  return <OrbitControls makeDefault enablePan={false} minDistance={70} maxDistance={420} />;
}

function Layer({ l, z, w, h, before, near, to, slope, groups, flat, on, lit, onPick, onPoint }) {
  const at = useRef(null), ink = near !== undefined, { key, text, ...made } = l;
  // Rebuilt only when something that changes the parts does, and the old parts freed
  const parts = useMemo(() => partsOf(l, w, h, flat, before, near, slope ? { slope, c: to } : null).map(p => ({ ...p, edges: ink || p.soft ? null : new EdgesGeometry(p.geo, 20) })), [JSON.stringify(made), /i-?joist/i.test(text || ""), w, h, flat, before, near, slope, to]);
  useEffect(() => { const all = groups.current; all[l.key] = at.current; return () => { delete all[l.key]; }; }, [l.key]);
  useEffect(() => () => parts.forEach(p => { p.geo.dispose(); p.edges?.dispose(); }), [parts]);
  // Slides to its place, and asks for frames only while it is moving
  useFrame(({ invalidate }, dt) => {
    const p = at.current.position, off = Math.abs(p.z - z) > 0.02;
    p.z = off ? MathUtils.damp(p.z, z, 9, Math.min(dt, 0.05)) : z;
    if (off) invalidate();
  });
  const start = useMemo(() => [0, 0, z + 30], []), hot = on || lit;
  return <group ref={at} position={start} onClick={e => { e.stopPropagation(); if (e.delta < 6) onPick(); }} onPointerOver={e => { e.stopPropagation(); if (e.pointerType !== "touch") onPoint(true); }} onPointerOut={() => onPoint(false)}>
    {parts.map((p, i) => {
      if (ink) return <Ink key={i} part={p} hot={hot} />;
      const [colour, roughness, metalness] = LOOKS[p.look], map = pattern(p.look);
      return <mesh key={i} geometry={p.geo} castShadow receiveShadow>
        <meshStandardMaterial map={map} color={map ? "#fff" : colour} roughness={roughness} metalness={metalness} flatShading={!!p.soft} transparent={p.look === "poly"} opacity={p.look === "poly" ? 0.72 : 1} emissive={AMBER} emissiveIntensity={hot ? 0.22 : 0} />
        {p.edges && <lineSegments geometry={p.edges} raycast={() => null}><lineBasicMaterial color="#171715" transparent opacity={hot ? 0.8 : 0.28} /></lineSegments>}
      </mesh>;
    })}
    {hot && !ink && parts.length > 0 && <Html position={[w, h, 0]} zIndexRange={[5, 0]} style={{ pointerEvents: "none" }}>
      <div className="w-max max-w-44 -translate-y-full rounded-lg bg-card px-2 py-1 text-xs text-ink shadow-float">{l.text || l.frame || ST.assemblyLib.M[l.m].n}{!isLine(l) && <b className="ml-1 font-medium">{A.inch(l.t)}</b>}</div></Html>}
  </group>;
}

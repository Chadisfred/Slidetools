// The assembly in 3D with three.js: each layer built from its real parts and cut back to show the next.
// Drag to turn it, pinch or scroll to zoom, slide to pull it apart, click a layer to select it.
// It is drawn like the guide's 3D details, or in real materials with Material colours on
import { useEffect, useMemo, useRef, useState } from "react";
import { Canvas, useFrame, useThree } from "@react-three/fiber";
// Taken one by one: the package's index would add video and face tracking files to the build
import { OrbitControls } from "@react-three/drei/core/OrbitControls.js";
import { Html } from "@react-three/drei/web/Html.js";
import { DoubleSide, EdgesGeometry, MathUtils } from "three";
import { Ink, Leaders, room, strokes } from "./ink.jsx";
import { lineOf, shadeOf, surface } from "./paint.js";
import { depthOf, isLine, paintedParts, partsOf, shade } from "./parts.js";
import { Range, Seg } from "./ui.jsx";

const ST = window.ST, A = ST.assembly;
const APART = 7, SLOPE = 0.8; // inches, and how far a diagonal cut leans
const SWEEP = 0.55; // how far a curved cut swings back, as a part of the width
const AMBER = "#FFB52E", VIEW = { wall: [0.72, 0.2, 1], floor: [0.55, 0.62, 1], roof: [0.75, 0.4, 1] };

const INK = { wall: { size: [50, 58], eye: [1.45, 0.24, 1], fov: 42, back: 1.55 }, floor: { size: [54, 42], eye: [0.75, 0.62, 1], fov: 34, back: 2.2 }, roof: { size: [54, 42], eye: [0.85, 0.3, 1], fov: 34, back: 2.25 } };

export default function Scene({ b, light }) {
  const { S } = b, ink = !S.colour, [gap, setGap] = useState(0), [picked, setCut] = useState(null), cut = picked && !(ink && picked === "curved") ? picked : ink ? "straight" : "curved", slope = cut === "diagonal" ? SLOPE : 0, groups = useRef({}), box = useRef(null), [W, H] = ink ? INK[S.type].size : S.type === "wall" ? [62, 66] : [64, 50], curve = cut === "curved" && !ink ? SWEEP * W : 0, [lit, setLit] = useState(null), flat = S.type !== "wall" && S.type, n = S.layers.length;
  useEffect(() => { const f = e => setLit(e.detail === null ? null : +e.detail); addEventListener("lit", f); return () => removeEventListener("lit", f); }, []);
  // The cavity and its air space stay together, as the framing runs through both
  const [c0, c1] = A.coreRange(S.layers), stay = i => i >= c0 && i < c1;
  // How far each layer runs past the one in front. In the guide's style the cavity gets the most, to show its framing
  const run = S.layers.map((l, i) => !ink ? (ST.assemblyLib.M[l.m].k === "gap" && l.m !== "strap" ? 0.15 : i === c0 && l.frame ? 2.8 : i ? 1.1 : 1.6) : i === c0 ? 3.4 : ST.assemblyLib.M[l.m].k === "gap" ? 0 : i ? 1 : 2.2), whole = run.reduce((a, b) => a + b, 0) || 1;
  // A diagonal cut leans back up the wall. c is where each one meets the bottom, spread so every layer still shows
  let z = 0, cavity = 0, to = 0, front = null, air = false;
  const span = W + slope * H + curve;
  const layers = S.layers.map((l, i) => {
    const from = to; to += run[i] / whole * span;
    const w = Math.min(W, to), it = { l, i, z, w, from, to, slope, curve, short: curve && i === c0 ? (to - from) * 0.5 : 0, held: !flat && i < c0 && S.fast !== false,
      about: { behind: i >= c1, out: i < c0 && flat !== "floor", second: i > 0 && l.m === S.layers[i - 1].m, straps: S.layers.some((q, j) => j < i && q.m === "strap"), rails: !flat && l.m === "gap" && /^(profile|cmp)$/.test(i && ST.assemblyLib.M[S.layers[i - 1].m].k) },
      near: ink ? Math.min(slope ? W * 0.7 : W - 3, Math.max(0, memberAt(from, to) - slope * H / 2)) : undefined, h: H, before: i > c0 && i <= c1 ? cavity : 0 };
    if (i >= c0 && i <= c1) cavity += depthOf(l);
    // The layer in front that shades this one, and whether there is air between them
    if (ST.assemblyLib.M[l.m].k === "gap") air = true; else { if (front !== null && !ink) Object.assign(it, { front, air }); front = to; air = false; }
    z -= depthOf(l) + (stay(i) || i === n - 1 ? 0 : gap * APART);
    return it;
  });
  const fit = ink ? 1 : 1 - 0.2 * gap; // smaller as the layers spread, so they stay in view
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
    <div className="relative min-h-0 overflow-hidden rounded-lg bg-white shadow-lift">
      <Canvas frameloop="demand" shadows={ink ? false : "variance"} dpr={[1, 2]} camera={{ fov: 28, near: 5, far: 1500 }} className="cursor-grab active:cursor-grabbing"
        fallback={<p className="p-6 text-sm text-muted">This device can't show 3D. The drawing still works.</p>} onPointerMissed={() => b.select(-1)}>
        {/* Even light from the upper left, so each layer drops a soft shadow on the next one */}
        <hemisphereLight args={["#ffffff", "#cfcfcf", 1.55]} />
        <directionalLight position={[-58, 88, 150]} intensity={2.3} castShadow shadow-intensity={0.6} shadow-mapSize={[2048, 2048]} shadow-radius={11} shadow-blurSamples={24} shadow-bias={-0.0004}
          shadow-camera-left={-95} shadow-camera-right={95} shadow-camera-top={95} shadow-camera-bottom={-95} shadow-camera-near={40} shadow-camera-far={360} />
        <Eye type={S.type} ink={ink} />
        <group rotation-x={tilt} scale={fit}><group position={[-W / 2, -H / 2, -z / 2]}>
          {layers.map(({ l, i, from, ...at }) => <Layer key={l.key} l={l} {...at} gap={gap} groups={groups} flat={flat} on={i === S.sel} lit={i === lit} onPick={() => b.select(i)} onPoint={v => light(v ? String(i) : null)} />)}
        </group></group>
        {ink && <Leaders names={names} groups={groups} box={box} />}
        {!ink && <mesh rotation-x={-Math.PI / 2} position-y={(ground - 0.5) * fit} receiveShadow><planeGeometry args={[400, 400]} /><shadowMaterial opacity={0.07} /></mesh>}
      </Canvas>
      {ink && <div ref={box} id="asNames" className="pointer-events-none absolute inset-0 text-black" style={{ fontFamily: "Arial, Helvetica, sans-serif" }}>
        <svg className="absolute inset-0 h-full w-full" aria-hidden="true"><path fill="none" stroke="#000" strokeWidth="1" /><path /></svg>
        {names.map((q, k) => <button key={k} type="button" className={"pointer-events-auto absolute top-0 left-0 w-[calc(36%-6px)] cursor-pointer text-left text-[10px] leading-[1.15] min-[761px]:w-52 min-[761px]:text-[13px] " + (q.i === S.sel || q.i === lit ? "bg-[#FFE0A3]" : "")} onClick={() => b.select(q.i)} onPointerOver={() => light(String(q.i))} onPointerOut={() => light(null)}>{q.text}</button>)}
      </div>}
    </div>
    <div className="z-10 mx-auto flex w-full max-w-lg items-center gap-3 px-4 pt-1 pb-2 text-xs text-muted max-phone:px-0">
      <Seg id="asCut" label="Cut" title="How the layers are cut back" small options={[["straight", "Straight"], ["diagonal", "Diagonal"], ...(ink ? [] : [["curved", "Curved"]])]} value={cut} onPick={setCut} />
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
    const far = (ink ? look.size[1] * look.back * Math.max(1, look.size[0] / look.size[1] / aspect) : (type === "wall" ? 296 : 330) * Math.max(1, 1.05 / aspect)) / Math.hypot(x, y, z);
    camera.fov = ink ? look.fov : 15;
    if (ink) camera.setViewOffset(width, height, names / 2, 0, width, height); else camera.clearViewOffset();
    camera.updateProjectionMatrix();
    camera.position.set(x * far, y * far, z * far); camera.lookAt(0, 0, 0); invalidate();
  }, [type, ink, width, height]);
  // The names point at the outer side, so the guide's style can't be turned right round
  if (ink) return <OrbitControls key="ink" makeDefault enablePan={false} minDistance={60} maxDistance={500} minAzimuthAngle={-1.3} maxAzimuthAngle={1.45} maxPolarAngle={type === "wall" ? 2.4 : 1.5} />;
  return <OrbitControls makeDefault enablePan={false} minDistance={130} maxDistance={800} />;
}

function Layer({ l, z, w, h, before, near, to, slope, curve, short, held, about, front, air, gap, groups, flat, on, lit, onPick, onPoint }) {
  const at = useRef(null), ink = near !== undefined, { key, text, ...made } = l;
  // Nothing under a layer that lies on this one is drawn, as it would show through
  const lies = front > 0 && !air && gap === 0;
  // Rebuilt only when something that changes the parts does, and the old parts freed
  const parts = useMemo(() => {
    const over = lies ? { curve, slope, h, c: front } : null, cut = curve ? { curve, c: to, h, slope: 0 } : slope ? { slope, c: to } : null;
    if (ink) return partsOf(l, w, h, flat, before, near, cut);
    return paintedParts(l, w, h, flat, before, cut, short, held, over, about).map(p => { const e = new EdgesGeometry(p.geo, 24), at = [...e.attributes.position.array, ...p.joints]; e.dispose(); return { ...p, line: at.length ? strokes(at, 0.85, lineOf(p.look)) : null }; });
  }, [JSON.stringify(made), /i-?joist/i.test(text || ""), w, h, flat, before, near, slope, curve, short, held, JSON.stringify(about), lies && front, to]);
  // Goes as the layers are pulled apart, when the light's own shadows take over
  const dim = useMemo(() => front && shade({ curve, slope, h, c: front }, w, h, ...(air ? [2, 0.42, 0.55, 0.4] : [5, 0.22, 0, 0]), { curve, slope, h, c: to - short }), [front, air, curve, slope, h, w, to, short]);
  useEffect(() => () => dim?.dispose(), [dim]);
  useEffect(() => { const all = groups.current; all[l.key] = at.current; return () => { delete all[l.key]; }; }, [l.key]);
  useEffect(() => () => parts.forEach(p => { p.geo.dispose(); p.line?.geometry.dispose(); }), [parts]);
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
      const clear = p.look === "poly" ? 0.5 : p.look === "vcl" ? 0.82 : 1;
      return <mesh key={i} geometry={p.geo} castShadow={clear === 1} receiveShadow>
        <meshLambertMaterial map={surface(p.look)} vertexColors toneMapped={false} transparent={clear < 1} opacity={clear} emissive={AMBER} emissiveIntensity={hot ? 0.22 : 0} polygonOffset polygonOffsetFactor={1} polygonOffsetUnits={1} />
        {p.line && <primitive object={p.line} />}
      </mesh>;
    })}
    {dim && parts.some(p => !/wood|metal/.test(p.look)) && gap < 0.98 && <mesh geometry={dim} renderOrder={1} raycast={() => null}><meshBasicMaterial color={shadeOf(parts.at(-1).look === "washer" ? "board" : parts.at(-1).look)} toneMapped={false} vertexColors transparent opacity={1 - gap} depthWrite={false} side={DoubleSide} /></mesh>}
    {hot && !ink && parts.length > 0 && <Html position={[w, h, 0]} zIndexRange={[5, 0]} style={{ pointerEvents: "none" }}>
      <div className="w-max max-w-44 -translate-y-full rounded-lg bg-card px-2 py-1 text-xs text-ink shadow-float">{l.text || l.frame || ST.assemblyLib.M[l.m].n}{!isLine(l) && <b className="ml-1 font-medium">{A.inch(l.t)}</b>}</div></Html>}
  </group>;
}

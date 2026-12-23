// The assembly in 3D with three.js: each layer built from its real parts and cut back to show the next.
// Drag to turn it, pinch or scroll to zoom, slide to pull it apart, click a layer to select it
import { useEffect, useMemo, useRef, useState } from "react";
import { Canvas, useFrame, useThree } from "@react-three/fiber";
// Taken one by one: the package's index would add video and face tracking files to the build
import { Environment } from "@react-three/drei/core/Environment.js";
import { Lightformer } from "@react-three/drei/core/Lightformer.js";
import { OrbitControls } from "@react-three/drei/core/OrbitControls.js";
import { Html } from "@react-three/drei/web/Html.js";
import { EdgesGeometry, MathUtils } from "three";
import { GridPattern } from "./magic.jsx";
import { depthOf, isLine, LOOKS, partsOf, pattern } from "./parts.js";
import { Range } from "./ui.jsx";

const ST = window.ST, A = ST.assembly;
const W = 64, H = 48, APART = 7; // inches
const AMBER = "#FFB52E", VIEW = { wall: [0.62, 0.32, 1], floor: [0.55, 0.62, 1], roof: [0.75, 0.4, 1] };

export default function Scene({ b, light }) {
  const { S } = b, [gap, setGap] = useState(0.35), [lit, setLit] = useState(null), flat = S.type !== "wall", n = S.layers.length;
  useEffect(() => { const f = e => setLit(e.detail === null ? null : +e.detail); addEventListener("lit", f); return () => removeEventListener("lit", f); }, []);
  // The cavity and its air space stay together, as the framing runs through both
  const [c0, c1] = A.coreRange(S.layers), stay = i => i >= c0 && i < c1;
  let z = 0, cavity = 0;
  const layers = S.layers.map((l, i) => {
    const it = { l, i, z, before: i > c0 && i <= c1 ? cavity : 0 };
    if (i >= c0 && i <= c1) cavity += depthOf(l);
    z -= depthOf(l) + (stay(i) || i === n - 1 ? 0 : gap * APART);
    return it;
  });
  const tilt = S.type === "wall" ? 0 : S.type === "floor" ? -Math.PI / 2 : -Math.PI / 2 + Math.atan(8 / 12);
  const ground = S.type === "wall" ? -H / 2 : S.type === "floor" ? z / 2 : -H / 2;

  return <div id="asScene" className="relative grid h-full w-full grid-rows-[minmax(0,1fr)_auto] select-none">
    <GridPattern width={24} height={24} className="stroke-line" />
    <div className="relative min-h-0">
      <Canvas frameloop="demand" shadows="percentage" dpr={[1, 2]} camera={{ fov: 28, near: 5, far: 900 }} className="cursor-grab active:cursor-grabbing"
        fallback={<p className="p-6 text-sm text-muted">This device can't show 3D. The drawing still works.</p>} onPointerMissed={() => b.select(-1)}>
        <ambientLight intensity={0.55} />
        <directionalLight position={[70, 110, 90]} intensity={1.9} castShadow shadow-mapSize={[2048, 2048]} shadow-bias={-0.0006} shadow-normalBias={0.05}
          shadow-camera-left={-70} shadow-camera-right={70} shadow-camera-top={70} shadow-camera-bottom={-70} shadow-camera-far={320} />
        {/* Something for the metal to mirror, made here so nothing is downloaded */}
        <Environment frames={1} resolution={64}><Lightformer intensity={2.2} position={[0, 6, 4]} scale={[12, 4, 1]} /><Lightformer intensity={0.9} position={[-6, 1, 2]} scale={[4, 8, 1]} /></Environment>
        <Eye type={S.type} />
        <group rotation-x={tilt}><group position={[-W / 2, -H / 2, -z / 2]}>
          {layers.map(({ l, i, z, before }) => <Layer key={l.key} l={l} z={z} before={before} flat={flat} step={n > 1 ? i / (n - 1) : 1} on={i === S.sel} lit={i === lit} onPick={() => b.select(i)} onPoint={v => light(v ? String(i) : null)} />)}
        </group></group>
        <mesh rotation-x={-Math.PI / 2} position-y={ground - 0.5} receiveShadow><planeGeometry args={[400, 400]} /><shadowMaterial opacity={0.16} /></mesh>
      </Canvas>
    </div>
    <div className="z-10 mx-auto flex w-full max-w-sm items-center gap-3 px-4 pb-2 text-xs text-muted">Together
      <Range label="Pull the layers apart" min={0} max={1} step={0.01} value={gap} onChange={setGap} />Apart</div>
  </div>;
}

// Looks from the same corner for each type, far enough back for the room there is
function Eye({ type }) {
  const { camera, size, invalidate } = useThree(), aspect = size.width / size.height;
  useEffect(() => {
    const [x, y, z] = VIEW[type], far = 146 * Math.max(1, 1.3 / aspect) / Math.hypot(x, y, z);
    camera.position.set(x * far, y * far, z * far); camera.lookAt(0, 0, 0); invalidate();
  }, [type, aspect]);
  return <OrbitControls makeDefault enablePan={false} minDistance={70} maxDistance={420} />;
}

function Layer({ l, z, before, flat, step, on, lit, onPick, onPoint }) {
  const at = useRef(null), w = W * (0.4 + 0.6 * step), h = H * (0.82 + 0.18 * step), { key, text, ...made } = l;
  // Rebuilt only when something that changes the parts does, and the old parts freed
  const parts = useMemo(() => partsOf(l, w, h, flat, before).map(p => ({ ...p, edges: p.soft ? null : new EdgesGeometry(p.geo, 20) })), [JSON.stringify(made), /i-?joist/i.test(text || ""), w, flat, before]);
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
      const [colour, roughness, metalness] = LOOKS[p.look], map = pattern(p.look);
      return <mesh key={i} geometry={p.geo} castShadow receiveShadow>
        <meshStandardMaterial map={map} color={map ? "#fff" : colour} roughness={roughness} metalness={metalness} flatShading={!!p.soft} transparent={p.look === "poly"} opacity={p.look === "poly" ? 0.72 : 1} emissive={AMBER} emissiveIntensity={hot ? 0.22 : 0} />
        {p.edges && <lineSegments geometry={p.edges} raycast={() => null}><lineBasicMaterial color="#171715" transparent opacity={hot ? 0.8 : 0.28} /></lineSegments>}
      </mesh>;
    })}
    {hot && parts.length > 0 && <Html position={[w, h, 0]} zIndexRange={[5, 0]} style={{ pointerEvents: "none" }}>
      <div className="w-max max-w-44 -translate-y-full rounded-lg bg-card px-2 py-1 text-xs text-ink shadow-float">{l.text || l.frame || ST.assemblyLib.M[l.m].n}{!isLine(l) && <b className="ml-1 font-medium">{A.inch(l.t)}</b>}</div></Html>}
  </group>;
}

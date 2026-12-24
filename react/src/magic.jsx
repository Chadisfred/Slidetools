// Five Magic UI parts (magicui.design), written to the props its docs publish, as its source could not be downloaded
// here. Each can be replaced by the original from the shadcn command on its docs page.
import { useEffect, useId, useRef, useState } from "react";
import { motion, useMotionValue, useReducedMotion, useSpring, useTransform } from "motion/react";

// A number that rolls to its new value. format is ours: Magic UI only prints decimals
export function NumberTicker({ value, startValue = 0, format = v => v.toFixed(0), className = "" }) {
  const still = useReducedMotion(), n = useMotionValue(startValue), soft = useSpring(n, { stiffness: 160, damping: 26 });
  useEffect(() => { if (still) soft.jump(value); else n.set(value); }, [value, still]);
  return <motion.span className={"inline-block tabular-nums " + className}>{useTransform(soft, format)}</motion.span>;
}

export function AnimatedCircularProgressBar({ value, max = 100, min = 0, gaugePrimaryColor, gaugeSecondaryColor, className = "" }) {
  const part = (value - min) / (max - min);
  return <svg viewBox="0 0 40 40" className={"-rotate-90 " + className} fill="none" strokeWidth="5" strokeLinecap="round" aria-hidden="true">
    <circle cx="20" cy="20" r="17" stroke={gaugeSecondaryColor} />
    <motion.circle cx="20" cy="20" r="17" stroke={gaugePrimaryColor} initial={false} animate={{ pathLength: part }} transition={{ type: "spring", stiffness: 120, damping: 22 }} />
  </svg>;
}

export function BlurFade({ children, duration = 0.4, delay = 0, offset = 6, direction = "down", blur = "6px", ...p }) {
  const axis = /left|right/.test(direction) ? "x" : "y", from = /right|down/.test(direction) ? -offset : offset;
  return <motion.div initial={{ opacity: 0, filter: `blur(${blur})`, [axis]: from }} animate={{ opacity: 1, filter: "blur(0px)", [axis]: 0 }} transition={{ delay, duration, ease: "easeOut" }} {...p}>{children}</motion.div>;
}

export function GridPattern({ width = 40, height = 40, x = -1, y = -1, strokeDasharray = "0", className = "" }) {
  const id = useId();
  return <svg aria-hidden="true" className={"pointer-events-none absolute inset-0 size-full " + className}>
    <defs><pattern id={id} width={width} height={height} x={x} y={y} patternUnits="userSpaceOnUse"><path d={`M.5 ${height}V.5H${width}`} fill="none" strokeDasharray={strokeDasharray} /></pattern></defs>
    <rect width="100%" height="100%" strokeWidth="0" fill={`url(#${id})`} />
  </svg>;
}

// A magnifying glass over its children, following the pointer or a finger. view is ours: what the glass shows, so that
// the children, their ids and their events are not on the page twice
export function Lens({ children, view, zoomFactor = 1.3, lensSize = 170, ariaLabel = "Zoom Area" }) {
  const [at, setAt] = useState(null), box = useRef(null);
  const follow = e => { const r = box.current.getBoundingClientRect(); setAt([e.clientX - r.left, e.clientY - r.top]); };
  return <div ref={box} role="region" aria-label={ariaLabel} className="relative grid w-full max-w-[1000px] touch-none cursor-zoom-in" onPointerDown={follow} onPointerMove={follow} onPointerLeave={() => setAt(null)}>
    {children}
    {at && <div aria-hidden="true" className="pointer-events-none absolute z-10 overflow-hidden rounded-full bg-white shadow-float" style={{ width: lensSize, height: lensSize, left: at[0] - lensSize / 2, top: at[1] - lensSize / 2 }}>
      <div className="absolute" style={{ width: box.current.offsetWidth, left: lensSize / 2 - at[0], top: lensSize / 2 - at[1], transform: `scale(${zoomFactor})`, transformOrigin: `${at[0]}px ${at[1]}px` }}>{view || children}</div>
    </div>}
  </div>;
}

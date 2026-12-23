// The layer editor: starters, the layer list and the material shelf
import { Fragment, memo, useEffect, useRef, useState } from "react";
import { motion, Reorder, useDragControls } from "motion/react";
import { toast } from "sonner";
import { ChevronDown, ChevronUp, GripVertical, X } from "./icons.jsx";
import { MATERIALS } from "./state.js";
import { Gallery } from "./extras.jsx";
import { Range } from "./scene.jsx";
import { Seg, Select, Swatch } from "./ui.jsx";

const ST = window.ST, A = ST.assembly, L = ST.assemblyLib;
const SHUT = "slideToolsAssemblyShelf";
const GLIDE = { duration: 0.28, ease: [0.22, 1, 0.36, 1] };
const FIELD = "w-full min-w-0 rounded-lg border border-transparent bg-transparent text-[13px] text-ink hover:border-line focus:border-accent focus:bg-card focus:outline-none ";
const COLS = "grid items-center gap-1 grid-cols-[12px_40px_minmax(0,1fr)_56px_24px_28px] ";
// On a phone the row in use makes room for its buttons
const PHONE = on => on ? "max-phone:grid-cols-[24px_40px_minmax(0,1fr)_64px_32px_36px] " : "max-phone:grid-cols-[24px_40px_minmax(0,1fr)_64px] ";

const PARTS = {
  wall: { ends: ["Exterior", "Interior"], hints: ["everything back to the studs", "from the studs into the room"], cavity: ["Stud cavity", "studs, size and spacing, insulation"] },
  int: { ends: ["Side 1", "Side 2"], hints: ["back to the studs", "from the studs into the room"], cavity: ["Stud cavity", "studs, size and spacing, insulation"] },
  floor: { ends: ["Top", "Bottom"], hints: ["down to the joists", "from the joists to the ceiling"], cavity: ["Joist cavity", "framing and insulation"] },
  roof: { ends: ["Exterior", "Interior"], hints: ["down to the rafters", "from the rafters into the room"], cavity: ["Rafter cavity", "framing and insulation"] }
};

export function Editor({ b }) {
  const { S } = b, keys = S.layers.map(l => l.key), [c0, c1, cf] = A.coreRange(S.layers);
  const parts = PARTS[S.type === "wall" && S.interior ? "int" : S.type], last = S.layers.length - 1;
  const bare = S.layers.map(({ key, ...l }) => l);
  const isNew = S.start === -1 && JSON.stringify(bare) === JSON.stringify(L.blank(S.type, S.interior));
  // The list reads in three parts: one side back to the framing, the framed cavity, the other side
  const head = (key, at, name, hint, bareSide) => <Fragment key={key}>
    <Head on={S.sel < 0 && S.ins === at} at={at} name={name} hint={hint} onPick={() => b.change(s => { if (at === "c") { s.sel = cf; s.ins = null; } else { s.sel = -1; s.ins = at; } }, "no")} />
    {bareSide && <p className="px-1 pt-1.5 pb-2 text-xs text-muted">Nothing here yet. Click the heading, then pick a layer from the shelf.</p>}
  </Fragment>;
  const plain = c0 < 0, shown = useRef(false); // rows present at the start don't slide in
  useEffect(() => { shown.current = true; }, []);

  return <div id="asEd">
    <label htmlFor="asStarts" className="mb-2 block text-xs font-medium text-muted">Start from</label>
    <div className="mb-6 flex gap-2"><Select id="asStarts" className="h-9 flex-1 px-2 text-[13px]" value={S.start === -1 && !isNew ? "" : S.start} onChange={e => b.start(+e.target.value)}>
      {S.start === -1 && !isNew && <option value="">Your own assembly</option>}
      <option value="-1">New, framing only</option>
      {L.STARTS[S.type].map((s, i) => <option key={i} value={i}>{s.n}</option>)}
    </Select><Gallery b={b} /></div>
    <h2 className="mb-2 text-xs font-medium text-muted">Layers</h2>
    {S.type === "wall" && <Seg id="asWall" label="Wall type" options={[["ext", "Exterior wall"], ["int", "Interior wall"]]} value={S.interior ? "int" : "ext"} onPick={b.setWall} />}
    {plain && <p className="px-1 py-0.5 text-xs text-muted">{parts.ends[0]}</p>}
    <Reorder.Group as="div" id="asRows" axis="y" values={keys} onReorder={b.reorder} className="mt-2 grid gap-0.5">
        {[...S.layers.flatMap((l, i) => [
          !plain && i === 0 && head("top", 0, parts.ends[0], parts.hints[0], c0 === 0),
          !plain && i === c0 && head("cavity", "c", parts.cavity[0], parts.cavity[1]),
          !plain && i === c1 + 1 && head("bottom", c1 + 1, parts.ends[1], parts.hints[1]),
          <Layer key={l.key} b={b} l={l} i={i} framed={i === cf} last={i === last} fresh={shown.current} />
        ]), !plain && c1 === last && head("bottom", c1 + 1, parts.ends[1], parts.hints[1], true)]}
    </Reorder.Group>
    {plain && <p className="px-1 py-0.5 text-xs text-muted">{parts.ends[1]}</p>}
    <Shelf add={b.add} colour={S.colour} />
  </div>;
}

// A section heading. Clicking it picks where the next shelf layer goes
const Head = ({ on, at, name, hint, onPick }) => <motion.div layout="position" transition={GLIDE} role="button" tabIndex={0} data-ins={at} title="Add the next layer from the shelf here" onClick={onPick}
  onKeyDown={e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); e.stopPropagation(); onPick(); } }}
  className={"as-sec mb-1 cursor-pointer rounded-t border-b border-line px-1 pt-4 pb-1 text-[13px] font-medium hover:bg-field " + (on ? "on shadow-under" : "")}>{name}<small className="ml-2 text-xs font-normal text-muted">{hint}</small></motion.div>;

function Layer({ b, l, i, framed, last, fresh }) {
  const { S, edit, select } = b, m = L.M[l.m], thin = A.soft(m.k) && m.k !== "gap", on = i === S.sel;
  const drag = useDragControls(), [size, setSize] = useState(null);
  const typing = fn => edit(s => { s.sel = i; s.ins = null; fn(s.layers[i]); }, "typing");
  // A moved layer keeps focus on the same button, or the other one when that has reached the end of the list
  const move = (e, by) => {
    const box = e.currentTarget.parentNode;
    b.move(i, i + by);
    requestAnimationFrame(() => { const c = box.querySelector(`[data-mv="${by}"]`); (c.disabled ? box.querySelector(":not([disabled])") : c)?.focus(); });
  };
  const mv = "grid h-4 w-6 cursor-pointer place-items-center rounded text-muted hover:bg-field hover:text-ink disabled:cursor-default disabled:opacity-30 max-phone:h-5 max-phone:w-8";
  const tools = on ? "" : " opacity-0 group-hover:opacity-100 group-focus-within:opacity-100 max-phone:!hidden";
  return <Reorder.Item as="div" value={l.key} layout="position" transition={GLIDE} dragListener={false} dragControls={drag} initial={fresh && { opacity: 0, y: -12 }} animate={{ opacity: 1, y: 0 }}
    whileDrag={{ zIndex: 5, boxShadow: "var(--float)" }} data-i={i} onClick={() => select(i)} onFocus={() => select(i)}
    className={"group relative rounded-[10px] bg-card " + (on ? "shadow-chosen" : "hover:bg-field")}>
    <div data-i={i} className={"as-row min-h-11 py-1 pr-2 pl-1 " + COLS + PHONE(on) + (on ? "on" : "")}>
      <span className="as-grip grid h-9 cursor-grab touch-none place-items-center text-muted" title="Drag to reorder" onPointerDown={e => { select(i); b.change(() => {}); drag.start(e); }}><GripVertical /></span>
      <Swatch id={l.m} colour={S.colour} className="h-[26px] w-10" />
      <textarea rows={1} data-f="text" value={l.text || ""} title={l.text} placeholder={i > 0 ? "Shares the callout above" : "Label"} aria-label={`Label for layer ${i + 1}`}
        onKeyDown={e => { if (e.key === "Enter") e.preventDefault(); }}
        // Names wrap in the list but stay one line, as pasted text may hold line breaks
        onChange={e => { const v = e.target.value.replace(/\s*[\r\n]+\s*/g, " "); typing(x => { x.text = v; }); }}
        className={FIELD + "field-sizing-content resize-none overflow-hidden px-2 py-1 leading-4 max-phone:leading-5"} />
      <input data-f="t" disabled={thin} placeholder={thin ? "line" : ""} aria-label="Thickness in inches or mm" value={size ?? (thin ? "" : A.inch(l.t).replace('"', ""))}
        // Typing replaces the size, so 3/4 typed over ½ reads as ¾. The typed text stays until you leave the field
        onFocus={e => e.target.select()} onBlur={() => setSize(null)}
        onChange={e => { const v = A.parseLen(e.target.value); setSize(e.target.value); if (v > 0) typing(x => { x.t = Math.min(v, 24); }); }}
        className={FIELD + "h-7 px-1.5 text-right tabular-nums max-phone:h-10"} />
      <span className={"grid" + tools}>
        <button data-mv="-1" className={mv} disabled={i === 0} title="Move this layer up" aria-label={`Move layer ${i + 1} up`} onClick={e => { e.stopPropagation(); move(e, -1); }}><ChevronUp /></button>
        <button data-mv="1" className={mv} disabled={last} title="Move this layer down" aria-label={`Move layer ${i + 1} down`} onClick={e => { e.stopPropagation(); move(e, 1); }}><ChevronDown /></button>
      </span>
      <button data-del="" className={"as-x grid size-7 cursor-pointer place-items-center rounded-md text-muted hover:bg-field hover:text-ink max-phone:size-9" + tools} title="Remove this layer" aria-label={`Remove layer ${i + 1}`} onClick={e => { e.stopPropagation(); b.remove(i); toast(`Removed ${l.text || m.n}`, { action: { label: "Undo", onClick: b.undo } }); }}><X /></button>
    </div>
    {on && !thin && !(framed || l.fx) && m.k !== "joist" && <div className="pr-3 pl-16 max-phone:pl-[72px]"><Range label={`Thickness of layer ${i + 1}`} min={0.125} max={Math.max(8, l.t)} step={0.125} value={l.t} onStart={() => b.change(() => {})} onChange={v => edit(s => { s.layers[i].t = v; }, "no")} /></div>}
    {l.frame !== undefined || (framed && m.k !== "joist") ? <>
      <input data-f="frame" value={l.frame || ""} aria-label={`Framing for layer ${i + 1}`} placeholder={S.type === "wall" ? 'Studs, size and spacing, e.g. 2x6 wood studs @ 16" o.c.' : 'Framing, e.g. 2x10 joists @ 16" o.c.'}
        onChange={e => { const v = e.target.value; typing(x => { x.frame = v; if (x.fx) x.fx = { ...x.fx, ...A.parseFrame(v) }; delete x.fa; }); }}
        className={FIELD + "ml-[60px] h-7 !w-[calc(100%-68px)] px-1.5 !text-muted max-phone:ml-[72px] max-phone:h-10 max-phone:!w-[calc(100%-80px)]"} />
      <FramePicks b={b} l={l} i={i} />
    </> : <Spacing b={b} l={l} i={i} kind={m.k} />}
  </Reorder.Item>;
}

const PICKS = "flex flex-wrap gap-x-3 gap-y-2 pt-1 pr-2 pb-2 pl-16 max-phone:pl-[72px]";
const Pick = ({ label, children }) => <div className="flex flex-col gap-1 text-xs text-muted">{label}{children}</div>;
const inches = vs => vs.map(v => [v, v + '"']);

// Framing picks under the cavity row: material, type, size and spacing, as the guided questions ask them
function FramePicks({ b, l, i }) {
  const { S } = b, set = (k, v) => b.edit(s => { L.setFrame(s.layers, i, s.type, s.interior, k, v); s.sel = i; });
  return <div className={PICKS}>{L.framePicks(L.frameAnswers(l, S.type, S.interior)).map(p => p.k === "oc"
    ? <Pick key="oc" label="On center spacing"><Seg label="On center spacing" attr="data-oc" options={inches(p.o.map(o => o.v))} value={p.v} onPick={v => set("oc", v)} /></Pick>
    : <Pick key={p.k} label={p.q.replace(/\?$/, "")}><Select data-pick={p.k} aria-label={p.q} value={p.v} onChange={e => set(p.k, e.target.value)} className="h-8 max-w-[170px] px-2 text-[13px]">{p.o.map(o => <option key={o.v} value={o.v}>{o.n}</option>)}</Select></Pick>)}</div>;
}

// Joists drawn in the layer itself, and resilient channels, keep their spacing on the layer
function Spacing({ b, l, i, kind }) {
  if (kind !== "joist" && kind !== "rc") return null;
  const label = kind === "rc" ? "Channel spacing" : "Joist spacing";
  return <div className={PICKS}><Pick label={label}><Seg label={label} attr="data-sp" options={inches(kind === "rc" ? ["12", "16", "24"] : ["12", "16", "19.2", "24"])} value={l.sp || L.M[l.m].sp}
    onPick={v => b.edit(s => { const x = s.layers[i]; x.sp = +v; x.text = String(x.text || "").replace(/@\s*[\d.]+"\s*o\.c\./, `@ ${v}" o.c.`); s.sel = i; })} /></Pick></div>;
}

const GROUPS = [...new Set(MATERIALS.map(m => m.g))];
function readShut() { try { return JSON.parse(localStorage.getItem(SHUT)) || []; } catch { return []; } }

// The materials. Each group folds away, and stays folded the next time the builder opens
const Shelf = memo(function Shelf({ add, colour }) {
  const [shut, setShut] = useState(readShut);
  const fold = (g, open) => {
    const next = open ? shut.filter(x => x !== g) : [...new Set([...shut, g])];
    setShut(next);
    try { localStorage.setItem(SHUT, JSON.stringify(next)); } catch { /* storage full or blocked */ }
  };
  return <div id="asShelf">
    <h2 className="mt-4 text-xs font-medium text-muted">Add below the selected layer or the clicked heading</h2>
    {GROUPS.map(g => {
      const ms = MATERIALS.filter(m => m.g === g);
      return <details key={g} data-g={g} className="mt-4" open={!shut.includes(g)} onToggle={e => fold(g, e.currentTarget.open)}>
        <summary className="cursor-pointer list-inside rounded-md py-1 text-[13px] font-medium hover:bg-field">{g} <small className="ml-1 font-mono text-xs text-muted">{ms.length}</small></summary>
        <div className="mt-2 grid grid-cols-[repeat(auto-fill,minmax(88px,1fr))] gap-2">
          {ms.map(m => <button key={m.id} data-add={m.id} title={"Add " + m.n} onClick={() => add(m.id)} className="grid cursor-pointer content-start justify-items-center gap-1 rounded-[10px] border border-line bg-card px-1 pt-1 pb-2 text-center text-xs leading-[1.3] transition-colors hover:border-accent-line hover:bg-field">
            <Swatch id={m.id} colour={colour} className="h-8 w-full" />{m.n}</button>)}
        </div>
      </details>;
    })}
  </div>;
}, (a, b) => a.colour === b.colour);

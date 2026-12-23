// The assembly builder window: guide or editor on the left, the drawing, its settings on the right
import { Activity, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import { motion, MotionConfig } from "motion/react";
import { Editor } from "./editor.jsx";
import { Guide } from "./guide.jsx";
import { sheetSvg, useBuilder } from "./state.js";
import { Btn, Kbd, Seg, Select, Switch } from "./ui.jsx";

const ST = window.ST, A = ST.assembly, L = ST.assemblyLib;

function App() {
  const b = useBuilder(), { S } = b, guide = S.mode === "guide", sheet = useRef(null), lit = useRef(null);
  const svg = useMemo(() => sheetSvg(S), [S]);

  // Pointing at a layer picks it out in the drawing, and it stays so when the drawing changes
  const light = i => {
    lit.current = i;
    const parts = [...sheet.current.querySelectorAll("[data-i]")];
    parts.forEach(p => p.classList.toggle("lit", p.dataset.i === i));
    sheet.current.classList.toggle("focus", parts.some(p => p.dataset.i === i));
  };
  useLayoutEffect(() => light(lit.current), [svg]);

  ST._assemblyDialog = { state: () => b.live.current }; // for the checks

  const keys = useRef(null);
  keys.current = e => onKey(e, b);
  useEffect(() => { const f = e => keys.current(e); addEventListener("keydown", f); return () => removeEventListener("keydown", f); }, []);

  return <MotionConfig reducedMotion="user">
    <Header b={b} svg={svg} />
    <main className="as-main grid min-h-0 flex-1 grid-cols-[clamp(320px,30vw,400px)_minmax(0,1fr)_clamp(224px,18vw,256px)] max-phone:flex max-phone:flex-col"
      onPointerOver={e => { if (e.pointerType !== "touch") light(e.target.closest("#asRows [data-i], #asSheet [data-i]")?.dataset.i ?? null); }} onPointerLeave={() => light(null)}>
      <motion.aside layoutScroll className="overflow-y-auto border-r border-line bg-card px-4 pt-4 pb-6 max-phone:overflow-visible max-phone:border-0 max-phone:px-3">{guide && <Guide b={b} />}
        <Activity mode={guide ? "hidden" : "visible"}><Editor b={b} /></Activity></motion.aside>
      <div className="as-stage relative grid place-items-center overflow-auto bg-canvas px-6 pt-6 pb-12 max-phone:sticky max-phone:top-0 max-phone:-order-1 max-phone:z-10 max-phone:border-b max-phone:border-line max-phone:p-3">
        <div id="asSheet" ref={sheet} className="aspect-video w-full max-w-[1000px] overflow-hidden rounded-lg bg-white shadow-lift" onClick={e => { const p = e.target.closest("[data-i]"); b.select(p ? +p.dataset.i : -1); }} dangerouslySetInnerHTML={{ __html: svg }} />
        <Hint guide={guide} />
      </div>
      <Settings b={b} />
    </main>
  </MotionConfig>;
}

function Header({ b, svg }) {
  const { S } = b, [msg, setMsg] = useState("");
  useEffect(() => { if (msg) { const t = setTimeout(() => setMsg(""), 3000); return () => clearTimeout(t); } }, [msg]);
  const copy = () => navigator.clipboard.writeText(A.flatten(svg)).then(() => setMsg("SVG copied"), () => setMsg("Copy was blocked"));
  return <header className="as-head flex flex-wrap items-center gap-x-3 gap-y-2 border-b border-line bg-card px-4 py-3 max-phone:px-3 max-phone:py-2">
    <h1 className="mr-2 font-display text-base font-medium max-phone:hidden">Assembly builder</h1>
    <Seg id="asMode" label="Mode" title="Guided questions or the full editor" options={[["guide", "Guided"], ["edit", "Editor"]]} value={S.mode} onPick={b.setMode} />
    {S.mode === "edit" && <Seg id="asType" label="Assembly type" options={[["wall", "Wall"], ["floor", "Floor"], ["roof", "Roof"]]} value={S.type} onPick={b.setType} />}
    <span id="asMsg" role="status" className="ml-auto text-xs text-ok">{msg}</span>
    <span className="text-xs text-muted">React trial</span>
    <Btn primary id="asCopy" title="Copy the drawing as SVG" onClick={copy}>Copy SVG</Btn>
  </header>;
}

const Hint = ({ guide }) => <div id="asHint" className="absolute inset-x-6 bottom-3 flex flex-wrap gap-x-4 gap-y-1 text-xs text-muted max-phone:hidden">
  {guide ? <><span><Kbd>1</Kbd> to <Kbd>9</Kbd> pick</span><span><Kbd>Enter</Kbd> next</span><span><Kbd>Backspace</Kbd> back</span></>
    : <><span>Click a layer to select it</span><span><Kbd>Alt+Up</Kbd> <Kbd>Alt+Down</Kbd> reorder</span><span><Kbd>Ctrl+Z</Kbd> undo</span></>}
  <span className="ml-auto">Starters follow the ROCKWOOL details. Check each project.</span>
</div>;

function Settings({ b }) {
  const { S } = b, set = (k, v) => b.change(s => { s[k] = v; });
  const row = (k, id, caption, label, title, options) => <><span className="mt-2 text-xs text-muted">{caption}</span><Seg small id={id} label={label} title={title} options={options} value={S[k]} onPick={v => set(k, v)} /></>;
  const h2 = "text-sm font-medium";
  return <section aria-label="Drawing settings" className="as-tools grid content-start gap-1 overflow-y-auto border-l border-line bg-card p-4 max-phone:overflow-visible max-phone:border-0 max-phone:border-t max-phone:pb-8">
    <h2 className={h2}>Drawing</h2>
    {S.type === "wall" && row("side", "asSide", S.interior ? "Side 1" : "Exterior", "Exterior side", "Which side of the drawing the exterior is on", [["left", "Left"], ["right", "Right"]])}
    {S.type !== "roof" && row("view", "asView", "View", "View", "Cut between the framing, or through it", [["section", "Section"], ["plan", S.type === "floor" ? "Across joists" : "Plan"]])}
    <label htmlFor="asStuds" className="mt-2 text-xs text-muted">Studs shown</label>
    <Select id="asStuds" title="How many studs or joists the plan shows: fewer draw larger" className="h-9 px-1.5 text-xs" value={S.studs} disabled={S.view !== "plan" || S.type === "roof"} onChange={e => set("studs", e.target.value)}>{["2", "3", "4", "5"].map(n => <option key={n}>{n}</option>)}</Select>
    <div className="grid pt-2">
      <Switch id="asBrk" on={!!S.brk} title="Break lines at both cut ends" onChange={() => set("brk", !S.brk)}>Break lines</Switch>
      <Switch id="asFast" on={S.fast} title="Show or hide screws and fasteners" onChange={() => set("fast", !S.fast)}>Fasteners</Switch>
      <Switch id="asColour" on={!!S.colour} title="Material colours instead of the PDF look" onChange={() => set("colour", !S.colour)}>Material colours</Switch>
    </div>
    <h2 className={h2 + " mt-3 border-t border-line pt-4"}>Callouts</h2>
    {row("out", "asOut", "Layout", "Layout", "Detail: callouts as on the detail sheets, scaled with the drawing. Slide: callout text set in points.", [["drawing", "Detail"], ["slide", "Slide"]])}
    {S.out === "slide" && row("pt", "asPt", "Text size", "Callout text size", "Callout text size on the slide", [["12", "12 pt"], ["14", "14 pt"], ["18", "18 pt"]])}
    {row("labels", "asLabels", "Style", "Callout style", "How layers are labelled", [["text", "Labels"], ["numbers", "Numbers"]])}
    {row("units", "asUnits", "Units", "Units", "Units in the labels", [["both", "in (mm)"], ["in", "in"], ["mm", "mm"]])}
  </section>;
}

function onKey(e, b) {
  const S = b.live.current, tag = document.activeElement.tagName, inField = /INPUT|TEXTAREA/.test(tag), inMenu = tag === "SELECT", mod = e.ctrlKey || e.metaKey, key = e.key.toLowerCase();
  const does = fn => { e.preventDefault(); fn(); };
  if (mod && !inField && key === "z") return does(e.shiftKey ? b.redo : b.undo);
  if (mod && !inField && key === "y") return does(b.redo);
  if (S.mode === "guide") {
    if (inField || inMenu || mod || e.altKey) return;
    const qs = L.active(S.A), q = qs[Math.min(S.step, qs.length)], o = q && /^[1-9]$/.test(e.key) && q.o(S.A)[+e.key - 1];
    if (o) does(() => b.pick(o.v));
    else if (e.key === "Enter" && tag !== "BUTTON") does(() => b.go(q ? "next" : "edit"));
    else if (e.key === "Backspace") does(() => b.go("back"));
    return;
  }
  if (S.sel < 0 || inMenu) return;
  // Alt+Up and Alt+Down move the selected layer, so the list can be reordered without dragging
  if (e.altKey && !mod && /^Arrow(Up|Down)$/.test(e.key)) does(() => b.move(S.sel, S.sel + (e.key === "ArrowUp" ? -1 : 1)));
  else if (/^(Delete|Backspace)$/.test(e.key) && !inField) does(() => b.remove(S.sel));
}

document.body.insertAdjacentHTML("afterbegin", `<svg width="0" height="0" style="position:absolute"><defs>${A.defs(0)}</defs></svg>`);
createRoot(document.getElementById("root")).render(<App />);

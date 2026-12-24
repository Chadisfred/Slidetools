// Guided mode: one question at a time, then a summary
import { useRef } from "react";
import { AnimatedCircularProgressBar, BlurFade } from "./magic.jsx";
import { Btn, Kbd, Swatch } from "./ui.jsx";

const L = window.ST.assemblyLib;
const nameOf = (q, a) => (q.o(a).find(o => o.v === a[q.k]) || {}).n || "";

export function Guide({ b }) {
  const { S, pick, go } = b, qs = L.active(S.A), n = qs.length, st = Math.min(S.step, n), q = qs[st];
  // A new question arrives from the side you are heading to
  const seen = useRef([st, 1]);
  if (seen.current[0] !== st) seen.current = [st, st > seen.current[0] ? 1 : -1];
  return <div id="asGuide">
    <div className="mb-4 flex flex-wrap gap-1">
      {qs.slice(0, st).map((x, i) => <button key={x.k} data-jump={i} title="Change this answer" onClick={() => go(i)} className="cursor-pointer rounded-lg border border-line bg-card px-2 py-1 text-xs hover:bg-field max-phone:min-h-10">{nameOf(x, S.A)}</button>)}
    </div>
    <BlurFade key={st} direction={seen.current[1] > 0 ? "left" : "right"} offset={14} duration={0.26} blur="3px">
      {q ? <>
        <p className="mb-2 flex items-center gap-2 text-xs text-muted tabular-nums"><AnimatedCircularProgressBar value={st + 1} max={n} gaugePrimaryColor="var(--accent)" gaugeSecondaryColor="var(--field-line)" className="size-5" />Question {st + 1} of {n}</p>
        <h2 className="mb-4 font-display text-2xl">{typeof q.q === "function" ? q.q(S.A) : q.q}</h2>
        <div className="grid gap-2">
          {q.o(S.A).map((o, i) => {
            const on = S.A[q.k] === o.v;
            return <button key={o.v} data-pick={o.v} onClick={() => pick(o.v)} className={"flex cursor-pointer items-center gap-3 rounded-[10px] border bg-card px-4 py-3 text-left transition active:scale-98 " + (on ? "border-transparent shadow-chosen" : "border-line hover:border-accent-line hover:bg-field")}>
              {o.m && <Swatch id={o.m} colour={S.colour} className="h-5 w-[54px]" />}
              <span className="min-w-0 flex-1"><b className="block text-sm font-medium">{o.n}</b>{o.d && <small className="text-xs text-muted">{o.d}</small>}</span>
              <Kbd on={on}>{i + 1}</Kbd>
            </button>;
          })}
        </div>
        <div className="mt-4 flex items-center gap-2">
          {st > 0 && <Btn data-nav="back" onClick={() => go("back")}>Back</Btn>}
          <Btn data-nav="next" title="Keep the highlighted answer" onClick={() => go("next")}>Next</Btn>
          <Btn data-nav="edit" className="ml-auto" onClick={() => go("edit")}>Skip to the editor</Btn>
        </div>
      </> : <div className="rounded-[10px] bg-field p-4">
        <h2 className="mb-1 font-display text-2xl">Your assembly is ready</h2>
        <p className="text-xs text-muted">Fine tune layers, thicknesses and labels in the editor, or {window.Office ? "place" : "copy"} it now.</p>
        <div className="mt-4 flex flex-wrap gap-2">
          <Btn primary data-nav="edit" onClick={() => go("edit")}>Fine tune in the editor</Btn>
          <Btn data-nav="back" onClick={() => go("back")}>Back</Btn>
          <Btn data-nav="restart" onClick={() => go("restart")}>Start over</Btn>
        </div>
      </div>}
    </BlurFade>
  </div>;
}

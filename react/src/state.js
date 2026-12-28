// The builder's state: one plain object, copied on every change, so undo is a list of earlier objects
import { useRef, useState } from "react";

const ST = window.ST, L = ST.assemblyLib;
export const MATERIALS = L.LIB;
const SLIDE = { w: 960, h: 540 };
const DEFAULTS = { labels: "text", units: "both", view: "section", side: "right", out: "slide", pt: "14", fast: true, studs: "4", font: "" };

// Layers get a key once, so React and Motion can follow a layer as it moves
function keyed(S) { S.layers.forEach(l => { l.key = l.key || "k" + Math.random().toString(36).slice(2); }); return S; }

// A starter by its index, or -1 for New: the framing alone
function starter(type, i) {
  const s = L.STARTS[type][i], interior = !!(s && s.int);
  return { type, start: i, interior, layers: s ? s.L() : L.blank(type, interior), sel: s ? -1 : 0, ins: null };
}
function answer(S) { Object.assign(S, { type: L.typeOf(S.A), layers: L.build(S.A), interior: S.A.kind === "int", sel: -1, start: -1 }); }

// What the panel left for the window: the last assembly, the text size, the deck's body font and the grid area (js/tools/assembly.js)
function handed() { try { return JSON.parse(localStorage.getItem("slideToolsAssembly")) || {}; } catch { return {}; } }
// Where the panel will place it: the grid area, or the slide less half an inch
// The area comes from the deck and goes into the page, so it must be four numbers
const given = handed().area, AREA = given && ["x", "y", "w", "h"].every(k => Number.isFinite(given[k])) ? given : { x: 36, y: 36, w: 888, h: 468 };

function first() {
  const { st, pt, font } = handed(), extra = { font: font || "", ...(pt && { pt: String(pt) }) };
  if (st && st.layers) return keyed({ ...DEFAULTS, mode: "edit", A: {}, step: 0, ...st, ...extra });
  const S = { ...DEFAULTS, ...extra, ...starter("wall", 0), mode: "guide", A: L.settle({}), step: 0 };
  answer(S);
  return keyed(S);
}

// before: the state of the page this one replaces, when a new version is published while it is open
export function useBuilder(before) {
  const [S, set] = useState(() => before && before.layers ? before : first());
  const live = useRef(S), past = useRef([]), future = useRef([]), lastPush = useRef(0), grabbed = useRef(false);
  const show = next => { live.current = next; set(next); };

  // log: "yes" adds an undo step, "typing" joins quick changes into one step, "no" adds none
  function change(fn, log = "yes") {
    const next = structuredClone(live.current), now = Date.now();
    fn(next);
    if (log === "yes" || (log === "typing" && now - lastPush.current > 900)) { past.current = [...past.current.slice(-79), live.current]; future.current = []; }
    if (log !== "no") lastPush.current = log === "typing" ? now : 0;
    show(keyed(next));
  }
  const edit = (fn, log) => change(s => { fn(s); s.start = -1; }, log);
  const step = (from, to) => { if (from.current.length) { to.current.push(live.current); show(from.current.pop()); } };

  return {
    S, live, change, edit,
    undo: () => step(past, future),
    redo: () => step(future, past),
    setType: v => { if (v !== live.current.type) change(s => Object.assign(s, starter(v, 0))); },
    start: (i, type) => change(s => Object.assign(s, starter(type || s.type, i), { mode: "edit" })),
    setMode: v => { if (v !== live.current.mode) change(s => { s.mode = v; if (v === "guide") { s.A = L.settle(s.A); answer(s); } }); },
    setWall: v => { if ((v === "int") !== live.current.interior) edit(s => {
      s.interior = v === "int";
      // A new assembly with nothing added yet takes the framing that suits the wall type
      if (s.layers.every(l => l.m === "gap" && l.fx)) { s.layers = L.blank("wall", s.interior); s.sel = 0; }
    }); },
    // A layer goes below the selected one, or where a heading was clicked. Insulation picked with the framed cavity
    // selected goes between the studs or joists instead
    add: id => edit(s => {
      const l = s.layers[s.sel];
      if (l && (l.fx || String(l.frame || "").trim()) && L.M[id].k === "batt") { s.sel = L.fillCavity(s.layers, s.sel, id, s.type); return; }
      const at = s.sel >= 0 ? s.sel + 1 : typeof s.ins === "number" ? s.ins : s.layers.length;
      s.layers.splice(at, 0, L.Ly(id)); s.sel = at; s.ins = null;
    }),
    remove: i => edit(s => { s.layers.splice(i, 1); s.sel = Math.min(s.sel, s.layers.length - 1); }),
    putBack: (i, l) => { if (!live.current.layers.some(x => x.key === l.key)) edit(s => { s.sel = Math.min(i, s.layers.length); s.layers.splice(s.sel, 0, l); }); },
    move: (i, to) => { if (to >= 0 && to < live.current.layers.length) edit(s => { s.layers.splice(to, 0, s.layers.splice(i, 1)[0]); s.sel = to; }); },
    // A drag is one undo step, added at its first move
    grab: () => { grabbed.current = true; },
    reorder: keys => { edit(s => {
      const sel = s.layers[s.sel]?.key;
      s.layers = keys.map(k => s.layers.find(l => l.key === k));
      s.sel = s.layers.findIndex(l => l.key === sel);
    }, grabbed.current ? "yes" : "no"); grabbed.current = false; },
    select: i => { if (i !== live.current.sel) change(s => { s.sel = i; s.ins = null; }, "no"); },
    // Guided questions. A changed answer resets the questions after it, so their defaults fit the new answer
    pick: v => change(s => {
      const qs = L.active(s.A), at = Math.min(s.step, qs.length), q = qs[at];
      if (!q) return;
      if (s.A[q.k] !== v) L.QS.slice(L.QS.indexOf(q) + 1).forEach(x => { delete s.A[x.k]; });
      s.A[q.k] = v; s.A = L.settle(s.A); answer(s); s.step = at + 1;
    }),
    go: act => change(s => {
      const n = L.active(s.A).length, at = Math.min(s.step, n);
      if (act === "back") s.step = Math.max(0, at - 1);
      else if (act === "next") s.step = at + 1;
      else if (act === "edit") { s.mode = "edit"; s.step = n; }
      else if (act === "restart") { s.A = L.settle({}); s.step = 0; answer(s); }
      else s.step = act;
    }, "no")
  };
}

// The drawing on a 16:9 slide, as it will be placed, and what to say when its callouts leave it no room
export function sheetOf(S) {
  const A = ST.assembly, { w, h } = SLIDE, a = AREA, t = A.fit(S, a.w, a.h, +S.pt);
  const svg = A.draw(S.out === "drawing" ? S : { ...S, ks: t.ks, lay: t.lay }, true);
  const inner = svg.replace(/^<svg /, `<svg x="${(a.x + (a.w - t.w) / 2).toFixed(2)}" y="${(a.y + (a.h - t.h) / 2).toFixed(2)}" `)
    .replace(/ width="[\d.]+" height="[\d.]+"/, ` width="${t.w.toFixed(2)}" height="${t.h.toFixed(2)}"`);
  const problem = t.fits ? "" : A.noRoom(S, a.w, a.h, +S.pt);
  return { problem, svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}"><rect width="${w}" height="${h}" fill="#fff"/>${inner}` +
    `<rect x="${a.x}" y="${a.y}" width="${a.w}" height="${a.h}" fill="none" stroke="#C9CDD6" stroke-dasharray="4 4" stroke-width="0.6"/></svg>` };
}

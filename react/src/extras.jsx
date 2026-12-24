// What the add-in's window doesn't have: search for everything, a picture gallery of starters, a panel for phones
import { useEffect, useMemo, useState } from "react";
import { Command } from "cmdk";
import { Dialog } from "radix-ui";
import { Drawer } from "vaul";
import { motion } from "motion/react";
import { MATERIALS } from "./state.js";
import { Btn, Kbd, Swatch } from "./ui.jsx";

const ST = window.ST, A = ST.assembly, L = ST.assemblyLib;
const TYPES = { wall: "Walls", floor: "Floors", roof: "Roofs" };
const starters = Object.keys(TYPES).flatMap(type => L.STARTS[type].map((s, i) => ({ type, i, n: s.n })));

export function useWide() {
  const q = useMemo(() => matchMedia("(min-width: 761px)"), []), [wide, set] = useState(q.matches);
  useEffect(() => { const f = () => set(q.matches); q.addEventListener("change", f); return () => q.removeEventListener("change", f); }, [q]);
  return wide;
}

// Ctrl+K: add any material, open any starter, change any setting by typing part of its name
export function Palette({ b, open, setOpen, actions }) {
  const run = fn => () => { setOpen(false); fn(); };
  const group = "px-2 py-1 text-xs text-muted [&_[cmdk-group-heading]]:px-2 [&_[cmdk-group-heading]]:py-1.5";
  const item = "flex min-h-10 cursor-pointer items-center gap-3 rounded-lg px-2 text-sm text-ink data-[selected=true]:bg-field data-[selected=true]:shadow-chosen";
  return <Command.Dialog open={open} onOpenChange={setOpen} label="Search the builder" loop overlayClassName="fixed inset-0 z-40 bg-black/30"
    contentClassName="fixed top-[12vh] left-1/2 z-50 w-[min(560px,calc(100vw-24px))] -translate-x-1/2 overflow-hidden rounded-2xl bg-card shadow-float">
    <Command.Input placeholder="Add a layer, open a starter, change a setting" className="h-14 w-full border-b border-line bg-transparent px-4 text-base outline-none placeholder:text-muted" />
    <Command.List className="max-h-[min(420px,60vh)] overflow-y-auto pb-2">
      <Command.Empty className="p-6 text-center text-sm text-muted">Nothing matches. Try a material such as gypsum or brick.</Command.Empty>
      <Command.Group heading="Add a layer" className={group}>{MATERIALS.map(m => <Command.Item key={m.id} value={m.n + " " + m.g + " " + m.id} onSelect={run(() => b.add(m.id))} className={item}><Swatch id={m.id} colour={b.S.colour} className="h-6 w-10" />{m.n}<span className="ml-auto text-xs text-muted">{m.g}</span></Command.Item>)}</Command.Group>
      <Command.Group heading="Start from" className={group}>{starters.map(s => <Command.Item key={s.type + s.i} value={"start " + s.type + " " + s.n} onSelect={run(() => b.start(s.i, s.type))} className={item}>{s.n}<span className="ml-auto text-xs text-muted">{TYPES[s.type]}</span></Command.Item>)}</Command.Group>
      <Command.Group heading="Do" className={group}>{actions.map(([name, fn, key]) => <Command.Item key={name} value={name} onSelect={run(fn)} className={item}>{name}{key && <span className="ml-auto"><Kbd>{key}</Kbd></span>}</Command.Item>)}</Command.Group>
    </Command.List>
  </Command.Dialog>;
}

// The drawing alone, cropped to its layers. An image keeps its clipping ids apart from the main drawing's
function thumb(type, i, colour) {
  const st = { type, view: "section", labels: "text", units: "both", side: "right", sel: -1, layers: L.STARTS[type][i].L(), colour };
  A.draw(st, false);
  const { svg, body: [x0, y0, x1, y1] } = A.draw.parts;
  return "data:image/svg+xml," + encodeURIComponent(svg.replace(/viewBox="[^"]*"/, `viewBox="${x0} ${y0} ${x1 - x0} ${y1 - y0}"`).replace(/ width="[\d.]+" height="[\d.]+"/, ` width="${x1 - x0}" height="${y1 - y0}"`));
}
function Card({ s, i, b, close }) {
  const src = useMemo(() => thumb(s.type, s.i, b.S.colour), [s, b.S.colour]);
  return <motion.button initial={{ opacity: 0, y: 12 }} animate={{ opacity: 1, y: 0 }} transition={{ delay: Math.min(i, 12) * 0.03 }} whileHover={{ y: -3 }} whileTap={{ scale: 0.98 }} onClick={() => { b.start(s.i, s.type); close(); }}
    className="grid cursor-pointer content-start gap-2 rounded-xl border border-line bg-card p-2 text-left text-xs hover:border-accent-line">
    <img src={src} alt="" className="h-32 w-full rounded-lg bg-white object-contain p-2" />
    <span className="px-1 pb-1">{s.n}</span></motion.button>;
}
export function Gallery({ b }) {
  const [open, setOpen] = useState(false);
  return <Dialog.Root open={open} onOpenChange={setOpen}>
    <Dialog.Trigger asChild><Btn id="asBrowse">Browse</Btn></Dialog.Trigger>
    <Dialog.Portal><Dialog.Overlay className="fixed inset-0 z-40 bg-black/30" />
      <Dialog.Content aria-describedby={undefined} className="fixed inset-x-3 top-[6vh] z-50 mx-auto max-h-[88vh] max-w-4xl overflow-y-auto rounded-2xl bg-card p-5 shadow-float">
        <div className="mb-2 flex items-center"><Dialog.Title className="font-display text-xl">Start from a detail</Dialog.Title><Dialog.Close asChild><Btn className="ml-auto">Close</Btn></Dialog.Close></div>
        {Object.entries(TYPES).map(([type, name]) => <section key={type}><h3 className="mt-4 mb-2 text-sm font-medium">{name}</h3>
          <div className="grid grid-cols-[repeat(auto-fill,minmax(150px,1fr))] gap-3">{starters.filter(s => s.type === type).map((s, i) => <Card key={i} {...{ s, i, b }} close={() => setOpen(false)} />)}</div></section>)}
      </Dialog.Content></Dialog.Portal>
  </Dialog.Root>;
}

// On a phone the drawing settings wait in a panel you pull up
export const Sheet = ({ children }) => <Drawer.Root>
  <Drawer.Trigger asChild><Btn primary className="fixed bottom-4 left-1/2 z-20 -translate-x-1/2 !rounded-full !px-5 shadow-float">Drawing settings</Btn></Drawer.Trigger>
  <Drawer.Portal><Drawer.Overlay className="fixed inset-0 z-40 bg-black/30" />
    <Drawer.Content aria-describedby={undefined} className="fixed inset-x-0 bottom-0 z-50 max-h-[72vh] rounded-t-2xl bg-card outline-none">
      <Drawer.Handle className="my-3" /><Drawer.Title className="sr-only">Drawing settings</Drawer.Title><div className="max-h-[64vh] overflow-y-auto">{children}</div>
    </Drawer.Content></Drawer.Portal>
</Drawer.Root>;

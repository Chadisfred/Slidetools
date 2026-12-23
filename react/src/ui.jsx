// Small parts shared by the guide, the editor and the settings
import { memo, useId } from "react";
import { motion } from "motion/react";
import { Slider } from "radix-ui";

const A = window.ST.assembly;

export const Kbd = ({ on, children }) => <kbd className={"rounded border border-b-2 px-1 font-mono text-[11px] " + (on ? "border-accent bg-accent text-on-accent" : "border-line bg-card text-ink")}>{children}</kbd>;

export const Btn = ({ primary, className = "", ...p }) => <button {...p} className={"h-9 cursor-pointer rounded-[10px] border px-3 text-[13px] font-medium transition active:scale-98 disabled:cursor-default disabled:opacity-45 max-phone:h-10 " +
  (primary ? "border-accent bg-accent text-on-accent hover:bg-accent-hover " : "border-field-line bg-card hover:bg-field ") + className} />;

export const Select = ({ className = "", ...p }) => <select {...p} className={"min-w-0 rounded-[10px] border border-field-line bg-field text-ink focus:border-accent disabled:opacity-50 max-phone:h-11 " + className} />;

export const Swatch = memo(({ id, colour, className = "" }) => <span className={"sw " + className} dangerouslySetInnerHTML={{ __html: A.swatch(id, colour) }} />);

// One choice of a few. The outline glides to the new choice
export function Seg({ id, label, title, options, value, onPick, small, attr = "data-v" }) {
  const group = useId();
  return <div id={id} role="group" aria-label={label} title={title} className="as-seg isolate inline-grid auto-cols-fr grid-flow-col gap-0.5 rounded-[10px] bg-trough p-0.5">
    {options.map(([v, name]) => {
      const on = String(value) === String(v);
      return <button key={v} {...{ [attr]: v }} aria-pressed={on} onClick={() => onPick(v)} className={"relative min-h-7 cursor-pointer rounded-lg py-1 transition-colors hover:text-ink max-phone:min-h-10 " +
        (small ? "px-1 text-xs max-phone:text-sm " : "px-3 text-[13px] ") + (on ? "font-medium text-ink" : "text-muted")}>
        {on && <motion.span layoutId={group} transition={{ duration: 0.3, ease: [0.22, 1, 0.36, 1] }} className="absolute inset-0 -z-10 rounded-lg bg-card shadow-chosen" />}
        {name}
      </button>;
    })}
  </div>;
}

export const Switch = ({ id, on, title, onChange, children }) => <button id={id} aria-pressed={on} title={title} onClick={onChange} className="flex min-h-8 cursor-pointer items-center justify-between text-[13px] max-phone:min-h-10">
  {children}<span className={"flex h-5 w-9 rounded-full p-0.5 transition-colors " + (on ? "justify-end bg-accent" : "bg-off")}><motion.span layout className="size-4 rounded-full bg-card" /></span>
</button>;

export const Range = ({ label, value, onChange, onStart, ...p }) => <Slider.Root {...p} value={[value]} onPointerDown={onStart} onValueChange={([v]) => onChange(v)} className="relative flex h-8 flex-1 touch-none items-center">
  <Slider.Track className="relative h-1 grow rounded-full bg-field-line"><Slider.Range className="absolute h-full rounded-full bg-accent" /></Slider.Track>
  <Slider.Thumb aria-label={label} className="block size-5 cursor-grab rounded-full border-2 border-accent bg-card transition-transform hover:scale-110 active:scale-95 active:cursor-grabbing" />
</Slider.Root>;

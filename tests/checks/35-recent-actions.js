// Recent actions: the last five actions as buttons at the bottom of the panel, to repeat a run of
// steps on the next slide. Uses the live deck, which keeps what it is given.
const labels = p => p.$$eval('#recentRow button', els => els.map(e => e.textContent));
const current = p => p.$$eval('#recentRow [aria-current]', els => els.map(e => e.textContent));
const chip = (p, label) => p.locator('#recentRow button', { hasText: label });
const settle = p => p.waitForTimeout(400);
const box = (p, slide) => p.evaluate(i => { var s = __m.slides[i].shapes[0]; return [s.left, s.top, s.width, s.height].map(v => Math.round(v * 100) / 100); }, slide);
// Three slides with a card at a different place and size on each
const open = async (t, opts) => {
  const p = await t.open(Object.assign({ deck: 'live', panels: { v: 3, open: 'arrange', pinned: { resize: true }, noAutoOpen: true } }, opts));
  p.setDefaultTimeout(5000);
  await p.evaluate(() => { [0, 1, 2].forEach(i => __m.add([{ name: 'Card', left: 60 + 40 * i, top: 90 + 30 * i, width: 200 - 30 * i, height: 80 + 10 * i }])); });
  return p;
};
const go = (p, slide) => p.evaluate(i => { __m.sel = { slides: [__m.slides[i].id], shapes: [__m.slides[i].shapes[0].id] }; ST.refreshSelection(); }, slide).then(() => settle(p));

module.exports = [
  {
    name: 'Recent actions repeat a run of steps on the next slide',
    async run(t) {
      const p = await open(t);
      t.eq(await p.isVisible('#recentActions'), false, 'nothing to repeat yet');
      await go(p, 2);
      await p.fill('#resW', '1.5'); await p.press('#resW', 'Enter'); await settle(p);
      t.eq(await p.isVisible('#recentActions'), false, 'one action is covered by the Repeat button');
      await p.click('#arrAlign [aria-label="Align right"]'); await settle(p);
      await p.click('#arrAlign [aria-label="Align bottom"]'); await settle(p);
      const steps = await labels(p);
      t.eq(steps, ['Resize W 1.5', 'Align right', 'Align bottom'], 'the steps in the order they were done');
      const want = await box(p, 2);
      // Slow PowerPoint, quick clicks: Align right needs the width that Resize sets first
      await p.evaluate(() => { __live.onSync = () => new Promise(r => setTimeout(r, 60)); });
      await go(p, 3);
      for (const s of steps) await chip(p, s).click();
      await p.waitForTimeout(1200);
      const got = await box(p, 3);
      t.eq([got[0], got[1] + got[3], got[2]], [want[0], want[1] + want[3], want[2]], 'the same run gives the same place and width');
      t.eq(await labels(p), steps, 'repeating leaves the buttons where they were');
      t.eq(await current(p), ['Align bottom'], 'the last step is marked');
      // The Repeat button and its shortcut repeat the step used last, also one still waiting its turn
      await go(p, 4);
      await chip(p, 'Align right').click(); await p.evaluate(() => ST.runRepeat()); await p.waitForTimeout(900);
      t.eq(await current(p), ['Align right'], 'Repeat follows the button used last');
      t.ok(/Align right/.test(await p.getAttribute('#repeatBtn', 'title')), 'the Repeat button names it');
    }
  },
  {
    name: 'Recent actions keep five, and a failed step does not block the rest',
    async run(t) {
      const p = await open(t);
      const done = await p.evaluate(async () => {
        var ran = [], add = l => ST.setRepeat(l, () => { ran.push(l); ST.setRepeat(l, () => ran.push(l + ' again')); });
        ['A', 'B', 'C', 'D', 'E'].forEach(add);
        add('A'); add('F');
        return ran;
      });
      t.eq(done, [], 'recording runs nothing');
      t.eq(await labels(p), ['A', 'C', 'D', 'E', 'F'], 'the one used longest ago makes room, the rest stay in order');
      await p.evaluate(() => { window.__ran = []; ST.setRepeat('C', () => { throw new Error('step failed'); }); ST.setRepeat('D', () => __ran.push('D')); });
      await chip(p, 'C').click(); await chip(p, 'D').click(); await settle(p);
      t.eq(await p.evaluate(() => __ran), ['D'], 'the step after a failed one still runs');
      t.eq(await p.evaluate(() => { ST.setRepeat('<b>x</b>', () => {}); return document.querySelectorAll('#recentRow b').length; }), 0, 'names are shown as text');
    }
  },
  {
    name: 'Recent actions cover neither messages nor the end of a tool',
    async run(t) {
      const p = await open(t, { width: 320, height: 600 });
      await p.evaluate(() => ['Match size to smallest', 'Distribute across', 'Make 24 copies', 'Apply colour #0071E3', 'Animate: Fade up, then grow'].forEach(l => ST.setRepeat(l, () => {})));
      await settle(p);
      const r = await p.evaluate(() => {
        ST.toast('Moved 1 shape.'); window.scrollTo(0, document.body.scrollHeight);
        var at = s => document.querySelector(s).getBoundingClientRect(), last = [...document.querySelectorAll('#stack .tool')].filter(e => !e.hidden).pop();
        return { toast: at('#toast').bottom, bar: at('#recentActions').top, end: last.getBoundingClientRect().bottom, wide: document.documentElement.scrollWidth, share: at('#recentActions').height };
      });
      t.ok(r.toast <= r.bar, 'the message sits above the bar: ' + JSON.stringify(r));
      t.ok(r.end <= r.bar, 'the last tool scrolls clear of the bar: ' + JSON.stringify(r));
      t.ok(r.wide <= 320, 'no sideways scroll');
      t.ok(r.share <= 150, 'the bar stays small: ' + r.share);
    }
  }
];

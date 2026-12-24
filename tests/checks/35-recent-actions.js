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
      const busy = await p.evaluate(() => {
        window.__used = []; new MutationObserver(m => m.forEach(x => { if (x.target.hasAttribute('aria-current')) __used.push(x.target.textContent); })).observe(document.querySelector('#recentRow'), { subtree: true, attributeFilter: ['aria-current'] });
        document.querySelectorAll('#recentRow button')[0].click(); document.querySelectorAll('#recentRow button')[1].click(); ST.runRepeat();
        return document.querySelectorAll('#recentRow [aria-busy=true]').length;
      });
      t.eq(busy, 2, 'waiting steps are dimmed');
      await p.waitForTimeout(1300);
      t.eq(await p.evaluate(() => __used.filter(n => n === 'Align right').length), 2, 'Repeat runs the button clicked last, also while it waits');
      t.eq(await p.$$eval('#recentRow [aria-busy=true]', e => e.length), 0, 'nothing waits at the end');
      t.ok(/Align right/.test(await p.getAttribute('#repeatBtn', 'title')), 'the Repeat button names it');
    }
  },
  {
    name: 'Recent actions keep five, stop after a failure and clear',
    async run(t) {
      const p = await open(t);
      await p.evaluate(() => { window.__ran = []; ['A', 'B', 'C', 'D', 'E', 'A', 'F'].forEach(l => ST.setRepeat(l, () => { __ran.push(l); })); });
      t.eq(await p.evaluate(() => __ran), [], 'recording runs nothing');
      t.eq(await labels(p), ['A', 'C', 'D', 'E', 'F'], 'the one used longest ago goes, the rest stay in order');
      // A step that throws, one PowerPoint refuses and one that says it can't: each stops the steps waiting behind it
      for (const bad of ["() => { throw new Error('no') }", "() => { ST.run(() => Promise.reject(new Error('no'))); }", "() => ST.toast('Select at least two shapes.', true)"]) {
        await p.evaluate(bad => { __ran = []; ST.setRepeat('C', (0, eval)(bad)); const b = document.querySelectorAll('#recentRow button'); b[0].click(); b[1].click(); b[2].click(); }, bad);
        await settle(p);
        t.eq(await p.evaluate(() => __ran), ['A'], 'the step after a failed one is skipped: ' + bad);
        t.ok(/bad/.test(await p.getAttribute('#toast', 'class')), 'its message stays');
        await chip(p, 'D').click(); await settle(p);
        t.eq(await p.evaluate(() => __ran), ['A', 'D'], 'a new click runs again');
      }
      // A step with an open question: the ones behind it don't run while it waits. Clear drops waiting steps too
      await p.evaluate(() => { const real = setTimeout; window.setTimeout = (f, ms, a) => real(f, ms === 30000 ? 50 : ms, a); __ran = []; ST.setRepeat('C', () => new Promise(() => {})); document.querySelectorAll('#recentRow button').forEach(b => b.click()); });
      await settle(p);
      t.eq(await p.evaluate(() => __ran), ['A'], 'nothing runs behind a step that never ends');
      await p.evaluate(() => { __ran = []; ST.setRepeat('C', () => new Promise(r => setTimeout(r, 100))); document.querySelectorAll('#recentRow button').forEach(b => b.click()); setTimeout(() => document.querySelector('#recentClear').click(), 50); });
      await settle(p);
      t.eq([await p.evaluate(() => __ran), await labels(p)], [['A'], ['C']], 'Clear drops the steps still waiting');
      await p.evaluate(() => ST.setRepeat('A', () => {}));
      t.eq(await p.evaluate(() => { ST.setRepeat('<b>x</b>', () => {}); return document.querySelectorAll('#recentRow b').length; }), 0, 'names are shown as text');
      await p.click('#recentClear');
      t.eq([await p.isVisible('#recentActions'), await labels(p)], [false, ['<b>x</b>']], 'Clear leaves only the last action, for the Repeat button');
    }
  },
  {
    name: 'Recent actions name what they do, and repeat it',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'colours', noAutoOpen: true } });
      const pick = ids => p.evaluate(ids => { __m.selSlide = 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, ids).then(() => settle(p));
      const swatch = n => p.locator('#colTheme button').nth(n).click().then(() => settle(p));
      await pick(['101']);
      await p.click('#colTarget [data-v=fill]'); await swatch(4);
      await p.click('#colTarget [data-v=line]'); await swatch(4); await swatch(5);
      const names = await labels(p);
      t.eq(names.map(n => n.split(' ')[0]), ['Fill', 'Outline', 'Outline'], 'one colour as fill and as outline makes two buttons');
      await pick(['103']);
      await p.evaluate(() => [...document.querySelectorAll('#recentRow button')].forEach(b => b.click())); await p.waitForTimeout(700);
      const got = await p.evaluate(() => { var s = __m.byId('103'); return [s.fill.foregroundColor, s.lineFormat.color]; });
      t.eq(got, [names[0].split(' ')[1], names[2].split(' ')[1]], 'each colour goes where it went first');
    }
  },
  {
    name: 'Recent actions repeat column widths on the columns first chosen',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'tables', noAutoOpen: true } });
      const width = () => p.$eval('#tblColChips button', b => parseFloat(b.textContent.replace(/[^0-9.]/g, '')));
      const first = await width();
      const set = async v => { await p.fill('#tblColW', v); await p.press('#tblColW', 'Enter'); await p.waitForTimeout(700); };
      await p.locator('#tblColChips button').first().click();
      await set('+g'); await set('*2');
      t.eq(await labels(p), ['Column A to +g', 'Column A to *2'], 'the label names the column');
      await p.locator('#tblColChips button').first().click(); // nothing chosen now, as on another table
      await p.evaluate(() => [...document.querySelectorAll('#recentRow button')].forEach(b => b.click())); await p.waitForTimeout(1200);
      const want = ((first + 1) * 2 + 1) * 2, now = await width();
      t.ok(Math.abs(now - want) < 0.05, 'both steps count, one after the other: ' + now + ' for ' + want);
    }
  },
  {
    name: 'Recent actions cover neither messages nor the end of a tool',
    async run(t) {
      const p = await open(t, { width: 300, height: 600, panels: { v: 3, open: 'animate', levels: { animate: 2 }, noAutoOpen: true } });
      await p.evaluate(() => ['Text style Heading on dark photographs', 'Shape style Callout with thin outline', 'Animate: Fade up, then grow and hold', 'Outline #0071E3', 'Column A, B, C, D, E, F, G, H to col'].forEach(l => ST.setRepeat(l, () => {})));
      await settle(p);
      const r = await p.evaluate(() => {
        ST.toast('Moved 1 shape.'); window.scrollTo(0, document.body.scrollHeight);
        var at = s => document.querySelector(s).getBoundingClientRect(), last = [...document.querySelectorAll('#stack .tool')].filter(e => !e.hidden).pop();
        return { toast: at('#toast').bottom, bar: at('#recentActions').top, end: last.getBoundingClientRect().bottom, wide: document.documentElement.scrollWidth, share: at('#recentActions').height, spill: Math.max(...[...document.querySelectorAll('#recentRow button')].map(b => b.getBoundingClientRect().right)) };
      });
      t.ok(r.toast <= r.bar, 'the message sits above the bar: ' + JSON.stringify(r));
      t.ok(r.end <= r.bar, 'the last tool scrolls clear of the bar: ' + JSON.stringify(r));
      t.ok(r.wide <= 300 && r.spill <= 288, 'long names are cut short: ' + JSON.stringify(r));
      const foot = await p.evaluate(() => { window.scrollTo(0, 200); return document.querySelector('.an-footer').getBoundingClientRect().bottom - document.querySelector('#recentActions').getBoundingClientRect().top; });
      t.ok(Math.abs(foot) < 1, 'Apply to selection rests on the bar: ' + foot);
      t.ok(r.share <= 150, 'the bar stays small: ' + r.share);
    }
  }
];

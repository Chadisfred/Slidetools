// Type a position: X and Y in Size put the reference point of the selection at a place on the slide,
// and Match size can match the width or the height alone. On the live deck, which throws when a
// property is read without being loaded.
const open = (t, state) => t.open({ deck: 'live', panels: { v: 3, open: 'resize', levels: { resize: 3 }, noAutoOpen: true } })
  .then(async p => { await p.evaluate(s => { Object.assign(ST.state, s); ST.changed(); }, state || {}); return p; });
// Adds a slide with these shapes, selects them all, and returns the slide's number
const put = async (p, shapes) => {
  const i = await p.evaluate(shapes => { const s = __m.add(shapes); __m.sel = { slides: [s.id], shapes: s.shapes.map(x => x.id) }; ST.refreshSelection(); return __m.slides.length - 1; }, shapes);
  await p.waitForTimeout(300);
  return i;
};
const click = (p, id) => p.click(id).then(() => p.waitForTimeout(300));
const type = async (p, id, text) => { await p.fill(id, text); await p.press(id, 'Enter'); await p.waitForTimeout(300); };
const frames = (p, i) => p.evaluate(i => __m.slides[i].shapes.map(s => [s.left, s.top, s.width, s.height].map(v => Math.round(v * 1000) / 1000)), i);
const toast = p => p.$eval('#toast', e => e.textContent);
const anchor = (p, i) => p.click('#anchor button:nth-child(' + (i + 1) + ')');
// A small detail: a wall, a turned label and an outlined note
const detail = (dx, dy) => [
  { left: 100.13 + dx, top: 90.37 + dy, width: 150, height: 200 },
  { left: 200 + dx, top: 180 + dy, width: 160, height: 20, rotation: 90 },
  { left: 300 + dx, top: 60 + dy, width: 80, height: 30, line: { weight: 6, color: '#000000' } }
];

module.exports = [
  {
    name: 'a place read with Use selection stays put when the grid changes',
    async run(t) {
      const p = await open(t, { unitG: true });
      const g = await p.evaluate(() => ST.calculate().spacing * 72);
      await put(p, [{ left: 2 * g, top: 3 * g, width: 100, height: 40 }]);
      await click(p, '#useSel');
      await p.evaluate(() => { ST.state.spacing = '0.25'; ST.calculate(); ST.changed(); });
      const i = await put(p, [{ left: 300, top: 200, width: 100, height: 40 }]);
      await click(p, '#resMove');
      const [[left, top]] = await frames(p, i);
      t.ok(Math.abs(left - 2 * g) < 0.01 && Math.abs(top - 3 * g) < 0.01, 'the same spot: ' + [left, top, g]);
    }
  },
  {
    name: 'the same detail lands on the same spot on three slides',
    async run(t) {
      for (const state of [{}, { edgeOutline: true, anchor: 8 }, { unitG: true, anchor: 4 }]) {
        const p = await open(t, state), at = JSON.stringify(state);
        const first = await put(p, detail(0, 0)), want = await frames(p, first);
        await click(p, '#useSel');
        t.eq(await frames(p, first), want, 'Use selection moves nothing');
        for (const [dx, dy] of [[37.7, -21.3], [-80.21, 155.5]]) {
          const i = await put(p, detail(dx, dy));
          await click(p, '#resMove');
          const got = await frames(p, i);
          t.ok(got.every((f, k) => f.every((v, j) => Math.abs(v - want[k][j]) < 0.01)), 'no jump with ' + at + ': ' + JSON.stringify(got) + ' and ' + JSON.stringify(want));
        }
        t.eq(await toast(p), 'Moved 3 shapes together.', 'message');
        const label = await p.$eval('#repeatBtn', b => b.title);
        t.ok(/Move X \S+ Y \S+/.test(label) && !/\.\d{4}/.test(label), 'a short name to repeat it by: ' + label);
        t.eq(await p.evaluate(() => [ST.state.resW, ST.state.resH]), ['', ''], 'several shapes leave the size empty, so Resize cannot squash them');
        // Another reference point shows the same place, so the next slide still matches
        await anchor(p, 2);
        const i = await put(p, detail(12, 34));
        await click(p, '#resMove');
        const got = await frames(p, i);
        t.ok(got.every((f, k) => f.every((v, j) => Math.abs(v - want[k][j]) < 0.02)), 'no jump after a new reference point with ' + at + ': ' + JSON.stringify(got));
        await click(p, '#resMove');
        t.eq(await toast(p), 'Already there.', 'a second click');
      }
    }
  },
  {
    name: 'X and Y place the reference point of the box you see',
    async run(t) {
      const p = await open(t);
      let i = await put(p, [{ left: 50, top: 60, width: 100, height: 40 }]);
      await type(p, '#resX', '2in');
      t.eq(await frames(p, i), [[144, 60, 100, 40]], 'Enter in X leaves Y alone');
      await anchor(p, 8);
      await type(p, '#resY', '200pt');
      t.eq(await frames(p, i), [[144, 160, 100, 40]], 'the bottom right corner goes to Y');
      await type(p, '#resX', 'x-w');
      t.eq(await frames(p, i), [[44, 160, 100, 40]], 'x is where the point is now, w the width');
      t.eq(await p.inputValue('#resX'), '2', 'the box shows where it went');
      await type(p, '#resX', '-1');
      t.eq((await frames(p, i))[0][0], -172, 'a negative place is off the slide');
      // Turned upright, the box you see is 40 x 100 around the same centre
      await anchor(p, 0);
      i = await put(p, [{ left: 50, top: 60, width: 100, height: 40, rotation: 90 }]);
      await type(p, '#resX', '1');
      t.eq(await frames(p, i), [[42, 60, 100, 40]], 'the seen left edge is 1 in from the slide edge');
      // A place typed by hand stays as typed when the reference point changes
      await p.fill('#resX', '3'); await anchor(p, 4);
      t.eq(await p.inputValue('#resX'), '3', 'typed places are left alone');
      await anchor(p, 0);
      await p.evaluate(() => { ST.state.edgeOutline = true; });
      i = await put(p, [{ left: 50, top: 60, width: 100, height: 40, line: { weight: 6, color: '#000000' } }]);
      await type(p, '#resX', '1');
      t.eq(await frames(p, i), [[75, 60, 100, 40]], 'the outline touches 1 in');
      await click(p, '#useSel');
      t.eq(await p.evaluate(() => [ST.state.resW, ST.state.resX].map(v => Math.round(v * 72))), [106, 72], 'Use selection reads size and place with the outline');
      await click(p, '#resize');
      t.eq((await frames(p, i))[0].slice(2).map(Math.round), [100, 40], 'so Resize changes nothing');
    }
  },
  {
    name: 'bad and relative formulas, plain numbers in g, and repeat',
    async run(t) {
      const p = await open(t);
      const i = await put(p, [{ left: 72, top: 72, width: 100, height: 40 }]);
      await click(p, '#resMove');
      t.eq(await toast(p), 'Type an X or Y first.', 'empty boxes');
      await p.fill('#resX', '1in'); await p.fill('#resY', '2qq');
      t.eq(await p.$eval('#moveCalc', e => [e.textContent, e.className]), ['X = 1 in   Y: check the formula', 'calc bad'], 'the line under the boxes');
      await click(p, '#resMove');
      t.eq([await toast(p), await frames(p, i)], ["That formula couldn't be worked out.", [[72, 72, 100, 40]]], 'nothing moves when one is wrong');
      await p.fill('#resX', ''); await p.fill('#resY', '+0.5in');
      t.eq(await p.$eval('#moveCalc', e => [e.textContent, e.className]), ['Y: from the selection', 'calc'], 'a relative formula never shows as a place');
      const c = await t.count(p, () => click(p, '#resMove'), 400);
      t.budget('Move: syncs, with the selection read again', c.syncs, 3);
      t.eq(await frames(p, i), [[72, 108, 100, 40]], 'half an inch down');
      await click(p, '#repeatBtn');
      t.eq(await frames(p, i), [[72, 144, 100, 40]], 'repeat uses the formula, not the result');
      const g = await p.evaluate(() => { ST.state.unitG = true; return ST.calculate().spacing * 72; });
      await type(p, '#resX', 'x+1');
      t.ok(Math.abs((await frames(p, i))[0][0] - 72 - g) < 0.01, 'x+1 is one step of g');
      await type(p, '#resY', '3');
      t.ok(Math.abs((await frames(p, i))[0][1] - 3 * g) < 0.01, 'and 3 is three steps');
    }
  },
  {
    name: 'Match size to the width or the height alone',
    async run(t) {
      const three = [{ left: 0, top: 0, width: 100, height: 50 }, { left: 0, top: 100, width: 200, height: 20 }, { left: 0, top: 200, width: 60, height: 90 }];
      const p = await open(t);
      let i = await put(p, three);
      await click(p, '#matchSides [data-v=width]'); await click(p, '#matchLarge');
      t.eq((await frames(p, i)).map(f => f.slice(2)), [[200, 50], [200, 20], [200, 90]], 'widest, heights kept');
      t.eq(await toast(p), 'Matched 2 shapes to 2.778 in wide.', 'message');
      i = await put(p, three);
      await click(p, '#matchSides [data-v=height]'); await click(p, '#matchSmall');
      t.eq((await frames(p, i)).map(f => f.slice(2)), [[100, 20], [200, 20], [60, 20]], 'lowest, widths kept');
      i = await put(p, three);
      await p.evaluate(() => { ST.state.lockAspect = true; });
      await click(p, '#matchSmall');
      t.eq((await frames(p, i)).map(f => f.slice(2)), [[40, 20], [200, 20], [13.333, 20]], 'the lock keeps proportions');
      i = await put(p, three);
      await click(p, '#matchSides [data-v=both]'); await click(p, '#matchLarge');
      t.eq((await frames(p, i)).map(f => f.slice(2)), [[60, 90], [60, 90], [60, 90]], 'Both still goes by area');
    }
  }
];

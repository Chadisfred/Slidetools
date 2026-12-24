// Check this PowerPoint: adds a scratch slide, tries turning, outlines, snapping and cropping on it,
// removes it, and says what passed. The live deck keeps what it is given, as PowerPoint does.
const states = r => Object.fromEntries(r.results.map(x => [x.id, x.state]));
const detail = (r, id) => r.results.find(x => x.id === id).detail;
const deck = p => p.evaluate(() => JSON.stringify([__m.slides, __m.sel]));
const run = p => p.evaluate(() => ST.selfcheck.run());
const PASS = { slide: 'pass', turn: 'pass', outline: 'pass', snap: 'pass', picture: 'pass', crop: 'pass', deck: 'pass' };

module.exports = [
  {
    name: 'every test passes, the deck and selection are unchanged',
    async run(t) {
      const p = await t.open({ deck: 'live' });
      const before = await deck(p);
      await p.click('#settingsBtn');
      const c = await t.count(p, async () => { await p.click('.menu button:has-text("Check this PowerPoint")'); await p.waitForSelector('#checkCopy'); });
      t.eq(await p.$$eval('.sheet .shortcut-table tr', rows => rows.map(r => r.textContent)),
        ['Scratch slidePass', 'Turned shapesPass', 'OutlinesPass', 'SnappingPass', 'Placing a picturePass', 'CroppingPass', 'Your slidesPass'], 'results');
      t.eq(await deck(p), before, 'the deck and the selection');
      t.eq(await p.evaluate(() => !!ST.state.edgeOutline), false, 'Measure to the outline is left as it was');
      t.budget('check this PowerPoint: slide exports', c.exports, 6);
      const text = await p.inputValue('#checkText');
      t.ok(/^Slide Tools check\nSlide Tools [\d.]+, install old\nPowerPoint 16\.0\.19000\.20000, PC, PowerPoint API 1\.10\n/.test(text), 'the report names the versions: ' + text);
      // Where the clipboard is refused, the text is shown and selected
      await p.evaluate(() => { Object.defineProperty(navigator, 'clipboard', { value: { writeText: () => Promise.reject(new Error('no')) } }); });
      await p.click('#checkCopy');
      await p.waitForSelector('#checkText', { state: 'visible' });
      const r = await run(p);
      t.eq([r.ok, states(r)], [true, PASS], 'the result for scripts');
    }
  },
  {
    name: 'a missing feature is named, and the rest still runs',
    async run(t) {
      const p = await t.open({ deck: 'live', before: 'window.__live = { api: 9 }' });
      const before = await deck(p), r = await run(p);
      t.eq(states(r), Object.assign({}, PASS, { turn: 'missing' }), 'states without 1.10');
      t.eq(detail(r, 'turn'), "This version of PowerPoint can't turn shapes. It needs PowerPoint API 1.10. Update Office to get it.", 'says what is missing');
      t.eq([r.ok, await deck(p) === before], [false, true], 'not ok, deck unchanged');
      await p.evaluate(() => { __live.api = 4; });
      const old = await run(p);
      t.eq([...new Set(old.results.map(x => x.state))], ['missing'], 'nothing runs before 1.5');
      t.eq(await deck(p), before, 'deck unchanged');
    }
  },
  {
    name: 'PowerPoint behaving differently is caught, and the slide still goes',
    async run(t) {
      const p = await t.open({ deck: 'live', before: 'window.__live = { swapTurned: true }' });
      const before = await deck(p);
      const a = await run(p);
      t.eq([states(a).turn, states(a).deck], ['fail', 'pass'], 'a turned frame reported as seen');
      t.ok(/reports the frame 110, 10, 100, 200 pt but saves 60, 60, 200, 100 pt/.test(detail(a, 'turn')), detail(a, 'turn'));
      await p.evaluate(() => { __live.swapTurned = false; __live.refuse = 'insert'; });
      const b = await run(p);
      t.eq(states(b), Object.assign({}, PASS, { picture: 'fail', crop: 'skipped' }), 'a refused insert');
      await p.evaluate(() => { __live.refuse = 'add'; });
      const c = await run(p);
      t.eq([states(c).slide, states(c).snap, states(c).deck], ['fail', 'skipped', 'pass'], 'a refused slide, as in a read only file');
      t.eq(await deck(p), before, 'deck unchanged each time');
      await p.evaluate(() => { __live.refuse = 'delete'; });
      const d = await run(p);
      t.eq(states(d).deck, 'fail', 'a slide that stays is reported');
      t.ok(/Delete the slide at the end that says Slide Tools check/.test(detail(d, 'deck')), detail(d, 'deck'));
    }
  },
  {
    name: 'clicking other slides during the check never changes them',
    async run(t) {
      const p = await t.open({ deck: 'live' });
      const slides = () => p.evaluate(() => JSON.stringify(__m.slides));
      const before = await slides();
      // The person's click lands after the nth trip to PowerPoint, for every n
      const failed = await p.evaluate(async was => {
        const bad = [];
        let trips = 0;
        __live.onSync = () => { trips++; };
        await ST.selfcheck.run();
        if (trips > 70) return 'the check takes ' + trips + ' trips, try them all';
        for (let n = 1; n <= 70; n++) {
          let k = 0;
          __live.onSync = M => { if (++k === n) M.sel = { slides: [M.slides[1].id], shapes: [M.slides[1].shapes[0].id] }; };
          await ST.selfcheck.run();
          if (JSON.stringify(__m.slides) !== was) { bad.push(n); break; }
        }
        __live.onSync = null;
        return bad;
      }, before);
      t.eq(failed, [], 'trips where a click let the check change your slides');
    }
  },
  {
    name: "a colleague's new slide is never removed",
    async run(t) {
      const p = await t.open({ deck: 'live' });
      const left = await p.evaluate(async () => {
        const out = [];
        for (let n = 1; n <= 70; n++) {
          const start = __m.slides.slice();
          let k = 0, theirs = null;
          __live.onSync = M => { if (++k === n) theirs = M.add([{ name: 'Theirs' }]); };
          await ST.selfcheck.run();
          __live.onSync = null;
          if (theirs && !__m.slides.includes(theirs)) out.push(n);
          __m.slides = start;
        }
        return out;
      });
      t.eq(left, [], 'trips where a slide added by someone else was lost');
    }
  }
];

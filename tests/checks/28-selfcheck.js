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
      t.ok(/wouldn't add a slide \(GeneralException\)\. The file may be read only/.test(detail(c, 'slide')), detail(c, 'slide'));
      await p.evaluate(() => { __live.refuse = 'delete'; });
      const d = await run(p);
      t.eq(states(d).deck, 'fail', 'a slide that stays is reported');
      t.ok(/wouldn't remove 2 test slides \(GeneralException\)\. Delete the 2 slides at the end that say Slide Tools check\./.test(detail(d, 'deck')), detail(d, 'deck'));
    }
  },
  {
    name: 'clicking other slides during the check never changes them',
    async run(t) {
      const p = await t.open({ deck: 'live' });
      // The person's slide has shapes with the same ids as the check's own, and the click lands on
      // each of them, after the nth trip to PowerPoint, for every n
      const r = await p.evaluate(async () => {
        const photo = { type: 'Image', left: 100, top: 150, width: 200, height: 100, media: new Uint8Array([1, 2, 3]) };
        const mine = __m.add([1, 2, 3, 4, 5, 6].map(i => Object.assign({}, i > 3 ? photo : {}, { name: 'Mine ' + i })));
        const was = JSON.stringify(__m.slides), changed = [], states = new Set();
        let trips = 0;
        __live.onSync = () => { trips++; };
        await ST.selfcheck.run();
        for (let n = 1; n <= trips; n++) for (const shape of mine.shapes) {
          let k = 0;
          __live.onSync = M => { if (++k === n) M.sel = { slides: [mine.id], shapes: [shape.id] }; };
          const r = await ST.selfcheck.run();
          r.results.forEach(x => states.add(x.state));
          if (JSON.stringify(__m.slides) !== was) { changed.push([n, shape.name]); __m.slides = JSON.parse(was); return { changed, trips }; }
        }
        return { changed, trips, states: [...states] };
      });
      t.eq(r.changed, [], 'clicks that let the check change your slides');
      t.eq(r.states.sort(), ['pass', 'skipped'], 'a click is never called a PowerPoint fault');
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
  },
  {
    name: 'work on the scratch slide, a half added slide and a second run',
    async run(t) {
      const p = await t.open({ deck: 'live' });
      const r = await p.evaluate(async () => {
        const start = __m.slides.slice(), out = {}, deck = r => r.results.find(x => x.id === 'deck');
        let k = 0;
        // Someone draws on the scratch slide
        __live.onSync = M => { if (++k === 20) { const s = M.slides[M.slides.length - 1]; s.shapes.push(Object.assign({}, s.shapes[0], { id: '99', name: 'My box' })); } };
        out.drawn = deck(await ST.selfcheck.run());
        out.kept = __m.slides.some(s => s.shapes.some(x => x.name === 'My box'));
        __m.slides = start.slice();
        // The slide goes in, but PowerPoint reports an error
        let once = true;
        __live.onSync = M => { if (once && M.slides.length > start.length) { once = false; const e = new Error('x'); e.code = 'GeneralException'; throw e; } };
        out.half = deck(await ST.selfcheck.run());
        __m.slides = start.slice(); __live.onSync = null;
        const both = await Promise.all([ST.selfcheck.run(), ST.selfcheck.run()]);
        out.same = both[0] === both[1] && both[0].ok && __m.slides.length === start.length;
        return out;
      });
      t.ok(r.kept && r.drawn.state === 'fail' && /so the slide was kept/.test(r.drawn.detail), 'what someone drew stays: ' + JSON.stringify(r.drawn));
      t.ok(r.half.state === 'fail' && /There is a new slide at the end/.test(r.half.detail), 'a left over slide is reported: ' + JSON.stringify(r.half));
      t.ok(r.same, 'two calls share one run');
    }
  },
  {
    name: 'the sheet comes back while it runs, and a stuck PowerPoint ends the check',
    async run(t) {
      const p = await t.open({ deck: 'live' });
      await p.clock.install();
      await p.evaluate(() => { let k = 0; __live.onSync = () => new Promise(r => { if (++k < 30) setTimeout(r, 50); }); ST.selfcheck.show(); });
      await p.clock.runFor(300);
      await p.click('.sheet-close');
      await p.clock.runFor(1000);
      t.ok(/^\d of 7: /.test(await p.textContent('#checkStep')), 'the progress shows again');
      await p.evaluate(() => { ST.selfcheck.show(); });
      t.eq(await p.textContent('#toast'), 'The check is still running.', 'a second start');
      await p.clock.runFor(125000);
      const text = await p.inputValue('#checkText');
      t.ok(/PowerPoint stopped answering\. Restart PowerPoint/.test(text) && /Fail: Your slides/.test(text), text);
    }
  }
];

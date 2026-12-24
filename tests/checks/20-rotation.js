// Turned shapes: Snap and Grid Fit place a shape turned a quarter turn by the box you see,
// not by the frame PowerPoint reports from before the turn.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));
const frame = p => p.evaluate(() => { var s = __m.byId('103'); return { left: s.left, top: s.top, width: s.width, height: s.height }; });
const onStep = (v, o, step) => Math.abs((v - o) / step - Math.round((v - o) / step)) < 1e-6;

module.exports = [
  {
    name: 'Snap and Grid Fit use the turned box',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'layout', pinned: { snap: true }, noAutoOpen: true } });
      // 200 x 100 turned 90 degrees looks 100 x 200 around the same centre
      await p.evaluate(() => { var s = __m.byId('103'); s.left = 37; s.top = 41; s.width = 200; s.height = 100; s.rotation = 90; ST.state.arrSnap = 'fine'; ST.state.arrSnapEdges = false; ST.state.edgeOutline = false; });
      await select(p, ['103']);
      await p.evaluate(() => { __m.byId('103').rotation = 0; });
      const c0 = await t.count(p, () => p.click('#arrSnap'), 400);
      await p.evaluate(() => { var s = __m.byId('103'); s.left = 37; s.top = 41; s.rotation = 90; });
      const c = await t.count(p, () => p.click('#arrSnap'), 400);
      const g = await p.evaluate(() => { var g = ST.calculate(); return { step: g.spacing * 72, left: g.left * 72, top: g.top * 72, w: g.widths[0] * 72, h: g.heights[0] * 72 }; });
      const a = await frame(p);
      t.ok(onStep(a.left + 50, g.left, g.step) && onStep(a.top - 50, g.top, g.step), 'the seen corner is on a step: ' + JSON.stringify(a));
      t.eq([a.width, a.height], [200, 100], 'snap keeps the size');
      t.budget('snap a turned shape: syncs over a plain snap', c.syncs - c0.syncs, 0);
      await p.click('#fit'); await p.waitForTimeout(400);
      const b = await frame(p);
      const seen = { left: b.left + b.width / 2 - b.height / 2, top: b.top + b.height / 2 - b.width / 2, width: b.height, height: b.width };
      const r = v => Math.round(v * 1000) / 1000;
      t.eq([seen.left, seen.top, seen.width, seen.height].map(r), [g.left, g.top, g.w, g.h].map(r), 'fit: the seen box fills the first cell');
      // Other angles keep using the frame
      await p.evaluate(() => { var s = __m.byId('103'); s.left = 37; s.top = 41; s.width = 200; s.height = 100; s.rotation = 45; });
      await p.click('#arrSnap'); await p.waitForTimeout(400);
      const d = await frame(p);
      t.ok(onStep(d.left, g.left, g.step) && onStep(d.top, g.top, g.step), 'a 45 degree shape snaps by its frame');
    }
  },
  {
    name: 'Snap, Grid Fit and Size read only what they load',
    async run(t) {
      // The live deck throws on a property that wasn't loaded, as PowerPoint does
      const p = await t.open({ deck: 'live', panels: { v: 3, open: 'layout', pinned: { snap: true, resize: true }, noAutoOpen: true } });
      await p.evaluate(() => { ST.state.arrSnap = 'cells'; __m.sel = { slides: [__m.slides[1].id], shapes: [__m.slides[1].shapes[0].id] }; });
      await p.fill('#resW', '2');
      for (const outline of [false, true]) for (const [button, says] of [['#arrSnap', 'Snapped 1 shape'], ['#fit', 'Fitted 1 shape'], ['#resize', 'Resized 1 shape']]) {
        await p.evaluate(on => { ST.state.edgeOutline = on; document.getElementById('toast').textContent = ''; }, outline);
        await p.click(button); await p.waitForTimeout(300);
        const said = await p.textContent('#toast');
        t.ok(said.startsWith(says), button + (outline ? ' with outlines' : '') + ' says: ' + said);
      }
    }
  }
];

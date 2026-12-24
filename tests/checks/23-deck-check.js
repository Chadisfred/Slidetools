// Deck check: finds shapes off the grid steps, outlines, odd margins and fonts that aren't the
// theme's, on all slides or this one, and Fix and Fix all put them right.
const found = p => p.evaluate(() => (ST._deckcheck.found() || { items: [] }).items.map(f => ({ kind: f.kind, sid: f.sid, id: f.path[0], text: f.text })));
// The test theme has no font scheme, so the check reads one with Calibri Light and Calibri
const THEME = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';
const withFonts = p => p.evaluate(x => { var get = ST.theme.get; ST.theme.get = c => get(c).then(parts => [{ name: 'ppt/theme/theme1.xml', text: x }].concat(parts)); }, THEME);
const runCheck = p => p.click('#dcRun').then(() => p.waitForTimeout(500));

module.exports = [
  {
    name: 'Deck check finds and fixes grid, outline, margin and font problems',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'deckcheck', noAutoOpen: true } });
      await withFonts(p);
      const c = await t.count(p, () => runCheck(p), 0);
      const all = await found(p);
      const kinds = k => all.filter(f => f.kind === k);
      const expect = await p.evaluate(() => {
        var g = ST.grid, step = g.spacing * ST.PT, ox = g.left * ST.PT, oy = g.top * ST.PT, out = { grid: [], outline: [], margins: [] };
        var picks = ['0', 'g/4', 'g/2', 'g'].map(x => ST.evaluatePt(x));
        __m.slides.forEach(sl => sl.shapesArr.forEach(s => {
          var off = Math.max(Math.abs(ox + Math.round((s.left - ox) / step) * step - s.left), Math.abs(oy + Math.round((s.top - oy) / step) * step - s.top));
          if (off > 0.05) out.grid.push(s.id);
          if (['GeometricShape', 'TextBox', 'Placeholder', 'Callout', 'Freeform'].includes(s.type) && s.lineFormat.visible) out.outline.push(s.id);
          var tf = ['GeometricShape', 'TextBox', 'Placeholder', 'Callout', 'Freeform'].includes(s.type) ? s.textFrame : null;
          if (tf && tf.hasText && ['leftMargin', 'rightMargin', 'topMargin', 'bottomMargin'].some(k => picks.every(v => Math.abs(v - tf[k]) > 0.05))) out.margins.push(s.id);
        }));
        return out;
      });
      t.eq(kinds('grid').map(f => f.id).sort(), expect.grid.sort(), 'off grid shapes found');
      t.eq(kinds('outline').map(f => f.id).sort(), expect.outline.sort(), 'outlined shapes found, the picture left out');
      t.eq(kinds('margins').map(f => f.id).sort(), expect.margins.sort(), 'odd margins found on shapes with text');
      t.ok(kinds('fonts').length > 0 && kinds('fonts').every(f => /^Font /.test(f.text)), 'fonts not in the theme found');
      t.eq(await p.$$eval('#dcList .dc-row', r => r.length), all.length, 'a row per finding');
      t.budget('deck check: syncs', c.syncs, 7);
      t.budget('deck check: exports', c.exports, 1);

      // Fix one of each kind
      const fixRow = async (kind) => { await p.click(`#dcList .dc-row[data-kind=${kind}] .dc-fix`); await p.waitForTimeout(300); };
      const one = k => kinds(k)[0];
      await fixRow('outline');
      t.eq(await p.evaluate(id => __m.byId(id).lineFormat.visible, one('outline').id), false, 'Fix turns the outline off');
      await fixRow('grid');
      const onStep = await p.evaluate(id => {
        var s = __m.byId(id), g = ST.grid, step = g.spacing * ST.PT;
        return [s.left, s.top].every((v, i) => { var o = (i ? g.top : g.left) * ST.PT, r = (v - o) / step; return Math.abs(r - Math.round(r)) < 1e-6; });
      }, one('grid').id);
      t.ok(onStep, 'Fix moves the shape onto a grid step');
      await fixRow('margins');
      const m = await p.evaluate(id => { var tf = __m.byId(id).textFrame, picks = ['0', 'g/4', 'g/2', 'g'].map(x => ST.evaluatePt(x)); return ['leftMargin', 'rightMargin', 'topMargin', 'bottomMargin'].every(k => picks.some(v => Math.abs(v - tf[k]) < 1e-6)); }, one('margins').id);
      t.ok(m, 'Fix sets margins to the picks');
      await fixRow('fonts');
      const fontAfter = await p.evaluate(id => __m.font(id).name, one('fonts').id);
      t.ok(fontAfter === 'Calibri' || fontAfter === 'Calibri Light', 'Fix sets the theme font: ' + fontAfter);
      t.eq(await p.$$eval('#dcList .dc-row', r => r.length), all.length - 4, 'fixed rows leave the list');

      // Fix all, then a new check finds nothing
      await p.click('#dcFixAll'); await p.waitForTimeout(400);
      t.eq(await p.$$eval('#dcList .dc-row', r => r.length), 0, 'Fix all empties the list');
      await runCheck(p);
      t.eq(await found(p), [], 'nothing left after Fix all');
    }
  },
  {
    name: 'Deck check on this slide, and with checks turned off',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'deckcheck', noAutoOpen: true } });
      await p.evaluate(() => { __m.selSlide = 's2'; });
      await p.click('#dcScope [data-v=slide]');
      await runCheck(p);
      const here = await found(p);
      t.ok(here.length > 0 && here.every(f => f.sid === 's2'), 'only the slide you are on');
      await p.click('#dcScope [data-v=deck]');
      for (const k of ['grid', 'align', 'gaps', 'margins', 'fonts']) await p.click(`#dcChecks [data-v=${k}]`);
      t.eq(await p.evaluate(() => ST.state.dcChecks), 'outline', 'chips save the list');
      const c = await t.count(p, () => runCheck(p), 0);
      t.ok((await found(p)).every(f => f.kind === 'outline'), 'only outlines when only Outlines is on');
      t.budget('deck check outlines only: exports', c.exports, 0);
      await p.click('#dcChecks [data-v=outline]');
      await p.click('#dcRun'); await p.waitForTimeout(300);
      t.eq(await p.evaluate(() => document.querySelector('.toast') && document.querySelector('.toast').textContent), 'Turn on at least one thing to find.', 'nothing to find says so');
    }
  }
];

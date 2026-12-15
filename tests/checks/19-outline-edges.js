// Visible edges: Grid draws cells without outlines, and Measure to the outline makes Size,
// Snap and Grid Fit place the outside of an outline on the line.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));
// 103 is a card with a 2 pt outline, so 1 pt of it shows outside each edge
const card = p => p.evaluate(() => { var s = __m.byId('103'); return { left: s.left, top: s.top, width: s.width, height: s.height }; });

module.exports = [
  {
    name: 'Draw on slide makes cells without outlines',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true } });
      await p.evaluate(() => {
        var sl = __m.slides[0], n = 0;
        window.__drawn = [];
        sl.shapes.addGeometricShape = function (type, o) {
          var s = { id: 'g' + (++n), type: 'GeometricShape', left: o.left, top: o.top, width: o.width, height: o.height, load: function () {},
            lineFormat: { visible: true, color: '#000000', weight: 0.75, load: function () {} } };
          sl.shapesArr.push(s); window.__drawn.push(s); return s;
        };
      });
      await p.click('#draw'); await p.waitForTimeout(400);
      const r = await p.evaluate(() => ({ n: __drawn.length, on: __drawn.filter(s => s.lineFormat.visible).length }));
      t.ok(r.n > 0, 'drew ' + r.n + ' cells');
      t.eq(r.on, 0, 'no cell keeps an outline');
      await p.evaluate(() => { ST.state.drawNoOutline = false; __drawn.length = 0; });
      await p.click('#draw'); await p.waitForTimeout(400);
      t.eq(await p.evaluate(() => __drawn.every(s => s.lineFormat.visible)), true, 'turned off, cells keep the default outline');
    }
  },
  {
    name: 'Measure to the outline in Snap, Size and Grid Fit',
    async run(t) {
      const p = await t.open({ panels: { stacked: true, v: 2, levels: { layout: 3, resize: 3 } } });
      await p.evaluate(() => { var s = __m.byId('103'); s.left = 37; s.top = 41; s.width = 200; s.height = 100; ST.state.arrSnap = 'fine'; ST.state.arrSnapEdges = false; });
      await select(p, ['103']);
      const c0 = await t.count(p, () => p.click('section.tool[data-tool=layout] [data-snap=go]'), 400);
      const step = await p.evaluate(() => ST.calculate().spacing * 72);
      const ox = await p.evaluate(() => ST.calculate().left * 72);
      const off = await card(p);
      t.eq(Math.abs(((off.left - ox) / step) - Math.round((off.left - ox) / step)) < 1e-6, true, 'off: the shape edge is on a step');
      await p.evaluate(() => { ST.state.edgeOutline = true; var s = __m.byId('103'); s.left = 37; s.top = 41; });
      const c = await t.count(p, () => p.click('section.tool[data-tool=layout] [data-snap=go]'), 400);
      const on = await card(p);
      t.eq(Math.abs(((on.left - 1 - ox) / step) - Math.round((on.left - 1 - ox) / step)) < 1e-6, true, 'on: the outline edge is on a step, 1 pt outside the shape');
      t.budget('snap measured to the outline: syncs over a plain snap', c.syncs - c0.syncs, 1);
      // Grid Fit: the visible box fills the first cell
      await p.click('#fit'); await p.waitForTimeout(400);
      const g = await p.evaluate(() => { var g = ST.calculate(); return { left: g.left * 72, top: g.top * 72, w: g.widths[0] * 72, h: g.heights[0] * 72 }; });
      const fit = await card(p);
      t.eq([fit.left - 1, fit.top - 1, fit.width + 2, fit.height + 2].map(v => Math.round(v * 1000) / 1000), [g.left, g.top, g.w, g.h].map(v => Math.round(v * 1000) / 1000), 'fit: the outline fills the cell');
      // Size: 2in means the shape looks 2 in wide, so its own width is 142 pt
      await p.fill('#resW', '2in'); await p.press('#resW', 'Enter'); await p.waitForTimeout(400);
      t.eq((await card(p)).width, 142, 'size: 2 in includes the outline');
      await p.evaluate(() => { ST.state.edgeOutline = false; });
      await p.fill('#resW', '2in'); await p.press('#resW', 'Enter'); await p.waitForTimeout(400);
      t.eq((await card(p)).width, 144, 'off: 2 in is the shape itself');
    }
  }
];

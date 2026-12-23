// Margins first in Typography: quick picks, Same on all sides, and the selected shape's
// margins shown in the empty boxes.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));
const margins = (p, id) => p.evaluate(id => { var f = __m.byId(id).textFrame; return [f.leftMargin, f.rightMargin, f.topMargin, f.bottomMargin]; }, id);

module.exports = [
  {
    name: 'Margins come first, with picks and linked sides',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'typography', noAutoOpen: true } });
      const first = await p.evaluate(() => document.querySelector('section.tool[data-tool=typography] .tool-body .group-label').textContent);
      t.ok(/^Margins/.test(first), 'Margins is the first group: ' + first);
      await select(p, ['103'], 's3');
      await p.waitForTimeout(400);
      t.eq(await p.$eval('#tyMl', e => e.placeholder), '7.2 now', 'empty box shows the selected margin');
      const g = await p.evaluate(() => Math.round(ST.evaluatePt('g/2') * 100) / 100);
      const c = await t.count(p, () => p.click('#tyMPick [data-v="g/2"]'), 400);
      t.eq(await margins(p, '103'), [g, g, g, g], 'g/2 on every side');
      await p.fill('#tyMl', '5');
      const a = await t.count(p, () => p.click('#tyMargins'), 400);
      t.budget('margin pick: syncs over Apply margins', c.syncs - a.syncs, 0);
      // Same on all sides: typing in Left fills the rest
      await p.$eval('#tyMLink', e => e.click());
      await p.fill('#tyMl', '4');
      t.eq(await p.evaluate(() => [ST.state.tyMr, ST.state.tyMt, ST.state.tyMb]), ['4', '4', '4'], 'linked boxes follow Left');
      await p.press('#tyMl', 'Enter'); await p.waitForTimeout(300);
      t.eq(await margins(p, '103'), [4, 4, 4, 4], 'applied to every side');
      await p.$eval('#tyMLink', e => e.click());
      await p.fill('#tyMt', '0');
      t.eq(await p.evaluate(() => ST.state.tyMl), '4', 'unlinked boxes stay apart');
    }
  }
];

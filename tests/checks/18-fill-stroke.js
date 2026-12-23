// Fill and outline buttons in Colours: Swap, No fill, No outline and the outline weights.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));
const look = (p, ids) => p.evaluate(ids => ids.map(id => { var s = __m.byId(id); return [s.fill.type, s.fill.foregroundColor, s.lineFormat.visible, s.lineFormat.visible ? s.lineFormat.color : '', s.lineFormat.weight]; }), ids);

module.exports = [
  {
    name: 'Swap trades fill and outline colours',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'colours', noAutoOpen: true } });
      // 101 and 103 are blue cards with a dark outline, 100 has no fill and no outline
      await p.evaluate(() => { var s = __m.byId('102'); s.fill.setSolidColor('#FFC000'); s.lineFormat.visible = false; });
      await select(p, ['101', '102', '100']);
      const c = await t.count(p, () => p.click('#colQuick [data-v=swap]'), 400);
      const r = await look(p, ['101', '102', '100']);
      t.eq(r[0].slice(0, 4), ['Solid', '#003366', true, '#0071E3'], 'card fill and outline swap');
      t.eq(r[1].slice(0, 3), ['NoFill', '', true], 'fill only becomes outline only');
      t.eq(r[1][3], '#FFC000', 'outline takes the old fill');
      t.eq(r[2].slice(0, 3), ['NoFill', '', false], 'a shape with neither is left alone');
      t.ok(/Swapped the fill and outline of 2 shapes/.test(await p.textContent('#toast')), 'toast counts the swapped shapes');
      t.budget('colours: syncs to swap 3 shapes', c.syncs, 3);
    }
  },
  {
    name: 'No fill, No outline and weights',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'colours', noAutoOpen: true } });
      await select(p, ['101', '103']);
      t.eq(await p.isVisible('#colWeight'), false, 'weights hidden while Fill is chosen');
      await p.click('#colQuick [data-v=noline]'); await p.waitForTimeout(300);
      t.eq((await look(p, ['101', '103'])).map(x => x[2]), [false, false], 'outlines off');
      await p.click('#colTarget [data-v=line]'); await p.waitForTimeout(100);
      t.eq(await p.isVisible('#colWeight'), true, 'weights shown for Outline');
      const c = await t.count(p, () => p.click('#colWeight [data-v="0.5"]'), 400);
      t.eq((await look(p, ['101', '103'])).map(x => [x[2], x[4]]), [[true, 0.5], [true, 0.5]], 'outlines back at 0.5 pt');
      t.budget('colours: syncs to set an outline weight', c.syncs, 2);
      await p.click('#colQuick [data-v=nofill]'); await p.waitForTimeout(300);
      t.eq((await look(p, ['101', '103'])).map(x => x[0]), ['NoFill', 'NoFill'], 'fills cleared');
      // Repeat last action runs No fill again on a new selection
      await p.evaluate(() => __m.byId('102').fill.setSolidColor('#FFC000'));
      await select(p, ['102']);
      await p.evaluate(() => ST.runRepeat()); await p.waitForTimeout(300);
      t.eq((await look(p, ['102']))[0][0], 'NoFill', 'repeat clears the next fill');
    }
  }
];

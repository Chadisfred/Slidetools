// Position places the box you see: turned a quarter turn, or with Measure to the outline on.
// 101 is a turned label (200 x 40 at 90 degrees looks 40 x 200), 103 a card with a 6 pt outline,
// 100 a plain shape.
const setUp = (p, outline) => p.evaluate(outline => {
  var put = (id, l, t, w, h, rot) => Object.assign(__m.byId(id), { left: l, top: t, width: w, height: h, rotation: rot });
  put('100', 60, 50, 100, 60, 0); put('101', 220, 170, 200, 40, 90); put('103', 420, 90, 120, 80, 0);
  __m.byId('100').lineFormat.visible = false; __m.byId('101').lineFormat.visible = false;
  Object.assign(__m.byId('103').lineFormat, { visible: true, weight: 6 });
  ST.state.edgeOutline = outline;
}, outline);
const select = (p, ids) => p.evaluate(ids => { __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, ids).then(() => p.waitForTimeout(350));
const click = async (p, sel) => { await p.click(sel); await p.waitForTimeout(300); };
// The box you see, worked out here on its own and not with ST.edges
const seen = (p, id) => p.evaluate(id => {
  var s = __m.byId(id), q = s.rotation % 180 === 90, w = q ? s.height : s.width, h = q ? s.width : s.height;
  var i = ST.state.edgeOutline && s.lineFormat.visible ? s.lineFormat.weight / 2 : 0, cx = s.left + s.width / 2, cy = s.top + s.height / 2;
  return { l: cx - w / 2 - i, t: cy - h / 2 - i, r: cx + w / 2 + i, b: cy + h / 2 + i };
}, id);
const all = async p => [await seen(p, '100'), await seen(p, '101'), await seen(p, '103')];
const same = (t, list, msg) => t.ok(list.every(v => Math.abs(v - list[0]) < 1e-6), msg + ': ' + list.join(', '));
const open = t => t.open({ panels: { v: 3, open: 'arrange', levels: { arrange: 3 }, noAutoOpen: true } });
const IDS = ['100', '101', '103'];

module.exports = [
  {
    name: 'Position aligns the box you see',
    async run(t) {
      const p = await open(t);
      const EDGES = [['left', b => b.l], ['centres', b => (b.l + b.r) / 2], ['right', b => b.r], ['top', b => b.t], ['middles', b => (b.t + b.b) / 2], ['bottom', b => b.b]];
      for (const outline of [false, true]) {
        await select(p, IDS);
        for (const [name, edge] of EDGES) {
          await setUp(p, outline);
          await click(p, '#arrAlign [aria-label="Align ' + name + '"]');
          same(t, (await all(p)).map(edge), 'align ' + name + (outline ? ' with outlines' : ''));
        }
      }
      await setUp(p, false); await select(p, ['101']);
      await click(p, '#arrAlign [aria-label="Align left"]');
      same(t, [(await seen(p, '101')).l, await p.evaluate(() => ST.calculate().left * 72)], 'one turned shape lands on the grid area');
      await p.evaluate(() => { ST.state.arrAlignTo = 'key'; });
      await setUp(p, true); await select(p, IDS);
      const key = await seen(p, '103');
      await click(p, '#arrAlign [aria-label="Align right"]');
      t.eq(await seen(p, '103'), key, 'the largest shape stays still');
      same(t, (await all(p)).map(b => b.r), 'the others line up with its outline');
    }
  },
  {
    name: 'Position spaces, swaps and pastes the box you see',
    async run(t) {
      const p = await open(t);
      await p.fill('#arrGap', '12pt'); await p.waitForTimeout(200);
      await setUp(p, true); await select(p, IDS);
      await click(p, '#arrDistH');
      let [a, b, c] = await all(p);
      same(t, [12, b.l - a.r, c.l - b.r], 'Across leaves the gap between visible edges');
      await setUp(p, true); await click(p, '#arrDistV');
      const byTop = (await all(p)).sort((x, y) => x.t - y.t);
      same(t, [12, byTop[1].t - byTop[0].b, byTop[2].t - byTop[1].b], 'Down does too');
      await setUp(p, true); const before = await all(p);
      await click(p, '#arrSpreadH');
      [a, b, c] = await all(p);
      same(t, [b.l - a.r, c.l - b.r], 'Even gaps are even between visible edges');
      same(t, [a.l, before[0].l], 'the first shape stays'); same(t, [c.r, before[2].r], 'the last shape stays');
      await setUp(p, true); await select(p, ['101', '103']);
      const [, x, y] = await all(p);
      await click(p, '#arrSwap');
      const [, x2, y2] = await all(p);
      t.eq([x2.l, x2.t, y2.l, y2.t], [y.l, y.t, x.l, x.t], 'Swap trades the corners you see');
      // Paste onto a shape turned the same way fills the copied box, and 270 degrees counts as 90
      const turn = (id, deg) => p.evaluate(([id, deg]) => { __m.byId(id).rotation = deg; }, [id, deg]);
      const own = id => p.evaluate(id => { var s = __m.byId(id); return [s.width, s.height]; }, id);
      await setUp(p, true); await turn('103', 270); await select(p, ['101']); await click(p, '#posCopy');
      const label = await seen(p, '101');
      t.ok(/2\.78 x 0\.56 in/.test(await p.$eval('#posCopied', e => e.textContent)), 'the copied size reads as in the ruler');
      await select(p, ['103']); await click(p, '#posPaste');
      t.eq(await seen(p, '103'), label, 'Paste fills the box of the copied label');
      // Only one is turned: the sides stay the shape's own, so the text isn't squeezed
      await setUp(p, false); await select(p, ['100']); await click(p, '#posCopy');
      const plain = await seen(p, '100');
      await select(p, ['101']); await click(p, '#posPaste');
      const up = await seen(p, '101');
      t.eq(await own('101'), [100, 60], 'a turned label takes the length of a flat one along its text');
      t.eq([up.l, up.t], [plain.l, plain.t], 'and its seen corner lands on the copied one');
      // Size only, from the bottom right: that corner stays still
      await setUp(p, true); await p.evaluate(() => { ST.state.pasteWhat = 'size'; ST.state.pasteAnchor = 8; });
      const old = await seen(p, '101');
      await click(p, '#posPaste');
      const now = await seen(p, '101');
      t.eq([await own('101'), now.r, now.b], [[100, 60], old.r, old.b], 'Size only keeps the seen corner still');
      // Other angles go by the frame
      await setUp(p, true); await turn('101', 45); await select(p, ['100', '101']);
      await click(p, '#arrAlign [aria-label="Align left"]');
      t.eq(await p.evaluate(() => __m.byId('101').left), 60, 'a 45 degree shape is aligned by its frame');
    }
  },
  {
    name: 'Position keeps turned lines straight and takes no extra trips',
    async run(t) {
      const p = await open(t);
      // Two dimension lines drawn flat and turned upright
      await p.evaluate(() => { [['100', 80], ['101', 140]].forEach(([id, w]) => Object.assign(__m.byId(id), { type: 'Line', left: 50, top: 50, width: w, height: 0, rotation: 90 })); ST.state.edgeOutline = false; });
      await select(p, ['101']); await click(p, '#posCopy');
      await select(p, ['100']); await click(p, '#posPaste');
      t.eq(await p.evaluate(() => [__m.byId('100').width, __m.byId('100').height]), [140, 0], 'a pasted line keeps its zero side');
      await p.evaluate(() => { Object.assign(__m.byId('100'), { width: 90, height: 0, rotation: 0 }); });
      await select(p, ['100']); await click(p, '#posCopy'); await select(p, ['101']); await click(p, '#posPaste');
      t.eq(await p.evaluate(() => [__m.byId('101').width, __m.byId('101').height]), [90, 0], 'a flat line gives a turned one its length');
      await p.evaluate(() => { Object.assign(__m.byId('100'), { width: 0, height: 70 }); });
      await select(p, ['100']); await click(p, '#posCopy'); await select(p, ['101']); await click(p, '#posPaste');
      t.eq(await p.evaluate(() => [__m.byId('101').width, __m.byId('101').height]), [70, 0], 'and so does one drawn upright');
      await p.evaluate(() => { Object.assign(__m.byId('101'), { width: 0, height: 50, rotation: 0 }); __m.byId('100').rotation = 90; });
      await select(p, ['101']); await click(p, '#posCopy'); await select(p, ['100']); await click(p, '#posPaste');
      t.eq(await p.evaluate(() => [__m.byId('100').width, __m.byId('100').height]), [0, 50], 'a line that lies flat stays flat');
      await p.evaluate(() => { [['100'], ['101']].forEach(([id]) => { __m.byId(id).type = 'GeometricShape'; }); });
      await setUp(p, false); await select(p, IDS);
      // PowerPoint throws on a property that wasn't loaded, and the stand in doesn't
      const props = await p.evaluate(() => { var ws = ST.withSelection, got; ST.withSelection = l => { got = l; }; document.querySelector('#arrDistH').click(); ST.withSelection = ws; return got; });
      t.eq(props.slice().sort(), ['height', 'id', 'left', 'name', 'rotation', 'top', 'type', 'width'], 'every property the box needs is loaded');
      const turned = await t.count(p, () => p.click('#arrAlign [aria-label="Align left"]'), 400);
      await setUp(p, true);
      const outlined = await t.count(p, () => p.click('#arrAlign [aria-label="Align left"]'), 400);
      t.budget('align turned shapes: syncs', turned.syncs, 3);
      t.budget('align with Measure to the outline: syncs over a plain align', outlined.syncs - turned.syncs, 1);
    }
  }
];

// The grid saved in the deck: a button saves it, a colleague with another grid is offered it, and
// nothing changes until they accept. Uses the live deck in mock-office.js, which keeps tags and shapes.
const open = (t, o = {}) => t.open({ deck: 'picture', panels: { v: 3, open: o.tool || 'layout', noAutoOpen: true, levels: { layout: 3 } },
  before: 'window.__live = true; window.__tags = ' + JSON.stringify(o.tags || {}) + ';' + (o.before || ''), storage: o.state ? { slideToolsSettings: JSON.stringify(o.state) } : {} });
const KEYS = ['spacing', 'maxW', 'maxH', 'left', 'top', 'cols', 'rows', 'hIdx', 'vIdx', 'colRatio', 'rowRatio', 'preset'];
const grid = p => p.evaluate(k => k.map(x => ST.state[x]), KEYS);
const cells = p => p.evaluate(() => { const g = ST.grid; return [g.left, g.top, g.gapH, g.gapV].concat(g.widths, g.heights).map(v => Math.round(v * 1e4) / 1e4); });
const offer = p => p.evaluate(() => { const b = document.getElementById('banner'); return b.hidden ? null : b.querySelector('span').textContent; });
const toast = p => p.evaluate(() => document.getElementById('toast').textContent);
const shapes = p => p.evaluate(async () => (await __m.shapesOn()).map(s => [s.id, s.left, s.top, s.width, s.height]));
const click = (p, id) => p.click(id).then(() => p.waitForTimeout(200));
const HOUSE = { spacing: '30pt', maxW: '12', maxH: '5.5', left: '0.6', top: '1.1', cols: '4', rows: '2', hIdx: 1, vIdx: 1, preset: 'custom' };
const MINE = { spacing: '0.42', cols: '2', preset: 'golden' };
// The tags of a deck saved by someone with the grid in state
const saved = async (t, state) => { const p = await open(t, { state }); await click(p, '#gridSave'); return p.evaluate(() => Object.assign({}, __m.presTags)); };

module.exports = [
  {
    name: 'a colleague is offered the grid, nothing changes until they accept, and they can go back',
    async run(t) {
      const a = await open(t, { state: HOUSE });
      t.eq([await offer(a), await a.textContent('#gridNote')], [null, 'None saved.'], 'a deck without a grid');
      await click(a, '#gridSave');
      const tags = await a.evaluate(() => Object.assign({}, __m.presTags)), house = await cells(a);
      t.eq([await offer(a), await a.isDisabled('#gridSave')], [null, true], 'no offer for whoever saved it');

      // Size is open, and Grid was never built
      const p = await open(t, { tags, state: MINE, tool: 'resize' });
      const was = await grid(p), wasCells = await cells(p), at = await shapes(p);
      t.eq(await offer(p), "This deck has its own grid: 4 columns, 2 rows, 0.417 in spacing. Yours has different columns, column widths, rows, spacing, area and gaps. Using it won't move anything on your slides.", 'the offer');
      t.eq(await grid(p), was, 'an offer changes nothing');
      await click(p, '#offerUse');
      t.eq([await cells(p), await offer(p)], [house, null], 'accepted');
      t.eq(await shapes(p), at, 'nothing on the slide moves');
      // Changing the columns for one slide doesn't lose the way back
      await p.evaluate(() => { ST.openTool('layout'); });
      t.eq(await p.inputValue('#maxW'), '12', 'the boxes show it');
      await click(p, '[data-step="cols:-1"]');
      t.eq(await offer(p), null, 'no offer while working');
      await click(p, '#gridUse');
      t.eq(await cells(p), house, 'used again from Grid');
      await click(p, '#gridBack');
      t.eq([await grid(p), await cells(p)], [was, wasCells], 'back to their own, Golden included');
      t.eq([await offer(p), await p.isVisible('#gridBack')], [null, false], 'and not asked again');
    }
  },
  {
    name: 'Keep mine lasts until a different grid is saved',
    async run(t) {
      const tags = await saved(t, HOUSE);
      const p = await open(t, { tags, state: MINE });
      const was = await grid(p);
      await click(p, '#offerKeep');
      t.eq([await grid(p), await offer(p)], [was, null], 'kept');
      await p.waitForTimeout(400);
      await p.reload(); await p.waitForTimeout(900);
      t.eq([await offer(p), await p.isDisabled('#gridUse')], [null, false], 'after a restart: no offer, still in Grid');
      const kept = await p.evaluate(() => ST.state.gridKept);
      const q = await open(t, { tags: await saved(t, Object.assign({}, HOUSE, { cols: '3' })), state: Object.assign({ gridKept: kept }, MINE) });
      t.ok(/^This deck has its own grid: 3 columns, 2 rows/.test(await offer(q)), 'a new grid is offered: ' + await offer(q));
    }
  },
  {
    name: 'the same grid written another way is not offered, and Golden travels as a ratio',
    async run(t) {
      const p = await open(t, { tags: await saved(t, HOUSE), state: Object.assign({}, HOUSE, { spacing: '0.41667', maxW: '6*2' }) });
      t.eq([await offer(p), await p.textContent('#gridNote')], [null, '4 columns, 2 rows, 0.417 in spacing. Same as yours.'], 'same grid');
      const q = await open(t, { tags: await saved(t, MINE), state: HOUSE }), g = await open(t, { state: MINE });
      await click(q, '#offerUse');
      t.eq(await cells(q), await cells(g), 'Golden widths');
    }
  },
  {
    name: 'a failed save, a damaged tag and an unread deck are handled',
    async run(t) {
      const p = await open(t, { state: HOUSE });
      await p.evaluate(() => { const run = PowerPoint.run; PowerPoint.run = () => { PowerPoint.run = run; return Promise.reject(Object.assign(new Error('no'), { code: 'AccessDenied' })); }; });
      await click(p, '#gridSave');
      t.eq([await toast(p), await p.textContent('#gridNote')], ["Couldn't save the grid in this deck. The presentation is read only or locked, so it can't be changed.", 'None saved.'], 'refused');
      const tag = v => ({ SLIDETOOLS_GRID_N: '1', SLIDETOOLS_GRID_0: v });
      const q = await open(t, { tags: tag('[1'), state: HOUSE });
      t.eq(await offer(q), null, 'broken JSON');
      await click(q, '#gridSave');
      t.eq(await q.textContent('#gridNote'), '4 columns, 2 rows, 0.417 in spacing. Same as yours.', 'and it can be saved over');
      const G = { spacing: '0.5', maxW: '12', maxH: '5', left: '1', top: '1', cols: '4', rows: '2', hIdx: 1, vIdx: 1, colRatio: '', rowRatio: '', at: 5 };
      const clean = await q.evaluate(([G, list]) => list.map(x => { const v = ST._layout.cleanGrid(x && typeof x === 'object' ? Object.assign({}, G, x) : x); return v && [v.cols, v.left, v.colRatio, v.spacing].join(' '); }),
        [G, [{}, { cols: '99' }, { cols: 4, left: null }, { colRatio: '1:2' }, { spacing: [0.5], colRatio: { a: 1 } }, { hIdx: 'length' }, { maxW: '1', spacing: '9' }, { spacing: '0' }, { at: null }, 7, null]]);
      t.eq(clean, ['4 1  0.5', '12 1  0.5', '4 0  0.5', '2 1 1:2 0.5', '4 1  0.5', null, null, null, null, null, null], 'cleaned or refused');
      await q.fill('#spacing', '0');
      t.ok(await q.isDisabled('#gridSave'), 'a grid without spacing is not saved');
      // The read at startup failed, so saving looks first and doesn't replace what it finds
      const tags = await saved(t, HOUSE);
      const r = await open(t, { tags, state: MINE, before: 'addEventListener("DOMContentLoaded", function () { ST.tagStore.get = (function (get) { var n = 0; return function (k) { return k === "SLIDETOOLS_GRID" && !n++ ? Promise.reject(new Error("no")) : get(k); }; })(ST.tagStore.get); });' });
      t.eq(await offer(r), null, 'unread');
      await click(r, '#gridSave');
      t.eq(await toast(r), 'This deck already has a grid. Check it before you replace it.', 'found on saving');
      t.eq(await r.evaluate(() => __m.presTags), tags, 'left alone');
    }
  },
  {
    name: 'replacing the deck grid asks first and keeps the way back',
    async run(t) {
      const tags = await saved(t, HOUSE), p = await open(t, { tags, state: MINE });
      const was = await grid(p);
      await click(p, '#offerUse'); await click(p, '[data-step="cols:-1"]');
      await click(p, '#gridSave');
      t.eq(await p.textContent('.sheet .sheet-text'), "Colleagues will be offered your grid (3 columns, 2 rows, 0.417 in spacing) instead of the one in the deck now (4 columns, 2 rows, 0.417 in spacing). Undo can't bring that one back.", 'the question');
      await click(p, '#gridCancel');
      t.eq(await p.evaluate(() => __m.presTags), tags, 'cancelled');
      await click(p, '#gridSave'); await click(p, '#gridReplace');
      t.eq(await p.textContent('#gridNote'), '3 columns, 2 rows, 0.417 in spacing. Same as yours.', 'replaced');
      await click(p, '#gridBack');
      t.eq(await grid(p), was, 'back to their own');
    }
  },
  {
    name: 'from deck to deck: columns are not asked about again, another grid is, and Back finds the right one',
    async run(t) {
      const house = await saved(t, HOUSE), other = await saved(t, Object.assign({}, HOUSE, { spacing: '0.5', cols: '6' }));
      const state = p => p.evaluate(() => JSON.parse(JSON.stringify(ST.state)));
      let p = await open(t, { tags: house, state: MINE });
      const was = await grid(p);
      await click(p, '#offerUse'); await click(p, '[data-step="cols:-1"]');
      p = await open(t, { tags: house, state: await state(p) });
      t.eq(await offer(p), null, 'other columns for a slide, opened again');
      p = await open(t, { state: await state(p) });
      t.eq(await p.textContent('#gridNote'), "None saved. Yours started from another deck's grid.", 'a deck without a grid');
      p = await open(t, { tags: other, state: await state(p) });
      t.ok(/^This deck has its own grid: 6 columns/.test(await offer(p)), 'the other deck: ' + await offer(p));
      await click(p, '#offerUse');
      p = await open(t, { tags: house, state: await state(p) });
      t.ok(/^This deck has its own grid: 4 columns/.test(await offer(p)), 'the first deck again: ' + await offer(p));
      const s = await state(p);
      await click(p, '#gridBack');
      t.eq(await grid(p), was, 'back past both decks');
      // A new grid of their own, made since
      p = await open(t, { tags: house, state: Object.assign(s, { spacing: '0.3', cols: '7' }) });
      const own = await grid(p);
      await click(p, '#offerUse'); await click(p, '#gridBack');
      t.eq(await grid(p), own, 'back to the newer one');
    }
  }
];

// Deck check for gaps: shapes almost in line and gaps almost equal are found and fixed, and what
// was placed on purpose is left alone. The live deck throws on a property that wasn't loaded.
const open = (t, checks, before) => t.open({ deck: 'live', before, storage: { slideToolsSettings: JSON.stringify({ dcChecks: checks || 'align,gaps' }) }, panels: { v: 3, open: 'deckcheck', noAutoOpen: true } });
// slides: one list of [name, left, top, width, height, more] per slide
const put = (p, ...slides) => p.evaluate(slides => {
  const make = (b, i) => Object.assign({ id: String(i + 2), type: 'GeometricShape', name: b[0], left: b[1], top: b[2], width: b[3], height: b[4], rotation: 0, line: null, text: '' }, b[5]);
  __m.slides = slides.map((list, n) => ({ id: 's' + n, shapes: list.map(make) }));
  __m.sel = { slides: ['s0'], shapes: [] };
}, slides);
const check = async p => { await p.click('#dcRun'); await p.waitForTimeout(250); return p.evaluate(() => ST._deckcheck.found().items.map(f => f.name + ': ' + f.text)); };
const fixAll = async p => { await p.click('#dcFixAll'); await p.waitForTimeout(250); };
const at = (p, n = 0) => p.evaluate(n => Object.fromEntries(__m.slides[n].shapes.map(s => [s.name, [s.left, s.top].map(v => Math.round(v * 100) / 100)])), n);
const toast = p => p.evaluate(() => document.querySelector('.toast').textContent);
const text = { type: 'TextBox' };
const row = (n, top, more) => Array.from({ length: n }, (x, i) => ['c' + i, 40 + 220 * i, top, 200, 100, more]);

module.exports = [
  {
    name: 'Deck check finds and fixes shapes almost in line and gaps almost equal',
    async run(t) {
      const p = await open(t);
      const cards = row(4, 100); cards[2][2] = 103;
      const gaps = row(4, 100); gaps[1][1] += 4;
      const pair = [['a', 40, 100, 200, 100], ['b', 260, 102, 200, 100]];
      await put(p, cards, gaps, pair);
      const c = await t.count(p, () => p.click('#dcRun'));
      t.eq(await check(p), ['c2: 3 pt too low', 'c1: Gaps across 16 to 24 pt', 'b: 2 pt too low'], 'one finding each');
      t.budget('deck check for gaps: syncs', c.syncs, 4);
      await p.click('.dc-row[data-kind=gaps] .dc-show'); await p.waitForTimeout(200);
      t.eq(await p.evaluate(() => __m.sel), { slides: ['s1'], shapes: ['2', '3', '4', '5'] }, 'a gap row selects its shapes');
      await p.click('.dc-row[data-kind=align] .dc-fix'); await p.waitForTimeout(250);
      t.eq((await at(p, 0)).c2, [480, 100], 'Fix lines it up');
      await fixAll(p);
      t.eq(await toast(p), 'Fixed 2 things.', 'the message');
      t.eq([await at(p, 1), (await at(p, 2)).b], [{ c0: [40, 100], c1: [260, 100], c2: [480, 100], c3: [700, 100] }, [260, 100]], 'all put right');
      t.eq(await check(p), [], 'nothing left');
    }
  },
  {
    name: 'Deck check moves what belongs together',
    async run(t) {
      const p = await open(t);
      // Two rows of cards under a title, one card dragged with its label: only that card is named
      const grid = [['title', 40, 20, 860, 50, text]];
      [120, 260].forEach((top, r) => [0, 1, 2, 3].forEach(i => { const d = r === 0 && i === 3 ? -3 : 0; grid.push(['card' + r + i, 40 + 220 * i + d, top, 200, 100], ['label' + r + i, 50 + 220 * i + d, top + 10, 60 + 9 * i, 20, text]); }));
      await put(p, grid);
      t.eq(await check(p), ['card03: 3 pt too far left, moves 2 shapes'], 'one finding for a card and its label');
      await fixAll(p);
      const now = await at(p);
      t.eq([now.card03, now.label03], [[700, 120], [710, 130]], 'the label goes along');
      t.eq(await check(p), [], 'nothing left');
      // Headings over the cards move with them
      await put(p, [0, 1, 2, 3].flatMap(i => { const d = i === 1 ? 4 : 0; return [['h' + i, 40 + 220 * i + d, 90, 80 + 25 * i, 20, text], ['c' + i, 40 + 220 * i + d, 120, 200, 200]]; }));
      t.eq((await check(p)).length, 1, 'headings and cards are one finding');
      await fixAll(p);
      t.eq([(await at(p)).h1, (await at(p)).c1], [[260, 90], [260, 120]], 'the heading goes along');
      // A card dragged without its label
      const loose = row(3, 100).flatMap((c, i) => [c, ['l' + i, c[1] + 10, 110, 100, 20, text]]); loose[2][2] = 104;
      await put(p, loose);
      await check(p); await fixAll(p);
      t.eq([(await at(p)).c1, (await at(p)).l1], [[260, 100], [270, 110]], 'a label already in line stays');
      // An icon goes back to the other icons, not to the bottoms of the labels beside them
      await put(p, [0, 1, 2, 3].flatMap(i => [['i' + i, 40 + 225 * i, i === 2 ? 133 : 130, 44, 44, { type: 'Image' }], ['n' + i, 94 + 225 * i, 126, 146, 34, text], ['t' + i, 94 + 225 * i, 160, 146, 18, text]]));
      t.eq(await check(p), ['i2: 3 pt too low'], 'shapes of its own kind come first');
      // A column, with the gap of one shape both out of line and uneven, fixed row by row
      await put(p, [0, 1, 2, 3].map(i => ['r' + i, 40 + (i === 1 ? 3 : 0), 60 + 110 * i + (i === 1 ? 4 : 0), 140, 80]));
      t.eq(await check(p), ['r1: 3 pt too far right', 'r1: Gaps down 26 to 34 pt'], 'both ways');
      for (let i = 0; i < 2; i++) { await p.click('.dc-fix'); await p.waitForTimeout(250); }
      t.eq((await at(p)).r1, [40, 170], 'fixed one after the other');
      // A gap isn't evened out by breaking a line with the column beside it
      await put(p, [60, 170, 280].flatMap((v, i) => [['l' + i, 40, v, 140, 80], ['r' + i, 210, i ? v : 48, 140, 80]]));
      t.eq(await check(p), [], 'columns side by side stay in line');
      // Only the gaps, with no word about the line they break too
      await put(p, [...row(4, 100), ...row(4, 260).map(c => ['d' + c[0], ...c.slice(1)])].map(c => c[0] === 'c3' ? ['c3', 697, 100, 200, 100] : c));
      await p.click('#dcChecks [data-v=align]');
      t.eq(await check(p), ['c3: Gaps across 17 to 20 pt'], 'Uneven gaps on its own');
      await p.click('#dcChecks [data-v=align]');
      // Chevrons run into each other a little
      await put(p, [0, 1, 2, 3].map(i => ['v' + i, 40 + 172 * i, i === 2 ? 119 : 116, 184, 60]));
      t.eq(await check(p), ['v2: 3 pt too low'], 'chevrons');
      // A group counts as one shape
      const groups = row(3, 100, { type: 'Group', shapes: [{ id: '90', type: 'GeometricShape', name: 'in', left: 43, top: 107, width: 20, height: 20, rotation: 0, line: null }, { id: '91', type: 'GeometricShape', name: 'in 2', left: 83, top: 109, width: 20, height: 20, rotation: 0, line: null }] }); groups[1][2] = 97;
      await put(p, groups);
      t.eq(await check(p), ['c1: 3 pt too high'], 'a group, and nothing inside groups');
    }
  },
  {
    name: 'Deck check leaves a placed assembly alone, also inside a group',
    async run(t) {
      const p = await open(t, 'grid,align,gaps,outline,margins,fonts');
      const inner = [{ id: '90', type: 'GeometricShape', name: '1', left: 503, top: 107, width: 20, height: 20, rotation: 0, line: { weight: 1, color: '#000000' }, text: 'x' }];
      const drawing = ['Assembly drawing', 43, 103, 200, 100, { type: 'Image' }], callouts = ['Assembly callouts', 501, 101, 200, 100, { type: 'Group', shapes: inner }];
      await put(p, [['card', 260, 97, 200, 100], drawing, callouts]);
      t.eq((await check(p)).filter(f => !/^card/.test(f)), [], 'only the card is looked at');
      const was = await at(p);
      await fixAll(p);
      const now = await at(p);
      t.eq([now['Assembly drawing'], now['Assembly callouts']], [was['Assembly drawing'], was['Assembly callouts']], 'both parts stay');
      await put(p, [['mine', 41, 101, 700, 200, { type: 'Group', shapes: [Object.assign({ id: '80', name: callouts[0], left: 501, top: 101, width: 200, height: 100, rotation: 0, line: null }, callouts[5])] }]]);
      t.eq(await check(p), [], 'in a group of your own');
    }
  },
  {
    name: 'Deck check leaves deliberate offsets alone',
    async run(t) {
      const p = await open(t);
      const alone = async (msg, shapes) => { await put(p, shapes); t.eq(await check(p), [], msg); };
      await alone('an even row', row(4, 100));
      await alone('a staircase', row(4, 100).map((c, i) => [c[0], c[1], 100 + 12 * i, 200, 100]));
      await alone('a wide gap', row(4, 100).map((c, i) => [c[0], c[1] + (i > 1 ? 20 : 0), 100, 200, 100]));
      await alone('full width text with its own spacing', [['title', 40, 20, 880, 60, text], ['body', 40, 92, 880, 300, text], ['source', 40, 408, 880, 24, text]]);
      await alone('icon and number pairs', [0, 1, 2].flatMap(i => [['i' + i, 40 + 142 * i, 100, 30, 30], ['n' + i, 78 + 142 * i, 100, 92, 30, text]]));
      await alone('text boxes of different widths', [82, 86, 79, 90].map((w, i) => ['l' + i, 40 + 100 * i, 100, w, 20, text]));
      await alone('shadows', row(3, 100).flatMap(c => [['s' + c[0], c[1] + 4, 104, 200, 100], c]));
      await alone('lines and tilted shapes', [...row(2, 100), ['line', 40, 103, 200, 0, { type: 'Line' }], ['tilt', 480, 103, 200, 100, { rotation: 8 }]]);
      // Shadows and evenly placed logos stay, even next to a line that other shapes keep
      await alone('shadows under other rows', [...row(4, 60), ...row(4, 200).flatMap(c => [['s' + c[0], c[1] + 4, 204, 200, 100], ['p' + c[0], c[1], 200, 200, 100]])]);
      await alone('logos over a chart', [...[[40, 110], [190, 72], [302, 140], [482, 90], [612, 124]].map((v, i) => ['g' + i, v[0], 132, v[1], 36, { type: 'Image' }]), ['column', 200, 332, 44, 118], ['year', 200, 456, 44, 14, text]]);
      await alone('a header row further from its table', [0, 1, 2].flatMap(c => [104, 146, 183, 220, 257].map((v, i) => ['t' + c + i, 48 + 146 * c, v, 134, 30])));
      await alone('two photos beside text with its own top', [48, 488].flatMap((v, i) => [['p' + i, v, 110, 120, 160, { type: 'Image' }], ['n' + i, v + 130, 108, 200, 24, text], ['q' + i, v + 340, 108, 60, 40]]));
      await alone('a label near the edge of its card', [['title', 40, 20, 300, 40], ['body', 40, 70, 300, 40], ['card', 40, 130, 300, 200], ['label', 45, 134, 100, 20, text]]);
    }
  },
  {
    name: 'Deck check for gaps works with the grid, turned shapes and shapes moved since',
    async run(t) {
      // The grid has the last word: after Fix all nothing is found again
      let p = await open(t, 'grid,align,gaps');
      const rough = row(4, 101); rough[2][2] = 104; rough[1][1] += 3;
      await put(p, rough);
      await check(p); await fixAll(p);
      const tops = Object.values(await at(p)).map(v => v[1]);
      t.eq(new Set(tops).size, 1, 'in line on one grid step: ' + tops);
      t.eq(await check(p), [], 'nothing left with the grid on');
      // Turned a quarter: the box you see is compared
      p = await open(t);
      await put(p, [['turned', 0, 143, 100, 20, { rotation: 90 }], ['b', 100, 100, 20, 100], ['c', 160, 100, 20, 100]]); // seen from 40, 103
      t.eq(await check(p), ['turned: 3 pt too low'], 'a turned shape');
      await fixAll(p);
      t.eq((await at(p)).turned, [0, 140], 'and its fix');
      const cards = row(4, 100); cards[2][2] = 103;
      await put(p, cards);
      await check(p);
      await p.evaluate(() => { __m.slides[0].shapes[2].top = 300; });
      await fixAll(p);
      t.eq((await at(p)).c2, [480, 300], 'a shape moved since the check stays');
      t.eq(await toast(p), '1 finding skipped, because shapes moved since the check. Check again.', 'and says so');
      // So does one whose neighbours moved, while the rest is fixed
      const even = row(3, 100); even[1][1] = 264;
      await put(p, even, cards);
      await check(p);
      await p.evaluate(() => { __m.slides[0].shapes[2].left = 488; });
      await fixAll(p);
      t.eq([(await at(p)).c1, (await at(p, 1)).c2], [[264, 100], [480, 100]], 'a row put right by hand stays');
      t.eq(await toast(p), 'Fixed 1 thing. 1 finding skipped, because shapes moved since the check. Check again.', 'one of each');
      // On a grid step already, a label isn't pulled off it by its card
      p = await open(t, 'grid,align,gaps');
      const g = await p.evaluate(() => ({ step: ST.grid.spacing * 72, x: ST.grid.left * 72, y: ST.grid.top * 72 }));
      const on = [0, 8, 16].map((n, i) => ['c' + i, g.x + n * g.step, g.y + 4 * g.step + (i === 1 ? 4 : 0), 200, 100]);
      await put(p, [...on, ['label', g.x + 9 * g.step, g.y + 5 * g.step, 60, 20, text]]);
      await check(p); await fixAll(p);
      t.eq(await check(p), [], 'cards and the label all end on the grid');
    }
  }
];

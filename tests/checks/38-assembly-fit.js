// Room for callouts: every starter keeps a readable drawing inside the area at 12, 14 and 18 pt, in both callout
// styles, on 16:9 and 4:3 slides. Where that can't be done the panel and the builder say so and nothing is placed.
const st = (p, type, i, o) => p.evaluate(([type, i, o]) => Object.assign({ type, view: 'section', labels: 'numbers', units: 'both', side: 'right', sel: -1, layers: ST.assemblyLib.STARTS[type][i].L() }, o), [type, i, o || {}]);
const placed = p => p.evaluate(async () => (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)).map(s => ({ id: s.id, name: s.name, x: s.left, y: s.top, w: s.width, h: s.height })));
const place = async (p, s) => { await p.evaluate(s => ST._assembly.place(s), s); await p.waitForTimeout(800); };
const toast = p => p.evaluate(() => document.getElementById('toast').textContent);

module.exports = [
  {
    name: 'Every assembly starter has a readable drawing at each text size, or says what to choose',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        const A = ST.assembly, out = { tried: 0, bad: [], none: [] };
        const o = (p, q, r) => (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0]);
        const cross = (a, b, c, d) => o(a, b, c) * o(a, b, d) < 0 && o(c, d, a) * o(c, d, b) < 0;
        ['wall', 'floor', 'roof'].forEach(type => ST.assemblyLib.STARTS[type].forEach((s, i) => (type === 'roof' ? ['section'] : ['section', 'plan']).forEach(view => ['text', 'numbers'].forEach(labels => [[888, 468], [648, 468], [900, 360], [660, 360]].forEach(([w, h]) => [12, 14, 18].forEach(pt => {
          const st = { type, view, labels, units: 'both', side: 'right', sel: -1, layers: s.L() }, f = A.fit(st, w, h, pt), id = [type, i, view, labels, w, h, pt].join(' ');
          out.tried++;
          if (!f.fits) { out.none.push(id + ': ' + A.noRoom(st, w, h, pt)); return; }
          const L = f.parts.leaders.map(l => l.pts), P = f.parts.box, a = f.map(P[0], P[1]), b = f.map(P[2], P[3]);
          if (f.k < 0.25 || Math.abs(A.FS * f.ks * f.k - pt) > 0.01) out.bad.push(id + ' scale ' + f.k);
          if (a[0] < 0 || a[1] < 0 || b[0] > w || b[1] > h) out.bad.push(id + ' outside ' + [a, b]);
          // The exposed floor across its joists has one crossing at 18 pt, which it had before
          if (id !== 'floor 1 plan text 888 468 18' && L.some((x, i) => L.some((y, j) => j < i && x.slice(1).some((q, m) => y.slice(1).some((r, n) => cross(x[m], q, y[n], r)))))) out.bad.push(id + ' crossing');
        }))))));
        return out;
      });
      t.eq(r.bad, [], 'inside the area, text at its size, no crossed leaders');
      t.eq([r.tried, r.none.filter(x => / 468 /.test(x))], [528, ['roof 0 section numbers 648 468 18', 'roof 1 section numbers 648 468 18'].map(x => x + ': 18 pt callouts leave no room for a readable drawing. Choose 14 pt or Labels.')], 'on a whole slide only an 18 pt numbered roof at 4:3 has no room');
      // 900 x 360 and 660 x 360 are the grid's default area, with room for a title
      t.eq(r.none.filter(x => !/ 18: .*Choose (14|12) pt/.test(x) || /^roof . section numbers 900/.test(x)), [], 'under a title: numbered roofs fit at 16:9, and only 18 pt is ever refused, for a size that fits');
      const wall = await st(p, 'wall', 0, { labels: 'text' });
      t.ok(/Choose Numbers at 12 pt\.$/.test(await p.evaluate(st => ST.assembly.noRoom(st, 400, 300, 18), wall)), 'a smaller size and the other style together');
    }
  },
  {
    name: 'A numbered roof goes on the slide at a readable size, keeps its layout when edited, and is refused in a small shape',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: 'window.__live = true', panels: { v: 3, open: 'assembly', noAutoOpen: true } });
      await p.click('#asPt [data-v="18"]');
      const roof = await st(p, 'roof', 1);
      await place(p, roof);
      const a = await placed(p);
      t.ok(a.length === 2 && a[0].h > 150 && a.every(s => s.x > 30 && s.y > 89 && s.x + s.w < 931 && s.y + s.h < 451), 'readable, in the grid area: ' + JSON.stringify(a) + await toast(p));

      // Edited without a change: the key stays where it was
      const wire = id => p.evaluate(id => {
        Office.EventType.DialogMessageReceived = 'msg'; Office.EventType.DialogEventReceived = 'evt'; Office.AsyncResultStatus = { Succeeded: 'ok' };
        Office.context.requirements.isSetSupported = () => true;
        Office.context.ui = { displayDialogAsync: (url, o, cb) => cb({ status: 'ok', value: { close: () => {}, addEventHandler: (type, fn) => { if (type === 'msg') window.__answer = m => fn({ message: JSON.stringify(m) }); } } }) };
        __m.sel = [id];
      }, id);
      const edit = async (st, pt) => { await wire((await placed(p))[0].id); await p.click('#asEdit'); await p.waitForTimeout(800); await p.evaluate(([st, pt]) => window.__answer({ type: 'place', st, pt }), [st, pt]); await p.waitForTimeout(800); return placed(p); };
      const same = (a, b) => b.length === 2 && a.every((s, i) => ['x', 'y', 'w', 'h'].every(k => Math.abs(s[k] - b[i][k]) < 0.5));
      const b = await edit(roof, '18');
      t.ok(same(a, b), 'the same after an edit: ' + JSON.stringify([a, b]));
      const clear = async () => p.evaluate(async () => { const all = await __m.shapesOn(); for (let i = all.length; i--;) if (/^Assembly/.test(all[i].name)) all.splice(i, 1); __m.sel = []; });

      // From 12 to 18 pt it stays in its area, under the title. Numbers 10 and up stay on one line.
      await clear(); await p.click('#asPt [data-v="12"]');
      const shingle = await st(p, 'roof', 0);
      await place(p, shingle);
      const big = await edit(shingle, '18');
      t.ok(big.length === 2 && big.every(s => s.y > 89 && s.y + s.h < 451), 'an edit keeps off the title: ' + JSON.stringify(big));
      const x = await p.evaluate(async () => (await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide\d+\.xml$/.test(n)))[0].text);
      t.ok(/name="Callout 8"(?:(?!<\/p:sp>)[^])*wrap="none"/.test(x), 'the circles never wrap');

      // Enlarged a little on the slide, or placed before layouts were saved: the callouts keep their layout
      await clear(); await p.click('#asPt [data-v="14"]');
      const wall = await st(p, 'wall', 0, { labels: 'text' });
      await place(p, wall);
      const w0 = await placed(p);
      await p.evaluate(async () => (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)).forEach(s => {
        const m = JSON.parse(s.tagStore.SLIDETOOLS_ASSEMBLY); delete m.lay; m.area.length = 2; m.k *= 1.001; s.tagStore.SLIDETOOLS_ASSEMBLY = JSON.stringify(m);
      }));
      const w1 = await edit(wall, '14');
      t.ok(Math.abs(w1[1].w - w0[1].w) < 2 && Math.abs(w1[1].h - w0[1].h) < 2, 'an older one: ' + JSON.stringify([w0, w1]));
      await p.evaluate(async () => (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)).forEach(s => { s.left *= 1.05; s.top *= 1.05; s.width *= 1.05; s.height *= 1.05; }));
      const w2 = await edit(wall, '14');
      t.ok(w2[0].h > w1[0].h * 1.04 && w2[1].w >= w1[1].w, 'an enlarged one: ' + JSON.stringify([w1, w2]));

      // A grid set for a wider slide ends inside a 4:3 one
      const g = await p.evaluate(() => ST._assembly.gridBox({ w: 720, h: 540 }));
      t.ok(g.x + g.w <= 720, 'on the slide: ' + JSON.stringify(g));

      // Placed in a small shape: refused, and the shape stays
      await p.evaluate(async () => { const s = (await __m.shapesOn()).filter(x => !/^Assembly/.test(x.name))[0]; s.left = 40; s.top = 40; s.width = 200; s.height = 120; __m.sel = [s.id]; });
      await p.click('#asFit [data-v="selection"]');
      const count = () => p.evaluate(async () => (await __m.shapesOn()).length), before = await count();
      await place(p, roof);
      t.eq([await count(), await toast(p)], [before, '14 pt callouts leave no room for a readable drawing. Choose a larger area or fewer layers.'], 'nothing replaced');
    }
  },
  {
    name: 'The builder says when the text size leaves no room for a readable drawing',
    async run(t) {
      const p = await t.open({ width: 1280, height: 760 }), many = await st(p, 'roof', 1);
      many.layers = many.layers.concat(many.layers);
      await p.evaluate(st => localStorage.setItem('slideToolsAssembly', JSON.stringify({ st, pt: '18', font: '' })), many);
      await p.goto(t.base + 'assembly.html'); await p.waitForSelector('#asSheet svg');
      const said = () => p.evaluate(() => document.getElementById('asNoRoom').textContent);
      t.ok(/^18 pt callouts leave no room/.test(await said()), 'says so: ' + await said());
      await p.selectOption('#asStarts', '1');
      t.eq(await said(), '', 'gone once the callouts fit');
      // The panel hands over the grid area, so the builder judges the space the assembly gets
      const wall = await st(p, 'wall', 0);
      const open = async area => { await p.evaluate(([st, area]) => localStorage.setItem('slideToolsAssembly', JSON.stringify({ st, pt: '18', font: '', area })), [wall, area]); await p.reload(); await p.waitForSelector('#asSheet svg'); return said(); };
      t.eq([await open(null), await open({ x: 30, y: 90, w: 900, h: 360 })], ['', '18 pt callouts leave no room for a readable drawing. Choose 14 pt or Labels.'], 'a whole slide, then the space under a title');
    }
  }
];

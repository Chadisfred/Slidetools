// Edit selected assembly: a placed assembly carries its settings, opens in the builder with them, and is replaced
// where it stands. Uses the live deck in mock-office.js, which keeps tags, moves and slides as PowerPoint does.
const W = 700;
// The panel on a live deck, with the builder window replaced by one the check answers for
const open = async t => {
  const p = await t.open({ deck: 'picture', before: 'window.__live = true', panels: { v: 3, open: 'assembly', noAutoOpen: true } });
  await p.evaluate(() => {
    Office.EventType.DialogMessageReceived = 'msg'; Office.EventType.DialogEventReceived = 'evt'; Office.AsyncResultStatus = { Succeeded: 'ok' };
    Office.context.requirements.isSetSupported = () => true;
    Office.context.ui = { displayDialogAsync: (url, o, cb) => {
      window.__handed = JSON.parse(localStorage.getItem('slideToolsAssembly'));
      cb({ status: 'ok', value: { close: () => {}, addEventHandler: (type, fn) => { if (type === 'msg') window.__answer = m => fn({ message: JSON.stringify(m) }); } } });
    } };
  });
  return p;
};
// An exterior wall with 2 in of insulation outside the sheathing
const WALL = p => p.evaluate(() => { const L = ST.assemblyLib, S = L.settle({ kind: 'ext', cit: '2' }); return { type: L.typeOf(S), view: 'section', labels: 'text', units: 'both', side: 'right', sel: -1, layers: L.build(S) }; });
const place = async (p, st) => { await p.evaluate(st => ST._assembly.place(st), st); await p.waitForTimeout(W); };
const parts = (p, id) => p.evaluate(async id => (await __m.shapesOn(id)).filter(s => /^Assembly/.test(s.name)).map(s => ({ id: s.id, name: s.name, x: s.left, y: s.top, w: s.width, h: s.height, tag: JSON.parse(s.tagStore.SLIDETOOLS_ASSEMBLY || 'null') })), id);
const select = (p, ids) => p.evaluate(ids => { __m.sel = ids; }, ids);
const edit = async p => { await p.evaluate(() => { window.__handed = null; }); await p.click('#asEdit'); await p.waitForTimeout(W); return p.evaluate(() => window.__handed); };
const answer = async (p, st, pt) => { await p.evaluate(([st, pt]) => window.__answer({ type: 'place', st, pt }), [st, pt]); await p.waitForTimeout(W); };
const toast = p => p.evaluate(() => document.getElementById('toast').textContent);
const xml = p => p.evaluate(async () => (await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide\d+\.xml$/.test(n)))[0].text);
const middle = s => [s.x + s.w / 2, s.y + s.h / 2];
const near = (a, b, d) => a.every((v, i) => Math.abs(v - b[i]) <= d);
const thicker = st => { const s = JSON.parse(JSON.stringify(st)); s.layers.filter(l => l.t === 2)[0].t = 3; return s; };

module.exports = [
  {
    name: 'Edit opens a placed assembly with its own settings and replaces it where it stands',
    async run(t) {
      const p = await open(t), wall = await WALL(p);
      await p.click('#asPt [data-v="18"]');
      await place(p, wall);
      const a = await parts(p);
      t.eq(a.map(s => [s.name, s.tag && s.tag.kind, s.tag && s.tag.pt]), [['Assembly drawing', 'picture', 18], ['Assembly callouts', 'callouts', 18]], 'both parts carry the settings');
      t.eq(a[0].tag.id === a[1].tag.id, true, 'one id for the pair');

      // A colleague: nothing remembered on this computer, another text size, the drawing selected
      await p.evaluate(() => { ST.state.asLast = ''; ST.state.asPt = '12'; });
      await select(p, [a[0].id]);
      const c = await t.count(p, async () => { t.eq([(await edit(p)).pt], [18], 'opens at its own text size'); }, 0);
      t.budget('edit an assembly: slide exports', c.exports, 1);
      const handed = await p.evaluate(() => window.__handed.st);
      t.eq([handed.layers.map(l => [l.m, l.t]), handed.mode], [wall.layers.map(l => [l.m, l.t]), 'edit'], 'the same layers, in the editor');

      const before = await p.evaluate(() => __m.slides.length);
      await answer(p, thicker(handed), '18');
      const b = await parts(p), x = await xml(p);
      t.eq(await p.evaluate(() => __m.slides.length), before, 'same number of slides');
      t.eq(b.map(s => [s.name, s.id]), a.map(s => [s.name, s.id]), 'one assembly, with the ids animations use');
      t.eq(new Set((x.match(/<p:cNvPr id="\d+"/g))).size, x.match(/<p:cNvPr id="\d+"/g).length, 'every id once');
      t.ok(near(middle(b[0]), middle(a[0]), 0.1) && Math.abs(b[0].h - a[0].h) < 0.1, 'the drawing keeps its middle and its scale: ' + JSON.stringify([a[0], b[0]]));
      t.eq(await p.evaluate(() => ST.state.asPt), '12', 'the panel keeps its own text size');
      t.ok(/3"/.test(x) && !/>2" /.test(x), 'the callout reads 3 in');
      t.eq(await p.evaluate(() => __m.sel.length), 1, 'the callouts are selected, ready to edit again');
      const again = await edit(p);
      t.eq(again.st.layers.filter(l => l.t === 3).length, 1, 'the new thickness is saved');
    }
  },
  {
    name: 'Edit follows a moved and resized drawing, and takes the right one of two copies',
    async run(t) {
      const p = await open(t), wall = await WALL(p);
      await place(p, wall);
      const a = await parts(p);
      await p.evaluate(async () => { (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)).forEach(s => { s.left = 100 + (s.left - 36) / 2; s.top = 200 + (s.top - 36) / 2; s.width /= 2; s.height /= 2; }); });
      const small = await parts(p);
      await select(p, [small[1].id]);
      await answer(p, (await edit(p)).st, '14');
      t.ok(/callouts are 14 pt again/.test(await toast(p)), 'says the text is full size again: ' + await toast(p));
      const b = await parts(p);
      t.ok(near([b[0].w, b[0].h], [small[0].w, small[0].h], 0.1) && near(middle(b[0]), middle(small[0]), 0.1), 'as small as it was made, in its place: ' + JSON.stringify([small[0], b[0]]));

      // To numbers in plan and back, then too many callouts and back
      const again = async o => { const st = (await edit(p)).st; await answer(p, Object.assign({}, st, o), o.pt || '14'); return (await parts(p))[0]; };
      const plan = await again({ view: 'plan', labels: 'numbers' }), back = await again({ view: 'section', labels: 'text' });
      t.ok(plan.h < a[0].h * 0.7 && near([back.w, back.h, ...middle(back)], [b[0].w, b[0].h, ...middle(b[0])], 0.5), 'plan is as small, and section comes back the same: ' + JSON.stringify([plan, back]));
      const many = wall.layers.concat(wall.layers, wall.layers), full = await again({ layers: many, pt: '18' });
      t.ok(full.h > b[0].h * 0.45 && /don't fit the slide/.test(await toast(p)), 'never collapses, and says why: ' + full.h);
      const last = await again({ layers: wall.layers });
      t.ok(near([last.w, last.h, ...middle(last)], [b[0].w, b[0].h, ...middle(b[0])], 0.5), 'back to its size: ' + JSON.stringify(last));

      // A copy beside it: same tags, other place
      await p.evaluate(async () => { const all = await __m.shapesOn(); all.filter(s => /^Assembly/.test(s.name)).forEach((s, i) => all.push(Object.assign({}, s, { id: String(9000 + i), left: s.left + 400 }))); });
      const two = await parts(p);
      const find = o => p.evaluate(o => PowerPoint.run(c => ST._assembly.find(c, Object.assign({ slide: __m.cur, shapes: [], by: [0, 0] }, o))).then(f => f && [f.picture && f.picture.id, f.callouts && f.callouts.id]), o);
      const id = two[0].tag.id, own = [two[0].id, two[1].id], copy = ['9000', '9001'];
      t.eq(await find({ id: 'gone' }), null, 'an assembly that is gone');
      t.eq([await find({ id, by: [400, 0] }), await find({ id, shapes: own, by: [400, 0] }), await find({ id, shapes: ['9001'] })], [copy, own, copy], 'by its place, and by its shapes even when it has moved since');
      await p.evaluate(async () => { (await __m.shapesOn()).filter(s => s.id === '9000').forEach(s => { s.left -= 250; }); });
      t.eq([await find({ id, shapes: ['9000'] }), await find({ id, shapes: own.slice(0, 1) })], [copy, own], 'a copy pulled apart keeps its own callouts');
      await select(p, [two[0].id, '9000']); await edit(p);
      t.eq(await toast(p), 'Select one assembly at a time.', 'two at once');
    }
  },
  {
    name: 'Edit replaces the assembly on its own slide, or keeps the work when it is gone',
    async run(t) {
      const p = await open(t), wall = await WALL(p);
      await place(p, wall);
      const home = await p.evaluate(() => __m.cur), a = await parts(p);
      const dup = await p.evaluate(id => __m.duplicate(id), home);
      await select(p, [a[0].id]);
      const st = (await edit(p)).st;
      await p.evaluate(id => { __m.cur = id; __m.sel = []; }, dup); // another slide is clicked while the builder is open
      await answer(p, thicker(st), '14');
      const saved = id => p.evaluate(async id => { const s = (await __m.shapesOn(id)).filter(x => x.name === 'Assembly drawing')[0]; return JSON.parse(s.tagStore.SLIDETOOLS_ASSEMBLY_0 + (s.tagStore.SLIDETOOLS_ASSEMBLY_1 || '')).st.layers.some(l => l.t === 3); }, id);
      t.eq([await saved(), await saved(dup)], [true, false], 'only the one that was opened changed');

      // Another tool replaces the slide, then the duplicate is clicked
      const b = await parts(p);
      await select(p, [b[0].id]);
      const st2 = (await edit(p)).st;
      await p.evaluate(() => PowerPoint.run(c => ST.rebuild.edit(c, () => ({ count: 1 }))));
      await p.evaluate(id => { __m.cur = id; __m.sel = []; }, dup);
      await answer(p, Object.assign({}, st2, { layers: st2.layers.slice(0, 5) }), '14');
      const layers = id => p.evaluate(async id => { const k = (await __m.shapesOn(id)).filter(x => x.name === 'Assembly drawing')[0].tagStore; let all = ''; for (let i = 0; k['SLIDETOOLS_ASSEMBLY_' + i]; i++) all += k['SLIDETOOLS_ASSEMBLY_' + i]; return JSON.parse(all).st.layers.length; }, id);
      t.eq([await layers(), await layers(dup)], [5, wall.layers.length], 'follows its slide, not the one showing');

      const d = await parts(p);
      await select(p, [d[0].id]);
      const st3 = (await edit(p)).st;
      await p.evaluate(async () => { (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)).forEach(s => s.delete()); });
      const n = await p.evaluate(() => __m.inserted.length);
      await answer(p, st3, '18');
      t.eq(await p.evaluate(() => ST.state.asPt), '18', 'the last assembly keeps its text size');
      t.eq([await p.evaluate(() => __m.inserted.length) - n, /isn't on its slide any more/.test(await toast(p)), await p.evaluate(() => document.getElementById('asPlace').disabled)], [0, true, false], 'nothing placed, still there to place again');
    }
  },
  {
    name: 'Edit works after Undo brought the replaced slide back',
    async run(t) {
      const p = await open(t), wall = await WALL(p);
      await place(p, wall);
      const old = await p.evaluate(() => { window.__old = __m.slides.filter(s => s.id === __m.cur)[0]; return window.__old.id; });
      await place(p, wall);
      await p.evaluate(() => { __m.slides.unshift(window.__old); __m.cur = window.__old.id; });
      const a = await parts(p);
      await select(p, [a[0].id]);
      t.eq([(await edit(p)).pt, await p.evaluate(() => __m.cur)], [14, old], 'opens the one on the slide that came back');
    }
  },
  {
    name: 'Edit warns before typed callout text is lost, and says why a shape cannot be edited',
    async run(t) {
      const p = await open(t), wall = await WALL(p);
      t.eq([await edit(p), /^Select a placed assembly first/.test(await toast(p))], [null, true], 'nothing selected');
      await place(p, wall);
      const a = await parts(p);
      const nudge = d => p.evaluate(async d => { (await __m.shapesOn()).filter(s => s.name === 'Assembly callouts')[0].left += d; }, d);
      await select(p, [a[0].id]); await nudge(60);
      t.eq([await edit(p), await p.locator('.sheet h2').textContent()], [null, 'Callouts were changed'], 'callouts moved off the drawing');
      await p.click('#asChangedCancel'); await nudge(-60);
      t.eq((await edit(p)).pt, 14, 'back in place, it opens without asking');
      // The slide no longer reads as it was placed
      await p.evaluate(async () => { (await __m.shapesOn()).filter(s => s.name === 'Assembly callouts').forEach(({ tagStore: k }) => {
        const T = 'SLIDETOOLS_ASSEMBLY', n = JSON.parse(k[T]).n; let all = '';
        for (let i = 0; i < n; i++) { all += k[T + '_' + i]; k[T + '_' + i] = ''; }
        k[T + '_0'] = JSON.stringify(Object.assign(JSON.parse(all), { text: 'Typed' }));
      }); });
      await select(p, [a[1].id]);
      t.eq([await edit(p), await p.locator('.sheet h2').textContent()], [null, 'Callouts were changed'], 'asks first');
      await p.click('#asChangedCancel');
      t.eq([await p.evaluate(() => window.__handed), await p.locator('.sheet').count()], [null, 0], 'cancel leaves it');
      await edit(p); await p.click('#asChangedGo');
      t.eq(await p.evaluate(() => window.__handed.st.layers.length), wall.layers.length, 'continue opens it');
      // The text changes between opening and placing
      const n = await p.evaluate(() => { const was = ST.rebuild.matchShapes; ST.rebuild.matchShapes = function () { const els = was.apply(this, arguments); els.forEach(el => { const x = el && el.localName === 'grpSp' && el.getElementsByTagNameNS(ST.rebuild.NS_A, 't')[0]; if (x) x.textContent += ' typed'; }); return els; }; return __m.inserted.length; });
      await answer(p, wall, '14');
      t.eq([await p.evaluate(() => __m.inserted.length) - n, /changed on the slide while the builder was open/.test(await toast(p))], [0, true], 'typed text is not replaced');
      await p.evaluate(async () => { (await __m.shapesOn()).forEach(s => Object.keys(s.tagStore).forEach(k => delete s.tagStore[k])); });
      t.eq([await edit(p), /placed before settings were saved/.test(await toast(p))], [null, true], 'one from an earlier version');
    }
  }
];

// Resize as one: the selection scales like one drawing, with its text, and pictures keep their proportions.
// Shapes without text go on the live deck, which throws when a property is read without being loaded.
// Text is scaled in the slide XML, so those run on real slide files (the picture deck, kept as given).
const open = (t, deck, state) => t.open({ deck, before: deck === 'picture' ? 'window.__live = true' : '', panels: { v: 3, open: 'resize', levels: { resize: 3 }, noAutoOpen: true } })
  .then(async p => { await p.evaluate(s => { Object.assign(ST.state, { asOne: true }, s); ST.emit('reset'); ST.changed(); }, state || {}); return p; });
const put = async (p, shapes) => {
  const i = await p.evaluate(shapes => { const s = __m.add(shapes); __m.sel = { slides: [s.id], shapes: s.shapes.map(x => x.id) }; ST.refreshSelection(); return __m.slides.length - 1; }, shapes);
  await p.waitForTimeout(300);
  return i;
};
const type = async (p, id, text, wait) => { await p.fill(id, text); await p.press(id, 'Enter'); await p.waitForTimeout(wait || 300); };
const click = (p, id, wait) => p.click(id).then(() => p.waitForTimeout(wait || 300));
const frames = (p, i) => p.evaluate(i => __m.slides[i].shapes.map(s => [s.left, s.top, s.width, s.height].map(v => Math.round(v * 100) / 100)), i);
const toast = p => p.$eval('#toast', e => e.textContent);
// A slide file holding this shape XML, shown with everything on it selected
const show = async (p, xml) => {
  await p.evaluate(async xml => {
    const R = ST.rebuild, files = await ST.zip.readZip(ST.zip.b64ToBytes(__fx.slide), n => /slides\/slide1\.xml$/.test(n) ? true : 'raw');
    const s = files.filter(f => /slides\/slide1\.xml$/.test(f.name))[0];
    s.bytes = new TextEncoder().encode('<p:sld xmlns:p="' + R.NS_P + '" xmlns:a="' + R.NS_A + '" xmlns:r="' + R.NS_R_DOC + '"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + xml + '</p:spTree></p:cSld></p:sld>');
    const b64 = R.bytesToB64(R.writeZip(files));
    await PowerPoint.run(c => { c.presentation.insertSlidesFromBase64(b64, { targetSlideId: __m.cur }); return c.sync(); });
    __m.inserted = [];
    __m.cur = __m.slides[__m.slides.map(x => x.id).indexOf(__m.cur) + 1].id;
    __m.sel = (await __m.shapesOn()).map(x => x.id);
    ST.refreshSelection();
  }, xml);
  await p.waitForTimeout(300);
};
const shown = p => p.evaluate(async () => (await __m.shapesOn()).map(s => [s.left, s.top, s.width, s.height].map(v => Math.round(v * 100) / 100)));
// Attributes of every element with this name on the slide last written
const written = (p, tag, names) => p.evaluate(async ([tag, names]) => {
  const f = (await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide1\.xml$/.test(n))).filter(f => f.text)[0];
  return Array.from(new DOMParser().parseFromString(f.text, 'application/xml').getElementsByTagName(tag)).map(e => names.map(n => e.getAttribute(n)));
}, [tag, names]);
const E = 12700;
const box = (x, y, w, h) => `<a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
const sp = (id, name, b, body, nv) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${nv || ''}</p:nvPr></p:nvSpPr><p:spPr>${box(...b)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>${body}</p:txBody></p:sp>`;

module.exports = [
  {
    name: 'shapes, a line, a turned label and a picture scale around the reference point',
    async run(t) {
      const mix = [
        { left: 100, top: 100, width: 200, height: 100 },
        { left: 300, top: 150, width: 100, height: 0, type: 'Line' },
        { left: 400, top: 180, width: 100, height: 40, rotation: 90 }, // seen: 430, 150, 40 x 100
        { left: 100, top: 220, width: 80, height: 40, type: 'Image', name: 'Photo', media: [1] }
      ];
      const p = await open(t, 'live');
      let i = await put(p, mix);
      const c = await t.count(p, () => type(p, '#resW', 'w/2'));
      t.eq(await frames(p, i), [[100, 100, 100, 50], [200, 125, 50, 0], [250, 140, 50, 20], [100, 160, 40, 20]], 'half, from the top left of them all');
      t.eq(await toast(p), 'Resized 4 shapes as one.', 'message');
      t.budget('Resize as one without text: slides swapped', c.inserts, 0);
      t.budget('Resize as one without text: syncs, with the selection read again', c.syncs, 5);
      t.eq(await p.inputValue('#resW'), '2.569', 'the width of the whole selection');
      await click(p, '#resize');
      t.eq(await toast(p), 'Already that size.', 'a second click');
      i = await put(p, mix);
      await click(p, '#anchor button:nth-child(9)');
      await type(p, '#resH', '*2');
      t.eq((await frames(p, i))[0], [-270, -60, 400, 200], 'the bottom right corner stays');
      t.eq([await p.inputValue('#resW'), await p.inputValue('#resH')], ['', '4.444'], 'one box at a time');
    }
  },
  {
    name: 'the readout, Use selection, lines without a side, outlines and repeat',
    async run(t) {
      const p = await open(t, 'live');
      const two = [{ left: 72, top: 72, width: 144, height: 72 }, { left: 288, top: 72, width: 72, height: 72 }];
      let i = await put(p, two);
      await p.fill('#resW', 'w/2');
      t.eq(await p.$eval('#calc', e => [e.textContent, e.className]), ['Width: from the selection', 'calc'], 'one shape is not the selection');
      await click(p, '#useSel');
      t.eq([await p.inputValue('#resW'), await p.inputValue('#resH')], ['4', '1'], 'the size of them all');
      await type(p, '#resW', '*0.5');
      i = await put(p, two);
      await p.evaluate(() => { ST.state.asOne = false; });
      await click(p, '#repeatBtn');
      t.eq(await frames(p, i), [[72, 72, 72, 36], [180, 72, 36, 36]], 'repeat is still as one with the switch off');
      await p.evaluate(() => { ST.state.asOne = true; });
      i = await put(p, [{ left: 72, top: 72, width: 0, height: 72, type: 'Line' }]);
      await type(p, '#resW', '2');
      t.eq(await toast(p), 'The selection has no width. Type a height instead.', 'an upright line');
      await type(p, '#resH', '2');
      t.eq(await frames(p, i), [[72, 72, 0, 144]], 'and its height');
      await p.evaluate(() => { ST.state.edgeOutline = true; });
      const line = { weight: 8, color: '#000000' };
      i = await put(p, [{ left: 76, top: 76, width: 92, height: 64, line }, { left: 220, top: 76, width: 64, height: 64, line }]);
      await type(p, '#resW', '108pt');
      t.eq(await frames(p, i), [[76, 76, 42, 28], [148, 76, 28, 28]], 'the outside of the outlines is 108 pt wide');
      // An outlined picture placeholder, known as a picture by what it holds
      await p.evaluate(() => { ST.crop.pictureFlags = (c, items) => Promise.resolve(items.map(() => true)); });
      i = await put(p, [{ left: 76, top: 76, width: 200, height: 50, type: 'Placeholder', line }]);
      await type(p, '#resW', 'w/2');
      t.eq((await frames(p, i))[0].slice(2), [100, 25], 'a picture keeps 4:1');
    }
  },
  {
    name: 'text scales with its shape, whatever its size comes from',
    async run(t) {
      const p = await open(t, 'picture');
      await show(p,
        sp(2, 'Mixed', [100, 100, 200, 100], '<a:bodyPr lIns="0" tIns="25400"/><a:lstStyle/><a:p><a:pPr marL="25400" indent="-25400"><a:lnSpc><a:spcPts val="2400"/></a:lnSpc></a:pPr><a:r><a:rPr sz="2000"/><a:t>Big</a:t></a:r><a:r><a:rPr sz="1400"/><a:t>small</a:t></a:r></a:p>') +
        sp(3, 'Plain', [300, 200, 200, 100], '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>From the deck</a:t></a:r></a:p>') +
        sp(4, 'Own list', [300, 300, 200, 100], '<a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="3000"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>Thirty</a:t></a:r></a:p>') +
        sp(5, 'Title 1', [100, 420, 200, 40], '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p>', '<p:ph type="title"/>') +
        sp(6, 'Body', [100, 480, 200, 40], '<a:bodyPr/><a:lstStyle><a:lvl1pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:lvl1pPr></a:lstStyle><a:p><a:pPr><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr><a:fld id="{00000000-0000-4000-8000-000000000000}" type="slidenum"><a:t>1</a:t></a:fld></a:p>', '<p:ph type="body" idx="99"/>'));
      const master = await p.evaluate(async () => {
        const f = await ST.zip.readZip(ST.zip.b64ToBytes(__fx.slide), n => /slideMaster1\.xml$/.test(n));
        return +new DOMParser().parseFromString(f.filter(x => x.text)[0].text, 'application/xml').getElementsByTagName('p:titleStyle')[0].getElementsByTagName('a:defRPr')[0].getAttribute('sz');
      });
      const c = await t.count(p, () => type(p, '#resW', 'w/2', 700));
      t.eq(await shown(p), [[100, 100, 100, 50], [200, 150, 100, 50], [200, 200, 100, 50], [100, 260, 100, 20], [100, 290, 100, 20]], 'the frames');
      t.eq((await written(p, 'a:rPr', ['sz'])).map(r => +r[0]).slice(0, 5), [1000, 700, 900, 1500, master / 2], 'the sizes');
      t.eq(await written(p, 'a:bodyPr', ['lIns', 'tIns', 'rIns', 'bIns']), [['0', '12700', '45720', '22860']].concat(Array(4).fill(['45720', '22860', '45720', '22860'])), 'the margins');
      t.eq([(await written(p, 'a:pPr', ['marL', 'indent'])).filter(a => a[0]), (await written(p, 'a:spcPts', ['val'])).slice(-3), await written(p, 'a:defRPr', ['sz'])], [[['12700', '-12700'], ['171450', '-171450']], [['500'], ['500'], ['300']], [['1500']]], 'indents, line spacing and the list style');
      t.eq(await toast(p), 'Resized 5 shapes as one. The smallest text is now 7 pt.', 'message');
      t.budget('Resize as one with text: slides swapped', c.inserts, 1);
      t.eq(await p.evaluate(() => __m.sel.length), 5, 'still selected');
      await type(p, '#resW', '3pt', 700);
      t.eq([await toast(p), (await shown(p))[0]], ['That size makes text smaller than 1 pt, so nothing was changed.', [100, 100, 100, 50]], 'too small to come back from');
    }
  },
  {
    name: 'two of three copies with one name stay selected, and both boxes filled leave no old height',
    async run(t) {
      const p = await open(t, 'picture'), label = (id, y) => sp(id, 'Label', [100, y, 200, 40], '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>Same</a:t></a:r></a:p>');
      await show(p, label(2, 100) + label(3, 200) + label(4, 300));
      const pick = ids => p.evaluate(ids => { __m.sel = ids; ST.refreshSelection(); }, ids).then(() => p.waitForTimeout(300));
      await pick(['2', '4']);
      await p.fill('#resW', '100pt');
      await p.evaluate(() => { ST.state.resH = document.getElementById('resH').value = '9'; });
      await click(p, '#resize', 700);
      t.eq([await shown(p), await p.evaluate(() => __m.sel), await p.inputValue('#resH')], [[[100, 100, 100, 20], [100, 200, 200, 40], [100, 200, 100, 20]], ['2', '4'], ''], 'the outer two');
      await type(p, '#resW', '110pt', 700);
      t.ok(/smallest text is now 5.5 pt/.test(await toast(p)), 'small text is named when it grows too: ' + await toast(p));
    }
  },
  {
    name: 'a table scales with its cells, and Cancel changes nothing',
    async run(t) {
      const p = await open(t, 'picture');
      await show(p, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * E}" cy="${40 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${200 * E}"/></a:tblGrid><a:tr h="${40 * E}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1600"/><a:t>Cell</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`);
      await p.evaluate(() => ST.resetSwapConfirm());
      await type(p, '#resW', 'w/2'); await click(p, '#swapCancel');
      t.eq([await shown(p), await p.evaluate(() => __m.inserted.length)], [[[0, 0, 200, 40]], 0], 'cancelled');
      await p.press('#resW', 'Enter'); await p.waitForTimeout(300); await click(p, '#swapGo', 700);
      t.eq(await shown(p), [[0, 0, 100, 20]], 'the frame');
      t.eq([await written(p, 'a:gridCol', ['w']), await written(p, 'a:tr', ['h']), await written(p, 'a:rPr', ['sz']), await written(p, 'a:tcPr', ['marL', 'marT'])], [[[String(100 * E)]], [[String(20 * E)]], [['800']], [['45720', '22860']]], 'columns, rows, text and margins');
    }
  },
  {
    name: 'an assembly with its callouts shrinks to half and can still be edited',
    async run(t) {
      const p = await open(t, 'picture');
      await p.evaluate(async () => { const L = ST.assemblyLib, S = L.settle({ kind: 'ext', cit: '2' }); ST._assembly.place({ type: L.typeOf(S), view: 'section', labels: 'text', units: 'both', side: 'right', sel: -1, layers: L.build(S) }); });
      await p.waitForTimeout(900);
      const pick = () => p.evaluate(async () => { const a = (await __m.shapesOn()).filter(s => /^Assembly/.test(s.name)); __m.sel = a.map(s => s.id); ST.refreshSelection(); return a.map(s => [s.left, s.top, s.width, s.height]); });
      const a = await pick(), sizes = await written(p, 'a:rPr', ['sz']), lead = await written(p, 'a:spcPts', ['val']);
      await type(p, '#resW', 'w/2', 900);
      const b = await pick(), l = Math.min(a[0][0], a[1][0]), top = Math.min(a[0][1], a[1][1]);
      t.ok(b.every((f, i) => f.every((v, j) => Math.abs(v - (j === 0 ? l + (a[i][0] - l) / 2 : j === 1 ? top + (a[i][1] - top) / 2 : a[i][j] / 2)) < 0.01)), 'drawing and callouts keep their places: ' + JSON.stringify([a, b]));
      const half = (x, y) => x.length && x.length === y.length && x.every((v, i) => Math.abs(v[0] / 2 - y[i][0]) <= 1);
      t.ok(half(sizes, await written(p, 'a:rPr', ['sz'])) && half(lead, await written(p, 'a:spcPts', ['val'])), 'text and line spacing are half');
      const found = await p.evaluate(() => PowerPoint.run(async c => { const s = (await __m.shapesOn()).filter(x => /^Assembly/.test(x.name)); return ST._assembly.find(c, { id: JSON.parse(s[0].tagStore.SLIDETOOLS_ASSEMBLY).id, slide: __m.cur, shapes: s.map(x => x.id), by: [0, 0] }); }).then(f => [f.size, f.apart]));
      t.ok(Math.abs(found[0] - 0.5) < 0.001 && !found[1], 'Edit selected assembly sees half the size, and the parts together: ' + found);
    }
  }
];

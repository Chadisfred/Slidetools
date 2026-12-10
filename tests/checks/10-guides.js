// Snap to guides: presentation guides are read from only the slices of the file that hold
// them, saved with the presentation, and not read again after the panel is reopened.

// Builds a mock deck file in the page: presentation guides in viewProps.xml (180 pt across,
// 360 pt down), a layout guide at 720 pt, and 9 MB of pictures so the file has 10 slices.
const MAKE_FILE = () => {
  const enc = s => new TextEncoder().encode(s);
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const media = new Uint8Array(9 * 1048576);
  for (let i = 0; i < media.length; i += 4096) media[i] = i % 251;
  const files = [
    ['ppt/viewProps.xml', '<p:viewPr ' + P + '><p:slideViewPr><p:cSldViewPr><p:guideLst><p:guide orient="horz" pos="1440"/><p:guide pos="2880"/></p:guideLst></p:cSldViewPr></p:slideViewPr></p:viewPr>'],
    ['ppt/presentation.xml', '<p:presentation ' + P + ' xmlns:r="' + REL + '"><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst></p:presentation>'],
    ['ppt/_rels/presentation.xml.rels', '<Relationships><Relationship Id="rId2" Type="' + REL + '/slide" Target="slides/slide1.xml"/><Relationship Id="rId3" Type="' + REL + '/slide" Target="slides/slide2.xml"/></Relationships>'],
    ['ppt/media/image1.png', media],
    ['ppt/slides/slide1.xml', '<p:sld ' + P + '/>'],
    ['ppt/slides/slide2.xml', '<p:sld ' + P + '/>'],
    ['ppt/slides/_rels/slide1.xml.rels', '<Relationships><Relationship Id="rId1" Type="' + REL + '/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'],
    ['ppt/slides/_rels/slide2.xml.rels', '<Relationships><Relationship Id="rId1" Type="' + REL + '/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'],
    ['ppt/slideLayouts/slideLayout1.xml', '<p:sldLayout ' + P + ' xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"><p15:sldGuideLst><p15:guide id="1" pos="5760"/></p15:sldGuideLst></p:sldLayout>'],
    ['ppt/slideLayouts/_rels/slideLayout1.xml.rels', '<Relationships><Relationship Id="rId1" Type="' + REL + '/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>'],
    ['ppt/slideMasters/slideMaster1.xml', '<p:sldMaster ' + P + '/>']
  ];
  window.__file = ST.rebuild.writeZip(files.map(([name, d]) => ({ name, bytes: typeof d === 'string' ? enc(d) : d })));
  return Math.ceil(window.__file.length / 1048576);
};
const setUp = (from) => {
  ST.state.arrSnap = 'guides'; ST.state.arrGuideFrom = from; ST.emit('reset');
  __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null };
  const s = __m.byId('100'); s.left = 170; s.top = 350; s.width = 50; s.height = 20;
  document.getElementById('toast').textContent = '';
};
const snap = async (p) => {
  await p.evaluate(() => document.getElementById('arrSnap').click());
  await p.waitForFunction(() => /Snapped|No guides|can't/.test(document.getElementById('toast').textContent), null, { timeout: 5000 });
  return p.evaluate(() => ({ toast: document.getElementById('toast').textContent, left: __m.byId('100').left, top: __m.byId('100').top }));
};

module.exports = [
  {
    name: 'presentation guides come from a few slices and are saved with the presentation',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      const slices = await p.evaluate(MAKE_FILE);
      t.ok(slices >= 10, 'mock file has ' + slices + ' slices');
      await p.evaluate(setUp, 'pres');
      let r;
      const c = await t.count(p, async () => { r = await snap(p); });
      t.eq(r, { toast: 'Snapped 1 shape to the guides.', left: 360, top: 180 });
      t.budget('first snap to presentation guides: slices read', c.slices || 0, 2);
      t.budget('first snap to presentation guides: slide exports', c.exports, 0);
      const saved = await p.evaluate(() => JSON.parse(__m.presTags.SLIDETOOLS_GUIDES_0));
      t.eq([saved.v, saved.h], [[360], [180]], 'guides saved in the presentation');
      t.ok(/saved with the presentation/.test(await p.evaluate(() => document.getElementById('arrGuideInfo').textContent)), 'report says the guides are saved');

      // Another slide: nothing read again
      await p.evaluate(() => { __m.selSlide = 's2'; });
      const c2 = await t.count(p, () => snap(p));
      t.budget('snap on another slide: file reads', c2.fileOpens || 0, 0);

      // Reopened panel: the saved guides are used without reading the file
      const tags = await p.evaluate(() => JSON.stringify(__m.presTags));
      const q = await t.open({ before: 'window.__tags = ' + tags + '; localStorage.setItem("slideToolsSettings", JSON.stringify({ arrSnap: "guides" }));', panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      await q.evaluate(MAKE_FILE);
      await q.evaluate(setUp, 'pres');
      let r2;
      const c3 = await t.count(q, async () => { r2 = await snap(q); });
      t.eq([r2.left, r2.top], [360, 180], 'snapped to the saved guides');
      t.budget('snap after reopening the panel: file reads', c3.fileOpens || 0, 0);

      // Read again reads the file and saves what it finds
      await q.evaluate(() => { window.__file = null; });
      await q.evaluate(MAKE_FILE);
      const c4 = await t.count(q, () => q.evaluate(() => document.querySelector('[data-snap=read]').click()), 1500);
      t.eq(c4.fileOpens, 1, 'Read again reads the file');
    }
  },
  {
    name: 'Both adds the layout guides from the same read',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      await p.evaluate(MAKE_FILE);
      await p.evaluate(setUp, 'both');
      const c = await t.count(p, () => snap(p));
      t.budget('first snap to both kinds: slide exports', c.exports, 0);
      const info = await p.evaluate(() => document.getElementById('arrGuideInfo').textContent);
      t.ok(/presentation guides and slide layout/.test(info), 'report names both sources: ' + info);
    }
  },
  {
    name: 'a host that hands slices over only in order still finds the guides',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      const slices = await p.evaluate(MAKE_FILE);
      await p.evaluate(() => { window.__inOrder = true; });
      await p.evaluate(setUp, 'pres');
      let r;
      const c = await t.count(p, async () => { r = await snap(p); });
      t.eq([r.left, r.top], [360, 180], 'snapped to the presentation guides');
      t.eq(c.fileOpens, 2, 'tried the slices, then read the whole file');
      t.ok((c.slices || 0) <= slices + 1, 'whole file read once');
    }
  },
  {
    name: 'saved guides of both kinds show on reopening and need no read',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      await p.evaluate(MAKE_FILE);
      await p.evaluate(setUp, 'both');
      await snap(p);
      const tags = await p.evaluate(() => JSON.stringify(__m.presTags));
      const saved = await p.evaluate(() => JSON.parse(__m.presTags.SLIDETOOLS_GUIDES_0));
      t.ok(saved.tpl && Object.keys(saved.tpl).length === 1, 'template guides saved too');
      // Reopened panel: the report shows the saved guides before any snap
      const q = await t.open({ before: 'window.__tags = ' + tags + '; localStorage.setItem("slideToolsSettings", JSON.stringify({ arrSnap: "guides" }));', panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      await q.waitForFunction(() => /presentation guides and slide layout/.test(document.getElementById('arrGuideInfo').textContent), null, { timeout: 3000 }).catch(() => {});
      const info = await q.evaluate(() => document.getElementById('arrGuideInfo').textContent);
      t.ok(/presentation guides and slide layout/.test(info) && /saved with the presentation/.test(info), 'report on reopening: ' + info);
      await q.evaluate(MAKE_FILE);
      await q.evaluate(setUp, 'both');
      let r;
      const c = await t.count(q, async () => { r = await snap(q); });
      t.eq([r.left, r.top], [360, 180], 'snapped to the saved guides');
      t.budget('snap to both kinds after reopening: file reads', c.fileOpens || 0, 0);
      t.budget('snap to both kinds after reopening: slide exports', c.exports, 0);
    }
  },
  {
    name: 'an older save with only presentation guides still loads',
    async run(t) {
      const old = { SLIDETOOLS_GUIDES_N: '1', SLIDETOOLS_GUIDES_0: JSON.stringify({ v: [360], h: [180], at: 1 }) };
      const q = await t.open({ before: 'window.__tags = ' + JSON.stringify(old) + '; localStorage.setItem("slideToolsSettings", JSON.stringify({ arrSnap: "guides" }));', panels: { v: 2, open: 'layout', noAutoOpen: true, levels: { layout: 3 } } });
      await q.waitForTimeout(400);
      const info = await q.evaluate(() => document.getElementById('arrGuideInfo').textContent);
      t.ok(/1 vertical guide/.test(info) && /next time you snap/.test(info), 'report shows the saved ones and says the rest come later: ' + info);
      await q.evaluate(MAKE_FILE);
      await q.evaluate(setUp, 'both');
      await snap(q);
      const saved = await q.evaluate(() => JSON.parse(__m.presTags.SLIDETOOLS_GUIDES_0));
      t.ok(saved.tpl && saved.v.length === 1, 'template guides added to the save');
    }
  },
  {
    name: 'Grid, Position and Size show the same guide report',
    async run(t) {
      const p = await t.open({ panels: { stacked: true, v: 2, levels: { layout: 3, arrange: 3, resize: 3 } } });
      await p.evaluate(MAKE_FILE);
      await p.evaluate(setUp, 'pres');
      await snap(p);
      const infos = await p.evaluate(() => [...document.querySelectorAll('[data-snap=info]')].map(e => e.textContent));
      t.ok(infos.length === 3 && infos.every(x => x === infos[0]) && /saved with the presentation/.test(infos[0]), 'all three reports match: ' + infos.length);
      await p.click('section.tool[data-tool=resize] [data-snap=from] [data-v=both]'); await p.waitForTimeout(300);
      const marks = await p.evaluate(() => [...document.querySelectorAll('[data-snap=from] [data-v=both]')].map(b => b.classList.contains('on') || b.getAttribute('aria-pressed') === 'true' || b.getAttribute('aria-checked') === 'true'));
      t.ok(marks.length === 3 && marks.every(Boolean), 'Guides from follows in every copy: ' + marks);
    }
  }
];

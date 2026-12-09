// Charts: chart parts come through a slide rebuild intact, with their data workbook untouched.
// The mock slide has a combo chart (bars with a line on a second axis) and a stacked bar chart.
const CHARTS = "window.__fixture = window.__fx.charts;";

module.exports = [
  {
    name: 'a rebuild keeps chart parts, data and links',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS });
      let r;
      const c = await t.count(p, async () => {
        r = await p.evaluate(async () => {
          var R = ST.rebuild, all = () => true, found = [];
          var orig = await ST.zip.readZip(ST.zip.b64ToBytes(window.__fixture), all);
          await PowerPoint.run(ctx => R.edit(ctx, (doc, extra) => {
            ST.chartCore.chartsIn(doc, extra).forEach(ch => { var d = extra.part(ch.part); found.push({ name: ch.name, part: ch.part, data: ch.data, groups: ST.chartCore.describe(d) }); });
            return { count: found.length };
          }));
          var back = await ST.zip.readZip(ST.zip.b64ToBytes(window.__m.inserted[0].b64), all);
          var bin = orig.filter(f => !/\.(xml|rels)$/i.test(f.name));
          var same = (a, b) => a.length === b.length && a.every((v, i) => v === b[i]);
          return {
            found,
            parts: back.map(f => f.name).sort().join() === orig.map(f => f.name).sort().join(),
            workbooks: bin.filter(f => /embeddings/.test(f.name)).length,
            dataSame: bin.every(m => { var f = back.filter(x => x.name === m.name)[0]; return f && same(f.bytes, m.bytes); }),
            chartXml: back.filter(f => /charts\/chart\d+\.xml$/.test(f.name)).every(f => /<c:chartSpace[^>]*xmlns:c=/.test(f.text) && f.text.indexOf('c:plotArea') > 0)
          };
        });
      });
      t.eq(r.found, [
        { name: 'Chart 1', part: 'ppt/charts/chart1.xml', data: true, groups: [{ type: 'bar', series: ['Revenue'] }, { type: 'line', series: ['Growth'] }] },
        { name: 'Chart 2', part: 'ppt/charts/chart2.xml', data: true, groups: [{ type: 'bar', series: ['Buildings', 'Equipment', 'Software'] }] }
      ], 'charts found');
      t.eq([r.parts, r.workbooks, r.dataSame, r.chartXml], [true, 2, true, true], 'parts, workbooks and chart XML kept');
      t.budget('chart rebuild: slide exports', c.exports, 1);
      t.budget('chart rebuild: inserts', c.inserts, 1);
    }
  },
  {
    name: 'Test charts on this slide reports each chart and changes nothing without charts',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS });
      await p.evaluate(() => ST.chartCore.testRebuild());
      await p.waitForFunction(() => /Chart test/.test(document.body.textContent), null, { timeout: 5000 });
      const text = await p.evaluate(() => document.body.innerText);
      t.ok(/Chart 1: bar with 1 series and line with 1 series, data inside the file/.test(text), 'report lists chart 1');
      t.ok(/Chart 2: bar with 3 series/.test(text), 'report lists chart 2');
      const q = await t.open({ deck: 'picture' });
      const c = await t.count(q, () => q.evaluate(() => ST.chartCore.testRebuild()), 1500);
      t.eq(c.inserts, 0, 'a slide without charts is left alone');
      t.ok(/No chart on this slide/.test(await q.evaluate(() => document.getElementById('toast').textContent)), 'says there is no chart');
    }
  }
];

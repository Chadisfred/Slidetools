// Charts: chart parts come through a slide rebuild intact, with their data workbook untouched.
// The mock slide has a combo chart (bars with a line on a second axis) and a stacked bar chart.
const CHARTS = "window.__fixture = window.__fx.charts;";

// Formats the mock charts in one rebuild and returns what a check needs from the result:
// a summary of each chart part, and whether every element is in schema order.
async function formatCharts(p, jobs) {
  return p.evaluate(async (jobs) => {
    var C = ST.chartCore, R = ST.rebuild, out = [];
    await PowerPoint.run(ctx => R.edit(ctx, (doc, extra) => {
      C.chartsIn(doc, extra).forEach((ch, i) => { if (jobs[i]) out[i] = C.format(extra.part(ch.part), jobs[i].style, jobs[i].roles, jobs[i].highlight); });
      return { count: 1 };
    }));
    var back = await ST.zip.readZip(ST.zip.b64ToBytes(window.__m.inserted[0].b64), n => /charts\/chart\d\.xml$/.test(n));
    var NS = C.NS_C, KIND = { ser: el => el.parentNode.localName === 'barChart' ? 'barSer' : 'lineSer' };
    var bad = [];
    function check(el) {
      var kind = KIND[el.localName] ? KIND[el.localName](el) : el.localName;
      if (C.ORDER[kind]) {
        var names = C.ORDER[kind], last = -1;
        Array.from(el.children).forEach(k => {
          var n = k.localName === 'crossesAt' ? 'crosses' : /Chart$/.test(k.localName) && kind === 'plotArea' ? 'GROUP' : /Ax$/.test(k.localName) && kind === 'plotArea' ? 'AXIS' : k.localName;
          var r = names.indexOf(n); if (r < 0) r = names.length;
          if (r < last) bad.push(kind + ' has ' + k.localName + ' out of order'); last = r;
        });
      }
      Array.from(el.children).forEach(check);
    }
    var charts = back.sort((a, b) => a.name < b.name ? -1 : 1).map(f => {
      var d = new DOMParser().parseFromString(f.text, 'application/xml'), q = (el, n) => Array.from(el.getElementsByTagNameNS(NS, n));
      check(d.documentElement);
      var colour = el => { var c = el && el.querySelector('schemeClr, srgbClr'); if (!c) return null; var m = c.querySelector('lumMod'), o = c.querySelector('lumOff'); return c.getAttribute('val') + (m ? '/' + m.getAttribute('val') / 1000 : '') + (o ? '/' + o.getAttribute('val') / 1000 : ''); };
      var plot = q(d, 'plotArea')[0];
      return {
        groups: Array.from(plot.children).filter(e => /Chart$/.test(e.localName)).map(g => ({
          type: g.localName, axes: q(g, 'axId').filter(a => a.parentNode === g).map(a => a.getAttribute('val')).join(),
          gap: (q(g, 'gapWidth')[0] || { getAttribute: () => null }).getAttribute('val'), overlap: (q(g, 'overlap')[0] || { getAttribute: () => null }).getAttribute('val'),
          series: q(g, 'ser').map(s => {
            var sp = Array.from(s.children).filter(e => e.localName === 'spPr')[0], ln = sp && sp.querySelector('ln');
            return { name: s.querySelector('tx v').textContent, fill: colour(sp && Array.from(sp.children).filter(e => e.localName === 'solidFill')[0]), line: ln ? colour(ln) : null, lineW: ln && ln.getAttribute('w'),
              points: q(s, 'dPt').map(pt => pt.querySelector('idx').getAttribute('val') + ':' + colour(pt.querySelector('spPr solidFill'))), marker: (s.querySelector('marker symbol') || { getAttribute: () => null }).getAttribute('val'),
              labels: (s.querySelector('dLbls dLblPos') || { getAttribute: () => null }).getAttribute('val') };
          })
        })),
        axes: Array.from(plot.children).filter(e => /Ax$/.test(e.localName)).map(a => {
          var kid = n => Array.from(a.children).filter(e => e.localName === n)[0], at = n => kid(n) ? kid(n).getAttribute('val') : null;
          var grid = kid('majorGridlines'), sp = kid('spPr'), tx = kid('txPr');
          return [a.localName, at('axId'), 'delete=' + at('delete'), 'pos=' + at('axPos'), 'fmt=' + (kid('numFmt') ? kid('numFmt').getAttribute('formatCode') : ''), 'ticks=' + at('majorTickMark'), 'lbl=' + at('tickLblPos'),
            'grid=' + (grid ? (grid.querySelector('prstDash') || { getAttribute: () => 'solid' }).getAttribute('val') + ' ' + colour(grid) : 'none'),
            'line=' + (sp && sp.querySelector('ln solidFill') ? colour(sp.querySelector('ln')) : 'none'), 'bold=' + (tx ? tx.querySelector('defRPr').getAttribute('b') : '')].join(' ');
        }),
        title: q(d, 'autoTitleDeleted')[0].getAttribute('val') + (q(d, 'title').length ? ' with title' : ''),
        legend: q(d, 'legendPos').length ? q(d, 'legendPos')[0].getAttribute('val') : 'none',
        font: d.querySelector('chartSpace > txPr latin') ? d.querySelector('chartSpace > txPr latin').getAttribute('typeface') : null
      };
    });
    return { results: out, charts, bad };
  }, jobs);
}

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
  },
  {
    name: 'formatting gives the house style: muted bars, the last year highlighted, a dark line on a second axis',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS });
      let r;
      const c = await t.count(p, async () => { r = await formatCharts(p, [{ highlight: { mode: 'last' } }, { highlight: { mode: 'last' } }]); });
      t.eq(r.bad, [], 'elements in schema order');
      t.eq(r.results.map(x => x.ok), [true, true], 'both charts formatted');
      t.snapshot('chart-format-house', r.charts);
      var combo = r.charts[0], bars = combo.groups[0].series[0], line = combo.groups[1].series[0];
      t.eq([bars.fill, bars.points], ['bg1/85', ['4:accent1']], 'muted bars with the last year in the accent');
      t.eq([line.line, line.lineW, line.marker], ['accent1/50', '28575', 'none'], 'dark 2.25 pt line without markers');
      t.eq(r.charts[1].groups[0].series.map(s => [s.fill, s.line]), [['accent1', 'bg1'], ['accent2', 'bg1'], ['accent3', 'bg1']], 'stacked segments in accent order with white edges');
      t.eq(r.charts[1].groups[0].overlap, '100', 'stacked bars overlap fully');
      t.budget('format two charts: slide exports', c.exports, 1);
      t.budget('format two charts: inserts', c.inserts, 1);
    }
  },
  {
    name: 'series roles move a series between bars and lines and add or drop the second axis',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS });
      const flat = await formatCharts(p, [{ roles: [{ type: 'bar', axis: 1, emphasis: 'auto' }, { type: 'bar', axis: 1, emphasis: 'auto' }], highlight: { mode: 'none' } },
        { roles: [{ type: 'bar', axis: 1, emphasis: 'muted' }, { type: 'bar', axis: 1, emphasis: 'muted' }, { type: 'line', axis: 2, emphasis: 'dark' }], style: { labels: 'end', legend: 'top', numFmt2: '0.0' } }]);
      t.eq(flat.bad, [], 'elements in schema order');
      var a = flat.charts[0], b = flat.charts[1];
      t.eq(a.groups.map(g => [g.type, g.series.map(s => s.name)]), [['barChart', ['Revenue', 'Growth']]], 'growth moved into the bars');
      t.eq(a.axes.length, 2, 'unused second axis removed');
      t.eq(b.groups.map(g => [g.type, g.series.map(s => s.name)]), [['barChart', ['Buildings', 'Equipment']], ['lineChart', ['Software']]], 'software moved to a line');
      t.eq(b.axes.length, 4, 'second axis added');
      t.ok(/fmt=0\.0/.test(b.axes[3]) && /pos=r/.test(b.axes[3]) && /grid=none/.test(b.axes[3]), 'second value axis on the right, its own format, no gridlines: ' + b.axes[3]);
      t.ok(/delete=1/.test(b.axes[2]), 'second category axis hidden');
      t.eq(b.groups[1].axes, b.axes.slice(2).map(x => x.split(' ')[1]).join(), 'line group uses the second axes');
      t.eq([b.groups[0].series[0].labels, b.groups[1].series[0].labels, b.legend], ['ctr', 't', 't'], 'labels and legend from the style');
      t.snapshot('chart-format-roles', flat.charts);
    }
  },
  {
    name: 'Charts panel: reads the selected chart once, formats it in one rebuild and saves its roles',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS, panels: { v: 2, open: 'charts', noAutoOpen: true } });
      const select = id => p.evaluate(id => { __m.sel = id ? [id] : []; ST.refreshSelection(); }, id);
      let c = await t.count(p, () => select(null));
      t.budget('Charts open, nothing selected: slide exports', c.exports, 0);
      c = await t.count(p, () => select('chart1'), 900);
      t.budget('select a chart: slide exports', c.exports, 1);
      const shown = await p.evaluate(() => ({ status: document.getElementById('chStatus').innerText.replace(/\s+/g, ' '),
        rows: [...document.querySelectorAll('#chSeries .chart-series')].map(r => [r.querySelector('.chart-series-name').textContent].concat([...r.querySelectorAll('select')].map(s => s.value))),
        highlight: [...document.getElementById('chHighlight').options].map(o => o.text) }));
      t.ok(/Chart 1 2 series, 5 categories/.test(shown.status), 'status: ' + shown.status);
      t.eq(shown.rows, [['Revenue', 'bar', 'highlight', '1'], ['Growth', 'line', 'dark', '2']], 'series roles');
      t.eq(shown.highlight, ['Last category', 'None', '2021', '2022', '2023', '2024', '2025'], 'highlight choices');
      c = await t.count(p, async () => { await select(null); await p.waitForTimeout(300); await select('chart1'); }, 900);
      t.budget('select the same chart again: slide exports', c.exports, 0);
      await p.selectOption('#chHighlight', 'cat2');
      c = await t.count(p, async () => { await p.click('#chList .style-apply'); await p.waitForFunction(() => /Formatted Chart 1/.test(document.getElementById('toast').textContent), null, { timeout: 5000 }); });
      t.budget('format a chart: slide exports', c.exports, 1);
      t.budget('format a chart: inserts', c.inserts, 1);
      const after = await p.evaluate(async () => {
        var f = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[0].b64), n => /chart1\.xml$/.test(n));
        var d = new DOMParser().parseFromString(f[0].text, 'application/xml');
        return { tag: JSON.parse(__m.chartTags.SLIDETOOLS_CHART), point: d.querySelector('dPt idx').getAttribute('val') };
      });
      t.eq(after.tag, { s: 1, h: { mode: 'cat', cat: 2 }, t: '', u: '', r: [{ t: 'bar', a: 1, e: 'highlight' }, { t: 'line', a: 2, e: 'dark' }] }, 'roles saved on the chart');
      t.eq(after.point, '2', 'the chosen category is highlighted');
    }
  },
  {
    name: 'Charts closed: selecting a chart reads nothing, and the selection opens Charts when following',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS });
      const c = await t.count(p, () => p.evaluate(() => { __m.sel = ['chart1']; ST.refreshSelection(); }), 900);
      t.budget('Charts closed, chart selected: slide exports', c.exports, 0);
      t.eq(await p.evaluate(() => ST.selection.kind), 'chart', 'selection kind');
      const q = await t.open({ deck: 'picture', before: CHARTS, panels: { v: 2, open: 'layout' } });
      await q.evaluate(() => { __m.sel = ['chart1']; ST.refreshSelection(); });
      await q.waitForTimeout(900);
      t.ok(await q.evaluate(() => !!document.querySelector('section.tool[data-tool=charts]:not([hidden]) #chStatus')), 'Charts opened for the chart');
    }
  },
  {
    name: 'Charts adds a title, unit line and side legend, and replaces them when formatting again',
    async run(t) {
      const p = await t.open({ deck: 'picture', before: CHARTS, panels: { v: 2, open: 'charts', noAutoOpen: true } });
      await p.evaluate(() => { __m.sel = ['chart1']; ST.refreshSelection(); });
      await p.waitForFunction(() => document.querySelectorAll('#chSeries .chart-series').length === 2, null, { timeout: 5000 });
      await p.fill('#chTitle', 'Investments'); await p.fill('#chUnit', '(MEUR)');
      const apply = async () => {
        const n = await p.evaluate(() => __m.inserted.length);
        await p.click('#chList .style-apply');
        await p.waitForFunction(n => __m.inserted.length > n && !ST.rebuild.isBusy(), n, { timeout: 5000 });
        await p.waitForTimeout(200);
      };
      // Every shape the format added, and the plot area's layout
      const read = () => p.evaluate(async () => {
        var b64 = __m.inserted[__m.inserted.length - 1].b64, R = ST.rebuild;
        var files = await ST.zip.readZip(ST.zip.b64ToBytes(b64), n => /slides\/slide\d+\.xml$|chart1\.xml$/.test(n));
        var slide = new DOMParser().parseFromString(files.filter(f => /slide/.test(f.name))[0].text, 'application/xml');
        var chart = new DOMParser().parseFromString(files.filter(f => /chart1/.test(f.name))[0].text, 'application/xml');
        var colour = el => { var c = el && el.querySelector('schemeClr, srgbClr'); if (!c) return null; var m = c.querySelector('lumMod'); return c.getAttribute('val') + (m ? '/' + m.getAttribute('val') / 1000 : ''); };
        var round = b => b && [b.left, b.top, b.width, b.height].map(v => Math.round(v));
        var groups = Array.from(slide.getElementsByTagNameNS(R.NS_P, 'grpSp')).filter(g => / (title|legend)$/.test(R.cNvPr(g).getAttribute('name')));
        var ml = chart.querySelector('plotArea > layout manualLayout');
        return {
          groups: groups.map(g => ({ name: R.cNvPr(g).getAttribute('name'), box: round(R.readBox(g)),
            shapes: Array.from(g.getElementsByTagNameNS(R.NS_P, 'sp')).map(sp => {
              var r = sp.querySelector('rPr'), fill = sp.querySelector('spPr > solidFill');
              return !fill ? ['text', sp.querySelector('t').textContent, r.getAttribute('sz'), r.getAttribute('b'), colour(r), sp.querySelector('latin').getAttribute('typeface')]
                       : ['key', colour(fill), round(R.readBox(sp))];
            }) })),
          plot: ml ? ['x', 'y', 'w', 'h'].map(k => +ml.querySelector(k).getAttribute('val')) : null,
          builtInLegend: !!chart.querySelector('chart > legend'),
          size: chart.querySelector('chartSpace > txPr defRPr').getAttribute('sz')
        };
      });
      let c = await t.count(p, apply);
      t.budget('format with title and legend: slide exports', c.exports, 1);
      t.budget('format with title and legend: inserts', c.inserts, 1);
      const first = await read();
      t.snapshot('chart-overlay', first);
      t.eq(first.groups.map(g => g.name), ['Chart 1 title', 'Chart 1 legend'], 'title and legend added');
      t.eq(first.groups[0].shapes.map(s => s.slice(0, 5)), [['text', 'Investments', '1400', '1', 'accent1'], ['text', '(MEUR)', '1000', '0', 'accent1']], 'title 14 pt bold, unit line 10 pt, in the highlight colour');
      t.eq(first.groups[1].shapes.filter(s => s[0] === 'key').map(s => s[1]), ['accent1', 'accent1/50'], 'legend keys match the series colours');
      t.eq(first.groups[1].shapes.filter(s => s[0] === 'text').map(s => s[1]), ['Revenue', 'Growth'], 'legend names');
      t.ok(first.plot && first.plot[2] < 0.8 && first.plot[1] > 0, 'plot area leaves room for the title and legend: ' + first.plot);
      t.eq([first.builtInLegend, first.size], [false, '1000'], 'no built-in legend, 10 pt text');
      await apply();
      const again = await read();
      t.eq(again.groups.map(g => g.name), ['Chart 1 title', 'Chart 1 legend'], 'formatting again replaces them');
      await p.evaluate(() => { ST._charts.get()[0].props.legend = 'bottom'; });
      await p.fill('#chTitle', ''); await p.fill('#chUnit', '');
      await apply();
      const bottom = await read();
      t.eq([bottom.groups.length, bottom.builtInLegend, bottom.plot], [0, true, null], 'bottom legend: built-in legend, no shapes, automatic plot area');
    }
  }
];


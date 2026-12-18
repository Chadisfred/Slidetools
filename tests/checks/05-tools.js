// Tool checks: Elements fade, Snap shared across tools, Tables roles, Colours apply.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));

module.exports = [
  {
    name: 'Elements fade angles and compass',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        var E = ST._elements, out = {};
        ['top', 'topright', 'right', 'bottomright', 'bottom', 'bottomleft', 'left', 'topleft'].forEach(function (k) {
          var S = Object.assign({}, ST.state, { elKind: 'fade', elFdDir: k, elFdTitle: 'A\nB', elFdFrom: '25', elFdTo: '70', _pic: { rId: 'rId9', iw: 100, ih: 150 } });
          var x = E.elementXml('fade', S, { x: 0, y: 0, w: 2000000, h: 3000000 }, 'accent1', 10).xml;
          var lin = x.match(/<a:lin ang="(\d+)" scaled="(\d)"/);
          out[k] = lin[1] / 60000 + ' ' + lin[2];
        });
        out.typed = ['30', '400', '-45', 'abc'].map(a => JSON.stringify(E.fadeAngle({ elFdDir: 'angle', elFdAng: a }))).join(' ');
        return out;
      });
      t.eq(r.top, '90 0', 'top'); t.eq(r.right, '180 0', 'right'); t.eq(r.bottom, '270 0', 'bottom'); t.eq(r.left, '0 0', 'left');
      t.eq(r.topright, '135 1', 'top right corner'); t.eq(r.bottomleft, '315 1', 'bottom left corner');
      t.ok(/"deg":30/.test(r.typed) && /"deg":40/.test(r.typed) && /"deg":315/.test(r.typed), 'typed angles wrap: ' + r.typed);
      await p.click('.el-tile[data-kind=fade]'); await p.waitForTimeout(100);
      await p.click('#elFdDir button[data-v=bottomleft]');
      t.eq(await p.$eval('#elFdAng', e => e.value), '225', 'angle box follows the compass');
      await p.fill('#elFdAng', 'x');
      t.eq(await p.$eval('#elFdAngHelp', e => e.textContent), 'Angle must be a number of degrees, such as 45.', 'bad angle message');
    }
  },
  {
    name: 'Elements are built with as few boxes as possible',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        var E = ST._elements, box = { x: 100, y: 50, w: 216 }, parse = x => new DOMParser().parseFromString(x, 'application/xml').documentElement;
        var kids = el => Array.prototype.filter.call(el.children, c => c.localName !== 'nvGrpSpPr' && c.localName !== 'grpSpPr');
        var A = 'http://schemas.openxmlformats.org/drawingml/2006/main', all = (el, n) => Array.prototype.slice.call(el.getElementsByTagNameNS(A, n));
        var out = {};
        var stat = E.elementXml('stat', Object.assign({}, ST.state), box, 'accent1', 10);
        var s = parse(stat.xml), rows = all(s, 'tr');
        out.stat = {
          root: s.localName, name: stat.name, sp: (stat.xml.match(/<p:sp>/g) || []).length, cols: all(s, 'gridCol').length, rows: rows.length,
          spans: rows.map(tr => all(tr, 'tc').map(tc => tc.getAttribute('gridSpan') || (tc.getAttribute('hMerge') ? 'm' : '1')).join()),
          bullets: all(rows[2], 'buChar').length, style: all(s, 'tableStyleId').length,
          // the outline and the two rules, in the dark shade, and a header coloured line between the title and the value
          lines: rows.map(tr => { var tc = all(tr, 'tc')[0]; return ['lnL', 'lnT', 'lnR', 'lnB'].map(n => all(tc, n)[0].getAttribute('w') === '0' ? '-' : n.slice(2)).join(''); }),
          inner: all(all(rows[0], 'tc')[0], 'lnR')[0].getAttribute('w') !== '0' && all(all(rows[0], 'tc')[1], 'lnL')[0].getAttribute('w') !== '0'
        };
        var big = parse(E.elementXml('bignum', Object.assign({}, ST.state), box, 'accent1', 10).xml), cell = all(big, 'tc')[0];
        out.big = { root: big.localName, cells: all(big, 'tc').length, lines: ['lnL', 'lnT', 'lnR', 'lnB'].map(n => all(cell, n)[0].getAttribute('w') !== '0') };
        var pt = parse(E.elementXml('pointer', Object.assign({}, ST.state), box, 'accent1', 10).xml), k = kids(pt);
        var off = el => { var o = el.getElementsByTagNameNS(A, 'off')[0], x = el.getElementsByTagNameNS(A, 'ext')[0]; return [+o.getAttribute('y'), +x.getAttribute('cy')]; };
        var bands = k.slice(0, 3).map(off);
        out.pointer = { count: k.length, touching: bands[0][0] + bands[0][1] === bands[1][0] && bands[1][0] + bands[1][1] === bands[2][0] };
        out.fade = ['top', 'bottomright', 'left'].map(d => {
          var S = Object.assign({}, ST.state, { elKind: 'fade', elFdDir: d, elFdTitle: 'Head', _pic: { rId: 'rId9', iw: 100, ih: 150 } });
          var g = parse(E.elementXml('fade', S, { x: 0, y: 0, w: 200, h: 300 }, 'accent1', 10).xml), c = kids(g);
          return c.map(x => x.localName).join() + ' ' + (c[1].textContent === 'Head');
        });
        return out;
      });
      t.eq(r.stat, { root: 'graphicFrame', name: 'Element Stat card 10', sp: 0, cols: 2, rows: 4, spans: ['1,1', '2,m', '2,m', '2,m'], bullets: 2, style: 0,
        lines: ['LTR-', 'L-RB', 'LTRB', 'LTRB'], inner: true }, 'stat card is one table');
      t.eq(r.big, { root: 'graphicFrame', cells: 1, lines: [true, false, false, false] }, 'big number is one cell with a left line');
      t.eq(r.pointer, { count: 5, touching: true }, 'pointer card: 3 touching bands and 2 pointers');
      t.eq(r.fade, ['pic,sp true', 'pic,sp true', 'pic,sp true'], 'image fade: picture and one fade holding the headline');
    }
  },
  {
    name: 'the newer elements are one table, or a small group for the ring',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        var E = ST._elements, box = { x: 100, y: 50, w: 300 }, A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
        var parse = x => new DOMParser().parseFromString(x, 'application/xml').documentElement, all = (el, n) => Array.prototype.slice.call(el.getElementsByTagNameNS(A, n));
        var make = (k, S) => parse(E.elementXml(k, Object.assign({}, ST.state, S || {}), box, 'accent1', 10).xml);
        var lined = tc => ['lnL', 'lnT', 'lnR', 'lnB'].map(n => all(tc, n)[0].getAttribute('w') === '0' ? '-' : n.slice(2)).join('');
        var out = {};
        var tiles = make('tiles', { elTiles: '40 | sites\n120+ | markets\n\n3 | more' });
        out.tiles = { root: tiles.localName, cols: all(tiles, 'gridCol').length, rows: all(tiles, 'tr').length, lines: all(tiles, 'tc').map(lined), first: all(all(tiles, 'tc')[0], 't').map(x => x.textContent) };
        var stack = make('stack', { elSkTitle: 'Outlook', elSkItems: 'Growth | 2-4% |\nInvest | 650 | M' }), srows = all(stack, 'tr');
        out.stack = { root: stack.localName, rows: srows.length, lines: srows.map(tr => lined(all(tr, 'tc')[0])), unit: all(all(srows[2], 'p')[1], 'r').map(x => x.textContent + ':' + all(x, 'rPr')[0].getAttribute('sz')) };
        var call = make('callout');
        out.callout = { root: call.localName, cells: all(call, 'tc').length, lines: lined(all(call, 'tc')[0]) };
        var items = 'A\nRole\nSince: 2020\n\nB\nRole\n\nC\nRole\n\nD\nRole';
        var grey = make('grid', { elGrStyle: 'grey', elGrCols: '3', elGrTitle: '', elGrItems: items }), gRows = all(grey, 'tr');
        out.grey = { cols: all(grey, 'gridCol').length, rows: gRows.length, fills: all(gRows[0], 'tc').map(tc => all(all(tc, 'tcPr')[0], 'solidFill').length ? 'F' : '-').join(''),
          bold: all(all(gRows[0], 'tc')[0], 'r').filter(x => all(x, 'rPr')[0].getAttribute('b') === '1').map(x => x.textContent), anyLine: all(grey, 'tc').some(tc => lined(tc) !== '----') };
        var boxed = make('grid', { elGrStyle: 'box', elGrCols: '2', elGrTitle: 'Dates', elGrItems: items }), bRows = all(boxed, 'tr');
        out.box = { cols: all(boxed, 'gridCol').length, rows: bRows.length, title: all(bRows[0], 'tc')[0].getAttribute('gridSpan'), lines: bRows.map(tr => all(tr, 'tc').map(lined).join(' ')) };
        var ring = make('ring', { elRgValue: '25', elRgGoal: '' }), ringKids = Array.prototype.filter.call(ring.children, c => c.localName === 'sp');
        var gd = (sp, n) => { var g = all(sp, 'gd').filter(x => x.getAttribute('name') === n)[0]; return g && +g.getAttribute('fmla').split(' ')[1]; };
        out.ring = { root: ring.localName, shapes: ringKids.length, geoms: ringKids.map(s => all(s, 'prstGeom')[0].getAttribute('prst')), start: gd(ringKids[1], 'adj1') / 60000, end: gd(ringKids[1], 'adj2') / 60000, centre: ringKids[0].textContent };
        out.ringGoal = Array.prototype.filter.call(make('ring', { elRgValue: '25', elRgGoal: '50%' }).children, c => c.localName === 'sp').length;
        var plain = E.elementXml('bignum', Object.assign({}, ST.state, { elBnTitle: '', elBnUnit: '' }), box, 'accent1', 10).xml;
        var big = make('bignum', { elBnTitle: 'Result', elBnUnit: 'M', elBnNum: '570' }), bp = all(big, 'p');
        out.big = { plainParas: (plain.match(/<a:p>/g) || []).length, paras: bp.length, first: bp[0].textContent, num: all(bp[1], 'r').map(x => x.textContent).join('|') };
        out.bad = [E.checkFields({ elKind: 'ring', elRgValue: '120' }), E.checkFields({ elKind: 'ring', elRgValue: '54%', elRgGoal: 'x' }), E.checkFields({ elKind: 'grid', elGrCols: '7' }), E.checkFields({ elKind: 'ring', elRgValue: '54%', elRgGoal: '' })].map(m => m ? m.split(' ')[0] : '');
        return out;
      });
      t.eq(r.tiles, { root: 'graphicFrame', cols: 5, rows: 1, lines: ['LTRB', 'L-R-', 'LTRB', 'L-R-', 'LTRB'], first: ['40', 'sites'] }, 'stat tiles: one row, tiles and gaps');
      t.eq(r.stack, { root: 'graphicFrame', rows: 3, lines: ['LTR-', 'L-RB', 'LTRB'], unit: ['650:' + r.stack.unit[0].split(':')[1], ' M:' + r.stack.unit[1].split(':')[1]] }, 'number stack: title and entries');
      t.ok(+r.stack.unit[1].split(':')[1] < +r.stack.unit[0].split(':')[1], 'unit is smaller than the number');
      t.eq(r.callout, { root: 'graphicFrame', cells: 1, lines: 'LTRB' }, 'callout box: one outlined cell');
      t.eq(r.grey, { cols: 5, rows: 3, fills: 'F-F-F', bold: ['A', 'Since: '], anyLine: false }, 'info grid, grey columns: wraps into rows with a gap row, no lines');
      t.eq(r.box, { cols: 2, rows: 3, title: '2', lines: ['LTR- LTR-', 'L--- --R-', 'L--B --RB'] }, 'info grid, outlined box: outline on the outer edges only');
      t.eq(r.ring, { root: 'grpSp', shapes: 3, geoms: ['donut', 'blockArc', 'rect'], start: 270, end: 0, centre: '25%' }, 'progress ring: a quarter turn from the top');
      t.eq(r.ringGoal, 4, 'a goal adds a tick');
      t.eq(r.big, { plainParas: 3, paras: 4, first: 'Result', num: '570| M' }, 'big number with a title and a unit');
      t.eq(r.bad, ['Value', 'Goal', 'Columns', ''], 'field checks');
    }
  },
  {
    name: 'Placing a stat card adds one table and selects it',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      await p.click('.el-tile[data-kind=stat]'); await p.waitForTimeout(100);
      await p.click('#elPlace [data-v=size]'); await p.waitForTimeout(100);
      const c = await t.count(p, async () => { await p.click('#elPlaceBtn'); });
      const r = await p.evaluate(async () => {
        var f = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide\d+\.xml$/.test(n));
        var x = f[0].text;
        return { frames: (x.match(/name="Element Stat card \d+"/g) || []).length, table: /<a:tbl>/.test(x), groups: /name="Element[^"]*"[^>]*\/><p:cNvGrpSpPr/.test(x) };
      });
      t.eq(r, { frames: 1, table: true, groups: false }, 'one stat card table on the slide');
      t.budget('place a stat card: slide exports', c.exports, 1);
      t.budget('place a stat card: inserts', c.inserts, 1);
    }
  },
  {
    name: 'plain numbers as steps of g read formulas the right way',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = { g: 1, col: 1, row: 1, gap: 1, vgap: 1, w: 1, h: 1 }, vars = { g: 0.25, col: 1.5, row: 1, gap: 0.25, vgap: 0.25, w: 2, h: 1 };
        var cases = [['1.5', null], ['w+0.5', null], ['+1', 'w'], ['w*2', null], ['2col', null], ['1.5*2', null], ['1.5in', null], ['1.5"', null], ['12pt', null], ['(w-1)/2', null], ['-1', null], ['w/h', null], ['2cm', null], ['x', null]];
        var round = v => v === null ? null : Math.round(v * 10000) / 10000;
        return {
          g: cases.map(c => round(ST.evaluate(c[0], vars, c[1], { plain: 0.25, lengths: L }))),
          inch: cases.map(c => round(ST.evaluate(c[0], vars, c[1]))),
          pt: round(ST.evaluatePt('12pt+1in')), count: ST.evaluate('3', null, null),
          mixed: ['1 1/2', '3 1/2"', '1-1/2', '2 * 3/4', '1 1/2+w'].map(x => round(ST.evaluate(x, vars, null))), mixedPt: round(ST.evaluatePt('10 1/2pt'))
        };
      });
      t.eq(r.g, [0.375, 2.125, 2.25, 4, 3, 0.75, 1.5, 1.5, 0.1667, 0.875, -0.25, 0.5, 0.7874, null], 'plain numbers are steps of g');
      t.eq(r.inch, [1.5, 2.5, 3, 4, 3, 3, 1.5, 1.5, 0.1667, 0.5, -1, 2, 0.7874, null], 'without the setting, plain numbers are inches');
      t.eq([r.pt, r.count], [84, 3], 'points boxes and plain counts unchanged');
      t.eq([r.mixed, r.mixedPt], [[1.5, 3.5, 0.5, 1.5, 3.5], 10.5], 'whole numbers with a fraction, such as 1 1/2');
    }
  },
  {
    name: 'the settings menu switches plain numbers to steps of g',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'resize', noAutoOpen: true } });
      const toggle = async () => {
        await p.click('#settingsBtn'); await p.waitForTimeout(100);
        await p.click('.menu button:has-text("Plain numbers are steps of g")'); await p.waitForTimeout(250);
      };
      await select(p, ['100']);
      const before = await p.evaluate(() => ({ calc: document.getElementById('calc').textContent, ruler: document.getElementById('ruler').textContent }));
      const c = await t.count(p, toggle, 300);
      const g = await p.evaluate(() => ({ on: ST.state.unitG, spacing: ST.grid.spacing, calc: document.getElementById('calc').textContent, title: document.getElementById('calc').title,
        ruler: document.getElementById('ruler').textContent, rulerTip: (document.querySelector('#ruler .ruler-in') || {}).title, saved: JSON.parse(localStorage.getItem('slideToolsSettings') || '{}').unitG }));
      t.ok(/ in /.test(before.calc) && / in/.test(before.ruler), 'inches first before: ' + before.calc + ' | ' + before.ruler);
      t.ok(g.on && /^Selected: [\d.≈]+g x [\d.≈]+g$/.test(g.calc) && / in$/.test(g.title), 'Size readout in g with inches in the tooltip: ' + g.calc + ' | ' + g.title);
      t.ok(!/ in/.test(g.ruler) && / in$/.test(g.rulerTip), 'ruler in g: ' + g.ruler + ' | ' + g.rulerTip);
      t.eq(g.saved, true, 'setting saved');
      t.budget('switch plain numbers to g: PowerPoint runs', c.runs, 0);
      // Resize with a plain 6 makes the shape 6g wide
      await p.fill('#resW', '6'); await p.waitForTimeout(200);
      t.ok(/^Width = 6g$/.test(await p.$eval('#calc', e => e.textContent)), 'Width = 6g');
      const before2 = await p.evaluate(() => __m.byId('100').left);
      await p.evaluate(() => { ST.state.arrNudge = '1'; return ST.position.nudge(1, 0); }); await p.waitForTimeout(300);
      const moved = await p.evaluate(b => Math.round((__m.byId('100').left - b) * 100) / 100, before2);
      t.eq(moved, Math.round(g.spacing * 72 * 100) / 100, 'Nudge by 1 moves one g');
      // Use selection fills the boxes with the same size the ruler shows, not inches read as g
      await select(p, ['100']);
      await p.evaluate(() => { var s = __m.byId('100'); s.width = ST.grid.spacing * 72 * 6; s.height = 101; ST.refreshSelection(); }); await p.waitForTimeout(350);
      await p.click('#useSel'); await p.waitForTimeout(150);
      const used = await p.evaluate(() => ({ w: ST.state.resW, h: ST.state.resH, wv: ST.evalLength(ST.state.resW, ST.formulaVars()), hv: ST.evalLength(ST.state.resH, ST.formulaVars()), sw: ST.selection.w, sh: ST.selection.h }));
      t.eq(used.w, '6g', 'a width of a whole number of g reads as g');
      t.ok(/in$/.test(used.h) && Math.abs(used.hv - used.sh) < 0.001 && Math.abs(used.wv - used.sw) < 0.001, 'Use selection reads back as the same size: ' + used.w + ' x ' + used.h);
      await p.fill('#resW', '6'); await p.waitForTimeout(200);
      await toggle();
      t.ok(/^Width = 6 in/.test(await p.$eval('#calc', e => e.textContent)), 'back to inches');
      await p.click('#useSel'); await p.waitForTimeout(150);
      t.ok(!/[a-z]/.test(await p.evaluate(() => ST.state.resH)), 'plain inches again with the setting off');
    }
  },
  {
    name: 'Snap settings are shared by Grid, Position and Size',
    async run(t) {
      const p = await t.open({ panels: { stacked: true, v: 2, levels: { layout: 3, arrange: 3, resize: 3 } } });
      const dupes = await p.evaluate(() => { var c = {}; document.querySelectorAll('[id]').forEach(e => { c[e.id] = (c[e.id] || 0) + 1; }); return Object.keys(c).filter(k => c[k] > 1); });
      t.eq(dupes, [], 'duplicate ids');
      const segs = () => p.evaluate(() => [...document.querySelectorAll('section.tool [data-snap=mode]')].map(s => [...s.children].filter(b => b.classList.contains('on')).map(b => b.dataset.v).join('')));
      await p.click('section.tool[data-tool=resize] [data-snap=mode] [data-v=fine]'); await p.waitForTimeout(150);
      t.ok((await segs()).every(v => v === 'fine'), 'Steps chosen in Size shows everywhere');
      await p.click('section.tool[data-tool=layout] [data-snap=mode] [data-v=cells]'); await p.waitForTimeout(150);
      t.ok((await segs()).every(v => v === 'cells'), 'Columns chosen in Grid shows everywhere');
    }
  },
  {
    name: 'Tables column roles',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'tables', noAutoOpen: true } });
      const guess = await p.evaluate(() => ST._tables.guessRoles(__m.byId('tbl').table.values));
      t.eq(guess, ['C', 'C', 'L', 'D'], 'guessed roles');
      await select(p, ['tbl']);
      await p.waitForTimeout(300);
      const chips = await p.evaluate(() => [...document.querySelectorAll('#tblRoles .role-chip')].map(b => b.className.match(/role-([CLD])/)[1]));
      t.eq(chips, ['C', 'C', 'L', 'D'], 'role chips for the selected table');
    }
  },
  {
    name: 'Tables stack repeats and the line check table',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'tables', noAutoOpen: true, levels: { tables: 2 } } });
      const st = await p.evaluate(() => {
        const v = __m.byId('tbl2').table.values, r = ST._tables.stackedValues(v, ['C', 'C', 'L', 'D'], ST._tables.defaultProps());
        return { changed: r.changed, cols: r.values.map(row => row.slice(0, 2).join('/')) };
      });
      t.eq(st.cols, ['Year/Workstream', '2026/Marketing', '/', '/Product', '/', '2027/Marketing'], 'repeats blanked, a new year keeps its label');
      t.eq(st.changed, 5, 'labels blanked');
      // A check left unanswered (panel closed) is removed when the next one starts
      const tests = () => p.evaluate(() => __m.slides[0].shapesArr.filter(x => x.name === 'Slide Tools line check').length);
      await p.click('#tblCheckBtn'); await p.waitForTimeout(300);
      t.eq(await tests(), 1, 'test table added');
      await p.evaluate(() => document.getElementById('tblCheck').hidden = true);
      await p.click('#tblCheckBtn'); await p.waitForTimeout(300);
      t.eq(await tests(), 1, 'the earlier test table was removed');
      await p.click('#tblCheck [data-ans=A]'); await p.waitForTimeout(300);
      t.eq(await tests(), 0, 'answering removes the test table');
      t.eq(await p.evaluate(() => localStorage.getItem('slideToolsLineCheckTable')), null, 'nothing left to remove');
    }
  },
  {
    name: 'Colours fill and text',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'colours', noAutoOpen: true } });
      await select(p, ['104'], 's3');
      await p.click('#colTarget [data-v=fill]');
      await p.click('#colTheme .swatch:nth-child(5)');
      await p.waitForTimeout(300);
      t.eq(await p.evaluate(() => __m.byId('104').fill.foregroundColor), '#4472C4', 'fill is Accent 1');
      await select(p, ['100', '101', '102', '103']);
      await p.click('#colTarget [data-v=text]');
      const c = await t.count(p, () => p.click('#colTheme .swatch:nth-child(6)'), 400);
      t.eq(await p.evaluate(() => ['100', '101', '102', '103'].map(id => __m.font(id).color)), ['#ED7D31', '#ED7D31', '#ED7D31', '#ED7D31'], 'text is Accent 2');
      t.budget('colours: syncs to colour text in 4 shapes', c.syncs, 4);
    }
  }
];

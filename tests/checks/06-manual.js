// The manual: links, anchors and images work, pages fit a phone, and every panel control is documented.
const fs = require('fs');
const path = require('path');
const ROOT = path.join(__dirname, '..', '..');

const STATES = { layout: [[3, 'guides'], [3, 'cells']], resize: [[3]], copies: [[3]], animate: [[2, 'entr'], [2, 'emph']], elements: [[1]], images: [[2]], typography: [[2]], corners: [[3]], arrange: [[3]], match: [[2]], styles: [[2, 'list'], [2, 'editor']], shapestyles: [[2, 'list'], [2, 'editor']], colours: [[2, 'theme'], [2, 'mine']], tables: [[2, 'sel'], [2, 'editor']], charts: [[2, 'chart'], [2, 'editor']] };

module.exports = [
  {
    name: 'manual pages, links and images',
    async run(t) {
      const pages = ['manual.html'].concat(fs.readdirSync(path.join(ROOT, 'manual')).filter(f => f.endsWith('.html')).map(f => 'manual/' + f));
      const problems = [];
      const p = await t.open();
      for (const pg of pages) {
        const bad = [];
        const onResp = r => { if (r.status() >= 400) bad.push(r.status() + ' ' + r.url()); };
        p.on('response', onResp);
        await p.setViewportSize({ width: 1280, height: 900 });
        await p.goto(t.base + pg);
        await p.evaluate(() => { document.querySelectorAll('img').forEach(i => { i.loading = 'eager'; }); window.scrollTo(0, document.body.scrollHeight); });
        await p.waitForTimeout(400);
        const info = await p.evaluate(() => ({
          links: [...document.querySelectorAll('a[href]')].map(a => a.getAttribute('href')).filter(h => !/^(https?:|mailto:)/.test(h)),
          broken: [...document.images].filter(i => !i.naturalWidth).map(i => i.src),
          ids: [...document.querySelectorAll('[id]')].map(e => e.id)
        }));
        for (const h of info.links) {
          const [file, anchor] = h.split('#');
          const target = file ? path.normalize(path.join(path.dirname(pg), file)) : pg;
          if (!fs.existsSync(path.join(ROOT, target))) { problems.push(pg + ': missing page ' + h); continue; }
          if (anchor) {
            const ids = target === pg ? info.ids : null;
            const html = ids ? '' : fs.readFileSync(path.join(ROOT, target), 'utf8');
            if (ids ? !ids.includes(anchor) : !html.includes('id="' + anchor + '"')) problems.push(pg + ': missing anchor ' + h);
          }
        }
        if (info.broken.length) problems.push(pg + ': broken images ' + info.broken.join(' '));
        if (bad.length) problems.push(pg + ': ' + bad.join(' '));
        await p.setViewportSize({ width: 375, height: 800 }); await p.waitForTimeout(100);
        if (await p.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 1)) problems.push(pg + ': scrolls sideways at 375 px');
        p.off('response', onResp);
      }
      t.eq(problems, [], 'manual problems');
    }
  },
  {
    name: 'every panel control is in the manual',
    async run(t) {
      const missing = [];
      for (const id of t.IDS) {
        const html = fs.readFileSync(path.join(ROOT, 'manual', id + '.html'), 'utf8');
        const keys = [...html.matchAll(/data-control="([^"]+)"/g)].flatMap(m => m[1].split(' '));
        const uncovered = new Set();
        for (const [lv, mode] of STATES[id]) {
          const hidden = {}; t.IDS.forEach(x => { if (x !== id) hidden[x] = true; });
          const levels = {}; levels[id] = lv;
          const p = await t.open({ deck: id === 'charts' ? 'picture' : undefined, before: id === 'charts' ? 'window.__fixture = window.__fx.charts;' : '', height: 3000, settle: 500, storage: { slideToolsLineMode: 'normal' }, panels: { stacked: true, v: 2, order: t.IDS, levels, folded: {}, hidden } });
          await p.evaluate(id => {
            if (id === 'styles') { var f = { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false }; ST._styles.set([{ id: 1, name: 'Body', font: f, applied: f }]); }
            if (id === 'shapestyles') { var a = { fillType: 'Solid', fillColor: '#0071E3', lineVisible: true, lineColor: '#000000', lineWeight: 1 }; ST._shapeStyles.set([{ id: 1, name: 'Card', props: a, applied: a }]); }
          }, id);
          if (id === 'animate') await p.evaluate(() => document.querySelectorAll('.an-sec:not(.open) .an-sec-head').forEach(h => h.click()));
          if (id === 'elements') { await p.click('.el-tile[data-kind=stat]'); await p.waitForTimeout(150); }
          if (mode === 'emph') { await p.click('#anKind [data-v=emph]'); await p.waitForTimeout(150); }
          if (mode === 'guides') await p.click('#arrSnapMode [data-v=guides]');
          if (mode === 'cells') await p.click('#arrSnapMode [data-v=cells]');
          if (mode === 'sel' || (mode === 'editor' && id === 'tables')) await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['tbl'], text: null }; ST.refreshSelection(); });
          if (id === 'charts') { await p.evaluate(() => { __m.sel = ['chart1']; ST.refreshSelection(); }); await p.waitForTimeout(600); }
          if (mode === 'list' && id !== 'tables') await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null }; ST.refreshSelection(); });
          await p.waitForTimeout(400);
          if (mode === 'editor') { await p.click(`section.tool[data-tool=${id}] .style-list .icon-btn`); await p.waitForTimeout(300); }
          if (mode === 'mine') { await p.click('#colTabs [data-v=mine]'); await p.fill('#colHex', '#0071E3'); await p.click('#colAdd'); await p.waitForTimeout(200); }
          const found = await p.evaluate(id => {
            var card = document.querySelector('section.tool[data-tool=' + id + '] .tool-body');
            return [...card.querySelectorAll('button, input, select, .status-line, #tblDiag, #matchStatus, #posCopied, #arrGuideInfo')]
              .filter(e => !e.closest('.tip') && !e.closest('.info') && (e.offsetParent || e.type === 'checkbox'))
              .map(e => { var st = e.getAttribute('data-step') || e.getAttribute('data-step-box'); var host = e.id ? e : e.closest('[id]'); if (!e.id && e.closest('.arr-snap-slot')) return 'snapbox'; if (!e.id && e.classList.contains('an-sec-head')) return 'anSecCustom'; return e.id || (st ? st.split(':')[0] : '') || (host ? host.id : '?'); });
          }, id);
          found.forEach(k => { if (!keys.some(x => k === x || k.indexOf(x) === 0)) uncovered.add(k); });
          await p.close();
        }
        if (uncovered.size) missing.push(id + ': ' + [...uncovered].join(', '));
      }
      t.eq(missing, [], 'controls missing from the manual');
    }
  }
];

// The style editor shell (js/styleeditor.js): Text styles, Shape styles, Tables and Charts show
// the same list rows and the same editor frame, and save, rename, duplicate and delete the same way.
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');
const FONT = { name: 'Segoe UI', size: 20, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: null, smallCaps: null, strikethrough: null, superscript: null, subscript: null };
const CARD = { fillType: 'Solid', fillColor: '#0071E3', lineVisible: false };

// Each tool: its test handle, list and name box ids, the noun in messages, and how to make two styles
const TOOLS = [
  { id: 'styles', handle: '_styles', list: 'styleList', name: 'styleName', noun: 'style', dup: false, keepOne: false },
  { id: 'shapestyles', handle: '_shapeStyles', list: 'ssList', name: 'ssName', noun: 'shape style', dup: false, keepOne: false },
  { id: 'tables', handle: '_tables', list: 'tblList', name: 'tbName', noun: 'table style', dup: true, keepOne: true },
  { id: 'charts', handle: '_charts', list: 'chList', name: 'chName', noun: 'chart style', dup: true, keepOne: true }
];

async function openTool(t, tool) {
  const levels = {}; levels[tool.id] = 2;
  const p = await t.open({ panels: { v: 3, open: tool.id, noAutoOpen: true, levels } });
  await p.evaluate(([tool, FONT, CARD]) => {
    const h = ST[tool.handle];
    return Promise.resolve(h.ensure()).then(() => {
      const make = (id, name) => {
        if (tool.id === 'styles') return { id, name, font: Object.assign({}, FONT), applied: Object.assign({}, FONT) };
        if (tool.id === 'shapestyles') return { id, name, props: Object.assign({}, CARD), applied: Object.assign({}, CARD) };
        if (tool.id === 'tables') return { id, name, props: ST._tables.defaultProps(), applied: null };
        return { id, name, props: JSON.parse(JSON.stringify(ST._charts.get()[0].props)) };
      };
      return h.put([make(1, 'First'), make(2, 'Second')]);
    });
  }, [tool, FONT, CARD]);
  await p.waitForTimeout(100);
  return p;
}

// The editor as a person sees it: the first field's label, and the button rows
const READ_EDITOR = () => {
  const ed = document.querySelector('.style-editor');
  if (!ed) return null;
  return {
    first: ed.querySelector('label').firstChild.textContent,
    rows: [...ed.querySelectorAll(':scope > .btn-row')].map(r => [...r.querySelectorAll('button')].map(b => b.textContent))
  };
};

module.exports = [
  {
    name: 'every style editor has the same frame, and Enter saves',
    async run(t) {
      for (const tool of TOOLS) {
        const p = await openTool(t, tool);
        const ids = await p.evaluate(id => [...document.querySelectorAll('#' + id + ' .style-row .style-name')].map(e => e.textContent), tool.list);
        t.eq(ids, ['First', 'Second'], tool.id + ' list');
        await p.evaluate(id => document.querySelector('#' + id + ' .style-row .icon-btn').click(), tool.list);
        t.eq(await p.evaluate(READ_EDITOR), {
          first: 'Style name',
          rows: [['Cancel', 'Save changes'], tool.dup ? ['Duplicate', 'Delete style'] : ['Delete style']]
        }, tool.id + ' editor');
        // A name already in use is refused
        await p.fill('#' + tool.name, 'second');
        await p.press('#' + tool.name, 'Enter');
        t.eq(await p.evaluate(() => document.getElementById('toast').textContent), "There's already a " + tool.noun + ' called Second.', tool.id + ' name clash');
        // Enter saves and closes the editor
        await p.fill('#' + tool.name, 'Renamed');
        await p.press('#' + tool.name, 'Enter');
        await p.waitForTimeout(50);
        t.eq(await p.evaluate(h => [ST[h].get().map(s => s.name), !!document.querySelector('.style-editor')], tool.handle), [['Renamed', 'Second'], false], tool.id + ' saved');
        // Clicking the pencil twice closes the editor again
        await p.evaluate(id => { const b = document.querySelector('#' + id + ' .style-row .icon-btn'); b.click(); }, tool.list);
        await p.evaluate(id => { const b = document.querySelector('#' + id + ' .style-row .icon-btn'); b.click(); }, tool.list);
        t.eq(await p.evaluate(() => !!document.querySelector('.style-editor')), false, tool.id + ' pencil toggles');
        await p.close();
      }
    }
  },
  {
    name: 'Duplicate and Delete work the same in every style tool',
    async run(t) {
      for (const tool of TOOLS) {
        const p = await openTool(t, tool);
        const editSecond = () => p.evaluate(id => document.querySelectorAll('#' + id + ' .style-row .icon-btn')[1].click(), tool.list);
        if (tool.dup) {
          await editSecond();
          await p.evaluate(() => [...document.querySelectorAll('.style-editor button')].filter(b => b.textContent === 'Duplicate')[0].click());
          await p.waitForTimeout(50);
          const r = await p.evaluate(h => ({ names: ST[h].get().map(s => s.name), ids: ST[h].get().map(s => s.id), editing: document.getElementById(h === '_tables' ? 'tbName' : 'chName').value }), tool.handle);
          t.eq(r, { names: ['First', 'Second', 'Second copy'], ids: [1, 2, 3], editing: 'Second copy' }, tool.id + ' duplicate');
          await p.evaluate(() => [...document.querySelectorAll('.style-editor button')].filter(b => b.textContent === 'Cancel')[0].click());
        }
        await editSecond();
        await p.evaluate(() => [...document.querySelectorAll('.style-editor button')].filter(b => b.textContent === 'Delete style')[0].click());
        await p.waitForTimeout(50);
        const left = await p.evaluate(h => ({ names: ST[h].get().map(s => s.name), toast: document.getElementById('toast').textContent }), tool.handle);
        t.eq(left.names, tool.dup ? ['First', 'Second copy'] : ['First'], tool.id + ' delete');
        t.ok(left.toast.indexOf('Deleted Second. ') === 0, tool.id + ' delete message: ' + left.toast);
        if (tool.keepOne) {
          await p.evaluate(h => ST[h].put([ST[h].get()[0]]), tool.handle);
          await p.waitForTimeout(50);
          await p.evaluate(id => document.querySelector('#' + id + ' .style-row .icon-btn').click(), tool.list);
          await p.evaluate(() => [...document.querySelectorAll('.style-editor button')].filter(b => b.textContent === 'Delete style')[0].click());
          t.eq(await p.evaluate(h => [ST[h].get().length, document.getElementById('toast').textContent], tool.handle), [1, 'Keep at least one ' + tool.noun + '.'], tool.id + ' keeps one');
        }
        await p.close();
      }
    }
  },
  {
    name: 'style lists and editors are built only in js/styleeditor.js',
    async run(t) {
      const found = [];
      for (const f of fs.readdirSync(path.join(ROOT, 'js/tools')).filter(f => f.endsWith('.js'))) {
        const text = fs.readFileSync(path.join(ROOT, 'js/tools', f), 'utf8');
        if (/ST\.ui\.styleRow\(/.test(text)) found.push(f + ': draws style rows itself (use ST.styleEditor)');
        if (/class="style-editor/.test(text)) found.push(f + ': builds the editor frame itself (use ST.styleEditor)');
        if (/Delete style|Save changes/.test(text)) found.push(f + ': words the editor buttons itself (use ST.styleEditor)');
        if (/editing === s\.id \? null/.test(text)) found.push(f + ': opens and closes the editor itself (use ST.styleEditor)');
      }
      t.eq(found, [], 'style editors built by hand');
    }
  }
];

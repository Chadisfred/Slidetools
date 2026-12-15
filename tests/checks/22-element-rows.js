// Elements row editor: Stat tiles and Number stack are typed in rows of boxes, saved in the
// same text format as before, so old settings load and placed elements don't change.
const rowsOf = (p, id) => p.$$eval('#' + id + ' .rows-row', rows => rows.map(r => Array.prototype.map.call(r.querySelectorAll('input'), i => i.value)));
const paste = (p, sel, text) => p.$eval(sel, (e, text) => {
  var dt = new DataTransfer(); dt.setData('text/plain', text);
  e.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
}, text);

module.exports = [
  {
    name: 'Stat tiles and Number stack use rows, saved as the old text',
    async run(t) {
      const old = { elKind: 'tiles', elTiles: '40 | sites\n\n120+ | markets | extra', elSkItems: 'Growth | 2-4% |\nInvest | 650 | M' };
      const p = await t.open({ panels: { v: 2, open: 'elements', noAutoOpen: true }, storage: { slideToolsSettings: JSON.stringify(old) } });
      t.eq(await rowsOf(p, 'elTiles'), [['40', 'sites'], ['120+', 'markets | extra']], 'saved tiles load as rows, the empty line dropped');
      t.eq(await rowsOf(p, 'elSkItems'), [['Growth', '2-4%', ''], ['Invest', '650', 'M']], 'saved stack loads as rows');
      t.eq(await p.$$eval('#elTiles .rows-head span', s => s.map(x => x.textContent)), ['Number', 'Label'], 'column labels');
      t.eq(await p.$$eval('textarea#elTiles, textarea#elSkItems', a => a.length), 0, 'no pipe text boxes left');

      // Typing a cell saves the same format
      await p.fill('#elTiles [data-row="1"][data-cell="1"]', 'markets');
      t.eq(await p.evaluate(() => ST.state.elTiles), '40 | sites\n120+ | markets', 'typing saves number | label lines');

      // Enter adds a row under the current one, and an empty row isn't saved
      await p.press('#elTiles [data-row="0"][data-cell="1"]', 'Enter');
      t.eq((await rowsOf(p, 'elTiles')).length, 3, 'Enter adds a row');
      t.eq(await p.evaluate(() => document.activeElement.getAttribute('data-row')), '1', 'the new row has focus');
      t.eq(await p.evaluate(() => ST.state.elTiles), '40 | sites\n120+ | markets', 'empty row left out of the saved text');
      await p.fill('#elTiles [data-row="1"][data-cell="0"]', '3');
      await p.fill('#elTiles [data-row="1"][data-cell="1"]', 'labs');
      t.eq(await p.evaluate(() => ST.state.elTiles), '40 | sites\n3 | labs\n120+ | markets', 'new row saved in place');

      // Move and remove
      await p.click('#elTiles .rows-row:has([data-row="1"]) [title="Move down"]');
      t.eq(await p.evaluate(() => ST.state.elTiles), '40 | sites\n120+ | markets\n3 | labs', 'move down');
      await p.click('#elTiles .rows-row:has([data-row="0"]) [title="Remove row"]');
      t.eq(await rowsOf(p, 'elTiles'), [['120+', 'markets'], ['3', 'labs']], 'remove row');
      t.eq(await p.$eval('#elTiles .rows-row [title="Move up"]', b => b.disabled), true, 'first row cannot move up');

      // Pasting lines from a sheet or old pipe text fills rows and cells
      await p.click('#elTiles .rows-add');
      await paste(p, '#elTiles [data-row="2"][data-cell="0"]', '7\tteams\n9 | offices');
      t.eq(await rowsOf(p, 'elTiles'), [['120+', 'markets'], ['3', 'labs'], ['7', 'teams'], ['9', 'offices']], 'paste into an empty row replaces it');
      t.eq(await p.evaluate(() => ST.state.elTiles.split('\n').length), 4, 'pasted rows saved');

      // A reset from settings reloads the rows, and removing the last row leaves an empty one
      await p.click('#elKinds [data-kind="stack"]');
      await p.evaluate(() => { ST.state.elSkItems = 'Only | 1 | x'; ST.emit('reset'); });
      t.eq(await rowsOf(p, 'elSkItems'), [['Only', '1', 'x']], 'reset reloads rows');
      await p.click('#elSkItems .rows-row [title="Remove row"]');
      t.eq(await rowsOf(p, 'elSkItems'), [['', '', '']], 'one empty row stays');
      t.eq(await p.evaluate(() => ST._elements.checkFields(Object.assign({}, ST.state, { elKind: 'stack' }))), 'Fill in at least one entry.', 'empty stack is caught');
    }
  }
];

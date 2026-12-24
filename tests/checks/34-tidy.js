// Tidy turns a rough arrangement into rows and columns with the gap in Gap between shapes,
// without resizing. The live deck keeps what it is given and throws on a property that wasn't loaded.
const open = (t, before) => t.open({ deck: 'live', before, panels: { v: 3, open: 'arrange', levels: { arrange: 1 }, noAutoOpen: true } });
// boxes: [name, left, top, width, height, more]. Puts them on the slide, selected.
const put = (p, boxes) => p.evaluate(boxes => {
  var s = __m.slides[0];
  s.shapes = boxes.map((b, i) => Object.assign({ id: String(i + 2), type: 'GeometricShape', name: b[0], left: b[1], top: b[2], width: b[3], height: b[4], rotation: 0, line: null, text: '' }, b[5]));
  __m.sel = { slides: [s.id], shapes: s.shapes.map(x => x.id) };
}, boxes);
const tidy = async (p, gap) => { await p.fill('#arrGap', gap || '10pt'); await p.click('#arrTidy'); await p.waitForTimeout(300); };
const at = p => p.evaluate(() => Object.fromEntries(__m.slides[0].shapes.map(s => [s.name, [s.left, s.top].map(v => Math.round(v * 100) / 100)])));
const toast = p => p.evaluate(() => document.querySelector('.toast').textContent);

module.exports = [
  {
    name: 'Tidy makes a rough grid even and keeps every size',
    async run(t) {
      const p = await open(t);
      // Three by three, out of order in the stack, each a little off
      const rough = [['f', 262, 118, 100, 60], ['a', 40, 50, 100, 60], ['i', 255, 201, 100, 60], ['b', 155, 42, 100, 60], ['d', 47, 125, 100, 60],
        ['h', 148, 190, 100, 60], ['c', 270, 55, 100, 60], ['e', 150, 131, 100, 60], ['g', 41, 196, 100, 60]];
      await put(p, rough);
      const c = await t.count(p, () => tidy(p));
      const want = { f: [260, 112], a: [40, 42], i: [260, 182], b: [150, 42], d: [40, 112], h: [150, 182], c: [260, 42], e: [150, 112], g: [40, 182] };
      t.eq(await at(p), want, 'rows and columns with 10 pt between them');
      t.eq(await toast(p), 'Tidied 9 shapes into 3 rows and 3 columns with 0.139 in gaps.', 'the message');
      t.eq(await p.evaluate(() => __m.slides[0].shapes.every(s => s.width === 100 && s.height === 60)), true, 'sizes stay');
      t.budget('tidy nine shapes: syncs', c.syncs, 3);
      await tidy(p);
      t.eq(await at(p), want, 'a tidy arrangement stays as it is');
      await tidy(p, '1in');
      t.eq((await at(p)).i, [384, 306], 'the gap box sets both gaps');
      await p.evaluate(() => { __m.sel.shapes = ['2']; });
      await tidy(p);
      t.eq(await toast(p), 'Select at least two shapes.', 'one shape');
      await tidy(p, 'x');
      t.ok(/^Check the gap/.test(await toast(p)), 'a gap that cannot be read');
    }
  },
  {
    name: 'Tidy reads rows, columns and shapes that sit on others',
    async run(t) {
      const p = await open(t);
      // A title above three cards shares every column, so each row is spaced on its own
      await put(p, [['title', 40, 40, 320, 30], ['one', 42, 85, 90, 50], ['two', 150, 90, 90, 50], ['three', 262, 82, 90, 50]]);
      await tidy(p);
      t.eq(await at(p), { title: [40, 40], one: [40, 80], two: [140, 80], three: [240, 80] }, 'a title and its cards');
      t.ok(/into 2 rows with/.test(await toast(p)), 'the message names rows only');
      // A tall picture beside two stacked boxes
      await put(p, [['tall', 40, 40, 100, 200], ['up', 155, 45, 80, 80], ['down', 150, 150, 80, 80]]);
      await tidy(p);
      t.eq(await at(p), { tall: [40, 40], up: [150, 40], down: [150, 130] }, 'a tall shape beside a stack');
      t.ok(/into 2 columns with/.test(await toast(p)), 'the message names columns only');
      // Labels stay on their cards
      await put(p, [['card', 40, 40, 100, 80], ['label', 50, 50, 60, 20], ['card 2', 153, 47, 100, 80], ['label 2', 163, 57, 60, 20]]);
      await tidy(p);
      t.eq(await at(p), { card: [40, 40], label: [50, 50], 'card 2': [150, 40], 'label 2': [160, 50] }, 'labels move with their cards');
      t.ok(/2 shapes moved with the shape under them\.$/.test(await toast(p)), 'and the message says so');
      await p.evaluate(() => { __m.sel.shapes = ['2', '3']; });
      await tidy(p);
      t.ok(/^Everything selected sits on one shape/.test(await toast(p)), 'only a card and its label');
      // Icons lined up by their middles stay that way
      await put(p, [['icon', 40, 40, 40, 40], ['text', 95, 50, 100, 20], ['icon 2', 40, 100, 40, 40], ['text 2', 97, 110, 100, 20]]);
      await tidy(p);
      t.eq(await at(p), { icon: [40, 40], text: [90, 50], 'icon 2': [40, 90], 'text 2': [90, 100] }, 'middles stay lined up');
    }
  },
  {
    name: 'Tidy handles photos, piles and layouts it could spoil',
    async run(t) {
      const p = await open(t), pic = { type: 'Image' };
      // A second click never moves anything again
      const twice = async msg => { const once = await at(p); await tidy(p); t.eq(await at(p), once, msg + ': a second click changes nothing'); return once; };
      // Nine photos of different sizes, one drifted to the right: three rows of three, not a fourth column
      await put(p, [['1', 70, 20, 120, 160, pic], ['2', 290, 60, 220, 147, pic], ['3', 600, 75, 120, 160, pic], ['4', 50, 205, 140, 105, pic], ['5', 360, 240, 160, 107, pic],
        ['6', 690, 230, 180, 120, pic], ['7', 30, 340, 200, 133, pic], ['8', 330, 375, 100, 133, pic], ['9', 560, 400, 130, 130, pic]]);
      await tidy(p);
      t.eq(await twice('photos'), { 1: [30, 20], 2: [160, 20], 3: [390, 20], 4: [30, 190], 5: [180, 190], 6: [350, 190], 7: [30, 320], 8: [240, 320], 9: [350, 320] }, 'photos read in order with equal gaps');
      // Dropped tightly, with columns only roughly lined up: still equal gaps along each row
      await put(p, [['1', 45, 35, 150, 100, pic], ['2', 262, 40, 200, 40, pic], ['3', 520, 30, 90, 100, pic], ['4', 52, 180, 200, 100, pic], ['5', 300, 185, 120, 100, pic], ['6', 515, 178, 110, 100, pic]]);
      await tidy(p);
      t.eq((await at(p))['3'][0] - (await at(p))['2'][0], 210, 'roughly lined up photos get equal gaps');
      // A title a little wider than the first card doesn't push the cards apart
      await put(p, [['title', 40, 30, 300, 50], ['one', 42, 110, 270, 300], ['two', 345, 118, 270, 300], ['three', 640, 105, 270, 300]]);
      await tidy(p);
      t.eq(await at(p), { title: [40, 30], one: [40, 90], two: [320, 90], three: [600, 90] }, 'a short title');
      // Pasted on top of each other, each 12 pt on: dealt out in order, and what no longer fits is named
      await put(p, Array.from({ length: 9 }, (x, i) => [String(i + 1), 200 + 12 * i, 100 + 12 * i, 240, 160, pic]));
      await tidy(p);
      t.ok(/into 3 rows and 3 columns .* 3 shapes run off the slide\.$/.test(await toast(p)), 'a pile: ' + await toast(p));
      t.eq(await twice('a pile'), Object.fromEntries(Array.from({ length: 9 }, (x, i) => [i + 1, [200 + 250 * (i % 3), 100 + 170 * Math.floor(i / 3)]])), 'a pile becomes three by three');
      // Three over two, centred, is already even
      const over = [['a', 0, 0, 100, 40], ['b', 110, 0, 100, 40], ['c', 220, 0, 100, 40], ['d', 55, 50, 100, 40], ['e', 165, 50, 100, 40]];
      await put(p, over);
      await tidy(p);
      t.eq(await at(p), { a: [0, 0], b: [110, 0], c: [220, 0], d: [55, 50], e: [165, 50] }, 'three over two stays');
      // A title over a tall picture and a stack: no rows or columns to tell, so nothing moves
      await put(p, [['title', 0, 0, 320, 30], ['tall', 0, 40, 100, 200], ['up', 110, 40, 100, 95], ['down', 110, 145, 100, 95]]);
      await tidy(p);
      t.eq(await at(p), { title: [0, 0], tall: [0, 40], up: [110, 40], down: [110, 145] }, 'an unclear layout stays');
      t.ok(/^Can't tell the rows from the columns/.test(await toast(p)), 'and says why');
      // Columns that line up already keep a narrow shape and an empty cell
      const kept = async (boxes, msg) => { await put(p, boxes); const was = await at(p); await tidy(p); t.eq(await at(p), was, msg); };
      await kept([['a', 0, 0, 40, 40], ['b', 50, 0, 200, 40], ['c', 260, 0, 40, 40], ['d', 0, 50, 40, 40], ['e', 50, 50, 120, 40], ['f', 260, 50, 40, 40]], 'a narrow shape in a column');
      await kept([0, 1, 2, 3, 4, 5, 7].map(i => ['s' + i, 60 * (i % 4), 60 * Math.floor(i / 4), 50, 50]), 'an empty cell');
      // A heading and text beside each picture can't be spaced column by column
      await kept([[50, 40, 218, 54, 214, 90], [55, 200, 213, 214, 218, 250], [47, 360, 215, 374, 211, 410]].flatMap((v, i) => [['pic' + i, v[0], v[1], 140, 130, pic], ['head' + i, v[2], v[3], 300, 28], ['text' + i, v[4], v[5], 300, 50]]), 'a picture list');
      // Slanted connectors stay too, and a divider that ends up through a shape is named
      const line = { type: 'Line' };
      await put(p, [['back', 0, 0, 400, 200, line], ['a', 20, 20, 100, 50], ['b', 133, 24, 100, 50]]);
      await tidy(p);
      t.eq(await at(p), { back: [0, 0], a: [20, 20], b: [130, 20] }, 'a slanted line');
      await put(p, [['one', 40, 100, 200, 250], ['two', 282, 106, 200, 250], ['three', 520, 97, 200, 250], ['v', 258, 90, 0, 270, line], ['v2', 502, 90, 0, 270, line]]);
      await tidy(p);
      t.ok(/2 lines stayed, and 2 now cross a shape\.$/.test(await toast(p)), 'dividers: ' + await toast(p));
      // A line stays, a label on a card on a panel goes with the panel, and a text box may be as large as its card
      await put(p, [['line', 0, 60, 500, 0, { type: 'Line' }], ['panel', 0, 0, 100, 100], ['card', 50.4, 20, 50, 50], ['label', 80.8, 30, 20, 20], ['other', 150, 0, 100, 100], ['text', 150, 0, 100, 100, { type: 'TextBox' }]]);
      await tidy(p);
      t.eq(await at(p), { line: [0, 60], panel: [0, 0], card: [50.4, 20], label: [80.8, 30], other: [110, 0], text: [110, 0] }, 'a line and stacked labels');
      t.ok(/3 shapes moved with the shape under them\. 1 line stayed\.$/.test(await toast(p)), 'the message names both');
    }
  },
  {
    name: 'Tidy spaces the box you see',
    async run(t) {
      const p = await open(t);
      const boxes = [['turned', 0, 100, 100, 20, { rotation: 90 }], ['plain', 75, 62, 50, 100]];
      await put(p, boxes); // turned looks 20 wide and 100 tall, from 40, 60
      await tidy(p);
      t.eq(await at(p), { turned: [0, 100], plain: [70, 60] }, 'a turned label');
      await p.evaluate(() => { ST.state.edgeOutline = true; });
      await put(p, [['a', 40, 40, 50, 50, { line: { weight: 6, color: '#000000' } }], ['b', 110, 44, 50, 50, { line: { weight: 6, color: '#000000' } }]]);
      await tidy(p);
      t.eq(await at(p), { a: [40, 40], b: [106, 40] }, 'the gap is between outlines');
    }
  }
];

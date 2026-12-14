// Saved lists: every list saved in the presentation uses ST.library, and Share settings carries
// whatever lists register with it, including chart styles and animation presets.
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');
const font = { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false };

module.exports = [
  {
    name: 'Share settings lists every registered part in import order',
    async run(t) {
      const p = await t.open();
      const ids = await p.evaluate(() => ST._share.parts().map(x => x.id));
      t.eq(ids, ['textStyles', 'shapeStyles', 'tableStyles', 'chartStyles', 'colours', 'presets', 'animPresets'], 'parts');
    }
  },
  {
    name: 'a settings code carries chart styles and animation presets, and keeps text style links',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async (font) => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        ST._styles.set([{ id: 5, name: 'Body', font: font, applied: font }]);
        await ST._shapeStyles.put([{ id: 1, name: 'Card', props: { fillType: 'Solid', fillColor: '#0071E3', textStyleId: 5 }, applied: null }]);
        await ST._charts.put([{ id: 1, name: 'House', props: { gap: 50 } }, { id: 2, name: 'Bold', props: { gap: 20 } }]);
        ST._animate.setPresets([{ id: 'u1', name: 'Rise', s: { anKind: 'enter' } }]);
        await ST._colours.put([{ hex: '#123456', name: 'Brand' }]);
        const code = ST.settingsCode();
        const data = ST._share.decode(code);

        // A presentation that already has a different text style 1 and the same colour
        ST._styles.set([{ id: 1, name: 'Other', font: font, applied: font }]);
        await ST._shapeStyles.put([]);
        await ST._charts.put([{ id: 1, name: 'House', props: { gap: 99 } }]);
        ST._animate.setPresets([]);
        await ST._colours.put([{ hex: '#123456', name: 'Mine' }]);
        const summary = await ST._share.importData(data, ['textStyles', 'shapeStyles', 'chartStyles', 'colours', 'animPresets'], false);
        return {
          inCode: Object.keys(data).sort(),
          summary: summary.map(s => s[0] + ' ' + s[1].added + '/' + s[1].updated),
          text: ST._styles.get().map(s => s.id + ' ' + s.name),
          shapeLink: ST._shapeStyles.get()[0].props.textStyleId,
          charts: ST._charts.get().map(s => s.name + ' ' + s.props.gap),
          anim: ST._animate.presets().map(s => s.name + ' ' + s.s.anKind),
          colours: ST._colours.get().map(c => c.hex + ' ' + c.name)
        };
      }, font);
      t.eq(r.inCode, ['animPresets', 'chartStyles', 'colours', 'presets', 'shapeStyles', 'tableStyles', 'textStyles', 'v'], 'parts in the code');
      t.eq(r.summary, ['Text styles 1/0', 'Shape styles 1/0', 'Chart styles 1/1', 'Colours 0/0', 'Animation presets 1/0'], 'summary');
      t.eq(r.text, ['1 Other', '2 Body'], 'text styles');
      t.eq(r.shapeLink, 2, 'shape style points at the imported text style');
      t.eq(r.charts, ['House 50', 'Bold 20'], 'chart styles');
      t.eq(r.anim, ['Rise enter'], 'animation presets');
      t.eq(r.colours, ['#123456 Mine'], 'colours');
    }
  },
  {
    name: 'an older settings code without the new parts still imports',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async (font) => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        const data = { v: 1, textStyles: [{ id: 3, name: 'Lead', font: font }], colours: [{ hex: '#ABCDEF', name: 'Sky' }] };
        const code = ST._share.encode(data);
        const summary = await ST._share.importData(ST._share.decode(code), ['textStyles', 'colours', 'chartStyles'], true);
        return { summary: summary.map(s => s[0]), text: ST._styles.get().map(s => s.name), colours: ST._colours.get().map(c => c.hex) };
      }, font);
      t.eq(r, { summary: ['Text styles', 'Colours'], text: ['Lead'], colours: ['#ABCDEF'] });
    }
  },
  {
    name: 'saved lists use ST.library instead of reading and saving tags themselves',
    async run(t) {
      // Colours reads its list together with the theme in one PowerPoint run, and Snap saves
      // guides, not a list
      const ALLOWED = ['js/core.js', 'js/tools/colours.js', 'js/tools/snap.js'];
      const found = [];
      for (const d of ['js', 'js/tools']) for (const f of fs.readdirSync(path.join(ROOT, d)).filter(f => f.endsWith('.js'))) {
        const file = d + '/' + f;
        if (ALLOWED.includes(file)) continue;
        if (/ST\.tagStore\.(get|save)\(/.test(fs.readFileSync(path.join(ROOT, file), 'utf8'))) found.push(file);
      }
      t.eq(found, [], 'files reading or saving tags by hand');
    }
  }
];

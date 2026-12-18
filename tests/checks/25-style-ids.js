// Style ids: shapes and text keep the id of the style they use, so an id is never handed out twice,
// even after the style is deleted or the list is replaced by an import.
const font = require('../fixtures/text-style-font.json');
const card = (id, name) => ({ id, name, props: { fillType: 'Solid', fillColor: '#0071E3' }, applied: null });
const saved = 'window.__tags = ' + JSON.stringify({
  SLIDETOOLS_SHAPESTYLES_N: '1', SLIDETOOLS_SHAPESTYLES_0: JSON.stringify([card(1, 'Card')]), SLIDETOOLS_SHAPESTYLES_TOP: '5'
}) + ';';

module.exports = [
  {
    name: 'a deleted style id is not given to the next new style',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async ([a, b]) => {
        const part = ST._share.parts().find(x => x.id === 'shapeStyles').part;
        await part.ensure();
        await ST._shapeStyles.put([a, b]);
        await ST._shapeStyles.put([a]); // delete style 2
        return { next: part.nextId(), top: __m.presTags.SLIDETOOLS_SHAPESTYLES_TOP };
      }, [card(1, 'Card'), card(2, 'Note')]);
      t.eq(r, { next: 3, top: '2' });
    }
  },
  {
    name: 'the highest id is read back from the presentation',
    async run(t) {
      const p = await t.open({ before: saved });
      const next = await p.evaluate(async () => {
        const part = ST._share.parts().find(x => x.id === 'shapeStyles').part;
        await part.ensure();
        return part.nextId();
      });
      t.eq(next, 6);
    }
  },
  {
    name: 'Replace keeps the id of a style with the same name and drops the rest',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async ([a, b]) => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        await ST._shapeStyles.put([a, b]);
        const data = { v: 1, shapeStyles: [{ id: 7, name: 'Note', props: b.props }, { id: 8, name: 'Banner', props: b.props }] };
        const summary = await ST._share.importData(data, ['shapeStyles'], true);
        return { list: ST._shapeStyles.get().map(s => s.id + ' ' + s.name), summary: summary[0][1] };
      }, [card(1, 'Card'), card(2, 'Note')]);
      t.eq(r.list, ['2 Note', '3 Banner'], 'Note keeps id 2, Card goes, Banner gets a new id');
      t.eq(r.summary, { added: 1, updated: 1, full: 0 }, 'summary');
    }
  },
  {
    name: 'an import stops at 63 text styles instead of reusing colour codes',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async (font) => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        const have = []; for (let i = 1; i <= 62; i++) have.push({ id: i, name: 'S' + i, font, applied: font });
        await ST._styles.put(have);
        const data = { v: 1, textStyles: ['A', 'B', 'C'].map((n, i) => ({ id: i + 1, name: n, font })) };
        const summary = await ST._share.importData(data, ['textStyles'], false);
        return { ids: ST._styles.get().slice(-2).map(s => s.id), count: ST._styles.get().length, summary: summary[0][1] };
      }, font);
      t.eq(r, { ids: [62, 63], count: 63, summary: { added: 1, updated: 0, full: 2 } });
    }
  },
  {
    name: 'Replace near 63 text styles makes room by dropping the old ones first',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async (font) => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        const have = []; for (let i = 1; i <= 63; i++) have.push({ id: i, name: 'S' + i, font, applied: font });
        await ST._styles.put(have);
        const data = { v: 1, textStyles: ['A', 'B', 'C'].map((n, i) => ({ id: i + 1, name: n, font })) };
        const summary = await ST._share.importData(data, ['textStyles'], true);
        return { names: ST._styles.get().map(s => s.name), summary: summary[0][1] };
      }, font);
      t.eq(r, { names: ['A', 'B', 'C'], summary: { added: 3, updated: 0, full: 0 } });
    }
  },
  {
    name: 'presets added by one import get ids of their own',
    async run(t) {
      const p = await t.open();
      const ids = await p.evaluate(async () => {
        await Promise.all(ST._share.parts().map(x => x.part.ensure && x.part.ensure()));
        ST._animate.setPresets([]);
        const data = { v: 1, animPresets: [{ id: 'u1', name: 'Rise', s: { anKind: 'enter' } }, { id: 'u2', name: 'Fall', s: { anKind: 'exit' } }] };
        await ST._share.importData(data, ['animPresets'], false);
        return ST._animate.presets().map(x => x.id);
      });
      t.eq(new Set(ids).size, 2, 'two different ids');
    }
  }
];

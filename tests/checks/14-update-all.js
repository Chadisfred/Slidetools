// Update all in Text styles and Shape styles: a scan finds linked and lookalike text or shapes,
// the review lists them, and Update writes the chosen ones and links them, so a second scan
// finds nothing left to do.
const fs = require('fs');
const path = require('path');
const H = { name: 'Segoe UI', size: 28, color: '#0071E3', bold: true, italic: null, underline: null, allCaps: null, smallCaps: null, strikethrough: null, superscript: null, subscript: null };

// Reads the review the way a person sees it
const READ_REVIEW = (id) => {
  const el = document.getElementById(id);
  if (!el || el.hidden) return null;
  return {
    head: (el.querySelector('.group-label') || {}).textContent || '',
    groups: [...el.querySelectorAll('.review-group')].map(g => ({
      title: g.querySelector('.review-title').textContent,
      lines: [...g.querySelectorAll('.review-line')].map(l => l.textContent)
    }))
  };
};

module.exports = [
  {
    name: 'Text styles Update all finds lookalikes, applies them, and then finds nothing left',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'styles', noAutoOpen: true, levels: { styles: 3 } } });
      await p.evaluate((H) => {
        const font = Object.assign({}, H, { size: 30 });
        ST._styles.set([{ id: 1, name: 'Heading', font: font, applied: H }]);
      }, H);
      const c1 = await t.count(p, () => p.evaluate(() => document.getElementById('updateAll').click()), 800);
      const review = await p.evaluate(READ_REVIEW, 'styleReview');
      t.eq(review, { head: 'Update all, 3 slides checked', groups: [{ title: 'Heading', lines: ["3 pieces look like this style but aren't linked."] }] }, 'review');
      await p.evaluate(() => {
        const s = document.querySelector('#styleReview .look-choice'); s.value = 'full'; s.dispatchEvent(new Event('change'));
        document.querySelector('#styleReview .review-toggle').click();
      });
      t.eq(await p.evaluate(() => [...document.querySelectorAll('#styleReview .item-show')].map(b => b.textContent)), ['Slide 1: Quarterly results', 'Slide 2: Next steps', 'Slide 2: Green heading'], 'items');
      const c2 = await t.count(p, () => p.evaluate(() => document.getElementById('reviewGo').click()), 800);
      const after = await p.evaluate(() => ({
        toast: document.getElementById('toast').textContent,
        sizes: [__m.font(__m.slides[0].shapesArr[0].id).size, __m.font(__m.slides[1].shapesArr[0].id).size, __m.font(__m.slides[1].shapesArr[1].id).size],
        linked: ST._styles.classify(__m.font(__m.slides[0].shapesArr[0].id), ST._styles.parseTag(__m.slides[0].shapesArr[0].tagStore.SLIDETOOLS_USES || '')).kind,
        applied: ST._styles.get()[0].applied.size,
        reviewOpen: !document.getElementById('styleReview').hidden
      }));
      t.eq(after, { toast: 'Updated 3 pieces of text.', sizes: [30, 30, 30], linked: 'linked', applied: 30, reviewOpen: false }, 'after update');
      await p.evaluate(() => document.getElementById('updateAll').click()); await p.waitForTimeout(800);
      t.eq(await p.evaluate(() => document.getElementById('toast').textContent), 'Everything is up to date. No lookalikes found on 3 slides.', 'second scan');
      t.budget('text styles Update all scan: PowerPoint runs', c1.runs, 1);
      t.budget('text styles Update all, 3 pieces: syncs', c2.syncs, 6);
    }
  },
  {
    name: 'Shape styles Update all finds lookalike cards, applies them, and then finds nothing left',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'shapestyles', noAutoOpen: true, levels: { shapestyles: 3 } } });
      await p.evaluate(() => {
        const blank = {}; ['fillType', 'fillColor', 'fillTransparency', 'lineVisible', 'lineColor', 'lineWeight', 'lineDash'].forEach(k => { blank[k] = null; });
        const applied = Object.assign({}, blank, { fillType: 'Solid', fillColor: '#0071E3', lineVisible: true, lineColor: '#003366', lineWeight: 2 });
        ST._shapeStyles.set([{ id: 1, name: 'Card', props: Object.assign({}, applied, { fillColor: '#FF0000' }), applied: applied }]);
      });
      const c1 = await t.count(p, () => p.evaluate(() => document.getElementById('ssUpdate').click()), 800);
      const review = await p.evaluate(READ_REVIEW, 'ssReview');
      t.eq(review, { head: 'Update all, 3 slides checked', groups: [{ title: 'Card', lines: ["3 shapes look like this style but aren't linked."] }] }, 'review');
      await p.evaluate(() => {
        const s = document.querySelector('#ssReview .look-choice'); s.value = 'full'; s.dispatchEvent(new Event('change'));
        document.querySelector('#ssReview .review-toggle').click();
      });
      t.eq(await p.evaluate(() => [...document.querySelectorAll('#ssReview .item-show')].map(b => b.textContent)), ['Slide 1: placeholder #0071E3', 'Slide 2: shape #0071E3', 'Slide 3: shape #0071E3'], 'items');
      const c2 = await t.count(p, () => p.evaluate(() => document.getElementById('ssReviewGo').click()), 800);
      const after = await p.evaluate(() => ({
        toast: document.getElementById('toast').textContent,
        fills: ['101', '103', __m.slides[2].shapesArr[0].id].map(id => __m.byId(id).fill.foregroundColor),
        applied: ST._shapeStyles.get()[0].applied.fillColor
      }));
      t.eq(after, { toast: 'Updated 3 shapes.', fills: ['#FF0000', '#FF0000', '#FF0000'], applied: '#FF0000' }, 'after update');
      await p.evaluate(() => document.getElementById('ssUpdate').click()); await p.waitForTimeout(800);
      t.eq(await p.evaluate(() => document.getElementById('toast').textContent), 'Everything is up to date. No lookalikes found on 3 slides.', 'second scan');
      t.budget('shape styles Update all scan: PowerPoint runs', c1.runs, 1);
      t.budget('shape styles Update all, 3 shapes: syncs', c2.syncs, 4);
    }
  },
  {
    name: 'Update all review: Cancel closes it and changes nothing',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'styles', noAutoOpen: true, levels: { styles: 3 } } });
      await p.evaluate((H) => { ST._styles.set([{ id: 1, name: 'Heading', font: Object.assign({}, H, { size: 30 }), applied: H }]); }, H);
      await p.evaluate(() => document.getElementById('updateAll').click()); await p.waitForTimeout(800);
      await p.evaluate(() => document.getElementById('reviewCancel').click());
      t.eq(await p.evaluate(() => ({ open: !document.getElementById('styleReview').hidden, size: __m.font(__m.slides[0].shapesArr[0].id).size })), { open: false, size: 28 });
    }
  },
  {
    name: 'the Update all review is built only in js/review.js',
    async run(t) {
      const ROOT = path.join(__dirname, '..', '..'), found = [];
      for (const d of ['js', 'js/tools']) for (const f of fs.readdirSync(path.join(ROOT, d)).filter(f => f.endsWith('.js'))) {
        const file = d + '/' + f;
        if (file === 'js/review.js') continue;
        if (/review-group|look-choice|function confirmUpdate/.test(fs.readFileSync(path.join(ROOT, file), 'utf8'))) found.push(file);
      }
      t.eq(found, [], 'files with their own Update all review');
    }
  }
];

// Rebuilding a slide: media kept byte for byte, co-authoring changes stop the swap,
// one rebuild at a time, and plain messages for PowerPoint errors.
module.exports = [
  {
    name: 'rebuild safety',
    async run(t) {
      const p = await t.open({ deck: 'picture' });
      const r = await p.evaluate(async () => {
        var R = ST.rebuild, M = window.__m, out = {}, all = () => true;
        var orig = await ST.zip.readZip(ST.zip.b64ToBytes(window.__fixture), all);
        var media = orig.filter(f => !/\.(xml|rels)$/i.test(f.name));
        await PowerPoint.run(ctx => R.edit(ctx, doc => { doc.getElementsByTagNameNS(R.NS_P, 'cNvPr')[0].setAttribute('descr', 'changed'); return { count: 1 }; }));
        var back = await ST.zip.readZip(ST.zip.b64ToBytes(M.inserted[0].b64), all);
        out.media = media.length;
        out.sameMedia = media.every(m => { var f = back.filter(x => x.name === m.name)[0]; return f && f.bytes.length === m.bytes.length && f.bytes.every((v, i) => v === m.bytes[i]); });
        out.xmlChanged = back.filter(f => /slides\/slide\d+\.xml$/.test(f.name))[0].text.indexOf('descr="changed"') > 0;
        out.parts = back.length === orig.length;
        out.order = M.inserted.length + ' inserted, ' + M.deleted.length + ' deleted';
        // Someone else adds a shape while the slide is being updated
        var s0 = M.slides[0], loads = 0;
        s0.shapes = { items: [{ id: 'a', left: 1, top: 1, width: 10, height: 10 }], load: function () { loads++; if (loads === 2) this.items = this.items.concat([{ id: 'b', left: 5, top: 5, width: 5, height: 5 }]); } };
        var ins = M.inserted.length, del = M.deleted.length;
        try { await PowerPoint.run(ctx => R.edit(ctx, () => ({ count: 1 }))); out.coauthor = 'no error'; } catch (e) { out.coauthor = ST.errorText(e); }
        out.untouched = M.inserted.length === ins && M.deleted.length === del;
        // A second rebuild while one is running
        s0.shapes = { items: [], load: function () {} };
        var a = PowerPoint.run(ctx => R.edit(ctx, () => ({ count: 0 })));
        try { await PowerPoint.run(ctx => R.edit(ctx, () => ({ count: 0 }))); out.busy = 'no error'; } catch (e) { out.busy = ST.errorText(e); }
        await a; out.freeAfter = !R.isBusy();
        // An Office error
        var keep = s0.exportAsBase64; s0.exportAsBase64 = function () { throw { code: 'GeneralException', message: 'boom' }; };
        try { await PowerPoint.run(ctx => R.edit(ctx, () => ({ count: 1 }))); } catch (e) { out.officeErr = ST.errorText(e); }
        s0.exportAsBase64 = keep; out.freeAfterErr = !R.isBusy();
        var bytes = new Uint8Array(100001).map((_, i) => (i * 7919) & 255), s = ''; bytes.forEach(v => { s += String.fromCharCode(v); });
        out.b64 = R.bytesToB64(bytes) === btoa(s);
        return out;
      });
      t.eq(r, {
        media: 1, sameMedia: true, xmlChanged: true, parts: true, order: '1 inserted, 1 deleted',
        coauthor: 'Someone changed this slide while it was being updated. Nothing was changed. Try again.', untouched: true,
        busy: 'The slide is still being updated. Try again in a moment.', freeAfter: true,
        officeErr: 'PowerPoint couldn\'t update the slide, so nothing was changed. If someone else is editing this file, wait a moment and try again.', freeAfterErr: true,
        b64: true
      });
    }
  },
  {
    name: 'one rebuild costs one export and one insert',
    async run(t) {
      const p = await t.open({ deck: 'picture' });
      const c = await t.count(p, () => p.evaluate(() => PowerPoint.run(ctx => ST.rebuild.edit(ctx, doc => ({ count: 1 })))));
      t.budget('rebuild: slide exports', c.exports, 1);
      t.budget('rebuild: inserts', c.inserts, 1);
      t.budget('rebuild: syncs', c.syncs, 7);
    }
  }
];

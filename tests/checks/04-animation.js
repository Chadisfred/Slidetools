// Animation: an entrance, an emphasis and an exit stay together, and the same kind is replaced in place.
module.exports = [
  {
    name: 'effects of different kinds stay layered',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'animate', noAutoOpen: true } });
      await p.evaluate(() => { window.__m.sel = ['pic']; });
      const label = await p.evaluate(() => document.getElementById('anReplace').closest('.toggle').textContent.trim().slice(0, 21));
      t.eq(label, 'Replace the same kind', 'toggle label');
      const toasts = [];
      for (const preset of [{ anKind: 'entr', anFade: true, anMove: false }, { anKind: 'emph', anPulse: true, anPulseVal: '106' }, { anKind: 'exit', anFade: true, anMove: false }, { anKind: 'entr', anFade: true, anMove: true, anDur: '1' }]) {
        await p.evaluate(s => { Object.assign(ST.state, { anKeys: '' }, s); }, preset);
        await p.click('#anApply'); await p.waitForTimeout(700);
        toasts.push(await p.evaluate(() => (document.querySelector('.toast') || {}).textContent));
      }
      const kinds = await p.evaluate(async () => {
        var f = await ST.zip.readZip(ST.zip.b64ToBytes(window.__fixture), n => /slides\/slide\d+\.xml$/.test(n));
        var d = new DOMParser().parseFromString(f[0].text, 'application/xml');
        var id = [].filter.call(d.getElementsByTagNameNS(ST.rebuild.NS_P, 'cNvPr'), c => c.getAttribute('name') === 'Photo')[0].getAttribute('id');
        return ST.anim.kindsFor(d, id).join(',');
      });
      t.eq(kinds, 'entr,emph,exit', 'effects on the picture, in order');
      t.ok(/an entrance, an emphasis and an exit/.test(toasts[3]), 'last message lists all three kinds: ' + toasts[3]);
    }
  }
];

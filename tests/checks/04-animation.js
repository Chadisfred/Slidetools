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
  },
  {
    name: 'stagger, copied sets and captured presets keep their shapes together',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'layout', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        const NS = ST.rebuild.NS_P, A = ST.anim, spec = { kind: 'entr', fade: true, ease: 'power2.out', dur: 500 };
        const blank = () => new DOMParser().parseFromString('<p:sld xmlns:p="' + NS + '" xmlns:a="' + ST.rebuild.NS_A + '"><p:cSld><p:spTree/></p:cSld></p:sld>', 'application/xml');
        // Each click group as its effects, "spid start" in play order
        const groups = d => {
          const main = [].filter.call(d.getElementsByTagNameNS(NS, 'cTn'), c => c.getAttribute('nodeType') === 'mainSeq')[0];
          return [].filter.call(main.getElementsByTagNameNS(NS, 'childTnLst')[0].children, x => x.localName === 'par').map(g =>
            [].filter.call(g.getElementsByTagNameNS(NS, 'cTn'), c => c.hasAttribute('presetClass')).map(c => c.getElementsByTagNameNS(NS, 'spTgt')[0].getAttribute('spid') + ' ' + c.getAttribute('nodeType').replace('Effect', '')).join(', ')).join(' | ');
        };
        const out = {};
        // A has an entrance on click 1 and Z one on click 2. A new entrance on A and B replaces A's and puts B beside it.
        let d = blank();
        A.addEffects(d, spec, [{ spid: '2', start: 'click', delay: 0 }], true);
        A.addEffects(d, spec, [{ spid: '9', start: 'click', delay: 0 }], true);
        A.addEffects(d, spec, [{ spid: '2', start: 'click', delay: 0 }, { spid: '3', start: 'with', delay: 80 }], true);
        out.replaced = groups(d);
        // B has an entrance on click 1 and Z one on click 2. A (new), B and C: C plays with A, the first shape
        d = blank();
        A.addEffects(d, spec, [{ spid: '3', start: 'click', delay: 0 }], true);
        A.addEffects(d, spec, [{ spid: '9', start: 'click', delay: 0 }], true);
        A.addEffects(d, spec, [{ spid: '2', start: 'click', delay: 0 }, { spid: '3', start: 'with', delay: 80 }, { spid: '4', start: 'with', delay: 160 }], true);
        out.firstNew = groups(d);
        // A set copied from two shapes and pasted on three: shape k of the set goes to target k
        d = blank();
        A.addEffects(d, spec, [{ spid: '2', start: 'click', delay: 0 }, { spid: '3', start: 'with', delay: 80 }], false);
        const set = A.captureSet(d, ['2', '3']);
        A.addSet(d, set, [{ spid: '5' }, { spid: '6' }, { spid: '7' }]);
        out.pasted = groups(d);
        // A preset captured before 4.25.2 (placeholder __SPID__, no text flag) that builds by paragraph
        d = blank();
        A.addEffects(d, spec, [{ spid: '4', start: 'click', delay: 0 }], false);
        const fx = A.capture(d, '4')[0];
        out.placeholder = /__SPID__/.test(fx.xml) && !/__SPID_0__/.test(fx.xml);
        A.removeFor(d, ['4']);
        const old = { xml: fx.xml.replace('<p:spTgt spid="__SPID__"/>', '<p:spTgt spid="__SPID__"><p:txEl><p:pRg st="0" end="0"/></p:txEl></p:spTgt>'), start: 'click' };
        A.addCaptured(d, [old], [{ spid: '8', start: 'click', delay: 200, hasText: true }]);
        out.captured = groups(d);
        const bld = d.getElementsByTagNameNS(NS, 'bldP')[0];
        out.build = bld && bld.getAttribute('spid') + ' ' + bld.getAttribute('build');
        const fxCtn = [].filter.call(d.getElementsByTagNameNS(NS, 'cTn'), c => c.hasAttribute('presetClass'))[0];
        out.delay = fxCtn.getElementsByTagNameNS(NS, 'cond')[0].getAttribute('delay');
        return out;
      });
      t.eq(r.replaced, '2 click, 3 with | 9 click', 'B plays with A, not with Z');
      t.eq(r.firstNew, '3 click | 9 click | 2 click, 4 with', 'C plays with A, the first shape, when A is new');
      t.ok(r.placeholder, 'captured presets keep the placeholder older panels read');
      t.eq(r.pasted, '2 click, 3 with | 5 click, 6 with', 'pasted set keeps its shapes and starts');
      t.eq(r.captured, '8 click', 'old captured preset applies');
      t.eq(r.build, '8 p', 'paragraph effects build by paragraph');
      t.eq(r.delay, '200', 'first captured effect takes the job delay');
    }
  }
];

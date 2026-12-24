/* Assembly tool (id "assembly"): opens the assembly builder in a dialog, then places the drawing on the slide
   as one picture with its callouts as native PowerPoint shapes (text boxes, leaders with arrowheads, numbered
   circles and a key), grouped so the drawing and the callouts move apart. Text is set in points on the slide,
   whatever the drawing's scale. The assembly's settings go on both parts as shape tags, so anyone with the deck
   can open it again and replace it where it stands. Drawing code is in js/assembly.js, materials in js/assemblylib.js. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$, R = ST.rebuild;

  var defaults = { asPt: "14", asFit: "grid", asLast: "" };
  ST.addDefaults(defaults);

  var STORE = "slideToolsAssembly"; // what the dialog opens with, and the grid area it previews
  var MARGIN = 36; // points around the slide when the grid area isn't set
  var GROUP = "Assembly callouts", PICTURE = "Assembly drawing";
  // On both shapes: TAG holds { id, kind, pt, k, lay, size, mid, area, own, n }, TAG_0 to TAG_(n - 1) the settings in parts, as a tag holds a limited length
  var TAG = "SLIDETOOLS_ASSEMBLY", TAG_PART = 2000;
  var BOX = "items/id,items/name,items/left,items/top,items/width,items/height";

  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 3v18M9 3v18M15 3v18"/><path d="M9 6l6 3M9 10l6 3M9 14l6 3"/><path d="M19 8h2M19 14h2"/></svg>';

  var MARKUP =
    '<button class="btn primary" id="asOpen">Open builder</button>' +
    '<button class="btn" id="asEdit" title="Open the selected assembly in the builder">Edit selected assembly</button>' +
    '<div class="sublabel label-row">Text size' + ST.info("Callout text is set in points on the slide. The drawing is scaled to fit around it.", "About text size") + '</div>' +
    ST.ui.segHtml("asPt", [["12", "12 pt"], ["14", "14 pt"], ["18", "18 pt"]]) +
    '<div class="sublabel label-row">Place in' + ST.info("Grid area: the area set in Grid, or the slide less 0.5 in. Selected shape: fits the drawing in the shape's box and replaces the shape.", "About placing") + '</div>' +
    ST.ui.segHtml("asFit", [["grid", "Grid area"], ["selection", "Selected shape"]]) +
    '<button class="btn" id="asPlace" title="Place the last assembly again">Place last assembly</button>' +
    '<div class="help" id="asStatus"></div>';

  var dialog = null;

  function last() { return ST.readJson(ST.state.asLast, null); }

  // ---------- Native callouts ----------
  // fit: ST.assembly.fit's answer, at: the top left of the drawing's box on the slide. Returns { xml, next, box }.
  function calloutsXml(t, at, firstId) {
    var S = R.shapes, P2 = t.parts, k = t.k, id = firstId + 2, kids = [];
    var black = R.colourXml("#000000");
    var map = function (x, y) { var p = t.map(x, y); return [at.x + p[0], at.y + p[1]]; };
    var fs = ST.assembly.FS * t.ks * k, lead = ST.assembly.LEAD * t.ks * k;
    var bb = [Infinity, Infinity, -Infinity, -Infinity];
    var grow = function (x, y, w, h) { bb[0] = Math.min(bb[0], x); bb[1] = Math.min(bb[1], y); bb[2] = Math.max(bb[2], x + w); bb[3] = Math.max(bb[3], y + h); };
    var runs = function (lines, sz) { return lines.map(function (l, i) { return { t: l, sz: sz, c: black, br: i > 0 }; }); };
    var noInset = { l: 0, t: 0, r: 0, b: 0 };
    P2.labels.forEach(function (L, i) {
      var p = map(L.x, L.y), w = L.w * k * 1.08 + 2, h = L.h * k, x = L.right ? p[0] + L.w * k - w : p[0];
      kids.push(S.sp(id++, "Label " + (i + 1), { x: x, y: p[1], w: w, h: h }, { text: S.txBody([S.para(runs(L.lines, fs), { align: L.right ? "r" : "l", lead: lead })], noInset) }));
      grow(x, p[1], w, h);
    });
    P2.leaders.forEach(function (L, i) {
      var pts = L.pts.map(function (q) { return map(q[0], q[1]); });
      kids.push(S.freeform(id++, "Leader " + (i + 1), pts, L.head === "fill" ? { w: L.w * k, c: black, head: "triangle", headW: "med", headLen: "lg" } : { w: L.w * k, c: black, head: "arrow" }));
      pts.forEach(function (q) { grow(q[0], q[1], 0, 0); });
    });
    P2.circles.forEach(function (c) {
      var p = map(c.cx, c.cy), r = c.r * k;
      kids.push(S.sp(id++, "Callout " + c.n, { x: p[0] - r, y: p[1] - r, w: 2 * r, h: 2 * r }, { geom: "ellipse", fill: R.colourXml("#FFFFFF"), line: { w: c.w * k, c: black },
        text: S.txBody([S.para(runs([String(c.n)], c.fs * k), { align: "ctr" })], noInset, "ctr").replace('wrap="square"', 'wrap="none"') })); // 10 and up stay on one line
      grow(p[0] - r, p[1] - r, 2 * r, 2 * r);
    });
    if (P2.legend) {
      var L = P2.legend, p = map(L.x, L.y), w = L.w * k * 1.08 + 2, h = L.h * k;
      var paras = L.items.map(function (it) { return S.para(runs([it.n + ".\t" + it.lines[0]].concat(it.lines.slice(1)), fs), { hang: L.ind * k, lead: lead, spcAft: 3 * t.ks * k }); });
      kids.push(S.sp(id++, "Key", { x: p[0], y: p[1], w: w, h: h }, { text: S.txBody(paras, noInset) }));
      grow(p[0], p[1], w, h);
    }
    if (!kids.length) return { xml: "", next: id };
    var b = { x: bb[0], y: bb[1], w: bb[2] - bb[0], h: bb[3] - bb[1] };
    return { xml: S.group(firstId + 1, GROUP, b, kids), next: id, box: b };
  }

  // The drawing alone as PNG bytes, drawn three times the size it takes on the slide
  function png(svg, w, h) {
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () {
        var c = document.createElement("canvas"); c.width = Math.max(1, Math.round(w * 3)); c.height = Math.max(1, Math.round(h * 3));
        var g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
        resolve(ST.zip.b64ToBytes(c.toDataURL("image/png").split(",")[1]));
      };
      img.onerror = function () { reject(new Error("The drawing couldn't be turned into a picture.")); };
      img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
    });
  }

  // Where the assembly goes: the grid area, or the slide less a margin
  function gridBox(size) {
    var g = ST.grid && ST.grid.valid ? ST.grid : ST.calculate();
    if (g.valid && g.maxW > 0 && g.maxH > 0) {
      var x = g.left * PT, y = g.top * PT, w = g.maxW * PT, h = g.maxH * PT;
      // A grid set for a wider slide ends a margin before this one's edge
      if (x + w > size.w + 1) w = size.w - MARGIN - x;
      if (y + h > size.h + 1) h = size.h - MARGIN - y;
      if (w > 0 && h > 0) return { x: x, y: y, w: w, h: h };
    }
    return { x: MARGIN, y: MARGIN, w: size.w - 2 * MARGIN, h: size.h - 2 * MARGIN };
  }

  // ---------- Placing ----------
  // The template's body font, so the callouts match the deck's text ("" when the theme can't be read)
  function bodyFont(context) {
    return ST.theme.get(context).then(function (parts) { return ST.theme.fontsOf(parts).body || ""; }).catch(function () { return ""; });
  }

  function askSwap() { return ST.confirmSwap("place an assembly with native callouts"); }
  // An edit that couldn't be placed is offered as the last assembly, at the text size it was made in
  function sizeForLast(pt) { ST.state.asPt = String(pt); ST.save(); renderControls(); }
  // target: the placed assembly to replace, from edit(). Without one the assembly is added.
  function place(st, target, size) {
    if (!ST.needOffice() || !ST.require(R.supported(), "place an assembly", "1.8")) return;
    if (!st || !st.layers || !st.layers.length) { ST.toast("Build an assembly first: click Open builder.", true); return; }
    var pt = +(size || ST.state.asPt) || 14, fromSel = !target && ST.state.asFit === "selection", problem = "", made = null, fit = null;
    ST.run(function (context) {
      var sel = context.presentation.getSelectedShapes();
      sel.load(BOX);
      return context.sync().then(function () { return target ? find(context, target) : null; }).then(function (was) {
        if (target && !was) { sizeForLast(pt); ST.toast("The assembly you opened isn't on its slide any more. Click Place last assembly to add this one.", true); return null; }
        if (fromSel && sel.items.length !== 1) { ST.toast("Select one shape to place the assembly in, or choose Grid area.", true); return null; }
        // An edit asked before the builder opened
        return (target ? Promise.resolve(true) : askSwap()).then(function (ok) {
          if (!ok) return null;
          return bodyFont(context);
        }).then(function (font) {
          if (font === null || font === undefined) return null;
          var s = sel.items[0], st2 = Object.assign({}, st, { sel: -1, font: font || "" });
          // The shapes the assembly takes the place of
          var olds = was ? [was.picture, was.callouts].filter(Boolean) : fromSel ? [s] : [];
          // The fit is worked out before the slide is read, so the picture can be made first
          var pre = was ? target.size : fromSel ? { x: s.left, y: s.top, w: s.width, h: s.height } : null;
          var box0 = pre || gridBox({ w: 960, h: 540 });
          fit = was ? refit(st2, pt, was, target) : ST.assembly.fit(st2, box0.w, box0.h, pt);
          var bw = (fit.parts.body[2] - fit.parts.body[0]) * fit.k, bh = (fit.parts.body[3] - fit.parts.body[1]) * fit.k;
          // Plain paths cut to their layers, so Convert to Shape in PowerPoint keeps every line inside its layer
          var flat = ST.assembly.flatten(fit.parts.svg);
          return png(flat, bw, bh).then(function (bytes) {
            return R.edit(context, function (doc, extra) {
              var tree = doc.getElementsByTagNameNS(R.NS_P, "spTree")[0], box = box0;
              var els = R.matchShapes(doc, olds.map(function (o) { return { left: o.left, top: o.top, width: o.width, height: o.height, name: o.name, id: o.id }; }), ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"]);
              if (els.indexOf(null) >= 0) { problem = R.missText(); return { count: 0 }; }
              if (was && was.callouts && typed(els[olds.indexOf(was.callouts)]) !== target.text) {
                problem = "Callout text was changed on the slide while the builder was open, so nothing was replaced. Click Place last assembly to add the new one as well.";
                return { count: 0 };
              }
              if (!pre) {
                box = gridBox(ST.anim.slideSize(extra.files));
                if (Math.abs(box.w - box0.w) > 0.5 || Math.abs(box.h - box0.h) > 0.5) fit = ST.assembly.fit(st2, box.w, box.h, pt);
              }
              if (!was && !fit.fits) { problem = ST.assembly.noRoom(st2, box.w, box.h, pt); if (/Labels|Numbers/.test(problem)) problem += " Labels and Numbers are set in the builder."; return { count: 0 }; }
              var at = was ? spot(fit, was.mid, fit.box) : { x: box.x + (box.w - fit.w) / 2, y: box.y + (box.h - fit.h) / 2 };
              var b0 = fit.map(fit.parts.body[0], fit.parts.body[1]);
              var pb = { x: at.x + b0[0], y: at.y + b0[1], w: (fit.parts.body[2] - fit.parts.body[0]) * fit.k, h: (fit.parts.body[3] - fit.parts.body[1]) * fit.k };
              var first = Math.max(1, R.maxId(doc)) + 1;
              var pic = R.shapes.picture(first, PICTURE, pb, extra.addImage(bytes, "png"), extra.addImage(new TextEncoder().encode(flat), "svg"));
              var call = calloutsXml(fit, at, first);
              // Each part goes where the old one was in the stack. An edited part keeps its id, for its animation, and its alt text.
              var add = function (xml, kind) {
                if (!xml) return null;
                var node = doc.importNode(new DOMParser().parseFromString(xml, "application/xml").documentElement, true);
                var old = was && was[kind] ? els[olds.indexOf(was[kind])] : null, next = old || els[0];
                if (old) ["id", "descr", "title"].forEach(function (a) { var v = R.cNvPr(old).getAttribute(a); if (v) R.cNvPr(node).setAttribute(a, v); });
                if (next) next.parentNode.insertBefore(node, next); else tree.appendChild(node);
                return node;
              };
              add(pic, "picture");
              var group = add(call.xml, "callouts");
              made = { k: fit.scale || fit.k, lay: fit.lay, size: was ? was.size : 1, mid: was ? was.mid : [pb.x + pb.w / 2, pb.y + pb.h / 2], area: was ? was.area : [box.w, box.h, box.x, box.y], text: group ? typed(group) : "", spots: group ? spots(group) : [], boxes: { picture: pb, callouts: call.box } };
              els.forEach(function (el) { el.parentNode.removeChild(el); });
              return { count: 1 };
            });
          });
        }).then(function (res) {
          if (res === null || res === undefined) return;
          if (problem) { if (target) sizeForLast(pt); ST.toast(problem, true); return; }
          if (!res.count) { ST.toast("Couldn't place the assembly.", true); return; }
          if (was && !fit.fits) ST.toast("Updated the assembly, but its callouts don't fit the slide. Edit it again with a smaller text size or the other callout style.", true);
          else if (was && was.home && fit.box !== was.home) ST.toast("Updated the assembly, but it needs more room than the area it was placed in. Check that it covers nothing, or edit it again with a smaller text size.", true);
          else if (was && fit.k < fit.scale * 0.99) ST.toast("Updated the assembly. The drawing is smaller, so its callouts fit.");
          else if (was && was.callouts && was.resized) ST.toast("Updated the assembly. Its callouts are " + pt + " pt again, so check that they cover nothing.");
          else ST.toast(!was ? "Placed the assembly. Its callouts are grouped, so the drawing and the callouts move apart."
            : was.callouts ? "Updated the assembly." : "Updated the assembly and added its callouts. Delete any loose callouts left from before.");
          if (!res.slideId) return;
          return tagPlaced(context, res.slideId, st, pt, made);
        });
      });
    });
  }

  // ---------- Settings saved with a placed assembly ----------
  // The text in a callouts group, without spaces, to tell whether someone typed in it
  function typed(node) {
    return Array.prototype.map.call(node.getElementsByTagNameNS(R.NS_A, "t"), function (t) { return t.textContent; }).join("").replace(/\s/g, "");
  }
  // Where each callout is in its group, in percent of the group, so moving or resizing the whole group changes nothing
  function spots(group) {
    var x = R.kid(R.kid(group, R.NS_P, "grpSpPr"), R.NS_A, "xfrm"), off = R.kid(x, R.NS_A, "chOff"), ext = R.kid(x, R.NS_A, "chExt"), out = [];
    var at = function (el, name) { return +el.getAttribute(name) / R.EMU; };
    R.kids(group, R.NS_P).forEach(function (el) {
      var b = R.readBox(el);
      if (b && el.localName !== "grpSpPr") out.push(Math.round((b.left - at(off, "x")) / (at(ext, "cx") || 1) * 1000) / 10, Math.round((b.top - at(off, "y")) / (at(ext, "cy") || 1) * 1000) / 10);
    });
    return out;
  }
  // What an edited assembly was, as far as its scale goes
  function sort(st) { return [st.type, st.view === "plan", st.out === "drawing"].join(); }
  // An edited drawing keeps its scale and callout layout, also when it was resized on the slide. One of another sort takes
  // the scale it would have had, times the resizing, and so does one placed too small to read before 4.33.0. Where the
  // callouts then don't fit the area it was placed in, it goes down to half that at most, and after that the slide will do.
  // Adds scale, the scale asked for, so a later edit can go back to it, and box, where it fits.
  function refit(st, pt, was, target) {
    var A = ST.assembly, as = sort(st) === target.sort && was.k / was.size >= A.MIN, fresh = as && st.labels === target.labels ? null : A.fit(st, was.area[0], was.area[1], pt);
    var scale = as ? was.k : fresh.k * was.size, lay = fresh ? fresh.lay : was.lay || {}, fit;
    [was.home, target.size].filter(Boolean).some(function (box) {
      for (var k = scale; k > scale / 2; k *= 0.96) {
        fit = A.fit(st, box.w, box.h, pt, k, lay);
        fit.scale = scale; fit.box = box;
        if (fit.fits) return true;
      }
    });
    return fit;
  }
  // Where it goes: the middle of the drawing stays, moved only as far as it takes to keep the callouts in the box
  function spot(fit, mid, box) {
    var b = fit.parts.body, m = fit.map((b[0] + b[2]) / 2, (b[1] + b[3]) / 2);
    var hold = function (v, max) { return Math.max(0, Math.min(v, max)); };
    return { x: box.x + hold(mid[0] - m[0] - box.x, box.w - fit.w), y: box.y + hold(mid[1] - m[1] - box.y, box.h - fit.h) };
  }
  // Tags the two new shapes and selects the callouts. made: { k, lay, size, mid, area, text, spots, boxes } from place()
  function tagPlaced(context, slideId, st, pt, made) {
    var slide = context.presentation.slides.getItem(slideId), shapes = slide.shapes, hits = {};
    shapes.load(BOX);
    return context.sync().then(function () {
      var id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6), text = JSON.stringify({ st: st, text: made.text, spots: made.spots }), parts = [];
      for (var i = 0; i < text.length; i += TAG_PART) parts.push(text.slice(i, i + TAG_PART));
      [["picture", PICTURE], ["callouts", GROUP]].forEach(function (k) {
        var b = made.boxes[k[0]], off = function (s) { return Math.abs(s.left - b.x) + Math.abs(s.top - b.y) + Math.abs(s.width - b.w) + Math.abs(s.height - b.h); };
        // Another assembly on the slide has the same names, so the nearest box is the new one
        var s = b && shapes.items.filter(function (x) { return x.name === k[1]; }).sort(function (x, y) { return off(x) - off(y); })[0];
        if (!s) return;
        hits[k[0]] = s;
        s.tags.add(TAG, JSON.stringify({ id: id, kind: k[0], pt: pt, k: made.k, lay: made.lay, size: made.size, mid: made.mid, area: made.area, own: [s.left, s.top, s.width, s.height], n: parts.length }));
        parts.forEach(function (p, j) { s.tags.add(TAG + "_" + j, p); });
      });
      if (!hits.picture) throw new Error("The new shapes weren't found");
      return context.sync();
    }).catch(function (e) {
      if (window.console) console.error(e);
      ST.toast("Placed the assembly, but its settings couldn't be saved with it, so it can't be edited later.", true);
    }).then(function () {
      var hit = hits.callouts || hits.picture;
      if (hit) { slide.setSelectedShapes([hit.id]); return context.sync(); }
    }).catch(function () { /* placed, only not selected */ });
  }
  // The shapes that carry an assembly's tag: [{ shape, meta }]
  function tagged(context, items) {
    var tags = items.map(function (s) { var t = s.tags.getItemOrNullObject(TAG); t.load("value"); return t; });
    return context.sync().then(function () {
      return items.map(function (s, i) { return { shape: s, meta: tags[i].isNullObject ? null : ST.readJson(tags[i].value, null) }; }).filter(function (x) { return x.meta; });
    });
  }
  function moved(x) { return [x.shape.left - x.meta.own[0], x.shape.top - x.meta.own[1]]; }
  // Where a part says the middle of the drawing belongs now, its scale, and how far it was resized. It follows a part that was moved or
  // resized. The larger of the two factors, because a crop changes one side only.
  function now(x) {
    var s = x.shape, o = x.meta.own, kx = s.width / o[2], ky = s.height / o[3], by = Math.max(kx, ky);
    return { mid: [s.left + (x.meta.mid[0] - o[0]) * kx, s.top + (x.meta.mid[1] - o[1]) * ky], k: x.meta.k * by, size: x.meta.size * by };
  }
  // The two parts of an assembly, where it is and its scale, or null when it's gone. Goes to its slide first.
  // target: { id, slide, shapes: ids of the parts that are known, by: how far the selected part had moved }
  // apart: the callouts were moved away from the drawing.
  function find(context, target) {
    var deck = context.presentation.slides, shown = context.presentation.getSelectedSlides(), swap = R.lastSwap(), shapes = null;
    deck.load("items/id"); shown.load("items/id");
    return context.sync().then(function () {
      var byId = function (id) { return deck.items.filter(function (s) { return s.id === id; })[0]; };
      // Another tool may have replaced the slide since, which gives it a new id. Never guess: a duplicate slide holds the same assembly.
      var slide = byId(target.slide) || (swap && swap.from === target.slide && byId(swap.to));
      if (!slide) return [];
      if (!shown.items[0] || shown.items[0].id !== slide.id) context.presentation.setSelectedSlides([slide.id]);
      shapes = slide.shapes; shapes.load(BOX);
      return context.sync().then(function () { return tagged(context, shapes.items); });
    }).then(function (all) {
      // Copies on the slide have the same id, so a part is known by its shape id, or else by how far it moved
      all = all.filter(function (x) { return x.meta.id === target.id; });
      var known = function (x) { return target.shapes.indexOf(x.shape.id) >= 0; };
      var gap = function (x, by) { var m = moved(x); return Math.abs(m[0] - by[0]) + Math.abs(m[1] - by[1]); };
      var nearest = function (list, by) { return list.sort(function (x, y) { return known(y) - known(x) || gap(x, by) - gap(y, by); })[0]; };
      var x = nearest(all, target.by);
      if (!x) return null;
      // The other part, unless it belongs to a copy that is closer to it
      var mate = nearest(all.filter(function (o) {
        return o.meta.kind !== x.meta.kind && (known(o) || !all.some(function (q) { return q !== x && q.meta.kind === x.meta.kind && gap(o, moved(q)) < gap(o, moved(x)); }));
      }), moved(x));
      var p = x.meta.kind === "picture" ? x : mate, c = p === x ? mate : x, at = now(p || c), by = p && c ? now(c).mid : at.mid;
      // The area it was placed in still holds unless it was moved or resized since. Before 4.33.0 only its size was saved.
      var m = (p || c).meta, by0 = moved(p || c), a = m.area, resized = Math.abs(at.size / m.size - 1) >= 0.005, stayed = a.length > 2 && Math.abs(by0[0]) + Math.abs(by0[1]) < 1 && !resized;
      return { picture: p && p.shape, callouts: c && c.shape, mid: at.mid, k: at.k, size: at.size, resized: resized, lay: m.lay, area: stayed ? a : a.slice(0, 2), home: stayed ? { x: a[2], y: a[3], w: a[0], h: a[1] } : null, apart: Math.abs(by[0] - at.mid[0]) + Math.abs(by[1] - at.mid[1]) > 3 };
    });
  }

  // Opens the selected assembly in the builder
  function edit() {
    if (!ST.needOffice() || !ST.require(R.supported(), "edit an assembly", "1.8")) return;
    ST.run(function (context) {
      var sel = context.presentation.getSelectedShapes(), slides = context.presentation.getSelectedSlides();
      sel.load(BOX); slides.load("items/id");
      return context.sync().then(function () { return tagged(context, sel.items); }).then(function (hits) {
        var x = hits[0];
        if (!x) {
          ST.toast(sel.items.some(function (s) { return s.name === PICTURE || s.name === GROUP; })
            ? "This assembly was placed before settings were saved with it, so it can't be edited. Build it again."
            : "Select a placed assembly first, its drawing or its callouts. Ungroup it if it's in a larger group.", true);
          return;
        }
        if (hits.some(function (h, i) { return h.meta.id !== x.meta.id || (i && h.meta.kind === x.meta.kind); })) { ST.toast("Select one assembly at a time.", true); return; }
        var parts = [], target = { id: x.meta.id, slide: slides.items[0].id, shapes: hits.map(function (h) { return h.shape.id; }), by: moved(x) };
        for (var i = 0; i < x.meta.n; i++) { parts.push(x.shape.tags.getItemOrNullObject(TAG + "_" + i)); parts[i].load("value"); }
        return find(context, target).then(function (was) {
          var saved = ST.readJson(parts.map(function (p) { return p.isNullObject ? "" : p.value; }).join(""), null);
          if (!saved || !saved.st) { ST.toast("The settings saved with this assembly couldn't be read.", true); return; }
          var go = function () { askSwap().then(function (ok) { if (ok) open(Object.assign(saved.st, { mode: "edit" }), x.meta.pt, target); }); };
          target.shapes = [was.picture, was.callouts].filter(Boolean).map(function (s) { return s.id; });
          target.sort = sort(saved.st);
          target.labels = saved.st.labels;
          return R.read(context, function (doc, extra) {
            target.size = Object.assign({ x: 0, y: 0 }, ST.anim.slideSize(extra.files));
            var s = target.size;
            target.area = was.home || { x: MARGIN, y: MARGIN, w: s.w - 2 * MARGIN, h: s.h - 2 * MARGIN };
            if (!was.callouts) { go(); return; }
            var el = R.matchShapes(doc, [was.callouts], ["grpSp"])[0];
            if (!el) { ST.toast(R.missText(), true); return; }
            target.text = typed(el);
            var is = spots(el), put = saved.spots;
            if (target.text !== saved.text || was.apart || is.length !== put.length || is.some(function (v, i) { return Math.abs(v - put[i]) > 1; })) warnChanged(go); else go();
          });
        });
      });
    });
  }
  function warnChanged(go) {
    var s = ST.sheet("Callouts were changed", ST.html(
      '<p class="sheet-text">Someone typed in or moved the callouts on the slide. The builder doesn\'t have those changes, so placing the assembly again draws the callouts afresh. Copy any text you want to keep, then type it in the builder.</p>' +
      '<div class="btn-row"><button class="btn" id="asChangedCancel">Cancel</button><button class="btn primary" id="asChangedGo">Continue</button></div>'));
    $("asChangedCancel").addEventListener("click", s.close);
    $("asChangedGo").addEventListener("click", function () { s.close(); go(); });
  }

  // ---------- The builder dialog ----------
  // st and pt: what it starts with. target: the placed assembly it replaces, or nothing to add a new one
  function open(st, pt, target) {
    if (!ST.needOffice()) return;
    if (!ST.require(Office.context.requirements.isSetSupported("DialogApi", "1.1"), "open the assembly builder", "DialogApi 1.1")) return;
    try { localStorage.setItem(STORE, JSON.stringify({ st: st, pt: pt, font: ST.theme.fontsOf(ST.theme.cached()).body || "", area: target ? target.area : ST.state.asFit === "selection" ? null : gridBox({ w: 960, h: 540 }) })); } catch (e) { /* the dialog starts fresh */ }
    var url = location.href.replace(/[^/]*([?#].*)?$/, "") + "assembly.html?v=" + encodeURIComponent(ST.version || "");
    Office.context.ui.displayDialogAsync(url, { height: 88, width: 86, displayInIframe: false }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { ST.toast("The builder couldn't open: " + ST.reason(r.error), true); return; }
      dialog = r.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
        var msg = ST.readJson(arg.message, {});
        if (msg.type === "place" && msg.st) {
          ST.state.asLast = JSON.stringify(msg.st); if (msg.pt && !target) ST.state.asPt = String(msg.pt); ST.save(); renderControls();
          close(); place(msg.st, target, msg.pt);
        } else if (msg.type === "close") close();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, function () { dialog = null; });
    });
  }
  function close() { if (dialog) { try { dialog.close(); } catch (e) { /* already closed */ } dialog = null; } }

  function renderControls() {
    ST.ui.mark($("asPt"), ST.state.asPt);
    ST.ui.mark($("asFit"), ST.state.asFit);
    var l = last();
    $("asPlace").disabled = !l;
    $("asStatus").textContent = l ? "Last assembly: " + l.layers.length + " layers, " + (l.type || "wall") + (l.view === "plan" ? ", plan" : ", section") : "Build an assembly, then it goes on the slide you're on.";
  }

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ST.ui.onSeg($("asPt"), function (v) { ST.state.asPt = v; ST.save(); renderControls(); });
    ST.ui.onSeg($("asFit"), function (v) { ST.state.asFit = v; ST.save(); renderControls(); });
    $("asOpen").addEventListener("click", function () { open(last(), ST.state.asPt); });
    $("asEdit").addEventListener("click", edit);
    $("asPlace").addEventListener("click", function () { place(last()); });
    ST.on("reset", renderControls);
    renderControls();
  }

  ST.registerTool({
    id: "assembly",
    title: "Assembly",
    icon: ICON,
    levels: [1],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Builds a wall, floor or roof section and places it with native, editable callouts.", steps: ["Click Open builder.", "Answer the questions, or edit the layers.", "Click Place on slide.", "To change it later, select it and click Edit selected assembly."] },
    build: build
  });

  // Exposed for testing only
  ST._assembly = { place: place, edit: edit, find: find, calloutsXml: calloutsXml, gridBox: gridBox };
})();

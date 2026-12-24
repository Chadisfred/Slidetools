/* Size tool (id "resize"): set sizes and positions with formulas, lock aspect, resize several
   shapes as one, reference point, match sizes and crop pictures. The reference point is shared with Copies. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$, R = ST.rebuild;
  var MAX_RECENT = 6;

  var defaults = { resW: "", resH: "", resX: "", resY: "", lockAspect: false, asOne: false, anchor: 0, matchSides: "both", cropPictures: true };
  ST.addDefaults(defaults);
  ST.addDefaults({ recentFormulas: [] });

  // Lucide icon "scaling" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" /><path d="M14 15H9v-5" /><path d="M16 3h5v5" /><path d="M21 3 9 15" /></svg>';
  var ANCHOR_NAMES = ["top left", "top", "top right", "left", "centre", "right", "bottom left", "bottom", "bottom right"];

  var MARKUP =
    '<div class="row">' +
      '<label class="field"><span class="label-row">Width' + ST.info("Numbers or formulas. <code>g</code> grid spacing, <code>col</code> column width, <code>row</code> row height, <code>gap</code>, <code>w</code> and <code>h</code> the current size. Examples: <code>2col+gap</code>, <code>10g</code>, <code>*2</code>. Plain numbers are inches, or steps of g with Plain numbers are steps of g in the settings menu. <code>in</code>, <code>pt</code>, <code>cm</code> and <code>mm</code> always work.", "About formulas") + '</span><input type="text" id="resW" placeholder="e.g. 2col+gap"></label>' +
      '<label class="field">Height<input type="text" id="resH" placeholder="e.g. 10g"></label>' +
    '</div>' +
    '<div class="calc" id="calc" data-min="2"></div>' +
    '<div class="inline" data-min="2"><div class="row">' +
      '<label class="field"><span class="label-row">X' + ST.info("Where the reference point goes, from the top left corner of the slide. Several shapes move together as one. Takes the same formulas, and <code>x</code> in X or <code>y</code> in Y is where the point is now: <code>x-g</code> moves left one step, <code>+g</code> moves right. <code>-g</code> alone is a place off the slide.", "About position") + '</span><input type="text" id="resX" placeholder="e.g. 2g"></label>' +
      '<label class="field">Y<input type="text" id="resY" placeholder="e.g. y+g"></label>' +
    '</div><button class="btn" id="resMove" title="Move the selection to X and Y">Move</button></div>' +
    '<div class="calc" id="moveCalc" data-min="2"></div>' +
    '<div class="toggle" data-min="2">Lock aspect ratio<label class="switch"><input type="checkbox" id="lockAspect"><span></span></label></div>' +
    '<div class="toggle" data-min="2"><span class="label-row">Resize as one' + ST.info("The selection scales together like one drawing, in proportion, and keeps its arrangement. Text scales with it. Outlines keep their weight. Type a width or a height for the whole selection. <code>w</code> and <code>h</code> are its size now, so <code>w/2</code> halves it.", "About Resize as one") + '</span><label class="switch"><input type="checkbox" id="asOne" aria-label="Resize as one"><span></span></label></div>' +
    '<div class="anchor-row" data-min="2"><span class="anchor-text"><span class="label-row">Reference point' + ST.info("The point that stays still when shapes are resized, matched or scaled, the point X and Y place, and the point copies rotate and reflect around. Size and Copies share it.", "About the reference point") + '</span><b id="anchorName"></b></span><div class="anchor" id="anchor"></div></div>' +
    '<div class="btn-row res-actions">' +
      '<button class="btn" id="useSel" data-min="2" title="Copy the selection\'s size and position into the boxes">Use selection</button>' +
      '<button class="btn primary" id="resize">Resize</button>' +
    '</div>' +
    '<div class="group-label" data-min="2">Match size to</div>' +
    '<div class="seg seg3" id="matchSides" data-min="2"></div>' +
    '<div class="btn-row" data-min="2">' +
      '<button class="btn small" id="matchLarge">Largest</button>' +
      '<button class="btn small" id="matchSmall">Smallest</button>' +
    '</div>' +
    '<div class="group-label" data-min="3">Recent formulas</div>' +
    '<div class="mini-chips" id="recent" data-min="3"></div>';

  function anchorFactors() {
    var a = ST.state.anchor || 0;
    return { x: (a % 3) / 2, y: Math.floor(a / 3) / 2 };
  }

  // Sets a shape's size, keeping the chosen anchor point still.
  function applySize(s, nw, nh) {
    var f = anchorFactors();
    if (nw !== null) { s.left = s.left + (s.width - nw) * f.x; s.width = nw; }
    if (nh !== null) { s.top = s.top + (s.height - nh) * f.y; s.height = nh; }
  }

  // A line has no area: its type says so, or one side is 0.
  function isLine(s) { return s.type === "Line" || s.width === 0 || s.height === 0; }
  function lengthOf(s) { return Math.sqrt(s.width * s.width + s.height * s.height); }
  // New width and height that give a line this length, keeping its direction.
  function lineSize(s, len) { var now = lengthOf(s); return [s.width * len / now, s.height * len / now]; }
  // The frame a resize would give, without touching the shape.
  function frameFor(s, nw, nh) { var b = { left: s.left, top: s.top, width: s.width, height: s.height }; applySize(b, nw, nh); return b; }
  // What ST.crop.resize needs for a picture. Kept in proportion, the box that was typed leads.
  function picturePlan(s, nw, nh) {
    var w = nw === null ? s.width : nw, h = nh === null ? s.height : nh;
    return { shape: s, frame: frameFor(s, w, h), keep: nw !== null ? frameFor(s, w, s.height * w / s.width) : frameFor(s, s.width * h / s.height, h), anchor: anchorFactors() };
  }

  // A formula in the X or Y box. at: where the reference point is now, in inches. Each box knows only
  // its own name, x or y, which ST.evalLength then reads as a length.
  function evalPlace(text, vars, own, at) {
    vars[own] = at;
    var v = ST.evalLength(text, vars, own);
    delete vars[own];
    return v;
  }
  // A place to put in the X or Y box. Rounded only when that moves nothing, so the same numbers
  // on the next slide put a drawing on exactly the same spot. In inches also when plain numbers are
  // steps of g, so the place stays put when the grid changes.
  function placeValue(inches) {
    var short = ST.nice(inches);
    return (Math.abs(short - inches) < 0.0001 ? short : ST.exact(inches)) + (ST.lengthOpts() ? "in" : "");
  }
  function updateMoveCalc() {
    var parts = [], tips = [], bad = false;
    [["resX", "X", "x"], ["resY", "Y", "y"]].forEach(function (f) {
      var text = String(ST.state[f[0]] || "").trim();
      if (!text) return;
      var v = ST.evalLength(text, ST.formulaVars(), f[2]);
      if (v !== null) { parts.push(f[1] + " = " + ST.lenText(v)); tips.push(ST.lenAlt(v)); }
      else if (evalPlace(text, ST.formulaVars(2, 3), f[2], 5) === null) { parts.push(f[1] + ": check the formula"); bad = true; }
      // Worked out on Move, which reads the turn and outline of the shapes
      else parts.push(f[1] + ": from the selection");
    });
    var calc = $("moveCalc");
    ST.readout(calc, parts.join("   "));
    calc.title = tips.join("   ");
    calc.className = bad ? "calc bad" : "calc";
  }

  function updateCalc() {
    updateMoveCalc();
    var parts = [], tips = [], bad = false, sel = ST.selection, gFirst = !!ST.lengthOpts(), one = !!ST.state.asOne, many = one && sel.count > 1;
    [["resW", "Width", "w"], ["resH", "Height", "h"]].forEach(function (f) {
      var text = ST.state[f[0]];
      if (!text || !String(text).trim()) return;
      var line = !one && sel.count && sel.line ? Math.sqrt(sel.w * sel.w + sel.h * sel.h) : 0;
      var v = ST.evalLength(text, line ? ST.formulaVars(line, line) : ST.formulaVars(sel.count && !many ? sel.w : undefined, sel.count && !many ? sel.h : undefined), f[2]);
      // Worked out on Resize, which reads the whole selection
      if (v === null && many && ST.evalLength(text, ST.formulaVars(2, 3), f[2]) > 0) { parts.push(f[1] + ": from the selection"); return; }
      if (v === null || v <= 0) { parts.push(f[1] + ": check the formula"); bad = true; }
      else { parts.push((line ? "Length" : f[1]) + " = " + ST.lenText(v) + (gFirst ? "" : " (" + ST.gText(v) + ")")); tips.push(ST.lenAlt(v)); }
    });
    // Nothing typed: show the first shape's size, or a line's length. One shape's size is already in the ruler
    if (!parts.length && !many && (sel.count > 1 || (sel.count && sel.line))) {
      var len = Math.sqrt(sel.w * sel.w + sel.h * sel.h);
      if (gFirst) {
        parts.push(sel.line ? "Selected: " + ST.gText(len) + " long" : "Selected: " + ST.gText(sel.w) + " x " + ST.gText(sel.h));
        tips.push(sel.line ? ST.inText(len) + " long" : ST.nice(sel.w) + " x " + ST.nice(sel.h) + " in");
      } else {
        parts.push(sel.line ? "Selected: " + ST.nice(len) + " in long (" + ST.gText(len) + ")"
          : "Selected: " + ST.nice(sel.w) + " x " + ST.nice(sel.h) + " in (" + ST.gText(sel.w) + " x " + ST.gText(sel.h) + ")");
      }
    }
    var calc = $("calc");
    ST.readout(calc, parts.join("   "));
    if (calc) calc.title = gFirst ? tips.join("   ") : "";
    // A problem shows at every level, so the reason is visible before clicking Resize
    if (bad) calc.removeAttribute("data-min"); else calc.setAttribute("data-min", "2");
    calc.className = bad ? "calc bad" : "calc";
  }

  // Reference point grids. Size and Copies each show one, and both set the same value.
  var anchorGrids = [];
  ST.anchorGrid = function (gridId, nameId) {
    var el = $(gridId);
    ANCHOR_NAMES.forEach(function (name, i) {
      var b = document.createElement("button");
      b.title = "Use the " + name + " as the reference point";
      b.setAttribute("aria-label", b.title);
      b.addEventListener("click", function () {
        ST.state.anchor = i;
        if (placed) showPlace(placed.box, placed.resX === ST.state.resX, placed.resY === ST.state.resY);
        ST.changed(); renderAnchor();
      });
      el.appendChild(b);
    });
    anchorGrids.push([gridId, nameId]);
    renderAnchor();
  };
  function renderAnchor() {
    anchorGrids.forEach(function (g) {
      Array.prototype.forEach.call($(g[0]).children, function (b, i) { b.classList.toggle("on", i === (ST.state.anchor || 0)); });
      $(g[1]).textContent = ANCHOR_NAMES[ST.state.anchor || 0];
    });
  }

  function renderRecent() {
    var el = $("recent"), list = ST.state.recentFormulas || [];
    el.innerHTML = "";
    if (!list.length) {
      el.appendChild(Object.assign(document.createElement("span"), { className: "muted-note", textContent: "Formulas you resize with will appear here." }));
      return;
    }
    list.forEach(function (r) {
      var b = document.createElement("button");
      b.className = "mini-chip";
      b.textContent = (r.w ? "W " + r.w : "") + (r.w && r.h ? "   " : "") + (r.h ? "H " + r.h : "");
      b.title = "Put this back in the boxes";
      b.addEventListener("click", function () {
        ST.state.resW = r.w || ""; ST.state.resH = r.h || "";
        $("resW").value = ST.state.resW; $("resH").value = ST.state.resH;
        ST.changed();
      });
      el.appendChild(b);
    });
  }

  function remember(w, h) {
    if (!w && !h) return;
    var list = (ST.state.recentFormulas || []).filter(function (r) { return !(r.w === w && r.h === h); });
    list.unshift({ w: w, h: h });
    ST.state.recentFormulas = list.slice(0, MAX_RECENT);
    renderRecent();
  }

  // Runs task(context, boxes, all): each selected shape as the box you see, as in Position, and the box around them all
  function withPlaces(task) {
    ST.withSelection(ST.edges.props(["id", "name", "type", "left", "top", "width", "height"]), function (context, items) {
      return ST.edges.wrap(context, items, null, { turns: true }).then(function (boxes) {
        var low = function (k) { return Math.min.apply(null, boxes.map(function (b) { return b[k]; })); };
        var high = function (k, size) { return Math.max.apply(null, boxes.map(function (b) { return b[k] + b[size]; })); };
        var l = low("left"), t = low("top");
        return task(context, boxes, { left: l, top: t, width: high("left", "width") - l, height: high("top", "height") - t });
      });
    });
  }
  // Where the reference point of a box is, in points
  function anchorOf(box) { var f = anchorFactors(); return { x: box.left + box.width * f.x, y: box.top + box.height * f.y }; }
  function fill(key, text) { ST.state[key] = text; $(key).value = text; }

  // The box that X and Y were last read from, with what they showed, so a new reference point can
  // show the same place while they still show it
  var placed = null;
  function showPlace(box, doX, doY) {
    var at = anchorOf(box);
    if (doX) fill("resX", placeValue(at.x / PT));
    if (doY) fill("resY", placeValue(at.y / PT));
    placed = { box: box, resX: doX && ST.state.resX, resY: doY && ST.state.resY };
  }

  function useSelection() {
    withPlaces(function (context, boxes, all) {
      if (ST.state.asOne) {
        fill("resW", all.width > 0 ? ST.lenValue(all.width / PT) : "");
        fill("resH", all.height > 0 ? ST.lenValue(all.height / PT) : "");
        showPlace(all, true, true);
        ST.changed();
        ST.toast("Copied the size and place" + (boxes.length > 1 ? " of " + boxes.length + " shapes as one." : "."));
        return;
      }
      var s = boxes[0].shape || boxes[0], one = boxes.length === 1;
      return ST.crop.pictureFlags(context, [s]).then(function (isPic) {
        // The size as Resize sets it: by the shape's own sides, with the outline when that is measured.
        // Several shapes have no one size, and the first one's would squash a drawing on Resize.
        var edge = isPic[0] ? 0 : 2 * (boxes[0].inset || 0), line = isLine(s) && !isPic[0];
        fill("resW", one ? ST.lenValue(line ? lengthOf(s) / PT : (s.width + edge) / PT) : "");
        fill("resH", one && !line ? ST.lenValue((s.height + edge) / PT) : "");
        showPlace(all, true, true);
        ST.changed();
        ST.toast(one ? "Copied the size and place." : "Copied the place of " + boxes.length + " shapes.");
      });
    });
  }

  // Use selection fills in five decimals, too long for a Recent actions button
  function brief(text) { return text.replace(/\d*\.\d{4,}/g, function (n) { return ST.nice(+n); }); }

  // Moves the selection as one, so its reference point lands on X and Y. over: { x, y } as in resizeSelection.
  function moveSelection(doX, doY, over) {
    if (!ST.needOffice()) return;
    ST.calculate();
    var xText = doX ? String(over ? over.x : ST.state.resX || "").trim() : "", yText = doY ? String(over ? over.y : ST.state.resY || "").trim() : "";
    if (!xText && !yText) { ST.toast("Type an X or Y first.", true); return; }
    ST.setRepeat("Move" + (xText ? " X " + brief(xText) : "") + (yText ? " Y " + brief(yText) : ""), function () { moveSelection(!!xText, !!yText, { x: xText, y: yText }); });
    withPlaces(function (context, boxes, all) {
      var at = anchorOf(all), vars = ST.formulaVars(all.width / PT, all.height / PT);
      var x = xText ? evalPlace(xText, vars, "x", at.x / PT) : at.x / PT;
      var y = yText ? evalPlace(yText, vars, "y", at.y / PT) : at.y / PT;
      if (x === null || y === null) { ST.toast("That formula couldn't be worked out.", true); return; }
      var dx = x * PT - at.x, dy = y * PT - at.y, still = Math.abs(dx) < 0.01 && Math.abs(dy) < 0.01;
      boxes.forEach(function (b) {
        if (xText) b.left += dx;
        if (yText) b.top += dy;
      });
      return context.sync().then(function () {
        showPlace({ left: all.left + dx, top: all.top + dy, width: all.width, height: all.height }, !!xText, !!yText);
        ST.changed();
        ST.toast(still ? "Already there." : "Moved " + ST.plural(boxes.length, "shape") + (boxes.length > 1 ? " together." : "."));
        ST.refreshSelection();
      });
    });
  }

  // over: { w, h } formula texts to use instead of the boxes (Repeat passes the original ones).
  function resizeSelection(doW, doH, over) {
    if (!ST.needOffice()) return;
    ST.calculate();
    var lock = !!ST.state.lockAspect;
    var wText = String(over ? over.w : ST.state.resW || "").trim(), hText = String(over ? over.h : ST.state.resH || "").trim();
    doW = doW && !!wText;
    doH = doH && !!hText;
    if (lock && doW && doH) doH = false; // width leads when the lock is on
    if (!doW && !doH) { ST.toast("Type a width or height first.", true); return; }
    var lineText = doW ? wText : hText; // a line's length comes from whichever box is used
    var rw = doW ? wText : "", rh = doH ? hText : "";
    ST.setRepeat("Resize" + (rw ? " W " + brief(rw) : "") + (rh ? " H " + brief(rh) : ""), function () { resizeSelection(!!rw, !!rh, { w: rw, h: rh }); });
    ST.withSelection(["id", "name", "type", "left", "top", "width", "height"], function (context, items) {
      return ST.crop.pictureFlags(context, items).then(function (isPic) {
        return ST.edges.wrap(context, items, isPic).then(function (boxes) { items = boxes; return isPic; });
      }).then(function (isPic) {
        var updates = [], pics = [], lines = 0, skipped = 0, firstW = null, firstH = null;
        for (var i = 0; i < items.length; i++) {
          var s = items[i];
          if (isLine(s) && !isPic[i]) {
            var len = lengthOf(s);
            if (!(len > 0)) { skipped++; continue; }
            var L = ST.evalLength(lineText, ST.formulaVars(len / PT, len / PT), "w");
            if (!(L > 0)) { ST.toast("That formula couldn't be worked out.", true); return; }
            var ls = lineSize(s, L * PT);
            updates.push([s, ls[0], ls[1]]); lines++;
            if (firstW === null) firstW = L;
            continue;
          }
          var vars = ST.formulaVars(s.width / PT, s.height / PT);
          var nw = doW ? ST.evalLength(wText, vars, "w") : null;
          var nh = doH ? ST.evalLength(hText, vars, "h") : null;
          if ((doW && !(nw > 0)) || (doH && !(nh > 0))) { ST.toast("That formula couldn't be worked out.", true); return; }
          if (nw !== null) nw *= PT;
          if (nh !== null) nh *= PT;
          if (lock && nw !== null) nh = s.height * nw / s.width;
          if (lock && nh !== null && nw === null) nw = s.width * nh / s.height;
          if (firstW === null && firstH === null) { firstW = doW ? nw / PT : null; firstH = doH ? nh / PT : null; }
          if (isPic[i]) pics.push(picturePlan(s, nw, nh));
          else updates.push([s, nw, nh]);
        }
        if (!updates.length && !pics.length) { ST.toast(skipped ? "Those lines have no length to scale." : "Select the shapes on your slide first.", true); return; }
        updates.forEach(function (u) { applySize(u[0], u[1], u[2]); });
        return context.sync().then(function () { return ST.crop.resize(context, pics); }).then(function (r) {
          remember(doW ? wText : "", doH ? hText : "");
          if (doW && firstW !== null) { ST.state.resW = ST.lenValue(firstW); $("resW").value = ST.state.resW; }
          if (doH && firstH !== null) { ST.state.resH = ST.lenValue(firstH); $("resH").value = ST.state.resH; }
          ST.changed();
          var plain = updates.length + r.resized;
          var msg = (plain ? "Resized " + ST.plural(plain, "shape") + (lines ? " (" + ST.plural(lines, "line") + " by length)" : "") + "." : "") + r.text;
          if (skipped) msg += " Skipped " + ST.plural(skipped, "line") + " with no length.";
          ST.toast(msg.trim(), r.failed);
          ST.refreshSelection();
        });
      });
    });
  }

  // ---------- Resize as one ----------
  // PowerPoint scales the shapes in a group but not their text, and add-ins can't set line spacing or
  // the text of a group's shapes in one go. So a selection with text is scaled in the slide XML.
  // A size in the XML, times k, in whole units
  function times(el, names, k) { names.forEach(function (n) { if (el.hasAttribute(n)) el.setAttribute(n, Math.round(el.getAttribute(n) * k)); }); }
  function each(el, ns, name, fn) { Array.prototype.slice.call(el.getElementsByTagNameNS(ns, name)).forEach(fn); }
  function fileDoc(extra, name) { var f = extra.files.filter(function (x) { return x.name === name; })[0]; return f && f.text ? new DOMParser().parseFromString(f.text, "application/xml") : null; }
  // Where a shape's text takes what it doesn't say itself: { bodies, lists }, nearest first. A placeholder
  // looks to the one like it on the layout, then on the master. Everything ends at the presentation.
  function textSources(sp, extra) {
    var out = { bodies: [], lists: [] }, name = extra.partName, ph = sp.localName === "sp" && sp.getElementsByTagNameNS(R.NS_P, "ph")[0];
    var add = function (tx) { var b = tx && R.kid(tx, R.NS_A, "bodyPr"), l = tx && R.kid(tx, R.NS_A, "lstStyle"); if (b) out.bodies.push(b); if (l) out.lists.push(l); };
    add(R.kid(sp, sp.namespaceURI, "txBody"));
    if (ph) {
      var kind = function (e) { var t = e.getAttribute("type") || "body"; return t === "ctrTitle" ? "title" : t === "subTitle" || t === "obj" ? "body" : t; };
      var type = kind(ph), idx = ph.getAttribute("idx");
      ["slideLayout", "slideMaster"].forEach(function (part) {
        var rels = (extra.files.filter(function (f) { return f.name === R.relsPath(name); })[0] || {}).text;
        var rel = rels && R.relations(rels).filter(function (r) { return r.type.slice(-part.length) === part; })[0], doc;
        if (!rel) return;
        name = R.resolvePath(name, rel.target); doc = fileDoc(extra, name);
        if (!doc) return;
        var all = Array.prototype.slice.call(doc.getElementsByTagNameNS(R.NS_P, "ph"));
        var like = part === "slideLayout" && idx && all.filter(function (e) { return e.getAttribute("idx") === idx; })[0] || all.filter(function (e) { return kind(e) === type; })[0];
        if (like) add(R.kid(like.parentNode.parentNode.parentNode, R.NS_P, "txBody"));
        var list = doc.getElementsByTagNameNS(R.NS_P, type === "title" ? "titleStyle" : type === "body" ? "bodyStyle" : "otherStyle")[0];
        if (list) out.lists.push(list);
      });
    }
    var deck = fileDoc(extra, "ppt/presentation.xml"), base = deck && deck.getElementsByTagNameNS(R.NS_P, "defaultTextStyle")[0];
    if (base) out.lists.push(base);
    return out;
  }
  // Scales the text of one shape or table cell: sizes, spacing, indents and margins. Returns its smallest
  // size in points. What comes from the layout or the deck is written on the text first.
  function scaleText(tx, k, src) {
    var doc = tx.ownerDocument, least = Infinity, body = R.kid(tx, R.NS_A, "bodyPr"), fit = body && R.kid(body, R.NS_A, "normAutofit");
    var shrunk = fit ? (+fit.getAttribute("fontScale") || 100000) / 100000 : 1;
    if (body && tx.namespaceURI === R.NS_P) [["lIns", 91440], ["tIns", 45720], ["rIns", 91440], ["bIns", 45720]].forEach(function (d) {
      var from = src.bodies.filter(function (b) { return b.hasAttribute(d[0]); })[0];
      body.setAttribute(d[0], from ? from.getAttribute(d[0]) : d[1]);
    });
    R.kids(tx, R.NS_A, "p").forEach(function (p) {
      var ppr = R.kid(p, R.NS_A, "pPr"), tag = "lvl" + ((ppr && +ppr.getAttribute("lvl") || 0) + 1) + "pPr";
      var levels = src.lists.map(function (l) { return R.kid(l, R.NS_A, tag); }).filter(Boolean);
      // The nearest answer to look(level), where the text itself has none
      var from = function (look) { return levels.reduce(function (v, l) { return v || look(l); }, null); };
      var size = from(function (l) { var d = R.kid(l, R.NS_A, "defRPr"); return d && d.getAttribute("sz"); }) || 1800;
      ppr = ppr || p.insertBefore(R.make(doc, R.NS_A, "pPr"), p.firstChild);
      ["marL", "indent"].forEach(function (n) { var v = from(function (l) { return l.getAttribute(n); }); if (+v && !ppr.hasAttribute(n)) ppr.setAttribute(n, v); });
      // Last one first, each to the front, which is the order the file format asks for
      ["spcAft", "spcBef", "lnSpc"].forEach(function (n) {
        var get = function (l) { return R.kid(l, R.NS_A, n); }, own = get(ppr), v = own || from(get);
        if (own || (v && R.kid(v, R.NS_A, "spcPts"))) ppr.insertBefore(own || doc.importNode(v, true), ppr.firstChild);
      });
      var runs = ["r", "br", "fld"].reduce(function (all, n) { return all.concat(R.kids(p, R.NS_A, n)); }, []);
      var ends = R.kid(p, R.NS_A, "endParaRPr") || (runs.length ? null : p.appendChild(R.make(doc, R.NS_A, "endParaRPr")));
      var props = runs.map(function (r) { return R.kid(r, R.NS_A, "rPr") || r.insertBefore(R.make(doc, R.NS_A, "rPr"), r.firstChild); });
      each(p, R.NS_A, "rPr", function (r) { if (!r.hasAttribute("sz")) r.setAttribute("sz", size); }); // equations too
      (ends ? [ends] : []).forEach(function (r) { if (!r.hasAttribute("sz")) r.setAttribute("sz", size); });
      runs.forEach(function (r, i) { if (r.textContent.trim()) least = Math.min(least, props[i].getAttribute("sz") * k * shrunk / 100); });
    });
    if (body) times(body, ["lIns", "tIns", "rIns", "bIns", "spcCol"], k);
    each(tx, R.NS_A, "*", function (el) {
      if (/^(r|defR|endParaR)Pr$/.test(el.localName)) { times(el, ["sz", "spc"], k); if (+el.getAttribute("sz") < 100 && el.hasAttribute("sz")) el.setAttribute("sz", 100); }
      else if (/^(p|defP|lvl\dp)Pr$/i.test(el.localName)) times(el, ["marL", "marR", "indent", "defTabSz"], k);
      else if (el.localName === "spcPts" || el.localName === "buSzPts") times(el, ["val"], k);
      else if (el.localName === "tab") times(el, ["pos"], k);
    });
    return least;
  }
  // Scales what is inside a shape, a group or a table. Returns { least, kept }: the smallest text size in
  // points, and how many charts and SmartArt keep their text size, since it isn't on the slide.
  function scaleInside(el, k, extra) {
    var least = Infinity, kept = 0, frames = el.localName === "graphicFrame" ? [el] : Array.prototype.slice.call(el.getElementsByTagNameNS(R.NS_P, "graphicFrame"));
    [R.NS_P, R.NS_A].forEach(function (ns) {
      each(el, ns, "txBody", function (tx) { least = Math.min(least, scaleText(tx, k, textSources(tx.parentNode, extra))); });
    });
    frames.forEach(function (f) { if (!f.getElementsByTagNameNS(R.NS_A, "tbl").length) kept++; });
    each(el, R.NS_A, "gridCol", function (c) { times(c, ["w"], k); });
    each(el, R.NS_A, "tr", function (r) { times(r, ["h"], k); });
    each(el, R.NS_A, "tc", function (c) {
      var pr = R.kid(c, R.NS_A, "tcPr") || c.insertBefore(R.make(c.ownerDocument, R.NS_A, "tcPr"), R.kid(c, R.NS_A, "txBody").nextSibling);
      [["marL", 91440], ["marR", 91440], ["marT", 45720], ["marB", 45720]].forEach(function (d) { if (!pr.hasAttribute(d[0])) pr.setAttribute(d[0], d[1]); });
      times(pr, ["marL", "marR", "marT", "marB"], k);
    });
    return { least: least, kept: kept };
  }

  // True where a shape may hold text, or shapes with text
  function holdsText(context, items, isPic) {
    var frames = items.map(function (s, i) {
      if (isPic[i]) return null;
      if (["Group", "Table", "Placeholder"].indexOf(s.type) >= 0) return { hasText: true };
      if (["GeometricShape", "TextBox", "Freeform", "Callout"].indexOf(s.type) < 0) return null;
      s.textFrame.load("hasText");
      return s.textFrame;
    });
    return context.sync().then(function () { return frames.some(function (f) { return f && f.hasText; }); });
  }

  // Scales the selection as one drawing around the reference point. With both boxes filled the width
  // leads, as with the lock. over: as in resizeSelection.
  function resizeAsOne(doW, doH, over) {
    if (!ST.needOffice()) return;
    ST.calculate();
    var wText = doW ? String(over ? over.w : ST.state.resW || "").trim() : "", hText = doH && !wText ? String(over ? over.h : ST.state.resH || "").trim() : "";
    if (!wText && !hText) { ST.toast("Type a width or height first.", true); return; }
    var text = wText || hText, side = wText ? "width" : "height", own = wText ? "w" : "h";
    ST.setRepeat("Resize as one " + own.toUpperCase() + " " + brief(text), function () { resizeAsOne(!!wText, !!hText, { w: wText, h: hText }); });
    withPlaces(function (context, boxes, all) {
      if (!(all[side] > 0)) { ST.toast("The selection has no " + side + ". Type a " + (wText ? "height" : "width") + " instead.", true); return; }
      var v = ST.evalLength(text, ST.formulaVars(all.width / PT, all.height / PT), own);
      if (!(v > 0)) { ST.toast("That formula couldn't be worked out.", true); return; }
      var k = v * PT / all[side], at = anchorOf(all), items = boxes.map(function (b) { return b.shape || b; });
      if (Math.abs(v * PT - all[side]) < 0.05) { ST.toast("Already that size."); return; }
      return ST.crop.pictureFlags(context, items).then(function (isPic) {
        // Around its middle, so it holds for any angle. A measured outline keeps its weight, so the shape
        // gives way, but never a picture, which would stretch
        var plans = boxes.map(function (b, i) {
          var s = items[i], edge = b.inset && !isPic[i] ? 2 * b.inset : 0, size = function (n) { return edge ? Math.max(1, (n + edge) * k - edge) : n * k; }, w = size(s.width), h = size(s.height);
          var f = { left: at.x + (s.left + s.width / 2 - at.x) * k - w / 2, top: at.y + (s.top + s.height / 2 - at.y) * k - h / 2, width: w, height: h };
          return { shape: s, frame: f, keep: f, anchor: anchorFactors() };
        });
        return holdsText(context, items, isPic).then(function (texts) {
          if (texts) return scaleSlide(context, plans, k);
          plans.forEach(function (p, i) {
            if (isPic[i]) return;
            // Size first, since PowerPoint may move a turned or locked shape when its size is set
            p.shape.width = p.frame.width; p.shape.height = p.frame.height; p.shape.left = p.frame.left; p.shape.top = p.frame.top;
          });
          return context.sync().then(function () { return ST.crop.resize(context, plans.filter(function (p, i) { return isPic[i]; })); });
        });
      }).then(function (r) {
        if (!r) return;
        remember(wText, hText);
        fill("resW", wText ? ST.lenValue(v) : ""); fill("resH", hText ? ST.lenValue(v) : "");
        // X and Y still show the place of this selection, which has another size now
        if (placed && ["left", "top", "width", "height"].every(function (n) { return Math.abs(placed.box[n] - all[n]) < 0.05; }))
          placed.box = { left: at.x + (all.left - at.x) * k, top: at.y + (all.top - at.y) * k, width: all.width * k, height: all.height * k };
        ST.changed();
        ST.toast("Resized " + ST.plural(items.length, "shape") + (items.length > 1 ? " as one." : ".") + r.text, r.failed);
        return (r.slideId ? selectAt(context, r) : Promise.resolve()).then(ST.refreshSelection);
      });
    });
  }
  // Selects the shapes again on the new copy of the slide, by their place in the stack, since a copied
  // drawing has the same names. Selects nothing when the stack isn't the one that was written.
  function selectAt(context, r) {
    var slide = context.presentation.slides.getItem(r.slideId), shapes = slide.shapes;
    shapes.load("items/id,items/name");
    return context.sync().then(function () {
      if (shapes.items.length !== r.stack || !r.at.every(function (a) { return shapes.items[a.index].name === a.name; })) return;
      slide.setSelectedShapes(r.at.map(function (a) { return shapes.items[a.index].id; }));
      return context.sync();
    }).catch(function () { /* resized, only not selected */ });
  }
  // Writes the new frames and the scaled text to the slide in one go. Resolves to nothing when it didn't
  function scaleSlide(context, plans, k) {
    if (!ST.require(R.supported(), "resize text with its shapes", "1.8")) return null;
    return ST.confirmSwap("resize text with its shapes").then(function (ok) {
      if (!ok) return null;
      var least = Infinity, kept = 0;
      return R.edit(context, function (doc, extra) {
        var els = R.matchShapes(doc, plans.map(function (p) { var s = p.shape; return { left: s.left, top: s.top, width: s.width, height: s.height, name: s.name, id: s.id }; }), ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"]);
        if (els.indexOf(null) >= 0) throw R.stop(R.missText());
        var stack = Array.prototype.filter.call(doc.getElementsByTagNameNS(R.NS_P, "spTree")[0].childNodes, function (n) { return n.nodeType === 1 && ["nvGrpSpPr", "grpSpPr", "extLst"].indexOf(n.localName) < 0; });
        els.forEach(function (el, i) {
          var r = scaleInside(el, k, extra);
          least = Math.min(least, r.least); kept += r.kept;
          // PowerPoint has no text under 1 pt, so it couldn't be scaled back up
          if (least < 1) throw R.stop("That size makes text smaller than 1 pt, so nothing was changed.");
          // A placeholder may take its turn from the layout, and its own frame ends that
          R.writeBox(el, Object.assign({ rot: plans[i].shape.rotation }, plans[i].frame), { turn: !R.xfrmOf(el) && ST.supports("1.10") });
        });
        return { count: els.length, stack: stack.length, at: els.map(function (el, i) {
          return { index: stack.findIndex(function (n) { return n.contains(el); }), name: plans[i].shape.name };
        }) };
      }).then(function (r) {
        return { slideId: r.slideId, stack: r.stack, at: r.at, text: (least < 12 ? " The smallest text is now " + Math.round(least * 10) / 10 + " pt." : "") +
          (kept ? " Text inside charts and SmartArt kept its size." : "") };
      });
    });
  }

  // sides: "both", "width" or "height"
  function matchSize(largest, sides) {
    ST.setRepeat("Match " + (sides === "both" ? "size" : sides) + " to " + (largest ? "largest" : "smallest"), function () { matchSize(largest, sides); });
    ST.withSelection(["id", "name", "type", "left", "top", "width", "height"], function (context, items) {
      if (items.length < 2) { ST.toast("Select at least two shapes to match.", true); return; }
      return ST.crop.pictureFlags(context, items).then(function (isPic) {
        return ST.edges.wrap(context, items, isPic).then(function (boxes) { items = boxes; return isPic; });
      }).then(function (isPic) {
        var lineItems = [], others = [];
        items.forEach(function (s, i) { if (isLine(s) && !isPic[i]) { if (lengthOf(s) > 0) lineItems.push(s); } else others.push({ s: s, pic: isPic[i] }); });
        if (lineItems.length < 2 && others.length < 2) { ST.toast("Select at least two shapes, or two lines, to match.", true); return; }
        var parts = [], pics = [], changed = 0;
        if (lineItems.length >= 2) {
          var lt = lineItems.reduce(function (best, s) { return (largest ? lengthOf(s) > lengthOf(best) : lengthOf(s) < lengthOf(best)) ? s : best; });
          var L = lengthOf(lt), n = 0;
          lineItems.forEach(function (s) { if (s === lt) return; var ls = lineSize(s, L); applySize(s, ls[0], ls[1]); n++; });
          parts.push("Matched " + ST.plural(n, "line") + " to " + ST.nice(L / PT) + " in long.");
        }
        var tw, th, measure = function (s) { return sides === "both" ? s.width * s.height : s[sides]; };
        if (others.length >= 2) {
          var target = others.reduce(function (best, o) {
            var a = measure(o.s), b = measure(best.s);
            return (largest ? a > b : a < b) ? o : best;
          }).s;
          tw = target.width; th = target.height;
          others.forEach(function (o) {
            if (o.s === target) return;
            // One side only: the other stays, or follows with the lock on, as in Resize
            var k = ST.state.lockAspect && sides !== "both" ? target[sides] / o.s[sides] : 0;
            var nw = sides === "height" ? (k ? o.s.width * k : null) : tw, nh = sides === "width" ? (k ? o.s.height * k : null) : th;
            if (o.pic) pics.push(picturePlan(o.s, nw, nh)); else { applySize(o.s, nw, nh); changed++; }
          });
        }
        return context.sync().then(function () { return ST.crop.resize(context, pics); }).then(function (r) {
          changed += r.resized + r.kept;
          if (others.length >= 2 && (changed || !pics.length)) parts.unshift("Matched " + ST.plural(changed, "shape") + " to " + (sides === "both" ? ST.nice(tw / PT) + " x " + ST.nice(th / PT) + " in." : ST.nice((sides === "width" ? tw : th) / PT) + (sides === "width" ? " in wide." : " in high.")));
          ST.toast((parts.join(" ") + r.text).trim(), r.failed);
          ST.refreshSelection();
        });
      });
    });
  }


  function build(body) {
    body.appendChild(ST.html(MARKUP));
    // As one there is one scale, so typing in one box empties the other
    ST.bindField($("resW"), "resW", { onInput: function (v) { if (ST.state.asOne && v.trim()) fill("resH", ""); } });
    ST.bindField($("resH"), "resH", { onInput: function (v) { if (ST.state.asOne && v.trim()) fill("resW", ""); } });
    // Chosen on the click, so a repeated action stays what it was
    var go = function (doW, doH) { (ST.state.asOne ? resizeAsOne : resizeSelection)(doW, doH); };
    $("resW").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); go(true, false); } });
    $("resH").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); go(false, true); } });
    ST.bindField($("resX"), "resX");
    ST.bindField($("resY"), "resY");
    $("resX").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); moveSelection(true, false); } });
    $("resY").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); moveSelection(false, true); } });
    $("resMove").addEventListener("click", function () { moveSelection(true, true); });
    var lock = $("lockAspect");
    lock.checked = !!ST.state.lockAspect;
    lock.addEventListener("change", function () { ST.state.lockAspect = lock.checked; ST.save(); });
    var one = $("asOne");
    one.checked = !!ST.state.asOne;
    one.addEventListener("change", function () { ST.state.asOne = one.checked; ST.changed(); });
    $("useSel").addEventListener("click", useSelection);
    $("resize").addEventListener("click", function () { go(true, true); });
    $("matchLarge").addEventListener("click", function () { matchSize(true, ST.state.matchSides); });
    $("matchSmall").addEventListener("click", function () { matchSize(false, ST.state.matchSides); });
    ST.ui.seg($("matchSides"), [["both", "Both"], ["width", "Width", "Match only the width"], ["height", "Height", "Match only the height"]], function (v) { ST.state.matchSides = v; ST.save(); ST.ui.mark($("matchSides"), v); });
    ST.ui.mark($("matchSides"), ST.state.matchSides);
    ST.anchorGrid("anchor", "anchorName");
    renderRecent();
    ST.on("change", updateCalc, "resize");
    ST.on("selection", updateCalc, "resize");
    ST.on("reset", function () {
      lock.checked = !!ST.state.lockAspect;
      one.checked = !!ST.state.asOne;
      renderAnchor();
      ST.ui.mark($("matchSides"), ST.state.matchSides);
    });
  }

  ST.registerTool({
    id: "resize",
    title: "Size",
    icon: ICON,
    levels: [1, 2, 3],
    defaultLevel: 2,
    defaults: defaults,
    tip: { what: "Sets exact sizes and positions with numbers or formulas, and matches sizes.", steps: ["Select shapes.", "Type a width or height, such as 2col+gap, and press Enter.", "Or type X and Y and click Move.", "Or click Largest or Smallest to match sizes."] },
    build: build
  });
})();

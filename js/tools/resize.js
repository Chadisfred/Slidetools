/* Size tool (id "resize"): set sizes and positions with formulas, lock aspect,
   reference point, match sizes and crop pictures. The reference point is shared with Copies. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$;
  var MAX_RECENT = 6;

  var defaults = { resW: "", resH: "", resX: "", resY: "", lockAspect: false, anchor: 0, matchSides: "both", cropPictures: true };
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
    var parts = [], tips = [], bad = false, sel = ST.selection, gFirst = !!ST.lengthOpts();
    [["resW", "Width", "w"], ["resH", "Height", "h"]].forEach(function (f) {
      var text = ST.state[f[0]];
      if (!text || !String(text).trim()) return;
      var line = sel.count && sel.line ? Math.sqrt(sel.w * sel.w + sel.h * sel.h) : 0;
      var v = ST.evalLength(text, line ? ST.formulaVars(line, line) : ST.formulaVars(sel.count ? sel.w : undefined, sel.count ? sel.h : undefined), f[2]);
      if (v === null || v <= 0) { parts.push(f[1] + ": check the formula"); bad = true; }
      else { parts.push((line ? "Length" : f[1]) + " = " + ST.lenText(v) + (gFirst ? "" : " (" + ST.gText(v) + ")")); tips.push(ST.lenAlt(v)); }
    });
    // Nothing typed: show the first shape's size, or a line's length. One shape's size is already in the ruler
    if (!parts.length && (sel.count > 1 || (sel.count && sel.line))) {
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
    ST.bindField($("resW"), "resW");
    ST.bindField($("resH"), "resH");
    $("resW").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); resizeSelection(true, false); } });
    $("resH").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); resizeSelection(false, true); } });
    ST.bindField($("resX"), "resX");
    ST.bindField($("resY"), "resY");
    $("resX").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); moveSelection(true, false); } });
    $("resY").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); moveSelection(false, true); } });
    $("resMove").addEventListener("click", function () { moveSelection(true, true); });
    var lock = $("lockAspect");
    lock.checked = !!ST.state.lockAspect;
    lock.addEventListener("change", function () { ST.state.lockAspect = lock.checked; ST.save(); });
    $("useSel").addEventListener("click", useSelection);
    $("resize").addEventListener("click", function () { resizeSelection(true, true); });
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

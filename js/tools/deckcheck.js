/* Deck check tool (id "deckcheck"): looks through the slides for shapes off the grid steps,
   shapes almost in line, gaps almost equal, outlines, margins that aren't one of the Typography picks and fonts that aren't the theme's,
   lists them, and fixes one or all. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$;

  var defaults = { dcScope: "deck", dcChecks: "grid,align,gaps,outline,margins,fonts" };
  ST.addDefaults(defaults);

  var CHECKS = [["grid", "Off the grid"], ["align", "Almost in line"], ["gaps", "Uneven gaps"], ["outline", "Outlines"], ["margins", "Margins"], ["fonts", "Fonts"]];
  // Shapes that hold text and can have an outline. Pictures, tables, charts and lines are left out.
  var SHAPES = ["GeometricShape", "TextBox", "Placeholder", "Callout", "Freeform"];
  var MARGINS = ["leftMargin", "rightMargin", "topMargin", "bottomMargin"];
  var PICKS = ["0", "g/4", "g/2", "g"]; // the Typography margin picks
  var TOL = 0.05; // points
  var NEAR = 6; // points. Further off than this, or half a grid step, is taken as meant
  var SHOW_MAX = 200;

  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="14" rx="2"/><path d="M7 11l3 3 6-6"/><path d="M8 21h8"/></svg>';

  var MARKUP =
    '<div class="sublabel">Look at</div>' + ST.ui.segHtml("dcScope", [["deck", "All slides"], ["slide", "This slide"]]) +
    '<div class="sublabel label-row">Find' + ST.info("Off the grid: a left or top edge not on a step of g from the grid area. Almost in line: an edge or middle up to 6 pt off its neighbours. Uneven gaps: rows and columns whose gaps differ by up to 6 pt. Outlines: shapes with an outline on. Margins: text margins other than 0, g/4, g/2 or g. Fonts: text in a font that isn't the theme's heading or body font.", "About the checks") + '</div>' +
    '<div class="mini-chips" id="dcChecks"></div>' +
    '<button class="btn primary" id="dcRun">Check deck</button>' +
    '<div class="help" id="dcStatus"></div>' +
    '<div class="dc-list" id="dcList"></div>';

  // ---------- State kept for this session only ----------
  var found = null; // { items, slideCount } from the last check
  var busy = false;

  function on() { return String(ST.state.dcChecks || "").split(",").filter(Boolean); }
  function picks() { return PICKS.map(function (p) { return ST.evaluatePt(p); }).filter(function (v) { return v !== null; }); }
  function nearest(list, v) { return list.reduce(function (best, x) { return Math.abs(x - v) < Math.abs(best - v) ? x : best; }, list[0]); }
  function round(v) { return Math.round(v * 10) / 10; }
  // The grid steps in points, from the Grid tool: { step, x, y } or null when the spacing isn't set
  function steps() {
    var g = ST.grid || ST.calculate();
    return g.spacing > 0 ? { step: g.spacing * PT, x: g.left * PT, y: g.top * PT } : null;
  }
  function onStep(v, origin, step) { return origin + Math.round((v - origin) / step) * step; }

  // ---------- Finding ----------
  function key(e) { return e.sid + "/" + e.path.join("/"); }
  // Shapes almost in line and gaps almost equal on one slide. A group counts as one shape. With Off
  // the grid on too, a shape on a grid step stays there, so the two checks don't undo each other.
  function nearMisses(list, boxes, ctx, at) {
    var near = ctx.grid ? Math.min(NEAR, ctx.grid.step / 2) : NEAR, g = ctx.checks.grid && ctx.grid;
    return ST.nearMisses(boxes.map(function (b, i) {
      return { type: b.type, left: b.left, top: b.top, width: b.width, height: b.height, rotation: ST.supports("1.10") && !b.turned ? list[i].shape.rotation : 0 };
    }), near, ctx.checks, function (i, side) {
      return !!g && Math.abs(onStep(boxes[i][side], side === "left" ? g.x : g.y, g.step) - boxes[i][side]) <= TOL;
    }).map(function (f) {
      // What a shape was measured against is read again on Fix too, in case it moved since
      var e = list[f.moves[0].i], all = f.moves.concat(f.line.filter(function (i) { return !f.moves.some(function (m) { return m.i === i; }); }).map(function (i) { return { i: i, side: f.side, by: 0 }; }));
      all.forEach(function (m) { at[key(list[m.i])] = { left: boxes[m.i].left, top: boxes[m.i].top }; });
      return { kind: f.kind, si: e.si, sid: e.sid, path: e.path, name: e.shape.name || e.shape.type,
        text: (f.kind === "align" ? round(Math.abs(f.moves[0].by)) + " pt too " + (f.side === "left" ? (f.moves[0].by > 0 ? "far left" : "far right") : f.moves[0].by > 0 ? "high" : "low") : "Gaps " + (f.side === "left" ? "across " : "down ") + round(f.low) + " to " + round(f.high) + " pt") +
          (f.moves.length > 1 ? ", moves " + ST.plural(f.moves.length, "shape") : ""),
        ids: f.boxes.map(function (i) { return list[i].path[0]; }),
        moves: all.map(function (m) { return { sid: e.sid, path: list[m.i].path, side: m.side, by: m.by }; }) };
    });
  }
  // What is wrong with one shape, as findings { kind, text, fix }
  function judge(e, box, tf, font, ctx) {
    var out = [], s = e.shape;
    if (ctx.checks.grid && box && ctx.grid) {
      var g = ctx.grid, dx = onStep(box.left, g.x, g.step) - box.left, dy = onStep(box.top, g.y, g.step) - box.top;
      var off = Math.max(Math.abs(dx), Math.abs(dy));
      if (off > TOL) out.push({ kind: "grid", text: round(off) + " pt off the grid" });
    }
    if (ctx.checks.outline && SHAPES.indexOf(s.type) >= 0 && s.lineFormat.visible) out.push({ kind: "outline", text: "Outline " + round(s.lineFormat.weight) + " pt" });
    if (ctx.checks.margins && tf && tf.hasText) {
      var m = MARGINS.map(function (k) { return tf[k]; });
      if (m.some(function (v) { return Math.abs(nearest(ctx.picks, v) - v) > TOL; })) out.push({ kind: "margins", text: "Margins " + m.map(round).join(", ") + " pt" });
    }
    if (ctx.checks.fonts && font && font.name && ctx.fonts.body && font.name !== ctx.fonts.body && font.name !== ctx.fonts.heading) {
      out.push({ kind: "fonts", text: "Font " + font.name });
    }
    return out;
  }
  function themeFonts(context, want) {
    if (!want) return Promise.resolve({});
    return ST.theme.get(context).then(ST.theme.fontsOf).catch(function () { return {}; });
  }
  function scan(context) {
    var checks = {}, sel = context.presentation.getSelectedSlides();
    on().forEach(function (k) { checks[k] = true; });
    sel.load("items/id");
    var ctx = { checks: checks, grid: steps(), picks: picks(), fonts: {} };
    var wantText = checks.margins || checks.fonts;
    var wantNear = checks.align || checks.gaps;
    return ST.deck.walk(context, function () { return true; }).then(function (walk) {
      var here = sel.items.length ? sel.items[0].id : walk.slides.length ? walk.slides[0].id : null;
      // The parts of a placed assembly belong where the drawing puts them
      var looked = function (e) { return (ST.state.dcScope !== "slide" || e.sid === here) && !e.names.some(function (n) { return /^Assembly (drawing|callouts)$/.test(n); }); };
      var list = walk.entries.filter(looked), whole = wantNear ? walk.groups.filter(looked) : [];
      whole.forEach(function (e) { e.shape.load(ST.edges.props(["name", "type", "left", "top", "width", "height"])); });
      var frames = [];
      list.forEach(function (e, i) {
        e.shape.load(ST.edges.props(["name", "type", "left", "top", "width", "height"]));
        if (SHAPES.indexOf(e.shape.type) < 0) return;
        if (checks.outline) e.shape.lineFormat.load("visible,weight");
        if (wantText) {
          frames[i] = e.shape.getTextFrameOrNullObject();
          frames[i].load(["hasText"].concat(MARGINS).join(","));
        }
      });
      return context.sync().then(function () {
        var fonts = [];
        if (checks.fonts) frames.forEach(function (tf, i) { if (tf && !tf.isNullObject && tf.hasText) { fonts[i] = tf.textRange.font; fonts[i].load("name"); } });
        return context.sync().then(function () { return themeFonts(context, checks.fonts); }).then(function (f) {
          ctx.fonts = f;
          return ST.edges.wrap(context, list.concat(whole).map(function (e) { return e.shape; }), null, { turns: true }).then(function (boxes) {
            var items = [], at = {}, slides = {};
            list.forEach(function (e, i) {
              var tf = frames[i] && !frames[i].isNullObject ? frames[i] : null;
              judge(e, boxes[i], tf, fonts[i], ctx).forEach(function (f) {
                items.push({ kind: f.kind, text: f.text, si: e.si, sid: e.sid, path: e.path, name: e.shape.name || e.shape.type });
              });
            });
            if (wantNear) list.concat(whole).forEach(function (e, i) {
              if (e.path.length > 1) return;
              var s = slides[e.sid] = slides[e.sid] || { list: [], boxes: [] };
              s.list.push(e); s.boxes.push(boxes[i]);
            });
            Object.keys(slides).forEach(function (sid) { items = items.concat(nearMisses(slides[sid].list, slides[sid].boxes, ctx, at)); });
            return { items: items, at: at, slideCount: ST.state.dcScope === "slide" ? 1 : walk.slides.length, noGrid: checks.grid && !ctx.grid, noTheme: checks.fonts && !ctx.fonts.body };
          });
        });
      });
    });
  }
  function check() {
    if (!ST.needOffice() || busy) return;
    if (!on().length) { ST.toast("Turn on at least one thing to find.", true); return; }
    busy = true; setStatus("Checking...");
    ST.run(function (context) {
      return scan(context).then(function (r) {
        found = r;
        var notes = [];
        if (r.noGrid) notes.push("Set a grid spacing in Grid to check the grid.");
        if (r.noTheme) notes.push("The theme fonts couldn't be read, so fonts weren't checked.");
        ST.toast(r.items.length ? "Found " + ST.plural(r.items.length, "thing") + " to look at." : "Nothing found on " + ST.plural(r.slideCount, "slide") + ".");
        render(notes.join(" "));
      });
    }).then(function () { busy = false; if (!found) setStatus(""); });
  }

  // ---------- Fixing ----------
  function fix(items) {
    if (!ST.needOffice() || !items.length) return;
    var grid = steps(), mPicks = picks(), moves = {}, movers = [], left = [];
    // What each shape has to move by, all findings together
    items.forEach(function (it) {
      (it.moves || []).forEach(function (m) {
        var k = key(m);
        if (!moves[k]) { moves[k] = { sid: m.sid, path: m.path, left: 0, top: 0 }; movers.push(k); }
        moves[k][m.side] += m.by;
      });
    });
    ST.run(function (context) {
      var shapes = items.map(function (it) { return ST.deck.shapeAt(context, it.sid, it.path); });
      var fontsWanted = items.some(function (it) { return it.kind === "fonts"; });
      var frames = [];
      shapes.forEach(function (s, i) {
        var k = items[i].kind;
        s.load(ST.edges.props(["name", "type", "left", "top", "width", "height"]));
        if (k === "margins" || k === "fonts") { frames[i] = s.getTextFrameOrNullObject(); frames[i].load(MARGINS.join(",")); }
      });
      var moved = movers.map(function (k) {
        var s = ST.deck.shapeAt(context, moves[k].sid, moves[k].path);
        s.load(ST.edges.props(["name", "type", "left", "top", "width", "height"]));
        return s;
      });
      return context.sync().then(function () { return ST.edges.wrap(context, moved, null, { turns: true }); }).then(function (boxes) {
        if (!boxes.length) return;
        // A shape moved by hand since the check makes the finding out of date
        var stale = {};
        boxes.forEach(function (b, i) { var a = found.at[movers[i]]; stale[movers[i]] = Math.abs(b.left - a.left) > 0.5 || Math.abs(b.top - a.top) > 0.5; });
        left = items.filter(function (it) { return (it.moves || []).some(function (m) { return stale[key(m)]; }); });
        left.forEach(function (it) { it.moves.forEach(function (m) { moves[key(m)][m.side] -= m.by; }); });
        boxes.forEach(function (b, i) {
          var m = moves[movers[i]], a = found.at[movers[i]];
          if (stale[movers[i]]) return;
          if (Math.abs(m.left) > 0.001) a.left = b.left += m.left;
          if (Math.abs(m.top) > 0.001) a.top = b.top += m.top;
        });
        // Read back, since the grid below starts from where the shapes are now
        shapes.forEach(function (s) { s.load("left,top"); });
        return context.sync();
      }).then(function () { return themeFonts(context, fontsWanted); }).then(function (fonts) {
        var gridAt = [];
        items.forEach(function (it, i) {
          var s = shapes[i], tf = frames[i];
          if (it.kind === "outline") s.lineFormat.visible = false;
          else if (it.kind === "margins") MARGINS.forEach(function (k) { tf[k] = nearest(mPicks, tf[k]); });
          else if (it.kind === "fonts" && fonts.body) tf.textRange.font.name = /title|heading/i.test(s.name || "") && fonts.heading ? fonts.heading : fonts.body;
          else if (it.kind === "grid" && grid) gridAt.push(i);
        });
        // A shape on the list twice is moved once
        var seen = {}, moving = gridAt.filter(function (i) { var id = items[i].sid + "/" + items[i].path.join("/"); if (seen[id]) return false; seen[id] = true; return true; });
        return ST.edges.wrap(context, moving.map(function (i) { return shapes[i]; }), null, { turns: true }).then(function (boxes) {
          boxes.forEach(function (b) { b.left = onStep(b.left, grid.x, grid.step); b.top = onStep(b.top, grid.y, grid.step); });
          return context.sync();
        });
      }).then(function () {
        found.items = found.items.filter(function (f) { return items.indexOf(f) < 0 || left.indexOf(f) >= 0; });
        var done = items.length - left.length;
        ST.toast((done ? "Fixed " + ST.plural(done, "thing") + "." : "") + (left.length ? (done ? " " : "") + ST.plural(left.length, "finding") + " skipped, because shapes moved since the check. Check again." : ""), !done);
        render();
      });
    });
  }
  function show(it) {
    if (!ST.needOffice()) return;
    if (!ST.require(ST.supports("1.5"), "select shapes from the panel", "1.5")) return;
    ST.run(function (context) {
      context.presentation.setSelectedSlides([it.sid]);
      return context.sync().then(function () {
        context.presentation.slides.getItem(it.sid).setSelectedShapes(it.ids || [it.path[0]]);
        return context.sync();
      }).then(function () { ST.refreshSelection(); });
    });
  }

  // ---------- Rendering ----------
  function setStatus(text) { $("dcStatus").textContent = text; }
  function render(note) {
    var list = $("dcList");
    list.innerHTML = "";
    if (!found) { setStatus(""); return; }
    var items = found.items.slice().sort(function (a, b) { return a.si - b.si; });
    var slides = {};
    items.forEach(function (it) { slides[it.si] = true; });
    setStatus((items.length ? ST.plural(items.length, "thing") + " on " + ST.plural(Object.keys(slides).length, "slide") + "." : "Nothing left to fix.") + (note ? " " + note : ""));
    if (!items.length) return;
    var head = document.createElement("div");
    head.className = "dc-head";
    ST.ui.linkButton(head, "Fix all", function () { fix(items); }).id = "dcFixAll";
    list.appendChild(head);
    items.slice(0, SHOW_MAX).forEach(function (it) {
      var row = document.createElement("div");
      row.className = "dc-row";
      row.setAttribute("data-kind", it.kind);
      row.innerHTML = '<button class="dc-show" title="Go to the shape and select it"><span class="dc-where"></span><span class="dc-what"><b></b> <span></span></span></button><button class="btn small dc-fix" title="Fix this one">Fix</button>';
      row.querySelector(".dc-where").textContent = "Slide " + (it.si + 1);
      row.querySelector(".dc-what b").textContent = it.name;
      row.querySelector(".dc-what span").textContent = it.text;
      row.querySelector(".dc-show").addEventListener("click", function () { show(it); });
      row.querySelector(".dc-fix").addEventListener("click", function () { fix([it]); });
      list.appendChild(row);
    });
    if (items.length > SHOW_MAX) {
      var more = document.createElement("div");
      more.className = "help";
      more.textContent = "Showing the first " + SHOW_MAX + ". Fix all covers every one.";
      list.appendChild(more);
    }
  }
  function renderControls() {
    ST.ui.chips($("dcChecks"), "dcChecks", CHECKS);
    ST.ui.mark($("dcScope"), ST.state.dcScope);
  }

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ST.ui.onSeg($("dcScope"), function (v) { ST.state.dcScope = v; ST.save(); renderControls(); });
    $("dcRun").addEventListener("click", check);
    ST.on("change", renderControls, "deckcheck");
    ST.on("reset", renderControls);
    renderControls();
  }

  ST.registerTool({
    id: "deckcheck",
    title: "Deck check",
    icon: ICON,
    levels: [1],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Finds shapes off the grid or almost in line, uneven gaps, outlines, odd margins and fonts that aren't the theme's, and fixes them.", steps: ["Choose what to find.", "Click Check deck.", "Click a row to go to the shape, then Fix, or Fix all."] },
    build: build
  });

  // Exposed for testing only
  ST._deckcheck = { scan: scan, fix: fix, found: function () { return found; } };
})();

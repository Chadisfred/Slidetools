/* Check this PowerPoint, in the settings menu. The tests use a stand in for PowerPoint, so this
   tries the parts that rest on how the real one behaves: it adds a scratch slide at the end, turns,
   outlines, snaps and crops on it, compares what PowerPoint reports with the slide's own XML, and
   removes it. Only shapes on the scratch slide are ever changed. */
(function () {
  "use strict";

  var ST = window.ST, R = ST.rebuild, stop = R.stop, $ = ST.$;
  var STATES = { pass: "Pass", fail: "Fail", missing: "Not available", skipped: "Not run" };
  var ALONE = "Leave PowerPoint alone until the check finishes, and try again.", MOVED = "Another slide or shape was selected during the check. " + ALONE;
  var running = false;

  function near(a, b) { return Math.abs(a - b) < 0.1; }
  function same(a, b) { return near(a.left, b.left) && near(a.top, b.top) && near(a.width, b.width) && near(a.height, b.height); }
  function frameText(b) {
    return [b.left, b.top, b.width, b.height].map(function (v) { return Math.round(v * 10) / 10; }).join(", ");
  }

  // ---------- The scratch slide ----------
  // t: { before: slide ids at the start, mark: a name no other shape has, added: the new slide's id }
  function addSlide(t) {
    return PowerPoint.run(function (context) {
      var slides = context.presentation.slides;
      slides.load("items/id");
      return context.sync().then(function () {
        t.before = slides.items.map(function (s) { return s.id; });
        slides.add();
        return context.sync();
      }).then(function () { slides.load("items/id"); return context.sync(); }).then(function () {
        var fresh = slides.items.filter(function (s) { return t.before.indexOf(s.id) < 0; });
        // Two new slides means a colleague added one at the same moment, and theirs must not be touched
        if (fresh.length !== 1) throw stop(fresh.length ? "Someone else added a slide at the same moment. Delete the empty slide at the end, then try again." : "PowerPoint didn't add a slide.");
        t.added = fresh[0].id;
        var m = addShape(fresh[0], t.mark, { left: 20, top: 440, width: 400, height: 40 });
        m.textFrame.textRange.text = "Slide Tools check. This slide is safe to delete.";
        return context.sync();
      }).then(function () { return "Added at the end"; });
    });
  }
  // The scratch slide, known by its marker, because a rebuild gives a slide a new id. A list, so
  // removing also gets a copy that a rebuild stopped half way left behind.
  function scratch(context, t) {
    var slides = context.presentation.slides;
    slides.load("items/id");
    return context.sync().then(function () {
      var fresh = slides.items.filter(function (s) { return t.before.indexOf(s.id) < 0; });
      fresh.forEach(function (s) { s.shapes.load("items/name"); });
      return context.sync().then(function () {
        return fresh.filter(function (s) { return s.id === t.added || s.shapes.items.some(function (x) { return x.name === t.mark; }); });
      });
    });
  }
  // Goes to the scratch slide before each test, in case the person clicked another one meanwhile
  function onScratch(t, task) {
    return PowerPoint.run(function (context) {
      return scratch(context, t).then(function (list) {
        if (!list.length) throw stop("The scratch slide is gone. " + ALONE);
        context.presentation.setSelectedSlides([list[0].id]);
        return context.sync().then(function () { return task(context, list[0]); });
      });
    });
  }
  function addShape(slide, name, box) {
    var s = slide.shapes.addGeometricShape("Rectangle", box);
    s.name = name;
    return s;
  }
  function named(doc, name) {
    var hit = Array.prototype.filter.call(doc.getElementsByTagNameNS(R.NS_P, "cNvPr"), function (c) { return c.getAttribute("name") === name; })[0];
    return hit ? hit.parentNode.parentNode : null;
  }
  // The XML element of a shape on the scratch slide, as PowerPoint saves it
  function saved(context, name) {
    return R.read(context, function (doc) {
      var el = doc && named(doc, name);
      if (!el) throw stop(MOVED);
      return el;
    });
  }

  // ---------- The tests ----------
  // Each resolves to what it found in a few words, or throws. need: the API version or answer it
  // depends on, api: the version to name, can: what to say it can't do, after: a test it follows.
  var FRAME = { left: 60, top: 60, width: 200, height: 100 };
  // Cropping finds a picture by its frame first, so this one is a frame no real picture is likely to have
  var PIC = { left: 437, top: 63, width: 206, height: 94 };
  var TESTS = [
    { id: "slide", name: "Scratch slide", need: function () { return ST.supports("1.5"); }, api: "1.5", can: "add and select slides", run: addSlide },
    { id: "turn", after: "slide", name: "Turned shapes", need: function () { return ST.supports("1.10") && R.supported(); }, api: "1.10", can: "turn shapes", run: function (t) {
      return onScratch(t, function (context, slide) {
        var s = addShape(slide, t.mark + " turned", FRAME);
        s.rotation = 90;
        return context.sync().then(function () { s.load("left,top,width,height,rotation"); return context.sync(); }).then(function () { return saved(context, t.mark + " turned"); }).then(function (el) {
          var file = R.readBox(el);
          if (!near(file.rot, 90) || !near(s.rotation, 90)) throw stop("Turned 90 degrees, but PowerPoint reports " + s.rotation + " and saves " + file.rot + ".");
          if (!same(s, file)) throw stop("PowerPoint reports the frame " + frameText(s) + " pt but saves " + frameText(file) + " pt, so Snap and Grid Fit misplace turned shapes.");
          return "The frame is reported as it was before turning";
        });
      });
    } },
    { id: "outline", after: "slide", name: "Outlines", need: R.supported, api: "1.8", can: "read a slide back", run: function (t) {
      return onScratch(t, function (context, slide) {
        var s = addShape(slide, t.mark + " outlined", FRAME);
        s.lineFormat.color = "#C00000"; s.lineFormat.weight = 6;
        return context.sync().then(function () { s.load("left,top,width,height"); s.lineFormat.load("visible,weight"); return context.sync(); }).then(function () { return saved(context, t.mark + " outlined"); }).then(function (el) {
          var ln = R.kid(R.kid(el, R.NS_P, "spPr"), R.NS_A, "ln"), w = ln ? +ln.getAttribute("w") / R.EMU : 0;
          if (!s.lineFormat.visible || !near(s.lineFormat.weight, 6) || !near(w, 6)) throw stop("Set to 6 pt, but PowerPoint reports " + s.lineFormat.weight + " pt and saves " + w + " pt.");
          if (!same(s, FRAME) || !same(R.readBox(el), FRAME)) throw stop("A 6 pt outline changed the shape's frame to " + frameText(s) + " pt.");
          return "A 6 pt outline leaves the frame alone";
        });
      });
    } },
    // The same way in as Snap and Grid Fit: read the selection, wrap it in the box you see, move it
    { id: "snap", after: "slide", name: "Snapping", need: R.supported, api: "1.8", can: "read a slide back", run: function (t) {
      var goal = { left: 100, top: 100, width: 150, height: 220 }, turns = ST.supports("1.10");
      return onScratch(t, function (context, slide) {
        var s = addShape(slide, t.mark + " snapped", FRAME);
        s.lineFormat.color = "#C00000"; s.lineFormat.weight = 6;
        if (turns) s.rotation = 90;
        s.load("id");
        return context.sync().then(function () {
          slide.setSelectedShapes([s.id]);
          return context.sync();
        }).then(function () {
          var sel = context.presentation.getSelectedShapes(), ids = context.presentation.getSelectedShapes();
          ids.load("items/id");
          sel.load(ST.edges.props(["type", "left", "top", "width", "height"]).map(function (p) { return "items/" + p; }).join(","));
          return context.sync().then(function () {
            if (ids.items.length !== 1 || ids.items[0].id !== s.id || sel.items.length !== 1) throw stop(MOVED);
            // wrap reads the setting before it returns, so it is only on for that moment
            var was = ST.state.edgeOutline, wrapped;
            ST.state.edgeOutline = true;
            try { wrapped = ST.edges.wrap(context, sel.items, null, { turns: true }); } finally { ST.state.edgeOutline = was; }
            return wrapped;
          });
        }).then(function (items) {
          ["left", "top", "width", "height"].forEach(function (k) { items[0][k] = goal[k]; });
          return context.sync();
        }).then(function () { return saved(context, t.mark + " snapped"); }).then(function (el) {
          var b = R.readBox(el), w = turns ? b.height : b.width, h = turns ? b.width : b.height;
          var seen = { left: b.left + b.width / 2 - w / 2 - 3, top: b.top + b.height / 2 - h / 2 - 3, width: w + 6, height: h + 6 };
          if (!same(seen, goal)) throw stop("The edges you see land at " + frameText(seen) + " pt instead of " + frameText(goal) + " pt.");
          return (turns ? "A turned, outlined shape" : "An outlined shape") + " lands on the line";
        });
      });
    } },
    { id: "picture", after: "slide", name: "Placing a picture", need: R.supported, api: "1.8", can: "rebuild slides", run: function (t) {
      var c = document.createElement("canvas"), g = c.getContext("2d");
      c.width = 40; c.height = 20;
      g.fillStyle = "#0071E3"; g.fillRect(0, 0, 40, 20);
      var bytes = ST.zip.b64ToBytes(c.toDataURL("image/png").split(",")[1]);
      return onScratch(t, function (context) {
        return R.edit(context, function (doc, extra) {
          if (!named(doc, t.mark)) return { count: 0 }; // another slide got selected: leave it alone
          var xml = R.shapes.picture(R.maxId(doc) + 1, t.mark + " cropped", { x: PIC.left, y: PIC.top, w: PIC.width, h: PIC.height }, extra.addImage(bytes, "png"));
          doc.getElementsByTagNameNS(R.NS_P, "spTree")[0].appendChild(doc.importNode(new DOMParser().parseFromString(xml, "application/xml").documentElement, true));
          return { count: 1 };
        }).then(function (r) {
          if (!r.count) throw stop(MOVED);
          return "The slide was swapped for an edited copy";
        });
      });
    } },
    { id: "crop", name: "Cropping", after: "picture", need: R.supported, api: "1.8", can: "rebuild slides", run: function (t) {
      return onScratch(t, function (context, slide) {
        var shapes = slide.shapes, frame = { left: PIC.left + 56, top: PIC.top, width: PIC.height, height: PIC.height }, side = 56 / PIC.width;
        shapes.load("items/id,items/name,items/left,items/top,items/width,items/height");
        return context.sync().then(function () {
          var pic = shapes.items.filter(function (s) { return s.name === t.mark + " cropped"; })[0];
          if (!pic) throw stop("The test picture isn't on the slide.");
          return ST.crop.apply(context, [{ shape: pic, frame: frame, anchor: { x: 0.5, y: 0.5 } }]);
        }).then(function (r) {
          if (!r.cropped) throw stop("The test picture couldn't be found in the slide.");
          return saved(context, t.mark + " cropped");
        }).then(function (el) {
          var c = R.readCrop(el), b = R.readBox(el);
          if (!same(b, frame) || !near(c.l * 100, side * 100) || !near(c.r * 100, side * 100)) throw stop("The picture's frame is " + frameText(b) + " pt instead of " + frameText(frame) + " pt, or it is stretched.");
          return "Cropped to a square, not stretched";
        });
      });
    } },
    { id: "deck", name: "Your slides", need: function () { return ST.supports("1.5"); }, api: "1.5", can: "remove slides", run: tidy }
  ];

  // ---------- Running ----------
  // Removes the scratch slide and compares the slides with the ones at the start
  function tidy(t) {
    if (!t.before) return Promise.resolve("Nothing was added");
    return PowerPoint.run(function (context) {
      return scratch(context, t).then(function (list) {
        list.forEach(function (s) { s.delete(); });
        var slides = context.presentation.slides;
        return context.sync().then(function () { slides.load("items/id"); return context.sync(); }).then(function () {
          var now = slides.items.map(function (s) { return s.id; }).filter(function (id) { return t.before.indexOf(id) >= 0; });
          if (now.join() !== t.before.join()) throw stop("The scratch slide is removed, but your slides were moved or deleted during the check. Look through them before you save.");
          return (list.length ? "Scratch slide removed, y" : "Y") + "our " + ST.plural(now.length, "slide") + " untouched";
        });
      });
    }).catch(function (e) {
      throw e && e.friendly ? e : stop("The scratch slide couldn't be removed. Delete the slide at the end that says Slide Tools check. " + ST.errorText(e));
    });
  }
  // What was selected, as a function that selects it again
  function keepSelection() {
    return PowerPoint.run(function (context) {
      var slides = context.presentation.getSelectedSlides(), shapes = context.presentation.getSelectedShapes();
      slides.load("items/id"); shapes.load("items/id");
      return context.sync().then(function () {
        var ids = function (c) { return c.items.map(function (x) { return x.id; }); };
        return [ids(slides), ids(shapes)];
      });
    }).catch(function () { return [[], []]; }).then(function (was) {
      return function () {
        if (!was[0].length) return;
        return PowerPoint.run(function (context) {
          context.presentation.setSelectedSlides(was[0]);
          return context.sync().then(function () {
            if (was[1].length) context.presentation.slides.getItem(was[0][0]).setSelectedShapes(was[1]);
            return context.sync();
          });
        }).catch(function () { /* the slides are fine, only the selection is lost */ });
      };
    });
  }
  function about() {
    var d = {}, api = 0;
    try { d = Office.context.diagnostics || {}; } catch (e) { /* not reported here */ }
    for (var n = 1; n <= 30; n++) if (ST.supports("1." + n)) api = n;
    return { version: ST.version, install: +(/[?&]install=(\d+)/.exec(location.search) || [])[1] || 0, host: d.version || "", platform: d.platform || "", api: api ? "1." + api : "" };
  }
  // Runs every test and resolves, never rejects, to plain data:
  // { version, install, host, platform, api, ok, results: [{ id, name, state, detail }] }
  function run() {
    var out = about(), t = { before: null, mark: "Slide Tools check " + Date.now(), added: null }, done = {};
    out.results = [];
    function note(test, state, detail) {
      done[test.id] = state;
      out.results.push({ id: test.id, name: test.name, state: state, detail: detail });
    }
    function attempt(test) {
      if (!test.need()) { note(test, "missing", ST.unsupportedText(test.can, ST.supports(test.api) ? "" : test.api) + " Update Office to get it."); return Promise.resolve(); }
      if (test.after && done[test.after] !== "pass") { note(test, "skipped", "An earlier test has to pass first."); return Promise.resolve(); }
      return Promise.resolve().then(function () { return test.run(t); }).then(function (found) { note(test, "pass", found); }, function (e) {
        if (window.console) console.error(e);
        note(test, "fail", ST.errorText(e));
      });
    }
    var back = null;
    running = true;
    return (ST.supports("1.5") ? keepSelection() : Promise.resolve(null)).then(function (f) {
      back = f;
      return TESTS.reduce(function (p, test) { return p.then(function () { return attempt(test); }); }, Promise.resolve());
    }).then(function () { return back && back(); }).then(function () {
      running = false;
      out.ok = out.results.every(function (r) { return r.state === "pass"; });
      return out;
    });
  }

  // ---------- The menu item ----------
  function report(r) {
    return ["Slide Tools check", "Slide Tools " + r.version + ", install " + (r.install || "old"),
      "PowerPoint " + (r.host || "version unknown") + (r.platform ? ", " + r.platform : "") + ", PowerPoint API " + (r.api || "unknown"), ""]
      .concat(r.results.map(function (x) { return STATES[x.state] + ": " + x.name + ". " + x.detail; })).join("\n");
  }
  function show() {
    if (!ST.needOffice()) return;
    if (running || R.isBusy()) { ST.toast("The slide is still being updated. Try again in a moment.", true); return; }
    ST.sheet("Checking this PowerPoint", ST.html('<p class="sheet-text">Trying things out on a scratch slide at the end of your deck, which is removed again. Leave PowerPoint alone until the results show.</p>'));
    return run().then(function (r) {
      var bad = r.results.filter(function (x) { return x.state !== "pass"; }).length;
      ST.sheet("PowerPoint check", ST.html('<p class="sheet-text">' + (bad ? bad + " of " + r.results.length + " didn't pass. Copy the results and send them to whoever looks after Slide Tools." : "Everything passed.") + "</p>" +
        '<table class="shortcut-table">' + r.results.map(function (x) {
          return "<tr><td>" + ST.esc(x.name) + (x.state === "pass" ? "" : '<div class="sheet-text">' + ST.esc(x.detail) + "</div>") + '</td><td class="keys">' + (x.state === "pass" ? STATES.pass : '<span class="badge">' + STATES[x.state] + "</span>") + "</td></tr>";
        }).join("") + '</table><textarea id="checkText" class="sheet-code" rows="5" readonly aria-label="The results as text" hidden></textarea><button class="btn primary" id="checkCopy">Copy results</button>'));
      $("checkText").value = report(r);
      $("checkCopy").addEventListener("click", function () {
        var done = function () { ST.toast("Results copied. Paste them into an email or message."); };
        var byHand = function () { var b = $("checkText"); b.hidden = false; b.focus(); b.select(); ST.toast("Press Ctrl+C to copy the selected results."); };
        if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText($("checkText").value).then(done, byHand); else byHand();
      });
    });
  }

  ST.selfcheck = { run: run, show: show };
})();

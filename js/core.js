/* Slide Tools core: shared state, saved settings, the formula evaluator,
   grid maths, selection tracking and PowerPoint helpers.
   Every tool file talks to the panel through window.ST. */
(function () {
  "use strict";

  var PT = 72;
  var SETTINGS_KEY = "slideToolsSettings";

  var ST = window.ST = {
    PT: PT,
    MAX_COLS: 12,
    MAX_ROWS: 8,
    FRACTIONS: [0.125, 0.25, 0.5, 0.75, 1, 0],
    FRACTION_ORDER: [5, 0, 1, 2, 3, 4], // None first; indexes stay stable for saved settings
    FRACTION_LABELS: ["1/8", "1/4", "1/2", "3/4", "1", "None"],
    state: {},
    defaults: {},
    grid: {},
    selection: { count: 0, w: 0, h: 0, items: [] },
    inOffice: false,
    tools: []
  };

  ST.$ = function (id) { return document.getElementById(id); };

  // ---------- Events ----------
  // Tools are built when first opened, which can be after "ready". A "ready" handler added
  // late runs straight away, so a tool built later starts the same way as one built at load.
  var handlers = {}, readyFired = false;
  // A handler can name the tool it belongs to. Its "change", "selection" and "layout"
  // handlers then wait while that tool is closed, and run once when it opens again.
  var OWNED = { change: true, selection: true, layout: true };
  ST.on = function (name, fn, owner) {
    if (owner && OWNED[name]) fn.owner = owner;
    (handlers[name] = handlers[name] || []).push(fn);
    if (name === "ready" && readyFired) setTimeout(function () { try { fn(); } catch (e) { if (window.console) console.error(e); } }, 0);
  };
  ST.emit = function (name, data) {
    if (name === "ready") readyFired = true;
    (handlers[name] || []).slice().forEach(function (fn) {
      if (fn.owner && ST.isOpen && !ST.isOpen(fn.owner)) { (missed[fn.owner] = missed[fn.owner] || {})[name] = true; return; }
      try { fn(data); } catch (e) { if (window.console) console.error(e); }
    });
  };
  // Runs the handlers a tool missed while it was closed, once per event.
  var missed = {};
  ST.catchUp = function (owner) {
    var m = missed[owner];
    if (!m) return;
    delete missed[owner];
    ["change", "selection", "layout"].forEach(function (name) {
      if (!m[name]) return;
      (handlers[name] || []).forEach(function (fn) {
        if (fn.owner === owner) { try { fn(); } catch (e) { if (window.console) console.error(e); } }
      });
    });
  };
  // Lets a tool built late catch up: the handlers added since a count was taken.
  ST.handlerCount = function (name) { return (handlers[name] || []).length; };
  ST.handlersFrom = function (name, from) { return (handlers[name] || []).slice(from); };

  // ---------- Lists saved in the presentation ----------
  // Styles, colours and presets are saved as JSON in presentation tags, split into parts
  // because a tag holds a limited length: KEY_N is the number of parts, KEY_0... the parts.
  // Lists asked for together are read together: two round trips for all of them.
  // KEY_TOP, when a list saves one, is the highest item id the list has ever handed out.
  var TAG_PART = 2000, tagCache = {}, tagQueue = null, tops = {};
  ST.tagStore = {
    // Resolves to the saved value, or null when nothing is saved. Read once, then cached.
    get: function (key) {
      if (tagCache[key]) return tagCache[key];
      if (!tagQueue) {
        tagQueue = {};
        setTimeout(readTags, 0);
      }
      var job = tagQueue[key] = {};
      tagCache[key] = new Promise(function (resolve, reject) { job.resolve = resolve; job.reject = reject; });
      // A failed read can be tried again later
      tagCache[key].catch(function () { delete tagCache[key]; });
      return tagCache[key];
    },
    // top (optional): saved as KEY_TOP in the same round trip
    save: function (key, value, top) {
      tagCache[key] = Promise.resolve(value);
      var text = JSON.stringify(value), parts = [];
      for (var i = 0; i < text.length; i += TAG_PART) parts.push(text.slice(i, i + TAG_PART));
      return PowerPoint.run(function (context) {
        var tags = context.presentation.tags, old = tags.getItemOrNullObject(key + "_N");
        old.load("value");
        return context.sync().then(function () {
          var oldN = old.isNullObject ? 0 : parseInt(old.value, 10) || 0;
          parts.forEach(function (p, i) { tags.add(key + "_" + i, p); });
          for (var j = parts.length; j < oldN; j++) tags.delete(key + "_" + j);
          tags.add(key + "_N", String(parts.length));
          if (top) tags.add(key + "_TOP", String(top));
          return context.sync();
        });
      });
    },
    // The KEY_TOP read with the list, or 0 when none was saved
    top: function (key) { return tops[key] || 0; },
    // For testing: forget what was read
    clear: function () { tagCache = {}; tops = {}; }
  };
  function readTags() {
    var jobs = tagQueue, keys = Object.keys(jobs);
    tagQueue = null;
    PowerPoint.run(function (context) {
      var tags = context.presentation.tags;
      var counts = keys.map(function (k) { var c = tags.getItemOrNullObject(k + "_N"); c.load("value"); return c; });
      var topTags = keys.map(function (k) { var c = tags.getItemOrNullObject(k + "_TOP"); c.load("value"); return c; });
      return context.sync().then(function () {
        topTags.forEach(function (c, n) { if (!c.isNullObject) tops[keys[n]] = Math.max(tops[keys[n]] || 0, parseInt(c.value, 10) || 0); });
        var parts = counts.map(function (c, n) {
          var len = c.isNullObject ? 0 : parseInt(c.value, 10) || 0, list = [];
          for (var i = 0; i < len; i++) { var t = tags.getItemOrNullObject(keys[n] + "_" + i); t.load("value"); list.push(t); }
          return list;
        });
        var any = parts.some(function (l) { return l.length; });
        return (any ? context.sync() : Promise.resolve()).then(function () {
          keys.forEach(function (k, n) {
            try {
              var text = parts[n].map(function (t) { return t.isNullObject ? "" : t.value; }).join("");
              jobs[k].resolve(text ? JSON.parse(text) : null);
            } catch (e) { jobs[k].reject(e); }
          });
        });
      });
    }).catch(function (e) { keys.forEach(function (k) { jobs[k].reject(e); }); });
  }

  // ---------- Libraries: lists of items saved in the presentation ----------
  // One helper for every saved list (text, shape, table and chart styles, animation presets),
  // so each tool only says what its items are. The tool keeps its own list variable and hands
  // over get and set. o:
  //   key       presentation tag key, such as "SLIDETOOLS_CHARTSTYLES"
  //   noun      what the list holds, for messages: "chart styles"
  //   get, set  read and replace the tool's list
  //   props     the item field that pending() compares with item.applied ("props" or "font")
  //   maxId     highest id allowed (nextId gives 0 when full), or none for no limit
  //   before    run before the first read, such as reading text styles too
  //   migrate   fixes older saved items in place after a read
  //   seed      fills an empty list with a starting item
  //   loaded    run once the list is read (render, and anything else the tool needs)
  //   saved     run before each save (usually render)
  //   quiet     true to start with an empty list, without a message, when a read fails
  //   share     a part for Share settings (see ST.shareable in js/share.js), without ensure,
  //             list and put, which the library fills in. Without out, an item goes in the code
  //             as its id, name and props field
  ST.library = function (o) {
    // top: the highest id ever handed out, saved with the list, so a deleted item's id is never
    // given to a new one. Shapes and text keep the ids of styles that were deleted.
    var lib = { loaded: false }, loading = null, top = 0;
    function highest(list) { return list.reduce(function (m, s) { return typeof s.id === "number" && s.id > m ? s.id : m; }, top); }
    function finish() {
      var list = o.get();
      top = highest(list);
      if (o.migrate) o.migrate(list);
      if (o.seed) o.seed(list);
      lib.loaded = true;
      if (o.loaded) o.loaded(list);
      return o.get();
    }
    lib.ensure = function () {
      if (loading) return loading;
      if (o.before) o.before();
      if (!ST.inOffice || !ST.supports("1.3")) { loading = Promise.resolve(finish()); return loading; }
      loading = ST.tagStore.get(o.key).then(function (v) { o.set(v || []); top = Math.max(top, ST.tagStore.top(o.key)); }, function () {
        o.set([]);
        if (!o.quiet) ST.toast("Couldn't read the " + o.noun + " saved in this presentation.", true);
      }).then(finish);
      return loading;
    };
    lib.save = function () {
      if (o.saved) o.saved(o.get());
      top = highest(o.get());
      if (!ST.inOffice || !ST.supports("1.3")) return Promise.resolve();
      return ST.tagStore.save(o.key, o.get(), top).catch(function (e) { ST.toast("Couldn't save " + o.noun + ": " + ST.reason(e), true); });
    };
    // Replaces the list as if it had been read, without saving (for tests), or with saving (put)
    lib.set = function (list) { o.set(list); top = highest(list); lib.loaded = true; loading = Promise.resolve(list); if (o.saved) o.saved(list); };
    lib.put = function (list) { o.set(list); lib.loaded = true; loading = Promise.resolve(list); return lib.save(); };
    lib.byId = function (id) { return o.get().filter(function (s) { return s.id === id; })[0]; };
    // The id for a new item in list (the tool's list when left out): one above every id handed
    // out before, or 0 when the list is full.
    // shortcut: past maxId (text styles: 63) the lowest free id is reused, so text still coded with
    // a deleted style's id links to the new one. Fine below 63 ids ever made in one presentation.
    lib.nextId = function (list) {
      list = list || o.get();
      var high = highest(list);
      if (!o.maxId || high < o.maxId) return high + 1;
      for (var i = 1; i <= o.maxId; i++) if (!list.some(function (s) { return s.id === i; })) return i;
      return 0;
    };
    // True when an item has changes not yet pushed to the slides that use it
    lib.pending = function (s) { return JSON.stringify(s[o.props]) !== JSON.stringify(s.applied); };
    if (o.share && ST.shareable) {
      var part = {};
      Object.keys(o.share).forEach(function (k) { part[k] = o.share[k]; });
      // By default the code holds each item's id, name and saved settings
      if (!part.out) part.out = function (s) { var x = { id: s.id, name: s.name }; x[o.props] = s[o.props]; return x; };
      part.ensure = lib.ensure; part.list = o.get; part.put = lib.put; part.nextId = lib.nextId;
      ST.shareable(part);
    }
    return lib;
  };

  // ---------- Saved settings ----------
  // Tool values live in one flat object so older saved settings keep working.
  ST.addDefaults = function (values) {
    Object.keys(values).forEach(function (k) { ST.defaults[k] = values[k]; });
  };
  ST.loadState = function () {
    var saved = null;
    try { saved = ST.readJson(localStorage.getItem(SETTINGS_KEY)); } catch (e) { saved = null; }
    var merged = {};
    Object.keys(ST.defaults).forEach(function (k) { merged[k] = ST.deepCopy(ST.defaults[k]); });
    if (saved) Object.keys(saved).forEach(function (k) { merged[k] = saved[k]; });
    ST.state = merged;
  };
  var saveTimer = null;
  ST.save = function () {
    clearTimeout(saveTimer); saveTimer = null;
    try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(ST.state)); } catch (e) { /* storage unavailable */ }
  };
  // Typing saves after a short pause instead of on every key. Whatever is waiting is written
  // when the panel closes or goes out of view.
  ST.saveSoon = function () {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(ST.save, 300);
  };
  function flushSave() { if (saveTimer) ST.save(); }
  window.addEventListener("pagehide", flushSave);
  document.addEventListener("visibilitychange", function () { if (document.visibilityState === "hidden") flushSave(); });
  ST.resetKeys = function (keys) {
    keys.forEach(function (k) { ST.state[k] = ST.deepCopy(ST.defaults[k]); });
    ST.save();
  };

  // ---------- Formula evaluator ----------
  // Supports + - * / brackets, numbers, names, and implicit multiplication like 2col.
  // opts.plain (optional): what a plain number means in a length box, in inches (g, for steps of
  // g). Each value then carries a degree, 0 for a plain number and 1 for a length (a unit, the own
  // name, or a name in opts.lengths), and a plain number added to a length, or a plain result, is
  // multiplied by opts.plain. Without opts, plain numbers are inches, as always.
  var UNIT = "unitq"; // a reserved name for "one inch", which has no "in" in it
  // "1 1/2" as "1.5", before spaces are dropped (which would read it as 11/2)
  function mixed(text) {
    return String(text || "").replace(/(^|[^\d.])(\d+)\s+(\d+)\/(\d+)(?![\d.])/g, function (m, pre, a, b, c) { return +c ? pre + (+a + b / c) : m; });
  }
  ST.evaluate = function (text, vars, ownName, opts) {
    var t = mixed(text).toLowerCase().replace(/\s+/g, "").replace(/"/g, "in");
    // Units: points, centimetres, millimetres and inches become lengths in inches
    t = t.replace(/(\d*\.?\d+)pt/g, "($1/72*" + UNIT + ")").replace(/(\d*\.?\d+)cm/g, "($1/2.54*" + UNIT + ")")
      .replace(/(\d*\.?\d+)mm/g, "($1/25.4*" + UNIT + ")").replace(/(\d*\.?\d+)in/g, "($1*" + UNIT + ")").replace(/in/g, "");
    if (!t) return null;
    if (ownName && "*/+".indexOf(t.charAt(0)) >= 0) t = ownName + t;
    var plain = opts && opts.plain > 0 ? opts.plain : 0, lengths = (opts && opts.lengths) || {};
    var pos = 0;
    function peek() { return t.charAt(pos); }
    function fail() { throw new Error("bad"); }
    // A plain number next to a length becomes a length
    function lift(x, other) { return plain && x.d === 0 && other.d === 1 ? { v: x.v * plain, d: 1 } : x; }
    function sum() {
      var v = product();
      while (peek() === "+" || peek() === "-") {
        var op = t.charAt(pos++), r = product();
        var a = lift(v, r), b = lift(r, v);
        v = { v: op === "+" ? a.v + b.v : a.v - b.v, d: Math.max(a.d, b.d) };
      }
      return v;
    }
    function product() {
      var v = factor(), r;
      for (;;) {
        var c = peek();
        if (c === "*") { pos++; r = factor(); v = { v: v.v * r.v, d: v.d + r.d }; }
        else if (c === "/") { pos++; r = factor(); if (r.v === 0) fail(); v = { v: v.v / r.v, d: v.d - r.d }; }
        else if (c === "(" || /[a-z]/.test(c)) { r = factor(); v = { v: v.v * r.v, d: v.d + r.d }; }
        else break;
      }
      return v;
    }
    function factor() {
      var c = peek(), v;
      if (c === "-") { pos++; v = factor(); return { v: -v.v, d: v.d }; }
      if (c === "+") { pos++; return factor(); }
      if (c === "(") { pos++; v = sum(); if (peek() !== ")") fail(); pos++; return v; }
      var m = /^\d*\.?\d+|^\d+\.?/.exec(t.slice(pos));
      if (m) { pos += m[0].length; return { v: parseFloat(m[0]), d: 0 }; }
      m = /^[a-z]+/.exec(t.slice(pos));
      if (m) {
        pos += m[0].length;
        if (m[0] === UNIT) return { v: 1, d: 1 };
        if (!vars || !(m[0] in vars) || vars[m[0]] === null) fail();
        return { v: vars[m[0]], d: m[0] === ownName || lengths[m[0]] ? 1 : 0 };
      }
      fail();
    }
    try {
      var result = sum();
      if (pos !== t.length || !isFinite(result.v)) return null;
      return plain && result.d === 0 ? result.v * plain : result.v;
    } catch (e) { return null; }
  };
  // Explains why a formula can't be read, in a few words, or returns "" when it reads fine.
  ST.formulaProblem = function (text, vars, opts) {
    var raw = String(text || "").trim();
    if (!raw || ST.evaluate(raw, vars, null, opts) !== null) return "";
    var t = raw.toLowerCase().replace(/\s+/g, "");
    var last = t.charAt(t.length - 1);
    if ("+-*/(".indexOf(last) >= 0) return "ends with " + last;
    var open = (t.match(/\(/g) || []).length, close = (t.match(/\)/g) || []).length;
    if (open !== close) return "has a bracket that isn't closed";
    var names = (t.replace(/(\d*\.?\d+)(pt|cm|mm|in)/g, "$1").match(/[a-z]+/g) || []);
    for (var i = 0; i < names.length; i++) {
      if (!vars || !(names[i] in vars)) return "uses " + names[i] + ", which isn't a name it knows";
      if (vars[names[i]] === null) return "uses " + names[i] + ", which needs a selected shape";
    }
    return "can't be read";
  };
  // Like ST.evaluate, but for boxes measured in points: plain numbers are points, the grid
  // names are in points too, and a box starting with + * or / works from ownPt (the current value).
  ST.ptVars = function (extra) {
    var g = ST.grid || ST.calculate(), v = { g: g.spacing * 72, col: g.widths[0] * 72, row: g.cellH * 72, gap: g.gapH * 72, vgap: g.gapV * 72 };
    Object.keys(extra || {}).forEach(function (k) { v[k] = extra[k]; });
    return v;
  };
  function toPtText(text) {
    return mixed(text).toLowerCase().replace(/\s+/g, "")
      .replace(/(\d*\.?\d+)pt/g, "($1)").replace(/(\d*\.?\d+)cm/g, "($1*72/2.54)")
      .replace(/(\d*\.?\d+)mm/g, "($1*72/25.4)").replace(/(\d*\.?\d+)(in|")/g, "($1*72)");
  }
  ST.evaluatePt = function (text, ownPt, extra) {
    var vars = ST.ptVars(extra), own = typeof ownPt === "number" && isFinite(ownPt);
    if (own) vars.size = ownPt;
    return ST.evaluate(toPtText(text), vars, own ? "size" : null);
  };
  // Why a points box can't be read, or "" when it reads fine
  ST.ptProblem = function (text, ownPt, extra) {
    var vars = ST.ptVars(extra);
    if (typeof ownPt === "number") vars.size = ownPt;
    else vars.size = null;
    return ST.formulaProblem(toPtText(text), vars).replace("needs a selected shape", "needs selected text");
  };
  // A length in inches as steps of g, as a decimal: "6g", "2.5g" or "3.375g" when it lands on
  // whole, half, quarter or eighth steps (within a quarter point), otherwise "≈3.33g".
  ST.gText = function (inches) {
    var g = ST.grid && ST.grid.spacing;
    if (!(g > 0) || !isFinite(inches)) return "";
    var n = inches / g, e = Math.round(n * 8);
    if (Math.abs(inches - e * g / 8) * 72 <= 0.25) return String(e / 8) + "g";
    return "\u2248" + (Math.round(n * 100) / 100) + "g";
  };
  ST.num = function (text) {
    var v = ST.evaluate(text, null, null);
    return v === null ? 0 : v;
  };
  // A number box in an editor: its value to two decimal places, at most max, or fallback when
  // the box is empty, can't be read or is below zero.
  ST.fieldNumber = function (el, fallback, max) {
    var v = ST.evaluate(el ? el.value : "", null, null);
    return v === null || v < 0 ? fallback : Math.min(max || 1e6, Math.round(v * 100) / 100);
  };
  ST.nice = function (x) { return String(Math.round(x * 1000) / 1000); };
  // Five decimal places, enough that 30 pt (0.41667 in) steps don't drift across a slide.
  ST.exact = function (x) { return String(Math.round(x * 100000) / 100000); };
  // A readout line: words in the interface type, measurements (numbers with their units and
  // steps of g) in the mono face, so figures read like a ruler and messages read like sentences.
  ST.readout = function (el, text) {
    if (!el) return;
    el.innerHTML = ST.esc(text).replace(/(≈|about )?-?\d[\d.,]*(?:\s?(?:in|pt|cm|mm|g|%|s))?(?:\s?[x×]\s?(?:≈|about )?-?\d[\d.,]*(?:\s?(?:in|pt|cm|mm|g|%|s))?)*/g, function (m) { return '<span class="num">' + m + "</span>"; });
  };
  ST.plural = function (n, word) { return n + " " + word + (n === 1 ? "" : "s"); };

  // ---------- Small shared helpers ----------
  // Text made safe for innerHTML and attributes. null and undefined give "".
  ST.esc = function (t) {
    return String(t === null || t === undefined ? "" : t).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; });
  };
  // ["a", "b", "c"] gives "a, b and c"
  ST.joinWords = function (list) { return list.length < 2 ? list.join("") : list.slice(0, -1).join(", ") + " and " + list[list.length - 1]; };
  // Parsed JSON text, or fallback when the text is empty or broken. An object fallback
  // also stands in for a value that isn't an object.
  ST.readJson = function (text, fallback) {
    if (fallback === undefined) fallback = null;
    var v = null;
    try { v = JSON.parse(text || "null"); } catch (e) { v = null; }
    if (v === null || (fallback && typeof fallback === "object" && typeof v !== "object")) return fallback;
    return v;
  };
  ST.deepCopy = function (v) { return v && typeof v === "object" ? JSON.parse(JSON.stringify(v)) : v; };
  var colourCanvas = null;
  ST.color = {
    // "#RRGGBB" as [hue 0 to 360, saturation 0 to 1, lightness 0 to 1]
    toHsl: function (hex) {
      var r = parseInt(hex.substr(1, 2), 16) / 255, g = parseInt(hex.substr(3, 2), 16) / 255, b = parseInt(hex.substr(5, 2), 16) / 255;
      var mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2, h = 0, s = 0, d = mx - mn;
      if (d) {
        s = d / (1 - Math.abs(2 * l - 1));
        if (mx === r) h = ((g - b) / d) % 6; else if (mx === g) h = (b - r) / d + 2; else h = (r - g) / d + 4;
        h *= 60; if (h < 0) h += 360;
      }
      return [h, s, l];
    },
    fromHsl: function (h, s, l) {
      var c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs((h / 60) % 2 - 1)), m = l - c / 2, r = 0, g = 0, b = 0;
      if (h < 60) { r = c; g = x; } else if (h < 120) { r = x; g = c; } else if (h < 180) { g = c; b = x; }
      else if (h < 240) { g = x; b = c; } else if (h < 300) { r = x; b = c; } else { r = c; b = x; }
      // Office rounds halves down, so 50% grey is #7F7F7F.
      return "#" + [r, g, b].map(function (v) { return ("0" + Math.round((v + m) * 255 - 1e-6).toString(16)).slice(-2); }).join("").toUpperCase();
    },
    // A shade the way Office writes it: lightness times mod, plus off (both 0 to 1)
    shade: function (hex, mod, off) {
      var h = ST.color.toHsl(hex);
      return ST.color.fromHsl(h[0], h[1], Math.min(1, Math.max(0, h[2] * (mod === undefined ? 1 : mod) + (off || 0))));
    },
    // Any CSS colour as "#RRGGBB", or null when it isn't one
    norm: function (c) {
      c = String(c === null || c === undefined ? "" : c).trim();
      if (/^#?[0-9a-f]{6}$/i.test(c)) return ("#" + c.replace("#", "")).toUpperCase();
      try {
        colourCanvas = colourCanvas || document.createElement("canvas").getContext("2d");
        // A colour the canvas can't read leaves the old fill, so it must give the same answer from two starts
        colourCanvas.fillStyle = "#000000"; colourCanvas.fillStyle = c;
        var a = colourCanvas.fillStyle;
        colourCanvas.fillStyle = "#ffffff"; colourCanvas.fillStyle = c;
        return a === colourCanvas.fillStyle && /^#[0-9a-f]{6}$/i.test(a) ? a.toUpperCase() : null;
      } catch (e) { return null; }
    },
    // "#RRGGBB" (or "RRGGBB") as [r, g, b] from 0 to 255. Missing or bad parts read as 0.
    toRgb: function (hex) {
      hex = String(hex || "#000000").replace("#", "");
      return [0, 2, 4].map(function (i) { return parseInt(hex.substr(i, 2), 16) || 0; });
    },
    // [r, g, b] from 0 to 255 as "#RRGGBB"
    fromRgb: function (c) { return "#" + c.map(function (v) { return ("0" + v.toString(16)).slice(-2); }).join("").toUpperCase(); },
    // Typed hex such as "1d1d1f" or "#1D1D1F" as "#1D1D1F", or null when it isn't six hex digits
    hex: function (text) {
      var v = String(text === null || text === undefined ? "" : text).trim();
      return /^#?[0-9a-f]{6}$/i.test(v) ? ("#" + v.replace("#", "")).toUpperCase() : null;
    },
    // Perceived brightness of "#RRGGBB", from 0 to 255
    luma: function (hex) {
      var n = parseInt(String(hex).replace("#", ""), 16);
      return 0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
    }
  };

  // ---------- Walking the deck ----------
  ST.deck = {
    // Every shape in the deck that keep(shape) accepts, looking inside groups where the host can.
    // Resolves to { entries: [{ shape, si, sid, path, names }], groups, slides } where path leads through
    // groups and names holds the name of each shape on it. groups lists the groups on the slides themselves, in the same form.
    walk: function (context, keep) {
      var slides = context.presentation.slides, entries = [], groups = [], outer = [], useGroups = ST.supports("1.8");
      slides.load("items/id");
      function collect(sh, si, sid, up) {
        var path = (up ? up.path : []).concat([sh.id]), e = { shape: sh, si: si, sid: sid, path: path, names: (up ? up.names : []).concat([sh.name]) };
        if (sh.type === "Group") { if (path.length === 1) outer.push(e); if (useGroups) groups.push(e); return; }
        if (keep(sh)) entries.push(e);
      }
      function expand() {
        if (!groups.length) return Promise.resolve();
        var gs = groups; groups = [];
        gs.forEach(function (g) { g.shape.group.shapes.load("items/id,items/type,items/name"); });
        return context.sync().then(function () {
          gs.forEach(function (g) { g.shape.group.shapes.items.forEach(function (c) { collect(c, g.si, g.sid, g); }); });
          return expand();
        });
      }
      return context.sync().then(function () {
        slides.items.forEach(function (sl) { sl.shapes.load("items/id,items/type,items/name"); });
        return context.sync();
      }).then(function () {
        slides.items.forEach(function (sl, si) { sl.shapes.items.forEach(function (sh) { collect(sh, si, sl.id); }); });
        return expand();
      }).then(function () { return { entries: entries, groups: outer, slides: slides.items }; });
    },
    // The shape at path on slide sid, as walk found it
    shapeAt: function (context, sid, path) {
      var shape = context.presentation.slides.getItem(sid).shapes.getItem(path[0]);
      for (var i = 1; i < path.length; i++) shape = shape.group.shapes.getItem(path[i]);
      return shape;
    }
  };

  // ---------- Shared controls ----------
  // The swatch for a colour box: a CSS colour, or a theme colour such as accent1/50 once a theme has been read
  function swatch(v) { return v ? ST.color.norm(v) || (ST.theme && ST.theme.preview(v)) : null; }
  var EDIT_ICON = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M10.5 2.5l3 3L6 13H3v-3l7.5-7.5z"/></svg>';
  ST.ui = {
    // A small text button added to el, such as Unlink beside a style status
    linkButton: function (el, label, onClick) {
      var b = document.createElement("button");
      b.className = "link-btn";
      b.textContent = label;
      b.addEventListener("click", onClick);
      el.appendChild(b);
      return b;
    },
    // Segmented buttons, the one way to make them. options are [[value, label, title?]].
    // seg fills an empty element and wires it. segHtml gives the markup for a tool's MARKUP
    // string (labels may hold HTML, such as &uarr;), and onSeg wires it once it's on the page.
    seg: function (el, options, onPick) {
      options.forEach(function (o) {
        var b = document.createElement("button");
        b.textContent = o[1];
        b.setAttribute("data-v", o[0]);
        if (o[2]) b.title = o[2];
        el.appendChild(b);
      });
      return ST.ui.onSeg(el, onPick);
    },
    segHtml: function (id, options) {
      return '<div class="seg seg' + options.length + '" id="' + id + '">' + options.map(function (o) {
        return '<button data-v="' + o[0] + '"' + (o[2] ? ' title="' + o[2] + '"' : "") + ">" + o[1] + "</button>";
      }).join("") + "</div>";
    },
    // Calls onPick(value, button) when a button with a data-v inside el is clicked
    onSeg: function (el, onPick) {
      Array.prototype.forEach.call(el.querySelectorAll("[data-v]"), function (b) {
        b.addEventListener("click", function (e) { e.preventDefault(); onPick(b.getAttribute("data-v"), b); });
      });
      return el;
    },
    // Tab buttons: shows those whose data-v is in have, marks tab, and hides the row when only one is left
    tabs: function (el, have, tab) {
      var count = 0;
      Array.prototype.forEach.call(el.children, function (b) {
        var v = b.getAttribute("data-v");
        b.hidden = !have[v]; b.classList.toggle("on", v === tab); b.setAttribute("aria-pressed", String(v === tab));
        if (have[v]) count++;
      });
      el.style.gridTemplateColumns = "repeat(" + count + ", 1fr)";
      el.hidden = count < 2;
    },
    // An On/Off select
    onOff: function (id, on) {
      return '<select id="' + id + '"><option value="1"' + (on ? " selected" : "") + '>On</option><option value="0"' + (on ? "" : " selected") + ">Off</option></select>";
    },
    // A colour picker with its hex box. The text box has the id, the picker id + "Pick".
    // Wire the pairs with ST.ui.wireColours once they're on the page.
    colourField: function (id, value, placeholder) {
      if (ST.palette && ST.palette.ensure) ST.palette.ensure(); // the picker suggests the Colours list
      var c = swatch(value) || "#000000";
      return '<div class="color-field"><input type="color" id="' + id + 'Pick" list="paletteList" value="' + c.toLowerCase() + '"><input type="text" id="' + id + '" value="' + ST.esc(value) + '"' + (placeholder ? ' placeholder="' + ST.esc(placeholder) + '"' : "") + "></div>";
    },
    wireColours: function (root) {
      Array.prototype.forEach.call(root.querySelectorAll(".color-field input[type=color]"), function (pick) {
        var text = document.getElementById(pick.id.replace(/Pick$/, ""));
        if (!text || text === pick) return;
        pick.addEventListener("input", function () { text.value = pick.value.toUpperCase(); text.classList.remove("err"); });
        text.addEventListener("input", function () { var c = swatch(text.value.trim()); if (c) pick.value = c.toLowerCase(); text.classList.remove("err"); });
      });
    },
    // One row of a style list: a button that applies the style (with tile, name, summary and an
    // Edited badge) and an edit button. o: { name, summary, title, tile (a node), edited, editMin, onApply, onEdit }
    styleRow: function (list, o) {
      var row = document.createElement("div");
      row.className = "style-row";
      row.innerHTML = '<button class="style-apply"><span class="style-text"><span class="style-name"></span><span class="style-sum" data-min="2"></span></span>' +
        (o.edited ? '<span class="badge" title="Edited since the last Update all">Edited</span>' : "") +
        '</button><button class="icon-btn"' + (o.editMin ? ' data-min="' + o.editMin + '"' : "") + ' title="Edit style" aria-label="Edit style">' + EDIT_ICON + "</button>";
      var apply = row.querySelector(".style-apply");
      apply.title = o.title || "";
      if (o.tile) apply.insertBefore(o.tile, apply.firstChild);
      row.querySelector(".style-name").textContent = o.name;
      row.querySelector(".style-sum").textContent = o.summary || "";
      apply.addEventListener("click", o.onApply);
      row.querySelector(".icon-btn").addEventListener("click", o.onEdit);
      list.appendChild(row);
      return row;
    },
    // Toggle chips for a list of keys saved in ST.state[key] as "a,b,c", in the order of
    // options ([[value, label]]). Fills el once and marks the chips that are on.
    chips: function (el, key, options) {
      var on = String(ST.state[key] || "").split(",").filter(Boolean);
      if (!el.children.length) {
        options.forEach(function (o) {
          var b = document.createElement("button");
          b.className = "mini-chip";
          b.textContent = o[1];
          b.setAttribute("data-v", o[0]);
          b.addEventListener("click", function () {
            var list = String(ST.state[key] || "").split(","), i = list.indexOf(o[0]);
            if (i >= 0) list.splice(i, 1); else list.push(o[0]);
            ST.state[key] = options.map(function (x) { return x[0]; }).filter(function (k) { return list.indexOf(k) >= 0; }).join(",");
            ST.ui.chips(el, key, options);
            ST.changed();
          });
          el.appendChild(b);
        });
      }
      Array.prototype.forEach.call(el.children, function (b) {
        var isOn = on.indexOf(b.getAttribute("data-v")) >= 0;
        b.classList.toggle("on", isOn);
        b.setAttribute("aria-pressed", String(isOn));
      });
      return el;
    },
    // Marks the button whose data-v is value
    mark: function (el, value) {
      if (el) Array.prototype.forEach.call(el.children, function (b) { b.classList.toggle("on", b.getAttribute("data-v") === String(value)); });
    },
    // A row editor for a list saved in ST.state[key] as text: one line per row, cells joined
    // with " | ", empty rows left out, so saved settings keep the same format. columns are
    // [[label, placeholder, width]], width a share of the row (1 when left out). o.add names the Add button. Enter adds a row under the current
    // one, and pasting several lines, or cells split by | or tabs, fills rows.
    rows: function (el, key, columns, o) {
      o = o || {};
      var n = columns.length, list = [], last = null;
      var blank = function () { return columns.map(function () { return ""; }); };
      el.classList.add("rows-edit");
      el.style.setProperty("--rows-grid", columns.map(function (col) { return "minmax(0, " + (col[2] || 1) + "fr)"; }).join(" "));
      function save() {
        ST.state[key] = list.filter(function (r) { return r.join("").trim(); }).map(function (r) {
          return r.map(function (c) { return c.trim(); }).join(" | ").trim();
        }).join("\n");
        last = ST.state[key];
        ST.changed();
      }
      function focus(i, c) {
        var input = el.querySelector('[data-row="' + i + '"][data-cell="' + (c || 0) + '"]');
        if (input) input.focus();
      }
      function insert(at, rowsIn) {
        Array.prototype.splice.apply(list, [at, 0].concat(rowsIn));
        save(); render(); focus(at + rowsIn.length - 1);
      }
      function render() {
        el.innerHTML = '<div class="rows-head">' + columns.map(function (col) { return "<span>" + ST.esc(col[0]) + "</span>"; }).join("") + "</div>";
        list.forEach(function (r, i) {
          var row = document.createElement("div");
          row.className = "rows-row";
          row.innerHTML = columns.map(function (col, c) {
            return '<input type="text" data-row="' + i + '" data-cell="' + c + '" placeholder="' + ST.esc(col[1] || "") + '" aria-label="' + ST.esc(col[0] + " " + (i + 1)) + '">';
          }).join("") + '<button class="icon-btn" title="Move up">&uarr;</button><button class="icon-btn" title="Move down">&darr;</button><button class="icon-btn" title="Remove row">&times;</button>';
          Array.prototype.forEach.call(row.querySelectorAll("input"), function (input, c) {
            input.value = r[c];
            input.addEventListener("input", function () { r[c] = input.value; save(); });
            input.addEventListener("keydown", function (e) {
              if (e.key === "Enter") { e.preventDefault(); insert(i + 1, [blank()]); }
            });
            input.addEventListener("paste", function (e) {
              var text = e.clipboardData && e.clipboardData.getData("text/plain");
              if (!text || !/[\n|\t]/.test(text.trim())) return;
              var got = ST.splitRows(text.replace(/\t/g, "|"), n); // tabs come from a spreadsheet
              if (!got.length) return;
              e.preventDefault();
              if (r.join("").trim()) insert(i + 1, got);
              else { list.splice(i, 1); insert(i, got); }
            });
          });
          var btns = row.querySelectorAll(".icon-btn");
          btns[0].disabled = i === 0; btns[1].disabled = i === list.length - 1;
          btns[0].addEventListener("click", function () { list.splice(i - 1, 0, list.splice(i, 1)[0]); save(); render(); });
          btns[1].addEventListener("click", function () { list.splice(i + 1, 0, list.splice(i, 1)[0]); save(); render(); });
          btns[2].addEventListener("click", function () {
            list.splice(i, 1);
            if (!list.length) list.push(blank());
            save(); render();
          });
          el.appendChild(row);
        });
        var add = document.createElement("button");
        add.className = "btn small rows-add";
        add.textContent = o.add || "Add row";
        add.addEventListener("click", function () { insert(list.length, [blank()]); });
        el.appendChild(add);
      }
      function load() {
        if (ST.state[key] === last) return; // unchanged, so keep any empty row being filled in
        last = ST.state[key];
        list = ST.splitRows(last, n);
        if (!list.length) list.push(blank());
        render();
      }
      ST.on("reset", load);
      load();
      return el;
    }
  };

  // Lines of a list, split at | into n trimmed cells each. Empty lines are skipped, and a line
  // with more than n cells keeps the rest, joined again, in the last one.
  ST.splitRows = function (text, n) {
    return String(text || "").split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean).map(function (l) {
      var parts = l.split("|").map(function (p) { return p.trim(); });
      while (parts.length < n) parts.push("");
      return parts.slice(0, n - 1).concat([parts.slice(n - 1).join(" | ")]);
    });
  };

  // ---------- Grid maths ----------
  ST.presetById = function (id) {
    var all = ST.PRESETS.concat(ST.state.customPresets || []);
    return all.filter(function (p) { return p.id === id; })[0];
  };
  // "2:1:1" (or "2 1 1", "2,1,1") becomes [2, 1, 1]. Empty gives [], anything else null.
  ST.parseRatio = function (text, max) {
    var t = String(text || "").trim();
    if (!t) return [];
    var parts = t.split(/[\s:,;\/]+/).filter(Boolean).map(function (x) { return ST.evaluate(x, null, null); });
    if (parts.length < 1 || parts.length > max || parts.some(function (v) { return !(v > 0); })) return null;
    return parts;
  };
  function share(total, parts) { var sum = parts.reduce(function (a, b) { return a + b; }, 0); return parts.map(function (p) { return total * p / sum; }); }
  ST.calculate = function () {
    var s = ST.state, num = ST.num;
    var spacing = num(s.spacing);
    var maxW = num(s.maxW), maxH = num(s.maxH);
    var colParts = ST.parseRatio(s.colRatio, ST.MAX_COLS), rowParts = ST.parseRatio(s.rowRatio, ST.MAX_ROWS);
    var cols = colParts && colParts.length ? colParts.length : Math.min(ST.MAX_COLS, Math.max(1, Math.floor(num(s.cols)) || 1));
    var rows = rowParts && rowParts.length ? rowParts.length : Math.min(ST.MAX_ROWS, Math.max(1, Math.floor(num(s.rows)) || 1));
    var gapH = spacing * (ST.FRACTIONS[s.hIdx] || 0);
    var gapV = spacing * (ST.FRACTIONS[s.vIdx] || 0);
    var available = maxW - (cols - 1) * gapH, availableH = maxH - (rows - 1) * gapV;
    var preset = ST.presetById(s.preset);
    var widths, heights, i;
    if (colParts && colParts.length) widths = share(available, colParts);
    else if (preset && preset.weights && cols === 2) widths = share(available, preset.weights);
    else { widths = []; for (i = 0; i < cols; i++) widths.push(available / cols); }
    if (rowParts && rowParts.length) heights = share(availableH, rowParts);
    else { heights = []; for (i = 0; i < rows; i++) heights.push(availableH / rows); }
    var uneven = function (list) { return list.some(function (v) { return Math.abs(v - list[0]) > 1e-9; }); };
    var valid = maxW > 0 && maxH > 0 && widths.every(function (w) { return w > 0; }) && heights.every(function (h) { return h > 0; });
    ST.grid = { spacing: spacing, maxW: maxW, maxH: maxH, cols: cols, rows: rows, gapH: gapH, gapV: gapV,
                widths: widths, heights: heights, cellH: heights[0], valid: valid,
                weighted: uneven(widths), tall: uneven(heights), ratioBad: { cols: colParts === null, rows: rowParts === null },
                left: num(s.left), top: num(s.top) };
    return ST.grid;
  };
  ST.formulaVars = function (shapeW, shapeH) {
    var g = ST.grid;
    return { g: g.spacing, col: g.widths[0], row: g.cellH, gap: g.gapH, vgap: g.gapV,
             w: shapeW === undefined ? null : shapeW, h: shapeH === undefined ? null : shapeH };
  };
  // Length boxes (Size, Position, Copies): plain numbers are inches, or steps of g when the
  // "Plain numbers are steps of g" setting is on. Typed units always win.
  ST.addDefaults({ unitG: false });
  var LENGTH_NAMES = { g: 1, col: 1, row: 1, gap: 1, vgap: 1, w: 1, h: 1 };
  ST.lengthOpts = function () {
    var g = ST.state && ST.state.unitG && ST.grid && ST.grid.spacing;
    return g > 0 ? { plain: g, lengths: LENGTH_NAMES } : null;
  };
  ST.evalLength = function (text, vars, ownName) { return ST.evaluate(text, vars, ownName, ST.lengthOpts()); };
  ST.lengthProblem = function (text, vars) { return ST.formulaProblem(text, vars, ST.lengthOpts()); };
  ST.inText = function (inches) { return ST.nice(inches) + " in"; };
  // A measured length to put in a length box, so it reads back as the same length: plain inches
  // as always, or with plain numbers in g, steps of g when it is a whole eighth of g, else inches.
  ST.lenValue = function (inches) {
    if (!ST.lengthOpts()) return ST.nice(inches);
    var g = ST.gText(inches);
    return g && g.charAt(0) !== "\u2248" ? g : ST.nice(inches) + "in";
  };
  // A length for a readout, in the unit plain numbers use, and the other form for its tooltip
  ST.lenText = function (inches) { return ST.lengthOpts() ? ST.gText(inches) : ST.inText(inches); };
  ST.lenAlt = function (inches) { return ST.lengthOpts() ? ST.inText(inches) : ST.gText(inches); };

  // Call after any value changes: recalculates, saves and lets every tool update.
  ST.changed = function () {
    ST.calculate();
    ST.saveSoon();
    ST.emit("change");
  };

  // ---------- Messages ----------
  ST.toast = function (message, isBad) {
    var t = ST.$("toast");
    t.textContent = message;
    t.className = "toast show" + (isBad ? " bad" : "");
    clearTimeout(ST.toast.timer);
    ST.toast.timer = setTimeout(function () { t.className = "toast" + (isBad ? " bad" : ""); }, 3200);
  };

  // ---------- PowerPoint ----------
  ST.supports = function (version) {
    try { return ST.inOffice && Office.context.requirements.isSetSupported("PowerPointApi", version); }
    catch (e) { return false; }
  };
  ST.needOffice = function () {
    if (!ST.inOffice) { ST.toast("Open this panel inside PowerPoint to use this.", true); return false; }
    return true;
  };
  // The one wording for a feature this PowerPoint lacks: "This version of PowerPoint can't
  // <action>.", naming the API version it needs when known.
  ST.unsupportedText = function (action, api) {
    return "This version of PowerPoint can't " + action + "." + (api ? " It needs PowerPoint API " + api + "." : "");
  };
  // Checks a feature before an action and says why when it is missing. need is an API version
  // such as "1.5", or the answer of a tool's own check with api naming the version it needs.
  // after (optional) is a sentence added to the message, such as another way to do it.
  ST.require = function (need, action, api, after) {
    var version = typeof need === "string" ? need : api;
    if (typeof need === "string" ? ST.supports(need) : need) return true;
    ST.toast(ST.unsupportedText(action, version) + (after ? " " + after : ""), true);
    return false;
  };
  // Plain sentences for the errors PowerPoint reports most often. Anything else shows its own message.
  var ERRORS = {
    ItemNotFound: "A shape or slide changed while this was running. Select it again and retry.",
    InvalidArgument: "PowerPoint didn't accept one of the values. Check the numbers and retry.",
    InvalidSelection: "PowerPoint can't use the current selection. Click a slide or shape and retry.",
    InvalidOperation: "PowerPoint can't do that to this kind of shape.",
    AccessDenied: "The presentation is read only or locked, so it can't be changed.",
    NotImplemented: "This version of PowerPoint can't do that yet.",
    ApiNotFound: "This version of PowerPoint can't do that yet.",
    GeneralException: "PowerPoint couldn't finish that. Retry, or select fewer shapes."
  };
  // The reason on its own, with no full stop, for use inside a longer message.
  ST.reason = function (e) {
    var code = e && e.code;
    var text = code && ERRORS[code] ? ERRORS[code] : String(e && e.message ? e.message : e);
    return text.replace(/\.\s*$/, "");
  };
  ST.errorText = function (e) {
    if (e && e.friendly) return e.message;
    var code = e && e.code;
    if (code && ERRORS[code]) return ERRORS[code];
    return "PowerPoint said: " + ST.reason(e) + ".";
  };
  // "Couldn't <what>. <reason>" for a failed PowerPoint change
  ST.failText = function (what, e) { return "Couldn't " + what + ". " + ST.errorText(e); };
  ST.run = function (task) {
    return PowerPoint.run(task).catch(function (e) {
      if (window.console) console.error(e);
      ST.toast(ST.errorText(e), true);
    });
  };
  // Loads the selected shapes with the given properties, or tells the user to select something.
  ST.withSelection = function (props, task, emptyMessage) {
    if (!ST.needOffice()) return;
    return ST.run(function (context) {
      var shapes = context.presentation.getSelectedShapes();
      shapes.load(props.map(function (p) { return "items/" + p; }).join(","));
      return context.sync().then(function () {
        if (!shapes.items.length) { ST.toast(emptyMessage || "Select the shapes on your slide first.", true); return; }
        return task(context, shapes.items.slice());
      });
    });
  };

  // ---------- Visible edges ----------
  // PowerPoint draws an outline centred on a shape's edge, so half its weight shows outside the
  // size it reports. With Measure to the outline on, Size, Snap, Position and Grid Fit work with the box
  // you see: a wrapped shape reads and writes left, top, width and height of that box.
  // PowerPoint also reports a turned shape's frame as it was before turning, so a shape turned a
  // quarter turn looks w x h swapped around the same centre. Snap, Position and Grid Fit ask for that too.
  ST.addDefaults({ edgeOutline: false });
  var OUTLINED = ["GeometricShape", "TextBox", "Placeholder", "Callout", "Freeform"];
  function quarterTurn(deg) { var r = ((deg % 180) + 180) % 180; return Math.abs(r - 90) < 0.01; }
  function edgeBox(s, i, turned) {
    var vw = function () { return (turned ? s.height : s.width) + 2 * i; };
    var vh = function () { return (turned ? s.width : s.height) + 2 * i; };
    // A new size keeps the box's top left corner where it was, as it does for a plain shape
    function resize(across, v) {
      var L = b.left, T = b.top, n = Math.max(1, v - 2 * i);
      if (across !== turned) s.width = n; else s.height = n;
      b.left = L; b.top = T;
    }
    var b = {
      shape: s, get id() { return s.id; }, get name() { return s.name; }, type: s.type, // read only when used, since reading one that wasn't loaded throws
      inset: i, turned: turned,
      get left() { return s.left + s.width / 2 - vw() / 2; }, set left(v) { s.left = v + vw() / 2 - s.width / 2; },
      get top() { return s.top + s.height / 2 - vh() / 2; }, set top(v) { s.top = v + vh() / 2 - s.height / 2; },
      get width() { return vw(); }, set width(v) { resize(true, v); },
      get height() { return vh(); }, set height(v) { resize(false, v); }
    };
    return b;
  }
  ST.edges = {
    on: function () { return !!ST.state.edgeOutline; },
    // Properties to load for wrap with turns: the frame, and the rotation where PowerPoint has it
    props: function (base) { return ST.supports("1.10") ? base.concat(["rotation"]) : base; },
    // The items, each with a visible outline or a quarter turn wrapped in the box you see. Items
    // need type, left, top, width and height loaded, and rotation (see props) for opts.turns.
    // skip[i] true leaves that item as it is. With nothing to wrap it costs no sync.
    wrap: function (context, items, skip, opts) {
      var turns = !!(opts && opts.turns) && ST.supports("1.10");
      var turned = items.map(function (s, k) { return turns && !(skip && skip[k]) && typeof s.rotation === "number" && quarterTurn(s.rotation); });
      var lines = items.map(function (s, k) {
        // A line's outline is the line itself, so lines keep their own size
        if (!ST.edges.on() || (skip && skip[k]) || OUTLINED.indexOf(s.type) < 0 || s.width === 0 || s.height === 0) return null;
        s.lineFormat.load("visible,weight");
        return s.lineFormat;
      });
      var box = function (ins) {
        return items.map(function (s, k) { return ins[k] || turned[k] ? edgeBox(s, ins[k], turned[k]) : s; });
      };
      if (!lines.some(Boolean)) return Promise.resolve(turned.some(Boolean) ? box(items.map(function () { return 0; })) : items);
      return context.sync().then(function () {
        return box(lines.map(function (l) { return l && l.visible && l.weight > 0 ? l.weight / 2 : 0; }));
      });
    }
  };

  // ---------- Rows and columns ----------
  // Works out rows and columns in a rough arrangement of boxes ({ left, top, width, height }).
  // side is "left" for columns and "top" for rows.
  var SPAN = { left: "width", top: "height" };
  // Two boxes share a line when they overlap by at least half of the smaller one
  function sharesLine(a, b, side) {
    var span = SPAN[side];
    return Math.min(a[side] + a[span], b[side] + b[span]) - Math.max(a[side], b[side]) >= Math.min(a[span], b[span]) / 2;
  }
  // The lines, as lists of indexes. A box joins a line it shares with half of the boxes there or
  // more, unless it sits past one of them the other way: under it for a row, beside it for a column.
  function findLines(boxes, side) {
    var cross = side === "top" ? "left" : "top", lines = [];
    var mid = function (i) { return boxes[i][side] + boxes[i][SPAN[side]] / 2; };
    boxes.map(function (b, i) { return i; }).sort(function (i, j) { return mid(i) - mid(j); }).forEach(function (i) {
      var line = lines[lines.length - 1], shared = line ? line.filter(function (j) { return sharesLine(boxes[i], boxes[j], side); }) : [];
      var past = line && line.some(function (j) { return shared.indexOf(j) < 0 && sharesLine(boxes[i], boxes[j], cross); });
      if (line && !past && shared.length >= line.length / 2) line.push(i); else lines.push([i]);
    });
    return lines;
  }
  // False when a box also shares a line it isn't in, such as a title above three columns
  function apart(boxes, lines, side) {
    return lines.every(function (line, n) {
      return lines.slice(n + 1).every(function (other) {
        return line.every(function (i) { return other.every(function (j) { return !sharesLine(boxes[i], boxes[j], side); }); });
      });
    });
  }
  // Which part of the boxes lines up: 0 the start, 0.5 the middle, 1 the end. The start, unless
  // another part is already at least twice as well lined up.
  function bestEdge(boxes, lines, side) {
    var off = [0, 0.5, 1].map(function (f) {
      return lines.reduce(function (sum, line) {
        var at = line.map(function (i) { return boxes[i][side] + f * boxes[i][SPAN[side]]; }).sort(function (a, b) { return a - b; });
        return sum + at.reduce(function (d, v) { return d + Math.abs(v - at[at.length >> 1]); }, 0);
      }, 0);
    });
    var best = off[1] <= off[2] ? 1 : 2;
    return off[best] < off[0] / 2 ? best / 2 : 0;
  }
  // Where each box goes for clean rows and columns with this gap, from the top left corner of them
  // all. Gives { at: [{ left, top }], rows, cols }, or null when it can't tell. Columns line up only
  // when that leaves the gaps along each row even. If not, each row is spaced on its own and cols
  // is 0. Rows can fail the same way, as beside one tall picture, and then rows is 0. A pile, such
  // as pictures just pasted, is dealt out in the order given.
  ST.tidy = function (boxes, gap) {
    var plan = null, now = boxes, next, moved = true;
    // Again from the result until nothing moves, so a second click changes nothing
    for (var n = 0; moved && n < 10 && (next = tidyOnce(now, gap)); n++) {
      moved = next.at.some(function (a, i) { return Math.abs(a.left - now[i].left) > 0.01 || Math.abs(a.top - now[i].top) > 0.01; });
      plan = next;
      now = next.at.map(function (a, i) { return { left: a.left, top: a.top, width: boxes[i].width, height: boxes[i].height }; });
    }
    return plan;
  };
  function tidyOnce(boxes, gap) {
    var pile = boxes.filter(function (a) {
      return boxes.some(function (b) { return a !== b && sharesLine(a, b, "left") && sharesLine(a, b, "top"); });
    }).length > boxes.length / 2;
    var across = Math.ceil(Math.sqrt(boxes.length)), rows = [], cols = [];
    if (pile) boxes.forEach(function (b, i) {
      var r = Math.floor(i / across), c = i % across;
      (rows[r] = rows[r] || []).push(i); (cols[c] = cols[c] || []).push(i);
    });
    else { rows = findLines(boxes, "top"); cols = findLines(boxes, "left"); }
    var start = function (side) { return Math.min.apply(null, boxes.map(function (b) { return b[side]; })); };
    // Lines one after another, each as wide as its largest box
    function stack(lines, side) {
      var at = [], f = pile ? 0 : bestEdge(boxes, lines, side), next = start(side);
      lines.forEach(function (line) {
        var most = Math.max.apply(null, line.map(function (i) { return boxes[i][SPAN[side]]; }));
        line.forEach(function (i) { at[i] = next + f * (most - boxes[i][SPAN[side]]); });
        next += most + gap;
      });
      return at;
    }
    // The boxes in each line one after another, and the lines against each other as they were
    function flow(lines, side) {
      var at = [], span = SPAN[side], from = start(side);
      var ends = lines.map(function (line) {
        line.sort(function (i, j) { return pile ? i - j : boxes[i][side] - boxes[j][side]; });
        var o = {}, a = Math.min.apply(null, line.map(function (i) { return boxes[i][side]; }));
        o[side] = a; o[span] = Math.max.apply(null, line.map(function (i) { return boxes[i][side] + boxes[i][span]; })) - a;
        return o;
      });
      var f = pile ? 0 : bestEdge(ends, [lines.map(function (l, n) { return n; })], side);
      var long = lines.map(function (line) { return line.reduce(function (sum, i) { return sum + boxes[i][span] + gap; }, -gap); });
      var most = Math.max.apply(null, long);
      lines.forEach(function (line, n) {
        var next = from + f * (most - long[n]);
        line.forEach(function (i) { at[i] = next; next += boxes[i][span] + gap; });
      });
      return at;
    }
    // More columns than the longest row has shapes means a staggered or drifted row, not columns
    function even(at) {
      var longest = Math.max.apply(null, rows.map(function (row) { return row.length; }));
      if (cols.length > longest) return false;
      var widths = cols.reduce(function (sum, col) { return sum + Math.max.apply(null, col.map(function (i) { return boxes[i].width; })); }, 0);
      var loose = Math.max(1, gap / 2, widths / cols.length / 10);
      // Columns that line up already stay, even with a narrow shape or an empty cell in them, unless
      // a shape in a shorter row is wider, such as a title
      var full = [].concat.apply([], rows.filter(function (row) { return row.length === longest; }));
      var lined = cols.every(function (col) {
        var wide = col.filter(function (i) { return full.indexOf(i) >= 0; }).map(function (i) { return boxes[i].width; });
        if (col.some(function (i) { return boxes[i].width > Math.max.apply(null, wide) + 1; })) return false;
        return [0, 0.5, 1].some(function (f) {
          var v = col.map(function (i) { return boxes[i].left + f * boxes[i].width; });
          return Math.max.apply(null, v) - Math.min.apply(null, v) <= 1;
        });
      });
      return rows.every(function (row) {
        var gaps = row.slice().sort(function (i, j) { return at[i] - at[j]; }).map(function (i, n, all) {
          return n ? at[i] - at[all[n - 1]] - boxes[all[n - 1]].width : null;
        }).slice(1);
        // Under 0 is two shapes in one cell
        return !gaps.length || (Math.min.apply(null, gaps) >= Math.min(gap, 0) - 0.01 && (lined || Math.max.apply(null, gaps) - Math.min.apply(null, gaps) <= loose));
      });
    }
    var rowsApart = pile || apart(boxes, rows, "top"), colsApart = pile || apart(boxes, cols, "left");
    // Rows that run into each other with nothing to say which shape goes where, such as a stack
    // beside a tall picture with a title above
    if (!rowsApart && !colsApart && rows.some(function (row) { return row.length !== rows[0].length; })) return null;
    // Two or more shapes beside each one, such as a heading and text beside each picture of a list:
    // spaced on their own, the columns would no longer match up
    var tall = cols.map(function (col) { return col.length; }), least = Math.min.apply(null, tall);
    if (!rowsApart && least > 1 && Math.max.apply(null, tall) >= 2 * least) return null;
    var left = colsApart ? stack(cols, "left") : null, byCol = colsApart && !rowsApart;
    var grid = rowsApart && colsApart && even(left);
    var top = byCol ? flow(cols, "top") : stack(rows, "top");
    if (!grid && !byCol) left = flow(rows, "left");
    return { at: boxes.map(function (b, i) { return { left: left[i], top: top[i] }; }), rows: byCol ? 0 : rows.length, cols: grid || byCol ? cols.length : 0 };
  }

  // True when s sits on o, such as a label on its card. A little may stick out, and a text box may
  // be exactly the size of its card. A picture on a picture is only a pile of photos.
  ST.sitsOn = function (s, o) {
    var area = function (b) { return b.width * b.height; };
    var on = function (side, size) { return Math.min(s[side] + s[size], o[side] + o[size]) - Math.max(s[side], o[side]) >= 0.9 * s[size]; };
    return o !== s && o.type !== "Line" && (area(o) > area(s) || (area(o) === area(s) && s.type === "TextBox" && o.type !== "TextBox")) && !(s.type === "Image" && o.type === "Image") && on("left", "width") && on("top", "height");
  };

  // ---------- Near misses ----------
  // Finds boxes ({ type, left, top, width, height, rotation }) almost in line with others, and rows
  // and columns with almost equal gaps. near is the most that still counts as almost, and
  // stays(i, side) is true for a box that must not move that way. Gives [{ kind: "align" or "gaps",
  // side, boxes, line, moves: [{ i, side, by }] }], with low and high for gaps. line holds what the
  // moves were measured against. kinds is { align, gaps }, true for what to look for. All moves together leave every finding put right.
  var EXACT = 0.25; // points. Less than this can't be seen
  ST.nearMisses = function (boxes, near, kinds, stays) {
    var now = boxes.map(function (b) { return { type: b.type, left: b.left, top: b.top, width: b.width, height: b.height }; });
    var all = now.map(function (b, i) { return i; }), out = [], aligned = { left: {}, top: {} };
    // Lines, and shapes at an angle, whose frame isn't what you see
    var usable = all.filter(function (i) { return now[i].type !== "Line" && now[i].width > 0 && now[i].height > 0 && !((boxes[i].rotation || 0) % 90); });
    var riders = all.map(function (i) { return usable.indexOf(i) < 0 ? [] : all.filter(function (j) { return ST.sitsOn(now[j], now[i]); }); });
    // Only boxes at the same depth compare, so a label isn't held against the edge of another card
    var depth = all.map(function (i) { return riders.filter(function (r) { return r.indexOf(i) >= 0; }).length; });
    function at(i, side, part) { return now[i][side] + part * now[i][SPAN[side]]; }
    function other(side) { return side === "left" ? "top" : "left"; }
    function exact(i, j, side) { return [0, 0.5, 1].some(function (p) { return Math.abs(at(i, side, p) - at(j, side, p)) <= EXACT; }); }
    function alike(i, j, most) { return Math.abs(now[i].width - now[j].width) <= most && Math.abs(now[i].height - now[j].height) <= most; }
    function spread(list) { return Math.max.apply(null, list) - Math.min.apply(null, list); }
    function apply(f) { f.moves.forEach(function (m) { now[m.i][f.side] += m.by; }); out.push(f); }

    // ----- Rows (side "left") and columns (side "top") of three or more -----
    function rowsOf(side) {
      var cross = other(side), span = SPAN[side];
      var text = function (i) { return now[i].type === "TextBox" || now[i].type === "Placeholder"; };
      return all.map(function (i) {
        if (usable.indexOf(i) < 0) return [];
        return usable.filter(function (j) {
          if (i === j) return true;
          var same = Math.abs(now[i][span] - now[j][span]);
          if (depth[i] !== depth[j] || !sharesLine(now[i], now[j], cross)) return false;
          // Text keeps its own distance to what is around it, such as a title to its slide
          if (same > near && (text(i) || text(j))) return false;
          return Math.abs(at(i, cross, 0.5) - at(j, cross, 0.5)) <= near ||
            (same <= 1 && [0, 1].some(function (p) { return Math.abs(at(i, cross, p) - at(j, cross, p)) <= near; }));
        }).sort(function (a, b) { return now[a][side] - now[b][side]; });
      });
    }
    function gapsOf(run, side) { return run.slice(1).map(function (i, n) { return at(i, side, 0) - at(run[n], side, 1); }); }
    // Evenly placed by the gaps, the starts, the middles or the ends, as labels of different
    // lengths are, or in a rhythm such as icon, number, icon, number
    function even(run, side) {
      var gaps = gapsOf(run, side);
      if (spread(gaps) <= Math.max(2 * EXACT, 0.02 * Math.max.apply(null, gaps))) return true;
      if ([0, 0.5, 1].some(function (p) { return spread(run.slice(1).map(function (i, n) { return at(i, side, p) - at(run[n], side, p); })) <= 2 * EXACT; })) return true;
      for (var p = 2; p < gaps.length && (p === 2 || 2 * p <= gaps.length); p++) {
        if (gaps.every(function (g, n) { return n < p || Math.abs(g - gaps[n - p]) <= 2 * EXACT; })) return true;
      }
      return false;
    }
    // The parts of a row whose gaps differ by no more than most
    function runsOf(row, rows, side, most) {
      var runs = [], run = [], cross = other(side), gaps = gapsOf(row, side);
      var done = function () { if (run.length > 2) runs.push(run); };
      gaps.forEach(function (gap, n) {
        var a = row[n], b = row[n + 1];
        var between = usable.some(function (u) {
          return row.indexOf(u) < 0 && depth[u] === depth[a] && rows[u].length < 3 && sharesLine(now[u], now[a], cross) && at(u, side, 1) > at(a, side, 1) && at(u, side, 0) < at(b, side, 0);
        });
        if (gap < -EXACT || between) { done(); run = []; return; }
        var mine = run.length ? gapsOf(run, side).concat([gap]) : [gap];
        if (run.length && spread(mine) <= Math.min(most, Math.max(2, Math.max.apply(null, mine) / 2))) { run.push(b); return; }
        done(); run = [a, b];
      });
      done();
      return runs;
    }
    // True when this one and two others in its row keep one rhythm, whatever the rest does. So in a
    // row of four with one dragged away, the other three are in place.
    function inPlace(i, rows, side) {
      var row = rows[i], n = row.indexOf(i), before = 0;
      var filled = row.map(function (j) { var b = before; before += now[j][SPAN[side]]; return b; });
      return [0, 0.5, 1, null].some(function (p) {
        var v = row.map(function (j, m) { return p === null ? at(j, side, 0) - filled[m] : at(j, side, p); });
        return row.some(function (a, j) {
          return j !== n && row.some(function (b, k) { return k > j && k !== n && Math.abs(v[j] + (v[k] - v[j]) / (k - j) * (n - j) - v[n]) <= 2 * EXACT; });
        });
      });
    }
    // What goes along when i moves: what sits on it, and what is lined up with it and no wider, such
    // as the heading over a card, unless that is in place already
    function along(i, run, rows, side) {
      var mates = usable.filter(function (j) {
        return run.indexOf(j) < 0 && depth[j] === depth[i] && now[j][SPAN[side]] <= now[i][SPAN[side]] + EXACT && exact(i, j, side) && !inPlace(j, rows, side) && !stays(j, side);
      });
      return [i].concat(mates).reduce(function (list, m) {
        return list.concat([m], riders[m].filter(function (r) { return !inPlace(r, rows, side) && !stays(r, side); }));
      }, []);
    }
    // The way to equal gaps that disturbs the least: between the outer two, or by moving one end
    function evenOut(run, rows, side) {
      var span = SPAN[side], gaps = gapsOf(run, side), last = run.length - 1, plans = [];
      var gap = gaps.reduce(function (sum, g) { return sum + g; }, 0) / gaps.length, next = now[run[0]][side];
      plans.push(run.map(function (i) { var by = next - now[i][side]; next += now[i][span] + gap; return by; }));
      if (spread(gaps.slice(1)) <= EXACT) plans.push(run.map(function (i, n) { return n ? 0 : gaps[0] - gaps[1]; }));
      if (spread(gaps.slice(0, -1)) <= EXACT) plans.push(run.map(function (i, n) { return n < last ? 0 : gaps[last - 2] - gaps[last - 1]; }));
      var lines = run.map(function (i) { return usable.filter(function (j) { return run.indexOf(j) < 0 && depth[i] === depth[j] && exact(i, j, side); }); });
      var held = lines.map(function (line, n) { return line.length + (inPlace(run[n], rows, side) ? 1 : 0); });
      // Nothing is pulled off a line it keeps with a shape that wouldn't come along
      var fixed = lines.map(function (line, n) {
        var goes = along(run[n], run, rows, side);
        return line.some(function (j) { return goes.indexOf(j) < 0 && sharesLine(now[j], now[run[n]], side); });
      });
      return plans.filter(function (p) {
        return p.every(function (by, n) { return Math.abs(by) <= 0.01 || !(fixed[n] || aligned[side][run[n]] || stays(run[n], side)); });
      }).filter(function (p) {
        // One shape out of place in a row of equals makes one gap larger and the next smaller by as much
        var moved = p.filter(function (by) { return Math.abs(by) > 0.01; });
        return moved.every(function (by) { return Math.abs(by) <= near; }) && (spread(gaps) <= near || (moved.length === 1 && spread(run.map(function (i) { return now[i][span]; })) <= 1));
      }).map(function (p) {
        return { by: p, count: p.filter(function (by) { return Math.abs(by) > 0.01; }).length, held: p.reduce(function (sum, by, n) { return sum + (Math.abs(by) > 0.01 ? held[n] : 0); }, 0), far: p.reduce(function (sum, by) { return sum + Math.abs(by); }, 0) };
      }).sort(function (a, b) { return a.held - b.held || a.count - b.count || a.far - b.far; })[0];
    }
    // One end stands off from an even rest together with others like it, as a table's header row does
    function header(run, side) {
      var gaps = gapsOf(run, side);
      return gaps.length > 2 && [[run[0], gaps.slice(1)], [run[run.length - 1], gaps.slice(0, -1)]].some(function (end) {
        return spread(end[1]) <= 2 * EXACT && usable.filter(function (j) { return j !== end[0] && alike(j, end[0], 1) && exact(j, end[0], side); }).length > 1;
      });
    }
    function findGaps(side) {
      var rows = rowsOf(side);
      [2 * near, near].forEach(function (most) { var done = {}; usable.forEach(function (i) {
        var row = rows[i].join();
        if (done[row]) return;
        done[row] = true;
        runsOf(rows[i], rows, side, most).forEach(function (run) {
          var plan = even(run, side) || header(run, side) ? null : evenOut(run, rows, side), gaps = gapsOf(run, side), moved = [], moves = [];
          if (!plan) return;
          run.forEach(function (m, n) {
            if (Math.abs(plan.by[n]) <= 0.01) return;
            along(m, run, rows, side).forEach(function (j) { if (moved.indexOf(j) < 0) { moved.push(j); moves.push({ i: j, side: side, by: plan.by[n] }); } });
          });
          done = {};
          apply({ kind: "gaps", side: side, boxes: run, line: run, low: Math.min.apply(null, gaps), high: Math.max.apply(null, gaps), moves: moves });
        });
      }); });
    }

    // ----- Edges and middles -----
    // Level by level, so a label goes along with its card before it is judged itself
    function findAlign(side, level) {
      var cross = other(side), span = SPAN[side], hit = {}, taken = {}, rows = rowsOf(side);
      // One of two overlapping shapes of about one size, such as a shadow, is offset on purpose
      var here = usable.filter(function (i) {
        return depth[i] === level && !usable.some(function (j) {
          return i !== j && depth[j] === level && alike(i, j, near) && Math.abs(now[i].left - now[j].left) < now[i].width / 2 && Math.abs(now[i].top - now[j].top) < now[i].height / 2;
        });
      });
      // The boxes beside this one for tops, and above and below it for lefts. Chevrons overlap a little.
      var peers = all.map(function (i) {
        return usable.indexOf(i) < 0 ? [] : usable.filter(function (j) {
          return i !== j && depth[i] === depth[j] && sharesLine(now[i], now[j], side) && Math.min(at(i, cross, 1), at(j, cross, 1)) - Math.max(at(i, cross, 0), at(j, cross, 0)) <= Math.max(1, Math.min(now[i][SPAN[cross]], now[j][SPAN[cross]]) / 10);
        });
      });
      var lined = all.map(function (i) {
        return Math.max.apply(null, [0, 0.5, 1].map(function (p) { return peers[i].filter(function (j) { return Math.abs(at(i, side, p) - at(j, side, p)) <= EXACT; }).length; }));
      });
      function almost(i, j, part) {
        var d = Math.abs(at(i, side, part) - at(j, side, part));
        return d > EXACT && d <= Math.min(near, now[i][span] / 4, now[j][span] / 4);
      }
      // Next to a line that at least two others keep
      here.forEach(function (i) {
        var best = null, set = inPlace(i, rows, side) || peers[i].some(function (j) { return alike(i, j, 1) && exact(i, j, side); });
        [0, 0.5, 1].forEach(function (p) {
          peers[i].forEach(function (j) {
            if (!almost(i, j, p)) return;
            var by = at(j, side, p) - at(i, side, p), line = peers[i].filter(function (k) { return Math.abs(at(k, side, p) - at(j, side, p)) <= EXACT; });
            var same = line.filter(function (k) { return alike(i, k, 1); }).length, count = line.length;
            // A shape in place in its own row, or in line with one like it, isn't pulled to other things
            if (count < 2 || count <= 2 * lined[i] || (!same && set)) return;
            if (!best || same > best.same || (same === best.same && (count > best.count || (count === best.count && Math.abs(by) < Math.abs(best.by))))) best = { same: same, count: count, by: by, line: line };
          });
        });
        if (best && !stays(i, side)) hit[i] = best;
      });
      // Boxes of one size with no such line: the best placed one sets it
      var seen = {};
      here.forEach(function (first) {
        if (seen[first]) return;
        var set = [first];
        seen[first] = true;
        for (var n = 0; n < set.length; n++) peers[set[n]].forEach(function (j) {
          var i = set[n];
          if (!seen[j] && here.indexOf(j) >= 0 && alike(i, j, 1) && Math.abs(now[i][side] - now[j][side]) <= Math.min(near, now[i][span] / 4)) { seen[j] = true; set.push(j); }
        });
        var starts = set.map(function (i) { return now[i][side]; }).sort(function (a, b) { return a - b; }), middle = starts[(starts.length - 1) >> 1];
        if (set.length < 2 || spread(starts) > near || set.some(function (i) { return hit[i]; })) return;
        var lead = set.sort(function (a, b) {
          var tie = set.length > 2 ? Math.abs(now[a][side] - middle) - Math.abs(now[b][side] - middle) : inPlace(b, rows, side) - inPlace(a, rows, side);
          return lined[b] - lined[a] || tie || now[a][cross] - now[b][cross];
        })[0];
        set.forEach(function (i) { var by = now[lead][side] - now[i][side]; if (Math.abs(by) > EXACT && !lined[i] && !stays(i, side)) hit[i] = { by: by, line: [lead] }; });
      });
      here.forEach(function (i) {
        if (!hit[i]) return;
        // What sits on it goes along, unless it is in line with something elsewhere already
        var moves = [i].concat(riders[i].filter(function (r) {
          return !taken[r] && !stays(r, side) && !peers[r].some(function (k) { return riders[i].indexOf(k) < 0 && exact(r, k, side); });
        })).map(function (m) { taken[m] = aligned[side][m] = true; return { i: m, side: side, by: hit[i].by }; });
        apply({ kind: "align", side: side, boxes: [i], line: hit[i].line, moves: moves });
      });
    }
    if (kinds.align) for (var level = 0; level <= Math.max.apply(null, depth.concat(0)); level++) {
      findAlign("left", level);
      findAlign("top", level);
    }
    if (kinds.gaps) { findGaps("left"); findGaps("top"); }
    return out;
  };

  // Reads the selection's sizes, and what kind of thing is selected:
  // picture, table, text (the cursor is in a text box), shape, or none.
  // Quick clicks and nudges arrive in bursts, so reading waits for a short pause, and a read
  // that a newer one has overtaken is dropped instead of reported out of order.
  var selTimer = null, selSeq = 0;
  ST.refreshSelection = function () {
    if (!ST.inOffice) return;
    clearTimeout(selTimer);
    selTimer = setTimeout(readSelection, 120);
  };
  // The text cursor is asked for in the same trip as the shapes, where PowerPoint can answer
  // "no text" without an error. If that combined read fails, the shapes are read on their own.
  var earlyText = true;
  function readSelection() {
    var seq = ++selSeq;
    var withText = earlyText && ST.supports("1.5");
    PowerPoint.run(function (context) {
      var pres = context.presentation, range = null;
      var shapes = pres.getSelectedShapes();
      shapes.load("items/left,items/top,items/width,items/height,items/type,items/name");
      if (withText && pres.getSelectedTextRangeOrNullObject) { range = pres.getSelectedTextRangeOrNullObject(); range.load("start,length"); }
      return context.sync().then(function () {
        if (seq !== selSeq) return;
        var sel = ST.selection;
        sel.items = shapes.items.map(function (s) {
          return { left: s.left / PT, top: s.top / PT, w: s.width / PT, h: s.height / PT, name: s.name, line: s.type === "Line" || s.width === 0 || s.height === 0 };
        });
        sel.count = sel.items.length;
        if (sel.count) { sel.w = sel.items[0].w; sel.h = sel.items[0].h; sel.line = sel.items[0].line; }
        var types = shapes.items.map(function (s) { return s.type; });
        return selectionKind(context, shapes.items, types, range).then(function (kind) { if (seq !== selSeq) return; sel.kind = kind; ST.emit("selection"); });
      });
    }).catch(function () {
      if (seq !== selSeq) return;
      if (withText) { earlyText = false; readSelection(); return; }
      ST.selection.count = 0; ST.selection.items = []; ST.selection.kind = "none";
      ST.emit("selection");
    });
  }
  function selectionKind(context, items, types, range) {
    if (!items.length) return Promise.resolve("none");
    if (types.every(function (t) { return t === "Table"; })) return Promise.resolve("table");
    if (types.every(function (t) { return t === "Image"; })) return Promise.resolve("picture");
    if (items.length === 1 && types[0] === "Chart") return Promise.resolve("chart");
    return textCursor(context, items, range).then(function (inText) {
      if (inText) return "text";
      // A picture placeholder counts as a picture
      if (items.length !== 1 || types[0] !== "Placeholder" || !ST.supports("1.8")) return "shape";
      var ph = items[0].placeholderFormat;
      ph.load("type");
      return context.sync().then(function () { return ph.type === "Picture" ? "picture" : "shape"; }, function () { return "shape"; });
    });
  }
  // True when the cursor or highlighted text is inside a text box, not when whole shapes are selected.
  function textCursor(context, items, early) {
    if (items.length !== 1 || !ST.supports("1.5")) return Promise.resolve(false);
    if (early) return Promise.resolve(!early.isNullObject);
    try {
      var pres = context.presentation;
      var range = pres.getSelectedTextRangeOrNullObject ? pres.getSelectedTextRangeOrNullObject() : pres.getSelectedTextRange();
      range.load("start,length");
      return context.sync().then(function () { return !range.isNullObject; }, function () { return false; });
    } catch (e) { return Promise.resolve(false); }
  }

  // Converts a corner radius in points into PowerPoint's 0 to 0.5 adjustment value.
  ST.cornerValue = function (widthPt, heightPt, radiusPt) {
    var radius = Math.max(0, radiusPt === undefined ? ST.num(ST.state.radius) : radiusPt);
    return Math.min(0.5, radius / Math.min(widthPt, heightPt));
  };
  ST.cornersSupported = function () { return ST.supports("1.10"); };

  // ---------- Shared field helper ----------
  // Wires a text box to a state key. Number boxes accept maths and tidy up on Enter or blur.
  ST.bindField = function (input, key, opts) {
    opts = opts || {};
    input.value = ST.state[key];
    input.addEventListener("input", function () {
      ST.state[key] = input.value;
      if (opts.number) input.classList.toggle("err", input.value.trim() !== "" && ST.evaluate(input.value, null, null) === null);
      if (opts.onInput) opts.onInput(input.value);
      ST.changed();
    });
    if (opts.number) {
      var commit = function () {
        var v = ST.evaluate(input.value, null, null);
        if (v !== null && input.value.trim() !== ST.exact(v)) {
          input.value = ST.exact(v); ST.state[key] = input.value; ST.changed();
        }
        input.classList.remove("err");
      };
      input.addEventListener("blur", commit);
      input.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); commit(); } });
    }
    ST.on("reset", function () { input.value = ST.state[key]; input.classList.remove("err"); });
  };

  // Small HTML builder so tool files stay readable.
  ST.html = function (markup) {
    var t = document.createElement("template");
    t.innerHTML = markup.trim();
    return t.content;
  };

  ST.registerTool = function (tool) { ST.tools.push(tool); };

  // ---------- Help ----------
  // A small i icon with a hover tip, for explaining one setting. text may contain simple HTML.
  // The Lucide info icon, drawn at the text size of its label.
  ST.INFO_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/></svg>';
  ST.info = function (text, label) {
    return '<span class="info inline" tabindex="0" role="button" aria-label="' + (label || "More about this") + '">' + ST.INFO_ICON +
      '<span class="tip" role="tooltip">' + text + "</span></span>";
  };
  // Opens the user manual at a section, in the system browser where Office allows it.
  ST.SITE_URL = "https://chadisfred.github.io/Slidetools/";
  // Each tool has its own manual page, named after the tool's id.
  ST.openHelp = function (page) {
    var url = ST.SITE_URL + (page ? "manual/" + page + ".html" : "manual.html");
    try {
      if (window.Office && Office.context && Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(url); return; }
    } catch (e) { /* fall back to a normal window */ }
    window.open(url, "_blank", "noopener");
  };
})();

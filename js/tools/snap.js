/* Snap: moves shapes onto the guides, the grid's columns and rows, or steps of g.
   Shown inside the Grid tool (js/tools/layout.js) and the Position tool (js/tools/arrange.js), which
   each call ST.snap.build. Both copies share their settings and the guides read from the file. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$;

  var defaults = { arrSnap: "cells", arrSnapEdges: false, arrSnapResize: false, arrGuideFrom: "both" };
  ST.addDefaults(defaults);

  var MARKUP =
    '<div class="group-label label-row">Snap' + ST.info("Moves each shape's top left corner to the nearest line.<br><b>Guides</b> the guides on your slide.<br><b>Columns</b> the grid's column and row corners.<br><b>Steps</b> every g from the grid area's top left.", "About snap") + '</div>' +
    '<div class="seg seg3" id="arrSnapMode" data-snap="mode"></div>' +
    '<div class="toggle arr-cells" data-min="2">Resize to the cells it covers<label class="switch"><input type="checkbox" id="arrSnapResize" data-snap="arrSnapResize"><span></span></label></div>' +
    '<div class="toggle arr-edges" data-min="2">Snap all four edges<label class="switch"><input type="checkbox" id="arrSnapEdges" data-snap="arrSnapEdges"><span></span></label></div>' +
    '<div class="arr-guides" data-min="2"><div class="group-label label-row">Guides from' + ST.info("<b>Presentation</b> the guides you drag on any slide with View, Guides. They're read from the file once.<br><b>Template</b> the guides in this slide's layout and master.<br><b>Both</b> all of them.<br>Guides found are saved with the presentation, so they show again when you reopen the panel.", "About guides from") + '</div>' +
      '<div class="seg seg3" id="arrGuideFrom" data-snap="from"></div>' +
      '<div class="help" id="arrGuideInfo" data-snap="info"></div>' +
      '<div class="btn-row"><button class="btn small" id="arrGuideRead" data-snap="read" title="Read the guides from the file again, after moving or adding guides">Read again</button>' +
      '<button class="btn small" id="arrGuideUse" data-snap="use" title="Set the grid spacing and the grid area\'s left and top from the guides">Use for grid</button></div></div>' +
    '<button class="btn snap-go" id="arrSnap" data-snap="go">Snap</button>';

  // ---------- Snap ----------
  function nearest(list, v) {
    var best = 0;
    for (var i = 1; i < list.length; i++) if (Math.abs(list[i] - v) < Math.abs(list[best] - v)) best = i;
    return best;
  }
  function gridLines() {
    var g = ST.calculate(), xs = [], xe = [], ys = [], ye = [], x = g.left, y = g.top;
    for (var c = 0; c < g.cols; c++) { xs.push(x * PT); xe.push((x + g.widths[c]) * PT); x += g.widths[c] + g.gapH; }
    for (var r = 0; r < g.rows; r++) { ys.push(y * PT); ye.push((y + g.heights[r]) * PT); y += g.heights[r] + g.gapV; }
    return { xs: xs, xe: xe, ys: ys, ye: ye, grid: g };
  }
  // ---------- Guides ----------
  // Guides live in two places, with positions in eighths of a point:
  //   ppt/viewProps.xml  <p:guide>    presentation guides, draggable on any slide
  //   master and layout  <p15:guide>  template guides, locked outside Slide Master view
  // Presentation guides are only in the whole file, which PowerPoint hands over in slices.
  // Only the slices that hold the parts needed are fetched, and the presentation guides
  // found are saved in the presentation, so reopening the panel doesn't read the file again.
  // Template guides come from the same read or from a copy of the slide, kept per layout and
  // saved with them. The saved guides are read when the panel opens, with the other saved lists.
  var TAG = "SLIDETOOLS_GUIDES", SLICE = 1048576;
  var pres = null;     // { v, h, at, saved } presentation guides, or { none: true } when the file couldn't be read
  var templates = {};  // layout key: { v, h, sources }
  var guides = null;   // what snapping uses: { v, h, sources, from, pres, tpl, partial }
  var savedRead = null; // the promise of reading the saved guides, once per panel
  function canReadWholeFile() {
    try { return !!(Office.context.document && Office.context.document.getFileAsync && Office.FileType && Office.FileType.Compressed); }
    catch (e) { return false; }
  }
  function guidesSupported() {
    return ST.inOffice && typeof DecompressionStream === "function" && (canReadWholeFile() || ST.supports("1.8"));
  }
  function guidesIn(text) {
    var v = [], h = [];
    var doc = new DOMParser().parseFromString(text, "application/xml");
    Array.prototype.forEach.call(doc.getElementsByTagName("*"), function (el) {
      if (el.localName !== "guide") return;
      var pos = parseInt(el.getAttribute("pos") || "0", 10) / 8;
      if (!isFinite(pos)) return;
      (el.getAttribute("orient") === "horz" ? h : v).push(pos);
    });
    return { v: v, h: h };
  }
  // parts: [{ label, text }] or [{ label, v, h }]. Returns sorted, de-duplicated guides and the labels that had any.
  function collectGuides(parts) {
    var v = {}, h = {}, sources = [];
    parts.forEach(function (p) {
      var g = p.v ? p : p.text ? guidesIn(p.text) : null;
      if (!g) return;
      g.v.forEach(function (x) { v[x] = true; });
      g.h.forEach(function (y) { h[y] = true; });
      if (g.v.length || g.h.length) (p.sources || [p.label]).forEach(function (s) { if (sources.indexOf(s) < 0) sources.push(s); });
    });
    function list(o) { return Object.keys(o).map(Number).sort(function (a, b) { return a - b; }); }
    return { v: list(v), h: list(h), sources: sources };
  }

  // ---------- Reading the file ----------
  // Opens a compressed copy of the presentation. Resolves to { count, size, slice(i), close }, or null.
  // Slices are fetched one at a time and kept until the file is closed.
  function openFile() {
    if (!canReadWholeFile()) return Promise.resolve(null);
    return new Promise(function (resolve) {
      try {
        Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: SLICE }, function (res) {
          if (res.status !== "succeeded" || !res.value) { resolve(null); return; }
          var file = res.value, cache = {}, chain = Promise.resolve();
          resolve({
            count: file.sliceCount,
            size: file.size,
            slice: function (i) {
              if (!cache[i]) {
                cache[i] = chain.then(function () {
                  return new Promise(function (ok, fail) {
                    file.getSliceAsync(i, function (s) {
                      if (s.status !== "succeeded" || !s.value) { fail(new Error("slice " + i)); return; }
                      ok(s.value.data instanceof Uint8Array ? s.value.data : new Uint8Array(s.value.data));
                    });
                  });
                });
                chain = cache[i].catch(function () { /* the next slice is still asked for */ });
              }
              return cache[i];
            },
            close: function () { cache = {}; try { file.closeAsync(function () {}); } catch (e) { /* already closed */ } }
          });
        });
      } catch (e) { resolve(null); }
    });
  }
  function textOf(bytes, method) {
    return (method === 8 ? ST.zip.inflate(bytes) : Promise.resolve(bytes)).then(function (raw) { return new TextDecoder().decode(raw); });
  }
  // Reads single parts of the zip by fetching only the slices that hold them: the end of the
  // file first, where the zip lists its parts, then the slices under each part asked for.
  function sliceReader(file) {
    var size = file.size, dir = null;
    function range(a, b) {
      if (b <= a) return Promise.resolve(new Uint8Array(0));
      var first = Math.floor(a / SLICE), last = Math.floor((b - 1) / SLICE), jobs = [];
      for (var i = first; i <= last; i++) jobs.push(file.slice(i));
      return Promise.all(jobs).then(function (parts) {
        var out = new Uint8Array(b - a), at = 0;
        parts.forEach(function (p, k) {
          var base = (first + k) * SLICE, from = Math.max(0, a - base), to = Math.min(p.length, b - base);
          if (to > from) { out.set(p.subarray(from, to), at); at += to - from; }
        });
        if (at !== b - a) throw new Error("short read");
        return out;
      });
    }
    function directory() {
      if (dir) return dir;
      var sizeStep = size > 0 ? Promise.resolve(size) : file.slice(file.count - 1).then(function (p) { return (file.count - 1) * SLICE + p.length; });
      // The end record is in the last 22 to 65557 bytes: look in the last slice first
      function findEnd(tail) {
        var view = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);
        for (var i = tail.length - 22; i >= 0; i--) {
          if (view.getUint32(i, true) === 0x06054b50) return { at: view.getUint32(i + 16, true), size: view.getUint32(i + 12, true) };
        }
        return null;
      }
      dir = sizeStep.then(function (n) {
        size = n;
        var lastStart = (Math.ceil(n / SLICE) - 1) * SLICE;
        return range(lastStart, n).then(function (tail) {
          return findEnd(tail) || (lastStart > 0 ? range(Math.max(0, n - 65557), n).then(findEnd) : null);
        });
      }).then(function (end) {
        if (!end) throw new Error("not a zip");
        return range(end.at, end.at + end.size);
      }).then(function (cd) {
        var view = new DataView(cd.buffer, cd.byteOffset, cd.byteLength), dec = new TextDecoder(), entries = {}, p = 0;
        while (p + 46 <= cd.length && view.getUint32(p, true) === 0x02014b50) {
          var nameLen = view.getUint16(p + 28, true), extraLen = view.getUint16(p + 30, true), commentLen = view.getUint16(p + 32, true);
          entries[dec.decode(cd.subarray(p + 46, p + 46 + nameLen))] = { method: view.getUint16(p + 10, true), csize: view.getUint32(p + 20, true), local: view.getUint32(p + 42, true) };
          p += 46 + nameLen + extraLen + commentLen;
        }
        return entries;
      });
      return dir;
    }
    return {
      part: function (name) {
        return directory().then(function (entries) {
          var e = entries[name];
          if (!e) return null;
          return range(e.local, e.local + 30).then(function (h) {
            var v = new DataView(h.buffer, h.byteOffset, 30);
            if (v.getUint32(0, true) !== 0x04034b50) throw new Error("bad part");
            var start = e.local + 30 + v.getUint16(26, true) + v.getUint16(28, true);
            return range(start, start + e.csize);
          }).then(function (data) { return textOf(data, e.method); });
        });
      }
    };
  }
  // For a host that only hands slices over in order: reads the whole file once, keeping its XML.
  function wholeReader(file) {
    var files = null;
    function load() {
      if (files) return files;
      var chunks = [], total = 0, i = 0;
      function next() {
        if (i >= file.count) return Promise.resolve();
        return file.slice(i++).then(function (c) { chunks.push(c); total += c.length; return next(); });
      }
      files = next().then(function () {
        var out = new Uint8Array(total), at = 0;
        chunks.forEach(function (c) { out.set(c, at); at += c.length; });
        chunks = null;
        return ST.zip.readZip(out, function (n) { return /\.(xml|rels)$/i.test(n); });
      }).then(function (list) {
        var map = {};
        list.forEach(function (f) { map[f.name] = f.text; });
        return map;
      });
      return files;
    }
    return { part: function (name) { return load().then(function (m) { return m[name] != null ? m[name] : null; }); } };
  }

  var resolvePath = ST.rebuild.resolvePath, relsPath = ST.rebuild.relsPath, relations = ST.rebuild.relations;
  function relTarget(part, relsText, typeEnd) {
    var r = relations(relsText).filter(function (x) { return x.type.slice(x.type.lastIndexOf("/") + 1) === typeEnd; })[0];
    return r ? resolvePath(part, r.target) : null;
  }

  // Resolves to { pres, tpl }: the presentation guides, and when wantTpl the guides of the
  // layout and master of the slide at index. Reads only the parts it needs.
  function guidesFromFile(reader, index, wantTpl) {
    var out = { pres: null, tpl: null };
    return reader.part("ppt/viewProps.xml").then(function (text) {
      out.pres = collectGuides([{ label: "presentation guides", text: text }]);
      if (!wantTpl) return out;
      return Promise.all([reader.part("ppt/presentation.xml"), reader.part("ppt/_rels/presentation.xml.rels")]).then(function (r) {
        var doc = new DOMParser().parseFromString(r[0] || "<x/>", "application/xml");
        var sld = Array.prototype.filter.call(doc.getElementsByTagName("*"), function (el) { return el.localName === "sldId"; })[index], rid = null;
        if (sld) Array.prototype.forEach.call(sld.attributes, function (a) { if (a.localName === "id" && a.namespaceURI && /relationships$/.test(a.namespaceURI)) rid = a.value; });
        var rel = rid ? relations(r[1]).filter(function (x) { return x.id === rid; })[0] : null;
        var slidePart = rel ? resolvePath("ppt/presentation.xml", rel.target) : null;
        if (!slidePart) return out;
        return reader.part(relsPath(slidePart)).then(function (rels) {
          var layoutPart = relTarget(slidePart, rels, "slideLayout");
          if (!layoutPart) return out;
          return Promise.all([reader.part(layoutPart), reader.part(relsPath(layoutPart))]).then(function (l) {
            var masterPart = relTarget(layoutPart, l[1], "slideMaster");
            return (masterPart ? reader.part(masterPart) : Promise.resolve(null)).then(function (m) {
              out.tpl = collectGuides([{ label: "slide layout", text: l[0] }, { label: "slide master", text: m }]);
              return out;
            });
          });
        });
      });
    });
  }
  // Tries the slices it needs first, then the whole file. Resolves to { pres, tpl }, or null.
  function readFile(index, wantTpl) {
    return openFile().then(function (file) {
      if (!file) return null;
      return guidesFromFile(sliceReader(file), index, wantTpl).then(function (g) { file.close(); return g; }, function () {
        file.close();
        return openFile().then(function (again) {
          if (!again) return null;
          return guidesFromFile(wholeReader(again), index, wantTpl).then(function (g) { again.close(); return g; }, function () { again.close(); return null; });
        });
      });
    });
  }
  function guidesFromCopy(context, slide) {
    if (!ST.supports("1.8")) return Promise.resolve(null);
    var data = slide.exportAsBase64();
    return context.sync().then(function () {
      return ST.zip.readZip(ST.zip.b64ToBytes(data.value), function (n) { return /^ppt\/(slideMasters\/slideMaster\d+|slideLayouts\/slideLayout\d+)\.xml$/.test(n); });
    }).then(function (files) {
      return collectGuides(files.map(function (f) { return { label: /Master/.test(f.name) ? "slide master" : "slide layout", text: f.text }; }));
    });
  }

  // ---------- Saved guides ----------
  // One tag holds { v, h, at } for the presentation guides and tpl: { layout key: { v, h, sources } }
  // for the template guides. Older saves hold only the presentation guides.
  function okList(g) { return g && Array.isArray(g.v) && Array.isArray(g.h); }
  function loadSaved() {
    if (savedRead) return savedRead;
    if (!ST.supports("1.3")) return (savedRead = Promise.resolve(null));
    savedRead = ST.tagStore.get(TAG).then(function (s) {
      if (!s) return null;
      if (okList(s) && !pres) pres = { v: s.v, h: s.h, at: s.at, saved: true };
      if (s.tpl && typeof s.tpl === "object") Object.keys(s.tpl).forEach(function (k) {
        var g = s.tpl[k];
        if (okList(g) && !templates[k]) templates[k] = { v: g.v, h: g.h, sources: Array.isArray(g.sources) ? g.sources : ["slide layout"], saved: true };
      });
      return s;
    }, function () { savedRead = null; return null; });
    return savedRead;
  }
  function saveAll() {
    if (!ST.supports("1.3")) return;
    var rec = {};
    if (pres && !pres.none) { rec.v = pres.v; rec.h = pres.h; rec.at = pres.at; }
    var tpl = {}, any = false;
    Object.keys(templates).forEach(function (k) { var g = templates[k]; if (okList(g)) { tpl[k] = { v: g.v, h: g.h, sources: g.sources }; any = true; } });
    if (any) rec.tpl = tpl;
    if (!okList(rec) && !any) return;
    ST.tagStore.save(TAG, rec).catch(function () { /* read from the file next time */ });
  }
  function layoutKey(context, slide) {
    var fallback = "slide:" + slide.id;
    try { if (!slide.layout) return Promise.resolve(fallback); slide.layout.load("id"); } catch (e) { return Promise.resolve(fallback); }
    return context.sync().then(function () { return slide.layout.id ? "layout:" + slide.layout.id : fallback; }, function () { return fallback; });
  }

  // Resolves to the guides for the selected slide, from the kinds chosen in Guides from.
  // force reads the file again, ignoring what was saved or read before. savedOnly uses only
  // what was saved or read before, and never reads the file or copies the slide.
  function loadGuides(context, force, savedOnly) {
    if (!guidesSupported() || !ST.zip) return Promise.resolve(null);
    var from = ST.state.arrGuideFrom || "both", wantPres = from !== "template", wantTpl = from !== "pres";
    var sel = context.presentation.getSelectedSlides(), all = context.presentation.slides;
    sel.load("items/id"); all.load("items/id");
    var slide, key, tpl = null;
    return context.sync().then(function () {
      slide = sel.items[0] || all.items[0];
      if (!slide) return null;
      var index = Math.max(0, all.items.map(function (s) { return s.id; }).indexOf(slide.id));
      return (wantTpl ? layoutKey(context, slide) : Promise.resolve(null)).then(function (k) {
        key = k;
        if (force) { pres = null; templates = {}; return null; }
        return loadSaved();
      }).then(function () {
        tpl = wantTpl ? templates[key] || null : null;
        var needPres = wantPres && !pres, needTpl = wantTpl && !tpl, found = false;
        if (savedOnly) {
          var parts0 = [];
          if (wantPres && pres && !pres.none) parts0.push({ label: "presentation guides", v: pres.v, h: pres.h });
          if (tpl) parts0.push(tpl);
          var g0 = collectGuides(parts0);
          g0.from = from; g0.pres = wantPres ? pres : null; g0.tpl = tpl; g0.partial = needPres || needTpl;
          return { done: g0 };
        }
        // The file is read for presentation guides. Template guides alone come from a copy of
        // the slide, which is far smaller than the file of a deck with pictures or video.
        return (needPres ? readFile(index, needTpl) : Promise.resolve(null)).then(function (f) {
          if (needPres) {
            if (f && f.pres) { pres = { v: f.pres.v, h: f.pres.h, at: Date.now() }; found = true; }
            else pres = { none: true };
          }
          if (needTpl && f && f.tpl) { tpl = templates[key] = f.tpl; found = true; }
          if (needTpl && !tpl) return guidesFromCopy(context, slide).then(function (g) { if (g) { tpl = templates[key] = g; found = true; } });
        }).then(function () { if (found) saveAll(); });
      }).then(function (r) {
        if (r && r.done) { guides = r.done; renderGuideInfo(); return guides; }
        var parts = [];
        if (wantPres && pres && !pres.none) parts.push({ label: "presentation guides", v: pres.v, h: pres.h });
        if (wantTpl && tpl) parts.push(tpl);
        var g = collectGuides(parts);
        g.from = from; g.pres = wantPres ? pres : null; g.tpl = wantTpl ? tpl : null;
        guides = g;
        renderGuideInfo();
        return g;
      });
    });
  }
  // Describes the spacing between guides and points out any that are slightly off the pattern.
  function analyse(list) {
    if (list.length < 2) return { step: null, off: [] };
    var counts = {}, gaps = [];
    for (var i = 1; i < list.length; i++) { var d = Math.round((list[i] - list[i - 1]) * 8) / 8; gaps.push(d); counts[d] = (counts[d] || 0) + 1; }
    var step = Number(Object.keys(counts).sort(function (a, b) { return counts[b] - counts[a]; })[0]);
    // Guides on the pattern share the same remainder after dividing by the step. Ones a little
    // away from it are reported with how far off they are. Far away ones are taken as deliberate.
    var rem = {}, best = null;
    list.forEach(function (p) { var r = Math.round((((p % step) + step) % step) * 8) / 8; rem[r] = (rem[r] || 0) + 1; if (best === null || rem[r] > rem[best]) best = r; });
    var off = [];
    list.forEach(function (p) {
      var d = (((p - best) % step) + step) % step;
      if (d > step / 2) d -= step;
      d = Math.round(d * 8) / 8;
      if (d !== 0 && Math.abs(d) <= Math.max(1, step * 0.1)) off.push({ pos: p, by: d });
    });
    return { step: step, off: off, regular: counts[step] === gaps.length };
  }
  function inch(pt) { return ST.exact(pt / PT); }
  var joinWords = ST.joinWords;
  function describe(list, word) {
    if (!list.length) return "No " + word + " guides.";
    var a = analyse(list), text = ST.plural(list.length, word + " guide");
    if (a.step) text += a.regular ? ", evenly every " + a.step + " pt (" + inch(a.step) + " in)" : ", mostly " + a.step + " pt (" + inch(a.step) + " in) apart";
    text += ". ";
    var after = word === "vertical" ? ["right", "left"] : ["down", "up"];
    text += a.off.length ? ST.plural(a.off.length, "guide") + " slightly off: " + a.off.map(function (o) {
      return inch(o.pos) + " in (" + Math.abs(o.by) + " pt " + (o.by > 0 ? after[0] : after[1]) + ")";
    }).join(", ") + "." : (a.step ? "None off the pattern." : "");
    return text;
  }
  // Each built copy of the Snap section. The first keeps the element ids, later copies only data-snap.
  var roots = [];
  function each(key, fn) { roots.forEach(function (r) { var el = r.querySelector('[data-snap="' + key + '"]'); if (el) fn(el, r); }); }
  function renderGuideInfo() { each("info", renderGuideInfoIn); }
  var WHERE = { pres: "the presentation guides", template: "this slide's layout or its master", both: "the presentation guides, this slide's layout or its master" };
  function when(at) {
    try { return new Date(at).toLocaleString(undefined, { day: "numeric", month: "short", hour: "numeric", minute: "2-digit" }); } catch (e) { return ""; }
  }
  function renderGuideInfoIn(el) {
    if (!ST.inOffice) { el.textContent = "Guides are read from your presentation once the panel is open in PowerPoint."; return; }
    if (!guidesSupported()) { el.textContent = ST.unsupportedText("read guides"); return; }
    if (!guides) { el.textContent = "Guides haven't been read yet. They're read the first time you snap, then saved with the presentation."; return; }
    if (guides.partial && !guides.v.length && !guides.h.length) { el.textContent = "No saved guides for this slide yet. They're read the next time you snap, then saved with the presentation."; return; }
    var text = guides.v.length || guides.h.length
      ? describe(guides.v, "vertical") + " " + describe(guides.h, "horizontal") + " Found in the " + joinWords(guides.sources) + "."
      : "No guides found in " + WHERE[guides.from || "both"] + ".";
    var p = guides.pres;
    if (p && p.none) text += " The file couldn't be read, so presentation guides weren't checked.";
    else if (p && p.at) text += " Presentation guides were read on " + when(p.at) + " and saved with the presentation. Use Read again after moving them.";
    else if (guides.tpl && guides.tpl.saved) text += " Saved with the presentation. Use Read again after changing the layout.";
    if (guides.partial) text += " The rest are read the next time you snap.";
    el.textContent = text;
  }
  function readGuidesNow(force) {
    if (!ST.needOffice()) return;
    if (!ST.require(guidesSupported(), "read guides", null)) return;
    ST.run(function (context) {
      return loadGuides(context, force).then(function (g) {
        if (g) ST.toast(g.v.length + g.h.length ? "Read " + ST.plural(g.v.length + g.h.length, "guide") + "." : "No guides found.", !(g.v.length + g.h.length));
      });
    });
  }
  function useInLayout() {
    if (!guides || (!guides.v.length && !guides.h.length)) { ST.toast("Read the guides first.", true); return; }
    var a = analyse(guides.v.length >= guides.h.length ? guides.v : guides.h), s = ST.state, parts = [];
    if (a.step) { s.spacing = ST.exact(a.step / PT); parts.push("spacing " + s.spacing + " in"); }
    if (guides.v.length) { s.left = ST.exact(guides.v[0] / PT); parts.push("left " + s.left + " in"); }
    if (guides.h.length) { s.top = ST.exact(guides.h[0] / PT); parts.push("top " + s.top + " in"); }
    if (s.preset !== undefined) s.preset = "custom";
    ST.emit("reset");
    ST.changed();
    ST.toast("Grid set from guides: " + parts.join(", ") + ".");
  }
  function snapToGuides(edges) {
    ST.run(function (context) {
      var shapes = context.presentation.getSelectedShapes();
      shapes.load(ST.edges.props(["type", "left", "top", "width", "height"]).map(function (k) { return "items/" + k; }).join(","));
      return loadGuides(context, false).then(function (g) {
        return context.sync().then(function () {
          if (!g) { ST.toast(ST.unsupportedText("read guides"), true); return; }
          if (!g.v.length && !g.h.length) { ST.toast("No guides found. See the guide report at the More level.", true); return; }
          if (!shapes.items.length) { ST.toast("Select the shapes on your slide first.", true); return; }
          return ST.edges.wrap(context, shapes.items, null, { turns: true }).then(function (items) { return toGuides(context, items, g); });
        });
      });
    });
    function toGuides(context, items, g) {
      items.forEach(function (s) {
        var r = s.left + s.width, b = s.top + s.height;
        if (g.v.length) {
          s.left = g.v[nearest(g.v, s.left)];
          if (edges) { var rs = g.v.filter(function (x) { return x > s.left; }); if (rs.length) s.width = rs[nearest(rs, r)] - s.left; }
        }
        if (g.h.length) {
          s.top = g.h[nearest(g.h, s.top)];
          if (edges) { var bs = g.h.filter(function (y) { return y > s.top; }); if (bs.length) s.height = bs[nearest(bs, b)] - s.top; }
        }
      });
      return context.sync().then(function () { ST.toast("Snapped " + ST.plural(items.length, "shape") + " to the guides."); ST.refreshSelection(); });
    }
  }

  function snap() {
    if (ST.state.arrSnap === "guides") {
      if (!ST.needOffice()) return;
      if (!ST.require(guidesSupported(), "read guides", null)) return;
      snapToGuides(!!ST.state.arrSnapEdges);
      return;
    }
    var g = ST.calculate();
    if (!g.valid) { ST.toast("The grid isn't valid. Check its spacing and area.", true); return; }
    ST.withSelection(ST.edges.props(["type", "left", "top", "width", "height"]), function (context, all) {
      return ST.edges.wrap(context, all, null, { turns: true }).then(function (items) { return toGrid(context, items, g); });
    });
  }
  function toGrid(context, items, g) {
    if (ST.state.arrSnap === "fine") {
      var step = g.spacing * PT, ox = g.left * PT, oy = g.top * PT;
      if (!(step > 0)) { ST.toast("Grid spacing needs to be more than 0.", true); return; }
      var round = function (v, o) { return o + Math.round((v - o) / step) * step; };
      items.forEach(function (s) {
        var r = s.left + s.width, b = s.top + s.height;
        s.left = round(s.left, ox); s.top = round(s.top, oy);
        if (ST.state.arrSnapEdges) {
          s.width = Math.max(step, round(r, ox) - s.left);
          s.height = Math.max(step, round(b, oy) - s.top);
        }
      });
      return context.sync().then(function () { ST.toast("Snapped " + ST.plural(items.length, "shape") + " to steps of " + ST.nice(g.spacing) + " in."); ST.refreshSelection(); });
    }
    var L = gridLines();
    items.forEach(function (s) {
      var c = nearest(L.xs, s.left), r = nearest(L.ys, s.top);
      var right = s.left + s.width, bottom = s.top + s.height;
      s.left = L.xs[c]; s.top = L.ys[r];
      if (ST.state.arrSnapResize) {
        var ce = c + nearest(L.xe.slice(c), right), re = r + nearest(L.ye.slice(r), bottom);
        s.width = L.xe[ce] - L.xs[c]; s.height = L.ye[re] - L.ys[r];
      }
    });
    return context.sync().then(function () { ST.toast("Snapped " + ST.plural(items.length, "shape") + " to the grid cells."); ST.refreshSelection(); });
  }

  function renderSnapNote() {
    var el = $("arrSnapNote");
    if (!el) return;
    var mode = ST.state.arrSnap, g = ST.calculate();
    if (mode === "guides") el.textContent = "Moves each shape's top left corner to the nearest guide.";
    else if (mode === "cells") el.textContent = "Moves each shape's top left corner to the nearest column and row corner of the grid (" + g.cols + " x " + g.rows + ").";
    else el.textContent = "Moves each shape's top left corner to the nearest step of g (" + ST.exact(g.spacing) + " in), counted from the grid area's top left.";
  }

  function renderSegs() {
    each("mode", function (seg) { ST.ui.mark(seg, ST.state.arrSnap); });
    each("from", function (seg) { ST.ui.mark(seg, ST.state.arrGuideFrom || "both"); });
    var mode = ST.state.arrSnap;
    function show(sel, on) { Array.prototype.forEach.call(document.querySelectorAll(sel), function (el) { el.classList.toggle("off", !on); }); }
    show(".arr-cells", mode === "cells");
    show(".arr-edges", mode !== "cells");
    show(".arr-guides", mode === "guides");
    renderSnapNote();
  }

  function build(body) {
    var root = document.createElement("div");
    root.className = "snap-box";
    // Grid's copy keeps the ids (its note names the snap setting), wherever tools are built first
    var inGrid = !body.classList.contains("arr-snap-slot");
    root.appendChild(ST.html(inGrid ? MARKUP : MARKUP.replace(/ id="[^"]*"/g, "")));
    body.appendChild(root);
    var first = !roots.length;
    roots.push(root);
    var q = function (key) { return root.querySelector('[data-snap="' + key + '"]'); };
    ST.ui.seg(q("mode"), [["guides", "Guides"], ["cells", "Columns"], ["fine", "Steps"]], function (v) {
      ST.state.arrSnap = v; ST.save(); renderSegs();
      if (v === "guides" && !guides && ST.inOffice && guidesSupported()) readGuidesNow(false);
    });
    ST.ui.seg(q("from"), [["pres", "Presentation"], ["template", "Template"], ["both", "Both"]], function (v) {
      if (ST.state.arrGuideFrom === v) return;
      ST.state.arrGuideFrom = v; ST.save(); guides = null; renderSegs(); renderGuideInfo();
      if (ST.state.arrSnap === "guides" && ST.inOffice && guidesSupported()) readGuidesNow(false);
      else showSaved();
    });
    q("read").addEventListener("click", function () { readGuidesNow(true); });
    q("use").addEventListener("click", useInLayout);
    ["arrSnapResize", "arrSnapEdges"].forEach(function (k) {
      var box = q(k);
      box.checked = !!ST.state[k];
      // The other copy follows through reset
      box.addEventListener("change", function () { ST.state[k] = box.checked; ST.save(); ST.emit("reset"); });
      ST.on("reset", function () { box.checked = !!ST.state[k]; });
    });
    q("go").addEventListener("click", function () { ST.setRepeat("Snap", function () { snap(); }); snap(); });
    renderSegs();
    renderGuideInfo();
    showSavedSoon();
    if (!first) return;
    ST.on("change", renderSnapNote);
    ST.on("reset", renderSegs);
    ST.on("ready", renderGuideInfo);
  }

  // When the panel opens in PowerPoint with Snap set to Guides, the saved guides are shown in
  // every copy of the report. Other snap modes don't show the report, so they read nothing.
  function showSavedSoon() {
    if (ST.state.arrSnap !== "guides" || guides || !roots.length || !ST.inOffice || !guidesSupported() || !ST.zip) return;
    loadSaved().then(function (s) { if (s && !guides) showSaved(); });
  }
  ST.on("ready", showSavedSoon);
  // Shows what was saved or read before for the selected slide, quietly, without reading the file
  function showSaved() {
    if (!ST.inOffice || !guidesSupported() || !ST.zip) return;
    PowerPoint.run(function (context) { return loadGuides(context, false, true); }).catch(function () { /* shown on the next snap */ });
  }

  ST.snap = { defaults: defaults, build: build };
})();

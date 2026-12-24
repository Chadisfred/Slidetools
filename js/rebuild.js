/* Slide rebuild, shared by picture cropping, Copies, Images and Typography. PowerPoint's add-in
   API can't crop or duplicate shapes, so the current slide is exported, its XML is
   edited, and the edited copy replaces the original using the deck's own layout.
   Everything happens in memory inside the panel: nothing is sent anywhere and nothing
   is stored. Only the slide's own XML is edited, never masters or layouts. */
(function () {
  "use strict";

  var ST = window.ST;
  var NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
  var NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  var EMU = 12700; // per point

  // ---------- Zip reading ----------
  function b64ToBytes(b64) {
    var bin = atob(b64), out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
  function inflate(bytes) {
    var ds = new DecompressionStream("deflate-raw");
    var stream = new Blob([bytes]).stream().pipeThrough(ds);
    return new Response(stream).arrayBuffer().then(function (buf) { return new Uint8Array(buf); });
  }
  // Minimal ZIP reader: returns the text of entries whose names pass the filter. When the
  // filter returns "raw", the entry is kept as its stored bytes, not inflated, so pictures
  // can be written back unchanged without holding a second, inflated copy in memory.
  function readZip(bytes, want) {
    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), eocd = -1;
    for (var i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) { if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; } }
    if (eocd < 0) return Promise.reject(new Error("not a zip"));
    var count = view.getUint16(eocd + 10, true), p = view.getUint32(eocd + 16, true), dec = new TextDecoder(), jobs = [];
    for (var n = 0; n < count; n++) {
      if (view.getUint32(p, true) !== 0x02014b50) break;
      var method = view.getUint16(p + 10, true), crc = view.getUint32(p + 16, true), csize = view.getUint32(p + 20, true), usize = view.getUint32(p + 24, true);
      var nameLen = view.getUint16(p + 28, true), extraLen = view.getUint16(p + 30, true), commentLen = view.getUint16(p + 32, true);
      var local = view.getUint32(p + 42, true), name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      var w = want(name);
      if (!w) continue;
      var start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
      var data = bytes.subarray(start, start + csize);
      if (w === "raw") { jobs.push(Promise.resolve({ name: name, raw: true, bytes: data, method: method, crc: crc, usize: usize })); continue; }
      jobs.push((method === 8 ? inflate(data) : Promise.resolve(data)).then((function (nm) {
        return function (raw) { return { name: nm, bytes: raw, get text() { return dec.decode(raw); } }; };
      })(name)));
    }
    return Promise.all(jobs);
  }
  ST.zip = { b64ToBytes: b64ToBytes, readZip: readZip, inflate: inflate };

  // ---------- Zip writing (stored, no compression) ----------
  var CRC = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  // files: [{ name, bytes }] in order. Returns a Uint8Array. An entry with raw: true is
  // written as it was read, still compressed, with its own method, crc and size.
  function writeZip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0;
    files.forEach(function (f) {
      var name = enc.encode(f.name), data = f.bytes, raw = !!f.raw, crc = raw ? f.crc : crc32(data);
      var method = raw ? f.method : 0, usize = raw ? f.usize : data.length;
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
      h.setUint16(8, method, true); h.setUint32(14, crc, true); h.setUint32(18, data.length, true);
      h.setUint32(22, usize, true); h.setUint16(26, name.length, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var d = new DataView(new ArrayBuffer(46));
      d.setUint32(0, 0x02014b50, true); d.setUint16(4, 20, true); d.setUint16(6, 20, true); d.setUint16(8, 0x0800, true);
      d.setUint16(10, method, true); d.setUint32(16, crc, true); d.setUint32(20, data.length, true); d.setUint32(24, usize, true);
      d.setUint16(28, name.length, true); d.setUint32(42, offset, true);
      central.push(new Uint8Array(d.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var size = central.reduce(function (s, p) { return s + p.length; }, 0);
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, size, true); e.setUint32(16, offset, true);
    var all = parts.concat(central, [new Uint8Array(e.buffer)]);
    var out = new Uint8Array(offset + size + 22), at = 0;
    all.forEach(function (p) { out.set(p, at); at += p.length; });
    return out;
  }
  // Encodes in slices a multiple of 3 bytes long, so there's never a second full-size
  // binary string in memory next to the result.
  function bytesToB64(bytes) {
    var out = [], step = 0x6000;
    for (var i = 0; i < bytes.length; i += step) out.push(btoa(String.fromCharCode.apply(null, bytes.subarray(i, i + step))));
    return out.join("");
  }

  // ---------- Slide XML helpers ----------
  function kids(el, ns, name) { return Array.prototype.filter.call(el.childNodes, function (n) { return n.nodeType === 1 && n.namespaceURI === ns && (!name || n.localName === name); }); }
  function kid(el, ns, name) { return kids(el, ns, name)[0] || null; }
  function make(doc, ns, name) { return doc.createElementNS(ns, (ns === NS_A ? "a:" : "p:") + name); }

  var KINDS = { sp: ["nvSpPr", "spPr"], pic: ["nvPicPr", "spPr"], cxnSp: ["nvCxnSpPr", "spPr"], grpSp: ["nvGrpSpPr", "grpSpPr"], graphicFrame: ["nvGraphicFramePr", null] };
  function cNvPr(el) { var k = KINDS[el.localName], nv = k && kid(el, NS_P, k[0]); return nv ? kid(nv, NS_P, "cNvPr") : null; }
  // The element holding off and ext: a:xfrm in the shape properties, or p:xfrm for frames.
  function xfrmOf(el, create) {
    var k = KINDS[el.localName];
    if (!k) return null;
    if (!k[1]) return kid(el, NS_P, "xfrm");
    var props = kid(el, NS_P, k[1]);
    if (!props) return null;
    var x = kid(props, NS_A, "xfrm");
    if (!x && create) { x = make(el.ownerDocument, NS_A, "xfrm"); props.insertBefore(x, props.firstChild); }
    return x;
  }
  function readBox(el) {
    var x = xfrmOf(el), off = x && kid(x, NS_A, "off"), ext = x && kid(x, NS_A, "ext");
    if (!off || !ext) return null;
    return { left: +off.getAttribute("x") / EMU, top: +off.getAttribute("y") / EMU, width: +ext.getAttribute("cx") / EMU, height: +ext.getAttribute("cy") / EMU,
             rot: (+x.getAttribute("rot") || 0) / 60000, flipH: x.getAttribute("flipH") === "1", flipV: x.getAttribute("flipV") === "1" };
  }
  // box: { left, top, width, height } in points, plus optional rot (degrees), flipH, flipV.
  function writeBox(el, box, opts) {
    opts = opts || {};
    var doc = el.ownerDocument, x = xfrmOf(el, true);
    var off = kid(x, NS_A, "off") || x.insertBefore(make(doc, NS_A, "off"), x.firstChild);
    var ext = kid(x, NS_A, "ext") || x.insertBefore(make(doc, NS_A, "ext"), off.nextSibling);
    off.setAttribute("x", Math.round(box.left * EMU)); off.setAttribute("y", Math.round(box.top * EMU));
    if (!opts.positionOnly) { ext.setAttribute("cx", Math.round(box.width * EMU)); ext.setAttribute("cy", Math.round(box.height * EMU)); }
    if (opts.turn) {
      var r = Math.round((((box.rot || 0) % 360) + 360) % 360 * 60000);
      if (r && r !== 21600000) x.setAttribute("rot", r); else x.removeAttribute("rot");
      if (box.flipH) x.setAttribute("flipH", "1"); else x.removeAttribute("flipH");
      if (box.flipV) x.setAttribute("flipV", "1"); else x.removeAttribute("flipV");
    }
  }

  // Finds the slide element for each API shape: by frame within 1 pt, then by name, then id.
  // tags: element names to look at (top level of the shape tree only).
  // Finds the slide XML element for each selected shape. Tries, in turn: the same box (within 1 pt),
  // the same name with a box within 5 pt, a name that only one shape has, then the same id.
  // Shapes wrapped in mc:AlternateContent (newer features with a fallback) are found inside it.
  // lastMiss describes the last shape that couldn't be found, for messages.
  var NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006", lastMiss = null;
  function topShapes(tree, tags) {
    var out = [];
    Array.prototype.forEach.call(tree.childNodes, function (el) {
      if (el.nodeType !== 1) return;
      if (el.namespaceURI === NS_P && tags.indexOf(el.localName) >= 0) { out.push(el); return; }
      if (el.namespaceURI === NS_MC && el.localName === "AlternateContent") {
        var branch = Array.prototype.filter.call(el.childNodes, function (n) { return n.nodeType === 1 && (n.localName === "Choice" || n.localName === "Fallback"); })[0];
        if (branch) kids(branch, NS_P).forEach(function (k) { if (tags.indexOf(k.localName) >= 0) out.push(k); });
      }
    });
    return out;
  }
  function matchShapes(doc, shapes, tags) {
    var tree = doc.getElementsByTagNameNS(NS_P, "spTree")[0];
    var all = tree ? topShapes(tree, tags) : [];
    var info = all.map(function (el) { var c = cNvPr(el); return { el: el, name: c ? c.getAttribute("name") : "", id: c ? c.getAttribute("id") : "", box: readBox(el), used: false }; });
    lastMiss = null;
    return shapes.map(function (p) {
      var near = function (i, tol) { return i.box && Math.abs(i.box.left - p.left) < tol && Math.abs(i.box.top - p.top) < tol && Math.abs(i.box.width - p.width) < tol && Math.abs(i.box.height - p.height) < tol; };
      var free = info.filter(function (i) { return !i.used; });
      var hit = free.filter(function (i) { return near(i, 1); });
      if (hit.length > 1) hit = hit.filter(function (i) { return i.name === p.name; }).concat(hit).slice(0, 1);
      if (!hit.length && p.name) hit = free.filter(function (i) { return i.name === p.name && (!i.box || near(i, 5)); });
      if (!hit.length && p.name) { var named = info.filter(function (i) { return i.name === p.name; }); if (named.length === 1 && !named[0].used) hit = named; }
      if (!hit.length && p.id) hit = free.filter(function (i) { return i.id === String(p.id); });
      if (!hit.length) {
        var inGroup = p.name && Array.prototype.some.call(doc.getElementsByTagNameNS(NS_P, "cNvPr"), function (c) { return c.getAttribute("name") === p.name; });
        lastMiss = { name: p.name || "", inGroup: !!inGroup, count: info.length };
        if (window.console) console.warn("Slide Tools: couldn't match", p, info.map(function (i) { return { name: i.name, id: i.id, box: i.box }; }));
        return null;
      }
      hit[0].used = true;
      return hit[0].el;
    });
  }
  // A plain sentence for a shape matchShapes couldn't find
  function missText() {
    var m = lastMiss;
    if (!m) return "Couldn't find the selected shapes in the slide.";
    var who = m.name ? m.name : "the selected shape";
    return m.inGroup ? "Couldn't change " + who + " on its own, because it's inside a group. Select the whole group." : "Couldn't find " + who + " in the slide. Select it again, or try it on its own.";
  }

  function serialize(doc) {
    var xml = new XMLSerializer().serializeToString(doc);
    return /^<\?xml/.test(xml) ? xml : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml;
  }
  // Lets an edit add a picture to the exported slide: the image goes into ppt/media, the
  // slide gets a relationship to it, and the content types list its extension.
  var NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  var NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
  var IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
  var NS_R_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var TYPES = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml" };
  function mediaHelper(files, slideName) {
    var relsName = slideName.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"), docs = {}, added = [], n = 0;
    function open(name, fallback) {
      if (docs[name]) return docs[name];
      var f = files.filter(function (x) { return x.name === name; })[0];
      docs[name] = new DOMParser().parseFromString(f ? f.text : fallback, "application/xml");
      return docs[name];
    }
    return {
      // Another XML part of the export, such as a chart, as a document. It is written back
      // with the slide, so changes made to it are kept. null when the export has no such part.
      part: function (name) {
        return files.some(function (x) { return x.name === name; }) ? open(name) : null;
      },
      // bytes: Uint8Array, ext: png, jpeg, gif, bmp or svg. Returns the relationship id.
      addImage: function (bytes, ext) {
        var names = files.map(function (f) { return f.name; }).concat(added.map(function (f) { return f.name; }));
        var name; do { n++; name = "ppt/media/slidetools" + n + "." + ext; } while (names.indexOf(name) >= 0);
        added.push({ name: name, bytes: bytes });
        var rels = open(relsName, '<Relationships xmlns="' + NS_REL + '"/>'), root = rels.documentElement, ids = {};
        Array.prototype.forEach.call(root.getElementsByTagNameNS(NS_REL, "Relationship"), function (r) { ids[r.getAttribute("Id")] = 1; });
        var id, k = 0; do { k++; id = "rIdST" + k; } while (ids[id]);
        var rel = rels.createElementNS(NS_REL, "Relationship");
        rel.setAttribute("Id", id); rel.setAttribute("Type", IMAGE_REL); rel.setAttribute("Target", "../media/" + name.split("/").pop());
        root.appendChild(rel);
        var ct = open("[Content_Types].xml", '<Types xmlns="' + NS_CT + '"/>'), types = ct.documentElement;
        var has = Array.prototype.some.call(types.getElementsByTagNameNS(NS_CT, "Default"), function (d) { return String(d.getAttribute("Extension")).toLowerCase() === ext; });
        if (!has) { var d = ct.createElementNS(NS_CT, "Default"); d.setAttribute("Extension", ext); d.setAttribute("ContentType", TYPES[ext]); types.insertBefore(d, types.firstChild); }
        return id;
      },
      // Drops picture links the slide no longer uses, such as a picture swapped for a new one,
      // so the old image isn't carried along unseen. Returns how many were dropped.
      dropUnused: function (doc) {
        var used = {};
        Array.prototype.forEach.call(doc.getElementsByTagName("*"), function (el) {
          Array.prototype.forEach.call(el.attributes, function (a) { if (a.namespaceURI === NS_R_DOC) used[a.value] = 1; });
        });
        var f = files.filter(function (x) { return x.name === relsName; })[0], wasOpen = !!docs[relsName];
        if (!f && !wasOpen) return 0;
        var rels = open(relsName, '<Relationships xmlns="' + NS_REL + '"/>'), gone = 0;
        Array.prototype.slice.call(rels.documentElement.getElementsByTagNameNS(NS_REL, "Relationship")).forEach(function (r) {
          if (r.getAttribute("Type") === IMAGE_REL && r.getAttribute("TargetMode") !== "External" && !used[r.getAttribute("Id")]) { r.parentNode.removeChild(r); gone++; }
        });
        if (!gone && !wasOpen) delete docs[relsName]; // opened only to check: keep the original bytes
        return gone;
      },
      changed: function () { var out = {}, enc = new TextEncoder(); Object.keys(docs).forEach(function (k) { out[k] = enc.encode(serialize(docs[k])); }); return out; },
      added: function () {
        // A rels file that didn't exist in the export is new
        var have = files.map(function (f) { return f.name; }), out = added.slice(), enc = new TextEncoder();
        Object.keys(docs).forEach(function (k) { if (have.indexOf(k) < 0) out.push({ name: k, bytes: enc.encode(serialize(docs[k])) }); });
        return out;
      }
    };
  }

  function supported() { return ST.inOffice && ST.supports("1.8") && typeof DecompressionStream === "function" && typeof TextEncoder === "function" && !!ST.zip; }

  // Exports the selected slide, lets editFn change its XML document, then swaps the copy in.
  // editFn(doc, extra) returns a result with a count; nothing is swapped when the count is 0.
  // extra.files lists every part of the export (read only), and extra.addImage adds a picture.
  // Resolves to that result, plus slideId: the new slide's id when one was inserted.
  // A plain message for a rebuild that stops part way, shown instead of PowerPoint's own text.
  function stop(message) { var e = new Error(message); e.friendly = true; return e; }
  var busy = false, lastSwap = null, stage = "";
  // Shape ids and boxes, to tell whether someone else changed the slide during a rebuild.
  function shapePrint(shapes) {
    return shapes.items.map(function (s) { return [s.id, Math.round(s.left), Math.round(s.top), Math.round(s.width), Math.round(s.height)].join(","); }).join("|");
  }
  function edit(context, editFn) {
    if (busy) return Promise.reject(stop("The slide is still being updated. Try again in a moment."));
    busy = true; stage = "";
    return editOnce(context, editFn).then(function (r) { busy = false; return r; }, function (e) {
      busy = false;
      if (window.console) console.error(e);
      if (e && !e.friendly && e.code !== undefined) {
        // PowerPoint refused, often because someone else is editing: say so plainly
        throw stop(stage === "inserted"
          ? "The updated slide was added, but PowerPoint couldn't remove the original. Delete the extra copy of the slide."
          : "PowerPoint couldn't update the slide, so nothing was changed. If someone else is editing this file, wait a moment and try again.");
      }
      throw e;
    });
  }
  function editOnce(context, editFn) {
    var sel = context.presentation.getSelectedSlides(), deck = context.presentation.slides;
    sel.load("items/id");
    deck.load("items/id");
    var slide, result, before, shapes;
    return context.sync().then(function () {
      if (!sel.items.length) throw stop("Click a slide first, then try again.");
      slide = sel.items[0];
      shapes = slide.shapes; shapes.load("items/id,items/left,items/top,items/width,items/height");
      var data = slide.exportAsBase64();
      return context.sync().then(function () { before = shapePrint(shapes); return data.value; });
    }).then(function (value) {
      // Only XML is unpacked. Pictures and other media stay as their stored bytes and go back as they were.
      return readZip(b64ToBytes(value), function (n) { return /\.(xml|rels)$/i.test(n) ? true : "raw"; });
    }).then(function (files) {
      var slideFiles = files.filter(function (f) { return /^ppt\/slides\/slide\d+\.xml$/.test(f.name); });
      if (slideFiles.length !== 1) throw new Error("Unexpected export");
      var part = slideFiles[0], doc = new DOMParser().parseFromString(part.text, "application/xml");
      var media = mediaHelper(files, part.name);
      result = editFn(doc, { addImage: media.addImage, part: media.part, partName: part.name, files: files }) || { count: 0 };
      if (!result.count) return result;
      media.dropUnused(doc);
      var enc = new TextEncoder(), changed = media.changed();
      changed[part.name] = enc.encode(serialize(doc));
      var list = files.map(function (f) { return changed[f.name] ? { name: f.name, bytes: changed[f.name] } : f; }).concat(media.added());
      list = writeZip(list); files = null;
      var b64 = bytesToB64(list); list = null;
      var index = deck.items.map(function (s) { return s.id; }).indexOf(slide.id);
      // Check nobody else changed or removed the slide while it was being edited
      var now = context.presentation.slides, again = slide.shapes;
      now.load("items/id"); again.load("items/id,items/left,items/top,items/width,items/height");
      return context.sync().then(function () {
        if (now.items.map(function (s) { return s.id; }).indexOf(slide.id) < 0 || shapePrint(again) !== before)
          throw stop("Someone changed this slide while it was being updated. Nothing was changed. Try again.");
        // The copy goes in first, and the original is deleted only once the copy is in
        context.presentation.insertSlidesFromBase64(b64, { formatting: "UseDestinationTheme", targetSlideId: slide.id });
        b64 = null;
        return context.sync();
      }).then(function () {
        stage = "inserted";
        slide.delete();
        return context.sync();
      }).then(function () {
        var after = context.presentation.slides;
        after.load("items/id");
        return context.sync().then(function () {
          var fresh = after.items[index];
          if (fresh) { result.slideId = fresh.id; lastSwap = { from: slide.id, to: fresh.id }; }
          if (fresh && ST.supports("1.5")) { context.presentation.setSelectedSlides([fresh.id]); return context.sync(); }
        });
      }).then(function () { return result; });
    });
  }

  // ---------- Reading without changing ----------
  // Exports the selected slide and unpacks its XML parts only, never pictures. Nothing is
  // swapped, so it takes no lock and doesn't check for other people's changes.
  // fn(doc, extra) gets the slide's XML document and extra.files; read resolves to its result.
  // The theme found in the export is kept, so other tools don't export the slide again for it.
  var themes = {}, lastTheme = null;
  function themeKey(slide) {
    try { return slide.slideMaster && slide.slideMaster.id ? "master:" + slide.slideMaster.id : "slide:" + slide.id; } catch (e) { return "slide:" + slide.id; }
  }
  function loadMaster(slide) { try { slide.slideMaster.load("id"); } catch (e) { /* older host: keyed by slide */ } }
  function exportParts(context, slide) {
    var data = slide.exportAsBase64();
    loadMaster(slide);
    return context.sync().then(function () {
      return readZip(b64ToBytes(data.value), function (n) { return /\.(xml|rels)$/i.test(n); });
    }).then(function (files) {
      var t = files.filter(function (f) { return /^ppt\/theme\/theme\d+\.xml$/.test(f.name); }).map(function (f) { return { name: f.name, text: f.text }; });
      if (t.length) { themes[themeKey(slide)] = t; lastTheme = t; }
      return files;
    });
  }
  function read(context, fn) {
    var sel = context.presentation.getSelectedSlides();
    sel.load("items/id");
    return context.sync().then(function () {
      if (!sel.items.length) throw stop("Click a slide first, then try again.");
      return exportParts(context, sel.items[0]);
    }).then(function (files) {
      var part = files.filter(function (f) { return /^ppt\/slides\/slide\d+\.xml$/.test(f.name); })[0];
      var doc = part ? new DOMParser().parseFromString(part.text, "application/xml") : null;
      return fn(doc, { files: files });
    });
  }
  // The theme parts ({ name, text }) of the selected slide's master. Read from an export the
  // first time, then kept for every slide with that master.
  ST.theme = {
    get: function (context) {
      var sel = context.presentation.getSelectedSlides(), all = context.presentation.slides;
      sel.load("items/id"); all.load("items/id");
      return context.sync().then(function () {
        var slide = sel.items[0] || all.items[0];
        if (!slide) return [];
        loadMaster(slide);
        return context.sync().catch(function () { /* keyed by slide */ }).then(function () {
          var have = themes[themeKey(slide)];
          if (have) return have;
          return exportParts(context, slide).then(function () { return themes[themeKey(slide)] || []; });
        });
      });
    },
    clear: function () { themes = {}; lastTheme = null; },
    // A theme part's fonts: { heading, body }, the Latin typefaces, or null where none is set
    fonts: function (text) {
      var d = new DOMParser().parseFromString(text || "<x/>", "application/xml"), out = {};
      [["heading", "majorFont"], ["body", "minorFont"]].forEach(function (a) {
        var el = d.getElementsByTagNameNS(NS_A, a[1])[0], latin = el && kid(el, NS_A, "latin");
        out[a[0]] = latin && latin.getAttribute("typeface") || null;
      });
      return out;
    },
    // The fonts of the theme among parts as ST.theme.get gives them: { heading, body }, empty when there is none
    fontsOf: function (parts) {
      var t = (parts || []).filter(function (p) { return /theme\d+\.xml$/.test(p.name); })[0] || (parts || [])[0];
      return t ? ST.theme.fonts(t.text) : {};
    },
    // The theme parts read most recently, without asking PowerPoint (null before any read)
    cached: function () { return lastTheme; },
    // A theme part's colour scheme: { dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink } as
    // "#RRGGBB", plus tx1, bg1, tx2 and bg2 for the slots slides use.
    scheme: function (text) {
      var out = {}, d = new DOMParser().parseFromString(text || "<x/>", "application/xml"), s = d.getElementsByTagNameNS(NS_A, "clrScheme")[0];
      if (!s) return out;
      kids(s, NS_A).forEach(function (n) { var hex = ST.theme.colourIn(n); if (hex) out[n.localName] = hex; });
      [["tx1", "dk1"], ["bg1", "lt1"], ["tx2", "dk2"], ["bg2", "lt2"]].forEach(function (a) { if (out[a[1]]) out[a[0]] = out[a[1]]; });
      return out;
    },
    // The colour inside a theme element (an srgbClr, or a system colour's last value) as "#RRGGBB"
    colourIn: function (el) {
      var v = el && el.getElementsByTagNameNS(NS_A, "srgbClr")[0], y = el && el.getElementsByTagNameNS(NS_A, "sysClr")[0];
      var hex = v ? v.getAttribute("val") : y ? y.getAttribute("lastClr") : null;
      return hex && /^[0-9a-f]{6}$/i.test(hex) ? "#" + hex.toUpperCase() : null;
    },
    // "#RRGGBB" for a colour as specXml takes it, from the cached theme, or null when unknown
    preview: function (spec) {
      var p = String(spec || "").split("/");
      if (/^#[0-9a-f]{6}$/i.test(p[0])) return p[0].toUpperCase();
      if (!lastTheme) return null;
      var hex = ST.theme.scheme(lastTheme[0].text)[p[0]];
      return hex ? ST.color.shade(hex, p[1] ? +p[1] / 100 : 1, p[2] ? +p[2] / 100 : 0) : null;
    }
  };

  // ---------- Parts and relationships ----------
  // Zip paths: a target in a .rels file is relative to the folder of the part it belongs to.
  function resolvePath(fromPart, target) {
    if (target.charAt(0) === "/") return target.slice(1);
    var parts = fromPart.split("/").slice(0, -1);
    target.split("/").forEach(function (seg) { if (seg === "..") parts.pop(); else if (seg && seg !== ".") parts.push(seg); });
    return parts.join("/");
  }
  function relsPath(part) { var i = part.lastIndexOf("/"); return part.slice(0, i) + "/_rels/" + part.slice(i + 1) + ".rels"; }
  // The relationships in a .rels file's text: [{ id, type, target }]
  function relations(text) {
    var doc = new DOMParser().parseFromString(text || "<x/>", "application/xml");
    return Array.prototype.filter.call(doc.getElementsByTagName("*"), function (el) { return el.localName === "Relationship"; })
      .map(function (el) { return { id: el.getAttribute("Id"), type: el.getAttribute("Type") || "", target: el.getAttribute("Target") || "" }; });
  }

  // Colour XML (as text) for a theme colour, optionally darker (lumMod) or lighter (lumMod plus lumOff)
  // slot: a theme slot such as accent1, or a colour such as #C00000 from the template or your colours.
  // Darker and lighter variants use the same lumMod and lumOff for both, like PowerPoint's own tints.
  function colourXml(slot, mod, off, alpha) {
    var fx = (mod ? '<a:lumMod val="' + mod + '"/>' : "") + (off ? '<a:lumOff val="' + off + '"/>' : "") + (alpha !== null && alpha !== undefined ? '<a:alpha val="' + alpha + '"/>' : "");
    if (/^#[0-9a-f]{6}$/i.test(slot)) return '<a:srgbClr val="' + slot.slice(1).toUpperCase() + '">' + fx + "</a:srgbClr>";
    return '<a:schemeClr val="' + slot + '">' + fx + "</a:schemeClr>";
  }
  // A colour written as text: "#RRGGBB", a theme slot ("accent1"), or a slot with a darker or
  // lighter variant as percentages ("accent1/50" is lumMod 50%, "accent1/60/40" adds lumOff 40%).
  function specXml(spec, alpha) {
    var p = String(spec || "tx1").split("/");
    return colourXml(p[0], p[1] ? Math.round(+p[1] * 1000) : 0, p[2] ? Math.round(+p[2] * 1000) : 0, alpha);
  }
  function solidXml(colour) { return colour ? "<a:solidFill>" + colour + "</a:solidFill>" : "<a:noFill/>"; }
  // An outline: width in EMU, colour XML (none for no line), and an optional preset dash such as sysDot
  function lineXml(w, colour, dash) {
    if (!colour) return "<a:ln><a:noFill/></a:ln>";
    return '<a:ln w="' + Math.round(w) + '">' + solidXml(colour) + (dash && dash !== "solid" ? '<a:prstDash val="' + dash + '"/>' : "") + "</a:ln>";
  }
  // ---------- Shape XML (as text) ----------
  // Shared by the tools that write new shapes into a slide: Elements and Charts. Sizes in points.
  function emu(pt) { return Math.round(pt * EMU); }
  function safe(t) { return ST.esc(t); }
  // runs: [{ t, b, i, sz, c (colour XML), mj (heading font), font (a font name, instead of the theme fonts), br (a line
  // break before this run) }]. o: { align, bullet, marL, hang (a hanging indent in points), lead (exact line spacing in
  // points), spcBef, spcAft }
  function para(runs, o) {
    o = o || {};
    var ppr = "", ind = o.bullet ? o.marL : o.hang;
    var attrs = (o.align ? ' algn="' + o.align + '"' : "") + (ind ? ' marL="' + emu(ind) + '" indent="' + emu(-ind) + '"' : ' marL="0" indent="0"');
    var inner = (o.lead ? '<a:lnSpc><a:spcPts val="' + Math.round(o.lead * 100) + '"/></a:lnSpc>' : "") + (o.spcBef ? '<a:spcBef><a:spcPts val="' + Math.round(o.spcBef * 100) + '"/></a:spcBef>' : "") +
      (o.spcAft ? '<a:spcAft><a:spcPts val="' + Math.round(o.spcAft * 100) + '"/></a:spcAft>' : "") +
      (o.bullet ? '<a:buClr>' + o.bullet.c + '</a:buClr><a:buSzPct val="100000"/><a:buFont typeface="Arial"/><a:buChar char="' + o.bullet.ch + '"/>' : "<a:buNone/>");
    ppr = "<a:pPr" + attrs + ">" + inner + "</a:pPr>";
    var body = runs.map(function (r) {
      var rpr = '<a:rPr lang="en-US" sz="' + Math.round(r.sz * 100) + '"' + (r.b ? ' b="1"' : ' b="0"') + (r.i ? ' i="1"' : "") + ' dirty="0"><a:solidFill>' + r.c + '</a:solidFill><a:latin typeface="' + safe(r.font || (r.mj ? "+mj-lt" : "+mn-lt")) + '"/>' + (r.font ? '<a:cs typeface="' + safe(r.font) + '"/>' : "") + "</a:rPr>";
      return (r.br ? "<a:br>" + rpr + "</a:br>" : "") + "<a:r>" + rpr + "<a:t>" + safe(r.t) + "</a:t></a:r>";
    }).join("");
    var end = runs[0] ? '<a:endParaRPr lang="en-US" sz="' + Math.round(runs[0].sz * 100) + '" dirty="0"/>' : "";
    return "<a:p>" + ppr + body + end + "</a:p>";
  }
  function txBody(paras, inset, anchor) {
    return '<p:txBody><a:bodyPr wrap="square" lIns="' + emu(inset.l) + '" tIns="' + emu(inset.t) + '" rIns="' + emu(inset.r) + '" bIns="' + emu(inset.b) + '" anchor="' + (anchor || "t") + '" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>' + paras.join("") + "</p:txBody>";
  }
  // o: { fill, fillXml, line { c, w }, geom (a preset), adj { name: value } for the preset, rot, text }
  function sp(id, name, b, o) {
    o = o || {};
    var xf = '<a:xfrm' + (o.rot ? ' rot="' + o.rot + '"' : "") + '><a:off x="' + emu(b.x) + '" y="' + emu(b.y) + '"/><a:ext cx="' + emu(b.w) + '" cy="' + emu(b.h) + '"/></a:xfrm>';
    var fill = o.fillXml || (o.fill ? "<a:solidFill>" + o.fill + "</a:solidFill>" : "<a:noFill/>");
    var tx = o.text || txBody([para([{ t: "", sz: 12, c: colourXml("tx1") }])], { l: 0, t: 0, r: 0, b: 0 });
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + safe(name) + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr>' + xf + '<a:prstGeom prst="' + (o.geom || "rect") + '">' + (o.adj ? "<a:avLst>" + Object.keys(o.adj).map(function (k) { return '<a:gd name="' + k + '" fmla="val ' + Math.round(o.adj[k]) + '"/>'; }).join("") + "</a:avLst>" : "<a:avLst/>") + "</a:prstGeom>" + fill + lineXml(o.line ? emu(o.line.w) : 0, o.line ? o.line.c : null) + "</p:spPr>" + tx + "</p:sp>";
  }
  // A line through points [[x, y], ...] in points, as a freeform shape, so it can be edited with Edit Points.
  // o: { w (weight), c (colour XML), head: a PowerPoint arrowhead at the end (triangle, arrow, stealth, oval), headW, headLen }
  function freeform(id, name, pts, o) {
    var xs = pts.map(function (p) { return p[0]; }), ys = pts.map(function (p) { return p[1]; });
    var x0 = Math.min.apply(Math, xs), y0 = Math.min.apply(Math, ys), cw = Math.max(emu(Math.max.apply(Math, xs) - x0), 1), ch = Math.max(emu(Math.max.apply(Math, ys) - y0), 1);
    var pt = function (p) { return '<a:pt x="' + emu(p[0] - x0) + '" y="' + emu(p[1] - y0) + '"/>'; };
    var path = "<a:moveTo>" + pt(pts[0]) + "</a:moveTo>" + pts.slice(1).map(function (p) { return "<a:lnTo>" + pt(p) + "</a:lnTo>"; }).join("");
    var head = o.head ? '<a:tailEnd type="' + o.head + '" w="' + (o.headW || "med") + '" len="' + (o.headLen || "med") + '"/>' : "";
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + safe(name) + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + emu(x0) + '" y="' + emu(y0) + '"/><a:ext cx="' + cw + '" cy="' + ch + '"/></a:xfrm>' +
      '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="' + cw + '" h="' + ch + '" fill="none">' + path + "</a:path></a:pathLst></a:custGeom><a:noFill/>" +
      '<a:ln w="' + emu(o.w) + '" cap="flat"><a:solidFill>' + o.c + '</a:solidFill><a:miter lim="800000"/>' + head + "</a:ln></p:spPr>" +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>';
  }
  // A picture filling box b. rId is a PNG; svgId, when given, is an SVG that PowerPoint draws instead, keeping
  // the PNG for versions that can't show SVG.
  function picture(id, name, b, rId, svgId) {
    var svg = svgId ? '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="' + svgId + '"/></a:ext></a:extLst>' : "";
    return '<p:pic xmlns:p="' + NS_P + '" xmlns:a="' + NS_A + '" xmlns:r="' + NS_R_DOC + '"><p:nvPicPr><p:cNvPr id="' + id + '" name="' + safe(name) + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + rId + '">' + svg + '</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + emu(b.x) + '" y="' + emu(b.y) + '"/><a:ext cx="' + emu(b.w) + '" cy="' + emu(b.h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }
  function group(id, name, b, kids) {
    return '<p:grpSp xmlns:p="' + NS_P + '" xmlns:a="' + NS_A + '"><p:nvGrpSpPr><p:cNvPr id="' + id + '" name="' + safe(name) + '"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="' + emu(b.x) + '" y="' + emu(b.y) + '"/><a:ext cx="' + emu(b.w) + '" cy="' + emu(b.h) + '"/><a:chOff x="' + emu(b.x) + '" y="' + emu(b.y) + '"/><a:chExt cx="' + emu(b.w) + '" cy="' + emu(b.h) + '"/></a:xfrm></p:grpSpPr>' + kids.join("") + "</p:grpSp>";
  }

  // A table as one graphic frame, with no table style, so only the cells' own fills and lines show.
  // cols: widths in points. rows: [{ h (minimum, points), cells: [{ paras, fill (colour XML), anchor,
  // inset { l, t, r, b }, span, lines { l, t, r, b: { w (points), c (colour XML) } } }] }].
  // A cell with span n is followed by n - 1 merged cells. PowerPoint grows a row to fit its text.
  function cellLine(tag, spec) {
    return spec && spec.w ? "<a:" + tag + ' w="' + emu(spec.w) + '" cmpd="sng"><a:solidFill>' + spec.c + "</a:solidFill></a:" + tag + ">" : "<a:" + tag + ' w="0"><a:noFill/></a:' + tag + ">";
  }
  function cellXml(c, merged) {
    var inset = c.inset || { l: 0, t: 0, r: 0, b: 0 }, ln = c.lines || {};
    var tx = "<a:txBody><a:bodyPr/><a:lstStyle/>" + (merged || !c.paras || !c.paras.length ? "<a:p><a:endParaRPr lang=\"en-US\" dirty=\"0\"/></a:p>" : c.paras.join("")) + "</a:txBody>";
    var pr = '<a:tcPr marL="' + emu(inset.l) + '" marR="' + emu(inset.r) + '" marT="' + emu(inset.t) + '" marB="' + emu(inset.b) + '" anchor="' + (c.anchor || "t") + '">' +
      cellLine("lnL", ln.l) + cellLine("lnR", ln.r) + cellLine("lnT", ln.t) + cellLine("lnB", ln.b) + solidXml(c.fill) + "</a:tcPr>";
    return "<a:tc" + (merged ? ' hMerge="1"' : c.span > 1 ? ' gridSpan="' + c.span + '"' : "") + ">" + tx + pr + "</a:tc>";
  }
  function table(id, name, b, cols, rows) { // b: { x, y }, the size comes from cols and rows
    var grid = cols.map(function (w) { return '<a:gridCol w="' + emu(w) + '"/>'; }).join("");
    var body = rows.map(function (r) {
      return '<a:tr h="' + emu(r.h) + '">' + r.cells.map(function (c) {
        var out = cellXml(c, false);
        for (var i = 1; i < (c.span || 1); i++) out += cellXml(c, true);
        return out;
      }).join("") + "</a:tr>";
    }).join("");
    var h = rows.reduce(function (n, r) { return n + r.h; }, 0), w = cols.reduce(function (n, c) { return n + c; }, 0);
    return '<p:graphicFrame xmlns:p="' + NS_P + '" xmlns:a="' + NS_A + '"><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="' + safe(name) + '"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + emu(b.x) + '" y="' + emu(b.y) + '"/><a:ext cx="' + emu(w) + '" cy="' + emu(h) + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="0" bandRow="0"/><a:tblGrid>' + grid + "</a:tblGrid>" + body + "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>";
  }

  // Text size estimates. PowerPoint does the real wrapping; these keep layouts close to it.
  function linesFor(text, sz, width) {
    var perLine = Math.max(4, Math.floor(width / (sz * 0.5)));
    return String(text || "").split("\n").reduce(function (n, p) { return n + Math.max(1, Math.ceil(p.length / perLine)); }, 0);
  }
  function textH(text, sz, width) { return linesFor(text, sz, width) * sz * 1.2; }
  function textW(text, sz) { return String(text || "").length * sz * 0.5; }

  // The highest shape id on a slide, so new shapes can take the ids after it
  function maxId(doc) {
    var m = 0;
    Array.prototype.forEach.call(doc.getElementsByTagNameNS(NS_P, "cNvPr"), function (c) { m = Math.max(m, +c.getAttribute("id") || 0); });
    return m;
  }
  // A picture's crop as fractions of each side
  function readCrop(pic) {
    var bf = kid(pic, NS_P, "blipFill"), r = bf && kid(bf, NS_A, "srcRect"), v = function (k) { return r && r.getAttribute(k) ? +r.getAttribute(k) / 100000 : 0; };
    return { l: v("l"), t: v("t"), r: v("r"), b: v("b") };
  }

  ST.rebuild = { NS_P: NS_P, read: read, maxId: maxId, readCrop: readCrop, resolvePath: resolvePath, relsPath: relsPath, colourXml: colourXml, specXml: specXml, solidXml: solidXml, lineXml: lineXml, shapes: { para: para, txBody: txBody, sp: sp, freeform: freeform, picture: picture, group: group, table: table, textH: textH, textW: textW }, relations: relations, NS_R_DOC: NS_R_DOC, NS_A: NS_A, EMU: EMU, crc32: crc32, writeZip: writeZip, bytesToB64: bytesToB64,
                 kids: kids, kid: kid, make: make, cNvPr: cNvPr, xfrmOf: xfrmOf, readBox: readBox, writeBox: writeBox,
                 matchShapes: matchShapes, missText: missText, stop: stop, supported: supported, edit: edit, _mediaHelper: mediaHelper,
                 isBusy: function () { return busy; }, lastSwap: function () { return lastSwap; } };
})();

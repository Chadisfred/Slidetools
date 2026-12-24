/* Picture cropping for Size, Grid Fit and Snap. Pictures are cropped to fill a new frame
   instead of being stretched. The crop is written to the slide XML through the shared slide rebuild
   (js/rebuild.js), which works in memory and edits only the slide. */
(function () {
  "use strict";

  var ST = window.ST, R = ST.rebuild, NS_P = R.NS_P, NS_A = R.NS_A, kid = R.kid, make = R.make;

  // ---------- Crop maths (pure) ----------
  // pic: { left, top, width, height, crop: {l,t,r,b} as fractions }
  // frame: the new { left, top, width, height }; f: anchor factors { x, y } from 0 to 1.
  // Keeps the picture's scale and place, so the frame shows more or less of it. If the
  // frame would run past the picture's edges, the picture grows just enough to cover it.
  function cropFor(pic, frame, f) {
    var c = pic.crop || { l: 0, t: 0, r: 0, b: 0 };
    // The whole picture as it sits on the slide now, before cropping
    var full = function (pos, size, lo, hi) { var vis = 1 - lo - hi; if (!(vis > 0)) { vis = 1; lo = 0; } var whole = size / vis; return { start: pos - lo * whole, size: whole }; };
    var X = full(pic.left, pic.width, c.l, c.r), Y = full(pic.top, pic.height, c.t, c.b);
    // One scale for both directions, so the picture is never stretched
    var k = Math.max(1, frame.width / X.size, frame.height / Y.size);
    var fit = function (A, npos, nsize, fa) {
      var start = A.start, size = A.size;
      if (k > 1) { var p = npos + fa * nsize; start = p - (p - start) * k; size *= k; }
      start = Math.min(npos, Math.max(npos + nsize - size, start));
      return [Math.max(0, (npos - start) / size), Math.max(0, (start + size - npos - nsize) / size)];
    };
    var x = fit(X, frame.left, frame.width, f.x), y = fit(Y, frame.top, frame.height, f.y);
    return { l: x[0], r: x[1], t: y[0], b: y[1] };
  }

  // Crop for a picture that fills a new frame wherever it is. It is trimmed only inside what
  // shows now, so nothing cropped out by hand comes back, and from Crop position (Images).
  // fits remembers what showed before the first fit, so trying one grid after another doesn't
  // trim more each time, and a crop moved in between keeps its place. Kept until the panel closes.
  var fits = [];
  // The latest fit of this picture that trimmed as much each way, and within what showed then
  function pastFit(key, c) {
    return fits.filter(function (p) {
      return p.key === key && Math.abs(p.x - c.l - c.r) < 0.0001 && Math.abs(p.y - c.t - c.b) < 0.0001 &&
        ["l", "t", "r", "b"].every(function (k) { return c[k] > p.from[k] - 0.001; });
    }).pop();
  }
  // Which picture this is on any copy of the slide: its name and its image file's checksum
  function pictureKey(el, extra) {
    var file = function (n) { return extra.files.filter(function (f) { return f.name === n; })[0] || {}; };
    var blip = kid(kid(el, NS_P, "blipFill"), NS_A, "blip"), id = blip && blip.getAttributeNS(R.NS_R_DOC, "embed");
    var rel = R.relations(file(R.relsPath(extra.partName)).text).filter(function (r) { return r.id === id; })[0];
    return R.cNvPr(el).getAttribute("name") + "|" + (rel ? file(R.resolvePath(extra.partName, rel.target)).crc : "");
  }
  // A Crop position click on a fitted picture. A direction with nothing trimmed yet has no crop to
  // move, so the next fit uses the click there. The middle leaves that direction as it was.
  function aim(el, extra, f) {
    var past = pastFit(pictureKey(el, extra), R.readCrop(el));
    if (past) past.f = { x: f.x === 0.5 ? past.f.x : f.x, y: f.y === 0.5 ? past.f.y : f.y };
  }
  function fitCrop(pic, frame) {
    var c = pic.crop, past = pastFit(pic.key, c);
    // Blank space around a picture is a crop below 0, and there is nothing to keep there
    var from = past ? past.from : { l: Math.max(0, c.l), t: Math.max(0, c.t), r: Math.max(0, c.r), b: Math.max(0, c.b) }, f = past ? past.f : ST.picture.factors(ST.state.imgPos);
    var cutX = c.l + c.r - from.l - from.r, cutY = c.t + c.b - from.t - from.b;
    f = { x: cutX > 0.001 ? (c.l - from.l) / cutX : f.x, y: cutY > 0.001 ? (c.t - from.t) / cutY : f.y };
    // Shares of the whole picture that show, before and after
    var vx = 1 - from.l - from.r, vy = 1 - from.t - from.b;
    var W = pic.width / (1 - c.l - c.r), H = pic.height / (1 - c.t - c.b);
    var k = Math.max(frame.width / (W * vx), frame.height / (H * vy));
    var x = vx - frame.width / (W * k), y = vy - frame.height / (H * k);
    var out = { l: from.l + x * f.x, r: from.r + x * (1 - f.x), t: from.t + y * f.y, b: from.b + y * (1 - f.y) };
    fits.push({ key: pic.key, x: out.l + out.r, y: out.t + out.b, from: from, f: f });
    return out;
  }

  // ---------- Slide XML ----------
  var readCrop = R.readCrop;
  function writePicture(doc, pic, frame, crop) {
    var bf = kid(pic, NS_P, "blipFill");
    var r = kid(bf, NS_A, "srcRect");
    if (!r) { r = make(doc, NS_A, "srcRect"); var blip = kid(bf, NS_A, "blip"); bf.insertBefore(r, blip ? blip.nextSibling : bf.firstChild); }
    ["l", "t", "r", "b"].forEach(function (k) { var n = Math.round(crop[k] * 100000); if (n) r.setAttribute(k, n); else r.removeAttribute(k); });
    R.writeBox(pic, frame);
  }

  // PowerPoint calls an SVG picture, such as a placed assembly's drawing, a Graphic
  function isPicture(type) { return type === "Image" || type === "Graphic"; }
  // Resolves to a list of booleans: true where the shape is a picture.
  function pictureFlags(context, items) {
    var ph = items.filter(function (s) { return s.type === "Placeholder"; });
    if (!ph.length || !ST.supports("1.8")) return Promise.resolve(items.map(function (s) { return isPicture(s.type); }));
    ph.forEach(function (s) { s.placeholderFormat.load("containedType"); });
    return context.sync().then(function () {
      return items.map(function (s) { return isPicture(s.type) || (s.type === "Placeholder" && isPicture(s.placeholderFormat.containedType)); });
    }).catch(function () { return items.map(function (s) { return isPicture(s.type); }); });
  }

  // jobs: [{ shape, frame, anchor }] where frame is the new size in points. With no anchor the
  // picture is trimmed as fitCrop says. Resolves { cropped, missed, slideId } with missed as jobs.
  function apply(context, jobs) {
    var missed = [];
    return R.edit(context, function (doc, extra) {
      // Shape values are already in points
      var pics = jobs.map(function (j) { var s = j.shape; return { left: s.left, top: s.top, width: s.width, height: s.height, name: s.name, id: s.id }; });
      var els = R.matchShapes(doc, pics, ["pic"]), done = 0;
      els.forEach(function (el, i) {
        if (!el) { missed.push(jobs[i]); return; }
        var p = pics[i]; p.crop = readCrop(el); p.key = pictureKey(el, extra);
        var f = jobs[i].frame, a = jobs[i].anchor;
        writePicture(doc, el, f, a ? cropFor(p, f, a) : fitCrop(p, f));
        done++;
      });
      return { count: done };
    }).then(function (r) { return { cropped: r.count, missed: missed, slideId: r.slideId }; });
  }

  // After a slide swap, selects the shapes with these names on the new copy. Selects nothing
  // when another shape shares a name, since the wrong one could be picked.
  function selectNames(context, slideId, names) {
    if (!slideId || !names.length || !ST.supports("1.5")) return Promise.resolve();
    var slide = context.presentation.slides.getItem(slideId), shapes = slide.shapes;
    shapes.load("items/id,items/name");
    return context.sync().then(function () {
      var ids = shapes.items.filter(function (x) { return names.indexOf(x.name) >= 0; }).map(function (x) { return x.id; });
      if (ids.length === names.length) { slide.setSelectedShapes(ids); return context.sync(); }
    }).catch(function () {});
  }

  // ---------- Shared by Size, Grid Fit and Snap ----------
  function setFrame(s, f) { s.left = f.left; s.top = f.top; s.width = f.width; s.height = f.height; }
  function sameShape(a, b) { var p = a.width * b.height, q = b.width * a.height; return Math.abs(p - q) <= 0.002 * Math.max(p, q); }

  // Runs after plain resizes have synced: crops pictures whose frame changes shape, or keeps
  // them in proportion when cropping is off, unavailable or declined.
  // plans: [{ shape, frame, keep, anchor }] where keep is the frame in proportion.
  // Resolves { resized, cropped, kept, failed, slideId, text } with text for the end of the message.
  function resize(context, plans) {
    var out = { resized: 0, cropped: 0, kept: 0, failed: false, text: "" }, missed = [], note = "";
    if (!plans.length) return Promise.resolve(out);
    var on = ST.state.cropPictures !== false, can = R.supported();
    if (on && !can) note = " This version of PowerPoint can't crop pictures, so they kept their proportions.";
    plans.forEach(function (p) { p.scales = sameShape(p.shape, p.frame); });
    var swap = on && can && plans.some(function (p) { return !p.scales; });
    // Pictures that move go through the same swap, even the ones that only scale. Moved first,
    // one could land where another was and be cropped in its place.
    var jobs = plans.filter(function (p) { return swap && !(p.scales && p.anchor); });
    // Sizes pictures without a crop, and counts them once PowerPoint has taken the change
    var plain = function (list) {
      list.forEach(function (p) { setFrame(p.shape, p.scales ? p.frame : p.keep); });
      return context.sync().then(function () { list.forEach(function (p) { if (p.scales) out.resized++; else out.kept++; }); });
    };
    return plain(plans.filter(function (p) { return jobs.indexOf(p) < 0; })).then(function () {
      if (!jobs.length) return;
      return ST.confirmSwap("crop pictures").then(function (ok) {
        // Not swapping the slide: keep the pictures in proportion instead
        if (!ok) return plain(jobs);
        return apply(context, jobs).then(function (r) {
          missed = r.missed; out.slideId = r.slideId;
          jobs.forEach(function (p) { if (missed.indexOf(p) < 0) { if (p.scales) out.resized++; else out.cropped++; } });
          // Nothing found means the slide wasn't swapped, so pictures on their way to a cell can still go there
          if (!r.cropped) return plain(missed.filter(function (p) { return !p.anchor; }));
        });
      });
    }).catch(function (e) { out.failed = true; 
      // Plain shapes have moved by now, so "nothing was changed" would be wrong
      note = " " + ST.failText("crop the pictures", e).replace(/nothing was changed/i, function (m) { return (m.charAt(0) === "N" ? "The" : "the") + " pictures weren't changed"; });
    }).then(function () {
      out.text = (out.cropped ? " Cropped " + ST.plural(out.cropped, "picture") + " to fit." : "") +
        (out.kept ? " " + ST.plural(out.kept, "picture") + " kept " + (out.kept === 1 ? "its" : "their") + " proportions." : "") +
        (missed.length ? " Couldn't crop " + missed.map(function (p) { return p.shape.name || "a picture"; }).join(", ") + ". If it's in a group, ungroup it first." : "") + note;
      return out;
    });
  }

  // Moves and sizes shapes on the grid or guides without stretching the pictures among them.
  // move(boxes) sets each box, as ST.edges.wrap gives them. For a picture that is a stand in, so
  // its new frame is known before the slide changes. verb and where make the message. Items need
  // id, name and the ST.edges.props loaded.
  function place(context, items, move, verb, where) {
    return pictureFlags(context, items).then(function (isPic) {
      var held = items.map(function (s, i) {
        if (!isPic[i]) return s;
        var c = { id: s.id, name: s.name, type: s.type, left: s.left, top: s.top, width: s.width, height: s.height, lineFormat: s.lineFormat };
        if (ST.supports("1.10")) c.rotation = s.rotation;
        return c;
      });
      return ST.edges.wrap(context, held, null, { turns: true }).then(function (boxes) {
        move(boxes.slice());
        var plans = [];
        items.forEach(function (s, i) {
          if (!isPic[i]) return;
          var c = held[i], b = boxes[i], frame = { left: c.left, top: c.top, width: c.width, height: c.height };
          // In proportion: as large as fits the new frame, from the top left corner you see
          var k = Math.min(c.width / s.width, c.height / s.height), L = b.left, T = b.top;
          c.width = s.width * k; c.height = s.height * k; b.left = L; b.top = T;
          plans.push({ shape: s, frame: frame, keep: c });
        });
        return context.sync().then(function () { return resize(context, plans); }).then(function (r) {
          var done = items.length - plans.length + r.resized + r.cropped + r.kept;
          ST.toast(((done ? verb + " " + ST.plural(done, "shape") + where + "." : "") + r.text + (r.cropped ? " Crop position in Images moves what shows." : "")).trim(), r.failed);
          return selectNames(context, r.slideId, items.map(function (s) { return s.name; })).then(ST.refreshSelection);
        });
      });
    });
  }

  ST.crop = { cropFor: cropFor, writeZip: R.writeZip, crc32: R.crc32, bytesToB64: R.bytesToB64, canCrop: R.supported, pictureFlags: pictureFlags, apply: apply, resize: resize, place: place, aim: aim, selectNames: selectNames,
              _readCrop: readCrop, _writePicture: writePicture };
})();

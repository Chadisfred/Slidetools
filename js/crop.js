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

  // The picture scaled so all that shows now fits inside the frame, in the middle. Cropping
  // from there keeps as much in view as the frame allows, however far the picture moves.
  function centredIn(pic, frame) {
    var k = Math.min(frame.width / pic.width, frame.height / pic.height), w = pic.width * k, h = pic.height * k;
    return { left: frame.left + (frame.width - w) / 2, top: frame.top + (frame.height - h) / 2, width: w, height: h, crop: pic.crop };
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

  // Resolves to a list of booleans: true where the shape is a picture.
  function pictureFlags(context, items) {
    var ph = items.filter(function (s) { return s.type === "Placeholder"; });
    if (!ph.length || !ST.supports("1.8")) return Promise.resolve(items.map(function (s) { return s.type === "Image"; }));
    ph.forEach(function (s) { s.placeholderFormat.load("containedType"); });
    return context.sync().then(function () {
      return items.map(function (s) { return s.type === "Image" || (s.type === "Placeholder" && s.placeholderFormat.containedType === "Image"); });
    }).catch(function () { return items.map(function (s) { return s.type === "Image"; }); });
  }

  // jobs: [{ shape, frame, anchor }] where frame is the new size in points. With no anchor the
  // picture is centred in its new frame. Resolves { cropped, missed }.
  function apply(context, jobs) {
    var missed = [];
    return R.edit(context, function (doc) {
      // Shape values are already in points
      var pics = jobs.map(function (j) { var s = j.shape; return { left: s.left, top: s.top, width: s.width, height: s.height, name: s.name, id: s.id }; });
      var els = R.matchShapes(doc, pics, ["pic"]), done = 0;
      els.forEach(function (el, i) {
        if (!el) { missed.push(jobs[i].shape.name || "a picture"); return; }
        var p = pics[i]; p.crop = readCrop(el);
        var f = jobs[i].frame, a = jobs[i].anchor;
        writePicture(doc, el, f, a ? cropFor(p, f, a) : cropFor(centredIn(p, f), f, { x: 0.5, y: 0.5 }));
        done++;
      });
      return { count: done };
    }).then(function (r) { return { cropped: r.count, missed: missed }; });
  }

  // ---------- Shared by Size, Grid Fit and Snap ----------
  function setFrame(s, f) { s.left = f.left; s.top = f.top; s.width = f.width; s.height = f.height; }
  function sameShape(a, b) { var p = a.width * b.height, q = b.width * a.height; return Math.abs(p - q) <= 0.002 * Math.max(p, q); }

  // Runs after plain resizes have synced: crops pictures whose frame changes shape, or keeps
  // them in proportion when cropping is off, unavailable or declined.
  // plans: [{ shape, frame, keep, anchor }] where keep is the frame in proportion.
  // Resolves { resized, cropped, kept, failed, text } with text for the end of the message.
  function resize(context, plans) {
    var out = { resized: 0, cropped: 0, kept: 0, failed: false, text: "" }, missed = [], note = "";
    if (!plans.length) return Promise.resolve(out);
    var on = ST.state.cropPictures !== false, can = R.supported(), jobs = [];
    if (on && !can) note = " This version of PowerPoint can't crop pictures, so they kept their proportions.";
    var keep = function (p) { setFrame(p.shape, p.keep); out.kept++; };
    plans.forEach(function (p) {
      if (sameShape(p.shape, p.frame)) { setFrame(p.shape, p.frame); out.resized++; }
      else if (on && can) jobs.push(p);
      else keep(p);
    });
    return context.sync().then(function () {
      if (!jobs.length) return;
      return ST.confirmSwap("crop pictures").then(function (ok) {
        if (ok) return apply(context, jobs).then(function (r) { out.cropped = r.cropped; missed = r.missed; });
        // Not swapping the slide: keep the pictures in proportion instead
        jobs.forEach(keep);
        return context.sync();
      });
    }).catch(function (e) { out.failed = true; note = " " + ST.failText("crop the pictures", e); }).then(function () {
      out.text = (out.cropped ? " Cropped " + ST.plural(out.cropped, "picture") + " to fit." : "") +
        (out.kept ? " " + ST.plural(out.kept, "picture") + " kept " + (out.kept === 1 ? "its" : "their") + " proportions." : "") +
        (missed.length ? " Couldn't find " + missed.join(", ") + " in the slide, so it wasn't cropped." : "") + note;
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
          ST.toast(((done ? verb + " " + ST.plural(done, "shape") + where + "." : "") + r.text).trim(), r.failed);
          ST.refreshSelection();
        });
      });
    });
  }

  ST.crop = { cropFor: cropFor, writeZip: R.writeZip, crc32: R.crc32, bytesToB64: R.bytesToB64, canCrop: R.supported, pictureFlags: pictureFlags, resize: resize, place: place,
              _readCrop: readCrop, _writePicture: writePicture };
})();

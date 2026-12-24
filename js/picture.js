/* Pictures shared by Images and Elements: reading a picture file, making a huge one smaller
   to the Resolution setting, the crop maths that fill a frame, and the mark that lets
   PowerPoint compress a picture on save. */
(function () {
  "use strict";

  var ST = window.ST, R = ST.rebuild, NS_A = R.NS_A, kid = R.kid, kids = R.kids, make = R.make;
  var KEEP = { png: 1, jpeg: 1, gif: 1, bmp: 1 };

  // ---------- Crop maths (pure) ----------
  // Crop (fractions) that fills a w x h frame with an iw x ih picture, placed by f
  function coverCrop(iw, ih, w, h, f) {
    var ia = iw / ih, fa = w / h, c = { l: 0, t: 0, r: 0, b: 0 };
    if (ia > fa) { var x = 1 - fa / ia; c.l = x * f.x; c.r = x - c.l; }
    else { var y = 1 - ia / fa; c.t = y * f.y; c.b = y - c.t; }
    return c;
  }
  // Crop position i, 0 to 8 in reading order, as { x, y } from 0 to 1
  function factors(i) { return { x: (i % 3) / 2, y: Math.floor(i / 3) / 2 }; }
  // Moves an existing crop to position f, keeping how much is cropped each way
  function movedCrop(c, f) {
    var x = c.l + c.r, y = c.t + c.b;
    return { l: x * f.x, r: x * (1 - f.x), t: y * f.y, b: y * (1 - f.y) };
  }
  // The frame that shows the whole picture where a cropped one now sits
  function uncroppedBox(box, c) {
    var vw = 1 - c.l - c.r, vh = 1 - c.t - c.b;
    if (!(vw > 0) || !(vh > 0)) return box;
    var W = box.width / vw, H = box.height / vh;
    return { left: box.left - c.l * W, top: box.top - c.t * H, width: W, height: H };
  }

  // How much to shrink an iw x ih picture so it has at most ppi pixels per inch in the largest
  // frame it fills (boxes in inches). 1 keeps it: no limit, or no more than a quarter over.
  var SLACK = 1.25;
  function capFactor(iw, ih, boxes, ppi) {
    if (!(ppi > 0) || !(iw > 0) || !(ih > 0)) return 1;
    var need = 0;
    boxes.forEach(function (b) { if (b.w > 0 && b.h > 0) need = Math.max(need, ppi * Math.max(b.w / iw, b.h / ih)); });
    return need > 0 && need * SLACK < 1 ? need : 1;
  }

  // ---------- Slide XML ----------
  // Lets PowerPoint compress the picture on save, as it marks pictures it inserts itself
  var DPI_EXT = "{28A0092B-C50C-407E-A947-70E740481C1C}", NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
  function allowCompress(doc, blip) {
    var list = kid(blip, NS_A, "extLst");
    if (list && kids(list, NS_A, "ext").some(function (e) { return e.getAttribute("uri") === DPI_EXT; })) return;
    if (!list) { list = make(doc, NS_A, "extLst"); blip.appendChild(list); }
    var ext = make(doc, NS_A, "ext"); ext.setAttribute("uri", DPI_EXT);
    var d = doc.createElementNS(NS_A14, "a14:useLocalDpi"); d.setAttribute("val", "0");
    ext.appendChild(d); list.appendChild(ext);
  }

  // ---------- Reading pictures ----------
  // True for a JPEG in CMYK print colours (four colour channels in its frame header).
  // Browsers turn CMYK into screen colours without its colour profile, which washes the
  // picture out, while PowerPoint converts it properly, so such a file is never redrawn.
  function isCmyk(bytes) {
    for (var i = 2; i + 9 < bytes.length;) {
      if (bytes[i] !== 0xFF) { i++; continue; }
      var m = bytes[i + 1];
      if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return bytes[i + 9] === 4;
      if (m === 0xFF) { i++; continue; }
      if (m === 0x01 || (m >= 0xD0 && m <= 0xD8)) { i += 2; continue; }
      i += 2 + ((bytes[i + 2] << 8) | bytes[i + 3]);
    }
    return false;
  }
  function imageOf(file) {
    var type = String(file.type || "").toLowerCase(), ext = type.split("/")[1] === "jpg" ? "jpeg" : type.split("/")[1];
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file), img = new Image();
      img.onload = function () { resolve(img); };
      img.onerror = function () { URL.revokeObjectURL(url); reject(new Error("unreadable")); };
      img.src = url;
    }).then(function (img) {
      var size = { w: img.naturalWidth, h: img.naturalHeight };
      URL.revokeObjectURL(img.src);
      if (KEEP[ext]) return file.arrayBuffer().then(function (buf) {
        var bytes = new Uint8Array(buf);
        return { bytes: bytes, ext: ext, w: size.w, h: size.h, file: file, cmyk: ext === "jpeg" && isCmyk(bytes) };
      });
      // PowerPoint may not read other formats, such as WebP, so they become PNG
      var c = document.createElement("canvas"); c.width = size.w; c.height = size.h; c.getContext("2d").drawImage(img, 0, 0);
      return new Promise(function (res) { c.toBlob(res, "image/png"); }).then(function (b) { return b.arrayBuffer(); })
        .then(function (buf) { return { bytes: new Uint8Array(buf), ext: "png", w: size.w, h: size.h, file: file }; });
    });
  }
  // Resolves to the picture, or a smaller copy when it has far more pixels than the frames it
  // fills (boxes in inches) can show at the Resolution setting. Huge photos make PowerPoint slow
  // to move or recolour them. The whole picture is kept, so the crop can still be changed.
  // GIFs are kept, since a smaller copy would lose any animation, and CMYK JPEGs, since a
  // smaller copy would lose their colours (see isCmyk).
  function capped(im, boxes) {
    var ppi = ST.state.imgPpi === "full" ? 0 : (+ST.state.imgPpi || 330);
    var k = capFactor(im.w, im.h, boxes, ppi);
    if (k < 1 && im.cmyk) return Promise.resolve({ bytes: im.bytes, ext: im.ext, w: im.w, h: im.h, file: im.file, cmyk: true, keptCmyk: true });
    if (k >= 1 || im.ext === "gif" || !im.file || typeof createImageBitmap !== "function") return Promise.resolve(im);
    var w = Math.max(1, Math.round(im.w * k)), h = Math.max(1, Math.round(im.h * k)), jpeg = im.ext === "jpeg";
    return createImageBitmap(im.file, { resizeWidth: w, resizeHeight: h, resizeQuality: "high" }).then(function (bmp) {
      var c = document.createElement("canvas"); c.width = w; c.height = h;
      c.getContext("2d").drawImage(bmp, 0, 0, w, h);
      if (bmp.close) bmp.close();
      return new Promise(function (res) { c.toBlob(res, jpeg ? "image/jpeg" : "image/png", jpeg ? 0.92 : undefined); });
    }).then(function (b) { return b.arrayBuffer(); }).then(function (buf) {
      return { bytes: new Uint8Array(buf), ext: jpeg ? "jpeg" : "png", w: w, h: h, file: im.file, shrunk: { w: im.w, h: im.h, ppi: ppi } };
    }).catch(function () { return im; });
  }
  function shrunkText(im) {
    if (im && im.keptCmyk) return " The picture uses CMYK print colours, so it was kept at full size to keep its colours right.";
    return im && im.shrunk ? " The picture was " + im.shrunk.w + " x " + im.shrunk.h + " pixels, so it was made smaller (" + im.w + " x " + im.h + ") to suit " + im.shrunk.ppi + " ppi." : "";
  }

  ST.picture = { imageOf: imageOf, isCmyk: isCmyk, capped: capped, capFactor: capFactor, shrunkText: shrunkText, allowCompress: allowCompress,
                 coverCrop: coverCrop, movedCrop: movedCrop, factors: factors, uncroppedBox: uncroppedBox };
})();

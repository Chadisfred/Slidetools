/* Shared dialogs: share settings as a code, confirm before a slide swap, the
   top bar Repeat button and the recent actions. Everything stays in the panel: the settings code is plain
   text the person copies and pastes themselves. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$;
  var SWAP_KEY = "slideToolsSwapOk", PREFIX = "SLIDETOOLS1.";

  // ---------- Sheet: a small dialog over the panel ----------
  var current = null;
  function closeSheet() { if (current) { current.remove(); current = null; document.removeEventListener("keydown", onKey); } }
  function onKey(e) { if (e.key === "Escape") closeSheet(); }
  ST.sheet = function (title, body) {
    closeSheet();
    var wrap = document.createElement("div");
    wrap.className = "sheet-wrap";
    wrap.innerHTML = '<div class="sheet" role="dialog" aria-modal="true"><div class="sheet-head"><h2></h2><button class="icon-btn sheet-close" title="Close" aria-label="Close">' +
      '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><path d="M4 4l8 8M12 4l-8 8"/></svg></button></div><div class="sheet-body"></div></div>';
    wrap.querySelector("h2").textContent = title;
    wrap.querySelector(".sheet-body").appendChild(body);
    wrap.querySelector(".sheet-close").addEventListener("click", closeSheet);
    wrap.addEventListener("click", function (e) { if (e.target === wrap) closeSheet(); });
    document.body.appendChild(wrap);
    document.addEventListener("keydown", onKey);
    current = wrap;
    var first = wrap.querySelector("textarea, input, button.btn");
    if (first) first.focus();
    return { close: closeSheet, el: wrap };
  };

  // ---------- Confirm before replacing a slide ----------
  function swapOk() { try { return localStorage.getItem(SWAP_KEY) === "1"; } catch (e) { return false; } }
  // Resolves true to go ahead. what: "crop the pictures" or "add the copies".
  ST.confirmSwap = function (what) {
    if (swapOk()) return Promise.resolve(true);
    return new Promise(function (resolve) {
      var body = ST.html(
        '<p class="sheet-text">PowerPoint add-ins can\'t ' + what + ' directly, so Slide Tools replaces this slide with an edited copy. The copy is made in this panel and nothing leaves your computer.</p>' +
        '<ul class="sheet-list"><li>Comments on this slide may not carry over</li><li>Undo takes more than one step</li></ul>' +
        '<label class="sheet-check"><input type="checkbox" id="swapAgain"> Don\'t ask again</label>' +
        '<div class="btn-row"><button class="btn" id="swapCancel">Cancel</button><button class="btn primary" id="swapGo">Continue</button></div>');
      var done = false, s = ST.sheet("Replace this slide?", body);
      var finish = function (ok) {
        if (done) return; done = true;
        if (ok && $("swapAgain").checked) { try { localStorage.setItem(SWAP_KEY, "1"); } catch (e) { /* storage unavailable */ } }
        s.close(); resolve(ok);
      };
      $("swapCancel").addEventListener("click", function () { finish(false); });
      $("swapGo").addEventListener("click", function () { finish(true); });
      // Closing the sheet another way counts as Cancel
      new MutationObserver(function (m, obs) { if (!document.body.contains(s.el)) { obs.disconnect(); finish(false); } }).observe(document.body, { childList: true });
    });
  };
  ST.resetSwapConfirm = function () { try { localStorage.removeItem(SWAP_KEY); } catch (e) { /* storage unavailable */ } };

  // ---------- Repeat and recent actions ----------
  // The last five actions, in the order they were first done. An action done again keeps its
  // place, so a run of steps reads left to right and no button moves under the pointer. A sixth
  // drops the one used longest ago. The label is the identity: a new action with the same label
  // replaces the old one, so labels name what sets two actions apart. Lasts until the panel closes.
  var LIMIT = 5, WAIT_MS = 30000, recent = [], uses = 0, stops = 0, waiting = Promise.resolve();
  function byUse() { return recent.slice().sort(function (a, b) { return b.used - a.used; }); }
  // run may return a promise when it starts work later than its first moment
  ST.setRepeat = function (label, run) {
    var hit = recent.filter(function (r) { return r.label === label; })[0];
    if (!hit) {
      if (recent.length === LIMIT) recent.splice(recent.indexOf(byUse()[LIMIT - 1]), 1);
      hit = { label: label, btn: recentButton(label), queued: 0 };
      hit.btn.addEventListener("click", function () { inTurn(hit); });
      recent.push(hit);
    }
    hit.run = run; hit.used = ++uses;
    var b = $("repeatBtn");
    b.disabled = false; b.title = "Repeat: " + label; b.setAttribute("aria-label", "Repeat " + label);
    renderRecent();
  };
  ST.runRepeat = function () { inTurn(null); };
  // Steps clicked quickly run one after another, so each one reads the shapes as the last left
  // them. A step that ends in a red message stops the ones waiting, so the message stays in view.
  // shortcut: a waiting step acts on whatever is selected when its turn comes, check the slide first if changing slides early causes trouble
  function inTurn(step) { // null: the action used last
    var stop = stops;
    if (step) { step.queued++; markQueued(step); }
    waiting = waiting.then(function () {
      var r = step || byUse()[0];
      return r && stop === stops ? runStep(r) : null;
    }).then(function () { if (step) { step.queued--; markQueued(step); } });
  }
  function runStep(r) {
    var was = ST.run, jobs = [], toast = $("toast");
    ST.setRepeat(r.label, r.run); // most tools only record a click on their own button
    clearTimeout(ST.toast.timer); toast.className = "toast"; // so a red message below is from this step
    ST.run = function (task) { var job = was(task); jobs.push(job); return job; };
    try { jobs.push(r.run()); } catch (e) { ST.toast(ST.errorText(e), true); } finally { ST.run = was; }
    // PowerPoint may never answer, and that must not hold up every later step
    return Promise.race([Promise.all(jobs), new Promise(function (done) { setTimeout(done, WAIT_MS, true); })]).then(function (late) {
      // Late: a question may still be open, and later steps must not run behind it
      if (late === true || toast.classList.contains("bad")) stops++;
    });
  }
  function recentButton(label) {
    var b = document.createElement("button");
    b.className = "mini-chip"; b.textContent = label; b.title = "Repeat: " + label;
    return b;
  }
  function markQueued(r) { r.btn.setAttribute("aria-busy", String(r.queued > 0)); }
  // Shown from the second action, since the Repeat button already covers one
  function renderRecent() {
    var row = $("recentRow");
    $("recentActions").hidden = recent.length < 2;
    recent.forEach(function (r, i) {
      if (row.children[i] !== r.btn) row.insertBefore(r.btn, row.children[i] || null);
      r.btn.classList.toggle("on", r.used === uses);
      if (r.used === uses) r.btn.setAttribute("aria-current", "step"); else r.btn.removeAttribute("aria-current");
    });
    while (row.children.length > recent.length) row.lastElementChild.remove();
  }
  // Clear drops the steps still waiting, and keeps the last action for the Repeat button
  $("recentClear").addEventListener("click", function () { stops++; recent = byUse().slice(0, 1); renderRecent(); $("repeatBtn").focus(); });
  // Messages, the page's end and sticky tool footers stay clear of the bar
  new ResizeObserver(function () { document.documentElement.style.setProperty("--dock", $("recentActions").offsetHeight + "px"); }).observe($("recentActions"));

  // ---------- Settings code ----------
  var clone = ST.deepCopy;
  function key(name) { return String(name || "").trim().toLowerCase(); }

  // The parts a settings code can carry. Each list registers itself, so a new saved list is
  // shareable without changes here. A part:
  //   id, label   key in the code (never change it) and the name shown
  //   order       import order: a part whose items point at another part's ids comes after it
  //   ensure()    resolves once the list is read; list() the items; put(list) saves a new list
  //   out(item)   what goes in the code for one item
  //   make(item, id, ctx)    a new item from the code, with its new id (ctx.idMap is shared)
  //   update(have, item, ctx) changes an item with the same name, or leave out to skip matches
  //   nextId(list)  optional: the id for a new item in list, 0 when full (ST.library gives one)
  //   same(a, b)  optional: when two items match (default: the same name, any case)
  var registered = [];
  ST.shareable = function (part) {
    registered = registered.filter(function (p) { return p.id !== part.id; }).concat([part]);
    registered.sort(function (a, b) { return (a.order || 0) - (b.order || 0); });
  };
  // An update for parts whose items are plain settings: every field but the id is copied over
  ST.shareable.copyFields = function (have, item) {
    Object.keys(item).forEach(function (k) { if (k !== "id") have[k] = ST.deepCopy(item[k]); });
  };
  function parts() {
    return registered.map(function (p) {
      return { id: p.id, label: p.label, get: function () { return p.list().map(p.out); }, part: p };
    });
  }
  function encode(data) {
    var bytes = new TextEncoder().encode(JSON.stringify(data)), s = "";
    for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return PREFIX + btoa(s);
  }
  function decode(text) {
    var t = String(text || "").replace(/\s+/g, "");
    var at = t.indexOf(PREFIX);
    if (at < 0) return null;
    try {
      var data = JSON.parse(new TextDecoder().decode(ST.zip.b64ToBytes(t.slice(at + PREFIX.length))));
      return data && data.v === 1 ? data : null;
    } catch (e) { return null; }
  }
  ST.settingsCode = function (which) {
    var data = { v: 1 };
    parts().forEach(function (p) { if (!which || which.indexOf(p.id) >= 0) data[p.id] = p.get(); });
    return encode(data);
  };

  // Merges or replaces each chosen part, in order. Resolves a summary per part. Replace works
  // like merge, so an item with the same name keeps its id (shapes and text link by id), then
  // drops the items the code doesn't have.
  function importData(data, which, replace) {
    return ensureAll().then(function () { return importNow(data, which, replace); });
  }
  function importNow(data, which, replace) {
    var summary = [], ctx = { idMap: {}, stamp: Date.now() }, jobs = [];
    registered.forEach(function (p) {
      if (which.indexOf(p.id) < 0 || !data[p.id]) return;
      var same = p.same || function (a, b) { return key(a.name) === key(b.name); };
      var list = p.list().map(clone), added = 0, updated = 0, full = 0;
      // Replace drops the old items first, so they don't hold ids the new ones need
      if (replace) list = list.filter(function (x) { return data[p.id].some(function (item) { return same(x, item); }); });
      data[p.id].forEach(function (item) {
        var hit = list.filter(function (x) { return same(x, item); })[0];
        if (hit) {
          if (p.update) { p.update(hit, item, ctx); updated++; }
          else if (replace) { list[list.indexOf(hit)] = p.make(item, hit.id, ctx); updated++; }
          return;
        }
        var id = p.nextId ? p.nextId(list) : 1; // parts without nextId make their own ids
        if (!id) { full++; return; }
        list.push(p.make(item, id, ctx)); added++;
      });
      jobs.push(p.put(list)); summary.push([p.label, { added: added, updated: updated, full: full }]);
    });
    return Promise.all(jobs).then(function () { return summary; });
  }

  function partRows(prefix, counts) {
    return '<div class="sheet-checks">' + counts.map(function (c) {
      return '<label class="sheet-check"><input type="checkbox" id="' + prefix + c.id + '"' + (c.n ? " checked" : " disabled") + '> ' + c.label + ' <span class="muted">' + c.n + '</span></label>';
    }).join("") + '</div>';
  }
  function checked(prefix, counts) { return counts.filter(function (c) { var b = $(prefix + c.id); return b && b.checked; }).map(function (c) { return c.id; }); }

  // Saved lists are read from the presentation on first use, so read them all first.
  function ensureAll() {
    return Promise.all(registered.map(function (p) { return p.ensure ? p.ensure() : null; }));
  }
  ST.openShare = function () { ensureAll().then(showShare); };
  function showShare() {
    var counts = parts().map(function (p) { return { id: p.id, label: p.label, n: p.get().length }; });
    var body = ST.html(
      '<div class="seg seg2" id="shareTabs"><button data-v="export" class="on">Export</button><button data-v="import">Import</button></div>' +
      '<div id="shareExport" class="sheet-pane">' +
        '<p class="sheet-text">Copy a settings code and send it to someone. They choose Import and paste it. Styles, colours and animation presets come from this presentation, and Layout presets from this computer.</p>' +
        partRows("shx_", counts) +
        '<textarea id="shareCode" class="sheet-code" readonly rows="4" aria-label="Settings code"></textarea>' +
        '<button class="btn primary" id="shareCopy">Copy code</button>' +
      '</div>' +
      '<div id="shareImport" class="sheet-pane" hidden>' +
        '<p class="sheet-text">Paste a settings code. Styles, colours and animation presets are added to this presentation, and Layout presets to this computer.</p>' +
        '<textarea id="shareIn" class="sheet-code" rows="4" placeholder="SLIDETOOLS1." aria-label="Paste a settings code"></textarea>' +
        '<div id="shareFound"></div>' +
      '</div>');
    var sheet = ST.sheet("Share settings", body);
    var refresh = function () { $("shareCode").value = ST.settingsCode(checked("shx_", counts)); };
    counts.forEach(function (c) { var b = $("shx_" + c.id); if (b) b.addEventListener("change", refresh); });
    refresh();
    Array.prototype.forEach.call($("shareTabs").children, function (b) {
      b.addEventListener("click", function () {
        Array.prototype.forEach.call($("shareTabs").children, function (x) { x.classList.toggle("on", x === b); });
        $("shareExport").hidden = b.getAttribute("data-v") !== "export";
        $("shareImport").hidden = b.getAttribute("data-v") !== "import";
      });
    });
    $("shareCopy").addEventListener("click", function () {
      var text = $("shareCode").value, done = function () { ST.toast("Settings code copied. Paste it into an email or message."); };
      var fallback = function () { var t = $("shareCode"); t.focus(); t.select(); try { document.execCommand("copy"); done(); } catch (e) { ST.toast("Select the code and press Ctrl+C to copy it.", true); } };
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, fallback); else fallback();
    });
    $("shareIn").addEventListener("input", function () {
      var data = decode($("shareIn").value), box = $("shareFound");
      box.innerHTML = "";
      if (!$("shareIn").value.trim()) return;
      if (!data) { box.appendChild(ST.html('<p class="calc bad">That isn\'t a Slide Tools settings code. Check it was copied in full.</p>')); return; }
      var found = parts().map(function (p) { return { id: p.id, label: p.label, n: (data[p.id] || []).length }; });
      box.appendChild(ST.html(
        '<div class="sheet-checks"><div class="group-label">In this code</div></div>' + partRows("shi_", found) +
        '<div class="seg seg2" id="shareMode"><button data-v="merge" class="on" title="Add new items and update ones with the same name">Merge</button><button data-v="replace" title="Replace your lists with the ones in the code">Replace</button></div>' +
        '<p class="sheet-text" id="shareModeNote">Adds new items and updates ones with the same name. Nothing else is removed.</p>' +
        '<button class="btn primary" id="shareGo">Import</button>'));
      var mode = "merge";
      Array.prototype.forEach.call($("shareMode").children, function (b) {
        b.addEventListener("click", function () {
          mode = b.getAttribute("data-v");
          Array.prototype.forEach.call($("shareMode").children, function (x) { x.classList.toggle("on", x === b); });
          $("shareModeNote").textContent = mode === "merge" ? "Adds new items and updates ones with the same name. Nothing else is removed." : "Replaces each chosen list with the one in the code. Items not in the code are removed.";
        });
      });
      $("shareGo").addEventListener("click", function () {
        var which = checked("shi_", found);
        if (!which.length) { ST.toast("Choose at least one part to import.", true); return; }
        $("shareGo").disabled = true;
        importData(data, which, mode === "replace").then(function (summary) {
          sheet.close();
          ST.toast("Imported " + summary.map(function (s) { var r = s[1]; return s[0].toLowerCase() + " (" + r.added + " new" + (r.updated ? ", " + r.updated + " updated" : "") + (r.full ? ", " + r.full + " left out, the list is full" : "") + ")"; }).join(", ") + ".", summary.some(function (s) { return s[1].full; }));
        }, function (e) { $("shareGo").disabled = false; ST.toast("Couldn't import: " + ST.reason(e), true); });
      });
    });
  }


  ST._share = { encode: encode, decode: decode, importData: importData, parts: parts };
})();

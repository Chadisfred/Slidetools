/* Update all, shared by Text styles and Shape styles: scan every slide, sort what was found
   into linked items and lookalikes for each style, show the review, and write the chosen
   ones in batches. Each tool says how to scan, classify and write its own items. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$;

  // o:
  //   lib        the tool's ST.library, and list() the tool's styles
  //   props      the item field copied into applied once the slides match ("font" or "props")
  //   action     for ST.require, such as "update styles"
  //   empty      message when there are no styles yet
  //   scan(context)            resolves { items, slideCount }
  //   skip(item)               optional: true leaves an item out of the review
  //   classify(item)           { kind: "linked", "lookalike" or "none", style }
  //   write(context, job, run) queues the writes for one job { item, style, mode }; mode is
  //                            "linked", or a lookalike choice other than the first ("leave")
  //   finish(context, run)     optional: after the last batch, resolves once synced
  //   batch      jobs per round trip
  //   choices    [[value, label]] for lookalikes, the first leaving them alone
  //   slideOf(item)            the item's slide index; label(item) its short description
  //   show(item)               selects the item on its slide
  //   words      { linked, item, show, done(n), none, stopped }: the wording for this tool
  //   ids        { cancel, go } for the review's buttons
  //   render()   redraws the tool; while active() it shows render(el) in place of the list
  //   updated()  optional: after a successful update
  ST.review = function (o) {
    var review = null, busy = false, clone = ST.deepCopy;

    function markApplied() { o.list().forEach(function (s) { s.applied = clone(s[o.props]); }); }

    function start() {
      if (!ST.needOffice()) return;
      if (!ST.require("1.5", o.action)) return;
      if (!o.list().length) { ST.toast(o.empty, true); return; }
      if (busy) return;
      busy = true; review = { scanning: true }; o.render();
      PowerPoint.run(function (context) { return o.scan(context); }).then(function (result) {
        var groups = {};
        o.list().forEach(function (s) { groups[s.id] = { style: s, linked: [], look: [], choice: "leave" }; });
        result.items.forEach(function (item) {
          if (o.skip && o.skip(item)) return;
          var c = o.classify(item);
          if (c.kind === "linked") groups[c.style.id].linked.push(item);
          else if (c.kind === "lookalike") { item.choice = null; groups[c.style.id].look.push(item); }
        });
        var list = o.list().map(function (s) { return groups[s.id]; }).filter(function (g) { return (g.linked.length && o.lib.pending(g.style)) || g.look.length; });
        busy = false;
        if (!list.length) {
          review = null;
          markApplied();
          o.lib.save();
          ST.toast("Everything is up to date. No lookalikes found on " + ST.plural(result.slideCount, "slide") + ".");
          return;
        }
        review = { groups: list, slideCount: result.slideCount };
        o.render();
      }).catch(function (e) {
        busy = false; review = null; o.render();
        ST.toast("Couldn't scan the slides: " + ST.reason(e), true);
      });
    }

    function confirm() {
      if (!review || !review.groups || busy) return;
      busy = true;
      var jobs = [];
      review.groups.forEach(function (g) {
        if (o.lib.pending(g.style)) g.linked.forEach(function (item) { jobs.push({ item: item, style: g.style, mode: "linked" }); });
        g.look.forEach(function (item) { var c = item.choice || g.choice; if (c !== "leave") jobs.push({ item: item, style: g.style, mode: c }); });
      });
      PowerPoint.run(function (context) {
        var i = 0, run = {};
        function next() {
          if (i >= jobs.length) return o.finish ? o.finish(context, run) : Promise.resolve();
          jobs.slice(i, i + o.batch).forEach(function (j) { o.write(context, j, run); });
          i += o.batch;
          return context.sync().then(next);
        }
        return next();
      }).then(function () {
        markApplied();
        busy = false; review = null;
        return o.lib.save().then(function () {
          ST.toast(jobs.length ? o.words.done(jobs.length) : o.words.none);
          if (o.updated) o.updated();
        });
      }).catch(function (e) {
        busy = false;
        ST.toast("Update stopped: " + ST.reason(e) + ". " + o.words.stopped + ", use Undo if needed.", true);
        o.render();
      });
    }

    function options() { return o.choices.map(function (c) { return '<option value="' + c[0] + '">' + c[1] + "</option>"; }).join(""); }
    function render(el) {
      el.hidden = false;
      if (review.scanning) { el.innerHTML = '<div class="muted-note">Checking every slide. Masters and layouts are left alone.</div>'; return; }
      el.innerHTML = '<div class="group-label">Update all, ' + ST.plural(review.slideCount, "slide") + " checked</div>";
      review.groups.forEach(function (g) {
        var box = document.createElement("div");
        box.className = "review-group";
        var slides = {};
        g.linked.forEach(function (item) { slides[o.slideOf(item)] = 1; });
        var html = '<div class="review-title"></div>';
        if (g.linked.length) html += '<div class="review-line">' + (o.lib.pending(g.style)
          ? ST.plural(g.linked.length, o.words.linked) + " on " + ST.plural(Object.keys(slides).length, "slide") + " will update. Local changes are kept."
          : ST.plural(g.linked.length, o.words.linked) + ", nothing to change.") + "</div>";
        if (g.look.length) html += '<div class="review-line">' + ST.plural(g.look.length, o.words.item) + (g.look.length === 1 ? " looks like this style but isn't linked." : " look like this style but aren't linked.") + "</div>" +
          '<label class="field">For those<select class="look-choice">' + options() + "</select></label>" +
          '<button class="link-btn review-toggle">Review each one</button><div class="review-items" hidden></div>';
        box.innerHTML = html;
        box.querySelector(".review-title").textContent = g.style.name;
        var pick = box.querySelector(".look-choice");
        if (pick) {
          pick.value = g.choice;
          pick.addEventListener("change", function () { g.choice = pick.value; });
          var items = box.querySelector(".review-items");
          box.querySelector(".review-toggle").addEventListener("click", function () {
            items.hidden = !items.hidden;
            if (!items.hidden && !items.children.length) renderItems(items, g);
          });
        }
        el.appendChild(box);
      });
      var actions = document.createElement("div");
      actions.className = "btn-row";
      actions.innerHTML = '<button class="btn" id="' + o.ids.cancel + '">Cancel</button><button class="btn primary" id="' + o.ids.go + '">Update</button>';
      el.appendChild(actions);
      $(o.ids.cancel).addEventListener("click", function () { review = null; o.render(); });
      $(o.ids.go).addEventListener("click", confirm);
    }
    function renderItems(el, g) {
      g.look.forEach(function (item) {
        var row = document.createElement("div");
        row.className = "review-item";
        row.innerHTML = '<button class="link-btn item-show"></button><select class="item-choice"><option value="">Same as above</option>' + options() + "</select>";
        var show = row.querySelector(".item-show");
        show.textContent = "Slide " + (o.slideOf(item) + 1) + ": " + o.label(item);
        show.title = o.words.show;
        show.addEventListener("click", function () { o.show(item); });
        var c = row.querySelector(".item-choice");
        c.value = item.choice || "";
        c.addEventListener("change", function () { item.choice = c.value || null; });
        el.appendChild(row);
      });
    }

    return { start: start, confirm: confirm, render: render, active: function () { return !!review; } };
  };
})();

/* Task pane: reads the selected emails, shows guesses and applies the ones you tick. */
(function () {
  "use strict";
  var $ = function (id) { return document.getElementById(id); };
  var model, key, results = [], stopped = false, resetArmed = false;
  var BUTTONS = ["learn", "guess", "apply", "check", "reset"];

  function say(text, bad) { $("status").textContent = text; $("status").className = bad ? "bad" : ""; }
  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }
  // Wraps an Office call in a promise, with a timeout so one stuck email cannot hang the pane.
  function call(target, method) {
    var args = Array.prototype.slice.call(arguments, 2);
    return new Promise(function (resolve, reject) {
      var t = setTimeout(function () { reject(new Error("Outlook did not respond")); }, 20000);
      target[method].apply(target, args.concat(function (r) {
        clearTimeout(t);
        if (r.status === Office.AsyncResultStatus.Failed) reject(new Error(r.error.message)); else resolve(r.value);
      }));
    });
  }
  async function busy(work) {
    stopped = false;
    BUTTONS.forEach(function (b) { $(b).disabled = true; });
    document.querySelectorAll("#proposals button").forEach(function (b) { b.disabled = true; });
    try { await work(); } catch (e) { say(e.message, true); }
    $("stop").hidden = true;
    BUTTONS.forEach(function (b) { $(b).disabled = false; });
    document.querySelectorAll("#proposals button").forEach(function (b) { b.disabled = false; });
  }

  function save() {
    try { localStorage.setItem(key, JSON.stringify(model.examples)); return true; } catch (e) { return false; }
  }
  function load() {
    try { return JSON.parse(localStorage.getItem(key)) || []; } catch (e) { return []; }
  }

  async function selection() {
    var items = await call(Office.context.mailbox, "getSelectedItemsAsync");
    items = (items || []).filter(function (i) { return i.itemMode !== "Compose"; });
    if (!items.length) throw new Error("Select at least one email first.");
    return items;
  }
  // Outlook allows only one loaded email at a time, so these run in sequence.
  async function withItem(id, work) {
    var item = await call(Office.context.mailbox, "loadItemByIdAsync", id);
    try { return await work(item); } finally { await call(item, "unloadAsync"); }
  }
  async function each(items, verb, work) {
    var failed = 0, done = 0;
    $("stop").hidden = items.length < 2;
    for (var i = 0; i < items.length && !stopped; i++) {
      say(verb + " " + (i + 1) + " of " + items.length + "...");
      try { await work(items[i]); done++; } catch (e) { failed++; }
    }
    return { done: done, failed: failed };
  }
  async function readMail(item, id) {
    var cats = (await call(item.categories, "getAsync")) || [];
    return {
      item: item, id: item.internetMessageId || id, itemId: id, subject: item.subject || "",
      from: item.from ? item.from.emailAddress : "", categories: cats.map(function (c) { return c.displayName; })
    };
  }
  async function readAll(items, verb, needsCategory) {
    var mails = [];
    var r = await each(items, verb, function (sel) {
      return withItem(sel.itemId, async function (item) {
        var m = await readMail(item, sel.itemId);
        if (!needsCategory || m.categories.length) m.body = await call(item.body, "getAsync", Office.CoercionType.Text);
        delete m.item;
        mails.push(m);
      });
    });
    return { mails: mails, failed: r.failed };
  }
  function failNote(n) { return n ? " " + n + " could not be read or changed." : ""; }

  function showModel() {
    $("counts").replaceChildren.apply($("counts"), model.summary().map(function (c) {
      var li = el("li");
      li.append(el("span", "", c.name), el("span", "", c.ready ? c.n + " learned" : c.n + " of " + Guesser.MIN_EXAMPLES + " needed"));
      return li;
    }));
  }
  function ready() { return model.summary().filter(function (c) { return c.ready; }).length && model.cats.size > 1; }

  async function learn() {
    var r = await readAll(await selection(), "Learning from", true);
    var useful = r.mails.filter(function (m) { return m.categories.length; });
    var n = model.learn(useful), stored = save();
    showModel();
    $("accuracy").textContent = "";
    say("Learned " + n.added + " new and refreshed " + n.updated + ". Skipped " + (r.mails.length - useful.length) +
      " with no category." + failNote(r.failed) + (stored ? "" : " Browser storage is full, so this will be lost when you close the pane."), !stored);
  }

  async function guess() {
    if (!ready()) throw new Error("Learn from at least two categories first, with three or more emails in one of them.");
    $("results").replaceChildren(); $("proposals").replaceChildren(); $("apply").hidden = true;
    var master = new Set(((await call(Office.context.mailbox.masterCategories, "getAsync")) || []).map(function (c) { return c.displayName; }));
    var r = await readAll(await selection(), "Reading", false);
    results = []; var unmatched = [];
    r.mails.forEach(function (m) {
      var g = model.guess(m).filter(function (x) { return master.has(x.category) && m.categories.indexOf(x.category) < 0; });
      if (!g.length && !m.categories.length) unmatched.push(m);
      var li = el("li", "mail");
      li.append(el("div", "subj", m.subject || "(no subject)"), el("div", "why", m.from));
      if (m.categories.length) li.append(el("div", "why", "Already: " + m.categories.join(", ")));
      if (!g.length) li.append(el("div", "why", m.categories.length ? "Nothing to add." : "No confident match."));
      g.forEach(function (x) {
        var label = el("label"), box = el("input");
        box.type = "checkbox"; box.checked = x.likely;
        label.append(box, " " + x.category + (x.likely ? " (likely)" : " (possible)"));
        li.append(label);
        if (x.why.length) li.append(el("div", "why", "Because of: " + x.why.join(", ")));
        results.push({ itemId: m.itemId, category: x.category, box: box });
      });
      $("results").append(li);
    });
    $("apply").hidden = !results.length;
    showProposals(unmatched);
    say("Checked " + r.mails.length + "." + failNote(r.failed));
  }

  function showProposals(unmatched) {
    var own = Guesser.domainOf(Office.context.mailbox.userProfile.emailAddress);
    Guesser.proposeNew(unmatched, own).forEach(function (p) {
      var box = el("div", "mail"), input = el("input"), go = el("button", "", "Create and apply");
      input.type = "text"; input.value = p.name; input.setAttribute("aria-label", "New category name");
      box.append(el("div", "subj", "Possible new category"),
        el("div", "why", p.ids.length + " unmatched emails share \"" + p.name + "\". Rename it if you wish."), input, go);
      go.onclick = function () {
        busy(async function () {
          var name = input.value.trim();
          if (!name) throw new Error("Give the category a name first.");
          var list = (await call(Office.context.mailbox.masterCategories, "getAsync")) || [];
          var match = list.find(function (c) { return c.displayName.toLowerCase() === name.toLowerCase(); });
          if (match) name = match.displayName;
          else await call(Office.context.mailbox.masterCategories, "addAsync", [{ displayName: name, color: "Preset" + (list.length % 25) }]);
          var ids = new Set(p.ids);
          var targets = unmatched.filter(function (m) { return ids.has(m.id); });
          var r = await each(targets, "Applying to", function (m) { return addTo(m.itemId, [name]); });
          if (!r.failed && !stopped) box.remove();
          say("Applied \"" + name + "\" to " + r.done + "." + failNote(r.failed));
        });
      };
      $("proposals").append(box);
    });
  }

  function addTo(itemId, names) {
    return withItem(itemId, function (item) { return call(item.categories, "addAsync", names); });
  }
  async function apply() {
    var byMail = new Map();
    results.filter(function (r) { return r.box.checked && !r.box.disabled; }).forEach(function (r) {
      if (!byMail.has(r.itemId)) byMail.set(r.itemId, []);
      byMail.get(r.itemId).push(r);
    });
    if (!byMail.size) throw new Error("Tick at least one category first.");
    var r = await each(Array.from(byMail), "Applying to", async function (entry) {
      await addTo(entry[0], entry[1].map(function (x) { return x.category; }));
      entry[1].forEach(function (x) { x.box.disabled = true; });
    });
    say("Categorised " + r.done + "." + failNote(r.failed));
  }

  async function check() {
    var a = model.accuracy();
    if (a.tested < 10) throw new Error("Learn from more emails first. At least 10 are needed for a useful check.");
    $("accuracy").textContent = "Tested on " + a.tested + " learned emails, each hidden in turn: made a likely suggestion for " +
      a.suggested + ", and " + a.right + " of those were correct" + (a.suggested ? " (" + Math.round(100 * a.right / a.suggested) + "%)." : ".");
    say("Accuracy checked.");
  }
  async function reset() {
    if (!resetArmed) {
      resetArmed = true; $("reset").textContent = "Press again to confirm";
      setTimeout(function () { resetArmed = false; $("reset").textContent = "Forget everything"; }, 5000);
      return;
    }
    localStorage.removeItem(key); model = new Guesser.Model([]); results = [];
    $("results").replaceChildren(); $("proposals").replaceChildren(); $("apply").hidden = true; $("accuracy").textContent = "";
    showModel(); say("Forgotten. Categories on your emails are unchanged.");
  }

  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Outlook) { say("Open this page from inside Outlook.", true); return; }
    if (!Office.context.requirements.isSetSupported("Mailbox", "1.15")) {
      say("This version of Outlook is too old for the add-in. Try Outlook on the web.", true); return;
    }
    key = (Office.context.partitionKey || "") + "category-guesser:" + Office.context.mailbox.userProfile.emailAddress;
    model = new Guesser.Model(load());
    $("stop").onclick = function () { stopped = true; };
    $("learn").onclick = function () { busy(learn); };
    $("guess").onclick = function () { busy(guess); };
    $("apply").onclick = function () { busy(apply); };
    $("check").onclick = function () { busy(check); };
    $("reset").onclick = function () { busy(reset); };
    BUTTONS.forEach(function (b) { $(b).disabled = false; });
    showModel(); say(model.examples.length ? "Ready. " + model.examples.length + " emails learned." : "Ready. Start with step 1.");
  });
})();

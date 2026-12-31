/* Category guessing engine. Runs entirely in the browser and makes no network calls. */
(function (root) {
  "use strict";
  var MIN_EXAMPLES = 3;      // emails needed before a category can be suggested
  var LIKELY = 0.85, POSSIBLE = 0.6;
  var MAX_EXAMPLES = 2000, TOP_FEATURES = 12, MAX_BODY_TOKENS = 80;
  var WEIGHT = { f: 1.6, d: 1, s: 1.3, p: 1.3, b: 0.6 };
  var STOP = new Set(("the and for you your with that this from have has are was were will would can could should not but our " +
    "all any out about been they them their there here what when which who how its into more than then also just please thanks " +
    "thank regards kind best dear hello hope well know let may one two new get see use fwd external email message sent subject " +
    "http https www com mailto").split(" "));

  function words(text) {
    return (String(text || "").toLowerCase().match(/\p{L}[\p{L}\p{N}]{2,}/gu) || [])
      .filter(function (w) { return !STOP.has(w) && w.length < 30; });
  }
  function newestText(body) {
    var t = String(body || "").split(/\r?\n/).filter(function (l) { return !/^\s*>/.test(l); }).join("\n");
    var cut = t.search(/\n\s*(From|Sent):\s/i);
    return (cut > 40 ? t.slice(0, cut) : t).slice(0, 1500);
  }
  function domainOf(address) { return (String(address || "").toLowerCase().split("@")[1] || ""); }

  function features(mail) {
    var out = new Set(), from = String(mail.from || "").toLowerCase(), s = words(mail.subject);
    if (from) out.add("f:" + from);
    if (domainOf(from)) out.add("d:" + domainOf(from));
    s.forEach(function (w, i) { out.add("s:" + w); if (i) out.add("p:" + s[i - 1] + " " + w); });
    Array.from(new Set(words(newestText(mail.body)))).slice(0, MAX_BODY_TOKENS)
      .forEach(function (w) { out.add("b:" + w); });
    return Array.from(out);
  }

  function Model(examples) { this.examples = examples || []; this.build(); }

  Model.prototype.build = function () {
    var total = new Map(), cats = new Map();
    this.examples.forEach(function (e) {
      e.x.forEach(function (t) { total.set(t, (total.get(t) || 0) + 1); });
      e.c.forEach(function (c) {
        if (!cats.has(c)) cats.set(c, { n: 0, k: new Map() });
        var m = cats.get(c); m.n++;
        e.x.forEach(function (t) { m.k.set(t, (m.k.get(t) || 0) + 1); });
      });
    });
    this.total = total; this.cats = cats;
  };

  // Learning the same email twice replaces the earlier copy.
  Model.prototype.learn = function (mails) {
    var byId = new Map(this.examples.map(function (e) { return [e.i, e]; }));
    var added = 0, updated = 0;
    mails.forEach(function (m) {
      if (!m.categories || !m.categories.length) return;
      if (byId.has(m.id)) { updated++; byId.delete(m.id); } else added++;
      byId.set(m.id, { i: m.id, c: m.categories.slice(), x: features(m) });
    });
    this.examples = Array.from(byId.values()).slice(-MAX_EXAMPLES);
    this.build();
    return { added: added, updated: updated };
  };

  // `skip` leaves one learned example out, so accuracy is measured on unseen mail.
  Model.prototype.score = function (feats, skip) {
    var self = this, N = this.examples.length - (skip ? 1 : 0), out = [];
    this.cats.forEach(function (m, name) {
      var inCat = skip && skip.c.indexOf(name) >= 0 ? 1 : 0;
      var pos = m.n - inCat, neg = N - pos;
      if (pos < MIN_EXAMPLES || neg < 1) return;
      var ev = [];
      feats.forEach(function (t) {
        var all = (self.total.get(t) || 0) - (skip ? 1 : 0);
        if (all < 1 || (t[0] === "b" && all < 2)) return;
        var k = (m.k.get(t) || 0) - inCat;
        var llr = Math.log(((k + 0.5) / (pos + 1)) / ((all - k + 0.5) / (neg + 1)));
        ev.push({ t: t, v: llr * WEIGHT[t[0]] });
      });
      ev.sort(function (a, b) { return Math.abs(b.v) - Math.abs(a.v); });
      ev = ev.slice(0, TOP_FEATURES);
      var sum = ev.reduce(function (a, e) { return a + e.v; }, 0) + 0.5 * Math.log((pos + 1) / (neg + 1));
      out.push({
        category: name, p: 1 / (1 + Math.exp(-sum / 2)),
        why: ev.filter(function (e) { return e.v > 0.5; }).slice(0, 3).map(function (e) { return e.t.slice(2); })
      });
    });
    return out.sort(function (a, b) { return b.p - a.p; });
  };
  Model.prototype.guess = function (mail) {
    return this.score(features(mail)).filter(function (g) { return g.p >= POSSIBLE; }).slice(0, 3)
      .map(function (g) { g.likely = g.p >= LIKELY; return g; });
  };
  Model.prototype.accuracy = function () {
    var self = this, tested = 0, suggested = 0, right = 0;
    this.examples.forEach(function (e) {
      // Only test emails whose category would still be known without them.
      if (!e.c.some(function (c) { return self.cats.get(c).n > MIN_EXAMPLES; })) return;
      tested++;
      var best = self.score(e.x, e)[0];
      if (best && best.p >= LIKELY) { suggested++; if (e.c.indexOf(best.category) >= 0) right++; }
    });
    return { tested: tested, suggested: suggested, right: right };
  };
  Model.prototype.summary = function () {
    return Array.from(this.cats, function (e) { return { name: e[0], n: e[1].n, ready: e[1].n >= MIN_EXAMPLES }; })
      .sort(function (a, b) { return b.n - a.n; });
  };

  // Emails with no good match that share a sender's organisation or a subject phrase.
  var PUBLIC = /^(gmail|outlook|hotmail|live|yahoo|icloud|googlemail)\./;
  function proposeNew(mails, ownDomain) {
    var groups = new Map();
    function add(key, label, m) {
      if (!groups.has(key)) groups.set(key, { label: label, ids: new Set() });
      groups.get(key).ids.add(m.id);
    }
    mails.forEach(function (m) {
      var d = domainOf(m.from), s = words(m.subject);
      if (d && d !== ownDomain && !PUBLIC.test(d)) add("d" + d, d, m);
      s.forEach(function (w, i) {
        if (w.length > 3) add("s" + w, w, m);
        if (i) add("p" + s[i - 1] + " " + w, s[i - 1] + " " + w, m);
      });
    });
    var used = new Set(), out = [];
    Array.from(groups.values()).filter(function (g) { return g.ids.size >= 3; })
      .sort(function (a, b) { return b.ids.size - a.ids.size || b.label.length - a.label.length; })
      .forEach(function (g) {
        var fresh = Array.from(g.ids).filter(function (i) { return !used.has(i); });
        if (fresh.length < 3 || out.length >= 3) return;
        fresh.forEach(function (i) { used.add(i); });
        out.push({ name: g.label.charAt(0).toUpperCase() + g.label.slice(1), ids: fresh });
      });
    return out;
  }
  var api = { Model: Model, features: features, proposeNew: proposeNew, domainOf: domainOf, MIN_EXAMPLES: MIN_EXAMPLES };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.Guesser = api;
})(typeof self !== "undefined" ? self : this);

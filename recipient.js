// Core logic: figure out which of your addresses a message was actually sent to.
// Pure functions, no Office.js dependency, so it can be tested outside Outlook.
(function (root) {
  "use strict";

  var EMAIL_RE = /[A-Za-z0-9._%+\-=']+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}/g;

  // Lower rank = stronger evidence of the address the sender targeted.
  var SOURCES = {
    "x-original-to": 1,
    "original-recipient": 1,
    "x-original-recipient": 1,
    "x-ms-exchange-organization-originalenveloperecipients": 1,
    "x-forwarded-to": 2,
    "x-forwarded-for": 2,
    "x-rcpt-to": 2,
    "x-envelope-to": 2,
    "x-apparently-to": 2,
    "received": 2, // the "for <addr>" clause
    "to": 3,
    "cc": 3,
    "envelope-to": 4,
    "delivered-to": 4,
    "x-delivered-to": 4
  };

  var LABELS = {
    "received": "Received: for",
    "x-ms-exchange-organization-originalenveloperecipients": "Original envelope recipient"
  };

  function parseHeaders(raw) {
    var lines = String(raw || "").replace(/\r\n?/g, "\n").split("\n");
    var out = [];
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i];
      if (/^[ \t]/.test(line) && out.length) {
        out[out.length - 1].value += " " + line.trim();
      } else {
        var m = line.match(/^([!-9;-~]+):\s*(.*)$/);
        if (m) out.push({ name: m[1].toLowerCase(), value: m[2] });
      }
    }
    return out;
  }

  function collectCandidates(headers) {
    var list = [];
    headers.forEach(function (h, idx) {
      if (!(h.name in SOURCES)) return;
      var addrs = [];
      if (h.name === "received") {
        var re = /\bfor\s+<?([^\s<>;]+@[^\s<>;]+?)>?\s*[;(]/gi, m;
        while ((m = re.exec(h.value + ";"))) addrs.push(m[1]);
      } else {
        addrs = h.value.match(EMAIL_RE) || [];
      }
      addrs.forEach(function (a) {
        list.push({
          address: a.toLowerCase().replace(/^['"]+|['".,]+$/g, ""),
          header: h.name,
          label: LABELS[h.name] || headerTitle(h.name),
          rank: SOURCES[h.name],
          index: idx // 0 = topmost header (last hop); higher = earlier in delivery
        });
      });
    });
    return list;
  }

  function headerTitle(name) {
    return name.replace(/(^|-)([a-z])/g, function (_, d, c) { return d + c.toUpperCase(); });
  }

  // patterns: array of "example.com" (domain incl. subdomains) or "me@example.com" (exact)
  function isMine(address, patterns) {
    var at = address.lastIndexOf("@");
    var domain = address.slice(at + 1);
    return patterns.some(function (p) {
      p = String(p).trim().toLowerCase().replace(/^@/, "");
      if (!p) return false;
      if (p.indexOf("@") >= 0) return p === address;
      return domain === p || domain.slice(-(p.length + 1)) === "." + p;
    });
  }

  function better(a, b) {
    if (a.rank !== b.rank) return a.rank < b.rank ? a : b;
    return a.index >= b.index ? a : b; // earlier hop wins
  }

  // Returns { best, guessed, all } — all = unique addresses with their sources.
  function findRecipient(rawHeaders, opts) {
    opts = opts || {};
    var patterns = opts.patterns || [];
    var primary = (opts.primaryAddress || "").toLowerCase();
    var cands = collectCandidates(parseHeaders(rawHeaders));

    var mine = cands.filter(function (c) { return isMine(c.address, patterns); });
    var pool = mine, guessed = false;
    if (!pool.length) { pool = cands; guessed = true; }

    // Your main mailbox address is where everything ends up; prefer any alias over it.
    var nonPrimary = pool.filter(function (c) { return c.address !== primary; });
    if (nonPrimary.length) pool = nonPrimary;

    var best = pool.reduce(function (acc, c) { return acc ? better(acc, c) : c; }, null);

    var byAddr = {};
    cands.forEach(function (c) {
      var e = byAddr[c.address] || (byAddr[c.address] = { address: c.address, sources: [], mine: isMine(c.address, patterns) });
      if (e.sources.indexOf(c.label) < 0) e.sources.push(c.label);
    });
    var all = Object.keys(byAddr).map(function (k) { return byAddr[k]; });

    return { best: best ? best.address : null, bestSource: best ? best.label : null, guessed: guessed && !!best, all: all };
  }

  function unsubscribeUrl(rawHeaders) {
    var h = parseHeaders(rawHeaders).filter(function (x) { return x.name === "list-unsubscribe"; })[0];
    if (!h) return null;
    var m = h.value.match(/<(https?:[^>]+)>/i);
    return m ? m[1] : null;
  }

  var api = { parseHeaders: parseHeaders, findRecipient: findRecipient, isMine: isMine, unsubscribeUrl: unsubscribeUrl };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.RecipientFinder = api;
})(this);

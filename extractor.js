/* subkiller bank-statement extractor.
   Pure JavaScript, no dependencies. Runs in the browser and in Node (for tests).
   Input: pdf.js text items grouped into visual rows. Output: normalized transactions.
   Handles: multi-page statements, multi-account sections, Post/Eff Date headers,
   wrapped description lines, footer/totals noise, per-section balance validation. */
(function (global) {
  "use strict";

  var DATE_CELL = /^(\d{1,2}[\/\-.]\d{1,2}([\/\-.]\d{2,4})?|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4})$/;
  var MONEY_CELL = /^[$€£]?\s*-?\(?\d{1,3}((,\d{3})*\.\d{2}|(\.\d{3})*,\d{2}|\d*,\d{2})\)?$/;
  var MONEY_LIKE = /\$?\d{1,3}((,\d{3})+\.\d{2}|(\.\d{3})+,\d{2}|\d+\.\d{2}|\d+,\d{2})/;

  var HDR = [
    ["date", /^(post(ed)?|eff(ective)?|transaction|value|booking)?\s*date$|^التاريخ$/i],
    ["desc", /description|details|transaction$|payment details|activity|memo|البيان|التفاصيل|الوصف/i],
    ["amount", /^amount$|^total$|^المبلغ$|^القيمة$/i],
    ["debit", /debit|money out|withdrawals?$|paid out|payments$|soll|مدين|سحب/i],
    ["credit", /credit|money in|deposits?$|paid in|additions$|haben|دائن|إيداع|ايداع/i],
    ["balance", /balance|الرصيد/i],
  ];

  var NOISE = /annual percentage yield|continued on|page \d+ of|^total|overdraft|returned item|statement period|year to date|^dividends paid|^member number|^routing number|^access your account|صفحة \d+|^الإجمالي|^اجمالي/i;
  var SECTION = /\bsuffix\b|^(share|regular|checking|savings|current account|money market|business\b|platinum|usd|eur|gbp|sar|aed|egp)\b/i;

  // pdf.js yields Arabic in reversed visual order when the PDF lacks proper RTL mapping.
  // Reverse maximal Arabic runs back to logical order.
  var AR_RUN = /[\u0600-\u06FF][\u0600-\u06FF \u0660-\u0669]*/g;
  function fixArabic(str) {
    if (!/[\u0600-\u06FF]/.test(str)) return str;
    return str.replace(AR_RUN, function (m) {
      var trail = m.match(/\s+$/);
      var core = trail ? m.slice(0, m.length - trail[0].length) : m;
      return core.split("").reverse().join("") + (trail ? trail[0] : "");
    });
  }

  function hdrKind(str) {
    var t = str.trim();
    for (var i = 0; i < HDR.length; i++) if (HDR[i][1].test(t)) return HDR[i][0];
    t = fixArabic(t);
    for (var j = 0; j < HDR.length; j++) if (HDR[j][1].test(t)) return HDR[j][0];
    return null;
  }

  /* Group raw pdf.js items ({str, x, y}) into visual rows ([{x, str}, ...] top-to-bottom). */
  function groupRows(items) {
    var byY = new Map();
    for (var n = 0; n < items.length; n++) {
      var it = items[n];
      if (!it.str || !it.str.trim()) continue;
      var y = Math.round(it.y);
      var key = null;
      for (var k of byY.keys()) { if (Math.abs(k - y) <= 3) { key = k; break; } }
      if (key === null) { key = y; byY.set(key, []); }
      byY.get(key).push({ x: it.x, str: it.str.trim() });
    }
    return Array.from(byY.entries())
      .sort(function (a, b) { return b[0] - a[0]; })
      .map(function (e) { return e[1].sort(function (a, b) { return a.x - b.x; }); });
  }

  function parseNum(s) {
    if (!s) return null;
    var neg = false;
    var t = String(s).trim().replace(/\u2212/g, "-"); // unicode minus
    if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }      // accounting (123.45)
    if (/-\s*$/.test(t)) { neg = true; t = t.replace(/-\s*$/, ""); } // trailing minus
    if (/^(CR|DR)\s/i.test(t)) t = t.replace(/^(CR|DR)\s+/i, "");
    if (/\s+(DR)$/.test(t)) { neg = true; t = t.replace(/\s+DR$/i, ""); }
    else t = t.replace(/\s+CR$/i, "");
    t = t.replace(/[$€£¥]/g, "").replace(/\b(SAR|AED|USD|EUR|GBP|EGP|KWD|QAR)\b/gi, "").trim();
    var hasDot = t.indexOf(".") >= 0, hasComma = t.indexOf(",") >= 0;
    if (hasDot && hasComma) {
      if (t.lastIndexOf(",") > t.lastIndexOf(".")) t = t.replace(/\./g, "").replace(/,/g, "."); // 1.234,56
      else t = t.replace(/,/g, ""); // 1,234.56
    } else if (hasComma) {
      if (/,\d{1,2}$/.test(t) && !/,\d{3}$/.test(t)) t = t.replace(",", "."); // 1234,56
      else t = t.replace(/,/g, ""); // 1,234
    }
    var m = t.match(/-?\d+(\.\d+)?/);
    if (!m) return null;
    var v = parseFloat(m[0]);
    if (!isFinite(v)) return null;
    return (neg || m[0][0] === "-") ? -Math.abs(v) : v;
  }

  /* rows: concatenated visual rows from all pages (in page order). */
  function toTxns(rows) {
    var anchors = null;
    var section = "";
    var txns = [];

    for (var ri = 0; ri < rows.length; ri++) {
      var r = rows[ri];
      if (!r.length) continue;
      var text = r.map(function (c) { return c.str; }).join(" ");
      if (NOISE.test(text)) continue;

      // header row? (a date col + a desc/amount col, at least 3 cells)
      var kinds = r.map(function (c) { return hdrKind(c.str); });
      if (r.length >= 3 && kinds.indexOf("date") >= 0 && (kinds.indexOf("desc") >= 0 || kinds.indexOf("amount") >= 0)) {
        anchors = [];
        var dateAssigned = false;
        r.forEach(function (c, i) {
          var k = kinds[i];
          if (k === "date" && dateAssigned) k = "skip"; // keep first date col only
          if (k === "date") dateAssigned = true;
          if (k === null) k = "skip";
          anchors.push({ kind: k, x: c.x });
        });
        continue;
      }

      if (SECTION.test(text) && r.length <= 3 && !DATE_CELL.test(r[0].str) && !/^(from|to)\s/i.test(text)) {
        section = fixArabic(text).replace(/\s+joint owner.*$/i, "").slice(0, 40);
        continue;
      }
      if (!anchors) continue;

      // assign cells to nearest anchor
      var rec = {};
      var cellsUsed = 0;
      for (var ci = 0; ci < r.length; ci++) {
        var c = r[ci];
        var best = -1, bd = Infinity;
        for (var j = 0; j < anchors.length; j++) {
          var d = Math.abs(anchors[j].x - c.x);
          if (d < bd) { bd = d; best = j; }
        }
        if (best < 0 || bd > 120) continue;
        var k = anchors[best].kind;
        if (k === "skip") {
          // salvage: strip a leading date from merged "08/10/2018 Deposit Transfer" cells
          var rest = c.str.replace(/^\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}\s*/, "").trim();
          if (rest) rec._skipdesc = (rec._skipdesc ? rec._skipdesc + " " : "") + rest;
          continue;
        }
        if (k === "desc" && MONEY_CELL.test(c.str.trim())) continue; // stray amount cell, not description text
        rec[k] = (rec[k] ? rec[k] + " " : "") + (k === "desc" ? fixArabic(c.str) : c.str);
        cellsUsed++;
      }
      if (!rec.desc && rec._skipdesc) rec.desc = rec._skipdesc;
      if (!cellsUsed && !rec._skipdesc) continue;

      var numericAssigned = (rec.amount ? 1 : 0) + (rec.debit ? 1 : 0) + (rec.credit ? 1 : 0) + (rec.balance ? 1 : 0);
      if (!rec.desc && rec.date && numericAssigned > 2) continue; // totals/summary row

      if (rec.date && DATE_CELL.test(rec.date.trim())) {
        rec.section = section;
        txns.push(rec);
      } else if (txns.length && rec.desc && !rec.amount && !rec.debit && !rec.credit && !rec.balance
        && !hdrKind(rec.desc) && !NOISE.test(rec.desc) && rec.desc.length > 3
        && r.filter(function (cc) { return MONEY_LIKE.test(cc.str); }).length < 2) {
        txns[txns.length - 1].desc += " | " + rec.desc; // wrapped description line (desc already fixed)
      }
    }
    return txns;
  }

  /* Signed amount for a transaction: amount col, else credit minus debit. */
  function toAmount(t) {
    if (t.amount !== undefined) return parseNum(t.amount);
    var cr = parseNum(t.credit), db = parseNum(t.debit);
    if (cr === null && db === null) return null;
    return (cr || 0) - (db || 0);
  }

  /* Running-balance validation, resetting at each account section / balance-forward row. */
  function validateBalance(txns) {
    var bals = txns.map(function (t) { return parseNum(t.balance); });
    if (!txns.length || bals.some(function (b) { return b === null; })) {
      return { checked: false, ok: null, breaks: [] };
    }
    var ok = true, lastBal = null, lastSec = null, breaks = [];
    for (var i = 0; i < txns.length; i++) {
      var sec = txns[i].section || null;
      if (sec !== lastSec || /balance forward|opening balance/i.test(txns[i].desc || "")) lastBal = null;
      lastSec = sec;
      var amt = toAmount(txns[i]);
      if (lastBal !== null && amt !== null && bals[i] !== null && Math.abs(lastBal + amt - bals[i]) > 0.01) {
        ok = false;
        breaks.push(i);
      }
      if (bals[i] !== null) lastBal = bals[i];
    }
    return { checked: true, ok: ok, breaks: breaks };
  }

  var api = { groupRows: groupRows, toTxns: toTxns, toAmount: toAmount, parseNum: parseNum, validateBalance: validateBalance };
  global.StatementExtractor = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);

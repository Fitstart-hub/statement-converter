/* Statement Converter - bank statement PDF to Excel/CSV.
   All processing is client-side. No upload, no account, no tracking.
   The only things to edit before deploy live in CONFIG. */

// Embedded sample statement (base64) for staging; Phase 2 restores the sample-statement.pdf file.
const SAMPLE_PDF_B64 = "JVBERi0xLjQKJZOMi54gUmVwb3J0TGFiIEdlbmVyYXRlZCBQREYgZG9jdW1lbnQgaHR0cDovL3d3dy5yZXBvcnRsYWIuY29tCjEgMCBvYmoKPDwKL0YxIDIgMCBSIC9GMiAzIDAgUgo+PgplbmRvYmoKMiAwIG9iago8PAovQmFzZUZvbnQgL0hlbHZldGljYSAvRW5jb2RpbmcgL1dpbkFuc2lFbmNvZGluZyAvTmFtZSAvRjEgL1N1YnR5cGUgL1R5cGUxIC9UeXBlIC9Gb250Cj4+CmVuZG9iagozIDAgb2JqCjw8Ci9CYXNlRm9udCAvSGVsdmV0aWNhLUJvbGQgL0VuY29kaW5nIC9XaW5BbnNpRW5jb2RpbmcgL05hbWUgL0YyIC9TdWJ0eXBlIC9UeXBlMSAvVHlwZSAvRm9udAo+PgplbmRvYmoKNCAwIG9iago8PAovQ29udGVudHMgOCAwIFIgL01lZGlhQm94IFsgMCAwIDYxMiA3OTIgXSAvUGFyZW50IDcgMCBSIC9SZXNvdXJjZXMgPDwKL0ZvbnQgMSAwIFIgL1Byb2NTZXQgWyAvUERGIC9UZXh0IC9JbWFnZUIgL0ltYWdlQyAvSW1hZ2VJIF0KPj4gL1JvdGF0ZSAwIC9UcmFucyA8PAoKPj4gCiAgL1R5cGUgL1BhZ2UKPj4KZW5kb2JqCjUgMCBvYmoKPDwKL1BhZ2VNb2RlIC9Vc2VOb25lIC9QYWdlcyA3IDAgUiAvVHlwZSAvQ2F0YWxvZwo+PgplbmRvYmoKNiAwIG9iago8PAovQXV0aG9yIChcKGFub255bW91c1wpKSAvQ3JlYXRpb25EYXRlIChEOjIwMjYxMTI5MjMwNzM1KzAwJzAwJykgL0NyZWF0b3IgKFwodW5zcGVjaWZpZWRcKSkgL0tleXdvcmRzICgpIC9Nb2REYXRlIChEOjIwMjYxMTI5MjMwNzM1KzAwJzAwJykgL1Byb2R1Y2VyIChSZXBvcnRMYWIgUERGIExpYnJhcnkgLSB3d3cucmVwb3J0bGFiLmNvbSkgCiAgL1N1YmplY3QgKFwodW5zcGVjaWZpZWRcKSkgL1RpdGxlIChcKGFub255bW91c1wpKSAvVHJhcHBlZCAvRmFsc2UKPj4KZW5kb2JqCjcgMCBvYmoKPDwKL0NvdW50IDEgL0tpZHMgWyA0IDAgUiBdIC9UeXBlIC9QYWdlcwo+PgplbmRvYmoKOCAwIG9iago8PAovRmlsdGVyIFsgL0FTQ0lJODVEZWNvZGUgL0ZsYXRlRGVjb2RlIF0gL0xlbmd0aCAxMDE1Cj4+CnN0cmVhbQpHYXNiWmgvOF1JJjtCVE8nSTM6ak5JXkBKXTxMcEY5bE5JUUlmZXJFUT9tJSQ6PzhpLDokVEhCYStSLFc7VjlXYi9fT2NrbWdPOWdrLnBLLlMoSSRaXnI0K1NQUU1fMFlDWGteSmg4K09VXGJYQVEqSCZsJkxiWkY9Uyg0YGJtO0tQRmknU09sbHB1R0BpJDtLNGVhMm1GSCMsMi5pPWF0UUdJKjFzK0tpLWApJUk0TFlfQCM1Lz51M1ItalY4RGdoQmRwJzk0YG5AT0FbRWYmLC8wWDJVTCZXXFZaTSlDUztRdVJKODpOMW1yT0FeJSJtTjIoRz0uZURbO1psYl1tWFxhaUhHWG9KQV4qTlw0RDRzM0JHIW5WaVVvOlxlNDBjayFZJiRebkA4bE1HaEJrKmFVQCNPQDVHImdeT0AvSmEkcDFvaVJlMTVONmNIRCpORyxMSU5kSkVmZm5iUCs4MHBPczQqZyUhWj9rak03TiFgcmhXZEIyYlVedVF1JTRnbD43JT0kS0VPSkFqOW8qUF9tampfZ0kvNGlsVVYjP2U+Mk8icFhzW0dnaVlVSiRfMyhXJDwxJDpGSHU0ZXIoS1BqNT0uc2QiK2pMY2ZIQHFhdSouQTsuZjtgaWU9KU1mQjJFPi5hcyRRR100V2FwJGY/cjwiQmZgK1o5Ij0sXl00Ki01RzMxJU5ET1cxNS8iKTlkamptY0xVZEQ4L0hcWWRmUXFiZFNtNXNZKFldNFBuc25JTV40QzsrJDhzYFMvIzFBYjw0JjopSEphTE5wZldJU24ydXReXF4mLVNKSnBGPVYqKj0lP2A1O0wxLjgsZm0pL2hqQ2ZmWShhNi9oMVxkRW5vPFprbTIkSVk2OHIhRXNwInNtNjgxcVNkY3A0PXRlJnJjci0xLC9KalJXZVtlWUdnXEh0aTJrKjBYNjNBaTs3M0RoRSYmKmtrVEspXkxgQGVwPixjKD0vXTpOXGxoNSw7Pzx1PVVFUHQwdUZpWF8pdFxhTmpPInUqaVooPXBYaFJxImoqJUk2a2tnZzRgJGZsUTxAZUQkPS1jTC0oOjxdPWwzKitER2FYJEY1YixWW0U9RSYrX1xOaCdQLCU4WXQ3I19BSGFdRkJiaz9MZnM6PmBISzpxaXIpSTxaRTI4aU1HUkFGUkUhaDxhM1AzLzUyNUZOTFJyVyxoMilNNC1DPENAM2hsNG5eaV1vUzs6MUU8NjFgSCtPajhHYiYkSEtINkcuKmUhImVQWE1qX0JZJDpDIkcwYiNlIyRPcjA4JzZrKytZa0VxIWFBVTBHTnAhcFxSLSsqTXQ4NGJPYF9nKCk6a0lWX01rVDltaD9qbX4+ZW5kc3RyZWFtCmVuZG9iagp4cmVmCjAgOQowMDAwMDAwMDAwIDY1NTM1IGYgCjAwMDAwMDAwNzMgMDAwMDAgbiAKMDAwMDAwMDExNCAwMDAwMCBuIAowMDAwMDAwMjIxIDAwMDAwIG4gCjAwMDAwMDAzMzMgMDAwMDAgbiAKMDAwMDAwMDUyNiAwMDAwMCBuIAowMDAwMDAwNTk0IDAwMDAwIG4gCjAwMDAwMDA4NzcgMDAwMDAgbiAKMDAwMDAwMDkzNiAwMDAwMCBuIAp0cmFpbGVyCjw8Ci9JRCAKWzw0ZTEyNmI5M2MxMDE0ZTY2NGRmMWU1ZmU2YTk0MTc3Nz48NGUxMjZiOTNjMTAxNGU2NjRkZjFlNWZlNmE5NDE3Nzc+XQolIFJlcG9ydExhYiBnZW5lcmF0ZWQgUERGIGRvY3VtZW50IC0tIGRpZ2VzdCAoaHR0cDovL3d3dy5yZXBvcnRsYWIuY29tKQoKL0luZm8gNiAwIFIKL1Jvb3QgNSAwIFIKL1NpemUgOQo+PgpzdGFydHhyZWYKMjA0MgolJUVPRgo=";

const CONFIG = {
  freeLimit: 3,          // free conversions per browser
  proPriceUsd: 9,        // one-time Pro price
  paddleToken: null,     // TODO before deploy: Paddle client-side token (his account)
  proPriceId: null,      // TODO before deploy: Paddle price ID for the $9 one-time product
  countKey: "skc_count",
  proKey: "skc_pro",
};

const $ = (id) => document.getElementById(id);
const SE = window.StatementExtractor;
const XW = window.XlsxWriter;

let pdfjsPromise = null;
let current = null; // { txns, fileName }

/* ---------- entitlements ---------- */
function isPro() {
  try { return localStorage.getItem(CONFIG.proKey) === "1"; } catch (e) { return false; }
}
function getCount() {
  try { return parseInt(localStorage.getItem(CONFIG.countKey) || "0", 10) || 0; } catch (e) { return 0; }
}
function bumpCount() {
  try { localStorage.setItem(CONFIG.countKey, String(getCount() + 1)); } catch (e) {}
}
function freeLeft() {
  return Math.max(0, CONFIG.freeLimit - getCount());
}

/* ---------- pdf.js (lazy, vendored, offline-capable) ---------- */
function loadPdfJs() {
  if (!pdfjsPromise) {
    pdfjsPromise = import("https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/legacy/build/pdf.min.mjs").then((m) => {
      m.GlobalWorkerOptions.workerSrc = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/legacy/build/pdf.worker.min.mjs"; // STAGING: vendored lib/ restored in Phase 2 when git push access lands;
      return m;
    });
  }
  return pdfjsPromise;
}

/* ---------- UI helpers ---------- */
function setStatus(msg, kind) {
  const el = $("status");
  if (!msg) { el.hidden = true; return; }
  el.hidden = false;
  el.textContent = msg;
  el.className = "status" + (kind ? " " + kind : "");
}

function fmtAmount(n) {
  if (n === null || n === undefined || !isFinite(n)) return "";
  return n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function renderResults(txns, fileName) {
  const v = SE.validateBalance(txns);
  const sections = [...new Set(txns.map((t) => t.section).filter(Boolean))];

  $("resTitle").textContent = fileName;
  const parts = [`${txns.length} transaction${txns.length === 1 ? "" : "s"}`];
  if (sections.length) parts.push(`${sections.length} account section${sections.length === 1 ? "" : "s"}`);
  $("resStats").textContent = parts.join(" · ");

  const badge = $("resBadge");
  if (v.checked && v.ok) { badge.textContent = "Running balance verified"; badge.className = "badge ok"; }
  else if (v.checked && !v.ok) {
    badge.textContent = `Balance check: ${v.breaks.length} inconsistenc${v.breaks.length === 1 ? "y" : "ies"} - review before use`;
    badge.className = "badge bad";
  } else { badge.textContent = "No balance column - validation skipped"; badge.className = "badge na"; }

  const body = $("previewBody");
  body.textContent = "";
  const max = 100;
  txns.slice(0, max).forEach((t, i) => {
    const tr = document.createElement("tr");
    const amt = SE.toAmount(t);
    const bal = SE.parseNum(t.balance);
    const cells = [
      String(i + 1),
      (t.date || "").trim(),
      (t.desc || "").replace(/\s*\|\s*/g, " - "),
      fmtAmount(amt),
      fmtAmount(bal),
      t.section || "",
    ];
    cells.forEach((val, ci) => {
      const td = document.createElement("td");
      td.textContent = val;
      if (ci === 3 || ci === 4) td.className = "num";
      if (ci === 2) td.className = "desc";
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
  $("previewNote").textContent = txns.length > max
    ? `Showing the first ${max} of ${txns.length} transactions. The download always contains all of them.`
    : "";

  $("freeNote").textContent = isPro()
    ? "Pro unlocked - unlimited conversions."
    : `${freeLeft()} of ${CONFIG.freeLimit} free conversions left on this browser.`;

  $("results").hidden = false;
  $("results").scrollIntoView({ behavior: "smooth", block: "start" });
}

/* ---------- extraction ---------- */
async function extractPdf(buffer) {
  const pdfjs = await loadPdfJs();
  const doc = await pdfjs.getDocument({ data: buffer }).promise;
  let rows = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const items = tc.items.map((i) => ({ str: i.str, x: i.transform[4], y: i.transform[5] }));
    rows.push(...SE.groupRows(items));
  }
  doc.destroy();
  return SE.toTxns(rows);
}

async function processBuffer(buffer, fileName, countsAgainstFree) {
  if (countsAgainstFree && !isPro() && getCount() >= CONFIG.freeLimit) {
    showPaywall();
    return false;
  }
  setStatus("Reading your statement…", "busy");
  $("results").hidden = true;
  let txns;
  try {
    txns = await extractPdf(buffer);
  } catch (e) {
    setStatus("Could not read this PDF. It may be password-protected or damaged. Remove the password in your banking app and try again.", "err");
    return false;
  }
  if (!txns.length) {
    setStatus("No transaction table found in this PDF. If it is a scan or a photo of a statement, that needs OCR, which is not supported yet. Digital PDFs downloaded from online banking work best.", "err");
    return false; // failed attempts are free
  }
  if (countsAgainstFree && !isPro()) bumpCount();
  current = { txns, fileName };
  setStatus(null);
  renderResults(txns, fileName);
  return true;
}

async function processFile(file) {
  if (!file) return;
  if (!/\.pdf$/i.test(file.name) && file.type !== "application/pdf") {
    setStatus("That does not look like a PDF. Please drop a bank statement PDF.", "err");
    return;
  }
  const buffer = await file.arrayBuffer();
  await processBuffer(buffer, file.name, true);
}

/* ---------- exports ---------- */
function csvEscape(s) {
  s = String(s);
  // Block spreadsheet formula injection: a text cell starting with = + - @ or tab
  // would run as a formula when the CSV is opened in Excel/Sheets.
  if (/^[=+\-@\t]/.test(s)) s = "'" + s;
  return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function exportRows() {
  const header = ["Date", "Description", "Amount", "Balance", "Account"];
  const rows = current.txns.map((t) => {
    const amt = SE.toAmount(t);
    const bal = SE.parseNum(t.balance);
    return [
      (t.date || "").trim(),
      (t.desc || "").replace(/\s*\|\s*/g, " - "),
      amt === null ? "" : amt,
      bal === null ? "" : bal,
      t.section || "",
    ];
  });
  return [header, ...rows];
}

function baseName() {
  return (current.fileName || "statement").replace(/\.pdf$/i, "").replace(/[^\w\-]+/g, "_").slice(0, 60) || "statement";
}

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 2000);
  return url;
}

function doCsv() {
  if (!current) return;
  const csv = exportRows().map((r) => r.map(csvEscape).join(",")).join("\r\n") + "\r\n";
  window.__sk_lastCsv = csv;
  return download(new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8" }), baseName() + ".csv");
}

function doXlsx() {
  if (!current) return;
  const bytes = XW.buildXlsx(exportRows(), "Transactions");
  window.__sk_lastXlsx = bytes;
  return download(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), baseName() + ".xlsx");
}

/* ---------- paywall & Paddle ---------- */
function showPaywall() { $("paywall").hidden = false; }
function hidePaywall() { $("paywall").hidden = true; }

let paddlePromise = null;
function loadPaddle() {
  if (!paddlePromise) {
    paddlePromise = new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = "https://cdn.paddle.com/paddle/v2/paddle.js";
      s.onload = () => {
        window.Paddle.Environment.set(CONFIG.paddleEnv || "production");
        window.Paddle.Initialize({ token: CONFIG.paddleToken });
        resolve(window.Paddle);
      };
      s.onerror = reject;
      document.head.appendChild(s);
    });
  }
  return paddlePromise;
}

async function buyPro() {
  if (!CONFIG.paddleToken || !CONFIG.proPriceId) {
    setStatus("Checkout is being configured. Please try again shortly.", "busy");
    return;
  }
  try {
    const paddle = await loadPaddle();
    paddle.Checkout.open({
      items: [{ priceId: CONFIG.proPriceId, quantity: 1 }],
      settings: { successUrl: location.href.replace(/[^/]*$/, "") + "pro-success.html", displayMode: "overlay", theme: "light" },
      eventCallback: function (ev) {
        if (ev && ev.name === "checkout.completed") {
          try { localStorage.setItem(CONFIG.proKey, "1"); } catch (e) {}
          hidePaywall();
          setStatus("Pro unlocked - unlimited conversions. Thank you!", "ok");
          const fn = $("freeNote"); if (fn) fn.textContent = "Pro unlocked - unlimited conversions.";
        }
      },
    });
  } catch (e) {
    setStatus("Could not load the checkout. Check your connection and try again.", "err");
  }
}

/* ---------- wiring ---------- */
function init() {
  const dz = $("dropzone");
  const fi = $("fileInput");

  dz.addEventListener("click", () => fi.click());
  dz.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fi.click(); } });
  fi.addEventListener("change", () => { processFile(fi.files[0]); fi.value = ""; });

  ["dragenter", "dragover"].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("dragover"); }));
  ["dragleave", "drop"].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("dragover"); }));
  dz.addEventListener("drop", (e) => {
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    processFile(f);
  });

  $("sampleBtn").addEventListener("click", async () => {
    setStatus("Loading the sample statement…", "busy");
    try {
      const bin = atob(SAMPLE_PDF_B64);
      const bytes = Uint8Array.from(bin, c => c.charCodeAt(0));
      await processBuffer(bytes.buffer, "sample-statement.pdf", false);
    } catch (e) {
      setStatus("Could not load the sample statement.", "err");
    }
  });

  $("csvBtn").addEventListener("click", doCsv);
  $("xlsxBtn").addEventListener("click", doXlsx);
  $("resetBtn").addEventListener("click", () => {
    current = null;
    $("results").hidden = true;
    setStatus(null);
    $("dropzone").scrollIntoView({ behavior: "smooth", block: "center" });
  });

  $("buyBtn").addEventListener("click", buyPro);
  $("pwBuy").addEventListener("click", () => { hidePaywall(); buyPro(); });
  $("pwClose").addEventListener("click", hidePaywall);
  $("paywall").addEventListener("click", (e) => { if (e.target === $("paywall")) hidePaywall(); });
}

init();
window.__sk = { processBuffer, getCount, isPro, freeLeft, CONFIG };

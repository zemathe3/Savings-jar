// Reads a credit card statement (Max Excel export, or a CSV with the same kind of columns) and
// works out which purchases are new. Runs only on the phone: nothing is uploaded anywhere.
(function () {
  const clean = (s) => String(s == null ? "" : s).replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, "").replace(/\s+/g, " ").trim();
  const pad = (n) => String(n).padStart(2, "0");
  const dim = (y, m) => new Date(y, m + 1, 0).getDate();
  const dayNo = (s) => { const [y, m, d] = s.split("-").map(Number); return Math.round(Date.UTC(y, m - 1, d) / 86400000); };

  // ---- file -> sheets of rows ----
  function xlsxSheets(bytes) {
    const files = window.fflate.unzipSync(bytes, { filter: (f) => /^xl\/(workbook\.xml|sharedStrings\.xml|_rels\/workbook\.xml\.rels|worksheets\/[^/]+\.xml)$/.test(f.name) && f.originalSize < 40e6 });
    const xml = (p) => files[p] ? new DOMParser().parseFromString(new TextDecoder().decode(files[p]), "application/xml") : null;
    const tags = (n, t) => n ? Array.from(n.getElementsByTagNameNS("*", t)) : [];
    const text = (n) => tags(n, "t").filter(x => x.parentNode.localName !== "rPh").map(x => x.textContent).join("");
    const shared = tags(xml("xl/sharedStrings.xml"), "si").map(text);
    const rels = {};
    tags(xml("xl/_rels/workbook.xml.rels"), "Relationship").forEach(r => { rels[r.getAttribute("Id")] = r.getAttribute("Target").replace(/^\/?(xl\/)?/, "xl/"); });
    const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    return tags(xml("xl/workbook.xml"), "sheet").map(s => {
      const doc = xml(rels[s.getAttributeNS(REL, "id")]);
      const rows = tags(doc, "row").map(r => {
        const out = [];
        tags(r, "c").forEach((c, i) => {
          const ref = (c.getAttribute("r") || "").replace(/\d+/g, "");
          const col = ref ? ref.split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 : i;
          const type = c.getAttribute("t"), v = tags(c, "v")[0], raw = v ? v.textContent : "";
          out[col] = type === "s" ? shared[Number(raw)] || "" : type === "inlineStr" ? text(c) : (!type || type === "n") && raw !== "" ? Number(raw) : raw;
        });
        return out;
      });
      return { name: clean(s.getAttribute("name")), rows };
    });
  }
  function csvSheets(bytes) {
    let txt;
    try { txt = new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch (e) { txt = new TextDecoder("windows-1255").decode(bytes); }
    const head = txt.slice(0, 2000), sep = ["\t", ";", ","].sort((a, b) => head.split(b).length - head.split(a).length)[0];
    const rows = []; let row = [], cell = "", q = false;
    for (let i = 0; i < txt.length; i++) {
      const c = txt[i];
      if (q) { if (c === '"') { if (txt[i + 1] === '"') { cell += c; i++; } else q = false; } else cell += c; }
      else if (c === '"' && !cell.trim()) { q = true; cell = ""; }
      else if (c === sep) { row.push(cell); cell = ""; }
      else if (c === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; }
      else if (c !== "\r") cell += c;
    }
    row.push(cell); rows.push(row);
    return [{ name: "", rows }];
  }

  // ---- cells ----
  function money(v) { // -> cents, NaN when empty
    if (typeof v === "number") return Math.round(v * 100);
    const s = clean(v).replace(/[^\d.,()\-−]/g, "");
    if (!/\d/.test(s)) return NaN;
    const n = parseFloat(s.replace(/[^\d.]/g, ""));
    return Math.round(n * 100) * (/[-−(]/.test(s) ? -1 : 1);
  }
  function date(v) {
    if (typeof v === "number" && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 86400000)); return d.toISOString().slice(0, 10); }
    const s = clean(v);
    let m = s.match(/^(\d{4})-(\d\d)-(\d\d)/), y, mo, d;
    if (m) [y, mo, d] = [+m[1], +m[2], +m[3]];
    else { m = s.match(/^(\d{1,2})[-./](\d{1,2})[-./](\d{4}|\d\d)$/); if (!m) return ""; [d, mo, y] = [+m[1], +m[2], +m[3] + (m[3].length === 2 ? 2000 : 0)]; }
    return mo >= 1 && mo <= 12 && d >= 1 && d <= dim(y, mo - 1) ? y + "-" + pad(mo) + "-" + pad(d) : "";
  }
  function currency(v) {
    const s = clean(v);
    if (!s || /₪|ILS|NIS|ש["״]ח|שקל/i.test(s)) return "ILS";
    if (/\$|USD|דולר/i.test(s)) return "USD";
    return s;
  }
  const COLS = {
    date: /^תאריך (ה)?עסקה|^תאריך (ה)?רכישה/, merchant: /^שם (בית )?(ה)?עסק/, cat: /^קטגוריה|^ענף/, card: /ספרות אחרונות/,
    amount: /^סכום (ה)?חיוב/, cur: /^מטבע (ה)?חיוב/, orig: /^סכום (ה)?עסקה/, origCur: /^מטבע (ה)?(עסקה|מקור)/, notes: /^הערות|^פירוט נוסף/
  };

  // ---- sheets -> purchases ----
  function rowsFrom(sheets, today) {
    const out = [], count = {};
    for (const sh of sheets) {
      let col = null;
      const waitingSheet = /טרם נקלט/.test(sh.name);
      for (const r of sh.rows) {
        const cells = Array.from(r, clean);
        const found = {};
        for (const k in COLS) { const i = cells.findIndex(c => COLS[k].test(c)); if (i >= 0) found[k] = i; }
        if (found.date != null && found.merchant != null && (found.amount != null || found.orig != null)) { col = found; continue; }
        if (!col) continue;
        const get = (k) => col[k] == null ? "" : r[col[k]];
        const bought = date(get("date")); if (!bought) continue; // totals and blank lines
        let cents = money(get("amount")), cur = currency(get("cur"));
        const pend = waitingSheet || isNaN(cents);
        if (isNaN(cents)) { cents = money(get("orig")); cur = currency(get("origCur")); }
        if (!cents) continue;
        const merchant = clean(get("merchant")).replace(/^"(.*)"$/, "$1"), notes = clean(get("notes"));
        const inst = notes.match(/תשלום (\d+) מתוך (\d+)/);
        const n = inst ? +inst[1] : 0;
        // Each payment of a split purchase counts in its own month, not on the day it was bought.
        let day = bought;
        if (n > 1) { const [y, m, d] = bought.split("-").map(Number), t = new Date(y, m - 1 + n - 1, 1); day = t.getFullYear() + "-" + pad(t.getMonth() + 1) + "-" + pad(Math.min(d, dim(t.getFullYear(), t.getMonth()))); }
        if (day > today) day = today;
        const base = [clean(get("card")), bought, merchant.toLowerCase(), cents, cur, n].join("|");
        count[base] = (count[base] || 0) + 1; // three identical purchases on one day are three purchases
        out.push({ key: base + "|" + count[base], date: day, merchant: merchant.replace(/ {2,}/g, " ").slice(0, 60), amount: Math.abs(cents), type: cents < 0 ? "in" : "out", cur, cardCat: clean(get("cat")), pend, so: /הוראו?ת קבע/.test(notes), inst: n ? [n, +inst[2]] : null });
      }
    }
    return out;
  }
  function parse(bytes, today) {
    const zip = bytes[0] === 0x50 && bytes[1] === 0x4b, ole = bytes[0] === 0xd0 && bytes[1] === 0xcf, pdf = bytes[0] === 0x25 && bytes[1] === 0x50;
    if (ole || pdf) return [];
    return rowsFrom(zip ? xlsxSheets(bytes) : csvSheets(bytes), today);
  }

  // ---- categories ----
  // Shops first (more exact than the card company's group), then the card company's own category.
  const SHOPS = [
    ["ai", /openai|chatgpt|anthropic|claude|midjourney|perplexity|\bcursor\b/i],
    ["business", /google ads|facebk|meta ads|godaddy|namecheap/i],
    ["delivery", /wolt|וולט|10bis|tenbis|תן ביס|משלוחה/i],
    ["travel", /ביטוחי? (נסיעות|חו["״]?ל)|booking\.com|airbnb|אל על|ישראייר|ארקיע|wizz|ryanair/i],
    ["learning", /udemy|coursera|אוניברסיט/i],
    ["subs", /apple\.com\/bill|itunes|google (one|storage)|netflix|spotify|youtube|disney/i],
    ["bills", /ארנונה|ועד בית|שכר דירה|בזק|סלקום|פרטנר|פלאפון|הוט מובייל|גולן טלקום|חברת (ה)?חשמל/i],
    ["coffee", /קפה|ארומה|ארקפה|קופיקס|גלידה|מאפי|cafe|coffee|aroma/i],
    ["grocery", /שופרסל|רמי לוי|ויקטורי|יוחננוף|טיב טעם|am ?: ?pm|סופר יודה|מינימרקט|מכולת/i],
    ["health", /פארם|בית מרקחת|מכבי|כללית|מאוחדת|חדר כושר|סטודיו/i],
    ["transport", /פנגו|סלופארק|חניון|רב.?קו|מוביט|רכבת ישראל|gett|דלק|סונול|פז /i]
  ];
  const GROUPS = [
    ["grocery", /מזון/], ["eating", /מסעדות/], ["transport", /תחבורה|רכב|אנרגיה|דלק/], ["bills", /תקשורת|ביטוח|עירייה|ממשלה/],
    ["health", /רפואה|מרקחת|בריאות/], ["fun", /פנאי|בידור|ספורט/], ["travel", /טיסות|תיירות/], ["learning", /ספרים|חינוך|לימוד/],
    ["shopping", /אופנה|עיצוב הבית|חשמל ומחשבים|קוסמטיקה|טיפוח|ריהוט/], ["needother", /חיות/]
  ];
  // Money sent to people can be for anything, so it never gets a guess, not even from last time.
  const isTransfer = (r) => /^(bit|paybox|ביט|פייבוקס)$/i.test(r.merchant) || /העברת כספים/.test(r.cardCat);
  function category(r, learned) {
    if (r.type === "in") return "otherin";
    if (!r.merchant) return "";
    if (isTransfer(r)) return "";
    if (learned) return learned;
    for (const [id, re] of SHOPS) if (re.test(r.merchant)) return id;
    for (const [id, re] of GROUPS) if (re.test(r.cardCat)) return id;
    return "";
  }

  // ---- compare with what's already in the app ----
  const words = (s) => clean(s).toLowerCase().split(/[^\p{L}\p{N}]+/u).filter(w => w.length > 2);
  const alike = (a, b) => { const A = words(a), B = new Set(words(b)); return A.some(w => B.has(w)); };
  // Sets r.state: "new", "have" (r.match = the entry), "maybe" (r.match), "skipped" (left out or deleted before).
  // Returns waiting purchases from an earlier upload that this file no longer has.
  function compare(rows, entries, seen, appCur) {
    const used = new Set(), byKey = new Map();
    entries.forEach(e => { if (e.imp) byKey.set(e.imp, e); });
    for (const r of rows) {
      r.state = "new"; r.match = null;
      const e = byKey.get(r.key); if (e) { r.state = "have"; r.match = e; used.add(e); }
    }
    const pairs = [];
    for (const r of rows) {
      if (r.match || r.cur !== appCur) continue;
      for (const e of entries) {
        if (used.has(e) || e.type !== r.type || (e.imp && !e.pend)) continue; // a settled card purchase only matches itself
        if (e.shop && !e.imp && e.shop !== r.merchant.toLowerCase()) continue; // a recurring estimate only matches its own shop
        const gap = Math.abs(dayNo(e.date) - dayNo(r.date)), diff = Math.abs(e.amount - r.amount), same = alike(e.note, r.merchant);
        let kind = "";
        if (diff === 0) {
          const near = e.recId ? 7 : 1;
          if (gap <= near || (gap <= 4 && (same || e.pend))) kind = "have"; else if (gap <= 3) kind = "maybe";
        } else if (e.shop && !e.imp && gap <= 7 && diff <= Math.max(e.amount, r.amount) / 2) kind = "have"; // a recurring estimate; the bill came out different
        else if (!e.imp && diff < 100 && e.amount % 100 === 0 && gap <= (e.recId ? 7 : 1)) kind = "maybe"; // typed in as a round number
        if (kind) pairs.push({ r, e, kind, cost: (kind === "maybe" ? 100 : 0) + gap * 2 + (same ? 0 : 5) + diff / 100 });
      }
    }
    pairs.sort((a, b) => a.cost - b.cost);
    for (const p of pairs) if (!p.r.match && !used.has(p.e)) { p.r.match = p.e; p.r.state = p.kind; used.add(p.e); }
    for (const r of rows) if (r.state === "new" && seen.has(r.key)) r.state = "skipped";
    const last = rows.reduce((m, r) => r.date > m ? r.date : m, "");
    return entries.filter(e => e.pend && !used.has(e) && e.date <= last);
  }
  // A single "credit card bill" expense would count the same purchases a second time.
  function cardBills(entries, rows) {
    const first = rows.reduce((m, r) => r.date < m ? r.date : m, "9999");
    return entries.filter(e => e.type === "out" && !e.imp && e.date >= first && /credit ?card|card bill|אשראי|^\s*(max|מקס|visa|ויזה|mastercard)\s*$/i.test(e.note || ""));
  }
  window.CardStatement = { parse, category, compare, cardBills, isTransfer };
})();

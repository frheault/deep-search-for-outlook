// Outlook list parsing helpers: dates, folders, row text cleanup, correction notices, and refine matcher.
// Needs shared.js (DSShared) and linguistics.js (DSLinguistics) loaded first (or required in Node).
(function (root) {
  "use strict";

  const SH = root.DSShared || (typeof require !== "undefined" ? require("./shared.js") : null);
  const L = root.DSLinguistics || (typeof require !== "undefined" ? require("./linguistics.js") : null);
  const norm = SH ? SH.norm : (t) => String(t || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  // ---------- refine: fuzzy / regex filter on visible results ----------
  // mode "fuzzy": words separated by spaces, all must match (typos, prefixes, plural/singular,
  //   same root). "quoted text" must appear as is. -word excludes. a|b matches either.
  // mode "regex": a JavaScript regular expression, case-insensitive unless it has capitals.
  function makeMatcher(text, mode) {
    text = String(text || "").trim();
    if (!text) return { test: () => true, empty: true };
    if (mode === "regex") {
      let src = text, flags = /[A-Z]/.test(text) ? "" : "i";
      const lit = text.match(/^\/(.+)\/([a-z]*)$/);
      if (lit) { src = lit[1]; flags = lit[2]; }
      if (src.length > 200) return { error: "Regex is too long (max 200 characters).", test: () => true };
      if (/([+*?]|\{\d+,\d*\})\s*\)?\s*([+*?]|\{\d+,\d*\})/.test(src)) {
        return { error: "Regex contains nested quantifiers that could freeze the page.", test: () => true };
      }
      try {
        const re = new RegExp(src, flags.replace(/g/g, ""));
        return { test: (t) => re.test(t) };
      } catch (e) {
        return { error: "Invalid regex: " + e.message, test: () => true };
      }
    }
    const phrases = [], terms = [], nots = [];
    text.replace(/(-?)"([^"]+)"|(-?)(\S+)/g, (_m, n1, ph, n2, w) => {
      if (ph) (n1 ? nots : phrases).push(norm(ph));
      else if (w) (n2 && w.length > 1 ? nots : terms).push(n2 && w.length > 1 ? norm(w) : norm(n2 + w).replace(/^\+/, ""));
      return "";
    });
    const termMatchers = terms.map((t) => t.split("|").filter(Boolean).map((alt) => {
      const isOther = !!(L.OTHER_SCRIPT && L.OTHER_SCRIPT.test(alt));
      const forms = new Set(L.wordForms(alt));
      const st = isOther ? null : L.stem(alt);
      const k = isOther ? 0 : L.maxTypos(alt);
      return (words, full) => ((alt.length >= 3 || (isOther && alt.length >= 2)) && full.includes(alt)) || words.some((w) =>
        w.startsWith(alt) || forms.has(w) || (st && w.startsWith(st)) ||
        (k && L.lev(w.slice(0, alt.length + k), alt, k) <= k));
    }));
    return {
      test(raw) {
        const t = norm(raw);
        const words = t.split(/[^\p{L}\p{N}@._-]+/u).filter(Boolean);
        if (nots.some((n) => (n.includes(" ") ? t.includes(n) : words.some((w) => w.startsWith(n))))) return false;
        if (!phrases.every((p) => t.includes(p))) return false;
        return termMatchers.every((alts) => alts.some((m) => m(words, t)));
      }
    };
  }

  // ---------- dates as Outlook shows them in the message list ----------
  // "10:42 AM", "14:05", "Yesterday", "Tue", "Tue 11/12", "Mon 2025-11-03 3:14 PM", "11/12/2025",
  // "Dec 3", "December 3, 2025", "3 déc.", "3 décembre 2025", "Hier"... Returns a timestamp or null.
  const MONTHS_RE = [
    "jan(uary|vier|v)?", "feb(ruary)?|f[eé]v(rier|r)?", "mar(ch|s)?", "apr(il)?|avr(il)?", "may|mai",
    "june?|juin", "july?|juill?(et)?", "aug(ust)?|ao[uû]t?", "sep(t(ember|embre)?)?", "oct(ober|obre)?",
    "nov(ember|embre)?", "dec(ember)?|d[eé]c(embre)?"
  ];
  const DAYS_RE = ["sun(day)?|dim(anche)?", "mon(day)?|lun(di)?", "tue(s(day)?)?|mar(di)?", "wed(nesday)?|mer(credi)?",
    "thu(r(s(day)?)?)?|jeu(di)?", "fri(day)?|ven(dredi)?", "sat(urday)?|sam(edi)?"];
  function monthIndex(t) {
    t = t.toLowerCase().replace(/\.$/, "");
    for (let i = 0; i < 12; i++) if (new RegExp("^(" + MONTHS_RE[i] + ")$").test(t)) return i;
    return -1;
  }
  function parseOutlookDate(text, nowMs, locale) {
    let t = String(text || "").trim().replace(/\s+/g, " ").replace(/^(?:received|sent|re[cç]ue?|envoy[ée]e?)(?:\s+le)?\s*:?\s*/i, "");
    if (!t || t.length > 60) return null;
    const now = new Date(nowMs || Date.now());
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const usOrder = /^en-us/i.test(locale || (typeof navigator !== "undefined" ? navigator.language : "en-US"));
    let hours = 0, mins = 0, hasTime = false;
    // time part (including fr-CA "14 h 05" and "14 déc. 2026 à 14:05")
    t = t.replace(/(?:\s+[àa]\s+)?\b(\d{1,2})\s*[:h]\s*(\d{2})(?::\d{2})?\s*([ap])?\.?\s*m?\.?(?=$|\s)/i, (_m, h, mi, ap) => {
      hours = Number(h) % (ap ? 12 : 24); mins = Number(mi); hasTime = true;
      if (ap && /p/i.test(ap)) hours += 12;
      return "";
    }).trim().replace(/[,\s]+$/, "").replace(/\s+[àa]$/i, "").trim();
    // Calendar days, not 24-hour steps: a day is 23 or 25 hours long when the clocks change.
    const daysAgo = (n) => new Date(today.getFullYear(), today.getMonth(), today.getDate() - n);
    const at = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate(), hours, mins).getTime();
    const fixYear = (y, m, d) => {
      if (y == null) {
        let dt = new Date(today.getFullYear(), m, d);
        if (dt.getTime() > today.getTime() + 864e5) dt = new Date(today.getFullYear() - 1, m, d);
        return dt;
      }
      y = Number(y); if (y < 100) y += 2000;
      return new Date(y, m, d);
    };
    if (!t) return hasTime ? at(today) : null;
    if (/^(today|aujourd.hui)$/i.test(t)) return at(today);
    if (/^(yesterday|hier)$/i.test(t)) return at(daysAgo(1));
    // "Mar 3" is a date in March, not a Tuesday ("mar." is also mardi): a month and day come first.
    const md = t.match(/^([a-zéû]+)\.?\s+(\d{1,2})(?:,?\s+(\d{4}))?$/i);
    if (md && monthIndex(md[1]) >= 0) return at(fixYear(md[3], monthIndex(md[1]), +md[2]));
    // leading weekday
    let weekday = -1;
    t = t.replace(/^([a-zé]+)\.?,?\s*/i, (m, w) => {
      for (let i = 0; i < 7; i++) if (new RegExp("^(" + DAYS_RE[i] + ")$", "i").test(w)) { weekday = i; return ""; }
      return m;
    }).trim();
    if (!t && weekday >= 0) {
      const back = (today.getDay() - weekday + 7) % 7;
      return at(daysAgo(back));
    }
    let m;
    if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) return at(new Date(+m[1], +m[2] - 1, +m[3]));
    if ((m = t.match(/^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?$/))) {
      let a = +m[1], b = +m[2];
      let mo, d;
      if (a > 12) { d = a; mo = b; } else if (b > 12) { mo = a; d = b; } else {
        // 12/11: Outlook's own date format may not follow the browser's language, but the weekday tells which it is.
        const fits = (mm, dd) => weekday >= 0 && fixYear(m[3], mm - 1, dd).getDay() === weekday;
        const monthFirst = fits(a, b) !== fits(b, a) ? fits(a, b) : usOrder;
        mo = monthFirst ? a : b; d = monthFirst ? b : a;
      }
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      return at(fixYear(m[3], mo - 1, d));
    }
    if ((m = t.match(/^([a-zéû]+)\.?\s+(\d{1,2})(?:,?\s+(\d{4}))?$/i)) && monthIndex(m[1]) >= 0) return at(fixYear(m[3], monthIndex(m[1]), +m[2]));
    if ((m = t.match(/^(\d{1,2})(?:er)?\s+([a-zéû]+)\.?(?:\s+(\d{4}))?$/i)) && monthIndex(m[2]) >= 0) return at(fixYear(m[3], monthIndex(m[2]), +m[1]));
    return null;
  }

  // ---------- folder scope classification (client-side) ----------
  const FOLDER_SCOPES = [
    ["all", "All folders"],
    ["inbox", "Inbox only"],
    ["deleted_archived", "Deleted / Archived"],
    ["user", "User-created folders"]
  ];
  const INBOX_FOLDER_RE = /^(inbox|bo[îi]te de r[ée]ception)$/i;
  const DELETED_ARCHIVED_RE = /^(deleted items|deleted|trash|corbeille|[ée]l[ée]ments supprim[ée]s|archive|archives|archived)$/i;
  const SYSTEM_FOLDER_RE = /^(sent items|sent|[ée]l[ée]ments envoy[ée]s|drafts|brouillons|junk email|junk|spam|courriers? ind[ée]sirables?|ind[ée]sirables|outbox|bo[îi]te d['’]envoi|conversation history|historique des conversations|clutter|rss feeds|flux rss|notes|sync issues|probl[èe]mes de synchronisation|scheduled|planifi[ée]s?|snoozed|en attente|report[ée]s?)$/i;

  function classifyFolder(name) {
    const f = String(name || "").trim();
    if (!f) return "unknown";
    if (INBOX_FOLDER_RE.test(f)) return "inbox";
    if (DELETED_ARCHIVED_RE.test(f)) return "deleted_archived";
    if (SYSTEM_FOLDER_RE.test(f)) return "system";
    return "user";
  }
  function matchesFolderScope(row, scope) {
    if (!scope || scope === "all") return true;
    const kind = classifyFolder(row && row.folder);
    if (scope === "inbox") return kind === "inbox";
    if (scope === "deleted_archived") return kind === "deleted_archived";
    if (scope === "user") return kind === "user";
    return true;
  }

  // Outlook's rows put extra short lines in front of the sender: avatar initials ("ES"), tags
  // ("Externe", "Non lu", "Réduit"). Taking the first two lines by position then gives the wrong
  // From and Subject, so drop them. `lines` are the row's text lines with the date already removed.
  const ROW_TAG = /^(externe|external|expéditeur externe|external sender|non lu|unread|réduit|collapsed|développé|expanded|brouillon|draft|[ée]pingl[ée]|pinned)$/i;
  // avatar: the initials Outlook drew in the sender's avatar, when the row shows them (optional).
  function cleanRowLines(lines, avatar) {
    const out = [];
    lines.forEach((l, i) => { if (!(i < 4 && ROW_TAG.test(l.trim()))) out.push(l); });
    const first = out[0] || "";
    if (avatar && out.length > 2 && first.trim() === String(avatar).trim()) { out.shift(); return out; }
    if (out.length > 2 && /^[A-Z\u00C0-\u00DD]{2,3}$/.test(first)) {
      const words = (out[1] || "").split(/[\s,]+/).filter(Boolean).map((w) => w[0].toUpperCase());
      // Avatar initials of the name that follows: in order ("MT" Marie Tremblay), the first two, or
      // first and last word ("SB" for "Smith, Alex B").
      if (first === words.slice(0, first.length).join("") || first === words.slice(0, 2).join("") ||
          (first.length === 2 && words.length > 2 && first === words[0] + words[words.length - 1])) out.shift();
    }
    return out;
  }

  // A search needs a term of at least 3 characters (2 for Chinese, Japanese and Korean, where one
  // character is a word). Operators, field names (from:), quotes and date bounds don't count, so
  // "from:x" and "+a +b" are refused, while "from:bob" and "+budget" are fine. One shared rule for
  // the popup, the form, the Outlook box and the background job.
  const MIN_CHARS = 3;
  function hasMinChars(raw) {
    const text = String(raw || "")
      .replace(/\b(?:received|sent)\s*(?:>=|<=|>|<)\s*\d{4}-\d{2}-\d{2}\b/gi, " ")
      .replace(/\b[a-z]+:/gi, " ")
      .replace(/\b(?:AND|OR|NOT)\b/g, " ");
    return text.split(/[\s+\-"*()<>=,;]+/).some((w) =>
      /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/.test(w) ? w.length >= 2 : w.length >= MIN_CHARS);
  }

  // When Outlook finds nothing it may silently search a "corrected" query and say so in the list pane:
  // "Showing results for learn to track. We didn't find any results for learn2trakc." (also in French).
  // Those rows are not matches for what was typed. Returns the correction, or "" when there is none.
  const CORRECTED_RE = /(?:Affichage des r[ée]sultats pour|Showing results for)\s+([^\n]{1,120}?)\s*[.\n]\s*(?:Nous n.avons trouv[ée] aucun r[ée]sultat pour|Aucun r[ée]sultat trouv[ée] pour|We didn.t find any results for)/i;
  function outlookCorrection(text) {
    const m = CORRECTED_RE.exec(String(text || ""));
    return m ? m[1].trim() : "";
  }

  const api = { makeMatcher, parseOutlookDate, FOLDER_SCOPES, classifyFolder, matchesFolderScope, cleanRowLines, MIN_CHARS, hasMinChars, outlookCorrection };
  root.DSOutlookParse = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

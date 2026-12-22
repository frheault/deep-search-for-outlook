// Shared query builder. Loaded by the background worker (importScripts),
// the popup, the options page and the Outlook content script.
//
// Syntax (Omnisearch-like):
//   budget report        both words (any form: report, reports, reporting...)
//   +budget report       budget MUST be there, report is optional (ranks higher)
//   budget OR forecast   either word;   AND is also accepted
//   (a OR b) AND c       parentheses group
//   -draft  NOT draft    exclude
//   "annual review"      exact phrase (no variants)
//   report*              prefix, typed by hand
//   from:marie  subject:invoice  received:last week  hasattachments:yes
(function (root) {
  "use strict";

  const SH = root.DSShared || (typeof require !== "undefined" ? require("./shared.js") : null);
  const L = root.DSLinguistics || (typeof require !== "undefined" ? require("./linguistics.js") : null);
  const P = root.DSOutlookParse || (typeof require !== "undefined" ? require("./outlook-parse.js") : null);
  const { deaccent, clipKey, sanitizeOutlookHost } = SH;
  const { STOPWORDS, wordForms, stem, lev, typoVariants, differentWords, suggest } = L;

  const DEFAULTS = {
    groupBy: "band",          // "band" | "year" | "folder" | "none" (persisted from results bar)
    maxResults: 300,
    historyYears: 3,          // "Split by date": how far back to go
    sliceBy: "year",          // "Split by date": one search per year | quarter | month
    cache: true,              // remember searches (hashes on disk, text in memory only)
    checkWords: true,         // after the search, ask Outlook where the words that don't show are: body or attachment
    readUnclear: true,        // open emails with attachments to see if a word is in their text or in the file (exact, slower)
    cacheDays: 30,            // days to retain hashed cache and encrypted search history
    theme: "system",          // system | light | dark
    outlookHost: "outlook.office.com",
    wordForms: true,       // plural / singular (English and French)
    stemming: true,        // meeting -> meet* (prefix match on the stem)
    includeSynonyms: true,
    typos: 8,              // likely misspellings to try per word in the typo pass (0 = off)
    relax: true,           // last pass: any of your words instead of all
    synonyms: [
      // Finance, purchasing & admin
      "invoice, bill, receipt, facture",
      "budget, forecast, estimate, prévision",
      "reimbursement, expense, claim, remboursement",
      "purchase, procurement, order, achat",
      "quote, quotation, bid, soumission",
      "salary, payroll, stipend, salaire",
      "tax, fiscal, audit",
      // Meetings, scheduling & projects
      "meeting, call, sync, réunion",
      "agenda, minutes, notes",
      "deadline, due, cutoff, échéance",
      "schedule, timeline, calendar, calendrier",
      "milestone, deliverable, target, jalon",
      "update, status, progress, suivi",
      "task, action, ticket, tâche",
      "project, initiative, program, projet",
      // Contracts, approvals & governance
      "contract, agreement, mou, contrat",
      "approval, signoff, authorization, approbation",
      "policy, guideline, procedure, politique",
      "compliance, regulation, governance, conformité",
      "confidential, nda, privacy, confidentiel",
      "committee, board, council, comité",
      // Documents, communication & HR
      "report, summary, brief, rapport",
      "draft, version, revision, brouillon",
      "feedback, review, comment, rétroaction",
      "proposal, pitch, application, proposition",
      "presentation, slides, deck, présentation",
      "attachment, enclosure, file, fichier",
      "hiring, recruitment, candidate, recrutement",
      "resume, cv, bio",
      "onboarding, orientation, training, formation",
      "vacation, leave, pto, congé",
      "travel, flight, hotel, voyage",
      // Academic & research
      "paper, manuscript, article, preprint",
      "thesis, dissertation, mémoire, thèse",
      "grant, funding, fellowship, bourse, subvention",
      "conference, symposium, workshop, colloque",
      "abstract, poster, talk, résumé",
      "journal, publication, proceedings, revue",
      "reviewer, referee, peer, évaluateur",
      "citation, reference, bibliography, bibliographie",
      "ethics, irb, cer, éthique",
      "dataset, corpus, benchmark, données",
      "experiment, trial, study, expérience",
      "method, methodology, protocol, protocole",
      "lab, laboratory, laboratoire",
      "student, trainee, intern, étudiant",
      "supervisor, advisor, mentor, directeur",
      "course, class, lecture, cours",
      "syllabus, curriculum, outline",
      "exam, quiz, midterm, examen",
      "grade, mark, transcript",
      "tuition, scholarship, award, prix",
      "faculty, department, dean, faculté",
      "sabbatical, tenure, promotion, permanence",
      // IT, access & support
      "access, permission, credentials, accès",
      "password, login, mfa, connexion",
      "server, cluster, compute, serveur",
      "bug, issue, outage, incident",
      "software, license, tool, logiciel"
    ].join("\n")
  };

  const FIELDS = "from|to|cc|bcc|subject|body|attachment|attachments|hasattachments|received|sent|" +
    "category|participants|kind|filename|filetype|author|title|path|importance|isread|isflagged|hasattachment";
  const FIELD_RE = new RegExp("^(" + FIELDS + "):", "i");
  // Fields whose value is text, so word forms make sense.
  const TEXT_FIELD_RE = /^(subject|body|attachment|attachments|filename|title)$/i;

  function parseSynonyms(text) {
    const map = new Map();
    const put = (k, others) => map.set(k, Array.from(new Set([...(map.get(k) || []), ...others])));
    String(text || "").split(/\n+/).forEach((line) => {
      const group = line.split(",").map((w) => w.trim().toLowerCase()).filter(Boolean);
      group.forEach((w) => {
        const others = group.filter((o) => o !== w);
        if (!others.length) return;
        put(w, others);
        const plain = deaccent(w);
        if (plain !== w) put(plain, others);
      });
    });
    return map;
  }

  // Whether a collected row shows any searched word (or a variant) in its sender, subject or preview,
  // or has an attachment where the word may be. Rows that don't are Outlook matching loosely: the
  // results page hides them, so they must not use up the "Collect up to" limit. `kqls`: the queries
  // of every pass. A search with no words at all (only filters) counts every row.
  function makeVisibilityTest(kqls) {
    // Fields whose words can show in Outlook's list row (sender, subject, preview). Recipients don't.
    const TEXT_FIELDS = /^(from|participants|subject|body|attachment|attachmentnames)$/i;
    const exact = new Set(), prefixes = new Set();
    (kqls || []).forEach((kql) => {
      const txt = String(kql || "")
        .replace(/\bNOT\s+(\([^()]*\)|[A-Za-z]+(?::|>=|<=|<>|>|<|=)("[^"]*"|[^\s()]+)|"[^"]*"|[^\s()]+)/g, " ") // excluded words
        .replace(/([A-Za-z]+)(?::|>=|<=|<>|>|<|=)("([^"]*)"|[^\s()]+)/g, (m, f, v, q) => (TEXT_FIELDS.test(f) ? " " + (q != null ? q : v) + " " : " "))
        .replace(/\b(AND|OR|NOT|NEAR)\b/g, " ");
      txt.split(/[^\p{L}\p{N}*]+/u).forEach((t) => {
        const n = deaccent(t.toLowerCase());
        if (n.endsWith("*")) { const pre = n.replace(/\*+$/, ""); if (pre.length >= 3) prefixes.add(pre); }
        else if (n.length >= 2 && !n.includes("*")) exact.add(n);
      });
    });
    if (!exact.size && !prefixes.size) return () => true;
    const starts = [...prefixes, ...[...exact].filter((e) => e.length >= 3)];
    return (row) => {
      if (!row || row.attachment) return true;
      return String([row.from, row.subject, row.preview].join(" ")).toLowerCase().split(/[^\p{L}\p{N}]+/u).some((w) => {
        if (!w) return false;
        const n = deaccent(w);
        return exact.has(n) || starts.some((p) => n.startsWith(p));
      });
    };
  }

  // ---------- tokenizer ----------

  // Pasted text often carries curly quotes and invisible characters that break search.
  function cleanInput(raw) {
    return String(raw || "")
      .replace(/[\u201C\u201D\u201E\u201F\u00AB\u00BB\u2033]/g, '"')
      .replace(/[\u2018\u2019\u201A\u201B\u2032]/g, "'")
      .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\u00AD]/g, "")
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, " ")
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ");
  }

  // "from: marie" means from:marie. Outside quotes, a field name followed by spaces takes the word (or
  // group) after them; with nothing usable after it (end, another field, an operator) it is dropped.
  const LOOSE_FIELD_RE = new RegExp("(^|[\\s(+-])(" + FIELDS + "):\\s+(?:([-+])(?=\\S|$))?(?!\\s)", "gi");
  const SIGNED_VALUE_RE = new RegExp('("[^"]*")|(^|[\\s(])(' + FIELDS + '):\\s*([-+])(?=["\\p{L}])', "giu");
  const NO_VALUE_RE = /^(?:$|\)|(?:AND|OR|NOT)(?=\s|$))/;
  const NEXT_FIELD_RE = new RegExp("^[+-]?(?:(?:" + FIELDS + "):|(?:received|sent)\\s*[<>])", "i");
  function joinFieldSpaces(s) {
    // from:-"Marie Tremblay" means -from:"Marie Tremblay" (the sign and the quote would be read apart).
    s = s.replace(SIGNED_VALUE_RE, (m, q, pre, f, sign) => q || pre + sign + f + ":");
    return s.split(/("[^"]*")/).map((part, i, all) => {
      if (i % 2) return part;
      const quoteNext = !!all[i + 1];
      return (quoteNext ? part : part.replace(/\s+$/, " ")).replace(LOOSE_FIELD_RE, (m, pre, f, sign, at, str) => {
        const rest = str.slice(at + m.length);
        if (rest === "" ? !quoteNext : NO_VALUE_RE.test(rest) || NEXT_FIELD_RE.test(rest)) return pre.replace(/[+-]/, "") + (sign || "");
        return pre + (sign && !/[+-]/.test(pre) ? sign : "") + f + ":";
      });
    }).join("");
  }

  function lex(raw) {
    let s = cleanInput(raw);
    for (let i = 0, was = ""; i < 5 && s !== was; i++) { was = s; s = joinFieldSpaces(s); } // "from: from: bob"
    // received:this month -> received:"this month"
    s = s.replace(/\b(received|sent):(this|last|next)\s+(week|month|year)\b/gi,
      (_m, f, a, b) => f + ':"' + a + " " + b + '"');
    const toks = [];
    const re = /\s*([+-](?=\()|[()]|[+-]?\w+(?:>=|<=|>|<)[^\s()]+|[+-]?\w+:"[^"]*"|[+-]?\w+:[^\s()]+|[+-]?"[^"]*"|[^\s()]+)/gy;
    let m;
    while ((m = re.exec(s))) {
      let t = m[1];
      if (t === "-") { toks.push({ type: "NOT" }); continue; }
      if (t === "+") { toks.push({ type: "MUST" }); continue; }
      if (t === "(" || t === ")") { toks.push({ type: t }); continue; }
      if (/^(AND|&&)$/.test(t)) { toks.push({ type: "AND" }); continue; }
      if (/^(OR|\|\|)$/.test(t)) { toks.push({ type: "OR" }); continue; }
      if (t === "NOT") { toks.push({ type: "NOT" }); continue; }
      let mod = null;
      if ((t[0] === "+" || t[0] === "-") && t.length > 1) { mod = t[0]; t = t.slice(1); }
      // subject:(a OR b): the field applies to every word of the group that follows.
      const fg = t.match(FIELD_RE);
      if (fg && t.length === fg[0].length && s[re.lastIndex] === "(") {
        if (mod === "-") toks.push({ type: "NOT" });
        toks.push({ type: "FIELDGROUP", field: fg[1].toLowerCase(), must: mod === "+" });
        continue;
      }
      let node;
      const cmp = t.match(/^(\w+)(>=|<=|>|<)(.+)$/);
      if (cmp && /^(received|sent|size)$/i.test(cmp[1])) {
        node = { type: "field", field: cmp[1].toLowerCase(), op: cmp[2], value: cmp[3], quoted: false };
      } else if (FIELD_RE.test(t)) {
        const i = t.indexOf(":");
        let v = t.slice(i + 1);
        const quoted = v.startsWith('"');
        if (quoted) v = v.replace(/^"|"$/g, "");
        if (/^[\s\p{P}^$`=+<>|~]*$/u.test(v)) continue; // from:"" or from:- searches nothing
        node = { type: "field", field: t.slice(0, i).toLowerCase(), value: v, quoted };
      } else if (t.startsWith('"')) {
        const v = t.replace(/^"|"$/g, "").trim();
        if (!v) continue;
        node = { type: "phrase", value: v };
      } else if (/^\*[^*\s]{2,}/.test(t)) {
        // *w65 or *w65*: text inside a word. Outlook can't search that, so the
        // results page filters for it instead.
        const v = t.replace(/^\*+|\*+$/g, "");
        if (!v) continue;
        node = { type: "local", value: v };
      } else {
        // Letters of any script (日本語, привет, Ελλάδα), not only Latin ones.
        const v = t.replace(/^[^\p{L}\p{N}\p{M}_]+|[^\p{L}\p{N}\p{M}_*]+$/gu, "");
        if (!v) continue;
        const lang = t.match(/^[\p{L}\p{N}_]{1,3}(#|\+\+?)$/u); // c#, f#, c++: one term, searched as typed
        if (lang) { node = { type: "phrase", value: t }; }
        else node = { type: "word", value: v };
        // Codes and names with inner punctuation: INV-2024-0457, rc-08.srv.local, PO#4471
        if (node.type === "word" && /[\p{L}\p{N}][-._\/#:][\p{L}\p{N}]/u.test(v) && !/@/.test(v) && !/\*$/.test(v)) {
          const parts = v.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
          if (parts.length > 1) { node.code = true; node.parts = parts; }
        }
      }
      if (mod === "-") node = { type: "not", child: node };
      else if (mod === "+") node.must = true;
      toks.push({ type: "term", node });
    }
    return toks;
  }

  // ---------- parser ----------
  // expr := and (OR and)*        and := unary ((AND)? unary)*        unary := NOT unary | atom
  function parse(raw) {
    const lexed = lex(raw);
    // "-word" typed outside parentheses excludes it from the whole query,
    // so "invoice OR receipt -draft" drops drafts from both sides.
    const globalNots = [];
    const toks = [];
    let depth = 0;
    for (let k = 0; k < lexed.length; k++) {
      const t = lexed[k];
      if (t.type === "(") depth++;
      if (t.type === ")") depth = Math.max(0, depth - 1);
      if (depth === 0 && t.type === "term" && t.node.type === "not") { globalNots.push(t.node); continue; }
      // Also hoist top-level -(...) groups so "invoice OR receipt -(draft)" behaves like "-draft".
      if (depth === 0 && t.type === "NOT" && lexed[k + 1] && lexed[k + 1].type === "(") {
        let end = k + 2, d = 1;
        while (end < lexed.length && d > 0) {
          if (lexed[end].type === "(") d++;
          else if (lexed[end].type === ")") d--;
          end++;
        }
        if (d === 0) {
          globalNots.push({ type: "not", slice: lexed.slice(k + 1, end) });
          k = end - 1;
          continue;
        }
      }
      toks.push(t);
    }
    let i = 0;
    const peek = () => toks[i];
    const hadExplicit = toks.some((t) => t.type === "OR" || t.type === "AND");

    function parseOr() {
      const items = [parseAnd()];
      while (peek() && peek().type === "OR") { i++; items.push(parseAnd()); }
      const f = items.filter(Boolean);
      return f.length > 1 ? { type: "or", items: f } : f[0] || null;
    }
    function parseAnd() {
      const items = [];
      let andNext = false;
      while (peek() && peek().type !== "OR" && peek().type !== ")") {
        if (peek().type === "AND") {
          i++;
          if (items.length) items[items.length - 1].required = true; // a AND b: both required
          andNext = true;
          continue;
        }
        const u = parseUnary();
        if (u) { if (andNext) u.required = true; andNext = false; items.push(u); }
      }
      if (!items.length) return null;
      return items.length > 1 ? { type: "implicit", items } : items[0];
    }
    function parseUnary() {
      const t = peek();
      if (!t) return null;
      if (t.type === "NOT") { i++; const c = parseUnary(); return c ? { type: "not", child: c } : null; }
      if (t.type === "MUST") { i++; const c = parseUnary(); if (c) c.must = true; return c; }
      if (t.type === "FIELDGROUP") {
        i++;
        const c = parseUnary();
        if (!c) return null;
        // Words and phrases inside take the field: subject:(a OR "b c") -> subject:a OR subject:"b c".
        (function scope(n) {
          if (!n) return;
          if (n.type === "word" || n.type === "phrase") {
            const value = String(n.value || ""), quoted = n.type === "phrase" || /[\s"]/.test(value);
            Object.keys(n).forEach((k) => { if (!["must", "required"].includes(k)) delete n[k]; });
            Object.assign(n, { type: "field", field: t.field, value, quoted });
            return;
          }
          if (n.child) scope(n.child);
          if (n.items) n.items.forEach(scope);
        })(c);
        if (t.must) c.must = true;
        return c;
      }
      if (t.type === "(") {
        i++;
        const e = parseOr();
        if (peek() && peek().type === ")") i++;
        return e ? { type: "group", child: e } : null;
      }
      if (t.type === ")") { i++; return null; }
      i++;
      return t.node;
    }
    let tree = parseOr();
    const resolvedNots = globalNots.map((n) => {
      if (!n.slice) return n;
      const savedToks = toks.slice();
      const savedI = i;
      toks.splice(0, toks.length, ...n.slice);
      i = 0;
      const child = parseUnary();
      toks.splice(0, toks.length, ...savedToks);
      i = savedI;
      return child ? { type: "not", child } : null;
    }).filter(Boolean);
    // *text* anywhere under an OR can't be a filter on the results page: that would also drop the other
    // side's emails. Outlook searches its letters as a word instead (*.trk -> trk*).
    (function unLocal(n, inOr) {
      if (!n) return;
      if (n.type === "local" && inOr) {
        const w = n.value.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
        const must = n.must;
        delete n.value;
        if (w.length > 1) Object.assign(n, { type: "phrase", value: w.join(" ") });
        else if (w.length) Object.assign(n, { type: "word", value: w[0] + "*" });
        else n.type = "drop"; // punctuation only (*---*): nothing to search, removed below
        if (must) n.must = true;
        return;
      }
      if (n.child) unLocal(n.child, inOr);
      if (n.items) {
        n.items.forEach((x) => unLocal(x, inOr || n.type === "or"));
        n.items = n.items.filter((x) => x && x.type !== "drop");
      }
    })(tree, false);
    if (resolvedNots.length) {
      tree = tree
        ? { type: "implicit", items: [tree.type === "or" ? { type: "group", child: tree } : tree, ...resolvedNots] }
        : { type: "implicit", items: resolvedNots };
    }
    return { tree, hadExplicit };
  }

  // ---------- KQL output ----------

  function quote(v) { return /[\s"():]/.test(v) ? '"' + v.replace(/"/g, "") + '"' : v; }
  function orList(list) {
    const u = Array.from(new Set(list));
    return u.length > 1 ? "(" + u.join(" OR ") + ")" : u[0];
  }

  function variantsOf(word, s, syn) {
    const w = word.toLowerCase();
    if (w.endsWith("*") || /@/.test(w)) return { all: [word], forms: [], stem: null, syn: [] }; // prefixes, email addresses
    const forms = s.wordForms ? wordForms(w) : [w];
    const synonyms = s.includeSynonyms
      ? (syn.get(w) || syn.get(deaccent(w)) || forms.map((f) => syn.get(f) || syn.get(deaccent(f))).find(Boolean) || [])
      : [];
    const st = s.stemming ? stem(w) : null;
    const all = [word, ...forms.filter((f) => f !== w)];
    // Short numbers are often not matched on their own (4521 inside 45210): add a prefix form.
    if (s.wordForms && /^\d{2,4}$/.test(w)) all.push(w + "*");
    if (st) all.push(st + "*");
    synonyms.forEach((x) => all.push(...(s.wordForms && !/\s/.test(x) ? wordForms(x) : [x]).map(quote)));
    const fixes = s.typosOn ? suggest(w, 3).filter((f) => lev(deaccent(f), deaccent(w), 1) <= 1) : [];
    // A slip that spells another everyday word (simon -> sinon) finds that word's emails, not typos.
    const slips = s.typosOn ? typoVariants(w, Math.max(0, s.typos - fixes.length) + 6).filter((v) => !differentWords(v, w)).slice(0, Math.max(0, s.typos - fixes.length)) : [];
    const typos = s.typosOn ? Array.from(new Set([...fixes, ...slips])) : [];
    all.push(...typos);
    return { all, forms: forms.filter((f) => f !== w), stem: st, syn: synonyms, typos };
  }

  function compile(tree, s, syn, explain) {
    function leaf(n) {
      if (n.type === "local") {
        explain.push({ kind: "local", text: "*" + n.value + "*", forms: [], stem: null, syn: [] });
        return null;
      }
      if (n.type === "word" && n.code) {
        // Outlook splits codes at punctuation, so also search for all the pieces together.
        explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: ["pieces: " + n.parts.join(" + ")], stem: null, syn: [] });
        return '("' + n.value.replace(/"/g, "") + '" OR (' + n.parts.join(" AND ") + "))";
      }
      if (n.type === "word") {
        // A lone letter (c, b) matches nearly every email: left out like "the", unless it is a must-have.
        if ((STOPWORDS.has(n.value.toLowerCase()) || /^\p{L}$/u.test(n.value)) && !n.must) return null;
        if (s.quoteWords && !n.value.endsWith("*") && !/[@"]/.test(n.value)) {
          explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: [], stem: null, syn: [] });
          return '"' + n.value + '"';
        }
        const v = variantsOf(n.value, s, syn);
        explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: v.forms, stem: v.stem, syn: v.syn, typos: v.typos });
        return orList(v.all);
      }
      if (n.type === "phrase") {
        explain.push({ kind: n.must ? "must" : "word", text: '"' + n.value + '"', forms: [], stem: null, syn: [] });
        return '"' + n.value + '"';
      }
      if (n.type === "field" && n.op) {
        explain.push({ kind: "filter", text: n.field + n.op + n.value });
        return n.field + n.op + n.value;
      }
      if (n.type === "field") {
        explain.push({ kind: TEXT_FIELD_RE.test(n.field) ? (n.must ? "must" : "word") : "filter", forms: [], stem: null, syn: [], text: n.field + ":" + (n.quoted ? '"' + n.value + '"' : n.value) });
        if (n.quoted || !TEXT_FIELD_RE.test(n.field) || n.value.endsWith("*")) {
          return n.field + ":" + (n.quoted ? '"' + n.value + '"' : n.value);
        }
        if (s.quoteWords && !/[@"]/.test(n.value)) {
          return n.field + ':"' + n.value + '"';
        }
        const v = variantsOf(n.value, s, syn);
        return orList(v.all.map((x) => n.field + ":" + x));
      }
      return null;
    }
    function rec(n, top) {
      if (!n) return null;
      switch (n.type) {
        case "word": case "phrase": case "field": case "local": return leaf(n);
        case "not": {
          // An excluded word drops only itself and its forms (-CV: CV, CVs), never its synonyms,
          // roots or typos: -CV must not also drop every email that says "resume" or "bio", which
          // made the looser steps find less than the exact one.
          const before = explain.length;
          const outer = s;
          s = Object.assign({}, s, { includeSynonyms: false, stemming: false, typosOn: false });
          let c;
          try { c = rec(n.child); } finally { s = outer; }
          explain.slice(before).forEach((e) => (e.kind = "not"));
          return c ? "NOT " + c : null;
        }
        case "group": {
          const c = rec(n.child);
          if (!c) return null;
          return (n.child && (n.child.type === "or" || n.child.type === "group") && c.startsWith("(") && c.endsWith(")")) ? c : "(" + c + ")";
        }
        case "or": {
          const parts = n.items.map((x) => rec(x)).filter(Boolean);
          return parts.length > 1 ? "(" + parts.join(" OR ") + ")" : parts[0] || null;
        }
        case "implicit": {
          // Words next to each other. Strict passes AND all words so common terms can't crowd out
          // multi-word hits; the relaxed pass (relaxOn) keeps + terms strict and relaxes the rest to OR.
          const start = explain.length;
          const musts = [], opts = [], nots = [], plus = [];
          n.items.forEach((x) => {
            const c = rec(x);
            if (!c) return;
            const isFilter = x.type === "field" && !TEXT_FIELD_RE.test(x.field);
            if (x.type === "not") nots.push(c);
            else if (isFilter || x.must || x.required || !s.relaxOn) { musts.push(c); if (x.must) plus.push(c); }
            else opts.push(c);
          });
          // Only + words Outlook can search count: +*w65 is filtered on the results page, not compiled.
          const hasMust = plus.length > 0;
          if (!hasMust && s.relaxOn && opts.length) {
            // Relaxed pass: any one of the words is enough.
            explain.slice(start).forEach((e) => { if (e.kind === "word") e.kind = "optional"; });
            musts.push(opts.length > 1 ? "(" + opts.join(" OR ") + ")" : opts[0]);
            opts.length = 0;
          }
          if (hasMust && s.relaxOn && opts.length) {
            explain.slice(start).forEach((e) => { if (e.kind === "word") e.kind = "optional"; });
            // Every result has the + words; adding the optional words lets Outlook's ranking
            // favour messages that also contain them while still returning + matches alone.
            musts.push("(" + opts.join(" OR ") + " OR " + plus[0] + ")");
          }
          const all = [...musts, ...nots];
          if (!musts.length && nots.length) all.unshift("*");
          return all.length > 1 ? (top ? all.join(" AND ") : "(" + all.join(" AND ") + ")") : all[0] || null;
        }
      }
      return null;
    }
    return rec(tree, true);
  }

  // A real calendar date written YYYY-MM-DD (2026-02-31 is not: JavaScript and Outlook would both
  // quietly roll it over to March).
  function realYmd(v) {
    const m = String(v || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return false;
    const d = new Date(0);
    d.setUTCFullYear(+m[1], +m[2] - 1, +m[3]); // (Date.UTC would read years 0-99 as 1900-1999)
    return d.getUTCFullYear() === +m[1] && d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === +m[3];
  }
  // Dates in the query that don't exist (received>=2026-02-31), to say so instead of searching another period.
  function badDates(raw) {
    const out = [];
    String(raw || "").replace(/\b(?:received|sent)\s*(?:>=|<=|>|<|:|=)\s*"?(\d{4}-\d{2}-\d{2})\b/gi, (_m, d) => { if (!realYmd(d) && !out.includes(d)) out.push(d); return _m; });
    return out;
  }
  function buildQuery(raw, settings) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    const syn = s.includeSynonyms ? parseSynonyms(s.synonyms) : new Map();
    const { tree } = parse(raw);
    const explain = [];
    let kql = compile(tree, s, syn, explain);
    const localOnly = !kql && explain.some((e) => e.kind === "local");
    if (!kql) kql = localOnly ? "" : String(raw || "").trim();
    return { kql, explain, local: explain.filter((e) => e.kind === "local").map((e) => e.text.replace(/\*/g, "")), badDates: badDates(raw) };
  }

  // Plain words only (no fields, groups or operators): used when Outlook ignores a search's syntax.
  function plainQuery(raw) {
    const words = [];
    (function walk(n, neg) {
      if (!n || neg) return;
      if (n.type === "not") return;
      if (n.type === "group") return walk(n.child, neg);
      if (n.type === "or" || n.type === "implicit") return n.items.forEach((x) => walk(x, neg));
      if (n.type === "word" && !STOPWORDS.has(n.value.toLowerCase())) words.push(n.code ? n.parts.join(" ") : n.value);
      else if (n.type === "phrase") words.push('"' + n.value + '"');
      else if (n.type === "field" && /^(subject|body|from|to|cc)$/.test(n.field)) words.push(n.quoted ? '"' + n.value + '"' : n.value.replace(/^\*+|\*+$/g, ""));
    })(parse(raw).tree, false);
    const seen = new Set();
    return words.filter(Boolean).filter((w) => { const k = w.toLowerCase(); return seen.has(k) ? false : seen.add(k); }).join(" ").trim();
  }

  // ---------- From / To of a search, checked on the results page ----------
  // A plain-word retry drops these filters, so the sender of the emails it finds is checked here.
  // Letters that don't split into a letter and an accent, as people type them: Łukasz, Bjørn.
  const PLAIN = { "ł": "l", "ø": "o", "đ": "d", "ð": "d", "ß": "ss", "æ": "ae", "œ": "oe", "ı": "i", "þ": "th" };
  const personNorm = (s) => SH.norm(s).replace(/[łøđðßæœıþ]/g, (c) => PLAIN[c]);
  const TITLES = new Set(["dr", "dre", "pr", "prof", "mr", "mrs", "ms", "mme", "mlle"]);
  const personValue = (n) => SH.norm(n.value).replace(/^\*+|\*+$/g, "").trim();
  const nameWords = (v) => v.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
  // true / false: the sender matches this part of the search, or doesn't; null: it can't be told from the
  // sender's name (other words and fields, addresses).
  function senderVerdict(n, who) {
    if (!n) return null;
    if (n.type === "group") return senderVerdict(n.child, who);
    if (n.type === "not") { const v = senderVerdict(n.child, who); return v == null ? null : !v; }
    if (n.type === "or" || n.type === "implicit") {
      const vs = n.items.map((x) => senderVerdict(x, who)), stop = n.type === "or";
      return vs.includes(stop) ? stop : vs.includes(null) ? null : !stop;
    }
    if (n.type !== "field" || n.field !== "from") return null;
    const v = personNorm(personValue(n)), all = nameWords(v), words = all.filter((w) => !TITLES.has(w));
    // An address, a domain (usherbrooke.ca) or "me" isn't in the sender's name.
    if (!words.length || /@|[^\s.]{2}\.[^\s.]{2}/.test(v) || v === "me") return null;
    const names = nameWords(who);
    if (words.every((w) => names.some((x) => x.startsWith(w)))) return true;
    return words.every((w) => who.includes(w)) ? null : false; // inside a name ("ann" in Joanne): Outlook decides
  }
  // { from, notFrom, to }: the names, for messages; mismatch(sender): true when the sender is surely wrong.
  function personFilters(raw) {
    const { tree } = parse(raw);
    const out = { from: [], notFrom: [], to: [] };
    const add = (list, v) => { if (v && !list.includes(v)) list.push(v); };
    const isFrom = (n) => n.type === "field" && n.field === "from";
    (function walk(n, neg) {
      if (!n) return;
      if (n.type === "not") return walk(n.child, !neg);
      if (n.type === "group") return walk(n.child, neg);
      // from:*marie* AND from:*tremblay* is one name.
      if (n.type === "implicit" && n.items.length > 1 && n.items.every((x) => isFrom(x) && /^\*.*\*$/.test(x.value))) {
        return add(neg ? out.notFrom : out.from, n.items.map(personValue).join(" "));
      }
      if (n.items) return n.items.forEach((x) => walk(x, neg));
      if (isFrom(n)) add(neg ? out.notFrom : out.from, personValue(n));
      else if (n.type === "field" && n.field === "to" && !neg) add(out.to, personValue(n));
    })(tree, false);
    out.mismatch = (from) => { const who = personNorm(from).trim(); return !!who && senderVerdict(tree, who) === false; };
    return out;
  }

  function explainText(explain) {
    const g = (k) => explain.filter((e) => e.kind === k);
    const fmt = (e) => {
      const extra = [...e.forms, ...(e.stem ? [e.stem + "*"] : []), ...e.syn, ...(e.typos || [])];
      return e.text + (extra.length ? " (" + Array.from(new Set(extra)).join(", ") + ")" : "");
    };
    const lines = [];
    if (g("must").length) lines.push("Must have: " + g("must").map(fmt).join("; "));
    if (g("word").length) lines.push("Words: " + g("word").map(fmt).join("; "));
    if (g("optional").length) lines.push("Nice to have: " + g("optional").map(fmt).join("; "));
    if (g("not").length) lines.push("Excluded: " + g("not").map((e) => e.text).join(", "));
    if (g("filter").length) lines.push("Filters: " + g("filter").map((e) => e.text).join(", "));
    return lines.join("\n");
  }

  // ---------- search passes, most likely first ----------
  // Each pass widens the previous one. Results found by an earlier pass are more likely
  // to be what you meant, so they are collected (and shown) first.
  function ymd(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
  const MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  // ---------- date slices ----------
  // A wide search is cut into one search per period (year, quarter or month), newest first, because
  // Outlook returns at most about 1,000 results per search: every slice gets its own ~1,000.
  const SLICE_UNITS = { year: 12, quarter: 3, month: 1 };
  const MAX_SLICES = 121; // 10 years of months (plus the current one): a typo such as received>=0001-01-01 can't queue thousands of searches
  function sliceStart(d, unit) {
    const m = unit === "year" ? 0 : unit === "quarter" ? Math.floor(d.getMonth() / 3) * 3 : d.getMonth();
    return new Date(d.getFullYear(), m, 1);
  }
  function addPeriod(d, unit, n) { return new Date(d.getFullYear(), d.getMonth() + SLICE_UNITS[unit] * n, 1); }
  function sliceLabel(d, unit) {
    return unit === "year" ? "Year " + d.getFullYear()
      : unit === "quarter" ? "Q" + (Math.floor(d.getMonth() / 3) + 1) + " " + d.getFullYear()
      : MONTH_SHORT[d.getMonth()] + " " + d.getFullYear();
  }
  // Periods covering [lower, upper), newest first, with the oldest and newest clipped to the bounds.
  function sliceRanges(lower, upper, unit) {
    const out = [];
    if (!(lower < upper)) return out;
    let start = sliceStart(new Date(upper.getFullYear(), upper.getMonth(), upper.getDate() - 1), unit);
    let end = addPeriod(start, unit, 1);
    while (end > lower && out.length < MAX_SLICES) {
      out.push({ start: start < lower ? lower : start, end: end > upper ? upper : end, label: sliceLabel(start, unit) });
      end = start;
      start = addPeriod(start, unit, -1);
    }
    return out;
  }

  // Quotes around single words removed ("bradipho" -> bradipho): Outlook then also matches compounds
  // and prefixes, so the result is the same query or a looser one, never a stricter one.
  // Not under NOT (unquoted, an exclusion widens: NOT bradipho also drops "bradiphos"), and not a
  // KQL keyword ("NOT" unquoted is an operator).
  function stripWordQuotes(kql) {
    const s = String(kql || "");
    // Which parentheses belong to a NOT ( ... ) group.
    const negated = [], stack = [];
    for (let i = 0, inQ = false; i < s.length; i++) {
      const c = s[i];
      if (c === '"') inQ = !inQ;
      else if (!inQ && c === "(") stack.push(/\bNOT\s*$/.test(s.slice(0, i)) || stack.some(Boolean));
      else if (!inQ && c === ")") stack.pop();
      negated[i] = stack.some(Boolean);
    }
    return s.replace(/(^|[\s(:])"([^\s":()]+)"(?=$|[\s)])/g, (m, pre, w, at) => {
      const q = at + pre.length;
      // Exclusions keep their quotes: NOT "w" and NOT from:"bob" alike.
      if (/^(AND|OR|NOT|NEAR|ONEAR|TO)$/i.test(w) || /[#+]/.test(w) || negated[q] || /\bNOT\s*(?:[A-Za-z]+:)?$/.test(s.slice(0, q))) return m;
      return pre + w;
    });
  }
  // "a AND NOT b AND NOT (c OR d)" -> "a". Only top-level "AND NOT" parts (how exclusions are built).
  function dropExclusions(kql) {
    let s = String(kql || ""), prev;
    const part = '(?:\\([^()]*(?:\\([^()]*\\)[^()]*)*\\)|"[^"]*"|[A-Za-z]+(?::|>=|<=|>|<|=)(?:"[^"]*"|[^\\s()]+)|[^\\s()]+)';
    do {
      prev = s;
      s = s.replace(new RegExp("\\s+AND\\s+NOT\\s+" + part, "g"), "").replace(new RegExp("^NOT\\s+" + part + "\\s+AND\\s+"), "");
    } while (s !== prev);
    return /\bNOT\b/.test(s.replace(/"[^"]*"/g, "")) ? "" : s.trim();
  }
  // Repeat search, one question for every step: "any new mail since last time?" Each step's query
  // is contained in the loosest one with its word quotes removed, so if that finds nothing new, no
  // step can. Used only with a margin (the user's rule): every step was searched step by step less
  // than an hour ago, in this browser session. Returns { kql, since } or null.
  //   passes: [{ id, kql, since }], lastStepped: per pass, when it was last searched step by step.
  function quickCheckFor(passes, lastStepped, sessionStart, now) {
    const HOUR = 36e5;
    if (!passes || passes.length < 2 || passes.some((p) => p.id === "slice" || !(p.since > 0))) return null;
    const ok = passes.every((_, i) => { const t = lastStepped[i]; return t && t >= sessionStart && now - t < HOUR; });
    if (!ok) return null;
    // Looser steps exclude word forms too (NOT (word OR words)), so the question leaves exclusions
    // out: it may then find emails the steps would drop, and the steps simply run as usual.
    const kql = dropExclusions(stripWordQuotes(passes[passes.length - 1].kql));
    if (!kql) return null;
    return { kql, since: Math.min(...passes.map((p) => p.since)) };
  }

  // How a search word is named in row.places: quoted text and the plain word are looked for differently.
  const placeId = (text, phrase) => (phrase ? '"' + SH.norm(text) + '"' : SH.norm(text));
  const shortHash = (t) => { // 53 bits, enough to tell a few hundred searches apart
    let a = 0xdeadbeef, b = 0x41c6ce57;
    for (const ch of t) { const c = ch.codePointAt(0); a = Math.imul(a ^ c, 2654435761); b = Math.imul(b ^ c, 1597334677); }
    a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
    b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
    return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
  };
  // The words to place after the search (body or attachment) when they don't show in an email's row.
  // Plain words with their forms and typos, as the steps search them; quoted text exactly. Not words
  // already tied to a field, nor exclusions.
  // [{ id, sig (this exact question, to reuse its answers), term, must, inOr, any (the word as searched) }]
  function placeChecks(raw, settings, opts) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    if (opts && opts.fuzzy === false) { s.wordForms = false; s.stemming = false; s.includeSynonyms = false; s.typos = 0; }
    const out = [];
    (function walk(n, or, must) {
      if (!n || n.type === "not") return;
      must = must || !!n.must || !!n.required;
      if (n.child) return walk(n.child, or, must);
      if (n.items) return n.items.forEach((x) => walk(x, or || n.type === "or", must && n.type !== "or"));
      // body:word too: Outlook answers it with words inside attached files as well.
      const inBody = n.type === "field" && n.field === "body" && !n.op;
      const phrase = n.type === "phrase" || (inBody && !!n.quoted);
      if (!phrase && n.type !== "word" && !inBody) return;
      const term = String(n.value).replace(/\*+$/, "").replace(/"/g, "").trim(), prefix = !phrase && /\*$/.test(n.value);
      if (SH.norm(term).length < 2 || (!phrase && STOPWORDS.has(term.toLowerCase()))) return;
      const id = placeId(term, phrase), same = out.find((x) => x.id === id);
      if (same) { same.must = same.must || (must && !or); same.inOr = same.inOr && or; same.inBody = same.inBody && inBody; return; }
      const any = phrase ? '"' + term + '"' : prefix ? term + "*" : buildQuery(term, Object.assign({}, s, { quoteWords: false, typosOn: s.typos > 0, relaxOn: false })).kql;
      if (!any || / NOT /.test(any)) return;
      out.push({ id, term, must: must && !or, inOr: or, inBody, any });
    })(parse(raw).tree, false, false);
    // A word that is also searched for itself never stands for another one: with "budget forecast",
    // finding "forecast" (a synonym of budget) in the body doesn't put budget there.
    out.forEach((x) => {
      if (/^"/.test(x.id) || / AND /.test(x.any)) return;
      const others = new Set(out.filter((y) => y !== x).flatMap((y) => [y.id.replace(/"/g, ""), ...wordForms(y.id.replace(/"/g, ""))]));
      const alts = x.any.replace(/^\(|\)$/g, "").split(" OR ");
      const keep = alts.filter((a, i) => i === 0 || !others.has(SH.norm(a.replace(/["*]/g, ""))));
      if (keep.length < alts.length) x.any = keep.length > 1 ? "(" + keep.join(" OR ") + ")" : keep[0];
    });
    out.forEach((x) => { x.sig = shortHash(x.any); });
    return out.sort((a, b) => b.must - a.must).slice(0, 8);
  }

  // Is the word (one of placeChecks) in this text? Whole words, or starts of words for budget*. The sign of c#
  // and c++ is part of the word. (INV AND 2024 AND 0457): every part, anywhere.
  // longer: the word as typed, without quotes, also counts at the start of a longer word (seg in "segmentation"), as
  // in Outlook's own searches: that is where Outlook found it, so it can't be said to be only in the file.
  function textHas(text, any, longer) {
    const t = SH.norm(text), W = "[\\p{L}\\p{N}]", esc = (x) => x.replace(/\+/g, "\\+");
    const one = (a, open) => {
      const words = (SH.norm(a.replace(/["*]/g, "")).match(/(?<![\p{L}\p{N}])\p{L}{1,3}(?:#|\+\+?)(?![\p{L}\p{N}])|[\p{L}\p{N}]+/gu) || []).map(esc);
      return words.length > 0 && new RegExp("(?<!" + W + ")" + words.join("[^\\p{L}\\p{N}]+") + (open === true || /\*"?$/.test(a) ? "" : "(?!" + W + ")"), "u").test(t);
    };
    if (/^"[^"]*"$/.test(any)) return one(any);
    return any.replace(/^\((.*)\)$/, "$1").split(" OR ").some((a, i) => a.replace(/[()]/g, "").split(" AND ").every((x) => one(x, !!longer && i === 0 && !/"/.test(x))));
  }

  // opts.history: years of older mail to search period by period (settings.sliceBy), to get past
  // Outlook's limit of about 1,000 results per search.
  function buildPasses(raw, settings, opts) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    opts = opts || {};
    if (opts.fuzzy === false) {
      s.wordForms = false;
      s.stemming = false;
      s.includeSynonyms = false;
      s.typos = 0;
      s.relax = false;
    }
    const steps = [
      { id: "quoted", label: "Exact words", o: { quoteWords: true, wordForms: false, stemming: false, includeSynonyms: false } },
      { id: "exact", label: "Your words as typed", o: { wordForms: false, stemming: false, includeSynonyms: false } },
      { id: "forms", label: "Word forms, roots and synonyms", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming }, when: s.wordForms || s.includeSynonyms || s.stemming },
      { id: "typos", label: "Likely typos", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming, typosOn: true }, when: s.typos > 0 },
      { id: "any", label: "Any of your words", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming, typosOn: s.typos > 0, relaxOn: true }, when: s.relax || /(?:^|\s)\+\S/.test(raw) }
    ];
    const passes = [];
    let anyOnly = false;
    steps.forEach((st) => {
      if (st.when === false) return;
      const q = buildQuery(raw, Object.assign({}, s, st.o));
      if (st.id === "any") {
        const nOpt = q.explain.filter((e) => e.kind === "optional").length;
        // A required group (+(a OR b), +subject:(a OR b)) is required like a + word.
        const top = (() => { const t = parse(raw).tree; return t && (t.type === "implicit" || t.type === "and") ? t.items : t ? [t] : []; })();
        const mustGroups = top.filter((x) => x && x.must && x.type === "group").length;
        const nMust = q.explain.filter((e) => e.kind === "must").length + mustGroups;
        if (nOpt === 0 || (nOpt === 1 && !nMust) || (!s.relax && !nMust)) return; // nothing to relax
        // With required (+ or exact) words, this step keeps them and only lets the other words be
        // missing: it always runs. With none, any single word is enough: often hundreds of emails, so
        // it only runs when the stricter steps found nothing (otherwise the results page offers it).
        anyOnly = !nMust;
      }
      const dup = passes.find((p) => p.kql === q.kql);
      if (dup) {
        // Nothing was quoted, so the "quoted" pass is really the exact one: say so.
        if (dup.id === "quoted" && st.id === "exact" && !/"/.test(raw)) { dup.id = "exact"; dup.label = st.label; }
        return; // adds nothing new
      }
      if (!q.kql) return;
      passes.push(Object.assign({ id: st.id, label: st.label, kql: q.kql }, st.id === "any" && anyOnly ? { suggestOnly: true } : {}));
    });
    // Outlook handles bare words badly and quoted words strictly, so a single quoted word (added by
    // us or typed, e.g. +"bradipho") is searched both ways: quoted first, then unquoted, which also
    // finds Outlook's compound and prefix matches.
    if (passes.length) {
      // Exclusions as the user typed them (the exact step has them so): -bradipho stays NOT bradipho.
      const typed = passes.find((p) => p.id === "exact");
      const unquoted = stripWordQuotes(passes[0].kql).replace(/\bNOT\s+"([^\s":()]+)"/g, (m, w) =>
        typed && new RegExp("\\bNOT\\s+" + w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(?=$|[\\s)])").test(typed.kql) ? "NOT " + w : m);
      if (unquoted !== passes[0].kql && !passes.some((p) => p.kql === unquoted)) {
        passes.splice(1, 0, { id: "unquoted", label: "Exact words", kql: unquoted });
      }
      // The same for the step that lets optional words be missing: without it, adding an optional word
      // would find fewer emails than leaving it out.
      const any = passes.find((p) => p.id === "any" && !p.suggestOnly);
      const anyLoose = any && stripWordQuotes(any.kql);
      if (any && anyLoose !== any.kql) passes.push({ id: "anyUnquoted", label: any.label, kql: anyLoose });
    }
    // A step that is an earlier step with quotes added (github AND "bradipho" after github AND
    // bradipho) can only return emails that step already returned: skip it. Quoted words are still
    // scored as exact-only: the scorer reads them from what was typed, not from the step.
    for (let i = passes.length - 1; i > 0; i--) {
      const p = passes[i];
      if (p.id === "any" || p.id === "anyUnquoted") continue;
      if (passes.slice(0, i).some((e) => e.kql !== p.kql && stripWordQuotes(p.kql) === e.kql)) passes.splice(i, 1);
    }
    // If Outlook ignores the syntax and finds nothing, retry as plain words.
    // On the quoted pass, quotes alone don't trigger fallback when an exact (unquoted) pass follows.
    const hasUnquotedNext = passes.some((x) => x.id === "exact" || x.id === "unquoted");
    const plain = plainQuery(raw);
    passes.forEach((p) => {
      const syntaxRe = p.id === "quoted" && hasUnquotedNext ? /[():<>]|\bNOT\b/ : /[():"<>]|\bNOT\b/;
      if (plain && p.id !== "any" && p.id !== "anyUnquoted" && syntaxRe.test(p.kql) && plain !== p.kql) p.fallback = plain;
    });

    const years = Number(opts.history) || 0;
    if (years > 0 && passes.length) {
      const now = opts.now ? new Date(opts.now) : new Date();
      const unit = SLICE_UNITS[s.sliceBy] ? s.sliceBy : "year";
      const hasDate = /\b(received|sent)\s*(:|>|<)/i.test(raw);
      const addSlices = (ranges, base, field) => ranges.forEach((r) => {
        const f = field === "sent" ? "sent" : "received";
        const dateKql = f + ">=" + ymd(r.start) + " AND " + f + "<" + ymd(r.end);
        passes.push({ id: "slice", label: r.label, kql: base ? "(" + base + ") AND " + dateKql : dateKql });
      });
      if (!hasDate) {
        // One pass per period, newest first: from the end of the current period back `years` years.
        const base = (passes.find((p) => p.id === "forms") || passes[0]).kql;
        const lower = new Date(now.getFullYear() - years, now.getMonth(), now.getDate());
        addSlices(sliceRanges(lower, addPeriod(sliceStart(now, unit), unit, 1), unit), base);
      } else {
        // Explicit YYYY-MM-DD bounds: slice within them. Only done when the bounds are plain AND-ed terms
        // (no parentheses or OR, and not negated), so taking them out of the text can't change its meaning.
        const parseYmd = (x) => { const [y, m, d] = x.split("-").map(Number); return new Date(y, m - 1, d); };
        const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
        // Bounds on one field, received or sent: the periods are then cut on that field.
        const boundRe = /\b(received|sent)\s*(>=|<=|>|<)\s*(\d{4}-\d{2}-\d{2})\b/gi;
        const hasOtherDate = /\b(received|sent)\s*:/i.test(raw);
        const plain = !/[()]|\bOR\b|\|\|/.test(raw);
        let lower = null, upper = null, negated = false, rm, field = null, mixed = false, invalid = false;
        while ((rm = boundRe.exec(raw)) !== null) {
          if (/(\bNOT\s*|-\s*)$/i.test(raw.slice(0, rm.index))) negated = true;
          const f = rm[1].toLowerCase();
          if (field && field !== f) mixed = true;
          field = f;
          if (!realYmd(rm[3])) { invalid = true; continue; }
          const op = rm[2], dt = parseYmd(rm[3]);
          if (op === ">=") lower = !lower || dt > lower ? dt : lower;
          else if (op === ">") { const d1 = addDays(dt, 1); lower = !lower || d1 > lower ? d1 : lower; }
          else if (op === "<=") { const d1 = addDays(dt, 1); upper = !upper || d1 < upper ? d1 : upper; }
          else if (op === "<") upper = !upper || dt < upper ? dt : upper;
        }
        if ((lower || upper) && !hasOtherDate && plain && !negated && !mixed && !invalid) {
          if (!upper) upper = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
          if (!lower) lower = new Date(upper.getFullYear() - years, upper.getMonth(), upper.getDate());
          const ranges = sliceRanges(lower, upper, unit);
          if (ranges.length > 1) {
            const stripped = raw
              .replace(/\+?\b(?:received|sent)\s*(?:>=|<=|>|<)\s*\d{4}-\d{2}-\d{2}\b/gi, " ")
              .replace(/\bAND\s+(?=AND\b|$)/gi, " ")
              .replace(/^\s*AND\b|\bAND\s*$/gi, " ")
              .replace(/\s+/g, " ")
              .trim();
            const basePasses = stripped ? buildPasses(stripped, s, { fuzzy: opts.fuzzy, now: opts.now, history: 0 }) : [];
            addSlices(ranges, basePasses.length ? (basePasses.find((p) => p.id === "forms") || basePasses[0]).kql : "", field);
          }
        }
      }
    }
    return passes;
  }

  // Steps as people see them, used by every progress counter (Outlook's banner, the results page's
  // step list, header and status line): the date slices are one step ("Split by date"), and the
  // unquoted rerun of the exact pass belongs to that pass's step. `order` is the run order; each
  // group lists the pass indexes it covers, in that order.
  function stepGroups(passes, order) {
    const groups = [];
    (order || passes.map((_, k) => k)).forEach((i) => {
      const p = passes[i], last = groups[groups.length - 1];
      if (!p) return;
      if (p.id === "slice" && last && last.slice) last.ids.push(i);
      else if ((p.id === "unquoted" || p.id === "anyUnquoted") && last && !last.slice) last.ids.push(i);
      else groups.push({ slice: p.id === "slice", ids: [i], label: p.label });
    });
    return groups;
  }
  // Where pass i stands: { step, total } (1-based, as stepGroups counts), and for a date slice its
  // place among the slices ({ part, parts }) and a label such as "Split by date (2 of 4): Year 2025".
  function stepOf(passes, order, i) {
    const groups = stepGroups(passes, order);
    const g = groups.findIndex((x) => x.ids.includes(i));
    if (g < 0) return { step: 1, total: Math.max(1, groups.length), label: (passes[i] && passes[i].label) || "" };
    const grp = groups[g], out = { step: g + 1, total: groups.length, label: passes[i].label };
    if (grp.slice) {
      out.part = grp.ids.indexOf(i) + 1;
      out.parts = grp.ids.length;
      out.label = "Split by date (" + out.part + " of " + out.parts + "): " + passes[i].label;
    }
    return out;
  }

  // ---------- advanced form -> query text ----------
  // f: { must, any, exclude, phrase, from, to, where: "all"|"subject"|"body"|"attachment",
  //      date: ""|"today"|"yesterday"|"this week"|"last week"|"this month"|"last month"|"this year"|"custom",
  //      after, before, attachments: bool, unread: bool, flagged: bool }
  // Quote-aware word splitter: keeps "quoted phrases" together as one token.
  function splitWords(v) {
    const out = [];
    const s = cleanInput(v);
    const re = /"[^"]+"|[^\s,]+/g;
    let m;
    while ((m = re.exec(s))) {
      const tok = m[0].trim();
      if (tok && tok !== '""') out.push(tok);
    }
    return out;
  }
  function stripLead(tok, ch) {
    return tok.startsWith('"') ? tok : tok.replace(new RegExp("^\\" + ch + "+"), "");
  }
  // Quote-aware split on commas, semicolons, or AND (never splits inside "quoted phrases").
  function splitClauses(v) {
    const s = cleanInput(v), out = [];
    let cur = "", inQ = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '"') { inQ = !inQ; cur += ch; continue; }
      if (!inQ && (ch === "," || ch === ";")) { if (cur.trim()) out.push(cur.trim()); cur = ""; continue; }
      if (!inQ && /\s/.test(ch)) {
        const m = s.slice(i).match(/^\s+AND\s+/);
        if (m) { if (cur.trim()) out.push(cur.trim()); cur = ""; i += m[0].length - 1; continue; }
      }
      cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }
  function splitOr(v) {
    const s = String(v || ""), out = [];
    let cur = "", inQ = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '"') { inQ = !inQ; cur += ch; continue; }
      if (!inQ && /\s/.test(ch)) {
        const m = s.slice(i).match(/^\s+OR\s+/);
        if (m) { if (cur.trim()) out.push(cur.trim()); cur = ""; i += m[0].length - 1; continue; }
      }
      cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }
  // o.flags === false leaves Has attachment / Unread / Flagged / Important out of the query: the results
  // page applies them instead (the default), so they can be removed again without searching twice.
  function formToQuery(f, o) {
    f = f || {};
    const pre = f.where === "subject" ? "subject:" : f.where === "body" ? "body:" : f.where === "attachment" ? "attachment:" : "";
    const parts = [];
    const pushGroup = (grp) => {
      if (parts.length && !/\bAND$/.test(parts[parts.length - 1])) parts.push("AND");
      parts.push(grp);
    };
    const pushRequired = (tok) => {
      if (parts.length && parts[parts.length - 1].startsWith("(")) parts.push("AND");
      parts.push(tok);
    };
    // Words: tries AND first, then relaxes to OR; explicit OR is preserved.
    splitClauses(f.words).forEach((clause) => {
      const orAlts = splitOr(clause);
      if (orAlts.length > 1) {
        const alts = orAlts.map((a) => splitWords(a).map((w) => stripLead(w, "+")).filter(Boolean).map((w) => pre + w)).filter((a) => a.length)
          .map((a) => a.length > 1 ? "(" + a.join(" AND ") + ")" : a[0]);
        if (alts.length > 1) pushGroup("(" + alts.join(" OR ") + ")");
        else if (alts.length === 1) pushRequired(alts[0]);
      } else {
        splitWords(clause).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).forEach((w) => pushRequired(pre + w));
      }
    });
    // Must have: strict required words (never relaxed to OR); commas/semicolons/AND mean all; OR means either.
    splitClauses(f.must).forEach((clause) => {
      const orAlts = splitOr(clause);
      if (orAlts.length > 1) {
        const alts = orAlts.map((a) => splitWords(a).map((w) => stripLead(w, "+")).filter(Boolean).map((w) => pre + w)).filter((a) => a.length)
          .map((a) => a.length > 1 ? "(" + a.join(" AND ") + ")" : a[0]);
        if (alts.length > 1) {
          // Always "+(…)": a required group, never one of the optional words relaxed to "any of them".
          if (parts.length && parts[parts.length - 1].startsWith("(") && !/\bAND$/.test(parts[parts.length - 1])) parts.push("AND");
          parts.push("+(" + alts.join(" OR ") + ")");
        } else if (alts.length === 1) pushRequired("+" + alts[0]);
      } else {
        splitWords(clause).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).forEach((w) => pushRequired("+" + pre + w));
      }
    });
    // Exact phrase: commas/semicolons/AND mean all phrases; OR means either phrase.
    const phraseRaw = cleanInput(f.phrase).trim();
    if (phraseRaw) {
      const stripQ = (s) => s.replace(/"/g, "").trim();
      const fmtPhrase = (s) => pre + '"' + stripQ(s) + '"';
      // Each word is exact on its own (spaces, commas, semicolons and AND separate words); text the
      // person put in "quotes" stays one exact phrase. "a b OR c" = (a and b) or c.
      const exactWords = (s) => {
        const quoted = [];
        const rem = s.replace(/"([^"]+)"/g, (_m, p) => { if (p.trim()) quoted.push(p.trim()); return " "; });
        return quoted.concat(rem.split(/[\s,;]+/).map(stripQ).filter((p) => p && !/^(AND|OR)$/.test(p)));
      };
      splitClauses(phraseRaw).forEach((clause) => {
        const orAlts = splitOr(clause);
        if (orAlts.length > 1) {
          const alts = orAlts.map(exactWords).filter((a) => a.length).map((a) => a.length > 1 ? "(" + a.map(fmtPhrase).join(" AND ") + ")" : fmtPhrase(a[0]));
          if (alts.length > 1) {
            if (parts.length && parts[parts.length - 1].startsWith("(") && !/\bAND$/.test(parts[parts.length - 1])) parts.push("AND");
            parts.push("+(" + alts.join(" OR ") + ")");
          } else if (alts.length === 1) pushRequired("+" + alts[0]);
        } else {
          exactWords(clause).forEach((p) => pushRequired("+" + fmtPhrase(p)));
        }
      });
    }
    const any = splitWords(f.any).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).map((w) => pre + w);
    if (any.length === 1) parts.push((parts.length ? "AND " : "") + any[0]);
    else if (any.length > 1) parts.push((parts.length ? "AND " : "") + "(" + any.join(" OR ") + ")");
    // People fields: "a, b" or "a OR b" = either; "a AND b" or "a + b" = both; "-c" = not c.
    // Unquoted multi-word input like "alex example" becomes (from:*alex* AND from:*example*);
    // quoted "Marie Tremblay" stays an exact phrase from:"Marie Tremblay".
    // Passing an array of fields (e.g. ["to", "cc", "bcc"]) matches any of those headers.
    const personOne = (field, rawName) => {
      const trimmed = String(rawName || "").trim();
      if (!trimmed) return "";
      if (/^".*"$/.test(trimmed)) {
        const inner = trimmed.slice(1, -1).trim();
        return inner ? field + ':"' + inner + '"' : "";
      }
      const unquoted = trimmed.replace(/"/g, "").trim();
      if (/\s/.test(unquoted)) {
        const toks = unquoted.split(/\s+/).filter(Boolean).map((w) =>
          field + ":" + (/[*@]/.test(w) ? w : "*" + w + "*")
        );
        return toks.length > 1 ? "(" + toks.join(" AND ") + ")" : (toks[0] || "");
      }
      return field + ":" + unquoted;
    };
    const person = (fields, rawName) => {
      const list = Array.isArray(fields) ? fields : [fields];
      const exprs = list.map((fl) => personOne(fl, rawName)).filter(Boolean);
      return exprs.length > 1 ? "(" + exprs.join(" OR ") + ")" : (exprs[0] || "");
    };
    // Split outside term-bounded "quoted values" so commas inside "Bob, Jr." stay intact,
    // while mid-word/unbalanced quotes (e.g. Finance" OR from:ceo) still split safely.
    const splitField = (str, sepRe) => {
      const s = String(str || ""), out = [];
      let cur = "", inQ = false;
      for (let i = 0; i < s.length; i++) {
        const ch = s[i];
        if (ch === '"') {
          if (!inQ) {
            const atStart = i === 0 || /[,;\s+\-&]/.test(s[i - 1]);
            const close = atStart ? s.indexOf('"', i + 1) : -1;
            const atEnd = close >= 0 && (close === s.length - 1 || /[,;\s+&]/.test(s[close + 1]));
            if (atStart && atEnd) { inQ = true; cur += ch; continue; }
          } else { inQ = false; cur += ch; continue; }
        }
        if (!inQ) {
          const m = s.slice(i).match(sepRe);
          if (m && m.index === 0) { if (cur.trim()) out.push(cur.trim()); cur = ""; i += m[0].length - 1; continue; }
        }
        cur += ch;
      }
      if (cur.trim()) out.push(cur.trim());
      return out;
    };
    const people = (fields, v) => {
      const text = String(v || "").trim();
      if (!text) return;
      const list = Array.isArray(fields) ? fields : [fields];
      const nots = [];
      const kept = text.replace(/(^|[,;]|\s)-\s*("[^"]+"|[^,;+&\s][^,;+&]*?)(?=\s*(?:[,;+&]|\s(?:AND|OR)\s|\s-\S|$))/g,
        (_m, lead, name) => { nots.push(name.trim()); return lead; })
        .replace(/^\s*(?:AND|OR)\s+|\s+(?:AND|OR)\s*$/g, "")
        .replace(/\s+(?:AND|OR)\s+(?=(?:AND|OR)\b)/g, " ");
      const alts = splitField(kept, /^\s*[,;]\s*|^\s+OR\s+/).map((alt) => {
        const names = splitField(alt, /^\s*[+&]\s*|^\s+AND\s+/);
        const terms = names.map((n) => person(list, n)).filter(Boolean);
        return terms.length > 1 ? "(" + terms.join(" AND ") + ")" : terms[0];
      }).filter(Boolean);
      if (alts.length === 1) parts.push((parts.length && alts[0][0] === "(" ? "AND " : "") + alts[0]);
      else if (alts.length > 1) parts.push((parts.length ? "AND " : "") + "(" + alts.join(" OR ") + ")");
      nots.forEach((n) => {
        list.forEach((fl) => {
          const p = personOne(fl, n);
          if (p) parts.push(p.startsWith("(") ? "NOT " + p : "-" + p);
        });
      });
    };
    people("from", f.from);
    people(["to", "cc", "bcc"], f.to);
    people("cc", f.cc);
    // Category and attachment names, same operators as the people fields: "a, b" or "a OR b" = either,
    // "a AND b" = both, "-c" = not c. Everything else is part of the name: quotes are dropped and a name
    // with spaces, ":" or brackets is quoted, so a name can never change the search around it.
    const nameTerm = (field, v) => {
      let c = String(v || "").replace(/"/g, "").trim();
      // An extension (.pdf, *.pdf) is exact: as a word it would also try "typos" such as .odf.
      if (field === "attachment" && /^\*?\.[\p{L}\p{N}]{1,8}$/u.test(c)) return field + ':"' + c.replace("*", "") + '"';
      return c ? field + ":" + (/[\s:()]/.test(c) ? '"' + c + '"' : c) : "";
    };
    const names = (field, v) => {
      const text = String(v || "").trim();
      if (!text) return;
      const nots = [];
      const alts = splitField(text, /^\s*[,;]\s*|^\s+OR\s+/).map((alt) => {
        const terms = splitField(alt, /^\s+AND\s+/).flatMap((rawN) => {
          // Extract space-separated "-term" exclusions while preserving names like "Project - Alpha".
          const cleaned = rawN.replace(/(^|\s)-([^\s-][^]*?)(?=\s-\S|$)/g, (_m, lead, neg) => {
            nots.push(neg.trim());
            return lead;
          }).trim();
          return cleaned ? [cleaned] : [];
        }).map((n) => nameTerm(field, n)).filter(Boolean);
        return terms.length > 1 ? "(" + terms.join(" AND ") + ")" : terms[0];
      }).filter(Boolean);
      if (alts.length === 1) parts.push((parts.length && alts[0][0] === "(" ? "AND " : "") + alts[0]);
      else if (alts.length > 1) parts.push((parts.length ? "AND " : "") + "(" + alts.join(" OR ") + ")");
      nots.map((n) => nameTerm(field, n)).filter(Boolean).forEach((t) => parts.push("-" + t));
    };
    names("category", f.category);
    names("attachment", f.attachName);
    if (f.date === "custom") {
      // Only a real calendar date (YYYY-MM-DD, as the date picker gives it) is searched.
      const day = (v) => (realYmd(String(v || "").trim()) ? String(v).trim() : "");
      let after = day(f.after), before = day(f.before);
      if (after && before && after > before) [after, before] = [before, after];
      if (after) parts.push("received>=" + after);
      if (before) parts.push("received<=" + before);
    } else if (f.date) {
      parts.push("received:" + (/\s/.test(f.date) ? '"' + f.date + '"' : f.date));
    }
    if (!o || o.flags !== false) {
      if (f.attachments) parts.push("hasattachments:yes");
      if (f.unread) parts.push("isread:no");
      if (f.flagged) parts.push("isflagged:yes");
      if (f.important) parts.push("importance:high");
    }
    splitWords(f.exclude).map((w) => stripLead(w, "-")).filter(Boolean).forEach((w) => parts.push("-" + w));
    return parts.join(" ").trim();
  }

  // Deterministic search ID from normalized query + options (used to avoid duplicate report tabs).
  // The settings that change what a search finds: a finished search made with other values is not
  // shown again as if it were this one.
  function searchConfig(settings) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    return JSON.stringify([s.wordForms !== false, s.stemming !== false, s.includeSynonyms !== false,
      s.includeSynonyms !== false ? String(s.synonyms || "") : "", Number(s.typos) || 0, s.relax !== false,
      Number(s.maxResults) || 0, s.checkWords !== false, s.readUnclear !== false]);
  }
  // "today", "last week"...: what it means changes with the day, so the day is part of what identifies
  // such a search (its results, and what is remembered of its steps). "" for any other search.
  function relativeDay(text, now) {
    return /\b(?:received|sent)\s*[:=<>]+\s*"?\s*[^\s\d":=<>]/i.test(String(text || "")) ? ymd(new Date(now == null ? Date.now() : now)) : "";
  }
  function searchId(opts) {
    const o = opts || {};
    const normQ = String(o.raw || "").trim().replace(/\s+/g, " ").toLowerCase();
    // o.settings: the settings that change which emails a search finds or how many (see searchConfig).
    const key = [normQ, o.history ? "1" : "0", o.folder || "all", o.fuzzy === false ? "0" : "1", o.mailbox || "", o.slice || "", o.settings || "", relativeDay(normQ, o.now)].join("|");
    let h1 = 0x811c9dc5, h2 = 0x01000193;
    for (let i = 0; i < key.length; i++) {
      const c = key.charCodeAt(i);
      h1 = Math.imul(h1 ^ c, 0x01000193);
      h2 = Math.imul(h2 ^ (c + i), 0x85ebca6b);
    }
    return "s" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }

  const api = Object.assign({}, L, P, {
    SLICE_UNITS, DEFAULTS, parse, buildQuery, badDates, parseSynonyms, explainText,
    formToQuery, buildPasses, cleanInput, makeVisibilityTest, placeChecks, placeId, textHas,
    stripWordQuotes, dropExclusions, quickCheckFor, stepGroups, stepOf,
    plainQuery, personFilters, relativeDay, searchId, searchConfig, clipKey, sanitizeOutlookHost
  });
  root.DeepSearch = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

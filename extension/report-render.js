// Pure DOM rendering helpers for the results page: step progress, chips, conversation folding, and grouped cards.
// Needs shared.js (DSShared), icons.js (DSIcons), query.js (DeepSearch), score.js (DeepScore).
(function (root) {
  "use strict";

  const el = root.DSShared.el;
  const fold = root.DSShared.norm;
  const ic = (name, attrs) => root.DSIcons.el(name, attrs);

  const PHASE = {
    start: () => "Getting ready",
    opening: () => "Opening Outlook in a background tab",
    connecting: () => "Connecting to Outlook",
    probe: () => "Checking for new mail since your last search",
    searching: () => "Outlook is searching",
    pass: (j) => "Step " + ((j.passStep != null ? j.passStep : j.passIndex || 0) + 1) + " of " + (j.passCount || 1) + " \u00b7 " + (j.passLabel || "") +
      " \u00b7 " + (j.count || 0) + " found",
    attach: (j) => "Checking attachments: " + (j.passLabel || "") + " \u00b7 " + (j.count || 0) + " found",
    read: (j) => "Opening emails to validate: " + (j.passLabel || "") + " \u00b7 " + (j.count || 0) + " found",
    words: (j) => "Checking the body: " + (j.passLabel || "") + " \u00b7 " + (j.count || 0) + " found",
    loading: (j) => "Collecting results: " + (j.count || 0) + " emails so far",
    scoring: (j) => "Scoring " + (j.count || 0) + " emails",
    done: (j) => "Done: " + (j.count || 0) + " emails"
  };

  function placesStepNode(job) {
    const p = job.places, active = /^(words|attach|read)$/.test(job.phase || "") && job.status === "running";
    if (!active && !p) return null;
    const count = active ? ({ attach: "attachments: ", read: "opening " }[job.phase] || "body: ") + (job.passLabel || "")
      : Object.values(p).map((x) => "\u201c" + x.term + "\u201d: " + ([[x.body, "in the body"], [x.attachment, "only in an attachment\u2019s name"], [x.file, "only in an attached file"], [x.unsure, "in the body or the attached file"], [x.none, "in neither"], [x.notBody, "not in the body"], [x.unknown, "not answered"]]
        .filter(([n]) => n).map(([n, t]) => n + " " + t).join(", ") || "nothing to check")).join(" \u00b7 ");
    return el("li", { class: active ? "active" : "done" }, [active ? el("span", { class: "spinner" }) : ic("checkCircle"),
      el("span", { text: "Body or attachment?", title: "For emails where a word doesn\u2019t show in the sender, subject or preview: asks Outlook if it is in the email\u2019s body and, if not, in its attachment." }),
      el("span", { class: "count", text: count })]);
  }

  function renderSteps(job, stepsEl) {
    const passes = job.passes || [];
    const counts = passes.map(() => 0);
    (job.rows || []).forEach((r) => { if (counts[r.pass] != null) counts[r.pass]++; });
    const ended = job.status === "done";
    const info0 = job.passInfo || {};
    const stateOf = (k) => info0[k] ? "done" : !ended && job.phase === "pass" && (job.passIndex || 0) === k ? "active" : "todo";
    const runOrder = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, k) => k);
    const lines = root.DeepSearch.stepGroups(passes, runOrder).map((g) => Object.assign(g, { count: g.ids.reduce((n, k) => n + counts[k], 0) }));
    const stepItems = lines.map((l) => {
      const states = [];
      l.ids.forEach((k) => states.push(stateOf(k)));
      const state = states.every((x) => x === "done") ? "done"
        : ended ? (states.some((x) => x === "done") ? "done" : "todo")
        : states.some((x) => x === "active") || states.some((x) => x === "done") ? "active" : "todo";
      const label = l.slice
        ? "Split by date" + (state === "active" ? " (" + (states.filter((x) => x === "done").length + 1) + " of " + states.length + ")" : "")
        : l.label;
      const iconNode = state === "done" ? ic("checkCircle") : state === "active" ? el("span", { class: "spinner" }) : ic("circle");
      let count = "";
      if (state === "todo") {
        if (ended) count = job.stoppedByUser ? "not run: stopped" : job.truncated ? "not run: reached limit" : "not run";
      } else {
        let seen = 0, skipped = 0, doneN = 0, unsure = 0, unneeded = 0, dupStop = 0, quick = 0, suggested = 0;
        l.ids.forEach((k) => {
          if (info0[k]) { doneN++; seen += info0[k].scanned || 0; if (info0[k].quick) quick++; if (info0[k].suggested) suggested++; if (info0[k].skipped) skipped++; if (info0[k].unneeded) unneeded++; if (info0[k].dupStop) dupStop++; else if (info0[k].complete === false && !info0[k].noResults) unsure++; }
        });
        const finished = doneN === l.ids.length;
        const already = Math.max(0, seen - l.count);
        if (quick && quick === doneN && finished) count = "nothing new since your last search";
        else if (suggested && suggested === doneN && finished) count = "not run: the steps above found your words";
        else if (unneeded && unneeded === doneN && finished) count = "not needed: no search came close to Outlook\u2019s 1,000 limit";
        else if (skipped && skipped === doneN && finished) count = "skipped: Outlook showed no results page";
        else if (state === "active") {
          const secs = job.passStart ? Math.max(0, Math.round((Date.now() - job.passStart) / 1000)) : 0;
          count = l.count + " found so far" + (job.passStart ? " \u00b7 " + secs + " s" : "");
        }
        else if (!seen && !l.count) count = unsure ? "Outlook didn\u2019t answer in time" : "no results";
        else count = l.count + " new" + (already ? " \u00b7 " + already + " already found" : "") +
          (dupStop && finished ? " \u00b7 stopped early: only emails already found" : "");
      }
      return el("li", { class: state }, [
        iconNode,
        el("span", { text: label }),
        el("span", {
          class: "count",
          title: "New = emails first found by this pass. Already found = emails Outlook returned again that an earlier pass had listed.",
          text: count
        })
      ]);
    });
    const placesLi = placesStepNode(job);
    if (placesLi) stepItems.push(placesLi);
    stepsEl.replaceChildren(...stepItems);
  }

  function renderStepDots(job, resultsShown, box) {
    const passes = job.passes || [];
    if (!resultsShown || job.status !== "running" || !passes.length) { box.hidden = true; return; }
    const order = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, i) => i);
    const info = job.passInfo || {};
    const groups = root.DeepSearch.stepGroups(passes, order);
    const stateOf = (g) => g.ids.every((k) => info[k]) ? "done"
      : job.phase === "pass" && g.ids.includes(job.passIndex) ? "active" : g.ids.some((k) => info[k]) ? "active" : "";
    const states = groups.map(stateOf);
    const many = (String(job.passLabel || "").match(/ \(\d+ emails?\)$/) || [""])[0];
    const attaching = job.phase === "attach", wording = job.phase === "words" || job.phase === "read";
    const cur = attaching || wording ? groups.length : Math.min(groups.length, states.filter((x) => x === "done").length + 1);
    box.replaceChildren(
      ...states.map((x) => el("i", x ? { class: x } : null)),
      el("span", { text: attaching ? "Checking attachments" + many : wording ? (job.phase === "read" ? "Opening emails to validate: " + (job.passLabel || "") : "Checking the body" + many) : "Step " + cur + " of " + groups.length })
    );
    box.title = (PHASE[job.phase] || PHASE.start)(job);
    box.hidden = false;
  }

  function renderChips(job, info, settings, chipsEl, queryTextEl) {
    const q = root.DeepSearch.buildQuery(job.raw, settings);
    const chips = [];
    const name = (t) => t.local ? "*" + t.text + "*" : (t.field ? t.field + ": " : "") + (t.phrase && t.field !== "from" ? "\u201c" + t.text + "\u201d" : t.text);
    // Alternatives of an OR share one chip.
    const groups = new Map();
    info.terms.forEach((t) => { if (!groups.has(t.group)) groups.set(t.group, []); groups.get(t.group).push(t); });
    groups.forEach((ts) => {
      const must = ts.some((t) => t.must);
      chips.push(el("span", { class: "tag" + (ts.every((t) => t.field === "from") ? " filter" : must ? " must" : ""), title: (must ? "Must have" : ts[0].field ? "Filter" : "Search word") + (ts.length > 1 ? ": one of these" : ""),
        text: ts.map(name).join(" or ") }));
    });
    info.nots.forEach((t) => chips.push(el("span", { class: "tag not", title: "Excluded", text: name(t) })));
    const texts = new Set(q.explain.map((e) => e.kind + e.text)); // to: is searched in Cc and Bcc too: one chip
    const twin = (e) => /^b?cc:/i.test(e.text) && texts.has(e.kind + e.text.replace(/^b?cc:/i, "to:"));
    q.explain.filter((e) => e.kind === "filter" && !/^from:/i.test(e.text) && !twin(e))
      .forEach((e) => chips.push(el("span", { class: "tag filter", text: e.text })));
    q.explain.filter((e) => e.kind === "not" && /^-?(?:to|cc|bcc|participants|category|kind|folder|hasattachments?|isread|isflagged|importance|received|sent|size)[:<>]/i.test(e.text) && !twin(e))
      .forEach((e) => chips.push(el("span", { class: "tag not", title: "Excluded", text: e.text.replace(/^-/, "") })));
    // Choices made in the form that aren't part of the words.
    const f = job.form || {}, options = [["attachments", "has attachment"], ["unread", "unread"], ["flagged", "flagged"], ["important", "important"], ["inAttach", "also in attachments"]]
      .filter(([k]) => f[k] === true).map(([, t]) => t).concat(job.fuzzy === false ? "exact words only" : [], job.history ? "split by date" : []);
    options.forEach((t) => chips.push(el("span", { class: "tag filter", title: "Option", text: t })));
    chipsEl.title = job.raw + (options.length ? " \u00b7 " + options.join(", ") : "");
    chipsEl.replaceChildren(...chips);
    document.title = job.raw + " - Deep Search";
    queryTextEl.textContent = chipsEl.title;
  }

  // ---- Conversations ----
  const REPLY_PREFIX = /^\s*(?:(?:re|r|tr|fw|fwd|ref|aw|wg|sv|vs|antw|rv|rif|réf)\s*(?:\[\d+\])?\s*:|\[(?:ext|extern|external|externe)\]|\((?:ext|externe)\))\s*/i;
  function threadKey(subject) {
    let t = fold(subject).trim(), prev;
    do { prev = t; t = t.replace(REPLY_PREFIX, ""); } while (t !== prev);
    t = t.replace(/\s+/g, " ").trim();
    return t.length >= 12 && /\s/.test(t) ? t : "";
  }
  function subjectSortKey(subject) {
    let t = String(subject || "").trim(), prev;
    do { prev = t; t = t.replace(REPLY_PREFIX, "").replace(/^\s*\[[^\]]{1,40}\]\s*/, ""); } while (t !== prev);
    return t || String(subject || "");
  }
  function foldThreads(list, openThreads) {
    const lead = new Map(), childOf = new Map();
    const mates = new Map();
    list.forEach((r) => { const k = threadKey(r.subject); if (k) { if (!mates.has(k)) mates.set(k, []); mates.get(k).push(r); } });
    const out = [];
    list.forEach((r) => {
      const k = threadKey(r.subject), m = k && mates.get(k);
      if (!m || m.length < 2) { out.push(r); return; }
      if (m[0] !== r) return;
      lead.set(r.key, { k, n: m.length - 1, open: openThreads.has(k) });
      out.push(r);
      if (openThreads.has(k)) m.slice(1).forEach((c) => { childOf.set(c.key, r); out.push(c); });
    });
    return { list: out, view: { lead, childOf } };
  }

  // ---- Card formatting & hits ----
  const nameKey = (s) => fold(s).replace(/[^\p{L}\p{N}]+/gu, " ").trim().split(" ").filter(Boolean).sort().join(" ");
  const sameName = (a, b) => !!a && !!b && nameKey(a) === nameKey(b);
  const PASS_SHORT = { quoted: "Exact", exact: "As typed", unquoted: "Exact", forms: "Word forms", typos: "Typo", any: "Any word", anyUnquoted: "Any word", slice: "Split by date" };
  function passLabel(p, r) {
    if (p.id === "typos" && r && Array.isArray(r.hits)) {
      const typoHit = r.hits.find((h) => (h.kind === "fuzzy" || h.kind === "fix") && h.matched);
      if (typoHit) return "Typo: " + typoHit.matched;
    }
    return PASS_SHORT[p.id] || p.label || "";
  }
  const DF_TIME = new Intl.DateTimeFormat(undefined, { hour: "numeric", minute: "2-digit" });
  const DF_DAY = new Intl.DateTimeFormat(undefined, { month: "short", day: "numeric" });
  const DF_FULL = new Intl.DateTimeFormat(undefined, { year: "numeric", month: "short", day: "numeric" });
  function fmtDate(r) {
    if (!r.ts) return r.date || "";
    const d = new Date(r.ts), now = new Date();
    if (d.toDateString() === now.toDateString()) return DF_TIME.format(d);
    if (d.getFullYear() === now.getFullYear()) return DF_DAY.format(d);
    return DF_FULL.format(d);
  }
  // "2026-12-21 21:30" in local time, as shown on the page (for the CSV export).
  function localStamp(ts) {
    const d = new Date(ts), p = (n) => String(n).padStart(2, "0");
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + " " + p(d.getHours()) + ":" + p(d.getMinutes());
  }
  function rowLabel(r, isMe) {
    const when = r.ts ? new Date(r.ts).toLocaleDateString(undefined, { year: "numeric", month: "short", day: "numeric" }) : (r.date || "");
    return [isMe ? "From you" : "From " + (r.from || "unknown sender"), r.subject || "(no subject)", when,
      "score " + Math.round(Number(r.score) || 0)].filter(Boolean).join(", ") + ". Enter opens it in Outlook.";
  }
  function senderInitials(from, isMe) {
    if (isMe) return "Me";
    const cleaned = String(from || "").replace(/<[^>]*>/g, "").replace(/[^\p{L}\p{N}\s]/gu, " ").trim();
    const parts = cleaned.split(/\s+/).filter(Boolean);
    if (!parts.length) return "?";
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  }
  // Where a word is, and how it is known.
  function whereWhy(job, h, r) {
    const p = (job.passes || [])[r && r.pass] || {};
    if (h.kind) {
      return "In the " + root.DeepScore.placeLabel(h).replace("preview", "preview (start of the body)") + ": " + root.DeepScore.KIND_LABEL[h.kind] +
        (h.count > 1 ? ", " + h.count + " times" : "");
    }
    if (h.place === "body") {
      return "In the body, below the preview: " + (h.field ? "you asked for it there"
        : "found by Outlook\u2019s body search" + (h.phrase ? ", exactly as written" : job.fuzzy === false ? "" : " (the word, a form, a synonym or a likely typo)"));
    }
    if (h.place === "attachment") return "Only in an attachment\u2019s name: found by Outlook\u2019s attachment search, not by its body search";
    if (h.place === "file") return "Only inside an attached file: Outlook finds it, and the email was opened to validate, and its own text doesn\u2019t have it";
    if (h.place === "unsure") {
      return "In the body or inside the attached file: Outlook finds it but doesn\u2019t say which. " + (r && r.unread
        ? "The email is unread, so it wasn\u2019t opened to check" : "Turn on \u201cOpen unclear emails to validate\u201d (More options) to have it checked");
    }
    if (h.place === "name") return "In an attachment\u2019s file name, as you asked";
    if (h.place === "either") return "This word or one of its alternatives: the search requires one of them" + (h.field ? " in " + ({ subject: "the subject", body: "the body" }[h.field] || "an attachment\u2019s name") : "") + ", and Outlook doesn\u2019t say which";
    if (h.place === "step" && job.status !== "running") {
      return h.field === "subject" ? "In the subject, as you asked, past the part shown" : "In the email" + (h.clip ? " or an attachment" : "") + ": the step that found it requires it" +
        (h.loose ? ", without the quotes, so it may be a longer word" : "") + ". Where exactly wasn\u2019t checked";
    }
    if (h.place === "notBody") return "Not in the sender, subject or body (Outlook\u2019s body search doesn\u2019t find it): it may be a recipient, or a detail of a calendar invitation";
    if (h.place === "none") {
      return "Not in the sender, subject, body or attachment" + (/^any/.test(p.id || "") && !h.must ? "" : /nquoted$/.test(p.id || "") && h.phrase
        ? ": the step that found the email searches without quotes, so it matched a variant" : ": Outlook may have matched a recipient or an address");
    }
    if (job.status === "running") return "Not in the sender, subject or preview: body and attachment are searched at the end";
    return "Not in the sender, subject or preview; body and attachment not searched (the search was stopped, or Outlook didn\u2019t answer)";
  }
  // Alternatives of an OR that aren't in the email are left out once one of them is.
  function shownHits(hits) {
    const seen = new Set(), ok = new Set(hits.filter(root.DeepScore.has).map((h) => h.group));
    return hits.filter((h) => (root.DeepScore.has(h) || !ok.has(h.group)) && !seen.has(h.group + h.norm) && seen.add(h.group + h.norm));
  }
  const hitLabel = (h) => (h.phrase ? "\u201c" + h.term + "\u201d" : h.term);
  function hitsNodes(job, off, hits, r) {
    return shownHits(hits).map((h) => {
      const cls = h.kind || { body: "inmail", unsure: "inmail", step: "inmail", either: h.field && h.field !== "body" && h.field !== "subject" ? "attach" : "inmail", attachment: "attach", file: "attach", name: "attach", none: "notin", notBody: "notin" }[h.place] || "miss";
      return el("span", { class: "hit " + cls + (off.has(h.norm) ? " off" : ""), title: whereWhy(job, h, r) + (off.has(h.norm) ? " (switched off)" : "") + "." },
        [cls === "attach" ? ic("attach") : null, el("span", { class: "hit-t", text: hitLabel(h) }), el("span", { class: "hit-at", text: root.DeepScore.placeLabel(h, job.status === "running") })].filter(Boolean));
    });
  }
  // The score, word by word: where each word is and what it earns, then what changes the average.
  function buildScoreWhy(job, r, p, off) {
    const lines = shownHits(Array.isArray(r.hits) ? r.hits : []).map((h) =>
      "\u2022 " + hitLabel(h) + " \u2014 " + whereWhy(job, h, r) + ". " + (off && off.has(h.norm) ? "Switched off: not counted" : h.weight ? h.points + "/100" : "A filter: not scored") + (h.weight > 1 && !(off && off.has(h.norm)) ? ", counts double" : ""));
    if (lines.length && r.adjust) lines.push(r.adjust.map(([t, v]) => t[0].toUpperCase() + t.slice(1) + ": " + v).join("; ") + ".");
    const pLabel = passLabel(p, r);
    if (pLabel) lines.push("Found by: " + pLabel + ".");
    return lines.join("\n") || "Matched your active filters.";
  }

  // Categories (labels) required at the top level of the query (never inside OR/NOT), cached per raw query.
  let cachedCatsRaw = null, cachedCats = [];
  function requiredCategories(raw) {
    if (raw === cachedCatsRaw) return cachedCats;
    cachedCatsRaw = raw;
    const out = [];
    if (raw) {
      const { tree } = root.DeepSearch.parse(raw);
      (function walk(n) {
        if (!n || n.type === "not" || n.type === "or") return;
        if (n.type === "group") return walk(n.child);
        if (n.type === "implicit") return n.items.forEach(walk);
        if (n.type === "field" && n.field === "category" && n.value) {
          const v = String(n.value).replace(/"/g, "").trim();
          if (v && !out.includes(v)) out.push(v);
        }
      })(tree);
    }
    return (cachedCats = out);
  }
  function renderCards(ctx) {
    const { wrap, list, ai, meName, when, job, groupBy, sort, fresh, off, threadView, collapsedGroups, openedGroups, onToggleThread, syncSortScope } = ctx;
    if (!wrap) return;
    if (!list.length) { wrap.replaceChildren(); return; }
    const bandName = (s) => s >= 75 ? "Strong matches (75+)" : s >= 50 ? "Good matches (50\u201374)" : s >= 25 ? "Partial matches (25\u201349)" : "Weaker matches (<25)";
    const bandOrder = ["Strong matches (75+)", "Good matches (50\u201374)", "Partial matches (25\u201349)", "Weaker matches (<25)"];

    const threadButton = (r) => {
      const t = threadView.lead.get(r.key);
      if (!t) return null;
      const b = el("button", {
        type: "button", class: "thread-btn" + (t.open ? " open" : ""), "aria-expanded": String(t.open),
        title: t.open ? "Hide the other emails of this conversation" : "Show the other emails of this conversation",
        text: (t.open ? "\u2212" : "+") + t.n + " in thread", "data-thread": t.k
      });
      const toggle = (e) => { e.stopPropagation(); e.preventDefault(); onToggleThread(t.k); };
      b.addEventListener("click", toggle);
      b.addEventListener("dblclick", (e) => e.stopPropagation());
      b.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") toggle(e); });
      return b;
    };

    // Categories (labels) required by the search: Outlook only returns emails that have them, so each
    // card says so. Rows found by retrying as plain words skipped the filter and get no label.
    const cats = requiredCategories(job && job.raw);
    const catChip = (r) => {
      if (!cats.length || r.fallback) return null;
      const one = cats.length === 1;
      return el("span", {
        class: "hit cat",
        title: one ? "Has the category " + cats[0] : "Has a category you searched for (" + cats.join(", ") + ")"
      }, [ic("tag"), el("span", { text: one ? cats[0] : "Category" })]);
    };

    const makeCard = (r) => {
      const scoreNum = Math.max(0, Math.min(100, Number(r.score) || 0));
      const band = scoreNum >= 75 ? "s4" : scoreNum >= 50 ? "s3" : scoreNum >= 25 ? "s2" : "s1";
      const isMe = meName && sameName(r.from, meName);
      const p = (job && job.passes || [])[r.pass] || {};
      const cls = [
        "gn-card", band,
        r.unread ? "unread" : "",
        fresh.has(r.key) ? "fresh" : "",
        r.grey ? "grey" : "",
        scoreNum < 25 ? "weak" : "",
        threadView.childOf.has(r.key) ? "thread-child" : ""
      ].filter(Boolean).join(" ");

      const icons = [];
      if (r.attachment) icons.push(ic("attach", { role: "img", "aria-label": "Has attachment" }));
      if (r.flagged) icons.push(ic("flag", { class: "ic flag", role: "img", "aria-label": "Flagged" }));
      if (r.important) icons.push(el("span", { class: "gn-imp", title: "High importance", text: "!" }));

      const words = r.hits || [], inIt = words.filter(root.DeepScore.has);
      const visibleHits = hitsNodes(job, off, inIt.concat(words.filter((h) => !root.DeepScore.has(h))), r).slice(0, 5);
      let statusBadge = null;
      if (r.cached === "earlier" && !r.confirmed) {
        statusBadge = el("span", {
          class: "pass cachedp",
          title: "From this search on " + when(r.cachedAt) + ". Waiting for Outlook to confirm.",
          text: "Earlier search"
        });
      } else if (r.fallback) {
        statusBadge = el("span", {
          class: "pass warn",
          title: "Found by retrying as plain words: this search\u2019s filters (people, dates, categories\u2026) were not applied to this email. Check it."
        }, [ic("warning"), "Plain words"]);
      }

      return el("div", { class: cls, tabindex: "0", "data-key": r.key, role: "article", "aria-label": rowLabel(r, isMe) }, [
        el("div", { class: "gn-accent" }),
        el("div", { class: "gn-av", "aria-hidden": "true", text: senderInitials(r.from, isMe) }),
        el("div", { class: "gn-mid" }, [
          el("div", { class: "gn-r1" }, [
            el("span", { class: "gn-from", title: (r.from || "") + (isMe ? " (you)" : "") }, [
              isMe ? el("span", { class: "me", text: "Me" }) : root.DeepScore.highlightNodes(r.from || "(unknown)", ai)
            ]),
            r.folder ? el("span", { class: "gn-folder", text: r.folder }) : null,
            icons.length ? el("span", { class: "gn-icons" }, icons) : null
          ]),
          el("div", { class: "gn-subj" }, [
            r.isNew ? el("span", { class: "badge new", title: "Not in this search\u2019s results on " + when(r.newSince), text: "New" }) : null,
            el("span", { class: "subjtext" }, [root.DeepScore.highlightNodes(r.subject || "(no subject)", ai)]),
            threadButton(r)
          ]),
          el("div", { class: "gn-prev" }, [root.DeepScore.highlightNodes(r.preview || (r.subject ? "" : r.text), ai)])
        ]),
        el("div", { class: "gn-right" }, [
          el("span", { class: "gn-date", "data-ts": r.ts || null, title: r.ts ? new Date(r.ts).toLocaleString() : (r.date || ""), text: fmtDate(r) }),
          el("div", { class: "gn-badges" }, [
            statusBadge,
            catChip(r),
            ...visibleHits,
            el("span", { class: "gn-sc", title: "Score " + scoreNum + " / 100\n" + buildScoreWhy(job, r, p, off), text: String(scoreNum) })
          ])
        ])
      ]);
    };

    syncSortScope();
    const frag = document.createDocumentFragment();
    if (groupBy === "none") {
      frag.appendChild(el("div", { class: "gn-cards" }, list.map(makeCard)));
      wrap.replaceChildren(frag);
      return;
    }

    const groups = new Map();
    list.forEach((row) => {
      const r = threadView.childOf.get(row.key) || row;
      let key;
      if (groupBy === "band") key = bandName(Math.max(0, Math.min(100, Number(r.score) || 0)));
      else if (groupBy === "year") key = r.ts ? String(new Date(r.ts).getFullYear()) : "Unknown date";
      else key = r.folder || "Other";
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(row);
    });

    let entries = Array.from(groups.entries());
    if (groupBy === "band") {
      entries.sort((a, b) => bandOrder.indexOf(a[0]) - bandOrder.indexOf(b[0]));
    } else if (groupBy === "year") {
      const asc = sort.key === "date" && sort.dir > 0;
      entries.sort((a, b) => {
        const na = Number(a[0]) || 0, nb = Number(b[0]) || 0;
        if (!na && !nb) return 0;
        if (!na) return 1;
        if (!nb) return -1;
        return asc ? na - nb : nb - na;
      });
    } else if (groupBy === "folder") {
      entries.sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0]));
    }

    const hasStronger = entries.some(([t]) => t !== "Weaker matches (<25)");
    entries.forEach(([title, rows]) => {
      const defaultOpen = !(groupBy === "band" && title === "Weaker matches (<25)" && hasStronger);
      const isOpen = collapsedGroups.has(title) ? false : openedGroups.has(title) ? true : defaultOpen;
      const grp = el("details", { class: "gn-grp", open: isOpen ? "" : null }, [
        el("summary", null, [
          el("span", { class: "gn-chev", "aria-hidden": "true", text: "\u25be" }),
          el("span", { text: title }),
          el("span", { class: "gn-cnt", text: String(rows.length) })
        ]),
        el("div", { class: "gn-cards" }, rows.map(makeCard))
      ]);
      let lastOpen = isOpen;
      grp.addEventListener("toggle", () => {
        if (grp.open === lastOpen) return;
        lastOpen = grp.open;
        if (grp.open) { collapsedGroups.delete(title); openedGroups.add(title); }
        else { openedGroups.delete(title); collapsedGroups.add(title); }
      });
      frag.appendChild(grp);
    });
    wrap.replaceChildren(frag);
  }

  root.DSReportRender = {
    PHASE, renderSteps, renderStepDots, renderChips,
    subjectSortKey, foldThreads, renderCards, sameName, localStamp
  };
})(typeof self !== "undefined" ? self : globalThis);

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
    attach: (j) => "Checking attachments for \u201c" + (j.passLabel || "") + "\u201d \u00b7 " + (j.count || 0) + " found",
    words: (j) => "Checking which emails contain \u201c" + (j.passLabel || "") + "\u201d \u00b7 " + (j.count || 0) + " found",
    loading: (j) => "Collecting results: " + (j.count || 0) + " emails so far",
    scoring: (j) => "Scoring " + (j.count || 0) + " emails",
    done: (j) => "Done: " + (j.count || 0) + " emails"
  };

  function wordsStepNode(job) {
    const w = job.words, active = job.phase === "words" && job.status === "running";
    if (!active && !w) return null;
    const iconNode = active ? el("span", { class: "spinner" }) : ic("checkCircle");
    const count = active ? "checking \u201c" + (job.passLabel || "") + "\u201d"
      : Object.keys(w).map((t) => w[t].unknown && !w[t].confirmed ? "\u201c" + t + "\u201d: couldn\u2019t tell"
        : "\u201c" + t + "\u201d in " + w[t].confirmed + (w[t].unknown ? "" : ", not in " + w[t].absent)).join(" \u00b7 ");
    return el("li", { class: active ? "active" : "done" }, [iconNode,
      el("span", { text: "Which emails contain your words", title: "One search per word (with its forms and typos), limited to the emails found, for the emails where the word doesn\u2019t show." }),
      el("span", { class: "count", text: count })]);
  }

  function attachStepNode(job) {
    const a = job.attach, active = job.phase === "attach" && job.status === "running";
    if (!active && !a) return null;
    const state = active ? "active" : "done";
    const iconNode = state === "done" ? ic("checkCircle") : el("span", { class: "spinner" });
    const count = active ? "checking \u201c" + (job.passLabel || "") + "\u201d"
      : a.unsupported ? "skipped: Outlook didn\u2019t answer"
      : Object.keys(a.terms || {}).map((t) => "\u201c" + t + "\u201d likely in " + a.terms[t] + " attachment" + (a.terms[t] === 1 ? "" : "s"))
          .concat((a.unknown || []).map((t) => "\u201c" + t + "\u201d: couldn\u2019t tell")).join(", ");
    return el("li", { class: state, title: "Checks the emails found by the first step, for up to four of your words: an email with an attachment that Outlook finds for the word, but not in its text, most likely has the word in the attachment." },
      [iconNode, el("span", { text: "Words likely in attachments" }), el("span", { class: "count", text: count })]);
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
    const wordsLi = wordsStepNode(job);
    if (wordsLi) stepItems.push(wordsLi);
    const attachLi = attachStepNode(job);
    if (attachLi) stepItems.push(attachLi);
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
    const attaching = job.phase === "attach", wording = job.phase === "words";
    const cur = attaching || wording ? groups.length : Math.min(groups.length, states.filter((x) => x === "done").length + 1);
    box.replaceChildren(
      ...states.map((x) => el("i", x ? { class: x } : null)),
      el("span", { text: attaching ? "Checking attachments" : wording ? "Checking which emails contain your words" : "Step " + cur + " of " + groups.length })
    );
    box.title = (PHASE[job.phase] || PHASE.start)(job);
    box.hidden = false;
  }

  function renderChips(job, info, settings, chipsEl, queryTextEl) {
    const q = root.DeepSearch.buildQuery(job.raw, settings);
    const chips = [];
    info.terms.forEach((t) => chips.push(el("span", {
      class: "tag" + (t.must ? " must" : ""),
      title: t.must ? "Must have" : "Search word",
      text: t.phrase ? "\u201c" + t.text + "\u201d" : t.text
    })));
    info.nots.forEach((t) => chips.push(el("span", { class: "tag not", title: "Excluded", text: t.text })));
    q.explain.filter((e) => e.kind === "filter" && !/^from:/i.test(e.text))
      .forEach((e) => chips.push(el("span", { class: "tag filter", text: e.text })));
    chipsEl.replaceChildren(...chips);
    document.title = job.raw + " - Deep Search";
    queryTextEl.textContent = job.raw;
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
  function inEmailWhy(job, h, r) {
    if (h.inEmail === "check") return "In the email, not in the preview: Outlook confirmed it (a search for this word, its forms and typos, among the emails found).";
    const p = (job.passes || [])[r && r.pass];
    const where = r && r.attachment ? "In the email or its attachment" : "In the email";
    if (h.phrase) return where + ", not in the preview: every step searches \u201c" + h.term + "\u201d exactly, and found this email.";
    if (p && (p.id === "any" || p.id === "anyUnquoted")) return where + ", not in the preview: \u201c" + p.label + "\u201d still requires your + words (or a form or likely typo of them).";
    return where + ", not in the preview: the \u201c" + ((p && p.label) || "search") + "\u201d step only finds emails containing every word" +
      (h.inEmail === "forms" || h.inEmail === "slice" ? " (or a form of it)" : h.inEmail === "typos" ? " (or a form or likely typo of it)" : "") + ".";
  }
  function hitsNodes(job, off, hits, r) {
    const clip = !!(r && r.attachment);
    const seen = new Set();
    const okGroups = new Set(hits.filter((h) => h.kind || h.inEmail || h.attach).map((h) => h.group));
    return hits.filter((h) => (seen.has(h.term) ? false : seen.add(h.term)))
      .filter((h) => h.kind || h.inEmail || h.attach || !okGroups.has(h.group))
      .map((h) => {
        const label = h.phrase ? "\u201c" + h.term + "\u201d" : h.term;
        if (h.kind) {
          return el("span", {
            class: "hit " + h.kind + (off.has(h.norm) ? " off" : ""),
            title: (h.phrase ? "Exact phrase, " : "") + root.DeepScore.KIND_LABEL[h.kind] +
              (h.count > 1 ? ", " + h.count + " times" : "") + (off.has(h.norm) ? " (switched off)" : ""),
            text: label
          });
        }
        if (h.attach) {
          return el("span", {
            class: "hit attach",
            title: "Likely in an attachment: Outlook finds this email for the word, but not in its text."
          }, [ic("attach"), label]);
        }
        if (h.inEmail) {
          return el("span", { class: "hit inmail", title: inEmailWhy(job, h, r), text: label });
        }
        if (h.notInEmail) {
          return el("span", {
            class: "hit notin",
            title: "Not in this email: Outlook searched the emails found for this word (with its forms and typos) and this one didn\u2019t come back.",
            text: label
          });
        }
        if (h.phrase) {
          return el("span", {
            class: "hit miss",
            title: "Exact phrase not shown in the sender, subject or preview (may be further down the email body, or not present).",
            text: label + " (not shown)"
          });
        }
        return clip
          ? el("span", {
              class: "hit miss clip",
              title: "Not in the sender, subject or preview. This email has an attachment: the word may be in it (or further down the email)."
            }, [ic("attach"), label + "?"])
          : el("span", {
              class: "hit miss",
              title: "Not in the sender, subject or preview. It may be further down the email, so it counts for little.",
              text: label + "?"
            });
      });
  }
  function buildScoreWhy(r, p) {
    const hits = Array.isArray(r.hits) ? r.hits : [];
    const matched = hits.filter((h) => h.kind);
    const inAttach = hits.filter((h) => !h.kind && h.attach);
    const inMail = hits.filter((h) => !h.kind && !h.attach && h.inEmail);
    const notIn = hits.filter((h) => !h.kind && !h.attach && h.notInEmail);
    const missed = hits.filter((h) => !h.kind && !h.attach && !h.inEmail && !h.notInEmail);
    const parts = [];
    if (matched.length) {
      const desc = matched.map((h) => h.term + " (" + root.DeepScore.KIND_LABEL[h.kind] + (h.count > 1 ? " ×" + h.count : "") + ")");
      parts.push("Matched: " + desc.join(", ") + ".");
    }
    if (inAttach.length) parts.push("Likely in an attachment: " + inAttach.map((h) => h.term).join(", ") + ".");
    if (inMail.length) parts.push("In the email but not in the preview: " + inMail.map((h) => h.term + " (" + (h.inEmail === "check" ? "confirmed by Outlook" : "the step that found it requires it") + ")").join(", ") + ".");
    if (notIn.length) parts.push("Not in the email (Outlook checked): " + notIn.map((h) => h.term).join(", ") + ".");
    if (missed.length) parts.push("Not visible in preview, unknown if in the email: " + missed.map((h) => h.term).join(", ") + ".");
    const pLabel = passLabel(p, r);
    if (pLabel) parts.push("Found by: " + pLabel + (r.occ ? " · " + r.occ + " total hit" + (r.occ === 1 ? "" : "s") : "") + ".");
    return parts.join(" ") || "Matched your active filters.";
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
    const { wrap, list, ai, meName, attachOnly, when, job, groupBy, sort, fresh, off, threadView, collapsedGroups, openedGroups, onToggleThread, syncSortScope } = ctx;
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

      const cardHits = (r.hits || []).filter((h) => h.kind || h.attach || h.inEmail);
      const visibleHits = hitsNodes(job, off, cardHits.concat((r.hits || []).filter((h) => !h.kind && !h.attach && !h.inEmail && h.notInEmail)), r).slice(0, 5);
      if (!visibleHits.length && attachOnly(r)) {
        visibleHits.push(el("span", { class: "hit attach" }, [ic("attach"), "Likely in attachment"]));
      }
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
            el("span", { class: "gn-sc", title: "Score " + scoreNum + " / 100 \u2014 " + buildScoreWhy(r, p), text: String(scoreNum) })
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

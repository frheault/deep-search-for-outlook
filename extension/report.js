(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const jobId = new URLSearchParams(location.search).get("job");
  // Shown inside the bottom dock of the Outlook tab (iframe): tell the page around us what to do.
  const EMBED = new URLSearchParams(location.search).has("embed");
  const el = DSShared.el;
  const fold = DSShared.norm;
  const OUTLOOK_ORIGIN_RE = DSShared.OUTLOOK_ORIGIN_RE;
  const { PHASE, subjectSortKey } = DSReportRender;
  const DOCK_ORIGIN = (() => {
    try {
      const po = new URLSearchParams(location.search).get("po");
      if (po && OUTLOOK_ORIGIN_RE.test(po)) return po;
      if (document.referrer) {
        const u = new URL(document.referrer);
        if (OUTLOOK_ORIGIN_RE.test(u.origin)) return u.origin;
      }
    } catch (e) { /* ignore */ }
    return "";
  })();
  const toDock = (type) => { if (EMBED && DOCK_ORIGIN) { try { parent.postMessage({ dsDock: true, type }, DOCK_ORIGIN); } catch (e) { /* ignore */ } } };
  if (EMBED) { document.documentElement.classList.add("embedded"); toDock("ready"); }
  // Debug builds only: tell the background logger what this page sees (it ignores this in release builds).
  const DBG = (() => { try { return /DEBUG/.test(chrome.runtime.getManifest().name); } catch (e) { return false; } })();
  const rlog = (ev, data) => { if (DBG) { try { chrome.runtime.sendMessage({ type: "dslog", e: { t: Date.now(), src: "report", ev, data } }); } catch (e) { /* ignore */ } } };
  if (DBG) {
    window.addEventListener("error", (e) => rlog("page.error", { message: e.message, at: (e.filename || "").split("/").pop() + ":" + e.lineno }));
    window.addEventListener("unhandledrejection", (e) => rlog("page.rejection", { reason: String((e.reason && e.reason.message) || e.reason) }));
    rlog("page.start", { embed: EMBED });
  }
  const KEY = "job:" + jobId;
  const ROWS = "rows:" + jobId; // the search's rows, kept apart from its progress (see background.js)
  let jobMeta = null, jobRows = [];
  const withRows = (meta) => (meta ? Object.assign({}, meta, { rows: jobRows }) : meta);
  const openedAt = Date.now();
  let settings = DeepSearch.DEFAULTS;
  let job = null, info = null, scored = [], sort = { key: "score", dir: -1 }, shownDone = false, doneScheduled = false, lastHidden = false;
  let groupBy = "band";        // "band" | "year" | "folder" | "none"
  const collapsedGroups = new Set();
  const openedGroups = new Set();
  const off = new Set(); // search terms switched off in the report (by normalized text)

  // Inside Outlook, "system" theme means Outlook's own theme (passed by the dock as ot=dark|light,
  // and updated live via postMessage when Outlook's theme changes while the dock is open).
  let outlookTheme = new URLSearchParams(location.search).get("ot") || "";
  DSTheme.apply(document.documentElement, { inject: document, selector: ":root",
    system: EMBED ? () => (/^(dark|light)$/.test(outlookTheme) ? outlookTheme : "") : null });
  if (EMBED && DOCK_ORIGIN) {
    window.addEventListener("message", (e) => {
      if (e.origin !== DOCK_ORIGIN || !e.data || e.data.dsDock !== true || e.data.type !== "theme") return;
      if (/^(dark|light)$/.test(e.data.shade || "")) {
        outlookTheme = e.data.shade;
        if ((settings.theme || "system") === "system") document.documentElement.setAttribute("data-theme", outlookTheme);
      }
    });
  }
  const ic = (name, attrs) => DSIcons.el(name, attrs);

  $("newSearch").replaceChildren(ic("add"), el("span", { text: "New search" }));
  $("settings").replaceChildren(ic("settings"));
  $("refresh").replaceChildren(ic("history"), el("span", { text: "Refresh" }));
  $("csv").replaceChildren(ic("download"), el("span", { text: "Export" }));
  if (DBG) {
    const logBtn = document.createElement("button");
    logBtn.type = "button";
    logBtn.className = "ds-btn";
    logBtn.id = "downloadLog";
    logBtn.title = "Download the debug log for this session (debug builds only).";
    logBtn.replaceChildren(ic("download"), el("span", { text: "Debug log" }));
    logBtn.addEventListener("click", () => {
      chrome.runtime.sendMessage({ type: "downloadDebugLog", jobId }, (res) => {
        if (chrome.runtime.lastError || !res || !res.ok) toast((res && res.error) || "Could not save debug log.");
        else toast("Saved debug log: " + res.filename);
      });
    });
    $("csv").insertAdjacentElement("afterend", logBtn);
  }
  $("save").replaceChildren(ic("star"), el("span", { text: "Save search" }));
  $("legendAttach").replaceChildren(ic("attach"), document.createTextNode("only in an attachment"));
  $("filterIcon").replaceWith(ic("filter"));
  $("helpSlot").appendChild(DeepSearchForm.helpButton());
  $("settings").addEventListener("click", () => {
    if (chrome.runtime.openOptionsPage) chrome.runtime.openOptionsPage();
    else chrome.runtime.sendMessage({ type: "openOptions" });
  });
  $("focusOutlookBtn").addEventListener("click", () => chrome.runtime.sendMessage({ type: "focusOutlook", jobId }));

  // Keeps the running pass's timer moving even when Outlook is quiet.
  let tickTimer = null;
  function startLoading() {
    if (tickTimer) return;
    tickTimer = setInterval(() => { if (job && !resultsShown && job.status === "running") renderSteps(); }, 1000);
  }
  function stopLoading() { clearInterval(tickTimer); tickTimer = null; }

  function stepGroups(passes, order) { return DeepSearch.stepGroups(passes, order); }
  const renderSteps = () => DSReportRender.renderSteps(job, $("steps"));
  const renderChips = () => DSReportRender.renderChips(job, info, settings, $("chips"), $("queryText"));
  const renderStepDots = () => DSReportRender.renderStepDots(job, resultsShown, $("stepDots"));

  function updateLoading() {
    const p = Math.max(2, Math.min(100, Math.round(job.progress || 0)));
    $("fill").style.width = p + "%";
    $("bar").setAttribute("aria-valuenow", String(p));
    const paused = !!(job.outlookHidden && job.status === "running");
    const text = paused ? "Paused: Outlook tab is hidden" : (PHASE[job.phase] || PHASE.start)(job);
    $("dockFill").style.width = p + "%";
    $("dockBar").setAttribute("aria-valuenow", String(p));
    const working = job.status === "running" && !paused;
    $("fill").classList.toggle("working", working);
    $("dockFill").classList.toggle("working", working);
    $("dockSub").textContent = text;
    if ($("hiddenNotice")) $("hiddenNotice").hidden = !paused;
    if (!resultsShown) renderSteps();
    renderStepDots();
  }
  // Attachment, unread, flagged and important filters. Outlook applies the ones typed in the search;
  // these also work on the results page. A plain-word retry ignores them, so those emails are checked
  // here against the filters in the search and hidden when they don't match (with a way to show them).
  const FLAG_KEYS = ["attachment", "unread", "flagged", "important"];
  const FLAG_TOKEN = { attachment: "hasattachments:yes", unread: "isread:no", flagged: "isflagged:yes", important: "importance:high" };
  let flagsFor = null;      // the job whose form filters were ticked here
  let lastMismatch = -1;    // plain-word emails hidden for not matching the filters
  let hidWhyOpen = false;   // the "N hidden" list is open
  let msgsOpen = false;     // folded notes are shown
  // Your own display name: read from Outlook's account button by the search; otherwise the sender of
  // the emails found in Sent items (most common one).
  function myName() {
    if (job && job.me) return job.me;
    const n = new Map();
    scored.forEach((r) => { if (r.from && /sent|envoy/i.test(r.folder || "")) n.set(r.from, (n.get(r.from) || 0) + 1); });
    let best = null, c = 0;
    n.forEach((v, k) => { if (v > c) { best = k; c = v; } });
    return best;
  }
  let lastFlagHidden = -1;  // how many emails the filters hide, to refresh the notes when it changes
  const FLAG_NAME = { attachment: "no attachment", unread: "not unread", flagged: "not flagged", important: "not important" };
  function queryFlags() {
    const raw = String((job && job.raw) || "");
    if (/\bOR\b|\bNOT\b|\|\|/.test(raw)) return {}; // a filter inside OR / NOT isn't required: don't guess
    const on = (re) => new RegExp("(?:^|[\\s(+])" + re, "i").test(raw);
    const f = {};
    if (on("hasattachments?\\s*:\\s*(?:yes|true)\\b")) f.attachment = true;
    if (on("isread\\s*:\\s*(?:no|false)\\b")) f.unread = true;
    if (on("isflagged\\s*:\\s*(?:yes|true)\\b")) f.flagged = true;
    if (on("importance\\s*:\\s*high\\b")) f.important = true;
    return f;
  }
  // A row without the property (an older saved row) is unknown, and is never hidden for it.
  const lacks = (r, k) => r[k] === false;
  // From/To in the search. A plain-word retry drops them, so the sender of those emails is checked
  // here (it is in every row). To isn't shown in Outlook's list, so it can't be checked.
  let pfRaw = null, pfCache = null;
  function personFilters() {
    const raw = String((job && job.raw) || "");
    if (raw !== pfRaw) { pfRaw = raw; pfCache = DeepSearch.personFilters(raw); }
    return pfCache;
  }
  // "Did you mean": a word that appears as typed in the results is a real word here (a name, a project),
  // so the suggestion is dropped and no longer counted.
  let liveSugg = null, liveSuggSig = null;
  function syncSuggestions() {
    const all = (job && job.suggestions) || [];
    const texts = scored.map((r) => fold([r.subject, r.preview, r.from].join(" ")));
    const esc2 = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const keep = all.filter((s) => {
      const re = new RegExp("(^|[^\\p{L}\\p{N}])" + esc2(fold(s.word)) + "($|[^\\p{L}\\p{N}])", "u");
      return !texts.some((t) => re.test(t));
    });
    const sig = keep.map((s) => s.word).join("|");
    if (sig === liveSuggSig) return false;
    const changed = liveSuggSig !== null || keep.length !== all.length;
    liveSugg = keep; liveSuggSig = sig;
    if (!changed) return false;
    info = DeepScore.extractTerms(job.raw, settings, keep);
    rescoreAll();
    return true;
  }

  let threadView = { lead: new Map(), childOf: new Map() };
  const openThreads = new Set();
  function onToggleThread(k) {
    if (openThreads.has(k)) openThreads.delete(k); else openThreads.add(k);
    renderTable();
    // The list was redrawn: keep the keyboard on this conversation's button.
    const again = Array.from(document.querySelectorAll(".thread-btn")).find((x) => x.dataset.thread === k && x.offsetParent);
    if (again) again.focus();
  }

  let lastExportList = [];    // every email in the current order, including folded conversations
  // The list is redrawn as results arrive: the keyboard stays on the email it was on.
  function renderTable() {
    const a = document.activeElement;
    const key = a && a.matches && a.matches("[data-key][tabindex]") ? a.dataset.key : null;
    renderTableNow();
    if (!key) return;
    const same = Array.from(document.querySelectorAll("[data-key][tabindex]")).find((x) => x.dataset.key === key && x.offsetParent);
    if (same && document.activeElement !== same) same.focus({ preventScroll: true });
  }
  function renderTableNow() {
    pending = 0;
    $("pill").hidden = true;
    const f = $("filter").value.trim();
    const m = DeepSearch.makeMatcher(f, "fuzzy");
    const ai = activeInfo();
    const folderScope = $("folderFilter").value || "all";
    const keptLocal = scored.filter((r) => DeepScore.passesLocal(r, ai));
    const keptNot = keptLocal.filter((r) => !DeepScore.hasExcluded(r, ai));
    const kept = keptNot.filter((r) => DeepSearch.matchesFolderScope(r, folderScope));
    let list = kept.filter((r) => m.test([r.from, r.subject, r.preview, r.text].join(" ")));
    const textHidden = kept.length - list.length;
    // The form's filters arrive ticked (the search ran without them); the user can untick them any time.
    const flagsKey = job && job.id ? job.id + ":" + (job.formAt || 0) : null;
    if (flagsKey && flagsFor !== flagsKey) {
      flagsFor = flagsKey;
      const jf = job.form || {};
      const want = { attachment: jf.attachments, unread: jf.unread, flagged: jf.flagged, important: jf.important };
      FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = !!want[k]; });
      $("includeAttach").checked = jf.inAttach === true;
    }
    const qf = Object.keys(queryFlags());
    // Filters already in the search: every email from Outlook has them, so say so instead of looking unticked.
    FLAG_KEYS.forEach((k) => {
      const lab = $("flag_" + k).parentElement, on = qf.includes(k);
      lab.classList.toggle("required", on);
      lab.title = on ? "Already part of your search: Outlook only returned emails with this." : (lab.dataset.tip || "");
    });
    // Compute plain-word filter mismatches BEFORE applying user Only-show checkboxes, so toggling
    // Has attachment / Unread / etc. doesn't make the plain-word mismatch counter jump.
    const showMismatch = $("showMismatch").checked;
    const pf = personFilters();
    const badFrom = (r) => r.fallback && pf.mismatch(r.from);
    const mismatch = list.filter((r) => r.fallback && (qf.some((k) => lacks(r, k)) || badFrom(r)));
    if (mismatch.length !== lastMismatch) { lastMismatch = mismatch.length; renderMessages(); }
    const why = qf.filter((k) => mismatch.some((r) => lacks(r, k))).map((k) => FLAG_NAME[k]);
    if (mismatch.some(badFrom)) why.push(pf.from.length ? "not from " + pf.from.join(" or ") : "from " + pf.notFrom.join(" or "));
    const hasWords = !!(ai.terms && ai.terms.length);
    // Emails whose words are only in attachments (see below). Whether their box shows is decided
    // before the plain-word rows are dropped, so ticking one box never makes the other appear or go.
    // Only when Outlook answered so (its attachment search lists the email, its body search doesn't).
    const attachOnly = (r) => hasWords && Array.isArray(r.hits) && DeepScore.attachOnly(r.hits);
    if (!showMismatch && mismatch.length) { const drop = new Set(mismatch); list = list.filter((r) => !drop.has(r)); }
    $("mismatchWrap").hidden = !mismatch.length;
    // Same words ticked or not: the line must not change length (and wrap) when toggled.
    $("mismatchText").textContent = "Show " + mismatch.length + " plain-word email" + (mismatch.length === 1 ? "" : "s") +
      " not matching your filters (" + why.join(", ") + ")";
    const userFlags = FLAG_KEYS.filter((k) => $("flag_" + k).checked);
    const beforeFlags = list.length;
    if (userFlags.length) list = list.filter((r) => !userFlags.some((k) => lacks(r, k)));
    const flagHidden = beforeFlags - list.length;
    if (flagHidden !== lastFlagHidden) { lastFlagHidden = flagHidden; renderMessages(); }
    const unseen = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => DeepScore.has(h) || h.place === 'notBody' || /^(attachment|attachments|filename)$/.test(h.field || ''));
    const unseenN = list.filter(unseen).length;
    // Emails where none of your words shows anywhere are Outlook matching loosely: left out,
    // unless that is every email (then there would be nothing to show at all).
    const showUnseen = unseenN > 0 && unseenN === list.length;
    if (!showUnseen) list = list.filter((r) => !unseen(r));
    const unseenHidden = showUnseen ? 0 : unseenN;
    // Emails whose words are only in attachments: kept, with a way to hide them.
    // Counted after the plain-word rows that don't match your filters are left out, so the number
    // is what ticking the box actually adds.
    const attachN = list.filter(attachOnly).length;
    const inclAttach = $("includeAttach").checked;
    $("attachOnlyWrap").hidden = !attachN;
    $("attachOnlyText").textContent = "Include " + attachN + " found only in attachments";
    if (!inclAttach) list = list.filter((r) => !attachOnly(r));
    const attachHidden = inclAttach ? 0 : attachN;
    $("flagbar").hidden = !scored.length;
    const greyCount = list.filter((r) => r.grey).length;
    if ($("hideGrey").checked) list = list.filter((r) => !r.grey);
    const k = sort.key, d = sort.dir;
    list.sort((a, b) => {
      // Equal displayed scores: newest first (then Outlook's own order).
      if (k === "score") return d * (Math.round(Number(a.score) || 0) - Math.round(Number(b.score) || 0)) || (b.ts || 0) - (a.ts || 0) || a.index - b.index;
      if (k === "date") {
        // Real dates when known (placed before undated rows regardless of direction); otherwise Outlook's order.
        if (a.ts && !b.ts) return -1;
        if (!a.ts && b.ts) return 1;
        if (a.ts && b.ts && a.ts !== b.ts) return d * (a.ts - b.ts);
        return -d * (a.index - b.index);
      }
      if (k === "pass") return d * ((a.pass || 0) - (b.pass || 0)) || b.score - a.score;
      if (k === "occ") return d * ((a.occ || 0) - (b.occ || 0)) || b.score - a.score;
      if (k === "subject") return d * subjectSortKey(a.subject).localeCompare(subjectSortKey(b.subject), undefined, { sensitivity: "base" }) || a.index - b.index;
      return d * String(a[k] || "").localeCompare(String(b[k] || ""), undefined, { sensitivity: "base" });
    });
    // One conversation, one row: the first of the thread in the current order, with "+N in thread"
    // to show the others under it. Counts below still include the folded emails (they are shown).
    const listAll = list;
    const folded = DSReportRender.foldThreads(list, openThreads);
    threadView = folded.view;
    list = folded.list;
    lastExportList = listAll.slice();
    syncSortMenu();
    renderTermChips();
    // Your own name (the sender of what is in Sent items) shows as "Me".
    const meName = myName();
    const when = (t) => (t ? new Date(t).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "");
    DSReportRender.renderCards({
      wrap: $("cardsView"), list, ai, meName, when, job, groupBy, sort, fresh, off,
      threadView, collapsedGroups, openedGroups, onToggleThread, syncSortScope
    });
    renderActiveFiltersBar();
    $("empty").hidden = list.length > 0;
    // A search made only of filters (no words) should not tell people to remove words.
    const filterOnly = job.raw && String(job.raw).trim().split(/\s+/).every((t) => /^[-+]?\w+:/.test(t));
    const secs = job.finished && job.started ? ((job.finished - job.started) / 1000).toFixed(1) : null;
    const hiddenLocal = scored.length - keptLocal.length;
    const hiddenExcluded = keptLocal.length - keptNot.length;
    const hiddenFolder = keptNot.length - kept.length;
    const shownN = listAll.length, allN = scored.length;
    // "3 of 51 shown", with what hides the rest behind a toggle.
    const hidList = [];
    const add = (n, t) => { if (n > 0) hidList.push(el("li", { text: n + " " + t })); };
    add(hiddenLocal, "without \u201c" + (info.locals || []).map((l) => l.text).join("\u201d, \u201c") + "\u201d");
    add(hiddenExcluded, "containing excluded \u201c" + (info.nots || []).map((n) => n.text).join("\u201d, \u201c") + "\u201d");
    add(hiddenFolder, "outside the chosen folders");
    add(textHidden, "not matching the filter box");
    add(flagHidden, "hidden by " + (userFlags.map((k) => FLAG_LABEL[k]).join(" + ") || "Only show"));
    add(unseenHidden, "with none of your words visible (most likely Outlook matching loosely)");
    add(attachHidden, "with the words only in attachments");
    add(mismatch.length && !showMismatch ? mismatch.length : 0, "plain-word emails not matching your filters");
    add($("hideGrey").checked ? greyCount : 0, "greyed (their only words are switched off)");
    const hiddenN = allN - shownN;
    // Nothing shown although emails were found: say what hides them (not "try fewer words"), with
    // one click to show them when it is a filter on this page.
    if (!list.length && allN > 0 && hidList.length) {
      const yours = flagHidden + attachHidden + textHidden + hiddenFolder + ($("hideGrey").checked ? greyCount : 0) +
        (mismatch.length && !showMismatch ? mismatch.length : 0);
      const kids = [allN + (allN === 1 ? " email was" : " emails were") + " found" + (job.status === "running" ? " so far" : "") +
        ", but " + (allN === 1 ? "it is" : "all are") + " hidden: " + hidList.map((li) => li.textContent).join("; ") + ". "];
      if (yours > 0) {
        const show = el("button", { type: "button", class: "linkbtn", id: "showHidden", text: "Show them" });
        show.addEventListener("click", showAllHidden);
        kids.push(show);
      }
      $("empty").replaceChildren(...kids);
    } else {
      $("empty").textContent = filterOnly ? "No emails match these filters." : "No emails match. Try fewer must-have words, or check the From and date filters.";
    }
    const summaryNodes = hiddenN > 0
      ? [el("b", { text: String(shownN) }), document.createTextNode(" of " + allN + " shown" + (job.status === "running" ? " so far" : ""))]
      : [document.createTextNode(allN + " email" + (allN === 1 ? "" : "s") + (job.status === "running" ? " so far" : ""))];
    if (hiddenN > 0 && hidList.length) {
      const hw = el("details", { class: "hidwhy", open: hidWhyOpen ? "" : null }, [
        el("summary", { text: hiddenN + " hidden \u25be" }),
        el("ul", null, hidList)
      ]);
      hw.addEventListener("toggle", () => { hidWhyOpen = hw.open; });
      summaryNodes.push(document.createTextNode(" "), hw);
    }
    if (scored.some((r) => r.isNew)) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + scored.filter((r) => r.isNew).length + " new" }));
    if (greyCount && !$("hideGrey").checked) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + greyCount + " greyed" }));
    if (secs) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + secs + " s" }));
    $("summary").replaceChildren(...summaryNodes);
    syncFiltersDrawer();
    renderQcStats(kept.length);
  }

  // Undo every filter of this page that can hide emails (the search itself is unchanged).
  function showAllHidden() {
    FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = false; });
    $("includeAttach").checked = true;
    $("filter").value = "";
    $("folderFilter").value = "all";
    $("hideGrey").checked = false;
    $("showMismatch").checked = true;
    if (off.size) { off.clear(); rescoreAll(); renderTermChips(); }
    renderTable();
  }
  const FLAG_LABEL = { attachment: "Has attachment", unread: "Unread", flagged: "Flagged", important: "Important" };
  function renderActiveFiltersBar() {
    const bar = $("activeFiltersBar");
    if (!bar) return;
    const chips = [];
    const addChip = (label, onClear) => {
      const b = el("button", { type: "button", class: "active-chip", title: "Click to remove filter" }, [
        el("span", { text: label }),
        el("span", { "aria-hidden": "true", text: "\u00d7" })
      ]);
      b.addEventListener("click", onClear);
      chips.push(b);
    };
    const flagLabels = { attachment: "Has attachment", unread: "Unread", flagged: "Flagged", important: "Important" };
    FLAG_KEYS.forEach((k) => {
      if ($("flag_" + k).checked) addChip(flagLabels[k], () => { $("flag_" + k).checked = false; renderTable(); });
    });
    const fVal = $("folderFilter").value;
    if (fVal && fVal !== "all") {
      const fText = $("folderFilter").options[$("folderFilter").selectedIndex].textContent;
      addChip("Folder: " + fText, () => { $("folderFilter").value = "all"; renderTable(); });
    }
    if ($("hideGrey").checked) addChip("Hide greyed", () => { $("hideGrey").checked = false; renderTable(); });
    // Unticked "Include … found in attachments" hides emails too: show it like the other filters.
    if (!$("attachOnlyWrap").hidden && !$("includeAttach").checked) {
      addChip("Attachment-only matches hidden", () => { $("includeAttach").checked = true; renderTable(); });
    }
    off.forEach((norm) => {
      const t = info && info.terms.find((x) => x.norm === norm);
      addChip("Excluded term: " + (t ? t.text : norm), () => {
        off.delete(norm);
        rescoreAll();
        renderTermChips();
        renderTable();
      });
    });
    if (chips.length > 1) {
      const clearAll = el("button", { type: "button", class: "active-chip clear-all", text: "Clear all" });
      clearAll.addEventListener("click", () => {
        FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = false; });
        $("folderFilter").value = "all";
        $("hideGrey").checked = false;
        if (!$("attachOnlyWrap").hidden) $("includeAttach").checked = true;
        if (off.size) { off.clear(); rescoreAll(); renderTermChips(); }
        renderTable();
      });
      chips.push(clearAll);
    }
    bar.hidden = !chips.length;
    bar.replaceChildren(...chips);
  }

  function renderQcStats(resultCount) {
    if (!job || job.status !== "done") { $("qcStats").textContent = ""; return; }
    const st = job.stats || {};
    const searches = st.searchesRun || (job.passes ? job.passes.length : 0);
    const covered = Math.max(st.emailsScanned || 0, scored.length);
    const cached = st.cachedCount || 0;
    const secs = job.finished && job.started ? ((job.finished - job.started) / 1000).toFixed(1) : "0.0";
    $("qcStats").textContent =
      resultCount + (resultCount === 1 ? " result" : " results") + " found over " +
      searches + (searches === 1 ? " search" : " searches") + " covering " +
      covered + (covered === 1 ? " email" : " emails") + " (" + cached + " were cached) in " + secs + " seconds";
  }
  const byKey = new Map();
  const fresh = new Set();
  let pending = 0, resultsShown = false, lastFallbacks = 0;

  // The query as currently counted: terms switched off are left out.
  function activeInfo() {
    if (!off.size) return info;
    return { terms: info.terms.filter((t) => !off.has(t.norm)), nots: info.nots,
      locals: (info.locals || []).filter((l) => !off.has(l.norm)) };
  }
  // Score a row with all terms (to know what it matched) and with the active terms (for the score).
  // A row is greyed when, among the words it has (filters like from: aside), all are switched off.
  function computeRow(sr) {
    const passId = ((job.passes || [])[sr.pass] || {}).id;
    const full = DeepScore.scoreRow(sr, info, passId);
    const act = off.size ? DeepScore.scoreRow(sr, activeInfo(), passId) : full;
    sr.score = act.score;
    sr.sortScore = act.sortScore;
    sr.occ = act.occ;
    sr.hits = full.hits;
    sr.adjust = act.adjust;
    const words = off.size ? full.hits.filter((h) => h.weight && DeepScore.has(h)) : [];
    sr.grey = words.length > 0 && words.every((h) => off.has(h.norm));
    return sr;
  }
  function rescoreAll() { scored.forEach(computeRow); }

  // Score rows we haven't seen yet; returns { changed, added } where `added` is truly new rows.
  function absorbRows() {
    let changed = 0, added = 0;
    const live = new Set();
    (job.rows || []).forEach((r, index) => {
      live.add(r.key);
      const ex = byKey.get(r.key);
      if (ex) {
        // Same email, new state (confirmed by this run, marked new...).
        if (ex.cached !== r.cached || ex.confirmed !== r.confirmed || ex.isNew !== r.isNew || ex.pass !== r.pass ||
            JSON.stringify(ex.places || {}) !== JSON.stringify(r.places || {})) {
          Object.assign(ex, r);
          computeRow(ex);
          changed++;
        }
        return;
      }
      const sr = computeRow(Object.assign({ index }, r));
      byKey.set(r.key, sr);
      scored.push(sr);
      if (resultsShown) fresh.add(r.key);
      changed++;
      added++;
    });
    if (scored.length > live.size) {
      for (let i = scored.length - 1; i >= 0; i--) {
        if (!live.has(scored[i].key)) { byKey.delete(scored[i].key); scored.splice(i, 1); changed++; }
      }
    }
    if (changed && syncSuggestions()) { changed++; if (resultsShown) { renderMessages(); renderChips(); } }
    return { changed, added };
  }
  let hoverUntil = 0;
  document.addEventListener("mousemove", (e) => {
    if (e.target.closest && e.target.closest("#cardsView")) hoverUntil = Date.now() + 1500;
  });
  function userIsReading() {
    return window.scrollY > 40 || Date.now() < hoverUntil || document.activeElement === $("filter") ||
      (document.activeElement && document.activeElement.closest && document.activeElement.closest("#cardsView"));
  }
  function refresh(force) {
    const { changed, added } = absorbRows();
    if (!resultsShown || (!changed && !force)) return;
    if (!force && userIsReading()) {
      // Don't move rows under the reader: offer the new ones instead.
      if (added > 0) {
        pending += added;
        $("pill").replaceChildren(ic("arrowUp"), el("span", { text: pending + " new result" + (pending > 1 ? "s" : "") }));
        $("pill").hidden = false;
      }
      return;
    }
    renderTable();
    setTimeout(() => { fresh.clear(); }, 2500);
  }
  $("pill").addEventListener("click", () => {
    pending = 0;
    $("pill").hidden = true;
    window.scrollTo({ top: 0, behavior: "smooth" });
    renderTable();
    setTimeout(() => fresh.clear(), 2500);
  });
  function showResults() {
    if (!resultsShown) {
      absorbRows(); // first batch: not "new"
      resultsShown = true;
      $("loading").hidden = true;
      $("results").hidden = false;
    }
    renderMessages();
    absorbRows();
    renderTable();
    if (job.status === "done") finishDock();
    else { $("dock").hidden = false; $("dock").classList.remove("out"); }
  }
  // Notes above the table: "did you mean", syntax fallback, Outlook's result limit.
  function renderMessages() {
    const msgs = [];
    const pushMsg = (iconName, kids, pin) => msgs.push({ kind: iconName === "warning" ? "warn" : "info", iconName, kids, pin: !!pin });
    if (job.outlookHidden && job.status === "running") {
      pushMsg("warning", [
        el("b", { text: "Paused:" }),
        " Your browser pauses Outlook when its tab is hidden or covered.",
        EMBED ? " It continues when you come back to this tab." : " ",
        EMBED ? null : el("button", { type: "button", class: "linkbtn", id: "focusOutlookMsg", text: "Show Outlook to continue" })
      ]);
    }
    const sugg = liveSugg || job.suggestions || [];
    if (sugg.length) {
      const kids = ["Did you mean "];
      sugg.forEach((x, idx) => {
        if (idx > 0) kids.push(", ");
        kids.push(el("b", { text: x.fix }), " for \u201c" + x.word + "\u201d");
      });
      kids.push("? Emails with that spelling are included and ranked near the top.");
      pushMsg("info", kids);
    }
    if (job.status === "done" && Object.values(job.passInfo || {}).some((x) => x && x.suggested)) {
      pushMsg("info", [
        "Only emails with all your words were searched. ",
        el("button", { type: "button", class: "linkbtn", id: "anyWordsMsg", text: "Also find emails with any of your words" })
      ], true); // never folded away behind "1 more note": it is the way to the rest of the results
    }
    if (job.status === "done" && job.reusedAt && job.finished && job.reusedAt > job.finished) {
      pushMsg("history", [
        "Shown again from your search at " + new Date(job.finished).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }) + ". ",
        el("button", { type: "button", class: "linkbtn", id: "refreshMsg", text: "Search Outlook again" })
      ]);
    }
    // Remembered emails shown while Outlook is searched; gone once Outlook has confirmed them all.
    const unconfirmed = scored.filter((r) => r.cached && !r.confirmed).length;
    if (job.cache && job.cache.earlier && job.status !== "done" && (unconfirmed || !scored.length)) {
      pushMsg("history", [
        el("b", { text: "Saved results." }),
        " Showing " + job.cache.earlier + " emails remembered from an earlier search" +
          (job.cache.priorAt ? " (last run " + new Date(job.cache.priorAt).toLocaleString() + ")" : "") +
          (job.cache.since
            ? "; checking Outlook only for mail received since the last search (" + new Date(job.cache.since).toLocaleDateString() + "). Press Refresh to search the whole mailbox again."
            : "; searching the whole mailbox again to confirm them.")
      ]);
    }
    if (job.status === "done" && job.cache && job.cache.prior) {
      const nNew = scored.filter((r) => r.isNew).length;
      pushMsg("history", [
        "Compared with this search on " + new Date(job.cache.priorAt).toLocaleString() + ": ",
        el("b", { text: nNew + " new" }),
        "."
      ]);
    }
    if (job.searchedIn) {
      pushMsg("warning", ["Outlook searched only ", el("b", { text: "\u201c" + job.searchedIn + "\u201d" }), ", not all folders. Choose \u201cAll folders\u201d (\u201cTous les dossiers\u201d) beside Outlook\u2019s search box, then Refresh."]);
    }
    if (job.outlookCorrected && !scored.length) {
      pushMsg("warning", [
        "Outlook found nothing for what you typed and offered results for ",
        el("b", { text: "\u201c" + job.outlookCorrected + "\u201d" }),
        " instead. Those are not shown, because they are not matches for your words."
      ]);
    }
    if (job.fallbacks && job.fallbacks.length) {
      const names = job.fallbacks.map((i) => ((job.passes || [])[i] || {}).label).filter(Boolean);
      const pf = personFilters();
      const people = (pf.from.length || pf.notFrom.length ? ["From"] : []).concat(pf.to.length ? ["To"] : []);
      const allFallback = scored.length > 0 && scored.every((r) => r.fallback);
      const scopeNode = allFallback && (job.passes || []).length > 1
        ? "any of your search steps"
        : el("b", { text: names.join(", ") });
      const kids = [
        "No email matched everything for ",
        scopeNode,
        ", so it was retried as plain words, which ignores " + (people.length ? people.join(" and ") + " and other filters" : "filters") + ". ",
        lastMismatch > 0 && !$("showMismatch").checked ? lastMismatch + " of those emails don\u2019t match your filters and are hidden. " : null
      ];
      if (pf.to.length) {
        kids.push("To can\u2019t be checked here: rows marked ", el("b", { text: "Plain words" }), " may not be to " + pf.to.join(" or ") + ".");
      } else {
        kids.push("Rows found this way are marked ", el("b", { text: "Plain words" }), ".");
      }
      pushMsg("warning", kids);
    }
    if (info.locals && info.locals.length) {
      pushMsg("info", [
        "Outlook can't search inside words, so emails without ",
        el("b", { text: info.locals.map((l) => l.text).join(", ") }),
        " in the sender, subject or preview are hidden here."
      ]);
    }
    if (job.status === "done" && job.stoppedByUser) {
      const ran = stepsRun(), all = stepCount();
      pushMsg("warning", [
        "You stopped the search" + (all ? " after step " + Math.max(1, ran) + " of " + all : "") + ", so some matches may be missing. ",
        el("button", { type: "button", class: "linkbtn", id: "refreshMsg", text: "Finish the search" })
      ]);
    }
    const wantFlags = FLAG_KEYS.filter((k) => $("flag_" + k).checked);
    if (job.status === "done" && (job.truncated || (!job.history && scored.length >= 250))) {
      const ours = job.truncated && (job.max || 0) < 1000;
      const head = job.truncated
        ? (ours ? "The search stopped at your limit of " + job.max + " emails (\u201cCollect up to\u201d in Settings), so some matches may be missing."
                : "The search stopped at " + job.max + " emails, so some matches may be missing.")
        : "Outlook returns about 1,000 results per search at most, so older emails may be missing.";
      const btnGroups = [];
      if (job.truncated && wantFlags.length && lastFlagHidden > 0) {
        btnGroups.push([
          el("button", { type: "button", class: "linkbtn", id: "redoFilters", text: "Search again with your filters sent to Outlook" }),
          " (quick: " + lastFlagHidden + " of the emails collected don\u2019t match them)"
        ]);
      }
      if (!job.history) {
        btnGroups.push([
          el("button", { type: "button", class: "linkbtn", id: "digOlder", text: "Search again split by date" }),
          " (slower: one search per year, quarter or month)"
        ]);
      }
      const kids = [head];
      if (btnGroups.length) {
        kids.push(" ");
        btnGroups.forEach((grp, idx) => {
          if (idx > 0) kids.push(". Or ");
          kids.push(...grp);
        });
        kids.push(".");
      }
      // Missing results must never be folded away behind "1 more note".
      pushMsg(job.truncated ? "warning" : "history", kids);
    }
    const shown = (m) => m.kind === "warn" || m.pin; // always visible
    const order = msgs.map((_, i) => i).sort((a, b) => (shown(msgs[a]) ? 0 : 1) - (shown(msgs[b]) ? 0 : 1) || a - b);
    const keep = Math.max(1, order.filter((i) => shown(msgs[i])).length);
    const folded = Math.max(0, order.length - keep);
    const dymNodes = order.map((i, n) => {
      const m = msgs[i];
      return el("div", { class: "msg " + m.kind + (n >= keep ? " more" : "") }, [ic(m.iconName), el("span", null, m.kids)]);
    });
    if (folded) {
      dymNodes.push(el("div", null, [
        el("button", {
          type: "button",
          class: "linkbtn msgmore",
          id: "msgMore",
          text: msgsOpen ? "Fewer notes \u25b4" : folded + " more note" + (folded === 1 ? "" : "s") + " \u25be"
        })
      ]));
    }
    $("dym").replaceChildren(...dymNodes);
    $("dym").classList.toggle("open", msgsOpen);
    $("dym").hidden = !msgs.length;
    const mm = $("msgMore");
    if (mm) mm.addEventListener("click", () => { msgsOpen = !msgsOpen; renderMessages(); });
    const dig = $("digOlder");
    if (dig) dig.addEventListener("click", () => newSearch(job.raw, { history: true, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null }));
    const aw = $("anyWordsMsg");
    if (aw) aw.addEventListener("click", () => newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, anyWords: true }));
    const rm = $("refreshMsg");
    if (rm) rm.addEventListener("click", () => $("refresh").click());
    const rf = $("redoFilters");
    if (rf) rf.addEventListener("click", () => {
      const have = String(job.raw || "").trim();
      const add = wantFlags.map((k) => FLAG_TOKEN[k]).filter((t) => !have.includes(t));
      const base = add.length && /\bOR\b|\|\|/.test(have.replace(/"[^"]*"/g, "")) ? "(" + have + ")" : have;
      newSearch((base + " " + add.join(" ")).trim(), { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, force: true });
    });
    const fo = $("focusOutlookMsg");
    if (fo) fo.addEventListener("click", () => chrome.runtime.sendMessage({ type: "focusOutlook", jobId }));
  }
  // Steps (as listed) that have started reporting, and how many steps there are.
  function stepsRun() {
    const passes = job.passes || [], info = job.passInfo || {};
    const order = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, i) => i);
    return stepGroups(passes, order).filter((g) => g.ids.some((k) => info[k])).length;
  }
  function stepCount() {
    const passes = job.passes || [];
    return stepGroups(passes, passes.map((_, i) => i)).length;
  }
  let dockHideTimers = [];
  function finishDock() {
    dockHideTimers.forEach(clearTimeout);
    dockHideTimers = [];
    toDock("expand"); // results are in: make sure a collapsed dock opens again
    renderSteps();
    renderMessages();
    stopLoading();
    clearInterval(watchdogTimer);
    shownDone = true;
    // A search that ended in an error keeps saying why under the results (not only in a passing toast).
    const prefix = (job.status === "error" && job.error ? job.error + " " : "") +
      (job.truncated ? "Stopped at " + job.max + " emails (change the limit in Settings). " : "") +
      (job.stoppedByUser ? "Stopped early from the Outlook tab. " : "");
    $("note").textContent = scored.length > 0
      ? prefix + "Score = how well each search word matches (exact beats other forms, typos and part-of-word), where it is (subject, then the body, then only an attachment) and how often it shows. Each word says where it is; a word that doesn't show was looked for by Outlook in the body, then in attachments. Point at a score to see how it was worked out. The preview is the start of the body that Outlook shows in its own list."
      : prefix.trim();
    const ran = stepsRun();
    $("dockSub").textContent = job.status === "error"
      ? (job.error || "Search stopped early.")
      : job.stoppedByUser
      ? "Stopped after step " + Math.max(1, ran || (job.passStep || 0) + 1) + " of " + (stepCount() || job.passCount || 1) + " \u00b7 " + scored.length + " emails. Refresh to finish the search."
      : "Search complete \u00b7 " + scored.length + " emails";
    $("dock").classList.add("finished");
    $("dockFill").style.width = "100%";
    $("dockFill").classList.remove("working");
    $("fill").classList.remove("working");
    dockHideTimers.push(
      setTimeout(() => $("dock").classList.add("out"), 2500),
      setTimeout(() => { $("dock").hidden = true; }, 3000)
    );
  }
  function showError(text) {
    stopLoading();
    clearInterval(watchdogTimer);
    $("loading").hidden = true;
    $("results").hidden = true;
    $("error").hidden = false;
    $("errorText").textContent = text;
  }
  const SHOW_AFTER_MS = 5000;
  let showTimer = null;
  let lastLogged = "";
  let paintedSent = false;
  function onJob(j) {
    if (!j) return;
    const sig = [j.status, j.phase, j.passIndex, j.progress, j.count].join("|");
    if (DBG && sig !== lastLogged) { lastLogged = sig; rlog("onJob", { status: j.status, phase: j.phase, pass: j.passIndex, progress: j.progress, count: j.count, cancelled: j.cancelled }); }
    job = j;
    // The dock shows a placeholder until the page has drawn something (not a blank frame).
    if (!paintedSent) { paintedSent = true; requestAnimationFrame(() => requestAnimationFrame(() => toDock("painted"))); }
    syncOpenable();
    syncLegendAttach();
    if (!info) {
      info = DeepScore.extractTerms(job.raw, settings, job.suggestions);
      if (job.folder) $("folderFilter").value = job.folder;
      renderChips();
      renderSave();
    }
    if (job.status === "error" && !resultsShown) return showError(job.error || "Something went wrong.");
    if (!shownDone) updateLoading();
    if (resultsShown) {
      refresh(false);
      const fb = (job.fallbacks || []).length;
      const hid = !!(job.outlookHidden && job.status === "running");
      if (fb !== lastFallbacks || hid !== lastHidden) { lastFallbacks = fb; lastHidden = hid; renderMessages(); }
      if (job.status === "done") renderMessages();
      if (job.status === "done" && !doneScheduled) { doneScheduled = true; renderTable(); finishDock(); }
      else if (job.status === "error" && !doneScheduled) { doneScheduled = true; toast(job.error || "The search stopped early."); finishDock(); }
      return;
    }
    const hasRows = (job.rows || []).length > 0;
    if (job.status === "done" && !doneScheduled) {
      doneScheduled = true;
      if (showTimer) { clearTimeout(showTimer); showTimer = null; }
      // Already finished before this view opened (reused or popped out): show immediately.
      if (job.finished && openedAt - job.finished > 1500) { showResults(); return; }
      // Let the bar reach 100% before swapping in the results.
      setTimeout(showResults, Math.max(500, 1400 - (Date.now() - openedAt)));
      return;
    }
    // Remembered results: show them at once.
    if (hasRows && job.cache && job.cache.earlier && !showTimer) {
      showTimer = setTimeout(showResults, 0);
      return;
    }
    // Otherwise show what we have after 5 seconds; keep adding as more arrive.
    if (hasRows && !showTimer) {
      const wait = Math.max(0, SHOW_AFTER_MS - (Date.now() - Math.min(openedAt, job.started || openedAt)));
      showTimer = setTimeout(showResults, wait);
    }
  }

  // ---------- actions ----------
  let toastTimer;
  function toast(t) {
    $("toast").textContent = t;
    $("toast").hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => ($("toast").hidden = true), 3200);
  }
  // Opening an email drives the Outlook tab, which would break a search still running in it:
  // results can only be opened once the search has finished.
  const canOpen = () => !job || job.status !== "running";
  const syncOpenable = () => { const el = $("results"); if (el) el.classList.toggle("searching", !canOpen()); };
  function openKey(key) {
    if (!key) return;
    if (!canOpen()) { toast("You can open emails once the search has finished."); return; }
    toast("Opening in Outlook\u2026");
    chrome.runtime.sendMessage({ type: "openResult", jobId, key }, (r) => {
      if (r && !r.ok) toast(r.error || "Couldn't open that email.");
      else if (r && r.ok) toDock("collapse"); // Outlook is right here: get out of the way
    });
  }
  // With groups on, the sort only reorders emails inside each group: the Sort tooltip says so, unless the group
  // order already follows the sort (bands follow Best match, years follow the date sort).
  const SORT_TIP = "Change the order of the list. Best match uses the score.";
  function syncSortScope() {
    const wrap = $("sortByWrap");
    if (!wrap) return;
    const word = { band: "band", year: "year", folder: "folder" }[groupBy];
    const follows = (groupBy === "band" && sort.key === "score") || (groupBy === "year" && sort.key === "date");
    wrap.title = word && !follows
      ? SORT_TIP + " Groups keep their " + word + " order, so this sorts the emails inside each " + word + ". Set Group to Flat to sort the whole list."
      : SORT_TIP;
  }
  function syncLayoutUI() {
    $("groupBy").value = groupBy;
    syncSortScope();
  }
  $("groupBy").addEventListener("change", () => {
    groupBy = $("groupBy").value || "band";
    try { chrome.storage.sync.set({ groupBy }); } catch (err) { /* ignore */ }
    syncSortScope();
    if (resultsShown) renderTable();
  });
  $("cardsView").addEventListener("click", (e) => {
    const card = e.target.closest(".gn-card[data-key]");
    if (card) openKey(card.dataset.key);
  });
  $("cardsView").addEventListener("keydown", (e) => {
    const card = e.target.closest(".gn-card[data-key]");
    if (e.key === "Enter" && card) openKey(card.dataset.key);
  });
  function syncSortMenu() {
    const v = sort.key + ":" + sort.dir;
    const opt = Array.from($("sortBy").options).find((o) => o.value === v);
    $("sortBy").value = opt ? v : "custom";
  }
  $("sortBy").addEventListener("change", () => {
    const [k, d] = $("sortBy").value.split(":");
    if (!d) return;
    sort = { key: k, dir: Number(d) };
    renderTable();
  });
  // Term chips: switch a term off or on. Only the scores and greying change; nothing is searched again.
  function renderTermChips() {
    const terms = info.terms.filter((t, i, all) => all.findIndex((x) => x.norm === t.norm) === i); // a word is switched wherever it is asked for
    if (!terms.length) { $("termbar").hidden = true; return; }
    const counts = new Map();
    scored.forEach((r) => new Set((r.hits || []).filter(DeepScore.has).map((h) => h.norm)).forEach((n) => counts.set(n, (counts.get(n) || 0) + 1)));
    $("termChips").replaceChildren(...terms.map((t) => {
      const on = !off.has(t.norm);
      const label = t.local ? "*" + t.text : t.phrase ? "\u201c" + t.text + "\u201d" : t.text;
      return el("button", {
        type: "button",
        class: "term-chip",
        "aria-pressed": String(on),
        "data-norm": t.norm,
        title: on ? "Click to switch off: emails that only matched this are greyed and scores ignore it" : "Click to switch back on"
      }, [
        ic("check"),
        el("span", { text: label }),
        el("span", { class: "n", text: String(counts.get(t.norm) || 0) })
      ]);
    }));
    $("termbar").hidden = false;
  }
  $("termChips").addEventListener("click", (e) => {
    const b = e.target.closest(".term-chip");
    if (!b) return;
    const n = b.dataset.norm;
    if (off.has(n)) off.delete(n); else off.add(n);
    rescoreAll();
    renderTermChips();
    renderTable();
    const again = $("termChips").querySelector('[data-norm="' + CSS.escape(n) + '"]');
    if (again) again.focus();
  });
  $("hideGrey").addEventListener("change", renderTable);
  $("includeAttach").addEventListener("change", renderTable);
  FLAG_KEYS.forEach((k) => { const l = $("flag_" + k).parentElement; l.dataset.tip = l.title || ""; });
  FLAG_KEYS.forEach((k) => $("flag_" + k).addEventListener("change", renderTable));
  $("showMismatch").addEventListener("change", renderTable);

  // Filters popover (Attachment / Unread / Flagged / Important + Folder + Score using)
  let filtersOpen = false;
  function activeFilterCount() {
    let n = off.size;
    if ($("hideGrey").checked) n++;
    FLAG_KEYS.forEach((k) => { if ($("flag_" + k).checked) n++; });
    if ($("folderFilter").value && $("folderFilter").value !== "all") n++;
    if (!$("attachOnlyWrap").hidden && !$("includeAttach").checked) n++;
    if (!$("mismatchWrap").hidden && $("showMismatch").checked) n++;
    return n;
  }
  function syncFiltersDrawer() {
    const panel = $("filtersPanel"), btn = $("filtersToggle");
    if (!panel || !btn) return;
    btn.hidden = false;
    panel.hidden = !filtersOpen;
    btn.setAttribute("aria-expanded", String(filtersOpen));
    const n = activeFilterCount();
    btn.classList.toggle("active", n > 0 || filtersOpen);
    btn.replaceChildren(ic("filter"), el("span", { text: "Filters" + (n ? " (" + n + ")" : "") + " \u25be" }));
  }
  $("filtersToggle").addEventListener("click", (e) => {
    e.stopPropagation();
    filtersOpen = !filtersOpen;
    syncFiltersDrawer();
  });
  document.addEventListener("click", (e) => {
    if (!filtersOpen) return;
    const pop = $("filtersPopWrap");
    const inside = (typeof e.composedPath === "function" && e.composedPath().includes(pop))
      || !!(e.target && e.target.closest && e.target.closest("#filtersPopWrap"));
    if (!inside) {
      filtersOpen = false;
      syncFiltersDrawer();
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && filtersOpen) {
      filtersOpen = false;
      syncFiltersDrawer();
      $("filtersToggle").focus();
    }
  });

  $("folderFilter").addEventListener("change", renderTable);
  $("refresh").addEventListener("click", () => {
    if (!job) return;
    newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: $("folderFilter").value || "all", form: job.form || null, force: true, anyWords: !!job.anyWords });
  });
  // Typing in the filter redraws once the typing pauses, not on every key.
  let filterTimer = null;
  $("filter").addEventListener("input", () => { clearTimeout(filterTimer); filterTimer = setTimeout(renderTable, 150); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "/" && document.activeElement !== $("filter") && !e.target.closest("input, textarea, select")) {
      e.preventDefault(); $("filter").focus();
    }
  });
  $("csv").addEventListener("click", () => {
    // Prefix cells that a spreadsheet would treat as a formula (email text comes from senders).
    const cell = (v) => {
      let t = String(v == null ? "" : v);
      if (/^(?:[\t\r]|[\s\u0000-\u001F]*[=+\-@])/.test(t)) t = "'" + t;
      return '"' + t.replace(/"/g, '""') + '"';
    };
    if (!lastExportList.length) { toast("No visible rows to export."); return; }
    const lines = [["Score", "Hits", "Date", "From", "Subject", "Preview", "Matched", "Found by", "New", "Unread", "Attachment", "Flagged", "Important"].map(cell).join(",")];
    lastExportList.forEach((r) => lines.push([
      r.score, r.occ || 0, r.ts ? DSReportRender.localStamp(r.ts) : r.date, r.from, r.subject, r.preview,
      r.hits.filter(DeepScore.has).map((h) => h.term + " (" + (h.kind ? DeepScore.KIND_LABEL[h.kind] + ", " : "") + DeepScore.placeLabel(h) + ")").join("; "),
      (r.cached && !r.confirmed ? "Earlier search (not confirmed)" : r.fallback ? "Plain words (filters not applied)" : ((job.passes || [])[r.pass] || {}).label || ""),
      r.isNew ? "yes" : "",
      r.unread ? "yes" : "", r.attachment ? "yes" : "", r.flagged ? "yes" : "", r.important ? "yes" : ""].map(cell).join(",")));
    const blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "deep-search-" + ((job.raw || "results").replace(/[^\p{L}\p{N}]+/gu, "-").replace(/^-+|-+$/g, "").slice(0, 40) || "results") + ".csv";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  });
  function newSearch(q, opts) {
    chrome.runtime.sendMessage({
      type: "startJob",
      query: q,
      reuseTab: true,
      history: !!(opts && opts.history),
      folder: (opts && opts.folder) || "all",
      fuzzy: !(opts && opts.fuzzy === false),
      form: (opts && opts.form) || null,
      force: !!(opts && opts.force),
      anyWords: !!(opts && opts.anyWords),
      sourceTabId: job && job.outlookTabId
    });
  }
  let formMounted = false;
  $("newSearch").addEventListener("click", () => {
    const sec = $("newForm");
    if (!formMounted) { DeepSearchForm.mount(sec, { onSubmit: newSearch }); formMounted = true; }
    sec.hidden = !sec.hidden;
    $("newSearch").setAttribute("aria-expanded", String(!sec.hidden));
    if (!sec.hidden) sec.querySelector("input").focus();
  });
  $("retry").addEventListener("click", () => job && newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, force: true, anyWords: !!job.anyWords }));

  // ---------- save this search (encrypted in local storage via background) ----------
  function renderSave() {
    chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      const saved = res.saved || [];
      const on = !!job && saved.some((x) => x.q === job.raw);
      $("save").replaceChildren(ic(on ? "starFilled" : "star"), el("span", { text: on ? "Saved" : "Save search" }));
      $("save").setAttribute("aria-pressed", String(on));
    });
  }
  $("save").addEventListener("click", () => {
    if (!job) return;
    chrome.runtime.sendMessage({
      type: "toggleSaved",
      entry: { q: job.raw, form: job.form || null, history: !!job.history, fuzzy: job.fuzzy !== false, folder: $("folderFilter").value || "all" }
    }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      renderSave();
      toast(res.saved ? "Saved. Find it in the toolbar popup under Saved." : "Removed from saved searches");
    });
  });

  // If Outlook stops reporting progress (tab closed or reloaded), say so instead of spinning forever.
  const watchdogTimer = setInterval(() => {
    if (job && job.status === "running" && !job.outlookHidden && job.updated && Date.now() - job.updated > 60000) {
      const msg = "Outlook stopped responding. Make sure the Outlook tab is still open and signed in, then try again.";
      job.status = "error";
      try { chrome.runtime.sendMessage({ type: "jobProgress", jobId, patch: { status: "error", error: msg } }); } catch (e) { /* ignore */ }
      if (resultsShown) { toast(msg); finishDock(); } else showError(msg);
    }
  }, 5000);

  // ---------- start ----------
  let sawStorageChange = false, loaded = false, changedEarly = false;
  chrome.storage.onChanged.addListener((changes, area) => {
    if (DBG && !changes[KEY] && area === "session") rlog("storage.other", { area, keys: Object.keys(changes).slice(0, 3) });
    if (area === "session" && (changes[KEY] || changes[ROWS])) {
      sawStorageChange = true;
      // Before the emails are read, the search's state alone would show a finished search with 0 emails.
      if (!loaded) { changedEarly = true; return; }
      if (changes[ROWS]) jobRows = changes[ROWS].newValue || [];
      if (changes[KEY]) jobMeta = changes[KEY].newValue;
      if (jobMeta) onJob(withRows(jobMeta));
    }
    if (area === "sync" && changes.groupBy) {
      if (["band", "year", "folder", "none"].includes(changes.groupBy.newValue)) groupBy = changes.groupBy.newValue;
      syncLayoutUI();
      if (resultsShown) renderTable();
    }
  });
  // Read a storage area with a time limit, accepting either the callback or the promise form, so a
  // browser that never answers produces a visible error (and a debug-log line) instead of a bar that never moves.
  function readStorage(area, key) {
    return new Promise((resolve, reject) => {
      let done = false;
      const finish = (fn, v) => { if (done) return; done = true; clearTimeout(timer); fn(v); };
      const timer = setTimeout(() => finish(reject, new Error(area + " storage did not answer within 5 s")), 5000);
      try {
        const p = chrome.storage[area].get(key, (r) => {
          if (chrome.runtime.lastError) finish(reject, new Error(chrome.runtime.lastError.message));
          else finish(resolve, r || {});
        });
        if (p && typeof p.then === "function") p.then((r) => finish(resolve, r || {}), (e) => finish(reject, e));
      } catch (e) { finish(reject, e); }
    });
  }
  let pollTimer = null;
  function stopPolling() { if (pollTimer) { clearInterval(pollTimer); pollTimer = null; } }
  function fetchJobFromBg() {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage({ type: "getJob", jobId }, (res) => {
          if (chrome.runtime.lastError) { resolve(null); return; }
          resolve(res && res.job ? res.job : null);
        });
      } catch (e) { resolve(null); }
    });
  }
  function startPolling() {
    if (pollTimer) return;
    pollTimer = setInterval(async () => {
      if (job && (job.status === "done" || job.status === "error")) { stopPolling(); return; }
      const j = await fetchJobFromBg();
      if (j) { jobMeta = j; jobRows = j.rows || []; onJob(j); }
    }, 400);
  }
  const syncLegendAttach = () => {
    const la = $("legendAttach");
    if (la && la.parentElement) la.parentElement.hidden = !(job && Object.values(job.places || {}).some((p) => p.attachment || p.file));
  };
  (async () => {
    try { settings = Object.assign({}, DeepSearch.DEFAULTS, await readStorage("sync", null)); }
    catch (e) { rlog("start.sync.error", { error: String(e && e.message || e) }); settings = Object.assign({}, DeepSearch.DEFAULTS); }
    syncLegendAttach();
    groupBy = ["band", "year", "folder", "none"].includes(settings.groupBy) ? settings.groupBy : "band";
    syncLayoutUI();
    syncFiltersDrawer();
    let initial = null, usedFallback = false;
    try {
      let r;
      do { changedEarly = false; r = await readStorage("session", [KEY, ROWS]); } while (changedEarly);
      loaded = true;
      jobMeta = r[KEY] || null;
      jobRows = r[ROWS] || (jobMeta && jobMeta.rows) || [];
      initial = withRows(jobMeta);
      rlog("session.get", { found: !!initial, status: initial && initial.status });
    } catch (e) {
      rlog("start.session.error", { error: String(e && e.message || e) });
    }
    loaded = true;
    if (!initial) {
      initial = await fetchJobFromBg();
      usedFallback = !!initial;
      if (initial) { jobMeta = initial; jobRows = initial.rows || []; }
      rlog("bg.getJob", { found: !!initial, status: initial && initial.status });
    }
    if (!initial) return showError("This search has expired. Start a new one from the toolbar icon.");
    startLoading();
    onJob(initial);
    if (initial.status === "running") {
      if (usedFallback) startPolling();
      else setTimeout(() => { if (!sawStorageChange && job && job.status === "running") startPolling(); }, 1500);
    }
  })();
})();

// Outlook on the web: collector orchestration, word/attachment checks, message handling, and page wiring.
// Needs shared.js, icons.js, theme.js, linguistics.js, outlook-parse.js, query.js, form.js, outlook-dom.js, outlook-ui.js.
(function () {
  "use strict";

  const DOM = self.DSOutlookDom;
  const UI = self.DSOutlookUi;
  const {
    BTN_ID, dlog, sleep, waitFor, findSearchInput, runInOutlook, injectedKqls,
    findRows, rowKey, extractRow, myDisplayName, myAddress, scrollParent,
    inSearchMode, listAreaText, noResultsShown, waitWhileHidden, waitForResults, openRow
  } = DOM;
  const { openPanel, closePanel, scheduleShadeSync, injectButtons, openDock, closeDock, setActiveFavicon, dimSoon, showBanner, hideBanner } = UI;

  // This page load: switching accounts reloads Outlook, so a name remembered for an older load of the
  // tab is never taken for the account shown now.
  const PAGE_ID = Math.random().toString(36).slice(2) + Date.now().toString(36);
  const ymdLocal = (ms) => { const d = new Date(ms); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  function report(jobId, patch) {
    try { chrome.runtime.sendMessage({ type: "jobProgress", jobId, patch }); } catch (e) { /* ignore */ }
  }

  // ---------- launching searches from Outlook ----------
  async function deepSearch(raw, opts) {
    raw = String(raw || "").trim();
    const hasBadDate = !!(raw && DeepSearch.badDates && DeepSearch.badDates(raw).length);
    if (!raw || (!hasBadDate && !DeepSearch.hasMinChars(raw))) return false;
    try {
      chrome.runtime.sendMessage({
        type: "startJob",
        query: raw,
        history: !!(opts && opts.history),
        folder: (opts && opts.folder) || "all",
        fuzzy: !(opts && opts.fuzzy === false),
        form: (opts && opts.form) || null
      });
      dimSoon();
    } catch (e) { /* reloaded */ }
    return true;
  }
  function looksLikeCompiledKql(raw) {
    return /\(\(/.test(raw) || (raw.length > 80 && /\bAND\b/.test(raw) && /\bOR\b/.test(raw) && /[()]/.test(raw));
  }
  async function deepSearchFromBox() {
    const input = findSearchInput();
    const raw = input ? input.value.trim() : "";
    const hasBadDate = !!(raw && DeepSearch.badDates && DeepSearch.badDates(raw).length);
    if (!raw || (!hasBadDate && !DeepSearch.hasMinChars(raw)) || injectedKqls.has(raw) || looksLikeCompiledKql(raw)) { openPanel(); return; }
    deepSearch(raw);
  }
  UI.init({ onDeepSearch: deepSearch, onDeepSearchFromBox: deepSearchFromBox });

  // ---------- collecting results & post-search checks ----------
  let activeJob = null, activeRun = 0, openingRow = false;
  const timeFrac = (t0, ms) => 1 - Math.exp(-(Date.now() - t0) / ms);

  // Scroll Outlook's current result list to the end, adding each row's key to `into`.
  async function readWholeList(into, cap, maxMs, idleWait, cancelled, scaled, onHidden, tick) {
    const read = () => findRows().forEach((el) => into.add(rowKey(el)));
    read();
    const first = findRows()[0], sc = first && scrollParent(first);
    if (!sc) return true;
    let deadline = Date.now() + maxMs, idle = 0;
    while (idle < 2 && into.size < cap && Date.now() < deadline && !cancelled()) {
      if (document.hidden) {
        const h0 = Date.now();
        await waitWhileHidden(cancelled, onHidden);
        deadline += Date.now() - h0;
        idle = 0;
        continue;
      }
      const n0 = into.size;
      sc.scrollTop += Math.max(200, sc.clientHeight * 0.85);
      const atBottom = sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4;
      const waitEnd = Date.now() + scaled(atBottom || idle ? idleWait : 450);
      do { await sleep(scaled(120)); read(); } while (Date.now() < waitEnd && !document.hidden && into.size === n0);
      if (document.hidden) { idle = 0; continue; }
      read();
      idle = into.size === n0 && sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4 ? idle + 1 : 0;
      if (tick) tick();
    }
    return idle >= 2;
  }

  // Scroll Outlook's current result list to its end, reading rows as they load. Used by every search step.
  //   grab(): reads the rows on screen     count(): how many emails were found so far     tick(): after each scroll
  //   stop(): ends early (optional)        shortList(): a list this short has no more pages to wait for (optional)
  // Returns true when the end was reached (not on a stop, the limit, a cancel or the time limit).
  async function scrollList(sc, { grab, count, full, stop, shortList, tick, cancelled, scaled, onHidden }) {
    let deadline = Date.now() + 60000, idle = 0;
    while (!full() && idle < 2 && Date.now() < deadline && !cancelled()) {
      if (document.hidden) {
        const h0 = Date.now();
        await waitWhileHidden(cancelled, onHidden);
        deadline += Date.now() - h0;
        continue;
      }
      if (stop && stop()) return false;
      const nBefore = count(), rowsBefore = findRows().length, heightBefore = sc.scrollHeight;
      const grew = () => findRows().length > rowsBefore || sc.scrollHeight > heightBefore;
      const bottom = () => sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4;
      sc.scrollTop += Math.max(200, sc.clientHeight * 0.85);
      const atBottom = bottom();
      const shortEnd = atBottom && !!shortList && shortList();
      const waitEnd = Date.now() + scaled(atBottom ? (shortEnd ? 400 : 2000) : 350);
      while (Date.now() < waitEnd && !document.hidden) {
        await sleep(scaled(150));
        grab();
        if (atBottom && (count() > nBefore || grew())) break;
      }
      if (document.hidden) continue;
      grab();
      idle = count() === nBefore && atBottom && bottom() ? idle + 1 : 0;
      if (idle === 1) {
        if (shortEnd && shortList()) return true;
        // A nudge up and down again makes Outlook load the next page when it missed the scroll.
        sc.scrollTop -= 120;
        await sleep(scaled(200));
        sc.scrollTop = sc.scrollHeight;
        const nudgeEnd = Date.now() + scaled(1500);
        while (Date.now() < nudgeEnd && !document.hidden && !grew()) await sleep(scaled(150));
        if (document.hidden) { idle = 0; continue; }
        grab();
        if (count() > nBefore || grew()) idle = 0;
        else return true;
      }
      tick();
    }
    return idle >= 2;
  }

  async function checkAttachments(jobId, attach, found, cancelled, scaled, onHidden, stopSearch, prog) {
    const fold = self.DSShared.norm;
    const rows = Array.from(found.values()).filter((r) => r.pass === 0 && r.attachment === true && !r.fallback);
    let ran = false;
    for (let k = 0; k < attach.length && k < 4; k++) {
      const a = attach[k];
      const t = fold(a.term);
      const need = rows.filter((r) => !fold([r.from, r.subject, r.preview].join(" ")).includes(t));
      if (!need.length) continue;
      await sleep(scaled(900));
      await waitWhileHidden(cancelled, onHidden);
      if (cancelled()) return ran;
      ran = true;
      showBanner("Deep Search: checking attachments for \u201c" + a.term + "\u201d. Keep this tab visible.", stopSearch);
      const nA = Math.min(4, attach.length), tA = Date.now();
      const progA = (sub) => (prog ? prog((k + sub) / nA) : undefined);
      report(jobId, { phase: "attach", passLabel: a.term, progress: progA(0) });
      const before = new Set(findRows().map(rowKey));
      if (!(await runInOutlook(a.kql))) return ran;
      const wr = await waitForResults(before, cancelled, null, { retrySubmit: () => runInOutlook(a.kql), onHidden });
      if (!wr.ok || cancelled()) return ran;
      if (wr.timedOut && !findRows().length) { dlog("attach.unknown", { term: a.term, why: "no answer" }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      const inBody = new Set();
      let complete = noResultsShown();
      if (!complete) complete = await readWholeList(inBody, 1500, 60000, 1500, cancelled, scaled, onHidden, () => report(jobId, { progress: progA(0.2 + 0.75 * timeFrac(tA, 10000)) }));
      if (cancelled()) return ran;
      if (!complete) { dlog("attach.unknown", { term: a.term, why: "list not read to the end", listed: inBody.size }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      const wordRe = new RegExp("(^|[^a-z0-9])" + t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "([^a-z0-9]|$)");
      const controls = Array.from(found.values()).filter((r) => r.pass === 0 && !r.fallback && wordRe.test(fold(r.preview)));
      const missed = controls.filter((r) => !inBody.has(r.key));
      if (missed.length) { dlog("attach.unknown", { term: a.term, why: "text search missed emails showing the word", controls: controls.length, missed: missed.length }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      const hits = need.filter((r) => !inBody.has(r.key)).map((r) => r.key);
      dlog("attach.done", { term: a.term, inBody: inBody.size, checked: need.length, inAttachment: hits.length });
      report(jobId, { attachDone: { term: a.term, keys: hits } });
    }
    return ran;
  }

  async function checkWords(jobId, words, scopeKql, passes, found, cancelled, scaled, onHidden, stopSearch, prog) {
    let ran = false;
    const rows = Array.from(found.values()).filter((r) => !r.fallback);
    for (let k = 0; k < words.length && k < 5; k++) {
      const w = words[k];
      if (!w || typeof w.kql !== "string" || !w.kql) continue;
      const shows = self.DeepSearch.makeVisibilityTest([w.kql]);
      const visible = (r) => shows({ from: r.from, subject: r.subject, preview: r.preview });
      const proven = (r) => !w.inOr && passes[r.pass] && (!/^any/.test(passes[r.pass].id) || w.must);
      const need = rows.filter((r) => !visible(r) && !proven(r));
      if (need.length < 2) continue;
      await sleep(scaled(600));
      await waitWhileHidden(cancelled, onHidden);
      if (cancelled()) return ran;
      ran = true;
      showBanner("Deep Search: checking which emails contain \u201c" + w.term + "\u201d. Keep this tab visible.", stopSearch);
      const nW = Math.min(5, words.length), tW = Date.now();
      const progW = (sub) => (prog ? prog((k + sub) / nW) : undefined);
      report(jobId, { phase: "words", passLabel: w.term, progress: progW(0) });
      const kql = "(" + scopeKql + ") AND " + w.kql;
      const before = new Set(findRows().map(rowKey));
      if (!(await runInOutlook(kql))) return ran;
      const wr = await waitForResults(before, cancelled, null, { retrySubmit: () => runInOutlook(kql), onHidden });
      if (cancelled()) return ran;
      if (!wr.ok || (wr.timedOut && !findRows().length)) { dlog("words.unknown", { term: w.term, why: "no answer" }); report(jobId, { wordDone: { term: w.term, confirmed: [], absent: [], unknown: true } }); continue; }
      const listed = new Set();
      let complete = noResultsShown() && !findRows().length;
      if (!complete) complete = await readWholeList(listed, 600, 45000, 1200, cancelled, scaled, onHidden,
        () => report(jobId, { progress: progW(0.2 + 0.75 * Math.max(timeFrac(tW, 20000), Math.min(1, listed.size / Math.max(1, rows.length)))) }));
      if (cancelled()) return ran;
      const confirmed = need.filter((r) => listed.has(r.key)).map((r) => r.key);
      const controls = rows.filter(visible);
      const missed = complete ? controls.filter((r) => !listed.has(r.key)).length : 0;
      const trusted = complete && !missed && (controls.length > 0 || listed.size > 0);
      const absent = trusted ? need.filter((r) => !listed.has(r.key)).map((r) => r.key) : [];
      dlog("words.done", { term: w.term, listed: listed.size, complete, checked: need.length, confirmed: confirmed.length, absent: absent.length, controls: controls.length, missed });
      report(jobId, { wordDone: { term: w.term, confirmed, absent, unknown: !trusted } });
    }
    return ran;
  }

  async function collect(jobId, passes, max, order, attach, probe, words, anyWords) {
    max = max || 300;
    let timeScale = 1;
    try {
      timeScale = await new Promise((res) => chrome.storage.local.get("timeScale", (v) => { const n = Number(v && v.timeScale); res(n > 0 && n < 1 ? Math.max(0.1, n) : 1); }));
    } catch (e) { /* keep 1 */ }
    const scaled = (ms) => Math.round(ms * timeScale);
    if (activeJob && activeJob !== jobId) report(activeJob, { status: "error", error: "Replaced by a newer search." });
    const runId = ++activeRun;
    activeJob = jobId;
    dlog("collect", { jobId, runId, max, startPath: location.pathname, passes: passes.map((p) => [p.id, p.kql, !!p.canStop, (p.known || []).length]) });
    const cancelled = () => activeRun !== runId;
    const found = new Map();
    const visible = self.DeepSearch.makeVisibilityTest ? self.DeepSearch.makeVisibilityTest(passes.map((p) => p.kql)) : () => true;
    let shownN = 0;
    const full = () => shownN >= max || found.size >= max * 2;
    const fallbacks = [];
    let deferredFallback = null;
    let anyIncremental = false;
    const total = passes.length;
    if (!Array.isArray(order) || order.length !== total) order = passes.map((_, k) => k);
    const shownTotal = self.DeepSearch.stepGroups(passes, order).length || 1;
    const stepInfo = (i) => self.DeepSearch.stepOf(passes, order, i);
    let step = 0;
    const groups = self.DeepSearch.stepGroups(passes, order);
    const units = Math.max(1, groups.length + (Array.isArray(words) && words.length ? 1 : 0) + (Array.isArray(attach) && attach.length ? 1 : 0));
    let lastPct = 0;
    const unitPct = (u) => (lastPct = Math.max(lastPct, Math.round(8 + 88 * Math.min(1, Math.max(0, u) / units))));
    const pct = (i, frac) => {
      const g = groups.findIndex((x) => x.ids.includes(i));
      if (g < 0) return unitPct(step);
      const ids = groups[g].ids;
      return unitPct(g + (ids.indexOf(i) + Math.min(1, Math.max(0, frac))) / ids.length);
    };

    const stopSearch = () => {
      if (activeRun !== runId) { hideBanner(); return; }
      dlog("stoppedByUser", { jobId });
      activeRun++;
      activeJob = null;
      hideBanner();
      setActiveFavicon(false);
      report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(), stoppedByUser: true });
    };

    const onHidden = (hidden) => report(jobId, { outlookHidden: hidden });
    if (DOM.getRestoring()) {
      await DOM.getRestoring();
      if (cancelled()) return;
    }
    const me = myDisplayName();
    if (me) report(jobId, { me });
    setActiveFavicon(true);
    closePanel();
    showBanner("Deep Search is using this tab. Keep it visible. Results will open when done.", stopSearch);
    const box0 = findSearchInput();
    const startedInFolder = !/\/search\b/i.test(location.pathname) && !inSearchMode() && !(box0 && String(box0.value || "").trim());
    let searchEntered = !startedInFolder;
    let skippedPasses = 0;
    let CAP_NEAR = 900;
    try {
      const v = await new Promise((res) => chrome.storage.local.get("sliceCapNear", (x) => res(Number(x && x.sliceCapNear))));
      if (v > 0 && v < 900) CAP_NEAR = v;
    } catch (e) { /* default */ }
    let mayBeCut = false;
    let DUP_STOP = 35;
    const SHORT_LIST = 20;
    let dupStopCustom = false;
    try {
      const v = await new Promise((res) => chrome.storage.local.get("dupStopAfter", (x) => res(Number(x && x.dupStopAfter))));
      if (v > 0) { DUP_STOP = v; dupStopCustom = true; }
    } catch (e) { /* default */ }
    let best = null, lastQuery = "";
    const lists = [];

    let quickDone = false;
    try {
      if (probe && probe.kql && probe.since > 0 && !cancelled()) {
        const kql = "(" + probe.kql + ") AND received>=" + ymdLocal(probe.since);
        showBanner("Deep Search: checking for new mail since your last search. Keep this tab visible.", stopSearch);
        report(jobId, { phase: "probe", progress: 6 });
        const before = new Set(findRows().map(rowKey));
        const t0 = Date.now();
        dlog("probe.start", { kql, rowsBefore: before.size });
        if (await runInOutlook(kql)) {
          const needFreshList = !searchEntered && before.size > 0;
          const wr = await waitForResults(before, cancelled, null, { requireChange: needFreshList, retrySubmit: () => runInOutlook(kql), onHidden });
          if (cancelled()) return;
          const keys = findRows().map(rowKey), rows = keys.length;
          const known = new Set(passes.flatMap((p) => p.known || []));
          const nothing = noResultsShown() && rows === 0;
          const allKnown = rows > 0 && rows <= 8 && !wr.unchanged && keys.every((k) => known.has(k));
          quickDone = !!(wr.ok && !wr.timedOut && (nothing || allKnown));
          if (wr.ok && (!wr.unchanged || /\/search\b/i.test(location.pathname))) searchEntered = true;
          dlog("probe.done", { ms: Date.now() - t0, rows, allKnown, noResults: noResultsShown(), timedOut: !!wr.timedOut, nothingNew: quickDone });
        }
        if (quickDone) {
          anyIncremental = true;
          passes.forEach((p, i) => {
            if (p.id === "any" && p.suggestOnly && !anyWords) {
              report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 0, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true, suggested: true } });
              return;
            }
            const oldest = p.since ? new Date(ymdLocal(p.since) + "T00:00:00").getTime() : null;
            report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: i === 0 ? 1 : 0, complete: true, earlyStop: true, oldest, fallback: false, quick: true } });
          });
          lastQuery = kql;
        }
      }

      const flushEmpty = (i, meta) => report(jobId, Object.assign({ progress: pct(i, 1), newRows: [] }, meta));

      for (let n = 0; n < total && !quickDone && !full() && !cancelled(); n++) {
        const i = order[n];
        step = n;
        if (passes[i].id === "any" && passes[i].suggestOnly && !anyWords && (found.size > 0 || passes.some((p, j) => j !== i && !/^any/.test(p.id) && (p.known || []).length))) {
          dlog("pass.suggested", { i, found: found.size });
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 0, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true, suggested: true } });
          continue;
        }
        if (passes[i].id === "slice" && !mayBeCut) {
          dlog("pass.unneeded", { i, label: passes[i].label, reason: "no earlier pass was cut short" });
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true } });
          continue;
        }
        if (n > 0) {
          await sleep(scaled(300 + Math.floor(Math.random() * 200)));
          if (cancelled()) return;
        }
        await waitWhileHidden(cancelled, onHidden);
        if (cancelled()) return;
        const pass = passes[i];
        const si = stepInfo(i);
        const bannerCount = () => { if (!cancelled()) showBanner("Deep Search: step " + si.step + " of " + si.total + " (" + si.label + ") \u00b7 " + found.size + " found. Keep this tab visible.", stopSearch); };
        bannerCount();
        const meta = { phase: "pass", passIndex: i, passStep: si.step - 1, passCount: si.total, passLabel: si.label, passStart: Date.now() };
        report(jobId, Object.assign({ progress: pct(i, 0), outlookHidden: false }, meta));
        const before = new Set(findRows().map(rowKey));
        const passT0 = Date.now();
        const sinceMs = pass.since || 0;
        const kql = sinceMs ? "(" + pass.kql + ") AND received>=" + ymdLocal(sinceMs) : pass.kql;
        dlog("pass.start", { i, id: pass.id, kql, incremental: !!sinceMs, rowsBefore: before.size, path: location.pathname, searchEntered });
        if (!(await runInOutlook(kql))) {
          dlog("pass.noSearchBox", { i });
          report(jobId, { status: "error", error: "Couldn't find Outlook's search box in this tab." });
          return;
        }
        const needFreshList = !searchEntered && before.size > 0;
        const wr = await waitForResults(before, cancelled,
          (f) => report(jobId, Object.assign({ progress: pct(i, 0.2 * f) }, meta)),
          { requireChange: needFreshList, retrySubmit: () => runInOutlook(kql), onHidden });
        dlog("pass.waited", { i, ok: wr.ok, timedOut: !!wr.timedOut, unchanged: wr.unchanged, answered: !!wr.answered, seenRequests: DOM.getSearchReqsLen(), ms: Date.now() - passT0, rows: findRows().length, noResults: noResultsShown(), path: location.pathname,
          emptyHints: findRows().length ? undefined : String(listAreaText()).split(/\n+/)
            .map((x) => x.trim()).filter((x) => x.length > 3 && x.length < 160 && /r[ée]sultat|trouv|aucun|result|found|nothing|essay|try|search|recherch/i.test(x)).slice(0, 12) });
        if (!wr.ok) return;
        const corrected = self.DeepSearch.outlookCorrection(listAreaText());
        if (corrected) { dlog("pass.corrected", { i, corrected }); report(jobId, { outlookCorrected: corrected.slice(0, 120) }); }
        if (!wr.unchanged || /\/search\b/i.test(location.pathname)) searchEntered = true;
        if (needFreshList && wr.unchanged && !/\/search\b/i.test(location.pathname)) {
          dlog("pass.skipped", { i, reason: "Outlook stayed on the folder list", path: location.pathname });
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: false, earlyStop: false, fallback: true, skipped: true } });
          if (pass.id !== "slice") mayBeCut = true;
          flushEmpty(i, meta);
          skippedPasses++;
          continue;
        }
        if (sinceMs) anyIncremental = true;
        if (pass.fallback && noResultsShown()) {
          if (!sinceMs && !deferredFallback) deferredFallback = { i, plain: pass.fallback, meta };
          const incOldest = sinceMs ? new Date(ymdLocal(sinceMs) + "T00:00:00").getTime() : null;
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: !!sinceMs, earlyStop: !!sinceMs, oldest: incOldest, fallback: !sinceMs, noResults: true } });
          flushEmpty(i, meta);
          continue;
        }
        const batch = [];
        const passKeys = new Set();
        const known = new Set(pass.known || []);
        const tsOf = new Map();
        let earlyStop = false;
        let sinceNew = 0, dupStop = false;
        const grab = () => findRows().forEach((r) => {
          const k = rowKey(r);
          if (!passKeys.has(k)) sinceNew = found.has(k) ? sinceNew + 1 : 0;
          passKeys.add(k);
          if (!tsOf.has(k)) tsOf.set(k, found.has(k) ? found.get(k).ts : extractRow(r).ts);
          if (found.has(k) || full()) return;
          const row = extractRow(r);
          row.pass = i;
          found.set(k, row);
          if (visible(row)) shownN++;
          batch.push(row);
        });
        const reachedKnown = () => {
          if (!pass.canStop || !pass.prevNewest) return false;
          const tail = findRows().slice(-8);
          return tail.length === 8 && tail.every((r) => {
            const k = rowKey(r), ts = tsOf.get(k);
            return known.has(k) && ts && ts <= pass.prevNewest;
          });
        };
        const flush = (frac) => {
          report(jobId, Object.assign({ progress: pct(i, frac), newRows: batch.splice(0) }, meta));
        };
        if (!noResultsShown()) grab();
        flush(0.25);
        bannerCount();

        const first = findRows()[0];
        const scroller = first && !noResultsShown() && scrollParent(first);
        let complete = !scroller;
        if (!findRows().length && !noResultsShown()) complete = false;
        if (scroller) {
          const scrollT0 = Date.now();
          let reqsSeen = DOM.getSearchReqTotal();
          const atEnd = await scrollList(scroller, {
            grab, full, cancelled, scaled, onHidden, count: () => found.size,
            shortList: () => passKeys.size < SHORT_LIST,
            stop: () => {
              if (DOM.getSearchReqTotal() > reqsSeen) { dlog("pass.paged", { i, rows: passKeys.size }); reqsSeen = DOM.getSearchReqTotal(); }
              if (reachedKnown()) { earlyStop = true; return true; }
              const dupLimit = !dupStopCustom && wr.unchanged ? Math.min(DUP_STOP, 20) : DUP_STOP;
              if (n > 0 && sinceNew >= dupLimit) { dupStop = true; dlog("pass.dupStop", { i, sinceNew, dupLimit, unchanged: !!wr.unchanged, passRows: passKeys.size }); return true; }
              return false;
            },
            tick: () => { bannerCount(); flush(0.25 + 0.7 * timeFrac(scrollT0, 15000)); }
          });
          complete = atEnd || earlyStop;
          scroller.scrollTop = 0;
        }
        if (cancelled()) return;
        flush(1);
        dlog("pass.read", { i, found: found.size, passRows: passKeys.size, complete, earlyStop, ms: Date.now() - passT0 });
        let newest = null, oldest = null;
        passKeys.forEach((k) => {
          const t = tsOf.get(k);
          if (t && (!newest || t > newest)) newest = t;
          if (t && (!oldest || t < oldest)) oldest = t;
        });
        const incremental = !!sinceMs && complete && !full();
        if (incremental) oldest = new Date(ymdLocal(sinceMs) + "T00:00:00").getTime();
        // An incremental earlyStop hit known rows from a previously complete pass, so it doesn't indicate hitting the ~1,000 cap.
        if (pass.id !== "slice" && !((complete || dupStop || earlyStop) && passKeys.size < CAP_NEAR)) mayBeCut = true;
        lastQuery = kql;
        if (passKeys.size) lists.push({ q: lastQuery, n: passKeys.size, i });
        report(jobId, { passDone: {
          i, keys: Array.from(passKeys), scanned: passKeys.size, queriesRun: 1,
          complete: complete && !full(), earlyStop: earlyStop || incremental, newest, oldest, fallback: false, dupStop
        } });
      }
      if (cancelled()) return;

      // Deferred plain-word fallback: only run if EVERY structured pass returned 0 emails.
      if (found.size === 0 && !anyIncremental && deferredFallback && !cancelled()) {
        const fb = deferredFallback;
        const fbMeta = { phase: "pass", passIndex: fb.i, passStep: shownTotal - 1, passCount: shownTotal, passLabel: "Plain words (retry)", passStart: Date.now() };
        dlog("pass.fallback", { i: fb.i, plain: fb.plain });
        if (!cancelled()) showBanner("Deep Search: retrying as plain words \u00b7 0 found. Keep this tab visible.", stopSearch);
        await sleep(scaled(400));
        if (cancelled()) return;
        const before2 = new Set(findRows().map(rowKey));
        if (await runInOutlook(fb.plain)) {
          const wr2 = await waitForResults(before2, cancelled, null, { onHidden });
          if (!wr2.ok || cancelled()) return;
          if (!noResultsShown()) {
            fallbacks.push(fb.i);
            report(jobId, { fallbacks: fallbacks.slice() });
            const fbBatch = [];
            const fbGrab = () => findRows().forEach((r) => {
              const k = rowKey(r);
              if (found.has(k) || full()) return;
              const row = extractRow(r);
              row.pass = fb.i;
              row.fallback = true;
              found.set(k, row);
              if (visible(row)) shownN++;
              fbBatch.push(row);
            });
            const fbFlush = () => {
              if (!cancelled()) showBanner("Deep Search: retrying as plain words \u00b7 " + found.size + " found. Keep this tab visible.", stopSearch);
              if (fbBatch.length) report(jobId, Object.assign({ progress: 96, newRows: fbBatch.splice(0) }, fbMeta));
            };
            fbGrab();
            fbFlush();
            const first = findRows()[0];
            const scroller = first && scrollParent(first);
            if (scroller) {
              await scrollList(scroller, { grab: fbGrab, full, cancelled, scaled, onHidden, count: () => found.size, tick: fbFlush });
              scroller.scrollTop = 0;
            }
            fbFlush();
            lastQuery = fb.plain;
          }
        }
      }
      if (cancelled()) return;

      if (Array.isArray(words) && words.length && found.size && !quickDone) {
        const scope = lists.filter((x) => passes[x.i] && passes[x.i].id !== "slice").sort((a, b) => order.indexOf(b.i) - order.indexOf(a.i))[0];
        if (scope && await checkWords(jobId, words, passes[scope.i].kql, passes, found, cancelled, scaled, onHidden, stopSearch, (f) => unitPct(groups.length + f))) lastQuery = "";
        if (cancelled()) return;
      }
      if (Array.isArray(attach) && attach.length && found.size) {
        if (await checkAttachments(jobId, attach, found, cancelled, scaled, onHidden, stopSearch, (f) => unitPct(units - 1 + f))) lastQuery = "";
        if (cancelled()) return;
      }
      activeJob = null;
      if (skippedPasses > 0 && skippedPasses >= total && found.size === 0) {
        report(jobId, { status: "error", error: "Outlook did not open the search results in this tab, so nothing was searched. Reload Outlook, then try again." });
        return;
      }
      report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(), truncated: full() });
      const most = lists.reduce((m, x) => Math.max(m, x.n), 0);
      best = lists.filter((x) => x.n >= 0.8 * most).sort((a, b) => a.i - b.i)[0] || null;
      if (!best && anyIncremental) {
        const top = passes.reduce((a, p) => ((p.known || []).length > (a ? a.n : 0) ? { q: p.kql, n: p.known.length } : a), null);
        if (top) best = top;
      }
      if (best && best.q !== lastQuery && !cancelled()) {
        dlog("restoreList", { q: best.q, n: best.n });
        DOM.setRestoring(runInOutlook(best.q).then(() => waitFor(() => findRows().length > 0 || noResultsShown(), 10000)).catch(() => {}).then(() => { DOM.setRestoring(null); }));
      }
    } catch (e) {
      if (activeRun === runId) {
        activeJob = null;
        report(jobId, { status: "error", error: "The search stopped unexpectedly in the Outlook tab (" + (e && e.message || e) + "). Reload Outlook and try again." });
      }
      console.warn("Deep Search:", e);
      dlog("collect.error", e);
    } finally {
      if (activeRun === runId) {
        activeJob = null;
        hideBanner();
        setActiveFavicon(false);
      } else if (!activeJob) {
        hideBanner();
        setActiveFavicon(false);
      }
    }
  }

  // ---------- messages & page wiring ----------
  let addressAsks = 0;
  chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
    if (!msg || (sender && sender.id && sender.id !== chrome.runtime.id)) return;
    if (msg.type === "ping") {
      const address = myAddress();
      // Outlook draws its folder pane a moment after its search box and list: worth waiting for only then,
      // and not again for a pane that stays hidden.
      sendResponse({ ok: true, hasSearch: !!findSearchInput(), hasRows: findRows().length > 0, address, pageId: PAGE_ID,
        addressPending: !address && performance.now() < 20000 && addressAsks++ < 4 });
      return;
    }
    if (msg.type === "collect") {
      const passes = msg.passes || [{ id: "all", label: "Search", kql: msg.kql }];
      collect(msg.jobId, passes, msg.max, msg.order, msg.attach, msg.probe && typeof msg.probe === "object" && typeof msg.probe.kql === "string" ? { kql: msg.probe.kql, since: Number(msg.probe.since) || 0 } : null,
        Array.isArray(msg.words) ? msg.words.filter((w) => w && typeof w.term === "string" && typeof w.kql === "string").slice(0, 5).map((w) => ({ term: w.term, kql: w.kql, inOr: !!w.inOr, must: !!w.must })) : [], !!msg.anyWords);
      sendResponse({ ok: true });
      return;
    }
    if (msg.type === "cancelCollect") {
      if (activeJob && activeJob === msg.jobId) {
        dlog("cancelCollect", { jobId: msg.jobId });
        activeRun++;
        activeJob = null;
        hideBanner();
        setActiveFavicon(false);
      }
      sendResponse({ ok: true });
      return;
    }
    if (msg.type === "openDock") {
      openDock(msg.jobId).then((ok) => sendResponse({ ok }));
      return true;
    }
    if (msg.type === "closeDock") { closeDock(); sendResponse({ ok: true }); return; }
    if (msg.type === "openRow") {
      if (openingRow) { sendResponse({ ok: false, error: "Still opening the previous email\u2026" }); return; }
      openingRow = true;
      openRow(msg.key, msg.row, msg.kql).then(sendResponse).finally(() => { openingRow = false; });
      return true;
    }
  });

  document.addEventListener("keydown", (e) => {
    if (e.altKey && e.shiftKey && (e.key === "D" || e.key === "d")) { e.preventDefault(); deepSearchFromBox(); }
  }, true);

  let injectScheduled = false;
  const obs = new MutationObserver(() => {
    if (injectScheduled || document.getElementById(BTN_ID)) return;
    injectScheduled = true;
    requestAnimationFrame(() => { injectScheduled = false; injectButtons(); });
  });
  obs.observe(document.documentElement, { childList: true, subtree: true });
  const themeObs = new MutationObserver(scheduleShadeSync);
  themeObs.observe(document.documentElement, { attributes: true, attributeFilter: ["class", "style", "data-theme"] });
  if (document.body) themeObs.observe(document.body, { attributes: true, attributeFilter: ["class", "style", "data-theme"] });
  if (document.head) themeObs.observe(document.head, { childList: true });
  injectButtons();
})();

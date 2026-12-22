if (typeof importScripts === "function") {
  importScripts("dict.js", "shared.js", "linguistics.js", "outlook-parse.js", "query.js", "score.js", "cache.js");
  try { importScripts("debug.js"); } catch (e) { /* release build: no debug logging */ }
}
// Where a word can be: the body, an attachment's name, inside an attached file, body or file (not read), not in
// the body, or in none of these.
const PLACES = ["body", "attachment", "file", "unsure", "notBody", "none"];
const logKeys = new Map(); // last progress state logged per job, so ticks don't flood the log
const dlog = (ev, data) => { try { if (self.DSLog) self.DSLog.log("bg", ev, data); } catch (e) { /* never break the extension for a log */ } };

const OUTLOOK_PATTERNS = self.DSShared.OUTLOOK_PATTERNS;
const OUTLOOK_RE = self.DSShared.OUTLOOK_RE;

async function getSettings() {
  const stored = await chrome.storage.sync.get(null);
  return Object.assign({}, self.DeepSearch.DEFAULTS, stored);
}

// ---------- job state (kept in session storage so the report page can watch it) ----------
const jobKey = (id) => "job:" + id;
const ctxKey = (id) => "ctx:" + id;
// A search's rows are kept apart from the rest of its state: progress updates (many) then rewrite
// a few hundred bytes, and the rows (up to a few MB) are written only when they change.
const rowsKey = (id) => "rows:" + id;
async function getJobMeta(id) { return (await chrome.storage.session.get(jobKey(id)))[jobKey(id)]; } // without its rows
async function getRows(id) { return (await chrome.storage.session.get(rowsKey(id)))[rowsKey(id)] || []; }
async function getJob(id) {
  const [job, rows] = await Promise.all([getJobMeta(id), getRows(id)]);
  return job ? Object.assign(job, { rows }) : job;
}
// Memory (session storage) is limited (10 MB in Chrome). When it is full: older searches' results go
// first, then half of the remembered rows; if it still doesn't fit, the caller gets the error.
async function setSession(put, keepId) {
  const full = (e) => /quota/i.test(String((e && e.message) || e));
  try { return await chrome.storage.session.set(put); } catch (e) { if (!full(e)) throw e; }
  dlog("session.full", { keep: keepId });
  await pruneJobs(keepId, 0);
  try { return await chrome.storage.session.set(put); } catch (e) { if (!full(e)) throw e; }
  await self.DSCache.shrinkRows(0.5);
  return chrome.storage.session.set(put);
}
async function saveCacheCtx(id, ctx) {
  if (!ctx) return;
  const payload = {
    mailbox: ctx.mailbox,
    prep: { passes: ctx.prep.passes, priorAll: Array.from(ctx.prep.priorAll || []) },
    seenThisRun: Array.from(ctx.seenThisRun || []),
    passState: ctx.passState || {},
    days: ctx.days
  };
  await chrome.storage.session.set({ [ctxKey(id)]: payload }).catch(() => {});
}
async function loadCacheCtx(id) {
  if (cacheCtx.has(id)) return cacheCtx.get(id);
  try {
    const raw = (await chrome.storage.session.get(ctxKey(id)))[ctxKey(id)];
    if (!raw) return null;
    const ctx = {
      mailbox: raw.mailbox,
      prep: { passes: raw.prep && raw.prep.passes || [], priorAll: new Set((raw.prep && raw.prep.priorAll) || []) },
      seenThisRun: new Set(raw.seenThisRun || []),
      passState: raw.passState || {},
      days: raw.days
    };
    cacheCtx.set(id, ctx);
    return ctx;
  } catch (e) { return null; }
}
function clearCacheCtx(id) {
  cacheCtx.delete(id);
  chrome.storage.session.remove(ctxKey(id)).catch(() => {});
}
const writeQueue = new Map();
async function patchJob(id, patch) {
  // Serialize writes per job so progress updates never overwrite each other.
  const prev = writeQueue.get(id) || Promise.resolve();
  const next = prev.then(async () => {
    const job = (await getJobMeta(id)) || { id };
    // Late progress from a cancelled search is dropped (a restart sets `cancelled` explicitly).
    if (job.cancelled && !("cancelled" in patch)) return job;
    // The rows can be megabytes: read only for an update that uses them, not for every progress tick.
    if (patch.newRows || patch.placeDone || patch.status === "done") job.rows = await getRows(id);
    if (patch.cancelled) { clearCacheCtx(id); activeOutlookJobs.delete(job.outlookTabId); }
    const ctx = patch.cancelled ? null : await loadCacheCtx(id);
    let ctxDirty = false;
    patch = Object.assign({}, patch);
    if (patch.newRows) {
      if (ctx) { await annotateRows(ctx, patch.newRows, job); ctxDirty = true; }
      // Results stream in batches; keep the first copy of each email. An email shown from an
      // earlier search is replaced by the fresh copy, which confirms it still matches.
      const rows = job.rows || [];
      const at = new Map(rows.map((r, i) => [r.key, i]));
      patch.newRows.forEach((r) => {
        if (ctx) ctx.seenThisRun.add(r.key);
        // One email known by its conversation's ID, or by that and its date (see rowKey in outlook-dom.js).
        const bar = r.key.lastIndexOf("|"), twin = !at.has(r.key) && r.ts && (bar > 0 ? [r.key.slice(0, bar)] : [r.key + "|" + r.ts]).find((k) => at.has(k) && rows[at.get(k)].cached && rows[at.get(k)].ts === r.ts);
        if (twin) { at.set(r.key, at.get(twin)); at.delete(twin); }
        if (!at.has(r.key)) { at.set(r.key, rows.length); rows.push(r); return; }
        const old = rows[at.get(r.key)];
        // Keep the strictest pass that found it (earlier passes rank higher).
        if (old.cached) rows[at.get(r.key)] = Object.assign(r, { confirmed: old.cached, isNew: false, pass: Math.min(old.pass, r.pass) },
          !job.force && old.ts === (r.ts || null) && old.preview === r.preview ? { placed: r.placed || old.placed, places: r.places || old.places } : null);
        else if (r.pass < old.pass) { old.pass = r.pass; old.fallback = old.fallback && r.fallback; }
      });
      patch.rows = rows;
      patch.count = rows.length;
      delete patch.newRows;
    }
    if (patch.placeDone) {
      // Where Outlook says a word that doesn't show is: marked on the rows, scored on the results page.
      const pd = patch.placeDone, check = (job.placeChecks || []).find((c) => c.id === pd.id);
      delete patch.placeDone;
      patch.stats = Object.assign({}, job.stats || {}, { searchesRun: ((job.stats && job.stats.searchesRun) || 0) + pd.searches });
      if (check) {
        const at = new Map();
        PLACES.forEach((k) => pd[k].forEach((key) => at.set(key, k)));
        const changed = [];
        patch.rows = (patch.rows || job.rows || []).map((r) => {
          const k = at.get(r.key);
          if (!k) return r;
          const n = Object.assign({}, r, { places: Object.assign({}, r.places, { [check.id]: k }) });
          // Kept for a repeat search, except the answers that asking again may settle.
          if (k !== "unsure" && k !== "notBody") { n.placed = Object.assign({}, r.placed, { [check.sig]: k }); if (n.hk) changed.push(n); }
          return n;
        });
        const tally = { term: check.term, unknown: pd.unknown == null ? ((job.places || {})[check.id] || {}).unknown || 0 : pd.unknown };
        PLACES.forEach((k) => { tally[k] = patch.rows.filter((r) => r.places && r.places[check.id] === k).length; });
        patch.places = Object.assign({}, job.places, { [check.id]: tally });
        if (changed.length && ctx) self.DSCache.rememberRows(changed).catch((e) => console.warn("cache", e)); // for a repeat search
      }
    }
    // A pass this search doesn't have (a late or malformed message) changes nothing.
    if (patch.passDone && !(patch.passDone.i >= 0 && patch.passDone.i < (job.passes || []).length)) delete patch.passDone;
    if (patch.passDone) {
      const pd = patch.passDone;
      delete patch.passDone;
      const stats = Object.assign({ searchesRun: 0, emailsScanned: 0, cachedCount: (job.stats && job.stats.cachedCount) || 0 }, job.stats || {});
      if (!pd.unneeded) stats.searchesRun += pd.queriesRun != null ? pd.queriesRun : 1;
      stats.emailsScanned += pd.scanned || (pd.keys ? pd.keys.length : 0);
      patch.stats = stats;
      // What Outlook returned for this pass, shown on the progress list.
      patch.passInfo = Object.assign({}, job.passInfo || {}, { [pd.i]: { scanned: pd.scanned || (pd.keys ? pd.keys.length : 0), skipped: !!pd.skipped, unneeded: !!pd.unneeded, dupStop: !!pd.dupStop, quick: !!pd.quick, noResults: !!pd.noResults, suggested: !!pd.suggested, complete: pd.complete !== false } });
      if (ctx) {
        const keys = pd.keys || [];
        keys.forEach((k) => ctx.seenThisRun.add(k));
        // Stopped early on known emails: the rest of last time's list is taken as still there.
        if (pd.earlyStop) (ctx.prep.passes[pd.i].knownKeys || []).forEach((k) => ctx.seenThisRun.add(k));
        delete pd.keys;
        ctx.passState[pd.i] = pd;
        ctxDirty = true;
        const prior = ctx.prep.passes[pd.i] && ctx.prep.passes[pd.i].prior;
        // Stopped early: the rest of the list is last time's, so keep last time's IDs too.
        const merge = pd.earlyStop && prior ? prior.k : [];
        if (!pd.fallback) {
          // A date-limited (incremental) pass only saw recent mail: keep last time's newest date too.
          const newest = pd.earlyStop && prior && prior.n ? Math.max(pd.newest || 0, prior.n) : pd.newest;
          // Answered by the quick check: keep when this step was last searched step by step, so the
          // one-hour margin counts from that search, not from the quick check.
          const stepped = pd.quick && prior ? (prior.s || prior.t) : null;
          await self.DSCache.recordPass(ctx.mailbox, job.passes[pd.i], keys, pd.complete, newest, merge, stepped)
            .catch((e) => console.warn("cache", e));
        }
      }
    }
    if ((patch.status === "done" || patch.status === "error") && ctx) {
      if (patch.status === "done") {
        // Confirm any cached rows seen (or covered by early stop) in this run.
        const rows = patch.rows || job.rows || [];
        rows.forEach((r) => {
          if (r.cached && !r.confirmed && ctx.seenThisRun.has(r.key)) r.confirmed = "inferred";
        });
        patch.rows = rows;
        patch.count = rows.length;
        patch.newCount = rows.filter((r) => r.isNew).length;
        self.DSCache.prune(ctx.days).catch(() => {});
      }
      clearCacheCtx(id);
      ctxDirty = false;
    }
    if (ctxDirty && ctx) await saveCacheCtx(id, ctx);
    Object.assign(job, patch, { updated: Date.now() });
    if (patch.status === "done" || patch.status === "error") job.outlookHidden = false;
    const { rows, ...meta } = job;
    const put = { [jobKey(id)]: meta };
    if ("rows" in patch) put[rowsKey(id)] = rows || [];
    try {
      await setSession(put, id);
    } catch (e) {
      // Too many results to keep in memory: end the search with what is already saved, and say why.
      dlog("session.tooBig", { id, rows: (rows || []).length, error: String((e && e.message) || e) });
      // cancelled: progress already on its way from the Outlook tab can't turn it back into "running".
      clearCacheCtx(id);
      Object.assign(meta, { status: "error", cancelled: true, error: "Too many results to keep in the browser\u2019s memory. Narrow the search (more words, a person or a date) and search again.", finished: Date.now() });
      await chrome.storage.session.set({ [jobKey(id)]: meta }).catch(() => {});
      if (job.outlookTabId) chrome.tabs.sendMessage(job.outlookTabId, { type: "cancelCollect", jobId: id }).catch(() => {});
      Object.assign(job, meta);
    }
    if (job.status === "done" || job.status === "error") {
      activeOutlookJobs.delete(job.outlookTabId);
    }
    if ((patch.status === "done" || patch.status === "error") && job.reportTabId && !patch.cancelled) {
      chrome.tabs.update(job.reportTabId, { active: true })
        .then((t) => { if (t && t.windowId) chrome.windows.update(t.windowId, { focused: true }).catch(() => {}); })
        .catch(() => {});
    }
    return job;
  });
  const settled = next.catch((e) => { dlog("patchJob.error", { id, error: String((e && e.message) || e) }); });
  writeQueue.set(id, settled);
  settled.finally(() => {
    if (writeQueue.get(id) === settled) writeQueue.delete(id);
  });
  return next;
}
// Keeps the `keep` most recent searches' results (memory only), never a running one or `keepId`.
async function pruneJobs(keepId, keep) {
  keep = keep == null ? 5 : keep;
  const all = await chrome.storage.session.get(null);
  const jobs = Object.entries(all).filter(([k, v]) => k.startsWith("job:") && v && v.id !== keepId && v.status !== "running")
    .sort((a, b) => (b[1].started || 0) - (a[1].started || 0));
  const old = jobs.slice(keep).map(([k]) => k.slice(4));
  if (old.length) await chrome.storage.session.remove(old.flatMap((id) => [jobKey(id), rowsKey(id), ctxKey(id)]));
}

// ---------- Outlook tab ----------
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function ping(tabId) {
  try {
    const r = await chrome.tabs.sendMessage(tabId, { type: "ping" });
    return r && r.ok ? r : null;
  } catch (e) { return null; }
}
async function waitForContent(tabId, timeoutMs, opts) {
  const needRows = !!(opts && opts.needRows);
  const end = Date.now() + timeoutMs;
  let searchSeenAt = 0;
  while (Date.now() < end) {
    const r = await ping(tabId);
    if (r && r.hasSearch) {
      if (!needRows || r.hasRows) {
        if (needRows) await sleep(600); // let Outlook SPA finish hydrating handlers
        return true;
      }
      if (!searchSeenAt) searchSeenAt = Date.now();
      // If mailbox is empty, don't block forever once search box has been stable for 12 s
      // (a cold Outlook tab can take that long to show its list).
      if (Date.now() - searchSeenAt > 12000) return true;
    }
    await sleep(600);
  }
  return false;
}
async function findOutlookTab(preferId, settings, onWait) {
  if (preferId) {
    try {
      const t = await chrome.tabs.get(preferId);
      if (t && OUTLOOK_RE.test(t.url || "")) return t.id;
    } catch (e) { /* closed */ }
  }
  const tabs = await chrome.tabs.query({ url: OUTLOOK_PATTERNS });
  const mail = tabs.find((t) => /\/mail\b/.test(t.url)) || tabs[0];
  if (mail) return mail.id;
  if (onWait) await onWait();
  const created = await chrome.tabs.create({ url: "https://" + self.DeepSearch.sanitizeOutlookHost(settings.outlookHost) + "/mail/", active: false });
  return created.id;
}

// ---------- starting a search ----------
// Track which Outlook tab is currently running which job so tab-close can fail fast.
const activeOutlookJobs = new Map(); // outlookTabId -> jobId

// The mailbox a tab shows: its address (personal or a shared mailbox) and whose it is, after a "#":
//   "a:<hash>"   the account's email address, hashed. Never the display name: one person's two accounts
//                often have the same one, and would then share results.
//   "p:<id>"     the address can't be read (folder pane hidden): this page load only. Switching accounts
//                reloads Outlook, so results are reused within the load and never across accounts.
//   nothing      the tab hasn't answered yet: nothing is reused.
// A tab that just loaded may not show the address yet: it is waited for (up to ~3 s), and an address
// seen earlier in the same page load still counts.
async function mailboxOfTab(t) {
  const base = self.DSCache.mailboxId(t.url), key = "acct:" + t.id;
  let address = "", pageId = "";
  for (let i = 0; i < 7 && !address; i++) {
    const r = await Promise.race([ping(t.id), sleep(1500).then(() => null)]);
    address = r && typeof r.address === "string" ? r.address.trim().slice(0, 320) : "";
    pageId = (r && r.pageId) || pageId;
    if (address || !r || !r.addressPending) break;
    await sleep(450);
  }
  if (address) {
    const id = "a:" + (await self.DSCache.addressHash(address));
    await chrome.storage.session.set({ [key]: { id, pageId } }).catch(() => {});
    return base + "#" + id;
  }
  if (!pageId) return base;
  const seen = (await chrome.storage.session.get(key).catch(() => ({})))[key];
  return base + "#" + (seen && seen.pageId === pageId ? seen.id : "p:" + pageId);
}
// Same mailbox, unless the addresses differ or both accounts are known and differ.
function sameMailbox(a, b) {
  const [ua, aa = ""] = String(a || "").split("#"), [ub, ab = ""] = String(b || "").split("#");
  return ua === ub && !(aa.startsWith("a:") && ab.startsWith("a:") && aa !== ab);
}
// What a search finds is remembered under the account it started in, so it goes on only when the tab surely
// shows that one: the same account, or the same page load whose address has shown up since. A tab that was
// reloaded and can't tell whose mailbox it shows may be another account's.
async function sameAccountNow(started, now, tabId) {
  const a = String(started || "").split("#")[1], b = String(now || "").split("#")[1];
  if (!sameMailbox(started, now)) return false;
  if (!a || a === b) return true;
  if (!b || !a.startsWith("p:")) return false;
  const seen = (await chrome.storage.session.get("acct:" + tabId).catch(() => ({})))["acct:" + tabId];
  return !!seen && "p:" + seen.pageId === a;
}
async function resolveMailboxForId(sourceTabId, settings) {
  if (sourceTabId) {
    try {
      const t = await chrome.tabs.get(sourceTabId);
      if (t && OUTLOOK_RE.test(t.url || "")) return mailboxOfTab(t);
    } catch (e) { /* ignore */ }
  }
  const tabs = await chrome.tabs.query({ url: OUTLOOK_PATTERNS });
  const mail = tabs.find((t) => /\/mail\b/.test(t.url)) || tabs[0];
  if (mail && mail.url) return mailboxOfTab(mail);
  return self.DeepSearch.sanitizeOutlookHost(settings.outlookHost).replace(/^outlook\.(office365|cloud)\./, "outlook.office.") + "/me";
}
const OTHER_ACCOUNT = "Outlook was reloaded or now shows another account or mailbox than the one this search was started in. Search again from that Outlook tab.";

// ---------- repeat-search cache ----------
const cacheCtx = new Map(); // jobId -> { mailbox, prep, seenThisRun, passState, days }
// Words already placed in an email by an earlier search (row.placed) aren't asked again.
function knownPlaces(job, r) {
  const known = (job.placeChecks || []).filter((c) => r.placed && r.placed[c.sig]);
  return known.length ? Object.assign(r, { places: Object.assign({}, r.places, Object.fromEntries(known.map((c) => [c.id, r.placed[c.sig]]))) }) : r;
}
async function annotateRows(ctx, rows, job) {
  await Promise.all(rows.map(async (r) => {
    r.hk = await self.DSCache.h(r.key);
    // New: this pass ran before in this mailbox, the email wasn't in any earlier result, and it is
    // no older than the newest email seen then (same day counts). (Without the date test, a list that Outlook happened
    // to load further this time would make old emails look new.)
    const pp = ctx.prep.passes[r.pass];
    if (pp && pp.prior && pp.prior.n && r.ts && r.ts >= pp.prior.n && !r.fallback && !ctx.prep.priorAll.has(r.hk)) {
      r.isNew = true; r.newSince = pp.prior.t;
    }
  }));
  if (!job.force) {
    const mem = new Map((await self.DSCache.rowsFor(rows.map((r) => r.hk))).map((m) => [m.hk, m]));
    rows.forEach((r) => {
      const m = mem.get(r.hk);
      if (m && m.placed && m.ts === (r.ts || null) && m.preview === r.preview) { r.placed = m.placed; knownPlaces(job, r); }
    });
  }
  await self.DSCache.rememberRows(rows);
}

// What the Outlook tab asks once the steps are done: for each word, the emails where it doesn't show and
// isn't placed yet. strict: the step that found the email requires the word, so it is somewhere in it.
// control: emails showing the word in their text, which a body search must list.
// canary: a day when an email found needs nothing, and none does (see checkPlaces in content.js).
function placeNeeds(job, rows, settings) {
  const passes = job.passes || [], id = (r) => (passes[r.pass] || {}).id || "";
  // The results page's own reading of each row decides what shows, so no word is left without an answer.
  const info = self.DeepScore.extractTerms(job.raw, settings, job.suggestions);
  const shown = rows.map((r) => new Map(self.DeepScore.scoreRow(r, info, id(r)).hits.filter((h) => !h.field || h.field === "body")
    .map((h) => [self.DeepSearch.placeId(h.term, h.phrase), h])));
  const words = (job.placeChecks || []).map((c) => {
    const need = [], control = [], allFallback = rows.every((r) => r.fallback);
    rows.forEach((r, i) => {
      const h = shown[i].get(c.id);
      if (!h) return;
      const strict = !r.fallback && !c.inOr && (c.must || !/^any/.test(id(r)));
      if (h.kind) {
        if (h.kind === "exact" && h.seenIn.includes("preview")) control.push(r.key);
      } else if (!(r.places && r.places[c.id])) {
        if (c.inBody && strict && !r.attachment) return; // body:word, and no file it could be in instead
        // out: found by the plain-word retry only, so it may not match the scope and its absence proves nothing.
        need.push({ key: r.key, clip: !!r.attachment, strict, out: !!r.fallback && !allFallback });
      }
    });
    return { id: c.id, term: c.term, any: c.any, need, control };
  }).filter((w) => w.need.length);
  const day = (r) => { const d = new Date(r.ts); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  const canary = (list) => {
    const keys = new Set(list.flatMap((w) => w.need.map((n) => n.key)));
    const busy = new Set(rows.filter((r) => r.ts && keys.has(r.key)).map(day));
    const r = rows.find((x) => x.ts && !keys.has(x.key) && !busy.has(day(x)));
    return r ? { key: r.key, day: day(r) } : null;
  };
  words.forEach((w) => { w.canary = canary([w]); });
  // The loosest step that found something, without its exclusions: every email found matches it. (Steps
  // exclude differently: NOT "cv" keeps an email with "CVs" that NOT cv drops.)
  const used = rows.map((r) => r.pass).filter((p) => passes[p] && passes[p].id !== "slice");
  const scope = passes[used.length ? Math.max(...used) : passes.findIndex((p) => p.id !== "slice")];
  // The step without quotes finds emails that a later step, with its quotes back, doesn't: scope then has none.
  let kql = scope ? self.DeepSearch.dropExclusions(scope.kql) || scope.kql : "";
  if (used.some((p) => /nquoted$/.test(passes[p].id))) kql = self.DeepSearch.stripWordQuotes(kql);
  // Any email with a date: a list that must have that day's emails shows whether Outlook answered.
  const dated = rows.find((r) => r.ts && !r.fallback);
  return { words, probe: dated ? { key: dated.key, day: day(dated) } : null, read: settings.readUnclear !== false, unread: rows.filter((r) => r.unread).map((r) => r.key), canary: canary(words), scope: kql, fallback: rows.length > 0 && rows.every((r) => r.fallback) };
}

// Shows the results page as a bottom dock in an Outlook tab. false if that tab can't host it
// (no content script, or Outlook's page rules block the frame): the caller then opens a tab.
async function openDockIn(tabId, jobId) {
  if (!tabId) return false;
  try {
    const tab = await chrome.tabs.get(tabId);
    if (!tab || !OUTLOOK_RE.test(tab.url || "")) return false;
    const res = await Promise.race([
      chrome.tabs.sendMessage(tabId, { type: "openDock", jobId }),
      new Promise((r) => setTimeout(() => r(null), 7000))
    ]);
    dlog("openDockIn", { tabId, jobId, ok: !!(res && res.ok) });
    return !!(res && res.ok);
  } catch (e) { dlog("openDockIn.error", e); return false; }
}

// A running search is cancelled when a new one starts. Passes it already finished stay in the cache
// (each is a complete, accurate result); the pass it was in the middle of is never recorded, and
// anything that still arrives from it afterwards is ignored.
async function runningJobs(exceptId) {
  const all = await chrome.storage.session.get(null);
  return Object.entries(all).filter(([k, j]) => k.startsWith("job:") && j && j.id && j.status === "running" && j.id !== exceptId).map(([, j]) => j);
}
async function cancelJob(old, reason) {
  await patchJob(old.id, { status: "error", error: reason, cancelled: true, finished: Date.now() });
  if (old.outlookTabId) await chrome.tabs.sendMessage(old.outlookTabId, { type: "cancelCollect", jobId: old.id }).catch(() => {});
  dlog("cancelled", { id: old.id, raw: old.raw, reason });
}
async function cancelRunningJobs(exceptId) {
  for (const old of await runningJobs(exceptId)) await cancelJob(old, "Cancelled: a newer search was started.");
}

async function startJob({ raw, sourceTabId, reportTabId, dockTabId, history, folder, fuzzy, form, force, anyWords }) {
  raw = String(raw || "").trim();
  const hasBadDate = !!(raw && self.DeepSearch.badDates && self.DeepSearch.badDates(raw).length);
  if (!raw || (!hasBadDate && !self.DeepSearch.hasMinChars(raw))) return null; // one rule for every way in (popup, form, Outlook box, menu, Refresh)
  folder = folder || "all";
  fuzzy = fuzzy !== false;
  const settings = await getSettings();
  const mailbox = await resolveMailboxForId(sourceTabId, settings);
  const id = self.DeepSearch.searchId({ raw, history: !!history, folder, fuzzy, mailbox,
    slice: history ? (Number(settings.historyYears) || 3) + settings.sliceBy : "", // another split setting is another search
    // "Any of your words" asked for is another search: a plain search never shows its wider results.
    settings: self.DeepSearch.searchConfig(settings) + (anyWords ? "|any" : "") });
  const reportUrl = chrome.runtime.getURL("report.html?job=" + id);

  const dockTab = dockTabId || sourceTabId;
  // Deduplicate: an identical, finished search is shown again in the dock (or focused if already in a tab).
  // Without knowing whose mailbox this is (no Outlook tab open yet), nothing found earlier is shown again.
  if (!force && !anyWords && !reportTabId && /#/.test(mailbox)) {
    const prev = await getJobMeta(id);
    if (dockTab && prev && prev.status === "done" && !prev.stoppedByUser && (prev.count || 0) > 0) {
      await cancelRunningJobs(id); // showing another search here must not leave one running behind it
      // Same words, maybe other filters (Has attachment…): they only filter the results page, so the
      // finished search is reused, with this time's filters ticked.
      await patchJob(id, { form: form || null, formAt: Date.now(), reusedAt: Date.now() });
      if (await openDockIn(dockTab, id)) return id;
    }
    const existingTabs = await chrome.tabs.query({ url: reportUrl });
    const reusable = prev && (prev.status === "running" ||
      (prev.status === "done" && !prev.stoppedByUser && (prev.count || 0) > 0));
    dlog("dedupe", { id, tabs: existingTabs.length, status: prev && prev.status, stopped: prev && prev.stoppedByUser, count: prev && prev.count, reuse: !!(existingTabs.length && reusable) });
    if (existingTabs.length && reusable) {
      await patchJob(id, { form: form || null, formAt: Date.now(), reusedAt: Date.now() });
      const tab = existingTabs[0];
      await chrome.tabs.update(tab.id, { active: true });
      await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
      return id;
    }
  }

  const query = self.DeepSearch.buildQuery(raw, settings);
  const years = history ? Number(settings.historyYears) || 3 : 0;
  // A date that doesn't exist (2026-02-31) is not searched: Outlook would quietly search another period.
  const badDates = query.badDates || [];
  const passes = badDates.length ? [] : self.DeepSearch.buildPasses(raw, settings, { history: years, fuzzy });
  // Words to look for in the body, then in attachments, of the emails where they don't show.
  const placeChecks = !passes.length || settings.checkWords === false ? [] : self.DeepSearch.placeChecks(raw, settings, { fuzzy });
  // "Did you mean": words that aren't in the dictionary, with the closest common word (within 1 typo,
  // matching what the typo pass actually searches in Outlook).
  const suggestions = [];
  const deaccent = self.DSShared.norm;
  query.explain.filter((e) => /^(word|must|optional)$/.test(e.kind) && !/[\s:"*]/.test(e.text)).forEach((e) => {
    const fix = self.DeepSearch.suggest(e.text, 1)[0];
    if (fix && self.DeepSearch.lev(deaccent(fix), deaccent(e.text), 1) <= 1 && !suggestions.some((x) => x.word === e.text)) {
      suggestions.push({ word: e.text, fix });
    }
  });
  dlog("startJob", { id, raw, folder, history: !!history, fuzzy, force: !!force, mailbox,
    passes: passes.map((p) => [p.id, p.kql, p.fallback || null]) });
  passes.forEach((p) => { const day = self.DeepSearch.relativeDay(p.kql); if (day) p.day = day; });
  // Only one search can drive the Outlook tab: stop any search still running before starting this one.
  await cancelRunningJobs();
  await patchJob(id, {
    id, raw, kql: query.kql, passes, suggestions, folder, form: form || null, formAt: Date.now(), cancelled: false, mailbox,
    status: "running", phase: "start", progress: 2, outlookHidden: false,
    count: 0, rows: [], started: Date.now(), finished: null, error: null,
    truncated: false, fallbacks: [], outlookCorrected: null, searchedIn: null, cache: null, history: years, fuzzy, force: !!force,
    stoppedByUser: false, reusedAt: null, order: null, passInfo: {}, passStep: null,
    placeChecks, places: null, anyWords: !!anyWords,
    stats: { searchesRun: 0, emailsScanned: 0, cachedCount: 0 },
    // Searching period by period needs room for more results.
    max: years ? Math.max(600, Number(settings.maxResults) || 300) : Number(settings.maxResults) || 300
  });
  if (!passes.length) {
    await patchJob(id, { status: "error", error: badDates.length
      ? "\u201c" + badDates.join("\u201d, \u201c") + "\u201d " + (badDates.length > 1 ? "aren't real dates" : "isn't a real date") + " (YYYY-MM-DD). Fix it and search again."
      : query.local && query.local.length
      ? "Outlook can't search for text inside words on its own. Add at least one whole word, a person or a date, and the results page will then keep only emails containing \u201c" + query.local.join("\u201d, \u201c") + "\u201d."
      : "Nothing to search for. Add a word, a person or a date." });
  } else {
    // Record valid searches in encrypted local search history (auto-pruned by cacheDays).
    self.DSCache.recordHistory({ q: raw, form: form || null, history: !!history, folder, fuzzy }, settings.cacheDays)
      .catch((e) => console.warn("history", e));
  }
  await pruneJobs(id).catch(() => {});

  const activateReport = !passes.length;
  let reportTab;
  let docked = false;
  if (!reportTabId && dockTab) {
    docked = await openDockIn(dockTab, id);
    if (docked) await patchJob(id, { dock: true, dockTabId: dockTab });
  }
  if (docked) {
    // Shown inside the Outlook tab: no extra tab.
  } else if (reportTabId) {
    reportTab = await chrome.tabs.update(reportTabId, { url: reportUrl, active: activateReport });
  } else {
    // Automatic fallback when the dock can't host the frame (e.g. Outlook CSP, or started outside Outlook).
    const existingTabs = await chrome.tabs.query({ url: reportUrl });
    if (existingTabs.length) {
      reportTab = await chrome.tabs.update(existingTabs[0].id, { url: reportUrl, active: activateReport });
      if (activateReport) await chrome.windows.update(reportTab.windowId, { focused: true }).catch(() => {});
    } else {
      let index;
      try { if (sourceTabId) index = (await chrome.tabs.get(sourceTabId)).index + 1; } catch (e) { /* ignore */ }
      reportTab = await chrome.tabs.create({ url: reportUrl, active: activateReport, index });
    }
  }
  if (reportTab) await patchJob(id, { reportTabId: reportTab.id });

  if (!passes.length) return id;
  runCollect(id, sourceTabId, settings).catch((e) =>
    patchJob(id, { status: "error", error: String(e && e.message || e) }));
  return id;
}

// When this browser session began (session storage is emptied when the browser closes). Set the
// first time it is asked for, so anything remembered from before then is from an earlier session.
async function sessionStart() {
  try {
    const v = await chrome.storage.session.get("ds:sessionStart");
    if (v && v["ds:sessionStart"]) return v["ds:sessionStart"];
    const t = Date.now();
    await chrome.storage.session.set({ "ds:sessionStart": t });
    return t;
  } catch (e) { return Date.now(); }
}

async function runCollect(id, sourceTabId, settings) {
  const job = await getJobMeta(id);
  const sessionAt = await sessionStart(); // every search, Refresh included, marks the session as started
  // Remembered results first, so the results page can show them straight away, before Outlook is even ready.
  let passes = job.passes;
  let probe = null;
  if (settings.cache !== false) {
    try {
      const mailbox = job.mailbox || await resolveMailboxForId(sourceTabId, settings);
      // "Any of your words" left as a suggestion: what it found on an earlier run isn't shown unless asked.
      const prep = await self.DSCache.prepare(mailbox, job.passes, { hide: (p) => p.id === "any" && p.suggestOnly && !job.anyWords });
      const ctx = { mailbox, prep, seenThisRun: new Set(), passState: {}, days: Number(settings.cacheDays) || 30 };
      cacheCtx.set(id, ctx);
      // Incremental search: a pass read to the end last time only needs mail received since that
      // search ran (a day earlier, as Outlook filters by date, not time). Older mail comes from memory.
      const hasDate = /\b(received|sent)\s*(:|>|<|=)/i.test(job.raw);
      const DAY = 864e5;
      passes = job.passes.map((p, i) => {
        const pi = prep.passes[i];
        const lastRun = pi.prior && pi.prior.t;
        const since = pi.canStop && lastRun && p.id !== "slice" && !hasDate && settings.incremental !== false
          ? lastRun - DAY : 0;
        return Object.assign({}, p, { known: pi.knownKeys, canStop: pi.canStop, prevNewest: pi.prevNewest, since });
      });
      // Refresh / Retry: start from scratch. Nothing remembered is shown or used to stop early,
      // but this run's results are still saved for next time.
      if (job.force) {
        prep.cachedRows = []; prep.anyPrior = false; prep.priorAt = null;
        prep.passes.forEach((p) => { p.knownKeys = []; p.canStop = false; p.prevNewest = null; p.prior = null; });
        passes = job.passes.map((p) => Object.assign({}, p, { known: [], canStop: false, prevNewest: null, since: 0 }));
      }
      // Repeat search within the margin: one "anything new?" question for every step first.
      if (!job.force && settings.incremental !== false) {
        const lastStepped = prep.passes.map((pi) => pi.prior ? (pi.prior.s || pi.prior.t) : 0);
        // "Any of your words" left as a suggestion isn't part of this search: it doesn't block the quick
        // check (it stays a suggestion), unless this run is the one that asks for it.
        const qi = passes.map((_, i) => i).filter((i) => !(passes[i].id === "any" && passes[i].suggestOnly && !job.anyWords));
        probe = self.DeepSearch.quickCheckFor(qi.map((i) => passes[i]), qi.map((i) => lastStepped[i]), sessionAt, Date.now());
      }
      await saveCacheCtx(id, ctx);
      const shown = prep.cachedRows.map((r) => knownPlaces(job, r));
      // Show what we already know straight away; the search then confirms it and adds new mail.
      await patchJob(id, { rows: shown, count: shown.length,
        stats: { searchesRun: 0, emailsScanned: 0, cachedCount: shown.length },
        cache: { prior: prep.anyPrior, priorAt: prep.priorAt, since: Math.max(0, ...passes.map((p) => p.since || 0)) || null, earlier: prep.cachedRows.length } });
      dlog("cachePrepared", { id, force: !!job.force, cachedRows: prep.cachedRows.length,
        passes: prep.passes.map((p) => ({ prior: !!p.prior, priorKeys: p.prior ? p.prior.k.length : 0, complete: p.prior ? !!p.prior.c : null, canStop: p.canStop, known: p.knownKeys.length })) });
    } catch (e) { console.warn("cache unavailable", e); dlog("cacheError", e); }
  } else dlog("cacheOff", { id });
  const tabId = await findOutlookTab(sourceTabId, settings, () =>
    patchJob(id, { phase: "opening", progress: 4 }));
  dlog("runCollect", { id, outlookTabId: tabId });
  // Make sure Outlook is the active visible tab of its window while collecting, so Chromium
  // doesn't pause requestAnimationFrame and Outlook's virtualized result list.
  try {
    const tab = await chrome.tabs.update(tabId, { active: true });
    if (tab && tab.windowId) await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
  } catch (e) { /* ignore */ }
  await patchJob(id, { outlookTabId: tabId, phase: "connecting", progress: 6 });
  activeOutlookJobs.set(tabId, id);
  const ready = await waitForContent(tabId, 45000);
  if (!ready) {
    await patchJob(id, { status: "error", error: "Outlook didn't finish loading, or you're signed out. Open Outlook in a tab, sign in, then search again." });
    return;
  }
  dlog("contentReady", { id, ready });
  // The tab must still show the mailbox and account the search was started for (and cached under).
  try {
    let now = await mailboxOfTab(await chrome.tabs.get(tabId));
    // Outlook too busy to answer: ask again rather than guess.
    for (let i = 0; i < 4 && !/#/.test(now); i++) { await sleep(500); now = await mailboxOfTab(await chrome.tabs.get(tabId)); }
    if (job.mailbox && !(await sameAccountNow(job.mailbox, now, tabId))) {
      dlog("collect.otherAccount", { id });
      await patchJob(id, { status: "error", error: OTHER_ACCOUNT });
      return;
    }
    // Started with no Outlook tab open (or before it showed who is signed in): from here on the search
    // belongs to that account, and what it finds is remembered under it, like any later search.
    if (now !== job.mailbox && /#/.test(now) && !/#/.test(job.mailbox || "")) {
      job.mailbox = now;
      await patchJob(id, { mailbox: now });
      const ctx = await loadCacheCtx(id);
      if (ctx) { ctx.mailbox = now; await saveCacheCtx(id, ctx); }
    }
  } catch (e) { /* tab gone: the collect below reports it */ }
  // Always strict to loose. (Running first the pass that found the most last time put "Any of your
  // words" first on repeat searches: being the loosest, it always finds the most, and its loose
  // matches then filled the "Collect up to" limit before the strict passes ran.)
  const order = passes.map((_, i) => i);
  dlog("passOrder", { id, order });
  await patchJob(id, { order: order.slice() }); // the results page lists the steps in the order they run
  { const cur = await getJobMeta(id); if (cur && cur.cancelled) { dlog("collect.skippedCancelled", { id }); return; } }
  // The content script reports progress and results with "jobProgress" messages.
  try {
    dlog("quickCheck", { id, probe: probe ? { kql: probe.kql, since: probe.since } : null });
    await chrome.tabs.sendMessage(tabId, { type: "collect", jobId: id, passes, order, max: job.max, places: (job.placeChecks || []).length > 0, anyWords: !!job.anyWords, probe });
  } catch (e) {
    await patchJob(id, { status: "error", error: "Lost contact with the Outlook tab. Reload Outlook and try again." });
  }
}

async function openResult({ jobId, key }) {
  const job = await getJob(jobId);
  if (!job) return { ok: false, error: "This search has expired. Run it again." };
  // Opening an email drives the Outlook tab, which would break a search still running in it.
  if (job.status === "running" || (await runningJobs()).length) return { ok: false, error: "You can open emails once the search has finished." };
  const settings = await getSettings();
  const row = (job.rows || []).find((r) => r.key === key);
  dlog("openResult", { jobId, status: job.status, hasRow: !!row });

  const tabId = await findOutlookTab(job.outlookTabId, settings);
  if (tabId !== job.outlookTabId) await patchJob(jobId, { outlookTabId: tabId });
  const tab = await chrome.tabs.update(tabId, { active: true });
  await chrome.windows.update(tab.windowId, { focused: true });
  dlog("openResult.opened", { tabId });
  if (!(await waitForContent(tabId, 45000))) { dlog("openResult.notReady", { tabId }); return { ok: false, error: "Outlook isn't ready." }; }
  // An email is opened only in the account it was found in.
  if (job.mailbox && !(await sameAccountNow(job.mailbox, await mailboxOfTab(await chrome.tabs.get(tabId)), tabId))) {
    return { ok: false, error: "This email was found in another account or mailbox than the one Outlook shows now, or Outlook was reloaded and doesn't show whose mailbox it is (show its folder pane, or search again)." };
  }
  try {
    const pass = row && job.passes && job.passes[row.pass];
    const res = await chrome.tabs.sendMessage(tabId, { type: "openRow", key, row, kql: pass ? pass.kql : job.kql });
    dlog("openResult.done", { ok: res && res.ok, error: res && res.error });
    return res;
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

// ---------- wiring ----------
chrome.runtime.onInstalled.addListener(() => {
  chrome.contextMenus.removeAll(() => {
    chrome.contextMenus.create({
      id: "m365-deep-search",
      title: "Deep search Outlook for “%s”",
      contexts: ["selection"]
    }, () => { void chrome.runtime.lastError; });
  });
});

chrome.contextMenus.onClicked.addListener((info, tab) => {
  if (info.menuItemId === "m365-deep-search" && info.selectionText) {
    startJob({ raw: info.selectionText.trim(), sourceTabId: tab && tab.id }).then((id) => {
      if (id) return;
      // Too short to search: no page to show it on, so flag it on the toolbar icon for a moment.
      chrome.action.setBadgeText({ text: "!" });
      setTimeout(() => chrome.action.setBadgeText({ text: "" }), 3000);
    }).catch(() => {});
  }
});

chrome.tabs.onRemoved.addListener((tabId) => {
  chrome.storage.session.remove("acct:" + tabId).catch(() => {});
  const jobId = activeOutlookJobs.get(tabId);
  if (jobId) {
    activeOutlookJobs.delete(tabId);
    patchJob(jobId, { status: "error", error: "The Outlook tab was closed before the search finished." }).catch(() => {});
    return;
  }
  // If the MV3 service worker restarted mid-search, activeOutlookJobs may be empty: check session storage.
  runningJobs().then((jobs) => {
    jobs.filter((j) => j.outlookTabId === tabId).forEach((j) => {
      patchJob(j.id, { status: "error", error: "The Outlook tab was closed before the search finished." }).catch(() => {});
    });
  }).catch(() => {});
});

const clipKey = self.DSShared.clipKey;
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || (sender && sender.id && sender.id !== chrome.runtime.id)) return;
  const fromPage = typeof sender.url === "string" && sender.url.startsWith(chrome.runtime.getURL(""));
  if (msg.type === "startJob" || msg.type === "deepSearch") {
    const sourceTabId = msg.sourceTabId || (sender.tab && sender.tab.id);
    // The results page inside the dock is an iframe of the Outlook tab: never navigate that tab.
    const fromDock = !!(sender && sender.tab && sender.frameId > 0);
    const reportTabId = msg.reuseTab && sender.tab && !fromDock ? sender.tab.id : undefined;
    startJob({
      raw: msg.query,
      sourceTabId,
      reportTabId,
      dockTabId: fromDock ? sender.tab.id : undefined,
      history: !!msg.history,
      folder: msg.folder || "all",
      fuzzy: msg.fuzzy !== false,
      form: msg.form || null,
      force: !!msg.force,
      anyWords: !!msg.anyWords
    })
      .then((id) => sendResponse({ ok: !!id, jobId: id }))
      .catch((e) => sendResponse({ ok: false, error: String(e) }));
    return true;
  }
  if (msg.type === "keepalive") {
    sendResponse({ ok: true });
    return;
  }
  if (msg.type === "openOptions") {
    chrome.runtime.openOptionsPage();
    return;
  }
  if (msg.type === "dslog") {
    if (self.DSLog && msg.e && typeof msg.e === "object") self.DSLog.log(String(msg.e.src || "content"), String(msg.e.ev), msg.e.data);
    return;
  }
  if (msg.type === "jobProgress" && typeof msg.jobId === "string" && msg.patch && typeof msg.patch === "object") {
    // Allowlist fields from content-script progress updates so a compromised page cannot inject arbitrary job state.
    // Who may report what: the results page (an extension page, also when docked in Outlook) only
    // that Outlook stopped answering; everything else comes from the content script of the Outlook tab
    // running this search, and from no other tab.
    const rawPt = fromPage ? { status: msg.patch.status === "error" ? "error" : undefined, error: msg.patch.error } : msg.patch;
    if (fromPage && !rawPt.status) return;
    const pt = {};
    if (typeof rawPt.phase === "string") pt.phase = rawPt.phase.slice(0, 40);
    if (typeof rawPt.status === "string" && /^(running|done|error)$/.test(rawPt.status)) pt.status = rawPt.status;
    if (typeof rawPt.error === "string") pt.error = rawPt.error.slice(0, 400);
    if (typeof rawPt.searchedIn === "string") pt.searchedIn = rawPt.searchedIn.slice(0, 80);
    if (typeof rawPt.outlookCorrected === "string") pt.outlookCorrected = rawPt.outlookCorrected.slice(0, 120);
    if (typeof rawPt.me === "string" && rawPt.me.trim()) pt.me = rawPt.me.trim().slice(0, 120);
    if (typeof rawPt.progress === "number" && Number.isFinite(rawPt.progress)) pt.progress = Math.max(0, Math.min(100, rawPt.progress));
    if (typeof rawPt.passIndex === "number" && Number.isInteger(rawPt.passIndex)) pt.passIndex = rawPt.passIndex;
    if (typeof rawPt.passCount === "number" && Number.isInteger(rawPt.passCount)) pt.passCount = rawPt.passCount;
    if (typeof rawPt.passStep === "number" && Number.isInteger(rawPt.passStep)) pt.passStep = rawPt.passStep;
    if (typeof rawPt.passLabel === "string") pt.passLabel = rawPt.passLabel.slice(0, 120);
    if (typeof rawPt.passStart === "number" && Number.isFinite(rawPt.passStart)) pt.passStart = rawPt.passStart;
    if (typeof rawPt.finished === "number" && Number.isFinite(rawPt.finished)) pt.finished = rawPt.finished;
    if (typeof rawPt.truncated === "boolean") pt.truncated = rawPt.truncated;
    if (typeof rawPt.stoppedByUser === "boolean") pt.stoppedByUser = rawPt.stoppedByUser;
    if (typeof rawPt.outlookHidden === "boolean") pt.outlookHidden = rawPt.outlookHidden;
    if (Array.isArray(rawPt.fallbacks)) pt.fallbacks = rawPt.fallbacks.filter((n) => Number.isInteger(n) && n >= 0).slice(0, 40);
    if (Array.isArray(rawPt.newRows)) {
      pt.newRows = rawPt.newRows.filter((r) => r && typeof r === "object" && typeof r.key === "string").slice(0, 200).map((r) => ({
        key: clipKey(String(r.key)),
        from: String(r.from || "").slice(0, 300),
        subject: String(r.subject || "").slice(0, 500),
        preview: String(r.preview || "").slice(0, 800),
        folder: String(r.folder || "").slice(0, 100),
        date: String(r.date || "").slice(0, 100),
        ts: typeof r.ts === "number" && Number.isFinite(r.ts) ? r.ts : null,
        text: String(r.text || "").slice(0, 1200),
        unread: !!r.unread,
        attachment: !!r.attachment,
        flagged: !!r.flagged,
        important: !!r.important,
        pass: Number.isInteger(r.pass) && r.pass >= 0 ? r.pass : 0,
        fallback: !!r.fallback
      }));
    }
    if (rawPt.passDone && typeof rawPt.passDone === "object") {
      const d = rawPt.passDone;
      pt.passDone = {
        i: Number.isInteger(d.i) ? d.i : 0,
        keys: Array.isArray(d.keys) ? d.keys.filter((k) => typeof k === "string").slice(0, 2000).map(clipKey) : [],
        scanned: Number.isFinite(Number(d.scanned)) ? Math.max(0, Number(d.scanned)) : 0,
        queriesRun: Number.isFinite(Number(d.queriesRun)) ? Math.max(0, Number(d.queriesRun)) : 1,
        complete: !!d.complete,
        earlyStop: !!d.earlyStop,
        newest: typeof d.newest === "number" && Number.isFinite(d.newest) ? d.newest : null,
        oldest: typeof d.oldest === "number" && Number.isFinite(d.oldest) ? d.oldest : null,
        fallback: !!d.fallback,
        skipped: !!d.skipped,
        unneeded: !!d.unneeded,
        dupStop: !!d.dupStop,
        quick: !!d.quick,
        noResults: !!d.noResults,
        suggested: !!d.suggested
      };
    }
    if (rawPt.placeDone && typeof rawPt.placeDone === "object" && typeof rawPt.placeDone.id === "string") {
      const d = rawPt.placeDone, ks = (a) => Array.isArray(a) ? a.filter((k) => typeof k === "string").slice(0, 2000).map(clipKey) : [];
      const n = (v, max) => Math.max(0, Math.min(max, Math.round(Number(v)) || 0));
      pt.placeDone = Object.assign({ id: d.id.slice(0, 200), unknown: d.unknown == null ? null : n(d.unknown, 2000), searches: n(d.searches, 5) },
        Object.fromEntries(PLACES.map((k) => [k, ks(d[k])])));
    }
    const logKey = [pt.phase, pt.passIndex, pt.status, pt.error, pt.stoppedByUser].join("|");
    const worth = pt.status || pt.error || pt.passDone || pt.newRows || pt.fallbacks || logKeys.get(msg.jobId) !== logKey;
    logKeys.set(msg.jobId, logKey);
    if (worth) dlog("progress", { id: msg.jobId, phase: pt.phase, pass: pt.passIndex, progress: pt.progress, status: pt.status, error: pt.error,
      newRows: pt.newRows ? pt.newRows.length : undefined, stopped: pt.stoppedByUser,
      passDone: pt.passDone ? { i: pt.passDone.i, scanned: pt.passDone.scanned, queries: pt.passDone.queriesRun, complete: pt.passDone.complete,
        earlyStop: pt.passDone.earlyStop, fallback: pt.passDone.fallback, skipped: pt.passDone.skipped } : undefined });
    getJobMeta(msg.jobId).then((cur) => {
      if (!cur || (fromPage && cur.status !== "running") || (!fromPage && !(sender.tab && cur.outlookTabId === sender.tab.id))) {
        dlog("progress.ignored", { id: msg.jobId, known: !!cur, tab: sender.tab && sender.tab.id, owner: cur && cur.outlookTabId });
        return null;
      }
      return patchJob(msg.jobId, pt);
    }).then((j) => {
      if (j && (pt.status === "done" || pt.status === "error")) {
        logKeys.delete(msg.jobId);
        if (self.DSLog) dlog("jobEnd", { id: msg.jobId, status: pt.status, count: j && j.count, error: pt.error });
      }
      sendResponse({ ok: true });
    }).catch((e) => { dlog("jobProgress.error", { id: msg.jobId, error: String((e && e.message) || e) }); sendResponse({ ok: false }); });
    return true;
  }
  if (msg.type === "placeNeeds" && typeof msg.jobId === "string") {
    getJobMeta(msg.jobId).then(async (job) => {
      if (!job || job.cancelled || !sender.tab || job.outlookTabId !== sender.tab.id) return sendResponse(null);
      await (writeQueue.get(msg.jobId) || Promise.resolve()).catch(() => {}); // the last emails found are being saved
      sendResponse(placeNeeds(job, await getRows(msg.jobId), await getSettings()));
    }).catch(() => sendResponse(null));
    return true;
  }
  if (msg.type === "downloadDebugLog") {
    if (!fromPage) { sendResponse({ ok: false, error: "Forbidden" }); return; }
    if (!self.DSLog) { sendResponse({ ok: false, error: "Debug logging is disabled in release builds." }); return; }
    self.DSLog.save(msg.jobId || "latest").then(sendResponse).catch((e) => sendResponse({ ok: false, error: String(e) }));
    return true;
  }
  // Closing the results panel while its search runs stops that search (nothing from the interrupted
  // pass is cached; finished passes stay).
  if (msg.type === "dockClosed" && msg.jobId && sender.tab) {
    getJobMeta(msg.jobId).then(async (job) => {
      if (job && job.status === "running" && job.dockTabId === sender.tab.id) await cancelJob(job, "Cancelled: the results panel was closed.");
      sendResponse({ ok: true });
    }).catch(() => sendResponse({ ok: false }));
    return true;
  }
  if (msg.type === "popOutReport" && msg.jobId && sender.tab) {
    const fromTab = sender.tab.id;
    chrome.tabs.create({ url: chrome.runtime.getURL("report.html?job=" + encodeURIComponent(msg.jobId)), active: true, index: sender.tab.index + 1 })
      .then((tab) => {
        chrome.tabs.sendMessage(fromTab, { type: "closeDock" }).catch(() => {});
        return patchJob(msg.jobId, { dock: false, reportTabId: tab && tab.id });
      }).catch((e) => dlog("popOut.error", e));
    return;
  }
  if (msg.type === "focusOutlook" && msg.jobId) {
    if (!fromPage) { sendResponse({ ok: false }); return; }
    getJobMeta(msg.jobId).then(async (job) => {
      if (!job || !job.outlookTabId) return { ok: false };
      const tab = await chrome.tabs.update(job.outlookTabId, { active: true });
      if (tab && tab.windowId) await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
      return { ok: true };
    }).then(sendResponse).catch((e) => sendResponse({ ok: false, error: String(e) }));
    return true;
  }
  if (msg.type === "openResult") {
    if (!fromPage) { sendResponse({ ok: false, error: "Forbidden" }); return; }
    openResult(msg).then(sendResponse).catch((e) => sendResponse({ ok: false, error: String(e) }));
    return true;
  }
  if (msg.type === "getHistory") {
    getSettings().then(async (s) => {
      const [history, saved] = await Promise.all([
        self.DSCache.getHistory(s.cacheDays),
        self.DSCache.getSaved()
      ]);
      sendResponse({ history, saved });
    }).catch(() => sendResponse({ history: [], saved: [] }));
    return true;
  }
  if (msg.type === "toggleSaved") {
    if (!fromPage) { sendResponse({ saved: false, list: [] }); return; }
    self.DSCache.toggleSaved(msg.entry)
      .then(sendResponse)
      .catch(() => sendResponse({ saved: false, list: [] }));
    return true;
  }
  if (msg.type === "cacheStats") {
    if (!fromPage) { sendResponse({ searches: 0, history: 0, bytes: 0, rowsInMemory: 0 }); return; }
    getSettings().then((s) => self.DSCache.stats(s.cacheDays))
      .then(sendResponse)
      .catch(() => sendResponse({ searches: 0, history: 0, bytes: 0, rowsInMemory: 0 }));
    return true;
  }
  if (msg.type === "cacheClear") {
    if (!fromPage) { sendResponse({ ok: false }); return; }
    (async () => {
      await self.DSCache.clear();
      if (self.DSLog && self.DSLog.clear) await self.DSLog.clear(); // debug builds only: the log holds search text
      // Finished searches' results go too (memory only); a search still running keeps its own.
      const all = await chrome.storage.session.get(null);
      const ended = Object.entries(all).filter(([k, v]) => k.startsWith("job:") && !(v && v.status === "running")).map(([k]) => k);
      const accts = Object.keys(all).filter((k) => k.startsWith("acct:")); // who was signed in, per tab
      if (accts.length) await chrome.storage.session.remove(accts);
      if (ended.length) await chrome.storage.session.remove(ended.flatMap((k) => [k, rowsKey(k.slice(4)), ctxKey(k.slice(4))]));
    })().then(() => sendResponse({ ok: true })).catch(() => sendResponse({ ok: false }));
    return true;
  }
  if (msg.type === "getSettings") {
    getSettings().then(sendResponse);
    return true;
  }
  if (msg.type === "getJob" && typeof msg.jobId === "string") {
    if (!fromPage) { sendResponse({ job: null }); return; }
    getJob(msg.jobId).then((job) => sendResponse({ job: job || null })).catch(() => sendResponse({ job: null }));
    return true;
  }
});

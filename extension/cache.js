// Repeat-search cache. Loaded by the background service worker.
//
// What is stored where:
//   Disk (chrome.storage.local), hashes only: for every pass query, the keyed hashes of the IDs of
//   emails that matched, the newest date seen and whether Outlook's list was read to the end. Query
//   text and email text are never written. Hashes are HMAC-SHA-256 with a random key made on this
//   computer, so they can't be reversed by hashing dictionary words without that key.
//   Memory (chrome.storage.session, never written to disk, cleared when Chrome closes): the
//   sender, subject, preview and date of emails seen in this browser session, so earlier results
//   can be shown again instantly.
(function (root) {
  "use strict";

  const SECRET_KEY = "dc.secret";
  const ENC_KEY = "dc.enc";
  const HX_KEY = "hx.blob"; // AES-GCM encrypted past search history
  const SV_KEY = "sv.blob"; // AES-GCM encrypted saved searches
  const IX = "ix:";        // per mailbox + pass query
  const ROW = "r:";        // memory: row text by hashed id
  const ROW_LRU = "r:lru";
  const MAX_IDS = 800;     // per entry
  const MAX_IX = 300;
  const MAX_ROWS = 3000;   // in memory
  const MAX_HISTORY = 50;
  const DISK_BUDGET = 8 * 1024 * 1024;

  let keyPromise = null;
  let encKeyPromise = null;
  function b64url(buf) {
    let s = "";
    new Uint8Array(buf).forEach((b) => (s += String.fromCharCode(b)));
    return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }
  function fromB64url(str) {
    const pad = str.length % 4 ? "=".repeat(4 - (str.length % 4)) : "";
    return Uint8Array.from(atob(str.replace(/-/g, "+").replace(/_/g, "/") + pad), (c) => c.charCodeAt(0));
  }
  async function hmacKey() {
    if (!keyPromise) {
      keyPromise = (async () => {
        let { [SECRET_KEY]: raw } = await chrome.storage.local.get(SECRET_KEY);
        if (!raw) {
          raw = b64url(crypto.getRandomValues(new Uint8Array(32)));
          await chrome.storage.local.set({ [SECRET_KEY]: raw });
        }
        return crypto.subtle.importKey("raw", fromB64url(raw), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
      })();
    }
    return keyPromise;
  }
  async function aesKey() {
    if (!encKeyPromise) {
      encKeyPromise = (async () => {
        let { [ENC_KEY]: raw } = await chrome.storage.local.get(ENC_KEY);
        if (!raw) {
          raw = b64url(crypto.getRandomValues(new Uint8Array(32)));
          await chrome.storage.local.set({ [ENC_KEY]: raw });
        }
        return crypto.subtle.importKey("raw", fromB64url(raw), { name: "AES-GCM" }, false, ["encrypt", "decrypt"]);
      })();
    }
    return encKeyPromise;
  }
  async function encryptJson(obj) {
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const pt = new TextEncoder().encode(JSON.stringify(obj));
    const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, await aesKey(), pt);
    return b64url(iv) + "." + b64url(ct);
  }
  async function decryptJson(blob, fallback) {
    if (!blob || typeof blob !== "string" || !blob.includes(".")) return fallback;
    try {
      const [ivStr, ctStr] = blob.split(".");
      const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: fromB64url(ivStr) }, await aesKey(), fromB64url(ctStr));
      return JSON.parse(new TextDecoder().decode(pt));
    } catch (e) {
      return fallback;
    }
  }
  // 72-bit tags: collisions are vanishingly unlikely at mailbox scale, and they keep the index small.
  async function h(text) {
    const sig = await crypto.subtle.sign("HMAC", await hmacKey(), new TextEncoder().encode(String(text)));
    return b64url(sig).slice(0, 12);
  }

  // Tells accounts apart without keeping the address itself.
  async function addressHash(address) {
    const sum = await crypto.subtle.digest("SHA-256", new TextEncoder().encode("account|" + String(address).trim().toLowerCase()));
    return b64url(sum).slice(0, 16);
  }

  // The mailbox a tab shows: personal, or a shared mailbox opened by address.
  function mailboxId(url) {
    try {
      const u = new URL(url);
      const m = u.pathname.match(/\/mail\/([^/@]+@[^/]+)\//);
      return u.host.replace(/^outlook\.(office365|cloud)\./, "outlook.office.") + (m ? "/" + decodeURIComponent(m[1]).toLowerCase() : "/me");
    } catch (e) { return "unknown"; }
  }

  // A step's key. One with a relative date (received:today) is another search on another day: the day it
  // was started (pass.day), even if it ends after midnight.
  function passKey(mailbox, pass) {
    const day = root.DeepSearch.relativeDay(pass.kql) && (pass.day || root.DeepSearch.relativeDay(pass.kql));
    return h("pass|" + mailbox + "|" + pass.kql + (day ? "|" + day : ""));
  }

  async function getMany(area, keys) { return keys.length ? chrome.storage[area].get(keys) : {}; }

  // ---------- memory row store ----------
  async function rememberRows(rows) {
    if (!rows.length) return;
    const put = {};
    // Which of your words Outlook confirmed are (or aren't) in an email is a fact about that email:
    // kept with it (memory only, like the rest of the row), and merged with what earlier searches found.
    const prev = await getMany("session", rows.filter((r) => r.hk).map((r) => ROW + r.hk));
    const union = (a, b) => { const u = Array.from(new Set((a || []).concat(b || []))); return u.length ? u.slice(0, 40) : undefined; };
    rows.forEach((r) => {
      if (!r.hk) return;
      const old = prev[ROW + r.hk] || {};
      // The newer answer wins both ways: a word now confirmed absent leaves wordsIn, and the reverse.
      const wordsIn = union((old.wordsIn || []).filter((w) => !(r.wordsOut || []).includes(w)), r.wordsIn);
      const wordsOut = union((old.wordsOut || []).filter((w) => !(r.wordsIn || []).includes(w)), r.wordsOut);
      put[ROW + r.hk] = { key: r.key, hk: r.hk, from: r.from, subject: r.subject, preview: r.preview, date: r.date,
        ts: r.ts || null, text: r.text, folder: r.folder || "", unread: r.unread, attachment: r.attachment, flagged: r.flagged, important: r.important,
        wordsIn, wordsOut };
    });
    const { [ROW_LRU]: lru = [] } = await chrome.storage.session.get(ROW_LRU);
    const added = Object.keys(put).map((k) => k.slice(ROW.length));
    const next = lru.filter((x) => !put[ROW + x]).concat(added);
    const drop = next.length > MAX_ROWS ? next.splice(0, next.length - MAX_ROWS) : [];
    put[ROW_LRU] = next;
    try { await chrome.storage.session.set(put); } catch (e) {
      // Memory full: remembering rows for a repeat search is a bonus; make room once, else skip it.
      if (!/quota/i.test(String((e && e.message) || e))) throw e;
      await shrinkRows(0.5);
      return;
    }
    if (drop.length) await chrome.storage.session.remove(drop.map((x) => ROW + x));
  }
  async function rowsFor(hks) {
    const got = await getMany("session", hks.map((x) => ROW + x));
    return hks.map((x) => got[ROW + x]).filter(Boolean);
  }

  // ---------- before a search ----------
  // Returns, per pass: what was seen last time, which of those rows we can show from memory,
  // and whether Outlook may stop scrolling once it reaches emails already known.
  // opts.hide(pass): passes whose remembered emails aren't shown this time (a step left as a suggestion).
  async function prepare(mailbox, passes, opts) {
    const hide = (opts && opts.hide) || (() => false);
    const ixKeys = await Promise.all(passes.map((p) => passKey(mailbox, p)));
    const entries = await getMany("local", ixKeys.map((k) => IX + k));
    const out = [];
    const seenHk = new Map(); // hk -> { pass, at }
    for (let i = 0; i < passes.length; i++) {
      const e = entries[IX + ixKeys[i]];
      const hidden = hide(passes[i]);
      const info = { ixKey: ixKeys[i], prior: e || null, knownKeys: [], canStop: false, prevNewest: e && !hidden ? e.n : null };
      // A step left as a suggestion this time ("Any of your words") lends nothing: its emails don't
      // count as known (the "anything new?" check, early stops) and Outlook isn't left on its list.
      if (e && !hidden) {
        const mem = await rowsFor(e.k);
        info.knownKeys = mem.map((r) => r.key);
        // Safe to stop early only if last time's list was read to the end and every email
        // from it is still in memory to show.
        info.canStop = !!e.c && mem.length === e.k.length;
        e.k.forEach((x) => { if (!seenHk.has(x)) seenHk.set(x, { pass: i, at: e.t }); });
      }
      out.push(info);
    }
    const cachedRows = (await rowsFor([...seenHk.keys()])).map((r) => Object.assign({}, r, {
      pass: seenHk.get(r.hk).pass, cached: "earlier", cachedAt: seenHk.get(r.hk).at }));
    const priorAll = new Set(seenHk.keys());
    const anyPrior = out.some((x) => x.prior);
    const priorAt = anyPrior ? Math.max(...out.filter((x) => x.prior).map((x) => x.prior.t)) : null;
    return { passes: out, cachedRows, priorAll, anyPrior, priorAt };
  }

  // ---------- after each pass ----------
  // steppedAt: when this pass was last searched in Outlook step by step (null = now).
  async function recordPass(mailbox, pass, keys, complete, newest, mergeHks, steppedAt) {
    const hks = (await Promise.all(keys.map((k) => h(k)))).concat(mergeHks || []);
    const now = Date.now();
    const ixKey = IX + (await passKey(mailbox, pass));
    const put = { [ixKey]: { k: Array.from(new Set(hks)).slice(0, MAX_IDS), n: newest || null, c: !!complete && hks.length <= MAX_IDS, t: now, s: steppedAt || now } };
    await chrome.storage.local.set(put);
  }

  // ---------- housekeeping ----------
  async function prune(days) {
    const all = await chrome.storage.local.get(null);
    const cutoff = Date.now() - (days || 30) * 864e5;
    const ix = [], remove = [];
    Object.entries(all).forEach(([k, v]) => {
      if (k.startsWith("cx:")) { remove.push(k); return; } // legacy part-index cleanup
      if (!k.startsWith(IX)) return;
      if (!v || v.t < cutoff) { remove.push(k); return; }
      ix.push([k, v.t]);
    });
    ix.sort((a, b) => b[1] - a[1]).slice(MAX_IX).forEach(([k]) => remove.push(k));
    if (remove.length) await chrome.storage.local.remove(remove);
    // Stay well inside browser local storage quota (Firefox lacks getBytesInUse).
    const estimateBytes = async () => {
      if (chrome.storage.local.getBytesInUse) return chrome.storage.local.getBytesInUse(null);
      return JSON.stringify(await chrome.storage.local.get(null)).length;
    };
    let used = await estimateBytes();
    const rest = ix.filter(([k]) => !remove.includes(k)).sort((a, b) => a[1] - b[1]);
    while (used > DISK_BUDGET && rest.length) {
      const batch = rest.splice(0, 20).map(([k]) => k);
      await chrome.storage.local.remove(batch);
      used = await estimateBytes();
    }
  }
  // ---------- encrypted search history & saved searches ----------
  let migrated = false;
  async function migrateLegacy() {
    if (migrated) return;
    migrated = true;
    const got = await chrome.storage.local.get(["saved", "lastQuery", SV_KEY]);
    const remove = [];
    if (got.lastQuery !== undefined) remove.push("lastQuery");
    if (Array.isArray(got.saved) && got.saved.length) {
      const existing = await decryptJson(got[SV_KEY], []);
      const seen = new Set(existing.map((x) => x.q));
      const merged = existing.concat(got.saved.filter((x) => x && x.q && !seen.has(x.q)));
      await chrome.storage.local.set({ [SV_KEY]: await encryptJson(merged) });
      remove.push("saved");
    } else if (got.saved !== undefined) {
      remove.push("saved");
    }
    if (remove.length) await chrome.storage.local.remove(remove);
  }

  async function getHistory(days) {
    await migrateLegacy();
    const { [HX_KEY]: blob } = await chrome.storage.local.get(HX_KEY);
    const list = await decryptJson(blob, []);
    const cutoff = Date.now() - (days || 30) * 864e5;
    return (Array.isArray(list) ? list : [])
      .filter((x) => x && x.q && (x.lastUsed || x.at || 0) >= cutoff)
      .sort((a, b) => (b.lastUsed || b.at || 0) - (a.lastUsed || a.at || 0));
  }

  async function recordHistory(entry, days) {
    if (!entry || !entry.q) return;
    const list = await getHistory(days);
    const now = Date.now();
    const folder = entry.folder || "all";
    // The four filters only filter the results page, so they are not in the query text: keep them apart here.
    const flagsOf = (f) => (f ? ["attachments", "unread", "flagged", "important"].filter((k) => f[k]).join(",") + (f.inAttach === true ? ",inattach" : "") : "");
    const keyOf = (e) => e.q + "|" + (e.history ? 1 : 0) + "|" + (e.folder || "all") + "|" + flagsOf(e.form);
    const targetKey = keyOf({ q: entry.q, history: !!entry.history, folder, form: entry.form });
    const prev = list.find((e) => keyOf(e) === targetKey);
    const item = {
      q: entry.q,
      form: entry.form || (prev && prev.form) || null,
      history: !!entry.history,
      folder,
      fuzzy: entry.fuzzy !== false,
      at: prev ? prev.at : now,
      lastUsed: now,
      uses: (prev ? prev.uses || 1 : 0) + 1
    };
    const next = [item, ...list.filter((e) => keyOf(e) !== targetKey)].slice(0, MAX_HISTORY);
    await chrome.storage.local.set({ [HX_KEY]: await encryptJson(next) });
  }

  async function getSaved() {
    await migrateLegacy();
    const { [SV_KEY]: blob } = await chrome.storage.local.get(SV_KEY);
    const list = await decryptJson(blob, []);
    return Array.isArray(list) ? list : [];
  }

  async function toggleSaved(entry) {
    if (!entry || !entry.q) return { saved: false, list: await getSaved() };
    const list = await getSaved();
    const exists = list.some((s) => s.q === entry.q);
    const next = exists
      ? list.filter((s) => s.q !== entry.q)
      : [{ q: entry.q, form: entry.form || null, history: !!entry.history, fuzzy: entry.fuzzy !== false, folder: entry.folder || "all", at: Date.now() }, ...list];
    await chrome.storage.local.set({ [SV_KEY]: await encryptJson(next) });
    return { saved: !exists, list: next };
  }

  async function clear() {
    const saved = await getSaved();
    const all = await chrome.storage.local.get(null);
    const keys = Object.keys(all).filter((k) =>
      k.startsWith(IX) || k.startsWith("cx:") || k === SECRET_KEY || k === ENC_KEY ||
      k === HX_KEY || k === SV_KEY || k === "lastQuery" || k === "saved"
    );
    if (keys.length) await chrome.storage.local.remove(keys);
    keyPromise = null; // a new secret next time: old hashes become meaningless
    encKeyPromise = null;
    if (saved.length) {
      // Re-encrypt explicitly pinned searches under a fresh key.
      await chrome.storage.local.set({ [SV_KEY]: await encryptJson(saved) });
    }
    const mem = await chrome.storage.session.get(null);
    const mkeys = Object.keys(mem).filter((k) => k.startsWith(ROW));
    if (mkeys.length) await chrome.storage.session.remove(mkeys);
    await chrome.storage.session.remove("recent");
  }
  async function stats(days) {
    const all = await chrome.storage.local.get(null);
    const ix = Object.keys(all).filter((k) => k.startsWith(IX)).length;
    const bytes = chrome.storage.local.getBytesInUse
      ? await chrome.storage.local.getBytesInUse(null)
      : JSON.stringify(all).length;
    const { [ROW_LRU]: lru = [] } = await chrome.storage.session.get(ROW_LRU);
    const hist = await getHistory(days || 30);
    return { searches: ix, history: hist.length, bytes, rowsInMemory: lru.length };
  }

  // Memory is full: forget the oldest `fraction` of the remembered rows.
  async function shrinkRows(fraction) {
    const { [ROW_LRU]: lru = [] } = await chrome.storage.session.get(ROW_LRU);
    const drop = lru.slice(0, Math.ceil(lru.length * (fraction || 0.5)));
    if (!drop.length) return;
    await chrome.storage.session.remove(drop.map((x) => ROW + x));
    await chrome.storage.session.set({ [ROW_LRU]: lru.slice(drop.length) });
  }

  // Changes run one at a time: each reads a list or index, changes it and writes it back, so two at
  // once (rows from two batches, two history entries) would keep only the last one's version.
  // A queued change never calls another queued one (that would wait on itself).
  let chain = Promise.resolve();
  const serial = (fn) => (...args) => {
    const run = chain.then(() => fn(...args));
    chain = run.catch(() => {});
    return run;
  };

  root.DSCache = { h, addressHash, mailboxId, prepare, recordPass: serial(recordPass), rememberRows: serial(rememberRows),
    prune: serial(prune), clear: serial(clear), stats, getHistory, recordHistory: serial(recordHistory), getSaved,
    toggleSaved: serial(toggleSaved), shrinkRows: serial(shrinkRows) };
})(typeof self !== "undefined" ? self : globalThis);

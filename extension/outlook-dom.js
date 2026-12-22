// Outlook Web DOM adapter: search input/submit, network timing observer, row scraping, and opening emails.
// Loaded in Outlook tabs before outlook-ui.js and content.js.
(function (root) {
  "use strict";

  const dlog = (ev, data) => { try { if (self.DSLog) self.DSLog.log("content", ev, data); } catch (e) { /* never break the page for a log */ } };
  const BTN_ID = "m365-deep-search-btn";
  const MENU_ID = "m365-deep-search-menu";
  const HOST_ID = "m365-deep-search-panel";
  const DOCK_ID = "m365-deep-search-dock";
  const BANNER_ID = "m365-deep-search-banner";
  const DIM_ID = "m365-deep-search-dim";

  const SELECTORS = [
    "#topSearchInput",
    "input[aria-label='Search']",
    "input[aria-label^='Search' i]",
    "input[placeholder^='Search' i]",
    "input[aria-label^='Recherch' i]",
    "input[placeholder^='Recherch' i]",
    "[role='search'] input",
    "input[type='search']"
  ];
  // Message rows in Outlook's result list, most specific first.
  const ROW_SELECTORS = [
    "[role='listbox'] [role='option']",
    "[data-convid]",
    "[role='grid'] [role='row']"
  ];

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  async function waitFor(fn, timeout) {
    const end = Date.now() + timeout;
    while (Date.now() < end) { const v = fn(); if (v) return v; await sleep(250); }
    return null;
  }

  function findSearchInput() {
    for (const sel of SELECTORS) {
      const el = document.querySelector(sel);
      if (el && el.offsetParent !== null && !el.closest("#" + HOST_ID)) return el;
    }
    return null;
  }
  // React-controlled inputs ignore plain .value writes, so use the native setter.
  function setInputValue(input, value) {
    const desc = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(input), "value") ||
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    desc.set.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
  }
  function pressEnter(input) {
    const o = { key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true };
    input.dispatchEvent(new KeyboardEvent("keydown", o));
    input.dispatchEvent(new KeyboardEvent("keypress", o));
    input.dispatchEvent(new KeyboardEvent("keyup", o));
  }

  // ---------- knowing when Outlook has answered a search ----------
  // Outlook's search request (/searchservice/api/v2/query, or /search/api/vN/query on other hosts) is
  // made by the page itself, so the page's resource timeline shows when it started and finished.
  // Only the start and end times of that address are kept, never what it returned.
  const SEARCH_REQ_RE = /\/search(?:service)?\/api\/v\d+\/query(?:[?#/]|$)/i;
  const searchReqs = []; // { start, end } in ms since 1970, oldest first
  let lastSubmitAt = 0;  // when runInOutlook last pressed Search
  let searchReqTotal = 0; // search requests seen so far (one more while scrolling = Outlook loaded a page)
  const SEARCH_LOAD_RE = /\/owa[.\-][^/?#]*\.js(?:[?#]|$)|\/search(?:service)?\/api\/v\d+\/(?:init|query)(?:[?#/]|$)/i;
  let lastLoadStartAt = 0;
  (function watchSearchRequests() {
    try {
      new PerformanceObserver((list) => {
        const off = Date.now() - performance.now();
        list.getEntries().forEach((e) => {
          if (SEARCH_LOAD_RE.test(e.name)) lastLoadStartAt = Math.max(lastLoadStartAt, off + e.startTime);
          if (!SEARCH_REQ_RE.test(e.name)) return;
          searchReqs.push({ start: off + e.startTime, end: off + e.responseEnd });
          searchReqTotal++;
          if (searchReqs.length > 40) searchReqs.shift();
        });
      }).observe({ type: "resource" });
    } catch (e) { /* no resource timeline here: fixed waits only */ }
  })();
  function searchAnsweredAt(since) {
    let end = 0;
    searchReqs.forEach((r) => { if (r.start >= since - 50 && r.end > end) end = r.end; });
    return end;
  }

  // ---------- running a search ----------
  function findSearchSubmit(input) {
    if (!input) return null;
    const sels = [
      "button[aria-label='Search']",
      "button[aria-label^='Recherch' i]",
      "button[title='Search']",
      "button[title^='Recherch' i]",
      "[role='search'] button[type='submit']"
    ];
    let scope = input.parentElement;
    for (let up = 0; scope && up < 8; up++, scope = scope.parentElement) {
      for (const sel of sels) {
        const b = scope.querySelector(sel);
        if (b && b.offsetParent !== null && !b.closest("#" + HOST_ID) && b.id !== BTN_ID && b.id !== MENU_ID) return b;
      }
    }
    return null;
  }
  const injectedKqls = new Set();
  // Started from a folder, Outlook searches only that folder, as the selector beside its search box says: choose
  // "All folders" first. `searchedIn` is the folder it stays limited to if that doesn't work, else "".
  const ALL_FOLDERS_RE = /^(all folders|tous les dossiers|all mailboxes|toutes les bo[îi]tes aux lettres)$/i;
  let searchedIn = "", noScope = false;
  const scopeButton = () => document.getElementById("searchScopeButtonId");
  // Outlook draws its icons as characters of a private range, inside the text.
  const plainText = (x) => (x ? x.textContent || "" : "").replace(/[\p{Co}\p{Cf}]/gu, "").replace(/\s+/g, " ").trim();
  async function searchAllFolders() {
    const button = scopeButton, text = plainText, label = () => text(button());
    if (!button() && !noScope) noScope = !(await waitFor(button, 800)); // drawn a moment after the box is clicked
    searchedIn = "";
    if (!label() || ALL_FOLDERS_RE.test(label())) return;
    button().click();
    const item = await waitFor(() => Array.from(document.querySelectorAll("[role=menuitemradio]")).find((x) => ALL_FOLDERS_RE.test(text(x))), 1500);
    if (item) item.click(); else if (button()) button().click(); // closes the menu
    await waitFor(() => ALL_FOLDERS_RE.test(label()), item ? 1500 : 0);
    if (!ALL_FOLDERS_RE.test(label())) searchedIn = label();
    dlog("scope", { all: !searchedIn, menu: !!item });
  }

  async function runInOutlook(kql) {
    const input = await waitFor(findSearchInput, 15000);
    if (!input) return false;
    injectedKqls.add(String(kql || "").trim());
    if (injectedKqls.size > 50) injectedKqls.delete(injectedKqls.values().next().value);
    input.focus();
    input.click();
    await sleep(150);
    await searchAllFolders();
    const noSelector = !scopeButton();
    setInputValue(input, kql);
    await sleep(150);
    dlog("runInOutlook", { kql, path: location.pathname });
    const pathBefore = location.pathname + location.search;
    const rowsBefore = findRows().map(rowKey).join("|");
    const noResultsBefore = noResultsShown();
    let submitBtn = findSearchSubmit(input);
    let clickedButton = false, moved = false;
    const didMove = () => {
      const rowsNow = findRows().map(rowKey).join("|");
      return (/\/search\b/i.test(location.pathname) && location.pathname + location.search !== pathBefore) ||
        (!!rowsNow && rowsNow !== rowsBefore) ||
        (!noResultsBefore && noResultsShown()) || !!searchAnsweredAt(lastSubmitAt);
    };
    lastSubmitAt = Date.now();
    if (submitBtn) {
      submitBtn.click();
      clickedButton = true;
      const clickAt = lastSubmitAt;
      let until = clickAt + 1500, waitedForLoad = false;
      let anyBusy = false;
      do {
        await sleep(150);
        moved = didMove();
        anyBusy = !!document.querySelector('[role="progressbar"], [aria-busy="true"]');
        if (!waitedForLoad && lastLoadStartAt >= clickAt - 50) { waitedForLoad = true; until = clickAt + 5000; }
      } while (!moved && !anyBusy && Date.now() < until && !inSearchMode());
      if (waitedForLoad) dlog("submit.waitedForLoad", { ms: Date.now() - clickAt, moved, anyBusy });
      if (!moved && !anyBusy && !inSearchMode()) {
        input.focus();
        lastSubmitAt = Date.now();
        pressEnter(input);
      }
    } else {
      pressEnter(input);
      await sleep(500);
      moved = didMove();
      submitBtn = moved ? null : findSearchSubmit(input);
      for (let i = 0; !moved && !submitBtn && i < 10; i++) {
        await sleep(300);
        moved = didMove();
        if (!moved) submitBtn = findSearchSubmit(input);
      }
      if (submitBtn) { lastSubmitAt = Date.now(); submitBtn.click(); clickedButton = true; }
      else if (!moved) {
        lastSubmitAt = Date.now();
        try { input.form && input.form.requestSubmit && input.form.requestSubmit(); } catch (e) { /* ignore */ }
        input.focus();
        pressEnter(input);
      }
    }
    dlog("submitted", { enterWorked: moved && !clickedButton, clickedButton, buttonFound: !!submitBtn, path: location.pathname });
    // The selector was drawn only now, and names one folder: search again, in all of them.
    if (noSelector && scopeButton() && !ALL_FOLDERS_RE.test(plainText(scopeButton()))) return runInOutlook(kql);
    return true;
  }

  // ---------- row scraping ----------
  function findRows() {
    for (const sel of ROW_SELECTORS) {
      const rows = Array.from(document.querySelectorAll(sel)).filter((r) => !r.closest("#" + HOST_ID));
      if (rows.length) { noteGrouping(rows); return rows; }
    }
    return [];
  }
  const MONTHS = "jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?|janv(ier)?|f\u00e9vr?(ier)?|mars|avr(il)?|mai|juin|juill?(et)?|ao\u00fbt|sept(embre)?|octobre|nov(embre)?|d\u00e9c(embre)?";
  const DATE_RE = new RegExp(String.raw`^(\d{1,2}\s*[:h]\s*\d{2}(\s?[AaPp]\.?[Mm]\.?)?|(mon|tue|wed|thu|fri|sat|sun|lun|mar|mer|jeu|ven|sam|dim)[a-z.]*,?(\s+(?:\d{1,2}(?:er)?\s+(?:${MONTHS})\.?|(?:${MONTHS})\.?\s+\d{1,2}|\d{1,2}[:/.-]\d{1,2}([:/.-]\d{2,4})?))?(\s+\d{1,2}\s*[:h]\s*\d{2}.*)?|yesterday|today|hier|aujourd.hui|\d{1,2}[/.-]\d{1,2}([/.-]\d{2,4})?|\d{4}-\d{2}-\d{2}|(?:${MONTHS})\.?\s+\d{1,2}(,\s*\d{4})?|\d{1,2}(?:er)?\s+(?:${MONTHS})\.?(\s+\d{4})?)$`, "i");
  // Two independent 32-bit hashes (64 bits) for rows without Outlook's own ID.
  function hashText(t) {
    let h1 = 5381, h2 = 0x811c9dc5;
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i);
      h1 = ((h1 << 5) + h1 + c) | 0;
      h2 = Math.imul(h2 ^ c, 0x01000193);
    }
    return "h" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }
  // The email's own date and time, from the tooltip of its date ("mar. 2025-03-04 10:12"), or null.
  function rowDate(r) {
    for (const el of r.querySelectorAll("[title]")) {
      const text = el.getAttribute("title"), ts = self.DeepSearch.parseOutlookDate(text, Date.now(), navigator.language);
      if (ts) return { ts, text };
    }
    return null;
  }
  // Outlook gives a row the ID of its conversation. With "Do not group messages", several rows can have the
  // same one, so a row is then known by that ID and its date. (Outlook's own row IDs change at every search.)
  // An email already known by the plain ID keeps it, so it isn't counted twice.
  // A list is ungrouped when one conversation comes up with two dates while scrolling through it. Not when
  // any of its rows is marked collapsed or expanded: then they are the messages of an open conversation.
  let ungrouped = false;
  const plainKeys = new Map(); // conversation ID -> date of the row known by it
  const listSeen = { at: -1, grouped: false, dates: new Map() }; // the list of the current search
  function noteGrouping(rows) {
    if (listSeen.at !== lastSubmitAt) { listSeen.at = lastSubmitAt; listSeen.grouped = false; listSeen.dates.clear(); }
    const marked = (r) => /(?:^|\s)(?:collapsed|expanded|r[ée]duite?|d[ée]velopp[ée]e?)(?=[\s,.;:]|$)/i
      .test(((r.getAttribute("aria-label") || "").match(STATE_WORDS_RE) || [""])[0]);
    if (rows.some((r) => r.hasAttribute("data-convid") && marked(r))) { listSeen.grouped = true; ungrouped = false; }
    if (listSeen.grouped || ungrouped) return;
    for (const r of rows) {
      const id = r.getAttribute("data-convid"), d = id && rowDate(r);
      if (!d) continue;
      const was = listSeen.dates.get(id);
      if (was && was !== d.ts) { ungrouped = true; dlog("list.ungrouped", {}); return; }
      listSeen.dates.set(id, d.ts);
    }
  }
  function rowKey(r) {
    const conv = r.getAttribute("data-convid");
    if (conv && (ungrouped || !plainKeys.has(conv))) {
      const d = rowDate(r), at = d ? d.ts : 0;
      if (!ungrouped) plainKeys.set(conv, at);
      else if (at && plainKeys.get(conv) !== at) return self.DSShared.clipKey(conv + "|" + at);
    }
    return self.DSShared.clipKey(conv || r.getAttribute("data-item-id") ||
      (r.id && !/^\d+$/.test(r.id) ? "id:" + r.id : null) ||
      hashText((r.getAttribute("aria-label") || "") + "|" + (r.innerText || r.textContent || "")));
  }
  const NOT_FOLDER_RE = /^(?:[+-]?\d+|\(\d+\)|accepted|declined|tentative|no response|accept[ée]e?|refus[ée]e?|provisoire|sans r[ée]ponse|externe|external|non lu|unread|[ée]pingl[ée]|pinned|brouillon|draft|r[ée]duit|collapsed|d[ée]velopp[ée]|expanded)$/i;
  const FILE_EXT_RE = /\.[a-z0-9]{2,5}$/i;
  function isFolderCandidate(t) {
    t = String(t || "").trim();
    return t.length >= 2 && t.length <= 36 && !/[.!?]\s/.test(t) && !NOT_FOLDER_RE.test(t) && !FILE_EXT_RE.test(t);
  }
  function extractFolder(r, tail) {
    const attr = r.getAttribute("data-folder");
    if (attr) return attr.trim();
    const nested = r.querySelector("[data-folder]");
    if (nested && nested.getAttribute("data-folder")) return nested.getAttribute("data-folder").trim();
    const badge = r.querySelector("[data-testid='folder-name'], .folderName, [aria-label^='Folder:' i], [aria-label^='Dossier' i]");
    if (badge) {
      const t = (badge.textContent || badge.getAttribute("aria-label") || "").replace(/^(folder|dossier)\s*:?\s*/i, "").trim();
      if (t) return t;
    }
    // Outlook Fluent UI v9 renders the row's folder pill as an InteractionTag.
    const tags = r.querySelectorAll(".fui-InteractionTagPrimary__primaryText");
    for (const tag of tags) {
      const btn = tag.closest("button, [role='button'], .fui-InteractionTag");
      const aria = (btn && (btn.getAttribute("aria-label") || "")) || "";
      if (/\b(categor|cat[ée]gor)/i.test(aria)) continue;
      const t = (tag.textContent || "").trim();
      if (isFolderCandidate(t)) return t;
    }
    if (tail && tail.length > 1) {
      const cands = tail.filter(isFolderCandidate);
      const known = cands.find((x) => {
        const cls = self.DeepSearch.classifyFolder(x);
        return cls === "inbox" || cls === "deleted_archived" ||
          /^(sent|sent items|[ée]l[ée]ments envoy[ée]s|drafts|brouillons|junk|junk email|courrier ind[ée]sirable|outbox|bo[îi]te d.envoi)$/i.test(x);
      });
      if (known) return known;
      const shortest = cands.slice().sort((a, b) => a.length - b.length)[0];
      if (shortest && self.DeepSearch.classifyFolder(shortest) !== "unknown") return shortest;
    }
    return "";
  }
  // Outlook's row label is "<states> <sender> <subject> <date> <preview>": "Unread Has attachments Pinned Marie…".
  // Only the part before the sender says what the email is; the rest is the email's own words
  // ("à but non lucratif", "your payment was flagged").
  const STATE_WORDS_RE = /^(?:(?:selected|s[ée]lectionn[ée]e?|unread|read|collapsed|expanded|important|high importance|low importance|has attachments?|flagged|pinned|replied|forwarded|draft|external|mentioned|non lue?s?|lue?s?|r[ée]duite?|d[ée]velopp[ée]e?|importance haute|haute importance|(?:a|comporte|contient|avec) (?:des |une )?pi[eè]ces? jointes?|(?:avec |marqu[ée]e? d.)?(?:un )?indicateur|[ée]pingl[ée]e?|r[ée]pondue?|r[ée]union(?: accept[ée]e| refus[ée]e| provisoire)?|meeting(?: accepted| declined| tentative)?|transf[ée]r[ée]e?|brouillon|externe)(?=[\s,.;:]|$)[\s,.;:]*)+/i;
  const rowStates = (aria) => (aria.match(STATE_WORDS_RE) || [""])[0];
  const ATTACH_LABEL = /\b(has|with|contains?) attachments?\b|\b(a|comporte|contient|avec) (des |une )?pi[eè]ces? jointes?\b/i;
  function hasAttachment(r, states) {
    if (ATTACH_LABEL.test(states)) return true;
    return !!r.querySelector('[data-icon-name*="Attach" i], [aria-label*="attachment" i]:not([role=option]), [aria-label*="pièce jointe" i], [aria-label*="pièces jointes" i]');
  }
  function extractRow(r) {
    const aria = r.getAttribute("aria-label") || "";
    const lines = (r.innerText || r.textContent || "").split(/\n+/).map((x) => x.trim())
      .filter((x) => x && x.length > 1 && !/^(\[.*\]|•)$/.test(x));
    let date = "";
    const restRaw = [];
    lines.forEach((l) => { if (!date && DATE_RE.test(l)) date = l; else restRaw.push(l); });
    const av = r.querySelector('.fui-Avatar__initials, [id$="__initials"]');
    const rest = self.DeepSearch.cleanRowLines(restRaw, av && av.textContent);
    const from = rest[0] || "";
    const states = rowStates(aria);
    const subject = rest[1] || "";
    const tail = rest.slice(2);
    const folder = extractFolder(r, tail);
    const previewCandidates = folder ? tail.filter((x) => x !== folder) : tail;
    const preview = previewCandidates.sort((a, b) => b.length - a.length)[0] || "";
    const tip = rowDate(r), fullDate = tip ? tip.text : "";
    const ts = tip ? tip.ts : date ? self.DeepSearch.parseOutlookDate(date, Date.now(), navigator.language) : null;
    const impEl = r.querySelector('[aria-label*="mportance" i], [title*="mportance" i]');
    const impText = impEl ? (impEl.getAttribute("aria-label") || "") + " " + (impEl.getAttribute("title") || "") : "";
    return {
      key: rowKey(r), from, subject, preview, folder, date: date || fullDate, ts,
      text: (lines.join(" · ") || aria).slice(0, 1200),
      unread: /\bunread\b|\bnon lue?s?(?!\p{L})/iu.test(states),
      attachment: hasAttachment(r, states),
      flagged: /\bflagged\b|\bindicateur\b/i.test(states),
      important: /(high|haute|[ée]lev[ée]e)\s+importance|importance\s*[:\-]?\s*(high|haute|[ée]lev[ée]e)/i.test(impText)
    };
  }
  function myDisplayName() {
    const ok = (s) => { s = String(s || "").replace(/[\s,]+$/, "").trim(); return s && !/@/.test(s) && s.length < 100 ? s : ""; };
    const plain = document.querySelector('#owa-me-control-container button[aria-label], [data-tid="me-control-mini-avatar"][aria-label]');
    if (plain && ok(plain.getAttribute("aria-label"))) return ok(plain.getAttribute("aria-label"));
    const btn = document.querySelector('#O365_MainLink_Me, button[aria-label*="ccount manager" i], button[aria-label*="estionnaire de compte" i], [data-automation-id="meControl"] button');
    const label = btn ? (btn.getAttribute("aria-label") || btn.getAttribute("title") || "") : "";
    const m = label.match(/(?:account manager for\s+|gestionnaire de compte (?:de\s+|pour\s+|d['’])|compte (?:de\s+|d['’])|(?:for|pour)\s+)(.+)$/i);
    return m ? ok(m[1]) : "";
  }
  // The signed-in account's email address, from the folder pane's mailbox (Outlook names it by its address).
  // "" when the folder pane is hidden. Used only to tell accounts apart: the background keeps a hash of it.
  function myAddress() {
    const el = document.querySelector('[id^="primaryMailboxRoot"]');
    // innerText-like: each piece of text apart, so the unread count never sticks to the address.
    const texts = [];
    if (el) for (const w = document.createTreeWalker(el, 4 /* text */); w.nextNode();) texts.push(w.currentNode.data);
    const m = el && [el.getAttribute("title"), el.getAttribute("data-folder-name"), ...texts].join(" ").match(/[^\s<>()"',;:]+@[^\s<>()"',;:]+\.[^\s<>()"',;:]+/);
    return m ? m[0].toLowerCase() : "";
  }
  function outlookShade() {
    for (const sel of ["#MainModule", "#appContainer", "#app", "body"]) {
      const el = document.querySelector(sel);
      const s = el && self.DSTheme.shade(getComputedStyle(el).backgroundColor);
      if (s) return s;
    }
    return "";
  }
  function scrollParent(el) {
    for (let n = el && el.parentElement; n && n !== document.body; n = n.parentElement) {
      const st = getComputedStyle(n);
      if (/(auto|scroll)/.test(st.overflowY) && n.scrollHeight > n.clientHeight + 10) return n;
    }
    return null;
  }
  function inSearchMode() {
    if (document.querySelector('button[aria-label*="Close search" i], button[aria-label*="Exit search" i], button[aria-label*="Fermer la recherche" i], button[aria-label*="Quitter la recherche" i], [aria-label*="Search tools" i], [aria-label*="Outils de recherche" i]')) {
      return true;
    }
    return /fermer\s*l.?\s*recherche|quitter la recherche|close search|exit search|outils de recherche|search tools/i.test(pageText());
  }
  function pageText() {
    let text = (document.body && document.body.innerText) || "";
    document.querySelectorAll("#ReadingPaneContainerId, [role='main'], #" + HOST_ID + ", #" + DOCK_ID).forEach((e) => {
      const t = e.innerText;
      if (t && t.length > 3) text = text.replace(t, " ");
    });
    return text;
  }
  function listAreaText() {
    const list = document.querySelector("#MailList");
    const area = list && (list.closest("[role='complementary']") || list);
    return area ? area.innerText || "" : pageText();
  }
  function isLoadingBusy() {
    const first = findRows()[0];
    const scope = (first && (first.closest("[role='listbox'], [role='grid']") || scrollParent(first))) ||
      document.querySelector("[role='listbox'], [role='grid']");
    if (!scope) return false;
    const el = scope.querySelector('[role="progressbar"], [aria-busy="true"]');
    return !!(el && el.offsetParent !== null && !el.closest("#" + HOST_ID) && !el.closest("#" + DOCK_ID));
  }
  // While it searches, Outlook shows "Searching..." in the same place as its "no results" message.
  const SEARCHING_RE = /^\s*(searching|recherche en cours)\s*(\.{3}|…)?\s*$/im;
  function noResultsShown() {
    const emptyEl = document.querySelector("#MailList #EmptyState_MainMessage");
    const text = listAreaText();
    if (!findRows().length && (SEARCHING_RE.test(text) || (emptyEl && SEARCHING_RE.test(emptyEl.textContent)))) return false;
    if (emptyEl && emptyEl.offsetParent !== null && !findRows().length) return true;
    if (self.DeepSearch.outlookCorrection(text)) return true;
    if (findRows().length) return false;
    return /we didn.t find anything|no results|nothing found|aucun résultat|aucun élément ne correspond|nous n.avons rien trouvé|rien trouvé/i.test(text);
  }

  // ---------- waiting & hidden-tab pause ----------
  async function waitWhileHidden(cancelled, onHidden) {
    if (!document.hidden) return false;
    dlog("tab.hidden", { path: location.pathname });
    if (onHidden) onHidden(true);
    await new Promise((resolve) => {
      let done = false;
      const finish = () => {
        if (done) return;
        done = true;
        document.removeEventListener("visibilitychange", onVis);
        clearInterval(iv);
        resolve();
      };
      const onVis = () => { if (!document.hidden || cancelled()) finish(); };
      document.addEventListener("visibilitychange", onVis);
      let lastPing = Date.now();
      const iv = setInterval(() => {
        if (!document.hidden || cancelled()) { finish(); return; }
        if (Date.now() - lastPing >= 20000) {
          lastPing = Date.now();
          try { chrome.runtime.sendMessage({ type: "keepalive" }); } catch (e) { /* ignore */ }
        }
      }, 500);
    });
    if (onHidden) onHidden(false);
    if (!cancelled()) {
      dlog("tab.visible", { path: location.pathname });
      await sleep(400);
    }
    return true;
  }

  async function waitForResults(before, cancelled, onTick, opts) {
    opts = opts || {};
    const beforeSig = Array.from(before).join(",");
    const requireChange = !!opts.requireChange && before.size > 0;
    const sameWaitMs = requireChange ? 15000 : before.size === 0 ? 12000 : 3500;
    let visibleMs = 0, lastTick = Date.now(), sawBusy = false;
    let lastSig = beforeSig, lastSame = true, stableSince = Date.now(), retried = false;
    const grew = (keys) => before.size >= 3 && Array.from(before).every((k) => keys.includes(k));
    while (visibleMs < 20000) {
      if (document.hidden) {
        await waitWhileHidden(cancelled, opts.onHidden);
        if (cancelled()) return { ok: false, unchanged: true };
        lastTick = Date.now();
        stableSince = Date.now();
        continue;
      }
      await sleep(350);
      if (cancelled()) return { ok: false, unchanged: true };
      if (document.hidden) continue;
      const now = Date.now();
      visibleMs += Math.min(now - lastTick, 1500);
      lastTick = now;
      const keys = findRows().map(rowKey);
      const sig = keys.join(",");
      if (sig !== lastSig) { lastSig = sig; stableSince = now; }
      const stable = now - stableSince;
      const same = sig === beforeSig || grew(keys);
      lastSame = same;
      const busy = isLoadingBusy();
      if (busy) sawBusy = true;
      const answered = searchAnsweredAt(lastSubmitAt);
      const sinceAnswer = answered ? now - answered : -1;
      if (!same && keys.length && stable > 800) return { ok: true, unchanged: false, answered: !!answered };
      if (noResultsShown() && (sinceAnswer > 300 || (visibleMs > 1200 && now - lastSubmitAt > 1900))) {
        return { ok: true, unchanged: false, answered: !!answered };
      }
      if (same && !requireChange && sawBusy && !busy && visibleMs > 1500 && stable > 600) {
        return { ok: true, unchanged: true, answered: !!answered };
      }
      if (same && !requireChange && !busy && sinceAnswer > 1200 && now - lastSubmitAt > 2000 && stable > 600) {
        return { ok: true, unchanged: true, answered: true };
      }
      if (requireChange && !retried && same && visibleMs > 5000 && opts.retrySubmit) {
        retried = true;
        await opts.retrySubmit();
        lastTick = Date.now();
        continue;
      }
      if (!retried && opts.retrySubmit && !keys.length && visibleMs > 7000 && !inSearchMode() && !noResultsShown()) {
        retried = true;
        dlog("retrySubmit", { reason: "no list and not in search mode after 7 s" });
        await opts.retrySubmit();
        lastTick = Date.now();
        continue;
      }
      if (!keys.length && visibleMs > 12000 && inSearchMode() && !noResultsShown()) {
        return { ok: true, unchanged: false, timedOut: true };
      }
      if (same && visibleMs > sameWaitMs && stable > 1500) {
        return { ok: true, unchanged: true };
      }
      if (onTick) onTick(Math.min(1, visibleMs / sameWaitMs));
    }
    return { ok: true, unchanged: lastSame, timedOut: true };
  }

  // ---------- opening an email from results ----------
  function fireClick(el) {
    el.scrollIntoView({ block: "center" });
    const r = el.getBoundingClientRect();
    const o = { bubbles: true, cancelable: true, view: window, clientX: r.left + 40, clientY: r.top + r.height / 2, button: 0 };
    el.dispatchEvent(new PointerEvent("pointerdown", o));
    el.dispatchEvent(new MouseEvent("mousedown", o));
    el.dispatchEvent(new PointerEvent("pointerup", o));
    el.dispatchEvent(new MouseEvent("mouseup", o));
    el.dispatchEvent(new MouseEvent("click", o));
  }
  function findRowEl(key, row) {
    const rows = findRows();
    // The same conversation can be listed several times when Outlook doesn't group: the date tells which.
    const conv = String(key).split("|")[0], ts = row && row.ts;
    let el = ts && rows.find((r) => r.getAttribute("data-convid") === conv && (rowDate(r) || {}).ts === ts);
    if (!el) el = rows.find((r) => rowKey(r) === key && !(ungrouped && ts && (rowDate(r) || { ts }).ts !== ts));
    if (!el && row && row.subject) {
      el = rows.find((r) => {
        const x = extractRow(r);
        return x.subject === row.subject && x.from === row.from && !(ungrouped && ts && x.ts && x.ts !== ts);
      });
    }
    return el;
  }
  function buildDirectRowQuery(row) {
    if (!row) return "";
    const parts = [];
    let subj = String(row.subject || "").replace(/^(re|fw|fwd|tr)\s*:\s*/i, "").replace(/"/g, " ").trim();
    if (subj && (/[\\()<>:*]/.test(subj) || subj.length > 80)) {
      const safe = subj.split(/[\\()<>:*]+/).map((s) => s.trim()).filter((s) => s.length >= 6 && !/@/.test(s))
        .sort((a, b) => b.length - a.length)[0] || "";
      subj = safe.length > 60 ? safe.slice(0, 60).replace(/\s+\S*$/, "").trim() : safe;
    }
    if (subj && subj.length >= 3) parts.push('subject:"' + subj + '"');
    const from = String(row.from || "").replace(/"/g, " ").trim();
    if (from && !/@/.test(from)) {
      const firstWord = from.split(/\s+/)[0].replace(/[,;:]+$/, "");
      if (firstWord && firstWord.length >= 3 && /^[\p{L}\p{N}._-]+$/u.test(firstWord)) parts.push("from:" + firstWord);
    } else if (from) {
      const addr = (from.match(/[^\s<>,"']+@[^\s<>,"']+/) || [])[0];
      if (addr) parts.push("from:" + addr);
    }
    return parts.join(" ");
  }
  async function scrollFindRow(key, row, maxSteps) {
    let el = findRowEl(key, row);
    if (el) return el;
    const first = findRows()[0];
    const scroller = first && scrollParent(first);
    if (!scroller) return null;
    for (let i = 0; !el && i < (maxSteps || 20); i++) {
      const prevTop = scroller.scrollTop, prevH = scroller.scrollHeight;
      scroller.scrollTop += Math.max(200, scroller.clientHeight * 0.85);
      await sleep(300);
      el = findRowEl(key, row);
      if (el) break;
      if (scroller.scrollTop === prevTop && scroller.scrollHeight === prevH) break;
    }
    return el;
  }
  async function searchAndFindRow(query, key, row) {
    if (!query) return null;
    const beforeSig = findRows().map(rowKey).join(",");
    if (!(await runInOutlook(query))) return null;
    const t0 = Date.now();
    let el = null, retried = false, lastSig = beforeSig, stableSince = t0;
    while (!el && Date.now() - t0 < 15000) {
      await sleep(200);
      el = findRowEl(key, row);
      if (el) return el;
      const now = Date.now();
      const keys = findRows().map(rowKey);
      const sig = keys.join(",");
      if (sig !== lastSig) { lastSig = sig; stableSince = now; }
      const stable = now - stableSince;
      if (noResultsShown() && now - t0 > 1500) break;
      if (keys.length && sig !== beforeSig && stable > 900) break;
      if (!retried && now - t0 > 7000 && !keys.length && !inSearchMode()) { retried = true; await runInOutlook(query); }
    }
    if (!el) el = await scrollFindRow(key, row, 25);
    return el;
  }
  let restoring = null;
  async function openRow(key, row, kql) {
    if (restoring) await restoring;
    dlog("openRow", { path: location.pathname, rowsHere: findRows().length, found: !!findRowEl(key, row), direct: buildDirectRowQuery(row) });
    let el = findRowEl(key, row);
    if (!el && findRows().length && inSearchMode()) {
      el = await scrollFindRow(key, row, 15);
    }
    if (!el) {
      const direct = buildDirectRowQuery(row);
      if (direct) el = await searchAndFindRow(direct, key, row);
      if (!el && kql && kql !== direct) el = await searchAndFindRow(kql, key, row);
    }
    if (!el) { dlog("openRow.notFound", { rowsHere: findRows().length, path: location.pathname }); return { ok: false, error: "Couldn't find that email in Outlook's list any more." }; }
    dlog("openRow.clicked", {});
    fireClick(el);
    el.classList.add("m365ds-opened");
    setTimeout(() => el.classList.remove("m365ds-opened"), 2500);
    return { ok: true };
  }

  // Opens an email of the current list and returns the text of the message Outlook shows, null when it isn't shown in
  // time, or { partial } for a conversation that may have messages left folded.
  // The text is only returned to the caller: never logged, sent or stored. Taken twice: innerText keeps lines and
  // table cells apart (textContent glues "introduction" to the next line), textContent has what isn't displayed.
  // Before opening an email, a wider look than extractRow's: "unread" anywhere before the sender's name.
  function maybeUnread(el) {
    const aria = el.getAttribute("aria-label") || "", at = aria.indexOf(extractRow(el).from || "\n");
    return /(?<!\p{L})(unread|non lue?s?)(?!\p{L})/iu.test(aria.slice(0, at >= 0 ? at : 100));
  }
  // `settle`: how long the text must stay the same; longer after an email that didn't load, which may still arrive.
  async function readRowText(el, cancelled, settle) {
    const bodies = () => Array.from(document.querySelectorAll('[id^="UniqueMessageBody"]'));
    const sig = () => bodies().map((b) => b.id + ":" + b.textContent.length).join();
    const was = sig(), open = el.getAttribute("aria-selected") === "true" && !!was;
    if (!open) fireClick(el);
    let last = null, since = Date.now();
    for (const t0 = Date.now(); Date.now() - t0 < 8000;) {
      await sleep(100);
      if (cancelled()) return null;
      const now = sig();
      if (now !== last) { last = now; since = Date.now(); }
      if (now && (open || now !== was) && Date.now() - since >= settle) {
        const text = bodies().map((b) => b.innerText + "\n" + b.textContent).join("\n");
        return document.querySelector('[data-app-section="ConversationContainer"]') ? { partial: text } : text;
      }
    }
    return null;
  }

  root.DSOutlookDom = {
    BTN_ID, MENU_ID, HOST_ID, DOCK_ID, BANNER_ID, DIM_ID,
    dlog, sleep, waitFor, findSearchInput, runInOutlook, injectedKqls,
    findRows, rowKey, extractRow, myDisplayName, myAddress, outlookShade, scrollParent,
    inSearchMode, listAreaText, noResultsShown, waitWhileHidden, waitForResults,
    openRow, readRowText, maybeUnread,
    getRestoring: () => restoring,
    searchedIn: () => searchedIn, resetScope: () => { noScope = false; },
    setRestoring: (p) => { restoring = p; },
    getSearchReqTotal: () => searchReqTotal,
    getSearchReqsLen: () => searchReqs.length
  };
})(typeof self !== "undefined" ? self : globalThis);

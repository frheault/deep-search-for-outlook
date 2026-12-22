// Advanced search form and the search-syntax help popover, shared by the toolbar popup,
// the report page and the panel inside Outlook. Styled with the Fluent tokens from theme.js.
//   DeepSearchForm.mount(container, { onSubmit(queryText), submitLabel })
//   DeepSearchForm.helpButton()  -> element with a "?" button and a hover/focus popover
(function (root) {
  "use strict";

  const CSS = `
  .dsf, .dsh { font-family: var(--ds-font); font-size: 14px; line-height: 20px; color: var(--ds-fg1); }
  .dsf-head { display: flex; align-items: center; justify-content: space-between; margin: 0 0 8px; }
  .dsf-head h2 { margin: 0; font-size: 14px; line-height: 20px; font-weight: 600; }
  .dsf-grid { display: grid; grid-template-columns: 164px minmax(0, 1fr); gap: 8px 10px; align-items: center; }
  .dsf-grid > label { color: var(--ds-fg2); font-size: 12px; line-height: 16px; white-space: nowrap; }
  .dsf-op { color: var(--ds-fg3); font-size: 11px; font-weight: 400; }
  @media (max-width: 380px) {
    .dsf-grid { grid-template-columns: 1fr; gap: 4px 0; }
    .dsf-grid > label { white-space: normal; }
    .dsf-checks { grid-column: 1; }
  }
  .dsf input[type=text], .dsf input[type=date], .dsf select {
    font: inherit; font-size: 14px; height: 32px; padding: 0 10px; box-sizing: border-box; width: 100%; min-width: 0;
    background: var(--ds-bg1); color: var(--ds-fg1); border: 1px solid var(--ds-stroke1);
    border-bottom-color: var(--ds-stroke-accessible); border-radius: var(--ds-radius); }
  .dsf input::placeholder { color: var(--ds-fg3); }
  .dsf input:hover, .dsf select:hover { border-color: var(--ds-stroke1); border-bottom-color: var(--ds-fg2); }
  .dsf input:focus, .dsf select:focus { outline: none; border-bottom: 2px solid var(--ds-brand-fg); padding-bottom: 0; }
  .dsf-dates { display: flex; gap: 8px; }
  .dsf-checks { display: flex; flex-wrap: wrap; gap: 4px 12px; grid-column: 2; }
  .dsf-checks[hidden], .dsf-grid > [hidden] { display: none; }
  .dsf-checks label { display: inline-flex; gap: 6px; align-items: center; font-size: 14px; color: var(--ds-fg1); cursor: pointer; }
  .dsf input[type=checkbox] { width: 16px; height: 16px; margin: 0; accent-color: var(--ds-brand); }
  .dsf-more { margin-top: 10px; }
  .dsf-more summary { cursor: pointer; font-size: 12px; line-height: 16px; color: var(--ds-brand-fg); width: max-content; }
  .dsf-more summary:hover { text-decoration: underline; }
  .dsf-more .dsf-grid { margin-top: 8px; }
  .dsf-history { display: flex; gap: 8px; align-items: center; margin-top: 10px; cursor: pointer; font-size: 14px; }
  .dsf-checks-note { grid-column: 2; color: var(--ds-fg3); font-size: 12px; line-height: 16px; margin-top: -4px; }
  .dsf-history small { color: var(--ds-fg3); font-size: 12px; }
  .dsf-recent { margin-top: 10px; border: 1px solid var(--ds-stroke2); border-radius: var(--ds-radius); background: var(--ds-bg2); padding: 6px 8px; }
  .dsf-recent[hidden] { display: none; }
  .dsf-recent-title { font-size: 11px; line-height: 16px; color: var(--ds-fg3); font-weight: 600; margin: 0 0 4px; display: flex; justify-content: space-between; }
  .dsf-recent ul { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 2px; max-height: 128px; overflow-y: auto; }
  .dsf-recent li { display: flex; align-items: center; gap: 4px; border-radius: var(--ds-radius); }
  .dsf-recent li:hover { background: var(--ds-bg-hover); }
  .dsf-recent-fill { flex: 1; min-width: 0; display: flex; align-items: center; gap: 6px; padding: 4px 6px; border: 0;
    background: transparent; color: var(--ds-fg1); font: 12px/16px var(--ds-mono); text-align: left; cursor: pointer; border-radius: var(--ds-radius); }
  .dsf-recent-fill span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .dsf-recent-run { flex: none; width: 24px; height: 24px; display: inline-flex; align-items: center; justify-content: center;
    border: 0; border-radius: var(--ds-radius); background: transparent; color: var(--ds-brand-fg); cursor: pointer; }
  .dsf-recent-run:hover { background: var(--ds-brand-tint); }
  .dsf-recent-run .ic { width: 14px; height: 14px; }
  .dsf-recent-meta { color: var(--ds-fg3); font: 11px/14px var(--ds-font); flex: none; }
  .dsf-recent-star { flex: none; width: 22px; height: 22px; display: inline-flex; align-items: center; justify-content: center;
    border: 0; border-radius: var(--ds-radius); background: transparent; color: var(--ds-brand-fg); cursor: pointer; padding: 0; }
  .dsf-recent-star:hover { background: var(--ds-brand-tint); }
  .dsf-recent-star .ic { width: 13px; height: 13px; }
  .dsf-recent-tip { margin-top: 6px; padding: 5px 8px; border-radius: var(--ds-radius); background: var(--ds-brand-tint);
    border: 1px solid var(--ds-brand-stroke); color: var(--ds-fg1); font: 11px/15px var(--ds-font); }
  .dsf-recent-tip[hidden] { display: none; }
  .dsf-date-note { grid-column: 2; font-size: 11px; color: var(--ds-fg3); margin-top: -4px; }
  .dsf-preview { margin-top: 12px; padding: 8px 10px; border-radius: var(--ds-radius); background: var(--ds-bg3);
    color: var(--ds-fg2); font: 12px/16px var(--ds-mono); word-break: break-word; min-height: 16px;
    border: 1px solid var(--ds-stroke2); }
  .dsf-preview:empty::before { content: "Your search will appear here"; color: var(--ds-fg3); font-family: var(--ds-font); }
  .dsf-warn { margin-top: 8px; font-size: 12px; line-height: 16px; color: var(--ds-danger, #c4314b); }
  .dsf-warn[hidden] { display: none; }
  .dsf-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 12px; }
  .ds-btn { font: 600 14px/20px var(--ds-font); height: 32px; padding: 0 12px; min-width: 64px; border-radius: var(--ds-radius);
    cursor: pointer; border: 1px solid var(--ds-stroke1); background: var(--ds-bg1); color: var(--ds-fg1);
    display: inline-flex; align-items: center; justify-content: center; gap: 6px; }
  .ds-btn:hover { background: var(--ds-bg-hover); }
  .ds-btn:active { background: var(--ds-bg-pressed); }
  .ds-btn.primary { background: var(--ds-brand); border-color: transparent; color: var(--ds-on-brand); }
  .ds-btn.primary:hover { background: var(--ds-brand-hover); }
  .ds-btn.primary:active { background: var(--ds-brand-pressed); }
  .ds-btn:focus-visible, .dsh-btn:focus-visible { outline: 2px solid var(--ds-fg1); outline-offset: 1px; }
  .ic { width: 20px; height: 20px; flex: none; }
  /* help */
  .dsh { position: relative; display: inline-flex; }
  .dsh-btn { display: inline-flex; align-items: center; gap: 4px; height: 24px; padding: 0 6px; border: 0;
    background: transparent; color: var(--ds-brand-fg); font: 400 12px/16px var(--ds-font); border-radius: var(--ds-radius);
    cursor: help; }
  .dsh-btn:hover { background: var(--ds-bg-hover); }
  .dsh-btn .ic { width: 16px; height: 16px; }
  .dsh-pop { position: fixed; z-index: 2147483001; width: 380px; max-width: calc(100vw - 16px); overflow: auto; box-sizing: border-box;
    background: var(--ds-bg1); color: var(--ds-fg1); border-radius: var(--ds-radius-l); box-shadow: var(--ds-shadow16);
    border: 1px solid var(--ds-stroke2); padding: 12px 14px; font-size: 12px; line-height: 16px; text-align: left; }
  .dsh-pop[hidden] { display: none; }
  .dsh-pop h3 { margin: 0 0 8px; font-size: 14px; line-height: 20px; font-weight: 600; }
  .dsh-pop h4 { margin: 10px 0 4px; font-size: 12px; font-weight: 600; color: var(--ds-fg2); }
  .dsh-pop table { border-collapse: collapse; width: 100%; }
  .dsh-pop td { padding: 3px 0; vertical-align: top; color: var(--ds-fg2); }
  .dsh-pop td:first-child { width: 46%; padding-right: 8px; }
  .dsh-pop td:first-child code { white-space: nowrap; display: inline-block; margin: 0 2px 2px 0; }
  .dsh-pop code { font: 12px/16px var(--ds-mono); background: var(--ds-bg3); color: var(--ds-fg1);
    padding: 1px 4px; border-radius: 2px; border: 1px solid var(--ds-stroke2); }
  .dsh-pop p { margin: 8px 0 0; color: var(--ds-fg3); }`;

  const el = root.DSShared.el;
  const code = (t) => el("code", { text: t });
  function helpTable(rows) {
    return el("table", null, rows.map(([left, right]) =>
      el("tr", null, [el("td", null, left), el("td", null, right)])
    ));
  }
  function buildHelpNodes() {
    return [
      el("h3", { text: "Search tips" }),
      helpTable([
        [[code("budget report")], ["Both words, in any form (reports, reporting)"]],
        [[code("+budget")], ["Must appear"]],
        [[code("-draft")], ["Leave out emails with this word"]],
        [[code("q3 OR q4")], ["Either word (capitals; ", code("AND"), " works too)"]],
        [[code("(q3 OR q4) budget")], ["Group with parentheses"]],
        [[code('"annual review"')], ["Exact phrase, words together (in Must be exact, words without quotes are separate: ", code("AND"), "; ", code("OR"), " = either)"]],
        [[code("budg*")], ["Starts with"]]
      ]),
      el("h4", { text: "Where and when" }),
      helpTable([
        [[code("subject:invoice")], ["Only in the subject (also ", code("body:"), ")"]],
        [[code("attachment:.pdf")], ["In an attachment's name"]],
        [[code("from:marie"), " ", code("to:bob")], ["Sender or recipient"]],
        [[code('received:"last week"')], ["today, yesterday, this/last week, month, year"]],
        [[code("received>=2026-01-01")], ["On or after a date (", code("<="), " before)"]],
        [[code("hasattachments:yes")], ["Also ", code("isread:no"), ", ", code("isflagged:yes")]]
      ]),
      el("h4", { text: "From and To fields" }),
      helpTable([
        [[code("alice, bob")], ["Either person"]],
        [[code("alice AND bob")], ["Both (for To: sent to both)"]],
        [[code("-noreply")], ["Not this person"]]
      ]),
      el("h4", { text: "Codes, numbers and parts of words" }),
      helpTable([
        [[code("INV-2024-0457")], ["Codes are also searched as their pieces"]],
        [[code("*w65")], ["Text inside a word: kept only if it appears (filtered on the results page)"]],
        [[code("cc:alice"), " ", code("category:Finance")], ["Also ", code("importance:high"), ", ", code("attachment:report.xlsx")]]
      ]),
      el("p", null, [
        "Typos are forgiven: misspelled words are matched to the closest common word. Tick ",
        el("b", { text: "Split by date" }),
        " on wide searches when results hit Outlook\u2019s ~1,000-result limit."
      ])
    ];
  }
  function ensureStyle(node) {
    const rootNode = node.getRootNode();
    const host = rootNode instanceof ShadowRoot ? rootNode : document.head;
    if (!host.querySelector("style[data-dsf]")) {
      const st = el("style", { "data-dsf": "1" });
      st.textContent = CSS;
      host.appendChild(st);
    }
  }
  const icon = (name, attrs) => (root.DSIcons && root.DSIcons.el ? root.DSIcons.el(name, attrs) : document.createTextNode(""));
  let uid = 0;

  // "?" button; the popover opens on hover or keyboard focus, and stays open on click.
  function helpButton(label) {
    const id = "dsh-pop-" + ++uid;
    const wrap = el("span", { class: "dsh" });
    const btn = el("button", { type: "button", class: "dsh-btn", "aria-expanded": "false", "aria-controls": id },
      [icon("help16"), el("span", { text: label || "Search tips" })]);
    const pop = el("div", { class: "dsh-pop", id, role: "dialog", "aria-label": "Search tips", hidden: "" }, buildHelpNodes());
    wrap.append(btn, pop);
    let pinned = false, hideTimer = null;
    // Fixed to the viewport so it is never clipped by a small popup or a scrolling panel.
    const place = () => {
      const r = btn.getBoundingClientRect();
      const vw = window.innerWidth, vh = window.innerHeight;
      const w = Math.min(380, vw - 16);
      pop.style.position = "fixed";
      pop.style.width = w + "px";
      pop.style.left = Math.round(Math.max(8, Math.min(r.right - w, vw - w - 8))) + "px";
      pop.style.right = "auto";
      const below = vh - r.bottom - 12;
      if (below >= 240 || below >= r.top) {
        pop.style.top = Math.round(r.bottom + 4) + "px"; pop.style.bottom = "auto"; pop.style.maxHeight = below + "px";
      } else {
        pop.style.top = "auto"; pop.style.bottom = Math.round(vh - r.top + 4) + "px"; pop.style.maxHeight = (r.top - 12) + "px";
      }
    };
    let openTimer = null;
    const show = () => { clearTimeout(hideTimer); clearTimeout(openTimer); place(); pop.hidden = false; btn.setAttribute("aria-expanded", "true"); };
    // A cursor passing over the button must not cover the form: open after a short, deliberate hover.
    const showSoon = () => { clearTimeout(hideTimer); clearTimeout(openTimer); openTimer = setTimeout(show, 450); };
    const hide = () => { clearTimeout(openTimer); if (pinned) return; hideTimer = setTimeout(() => { pop.hidden = true; btn.setAttribute("aria-expanded", "false"); }, 150); };
    btn.addEventListener("mouseenter", showSoon);
    btn.addEventListener("mouseleave", hide);
    pop.addEventListener("mouseenter", show);
    pop.addEventListener("mouseleave", hide);
    btn.addEventListener("focus", () => { if (btn.matches(":focus-visible")) show(); }); // keyboard focus only
    btn.addEventListener("blur", hide);
    btn.addEventListener("click", (e) => { e.preventDefault(); pinned = !pinned; pinned ? show() : (pop.hidden = true, btn.setAttribute("aria-expanded", "false")); });
    wrap.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !pop.hidden) { e.stopPropagation(); pinned = false; pop.hidden = true; btn.setAttribute("aria-expanded", "false"); btn.focus(); }
    });
    queueMicrotask(() => ensureStyle(wrap));
    return wrap;
  }

  const FIELDS = [
    ["phrase", "Must be exact", "", 'tractography bundle · "annual review"',
      "Every word must appear exactly as written: no typos, plurals or word forms. Spaces, commas and AND all mean every word is required (tractography bundle = both, anywhere); write OR for either (tractography OR bundle). Put text in quotes to keep it together (\"annual review\"). Heavily weighted when matched; for codes or names with - or _ (e.g. PR-1337, file_v2), use 'Must be similar' instead."],
    ["must", "Must be similar", "", "contract, invoice (typos, plurals & -/_ codes)",
      "Every word is required (never dropped). Spaces, commas and AND all mean every word (contract, invoice = both); write OR for either (contract OR invoice). Allows typos, plurals, word roots, partial words, synonyms, and codes with - or _ (e.g. INV-2024, PR-1337)."],
    ["words", "Could be present", "", "budget q3 (all first, then any)",
      "Flexible words. Spaces, commas and AND mean all words: emails with all of them are found first, then emails with any of them, and emails matching more words rank higher. Write OR for either (budget OR q3). Allows typos, plurals and word roots."],
    ["exclude", "Exclude", "", "draft newsletter",
      "Leave out emails containing any of these words."],
    ["from", "From", "", "alice, bob = either · -name = not",
      "Sender name or email. Commas or OR = either, AND = both, -name = exclude."],
    ["to", "To", "(CC/BCC)", "alice AND bob = both · alice, bob = either",
      "Matches any recipient in To, CC, or BCC. Commas or OR = either, AND = both, -name = exclude."]
  ];

  function mount(container, opts) {
    opts = opts || {};
    const form = el("form", { class: "dsf", autocomplete: "off" });
    const head = el("div", { class: "dsf-head" },
      [opts.title === false ? el("span") : el("h2", { text: opts.title || "Advanced search" }), helpButton()]);
    const grid = el("div", { class: "dsf-grid" });
    const inputs = {};
    FIELDS.forEach(([name, label, op, ph, tip]) => {
      const id = "dsf-" + name + "-" + ++uid;
      inputs[name] = el("input", { type: "text", id, placeholder: ph, title: tip || "" });
      const lbl = el("label", { for: id, title: tip || "" });
      lbl.append(document.createTextNode(label + (op ? " " : "")));
      if (op) lbl.append(el("span", { class: "dsf-op", text: op }));
      grid.append(lbl, inputs[name]);
    });
    const selectRow = (targetGrid, name, label, options) => {
      const id = "dsf-" + name + "-" + ++uid;
      inputs[name] = el("select", { id });
      options.forEach(([v, t]) => inputs[name].appendChild(el("option", { value: v, text: t })));
      targetGrid.append(el("label", { for: id, text: label }), inputs[name]);
    };
    selectRow(grid, "folder", "Folders", root.DeepSearch.FOLDER_SCOPES || [
      ["all", "All folders"], ["inbox", "Inbox only"], ["deleted_archived", "Deleted / Archived"], ["user", "User-created folders"]
    ]);
    selectRow(grid, "date", "Date", [["", "Any time"], ["today", "Today"], ["yesterday", "Yesterday"], ["this week", "This week"],
      ["last week", "Last week"], ["this month", "This month"], ["last month", "Last month"], ["this year", "This year"],
      ["custom", "Between dates…"]]);
    inputs.after = el("input", { type: "date", "aria-label": "From date" });
    inputs.before = el("input", { type: "date", "aria-label": "To date" });
    const dates = el("div", { class: "dsf-dates" }, [inputs.after, inputs.before]);
    const datesLabel = el("label", { text: "Between" });
    const dateNote = el("div", { class: "dsf-date-note", text: "Start date is after end date; dates will be swapped automatically." });
    dateNote.hidden = true;
    grid.append(datesLabel, dates, dateNote);
    const checks = el("div", { class: "dsf-checks" });
    [["attachments", "Has attachment"], ["unread", "Unread"], ["flagged", "Flagged"], ["important", "Important"]].forEach(([n, t]) => {
      inputs[n] = el("input", { type: "checkbox" });
      checks.appendChild(el("label", {}, [inputs[n], document.createTextNode(t)]));
    });
    const checksNote = el("div", { class: "dsf-checks-note", text: "Applied to the results, so you can untick them there." });
    const fq = (v) => root.DeepSearch.formToQuery(v, { flags: false });
    grid.append(el("span"), checks, el("span"), checksNote);

    // Include older mail toggle sits above More options.
    inputs.history = el("input", { type: "checkbox" });
    const historyRow = el("label", { class: "dsf-history", title: "Outlook returns at most about 1,000 results per search, so a wide search can miss mail. This runs one search per year, quarter or month (your choice in Settings) and merges them, each with its own ~1,000 limit. Slower." },
      [inputs.history, el("span", null, ["Split by date ", el("small", { text: "(rare: only for wide searches where 1,000+ hits are likely)" })])]);

    // Less common fields, folded away (Look in is now inside More options).
    const more = el("details", { class: "dsf-more" });
    more.appendChild(el("summary", { text: "More options" }));
    const moreGrid = el("div", { class: "dsf-grid" });
    selectRow(moreGrid, "where", "Look in", [["all", "Anywhere"], ["subject", "Subject only"], ["body", "Body only"], ["attachment", "Attachment names only"]]);
    [["category", "Category", "Finance, Red category", "Outlook category name. Commas or OR = either, AND = both, -name = exclude."],
     ["attachName", "Attachment name", "report.xlsx, .pdf", "Attachment file name, part of it, or an extension (.pdf). Commas or OR = either, AND = both, -name = exclude."]].forEach(([name, label, ph, tip]) => {
      const id = "dsf-" + name + "-" + ++uid;
      inputs[name] = el("input", { type: "text", id, placeholder: ph, title: tip });
      moreGrid.append(el("label", { for: id, text: label, title: tip }), inputs[name]);
    });
    inputs.fuzzy = el("input", { type: "checkbox" });
    inputs.fuzzy.checked = true;
    const fuzzyWrap = el("div", { class: "dsf-checks" }, [
      el("label", { title: "Match typos, plural/singular forms, synonyms and word roots. Turn off for exact words only." },
        [inputs.fuzzy, document.createTextNode("Fuzzy matching (typos & word forms)")])
    ]);
    inputs.inAttach = el("input", { type: "checkbox" });
    inputs.inAttach.checked = false;
    const attachWrap = el("div", { class: "dsf-checks" }, [
      el("label", { title: "Off by default. Include emails where a required word, or all your words, are only in an attachment and not in the email itself. You can also change it on the results page." },
        [inputs.inAttach, document.createTextNode("Include when found in attachment")])
    ]);
    // Kept as a setting (also in Settings), as it is a choice about how to search, not what to search.
    const readBox = el("input", { type: "checkbox" });
    readBox.checked = true;
    const readWrap = el("div", { class: "dsf-checks" }, [
      el("label", { title: "On by default. Outlook finds words inside attached files without saying so. When that leaves a doubt, the email is opened in Outlook to see if the word is in its text: exact, but slower. Unread emails are not opened. Off: faster, and those words are marked \u201cbody or attachment\u201d." },
        [readBox, document.createTextNode("Open unclear emails to validate (exact, slower)")])
    ]);
    if (typeof chrome !== "undefined" && chrome.storage && chrome.storage.sync) {
      try { chrome.storage.sync.get("readUnclear", (s) => { void chrome.runtime.lastError; readBox.checked = !(s && s.readUnclear === false); }); } catch (e) { /* reloaded */ }
      readBox.addEventListener("change", () => { try { chrome.storage.sync.set({ readUnclear: readBox.checked }); } catch (e) { /* reloaded */ } });
    }
    moreGrid.append(el("span"), fuzzyWrap, el("span"), attachWrap, el("span"), readWrap);
    more.appendChild(moreGrid);

    // Live-filtered past search history strip (inside More options).
    const recentBox = el("div", { class: "dsf-recent", hidden: "" });
    const recentTitle = el("div", { class: "dsf-recent-title" });
    const recentList = el("ul");
    const recentTip = el("div", { class: "dsf-recent-tip", role: "status", hidden: "",
      text: "To remove a favorite, click the Deep Search toolbar icon → Saved tab, or click Saved on its results page." });
    let recentTipTimer = null;
    const showRecentTip = () => {
      recentTip.hidden = false;
      clearTimeout(recentTipTimer);
      recentTipTimer = setTimeout(() => { recentTip.hidden = true; }, 5500);
    };
    recentBox.append(recentTitle, recentList, recentTip);
    more.appendChild(recentBox); // history lives under More options to keep the main form short

    const preview = el("div", { class: "dsf-preview", "aria-live": "polite", title: "The search that will run" });
    const warn = el("div", { class: "dsf-warn", role: "alert", hidden: "", text: "Enter at least 3 characters to search." });
    const clear = el("button", { type: "button", class: "ds-btn", text: "Clear" });
    const go = el("button", { type: "submit", class: "ds-btn primary" }, [icon("search"), el("span", { text: opts.submitLabel || "Deep search" })]);
    form.append(head, grid, historyRow, more, preview, warn, el("div", { class: "dsf-actions" }, [clear, go]));
    container.appendChild(form);
    ensureStyle(form);

    let historyItems = [], savedItems = [];
    function loadHistory() {
      if (typeof chrome === "undefined" || !chrome.runtime || !chrome.runtime.sendMessage) return;
      try {
        chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
          if (chrome.runtime.lastError || !res) return;
          savedItems = Array.isArray(res.saved) ? res.saved : [];
          historyItems = Array.isArray(res.history) ? res.history : [];
          renderRecent();
        });
      } catch (e) { /* ignore */ }
    }

    function values() {
      const v = {};
      Object.entries(inputs).forEach(([k, e]) => (v[k] = e.type === "checkbox" ? e.checked : e.value));
      return v;
    }
    function applyValues(entry) {
      Object.values(inputs).forEach((e) => (e.type === "checkbox" ? (e.checked = false) : (e.value = "")));
      inputs.where.value = "all";
      inputs.folder.value = entry.folder || "all";
      inputs.history.checked = !!entry.history;
      inputs.fuzzy.checked = entry.fuzzy !== false;
      inputs.inAttach.checked = false; // off by default
      if (entry.form && typeof entry.form === "object") {
        Object.entries(entry.form).forEach(([k, val]) => {
          if (k === "cc" && val) {
            inputs.to.value = inputs.to.value ? inputs.to.value + ", " + String(val) : String(val);
            return;
          }
          if (k === "any" && !entry.form.words && val) {
            const s = String(val).trim();
            const toks = s.match(/"[^"]+"|[^\s,]+/g) || [];
            inputs.words.value = toks.length > 1 && !/\bOR\b/.test(s) ? toks.join(" OR ") : s;
            return;
          }
          if (!inputs[k]) return;
          if (inputs[k].type === "checkbox") inputs[k].checked = !!val;
          else inputs[k].value = val == null ? "" : String(val);
        });
        if (entry.form.where && entry.form.where !== "all" || entry.form.category || entry.form.attachName || entry.form.fuzzy === false || entry.form.inAttach === true) {
          more.open = true;
        }
      } else if (entry.q) {
        inputs.words.value = entry.q;
      }
      update();
      inputs.words.focus();
    }
    function filterTokens() {
      const v = values();
      const raw = [v.words, v.must, v.phrase, v.exclude, v.from, v.to, v.category, v.attachName].join(" ").trim().toLowerCase();
      return raw ? raw.split(/\s+/).filter(Boolean) : [];
    }
    function renderRecent() {
      if (!savedItems.length && !historyItems.length) { recentBox.hidden = true; return; }
      const toks = filterTokens();
      const v = values();
      const matchItem = (item) => {
        const formText = item.form ? Object.values(item.form).filter((x) => typeof x === "string").join(" ") : "";
        const hay = [item.q, item.folder, formText].join(" ").toLowerCase();
        if (v.folder && v.folder !== "all" && item.folder && item.folder !== v.folder) return false;
        return toks.every((t) => hay.includes(t));
      };
      const combined = savedItems.map((x) => Object.assign({ _saved: true }, x))
        .concat(historyItems.map((x) => Object.assign({ _saved: false }, x)));
      const matches = combined.filter(matchItem)
        // Same text twice = one line (saved wins); a "by date" run and a plain run are two searches.
        .filter((item, i, all) => all.findIndex((o) => o.q === item.q && (o.folder || "all") === (item.folder || "all") && !!o.history === !!item.history) === i)
        .slice(0, 6);
      if (!matches.length) { recentBox.hidden = true; return; }
      const hasSaved = matches.some((m) => m._saved);
      const hasRecent = matches.some((m) => !m._saved);
      recentTitle.textContent = toks.length
        ? "Matching saved & past searches"
        : hasSaved && hasRecent ? "Saved & recent searches (click to fill)"
        : hasSaved ? "Saved searches (click to fill)"
        : "Recent searches (click to fill)";
      recentList.replaceChildren();
      matches.forEach((item) => {
        const li = el("li");
        if (item._saved) {
          const starBtn = el("button", { type: "button", class: "dsf-recent-star", title: "Saved search — click for how to remove",
            "aria-label": "Saved search — how to remove" }, [icon("starFilled")]);
          starBtn.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); showRecentTip(); });
          li.append(starBtn);
        }
        const fillBtn = el("button", { type: "button", class: "dsf-recent-fill", title: item._saved ? "Saved search — click to fill form" : "Fill form with this search" });
        fillBtn.append(el("span", { text: item.q }));
        if (item.history) fillBtn.append(el("span", { class: "dsf-recent-meta", text: "by date" }));
        if (item.folder && item.folder !== "all") {
          const fl = (root.DeepSearch.FOLDER_SCOPES || []).find(([k]) => k === item.folder);
          if (fl) fillBtn.append(el("span", { class: "dsf-recent-meta", text: fl[1] }));
        }
        const fl = item.form ? [["attachments", "attachment"], ["unread", "unread"], ["flagged", "flagged"], ["important", "important"]]
          .filter(([k]) => item.form[k]).map(([, t]) => t).concat(item.form.inAttach === true ? ["in attachments"] : []) : [];
        if (fl.length) fillBtn.append(el("span", { class: "dsf-recent-meta", text: fl.join(", ") }));
        fillBtn.addEventListener("click", () => applyValues(item));
        const runBtn = el("button", { type: "button", class: "dsf-recent-run", title: "Run this search now", "aria-label": "Run " + item.q }, [icon("search")]);
        runBtn.addEventListener("click", () => {
          if (opts.onSubmit) opts.onSubmit(item.q, { history: !!item.history, folder: item.folder || "all", fuzzy: item.fuzzy !== false, form: item.form || null });
        });
        li.append(fillBtn, runBtn);
        recentList.append(li);
      });
      recentBox.hidden = false;
    }

    function update() {
      const custom = inputs.date.value === "custom";
      datesLabel.style.display = dates.style.display = custom ? "" : "none";
      dateNote.hidden = !(custom && inputs.after.value && inputs.before.value && inputs.after.value > inputs.before.value);
      preview.textContent = fq(values());
      renderRecent();
    }
    form.addEventListener("input", () => { warn.hidden = true; update(); });
    form.addEventListener("change", () => { warn.hidden = true; update(); });
    clear.addEventListener("click", () => {
      Object.values(inputs).forEach((e) => (e.type === "checkbox" ? (e.checked = false) : (e.value = "")));
      more.open = false;
      inputs.where.value = "all";
      inputs.folder.value = "all";
      inputs.fuzzy.checked = true;
      inputs.inAttach.checked = false;
      warn.hidden = true;
      update();
      inputs.words.focus();
    });
    let submitting = false;
    form.addEventListener("submit", (e) => {
      e.preventDefault();
      if (submitting) return;
      const v = values();
      const q = fq(v);
      if (!root.DeepSearch.hasMinChars(q)) {
        warn.hidden = false;
        inputs.words.focus();
        return;
      }
      if (opts.onSubmit) {
        submitting = true;
        go.disabled = true;
        setTimeout(() => { submitting = false; go.disabled = false; }, 600);
        opts.onSubmit(q, { history: inputs.history.checked, folder: inputs.folder.value || "all", fuzzy: inputs.fuzzy.checked, form: v });
      }
    });
    form.addEventListener("keydown", (e) => e.stopPropagation()); // keep Outlook's shortcuts out
    update();
    loadHistory();
    const dispose = () => {}; // nothing listens outside the form
    return { focus: () => inputs.words.focus(), values, reloadHistory: loadHistory, dispose };
  }

  root.DeepSearchForm = { mount, helpButton, CSS };
})(typeof self !== "undefined" ? self : globalThis);

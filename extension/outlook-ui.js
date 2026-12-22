// Outlook Web injected UI: search-bar buttons, form dropdown panel, bottom results dock,
// active-search banner, dim overlay, and temporary favicon.
// Loaded after shared.js, icons.js, theme.js, form.js, and outlook-dom.js.
(function (root) {
  "use strict";

  const dom = self.DSShared.el;
  const DOM = self.DSOutlookDom;
  const { BTN_ID, MENU_ID, HOST_ID, DOCK_ID, BANNER_ID, DIM_ID, dlog, findSearchInput, outlookShade } = DOM;

  const PANEL_WIDTH = 610;
  const DOCK_BAR = 30;
  const SEARCH_FAVICON = "data:image/svg+xml," + encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">' +
    '<rect width="32" height="32" rx="6" fill="#0f6cbd"/>' +
    '<circle cx="14" cy="14" r="6.5" fill="none" stroke="#fff" stroke-width="2.8"/>' +
    '<line x1="19" y1="19" x2="25.5" y2="25.5" stroke="#fff" stroke-width="2.8" stroke-linecap="round"/>' +
    '</svg>'
  );

  let callbacks = { onDeepSearch: () => {}, onDeepSearchFromBox: () => {} };
  function init(cbs) { callbacks = Object.assign(callbacks, cbs || {}); }

  // The theme our pieces in the Outlook page use: the setting, with "system" meaning Outlook's.
  let themeSetting = "system";
  try {
    chrome.storage.sync.get("theme", (r) => { themeSetting = (r && r.theme) || "system"; });
    chrome.storage.onChanged.addListener((ch, area) => { if (area === "sync" && ch.theme) themeSetting = ch.theme.newValue || "system"; });
  } catch (e) { /* ignore */ }
  function uiShade() {
    if (themeSetting === "dark" || themeSetting === "light") return themeSetting;
    return outlookShade() || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
  }

  // ---------- panel ----------
  let panel = null;
  const PANEL_CSS = `
    :host { all: initial; }
    :host([hidden]) { display: none !important; }
    .p { position: fixed; z-index: 2147483000; width: min(720px, calc(100vw - 16px)); max-height: 80vh; overflow: auto; box-sizing: border-box;
      background: var(--ds-bg1); color: var(--ds-fg1); border-radius: var(--ds-radius-l); padding: 10px 16px 16px;
      box-shadow: var(--ds-shadow28); border: 1px solid var(--ds-stroke2);
      font-family: var(--ds-font); font-size: 14px; line-height: 20px; }
    .p-head { display: flex; align-items: center; justify-content: space-between; margin: 0 0 8px; }
    .p-actions { display: inline-flex; align-items: center; gap: 2px; }
    .p-title { font-weight: 600; font-size: 14px; line-height: 20px; color: var(--ds-fg1); }
    .x { width: 32px; height: 32px; display: inline-flex; align-items: center; justify-content: center;
      border: 0; border-radius: var(--ds-radius); background: transparent; color: var(--ds-fg2); cursor: pointer; }
    .x:hover { background: var(--ds-bg-hover); color: var(--ds-fg1); }
    .x:focus-visible { outline: 2px solid var(--ds-fg1); outline-offset: -2px; }
    [hidden] { display: none !important; }
    .ic { width: 20px; height: 20px; }`;

  function buildPanel() {
    const host = document.createElement("div");
    host.id = HOST_ID;
    const sh = host.attachShadow({ mode: "open" });
    const stTheme = dom("style", { text: self.DSTheme.css(":host") });
    const stPanel = dom("style", { text: PANEL_CSS });
    const gearBtn = dom("button", { type: "button", class: "x gear", "aria-label": "Settings", title: "Settings" }, [self.DSIcons.el("settings")]);
    const closeBtn = dom("button", { type: "button", class: "x close", "aria-label": "Close", title: "Close (Esc)" }, [self.DSIcons.el("dismiss")]);
    const box = dom("div", { class: "p", role: "dialog", "aria-label": "Deep search" }, [
      dom("div", { class: "p-head" }, [
        dom("span", { class: "p-title", text: "Deep Search" }),
        dom("span", { class: "p-actions" }, [gearBtn, closeBtn])
      ]),
      dom("div", { "data-panel": "adv" })
    ]);
    sh.append(stTheme, stPanel, box);
    document.documentElement.appendChild(host);
    self.DSTheme.apply(host, { system: outlookShade });
    const $ = (s) => sh.querySelector(s);
    const form = self.DeepSearchForm.mount($("[data-panel=adv]"), {
      onSubmit: (q, o) => { closePanel(); callbacks.onDeepSearch(q, o); }, title: false
    });
    closeBtn.addEventListener("click", closePanel);
    gearBtn.addEventListener("click", () => {
      try { chrome.runtime.sendMessage({ type: "openOptions" }); } catch (e) { /* extension reloaded */ }
    });
    box.addEventListener("keydown", (e) => { if (e.key === "Escape") closePanel(); e.stopPropagation(); });
    return { host, box, focus: () => form.focus(), reloadHistory: () => form.reloadHistory && form.reloadHistory() };
  }

  // Under its button, inside the window, and above the collapsed results panel (its last row is the Search button).
  function placePanel() {
    const anchor = document.getElementById(MENU_ID) || document.getElementById(BTN_ID);
    const r = anchor ? anchor.getBoundingClientRect() : { left: 20, bottom: 60, right: 400 };
    const w = Math.min(PANEL_WIDTH, window.innerWidth - 16);
    const free = window.innerHeight - r.bottom - 18 - (dock && dock.host.isConnected ? DOCK_BAR : 0);
    panel.box.style.width = w + "px";
    panel.box.style.top = Math.round(r.bottom + 6) + "px";
    panel.box.style.maxHeight = Math.max(160, free) + "px";
    panel.box.style.left = Math.round(Math.max(8, Math.min(r.right - w, window.innerWidth - w - 8))) + "px";
  }
  // Outlook moves its search bar a moment after the window changes size.
  window.addEventListener("resize", () => {
    const again = () => { if (panel && !panel.host.hidden) placePanel(); };
    again();
    setTimeout(again, 400);
  });
  function openPanel() {
    if (!panel) panel = buildPanel();
    if (themeSetting === "system") panel.host.setAttribute("data-theme", outlookShade() || "system");
    if (dock && dock.setMin) dock.setMin(true);
    panel.host.hidden = false;
    panel.host.style.display = "";
    placePanel();
    panel.reloadHistory();
    panel.focus();
  }
  function closePanel() {
    if (!panel) return;
    panel.host.hidden = true;
    panel.host.style.display = "none";
  }
  function togglePanel() {
    if (panel && !panel.host.hidden) closePanel();
    else openPanel();
  }
  document.addEventListener("mousedown", (e) => {
    if (!panel || panel.host.hidden) return;
    const path = e.composedPath();
    if (path.includes(panel.host) || path.includes(document.getElementById(MENU_ID))) return;
    closePanel();
  }, true);

  // ---------- search-bar buttons ----------
  function surfaceShade(el) {
    for (let n = el; n && n !== document.documentElement; n = n.parentElement) {
      const s = self.DSTheme && self.DSTheme.shade(getComputedStyle(n).backgroundColor);
      if (s) return s;
    }
    return outlookShade() || "";
  }
  function syncButtonShade() {
    const btn = document.getElementById(BTN_ID);
    const group = btn && btn.parentElement;
    if (group && group.isConnected) {
      group.classList.toggle("m365ds-light", surfaceShade(group.parentElement) === "light");
    }
    if (themeSetting === "system") {
      const sh = outlookShade();
      if (sh) {
        if (panel && panel.host) panel.host.setAttribute("data-theme", sh);
        if (dock && dock.host) {
          dock.host.setAttribute("data-theme", sh);
          try { dock.frame && dock.frame.contentWindow && dock.frame.contentWindow.postMessage({ dsDock: true, type: "theme", shade: sh }, extOrigin()); } catch (e) { /* ignore */ }
        }
        const b = document.getElementById(BANNER_ID);
        if (b) b.classList.toggle("m365ds-dark", sh === "dark");
      }
    }
  }
  let shadeTimer = null;
  function scheduleShadeSync() {
    if (shadeTimer) return;
    shadeTimer = setTimeout(() => { shadeTimer = null; syncButtonShade(); }, 150);
  }
  function injectButtons() {
    if (document.getElementById(BTN_ID)) { syncButtonShade(); return; }
    const input = findSearchInput();
    if (!input) return;
    const host = input.closest("[role='search'], form, div") || input.parentElement;
    if (!host || !host.parentElement) return;

    const btn = document.createElement("button");
    btn.id = BTN_ID;
    btn.type = "button";
    btn.className = "m365ds-btn";
    btn.title = "Deep search Outlook (Alt+Shift+D in Outlook, Alt+Shift+F for toolbar popup)";
    btn.replaceChildren(self.DSIcons.el("search"), dom("span", { text: "Deep search" }));
    btn.addEventListener("mousedown", (e) => e.preventDefault());
    btn.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); callbacks.onDeepSearchFromBox(); });

    const menu = document.createElement("button");
    menu.id = MENU_ID;
    menu.type = "button";
    menu.className = "m365ds-menu";
    menu.title = "Advanced search";
    menu.setAttribute("aria-label", "Advanced search");
    menu.replaceChildren(self.DSIcons.el("chevron"));
    menu.addEventListener("mousedown", (e) => e.preventDefault());
    menu.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); togglePanel(); });

    const group = document.createElement("span");
    group.className = "m365ds-group";
    group.append(btn, menu);
    host.insertAdjacentElement("afterend", group);
    syncButtonShade();
    setTimeout(syncButtonShade, 1500);
  }

  // ---------- bottom dock ----------
  let dock = null;
  const extOrigin = () => { try { return new URL(chrome.runtime.getURL("/")).origin; } catch (e) { return ""; } };
  function dockClamp(h) { return Math.max(160, Math.min(h, window.innerHeight - 90)); }
  function buildDock() {
    const host = document.createElement("div");
    host.id = DOCK_ID;
    const sh = host.attachShadow({ mode: "open" });
    const dockCss = `
      :host { all: initial; }
      .d { position: fixed; left: 8px; right: 8px; bottom: 0; max-height: max(160px, calc(100vh - 90px)); z-index: 2147483001; display: flex; flex-direction: column;
        background: var(--ds-bg1); color: var(--ds-fg1); border: 1px solid var(--ds-stroke2); border-bottom: 0;
        border-radius: 8px 8px 0 0; overflow: hidden; box-shadow: var(--ds-shadow28); font: 12px/16px var(--ds-font); }
      .grip { position: absolute; left: 0; right: 0; top: 0; height: 6px; cursor: ns-resize; touch-action: none; z-index: 1; }
      .grip::after { content: ""; position: absolute; left: 50%; top: 2px; width: 32px; height: 3px; margin-left: -16px;
        border-radius: 2px; background: var(--ds-stroke1); opacity: 0; transition: opacity .1s; }
      .d:hover .grip::after, .grip:focus-visible::after { opacity: 1; }
      .grip:focus-visible { outline: 2px solid var(--ds-brand); outline-offset: -2px; }
      .bar { height: ${DOCK_BAR}px; display: flex; align-items: center; gap: 6px; padding: 0 6px 0 12px; flex: none;
        color: var(--ds-fg1); border-bottom: 1px solid var(--ds-stroke2); }
      .bar svg.logo { width: 16px; height: 16px; fill: var(--ds-brand-fg); }
      .bar b { font-weight: 600; margin-right: auto; letter-spacing: .01em; }
      .bar button { width: 26px; height: 24px; display: inline-flex; align-items: center; justify-content: center;
        border: 0; border-radius: 4px; background: transparent; color: var(--ds-fg2); cursor: pointer; }
      .bar button:hover { background: var(--ds-bg-hover); color: var(--ds-fg1); }
      .bar button:focus-visible { outline: 2px solid var(--ds-fg1); outline-offset: -2px; }
      .bar button svg { width: 14px; height: 14px; fill: currentColor; }
      iframe { border: 0; width: 100%; flex: 1; min-height: 0; background: var(--ds-bg1); color-scheme: normal; }
      .d:not(.painted) iframe { opacity: 0; }
      .ph { position: absolute; left: 0; right: 0; top: ${DOCK_BAR + 1}px; bottom: 0; display: flex; flex-direction: column;
        align-items: center; gap: 10px; padding-top: 48px; color: var(--ds-fg2); pointer-events: none; }
      .d.painted .ph, .d.min .ph { display: none; }
      .ph i { display: block; height: 10px; border-radius: 5px; background: var(--ds-stroke2); opacity: .6; animation: dsph 1.2s ease-in-out infinite alternate; }
      .ph .w1 { width: 320px; } .ph .w2 { width: 260px; } .ph .w3 { width: 290px; }
      @keyframes dsph { to { opacity: .25; } }
      @media (prefers-reduced-motion: reduce) { .ph i { animation: none; } }
      .d.min iframe { position: absolute; left: 0; top: ${DOCK_BAR}px; height: var(--ds-dock-h, 300px); flex: none; visibility: hidden; pointer-events: none; }
      .d.min { height: auto !important; }
      .d.min .bar { border-bottom: 0; }
    `;
    const dockSvg = (d, attrs) => self.DSIcons.svg(20, d, attrs);
    const grip = dom("div", { class: "grip", title: "Drag to resize (or Up/Down arrows)", role: "separator", tabindex: "0",
      "aria-orientation": "horizontal", "aria-label": "Resize the Deep Search panel" });
    const bar = dom("div", { class: "bar" }, [
      dockSvg("M13.73 14.44a6.5 6.5 0 1 1 .7-.7l3.42 3.4a.5.5 0 0 1-.63.77l-.07-.06zm-.71-.71A5.5 5.5 0 0 0 15 9.5a5.5 5.5 0 1 0-1.98 4.23", { class: "logo", "aria-hidden": "true" }),
      dom("b", { text: "Deep Search" }),
      dom("button", { type: "button", "data-a": "toggle", title: "Collapse / expand", "aria-label": "Collapse or expand" }, [dockSvg("M4 7l6 6 6-6z")]),
      dom("button", { type: "button", "data-a": "grow", title: "Taller / shorter", "aria-label": "Make taller" }, [dockSvg("M5 12l5-5 5 5z")]),
      dom("button", { type: "button", "data-a": "popout", title: "Open in a new tab", "aria-label": "Open in a new tab" }, [dockSvg("M11 3h6v6h-2V6.4l-5.3 5.3-1.4-1.4L13.6 5H11zM4 6h5v2H5v7h7v-4h2v6H3V6z")]),
      dom("button", { type: "button", "data-a": "close", title: "Close", "aria-label": "Close" }, [dockSvg("M5.3 4l4.7 4.7L14.7 4 16 5.3 11.3 10l4.7 4.7-1.3 1.3L10 11.3 5.3 16 4 14.7 8.7 10 4 5.3z")])
    ]);
    const frame = dom("iframe", { title: "Deep Search results" });
    const ph = dom("div", { class: "ph", "aria-hidden": "true" }, [
      dom("span", { text: "Loading results\u2026" }),
      dom("i", { class: "w1" }), dom("i", { class: "w2" }), dom("i", { class: "w3" })
    ]);
    const box = dom("div", { class: "d", role: "region", "aria-label": "Deep Search results" }, [grip, bar, ph, frame]);
    sh.append(dom("style", { text: self.DSTheme.css(":host") }), dom("style", { text: dockCss }), box);
    document.documentElement.appendChild(host);
    const disposeTheme = self.DSTheme.apply(host, { system: outlookShade });
    const d = { host, box, frame, jobId: null, height: dockClamp(Math.round(window.innerHeight * 0.5)), min: false, ready: null, disposeTheme };
    box.style.height = d.height + "px";
    const syncGrip = () => {
      grip.setAttribute("aria-valuenow", String(d.height));
      grip.setAttribute("aria-valuemin", String(dockClamp(0)));
      grip.setAttribute("aria-valuemax", String(dockClamp(1e6)));
    };
    try { chrome.storage.local.get("dockHeight", (s) => { if (s && s.dockHeight) { d.height = dockClamp(s.dockHeight); if (!d.min) box.style.height = d.height + "px"; syncGrip(); } }); } catch (e) { /* ignore */ }
    const setMin = (m) => {
      if (m) box.style.setProperty("--ds-dock-h", Math.max(0, d.height - DOCK_BAR) + "px");
      d.min = m; box.classList.toggle("min", m); if (!m) box.style.height = d.height + "px";
    };
    d.setMin = setMin;
    bar.addEventListener("click", (e) => {
      const a = e.target.closest("button") && e.target.closest("button").dataset.a;
      if (a === "toggle") setMin(!d.min);
      else if (a === "grow") {
        setMin(false);
        d.height = dockClamp(d.height > window.innerHeight * 0.6 ? Math.round(window.innerHeight * 0.4) : Math.round(window.innerHeight * 0.85));
        box.style.height = d.height + "px";
        syncGrip();
        try { chrome.storage.local.set({ dockHeight: d.height }); } catch (er) { /* ignore */ }
      }
      else if (a === "popout") { try { chrome.runtime.sendMessage({ type: "popOutReport", jobId: d.jobId }); } catch (er) { /* ignore */ } }
      else if (a === "close") closeDock(true);
    });
    syncGrip();
    grip.addEventListener("keydown", (e) => {
      const step = { ArrowUp: 40, ArrowDown: -40, PageUp: 160, PageDown: -160 }[e.key];
      if (!step) return;
      e.preventDefault();
      setMin(false);
      d.height = dockClamp(d.height + step); box.style.height = d.height + "px"; syncGrip();
      try { chrome.storage.local.set({ dockHeight: d.height }); } catch (er) { /* ignore */ }
    });
    grip.addEventListener("pointerdown", (e) => {
      grip.setPointerCapture(e.pointerId);
      setMin(false);
      const move = (ev) => { d.height = dockClamp(window.innerHeight - ev.clientY); box.style.height = d.height + "px"; syncGrip(); };
      const up = () => {
        grip.removeEventListener("pointermove", move); grip.removeEventListener("pointerup", up); grip.removeEventListener("pointercancel", up);
        try { chrome.storage.local.set({ dockHeight: d.height }); } catch (er) { /* ignore */ }
      };
      grip.addEventListener("pointermove", move); grip.addEventListener("pointerup", up); grip.addEventListener("pointercancel", up);
    });
    return d;
  }
  function closeDock(byUser) {
    if (!dock) return;
    const jobId = dock.jobId;
    clearTimeout(dock.paintTimer);
    clearTimeout(dock.readyTimer);
    if (dock.disposeTheme) dock.disposeTheme();
    dock.host.remove();
    dock = null;
    if (byUser && jobId) { try { chrome.runtime.sendMessage({ type: "dockClosed", jobId }); } catch (e) { /* ignore */ } }
  }
  function openDock(jobId) {
    return new Promise((resolve) => {
      if (!dock || !dock.host.isConnected) dock = buildDock();
      const d = dock;
      d.jobId = jobId;
      d.setMin(false);
      d.box.classList.remove("painted");
      clearTimeout(d.paintTimer);
      clearTimeout(d.readyTimer);
      d.paintTimer = setTimeout(() => { if (dock === d) d.box.classList.add("painted"); }, 4000);
      let settled = false;
      const myReady = (ok) => {
        if (settled) return;
        settled = true;
        if (d.ready === myReady) { clearTimeout(d.readyTimer); d.readyTimer = null; d.ready = null; }
        if (!ok && dock === d) closeDock();
        resolve(ok);
      };
      d.ready = myReady;
      let waitMs = 5000;
      const start = () => {
        if (dock !== d || d.ready !== myReady) return;
        d.readyTimer = setTimeout(() => { dlog("dock.timeout", { jobId, waitMs }); myReady(false); }, waitMs);
        const ot = outlookShade();
        d.frame.src = chrome.runtime.getURL("report.html?job=" + encodeURIComponent(jobId) + "&embed=1" +
          (ot ? "&ot=" + ot : "") + "&po=" + encodeURIComponent(location.origin));
        dlog("dock.open", { jobId });
      };
      try { chrome.storage.local.get("dockTimeoutMs", (s) => { if (s && Number(s.dockTimeoutMs) > 0) waitMs = Number(s.dockTimeoutMs); start(); }); } catch (e) { start(); }
    });
  }
  window.addEventListener("message", (e) => {
    if (!dock || e.origin !== extOrigin() || e.source !== dock.frame.contentWindow || !e.data || e.data.dsDock !== true) return;
    if (e.data.type === "ready") { if (dock.ready) dock.ready(true); }
    else if (e.data.type === "painted") { clearTimeout(dock.paintTimer); dock.box.classList.add("painted"); }
    else if (e.data.type === "collapse") dock.setMin(true);
    else if (e.data.type === "expand") { if (!panel || panel.host.hidden) dock.setMin(false); } // never over the open form
    else if (e.data.type === "close") closeDock(true);
  });

  // ---------- active-search banner, dim layer & temporary favicon ----------
  let savedIcons = null;
  function setActiveFavicon(on) {
    if (on) {
      if (savedIcons !== null) return;
      const existing = Array.from(document.querySelectorAll("link[rel~='icon']"));
      savedIcons = existing.map((el) => ({ el, parent: el.parentNode, next: el.nextSibling }));
      existing.forEach((el) => el.remove());
      const link = document.createElement("link");
      link.rel = "icon";
      link.type = "image/svg+xml";
      link.dataset.m365ds = "1";
      link.href = SEARCH_FAVICON;
      (document.head || document.documentElement).appendChild(link);
    } else {
      document.querySelectorAll("link[data-m365ds='1']").forEach((el) => el.remove());
      if (savedIcons) {
        savedIcons.forEach(({ el, parent, next }) => {
          if (parent && parent.isConnected) parent.insertBefore(el, next && next.isConnected ? next : null);
          else if (document.head) document.head.appendChild(el);
        });
        savedIcons = null;
      }
    }
  }
  let dimStop = null, dimBeat = 0, dimTimer = null;
  const dimKeys = (e) => {
    if (!e.isTrusted || !document.getElementById(DIM_ID)) return;
    if (e.key === "Escape") {
      const panelOpen = panel && !panel.host.hidden;
      if (e.type === "keydown") { if (panelOpen) closePanel(); else if (dimStop) dimStop(); }
      e.preventDefault(); e.stopImmediatePropagation(); return;
    }
    if (panel && !panel.host.hidden && e.composedPath().includes(panel.host)) return;
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key.length === 1 || /^(Enter|Backspace|Delete|Tab| )$/.test(e.key)) { e.preventDefault(); e.stopImmediatePropagation(); }
  };
  function showDim(onStop) {
    dimStop = onStop;
    dimBeat = Date.now();
    if (document.getElementById(DIM_ID)) return;
    const d = document.createElement("div");
    d.id = DIM_ID;
    d.setAttribute("aria-hidden", "true");
    d.title = "Deep Search is searching this tab. Use Stop (or Esc) to cancel.";
    document.documentElement.appendChild(d);
    ["keydown", "keypress", "keyup"].forEach((t) => window.addEventListener(t, dimKeys, true));
    if (!dimTimer) dimTimer = setInterval(() => { if (Date.now() - dimBeat > 90000) hideDim(); }, 5000);
  }
  function dimSoon() {
    closePanel();
    showDim(null);
    dimBeat = Date.now() - 80000;
  }
  function hideDim() {
    const d = document.getElementById(DIM_ID);
    if (d) d.remove();
    ["keydown", "keypress", "keyup"].forEach((t) => window.removeEventListener(t, dimKeys, true));
    if (dimTimer) { clearInterval(dimTimer); dimTimer = null; }
  }
  function showBanner(text, onStop) {
    showDim(onStop);
    let b = document.getElementById(BANNER_ID);
    if (!b) {
      b = document.createElement("div");
      b.id = BANNER_ID;
      b.setAttribute("role", "status");
      b.setAttribute("aria-live", "polite");
      b.replaceChildren(
        self.DSIcons.el("search"),
        dom("span", { class: "m365ds-btext" }),
        dom("button", { type: "button", class: "m365ds-stop", text: "Stop" })
      );
      document.documentElement.appendChild(b);
    }
    b.classList.toggle("m365ds-dark", uiShade() === "dark");
    b.querySelector(".m365ds-btext").textContent = text;
    b.querySelector(".m365ds-stop").onclick = onStop;
  }
  function hideBanner() {
    hideDim();
    const b = document.getElementById(BANNER_ID);
    if (b) b.remove();
  }

  root.DSOutlookUi = {
    init, openPanel, closePanel, togglePanel,
    syncButtonShade, scheduleShadeSync, injectButtons,
    openDock, closeDock, setActiveFavicon, dimSoon, showBanner, hideBanner
  };
})(typeof self !== "undefined" ? self : globalThis);

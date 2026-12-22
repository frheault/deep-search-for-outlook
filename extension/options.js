(function () {
  const $ = (id) => document.getElementById(id);
  const D = DeepSearch.DEFAULTS;
  DSTheme.apply(document.documentElement, { inject: document, selector: ":root" });
  const radio = (name, value) => {
    const el = document.querySelector(`input[name="${name}"][value="${value}"]`) ||
      document.querySelector(`input[name="${name}"]`);
    if (el) el.checked = true;
  };
  const radioValue = (name) => (document.querySelector(`input[name="${name}"]:checked`) || {}).value;

  // "3 years by quarter = 13 searches": how many searches a split makes.
  function showSliceCount() {
    const years = Number($("historyYears").value) || 3;
    const per = DeepSearch.SLICE_UNITS[$("sliceBy").value] || 12;
    $("sliceCount").textContent = "About " + (years * 12 / per + 1) + " searches, one after the other: more years or shorter periods is slower.";
  }
  $("historyYears").addEventListener("change", showSliceCount);
  $("sliceBy").addEventListener("change", showSliceCount);

  chrome.storage.sync.get(null, (stored) => {
    const s = Object.assign({}, D, stored);
    radio("theme", s.theme || "system");
    $("maxResults").value = String(s.maxResults);
    $("historyYears").value = String(s.historyYears || 3);
    $("sliceBy").value = DeepSearch.SLICE_UNITS[s.sliceBy] ? s.sliceBy : "year";
    showSliceCount();
    $("outlookHost").value = s.outlookHost;
    $("readUnclear").checked = s.readUnclear !== false;
    $("wordForms").checked = !!s.wordForms;
    $("stemming").checked = !!s.stemming;
    $("includeSynonyms").checked = !!s.includeSynonyms;
    $("synonyms").value = s.synonyms;
    $("typos").value = String(s.typos);
    if (!$("typos").value) $("typos").value = "8";
    $("relax").checked = !!s.relax;
    $("cache").checked = s.cache !== false;
    $("cacheDays").value = String(s.cacheDays || 30);
  });

  function showStats() {
    chrome.runtime.sendMessage({ type: "cacheStats" }, (st) => {
      if (!st) return;
      $("cacheStats").textContent = st.searches + " pass hashes, " +
        (st.history || 0) + " encrypted past searches (" + Math.round(st.bytes / 1024) + " KB on disk); " +
        st.rowsInMemory + " emails in memory";
    });
  }
  showStats();
  $("cacheClear").addEventListener("click", () => {
    chrome.runtime.sendMessage({ type: "cacheClear" }, (res) => {
      if (chrome.runtime.lastError || !res || !res.ok) {
        $("status").style.color = "var(--ds-danger)";
        $("status").textContent = "Could not forget searches.";
        return;
      }
      showStats();
      $("status").style.color = "";
      $("status").textContent = "Forgotten (saved searches and settings kept)";
    });
  });

  // Theme applies at once, so you can see it before saving.
  document.querySelectorAll('input[name="theme"]').forEach((r) =>
    r.addEventListener("change", () => chrome.storage.sync.set({ theme: radioValue("theme") }, () => { void chrome.runtime.lastError; })));

  $("save").addEventListener("click", () => {
    chrome.storage.sync.set({
      theme: radioValue("theme") || "system",
      maxResults: Number($("maxResults").value),
      historyYears: Number($("historyYears").value),
      sliceBy: DeepSearch.SLICE_UNITS[$("sliceBy").value] ? $("sliceBy").value : "year",
      outlookHost: DeepSearch.sanitizeOutlookHost($("outlookHost").value),
      readUnclear: $("readUnclear").checked,
      wordForms: $("wordForms").checked,
      stemming: $("stemming").checked,
      includeSynonyms: $("includeSynonyms").checked,
      synonyms: $("synonyms").value,
      typos: Number($("typos").value),
      relax: $("relax").checked,
      cache: $("cache").checked,
      cacheDays: Number($("cacheDays").value)
    }, () => {
      // The browser refuses an item over its sync limit (8 KB: a long synonym list): say so, don't say "Saved".
      const err = chrome.runtime.lastError;
      if (err) {
        $("status").style.color = "var(--ds-danger)";
        $("status").textContent = /quota/i.test(err.message || "")
          ? "Not saved: the settings are too large for browser sync (shorten your synonym list)."
          : "Not saved: " + (err.message || "the browser refused the settings.");
        return;
      }
      $("status").style.color = "";
      $("status").textContent = "Saved";
      setTimeout(() => ($("status").textContent = ""), 1800);
    });
  });
})();

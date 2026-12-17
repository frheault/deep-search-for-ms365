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
    const t = Object.assign({}, D.targets, stored.targets || {});
    radio("theme", s.theme || "system");
    radio("resultsLayout", s.resultsLayout === "table" ? "table" : "cards");
    $("groupBy").value = ["band", "year", "folder", "none"].includes(s.groupBy) ? s.groupBy : "band";
    radio("loadingMessages", s.loadingMessages || "tips");
    $("reportMode").value = s.reportMode || (s.reportInWindow === false ? "tab" : "dock");
    $("panelWidth").value = String(s.panelWidth || 540);
    if (!$("panelWidth").value) $("panelWidth").value = "540";
    $("dimOutlook").checked = s.dimOutlook !== false;
    $("checkAttachments").checked = s.checkAttachments === true; // off unless turned on
    $("serverFilters").checked = !!s.serverFilters;
    $("maxResults").value = String(s.maxResults);
    $("historyYears").value = String(s.historyYears || 3);
    $("sliceBy").value = DeepSearch.SLICE_UNITS[s.sliceBy] ? s.sliceBy : "year";
    showSliceCount();
    $("t_m365").checked = !!t.m365;
    $("t_sharepoint").checked = !!t.sharepoint;
    $("sharepointHost").value = s.sharepointHost || "";
    $("outlookHost").value = s.outlookHost;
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
      $("cacheStats").textContent = st.searches + " pass hashes, " + st.parts + " part hashes, " +
        (st.history || 0) + " encrypted past searches (" + Math.round(st.bytes / 1024) + " KB on disk); " +
        st.rowsInMemory + " emails in memory";
    });
  }
  showStats();
  $("cacheClear").addEventListener("click", () => {
    chrome.runtime.sendMessage({ type: "cacheClear" }, () => { showStats(); $("status").textContent = "Forgotten (saved searches and settings kept)"; });
  });

  // Theme, layout, and card grouping apply at once, so you can see them before saving.
  document.querySelectorAll('input[name="theme"]').forEach((r) =>
    r.addEventListener("change", () => chrome.storage.sync.set({ theme: radioValue("theme") })));
  document.querySelectorAll('input[name="resultsLayout"]').forEach((r) =>
    r.addEventListener("change", () => chrome.storage.sync.set({ resultsLayout: radioValue("resultsLayout") || "cards" })));
  $("groupBy").addEventListener("change", () =>
    chrome.storage.sync.set({ groupBy: $("groupBy").value || "band" }));

  $("save").addEventListener("click", () => {
    const rawSp = $("sharepointHost").value.trim();
    const spHost = rawSp ? DeepSearch.sanitizeSharepointHost(rawSp) : "";
    if ($("t_sharepoint").checked && !spHost) {
      $("status").style.color = "var(--ds-danger)";
      $("status").textContent = rawSp
        ? "Enter a valid SharePoint host (for example, contoso.sharepoint.com)."
        : "Add your SharePoint address, or turn off SharePoint.";
      return;
    }
    chrome.storage.sync.set({
      theme: radioValue("theme") || "system",
      resultsLayout: radioValue("resultsLayout") || "cards",
      groupBy: $("groupBy").value || "band",
      loadingMessages: radioValue("loadingMessages") || "tips",
      targets: { outlook: true, m365: $("t_m365").checked, sharepoint: $("t_sharepoint").checked },
      sharepointHost: spHost,
      reportMode: $("reportMode").value,
      reportInWindow: $("reportMode").value !== "tab",
      panelWidth: Number($("panelWidth").value),
      dimOutlook: $("dimOutlook").checked,
      checkAttachments: $("checkAttachments").checked,
      serverFilters: $("serverFilters").checked,
      maxResults: Number($("maxResults").value),
      historyYears: Number($("historyYears").value),
      sliceBy: DeepSearch.SLICE_UNITS[$("sliceBy").value] ? $("sliceBy").value : "year",
      outlookHost: DeepSearch.sanitizeOutlookHost($("outlookHost").value),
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

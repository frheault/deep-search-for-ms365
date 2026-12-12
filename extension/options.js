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

  chrome.storage.sync.get(null, (stored) => {
    const s = Object.assign({}, D, stored);
    const t = Object.assign({}, D.targets, stored.targets || {});
    radio("theme", s.theme || "system");
    radio("loadingMessages", s.loadingMessages || "tips");
    $("reportMode").value = s.reportMode || (s.reportInWindow === false ? "tab" : "dock");
    $("panelWidth").value = String(s.panelWidth || 540);
    if (!$("panelWidth").value) $("panelWidth").value = "540";
    $("maxResults").value = String(s.maxResults);
    $("historyYears").value = String(s.historyYears || 3);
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
    chrome.runtime.sendMessage({ type: "cacheClear" }, () => { showStats(); $("status").textContent = "Remembered searches forgotten"; });
  });

  // Theme applies at once, so you can see it before saving.
  document.querySelectorAll('input[name="theme"]').forEach((r) =>
    r.addEventListener("change", () => chrome.storage.sync.set({ theme: radioValue("theme") })));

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
      loadingMessages: radioValue("loadingMessages") || "tips",
      targets: { outlook: true, m365: $("t_m365").checked, sharepoint: $("t_sharepoint").checked },
      sharepointHost: spHost,
      reportMode: $("reportMode").value,
      reportInWindow: $("reportMode").value !== "tab",
      panelWidth: Number($("panelWidth").value),
      maxResults: Number($("maxResults").value),
      historyYears: Number($("historyYears").value),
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
      $("status").style.color = "";
      $("status").textContent = "Saved";
      setTimeout(() => ($("status").textContent = ""), 1800);
    });
  });
})();

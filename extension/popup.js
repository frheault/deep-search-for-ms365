(function () {
  const $ = (id) => document.getElementById(id);
  let settings = DeepSearch.DEFAULTS;
  DSTheme.apply(document.documentElement, { inject: document, selector: ":root" });

  $("opts").innerHTML = DSIcons.settings;
  $("go").innerHTML = DSIcons.search + "<span>Search</span>";
  $("helpSlot").appendChild(DeepSearchForm.helpButton());

  const OUTLOOK_RE = /^https:\/\/outlook\.(office|office365|cloud|live)\.(com|microsoft)\//;
  const OFFICE_RE = /^https:\/\/([^/]+\.)?(outlook\.(office|office365|cloud|live)\.(com|microsoft)|m365\.cloud\.microsoft|office\.com|microsoft365\.com|sharepoint\.com)\//;

  function renderWhere() {
    const { targets } = DeepSearch.buildTargets("x", settings);
    const extra = targets.filter((t) => t.id !== "outlook");
    $("where").textContent = extra.length ? "Also opens " + extra.map((t) => t.label).join(" and ") + "." : "";
  }
  function render() {
    const raw = $("q").value.trim();
    const { query } = DeepSearch.buildTargets(raw, settings);
    $("preview").textContent = raw ? query.kql : "-";
    $("explain").textContent = raw ? DeepSearch.explainText(query.explain) : "";
  }

  // ---------- which mailbox (Outlook tab) to search ----------
  let activeTab = null;
  function mailboxName(tab) {
    // Outlook tab titles look like "Mail - Jane Doe - Outlook"; shared mailboxes have their address in the URL.
    const m = (tab.url || "").match(/\/mail\/([^/@]+@[^/]+)\//);
    if (m) return decodeURIComponent(m[1]) + " (shared)";
    return (tab.title || "Outlook").replace(/\s*[-–]\s*Outlook\s*$/i, "").replace(/^Mail\s*[-–]\s*/i, "") || "Outlook";
  }
  function sourceTabId() {
    const sel = $("mailbox");
    if (!$("mailboxRow").hidden && sel.value) return Number(sel.value);
    return activeTab && activeTab.id;
  }

  const hasMinChars = DeepSearch.hasMinChars;
  function run(raw, opts) {
    if (!hasMinChars(raw)) {
      // Whichever tab is showing: the Saved tab has its own line, as the Quick one is hidden there.
      const w = !$("f").hidden ? $("qWarn") : !$("saved").hidden ? $("savedWarn") : null;
      if (w) w.hidden = false;
      return;
    }
    chrome.runtime.sendMessage({
      type: "startJob",
      query: raw,
      history: !!(opts && opts.history),
      folder: (opts && opts.folder) || "all",
      fuzzy: !(opts && opts.fuzzy === false),
      form: (opts && opts.form) || null,
      sourceTabId: sourceTabId()
    }, () => window.close());
  }

  const adv = DeepSearchForm.mount($("adv"), { onSubmit: run, title: false });

  const TABS = { adv: "adv", quick: "f", saved: "saved" };
  function showTab(which, remember) {
    Object.entries(TABS).forEach(([name, panel]) => {
      $("tab-" + name).setAttribute("aria-selected", String(name === which));
      $(panel).hidden = name !== which;
    });
    $("savedWarn").hidden = true;
    if (remember) chrome.storage.local.set({ lastTab: which });
    if (which === "adv") adv.focus(); else if (which === "quick") $("q").focus();
    if (which === "saved") renderLists();
  }

  // ---------- saved and recent searches ----------
  function esc(s) { return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
  function ago(ms) {
    const m = Math.round((Date.now() - ms) / 60000);
    if (m < 1) return "just now";
    if (m < 60) return m + " min ago";
    const h = Math.round(m / 60);
    if (h < 24) return h + " h ago";
    return Math.round(h / 24) + " d ago";
  }
  let cachedHistory = [];
  function renderQuickRecent() {
    if (!cachedHistory.length) { $("qRecentWrap").hidden = true; return; }
    const toks = $("q").value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const matches = cachedHistory.filter((e) => {
      const hay = String(e.q || "").toLowerCase();
      return toks.every((t) => hay.includes(t));
    }).slice(0, 5);
    if (!matches.length) { $("qRecentWrap").hidden = true; return; }
    $("qRecentTitle").textContent = toks.length ? "Matching past searches" : "Recent searches";
    $("qRecentList").innerHTML = matches.map((e) =>
      '<li><button type="button" class="q-run" data-q="' + esc(e.q) + '" data-h="' + (e.history ? 1 : 0) + '" data-f="' + esc(e.folder || "all") + '">' +
      DSIcons.search + '<span class="q-text">' + esc(e.q) + "</span>" +
      (e.lastUsed || e.at ? '<span class="q-when">' + ago(e.lastUsed || e.at) + "</span>" : "") + "</button></li>"
    ).join("");
    $("qRecentWrap").hidden = false;
  }

  let savedEntries = [], recentEntries = [];
  function item(entry, kind, idx) {
    const star = kind === "saved" ? DSIcons.starFilled : DSIcons.star;
    const when = entry.lastUsed || entry.at;
    return '<li><button type="button" class="q-run" data-kind="' + kind + '" data-idx="' + idx + '" title="Run this search">' +
      DSIcons.search + '<span class="q-text">' + esc(entry.q) + "</span>" +
      (entry.history ? '<span class="q-tag">by date</span>' : "") +
      (when ? '<span class="q-when">' + ago(when) + "</span>" : "") + "</button>" +
      '<button type="button" class="icon-btn q-act" data-act="' + (kind === "saved" ? "unsave" : "save") + '" data-kind="' + kind + '" data-idx="' + idx +
      '" title="' + (kind === "saved" ? "Remove from saved" : "Save this search") + '" aria-label="' +
      (kind === "saved" ? "Remove from saved" : "Save this search") + '">' + star + "</button></li>";
  }
  function renderLists() {
    chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      const saved = res.saved || [];
      const history = res.history || [];
      cachedHistory = history;
      savedEntries = saved;
      renderQuickRecent();
      $("savedList").innerHTML = saved.map((e, i) => item(e, "saved", i)).join("");
      $("savedEmpty").hidden = saved.length > 0;
      const savedSet = new Set(saved.map((e) => e.q));
      const rec = history.filter((e) => !savedSet.has(e.q));
      recentEntries = rec;
      $("recentList").innerHTML = rec.map((e, i) => item(e, "recent", i)).join("");
      $("recentEmpty").hidden = rec.length > 0;
    });
  }
  $("qRecentList").addEventListener("click", (e) => {
    const runBtn = e.target.closest(".q-run");
    if (!runBtn) return;
    $("q").value = runBtn.dataset.q;
    $("qHistory").checked = runBtn.dataset.h === "1";
    $("qFolder").value = runBtn.dataset.f || "all";
    render();
    $("q").focus();
  });
  $("saved").addEventListener("click", (e) => {
    const pick = (el) => (el.dataset.kind === "saved" ? savedEntries : recentEntries)[Number(el.dataset.idx)];
    const runBtn = e.target.closest(".q-run");
    if (runBtn) {
      const entry = pick(runBtn);
      if (!entry) return;
      return run(entry.q, { history: !!entry.history, fuzzy: entry.fuzzy !== false, folder: entry.folder || "all", form: entry.form || null });
    }
    const act = e.target.closest(".q-act");
    if (!act) return;
    const entry = pick(act);
    if (!entry) return;
    chrome.runtime.sendMessage({
      type: "toggleSaved",
      entry: { q: entry.q, form: entry.form || null, history: !!entry.history, fuzzy: entry.fuzzy !== false, folder: entry.folder || "all" }
    }, renderLists);
  });

  // ---------- start ----------
  chrome.storage.sync.get(null, (stored) => {
    settings = Object.assign({}, DeepSearch.DEFAULTS, stored, {
      targets: Object.assign({}, DeepSearch.DEFAULTS.targets, stored.targets || {})
    });
    renderWhere();
    renderLists();
    chrome.storage.local.get(["lastTab"], (r) => {
      render();
      chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
        activeTab = tabs && tabs[0];
        const onOffice = activeTab && OFFICE_RE.test(activeTab.url || "");
        // On an Office 365 tab, always open on the advanced form.
        showTab(onOffice ? "adv" : (r.lastTab || "adv"), false);
        chrome.tabs.query({
          url: [
            "https://outlook.office.com/*",
            "https://outlook.office365.com/*",
            "https://outlook.cloud.microsoft/*",
            "https://outlook.live.com/*"
          ]
        }, (outlookTabs) => {
          outlookTabs = (outlookTabs || []).filter((t) => OUTLOOK_RE.test(t.url || ""));
          if (outlookTabs.length > 1) {
            $("mailbox").innerHTML = outlookTabs.map((t) => '<option value="' + Number(t.id) + '"' +
              (activeTab && t.id === activeTab.id ? " selected" : "") + ">" + esc(mailboxName(t)) + "</option>").join("");
            $("mailboxRow").hidden = false;
          }
        });
      });
    });
  });

  $("tab-quick").addEventListener("click", () => showTab("quick", true));
  $("tab-adv").addEventListener("click", () => showTab("adv", true));
  $("tab-saved").addEventListener("click", () => showTab("saved", true));
  // Arrow keys move between tabs, as in Office tab lists.
  document.querySelector(".tabs").addEventListener("keydown", (e) => {
    if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
    const order = ["adv", "quick", "saved"];
    const cur = order.findIndex((n) => $("tab-" + n).getAttribute("aria-selected") === "true");
    const next = order[(cur + (e.key === "ArrowRight" ? 1 : 2)) % 3];
    showTab(next, true);
    $("tab-" + next).focus();
  });
  $("q").addEventListener("input", () => { if ($("qWarn")) $("qWarn").hidden = true; render(); renderQuickRecent(); });
  $("f").addEventListener("submit", (e) => {
    e.preventDefault();
    const raw = $("q").value.trim();
    if (!hasMinChars(raw)) { $("qWarn").hidden = false; $("q").focus(); return; }
    run(raw, { history: $("qHistory").checked, folder: $("qFolder").value || "all" });
  });
  $("opts").addEventListener("click", () => chrome.runtime.openOptionsPage());
})();

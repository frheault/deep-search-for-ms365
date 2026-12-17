(function () {
  const $ = (id) => document.getElementById(id);
  let settings = DeepSearch.DEFAULTS;
  DSTheme.apply(document.documentElement, { inject: document, selector: ":root" });

  function el(tag, attrs, kids) {
    const e = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => {
      if (k === "text") e.textContent = v; else if (v != null && v !== false) e.setAttribute(k, String(v));
    });
    (kids || []).forEach((k) => {
      if (k == null || k === false) return;
      e.appendChild(typeof k === "string" || typeof k === "number" ? document.createTextNode(String(k)) : k);
    });
    return e;
  }

  $("opts").replaceChildren(DSIcons.el("settings"));
  $("go").replaceChildren(DSIcons.el("search"), el("span", { text: "Search" }));
  $("helpSlot").appendChild(DeepSearchForm.helpButton());

  const OUTLOOK_RE = /^https:\/\/outlook\.(office\.com|office365\.com|cloud\.microsoft|live\.com)\//; // = manifest.json hosts
  const OFFICE_RE = /^https:\/\/([^/]+\.)?(outlook\.(office\.com|office365\.com|cloud\.microsoft|live\.com)|m365\.cloud\.microsoft|office\.com|microsoft365\.com|sharepoint\.com)\//;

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
  function ago(ms) {
    const m = Math.round((Date.now() - ms) / 60000);
    if (m < 1) return "just now";
    if (m < 60) return m + " min ago";
    const h = Math.round(m / 60);
    if (h < 24) return h + " h ago";
    return Math.round(h / 24) + " d ago";
  }
  let cachedHistory = [];
  // The same words searched again with other filters is one line (the latest run), tagged with
  // the filters it used, as in the search window on the Outlook page.
  // A "by date" run and a plain run of the same words are two searches: keep both.
  const sameSearch = (a, b) => a.q === b.q && (a.folder || "all") === (b.folder || "all") && !!a.history === !!b.history;
  const dedupe = (list) => list.filter((e, i, all) => all.findIndex((o) => sameSearch(o, e)) === i);
  function filterTags(e) {
    const f = e.form || {};
    return [["attachments", "attachment"], ["unread", "unread"], ["flagged", "flagged"], ["important", "important"]]
      .filter(([k]) => f[k]).map(([, t]) => t).concat(f.inAttach === false ? ["not in attachments"] : []);
  }
  function renderQuickRecent() {
    if (!cachedHistory.length) { $("qRecentWrap").hidden = true; return; }
    const toks = $("q").value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const matches = dedupe(cachedHistory.filter((e) => {
      const hay = String(e.q || "").toLowerCase();
      return toks.every((t) => hay.includes(t));
    })).slice(0, 5);
    quickMatches = matches;
    if (!matches.length) { $("qRecentWrap").hidden = true; return; }
    $("qRecentTitle").textContent = toks.length ? "Matching past searches" : "Recent searches";
    $("qRecentList").replaceChildren(...matches.map((e, i) => {
      const when = e.lastUsed || e.at;
      const btn = el("button", { type: "button", class: "q-run", "data-q": e.q, "data-h": e.history ? 1 : 0, "data-f": e.folder || "all", "data-i": i }, [
        DSIcons.el("search"),
        el("span", { class: "q-text", text: e.q }),
        e.history ? el("span", { class: "q-tag", text: "by date" }) : null,
        ...filterTags(e).map((t) => el("span", { class: "q-tag", text: t })),
        when ? el("span", { class: "q-when", text: ago(when) }) : null
      ]);
      return el("li", null, [btn]);
    }));
    $("qRecentWrap").hidden = false;
  }

  let savedEntries = [], recentEntries = [], quickMatches = [], pickedForm = null;
  function item(entry, kind, idx) {
    const isSaved = kind === "saved";
    const when = entry.lastUsed || entry.at;
    const actLabel = isSaved ? "Remove from saved" : "Save this search";
    const runBtn = el("button", { type: "button", class: "q-run", "data-kind": kind, "data-idx": idx, title: "Run this search" }, [
      DSIcons.el("search"),
      el("span", { class: "q-text", text: entry.q }),
      entry.history ? el("span", { class: "q-tag", text: "by date" }) : null,
      ...filterTags(entry).map((t) => el("span", { class: "q-tag", text: t })),
      when ? el("span", { class: "q-when", text: ago(when) }) : null
    ]);
    const actBtn = el("button", {
      type: "button", class: "icon-btn q-act",
      "data-act": isSaved ? "unsave" : "save", "data-kind": kind, "data-idx": idx,
      title: actLabel, "aria-label": actLabel
    }, [DSIcons.el(isSaved ? "starFilled" : "star")]);
    return el("li", null, [runBtn, actBtn]);
  }
  function renderLists() {
    chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      const saved = res.saved || [];
      const history = res.history || [];
      cachedHistory = history;
      savedEntries = saved;
      renderQuickRecent();
      $("savedList").replaceChildren(...saved.map((e, i) => item(e, "saved", i)));
      $("savedEmpty").hidden = saved.length > 0;
      const savedSet = new Set(saved.map((e) => e.q));
      const rec = dedupe(history.filter((e) => !savedSet.has(e.q)));
      recentEntries = rec;
      $("recentList").replaceChildren(...rec.map((e, i) => item(e, "recent", i)));
      $("recentEmpty").hidden = rec.length > 0;
    });
  }
  $("qRecentList").addEventListener("click", (e) => {
    const runBtn = e.target.closest(".q-run");
    if (!runBtn) return;
    $("q").value = runBtn.dataset.q;
    // Its filters (shown as tags) go with it, as long as the text isn't changed.
    const entry = quickMatches[Number(runBtn.dataset.i)];
    pickedForm = entry && entry.form ? { q: entry.q, form: entry.form } : null;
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
            $("mailbox").replaceChildren(...outlookTabs.map((t) => {
              const opt = document.createElement("option");
              opt.value = String(Number(t.id));
              opt.selected = !!(activeTab && t.id === activeTab.id);
              opt.textContent = mailboxName(t);
              return opt;
            }));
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
    run(raw, { history: $("qHistory").checked, folder: $("qFolder").value || "all",
      form: pickedForm && pickedForm.q === raw ? pickedForm.form : null });
  });
  $("opts").addEventListener("click", () => chrome.runtime.openOptionsPage());
})();

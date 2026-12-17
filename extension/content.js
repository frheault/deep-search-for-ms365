// Outlook on the web: "Deep search" button, a ▾ panel with the advanced form,
// and result collection for the docked or standalone results page.
(function () {
  "use strict";
  const dlog = (ev, data) => { try { if (self.DSLog) self.DSLog.log("content", ev, data); } catch (e) { /* never break the page for a log */ } };
  const ymdLocal = (ms) => { const d = new Date(ms); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  const BTN_ID = "m365-deep-search-btn";
  const MENU_ID = "m365-deep-search-menu";
  const HOST_ID = "m365-deep-search-panel";
  // This page load: switching accounts reloads Outlook, so a name remembered for an older load of the
  // tab is never taken for the account shown now.
  const PAGE_ID = Math.random().toString(36).slice(2) + Date.now().toString(36);
  const BANNER_ID = "m365-deep-search-banner";
  const SEARCH_FAVICON = "data:image/svg+xml," + encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">' +
    '<rect width="32" height="32" rx="6" fill="#0f6cbd"/>' +
    '<circle cx="14" cy="14" r="6.5" fill="none" stroke="#fff" stroke-width="2.8"/>' +
    '<line x1="19" y1="19" x2="25.5" y2="25.5" stroke="#fff" stroke-width="2.8" stroke-linecap="round"/>' +
    '</svg>'
  );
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

  // ---------- helpers ----------
  function findSearchInput() {
    for (const sel of SELECTORS) {
      const el = document.querySelector(sel);
      if (el && el.offsetParent !== null && !el.closest("#" + HOST_ID)) return el;
    }
    return null;
  }
  function getSettings() {
    return new Promise((resolve) => {
      try {
        chrome.storage.sync.get(null, (stored) => {
          const D = self.DeepSearch.DEFAULTS;
          resolve(Object.assign({}, D, stored || {}, {
            targets: Object.assign({}, D.targets, (stored || {}).targets || {})
          }));
        });
      } catch (e) {
        resolve(self.DeepSearch.DEFAULTS);
      }
    });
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
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  async function waitFor(fn, timeout) {
    const end = Date.now() + timeout;
    while (Date.now() < end) { const v = fn(); if (v) return v; await sleep(250); }
    return null;
  }

  // ---------- knowing when Outlook has answered a search ----------
  // Outlook's search request (/searchservice/api/v2/query, or /search/api/vN/query on other hosts) is
  // made by the page itself, so the page's resource timeline shows when it started and finished.
  // That says "Outlook has answered" directly, instead of waiting a fixed 3.5 s for a list that will
  // not change. Only the start and end times of that address are kept, never what it returned.
  // Without a timeline (or a different address) nothing is seen and the fixed waits apply as before.
  const SEARCH_REQ_RE = /\/search(?:service)?\/api\/v\d+\/query(?:[?#/]|$)/i;
  const searchReqs = []; // { start, end } in ms since 1970, oldest first
  let lastSubmitAt = 0;  // when runInOutlook last pressed Search
  let searchReqTotal = 0; // search requests seen so far (one more while scrolling = Outlook loaded a page)
  // Outlook loading its search code (owa.*.js chunks, search/api/v2/init) or sending a search: what follows
  // a click on Search when Outlook took it. Other page traffic (telemetry, avatars) does not count.
  const SEARCH_LOAD_RE = /\/owa[.\-][^/?#]*\.js(?:[?#]|$)|\/search(?:service)?\/api\/v\d+\/(?:init|query)(?:[?#/]|$)/i;
  let lastLoadStartAt = 0; // when the page last started one of those (only the time is kept)
  (function watchSearchRequests() {
    try {
      new PerformanceObserver((list) => {
        // Entry times are on the page's monotonic clock; submits use Date.now(). Convert now, so the two
        // agree even after the computer slept or its clock was adjusted.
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
  // When the last search request sent since `since` finished (0: none seen yet).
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
    // The search box's own button: look in the nearest enclosing containers first, so a "Search"
    // button elsewhere on the page is not picked while a closer one exists. (On a freshly loaded
    // Outlook the box may not sit inside a role=search / form, so don't require one.)
    let scope = input.parentElement;
    for (let up = 0; scope && up < 8; up++, scope = scope.parentElement) {
      for (const sel of sels) {
        const b = scope.querySelector(sel);
        if (b && b.offsetParent !== null && !b.closest("#" + HOST_ID) && b.id !== BTN_ID && b.id !== MENU_ID) return b;
      }
    }
    return null;
  }
  // Track KQL strings that Deep Search itself typed into Outlook's search box (passes, restoreList,
  // openRow) so clicking the "Deep search" button afterwards opens the form instead of re-searching
  // our own compiled KQL expression.
  const injectedKqls = new Set();
  async function runInOutlook(kql) {
    const input = await waitFor(findSearchInput, 15000);
    if (!input) return false;
    injectedKqls.add(String(kql || "").trim());
    if (injectedKqls.size > 50) injectedKqls.delete(injectedKqls.values().next().value);
    input.focus();
    input.click();
    await sleep(150);
    setInputValue(input, kql);
    await sleep(150);
    dlog("runInOutlook", { kql, path: location.pathname });
    const pathBefore = location.pathname + location.search;
    const rowsBefore = findRows().map(rowKey).join("|");
    const noResultsBefore = noResultsShown(); // a "no results" left by the last search proves nothing
    // Prefer clicking Outlook's Search button once when already present, avoiding a double-submit
    // (Enter followed 500 ms later by a button click that cancels the in-flight request).
    let submitBtn = findSearchSubmit(input);
    let clickedButton = false, moved = false;
    // Outlook answering the search request is also proof (the same list may come back unchanged).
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
      // Up to 1.5 s for a sign that Outlook took the click (it usually shows at once; a search request
      // is only seen once answered, which can take ~1 s), then press Enter only if there is none.
      // The first search of a session is the exception: Outlook first
      // loads its search code and only then sends the search, 2-4 s later, with nothing to see
      // meanwhile. It fetches that code at once, though, so such a fetch after the click means "wait":
      // pressing Enter then would send the same search twice.
      const clickAt = lastSubmitAt; // set before the click: the page may start loading inside click()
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
        lastSubmitAt = Date.now(); // a new submit: answers before it are not its answers
        pressEnter(input);
      }
    } else {
      pressEnter(input);
      // Submit once: click the button only if Enter visibly did nothing.
      await sleep(500);
      // Focusing the search box often hides the message list behind suggestions, so "no rows" is not
      // proof the search ran. Only a search page, a different non-empty list, a "no results" notice, or
      // Outlook answering the search request counts.
      moved = didMove();
      submitBtn = moved ? null : findSearchSubmit(input);
      // A freshly opened Outlook tab (open in tab/window) shows the search button a moment after the
      // box is used, and the synthetic Enter rarely submits: wait for the button instead of giving up.
      for (let i = 0; !moved && !submitBtn && i < 10; i++) {
        await sleep(300);
        moved = didMove();
        if (!moved) submitBtn = findSearchSubmit(input);
      }
      if (submitBtn) { lastSubmitAt = Date.now(); submitBtn.click(); clickedButton = true; }
      else if (!moved) {
        // Last resort: submit the form around the box, and press Enter again.
        lastSubmitAt = Date.now();
        try { input.form && input.form.requestSubmit && input.form.requestSubmit(); } catch (e) { /* ignore */ }
        input.focus();
        pressEnter(input);
      }
    }
    dlog("submitted", { enterWorked: moved && !clickedButton, clickedButton, buttonFound: !!submitBtn, path: location.pathname });
    return true;
  }
  // Deep search = open the report tab; this Outlook tab collects the results.
  async function deepSearch(raw, opts) {
    raw = String(raw || "").trim();
    if (!raw || !DeepSearch.hasMinChars(raw)) return false;
    try {
      chrome.runtime.sendMessage({
        type: "startJob",
        query: raw,
        history: !!(opts && opts.history),
        folder: (opts && opts.folder) || "all",
        fuzzy: !(opts && opts.fuzzy === false),
        form: (opts && opts.form) || null
      });
      dimSoon();
    } catch (e) { /* reloaded */ }
    return true;
  }
  function looksLikeCompiledKql(raw) {
    // Compiled KQL left in Outlook's search bar (even across a tab/extension reload) has nested
    // groups or long boolean chains like `(... AND ... OR ...)`. Never re-compile it as a raw query.
    return /\(\(/.test(raw) || (raw.length > 80 && /\bAND\b/.test(raw) && /\bOR\b/.test(raw) && /[()]/.test(raw));
  }
  async function deepSearchFromBox() {
    const input = findSearchInput();
    const raw = input ? input.value.trim() : "";
    if (!raw || !DeepSearch.hasMinChars(raw) || injectedKqls.has(raw) || looksLikeCompiledKql(raw)) { openPanel(); return; }
    deepSearch(raw);
  }

  function findRows() {
    for (const sel of ROW_SELECTORS) {
      const rows = Array.from(document.querySelectorAll(sel)).filter((r) => !r.closest("#" + HOST_ID));
      if (rows.length) return rows;
    }
    return [];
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

  function dom(tag, attrs, kids) {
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
      onSubmit: (q, o) => { closePanel(); deepSearch(q, o); }, title: false
    });
    closeBtn.addEventListener("click", closePanel);
    gearBtn.addEventListener("click", () => {
      try { chrome.runtime.sendMessage({ type: "openOptions" }); } catch (e) { /* extension reloaded */ }
    });
    box.addEventListener("keydown", (e) => { if (e.key === "Escape") closePanel(); e.stopPropagation(); });
    return { host, box, focus: () => form.focus(), reloadHistory: () => form.reloadHistory && form.reloadHistory() };
  }

  // Width of the window under Outlook's search bar: an option (Settings > Appearance).
  let panelWidth = 540;
  function loadPanelWidth() {
    try {
      chrome.storage.sync.get("panelWidth", (s) => {
        const v = Number(s && s.panelWidth);
        if (v >= 360 && v <= 900) panelWidth = v;
      });
    } catch (e) { /* extension reloaded */ }
  }
  loadPanelWidth();
  function openPanel() {
    loadPanelWidth(); // picks up a changed option for the next time the window opens
    if (!panel) panel = buildPanel();
    if (themeSetting === "system") panel.host.setAttribute("data-theme", outlookShade() || "system");
    if (dock && dock.setMin) dock.setMin(true); // the results panel must not cover the form
    const anchor = document.getElementById(MENU_ID) || document.getElementById(BTN_ID);
    const r = anchor ? anchor.getBoundingClientRect() : { left: 20, bottom: 60, right: 400 };
    panel.host.hidden = false;
    panel.host.style.display = "";
    const w = Math.min(panelWidth, window.innerWidth - 16);
    panel.box.style.width = w + "px";
    panel.box.style.top = Math.round(r.bottom + 6) + "px";
    panel.box.style.maxHeight = Math.max(240, window.innerHeight - r.bottom - 18) + "px";
    panel.box.style.left = Math.round(Math.max(8, Math.min(r.right - w, window.innerWidth - w - 8))) + "px";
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

  // ---------- buttons ----------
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
    btn.addEventListener("mousedown", (e) => e.preventDefault()); // keep the box's text
    btn.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); deepSearchFromBox(); });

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


  // ---------- collecting results for the report ----------
  const MONTHS = "jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?|janv(ier)?|f\u00e9vr?(ier)?|mars|avr(il)?|mai|juin|juill?(et)?|ao\u00fbt|sept(embre)?|octobre|nov(embre)?|d\u00e9c(embre)?";
  const DATE_RE = new RegExp(String.raw`^(\d{1,2}\s*[:h]\s*\d{2}(\s?[AaPp]\.?[Mm]\.?)?|(mon|tue|wed|thu|fri|sat|sun|lun|mar|mer|jeu|ven|sam|dim)[a-z.]*,?(\s+(?:\d{1,2}(?:er)?\s+(?:${MONTHS})\.?|(?:${MONTHS})\.?\s+\d{1,2}|\d{1,2}[:/.-]\d{1,2}([:/.-]\d{2,4})?))?(\s+\d{1,2}\s*[:h]\s*\d{2}.*)?|yesterday|today|hier|aujourd.hui|\d{1,2}[/.-]\d{1,2}([/.-]\d{2,4})?|\d{4}-\d{2}-\d{2}|(?:${MONTHS})\.?\s+\d{1,2}(,\s*\d{4})?|\d{1,2}(?:er)?\s+(?:${MONTHS})\.?(\s+\d{4})?)$`, "i");
  // Two independent 32-bit hashes (64 bits): only used for a row without Outlook's own ID
  // (data-convid), where two different emails must not get the same key.
  function hashText(t) {
    let h1 = 5381, h2 = 0x811c9dc5;
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i);
      h1 = ((h1 << 5) + h1 + c) | 0;
      h2 = Math.imul(h2 ^ c, 0x01000193);
    }
    return "h" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }
  // Clipped the same way as in the background (query.js clipKey), so long IDs still match there.
  function rowKey(r) {
    return self.DeepSearch.clipKey(r.getAttribute("data-convid") || r.getAttribute("data-item-id") ||
      (r.id && !/^\d+$/.test(r.id) ? "id:" + r.id : null) ||
      hashText((r.getAttribute("aria-label") || "") + "|" + (r.innerText || r.textContent || "")));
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
    // In Outlook search results, a short folder pill sometimes appears as a separate short line in the row.
    if (tail && tail.length > 1) {
      const sorted = tail.slice().sort((a, b) => a.length - b.length);
      const shortest = sorted[0];
      if (shortest && shortest.length <= 36 && !/[.!?]{1}\s/.test(shortest)) {
        const cls = self.DeepSearch.classifyFolder(shortest);
        if (cls !== "unknown") return shortest;
      }
    }
    return "";
  }

  // Only Outlook's own marker counts: the row's label ("Has attachments", "Comporte des pièces
  // jointes") or its paperclip icon (not class names such as .av-container, which change).
  // Not the preview text: an email that says
  // "see the attached file" or "voir la pièce jointe" in its text has no attachment for that.
  const ATTACH_LABEL = /\b(has|with|contains?) attachments?\b|\b(a|comporte|contient|avec) (des |une )?pi[eè]ces? jointes?\b/i;
  function hasAttachment(r, aria) {
    if (ATTACH_LABEL.test(aria)) return true;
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
    const rest = self.DeepSearch.cleanRowLines(restRaw, av && av.textContent); // without avatar initials and "Externe" / "Non lu" tags
    const from = rest[0] || "";
    const subject = rest[1] || "";
    const tail = rest.slice(2);
    const folder = extractFolder(r, tail);
    const previewCandidates = folder ? tail.filter((x) => x !== folder) : tail;
    const preview = previewCandidates.sort((a, b) => b.length - a.length)[0] || "";
    // A real date for sorting: Outlook usually puts the full date in a tooltip.
    const parse = (x) => self.DeepSearch.parseOutlookDate(x, Date.now(), navigator.language);
    let ts = null, fullDate = "";
    for (const el of r.querySelectorAll("[title]")) {
      const v = parse(el.getAttribute("title"));
      if (v) { ts = v; fullDate = el.getAttribute("title"); break; }
    }
    if (!ts && date) ts = parse(date);
    // Importance shows as an icon with a label such as "High importance" / "Importance élevée".
    const impEl = r.querySelector('[aria-label*="mportance" i], [title*="mportance" i]');
    const impText = impEl ? (impEl.getAttribute("aria-label") || "") + " " + (impEl.getAttribute("title") || "") : ""; // the icon's label only: a subject saying "high importance" must not count
    return {
      key: rowKey(r), from, subject, preview, folder, date: date || fullDate, ts,
      text: (lines.join(" · ") || aria).slice(0, 1200),
      unread: /\bunread\b|\bnon lu/i.test(aria),
      attachment: hasAttachment(r, aria),
      flagged: /\bflagged\b|\bindicateur\b/i.test(aria),
      important: /(high|haute|[ée]lev[ée]e)\s+importance|importance\s*[:\-]?\s*(high|haute|[ée]lev[ée]e)/i.test(impText)
    };
  }
  // The signed-in person's name, from Outlook's account button ("Account manager for Jane Doe",
  // "Gestionnaire de compte de Jane Doe"). Used to show "Me" in the results. Stays in this browser.
  function myDisplayName() {
    const ok = (s) => { s = String(s || "").replace(/[\s,]+$/, "").trim(); return s && !/@/.test(s) && s.length < 100 ? s : ""; };
    // Current Outlook: the avatar button top right is labelled with the plain name.
    const plain = document.querySelector('#owa-me-control-container button[aria-label], [data-tid="me-control-mini-avatar"][aria-label]');
    if (plain && ok(plain.getAttribute("aria-label"))) return ok(plain.getAttribute("aria-label"));
    const btn = document.querySelector('#O365_MainLink_Me, button[aria-label*="ccount manager" i], button[aria-label*="estionnaire de compte" i], [data-automation-id="meControl"] button');
    const label = btn ? (btn.getAttribute("aria-label") || btn.getAttribute("title") || "") : "";
    const m = label.match(/(?:account manager for\s+|gestionnaire de compte (?:de\s+|pour\s+|d['’])|compte (?:de\s+|d['’])|(?:for|pour)\s+)(.+)$/i);
    return m ? ok(m[1]) : "";
  }
  // Outlook's own theme ("dark" / "light"), read from the colour of its page, so our panels match
  // Outlook even when it differs from the computer's theme. "" if it can't tell.
  function outlookShade() {
    for (const sel of ["#MainModule", "#appContainer", "#app", "body"]) {
      const el = document.querySelector(sel);
      const s = el && self.DSTheme.shade(getComputedStyle(el).backgroundColor);
      if (s) return s;
    }
    return "";
  }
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
  function scrollParent(el) {
    for (let n = el && el.parentElement; n && n !== document.body; n = n.parentElement) {
      const st = getComputedStyle(n);
      if (/(auto|scroll)/.test(st.overflowY) && n.scrollHeight > n.clientHeight + 10) return n;
    }
    return null;
  }
  // Outlook shows these once a search is applied (the "close search" button, the filter bar).
  // Use ARIA selectors and textContent (never document.body.innerText) to avoid layout reflows.
  function inSearchMode() {
    if (document.querySelector('button[aria-label*="Close search" i], button[aria-label*="Exit search" i], button[aria-label*="Fermer la recherche" i], button[aria-label*="Quitter la recherche" i], button[aria-label*="Fermer larecherche" i], [aria-label*="Search tools" i], [aria-label*="Outils de recherche" i]')) {
      return true;
    }
    return /fermer\s*l.?\s*recherche|quitter la recherche|close search|exit search|outils de recherche|search tools/i.test(pageText());
  }
  // The page's text without the reading pane (an open email may well say "no results") and without
  // our own panels: what Outlook itself says around the list.
  function pageText() {
    let text = (document.body && document.body.innerText) || "";
    document.querySelectorAll("#ReadingPaneContainerId, [role='main'], #" + HOST_ID + ", #" + DOCK_ID).forEach((e) => {
      const t = e.innerText;
      if (t && t.length > 3) text = text.replace(t, " ");
    });
    return text;
  }
  // Text of Outlook's message-list area, where it says "We didn't find anything" (#EmptyState_MainMessage
  // in #MailList) or "Showing results for…". Falls back to the page text above when the list area isn't found.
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
  function noResultsShown() {
    // Outlook's own "nothing found" in the message list, and on screen (the reading pane has an empty
    // state of its own, "Select an item to read").
    const empty = document.querySelector("#MailList #EmptyState_MainMessage");
    if (empty && empty.offsetParent !== null && !findRows().length) return true;
    const text = listAreaText();
    // Outlook found nothing for our words and listed a "corrected" search instead: not our results.
    if (self.DeepSearch.outlookCorrection(text)) return true;
    if (findRows().length) return false;
    // Not just [role=main]: in Outlook that is the reading pane; the "nothing found" text is in the list pane.
    return /we didn.t find anything|no results|nothing found|aucun résultat|aucun élément ne correspond|nous n.avons rien trouvé|rien trouvé/i.test(text);
  }
  function report(jobId, patch) {
    try { chrome.runtime.sendMessage({ type: "jobProgress", jobId, patch }); } catch (e) { /* ignore */ }
  }

  // ---------- bottom dock: the results page, shown inside this Outlook tab ----------
  // Keeps Outlook the visible, active tab (Chrome slows hidden tabs) while results are on screen.
  // The results page is the extension's own report.html in an iframe, so it is the same page,
  // scoring and filters as the separate window. If Outlook's page rules block the frame, it never
  // reports back; we then remove the dock and the background opens a window instead.
  const DOCK_ID = "m365-deep-search-dock";
  const DOCK_BAR = 30;
  let dock = null;
  const extOrigin = () => { try { return new URL(chrome.runtime.getURL("/")).origin; } catch (e) { return ""; } };
  function dockClamp(h) { return Math.max(160, Math.min(h, window.innerHeight - 90)); }
  function buildDock() {
    const host = document.createElement("div");
    host.id = DOCK_ID;
    const sh = host.attachShadow({ mode: "open" });
    // Styled like one of Outlook's own panes: a rounded card in Outlook's colours (light or dark,
    // following Outlook), with a quiet header instead of a coloured bar.
    const dockCss = `
      :host { all: initial; }
      .d { position: fixed; left: 8px; right: 8px; bottom: 0; z-index: 2147483001; display: flex; flex-direction: column;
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
      .bar b { font-weight: 600; font-size: 13px; flex: 1; }
      .bar button { all: unset; cursor: pointer; width: 26px; height: 24px; display: inline-flex; align-items: center; justify-content: center;
        border-radius: 4px; color: var(--ds-fg2); }
      .bar button:hover { background: var(--ds-bg-hover); color: var(--ds-fg1); }
      .bar button:focus-visible { outline: 2px solid var(--ds-fg1); outline-offset: -2px; }
      .bar button svg { width: 14px; height: 14px; fill: currentColor; }
      iframe { border: 0; width: 100%; flex: 1; min-height: 0; background: var(--ds-bg1); color-scheme: normal; }
      /* Until the results page has drawn itself: a quiet placeholder instead of an empty frame. */
      .d:not(.painted) iframe { opacity: 0; }
      .ph { position: absolute; left: 0; right: 0; top: ${DOCK_BAR + 1}px; bottom: 0; display: flex; flex-direction: column;
        align-items: center; gap: 10px; padding-top: 48px; color: var(--ds-fg2); pointer-events: none; }
      .d.painted .ph, .d.min .ph { display: none; }
      .ph i { display: block; height: 10px; border-radius: 5px; background: var(--ds-stroke2); opacity: .6; animation: dsph 1.2s ease-in-out infinite alternate; }
      .ph .w1 { width: 320px; } .ph .w2 { width: 260px; } .ph .w3 { width: 290px; }
      @keyframes dsph { to { opacity: .25; } }
      @media (prefers-reduced-motion: reduce) { .ph i { animation: none; } }
      /* Collapsed: the page stays laid out at full size, just out of sight, so expanding is instant. */
      .d.min iframe { position: absolute; left: 0; top: ${DOCK_BAR}px; height: var(--ds-dock-h, 300px); flex: none; visibility: hidden; pointer-events: none; }
      .d.min { height: auto !important; }
      .d.min .bar { border-bottom: 0; }
    `;
    const dockSvg = (d, attrs) => self.DSIcons.svg(20, d, attrs);
    // Also a keyboard control: Tab to it, then Up/Down (Page Up/Down for big steps).
    const grip = dom("div", { class: "grip", title: "Drag to resize (or Up/Down arrows)", role: "separator", tabindex: "0",
      "aria-orientation": "horizontal", "aria-label": "Resize the Deep Search panel" });
    const bar = dom("div", { class: "bar" }, [
      dockSvg("M13.73 14.44a6.5 6.5 0 1 1 .7-.7l3.42 3.4a.5.5 0 0 1-.63.77l-.07-.06zm-.71-.71A5.5 5.5 0 0 0 15 9.5a5.5 5.5 0 1 0-1.98 4.23", { class: "logo", "aria-hidden": "true" }),
      dom("b", { text: "Deep Search" }),
      dom("button", { type: "button", "data-a": "toggle", title: "Collapse / expand", "aria-label": "Collapse or expand" }, [dockSvg("M4 7l6 6 6-6z")]),
      dom("button", { type: "button", "data-a": "grow", title: "Taller / shorter", "aria-label": "Make taller" }, [dockSvg("M5 12l5-5 5 5z")]),
      dom("button", { type: "button", "data-a": "popout", title: "Open in its own window", "aria-label": "Open in a window" }, [dockSvg("M11 3h6v6h-2V6.4l-5.3 5.3-1.4-1.4L13.6 5H11zM4 6h5v2H5v7h7v-4h2v6H3V6z")]),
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
    try { chrome.storage.local.get("dockHeight", (s) => { if (s && s.dockHeight) { d.height = dockClamp(s.dockHeight); if (!d.min) box.style.height = d.height + "px"; syncGrip(); } }); } catch (e) { /* ignore */ }
    const setMin = (m) => {
      if (m) box.style.setProperty("--ds-dock-h", Math.max(0, d.height - DOCK_BAR) + "px");
      d.min = m; box.classList.toggle("min", m); if (!m) box.style.height = d.height + "px";
    };
    d.setMin = setMin;
    bar.addEventListener("click", (e) => {
      const a = e.target.closest("button") && e.target.closest("button").dataset.a;
      if (a === "toggle") setMin(!d.min);
      else if (a === "grow") { setMin(false); d.height = dockClamp(d.height > window.innerHeight * 0.6 ? Math.round(window.innerHeight * 0.4) : Math.round(window.innerHeight * 0.85)); box.style.height = d.height + "px"; }
      else if (a === "popout") { try { chrome.runtime.sendMessage({ type: "popOutReport", jobId: d.jobId }); } catch (er) { /* ignore */ } }
      else if (a === "close") closeDock(true);
    });
    const syncGrip = () => {
      grip.setAttribute("aria-valuenow", String(d.height));
      grip.setAttribute("aria-valuemin", String(dockClamp(0)));
      grip.setAttribute("aria-valuemax", String(dockClamp(1e6)));
    };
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
        grip.removeEventListener("pointermove", move); grip.removeEventListener("pointerup", up);
        try { chrome.storage.local.set({ dockHeight: d.height }); } catch (er) { /* ignore */ }
      };
      grip.addEventListener("pointermove", move); grip.addEventListener("pointerup", up);
    });
    return d;
  }
  // `byUser`: the person closed the panel, so a search still running behind it is stopped too.
  function closeDock(byUser) {
    if (!dock) return;
    const jobId = dock.jobId;
    if (dock.disposeTheme) dock.disposeTheme();
    dock.host.remove();
    dock = null;
    if (byUser && jobId) { try { chrome.runtime.sendMessage({ type: "dockClosed", jobId }); } catch (e) { /* ignore */ } }
  }
  // Resolves true once the results page inside the frame says it is up; false if it never does
  // (blocked frame), in which case the dock is removed.
  function openDock(jobId) {
    return new Promise((resolve) => {
      if (!dock || !dock.host.isConnected) dock = buildDock(); // rebuild if the page dropped our node
      const d = dock;
      d.jobId = jobId;
      d.setMin(false);
      // A new page loads in the frame: placeholder until it has drawn (at most 4 s).
      d.box.classList.remove("painted");
      clearTimeout(d.paintTimer);
      d.paintTimer = setTimeout(() => d.box.classList.add("painted"), 4000);
      let settled = false;
      let timer = null;
      d.ready = (ok) => { if (settled) return; settled = true; clearTimeout(timer); if (!ok) closeDock(); resolve(ok); };
      // How long the results page has to answer (a storage key lets tests shorten it).
      let waitMs = 5000;
      const start = () => {
        timer = setTimeout(() => { dlog("dock.timeout", { jobId, waitMs }); d.ready(false); }, waitMs);
        // ot = Outlook's theme, which the results page uses when the theme setting is "system".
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
    else if (e.data.type === "expand") dock.setMin(false);
    else if (e.data.type === "close") closeDock(true);
  });

  // ---------- active-search banner & temporary favicon ----------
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
  // Grey layer over the Outlook page while a search runs. It swallows clicks, and ordinary key presses
  // (typed text would land in the search box the search is driving); Esc stops the search. It never
  // touches Outlook's own elements. A watchdog lifts it if the search goes quiet, so a crashed run
  // can't leave Outlook locked.
  const DIM_ID = "m365-deep-search-dim";
  let dimOn = true, dimStop = null, dimBeat = 0, dimTimer = null;
  const dimKeys = (e) => {
    if (!e.isTrusted || !document.getElementById(DIM_ID)) return;
    if (e.key === "Escape") {
      // Esc closes an open Deep Search window first; only with none open does it stop the search.
      const panelOpen = panel && !panel.host.hidden;
      if (e.type === "keydown") { if (panelOpen) closePanel(); else if (dimStop) dimStop(); }
      e.preventDefault(); e.stopImmediatePropagation(); return;
    }
    if (panel && !panel.host.hidden && e.composedPath().includes(panel.host)) return; // typing in the Deep Search window
    if (e.ctrlKey || e.metaKey || e.altKey) return; // browser and Outlook shortcuts are left alone
    if (e.key.length === 1 || /^(Enter|Backspace|Delete|Tab| )$/.test(e.key)) { e.preventDefault(); e.stopImmediatePropagation(); }
  };
  function showDim(onStop) {
    dimStop = onStop;
    dimBeat = Date.now();
    if (!dimOn || document.getElementById(DIM_ID)) return;
    const d = document.createElement("div");
    d.id = DIM_ID;
    d.setAttribute("aria-hidden", "true");
    d.title = "Deep Search is searching this tab. Use Stop (or Esc) to cancel.";
    document.documentElement.appendChild(d);
    ["keydown", "keypress", "keyup"].forEach((t) => window.addEventListener(t, dimKeys, true));
    if (!dimTimer) dimTimer = setInterval(() => { if (Date.now() - dimBeat > 90000) hideDim(); }, 5000);
  }
  // The search is about to start in this tab: grey the page now, not a second later. The layer lifts by
  // itself after 10 s if no search takes over (the real search then keeps it up).
  function dimSoon() {
    closePanel(); // a search is starting here: the search window would only sit, stale, over the results
    showDim(null);
    dimBeat = Date.now() - 80000;
  }
  chrome.storage.sync.get("dimOutlook", (v) => { dimOn = !(v && v.dimOutlook === false); });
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

  let activeJob = null, activeRun = 0;
  // Chromium pauses requestAnimationFrame and virtualized list rendering in hidden/occluded tabs,
  // so Outlook stops painting search results and scroll rows while document.hidden is true.
  // Pause waits and scrolling until the tab is visible again instead of timing out.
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
        // Keep the MV3 service worker alive while paused on a hidden tab.
        if (Date.now() - lastPing >= 20000) {
          lastPing = Date.now();
          try { chrome.runtime.sendMessage({ type: "keepalive" }); } catch (e) { /* ignore */ }
        }
      }, 500);
    });
    if (onHidden) onHidden(false);
    if (!cancelled()) {
      dlog("tab.visible", { path: location.pathname });
      await sleep(400); // give Outlook's virtualized list a frame to paint
    }
    return true;
  }

  // Waits until Outlook shows the results of a search just submitted.
  // Returns { ok, unchanged }: unchanged=true means the list never changed from `before`.
  async function waitForResults(before, cancelled, onTick, opts) {
    opts = opts || {};
    const beforeSig = Array.from(before).join(",");
    const requireChange = !!opts.requireChange && before.size > 0;
    // Outlook needs 5-8 s after a search is sent before its list appears. An empty list with no
    // "no results" message is therefore "still loading", not "empty": give it time (the log showed
    // results arriving a second after we had given up at 5 s).
    const sameWaitMs = requireChange ? 15000 : before.size === 0 ? 12000 : 3500;
    let visibleMs = 0, lastTick = Date.now(), sawBusy = false;
    let lastSig = beforeSig, lastSame = true, stableSince = Date.now(), retried = false;
    // Outlook lazily renders more of the list it already shows (the Inbox on a fresh page): that is
    // the same list growing, not the results of our search.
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
      // Outlook's answer to this search arrived this long ago (-1: not seen).
      const answered = searchAnsweredAt(lastSubmitAt);
      const sinceAnswer = answered ? now - answered : -1;
      if (!same && keys.length && stable > 800) return { ok: true, unchanged: false, answered: !!answered }; // new list settled
      // Nothing found. The message may still be the previous search's: trust it once Outlook has
      // answered this one, or after the time that used to pass before it was first looked at.
      if (noResultsShown() && (sinceAnswer > 300 || (visibleMs > 1200 && now - lastSubmitAt > 1900))) {
        return { ok: true, unchanged: false, answered: !!answered };
      }
      if (same && !requireChange && sawBusy && !busy && visibleMs > 1500 && stable > 600) {
        return { ok: true, unchanged: true, answered: !!answered };
      }
      // Outlook answered a while ago and its list did not change: the same emails again. (A new list
      // is drawn well within 1 s of the answer; the old wait was 3.5 s.) A request still in flight is
      // invisible, and Outlook may send two (the list, then its next page), so the clock restarts at each
      // answer and the search must also have been out 2 s.
      if (same && !requireChange && !busy && sinceAnswer > 1200 && now - lastSubmitAt > 2000 && stable > 600) {
        return { ok: true, unchanged: true, answered: true };
      }
      if (requireChange && !retried && same && visibleMs > 5000 && opts.retrySubmit) {
        retried = true;
        await opts.retrySubmit();
        lastTick = Date.now();
        continue;
      }
      // No list at all and Outlook never entered search mode: the search was not submitted. Send it again once.
      if (!retried && opts.retrySubmit && !keys.length && visibleMs > 7000 && !inSearchMode() && !noResultsShown()) {
        retried = true;
        dlog("retrySubmit", { reason: "no list and not in search mode after 7 s" });
        await opts.retrySubmit();
        lastTick = Date.now();
        continue;
      }
      // In search mode, empty list, no message: don't wait out the whole 20 s (the answer is "unconfirmed").
      if (!keys.length && visibleMs > 12000 && inSearchMode() && !noResultsShown()) {
        return { ok: true, unchanged: false, timedOut: true };
      }
      if (same && visibleMs > sameWaitMs && stable > 1500) {
        return { ok: true, unchanged: true };
      }
      if (onTick) onTick(Math.min(1, visibleMs / sameWaitMs));
    }
    // 20 s of visible time passed with neither a list nor Outlook's "no results" message: we don't know the answer.
    return { ok: true, unchanged: lastSame, timedOut: true };
  }

  // Runs each pass (most likely first) and streams new emails to the report as they appear.
  // After the search: for each word that doesn't show in an email with an attachment, ask Outlook for the
  // same search with body:"word" (the email's text only). Emails from the first pass that don't come
  // back have the word in an attachment. Only a list read to the end is trusted.
  // 0 -> 1 as time passes, never reaching 1.
  const timeFrac = (t0, ms) => 1 - Math.exp(-(Date.now() - t0) / ms);
  // Scroll Outlook's current result list to the end, adding each row's key to `into`. Pauses while the
  // tab is hidden (Outlook stops loading rows then, which would look like the end of the list).
  // True when the end was reached; false when stopped by the cap, the time limit or a cancel.
  async function readWholeList(into, cap, maxMs, idleWait, cancelled, scaled, onHidden, tick) {
    const read = () => findRows().forEach((el) => into.add(rowKey(el)));
    read();
    const first = findRows()[0], sc = first && scrollParent(first);
    if (!sc) return true;
    let deadline = Date.now() + maxMs, idle = 0;
    while (idle < 2 && into.size < cap && Date.now() < deadline && !cancelled()) {
      if (document.hidden) {
        const h0 = Date.now();
        await waitWhileHidden(cancelled, onHidden);
        deadline += Date.now() - h0;
        idle = 0;
        continue;
      }
      const n0 = into.size;
      sc.scrollTop += Math.max(200, sc.clientHeight * 0.85);
      // Move on as soon as Outlook has added rows; wait longer only at the bottom.
      const atBottom = sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4;
      const waitEnd = Date.now() + scaled(atBottom || idle ? idleWait : 450);
      do { await sleep(scaled(120)); read(); } while (Date.now() < waitEnd && !document.hidden && into.size === n0);
      if (document.hidden) { idle = 0; continue; }
      read();
      idle = into.size === n0 && sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 4 ? idle + 1 : 0;
      if (tick) tick();
    }
    return idle >= 2;
  }

  async function checkAttachments(jobId, attach, found, cancelled, scaled, onHidden, stopSearch, prog) {
    const fold = (t) => String(t || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    const rows = Array.from(found.values()).filter((r) => r.pass === 0 && r.attachment === true && !r.fallback);
    let ran = false;
    for (let k = 0; k < attach.length && k < 4; k++) {
      const a = attach[k];
      const t = fold(a.term);
      const need = rows.filter((r) => !fold([r.from, r.subject, r.preview].join(" ")).includes(t));
      if (!need.length) continue;
      await sleep(scaled(900));
      await waitWhileHidden(cancelled, onHidden);
      if (cancelled()) return ran;
      ran = true;
      showBanner("Deep Search: checking attachments for \u201c" + a.term + "\u201d. Keep this tab visible.", stopSearch);
      const nA = Math.min(4, attach.length), tA = Date.now();
      const progA = (sub) => (prog ? prog((k + sub) / nA) : undefined);
      report(jobId, { phase: "attach", passLabel: a.term, progress: progA(0) });
      const before = new Set(findRows().map(rowKey));
      if (!(await runInOutlook(a.kql))) return ran;
      const wr = await waitForResults(before, cancelled, null, { retrySubmit: () => runInOutlook(a.kql), onHidden });
      if (!wr.ok || cancelled()) return ran;
      if (wr.timedOut && !findRows().length) { dlog("attach.unknown", { term: a.term, why: "no answer" }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      const inBody = new Set();
      let complete = noResultsShown();
      if (!complete) complete = await readWholeList(inBody, 1500, 60000, 1500, cancelled, scaled, onHidden, () => report(jobId, { progress: progA(0.2 + 0.75 * timeFrac(tA, 10000)) }));
      if (cancelled()) return ran;
      if (!complete) { dlog("attach.unknown", { term: a.term, why: "list not read to the end", listed: inBody.size }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      // Self-check: emails whose preview (the start of their text) shows the word must come back
      // from the text-only search. If one doesn't, Outlook's body: search isn't behaving as
      // expected here, so nothing is marked as found in an attachment.
      const wordRe = new RegExp("(^|[^a-z0-9])" + t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "([^a-z0-9]|$)");
      const controls = Array.from(found.values()).filter((r) => r.pass === 0 && !r.fallback && wordRe.test(fold(r.preview)));
      const missed = controls.filter((r) => !inBody.has(r.key));
      if (missed.length) { dlog("attach.unknown", { term: a.term, why: "text search missed emails showing the word", controls: controls.length, missed: missed.length }); report(jobId, { attachDone: { term: a.term, keys: [], unknown: true } }); continue; }
      const hits = need.filter((r) => !inBody.has(r.key)).map((r) => r.key);
      dlog("attach.done", { term: a.term, inBody: inBody.size, checked: need.length, inAttachment: hits.length });
      report(jobId, { attachDone: { term: a.term, keys: hits } });
    }
    return ran;
  }

  // After the search: for each of your words that doesn't show in the row of some found emails, one
  // search for (the loosest step that found emails) AND (the word, its forms, synonyms and typos).
  // Every email that comes back contains the word somewhere; an email missing from a list read to
  // the end doesn't. Only those found emails where the word doesn't show are reported.
  async function checkWords(jobId, words, scopeKql, passes, found, cancelled, scaled, onHidden, stopSearch, prog) {
    let ran = false;
    const rows = Array.from(found.values()).filter((r) => !r.fallback);
    for (let k = 0; k < words.length && k < 5; k++) {
      const w = words[k];
      if (!w || typeof w.kql !== "string" || !w.kql) continue;
      const shows = self.DeepSearch.makeVisibilityTest([w.kql]);
      const visible = (r) => shows({ from: r.from, subject: r.subject, preview: r.preview }); // attachments don't count here
      // A step that requires every word (all but "Any of your words") already proves the word is in each
      // email it found. Left to check: emails found only by "Any of your words", and words inside an OR.
      const proven = (r) => !w.inOr && passes[r.pass] && (passes[r.pass].id !== "any" || w.must); // "any" keeps + words
      const need = rows.filter((r) => !visible(r) && !proven(r));
      if (need.length < 2) continue; // one email: you can just open it
      await sleep(scaled(600));
      await waitWhileHidden(cancelled, onHidden);
      if (cancelled()) return ran;
      ran = true;
      showBanner("Deep Search: checking which emails contain \u201c" + w.term + "\u201d. Keep this tab visible.", stopSearch);
      const nW = Math.min(5, words.length), tW = Date.now();
      const progW = (sub) => (prog ? prog((k + sub) / nW) : undefined);
      report(jobId, { phase: "words", passLabel: w.term, progress: progW(0) });
      const kql = "(" + scopeKql + ") AND " + w.kql;
      const before = new Set(findRows().map(rowKey));
      if (!(await runInOutlook(kql))) return ran;
      const wr = await waitForResults(before, cancelled, null, { retrySubmit: () => runInOutlook(kql), onHidden });
      if (cancelled()) return ran;
      if (!wr.ok || (wr.timedOut && !findRows().length)) { dlog("words.unknown", { term: w.term, why: "no answer" }); report(jobId, { wordDone: { term: w.term, confirmed: [], absent: [], unknown: true } }); continue; }
      const listed = new Set();
      let complete = noResultsShown() && !findRows().length;
      // Only the emails found matter, so the list is read to the end only when it isn't too long.
      // Progress: rows read so far out of the emails found (the list can't be longer than that, much).
      if (!complete) complete = await readWholeList(listed, 600, 45000, 1200, cancelled, scaled, onHidden,
        () => report(jobId, { progress: progW(0.2 + 0.75 * Math.max(timeFrac(tW, 20000), Math.min(1, listed.size / Math.max(1, rows.length)))) }));
      if (cancelled()) return ran;
      const confirmed = need.filter((r) => listed.has(r.key)).map((r) => r.key);
      // Self-check: emails showing the word must be in the list. If some aren't, Outlook didn't
      // search as expected: what came back still contains the word, but absence proves nothing.
      const controls = rows.filter(visible);
      const missed = complete ? controls.filter((r) => !listed.has(r.key)).length : 0;
      // An empty answer with no email to check it against may be Outlook refusing a too-long query:
      // then absence proves nothing either.
      const trusted = complete && !missed && (controls.length > 0 || listed.size > 0);
      const absent = trusted ? need.filter((r) => !listed.has(r.key)).map((r) => r.key) : [];
      dlog("words.done", { term: w.term, listed: listed.size, complete, checked: need.length, confirmed: confirmed.length, absent: absent.length, controls: controls.length, missed });
      report(jobId, { wordDone: { term: w.term, confirmed, absent, unknown: !trusted } });
    }
    return ran;
  }

  async function collect(jobId, passes, max, order, attach, probe, words, anyWords) {
    max = max || 300;
    // Test hook (storage.local.timeScale, 0.1..1): shortens the built-in pauses so the test suite runs faster.
    let timeScale = 1;
    try {
      timeScale = await new Promise((res) => chrome.storage.local.get("timeScale", (v) => { const n = Number(v && v.timeScale); res(n > 0 && n < 1 ? Math.max(0.1, n) : 1); }));
    } catch (e) { /* keep 1 */ }
    const scaled = (ms) => Math.round(ms * timeScale);
    try {
      dimOn = await new Promise((res) => chrome.storage.sync.get("dimOutlook", (v) => res(!(v && v.dimOutlook === false))));
    } catch (e) { dimOn = true; }
    if (activeJob && activeJob !== jobId) report(activeJob, { status: "error", error: "Replaced by a newer search." });
    const runId = ++activeRun;
    activeJob = jobId;
    dlog("collect", { jobId, runId, max, startPath: location.pathname, passes: passes.map((p) => [p.id, p.kql, !!p.canStop, (p.known || []).length]) });
    const cancelled = () => activeRun !== runId;
    const found = new Map();
    // Only emails that show one of your words count toward the limit (the results page hides the
    // others); a hard ceiling of twice the limit keeps a very loose search from running for ever.
    const visible = self.DeepSearch.makeVisibilityTest ? self.DeepSearch.makeVisibilityTest(passes.map((p) => p.kql)) : () => true;
    let shownN = 0;
    const full = () => shownN >= max || found.size >= max * 2;
    const fallbacks = [];
    let deferredFallback = null; // run plain-word retry only if ALL structured passes find nothing
    let anyIncremental = false;
    const flushEmpty = (i, meta) => report(jobId, Object.assign({ progress: pct(i, 1) }, meta));
    const total = passes.length;
    // Passes may run in a different order from their strictness order: `i` is the pass, `step` how
    // many have run (for the progress bar).
    if (!Array.isArray(order) || order.length !== total) order = passes.map((_, k) => k);
    // Numbering people see: the unquoted rerun of the exact pass is part of that step, not one more.
    // The same steps the results page lists (date slices are one step): see DeepSearch.stepGroups.
    const shownTotal = self.DeepSearch.stepGroups(passes, order).length || 1;
    const stepInfo = (i) => self.DeepSearch.stepOf(passes, order, i);
    let step = 0;
    // The bar counts the steps people see (all date slices together are one), then the word and
    // attachment checks; it never goes back. Within a step it moves with time (see stepFrac).
    const groups = self.DeepSearch.stepGroups(passes, order);
    const units = Math.max(1, groups.length + (Array.isArray(words) && words.length ? 1 : 0) + (Array.isArray(attach) && attach.length ? 1 : 0));
    let lastPct = 0;
    const unitPct = (u) => (lastPct = Math.max(lastPct, Math.round(8 + 88 * Math.min(1, Math.max(0, u) / units))));
    const pct = (i, frac) => {
      const g = groups.findIndex((x) => x.ids.includes(i));
      if (g < 0) return unitPct(step);
      const ids = groups[g].ids;
      return unitPct(g + (ids.indexOf(i) + Math.min(1, Math.max(0, frac))) / ids.length);
    };

    const stopSearch = () => {
      if (activeRun !== runId) { hideBanner(); return; } // stale banner: just remove it
      dlog("stoppedByUser", { jobId });
      activeRun++;
      activeJob = null;
      hideBanner();
      setActiveFavicon(false);
      report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(), stoppedByUser: true });
    };

    const onHidden = (hidden) => report(jobId, { outlookHidden: hidden });
    if (restoring) {
      await restoring;
      if (cancelled()) return;
    }
    const me = myDisplayName();
    if (me) report(jobId, { me });
    setActiveFavicon(true);
    // A search is starting (from this page, the toolbar popup or a results page): close the search
    // window under Outlook's search bar once. Opened again during the search, it stays open.
    closePanel();
    showBanner("Deep Search is using this tab. Keep it visible. Results will open when done.", stopSearch);
    // Remember if the tab started on a folder (e.g. Inbox) rather than a search results page.
    // Outlook keeps the address at /mail/ while it shows search results, so also trust its search
    // tools and a filled search box: running the same search again then leaves the list unchanged,
    // and that must not read as "Outlook didn't search".
    const box0 = findSearchInput();
    const startedInFolder = !/\/search\b/i.test(location.pathname) && !inSearchMode() && !(box0 && String(box0.value || "").trim());
    let searchEntered = !startedInFolder;
    let skippedPasses = 0;
    // "Split by date" only matters when a search may have hit Outlook's ~1,000-result cap. If every
    // earlier pass was read to the very end with far fewer rows than that, nothing was cut off and
    // one search per period would only repeat the same emails.
    // (A test-only storage value lets the mock Outlook, which stops at 40 results, stand in for the cap.)
    let CAP_NEAR = 900;
    try {
      const v = await new Promise((res) => chrome.storage.local.get("sliceCapNear", (x) => res(Number(x && x.sliceCapNear))));
      if (v > 0 && v < 900) CAP_NEAR = v;
    } catch (e) { /* default */ }
    let mayBeCut = false;
    let DUP_STOP = 35;
    const SHORT_LIST = 20; // a list this short at its bottom is all Outlook has (see shortEnd)
    let dupStopCustom = false;
    try {
      const v = await new Promise((res) => chrome.storage.local.get("dupStopAfter", (x) => res(Number(x && x.dupStopAfter))));
      if (v > 0) { DUP_STOP = v; dupStopCustom = true; }
    } catch (e) { /* default */ }
    // The pass whose list had the most emails: Outlook is left showing it when the search ends.
    // Each step's list (query, how many emails, strictness): the search ends on one of them.
    let best = null, lastQuery = "";
    const lists = [];

    // Repeat search within the margin (searched step by step under an hour ago, this session): ask
    // once, with the loosest query, whether any mail arrived since. Every step's query is contained
    // in it, so Outlook's clear "no results" answers all of them. Anything else (even one email, or
    // an unclear answer) and the steps run as usual.
    let quickDone = false;
    try {
    if (probe && probe.kql && probe.since > 0 && !cancelled()) {
      const kql = "(" + probe.kql + ") AND received>=" + ymdLocal(probe.since);
      showBanner("Deep Search: checking for new mail since your last search. Keep this tab visible.", stopSearch);
      report(jobId, { phase: "probe", progress: 6 });
      const before = new Set(findRows().map(rowKey));
      const t0 = Date.now();
      dlog("probe.start", { kql, rowsBefore: before.size });
      if (await runInOutlook(kql)) {
        const needFreshList = !searchEntered && before.size > 0;
        const wr = await waitForResults(before, cancelled, null, { requireChange: needFreshList, retrySubmit: () => runInOutlook(kql), onHidden });
        if (cancelled()) return;
        // Outlook filters by date, not time, so mail from earlier today comes back again: emails we
        // already have aren't new. Only a short list (all of it on screen) is judged that way.
        const keys = findRows().map(rowKey), rows = keys.length;
        const known = new Set(passes.flatMap((p) => p.known || []));
        const nothing = noResultsShown() && rows === 0;
        const allKnown = rows > 0 && rows <= 8 && !wr.unchanged && keys.every((k) => known.has(k));
        quickDone = !!(wr.ok && !wr.timedOut && (nothing || allKnown));
        if (wr.ok && (!wr.unchanged || /\/search\b/i.test(location.pathname))) searchEntered = true;
        dlog("probe.done", { ms: Date.now() - t0, rows, allKnown, noResults: noResultsShown(), timedOut: !!wr.timedOut, nothingNew: quickDone });
      }
      if (quickDone) {
        anyIncremental = true; // no plain-word retry: 0 here means no new mail, not a failed search
        passes.forEach((p, i) => {
          if (p.id === "any" && p.suggestOnly && !anyWords) { // a suggestion unless asked for, as below
            // Never run (left as a suggestion): still one, and not recorded as searched.
            report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 0, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true, suggested: true } });
            return;
          }
          const oldest = p.since ? new Date(ymdLocal(p.since) + "T00:00:00").getTime() : null;
          // One question answered every step: count it once.
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: i === 0 ? 1 : 0, complete: true, earlyStop: true, oldest, fallback: false, quick: true } });
        });
        lastQuery = kql;
      }
    }

    for (let n = 0; n < total && !quickDone && !full() && !cancelled(); n++) {
      const i = order[n];
      step = n;
      // "Any of your words" with no required word (any one word is enough) only runs when the stricter
      // steps found nothing; otherwise the results page offers it (often hundreds of emails with one word).
      if (passes[i].id === "any" && passes[i].suggestOnly && !anyWords && (found.size > 0 || passes.some((p, j) => j !== i && p.id !== "any" && (p.known || []).length))) {
        dlog("pass.suggested", { i, found: found.size });
        report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 0, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true, suggested: true } });
        continue;
      }
      if (passes[i].id === "slice" && !mayBeCut) {
        dlog("pass.unneeded", { i, label: passes[i].label, reason: "no earlier pass was cut short" });
        report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: false, earlyStop: false, fallback: true, skipped: true, unneeded: true } });
        continue;
      }
      // Short cooldown between passes to avoid triggering Outlook rate limits.
      if (n > 0) {
        await sleep(scaled(300 + Math.floor(Math.random() * 200)));
        if (cancelled()) return;
      }
      await waitWhileHidden(cancelled, onHidden);
      if (cancelled()) return;
      const pass = passes[i];
      const si = stepInfo(i);
      const bannerCount = () => { if (!cancelled()) showBanner("Deep Search: step " + si.step + " of " + si.total + " (" + si.label + ") \u00b7 " + found.size + " found. Keep this tab visible.", stopSearch); };
      bannerCount();
      const meta = { phase: "pass", passIndex: i, passStep: si.step - 1, passCount: si.total, passLabel: si.label, passStart: Date.now() };
      report(jobId, Object.assign({ progress: pct(i, 0), outlookHidden: false }, meta));
      const before = new Set(findRows().map(rowKey));
      const passT0 = Date.now();
      // Incremental: only mail received since the newest one we already know (older mail is in memory).
      const sinceMs = pass.since || 0;
      const kql = sinceMs ? "(" + pass.kql + ") AND received>=" + ymdLocal(sinceMs) : pass.kql;
      dlog("pass.start", { i, id: pass.id, kql, incremental: !!sinceMs, rowsBefore: before.size, path: location.pathname, searchEntered });
      if (!(await runInOutlook(kql))) {
        dlog("pass.noSearchBox", { i });
        report(jobId, { status: "error", error: "Couldn't find Outlook's search box in this tab." });
        return;
      }
      const needFreshList = !searchEntered && before.size > 0;
      const wr = await waitForResults(before, cancelled,
        (f) => report(jobId, Object.assign({ progress: pct(i, 0.2 * f) }, meta)),
        { requireChange: needFreshList, retrySubmit: () => runInOutlook(kql), onHidden });
      dlog("pass.waited", { i, ok: wr.ok, timedOut: !!wr.timedOut, unchanged: wr.unchanged, answered: !!wr.answered, seenRequests: searchReqs.length, ms: Date.now() - passT0, rows: findRows().length, noResults: noResultsShown(), path: location.pathname,
        // What Outlook shows when there is no list, to learn its "empty" wording.
        // Lines that could be Outlook's "empty" message, to learn its real wording.
        emptyHints: findRows().length ? undefined : String(listAreaText()).split(/\n+/)
          .map((x) => x.trim()).filter((x) => x.length > 3 && x.length < 160 && /r[ée]sultat|trouv|aucun|result|found|nothing|essay|try|search|recherch/i.test(x)).slice(0, 12) });
      if (!wr.ok) return;
      const corrected = self.DeepSearch.outlookCorrection(listAreaText());
      if (corrected) { dlog("pass.corrected", { i, corrected }); report(jobId, { outlookCorrected: corrected.slice(0, 120) }); }
      if (!wr.unchanged || /\/search\b/i.test(location.pathname)) searchEntered = true;
      // Never scrape the user's unrelated Inbox/folder if Outlook didn't transition to search results.
      if (needFreshList && wr.unchanged && !/\/search\b/i.test(location.pathname)) {
        dlog("pass.skipped", { i, reason: "Outlook stayed on the folder list", path: location.pathname });
        report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: false, earlyStop: false, fallback: true, skipped: true } });
        if (pass.id !== "slice") mayBeCut = true;
        flushEmpty(i, meta);
        skippedPasses++;
        continue;
      }
      // Defer plain-word fallback until all structured passes finish with 0 total results,
      // so a strict pass (e.g. quoted) returning 0 doesn't drop filters before looser passes run.
      // Never trigger fallback on an incremental (sinceMs) pass: 0 results just means no new mail since last run.
      if (sinceMs) anyIncremental = true;
      if (pass.fallback && noResultsShown()) {
        if (!sinceMs && !deferredFallback) deferredFallback = { i, plain: pass.fallback, meta };
        const incOldest = sinceMs ? new Date(ymdLocal(sinceMs) + "T00:00:00").getTime() : null;
        // Outlook did answer ("no results"): only the plain-word retry is pending, so this is not
        // remembered as complete, but the results page must say "no results", not "didn't answer".
        report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: !!sinceMs, earlyStop: !!sinceMs, oldest: incOldest, fallback: !sinceMs, noResults: true } });
        flushEmpty(i, meta);
        continue;
      }
      const usedFallback = false;
      const queriesRun = 1;

      const batch = [];
      // For the repeat-search cache: every email this pass's list contains, and their dates.
      const passKeys = new Set();
      const known = new Set(pass.known || []);
      const tsOf = new Map();
      let earlyStop = false;
      // A later pass whose list goes on and on with emails earlier passes already found adds nothing:
      // stop it after DUP_STOP of those in a row instead of scrolling to the end.
      let sinceNew = 0, dupStop = false;
      const grab = () => findRows().forEach((r) => {
        const k = rowKey(r);
        if (!passKeys.has(k)) sinceNew = found.has(k) ? sinceNew + 1 : 0;
        passKeys.add(k);
        if (!tsOf.has(k)) tsOf.set(k, found.has(k) ? found.get(k).ts : extractRow(r).ts);
        if (found.has(k) || full()) return;
        const row = extractRow(r);
        row.pass = i;
        if (usedFallback) row.fallback = true;
        found.set(k, row);
        if (visible(row)) shownN++;
        batch.push(row);
      });
      // Same search as before, list read to the end last time, and every email from it still in
      // memory: once the bottom of the loaded list is 8 emails we already know, all older than the
      // newest email seen last time, the rest of the list is what we already have.
      const reachedKnown = () => {
        if (!pass.canStop || !pass.prevNewest) return false;
        const tail = findRows().slice(-8);
        return tail.length === 8 && tail.every((r) => {
          const k = rowKey(r), ts = tsOf.get(k);
          return known.has(k) && ts && ts <= pass.prevNewest;
        });
      };
      const flush = (frac) => {
        report(jobId, Object.assign({ progress: pct(i, frac), newRows: batch.splice(0) }, meta));
      };
      if (!noResultsShown()) grab();
      flush(0.25);
      bannerCount(); // a short list is never scrolled: show its count now

      const first = findRows()[0];
      const scroller = first && !noResultsShown() && scrollParent(first);
      let complete = !scroller; // nothing to scroll: we saw the whole list
      // A timeout with no rows is "unknown", not "empty": never remember it as a complete, empty search.
      if (!findRows().length && !noResultsShown() && !usedFallback) complete = false;
      if (scroller) {
        let deadline = Date.now() + 60000;
        const passT0 = Date.now();
        let idleAtBottom = 0;
        let reqsSeen = searchReqTotal;
        while (!full() && idleAtBottom < 2 && Date.now() < deadline && !cancelled()) {
          if (document.hidden) {
            const h0 = Date.now();
            await waitWhileHidden(cancelled, onHidden);
            deadline += Date.now() - h0;
            if (cancelled()) return;
            continue;
          }
          // Outlook fetched another page of this list: log how long the list was, to learn its page size.
          if (searchReqTotal > reqsSeen) { dlog("pass.paged", { i, rows: passKeys.size }); reqsSeen = searchReqTotal; }
          if (reachedKnown()) { earlyStop = true; break; }
          const dupLimit = !dupStopCustom && wr.unchanged ? Math.min(DUP_STOP, 20) : DUP_STOP;
          if (n > 0 && sinceNew >= dupLimit) { dupStop = true; dlog("pass.dupStop", { i, sinceNew, dupLimit, unchanged: !!wr.unchanged, passRows: passKeys.size }); break; }
          const nBefore = found.size;
          const rowsBefore = findRows().length, heightBefore = scroller.scrollHeight;
          scroller.scrollTop += Math.max(200, scroller.clientHeight * 0.85);
          const atBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
          // Outlook pages results in chunks of 20-50: when a pass has fewer than SHORT_LIST rows at the
          // bottom, it already returned the full set — use a brief settle check instead of a 3.7 s
          // lazy-load nudge. (The live log showed a 15-email list spend 3.7 s on that nudge.)
          const shortEnd = atBottom && passKeys.size < SHORT_LIST;
          const waitEnd = Date.now() + scaled(atBottom ? (shortEnd ? 400 : 2000) : 350);
          while (Date.now() < waitEnd && !document.hidden) {
            await sleep(scaled(150));
            grab();
            // At the bottom, wait until Outlook has actually added rows (or grown the list).
            if (atBottom && (found.size > nBefore || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore)) break;
          }
          if (document.hidden) continue;
          grab();
          const nowBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
          idleAtBottom = found.size === nBefore && atBottom && nowBottom ? idleAtBottom + 1 : 0;
          if (idleAtBottom === 1) {
            if (shortEnd && passKeys.size < SHORT_LIST) { idleAtBottom = 2; break; }
            // Before concluding this is the end, nudge the list: some lists only load more
            // when they see a fresh scroll.
            scroller.scrollTop -= 120;
            await sleep(scaled(200));
            scroller.scrollTop = scroller.scrollHeight;
            const nudgeEnd = Date.now() + scaled(1500);
            while (Date.now() < nudgeEnd && !document.hidden && findRows().length <= rowsBefore && scroller.scrollHeight <= heightBefore) await sleep(scaled(150));
            if (document.hidden) { idleAtBottom = 0; continue; }
            grab();
            if (found.size > nBefore || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore) idleAtBottom = 0;
            else { idleAtBottom = 2; break; }
          }
          bannerCount();
          flush(0.25 + 0.7 * timeFrac(passT0, 15000));
        }
        complete = idleAtBottom >= 2 || earlyStop;
        scroller.scrollTop = 0;
      }
      if (cancelled()) return;
      flush(1);
      dlog("pass.read", { i, found: found.size, passRows: passKeys.size, complete, earlyStop, usedFallback, ms: Date.now() - passT0 });
      let newest = null, oldest = null;
      passKeys.forEach((k) => {
        const t = tsOf.get(k);
        if (t && (!newest || t > newest)) newest = t;
        if (t && (!oldest || t < oldest)) oldest = t;
      });
      // Incremental pass read to the end: everything older is taken from memory, like an early stop,
      // and nothing before the cut-off date may be called "gone".
      const incremental = !!sinceMs && !usedFallback && complete && !full();
      if (incremental) oldest = new Date(ymdLocal(sinceMs) + "T00:00:00").getTime();
      // A pass stopped for repeating known emails was not cut by Outlook's limit.
      if (pass.id !== "slice" && !((complete || dupStop) && !earlyStop && passKeys.size < CAP_NEAR)) mayBeCut = true;
      lastQuery = usedFallback ? pass.fallback : kql;
      if (passKeys.size) lists.push({ q: lastQuery, n: passKeys.size, i });
      report(jobId, { passDone: {
        i, keys: Array.from(passKeys), scanned: passKeys.size, queriesRun,
        complete: !usedFallback && complete && !full(), earlyStop: earlyStop || incremental, newest, oldest, fallback: usedFallback, dupStop
      } });
    }
    if (cancelled()) return;
    // Deferred plain-word fallback: only run if EVERY structured pass returned 0 emails (and none was incremental with cached mail).
    if (found.size === 0 && !anyIncremental && deferredFallback && !cancelled()) {
      const fb = deferredFallback;
      const fbMeta = { phase: "pass", passIndex: fb.i, passStep: shownTotal - 1, passCount: shownTotal, passLabel: "Plain words (retry)", passStart: Date.now() };
      dlog("pass.fallback", { i: fb.i, plain: fb.plain });
      if (!cancelled()) showBanner("Deep Search: retrying as plain words \u00b7 0 found. Keep this tab visible.", stopSearch);
      await sleep(scaled(400));
      if (cancelled()) return;
      const before2 = new Set(findRows().map(rowKey));
      if (await runInOutlook(fb.plain)) {
        const wr2 = await waitForResults(before2, cancelled, null, { onHidden });
        if (!wr2.ok || cancelled()) return;
        if (!noResultsShown()) {
          fallbacks.push(fb.i);
          report(jobId, { fallbacks: fallbacks.slice() });
          const fbBatch = [];
          const fbGrab = () => findRows().forEach((r) => {
            const k = rowKey(r);
            if (found.has(k) || full()) return;
            const row = extractRow(r);
            row.pass = fb.i;
            row.fallback = true;
            found.set(k, row);
            if (visible(row)) shownN++;
            fbBatch.push(row);
          });
          const fbFlush = () => {
            if (!cancelled()) showBanner("Deep Search: retrying as plain words \u00b7 " + found.size + " found. Keep this tab visible.", stopSearch);
            if (fbBatch.length) report(jobId, Object.assign({ progress: 96, newRows: fbBatch.splice(0) }, fbMeta));
          };
          fbGrab();
          fbFlush();
          const first = findRows()[0];
          const scroller = first && scrollParent(first);
          if (scroller) {
            let deadline = Date.now() + 60000;
            let idleAtBottom = 0;
            while (!full() && idleAtBottom < 2 && Date.now() < deadline && !cancelled()) {
              if (document.hidden) {
                const h0 = Date.now();
                await waitWhileHidden(cancelled, onHidden);
                deadline += Date.now() - h0;
                if (cancelled()) return;
                continue;
              }
              const nBefore = found.size, rowsBefore = findRows().length, heightBefore = scroller.scrollHeight;
              scroller.scrollTop += Math.max(200, scroller.clientHeight * 0.85);
              const atBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
              const waitEnd = Date.now() + scaled(atBottom ? 2000 : 350);
              while (Date.now() < waitEnd && !document.hidden) {
                await sleep(scaled(150));
                fbGrab();
                if (atBottom && (found.size > nBefore || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore)) break;
              }
              if (document.hidden) continue;
              fbGrab();
              const nowBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
              idleAtBottom = found.size === nBefore && atBottom && nowBottom ? idleAtBottom + 1 : 0;
              if (idleAtBottom === 1) {
                scroller.scrollTop -= 120;
                await sleep(scaled(200));
                scroller.scrollTop = scroller.scrollHeight;
                const nudgeEnd = Date.now() + scaled(1500);
                while (Date.now() < nudgeEnd && !document.hidden && findRows().length <= rowsBefore && scroller.scrollHeight <= heightBefore) await sleep(scaled(150));
                if (document.hidden) { idleAtBottom = 0; continue; }
                fbGrab();
                if (found.size > nBefore || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore) idleAtBottom = 0;
                else { idleAtBottom = 2; break; }
              }
              fbFlush();
            }
            scroller.scrollTop = 0;
          }
          fbFlush();
          lastQuery = fb.plain;
        }
      }
    }
    if (cancelled()) return;
    if (Array.isArray(words) && words.length && found.size && !quickDone) {
      // Limited to the loosest step that found emails (not a date slice: that covers one period only).
      const scope = lists.filter((x) => passes[x.i] && passes[x.i].id !== "slice").sort((a, b) => order.indexOf(b.i) - order.indexOf(a.i))[0];
      if (scope && await checkWords(jobId, words, passes[scope.i].kql, passes, found, cancelled, scaled, onHidden, stopSearch, (f) => unitPct(groups.length + f))) lastQuery = "";
      if (cancelled()) return;
    }
    if (Array.isArray(attach) && attach.length && found.size) {
      if (await checkAttachments(jobId, attach, found, cancelled, scaled, onHidden, stopSearch, (f) => unitPct(units - 1 + f))) lastQuery = "";
      if (cancelled()) return;
    }
    activeJob = null;
    if (skippedPasses > 0 && skippedPasses >= total && found.size === 0) {
      report(jobId, { status: "error", error: "Outlook did not open the search results in this tab, so nothing was searched. Reload Outlook, then try again." });
      return;
    }
    report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(),
      truncated: full() });
    // The last pass may have found nothing, leaving Outlook on "We didn't find anything". Show the
    // search with the most emails instead: that is also where opening a result is quickest.
    // Answered from memory (quick check, or date-limited steps that found nothing new): no step
    // showed emails, and Outlook is left on an empty "since yesterday" search. Show the step with
    // the most remembered emails, without the date limit, instead.
    // Leave Outlook on the simplest step (the strictest one, whose query is the shortest and most
    // readable) whose list is nearly as long as the longest; not on a long typo-expanded query that
    // shows only a few more emails.
    const most = lists.reduce((m, x) => Math.max(m, x.n), 0);
    best = lists.filter((x) => x.n >= 0.8 * most).sort((a, b) => a.i - b.i)[0] || null;
    if (!best && anyIncremental) {
      const top = passes.reduce((a, p) => ((p.known || []).length > (a ? a.n : 0) ? { q: p.kql, n: p.known.length } : a), null);
      if (top) best = top;
    }
    if (best && best.q !== lastQuery && !cancelled()) { // also after the attachment step
      dlog("restoreList", { q: best.q, n: best.n });
      restoring = runInOutlook(best.q).then(() => waitFor(() => findRows().length > 0 || noResultsShown(), 10000)).catch(() => {}).then(() => { restoring = null; });
    }
    } catch (e) {
      // Never leave the results page spinning: say what went wrong.
      if (activeRun === runId) {
        activeJob = null;
        report(jobId, { status: "error", error: "The search stopped unexpectedly in the Outlook tab (" + (e && e.message || e) + "). Reload Outlook and try again." });
      }
      console.warn("Deep Search:", e);
      dlog("collect.error", e);
    } finally {
      if (activeRun === runId) {
        activeJob = null;
        hideBanner();
        setActiveFavicon(false);
      } else if (!activeJob) {
        hideBanner(); // stopped or cancelled and nothing newer running: never leave the banner behind
        setActiveFavicon(false);
      }
    }
  }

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
    let el = rows.find((r) => rowKey(r) === key);
    if (!el && row && row.subject) {
      el = rows.find((r) => {
        const x = extractRow(r);
        return x.subject === row.subject && x.from === row.from;
      });
    }
    return el;
  }
  function buildDirectRowQuery(row) {
    if (!row) return "";
    const parts = [];
    let subj = String(row.subject || "").replace(/^(re|fw|fwd|tr)\s*:\s*/i, "").replace(/"/g, " ").trim();
    // For subjects with KQL special chars or >80 chars, take the longest safe phrase chunk so we
    // still get a fast targeted query instead of falling back to scrolling the whole pass list.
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
    // Click as soon as the email shows up; once the list has settled, start scrolling right away
    // instead of waiting out the full 15 s timeout on a virtualized list.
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
  let openingRow = false;
  let restoring = null; // the end-of-search step that puts Outlook back on the best list
  async function openRow(key, row, kql) {
    if (restoring) await restoring;
    dlog("openRow", { path: location.pathname, rowsHere: findRows().length, found: !!findRowEl(key, row), direct: buildDirectRowQuery(row) });
    let el = findRowEl(key, row);
    if (!el && findRows().length && inSearchMode()) {
      el = await scrollFindRow(key, row, 15);
    }
    if (!el) {
      // Try a targeted query for this exact email first (fast in a fresh tab/window),
      // then fall back to the pass query that originally found it.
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

  chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
    if (!msg || (sender && sender.id && sender.id !== chrome.runtime.id)) return;
    if (msg.type === "ping") {
      // account: who is signed in to this tab, so two accounts on the same Outlook address never share
      // remembered results, and a search never runs in another account than the one it was started for.
      // accountPending: Outlook's account control is there but hasn't drawn the name yet (just loaded).
      const account = myDisplayName();
      sendResponse({ ok: true, hasSearch: !!findSearchInput(), hasRows: findRows().length > 0, account, pageId: PAGE_ID,
        accountPending: !account && !!document.querySelector("#owa-me-control-container, [data-automation-id='meControl'], #O365_MainLink_Me") });
      return;
    }
    if (msg.type === "collect") {
      const passes = msg.passes || [{ id: "all", label: "Search", kql: msg.kql }];
      collect(msg.jobId, passes, msg.max, msg.order, msg.attach, msg.probe && typeof msg.probe === "object" && typeof msg.probe.kql === "string" ? { kql: msg.probe.kql, since: Number(msg.probe.since) || 0 } : null,
        Array.isArray(msg.words) ? msg.words.filter((w) => w && typeof w.term === "string" && typeof w.kql === "string").slice(0, 5).map((w) => ({ term: w.term, kql: w.kql, inOr: !!w.inOr, must: !!w.must })) : [], !!msg.anyWords);
      sendResponse({ ok: true });
      return;
    }
    if (msg.type === "cancelCollect") {
      // Background cancelled this search (a newer one is starting): stop quietly, report nothing.
      if (activeJob && activeJob === msg.jobId) {
        dlog("cancelCollect", { jobId: msg.jobId });
        activeRun++;
        activeJob = null;
        hideBanner();
        setActiveFavicon(false);
      }
      sendResponse({ ok: true });
      return;
    }
    if (msg.type === "openDock") {
      openDock(msg.jobId).then((ok) => sendResponse({ ok }));
      return true;
    }
    if (msg.type === "closeDock") { closeDock(); sendResponse({ ok: true }); return; }
    if (msg.type === "openRow") {
      // One at a time: overlapping clicks would run overlapping Outlook searches and clobber each other.
      if (openingRow) { sendResponse({ ok: false, error: "Still opening the previous email\u2026" }); return; }
      openingRow = true;
      openRow(msg.key, msg.row, msg.kql).then(sendResponse).finally(() => { openingRow = false; });
      return true;
    }
  });

  // ---------- wiring ----------
  document.addEventListener("keydown", (e) => {
    if (e.altKey && e.shiftKey && (e.key === "D" || e.key === "d")) { e.preventDefault(); deepSearchFromBox(); }
  }, true);

  // Outlook re-renders often: keep the buttons in place (throttled to avoid running on every DOM tick).
  let injectScheduled = false;
  const obs = new MutationObserver(() => {
    if (injectScheduled || document.getElementById(BTN_ID)) return;
    injectScheduled = true;
    requestAnimationFrame(() => { injectScheduled = false; injectButtons(); });
  });
  obs.observe(document.documentElement, { childList: true, subtree: true });
  // Live theme switches in Outlook Settings update class/style attributes or <style> tags without recreating the header.
  const themeObs = new MutationObserver(scheduleShadeSync);
  themeObs.observe(document.documentElement, { attributes: true, attributeFilter: ["class", "style", "data-theme"] });
  if (document.body) themeObs.observe(document.body, { attributes: true, attributeFilter: ["class", "style", "data-theme"] });
  if (document.head) themeObs.observe(document.head, { childList: true });
  injectButtons();
})();

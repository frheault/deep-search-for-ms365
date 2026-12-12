// Outlook on the web: "Deep search" button, a ▾ panel with the advanced form,
// and "Refine results" (typo-tolerant or regex filtering of the result list).
(function () {
  "use strict";
  const BTN_ID = "m365-deep-search-btn";
  const MENU_ID = "m365-deep-search-menu";
  const HOST_ID = "m365-deep-search-panel";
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
    "input[aria-label^='Rechercher' i]",
    "input[placeholder^='Rechercher' i]",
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

  // ---------- running a search ----------
  function findSearchSubmit(input) {
    const scope = (input && input.closest("[role='search'], form")) || document;
    const sels = [
      "button[aria-label='Search']",
      "button[aria-label='Rechercher']",
      "button[title='Search']",
      "button[title='Rechercher']",
      "[role='search'] button[type='submit']"
    ];
    for (const sel of sels) {
      const b = scope.querySelector(sel);
      if (b && b.offsetParent !== null && !b.closest("#" + HOST_ID) && b.id !== BTN_ID && b.id !== MENU_ID) return b;
    }
    return null;
  }
  async function runInOutlook(kql) {
    const input = await waitFor(findSearchInput, 15000);
    if (!input) return false;
    input.focus();
    input.click();
    await sleep(150);
    setInputValue(input, kql);
    await sleep(150);
    pressEnter(input);
    const submitBtn = findSearchSubmit(input);
    if (submitBtn) {
      await sleep(120);
      submitBtn.click();
    }
    return true;
  }
  // Deep search = open the report tab; this Outlook tab collects the results.
  async function deepSearch(raw, opts) {
    raw = String(raw || "").trim();
    if (!raw) return false;
    try {
      chrome.runtime.sendMessage({
        type: "startJob",
        query: raw,
        history: !!(opts && opts.history),
        folder: (opts && opts.folder) || "all",
        fuzzy: !(opts && opts.fuzzy === false),
        form: (opts && opts.form) || null
      });
    } catch (e) { /* reloaded */ }
    return true;
  }
  async function deepSearchFromBox() {
    const input = findSearchInput();
    const raw = input ? input.value.trim() : "";
    if (!raw) { openPanel(); return; }  // empty box: offer the form instead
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
    .p { position: fixed; z-index: 2147483000; width: min(480px, calc(100vw - 16px)); max-height: 80vh; overflow: auto; box-sizing: border-box;
      background: var(--ds-bg1); color: var(--ds-fg1); border-radius: var(--ds-radius-l); padding: 10px 16px 16px;
      box-shadow: var(--ds-shadow28); border: 1px solid var(--ds-stroke2);
      font-family: var(--ds-font); font-size: 14px; line-height: 20px; }
    .p-head { display: flex; align-items: center; justify-content: space-between; margin: 0 0 8px; }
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
    sh.innerHTML = `<style>${self.DSTheme.css(":host")}</style><style>${PANEL_CSS}</style>
      <div class="p" role="dialog" aria-label="Deep search">
        <div class="p-head">
          <span class="p-title">Deep Search</span>
          <button type="button" class="x" aria-label="Close" title="Close (Esc)">${self.DSIcons.dismiss}</button>
        </div>
        <div data-panel="adv"></div>
      </div>`;
    document.documentElement.appendChild(host);
    self.DSTheme.apply(host);
    const $ = (s) => sh.querySelector(s);
    const box = $(".p");
    const form = self.DeepSearchForm.mount($("[data-panel=adv]"), {
      onSubmit: (q, o) => { closePanel(); deepSearch(q, o); }, title: false
    });
    $(".x").addEventListener("click", closePanel);
    box.addEventListener("keydown", (e) => { if (e.key === "Escape") closePanel(); e.stopPropagation(); });
    return { host, box, focus: () => form.focus(), reloadHistory: () => form.reloadHistory && form.reloadHistory() };
  }

  function openPanel() {
    if (!panel) panel = buildPanel();
    const anchor = document.getElementById(MENU_ID) || document.getElementById(BTN_ID);
    const r = anchor ? anchor.getBoundingClientRect() : { left: 20, bottom: 60, right: 400 };
    panel.host.hidden = false;
    panel.host.style.display = "";
    const w = Math.min(480, window.innerWidth - 16);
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
  function injectButtons() {
    if (document.getElementById(BTN_ID)) return;
    const input = findSearchInput();
    if (!input) return;
    const host = input.closest("[role='search'], form, div") || input.parentElement;
    if (!host || !host.parentElement) return;

    const btn = document.createElement("button");
    btn.id = BTN_ID;
    btn.type = "button";
    btn.className = "m365ds-btn";
    btn.title = "Deep search: mail, attachments, files and sites (Alt+Shift+D)";
    btn.innerHTML = self.DSIcons.search + "<span>Deep search</span>";
    btn.addEventListener("mousedown", (e) => e.preventDefault()); // keep the box's text
    btn.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); deepSearchFromBox(); });

    const menu = document.createElement("button");
    menu.id = MENU_ID;
    menu.type = "button";
    menu.className = "m365ds-menu";
    menu.title = "Advanced search";
    menu.setAttribute("aria-label", "Advanced search");
    menu.innerHTML = self.DSIcons.chevron;
    menu.addEventListener("mousedown", (e) => e.preventDefault());
    menu.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); togglePanel(); });

    const group = document.createElement("span");
    group.className = "m365ds-group";
    group.append(btn, menu);
    host.insertAdjacentElement("afterend", group);
  }


  // ---------- collecting results for the report ----------
  const MONTHS = "jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?|janv(ier)?|f\u00e9vr?(ier)?|mars|avr(il)?|mai|juin|juil(let)?|ao\u00fbt|sept(embre)?|octobre|nov(embre)?|d\u00e9c(embre)?";
  const DATE_RE = new RegExp(String.raw`^(\d{1,2}[:h]\d{2}(\s?[AaPp]\.?[Mm]\.?)?|(mon|tue|wed|thu|fri|sat|sun|lun|mar|mer|jeu|ven|sam|dim)[a-z.]*(\s+\d{1,2}[:/.-]\d{1,2}([:/.-]\d{2,4})?)?(\s+\d{1,2}:\d{2}.*)?|yesterday|today|hier|aujourd.hui|\d{1,2}[/.-]\d{1,2}([/.-]\d{2,4})?|\d{4}-\d{2}-\d{2}|(?:${MONTHS})\.?\s+\d{1,2}(,\s*\d{4})?|\d{1,2}\s+(?:${MONTHS})\.?(\s+\d{4})?)$`, "i");
  function hashText(t) {
    let h = 5381;
    for (let i = 0; i < t.length; i++) h = ((h << 5) + h + t.charCodeAt(i)) | 0;
    return "h" + (h >>> 0).toString(36);
  }
  function rowKey(r) {
    return r.getAttribute("data-convid") || r.getAttribute("data-item-id") ||
      (r.id && !/^\d+$/.test(r.id) ? "id:" + r.id : null) ||
      hashText((r.getAttribute("aria-label") || "") + "|" + (r.innerText || r.textContent || ""));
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

  function extractRow(r) {
    const aria = r.getAttribute("aria-label") || "";
    const lines = (r.innerText || r.textContent || "").split(/\n+/).map((x) => x.trim())
      .filter((x) => x && x.length > 1 && !/^(\[.*\]|•)$/.test(x));
    let date = "";
    const rest = [];
    lines.forEach((l) => { if (!date && DATE_RE.test(l)) date = l; else rest.push(l); });
    const from = rest[0] || "";
    const subject = rest[1] || "";
    const tail = rest.slice(2);
    const folder = extractFolder(r, tail);
    const previewCandidates = folder ? tail.filter((x) => x !== folder) : tail;
    const preview = previewCandidates.sort((a, b) => b.length - a.length)[0] || "";
    const flagText = aria + " " + lines.join(" ");
    // A real date for sorting: Outlook usually puts the full date in a tooltip.
    const parse = (x) => self.DeepSearch.parseOutlookDate(x, Date.now(), navigator.language);
    let ts = null, fullDate = "";
    for (const el of r.querySelectorAll("[title]")) {
      const v = parse(el.getAttribute("title"));
      if (v) { ts = v; fullDate = el.getAttribute("title"); break; }
    }
    if (!ts && date) ts = parse(date);
    return {
      key: rowKey(r), from, subject, preview, folder, date: date || fullDate, ts,
      text: (lines.join(" · ") || aria).slice(0, 1200),
      unread: /\bunread\b|\bnon lu/i.test(aria),
      attachment: /attachment|pièce jointe|pièces jointes/i.test(flagText),
      flagged: /\bflagged\b|\bindicateur\b/i.test(aria)
    };
  }
  function scrollParent(el) {
    for (let n = el && el.parentElement; n && n !== document.body; n = n.parentElement) {
      const st = getComputedStyle(n);
      if (/(auto|scroll)/.test(st.overflowY) && n.scrollHeight > n.clientHeight + 10) return n;
    }
    return null;
  }
  function noResultsShown() {
    if (findRows().length) return false;
    const main = document.querySelector("[role='main']") || document.body;
    return /we didn.t find anything|no results|aucun résultat|nous n.avons rien trouvé/i.test(main.innerText || "");
  }
  function report(jobId, patch) {
    try { chrome.runtime.sendMessage({ type: "jobProgress", jobId, patch }); } catch (e) { /* ignore */ }
  }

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
  function showBanner(text, onStop) {
    let b = document.getElementById(BANNER_ID);
    if (!b) {
      b = document.createElement("div");
      b.id = BANNER_ID;
      b.setAttribute("role", "status");
      b.setAttribute("aria-live", "polite");
      b.innerHTML = self.DSIcons.search + '<span class="m365ds-btext"></span><button type="button" class="m365ds-stop">Stop</button>';
      document.documentElement.appendChild(b);
    }
    b.querySelector(".m365ds-btext").textContent = text;
    b.querySelector(".m365ds-stop").onclick = onStop;
  }
  function hideBanner() {
    const b = document.getElementById(BANNER_ID);
    if (b) b.remove();
  }

  let activeJob = null;
  // Waits until Outlook shows the results of a search just submitted.
  // Returns { ok, unchanged }: unchanged=true means the list never changed from `before`.
  async function waitForResults(before, cancelled, onTick, opts) {
    opts = opts || {};
    const beforeSig = Array.from(before).join(",");
    const requireChange = !!opts.requireChange && before.size > 0;
    const sameWaitMs = requireChange ? 15000 : 4000;
    const t0 = Date.now();
    let lastSig = beforeSig, stableSince = Date.now(), retried = false;
    while (Date.now() - t0 < 20000) {
      await sleep(350);
      if (cancelled()) return { ok: false, unchanged: true };
      const keys = findRows().map(rowKey);
      const sig = keys.join(",");
      if (sig !== lastSig) { lastSig = sig; stableSince = Date.now(); }
      const stable = Date.now() - stableSince;
      if (sig !== beforeSig && keys.length && stable > 800) return { ok: true, unchanged: false }; // new list settled
      if (noResultsShown() && Date.now() - t0 > 1200) return { ok: true, unchanged: false };       // nothing found
      if (requireChange && !retried && sig === beforeSig && Date.now() - t0 > 5000 && opts.retrySubmit) {
        retried = true;
        await opts.retrySubmit();
        continue;
      }
      if (sig === beforeSig && Date.now() - t0 > sameWaitMs && stable > 1500) {
        return { ok: true, unchanged: true };
      }
      if (onTick) onTick(Math.min(1, (Date.now() - t0) / sameWaitMs));
    }
    return { ok: true, unchanged: lastSig === beforeSig };
  }

  // Runs each pass (most likely first) and streams new emails to the report as they appear.
  async function collect(jobId, passes, max) {
    max = max || 150;
    if (activeJob && activeJob !== jobId) report(activeJob, { status: "error", error: "Replaced by a newer search." });
    activeJob = jobId;
    const cancelled = () => activeJob !== jobId;
    const found = new Map();
    const fallbacks = [];
    const fallbackRan = new Set();
    const flushEmpty = (i, meta) => report(jobId, Object.assign({ progress: pct(i, 1) }, meta));
    const total = passes.length;
    const pct = (i, frac) => Math.round(8 + 88 * (i + Math.min(1, frac)) / total);
    const stopSearch = () => {
      if (activeJob !== jobId) return;
      activeJob = null;
      hideBanner();
      setActiveFavicon(false);
      report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(), stoppedByUser: true });
    };

    setActiveFavicon(true);
    showBanner("Deep Search is using this tab. Do not navigate away.", stopSearch);
    // Remember if the tab started on a folder (e.g. Inbox) rather than a search results page.
    const startedInFolder = !/\/search\b/i.test(location.pathname);
    let searchEntered = !startedInFolder;

    try {
    for (let i = 0; i < total && found.size < max && !cancelled(); i++) {
      // Short cooldown between passes to avoid triggering Outlook rate limits.
      if (i > 0) {
        await sleep(900 + Math.floor(Math.random() * 500));
        if (cancelled()) return;
      }
      const pass = passes[i];
      showBanner("Deep Search is using this tab (pass " + (i + 1) + " of " + total + "). Do not navigate away.", stopSearch);
      const meta = { phase: "pass", passIndex: i, passCount: total, passLabel: pass.label };
      report(jobId, Object.assign({ progress: pct(i, 0) }, meta));
      const before = new Set(findRows().map(rowKey));
      if (!(await runInOutlook(pass.kql))) {
        report(jobId, { status: "error", error: "Couldn't find Outlook's search box in this tab." });
        return;
      }
      const needFreshList = !searchEntered && before.size > 0;
      const wr = await waitForResults(before, cancelled,
        (f) => report(jobId, Object.assign({ progress: pct(i, 0.2 * f) }, meta)),
        { requireChange: needFreshList, retrySubmit: () => runInOutlook(pass.kql) });
      if (!wr.ok) return;
      if (!wr.unchanged || /\/search\b/i.test(location.pathname)) searchEntered = true;
      // Never scrape the user's unrelated Inbox/folder if Outlook didn't transition to search results.
      if (needFreshList && wr.unchanged && !/\/search\b/i.test(location.pathname)) {
        report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: false, earlyStop: false, fallback: true } });
        flushEmpty(i, meta);
        continue;
      }
      let usedFallback = false;
      let queriesRun = 1;
      if (pass.fallback && noResultsShown()) {
        // Outlook found nothing: it may have ignored part of the syntax. Retry once per search
        // with plain words; those rows are marked, because filters were not applied to them.
        if (fallbackRan.has(pass.fallback)) {
          report(jobId, { passDone: { i, keys: [], scanned: 0, queriesRun: 1, complete: true, earlyStop: false, fallback: true } });
          flushEmpty(i, meta);
          continue;
        }
        fallbackRan.add(pass.fallback);
        await sleep(400);
        if (cancelled()) return;
        const before2 = new Set(findRows().map(rowKey));
        queriesRun = 2;
        if (await runInOutlook(pass.fallback)) {
          const wr2 = await waitForResults(before2, cancelled);
          if (!wr2.ok) return;
          if (!noResultsShown()) { usedFallback = true; fallbacks.push(i); report(jobId, { fallbacks: fallbacks.slice() }); }
        }
        if (cancelled()) return;
      }

      const batch = [];
      // For the repeat-search cache: every email this pass's list contains, and their dates.
      const passKeys = new Set();
      const known = new Set(pass.known || []);
      const tsOf = new Map();
      let earlyStop = false;
      const grab = () => findRows().forEach((r) => {
        const k = rowKey(r);
        passKeys.add(k);
        if (!tsOf.has(k)) tsOf.set(k, found.has(k) ? found.get(k).ts : extractRow(r).ts);
        if (found.has(k) || found.size >= max) return;
        const row = extractRow(r);
        row.pass = i;
        if (usedFallback) row.fallback = true;
        found.set(k, row);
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

      const first = findRows()[0];
      const scroller = first && !noResultsShown() && scrollParent(first);
      let complete = !scroller; // nothing to scroll: we saw the whole list
      if (scroller) {
        const deadline = Date.now() + 60000;
        let idleAtBottom = 0;
        while (found.size < max && idleAtBottom < 2 && Date.now() < deadline && !cancelled()) {
          if (reachedKnown()) { earlyStop = true; break; }
          const n = found.size;
          const rowsBefore = findRows().length, heightBefore = scroller.scrollHeight;
          scroller.scrollTop += Math.max(200, scroller.clientHeight * 0.85);
          const atBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
          const waitEnd = Date.now() + (atBottom ? 2000 : 350);
          while (Date.now() < waitEnd) {
            await sleep(150);
            grab();
            // At the bottom, wait until Outlook has actually added rows (or grown the list).
            if (atBottom && (found.size > n || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore)) break;
          }
          grab();
          const nowBottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 4;
          idleAtBottom = found.size === n && atBottom && nowBottom ? idleAtBottom + 1 : 0;
          if (idleAtBottom === 1) {
            // Before concluding this is the end, nudge the list: some lists only load more
            // when they see a fresh scroll.
            scroller.scrollTop -= 120;
            await sleep(200);
            scroller.scrollTop = scroller.scrollHeight;
            const nudgeEnd = Date.now() + 1500;
            while (Date.now() < nudgeEnd && findRows().length <= rowsBefore && scroller.scrollHeight <= heightBefore) await sleep(150);
            grab();
            if (found.size > n || findRows().length > rowsBefore || scroller.scrollHeight > heightBefore) idleAtBottom = 0;
          }
          const frac = 0.25 + 0.75 * Math.min(1, scroller.scrollTop / Math.max(1, scroller.scrollHeight - scroller.clientHeight));
          flush(frac);
        }
        complete = idleAtBottom >= 2 || earlyStop;
        scroller.scrollTop = 0;
      }
      flush(1);
      let newest = null, oldest = null;
      passKeys.forEach((k) => {
        const t = tsOf.get(k);
        if (t && (!newest || t > newest)) newest = t;
        if (t && (!oldest || t < oldest)) oldest = t;
      });
      report(jobId, { passDone: {
        i, keys: Array.from(passKeys), scanned: passKeys.size, queriesRun,
        complete: !usedFallback && complete && found.size < max, earlyStop, newest, oldest, fallback: usedFallback
      } });
    }
    if (cancelled()) return;
    activeJob = null;
    report(jobId, { status: "done", phase: "done", progress: 100, finished: Date.now(),
      truncated: found.size >= max });
    } finally {
      if (activeJob === null || activeJob === jobId) {
        hideBanner();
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
    const subj = String(row.subject || "").replace(/^(re|fw|fwd|tr)\s*:\s*/i, "").replace(/"/g, " ").trim();
    if (subj) parts.push('subject:"' + subj.slice(0, 80) + '"');
    const from = String(row.from || "").replace(/"/g, " ").trim();
    if (from && !/@/.test(from)) {
      const firstWord = from.split(/\s+/)[0];
      if (firstWord && firstWord.length >= 2) parts.push("from:" + firstWord);
    } else if (from) {
      parts.push("from:" + from);
    }
    return parts.join(" ");
  }
  async function searchAndFindRow(query, key, row) {
    if (!query) return null;
    const before = new Set(findRows().map(rowKey));
    if (!(await runInOutlook(query))) return null;
    await waitForResults(before, () => false);
    let el = findRowEl(key, row);
    if (!el) el = await waitFor(() => findRowEl(key, row), 4000);
    const first = findRows()[0];
    const scroller = first && scrollParent(first);
    for (let i = 0; !el && scroller && i < 20; i++) {
      scroller.scrollTop += scroller.clientHeight * 0.85;
      await sleep(400);
      el = findRowEl(key, row);
    }
    return el;
  }
  async function openRow(key, row, kql) {
    let el = findRowEl(key, row);
    if (!el) {
      // Try a targeted query for this exact email first (fast in a fresh tab/window),
      // then fall back to the pass query that originally found it.
      const direct = buildDirectRowQuery(row);
      if (direct) el = await searchAndFindRow(direct, key, row);
      if (!el && kql && kql !== direct) el = await searchAndFindRow(kql, key, row);
    }
    if (!el) return { ok: false, error: "Couldn't find that email in Outlook's list any more." };
    fireClick(el);
    el.classList.add("m365ds-opened");
    setTimeout(() => el.classList.remove("m365ds-opened"), 2500);
    return { ok: true };
  }

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg) return;
    if (msg.type === "ping") {
      sendResponse({ ok: true, hasSearch: !!findSearchInput(), hasRows: findRows().length > 0 });
      return;
    }
    if (msg.type === "collect") {
      const passes = msg.passes || [{ id: "all", label: "Search", kql: msg.kql }];
      collect(msg.jobId, passes, msg.max);
      sendResponse({ ok: true });
      return;
    }
    if (msg.type === "openRow") { openRow(msg.key, msg.row, msg.kql).then(sendResponse); return true; }
  });

  // ---------- wiring ----------
  document.addEventListener("keydown", (e) => {
    if (e.altKey && e.shiftKey && (e.key === "D" || e.key === "d")) { e.preventDefault(); deepSearchFromBox(); }
  }, true);

  // Outlook re-renders often: keep the buttons in place.
  const obs = new MutationObserver(() => {
    injectButtons();
  });
  obs.observe(document.documentElement, { childList: true, subtree: true });
  injectButtons();
})();

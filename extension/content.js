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
    clearRefine();
    try {
      chrome.runtime.sendMessage({
        type: "startJob",
        query: raw,
        history: !!(opts && opts.history),
        folder: (opts && opts.folder) || "all",
        form: (opts && opts.form) || null
      });
    } catch (e) { /* reloaded */ }
    return true;
  }
  async function deepSearchFromBox() {
    const input = findSearchInput();
    const raw = input ? input.value.trim() : "";
    if (!raw) { openPanel("adv"); return; }  // empty box: offer the form instead
    deepSearch(raw);
  }

  // ---------- refine results ----------
  let refine = { text: "", mode: "fuzzy", hide: false };
  let refineTimer = null;

  function findRows() {
    for (const sel of ROW_SELECTORS) {
      const rows = Array.from(document.querySelectorAll(sel)).filter((r) => !r.closest("#" + HOST_ID));
      if (rows.length) return rows;
    }
    return [];
  }
  function rowText(r) {
    return (r.innerText || r.textContent || "") + " " + (r.getAttribute("aria-label") || "");
  }
  function applyRefine() {
    const rows = findRows();
    const m = self.DeepSearch.makeMatcher(refine.text, refine.mode);
    let shown = 0;
    rows.forEach((r) => {
      let want = null;
      if (!m.empty && !m.error) {
        if (m.test(rowText(r))) { shown++; want = "m365ds-hit"; }
        else want = refine.hide ? "m365ds-hide" : "m365ds-dim";
      }
      // Only touch rows whose state changes, so re-applying never flickers.
      ["m365ds-dim", "m365ds-hide", "m365ds-hit"].forEach((c) => {
        if (c !== want && r.classList.contains(c)) r.classList.remove(c);
      });
      if (want && !r.classList.contains(want)) r.classList.add(want);
    });
    const active = !m.empty && !m.error;
    setStatus(m.error ? m.error
      : !rows.length ? "No results list found. Run a search first."
      : active ? shown + " of " + rows.length + " loaded results match. Scroll the list to load more."
      : rows.length + " results loaded.", !!m.error);
    const menu = document.getElementById(MENU_ID);
    if (menu) {
      menu.classList.toggle("m365ds-active", active);
      menu.title = active ? "Refining: " + shown + "/" + rows.length + " shown" : "Advanced search and refine";
    }
  }
  function clearRefine() {
    refine.text = "";
    if (panel) panel.refineInput.value = "";
    document.querySelectorAll(".m365ds-dim, .m365ds-hide, .m365ds-hit")
      .forEach((r) => r.classList.remove("m365ds-dim", "m365ds-hide", "m365ds-hit"));
    const menu = document.getElementById(MENU_ID);
    if (menu) menu.classList.remove("m365ds-active");
  }
  function scheduleRefine() {
    if (!refine.text) return;
    clearTimeout(refineTimer);
    refineTimer = setTimeout(applyRefine, 200);
  }

  // ---------- panel ----------
  let panel = null;
  const PANEL_CSS = `
    :host { all: initial; }
    :host([hidden]) { display: none !important; }
    .p { position: fixed; z-index: 2147483000; width: min(480px, calc(100vw - 16px)); max-height: 80vh; overflow: auto; box-sizing: border-box;
      background: var(--ds-bg1); color: var(--ds-fg1); border-radius: var(--ds-radius-l); padding: 8px 16px 16px;
      box-shadow: var(--ds-shadow28); border: 1px solid var(--ds-stroke2);
      font-family: var(--ds-font); font-size: 14px; line-height: 20px; }
    .tabs { display: flex; gap: 4px; margin: 0 -8px 12px; align-items: center; }
    .tabs [role=tab] { position: relative; height: 36px; padding: 0 10px; border: 0; background: transparent; cursor: pointer;
      font: 400 14px/20px var(--ds-font); color: var(--ds-fg2); border-radius: var(--ds-radius); }
    .tabs [role=tab]:hover { background: var(--ds-bg-hover); color: var(--ds-fg1); }
    .tabs [role=tab][aria-selected=true] { color: var(--ds-fg1); font-weight: 600; }
    .tabs [role=tab][aria-selected=true]::after { content: ""; position: absolute; left: 10px; right: 10px; bottom: 2px;
      height: 3px; border-radius: 2px; background: var(--ds-brand-fg); }
    .tabs .x { margin-left: auto; width: 32px; height: 32px; display: inline-flex; align-items: center; justify-content: center;
      border: 0; border-radius: var(--ds-radius); background: transparent; color: var(--ds-fg2); cursor: pointer; }
    .tabs .x:hover { background: var(--ds-bg-hover); }
    .tabs button:focus-visible { outline: 2px solid var(--ds-fg1); outline-offset: -2px; }
    [hidden] { display: none !important; }
    .r-row { display: flex; gap: 8px; }
    .r-row input[type=text] { flex: 1; min-width: 0; }
    .r-row input[type=text], .r-row select { font: inherit; height: 32px; padding: 0 10px; box-sizing: border-box;
      background: var(--ds-bg1); color: var(--ds-fg1); border: 1px solid var(--ds-stroke1);
      border-bottom-color: var(--ds-stroke-accessible); border-radius: var(--ds-radius); }
    .r-row input:focus, .r-row select:focus { outline: none; border-bottom: 2px solid var(--ds-brand-fg); }
    .r-opts { margin-top: 10px; font-size: 14px; display: flex; gap: 16px; align-items: center; }
    .r-opts label { display: inline-flex; gap: 6px; align-items: center; cursor: pointer; }
    .r-opts input { accent-color: var(--ds-brand); width: 16px; height: 16px; margin: 0; }
    .r-status { margin-top: 10px; font-size: 12px; line-height: 16px; color: var(--ds-fg2); }
    .r-status.err { color: var(--ds-danger); }
    .r-help { margin-top: 12px; padding-top: 10px; border-top: 1px solid var(--ds-stroke2); font-size: 12px; line-height: 16px; color: var(--ds-fg2); }
    .r-help code { font: 12px/16px var(--ds-mono); background: var(--ds-bg3); color: var(--ds-fg1); padding: 0 4px; border-radius: 2px; }
    button.link { background: none; border: 0; color: var(--ds-brand-fg); cursor: pointer; font: inherit; padding: 0; }
    button.link:hover { text-decoration: underline; }
    .ic { width: 20px; height: 20px; }`;

  function buildPanel() {
    const host = document.createElement("div");
    host.id = HOST_ID;
    const sh = host.attachShadow({ mode: "open" });
    sh.innerHTML = `<style>${self.DSTheme.css(":host")}</style><style>${PANEL_CSS}</style>
      <div class="p" role="dialog" aria-label="Deep search">
        <div class="tabs" role="tablist">
          <button role="tab" data-tab="adv" aria-selected="true">Advanced search</button>
          <button role="tab" data-tab="refine" aria-selected="false">Refine results</button>
          <button class="x" aria-label="Close" title="Close (Esc)">${self.DSIcons.dismiss}</button>
        </div>
        <div data-panel="adv"></div>
        <div data-panel="refine" hidden>
          <div class="r-row">
            <input type="text" id="rq" placeholder="budjet q3 -draft" aria-label="Refine text">
            <select id="rm" aria-label="Match mode">
              <option value="fuzzy">Fuzzy</option>
              <option value="regex">Regex</option>
            </select>
          </div>
          <div class="r-opts">
            <label><input type="checkbox" id="rh"> Hide non-matches (otherwise dimmed)</label>
            <button class="link" id="rc">Clear</button>
          </div>
          <div class="r-status" id="rs" aria-live="polite"></div>
          <div class="r-help" id="rhelp"></div>
        </div>
      </div>`;
    document.documentElement.appendChild(host);
    self.DSTheme.apply(host);
    const $ = (s) => sh.querySelector(s);
    const box = $(".p");
    const form = self.DeepSearchForm.mount($("[data-panel=adv]"), {
      onSubmit: (q, o) => { closePanel(); deepSearch(q, o); }, title: false
    });
    const help = {
      fuzzy: "Filters what Outlook already found, by sender, subject and preview. Tolerates typos " +
        "(<code>budjet</code> finds budget), plural/singular and word roots. All words must match; " +
        "<code>a|b</code> either one; <code>-word</code> exclude; <code>\"exact text\"</code>.",
      regex: "JavaScript regular expression on sender, subject and preview. Case-insensitive unless " +
        "you type a capital. Examples: <code>inv(oice)?\\s*#?\\d{4}</code>, <code>/^Marie/</code>, " +
        "<code>\\b(q[34]|h2)\\b</code>."
    };
    const rq = $("#rq"), rm = $("#rm"), rh = $("#rh");
    const showHelp = () => ($("#rhelp").innerHTML = help[rm.value]);
    rq.addEventListener("input", () => { refine.text = rq.value; applyRefine(); });
    rm.addEventListener("change", () => { refine.mode = rm.value; showHelp(); applyRefine(); });
    rh.addEventListener("change", () => { refine.hide = rh.checked; applyRefine(); });
    $("#rc").addEventListener("click", () => { clearRefine(); applyRefine(); rq.focus(); });
    showHelp();

    sh.querySelectorAll("[role=tab]").forEach((b) => b.addEventListener("click", () => selectTab(b.dataset.tab)));
    $(".x").addEventListener("click", closePanel);
    box.addEventListener("keydown", (e) => { if (e.key === "Escape") closePanel(); e.stopPropagation(); });

    function selectTab(t) {
      sh.querySelectorAll("[role=tab]").forEach((b) => b.setAttribute("aria-selected", String(b.dataset.tab === t)));
      sh.querySelectorAll("[data-panel]").forEach((p) => (p.hidden = p.dataset.panel !== t));
      if (t === "refine") { applyRefine(); rq.focus(); } else form.focus();
    }
    return { host, box, selectTab, refineInput: rq, status: $("#rs") };
  }

  function setStatus(text, isErr) {
    if (!panel) return;
    panel.status.textContent = text;
    panel.status.classList.toggle("err", !!isErr);
  }
  function openPanel(tab) {
    if (!panel) panel = buildPanel();
    const anchor = document.getElementById(MENU_ID) || document.getElementById(BTN_ID);
    const r = anchor ? anchor.getBoundingClientRect() : { left: 20, bottom: 60, right: 400 };
    panel.host.hidden = false;
    panel.host.style.display = "";
    const w = Math.min(480, window.innerWidth - 16);
    panel.box.style.top = Math.round(r.bottom + 6) + "px";
    panel.box.style.maxHeight = Math.max(240, window.innerHeight - r.bottom - 18) + "px";
    panel.box.style.left = Math.round(Math.max(8, Math.min(r.right - w, window.innerWidth - w - 8))) + "px";
    panel.selectTab(tab || "adv");
  }
  function closePanel() {
    if (!panel) return;
    panel.host.hidden = true;
    panel.host.style.display = "none";
  }
  function togglePanel() {
    if (panel && !panel.host.hidden) closePanel();
    else openPanel((refine.text && "refine") || undefined);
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
    menu.title = "Advanced search and refine";
    menu.setAttribute("aria-label", "Advanced search and refine results");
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
  async function waitForResults(before, cancelled, onTick) {
    const beforeSig = Array.from(before).join(",");
    const t0 = Date.now();
    let lastSig = beforeSig, stableSince = Date.now();
    while (Date.now() - t0 < 20000) {
      await sleep(350);
      if (cancelled()) return false;
      const keys = findRows().map(rowKey);
      const sig = keys.join(",");
      if (sig !== lastSig) { lastSig = sig; stableSince = Date.now(); }
      const stable = Date.now() - stableSince;
      if (sig !== beforeSig && keys.length && stable > 800) break;          // new list settled
      if (noResultsShown() && Date.now() - t0 > 1200) break;              // nothing found
      if (sig === beforeSig && Date.now() - t0 > 4000 && stable > 1500) break; // same list as before
      if (onTick) onTick(Math.min(1, (Date.now() - t0) / 4000));
    }
    return true;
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
      if (!(await waitForResults(before, cancelled, (f) => report(jobId, Object.assign({ progress: pct(i, 0.2 * f) }, meta))))) return;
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
        if (await runInOutlook(pass.fallback) && await waitForResults(before2, cancelled)) {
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
    if (e.altKey && e.shiftKey && (e.key === "R" || e.key === "r")) { e.preventDefault(); openPanel("refine"); }
  }, true);

  // Outlook re-renders often: keep the buttons in place, and re-apply refine to
  // rows that load as the list scrolls.
  const obs = new MutationObserver((muts) => {
    injectButtons();
    if (refine.text && muts.some((m) => !(m.target instanceof Element) || !m.target.closest("#" + HOST_ID))) scheduleRefine();
  });
  obs.observe(document.documentElement, { childList: true, subtree: true });
  injectButtons();
})();

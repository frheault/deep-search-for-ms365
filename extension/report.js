(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const jobId = new URLSearchParams(location.search).get("job");
  // Shown inside the bottom dock of the Outlook tab (iframe): tell the page around us what to do.
  const EMBED = new URLSearchParams(location.search).has("embed");
  const OUTLOOK_ORIGIN_RE = /^https:\/\/outlook\.(office|office365|cloud|live)\.(com|microsoft)$/;
  const DOCK_ORIGIN = (() => {
    try {
      const po = new URLSearchParams(location.search).get("po");
      if (po && OUTLOOK_ORIGIN_RE.test(po)) return po;
      if (document.referrer) {
        const u = new URL(document.referrer);
        if (OUTLOOK_ORIGIN_RE.test(u.origin)) return u.origin;
      }
    } catch (e) { /* ignore */ }
    return "";
  })();
  const toDock = (type) => { if (EMBED && DOCK_ORIGIN) { try { parent.postMessage({ dsDock: true, type }, DOCK_ORIGIN); } catch (e) { /* ignore */ } } };
  if (EMBED) { document.documentElement.classList.add("embedded"); toDock("ready"); }
  // Debug builds only: tell the background logger what this page sees (it ignores this in release builds).
  const DBG = (() => { try { return /DEBUG/.test(chrome.runtime.getManifest().name); } catch (e) { return false; } })();
  const rlog = (ev, data) => { if (DBG) { try { chrome.runtime.sendMessage({ type: "dslog", e: { t: Date.now(), src: "report", ev, data } }); } catch (e) { /* ignore */ } } };
  if (DBG) {
    window.addEventListener("error", (e) => rlog("page.error", { message: e.message, at: (e.filename || "").split("/").pop() + ":" + e.lineno }));
    window.addEventListener("unhandledrejection", (e) => rlog("page.rejection", { reason: String((e.reason && e.reason.message) || e.reason) }));
    rlog("page.start", { embed: EMBED });
  }
  const KEY = "job:" + jobId;
  const openedAt = Date.now();
  let settings = DeepSearch.DEFAULTS;
  let job = null, info = null, scored = [], sort = { key: "score", dir: -1 }, shownDone = false, doneScheduled = false, lastHidden = false;
  const off = new Set(); // search terms switched off in the report (by normalized text)

  // Inside Outlook, "system" theme means Outlook's own theme (passed by the dock as ot=dark|light,
  // and updated live via postMessage when Outlook's theme changes while the dock is open).
  let outlookTheme = new URLSearchParams(location.search).get("ot") || "";
  DSTheme.apply(document.documentElement, { inject: document, selector: ":root",
    system: EMBED ? () => (/^(dark|light)$/.test(outlookTheme) ? outlookTheme : "") : null });
  if (EMBED && DOCK_ORIGIN) {
    window.addEventListener("message", (e) => {
      if (e.origin !== DOCK_ORIGIN || !e.data || e.data.dsDock !== true || e.data.type !== "theme") return;
      if (/^(dark|light)$/.test(e.data.shade || "")) {
        outlookTheme = e.data.shade;
        if ((settings.theme || "system") === "system") document.documentElement.setAttribute("data-theme", outlookTheme);
      }
    });
  }
  const I = DSIcons;
  $("newSearch").innerHTML = I.add + "<span>New search</span>";
  $("settings").innerHTML = I.settings;
  $("refresh").innerHTML = I.history + "<span>Refresh</span>";
  $("csv").innerHTML = I.download + "<span>Export</span>";
  if (DBG) {
    const logBtn = document.createElement("button");
    logBtn.type = "button";
    logBtn.className = "ds-btn";
    logBtn.id = "downloadLog";
    logBtn.title = "Download the debug log for this session (debug builds only).";
    logBtn.innerHTML = I.download + "<span>Debug log</span>";
    logBtn.addEventListener("click", () => {
      chrome.runtime.sendMessage({ type: "downloadDebugLog", jobId }, (res) => {
        if (chrome.runtime.lastError || !res || !res.ok) toast((res && res.error) || "Could not save debug log.");
        else toast("Saved debug log: " + res.filename);
      });
    });
    $("csv").insertAdjacentElement("afterend", logBtn);
  }
  $("save").innerHTML = I.star + "<span>Save search</span>";
  $("legendAttach").innerHTML = I.attach + "in an attachment";
  $("filterIcon").outerHTML = I.filter;
  $("helpSlot").appendChild(DeepSearchForm.helpButton());
  $("settings").addEventListener("click", () => {
    if (chrome.runtime.openOptionsPage) chrome.runtime.openOptionsPage();
    else chrome.runtime.sendMessage({ type: "openOptions" });
  });
  $("focusOutlookBtn").addEventListener("click", () => chrome.runtime.sendMessage({ type: "focusOutlook", jobId }));

  // ---------- messages under the progress bar ----------
  // "tips": how to search better.  "playful": light, original jokes.  "off": status only.
  const TIPS = [
    "Put <code>+</code> before a word that must appear: <code>+invoice</code>",
    "Leave a word out with a minus: <code>-newsletter</code>",
    "Use <code>OR</code> in capitals for either word: <code>q3 OR q4</code>",
    "Quotes find an exact phrase: <code>\"annual review\"</code> (separate multiple with commas or <code>OR</code>)",
    "In Must be exact or Must be similar, commas mean <code>AND</code> and <code>OR</code> means either",
    "Star a search with <b>Save search</b> to pin it at the top of Outlook\u2019s <code>\u25be</code> menu",
    "<code>subject:budget</code> looks only in subject lines",
    "<code>from:marie</code> and <code>to:bob</code> narrow by people",
    "<code>received:\"last week\"</code> limits the date range",
    "<code>hasattachments:yes</code> finds emails with files",
    "Press <code>/</code> on the results page to filter them",
    "Select any result to open the email in Outlook",
    "Misspelled words are matched to the closest common word",
    "Scores weigh exact vs similar words, subject vs preview, and how many times a word appears"
  ];
  const PLAYFUL = [
    "Untangling reply-all chains\u2026", "Politely skipping out-of-office replies\u2026",
    "Looking behind the newsletters\u2026", "Decoding \u201cper my last email\u201d\u2026",
    "Counting attachments twice, to be sure\u2026", "Herding calendar invites\u2026",
    "Sorting the important from the urgent\u2026", "Asking Outlook nicely\u2026",
    "Checking the folder you never open\u2026", "Reading between the subject lines\u2026"
  ];
  const PLAYFUL_WORD = [
    (w) => "Looking for \u201c" + w + "\u201d in all the usual places\u2026",
    (w) => "Trying \u201c" + w + "\u201d with a few creative spellings\u2026",
    (w) => "Asking around about \u201c" + w + "\u201d\u2026"
  ];
  let tipTimer = null, lastTip = "", tipIndex = Math.floor(Math.random() * TIPS.length);
  function esc0(s) { return String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c])); }
  function nextTip() {
    const mode = settings.loadingMessages || "tips";
    let html = "";
    if (mode === "tips") { tipIndex = (tipIndex + 1) % TIPS.length; html = "<b>Tip</b> \u00a0" + TIPS[tipIndex]; }
    else if (mode === "playful") {
      const words = info ? info.terms.map((t) => t.text).filter((w) => w.length >= 4) : [];
      do {
        html = words.length && Math.random() < 0.35
          ? esc0(PLAYFUL_WORD[Math.floor(Math.random() * PLAYFUL_WORD.length)](words[Math.floor(Math.random() * words.length)]))
          : esc0(PLAYFUL[Math.floor(Math.random() * PLAYFUL.length)]);
      } while (html === lastTip);
    }
    lastTip = html;
    const el = $("tip");
    el.classList.add("fade");
    setTimeout(() => { el.innerHTML = html; el.classList.remove("fade"); }, 200);
    $("dockTip").innerHTML = html;
  }
  let tipsRunning = false;
  function startLoading() {
    if (tipsRunning) return;
    tipsRunning = true;
    nextTip();
    tipTimer = setInterval(nextTip, 4000);
    tickTimer = setInterval(() => { if (job && !resultsShown && job.status === "running") renderSteps(); }, 1000);
  }
  function stopLoading() { clearInterval(tipTimer); clearInterval(tickTimer); tipsRunning = false; }
  // Keeps the running pass's timer moving even when Outlook is quiet.
  let tickTimer = null;

  // One line per search pass: done (with count), running, or waiting. Older-mail
  // slices (periods) are grouped into a single line.
  function renderSteps() {
    const passes = job.passes || [];
    const counts = passes.map(() => 0);
    (job.rows || []).forEach((r) => { if (counts[r.pass] != null) counts[r.pass]++; });
    const ended = job.status === "done";
    const info0 = job.passInfo || {};
    // Passes can run in any order: done = reported back, active = the one running now.
    const stateOf = (k) => ended || info0[k] ? "done" : job.phase === "pass" && (job.passIndex || 0) === k ? "active" : "todo";
    const lines = [];
    const runOrder = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, k) => k);
    runOrder.forEach((i) => {
      const p = passes[i];
      if (p.id === "slice") {
        let g = lines[lines.length - 1];
        if (!g || !g.slice) { g = { slice: true, ids: [], count: 0, label: "" }; lines.push(g); }
        g.ids.push(i); g.count += counts[i];
      } else lines.push({ ids: [i], count: counts[i], label: p.label });
    });
    $("steps").innerHTML = lines.map((l) => {
      const states = [];
      l.ids.forEach((k) => states.push(stateOf(k)));
      const state = states.every((x) => x === "done") ? "done" : states.some((x) => x === "active") ? "active" : states.some((x) => x === "done") ? "active" : "todo";
      const label = l.slice
        ? "Split by date" + (state === "active" ? " (" + (states.filter((x) => x === "done").length + 1) + " of " + states.length + ")" : "")
        : l.label;
      const iconHtml = state === "done" ? I.checkCircle : state === "active" ? '<span class="spinner"></span>' : I.circle;
      let count = "";
      if (state !== "todo") {
        const info = job.passInfo || {};
        let seen = 0, skipped = 0, doneN = 0, unsure = 0, unneeded = 0, dupStop = 0;
        l.ids.forEach((k) => {
          if (info[k]) { doneN++; seen += info[k].scanned || 0; if (info[k].skipped) skipped++; if (info[k].unneeded) unneeded++; if (info[k].dupStop) dupStop++; else if (info[k].complete === false) unsure++; }
        });
        const finished = doneN === l.ids.length;
        const already = Math.max(0, seen - l.count);
        if (unneeded && unneeded === doneN && finished) count = "not needed: no search came close to Outlook\u2019s 1,000 limit";
        else if (skipped && skipped === doneN && finished) count = "skipped: Outlook showed no results page";
        else if (state === "active") {
          const secs = job.passStart ? Math.max(0, Math.round((Date.now() - job.passStart) / 1000)) : 0;
          count = l.count + " found so far" + (job.passStart ? " \u00b7 " + secs + " s" : "");
        }
        else if (!seen && !l.count) count = unsure ? "Outlook didn\u2019t answer in time" : "no results";
        else count = l.count + " new" + (already ? " \u00b7 " + already + " already found" : "") +
          (dupStop && finished ? " \u00b7 stopped early: only emails already found" : "");
      }
      return '<li class="' + state + '">' + iconHtml + "<span>" + esc(label) + '</span><span class="count" title="New = emails first found by this pass. Already found = emails Outlook returned again that an earlier pass had listed.">' + count + "</span></li>";
    }).join("") + attachStepHtml(ended);
  }

  // The attachment step: listed once a word needs checking.
  function attachStepHtml(ended) {
    const a = job.attach, active = job.phase === "attach" && job.status === "running";
    if (!active && !a) return "";
    const state = active ? "active" : "done";
    const icon = state === "done" ? I.checkCircle : '<span class="spinner"></span>';
    const count = active ? "checking \u201c" + esc(job.passLabel || "") + "\u201d"
      : a.unsupported ? "skipped: Outlook didn\u2019t answer"
      : Object.keys(a.terms || {}).map((t) => "\u201c" + esc(t) + "\u201d in " + a.terms[t] + " attachment" + (a.terms[t] === 1 ? "" : "s"))
          .concat((a.unknown || []).map((t) => "\u201c" + esc(t) + "\u201d: couldn\u2019t tell")).join(", ");
    return '<li class="' + state + '">' + icon + "<span>Words in attachments</span><span class=\"count\">" + count + "</span></li>";
  }
  const PHASE = {
    start: () => "Getting ready",
    opening: () => "Opening Outlook in a background tab",
    connecting: () => "Connecting to Outlook",
    searching: () => "Outlook is searching",
    pass: (j) => "Step " + ((j.passStep != null ? j.passStep : j.passIndex || 0) + 1) + " of " + (j.passCount || 1) + " \u00b7 " + (j.passLabel || "") +
      " \u00b7 " + (j.count || 0) + " found",
    attach: (j) => "Checking attachments for \u201c" + (j.passLabel || "") + "\u201d \u00b7 " + (j.count || 0) + " found",
    loading: (j) => "Collecting results: " + (j.count || 0) + " emails so far",
    scoring: (j) => "Scoring " + (j.count || 0) + " emails",
    done: (j) => "Done: " + (j.count || 0) + " emails"
  };

  // ---------- rendering ----------
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }
  function renderChips() {
    const q = DeepSearch.buildQuery(job.raw, settings);
    const chips = [];
    info.terms.forEach((t) => chips.push('<span class="tag' + (t.must ? " must" : "") + '" title="' +
      (t.must ? "Must have" : "Search word") + '">' + esc(t.phrase ? "“" + t.text + "”" : t.text) + "</span>"));
    info.nots.forEach((t) => chips.push('<span class="tag not" title="Excluded">' + esc(t.text) + "</span>"));
    q.explain.filter((e) => e.kind === "filter" && !/^from:/i.test(e.text))
      .forEach((e) => chips.push('<span class="tag filter">' + esc(e.text) + "</span>"));
    $("chips").innerHTML = chips.join("");
    document.title = job.raw + " - Deep Search";
    $("queryText").textContent = job.raw;
  }
  function updateLoading() {
    const p = Math.max(2, Math.min(100, Math.round(job.progress || 0)));
    $("fill").style.width = p + "%";
    $("bar").setAttribute("aria-valuenow", String(p));
    const paused = !!(job.outlookHidden && job.status === "running");
    const text = paused ? "Paused: Outlook tab is hidden" : (PHASE[job.phase] || PHASE.start)(job);
    $("dockFill").style.width = p + "%";
    $("dockBar").setAttribute("aria-valuenow", String(p));
    $("dockSub").textContent = text;
    if ($("hiddenNotice")) $("hiddenNotice").hidden = !paused;
    if (!resultsShown) renderSteps();
    renderStepDots();
  }
  // Once results show, the step list is gone: a row of dots in the header keeps the progress in view.
  function renderStepDots() {
    const box = $("stepDots");
    const passes = job.passes || [];
    if (!resultsShown || job.status !== "running" || !passes.length) { box.hidden = true; return; }
    const order = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, i) => i);
    const info = job.passInfo || {};
    const groups = [];
    order.forEach((i) => {
      const last = groups[groups.length - 1];
      if (passes[i].id === "slice" && last && last.slice) last.ids.push(i);
      else groups.push({ slice: passes[i].id === "slice", ids: [i] });
    });
    const stateOf = (g) => g.ids.every((k) => info[k]) ? "done"
      : job.phase === "pass" && g.ids.includes(job.passIndex) ? "active" : g.ids.some((k) => info[k]) ? "active" : "";
    const states = groups.map(stateOf);
    const attaching = job.phase === "attach";
    const cur = attaching ? groups.length : Math.min(groups.length, states.filter((x) => x === "done").length + 1);
    box.innerHTML = states.map((x) => "<i" + (x ? ' class="' + x + '"' : "") + "></i>").join("") +
      "<span>" + (attaching ? "Checking attachments" : "Step " + cur + " of " + groups.length) + "</span>";
    box.title = (PHASE[job.phase] || PHASE.start)(job);
    box.hidden = false;
  }

  function hitsHtml(hits, r) {
    const clip = !!(r && r.attachment);
    const seen = new Set();
    const okGroups = new Set(hits.filter((h) => h.kind).map((h) => h.group));
    return hits.filter((h) => (seen.has(h.term) ? false : seen.add(h.term)))
      .filter((h) => h.kind || !okGroups.has(h.group)) // an OR already satisfied
      .map((h) => {
        const label = h.phrase ? "\u201c" + h.term + "\u201d" : h.term;
        if (h.kind) {
          return '<span class="hit ' + h.kind + (off.has(h.norm) ? " off" : "") + '" title="' +
            esc((h.phrase ? "Exact phrase, " : "") + DeepScore.KIND_LABEL[h.kind]) +
            (h.count > 1 ? ", " + h.count + " times" : "") + (off.has(h.norm) ? " (switched off)" : "") + '">' + esc(label) + "</span>";
        }
        if (h.attach) {
          return '<span class="hit attach" title="In an attachment: Outlook found this in one of the email\u2019s attachments.">' + I.attach + esc(label) + "</span>";
        }
        if (h.phrase) {
          return '<span class="hit miss" title="Exact phrase not shown in the sender, subject or preview (may be further down the email body, or not present).">' + esc(label) + " (not shown)</span>";
        }
        return clip
          ? '<span class="hit miss clip" title="Not in the sender, subject or preview. This email has an attachment: the word may be in it (or further down the email).">' + I.attach + esc(label) + "?</span>"
          : '<span class="hit miss" title="Not in the sender, subject or preview. It may be further down the email, so it counts for little.">' + esc(label) + "?</span>";
      }).join("");
  }
  // Attachment, unread, flagged and important filters. Outlook applies the ones typed in the search;
  // these also work on the results page. A plain-word retry ignores them, so those emails are checked
  // here against the filters in the search and hidden when they don't match (with a way to show them).
  const FLAG_KEYS = ["attachment", "unread", "flagged", "important"];
  const FLAG_TOKEN = { attachment: "hasattachments:yes", unread: "isread:no", flagged: "isflagged:yes", important: "importance:high" };
  let flagsFor = null;      // the job whose form filters were ticked here
  let lastMismatch = -1;    // plain-word emails hidden for not matching the filters
  let hidWhyOpen = false;   // the "N hidden" list is open
  let msgsOpen = false;     // folded notes are shown
  // Your own display name: read from Outlook's account button by the search; otherwise the sender of
  // the emails found in Sent items (most common one).
  const nameKey = (s) => fold(s).replace(/[^\p{L}\p{N}]+/gu, " ").trim().split(" ").filter(Boolean).sort().join(" ");
  const sameName = (a, b) => !!a && !!b && nameKey(a) === nameKey(b); // "Doe, Jane" = "Jane Doe"
  function myName() {
    if (job && job.me) return job.me;
    const n = new Map();
    scored.forEach((r) => { if (r.from && /sent|envoy/i.test(r.folder || "")) n.set(r.from, (n.get(r.from) || 0) + 1); });
    let best = null, c = 0;
    n.forEach((v, k) => { if (v > c) { best = k; c = v; } });
    return best;
  }
  let lastFlagHidden = -1;  // how many emails the filters hide, to refresh the notes when it changes
  const FLAG_NAME = { attachment: "no attachment", unread: "not unread", flagged: "not flagged", important: "not important" };
  function queryFlags() {
    const raw = String((job && job.raw) || "");
    if (/\bOR\b|\bNOT\b|\|\|/.test(raw)) return {}; // a filter inside OR / NOT isn't required: don't guess
    const on = (re) => new RegExp("(?:^|[\\s(+])" + re, "i").test(raw);
    const f = {};
    if (on("hasattachments?\\s*:\\s*(?:yes|true)\\b")) f.attachment = true;
    if (on("isread\\s*:\\s*(?:no|false)\\b")) f.unread = true;
    if (on("isflagged\\s*:\\s*(?:yes|true)\\b")) f.flagged = true;
    if (on("importance\\s*:\\s*high\\b")) f.important = true;
    return f;
  }
  // A row without the property (an older saved row) is unknown, and is never hidden for it.
  const lacks = (r, k) => r[k] === false;
  const fold = (t) => String(t || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  // From/To in the search. A plain-word retry drops them, so the sender of those emails is checked
  // here (it is in every row). To isn't shown in Outlook's list, so it can't be checked.
  function personFilters() {
    const raw = String((job && job.raw) || "");
    const out = { from: [], notFrom: [], to: [] };
    const re = /(^|[\s(])([-+]?)(from|to)\s*:\s*("([^"]*)"|[^\s()]+)/gi;
    let m;
    while ((m = re.exec(raw))) {
      const v = fold(m[5] != null ? m[5] : m[4]).trim();
      if (!v) continue;
      if (m[3].toLowerCase() === "to") { if (m[2] !== "-") out.to.push(v); }
      else (m[2] === "-" ? out.notFrom : out.from).push(v);
    }
    return out;
  }
  // true: the row's sender doesn't match the From filter. An address can't be checked against a name.
  function notFromWanted(r, pf) {
    const who = fold(r.from);
    if (!who) return false;
    const names = (list) => list.filter((v) => !v.includes("@"));
    if (names(pf.notFrom).some((v) => who.includes(v))) return true;
    const want = names(pf.from);
    return want.length > 0 && want.length === pf.from.length && !want.some((v) => who.includes(v));
  }
  // "Did you mean": a word that appears as typed in the results is a real word here (a name, a project),
  // so the suggestion is dropped and no longer counted.
  let liveSugg = null, liveSuggSig = null;
  function syncSuggestions() {
    const all = (job && job.suggestions) || [];
    const texts = scored.map((r) => fold([r.subject, r.preview, r.from].join(" ")));
    const esc2 = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const keep = all.filter((s) => {
      const re = new RegExp("(^|[^\\p{L}\\p{N}])" + esc2(fold(s.word)) + "($|[^\\p{L}\\p{N}])", "u");
      return !texts.some((t) => re.test(t));
    });
    const sig = keep.map((s) => s.word).join("|");
    if (sig === liveSuggSig) return false;
    const changed = liveSuggSig !== null || keep.length !== all.length;
    liveSugg = keep; liveSuggSig = sig;
    if (!changed) return false;
    info = DeepScore.extractTerms(job.raw, settings, keep);
    rescoreAll();
    return true;
  }

  let lastRenderedList = [];
  function renderTable() {
    pending = 0;
    $("pill").hidden = true;
    const f = $("filter").value.trim();
    const m = DeepSearch.makeMatcher(f, "fuzzy");
    const ai = activeInfo();
    const folderScope = $("folderFilter").value || "all";
    const keptLocal = scored.filter((r) => DeepScore.passesLocal(r, ai));
    const keptNot = keptLocal.filter((r) => !DeepScore.hasExcluded(r, ai));
    const kept = keptNot.filter((r) => DeepSearch.matchesFolderScope(r, folderScope));
    let list = kept.filter((r) => m.test([r.from, r.subject, r.preview, r.text].join(" ")));
    const textHidden = kept.length - list.length;
    // The form's filters arrive ticked (the search ran without them); the user can untick them any time.
    const flagsKey = job && job.id ? job.id + ":" + (job.formAt || 0) : null;
    if (flagsKey && flagsFor !== flagsKey) {
      flagsFor = flagsKey;
      const jf = job.form || {};
      const want = { attachment: jf.attachments, unread: jf.unread, flagged: jf.flagged, important: jf.important };
      FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = !!want[k]; });
      $("includeAttach").checked = jf.inAttach !== false;
    }
    const qf = Object.keys(queryFlags());
    // Filters already in the search: every email from Outlook has them, so say so instead of looking unticked.
    FLAG_KEYS.forEach((k) => {
      const lab = $("flag_" + k).parentElement, on = qf.includes(k);
      lab.classList.toggle("required", on);
      lab.title = on ? "Already part of your search: Outlook only returned emails with this." : (lab.dataset.tip || "");
    });
    // Compute plain-word filter mismatches BEFORE applying user Only-show checkboxes, so toggling
    // Has attachment / Unread / etc. doesn't make the plain-word mismatch counter jump.
    const showMismatch = $("showMismatch").checked;
    const pf = personFilters();
    const badFrom = (r) => r.fallback && notFromWanted(r, pf);
    const mismatch = list.filter((r) => r.fallback && (qf.some((k) => lacks(r, k)) || notFromWanted(r, pf)));
    if (mismatch.length !== lastMismatch) { lastMismatch = mismatch.length; renderMessages(); }
    const why = qf.filter((k) => mismatch.some((r) => lacks(r, k))).map((k) => FLAG_NAME[k]);
    if (mismatch.some(badFrom)) why.push(pf.from.length ? "not from " + pf.from.join(" or ") : "from " + pf.notFrom.join(" or "));
    const hasWords = !!(ai.terms && ai.terms.length);
    // Emails whose words are only in attachments (see below). Whether their box shows is decided
    // before the plain-word rows are dropped, so ticking one box never makes the other appear or go.
    const attachOnly = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => h.kind) && (r.hits.some((h) => h.attach) || !!r.attachment);
    if (!showMismatch && mismatch.length) { const drop = new Set(mismatch); list = list.filter((r) => !drop.has(r)); }
    $("mismatchWrap").hidden = !mismatch.length;
    // Same words ticked or not: the line must not change length (and wrap) when toggled.
    $("mismatchText").textContent = "Show " + mismatch.length + " plain-word email" + (mismatch.length === 1 ? "" : "s") +
      " not matching your filters (" + why.join(", ") + ")";
    const userFlags = FLAG_KEYS.filter((k) => $("flag_" + k).checked);
    const beforeFlags = list.length;
    if (userFlags.length) list = list.filter((r) => !userFlags.some((k) => lacks(r, k)));
    const flagHidden = beforeFlags - list.length;
    if (flagHidden !== lastFlagHidden) { lastFlagHidden = flagHidden; renderMessages(); }
    const unseen = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => h.kind || h.attach) && !r.attachment;
    const unseenN = list.filter(unseen).length;
    // Emails where none of your words shows anywhere are Outlook matching loosely: left out,
    // unless that is every email (then there would be nothing to show at all).
    const showUnseen = unseenN > 0 && unseenN === list.length;
    if (!showUnseen) list = list.filter((r) => !unseen(r));
    const unseenHidden = showUnseen ? 0 : unseenN;
    // Emails whose words are only in attachments: kept, with a way to hide them.
    // Counted after the plain-word rows that don't match your filters are left out, so the number
    // is what ticking the box actually adds.
    const attachN = list.filter(attachOnly).length;
    const inclAttach = $("includeAttach").checked;
    $("attachOnlyWrap").hidden = !attachN;
    $("attachOnlyText").textContent = "Include " + attachN + " found in attachments";
    if (!inclAttach) list = list.filter((r) => !attachOnly(r));
    const attachHidden = inclAttach ? 0 : attachN;
    $("flagbar").hidden = !scored.length;
    const greyCount = list.filter((r) => r.grey).length;
    if ($("hideGrey").checked) list = list.filter((r) => !r.grey);
    const k = sort.key, d = sort.dir;
    list.sort((a, b) => {
      if (k === "score") return d * ((a.sortScore != null ? a.sortScore : a.score) - (b.sortScore != null ? b.sortScore : b.score)) || a.index - b.index;
      if (k === "date") {
        // Real dates when known; otherwise Outlook's own order (newest first).
        if (a.ts && b.ts && a.ts !== b.ts) return d * (a.ts - b.ts);
        return -d * (a.index - b.index);
      }
      if (k === "pass") return d * ((a.pass || 0) - (b.pass || 0)) || b.score - a.score;
      if (k === "occ") return d * ((a.occ || 0) - (b.occ || 0)) || b.score - a.score;
      return d * String(a[k] || "").localeCompare(String(b[k] || ""), undefined, { sensitivity: "base" });
    });
    lastRenderedList = list.slice();
    document.querySelectorAll("th[data-sort]").forEach((th) =>
      th.setAttribute("aria-sort", th.dataset.sort === k ? (d > 0 ? "ascending" : "descending") : "none"));
    syncSortMenu();
    renderTermChips();
    // Your own name (the sender of what is in Sent items) shows as "Me".
    const meName = myName();
    // Sorted by best match: a divider marks where the weaker matches start.
    const WEAK = 25; // red scores
    const byScore = k === "score" && d < 0;
    const firstWeak = byScore ? list.findIndex((r) => (Number(r.score) || 0) < WEAK) : -1;
    const weakN = firstWeak > 0 ? list.length - firstWeak : 0;
    $("tbody").innerHTML = list.map((r, idx) => {
      const weak = weakN && idx >= firstWeak;
      const divider = weakN && idx === firstWeak
        ? '<tr class="divider" aria-hidden="true"><td colspan="7">Weaker matches (' + weakN + "): few or none of your words show</td></tr>" : "";
      const icons = (r.attachment ? I.attach.replace('class="ic"', 'class="ic" role="img" aria-label="Has attachment"') : "") +
        (r.flagged ? I.flag.replace('class="ic"', 'class="ic flag" role="img" aria-label="Flagged"') : "");
      const cls = [r.unread ? "unread" : "", fresh.has(r.key) ? "fresh" : "", r.grey ? "grey" : "", r.gone ? "gone" : "", weak ? "weak" : ""].filter(Boolean).join(" ");
      const when = (t) => (t ? new Date(t).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "");
      const badge = r.isNew ? '<span class="badge new" title="Not in this search\u2019s results on ' + esc(when(r.newSince)) + '">New</span>' : "";
      const p = (job.passes || [])[r.pass] || {};
      const scoreNum = Math.max(0, Math.min(100, Number(r.score) || 0));
      const occNum = Math.max(0, Number(r.occ) || 0);
      const passNum = Math.max(0, Number(r.pass) || 0);
      const band = scoreNum >= 75 ? " s4" : scoreNum >= 50 ? " s3" : scoreNum >= 25 ? " s2" : " s1";
      const isMe = meName && sameName(r.from, meName);
      return divider + '<tr tabindex="0" data-key="' + esc(r.key) + '"' + (cls ? ' class="' + cls + '"' : "") + ">" +
        '<td class="num"><div class="score' + band + '"><span class="meter"><i style="width:' + scoreNum + '%"></i></span>' + scoreNum + "</div></td>" +
        '<td class="date" data-ts="' + esc(r.ts || "") + '" title="' + esc(r.ts ? new Date(r.ts).toLocaleString() : r.date) + '">' + esc(fmtDate(r)) + "</td>" +
        '<td class="from" title="' + esc(r.from) + (isMe ? " (you)" : "") + '">' + (isMe ? '<span class="me">Me</span>' : DeepScore.highlight(r.from, ai)) + "</td>" +
        '<td><span class="subj">' + badge + '<span class="subjtext">' + DeepScore.highlight(r.subject || "(no subject)", ai) + "</span>" +
        icons + "</span>" +
        '<span class="prev">' + DeepScore.highlight(r.preview || (r.subject ? "" : r.text), ai) + "</span></td>" +
        '<td><div class="hits">' + hitsHtml(r.hits, r) + "</div></td>" +
        '<td class="num occ">' + occNum + "</td>" +
        '<td class="pass-col">' + (r.gone
          ? '<span class="pass gone" title="Matched on ' + esc(when(r.cachedAt)) + ', but Outlook did not return it this time: deleted, moved, or no longer matching.">Not found now</span>'
          : r.cached === "related" && !r.confirmed
          ? '<span class="pass cachedp" title="Known to match every part of this search from earlier searches. Waiting for Outlook to confirm.">Related search</span>'
          : r.cached === "earlier" && !r.confirmed
          ? '<span class="pass cachedp" title="From this search on ' + esc(when(r.cachedAt)) + '. Waiting for Outlook to confirm.">Earlier search</span>'
          : attachOnly(r)
          ? '<span class="pass attachp" title="' + (r.hits.some((h) => h.attach)
              ? "Your words are not in this email\u2019s text: Outlook found them in its attachment."
              : "Your words don\u2019t show in the sender, subject or preview, and the email has an attachment: they are most likely in the attachment.") +
            '">' + I.attach + "In attachment</span>"
          : r.fallback
          ? '<span class="pass warn" title="Found by retrying as plain words: this search\u2019s filters (people, dates, categories\u2026) were not applied to this email. Check it.">' + I.warning + "Plain words</span>"
          : '<span class="pass p' + passNum + '" title="' + esc(p.label || "") + '">' + esc(passLabel(p, r)) + "</span>") +
        '<span class="openhint" title="Open in Outlook">' + I.open + "</span></td>" +
        "</tr>";
    }).join("");
    $("empty").hidden = list.length > 0;
    // A search made only of filters (no words) should not tell people to remove words.
    const filterOnly = job.raw && String(job.raw).trim().split(/\s+/).every((t) => /^[-+]?\w+:/.test(t));
    $("empty").textContent = filterOnly ? "No emails match these filters." : "No emails match. Try fewer must-have words, or check the From and date filters.";
    const secs = job.finished && job.started ? ((job.finished - job.started) / 1000).toFixed(1) : null;
    const hiddenLocal = scored.length - keptLocal.length;
    const hiddenExcluded = keptLocal.length - keptNot.length;
    const hiddenFolder = keptNot.length - kept.length;
    const shownN = list.filter((r) => !r.gone).length, allN = scored.filter((r) => !r.gone).length;
    // "3 of 51 shown", with what hides the rest behind a toggle.
    const hidList = [];
    const add = (n, t) => { if (n > 0) hidList.push("<li>" + n + " " + t + "</li>"); };
    add(hiddenLocal, "without \u201c" + esc((info.locals || []).map((l) => l.text).join("\u201d, \u201c")) + "\u201d");
    add(hiddenExcluded, "containing excluded \u201c" + esc((info.nots || []).map((n) => n.text).join("\u201d, \u201c")) + "\u201d");
    add(hiddenFolder, "outside the chosen folders");
    add(textHidden, "not matching the filter box");
    add(flagHidden, "hidden by Only show");
    add(unseenHidden, "with none of your words visible (most likely Outlook matching loosely)");
    add(attachHidden, "with the words only in attachments");
    add(mismatch.length && !showMismatch ? mismatch.length : 0, "plain-word emails not matching your filters");
    add($("hideGrey").checked ? greyCount : 0, "greyed (their only words are switched off)");
    const hiddenN = allN - shownN;
    const head = hiddenN > 0
      ? "<b>" + shownN + "</b> of " + allN + " shown" + (job.status === "running" ? " so far" : "")
      : allN + " email" + (allN === 1 ? "" : "s") + (job.status === "running" ? " so far" : "");
    $("summary").innerHTML = head +
      (hiddenN > 0 && hidList.length ? ' <details class="hidwhy"' + (hidWhyOpen ? " open" : "") + "><summary>" + hiddenN + " hidden \u25be</summary><ul>" + hidList.join("") + "</ul></details>" : "") +
      (scored.some((r) => r.isNew) ? " <span>\u00b7 " + scored.filter((r) => r.isNew).length + " new</span>" : "") +
      (scored.some((r) => r.gone) ? " <span>\u00b7 " + scored.filter((r) => r.gone).length + " no longer found</span>" : "") +
      (greyCount && !$("hideGrey").checked ? " <span>\u00b7 " + greyCount + " greyed</span>" : "") +
      (secs ? " <span>\u00b7 " + secs + " s</span>" : "");
    const hw = $("summary").querySelector(".hidwhy");
    if (hw) hw.addEventListener("toggle", () => { hidWhyOpen = hw.open; });
    syncFiltersDrawer();
    renderQcStats(kept.filter((r) => !r.gone).length);
  }
  function renderQcStats(resultCount) {
    if (!job || job.status !== "done") { $("qcStats").textContent = ""; return; }
    const st = job.stats || {};
    const searches = st.searchesRun || (job.passes ? job.passes.length : 0);
    const covered = Math.max(st.emailsScanned || 0, scored.length);
    const cached = st.cachedCount || 0;
    const secs = job.finished && job.started ? ((job.finished - job.started) / 1000).toFixed(1) : "0.0";
    $("qcStats").textContent =
      resultCount + (resultCount === 1 ? " result" : " results") + " found over " +
      searches + (searches === 1 ? " search" : " searches") + " covering " +
      covered + (covered === 1 ? " email" : " emails") + " (" + cached + " were cached) in " + secs + " seconds";
  }
  const PASS_SHORT = { quoted: "Exact (quoted)", exact: "Exact", unquoted: "Exact (unquoted)", forms: "Word forms", typos: "Typo", any: "Any word", slice: "Split by date" };
  function passLabel(p, r) {
    if (p.id === "typos" && r && Array.isArray(r.hits)) {
      const typoHit = r.hits.find((h) => (h.kind === "fuzzy" || h.kind === "fix") && h.matched);
      if (typoHit) return "Typo: " + typoHit.matched;
    }
    return PASS_SHORT[p.id] || p.label || "";
  }
  const DF_TIME = new Intl.DateTimeFormat(undefined, { hour: "numeric", minute: "2-digit" });
  const DF_DAY = new Intl.DateTimeFormat(undefined, { month: "short", day: "numeric" });
  const DF_FULL = new Intl.DateTimeFormat(undefined, { year: "numeric", month: "short", day: "numeric" });
  function fmtDate(r) {
    if (!r.ts) return r.date || "";
    const d = new Date(r.ts), now = new Date();
    if (d.toDateString() === now.toDateString()) return DF_TIME.format(d);
    if (d.getFullYear() === now.getFullYear()) return DF_DAY.format(d);
    return DF_FULL.format(d);
  }
  const byKey = new Map();
  const fresh = new Set();
  let pending = 0, resultsShown = false, lastFallbacks = 0;

  // The query as currently counted: terms switched off are left out.
  function activeInfo() {
    if (!off.size) return info;
    return { terms: info.terms.filter((t) => !off.has(t.norm)), nots: info.nots,
      locals: (info.locals || []).filter((l) => !off.has(l.norm)) };
  }
  // Score a row with all terms (to know what it matched) and with the active terms (for the score).
  // A row is greyed when, among the words we can see, it matched only terms that are switched off.
  function computeRow(sr) {
    const passId = ((job.passes || [])[sr.pass] || {}).id;
    const full = DeepScore.scoreRow(sr, info, passId);
    const act = off.size ? DeepScore.scoreRow(sr, activeInfo(), passId) : full;
    sr.score = act.score;
    sr.sortScore = act.sortScore;
    sr.occ = act.occ;
    sr.hits = full.hits;
    sr.grey = !!off.size && full.hits.some((h) => h.kind && off.has(h.norm)) && !full.hits.some((h) => h.kind && !off.has(h.norm));
    return sr;
  }
  function rescoreAll() { scored.forEach(computeRow); }

  // Score rows we haven't seen yet; returns { changed, added } where `added` is truly new rows.
  function absorbRows() {
    let changed = 0, added = 0;
    const live = new Set();
    (job.rows || []).forEach((r, index) => {
      live.add(r.key);
      const ex = byKey.get(r.key);
      if (ex) {
        // Same email, new state (confirmed by this run, no longer found, marked new...).
        if (ex.cached !== r.cached || ex.confirmed !== r.confirmed || ex.gone !== r.gone || ex.isNew !== r.isNew || ex.pass !== r.pass ||
            String(ex.attachTerms || "") !== String(r.attachTerms || "")) {
          Object.assign(ex, r);
          computeRow(ex);
          changed++;
        }
        return;
      }
      const sr = computeRow(Object.assign({ index }, r));
      byKey.set(r.key, sr);
      scored.push(sr);
      if (resultsShown) fresh.add(r.key);
      changed++;
      added++;
    });
    if (scored.length > live.size) {
      for (let i = scored.length - 1; i >= 0; i--) {
        if (!live.has(scored[i].key)) { byKey.delete(scored[i].key); scored.splice(i, 1); changed++; }
      }
    }
    if (changed && syncSuggestions()) { changed++; if (resultsShown) { renderMessages(); renderChips(); } }
    return { changed, added };
  }
  let hoverUntil = 0;
  document.addEventListener("mousemove", (e) => {
    if (e.target.closest && e.target.closest("#tbody")) hoverUntil = Date.now() + 1500;
  });
  function userIsReading() {
    return window.scrollY > 40 || Date.now() < hoverUntil || document.activeElement === $("filter") ||
      (document.activeElement && document.activeElement.closest && document.activeElement.closest("#tbody"));
  }
  function refresh(force) {
    const { changed, added } = absorbRows();
    if (!resultsShown || (!changed && !force)) return;
    if (!force && userIsReading()) {
      // Don't move rows under the reader: offer the new ones instead.
      if (added > 0) {
        pending += added;
        $("pill").innerHTML = I.arrowUp + "<span>" + pending + " new result" + (pending > 1 ? "s" : "") + "</span>";
        $("pill").hidden = false;
      }
      return;
    }
    renderTable();
    setTimeout(() => { fresh.clear(); }, 2500);
  }
  $("pill").addEventListener("click", () => {
    pending = 0;
    $("pill").hidden = true;
    window.scrollTo({ top: 0, behavior: "smooth" });
    renderTable();
    setTimeout(() => fresh.clear(), 2500);
  });
  function showResults() {
    if (!resultsShown) {
      absorbRows(); // first batch: not "new"
      resultsShown = true;
      $("loading").hidden = true;
      $("results").hidden = false;
    }
    renderMessages();
    absorbRows();
    renderTable();
    if (job.status === "done") finishDock();
    else { $("dock").hidden = false; $("dock").classList.remove("out"); }
  }
  // Notes above the table: "did you mean", syntax fallback, Outlook's result limit.
  function renderMessages() {
    const msgs = [];
    if (job.outlookHidden && job.status === "running") {
      msgs.push(I.warning + '<span><b>Paused:</b> Your browser pauses Outlook when its tab is hidden or covered.' +
        (EMBED ? " It continues when you come back to this tab." : ' <button type="button" class="linkbtn" id="focusOutlookMsg">Show Outlook to continue</button>') + "</span>");
    }
    const sugg = liveSugg || job.suggestions || [];
    if (sugg.length) {
      msgs.push(I.info + "<span>Did you mean " + sugg.map((x) => "<b>" + esc(x.fix) + "</b> for \u201c" + esc(x.word) + "\u201d").join(", ") +
        "? Emails with that spelling are included and ranked near the top.</span>");
    }
    if (job.status === "done" && job.reusedAt && job.finished && job.reusedAt > job.finished) {
      msgs.push(I.history + "<span>Shown again from your search at " + esc(new Date(job.finished).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" })) +
        '. <button type="button" class="linkbtn" id="refreshMsg">Search Outlook again</button></span>');
    }
    // Remembered emails shown while Outlook is searched; gone once Outlook has confirmed them all.
    const unconfirmed = scored.filter((r) => r.cached && !r.confirmed && !r.gone).length;
    if (job.cache && (job.cache.earlier || job.cache.related) && job.status !== "done" && (unconfirmed || !scored.length)) {
      msgs.push(I.history + "<span><b>Saved results.</b> Showing " + (job.cache.earlier + job.cache.related) + " emails remembered from earlier searches" +
        (job.cache.priorAt ? " (last run " + esc(new Date(job.cache.priorAt).toLocaleString()) + ")" : "") +
        (job.cache.since
          ? "; checking Outlook only for mail received since the last search (" + esc(new Date(job.cache.since).toLocaleDateString()) + "). Press Refresh to search the whole mailbox again."
          : "; searching the whole mailbox again to confirm them.") + "</span>");
    }
    if (job.status === "done" && job.cache && job.cache.prior) {
      const nNew = scored.filter((r) => r.isNew).length, nGone = scored.filter((r) => r.gone).length;
      msgs.push(I.history + "<span>Compared with this search on " + esc(new Date(job.cache.priorAt).toLocaleString()) + ": <b>" +
        nNew + " new</b>" + (nGone ? ", " + nGone + " no longer found" : "") + ".</span>");
    }
    if (job.outlookCorrected && !scored.length) {
      msgs.push(I.warning + "<span>Outlook found nothing for what you typed and offered results for <b>\u201c" + esc(job.outlookCorrected) +
        "\u201d</b> instead. Those are not shown, because they are not matches for your words.</span>");
    }
    if (job.fallbacks && job.fallbacks.length) {
      const names = job.fallbacks.map((i) => ((job.passes || [])[i] || {}).label).filter(Boolean);
      const pf = personFilters();
      const people = (pf.from.length || pf.notFrom.length ? ["From"] : []).concat(pf.to.length ? ["To"] : []);
      const allFallback = scored.length > 0 && scored.every((r) => r.fallback);
      const scopeText = allFallback && (job.passes || []).length > 1
        ? "any of your search steps"
        : "<b>" + esc(names.join(", ")) + "</b>";
      msgs.push(I.warning + "<span>No email matched everything for " + scopeText +
        ", so it was retried as plain words, which ignores " + (people.length ? people.join(" and ") + " and other filters" : "filters") + ". " +
        (lastMismatch > 0 && !$("showMismatch").checked ? lastMismatch + " of those emails don\u2019t match your filters and are hidden. " : "") +
        (pf.to.length ? "To can\u2019t be checked here: rows marked <b>Plain words</b> may not be to " + esc(pf.to.join(" or ")) + "." : "Rows found this way are marked <b>Plain words</b>.") + "</span>");
    }
    if (info.locals && info.locals.length) {
      msgs.push(I.info + "<span>Outlook can't search inside words, so emails without <b>" + esc(info.locals.map((l) => l.text).join(", ")) +
        "</b> in the sender, subject or preview are hidden here.</span>");
    }
    if (job.status === "done" && job.stoppedByUser) {
      const ran = Object.keys(job.passInfo || {}).length, all = (job.passes || []).length;
      msgs.push(I.warning + "<span>You stopped the search" + (all ? " after step " + Math.max(1, ran) + " of " + all : "") +
        ', so some matches may be missing. <button type="button" class="linkbtn" id="refreshMsg">Finish the search</button></span>');
    }
    const wantFlags = FLAG_KEYS.filter((k) => $("flag_" + k).checked);
    if (job.status === "done" && (job.truncated || (!job.history && scored.length >= 250))) {
      const ours = job.truncated && (job.max || 0) < 1000;
      const head = job.truncated
        ? (ours ? "The search stopped at your limit of " + job.max + " emails (\u201cCollect up to\u201d in Settings), so some matches may be missing."
                : "The search stopped at " + job.max + " emails, so some matches may be missing.")
        : "Outlook returns about 1,000 results per search at most, so older emails may be missing.";
      const btns = [];
      if (job.truncated && wantFlags.length && lastFlagHidden > 0) {
        btns.push('<button type="button" class="linkbtn" id="redoFilters">Search again with your filters sent to Outlook</button> (quick: ' +
          lastFlagHidden + " of the emails collected don\u2019t match them)");
      }
      if (!job.history) btns.push('<button type="button" class="linkbtn" id="digOlder">Search again split by date</button> (slower: one search per year, quarter or month)');
      msgs.push(I.history + "<span>" + head + (btns.length ? " " + btns.join(". Or ") + "." : "") + "</span>");
    }
    const kind = (m) => (m.startsWith(I.warning) ? "warn" : "info");
    const order = msgs.map((_, i) => i).sort((a, b) => (kind(msgs[a]) === "warn" ? 0 : 1) - (kind(msgs[b]) === "warn" ? 0 : 1) || a - b);
    const keep = Math.max(1, order.filter((i) => kind(msgs[i]) === "warn").length);
    const folded = order.length - keep;
    $("dym").innerHTML = order.map((i, n) => '<div class="msg ' + kind(msgs[i]) + (n >= keep ? " more" : "") + '">' + msgs[i] + "</div>").join("") +
      (folded ? '<div><button type="button" class="linkbtn msgmore" id="msgMore">' + (msgsOpen ? "Fewer notes \u25b4" : folded + " more note" + (folded === 1 ? "" : "s") + " \u25be") + "</button></div>" : "");
    $("dym").classList.toggle("open", msgsOpen);
    $("dym").hidden = !msgs.length;
    const mm = $("msgMore");
    if (mm) mm.addEventListener("click", () => { msgsOpen = !msgsOpen; renderMessages(); });
    const dig = $("digOlder");
    if (dig) dig.addEventListener("click", () => newSearch(job.raw, { history: true, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null }));
    const rm = $("refreshMsg");
    if (rm) rm.addEventListener("click", () => $("refresh").click());
    const rf = $("redoFilters");
    if (rf) rf.addEventListener("click", () => {
      const have = String(job.raw || "");
      const add = wantFlags.map((k) => FLAG_TOKEN[k]).filter((t) => !have.includes(t));
      newSearch((have + " " + add.join(" ")).trim(), { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, force: true });
    });
    const fo = $("focusOutlookMsg");
    if (fo) fo.addEventListener("click", () => chrome.runtime.sendMessage({ type: "focusOutlook", jobId }));
  }
  function finishDock() {
    toDock("expand"); // results are in: make sure a collapsed dock opens again
    renderMessages();
    stopLoading();
    clearInterval(watchdogTimer);
    shownDone = true;
    $("note").textContent = (job.truncated ? "Stopped at " + job.max + " emails (change the limit in Settings). " : "") +
      (job.stoppedByUser ? "Stopped early from the Outlook tab. " : "") +
      "Score = how well each search word matches (exact beats other forms, typos and part-of-word), where it appears (subject, then sender, then preview), and how often. Words you can see count fully; a word that doesn't show (marked with ?) may be in the rest of the email and counts for little. Previews are the short excerpt (about 200 characters) that Outlook shows in its own list, not the full email: open the email to read the rest.";
    $("dockTip").textContent = "";
    const ran = Object.keys(job.passInfo || {}).length;
    $("dockSub").textContent = job.stoppedByUser
      ? "Stopped after step " + Math.max(1, ran || (job.passStep || 0) + 1) + " of " + (job.passCount || (job.passes || []).length || 1) + " \u00b7 " + scored.length + " emails. Refresh to finish the search."
      : "Search complete \u00b7 " + scored.length + " emails";
    $("dock").classList.add("finished");
    $("dockFill").style.width = "100%";
    setTimeout(() => $("dock").classList.add("out"), 2500);
    setTimeout(() => { $("dock").hidden = true; }, 3000);
  }
  function showError(text) {
    stopLoading();
    clearInterval(watchdogTimer);
    $("loading").hidden = true;
    $("results").hidden = true;
    $("error").hidden = false;
    $("errorText").textContent = text;
  }
  const SHOW_AFTER_MS = 5000;
  let showTimer = null;
  let lastLogged = "";
  function onJob(j) {
    if (!j) return;
    const sig = [j.status, j.phase, j.passIndex, j.progress, j.count].join("|");
    if (DBG && sig !== lastLogged) { lastLogged = sig; rlog("onJob", { status: j.status, phase: j.phase, pass: j.passIndex, progress: j.progress, count: j.count, cancelled: j.cancelled }); }
    job = j;
    syncOpenable();
    if (!info) {
      info = DeepScore.extractTerms(job.raw, settings, job.suggestions);
      if (job.folder) $("folderFilter").value = job.folder;
      renderChips();
      renderSave();
    }
    if (job.status === "error" && !resultsShown) return showError(job.error || "Something went wrong.");
    if (!shownDone) updateLoading();
    if (resultsShown) {
      refresh(false);
      const fb = (job.fallbacks || []).length;
      const hid = !!(job.outlookHidden && job.status === "running");
      if (fb !== lastFallbacks || hid !== lastHidden) { lastFallbacks = fb; lastHidden = hid; renderMessages(); }
      if (job.status === "done") renderMessages();
      if (job.status === "done" && !doneScheduled) { doneScheduled = true; renderTable(); finishDock(); }
      else if (job.status === "error") { toast(job.error || "The search stopped early."); finishDock(); }
      return;
    }
    const hasRows = (job.rows || []).length > 0;
    if (job.status === "done" && !doneScheduled) {
      doneScheduled = true;
      if (showTimer) { clearTimeout(showTimer); showTimer = null; }
      // Let the bar reach 100% before swapping in the table.
      setTimeout(showResults, Math.max(500, 1400 - (Date.now() - openedAt)));
      return;
    }
    // Remembered results: show them at once.
    if (hasRows && job.cache && (job.cache.earlier || job.cache.related) && !showTimer) {
      showTimer = setTimeout(showResults, 0);
      return;
    }
    // Otherwise show what we have after 5 seconds; keep adding as more arrive.
    if (hasRows && !showTimer) {
      const wait = Math.max(0, SHOW_AFTER_MS - (Date.now() - Math.min(openedAt, job.started || openedAt)));
      showTimer = setTimeout(showResults, wait);
    }
  }

  // ---------- actions ----------
  let toastTimer;
  function toast(t) {
    $("toast").textContent = t;
    $("toast").hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => ($("toast").hidden = true), 3200);
  }
  // Opening an email drives the Outlook tab, which would break a search still running in it:
  // results can only be opened once the search has finished.
  const canOpen = () => !job || job.status !== "running";
  const syncOpenable = () => { const el = $("results"); if (el) el.classList.toggle("searching", !canOpen()); };
  function openRow(tr) {
    if (!tr) return;
    if (!canOpen()) { toast("You can open emails once the search has finished."); return; }
    toast("Opening in Outlook\u2026");
    chrome.runtime.sendMessage({ type: "openResult", jobId, key: tr.dataset.key }, (r) => {
      if (r && !r.ok) toast(r.error || "Couldn't open that email.");
      else if (r && r.ok) toDock("collapse"); // Outlook is right here: get out of the way
    });
  }
  $("tbody").addEventListener("click", (e) => openRow(e.target.closest("tr")));
  $("tbody").addEventListener("keydown", (e) => { if (e.key === "Enter") openRow(e.target.closest("tr")); });
  function syncSortMenu() {
    const v = sort.key + ":" + sort.dir;
    const opt = Array.from($("sortBy").options).find((o) => o.value === v);
    $("sortBy").value = opt ? v : "custom";
  }
  $("sortBy").addEventListener("change", () => {
    const [k, d] = $("sortBy").value.split(":");
    if (!d) return;
    sort = { key: k, dir: Number(d) };
    renderTable();
  });
  // Term chips: switch a term off or on. Only the scores and greying change; nothing is searched again.
  function renderTermChips() {
    const terms = info.terms.concat([]);
    if (!terms.length) { $("termbar").hidden = true; return; }
    const counts = new Map();
    scored.forEach((r) => (r.hits || []).forEach((h) => { if (h.kind) counts.set(h.norm, (counts.get(h.norm) || 0) + 1); }));
    $("termChips").innerHTML = terms.map((t) => {
      const on = !off.has(t.norm);
      const label = t.local ? "*" + t.text : t.phrase ? "\u201c" + t.text + "\u201d" : t.text;
      return '<button type="button" class="term-chip" aria-pressed="' + on + '" data-norm="' + esc(t.norm) + '" title="' +
        (on ? "Click to switch off: emails that only matched this are greyed and scores ignore it" : "Click to switch back on") + '">' +
        I.check + "<span>" + esc(label) + '</span><span class="n">' + (counts.get(t.norm) || 0) + "</span></button>";
    }).join("");
    $("termbar").hidden = false;
  }
  $("termChips").addEventListener("click", (e) => {
    const b = e.target.closest(".term-chip");
    if (!b) return;
    const n = b.dataset.norm;
    if (off.has(n)) off.delete(n); else off.add(n);
    rescoreAll();
    renderTermChips();
    renderTable();
    const again = $("termChips").querySelector('[data-norm="' + CSS.escape(n) + '"]');
    if (again) again.focus();
  });
  $("hideGrey").addEventListener("change", renderTable);
  $("includeAttach").addEventListener("change", renderTable);
  FLAG_KEYS.forEach((k) => { const l = $("flag_" + k).parentElement; l.dataset.tip = l.title || ""; });
  FLAG_KEYS.forEach((k) => $("flag_" + k).addEventListener("change", renderTable));
  $("showMismatch").addEventListener("change", renderTable);

  // Auto-collapse the Filters drawer (Score using + Only show) on compact/narrow docked viewports
  // so 4-5 email rows stay visible above the fold; keep expanded on spacious screens.
  let filtersUserToggled = false;
  let filtersOpen = !(EMBED && (window.innerWidth <= 1150 || window.innerHeight <= 620));
  function isCompactDock() { return EMBED && (window.innerWidth <= 1150 || window.innerHeight <= 620); }
  function activeFilterCount() {
    let n = off.size;
    if ($("hideGrey").checked) n++;
    FLAG_KEYS.forEach((k) => { if ($("flag_" + k).checked) n++; });
    if (!$("attachOnlyWrap").hidden && !$("includeAttach").checked) n++;
    if (!$("mismatchWrap").hidden && $("showMismatch").checked) n++;
    return n;
  }
  function syncFiltersDrawer() {
    const panel = $("filtersPanel"), btn = $("filtersToggle");
    if (!panel || !btn) return;
    const hasContent = !$("termbar").hidden || !$("flagbar").hidden;
    if (!hasContent) { btn.hidden = true; panel.hidden = true; return; }
    if (!filtersUserToggled) filtersOpen = !isCompactDock();
    const showBtn = EMBED || !filtersOpen;
    btn.hidden = !showBtn;
    panel.hidden = !filtersOpen;
    btn.setAttribute("aria-expanded", String(filtersOpen));
    const n = activeFilterCount();
    btn.classList.toggle("active", n > 0);
    btn.innerHTML = I.filter + "<span>Filters" + (n ? " (" + n + ")" : "") + "</span>";
  }
  $("filtersToggle").addEventListener("click", () => {
    filtersUserToggled = true;
    filtersOpen = !filtersOpen;
    syncFiltersDrawer();
  });
  window.addEventListener("resize", () => {
    if (!filtersUserToggled) syncFiltersDrawer();
  });

  document.querySelectorAll("th[data-sort]").forEach((th) => th.addEventListener("click", () => {
    const k = th.dataset.sort;
    sort = { key: k, dir: sort.key === k ? -sort.dir : (k === "score" || k === "date" || k === "occ" ? -1 : 1) };
    renderTable();
  }));
  $("folderFilter").addEventListener("change", renderTable);
  $("refresh").addEventListener("click", () => {
    if (!job) return;
    newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: $("folderFilter").value || "all", form: job.form || null, force: true });
  });
  $("filter").addEventListener("input", renderTable);
  document.addEventListener("keydown", (e) => {
    if (e.key === "/" && document.activeElement !== $("filter") && !e.target.closest("input, textarea, select")) {
      e.preventDefault(); $("filter").focus();
    }
  });
  $("csv").addEventListener("click", () => {
    // Prefix cells that a spreadsheet would treat as a formula (email text comes from senders).
    const cell = (v) => {
      let t = String(v == null ? "" : v);
      if (/^[=+\-@\t\r]/.test(t)) t = "'" + t;
      return '"' + t.replace(/"/g, '""') + '"';
    };
    if (!lastRenderedList.length) { toast("No visible rows to export."); return; }
    const lines = [["Score", "Hits", "Date", "From", "Subject", "Preview", "Matched", "Found by", "New", "Unread", "Attachment", "Flagged", "Important"].map(cell).join(",")];
    lastRenderedList.forEach((r) => lines.push([
      r.score, r.occ || 0, r.ts ? new Date(r.ts).toISOString().slice(0, 16).replace("T", " ") : r.date, r.from, r.subject, r.preview,
      r.hits.filter((h) => h.kind).map((h) => h.term + " (" + DeepScore.KIND_LABEL[h.kind] + ")").join("; "),
      (r.gone ? "Not found now" : r.cached && !r.confirmed ? "Earlier search (not confirmed)" : r.fallback ? "Plain words (filters not applied)" : ((job.passes || [])[r.pass] || {}).label || ""),
      r.isNew ? "yes" : "",
      r.unread ? "yes" : "", r.attachment ? "yes" : "", r.flagged ? "yes" : "", r.important ? "yes" : ""].map(cell).join(",")));
    const blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "deep-search-" + (job.raw || "results").replace(/[^\p{L}\p{N}]+/gu, "-").slice(0, 40) + ".csv";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  });
  function newSearch(q, opts) {
    chrome.runtime.sendMessage({
      type: "startJob",
      query: q,
      reuseTab: true,
      history: !!(opts && opts.history),
      folder: (opts && opts.folder) || "all",
      fuzzy: !(opts && opts.fuzzy === false),
      form: (opts && opts.form) || null,
      force: !!(opts && opts.force),
      sourceTabId: job && job.outlookTabId
    });
  }
  let formMounted = false;
  $("newSearch").addEventListener("click", () => {
    const sec = $("newForm");
    if (!formMounted) { DeepSearchForm.mount(sec, { onSubmit: newSearch }); formMounted = true; }
    sec.hidden = !sec.hidden;
    $("newSearch").setAttribute("aria-expanded", String(!sec.hidden));
    if (!sec.hidden) sec.querySelector("input").focus();
  });
  $("retry").addEventListener("click", () => job && newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, force: true }));

  // ---------- save this search (encrypted in local storage via background) ----------
  function renderSave() {
    chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      const saved = res.saved || [];
      const on = !!job && saved.some((x) => x.q === job.raw);
      $("save").innerHTML = (on ? I.starFilled : I.star) + "<span>" + (on ? "Saved" : "Save search") + "</span>";
      $("save").setAttribute("aria-pressed", String(on));
    });
  }
  $("save").addEventListener("click", () => {
    if (!job) return;
    chrome.runtime.sendMessage({
      type: "toggleSaved",
      entry: { q: job.raw, form: job.form || null, history: !!job.history, fuzzy: job.fuzzy !== false, folder: $("folderFilter").value || "all" }
    }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      renderSave();
      toast(res.saved ? "Saved. Find it in the toolbar popup under Saved." : "Removed from saved searches");
    });
  });

  // If Outlook stops reporting progress (tab closed or reloaded), say so instead of spinning forever.
  const watchdogTimer = setInterval(() => {
    if (job && job.status === "running" && !job.outlookHidden && job.updated && Date.now() - job.updated > 60000) {
      const msg = "Outlook stopped responding. Make sure the Outlook tab is still open and signed in, then try again.";
      job.status = "error";
      try { chrome.runtime.sendMessage({ type: "jobProgress", jobId, patch: { status: "error", error: msg } }); } catch (e) { /* ignore */ }
      if (resultsShown) { toast(msg); finishDock(); } else showError(msg);
    }
  }, 5000);

  // ---------- start ----------
  let sawStorageChange = false;
  chrome.storage.onChanged.addListener((changes, area) => {
    if (DBG && !changes[KEY] && area === "session") rlog("storage.other", { area, keys: Object.keys(changes).slice(0, 3) });
    if (area === "session" && changes[KEY]) { sawStorageChange = true; onJob(changes[KEY].newValue); }
  });
  // Read a storage area with a time limit, accepting either the callback or the promise form, so a
  // browser that never answers produces a visible error (and a debug-log line) instead of a bar that never moves.
  function readStorage(area, key) {
    return new Promise((resolve, reject) => {
      let done = false;
      const finish = (fn, v) => { if (done) return; done = true; clearTimeout(timer); fn(v); };
      const timer = setTimeout(() => finish(reject, new Error(area + " storage did not answer within 5 s")), 5000);
      try {
        const p = chrome.storage[area].get(key, (r) => {
          if (chrome.runtime.lastError) finish(reject, new Error(chrome.runtime.lastError.message));
          else finish(resolve, r || {});
        });
        if (p && typeof p.then === "function") p.then((r) => finish(resolve, r || {}), (e) => finish(reject, e));
      } catch (e) { finish(reject, e); }
    });
  }
  let pollTimer = null;
  function stopPolling() { if (pollTimer) { clearInterval(pollTimer); pollTimer = null; } }
  function fetchJobFromBg() {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage({ type: "getJob", jobId }, (res) => {
          if (chrome.runtime.lastError) { resolve(null); return; }
          resolve(res && res.job ? res.job : null);
        });
      } catch (e) { resolve(null); }
    });
  }
  function startPolling() {
    if (pollTimer) return;
    pollTimer = setInterval(async () => {
      if (job && (job.status === "done" || job.status === "error")) { stopPolling(); return; }
      const j = await fetchJobFromBg();
      if (j) onJob(j);
    }, 400);
  }
  (async () => {
    try { settings = Object.assign({}, DeepSearch.DEFAULTS, await readStorage("sync", null)); }
    catch (e) { rlog("start.sync.error", { error: String(e && e.message || e) }); settings = Object.assign({}, DeepSearch.DEFAULTS); }
    let initial = null, usedFallback = false;
    try {
      const r = await readStorage("session", KEY);
      initial = r[KEY] || null;
      rlog("session.get", { found: !!initial, status: initial && initial.status });
    } catch (e) {
      rlog("start.session.error", { error: String(e && e.message || e) });
    }
    if (!initial) {
      initial = await fetchJobFromBg();
      usedFallback = !!initial;
      rlog("bg.getJob", { found: !!initial, status: initial && initial.status });
    }
    if (!initial) return showError("This search has expired. Start a new one from the toolbar icon.");
    startLoading();
    onJob(initial);
    if (initial.status === "running") {
      if (usedFallback) startPolling();
      else setTimeout(() => { if (!sawStorageChange && job && job.status === "running") startPolling(); }, 1500);
    }
  })();
})();

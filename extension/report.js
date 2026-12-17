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
  const ROWS = "rows:" + jobId; // the search's rows, kept apart from its progress (see background.js)
  let jobMeta = null, jobRows = [];
  const withRows = (meta) => (meta ? Object.assign({}, meta, { rows: jobRows }) : meta);
  const openedAt = Date.now();
  let settings = DeepSearch.DEFAULTS;
  let job = null, info = null, scored = [], sort = { key: "score", dir: -1 }, shownDone = false, doneScheduled = false, lastHidden = false;
  let resultsLayout = "cards"; // "cards" | "table"
  let groupBy = "band";        // "band" | "year" | "folder" | "none"
  let peekOpen = false;
  let selectedKey = null;
  const collapsedGroups = new Set();
  const openedGroups = new Set();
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
  const ic = (name, attrs) => DSIcons.el(name, attrs);

  $("newSearch").replaceChildren(ic("add"), el("span", { text: "New search" }));
  $("settings").replaceChildren(ic("settings"));
  $("refresh").replaceChildren(ic("history"), el("span", { text: "Refresh" }));
  $("csv").replaceChildren(ic("download"), el("span", { text: "Export" }));
  if (DBG) {
    const logBtn = document.createElement("button");
    logBtn.type = "button";
    logBtn.className = "ds-btn";
    logBtn.id = "downloadLog";
    logBtn.title = "Download the debug log for this session (debug builds only).";
    logBtn.replaceChildren(ic("download"), el("span", { text: "Debug log" }));
    logBtn.addEventListener("click", () => {
      chrome.runtime.sendMessage({ type: "downloadDebugLog", jobId }, (res) => {
        if (chrome.runtime.lastError || !res || !res.ok) toast((res && res.error) || "Could not save debug log.");
        else toast("Saved debug log: " + res.filename);
      });
    });
    $("csv").insertAdjacentElement("afterend", logBtn);
  }
  $("save").replaceChildren(ic("star"), el("span", { text: "Save search" }));
  $("legendAttach").replaceChildren(ic("attach"), document.createTextNode("likely in an attachment"));
  $("filterIcon").replaceWith(ic("filter"));
  $("helpSlot").appendChild(DeepSearchForm.helpButton());
  $("settings").addEventListener("click", () => {
    if (chrome.runtime.openOptionsPage) chrome.runtime.openOptionsPage();
    else chrome.runtime.sendMessage({ type: "openOptions" });
  });
  $("focusOutlookBtn").addEventListener("click", () => chrome.runtime.sendMessage({ type: "focusOutlook", jobId }));

  // ---------- messages under the progress bar ----------
  // "tips": how to search better.  "playful": light, original jokes.  "off": status only.
  const TIPS = [
    ["Put ", ["code", "+"], " before a word that must appear: ", ["code", "+invoice"]],
    ["Leave a word out with a minus: ", ["code", "-newsletter"]],
    ["Use ", ["code", "OR"], " in capitals for either word: ", ["code", "q3 OR q4"]],
    ["Quotes keep words together as an exact phrase: ", ["code", '"annual review"']],
    ["In Must be exact or Must be similar, spaces and commas mean ", ["code", "AND"], " and ", ["code", "OR"], " means either"],
    ["Star a search with ", ["b", "Save search"], " to pin it at the top of Outlook\u2019s ", ["code", "\u25be"], " menu"],
    [["code", "subject:budget"], " looks only in subject lines"],
    [["code", "from:marie"], " and ", ["code", "to:bob"], " narrow by people"],
    [["code", 'received:"last week"'], " limits the date range"],
    [["code", "hasattachments:yes"], " finds emails with files"],
    ["Press ", ["code", "/"], " on the results page to filter them"],
    ["Select any result to open the email in Outlook"],
    ["Misspelled words are matched to the closest common word"],
    ["Scores weigh exact vs similar words, subject vs preview, and how many times a word appears"]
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
  function buildTipNodes(parts) {
    return parts.map((p) => (Array.isArray(p) ? el(p[0], { text: p[1] }) : document.createTextNode(p)));
  }
  function nextTip() {
    const mode = settings.loadingMessages || "tips";
    let parts = [];
    let key = "";
    if (mode === "tips") {
      tipIndex = (tipIndex + 1) % TIPS.length;
      key = "tip:" + tipIndex;
      parts = [["b", "Tip"], " \u00a0"].concat(TIPS[tipIndex]);
    } else if (mode === "playful") {
      const words = info ? info.terms.map((t) => t.text).filter((w) => w.length >= 4) : [];
      do {
        key = words.length && Math.random() < 0.35
          ? PLAYFUL_WORD[Math.floor(Math.random() * PLAYFUL_WORD.length)](words[Math.floor(Math.random() * words.length)])
          : PLAYFUL[Math.floor(Math.random() * PLAYFUL.length)];
      } while (key === lastTip);
      parts = [key];
    }
    lastTip = key;
    const tipEl = $("tip");
    tipEl.classList.add("fade");
    setTimeout(() => { tipEl.replaceChildren(...buildTipNodes(parts)); tipEl.classList.remove("fade"); }, 200);
    $("dockTip").replaceChildren(...buildTipNodes(parts));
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
  // Steps as people see them: the date slices are one step, and the unquoted rerun of the exact
  // pass belongs to that pass's step. Each group lists the pass indexes it covers, in run order.
  // (Shared with Outlook's banner, so every counter agrees: see query.js.)
  function stepGroups(passes, order) { return DeepSearch.stepGroups(passes, order); }
  function renderSteps() {
    const passes = job.passes || [];
    const counts = passes.map(() => 0);
    (job.rows || []).forEach((r) => { if (counts[r.pass] != null) counts[r.pass]++; });
    const ended = job.status === "done";
    const info0 = job.passInfo || {};
    // Passes can run in any order: done = reported back, active = the one running now.
    const stateOf = (k) => ended || info0[k] ? "done" : job.phase === "pass" && (job.passIndex || 0) === k ? "active" : "todo";
    const runOrder = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, k) => k);
    const lines = stepGroups(passes, runOrder).map((g) => Object.assign(g, { count: g.ids.reduce((n, k) => n + counts[k], 0) }));
    const stepItems = lines.map((l) => {
      const states = [];
      l.ids.forEach((k) => states.push(stateOf(k)));
      const state = states.every((x) => x === "done") ? "done" : states.some((x) => x === "active") ? "active" : states.some((x) => x === "done") ? "active" : "todo";
      const label = l.slice
        ? "Split by date" + (state === "active" ? " (" + (states.filter((x) => x === "done").length + 1) + " of " + states.length + ")" : "")
        : l.label;
      const iconNode = state === "done" ? ic("checkCircle") : state === "active" ? el("span", { class: "spinner" }) : ic("circle");
      let count = "";
      if (state !== "todo") {
        const info = job.passInfo || {};
        let seen = 0, skipped = 0, doneN = 0, unsure = 0, unneeded = 0, dupStop = 0, quick = 0, suggested = 0;
        l.ids.forEach((k) => {
          if (info[k]) { doneN++; seen += info[k].scanned || 0; if (info[k].quick) quick++; if (info[k].suggested) suggested++; if (info[k].skipped) skipped++; if (info[k].unneeded) unneeded++; if (info[k].dupStop) dupStop++; else if (info[k].complete === false && !info[k].noResults) unsure++; }
        });
        const finished = doneN === l.ids.length;
        const already = Math.max(0, seen - l.count);
        if (quick && quick === doneN && finished) count = "nothing new since your last search";
        else if (suggested && suggested === doneN && finished) count = "not run: the steps above found your words";
        else if (unneeded && unneeded === doneN && finished) count = "not needed: no search came close to Outlook\u2019s 1,000 limit";
        else if (skipped && skipped === doneN && finished) count = "skipped: Outlook showed no results page";
        else if (state === "active") {
          const secs = job.passStart ? Math.max(0, Math.round((Date.now() - job.passStart) / 1000)) : 0;
          count = l.count + " found so far" + (job.passStart ? " \u00b7 " + secs + " s" : "");
        }
        else if (!seen && !l.count) count = unsure ? "Outlook didn\u2019t answer in time" : "no results";
        else count = l.count + " new" + (already ? " \u00b7 " + already + " already found" : "") +
          (dupStop && finished ? " \u00b7 stopped early: only emails already found" : "");
      }
      return el("li", { class: state }, [
        iconNode,
        el("span", { text: label }),
        el("span", {
          class: "count",
          title: "New = emails first found by this pass. Already found = emails Outlook returned again that an earlier pass had listed.",
          text: count
        })
      ]);
    });
    const wordsLi = wordsStepNode();
    if (wordsLi) stepItems.push(wordsLi);
    const attachLi = attachStepNode(ended);
    if (attachLi) stepItems.push(attachLi);
    $("steps").replaceChildren(...stepItems);
  }

  // The attachment step: listed once a word needs checking.
  function wordsStepNode() {
    const w = job.words, active = job.phase === "words" && job.status === "running";
    if (!active && !w) return null;
    const iconNode = active ? el("span", { class: "spinner" }) : ic("checkCircle");
    const count = active ? "checking \u201c" + (job.passLabel || "") + "\u201d"
      : Object.keys(w).map((t) => w[t].unknown && !w[t].confirmed ? "\u201c" + t + "\u201d: couldn\u2019t tell"
        : "\u201c" + t + "\u201d in " + w[t].confirmed + (w[t].unknown ? "" : ", not in " + w[t].absent)).join(" \u00b7 ");
    return el("li", { class: active ? "active" : "done" }, [iconNode,
      el("span", { text: "Which emails contain your words", title: "One search per word (with its forms and typos), limited to the emails found, for the emails where the word doesn\u2019t show." }),
      el("span", { class: "count", text: count })]);
  }
  function attachStepNode(ended) {
    const a = job.attach, active = job.phase === "attach" && job.status === "running";
    if (!active && !a) return null;
    const state = active ? "active" : "done";
    const iconNode = state === "done" ? ic("checkCircle") : el("span", { class: "spinner" });
    const count = active ? "checking \u201c" + (job.passLabel || "") + "\u201d"
      : a.unsupported ? "skipped: Outlook didn\u2019t answer"
      : Object.keys(a.terms || {}).map((t) => "\u201c" + t + "\u201d likely in " + a.terms[t] + " attachment" + (a.terms[t] === 1 ? "" : "s"))
          .concat((a.unknown || []).map((t) => "\u201c" + t + "\u201d: couldn\u2019t tell")).join(", ");
    // What the check covers: the emails of the first step, and at most four words.
    return el("li", { class: state, title: "Checks the emails found by the first step, for up to four of your words: an email with an attachment that Outlook finds for the word, but not in its text, most likely has the word in the attachment." },
      [iconNode, el("span", { text: "Words likely in attachments" }), el("span", { class: "count", text: count })]);
  }
  const PHASE = {
    start: () => "Getting ready",
    opening: () => "Opening Outlook in a background tab",
    connecting: () => "Connecting to Outlook",
    probe: () => "Checking for new mail since your last search",
    searching: () => "Outlook is searching",
    pass: (j) => "Step " + ((j.passStep != null ? j.passStep : j.passIndex || 0) + 1) + " of " + (j.passCount || 1) + " \u00b7 " + (j.passLabel || "") +
      " \u00b7 " + (j.count || 0) + " found",
    attach: (j) => "Checking attachments for \u201c" + (j.passLabel || "") + "\u201d \u00b7 " + (j.count || 0) + " found",
    words: (j) => "Checking which emails contain \u201c" + (j.passLabel || "") + "\u201d \u00b7 " + (j.count || 0) + " found",
    loading: (j) => "Collecting results: " + (j.count || 0) + " emails so far",
    scoring: (j) => "Scoring " + (j.count || 0) + " emails",
    done: (j) => "Done: " + (j.count || 0) + " emails"
  };

  // ---------- rendering ----------
  function renderChips() {
    const q = DeepSearch.buildQuery(job.raw, settings);
    const chips = [];
    info.terms.forEach((t) => chips.push(el("span", {
      class: "tag" + (t.must ? " must" : ""),
      title: t.must ? "Must have" : "Search word",
      text: t.phrase ? "\u201c" + t.text + "\u201d" : t.text
    })));
    info.nots.forEach((t) => chips.push(el("span", { class: "tag not", title: "Excluded", text: t.text })));
    q.explain.filter((e) => e.kind === "filter" && !/^from:/i.test(e.text))
      .forEach((e) => chips.push(el("span", { class: "tag filter", text: e.text })));
    $("chips").replaceChildren(...chips);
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
    const working = job.status === "running" && !paused;
    $("fill").classList.toggle("working", working);
    $("dockFill").classList.toggle("working", working);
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
    const groups = stepGroups(passes, order);
    const stateOf = (g) => g.ids.every((k) => info[k]) ? "done"
      : job.phase === "pass" && g.ids.includes(job.passIndex) ? "active" : g.ids.some((k) => info[k]) ? "active" : "";
    const states = groups.map(stateOf);
    const attaching = job.phase === "attach", wording = job.phase === "words";
    const cur = attaching || wording ? groups.length : Math.min(groups.length, states.filter((x) => x === "done").length + 1);
    box.replaceChildren(
      ...states.map((x) => el("i", x ? { class: x } : null)),
      el("span", { text: attaching ? "Checking attachments" : wording ? "Checking which emails contain your words" : "Step " + cur + " of " + groups.length })
    );
    box.title = (PHASE[job.phase] || PHASE.start)(job);
    box.hidden = false;
  }

  // Why a word that doesn't show is known to be in the email.
  function inEmailWhy(h, r) {
    if (h.inEmail === "check") return "In the email, not in the preview: Outlook confirmed it (a search for this word, its forms and typos, among the emails found).";
    const p = (job.passes || [])[r && r.pass];
    const where = r && r.attachment ? "In the email or its attachment" : "In the email";
    if (h.phrase) return where + ", not in the preview: every step searches \u201c" + h.term + "\u201d exactly, and found this email.";
    if (p && p.id === "any") return where + ", not in the preview: \u201c" + p.label + "\u201d still requires your + words (or a form or likely typo of them).";
    return where + ", not in the preview: the \u201c" + ((p && p.label) || "search") + "\u201d step only finds emails containing every word" +
      (h.inEmail === "forms" || h.inEmail === "slice" ? " (or a form of it)" : h.inEmail === "typos" ? " (or a form or likely typo of it)" : "") + ".";
  }
  function hitsNodes(hits, r) {
    const clip = !!(r && r.attachment);
    const seen = new Set();
    const okGroups = new Set(hits.filter((h) => h.kind || h.inEmail || h.attach).map((h) => h.group)); // shown, or known to be in it
    return hits.filter((h) => (seen.has(h.term) ? false : seen.add(h.term)))
      .filter((h) => h.kind || h.inEmail || h.attach || !okGroups.has(h.group)) // an OR already satisfied
      .map((h) => {
        const label = h.phrase ? "\u201c" + h.term + "\u201d" : h.term;
        if (h.kind) {
          return el("span", {
            class: "hit " + h.kind + (off.has(h.norm) ? " off" : ""),
            title: (h.phrase ? "Exact phrase, " : "") + DeepScore.KIND_LABEL[h.kind] +
              (h.count > 1 ? ", " + h.count + " times" : "") + (off.has(h.norm) ? " (switched off)" : ""),
            text: label
          });
        }
        if (h.attach) {
          return el("span", {
            class: "hit attach",
            title: "Likely in an attachment: Outlook finds this email for the word, but not in its text."
          }, [ic("attach"), label]);
        }
        if (h.inEmail) {
          return el("span", { class: "hit inmail", title: inEmailWhy(h, r), text: label });
        }
        if (h.notInEmail) {
          return el("span", {
            class: "hit notin",
            title: "Not in this email: Outlook searched the emails found for this word (with its forms and typos) and this one didn\u2019t come back.",
            text: label
          });
        }
        if (h.phrase) {
          return el("span", {
            class: "hit miss",
            title: "Exact phrase not shown in the sender, subject or preview (may be further down the email body, or not present).",
            text: label + " (not shown)"
          });
        }
        return clip
          ? el("span", {
              class: "hit miss clip",
              title: "Not in the sender, subject or preview. This email has an attachment: the word may be in it (or further down the email)."
            }, [ic("attach"), label + "?"])
          : el("span", {
              class: "hit miss",
              title: "Not in the sender, subject or preview. It may be further down the email, so it counts for little.",
              text: label + "?"
            });
      });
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

  // ---- Conversations ----
  // Outlook's search list shows each message on its own, without a conversation id we can read, so a
  // thread is found by its subject without reply/forward prefixes. Short one-word subjects
  // ("Question", "Meeting") are too common to mean "same conversation" and are left alone.
  const REPLY_PREFIX = /^\s*(?:(?:re|r|tr|fw|fwd|ref|aw|wg|sv|vs|antw|rv|rif|réf)\s*(?:\[\d+\])?\s*:|\[(?:ext|extern|external|externe)\]|\((?:ext|externe)\))\s*/i;
  function threadKey(subject) {
    let t = String(subject || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim(), prev;
    do { prev = t; t = t.replace(REPLY_PREFIX, ""); } while (t !== prev);
    t = t.replace(/\s+/g, " ").trim();
    return t.length >= 12 && /\s/.test(t) ? t : "";
  }
  // Subject for A-Z: without reply/forward prefixes and leading [list] tags ("[scilus/scilpy] Fix x" sorts under F).
  function subjectSortKey(subject) {
    let t = String(subject || "").trim(), prev;
    do { prev = t; t = t.replace(REPLY_PREFIX, "").replace(/^\s*\[[^\]]{1,40}\]\s*/, ""); } while (t !== prev);
    return t || String(subject || "");
  }
  let threadView = { lead: new Map(), childOf: new Map() };
  const openThreads = new Set();
  function foldThreads(list) {
    const lead = new Map(), childOf = new Map();
    const mates = new Map();
    list.forEach((r) => { const k = threadKey(r.subject); if (k) { if (!mates.has(k)) mates.set(k, []); mates.get(k).push(r); } });
    const out = [];
    list.forEach((r) => {
      const k = threadKey(r.subject), m = k && mates.get(k);
      if (!m || m.length < 2) { out.push(r); return; }
      if (m[0] !== r) return; // placed under the thread's first email
      lead.set(r.key, { k, n: m.length - 1, open: openThreads.has(k) });
      out.push(r);
      if (openThreads.has(k)) m.slice(1).forEach((c) => { childOf.set(c.key, r); out.push(c); });
    });
    threadView = { lead, childOf };
    return out;
  }
  function threadButton(r) {
    const t = threadView.lead.get(r.key);
    if (!t) return null;
    const b = el("button", {
      type: "button", class: "thread-btn" + (t.open ? " open" : ""), "aria-expanded": String(t.open),
      title: t.open ? "Hide the other emails of this conversation" : "Show the other emails of this conversation",
      text: (t.open ? "\u2212" : "+") + t.n + " in thread", "data-thread": t.k
    });
    const toggle = (e) => {
      e.stopPropagation(); e.preventDefault();
      if (openThreads.has(t.k)) openThreads.delete(t.k); else openThreads.add(t.k);
      renderTable();
      // The list was redrawn: keep the keyboard on this conversation's button.
      const again = Array.from(document.querySelectorAll(".thread-btn")).find((x) => x.dataset.thread === t.k && x.offsetParent);
      if (again) again.focus();
    };
    b.addEventListener("click", toggle);
    b.addEventListener("dblclick", (e) => e.stopPropagation());
    b.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") toggle(e); });
    return b;
  }

  let lastRenderedList = [];  // what is drawn: a collapsed conversation shows only its first email
  let lastExportList = [];    // the same emails, sorted the same way, with every email of each conversation
  // The list is redrawn as results arrive: the keyboard stays on the email it was on.
  function renderTable() {
    const a = document.activeElement;
    const key = a && a.matches && a.matches("[data-key][tabindex]") ? a.dataset.key : null;
    renderTableNow();
    if (!key) return;
    const same = Array.from(document.querySelectorAll("[data-key][tabindex]")).find((x) => x.dataset.key === key && x.offsetParent);
    if (same && document.activeElement !== same) same.focus({ preventScroll: true });
  }
  function renderTableNow() {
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
    // Only when Outlook confirmed it (attachment check): a paperclip and nothing in the short preview
    // usually means the words are further down the body, so those emails are never hidden on a guess.
    const attachOnly = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => h.kind) && r.hits.some((h) => h.attach);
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
    const unseen = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => h.kind || h.attach || h.inEmail); // a paperclip proves nothing either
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
    $("attachOnlyText").textContent = "Include " + attachN + " likely found in attachments";
    if (!inclAttach) list = list.filter((r) => !attachOnly(r));
    const attachHidden = inclAttach ? 0 : attachN;
    $("flagbar").hidden = !scored.length;
    const greyCount = list.filter((r) => r.grey).length;
    if ($("hideGrey").checked) list = list.filter((r) => !r.grey);
    const k = sort.key, d = sort.dir;
    list.sort((a, b) => {
      // Equal displayed scores: newest first (then Outlook's own order).
      if (k === "score") return d * (Math.round(Number(a.score) || 0) - Math.round(Number(b.score) || 0)) || (b.ts || 0) - (a.ts || 0) || a.index - b.index;
      if (k === "date") {
        // Real dates when known; otherwise Outlook's own order (newest first).
        if (a.ts && b.ts && a.ts !== b.ts) return d * (a.ts - b.ts);
        return -d * (a.index - b.index);
      }
      if (k === "pass") return d * ((a.pass || 0) - (b.pass || 0)) || b.score - a.score;
      if (k === "occ") return d * ((a.occ || 0) - (b.occ || 0)) || b.score - a.score;
      if (k === "subject") return d * subjectSortKey(a.subject).localeCompare(subjectSortKey(b.subject), undefined, { sensitivity: "base" }) || a.index - b.index;
      return d * String(a[k] || "").localeCompare(String(b[k] || ""), undefined, { sensitivity: "base" });
    });
    // One conversation, one row: the first of the thread in the current order, with "+N in thread"
    // to show the others under it. Counts below still include the folded emails (they are shown).
    const listAll = list;
    list = foldThreads(list);
    lastRenderedList = list.slice();
    lastExportList = listAll.slice();
    if (peekOpen) {
      if (!list.length) selectedKey = null;
      else if (!list.some((x) => x.key === selectedKey)) selectedKey = list[0].key;
    }
    document.querySelectorAll("th[data-sort]").forEach((th) =>
      th.setAttribute("aria-sort", th.dataset.sort === k ? (d > 0 ? "ascending" : "descending") : "none"));
    syncSortMenu();
    renderTermChips();
    // Your own name (the sender of what is in Sent items) shows as "Me".
    const meName = myName();
    // Sorted by best match: a divider marks where the weaker matches start.
    const WEAK = 25; // red scores
    const byScore = k === "score" && d < 0;
    // An expanded thread stays together: its emails take their lead's place (and score).
    const firstWeak = byScore ? list.findIndex((r) => !threadView.childOf.has(r.key) && (Number(r.score) || 0) < WEAK) : -1;
    const weakN = firstWeak > 0 ? list.length - firstWeak : 0;
    const frag = document.createDocumentFragment();
    const when = (t) => (t ? new Date(t).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "");
    // Only the layout on screen is drawn (a big search is hundreds of emails); switching layout redraws.
    const showTable = resultsLayout === "table";
    (showTable ? list : []).forEach((r, idx) => {
      const weak = weakN && idx >= firstWeak;
      if (weakN && idx === firstWeak) {
        frag.appendChild(el("tr", { class: "divider", "aria-hidden": "true" }, [
          el("td", { colspan: "7", text: "Weaker matches (" + weakN + "): few or none of your words show" })
        ]));
      }
      const cls = [r.unread ? "unread" : "", fresh.has(r.key) ? "fresh" : "", r.grey ? "grey" : "", r.gone ? "gone" : "", weak ? "weak" : "",
        threadView.childOf.has(r.key) ? "thread-child" : ""].filter(Boolean).join(" ");
      const p = (job.passes || [])[r.pass] || {};
      const scoreNum = Math.max(0, Math.min(100, Number(r.score) || 0));
      const occNum = Math.max(0, Number(r.occ) || 0);
      const passNum = Math.max(0, Number(r.pass) || 0);
      const band = scoreNum >= 75 ? " s4" : scoreNum >= 50 ? " s3" : scoreNum >= 25 ? " s2" : " s1";
      const isMe = meName && sameName(r.from, meName);

      const meterFill = el("i");
      meterFill.style.width = scoreNum + "%";
      const scoreTd = el("td", { class: "num" }, [
        el("div", { class: "score" + band }, [el("span", { class: "meter" }, [meterFill]), String(scoreNum)])
      ]);

      const dateTd = el("td", {
        class: "date",
        "data-ts": r.ts || "",
        title: r.ts ? new Date(r.ts).toLocaleString() : (r.date || ""),
        text: fmtDate(r)
      });

      const fromTd = el("td", {
        class: "from",
        title: (r.from || "") + (isMe ? " (you)" : "")
      }, [isMe ? el("span", { class: "me", text: "Me" }) : DeepScore.highlightNodes(r.from, ai)]);

      const subjSpan = el("span", { class: "subj" }, [
        r.isNew ? el("span", { class: "badge new", title: "Not in this search\u2019s results on " + when(r.newSince), text: "New" }) : null,
        el("span", { class: "subjtext" }, [DeepScore.highlightNodes(r.subject || "(no subject)", ai)]),
        threadButton(r),
        r.attachment ? ic("attach", { role: "img", "aria-label": "Has attachment" }) : null,
        r.flagged ? ic("flag", { class: "ic flag", role: "img", "aria-label": "Flagged" }) : null
      ]);
      const prevSpan = el("span", { class: "prev" }, [DeepScore.highlightNodes(r.preview || (r.subject ? "" : r.text), ai)]);
      const subjTd = el("td", null, [subjSpan, prevSpan]);

      const hitsTd = el("td", null, [el("div", { class: "hits" }, hitsNodes(r.hits, r))]);
      const occTd = el("td", { class: "num occ", text: String(occNum) });

      let passBadge;
      if (r.gone) {
        passBadge = el("span", {
          class: "pass gone",
          title: "Matched on " + when(r.cachedAt) + ", but Outlook did not return it this time: deleted, moved, or no longer matching.",
          text: "Not found now"
        });
      } else if (r.cached === "related" && !r.confirmed) {
        passBadge = el("span", {
          class: "pass cachedp",
          title: "Known to match every part of this search from earlier searches. Waiting for Outlook to confirm.",
          text: "Related search"
        });
      } else if (r.cached === "earlier" && !r.confirmed) {
        passBadge = el("span", {
          class: "pass cachedp",
          title: "From this search on " + when(r.cachedAt) + ". Waiting for Outlook to confirm.",
          text: "Earlier search"
        });
      } else if (attachOnly(r)) {
        passBadge = el("span", {
          class: "pass attachp",
          title: "Your words are not in this email\u2019s text, and Outlook finds the email for them: most likely in its attachment."
        }, [ic("attach"), "Likely in attachment"]);
      } else if (r.fallback) {
        passBadge = el("span", {
          class: "pass warn",
          title: "Found by retrying as plain words: this search\u2019s filters (people, dates, categories\u2026) were not applied to this email. Check it."
        }, [ic("warning"), "Plain words"]);
      } else {
        passBadge = el("span", { class: "pass p" + passNum, title: p.label || "", text: passLabel(p, r) });
      }
      const passTd = el("td", { class: "pass-col" }, [
        passBadge,
        el("span", { class: "openhint", title: "Open in Outlook" }, [ic("open")])
      ]);

      frag.appendChild(el("tr", { tabindex: "0", "data-key": r.key, "aria-label": rowLabel(r, isMe), class: [cls, peekOpen && selectedKey === r.key ? "sel" : ""].filter(Boolean).join(" ") || null }, [
        scoreTd, dateTd, fromTd, subjTd, hitsTd, occTd, passTd
      ]));
    });
    $("tbody").replaceChildren(frag);
    if (showTable) $("cardsView").replaceChildren(); else renderCards(list, ai, meName, attachOnly, when);
    renderPeek(list, ai, meName, attachOnly, when);
    renderActiveFiltersBar();
    $("empty").hidden = list.length > 0;
    // A search made only of filters (no words) should not tell people to remove words.
    const filterOnly = job.raw && String(job.raw).trim().split(/\s+/).every((t) => /^[-+]?\w+:/.test(t));
    const secs = job.finished && job.started ? ((job.finished - job.started) / 1000).toFixed(1) : null;
    const hiddenLocal = scored.length - keptLocal.length;
    const hiddenExcluded = keptLocal.length - keptNot.length;
    const hiddenFolder = keptNot.length - kept.length;
    const shownN = listAll.filter((r) => !r.gone).length, allN = scored.filter((r) => !r.gone).length;
    // "3 of 51 shown", with what hides the rest behind a toggle.
    const hidList = [];
    const add = (n, t) => { if (n > 0) hidList.push(el("li", { text: n + " " + t })); };
    add(hiddenLocal, "without \u201c" + (info.locals || []).map((l) => l.text).join("\u201d, \u201c") + "\u201d");
    add(hiddenExcluded, "containing excluded \u201c" + (info.nots || []).map((n) => n.text).join("\u201d, \u201c") + "\u201d");
    add(hiddenFolder, "outside the chosen folders");
    add(textHidden, "not matching the filter box");
    add(flagHidden, "hidden by " + (userFlags.map((k) => FLAG_LABEL[k]).join(" + ") || "Only show"));
    add(unseenHidden, "with none of your words visible (most likely Outlook matching loosely)");
    add(attachHidden, "with the words only in attachments");
    add(mismatch.length && !showMismatch ? mismatch.length : 0, "plain-word emails not matching your filters");
    add($("hideGrey").checked ? greyCount : 0, "greyed (their only words are switched off)");
    const hiddenN = allN - shownN;
    // Nothing shown although emails were found: say what hides them (not "try fewer words"), with
    // one click to show them when it is a filter on this page.
    if (!list.length && allN > 0 && hidList.length) {
      const yours = flagHidden + attachHidden + textHidden + hiddenFolder + ($("hideGrey").checked ? greyCount : 0) +
        (mismatch.length && !showMismatch ? mismatch.length : 0);
      const kids = [allN + (allN === 1 ? " email was" : " emails were") + " found" + (job.status === "running" ? " so far" : "") +
        ", but " + (allN === 1 ? "it is" : "all are") + " hidden: " + hidList.map((li) => li.textContent).join("; ") + ". "];
      if (yours > 0) {
        const show = el("button", { type: "button", class: "linkbtn", id: "showHidden", text: "Show them" });
        show.addEventListener("click", showAllHidden);
        kids.push(show);
      }
      $("empty").replaceChildren(...kids);
    } else {
      $("empty").textContent = filterOnly ? "No emails match these filters." : "No emails match. Try fewer must-have words, or check the From and date filters.";
    }
    const summaryNodes = hiddenN > 0
      ? [el("b", { text: String(shownN) }), document.createTextNode(" of " + allN + " shown" + (job.status === "running" ? " so far" : ""))]
      : [document.createTextNode(allN + " email" + (allN === 1 ? "" : "s") + (job.status === "running" ? " so far" : ""))];
    if (hiddenN > 0 && hidList.length) {
      const hw = el("details", { class: "hidwhy", open: hidWhyOpen ? "" : null }, [
        el("summary", { text: hiddenN + " hidden \u25be" }),
        el("ul", null, hidList)
      ]);
      hw.addEventListener("toggle", () => { hidWhyOpen = hw.open; });
      summaryNodes.push(document.createTextNode(" "), hw);
    }
    if (scored.some((r) => r.isNew)) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + scored.filter((r) => r.isNew).length + " new" }));
    if (scored.some((r) => r.gone)) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + scored.filter((r) => r.gone).length + " no longer found" }));
    if (greyCount && !$("hideGrey").checked) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + greyCount + " greyed" }));
    if (secs) summaryNodes.push(document.createTextNode(" "), el("span", { text: "\u00b7 " + secs + " s" }));
    $("summary").replaceChildren(...summaryNodes);
    syncFiltersDrawer();
    renderQcStats(kept.filter((r) => !r.gone).length);
  }
  // What a screen reader says for a result: who, what, when, and that Enter opens it in Outlook.
  function rowLabel(r, isMe) {
    const when = r.ts ? new Date(r.ts).toLocaleDateString(undefined, { year: "numeric", month: "short", day: "numeric" }) : (r.date || "");
    return [isMe ? "From you" : "From " + (r.from || "unknown sender"), r.subject || "(no subject)", when,
      "score " + Math.round(Number(r.score) || 0)].filter(Boolean).join(", ") + ". Enter opens it in Outlook.";
  }
  function senderInitials(from, isMe) {
    if (isMe) return "Me";
    const cleaned = String(from || "").replace(/<[^>]*>/g, "").replace(/[^\p{L}\p{N}\s]/gu, " ").trim();
    const parts = cleaned.split(/\s+/).filter(Boolean);
    if (!parts.length) return "?";
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  }

  function buildScoreWhy(r, p) {
    const hits = Array.isArray(r.hits) ? r.hits : [];
    const matched = hits.filter((h) => h.kind);
    const inAttach = hits.filter((h) => !h.kind && h.attach);
    const inMail = hits.filter((h) => !h.kind && !h.attach && h.inEmail);
    const notIn = hits.filter((h) => !h.kind && !h.attach && h.notInEmail);
    const missed = hits.filter((h) => !h.kind && !h.attach && !h.inEmail && !h.notInEmail);
    const parts = [];
    if (matched.length) {
      const desc = matched.map((h) => h.term + " (" + DeepScore.KIND_LABEL[h.kind] + (h.count > 1 ? " ×" + h.count : "") + ")");
      parts.push("Matched: " + desc.join(", ") + ".");
    }
    if (inAttach.length) {
      parts.push("Likely in an attachment: " + inAttach.map((h) => h.term).join(", ") + ".");
    }
    if (inMail.length) {
      parts.push("In the email but not in the preview: " + inMail.map((h) => h.term + " (" + (h.inEmail === "check" ? "confirmed by Outlook" : "the step that found it requires it") + ")").join(", ") + ".");
    }
    if (notIn.length) {
      parts.push("Not in the email (Outlook checked): " + notIn.map((h) => h.term).join(", ") + ".");
    }
    if (missed.length) {
      parts.push("Not visible in preview, unknown if in the email: " + missed.map((h) => h.term).join(", ") + ".");
    }
    const pLabel = passLabel(p, r);
    if (pLabel) parts.push("Found by: " + pLabel + (r.occ ? " · " + r.occ + " total hit" + (r.occ === 1 ? "" : "s") : "") + ".");
    return parts.join(" ") || "Matched your active filters.";
  }

  function renderCards(list, ai, meName, attachOnly, when) {
    const wrap = $("cardsView");
    if (!wrap) return;
    if (!list.length) { wrap.replaceChildren(); return; }
    const bandName = (s) => s >= 75 ? "Strong matches (75+)" : s >= 50 ? "Good matches (50\u201374)" : s >= 25 ? "Partial matches (25\u201349)" : "Weaker matches (<25)";
    const bandOrder = ["Strong matches (75+)", "Good matches (50\u201374)", "Partial matches (25\u201349)", "Weaker matches (<25)"];

    const makeCard = (r) => {
      const scoreNum = Math.max(0, Math.min(100, Number(r.score) || 0));
      const band = scoreNum >= 75 ? "s4" : scoreNum >= 50 ? "s3" : scoreNum >= 25 ? "s2" : "s1";
      const isMe = meName && sameName(r.from, meName);
      const cls = [
        "gn-card", band,
        r.unread ? "unread" : "",
        fresh.has(r.key) ? "fresh" : "",
        r.grey ? "grey" : "",
        r.gone ? "gone" : "",
        scoreNum < 25 ? "weak" : "",
        threadView.childOf.has(r.key) ? "thread-child" : "",
        peekOpen && selectedKey === r.key ? "sel" : ""
      ].filter(Boolean).join(" ");

      const icons = [];
      if (r.attachment) icons.push(ic("attach", { role: "img", "aria-label": "Has attachment" }));
      if (r.flagged) icons.push(ic("flag", { class: "ic flag", role: "img", "aria-label": "Flagged" }));
      if (r.important) icons.push(el("span", { class: "gn-imp", title: "High importance", text: "!" }));

      // Words in the email first, then words Outlook confirmed aren't in it (struck through).
      const cardHits = (r.hits || []).filter((h) => h.kind || h.attach || h.inEmail);
      const visibleHits = hitsNodes(cardHits.concat((r.hits || []).filter((h) => !h.kind && !h.attach && !h.inEmail && h.notInEmail)), r).slice(0, 5);
      if (!visibleHits.length && attachOnly(r)) {
        visibleHits.push(el("span", { class: "hit attach" }, [ic("attach"), "Likely in attachment"]));
      }
      let statusBadge = null;
      if (r.gone) {
        statusBadge = el("span", {
          class: "pass gone",
          title: "Matched on " + when(r.cachedAt) + ", but Outlook did not return it this time: deleted, moved, or no longer matching.",
          text: "Not found now"
        });
      } else if (r.cached === "related" && !r.confirmed) {
        statusBadge = el("span", {
          class: "pass cachedp",
          title: "Known to match every part of this search from earlier searches. Waiting for Outlook to confirm.",
          text: "Related search"
        });
      } else if (r.cached === "earlier" && !r.confirmed) {
        statusBadge = el("span", {
          class: "pass cachedp",
          title: "From this search on " + when(r.cachedAt) + ". Waiting for Outlook to confirm.",
          text: "Earlier search"
        });
      } else if (r.fallback) {
        statusBadge = el("span", {
          class: "pass warn",
          title: "Found by retrying as plain words: this search\u2019s filters (people, dates, categories\u2026) were not applied to this email. Check it."
        }, [ic("warning"), "Plain words"]);
      }

      // Not role=button: a card holds its own buttons (the conversation's "+N"), which a button can't.
      return el("div", { class: cls, tabindex: "0", "data-key": r.key, role: "article", "aria-label": rowLabel(r, isMe) }, [
        el("div", { class: "gn-accent" }),
        el("div", { class: "gn-av", "aria-hidden": "true", text: senderInitials(r.from, isMe) }),
        el("div", { class: "gn-mid" }, [
          el("div", { class: "gn-r1" }, [
            el("span", { class: "gn-from", title: (r.from || "") + (isMe ? " (you)" : "") }, [
              isMe ? el("span", { class: "me", text: "Me" }) : DeepScore.highlightNodes(r.from || "(unknown)", ai)
            ]),
            r.folder ? el("span", { class: "gn-folder", text: r.folder }) : null,
            icons.length ? el("span", { class: "gn-icons" }, icons) : null
          ]),
          el("div", { class: "gn-subj" }, [
            r.isNew ? el("span", { class: "badge new", title: "Not in this search\u2019s results on " + when(r.newSince), text: "New" }) : null,
            el("span", { class: "subjtext" }, [DeepScore.highlightNodes(r.subject || "(no subject)", ai)]),
            threadButton(r)
          ]),
          el("div", { class: "gn-prev" }, [DeepScore.highlightNodes(r.preview || (r.subject ? "" : r.text), ai)])
        ]),
        el("div", { class: "gn-right" }, [
          el("span", { class: "gn-date", title: r.ts ? new Date(r.ts).toLocaleString() : (r.date || ""), text: fmtDate(r) }),
          el("div", { class: "gn-badges" }, [
            statusBadge,
            ...visibleHits,
            el("span", { class: "gn-sc", title: "Score " + scoreNum + " / 100", text: String(scoreNum) })
          ])
        ])
      ]);
    };

    syncSortScope();
    const frag = document.createDocumentFragment();
    if (groupBy === "none") {
      frag.appendChild(el("div", { class: "gn-cards" }, list.map(makeCard)));
      wrap.replaceChildren(frag);
      return;
    }

    const groups = new Map();
    list.forEach((row) => {
      const r = threadView.childOf.get(row.key) || row; // a thread stays together, in its first email's group
      let key;
      if (groupBy === "band") key = bandName(Math.max(0, Math.min(100, Number(r.score) || 0)));
      else if (groupBy === "year") key = r.ts ? String(new Date(r.ts).getFullYear()) : "Unknown date";
      else key = r.folder || "Other";
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(row);
    });

    let entries = Array.from(groups.entries());
    if (groupBy === "band") {
      entries.sort((a, b) => bandOrder.indexOf(a[0]) - bandOrder.indexOf(b[0]));
    } else if (groupBy === "year") {
      const asc = sort.key === "date" && sort.dir > 0;
      entries.sort((a, b) => {
        const na = Number(a[0]) || 0, nb = Number(b[0]) || 0;
        if (!na && !nb) return 0;
        if (!na) return 1;
        if (!nb) return -1;
        return asc ? na - nb : nb - na;
      });
    } else if (groupBy === "folder") {
      entries.sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0]));
    }

    const hasStronger = entries.some(([t]) => t !== "Weaker matches (<25)");
    entries.forEach(([title, rows]) => {
      const defaultOpen = !(groupBy === "band" && title === "Weaker matches (<25)" && hasStronger);
      const isOpen = collapsedGroups.has(title) ? false : openedGroups.has(title) ? true : defaultOpen;
      const grp = el("details", { class: "gn-grp", open: isOpen ? "" : null }, [
        el("summary", null, [
          el("span", { class: "gn-chev", "aria-hidden": "true", text: "\u25be" }),
          el("span", { text: title }),
          el("span", { class: "gn-cnt", text: String(rows.length) })
        ]),
        el("div", { class: "gn-cards" }, rows.map(makeCard))
      ]);
      let lastOpen = isOpen;
      grp.addEventListener("toggle", () => {
        if (grp.open === lastOpen) return;
        lastOpen = grp.open;
        if (grp.open) { collapsedGroups.delete(title); openedGroups.add(title); }
        else { openedGroups.delete(title); collapsedGroups.add(title); }
      });
      frag.appendChild(grp);
    });
    wrap.replaceChildren(frag);
  }

  function renderPeek(list, ai, meName, attachOnly, when) {
    const panel = $("peekPanel");
    if (!panel) return;
    panel.hidden = !peekOpen;
    if (!peekOpen) return;
    if (!list.length) {
      panel.replaceChildren(el("div", { class: "pk-empty", text: "No emails to inspect." }));
      return;
    }
    let r = list.find((x) => x.key === selectedKey);
    if (!r) { r = list[0]; selectedKey = r.key; }
    const scoreNum = Math.max(0, Math.min(100, Number(r.score) || 0));
    const band = scoreNum >= 75 ? "s4" : scoreNum >= 50 ? "s3" : scoreNum >= 25 ? "s2" : "s1";
    const p = (job && job.passes || [])[r.pass] || {};
    const isMe = meName && sameName(r.from, meName);
    const metaParts = [
      isMe ? "Me" : (r.from || "(unknown)"),
      r.ts ? new Date(r.ts).toLocaleString(undefined, { year: "numeric", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }) : (r.date || "")
    ];
    if (r.folder) metaParts.push(r.folder);
    if (r.attachment) metaParts.push("Attachment");
    if (r.unread) metaParts.push("Unread");
    if (r.flagged) metaParts.push("Flagged");
    if (r.important) metaParts.push("Important");

    const openBtn = el("button", { type: "button", class: "ds-btn primary pk-open" }, [
      el("span", { text: "Open in Outlook" }),
      ic("open")
    ]);
    openBtn.addEventListener("click", () => openKey(r.key));

    panel.replaceChildren(
      el("div", { class: "pk-head" }, [
        el("span", { class: "pk-badge " + band, text: "Score " + scoreNum + " / 100" }),
        el("span", { class: "pass", text: passLabel(p, r) || (attachOnly(r) ? "Likely in attachment" : "") })
      ]),
      el("div", { class: "pk-subj" }, [
        r.isNew ? el("span", { class: "badge new", title: "Not in this search\u2019s results on " + when(r.newSince), text: "New" }) : null,
        DeepScore.highlightNodes(r.subject || "(no subject)", ai)
      ]),
      el("div", { class: "pk-meta", text: metaParts.filter(Boolean).join(" \u00b7 ") }),
      el("div", { class: "pk-box" }, [
        DeepScore.highlightNodes(r.preview || (r.subject ? "(No preview available)" : r.text), ai)
      ]),
      el("div", { class: "pk-why" }, [
        el("b", { text: "Why this score?" }),
        document.createTextNode(buildScoreWhy(r, p))
      ]),
      el("div", { class: "pk-tags" }, hitsNodes(r.hits || [], r)),
      openBtn
    );
  }

  // Undo every filter of this page that can hide emails (the search itself is unchanged).
  function showAllHidden() {
    FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = false; });
    $("includeAttach").checked = true;
    $("filter").value = "";
    $("folderFilter").value = "all";
    $("hideGrey").checked = false;
    $("showMismatch").checked = true;
    if (off.size) { off.clear(); rescoreAll(); renderTermChips(); }
    renderTable();
  }
  const FLAG_LABEL = { attachment: "Has attachment", unread: "Unread", flagged: "Flagged", important: "Important" };
  function renderActiveFiltersBar() {
    const bar = $("activeFiltersBar");
    if (!bar) return;
    const chips = [];
    const addChip = (label, onClear) => {
      const b = el("button", { type: "button", class: "active-chip", title: "Click to remove filter" }, [
        el("span", { text: label }),
        el("span", { "aria-hidden": "true", text: "\u00d7" })
      ]);
      b.addEventListener("click", onClear);
      chips.push(b);
    };
    const flagLabels = { attachment: "Has attachment", unread: "Unread", flagged: "Flagged", important: "Important" };
    FLAG_KEYS.forEach((k) => {
      if ($("flag_" + k).checked) addChip(flagLabels[k], () => { $("flag_" + k).checked = false; renderTable(); });
    });
    const fVal = $("folderFilter").value;
    if (fVal && fVal !== "all") {
      const fText = $("folderFilter").options[$("folderFilter").selectedIndex].textContent;
      addChip("Folder: " + fText, () => { $("folderFilter").value = "all"; renderTable(); });
    }
    if ($("hideGrey").checked) addChip("Hide greyed", () => { $("hideGrey").checked = false; renderTable(); });
    // Unticked "Include … found in attachments" hides emails too: show it like the other filters.
    if (!$("attachOnlyWrap").hidden && !$("includeAttach").checked) {
      addChip("Attachment-only matches hidden", () => { $("includeAttach").checked = true; renderTable(); });
    }
    off.forEach((norm) => {
      const t = info && info.terms.find((x) => x.norm === norm);
      addChip("Excluded term: " + (t ? t.text : norm), () => {
        off.delete(norm);
        rescoreAll();
        renderTermChips();
        renderTable();
      });
    });
    if (chips.length > 1) {
      const clearAll = el("button", { type: "button", class: "active-chip clear-all", text: "Clear all" });
      clearAll.addEventListener("click", () => {
        FLAG_KEYS.forEach((k) => { $("flag_" + k).checked = false; });
        $("folderFilter").value = "all";
        $("hideGrey").checked = false;
        if (!$("attachOnlyWrap").hidden) $("includeAttach").checked = true;
        if (off.size) { off.clear(); rescoreAll(); renderTermChips(); }
        renderTable();
      });
      chips.push(clearAll);
    }
    bar.hidden = !chips.length;
    bar.replaceChildren(...chips);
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
  const PASS_SHORT = { quoted: "Exact", exact: "As typed", unquoted: "Exact", forms: "Word forms", typos: "Typo", any: "Any word", slice: "Split by date" };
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
            String(ex.attachTerms || "") !== String(r.attachTerms || "") ||
            String(ex.wordsIn || "") !== String(r.wordsIn || "") || String(ex.wordsOut || "") !== String(r.wordsOut || "")) {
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
    if (e.target.closest && (e.target.closest("#tbody") || e.target.closest("#cardsView"))) hoverUntil = Date.now() + 1500;
  });
  function userIsReading() {
    return window.scrollY > 40 || Date.now() < hoverUntil || document.activeElement === $("filter") ||
      (document.activeElement && document.activeElement.closest && (document.activeElement.closest("#tbody") || document.activeElement.closest("#cardsView")));
  }
  function refresh(force) {
    const { changed, added } = absorbRows();
    if (!resultsShown || (!changed && !force)) return;
    if (!force && userIsReading()) {
      // Don't move rows under the reader: offer the new ones instead.
      if (added > 0) {
        pending += added;
        $("pill").replaceChildren(ic("arrowUp"), el("span", { text: pending + " new result" + (pending > 1 ? "s" : "") }));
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
    const pushMsg = (iconName, kids, pin) => msgs.push({ kind: iconName === "warning" ? "warn" : "info", iconName, kids, pin: !!pin });
    if (job.outlookHidden && job.status === "running") {
      pushMsg("warning", [
        el("b", { text: "Paused:" }),
        " Your browser pauses Outlook when its tab is hidden or covered.",
        EMBED ? " It continues when you come back to this tab." : " ",
        EMBED ? null : el("button", { type: "button", class: "linkbtn", id: "focusOutlookMsg", text: "Show Outlook to continue" })
      ]);
    }
    const sugg = liveSugg || job.suggestions || [];
    if (sugg.length) {
      const kids = ["Did you mean "];
      sugg.forEach((x, idx) => {
        if (idx > 0) kids.push(", ");
        kids.push(el("b", { text: x.fix }), " for \u201c" + x.word + "\u201d");
      });
      kids.push("? Emails with that spelling are included and ranked near the top.");
      pushMsg("info", kids);
    }
    if (job.status === "done" && Object.values(job.passInfo || {}).some((x) => x && x.suggested)) {
      pushMsg("info", [
        "Only emails with all your words were searched. ",
        el("button", { type: "button", class: "linkbtn", id: "anyWordsMsg", text: "Also find emails with any of your words" })
      ], true); // never folded away behind "1 more note": it is the way to the rest of the results
    }
    if (job.status === "done" && job.reusedAt && job.finished && job.reusedAt > job.finished) {
      pushMsg("history", [
        "Shown again from your search at " + new Date(job.finished).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }) + ". ",
        el("button", { type: "button", class: "linkbtn", id: "refreshMsg", text: "Search Outlook again" })
      ]);
    }
    // Remembered emails shown while Outlook is searched; gone once Outlook has confirmed them all.
    const unconfirmed = scored.filter((r) => r.cached && !r.confirmed && !r.gone).length;
    if (job.cache && (job.cache.earlier || job.cache.related) && job.status !== "done" && (unconfirmed || !scored.length)) {
      pushMsg("history", [
        el("b", { text: "Saved results." }),
        " Showing " + (job.cache.earlier + job.cache.related) + " emails remembered from earlier searches" +
          (job.cache.priorAt ? " (last run " + new Date(job.cache.priorAt).toLocaleString() + ")" : "") +
          (job.cache.since
            ? "; checking Outlook only for mail received since the last search (" + new Date(job.cache.since).toLocaleDateString() + "). Press Refresh to search the whole mailbox again."
            : "; searching the whole mailbox again to confirm them.")
      ]);
    }
    if (job.status === "done" && job.cache && job.cache.prior) {
      const nNew = scored.filter((r) => r.isNew).length, nGone = scored.filter((r) => r.gone).length;
      pushMsg("history", [
        "Compared with this search on " + new Date(job.cache.priorAt).toLocaleString() + ": ",
        el("b", { text: nNew + " new" }),
        (nGone ? ", " + nGone + " no longer found" : "") + "."
      ]);
    }
    if (job.outlookCorrected && !scored.length) {
      pushMsg("warning", [
        "Outlook found nothing for what you typed and offered results for ",
        el("b", { text: "\u201c" + job.outlookCorrected + "\u201d" }),
        " instead. Those are not shown, because they are not matches for your words."
      ]);
    }
    if (job.fallbacks && job.fallbacks.length) {
      const names = job.fallbacks.map((i) => ((job.passes || [])[i] || {}).label).filter(Boolean);
      const pf = personFilters();
      const people = (pf.from.length || pf.notFrom.length ? ["From"] : []).concat(pf.to.length ? ["To"] : []);
      const allFallback = scored.length > 0 && scored.every((r) => r.fallback);
      const scopeNode = allFallback && (job.passes || []).length > 1
        ? "any of your search steps"
        : el("b", { text: names.join(", ") });
      const kids = [
        "No email matched everything for ",
        scopeNode,
        ", so it was retried as plain words, which ignores " + (people.length ? people.join(" and ") + " and other filters" : "filters") + ". ",
        lastMismatch > 0 && !$("showMismatch").checked ? lastMismatch + " of those emails don\u2019t match your filters and are hidden. " : null
      ];
      if (pf.to.length) {
        kids.push("To can\u2019t be checked here: rows marked ", el("b", { text: "Plain words" }), " may not be to " + pf.to.join(" or ") + ".");
      } else {
        kids.push("Rows found this way are marked ", el("b", { text: "Plain words" }), ".");
      }
      pushMsg("warning", kids);
    }
    if (info.locals && info.locals.length) {
      pushMsg("info", [
        "Outlook can't search inside words, so emails without ",
        el("b", { text: info.locals.map((l) => l.text).join(", ") }),
        " in the sender, subject or preview are hidden here."
      ]);
    }
    if (job.status === "done" && job.stoppedByUser) {
      const ran = stepsRun(), all = stepCount();
      pushMsg("warning", [
        "You stopped the search" + (all ? " after step " + Math.max(1, ran) + " of " + all : "") + ", so some matches may be missing. ",
        el("button", { type: "button", class: "linkbtn", id: "refreshMsg", text: "Finish the search" })
      ]);
    }
    const wantFlags = FLAG_KEYS.filter((k) => $("flag_" + k).checked);
    if (job.status === "done" && (job.truncated || (!job.history && scored.length >= 250))) {
      const ours = job.truncated && (job.max || 0) < 1000;
      const head = job.truncated
        ? (ours ? "The search stopped at your limit of " + job.max + " emails (\u201cCollect up to\u201d in Settings), so some matches may be missing."
                : "The search stopped at " + job.max + " emails, so some matches may be missing.")
        : "Outlook returns about 1,000 results per search at most, so older emails may be missing.";
      const btnGroups = [];
      if (job.truncated && wantFlags.length && lastFlagHidden > 0) {
        btnGroups.push([
          el("button", { type: "button", class: "linkbtn", id: "redoFilters", text: "Search again with your filters sent to Outlook" }),
          " (quick: " + lastFlagHidden + " of the emails collected don\u2019t match them)"
        ]);
      }
      if (!job.history) {
        btnGroups.push([
          el("button", { type: "button", class: "linkbtn", id: "digOlder", text: "Search again split by date" }),
          " (slower: one search per year, quarter or month)"
        ]);
      }
      const kids = [head];
      if (btnGroups.length) {
        kids.push(" ");
        btnGroups.forEach((grp, idx) => {
          if (idx > 0) kids.push(". Or ");
          kids.push(...grp);
        });
        kids.push(".");
      }
      // Missing results must never be folded away behind "1 more note".
      pushMsg(job.truncated ? "warning" : "history", kids);
    }
    const shown = (m) => m.kind === "warn" || m.pin; // always visible
    const order = msgs.map((_, i) => i).sort((a, b) => (shown(msgs[a]) ? 0 : 1) - (shown(msgs[b]) ? 0 : 1) || a - b);
    const keep = Math.max(1, order.filter((i) => shown(msgs[i])).length);
    const folded = Math.max(0, order.length - keep);
    const dymNodes = order.map((i, n) => {
      const m = msgs[i];
      return el("div", { class: "msg " + m.kind + (n >= keep ? " more" : "") }, [ic(m.iconName), el("span", null, m.kids)]);
    });
    if (folded) {
      dymNodes.push(el("div", null, [
        el("button", {
          type: "button",
          class: "linkbtn msgmore",
          id: "msgMore",
          text: msgsOpen ? "Fewer notes \u25b4" : folded + " more note" + (folded === 1 ? "" : "s") + " \u25be"
        })
      ]));
    }
    $("dym").replaceChildren(...dymNodes);
    $("dym").classList.toggle("open", msgsOpen);
    $("dym").hidden = !msgs.length;
    const mm = $("msgMore");
    if (mm) mm.addEventListener("click", () => { msgsOpen = !msgsOpen; renderMessages(); });
    const dig = $("digOlder");
    if (dig) dig.addEventListener("click", () => newSearch(job.raw, { history: true, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null }));
    const aw = $("anyWordsMsg");
    if (aw) aw.addEventListener("click", () => newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, anyWords: true }));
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
  // Steps (as listed) that have started reporting, and how many steps there are.
  function stepsRun() {
    const passes = job.passes || [], info = job.passInfo || {};
    const order = Array.isArray(job.order) && job.order.length === passes.length ? job.order : passes.map((_, i) => i);
    return stepGroups(passes, order).filter((g) => g.ids.some((k) => info[k])).length;
  }
  function stepCount() {
    const passes = job.passes || [];
    return stepGroups(passes, passes.map((_, i) => i)).length;
  }
  function finishDock() {
    toDock("expand"); // results are in: make sure a collapsed dock opens again
    renderSteps();
    renderMessages();
    stopLoading();
    clearInterval(watchdogTimer);
    shownDone = true;
    // A search that ended in an error keeps saying why under the results (not only in a passing toast).
    $("note").textContent = (job.status === "error" && job.error ? job.error + " " : "") +
      (job.truncated ? "Stopped at " + job.max + " emails (change the limit in Settings). " : "") +
      (job.stoppedByUser ? "Stopped early from the Outlook tab. " : "") +
      "Score = how well each search word matches (exact beats other forms, typos and part-of-word), where it is (subject, then the email's text, then an attachment; the sender counts a little less than the text), and how often it shows. A word that doesn't show but is surely in the email (the step that found it requires it, or Outlook confirmed it) counts like a word in the text; one Outlook confirmed is not in it is struck through; a word that may or may not be there (marked with ?) counts for little. Previews are the short excerpt (about 200 characters) that Outlook shows in its own list, not the full email: open the email to read the rest.";
    $("dockTip").textContent = "";
    const ran = stepsRun();
    $("dockSub").textContent = job.stoppedByUser
      ? "Stopped after step " + Math.max(1, ran || (job.passStep || 0) + 1) + " of " + (stepCount() || job.passCount || 1) + " \u00b7 " + scored.length + " emails. Refresh to finish the search."
      : "Search complete \u00b7 " + scored.length + " emails";
    $("dock").classList.add("finished");
    $("dockFill").style.width = "100%";
    $("dockFill").classList.remove("working");
    $("fill").classList.remove("working");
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
  let paintedSent = false;
  function onJob(j) {
    if (!j) return;
    const sig = [j.status, j.phase, j.passIndex, j.progress, j.count].join("|");
    if (DBG && sig !== lastLogged) { lastLogged = sig; rlog("onJob", { status: j.status, phase: j.phase, pass: j.passIndex, progress: j.progress, count: j.count, cancelled: j.cancelled }); }
    job = j;
    // The dock shows a placeholder until the page has drawn something (not a blank frame).
    if (!paintedSent) { paintedSent = true; requestAnimationFrame(() => requestAnimationFrame(() => toDock("painted"))); }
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
  function openKey(key) {
    if (!key) return;
    if (!canOpen()) { toast("You can open emails once the search has finished."); return; }
    toast("Opening in Outlook\u2026");
    chrome.runtime.sendMessage({ type: "openResult", jobId, key }, (r) => {
      if (r && !r.ok) toast(r.error || "Couldn't open that email.");
      else if (r && r.ok) toDock("collapse"); // Outlook is right here: get out of the way
    });
  }
  function selectOrOpen(key) {
    if (!key) return;
    if (peekOpen) {
      selectedKey = key;
      document.querySelectorAll("#cardsView .gn-card.sel, #tbody tr.sel").forEach((n) => n.classList.remove("sel"));
      const selCard = $("cardsView").querySelector('[data-key="' + CSS.escape(key) + '"]');
      if (selCard) selCard.classList.add("sel");
      const selRow = $("tbody").querySelector('tr[data-key="' + CSS.escape(key) + '"]');
      if (selRow) selRow.classList.add("sel");
      if (info) {
        const ai = activeInfo();
        const hasWords = !!(ai.terms && ai.terms.length);
        const attachOnly = (r) => hasWords && Array.isArray(r.hits) && !r.hits.some((h) => h.kind) && r.hits.some((h) => h.attach);
        const when = (t) => (t ? new Date(t).toLocaleDateString(undefined, { month: "short", day: "numeric" }) : "");
        renderPeek(lastRenderedList, ai, myName(), attachOnly, when);
      }
      return;
    }
    openKey(key);
  }
  // With groups on, the sort only reorders emails inside each group: the Sort tooltip says so, unless the group
  // order already follows the sort (bands follow Best match, years follow the date sort).
  const SORT_TIP = "Change the order of the list. Best match uses the score.";
  function syncSortScope() {
    const wrap = $("sortByWrap");
    if (!wrap) return;
    const word = { band: "band", year: "year", folder: "folder" }[groupBy];
    const follows = (groupBy === "band" && sort.key === "score") || (groupBy === "year" && sort.key === "date");
    wrap.title = resultsLayout === "cards" && word && !follows
      ? SORT_TIP + " Groups keep their " + word + " order, so this sorts the emails inside each " + word + ". Set Group to Flat to sort the whole list."
      : SORT_TIP;
  }
  function syncLayoutUI() {
    const isCards = resultsLayout === "cards";
    $("cardsView").hidden = !isCards;
    $("tableWrap").hidden = isCards;
    $("groupByWrap").hidden = !isCards;
    $("groupBy").value = groupBy;
    syncSortScope();
    $("peekToggle").setAttribute("aria-pressed", String(peekOpen));
    $("peekToggle").title = peekOpen ? "Close Quick-Peek inspector" : "Open Quick-Peek inspector";
    $("peekPanel").hidden = !peekOpen;
    const hint = $("legendHint");
    if (hint) {
      hint.textContent = peekOpen
        ? "Click to inspect in Quick-Peek \u00b7 Double-click to open in Outlook"
        : (isCards ? "Select a card to open it in Outlook" : "Select a row to open it in Outlook");
    }
  }
  function setPeekOpen(next) {
    peekOpen = !!next;
    try { chrome.storage.local.set({ "ds:peekOpen": peekOpen }); } catch (e) { /* ignore */ }
    syncLayoutUI();
    if (resultsShown) renderTable();
  }
  $("peekToggle").addEventListener("click", () => setPeekOpen(!peekOpen));
  $("groupBy").addEventListener("change", () => {
    groupBy = $("groupBy").value || "band";
    try { chrome.storage.sync.set({ groupBy }); } catch (err) { /* ignore */ }
    if (resultsShown) renderTable();
  });
  $("tbody").addEventListener("click", (e) => {
    const tr = e.target.closest("tr[data-key]");
    if (tr) selectOrOpen(tr.dataset.key);
  });
  $("tbody").addEventListener("dblclick", (e) => {
    if (!peekOpen) return;
    const tr = e.target.closest("tr[data-key]");
    if (tr) openKey(tr.dataset.key);
  });
  $("tbody").addEventListener("keydown", (e) => {
    const tr = e.target.closest("tr[data-key]");
    if (e.key === "Enter" && tr) {
      if (peekOpen && selectedKey === tr.dataset.key) openKey(tr.dataset.key);
      else selectOrOpen(tr.dataset.key);
    }
  });
  $("cardsView").addEventListener("click", (e) => {
    const card = e.target.closest(".gn-card[data-key]");
    if (card) selectOrOpen(card.dataset.key);
  });
  $("cardsView").addEventListener("dblclick", (e) => {
    if (!peekOpen) return;
    const card = e.target.closest(".gn-card[data-key]");
    if (card) openKey(card.dataset.key);
  });
  $("cardsView").addEventListener("keydown", (e) => {
    const card = e.target.closest(".gn-card[data-key]");
    if (e.key === "Enter" && card) {
      if (peekOpen && selectedKey === card.dataset.key) openKey(card.dataset.key);
      else selectOrOpen(card.dataset.key);
    }
  });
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
    $("termChips").replaceChildren(...terms.map((t) => {
      const on = !off.has(t.norm);
      const label = t.local ? "*" + t.text : t.phrase ? "\u201c" + t.text + "\u201d" : t.text;
      return el("button", {
        type: "button",
        class: "term-chip",
        "aria-pressed": String(on),
        "data-norm": t.norm,
        title: on ? "Click to switch off: emails that only matched this are greyed and scores ignore it" : "Click to switch back on"
      }, [
        ic("check"),
        el("span", { text: label }),
        el("span", { class: "n", text: String(counts.get(t.norm) || 0) })
      ]);
    }));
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

  // Filters popover (Attachment / Unread / Flagged / Important + Folder + Score using)
  let filtersOpen = false;
  function activeFilterCount() {
    let n = off.size;
    if ($("hideGrey").checked) n++;
    FLAG_KEYS.forEach((k) => { if ($("flag_" + k).checked) n++; });
    if ($("folderFilter").value && $("folderFilter").value !== "all") n++;
    if (!$("attachOnlyWrap").hidden && !$("includeAttach").checked) n++;
    if (!$("mismatchWrap").hidden && $("showMismatch").checked) n++;
    return n;
  }
  function syncFiltersDrawer() {
    const panel = $("filtersPanel"), btn = $("filtersToggle");
    if (!panel || !btn) return;
    btn.hidden = false;
    panel.hidden = !filtersOpen;
    btn.setAttribute("aria-expanded", String(filtersOpen));
    const n = activeFilterCount();
    btn.classList.toggle("active", n > 0 || filtersOpen);
    btn.replaceChildren(ic("filter"), el("span", { text: "Filters" + (n ? " (" + n + ")" : "") + " \u25be" }));
  }
  $("filtersToggle").addEventListener("click", (e) => {
    e.stopPropagation();
    filtersOpen = !filtersOpen;
    syncFiltersDrawer();
  });
  document.addEventListener("click", (e) => {
    if (!filtersOpen) return;
    const pop = $("filtersPopWrap");
    const inside = (typeof e.composedPath === "function" && e.composedPath().includes(pop))
      || !!(e.target && e.target.closest && e.target.closest("#filtersPopWrap"));
    if (!inside) {
      filtersOpen = false;
      syncFiltersDrawer();
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && filtersOpen) {
      filtersOpen = false;
      syncFiltersDrawer();
      $("filtersToggle").focus();
    }
  });

  document.querySelectorAll("th[data-sort]").forEach((th) => th.addEventListener("click", () => {
    const k = th.dataset.sort;
    sort = { key: k, dir: sort.key === k ? -sort.dir : (k === "score" || k === "date" || k === "occ" ? -1 : 1) };
    renderTable();
  }));
  $("folderFilter").addEventListener("change", renderTable);
  $("refresh").addEventListener("click", () => {
    if (!job) return;
    newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: $("folderFilter").value || "all", form: job.form || null, force: true, anyWords: !!job.anyWords });
  });
  // Typing in the filter redraws once the typing pauses, not on every key.
  let filterTimer = null;
  $("filter").addEventListener("input", () => { clearTimeout(filterTimer); filterTimer = setTimeout(renderTable, 150); });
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
    if (!lastExportList.length) { toast("No visible rows to export."); return; }
    const lines = [["Score", "Hits", "Date", "From", "Subject", "Preview", "Matched", "Found by", "New", "Unread", "Attachment", "Flagged", "Important"].map(cell).join(",")];
    lastExportList.forEach((r) => lines.push([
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
      anyWords: !!(opts && opts.anyWords),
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
  $("retry").addEventListener("click", () => job && newSearch(job.raw, { history: !!job.history, fuzzy: job.fuzzy, folder: job.folder || "all", form: job.form || null, force: true, anyWords: !!job.anyWords }));

  // ---------- save this search (encrypted in local storage via background) ----------
  function renderSave() {
    chrome.runtime.sendMessage({ type: "getHistory" }, (res) => {
      if (chrome.runtime.lastError || !res) return;
      const saved = res.saved || [];
      const on = !!job && saved.some((x) => x.q === job.raw);
      $("save").replaceChildren(ic(on ? "starFilled" : "star"), el("span", { text: on ? "Saved" : "Save search" }));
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
    if (area === "session" && (changes[KEY] || changes[ROWS])) {
      sawStorageChange = true;
      if (changes[ROWS]) jobRows = changes[ROWS].newValue || [];
      if (changes[KEY]) jobMeta = changes[KEY].newValue;
      if (jobMeta) onJob(withRows(jobMeta));
    }
    if (area === "sync" && (changes.resultsLayout || changes.groupBy)) {
      if (changes.resultsLayout) resultsLayout = changes.resultsLayout.newValue === "table" ? "table" : "cards";
      if (changes.groupBy && ["band", "year", "folder", "none"].includes(changes.groupBy.newValue)) groupBy = changes.groupBy.newValue;
      syncLayoutUI();
      if (resultsShown) renderTable();
    }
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
      if (j) { jobMeta = j; jobRows = j.rows || []; onJob(j); }
    }, 400);
  }
  (async () => {
    try { settings = Object.assign({}, DeepSearch.DEFAULTS, await readStorage("sync", null)); }
    catch (e) { rlog("start.sync.error", { error: String(e && e.message || e) }); settings = Object.assign({}, DeepSearch.DEFAULTS); }
    resultsLayout = settings.resultsLayout === "table" ? "table" : "cards";
    groupBy = ["band", "year", "folder", "none"].includes(settings.groupBy) ? settings.groupBy : "band";
    try {
      const loc = await readStorage("local", "ds:peekOpen");
      peekOpen = !!loc["ds:peekOpen"];
    } catch (e) { peekOpen = false; }
    syncLayoutUI();
    syncFiltersDrawer();
    let initial = null, usedFallback = false;
    try {
      const r = await readStorage("session", [KEY, ROWS]);
      jobMeta = r[KEY] || null;
      jobRows = r[ROWS] || (jobMeta && jobMeta.rows) || [];
      initial = withRows(jobMeta);
      rlog("session.get", { found: !!initial, status: initial && initial.status });
    } catch (e) {
      rlog("start.session.error", { error: String(e && e.message || e) });
    }
    if (!initial) {
      initial = await fetchJobFromBg();
      usedFallback = !!initial;
      if (initial) { jobMeta = initial; jobRows = initial.rows || []; }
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

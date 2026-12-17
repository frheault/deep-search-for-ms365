// Shared query builder. Loaded by the background worker (importScripts),
// the popup, the options page and the Outlook content script.
//
// Syntax (Omnisearch-like):
//   budget report        both words (any form: report, reports, reporting...)
//   +budget report       budget MUST be there, report is optional (ranks higher)
//   budget OR forecast   either word;   AND is also accepted
//   (a OR b) AND c       parentheses group
//   -draft  NOT draft    exclude
//   "annual review"      exact phrase (no variants)
//   report*              prefix, typed by hand
//   from:marie  subject:invoice  received:last week  hasattachments:yes
(function (root) {
  "use strict";

  const DEFAULTS = {
    targets: { outlook: true, m365: false, sharepoint: false },
    resultsLayout: "cards",   // "cards" (Outlook-native grouped cards) | "table" (compact table)
    groupBy: "band",          // "band" | "year" | "folder" | "none"
    maxResults: 300,
    historyYears: 3,          // "Split by date": how far back to go
    sliceBy: "year",          // "Split by date": one search per year | quarter | month
    cache: true,              // remember searches (hashes on disk, text in memory only)
    dimOutlook: true,         // grey out the Outlook page while a search is driving it
    checkAttachments: false,  // after the search, ask Outlook which hidden words are in attachments (extra searches; off by default)
    checkWords: true,         // after the search, one search per word family: which emails contain a word that does not show
    serverFilters: false,     // Has attachment / Unread / Flagged / Important go to Outlook's search (true) or filter the results page (false)
    cacheDays: 30,            // days to retain hashed cache and encrypted search history
    theme: "system",          // system | light | dark
    // reportMode: dock (bottom panel in the Outlook tab, the default) | window | tab. Not listed here
    // on purpose: an unset value means "dock", unless an older version saved reportInWindow: false.
    reportInWindow: true,
    panelWidth: 540,          // px: width of the Deep Search window under Outlook's search bar
    loadingMessages: "tips",  // tips | playful | off
    sharepointHost: "",
    outlookHost: "outlook.office.com",
    m365Host: "m365.cloud.microsoft",
    wordForms: true,       // plural / singular (English and French)
    stemming: true,        // meeting -> meet* (prefix match on the stem)
    includeSynonyms: true,
    typos: 8,              // likely misspellings to try per word in the typo pass (0 = off)
    relax: true,           // last pass: any of your words instead of all
    synonyms: [
      // Finance, purchasing & admin
      "invoice, bill, receipt, facture",
      "budget, forecast, estimate, prévision",
      "reimbursement, expense, claim, remboursement",
      "purchase, procurement, order, achat",
      "quote, quotation, bid, soumission",
      "salary, payroll, stipend, salaire",
      "tax, fiscal, audit",
      // Meetings, scheduling & projects
      "meeting, call, sync, réunion",
      "agenda, minutes, notes",
      "deadline, due, cutoff, échéance",
      "schedule, timeline, calendar, calendrier",
      "milestone, deliverable, target, jalon",
      "update, status, progress, suivi",
      "task, action, ticket, tâche",
      "project, initiative, program, projet",
      // Contracts, approvals & governance
      "contract, agreement, mou, contrat",
      "approval, signoff, authorization, approbation",
      "policy, guideline, procedure, politique",
      "compliance, regulation, governance, conformité",
      "confidential, nda, privacy, confidentiel",
      "committee, board, council, comité",
      // Documents, communication & HR
      "report, summary, brief, rapport",
      "draft, version, revision, brouillon",
      "feedback, review, comment, rétroaction",
      "proposal, pitch, application, proposition",
      "presentation, slides, deck, présentation",
      "attachment, enclosure, file, fichier",
      "hiring, recruitment, candidate, recrutement",
      "resume, cv, bio",
      "onboarding, orientation, training, formation",
      "vacation, leave, pto, congé",
      "travel, flight, hotel, voyage",
      // Academic & research
      "paper, manuscript, article, preprint",
      "thesis, dissertation, mémoire, thèse",
      "grant, funding, fellowship, bourse, subvention",
      "conference, symposium, workshop, colloque",
      "abstract, poster, talk, résumé",
      "journal, publication, proceedings, revue",
      "reviewer, referee, peer, évaluateur",
      "citation, reference, bibliography, bibliographie",
      "ethics, irb, cer, éthique",
      "dataset, corpus, benchmark, données",
      "experiment, trial, study, expérience",
      "method, methodology, protocol, protocole",
      "lab, laboratory, laboratoire",
      "student, trainee, intern, étudiant",
      "supervisor, advisor, mentor, directeur",
      "course, class, lecture, cours",
      "syllabus, curriculum, outline",
      "exam, quiz, midterm, examen",
      "grade, mark, transcript",
      "tuition, scholarship, award, prix",
      "faculty, department, dean, faculté",
      "sabbatical, tenure, promotion, permanence",
      // IT, access & support
      "access, permission, credentials, accès",
      "password, login, mfa, connexion",
      "server, cluster, compute, serveur",
      "bug, issue, outage, incident",
      "software, license, tool, logiciel"
    ].join("\n")
  };

  const STOPWORDS = new Set(
    ("a an and are as at be by for from has have i in is it of on or the to was " +
     "were with this that le la les de des du un une et ou en pour dans sur au aux")
      .split(" ")
  );

  const FIELDS = "from|to|cc|bcc|subject|body|attachment|attachments|hasattachments|received|sent|" +
    "category|participants|kind|filename|filetype|author|title|path|importance|isread|isflagged|hasattachment";
  const FIELD_RE = new RegExp("^(" + FIELDS + "):", "i");
  // Fields whose value is text, so word forms make sense.
  const TEXT_FIELD_RE = /^(subject|body|attachment|attachments|filename|title)$/i;

  // ---------- word forms ----------

  const IRREGULAR = {
    person: "people", child: "children", man: "men", woman: "women", mouse: "mice",
    analysis: "analyses", criterion: "criteria", datum: "data", index: "indices",
    thesis: "theses", appendix: "appendices", oeil: "yeux", travail: "travaux"
  };
  const IRREGULAR_REV = Object.fromEntries(Object.entries(IRREGULAR).map(([a, b]) => [b, a]));

  // Plurals, stems and typo guesses follow English and French: a word with letters of another script
  // (日本語, привет, Ελλάδα) is searched as typed, never with a made-up "s" or a cut stem.
  const OTHER_SCRIPT = /(?![\p{Script=Latin}])\p{L}/u;
  function wordForms(w) {
    const lw = w.toLowerCase();
    const out = new Set([lw]);
    if (OTHER_SCRIPT.test(lw)) return [...out];
    if (IRREGULAR[lw]) out.add(IRREGULAR[lw]);
    if (IRREGULAR_REV[lw]) out.add(IRREGULAR_REV[lw]);
    if (lw.length < 3 || /\d/.test(lw)) return [...out];

    // plural -> singular
    if (/[^aeiou]ies$/.test(lw)) out.add(lw.slice(0, -3) + "y");          // policies -> policy
    else if (/(ss|x|z|ch|sh)es$/.test(lw)) out.add(lw.slice(0, -2));      // boxes -> box
    else if (/eaux$/.test(lw)) out.add(lw.slice(0, -1));                  // bureaux -> bureau
    else if (/aux$/.test(lw) && lw.length > 4) out.add(lw.slice(0, -3) + "al"); // journaux -> journal
    else if (/s$/.test(lw) && !/(ss|is|us)$/.test(lw)) out.add(lw.slice(0, -1)); // reports -> report

    // singular -> plural
    if (!/s$|x$/.test(lw) && !IRREGULAR_REV[lw] && !/(ed|ing|ly)$/.test(lw)) {
      if (/[^aeiou]y$/.test(lw)) out.add(lw.slice(0, -1) + "ies");
      else if (/(s|x|z|ch|sh)$/.test(lw)) out.add(lw + "es");
      else if (/eau$/.test(lw)) out.add(lw + "x");
      else if (/al$/.test(lw) && lw.length > 4) { out.add(lw.slice(0, -2) + "aux"); out.add(lw + "s"); }
      else out.add(lw + "s");
    }
    return [...out];
  }

  // Light stemmer: strip common English and French endings, keep a stem of 4+ letters.
  const SUFFIXES = [
    "ational", "ization", "fulness", "ements", "ations", "ement", "ation", "ments",
    "ment", "ings", "ing", "ers", "er", "ed", "es", "ly", "s",
    "euses", "euse", "eurs", "eur", "ées", "ée", "és", "é", "ions", "ion"
  ].sort((a, b) => b.length - a.length);

  function stem(w) {
    const lw = w.toLowerCase();
    if (/\d/.test(lw) || OTHER_SCRIPT.test(lw)) return null;
    for (const suf of SUFFIXES) {
      if (suf === "s" && /(ss|is|us)$/.test(lw)) continue;
      if (lw.endsWith(suf) && lw.length - suf.length >= 4) {
        let s = lw.slice(0, -suf.length);
        if (/([b-df-hj-np-tv-z])\1$/.test(s) && !/(ll|ss|zz)$/.test(s)) s = s.slice(0, -1); // planned -> plan
        return s;
      }
    }
    return lw.length >= 5 ? lw : null; // already a base word: prefix on itself
  }

  function parseSynonyms(text) {
    const map = new Map();
    const put = (k, others) => map.set(k, Array.from(new Set([...(map.get(k) || []), ...others])));
    String(text || "").split(/\n+/).forEach((line) => {
      const group = line.split(",").map((w) => w.trim().toLowerCase()).filter(Boolean);
      group.forEach((w) => {
        const others = group.filter((o) => o !== w);
        if (!others.length) return;
        put(w, others);
        const plain = deaccent(w);
        if (plain !== w) put(plain, others);
      });
    });
    return map;
  }

  // ---------- likely misspellings ----------
  // Most typing errors are a single slip: a missing, extra, swapped or wrong letter
  // (Damerau, 1964). Generate the most likely ones first, so both a typo in your search
  // and a typo in the email can be caught. The first letter is rarely wrong, so it is kept.
  // Neighbouring keys on QWERTY (English) and AZERTY (French) keyboards: QWERTY's first, then the
  // AZERTY ones it doesn't have (a/q, z/w and m sit elsewhere there).
  const NEAR = {};
  [["qwertyuiop", "asdfghjkl", "zxcvbnm"], ["azertyuiop", "qsdfghjklm", "wxcvbn"]].forEach((KEY_ROWS) =>
    KEY_ROWS.forEach((row, r) => [...row].forEach((ch, c) => {
      const n = [row[c - 1], row[c + 1], (KEY_ROWS[r - 1] || "")[c], (KEY_ROWS[r - 1] || "")[c + 1],
        (KEY_ROWS[r + 1] || "")[c], (KEY_ROWS[r + 1] || "")[c - 1]];
      NEAR[ch] = Array.from(new Set([...(NEAR[ch] || "")].concat(n.filter(Boolean)))).join("");
    })));
  const CONFUSIONS = [
    ["ie", "ei"], ["ph", "f"], ["ance", "ence"], ["ant", "ent"], ["able", "ible"], ["our", "or"],
    ["ise", "ize"], ["yse", "yze"], ["tre", "ter"], ["ck", "k"], ["ou", "u"], ["ss", "s"],
    ["ll", "l"], ["tt", "t"], ["mm", "m"], ["nn", "n"], ["pp", "p"], ["rr", "r"], ["cc", "c"],
    ["sion", "tion"], ["tion", "sion"], ["eau", "o"], ["qu", "k"]
  ];

  function typoVariants(word, n) {
    const w = String(word || "").toLowerCase();
    n = n == null ? 8 : n;
    if (!n || w.length < 4 || /[\d*]/.test(w) || OTHER_SCRIPT.test(w)) return [];
    // One list per kind of slip, most common kinds first; then take one from each in turn.
    const kinds = { accent: [], confusion: [], vowel: [], double: [], swap: [], missing: [], key: [], addAccent: [] };
    const plain = w.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    if (plain !== w) kinds.accent.push(plain);                         // résumé -> resume
    const VOWEL_SWAP = { a: "e", e: "a", i: "e", o: "u", u: "o", y: "i" };
    for (let i = 1; i < w.length - 1; i++) {                          // seperate -> separate
      if (VOWEL_SWAP[w[i]]) kinds.vowel.push(w.slice(0, i) + VOWEL_SWAP[w[i]] + w.slice(i + 1));
    }
    CONFUSIONS.forEach(([a, b]) => {                                  // recieve -> receive
      let at = w.indexOf(a, 1);
      while (at > 0) { kinds.confusion.push(w.slice(0, at) + b + w.slice(at + a.length)); at = w.indexOf(a, at + 1); }
      at = w.indexOf(b, 1);
      while (at > 0) { kinds.confusion.push(w.slice(0, at) + a + w.slice(at + b.length)); at = w.indexOf(b, at + 1); }
    });
    for (let i = 1; i < w.length; i++) {                              // adress -> address, comittee
      if (w[i] === w[i - 1]) kinds.double.push(w.slice(0, i) + w.slice(i + 1));
      else if (/[bcdfglmnprst]/.test(w[i])) kinds.double.push(w.slice(0, i) + w[i] + w.slice(i));
    }
    for (let i = w.length - 2; i >= 1; i--) {                         // bugdet -> budget (later letters first)
      if (w[i] !== w[i + 1]) kinds.swap.push(w.slice(0, i) + w[i + 1] + w[i] + w.slice(i + 2));
    }
    for (let i = w.length - 1; i >= 1; i--) kinds.missing.push(w.slice(0, i) + w.slice(i + 1)); // budgett
    for (let i = 1; i < w.length; i++) {
      // é is by far the most common accent; only try it on e (resume -> résume).
      if (w[i] === "e") kinds.addAccent.push(w.slice(0, i) + "\u00e9" + w.slice(i + 1));
      [...(NEAR[w[i]] || "")].forEach((k) => kinds.key.push(w.slice(0, i) + k + w.slice(i + 1)));
    }
    const ok = (v) => v && v !== w && v.length >= 3 && v[0] === w[0];
    // Slips happen most in the middle of a word: try middle positions first.
    const mid = (w.length - 1) / 2;
    const pos = (v) => { let i = 0; while (i < v.length && v[i] === w[i]) i++; return Math.abs(i - mid); };
    ["vowel", "double", "swap", "missing", "key", "addAccent"].forEach((k) => kinds[k].sort((a, b) => pos(a) - pos(b)));
    // Swapping the last two letters (weight -> weigth, length -> lenght) is one of the commonest slips: first.
    const lastSwap = w.slice(0, -2) + w[w.length - 1] + w[w.length - 2];
    if (kinds.swap.includes(lastSwap)) kinds.swap = [lastSwap, ...kinds.swap.filter((v) => v !== lastSwap)];
    const lists = Object.values(kinds).map((l) => Array.from(new Set(l.filter(ok))));
    const out = [];
    for (let round = 0; out.length < n && lists.some((l) => l.length > round); round++) {
      lists.forEach((l) => { if (out.length < n && l[round] && !out.includes(l[round])) out.push(l[round]); });
    }
    return out;
  }

  // ---------- "did you mean" from a dictionary of common words ----------
  // Uses DeepDict (dict.js) when it is loaded: real, frequent words within one or two
  // typos of what was typed, closest and most common first.
  let dictIndex = null;
  function deaccent(t) { return t.normalize("NFD").replace(/[\u0300-\u036f]/g, ""); }
  function loadDict() {
    if (dictIndex !== null) return dictIndex;
    const D = root.DeepDict || (typeof require !== "undefined" ? (() => { try { return require("./dict.js"); } catch (e) { return null; } })() : null);
    if (!D) return (dictIndex = false);
    const known = new Set(), byFirst = new Map(), common = new Set();
    // Everyday English and French words (not the long tail in "extra"), accents removed.
    D.en.forEach((w) => common.add(deaccent(w)));
    D.fr.forEach((w) => common.add(deaccent(w)));
    const addList = (list, base) => list.forEach((w, i) => {
      if (known.has(w)) return;
      known.add(w);
      const f = deaccent(w[0]);
      if (!byFirst.has(f)) byFirst.set(f, []);
      byFirst.get(f).push({ w, plain: deaccent(w), rank: base + i });
    });
    addList(D.en, 0); addList(D.fr, 0); addList(D.extra, 10000);
    return (dictIndex = { known, byFirst, common });
  }
  // An everyday word as written (no plural or root guessing). Without the dictionary: false.
  function isCommonWord(w) {
    const d = loadDict();
    return !!(d && w && d.common.has(deaccent(String(w).toLowerCase())));
  }
  // Two different everyday words ("simon" / "sinon", "contract" / "contact") are not typos of each
  // other, even one letter apart. Accents alone never make a different word (resume / résumé).
  function differentWords(a, b) {
    const pa = deaccent(String(a).toLowerCase()), pb = deaccent(String(b).toLowerCase());
    return pa !== pb && isCommonWord(pa) && isCommonWord(pb);
  }
  function isKnownWord(w) {
    const d = loadDict();
    if (!d) return true;
    const lw = w.toLowerCase();
    return d.known.has(lw) || wordForms(lw).some((f) => d.known.has(f)) || (stem(lw) && d.known.has(stem(lw)));
  }
  // Whether a collected row shows any searched word (or a variant) in its sender, subject or preview,
  // or has an attachment where the word may be. Rows that don't are Outlook matching loosely: the
  // results page hides them, so they must not use up the "Collect up to" limit. `kqls`: the queries
  // of every pass. A search with no words at all (only filters) counts every row.
  function makeVisibilityTest(kqls) {
    // Fields whose words can show in Outlook's list row (sender, subject, preview). Recipients don't.
    const TEXT_FIELDS = /^(from|participants|subject|body|attachment|attachmentnames)$/i;
    const exact = new Set(), prefixes = new Set();
    (kqls || []).forEach((kql) => {
      const txt = String(kql || "")
        .replace(/\bNOT\s+(\([^()]*\)|[A-Za-z]+(?::|>=|<=|<>|>|<|=)("[^"]*"|[^\s()]+)|"[^"]*"|[^\s()]+)/g, " ") // excluded words
        .replace(/([A-Za-z]+)(?::|>=|<=|<>|>|<|=)("([^"]*)"|[^\s()]+)/g, (m, f, v, q) => (TEXT_FIELDS.test(f) ? " " + (q != null ? q : v) + " " : " "))
        .replace(/\b(AND|OR|NOT|NEAR)\b/g, " ");
      txt.split(/[^\p{L}\p{N}*]+/u).forEach((t) => {
        const n = deaccent(t.toLowerCase());
        if (n.endsWith("*")) { const pre = n.replace(/\*+$/, ""); if (pre.length >= 3) prefixes.add(pre); }
        else if (n.length >= 2 && !n.includes("*")) exact.add(n);
      });
    });
    if (!exact.size && !prefixes.size) return () => true;
    const starts = [...prefixes, ...[...exact].filter((e) => e.length >= 3)];
    return (row) => {
      if (!row || row.attachment) return true;
      return String([row.from, row.subject, row.preview].join(" ")).toLowerCase().split(/[^\p{L}\p{N}]+/u).some((w) => {
        if (!w) return false;
        const n = deaccent(w);
        return exact.has(n) || starts.some((p) => n.startsWith(p));
      });
    };
  }
  // Letters mixed with digits (learn2trakc, budgte2024): fix each misspelled word part and keep the
  // digits, so "learn2trakc" -> "learn2track". Returns [] when nothing needs fixing.
  function suggestMixed(w) {
    if (!/^[\p{L}\d]+$/u.test(w) || !/\d/.test(w) || !/\p{L}/u.test(w)) return [];
    const parts = w.split(/(\d+)/).filter(Boolean);
    let changed = false;
    const fixed = parts.map((p) => {
      if (/^\d+$/.test(p)) return p;
      const f = suggest(p, 1)[0];
      if (f) { changed = true; return f; }
      return p;
    });
    return changed ? [fixed.join("")] : [];
  }
  function suggest(word, n) {
    const d = loadDict();
    const w = String(word || "").toLowerCase();
    if (d && /\d/.test(w)) return suggestMixed(w);
    // Short words are often names or acronyms (acme, crm): leave them alone.
    if (!d || w.length < 5 || /[\d*@._]/.test(w) || isKnownWord(w)) return [];
    const pw = deaccent(w);
    const maxD = w.length < 8 ? 1 : 2;
    const found = [];
    (d.byFirst.get(pw[0]) || []).forEach((c) => {
      if (Math.abs(c.plain.length - pw.length) > maxD) return;
      // Don't strip 2+ trailing letters off a compound/technical term (e.g. "bundleseg" -> "bundles").
      if (pw.length - c.plain.length >= 2 && pw.startsWith(c.plain)) return;
      const dist = c.plain === pw ? 0.5 : lev(c.plain, pw, maxD); // accents only: closest
      if (dist <= maxD) found.push({ w: c.w, dist, rank: c.rank });
    });
    found.sort((a, b) => a.dist - b.dist || a.rank - b.rank);
    // Only the closest corrections: "budget" for "bugdet", not "burden" two letters away.
    const best = found.length ? found[0].dist : 0;
    return found.filter((x) => x.dist <= Math.max(1, best)).slice(0, n || 3).map((x) => x.w);
  }

  // ---------- tokenizer ----------

  // Pasted text often carries curly quotes and invisible characters that break search.
  function cleanInput(raw) {
    return String(raw || "")
      .replace(/[\u201C\u201D\u201E\u201F\u00AB\u00BB\u2033]/g, '"')
      .replace(/[\u2018\u2019\u201A\u201B\u2032]/g, "'")
      .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\u00AD]/g, "")
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, " ")
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ");
  }

  function lex(raw) {
    let s = cleanInput(raw);
    // received:this month -> received:"this month"
    s = s.replace(/\b(received|sent):(this|last|next)\s+(week|month|year)\b/gi,
      (_m, f, a, b) => f + ':"' + a + " " + b + '"');
    const toks = [];
    const re = /\s*([+-](?=\()|[()]|[+-]?\w+(?:>=|<=|>|<)[^\s()]+|[+-]?\w+:"[^"]*"|[+-]?\w+:[^\s()]+|[+-]?"[^"]*"|[^\s()]+)/gy;
    let m;
    while ((m = re.exec(s))) {
      let t = m[1];
      if (t === "-") { toks.push({ type: "NOT" }); continue; }
      if (t === "+") { toks.push({ type: "MUST" }); continue; }
      if (t === "(" || t === ")") { toks.push({ type: t }); continue; }
      if (/^(AND|&&)$/.test(t)) { toks.push({ type: "AND" }); continue; }
      if (/^(OR|\|\|)$/.test(t)) { toks.push({ type: "OR" }); continue; }
      if (t === "NOT") { toks.push({ type: "NOT" }); continue; }
      let mod = null;
      if ((t[0] === "+" || t[0] === "-") && t.length > 1) { mod = t[0]; t = t.slice(1); }
      // subject:(a OR b): the field applies to every word of the group that follows.
      const fg = t.match(FIELD_RE);
      if (fg && t.length === fg[0].length && s[re.lastIndex] === "(") {
        if (mod === "-") toks.push({ type: "NOT" });
        toks.push({ type: "FIELDGROUP", field: fg[1].toLowerCase(), must: mod === "+" });
        continue;
      }
      let node;
      const cmp = t.match(/^(\w+)(>=|<=|>|<)(.+)$/);
      if (cmp && /^(received|sent|size)$/i.test(cmp[1])) {
        node = { type: "field", field: cmp[1].toLowerCase(), op: cmp[2], value: cmp[3], quoted: false };
      } else if (FIELD_RE.test(t)) {
        const i = t.indexOf(":");
        let v = t.slice(i + 1);
        const quoted = v.startsWith('"');
        if (quoted) v = v.slice(1, -1);
        node = { type: "field", field: t.slice(0, i).toLowerCase(), value: v, quoted };
      } else if (t.startsWith('"')) {
        const v = t.replace(/^"|"$/g, "").trim();
        if (!v) continue;
        node = { type: "phrase", value: v };
      } else if (/^\*[^*\s]{2,}/.test(t)) {
        // *w65 or *w65*: text inside a word. Outlook can't search that, so the
        // results page filters for it instead.
        const v = t.replace(/^\*+|\*+$/g, "");
        if (!v) continue;
        node = { type: "local", value: v };
      } else {
        // Letters of any script (日本語, привет, Ελλάδα), not only Latin ones.
        const v = t.replace(/^[^\p{L}\p{N}\p{M}_]+|[^\p{L}\p{N}\p{M}_*]+$/gu, "");
        if (!v) continue;
        const lang = t.match(/^[\p{L}\p{N}_]{1,3}(#|\+\+?)$/u); // c#, f#, c++: one term, searched as typed
        if (lang) { node = { type: "phrase", value: t }; }
        else node = { type: "word", value: v };
        // Codes and names with inner punctuation: INV-2024-0457, rc-08.srv.local, PO#4471
        if (node.type === "word" && /[\p{L}\p{N}][-._\/#:][\p{L}\p{N}]/u.test(v) && !/@/.test(v) && !/\*$/.test(v)) {
          const parts = v.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
          if (parts.length > 1) { node.code = true; node.parts = parts; }
        }
      }
      if (mod === "-") node = { type: "not", child: node };
      else if (mod === "+") node.must = true;
      toks.push({ type: "term", node });
    }
    return toks;
  }

  // ---------- parser ----------
  // expr := and (OR and)*        and := unary ((AND)? unary)*        unary := NOT unary | atom
  function parse(raw) {
    const lexed = lex(raw);
    // "-word" typed outside parentheses excludes it from the whole query,
    // so "invoice OR receipt -draft" drops drafts from both sides.
    const globalNots = [];
    let depth = 0;
    const toks = lexed.filter((t) => {
      if (t.type === "(") depth++;
      if (t.type === ")") depth = Math.max(0, depth - 1);
      if (depth === 0 && t.type === "term" && t.node.type === "not") { globalNots.push(t.node); return false; }
      return true;
    });
    let i = 0;
    const peek = () => toks[i];
    const hadExplicit = toks.some((t) => t.type === "OR" || t.type === "AND");

    function parseOr() {
      const items = [parseAnd()];
      while (peek() && peek().type === "OR") { i++; items.push(parseAnd()); }
      const f = items.filter(Boolean);
      return f.length > 1 ? { type: "or", items: f } : f[0] || null;
    }
    function parseAnd() {
      const items = [];
      let andNext = false;
      while (peek() && peek().type !== "OR" && peek().type !== ")") {
        if (peek().type === "AND") {
          i++;
          if (items.length) items[items.length - 1].required = true; // a AND b: both required
          andNext = true;
          continue;
        }
        const u = parseUnary();
        if (u) { if (andNext) u.required = true; andNext = false; items.push(u); }
      }
      if (!items.length) return null;
      return items.length > 1 ? { type: "implicit", items } : items[0];
    }
    function parseUnary() {
      const t = peek();
      if (!t) return null;
      if (t.type === "NOT") { i++; const c = parseUnary(); return c ? { type: "not", child: c } : null; }
      if (t.type === "MUST") { i++; const c = parseUnary(); if (c) c.must = true; return c; }
      if (t.type === "FIELDGROUP") {
        i++;
        const c = parseUnary();
        if (!c) return null;
        // Words and phrases inside take the field: subject:(a OR "b c") -> subject:a OR subject:"b c".
        (function scope(n) {
          if (!n) return;
          if (n.type === "word" || n.type === "phrase") {
            const value = String(n.value || ""), quoted = n.type === "phrase" || /[\s"]/.test(value);
            Object.keys(n).forEach((k) => { if (!["must", "required"].includes(k)) delete n[k]; });
            Object.assign(n, { type: "field", field: t.field, value, quoted });
            return;
          }
          if (n.child) scope(n.child);
          if (n.items) n.items.forEach(scope);
        })(c);
        if (t.must) c.must = true;
        return c;
      }
      if (t.type === "(") {
        i++;
        const e = parseOr();
        if (peek() && peek().type === ")") i++;
        return e ? { type: "group", child: e } : null;
      }
      if (t.type === ")") { i++; return null; }
      i++;
      return t.node;
    }
    let tree = parseOr();
    // *text* anywhere under an OR can't be a filter on the results page: that would also drop the other
    // side's emails. Outlook searches its letters as a word instead (*.trk -> trk*).
    (function unLocal(n, inOr) {
      if (!n) return;
      if (n.type === "local" && inOr) {
        const w = n.value.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
        const must = n.must;
        delete n.value;
        if (w.length > 1) Object.assign(n, { type: "phrase", value: w.join(" ") });
        else if (w.length) Object.assign(n, { type: "word", value: w[0] + "*" });
        else n.type = "drop"; // punctuation only (*---*): nothing to search, removed below
        if (must) n.must = true;
        return;
      }
      if (n.child) unLocal(n.child, inOr);
      if (n.items) {
        n.items.forEach((x) => unLocal(x, inOr || n.type === "or"));
        n.items = n.items.filter((x) => x && x.type !== "drop");
      }
    })(tree, false);
    if (globalNots.length) {
      tree = tree
        ? { type: "implicit", items: [tree.type === "or" ? { type: "group", child: tree } : tree, ...globalNots] }
        : { type: "implicit", items: globalNots };
    }
    return { tree, hadExplicit };
  }

  // ---------- KQL output ----------

  function quote(v) { return /[\s"():]/.test(v) ? '"' + v.replace(/"/g, "") + '"' : v; }
  function orList(list) {
    const u = Array.from(new Set(list));
    return u.length > 1 ? "(" + u.join(" OR ") + ")" : u[0];
  }

  function variantsOf(word, s, syn) {
    const w = word.toLowerCase();
    if (w.endsWith("*") || /@/.test(w)) return { all: [word], forms: [], stem: null, syn: [] }; // prefixes, email addresses
    const forms = s.wordForms ? wordForms(w) : [w];
    const synonyms = s.includeSynonyms
      ? (syn.get(w) || syn.get(deaccent(w)) || forms.map((f) => syn.get(f) || syn.get(deaccent(f))).find(Boolean) || [])
      : [];
    const st = s.stemming ? stem(w) : null;
    const all = [word, ...forms.filter((f) => f !== w)];
    // Short numbers are often not matched on their own (4521 inside 45210): add a prefix form.
    if (s.wordForms && /^\d{2,4}$/.test(w)) all.push(w + "*");
    if (st) all.push(st + "*");
    synonyms.forEach((x) => all.push(...(s.wordForms && !/\s/.test(x) ? wordForms(x) : [x]).map(quote)));
    const fixes = s.typosOn ? suggest(w, 3).filter((f) => lev(deaccent(f), deaccent(w), 1) <= 1) : [];
    // A slip that spells another everyday word (simon -> sinon) finds that word's emails, not typos.
    const slips = s.typosOn ? typoVariants(w, Math.max(0, s.typos - fixes.length) + 6).filter((v) => !differentWords(v, w)).slice(0, Math.max(0, s.typos - fixes.length)) : [];
    const typos = s.typosOn ? Array.from(new Set([...fixes, ...slips])) : [];
    all.push(...typos);
    return { all, forms: forms.filter((f) => f !== w), stem: st, syn: synonyms, typos };
  }

  function compile(tree, s, syn, explain) {
    function leaf(n) {
      if (n.type === "local") {
        explain.push({ kind: "local", text: "*" + n.value + "*", forms: [], stem: null, syn: [] });
        return null;
      }
      if (n.type === "word" && n.code) {
        // Outlook splits codes at punctuation, so also search for all the pieces together.
        explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: ["pieces: " + n.parts.join(" + ")], stem: null, syn: [] });
        return '("' + n.value.replace(/"/g, "") + '" OR (' + n.parts.join(" AND ") + "))";
      }
      if (n.type === "word") {
        // A lone letter (c, b) matches nearly every email: left out like "the", unless it is a must-have.
        if ((STOPWORDS.has(n.value.toLowerCase()) || /^\p{L}$/u.test(n.value)) && !n.must) return null;
        if (s.quoteWords && !n.value.endsWith("*") && !/[@"]/.test(n.value)) {
          explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: [], stem: null, syn: [] });
          return '"' + n.value + '"';
        }
        const v = variantsOf(n.value, s, syn);
        explain.push({ kind: n.must ? "must" : "word", text: n.value, forms: v.forms, stem: v.stem, syn: v.syn, typos: v.typos });
        return orList(v.all);
      }
      if (n.type === "phrase") {
        explain.push({ kind: n.must ? "must" : "word", text: '"' + n.value + '"', forms: [], stem: null, syn: [] });
        return '"' + n.value + '"';
      }
      if (n.type === "field" && n.op) {
        explain.push({ kind: "filter", text: n.field + n.op + n.value });
        return n.field + n.op + n.value;
      }
      if (n.type === "field") {
        explain.push({ kind: TEXT_FIELD_RE.test(n.field) ? (n.must ? "must" : "word") : "filter", forms: [], stem: null, syn: [], text: n.field + ":" + (n.quoted ? '"' + n.value + '"' : n.value) });
        if (n.quoted || !TEXT_FIELD_RE.test(n.field) || n.value.endsWith("*")) {
          return n.field + ":" + (n.quoted ? '"' + n.value + '"' : n.value);
        }
        if (s.quoteWords && !/[@"]/.test(n.value)) {
          return n.field + ':"' + n.value + '"';
        }
        const v = variantsOf(n.value, s, syn);
        return orList(v.all.map((x) => n.field + ":" + x));
      }
      return null;
    }
    function rec(n, top) {
      if (!n) return null;
      switch (n.type) {
        case "word": case "phrase": case "field": case "local": return leaf(n);
        case "not": {
          // An excluded word drops only itself and its forms (-CV: CV, CVs), never its synonyms,
          // roots or typos: -CV must not also drop every email that says "resume" or "bio", which
          // made the looser steps find less than the exact one.
          const before = explain.length;
          const outer = s;
          s = Object.assign({}, s, { includeSynonyms: false, stemming: false, typosOn: false });
          let c;
          try { c = rec(n.child); } finally { s = outer; }
          explain.slice(before).forEach((e) => (e.kind = "not"));
          return c ? "NOT " + c : null;
        }
        case "group": {
          const c = rec(n.child);
          if (!c) return null;
          return (n.child && (n.child.type === "or" || n.child.type === "group") && c.startsWith("(") && c.endsWith(")")) ? c : "(" + c + ")";
        }
        case "or": {
          const parts = n.items.map((x) => rec(x)).filter(Boolean);
          return parts.length > 1 ? "(" + parts.join(" OR ") + ")" : parts[0] || null;
        }
        case "implicit": {
          // Words next to each other. Strict passes AND all words so common terms can't crowd out
          // multi-word hits; the relaxed pass (relaxOn) keeps + terms strict and relaxes the rest to OR.
          const start = explain.length;
          const musts = [], opts = [], nots = [], plus = [];
          n.items.forEach((x) => {
            const c = rec(x);
            if (!c) return;
            const isFilter = x.type === "field" && !TEXT_FIELD_RE.test(x.field);
            if (x.type === "not") nots.push(c);
            else if (isFilter || x.must || x.required || !s.relaxOn) { musts.push(c); if (x.must) plus.push(c); }
            else opts.push(c);
          });
          // Only + words Outlook can search count: +*w65 is filtered on the results page, not compiled.
          const hasMust = plus.length > 0;
          if (!hasMust && s.relaxOn && opts.length) {
            // Relaxed pass: any one of the words is enough.
            explain.slice(start).forEach((e) => { if (e.kind === "word") e.kind = "optional"; });
            musts.push(opts.length > 1 ? "(" + opts.join(" OR ") + ")" : opts[0]);
            opts.length = 0;
          }
          if (hasMust && s.relaxOn && opts.length) {
            explain.slice(start).forEach((e) => { if (e.kind === "word") e.kind = "optional"; });
            // Every result has the + words; adding the optional words lets Outlook's ranking
            // favour messages that also contain them while still returning + matches alone.
            musts.push("(" + opts.join(" OR ") + " OR " + plus[0] + ")");
          }
          const all = [...musts, ...nots];
          if (!musts.length && nots.length) all.unshift("*");
          return all.length > 1 ? (top ? all.join(" AND ") : "(" + all.join(" AND ") + ")") : all[0] || null;
        }
      }
      return null;
    }
    return rec(tree, true);
  }

  // Email keys are kept short, but two long keys that start alike must stay different: a long key keeps
  // its start and gets a 64-bit hash of the whole. Used on both sides (Outlook page and background) so
  // keys compare equal everywhere.
  function clipKey(k) {
    k = String(k);
    if (k.length <= 200) return k;
    let h1 = 5381, h2 = 0x811c9dc5;
    for (let i = 0; i < k.length; i++) { const c = k.charCodeAt(i); h1 = ((h1 << 5) + h1 + c) | 0; h2 = Math.imul(h2 ^ c, 0x01000193); }
    return k.slice(0, 180) + "~" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }
  // A real calendar date written YYYY-MM-DD (2026-02-31 is not: JavaScript and Outlook would both
  // quietly roll it over to March).
  function realYmd(v) {
    const m = String(v || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return false;
    const d = new Date(0);
    d.setUTCFullYear(+m[1], +m[2] - 1, +m[3]); // (Date.UTC would read years 0-99 as 1900-1999)
    return d.getUTCFullYear() === +m[1] && d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === +m[3];
  }
  // Dates in the query that don't exist (received>=2026-02-31), to say so instead of searching another period.
  function badDates(raw) {
    const out = [];
    String(raw || "").replace(/\b(?:received|sent)\s*(?:>=|<=|>|<|:|=)\s*"?(\d{4}-\d{2}-\d{2})\b/gi, (_m, d) => { if (!realYmd(d) && !out.includes(d)) out.push(d); return _m; });
    return out;
  }
  function buildQuery(raw, settings) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    const syn = s.includeSynonyms ? parseSynonyms(s.synonyms) : new Map();
    const { tree } = parse(raw);
    const explain = [];
    let kql = compile(tree, s, syn, explain);
    const localOnly = !kql && explain.some((e) => e.kind === "local");
    if (!kql) kql = localOnly ? "" : String(raw || "").trim();
    // A simpler form for Microsoft 365 search, which handles AND / OR / NOT and quotes,
    // but not nested groups reliably.
    const simple = String(raw || "").replace(/(^|\s)\+/g, "$1").replace(/(^|\s)-(?=\S)/g, "$1NOT ").replace(/\s+/g, " ").trim();
    return { kql, simple, explain, local: explain.filter((e) => e.kind === "local").map((e) => e.text.replace(/\*/g, "")), badDates: badDates(raw) };
  }

  // Plain words only (no fields, groups or operators): used when Outlook ignores a search's syntax.
  function plainQuery(raw) {
    const words = [];
    (function walk(n, neg) {
      if (!n || neg) return;
      if (n.type === "not") return;
      if (n.type === "group") return walk(n.child, neg);
      if (n.type === "or" || n.type === "implicit") return n.items.forEach((x) => walk(x, neg));
      if (n.type === "word" && !STOPWORDS.has(n.value.toLowerCase())) words.push(n.code ? n.parts.join(" ") : n.value);
      else if (n.type === "phrase") words.push('"' + n.value + '"');
      else if (n.type === "field" && /^(subject|body|from|to|cc)$/.test(n.field)) words.push(n.quoted ? '"' + n.value + '"' : n.value);
    })(parse(raw).tree, false);
    const seen = new Set();
    return words.filter((w) => { const k = w.toLowerCase(); return seen.has(k) ? false : seen.add(k); }).join(" ").trim();
  }

  function explainText(explain) {
    const g = (k) => explain.filter((e) => e.kind === k);
    const fmt = (e) => {
      const extra = [...e.forms, ...(e.stem ? [e.stem + "*"] : []), ...e.syn, ...(e.typos || [])];
      return e.text + (extra.length ? " (" + Array.from(new Set(extra)).join(", ") + ")" : "");
    };
    const lines = [];
    if (g("must").length) lines.push("Must have: " + g("must").map(fmt).join("; "));
    if (g("word").length) lines.push("Words: " + g("word").map(fmt).join("; "));
    if (g("optional").length) lines.push("Nice to have: " + g("optional").map(fmt).join("; "));
    if (g("not").length) lines.push("Excluded: " + g("not").map((e) => e.text).join(", "));
    if (g("filter").length) lines.push("Filters: " + g("filter").map((e) => e.text).join(", "));
    return lines.join("\n");
  }

  const OUTLOOK_HOSTS = new Set(["outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft", "outlook.live.com"]);
  const M365_HOSTS = new Set(["m365.cloud.microsoft", "www.office.com", "www.microsoft365.com"]);
  const SHAREPOINT_HOST_RE = /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)*\.sharepoint(?:-mil)?\.(?:com|us|de|cn)$/;

  function sanitizeOutlookHost(host) {
    const h = String(host || "").trim().toLowerCase().replace(/^https?:\/\//, "").replace(/\/.*$/, "");
    return OUTLOOK_HOSTS.has(h) ? h : DEFAULTS.outlookHost;
  }
  function sanitizeM365Host(host) {
    const h = String(host || "").trim().toLowerCase().replace(/^https?:\/\//, "").replace(/\/.*$/, "");
    return M365_HOSTS.has(h) ? h : DEFAULTS.m365Host;
  }
  function sanitizeSharepointHost(host) {
    const h = String(host || "").trim().toLowerCase().replace(/^https?:\/\//, "").replace(/\/.*$/, "");
    return SHAREPOINT_HOST_RE.test(h) ? h : "";
  }

  function buildTargets(raw, settings) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    s.targets = Object.assign({}, DEFAULTS.targets, (settings || {}).targets || {});
    const q = buildQuery(raw, s);
    const enc = encodeURIComponent;
    const list = [];
    if (s.targets.outlook) {
      list.push({ id: "outlook", label: "Outlook mail",
        url: "https://" + sanitizeOutlookHost(s.outlookHost) + "/mail/#m365deepsearch=" + enc(q.kql) });
    }
    if (s.targets.m365) {
      list.push({ id: "m365", label: "Microsoft 365 (files, sites, people)",
        url: "https://" + sanitizeM365Host(s.m365Host) + "/search?q=" + enc(q.simple) });
    }
    if (s.targets.sharepoint && s.sharepointHost) {
      const host = sanitizeSharepointHost(s.sharepointHost);
      if (host) {
        list.push({ id: "sharepoint", label: "SharePoint and OneDrive",
          url: "https://" + host + "/_layouts/15/search.aspx/?q=" + enc(q.kql) });
      }
    }
    return { query: q, targets: list };
  }


  // ---------- search passes, most likely first ----------
  // Each pass widens the previous one. Results found by an earlier pass are more likely
  // to be what you meant, so they are collected (and shown) first.
  function ymd(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
  const MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  // ---------- date slices ----------
  // A wide search is cut into one search per period (year, quarter or month), newest first, because
  // Outlook returns at most about 1,000 results per search: every slice gets its own ~1,000.
  const SLICE_UNITS = { year: 12, quarter: 3, month: 1 };
  const MAX_SLICES = 121; // 10 years of months (plus the current one): a typo such as received>=0001-01-01 can't queue thousands of searches
  function sliceStart(d, unit) {
    const m = unit === "year" ? 0 : unit === "quarter" ? Math.floor(d.getMonth() / 3) * 3 : d.getMonth();
    return new Date(d.getFullYear(), m, 1);
  }
  function addPeriod(d, unit, n) { return new Date(d.getFullYear(), d.getMonth() + SLICE_UNITS[unit] * n, 1); }
  function sliceLabel(d, unit) {
    return unit === "year" ? "Year " + d.getFullYear()
      : unit === "quarter" ? "Q" + (Math.floor(d.getMonth() / 3) + 1) + " " + d.getFullYear()
      : MONTH_SHORT[d.getMonth()] + " " + d.getFullYear();
  }
  // Periods covering [lower, upper), newest first, with the oldest and newest clipped to the bounds.
  function sliceRanges(lower, upper, unit) {
    const out = [];
    if (!(lower < upper)) return out;
    let start = sliceStart(new Date(upper.getFullYear(), upper.getMonth(), upper.getDate() - 1), unit);
    let end = addPeriod(start, unit, 1);
    while (end > lower && out.length < MAX_SLICES) {
      out.push({ start: start < lower ? lower : start, end: end > upper ? upper : end, label: sliceLabel(start, unit) });
      end = start;
      start = addPeriod(start, unit, -1);
    }
    return out;
  }

  // Quotes around single words removed ("bradipho" -> bradipho): Outlook then also matches compounds
  // and prefixes, so the result is the same query or a looser one, never a stricter one.
  // Not under NOT (unquoted, an exclusion widens: NOT bradipho also drops "bradiphos"), and not a
  // KQL keyword ("NOT" unquoted is an operator).
  function stripWordQuotes(kql) {
    const s = String(kql || "");
    // Which parentheses belong to a NOT ( ... ) group.
    const negated = [], stack = [];
    for (let i = 0, inQ = false; i < s.length; i++) {
      const c = s[i];
      if (c === '"') inQ = !inQ;
      else if (!inQ && c === "(") stack.push(/\bNOT\s*$/.test(s.slice(0, i)) || stack.some(Boolean));
      else if (!inQ && c === ")") stack.pop();
      negated[i] = stack.some(Boolean);
    }
    return s.replace(/(^|[\s(:])"([^\s":()]+)"(?=$|[\s)])/g, (m, pre, w, at) => {
      const q = at + pre.length;
      // Exclusions keep their quotes: NOT "w" and NOT from:"bob" alike.
      if (/^(AND|OR|NOT|NEAR|ONEAR|TO)$/i.test(w) || /[#+]/.test(w) || negated[q] || /\bNOT\s*(?:[A-Za-z]+:)?$/.test(s.slice(0, q))) return m;
      return pre + w;
    });
  }
  // "a AND NOT b AND NOT (c OR d)" -> "a". Only top-level "AND NOT" parts (how exclusions are built).
  function dropExclusions(kql) {
    let s = String(kql || ""), prev;
    const part = '(?:\\([^()]*(?:\\([^()]*\\)[^()]*)*\\)|"[^"]*"|[A-Za-z]+(?::|>=|<=|>|<|=)(?:"[^"]*"|[^\\s()]+)|[^\\s()]+)';
    do {
      prev = s;
      s = s.replace(new RegExp("\\s+AND\\s+NOT\\s+" + part, "g"), "").replace(new RegExp("^NOT\\s+" + part + "\\s+AND\\s+"), "");
    } while (s !== prev);
    return /\bNOT\b/.test(s.replace(/"[^"]*"/g, "")) ? "" : s.trim();
  }
  // Repeat search, one question for every step: "any new mail since last time?" Each step's query
  // is contained in the loosest one with its word quotes removed, so if that finds nothing new, no
  // step can. Used only with a margin (the user's rule): every step was searched step by step less
  // than an hour ago, in this browser session. Returns { kql, since } or null.
  //   passes: [{ id, kql, since }], lastStepped: per pass, when it was last searched step by step.
  function quickCheckFor(passes, lastStepped, sessionStart, now) {
    const HOUR = 36e5;
    if (!passes || passes.length < 2 || passes.some((p) => p.id === "slice" || !(p.since > 0))) return null;
    const ok = passes.every((_, i) => { const t = lastStepped[i]; return t && t >= sessionStart && now - t < HOUR; });
    if (!ok) return null;
    // Looser steps exclude word forms too (NOT (word OR words)), so the question leaves exclusions
    // out: it may then find emails the steps would drop, and the steps simply run as usual.
    const kql = dropExclusions(stripWordQuotes(passes[passes.length - 1].kql));
    if (!kql) return null;
    return { kql, since: Math.min(...passes.map((p) => p.since)) };
  }

  // One search per word family to learn which emails contain a word that doesn't show in their row:
  // the word with its forms, synonyms and typos in one OR group, so typos don't cost a search each.
  // Only plain words (not "quoted" ones, fields, exclusions or *text*), at most 5.
  function wordFamilies(raw, settings, opts) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    if (opts && opts.fuzzy === false) { s.wordForms = false; s.stemming = false; s.includeSynonyms = false; s.typos = 0; }
    const plain = buildQuery(raw, Object.assign({}, s, { quoteWords: false, wordForms: false, stemming: false, includeSynonyms: false, typosOn: false, relaxOn: false }));
    const terms = [], musts = new Set();
    plain.explain.forEach((e) => {
      if (!/^(word|must|optional)$/.test(e.kind)) return;
      const t = String(e.text || "");
      if (!/^[\p{L}\p{N}]{2,}$/u.test(t) || STOPWORDS.has(t.toLowerCase())) return;
      if (!terms.some((x) => x.toLowerCase() === t.toLowerCase())) terms.push(t);
      if (e.kind === "must") musts.add(t.toLowerCase());
    });
    // Words inside an OR: an email found by any step has one of the alternatives, not saying which.
    const inOr = new Set();
    (function walk(n, or) {
      if (!n) return;
      if (n.type === "not") return;
      if (n.type === "word" && or) inOr.add(String(n.value).toLowerCase());
      if (n.child) walk(n.child, or);
      if (n.items) n.items.forEach((x) => walk(x, or || n.type === "or"));
    })(parse(raw).tree, false);
    return terms.slice(0, 5).map((term) => {
      const q = buildQuery(term, Object.assign({}, s, { quoteWords: false, wordForms: s.wordForms, stemming: s.stemming,
        includeSynonyms: s.includeSynonyms, typosOn: s.typos > 0, relaxOn: false }));
      return { term, kql: q.kql, inOr: inOr.has(term.toLowerCase()), must: musts.has(term.toLowerCase()) };
    }).filter((x) => x.kql);
  }

  // opts.history: years of older mail to search period by period (settings.sliceBy), to get past
  // Outlook's limit of about 1,000 results per search.
  function buildPasses(raw, settings, opts) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    opts = opts || {};
    if (opts.fuzzy === false) {
      s.wordForms = false;
      s.stemming = false;
      s.includeSynonyms = false;
      s.typos = 0;
      s.relax = false;
    }
    const steps = [
      { id: "quoted", label: "Exact words", o: { quoteWords: true, wordForms: false, stemming: false, includeSynonyms: false } },
      { id: "exact", label: "Your words as typed", o: { wordForms: false, stemming: false, includeSynonyms: false } },
      { id: "forms", label: "Word forms, roots and synonyms", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming }, when: s.wordForms || s.includeSynonyms || s.stemming },
      { id: "typos", label: "Likely typos", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming, typosOn: true }, when: s.typos > 0 },
      { id: "any", label: "Any of your words", o: { wordForms: s.wordForms, includeSynonyms: s.includeSynonyms, stemming: s.stemming, typosOn: s.typos > 0, relaxOn: true }, when: s.relax || /(?:^|\s)\+\S/.test(raw) }
    ];
    const passes = [];
    let anyOnly = false;
    steps.forEach((st) => {
      if (st.when === false) return;
      const q = buildQuery(raw, Object.assign({}, s, st.o));
      if (st.id === "any") {
        const nOpt = q.explain.filter((e) => e.kind === "optional").length;
        // A required group (+(a OR b), +subject:(a OR b)) is required like a + word.
        const top = (() => { const t = parse(raw).tree; return t && (t.type === "implicit" || t.type === "and") ? t.items : t ? [t] : []; })();
        const mustGroups = top.filter((x) => x && x.must && x.type === "group").length;
        const nMust = q.explain.filter((e) => e.kind === "must").length + mustGroups;
        if (nOpt === 0 || (nOpt === 1 && !nMust) || (!s.relax && !nMust)) return; // nothing to relax
        // With required (+ or exact) words, this step keeps them and only lets the other words be
        // missing: it always runs. With none, any single word is enough: often hundreds of emails, so
        // it only runs when the stricter steps found nothing (otherwise the results page offers it).
        anyOnly = !nMust;
      }
      const dup = passes.find((p) => p.kql === q.kql);
      if (dup) {
        // Nothing was quoted, so the "quoted" pass is really the exact one: say so.
        if (dup.id === "quoted" && st.id === "exact" && !/"/.test(raw)) { dup.id = "exact"; dup.label = st.label; }
        return; // adds nothing new
      }
      if (!q.kql) return;
      passes.push(Object.assign({ id: st.id, label: st.label, kql: q.kql }, st.id === "any" && anyOnly ? { suggestOnly: true } : {}));
    });
    // Outlook handles bare words badly and quoted words strictly, so a single quoted word (added by
    // us or typed, e.g. +"bradipho") is searched both ways: quoted first, then unquoted, which also
    // finds Outlook's compound and prefix matches.
    if (passes.length) {
      // Exclusions as the user typed them (the exact step has them so): -bradipho stays NOT bradipho.
      const typed = passes.find((p) => p.id === "exact");
      const unquoted = stripWordQuotes(passes[0].kql).replace(/\bNOT\s+"([^\s":()]+)"/g, (m, w) =>
        typed && new RegExp("\\bNOT\\s+" + w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(?=$|[\\s)])").test(typed.kql) ? "NOT " + w : m);
      if (unquoted !== passes[0].kql && !passes.some((p) => p.kql === unquoted)) {
        passes.splice(1, 0, { id: "unquoted", label: "Exact words", kql: unquoted });
      }
    }
    // A step that is an earlier step with quotes added (github AND "bradipho" after github AND
    // bradipho) can only return emails that step already returned: skip it. Quoted words are still
    // scored as exact-only: the scorer reads them from what was typed, not from the step.
    for (let i = passes.length - 1; i > 0; i--) {
      const p = passes[i];
      if (p.id === "any") continue;
      if (passes.slice(0, i).some((e) => e.kql !== p.kql && stripWordQuotes(p.kql) === e.kql)) passes.splice(i, 1);
    }
    // If Outlook ignores the syntax and finds nothing, retry as plain words.
    // On the quoted pass, quotes alone don't trigger fallback when an exact (unquoted) pass follows.
    const hasUnquotedNext = passes.some((x) => x.id === "exact" || x.id === "unquoted");
    const plain = plainQuery(raw);
    passes.forEach((p) => {
      const syntaxRe = p.id === "quoted" && hasUnquotedNext ? /[():<>]|\bNOT\b/ : /[():"<>]|\bNOT\b/;
      if (plain && p.id !== "any" && syntaxRe.test(p.kql) && plain !== p.kql) p.fallback = plain;
    });

    const years = Number(opts.history) || 0;
    if (years > 0 && passes.length) {
      const now = opts.now ? new Date(opts.now) : new Date();
      const unit = SLICE_UNITS[s.sliceBy] ? s.sliceBy : "year";
      const hasDate = /\b(received|sent)\s*(:|>|<)/i.test(raw);
      const addSlices = (ranges, base, field) => ranges.forEach((r) => {
        const f = field === "sent" ? "sent" : "received";
        const dateKql = f + ">=" + ymd(r.start) + " AND " + f + "<" + ymd(r.end);
        passes.push({ id: "slice", label: r.label, kql: base ? "(" + base + ") AND " + dateKql : dateKql });
      });
      if (!hasDate) {
        // One pass per period, newest first: from the end of the current period back `years` years.
        const base = (passes.find((p) => p.id === "forms") || passes[0]).kql;
        const lower = new Date(now.getFullYear() - years, now.getMonth(), now.getDate());
        addSlices(sliceRanges(lower, addPeriod(sliceStart(now, unit), unit, 1), unit), base);
      } else {
        // Explicit YYYY-MM-DD bounds: slice within them. Only done when the bounds are plain AND-ed terms
        // (no parentheses or OR, and not negated), so taking them out of the text can't change its meaning.
        const parseYmd = (x) => { const [y, m, d] = x.split("-").map(Number); return new Date(y, m - 1, d); };
        const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
        // Bounds on one field, received or sent: the periods are then cut on that field.
        const boundRe = /\b(received|sent)\s*(>=|<=|>|<)\s*(\d{4}-\d{2}-\d{2})\b/gi;
        const hasOtherDate = /\b(received|sent)\s*:/i.test(raw);
        const plain = !/[()]|\bOR\b|\|\|/.test(raw);
        let lower = null, upper = null, negated = false, rm, field = null, mixed = false, invalid = false;
        while ((rm = boundRe.exec(raw)) !== null) {
          if (/(\bNOT\s*|-\s*)$/i.test(raw.slice(0, rm.index))) negated = true;
          const f = rm[1].toLowerCase();
          if (field && field !== f) mixed = true;
          field = f;
          if (!realYmd(rm[3])) { invalid = true; continue; }
          const op = rm[2], dt = parseYmd(rm[3]);
          if (op === ">=") lower = !lower || dt > lower ? dt : lower;
          else if (op === ">") { const d1 = addDays(dt, 1); lower = !lower || d1 > lower ? d1 : lower; }
          else if (op === "<=") { const d1 = addDays(dt, 1); upper = !upper || d1 < upper ? d1 : upper; }
          else if (op === "<") upper = !upper || dt < upper ? dt : upper;
        }
        if ((lower || upper) && !hasOtherDate && plain && !negated && !mixed && !invalid) {
          if (!upper) upper = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
          if (!lower) lower = new Date(upper.getFullYear() - years, upper.getMonth(), upper.getDate());
          const ranges = sliceRanges(lower, upper, unit);
          if (ranges.length > 1) {
            const stripped = raw
              .replace(/\+?\b(?:received|sent)\s*(?:>=|<=|>|<)\s*\d{4}-\d{2}-\d{2}\b/gi, " ")
              .replace(/\bAND\s+(?=AND\b|$)/gi, " ")
              .replace(/^\s*AND\b|\bAND\s*$/gi, " ")
              .replace(/\s+/g, " ")
              .trim();
            const basePasses = stripped ? buildPasses(stripped, s, { fuzzy: opts.fuzzy, now: opts.now, history: 0 }) : [];
            addSlices(ranges, basePasses.length ? (basePasses.find((p) => p.id === "forms") || basePasses[0]).kql : "", field);
          }
        }
      }
    }
    return passes;
  }

  // Steps as people see them, used by every progress counter (Outlook's banner, the results page's
  // step list, header and status line): the date slices are one step ("Split by date"), and the
  // unquoted rerun of the exact pass belongs to that pass's step. `order` is the run order; each
  // group lists the pass indexes it covers, in that order.
  function stepGroups(passes, order) {
    const groups = [];
    (order || passes.map((_, k) => k)).forEach((i) => {
      const p = passes[i], last = groups[groups.length - 1];
      if (!p) return;
      if (p.id === "slice" && last && last.slice) last.ids.push(i);
      else if (p.id === "unquoted" && last && !last.slice) last.ids.push(i);
      else groups.push({ slice: p.id === "slice", ids: [i], label: p.label });
    });
    return groups;
  }
  // Where pass i stands: { step, total } (1-based, as stepGroups counts), and for a date slice its
  // place among the slices ({ part, parts }) and a label such as "Split by date (2 of 4): Year 2025".
  function stepOf(passes, order, i) {
    const groups = stepGroups(passes, order);
    const g = groups.findIndex((x) => x.ids.includes(i));
    if (g < 0) return { step: 1, total: Math.max(1, groups.length), label: (passes[i] && passes[i].label) || "" };
    const grp = groups[g], out = { step: g + 1, total: groups.length, label: passes[i].label };
    if (grp.slice) {
      out.part = grp.ids.indexOf(i) + 1;
      out.parts = grp.ids.length;
      out.label = "Split by date (" + out.part + " of " + out.parts + "): " + passes[i].label;
    }
    return out;
  }

  // ---------- advanced form -> query text ----------
  // f: { must, any, exclude, phrase, from, to, where: "all"|"subject"|"body",
  //      date: ""|"today"|"yesterday"|"this week"|"last week"|"this month"|"last month"|"this year"|"custom",
  //      after, before, attachments: bool, unread: bool, flagged: bool }
  // Quote-aware word splitter: keeps "quoted phrases" together as one token.
  function splitWords(v) {
    const out = [];
    const s = cleanInput(v);
    const re = /"[^"]+"|[^\s,]+/g;
    let m;
    while ((m = re.exec(s))) {
      const tok = m[0].trim();
      if (tok && tok !== '""') out.push(tok);
    }
    return out;
  }
  function stripLead(tok, ch) {
    return tok.startsWith('"') ? tok : tok.replace(new RegExp("^\\" + ch + "+"), "");
  }
  function splitList(v) {
    return String(v || "").split(/[,;]+/).map((w) => w.trim()).filter(Boolean);
  }
  // Quote-aware split on commas, semicolons, or AND (never splits inside "quoted phrases").
  function splitClauses(v) {
    const s = cleanInput(v), out = [];
    let cur = "", inQ = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '"') { inQ = !inQ; cur += ch; continue; }
      if (!inQ && (ch === "," || ch === ";")) { if (cur.trim()) out.push(cur.trim()); cur = ""; continue; }
      if (!inQ && /\s/.test(ch)) {
        const m = s.slice(i).match(/^\s+AND\s+/);
        if (m) { if (cur.trim()) out.push(cur.trim()); cur = ""; i += m[0].length - 1; continue; }
      }
      cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }
  function splitOr(v) {
    const s = String(v || ""), out = [];
    let cur = "", inQ = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '"') { inQ = !inQ; cur += ch; continue; }
      if (!inQ && /\s/.test(ch)) {
        const m = s.slice(i).match(/^\s+OR\s+/);
        if (m) { if (cur.trim()) out.push(cur.trim()); cur = ""; i += m[0].length - 1; continue; }
      }
      cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }
  // o.flags === false leaves Has attachment / Unread / Flagged / Important out of the query: the results
  // page applies them instead (the default), so they can be removed again without searching twice.
  function formToQuery(f, o) {
    f = f || {};
    const pre = f.where === "subject" ? "subject:" : f.where === "body" ? "body:" : "";
    const parts = [];
    const pushGroup = (grp) => {
      if (parts.length && !/\bAND$/.test(parts[parts.length - 1])) parts.push("AND");
      parts.push(grp);
    };
    const pushRequired = (tok) => {
      if (parts.length && parts[parts.length - 1].startsWith("(")) parts.push("AND");
      parts.push(tok);
    };
    // Words: tries AND first, then relaxes to OR; explicit OR is preserved.
    splitClauses(f.words).forEach((clause) => {
      const orAlts = splitOr(clause);
      if (orAlts.length > 1) {
        const alts = orAlts.map((a) => splitWords(a).map((w) => stripLead(w, "+")).filter(Boolean).map((w) => pre + w)).filter((a) => a.length)
          .map((a) => a.length > 1 ? "(" + a.join(" AND ") + ")" : a[0]);
        if (alts.length > 1) pushGroup("(" + alts.join(" OR ") + ")");
        else if (alts.length === 1) pushRequired(alts[0]);
      } else {
        splitWords(clause).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).forEach((w) => pushRequired(pre + w));
      }
    });
    // Must have: strict required words (never relaxed to OR); commas/semicolons/AND mean all; OR means either.
    splitClauses(f.must).forEach((clause) => {
      const orAlts = splitOr(clause);
      if (orAlts.length > 1) {
        const alts = orAlts.map((a) => splitWords(a).map((w) => stripLead(w, "+")).filter(Boolean).map((w) => pre + w)).filter((a) => a.length)
          .map((a) => a.length > 1 ? "(" + a.join(" AND ") + ")" : a[0]);
        if (alts.length > 1) {
          if (parts.length && !parts[parts.length - 1].startsWith("+") && !parts[parts.length - 1].startsWith("(")) parts.push("+(" + alts.join(" OR ") + ")");
          else pushGroup("(" + alts.join(" OR ") + ")");
        } else if (alts.length === 1) pushRequired("+" + alts[0]);
      } else {
        splitWords(clause).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).forEach((w) => pushRequired("+" + pre + w));
      }
    });
    // Exact phrase: commas/semicolons/AND mean all phrases; OR means either phrase.
    const phraseRaw = cleanInput(f.phrase).trim();
    if (phraseRaw) {
      const stripQ = (s) => s.replace(/"/g, "").trim();
      const fmtPhrase = (s) => pre + '"' + stripQ(s) + '"';
      // Each word is exact on its own (spaces, commas, semicolons and AND separate words); text the
      // person put in "quotes" stays one exact phrase. "a b OR c" = (a and b) or c.
      const exactWords = (s) => {
        const quoted = [];
        const rem = s.replace(/"([^"]+)"/g, (_m, p) => { if (p.trim()) quoted.push(p.trim()); return " "; });
        return quoted.concat(rem.split(/[\s,;]+/).map(stripQ).filter((p) => p && !/^(AND|OR)$/.test(p)));
      };
      splitClauses(phraseRaw).forEach((clause) => {
        const orAlts = splitOr(clause);
        if (orAlts.length > 1) {
          const alts = orAlts.map(exactWords).filter((a) => a.length).map((a) => a.length > 1 ? "(" + a.map(fmtPhrase).join(" AND ") + ")" : fmtPhrase(a[0]));
          if (alts.length > 1) {
            if (parts.length && !parts[parts.length - 1].startsWith("+") && !parts[parts.length - 1].startsWith("(")) parts.push("+(" + alts.join(" OR ") + ")");
            else pushGroup("(" + alts.join(" OR ") + ")");
          } else if (alts.length === 1) pushRequired("+" + alts[0]);
        } else {
          exactWords(clause).forEach((p) => pushRequired("+" + fmtPhrase(p)));
        }
      });
    }
    const any = splitWords(f.any).map((w) => stripLead(w, "+")).filter((w) => w && !/^(AND|OR)$/.test(w)).map((w) => pre + w);
    if (any.length === 1) parts.push((parts.length ? "AND " : "") + any[0]);
    else if (any.length > 1) parts.push((parts.length ? "AND " : "") + "(" + any.join(" OR ") + ")");
    // People fields: "a, b" or "a OR b" = either; "a AND b" or "a + b" = both; "-c" = not c.
    // Unquoted multi-word input like "alex example" becomes (from:*alex* AND from:*example*);
    // quoted "Marie Tremblay" stays an exact phrase from:"Marie Tremblay".
    // Passing an array of fields (e.g. ["to", "cc", "bcc"]) matches any of those headers.
    const personOne = (field, rawName) => {
      const trimmed = String(rawName || "").trim();
      if (!trimmed) return "";
      if (/^".*"$/.test(trimmed)) {
        const inner = trimmed.slice(1, -1).trim();
        return inner ? field + ':"' + inner + '"' : "";
      }
      const unquoted = trimmed.replace(/"/g, "").trim();
      if (/\s/.test(unquoted)) {
        const toks = unquoted.split(/\s+/).filter(Boolean).map((w) =>
          field + ":" + (/[*@]/.test(w) ? w : "*" + w + "*")
        );
        return toks.length > 1 ? "(" + toks.join(" AND ") + ")" : (toks[0] || "");
      }
      return field + ":" + unquoted;
    };
    const person = (fields, rawName) => {
      const list = Array.isArray(fields) ? fields : [fields];
      const exprs = list.map((fl) => personOne(fl, rawName)).filter(Boolean);
      return exprs.length > 1 ? "(" + exprs.join(" OR ") + ")" : (exprs[0] || "");
    };
    const people = (fields, v) => {
      const text = String(v || "").trim();
      if (!text) return;
      const list = Array.isArray(fields) ? fields : [fields];
      const nots = [];
      const kept = text.replace(/(^|[,;]|\s)-\s*("[^"]+"|[^,;+&\s][^,;+&]*?)(?=\s*(?:[,;+&]|\s(?:AND|OR)\s|$))/g,
        (_m, lead, name) => { nots.push(name.trim()); return lead; });
      const alts = kept.split(/\s*[,;]\s*|\s+OR\s+/).map((x) => x.trim()).filter(Boolean).map((alt) => {
        const names = alt.split(/\s*[+&]\s*|\s+AND\s+/).map((x) => x.trim()).filter(Boolean);
        const terms = names.map((n) => person(list, n)).filter(Boolean);
        return terms.length > 1 ? "(" + terms.join(" AND ") + ")" : terms[0];
      }).filter(Boolean);
      if (alts.length === 1) parts.push((parts.length && alts[0][0] === "(" ? "AND " : "") + alts[0]);
      else if (alts.length > 1) parts.push((parts.length ? "AND " : "") + "(" + alts.join(" OR ") + ")");
      nots.forEach((n) => {
        list.forEach((fl) => {
          const p = personOne(fl, n);
          if (p) parts.push(p.startsWith("(") ? "NOT " + p : "-" + p);
        });
      });
    };
    people("from", f.from);
    people(["to", "cc", "bcc"], f.to);
    people("cc", f.cc);
    // Category and attachment names are names, not search syntax: a stray quote can't end the field.
    const nameOf = (v) => v.replace(/"/g, "").trim();
    splitList(f.category).map(nameOf).filter(Boolean).forEach((c, i, all) => {
      const t = "category:" + (/\s/.test(c) ? '"' + c + '"' : c);
      if (all.length === 1) parts.push(t);
      else if (i === 0) parts.push((parts.length ? "AND " : "") + "(" + all.map((x) => "category:" + (/\s/.test(x) ? '"' + x + '"' : x)).join(" OR ") + ")");
    });
    splitList(f.attachName).map(nameOf).filter(Boolean).forEach((a) => parts.push("attachment:" + (/\s/.test(a) ? '"' + a + '"' : a)));
    if (f.date === "custom") {
      // Only a real calendar date (YYYY-MM-DD, as the date picker gives it) is searched.
      const day = (v) => (realYmd(String(v || "").trim()) ? String(v).trim() : "");
      let after = day(f.after), before = day(f.before);
      if (after && before && after > before) [after, before] = [before, after];
      if (after) parts.push("received>=" + after);
      if (before) parts.push("received<=" + before);
    } else if (f.date) {
      parts.push("received:" + (/\s/.test(f.date) ? '"' + f.date + '"' : f.date));
    }
    if (!o || o.flags !== false) {
      if (f.attachments) parts.push("hasattachments:yes");
      if (f.unread) parts.push("isread:no");
      if (f.flagged) parts.push("isflagged:yes");
      if (f.important) parts.push("importance:high");
    }
    splitWords(f.exclude).map((w) => stripLead(w, "-")).filter(Boolean).forEach((w) => parts.push("-" + w));
    return parts.join(" ").trim();
  }

  // ---------- refine: fuzzy / regex filter on visible results ----------
  function norm(t) {
    return String(t || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
  }
  // Edit distance where swapping two neighbouring letters counts as one typo.
  function lev(a, b, max) {
    if (Math.abs(a.length - b.length) > max) return max + 1;
    let pp = null, prev = Array.from({ length: b.length + 1 }, (_, j) => j);
    for (let i = 1; i <= a.length; i++) {
      const cur = [i];
      let best = i;
      for (let j = 1; j <= b.length; j++) {
        let v = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
        if (pp && i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) v = Math.min(v, pp[j - 2] + 1);
        cur[j] = v;
        if (v < best) best = v;
      }
      if (best > max) return max + 1;
      pp = prev;
      prev = cur;
    }
    return prev[b.length];
  }
  // Typo allowance by word length (1 from 5 letters, 2 from 9), as search engines commonly do.
  function maxTypos(term) { return term.length < 5 ? (term.length === 4 ? 1 : 0) : term.length < 9 ? 1 : 2; }

  // mode "fuzzy": words separated by spaces, all must match (typos, prefixes, plural/singular,
  //   same root). "quoted text" must appear as is. -word excludes. a|b matches either.
  // mode "regex": a JavaScript regular expression, case-insensitive unless it has capitals.
  function makeMatcher(text, mode) {
    text = String(text || "").trim();
    if (!text) return { test: () => true, empty: true };
    if (mode === "regex") {
      let src = text, flags = /[A-Z]/.test(text) ? "" : "i";
      const lit = text.match(/^\/(.+)\/([a-z]*)$/);
      if (lit) { src = lit[1]; flags = lit[2]; }
      if (src.length > 200) return { error: "Regex is too long (max 200 characters).", test: () => true };
      if (/([+*?]|\{\d+,\d*\})\s*\)?\s*([+*?]|\{\d+,\d*\})/.test(src)) {
        return { error: "Regex contains nested quantifiers that could freeze the page.", test: () => true };
      }
      try {
        const re = new RegExp(src, flags.replace(/g/g, ""));
        return { test: (t) => re.test(t) };
      } catch (e) {
        return { error: "Invalid regex: " + e.message, test: () => true };
      }
    }
    const phrases = [], terms = [], nots = [];
    text.replace(/(-?)"([^"]+)"|(-?)(\S+)/g, (_m, n1, ph, n2, w) => {
      if (ph) (n1 ? nots : phrases).push(norm(ph));
      else if (w) (n2 && w.length > 1 ? nots : terms).push(n2 && w.length > 1 ? norm(w) : norm(n2 + w).replace(/^\+/, ""));
      return "";
    });
    const termMatchers = terms.map((t) => t.split("|").filter(Boolean).map((alt) => {
      const forms = new Set(wordForms(alt));
      const st = stem(alt);
      const k = maxTypos(alt);
      return (words, full) => (alt.length >= 3 && full.includes(alt)) || words.some((w) =>
        w.startsWith(alt) || forms.has(w) || (st && w.startsWith(st)) ||
        (k && lev(w.slice(0, alt.length + k), alt, k) <= k));
    }));
    return {
      test(raw) {
        const t = norm(raw);
        const words = t.split(/[^a-z0-9@._-]+/).filter(Boolean);
        if (nots.some((n) => (n.includes(" ") ? t.includes(n) : words.some((w) => w.startsWith(n))))) return false;
        if (!phrases.every((p) => t.includes(p))) return false;
        return termMatchers.every((alts) => alts.some((m) => m(words, t)));
      }
    };
  }

  // ---------- dates as Outlook shows them in the message list ----------
  // "10:42 AM", "14:05", "Yesterday", "Tue", "Tue 11/12", "Mon 2025-11-03 3:14 PM", "11/12/2025",
  // "Dec 3", "December 3, 2025", "3 déc.", "3 décembre 2025", "Hier"... Returns a timestamp or null.
  const MONTHS_RE = [
    "jan(uary|vier|v)?", "feb(ruary)?|f[eé]v(rier|r)?", "mar(ch|s)?", "apr(il)?|avr(il)?", "may|mai",
    "june?|juin", "july?|juill?(et)?", "aug(ust)?|ao[uû]t?", "sep(t(ember|embre)?)?", "oct(ober|obre)?",
    "nov(ember|embre)?", "dec(ember)?|d[eé]c(embre)?"
  ];
  const DAYS_RE = ["sun(day)?|dim(anche)?", "mon(day)?|lun(di)?", "tue(s(day)?)?|mar(di)?", "wed(nesday)?|mer(credi)?",
    "thu(r(s(day)?)?)?|jeu(di)?", "fri(day)?|ven(dredi)?", "sat(urday)?|sam(edi)?"];
  function monthIndex(t) {
    t = t.toLowerCase().replace(/\.$/, "");
    for (let i = 0; i < 12; i++) if (new RegExp("^(" + MONTHS_RE[i] + ")$").test(t)) return i;
    return -1;
  }
  function parseOutlookDate(text, nowMs, locale) {
    let t = String(text || "").trim().replace(/\s+/g, " ").replace(/^(?:received|sent|re[cç]ue?|envoy[ée]e?)(?:\s+le)?\s*:?\s*/i, "");
    if (!t || t.length > 60) return null;
    const now = new Date(nowMs || Date.now());
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const usOrder = /^en-us/i.test(locale || (typeof navigator !== "undefined" ? navigator.language : "en-US"));
    let hours = 0, mins = 0, hasTime = false;
    // time part (including fr-CA "14 h 05" and "14 déc. 2026 à 14:05")
    t = t.replace(/(?:\s+[àa]\s+)?\b(\d{1,2})\s*[:h]\s*(\d{2})(?::\d{2})?\s*([ap])?\.?\s*m?\.?(?=$|\s)/i, (_m, h, mi, ap) => {
      hours = Number(h) % (ap ? 12 : 24); mins = Number(mi); hasTime = true;
      if (ap && /p/i.test(ap)) hours += 12;
      return "";
    }).trim().replace(/[,\s]+$/, "").replace(/\s+[àa]$/i, "").trim();
    const at = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate(), hours, mins).getTime();
    if (!t) return hasTime ? at(today) : null;
    if (/^(today|aujourd.hui)$/i.test(t)) return at(today);
    if (/^(yesterday|hier)$/i.test(t)) return at(new Date(today.getTime() - 864e5));
    // leading weekday
    let weekday = -1;
    t = t.replace(/^([a-zé]+)\.?,?\s*/i, (m, w) => {
      for (let i = 0; i < 7; i++) if (new RegExp("^(" + DAYS_RE[i] + ")$", "i").test(w)) { weekday = i; return ""; }
      return m;
    }).trim();
    if (!t && weekday >= 0) {
      const back = (today.getDay() - weekday + 7) % 7;
      return at(new Date(today.getTime() - back * 864e5));
    }
    const fixYear = (y, m, d) => {
      if (y == null) {
        let dt = new Date(today.getFullYear(), m, d);
        if (dt.getTime() > today.getTime() + 864e5) dt = new Date(today.getFullYear() - 1, m, d);
        return dt;
      }
      y = Number(y); if (y < 100) y += 2000;
      return new Date(y, m, d);
    };
    let m;
    if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) return at(new Date(+m[1], +m[2] - 1, +m[3]));
    if ((m = t.match(/^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?$/))) {
      let a = +m[1], b = +m[2];
      let mo, d;
      if (a > 12) { d = a; mo = b; } else if (b > 12) { mo = a; d = b; } else if (usOrder) { mo = a; d = b; } else { d = a; mo = b; }
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      return at(fixYear(m[3], mo - 1, d));
    }
    if ((m = t.match(/^([a-zéû]+)\.?\s+(\d{1,2})(?:,?\s+(\d{4}))?$/i)) && monthIndex(m[1]) >= 0) return at(fixYear(m[3], monthIndex(m[1]), +m[2]));
    if ((m = t.match(/^(\d{1,2})(?:er)?\s+([a-zéû]+)\.?(?:\s+(\d{4}))?$/i)) && monthIndex(m[2]) >= 0) return at(fixYear(m[3], monthIndex(m[2]), +m[1]));
    return null;
  }

  // ---------- folder scope classification (client-side) ----------
  const FOLDER_SCOPES = [
    ["all", "All folders"],
    ["inbox", "Inbox only"],
    ["deleted_archived", "Deleted / Archived"],
    ["user", "User-created folders"]
  ];
  const INBOX_FOLDER_RE = /^(inbox|bo[îi]te de r[ée]ception)$/i;
  const DELETED_ARCHIVED_RE = /^(deleted items|deleted|trash|corbeille|[ée]l[ée]ments supprim[ée]s|archive|archives|archived)$/i;
  const SYSTEM_FOLDER_RE = /^(sent items|sent|[ée]l[ée]ments envoy[ée]s|drafts|brouillons|junk email|junk|spam|courriers? ind[ée]sirables?|ind[ée]sirables|outbox|bo[îi]te d['’]envoi|conversation history|historique des conversations|clutter|rss feeds|flux rss|notes|sync issues|probl[èe]mes de synchronisation|scheduled|planifi[ée]s?|snoozed|en attente|report[ée]s?)$/i;

  function classifyFolder(name) {
    const f = String(name || "").trim();
    if (!f) return "unknown";
    if (INBOX_FOLDER_RE.test(f)) return "inbox";
    if (DELETED_ARCHIVED_RE.test(f)) return "deleted_archived";
    if (SYSTEM_FOLDER_RE.test(f)) return "system";
    return "user";
  }
  function matchesFolderScope(row, scope) {
    if (!scope || scope === "all") return true;
    const kind = classifyFolder(row && row.folder);
    if (scope === "inbox") return kind === "inbox";
    if (scope === "deleted_archived") return kind === "deleted_archived";
    if (scope === "user") return kind === "user";
    return true;
  }

  // Deterministic search ID from normalized query + options (used to avoid duplicate report tabs).
  // The settings that change what a search finds: a finished search made with other values is not
  // shown again as if it were this one.
  function searchConfig(settings) {
    const s = Object.assign({}, DEFAULTS, settings || {});
    return JSON.stringify([s.wordForms !== false, s.stemming !== false, s.includeSynonyms !== false,
      s.includeSynonyms !== false ? String(s.synonyms || "") : "", Number(s.typos) || 0, s.relax !== false,
      Number(s.maxResults) || 0, !!s.checkAttachments, s.checkWords !== false, !!s.serverFilters]);
  }
  function searchId(opts) {
    const o = opts || {};
    const normQ = String(o.raw || "").trim().replace(/\s+/g, " ").toLowerCase();
    // o.settings: the settings that change which emails a search finds or how many (see searchConfig).
    const key = [normQ, o.history ? "1" : "0", o.folder || "all", o.fuzzy === false ? "0" : "1", o.mailbox || "", o.slice || "", o.settings || ""].join("|");
    let h1 = 0x811c9dc5, h2 = 0x01000193;
    for (let i = 0; i < key.length; i++) {
      const c = key.charCodeAt(i);
      h1 = Math.imul(h1 ^ c, 0x01000193);
      h2 = Math.imul(h2 ^ (c + i), 0x85ebca6b);
    }
    return "s" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }

  // Outlook's rows put extra short lines in front of the sender: avatar initials ("ES"), tags
  // ("Externe", "Non lu", "Réduit"). Taking the first two lines by position then gives the wrong
  // From and Subject, so drop them. `lines` are the row's text lines with the date already removed.
  const ROW_TAG = /^(externe|external|expéditeur externe|external sender|non lu|unread|réduit|collapsed|développé|expanded|brouillon|draft|[ée]pingl[ée]|pinned)$/i;
  // avatar: the initials Outlook drew in the sender's avatar, when the row shows them (optional).
  function cleanRowLines(lines, avatar) {
    const out = [];
    lines.forEach((l, i) => { if (!(i < 4 && ROW_TAG.test(l.trim()))) out.push(l); });
    const first = out[0] || "";
    if (avatar && out.length > 2 && first.trim() === String(avatar).trim()) { out.shift(); return out; }
    if (out.length > 2 && /^[A-Z\u00C0-\u00DD]{2,3}$/.test(first)) {
      const words = (out[1] || "").split(/[\s,]+/).filter(Boolean).map((w) => w[0].toUpperCase());
      // Avatar initials of the name that follows: in order ("MT" Marie Tremblay), the first two, or
      // first and last word ("SB" for "Smith, Alex B").
      if (first === words.slice(0, first.length).join("") || first === words.slice(0, 2).join("") ||
          (first.length === 2 && words.length > 2 && first === words[0] + words[words.length - 1])) out.shift();
    }
    return out;
  }

  // A search needs a term of at least 3 characters (2 for Chinese, Japanese and Korean, where one
  // character is a word). Operators, field names (from:), quotes and date bounds don't count, so
  // "from:x" and "+a +b" are refused, while "from:bob" and "+budget" are fine. One shared rule for
  // the popup, the form, the Outlook box and the background job.
  const MIN_CHARS = 3;
  function hasMinChars(raw) {
    const text = String(raw || "")
      .replace(/\b(?:received|sent)\s*(?:>=|<=|>|<)\s*\d{4}-\d{2}-\d{2}\b/gi, " ")
      .replace(/\b[a-z]+:/gi, " ")
      .replace(/\b(?:AND|OR|NOT)\b/g, " ");
    return text.split(/[\s+\-"*()<>=,;]+/).some((w) =>
      /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/.test(w) ? w.length >= 2 : w.length >= MIN_CHARS);
  }

  // When Outlook finds nothing it may silently search a "corrected" query and say so in the list pane:
  // "Showing results for learn to track. We didn't find any results for learn2trakc." (also in French).
  // Those rows are not matches for what was typed. Returns the correction, or "" when there is none.
  const CORRECTED_RE = /(?:Affichage des r[ée]sultats pour|Showing results for)\s+([^\n]{1,120}?)\s*[.\n]\s*(?:Nous n.avons trouv[ée] aucun r[ée]sultat pour|Aucun r[ée]sultat trouv[ée] pour|We didn.t find any results for)/i;
  function outlookCorrection(text) {
    const m = CORRECTED_RE.exec(String(text || ""));
    return m ? m[1].trim() : "";
  }

  const api = { cleanRowLines, hasMinChars, outlookCorrection, MIN_CHARS, SLICE_UNITS, DEFAULTS, parse, buildQuery, buildTargets, parseSynonyms, wordForms, stem, explainText,
    formToQuery, makeMatcher, lev, maxTypos, typoVariants, buildPasses, cleanInput, suggest, isKnownWord, isCommonWord, differentWords, makeVisibilityTest, wordFamilies, stripWordQuotes, dropExclusions, quickCheckFor, stepGroups, stepOf,
    plainQuery, parseOutlookDate, FOLDER_SCOPES, classifyFolder, matchesFolderScope, searchId, searchConfig, clipKey,
    sanitizeOutlookHost, sanitizeM365Host, sanitizeSharepointHost };
  root.DeepSearch = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

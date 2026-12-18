// English and French word forms, light stemming, typo generation (QWERTY/AZERTY), and dictionary lookup.
// Needs shared.js (DSShared) loaded first (or required in Node).
(function (root) {
  "use strict";

  const SH = root.DSShared || (typeof require !== "undefined" ? require("./shared.js") : null);
  const deaccent = SH ? SH.deaccent : (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  const STOPWORDS = new Set(
    ("a an and are as at be by for from has have i in is it of on or the to was " +
     "were with this that le la les de des du un une et ou en pour dans sur au aux")
      .split(" ")
  );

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

  // ---------- likely misspellings ----------
  // Most typing errors are a single slip: a missing, extra, swapped or wrong letter (Damerau, 1964).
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
    const plain = deaccent(w);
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
    // A letter typed twice (bradiphoo, budgett) is far likelier than one missing from a pair: the shorter
    // spellings come first among the double-letter slips.
    kinds.double.sort((a, b) => (a.length < w.length ? 0 : 1) - (b.length < w.length ? 0 : 1));
    // A stray trailing character (recobundlesx -> recobundles, recobundlex -> recobundle) is a common slip: try it first.
    const dropLast = w.slice(0, -1);
    if (kinds.missing.includes(dropLast)) kinds.missing = [dropLast, ...kinds.missing.filter((v) => v !== dropLast)];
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

  const api = { STOPWORDS, OTHER_SCRIPT, wordForms, stem, lev, maxTypos, typoVariants, isCommonWord, differentWords, isKnownWord, suggest };
  root.DSLinguistics = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

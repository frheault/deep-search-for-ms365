// Scoring and highlighting of collected results, for the report page.
// Needs query.js (DeepSearch) loaded first.
(function (root) {
  "use strict";
  const DS = root.DeepSearch || (typeof require !== "undefined" ? require("./query.js") : null);

  const KIND_WEIGHT = { exact: 1, fix: 0.95, form: 0.8, stem: 0.6, part: 0.5, fuzzy: 0.45 };
  const KIND_LABEL = { exact: "exact", fix: "did you mean", form: "other form", stem: "same root", part: "part of a word", fuzzy: "typo" };
  const FIELD_WEIGHT = { subject: 1, from: 0.8, preview: 0.6, text: 0.5 };

  function norm(t) {
    return String(t || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
  }
  const maxTypos = (t) => DS.maxTypos(t);
  function esc(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }

  // Pull the words to look for out of a query (same syntax as the search).
  function extractTerms(raw, settings, suggestions) {
    const fixes = new Map((suggestions || []).map((x) => [norm(x.word), norm(x.fix)]));
    const s = Object.assign({}, DS.DEFAULTS, settings || {});
    const syn = s.includeSynonyms ? DS.parseSynonyms(s.synonyms) : new Map();
    const { tree } = DS.parse(raw);
    const terms = [], nots = [], locals = [];
    let groupSeq = 0;
    (function walk(n, neg, group) {
      if (!n) return;
      if (n.type === "not") return walk(n.child, !neg, group);
      if (n.type === "group") return walk(n.child, neg, group);
      // Alternatives joined by OR count as one requirement.
      if (n.type === "or") { const g = group || "g" + ++groupSeq; return n.items.forEach((x) => walk(x, neg, g)); }
      if (n.type === "implicit") return n.items.forEach((x) => walk(x, neg, group));
      let text = null, phrase = false;
      if (n.type === "local") {
        if (!neg) locals.push({ text: n.value, norm: norm(n.value), local: true, words: [norm(n.value)], group: "l" + ++groupSeq, must: true });
        return;
      }
      if (n.type === "word") text = n.value.replace(/\*$/, "");
      else if (n.type === "phrase") { text = n.value; phrase = true; }
      else if (n.type === "field" && /^(subject|body|attachment|attachments|filename|title)$/.test(n.field) && !n.op) {
        text = n.value.replace(/\*$/, ""); phrase = !!n.quoted && /\s/.test(n.value);
      } else if (n.type === "field" && /^(from|to|cc)$/.test(n.field)) {
        text = n.value.replace(/^\*+|\*+$/g, ""); phrase = /\s/.test(text);
      }
      if (!text) return;
      const t = norm(text);
      if (!phrase && t.length < 2) return;
      const entry = { text, norm: t, phrase, must: !!n.must || !!n.required, words: t.split(/\s+/),
        group: group || "t" + ++groupSeq };
      if (!phrase) {
        entry.forms = new Set(DS.wordForms(t));
        (syn.get(t) || []).forEach((x) => DS.wordForms(norm(x)).forEach((f) => entry.forms.add(f)));
        entry.stem = DS.stem(t);
        if (fixes.has(t)) entry.fix = fixes.get(t);
        if (n.code) entry.partWords = n.parts.map(norm); // INV-2024-0457 written as "INV 2024 0457"
      }
      (neg ? nots : terms).push(entry);
    })(tree, false, null);
    const seen = new Set();
    return {
      terms: terms.filter((t) => (seen.has(t.norm) ? false : seen.add(t.norm))).concat(locals),
      nots,
      locals
    };
  }

  // How a single word of the text relates to a term.
  function wordKind(w, term) {
    if (term.phrase) return null;
    const t = term.norm;
    if (term.local) return w.includes(t) ? (w === t ? "exact" : "part") : null;
    if (w === t) return "exact";
    if (term.forms && term.forms.has(w)) return "form";
    // The correctly spelled word counts almost like an exact match.
    if (term.fix && (w === term.fix || DS.wordForms(term.fix).includes(w))) return "fix";
    if (w.length > t.length && w.startsWith(t)) return "stem";
    if (term.stem && w.startsWith(term.stem) && w.length >= term.stem.length) return "stem";
    const k = maxTypos(t);
    if (k && Math.abs(w.length - t.length) <= k && DS.lev(w, t, k) <= k) return "fuzzy";
    // Inside a longer word or number: 4521 in 45210, w65 in abcw65xyz.
    if (t.length >= 3 && w.length > t.length && w.includes(t)) return "part";
    return null;
  }

  const WORD_RE = /[\p{L}\p{N}][\p{L}\p{N}'’_.@-]*[\p{L}\p{N}]|[\p{L}\p{N}]/gu;
  function tokens(text) {
    const out = [];
    let m, last = 0;
    text = String(text || "");
    WORD_RE.lastIndex = 0;
    while ((m = WORD_RE.exec(text))) {
      if (m.index > last) out.push({ sep: text.slice(last, m.index) });
      out.push({ word: m[0], n: norm(m[0]) });
      last = m.index + m[0].length;
    }
    if (last < text.length) out.push({ sep: text.slice(last) });
    return out;
  }

  // Mark each word token with the best match it has.
  function annotate(text, info) {
    const toks = tokens(text);
    const words = toks.filter((t) => t.word);
    // phrases: consecutive words
    info.terms.filter((t) => t.phrase || t.partWords).forEach((term) => {
      const seq = term.phrase ? term.words : term.partWords;
      for (let i = 0; i + seq.length <= words.length; i++) {
        if (seq.every((pw, j) => words[i + j].n === pw)) {
          for (let j = 0; j < seq.length; j++) {
            words[i + j].kind = "exact"; words[i + j].term = term.text;
          }
        }
      }
    });
    words.forEach((w) => {
      if (w.kind) return;
      let best = null;
      info.terms.forEach((term) => {
        const k = wordKind(w.n, term);
        if (k && (!best || KIND_WEIGHT[k] > KIND_WEIGHT[best.k])) best = { k, term: term.text };
      });
      if (best) { w.kind = best.k; w.term = best.term; }
    });
    return toks;
  }

  function highlight(text, info) {
    return annotate(text, info).map((t) => {
      if (t.sep !== undefined) return esc(t.sep);
      if (t.kind === "exact") return "<b>" + esc(t.word) + "</b>";
      if (t.kind) return '<mark class="k-' + t.kind + '" title="' + esc(KIND_LABEL[t.kind] + " of “" + t.term + "”") + '">' + esc(t.word) + "</mark>";
      return esc(t.word);
    }).join("");
  }

  // row: { from, subject, preview, text }
  function scoreRow(row, info, passId) {
    const fields = ["subject", "from", "preview"].filter((f) => row[f]);
    if (!fields.length) fields.push("text");
    const annotated = {};
    fields.forEach((f) => (annotated[f] = annotate(row[f], info).filter((t) => t.word)));
    let total = 0, max = 0, missingMust = 0;
    const hits = [];
    const groups = new Map();
    info.terms.forEach((t) => { if (!groups.has(t.group)) groups.set(t.group, []); groups.get(t.group).push(t); });
    groups.forEach((members) => {
      const weight = members.every((t) => t.phrase) ? 1.5 : 1;
      max += weight;
      let groupBest = 0, groupMust = members.some((t) => t.must);
      members.forEach((term) => {
        let best = 0, bestKind = null, fieldsHit = 0, count = 0;
        fields.forEach((f) => {
          let fb = 0, fk = null;
          annotated[f].forEach((w) => {
            if (w.term !== term.text) return;
            count++;
            if (KIND_WEIGHT[w.kind] > fb) { fb = KIND_WEIGHT[w.kind]; fk = w.kind; }
          });
          if (fb) fieldsHit++;
          const v = fb * FIELD_WEIGHT[f];
          if (v > best) { best = v; bestKind = fk; }
        });
        hits.push({ term: term.text, norm: term.norm, kind: bestKind, group: term.group, count });
        if (best) groupBest = Math.max(groupBest, Math.min(1, best + 0.1 * (fieldsHit - 1)));
      });
      total += weight * groupBest;
      if (!groupBest && groupMust) missingMust++;
    });
    let score = max ? (total / max) * 100 : 0;
    if (missingMust) score *= 0.6;
    const all = norm([row.subject, row.from, row.preview, row.text].join(" "));
    if (info.nots.some((n) => all.includes(n.norm))) score *= 0.3;
    // Outlook found it, so it matched somewhere (often the full body). Earlier passes are
    // stricter, so what they find deserves a higher floor.
    const FLOOR = { quoted: 54, exact: 50, unquoted: 46, forms: 42, slice: 40, root: 34, typos: 24, any: 10 };
    score = Math.max(score, FLOOR[passId] != null ? FLOOR[passId] : 5);
    // Found only by the plain-word retry: the search's filters were not applied.
    if (row.fallback) score = Math.min(score, Math.round(score * 0.6));
    // Occurrences: how many words in the sender, subject and preview matched any search term.
    const occ = hits.reduce((n, h) => n + h.count, 0);
    return { score: Math.round(score), hits, occ };
  }

  // Text the person asked to find inside words (*w65): rows must contain all of it.
  function passesLocal(row, info) {
    if (!info.locals || !info.locals.length) return true;
    const all = norm([row.subject, row.from, row.preview, row.text].join(" "));
    return info.locals.every((l) => all.includes(l.norm));
  }

  const api = { extractTerms, highlight, scoreRow, annotate, passesLocal, KIND_LABEL };
  root.DeepScore = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

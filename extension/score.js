// Scoring and highlighting of collected results, for the report page.
// Needs query.js (DeepSearch) loaded first.
(function (root) {
  "use strict";
  const DS = root.DeepSearch || (typeof require !== "undefined" ? require("./query.js") : null);

  const KIND_WEIGHT = { exact: 1, fix: 0.95, form: 0.8, stem: 0.6, part: 0.5, fuzzy: 0.45 };
  const KIND_LABEL = { exact: "exact", fix: "did you mean", form: "other form", stem: "same root", part: "part of a word", fuzzy: "typo" };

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
    (function walk(n, neg, group, scoped) {
      if (!n) return;
      if (n.type === "not") {
        const inner = n.child && n.child.type === "group" ? n.child.child : n.child;
        const compoundNeg = !neg && inner && inner.type === "implicit" && inner.items && inner.items.length > 1;
        return walk(n.child, !neg, group, scoped || compoundNeg);
      }
      if (n.type === "group") return walk(n.child, neg, group, scoped);
      // Alternatives joined by OR count as one requirement; under NOT, NOT (a OR b) = (NOT a) AND (NOT b).
      if (n.type === "or") { const g = group || "g" + ++groupSeq; return n.items.forEach((x) => walk(x, neg, g, scoped || !neg)); }
      if (n.type === "implicit") return n.items.forEach((x) => walk(x, neg, group, scoped));
      let text = null, phrase = false, field = null;
      if (n.type === "local") {
        if (!neg) locals.push({ text: n.value, norm: norm(n.value), local: true, words: [norm(n.value)], group: "l" + ++groupSeq, must: true });
        return;
      }
      if (n.type === "word") text = n.value.replace(/\*$/, "");
      else if (n.type === "phrase") { text = n.value; phrase = true; }
      else if (n.type === "field" && /^(subject|body|attachment|attachments|filename|title)$/.test(n.field) && !n.op) {
        field = n.field; text = n.value.replace(/\*$/, ""); phrase = !!n.quoted && /\s/.test(n.value);
      } else if (n.type === "field" && n.field === "from") {
        // Outlook list rows expose From, but never To or Cc — treat to:/cc: as server filters, not missing words.
        field = n.field; text = n.value.replace(/^\*+|\*+$/g, ""); phrase = /\s/.test(text);
      }
      if (!text) return;
      const t = norm(text);
      if (!phrase && t.length < 2) return;
      const entry = { text, norm: t, phrase, field, topLevel: !scoped, must: !!n.must || !!n.required,
        words: tokens(t).filter((x) => x.word).map((x) => x.n),
        group: group || "t" + ++groupSeq };
      if (!phrase) {
        entry.forms = new Set(DS.wordForms(t));
        (syn.get(t) || []).forEach((x) => DS.wordForms(norm(x)).forEach((f) => entry.forms.add(f)));
        entry.stem = DS.stem(t);
        if (fixes.has(t)) entry.fix = fixes.get(t);
        if (n.code) entry.partWords = n.parts.map(norm); // INV-2024-0457 written as "INV 2024 0457"
      }
      (neg ? nots : terms).push(entry);
    })(tree, false, null, false);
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
    // An ordinary ending (weight -> weighted, weights, weighting; année -> années) is another form of the word.
    if (w.length > t.length && w.startsWith(t) && /^(s|es|e|ee|ees|d|ed|ing|er|ers|ly|ment|ments|ent|ant|ation|ations)$/.test(w.slice(t.length))) return "form";
    if (w.length > t.length && w.startsWith(t)) return "stem";
    if (term.stem && w.startsWith(term.stem) && w.length >= term.stem.length) return "stem";
    const k = maxTypos(t);
    if (k && Math.abs(w.length - t.length) <= k && DS.lev(w, t, k) <= k && !(DS.differentWords && DS.differentWords(w, t))) return "fuzzy";
    // Inside a longer word or number: 4521 in 45210, w65 in abcw65xyz.
    if (t.length >= 3 && w.length > t.length && w.includes(t)) return "part";
    return null;
  }

  const WORD_RE = /[\p{L}\p{N}][\p{L}\p{N}_.@-]*[\p{L}\p{N}]|[\p{L}\p{N}]/gu;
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
    // phrases and multi-token words (e.g. aujourd'hui, O'Brien, INV-2024-0457): consecutive tokens
    info.terms.filter((t) => t.phrase || t.partWords || (t.words && t.words.length > 1)).forEach((term) => {
      const seq = term.partWords ? term.partWords : term.words;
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

  function highlightNodes(text, info, doc) {
    const d = doc || document;
    const frag = d.createDocumentFragment();
    annotate(text, info).forEach((t) => {
      if (t.sep !== undefined) {
        frag.appendChild(d.createTextNode(t.sep));
      } else if (t.kind === "exact") {
        const b = d.createElement("b");
        b.textContent = t.word;
        frag.appendChild(b);
      } else if (t.kind) {
        const m = d.createElement("mark");
        m.className = "k-" + t.kind;
        m.title = KIND_LABEL[t.kind] + " of \u201c" + t.term + "\u201d";
        m.textContent = t.word;
        frag.appendChild(m);
      } else {
        frag.appendChild(d.createTextNode(t.word));
      }
    });
    return frag;
  }

  // ---- Scoring formula (0-100) --------------------------------------------------------
  // Each search term (or group of OR alternatives) gets a 0-1 "term score"; the row score is the
  // weighted average over terms, so an email matching every term beats one matching a single term.
  //
  //   base     = KIND_WEIGHT[match kind] x FIELD_WEIGHT[where it was seen]      (best over fields)
  //              exact 1 > did-you-mean .95 > other form .8 > same root .6 > part-of-word .5 > typo .45
  //              subject 1 > sender .75 > preview .6
  //   bonus    = .45 x occurrences + .35 x spread over fields + .20 x match opens the subject
  //              occurrences = log2(matching words)/3 capped at 1 (2 hits .33, 8 hits 1)
  //   term     = .9 x base + .1 x bonus                       (exact in subject: 90, up to 100)
  //   attached = a term Outlook found in an attachment (attachment:"term" after the search): .9 x .4
  //   unseen   = Outlook also searches the full body, which we can't read. A term we cannot see
  //              only MAY be in the rest of the email (Outlook also matches attachments and other
  //              forms), so it gets little: .12 (body weight) x how strict the pass was
  //              (exact 1, forms .8, typos .45, any-word .15). What shows is proof; this isn't.
  //   row      = 100 x sum(weight x term) / sum(weight)       phrases weigh 2, other terms 1
  //   coverage x (.7 + .3 x share of the terms you can see)   like Lucene's classic "coord": an
  //              email showing all your words beats one showing a single word, even in the subject
  //   nearness + up to 6 points when different terms sit close together in one field (the
  //              smallest stretch of words holding the most terms, as in proximity ranking)
  //   then     x .6 if a required (+) term is missing in an any-word pass, x .3 if an excluded
  //              (-) word shows, x .6 if found only by the plain-word retry,
  //              + up to 3 points when matched words make up much of the visible text.
  //   A term seen in several fields adds up (1 - product of what each field leaves), as BM25F
  //   pools a term's fields before capping, instead of keeping only the best field.
  const FIELD_W = { subject: 1, from: 0.75, preview: 0.6 };
  const BODY_W = 0.12;
  const COVER_MIN = 0.7, NEAR_PTS = 6;
  // A word Outlook found in an attachment (attachment:"word"): proof it is in the email, but not in
  // its text, so it counts less than a visible word and far more than "may be in the body".
  const ATTACH_W = 0.4;
  const PASS_W = { quoted: 1, exact: 1, unquoted: 1, forms: 0.8, slice: 0.8, typos: 0.45, any: 0.15 };

  // row: { from, subject, preview, text }
  function scoreRow(row, info, passId) {
    const fields = ["subject", "from", "preview"].filter((f) => row[f]);
    if (!fields.length) fields.push("text");
    const annotated = {};
    fields.forEach((f) => (annotated[f] = annotate(row[f], info).filter((t) => t.word)));
    const passW = row.fallback ? PASS_W.any : (PASS_W[passId] != null ? PASS_W[passId] : 0.5);
    let total = 0, max = 0, missingMust = 0, missingPhrase = 0, matchedWords = 0, seenW = 0;
    const hits = [];
    const groups = new Map();
    const inAttach = new Set((row.attachTerms || []).map(norm));
    info.terms.forEach((t) => { if (!groups.has(t.group)) groups.set(t.group, []); groups.get(t.group).push(t); });
    groups.forEach((members) => {
      const isPhraseGroup = members.every((t) => t.phrase);
      const weight = isPhraseGroup ? 2 : 1;
      max += weight;
      let groupBest = 0, groupSeen = false, groupAltsHit = 0;
      const groupMust = members.some((t) => t.must);
      members.forEach((term) => {
        let base = 0, bestKind = null, bestWord = null, fieldsHit = 0, count = 0, early = 0, left = 1;
        fields.forEach((f) => {
          let fb = 0, fk = null, fw = null;
          annotated[f].forEach((w, idx) => {
            if (w.term !== term.text) return;
            count++;
            if (f === "subject" && idx === 0) early = 1;
            if (KIND_WEIGHT[w.kind] > fb) { fb = KIND_WEIGHT[w.kind]; fk = w.kind; fw = w.word; }
          });
          if (fb) fieldsHit++;
          const v = fb * (FIELD_W[f] != null ? FIELD_W[f] : 0.5);
          left *= 1 - v;
          if (v > base) { base = v; bestKind = fk; bestWord = fw; }
        });
        base = 1 - left; // pooled over fields: subject and preview together count more than either
        hits.push({ term: term.text, norm: term.norm, phrase: !!term.phrase, kind: bestKind, matched: bestWord, group: term.group, count });
        let ts;
        if (count) {
          groupSeen = true;
          groupAltsHit++;
          matchedWords += count;
          const occ = Math.min(1, Math.log2(count) / 3);
          const spread = Math.min(1, (fieldsHit - 1) / 2);
          ts = Math.min(1, 0.9 * base + 0.1 * (0.45 * occ + 0.35 * spread + 0.2 * early));
        } else {
          ts = 0; // handled below, once we know whether any alternative was seen
        }
        groupBest = Math.max(groupBest, ts);
      });
      if (groupAltsHit > 1 && members.length > 1) {
        // Matching multiple alternatives of an OR group earns a bonus without penalizing single matches.
        const extra = (groupAltsHit - 1) / (members.length - 1);
        groupBest = Math.min(1, groupBest + (1 - groupBest) * 0.5 * extra);
      }
      if (groupSeen) seenW += weight;
      const attached = !groupSeen && members.some((t) => inAttach.has(t.norm));
      if (attached) {
        hits.forEach((h) => { if (h.group === members[0].group && inAttach.has(h.norm)) h.attach = true; });
        groupBest = 0.9 * ATTACH_W;
        seenW += weight * 0.5;
      } else if (!groupSeen) {
        // Not visible in sender/subject/preview: it must be in the body (or an attachment).
        groupBest = 0.9 * BODY_W * passW;
        if (isPhraseGroup && (passId === "any" || row.fallback)) missingPhrase++;
        else if (groupMust && (passId === "any" || row.fallback)) missingMust++;
      }
      total += weight * groupBest;
    });
    let score = max ? (total / max) * 100 : 0;
    if (max) score *= COVER_MIN + (1 - COVER_MIN) * (seenW / max);
    score += NEAR_PTS * nearness(annotated, info);
    if (missingPhrase) score *= 0.35;
    if (missingMust) score *= row.fallback ? 0.45 : 0.6;
    if (hasExcluded(row, info)) score *= 0.3;
    // Found only by the plain-word retry: the search's filters were not applied.
    if (row.fallback) score *= 0.6;
    // Density: a match in a short subject/preview says more than one in a long preview.
    const visibleWords = fields.reduce((n, f) => n + annotated[f].length, 0);
    if (visibleWords) score += 3 * Math.min(1, matchedWords / visibleWords) * (score / 100);
    score = Math.max(1, Math.min(100, score));
    // Occurrences: how many words in the sender, subject and preview matched any search term.
    const occ = hits.reduce((n, h) => n + h.count, 0);
    return { score: Math.round(score), sortScore: Math.round(score * 100) / 100, hits, occ };
  }

  // 0-1: how many different terms (or OR groups) sit close together in one field. For each field,
  // the shortest run of words that holds the most distinct terms; tight runs of many terms score high.
  function nearness(annotated, info) {
    const groupOf = new Map(info.terms.map((t) => [t.text, t.group]));
    const G = new Set(info.terms.map((t) => t.group)).size;
    if (G < 2) return 0;
    let best = 0;
    Object.keys(annotated).forEach((f) => {
      const hits = [];
      annotated[f].forEach((w, pos) => { if (w.kind && groupOf.has(w.term)) hits.push({ pos, g: groupOf.get(w.term) }); });
      if (hits.length < 2) return;
      const inWin = new Map();
      let lo = 0;
      for (let hi = 0; hi < hits.length; hi++) {
        inWin.set(hits[hi].g, (inWin.get(hits[hi].g) || 0) + 1);
        // Drop repeats from the left while the window keeps the same terms.
        while (inWin.get(hits[lo].g) > 1) { inWin.set(hits[lo].g, inWin.get(hits[lo].g) - 1); lo++; }
        const d = inWin.size;
        if (d < 2) continue;
        const span = hits[hi].pos - hits[lo].pos + 1;
        const v = ((d - 1) / (G - 1)) * Math.min(1, (3 * d) / span);
        if (v > best) best = v;
      }
    });
    return best;
  }

  // Text the person asked to find inside words (*w65): rows must contain all of it.
  function passesLocal(row, info) {
    if (!info.locals || !info.locals.length) return true;
    const all = norm([row.subject, row.from, row.preview, row.text].join(" "));
    return info.locals.every((l) => all.includes(l.norm));
  }

  // Words the person excluded (-word, -from:name, -subject:word): true if any top-level exclusion
  // matches in the relevant visible field(s) at a word boundary (prefix match, matching Outlook KQL).
  // Exclusions on fields Outlook rows do not expose (to:, cc:, body:, attachment:) are not enforced here.
  function hasExcluded(row, info) {
    if (!info || !info.nots || !info.nots.length) return false;
    const cache = {};
    const wordsOf = (key, text) => {
      if (!cache[key]) cache[key] = tokens(text).filter((t) => t.word).map((t) => t.n);
      return cache[key];
    };
    const matchIn = (words, n) => {
      if (n.words && n.words.length > 1) {
        const seq = n.words;
        for (let i = 0; i + seq.length <= words.length; i++) {
          if (seq.every((pw, j) => words[i + j] === pw)) return true;
        }
        return false;
      }
      return words.some((w) => w === n.norm || w.startsWith(n.norm));
    };
    return info.nots.some((n) => {
      if (n.topLevel === false) return false;
      if (n.field === "from") return matchIn(wordsOf("from", row.from || ""), n);
      if (n.field === "subject") return matchIn(wordsOf("subject", row.subject || ""), n);
      if (n.field) return false; // to, cc, body, attachment, etc. are not reliably visible in Outlook rows
      const visible = [row.from, row.subject, row.preview].filter(Boolean).join(" ") || row.text || "";
      return matchIn(wordsOf("all", visible), n);
    });
  }

  const api = { extractTerms, highlight, highlightNodes, scoreRow, annotate, passesLocal, hasExcluded, KIND_LABEL };
  root.DeepScore = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);

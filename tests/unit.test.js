// Unit tests for the query engine and scorer. Run: node tests/unit.test.js  (Node 18+, no dependencies)
"use strict";
const path = require("path");
const assert = require("assert");
const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));
const D = require(path.join(EXT, "query.js"));
globalThis.DeepSearch = D;
const S = require(path.join(EXT, "score.js"));

let passed = 0, failed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + e.message); }
}

console.log("query syntax");
test("plain words are ANDed with forms", () => {
  assert.strictEqual(D.buildQuery("budget q3", { includeSynonyms: false, stemming: false }).kql, "(budget OR budgets) AND q3");
});
test("+must with optional word", () => {
  const opts = { includeSynonyms: false, stemming: false, wordForms: false };
  assert.strictEqual(D.buildQuery("+budget report", opts).kql, "budget AND report");
  assert.strictEqual(D.buildQuery("+budget report", Object.assign({ relaxOn: true }, opts)).kql, "budget AND (report OR budget)");
  const passes = D.buildPasses("+budget report", opts);
  assert.deepStrictEqual(passes.map((p) => p.id), ["quoted", "exact", "typos", "any"]);
  assert.strictEqual(passes[0].kql, '"budget" AND "report"');
  assert.strictEqual(passes[1].kql, "budget AND report");
  assert.ok(passes[passes.length - 1].kql.includes(" OR "), passes[passes.length - 1].kql);
});
test("OR groups and parentheses", () => {
  const k = D.buildQuery("(contract OR agreement) signed", { includeSynonyms: false, stemming: false, wordForms: false }).kql;
  assert.strictEqual(k, "(contract OR agreement) AND signed");
});
test("top-level -exclusion applies to the whole query", () => {
  const k = D.buildQuery("invoice OR receipt -draft", { includeSynonyms: false, stemming: false, wordForms: false }).kql;
  assert.ok(/^\(invoice OR receipt\) AND NOT draft$/.test(k), k);
});
test("curly quotes and invisible characters are cleaned", () => {
  const k = D.buildQuery("“annual review”​", {}).kql;
  assert.strictEqual(k, '"annual review"');
});
test("codes are also searched as pieces", () => {
  assert.strictEqual(D.buildQuery("INV-2024-0457").kql, '("INV-2024-0457" OR (INV AND 2024 AND 0457))');
});
test("*text is a results-page filter, not sent to Outlook", () => {
  const q = D.buildQuery("*w65 order", { includeSynonyms: false, stemming: false, wordForms: false });
  assert.strictEqual(q.kql, "order");
  assert.deepStrictEqual(q.local, ["w65"]);
});
test("email addresses get no variants", () => {
  assert.strictEqual(D.buildQuery("bob@acme.com q3").kql, "bob@acme.com AND q3");
});
test("short numbers get a prefix form", () => {
  assert.ok(D.buildQuery("4521").kql.includes("4521*"));
});
test("date comparisons pass through", () => {
  assert.ok(D.buildQuery("budget received>=2026-01-01").kql.endsWith("received>=2026-01-01"));
});

console.log("advanced form");
test("people: either, both, not, wildcard multi-word, quoted exact", () => {
  assert.strictEqual(D.formToQuery({ from: "alice, bob" }), "(from:alice OR from:bob)");
  assert.strictEqual(D.formToQuery({ to: "alice" }), "(to:alice OR cc:alice OR bcc:alice)");
  assert.strictEqual(D.formToQuery({ to: "alice AND bob" }), "((to:alice OR cc:alice OR bcc:alice) AND (to:bob OR cc:bob OR bcc:bob))");
  assert.strictEqual(D.formToQuery({ to: "-noreply" }), "-to:noreply -cc:noreply -bcc:noreply");
  assert.strictEqual(D.formToQuery({ from: "alex example" }), "(from:*alex* AND from:*example*)");
  assert.strictEqual(D.formToQuery({ to: "alex example" }), "((to:*alex* AND to:*example*) OR (cc:*alex* AND cc:*example*) OR (bcc:*alex* AND bcc:*example*))");
  assert.strictEqual(D.formToQuery({ from: '"Marie Tremblay" -newsletter' }), 'from:"Marie Tremblay" -from:newsletter');
});
test("form filters can be left out of the query (the results page applies them)", () => {
  const f = { must: "budget", attachments: true, unread: true, flagged: true, important: true };
  assert.strictEqual(D.formToQuery(f, { flags: false }), "+budget");
  assert.strictEqual(D.formToQuery(f), "+budget hasattachments:yes isread:no isflagged:yes importance:high");
  assert.strictEqual(D.formToQuery(f, { flags: true }), D.formToQuery(f));
  assert.strictEqual(D.DEFAULTS.serverFilters, false);
});
test("cc, category, attachment name, importance", () => {
  assert.strictEqual(D.formToQuery({ must: "budget", cc: "alice", category: "Finance", attachName: "report.xlsx", important: true }),
    "+budget cc:alice category:Finance attachment:report.xlsx importance:high");
});

console.log("passes");
test("passes go strict to loose and skip duplicates", () => {
  assert.deepStrictEqual(D.buildPasses("budget q3").map((p) => p.id), ["quoted", "exact", "forms", "typos", "any"]);
  assert.strictEqual(D.buildPasses("budget q3")[0].kql, '"budget" AND "q3"');
  assert.strictEqual(D.buildPasses("budget q3")[1].kql, "budget AND q3");
  assert.deepStrictEqual(D.buildPasses("budget q3", {}, { fuzzy: false }).map((p) => p.id), ["quoted", "exact"]);
  assert.deepStrictEqual(D.buildPasses("invoice").map((p) => p.id), ["quoted", "exact", "forms", "typos"]);
  assert.deepStrictEqual(
    D.buildPasses('+"bradipho"').map((p) => [p.id, p.kql]),
    [["quoted", '"bradipho"'], ["unquoted", "bradipho"]]
  );
  // A bare must-have word is searched quoted, then unquoted
  assert.deepStrictEqual(D.buildPasses("+bradipho").slice(0, 2).map((p) => [p.id, p.kql]), [["quoted", '"bradipho"'], ["exact", "bradipho"]]);
  // Nothing to quote: one pass, labelled exact
  assert.deepStrictEqual(D.buildPasses("report*").map((p) => p.id), ["exact"]);
  // Multi-word exact phrases stay quoted without an unquoted pass
  assert.deepStrictEqual(
    D.buildPasses('+"annual review"').map((p) => [p.id, p.kql]),
    [["quoted", '"annual review"']]
  );
});
const slices = (q, settings, o) => D.buildPasses(q, settings || {}, o).filter((p) => p.id === "slice");
test("split by date: yearly by default, newest first, goes back the full number of years", () => {
  const now = new Date(2026, 11, 12).getTime();
  const sl = slices("budget", {}, { history: 3, now });
  assert.deepStrictEqual(sl.map((p) => p.label), ["Year 2026", "Year 2025", "Year 2024", "Year 2023"]);
  assert.ok(sl[0].kql.endsWith("received>=2026-01-01 AND received<2027-01-01"), sl[0].kql);
  assert.ok(sl[3].kql.endsWith("received>=2023-12-12 AND received<2024-01-01"), sl[3].kql); // clipped at exactly 3 years back
});
test("split by date: 1 year in early January still reaches back into last year", () => {
  const sl = slices("budget", {}, { history: 1, now: new Date(2027, 0, 5).getTime() });
  assert.deepStrictEqual(sl.map((p) => p.label), ["Year 2027", "Year 2026"]);
  assert.ok(sl[1].kql.endsWith("received>=2026-01-05 AND received<2027-01-01"), sl[1].kql);
});
test("split by date: quarters and months", () => {
  const now = new Date(2026, 4, 20).getTime();
  const q = slices("budget", { sliceBy: "quarter" }, { history: 1, now });
  assert.deepStrictEqual(q.map((p) => p.label), ["Q2 2026", "Q1 2026", "Q4 2025", "Q3 2025", "Q2 2025"]);
  assert.ok(q[0].kql.endsWith("received>=2026-04-01 AND received<2026-07-01"), q[0].kql);
  assert.ok(q[4].kql.endsWith("received>=2025-05-20 AND received<2025-07-01"), q[4].kql);
  const m = slices("budget", { sliceBy: "month" }, { history: 1, now });
  assert.strictEqual(m.length, 13);
  assert.deepStrictEqual([m[0].label, m[1].label, m[12].label], ["May 2026", "Apr 2026", "May 2025"]);
  assert.ok(m[0].kql.endsWith("received>=2026-05-01 AND received<2026-06-01"), m[0].kql);
  assert.strictEqual(slices("budget", { sliceBy: "bogus" }, { history: 1, now }).length, 2); // unknown value = yearly
});
test("no older-mail passes when the query already has a date", () => {
  assert.strictEqual(slices("budget received:\"last week\"", {}, { history: 3 }).length, 0);
  assert.strictEqual(slices("budget received>=2020-05-01 received<=2020-06-01", {}, { history: 3 }).length, 0);
});
test("older mail with custom date range slices within those bounds, newest first", () => {
  const sl = slices("budget received>=2015-01-01 received<=2020-12-31", {}, { history: 3 });
  assert.strictEqual(sl.length, 6);
  assert.ok(sl[0].kql.endsWith("received>=2020-01-01 AND received<2021-01-01"), sl[0].kql);
  assert.ok(sl[5].kql.endsWith("received>=2015-01-01 AND received<2016-01-01"), sl[5].kql);
  assert.ok(!/2021-01-02|2026-/.test(sl[0].kql), sl[0].kql);
  assert.strictEqual(slices("budget received>=2015-01-01 received<=2020-12-31", { sliceBy: "quarter" }, { history: 3 }).length, 24);

  const now = new Date(2026, 11, 12).getTime();
  const open = slices("budget received>=2025-06-01", {}, { history: 3, now });
  assert.strictEqual(open.length, 2);
  assert.ok(open[0].kql.endsWith("received>=2026-01-01 AND received<2026-12-13"), open[0].kql);
  assert.ok(open[1].kql.endsWith("received>=2025-06-01 AND received<2026-01-01"), open[1].kql);
});
test("custom range: number of slices is capped, bounds in complex queries are not sliced", () => {
  assert.strictEqual(slices("budget received>=0001-01-01", { sliceBy: "month" }, { history: 3, now: new Date(2026, 11, 12).getTime() }).length, 121);
  assert.strictEqual(slices("(budget OR forecast) received>=2015-01-01", {}, { history: 3 }).length, 0);
  assert.strictEqual(slices("from:bob OR received>=2015-01-01", {}, { history: 3 }).length, 0);
  assert.strictEqual(slices("budget NOT received<2016-01-01 received>=2010-01-01", {}, { history: 3 }).length, 0);
  assert.strictEqual(slices("budget -received<2016-01-01 received>=2010-01-01", {}, { history: 3 }).length, 0);
  const ok = slices("budget NOT draft received>=2015-01-01 received<=2020-12-31", {}, { history: 3, fuzzy: false });
  assert.strictEqual(ok.length, 6);
  assert.ok(/NOT "draft"/.test(ok[0].kql) && !/received.*received.*received/.test(ok[0].kql), ok[0].kql);
});
test("Outlook's own corrected search is recognised (English and French)", () => {
  assert.strictEqual(D.outlookCorrection("Affichage des résultats pour learn to track. Nous n\u2019avons trouvé aucun résultat pour learn2trakc."), "learn to track");
  assert.strictEqual(D.outlookCorrection("Showing results for learn to track\nWe didn't find any results for learn2trakc"), "learn to track");
  assert.strictEqual(D.outlookCorrection("Results\nTous les résultats\nbudget"), "");
});
test("weight <-> weigth: both directions are searched", () => {
  assert.ok(D.suggest("weigth", 3).includes("weight"));
  assert.ok(D.buildPasses("weigth").find((p) => p.id === "typos").kql.includes("weight"));
  assert.ok(D.buildPasses("weight").find((p) => p.id === "typos").kql.includes("weigth"));
  assert.ok(D.buildPasses("length").find((p) => p.id === "typos").kql.includes("lenght"));
});
test("minimum search length counts typed words, not operators", () => {
  ["budget", "+budget", "from:bob", "日本", "invoice received>=2020-01-01", '"ab cde"'].forEach((q) => assert.ok(D.hasMinChars(q), q));
  ["", "ab", "+HR", "from:x", "+a +b -c", "x OR y", "received>=2020-01-01"].forEach((q) => assert.ok(!D.hasMinChars(q), q));
});
test("plain-word fallback only for queries with syntax", () => {
  assert.strictEqual(D.buildPasses("budget q3")[0].fallback, undefined);
  assert.strictEqual(D.buildPasses("+budget from:marie -draft")[0].fallback, "budget marie");
  assert.strictEqual(D.plainQuery("bradipho from:laurent AND (to:francois OR cc:francois OR bcc:francois)"), "bradipho laurent francois");
});

console.log("typos and did-you-mean");
const pairs = { recieve: "receive", bugdet: "budget", adress: "address", seperate: "separate", definately: "definitely",
  comittee: "committee", calender: "calendar", meetign: "meeting", buget: "budget", tommorow: "tomorrow",
  acommodate: "accommodate", reunoin: "réunion" };
for (const [typo, fix] of Object.entries(pairs)) test("suggest " + typo + " -> " + fix, () => assert.ok(D.suggest(typo).includes(fix), D.suggest(typo).join(",")));
test("known words and short words are not corrected", () => {
  assert.deepStrictEqual(D.suggest("budget"), []);
  assert.deepStrictEqual(D.suggest("acme"), []);
  assert.deepStrictEqual(D.suggest("vizeau"), []);
});
test("swapped letters count as one typo", () => assert.strictEqual(D.lev("reveiw", "review", 1), 1));
test("plural and singular, English and French", () => {
  assert.ok(D.wordForms("policies").includes("policy"));
  assert.ok(D.wordForms("journal").includes("journaux"));
  assert.ok(D.wordForms("children").includes("child"));
  assert.ok(!D.wordForms("analysis").includes("analysi"));
});

console.log("dates as Outlook shows them");
const now = new Date(2026, 11, 12, 10, 0).getTime(); // Saturday
const d = (t, loc) => { const v = D.parseOutlookDate(t, now, loc || "en-US"); return v ? new Date(v) : null; };
test("time only = today", () => assert.strictEqual(d("10:42 AM").getDate(), 12));
test("weekday = most recent", () => assert.strictEqual(d("Tue").getDate(), 8));
test("US numeric", () => assert.strictEqual(d("11/12/2025").getMonth(), 10));
test("non-US numeric", () => assert.strictEqual(d("05/11", "fr-CA").getMonth(), 10));
test("month names, English and French", () => {
  assert.strictEqual(d("December 3, 2025").getFullYear(), 2025);
  assert.strictEqual(d("3 déc.").getMonth(), 11);
  assert.strictEqual(d("1er janv. 2026").getMonth(), 0);
});
test("future day-month means last year", () => assert.strictEqual(d("Dec 20").getFullYear(), 2025));
test("tooltip with weekday and time", () => assert.strictEqual(d("Fri 12/5/2025 3:14 PM").getHours(), 15));
test("not dates", () => { assert.strictEqual(d("Room 12"), null); assert.strictEqual(d("Budget 2026"), null); });

console.log("refine matcher");
test("fuzzy, contains, exclude", () => {
  const m = D.makeMatcher("budjet -draft", "fuzzy");
  assert.ok(m.test("Q3 budget forecast"));
  assert.ok(!m.test("budget draft v2"));
  assert.ok(D.makeMatcher("w65", "fuzzy").test("part ABCW65XYZ"));
});
test("regex, and invalid regex reports an error", () => {
  assert.ok(D.makeMatcher("#\\d{4}", "regex").test("Invoice #4521"));
  assert.ok(D.makeMatcher("([", "regex").error);
});

console.log("scoring");
test("OR alternatives count as one requirement, with a bonus when multiple match", () => {
  const info = S.extractTerms("+budget (q3 OR q4)");
  const a = S.scoreRow({ from: "x", subject: "Q3 budget", preview: "" }, info).score;
  const b = S.scoreRow({ from: "x", subject: "Q4 budget", preview: "" }, info).score;
  assert.strictEqual(a, b);
  assert.ok(a >= 90 && a < 100, "both terms in subject, one occurrence: " + a);
  const infoOr = S.extractTerms("q3 OR q4");
  const one = S.scoreRow({ from: "x", subject: "notes", preview: "q3 update" }, infoOr).sortScore;
  const both = S.scoreRow({ from: "x", subject: "notes", preview: "q3 and q4 update" }, infoOr).sortScore;
  assert.ok(both > one, "matching both OR alternatives (" + both + ") should beat one (" + one + ")");
});
test("exact phrases are heavily weighted when present and clearly penalized when absent", () => {
  const info = S.extractTerms('+"annual review" budget');
  const withPhrase = S.scoreRow({ from: "x", subject: "annual review notes", preview: "" }, info, "exact").score;
  const withoutPhrase = S.scoreRow({ from: "x", subject: "budget notes", preview: "" }, info, "exact").score;
  const absentAny = S.scoreRow({ from: "x", subject: "budget notes", preview: "" }, info, "any").score;
  assert.ok(withPhrase > withoutPhrase + 20, "present phrase (" + withPhrase + ") should heavily beat absent (" + withoutPhrase + ")");
  assert.ok(absentAny < withoutPhrase, "absent phrase in any pass (" + absentAny + ") should drop even further");
  assert.strictEqual(S.scoreRow({ from: "x", subject: "budget notes", preview: "" }, info, "exact").hits[0].phrase, true);
});
test("score ranks exact over stem, subject over preview, and more occurrences higher", () => {
  const info = S.extractTerms("budget");
  const sc = (r, pass) => S.scoreRow(Object.assign({ from: "x", subject: "", preview: "" }, r), info, pass || "exact").sortScore;
  assert.ok(sc({ subject: "budget" }) > sc({ subject: "budgeting" }));
  assert.ok(sc({ subject: "budget" }) > sc({ preview: "the budget" }));
  assert.ok(sc({ preview: "the budget and the budget again" }) > sc({ preview: "the budget" }));
  assert.ok(sc({ subject: "budget", preview: "budget" }) > sc({ subject: "budget" }));
  assert.ok(sc({ subject: "hello" }, "exact") > sc({ subject: "hello" }, "typos"), "body-only credit follows the pass");
});
test("did-you-mean spelling scores near exact", () => {
  const info = S.extractTerms("bugdet", {}, [{ word: "bugdet", fix: "budget" }]);
  assert.ok(S.scoreRow({ from: "x", subject: "budget", preview: "" }, info).score >= 80);
  assert.ok(S.scoreRow({ from: "x", subject: "budget", preview: "" }, info).score < S.scoreRow({ from: "x", subject: "budget", preview: "" }, S.extractTerms("budget")).score);
});
test("codes written with spaces still match", () => {
  const info = S.extractTerms("INV-2024-0457");
  assert.ok(S.highlight("Invoice INV 2024 0457", info).includes("<b>INV</b> <b>2024</b> <b>0457</b>"));
});
test("highlight escapes HTML", () => {
  const out = S.highlight('<img src=x onerror=alert(1)> budget', S.extractTerms("budget"));
  assert.ok(!out.includes("<img"), out);
});
test("plain-word fallback rows are capped lower", () => {
  const info = S.extractTerms("budget");
  const r = { from: "x", subject: "budget", preview: "" };
  assert.ok(S.scoreRow(Object.assign({ fallback: true }, r), info, "exact").score < S.scoreRow(r, info, "exact").score);
});
test("occurrence counts", () => {
  assert.strictEqual(S.scoreRow({ from: "M", subject: "Q3 budget and budgets", preview: "budget for q3" }, S.extractTerms("budget q3")).occ, 5);
});
test("French elisions and apostrophes do not block exact or phrase matches", () => {
  const info = S.extractTerms('+"imagerie360" from:rejean');
  const res = S.scoreRow({ from: "Réjean Lebel", subject: "Discussion", preview: "faire la promotion d'Imagerie360 en disant" }, info, "quoted");
  assert.strictEqual(res.hits[0].kind, "exact");
  assert.ok(res.score > 50, "expected strong score when exact phrase matches after d', got " + res.score);
  assert.ok(S.highlight("promotion d'Imagerie360", info).includes("<b>Imagerie360</b>"));
});
test("to: and cc: filters are not scored as missing content words, while from: is scored", () => {
  const withTo = S.extractTerms('+"bradipho" from:laurent to:francois cc:paolo');
  assert.deepStrictEqual(withTo.terms.map((t) => t.norm), ["bradipho", "laurent"]);
  const scWithTo = S.scoreRow({ from: "Laurent Petit", subject: "BraDiPho v3", preview: "" }, withTo, "exact").score;
  const scWithoutTo = S.scoreRow({ from: "Laurent Petit", subject: "BraDiPho v3", preview: "" }, S.extractTerms('+"bradipho" from:laurent'), "exact").score;
  assert.strictEqual(scWithTo, scWithoutTo);
});
test("typo hits record the matched word", () => {
  const res = S.scoreRow({ from: "M", subject: "Re: viseau", preview: "" }, S.extractTerms("Vizeau"), "typos");
  assert.strictEqual(res.hits[0].kind, "fuzzy");
  assert.strictEqual(res.hits[0].matched, "viseau");
});

console.log("folders, search ID, and safety guards");
test("folder classification covers EN/FR standard and user-created folders", () => {
  assert.strictEqual(D.classifyFolder("Inbox"), "inbox");
  assert.strictEqual(D.classifyFolder("Boîte de réception"), "inbox");
  assert.strictEqual(D.classifyFolder("Deleted Items"), "deleted_archived");
  assert.strictEqual(D.classifyFolder("Archive"), "deleted_archived");
  assert.strictEqual(D.classifyFolder("Éléments supprimés"), "deleted_archived");
  assert.strictEqual(D.classifyFolder("Sent Items"), "system");
  assert.strictEqual(D.classifyFolder("Project Phoenix"), "user");
  assert.ok(D.matchesFolderScope({ folder: "Inbox" }, "inbox"));
  assert.ok(!D.matchesFolderScope({ folder: "Archive" }, "inbox"));
  assert.ok(D.matchesFolderScope({ folder: "Archive" }, "deleted_archived"));
  assert.ok(D.matchesFolderScope({ folder: "Project Phoenix" }, "user"));
  assert.ok(!D.matchesFolderScope({ folder: "Inbox" }, "user"));
  assert.ok(!D.matchesFolderScope({ folder: "Sent Items" }, "user"));
});
test("deterministic searchId deduplicates identical forms and separates options", () => {
  const a = D.searchId({ raw: "Budget  Report", history: false, folder: "all", mailbox: "m" });
  const b = D.searchId({ raw: "budget report", history: false, folder: "all", mailbox: "m" });
  const c = D.searchId({ raw: "budget report", history: true, folder: "all", mailbox: "m" });
  const d = D.searchId({ raw: "budget report", history: false, folder: "inbox", mailbox: "m" });
  assert.strictEqual(a, b);
  assert.notStrictEqual(a, c);
  assert.notStrictEqual(a, d);
});
test("inverted custom date range swaps automatically", () => {
  assert.strictEqual(
    D.formToQuery({ must: "budget", date: "custom", after: "2026-06-01", before: "2026-01-01" }),
    "+budget received>=2026-01-01 received<=2026-06-01"
  );
});
test("regex matcher blocks catastrophic nested quantifiers and excessive length", () => {
  assert.ok(D.makeMatcher("(a+)+$", "regex").error);
  assert.ok(D.makeMatcher("a".repeat(205), "regex").error);
});
test("host sanitizers allowlist Outlook/M365 and reject non-SharePoint or malformed hosts", () => {
  assert.strictEqual(D.sanitizeOutlookHost("outlook.cloud.microsoft"), "outlook.cloud.microsoft");
  assert.strictEqual(D.sanitizeOutlookHost("evil.com"), "outlook.office.com");
  assert.strictEqual(D.sanitizeOutlookHost("outlook.office.com@evil.com"), "outlook.office.com");
  assert.strictEqual(D.sanitizeM365Host("www.office.com"), "www.office.com");
  assert.strictEqual(D.sanitizeM365Host("evil.com"), "m365.cloud.microsoft");
  assert.strictEqual(D.sanitizeSharepointHost("https://contoso-my.sharepoint.com/personal"), "contoso-my.sharepoint.com");
  assert.strictEqual(D.sanitizeSharepointHost("agency.sharepoint-mil.us"), "agency.sharepoint-mil.us");
  assert.strictEqual(D.sanitizeSharepointHost("evil.com"), "");
  assert.strictEqual(D.sanitizeSharepointHost("contoso.sharepoint.com@evil.com"), "");
  assert.strictEqual(D.sanitizeSharepointHost("contoso.sharepoint.com?x=1"), "");
});

console.log("\nrow text lines");
test("avatar initials before the sender are dropped", () => {
  assert.deepStrictEqual(D.cleanRowLines(["MT", "Marie Tremblay", "[lab] Team meeting today", "preview"]), ["Marie Tremblay", "[lab] Team meeting today", "preview"]);
  assert.deepStrictEqual(D.cleanRowLines(["BS", "Bhansali, Shekhar", "Re: budget", "x"])[0], "Bhansali, Shekhar");
  assert.deepStrictEqual(D.cleanRowLines(["GL", "Graham Little", "Hello", "x"])[0], "Graham Little");
  assert.deepStrictEqual(D.cleanRowLines(["SB", "Smith, Alex B", "Meeting", "x"])[0], "Smith, Alex B");
  assert.deepStrictEqual(D.cleanRowLines(["XY", "Odd Name", "Meeting", "x"], "XY")[0], "Odd Name");
});
test("tags like Externe / Non lu / Réduit are dropped", () => {
  assert.deepStrictEqual(D.cleanRowLines(["Non lu", "Externe", "Rominger, Sofia", "Subject", "preview"]), ["Rominger, Sofia", "Subject", "preview"]);
  assert.deepStrictEqual(D.cleanRowLines(["UD", "Externe", "Unit Dev", "Subject", "p"]), ["Unit Dev", "Subject", "p"]);
});
test("a real all-caps sender or subject is kept", () => {
  assert.deepStrictEqual(D.cleanRowLines(["IBM", "Your invoice", "preview text"]), ["IBM", "Your invoice", "preview text"]);
  assert.deepStrictEqual(D.cleanRowLines(["ISMRM/ISMRT", "Abstract submitted", "p"]), ["ISMRM/ISMRT", "Abstract submitted", "p"]);
  assert.deepStrictEqual(D.cleanRowLines(["Marie", "Externe offer", "p"]), ["Marie", "Externe offer", "p"]);
});

console.log("\naudit regressions");
test("suggest does not truncate compound/technical terms by 2+ letters", () => {
  assert.ok(!D.suggest("bundleseg", 3).includes("bundles"), D.suggest("bundleseg", 3).join(","));
  const typosPass = D.buildPasses("+bundleseg from:etienne to:simon").find((p) => p.id === "typos");
  assert.ok(typosPass && !/\bbundles\b/.test(typosPass.kql), typosPass && typosPass.kql);
});
test("plain-word fallback missing a +must term ranks below a structured match", () => {
  const info = S.extractTerms('+bundleseg from:etienne to:simon received:"this year"');
  const fb = S.scoreRow({
    from: "St-Onge, Etienne",
    subject: "Arriver Simon Allam au labo",
    preview: "Envoyé à St-Onge, Etienne <etienne@uqo.ca> Objet : Re: Arriver Simon Allam au labo",
    fallback: true
  }, info, "quoted").score;
  const real = S.scoreRow({
    from: "St-Onge, Etienne",
    subject: "Abstract IST",
    preview: "we use a shared weighting profile across all bundleseg evaluation"
  }, info, "exact").score;
  assert.ok(fb < real, "fallback (" + fb + ") must rank below real match (" + real + ")");
  assert.ok(fb <= 25, "fallback missing +must should be heavily penalized: " + fb);
});
test("formToQuery Words field emits unmarked terms and combines with Must have", () => {
  assert.strictEqual(D.formToQuery({ words: "budget contract" }), "budget contract");
  assert.strictEqual(D.formToQuery({ words: "budget, contract" }), "budget contract");
  assert.strictEqual(D.formToQuery({ words: "budget OR forecast" }), "(budget OR forecast)");
  assert.strictEqual(D.formToQuery({ words: "q3 contract", must: "budget" }), "q3 contract +budget");
  const passes = D.buildPasses(D.formToQuery({ words: "q3 contract", must: "budget" }), { includeSynonyms: false, stemming: false, wordForms: false, typos: 0 });
  assert.strictEqual(passes[0].kql, '"q3" AND "contract" AND "budget"');
  assert.strictEqual(passes[passes.length - 1].id, "any");
  assert.strictEqual(passes[passes.length - 1].kql, "budget AND (q3 OR contract OR budget)");
});
test("formToQuery supports AND/OR and commas in Must have and Exact phrase", () => {
  assert.strictEqual(D.formToQuery({ must: "budget, contract" }), "+budget +contract");
  assert.strictEqual(D.formToQuery({ must: "budget OR forecast" }), "(budget OR forecast)");
  assert.strictEqual(D.formToQuery({ must: "budget OR forecast, contract" }), "(budget OR forecast) AND +contract");
  assert.strictEqual(D.formToQuery({ phrase: "tractography, connectome" }), '+"tractography" +"connectome"');
  assert.strictEqual(D.formToQuery({ phrase: "annual review; q3 budget" }), '+"annual review" +"q3 budget"');
  assert.strictEqual(D.formToQuery({ phrase: '"annual review" AND "q3 budget"' }), '+"annual review" +"q3 budget"');
  assert.strictEqual(D.formToQuery({ phrase: "connectome OR tractography" }), '("connectome" OR "tractography")');
  assert.strictEqual(D.formToQuery({ phrase: "connectome OR tractography", from: "sami, guillaume" }), '("connectome" OR "tractography") AND (from:sami OR from:guillaume)');
  assert.strictEqual(D.formToQuery({ phrase: "annual review" }), '+"annual review"');
});
test("formToQuery preserves quoted phrases and strips redundant +/- in Must, Any, Exclude", () => {
  assert.strictEqual(D.formToQuery({ must: '"annual review"' }), '+"annual review"');
  assert.strictEqual(D.formToQuery({ must: "+budget", where: "subject" }), "+subject:budget");
  assert.strictEqual(D.formToQuery({ any: '"q3 budget" "q4 budget"' }), '("q3 budget" OR "q4 budget")');
  assert.strictEqual(D.formToQuery({ exclude: '"out of office" -draft' }), '-"out of office" -draft');
});
test("hasExcluded is field-aware, uses word-prefix matching, and ignores scoped negations", () => {
  const info = S.extractTerms("+recobundle AND (to:francois OR to:maxime) -elef");
  assert.strictEqual(S.hasExcluded({ subject: "Recobundle", from: "Maxime", preview: "Eleftherios wrote..." }, info), true);
  assert.strictEqual(S.hasExcluded({ subject: "Recobundle", from: "Maxime", preview: "Updated results" }, info), false);
  // Word-prefix only: -art must not match "Martin", "Quarterly", or "Department"
  const infoSub = S.extractTerms("budget -art");
  assert.strictEqual(S.hasExcluded({ subject: "Quarterly budget", from: "Martin", preview: "Department part 1" }, infoSub), false);
  assert.strictEqual(S.hasExcluded({ subject: "Art budget", from: "Martin", preview: "Article review" }, infoSub), true);
  // Field-scoped exclusions: -from: only checks From; -subject: only checks Subject; -to: is not hard-filtered
  const infoFrom = S.extractTerms("budget -from:alex");
  assert.strictEqual(S.hasExcluded({ subject: "Budget for Alex", from: "Marie", preview: "Hi Alex" }, infoFrom), false);
  assert.strictEqual(S.hasExcluded({ subject: "Budget", from: "Alex Smith", preview: "See attached" }, infoFrom), true);
  const infoSubj = S.extractTerms("budget -subject:draft");
  assert.strictEqual(S.hasExcluded({ subject: "Final Budget", from: "Marie", preview: "Replaces earlier draft" }, infoSubj), false);
  assert.strictEqual(S.hasExcluded({ subject: "Draft Budget", from: "Marie", preview: "Final" }, infoSubj), true);
  const infoTo = S.extractTerms("budget -to:alex");
  assert.strictEqual(S.hasExcluded({ subject: "Budget", from: "Alex Smith", preview: "From Alex" }, infoTo), false);
  // Phrase exclusion
  const infoPh = S.extractTerms('budget -"out of office"');
  assert.strictEqual(S.hasExcluded({ subject: "Out of Office: Budget", from: "Marie", preview: "" }, infoPh), true);
  assert.strictEqual(S.hasExcluded({ subject: "Office budget", from: "Marie", preview: "Out soon" }, infoPh), false);
  // Scoped OR / compound NOT must not hard-exclude globally
  const infoOr = S.extractTerms("(budget -draft) OR forecast");
  assert.strictEqual(S.hasExcluded({ subject: "Forecast draft", from: "Marie", preview: "" }, infoOr), false);
  const infoCompound = S.extractTerms("budget NOT (draft internal)");
  assert.strictEqual(S.hasExcluded({ subject: "Budget draft", from: "Marie", preview: "" }, infoCompound), false);
});
test("part-of-word highlight uses k-part class", () => {
  const info = S.extractTerms("+recobundle");
  const html = S.highlight("BoctiAging_recobundle_output", info);
  assert.ok(html.includes('<mark class="k-part"'), html);
});
test("review regressions: quoted commas, minus-paren, multi-word negated people, +relax, apostrophes, NOT-OR, folder exclusion", () => {
  // #2: commas/AND inside quotes are preserved
  assert.strictEqual(D.formToQuery({ phrase: '"Smith, John"' }), '+"Smith, John"');
  assert.strictEqual(D.formToQuery({ must: '"annual review, 2024"' }), '+"annual review, 2024"');
  // #8 & #10: -(...) and multi-word negated people become NOT (...)
  assert.strictEqual(D.buildQuery("budget -(draft OR newsletter)", { includeSynonyms: false, stemming: false, wordForms: false }).kql,
    "budget AND NOT (draft OR newsletter)");
  assert.strictEqual(D.formToQuery({ from: "-alex example" }), "NOT (from:*alex* AND from:*example*)");
  assert.strictEqual(D.formToQuery({ to: "-alex example" }),
    "NOT (to:*alex* AND to:*example*) NOT (cc:*alex* AND cc:*example*) NOT (bcc:*alex* AND bcc:*example*)");
  // #7: +must with optional word still relaxes even when fuzzy=false
  const noFuzzy = D.buildPasses("+budget q3", {}, { fuzzy: false });
  assert.strictEqual(noFuzzy[noFuzzy.length - 1].id, "any");
  assert.strictEqual(noFuzzy[noFuzzy.length - 1].kql, "budget AND (q3 OR budget)");
  // #3: words containing apostrophes match exact
  const apo = S.scoreRow({ from: "O'Brien", subject: "Réunion aujourd'hui avec l'équipe", preview: "" },
    S.extractTerms("aujourd'hui O'Brien l'équipe"), "exact");
  assert.ok(apo.hits.every((h) => h.kind === "exact"), JSON.stringify(apo.hits));
  assert.ok(apo.score >= 85, "expected high score for apostrophe words, got " + apo.score);
  // #4: NOT (draft OR newsletter) excludes both alternatives
  const notOr = S.extractTerms("budget NOT (draft OR newsletter)");
  assert.strictEqual(S.hasExcluded({ from: "x", subject: "draft budget", preview: "" }, notOr), true);
  assert.strictEqual(S.hasExcluded({ from: "x", subject: "newsletter update", preview: "" }, notOr), true);
  assert.strictEqual(S.hasExcluded({ from: "x", subject: "final budget", preview: "" }, notOr), false);
  // #9: folder names / dates in row.text do not trigger exclusions
  const notSent = S.extractTerms("budget -sent -mon");
  assert.strictEqual(S.hasExcluded({ from: "Alice", subject: "Budget Q3", preview: "Final numbers", text: "Alice\nSent Items\nMon 12/14\nBudget Q3" }, notSent), false);
});
test("EN/FR audit regressions: accented synonyms, apostrophe exclusions, French plurals & dates, words+must OR", () => {
  // Accented French synonyms score and expand cleanly (both accented and unaccented)
  const synScore = S.scoreRow({ from: "x", subject: "Team meeting", preview: "" }, S.extractTerms("réunion"), "forms");
  assert.strictEqual(synScore.hits[0].kind, "form");
  assert.ok(synScore.score >= 70, "expected synonym score for réunion -> meeting, got " + synScore.score);
  assert.ok(D.buildQuery("reunion").kql.includes("meeting"), "unaccented reunion should expand to meeting");
  // Apostrophe exclusions in hasExcluded
  assert.strictEqual(S.hasExcluded({ from: "O'Brien", subject: "Réunion aujourd'hui", preview: "" }, S.extractTerms("réunion -aujourd'hui")), true);
  assert.strictEqual(S.hasExcluded({ from: "O'Brien", subject: "Budget", preview: "" }, S.extractTerms("budget -from:O'Brien")), true);
  // French -é / -ée plurals
  assert.ok(D.wordForms("comité").includes("comités"));
  assert.ok(D.wordForms("année").includes("années"));
  assert.ok(D.wordForms("résumé").includes("résumés"));
  // French dates: Reçu le, à 14:05, 14 h 05, juill.
  const now = new Date(2026, 11, 14, 15, 0).getTime();
  assert.strictEqual(new Date(D.parseOutlookDate("Reçu le 14 déc. 2026 à 14:05", now, "fr-CA")).getHours(), 14);
  assert.strictEqual(new Date(D.parseOutlookDate("14 h 05", now, "fr-CA")).getMinutes(), 5);
  assert.strictEqual(new Date(D.parseOutlookDate("1er juill. 2026", now, "fr-CA")).getMonth(), 6);
  // Words + Must OR keeps all Words optional in relaxed pass
  const q = D.formToQuery({ words: "q3 q4", must: "budget OR forecast" });
  assert.strictEqual(q, "q3 q4 +(budget OR forecast)");
  const anyPass = D.buildPasses(q, { includeSynonyms: false, stemming: false, wordForms: false, typos: 0 }).find((p) => p.id === "any");
  assert.ok(anyPass && anyPass.kql.includes("q3 OR q4"), anyPass && anyPass.kql);
});

console.log("screencast review fixes");
test("a typo that spells another everyday word is neither searched nor scored as a typo", () => {
  const kql = D.buildQuery("simon", { typosOn: true, includeSynonyms: false, stemming: false }).kql;
  assert.ok(!/\bsinon\b/.test(kql), kql);
  assert.ok(/\bsimmon\b/.test(kql), kql); // non-word slips are still tried
  assert.ok(!/\bcontact\b/.test(D.buildQuery("contract", { typosOn: true, includeSynonyms: false, stemming: false }).kql));
  assert.strictEqual(D.differentWords("Sinon", "simon"), true);
  assert.strictEqual(D.differentWords("résumé", "resume"), false); // accents only: same word
  assert.strictEqual(D.differentWords("githib", "github"), false);
  const info = S.extractTerms('simon etienne +"bundleseg"', {});
  const typoOnly = S.scoreRow({ from: "St-Onge, Etienne", subject: "BundleSeg; ou Python", preview: "BundleSeg ! Sinon, la semaine prochaine. Etienne" }, info, "any");
  const real = S.scoreRow({ from: "Simon Allam", subject: "BundleSeg", preview: "codirection avec Etienne" }, info, "any");
  assert.strictEqual(typoOnly.hits.find((h) => h.term === "simon").kind, null);
  assert.ok(real.score > typoOnly.score, real.score + " vs " + typoOnly.score);
  // A misspelled search word still finds the real spelling.
  assert.strictEqual(S.scoreRow({ from: "Simon Allam", subject: "x", preview: "y" }, S.extractTerms("simmon", {}), "typos").hits[0].kind, "fuzzy");
});
test("visibility test: only rows showing a searched word count toward the limit", () => {
  const vis = D.makeVisibilityTest(['"bundleseg" AND from:laurent AND (github OR githubs OR recobundl*) AND received:"this year"']);
  assert.strictEqual(vis({ from: "Laurent Petit", subject: "x", preview: "y" }), true);
  assert.strictEqual(vis({ from: "A", subject: "BundleSeg question", preview: "" }), true);
  assert.strictEqual(vis({ from: "A", subject: "RecoBundles", preview: "" }), true); // prefix
  assert.strictEqual(vis({ from: "A", subject: "this year", preview: "received" }), false); // filters are not words
  assert.strictEqual(vis({ from: "A", subject: "nothing", preview: "here", attachment: true }), true);
  assert.strictEqual(D.makeVisibilityTest(["hasattachments:yes"])({ from: "A", subject: "b" }), true);
});
test("step labels: the unquoted rerun reads as the exact step", () => {
  const passes = D.buildPasses('github +"bradipho"', {});
  const byId = Object.fromEntries(passes.map((p) => [p.id, p.label]));
  assert.strictEqual(byId.quoted, "Exact words");
  if (byId.unquoted) assert.strictEqual(byId.unquoted, "Exact words");
  assert.strictEqual(D.buildPasses("+budget report", {}).find((p) => p.id === "exact").label, "Your words as typed");
  assert.strictEqual(D.DEFAULTS.maxResults, 300);
});

test("fix A: a step that only adds quotes to an earlier step is skipped", () => {
  const ids = (q) => D.buildPasses(q, {}).map((p) => p.id).join(",");
  assert.strictEqual(ids('github +"bradipho" from:laurent'), "quoted,unquoted,forms,typos,any");
  assert.strictEqual(ids('+"bradipho" +"github" from:laurent'), "quoted,unquoted");
  assert.strictEqual(ids("+budget report"), "quoted,exact,typos,any".replace("typos", "forms,typos")); // nothing quoted: unchanged
  assert.ok(D.buildPasses('"annual review" budget', {}).some((p) => p.id === "exact")); // a phrase keeps its step
});
test("quoted words keep exact-only weight 2 whichever step found the email", () => {
  const quoted = S.extractTerms('github +"bradipho" from:laurent', {});
  const plain = S.extractTerms("github +bradipho from:laurent", {});
  assert.strictEqual(quoted.terms.find((t) => t.norm === "bradipho").phrase, true);
  const plural = { from: "Laurent Petit", subject: "BraDiPhos data for freesurfer", preview: "would you mind" };
  const exact = { from: "Laurent Petit", subject: "[BradiPho] Fixed Web Tool", preview: "see the attached pdf" };
  assert.strictEqual(S.scoreRow(plural, quoted, "unquoted").hits.find((h) => h.term.includes("bradipho")).kind, null);
  assert.strictEqual(S.scoreRow(plural, plain, "unquoted").hits.find((h) => h.term.includes("bradipho")).kind, "form");
  assert.ok(S.scoreRow(exact, quoted, "unquoted").score > S.scoreRow(exact, plain, "unquoted").score);
  for (const r of [plural, exact]) {
    // The steps fix A touches all weigh the same (looser steps only lower words that don't show).
    for (const [a, b] of [["exact", "unquoted"], ["quoted", "unquoted"], ["quoted", "exact"]]) {
      assert.strictEqual(S.scoreRow(r, quoted, a).score, S.scoreRow(r, quoted, b).score, r.subject + " " + a + "/" + b);
    }
  }
});
test("fix B: one 'anything new?' check only within an hour, this session", () => {
  const now = Date.UTC(2026, 11, 16, 3, 15), DAY = 864e5, MIN = 6e4;
  const passes = [
    { id: "quoted", kql: '"github" AND "bradipho" AND from:laurent', since: now - DAY },
    { id: "unquoted", kql: "github AND bradipho AND from:laurent", since: now - DAY },
    { id: "typos", kql: '(github OR gitub) AND "bradipho" AND from:laurent', since: now - DAY - 5 * MIN }
  ];
  const recent = passes.map(() => now - MIN), session = now - 3600 * 1000 * 5;
  const probe = D.quickCheckFor(passes, recent, session, now);
  assert.deepStrictEqual(probe, { kql: "(github OR gitub) AND bradipho AND from:laurent", since: now - DAY - 5 * MIN });
  assert.strictEqual(D.quickCheckFor(passes, passes.map(() => now - 61 * MIN), session, now), null); // over an hour
  assert.strictEqual(D.quickCheckFor(passes, recent, now - 30 * 1000, now), null); // before this session
  assert.strictEqual(D.quickCheckFor(passes, [now - MIN, 0, now - MIN], session, now), null); // a step never searched
  assert.strictEqual(D.quickCheckFor(passes.map((p, i) => Object.assign({}, p, { since: i ? p.since : 0 })), recent, session, now), null); // not incremental
  assert.strictEqual(D.quickCheckFor(passes.concat([{ id: "slice", kql: "x", since: 0 }]), recent.concat([now]), session, now), null);
});

test("review: visibility ignores dates, excluded words and recipients", () => {
  const v = D.makeVisibilityTest(["(budget) AND received>=2026-01-01 AND received<2027-01-01 AND NOT draft AND to:alice"]);
  assert.strictEqual(v({ from: "Bob", subject: "Report 2026 01", preview: "received for alice, draft" }), false);
  assert.strictEqual(v({ from: "Bob", subject: "Budget" }), true);
  assert.strictEqual(D.makeVisibilityTest(["received>=2025-01-01"])({ from: "x", subject: "y" }), true); // dates only: every row shows
});
test("review: quotes stay on excluded words and KQL keywords", () => {
  assert.strictEqual(D.stripWordQuotes('budget AND NOT "bradipho"'), 'budget AND NOT "bradipho"');
  assert.strictEqual(D.stripWordQuotes('"a" AND NOT ("draft" OR "x") AND "y"'), 'a AND NOT ("draft" OR "x") AND y');
  assert.strictEqual(D.stripWordQuotes('"NOT" AND "budget"'), '"NOT" AND budget');
  const ids = (q) => D.buildPasses(q, {}).map((p) => p.id).join(",");
  assert.strictEqual(ids("budget -bradipho"), "quoted,exact,forms,typos"); // no extra step for a typed exclusion
  assert.ok(D.buildPasses('budget -"bradipho"', {}).every((p) => /NOT "bradipho"/.test(p.kql)));
});
test("review: the quick check leaves exclusions out, or is skipped", () => {
  assert.strictEqual(D.dropExclusions("(a OR b*) AND NOT (bradipho OR bradiphos OR bradipho*) AND from:x"), "(a OR b*) AND from:x");
  assert.strictEqual(D.dropExclusions('x AND NOT "draft copy" AND NOT from:bob'), "x");
  assert.strictEqual(D.dropExclusions("a AND (b OR NOT c)"), "");
  const now = Date.UTC(2026, 11, 16), since = now - 864e5;
  const passes = [{ id: "quoted", kql: '"budget" AND NOT "bradipho"', since }, { id: "forms", kql: "(budget OR budgets) AND NOT (bradipho OR bradiphos)", since }];
  assert.strictEqual(D.quickCheckFor(passes, [now - 1, now - 1], now - 1e7, now).kql, "(budget OR budgets)");
});

console.log("\n" + passed + " passed, " + failed + " failed");
process.exit(failed ? 1 : 0);

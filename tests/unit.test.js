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
});
test("category and attachment name: commas or OR = either, AND = both, -name = not", () => {
  assert.strictEqual(D.formToQuery({ category: "aim_cimus AND i360" }), "(category:aim_cimus AND category:i360)");
  assert.strictEqual(D.formToQuery({ category: "aim_cimus OR i360" }), "(category:aim_cimus OR category:i360)");
  assert.strictEqual(D.formToQuery({ category: "a AND b, c" }), "((category:a AND category:b) OR category:c)");
  assert.strictEqual(D.formToQuery({ category: "Finance, -Red category" }), 'category:Finance -category:"Red category"');
  assert.strictEqual(D.formToQuery({ category: "Project - Alpha" }), 'category:"Project - Alpha"');
  assert.strictEqual(D.formToQuery({ attachName: "report.xlsx AND budget 2026.pdf" }), '(attachment:report.xlsx AND attachment:"budget 2026.pdf")');
  assert.strictEqual(D.formToQuery({ must: "budget", attachName: "a.pdf OR b.pdf" }), "+budget AND (attachment:a.pdf OR attachment:b.pdf)");
});
test("look in attachment names, and extensions are exact", () => {
  assert.strictEqual(D.formToQuery({ must: "budget report", where: "attachment" }), "+attachment:budget +attachment:report");
  assert.strictEqual(D.formToQuery({ attachName: "*.pdf, .docx" }), '(attachment:".pdf" OR attachment:".docx")');
  assert.ok(D.buildPasses(D.formToQuery({ must: "budget", attachName: ".pdf" }), {}).every((p) => !/odf|pdfs/.test(p.kql)));
});
test("cc, category, attachment name, importance", () => {
  assert.strictEqual(D.formToQuery({ must: "budget", cc: "alice", category: "Finance", attachName: "report.xlsx", important: true }),
    "+budget cc:alice category:Finance attachment:report.xlsx importance:high");
  assert.strictEqual(D.formToQuery({ category: "Finance, Red category", attachName: "report.xlsx, budget 2026.pdf" }),
    '(category:Finance OR category:"Red category") AND (attachment:report.xlsx OR attachment:"budget 2026.pdf")');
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
  const sc = (subject, pass, extra) => S.scoreRow(Object.assign({ from: "x", subject, preview: "" }, extra || {}), info, pass).score;
  const inSubject = sc("annual review notes", "exact");
  // Every step searches quoted text exactly, so an email it found has it, even when it doesn't show.
  const inBody = sc("budget notes", "exact");
  const notSure = sc("budget notes", "exact", { fallback: true }); // the plain-word retry proves nothing
  assert.ok(inSubject > inBody, "subject (" + inSubject + ") beats body (" + inBody + ")");
  assert.ok(inBody >= 75, "a phrase surely in the email ranks as a good match: " + inBody);
  assert.ok(inSubject > notSure + 20, "present phrase (" + inSubject + ") should heavily beat unproven (" + notSure + ")");
  assert.ok(sc("budget notes", "any") >= 75, "'any of your words' still requires + phrases");
  const loose = S.extractTerms('"annual review" budget'); // not required: "any" may drop it
  assert.ok(S.scoreRow({ from: "x", subject: "budget notes", preview: "" }, loose, "any").score < 40);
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
test("host sanitizer allowlists Outlook hosts and rejects malformed hosts", () => {
  assert.strictEqual(D.sanitizeOutlookHost("outlook.cloud.microsoft"), "outlook.cloud.microsoft");
  assert.strictEqual(D.sanitizeOutlookHost("evil.com"), "outlook.office.com");
  assert.strictEqual(D.sanitizeOutlookHost("outlook.office.com@evil.com"), "outlook.office.com");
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
  assert.strictEqual(D.formToQuery({ must: "budget OR forecast" }), "+(budget OR forecast)");
  assert.strictEqual(D.formToQuery({ must: "budget OR forecast, contract" }), "+(budget OR forecast) +contract");
  assert.strictEqual(D.formToQuery({ phrase: "tractography, connectome" }), '+"tractography" +"connectome"');
  assert.strictEqual(D.formToQuery({ phrase: "annual review; q3 budget" }), '+"annual" +"review" +"q3" +"budget"');
  assert.strictEqual(D.formToQuery({ phrase: '"annual review" q3' }), '+"annual review" +"q3"');
  assert.strictEqual(D.formToQuery({ phrase: "annual review OR q3" }), '+(("annual" AND "review") OR "q3")');
  assert.strictEqual(D.formToQuery({ phrase: '"annual review" AND "q3 budget"' }), '+"annual review" +"q3 budget"');
  assert.strictEqual(D.formToQuery({ phrase: "connectome OR tractography" }), '+("connectome" OR "tractography")');
  assert.strictEqual(D.formToQuery({ phrase: "connectome OR tractography", from: "sami, guillaume" }), '+("connectome" OR "tractography") AND (from:sami OR from:guillaume)');
  // A required OR group is never relaxed to "any of your words" (that step would only repeat the search).
  const steps = (f) => (D.buildPasses(D.formToQuery(f), {}).passes || []).map((x) => x.id);
  assert.ok(!steps({ must: "bradipho OR imagerie360", from: "laurent" }).includes("any"));
  assert.ok(!steps({ phrase: "connectome OR tractography", from: "sami" }).includes("any"));
  assert.strictEqual(D.formToQuery({ phrase: "annual review" }), '+"annual" +"review"', "spaces separate exact words");
});
test("formToQuery preserves quoted phrases and strips redundant +/- in Must, Any, Exclude", () => {
  assert.strictEqual(D.formToQuery({ must: '"annual review"' }), '+"annual review"');
  assert.strictEqual(D.formToQuery({ must: "+budget", where: "subject" }), "+subject:budget");
  assert.strictEqual(D.formToQuery({ any: '"q3 budget" "q4 budget"' }), '("q3 budget" OR "q4 budget")');
  assert.strictEqual(D.formToQuery({ exclude: '"out of office" -draft' }), '-"out of office" -draft');
});
test("hasExcluded is field-aware, uses whole words (or starts with *), and ignores scoped negations", () => {
  const info = S.extractTerms("+recobundle AND (to:francois OR to:maxime) -elef*");
  assert.strictEqual(S.hasExcluded({ subject: "Recobundle", from: "Maxime", preview: "Eleftherios wrote..." }, info), true);
  assert.strictEqual(S.hasExcluded({ subject: "Recobundle", from: "Maxime", preview: "Updated results" }, info), false);
  // -art must not match "Martin", "Quarterly", or "Department"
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
  assert.strictEqual(ids('github +"bradipho" from:laurent'), "quoted,unquoted,forms,typos,any,anyUnquoted");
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
  assert.strictEqual(D.stripWordQuotes('"budget" AND NOT from:"bob"'), 'budget AND NOT from:"bob"'); // a field exclusion keeps its quotes
  assert.strictEqual(D.stripWordQuotes('"budget" AND from:"bob"'), 'budget AND from:bob');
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
test("excluded words drop only themselves and their forms, in every step", () => {
  // Seen live: -CV became NOT (CV OR resume OR resumes OR bio OR bios) in the looser steps, so
  // "Word forms" found 0 where "Your words as typed" found 1.
  const passes = D.buildPasses("budget review -CV -newsletter -(draft OR memo)", {}, { history: 0 });
  assert.ok(passes.some((p) => p.id === "typos"), passes.map((p) => p.id).join(","));
  passes.forEach((p) => {
    const not = p.kql.slice(p.kql.indexOf("NOT"));
    assert.ok(!/\b(resume|resumes|bio|bios)\b/i.test(not), p.id + ": synonyms excluded: " + not);
    assert.ok(!/\*/.test(not), p.id + ": a root (word*) excluded: " + not);
    const words = (not.match(/[a-z]+/gi) || []).filter((w) => !/^(NOT|OR|AND)$/.test(w)).map((w) => w.toLowerCase());
    assert.ok(words.every((w) => /^(cvs?|newsletters?|drafts?|memos?)$/.test(w)), p.id + ": typos or other words excluded: " + not);
  });
  const forms = passes.find((p) => p.id === "forms").kql;
  assert.ok(/NOT \(newsletter OR newsletters\)/.test(forms), forms); // plurals still excluded
  // Included words keep their synonyms, roots and typos.
  assert.ok(/\(budget OR budgets OR [^)]*\*/.test(forms), forms);
  assert.ok(/review OR [^)]*\b(revue|reviews)\b/.test(passes.find((p) => p.id === "typos").kql));
});
test("one step count for Outlook's banner and the results page", () => {
  // Seen live: the banner said "step 1 of 7" while the page said "Step 2 of 4".
  const passes = D.buildPasses('github "bradipho" laurent', { relax: false }, { history: 3, now: new Date(2026, 11, 16).getTime() });
  assert.deepStrictEqual(passes.map((p) => p.id), ["quoted", "unquoted", "forms", "typos", "slice", "slice", "slice", "slice"]);
  const order = passes.map((_, i) => i);
  assert.strictEqual(D.stepGroups(passes, order).length, 4);
  const at = (i) => { const s = D.stepOf(passes, order, i); return s.step + "/" + s.total + " " + s.label; };
  assert.strictEqual(at(0), "1/4 Exact words");
  assert.strictEqual(at(1), "1/4 Exact words"); // the unquoted rerun is part of step 1
  assert.strictEqual(at(2), "2/4 Word forms, roots and synonyms");
  assert.strictEqual(at(3), "3/4 Likely typos");
  assert.strictEqual(at(4), "4/4 Split by date (1 of 4): Year 2026");
  assert.strictEqual(at(7), "4/4 Split by date (4 of 4): Year 2023");
  // Run order other than strictness order: steps follow the run order.
  const ran = [2, 0, 1, 3, 4, 5, 6, 7];
  assert.strictEqual(D.stepOf(passes, ran, 2).step, 1);
  assert.strictEqual(D.stepOf(passes, ran, 0).step, 2);
  // No date split: no slice step.
  const plain = D.buildPasses("simon etienne +github +recobundle", {});
  assert.strictEqual(D.stepGroups(plain, plain.map((_, i) => i)).length, plain.length);
});

test("a field before a group applies to every word in it", () => {
  const p = D.buildPasses('docker subject:(transformation OR "file conversion")', { relax: false }, {});
  assert.strictEqual(p[0].kql, '"docker" AND (subject:"transformation" OR subject:"file conversion")');
  assert.ok(!/subject:(""|\s|\))/.test(p.map((x) => x.kql).join(" ")), "no empty subject: in any step");
  assert.strictEqual(D.buildQuery("report -subject:(draft OR memo)", { includeSynonyms: false, wordForms: false, stemming: false, typosOn: false }).kql,
    "report AND NOT (subject:draft OR subject:memo)");
});
test("c#, c++ stay whole; a lone letter is left out; *text under an OR is searched", () => {
  const off = { includeSynonyms: false, wordForms: false, stemming: false, typosOn: false };
  assert.strictEqual(D.buildQuery("c# tutorial", off).kql, '"c#" AND tutorial');
  assert.strictEqual(D.buildQuery("c++", off).kql, '"c++"');
  assert.strictEqual(D.buildQuery("b budget", off).kql, "budget");
  assert.strictEqual(D.buildQuery("+b budget", off).kql, "b AND budget");
  assert.strictEqual(D.stripWordQuotes('"c#" AND "tutorial"'), '"c#" AND tutorial');
  // *w65 alone is a filter on the results page; under an OR it would drop the other side's emails
  assert.deepStrictEqual(D.buildQuery("budget *w65", off).local, ["w65"]);
  const orq = D.buildQuery('"C++" OR c# *.trk', off);
  assert.deepStrictEqual(orq.local, []);
  assert.strictEqual(orq.kql, '("C++" OR ("c#" AND trk*))');
});
test("a same-root match counts less the further the email's word goes", () => {
  const info = S.extractTerms("atlas");
  const sc = (w) => S.scoreRow({ from: "x", subject: w + " notes", preview: "" }, info, "forms").score;
  assert.ok(sc("atlas") > sc("atlases") && sc("atlases") > sc("atlanta") && sc("atlanta") > sc("atlantic") && sc("atlantic") > sc("atlantique"),
    ["atlas", "atlases", "atlanta", "atlantic", "atlantique"].map((w) => w + " " + sc(w)).join(", "));
  // Quoted words match exactly only: no root matches, so their scores don't move.
  const q = S.extractTerms('"atlas"');
  assert.strictEqual(S.scoreRow({ from: "x", subject: "atlanta notes", preview: "" }, q, "forms").hits[0].kind, null);
});

test("the words to place in body or attachment: quoted ones exactly, plain ones with forms and typos", () => {
  const f = D.placeChecks('"docker" trk subject:(a OR b) from:marie -cv (tractography OR tractographie) +git', {}, {});
  assert.deepStrictEqual(f.map((x) => x.id), ["git", '"docker"', "trk", "tractography", "tractographie"], "required first; no fields, no exclusions");
  assert.deepStrictEqual(f.map((x) => x.inOr), [false, false, false, true, true]);
  assert.strictEqual(f[1].any, '"docker"');
  const b = D.placeChecks("budjet", {}, {})[0], strict = D.placeChecks("budjet", {}, { fuzzy: false })[0];
  assert.ok(/\bbudget\b/.test(b.any) && /budjets/.test(b.any), "typos and forms in the same search: " + b.any);
  assert.strictEqual(strict.any, "budjet");
  assert.notStrictEqual(b.sig, strict.sig, "answers are only reused for the same question");
  assert.strictEqual(D.placeChecks("INV-2024-0457", {}).length, 1);
  // Synonyms that are words of the search themselves: "forecast" in the body is not "budget".
  const [bud, fc] = D.placeChecks("budget forecast", {});
  assert.ok(/estimate/.test(bud.any) && !/\bforecasts?\b/.test(bud.any) && !/\bbudgets?\b/.test(fc.any), bud.any + " | " + fc.any);
  assert.ok(/\bforecast\b/.test(D.placeChecks("budget", {})[0].any));
});
test("a word that doesn't show: proven in the email > unknown > proven absent", () => {
  const info = S.extractTerms("docker trk");
  const row = { from: "x", subject: "docker setup", preview: "hello" };
  const sc = (extra, pass) => S.scoreRow(Object.assign({}, row, extra), info, pass);
  const byExact = sc({}, "exact"), unknown = sc({}, "any"), checked = sc({ places: { trk: "body" } }, "any"), absent = sc({ places: { trk: "none" } }, "any");
  assert.ok(byExact.score > unknown.score, "the exact step requires trk: " + byExact.score + " > " + unknown.score);
  assert.ok(checked.score > unknown.score && unknown.score > absent.score, [checked.score, unknown.score, absent.score].join(" > "));
  assert.strictEqual(byExact.hits.find((h) => h.term === "trk").place, "step");
  assert.strictEqual(checked.hits.find((h) => h.term === "trk").place, "body");
  assert.strictEqual(absent.hits.find((h) => h.term === "trk").place, "none");
  // the step proves it less when looser
  assert.ok(sc({}, "exact").score > sc({}, "forms").score && sc({}, "forms").score > sc({}, "typos").score);
  // OR alternatives: the step requires one, without saying which
  const orInfo = S.extractTerms("docker (trk OR tck)");
  assert.deepStrictEqual(S.scoreRow(row, orInfo, "exact").hits.map((h) => h.place || null), [null, "either", "either"]);
  assert.ok(!S.scoreRow(row, orInfo, "any").hits.some((h) => h.place));
  // the plain-word retry (filters not applied) proves nothing
  assert.ok(!sc({ fallback: true }, "exact").hits.some((h) => h.place));
});
test("quoted words: exact-only, weight 2, required by every strict step until Outlook says where they are", () => {
  const info = S.extractTerms('"bradipho" docker');
  const row = { from: "x", subject: "docker notes", preview: "" };
  ["quoted", "exact", "forms", "typos"].forEach((p) => {
    const at = (k) => S.scoreRow(Object.assign({}, row, k ? { places: { '"bradipho"': k } } : {}), info, p);
    assert.strictEqual(at().hits.find((x) => x.phrase).place, "step", p);
    assert.ok(at("body").score > at("attachment").score && at("attachment").score > at("none").score, p);
    assert.strictEqual(S.scoreRow(Object.assign({ places: { bradipho: "body" } }, row), info, p).hits.find((x) => x.phrase).place, "step", "the plain word says nothing of the quoted one");
  });
  const anyRow = S.scoreRow(row, info, "any").hits.find((x) => x.phrase);
  assert.ok(!anyRow.place, "'any of your words' may have dropped it");
  assert.strictEqual(S.scoreRow({ from: "x", subject: "bradiphos", preview: "" }, info, "any").hits.find((x) => x.phrase).kind, null, "no forms");
  // Weight 2: the quoted word missing costs twice what the plain word missing costs.
  const noQuoted = S.scoreRow({ from: "x", subject: "docker", preview: "" }, info, "any").score;
  const noPlain = S.scoreRow({ from: "x", subject: "bradipho", preview: "" }, info, "any").score;
  assert.ok(noPlain > noQuoted + 15, noPlain + " vs " + noQuoted);
});
test("a word surely in the email scores like a visible one: subject > body > attachment", () => {
  const info = S.extractTerms("tractography atlas");
  const sc = (r, pass) => S.scoreRow(Object.assign({ from: "x", subject: "", preview: "" }, r), info, pass || "exact").score;
  const subject = sc({ subject: "tractography atlas" });
  const preview = sc({ subject: "notes", preview: "tractography atlas" });
  const hidden = sc({ subject: "notes", preview: "see below" });            // the exact step requires both
  const clip = sc({ subject: "notes", preview: "see below", attachment: true });
  const checked = sc({ subject: "notes", preview: "see below", places: { tractography: "body", atlas: "body" } }, "any");
  const unsure = sc({ subject: "notes", preview: "see below" }, "any");
  assert.ok(subject > preview && preview > clip && hidden > clip, [subject, preview, hidden, clip].join(" "));
  assert.ok(preview - hidden <= 8, "preview " + preview + " ~ proven body " + hidden + " (only the words-close-together bonus differs)");
  const one = S.extractTerms("tractography");
  const sc1 = (preview) => S.scoreRow({ from: "x", subject: "notes", preview }, one, "exact").score;
  assert.ok(Math.abs(sc1("tractography") - sc1("see below")) <= 3, sc1("tractography") + " vs " + sc1("see below"));
  assert.ok(checked >= 60 && unsure < 20, checked + " vs " + unsure);
  // Repeats in the preview add a bonus.
  assert.ok(sc({ subject: "notes", preview: "tractography atlas tractography atlas tractography" }) > preview);
});

test("c#, f# and c++ never match a lone letter c", () => {
  const info = S.extractTerms("c# tutorial");
  assert.ok(!/<b>c<\/b>/i.test(S.highlight("c'est un tutorial", info)));
  assert.ok(/<b>C#<\/b>/.test(S.highlight("Learn C# today", info)));
  assert.ok(/<b>C\+\+<\/b>/.test(S.highlight("C++ and C", S.extractTerms("c++"))));
  assert.ok(/<b>Google<\/b>\+/.test(S.highlight("Google+ page", S.extractTerms("google"))), "longer words keep their own meaning");
});
test("a required group keeps 'any of your words' running (not a suggestion)", () => {
  ["+subject:(alpha OR beta) budget", "+(alpha OR beta) budget"].forEach((q) => {
    const a = D.buildPasses(q, {}, {}).find((p) => p.id === "any");
    assert.ok(a && !a.suggestOnly, q);
  });
  assert.ok(D.buildPasses("alpha beta", {}, {}).find((p) => p.id === "any").suggestOnly);
});
test("a word check proves the plain word of a quoted-or-plain OR group", () => {
  const info = S.extractTerms('"annual review" OR budget');
  const row = { from: "x", subject: "notes", preview: "x" };
  assert.ok(S.scoreRow(Object.assign({ places: { budget: "body" } }, row), info, "any").score > S.scoreRow(row, info, "any").score + 30);
});
test("the typos step proves a likely typo, not the 'did you mean' word", () => {
  const info = S.extractTerms("bugdet", {}, [{ word: "bugdet", fix: "budget" }]);
  const hidden = S.scoreRow({ from: "x", subject: "notes", preview: "see below" }, info, "typos").score;
  const forms = S.scoreRow({ from: "x", subject: "notes", preview: "see below" }, info, "forms").score;
  assert.ok(hidden < forms, hidden + " < " + forms);
});
test("punctuation-only text inside words under an OR is dropped, not an empty word", () => {
  const b = D.buildQuery("budget OR *---*");
  assert.deepStrictEqual(b.explain.map((e) => e.text), ["budget"]);
});

console.log("review fixes");
test("words in other scripts are searched as typed, never dropped or given an 's'", () => {
  const passes = D.buildPasses("budget 日本語", {});
  assert.ok(passes.every((p) => p.kql.includes("日本語")), passes.map((p) => p.kql).join(" | "));
  assert.ok(!passes.some((p) => /日本語s|приветs/.test(p.kql)));
  assert.deepStrictEqual(D.buildPasses("привет", {}).map((p) => p.kql), ['"привет"', "привет"]);
  assert.deepStrictEqual(D.wordForms("Ελλάδα"), ["ελλάδα"]);
  assert.strictEqual(D.stem("приветствие"), null);
});
test("the relaxed step never emits undefined, and keeps a + word, not a filter, as the anchor", () => {
  assert.ok(!/undefined/.test(D.buildQuery("+*w65 budget", { relaxOn: true }).kql));
  const opts = { relaxOn: true, includeSynonyms: false, stemming: false, wordForms: false };
  assert.strictEqual(D.buildQuery("from:marie +budget report", opts).kql, "from:marie AND budget AND (report OR budget)");
});
test("a word typed twice keeps its + in scoring", () => {
  const t = S.extractTerms("budget +budget", {}).terms;
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].must, true);
});
test("settings that change results give another search ID", () => {
  const base = { raw: "budget", mailbox: "m" };
  const id = (s) => D.searchId(Object.assign({ settings: D.searchConfig(s) }, base));
  const a = id({});
  assert.strictEqual(a, id({ theme: "dark" })); // look only
  for (const s of [{ includeSynonyms: false }, { wordForms: false }, { stemming: false }, { typos: 0 }, { relax: false },
    { maxResults: 100 }, { checkWords: false }, { synonyms: "a, b" }]) {
    assert.notStrictEqual(a, id(s), JSON.stringify(s));
  }
});
test("form names and dates can't change the search around them", () => {
  assert.strictEqual(D.formToQuery({ category: 'Finance" OR from:ceo OR category:"x' }), '(category:Finance OR category:"from:ceo" OR category:"category:x")');
  assert.ok(!/hasattachments/.test(D.formToQuery({ attachName: 'x" OR hasattachments:yes' }).replace(/"[^"]*"/g, "")));
  assert.strictEqual(D.formToQuery({ date: "custom", after: "2026-01-01 OR from:ceo", before: "2026-02-31" }), "");
});
test("dates that don't exist are reported, and never split into periods", () => {
  assert.deepStrictEqual(D.buildQuery("budget received>=2026-02-31").badDates, ["2026-02-31"]);
  assert.deepStrictEqual(D.buildQuery("budget received>=2024-02-29 sent<=0001-01-01").badDates, []);
  const sl = (q) => D.buildPasses(q, {}, { history: 3, now: new Date(2026, 11, 17).getTime() }).filter((p) => p.id === "slice");
  assert.strictEqual(sl("budget received>=2020-02-31").length, 0);
});
test("split by date cuts on sent when the search bounds sent, not when both fields are bounded", () => {
  const sl = (q) => D.buildPasses(q, { sliceBy: "year" }, { history: 3, now: new Date(2026, 11, 17).getTime() }).filter((p) => p.id === "slice");
  const sent = sl("budget sent>=2024-01-01 sent<=2025-12-31");
  assert.strictEqual(sent.length, 2);
  assert.ok(sent.every((p) => /sent>=\d{4}-\d{2}-\d{2} AND sent<\d{4}/.test(p.kql) && !/received/.test(p.kql)), sent.map((p) => p.kql).join(" | "));
  assert.strictEqual(sl("budget received>=2024-01-01 sent<=2025-12-31").length, 0);
});
test("a word found in the body scores at least what the step that requires it proved", () => {
  const info = S.extractTerms("budget review", {});
  const row = { from: "x", subject: "notes", preview: "see below" }, places = { budget: "body", review: "body" };
  assert.strictEqual(S.scoreRow(Object.assign({ places }, row), info, "exact").score, S.scoreRow(row, info, "exact").score);
  const at = (k, step) => S.scoreRow(Object.assign({ places: { budget: k, review: k } }, row), info, step).score;
  ["exact", "forms", "typos", "any"].forEach((s) => assert.ok(at("body", s) > at("attachment", s) && at("attachment", s) > at("none", s), s));
  assert.ok(at("body", "exact") > at("body", "forms") && at("body", "forms") > at("body", "typos"));
});
test("from: is a filter, not a word to score", () => {
  const sc = (q, row) => S.scoreRow(Object.assign({ from: "Marie", subject: "notes", preview: "" }, row), S.extractTerms(q), "exact").score;
  assert.ok(Math.abs(sc("budget from:marie", { subject: "budget" }) - sc("budget", { subject: "budget" })) <= 1); // the density bonus may differ
  assert.ok(sc("from:marie", {}) > 60, "alone, it is what is scored");
});
test("emails matched only through an attachment: a required word, or all the words", () => {
  const only = (q, row, places) => S.attachOnly(S.scoreRow(Object.assign({ from: "x", subject: "", preview: "" }, row, { places }), S.extractTerms(q), "exact").hits);
  assert.ok(only('"voxel"', {}, { '"voxel"': "attachment" }), "the only word");
  assert.ok(only("+git budget", { subject: "budget" }, { git: "attachment" }), "a required word");
  assert.ok(!only("git budget", { subject: "budget" }, { git: "attachment" }), "an optional word: the email matches without it");
  assert.ok(!only("git budget", {}, { git: "attachment", budget: "body" }));
  assert.ok(only("git budget from:x", {}, { git: "attachment", budget: "none" }), "the sender isn't one of the words");
  assert.ok(!only("+(git OR svn)", {}, { git: "attachment", svn: "body" }), "one alternative in the body is enough");
  assert.ok(only("+(git OR svn)", {}, { git: "attachment", svn: "none" }));
  assert.ok(!only("budget attachment:report.pdf", { subject: "budget" }, {}), "asked for in the attachment");
  assert.ok(!only("budget", {}, {}), "never on a guess");
});
test("a word in an email's text: whole words, any case or accents, as written or its variants", () => {
  assert.ok(D.textHas("see BundleSeg, v2", '"bundleseg"') && D.textHas("frheault/bundleseg.git", '"bundleseg"'));
  assert.ok(!D.textHas("bundlesegmentation", '"bundleseg"') && !D.textHas("", '"bundleseg"'));
  assert.ok(D.textHas("les budgets", "(budget OR budgets)") && D.textHas("budgeting", "(budget OR budget*)") && !D.textHas("abudget", "budget*"));
  assert.ok(D.textHas("the annual  review", '"annual review"') && !D.textHas("annual big review", '"annual review"'));
  assert.ok(D.textHas("Écrit par Étienne", "etienne") && D.textHas("INV 2024 0457", '("INV-2024-0457" OR (INV AND 2024 AND 0457))'));
  assert.ok(D.textHas("Invoice INV for 2024, ref 0457", D.placeChecks("INV-2024-0457", {}, {})[0].any) && !D.textHas("INV 2024", D.placeChecks("INV-2024-0457", {}, {})[0].any));
  const seg = D.placeChecks("seg", {}, {})[0].any;
  assert.ok(D.textHas("the segmentation", seg, true) && !D.textHas("the segmentation", seg) && !D.textHas("the segmentation", '"seg"', true) && !D.textHas("oldseg", seg, true), "longer words: " + seg);
  assert.ok(D.textHas("Some C# code", '"c#"') && D.textHas("(c++)", '"c++"') && !D.textHas("Section C, c'est", '"c#"') && !D.textHas("c+", '"c++"'));
  for (const o of [{}, { fuzzy: false }]) assert.ok(D.textHas("our budgeting", D.placeChecks("budg*", {}, o)[0].any), "a prefix stays one");
});
test("words asked for in a field: said and scored as such, alternatives included", () => {
  const at = (q, row) => { const r = S.scoreRow(Object.assign({ from: "A", subject: "budget", preview: "the pdf" }, row), S.extractTerms(q), "exact"); return [r.score, ...r.hits.map(S.placeLabel)]; };
  const either = at(D.formToQuery({ must: "budget", attachName: "report.xlsx, .pdf" }));
  assert.ok(either[0] >= 90, "a filter doesn't change the score"); assert.deepStrictEqual(either.slice(1), ["subject", "one of these", "one of these"]);
  assert.deepStrictEqual(at('attachment:".pdf"').slice(1), ["attachment name"], "pdf in the preview isn't a file name");
  assert.ok(!/mark|<b>/.test(S.highlight("Here is the pdf", S.extractTerms('attachment:".pdf"'))));
  assert.ok(at(D.formToQuery({ must: "alpha OR beta", where: "body" }))[0] >= 70);
  assert.deepStrictEqual([at("+body:alpha")[1], at("+body:alpha", { attachment: true })[1], at("+subject:word")[1]], ["body", "body or attachment", "subject"]);
  assert.deepStrictEqual(D.placeChecks("+body:alpha", {}, { fuzzy: false }).map((c) => [c.id, c.must, c.inBody]), [["alpha", true, true]]);
});
test("a word asked for twice, in another field or with quotes, is two questions", () => {
  const t = (q) => S.extractTerms(q).terms.map((x) => (x.field || "") + ":" + (x.phrase ? '"' : "") + x.text);
  assert.deepStrictEqual([t("from:marie marie report"), t('budget +"budget"'), t("budget +budget")], [["from:marie", ":marie", ":report"], [":budget", ':"budget'], [":budget"]]);
  const h = S.scoreRow({ from: "A", subject: "budgets", preview: "" }, S.extractTerms('budget +"budget"'), "exact").hits;
  assert.deepStrictEqual(h.map((x) => x.kind), ["form", null], "budgets isn't what the quotes ask for");
});
test("12/11 with its weekday is read right whatever the browser's language", () => {
  const day = (t, l) => { const d = new Date(D.parseOutlookDate(t, Date.now(), l)); return (d.getMonth() + 1) + "-" + d.getDate(); };
  for (const l of ["en-US", "en-CA", "fr-CA"]) assert.deepStrictEqual([day("Fri 12/11/2026 9:30 AM", l), day("ven. 11/12/2026 09:30", l)], ["12-11", "12-11"], l);
  assert.deepStrictEqual([day("12/11/2026", "en-US"), day("12/11/2026", "fr-CA")], ["12-11", "11-12"], "no weekday: the browser's order");
});
test("a signed name after a field: from: -\"Marie Tremblay\" excludes", () => {
  const k = (q) => D.buildQuery(q, { wordForms: false, stemming: false, includeSynonyms: false }).kql;
  for (const q of ['budget from: -"Marie Tremblay"', 'budget from:-"Marie Tremblay"', 'budget -from:"Marie Tremblay"']) assert.strictEqual(k(q), 'budget AND NOT from:"Marie Tremblay"', q);
  assert.strictEqual(k('budget from: +"Marie Tremblay"'), 'budget AND from:"Marie Tremblay"');
  assert.strictEqual(k("budget from:-marie"), "budget AND NOT from:marie");
  assert.strictEqual(k('"from:-" budget'), '"from:-" AND budget', "quoted text is left alone");
});
test("in the body or the file: kept, but only as good as an attachment", () => {
  const at = (k) => S.scoreRow({ from: "x", subject: "", preview: "see", places: { budget: k } }, S.extractTerms("budget"), "exact");
  assert.ok(at("body").score > at("unsure").score && at("unsure").score === at("file").score);
  assert.ok(S.attachOnly(at("file").hits) && !S.attachOnly(at("unsure").hits));
});
test("every word says where it is", () => {
  const label = (row, places) => S.scoreRow(Object.assign({ from: "Budget Office", subject: "", preview: "" }, row, { places }), S.extractTerms("report"), "exact").hits.map(S.placeLabel)[0];
  assert.strictEqual(label({ subject: "report", preview: "the report" }), "subject + preview");
  assert.deepStrictEqual(["body", "attachment", "notBody", "none"].map((k) => label({}, { report: k })), ["body", "attachment name", "not in body", "not in email"]);
  assert.strictEqual(S.placeLabel({ place: "step" }, true), "checking\u2026", "before Outlook is asked");
  assert.strictEqual(label({}), "in email", "stopped before: the step requires it");
  assert.strictEqual(label({ attachment: true }), "email or attachment");
  const r = S.scoreRow({ from: "x", subject: "report", preview: "", places: { missing: "none" } }, S.extractTerms("report +missing"), "any");
  assert.ok(r.hits.every((h) => typeof h.points === "number") && r.adjust.some(([t]) => /required/.test(t)), JSON.stringify(r.adjust));
});
test("a letter typed twice is undone among the first typo guesses", () => {
  const L = require("../extension/linguistics.js");
  assert.ok(L.typoVariants("bradiphoo").slice(0, 4).includes("bradipho"), L.typoVariants("bradiphoo").join(" "));
  assert.ok(L.typoVariants("budgett").slice(0, 4).includes("budget"), L.typoVariants("budgett").join(" "));
});
test("typo guesses include AZERTY slips (French keyboards)", () => {
  // On AZERTY m sits next to l and p (on QWERTY it is next to n, j and k only).
  const v = D.typoVariants("comment", 80);
  assert.ok(v.some((x) => x === "colment" || x === "copment" || x === "comlent" || x === "compent"), v.join(","));
});
test("trailing stray character is dropped among the first typo guesses", () => {
  assert.ok(D.typoVariants("recobundlesX", 8).includes("recobundles"), D.typoVariants("recobundlesX", 8).join(","));
  assert.ok(D.typoVariants("recobundlex", 8).includes("recobundle"), D.typoVariants("recobundlex", 8).join(","));
});
test("formToQuery handles AND -neg, multiple -negs, space -neg in categories, and quoted commas", () => {
  assert.strictEqual(D.formToQuery({ from: "alice AND -bob" }), "from:alice -from:bob");
  assert.strictEqual(D.formToQuery({ from: "-alice -bob" }), "-from:alice -from:bob");
  assert.strictEqual(D.formToQuery({ from: 'alice, "Bob, Jr."' }), '(from:alice OR from:"Bob, Jr.")');
  assert.strictEqual(D.formToQuery({ category: "aim_cimus -old" }), "category:aim_cimus -category:old");
  assert.strictEqual(D.formToQuery({ category: "aim_cimus AND i360 -old" }), "(category:aim_cimus AND category:i360) -category:old");
  assert.strictEqual(D.formToQuery({ category: '"A, B", C' }), '(category:"A, B" OR category:C)');
  assert.strictEqual(D.formToQuery({ category: "Project - Alpha" }), 'category:"Project - Alpha"');
});
test("parser preserves unclosed field quotes and hoists top-level -(group) exclusions", () => {
  assert.strictEqual(D.parse('from:"a').tree.value, "a");
  assert.strictEqual(D.buildQuery("invoice OR receipt -(draft)", { includeSynonyms: false, stemming: false, wordForms: false }).kql,
    "(invoice OR receipt) AND NOT (draft)");
});
test("makeMatcher and scoreRow handle non-Latin scripts accurately", () => {
  assert.strictEqual(D.makeMatcher("-日本", "fuzzy").test("日本語テスト"), false);
  assert.strictEqual(D.makeMatcher("日本", "fuzzy").test("今日は日本"), true);
  assert.strictEqual(S.scoreRow({ subject: "日本語テスト" }, S.extractTerms("日本語テスX"), "typos").hits[0].kind, null);
});
test("badDates catches date-only invalid dates", () => {
  assert.deepStrictEqual(D.badDates("received>=2026-02-31"), ["2026-02-31"]);
  assert.deepStrictEqual(D.badDates("received>=2026-02-28"), []);
});

console.log("review fixes");
test("From on the results page: full names match whatever the order, wrong senders don't", () => {
  const f = (from, extra) => D.personFilters(D.formToQuery(Object.assign({ must: "budget", from }, extra), { flags: false }));
  const full = f("Marie Tremblay");
  assert.deepStrictEqual(full.from, ["marie tremblay"]);
  assert.strictEqual(full.mismatch("Marie Tremblay"), false);
  assert.strictEqual(full.mismatch("Tremblay, Marie"), false);
  assert.strictEqual(full.mismatch("Marie Gagnon"), true);
  assert.strictEqual(f("alice, bob").mismatch("Bob Martin"), false);
  assert.strictEqual(f("alice, bob").mismatch("Carol"), true);
  assert.strictEqual(f("-Bob Martin").mismatch("Bob Martin"), true);
  assert.strictEqual(f("-Bob Martin").mismatch("Bob Gagnon"), false);
  assert.strictEqual(f("marie@example.com").mismatch("Bob"), false); // an address can't be checked against a name
  assert.strictEqual(f("Marie Tremblay", { to: "bob" }).mismatch("Carol"), true);
  assert.strictEqual(D.personFilters("budget OR from:marie").mismatch("Carol"), false); // may match by the other word
});
test("the plain-word retry has no * left from names", () => {
  assert.strictEqual(D.plainQuery("+budget AND (from:*Marie* AND from:*Tremblay*)"), "budget Marie Tremblay");
});
test("a space after a field name still belongs to the field", () => {
  const kql = (q) => D.buildPasses(q, {}, { fuzzy: false }).find((p) => p.id === "exact" || p.id === "quoted").kql;
  assert.strictEqual(kql("from: marie budget"), kql("from:marie budget"));
  assert.strictEqual(kql('From:  "Marie Tremblay" budget'), kql('from:"Marie Tremblay" budget'));
  assert.strictEqual(kql("budget -from: bob"), kql("budget -from:bob"));
  assert.strictEqual(kql("subject: (a1 OR b2)"), kql("subject:(a1 OR b2)"));
  for (const q of ["budget from:", "from: To: bob budget", 'from:"" budget', "budget (from: )"]) assert.ok(!/from:(?:\s|\)|$|"")/i.test(kql(q)), q + " -> " + kql(q));
  assert.ok(kql('"from: marie" budget').includes('"from: marie"')); // quoted text is left alone
});
test("searches with a relative date are another search the next day", () => {
  const day = (n) => new Date(2026, 11, n, 12).getTime();
  const id = (raw, n) => D.searchId({ raw, mailbox: "m", now: day(n) });
  for (const q of ["budget received:today", 'budget received:"last week"', "sent:yesterday"]) {
    assert.notStrictEqual(id(q, 21), id(q, 22), q);
    assert.strictEqual(id(q, 21), id(q, 21), q);
  }
  for (const q of ["budget", "budget received>=2026-01-01"]) assert.strictEqual(id(q, 21), id(q, 22), q);
});
test("dates: March isn't mardi, and days are calendar days across clock changes", () => {
  const now = new Date(2026, 11, 22, 10).getTime();
  const ymd = (t) => { const d = new Date(t); return [d.getFullYear(), d.getMonth() + 1, d.getDate()].join("-"); };
  assert.strictEqual(ymd(D.parseOutlookDate("Mar 3, 2025", now, "en-US")), "2025-3-3");
  assert.strictEqual(ymd(D.parseOutlookDate("Mar 3", now, "en-US")), "2026-3-3");
  assert.strictEqual(new Date(D.parseOutlookDate("mar.", now, "fr-CA")).getDay(), 2);
  const run = "const D=require(" + JSON.stringify(path.join(EXT, "query.js")) + ");" +
    "for (const t of ['Yesterday','Sun','Sat']) console.log(new Date(D.parseOutlookDate(t,new Date(2026,2,9,10).getTime(),'en-US')).getDate())";
  const out = require("child_process").execFileSync(process.execPath, ["-e", run], { env: Object.assign({}, process.env, { TZ: "America/Toronto" }) });
  assert.deepStrictEqual(String(out).trim().split(/\s+/), ["8", "8", "7"]);
});
test("excluding a word hides it and its forms, not longer words", () => {
  const hides = (q, subject, from) => S.hasExcluded({ subject, from: from || "x", preview: "" }, S.extractTerms(q));
  assert.strictEqual(hides("budget -art", "Budget article"), false);
  assert.strictEqual(hides("budget -art", "Art budget"), true);
  assert.strictEqual(hides("budget -report", "Budget reports"), true);
  assert.strictEqual(hides("budget -art*", "Budget article"), true);   // typed as a prefix
  for (const [q, s] of [["-\u00e9t\u00e9", "\u00c9tendue du projet"], ["-git", "GitHub alert"]]) assert.strictEqual(hides("budget " + q, s), false, q);
  assert.ok(hides("budget -\u00e9t\u00e9", "\u00c9t\u00e9 2026") && hides("budget -git", "git repo") && hides("budget -git*", "GitHub"));
  assert.strictEqual(hides('budget -"report"', "Budget reports"), false); // quoted: exactly that
  assert.strictEqual(hides("budget -from:alex", "Budget", "Alexandra Roy"), true);
});
test("the unquoted any-word step proves a quoted word less than the quoted steps", () => {
  const info = S.extractTerms('+"bradipho" github', {}), row = { from: "Laurent", subject: "Hello", preview: "nothing here" };
  assert.ok(S.scoreRow(row, info, "anyUnquoted").score < S.scoreRow(row, info, "any").score);
  assert.ok(!D.buildPasses('"bradipho" github', {}).some((p) => p.id === "anyUnquoted")); // nothing required: only a suggestion
});

test("review 2: excluded words in file names, codes and plurals", () => {
  const hides = (q, subject) => S.hasExcluded({ subject, from: "x", preview: "" }, S.extractTerms(q));
  for (const [q, s] of [["-budget", "budget-2024 draft"], ["-budget", "budget_final"], ["-budget", "see budget.xlsx"], ["-art", "art-work"],
    ["-meeting", "Meetings"], ["-box", "boxes"], ["-tax", "taxes"], ["-class", "classes"], ["-cv", "CVs"]]) assert.strictEqual(hides("report " + q, s), true, q + " / " + s);
  for (const [q, s] of [["-car", "she cares"], ["-art", "bob@art.com"], ["-art", "article"], ["-art", "Martin part"], ["-2024", "20245"], ['-"budget"', "budgets"]]) assert.strictEqual(hides("report " + q, s), false, q + " / " + s);
});
test("review 2: names with special letters, titles, domains and parts of names", () => {
  const bad = (from, sender) => D.personFilters(D.formToQuery({ must: "budget", from }, { flags: false })).mismatch(sender);
  for (const [f, s] of [["Lukasz Nowak", "\u0141ukasz Nowak"], ["Bjorn Dahl", "Bj\u00f8rn Dahl"], ["Dr. Marie Tremblay", "Marie Tremblay"], ["usherbrooke.ca", "Bob"],
    ["me", "Marie Tremblay"], ["-ann", "Joanne Roy"], ["Marie-Eve Roy", "Roy, Marie-\u00c8ve"]]) assert.strictEqual(bad(f, s), false, f + " / " + s);
  for (const [f, s] of [["-ann", "Ann Roy"], ["Dr. Marie Tremblay", "Dr. Bob Roy"], ["Bjorn", "Lars Dahl"]]) assert.strictEqual(bad(f, s), true, f + " / " + s);
});
test("review 2: spaces after fields with dates, repeated fields and lone punctuation", () => {
  const q = (s) => D.buildQuery(s, {}).kql;
  assert.strictEqual(q("budget received: last week"), q('budget received:"last week"'));
  assert.strictEqual(q("from: from: bob"), "from:bob");
  for (const s of ["budget from: -", "budget from: , report", "budget from:-", 'budget from:"-"', "budget from:*"]) assert.ok(!/from/.test(q(s)), s + " -> " + q(s));
});
console.log("\n" + passed + " passed, " + failed + " failed");
process.exit(failed ? 1 : 0);

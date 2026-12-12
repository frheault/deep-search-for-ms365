# Prompt for a browser agent (e.g. Claude in Chrome): test on real Outlook

Copy everything below the line into the browser agent, with the extension already loaded and Outlook
on the web open and signed in.

---

You are testing a Chrome extension called **Deep Search for Outlook** on my real Outlook on the web
mailbox. It adds a "Deep search" button next to Outlook's search box, a toolbar popup, and a results
page that opens in a new tab. Your job is to check that it works on the real Outlook page and report
precisely what you observe. Be rigorous: verify claims against Outlook itself, and record evidence.

**Hard rules (safety)**
- Read only. Do not send, reply to, forward, delete, move, archive, flag, categorize or mark as read
  any email. Do not change Outlook settings unless a step below says so. Do not open attachments.
- Do not type passwords or approve sign-in prompts. If Outlook asks you to sign in, stop and tell me.
- Do not copy email content into your report beyond sender names, subject lines and dates needed as
  evidence. Never include email bodies.
- If a step would require any action not listed, skip it and say why.

**Before you start**
1. Confirm the extension is loaded: the toolbar has its icon (blue tile with an envelope and magnifier)
   and Outlook's search bar shows **Deep search** and **▾**. If not, stop and tell me what you see.
2. Pick three test words that appear in this mailbox: one common (appears in 50+ emails), one rare
   (2–10 emails), and one that appears in an old email (over a year ago). Find them by browsing the
   inbox list, not by opening emails. Tell me which words you picked and why.

**Tests** (for each: what you did, what you expected, what happened, pass/fail, screenshot if it failed)
1. Popup: click the toolbar icon while on Outlook. Expect the Advanced tab.
2. Basic: Must have = the common word → Deep search. Expect a results tab, a table within about 5 s,
   rows arriving while a bar at the bottom shows "Pass N of M". Wait until it says "Search complete".
   Record the count and time.
3. Accuracy: for 5 rows (top, middle, bottom), compare From, Subject and Date with Outlook's own list.
   Any mismatch is a failure; describe it exactly.
4. Completeness: run Outlook's own search for the same word and scroll its list. Does the results page
   contain the emails Outlook lists? Count how many of Outlook's first 30 are missing, if any.
5. Open: click one row near the top and one near the bottom. Expect Outlook to come forward with that
   email open (it may re-run the search first).
6. Typo: search the common word with two letters swapped. Expect a "Did you mean" note and the correct
   word's emails near the top.
7. People: From = a sender you saw in step 3. Expect only that sender. Then From = two senders separated
   by a comma.
8. Older mail: search the old word with **Include older mail** ticked. Expect "Older mail" rows, and an
   email older than a year among them. Record the total time.
9. Repeat: run the exact search from step 2 again. Expect results to appear almost at once
   ("Earlier search"), then be confirmed, finishing faster than the first time, with "0 new".
10. Sorting and toggles: use Sort by → Newest first, Oldest first, Most word hits; check the order. Under
    "Count matches for", switch one term off and check which rows turn grey and why.
11. Refine: in Outlook, ▾ → Refine results, type a misspelling of a word visible in the list; then
    switch to Regex and type `\d{4}`. Expect dimmed non-matches.
12. Themes: open Settings from the popup's gear, switch Theme to Dark, check the results page and popup.
    Switch back.
13. Errors: open `chrome://extensions`, find Deep Search for Outlook, and report anything under Errors.

**If the results page shows 0 emails or wrong columns**
In the Outlook tab, press F12 → Console, paste the snippet from docs/TESTING.md ("If something doesn't
work"), run it, and include its output in your report with any personal names replaced by "PERSON".

**Report format**
- Environment: Outlook URL host, work or personal account, browser version, extension version (from
  chrome://extensions).
- A table: test #, result (pass/fail/partial/skipped), evidence (counts, times, short descriptions).
- Failures in detail: steps to reproduce, expected vs actual, screenshot reference.
- Anything confusing to a first-time user, quoted exactly as shown on screen.
- Your overall verdict: ready for wider testing, or blocked (and by what).

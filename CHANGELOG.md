# Changelog

## Unreleased
- Typos: words that mix letters and digits get their misspelled part fixed (`learn2trakc` is also searched as `learn2track`, `budgte2024` as `budget2024`); swapping the last two letters (`weight`/`weigth`, `length`/`lenght`) is now always among the typo variants tried, in both directions.
- Fix: when Outlook finds nothing for your words and silently lists a "corrected" search instead ("Showing results for learn to track. We didn't find any results for learn2trakc", also in French), those rows are no longer collected as results; the results page says what Outlook substituted.
- Support link (buymeacoffee.com/frheault) in the README, the Settings page and GitHub's Sponsor button. README: states that word variants (forms, roots, synonyms, typos) are built for you.

## 3.9.0
- Advanced form: a short note under Has attachment / Unread / Flagged / Important: tick only if sure, they can also be filtered after the search.
- Results page: new "Only show" toggles (Has attachment, Unread, Flagged, Important) that filter the results without searching again. When Outlook finds nothing with your filters and the search is retried as plain words (which ignores them), emails that don't match the filters in your search are now hidden, with a "Show N plain-word emails that aren't ..." toggle and a count in the summary. Importance is now read from Outlook's rows (best effort: English and French labels) and added, with Flagged, to the CSV export.
- Split by date: new Settings option for the period (years by default, or quarters, or months), and the setting now goes back the number of years chosen (it used to cover only the current calendar year when set to 1 year). Settings explain how it works and the ~1,000-result limit per search. Custom date ranges are capped at 121 searches, and are only sliced when the dates are plain AND-ed terms (no parentheses, OR or NOT around them).
- The 3-character minimum is now one rule for every way to start a search (popup, form, Outlook search box, right-click menu, Refresh/Retry): it counts the words you typed, not operators or field names, so `from:x` is refused and `from:bob` is fine; Chinese, Japanese and Korean words need 2.
- Release build: the debug logger line is removed deterministically, and a failed check now prints the offending lines. CI also gets a scheduled/manual full end-to-end workflow.

## 3.8.0
- Firefox: the results page no longer waits forever when the browser's storage does not answer or does not send change events: it shows an error after 5 s, or falls back to asking the background page for the job (polling every 0.4 s). The Firefox build is still untested in Firefox itself.
- Debug builds: the logger also works in Firefox (whose background is a page, not a service worker), saves the latest log a few seconds after the last entry so a stuck search still leaves a file, and logs what the results page sees. Every build now leaves unpacked folders under `dist/unpacked/` (`chrome`, `firefox`, and `-debug` variants) at fixed paths.
- Tests: the end-to-end suite has a timing hook (`timeScale`) and `E2E_TIMES` / `FULL_SPEED` switches; new `test:dock` and `test:all` scripts; mock rows now include avatar initials and "Externe" tags.
- Store listing: new 1280x800 screenshots with no real mail or account details (invented names and mail, or real captures edited to remove personal details); the listing text and `docs/STORE-LISTING.md` state exactly how each was made.
- Repository: the old multi-browser plan and the review prompts were removed from `docs/`.

## 3.7.0 (internal build, never published)
- Security hardening: the broad `tabs` permission is replaced by Outlook-only host permissions, an explicit extension-page CSP is set, the results page can only be framed by the Outlook sites, and the release build contains no debug logger and no `downloads` permission.
- Starting a new search cancels the one still running (its finished passes stay remembered; the pass it was in the middle of is not). Late results from a cancelled search are ignored.
- Emails can only be opened from the results once the search has finished (opening one drives the Outlook tab and would break a running search); rows are not clickable while searching, and only one email opens at a time.
- Closing the bottom panel while its search is running stops that search (finished passes stay remembered). The "Show Outlook to continue" button is no longer shown in the panel, since the panel lives in the Outlook tab itself.
- Fix: Stop in the Outlook banner now really stops. The banner no longer comes back (and stays stuck over the Deep search button) when Stop was clicked while the results list was being scrolled.
- Fix: the From and Subject columns are no longer shifted on rows that start with avatar initials or tags such as "Externe", "Non lu" or "Réduit".
- Opening the Deep Search form collapses the bottom results panel so it does not cover the form; the same search text saved with different options now shows once in "Matching past searches"; a search made only of filters says "No emails match these filters."
- Removed the per-row "open in a new tab / new window" buttons, which did not work reliably.
- Tip documented: set Outlook's own message preview to 2 lines (Settings > Mail > Layout) so Deep Search has more text to match.
- Release name: the package is now `deep-search-for-ms365`.
- 3.5.0 and 3.6.0 were internal builds that were never published: everything listed under them ships in 3.8.0.

## 3.6.0 and 3.5.0 (internal builds, never published)
- Scoring: new formula. Each term scores by match kind (exact, did-you-mean, other form, same root, part of word, typo) x where it appears (subject, sender, preview), plus bonuses for repeated words, matches in several fields and a subject that starts with the word. Words Outlook found only in the body are credited by how strict the pass was. Far fewer identical scores; ties are broken on the unrounded value.
- Results: previews are no longer cut to 2 lines, and a note explains that they are only Outlook's short excerpt, not the full email.
- Fix: running a search again after stopping it early no longer reopens the old, incomplete report; Refresh and Retry now ignore remembered results and search from scratch.
- Fix: a search that Outlook did not answer within 20 s is no longer remembered as "no results" (it could hide emails on the next run) and is labelled "Outlook didn't answer in time".
- Repeat searches are incremental: when a search was read to the end before, only mail received since that search ran (minus one day) is searched, and older results come from memory. Saved results show on the results page at once, before Outlook is ready, with a banner explaining it. Refresh searches everything.
- Settings > Appearance: width of the Deep Search window under Outlook's search bar (Narrow 420, Normal 540 (default), Wide 720). The toolbar popup is 750 px wide.
- The results page now opens in its own window (Settings > Appearance: window or tab). With the results tab in front, the Outlook tab was hidden and Chrome slowed it down, so Outlook's results appeared very late or not at all. The Outlook tab is also made the visible tab of its own window while it searches.
- Passes that found emails last time now run first (most results first); the rest keep their strict-to-loose order. Each email keeps the strictest pass that found it, and the progress list follows whatever order the passes ran in.
- Results can open as a panel docked at the bottom of the Outlook tab (Settings > Appearance > Results open in; the default). The Outlook tab stays the visible tab, so Chrome never slows it down; the panel can be dragged taller or shorter, collapsed, expanded, popped out into a window or closed, and collapses itself when you open an email. If the panel cannot load, a results window opens instead.
- Progress list: each pass now says "N new · M already found", "no results" or "skipped" instead of a bare "0 new emails".
- Fix: Refresh, Retry, "older mail" and saved searches now keep the Fuzzy matching setting (saved searches store it too).
- Must-have words, bare or typed in quotes (+"word"), are searched both quoted and unquoted, since Outlook handles bare words poorly.
- Fix: if Outlook never opens the search results, the search now reports an error instead of "No results".
- Fix: a search is submitted once (Enter, with the button as a fallback) and the button lookup stays inside the search box.
- Fix: the pass is labelled "Exact words" when nothing could be quoted.
- Fix: waits up to 12 s for Outlook's list on a cold tab; the direct "find this email" query is skipped for subjects with special characters.

## 3.4.0
- Security: encrypted past search history and saved searches locally with AES-GCM; removed plaintext `lastQuery` from `chrome.storage.local`; added message sender validation and regex ReDoS guards.
- Search history: live-filtered recent searches inside the Advanced form and Quick tab, sorted by most recently used; click to fill the form or use the quick-run button.
- Folder scope: added `All folders`, `Inbox only`, `Deleted / Archived`, and `User-created folders` filtering in the form and results toolbar.
- Tab management: deterministic search-ID deduplication focuses an existing results tab instead of opening duplicates; added Refresh button on the results page.
- Outlook tab feedback: added an active-search warning banner with a Stop button and a temporary magnifying glass favicon while searching (reverted on completion).
- Rate-limit pacing: added a 0.9-1.4 s jittered cooldown between search passes.
- Form layout: added `(AND)`, `(OR)`, and `("")` labels; moved `Include older mail` above `More options`; moved `Look in` inside `More options`; auto-swapped inverted custom dates.
- Results footer: added low-contrast bottom summary (`X results found over Y searches covering Z emails (U were cached) in W seconds`).
- Responsive layout across narrow/split-screen windows in popup, results page, options page, and Outlook panel.
- Removed dead `capture.js` script and fixed `report.js` watchdog interval and `background.js` write-queue cleanup.

## 3.3.0
- Repeat-search cache: instant earlier results, New badges, "Not found now"; HMAC-SHA-256 hashes on disk, row text in memory only.
- Results page: Sort by menu, Hits column, term toggle chips.
- Include older mail (quarter-by-quarter), code splitting, `*text` local filter, date parsing, plain-word fallback.
- Saved/recent searches, shared mailbox picker, CC/category/attachment name/importance fields.

## 3.1.0
- Fluent 2 UI, light/dark/system themes, Search tips popover, loading view.

## 3.0.0
- Multi-pass search (strictest first), spelling suggestion dictionary, streaming results table.

# Changelog

## 3.4.0
- Security: encrypted past search history and saved searches locally with AES-GCM; removed plaintext `lastQuery` from `chrome.storage.local`; added message sender validation and regex ReDoS guards.
- Search history: live-filtered recent searches inside the Advanced form and Quick tab, sorted by most recently used; click to fill the form or use the quick-run button.
- Folder scope: added `All folders`, `Inbox only`, `Deleted / Archived`, and `User-created folders` filtering in the form and results toolbar.
- Tab management: deterministic search-ID deduplication focuses an existing results tab instead of opening duplicates; added Refresh button on the results page.
- Outlook tab feedback: added an active-search warning banner with a Stop button and a temporary magnifying glass favicon while searching (reverted on completion).
- Rate-limit pacing: added a 0.9–1.4 s jittered cooldown between search passes.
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

# Changelog

## 4.0.5
- Outlook-native grouped cards: added a new default **Grouped cards** results layout with score-band, year, folder, and flat grouping (`Band` / `Year` / `Folder` / `Flat`), sender initials avatars, status badges (`Plain words`, `Earlier search`, `Related search`, `Not found now`), and live layout/grouping switching from Settings (with the classic **Compact table** layout retained as an option).
- Collapsible Quick-Peek & Filters popover: added a collapsible right-side **Quick-Peek** inspector (with score rationale, highlighted preview, and narrow-viewport top placement) and consolidated flag, folder, and `Score using` controls into a single **Filters** popover with active-filter chips.
- Bug fixes & polish: fixed `Group: Year` header ordering when sorting by `Oldest first`, prevented Filters popover from closing on term-chip clicks, prevented triple-open on double-click when Quick-Peek is closed, settled `selectedKey` before render so the inspected card/row highlights immediately, and ignored initial `<details>` `toggle` events so `Weaker matches` stays collapsed when stronger matches exist.

## 4.0.4
- AMO validation & DOM security: eliminated all 33 Firefox Add-on Developer Hub validation warnings (`0 errors, 0 warnings, 0 notices`) and added an `npm run lint:amo` (`addons-linter --warnings-as-errors`) gate in GitHub Actions CI.
- Pure DOM construction: replaced all 32 `innerHTML`/`outerHTML` assignments across `icons.js`, `form.js`, `popup.js`, `content.js`, and `report.js` with `createElement`/`createElementNS`, `textContent`, `replaceChildren`, and `replaceWith`; added `DeepScore.highlightNodes()` in `score.js` for safe DOM highlighting (benefiting Chrome, Edge, and Firefox alike).
- Firefox compatibility: kept `gecko.strict_min_version` at `140.0` (preserving Firefox ESR 140 support on desktop) and set `gecko_android.strict_min_version` to `142.0` in `scripts/build.sh` for `data_collection_permissions`.
- Search reliability & report fixes: awaited pending background `restoreList` at the start of `collect()` so rapid back-to-back searches can't overwrite Pass 0; fixed `runInOutlook()` `didMove()` and retry loop to detect "no results" and avoid 3 s stalls / duplicate Enter submissions; fixed `#steps` final status update in `finishDock()` and clamped folded notes count to prevent hidden `"-1 more notes ▾"` rendering. Added Microsoft Edge Add-ons badge to `README.md`.

## 4.0.3
- Light theme & live theme sync: fixed invisible Deep Search button in Outlook's light-mode search bar using ancestor surface-shade detection (`.m365ds-light`); live Light/Dark switches in Outlook Settings now immediately update the search-bar button, dropdown form, dock header, docked results iframe, and search banner without reloading.
- Advanced form & query engine: reorganized fields by strictness (`Must be exact`, `Must be similar`, `Could be present`) with descriptive placeholders and tooltips; merged `CC` and `BCC` into `To (CC/BCC)`; strict passes now `AND` all words first before relaxing `Could be present` words to `OR` (preserving `+must` relaxation even when fuzzy matching is off); fixed quote-aware comma/AND/OR clause splitting, `-(...)` / `+(...)` group syntax, multi-word negated people (`NOT (...)`), and `plainQuery()` deduplication.
- Scoring & French/English robustness: raised exact-phrase weight to `2×` with clear `(not shown)` indicator and missing-phrase penalty; added multi-alternative `OR` bonus; excluded `to:`/`cc:` from visible-text scoring; fixed French elisions (`d'Imagerie360`), apostrophe words & exclusions (`aujourd'hui`, `O'Brien`, `l'équipe`), accented French synonym scoring (`réunion` → `meeting`), French `-é`/`-ée` plurals, `NOT (a OR b)` exclusions, folder/date false exclusions in `hasExcluded`, and French Outlook date/UI patterns (`1er`, `juill.`, `14 h 05`, `Reçu le ... à ...`, `d'`, `Brouillon`/`Épinglé`).
- Reliability & Firefox fixes: fixed Firefox `Debug log` download (Blob URL fallback) and removed hardcoded subfolder; fixed Firefox docked Settings button (`openOptions` message fallback); prevented deferred plain-word fallback from poisoning repeat-search cache; scoped `isLoadingBusy()` to the message list; hardened `runInOutlook()` submit verification and `searchAndFindRow()` stale-list handling; fast-settle scroll end on short lists (`< 15` rows); CSV export now warns instead of exporting unfiltered rows when filters hide everything.

## 4.0.2
- Search passes & speed: merged the `Same root` stem pass into Pass 2 (`Word forms, roots and synonyms`) to save a round-trip per search; lowered duplicate-row early stop from 100 to 35 consecutive already-found emails (20 when Outlook's list did not change).
- Exclusions & highlighting: client-side `-exclude` filtering (`hasExcluded`) now hides matching rows on the results page using field-aware, word-prefix matching on top-level exclusions (respecting `-from:` and `-subject:` without false substring collisions); added distinct purple highlight styling (`k-part` / `--ds-hl-part`) and legend entry for part-of-word matches.
- Docked results UI: added a compact docked toolbar and auto-collapsing **Filters** drawer (`#filtersToggle`) on narrow/short viewports so 4–5 result rows stay visible above the fold; updated browser-neutral wording (`your browser` instead of `Chrome`) in Settings, report, and privacy policy.
- Query form & MV3 reliability: made `formToQuery()` quote-aware and stripped redundant leading `+`/`-` in `Must have`, `Any of`, and `Exclude`; persisted repeat-search `cacheCtx` in `chrome.storage.session` with a 20 s keepalive heartbeat during `waitWhileHidden()` so MV3 service-worker suspension cannot drop cache tracking mid-search; hardened dock `postMessage` origin/source checks.
- Packaging, Firefox & tests: bumped Firefox `strict_min_version` to `140.0` to match `data_collection_permissions`, fixed regex alternation precedence in `scripts/store-pack.sh`, fixed the stale placeholder selector in `tests/e2e.test.js`, fixed mis-spliced unit test blocks, and added marquee banner to `README.md`.

## 4.0.1
- Search & fallback: plain-word fallback now runs only after all structured passes return zero results (never on Pass 0 while looser filtered passes remain, and never on incremental cached runs with zero new mail); 0-result structured passes are cached properly and incremental passes preserve cached rows.
- Scoring & typos: plain-word fallback rows missing a `+must` term are properly penalized so they cannot outrank structured matches; dictionary suggestions no longer truncate compound/technical terms by 2+ trailing letters (e.g. `bundleseg` → `bundles`), and "Did you mean" only surfaces distance ≤ 1 corrections actually searched in Outlook.
- Performance & row opening: faster pass submission (single click when Outlook's Search button is present), faster unchanged-pass settling, shorter scroll-bottom wait, throttled DOM observer, ARIA/`textContent` polling (no full-page layout reflows), and up to 17× faster email opening by scrolling the already-loaded list first and building safe subject snippets for long/special-char subjects.
- Search form & favorites: `Must have` and `Exact phrase` now support commas (`AND`) and `OR`; starred **Saved searches** appear at the top of Outlook's search-bar `▾` menu with a clickable star tip explaining how to remove favorites; clicking **Deep search** when Outlook's search bar holds Deep Search's own compiled KQL opens the form instead of re-searching it.
- Results page & Settings: fixed `Score using` chip width jump on toggle and added an instant `?` tooltip; fixed plain-word mismatch count consistency when toggling `Only show` filters; hid `Include 0 found in attachments`; cleared stale `new results` pill on re-render and fixed `Stop` bottom-bar race condition; CSV export now exports only the currently filtered list; fixed Settings checkbox alignment and tightened descriptions.
- MV3 & reliability: fixed `recordHistory()` deduplication for searches with form flags, preserved `form` flags when running saved/recent searches from the popup, added MV3 service-worker restart fallback for tab-close cleanup, fixed `DSTheme.apply()` listener cleanup, and replaced automatic debug-build Save As popups with a manual **Debug log** button.

## 4.0.0
- Results page: a long subject with highlighted words no longer breaks into narrow columns, and highlighted words no longer get extra space around them.
- Results page: ticking "Show N plain-word emails" or "Include N found in attachments" no longer changes the line (the label kept switching between "Show" and "Showing", and the attachments box appeared and disappeared), so the options no longer jump to another line.
- The Outlook banner shows the right count during a step with a short list ("0 found" while the panel already showed 9).
- Fix: senders whose avatar shows first-and-last initials ("SB" for "Smith, Alex B") had the initials taken as the sender, the name as the subject, and the subject lost. Outlook's own avatar initials are now read from the row and skipped.
- Results page: the email count no longer wraps into a narrow column (the filter box shrinks first); "Include N found in attachments" no longer counts plain-word emails that are already hidden for not matching your filters. Search tips pop-over is wider and no longer cuts off long rows.
- Store screenshots and promo tiles are generated by `scripts/store-shots/` (the real extension on a stand-in mail page filled with invented people and emails).
- Attachments are detected from Outlook's own marker only (the row label "Has attachments" / "Comporte des pièces jointes", or its paperclip), not from the email text: an email saying "see the attached file" or "voir la pièce jointe" was taken for one with an attachment and its words shown as `word?` with a paperclip. The words-in-attachments check now also checks itself: if the text-only search misses an email whose preview shows the word, nothing is marked "In attachment" for that word.
- Looks like part of Outlook: the results dock is a rounded pane with a plain title row (no more two blue bars), the "Deep Search is using this tab" banner is a neutral card with a blue edge, and the dock, banner and form follow Outlook's own light or dark theme when the theme setting is "System".
- Results page: score colours in four bands (75+ green, 50 to 75 yellow, 25 to 50 orange, under 25 red); your own emails show **Me** as the sender (name read from Outlook's account button); "Count matches for" is now "Score using"; messages fold behind "more", weaker matches sit under a divider.
- Words in attachments: an email whose words don't show in its sender, subject or preview but that has an attachment is labelled **In attachment** (its words show as `word?` with a paperclip) instead of being hidden. After the search, one more search per word (your search AND `body:"word"`, which looks only at the email's text) confirms it: emails that don't come back have the word in the attachment and score as such (Outlook's `attachment:` only looks at file names). New "Include when found in attachment" box in the form's More options (ticked by default) and on the results page; a Settings switch turns the extra check off. Emails with neither a visible word nor an attachment are left out (listed under "hidden" in the count line).
- Scoring: a word that shows in the sender, subject or preview is proof; one that doesn't (now marked `word?`) only may be in the rest of the email, so it counts far less (0.35 → 0.12). Scores are multiplied by how many of your words show (0.7 to 1), get up to 6 points when the words sit close together, and pool a word's fields instead of keeping only the best one. "Weighted" and other -ed/-ing/-s endings count as another form of the word, not just the same root. An email showing all three words no longer ranks below one with a single word in its subject.
- Running the same search again no longer skips its first steps: Outlook keeps its address at `/mail/` while showing search results, so an open search (search tools or a filled search box) now counts as search mode.
- A later step that only returns emails earlier steps already found stops after 100 of them in a row instead of scrolling to the end (seen: 40 s for 0 new). Its line says "stopped early: only emails already found".
- When the search ends, Outlook is left on the step with the most emails instead of an empty "nothing found" list; opening a result clicks it as soon as it appears instead of waiting for Outlook's list to settle.
- Steps are numbered and listed in the order they run ("Step 1 of 5"), also in the Outlook banner.
- Plain-word retry: the note says it ignores From, To and other filters; emails whose sender doesn't match From are hidden behind the "Show N plain-word emails" toggle, and the note says To can't be checked.
- "Did you mean" is dropped (and no longer counted) once a result contains the word exactly as typed, such as a project name.
- Stopping says "Stopped after step N of M" with a "Finish the search" button, instead of "Search complete".
- The email count shows how many are left after the "Only show" filters. Emails found only by the typo step with none of the words visible are hidden by default.
- The limit note names the limit that was hit (yours, or Outlook's) and offers the quick "filters sent to Outlook" search before the slower split by date. The "Saved results" note says the whole mailbox is being searched again during a full search, and goes once Outlook has confirmed the saved emails.
- Reusing a finished search with other Has attachment / Unread / Flagged / Important choices ticks those boxes, and the page says it was shown again, with "Search Outlook again". Recent searches keep searches with different filters apart and show their filters.
- Has attachment / Unread / Flagged / Important in the Advanced form now filter the results instead of narrowing Outlook's search: the search runs wide, the results page opens with those boxes ticked, and unticking shows everything without searching again. When the search stopped at its collection limit and the filters hide emails, the page offers "Search again with the filters sent to Outlook". A Settings option sends them to Outlook's search as before (saved searches typed with `hasattachments:yes` etc. still work as before).
- Results page: Outlook's "offered results for X instead" note is shown only when nothing was found (it contradicted the "did you mean" result right above it). Emails that matched in Outlook but show none of your words anywhere are left out.
- Search tips pop-over: opens after a short hover (or keyboard focus) instead of the moment the cursor passes, so it no longer covers the form.
- Grey-out: the Outlook page dims as soon as you start a search from Outlook, not a second later (lifts by itself after 10 s if no search follows).
- The Outlook page is greyed out while a search runs, so clicks and typing can't disturb the search tab; Esc or the Stop button cancels it. It is lifted if the search goes quiet for 90 s, and can be turned off in Settings ("Grey out the Outlook page").
- Split by date is now skipped when it can't help: it only runs if an earlier search may have been cut short by Outlook's ~1,000-result limit (a pass that was not read to the end, or that returned about 900+ emails). A narrow search that finished cleanly no longer spends about 15 extra seconds re-running the same query once per year; the progress list says "not needed".
- Results page: filters already in your search (Has attachment, Unread, Flagged, Important) are marked "in your search" instead of looking unticked.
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

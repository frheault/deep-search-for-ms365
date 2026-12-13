# Architecture

Manifest V3, plain JavaScript, no runtime dependencies, no external network requests.

## Files (`extension/`)

| File | Context | Responsibility |
|---|---|---|
| `manifest.json` | Config | Permissions: `storage`, `contextMenus`, and Outlook-only `host_permissions` (no broad `tabs` or `downloads` permission); explicit MV3 CSP; `report.html` is web-accessible to the Outlook sites only (for the bottom panel) |
| `background.js` | Service worker | Job orchestration (one running search at a time: starting another cancels it; late progress from a cancelled job is dropped), opening the panel / window / tab, deterministic search-ID reuse, cache/history endpoints, opening an email only when no search is running |
| `query.js` | Shared | Query parser to KQL, word forms, stemmer, typo generator, passes, form serializer, folder classifier, search ID hash, regex/fuzzy matcher, date parser |
| `dict.js` | Service worker | ~50,000 English/French words by frequency for spelling suggestions |
| `cache.js` | Service worker | HMAC-SHA-256 repeat-search index on disk, AES-GCM encrypted search history/saved lists on disk, LRU row store in session memory |
| `content.js`, `content.css` | Outlook tab | Header buttons, shadow-DOM form panel, bottom results dock (shadow DOM host with an iframe of `report.html?embed=1`), active-search banner with Stop, temporary favicon, paced search execution, row/folder extraction (avatar initials and tags removed), Refine filter |
| `score.js` | Results page | Row scoring, hit highlighting, `*text` local filtering |
| `report.html/js/css` | Results page | Loading view, streaming table, folder filter, sorting, term toggles, Refresh, CSV export, bottom metrics footer. Runs standalone (window / tab) or embedded in the Outlook tab (`embed=1`), where it tells its parent to collapse, expand or close the dock |
| `popup.html/js`, `options.html/js`, `ui.css` | Extension pages | Toolbar popup (Advanced, Quick, Saved) and Settings |
| `form.js` | Popup, results, Outlook panel | Shared Advanced search form, live-filtered history strip, Search tips popover |
| `theme.js`, `icons.js` | All UI | Fluent 2 CSS tokens (light/dark/system) and SVG icons |
| `debug.js` | Debug builds only | Logger (search text, passes, counts, timings; never senders, subjects or previews) that saves `Downloads/deep-search-debug/*.txt`. Not in the source manifest: `build.sh --debug` adds it; release builds delete it |

## Search flow

```text
popup / Outlook button / context menu
  -> startJob({ raw, history, folder, form, force })        background.js
       |- compute deterministic searchId(raw, history, folder, mailbox)
       |- dock mode: an identical finished search is shown again in the dock (running ones are cancelled first);
       |    the form filters chosen this time are stored on it (form, formAt, reusedAt) and re-ticked
       |- recordHistory() -> AES-GCM encrypted hx.blob      cache.js
       |- buildPasses(raw, settings, { history })           query.js
       |- cancelRunningJobs(): the Outlook tab can only run one search
       |- cache.prepare(mailbox, passes) -> session rows + known keys
       |- open the results: dock in the Outlook tab (content.js builds it, waits for the frame's "ready");
       |    if it does not answer within 5 s, or the setting says so, a window or tab opens instead
       `- sendMessage(tabId, { type: "collect", passes })   content.js
            |- show banner (with Stop) + magnifying glass favicon
            |- for each pass (with 0.9-1.4 s jittered cooldown between passes):
            |    type KQL -> waitForResults -> scroll & extract rows (incl. folder)
            |    -> jobProgress { newRows } -> patchJob queue -> chrome.storage.session
            |    -> jobProgress { passDone } -> update stats + cache.recordPass   (only when a pass completes)
            `- finally: hide banner + restore Outlook favicon
report.js listens to chrome.storage.onChanged -> scores, filters by folder, renders table & footer
```

Cancelling (a newer search, **Stop**, or closing the dock): the job is marked cancelled, the content script stops (`cancelCollect`), the pass it was in the middle of is never cached, finished passes stay cached, and any later progress from that job is ignored. Rows only open in Outlook (`openResult`) when no job is running, because opening an email drives the same tab the search uses.

## Storage model

- **`chrome.storage.session` (RAM only, cleared when Chrome closes)**:
  - `job:<id>`: active and recent job state (max 5 jobs).
  - `r:<hk>`: extracted row metadata (sender, subject, preview, folder, date), LRU capped at 3,000 entries.
- **`chrome.storage.local` (disk)**:
  - `ix:<hmac>` / `cx:<hmac>`: HMAC-SHA-256 (72-bit truncated) pass and clause membership index (capped at 300/400 entries, 8 MB budget, TTL 7/30/90 days).
  - `hx.blob` / `sv.blob`: AES-GCM-256 encrypted past search history (max 50, pruned by TTL) and saved searches.
  - `dc.secret` / `dc.enc`: local random 256-bit keys for HMAC and AES-GCM.
  - `lastTab`: UI tab preference (`adv` / `quick` / `saved`).
- **`chrome.storage.sync`**: user preferences (theme, search passes, synonyms, limits, hosts).

## Security controls

- No `externally_connectable`; message handler verifies `sender.id === chrome.runtime.id`.
- All rendered email/query text is HTML-escaped before DOM insertion.
- CSV export prefixes cells starting with `=`, `+`, `-`, `@`, tab, or CR to prevent spreadsheet formula injection.
- Regex Refine mode rejects patterns over 200 characters or with nested quantifiers to prevent ReDoS.
- No email body, attachment content, or plaintext search query is written to disk.
- The bottom panel is the extension's own `report.html` in an iframe. Messages between the page and the iframe are checked against the extension's origin, and `report.html` is web-accessible to the Outlook hosts only.

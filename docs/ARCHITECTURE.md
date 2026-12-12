# Architecture

Manifest V3, plain JavaScript, no runtime dependencies, no external network requests.

## Files (`extension/`)

| File | Context | Responsibility |
|---|---|---|
| `manifest.json` | Config | Permissions: `storage`, `contextMenus`, and Outlook-only `host_permissions` (no broad `tabs` or `downloads` permission); explicit MV3 CSP |
| `background.js` | Service worker | Job orchestration, deterministic search-ID tab deduplication, cache/history endpoints, tab-close handling |
| `query.js` | Shared | Query parser to KQL, word forms, stemmer, typo generator, passes, form serializer, folder classifier, search ID hash, regex/fuzzy matcher, date parser |
| `dict.js` | Service worker | ~50,000 English/French words by frequency for spelling suggestions |
| `cache.js` | Service worker | HMAC-SHA-256 repeat-search index on disk, AES-GCM encrypted search history/saved lists on disk, LRU row store in session memory |
| `content.js`, `content.css` | Outlook tab | Header buttons, shadow-DOM panel, active-search warning banner, temporary favicon, paced search execution, row/folder extraction, Refine filter |
| `score.js` | Results page | Row scoring, hit highlighting, `*text` local filtering |
| `report.html/js/css` | Results page | Loading view, streaming table, folder filter, sorting, term toggles, Refresh, CSV export, bottom metrics footer |
| `popup.html/js`, `options.html/js`, `ui.css` | Extension pages | Toolbar popup (Advanced, Quick, Saved) and Settings |
| `form.js` | Popup, results, Outlook panel | Shared Advanced search form, live-filtered history strip, Search tips popover |
| `theme.js`, `icons.js` | All UI | Fluent 2 CSS tokens (light/dark/system) and SVG icons |

## Search flow

```text
popup / Outlook button / context menu
  -> startJob({ raw, history, folder, form, force })        background.js
       |- compute deterministic searchId(raw, history, folder, mailbox)
       |- if matching report.html?job=<id> tab exists and !force: focus it and return
       |- recordHistory() -> AES-GCM encrypted hx.blob      cache.js
       |- buildPasses(raw, settings, { history })           query.js
       |- open or reuse report.html?job=<id>
       |- find or open one Outlook tab
       |- cache.prepare(mailbox, passes) -> session rows + known keys
       `- sendMessage(tabId, { type: "collect", passes })   content.js
            |- show warning banner + magnifying glass favicon
            |- for each pass (with 0.9-1.4 s jittered cooldown between passes):
            |    type KQL -> waitForResults -> scroll & extract rows (incl. folder)
            |    -> jobProgress { newRows } -> patchJob queue -> chrome.storage.session
            |    -> jobProgress { passDone } -> update stats + cache.recordPass
            `- finally: hide banner + restore Outlook favicon
report.js listens to chrome.storage.onChanged -> scores, filters by folder, renders table & footer
```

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

# Testing

## Automated tests

```bash
npm test            # unit tests (query parser, passes, dates, folders, search ID, regex guard, scoring, row text cleanup)
npm run test:e2e    # Playwright tests loading the unpacked extension against tests/mock-outlook.html (about 10 min)
npm run test:dock   # bottom panel, cancel on new search, close stops the search, Stop, emails open only after the search, frame fallback
npm run test:all    # all of the above
```

Useful switches for `test:e2e`: `E2E_TIMES=1` prints how long each search took; `FULL_SPEED=1` keeps the extension's real built-in pauses (by default a test hook, `storage.local.timeScale`, shortens them; run once with `FULL_SPEED=1` before a release). `EXT_DIR=<folder>` tests another folder, for example an unzipped release build: `EXT_DIR=/path/to/unzipped npm run test:e2e`. Run the release build too: it must pass the "no plaintext on disk" checks, which the source folder passes only because the debug log is left out of that scan.

## Manual checklist (real Outlook on the web)

Use a mailbox with at least a few hundred emails. Optionally disable **Settings -> Search -> Show top most relevant results** in Outlook so lists return in date order.

| # | Action | Expected |
|---|---|---|
| 1 | Click the extension icon in Chrome's toolbar | Popup opens below the icon on **Advanced** (does not open a tab immediately). |
| 2 | Inspect form labels and layout | `Must have (AND)`, `Any of (OR)`, `Exact phrase ("")`; `Split by date` above `More options`; `Look in` inside `More options`. |
| 3 | Run a search for a known word | A results panel opens at the bottom of the Outlook tab; the Outlook tab shows the active-search banner + magnifying glass favicon until done. |
| 4 | Submit the exact same search again after it finished | The finished results show again at once; **Refresh** re-runs it from scratch. |
| 5 | Click **Stop** on the Outlook banner mid-search, then wait 10 s | Stops remaining passes, the banner stays gone (it must not come back), favicon restored, collected results kept. |
| 6 | Check bottom of results page after completion | Low-contrast footer shows `X results found over Y searches covering Z emails (U were cached) in W seconds`. |
| 7 | Switch **Folders** filter (`Inbox only`, `Deleted / Archived`, `User-created folders`, `All folders`) | Table updates client-side to match the selected scope. |
| 8 | Open popup and start typing in a field | Recent searches list live-filters by entered terms, sorted by most recently used; click fills form; icon button runs directly. |
| 9 | Check **From**, **Subject**, **Date** (include rows with avatar initials or an "Externe" tag), then click a row after the search ends | Metadata matches Outlook; clicking opens that email in the Outlook tab and the panel collapses. Rows are not clickable while searching. |
| 10 | Test typos (`bugdet`), plurals (`invoices`), codes (`INV-2024-0457`), `*substring`, inverted custom dates | Spelling suggestion appears, variants match, inverted dates auto-swap. |
| 11 | Resize Chrome window to narrow split-screen (e.g. 500 px wide) | Popup, form, results table, and Settings remain usable without broken overlaps. |
| 10b | Start a second search while the first runs | The first is cancelled; the second finishes normally. |
| 10c | Close the panel (X) while a search runs | The search stops and the banner disappears. |
| 10d | Open the Deep Search form with the panel open | The panel collapses so it does not cover the form. |
| 10e | Run a search, then run it again from Recent searches with **Has attachment** ticked | Results show again at once, with Has attachment ticked and "Shown again from your search at …". |
| 10f | Run the same search twice in a row | The second run does not report "skipped: Outlook showed no results page". |
| 10g | Search with From set to someone who never wrote the words | "No email matched everything…" note; plain-word emails from other senders are hidden behind the Show toggle. |
| 12 | Settings -> **Forget everything now** | Cache/history counts drop to 0; `chrome.storage.local` has no plaintext queries or email text. |

## Diagnostics

If Outlook's DOM changes and results stop loading, open DevTools (`F12` -> Console) on the Outlook tab after running a normal search and run:

```js
copy(JSON.stringify({url: location.href,
 search: [...document.querySelectorAll("input")].filter(i=>i.offsetParent).map(i=>({id:i.id,aria:i.getAttribute("aria-label"),ph:i.placeholder})).slice(0,5),
 rows: ["[role='listbox'] [role='option']","[data-convid]","[role='grid'] [role='row']","[role='option']"].map(s=>[s,document.querySelectorAll(s).length]),
 sample: [...document.querySelectorAll("[role='option']")].slice(0,2).map(r=>({attrs:[...r.attributes].map(a=>a.name).join(" "),
   titles:[...r.querySelectorAll("[title]")].map(t=>t.title).slice(0,3), text:(r.innerText||"").slice(0,200)}))}, null, 1))
```

Remove private text before sharing. Check extension errors at `chrome://extensions` -> **Errors**.

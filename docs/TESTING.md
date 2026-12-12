# Testing

## Automated tests

```bash
npm test            # unit tests (query parser, passes, dates, folders, search ID, regex guard, scoring)
npm run test:e2e    # Playwright tests loading the unpacked extension against tests/mock-outlook.html
```

## Manual checklist (real Outlook on the web)

Use a mailbox with at least a few hundred emails. Optionally disable **Settings -> Search -> Show top most relevant results** in Outlook so lists return in date order.

| # | Action | Expected |
|---|---|---|
| 1 | Click the extension icon in Chrome's toolbar | Popup opens below the icon on **Advanced** (does not open a tab immediately). |
| 2 | Inspect form labels and layout | `Must have (AND)`, `Any of (OR)`, `Exact phrase ("")`; `Include older mail` above `More options`; `Look in` inside `More options`. |
| 3 | Run a search for a known word | Opens a new results tab with magnifying glass favicon; Outlook tab shows active-search warning banner + magnifying glass favicon until done. |
| 4 | Submit the exact same search again | Focuses the existing results tab instead of opening a duplicate. Clicking **Refresh** re-runs it. |
| 5 | Click **Stop** on the Outlook warning banner mid-search | Stops remaining passes, hides banner, restores Outlook favicon, keeps collected results. |
| 6 | Check bottom of results page after completion | Low-contrast footer shows `X results found over Y searches covering Z emails (U were cached) in W seconds`. |
| 7 | Switch **Folders** filter (`Inbox only`, `Deleted / Archived`, `User-created folders`, `All folders`) | Table updates client-side to match the selected scope. |
| 8 | Open popup and start typing in a field | Recent searches list live-filters by entered terms, sorted by most recently used; click fills form; icon button runs directly. |
| 9 | Check **From**, **Subject**, **Date**, and click a row | Metadata matches Outlook; clicking a row focuses Outlook and opens that email. |
| 10 | Test typos (`bugdet`), plurals (`invoices`), codes (`INV-2024-0457`), `*substring`, inverted custom dates | Spelling suggestion appears, variants match, inverted dates auto-swap. |
| 11 | Resize Chrome window to narrow split-screen (e.g. 500 px wide) | Popup, form, results table, and Settings remain usable without broken overlaps. |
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

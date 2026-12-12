# Usage

## Starting a search

- **Toolbar icon** (or `Alt+Shift+F`): opens the popup below the icon on the **Advanced** tab. Fill fields and click **Deep search** to open the results tab. Submitting an identical search that is already open focuses the existing results tab.
- **Inside Outlook**: type in Outlook's search bar and click **Deep search** (`Alt+Shift+D`), or click the dropdown arrow for the Advanced form and Refine tool.
- **Context menu**: select text on any page, right-click, and choose **Deep search Outlook**.

While a search runs, the Outlook tab displays a status banner with a **Stop** button and a temporary magnifying glass favicon. Both revert automatically when the search finishes.

## Advanced form

| Field | Behavior |
|---|---|
| Must have `(AND)` | Every word must appear (including word forms) |
| Any of `(OR)` | At least one word must appear |
| Exact phrase `("")` | Words must appear together verbatim |
| Exclude | Excludes emails containing these words |
| From / To | `alice, bob` (either), `alice AND bob` (both), `-name` (exclude) |
| Folders | All folders, Inbox only, Deleted / Archived, or User-created folders |
| Date | Presets or custom date range (inverted dates swap automatically) |
| Checkboxes | Has attachment, Unread, Flagged, Important |
| Include older mail | Searches quarter by quarter to get past Outlook's ~1,000-result cap |
| More options | `Look in` (Anywhere, Subject only, Body only), `CC`, `Category`, `Attachment name` |

As you type in the form, the **Recent searches** strip live-filters your encrypted past searches (sorted by most recently used). Click an entry to populate the form, or click its search icon to run it immediately.

## Search syntax (Quick tab or Outlook box)

- `budget report` — both words, any form
- `+budget report` — `budget` required, `report` optional
- `q3 OR q4`, `(q3 OR q4) budget`, `-draft` / `NOT draft`, `"annual review"`
- `budg*` (prefix), `*w65` (substring filtered on results page), `INV-2024-0457` (also searched by parts)
- Fields: `subject:`, `body:`, `from:`, `to:`, `cc:`, `received:"last week"`, `received>=2026-01-01`, `hasattachments:yes`, `isread:no`, `isflagged:yes`, `importance:high`, `category:Finance`, `attachment:report.xlsx`

## Results page

- **Folders** and **Sort by** dropdowns filter and sort without re-running the search.
- **Filter results** (`/`) performs fuzzy filtering; **Count matches for** toggles individual terms off/on to rescore.
- **Refresh** forces a fresh re-run in the same tab; **Save search** pins the query; **Export** downloads a CSV.
- Click any row (or press `Enter`) to focus Outlook and open that email.
- The muted footer at the bottom reports `X results found over Y searches covering Z emails (U were cached) in W seconds`.

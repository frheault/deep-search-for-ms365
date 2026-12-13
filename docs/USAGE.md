# Usage

## Starting a search

- **Toolbar icon** (or `Alt+Shift+F`): opens the popup below the icon on the **Advanced** tab. Fill fields and click **Deep search**; the results open in the panel at the bottom of your Outlook tab (see Results page).
- **Inside Outlook**: type in Outlook's search bar and click **Deep search** (`Alt+Shift+D`), or click the dropdown arrow for the Advanced form and Refine tool.
- **Context menu**: select text on any page, right-click, and choose **Deep search Outlook**.

While a search runs, the Outlook tab displays a status banner with a **Stop** button and a temporary magnifying glass favicon. Both revert automatically when the search finishes. Only one search runs at a time: starting another search, or closing the results panel, cancels the running one (what it had already finished stays remembered).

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
| Split by date | Outlook returns at most ~1,000 results per search. This runs one search per year (default), quarter or month, each with its own ~1,000 limit, and merges the results. Period and how far back are set in Settings; pick a shorter period if one period still has 1,000+ hits |
| More options | `Look in` (Anywhere, Subject only, Body only), `CC`, `Category`, `Attachment name` |

As you type in the form, the **Recent searches** strip live-filters your encrypted past searches (sorted by most recently used). Click an entry to populate the form, or click its search icon to run it immediately.

## Search syntax (Quick tab or Outlook box)

- `budget report`: both words, any form
- `+budget report`: `budget` required, `report` optional
- `q3 OR q4`, `(q3 OR q4) budget`, `-draft` / `NOT draft`, `"annual review"`
- `budg*` (prefix), `*w65` (substring filtered on results page), `INV-2024-0457` (also searched by parts)
- Fields: `subject:`, `body:`, `from:`, `to:`, `cc:`, `received:"last week"`, `received>=2026-01-01`, `hasattachments:yes`, `isread:no`, `isflagged:yes`, `importance:high`, `category:Finance`, `attachment:report.xlsx`

## Results page

Tip: Outlook's own layout setting (Settings > Mail > Layout) can show the preview on 2 lines instead of 1. Deep Search reads the preview Outlook shows, so 2 lines gives it more text to match and score.

By default the results open as a panel at the bottom of the Outlook tab: drag its top edge to resize, use the buttons for collapse, taller/shorter, open in a window, and close (closing stops a search that is still running). It collapses by itself when you open an email or the Deep Search form. Settings > Appearance > "Results open in" switches to a window or a tab.

- **Folders** and **Sort by** dropdowns filter and sort without re-running the search.
- **Filter results** (`/`) performs fuzzy filtering; **Count matches for** toggles individual terms off/on to rescore.
- **Refresh** forces a fresh re-run in the same place; **Save search** pins the query; **Export** downloads a CSV.
- Each row shows the full preview Outlook gave us, which is only its short excerpt (about 200 characters) and not the whole email.
- Once the search has finished, click any row (or press `Enter`) to focus Outlook and open that email. While a search is running rows are not clickable, because opening an email would disturb the search in the Outlook tab.
- The muted footer at the bottom reports `X results found over Y searches covering Z emails (U were cached) in W seconds`.

## How results are scored

Each email gets a score from 0 to 100. Every search word (or group of `OR` alternatives) is scored from 0 to 1, then the scores are averaged, so an email matching all your words beats one matching a single word.

- **Match kind**: exact word 1.0, did-you-mean spelling 0.95, other form (plural, synonym) 0.8, same root 0.6, part of a word 0.5, typo 0.45.
- **Where it was seen**: subject 1.0, sender 0.75, preview 0.6. The best field counts.
- **Bonuses** (up to 10% of a word's score): repeated occurrences, matches in several fields, and a subject that starts with the word.
- **Body-only matches**: Outlook also searches full bodies, which the extension cannot read. A word Outlook found but that is not visible is credited 0.35 times how strict the pass was (exact 1.0, forms 0.8, root 0.6, typos 0.45, any-word 0.15).
- **Penalties**: excluded (`-`) words shown in the email, a required word missing in an any-word pass, and emails found only by the plain-word retry.

An exact word in the subject scores 90; the rest comes from the bonuses. Switching a term off under **Count matches for** rescores without searching again.

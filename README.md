# Deep Search for Outlook

Chrome, Edge and Firefox extension for searching Outlook on the web (Microsoft 365 work/school accounts and Outlook.com).

Outlook search requires exact prefixes, prioritizes "Top results" over date order, and caps results near 1,000 per query. This extension runs a sequence of paced searches in your open Outlook tab (strictest pass first) and displays combined, scored results in a dedicated tab. Everything runs locally in your browser with no external server.

> Not affiliated with or endorsed by Microsoft. Outlook and Microsoft 365 are trademarks of Microsoft Corporation.

## Features

- **Advanced form and syntax**: `Must have (AND)`, `Any of (OR)`, `Exact phrase ("")`, `Exclude`, `From`, `To`, `Folders`, `Date`, checkboxes (`Has attachment`, `Unread`, `Flagged`, `Important`), `Include older mail`, and `More options` (`Look in`, `CC`, `Category`, `Attachment name`).
- **Folder filtering**: filter results to All folders, Inbox only, Deleted / Archived, or User-created folders.
- **Typo and word-form handling**: ~50,000-word English/French dictionary for spelling suggestions, plural/singular forms, root prefixes, custom synonyms, code splitting (`INV-2024-0457`), and client-side substring filtering (`*w65`).
- **Older mail**: splits searches quarter by quarter to work past Outlook's per-search cap.
- **Live-filtered search history**: past searches are encrypted locally (AES-GCM), sorted by most recently used, and filtered as you type in form fields.
- **Tab deduplication and indicators**: identical searches focus the existing results tab instead of opening duplicates. While searching, the Outlook tab shows a status banner with a Stop button and a temporary magnifying glass favicon.
- **Results panel**: results open as a resizable panel at the bottom of the Outlook tab (or in a window or tab, as you choose in Settings), so Outlook stays visible while it searches.
- **Ranked results**: a 0-100 score per email built from match kind (exact, did-you-mean, other form, same root, part of a word, typo), where the word appears (subject, sender, preview) and how often. See [Scoring](docs/USAGE.md#how-results-are-scored).
- **Fuzzy matching toggle**: turn off typo, synonym and word-form passes for an exact-only search; Refresh, Retry and saved searches keep the setting.
- **Results table**: sortable by score, date, hits, sender, subject, or pass; term toggles; fuzzy filter; CSV export with formula-injection escaping; bottom summary line (`X results found over Y searches covering Z emails (U were cached) in W seconds`).

## Local installation

1. Open `chrome://extensions` (or `edge://extensions`) and enable **Developer mode**.
2. Click **Load unpacked** and select the `extension` folder (or the unzipped `dist/deep-search-for-ms365-<version>.zip`). Firefox: see [docs/DEPLOY.md](docs/DEPLOY.md#4-firefox-local-testing-and-amo).
3. Open Outlook on the web, pin the extension icon, click it to open the search popup, and run a search.

See [docs/USAGE.md](docs/USAGE.md), [docs/TESTING.md](docs/TESTING.md), [docs/DEPLOY.md](docs/DEPLOY.md), and [docs/PRIVACY.md](docs/PRIVACY.md).

## Development

Requires Node.js 18+.

```bash
npm install                 # dev dependency: Playwright
npm test                    # unit tests (~1 s)
npm run test:e2e            # end-to-end tests against mock Outlook
npm run build               # builds dist/deep-search-for-ms365-<version>.zip and -firefox.zip
```

No build step is needed for development. Edit files in `extension/`, reload the extension in `chrome://extensions`, and reload your Outlook tab.

## Known limits

- Reads Outlook's visible result list DOM. If Microsoft changes that markup, selectors in `extension/content.js` may need updating (see [docs/TESTING.md](docs/TESTING.md#diagnostics)).
- **Tip: show more of each email.** Outlook has its own layout setting for the message preview (Settings → Mail → Layout; wording varies by version): set it to 2 lines instead of 1. Deep Search reads the preview text Outlook shows in its list, so a longer preview gives it more text to match and score, which can surface more results.
- Previews show only the excerpt (about 200 characters) Outlook provides in its result list, never the full email body; open the email in Outlook to read it all.
- Scores use sender, subject, and preview text. Outlook also matches full message bodies and attachments, which the extension does not open or read; a word found only there is credited by how strict the pass that found it was, so body-only matches score lower than visible ones.
- Search boxes and buttons are found by English and French labels; other Outlook languages may need selector updates.
- Folder filtering runs client-side on the folder label exposed by each Outlook result row.

## License

MIT. See [LICENSE](LICENSE) and [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

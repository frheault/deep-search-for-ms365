# Store Listing (Chrome Web Store / Edge Add-ons)

**Version:** 3.9.0 (`dist/deep-search-for-ms365-3.9.0.zip`; Firefox: `dist/deep-search-for-ms365-3.9.0-firefox.zip`)

**Name:** Deep Search for Outlook
**Category:** Productivity
**Language:** English (supports English and French search terms)

## Short description (max 132 characters)
Typo-tolerant, multi-pass search for Outlook on the web with folder filtering, ranked results, and local encrypted history.

## Detailed description
Outlook on the web requires exact word prefixes, prioritizes "Top results" over date order, and caps search results near 1,000 emails. Deep Search for Outlook runs paced, multi-pass searches in your open Outlook tab and compiles ranked results in a panel at the bottom of that tab.

Search features:
- Advanced form with Must have (AND), Any of (OR), Exact phrase (""), Exclude, From, To, Folders, Date range, attachment/status filters, Split by date (one search per year, quarter or month, to get past Outlook's ~1,000-result limit), and More options (Look in, CC, Category, Attachment name).
- Folder scope filtering: All folders, Inbox only, Deleted / Archived, or User-created folders.
- Spelling suggestions (~50,000 English and French words), plural/singular forms, root prefixes, custom synonyms, code splitting (INV-2024-0457), and substring filtering (*w65).
- Fuzzy matching toggle: switch off typo, synonym and word-form passes for exact-only searches.
- Live-filtered past search history sorted by most recently used.
- One search at a time: starting a new search, or closing the results panel, cancels the one still running; repeating a finished search shows it again.
- Results panel docked at the bottom of the Outlook tab (resizable, collapsible), or a separate window or tab. Emails open from the results once the search has finished.
- Visual indicators: active-search banner with a Stop button and temporary magnifying glass favicon on the Outlook tab while collecting results.

Results page:
- Ranked table with highlighted matches, word hit counts, and pass labels. Scores (0-100) weigh exact vs similar words, subject vs sender vs preview, and how often a word appears.
- Sort by score, date, hits, sender, subject, or pass; toggle search terms on/off; fuzzy filter; export to CSV; click a row, once the search has finished, to open the email in Outlook.
- Bottom summary showing results count, searches run, emails covered, cached count, and elapsed time.

Privacy and local storage:
- Runs entirely in your browser with no external servers, accounts, or analytics.
- Email text is kept in memory only (chrome.storage.session) and cleared when Chrome closes.
- Disk storage holds only HMAC-SHA-256 repeat-search hashes and AES-GCM encrypted search history/saved queries, with configurable retention (7/30/90 days) and one-click erase in Settings.

Previews are the short excerpt Outlook shows in its own result list (about 200 characters), not the full email; click a result to open the whole message in Outlook.

Tip: in Outlook's own layout settings (Settings > Mail > Layout), set the message preview to 2 lines instead of 1. Deep Search reads the preview Outlook shows, so a longer preview gives it more text to match and can surface more results.

Works with Microsoft 365 work/school accounts, shared mailboxes, and Outlook.com. Light and dark themes.

About the screenshots: the screenshots are illustrative, not captures of anyone's mailbox. The extension's own panels (1, 4 and 5) were produced by running the real extension against a test page that imitates Outlook on the web and is filled with invented emails and names. Screenshots 2 and 3 are real captures of the extension that were edited to remove personal details: the browser window frame was cropped away, and the search text, the mailbox name and the profile picture were replaced with invented ones. Screenshot 5 is cropped to the popup. Screenshot 1 also uses the top strip of a real Outlook window (search box and ribbon) with its search text and profile picture replaced. Names, subjects, previews and dates shown in results are invented, and the scores and highlighting are what the extension really computes. No screenshot has been altered to change what the extension does or shows.

Not affiliated with or endorsed by Microsoft. Outlook and Microsoft 365 are trademarks of Microsoft Corporation.

## What's new in 3.9.0 (release notes field)
- Split by date: choose years (default), quarters or months in Settings; it now goes back the full number of years. Works around Outlook's ~1,000-result limit per search.
- New "Only show" filters on the results page: Has attachment, Unread, Flagged, Important. Emails found by a plain-word retry that don't match the filters in your search are hidden, with a toggle to show them.
- One minimum-length rule (3 characters) for every way to start a search.

## What's new in 3.8.0 (previous release notes)
- Firefox build: the results panel shows an error, or recovers, instead of hanging when the browser's storage does not answer.
- Results open in a resizable panel at the bottom of the Outlook tab (or a window or tab, your choice in Settings), so Outlook stays visible while it searches.
- One search at a time: a new search, or closing the panel, cancels the running one. Stop now really stops. Emails open from the results once the search has finished.
- Repeat searches only look at mail received since the last search; passes most likely to find results run first.
- New scoring: ranks by match kind, where the word appears, and how often, so far fewer results share the same score.
- Fixed From and Subject columns shifted on rows with avatar initials or "External" tags.
- Refresh, Retry and saved searches keep the Fuzzy matching setting; must-have words are searched both quoted and unquoted.
- Tighter permissions: no broad tabs access, Outlook sites only.
- Tip: set Outlook's own message preview to 2 lines (Settings > Mail > Layout) to give Deep Search more text to match.

## Screenshots: how they were made
Five 1280x800 images in `docs/screenshots/`. None contains real mail content, real names or the owner's account details. The listing text says so (see "About the screenshots" above); this table is the detailed record.

| File | What it is | Method |
|---|---|---|
| `1-results-in-outlook.png` | Results panel docked at the bottom of Outlook (dark theme) | The panel is the real extension, run in Chromium against `tests/mock-outlook.html` filled with invented emails (names such as Marie Tremblay and Bob Martin), captured at 1920x1200 and scaled to 1280x800. The top strip (Outlook search box and ribbon, 135 px) is cropped from a real screenshot of Outlook on the web; its search text was retyped with an invented query and the profile picture was replaced by neutral initials ("AM"). |
| `2-searching-dark.png` | The loading card while a search runs | Real capture of the extension's results page. The browser window frame (tabs, bookmarks, profile, taskbar) was cropped away; the query text and its chip were retyped as `+budget`. Step labels and progress bar are as the extension drew them. |
| `3-toolbar-popup.png` | The toolbar popup open over Outlook | Real capture. The browser frame was cropped, the bookmarks bar was painted over, the mailbox name in the popup was replaced with "Courriel - Alex Morgan" and the profile picture with neutral initials. Outlook's mail list is outside the crop. |
| `4-results-light.png` | Results in a window, light theme | Generated by the automated tests (`npm run test:e2e`) from the invented-mail test page. Not edited. |
| `5-search-tips.png` | The search tips shown in the popup | Generated from the extension on the test page, then cropped to the popup alone and centred on a plain background (the surrounding test page, with its invented mail list, was removed). The popup's content is not edited. |

The two promo tiles in `docs/promo/` (440x280 and 1400x560) are designed graphics: the extension icon, text, and a crop of screenshot 1's results table (invented mail only).

Editing was done on copies with Python and Pillow (text redrawn on sampled background colours); the originals were never modified or published. Each image was inspected at full size after editing to confirm no real name, address, subject, preview, tab title, bookmark, avatar or clock remained.

## Single purpose
Runs expanded searches in the user's Outlook on the web tab and displays combined, scored results in a results panel, window or tab.

## Permission justifications
- **Host permissions (`outlook.office.com`, `outlook.office365.com`, `outlook.cloud.microsoft`, `outlook.live.com`)**: inject search controls, find the user's open Outlook tab, show the results panel inside it, and run user-initiated searches there. No broad browsing-history (`tabs`) access is requested.
- **`storage`**: store user settings, encrypted search history/saved queries, hashed repeat-search index, and in-memory session results.
- **`contextMenus`**: provide "Deep search Outlook" on selected text.

## Data usage
- Collects: Website content (sender, subject, date, preview snippet, and folder label from Outlook's result list), processed locally only.
- Not sold, not transferred to third parties, not used for advertising or creditworthiness.
- No remote code.

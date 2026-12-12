# Privacy Policy: Deep Search for Outlook

_Last updated: December 2026_

Deep Search for Outlook runs locally in your browser. It has no backend server, no user account, and no analytics or telemetry. Data is never transmitted to the developer or any third party.

## Data accessed

When you run a search, the extension enters your query into Outlook on the web in your signed-in tab and reads the visible result list: sender, subject, date, preview snippet, folder label, and unread/flagged/attachment indicators. It does not open full email bodies, download attachments, or read passwords or auth tokens.

## Local storage and retention

| Data | Storage area | Protection | Retention |
|---|---|---|---|
| Current search results (sender, subject, date, preview, folder) | `chrome.storage.session` (RAM) | Memory only | Cleared when Chrome closes (max 5 searches) |
| Recently seen email rows for instant repeats | `chrome.storage.session` (RAM) | Memory only | Cleared when Chrome closes (max 3,000 rows) |
| Repeat-search index (email IDs and query parts) | `chrome.storage.local` (disk) | Keyed HMAC-SHA-256 hashes (no plaintext) | 7, 30, or 90 days (configurable) or until cleared |
| Past search history and saved searches | `chrome.storage.local` (disk) | AES-GCM-256 encrypted with a local key | History expires after 7/30/90 days; saved until removed |
| Local crypto keys (`dc.secret`, `dc.enc`) | `chrome.storage.local` (disk) | Random 256-bit keys | Rotated/erased when you click **Forget everything now** |
| Extension settings (theme, options, synonyms) | `chrome.storage.sync` | Chrome profile sync | Until changed or uninstalled |

**Clearing data:** Chrome's "Clear browsing data" dialog does not clear extension `chrome.storage.local` data. To erase local cache and search history at any time, open extension **Settings -> Speed and privacy -> Forget everything now**, or uninstall the extension.

## Permissions

- **Host permissions (`outlook.office.com`, `outlook.office365.com`, `outlook.cloud.microsoft`, `outlook.live.com`)**: inject search controls and execute searches in your Outlook tab.
- **`tabs`**: locate your Outlook tab, open or focus the results tab, and focus Outlook when opening an email.
- **`storage`**: save settings, encrypted history/saved searches, hashed repeat index, and in-memory results.
- **`contextMenus`**: add "Deep search Outlook" to the text selection context menu.

## Contact

[your email address here]

Not affiliated with or endorsed by Microsoft. Outlook and Microsoft 365 are trademarks of Microsoft Corporation.

# Store submission brief (Chrome Web Store, Firefox Add-ons)

For a person or a browser agent filling in the two store dashboards. Everything needed is in this folder:
`packages/` (the two zips to upload, plus a source zip), `listing/` (texts to paste), `assets/` (icon, screenshots).

**Do not click the final Submit / Publish button in either dashboard, and do not pay or enter payment details, until the owner of the account says so.** Stop at the page that has the submit button and report what is filled in. Use only the details already in the signed-in account (never type a personal email address or phone number into a public field; leave optional contact fields empty). If a sign-in, two-factor or captcha step appears, stop and ask.

Name: **Deep Search for Outlook** · Version: **{{VERSION}}** · License: MIT · Not affiliated with Microsoft.

## What the extension is (for any free-text question)
Runs several paced searches in the user's own open Outlook on the web tab (outlook.office.com, outlook.office365.com, outlook.cloud.microsoft, outlook.live.com), then shows the combined, scored results in a panel at the bottom of that tab. Typo-tolerant, English and French. Everything runs locally: no server, no account, no analytics, no remote code, nothing is sent anywhere.

## Needed from the owner before submitting (do not invent these)
- Privacy policy address: now public, https://github.com/frheault/deep-search-for-ms365/blob/main/docs/PRIVACY.md (use it unless the owner gives another).
- Test access for reviewers: the extension only works in a signed-in Outlook mailbox, so reviewers need either a test account or an explanation. Ask the owner what to put in the "test instructions" / "notes for reviewers" boxes (a draft is below).
- Firefox only: the add-on ID `deep-search-for-ms365@local.extension` is set in the Firefox package and cannot be changed after the first upload to addons.mozilla.org. Confirm with the owner that it is acceptable.

## 1. Chrome Web Store (Developer Dashboard) — also used for Microsoft Edge Add-ons
The owner already has a draft item. Tab-by-tab values, including promo tiles and URLs, are in `CHROME-DASHBOARD.md` in this folder; use it first, the table below is the summary.
Upload `packages/deep-search-for-ms365-{{VERSION}}.zip` (manifest.json at the zip root; do not unzip it).

| Field | Value |
|---|---|
| Name | Deep Search for Outlook |
| Summary (max 132) | Typo-tolerant, multi-pass search for Outlook on the web with folder filtering, ranked results, and local encrypted history. |
| Description | contents of `listing/description.txt` |
| Category | Productivity |
| Language | English |
| Icon | `assets/icon128.png` |
| Screenshots (1280x800) | the five files in `assets/screenshots/`, in numeric order. If the dashboard has a caption or notes field, say how they were made, using the paragraph "About the screenshots" at the end of `listing/description.txt` |
| Single purpose | Runs expanded searches in the user's Outlook on the web tab and displays combined, scored results in a results panel, window or tab. |
| Host permissions justification | Inject the search buttons, find the user's open Outlook tab, show the results panel inside it, and run user-initiated searches there. Limited to the four Outlook web addresses; no broad browsing-history (`tabs`) access is requested. |
| `storage` justification | Save settings, the encrypted search history and saved searches, the hashed repeat-search index, and in-memory results. |
| `contextMenus` justification | Adds "Deep search Outlook" to the right-click menu on selected text. |
| Remote code | No. |
| Data usage | Tick **Website content** (the visible Outlook result list: sender, subject, date, preview, folder, processed locally only). Tick nothing else. Tick all three certifications (not sold, not used for unrelated purposes, not used for creditworthiness). |
| Privacy policy URL | https://github.com/frheault/deep-search-for-ms365/blob/main/docs/PRIVACY.md |
| Visibility | ask the owner (Private, Unlisted or Public) |

Test instructions draft: "The extension works only inside a signed-in Outlook on the web mailbox (https://outlook.office.com). Open Outlook, click the Deep search button next to the search bar (or the toolbar icon), type a word, press Enter. A results panel opens at the bottom of the Outlook tab. Nothing is sent to any server. A test account: <ask the owner>."

## 2. Firefox Add-ons (addons.mozilla.org Developer Hub)
Choose "On this site" (listed), then upload `packages/deep-search-for-ms365-{{VERSION}}-firefox.zip`. It already carries the Firefox settings (add-on ID, minimum Firefox 121, data collection: none). Validation warnings about `background.scripts` or minimum versions can be ignored; errors must be reported.

| Field | Value |
|---|---|
| Name | Deep Search for Outlook |
| Add-on URL (slug) | deep-search-for-outlook |
| Summary (max 250) | Typo-tolerant, multi-pass search for Outlook on the web. Runs several searches in your open Outlook tab and ranks the combined results in a panel at the bottom of the page. English and French. Everything stays on your computer. |
| Description | contents of `listing/description-firefox.txt` |
| Categories | Search Tools (first), Other |
| License | MIT |
| Privacy policy | paste `listing/PRIVACY.md`, or the public address if the owner has one |
| Support website | https://github.com/frheault/deep-search-for-ms365/issues |
| Support email | leave empty unless the owner gives one |
| Icon | taken from the package; screenshots: the five files in `assets/screenshots/` |
| Version notes (release notes) | contents of `listing/release-notes.txt` |
| Source code | Not minified and nothing is bundled, so none is required. If asked for source anyway, upload `packages/deep-search-for-ms365-{{VERSION}}-source.zip` and say: "`npm run build` (needs bash, Node 18 and zip) produces the add-on from `extension/`; it only adds the Firefox manifest settings." |

Notes for reviewers (paste into "Notes to Reviewer"): "The add-on works only inside a signed-in Outlook on the web mailbox. Host permissions (outlook.office.com, outlook.office365.com, outlook.cloud.microsoft, outlook.live.com) are used to add the search buttons and run searches in the user's own Outlook tab; in Firefox the user must allow site access for these addresses in the add-on's Permissions tab after installing. No data leaves the device (no network requests of its own, no remote code). Code is plain unminified JavaScript. Test account: <ask the owner>."

## After submitting
Tell the owner: both dashboards' status pages, anything that needed a decision, and any warning or error text exactly as shown.

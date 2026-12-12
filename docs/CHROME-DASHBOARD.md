# Chrome Web Store dashboard: what to type in each tab

Draft item: **Deep Search for Outlook** (status Draft, item ID `hlkchodfdpagbngfloldplecdpbkepii`). The files named below are in this bundle (`packages/`, `listing/`, `assets/`). Nothing here sends anything: the owner presses Submit for review.

## Package
Upload `packages/deep-search-for-ms365-{{VERSION}}.zip` (do not unzip). If an older package is already attached, this replaces it. The dashboard then shows "Summary from package": it is read from the manifest and cannot be edited in the dashboard (current text: "Advanced, typo-tolerant search for Outlook on the web, with a ranked and highlighted results page.").

## Store listing
| Field | Value |
|---|---|
| Description (max 16,000) | paste the whole of `listing/description.txt` (it ends with the "About the screenshots" paragraph; keep it) |
| Category | Productivity |
| Language | English |
| Store icon (128x128) | `assets/icon128.png` |
| Screenshots (1280x800, up to 5) | the five files in `assets/screenshots/`, in numeric order |
| Small promo tile (440x280) | `assets/promo/small-promo-tile-440x280.png` |
| Marquee promo tile (1400x560) | `assets/promo/marquee-promo-tile-1400x560.png` |
| Global promo video | leave empty |
| Official URL | leave empty (it needs a verified domain) |
| Homepage URL | https://github.com/frheault/deep-search-for-ms365 |
| Support URL | https://github.com/frheault/deep-search-for-ms365/issues |
| Mature content | No |

## Privacy
| Field | Value |
|---|---|
| Single purpose | Runs expanded searches in the user's Outlook on the web tab and displays combined, scored results in a results panel, window or tab. |
| Host permission justification | Inject the search buttons, find the user's open Outlook tab, show the results panel inside it, and run user-initiated searches there. Limited to the four Outlook web addresses (outlook.office.com, outlook.office365.com, outlook.cloud.microsoft, outlook.live.com); no broad browsing-history (`tabs`) access is requested. |
| `storage` justification | Save settings, the encrypted search history and saved searches, the hashed repeat-search index, and in-memory results. |
| `contextMenus` justification | Adds "Deep search Outlook" to the right-click menu on selected text. |
| Remote code | No, I am not using remote code. |
| Data usage | Tick **Website content** only (the visible Outlook result list: sender, subject, date, preview, folder; processed locally, never sent anywhere). Leave every other box empty. |
| Certifications | Tick all three: not sold or transferred outside approved uses; not used or transferred for unrelated purposes; not used or transferred to determine creditworthiness or for lending. |
| Privacy policy URL | https://github.com/frheault/deep-search-for-ms365/blob/main/docs/PRIVACY.md |

## Distribution
| Field | Value |
|---|---|
| Visibility | **ask the owner** (Private, Unlisted or Public) |
| Regions | all regions |
| Pricing | free |

## Test instructions
Sign-in required for the extension to work: **yes**, it needs a signed-in Outlook on the web mailbox. Username and password: **ask the owner** (never invent them). Additional instructions to paste:

"The extension works only inside a signed-in Outlook on the web mailbox (https://outlook.office.com). Open Outlook, click the Deep search button next to the search bar (or the toolbar icon), type a word, press Enter. A results panel opens at the bottom of the Outlook tab. Nothing is sent to any server."

## Before pressing Submit for review
Click "Why can't I submit?" in the dashboard header: it lists what is still missing. Tabs with a red dot are incomplete. Stop there and let the owner press the button.

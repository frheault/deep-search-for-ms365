# Deployment

## 1. Local testing (unpacked)

1. Unzip the release folder (or clone this repo).
2. Open `chrome://extensions` (Edge: `edge://extensions`) and enable **Developer mode**.
3. Click **Load unpacked** and select the `extension` folder (or an unzipped package folder containing `manifest.json`).
4. After edits, click **Reload** on the extension card and reload open Outlook tabs.

Managed corporate browsers may restrict Developer mode; use a Private Chrome Web Store listing or admin policy below.

## 2. Chrome Web Store

1. Run `npm run build`. This verifies the manifest, strips the debug logger, syntax-checks all JS files, runs `npm test`, and outputs `dist/deep-search-for-ms365-<version>.zip` (and `-firefox.zip`) with `manifest.json` at the zip root.
2. Open the [Chrome Web Store Developer Dashboard](https://chrome.google.com/webstore/devconsole) and create or update the item by uploading the zip.
3. Fill in the listing using [STORE-LISTING.md](STORE-LISTING.md), upload `extension/icons/icon128.png`, and upload 1280x800 screenshots from `docs/screenshots/`.
4. Host [PRIVACY.md](PRIVACY.md) at a public HTTPS URL (e.g. GitHub Pages) and enter it in the Privacy tab along with the single-purpose statement, permission justifications, and data-use disclosures from [STORE-LISTING.md](STORE-LISTING.md).
5. Choose visibility: **Private** (domain or named testers), **Unlisted**, or **Public**. Submit for review.
6. For future releases: bump `version` in `extension/manifest.json` and `package.json`, update `CHANGELOG.md`, run `npm test`, `npm run test:e2e`, and `npm run build`, then upload the new zip.

## 3. Microsoft Edge Add-ons

Upload the same `dist/deep-search-for-ms365-<version>.zip` to [Microsoft Partner Center](https://partner.microsoft.com/dashboard/microsoftedge/overview) and reuse the store listing text, screenshots, and privacy policy URL.

## 4. Firefox (local testing and AMO)

`npm run build` also produces `dist/deep-search-for-ms365-<version>-firefox.zip` with `browser_specific_settings.gecko` (`strict_min_version: 121.0`) and `background.scripts`.

- **Local temporary load**: unzip the Firefox package, open `about:debugging#/runtime/this-firefox`, click **Load Temporary Add-on...**, and select `manifest.json`.
- **Firefox Add-ons (AMO)**: upload `dist/deep-search-for-ms365-<version>-firefox.zip` at [addons.mozilla.org/developers](https://addons.mozilla.org/developers/). Because all extension JS is unminified, no separate source bundle is required.

## 5. Enterprise distribution

Once published (Public or Private):
- **Intune / Group Policy**: add the extension ID to `ExtensionInstallForcelist` or `ExtensionInstallAllowlist`:
  - Chrome: `<id>;https://clients2.google.com/service/update2/crx`
  - Edge: `<id>;https://edge.microsoft.com/extensionwebstorebase/v1/crx`
- **Google Admin Console**: Devices -> Chrome -> Apps & extensions -> Add by Chrome Web Store ID -> Force install.

## Debug logging (testing only)

`extension/debug.js` records search decisions (search text, KQL passes, waits, counts, errors; never senders, subjects or previews) and, when a search ends, writes `Downloads/deep-search-debug/deep-search-<jobId>.txt` and `deep-search-latest.txt` using the `downloads` permission.

The source `extension/` manifest does **not** list `debug.js` or the `downloads` permission, so loading that folder produces no log files. Run `npm run build:debug`: it writes `dist/deep-search-for-ms365-<version>-debug.zip` (and a Firefox variant), names the extension "(DEBUG)", and refreshes `dist/unpacked/chrome-debug` and `dist/unpacked/firefox-debug`, folders whose paths never change. Chrome / Edge: load `chrome-debug` once with **Load unpacked**, then press **Reload** after each build. Firefox: `about:debugging#/runtime/this-firefox` > **Load Temporary Add-on** > `firefox-debug/manifest.json` (temporary add-ons are removed when Firefox closes), and allow `outlook.office.com` in the add-on's Permissions tab. Release builds leave `dist/unpacked/chrome` and `dist/unpacked/firefox` the same way.

`npm run build` is the release build: it deletes `debug.js`, removes it from the manifest, drops the `downloads` permission and fails if any trace remains. Publish only those zips, never a `-debug` zip.

## Pre-release checklist

- [ ] `npm run test:all` passes with zero console/page errors, and `FULL_SPEED=1 npm run test:e2e` passes once against the unzipped release zip (`EXT_DIR=...`)
- [ ] Manual checklist in [TESTING.md](TESTING.md) verified against a real Outlook mailbox
- [ ] `docs/PRIVACY.md` hosted publicly (with GitHub issues link: `https://github.com/frheault/deep-search-for-ms365/issues`)
- [ ] `extension/manifest.json`, `package.json`, and `CHANGELOG.md` versions match
- [ ] Screenshots contain sample data only
- [ ] Uploaded zip comes from `npm run build` (no `-debug` in the name; manifest has no `downloads` permission)

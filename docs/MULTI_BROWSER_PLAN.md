# Multi-Browser Support Plan

Target browsers: Chrome, Edge, Brave/Opera/Vivaldi (Chromium), Firefox, and Safari.

**Status (3.7.0):** done: the build produces Chromium and Firefox zips (Firefox manifest with `browser_specific_settings.gecko` id `deep-search-for-ms365@local.extension` and `background.scripts`), `importScripts` is guarded, the storage-size fallback exists in `cache.js`, and the popup scrolls at 580 px. Not done: Firefox end-to-end tests (the Firefox zip and the bottom panel have only been built, not run in Firefox), Safari, and AMO `data_collection_permissions`. The sections below are the original plan.

## 1. Compatibility matrix

| Browser | Engine | Manifest V3 status | Main gaps vs. current `extension/` |
|---|---|---|---|
| Chrome / Brave / Vivaldi / Opera | Chromium | Full | None (current baseline) |
| Microsoft Edge | Chromium | Full | None; same zip uploads to Edge Add-ons |
| Firefox (121+) | Gecko | Partial differences | `browser_specific_settings.gecko`, `background.scripts` instead of `importScripts` in `service_worker`, AMO `data_collection_permissions` |
| Safari (17+) | WebKit | Requires Xcode wrapper | `xcrun safari-web-extension-converter`, stricter `storage.session` & popup sizing, macOS/iOS App Store signing |

## 2. Manifest strategy

Keep `extension/manifest.json` as the Chromium baseline and generate browser-specific manifests at build time in `scripts/build.sh` (without duplicating source files):

- **Chromium (`chrome`, `edge`)**: keep `background: { "service_worker": "background.js" }`.
- **Firefox (`firefox`)**:
  - Add:
    ```json
    "browser_specific_settings": {
      "gecko": {
        "id": "deep-search-for-ms365@local.extension",
        "strict_min_version": "121.0"
      }
    }
    ```
  - Replace `background.service_worker` with:
    ```json
    "background": {
      "scripts": ["dict.js", "query.js", "cache.js", "background.js"]
    }
    ```
  - Guard `importScripts(...)` in `background.js` with `if (typeof importScripts === "function") { importScripts("dict.js", "query.js", "cache.js"); }` so it works identically in both service workers and Firefox event pages.
- **Safari (`safari`)**:
  - Run `xcrun safari-web-extension-converter dist/safari-src --project-location dist/safari-xcode --macos-only` on macOS.
  - Set `background.persistent: false` if targeting Safari versions with event-page fallback.

## 3. Runtime API & UI adjustments

1. **Extension APIs**:
   - The codebase uses `chrome.*` with both Promises (in `background.js`, `cache.js`) and callbacks (in `popup.js`, `report.js`, `options.js`). Firefox 121+ supports `chrome.*` Promises and callbacks, and `chrome.storage.session` (since Firefox 115).
   - Guard `chrome.storage.local.getBytesInUse` (not implemented in Firefox): `cache.js` already checks `if (chrome.storage.local.getBytesInUse)`, so add a fallback byte-size estimate (`JSON.stringify(all).length`) when `getBytesInUse` is undefined so disk quota pruning still works in Firefox.
2. **Crypto (`crypto.subtle`)**:
   - Web Crypto HMAC-SHA-256 and AES-GCM-256 are supported in Chromium, Firefox, and Safari extension contexts. Verify key export/import and `b64url` helpers under all three engines.
3. **Favicon & DOM**:
   - `data:image/svg+xml` favicons work in Chromium and Firefox; Safari may ignore SVG data-URI favicons in some versions. Provide a PNG fallback (`icons/icon32.png`) if Safari is detected (`/^((?!chrome|android).)*safari/i.test(navigator.userAgent)`).
   - Shadow DOM (`attachShadow({ mode: "open" })`), Fluent CSS custom properties, and responsive `@media` queries are supported across all target browsers.
4. **Popup dimensions**:
   - Firefox caps popup height near 600 px and may add scrollbars earlier than Chrome. Ensure `body.popup` has `max-height: 580px; overflow-y: auto;` or clean vertical scrolling without clipping `.dsf-actions`.
5. **Keyboard shortcuts**:
   - `_execute_action` (`Alt+Shift+F`) is supported in Chrome, Edge, and Firefox; Safari ignores `commands` in some configurations and relies on toolbar click.

## 4. Build pipeline changes (`scripts/build.sh`)

Extend `scripts/build.sh` to accept a target (`chrome` | `firefox` | `all`, default `chrome`):
1. Run `node --check` on all `extension/*.js` and run `npm test`.
2. Stage `extension/` into a temporary build directory.
3. Apply the manifest patch for `firefox` (gecko ID, `background.scripts`).
4. Output:
   - `dist/deep-search-for-ms365-<version>-chromium.zip` (Chrome Web Store + Edge Add-ons)
   - `dist/deep-search-for-ms365-<version>-firefox.zip` (Firefox AMO)

## 5. Testing plan

1. **Unit tests (`npm test`)**: remain Node-based and browser-agnostic; add a test for the `getBytesInUse` fallback in `cache.js`.
2. **Chromium E2E (`npm run test:e2e`)**: Playwright against `tests/mock-outlook.html` (Chrome and Edge).
3. **Firefox E2E**: add a `test:e2e:firefox` script using `web-ext` or Playwright Firefox with temporary add-on loading, running the same assertions (search passes, folder filter, encrypted disk check, popup history).
4. **Safari manual verification (macOS)**:
   - Convert with `xcrun safari-web-extension-converter`, enable unsigned extensions in Safari Develop menu, verify Outlook on the web content script injection, popup width/scrolling, and `chrome.storage.session` behavior across tab reloads.

## 6. Store submission checklist

- **Chrome Web Store**: upload `-chromium.zip`; provide privacy URL and permission justifications.
- **Microsoft Edge Add-ons**: upload the same `-chromium.zip`.
- **Firefox Add-ons (AMO)**: upload `-firefox.zip`; because the extension is unminified plain JS with no build bundler, no separate source archive is required.
- **Mac App Store (Safari)**: sign the Xcode container app with an Apple Developer ID and submit via App Store Connect.

## 7. Execution order for the main agent

1. Guard `importScripts` in `extension/background.js` and add the `getBytesInUse` fallback in `extension/cache.js`.
2. Update `scripts/build.sh` to emit both Chromium and Firefox zips with manifest patching.
3. Verify popup vertical scrolling at 580 px height in `extension/ui.css`.
4. Add unit tests for the storage size fallback and manifest generator.
5. Run Chromium E2E and Firefox smoke tests, then document browser-specific install steps in `docs/DEPLOY.md`.

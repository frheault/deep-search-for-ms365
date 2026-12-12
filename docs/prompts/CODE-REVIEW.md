# Prompt for Claude Code: rigorous review

Open the repository in Claude Code and paste everything below the line.

---

Review this repository, a Manifest V3 Chrome/Edge extension called **Deep Search for Outlook**
(`extension/`), with its docs (`docs/`) and tests (`tests/`). It will be used by professionals to find
email in Outlook on the web, and is headed for the Chrome Web Store, so correctness, privacy and
security matter more than style.

Start by reading `README.md` and `docs/ARCHITECTURE.md`, then every file in `extension/` except
`dict.js` and `icons.js` (data files: check only their headers and shape). Run `npm install`,
`npx playwright install chromium`, `npm test` and `npm run test:e2e`, and report the results before
reviewing.

**Review for, in this order**
1. **Correctness of results.** Can an email that Outlook returns ever be missing from the results page,
   shown with the wrong sender/subject/date, attributed to the wrong pass, or scored misleadingly?
   Check especially: `content.js` (`waitForResults`, scrolling and end-of-list detection, `extractRow`,
   `rowKey`, `collect`, the plain-word fallback), `background.js` (`patchJob` queue and merging,
   job finalization), `query.js` (parser and KQL generation, operator precedence, `-exclude` scope,
   quoting, `buildPasses`, `parseOutlookDate` for en-US and other locales), `score.js`.
2. **Repeat-search cache claims.** Verify every claim in `docs/PRIVACY.md` and `docs/ARCHITECTURE.md`
   against the code: that no email or search text reaches `chrome.storage.local`, that "New" and
   "Not found now" can't be shown wrongly (think about Outlook's "Top results", virtualized lists,
   truncated runs, emails moved between folders, same-day timestamps, clock changes), and that early
   stopping can't hide emails. Check HMAC use, truncation, key handling, caps, pruning and quota.
3. **Security.** Every `innerHTML` and attribute built from email or query text (XSS), message handlers
   (who can send what; validate inputs), CSV export (formula injection), regex from users (ReDoS in
   Refine), content-script isolation, permissions minimality, MV3 policy compliance (no remote code).
4. **Robustness against the real Outlook page.** Selectors, timing assumptions, locale differences,
   very large mailboxes, slow networks, Outlook signed out, tab closed mid-search, service worker
   suspension during long searches, two searches at once.
5. **Accessibility.** Keyboard use of the popup, form, help popover, table, chips and sort menu; focus
   management; ARIA roles and live regions; contrast in light and dark themes.
6. **Performance.** Work done per scroll step, re-rendering on every progress message, storage writes
   per batch, memory use of the row cache.
7. **Docs vs behaviour.** Anything the docs, Search tips or store listing promise that the code doesn't do.

**How to report**
- A table of findings: id, severity (critical / high / medium / low), file:line, what's wrong, a
  concrete scenario that triggers it, and the fix you propose.
- Confirm each finding by reading the code path end to end, and where possible by a failing test
  (add it to `tests/unit.test.js` or `tests/e2e.test.js`). Mark findings you could not confirm as
  "suspected".
- Do not change behaviour without a test that fails before and passes after. Keep changes minimal and
  in the existing style (plain JS, no new dependencies, Fluent tokens from `theme.js`).
- After fixing, rerun `npm test` and `npm run test:e2e` and report results.
- End with: what you're confident is correct, what remains risky, and what can only be verified on a
  real Outlook mailbox (with steps to check it).

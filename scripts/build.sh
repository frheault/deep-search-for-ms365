#!/usr/bin/env bash
# Builds store packages in dist/ for Chromium (Chrome/Edge) and Firefox.
# Usage: bash scripts/build.sh [chrome|firefox|all]   (default: all)
set -euo pipefail
cd "$(dirname "$0")/.."
TARGET="${1:-all}"
VERSION=$(node -p "require('./extension/manifest.json').version")

node -e "JSON.parse(require('fs').readFileSync('extension/manifest.json','utf8'))"
for f in extension/*.js; do node --check "$f"; done
node tests/unit.test.js > /dev/null

mkdir -p dist

build_chrome() {
  local OUT="dist/deep-search-for-outlook-$VERSION.zip"
  rm -f "$OUT"
  (cd extension && zip -qr "../$OUT" . -x "*.DS_Store" -x "README.md")
  echo "Built $OUT"
}

build_firefox() {
  local TMP
  TMP=$(mktemp -d)
  trap 'rm -rf "$TMP"' RETURN
  cp -R extension/. "$TMP/"
  node -e '
    const fs = require("fs");
    const p = process.argv[1];
    const m = JSON.parse(fs.readFileSync(p, "utf8"));
    m.background = { scripts: ["dict.js", "query.js", "cache.js", "background.js"] };
    m.browser_specific_settings = {
      gecko: {
        id: "deep-search-for-outlook@local.extension",
        strict_min_version: "121.0"
      }
    };
    fs.writeFileSync(p, JSON.stringify(m, null, 2) + "\n");
  ' "$TMP/manifest.json"
  local OUT="dist/deep-search-for-outlook-$VERSION-firefox.zip"
  rm -f "$OUT"
  (cd "$TMP" && zip -qr "$OLDPWD/$OUT" . -x "*.DS_Store" -x "README.md")
  echo "Built $OUT"
}

case "$TARGET" in
  chrome|chromium|edge) build_chrome ;;
  firefox) build_firefox ;;
  all) build_chrome; build_firefox ;;
  *) echo "Unknown target: $TARGET (use chrome, firefox, or all)" >&2; exit 1 ;;
esac

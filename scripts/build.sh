#!/usr/bin/env bash
# Builds store packages in dist/ for Chromium (Chrome/Edge) and Firefox.
# Usage: bash scripts/build.sh [chrome|firefox|all] [--debug]   (default: all, release)
#   Release builds remove the debug logger (debug.js, its manifest entry and the "downloads"
#   permission). --debug keeps it and writes dist/*-debug.zip, for testing only: never publish those.
set -euo pipefail
cd "$(dirname "$0")/.."
TARGET="all"; DEBUG=0
for a in "$@"; do case "$a" in --debug) DEBUG=1 ;; *) TARGET="$a" ;; esac; done
SUFFIX=""; [ "$DEBUG" = 1 ] && SUFFIX="-debug"
VERSION=$(node -p "require('./extension/manifest.json').version")

node -e "JSON.parse(require('fs').readFileSync('extension/manifest.json','utf8'))"
for f in extension/*.js; do node --check "$f"; done
node tests/unit.test.js > /dev/null

mkdir -p dist

# Copies extension/ to a staging dir ($1), stripping the debug logger unless --debug.
stage() {
  cp -R extension/. "$1/"
  rm -f "$1/README.md"
  node -e '
    const fs = require("fs");
    const [dir, debug] = [process.argv[1], process.argv[2] === "1"];
    const p = dir + "/manifest.json";
    const m = JSON.parse(fs.readFileSync(p, "utf8"));
    if (!debug) {
      fs.rmSync(dir + "/debug.js", { force: true });
      m.permissions = (m.permissions || []).filter((x) => x !== "downloads");
      (m.content_scripts || []).forEach((c) => { c.js = c.js.filter((f) => f !== "debug.js"); });
    } else {
      m.name += " (DEBUG)";
      m.permissions = Array.from(new Set((m.permissions || []).concat(["downloads"])));
      (m.content_scripts || []).forEach((c) => {
        if (!c.js.includes("debug.js")) c.js.unshift("debug.js");
      });
    }
    fs.writeFileSync(p, JSON.stringify(m, null, 2) + "\n");
  ' "$1" "$DEBUG"
  if [ "$DEBUG" = 0 ]; then
    if grep -rq "downloads\|debug.js" "$1/manifest.json" || [ -e "$1/debug.js" ]; then
      echo "Release build still contains debug logging" >&2; exit 1
    fi
  fi
}

build_chrome() {
  local TMP
  TMP=$(mktemp -d)
  trap 'rm -rf "$TMP"' RETURN
  stage "$TMP"
  local OUT="dist/deep-search-for-ms365-$VERSION$SUFFIX.zip"
  rm -f "$OUT"
  (cd "$TMP" && zip -qr "$OLDPWD/$OUT" . -x "*.DS_Store")
  echo "Built $OUT"
  # Debug builds also refresh a folder that stays at the same path: load it once with "Load unpacked",
  # then just press Reload on the extensions page after each build (the source extension/ folder has
  # no logger and no "downloads" permission, so it cannot write log files).
  if [ "$DEBUG" = 1 ]; then
    rm -rf dist/unpacked/chrome-debug && mkdir -p dist/unpacked/chrome-debug && cp -R "$TMP"/. dist/unpacked/chrome-debug/
    echo "Unpacked $PWD/dist/unpacked/chrome-debug"
  fi
}

build_firefox() {
  local TMP
  TMP=$(mktemp -d)
  trap 'rm -rf "$TMP"' RETURN
  stage "$TMP"
  node -e '
    const fs = require("fs");
    const p = process.argv[1];
    const m = JSON.parse(fs.readFileSync(p, "utf8"));
    m.background = { scripts: ["dict.js", "query.js", "cache.js"].concat(fs.existsSync(p.replace("manifest.json", "debug.js")) ? ["debug.js"] : [], ["background.js"]) };
    m.browser_specific_settings = {
      gecko: {
        id: "deep-search-for-ms365@local.extension",
        strict_min_version: "121.0"
      }
    };
    fs.writeFileSync(p, JSON.stringify(m, null, 2) + "\n");
  ' "$TMP/manifest.json"
  local OUT="dist/deep-search-for-ms365-$VERSION$SUFFIX-firefox.zip"
  rm -f "$OUT"
  (cd "$TMP" && zip -qr "$OLDPWD/$OUT" . -x "*.DS_Store")
  echo "Built $OUT"
  # Debug: a folder at a fixed path for about:debugging > Load Temporary Add-on (pick its manifest.json).
  if [ "$DEBUG" = 1 ]; then
    rm -rf dist/unpacked/firefox-debug && mkdir -p dist/unpacked/firefox-debug && cp -R "$TMP"/. dist/unpacked/firefox-debug/
    echo "Unpacked $PWD/dist/unpacked/firefox-debug"
  fi
}

case "$TARGET" in
  chrome|chromium|edge) build_chrome ;;
  firefox) build_firefox ;;
  all) build_chrome; build_firefox ;;
  *) echo "Unknown target: $TARGET (use chrome, firefox, or all)" >&2; exit 1 ;;
esac

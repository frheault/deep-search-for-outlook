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
PKG_VERSION=$(node -p "require('./package.json').version")
if [ "$VERSION" != "$PKG_VERSION" ]; then
  echo "Version mismatch: extension/manifest.json says $VERSION, package.json says $PKG_VERSION" >&2; exit 1
fi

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
      const bgPath = dir + "/background.js";
      // Drop whichever line loads the logger (formatting does not matter).
      const bg = fs.readFileSync(bgPath, "utf8").split("\n").filter((l) => !l.includes("importScripts(\"debug.js\")")).join("\n");
      fs.writeFileSync(bgPath, bg);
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
    if grep -rn "downloads\|debug.js" "$1/manifest.json" "$1/background.js" >&2 || [ -e "$1/debug.js" ]; then
      echo "Release build still contains debug logging (lines above: remove the mention of debug.js or downloads, or the logger file)" >&2; exit 1
    fi
  fi
}

# Also leaves an unpacked copy at a fixed path (dist/unpacked/<browser>[-debug]): load it once with "Load
# unpacked" (Firefox: about:debugging > Load Temporary Add-on > its manifest.json) and just press Reload
# after each build. The source extension/ folder has no logger and no "downloads" permission, so it
# cannot write debug log files; the -debug folders can.
# Same files in, same zip out: fixed file dates and order, no extra file attributes, so a release
# can be rebuilt and compared byte for byte. The date is the last commit's, in UTC (or 2020-01-01
# outside git); every step runs in UTC so a CI runner and a laptop in another timezone agree.
STAMP=$(TZ=UTC git log -1 --format=%cd --date=format-local:%Y%m%d%H%M.%S 2>/dev/null || echo 202001010000.00)
pack() { # pack <stagingDir> <outZip>
  (cd "$1" && TZ=UTC find . -exec touch -h -t "$STAMP" {} + && find . -type f ! -name ".DS_Store" | LC_ALL=C sort | TZ=UTC zip -qX "$OLDPWD/$2" -@)
}
unpack() {
  local D="dist/unpacked/$2$SUFFIX"
  rm -rf "$D" && mkdir -p "$D" && cp -R "$1"/. "$D/"
  echo "Unpacked $PWD/$D"
}

build_chrome() {
  local TMP
  TMP=$(mktemp -d)
  trap 'rm -rf "$TMP"' RETURN
  stage "$TMP"
  local OUT="dist/deep-search-for-outlook-$VERSION$SUFFIX.zip"
  rm -f "$OUT"
  pack "$TMP" "$OUT"
  echo "Built $OUT"
  unpack "$TMP" chrome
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
    m.background = { scripts: ["dict.js", "shared.js", "linguistics.js", "outlook-parse.js", "query.js", "score.js", "cache.js"].concat(fs.existsSync(p.replace("manifest.json", "debug.js")) ? ["debug.js"] : [], ["background.js"]) };
    m.browser_specific_settings = {
      gecko: {
        id: "deep-search-for-ms365@local.extension", // never change: Firefox knows the add-on, and updates it, by this ID
        strict_min_version: "140.0",
        // Required by addons.mozilla.org for new add-ons: nothing is collected (sent off the device).
        data_collection_permissions: { required: ["none"] }
      },
      gecko_android: {
        strict_min_version: "142.0"
      }
    };
    fs.writeFileSync(p, JSON.stringify(m, null, 2) + "\n");
  ' "$TMP/manifest.json"
  local OUT="dist/deep-search-for-outlook-$VERSION$SUFFIX-firefox.zip"
  rm -f "$OUT"
  pack "$TMP" "$OUT"
  echo "Built $OUT"
  unpack "$TMP" firefox
}

case "$TARGET" in
  chrome|chromium|edge) build_chrome ;;
  firefox) build_firefox ;;
  all) build_chrome; build_firefox ;;
  *) echo "Unknown target: $TARGET (use chrome, firefox, or all)" >&2; exit 1 ;;
esac

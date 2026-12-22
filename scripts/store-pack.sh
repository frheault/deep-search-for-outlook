#!/usr/bin/env bash
# Builds dist/store-submission-<version>.zip: the two release zips, a source zip, the listing texts,
# the privacy policy, the icon and the screenshots, plus the brief (docs/STORE-SUBMISSION.md) for
# whoever fills in the Chrome Web Store and Firefox Add-ons dashboards. Uploads nothing.
set -euo pipefail
cd "$(dirname "$0")/.."
VERSION=$(node -p "require('./package.json').version")
bash scripts/build.sh all >/dev/null
OUT="dist/store-submission-$VERSION"
rm -rf "$OUT" "$OUT.zip" && mkdir -p "$OUT/packages" "$OUT/listing" "$OUT/assets/screenshots" "$OUT/assets/promo"
cp "dist/deep-search-for-outlook-$VERSION.zip" "dist/deep-search-for-outlook-$VERSION-firefox.zip" "$OUT/packages/"
git archive --format=zip -o "$OUT/packages/deep-search-for-outlook-$VERSION-source.zip" HEAD
cp docs/PRIVACY.md "$OUT/listing/PRIVACY.md"
cp extension/icons/icon128.png "$OUT/assets/icon128.png"
cp docs/screenshots/*.png "$OUT/assets/screenshots/"
cp docs/promo/*.png "$OUT/assets/promo/"
[ -f docs/CHROME-DASHBOARD.md ] && sed "s/{{VERSION}}/$VERSION/g" docs/CHROME-DASHBOARD.md > "$OUT/CHROME-DASHBOARD.md"
[ -f docs/STORE-SUBMISSION.md ] && sed "s/{{VERSION}}/$VERSION/g" docs/STORE-SUBMISSION.md > "$OUT/README-FOR-BROWSER-AGENT.md"
if [ -f docs/STORE-LISTING.md ]; then
node -e '
  const fs = require("fs");
  const [out, ver] = [process.argv[1], process.argv[2]];
  const md = fs.readFileSync("docs/STORE-LISTING.md", "utf8");
  const section = (h) => { const m = md.match(new RegExp("## (?:" + h + ")[^\\n]*\\n([\\s\\S]*?)(?=\\n## |$)")); if (!m) throw new Error("missing section " + h); return m[1].trim(); };
  const desc = section("Detailed description");
  fs.writeFileSync(out + "/listing/description.txt", desc + "\n");
  fs.writeFileSync(out + "/listing/description-firefox.txt", desc +
    "\n\nAfter installing, open the add-on’s Permissions tab (about:addons) and allow access to the Outlook addresses, then reload Outlook. Firefox does not grant site access automatically.\n");
  fs.writeFileSync(out + "/listing/release-notes.txt", section("What’s new in " + ver.replace(/\./g, "\\.") + "|What.s new in " + ver.replace(/\./g, "\\.")) + "\n");
  fs.copyFileSync("docs/STORE-LISTING.md", out + "/listing/STORE-LISTING.md");
' "$OUT" "$VERSION"
fi
(cd dist && zip -qr "store-submission-$VERSION.zip" "store-submission-$VERSION" -x "*.DS_Store")
echo "Built dist/store-submission-$VERSION.zip"

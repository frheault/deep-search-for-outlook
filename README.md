# Deep Search for Outlook

[![Available in the Chrome Web Store](https://img.shields.io/badge/Chrome%20Web%20Store-Install-4285F4?logo=google-chrome&logoColor=white)](https://chromewebstore.google.com/detail/deep-search-for-outlook/hlkchodfdpagbngfloldplecdpbkepii)
[![Chrome Web Store Version](https://img.shields.io/chrome-web-store/v/hlkchodfdpagbngfloldplecdpbkepii)](https://chromewebstore.google.com/detail/deep-search-for-outlook/hlkchodfdpagbngfloldplecdpbkepii)
[![Available in Microsoft Edge Add-ons](https://img.shields.io/badge/Edge%20Add--ons-Install-0078D7?logo=microsoft-edge&logoColor=white)](https://microsoftedge.microsoft.com/addons/detail/deep-search-for-outlook/kobgnfaabopjjfbbliddkikpenfcbami)
[![Available in Firefox Add-ons](https://img.shields.io/badge/Firefox%20Add--ons-Install-FF7139?logo=firefox-browser&logoColor=white)](https://addons.mozilla.org/en-CA/firefox/addon/deep-search-for-outlook/)
[![CI](https://github.com/frheault/deep-search-for-outlook/actions/workflows/ci.yml/badge.svg)](https://github.com/frheault/deep-search-for-outlook/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/github/license/frheault/deep-search-for-outlook)](LICENSE)
![Manifest V3](https://img.shields.io/badge/Manifest-V3-blue)
[![Privacy: 100% Local](https://img.shields.io/badge/Privacy-100%25%20Local-brightgreen)](docs/PRIVACY.md)
[![Buy me a coffee](https://img.shields.io/badge/Buy%20me%20a%20coffee-%E2%98%95-FFDD00?logoColor=black)](https://buymeacoffee.com/frheault)

![Deep Search for Outlook](docs/promo/marquee-promo-tile-1400x560.png)

Chrome, Edge and Firefox extension for searching Outlook on the web (Microsoft 365 work/school accounts and Outlook.com).

Outlook search requires exact prefixes, prioritizes "Top results" over date order, and caps results near 1,000 per query. This extension runs a sequence of paced searches in your open Outlook tab (strictest pass first) and displays combined, scored results in a panel docked at the bottom of that tab (with a pop-out button to open in a full tab). Everything runs locally in your browser with no external server. This extension was developed with AI (Claude Opus 5.5 and Gemini Neon). Behaviors, edge cases, and general usage were manually tested on Chrome, Firefox, Edge.

> **Languages:** Developed by a Canadian, for Outlook and emails in **English and French** only. With other languages, regions or date formats, results may differ.

> Not affiliated with or endorsed by Microsoft. Outlook and Microsoft 365 are trademarks of Microsoft Corporation.

## Features

- **Advanced form and syntax**: `Must be exact`, `Must be similar`, `Could be present`, `Exclude`, `From`, `To`, `Folders`, `Date`, checkboxes (`Has attachment`, `Unread`, `Flagged`, `Important`; the search runs wide and the results page filters for you, so you can untick them afterwards), `Include when found in attachment`, `Split by date`, and `More options` (`Look in`, `Category`, `Attachment name`, recent searches). In the word fields, spaces, commas and `AND` all mean every word, and `OR` means either; in `Must be exact`, put text in quotes to keep it together as a phrase.
- **Folder filtering**: filter results to All folders, Inbox only, Deleted / Archived, or User-created folders.
- **Typo and word-form handling, done for you**: no wildcards or regular expressions to write. From the plain words you type, the extension builds the matching patterns itself: a ~50,000-word English/French dictionary for spelling suggestions, plural/singular forms, root prefixes (`meet` finds `meeting`), custom synonyms, likely typos (QWERTY/AZERTY slips, doubled letters, swaps, stray trailing letters), code splitting (`INV-2024-0457`), and client-side substring filtering (`*w65`). Searches run in strict-to-loose passes, so exact matches come first.
- **Wide-search splitting** ("Split by date"): Outlook returns at most ~1,000 results per search, so a very wide search can silently miss mail. This runs one search per year (default), quarter or month, newest first, each with its own ~1,000 limit, and merges them. Choose the period and how far back in Settings.
- **Live-filtered search history**: past searches are encrypted locally (AES-GCM), sorted by most recently used, and filtered as you type in form fields (open `More options` to see them).
- **One search at a time**: while searching, the Outlook tab shows a status banner with a Stop button and a temporary magnifying glass favicon. Starting a new search, or closing the results panel, cancels the one still running; finished passes stay remembered. An identical finished search is simply shown again.
- **Results panel**: results open as a resizable, collapsible panel at the bottom of the Outlook tab (with a pop-out button to open in a standalone tab, and automatic tab fallback if Outlook blocks framing), so Outlook stays visible while it searches. Emails open from the results once the search has finished.
- **Ranked results**: a 0-100 score per email built from match kind (exact, did-you-mean, other form, same root, part of a word, typo), whether each word is surely in the email and where (subject, text, attachment), how many of your words it has, how close together, and how often. After the search, a few extra searches per word (up to 8 words) ask Outlook where the words that don't show are, and unclear emails you have already read are opened to check, so each result says why it ranks there. See [Scoring](docs/USAGE.md#how-results-are-scored).
- **Fuzzy matching toggle**: turn off typo, synonym and word-form passes for an exact-only search; Refresh, Retry and saved searches keep the setting.
- **Grouped cards view**: Outlook-native email cards grouped by score band, year, folder, or flat list; sortable by score, date, hits, sender, or subject; Filters popover (attachment, unread, flagged, important, folder, and term toggles); fuzzy filter (`/`), hover score rationale tooltip, CSV export with formula-injection escaping, and bottom summary line (`X results found over Y searches covering Z emails (U were cached) in W seconds`).

## Install

- **Chrome**: Install from the [Chrome Web Store](https://chromewebstore.google.com/detail/deep-search-for-outlook/hlkchodfdpagbngfloldplecdpbkepii).
- **Edge**: Install from [Microsoft Edge Add-ons](https://microsoftedge.microsoft.com/addons/detail/deep-search-for-outlook/kobgnfaabopjjfbbliddkikpenfcbami).
- **Firefox**: Install from [Firefox Add-ons](https://addons.mozilla.org/en-CA/firefox/addon/deep-search-for-outlook/).
- **Manual install**: See [Local installation](#local-installation) below.

## Local installation

1. Open `chrome://extensions` (or `edge://extensions`) and enable **Developer mode**.
2. Click **Load unpacked** and select the `extension` folder (or the unzipped `dist/deep-search-for-outlook-<version>.zip`). For Firefox, load the `-firefox.zip` package via `about:debugging` → **Load Temporary Add-on**.
3. Open Outlook on the web, pin the extension icon, click it to open the search popup, and run a search.

See [docs/USAGE.md](docs/USAGE.md) and [docs/PRIVACY.md](docs/PRIVACY.md).

## Development

Requires Node.js 18+.

```bash
npm install                 # dev dependency: Playwright
npm test                    # unit and background-worker tests (~2 s)
npm run lint                # ESLint (also run in CI)
npm run test:smoke          # page smoke tests in headless Chromium
npm run test:e2e            # end-to-end tests against mock Outlook (about 6-8 min)
npm run test:dock           # bottom panel, cancel, Stop and frame-fallback tests
npm run test:places         # body or attachment: where each word is, and what is left out
npm run test:all            # all five
npm run build               # release: dist/deep-search-for-outlook-<version>.zip and -firefox.zip
npm run build:debug         # testing only: adds the debug logger, writes dist/unpacked/chrome-debug
```

No build step is needed for development. Edit files in `extension/`, reload the extension in `chrome://extensions`, and reload your Outlook tab. Release builds (`npm run build`) strip `debug.js` and the `downloads` permission; to collect debug logs in `Downloads/`, run `npm run build:debug`, load `dist/unpacked/chrome-debug`, and click **Debug log** in the results bar.

Repository layout: `extension/` (the extension), `tests/` (unit, smoke, end-to-end and panel tests plus the mock Outlook page), `scripts/` (release/debug packaging and store screenshots), `docs/` (usage, privacy, screenshots, promo tiles), `dist/` (build output, not committed).

## Known limits

- Reads Outlook's visible result list DOM. If Microsoft changes that markup, selectors in `extension/outlook-dom.js` may need updating.
- **Tip: show more of each email.** Outlook has its own layout setting for the message preview (Settings → Mail → Layout; wording varies by version): set it to 2 lines instead of 1. Deep Search reads the preview text Outlook shows in its list, so a longer preview gives it more text to match and score, which can surface more results.
- Previews show only the excerpt (about 200 characters) Outlook provides in its result list, never the full email body; open the email in Outlook to read it all.
- Scores use sender, subject, and preview text, plus what Outlook's own searches prove: for a word that doesn't show, whether its body or attachment search lists the email. With **Open unclear emails to validate** on (the default), already-read emails with an attachment are opened in your Outlook tab when only their text can tell whether a word is in the body or in the attached file; the text is not kept. Attachments are never opened or downloaded; a word that could not be checked counts for little and says so.
- English and French only: search boxes, buttons, dates and email states are found by their labels in these two languages, and word forms, typos and synonyms follow them. Elsewhere, results may differ or be incomplete.
- Folder filtering runs client-side on the folder label exposed by each Outlook result row.

## Support

Deep Search is free and open source. If it saves you time, you can [buy me a coffee ☕](https://buymeacoffee.com/frheault).

## License

MIT. See [LICENSE](LICENSE) and [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

# Privacy Policy: Deep Search for Outlook

_Last updated: December 2026_

Deep Search for Outlook runs locally in your browser. It has no backend server, no user account, and no analytics or telemetry. Data is never transmitted to the developer or any third party.

## Data accessed

When you run a search, the extension enters your query into Outlook on the web in your signed-in tab and reads the visible result list: sender, subject, date, preview snippet, folder label, and unread/flagged/importance/attachment indicators (plus your account display name from Outlook's account button to label "Me" in results, and your account's email address from the folder pane, only to keep the results of two accounts apart: a shortened SHA-256 hash of it is kept in memory while the browser is open, and the address itself is never stored). With **Open unclear emails to validate** on (the default), it also opens, in that same tab, the already-read emails with an attachment for which Outlook doesn't say whether a word is in the text or in the attached file. It looks for your search words in the text shown and forgets that text at once: only "in the body" or "in the attached file" is kept, in memory. Turn the option off in Settings and no email is opened during a search. The extension does not download attachments, or read passwords or auth tokens. The results panel is the extension's own page, shown inside your Outlook tab; it stays on your device like the rest.

## Local storage and retention

| Data | Storage area | Protection | Retention |
|---|---|---|---|
| Current search results (sender, subject, date, preview, folder) | `chrome.storage.session` (RAM) | Memory only | Cleared when the browser closes (max 5 searches) |
| Recently seen email rows for instant repeats, with which of your search words Outlook confirmed are or aren't in each one | `chrome.storage.session` (RAM) | Memory only | Cleared when the browser closes (max 3,000 rows) |
| Repeat-search index (email IDs and query parts) | `chrome.storage.local` (disk) | Keyed HMAC-SHA-256 hashes (no plaintext) | 7, 30, or 90 days (configurable) or until cleared |
| Past search history and saved searches | `chrome.storage.local` (disk) | AES-GCM-256 encrypted with a local key | History expires after 7/30/90 days; saved until removed |
| Local crypto keys (`dc.secret`, `dc.enc`) | `chrome.storage.local` (disk) | Random 256-bit keys stored alongside the blobs in browser storage (obfuscates data at rest against casual inspection; does not protect against an attacker with full read access to your browser profile directory) | Rotated/erased when you click **Forget searches now** |
| Extension settings (theme, options, synonyms) | `chrome.storage.sync` | Browser profile sync | Until changed or uninstalled |

**Clearing data:** Your browser's "Clear browsing data" dialog does not clear extension `chrome.storage.local` data. To erase local cache and search history at any time, open extension **Settings -> Speed and privacy -> Forget searches now** (it erases the cache, search history and past results; saved searches and settings are kept), or uninstall the extension.

## Permissions

- **Host permissions (`outlook.office.com`, `outlook.office365.com`, `outlook.cloud.microsoft`, `outlook.live.com`)**: inject search controls, locate your open Outlook tab(s), and execute searches in your Outlook tab without requesting broad browsing-history (`tabs`) access.
- **`storage`**: save settings, encrypted history/saved searches, hashed repeat index, and in-memory results.
- **`contextMenus`**: add "Deep search Outlook" to the text selection context menu.

## Contact & Issues

For questions, privacy requests, or bug reports, open an issue on GitHub: [github.com/frheault/deep-search-for-outlook/issues](https://github.com/frheault/deep-search-for-outlook/issues).

Not affiliated with or endorsed by Microsoft. Outlook and Microsoft 365 are trademarks of Microsoft Corporation.

# Usage

## Starting a search

- **Toolbar icon** (or `Alt+Shift+F`): opens the popup below the icon on the **Advanced** tab. Fill fields (at least 3 characters) and click **Deep search**; the results open in the panel at the bottom of your Outlook tab (see Results page).
- **Inside Outlook**: type in Outlook's search bar and click **Deep search** (`Alt+Shift+D`), or click the dropdown arrow for the Advanced form and Refine tool.
- **Context menu**: select text on any page, right-click, and choose **Deep search Outlook**.

While a search runs, the Outlook tab is dimmed and displays a status banner with a **Stop** button (or press `Esc` when no Deep Search window is open) and a temporary magnifying glass favicon. Both revert automatically when the search finishes. Only one search runs at a time: starting another search, or closing the results panel, cancels the running one (what it had already finished stays remembered).

## Advanced form

| Field | Behavior |
|---|---|
| Must be exact | Every word is required exactly as written: no typos, plurals or word forms. Spaces and commas separate words (`tractography bundle` = both words, anywhere in the email); put text in quotes to keep it together as a phrase (`"annual review"`). `OR` means either |
| Must be similar | Every word is required, allowing typos, plurals, word roots, synonyms and codes with `-` or `_` |
| Could be present | Searched with all of them first; emails with more of them rank higher. **Any of your words** (one of them is enough) runs by itself when the stricter steps found nothing or when you also gave required words; otherwise the results page offers it (it often adds hundreds of emails) |
| Exclude | Leaves out emails containing these words (and their plurals). `art` does not leave out "article"; type `art*` for that |
| From / To | `alice, bob` (either), `alice AND bob` (both), `-name` (exclude; works with `AND`, multiple `-a -b`, and quoted names like `"Bob, Jr."`) |
| Folders | All folders, Inbox only, Deleted / Archived, or User-created folders |
| Date | Presets or custom date range (inverted dates swap automatically) |
| Checkboxes | Has attachment, Unread, Flagged, Important. The search runs without them and the results page arrives with them ticked; untick to see everything. |
| Include when found in attachment | Off by default: when **Check which words are likely in attachments** is turned on in Settings, emails whose words are only in an attachment are hidden unless you tick this (or toggle it on the results page). Emails are never hidden on a guess |
| Split by date | Outlook returns at most ~1,000 results per search. This runs one search per year (default), quarter or month, each with its own ~1,000 limit, and merges the results. Period and how far back are set in Settings; pick a shorter period if one period still has 1,000+ hits |
| More options | `Look in` (Anywhere, Subject only, Body only), `Category`, `Attachment name` (commas or `OR` = either, `AND` = both, `-name` = not including space-separated `aim_cimus -old`, quoted commas like `"A, B"`, while names like `Project - Alpha` stay intact), `Fuzzy matching`, **Recent searches** |

Under **More options**, the **Recent searches** strip live-filters your encrypted past searches as you type in the form (sorted by most recently used). Click an entry to populate the form, or click its search icon to run it immediately. Entries keep their Has attachment / Unread / Flagged / Important choices, shown next to the words. Running a search that already finished shows its results again with this time's filters ticked (the page says "Shown again from your search at …"; **Search Outlook again** re-runs it).

## Search syntax (Quick tab or Outlook box)

- `budget report`: both words, any form
- `+budget report`: `budget` required, `report` optional
- `q3 OR q4`, `(q3 OR q4) budget`, `-draft` / `NOT draft`, `"annual review"`
- `budg*` (prefix), `*w65` (substring filtered on results page), `INV-2024-0457` (also searched by parts)
- Fields: `subject:`, `body:`, `from:`, `to:`, `cc:`, `received:"last week"`, `received>=2026-01-01`, `hasattachments:yes`, `isread:no`, `isflagged:yes`, `importance:high`, `category:Finance`, `attachment:report.xlsx`. A space after the colon is fine (`from: marie`)
- Dates are `YYYY-MM-DD` and must exist: `received>=2026-02-31` (even on its own) stops with a message in the results panel instead of searching March, and isn't saved to Recent searches. "Split by date" cuts periods on `received` or `sent`, whichever the search bounds (not both at once).

### Languages

Plurals, word roots, synonyms and typo guesses follow **English and French** (typos include slips on QWERTY and AZERTY keyboards, doubled letters, end-of-word swaps, and stray trailing letters such as `recobundlex` → `recobundle`). Words in other scripts (日本語, привет, Ελλάδα) are searched, filtered and scored as typed, without English/French plurals, roots or fuzzy matching. Reading Outlook's list (dates, folders, labels) is tuned for Outlook in English or French; other display languages work, with dates and folders recognised less often.

## Results page

Tip: Outlook's own layout setting (Settings > Mail > Layout) can show the preview on 2 lines instead of 1. Deep Search reads the preview Outlook shows, so 2 lines gives it more text to match and score.

Results open as a panel at the bottom of the Outlook tab: drag its top edge to resize, use the buttons for collapse, taller/shorter, open in a new tab, and close (closing stops a search that is still running). It collapses by itself when you open an email or the Deep Search form. In a small window it shrinks so its buttons stay in reach.

- **Group** (`Band`, `Year`, `Folder`, `Flat`) and **Sort** dropdowns reorganize cards without re-running the search; hover a card's score badge for the score breakdown and which step found it.
- **Filter** (`/`) performs fuzzy filtering; the **Filters** popover holds `Only show` checkboxes, **Folders**, and **Score using** term toggles to rescore without re-searching.
- **Refresh** forces a fresh re-run in the same place; **Save search** pins the query; **Export** downloads a CSV.
- **Only show** (Has attachment, Unread, Flagged, Important) filters the list; the count shows how many are left ("57 emails · 19 shown"). Emails where none of your words shows and none is known to be in the email are left out, since that is Outlook matching loosely; the count line lists them under "hidden".
- **Which emails contain your words**: after the steps, for each of your words (up to 5) that doesn't show in some of the emails found, one more search asks Outlook which of those emails contain it (the word with its forms and typos, limited to the emails found). The word is then shown as in the email (solid chip) or struck through (Outlook confirmed it isn't there), instead of `word?`. A word a step required is already known to be in each email it found, so it isn't checked.
- **Also find emails with any of your words**: shown when "Any of your words" was left as a suggestion; runs the search again with it.
- The progress bar counts the steps you see (all date slices together are one), then the word and attachment checks; within a step it moves with time, and it never goes back.
- Steps are listed and numbered in the order they run. A later step that only returns emails already found stops after 35 of them in a row (20 when the list did not change; "stopped early"). **Stop** keeps what was found and offers **Finish the search**.
- When a step finds nothing with all your filters, it is retried as plain words, which ignores From, To and other filters. Those rows are marked **Plain words**; the ones whose sender doesn't match From, or that lack a filter in your search, are hidden behind a **Show N plain-word emails** toggle. To can't be checked on the results page.
- **Did you mean** is dropped once a result contains your word as typed (a name or project, for example).
- If the search stopped at a limit, the note says which (your **Collect up to** setting, or Outlook's ~1,000 per search) and offers the quick fix first: send your filters to Outlook, then split by date.
- Each row shows the full preview Outlook gave us, which is only its short excerpt (about 200 characters) and not the whole email.
- Once the search has finished, click any card (or press `Enter`) to focus Outlook and open that email. When the search ends, Outlook is left on the step that listed the most emails, so most results open at once. While a search is running cards are not clickable, because opening an email would disturb the search in the Outlook tab.
- The muted footer at the bottom reports `X results found over Y searches covering Z emails (U were cached) in W seconds`.

## How results are scored

Each email gets a score from 0 to 100. Every search word (or group of `OR` alternatives) is scored from 0 to 1, then the scores are averaged, so an email matching all your words beats one matching a single word.

The preview is only the first line or two of an email, so what counts is whether a word is surely in the email, and where.

- **Match kind**: exact word 1.0, did-you-mean spelling 0.95, other form (plural, -ed, -ing, synonym) 0.8, same root 0.6 (less the more letters the email's word has past the shared start: for `atlas`, `atlases` counts more than `atlantic`), part of a word 0.5, typo 0.45.
- **Where it is**: subject 1.0, the email's text (preview) 0.9, sender 0.75, attachment 0.8. A word seen in several fields adds up (as BM25F pools fields), capped at 1.
- **Bonuses** (up to 10% of a word's score): repeated occurrences (the largest part), matches in several fields, and a subject that starts with the word.
- **Words surely in the email but not shown** count like a word in the text (0.9; 0.8 when the email has an attachment and nothing shows, as the word may be there instead), times how exact the proof is: the step that found the email requires the word (exact steps 1.0, forms 0.8, typos 0.6; quoted text is searched exactly in every step), or Outlook confirmed it with a word check (0.8). Shown as a solid chip.
- **Words Outlook confirmed are not in the email** count 0 and are struck through; a missing required (`+`) word also lowers the score.
- **Words that may or may not be there** (marked `word?`, e.g. a word "Any of your words" didn't require and no check could confirm) get little: 0.12 times how strict the step was.
- **Quoted words** (`Must be exact`) match only as written and weigh twice as much as other words.
- **Coverage**: the score is multiplied by 0.7 + 0.3 × the share of your words known to be in the email (like Lucene's classic "coord" factor), so an email with all your words beats one with a single word, even in the subject.
- **Nearness**: up to 6 points when different words sit close together in one field (the shortest run of words holding the most of them).
- **Penalties**: excluded (`-`) words shown in the email, a required word missing in an any-word pass, and emails found only by the plain-word retry.

An exact word in the subject scores 90; the rest comes from the bonuses. Switching a term off under **Score using** rescores without searching again.

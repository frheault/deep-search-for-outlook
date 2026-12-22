# Usage

> Developed by a Canadian, for Outlook and emails in **English and French** only. With other languages, regions or date formats, results may differ.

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
| Folders | All folders, Inbox only, Deleted / Archived, or User-created folders. Outlook is always set to search **All folders** first, whichever folder is open; this then filters the results. If Outlook stays limited to one folder, the results page says so |
| Date | Presets or custom date range (inverted dates swap automatically) |
| Checkboxes | Has attachment, Unread, Flagged, Important. The search runs without them and the results page arrives with them ticked; untick to see everything. |
| Include when found in attachment | Off by default: an email is left out when a required word, or all of your words, are only in an attachment and not in the email itself. Tick this (or the box on the results page, which shows how many there are) to include them |
| Split by date | Outlook returns at most ~1,000 results per search. This runs one search per year (default), quarter or month, each with its own ~1,000 limit, and merges the results. Period and how far back are set in Settings; pick a shorter period if one period still has 1,000+ hits |
| More options | `Look in` (Anywhere, Subject only, Body only, Attachment names only), `Category`, `Attachment name` (a file name, part of it, or an extension such as `.pdf`; commas or `OR` = either, `AND` = both, `-name` = not including space-separated `aim_cimus -old`, quoted commas like `"A, B"`, while names like `Project - Alpha` stay intact), `Fuzzy matching`, **Recent searches** |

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
- **Where your words are**: each word on a card says where it is; what doesn't show is looked for after the steps (see **Body or attachment?** below).
- **Also find emails with any of your words**: shown when "Any of your words" was left as a suggestion; runs the search again with it.
- The progress bar counts the steps you see (all date slices together are one), then **Body or attachment?**, the searches that find where each word is; within a step it moves with time, and it never goes back.
- Steps are listed and numbered in the order they run. A later step that only returns emails already found stops after 35 of them in a row (20 when the list did not change; "stopped early"). **Stop** keeps what was found and offers **Finish the search**.
- When a step finds nothing with all your filters, it is retried as plain words, which ignores From, To and other filters. Those rows are marked **Plain words**; the ones whose sender doesn't match From, or that lack a filter in your search, are hidden behind a **Show N plain-word emails** toggle. To can't be checked on the results page.
- **Did you mean** is dropped once a result contains your word as typed (a name or project, for example).
- **Collect up to** (Settings, 300 by default) counts the emails that show one of your words or have an attachment. The others Outlook returns come on top, up to twice that number in all, so you may see "327 emails" with a limit of 300.
- If the search stopped at a limit, the note says which (your **Collect up to** setting, or Outlook's ~1,000 per search) and offers the quick fix first: send your filters to Outlook, then split by date.
- Each row shows the full preview Outlook gave us, which is only its short excerpt (about 200 characters) and not the whole email.
- Once the search has finished, click any card (or press `Enter`) to focus Outlook and open that email. When the search ends, Outlook is left on the step that listed the most emails, so most results open at once. While a search is running cards are not clickable, because opening an email would disturb the search in the Outlook tab.
- The muted footer at the bottom reports `X results found over Y searches covering Z emails (U were cached) in W seconds`.

## Body or attachment?

Outlook searches attachments along with the email, without saying where it found a word: its body search also finds words written inside attached files. So once the steps are done, Deep Search asks for each word that doesn't show in an email's row, and each word on a card says where it is:

| Label | Meaning |
|---|---|
| `subject`, `sender`, `preview` | You can see it there |
| `body` | In the email's body, below the preview |
| `attachment name` | In an attachment's file name, and not in the body. The email is left out if that is why it matched |
| `in attached file` | Written inside an attached file: Outlook finds it, and the email was opened to validate, and its own text doesn't have it. The email is left out if that is why it matched (see **Include when found in attachment**) |
| `body or attachment` | Outlook finds it in one of the two, and the email wasn't opened to tell which (it is unread, couldn't be shown, or **Open unclear emails to validate** is off). The email is never left out on such a doubt |
| `one of these` | You asked for one word or another (`a OR b`): one of them is there, and Outlook doesn't say which |
| `in email`, `email or attachment` | The step that found the email requires the word, but where it is wasn't looked up (you stopped the search, or it has more than eight words) |
| `not in body` | Outlook's body search doesn't find it, and nothing says it is in an attachment. Outlook may have matched a recipient, or a detail of a calendar invitation (searching `meeting` finds invitations) |
| `not in email` | In none of these, attachments included |
| `checking…` | While the search runs: the body is searched at the end |
| `not checked` | You stopped the search before that, or Outlook didn't answer |

**Open unclear emails to validate** (More options and Settings, on by default) settles the last doubt. An email is opened in your Outlook tab only when it has an attachment, Outlook's body search finds the word, and the word doesn't show in the email's row. Its text is searched on your computer and forgotten; nothing is downloaded, and no key or extra sign-in is needed. Unread emails are never opened, so nothing gets marked as read. If Outlook is in another language than English or French, no email is opened, since unread ones couldn't be told. Turn it off for faster searches: those words are then marked `body or attachment`.

Point at the score to read it word by word: where each word is, what it earns, and what then changes the average.

Only what is needed is searched: nothing for words that show, nothing twice for the same email until the browser closes, and usually one short search listing the exceptions instead of all the emails. In conversations, Outlook lists the conversation when any message matches: `body` then means the body of one of its messages. When an email has to be opened, the message Outlook opens is the one checked: a word that is only in the text of another message of that conversation, itself with an attachment, is reported as `in attached file`.

## How results are scored

Each email gets a score from 0 to 100. Every search word (or group of `OR` alternatives) is scored from 0 to 1, then the scores are averaged, so an email matching all your words beats one matching a single word.

The preview is only the first line or two of an email, so what counts is whether a word is surely in the email, and where.

- **Match kind**: exact word 1.0, did-you-mean spelling 0.95, other form (plural, -ed, -ing, synonym) 0.8, same root 0.6 (less the more letters the email's word has past the shared start: for `atlas`, `atlases` counts more than `atlantic`), part of a word 0.5, typo 0.45.
- **Where it is**: subject 1.0, the body 0.9 (whether it shows in the preview or is further down), sender 0.75, only in an attachment 0.8. **From** and **Attachment name** are filters: every result has them, so they don't change the score unless they are all you asked for. A word seen in several fields adds up (as BM25F pools fields), capped at 1.
- **Bonuses** (up to 10% of a word's score): repeated occurrences (the largest part), matches in several fields, and a subject that starts with the word.
- **In the body or the attachment, not settled** counts like an attachment, the lower of the two.
- **Words that don't show** in the sender, subject or preview are looked up in Outlook, with a search in the body and then, if needed, one in the attachments. In the body they count like a word in the preview, only in an attachment a little less (0.8 instead of 0.9), times how exact the match is: 1.0 for quoted text or an email found by an exact step, 0.8 by word forms or "Any of your words", 0.6 by typos.
- **From** is a filter: it isn't scored, unless it is all you searched for.
- **Words in neither** (`not in email`, struck through) count 0; a missing required (`+`) word also lowers the score. Outlook also matches recipients and addresses, and without quotes, variants of a word.
- **Words not checked** (`checking…`, `not checked`): only while a search runs, when it is stopped, or when Outlook gave no answer. They count by what the step that found the email requires, or very little (0.12 times how strict the step was). An email is never left out because of one.
- **Quoted words** (`Must be exact`) match only as written and weigh twice as much as other words.
- **Coverage**: the score is multiplied by 0.7 + 0.3 × the share of your words known to be in the email (like Lucene's classic "coord" factor), so an email with all your words beats one with a single word, even in the subject.
- **Nearness**: up to 6 points when different words sit close together in one field (the shortest run of words holding the most of them).
- **Penalties**: excluded (`-`) words shown in the email, a required word missing in an any-word pass, and emails found only by the plain-word retry.

An exact word in the subject scores 90; the rest comes from the bonuses. Switching a term off under **Score using** rescores without searching again.

---
name: site-scribe
description: Turns an exported WhatsApp group chat from a plant, construction site, shutdown, turnaround or maintenance crew into a structured daily Excel report (who did what, on which unit and equipment tag, discipline, status, photos), with a summary per day and a list of rows that need a human check. Use when the user shares a WhatsApp "Export chat" .txt or .zip and asks for a daily report, progress log, work log, site diary or Excel/table from it, in any language. Part of the Shutdown Sensei skills (feed it chaos, get a plan).
license: MIT
---

# Site Scribe

*Feed it chaos, get a plan.* Part of the Shutdown Sensei skills.

Site Scribe reads a WhatsApp chat export and writes an `.xlsx` report. Everything runs
locally with `scripts/parse_whatsapp.py` (Python 3 standard library + `openpyxl`).
Never upload the chat, its photos or the report to any web service.

## Steps

1. **Get the export.** The user exports the group from WhatsApp (group > More > Export chat).
   A `.txt` file or the `.zip` that WhatsApp makes are both fine. To link photos in the report,
   the user unzips the export and you pass that folder as `--media-dir`.
2. **Install openpyxl if missing:** `python3 -m pip install openpyxl`.
3. **Run the parser:**
   ```bash
   python3 scripts/parse_whatsapp.py CHAT.txt -o report.xlsx --json summary.json
   ```
   Useful options:
   - `--config my_keywords.json` adds the user's own words on top of `config/keywords.json`.
   - `--media-dir FOLDER` links photo file names in the Photos column.
   - `--from 2026-03-16 --to 2026-03-20` limits the days.
   - `--date-order DMY|MDY|YMD` when the script says it had to guess the date order.
   - `--anonymize` replaces sender names with Person 1, Person 2, and so on.
   - `--keep-chat` keeps small talk ("ok", "thanks") in the log.
4. **Check the date order.** If stderr says the order was guessed, compare one date in the
   report with the chat and rerun with `--date-order` if it is wrong.
5. **Read `summary.json`** and tell the user, per day, how many work items there were, how many
   are done, in progress, planned or an issue, and how many rows need review. Name the open issues.
6. **Handle the review rows.** The `Review` sheet lists rows flagged as:
   - `No unit` / `No equipment tag`: the message did not say where the work was.
   - `Unit taken from ...`: the unit was filled from another message with the same tag, or from the
     same sender's message a little earlier the same day. These are guesses to confirm.
   - `Equipment type not recognised`: the row is filed as `Other`.
   - `Several units in one message`: the message covers more than one unit; only the first is in the Unit column.
   Show the user the flagged rows briefly. Do not invent a unit or tag that the chat does not give.
7. **Improve the keyword map.** The `Words to map` sheet lists frequent words from rows filed as
   `Other`. Suggest which ones to add to `equipment_keywords` or `discipline_keywords`, write them to
   the user's own config file only after they agree, and rerun.
8. **Deliver the Excel file** to the user. Do not send it to anyone else unless they ask.

## Getting the chat in and the report out

Three ways to feed Site Scribe, explained in `docs/feeding-and-delivery.md`:

- **A. Manual export** (official, simplest): the user exports the chat and gives it to you.
- **B. Meta's official Groups API**: automatic, but only for groups created through the API, with at most
  8 participants and an Official Business Account (check Meta's current docs).
- **C. Unofficial gateway** (Green API, Evolution API and similar): automatic with existing groups, but
  not an official WhatsApp method; the number can be banned and messages pass through a third party.
  Say this plainly whenever a user picks it.

For email delivery, either send the Excel to the user through their own connected mail, or point them
to the Make setup in the same document (collector + scheduled report, placeholders only). Never put a
real address, webhook or token into the skill files.

## What the report holds

| Sheet | Contents |
|---|---|
| Summary | Per-day counts by status, work items per discipline per day, status per unit, open issues |
| Log | One row per work message: date, time, sender, unit, tag, equipment type, discipline, status, description, photos, review flags |
| Review | Only the rows that need a human check |
| Words to map | Words to add to the keyword map |
| Day YYYY-MM-DD | One sheet per day, sorted by unit, with a one-line summary on top |

## How messages are read

- Both export styles: Android `16/03/2026, 08:12 - Name: text` and iOS `[16/03/2026, 08:12:03] Name: text`,
  12- and 24-hour clocks, multi-line messages, system lines and deleted messages.
- Photos: `IMG-... (file attached)`, `<attached: ...>` and `<Media omitted>` in several languages. A photo
  sent on its own is joined to the same sender's text message within 3 minutes.
- Units: `U-202`, `Unit 202`, `Qurğu 202`, `Установка 202`, `Ünite 202` by default (`unit_patterns`).
- Tags: prefix + number + optional suffix, such as `P-101A`, `E 2304`, `PSV-1203` (`equipment_prefixes`).
  Cyrillic look-alike letters (Р, Е, С) are read as Latin.
- Keywords match the start of a word, so `nasos` also matches `nasosun`. Add words in any language.
- Status precedence is set by `status_order` (default: Done, Issue, In progress, Planned; otherwise Info).
- `day_start_hour` moves the day boundary for night shifts (for example `6` counts 02:00 as the previous day).

## Privacy

The chat holds people's names and site details. Keep all files on the user's machine, offer
`--anonymize` when the report will be shared, and never commit a real chat or report to a repository.

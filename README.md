# Site Scribe

**Feed it chaos, get a plan.** Turn a WhatsApp site group into a daily Excel report.

*Part of Shutdown Sensei: small open tools that turn the noise of plant shutdowns, turnarounds and
maintenance work into something a planner can use.*

Maintenance crews, shutdown and turnaround teams and construction sites report progress in
WhatsApp groups: "U-230 E-2304 bundle pulled", a photo, "PSV-3410 pop test failed". Site Scribe is a
[Claude skill](https://docs.claude.com/en/docs/agents-and-tools/agent-skills/overview) that reads the
chat export and builds a structured `.xlsx` report: who did what, on which unit and equipment tag,
which discipline, what status, which photos, plus a summary per day and a list of rows that need a
human check.

It works in any language. The default keyword map has English, Azerbaijani, Russian and Turkish
examples, and you can add your own words.

## What you get

- **Summary:** per-day counts (Done, Issue, In progress, Planned, Info), work per discipline, status per unit, open issues.
- **Log:** one row per work message with date, time, sender, unit, tag, equipment type, discipline, status, description and photos.
- **Review:** rows with no unit, no tag, a guessed unit, an unrecognised equipment type or several units in one message.
- **Words to map:** frequent words from unrecognised rows, so you can grow the keyword map.
- **Day sheets:** one sheet per day, sorted by unit.

See `examples/sample_chat.txt` (an invented plant and invented people) and the
`examples/sample_report.xlsx` it produces.

## Install as a Claude skill

- **Claude Code:** copy the `site-scribe` folder to `~/.claude/skills/` (or your project's `.claude/skills/`).
- **Claude apps:** zip the `site-scribe` folder and upload it in the Skills section of Claude's settings.

Then give Claude an exported chat and ask for a daily report.

## Use it without Claude

```bash
python3 -m pip install openpyxl
python3 scripts/parse_whatsapp.py examples/sample_chat.txt -o report.xlsx
```

| Option | What it does |
|---|---|
| `-o FILE` | Excel file to write |
| `--config FILE` | Your own keyword JSON, merged on top of `config/keywords.json` |
| `--media-dir DIR` | Folder with the exported photos, to link them in the report |
| `--date-order DMY\|MDY\|YMD` | Set the date order when it can't be detected |
| `--from` / `--to` | Limit to a date range (YYYY-MM-DD) |
| `--anonymize` | Replace sender names with Person 1, Person 2, ... |
| `--keep-chat` | Keep small talk in the log |
| `--no-day-sheets` | Skip the per-day sheets |
| `--json FILE` | Also write a short JSON summary |

The input can be the `.txt` file or the `.zip` that WhatsApp's "Export chat" creates
(Android and iOS formats, 12- and 24-hour clocks).

## Three ways to feed it, and email delivery

| Way | Official | Works with your existing group | Automatic |
|---|---|---|---|
| A. Manual "Export chat" | Yes | Yes | No |
| B. Meta Groups API | Yes | No (API-created groups, max 8 people) | Yes |
| C. Unofficial gateway (Green API, Evolution API...) | **No**, the number can be banned | Yes | Yes |

Site Scribe itself makes the Excel file; it does not send mail. To get the report in your inbox, let
Claude mail it through your own connected mail, or use the Make setup (a message collector plus a
scheduled report that mails you). Step-by-step structure, the prompt and the risks of each way are in
[`docs/feeding-and-delivery.md`](docs/feeding-and-delivery.md).

## Tune it to your site

Copy `config/keywords.json`, keep only what you change, and pass it with `--config`:

```json
{
  "unit_aliases": { "crude unit": "U-100" },
  "equipment_keywords": { "Fan": ["fan", "ventilyator", "вентилятор"] },
  "equipment_discipline": { "Fan": "Rotating" },
  "day_start_hour": 6
}
```

Keywords match the start of a word, so `nasos` also matches `nasosun`. `day_start_hour` counts
night-shift messages before that hour as the previous day.

## Privacy

Everything runs on your own machine. Nothing is uploaded. A real chat holds people's names and site
details, so don't commit real exports or reports to a public repository, and use `--anonymize`
before sharing a report.

## About Shutdown Sensei

Shutdown Sensei is a set of open Claude skills written by a turnaround planning engineer. Each one
takes a messy input from site work and gives back something structured. They share the method
only: no company data is included.

## License

MIT, see `LICENSE`.

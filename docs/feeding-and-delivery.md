# Getting the chat in and the report out

Site Scribe needs the group's messages, and you probably want the report to land in your inbox.
There are three ways to feed it. Pick the one that fits your group and your rules.

| | A. Manual export | B. Meta official API | C. Unofficial gateway |
|---|---|---|---|
| Works with your existing site group | Yes | No, only groups created through the API | Yes |
| Group size | Any | Up to 8 participants | Any |
| Official WhatsApp feature | Yes ("Export chat") | Yes | **No** |
| Automatic | No, someone exports | Yes | Yes |
| Risk to the phone number | None | None | WhatsApp may restrict or ban the number |
| Messages pass through a third party | No | Meta only | Yes, the gateway's servers |
| Setup effort | None | High (business verification) | Medium |

## A. Manual export (simplest, recommended to start)

1. In WhatsApp, open the group, then More > Export chat. Choose "Without media" for a small file,
   or "Attach media" to keep photos.
2. Give the `.txt` or `.zip` to Claude, or run `scripts/parse_whatsapp.py` yourself.
3. To get the report by mail, either:
   - ask Claude to send the Excel to you through your own connected mail (Gmail, Outlook), or
   - drop the export into a cloud folder and let a Make scenario pick it up (see the Make section, variant 1).

## B. Meta's official WhatsApp Business Platform (Groups API)

Meta's Cloud API has a Groups API. Check Meta's current documentation before you plan around it,
because the rules change. At the time of writing, Meta's page says:

- it is open to businesses with an **Official Business Account**, not to WhatsApp Business app numbers;
- a group has **at most 8 participants**;
- groups are created through the API; the page does not offer a way to add an ordinary group you already have;
- the API can receive group messages through webhooks, and pricing is per message.

So it fits a small, new coordination group run from a verified company number, not a 40-person site
group that already exists. If it fits you, point the API's message webhook at the Make collector below
instead of an unofficial gateway. Meta docs: https://developers.facebook.com/documentation/business-messaging/whatsapp/groups/

## C. Unofficial gateway (works with existing groups, at your own risk)

Some services link a normal WhatsApp number the way WhatsApp Web does and forward every message
to a webhook. Examples of this kind are Green API and the self-hosted Evolution API.

**This is not an official WhatsApp method.** Before you use it:

- WhatsApp's terms do not allow it. The linked number can be restricted or banned. Use a separate
  number, not someone's personal phone.
- Every message of every chat on that number passes through the gateway's servers. Filter by group
  as early as you can, and check your company's rules first.
- Tell the group that its messages are collected for a daily report.

## Make setup (email delivery)

Make (make.com) can collect messages during the day and mail one report on a schedule. Everything
below uses placeholders: put in your own values.

### Variant 1: manual exports dropped in a folder

```
Google Drive: Watch files in folder  {{EXPORT_FOLDER}}
  -> Get file -> Unzip (if .zip) -> keep the .txt
  -> AI module (Gemini, OpenAI, Claude...) with the classification prompt below
  -> Iterator over the returned rows
  -> Google Sheets: Add a row  {{REPORT_SHEET}}
  -> Text aggregator (one HTML table row per work item)
  -> Gmail / Outlook: Send an email  to {{YOUR_EMAIL}}
```

### Variant 2: live collection through a webhook (B or C above)

Scenario 1, the collector, runs on every incoming message:

```
Custom webhook  (URL you paste into the API or gateway console)
  -> Filter: chat name contains {{GROUP_NAME}}   (drop every other chat)
  -> Router
     route 1, text:  Data store: Add a record {time, sender, text}
     route 2, photo: HTTP: Get a file (photo URL from the payload)
                     -> Google Drive: Upload a file to {{PHOTO_FOLDER}}
                     -> Data store: Add a record {time, sender, caption, photo_link}
```

Scenario 2, the report, runs on a schedule (for example Wednesday and Friday 08:00):

```
Schedule
  -> Data store: Search records (everything collected since the last run)
  -> Text aggregator: one line per message "[time] sender: text (photo link)"
  -> Filter: stop when nothing was collected
  -> AI module with the classification prompt below
  -> Iterator -> Google Sheets: Add a row {{REPORT_SHEET}}
  -> Text aggregator -> Gmail / Outlook: Send an email to {{YOUR_EMAIL}}
  -> Data store: Delete all records
```

Turn off auto-commit on scenario 2, so the data store is only emptied when the sheet write worked.
On Make's free plan, two active scenarios and one data store are the limit, which is exactly this setup.

### Classification prompt (use with the AI module)

```
You turn site-group messages into work items. Return JSON: {"items": [ ... ]}.
Each item: date, time, sender, unit, equipment_tag, equipment_type, discipline,
status (Done | Issue | In progress | Planned | Info), description, photo_link, needs_review.
Rules: skip greetings, "ok" and thank-yous. Never invent a unit or tag; leave it empty and set
needs_review to the reason ("No unit", "No equipment tag"). One photo link per item; a photo
without text becomes its own item with description "Photo sent".
Messages:
{{aggregated_text}}
```

Use the same column names as Site Scribe's Log sheet, so the Make report and the local report match.
For the most consistent results, keep the keyword map from `config/keywords.json` in mind when you write
your own prompt: list your units, tag prefixes and discipline words in it.

### Privacy checklist

- Keep `{{YOUR_EMAIL}}`, webhook addresses, tokens and sheet links out of anything you share or commit.
- The report sheet and photo folder hold names and site details: share them only with the team.

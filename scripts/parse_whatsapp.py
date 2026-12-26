#!/usr/bin/env python3
"""Site Scribe: turn an exported WhatsApp site / maintenance group chat into a
structured daily Excel report.

Usage:
    python parse_whatsapp.py CHAT.txt|CHAT.zip [-o report.xlsx] [--config my.json]
           [--media-dir DIR] [--date-order auto|DMY|MDY|YMD] [--anonymize]
           [--from YYYY-MM-DD] [--to YYYY-MM-DD] [--keep-chat] [--json out.json]
           [--no-day-sheets]

Everything runs locally. Only the Python standard library and openpyxl are used.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from collections import Counter, OrderedDict, defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: python3 -m pip install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_CONFIG = os.path.join(HERE, "..", "config", "keywords.json")

# --------------------------------------------------------------------------
# Line formats
#   Android: 24/12/2026, 08:15 - Name: text      12/24/26, 8:15 AM - Name: text
#   iOS:     [24.12.2026, 08:15:32] Name: text   [12/24/26, 8:15:32 AM] Name: text
# --------------------------------------------------------------------------
_DATE = r"(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})"
_TIME = r"(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp]\.?\s?[Mm]\.?)?"
ANDROID_RE = re.compile(r"^" + _DATE + r",?\s+" + _TIME + r"\s+[-–]\s+(.*)$")
IOS_RE = re.compile(r"^\[" + _DATE + r",?\s+" + _TIME + r"\]\s+(.*)$")

INVISIBLE = dict.fromkeys(map(ord, "\u200e\u200f\ufeff\u202a\u202c"), None)
CYR_TO_LAT = str.maketrans("АВЕКМНОРСТХаеорсух", "ABEKMHOPCTXaeopcyx")


@dataclass
class RawMsg:
    parts: tuple  # (a, b, c, hh, mm, ss, ampm)
    sender: str | None
    text: str
    line_no: int


@dataclass
class Item:
    ts: datetime
    day: str
    sender: str
    text: str
    media: list = field(default_factory=list)
    unit: str = ""
    unit_inferred: bool = False
    tags: list = field(default_factory=list)
    equipment: str = ""
    discipline: str = ""
    status: str = ""
    is_work: bool = True
    flags: list = field(default_factory=list)


# --------------------------------------------------------------------------
def load_config(extra: str | None) -> dict:
    with open(DEFAULT_CONFIG, encoding="utf-8") as f:
        cfg = json.load(f)
    if extra:
        with open(extra, encoding="utf-8") as f:
            user = json.load(f)
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                for kk, vv in v.items():
                    if isinstance(vv, list) and isinstance(cfg[k].get(kk), list):
                        cfg[k][kk] = list(dict.fromkeys(cfg[k][kk] + vv))
                    else:
                        cfg[k][kk] = vv
            elif isinstance(v, list) and isinstance(cfg.get(k), list):
                cfg[k] = list(dict.fromkeys(cfg[k] + v))
            else:
                cfg[k] = v
    return cfg


def read_chat(path: str) -> tuple[str, list[str]]:
    """Return chat text and, for a .zip export, the names of media files in it."""
    if path.lower().endswith(".zip"):
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            txt = [n for n in names if n.lower().endswith(".txt")]
            if not txt:
                sys.exit("No .txt chat file found inside the zip.")
            txt.sort(key=lambda n: (0 if "chat" in n.lower() else 1, len(n)))
            data = z.read(txt[0]).decode("utf-8", errors="replace")
            media = [os.path.basename(n) for n in names if n not in txt]
            return data, media
    with open(path, encoding="utf-8", errors="replace") as f:
        return f.read(), []


def split_messages(text: str) -> list[RawMsg]:
    msgs: list[RawMsg] = []
    for i, line in enumerate(text.splitlines(), 1):
        line = line.translate(INVISIBLE).replace("\u202f", " ").replace("\u00a0", " ")
        m = IOS_RE.match(line) or ANDROID_RE.match(line)
        if m:
            g = m.groups()
            rest = g[7]
            sender, body = None, rest
            if ": " in rest:
                s, b = rest.split(": ", 1)
                if len(s) <= 60:
                    sender, body = s.strip(), b
            msgs.append(RawMsg(g[:7], sender, body, i))
        elif msgs:
            msgs[-1].text += "\n" + line
    return msgs


def detect_order(msgs: list[RawMsg], forced: str) -> str:
    if forced != "auto":
        return forced
    first_big = second_big = False
    for m in msgs:
        a, b, c = m.parts[:3]
        if len(a) == 4:
            return "YMD"
        if int(a) > 12:
            first_big = True
        if int(b) > 12:
            second_big = True
    if second_big and not first_big:
        return "MDY"
    if first_big:
        return "DMY"
    # Ambiguous (every day number is 12 or less). 12-hour clocks with AM/PM
    # usually come with US month-first dates; 24-hour clocks with day-first.
    ampm = sum(1 for m in msgs if m.parts[6])
    return "MDY?" if ampm > len(msgs) / 2 else "DMY?"


def to_datetime(parts: tuple, order: str) -> datetime:
    a, b, c, hh, mm, ss, ampm = parts
    if order == "YMD":
        y, mo, d = int(a), int(b), int(c)
    elif order == "MDY":
        mo, d, y = int(a), int(b), int(c)
    else:
        d, mo, y = int(a), int(b), int(c)
    if y < 100:
        y += 2000
    h = int(hh)
    if ampm:
        pm = ampm.lower().startswith("p")
        if pm and h != 12:
            h += 12
        if not pm and h == 12:
            h = 0
    return datetime(y, mo, d, h, int(mm), int(ss or 0))


# --------------------------------------------------------------------------
class Extractor:
    def __init__(self, cfg: dict):
        self.cfg = cfg
        self.unit_res = [re.compile(p, re.I) for p in cfg["unit_patterns"]]
        prefixes = sorted(cfg["equipment_prefixes"], key=len, reverse=True)
        self.tag_re = re.compile(cfg["tag_pattern"].replace("{prefixes}", "|".join(map(re.escape, prefixes))), re.I)
        self.aliases = {k.lower(): v for k, v in cfg.get("unit_aliases", {}).items() if not k.startswith("_")}
        self.eq_kw = self._compile(cfg["equipment_keywords"])
        self.disc_kw = self._compile(cfg["discipline_keywords"])
        self.status_kw = self._compile(cfg["status_keywords"])
        self.ignore = {s.lower() for s in cfg["ignore_messages"]}
        self.deleted = [s.lower() for s in cfg["deleted_markers"]]
        self.omitted = [s.lower() for s in cfg["media_omitted_markers"]]
        words = "|".join(map(re.escape, cfg["media_attached_words"]))
        self.attached_re = re.compile(r"([^\s<>]+\.[A-Za-z0-9]{2,5})\s*\((?:" + words + r")\)", re.I)
        self.ios_attach_re = re.compile(r"<attached:\s*([^>]+)>", re.I)
        self.stop = {s.lower() for s in cfg["stopwords"]}

    @staticmethod
    def _compile(mapping: dict) -> dict:
        out = {}
        for key, words in mapping.items():
            out[key] = [re.compile(r"(?<!\w)" + re.escape(w.lower())) for w in words]
        return out

    @staticmethod
    def _hits(text: str, compiled: dict) -> Counter:
        c = Counter()
        for key, pats in compiled.items():
            for p in pats:
                if p.search(text):
                    c[key] += 1
        return c

    def media(self, text: str) -> tuple[str, list[str]]:
        files: list[str] = []
        for rx in (self.ios_attach_re, self.attached_re):
            for m in rx.finditer(text):
                files.append(m.group(1).strip())
            text = rx.sub(" ", text)
        low = text.lower()
        for mk in self.omitted:
            if mk in low:
                files.append("(media not exported)")
                text = re.sub(re.escape(mk), " ", text, flags=re.I)
                low = text.lower()
        return re.sub(r"[ \t]+", " ", text).strip(), files

    def classify(self, it: Item) -> None:
        text = it.text
        low = text.lower()
        latin = text.translate(CYR_TO_LAT)
        # unit
        found_units = []
        for rx in self.unit_res:
            for src in (text, latin):
                for m in rx.finditer(src):
                    u = self.cfg["unit_format"].format(n=m.group(1).upper())
                    if u not in found_units:
                        found_units.append(u)
        if found_units:
            it.unit = found_units[0]
            if len(found_units) > 1:
                it.flags.append("Several units in one message: " + ", ".join(found_units))
        if not it.unit:
            for alias, unit in self.aliases.items():
                if re.search(r"(?<!\w)" + re.escape(alias), low):
                    it.unit = unit
                    break
        # tags (skip anything that is the unit number itself)
        unit_spans = [m.span() for rx in self.unit_res for m in rx.finditer(latin)]
        for m in self.tag_re.finditer(latin):
            if any(s <= m.start() < e for s, e in unit_spans):
                continue
            tag = f"{m.group(1).upper()}-{m.group(2)}{(m.group(3) or '').upper()}"
            if tag not in it.tags:
                it.tags.append(tag)
        # equipment type
        if it.tags:
            pre = it.tags[0].split("-")[0]
            it.equipment = self.cfg["equipment_prefixes"].get(pre, "")
        if not it.equipment:
            eh = self._hits(low, self.eq_kw)
            if eh:
                it.equipment = eh.most_common(1)[0][0]
        # discipline
        dh = self._hits(low, self.disc_kw)
        if dh:
            it.discipline = dh.most_common(1)[0][0]
        elif it.equipment:
            it.discipline = self.cfg["equipment_discipline"].get(it.equipment, "General")
        # status
        sh = self._hits(low, self.status_kw)
        it.status = self.cfg["default_status"]
        for st in self.cfg["status_order"]:
            if sh.get(st):
                it.status = st
                break
        # is this work at all?
        bare = re.sub(r"[\W_]+", " ", low).strip()
        if low.strip() in self.ignore or bare in self.ignore or (not bare and not it.media):
            it.is_work = False
        elif not (it.unit or it.tags or it.equipment or it.discipline or sh):
            it.is_work = False

    def unknown_words(self, text: str) -> list[str]:
        for rx in self.unit_res:
            text = rx.sub(" ", text)
        words = re.findall(r"[^\W\d_]{4,}", text.lower())
        return [w for w in words if w not in self.stop]


# --------------------------------------------------------------------------
def build_items(raw: list[RawMsg], cfg: dict, order: str, ex: Extractor,
                anonymize: bool, media_dir: str | None) -> tuple[list[Item], Counter]:
    day_shift = timedelta(hours=int(cfg.get("day_start_hour", 0)))
    names: dict[str, str] = OrderedDict()
    stats = Counter()
    items: list[Item] = []
    for r in raw:
        if r.sender is None:
            stats["system"] += 1
            continue
        if any(d in r.text.lower() for d in ex.deleted):
            stats["deleted"] += 1
            continue
        try:
            ts = to_datetime(r.parts, order)
        except ValueError:
            stats["bad_date"] += 1
            continue
        sender = r.sender
        if anonymize:
            names.setdefault(sender, f"Person {len(names) + 1}")
            sender = names[sender]
        text, files = ex.media(r.text)
        if media_dir:
            files = [f if f.startswith("(") else os.path.join(media_dir, f) for f in files]
        day = (ts - day_shift).date().isoformat()
        items.append(Item(ts=ts, day=day, sender=sender, text=text, media=files))
        stats["messages"] += 1

    # merge media-only messages into the nearest text message from the same sender
    window = timedelta(minutes=int(cfg.get("media_merge_minutes", 3)))
    merged: list[Item] = []
    pending: dict[str, list[Item]] = defaultdict(list)
    for it in items:
        if not it.text and it.media:
            pending[it.sender].append(it)
            continue
        for p in pending.pop(it.sender, []):
            if it.ts - p.ts <= window:
                it.media = p.media + it.media
            else:
                pending["__late__"].append(p)
        merged.append(it)
    for rest in pending.values():
        for p in rest:
            host = next((m for m in reversed(merged) if m.sender == p.sender and m.ts <= p.ts
                         and p.ts - m.ts <= window), None)
            if host:
                host.media += p.media
            else:
                merged.append(p)
    merged.sort(key=lambda i: i.ts)

    # classify every message first, so a tag mentioned anywhere with its unit is known
    for it in merged:
        if it.text:
            ex.classify(it)
    tag_unit: dict[str, str] = {}
    for it in merged:
        if it.is_work and it.unit and len(it.tags) == 1 and not any(f.startswith("Several units") for f in it.flags):
            tag_unit.setdefault(it.tags[0], it.unit)

    # fill missing units: same tag seen with a unit, else same sender a little earlier
    inherit = timedelta(minutes=int(cfg.get("inherit_unit_minutes", 90)))
    last_unit: dict[str, tuple[datetime, str, str]] = {}
    optional = set(cfg.get("tag_optional_disciplines", []))
    for it in merged:
        if not it.text and it.media:
            it.is_work = True
            it.status = cfg["default_status"]
            it.discipline = "General"
            it.flags.append("Photo without text")
            continue
        if not it.is_work:
            continue
        if it.unit:
            last_unit[it.sender] = (it.ts, it.unit, it.day)
        else:
            lu = last_unit.get(it.sender)
            known = next((tag_unit[t] for t in it.tags if t in tag_unit), "")
            if known:
                it.unit, it.unit_inferred = known, True
                it.flags.append("Unit taken from another message with the same tag")
            elif lu and lu[2] == it.day and it.ts - lu[0] <= inherit:
                it.unit, it.unit_inferred = lu[1], True
                it.flags.append("Unit taken from the sender's earlier message")
            else:
                it.flags.append("No unit")
        if not it.tags and it.discipline not in optional:
            it.flags.append("No equipment tag")
        if not it.equipment and it.discipline not in optional:
            it.equipment = "Other"
            it.flags.append("Equipment type not recognised")
        if not it.discipline:
            it.discipline = "General"
    return merged, stats


# --------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="1F3A5F")
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F3A5F")
REVIEW_FILL = PatternFill("solid", fgColor="FFF2CC")
STATUS_FILL = {
    "Done": PatternFill("solid", fgColor="D9EAD3"),
    "Issue": PatternFill("solid", fgColor="F4CCCC"),
    "In progress": PatternFill("solid", fgColor="DDEBF7"),
    "Planned": PatternFill("solid", fgColor="EDE7F6"),
}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LOG_COLS = ["Date", "Time", "Sender", "Unit", "Equipment tag", "Equipment type",
            "Discipline", "Status", "Description", "Photos", "Needs review"]
LOG_WIDTHS = [11, 7, 16, 9, 16, 16, 15, 12, 60, 28, 30]
STATUSES = ["Done", "Issue", "In progress", "Planned", "Info"]


def clean(v):
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    return v


def write_table(ws, row: int, headers: list, rows: list, widths: list | None = None,
                status_col: int | None = None, review_col: int | None = None) -> int:
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for r_i, vals in enumerate(rows, row + 1):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r_i, column=c, value=clean(v))
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        if review_col and vals[review_col - 1]:
            ws.cell(row=r_i, column=review_col).fill = REVIEW_FILL
        if status_col:
            f = STATUS_FILL.get(vals[status_col - 1])
            if f:
                ws.cell(row=r_i, column=status_col).fill = f
    if widths:
        for c, w in enumerate(widths, 1):
            cur = ws.column_dimensions[get_column_letter(c)].width or 0
            ws.column_dimensions[get_column_letter(c)].width = max(cur, w)
    return row + len(rows) + 2


def log_row(it: Item) -> list:
    photos = "\n".join(os.path.basename(m) if not m.startswith("(") else m for m in it.media)
    return [it.day, it.ts.strftime("%H:%M"), it.sender, it.unit, ", ".join(it.tags),
            it.equipment, it.discipline, it.status, it.text, photos, "; ".join(it.flags)]


def link_photos(ws, first_row: int, items: list[Item], col: int) -> None:
    for i, it in enumerate(items):
        real = [m for m in it.media if not m.startswith("(") and os.path.exists(m)]
        if real:
            cell = ws.cell(row=first_row + i, column=col)
            cell.hyperlink = os.path.abspath(real[0])
            cell.font = Font(color="0563C1", underline="single")


def write_report(path: str, items: list[Item], stats: Counter, src: str, ex: Extractor,
                 day_sheets: bool) -> dict:
    work = [i for i in items if i.is_work]
    days = sorted({i.day for i in items})
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Site Scribe daily report"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = f"Source: {os.path.basename(src)}"
    ws["A3"] = f"Period: {days[0]} to {days[-1]}" if days else "Period: none"
    ws["A4"] = f"Generated: {datetime.now():%Y-%m-%d %H:%M}"
    ws["A5"] = (f"Messages read: {stats['messages']}   Work items: {len(work)}   "
                f"Needs review: {sum(1 for i in work if i.flags)}")

    per_day = []
    for d in days:
        di = [i for i in work if i.day == d]
        st = Counter(i.status for i in di)
        per_day.append([d, sum(1 for i in items if i.day == d), len(di)] +
                       [st.get(s, 0) for s in STATUSES] +
                       [sum(1 for i in di if i.flags), sum(len(i.media) for i in di)])
    row = 7
    ws.cell(row=row, column=1, value="Per day").font = Font(bold=True)
    row = write_table(ws, row + 1, ["Date", "Messages", "Work items"] + STATUSES +
                      ["Needs review", "Photos"], per_day,
                      [12, 10, 11, 8, 8, 11, 9, 8, 13, 8])

    discs = sorted({i.discipline for i in work})
    ws.cell(row=row, column=1, value="Work items per discipline").font = Font(bold=True)
    drows = [[d] + [sum(1 for i in work if i.day == d and i.discipline == x) for x in discs] for d in days]
    row = write_table(ws, row + 1, ["Date"] + discs, drows)

    units = sorted({i.unit or "(no unit)" for i in work})
    ws.cell(row=row, column=1, value="Status per unit (whole period)").font = Font(bold=True)
    urows = [[u] + [sum(1 for i in work if (i.unit or "(no unit)") == u and i.status == s) for s in STATUSES]
             for u in units]
    row = write_table(ws, row + 1, ["Unit"] + STATUSES, urows)

    issues = [i for i in work if i.status == "Issue"]
    ws.cell(row=row, column=1, value="Open issues").font = Font(bold=True)
    write_table(ws, row + 1, ["Date", "Time", "Unit", "Equipment tag", "Description"],
                [[i.day, i.ts.strftime("%H:%M"), i.unit, ", ".join(i.tags), i.text] for i in issues])
    for c in range(1, 12):
        ws.column_dimensions[get_column_letter(c)].width = max(ws.column_dimensions[get_column_letter(c)].width or 0, 12)
    ws.column_dimensions["E"].width = 50

    # Log
    lg = wb.create_sheet("Log")
    write_table(lg, 1, LOG_COLS, [log_row(i) for i in work], LOG_WIDTHS, status_col=8, review_col=11)
    link_photos(lg, 2, work, 10)
    lg.freeze_panes = "A2"
    lg.auto_filter.ref = f"A1:{get_column_letter(len(LOG_COLS))}{len(work) + 1}"

    # Review
    rv = wb.create_sheet("Review")
    need = [i for i in work if i.flags]
    write_table(rv, 1, LOG_COLS, [log_row(i) for i in need], LOG_WIDTHS, status_col=8, review_col=11)
    rv.freeze_panes = "A2"

    # Words to map
    wm = wb.create_sheet("Words to map")
    wc, example = Counter(), {}
    for i in work:
        if i.equipment == "Other":
            for w in ex.unknown_words(i.text):
                wc[w] += 1
                example.setdefault(w, i.text)
    wm["A1"] = ("Frequent words in rows whose equipment type was not recognised. "
                "Add the useful ones to equipment_keywords in your config, then run again.")
    wm["A1"].font = Font(italic=True)
    write_table(wm, 3, ["Word", "Times", "Example message"],
                [[w, n, example[w]] for w, n in wc.most_common(50)], [20, 8, 80])

    # Day sheets
    if day_sheets:
        for d in days[:60]:
            di = sorted((i for i in work if i.day == d), key=lambda i: (i.unit or "zzz", i.ts))
            ds = wb.create_sheet(f"Day {d}"[:31])
            ds["A1"] = f"Daily report {d}"
            ds["A1"].font = TITLE_FONT
            st = Counter(i.status for i in di)
            ds["A2"] = (f"Work items: {len(di)}   " + "   ".join(f"{s}: {st.get(s, 0)}" for s in STATUSES) +
                        f"   Needs review: {sum(1 for i in di if i.flags)}")
            write_table(ds, 4, LOG_COLS, [log_row(i) for i in di], LOG_WIDTHS, status_col=8, review_col=11)
            link_photos(ds, 5, di, 10)
            ds.freeze_panes = "A5"
    wb.save(path)
    return {
        "report": os.path.abspath(path),
        "period": [days[0], days[-1]] if days else [],
        "messages": stats["messages"],
        "work_items": len(work),
        "needs_review": len(need),
        "per_day": {r[0]: dict(zip(["messages", "work_items"] + STATUSES + ["needs_review", "photos"], r[1:]))
                    for r in per_day},
        "unknown_words": [w for w, _ in wc.most_common(15)],
        "skipped": {k: v for k, v in stats.items() if k != "messages"},
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("chat", help="WhatsApp export: the .txt file or the .zip WhatsApp produced")
    ap.add_argument("-o", "--output", help="Excel file to write (default: <chat>_report.xlsx)")
    ap.add_argument("--config", help="Your own keyword JSON, merged on top of the default")
    ap.add_argument("--media-dir", help="Folder holding the exported photos, to link them")
    ap.add_argument("--date-order", default="auto", choices=["auto", "DMY", "MDY", "YMD"])
    ap.add_argument("--anonymize", action="store_true", help="Replace sender names with Person 1, 2, ...")
    ap.add_argument("--from", dest="date_from", help="First day to include, YYYY-MM-DD")
    ap.add_argument("--to", dest="date_to", help="Last day to include, YYYY-MM-DD")
    ap.add_argument("--keep-chat", action="store_true", help="Also list small talk in the log")
    ap.add_argument("--no-day-sheets", action="store_true")
    ap.add_argument("--json", help="Also write a short JSON summary here")
    a = ap.parse_args(argv)

    cfg = load_config(a.config)
    text, zip_media = read_chat(a.chat)
    raw = split_messages(text)
    if not raw:
        sys.exit("No WhatsApp messages found. Is this a WhatsApp 'Export chat' file?")
    order = detect_order(raw, a.date_order)
    guessed = order.endswith("?")
    order = order.rstrip("?")
    ex = Extractor(cfg)
    items, stats = build_items(raw, cfg, order, ex, a.anonymize, a.media_dir)
    if a.date_from:
        items = [i for i in items if i.day >= a.date_from]
    if a.date_to:
        items = [i for i in items if i.day <= a.date_to]
    if a.keep_chat:
        for i in items:
            if not i.is_work:
                i.is_work, i.status, i.discipline = True, "Info", i.discipline or "General"
    out = a.output or os.path.splitext(a.chat)[0] + "_report.xlsx"
    summary = write_report(out, items, stats, a.chat, ex, not a.no_day_sheets)
    summary["date_order"] = order
    if guessed:
        summary["date_order_guessed"] = True
        print(f"Note: every day number in this chat is 12 or less, so the date order was guessed as {order}. "
              "Check one date against the chat and rerun with --date-order if it is wrong.", file=sys.stderr)
    if zip_media:
        summary["media_in_zip"] = len(zip_media)
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(summary, f, ensure_ascii=False, indent=2)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""Turn a WhatsApp group export into daily PDF field reports and an Excel log.

Field crews already report in WhatsApp: "arrived", photos, "need a breaker",
"done". This tool reads the exported chat (Android or iPhone, .txt or .zip,
any date format) and produces for each day:

  * a PDF report: KPIs, summary, job status, issues and material requests,
    safety notes, a photo log with captions, and the full message timeline
  * one Excel log for all days: Messages, Jobs and Daily sheets

Photo captions are kept with their photo, multi-line messages stay in one
piece, and messages without a job number inherit the sender's last job.

    python field_report.py samples/chat_export
    python field_report.py "WhatsApp Chat - Crew.zip" --crew "North District"
    python field_report.py export_folder --date-order dmy --ai
"""
import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from collections import OrderedDict
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import CondPageBreak, Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

ROOT = Path(__file__).resolve().parent
DEFAULT_MODEL = "claude-haiku-5-5"
MEDIA_EXT = r"(?:jpe?g|png|webp|heic|gif|mp4|mov|3gp|opus|ogg|m4a|pdf|docx?|xlsx?)"
ATTACHED_WORDS = r"file attached|dosya ekli|datei angehängt|archivo adjunto|fichier joint|arquivo anexado|file allegato"
ANDROID = re.compile(
    r"^(?P<date>\d{1,4}[./-]\d{1,2}[./-]\d{1,4}),?\s+(?P<time>\d{1,2}[:.]\d{2}(?:[:.]\d{2})?(?:\s*[APap]\.?\s?[Mm]\.?)?)\s+-\s+(?P<rest>.*)$")
IOS = re.compile(
    r"^\u200e?\[(?P<date>\d{1,4}[./-]\d{1,2}[./-]\d{1,4}),?\s+(?P<time>\d{1,2}[:.]\d{2}(?:[:.]\d{2})?(?:\s*[APap]\.?\s?[Mm]\.?)?)\]\s+(?P<rest>.*)$")
ANDROID_FILE = re.compile(rf"^(?P<file>[^\n]+?\.{MEDIA_EXT})\s+\((?:{ATTACHED_WORDS})\)\s*(?P<caption>.*)$", re.I | re.S)
IOS_FILE = re.compile(rf"\u200e?<(?:attached|ekli|anexo|angehängt|pièce jointe):\s*(?P<file>[^>]+)>", re.I)
OMITTED = re.compile(r"<media omitted>|<medya dahil edilmedi>|\b(?:image|video|audio|sticker|document|GIF) omitted\b|görüntü dahil edilmedi", re.I)
STATUS_COLORS = {"Completed": "#15803D", "Open issue": "#B91C1C", "Waiting for parts": "#B45309",
                 "In progress": "#1D4ED8", "Planned": "#6B7280"}


# ---------------------------------------------------------------- loading and parsing

def find_chat(source, workdir):
    """Accept a .zip, a .txt or a folder. Returns (chat_txt_path, media_folder)."""
    source = Path(source)
    if source.suffix.lower() == ".zip":
        with zipfile.ZipFile(source) as z:
            z.extractall(workdir)
        source = Path(workdir)
    if source.is_file():
        return source, source.parent
    txts = sorted(source.glob("*.txt"))
    preferred = [t for t in txts if t.name == "_chat.txt" or t.name.lower().startswith("whatsapp")]
    if not (preferred or txts):
        raise FileNotFoundError(f"No chat .txt file found in {source}")
    return (preferred or txts)[0], source


def date_order(date_strings):
    """Guess dmy / mdy / ymd from all dates in the file."""
    firsts, seconds = [], []
    for s in date_strings:
        parts = re.split(r"[./-]", s)
        if len(parts[0]) == 4:
            return "ymd"
        firsts.append(int(parts[0]))
        seconds.append(int(parts[1]))
    if any(v > 12 for v in firsts):
        return "dmy"
    if any(v > 12 for v in seconds):
        return "mdy"
    return None


def to_datetime(d, t, order):
    parts = [int(p) for p in re.split(r"[./-]", d)]
    if order == "ymd":
        y, m, dd = parts
    elif order == "mdy":
        m, dd, y = parts
    else:
        dd, m, y = parts
    if y < 100:
        y += 2000
    t = t.replace("\u202f", " ").replace("\u00a0", " ").strip()
    ampm = re.search(r"([APap])\.?\s?[Mm]\.?$", t)
    nums = [int(x) for x in re.findall(r"\d+", t)]
    h, mi = nums[0], nums[1]
    s = nums[2] if len(nums) > 2 else 0
    if ampm:
        h = h % 12 + (12 if ampm.group(1).lower() == "p" else 0)
    return datetime(y, m, dd, h, mi, s)


def parse_chat(text, order="auto"):
    """Return a list of messages: {dt, sender, text, file, omitted}."""
    raw = []
    for line in text.replace("\r\n", "\n").split("\n"):
        line = line.replace("\u200e", "").replace("\u200f", "") if line.startswith(("\u200e", "\u200f")) else line
        m = ANDROID.match(line) or IOS.match(line.lstrip("\u200e"))
        if m:
            raw.append([m.group("date"), m.group("time"), m.group("rest")])
        elif raw:
            raw[-1][2] += "\n" + line
    if order == "auto":
        order = date_order([r[0] for r in raw]) or "mdy"
    messages = []
    for d, t, rest in raw:
        if ": " not in rest.split("\n")[0]:
            continue
        sender, body = rest.split(": ", 1)
        body = body.strip().strip("\u200e")
        msg = {"dt": to_datetime(d, t, order), "sender": sender.strip("\u200e ").strip(), "text": body,
               "file": None, "omitted": False}
        a = ANDROID_FILE.match(body)
        i = IOS_FILE.search(body)
        if a:
            msg["file"], msg["text"] = a.group("file").strip(), a.group("caption").strip()
        elif i:
            msg["file"], msg["text"] = i.group("file").strip(), IOS_FILE.sub("", body).strip()
        elif OMITTED.search(body):
            msg["omitted"], msg["text"] = True, ""
        messages.append(msg)
    return messages, order


# ---------------------------------------------------------------- understanding the messages

def compile_keywords(cfg):
    out = {}
    for cat, words in cfg["categories"].items():
        alts = "|".join(re.escape(w).replace(r"\ ", r"\s+") for w in sorted(set(words), key=len, reverse=True))
        out[cat] = re.compile(rf"(?<![\w]){alts}(?![\w])", re.I)
    return out


def enrich(messages, cfg):
    job_rx = re.compile(cfg["job_pattern"])
    kw = compile_keywords(cfg)
    limit = timedelta(minutes=cfg.get("inherit_job_minutes", 180))
    last_job = {}
    for m in messages:
        text = m["text"] or ""
        jobs = list(OrderedDict.fromkeys(j.replace(" ", "-").upper() for j in job_rx.findall(text)))
        tags = [c for c in cfg["priority"] if kw[c].search(text)]
        if "Issue" in tags and "Completed" in tags:
            tags.remove("Completed")
        if "Completed" in tags and "Started" in tags:
            tags.remove("Started")
        m["tags"] = tags
        m["jobs"] = jobs
        m["inferred"] = False
        if len(jobs) > 1 and not tags:
            m["type"] = "Plan"
        elif tags:
            m["type"] = tags[0]
        elif m["file"] or m["omitted"]:
            m["type"] = "Photo"
        else:
            m["type"] = "Info"
        if not jobs:
            prev = last_job.get(m["sender"])
            if prev and m["dt"] - prev[1] <= limit and m["dt"].date() == prev[1].date():
                m["jobs"], m["inferred"] = [prev[0]], True
        if len(m["jobs"]) == 1:
            last_job[m["sender"]] = (m["jobs"][0], m["dt"])
        m["job"] = ", ".join(m["jobs"])
    return messages


def job_states(messages, until=None):
    """Status of every job after the messages up to the end of `until` (a date)."""
    jobs = OrderedDict()
    for m in messages:
        if until and m["dt"].date() > until:
            break
        for j in m["jobs"]:
            s = jobs.setdefault(j, {"job": j, "status": "Planned", "first": m["dt"], "last": m["dt"],
                                    "techs": [], "note": "", "issue_note": "", "photos": 0, "messages": 0})
            s["last"] = m["dt"]
            s["messages"] += 1
            s["photos"] += 1 if m["file"] else 0
            meaningful = bool(m["tags"]) or bool(m["file"])
            if meaningful and m["sender"] not in s["techs"]:
                s["techs"].append(m["sender"])
            if meaningful and m["text"]:
                s["note"] = m["text"]
            if "Issue" in m["tags"] and m["text"]:
                s["issue_note"] = m["text"]
            if len(m["jobs"]) > 1:
                continue
            st, tags = s["status"], m["tags"]
            if "Completed" in tags and "Issue" not in tags:
                s["status"] = "Completed"
            elif "Issue" in tags:
                s["status"] = "Open issue"
            elif "Material" in tags and st != "Open issue":
                s["status"] = "Waiting for parts"
            elif "Started" in tags and st in ("Planned", "Completed"):
                s["status"] = "In progress"
    return jobs


def without_job(text, job):
    text = text or ""
    return text[len(job):].lstrip(" :-,") if job and text.upper().startswith(job) else text


def rule_summary(day_msgs, states, carried):
    done = [j for j, s in states.items() if s["status"] == "Completed" and s["last"].date() == day_msgs[0]["dt"].date()]
    lines = []
    if done:
        lines.append(f"<b>Completed ({len(done)}):</b> " + ", ".join(done))
    for j, s in states.items():
        if j not in carried and s["status"] in ("Open issue", "Waiting for parts", "In progress"):
            note = s["issue_note"] if s["status"] == "Open issue" and s["issue_note"] else s["note"]
            who = f" ({s['techs'][-1]})" if s["techs"] else ""
            lines.append(f"<b>{s['status']} - {j}:</b> {esc(short(without_job(note, j), 140))}{who}")
    mats = [m for m in day_msgs if "Material" in m["tags"]]
    if mats:
        lines.append(f"<b>Material requests ({len(mats)}):</b> " + "; ".join(
            f"{m['job'] or 'no job'}: {esc(short(without_job(m['text'], m['job']), 70))}" for m in mats))
    safety = [m for m in day_msgs if "Safety" in m["tags"]]
    if safety:
        lines.append(f"<b>Safety ({len(safety)}):</b> " + "; ".join(esc(short(m["text"], 80)) for m in safety))
    if carried:
        lines.append("<b>No update today:</b> " + ", ".join(f"{j} ({s['status'].lower()})" for j, s in carried.items()))
    return lines


def ai_summary(day_msgs, model, client=None):
    import anthropic

    client = client or anthropic.Anthropic()
    log = "\n".join(f"{m['dt']:%H:%M} | {m['sender']} | {m['job'] or '-'} | "
                    f"{'[photo] ' if m['file'] else ''}{m['text']}" for m in day_msgs)
    response = client.messages.create(
        model=model,
        max_tokens=1024,
        system=("You write the daily summary of a field maintenance crew's WhatsApp group for their supervisor. "
                "3-6 short bullets: jobs completed, open problems with job number, owner and next step, "
                "material requests, safety notes. Only use facts from the messages; never invent."),
        messages=[{"role": "user", "content": log}],
        output_config={"format": {"type": "json_schema", "schema": {
            "type": "object", "properties": {"bullets": {"type": "array", "items": {"type": "string"}}},
            "required": ["bullets"], "additionalProperties": False}}},
    )
    text = next(b.text for b in response.content if b.type == "text")
    return [esc(b) for b in json.loads(text)["bullets"]]


# ---------------------------------------------------------------- PDF

def esc(s):
    return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def short(s, n):
    s = " ".join((s or "").split())
    return s if len(s) <= n else s[: n - 3].rstrip() + "..."


def register_fonts():
    candidates = [
        ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ]
    for regular, bold in candidates:
        if Path(regular).exists() and Path(bold).exists():
            pdfmetrics.registerFont(TTFont("Body", regular))
            pdfmetrics.registerFont(TTFont("Body-Bold", bold))
            pdfmetrics.registerFontFamily("Body", normal="Body", bold="Body-Bold", italic="Body", boldItalic="Body-Bold")
            return "Body", "Body-Bold"
    return "Helvetica", "Helvetica-Bold"


FONT, BOLD = register_fonts()
INK, MUTED, LINE = colors.HexColor("#111827"), colors.HexColor("#6B7280"), colors.HexColor("#E5E7EB")
ST = {
    "h1": ParagraphStyle("h1", fontName=BOLD, fontSize=18, leading=22, textColor=INK),
    "sub": ParagraphStyle("sub", fontName=FONT, fontSize=9.5, leading=12, textColor=MUTED),
    "h2": ParagraphStyle("h2", fontName=BOLD, fontSize=11.5, leading=14, textColor=INK, spaceBefore=12, spaceAfter=5),
    "body": ParagraphStyle("body", fontName=FONT, fontSize=8.8, leading=11.5, textColor=INK, alignment=TA_LEFT),
    "small": ParagraphStyle("small", fontName=FONT, fontSize=7.8, leading=9.8, textColor=INK),
    "bullet": ParagraphStyle("bullet", fontName=FONT, fontSize=9, leading=12, textColor=INK, leftIndent=10,
                             bulletIndent=0, spaceAfter=2, bulletFontName=FONT),
    "kpi_n": ParagraphStyle("kpi_n", fontName=BOLD, fontSize=17, leading=20, textColor=INK, alignment=1),
    "kpi_l": ParagraphStyle("kpi_l", fontName=FONT, fontSize=7.5, leading=9, textColor=MUTED, alignment=1),
}


def table(data, widths, header=True, zebra=True):
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    style = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("FONTNAME", (0, 0), (-1, -1), FONT),
             ("FONTSIZE", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 3.5),
             ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5), ("LINEBELOW", (0, 0), (-1, -1), 0.4, LINE)]
    if header:
        style += [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F3F4F6")), ("FONTNAME", (0, 0), (-1, 0), BOLD)]
    if zebra:
        for r in range(2 if header else 1, len(data), 2):
            style.append(("BACKGROUND", (0, r), (-1, r), colors.HexColor("#FAFAFA")))
    t.setStyle(TableStyle(style))
    return t


def photo_flowable(path, max_w, max_h):
    with PILImage.open(path) as im:
        im.thumbnail((1000, 1000))
        w, h = im.size
        tmp = Path(tempfile.gettempdir()) / f"fr_{path.stem}.jpg"
        im.convert("RGB").save(tmp, quality=78)
    scale = min(max_w / w, max_h / h)
    return Image(str(tmp), width=w * scale, height=h * scale)


def day_pdf(path, day, day_msgs, states, carried, summary, crew, media, source_name, ai_used):
    doc = SimpleDocTemplate(str(path), pagesize=letter, leftMargin=0.6 * inch, rightMargin=0.6 * inch,
                            topMargin=0.55 * inch, bottomMargin=0.6 * inch,
                            title=f"Daily Field Report {day:%Y-%m-%d}", author="field_report.py")
    W = letter[0] - 1.2 * inch
    story = [Paragraph("Daily Field Report", ST["h1"]),
             Paragraph(f"{esc(crew)}  ·  {day:%A, %B %d, %Y}  ·  generated {datetime.now():%Y-%m-%d %H:%M}", ST["sub"]),
             Spacer(1, 10)]

    touched = {j: s for j, s in states.items() if s["last"].date() == day}
    kpis = [
        (len(day_msgs), "messages"),
        (len(touched), "jobs updated"),
        (sum(1 for s in touched.values() if s["status"] == "Completed"), "completed"),
        (sum(1 for s in states.values() if s["status"] in ("Open issue", "Waiting for parts")), "open issues"),
        (sum(1 for m in day_msgs if m["file"]), "photos"),
        (sum(1 for m in day_msgs if "Safety" in m["tags"]), "safety notes"),
    ]
    cells = [[Paragraph(str(n), ST["kpi_n"]), Paragraph(label, ST["kpi_l"])] for n, label in kpis]
    k = Table([[c[0] for c in cells], [c[1] for c in cells]], colWidths=[W / 6] * 6)
    k.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.6, LINE), ("INNERGRID", (0, 0), (-1, -1), 0.6, LINE),
                           ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F9FAFB")),
                           ("TOPPADDING", (0, 0), (-1, 0), 7), ("BOTTOMPADDING", (0, 1), (-1, 1), 7)]))
    story += [k, Paragraph("Summary" + (" (AI)" if ai_used else ""), ST["h2"])]
    story += [Paragraph(s, ST["bullet"], bulletText="•") for s in summary] or [Paragraph("No activity.", ST["body"])]

    rows = [["Job", "Status", "Last update", "Technician", "Latest note"]]
    for j, s in list(touched.items()) + list(carried.items()):
        color = STATUS_COLORS.get(s["status"], "#111827")
        status = s["status"] if j in touched else f"{s['status']} (no update)"
        note = s["issue_note"] if s["status"] == "Open issue" and s["issue_note"] else s["note"]
        rows.append([Paragraph(f"<b>{j}</b>", ST["small"]),
                     Paragraph(f'<font color="{color}"><b>{status}</b></font>', ST["small"]),
                     Paragraph(f"{s['last']:%b %d %H:%M}", ST["small"]),
                     Paragraph(esc(", ".join(s["techs"][-2:])), ST["small"]),
                     Paragraph(esc(short(note, 140)), ST["small"])])
    if len(rows) > 1:
        story += [Paragraph("Job status", ST["h2"]), table(rows, [0.9 * inch, 1.05 * inch, 0.85 * inch, 1.05 * inch, W - 3.85 * inch])]

    flagged = [m for m in day_msgs if {"Issue", "Material"} & set(m["tags"])]
    if flagged:
        rows = [["Time", "From", "Job", "Type", "Message"]]
        for m in flagged:
            kind = " + ".join(t for t in ("Issue", "Material") if t in m["tags"])
            rows.append([f"{m['dt']:%H:%M}", Paragraph(esc(m["sender"]), ST["small"]),
                         Paragraph(esc(m["job"] + (" *" if m["inferred"] else "")), ST["small"]),
                         Paragraph(kind, ST["small"]), Paragraph(esc(m["text"]).replace("\n", "<br/>"), ST["small"])])
        story += [Paragraph("Issues and material requests", ST["h2"]),
                  table(rows, [0.5 * inch, 0.95 * inch, 0.8 * inch, 0.85 * inch, W - 3.1 * inch])]

    safety = [m for m in day_msgs if "Safety" in m["tags"]]
    if safety:
        rows = [["Time", "From", "Job", "Note"]] + [
            [f"{m['dt']:%H:%M}", Paragraph(esc(m["sender"]), ST["small"]), Paragraph(esc(m["job"]), ST["small"]),
             Paragraph(esc(m["text"]), ST["small"])] for m in safety]
        story += [Paragraph("Safety notes", ST["h2"]), table(rows, [0.5 * inch, 0.95 * inch, 0.8 * inch, W - 2.25 * inch])]

    photos = [m for m in day_msgs if m["file"] or m["omitted"]]
    if photos:
        story += [CondPageBreak(3.2 * inch), Paragraph("Photo log", ST["h2"])]
        cells = []
        for m in photos:
            p = media / m["file"] if m["file"] else None
            caption = Paragraph(f"<b>{m['dt']:%H:%M} · {esc(m['sender'])} · {esc(m['job'] or 'no job')}"
                                f"{' *' if m['inferred'] else ''}</b><br/>{esc(m['text']) or '<i>no caption</i>'}",
                                ST["small"])
            if p and p.exists() and p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp", ".gif"):
                cells.append([photo_flowable(p, W / 2 - 14, 2.25 * inch), caption])
            else:
                reason = "photo not included in the export" if m["omitted"] or not p or not p.exists() else f"{p.name} (not an image)"
                box = Table([[Paragraph(f"<i>{esc(reason)}</i>", ParagraphStyle("ph", parent=ST["small"], alignment=1,
                                                                                    textColor=MUTED))]],
                            colWidths=[W / 2 - 14], rowHeights=[1.6 * inch])
                box.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F3F4F6")),
                                         ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BOX", (0, 0), (-1, -1), 0.5, LINE)]))
                cells.append([box, caption])
        grid = []
        for i in range(0, len(cells), 2):
            pair = cells[i:i + 2] + ([["", ""]] if len(cells[i:i + 2]) == 1 else [])
            grid.append([pair[0][0], pair[1][0]])
            grid.append([pair[0][1], pair[1][1]])
        g = Table(grid, colWidths=[W / 2, W / 2])
        g.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                               ("BOTTOMPADDING", (0, 0), (-1, -1), 6), ("LEFTPADDING", (0, 0), (-1, -1), 4)]))
        story.append(g)

    story += [PageBreak(), Paragraph("All messages", ST["h2"])]
    rows = [["Time", "From", "Job", "Type", "Message"]]
    for m in day_msgs:
        text = esc(m["text"]).replace("\n", "<br/>")
        if m["file"]:
            text = f"<i>[photo {esc(m['file'])}]</i> " + text
        if m["omitted"]:
            text = "<i>[media not in export]</i>"
        rows.append([f"{m['dt']:%H:%M}", Paragraph(esc(m["sender"]), ST["small"]),
                     Paragraph(esc(m["job"] + (" *" if m["inferred"] else "")), ST["small"]),
                     Paragraph(m["type"], ST["small"]), Paragraph(text, ST["small"])])
    story.append(table(rows, [0.5 * inch, 0.95 * inch, 0.9 * inch, 0.88 * inch, W - 3.23 * inch]))
    story.append(Spacer(1, 6))
    story.append(Paragraph("* job number taken from the sender's previous message (no number in this message).", ST["sub"]))

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont(FONT, 7.5)
        canvas.setFillColor(MUTED)
        canvas.drawString(0.6 * inch, 0.38 * inch, f"Source: {source_name}")
        canvas.drawRightString(letter[0] - 0.6 * inch, 0.38 * inch, f"Page {doc_.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


# ---------------------------------------------------------------- Excel

def excel(path, messages, final_states, days, report_names):
    wb = Workbook()
    head = PatternFill("solid", start_color="111827")

    def header(ws, widths):
        for c in ws[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF")
            c.fill = head
            c.alignment = Alignment(vertical="center")
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "Messages"
    ws.append(["Date", "Time", "From", "Job", "Job source", "Type", "Tags", "Message", "Photo"])
    for m in messages:
        ws.append([m["dt"].date(), m["dt"].strftime("%H:%M"), m["sender"], m["job"],
                   "inferred" if m["inferred"] else ("text" if m["job"] else ""), m["type"],
                   ", ".join(m["tags"]), m["text"] if not m["omitted"] else "[media not in export]", m["file"] or ""])
        r = ws.max_row
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        if m["file"]:
            ws.cell(row=r, column=9).hyperlink = f"photos/{m['file']}"
            ws.cell(row=r, column=9).font = Font(name="Arial", color="1D4ED8", underline="single")
        ws.cell(row=r, column=8).alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if not c.hyperlink:
                c.font = Font(name="Arial")
    header(ws, [11, 7, 15, 12, 10, 11, 18, 70, 26])
    ws.auto_filter.ref = ws.dimensions
    n = ws.max_row

    js = wb.create_sheet("Jobs")
    js.append(["Job", "Status", "First seen", "Last update", "Technicians", "Messages", "Photos", "Latest note"])
    fills = {"Completed": "DCFCE7", "Open issue": "FEE2E2", "Waiting for parts": "FEF3C7", "In progress": "DBEAFE"}
    for j, s in final_states.items():
        js.append([j, s["status"], s["first"], s["last"], ", ".join(s["techs"]), s["messages"], s["photos"], s["note"]])
        r = js.max_row
        js.cell(row=r, column=3).number_format = "yyyy-mm-dd hh:mm"
        js.cell(row=r, column=4).number_format = "yyyy-mm-dd hh:mm"
        if s["status"] in fills:
            js.cell(row=r, column=2).fill = PatternFill("solid", start_color=fills[s["status"]])
    for row in js.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", bold=c.column == 1)
    header(js, [12, 17, 17, 17, 28, 10, 8, 70])
    js.auto_filter.ref = js.dimensions

    ds = wb.create_sheet("Daily")
    ds.append(["Date", "Messages", "Completed", "Issues", "Material requests", "Safety notes", "Photos", "Report"])
    for i, d in enumerate(days, start=2):
        rng = f"Messages!$A$2:$A${n}"
        ds.append([d,
                   f"=COUNTIF({rng},A{i})",
                   f'=COUNTIFS({rng},A{i},Messages!$F$2:$F${n},"Completed")',
                   f'=COUNTIFS({rng},A{i},Messages!$G$2:$G${n},"*Issue*")',
                   f'=COUNTIFS({rng},A{i},Messages!$G$2:$G${n},"*Material*")',
                   f'=COUNTIFS({rng},A{i},Messages!$G$2:$G${n},"*Safety*")',
                   f'=COUNTIFS({rng},A{i},Messages!$I$2:$I${n},"?*")',
                   report_names[d]])
        ds.cell(row=i, column=1).number_format = "yyyy-mm-dd"
        ds.cell(row=i, column=8).hyperlink = f"reports/{report_names[d]}"
    total = len(days) + 2
    ds.append(["Total"] + [f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}{total - 1})" for c in range(2, 8)] + [""])
    for row in ds.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", bold=c.row == total, color="1D4ED8" if c.hyperlink else None,
                          underline="single" if c.hyperlink else None)
    header(ds, [12, 11, 11, 9, 17, 13, 9, 34])
    wb.move_sheet("Daily", offset=-2)
    wb.active = 0
    wb.save(path)


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="WhatsApp export -> daily PDF reports + Excel log")
    ap.add_argument("source", nargs="?", default=str(ROOT / "samples" / "chat_export"),
                    help="export folder, .zip or chat .txt")
    ap.add_argument("--out", default=str(ROOT / "output"))
    ap.add_argument("--crew", default=None, help="name printed on the reports (default: from the file name)")
    ap.add_argument("--date-order", choices=["auto", "dmy", "mdy", "ymd"], default="auto")
    ap.add_argument("--config", default=str(ROOT / "config" / "keywords.json"))
    ap.add_argument("--ai", action="store_true", help="write the daily summary with Claude (needs ANTHROPIC_API_KEY)")
    ap.add_argument("--model", default=os.environ.get("CLAUDE_MODEL", DEFAULT_MODEL))
    args = ap.parse_args()

    t0 = time.perf_counter()
    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    workdir = tempfile.mkdtemp(prefix="wa_export_")
    try:
        chat_file, media = find_chat(args.source, workdir)
        messages, order = parse_chat(chat_file.read_text(encoding="utf-8-sig"), args.date_order)
        if not messages:
            print("No messages found. Is this a WhatsApp 'Export chat' file?")
            sys.exit(1)
        enrich(messages, cfg)
        crew = args.crew or re.sub(r"(?i)^whatsapp chat (?:with|-)\s*", "", chat_file.stem).strip() or "Field team"
        if args.ai and not os.environ.get("ANTHROPIC_API_KEY"):
            print("--ai needs ANTHROPIC_API_KEY; using the rule-based summary instead.")
            args.ai = False

        out = Path(args.out)
        (out / "reports").mkdir(parents=True, exist_ok=True)
        (out / "photos").mkdir(exist_ok=True)
        for m in messages:
            if m["file"] and (media / m["file"]).exists():
                shutil.copy2(media / m["file"], out / "photos" / m["file"])

        days = sorted({m["dt"].date() for m in messages})
        report_names = {}
        for d in days:
            day_msgs = [m for m in messages if m["dt"].date() == d]
            states = job_states(messages, until=d)
            carried = {j: s for j, s in states.items()
                       if s["last"].date() < d and s["status"] in ("Open issue", "Waiting for parts", "In progress")}
            day_states = {j: s for j, s in states.items() if s["last"].date() == d or j in carried}
            summary = None
            if args.ai:
                try:
                    summary = ai_summary(day_msgs, args.model)
                except Exception as exc:
                    print(f"AI summary failed for {d}: {exc}. Using rule-based summary.")
            ai_used = summary is not None
            summary = summary or rule_summary(day_msgs, day_states, carried)
            name = f"Field_Report_{d:%Y-%m-%d}.pdf"
            report_names[d] = name
            day_pdf(out / "reports" / name, d, day_msgs, day_states, carried, summary, crew, media,
                    chat_file.name, ai_used)
        final = job_states(messages)
        excel(out / "field_log.xlsx", messages, final, days, report_names)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)

    open_jobs = [j for j, s in final.items() if s["status"] in ("Open issue", "Waiting for parts", "In progress")]
    print(f"Chat       : {chat_file.name}  (date order: {order})")
    print(f"Messages   : {len(messages)}  |  days: {len(days)}  |  photos: {sum(1 for m in messages if m['file'])}")
    print(f"Jobs       : {len(final)}  |  completed: {sum(s['status'] == 'Completed' for s in final.values())}  "
          f"|  still open: {', '.join(open_jobs) or 'none'}")
    for d in days:
        print(f"Report     : {out / 'reports' / report_names[d]}")
    print(f"Excel log  : {out / 'field_log.xlsx'}")
    print(f"Done in {time.perf_counter() - t0:.1f} s")


if __name__ == "__main__":
    main()

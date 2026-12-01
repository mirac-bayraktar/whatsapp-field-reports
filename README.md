# WhatsApp Field Reports → Daily PDF + Excel

Field crews already report in WhatsApp: "arrived", photos, "need a 20A breaker", "done". This tool turns the exported group chat into a **daily PDF report for each day** and **one Excel log**. Supervisors and clients get a clean report, and the crew keeps working the way it already does.

![Before and after](docs/preview.png)

**Sample run:** 3 days, 39 messages, 9 photos → 3 PDF reports + Excel log in 0.2 s. All 8 jobs were tracked from "arrived" to "completed". The open issue on WO-24026 (leaking valve) shows as **Open issue** on day 1 and as **Completed** on day 2.

## What's in each daily report

- **KPIs:** messages, jobs updated, completed, open issues, photos, safety notes
- **Summary:** completed jobs, open problems with owner, material requests, safety notes, and jobs with **no update today**. The summary is rule-based, or written by Claude with `--ai`
- **Job status** table (Planned → In progress → Waiting for parts / Open issue → Completed)
- **Issues and material requests**, **safety notes**
- **Photo log:** every photo with its caption, time, sender and job number
- **Full timeline** of the day's messages

The Excel log has **Daily** (formulas, with links to each PDF), **Messages** (with photo links) and **Jobs** sheets.

## What makes it reliable

- Reads **Android and iPhone** exports, `.zip` or `.txt`, 12h/24h clocks, and works out the date order (`11/18/26` vs `18.11.26`) by itself
- **Photo captions stay with their photo.** Multi-line messages stay in one piece. `<Media omitted>` is handled
- Job numbers (`WO-24017`, `JOB 123`…) are detected. A message without a number ("After cleaning") inherits the sender's last job and is marked `*`
- Keywords live in [`config/keywords.json`](config/keywords.json). English and Turkish are included, and you can add any language or your own job-number pattern
- Runs locally. Only the optional AI summary sends that day's message text to the Claude API

## Quick start

```bash
pip install -r requirements.txt
python field_report.py                                  # sample export in samples/chat_export
python field_report.py "WhatsApp Chat - Crew.zip" --crew "North District"
python field_report.py export/ --date-order dmy --ai    # Claude writes the summary (needs ANTHROPIC_API_KEY)
```

To export a chat on the phone: open the group → ⋮ / contact name → **Export chat** → *Include media*.

On Windows, double-click `run_demo.bat`. Tests: `python -m pytest tests` (the AI test uses a mocked API).

## Output

```
output/
├── reports/Field_Report_2026-11-18.pdf …
├── field_log.xlsx
└── photos/            copied from the export, linked from Excel
```

Sample results are in [`output_example/`](output_example).

## Easy to extend

Run it every evening on a schedule, email the PDF to the client, post open issues to Slack or Teams, read Telegram exports, or push the job status to Google Sheets or a CMMS.

## Tech

Python · ReportLab · openpyxl · Pillow · Anthropic Claude API (optional, structured outputs).

All sample data (crew, customers, job numbers, photos) is fictional.

---

Want your team's chat turned into reports automatically? **[Upwork profile](https://www.upwork.com/freelancers/miracautomation)**

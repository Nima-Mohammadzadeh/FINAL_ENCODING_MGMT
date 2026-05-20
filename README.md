# Job Manager — Starport / MCC

Flask + SQLite encoding job management. Runs on Windows, Mac, and Linux.

## Quick Start

**Windows:** double-click `run.bat`

**Mac / Linux:** `bash run.sh`  (or `python3 app.py`)

Then open **http://127.0.0.1:5050**

---

## Configuration — `config.ini`

Leave paths **blank** for local/home testing (data stays next to `app.py`). Fill them in for production.

```ini
[paths]
# Windows shop floor
database        = Z:\3 Encoding and Printing Files\Operations\local.db
serial_registry = Z:\3 Encoding and Printing Files\Operations\serial_registry
z_drive_base    = Z:\3 Encoding and Printing Files\Customers Encoding Files
checklist_pdf   = Z:\Checklists & Spreadsheets\Encoding Checklist V4.1.pdf

# Mac with mounted share
# database        = /Volumes/Operations/local.db
# serial_registry = /Volumes/Operations/serial_registry
# z_drive_base    = /Volumes/CustomerFiles

# Home testing — leave blank:
# database        =
# serial_registry =
# z_drive_base    =

[server]
host = 0.0.0.0
port = 5050
```

Restart app.py after editing.

---

## Home / Testing Mode

Blank paths → everything stored locally:
- Database: `local.db` next to `app.py`
- Serials: `serial_registry/` next to `app.py`
- Job folders: `~/Documents/JobManager/Customers/`

All features work. Swap in real paths in `config.ini` to go live.

---

## Auto-Start

**Windows — Task Scheduler:**
- Program: `pythonw` · Arguments: `C:\JobManager\app.py` · Trigger: At log on

**Mac — launchd:**
```bash
# Create ~/Library/LaunchAgents/com.jobmanager.plist then:
launchctl load ~/Library/LaunchAgents/com.jobmanager.plist
```

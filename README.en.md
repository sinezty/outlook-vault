<div align="center">

# Outlook Vault

**Offline attachment archiver and full-text document search for Outlook Classic**

[🇹🇷 Türkçe](README.md) · 🇬🇧 **English**

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0078D6?style=flat-square&logo=windows)](https://www.microsoft.com/windows)
[![Outlook](https://img.shields.io/badge/Outlook-Classic%20(MAPI%2FCOM)-0072C6?style=flat-square&logo=microsoftoutlook)](https://www.microsoft.com)
[![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org)
[![Search](https://img.shields.io/badge/FTS5-SQLite-0F80CC?style=flat-square&logo=sqlite&logoColor=white)](https://www.sqlite.org/fts5.html)
[![Version](https://img.shields.io/badge/v2.3.0-2563EB?style=flat-square)](#)
[![License](https://img.shields.io/badge/License-MIT-16A34A?style=flat-square)](LICENSE)

</div>

---

## What It Does

Searching for old attachments in Outlook is slow and often returns dozens of unrelated emails.

Outlook Vault downloads all attachments from your Outlook Classic mailbox into a local folder structure on the first run and deduplicates identical files using MD5. After that, a daily background task syncs only newly arrived messages. You can search across filenames, senders, recipients, subjects, notes, and text inside documents completely offline.

Everything stays on your local disk in a SQLite database and static files. Nothing is uploaded anywhere.

---

## Screenshots

![Outlook Vault Main View](docs/screenshot-main.png)

![Search and Context Menu](docs/screenshot-context.png)

---

## Features

- Full initial mailbox archive followed by incremental sync for new emails only.
- MD5 deduplication keeps a single file on disk while preserving every email link in the catalog.
- SQLite FTS5 full-text search across `.pdf`, `.docx`, `.doc`, `.xlsx`, `.xlsm`, `.xls`, `.pptx`, `.vsdx`, and `.csv` files with snippet previews.
- Multi-column diacritic-insensitive search (e.g., `HLD Faruk` matches across filename, sender, and subject at once).
- System tray web UI (`OutlookVaultUI.exe`) with TR/EN language switch, column reorder/resize/visibility picker, same-mail attachments list, `#tag` notes, bulk ZIP export, and Save As.
- Open the original email directly in Outlook Classic from any archived file.
- Interactive `--setup` wizard to pick file categories (Office/PDF, CAD, images, archives, custom extensions, or all), folder layout, and excluded folders.
- Automatic `.db.gz` database backups before sync, plus missing-file detection and recovery from Outlook.

---

## Quick Start

### 1. Setup

```powershell
.\OutlookVaultSync.exe --setup
```

The wizard creates `config.json` with your output path, folder layout, file types, excluded Outlook folders, and daily schedule.

### 2. Initial Sync & Full-Text Index

```powershell
.\OutlookVaultSync.exe
.\OutlookVaultSync.exe index
```

### 3. Open the UI

Run `OutlookVaultUI.exe`. It sits in the system tray and opens the archive in your browser. Use the **Start with Windows** toggle in the header for autostart, or install it as a PWA from your browser.

---

## Commands (`OutlookVaultSync.exe`)

| Command | Description |
| --- | --- |
| `OutlookVaultSync.exe` | Sync new emails, back up DB, update FTS5 index and WebUI |
| `OutlookVaultSync.exe --setup` | Launch setup wizard (`config.json`) |
| `OutlookVaultSync.exe status` | Check DB vs disk consistency, missing files, and archive stats |
| `OutlookVaultSync.exe index` | Build or update FTS5 full-text index (`--rebuild` from scratch) |
| `OutlookVaultSync.exe repair --sync` | Reset missing file records and re-download them from Outlook |
| `OutlookVaultSync.exe verify` | Run MD5 integrity check on all archived files |
| `OutlookVaultSync.exe backup` | Create a compressed `.db.gz` database backup |
| `OutlookVaultSync.exe restore --list` | List backups (`--file <name>` to restore) |
| `OutlookVaultSync.exe ui` | Rebuild `index.html` and `archive_data.js` |
| `OutlookVaultSync.exe folders` | List Outlook folders and include/exclude status |

---

## Daily Background Sync

- Install: `install_scheduler.bat` (daily at `13:00`, runs at startup if missed)
- Remove: `remove_scheduler.bat`
- Log file: `logs/last_run.log`

---

## Build from Source

Requirements: Windows 10/11, Python 3.11+, and Outlook Classic.

```powershell
pip install -r requirements.txt
.\dev\build_all.bat
```

---

## License

[MIT](LICENSE) — Copyright © 2027 Barış Yiğit

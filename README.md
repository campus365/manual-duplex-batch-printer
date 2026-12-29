# Manual Duplex Batch Printer (Windows)

A lightweight, zero-bloat Python + Single-Page HTML local web app for **automated manual double-sided (duplex) batch printing** on single-sided Windows printers (tested with **HP Ink Tank Wireless 410**).

## Why This Exists
- **Zero Paper Waste:** Prints multi-file PDF queues double-sided on simplex printers by splitting into **Pass 1 (Odd pages)** and **Pass 2 (Even pages)**, automatically padding any odd-page-count PDF with 1 blank back page so every new document starts cleanly on a fresh front sheet.
- **Anti-Hang Safe Spooling (10-Page Chunks):** Sends at most `10` pages per Windows print job with a configurable cooldown between chunks so Wi-Fi/inkjet spoolers never hang.
- **Anti-Double-Feed Flip-Sets (20 Sheets/Set):** Automatically slices large jobs into manageable 20-sheet stacks so rear-feed trays never overload or double-feed.
- **Reverse-Stack & Book-Order Presets:** Supports face-up reverse-stack printers (including drivers that print last-page-first), face-down lasers, and custom Pass 1 / Pass 2 order toggles.
- **Automated Flip Alerts:** Plays an audible Windows chime + desktop popup + browser alert + writes `print_status.json` when Pass 1 completes, waiting until you flip the stack and click **Continue Pass 2**.
- **Built-in 8-Page (4-Sheet) Verification Test Mode:** Generates 3 labeled mini-PDFs (`3p + 1 auto-pad`, `2p`, `2p` = 8 logical pages / 4 physical sheets) with alignment check boxes so you can verify your printer's flip orientation in 30 seconds before printing big jobs.
- **Instant Double-Feed Recovery API:** Abort mid-Pass-2 and resume from any specific even page via `/api/resume_pass2_from_page`.

## Quick Start (Windows)
```powershell
pip install -r requirements.txt
python duplex_printer_app.py
```
Or double-click `START_DUPLEX_PRINTER.bat`, then open **http://localhost:8765**.

## REST API (for Automation / AI Agents)
- `GET /api/printers` — List available Windows printers
- `GET /api/status` — Live job phase, progress, set summary & logs
- `POST /api/load_test` — Load the 8-page (4-sheet) multi-file verification test
- `POST /api/add_path` — Queue a local PDF (`{"path": "C:\\path\\to\\file.pdf"}`)
- `POST /api/start_pass1` — Start Pass 1 for the current Flip-Set
- `POST /api/start_pass2` — Resume with Pass 2 after flipping the stack
- `POST /api/start_next_set` — Advance to the next 20-sheet Flip-Set
- `POST /api/resume_pass2_from_page` — Recover from a double-feed (`{"from_page": 24}`)
- `POST /api/abort` — Stop after the current batch

## Requirements
- Windows 10 / 11 (uses built-in PowerShell `.NET System.Drawing.Printing.PrintDocument` — no Adobe Reader or third-party PDF viewer required)
- Python 3.9+
- `PyMuPDF`, `reportlab`

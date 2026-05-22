# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

BulkEmailSender is a Windows-only desktop bulk email tool with a web-based UI. It uses a PowerShell HTTP server as the backend and a single-page HTML frontend. No build step is required — the project runs as-is.

**Requirements**: Windows 10/11, Microsoft Excel, Microsoft Outlook (desktop app).

## Running the App

```bat
START.bat
```

Or manually:

```powershell
powershell.exe -ExecutionPolicy Bypass .\server.ps1
```

The server starts on `http://localhost:5000` and opens the browser automatically. Stop with `Ctrl+C` in the PowerShell terminal.

## Architecture

The project is intentionally flat — two main files and a launcher:

```
index.html   — Single-page web frontend (Quill.js rich text editor, vanilla JS)
server.ps1   — PowerShell HTTP backend (System.Net.HttpListener)
START.bat    — Launcher that bypasses execution policy
```

**Request flow:**

```
Browser (index.html)
    ↕ HTTP fetch to localhost:5000
server.ps1 (HttpListener)
    ↕ COM automation
    ├── Excel.Application  (read .xlsx files)
    └── Outlook.Application (compose and send emails)
```

### Backend (`server.ps1`)

Key routes:
- `GET /browse-file` — opens Windows file picker dialog (`System.Windows.Forms.OpenFileDialog`)
- `POST /read-excel` — reads the selected `.xlsx` via Excel COM; returns headers and rows as JSON
- `POST /preview-all` — opens Outlook draft windows for selected rows (no send)
- `POST /send` — loops over selected rows, personalizes templates, sends via Outlook COM

Key functions:
- `Read-Excel-COM()` (lines ~73–108) — opens Excel, reads headers and rows, quits COM cleanly
- `Replace-Placeholders()` (lines ~111–117) — substitutes `[ColumnName]` tokens in subject/body strings
- `Invoke-OutlookMail()` (lines ~120–133) — creates an Outlook mail item, sets HTML body, displays or sends

### Frontend (`index.html`)

Single-page app with a 4-step workflow: **Load Excel → Map columns → Compose → Send**

- Two Quill.js editors (English / French tabs) for rich-text email body composition
- Placeholder chips auto-inserted at cursor position when clicked (maps to `[ColumnName]` tokens)
- Row selection with checkboxes and pagination (20 rows per page)
- Confirmation modal before preview/send; progress tracking and result banner after send
- All CDN dependencies (Quill.js, fonts) loaded from CDNJS — no local `node_modules`

### Placeholder System

Templates use `[ColumnName]` syntax (e.g., `[First Name]`, `[Company]`). `Replace-Placeholders()` performs case-sensitive string replacement using the row's column values before each email is composed.

## Key Constraints

- **Windows-only**: relies on COM (`New-Object -ComObject Excel.Application`, `Outlook.Application`) and `System.Windows.Forms` — not portable to macOS/Linux.
- **Excel and Outlook must be installed** and not running in a state that blocks COM access.
- **No package manager or dependency management** — frontend dependencies are CDN-loaded; backend uses built-in .NET/PowerShell classes only.
- **No automated tests** — validation is done manually via the UI.

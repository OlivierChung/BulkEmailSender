# Bulk Email Sender

Bilingual (English/French) personalized bulk email sender for Windows, powered by Outlook and Excel.

![Windows](https://img.shields.io/badge/platform-Windows%2010%2F11-blue) ![License](https://img.shields.io/badge/license-MIT%20%2B%20Commons%20Clause-red)

## Requirements

- Windows 10/11
- Microsoft Outlook (desktop) — installed and signed in
- Microsoft Excel — installed

## Quick Start

Double-click `START.bat`. Your browser opens at `http://localhost:5000`.

To stop the server: press `Ctrl+C` in the terminal, or close it.

## How to Use

1. **Load Excel** — upload your `.xlsx` file
2. **Map columns** — select which column holds email addresses and which holds the language
3. **Compose** — write English and French email bodies in the rich text editor
   - Use placeholder chips to insert column values (e.g. `[Name]`, `[Company]`)
   - Full formatting: bold, italic, colors, lists, links, font sizes
4. **Preview** — open draft emails in Outlook before sending
5. **Send** — select recipients and send

## Excel Format

Any columns are supported. Example:

| Email            | Name | Language | Company  |
|------------------|------|----------|----------|
| john@example.com | John | English  | Acme Inc |
| jean@example.com | Jean | French   | Acme Inc |

`Language` column accepts: `English`, `EN`, `French`, `FR` — anything else defaults to English.

## Placeholders

Use `[ColumnName]` anywhere in the subject or body to personalize emails:

```
Dear [Name], your account at [Company] is ready.
```

Your Outlook signature is automatically appended to every email.

## Troubleshooting

**"Cannot be loaded because running scripts is disabled"**
`START.bat` handles this automatically. If running `server.ps1` directly:
```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

**"Port 5000 already in use"**
Close any other instance of the server, or change `$port = 5000` at the top of `server.ps1` and update the matching `fetch()` URLs in `index.html`.

## License

MIT License + Commons Clause — free for personal and non-commercial use. See [LICENSE](LICENSE) for details.

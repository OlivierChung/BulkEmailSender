# Bulk Email Sender
Bilingual (English/French) personalized bulk email sender via Outlook.

## Requirements
- Windows 10/11 (PowerShell is built-in — no installation needed)
- Microsoft Office (Outlook + Excel) installed and configured

## How to use
1. Double-click START.bat
2. Your browser opens at http://localhost:5000
3. Upload your Excel file (.xlsx)
4. Map the Email and Language columns
5. Write your English and French email bodies
   - Use the rich text toolbar for bold, italic, lists, colors etc.
   - Click placeholder chips to insert column values e.g. [Name]
6. Click "Preview in Outlook" to review one email as a draft
7. Make sure Outlook is open
8. Click "Send All Emails"

## Excel format
Any columns are supported. Common example:
| Email            | Name  | Language | Company   |
|------------------|-------|----------|-----------|
| john@example.com | John  | English  | Acme Inc  |
| jean@example.com | Jean  | French   | Acme Inc  |

Language column accepts: English, EN, French, FR
(anything else defaults to English)

## Placeholders
Use [ColumnName] anywhere in the subject or body to personalize.
Example: "Dear [Name], your account at [Company] is ready."

## Signature
Your Outlook signature is automatically appended to every email.

## Stopping the server
Press Ctrl+C in the terminal window, or just close it.

## Troubleshooting
- "Cannot be loaded because running scripts is disabled":
  START.bat handles this automatically via -ExecutionPolicy Bypass.
  If running server.ps1 directly, run this first in PowerShell:
    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass

- "Port 5000 already in use":
  Close any other instance of the server and try again.
  Or change $port = 5000 at the top of server.ps1 to another port
  and update the fetch() URLs in index.html to match.

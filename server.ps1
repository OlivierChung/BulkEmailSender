# ============================================================
#  Bulk Email Sender -- PowerShell Backend
#  No installation required. Requires Windows + Office.
#
#  HOW TO RUN:
#  Right-click server.ps1 -> "Run with PowerShell"
#  OR in PowerShell terminal:
#    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
#    .\server.ps1
# ============================================================

$port     = 5000
$url      = "http://localhost:$port/"
$listener = [System.Net.HttpListener]::new()
$listener.Prefixes.Add($url)

try {
    $listener.Start()
} catch {
    Write-Host ""
    Write-Host "ERROR: Could not start HTTP listener on port $port." -ForegroundColor Red
    Write-Host "Another process may already be using that port." -ForegroundColor Red
    Write-Host "Close any other instances of this server and try again." -ForegroundColor Yellow
    Write-Host ""
    Read-Host "Press Enter to exit"
    exit
}

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Bulk Email Sender -- PowerShell Backend"   -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Listening on http://localhost:$port"       -ForegroundColor Green
Write-Host "  Opening browser..."                        -ForegroundColor Green
Write-Host "  Press Ctrl+C to stop."                     -ForegroundColor Yellow
Write-Host ""

# Open browser after short delay
Start-Sleep -Milliseconds 600
Start-Process "http://localhost:$port"

# -- Helpers -------------------------------------------------

function Send-Json($ctx, $obj, $status = 200) {
    $json  = $obj | ConvertTo-Json -Depth 10 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $ctx.Response.StatusCode  = $status
    $ctx.Response.ContentType = "application/json; charset=utf-8"
    $ctx.Response.AddHeader("Access-Control-Allow-Origin", "*")
    $ctx.Response.ContentLength64 = $bytes.Length
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $ctx.Response.OutputStream.Close()
}

function Send-Html($ctx, $html) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($html)
    $ctx.Response.StatusCode  = 200
    $ctx.Response.ContentType = "text/html; charset=utf-8"
    $ctx.Response.ContentLength64 = $bytes.Length
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $ctx.Response.OutputStream.Close()
}

function Read-Body($ctx) {
    $reader = [System.IO.StreamReader]::new($ctx.Request.InputStream,
                [System.Text.Encoding]::UTF8)
    return $reader.ReadToEnd()
}

# (multipart parser removed -- frontend now sends file path as JSON)

# Read Excel using Excel COM -- takes a file path, returns headers + rows
function Read-Excel-COM($xlPath) {
    $xl = $null
    $wb = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible       = $false
        $xl.DisplayAlerts = $false
        $wb = $xl.Workbooks.Open($xlPath)
        $ws = $wb.Sheets.Item(1)

        $usedRange = $ws.UsedRange
        $rowCount  = $usedRange.Rows.Count
        $colCount  = $usedRange.Columns.Count

        # Row 1 = headers
        $headers = @()
        for ($c = 1; $c -le $colCount; $c++) {
            $headers += $ws.Cells.Item(1, $c).Text
        }

        $rows = @()
        for ($r = 2; $r -le $rowCount; $r++) {
            $row = @{}
            for ($c = 1; $c -le $colCount; $c++) {
                $row[$headers[$c - 1]] = $ws.Cells.Item($r, $c).Text
            }
            $rows += $row
        }

        return @{ headers = $headers; rows = $rows }
    } finally {
        if ($wb) { $wb.Close($false) }
        if ($xl) { $xl.Quit() }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    }
}

# Replace [ColumnName] placeholders in a string
function Replace-Placeholders($template, $row) {
    $result = $template
    foreach ($key in $row.Keys) {
        $result = $result.Replace("[$key]", $row[$key])
    }
    return $result
}

# Build and send/display one Outlook email
function Invoke-OutlookMail($to, $subject, $body, $display = $false) {
    $outlook = New-Object -ComObject Outlook.Application
    $mail    = $outlook.CreateItem(0)   # 0 = olMailItem
    if ($to) { $mail.To = $to }
    $mail.Subject    = $subject
    $mail.BodyFormat = 2   # olFormatHTML
    $mail.Display()        # must Display() first to load signature
    $mail.HTMLBody = "<html><body style='font-family:Calibri,sans-serif;font-size:11pt;'>" +
                     $body + "<br><br></body></html>" + $mail.HTMLBody
    if (-not $display) {
        $mail.Send()
    }
    # If $display = $true, window stays open -- user can review/close
}

# -- Request loop ---------------------------------------------
# Uses async GetContextAsync so Ctrl+C can interrupt cleanly
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# Handle Ctrl+C gracefully
[Console]::TreatControlCAsInput = $false
$cancelSource = [System.Threading.CancellationTokenSource]::new()

try {
    while ($listener.IsListening) {

        # GetContextAsync lets PowerShell check for Ctrl+C between requests
        $task = $listener.GetContextAsync()
        while (-not $task.AsyncWaitHandle.WaitOne(200)) {
            # Check if user pressed Ctrl+C
            if ([Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.Key -eq [ConsoleKey]::C -and
                    $key.Modifiers -band [ConsoleModifiers]::Control) {
                    Write-Host ""
                    Write-Host "Stopping server..." -ForegroundColor Yellow
                    $listener.Stop()
                    break
                }
            }
            if (-not $listener.IsListening) { break }
        }

        if (-not $listener.IsListening) { break }
        if ($task.IsFaulted -or $task.IsCanceled) { break }

        $ctx = $task.Result

    $method = $ctx.Request.HttpMethod
    $path   = $ctx.Request.Url.AbsolutePath

    Write-Host "$method $path" -ForegroundColor DarkGray

    try {

        # -- GET / -- serve index.html ------------------------
        if ($method -eq "GET" -and $path -eq "/") {
            $htmlPath = Join-Path $scriptDir "index.html"
            $html     = [System.IO.File]::ReadAllText($htmlPath, [System.Text.Encoding]::UTF8)
            Send-Html $ctx $html
            continue
        }

        # -- OPTIONS preflight -------------------------------
        if ($method -eq "OPTIONS") {
            $ctx.Response.StatusCode = 204
            $ctx.Response.AddHeader("Access-Control-Allow-Origin",  "*")
            $ctx.Response.AddHeader("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
            $ctx.Response.AddHeader("Access-Control-Allow-Headers", "Content-Type")
            $ctx.Response.OutputStream.Close()
            continue
        }

        # -- GET /browse-file -- open Windows file picker ----
        if ($method -eq "GET" -and $path -eq "/browse-file") {
            # Spawn a powershell.exe -STA child process. The HTTP listener
            # loop is MTA and ShowDialog() needs STA; a child process is the
            # only reliable way to get a proper STA thread. The selected path
            # is returned via stdout; -WindowStyle Hidden suppresses the
            # console window while TopMost keeps the dialog visible.
            $script = @'
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost       = $true
$owner.ShowInTaskbar = $false
$owner.StartPosition = "CenterScreen"
$owner.Size          = New-Object System.Drawing.Size(1,1)
$owner.Show()
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title            = "Select your Excel file"
$dlg.Filter           = "Excel Files|*.xlsx;*.xls;*.xlsm"
$dlg.InitialDirectory = [Environment]::GetFolderPath("MyDocuments")
if ($dlg.ShowDialog($owner) -eq "OK") { $dlg.FileName }
$owner.Dispose()
'@
            $encoded  = [Convert]::ToBase64String(
                            [System.Text.Encoding]::Unicode.GetBytes($script))
            $selected = (powershell.exe -STA -WindowStyle Hidden -EncodedCommand $encoded)

            if ($selected) {
                Send-Json $ctx @{ ok = $true; path = $selected.Trim() }
            } else {
                Send-Json $ctx @{ ok = $false; path = "" }
            }
            continue
        }


        # Frontend sends: { "path": "C:\Users\...\file.xlsx" }
        if ($method -eq "POST" -and $path -eq "/read-excel") {
            $body    = Read-Body $ctx
            $data    = $body | ConvertFrom-Json
            $xlPath  = $data.path.Trim()

            if (-not $xlPath) { throw "No file path provided" }
            if (-not (Test-Path $xlPath)) { throw "File not found: $xlPath" }

            $xlData  = Read-Excel-COM $xlPath
            $headers = $xlData.headers
            $rows    = $xlData.rows

            Send-Json $ctx @{
                ok       = $true
                columns  = $headers
                preview  = ($rows | Select-Object -First 3)
                rows     = $rows.Count
                rows_all = $rows
            }
            continue
        }

        # -- POST /preview-all -- one draft per selected row --
        if ($method -eq "POST" -and $path -eq "/preview-all") {
            $body = Read-Body $ctx
            $data = $body | ConvertFrom-Json

            $colEmail  = $data.colEmail
            $colLang   = $data.colLang
            $subjectEN = $data.subjectEN
            $subjectFR = $data.subjectFR
            $bodyEN    = $data.bodyEN
            $bodyFR    = $data.bodyFR

            foreach ($rowRaw in $data.rows) {
                $row = @{}
                $rowRaw.PSObject.Properties | ForEach-Object { $row[$_.Name] = $_.Value }

                $email = $row[$colEmail].ToString().Trim()
                $lang  = $row[$colLang].ToString().Trim().ToUpper()

                if ($lang -in @("FRENCH","FR")) {
                    $subject   = $subjectFR
                    $emailBody = $bodyFR
                } else {
                    $subject   = $subjectEN
                    $emailBody = $bodyEN
                }

                $subject   = Replace-Placeholders $subject   $row
                $emailBody = Replace-Placeholders $emailBody $row

                # display = $true means window stays open, no Send()
                Invoke-OutlookMail -to $email -subject $subject -body $emailBody -display $true
            }

            Send-Json $ctx @{ ok = $true }
            continue
        }

        # -- POST /preview -- single row (kept for compatibility) --
        if ($method -eq "POST" -and $path -eq "/preview") {
            $body    = Read-Body $ctx
            $data    = $body | ConvertFrom-Json

            $row      = $data.row | ConvertTo-Json | ConvertFrom-Json   # normalize
            $colLang  = $data.colLang
            $lang     = ($row.$colLang).ToString().Trim().ToUpper()

            if ($lang -in @("FRENCH","FR")) {
                $subject = $data.subjectFR
                $emailBody = $data.bodyFR
            } else {
                $subject = $data.subjectEN
                $emailBody = $data.bodyEN
            }

            # Replace placeholders
            $rowHash = @{}
            $row.PSObject.Properties | ForEach-Object { $rowHash[$_.Name] = $_.Value }
            $subject   = Replace-Placeholders $subject   $rowHash
            $emailBody = Replace-Placeholders $emailBody $rowHash

            Invoke-OutlookMail -to "" -subject $subject -body $emailBody -display $true

            Send-Json $ctx @{ ok = $true }
            continue
        }

        # -- POST /send --------------------------------------
        if ($method -eq "POST" -and $path -eq "/send") {
            $body = Read-Body $ctx
            $data = $body | ConvertFrom-Json

            $colEmail  = $data.colEmail
            $colLang   = $data.colLang
            $subjectEN = $data.subjectEN
            $subjectFR = $data.subjectFR
            $bodyEN    = $data.bodyEN
            $bodyFR    = $data.bodyFR

            $sent    = 0
            $skipped = 0
            $errors  = @()

            foreach ($rowRaw in $data.rows) {
                # Normalize PSCustomObject to hashtable
                $row = @{}
                $rowRaw.PSObject.Properties | ForEach-Object { $row[$_.Name] = $_.Value }

                $email = $row[$colEmail].ToString().Trim()
                $lang  = $row[$colLang].ToString().Trim().ToUpper()

                if (-not $email) { $skipped++; continue }

                if ($lang -in @("FRENCH","FR")) {
                    $subject   = $subjectFR
                    $emailBody = $bodyFR
                } else {
                    $subject   = $subjectEN
                    $emailBody = $bodyEN
                }

                $subject   = Replace-Placeholders $subject   $row
                $emailBody = Replace-Placeholders $emailBody $row

                try {
                    Invoke-OutlookMail -to $email -subject $subject -body $emailBody -display $false
                    $sent++
                } catch {
                    $errors += @{ email = $email; error = $_.Exception.Message }
                }
            }

            Send-Json $ctx @{
                ok      = $true
                sent    = $sent
                skipped = $skipped
                errors  = $errors
            }
            continue
        }

        # -- 404 fallback ------------------------------------
        Send-Json $ctx @{ ok = $false; error = "Not found: $path" } 404

    } catch {
        Write-Host "ERROR: $_" -ForegroundColor Red
        try {
            Send-Json $ctx @{ ok = $false; error = $_.Exception.Message } 500
        } catch {}
    }
}
} finally {
    if ($listener.IsListening) { $listener.Stop() }
}

Write-Host "Server stopped." -ForegroundColor Yellow
Write-Host "You can close this window." -ForegroundColor Gray

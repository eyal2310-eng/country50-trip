# pdf-text for Claude Desktop - Windows installer
# Run: right-click this file > "Run with PowerShell"
# Optional nightly pre-conversion: write your folders in folders.txt (one per line)
# before running. You can edit the copy in %LOCALAPPDATA%\pdf-text-mcp\folders.txt later.

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
function Say($m) { Write-Host "`n>> $m" -ForegroundColor Cyan }
function Fail($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; Read-Host "Press Enter to close"; exit 1 }

$src  = Split-Path -Parent $MyInvocation.MyCommand.Path
$dest = Join-Path $env:LOCALAPPDATA "pdf-text-mcp"
New-Item -ItemType Directory -Force -Path $dest, "$dest\tessdata" | Out-Null

if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
    Fail "winget was not found. Update 'App Installer' from the Microsoft Store and run again."
}

# 1. Python
Say "1/6 Checking Python"
function Find-Python {
    $c = Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe" -ErrorAction SilentlyContinue |
         Sort-Object FullName -Descending | Select-Object -First 1
    if ($c) { return $c.FullName }
    $c = Get-ChildItem "C:\Program Files\Python3*\python.exe" -ErrorAction SilentlyContinue |
         Sort-Object FullName -Descending | Select-Object -First 1
    if ($c) { return $c.FullName }
    return $null
}
$py = Find-Python
if (-not $py) {
    winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
    $py = Find-Python
}
if (-not $py) { Fail "Python was not installed. Install it from http://python.org and run again." }
Write-Host "Python: $py"

# 2. Poppler
Say "2/6 Installing Poppler (PDF text)"
function Find-Poppler {
    $roots = @("$env:LOCALAPPDATA\Microsoft\WinGet\Packages", "C:\poppler", "C:\Program Files\poppler")
    foreach ($r in $roots) {
        if (Test-Path $r) {
            $f = Get-ChildItem $r -Recurse -Filter pdftotext.exe -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($f) { return $f.DirectoryName }
        }
    }
    return $null
}
$poppler = Find-Poppler
if (-not $poppler) {
    winget install -e --id oschwartz10612.Poppler --silent --accept-package-agreements --accept-source-agreements
    $poppler = Find-Poppler
}
if (-not $poppler) { Fail "Poppler was not found after install." }
Write-Host "Poppler: $poppler"

# 3. Tesseract
Say "3/6 Installing Tesseract (OCR for scans)"
$tess = "C:\Program Files\Tesseract-OCR\tesseract.exe"
if (-not (Test-Path $tess)) {
    winget install -e --id UB-Mannheim.TesseractOCR --silent --accept-package-agreements --accept-source-agreements
}
if (-not (Test-Path $tess)) {
    $alt = "C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"
    if (Test-Path $alt) { $tess = $alt } else { Fail "Tesseract was not found after install." }
}
Write-Host "Tesseract: $tess"

# 4. Hebrew + English language files
Say "4/6 Downloading Hebrew OCR language files"
foreach ($l in @("heb", "eng", "osd")) {
    $out = "$dest\tessdata\$l.traineddata"
    if (-not (Test-Path $out)) {
        Invoke-WebRequest -UseBasicParsing -Uri "https://github.com/tesseract-ocr/tessdata/raw/main/$l.traineddata" -OutFile $out
    }
}

# 5. Program files + MCP library
Say "5/6 Copying program and installing the MCP library"
Copy-Item "$src\pdf_text_server.py", "$src\batch_convert.py" $dest -Force
& $py -m pip install --user --upgrade --quiet "mcp>=1.2"
if ($LASTEXITCODE -ne 0) { Fail "pip install mcp failed." }

$cache = Join-Path $env:USERPROFILE ".pdf_text_cache"
$envVars = @{
    POPPLER_PATH   = $poppler
    TESSERACT_CMD  = $tess
    TESSDATA_DIR   = "$dest\tessdata"
    PDF_TEXT_CACHE = $cache
    PYTHONUTF8     = "1"
}

# quick self-test
& $py -c "import sys; sys.path.insert(0, r'$dest'); import pdf_text_server as s; print('pdftotext OK' if s.poppler_exe('pdftotext') else 'pdftotext MISSING')"

# 6. Claude Desktop config
Say "6/6 Connecting to Claude Desktop"
$configs = @("$env:APPDATA\Claude\claude_desktop_config.json")
Get-ChildItem "$env:LOCALAPPDATA\Packages\Claude_*\LocalCache\Roaming\Claude" -ErrorAction SilentlyContinue |
    ForEach-Object { $configs += (Join-Path $_.FullName "claude_desktop_config.json") }

$entry = [ordered]@{ command = $py; args = @("$dest\pdf_text_server.py"); env = $envVars }
New-Item -ItemType Directory -Force -Path "$env:APPDATA\Claude" | Out-Null
foreach ($cfg in $configs) {
    $dir = Split-Path $cfg
    if (-not (Test-Path $dir)) { continue }
    if (Test-Path $cfg) {
        Copy-Item $cfg "$cfg.backup-$(Get-Date -Format yyyyMMdd-HHmmss)"
        $raw = [IO.File]::ReadAllText($cfg)
        $json = if ($raw.Trim()) { $raw | ConvertFrom-Json } else { [pscustomobject]@{} }
    } else {
        $json = [pscustomobject]@{}
    }
    if (-not $json.PSObject.Properties["mcpServers"]) {
        $json | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{})
    }
    $json.mcpServers | Add-Member -NotePropertyName "pdf-text" -NotePropertyValue $entry -Force
    [IO.File]::WriteAllText($cfg, ($json | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Updated: $cfg"
}

# optional nightly pre-conversion (folders.txt)
$folderFile = "$src\folders.txt"
$hasFolders = (Test-Path $folderFile) -and ([IO.File]::ReadAllLines($folderFile, [Text.Encoding]::UTF8) |
    Where-Object { $_.Trim() -and -not $_.Trim().StartsWith("#") }).Count -gt 0
if ($hasFolders) {
    Say "Scheduling nightly pre-conversion at 02:00"
    Copy-Item $folderFile "$dest\folders.txt" -Force
    $argList = "`"$dest\batch_convert.py`""
    $pyw = Join-Path (Split-Path $py) "pythonw.exe"
    $runner = if (Test-Path $pyw) { $pyw } else { $py }
    $action = New-ScheduledTaskAction -Execute $runner -Argument $argList
    foreach ($k in $envVars.Keys) { [Environment]::SetEnvironmentVariable($k, $envVars[$k], "User") }
    $trigger = New-ScheduledTaskTrigger -Daily -At 2am
    Register-ScheduledTask -TaskName "pdf-text nightly" -Action $action -Trigger $trigger -Force | Out-Null
    Write-Host "Scheduled. Log: $dest\batch_log.txt"
}

Write-Host "`nDone. Fully quit Claude Desktop (also from the tray icon) and open it again." -ForegroundColor Green
Read-Host "Press Enter to close"

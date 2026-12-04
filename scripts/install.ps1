<#
.SYNOPSIS
  One-shot ClanOps installer/updater for Windows.

.DESCRIPTION
  Pipeline:
    1. Downloads the latest ClanOps workbook (.xlsm) from GitHub Releases
       (or uses a local file via -Workbook).
    2. Copies vba/*.bas into the install folder and injects your config.env
       values into the repeated placeholder constants (single source of truth).
    3. Creates a Python venv, installs bot requirements, writes bot/.env.
    4. Imports the configured modules into the workbook with a tiny VBScript
       (requires Excel + "Trust access to the VBA project object model").
    5. Prints next steps / demo commands.

.PARAMETER Config
  Path to your filled-in config.env (copy config.example.env first). Default: .\config.env

.PARAMETER Workbook
  Optional path to a local .xlsm instead of downloading from Releases.

.PARAMETER InstallDir
  Where the ready-to-use workbook + configured modules land. Default: .\clanops-install

.PARAMETER Repo
  GitHub repo to pull the release asset from. Default: ElsaCounteragent/clan-ops-analytics-tool

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\install.ps1
  powershell -ExecutionPolicy Bypass -File scripts\install.ps1 -Workbook C:\dl\ClanOps.xlsm -NoImport
#>
param(
    [string]$Config     = (Join-Path $PSScriptRoot "..\config.env"),
    [string]$Workbook   = "",
    [string]$InstallDir = (Join-Path $PSScriptRoot "..\clanops-install"),
    [string]$Repo       = "ElsaCounteragent/clan-ops-analytics-tool",
    [switch]$NoImport
)
$ErrorActionPreference = "Stop"
$root = Resolve-Path (Join-Path $PSScriptRoot "..")

function Step($msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }

# ---- 0. Preconditions ------------------------------------------------------
Step "Checking prerequisites"
if (-not (Get-Command python -ErrorAction SilentlyContinue)) { throw "Python 3 not found on PATH." }
if (-not (Test-Path $Config)) {
    Write-Host "config.env not found at $Config" -ForegroundColor Yellow
    Copy-Item (Join-Path $root "config.example.env") $Config
    Write-Host "A blank template was copied there. Fill it in and re-run." -ForegroundColor Yellow
    exit 1
}
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null

# ---- 1. Fetch workbook from Releases ---------------------------------------
Step "Acquiring workbook"
if ($Workbook) {
    if (-not (Test-Path $Workbook)) { throw "Workbook not found: $Workbook" }
    $src = Get-Item $Workbook
} else {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $rel = Invoke-RestMethod "https://api.github.com/repos/$Repo/releases/latest"
    $asset = $rel.assets | Where-Object { $_.name -match '\.xlsm?$' } | Select-Object -First 1
    if (-not $asset) { throw "No .xlsm/.xlsx asset found in the latest release of $Repo" }
    $dst = Join-Path $InstallDir $asset.name
    Write-Host "Downloading $($asset.name) ($([math]::Round($asset.size/1kb)) KB) from release '$($rel.tag_name)'..."
    Invoke-WebRequest $asset.browser_download_url -OutFile $dst
    $src = Get-Item $dst
}
$workbook = Join-Path $InstallDir ("ClanOps_" + (Get-Date -Format yyyyMMdd_HHmmss) + ".xlsm")
Copy-Item $src.FullName $workbook
Write-Host "Working copy: $workbook"

# ---- 2. Configure VBA modules (single-source-of-truth injection) ------------
Step "Injecting config.env into VBA modules"
$vbaOut = Join-Path $InstallDir "vba"
Remove-Item $vbaOut -Recurse -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $vbaOut | Out-Null
Copy-Item (Join-Path $root "vba\*.bas") $vbaOut
python (Join-Path $root "scripts\inject_config.py") --config $Config --vba-dir $vbaOut --bot-dir (Join-Path $InstallDir "bot")
if ($LASTEXITCODE -ne 0) { throw "Config injection failed - fix config.env and re-run." }

# ---- 3. Python bot setup -----------------------------------------------------
Step "Setting up Discord verification bot"
$botDir = Join-Path $InstallDir "bot"
Copy-Item (Join-Path $root "bot\verify_bot.py") $botDir
Copy-Item (Join-Path $root "bot\requirements.txt") $botDir
Push-Location $botDir
python -m venv .venv
& ".\.venv\Scripts\python.exe" -m pip install --quiet -r requirements.txt
Pop-Location

# ---- 4. Import modules into the workbook -------------------------------------
Step "Importing configured modules into the workbook"
if ($NoImport) {
    Write-Host "Skipped (-NoImport). Import vba\*.bas manually: Alt+F11 -> File -> Import File." -ForegroundColor Yellow
} else {
    $vbs = Join-Path $env:TEMP "clanops_import.vbs"
    @'
Set fso = CreateObject("Scripting.FileSystemObject")
Set xl  = CreateObject("Excel.Application")
xl.Visible = False : xl.DisplayAlerts = False
Set wb = xl.Workbooks.Open(WScript.Arguments(0))
modDir = WScript.Arguments(1)
For Each f In fso.GetFolder(modDir).Files
    If LCase(fso.GetExtensionName(f.Name)) = "bas" Then
        On Error Resume Next
        wb.VBProject.VBComponents.Import f.Path
        If Err.Number <> 0 Then WScript.Echo "WARN import " & f.Name & ": " & Err.Description : Err.Clear
        On Error GoTo 0
    End If
Next
wb.Save : wb.Close True : xl.Quit
WScript.Echo "Modules imported and workbook saved."
'@ | Set-Content -Encoding ASCII $vbs
    cscript //nologo $vbs "$workbook" "$vbaOut"
    Remove-Item $vbs -ErrorAction SilentlyContinue
}

# ---- 5. Summary / demo pointers ---------------------------------------------
Step "Installation complete"
Write-Host @"

Install folder : $InstallDir
Workbook       : $workbook
Configured VBA : $vbaOut
Bot env        : $botDir\.env

NEXT STEPS
  1. Unblock + open the workbook; enable macros when prompted.
     (If blocked: right-click -> Properties -> Unblock)
  2. Test one macro: run AutoScanLiveWar (needs your IP whitelisted at
     developer.clashofclans.com).
  3. Demo the bot:
       cd $botDir ; .\.venv\Scripts\python verify_bot.py
     then use !spawn_verify in your server.
  4. Re-run this script after every release to update everything at once.
"@ -ForegroundColor Green

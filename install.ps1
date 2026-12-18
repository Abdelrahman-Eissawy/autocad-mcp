# AutoCAD MCP installer for Claude Desktop (Windows).
# Run it by double-clicking install.bat, or with the one-line command in the README.
# It does four things: installs uv if missing, copies the server to your user folder,
# installs the Python packages, and adds the server to Claude Desktop's config (with a backup).
$ErrorActionPreference = 'Stop'
$Name    = 'autocad'
$Repo    = 'Abdelrahman-Eissawy/autocad-mcp'
$Branch  = 'main'
$Target  = Join-Path $env:USERPROFILE 'mcp-servers\autocad-mcp'

function Step($text) { Write-Host "`n== $text" -ForegroundColor Cyan }

# 1. uv (sets up Python and the packages)
Step 'Checking uv'
$uvCmd = Get-Command uv -ErrorAction SilentlyContinue
if ($uvCmd) { $uv = $uvCmd.Source }
else {
    Write-Host 'uv not found. Installing it from astral.sh ...'
    Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression
    $uv = Join-Path $env:USERPROFILE '.local\bin\uv.exe'
    if (-not (Test-Path $uv)) { throw 'uv was installed but uv.exe was not found. Close this window, open a new one and run the installer again.' }
}
Write-Host "uv: $uv"

# 2. Server files: from this folder if the script sits next to server.py, otherwise downloaded from GitHub
Step "Copying the server to $Target"
New-Item -ItemType Directory -Force -Path $Target | Out-Null
$here = if ($PSScriptRoot) { $PSScriptRoot } else { '' }
if ($here -and (Test-Path (Join-Path $here 'server.py'))) {
    if ((Resolve-Path $here).Path.TrimEnd('\') -ne (Resolve-Path $Target).Path.TrimEnd('\')) {
        Copy-Item (Join-Path $here 'server.py'), (Join-Path $here 'pyproject.toml') -Destination $Target -Force
        if (Test-Path (Join-Path $here 'uv.lock')) { Copy-Item (Join-Path $here 'uv.lock') -Destination $Target -Force }
    }
} else {
    $zip = Join-Path $env:TEMP 'autocad-mcp.zip'
    $tmp = Join-Path $env:TEMP 'autocad-mcp-unzip'
    Invoke-WebRequest "https://github.com/$Repo/archive/refs/heads/$Branch.zip" -OutFile $zip -UseBasicParsing
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
    Expand-Archive $zip -DestinationPath $tmp
    $src = (Get-ChildItem $tmp -Directory | Select-Object -First 1).FullName
    Copy-Item (Join-Path $src 'server.py'), (Join-Path $src 'pyproject.toml') -Destination $Target -Force
    if (Test-Path (Join-Path $src 'uv.lock')) { Copy-Item (Join-Path $src 'uv.lock') -Destination $Target -Force }
    Remove-Item $zip, $tmp -Recurse -Force
}

# 3. Python packages
Step 'Installing Python packages (mcp, pywin32, shapely)'
& $uv sync --directory $Target
if ($LASTEXITCODE -ne 0) { throw 'uv sync failed. Read the message above, then run the installer again.' }

# 4. Claude Desktop config. The Microsoft Store / MSIX build keeps its own copy, so both places are updated.
Step 'Adding the server to Claude Desktop'
$configs = @((Join-Path $env:APPDATA 'Claude\claude_desktop_config.json'))
Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter 'Claude_*' -ErrorAction SilentlyContinue | ForEach-Object {
    $configs += (Join-Path $_.FullName 'LocalCache\Roaming\Claude\claude_desktop_config.json')
}
$entry = [pscustomobject]@{ command = $uv; args = @('--directory', $Target, 'run', 'server.py') }
$done = 0
foreach ($path in $configs) {
    $dir = Split-Path $path
    if (-not (Test-Path $dir)) { continue }   # that build of Claude Desktop isn't installed
    $cfg = [pscustomobject]@{}
    if (Test-Path $path) {
        $raw = [IO.File]::ReadAllText($path)
        if ($raw.Trim()) {
            try { $cfg = $raw | ConvertFrom-Json } catch { throw "Could not read $path (it is not valid JSON). Fix or delete it, then run the installer again." }
            Copy-Item $path "$path.backup-$(Get-Date -Format yyyyMMdd-HHmmss)"
        }
    }
    if (-not $cfg.PSObject.Properties['mcpServers']) { $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) }
    if ($cfg.mcpServers.PSObject.Properties[$Name]) { $cfg.mcpServers.PSObject.Properties.Remove($Name) }
    $cfg.mcpServers | Add-Member -NotePropertyName $Name -NotePropertyValue $entry
    [IO.File]::WriteAllText($path, ($cfg | ConvertTo-Json -Depth 32), (New-Object Text.UTF8Encoding($false)))
    Write-Host "Updated $path"
    $done++
}
if ($done -eq 0) {
    Write-Host 'Claude Desktop was not found on this PC. Install it from https://claude.ai/download, open it once, then run this installer again.' -ForegroundColor Yellow
    exit 1
}

Step 'Done'
Write-Host 'Now: 1) Quit Claude Desktop fully (right-click its icon near the clock, Quit) and open it again.'
Write-Host '     2) Open AutoCAD.'
Write-Host '     3) In a Claude chat, the "autocad" tools are listed under the tools/connectors button.'

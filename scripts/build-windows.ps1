[CmdletBinding()]
param([switch]$PortableOnly, [switch]$OnlineInstaller, [switch]$SkipTests, [switch]$CleanDeps)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if ($env:OS -ne 'Windows_NT') { throw 'Build this package on Windows 10/11 x64.' }
if ($PortableOnly -and $OnlineInstaller) { throw 'Choose either PortableOnly or OnlineInstaller.' }
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Set-Location -LiteralPath $root
$stamp = (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + ([Guid]::NewGuid().ToString('N').Substring(0,6))
$logs = Join-Path $root 'build-logs'
New-Item -ItemType Directory -Force -Path $logs | Out-Null
$log = Join-Path $logs "build_$stamp.txt"
$target = 'x86_64-pc-windows-msvc'
$oldTarget = $env:CARGO_TARGET_DIR
$oldPath = $env:Path
$oldEncoding = [Console]::OutputEncoding
$env:CARGO_TARGET_DIR = Join-Path $root 'src-tauri\target'
$env:Path = "$env:USERPROFILE\.cargo\bin;$env:Path"
$oauthOld = @{}
$stage = $null
$started = $false
$code = 1
$buildWatch = [System.Diagnostics.Stopwatch]::StartNew()
function Get-FileSha256([string]$Path) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $stream = [System.IO.File]::OpenRead($Path)
    try {
        return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','').ToLowerInvariant()
    } finally {
        $stream.Dispose()
        $sha.Dispose()
    }
}
function Run-Checked([string]$Exe, [string[]]$Arguments) {
    Write-Host "`n> $Exe $($Arguments -join ' ')" -ForegroundColor Cyan
    $stepWatch = [System.Diagnostics.Stopwatch]::StartNew()
    # Pipe through Write-Host: the transcript misses output that native programs
    # write straight to the console, which would hide the actual build error.
    # 'Continue' is local: PowerShell 5.1 otherwise treats any stderr line as fatal.
    $ErrorActionPreference = 'Continue'
    # A blank stderr line would print as "System.Management.Automation.RemoteException".
    & $Exe @Arguments 2>&1 | ForEach-Object {
        if ($_ -is [System.Management.Automation.ErrorRecord]) { Write-Host $_.Exception.Message.Replace('System.Management.Automation.RemoteException', '') }
        else { Write-Host "$_" }
    }
    $stepWatch.Stop()
    if ($LASTEXITCODE -ne 0) { throw "$Exe failed (exit $LASTEXITCODE)." }
    Write-Host ("  [done in {0:N1}s]" -f $stepWatch.Elapsed.TotalSeconds) -ForegroundColor DarkGray
}
# Google sign-in settings are compiled into the app (option_env! in google_auth.rs).
# Only names are printed: values must never reach the build log.
function Import-OAuthEnv([string]$Path) {
    $names = @('GOOGLE_OAUTH_CLIENT_ID','GOOGLE_OAUTH_CLIENT_SECRET','GOOGLE_OAUTH_AUTH_URI','GOOGLE_OAUTH_TOKEN_URI','GOOGLE_OAUTH_REDIRECT_URI')
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        foreach ($line in Get-Content -LiteralPath $Path -Encoding UTF8) {
            if ($line -notmatch '^\s*([A-Z_]+)\s*=\s*(.*?)\s*$') { continue }
            $name = $Matches[1]; $value = $Matches[2]
            if ($value -match '^"(.*)"$' -or $value -match "^'(.*)'$") { $value = $Matches[1] }
            if ($names -cnotcontains $name -or -not $value) { continue }
            if (-not $oauthOld.ContainsKey($name)) { $oauthOld[$name] = [Environment]::GetEnvironmentVariable($name) }
            [Environment]::SetEnvironmentVariable($name, $value)
        }
    }
    if ($env:GOOGLE_OAUTH_CLIENT_ID -and $env:GOOGLE_OAUTH_CLIENT_SECRET) { Write-Host 'Google sign-in: embedded in this build.' -ForegroundColor Green }
    else { Write-Host 'Google sign-in: NOT embedded (.env has no GOOGLE_OAUTH_CLIENT_ID / GOOGLE_OAUTH_CLIENT_SECRET).' -ForegroundColor Yellow }
}
function Run-WithRetry([string]$Exe, [string[]]$Arguments, [int]$Attempts = 3) {
    for ($n = 1; ; $n++) {
        try { Run-Checked $Exe $Arguments; return }
        catch {
            if ($n -ge $Attempts) { throw }
            Write-Host "Attempt $n/$Attempts failed: $($_.Exception.Message) Retrying in 10 seconds..." -ForegroundColor Yellow
            Start-Sleep -Seconds 10
        }
    }
}
try {
    [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
    Start-Transcript -Path $log | Out-Null
    $started = $true
    Write-Host 'DOI CHIEU EXCEL PDF R5.5 - TAURI WINDOWS x64'
    foreach ($exe in @('node.exe','npm.cmd','cargo.exe','rustc.exe','rustup.exe')) {
        if (-not (Get-Command $exe -ErrorAction SilentlyContinue)) { throw "Missing $exe. See README.md, section prerequisites." }
    }
    $nodeVersion = & node.exe --version
    if ($LASTEXITCODE -ne 0) { throw 'Cannot determine Node.js version.' }
    $v = [Version]($nodeVersion.Trim().TrimStart('v').Split('-')[0])
    if ($v -lt [Version]'22.13.0') { throw 'Node.js >=22.13 is required.' }
    Write-Host "Node $nodeVersion"
    Run-Checked rustc.exe @('--version')
    Run-Checked cargo.exe @('--version')
    $installedTargets = @(& rustup.exe target list --installed 2>$null)
    if ($installedTargets -notcontains $target) {
        Run-Checked rustup.exe @('target','add',$target)
    }
    # Reject missing or mixed source before downloading dependencies.
    Run-Checked node.exe @('scripts/check-source.mjs')
    $lockPath = Join-Path $root 'package-lock.json'
    $lockHash = Get-FileSha256 $lockPath
    $depsStamp = Join-Path $root 'node_modules\.package-lock.sha256'
    $tauriBin = Join-Path $root 'node_modules\.bin\tauri.cmd'
    $depsReady = (-not $CleanDeps) -and (Test-Path -LiteralPath $tauriBin -PathType Leaf) -and (Test-Path -LiteralPath $depsStamp -PathType Leaf) -and ((Get-Content -LiteralPath $depsStamp -Raw).Trim() -eq $lockHash)
    if ($depsReady) {
        Write-Host "`nnode_modules up to date (package-lock.json unchanged), skipping npm ci." -ForegroundColor DarkGray
    } else {
        Run-Checked npm.cmd @('ci','--no-audit','--no-fund')
        $lockHash | Set-Content -LiteralPath $depsStamp -Encoding ASCII
    }
    if ($SkipTests) {
        Write-Host "`nSkipping npm test and cargo test (-SkipTests)." -ForegroundColor Yellow
    } else {
        Run-Checked npm.cmd @('test')
        Run-Checked cargo.exe @('test','--locked','--manifest-path','src-tauri/Cargo.toml','--no-default-features','--lib','--target',$target)
    }
    $release = Join-Path $env:CARGO_TARGET_DIR "$target\release"
    $nsis = Join-Path $release 'bundle\nsis'
    # Only remove generated installers in our explicitly assigned target directory.
    if ((-not $PortableOnly) -and (Test-Path -LiteralPath $nsis)) { Remove-Item -LiteralPath $nsis -Recurse -Force }
    # After the tests, so they never see real credentials.
    Import-OAuthEnv (Join-Path $root '.env')
    $config = @()
    if ($OnlineInstaller) { $config = @('--config','src-tauri/online-installer.json') }
    Run-Checked npm.cmd (@('run','tauri','--','build','--target',$target,'--no-bundle') + $config + @('--','--locked'))
    # Bundling contacts Microsoft for WebView2 and rewrites fresh executables, so it can
    # fail on a network drop or a file briefly held by antivirus. Retry without recompiling.
    if (-not $PortableOnly) {
        Run-WithRetry npm.cmd (@('run','tauri','--','bundle','--target',$target,'--bundles','nsis') + $config)
    }
    $bin = Join-Path $release 'doi-chieu-excel-pdf.exe'
    if (-not (Test-Path -LiteralPath $bin -PathType Leaf)) { throw "Missing executable: $bin" }
    $setup = @()
    if (-not $PortableOnly) {
        $setup = @(Get-ChildItem -LiteralPath $nsis -Filter '*.exe' -File)
        if ($setup.Count -ne 1) { throw 'Expected exactly one fresh NSIS installer.' }
    }
    $out = Join-Path $root 'RELEASE'
    New-Item -ItemType Directory -Force -Path $out | Out-Null
    $stage = Join-Path $out ".building_$stamp"
    New-Item -ItemType Directory -Path $stage | Out-Null
    $portable = Join-Path $stage 'Portable'
    New-Item -ItemType Directory -Path $portable | Out-Null
    Copy-Item -LiteralPath $bin -Destination (Join-Path $portable 'DoiChieuExcelPDF.exe')
    Copy-Item -LiteralPath (Join-Path $root 'GIAY_PHEP_FRONTEND.txt') -Destination $portable
    Copy-Item -LiteralPath (Join-Path $root 'HUONG_DAN_SU_DUNG.txt') -Destination $portable
    Copy-Item -LiteralPath (Join-Path $root 'HUONG_DAN_GOOGLE_SHEET.txt') -Destination $portable
    foreach ($item in $setup) { Copy-Item -LiteralPath $item.FullName -Destination $stage }
    Compress-Archive -LiteralPath $portable -DestinationPath (Join-Path $stage 'DoiChieuExcelPDF_Portable_x64.zip') -CompressionLevel Fastest
    $sum = @(Get-ChildItem -LiteralPath $stage -File -Recurse | Sort-Object FullName | ForEach-Object {
        $relative = $_.FullName.Substring($stage.Length+1).Replace('\','/')
        (Get-FileSha256 $_.FullName) + '  ' + $relative
    })
    $sum | Set-Content -LiteralPath (Join-Path $stage 'SHA256SUMS.txt') -Encoding ASCII
    $dest = Join-Path $out "R5_5_x64_$stamp"
    Move-Item -LiteralPath $stage -Destination $dest
    $stage = $null
    $buildWatch.Stop()
    Write-Host ("SUCCESS: $dest (total {0:N1}s)" -f $buildWatch.Elapsed.TotalSeconds) -ForegroundColor Green
    $code = 0
} catch {
    Write-Host "BUILD FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Log: $log"
    if ($stage -and (Test-Path -LiteralPath $stage)) { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue }
} finally {
    if ($started) { Stop-Transcript | Out-Null }
    $env:CARGO_TARGET_DIR = $oldTarget
    $env:Path = $oldPath
    foreach ($name in $oauthOld.Keys) { [Environment]::SetEnvironmentVariable($name, $oauthOld[$name]) }
    [Console]::OutputEncoding = $oldEncoding
}
exit $code

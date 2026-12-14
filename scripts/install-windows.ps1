$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

function Show-Usage {
    Write-Host 'CAI_DAT_WIN.bat [release-folder or path-to-setup.exe]'
    Write-Host 'CAI_DAT_WIN.bat --build [--portable-only or --online-installer]'
}

try {
    if ($args.Count -gt 0 -and $args[0] -in '-h', '--help', '/?') {
        Show-Usage
        exit 0
    }
    if ($args.Count -gt 0 -and $args[0] -eq '--build') {
        $buildArgs = @()
        if ($args.Count -eq 2 -and $args[1] -eq '--portable-only') {
            $buildArgs += '-PortableOnly'
        } elseif ($args.Count -eq 2 -and $args[1] -eq '--online-installer') {
            $buildArgs += '-OnlineInstaller'
        } elseif ($args.Count -ne 1) {
            Show-Usage
            exit 2
        }
        $build = Join-Path $root 'DONG_GOI_APP.bat'
        if (-not (Test-Path -LiteralPath $build -PathType Leaf)) {
            throw 'Run --build from the source folder.'
        }
        & $build @buildArgs
        exit $LASTEXITCODE
    }
    if ($args.Count -gt 1 -or ($args.Count -eq 1 -and $args[0] -like '--*')) {
        Show-Usage
        exit 2
    }

    if ($args.Count -eq 1) {
        $selection = $args[0]
    } else {
        $selection = $root
        if (-not (Get-ChildItem -LiteralPath $root -Filter '*-setup.exe' -File)) {
            $releaseRoot = Join-Path $root 'RELEASE'
            $release = $null
            if (Test-Path -LiteralPath $releaseRoot -PathType Container) {
                $release = Get-ChildItem -LiteralPath $releaseRoot -Filter 'R5_5_x64_*' -Directory |
                    Sort-Object Name -Descending |
                    Where-Object { Get-ChildItem -LiteralPath $_.FullName -Filter '*-setup.exe' -File } |
                    Select-Object -First 1
            }
            if (-not $release) {
                throw 'No Windows installer found. Extract a Windows release or run CAI_DAT_WIN.bat --build from the source folder.'
            }
            $selection = $release.FullName
        }
    }
    $item = Get-Item -LiteralPath $selection
    if ($item.PSIsContainer) {
        $installers = @(Get-ChildItem -LiteralPath $item.FullName -Filter '*-setup.exe' -File)
        if ($installers.Count -ne 1) {
            throw 'The folder must contain exactly one *-setup.exe. Pass the installer path to select a specific file.'
        }
        $item = $installers[0]
    }
    if ($item -isnot [System.IO.FileInfo] -or $item.Name -notlike '*-setup.exe') {
        throw 'Select a *-setup.exe file or a release folder.'
    }

    $manifest = Join-Path $item.DirectoryName 'SHA256SUMS.txt'
    if (Test-Path -LiteralPath $manifest) {
        $expected = foreach ($line in Get-Content -LiteralPath $manifest -Encoding UTF8) {
            if ($line -match '^([a-f0-9]{64})  (.+)$' -and $Matches[2] -ceq $item.Name) {
                $Matches[1]
                break
            }
        }
        if (-not $expected) {
            throw 'SHA256SUMS.txt has no checksum for the selected installer.'
        }
        if ((Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash -ne $expected) {
            throw 'Installer SHA-256 does not match SHA256SUMS.txt.'
        }
    }

    $installer = Start-Process -FilePath $item.FullName -WorkingDirectory $item.DirectoryName -Wait -PassThru
    if ($installer.ExitCode -ne 0) {
        Write-Host "Installer exited with code $($installer.ExitCode)." -ForegroundColor Red
    }
    exit $installer.ExitCode
} catch {
    Write-Host "INSTALL FAILED: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

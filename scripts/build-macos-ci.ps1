$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath (Join-Path $PSScriptRoot '..')
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)

$stage = $null
[long]$runId = 0
try {
    if (-not (Get-Command gh -CommandType Application -ErrorAction SilentlyContinue)) {
        throw 'Install GitHub CLI from https://cli.github.com/, then run gh auth login.'
    }
    & gh auth status --hostname github.com | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Sign in with gh auth login --hostname github.com and try again.' }

    $origin = & git remote get-url origin
    if ($LASTEXITCODE -ne 0 -or $origin -notmatch '^(?:https://github\.com/|git@github\.com:|ssh://git@github\.com/)([a-z0-9-]+/[a-z0-9_.-]+?)(?:\.git)?/?$') {
        throw 'Configure the origin remote to point to the GitHub repository.'
    }
    $repo = $Matches[1]
    $branch = & git branch --show-current
    if ($LASTEXITCODE -ne 0 -or -not $branch) { throw 'Switch to a branch that has been pushed to GitHub.' }
    $api = "repos/$repo"
    $branchRef = [uri]::EscapeDataString($branch)
    $commit = & gh api --hostname github.com "$api/branches/$branchRef" --jq '.commit.sha'
    if ($LASTEXITCODE -ne 0 -or $commit -notmatch '^[a-f0-9]{40}$') {
        throw "Could not find the head commit for $branch on GitHub."
    }

    Write-Host "Looking for a macOS build for $repo ($branch on GitHub)."
    # Query runs at the repository level so a push build can be found before the workflow reaches the default branch.
    $response = & gh api --hostname github.com "$api/actions/runs?branch=$branchRef&per_page=30"
    if ($LASTEXITCODE -ne 0) { throw "Could not list GitHub Actions runs for $branch." }
    $macRuns = ($response | ConvertFrom-Json).workflow_runs | Where-Object {
        ($_.path -split '@', 2)[0] -eq '.github/workflows/macos.yml'
    }
    $run = $macRuns | Where-Object { $_.head_sha -eq $commit } | Select-Object -First 1
    if (-not $run) {
        # A download-only fix can reuse an existing package if its build inputs match.
        $previousRun = $macRuns | Where-Object { $_.conclusion -eq 'success' } | Select-Object -First 1
        if ($previousRun -and $commit -eq (& git rev-parse HEAD)) {
            & git diff --quiet $previousRun.head_sha $commit -- . ':(exclude)DONG_GOI_MACOS.bat' `
                ':(exclude)scripts/build-macos-ci.ps1' ':(exclude)SHA256SUMS.txt'
            if ($LASTEXITCODE -eq 0) { $run = $previousRun }
        }
    }

    if ($run) {
        $runId = $run.id
    } else {
        $workflowFiles = & gh api --hostname github.com "$api/contents/.github/workflows"
        if ($LASTEXITCODE -ne 0 -or 'macos.yml' -notin ($workflowFiles | ConvertFrom-Json).name) {
            throw "No macOS build was found for $branch at $commit. Push the workflow to start its first build, then check https://github.com/$repo/actions. Manual runs become available when the workflow reaches the default branch."
        }

        Write-Host "Requesting a macOS build for $branch."
        $body = @{ ref = $branch } | ConvertTo-Json -Compress
        $response = $body | & gh api --hostname github.com --method POST `
            --header 'X-GitHub-Api-Version: 2026-03-10' `
            "$api/actions/workflows/macos.yml/dispatches" --input -
        if ($LASTEXITCODE -ne 0) { throw "Could not start the macOS workflow for $branch." }
        $runId = ($response | ConvertFrom-Json).workflow_run_id
    }
    if ($runId -lt 1) { throw 'GitHub did not return a macOS workflow run ID.' }

    $runUrl = "https://github.com/$repo/actions/runs/$runId"
    Write-Host $runUrl
    & gh run watch $runId --repo "github.com/$repo" --interval 15 --exit-status
    if ($LASTEXITCODE -ne 0) { throw "Check the workflow status and logs at $runUrl" }

    $release = (New-Item -ItemType Directory -Force -Path RELEASE).FullName
    $destination = Join-Path $release "macOS_CI_$runId"
    if (-not (Test-Path -LiteralPath $destination -PathType Container)) {
        $stage = (New-Item -ItemType Directory -Path (Join-Path $release ('.download-macos-' + [guid]::NewGuid().ToString('N')))).FullName
        foreach ($arch in @('arm64', 'x86_64')) {
            $folder = Join-Path $stage $arch
            & gh run download $runId --repo "github.com/$repo" --name "Doi-Chieu-Excel-PDF-macOS-$arch" --dir $folder
            if ($LASTEXITCODE -ne 0) { throw "Could not download the $arch artifact from $runUrl" }

            $installers = @(Get-ChildItem -LiteralPath $folder -Filter '*.dmg' -File -Recurse)
            if ($installers.Count -ne 1) { throw "Expected one .dmg in the $arch artifact." }
            $installer = $installers[0]
            $hash = (Get-FileHash -LiteralPath $installer.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            if ("$hash  $($installer.Name)" -notin (Get-Content -LiteralPath (Join-Path $installer.DirectoryName 'SHA256SUMS.txt'))) {
                throw "The $arch installer does not match SHA256SUMS.txt."
            }
        }
        [System.IO.Directory]::Move($stage, $destination)
        $stage = $null
    }
    Write-Host "macOS installers: $destination"
    exit 0
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
} finally {
    if ($stage -and $stage.StartsWith($release + '\', [StringComparison]::OrdinalIgnoreCase) -and
        (Test-Path -LiteralPath $stage -PathType Container)) {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
}

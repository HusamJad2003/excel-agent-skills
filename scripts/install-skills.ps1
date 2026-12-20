<#
.SYNOPSIS
    Install Excel AI Agent Skills (full 25-skill or -Lean single-orchestrator mode)
    plus the mandatory English Guide PDF.

.DESCRIPTION
    Default mode installs all 25 ultra-lean skill folders into TargetDir.
    With -Lean, installs ONLY excel-studio-orchestrator at the top level and nests
    all 24 specialist folders under
    <TargetDir>\excel-studio-orchestrator\specialists\ so the orchestrator can load
    them on demand — ideal for IDEs with tight skill-header token caps.
    Always installs and validates Excel_Agent_Skills_Complete_Guide_EN.pdf beside the
    installed skills (copying locally if present, or downloading via HTTPS if absent).

.PARAMETER TargetDir
    Destination skills directory. Defaults to ~/.gemini/config/skills.

.PARAMETER Lean
    Ultra-lean install: exposes only excel-studio-orchestrator at the top level,
    placing all 24 specialist folders inside its specialists\ subfolder.

.PARAMETER DryRun
    Show what would be installed without modifying the filesystem.

.PARAMETER Force
    Overwrite existing skill directories in TargetDir without prompting.

.EXAMPLE
    .\scripts\install-skills.ps1 -DryRun

.EXAMPLE
    .\scripts\install-skills.ps1 -Lean -TargetDir "$HOME\.claude\skills" -Force
#>

[CmdletBinding()]
param(
    [string]$TargetDir = (Join-Path $HOME ".gemini\config\skills"),
    [switch]$Lean,
    [switch]$DryRun,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$OrchestratorName = "excel-studio-orchestrator"
$PdfFileName = "Excel_Agent_Skills_Complete_Guide_EN.pdf"
$PdfDownloadUrl = "https://raw.githubusercontent.com/HusamJad2003/excel-agent-skills/main/docs/$PdfFileName"
$MinPdfBytes = 10240

function Test-ValidPdf {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return $false
    }

    $Item = Get-Item -LiteralPath $Path
    if ($Item.Length -le $MinPdfBytes) {
        return $false
    }

    $Stream = $null
    try {
        $Stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
        $Header = New-Object byte[] 5
        $Read = $Stream.Read($Header, 0, 5)
        if ($Read -lt 5) {
            return $false
        }
        $Magic = [System.Text.Encoding]::ASCII.GetString($Header)
        return ($Magic -eq "%PDF-")
    } finally {
        if ($null -ne $Stream) {
            $Stream.Dispose()
        }
    }
}

$RepoRoot = Split-Path -Parent $PSScriptRoot
$SkillsSource = Join-Path $RepoRoot "skills"
$LocalPdf = Join-Path $RepoRoot (Join-Path "docs" $PdfFileName)

if (-not (Test-Path -LiteralPath $SkillsSource)) {
    throw "Skills source directory not found: $SkillsSource"
}

$DiscoveredDirs = @(Get-ChildItem -LiteralPath $SkillsSource -Directory | Sort-Object Name)
if ($DiscoveredDirs.Count -eq 0) {
    throw "No skill directories found in: $SkillsSource"
}

$ResolvedTarget = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($TargetDir)
$DstPdf = Join-Path $ResolvedTarget $PdfFileName
$InstallProfile = if ($Lean) { "LEAN (1 orchestrator + $($DiscoveredDirs.Count - 1) nested specialists)" } else { "FULL (all $($DiscoveredDirs.Count) skills)" }

Write-Host "excel-agent-skills Installer" -ForegroundColor Cyan
Write-Host "  Source     : $SkillsSource"
Write-Host "  Target     : $ResolvedTarget"
Write-Host "  Discovered : $($DiscoveredDirs.Count) skill folders"
Write-Host "  Profile    : $InstallProfile"
Write-Host "  Guide PDF  : $PdfFileName (MANDATORY)"
Write-Host "  Mode       : $(if ($DryRun) { 'DRY-RUN' } else { 'INSTALL' })"
Write-Host ""

if (-not $DryRun -and -not (Test-Path -LiteralPath $ResolvedTarget)) {
    New-Item -ItemType Directory -Path $ResolvedTarget -Force | Out-Null
}

$Invalid = @()
$InstalledCount = 0
$SkippedCount = 0

if ($Lean) {
    $OrchSrc = Join-Path $SkillsSource $OrchestratorName
    $OrchDst = Join-Path $ResolvedTarget $OrchestratorName
    $SpecialistsDst = Join-Path $OrchDst "specialists"

    if (-not (Test-Path -LiteralPath (Join-Path $OrchSrc "SKILL.md"))) {
        throw "Orchestrator SKILL.md not found: $(Join-Path $OrchSrc 'SKILL.md')"
    }

    $OrchExists = Test-Path -LiteralPath $OrchDst
    $OrchInstalled = $false

    if ($DryRun) {
        if ($OrchExists -and -not $Force) {
            Write-Host "  [DRY-RUN] Would skip existing orchestrator: $OrchestratorName (use -Force to overwrite)" -ForegroundColor Yellow
            $SkippedCount++
        } elseif ($OrchExists -and $Force) {
            Write-Host "  [DRY-RUN] Would overwrite orchestrator: $OrchestratorName -> $OrchDst" -ForegroundColor Green
            $InstalledCount++
            $OrchInstalled = $true
        } else {
            Write-Host "  [DRY-RUN] Would install orchestrator: $OrchestratorName -> $OrchDst" -ForegroundColor Green
            $InstalledCount++
            $OrchInstalled = $true
        }
    } else {
        if ($OrchExists -and -not $Force) {
            Write-Host "  [SKIP] $OrchestratorName already exists at $OrchDst (use -Force to overwrite)" -ForegroundColor Yellow
            $SkippedCount++
        } else {
            if ($OrchExists -and $Force) {
                Remove-Item -LiteralPath $OrchDst -Recurse -Force
            }
            Copy-Item -LiteralPath $OrchSrc -Destination $OrchDst -Recurse -Force
            New-Item -ItemType Directory -Path $SpecialistsDst -Force | Out-Null
            Write-Host "  [OK] Installed orchestrator: $OrchestratorName -> $OrchDst" -ForegroundColor Green
            $InstalledCount++
            $OrchInstalled = $true
        }
    }

    foreach ($Dir in $DiscoveredDirs) {
        $Skill = $Dir.Name
        if ($Skill -eq $OrchestratorName) { continue }
        $SrcPath = $Dir.FullName
        $DstPath = Join-Path $SpecialistsDst $Skill

        if (-not (Test-Path -LiteralPath (Join-Path $SrcPath "SKILL.md"))) {
            Write-Host "  [INVALID] $Skill (missing SKILL.md)" -ForegroundColor Red
            $Invalid += $Skill
            continue
        }

        if ($DryRun) {
            if ($OrchInstalled) {
                Write-Host "  [DRY-RUN] Would nest specialist: $Skill -> $DstPath" -ForegroundColor DarkCyan
                $InstalledCount++
            } else {
                Write-Host "  [DRY-RUN] Would skip nested specialist (parent exists): $Skill" -ForegroundColor Yellow
                $SkippedCount++
            }
            continue
        }

        if (-not $OrchInstalled) {
            $SkippedCount++
            continue
        }

        Copy-Item -LiteralPath $SrcPath -Destination $DstPath -Recurse -Force
        Write-Host "  [OK] Nested specialist: $Skill -> $DstPath" -ForegroundColor DarkCyan
        $InstalledCount++
    }
} else {
    foreach ($Dir in $DiscoveredDirs) {
        $Skill = $Dir.Name
        $SrcPath = $Dir.FullName
        $DstPath = Join-Path $ResolvedTarget $Skill

        $SkillMd = Join-Path $SrcPath "SKILL.md"
        if (-not (Test-Path -LiteralPath $SkillMd)) {
            Write-Host "  [INVALID] $Skill (missing SKILL.md)" -ForegroundColor Red
            $Invalid += $Skill
            continue
        }

        $Exists = Test-Path -LiteralPath $DstPath

        if ($DryRun) {
            if ($Exists -and -not $Force) {
                Write-Host "  [DRY-RUN] Would skip existing: $Skill (use -Force to overwrite)" -ForegroundColor Yellow
                $SkippedCount++
            } elseif ($Exists -and $Force) {
                Write-Host "  [DRY-RUN] Would overwrite: $Skill -> $DstPath" -ForegroundColor Green
                $InstalledCount++
            } else {
                Write-Host "  [DRY-RUN] Would install: $Skill -> $DstPath" -ForegroundColor Green
                $InstalledCount++
            }
            continue
        }

        if ($Exists -and -not $Force) {
            Write-Host "  [SKIP] $Skill already exists at $DstPath (use -Force to overwrite)" -ForegroundColor Yellow
            $SkippedCount++
            continue
        }

        if ($Exists -and $Force) {
            Remove-Item -LiteralPath $DstPath -Recurse -Force
        }

        Copy-Item -LiteralPath $SrcPath -Destination $DstPath -Recurse -Force
        Write-Host "  [OK] Installed $Skill -> $DstPath" -ForegroundColor Green
        $InstalledCount++
    }
}

Write-Host ""
# Mandatory English Guide PDF installation (no opt-out flag by default)
$PdfStatus = ""
if ($DryRun) {
    if (Test-Path -LiteralPath $LocalPdf -PathType Leaf) {
        $LocalSizeMB = [Math]::Round((Get-Item -LiteralPath $LocalPdf).Length / 1MB, 2)
        if (-not (Test-ValidPdf -Path $LocalPdf)) {
            Write-Host "  [DRY-RUN] Local mandatory PDF appears invalid ($LocalPdf); install would fail or require re-download." -ForegroundColor Red
            $PdfStatus = "local PDF invalid"
        } else {
            Write-Host "  [DRY-RUN] Would copy mandatory English guide PDF ($LocalSizeMB MB): $LocalPdf -> $DstPdf" -ForegroundColor Green
            $PdfStatus = "planned (copy local, $LocalSizeMB MB)"
        }
    } else {
        Write-Host "  [DRY-RUN] Local PDF not found; would download mandatory English guide PDF from $PdfDownloadUrl -> $DstPdf" -ForegroundColor Yellow
        $PdfStatus = "planned (HTTPS download)"
    }
} else {
    $TmpPdf = Join-Path $ResolvedTarget "$PdfFileName.tmp.$PID"
    try {
        if (Test-Path -LiteralPath $LocalPdf -PathType Leaf) {
            if (-not (Test-ValidPdf -Path $LocalPdf)) {
                throw "Local mandatory PDF is corrupted or invalid (expected %PDF- header and size > $MinPdfBytes bytes): $LocalPdf"
            }
            Copy-Item -LiteralPath $LocalPdf -Destination $TmpPdf -Force
            Write-Host "  [PDF] Copied local mandatory English guide PDF from $LocalPdf" -ForegroundColor Cyan
        } else {
            Write-Host "  [PDF] Local guide PDF absent; downloading mandatory English guide from $PdfDownloadUrl ..." -ForegroundColor Yellow
            try {
                [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            } catch {
                # Ignore on modern runtimes where TLS is OS-managed
            }
            Invoke-WebRequest -Uri $PdfDownloadUrl -OutFile $TmpPdf -UseBasicParsing -ErrorAction Stop
        }

        if (-not (Test-ValidPdf -Path $TmpPdf)) {
            throw "Mandatory PDF validation failed (missing %PDF- magic bytes or size <= $MinPdfBytes bytes)."
        }

        Move-Item -LiteralPath $TmpPdf -Destination $DstPdf -Force

        if (-not (Test-ValidPdf -Path $DstPdf)) {
            throw "Mandatory PDF validation failed at destination: $DstPdf"
        }

        $FinalSizeMB = [Math]::Round((Get-Item -LiteralPath $DstPdf).Length / 1MB, 2)
        Write-Host "  [OK] Mandatory English guide PDF verified -> $DstPdf ($FinalSizeMB MB)" -ForegroundColor Green
        $PdfStatus = "verified ($FinalSizeMB MB)"
    } catch {
        if (Test-Path -LiteralPath $TmpPdf) {
            Remove-Item -LiteralPath $TmpPdf -Force -ErrorAction SilentlyContinue
        }
        Write-Error "FATAL: Mandatory English guide PDF could not be installed/verified: $($_.Exception.Message)"
        exit 1
    }
}

Write-Host ""
Write-Host "Summary: $InstalledCount $(if ($DryRun) { 'planned' } else { 'installed' }), $SkippedCount skipped, $($Invalid.Count) invalid (total discovered: $($DiscoveredDirs.Count)); Profile: $(if ($Lean) { 'LEAN' } else { 'FULL' }); Guide PDF: $PdfStatus." -ForegroundColor Cyan

if ($Invalid.Count -gt 0) {
    Write-Error "Invalid skill folders (missing SKILL.md): $($Invalid -join ', ')"
    exit 1
}

exit 0

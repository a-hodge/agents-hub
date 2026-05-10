[CmdletBinding()]
param(
    [string]$SourceRoot = "C:\Users\hodge\OneDrive\_work-portal_\_trampe_settles_\_skills_"
)

$ErrorActionPreference = "Stop"

function Ensure-Directory {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path | Out-Null
    }
}

function Remove-IfExists {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
    }
}

function Copy-TreeFiltered {
    param(
        [string]$Source,
        [string]$Destination,
        [string[]]$SkipNames = @()
    )

    Ensure-Directory -Path $Destination

    Get-ChildItem -LiteralPath $Source -Force | ForEach-Object {
        if ($SkipNames -contains $_.Name) {
            return
        }

        $target = Join-Path $Destination $_.Name

        if ($_.PSIsContainer) {
            Copy-TreeFiltered -Source $_.FullName -Destination $target -SkipNames $SkipNames
        }
        else {
            Ensure-Directory -Path (Split-Path -Parent $target)
            Copy-Item -LiteralPath $_.FullName -Destination $target -Force
        }
    }
}

function Parse-Frontmatter {
    param([string]$Frontmatter)

    $map = @{}
    $lines = $Frontmatter -split "\r?\n"

    for ($i = 0; $i -lt $lines.Length; $i++) {
        $line = $lines[$i]

        if ($line -notmatch '^([A-Za-z0-9_-]+):\s*(.*)$') {
            continue
        }

        $key = $matches[1]
        $rest = $matches[2]

        if ($rest -eq '|') {
            $valueLines = @()
            for ($j = $i + 1; $j -lt $lines.Length; $j++) {
                $next = $lines[$j]
                if ($next -match '^[ \t]+') {
                    $valueLines += ($next -replace '^[ \t]+', '')
                    $i = $j
                    continue
                }
                break
            }
            $map[$key] = (($valueLines -join ' ').Trim())
            continue
        }

        if ($rest -eq '') {
            $listValues = @()
            for ($j = $i + 1; $j -lt $lines.Length; $j++) {
                $next = $lines[$j]
                if ($next -match '^[ \t]*-\s+(.*)$') {
                    $listValues += $matches[1].Trim()
                    $i = $j
                    continue
                }
                break
            }
            $map[$key] = $listValues
            continue
        }

        $map[$key] = $rest.Trim()
    }

    return $map
}

function Replace-TextSet {
    param(
        [string]$Text,
        [hashtable]$Map
    )

    $result = $Text
    foreach ($key in $Map.Keys) {
        $result = $result.Replace($key, $Map[$key])
    }
    return $result
}

function Normalize-SkillMarkdown {
    param(
        [string]$SkillPath,
        [string]$SkillName
    )

    $raw = Get-Content -LiteralPath $SkillPath -Raw -Encoding UTF8
    $match = [regex]::Match($raw, "(?s)^---\r?\n(?<frontmatter>.*?)\r?\n---\r?\n(?<body>.*)$")
    if (-not $match.Success) {
        return
    }

    $frontmatter = $match.Groups["frontmatter"].Value
    $body = $match.Groups["body"].Value
    $parsedFrontmatter = Parse-Frontmatter -Frontmatter $frontmatter

    $name = $parsedFrontmatter["name"]
    $description = $parsedFrontmatter["description"]

    if (-not $name) {
        $name = $SkillName
    }

    if (-not $description) {
        $description = "Imported Codex skill."
    }

    $replacements = @{
        'C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\.venv' = '%USERPROFILE%\_ai_sandbox_\junk_drawer\.venv'
        'C:\Users\AdamHodge\_ai_sandbox_\extraction\parser\.venv' = '%USERPROFILE%\_ai_sandbox_\extraction\parser\.venv'
        'C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\' = '%USERPROFILE%\_ai_sandbox_\junk_drawer\'
        'C:\Users\AdamHodge\_ai_sandbox_\' = '%USERPROFILE%\_ai_sandbox_\'
        'C:/Users/AdamHodge/_ai_sandbox_/junk_drawer/.venv' = '%USERPROFILE%\_ai_sandbox_\junk_drawer\.venv'
        'C:\Users\AdamHodge\.claude\skills\pdf-report-builder\references\build_report.py' = 'shared/trampe-settles/scripts/build_report.py'
        'C:/Users/AdamHodge/.claude/skills/pdf-report-builder/references/build_report.py' = 'shared/trampe-settles/scripts/build_report.py'
        'C:\Users\AdamHodge\.claude\skills\[Blank] - Cover Page.docx' = 'shared/trampe-settles/templates/[Blank] - Cover Page.docx'
        'C:\Users\AdamHodge\.claude\projects\<project>\memory\report_conventions.md' = 'project-local memory reference for report conventions'
        '[Blank] - BVC One Page.docx template must be available' = '[Blank] - BVC One Page.docx template must be available from `shared/trampe-settles/templates/`'
        '[Blank] - Cover Page.docx template must be available' = '[Blank] - Cover Page.docx template must be available from `shared/trampe-settles/templates/`'
    }

    $body = Replace-TextSet -Text $body -Map $replacements

    $normalized = @(
        "---"
        "name: $name"
        "description: $description"
        "---"
        ""
        $body.TrimStart()
    ) -join "`r`n"

    Set-Content -LiteralPath $SkillPath -Value $normalized -Encoding UTF8
}

function Normalize-SharedBuildReport {
    param([string]$ScriptPath)

    if (-not (Test-Path -LiteralPath $ScriptPath)) {
        return
    }

    $raw = Get-Content -LiteralPath $ScriptPath -Raw -Encoding UTF8
    $raw = $raw.Replace(
        'COVER_PAGE_TEMPLATE = r"C:\Users\AdamHodge\.claude\skills\[Blank] - Cover Page.docx"',
        'SCRIPT_DIR = Path(__file__).resolve().parent' + "`r`n" +
        'REPO_ROOT = SCRIPT_DIR.parent.parent' + "`r`n" +
        'COVER_PAGE_TEMPLATE = REPO_ROOT / "shared" / "trampe-settles" / "templates" / "[Blank] - Cover Page.docx"'
    )

    Set-Content -LiteralPath $ScriptPath -Value $raw -Encoding UTF8
}

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent $scriptDir

$claudeSkillsRoot = Join-Path $repoRoot "agents\claude\skills"
$codexSkillsRoot = Join-Path $repoRoot "agents\codex\skills"
$sharedTemplatesRoot = Join-Path $repoRoot "shared\trampe-settles\templates"
$sharedScriptsRoot = Join-Path $repoRoot "shared\trampe-settles\scripts"
$registryRoot = Join-Path $repoRoot "registry"
$registryPath = Join-Path $registryRoot "skills.json"
$registryMarkdownPath = Join-Path $registryRoot "skills.md"

Ensure-Directory -Path $claudeSkillsRoot
Ensure-Directory -Path $codexSkillsRoot
Ensure-Directory -Path $sharedTemplatesRoot
Ensure-Directory -Path $sharedScriptsRoot
Ensure-Directory -Path $registryRoot

$inventory = @()

Get-ChildItem -LiteralPath $SourceRoot -Directory | ForEach-Object {
    $skillName = $_.Name
    $skillSource = $_.FullName
    $skillFile = Join-Path $skillSource "SKILL.md"

    if (-not (Test-Path -LiteralPath $skillFile)) {
        return
    }

    $claudeTarget = Join-Path $claudeSkillsRoot $skillName
    $codexTarget = Join-Path $codexSkillsRoot $skillName

    Remove-IfExists -Path $claudeTarget
    Remove-IfExists -Path $codexTarget

    Copy-TreeFiltered -Source $skillSource -Destination $claudeTarget -SkipNames @(".git")
    Copy-TreeFiltered -Source $skillSource -Destination $codexTarget -SkipNames @(".git", "README.md", "WARP.md", "LICENSE")

    Normalize-SkillMarkdown -SkillPath (Join-Path $codexTarget "SKILL.md") -SkillName $skillName

    $claudeRaw = Get-Content -LiteralPath (Join-Path $claudeTarget "SKILL.md") -Raw -Encoding UTF8
    $claudeMatch = [regex]::Match($claudeRaw, "(?s)^---\r?\n(?<frontmatter>.*?)\r?\n---\r?\n")
    $claudeFrontmatter = if ($claudeMatch.Success) { $claudeMatch.Groups["frontmatter"].Value } else { "" }
    $parsedClaudeFrontmatter = Parse-Frontmatter -Frontmatter $claudeFrontmatter
    $description = $parsedClaudeFrontmatter["description"]

    $inventory += [pscustomobject]@{
        name = $skillName
        description = $description
        source = $skillSource
        claude_path = "agents/claude/skills/$skillName"
        codex_path = "agents/codex/skills/$skillName"
    }
}

$rootTemplates = @(
    "[Blank] - BVC One Page.docx",
    "[Blank] - Cover Page.docx"
)

foreach ($template in $rootTemplates) {
    $sourcePath = Join-Path $SourceRoot $template
    if (Test-Path -LiteralPath $sourcePath) {
        Copy-Item -LiteralPath $sourcePath -Destination (Join-Path $sharedTemplatesRoot $template) -Force
    }
}

$rootScripts = @(
    "generate_bvc_report.py"
)

foreach ($script in $rootScripts) {
    $sourcePath = Join-Path $SourceRoot $script
    if (Test-Path -LiteralPath $sourcePath) {
        Copy-Item -LiteralPath $sourcePath -Destination (Join-Path $sharedScriptsRoot $script) -Force
    }
}

$pdfBuilderScript = Join-Path $SourceRoot "pdf-report-builder\references\build_report.py"
if (Test-Path -LiteralPath $pdfBuilderScript) {
    Copy-Item -LiteralPath $pdfBuilderScript -Destination (Join-Path $sharedScriptsRoot "build_report.py") -Force
    Normalize-SharedBuildReport -ScriptPath (Join-Path $sharedScriptsRoot "build_report.py")
}

$inventory | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath $registryPath -Encoding UTF8

$markdownLines = @(
    "# Skill Registry"
    ""
    "| Skill | Description | Claude | Codex |"
    "|---|---|---|---|"
)

foreach ($item in $inventory) {
    $safeDescription = ($item.description -replace "\|", "\/").Trim()
    $markdownLines += "| $($item.name) | $safeDescription | $($item.claude_path) | $($item.codex_path) |"
}

$markdownLines -join "`r`n" | Set-Content -LiteralPath $registryMarkdownPath -Encoding UTF8

Write-Host "Imported $($inventory.Count) Claude skill(s)."
Write-Host "Claude copies: $claudeSkillsRoot"
Write-Host "Codex copies:  $codexSkillsRoot"
Write-Host "Registry:      $registryPath"

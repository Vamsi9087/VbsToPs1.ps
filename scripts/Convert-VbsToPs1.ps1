<#
.SYNOPSIS
    Rule-based (non-AI) converter that translates common VBScript syntax
    patterns into PowerShell equivalents.

.DESCRIPTION
    This is a PATTERN-MATCHING converter, not a semantic one. It handles the
    common, well-known VBS -> PowerShell syntax swaps. Anything it cannot
    confidently translate is left in place and flagged with a
    "# TODO: manual review" comment so a human can fix it by hand.

.PARAMETER SourceFolder
    Folder containing the .vbs files to convert (searched recursively).

.PARAMETER OutputFolder
    Folder where converted .ps1 files will be written (mirrors subfolders).
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$SourceFolder,

    [Parameter(Mandatory = $true)]
    [string]$OutputFolder
)

if (-not (Test-Path $SourceFolder)) {
    Write-Warning "Source folder '$SourceFolder' does not exist. Nothing to convert."
    exit 0
}

New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

# Ordered list of (pattern, replacement) rules.
# Order matters: more specific patterns run before generic ones.
$rules = @(
    # Comments
    @{ Pattern = "^\s*'(.*)$";                              Replace = '# $1' }

    # Variable declarations: Dim x, y, z  ->  $x = $null ; $y = $null ; $z = $null
    @{ Pattern = '^\s*Dim\s+(.+)$';                          Replace = { param($m)
            $names = $m[1] -split '\s*,\s*'
            ($names | ForEach-Object { "`$$_ = `$null" }) -join "`n" } ; IsScript = $true }

    # MsgBox / WScript.Echo -> Write-Host
    @{ Pattern = 'MsgBox\s*\((.*?)\)';                        Replace = 'Write-Host $1' }
    @{ Pattern = 'MsgBox\s+(.*)$';                            Replace = 'Write-Host $1' }
    @{ Pattern = 'WScript\.Echo\s*(.*)$';                     Replace = 'Write-Host $1' }

    # CreateObject -> New-Object -ComObject
    @{ Pattern = 'CreateObject\("(.+?)"\)';                   Replace = 'New-Object -ComObject "$1"' }

    # On Error Resume Next -> SilentlyContinue preference
    @{ Pattern = 'On Error Resume Next';                      Replace = "`$ErrorActionPreference = 'SilentlyContinue'" }
    @{ Pattern = 'On Error Goto 0';                           Replace = "`$ErrorActionPreference = 'Stop'" }

    # If / Then / End If block openers (simple single-line form)
    @{ Pattern = '^\s*If\s+(.+?)\s+Then\s*$';                 Replace = 'if ($1) {' }
    @{ Pattern = '^\s*ElseIf\s+(.+?)\s+Then\s*$';              Replace = '} elseif ($1) {' }
    @{ Pattern = '^\s*Else\s*$';                               Replace = '} else {' }
    @{ Pattern = '^\s*End If\s*$';                             Replace = '}' }

    # For...Next (simple numeric loop)
    @{ Pattern = '^\s*For\s+(\w+)\s*=\s*(.+?)\s+To\s+(.+)$';   Replace = 'for ($$1 = $2; $$1 -le $3; $$1++) {' }
    @{ Pattern = '^\s*Next\s*$';                                Replace = '}' }

    # Function / Sub declarations
    @{ Pattern = '^\s*Function\s+(\w+)\((.*?)\)';               Replace = 'function $1 { param($2)' }
    @{ Pattern = '^\s*Sub\s+(\w+)\((.*?)\)';                    Replace = 'function $1 { param($2)' }
    @{ Pattern = '^\s*End Function\s*$';                        Replace = '}' }
    @{ Pattern = '^\s*End Sub\s*$';                             Replace = '}' }

    # String concatenation operator: & -> +   (best-effort, review recommended)
    @{ Pattern = '(?<=")\s*&\s*(?=")';                          Replace = ' + ' }

    # Boolean/nothing keywords
    @{ Pattern = '\bTrue\b';                                    Replace = '$true' }
    @{ Pattern = '\bFalse\b';                                   Replace = '$false' }
    @{ Pattern = '\bNothing\b';                                 Replace = '$null' }
    @{ Pattern = '\bNot\b';                                     Replace = '-not' }
    @{ Pattern = '\bAnd\b';                                     Replace = '-and' }
    @{ Pattern = '\bOr\b';                                      Replace = '-or' }
)

function Convert-VbsLine {
    param([string]$Line)

    $original = $Line
    $matched  = $false

    foreach ($rule in $rules) {
        if ($rule.IsScript) {
            if ($Line -match $rule.Pattern) {
                $Line = & $rule.Replace $Matches
                $matched = $true
            }
        }
        elseif ($Line -match $rule.Pattern) {
            $Line = [regex]::Replace($Line, $rule.Pattern, $rule.Replace)
            $matched = $true
        }
    }

    # Flag lines that still look like raw VBS and weren't touched by any rule
    $looksLikeVbs = $original -match '\b(Set|ReDim|Wend|Do While|Loop|Case|Select)\b'
    if ($looksLikeVbs -and -not $matched) {
        $Line = "$Line  # TODO: manual review - unconverted VBS construct"
    }

    return $Line
}

$vbsFiles = Get-ChildItem -Path $SourceFolder -Filter *.vbs -Recurse

if (-not $vbsFiles) {
    Write-Host "No .vbs files found in '$SourceFolder'."
    exit 0
}

foreach ($file in $vbsFiles) {
    $relativePath = Resolve-Path -Relative $file.FullName
    $destPath = Join-Path $OutputFolder ($file.BaseName + ".ps1")
    $destDir  = Split-Path $destPath -Parent
    New-Item -ItemType Directory -Path $destDir -Force | Out-Null

    Write-Host "Converting $relativePath -> $destPath"

    $convertedLines = Get-Content -Path $file.FullName | ForEach-Object {
        Convert-VbsLine -Line $_
    }

    $header = @(
        "# Auto-converted from: $($file.Name)"
        "# Generated by Convert-VbsToPs1.ps1 (rule-based, NOT AI)"
        "# Review all '# TODO' lines before using this script."
        ""
    )

    ($header + $convertedLines) | Set-Content -Path $destPath -Encoding UTF8
}

Write-Host "`nDone. Converted $($vbsFiles.Count) file(s) into '$OutputFolder'."
Write-Host "Search for '# TODO: manual review' in the output to find lines needing attention."

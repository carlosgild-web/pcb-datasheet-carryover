# Finds the code the video's "Under the hood" panel shows, by file + function (never by line number)
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-10] Initial version (the PowerShell counterpart of the other portfolio
#                     repos' lines.mjs).
#
# Dot-source it. A storyboard callout names a file, a function and one or more regexes; the
# excerpt is the matching lines of that function as they are in the repository now, with their
# current line numbers. tests\Common.Tests.ps1 checks that every callout still resolves.

function Get-PcbCodeExcerpt {
    <#
    .SYNOPSIS
    The lines of a function that match the given patterns, with a little context.
    .PARAMETER File
    Path relative to the repository root, e.g. PCBSpec\Core.ps1.
    .PARAMETER Function
    The function's name; the excerpt never leaves its body.
    .PARAMETER Match
    Regexes; every one must match at least one line of the function.
    .PARAMETER Context
    Lines shown before and after each match (gaps are marked with an ellipsis line).
    .OUTPUTS
    PSCustomObject File, Function, Line (where the function starts), Lines (No, Text, Hot).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [Parameter(Mandatory)][string]$File,
        [Parameter(Mandatory)][string]$Function,
        [Parameter(Mandatory)][string[]]$Match,
        [int]$Context = 0
    )
    $path = Join-Path $Root $File
    if (-not (Test-Path -LiteralPath $path)) { throw "callout: file not found: $File" }
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Function }, $true)
    if (-not $fn) { throw "callout: function $Function not found in $File" }
    $first = $fn.Extent.StartLineNumber
    $body = $fn.Extent.Text -split "`r?`n"
    $hot = @{}
    foreach ($pattern in $Match) {
        $hits = @(for ($i = 0; $i -lt $body.Count; $i++) { if ($body[$i] -match $pattern) { $i } })
        if (-not $hits) { throw "callout: no line of $Function ($File) matches '$pattern'" }
        foreach ($i in $hits) { $hot[$i] = $true }
    }
    $show = @{}
    foreach ($i in $hot.Keys) { for ($j = [Math]::Max(0, $i - $Context); $j -le [Math]::Min($body.Count - 1, $i + $Context); $j++) { $show[$j] = $true } }
    # common indentation removed, so the excerpt fits the panel
    $indexes = @($show.Keys | Sort-Object)
    $indent = ($indexes | ForEach-Object { if ($body[$_] -match '^( *)\S') { $Matches[1].Length } } | Measure-Object -Minimum).Minimum
    $lines = New-Object System.Collections.ArrayList
    $previous = $null
    foreach ($i in $indexes) {
        if ($null -ne $previous -and $i -gt $previous + 1) { [void]$lines.Add([PSCustomObject]@{ No = $null; Text = '...'; Hot = $false }) }
        $text = $body[$i]
        if ($text.Length -ge $indent) { $text = $text.Substring([int]$indent) }
        [void]$lines.Add([PSCustomObject]@{ No = $first + $i; Text = $text; Hot = [bool]$hot[$i] })
        $previous = $i
    }
    [PSCustomObject]@{ File = $File; Function = $Function; Line = $first; Lines = @($lines) }
}

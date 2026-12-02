# The v1.2.0 fixed-range copy, kept ONLY to compare it with the 2.0 carry-over
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-7] Copy-SpecRanges and its five ranges from v1.2.0 ZPCBSpec_Common.ps1,
#                     unchanged except that it uses the module's New-PcbExcel / Close-PcbExcel /
#                     Set-PcbCellValue (the same code, renamed in 2.0). The public repository has no
#                     v1.2.0 tag, so tests\Compare-Versions.ps1 dot-sources this file instead.
#
# Not part of the tool. Do not call it from PCBSpec\.

# The ranges of the first sheet (INPUT_Mask) that v1.0.0 - v1.2.0 copied, by cell address.
$LegacyRanges = @('A5:S5', 'A9:S16', 'A18:S36', 'A39:S102', 'A122:S172')

function Copy-LegacyRange {
    <#
    .SYNOPSIS
    The v1.2.0 autofill: copies the old data sheet's values into a copy of the new template, cell
    by cell at the SAME addresses, inside fixed ranges.
    .DESCRIPTION
    A cell is written when the source value is not empty, differs from the destination, and the
    destination is an input cell (no formula, top-left of a merge, unlocked on a protected sheet).
    It does not know what a field means: if the new template inserts a row, every value below it
    lands one field off. It does not check Excel's validation either.
    .OUTPUTS
    PSCustomObject with Copied and Skipped lists (Address, Old, New, Reason).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourcePath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [string[]]$Ranges = $LegacyRanges
    )
    $copied = New-Object System.Collections.ArrayList
    $skipped = New-Object System.Collections.ArrayList
    $excel = New-PcbExcel
    try {
        $srcWb = $excel.App.Workbooks.Open($SourcePath, 0, $true)
        $dstWb = $excel.App.Workbooks.Open($DestinationPath, 0, $false)
        $srcWs = $srcWb.Sheets.Item(1)
        $dstWs = $dstWb.Sheets.Item(1)
        $protected = [bool]$dstWs.ProtectContents
        foreach ($r in $Ranges) {
            $srcRange = $srcWs.Range($r)
            $dstRange = $dstWs.Range($r)
            $srcData = $srcRange.Value2
            $dstData = $dstRange.Value2
            for ($i = 1; $i -le $srcRange.Rows.Count; $i++) {
                for ($j = 1; $j -le $srcRange.Columns.Count; $j++) {
                    $s = $srcData[$i, $j]
                    $d = $dstData[$i, $j]
                    if ($null -eq $s -or ($s -is [string] -and $s -eq '')) { continue }
                    if ($s -is [bool] -or $d -is [bool]) { if ($s -is [bool] -and $d -is [bool] -and $s -eq $d) { continue } }
                    elseif ($s -eq $d) { continue }
                    $cell = $dstRange.Cells.Item($i, $j)
                    $reason = $null
                    if ($cell.HasFormula) { $reason = 'formula' }
                    elseif ($cell.MergeCells -and $cell.MergeArea.Cells.Item(1, 1).Address() -ne $cell.Address()) { $reason = 'merged' }
                    elseif ($protected -and $cell.Locked) { $reason = 'locked' }
                    $entry = [PSCustomObject]@{ Address = $cell.Address($false, $false); Old = $d; New = $s; Reason = $reason }
                    if ($reason) { [void]$skipped.Add($entry); continue }
                    if ($s -is [bool] -or $s -is [double]) { Set-PcbCellValue -Range $cell -Value $s }
                    else { Set-PcbCellValue -Range $cell -Value ([string]$s) }
                    [void]$copied.Add($entry)
                }
            }
        }
        $dstWb.Save()
        $srcWb.Close($false)
        $dstWb.Close($false)
    }
    finally { Close-PcbExcel $excel }
    [PSCustomObject]@{ Copied = $copied; Skipped = $skipped }
}

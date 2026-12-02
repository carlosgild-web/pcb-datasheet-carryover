# PSScriptAnalyzer settings for PCB Spec (see docs\STYLE.md)
# Version: 2.0.0
# History:
# 2026-11-30 v2.0.0 - [RS-0] Initial version.
@{
    Severity     = @('Error', 'Warning')

    ExcludeRules = @(
        # Internal GUI functions: every state-changing action is confirmed by the user in a
        # dialog before it runs, so -WhatIf/-Confirm would add nothing.
        'PSUseShouldProcessForStateChangingFunctions'
        # tools\*.ps1 are console scripts and report progress with Write-Host on purpose.
        'PSAvoidUsingWriteHost'
    )

    Rules        = @{
        PSPlaceOpenBrace           = @{ Enable = $true; OnSameLine = $true; NewLineAfter = $true; IgnoreOneLineBlock = $true }
        PSPlaceCloseBrace          = @{ Enable = $true; NewLineAfter = $true; IgnoreOneLineBlock = $true; NoEmptyLineBefore = $false }
        PSUseConsistentIndentation = @{ Enable = $true; IndentationSize = 4; Kind = 'space'; PipelineIndentation = 'IncreaseIndentationForFirstPipeline' }
        PSUseConsistentWhitespace  = @{ Enable = $true; CheckOpenBrace = $true; CheckOpenParen = $true; CheckOperator = $false; CheckSeparator = $true; CheckInnerBrace = $true; CheckPipe = $true }
        PSAvoidUsingCmdletAliases  = @{ Enable = $true }
        PSUseCompatibleSyntax      = @{ Enable = $true; TargetVersions = @('5.1') }
    }
}

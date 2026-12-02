# PCB Spec - coding standard

Applies to every PowerShell and XAML file in this repository. Goal: code that a PCB tools
engineer who did not write it can read, change and test safely. `PSScriptAnalyzerSettings.psd1`
enforces the mechanical parts, and the unit test *"code follows the analyzer rules"* fails on
any warning.

## 1. Layout of the code

| Path | Contains |
|---|---|
| `ZPCBSpec_TD4PCB.ps1` | Entry point only: parameters, `Import-Module`, `Start-PcbSpec`. Zuken calls this file, so its name and `-Project` never change. |
| `PCBSpec\PCBSpec.psd1` / `.psm1` | Module manifest and loader (StrictMode, assemblies, the three parts below). |
| `PCBSpec\Core.ps1` | No UI and no Excel: configuration, versions, decisions, XML log, files. Pure functions where possible. |
| `PCBSpec\Excel.ps1` | Everything that talks to Excel through COM: reading versions, status scan, carry-over engine, report, demo files. |
| `PCBSpec\UI.ps1` | WPF: XAML loader, main window, dialogs, the action orchestrator. |
| `PCBSpec\ui\` | `Theme.xaml`, one `.xaml` per window, `icons\`. |
| `tools\` | Developer scripts (icons, demo design). |
| `tests\` | Pester tests and the UI robot. |

Rules:
- **Dialogs only ask; one orchestrator acts.** A `Show-Pcb*Dialog` function returns the user's
  choice (`'Add'`, `'CarryOver'`, `$true` ...). Copying files, writing Excel and closing the
  main window happen in `Invoke-PcbDataSheet` / `Invoke-PcbCarryOver`, never in a button handler
  of another window.
- **No dot-sourced scripts with parameters, no hidden shared variables.** Data is passed as
  parameters. Module-wide state (the main window, the status scan) lives in `$script:` variables
  declared at the top of the module part that owns it.
- **Core functions don't touch the UI, and Excel functions don't show dialogs.** They return
  objects; the UI decides what to show.

## 2. Naming

| Thing | Style | Example |
|---|---|---|
| Functions | `Verb-PcbNoun`, approved verb (`Get-Verb`), singular noun | `Get-PcbFileVersion`, `Copy-PcbInputValue` |
| Parameters, object properties | PascalCase | `-ProjectFile`, `$sheet.TemplateVersion` |
| Local variables | camelCase | `$backupPath`, `$fieldMap` |
| Module state | `$script:` + PascalCase | `$script:MainUi` |
| XAML `x:Name` | camelCase with a type prefix | `btnAdd`, `txtTitle`, `chkAgree`, `tglReminders`, `cardPcb`, `imgApp`, `pbProgress` |
| Window kinds (`Tag` on each window) | PascalCase | `Main`, `UpdateDialog`, `Report` |
| Change IDs | `<AREA>-<n>` | `H1` (bug), `UI-4`, `RS-2` (restructure), `CO-3` (carry-over) |

Type prefixes: `btn` Button, `txt` TextBlock/TextBox, `chk` CheckBox, `tgl` toggle switch,
`img` Image, `glyph` icon glyph, `bd` Border, `grd` Grid, `pb` ProgressBar, `exp` Expander,
`lst` list, `card` card button, `pill` status pill.

## 3. Functions
- `[CmdletBinding()]` and **comment-based help** (`.SYNOPSIS`, plus `.DESCRIPTION`, `.PARAMETER`,
  `.OUTPUTS` and `.EXAMPLE` when not obvious). `Get-Help <function> -Full` must be useful.
- Typed parameters, with `[Parameter(Mandatory)]` where the function cannot work without them.
- Return objects (`[PSCustomObject]`), not formatted text. Build objects with **one constructor
  function** per kind (`New-PcbSheetContext`, `New-PcbFieldResult`), so every property always
  exists (required by StrictMode).
- Discard unwanted pipeline output with `[void]` or `| Out-Null`. Method calls that return a value
  (e.g. `Dispatcher.Invoke`, `ArrayList.Add`) are the usual source of stray output.
- No aliases (`%`, `?`, `select`, `ls`). Use full cmdlet and parameter names in module code.
- After adding or renaming a module function, run `.\tools\Update-ModuleManifest.ps1`. The
  manifest lists the exports explicitly, and a unit test checks the list.
- Hot loops over thousands of cells: plain `foreach`, no pipelines (`| Where-Object`) and no
  function calls per cell. Precompute lookup hashtables (see `Get-PcbInputField`).

## 4. Errors
- The module runs with `Set-StrictMode -Version Latest`, and the entry point with
  `$ErrorActionPreference = 'Stop'`.
- Every user action is wrapped once, in the orchestrator, in `try/catch` that shows
  `Show-PcbMessage -Icon Error`. Messages say what happened and what is unchanged
  ("Your file was not changed").
- **No empty `catch {}`**. If an error really is ignorable (cleanup of a COM object, for
  example), write `catch { Write-Verbose "..." }` with the reason.
- Never `exit` inside a function or handler (see M7). Return a result instead.

## 5. Excel (COM)
- Always through `New-PcbExcel` / `Close-PcbExcel` (hidden, alerts off, macros off, own process
  ended at the end). Never stop Excel processes you didn't start (H1).
- Open files read-only unless you write them. Write values only with `Set-PcbCellValue`, which
  keeps the .NET type and avoids the PowerShell COM binder cache bug.
- Never write to a formula, locked or merged non-anchor cell (H3).

## 6. WPF / XAML
- One XAML file per window, `Tag` set to the window kind, styles from `Theme.xaml` through
  `DynamicResource`, and `SizeToContent="Height"` for dialogs.
- Load windows with `Import-PcbXaml`, which returns `@{ Window = ...; Controls = @{ name = control } }`.
  Use `$ui.Controls.btnAdd`; no generated `var_*` variables.
- Every interactive control is keyboard reachable and has `AutomationProperties.Name` when its
  content is not text. Text colors must pass WCAG AA (a unit test checks the theme).
- Don't put non-ASCII characters in `.ps1` files (PowerShell 5.1 reads BOM-less files as ANSI).
  Use `[char]0x2192` and similar.

## 7. Files and documentation
Every `.ps1` starts with this header. Add a History entry for every change.

```powershell
# <Short title>
# Description: <what this file is for>
# Version: 2.0.0
# History:
##########################################################
#
# 2026-11-30 v2.0.0
# - [RS-1] <what changed and why>
#
##########################################################
```

- Use `#region <Topic>` / `#endregion` to group functions.
- Comments explain **why**, especially at a fix (`# [H3] ...`). Don't leave old code commented
  out; git has the history.
- Every change also gets a CHANGELOG line (same ID) and a commit message listing the IDs.

## 8. Formatting
- Opening brace on the same line; `else`, `catch` and `finally` start on a new line after the closing brace (Stroustrup style). One-line blocks such as `if ($x) { return }` are fine. 4 spaces, at most about 120 characters per line.
- One blank line between functions, no trailing whitespace, CRLF line endings
  (`.gitattributes`).
- A pipeline longer than one line breaks after the `|`.

## 9. Tests
- A new function in `Core.ps1` gets unit tests. Excel behaviour gets an integration test on a
  copy of a sample template (`tools\New-SampleTemplates.ps1`). A new window or dialog gets an end-to-end robot test.
- Tests never touch real projects. They use `$TestDrive` sandboxes or `New-PcbDemoDesign -Root`.
- `.\tests\Run-Tests.ps1` must be green before every commit.

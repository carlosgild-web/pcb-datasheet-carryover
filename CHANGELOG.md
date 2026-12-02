# Changelog

All notable changes to the PCB Spec tool are documented here.
Format: [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) · Versioning: [SemVer](https://semver.org/)
(MAJOR = breaking change, MINOR = new feature, PATCH = bug fix).

## [Unreleased]

## [2.1.0] - 2026-12-02

First public release (IDs `GH-n`): synthetic sample templates instead of the company ones, a
double-click launcher, a reproducible comparison with the previous version, a license and CI.
The repository starts from a fresh history: the development history before 2.1.0 contained
the company templates and is not published. The entries below 2.1.0 describe that work.

### Added
- **GH-1** `tools/New-SampleTemplates.ps1` builds synthetic sample templates with Excel. Every
  label and option is invented, but the form mechanics of the real ones are kept:
  - item codes, labels, named-list, literal and dependent (`INDIRECT`) dropdowns;
  - number ranges, the 'Responsible' list from the form's own inputs;
  - a formula label row, an unlabeled continuation row, formula cells, a protected sheet.

  The document properties name no person, company or save path.
- **GH-3** Unit test "Shipped templates contain no private data": no comments, external links,
  images, custom properties (sensitivity labels) or save path, and the sample author.
- **GH-5** `PCBSpec.bat`: double-click to start the tool without a console window
  (`conhost --headless`, which also works where Windows Terminal is the default console).
  Arguments are passed on (`PCBSpec.bat -Project <design>`). `ZPCBSpec_TD4PCB.ps1` now shows
  a startup error in a message box, because there is no console to show it, and still
  throws it.
- **GH-7** Reproducible comparison of the previous version with the carry-over, on the sample
  templates: `tests/Compare-Versions.ps1` (restored, now with `-Report` and `-PassThru`) runs
  the v1.2.0 fixed-range copy from `tests/legacy/LegacyCopy.ps1` (no git tag needed) and the
  carry-over on the same change. Results in `docs/comparison.md` and
  `docs/comparison/results.json`: 135 vs 282 of 284 values in the right field, 77 vs 0 inputs
  Excel rejects. `tests/Comparison.Tests.ps1` (tag Excel) keeps those numbers honest.
- **GH-8** `LICENSE` (MIT) and GitHub Actions CI (`.github/workflows/ci.yml`): PSScriptAnalyzer
  and the unit tests (`Run-Tests.ps1 -Fast`) on Windows PowerShell 5.1. The Excel and GUI
  suites need Excel and run locally.
- **GH-9** README GIF recorded from the real tool: `tests/showcase/Record-Demo.ps1` drives the
  demo design with the test suite's UI robot (real pointer, real Excel), records it with ffmpeg
  and checks every visible text for a local path or user name; `tests/showcase/Build-Gif.ps1`
  speeds up the carry-over wait and labels its real length.
- **GH-10** README video with an "Under the hood" panel: `video/storyboard.json`,
  `video/CodeExcerpt.ps1` (code by file + function, unit-tested so a refactor can't break it
  silently) and `video/Build-Video.ps1` (every frame drawn with WPF, composed with ffmpeg; SRT,
  README copy, poster, social preview). See `docs/video.md`.

### Changed
- **GH-2** `TD4PCB.xlsx`, `TD4PCB-Overmold.xlsx` and `TD4FPC.xlsx` are now the synthetic
  samples from GH-1. The company templates are removed from the repository; production
  still reads the real ones from the Userware folder.
- **GH-3** Integration tests use the counts of the sample (287 input fields instead of 273).
  The carry-over scenarios are unchanged and pass on the sample. Docs (README, TESTING,
  CARRY-OVER, STYLE) explain the sample templates.
- **GH-11** README rewritten to the portfolio standard (pitch, GIF, video, what it demonstrates,
  invariants with their tests, comparison, limitations, screenshots); the developer sections
  moved to `docs/DEVELOPMENT.md`. TESTING describes the comparison suite.
- **GH-4** No personal or project identifiers in the code: the author line without the
  department code, and the demo design name instead of a project number in help examples
  and mockups.

### Fixed
### Removed
- **GH-6** Untracked leftovers: `NODESIGN/` (obsolete since UI-8), and the generated
  `sandbox/` and `tests/output/`, which are rebuilt on demand.

### Templates
| File | Internal version | Cell |
|---|---|---|
| TD4PCB.xlsx (sample) | 2024/01a | Hilfen!B1 |
| TD4PCB-Overmold.xlsx (sample) | 2025_ver01 | Hilfen!B1 |
| TD4FPC.xlsx (sample) | V1.4 | Datenblatt!Q66 |

## [2.0.0] - 2026-11-30

A simpler code base (one module, a coding standard), plus a new **carry-over** that moves the
user's values into a new template version by field meaning instead of cell address. It
reports everything it could not carry over. IDs: `RS-n` = restructure (same behavior),
`CO-n` = carry-over. MAJOR version: the copy behaves differently (see "Changed").

### Added
- **RS-0** `docs/STYLE.md` coding standard and `PSScriptAnalyzerSettings.psd1`. Unit tests now
  enforce the standard: zero analyzer warnings, Verb-Pcb* names with approved verbs and help,
  an explicit export list, ASCII-only `.ps1` files, and the module version equal to `VERSION`.
- **RS-11** `tools/Update-ModuleManifest.ps1` keeps the export list in sync.
- **CO-1..CO-3** Carry-over engine (`docs/CARRY-OVER.md`).
  - Every input field of the old and new file is identified by its **row label + item
    code** (a1, b9 ...) and its position in the row, not by its cell address.
  - Inserted, deleted and moved rows no longer misplace values. Renumbered codes and
    reworded labels are still matched.
  - Every written value is checked by **Excel's own validation**. A value the new version
    rejects (no longer in a dropdown, out of range ...) is **not written** and is reported
    with the reason and the allowed options.
  - A second pass handles dependent dropdowns. Template defaults that no longer fit the
    user's entries are reported too.
  - Values that were already invalid in the old file are labeled as such.
- **CO-4** Preview in the consent dialog, before anything is written: "N values carried over,
  N new fields, N removed, about N may not fit".
- **CO-6** `.xlsx` reader. Fields, styles (locked), merges, validations and values are read
  straight from the file. That takes 1-2 s instead of 15-20 s through Excel, and works while
  the file is open in Excel.
- **CO-7** Report window (`ReportDialog.xaml`), replacing the result dialog.
  - Counters: carried over / need your attention / new fields / no longer in the template.
  - A "To check" / "All changes" filter.
  - Old value next to the new file's value, with the reason and options.
  - **Show in Excel** selects the field in the new file.
- **CO-8** HTML report saved next to the backup
  (`yyyyMMdd_HHmmss_TD4PCB_update_report.html`) as a permanent, printable record.
- **CO-5** Realistic test data: `New-PcbDemoProjectFile` fills every field with a valid value.
  `New-PcbNextTemplate` builds a changed TD4PCB 2025/01a: a row inserted, a row deleted, a
  dropdown option removed, a number range changed. The demo design uses both, so the demo
  shows a real report.
- **CO-9** `tests/Compare-Versions.ps1` runs the v1.2.0 copy (taken from the git tag) and the
  new carry-over on the same changed template. It replaces `Compare-V100.ps1`. Measured on
  the company template (not reproducible from the public repository; see GH-7 for the
  sample-template numbers):

  | | v1.2.0 | 2.0.0 |
  |---|---|---|
  | Values in the right field (of 242) | 68 | 238 (the other 4 are reported, not written) |
  | Inputs Excel rejects afterwards | 56 | 5, all reported for the user to choose |
  | Formulas kept (184) | 184 | 184 |
  | What the user is told | a list of row numbers | each field to check, with the reason |

### Changed
- **RS-1..RS-10** The code is now one PowerShell module, `PCBSpec\`, with the same behavior.
  All 102 tests of 1.2.0 passed before the carry-over work started.
  - `Core.ps1`: configuration, versions, decision, XML log, update reminders, card status,
    carry-over matching, HTML report. No UI and no Excel.
  - `Excel.ps1`: COM instances, `.xlsx` reader, status scan, carry-over writing, demo design.
  - `UI.ps1`: XAML loader, main window, dialogs, and the orchestrators `Invoke-PcbDataSheet`
    and `Invoke-PcbCarryOver`.
  - `ZPCBSpec_TD4PCB.ps1` keeps its name and `-Project`; it only imports the module and calls
    `Start-PcbSpec`.
  - Functions are named `Verb-PcbNoun`. The `v1.0.0 $PCBSpecData` object becomes the sheet
    context (`ProjectFile`, `TemplateFile`, `LogFile` ...).
  - XAML names follow camelCase with a type prefix (`btnAdd`, `cardPcb`). The windows moved
    to `PCBSpec\ui\`.
  - **Dialogs only ask:** they return the user's choice, and one orchestrator performs the
    action. The consent dialog is created fresh each time, so the double-handler risk (H5)
    and the hidden-modal-loop workaround from 1.2.0 are gone by design.
  - `Set-StrictMode -Version Latest` is on for the whole module. Empty `catch` blocks now log
    the reason.
- **CO-1** The copy no longer uses fixed ranges and no longer skips rows (1-4, 6-8, 17, 37-38,
  103-121, 173+). Every input field of the form is considered. Configuration: `InputSheet` /
  `InputArea` replace `Ranges`.

### Fixed
- **RS-9** The window icon is loaded into memory. Before, `app.ico` stayed locked while the tool
  was open, which blocked a git branch switch.
- **CO-3** Dropdown values that a new template no longer offers were written anyway, which
  broke the dropdowns (the original reason rows were excluded from the copy). They are now
  refused and reported.

### Removed
- `ZPCBSpec_Common.ps1`, `ZPCBSpec_ValidateFileVersion.ps1`, `ConfirmWindow.ps1` and
  `CopyFromPreviousExcel_Basic.ps1`. Their code now lives in the module.
- `ResultDialog.xaml`, `Copy-PcbRange` (fixed-range copy) and `Get-PcbExcludedRow`.

### Known issues
- Only the `INPUT_Mask` sheet is carried over. `Layer-Template` and the `OUTPUT_Page_*` sheets
  also contain unlocked cells; it needs to be decided whether those hold user input.
- The Overmold icon is still pending (Gemini limit). The card shows a glyph.
## [1.2.0] - 2026-11-30

Complete UI renewal: Windows 11 Fluent-style light theme, bundled icons, status at a glance.
IDs `UI-n` are used in code comments and script History headers. The logic and the 1.1.0
fixes are unchanged.

### Added
- **UI-1** `PCB_Spec/Theme.xaml`: shared theme. It defines colors (accent #2F6F9F, every
  text color passes WCAG AA 4.5:1), type scale, and the Primary / Secondary / Subtle / Card
  button, CheckBox and ProgressBar styles. `Import-ZPCBXaml` merges it into every window.
- **UI-3** Icons generated with Gemini and processed by `tools/Build-Icons.ps1`
  (background removal, trim, 32-256 px PNGs, multi-size `app.ico`). They ship in
  `PCB_Spec/icons/` and the Zuken icon folder is no longer needed. Sources and prompts are
  in `assets/icons/`.
- **UI-4** Status of every data sheet on the main window cards ("Up to date", "Update
  available 2023/01a -> 2024/01a", "Not in this project yet", "Reminders off", ...).
  Versions are read in a background runspace (`Start-SpecStatusScan`), so the window
  opens instantly. A click reuses that result when the file hasn't changed, so Excel
  isn't read a second time.
- **UI-6** `MessageDialog.xaml` / `New-SpecMessageDialog`: themed messages instead of the
  system MessageBox.
- **UI-7** Busy overlay ("Checking TD4PCB...") while a data sheet is checked. Before, the
  window froze with no feedback.
- `tests/Render-Mockups.ps1`: renders every window with sample data for design review.
- **UI-8** Demo design for manual testing: `tools/New-DemoDesign.ps1` builds
  `sandbox\Prj\Zuken\DEMO_PCB_CTRL_V01` (ignored by git) with one scenario per card:
  TD4PCB outdated (2023/01a with sample entries), TD4FPC up to date, Overmold missing.
  It also builds a template folder, `sandbox\Userware\ZPCBSpec`. `-Reset` rebuilds it.
  - Starting `ZPCBSpec_TD4PCB.ps1` **without `-Project`** now opens this demo design,
    marked "Demo design", instead of the non-existent `NODESIGN`. Zuken always passes
    `-Project`, so production is unchanged.
  - If `-Project` points to a missing folder, a warning banner says so.
- **UI-9** "Update reminders" On/Off switch in the main window footer. It replaces the
  one-way "Reset version check settings" (v1.0.0) and the "Turn back on" link.
  - **Off:** no data sheet is version-checked until switched On; files open directly.
  - **On:** checks everything again and clears every per-sheet "Don't remind me".
  - Stored as `VersionCheck="On|Off"` on the `<Project>` node of the XML log. A
    missing attribute means On, so older logs keep working.
  - The label shows "On", "Off", or "On · off for N data sheets".

### Changed
- **UI-2** Main window redesigned:
  - Header with app icon and project name.
  - The data sheets are now real card buttons, reachable with Tab and opened with Enter,
    each with an icon, description and status pill. Before, they were link-styled labels
    the keyboard couldn't reach.
  - Footer with "Open working folder" and the "Update reminders" switch (UI-9).
- **UI-5** One dialog per purpose instead of one XAML resized in code:
  - `AddToProjectDialog` (file missing).
  - `UpdateDialog`: version comparison plus three option cards. "Update and carry over
    my data" is marked recommended; "Don't remind me about <version>" sits under "Keep
    my current file".
  - `AutofillConsentDialog`: three numbered steps, review checkbox, "Start update".
  - `ProgressDialog`: current step, progress bar, details log.
  - `ResultDialog`: key numbers, rows not carried over, backup, "Open folder".
- Dialogs are owned by and centered on the main window. Wording is reviewed for clarity:
  actions are verbs, and no system jargon.

### Fixed
- Update offer for TD4FPC / Overmold showed an error ("Cannot bind argument to parameter
  'Ranges'"), because those templates have no autofill ranges. Found by the E2E tests.
- The autofill consent dialog could keep a hidden modal loop alive after "Start update",
  which hung the tool. Found by the E2E tests; the dialog now really closes.
- Accessibility review (WCAG 2.1 AA):
  - The checkbox outline used #B9C3CE (1.8:1). It now uses `ControlBorderBrush` #6E7B88
    at 1.5 px, which is at least 3:1 (WCAG 1.4.11).
  - The dialog icon image has an accessible name.
  - A unit test checks text contrast (4.5:1) and control-outline contrast (3:1).

### Removed
- `PCB_Spec/ConfirmCopyFileToProject.xaml` (replaced by the dialogs above).

### Known issues
- The Overmold icon is not generated yet: Gemini's free tier refused further images. The
  card shows a document glyph until `assets/icons/source/overmold.jpg` is added and
  `tools/Build-Icons.ps1` is run (see `assets/icons/PROMPTS.md`).

## [1.1.0] - 2026-11-30

Bug sweep based on the v1.0.0 code review. IDs (H = high, M = medium, L = low) are
also used in the code comments (`# [H1] ...`) and in the script History headers.

### Fixed
- **H1** `CopyFromPreviousExcel_Basic.ps1`, `ConfirmWindow.ps1`: no longer runs
  `Stop-Process EXCEL -Force` (closed every Excel window, unsaved work lost). Only checks
  whether the project file is open (`Test-FileLocked`) and asks the user to close it.
- **H2** `ZPCBSpec_ValidateFileVersion.ps1`, `ConfirmWindow.ps1`: "Don't ask me again"
  now records the skipped template version (`SkippedVersion`); a newer template asks again.
  Existing logs keep working.
- **H3** Autofill (`Copy-SpecRanges`): only writes input cells - unlocked, no formula, top-left
  of a merge. v1.0.0 replaced template formulas (e.g. `P39 =Hilfen!A427`) with constants.
- **H4** Backups are named `yyyyMMdd_HHmmss_<file>` (+ `_2`, `_3`...) and never overwritten;
  v1.0.0 overwrote the first backup on a second update the same day.
- **H5** `ConfirmWindow.ps1`: agreement-window handlers attached once; after Cancel + Attempt
  again, v1.0.0 ran the autofill twice.
- **H6** `CopyFromPreviousExcel_Basic.ps1`: timer stopped at the start of the tick and errors
  caught; an error no longer re-runs the copy in a loop.
- **M1** `$ZPCBSpecROOTDir` was undefined; template paths now come from `Get-ZPCBSpecConfig`.
- **M2** Autofill availability no longer uses `Substring(0,4)`/`[int]` (threw for `V1.4`,
  numeric or empty versions).
- **M3** Update offered only when the template is newer (`Compare-SpecVersion`), not for any
  difference (a project newer than the template was told to "update").
- **M4** "Excluded rows" message computed from the ranges: `1-4, 6-8, 17, 37-38, 103-121, 173+`
  (v1.0.0 said 7, 17, 37, 104, 174). It also lists the cells kept from the new template.
- **M5** Reset version check: always wired, reloads the log before saving (v1.0.0 could drop
  entries) and shows the real state.
- **M6** Booleans copied as Booleans (v1.0.0 wrote the text "True").
- **M7** `exit` inside event handlers removed (ended the whole tool); Cancel returns to the
  main window.
- **M8** Versions read with one hidden, read-only Excel with alerts off (no invisible
  "file in use" prompt, one Excel instead of two per click).
- **M9** Autofill no longer unprotects the input sheet (v1.0.0 left it unprotected).
- **M10** Agreement window: Cancel is always enabled (v1.0.0 required ticking "I agree").
- **L2** Excel COM objects released; duplicate `Close()` calls removed.
- **L3** Errors shown in a message box instead of `Write-Error`; no stray pipeline output.
- Autofill result could become an array because `Dispatcher.Invoke` output leaked into the
  function result (found by the end-to-end tests).

### Changed
- **L4** New `ZPCBSpec_Common.ps1` with all logic (config, versions, log, Excel, XAML loader)
  and comment-based help (`Get-Help Copy-SpecRanges -Full`). GUI scripts call it.
- Paths are configurable: `ZPCBSPEC_ROOT` (templates), `ZPCBSPEC_ICONS` (icons). Missing icons
  no longer prevent the windows from loading.
- Agreement window text mentions that formulas and labels of the new version are kept.

### Removed
- **L1** `MainWindow.xaml`: off-screen leftover controls (Close / Create Design / Help buttons,
  Testmode banner, "Selected source" and user/SAP texts).

### Added
- Automated tests in `tests/` (Pester 5+): unit, Excel integration and GUI end-to-end with a
  UI robot and window screenshots; `tests/Compare-V100.ps1` shows each bug in v1.0.0 vs v1.1.0.
  See `TESTING.md`.
- `ZPCBSPEC_TEST_MODE=1`: records "open in Excel" and message boxes instead of showing them
  (used by the tests only).

### Known issues (backlog)
- Autofill assumes the old and new template use the same cell addresses on the first sheet;
  a template with inserted rows needs new ranges in `Get-ZPCBSpecConfig`.
- Autofill exists for TD4PCB only.

## [1.0.0] - 2026-11-30

Baseline: the existing tool, put under version control as it was.

### Added
- `ZPCBSpec_TD4PCB.ps1`: main window (`-Project <path>`) with Flex / Overmold / PCB panels,
  "Open my working file directory" and "Reset version check settings".
- `ZPCBSpec_ValidateFileVersion.ps1`: compares the project's data sheet version against the
  Userware template (`C:\CAx\App\Userware\ZPCBSpec\`) and keeps an XML log
  (`<Project>\job\SV\App\PCBSpec\ZPCBSpec_TD4PCB.xml`).
- `ConfirmWindow.ps1`: copies a missing data sheet into the project, or handles an outdated one:
  attempt autofill, copy new version with backup, open existing file (optionally "don't ask again"), or exit.
- `CopyFromPreviousExcel_Basic.ps1`: autofill of TD4PCB (ranges A5:S5, A9:S16, A18:S36,
  A39:S102, A122:S172) with progress window and dated backup.
- Version number shown in the main window title, read from the `VERSION` file.
- Repository setup: `VERSION`, `CHANGELOG.md`, `README.md`, `.gitignore`, `.gitattributes`.

### Templates
| File | Internal version | Cell |
|---|---|---|
| TD4PCB.xlsx | 2024/01a | Hilfen!B1 |
| TD4PCB-Overmold.xlsx | 2025_ver01 | Hilfen!B1 |
| TD4FPC.xlsx | V1.4 | Datenblatt!Q66 |

### Known issues (all fixed in 1.1.0, see above)
1. `ZPCBSpec_ValidateFileVersion.ps1`: `$ZPCBSpecROOTDir` is undefined, so `Template_Excel_File`
   holds only the file name. It only works because the root dir is prepended later.
2. `ConfirmWindow.ps1`: `Substring(0,4)` on the project version throws if the version is null,
   shorter than 4 characters, or numeric.
3. `ZPCBSpec_TD4PCB.ps1`: if no XML log exists, the Reset button stays enabled but does nothing.
4. `MainWindow.xaml`: leftover controls placed off-screen (testmode, Create Design, Close, Help,
   selected source).
5. Excel COM objects opened only for viewing are never released; `btn_open` calls `Close()` twice.
6. `CopyFromPreviousExcel_Basic.ps1`: choosing to keep Excel open calls `exit`, which silently
   ends the host script.

[Unreleased]: https://github.com/carlosgild-web/pcb-datasheet-carryover/compare/v2.1.0...HEAD
[2.1.0]: https://github.com/carlosgild-web/pcb-datasheet-carryover/releases/tag/v2.1.0

# PCB Spec: data sheet carry-over

[![CI](https://github.com/carlosgild-web/pcb-datasheet-carryover/actions/workflows/ci.yml/badge.svg)](https://github.com/carlosgild-web/pcb-datasheet-carryover/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Windows](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D6)
![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1-5391FE)
![WPF](https://img.shields.io/badge/UI-WPF%20%2F%20XAML-512BD4)
![Excel](https://img.shields.io/badge/Excel-COM%20%2B%20Open%20XML-217346)
![Pester](https://img.shields.io/badge/tests-Pester%205-6B4FBB)

**For PCB designers who keep a technical data sheet per design:** every few months the company's Excel template
gets a new version, with rows inserted, rows deleted and dropdown options changed, and every design's sheet
has to move to it without losing what the engineer already typed. PCB Spec is the desktop tool Zuken CR-8000
opens for that. It checks each data sheet against its template and carries every value into the new version
by **what the field is**: its row label and item code, not its cell address. It writes only what Excel's
own validation accepts, and reports the rest with the allowed options. **Every value lands in the right
field, or you're told why.**

![The demo design: TD4PCB has an update; Update and carry over my data; the preview counts; the carry-over (sped up and labelled); the report with 282 carried over and 2 refused; Show in Excel selects the refused Surface finish field, which moved from G52 to G53](docs/showcase/demo.gif)

<sub>The real tool on its demo design, driven by the test suite's UI robot, with the real pointer and Excel. The
20-second carry-over is sped up, and the label says by how much.</sub>

### The 2½-minute video: the real tool, under the hood

[![Video poster: the update report next to the "Under the hood" panel, which shows Get-PcbRejectReason and the refused value from the take](docs/showcase/poster.png)](docs/video.md)

The same flow, next to the code that runs at each step and the data of that take. Then the measured comparison
with the previous version. **[What it shows, and is it real? →](docs/video.md)**

## Quick start

```bat
git clone https://github.com/carlosgild-web/pcb-datasheet-carryover.git
cd pcb-datasheet-carryover
PCBSpec.bat
```

You need Windows and Microsoft Excel (desktop). There is nothing to install: it's Windows PowerShell 5.1 and WPF.
Without a design, the tool opens its **demo design**, where TD4PCB is one template version behind. Choose
**Update and carry over my data** to see the preview, the carry-over and the report.

Built by **Carlos Velazquez** · [LinkedIn](https://www.linkedin.com/in/carlos-v-90b99149) · open to AI automation engineering roles (remote)

## What this demonstrates

- **Legacy modernization with a measured result:** the old copy put 135 of 284 values in the right field after a
  template change; 2.0 puts 282 and reports the other 2. Anyone with Excel can rerun it
  ([`docs/comparison.md`](docs/comparison.md)).
- **Matching by meaning, failing safe:** fields are keyed by label + item code, with three unambiguous match rules.
  Whatever can't be matched or isn't accepted is reported, never guessed ([`PCBSpec/Core.ps1`](PCBSpec/Core.ps1)).
- **Desktop UI automation:** a robot drives the real WPF windows through UI Automation, for 12 end-to-end tests.
  The same robot recorded this README's GIF and video ([`tests/TestHelpers.ps1`](tests/TestHelpers.ps1),
  [`tests/showcase/`](tests/showcase/)).
- **Office automation that respects the user:**
  - Excel COM writes values and checks them with Excel's own validation.
  - An Open XML reader takes 1-2 s instead of 15-20 s, and works while the file is open.
  - The user's Excel is never closed or killed ([`PCBSpec/Excel.ps1`](PCBSpec/Excel.ps1)).
- **A standard enforced by tests:**
  - one module under StrictMode, with approved `Verb-Pcb*` names and help on every function;
  - 0 PSScriptAnalyzer warnings and ASCII-only scripts;
  - CI on GitHub Actions ([`docs/STYLE.md`](docs/STYLE.md)).
- **AI-assisted delivery:** built with Claude Code from a plan, every change reviewed and traced by ID (`H1`,
  `UI-3`, `CO-2` ...) in the code and the [CHANGELOG](CHANGELOG.md).

## The problem

A PCB design carries a technical data sheet: hundreds of entries about layers, materials, surface finish, panel
and marking, which the board maker builds from. The sheet is an Excel form with item codes, dropdowns that depend
on other fields, number ranges, formulas and a protected sheet. When the template changes, each design's sheet
has to move to the new version.

Up to v1.2 the tool copied fixed cell ranges at the same addresses. One inserted row, and every value below it
landed in the field above its own, silently. Values the new dropdowns no longer offered were written anyway.
2.0 takes this to one click:

- a **preview** before anything is written: how many values carry over, what's new, what's gone, what may not fit;
- every value **carried by field meaning**, even when rows moved;
- **only accepted values written**, judged by Excel's own validation;
- a **report** of everything that needs the user, with **Show in Excel**, saved as HTML next to a dated backup.

## Before and after

Same input, both algorithms: the sample template's 2023/01a file, every field filled in, carried into a 2025/01a
with a row inserted, a row deleted, a dropdown option removed and a number range changed.

| | v1.2 fixed-range copy | 2.0 carry-over |
|---|---|---|
| Values in the right field (of 284) | 135 | **282** |
| Inputs Excel rejects after the copy | 77 | **0** |
| Formulas kept (template has 7) | 7 | 7 |
| What the user is told | which rows it never copies | 2 to check, 2 new, 2 removed, each with the reason |

From [`docs/comparison/results.json`](docs/comparison/results.json), written by `tests\Compare-Versions.ps1 -Report`.
The v1.2 algorithm is kept, for this comparison only, in [`tests/legacy/`](tests/legacy/LegacyCopy.ps1).

## Every value lands in the right field, or you're told why

| # | Invariant | Where it is enforced (file + test) |
|---|---|---|
| 1 | A field is found by its label + item code + position, never by its cell address alone | `Set-PcbFieldKey`, `Compare-PcbInputField` in [`Core.ps1`](PCBSpec/Core.ps1) · `Excel.Integration.Tests.ps1`: "a field moved by the inserted row is carried to its NEW address" |
| 2 | A match must be unambiguous; otherwise the field is reported as removed or new | `Compare-PcbInputField` · `Common.Tests.ps1`: "Carry-over matching (pure)"; `Excel.Integration.Tests.ps1`: "new field and removed field are reported" |
| 3 | A value Excel's validation refuses is not written, and is reported with the allowed options | `Copy-PcbInputValue` in [`Excel.ps1`](PCBSpec/Excel.ps1) · "a value no longer in the dropdown is NOT written, and the options are listed"; "a number outside the new range is NOT written" |
| 4 | Formulas, labels and the sheet protection of the new version are never overwritten | `Get-PcbInputField` (unlocked, no formula, merge anchor) · "Excel accepts every input of the result ..., formulas and protection intact" |
| 5 | The user's file is replaced only after a verified, dated, never-overwritten backup | `Invoke-PcbCarryOverWork` in [`UI.ps1`](PCBSpec/UI.ps1), `New-PcbBackupPath` · `Common.Tests.ps1`: "Backups [H4]"; `Gui.E2E.Tests.ps1`: "... one backup [H4]" |
| 6 | The user's Excel is never closed or killed; an open file stops the update and nothing changes | `Test-PcbFileLocked`, `Close-PcbExcel` · `Gui.E2E.Tests.ps1`: "does not kill Excel when the file is open ..."; `Excel.Integration.Tests.ps1`: "Excel process hygiene" |
| 7 | Nothing is written before the user has seen the preview and agreed | `Show-PcbConsentDialog` in `UI.ps1` · `Excel.Integration.Tests.ps1`: "preview: 2 new fields, 2 removed, and predicts the 2 values ..." |
| 8 | The shipped templates contain no company data | [`tools/New-SampleTemplates.ps1`](tools/New-SampleTemplates.ps1) · `Common.Tests.ps1`: "Shipped templates contain no private data" |

## How it works

```mermaid
flowchart LR
    Z[Zuken CR-8000<br/>or PCBSpec.bat] --> M[Main window<br/>status of each data sheet]
    M -->|background runspace<br/>reads versions| S[(.xlsx files)]
    M -->|template is newer| U[Update dialog]
    U --> P[Plan<br/>Get-PcbInputField x2<br/>Compare-PcbInputField]
    P --> C[Preview + consent]
    C --> W[Write with Excel COM<br/>check Validation.Value<br/>undo what is refused]
    W --> B[Verified backup,<br/>swap, HTML report]
    B --> R[Report window<br/>Show in Excel]
```

- **Reading** (`Read-PcbXlsxSheet`, `Get-PcbInputField`): the `.xlsx` is opened as a zip of XML parts. An input field is
  an unlocked cell with no formula, at the top-left of its merge, with its value, validation, row label and item code.
- **Matching** (`Set-PcbFieldKey`, `Compare-PcbInputField`): a pure function. It tries the same key, then the same item
  code, then the same label. Ambiguity means no match.
- **Writing** (`Copy-PcbInputValue`): one hidden Excel instance writes top-down and keeps what `Validation.Value`
  accepts. A second pass handles dependent dropdowns.
- **The windows** (`PCBSpec\ui\*.xaml`): dialogs only ask, and one orchestrator acts.

Details: [docs/CARRY-OVER.md](docs/CARRY-OVER.md).

## Evaluation

The comparison above is a test: `tests\Comparison.Tests.ps1` reruns both algorithms. It fails if the numbers
change, or if 2.0 stops beating the old copy on any line.

During 2.0 development the same comparison ran on the real company template, which isn't published: v1.2 placed
68 of 242 values correctly and left 56 inputs Excel rejects; 2.0 placed 238 and reported the other 4. Those
numbers can't be reproduced here. The sample template has the same form mechanics, but different rows.

## Honest limitations

- **Only the input sheet is carried over.** `INPUT_Mask` is. `Layer-Template` and the `OUTPUT_Page_*` sheets also
  have unlocked cells, and whether those hold user input is still to be decided.
- **Windows and desktop Excel only.** The tool needs Excel to write and validate. GitHub's runners have no Excel,
  so CI runs the 89 unit tests; the 35 Excel and GUI tests run locally.
- **The sample templates are synthetic.** They reproduce the real form's mechanics, with invented labels and options.
- **The Overmold card has no icon yet.** The image generator's free tier refused it, so it shows a glyph.

## Screenshots

| | |
|---|---|
| ![Main window: three data sheet cards; TD4PCB says Update available 2023/01a to 2025/01a](docs/showcase/main.png) | ![Update dialog: your file 2023/01a, new template 2025/01a, three choices](docs/showcase/update.png) |
| Each data sheet's status, from a background scan | A newer template: carry over, start empty, or keep |
| ![Consent dialog with the preview: 284 values carried over, 2 new fields, 2 no longer in the template](docs/showcase/preview.png) | ![Update report: 282 carried over, 2 need your attention, 2 new, 2 removed](docs/showcase/report.png) |
| The preview, before anything is written | The report: what needs you, with reasons and options |
| ![All changes: every field with its old and new cell](docs/showcase/report-all.png) | ![Excel with the Surface finish cell selected at G53, empty, with its dropdown](docs/showcase/excel-field.png) |
| All changes, old cell next to new cell | Show in Excel: the refused field, moved from G52 to G53 |

## Try it

**Requirements:** Windows 10 or 11 with Windows PowerShell 5.1 (built in) and desktop Microsoft Excel. To run the
tests you also need Pester 5 and PSScriptAnalyzer 1.24 (`Install-Module Pester, PSScriptAnalyzer -Scope CurrentUser`).

| Command | What it does |
|---|---|
| `PCBSpec.bat` | Opens the demo design, without a console window |
| `PCBSpec.bat -Project "C:\CAx\Prj\Zuken\<design>"` | Opens a design; this is what Zuken calls |
| `.\tools\New-DemoDesign.ps1 -Reset` | Puts the demo design back to its start: TD4PCB outdated, TD4FPC up to date, Overmold missing |
| `.\tests\Compare-Versions.ps1` | Runs the previous version and 2.0 on the same change and prints the table |

In production the templates are read from `C:\CAx\App\Userware\ZPCBSpec\` (or `ZPCBSPEC_ROOT`), and each design's
files live in `<design>\job\SV\App\PCBSpec\`. The demo design has its own template folder under `sandbox\`.

## Development

```powershell
.\tests\Run-Tests.ps1          # everything: unit, Excel integration, comparison, GUI end-to-end (~10 min)
.\tests\Run-Tests.ps1 -Fast    # unit tests and the coding standard, no Excel (~20 s, what CI runs)
```

**Checks (last full run):** 124 Pester tests, all passing:

- 89 unit tests, including the coding standard and the private-data check;
- 18 Excel integration tests;
- 5 comparison tests;
- 12 GUI end-to-end tests.

| Folder / file | Role |
|---|---|
| `PCBSpec\` | The module: `Core.ps1` (no UI, no Excel), `Excel.ps1` (COM + Open XML), `UI.ps1` (windows), `ui\*.xaml` |
| `ZPCBSpec_TD4PCB.ps1`, `PCBSpec.bat` | Entry point (what Zuken calls) and double-click launcher |
| `TD4PCB.xlsx`, `TD4FPC.xlsx`, `TD4PCB-Overmold.xlsx` | Synthetic sample templates, built by `tools\New-SampleTemplates.ps1` |
| `tests\` | Pester suites, the UI robot, the comparison and its legacy algorithm, `showcase\` (GIF and video takes) |
| `video\` | The README video: storyboard, code excerpts, WPF-rendered stage, ffmpeg ([docs/video.md](docs/video.md)) |
| `tools\` | Sample templates, demo design, icons, module manifest |
| `docs\` | [CARRY-OVER](docs/CARRY-OVER.md), [comparison](docs/comparison.md), [STYLE](docs/STYLE.md), [DEVELOPMENT](docs/DEVELOPMENT.md), [video](docs/video.md) |

How to change the code, the UI conventions, releases and templates: [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).
Tests in detail: [TESTING.md](TESTING.md).

## How it was built

I built this project with [Claude Code](https://claude.com/claude-code) as an AI coding assistant, phase by phase:
a bug sweep (1.1), a UI renewal (1.2), the module and the carry-over (2.0), and the public release (2.1).

**My part:** the requirements and the product decisions, the plan for each phase, and the review of every change.
The decisions include:

- carry by field meaning instead of address;
- refuse a value rather than force it;
- a preview before any write;
- synthetic templates for publication.

**Claude Code's part:** most of the code, under that direction, and the technical options it proposed and measured.

Every change is traced by ID in the [CHANGELOG](CHANGELOG.md) and in a comment at the change.

## About

A standalone desktop-automation project in my portfolio. It started in 2025 as a tool I wrote for PCB designers
working in Zuken CR-8000, and was rebuilt as 2.0 and published with synthetic templates, without company data.
Also: the Hilda & Luna series, AI tools for a fictional bead-making company:

1. [local-rag-ollama](https://github.com/carlosgild-web/local-rag-ollama): fully local RAG with cited answers over versioned documents
2. [luna-hybrid-agent](https://github.com/carlosgild-web/luna-hybrid-agent): an agent that picks between document search, read-only SQL and an FX API
3. [hl-create-design](https://github.com/carlosgild-web/hl-create-design): KiCad projects with the company title block; the AI guides, the code decides
4. [hl-bead-studio](https://github.com/carlosgild-web/hl-bead-studio): glass beads and charms from a sentence to CAD, drawing and render

And [windows-system-monitor](https://github.com/carlosgild-web/windows-system-monitor): config-driven monitoring with a local AI incident assistant.

Changes: [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE)

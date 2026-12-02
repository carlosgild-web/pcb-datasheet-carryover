# Testing the PCB Spec tool

## Requirements
- Windows PowerShell 5.1 (the same host the tool runs in)
- Microsoft Excel (the integration and GUI tests use real Excel through COM)
- Pester 5 or later (`Get-Module -ListAvailable Pester`; tested with Pester 6.2)
- Git (one unit test checks `.gitignore` with `git check-ignore`)

The tests do **not** need Zuken or the Userware share. Each test builds its own sandbox in
a temp folder: a copy of the three sample templates (`tools\New-SampleTemplates.ps1`) acts as
Userware, plus an empty project.
The tool is pointed at the sandbox with `ZPCBSPEC_ROOT`. Real project data is never touched.

## Run

```powershell
.\tests\Run-Tests.ps1                  # all suites, about 10 minutes (124 tests)
.\tests\Run-Tests.ps1 -Fast            # unit tests only, about 20 s, no Excel (what CI runs)
.\tests\Compare-Versions.ps1           # v1.2 fixed-range copy vs 2.x carry-over, same input (docs\comparison.md)
.\tests\Run-Tests.ps1 -ExcludeTag GUI  # unit + Excel integration
.\tests\Render-Mockups.ps1             # every window with sample data -> tests\output\mock_*.png
.\tools\New-SampleTemplates.ps1        # rebuild the three sample templates (needs Excel)
```

Results are shown in the console and written to `tests\output\`: `TestResults.xml` (NUnit)
and one PNG per window state. The output folder is ignored by git.

## Suites

| File | Tag | What it proves |
|---|---|---|
| `Common.Tests.ps1` | (none) | Version parsing and ordering, the decision table, XML log / skip / reset, backup names, excluded rows, file-lock detection, config, the shipped templates contain no private data (comments, links, sensitivity labels, names, paths). **UI:** every window loads themed and without icons; cards are keyboard-reachable named buttons; WCAG AA contrast of every theme text color; status-pill mapping; message dialog buttons; bundled icons and `app.ico` |
| `Excel.Integration.Tests.ps1` | `Excel` | Real version cells of the three templates; the .xlsx reader (287 fields of the TD4PCB sample, also while the file is open); the **carry-over to a changed version** (synthetic 2025/01a): moved fields land on their new address, new/removed fields reported, rejected dropdown and range values not written, Excel accepts every input afterwards, formulas and protection intact; the status scan; the demo design; no leftover Excel processes |
| `Comparison.Tests.ps1` | `Excel` | The previous version's copy (`tests\legacy\LegacyCopy.ps1`) and the carry-over on the same change: 2.x puts more values in the right field, leaves no input Excel rejects, keeps every formula, accounts for every value, and gives the numbers published in `docs\comparison\results.json` |
| `Gui.E2E.Tests.ps1` | `GUI`, `Excel` | The real windows, driven by a UI robot: status cards after the scan; add a missing file (keyboard / UI Automation) and Cancel; carry-over with Cancel + retry, **preview** in the consent dialog and the **report window** (To check / All changes, Show in Excel, HTML report); file open in Excel; "Update, I'll fill it in myself"; "Don't remind me" + the reminders switch; TD4FPC update; demo design; missing design folder |

### How the GUI tests work
`tests\TestHelpers.ps1` contains a small UI robot:
1. Before the tool starts, a WPF `DispatcherTimer` is started on the same thread.
2. While the tool's windows are open (`ShowDialog`), the timer ticks. It finds the visible
   windows through `PresentationSource.CurrentSources` and identifies each one by its
   `Tag`: Main, AddToProject, UpdateDialog, AutofillConsent, Progress, Result or Message.
3. Each test step waits for a window, and optionally for a condition (for example "the
   status scan has finished"). It then takes a PNG screenshot and checks the state: which
   buttons are visible or enabled, which texts and status pills are shown. Finally it
   raises a click, or activates the control through UI Automation, as the keyboard and
   screen readers do.

   The same robot records the README GIF and video (`tests\showcase\Record-Demo.ps1`, see
   [docs/video.md](docs/video.md)): there it also glides the real pointer to each control and holds
   each window long enough to read.
4. After the tool exits, the test checks the results on disk: files copied, backups, the cell
   values and formulas read back from Excel, and the XML log.
5. **Watchdog:** a step that waits more than 120 s, or a tool that hasn't exited 60 s
   after the last step, is reported as a failure, and the modal loops are ended. A hang
   fails the run instead of blocking it.

In test mode (`ZPCBSPEC_TEST_MODE=1`), "open in Excel for the user" and message boxes are
recorded in `$global:ZPCBSpecTestLog` instead of shown, so nothing blocks the run.
Everything else is the production code path.

## Manual check with the demo design
Start the tool without parameters. It opens the demo design, which is created on first
use (no Zuken or Userware share needed):

```powershell
.\PCBSpec.bat                             # double-click works too: no console window
.\ZPCBSpec_TD4PCB.ps1                     # opens sandbox\Prj\Zuken\DEMO_PCB_CTRL_V01
.\tools\New-DemoDesign.ps1 -Reset         # back to the start scenarios after trying things
```

| Card | Start state | What to try |
|---|---|---|
| PCB · TD4PCB | Update available 2023/01a -> 2025/01a (a synthetic next version with an inserted row, a deleted row, a removed dropdown option and a changed number range) | Update and carry over my data: preview, then the report with To check / All changes, Show in Excel, Open full report. Also: Update, I'll fill it in myself; Keep my current file (+ Don't remind me) |
| Flex PCB · TD4FPC | Up to date V1.4 | Click: the file opens directly |
| Overmold PCB | Not in this project yet | Add to project; Cancel |

Footer:
- **Open working folder:** shows the design's `job\SV\App\PCBSpec` folder, which also
  holds the backups and `ZPCBSpec_TD4PCB.xml`.
- **Update reminders:** switch it Off and the PCB card changes to "Reminders off", and a
  click opens the file directly. Switch it On and the update is offered again.

Also check:
- Tab / Enter / Space only, with no mouse.
- 125% and 150% display scaling (Windows Settings > Display).
- A wrong path, `.\ZPCBSpec_TD4PCB.ps1 -Project C:\nowhere`, should show the
  "Design folder not found" banner.

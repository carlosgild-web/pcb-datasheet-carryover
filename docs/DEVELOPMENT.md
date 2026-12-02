# Development

How the code is organized and how to change it. The coding standard is [STYLE.md](STYLE.md), the
carry-over algorithm is [CARRY-OVER.md](CARRY-OVER.md), and the tests are described in
[TESTING.md](../TESTING.md).

## Code layout

```
ZPCBSpec_TD4PCB.ps1          entry point (Zuken calls it with -Project)
        |
        v  Import-Module, Start-PcbSpec
PCBSpec\PCBSpec.psd1/.psm1   module (StrictMode, loads the parts)
  |-- UI.ps1      windows and dialogs (dialogs only ask), orchestrators Invoke-PcbDataSheet /
  |               Invoke-PcbCarryOver, report window
  |-- Core.ps1    config, versions, decisions, XML log, reminders, carry-over matching,
  |               HTML report - no UI, no Excel (unit tested)
  |-- Excel.ps1   Excel COM (hidden instances, writing + validation), .xlsx reader,
  |               status scan, demo design and test files
  '-- ui\         Theme.xaml, one .xaml per window, icons\
```

| Folder / file | Role |
|---|---|
| `docs\STYLE.md` | Coding standard (naming, help, errors, Excel/WPF rules, tests) |
| `docs\CARRY-OVER.md` | How values are carried into a new template version |
| `PCBSpec.bat` | Double-click launcher (no console window) |
| `tools\` | `Build-Icons.ps1`, `New-DemoDesign.ps1`, `New-SampleTemplates.ps1`, `Update-ModuleManifest.ps1` |
| `assets\icons\` | Icon source images and their Gemini prompts |
| `tests\` | Automated tests and the UI robot, see [TESTING.md](../TESTING.md) |

Every function has help: `Import-Module .\PCBSpec\PCBSpec.psd1; Get-Help Copy-PcbInputValue -Full`.

### Configuration (optional environment variables)
| Variable | Default | Purpose |
|---|---|---|
| `ZPCBSPEC_ROOT` | `C:\CAx\App\Userware\ZPCBSpec\` | Template folder |
| `ZPCBSPEC_ICONS` | `PCBSpec\ui\icons\` | Icons (missing icons fall back to a glyph) |
| `ZPCBSPEC_TEST_MODE` | not set | `1` = tests only: don't open Excel or show message boxes |

`Get-PcbConfig` (`PCBSpec\Core.ps1`) defines the version cells, the carry-over input sheet and
area, and the card and icon of each data sheet.


## UI conventions
- **Theme:** every window uses `PCBSpec\ui\Theme.xaml`, which `Import-PcbXaml` merges in.
  Reference its resources with `DynamicResource`:
  - window: `AppWindow`
  - text: `Title`, `Subtitle`, `Body`, `Caption`, `Glyph`
  - buttons: `PrimaryButton` (one per dialog), `SecondaryButton`, `SubtleButton`, `CardButton`
  - others: `Card`, `Pill`, `AppCheckBox`, `ToggleSwitch`, `AppProgressBar`
  - colors: the `*Brush` keys. All text colors pass WCAG AA; a unit test checks this.
- **New dialog:**
  - Copy an existing one, such as `AddToProjectDialog.xaml`, and set a unique `Tag`. The
    test robot identifies windows by it.
  - Name controls camelCase with a type prefix (`btnAdd`, see docs\STYLE.md).
  - Load the dialog with `Import-PcbXaml -Name <file>`, which returns `{ Window; Controls }`.
  - Make the dialog function **return the user's choice**; the orchestrator performs the
    action.
- **Icons:**
  - Small action icons are Segoe Fluent glyphs (`Style="{DynamicResource Glyph}"`).
  - Large icons are PNGs in `PCBSpec\ui\icons\`. To change one, replace its source in
    `assets\icons\source\`, then run `.\tools\Build-Icons.ps1` and
    `.\tests\Render-Mockups.ps1`.
- **Messages:** always use `Show-PcbMessage`, which shows the themed dialog and is recorded
  in test mode.
- **Wording:** buttons are verbs ("Add to project", "Start update"). Titles say what happens.
## Testing
`.\tests\Run-Tests.ps1` runs everything (needs Excel and Pester 5+). Details in [TESTING.md](../TESTING.md).

## Versioning

- The current version is in `VERSION` (SemVer) and appears in the main window title.
- Every change is listed in `CHANGELOG.md`.

### Making a change
1. For bigger work, create a branch: `git switch -c fix/<topic>` or `feat/<topic>`.
2. Edit the code and document it:
   - an entry in the `# History:` header of each touched script (date, version, what and why);
   - a short `# [ID] ...` comment at the change explaining why;
   - comment-based help for new functions;
   - a line under `## [Unreleased]` in `CHANGELOG.md`.
   Follow [STYLE.md](STYLE.md). After adding or renaming a module function, run
   `.\tools\Update-ModuleManifest.ps1`. Run `.\tests\Run-Tests.ps1` before committing.
3. Commit: `git add -A; git commit -m "Fix: <what and why>"`.
4. Push the branch and open a pull request; CI runs the unit tests and the analyzer.

### Making a release
1. Choose the new version: PATCH for fixes (1.0.1), MINOR for features (1.1.0), MAJOR for
   breaking changes (2.0.0).
2. Update `VERSION` and the `# Version:` line in each `.ps1` header.
3. In `CHANGELOG.md`, rename `[Unreleased]` to `[x.y.z] - YYYY-MM-DD` and add a new empty
   `[Unreleased]` section.
4. Commit and tag the release:
   ```powershell
   git commit -am "Release vX.Y.Z"
   git tag -a vX.Y.Z -m "Release vX.Y.Z"
   ```

### Updating a template
The repository ships sample templates only (see the README). Real templates
belong in the Userware folder, not in git.
1. To change a sample, edit `tools\New-SampleTemplates.ps1` and run it.
2. Under `### Templates` in `CHANGELOG.md`, record its new internal version (Hilfen!B1, or
   Datenblatt!Q66 for TD4FPC).
3. Commit.

### History and rollback
| Task | Command |
|---|---|
| View the history | `git log --oneline --decorate` |
| List releases | `git tag` |
| See what changed in a commit | `git show <commit>` |
| Undo one commit (adds a new commit that reverses it) | `git revert <commit>` |
| Restore one file from a release | `git checkout vX.Y.Z -- <file>` |
| Restore everything to a release | `git checkout vX.Y.Z -- .` then commit |
| Look at an old release (read-only) | `git switch --detach vX.Y.Z` (return with `git switch main`) |

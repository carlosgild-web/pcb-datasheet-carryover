# Carry-over: moving a user's values into a new template version

"Update and carry over my data" copies everything the user entered in their old TD4PCB file
into the new template version. It also tells the user what could **not** be carried over.

## Why the old approach failed
Up to v1.2.0 the copy used fixed cell ranges (`A5:S5`, `A9:S16` ...) and the same addresses in
both files. Rows that caused trouble (1-4, 6-8, 17, 37-38, 103-121, 173+) were skipped entirely.
When a new template inserted or deleted a row, values landed in the wrong fields. Values
that a changed dropdown no longer offered were written anyway, which broke the dropdowns.
`tests\Compare-Versions.ps1` measures this on the sample template: v1.2.0 puts 135 of 284
values in the right field and leaves 77 inputs that Excel rejects; the carry-over puts 282
and reports the other 2. Details: [comparison.md](comparison.md).

## How it works now

```
old file ──┐                                   ┌── preview (consent dialog)
           ├─ Get-PcbInputField ─ Compare-Pcb- ┤
new file ──┘   (reads the .xlsx,   InputField   └── Copy-PcbInputValue ── report window
                no Excel)          (matching)        (Excel writes + checks)   + HTML report
```

1. **Inventory (`Get-PcbInputField`, no Excel).** The `.xlsx` file is a zip of XML parts.
   From the input sheet (`INPUT_Mask`, area `A1:S200`) the tool reads every *input field*:
   a cell that is unlocked, has no formula, and is the top-left cell of a merged area. For
   each field it also reads:
   - its value and its validation rule (dropdown list, number range, date ...);
   - the **row label**: the first constant text in columns B-H. Text made by a formula is
     not used, because it changes with the inputs;
   - the **item code** from column A (`a1`, `b9`, `c7`, `d14` ...).

   It takes about 1-2 s per file and works while the file is open in Excel.
2. **Keys (`Set-PcbFieldKey`).** Every field gets a key that describes its meaning, not its
   address:
   - `label|code#n`: the n-th input of the row, left to right;
   - a row without a label continues the labeled row above (`layertype|b1+1#1`);
   - version numbers are removed from labels, because the title row contains
     "Version 2024/01a".
3. **Matching (`Compare-PcbInputField`, pure function).** Every old field is matched with a
   new field, trying in order: the same key, then the same item code and position, then the
   same label and position. The result per field is:

   | Status | Meaning | The user sees |
   |---|---|---|
   | Copied | carried over (also when the field moved) | "Carried over" |
   | NeedsReview | the new version does not accept the value | "Check this value" + reason + options |
   | NewField | new in this version | "New - please fill in" |
   | Removed | no longer in the template | "No longer in template" + the old value |
   | Unchanged / Empty | same value / nothing to copy | not listed |

4. **Preview (`Get-PcbCarryOverPlan`, no Excel).** Before the user starts, the consent dialog
   shows the counts, plus how many values will probably not fit. That estimate checks constant
   dropdown lists and number ranges read from the file. Lists that depend on the user's own
   inputs are only checked when the values are written.
5. **Writing (`Copy-PcbInputValue`, Excel).** Only matched input cells are written, so
   formulas, labels and sheet protection stay untouched.
   - After **each** write, Excel's own validation is asked (`Range.Validation.Value`). A
     value it rejects is undone, so the template value stays.
   - **Second pass:** dependent dropdowns can depend on a field further down the sheet.
     Rejected values are therefore retried once all fields are written, and every written
     value is checked again.
   - Fields the tool did not write keep the template's value. If that value no longer fits
     the user's other entries (or is a required field left empty), it is reported too.
   - For each value to check, the old file is consulted. If the value was **already invalid
     there**, the reason says so.
6. **Report.**
   - The **report window** (`New-PcbReportWindow`) shows four counters. Its list defaults to
     "To check" and can switch to "All changes". It shows the old value next to the new
     file, the reason, and the allowed options. *Show in Excel* selects the field in the new
     file.
   - The same report is saved as **HTML** next to the backup
     (`yyyyMMdd_HHmmss_TD4PCB_update_report.html`), as a permanent, printable record.

## Configuration
In `Get-PcbConfig` (`PCBSpec\Core.ps1`), per data sheet:

| Setting | TD4PCB | Meaning |
|---|---|---|
| `CarryOver` | `$true` | offer "Update and carry over my data" |
| `CarryOverMinYear` | 2019 | oldest project version that may be carried over |
| `InputSheet` | `INPUT_Mask` | sheet with the form |
| `InputArea` | `A1:S200` | part of the sheet that holds the form |

TD4FPC and TD4PCB-Overmold have `CarryOver = $false`. The engine doesn't depend on a
template, so enabling one means setting its `InputSheet` / `InputArea` and checking a
real update on a copy: `Get-PcbCarryOverPlan` (preview), then `Copy-PcbInputValue`.

## Testing
- **Unit tests (`Common.Tests.ps1`):** keys, continuation rows, inserted, removed, renumbered
  and reworded fields, value comparison, HTML.
- **Integration tests (`Excel.Integration.Tests.ps1`):** a real Excel run against a
  synthetic **TD4PCB 2025/01a** (`New-PcbNextTemplate`: one row inserted, one row deleted,
  one dropdown option removed, one number range changed) and a fully filled 2023/01a file
  (`New-PcbDemoProjectFile`). After the copy, **Excel accepts every input** and every
  formula is intact. The tests run on the sample templates (`tools\New-SampleTemplates.ps1`).
- **End-to-end (`Gui.E2E.Tests.ps1`):** preview in the consent dialog, the report window with
  "To check", *Show in Excel*, and the HTML file.

## Known limits
- Only the input sheet is carried over. `Layer-Template` and the `OUTPUT_Page_*` sheets also
  contain unlocked cells; they need a decision on whether they hold user input (see the
  CHANGELOG).
- A field whose label **and** item code both change, and that also moves, cannot be
  recognized. It shows up as "No longer in template" plus "New field", so the user still sees
  both.

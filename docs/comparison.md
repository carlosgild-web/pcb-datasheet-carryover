# Previous version vs carry-over: the comparison

Same input, two algorithms, one measurement. Anyone with Excel can run it again:

```powershell
.\tests\Compare-Versions.ps1            # prints the table (about 1 minute)
.\tests\Compare-Versions.ps1 -Report    # also rewrites docs\comparison\results.json
```

`tests\Comparison.Tests.ps1` (tag `Excel`) runs it and fails if the numbers change or if the
carry-over stops beating the old copy on any line.

## The scenario

- **Old file:** the sample `TD4PCB.xlsx` as version 2023/01a, with every input field filled
  with a valid value (`New-PcbDemoProjectFile`).
- **New template:** version 2025/01a (`New-PcbNextTemplate`), the kind of change a real
  template revision brings:
  - a row inserted ("Data package revision") and a row deleted ("Teardrops");
  - a dropdown option removed ("Surface finish");
  - a number range changed ("Array (Panel)").
- **Expected result:** the 284 values the new version still has a field for, each in that
  field.

## The two algorithms

| | v1.2.0 fixed-range copy | 2.x carry-over |
|---|---|---|
| Code | [`tests/legacy/LegacyCopy.ps1`](../tests/legacy/LegacyCopy.ps1) (kept only for this comparison) | `Copy-PcbInputValue` in [`PCBSpec/Excel.ps1`](../PCBSpec/Excel.ps1) |
| Finds a field by | its cell address, inside five fixed ranges | its row label + item code, and its position in the row |
| Before writing | skips formulas, locked cells and merge continuations | the same, plus Excel's own validation of the value |
| Tells the user | which rows it never copies | every field to check, with the reason and the allowed options |

## Results

From [`comparison/results.json`](comparison/results.json):

| Check | v1.2.0 | 2.x |
|---|---|---|
| Values in the right field (of 284) | 135 | **282** |
| Inputs Excel rejects after the copy | 77 | **0** |
| Formulas on the input sheet (template has 7) | 7 | 7 |
| Cells written | 238 | 282 |
| What the user is told | "rows 1-4, 6-8, 17, 37-38, 103-121, 173+ are not copied" | 2 values to check, 2 new fields, 2 removed, each with a reason |

**What happened to the old copy:**

- **It shifted values.** Between the inserted row and the deleted one, every value landed
  in the field one row above its own, which means something else.
- **It broke dropdowns.** It wrote values the new dropdowns don't offer, so Excel rejects 77
  inputs afterwards.
- **It skipped rows.** Fields outside the five ranges were never copied, and nothing said so.

**What the carry-over did instead:** of the 284 values, 282 landed in their field. The other
2 were **not written**, because the new version no longer accepts them: "Surface finish: HASL
lead-free" (the option is gone) and "Array (Panel): 1" (outside the new range). Both are in
the report with the allowed options.

## On the company template

During 2.0 development the same comparison ran on the real company template, which can't be
published:

| Check | v1.2.0 | 2.0.0 |
|---|---|---|
| Values in the right field | 68 of 242 | 238 of 242 (4 reported) |
| Inputs Excel rejects afterwards | 56 | 5, all reported |

Those numbers can't be reproduced from this repository. The sample template has the same
form mechanics but different rows, so it gives the numbers above.

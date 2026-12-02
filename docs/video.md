# The README video

About 2½ minutes, 1920×1080. It has three parts:

- slides on the problem;
- the real tool on its demo design, next to an **Under the hood** panel with the code that runs at each step and
  the data of that take;
- the measured comparison with the previous version.

## What it shows

| Time | Step | What to notice |
|---|---|---|
| 0:00 | Title | The principle: every value lands in the right field, or you're told why |
| 0:05 | The problem | A new template version inserts a row; a copy by cell address shifts every value below it |
| 0:22 | How 2.0 finds a field | The real key of the take's "Surface finish" field (`surfacefinish\|c1#1`), at row 52 in the old file and row 53 in the new |
| 0:36 | Main window | The status of each data sheet comes from a background runspace (`Start-PcbStatusScan`) |
| 0:45 | Update dialog | An update is offered only when the template is newer (`Compare-PcbVersion`) |
| 0:55 | Preview | 284 values, 2 new, 2 removed, about 2 that may not fit, before anything is written; the matching code and a field that moved in this take |
| 1:13 | Carry-over | The write-then-validate loop of `Copy-PcbInputValue`. The real 25 s are shown in 3 s, and the label says so |
| 1:18 | Report | 282 carried over; the refused "Surface finish: HASL lead-free" with the options the new version allows (payload from the take) |
| 1:30 | Show in Excel | The user's Excel selects G53: the row moved and the dropdown no longer offers that option |
| 1:40 | All changes | Backup first, verified, then the swap and the HTML report (`Invoke-PcbCarryOverWork`) |
| 1:54 | Same input, both algorithms | v1.2: 135 of 284 in the right field, 77 inputs Excel rejects. 2.0: 282 and 0 |
| 2:08 | How it is kept honest | The test counts of the last full run, read from its NUnit file, and the invariants |
| 2:20 | End card | Repository, author, LinkedIn |

The times are approximate: they come from the take, and each recording differs by a second or two.

## Is it real?

Yes. Here is what is real and what is edited.

- **The app part is a screen recording of the real tool.**
  - It runs `ZPCBSpec_TD4PCB.ps1` on the demo design (`tools\New-DemoDesign.ps1 -Reset`), with real Excel.
  - The robot from `tests\TestHelpers.ps1` drives it, which is the same robot the GUI end-to-end tests use.
  - Before each click, it glides the real mouse pointer to the control.
  - ffmpeg `gdigrab` records a fixed area of the screen.
- **The panel's code is the repository's code.**
  - `video\CodeExcerpt.ps1` finds each excerpt with the PowerShell parser, by file, function and regex. The line
    numbers are therefore the current ones.
  - A unit test fails if a callout no longer resolves.
- **The panel's data is the take's own.**
  - The recorder saves the carry-over result that the report window received: the refused value, a moved field,
    the summary. It is in `cues.json` (`data`).
  - Nothing in the panel is typed by hand.
- **The comparison and the test counts are files, not text.**
  - The comparison numbers come from `docs\comparison\results.json`.
  - The test counts come from the last full run's `tests\output\TestResults.xml`.
- **What is edited:**
  - Waits over 3 s are shortened, and labelled with their real length. Only the carry-over itself is shortened
    (about 25 s with Excel).
  - The subtitles and slides are added.
  - Nothing is re-ordered.
- **Privacy:**
  - Before every step, the recorder checks each visible text for a local path or user name.
  - The tool's windows and a plain backdrop stay on top while recording, so no other program can appear.
  - Excel's title bar, which shows the Office account, is placed above the recorded area.

## Record it again

You need Windows, desktop Excel, ffmpeg on the `PATH` and Pester 5. Close Excel first, and don't touch the
mouse while a take runs: the robot moves the real pointer.

```powershell
.\tests\Run-Tests.ps1                              # a full run: the video shows its test counts
.\tests\showcase\Record-Demo.ps1 -Pace Video       # ~2 min take -> tests\output\showcase\video\
.\video\Build-Video.ps1 -Publish                   # -> video\out\ (video.mp4, video-readme.mp4, srt, poster)
```

The README GIF uses the same storyboard at a faster pace:

```powershell
.\tests\showcase\Record-Demo.ps1 -Pace Gif
.\tests\showcase\Build-Gif.ps1                     # -> docs\showcase\demo.gif (~30 s, < 2 MB)
```

| File | Role |
|---|---|
| `tests\showcase\Record-Demo.ps1` | The take: demo design, backdrop, recorder, the robot's storyboard, privacy checks, `cues.json` |
| `tests\showcase\Build-Gif.ps1` | The GIF: three parts of the take; the carry-over sped up with a label |
| `video\storyboard.json` | Slides, the app rows (cut from the take by its cues), subtitles, callouts, payloads |
| `video\CodeExcerpt.ps1` | Code by file + function + regex (PowerShell AST) |
| `video\Build-Video.ps1` | Draws every frame with WPF, cuts and composes with ffmpeg, writes the SRT, the README copy (under 10 MB), the poster and the social preview |

`video\out\` is not committed. The README copy of the video is uploaded to GitHub, and the poster, social preview
and subtitles are copied to `docs\showcase\`.

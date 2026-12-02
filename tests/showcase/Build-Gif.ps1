# Builds docs\showcase\demo.gif from the Gif take of Record-Demo.ps1
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-9] Initial version.
#
# Three parts of the take, from its cues.json:
#   1. main window -> update dialog -> preview -> Start update (real time)
#   2. the carry-over itself (about 25 s with Excel), sped up and labelled with its real length
#   3. report -> Show in Excel -> back to the report (real time)
# Then the README GIF settings: 10 fps, 960 px wide, 96-colour palette (standard section 2).
#
# Usage: .\tests\showcase\Build-Gif.ps1   (after .\tests\showcase\Record-Demo.ps1 -Pace Gif)

[CmdletBinding()]
param([int]$FastSeconds = 2)

$ErrorActionPreference = 'Stop'
$repo = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$take = Join-Path $repo 'tests\output\showcase\gif'
$cues = Get-Content (Join-Path $take 'cues.json') -Raw | ConvertFrom-Json
function Get-Cue([string]$Name) { ($cues.cues | Where-Object step -eq $Name | Select-Object -First 1).ms / 1000.0 }

$a0 = (Get-Cue 'main') - 0.4
$a1 = (Get-Cue 'start') + 1.2
$b1 = (Get-Cue 'report') - 0.1
$c1 = (Get-Cue 'excel_closed') + 0.8
$slow = $b1 - $a1
$speed = $slow / $FastSeconds
$label = "Carrying over 284 values with Excel takes {0:0} s - shown {1:0}x faster" -f ((Get-Cue 'report') - (Get-Cue 'start')), $speed
$font = 'C\:/Windows/Fonts/segoeui.ttf'
$inv = [Globalization.CultureInfo]::InvariantCulture

$filter = (
    "[0:v]trim={0}:{1},setpts=PTS-STARTPTS[a];" +
    "[0:v]trim={1}:{2},setpts=(PTS-STARTPTS)/{3},drawbox=x=0:y=ih-70:w=iw:h=70:color=0x1F2A36@0.85:t=fill," +
    "drawtext=fontfile='{5}':text='{6}':fontcolor=white:fontsize=34:x=(w-tw)/2:y=h-52[b];" +
    "[0:v]trim={2}:{4},setpts=PTS-STARTPTS[c];" +
    "[a][b][c]concat=n=3:v=1:a=0,fps=10,scale=960:-1:flags=lanczos,split[x][y];" +
    "[x]palettegen=max_colors=96:stats_mode=diff[p];[y][p]paletteuse=dither=bayer:bayer_scale=4:diff_mode=rectangle"
) -f $a0.ToString($inv), $a1.ToString($inv), $b1.ToString($inv), $speed.ToString($inv), $c1.ToString($inv), $font, $label

$gif = Join-Path $repo 'docs\showcase\demo.gif'
New-Item -ItemType Directory (Split-Path $gif) -Force | Out-Null
& ffmpeg -y -loglevel error -i (Join-Path $take 'take.mp4') -filter_complex $filter $gif
if ($LASTEXITCODE) { throw "ffmpeg failed ($LASTEXITCODE)" }
$seconds = ($a1 - $a0) + $FastSeconds + ($c1 - $b1)
Write-Host ("demo.gif: {0:0.0} s, {1:0.0} MB ({2})" -f $seconds, ((Get-Item $gif).Length / 1MB), $label) -ForegroundColor Green

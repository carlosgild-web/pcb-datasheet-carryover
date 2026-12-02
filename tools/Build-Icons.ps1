# Builds the tool icons from the Gemini source images
# Description: PCB Spec - icon pipeline (background removal, trim, resize, ICO)
# Version: 1.2.0
# History:
##########################################################
#
# 2026-11-30 v1.2.0
# - [UI-3] Initial version.
#
##########################################################
#
# Input : assets\icons\source\<name>.jpg|png   (square images on a white background)
# Output: PCBSpec\ui\icons\<name>.png            (256 px, transparent, trimmed, padded)
#         PCBSpec\ui\icons\<name>_<size>.png     (96, 64, 48, 32)
#         PCBSpec\ui\icons\app.ico               (16..256, PNG-compressed entries)
#
# Steps per image:
#   1. Flood fill from the image border through near-white pixels (all channels >= -WhiteThreshold)
#      = background. Light objects (the white data sheet) are protected by their darker contour.
#   2. Keep only the largest connected object (drops the detached floor shadow and specks).
#   3. Soft edges: background pixels next to the object get alpha from their distance to white,
#      and their color is un-blended from white (no white halo on dark backgrounds).
#   4. Trim, pad to a square with -Margin, resize with high-quality bicubic.
#
# Usage: .\tools\Build-Icons.ps1            (re-run after adding / replacing a source image)

[CmdletBinding()]
param(
    [int]$WhiteThreshold = 252,
    [double]$Margin = 0.06,
    [int[]]$Sizes = @(256, 96, 64, 48, 32)
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$srcDir = Join-Path $repo 'assets\icons\source'
$outDir = Join-Path $repo 'PCBSpec\ui\icons'
New-Item -ItemType Directory $outDir -Force | Out-Null
Add-Type -AssemblyName System.Drawing

if (-not ('ZPCBSpec.IconTools' -as [type])) {
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace ZPCBSpec {
public static class IconTools {
    // Returns a 32bpp ARGB bitmap with the background removed (same size as input).
    public static Bitmap RemoveBackground(Bitmap src, int white) {
        int w = src.Width, h = src.Height;
        Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        using (Graphics g = Graphics.FromImage(bmp)) g.DrawImage(src, 0, 0, w, h);
        Rectangle r = new Rectangle(0, 0, w, h);
        BitmapData d = bmp.LockBits(r, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
        int[] px = new int[w * h];
        Marshal.Copy(d.Scan0, px, 0, px.Length);

        Func<int, int> minC = p => Math.Min((p >> 16) & 255, Math.Min((p >> 8) & 255, p & 255));

        // 1. flood fill background from the border
        bool[] bg = new bool[w * h];
        Queue<int> q = new Queue<int>();
        for (int x = 0; x < w; x++) { q.Enqueue(x); q.Enqueue((h - 1) * w + x); }
        for (int y = 0; y < h; y++) { q.Enqueue(y * w); q.Enqueue(y * w + w - 1); }
        while (q.Count > 0) {
            int i = q.Dequeue();
            if (bg[i] || minC(px[i]) < white) continue;
            bg[i] = true;
            int x = i % w, y = i / w;
            if (x > 0) q.Enqueue(i - 1); if (x < w - 1) q.Enqueue(i + 1);
            if (y > 0) q.Enqueue(i - w); if (y < h - 1) q.Enqueue(i + w);
        }

        // 2. largest connected non-background component (8-connected)
        int[] label = new int[w * h];
        int best = 0, bestSize = 0, cur = 0;
        Stack<int> st = new Stack<int>();
        for (int s = 0; s < w * h; s++) {
            if (bg[s] || label[s] != 0) continue;
            cur++; int size = 0; st.Push(s); label[s] = cur;
            while (st.Count > 0) {
                int i = st.Pop(); size++;
                int x = i % w, y = i / w;
                for (int dy = -1; dy <= 1; dy++) for (int dx = -1; dx <= 1; dx++) {
                    int nx = x + dx, ny = y + dy;
                    if (nx < 0 || ny < 0 || nx >= w || ny >= h) continue;
                    int n = ny * w + nx;
                    if (!bg[n] && label[n] == 0) { label[n] = cur; st.Push(n); }
                }
            }
            if (size > bestSize) { bestSize = size; best = cur; }
        }

        // 3. alpha: object = opaque; background touching the object = soft edge; rest = clear
        int[] outPx = new int[w * h];
        for (int i = 0; i < w * h; i++) {
            if (label[i] == best) {
                // outermost ring of the object: light pixels get partial alpha (no white fringe on dark)
                int ox = i % w, oy = i / w; bool edge = false;
                for (int dy = -1; dy <= 1 && !edge; dy++) for (int dx = -1; dx <= 1; dx++) {
                    int nx = ox + dx, ny = oy + dy;
                    if (nx < 0 || ny < 0 || nx >= w || ny >= h) continue;
                    if (bg[ny * w + nx]) { edge = true; break; }
                }
                int pe = px[i];
                double ae = edge ? Math.Min(1.0, (255.0 - minC(pe)) / 40.0) : 1.0;
                if (ae >= 0.999) { outPx[i] = pe | unchecked((int)0xFF000000); continue; }
                if (ae <= 0.02) { outPx[i] = 0; continue; }
                Func<int, int> une = c => (int)Math.Max(0, Math.Min(255, (c - (1 - ae) * 255) / ae));
                outPx[i] = ((int)(ae * 255) << 24) | (une((pe >> 16) & 255) << 16) | (une((pe >> 8) & 255) << 8) | une(pe & 255);
                continue;
            }
            int x = i % w, y = i / w; bool near = false;
            for (int dy = -1; dy <= 1 && !near; dy++) for (int dx = -1; dx <= 1; dx++) {
                int nx = x + dx, ny = y + dy;
                if (nx < 0 || ny < 0 || nx >= w || ny >= h) continue;
                if (label[ny * w + nx] == best) { near = true; break; }
            }
            if (!bg[i] || !near) { outPx[i] = 0; continue; }
            int p = px[i];
            double a = (255.0 - minC(p)) / (255.0 - white + 1);   // 0..1
            if (a <= 0.02) { outPx[i] = 0; continue; }
            if (a > 1) a = 1;
            Func<int, int> un = c => (int)Math.Max(0, Math.Min(255, (c - (1 - a) * 255) / a));
            int rr = un((p >> 16) & 255), gg = un((p >> 8) & 255), bb = un(p & 255);
            outPx[i] = ((int)(a * 255) << 24) | (rr << 16) | (gg << 8) | bb;
        }
        Marshal.Copy(outPx, 0, d.Scan0, outPx.Length);
        bmp.UnlockBits(d);
        return bmp;
    }

    // Bounding box of pixels with alpha > 0
    public static Rectangle OpaqueBounds(Bitmap bmp) {
        int w = bmp.Width, h = bmp.Height, x0 = w, y0 = h, x1 = -1, y1 = -1;
        BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        int[] px = new int[w * h]; Marshal.Copy(d.Scan0, px, 0, px.Length); bmp.UnlockBits(d);
        for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) {
            if (((px[y * w + x] >> 24) & 255) == 0) continue;
            if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
        }
        return x1 < 0 ? Rectangle.Empty : Rectangle.FromLTRB(x0, y0, x1 + 1, y1 + 1);
    }
}
}
'@
}

function Resize-Square([System.Drawing.Bitmap]$img, [System.Drawing.Rectangle]$box, [int]$size, [double]$margin) {
    $out = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($out)
    $g.InterpolationMode = 'HighQualityBicubic'; $g.SmoothingMode = 'HighQuality'
    $g.PixelOffsetMode = 'HighQuality'; $g.CompositingQuality = 'HighQuality'
    $inner = $size * (1 - 2 * $margin)
    $scale = $inner / [Math]::Max($box.Width, $box.Height)
    $w = $box.Width * $scale; $h = $box.Height * $scale
    $dest = New-Object System.Drawing.RectangleF((($size - $w) / 2), (($size - $h) / 2), $w, $h)
    $attr = New-Object System.Drawing.Imaging.ImageAttributes
    $attr.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)   # no dark edge bleed
    $g.DrawImage($img, [System.Drawing.Rectangle]::Round($dest), $box.X, $box.Y, $box.Width, $box.Height, 'Pixel', $attr)
    $g.Dispose()
    return $out
}

function Write-Ico([string]$path, [string[]]$pngFiles) {
    # ICO container with PNG-compressed images (supported since Windows Vista)
    $images = foreach ($f in $pngFiles) { , [IO.File]::ReadAllBytes($f) }
    $fs = [IO.File]::Create($path); $bw = New-Object IO.BinaryWriter($fs)
    $bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$images.Count)
    $offset = 6 + 16 * $images.Count
    for ($i = 0; $i -lt $images.Count; $i++) {
        $img = [System.Drawing.Image]::FromFile($pngFiles[$i]); $s = $img.Width; $img.Dispose()
        $bw.Write([byte]($(if ($s -ge 256) { 0 } else { $s }))); $bw.Write([byte]($(if ($s -ge 256) { 0 } else { $s })))
        $bw.Write([byte]0); $bw.Write([byte]0); $bw.Write([uint16]1); $bw.Write([uint16]32)
        $bw.Write([uint32]$images[$i].Length); $bw.Write([uint32]$offset)
        $offset += $images[$i].Length
    }
    foreach ($b in $images) { $bw.Write($b) }
    $bw.Close()
}

$sources = Get-ChildItem $srcDir -File | Where-Object Extension -in '.jpg', '.jpeg', '.png'
foreach ($s in $sources) {
    $name = $s.BaseName
    $src = [System.Drawing.Bitmap]::FromFile($s.FullName)
    try {
        $clean = [ZPCBSpec.IconTools]::RemoveBackground($src, $WhiteThreshold)
        $box = [ZPCBSpec.IconTools]::OpaqueBounds($clean)
        foreach ($size in $Sizes) {
            $file = if ($size -eq 256) { "$name.png" } else { "$($name)_$size.png" }
            $bmp = Resize-Square $clean $box $size $Margin
            $bmp.Save((Join-Path $outDir $file), [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
        }
        Write-Host ("{0,-10} object {1}x{2} at ({3},{4}) -> {5}" -f $name, $box.Width, $box.Height, $box.X, $box.Y, ($Sizes -join '/'))
        if ($name -eq 'app') {
            $icoSizes = 256, 64, 48, 32, 24, 16
            $tmp = foreach ($size in $icoSizes) {
                $p = Join-Path $env:TEMP "zpcb_ico_$size.png"
                $bmp = Resize-Square $clean $box $size ([Math]::Max(0.02, $Margin - 0.02))
                $bmp.Save($p, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose(); $p
            }
            Write-Ico (Join-Path $outDir 'app.ico') $tmp
            $tmp | Remove-Item
            Write-Host "app.ico    $($icoSizes -join '/')"
        }
        $clean.Dispose()
    }
    finally { $src.Dispose() }
}

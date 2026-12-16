#Requires -Version 5.1
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$out = Join-Path $PSScriptRoot "Vovremya.ico"
$green = [System.Drawing.Color]::FromArgb(255, 34, 176, 90)

function New-RoundRect([System.Drawing.Rectangle] $rect, [int] $radius) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = [Math]::Max(2, $radius * 2)
    $path.AddArc($rect.X, $rect.Y, $d, $d, 180, 90)
    $path.AddArc($rect.Right - $d, $rect.Y, $d, $d, 270, 90)
    $path.AddArc($rect.Right - $d, $rect.Bottom - $d, $d, $d, 0, 90)
    $path.AddArc($rect.X, $rect.Bottom - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function New-IconBitmap([int] $size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.Clear([System.Drawing.Color]::Transparent)
    $pad = [Math]::Max(1, [int]($size * 0.06))
    $side = $size - (2 * $pad) - 1
    $rect = New-Object System.Drawing.Rectangle $pad, $pad, $side, $side
    $path = New-RoundRect $rect ([int]($size * 0.22))
    $brush = New-Object System.Drawing.SolidBrush $green
    $g.FillPath($brush, $path)
    $brush.Dispose()
    $path.Dispose()

    $penW = [Math]::Max(1.6, $size / 14.0)
    $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::White), $penW
    $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $cx = $size / 2.0
    $cy = $size / 2.0
    $r = $size * 0.22
    $g.DrawEllipse($pen, [single]($cx - $r), [single]($cy - $r), [single]($r * 2), [single]($r * 2))
    $g.DrawLine($pen, [single]$cx, [single]$cy, [single]$cx, [single]($cy - $r * 0.72))
    $g.DrawLine($pen, [single]$cx, [single]$cy, [single]($cx + $r * 0.55), [single]($cy + $r * 0.28))
    $pen.Dispose()
    $g.Dispose()
    return $bmp
}

$sizes = @(16, 32, 48, 256)
$images = New-Object System.Collections.Generic.List[object]
foreach ($size in $sizes) {
    $bmp = New-IconBitmap $size
    try {
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $images.Add([pscustomobject]@{ W = $bmp.Width; H = $bmp.Height; Data = $ms.ToArray() })
        $ms.Dispose()
    }
    finally { $bmp.Dispose() }
}

$msOut = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter $msOut
$bw.Write([uint16]0)
$bw.Write([uint16]1)
$bw.Write([uint16]$images.Count)
$offset = 6 + (16 * $images.Count)
$dataChunks = New-Object System.Collections.Generic.List[byte[]]
foreach ($img in $images) {
    $wByte = if ($img.W -ge 256) { [byte]0 } else { [byte]$img.W }
    $hByte = if ($img.H -ge 256) { [byte]0 } else { [byte]$img.H }
    $bw.Write($wByte)
    $bw.Write($hByte)
    $bw.Write([byte]0)
    $bw.Write([byte]0)
    $bw.Write([uint16]1)
    $bw.Write([uint16]32)
    $bw.Write([uint32]$img.Data.Length)
    $bw.Write([uint32]$offset)
    $offset += $img.Data.Length
    $dataChunks.Add($img.Data)
}
foreach ($d in $dataChunks) { $bw.Write($d) }
$bw.Flush()
[System.IO.File]::WriteAllBytes($out, $msOut.ToArray())
$bw.Dispose()
$msOut.Dispose()
Write-Host "Wrote $out"

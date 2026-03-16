# Generates installer\icon.ico — a 32x32 + 16x16 red shield with @ symbol
Add-Type -AssemblyName System.Drawing

function Make-Bitmap($size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode   = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    # Dark-red filled circle
    $bg = [System.Drawing.Color]::FromArgb(255, 192, 40, 30)
    $g.FillEllipse((New-Object System.Drawing.SolidBrush $bg), 0, 0, $size-1, $size-1)

    # White @ symbol
    $fontSize = [int]($size * 0.55)
    $font     = New-Object System.Drawing.Font "Arial", $fontSize, ([System.Drawing.FontStyle]::Bold)
    $measure  = $g.MeasureString("@", $font)
    $x = ($size - $measure.Width)  / 2 - 1
    $y = ($size - $measure.Height) / 2 - 1
    $g.DrawString("@", $font, [System.Drawing.Brushes]::White, $x, $y)

    $g.Dispose()
    return $bmp
}

function ConvertTo-Ico($bitmaps, $outPath) {
    # Write ICO binary: header + directory + PNG-compressed images
    $images = foreach ($bmp in $bitmaps) {
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $ms.ToArray()
    }

    $stream = New-Object System.IO.MemoryStream
    $writer = New-Object System.IO.BinaryWriter $stream

    # ICO header
    $writer.Write([uint16]0)           # reserved
    $writer.Write([uint16]1)           # type: icon
    $writer.Write([uint16]$bitmaps.Count)

    # Image directory (16 bytes each)
    $offset = 6 + 16 * $bitmaps.Count
    for ($i = 0; $i -lt $bitmaps.Count; $i++) {
        $size = $bitmaps[$i].Width
        $writer.Write([byte]($size -band 0xFF))  # width  (0 = 256)
        $writer.Write([byte]($size -band 0xFF))  # height
        $writer.Write([byte]0)                   # color count
        $writer.Write([byte]0)                   # reserved
        $writer.Write([uint16]1)                 # planes
        $writer.Write([uint16]32)                # bits per pixel
        $writer.Write([uint32]$images[$i].Length)
        $writer.Write([uint32]$offset)
        $offset += $images[$i].Length
    }

    # Image data
    foreach ($img in $images) { $writer.Write($img) }
    $writer.Flush()

    [System.IO.File]::WriteAllBytes($outPath, $stream.ToArray())
    $writer.Dispose()
}

$outFile = Join-Path $PSScriptRoot "icon.ico"
$bmp32   = Make-Bitmap 32
$bmp16   = Make-Bitmap 16
ConvertTo-Ico @($bmp32, $bmp16) $outFile
Write-Host "Generated: $outFile"

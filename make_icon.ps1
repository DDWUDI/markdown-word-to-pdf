Add-Type -AssemblyName System.Drawing

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $path.AddArc($x, $y, $d, $d, 180, 90)
    $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Render-IconPng([int]$size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    $s = [float]$size / 256.0

    # Background rounded badge (deep indigo blue)
    $bgRect = New-RoundedRectPath (10*$s) (10*$s) (236*$s) (236*$s) (46*$s)
    $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        (New-Object System.Drawing.PointF 0, 0),
        (New-Object System.Drawing.PointF 0, $size),
        [System.Drawing.Color]::FromArgb(255, 37, 99, 235),
        [System.Drawing.Color]::FromArgb(255, 30, 58, 138)
    )
    $g.FillPath($bgBrush, $bgRect)

    # White document sheet
    $docPath = New-RoundedRectPath (58*$s) (36*$s) (140*$s) (176*$s) (16*$s)
    $docBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 255, 255, 255))
    $g.FillPath($docBrush, $docPath)

    # Subtle blue lines on document (representing Markdown text)
    $lineBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 203, 213, 225))
    $g.FillRectangle($lineBrush, (80*$s), (68*$s), (96*$s), (10*$s))
    $g.FillRectangle($lineBrush, (80*$s), (90*$s), (72*$s), (8*$s))

    # Crisp "M" glyph for Markdown on upper half of document
    $mFont = New-Object System.Drawing.Font("Segoe UI", [float](36*$s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $mBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 30, 58, 138))
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $g.DrawString("MD", $mFont, $mBrush, (New-Object System.Drawing.RectangleF (62*$s), (106*$s), (132*$s), (48*$s)), $sf)

    # Red "PDF" badge overlapping bottom right
    $pdfPath = New-RoundedRectPath (42*$s) (158*$s) (172*$s) (62*$s) (14*$s)
    $pdfBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 220, 38, 38))
    $g.FillPath($pdfBrush, $pdfPath)

    $pdfFont = New-Object System.Drawing.Font("Segoe UI", [float](38*$s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $whiteBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.DrawString("PDF", $pdfFont, $whiteBrush, (New-Object System.Drawing.RectangleF (42*$s), (159*$s), (172*$s), (62*$s)), $sf)

    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $bytes = $ms.ToArray()

    $ms.Dispose(); $g.Dispose(); $bmp.Dispose()
    $bgBrush.Dispose(); $docBrush.Dispose(); $lineBrush.Dispose(); $mBrush.Dispose(); $pdfBrush.Dispose(); $whiteBrush.Dispose()
    $mFont.Dispose(); $pdfFont.Dispose(); $bgRect.Dispose(); $docPath.Dispose(); $pdfPath.Dispose(); $sf.Dispose()
    return ,$bytes
}

$sizes = @(16, 32, 48, 64, 128, 256)
$images = @()
foreach ($sz in $sizes) {
    $images += ,(Render-IconPng $sz)
}

$outPath = "C:\Users\Admin\.gemini\antigravity\scratch\md2pdf_gui\app.ico"
$fs = [System.IO.File]::Create($outPath)
$bw = New-Object System.IO.BinaryWriter $fs

# ICO header: reserved(2), type=1(2), count(2)
$bw.Write([uint16]0)
$bw.Write([uint16]1)
$bw.Write([uint16]$sizes.Count)

$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $sz = $sizes[$i]
    $data = $images[$i]
    $wByte = if ($sz -ge 256) { [byte]0 } else { [byte]$sz }
    $bw.Write($wByte)            # width
    $bw.Write($wByte)            # height
    $bw.Write([byte]0)           # color count
    $bw.Write([byte]0)           # reserved
    $bw.Write([uint16]1)         # planes
    $bw.Write([uint16]32)        # bit count
    $bw.Write([uint32]$data.Length)
    $bw.Write([uint32]$offset)
    $offset += $data.Length
}
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $bw.Write($images[$i])
}
$bw.Close()
$fs.Close()

Write-Host "ICO created: $outPath ($((Get-Item $outPath).Length) bytes)"

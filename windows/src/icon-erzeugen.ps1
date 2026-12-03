# Erzeugt app.ico (blaues Kachel-Symbol mit Punktkennlinie) in mehreren Größen
Add-Type -AssemblyName System.Drawing
$ziel = Join-Path $PSScriptRoot 'app.ico'
$groessen = 256, 64, 48, 32, 24, 16
$pngs = foreach ($g in $groessen) {
    $bmp = New-Object Drawing.Bitmap $g, $g
    $gr = [Drawing.Graphics]::FromImage($bmp)
    $gr.SmoothingMode = 'AntiAlias'
    $s = $g / 256.0
    $pfad = New-Object Drawing.Drawing2D.GraphicsPath
    $r = 56 * $s; $w = $g - 1
    $pfad.AddArc(0, 0, $r, $r, 180, 90); $pfad.AddArc($w - $r, 0, $r, $r, 270, 90)
    $pfad.AddArc($w - $r, $w - $r, $r, $r, 0, 90); $pfad.AddArc(0, $w - $r, $r, $r, 90, 90); $pfad.CloseFigure()
    $gr.FillPath((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(47, 111, 235))), $pfad)
    $stift = New-Object Drawing.Pen ([Drawing.Color]::White), ([math]::Max(1.5, 14 * $s))
    $stift.StartCap = 'Round'; $stift.EndCap = 'Round'; $stift.LineJoin = 'Round'
    $gr.DrawLines($stift, [Drawing.PointF[]]@((New-Object Drawing.PointF (52 * $s), (40 * $s)), (New-Object Drawing.PointF (52 * $s), (206 * $s)), (New-Object Drawing.PointF (218 * $s), (206 * $s))))
    $weiss = New-Object Drawing.SolidBrush ([Drawing.Color]::White)
    $d = [math]::Max(2.5, 26 * $s)
    foreach ($p in @(@(82, 178), @(110, 174), @(138, 164), @(160, 140), @(176, 104), @(188, 64))) {
        $gr.FillEllipse($weiss, $p[0] * $s - $d / 2, $p[1] * $s - $d / 2, $d, $d)
    }
    $gr.Dispose()
    $ms = New-Object IO.MemoryStream
    $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    , $ms.ToArray()
}
$out = New-Object IO.MemoryStream
$bw = New-Object IO.BinaryWriter $out
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$groessen.Count)
$offset = 6 + 16 * $groessen.Count
for ($i = 0; $i -lt $groessen.Count; $i++) {
    $g = $groessen[$i]; $b = if ($g -ge 256) { 0 } else { $g }
    $bw.Write([byte]$b); $bw.Write([byte]$b); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$pngs[$i].Length); $bw.Write([uint32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $bw.Write($p) }
[IO.File]::WriteAllBytes($ziel, $out.ToArray())
"Icon geschrieben: $ziel"

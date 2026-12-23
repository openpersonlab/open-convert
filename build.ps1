param(
    [string]$Version = "v2.0",
    [string]$OutDir = "dist"
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (-not (Test-Path $Csc)) {
    throw "csc.exe를 찾을 수 없습니다: $Csc"
}

$TargetDir = Join-Path $Root $OutDir
if (-not (Test-Path $TargetDir)) {
    New-Item -ItemType Directory -Path $TargetDir | Out-Null
}

$ExeName = "OpenConvert-" + $Version + ".exe"
$OutExe = Join-Path $TargetDir $ExeName
$ShaFile = Join-Path $TargetDir "SHA256.txt"
$Manifest = Join-Path $Root "app.manifest"
$SymbolPng = Join-Path $Root "assets\openperson-symbol.png"
$IconPath = Join-Path $TargetDir "openconvert.ico"
$HeaderSymbolTemp = Join-Path $TargetDir "openperson-symbol-64.png"
$PdfiumCacheDir = Join-Path $Root "third_party\pdfium"
$PdfiumDll = Join-Path $PdfiumCacheDir "bin\pdfium.dll"
$PdfiumGzTemp = Join-Path $TargetDir "pdfium.dll.gz"
$PdfiumShaTemp = Join-Path $TargetDir "pdfium.sha256.txt"

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression

# 빌드 시점에만 공식 Apache-2.0/BSD pdfium.dll(x64) 준비 (런타임 네트워크 호출 0건)
if (-not (Test-Path $PdfiumDll)) {
    Write-Host "pdfium.dll(x64) 캐시가 없어 bblanchon/pdfium-binaries 공식 릴리스에서 내려받습니다..."
    New-Item -ItemType Directory -Path $PdfiumCacheDir -Force | Out-Null
    $tgzPath = Join-Path $PdfiumCacheDir "pdfium-win-x64.tgz"
    & curl.exe -fsSL -o $tgzPath "https://github.com/bblanchon/pdfium-binaries/releases/latest/download/pdfium-win-x64.tgz"
    if ($LASTEXITCODE -ne 0) {
        throw "pdfium-win-x64.tgz 다운로드 실패 (종료 코드: $LASTEXITCODE)"
    }
    & tar.exe -xzf $tgzPath -C $PdfiumCacheDir
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $PdfiumDll)) {
        throw "pdfium.dll 압축 해제 실패"
    }
}

$pdfiumHash = (Get-FileHash -Path $PdfiumDll -Algorithm SHA256).Hash.ToUpperInvariant()
[System.IO.File]::WriteAllText($PdfiumShaTemp, $pdfiumHash, [System.Text.Encoding]::ASCII)

$srcStream = [System.IO.File]::OpenRead($PdfiumDll)
$dstStream = [System.IO.File]::Create($PdfiumGzTemp)
$gzStream = New-Object System.IO.Compression.GZipStream($dstStream, [System.IO.Compression.CompressionLevel]::Optimal)
try {
    $srcStream.CopyTo($gzStream)
} finally {
    $gzStream.Dispose()
    $dstStream.Dispose()
    $srcStream.Dispose()
}

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    if ($d -lt 2) {
        $path.AddRectangle([System.Drawing.RectangleF]::new($x, $y, $w, $h))
        return $path
    }
    $path.AddArc($x, $y, $d, $d, 180, 90)
    $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

# 열린사람 심볼 + 우하단 PDF 변환 배지 멀티 아이콘 PNG 생성 (16~256px)
function New-CompositeIconPngBytes([int]$size, [string]$symbolPath) {
    $bmp = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    $symPad = [int][Math]::Floor($size * 0.02)
    $symSize = $size - ($symPad * 2)
    if (Test-Path $symbolPath) {
        $symImg = [System.Drawing.Image]::FromFile($symbolPath)
        $g.DrawImage($symImg, $symPad, $symPad, $symSize, $symSize)
        $symImg.Dispose()
    } else {
        $bgBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(0, 119, 182))
        $g.FillEllipse($bgBrush, $symPad, $symPad, $symSize, $symSize)
        $bgBrush.Dispose()
    }

    # 우하단 PDF/변환 배지 (크림슨 레드 둥근 사각 + 흰색 외곽선 + 문서·변환 글리프)
    $bSize = [int][Math]::Round($size * 0.44)
    $bx = $size - $bSize
    $by = $size - $bSize
    $halo = [float][Math]::Max(1.2, $size * 0.032)
    $radius = [float][Math]::Max(2.0, $bSize * 0.24)

    $whiteBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $badgeBg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(204, 41, 41))

    $outerPath = New-RoundedRectPath ([float]($bx - $halo)) ([float]($by - $halo)) ([float]($bSize + $halo)) ([float]($bSize + $halo)) ([float]($radius + $halo * 0.5))
    $innerPath = New-RoundedRectPath ([float]$bx) ([float]$by) ([float]($bSize - 1)) ([float]($bSize - 1)) $radius
    $g.FillPath($whiteBrush, $outerPath)
    $g.FillPath($badgeBg, $innerPath)
    $outerPath.Dispose()
    $innerPath.Dispose()

    if ($size -ge 48) {
        # 48px 이상: 선명한 PDF 문서 접힘선 + 볼드 "PDF" 텍스트
        $fontSize = [float][Math]::Max(7.0, $bSize * 0.34)
        $font = New-Object System.Drawing.Font("Segoe UI", $fontSize, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = [System.Drawing.StringAlignment]::Center
        $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
        $textRect = New-Object System.Drawing.RectangleF([float]$bx, [float]($by + $bSize * 0.04), [float]($bSize - 1), [float]($bSize - 1))
        $g.DrawString("PDF", $font, $whiteBrush, $textRect, $sf)
        $sf.Dispose()
        $font.Dispose()
    } else {
        # 16~32px: 작은 크기에서도 깨지지 않는 접힌 문서 + 변환 화살표 기호
        $stroke = [float][Math]::Max(1.1, $bSize * 0.11)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, $stroke)
        $pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
        $padX = [float]($bSize * 0.26)
        $padY = [float]($bSize * 0.20)
        $left = [float]($bx + $padX)
        $right = [float]($bx + $bSize - 1 - $padX)
        $top = [float]($by + $padY)
        $bottom = [float]($by + $bSize - 1 - $padY)
        $fold = [float]($bSize * 0.18)

        $pts = @(
            [System.Drawing.PointF]::new($left, $top),
            [System.Drawing.PointF]::new($right - $fold, $top),
            [System.Drawing.PointF]::new($right, $top + $fold),
            [System.Drawing.PointF]::new($right, $bottom),
            [System.Drawing.PointF]::new($left, $bottom)
        )
        $g.DrawPolygon($pen, $pts)
        $pen.Dispose()
    }

    $g.Dispose()
    $whiteBrush.Dispose()
    $badgeBg.Dispose()

    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $bytes = $ms.ToArray()
    $ms.Dispose()
    $bmp.Dispose()
    return ,$bytes
}

$IconSizes = @(16, 32, 48, 64, 128, 256)
$IconPngs = @()
foreach ($sz in $IconSizes) {
    $IconPngs += ,@( $sz, (New-CompositeIconPngBytes $sz $SymbolPng) )
}

$icoMs = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter($icoMs)
$bw.Write([UInt16]0)
$bw.Write([UInt16]1)
$bw.Write([UInt16]$IconPngs.Count)

$offset = [UInt32](6 + 16 * $IconPngs.Count)
foreach ($entry in $IconPngs) {
    $sz = [int]$entry[0]
    $bytes = [byte[]]$entry[1]
    $dimByte = if ($sz -ge 256) { [Byte]0 } else { [Byte]$sz }
    $bw.Write($dimByte)
    $bw.Write($dimByte)
    $bw.Write([Byte]0)
    $bw.Write([Byte]0)
    $bw.Write([UInt16]1)
    $bw.Write([UInt16]32)
    $bw.Write([UInt32]$bytes.Length)
    $bw.Write($offset)
    $offset = [UInt32]($offset + $bytes.Length)
}
foreach ($entry in $IconPngs) {
    $bw.Write([byte[]]$entry[1])
}
$bw.Flush()
[System.IO.File]::WriteAllBytes($IconPath, $icoMs.ToArray())
$bw.Dispose()
$icoMs.Dispose()

# 창 헤더용 64x64 경량 심볼 리소스 생성
if (Test-Path $SymbolPng) {
    $srcSym = [System.Drawing.Image]::FromFile($SymbolPng)
    $hdrBmp = New-Object System.Drawing.Bitmap(64, 64, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $hg = [System.Drawing.Graphics]::FromImage($hdrBmp)
    $hg.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $hg.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $hg.Clear([System.Drawing.Color]::Transparent)
    $hg.DrawImage($srcSym, 0, 0, 64, 64)
    $hg.Dispose()
    $srcSym.Dispose()
    $hdrBmp.Save($HeaderSymbolTemp, [System.Drawing.Imaging.ImageFormat]::Png)
    $hdrBmp.Dispose()
}

$Sources = Get-ChildItem -Path (Join-Path $Root "src") -Filter "*.cs" | Sort-Object Name | ForEach-Object { $_.FullName }
if ($Sources.Count -eq 0) {
    throw "src 폴더에 .cs 파일이 없습니다."
}

$ArgsList = @(
    "/nologo",
    "/target:winexe",
    "/platform:x64",
    "/optimize+",
    "/warn:4",
    "/warnaserror+",
    "/utf8output",
    "/win32manifest:$Manifest",
    "/win32icon:$IconPath",
    "/reference:System.dll",
    "/reference:System.Core.dll",
    "/reference:System.Drawing.dll",
    "/reference:System.Windows.Forms.dll",
    "/reference:System.IO.Compression.dll",
    "/reference:System.IO.Compression.FileSystem.dll",
    "/reference:System.Xml.dll",
    "/reference:Microsoft.CSharp.dll",
    "/resource:$PdfiumGzTemp,OpenConvert.pdfium.dll.gz",
    "/resource:$PdfiumShaTemp,OpenConvert.pdfium.sha256.txt",
    "/out:$OutExe"
)
if (Test-Path $HeaderSymbolTemp) {
    $ArgsList += "/resource:$HeaderSymbolTemp,OpenConvert.symbol.png"
}
$ArgsList += $Sources

& $Csc @ArgsList
$cscExit = $LASTEXITCODE

Remove-Item $IconPath -ErrorAction SilentlyContinue
Remove-Item $HeaderSymbolTemp -ErrorAction SilentlyContinue
Remove-Item $PdfiumGzTemp -ErrorAction SilentlyContinue
Remove-Item $PdfiumShaTemp -ErrorAction SilentlyContinue

if ($cscExit -ne 0) {
    throw "빌드 실패 (종료 코드: $cscExit)"
}

$hash = (Get-FileHash -Path $OutExe -Algorithm SHA256).Hash.ToUpperInvariant()
$shaContent = "{0}  {1}" -f $hash, $ExeName
[System.IO.File]::WriteAllText($ShaFile, $shaContent + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false)))

$fi = Get-Item $OutExe
Write-Host ("빌드 완료: {0} ({1:N1} KB)" -f $fi.FullName, ($fi.Length / 1KB))
Write-Host ("SHA-256 : {0}" -f $hash)

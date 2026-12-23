$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$BuildScript = Join-Path $Root "build.ps1"
$DistDir = Join-Path $Root "dist"
$ExePath = Join-Path $DistDir "OpenConvert-v1.0.exe"
$ShaPath = Join-Path $DistDir "SHA256.txt"

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) {
        throw "검증 실패: $Message"
    }
}

function Write-Section([string]$Title) {
    Write-Host ""
    Write-Host "============================================================"
    Write-Host $Title
    Write-Host "============================================================"
}

function Write-ZipTextEntry($Archive, [string]$EntryName, [string]$Content) {
    $entry = $Archive.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Content)
    $s = $entry.Open()
    $s.Write($bytes, 0, $bytes.Length)
    $s.Dispose()
}

function Write-ZipBinaryEntry($Archive, [string]$EntryName, [byte[]]$Bytes) {
    $entry = $Archive.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $s = $entry.Open()
    $s.Write($Bytes, 0, $Bytes.Length)
    $s.Dispose()
}

function New-SyntheticDocx([string]$Path, [int]$PageCount, [hashtable]$MediaEntries) {
    if (Test-Path $Path) {
        Remove-Item $Path -Force
    }

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
'@

    $rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
'@

    $docRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@

    $stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Malgun Gothic" w:eastAsia="Malgun Gothic" w:hAnsi="Malgun Gothic"/>
      <w:sz w:val="20"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
</w:styles>
'@

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>')

    for ($p = 1; $p -le $PageCount; $p++) {
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=`"Heading1`"/></w:pPr><w:r><w:t>Section $p - Monthly Technical Review Report</w:t></w:r></w:p>")
        [void]$sb.Append("<w:p><w:r><w:t>Sample synthetic document paragraph for page $p. This report verifies high-speed Word to lightweight PDF batch conversion with tables, text blocks, and page pagination.</w:t></w:r></w:p>")
        [void]$sb.Append("<w:p><w:r><w:t>Data validation summary for cycle $p : throughput stability, formatting fidelity, table border alignment, and compact PDF output size comparison across presets.</w:t></w:r></w:p>")

        # 5열 x 10행 표 생성 (대용량 문서 구조 태그 부하 재현)
        [void]$sb.Append('<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:left w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:right w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/></w:tblBorders></w:tblPr>')
        [void]$sb.Append('<w:tr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Category</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Target</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Measured</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc></w:tr>')
        for ($r = 1; $r -le 10; $r++) {
            $val1 = "ID-$p-$r"
            $val2 = "Metric Group $((($p + $r) % 5) + 1)"
            $val3 = "$(100 + $r * 5).0"
            $val4 = "$(98 + $r * 5).4"
            $val5 = "PASS"
            [void]$sb.Append("<w:tr><w:tc><w:p><w:r><w:t>$val1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$val2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$val3</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$val4</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$val5</w:t></w:r></w:p></w:tc></w:tr>")
        }
        [void]$sb.Append('</w:tbl>')

        if ($p -lt $PageCount) {
            [void]$sb.Append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        }
    }

    [void]$sb.Append('<w:sectPr/></w:body></w:document>')

    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        Write-ZipTextEntry $zip "[Content_Types].xml" $contentTypes
        Write-ZipTextEntry $zip "_rels/.rels" $rootRels
        Write-ZipTextEntry $zip "word/_rels/document.xml.rels" $docRels
        Write-ZipTextEntry $zip "word/styles.xml" $stylesXml
        Write-ZipTextEntry $zip "word/document.xml" $sb.ToString()

        if ($null -ne $MediaEntries) {
            foreach ($k in $MediaEntries.Keys) {
                Write-ZipBinaryEntry $zip $k $MediaEntries[$k]
            }
        }
    } finally {
        $zip.Dispose()
    }
}

function New-SyntheticLargeJpegBytes([int]$w, [int]$h) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $rng = New-Object System.Random(42)
    $g.Clear([System.Drawing.Color]::FromArgb(240, 245, 250))
    for ($i = 0; $i -lt 350; $i++) {
        $c = [System.Drawing.Color]::FromArgb($rng.Next(20, 235), $rng.Next(20, 235), $rng.Next(20, 235))
        $pen = New-Object System.Drawing.Pen($c, [float]($rng.Next(2, 14)))
        $g.DrawLine($pen, $rng.Next(0, $w), $rng.Next(0, $h), $rng.Next(0, $w), $rng.Next(0, $h))
        $pen.Dispose()
    }
    $g.Dispose()

    $ms = New-Object System.IO.MemoryStream
    $jpgCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.FormatID -eq [System.Drawing.Imaging.ImageFormat]::Jpeg.Guid } | Select-Object -First 1
    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]95)
    $bmp.Save($ms, $jpgCodec, $ep)
    $bytes = $ms.ToArray()
    $ep.Dispose()
    $ms.Dispose()
    $bmp.Dispose()
    return ,$bytes
}

function New-SyntheticTransparentPngBytes([int]$w, [int]$h) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::Transparent)
    $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(180, 0, 119, 182))
    $g.FillEllipse($brush, 40, 40, $w - 80, $h - 80)
    $brush.Dispose()
    $g.Dispose()

    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $bytes = $ms.ToArray()
    $ms.Dispose()
    $bmp.Dispose()
    return ,$bytes
}

function Test-PdfHeader([string]$PdfPath) {
    if (-not (Test-Path $PdfPath)) { return $false }
    $fi = Get-Item $PdfPath
    if ($fi.Length -lt 100) { return $false }
    $fs = [System.IO.File]::OpenRead($PdfPath)
    try {
        $buf = New-Object byte[] 5
        $read = $fs.Read($buf, 0, 5)
        if ($read -lt 5) { return $false }
        $header = [System.Text.Encoding]::ASCII.GetString($buf)
        return ($header -eq "%PDF-")
    } finally {
        $fs.Dispose()
    }
}

$TempWorkDir = Join-Path ([System.IO.Path]::GetTempPath()) ("OpenConvertSmoke_" + [Guid]::NewGuid().ToString("N"))

try {
    # ============================================================
    # 1. 빌드 및 산출물 / C# 5 경고 0 컴파일 검증
    # ============================================================
    Write-Section "1. 빌드 · C# 5 경고 0 · SHA256.txt 검증"
    & $BuildScript
    Assert-True (Test-Path $ExePath) "dist\OpenConvert-v1.0.exe가 생성되지 않았습니다."
    Assert-True (Test-Path $ShaPath) "dist\SHA256.txt가 생성되지 않았습니다."

    $exeInfo = Get-Item $ExePath
    $actualHash = (Get-FileHash -Path $ExePath -Algorithm SHA256).Hash.ToUpperInvariant()
    $shaLine = (Get-Content -Path $ShaPath -Raw).Trim()
    Assert-True ($shaLine.StartsWith($actualHash + "  OpenConvert-v1.0.exe")) "SHA256.txt 해시가 일치하지 않습니다."
    Write-Host ("[PASS] 산출물 크기: {0:N1} KB / SHA-256 일치" -f ($exeInfo.Length / 1KB))

    # 컴파일된 실제 바이너리 어셈블리 로드
    [void][System.Reflection.Assembly]::LoadFrom($ExePath)

    # ============================================================
    # 2. 필터 · 중복 제거 · 잠금파일 제외 · 파일명 충돌 회피 검증
    # ============================================================
    Write-Section "2. 필터 · 중복 · 잠금파일 방어 · 파일명 충돌 회피 검증"
    New-Item -ItemType Directory -Path $TempWorkDir | Out-Null
    $filterDir = Join-Path $TempWorkDir "filter_test"
    $subDir = Join-Path $filterDir "sub"
    New-Item -ItemType Directory -Path $subDir | Out-Null

    $f1 = Join-Path $filterDir "sample_a.docx"
    $f2 = Join-Path $filterDir "sample_b.rtf"
    $fLock = Join-Path $filterDir "~`$temp.docx"
    $fTxt = Join-Path $filterDir "ignore.txt"
    $fSub = Join-Path $subDir "sample_c.doc"
    Set-Content -Path $f1 -Value "dummy" -Encoding UTF8
    Set-Content -Path $f2 -Value "dummy" -Encoding UTF8
    Set-Content -Path $fLock -Value "dummy" -Encoding UTF8
    Set-Content -Path $fTxt -Value "dummy" -Encoding UTF8
    Set-Content -Path $fSub -Value "dummy" -Encoding UTF8

    $collected = [OpenConvert.FileFilterHelper]::CollectInputFiles([string[]]@($filterDir, $f1, $fLock, $fTxt), $true)
    Assert-True ($collected.Count -eq 3) ("예상 파일 수 3건, 실제 {0}건" -f $collected.Count)
    Assert-True (-not ($collected -contains $fLock)) "~`$temp.docx 잠금 파일이 제외되지 않았습니다."
    Assert-True (-not ($collected -contains $fTxt)) ".txt 파일이 제외되지 않았습니다."

    # 덮어쓰기 해제 시 _1.pdf / _2.pdf 충돌 회피 검증
    $existingPdf = Join-Path $filterDir "sample_a.pdf"
    $existingPdf1 = Join-Path $filterDir "sample_a_1.pdf"
    Set-Content -Path $existingPdf -Value "pdf0" -Encoding ASCII
    Set-Content -Path $existingPdf1 -Value "pdf1" -Encoding ASCII

    $optSafe = New-Object OpenConvert.ConversionOptions
    $optSafe.OverwriteExisting = $false
    $resolvedSafe = [OpenConvert.FileFilterHelper]::ResolveOutputPdfPath($f1, $optSafe)
    Assert-True ([System.IO.Path]::GetFileName($resolvedSafe) -eq "sample_a_2.pdf") ("충돌 회피 파일명 오류: $resolvedSafe")

    $optOverwrite = New-Object OpenConvert.ConversionOptions
    $optOverwrite.OverwriteExisting = $true
    $resolvedOverwrite = [OpenConvert.FileFilterHelper]::ResolveOutputPdfPath($f1, $optOverwrite)
    Assert-True ([System.IO.Path]::GetFileName($resolvedOverwrite) -eq "sample_a.pdf") ("덮어쓰기 파일명 오류: $resolvedOverwrite")
    Write-Host "[PASS] 잠금파일(~$*)·비지원(.txt)·중복 제거 및 _1/_2.pdf 충돌 회피 확인"

    # ============================================================
    # 3. 이미지 전처리 단위 검증 (텍스트 즉시 통과 + JPEG 축소 + 투명 PNG/EMF 무변조)
    # ============================================================
    Write-Section "3. DocxImageOptimizer 단위 검증"
    $textOnlyDocx = Join-Path $TempWorkDir "text_only.docx"
    New-SyntheticDocx $textOnlyDocx 2 $null
    $beforeTextHash = (Get-FileHash -Path $textOnlyDocx -Algorithm SHA256).Hash
    $swText = [System.Diagnostics.Stopwatch]::StartNew()
    $optCountText = 0
    $changedText = [OpenConvert.DocxImageOptimizer]::OptimizeIfNeeded($textOnlyDocx, [OpenConvert.ConversionPreset]::UltraLight, [ref]$optCountText)
    $swText.Stop()
    $afterTextHash = (Get-FileHash -Path $textOnlyDocx -Algorithm SHA256).Hash
    Assert-True (-not $changedText -and $optCountText -eq 0) "순수 텍스트 문서가 불필요하게 수정되었습니다."
    Assert-True ($beforeTextHash -eq $afterTextHash) "순수 텍스트 문서 해시가 변경되었습니다."
    Write-Host ("[PASS] 순수 텍스트 .docx 즉시 통과 ({0} ms, 원본 무변조)" -f $swText.ElapsedMilliseconds)

    $jpegBytes = New-SyntheticLargeJpegBytes 2600 1800
    $alphaPngBytes = New-SyntheticTransparentPngBytes 1800 1200
    $emfBytes = [System.Text.Encoding]::ASCII.GetBytes("SYNTHETIC_EMF_VECTOR_HEADER_DATA_1234567890" * 1000)

    $mediaDocx = Join-Path $TempWorkDir "media_mixed.docx"
    $mediaMap = @{
        "word/media/photo1.jpg" = $jpegBytes
        "word/media/logo_alpha.png" = $alphaPngBytes
        "word/media/diagram1.emf" = $emfBytes
    }
    New-SyntheticDocx $mediaDocx 1 $mediaMap

    $optCountMedia = 0
    $changedMedia = [OpenConvert.DocxImageOptimizer]::OptimizeIfNeeded($mediaDocx, [OpenConvert.ConversionPreset]::UltraLight, [ref]$optCountMedia)
    Assert-True ($changedMedia -and $optCountMedia -eq 1) ("대형 JPEG 1건만 축소되어야 합니다 (실제: $optCountMedia)")

    $checkZip = [System.IO.Compression.ZipFile]::OpenRead($mediaDocx)
    try {
        $eJpg = $checkZip.GetEntry("word/media/photo1.jpg")
        $ePng = $checkZip.GetEntry("word/media/logo_alpha.png")
        $eEmf = $checkZip.GetEntry("word/media/diagram1.emf")
        Assert-True ($null -ne $eJpg -and $null -ne $ePng -and $null -ne $eEmf) "ZIP 엔트리가 누락되었습니다."
        Assert-True ($eJpg.Length -lt $jpegBytes.Length) "대형 JPEG 용량이 감소하지 않았습니다."

        $msPng = New-Object System.IO.MemoryStream
        $sp = $ePng.Open(); $sp.CopyTo($msPng); $sp.Dispose()
        $outPngBytes = $msPng.ToArray(); $msPng.Dispose()
        Assert-True ([System.Linq.Enumerable]::SequenceEqual([byte[]]$alphaPngBytes, [byte[]]$outPngBytes)) "투명도 포함 PNG가 변조되었습니다."

        $msEmf = New-Object System.IO.MemoryStream
        $se = $eEmf.Open(); $se.CopyTo($msEmf); $se.Dispose()
        $outEmfBytes = $msEmf.ToArray(); $msEmf.Dispose()
        Assert-True ([System.Linq.Enumerable]::SequenceEqual([byte[]]$emfBytes, [byte[]]$outEmfBytes)) ".emf 벡터 파일이 변조되었습니다."

        $jpgReduction = (1.0 - ($eJpg.Length / [double]$jpegBytes.Length)) * 100.0
        Write-Host ("[PASS] 대형 JPEG 축소: {0:N1} KB -> {1:N1} KB (-{2:N1}%), 투명 PNG·EMF 무변조, ZIP 무결성 확인" -f ($jpegBytes.Length / 1KB), ($eJpg.Length / 1KB), $jpgReduction)
    } finally {
        $checkZip.Dispose()
    }

    # ============================================================
    # 4. 실제 Word COM E2E 검증 (가상 100페이지+ 텍스트·표 .docx + .rtf)
    # ============================================================
    Write-Section "4. 실제 Word COM E2E 검증 (110페이지 텍스트·표 .docx + .rtf)"
    $wordAvailable = [OpenConvert.WordPdfConverter]::IsWordInstalled()
    if (-not $wordAvailable) {
        Write-Host "[SKIP] 이 PC에 Microsoft Word가 설치되어 있지 않아 COM E2E 테스트를 건너뜁니다."
    } else {
        $winwordBefore = @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue).Count

        $e2eDir = Join-Path $TempWorkDir "e2e"
        New-Item -ItemType Directory -Path $e2eDir | Out-Null

        $bigDocx = Join-Path $e2eDir "monthly_report_110p.docx"
        New-SyntheticDocx $bigDocx 110 $null

        $sampleRtf = Join-Path $e2eDir "meeting_notes_sample.rtf"
        $rtfBody = "{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\fs24 OpenConvert RTF Verification Sample\par\par Section 1: Automated batch conversion test.\par Section 2: Lightweight PDF export validation.\par}"
        [System.IO.File]::WriteAllText($sampleRtf, $rtfBody, [System.Text.Encoding]::ASCII)

        $resultsByPreset = @{}
        $presets = @(
            [OpenConvert.ConversionPreset]::HighQuality,
            [OpenConvert.ConversionPreset]::Standard,
            [OpenConvert.ConversionPreset]::UltraLight
        )

        foreach ($preset in $presets) {
            $outSub = Join-Path $e2eDir ("out_" + $preset.ToString())
            New-Item -ItemType Directory -Path $outSub | Out-Null

            $opts = New-Object OpenConvert.ConversionOptions
            $opts.Preset = $preset
            $opts.IncludeBookmarks = $false
            $opts.OverwriteExisting = $true
            $opts.UseCustomOutputDir = $true
            $opts.CustomOutputDir = $outSub

            $queue = New-Object "System.Collections.Generic.List[OpenConvert.QueueItem]"
            $queue.Add((New-Object OpenConvert.QueueItem($bigDocx)))
            $queue.Add((New-Object OpenConvert.QueueItem($sampleRtf)))

            [OpenConvert.WordPdfConverter]::ConvertBatchSync($queue, $opts, $null, $null)

            foreach ($qi in $queue) {
                Assert-True ($qi.Status -eq [OpenConvert.QueueItemStatus]::Completed) ("변환 실패 ($preset / $($qi.FileName)): $($qi.Note)")
                Assert-True (Test-PdfHeader $qi.OutputPath) ("PDF 헤더(%PDF-) 검증 실패: $($qi.OutputPath)")
            }

            $resultsByPreset[$preset.ToString()] = @{
                DocxPdfSize = $queue[0].PdfSize
                DocxElapsedMs = $queue[0].ElapsedMs
                RtfPdfSize = $queue[1].PdfSize
                RtfElapsedMs = $queue[1].ElapsedMs
            }
        }

        $hqSize = [double]$resultsByPreset["HighQuality"].DocxPdfSize
        $stdSize = [double]$resultsByPreset["Standard"].DocxPdfSize
        $ulSize = [double]$resultsByPreset["UltraLight"].DocxPdfSize

        $stdDiff = (($stdSize - $hqSize) / $hqSize) * 100.0
        $ulDiff = (($ulSize - $hqSize) / $hqSize) * 100.0

        Write-Host ("  원본 110p .docx 크기 : {0:N1} KB" -f ((Get-Item $bigDocx).Length / 1KB))
        Write-Host ("  [고화질]   PDF: {0:N1} KB ({1:N2}초) | RTF PDF: {2:N1} KB" -f ($hqSize / 1KB), ($resultsByPreset["HighQuality"].DocxElapsedMs / 1000.0), ($resultsByPreset["HighQuality"].RtfPdfSize / 1KB))
        Write-Host ("  [표준]     PDF: {0:N1} KB ({1:N2}초, 고화질 대비 {2:N1}%) | RTF PDF: {3:N1} KB" -f ($stdSize / 1KB), ($resultsByPreset["Standard"].DocxElapsedMs / 1000.0), $stdDiff, ($resultsByPreset["Standard"].RtfPdfSize / 1KB))
        Write-Host ("  [초저용량] PDF: {0:N1} KB ({1:N2}초, 고화질 대비 {2:N1}%) | RTF PDF: {3:N1} KB" -f ($ulSize / 1KB), ($resultsByPreset["UltraLight"].DocxElapsedMs / 1000.0), $ulDiff, ($resultsByPreset["UltraLight"].RtfPdfSize / 1KB))

        Assert-True ($stdSize -lt $hqSize) "표준 프리셋 PDF 크기가 고화질보다 작아야 합니다."
        Assert-True ($ulSize -lt $hqSize) "초저용량 프리셋 PDF 크기가 고화질보다 작아야 합니다."

        # WINWORD 프로세스 종료 반영 최대 10초 대기 후 좀비 미잔류 검증
        $winwordAfter = -1
        for ($wait = 0; $wait -lt 40; $wait++) {
            $winwordAfter = @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue).Count
            if ($winwordAfter -eq $winwordBefore) { break }
            Start-Sleep -Milliseconds 250
        }
        Assert-True ($winwordAfter -eq $winwordBefore) ("WINWORD 프로세스 잔류 감지 (전: $winwordBefore, 후: $winwordAfter)")

        $leakedTempDirs = @(Get-ChildItem -Path ([System.IO.Path]::GetTempPath()) -Directory -Filter "OpenConvert_*" -ErrorAction SilentlyContinue)
        Assert-True ($leakedTempDirs.Count -eq 0) ("임시 폴더 잔류 감지: $($leakedTempDirs.Count)건")
        Write-Host ("[PASS] %PDF- 유효성 · 대용량 경량화 · WINWORD 미잔류(전 {0} / 후 {1}) · %TEMP%\OpenConvert_* 0건 확인" -f $winwordBefore, $winwordAfter)
    }

    # ============================================================
    # 5. 보안 · 오프라인 · 프라이버시 정적 스캔
    # ============================================================
    Write-Section "5. 보안 · 오프라인 · 프라이버시 정적 스캔"
    $scanFiles = @()
    $scanFiles += Get-ChildItem -Path (Join-Path $Root "src") -Filter "*.cs"
    $scanFiles += Get-Item (Join-Path $Root "build.ps1")
    $scanFiles += Get-Item (Join-Path $Root "README.md")

    $forbiddenPatterns = @(
        "HttpClient",
        "WebClient",
        "WebRequest",
        "TcpClient",
        "Process\.Kill",
        "\.Kill\(",
        "C:\\Users\\"
    )

    foreach ($sf in $scanFiles) {
        $text = Get-Content -Path $sf.FullName -Raw
        foreach ($pat in $forbiddenPatterns) {
            Assert-True (-not ($text -match $pat)) ("금지 패턴 '$pat' 발견: $($sf.Name)")
        }
    }
    Write-Host "[PASS] 네트워크 API 0건 · Process.Kill 0건 · 개인 경로 0건 확인"

    Write-Host ""
    Write-Host "ALL SMOKE CHECKS PASSED!" -ForegroundColor Green
} finally {
    if (Test-Path $TempWorkDir) {
        Remove-Item -Path $TempWorkDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

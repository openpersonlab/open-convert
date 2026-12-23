$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$BuildScript = Join-Path $Root "build.ps1"
$DistDir = Join-Path $Root "dist"
$ExePath = Join-Path $DistDir "OpenConvert-v2.0.exe"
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
    if (Test-Path $Path) { Remove-Item $Path -Force }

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
        [void]$sb.Append('<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:left w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:right w:val="single" w:sz="4" w:space="0" w:color="999999"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/></w:tblBorders></w:tblPr>')
        [void]$sb.Append('<w:tr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Category</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Target</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Measured</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc></w:tr>')
        for ($r = 1; $r -le 10; $r++) {
            [void]$sb.Append("<w:tr><w:tc><w:p><w:r><w:t>ID-$p-$r</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Group $((($p + $r) % 5) + 1)</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$(100 + $r * 5).0</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$(98 + $r * 5).4</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>PASS</w:t></w:r></w:p></w:tc></w:tr>")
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

function New-SyntheticXlsx([string]$Path) {
    if (Test-Path $Path) { Remove-Item $Path -Force }
    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        Write-ZipTextEntry $zip "[Content_Types].xml" @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'@
        Write-ZipTextEntry $zip "_rels/.rels" @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
        Write-ZipTextEntry $zip "xl/workbook.xml" @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Summary" sheetId="1" r:id="rId1"/></sheets>
</workbook>
'@
        Write-ZipTextEntry $zip "xl/_rels/workbook.xml.rels" @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
'@
        Write-ZipTextEntry $zip "xl/worksheets/sheet1.xml" @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Value</t></is></c><c r="C1" t="inlineStr"><is><t>Status</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Sample Metric A</t></is></c><c r="B2"><v>125.5</v></c><c r="C2" t="inlineStr"><is><t>PASS</t></is></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Sample Metric B</t></is></c><c r="B3"><v>240.0</v></c><c r="C3" t="inlineStr"><is><t>PASS</t></is></c></row>
  </sheetData>
</worksheet>
'@
    } finally {
        $zip.Dispose()
    }
}

function New-SyntheticPptx([string]$Path) {
    if (Test-Path $Path) { Remove-Item $Path -Force }
    $pptType = [Type]::GetTypeFromProgID("PowerPoint.Application")
    $app = [Activator]::CreateInstance($pptType)
    $comObjs = New-Object System.Collections.ArrayList
    try {
        $presentations = $app.GetType().InvokeMember("Presentations", [Reflection.BindingFlags]::GetProperty, $null, $app, $null)
        [void]$comObjs.Add($presentations)
        $pres = $presentations.GetType().InvokeMember("Add", [Reflection.BindingFlags]::InvokeMethod, $null, $presentations, @([int]0))
        [void]$comObjs.Add($pres)
        $slides = $pres.GetType().InvokeMember("Slides", [Reflection.BindingFlags]::GetProperty, $null, $pres, $null)
        [void]$comObjs.Add($slides)
        $slide = $slides.GetType().InvokeMember("Add", [Reflection.BindingFlags]::InvokeMethod, $null, $slides, @([int]1, [int]12))
        [void]$comObjs.Add($slide)
        $shapes = $slide.GetType().InvokeMember("Shapes", [Reflection.BindingFlags]::GetProperty, $null, $slide, $null)
        [void]$comObjs.Add($shapes)
        $tb = $shapes.GetType().InvokeMember("AddTextbox", [Reflection.BindingFlags]::InvokeMethod, $null, $shapes, @([int]1, [single]60, [single]80, [single]600, [single]100))
        [void]$comObjs.Add($tb)
        $tf = $tb.GetType().InvokeMember("TextFrame", [Reflection.BindingFlags]::GetProperty, $null, $tb, $null)
        [void]$comObjs.Add($tf)
        $tr = $tf.GetType().InvokeMember("TextRange", [Reflection.BindingFlags]::GetProperty, $null, $tf, $null)
        [void]$comObjs.Add($tr)
        $tr.GetType().InvokeMember("Text", [Reflection.BindingFlags]::SetProperty, $null, $tr, @("OpenConvert PowerPoint Verification Slide")) | Out-Null
        $pres.GetType().InvokeMember("SaveAs", [Reflection.BindingFlags]::InvokeMethod, $null, $pres, @($Path, [int]24, [int]-2)) | Out-Null
        $pres.GetType().InvokeMember("Close", [Reflection.BindingFlags]::InvokeMethod, $null, $pres, $null) | Out-Null
    } finally {
        for ($i = $comObjs.Count - 1; $i -ge 0; $i--) {
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObjs[$i]) } catch {}
        }
        try { $app.GetType().InvokeMember("Quit", [Reflection.BindingFlags]::InvokeMethod, $null, $app, $null) | Out-Null } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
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
    $ep.Dispose(); $ms.Dispose(); $bmp.Dispose()
    return ,$bytes
}

function New-SyntheticTransparentPngBytes([int]$w, [int]$h) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::Transparent)
    $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(180, 0, 119, 182))
    $g.FillEllipse($brush, 40, 40, $w - 80, $h - 80)
    $brush.Dispose(); $g.Dispose()

    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $bytes = $ms.ToArray()
    $ms.Dispose(); $bmp.Dispose()
    return ,$bytes
}

function Test-PdfHeader([string]$PdfPath) {
    if (-not (Test-Path $PdfPath)) { return $false }
    if ((Get-Item $PdfPath).Length -lt 100) { return $false }
    $fs = [System.IO.File]::OpenRead($PdfPath)
    try {
        $buf = New-Object byte[] 5
        if ($fs.Read($buf, 0, 5) -lt 5) { return $false }
        return ([System.Text.Encoding]::ASCII.GetString($buf) -eq "%PDF-")
    } finally {
        $fs.Dispose()
    }
}

function Wait-ProcessCountEqual([string]$ProcName, [int]$Expected) {
    $after = -1
    for ($wait = 0; $wait -lt 40; $wait++) {
        $after = @(Get-Process -Name $ProcName -ErrorAction SilentlyContinue).Count
        if ($after -eq $Expected) { return $after }
        Start-Sleep -Milliseconds 250
    }
    return $after
}

$TempWorkDir = Join-Path ([System.IO.Path]::GetTempPath()) ("OpenConvertSmoke_" + [Guid]::NewGuid().ToString("N"))

try {
    # ============================================================
    # 1. 빌드 · C# 5 경고 0 · SHA256.txt 검증
    # ============================================================
    Write-Section "1. 빌드 · C# 5 경고 0 · x64 PDFium 내장 · SHA256.txt 검증"
    & $BuildScript
    Assert-True (Test-Path $ExePath) "dist\OpenConvert-v2.0.exe가 생성되지 않았습니다."
    Assert-True (Test-Path $ShaPath) "dist\SHA256.txt가 생성되지 않았습니다."

    $exeInfo = Get-Item $ExePath
    $actualHash = (Get-FileHash -Path $ExePath -Algorithm SHA256).Hash.ToUpperInvariant()
    $shaLine = (Get-Content -Path $ShaPath -Raw).Trim()
    Assert-True ($shaLine.StartsWith($actualHash + "  OpenConvert-v2.0.exe")) "SHA256.txt 해시가 일치하지 않습니다."
    Write-Host ("[PASS] 산출물 크기: {0:N2} MB ({1:N1} KB) / SHA-256 일치" -f ($exeInfo.Length / 1MB), ($exeInfo.Length / 1KB))

    [void][System.Reflection.Assembly]::LoadFrom($ExePath)
    New-Item -ItemType Directory -Path $TempWorkDir | Out-Null

    # ============================================================
    # 2. 필터 · 중복 · 잠금파일 · 충돌 회피 · .out/.docx 목차 · 이미지 전처리 회귀
    # ============================================================
    Write-Section "2. 기존 회귀 검증 (필터 · .out 클릭 목차 · 이미지 전처리 · Word 잠금 · .docx TOC)"
    $filterDir = Join-Path $TempWorkDir "filter_test"
    $subDir = Join-Path $filterDir "sub"
    New-Item -ItemType Directory -Path $subDir | Out-Null

    $f1 = Join-Path $filterDir "sample_a.docx"
    $f2 = Join-Path $filterDir "sample_b.xlsx"
    $f3 = Join-Path $filterDir "sample_c.pptx"
    $fOut = Join-Path $filterDir "report_d.out"
    $fLock = Join-Path $filterDir "~`$temp.docx"
    $fUnsupported = Join-Path $filterDir "ignore.csv"
    $fSub = Join-Path $subDir "sample_e.doc"
    foreach ($p in @($f1,$f2,$f3,$fOut,$fLock,$fUnsupported,$fSub)) { Set-Content -Path $p -Value "dummy" -Encoding UTF8 }

    $collected = [OpenConvert.FileFilterHelper]::CollectInputFiles([string[]]@($filterDir, $f1, $fLock, $fUnsupported), $true)
    Assert-True ($collected.Count -eq 5) ("예상 파일 수 5건, 실제 {0}건" -f $collected.Count)
    Assert-True (-not ($collected -contains $fLock)) "~`$temp.docx 잠금 파일이 제외되지 않았습니다."
    Assert-True (-not ($collected -contains $fUnsupported)) ".csv 비지원 파일이 제외되지 않았습니다."

    $existingPdf = Join-Path $filterDir "sample_a.pdf"
    $existingPdf1 = Join-Path $filterDir "sample_a_1.pdf"
    Set-Content -Path $existingPdf -Value "pdf0" -Encoding ASCII
    Set-Content -Path $existingPdf1 -Value "pdf1" -Encoding ASCII
    $optSafe = New-Object OpenConvert.ConversionOptions
    $optSafe.OverwriteExisting = $false
    $resolvedSafe = [OpenConvert.FileFilterHelper]::ResolveOutputPdfPath($f1, $optSafe)
    Assert-True ([System.IO.Path]::GetFileName($resolvedSafe) -eq "sample_a_2.pdf") "충돌 회피 오류: $resolvedSafe"

    # .out 한글 보고서 클릭 목차 + 책갈피 검증
    $outSample = Join-Path $TempWorkDir "synthetic_report.out"
    $ff = [char]12; $tab = [char]9
    $outSb = New-Object System.Text.StringBuilder
    [void]$outSb.AppendLine($ff)
    [void]$outSb.AppendLine("Report Engine v2.0   Date: DEC 23, 2026")
    [void]$outSb.AppendLine("")
    [void]$outSb.AppendLine("Job Name: 한글_샘플_보고서_A동")
    [void]$outSb.AppendLine("")
    [void]$outSb.AppendLine("SECTION A REPORT: Nodal Results")
    [void]$outSb.AppendLine("CASE 1 (TEST) SAMPLE")
    [void]$outSb.AppendLine("")
    [void]$outSb.AppendLine("Node${tab}Val X${tab}Val Y${tab}Val Z")
    for ($r = 1; $r -le 50; $r++) { [void]$outSb.AppendLine("$($r*10)${tab}0.012${tab}-0.045${tab}0.003") }
    [void]$outSb.AppendLine($ff)
    [void]$outSb.AppendLine("Report Engine v2.0   Date: DEC 23, 2026")
    [void]$outSb.AppendLine("Job Name: 한글_샘플_보고서_A동")
    [void]$outSb.AppendLine("SECTION B REPORT: Summary Loads")
    [void]$outSb.AppendLine("Various Load Cases")
    [void]$outSb.AppendLine("")
    [void]$outSb.AppendLine("Node${tab}Load${tab}FX${tab}FY${tab}FZ")
    [void]$outSb.AppendLine("10${tab}1(TEST)${tab}-12${tab}0${tab}45")
    [IO.File]::WriteAllText($outSample, $outSb.ToString(), (New-Object Text.UTF8Encoding($false)))

    $outOpts = New-Object OpenConvert.ConversionOptions
    $outOpts.Preset = [OpenConvert.ConversionPreset]::UltraLight
    $outOpts.OverwriteExisting = $true
    $outQ = New-Object "System.Collections.Generic.List[OpenConvert.QueueItem]"
    $outQ.Add((New-Object OpenConvert.QueueItem($outSample)))
    [OpenConvert.WordPdfConverter]::ConvertBatchSync($outQ, $outOpts, $null, $null)
    Assert-True ($outQ[0].Status -eq [OpenConvert.QueueItemStatus]::Completed) "보고서 .out 변환 실패"
    $koreanPdfPath = $outQ[0].OutputPath
    $outPdfRaw = [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($koreanPdfPath))
    Assert-True ($outPdfRaw.Contains("/Subtype /Link") -and $outPdfRaw.Contains("/Type /Outlines")) ".out 클릭 목차/책갈피 누락"

    # DocxImageOptimizer + Word 열림 잠금 공유 읽기
    $textOnlyDocx = Join-Path $TempWorkDir "text_only.docx"
    New-SyntheticDocx $textOnlyDocx 2 $null
    $jpegBytes = New-SyntheticLargeJpegBytes 2400 1600
    $alphaPngBytes = New-SyntheticTransparentPngBytes 1600 1000
    $emfBytes = [System.Text.Encoding]::ASCII.GetBytes("SYNTHETIC_EMF_VECTOR_HEADER_DATA_1234567890" * 1000)
    $mediaDocx = Join-Path $TempWorkDir "media_mixed.docx"
    New-SyntheticDocx $mediaDocx 1 @{ "word/media/photo1.jpg" = $jpegBytes; "word/media/logo_alpha.png" = $alphaPngBytes; "word/media/diagram1.emf" = $emfBytes }
    $optCountMedia = 0
    $changedMedia = [OpenConvert.DocxImageOptimizer]::OptimizeIfNeeded($mediaDocx, [OpenConvert.ConversionPreset]::UltraLight, [ref]$optCountMedia)
    Assert-True ($changedMedia -and $optCountMedia -eq 1) "대형 JPEG 1건 축소 실패"

    $lockFs = [System.IO.File]::Open($textOnlyDocx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::Read)
    try {
        Assert-True ([OpenConvert.FastDocxPdfEngine]::IsEligibleCandidate($textOnlyDocx, $outOpts)) "Word 열림 잠금 공유 읽기 실패"
    } finally {
        $lockFs.Dispose()
    }
    Write-Host "[PASS] 필터 · .out 클릭 목차(/Link, /Outlines) · 이미지 전처리 · Word 열림 잠금 공유 읽기 통과"

    # ============================================================
    # 3. 110p 가상 .docx 3모드 + Excel(.xlsx) + PowerPoint(.pptx) E2E 및 좀비 0건
    # ============================================================
    Write-Section "3. Office COM E2E (110p .docx 3모드 · .rtf · .xlsx · .pptx) 및 좀비 프로세스 검증"
    $e2eDir = Join-Path $TempWorkDir "e2e"
    New-Item -ItemType Directory -Path $e2eDir | Out-Null
    $bigDocx = Join-Path $e2eDir "monthly_report_110p.docx"
    New-SyntheticDocx $bigDocx 110 $null

    $officeBatch = New-Object "System.Collections.Generic.List[OpenConvert.QueueItem]"
    if ([OpenConvert.WordPdfConverter]::IsExcelInstalled()) {
        $sampleXlsx = Join-Path $e2eDir "budget_sample.xlsx"
        New-SyntheticXlsx $sampleXlsx
        $officeBatch.Add((New-Object OpenConvert.QueueItem($sampleXlsx)))
    }
    if ([OpenConvert.WordPdfConverter]::IsPowerPointInstalled()) {
        $pptPreFixture = @(Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue).Count
        $samplePptx = Join-Path $e2eDir "briefing_sample.pptx"
        New-SyntheticPptx $samplePptx
        [void](Wait-ProcessCountEqual "POWERPNT" $pptPreFixture)
        $officeBatch.Add((New-Object OpenConvert.QueueItem($samplePptx)))
    }

    $winwordBefore = @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue).Count
    $excelBefore = @(Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue).Count
    $pptBefore = @(Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue).Count

    if ([OpenConvert.WordPdfConverter]::IsWordInstalled()) {
        $resultsByPreset = @{}
        foreach ($preset in @([OpenConvert.ConversionPreset]::HighQuality, [OpenConvert.ConversionPreset]::Standard, [OpenConvert.ConversionPreset]::UltraLight)) {
            $outSub = Join-Path $e2eDir ("out_" + $preset.ToString())
            New-Item -ItemType Directory -Path $outSub | Out-Null
            $opts = New-Object OpenConvert.ConversionOptions
            $opts.Preset = $preset; $opts.OverwriteExisting = $true; $opts.UseCustomOutputDir = $true; $opts.CustomOutputDir = $outSub
            $q = New-Object "System.Collections.Generic.List[OpenConvert.QueueItem]"
            $q.Add((New-Object OpenConvert.QueueItem($bigDocx)))
            [OpenConvert.WordPdfConverter]::ConvertBatchSync($q, $opts, $null, $null)
            Assert-True ($q[0].Status -eq [OpenConvert.QueueItemStatus]::Completed -and (Test-PdfHeader $q[0].OutputPath)) "Word 변환 실패 ($preset): $($q[0].Note)"
            $resultsByPreset[$preset.ToString()] = $q[0]
        }
        $hq = $resultsByPreset["HighQuality"]; $st = $resultsByPreset["Standard"]; $ul = $resultsByPreset["UltraLight"]
        Assert-True ($ul.Note -eq "초고속 엔진" -and $st.Note.StartsWith("Word 경량") -and $hq.Note.StartsWith("Word 고화질")) "3모드 라우팅 오류"
        Assert-True ($st.PdfSize -lt $hq.PdfSize -and $ul.PdfSize -lt $hq.PdfSize) "경량화 용량 절감 실패"
        Write-Host ("  [Word 110p] 고화질 {0:N1} KB | Word 경량 {1:N1} KB | 초고속 {2:N1} KB ({3:N2}초)" -f ($hq.PdfSize/1KB), ($st.PdfSize/1KB), ($ul.PdfSize/1KB), ($ul.ElapsedMs/1000.0))
    }

    if ($officeBatch.Count -gt 0) {
        $offOpts = New-Object OpenConvert.ConversionOptions
        $offOpts.Preset = [OpenConvert.ConversionPreset]::Standard
        $offOpts.OverwriteExisting = $true
        [OpenConvert.WordPdfConverter]::ConvertBatchSync($officeBatch, $offOpts, $null, $null)
        foreach ($oi in $officeBatch) {
            Assert-True ($oi.Status -eq [OpenConvert.QueueItemStatus]::Completed -and (Test-PdfHeader $oi.OutputPath)) ("Office 변환 실패 ($($oi.FileName)): $($oi.Note)")
            Write-Host ("  [{0}] {1} -> {2:N1} KB ({3:N2}초)" -f $oi.Note, $oi.FileName, ($oi.PdfSize/1KB), ($oi.ElapsedMs/1000.0))
        }
    }

    $winwordAfter = Wait-ProcessCountEqual "WINWORD" $winwordBefore
    $excelAfter = Wait-ProcessCountEqual "EXCEL" $excelBefore
    $pptAfter = Wait-ProcessCountEqual "POWERPNT" $pptBefore
    Assert-True ($winwordAfter -eq $winwordBefore) "WINWORD 잔류 감지 (전: $winwordBefore, 후: $winwordAfter)"
    Assert-True ($excelAfter -eq $excelBefore) "EXCEL 잔류 감지 (전: $excelBefore, 후: $excelAfter)"
    Assert-True ($pptAfter -eq $pptBefore) "POWERPNT 잔류 감지 (전: $pptBefore, 후: $pptAfter)"
    Write-Host ("[PASS] Word·Excel·PPT 변환 및 좀비 프로세스 0건 (W:{0}/{1}, E:{2}/{3}, P:{4}/{5})" -f $winwordBefore, $winwordAfter, $excelBefore, $excelAfter, $pptBefore, $pptAfter)

    # ============================================================
    # 4. 이미지(.jpg/.png) -> PDF (병합 / 개별)
    # ============================================================
    Write-Section "4. 이미지 -> PDF (병합 · 개별 · %PDF- · 페이지 수 검증)"
    $imgDir = Join-Path $TempWorkDir "img2pdf"
    New-Item -ItemType Directory -Path $imgDir | Out-Null
    $img1 = Join-Path $imgDir "photo_01.jpg"
    $img2 = Join-Path $imgDir "graphic_02.png"
    [IO.File]::WriteAllBytes($img1, $jpegBytes)
    [IO.File]::WriteAllBytes($img2, $alphaPngBytes)

    $imgOptMerge = New-Object OpenConvert.ImageToPdfOptions
    $imgOptMerge.OutputMode = [OpenConvert.ImageOutputMode]::MergeSinglePdf
    $imgOptMerge.PaperMode = [OpenConvert.ImagePaperMode]::FitA4
    $imgOptMerge.OverwriteExisting = $true
    $imgOptMerge.MergedBaseName = "merged_images"
    $imgResMerge = [OpenConvert.ImagePdfEngine]::ConvertImagesToPdf([string[]]@($img1, $img2), $imgOptMerge, $null, $null)
    Assert-True ($imgResMerge.Success -and $imgResMerge.OutputPaths.Count -eq 1 -and (Test-PdfHeader $imgResMerge.OutputPaths[0])) "이미지 병합 PDF 생성 실패"

    $mergedImgPages = 0; $pgErr = ""
    Assert-True ([OpenConvert.PdfiumEngine]::TryGetPageCount($imgResMerge.OutputPaths[0], [ref]$mergedImgPages, [ref]$pgErr)) "PDFium 페이지 수 확인 실패: $pgErr"
    Assert-True ($mergedImgPages -eq 2) "이미지 병합 PDF 페이지 수 오류 (기대 2, 실제 $mergedImgPages)"

    $imgOptSingle = New-Object OpenConvert.ImageToPdfOptions
    $imgOptSingle.OutputMode = [OpenConvert.ImageOutputMode]::PerImagePdf
    $imgOptSingle.PaperMode = [OpenConvert.ImagePaperMode]::OriginalSize
    $imgOptSingle.OverwriteExisting = $true
    $imgResSingle = [OpenConvert.ImagePdfEngine]::ConvertImagesToPdf([string[]]@($img1, $img2), $imgOptSingle, $null, $null)
    Assert-True ($imgResSingle.Success -and $imgResSingle.OutputPaths.Count -eq 2 -and (Test-PdfHeader $imgResSingle.OutputPaths[0]) -and (Test-PdfHeader $imgResSingle.OutputPaths[1])) "이미지 개별 PDF 생성 실패"
    Write-Host ("[PASS] 이미지 병합 PDF ({0:N1} KB, 2p) · 개별 PDF 2건 생성 및 PDFium 로드 확인" -f ($imgResMerge.TotalOutputBytes / 1KB))

    # ============================================================
    # 5. PDF 합치기 (2개 PDF 병합 -> 총 페이지 수 일치)
    # ============================================================
    Write-Section "5. PDF 합치기 (PDFium 무손실 병합 · 총 페이지 수 일치)"
    $pdfA = $imgResMerge.OutputPaths[0]    # 2 pages
    $pdfB = $koreanPdfPath                 # 3+ pages
    $pagesA = 0; $pagesB = 0; $eA = ""; $eB = ""
    Assert-True ([OpenConvert.PdfiumEngine]::TryGetPageCount($pdfA, [ref]$pagesA, [ref]$eA)) "pdfA 페이지 수 실패"
    Assert-True ([OpenConvert.PdfiumEngine]::TryGetPageCount($pdfB, [ref]$pagesB, [ref]$eB)) "pdfB 페이지 수 실패"

    $mergedPdfOut = Join-Path $TempWorkDir "combined_all.pdf"
    $mergeRes = [OpenConvert.PdfiumEngine]::MergePdfs([string[]]@($pdfA, $pdfB), $mergedPdfOut, $true, $null, $null)
    Assert-True ($mergeRes.Success -and (Test-PdfHeader $mergeRes.OutputPath)) "PDF 합치기 실패: $($mergeRes.ErrorMessage)"
    $mergedPages = 0; $eM = ""
    Assert-True ([OpenConvert.PdfiumEngine]::TryGetPageCount($mergeRes.OutputPath, [ref]$mergedPages, [ref]$eM)) "병합 PDF 페이지 수 실패"
    Assert-True ($mergedPages -eq ($pagesA + $pagesB)) ("병합 페이지 수 불일치 (기대 $($pagesA + $pagesB), 실제 $mergedPages)")
    Write-Host ("[PASS] PDF 합치기: {0}p + {1}p = {2}p ({3:N1} KB, {4} ms)" -f $pagesA, $pagesB, $mergedPages, ($mergeRes.OutputBytes / 1KB), $mergeRes.ElapsedMs)

    # ============================================================
    # 6. PDF 분할 (범위 추출 + 회전 / 페이지별 분할)
    # ============================================================
    Write-Section "6. PDF 분할 (범위 추출 · 회전 · 페이지별 개별 분할)"
    $splitDir = Join-Path $TempWorkDir "split_out"
    New-Item -ItemType Directory -Path $splitDir | Out-Null

    $spOptRange = New-Object OpenConvert.PdfSplitOptions
    $spOptRange.Mode = [OpenConvert.PdfSplitMode]::ExtractRange
    $spOptRange.PageRangeSpec = "1, 3-$mergedPages"
    $spOptRange.Rotation = [OpenConvert.PdfRotateOption]::Clockwise90
    $spOptRange.UseCustomOutputDir = $true; $spOptRange.CustomOutputDir = $splitDir; $spOptRange.OverwriteExisting = $true
    $spResRange = [OpenConvert.PdfiumEngine]::SplitPdf($mergeRes.OutputPath, $spOptRange, $null, $null)
    Assert-True ($spResRange.Success -and $spResRange.OutputPaths.Count -eq 1) "PDF 범위 추출 실패: $($spResRange.ErrorMessage)"
    $extractedPages = 0; $eEx = ""
    Assert-True ([OpenConvert.PdfiumEngine]::TryGetPageCount($spResRange.OutputPaths[0], [ref]$extractedPages, [ref]$eEx)) "추출 PDF 확인 실패"
    $expectedExtract = 1 + ($mergedPages - 3 + 1)
    Assert-True ($extractedPages -eq $expectedExtract) "추출 페이지 수 오류 (기대 $expectedExtract, 실제 $extractedPages)"

    $spOptPer = New-Object OpenConvert.PdfSplitOptions
    $spOptPer.Mode = [OpenConvert.PdfSplitMode]::PerPage
    $spOptPer.UseCustomOutputDir = $true; $spOptPer.CustomOutputDir = $splitDir; $spOptPer.OverwriteExisting = $true
    $spResPer = [OpenConvert.PdfiumEngine]::SplitPdf($mergeRes.OutputPath, $spOptPer, $null, $null)
    Assert-True ($spResPer.Success -and $spResPer.OutputPaths.Count -eq $mergedPages) "페이지별 분할 수 오류"
    Write-Host ("[PASS] 범위 추출({0}p, 90° 회전) 및 페이지별 분할({1}개 파일) 확인" -f $extractedPages, $spResPer.OutputPaths.Count)

    # ============================================================
    # 7. PDF 압축 (이미지 포함 PDF 절감 + 원본보다 커지지 않음 검증)
    # ============================================================
    Write-Section "7. PDF 압축 (이미지 PDF 용량 절감 · 소형 텍스트 PDF 원본 유지 검증)"
    $compDir = Join-Path $TempWorkDir "compress_out"
    New-Item -ItemType Directory -Path $compDir | Out-Null

    # 대형 이미지 포함 PDF 압축 -> 용량 대폭 절감 확인
    $compResImg = [OpenConvert.PdfiumEngine]::CompressPdf($pdfA, $compDir, [OpenConvert.PdfCompressLevel]::Strong110Dpi, $false, $null, $null)
    Assert-True ($compResImg.Success -and (-not $compResImg.KeptOriginal)) "이미지 PDF 압축 실패: $($compResImg.ErrorMessage)"
    Assert-True ($compResImg.OutputBytes -lt $compResImg.OriginalBytes) "이미지 PDF 압축 후 용량이 줄지 않았습니다."
    $compPct = (1.0 - ($compResImg.OutputBytes / [double]$compResImg.OriginalBytes)) * 100.0

    # 이미 초경량인 순수 텍스트 PDF 압축 -> 원본보다 커지지 않고 원본 유지 확인
    $compResTiny = [OpenConvert.PdfiumEngine]::CompressPdf($koreanPdfPath, $compDir, [OpenConvert.PdfCompressLevel]::Standard150Dpi, $false, $null, $null)
    Assert-True ($compResTiny.Success -and $compResTiny.OutputBytes -le $compResTiny.OriginalBytes) "소형 PDF 압축 결과가 원본보다 커졌습니다."
    Write-Host ("[PASS] 이미지 PDF 압축: {0:N1} KB -> {1:N1} KB (-{2:N1}%) | 초경량 텍스트 PDF 원본 유지(KeptOriginal={3}) 확인" -f ($compResImg.OriginalBytes/1KB), ($compResImg.OutputBytes/1KB), $compPct, $compResTiny.KeptOriginal)

    # ============================================================
    # 8. PDF -> JPG (한글 포함 PDF 렌더링 · 유효한 JPG · 흰 화면 아님 검증)
    # ============================================================
    Write-Section "8. PDF -> JPG (한글 포함 PDF 렌더링 · 비공백 픽셀 검증)"
    $p2iDir = Join-Path $TempWorkDir "pdf2jpg_out"
    New-Item -ItemType Directory -Path $p2iDir | Out-Null
    $p2iOpt = New-Object OpenConvert.PdfToImageOptions
    $p2iOpt.Dpi = 150
    $p2iOpt.Format = [OpenConvert.PdfImageFormatOption]::Jpg
    $p2iOpt.PageRangeSpec = "1-2"
    $p2iOpt.CreateSubfolderForMultiPage = $true
    $p2iOpt.UseCustomOutputDir = $true; $p2iOpt.CustomOutputDir = $p2iDir; $p2iOpt.OverwriteExisting = $true

    $p2iRes = [OpenConvert.PdfiumEngine]::RenderPdfToImages($koreanPdfPath, $p2iOpt, $null, $null)
    Assert-True ($p2iRes.Success -and $p2iRes.OutputPaths.Count -eq 2) "PDF -> JPG 변환 실패: $($p2iRes.ErrorMessage)"
    $firstJpg = $p2iRes.OutputPaths[0]
    $jpgHead = [IO.File]::ReadAllBytes($firstJpg)
    Assert-True ($jpgHead.Length -gt 2000 -and $jpgHead[0] -eq 0xFF -and $jpgHead[1] -eq 0xD8) "유효한 JPG 헤더가 아닙니다."

    $bmpCheck = New-Object System.Drawing.Bitmap($firstJpg)
    $nonWhite = 0
    try {
        for ($y = 0; $y -lt $bmpCheck.Height; $y += 6) {
            for ($x = 0; $x -lt $bmpCheck.Width; $x += 6) {
                $px = $bmpCheck.GetPixel($x, $y)
                if ($px.R -lt 245 -or $px.G -lt 245 -or $px.B -lt 245) {
                    $nonWhite++
                }
            }
        }
    } finally {
        $bmpCheck.Dispose()
    }
    Assert-True ($nonWhite -gt 100) ("렌더링된 JPG가 빈 흰 화면으로 보입니다 (비백색 픽셀: $nonWhite)")
    Write-Host ("[PASS] 한글 포함 PDF -> JPG 2장 생성 ({0:N1} KB, 하위폴더 포함, 비백색 샘플 픽셀 {1}개 확인)" -f ($p2iRes.OutputBytes/1KB), $nonWhite)

    # ============================================================
    # 9. 임시폴더 잔류 0건 · 보안 · 오프라인 · 프라이버시 정적 스캔
    # ============================================================
    Write-Section "9. 임시폴더 0건 · 보안 · 오프라인 · 프라이버시 정적 스캔"
    [OpenConvert.PdfiumEngine]::Shutdown()

    $leakedTempDirs = @(Get-ChildItem -Path ([System.IO.Path]::GetTempPath()) -Directory -Filter "OpenConvert_*" -ErrorAction SilentlyContinue)
    Assert-True ($leakedTempDirs.Count -eq 0) ("임시 폴더 잔류 감지: $($leakedTempDirs.Count)건")

    $runtimeFiles = Get-ChildItem -Path (Join-Path $Root "src") -Filter "*.cs"
    $runtimeForbidden = @("HttpClient", "WebClient", "WebRequest", "TcpClient", "Process\.Kill", "\.Kill\(", "C:\\Users\\")
    foreach ($sf in $runtimeFiles) {
        $text = Get-Content -Path $sf.FullName -Raw
        foreach ($pat in $runtimeForbidden) {
            Assert-True (-not ($text -match $pat)) ("런타임 소스 금지 패턴 '$pat' 발견: $($sf.Name)")
        }
    }

    $docFiles = @(
        (Get-Item (Join-Path $Root "build.ps1")),
        (Get-Item (Join-Path $Root "README.md")),
        (Get-Item (Join-Path $Root "THIRD_PARTY_NOTICES.txt"))
    )
    foreach ($df in $docFiles) {
        $text = Get-Content -Path $df.FullName -Raw
        Assert-True (-not ($text -match "Process\.Kill|C:\\Users\\")) ("금지 문자열 발견: $($df.Name)")
    }
    Assert-True (Test-Path (Join-Path $Root "THIRD_PARTY_NOTICES.txt")) "THIRD_PARTY_NOTICES.txt 누락"
    Write-Host "[PASS] %TEMP%\OpenConvert_* 0건 · 런타임 네트워크 API 0건 · Process.Kill 0건 · 개인 경로 0건 · THIRD_PARTY_NOTICES.txt 확인"

    Write-Host ""
    Write-Host "ALL v2.0 SMOKE CHECKS PASSED!" -ForegroundColor Green
} finally {
    if (Test-Path $TempWorkDir) {
        Remove-Item -Path $TempWorkDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

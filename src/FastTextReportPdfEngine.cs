using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace OpenConvert
{
    // FormFeed(\f) 섹션 및 탭(\t) 구분 구조화 텍스트 보고서(.out, .txt) -> 표 서식 · 클릭 목차 PDF 초고속 변환기
    public static class FastTextReportPdfEngine
    {
        private const float PageWidth = 612f;     // Letter 8.5in (Word 보고서 표준 규격)
        private const float PageHeight = 792f;    // Letter 11in
        private const float MarginLeft = 36f;
        private const float MarginRight = 30f;
        private const float MarginTop = 66f;
        private const float MarginBottom = 36f;
        private const float HeaderTopY = 768f;
        private const float ContentWidth = PageWidth - MarginLeft - MarginRight;
        private const int MaxTocEntriesPerPage = 34;

        public static bool IsSupportedReportText(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
            {
                return false;
            }
            string ext = Path.GetExtension(filePath);
            return string.Equals(ext, ".out", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".txt", StringComparison.OrdinalIgnoreCase);
        }

        public static bool TryConvert(string tempInputPath, string tempPdfPath, ConversionOptions options, Func<bool> isCancelRequested)
        {
            string rawText = ReadTextAutoEncoding(tempInputPath);
            if (rawText == null)
            {
                return false;
            }

            bool ultraLight = (options != null && options.Preset == ConversionPreset.UltraLight);
            bool useOptimal = (options == null || options.Preset != ConversionPreset.Standard);

            List<ReportSection> bodySections;
            ReportSection introListingSection;
            List<string> commonBannerLines;
            ParseSections(rawText, out bodySections, out introListingSection, out commonBannerLines);

            // 목차 생성 여부: 2개 이상 섹션이 있거나 원본에 TOC/Listing이 존재할 때 클릭 목차 자동 생성
            List<ReportSection> orderedSections = new List<ReportSection>();
            if (introListingSection != null)
            {
                orderedSections.Add(introListingSection);
            }
            orderedSections.AddRange(bodySections);

            if (orderedSections.Count == 0)
            {
                ReportSection empty = new ReportSection();
                empty.TocTitle = Path.GetFileNameWithoutExtension(tempInputPath);
                orderedSections.Add(empty);
            }

            bool generateToc = (orderedSections.Count >= 2);
            int tocPageCount = generateToc
                ? Math.Max(1, (orderedSections.Count + MaxTocEntriesPerPage - 1) / MaxTocEntriesPerPage)
                : 0;

            bool enableBookmarks = generateToc || (options != null && options.IncludeBookmarks);

            using (FastDocxPdfEngine.StreamingPdfWriter pdf = new FastDocxPdfEngine.StreamingPdfWriter(tempPdfPath, enableBookmarks, useOptimal))
            {
                ReportPageWriter writer = new ReportPageWriter(pdf, ultraLight);
                writer.SetNextPageNumber(tocPageCount + 1);

                List<TocItem> tocItems = new List<TocItem>(orderedSections.Count);

                // 1단계: 본문 섹션을 먼저 스트리밍 출력하여 각 섹션의 실제 시작 페이지 번호·객체 ID 확보
                for (int s = 0; s < orderedSections.Count; s++)
                {
                    if (isCancelRequested != null && isCancelRequested())
                    {
                        throw new OperationCanceledException("사용자 요청으로 중지됨");
                    }

                    ReportSection sec = orderedSections[s];
                    int startPageNo;
                    int startPageObjId;
                    RenderSection(writer, sec, out startPageNo, out startPageObjId, isCancelRequested);

                    TocItem ti = new TocItem();
                    ti.Title = string.IsNullOrEmpty(sec.TocTitle)
                        ? ("Section " + (s + 1).ToString(CultureInfo.InvariantCulture))
                        : sec.TocTitle;
                    ti.PageNumber = startPageNo;
                    ti.PageObjId = startPageObjId;
                    tocItems.Add(ti);

                    if (startPageObjId > 0)
                    {
                        pdf.RecordBookmarkToPageObj(ti.Title, startPageObjId, PageHeight);
                    }
                }

                // 2단계: 확보된 실제 페이지 객체 ID로 클릭 가능한 목차(TOC) 페이지를 1페이지 위치에 앞쪽 삽입
                if (generateToc && tocItems.Count > 0)
                {
                    WriteClickableTocPages(pdf, tocItems, commonBannerLines, tocPageCount);
                }
            }

            return true;
        }

        private static string ReadTextAutoEncoding(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length == 0)
            {
                return string.Empty;
            }

            // UTF-8 BOM 확인
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            }

            // 엄격한 UTF-8 시도 후 실패 시 로컬 코드페이지(한국어 Windows CP949 등)로 안전 디코딩
            try
            {
                UTF8Encoding strictUtf8 = new UTF8Encoding(false, true);
                return strictUtf8.GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                return Encoding.Default.GetString(bytes);
            }
        }

        private static void ParseSections(
            string rawText,
            out List<ReportSection> bodySections,
            out ReportSection introListingSection,
            out List<string> commonBannerLines)
        {
            bodySections = new List<ReportSection>();
            introListingSection = null;
            commonBannerLines = new List<string>();

            string[] rawChunks = rawText.Split('\f');

            for (int c = 0; c < rawChunks.Length; c++)
            {
                string chunk = rawChunks[c];
                if (string.IsNullOrEmpty(chunk))
                {
                    continue;
                }

                string[] rawLines = chunk.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');

                // 앞뒤 공백 줄 제거
                int firstNonEmpty = 0;
                while (firstNonEmpty < rawLines.Length && string.IsNullOrEmpty(rawLines[firstNonEmpty].Trim()))
                {
                    firstNonEmpty++;
                }
                int lastNonEmpty = rawLines.Length - 1;
                while (lastNonEmpty >= firstNonEmpty && string.IsNullOrEmpty(rawLines[lastNonEmpty].Trim()))
                {
                    lastNonEmpty--;
                }
                if (firstNonEmpty > lastNonEmpty)
                {
                    continue;
                }

                // 기존 텍스트 TOC 섹션 감지 (목차는 실제 PDF 페이지 번호로 1페이지에 재구성)
                int tocMarkerLine = -1;
                for (int i = firstNonEmpty; i <= lastNonEmpty; i++)
                {
                    string trimmed = rawLines[i].Trim();
                    if (trimmed.StartsWith("TABLE OF CONTENTS", StringComparison.OrdinalIgnoreCase))
                    {
                        tocMarkerLine = i;
                        break;
                    }
                }

                if (tocMarkerLine >= 0)
                {
                    // TOC 앞부분에 요약 목록(예: LISTING OF STATIC LOAD CASES)이 있으면 별도 서두 섹션으로 추출
                    List<string> preTocLines = new List<string>();
                    for (int i = firstNonEmpty; i < tocMarkerLine; i++)
                    {
                        string t = rawLines[i].Trim();
                        if (!string.IsNullOrEmpty(t) && !t.StartsWith("Licensed To:", StringComparison.OrdinalIgnoreCase))
                        {
                            preTocLines.Add(t);
                        }
                    }

                    if (preTocLines.Count > 0)
                    {
                        introListingSection = new ReportSection();
                        introListingSection.IsIntroListing = true;
                        introListingSection.TocTitle = preTocLines[0];
                        introListingSection.BodyLines = preTocLines;
                    }
                    continue;
                }

                ReportSection sec = BuildBodySection(rawLines, firstNonEmpty, lastNonEmpty);
                if (sec != null)
                {
                    if (commonBannerLines.Count == 0 && sec.HeaderLines.Count > 0)
                    {
                        int bannerCount = Math.Min(3, sec.HeaderLines.Count);
                        for (int b = 0; b < bannerCount; b++)
                        {
                            commonBannerLines.Add(sec.HeaderLines[b]);
                        }
                    }
                    bodySections.Add(sec);
                }
            }

            if (introListingSection != null && commonBannerLines.Count > 0)
            {
                introListingSection.HeaderLines.AddRange(commonBannerLines);
            }
        }

        private static ReportSection BuildBodySection(string[] rawLines, int start, int end)
        {
            ReportSection sec = new ReportSection();

            // 상단 머리글 추출: 연속 빈 줄 3개 이상이나 탭 표 시작 전까지의 상단 메타 줄(최대 5줄)
            int cursor = start;
            int blankStreak = 0;
            while (cursor <= end && sec.HeaderLines.Count < 5)
            {
                string line = rawLines[cursor];
                string trimmed = line.Trim();

                if (string.IsNullOrEmpty(trimmed))
                {
                    blankStreak++;
                    if (blankStreak >= 3 && sec.HeaderLines.Count > 0)
                    {
                        cursor++;
                        break;
                    }
                    cursor++;
                    continue;
                }

                // 본문 표나 키 정의가 바로 시작되면 머리글 수집 종료
                if (line.IndexOf('\t') >= 0
                    || trimmed.StartsWith("LOAD CASE DEFINITION", StringComparison.OrdinalIgnoreCase)
                    || trimmed.StartsWith("CODE STRESS CHECK", StringComparison.OrdinalIgnoreCase))
                {
                    break;
                }

                blankStreak = 0;
                sec.HeaderLines.Add(trimmed);
                cursor++;
            }

            // 머리글 이후 불필요한 공백 줄 건너뜀
            while (cursor <= end && string.IsNullOrEmpty(rawLines[cursor].Trim()))
            {
                cursor++;
            }

            for (int i = cursor; i <= end; i++)
            {
                sec.BodyLines.Add(rawLines[i]);
            }

            // 목차용 간결한 제목 구성 (보통 4번째 줄=보고서명, 5번째 줄=케이스명)
            if (sec.HeaderLines.Count >= 5)
            {
                sec.TocTitle = CompactReportTitle(sec.HeaderLines[3], sec.HeaderLines[4]);
            }
            else if (sec.HeaderLines.Count >= 4)
            {
                sec.TocTitle = sec.HeaderLines[3];
            }
            else if (sec.HeaderLines.Count > 0)
            {
                sec.TocTitle = sec.HeaderLines[sec.HeaderLines.Count - 1];
            }

            return sec;
        }

        private static string CompactReportTitle(string reportLine, string caseLine)
        {
            string main = reportLine;
            int colon = main.IndexOf(':');
            if (colon > 0)
            {
                main = main.Substring(0, colon).Trim();
            }
            if (string.IsNullOrEmpty(caseLine)
                || string.Equals(caseLine, "Various Load Cases", StringComparison.OrdinalIgnoreCase))
            {
                return main;
            }
            return main + " - " + caseLine;
        }

        private static void RenderSection(
            ReportPageWriter writer,
            ReportSection sec,
            out int startPageNo,
            out int startPageObjId,
            Func<bool> isCancelRequested)
        {
            writer.BeginSection(sec.HeaderLines);
            startPageNo = writer.CurrentPageNumber;
            startPageObjId = 0;

            List<string> lines = sec.BodyLines;
            int i = 0;

            if (sec.IsIntroListing && lines.Count > 0)
            {
                writer.RenderHeadingLine(lines[0]);
                writer.AdvanceY(4f);
                for (int k = 1; k < lines.Count; k++)
                {
                    writer.RenderMonoLine(lines[k], false);
                }
                startPageObjId = writer.FinishSection();
                return;
            }

            while (i < lines.Count)
            {
                if (isCancelRequested != null && isCancelRequested())
                {
                    throw new OperationCanceledException("사용자 요청으로 중지됨");
                }

                string line = lines[i];
                string trimmed = line.Trim();

                if (string.IsNullOrEmpty(trimmed))
                {
                    // 연속 빈 줄은 최대 1줄 간격으로 압축
                    int blanks = 0;
                    while (i < lines.Count && string.IsNullOrEmpty(lines[i].Trim()))
                    {
                        blanks++;
                        i++;
                    }
                    if (blanks >= 3)
                    {
                        writer.AdvanceY(6f);
                    }
                    continue;
                }

                // 탭(\t)으로 구분된 표 블록 감지
                if (line.IndexOf('\t') >= 0)
                {
                    i = RenderTabTableBlock(writer, lines, i, isCancelRequested);
                    continue;
                }

                bool boldLine = trimmed.StartsWith("LOAD CASE DEFINITION", StringComparison.OrdinalIgnoreCase)
                    || trimmed.StartsWith("CODE STRESS CHECK", StringComparison.OrdinalIgnoreCase)
                    || trimmed.StartsWith("Highest Stresses", StringComparison.OrdinalIgnoreCase);

                writer.RenderMonoLine(line.TrimEnd(), boldLine);
                i++;
            }

            startPageObjId = writer.FinishSection();
        }

        private static int RenderTabTableBlock(ReportPageWriter writer, List<string> lines, int startIndex, Func<bool> isCancelRequested)
        {
            string[] headerCells = SplitTabCells(lines[startIndex]);
            int colCount = headerCells.Length;
            int idx = startIndex + 1;

            // 2줄 표 헤더(예: "Load" + 다음 줄 "Case") 자동 병합
            int peek = SkipSingleBlank(lines, idx);
            if (peek < lines.Count && lines[peek].IndexOf('\t') >= 0)
            {
                string[] nextCells = SplitTabCells(lines[peek]);
                if (nextCells.Length == colCount && IsHeaderContinuationRow(nextCells))
                {
                    for (int c = 0; c < colCount; c++)
                    {
                        if (!string.IsNullOrEmpty(nextCells[c]))
                        {
                            headerCells[c] = string.IsNullOrEmpty(headerCells[c])
                                ? nextCells[c]
                                : (headerCells[c] + " " + nextCells[c]);
                        }
                    }
                    idx = peek + 1;
                }
            }

            float[] colWidths = ComputeTableColumnWidths(headerCells, ContentWidth);
            writer.BeginTable(headerCells, colWidths);

            int rowCounter = 0;
            while (idx < lines.Count)
            {
                if ((rowCounter & 255) == 0 && isCancelRequested != null && isCancelRequested())
                {
                    throw new OperationCanceledException("사용자 요청으로 중지됨");
                }

                string raw = lines[idx];
                if (string.IsNullOrEmpty(raw.Trim()))
                {
                    // 표 내부의 빈 줄 건너뛰되 다음 비어있지 않은 줄이 탭 행이 아니면 표 종료
                    int nextNonEmpty = idx;
                    while (nextNonEmpty < lines.Count && string.IsNullOrEmpty(lines[nextNonEmpty].Trim()))
                    {
                        nextNonEmpty++;
                    }
                    if (nextNonEmpty >= lines.Count || lines[nextNonEmpty].IndexOf('\t') < 0)
                    {
                        idx = nextNonEmpty;
                        break;
                    }
                    idx = nextNonEmpty;
                    continue;
                }

                if (raw.IndexOf('\t') < 0)
                {
                    break;
                }

                string[] cells = SplitTabCells(raw);

                // 구속 조건 등 배너 행 감지 (예: col0="10", col1="", col2="TYPE=Rigid X; Rigid Z;", col3..="")
                string bannerLabel;
                string bannerDetail;
                if (TryDetectBannerRow(cells, colCount, out bannerLabel, out bannerDetail))
                {
                    writer.RenderTableBannerRow(bannerLabel, bannerDetail, colWidths);
                }
                else
                {
                    writer.RenderTableDataRow(cells, colWidths, rowCounter);
                }

                rowCounter++;
                idx++;
            }

            writer.EndTable();
            return idx;
        }

        private static int SkipSingleBlank(List<string> lines, int idx)
        {
            int blanks = 0;
            while (idx < lines.Count && string.IsNullOrEmpty(lines[idx].Trim()) && blanks < 3)
            {
                blanks++;
                idx++;
            }
            return idx;
        }

        private static string[] SplitTabCells(string line)
        {
            string[] parts = line.Split('\t');
            for (int i = 0; i < parts.Length; i++)
            {
                parts[i] = parts[i].Trim();
            }
            return parts;
        }

        private static bool IsHeaderContinuationRow(string[] cells)
        {
            bool hasAlpha = false;
            bool hasEmpty = false;
            for (int i = 0; i < cells.Length; i++)
            {
                string s = cells[i];
                if (string.IsNullOrEmpty(s))
                {
                    hasEmpty = true;
                    continue;
                }
                // 숫자로 시작하면 데이터 행이므로 헤더 연속 줄이 아님
                if (LooksNumeric(s) || s.IndexOf('=') >= 0)
                {
                    return false;
                }
                hasAlpha = true;
            }
            return hasAlpha && hasEmpty;
        }

        private static bool TryDetectBannerRow(string[] cells, int expectedCols, out string leftCol, out string detail)
        {
            leftCol = string.Empty;
            detail = string.Empty;
            if (cells.Length < 3 || expectedCols < 4)
            {
                return false;
            }

            // 첫 열에 번호/라벨이 있고, 2~3번째 열에 설명 텍스트가 있으며, 이후 열이 모두 비어 있는 경우
            int detailIdx = -1;
            for (int i = 1; i < cells.Length; i++)
            {
                if (!string.IsNullOrEmpty(cells[i]))
                {
                    if (detailIdx >= 0)
                    {
                        return false;
                    }
                    detailIdx = i;
                }
            }

            if (detailIdx < 0)
            {
                return false;
            }

            string candidate = cells[detailIdx];
            if (candidate.Length >= 8 && !LooksNumeric(candidate))
            {
                leftCol = cells[0];
                detail = candidate;
                return true;
            }

            return false;
        }

        private static float[] ComputeTableColumnWidths(string[] headerCells, float totalWidth)
        {
            int n = Math.Max(1, headerCells.Length);
            float[] weights = new float[n];
            float sum = 0f;

            for (int i = 0; i < n; i++)
            {
                string h = headerCells[i];
                float w = 1.0f;
                if (i == 0 && (string.Equals(h, "Node", StringComparison.OrdinalIgnoreCase) || h.Length <= 5))
                {
                    w = 0.72f;
                }
                else if (i == 1 && h.IndexOf("Case", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    w = 0.95f;
                }
                weights[i] = w;
                sum += w;
            }

            float[] widths = new float[n];
            for (int i = 0; i < n; i++)
            {
                widths[i] = totalWidth * (weights[i] / sum);
            }
            return widths;
        }

        private static bool LooksNumeric(string s)
        {
            if (string.IsNullOrEmpty(s))
            {
                return false;
            }
            char c = s[0];
            if ((c >= '0' && c <= '9') || c == '-' || c == '+' || c == '.')
            {
                for (int i = 1; i < s.Length; i++)
                {
                    char k = s[i];
                    if ((k >= '0' && k <= '9') || k == '.' || k == '-' || k == '+' || k == 'E' || k == 'e' || k == '%')
                    {
                        continue;
                    }
                    return false;
                }
                return true;
            }
            return false;
        }

        private static void WriteClickableTocPages(
            FastDocxPdfEngine.StreamingPdfWriter pdf,
            List<TocItem> tocItems,
            List<string> bannerLines,
            int tocPageCount)
        {
            int insertedIndex = 0;

            for (int p = 0; p < tocPageCount; p++)
            {
                int startIdx = p * MaxTocEntriesPerPage;
                int endIdx = Math.Min(tocItems.Count, startIdx + MaxTocEntriesPerPage);

                StringBuilder gridBuf = new StringBuilder(1024);
                StringBuilder textBuf = new StringBuilder(4096);
                List<FastDocxPdfEngine.PdfLinkAnnot> links = new List<FastDocxPdfEngine.PdfLinkAnnot>();

                textBuf.Append("BT\n");
                float curX = 0f;
                float curY = 0f;
                string curFont = null;
                float curSize = 0f;
                string curColor = null;

                // 상단 공통 머리글 + 목차 페이지 번호
                float hy = HeaderTopY;
                if (bannerLines != null && bannerLines.Count > 0)
                {
                    for (int b = 0; b < bannerLines.Count; b++)
                    {
                        EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                            bannerLines[b], MarginLeft, hy, 8f, false, false, "0.25 g");
                        hy -= 10.2f;
                    }
                }
                string pStr = (p + 1).ToString(CultureInfo.InvariantCulture);
                EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                    pStr, PageWidth - MarginRight - MeasureAsciiWidth(pStr, 8f, false), HeaderTopY, 8f, false, false, "0.25 g");

                float ruleY = Math.Min(hy + 2f, PageHeight - MarginTop + 8f);
                gridBuf.Append("0.78 G 0.5 w ");
                AppendNum(gridBuf, MarginLeft); gridBuf.Append(' '); AppendNum(gridBuf, ruleY); gridBuf.Append(" m ");
                AppendNum(gridBuf, PageWidth - MarginRight); gridBuf.Append(' '); AppendNum(gridBuf, ruleY); gridBuf.Append(" l S\n");

                float y = ruleY - 30f;
                if (p == 0)
                {
                    string heading = "Table of Contents";
                    float hw = MeasureAsciiWidth(heading, 18f, false);
                    EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                        heading, MarginLeft + (ContentWidth - hw) * 0.5f, y, 18f, true, false, "0.04 0.12 0.22 rg");
                    y -= 20f;

                    string hint = "Click any item to jump directly to the target page.";
                    float hintW = MeasureAsciiWidth(hint, 8f, false);
                    EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                        hint, MarginLeft + (ContentWidth - hintW) * 0.5f, y, 8f, false, false, "0.45 g");
                    y -= 24f;
                }

                float rowH = 17.5f;
                for (int idx = startIdx; idx < endIdx; idx++)
                {
                    TocItem item = tocItems[idx];
                    string numLabel = (idx + 1).ToString(CultureInfo.InvariantCulture) + ". " + item.Title;
                    if (numLabel.Length > 86)
                    {
                        numLabel = numLabel.Substring(0, 83) + "...";
                    }

                    string pageLabel = item.PageNumber.ToString(CultureInfo.InvariantCulture);
                    float pageLabelW = MeasureAsciiWidth(pageLabel, 9.5f, false);
                    float pageLabelX = PageWidth - MarginRight - pageLabelW;

                    // 항목 제목 (링크 강조 블루)
                    EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                        numLabel, MarginLeft + 4f, y, 9.5f, false, false, "0 0.42 0.68 rg");

                    // 우측 실제 페이지 번호
                    EmitTocText(pdf, textBuf, ref curX, ref curY, ref curFont, ref curSize, ref curColor,
                        pageLabel, pageLabelX, y, 9.5f, true, false, "0.1 g");

                    // 점선 안내선
                    float titleEndX = MarginLeft + 8f + MeasureMixedWidth(numLabel, 9.5f, false);
                    if (pageLabelX - titleEndX > 16f)
                    {
                        gridBuf.Append("0.84 G 0.4 w [ 1 3 ] 0 d ");
                        AppendNum(gridBuf, titleEndX); gridBuf.Append(' '); AppendNum(gridBuf, y + 2f); gridBuf.Append(" m ");
                        AppendNum(gridBuf, pageLabelX - 6f); gridBuf.Append(' '); AppendNum(gridBuf, y + 2f); gridBuf.Append(" l S [] 0 d\n");
                    }

                    // 실제 클릭 가능한 PDF 링크 주석 등록
                    FastDocxPdfEngine.PdfLinkAnnot annot = new FastDocxPdfEngine.PdfLinkAnnot();
                    annot.X1 = MarginLeft;
                    annot.Y1 = y - 3f;
                    annot.X2 = PageWidth - MarginRight;
                    annot.Y2 = y + 12f;
                    annot.TargetPageObjId = item.PageObjId;
                    annot.TargetPageHeight = PageHeight;
                    links.Add(annot);

                    y -= rowH;
                }

                textBuf.Append("ET\n");
                string combined = gridBuf.ToString() + textBuf.ToString();
                pdf.AddPage(PageWidth, PageHeight, combined, links, insertedIndex);
                insertedIndex++;
            }
        }

        private static void EmitTocText(
            FastDocxPdfEngine.StreamingPdfWriter pdf,
            StringBuilder textBuf,
            ref float curX,
            ref float curY,
            ref string curFont,
            ref float curSize,
            ref string curColor,
            string text,
            float x,
            float y,
            float fontSize,
            bool bold,
            bool mono,
            string colorCmd)
        {
            if (string.IsNullOrEmpty(text)) return;

            float tx = (float)Math.Round(x, 1);
            float ty = (float)Math.Round(y, 1);

            if (curColor != colorCmd)
            {
                textBuf.Append(colorCmd).Append('\n');
                curColor = colorCmd;
            }

            AppendNum(textBuf, (float)Math.Round(tx - curX, 1));
            textBuf.Append(' ');
            AppendNum(textBuf, (float)Math.Round(ty - curY, 1));
            textBuf.Append(" Td ");
            curX = tx;
            curY = ty;

            string asciiFont = mono ? (bold ? "/F4" : "/F3") : (bold ? "/F2" : "/F1");
            EmitMixedRuns(pdf, textBuf, ref curFont, ref curSize, text, asciiFont, fontSize);
            textBuf.Append('\n');
        }

        private static void EmitMixedRuns(
            FastDocxPdfEngine.StreamingPdfWriter pdf,
            StringBuilder textBuf,
            ref string curFont,
            ref float curSize,
            string text,
            string asciiFont,
            float fontSize)
        {
            const string hex = "0123456789ABCDEF";
            int i = 0;
            while (i < text.Length)
            {
                bool isNonAscii = (text[i] > 0x7E || text[i] < 0x20);
                int start = i;
                while (i < text.Length && ((text[i] > 0x7E || text[i] < 0x20) == isNonAscii))
                {
                    i++;
                }

                string seg = text.Substring(start, i - start);
                if (!isNonAscii)
                {
                    if (curFont != asciiFont || Math.Abs(curSize - fontSize) > 0.05f)
                    {
                        textBuf.Append(asciiFont).Append(' ');
                        AppendNum(textBuf, fontSize);
                        textBuf.Append(" Tf ");
                        curFont = asciiFont;
                        curSize = fontSize;
                    }
                    textBuf.Append('(');
                    for (int k = 0; k < seg.Length; k++)
                    {
                        char ch = seg[k];
                        if (ch == '\\' || ch == '(' || ch == ')') textBuf.Append('\\');
                        textBuf.Append(ch);
                    }
                    textBuf.Append(")Tj ");
                }
                else
                {
                    string activeUni = null;
                    bool inHex = false;
                    for (int k = 0; k < seg.Length; k++)
                    {
                        char ch = seg[k];
                        if (ch < 0x20) ch = ' ';
                        string fontName;
                        byte code;
                        pdf.RegisterUnicodeGlyph(ch, out fontName, out code);
                        if (fontName != activeUni)
                        {
                            if (inHex)
                            {
                                textBuf.Append(">Tj ");
                                inHex = false;
                            }
                            if (curFont != fontName || Math.Abs(curSize - fontSize) > 0.05f)
                            {
                                textBuf.Append(fontName).Append(' ');
                                AppendNum(textBuf, fontSize);
                                textBuf.Append(" Tf ");
                                curFont = fontName;
                                curSize = fontSize;
                            }
                            textBuf.Append('<');
                            activeUni = fontName;
                            inHex = true;
                        }
                        textBuf.Append(hex[(code >> 4) & 0xF]);
                        textBuf.Append(hex[code & 0xF]);
                    }
                    if (inHex)
                    {
                        textBuf.Append(">Tj ");
                    }
                }
            }
        }

        private static float MeasureAsciiWidth(string s, float fontSize, bool mono)
        {
            return MeasureMixedWidth(s, fontSize, mono);
        }

        private static float MeasureMixedWidth(string text, float fontSize, bool mono)
        {
            float w = 0f;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch > 0x7E) w += fontSize * 0.96f;
                else if (mono) w += fontSize * 0.60f;
                else if (ch == ' ' || ch == '.' || ch == ',' || ch == ':' || ch == ';' || ch == 'i' || ch == 'l' || ch == 'I') w += fontSize * 0.28f;
                else if (ch == 'W' || ch == 'M' || ch == '@' || ch == '%') w += fontSize * 0.82f;
                else if (ch >= 'A' && ch <= 'Z') w += fontSize * 0.66f;
                else w += fontSize * 0.53f;
            }
            return w;
        }

        private static void AppendNum(StringBuilder sb, float v)
        {
            sb.Append(v.ToString("0.#", CultureInfo.InvariantCulture));
        }

        private sealed class ReportSection
        {
            public bool IsIntroListing;
            public string TocTitle = string.Empty;
            public List<string> HeaderLines = new List<string>();
            public List<string> BodyLines = new List<string>();
        }

        private sealed class TocItem
        {
            public string Title;
            public int PageNumber;
            public int PageObjId;
        }

        private sealed class ReportPageWriter
        {
            private readonly FastDocxPdfEngine.StreamingPdfWriter _pdf;
            private readonly bool _ultraLight;

            private readonly StringBuilder _fillBuf = new StringBuilder(4096);
            private readonly StringBuilder _gridBuf = new StringBuilder(4096);
            private readonly StringBuilder _textBuf = new StringBuilder(16384);

            private int _nextPageNumber = 1;
            private int _currentPageNumber = 0;
            private int _sectionFirstPageObjId = 0;
            private bool _pageOpen;
            private float _cursorY;

            private List<string> _activeHeaderLines = new List<string>();
            private string[] _activeTableHeaders;
            private float[] _activeTableCols;

            private bool _textStarted;
            private float _textX;
            private float _textY;
            private string _curFont;
            private float _curSize;
            private string _curColor;

            private bool _gridBlockActive;
            private float _gridTopY;
            private float _gridBottomY;
            private float[] _gridCols;

            public ReportPageWriter(FastDocxPdfEngine.StreamingPdfWriter pdf, bool ultraLight)
            {
                _pdf = pdf;
                _ultraLight = ultraLight;
            }

            public int CurrentPageNumber { get { return _currentPageNumber; } }

            public void SetNextPageNumber(int pageNo)
            {
                _nextPageNumber = Math.Max(1, pageNo);
            }

            public void BeginSection(List<string> headerLines)
            {
                if (_pageOpen)
                {
                    FlushPage();
                }
                _sectionFirstPageObjId = 0;
                _activeHeaderLines = headerLines ?? new List<string>();
                _activeTableHeaders = null;
                _activeTableCols = null;
                StartNewPage();
            }

            public int FinishSection()
            {
                if (_pageOpen)
                {
                    FlushPage();
                }
                return _sectionFirstPageObjId;
            }

            public void AdvanceY(float dy)
            {
                _cursorY -= dy;
            }

            public void RenderHeadingLine(string text)
            {
                FlushGridBlock();
                EnsureSpace(18f);
                DrawLine(text, MarginLeft, ContentWidth, _cursorY - 11f, 11f, true, false, 0, "0.04 0.12 0.22 rg");
                _cursorY -= 16f;
            }

            public void RenderMonoLine(string text, bool bold)
            {
                FlushGridBlock();
                float fontSize = 8.4f;
                float lineH = 10.6f;

                if (string.IsNullOrEmpty(text))
                {
                    _cursorY -= lineH * 0.6f;
                    return;
                }

                // 가로 폭 초과 시 자동 줄바꿈
                int maxChars = (int)(ContentWidth / (fontSize * 0.60f));
                int pos = 0;
                while (pos < text.Length)
                {
                    int take = Math.Min(maxChars, text.Length - pos);
                    string seg = text.Substring(pos, take);
                    EnsureSpace(lineH);
                    DrawLine(seg, MarginLeft, ContentWidth, _cursorY - fontSize, fontSize, bold, true, 0, bold ? "0.04 0.12 0.22 rg" : "0.1 g");
                    _cursorY -= lineH;
                    pos += take;
                }
            }

            public void BeginTable(string[] headerCells, float[] colWidths)
            {
                FlushGridBlock();
                _cursorY -= 4f;
                _activeTableHeaders = headerCells;
                _activeTableCols = colWidths;

                EnsureSpace(16f);
                DrawTableHeaderRow(headerCells, colWidths);
            }

            public void EndTable()
            {
                FlushGridBlock();
                _activeTableHeaders = null;
                _activeTableCols = null;
                _cursorY -= 6f;
            }

            public void RenderTableBannerRow(string leftLabel, string detail, float[] colWidths)
            {
                float rowH = 14.2f;
                if (_cursorY - rowH < MarginBottom)
                {
                    StartNewPage();
                    if (_activeTableHeaders != null && _activeTableCols != null)
                    {
                        DrawTableHeaderRow(_activeTableHeaders, _activeTableCols);
                    }
                }

                FlushGridBlock();
                float rowTop = _cursorY;
                float rowBottom = _cursorY - rowH;

                _fillBuf.Append("0.94 0.96 0.98 rg ");
                AppendNum(_fillBuf, MarginLeft); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                AppendNum(_fillBuf, ContentWidth); _fillBuf.Append(' '); AppendNum(_fillBuf, rowH); _fillBuf.Append(" re f\n");

                // 배너 행 외곽 테두리 + 첫 열 구분선
                AppendNum(_gridBuf, MarginLeft); _gridBuf.Append(' '); AppendNum(_gridBuf, rowBottom); _gridBuf.Append(' ');
                AppendNum(_gridBuf, ContentWidth); _gridBuf.Append(' '); AppendNum(_gridBuf, rowH); _gridBuf.Append(" re\n");
                float firstColEnd = MarginLeft + colWidths[0];
                AppendNum(_gridBuf, firstColEnd); _gridBuf.Append(' '); AppendNum(_gridBuf, rowBottom); _gridBuf.Append(" m ");
                AppendNum(_gridBuf, firstColEnd); _gridBuf.Append(' '); AppendNum(_gridBuf, rowTop); _gridBuf.Append(" l\n");

                float ty = rowTop - 2.4f - 8.2f;
                if (!string.IsNullOrEmpty(leftLabel))
                {
                    DrawLine(leftLabel, MarginLeft + 3f, colWidths[0] - 6f, ty, 8.2f, true, false, 2, "0.04 0.12 0.22 rg");
                }
                if (!string.IsNullOrEmpty(detail))
                {
                    DrawLine(detail, firstColEnd + 4f, ContentWidth - colWidths[0] - 8f, ty, 8.2f, true, false, 0, "0.04 0.12 0.22 rg");
                }

                _cursorY = rowBottom;
            }

            public void RenderTableDataRow(string[] cells, float[] colWidths, int rowIdx)
            {
                float fontSize = 8.2f;
                float rowH = 13.6f;

                if (_cursorY - rowH < MarginBottom)
                {
                    StartNewPage();
                    if (_activeTableHeaders != null && _activeTableCols != null)
                    {
                        DrawTableHeaderRow(_activeTableHeaders, _activeTableCols);
                    }
                }

                float rowTop = _cursorY;
                float rowBottom = _cursorY - rowH;

                if (!_ultraLight && (rowIdx % 2) == 1)
                {
                    _fillBuf.Append("0.98 g ");
                    AppendNum(_fillBuf, MarginLeft); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                    AppendNum(_fillBuf, ContentWidth); _fillBuf.Append(' '); AppendNum(_fillBuf, rowH); _fillBuf.Append(" re f\n");
                }

                AppendRowToGridBlock(rowTop, rowBottom, colWidths);

                float x = MarginLeft;
                float ty = rowTop - 2.3f - fontSize;
                int count = Math.Min(cells.Length, colWidths.Length);
                for (int c = 0; c < count; c++)
                {
                    string val = cells[c];
                    if (!string.IsNullOrEmpty(val))
                    {
                        int align = LooksNumeric(val) ? 2 : 0; // 숫자는 우측 정렬, 문자는 좌측 정렬
                        DrawLine(val, x + 3f, Math.Max(8f, colWidths[c] - 6f), ty, fontSize, false, false, align, "0.1 g");
                    }
                    x += colWidths[c];
                }

                _cursorY = rowBottom;
            }

            private void DrawTableHeaderRow(string[] headerCells, float[] colWidths)
            {
                float fontSize = 8.2f;
                float rowH = 15.2f;
                float rowTop = _cursorY;
                float rowBottom = _cursorY - rowH;

                _fillBuf.Append("0.91 0.94 0.97 rg ");
                AppendNum(_fillBuf, MarginLeft); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                AppendNum(_fillBuf, ContentWidth); _fillBuf.Append(' '); AppendNum(_fillBuf, rowH); _fillBuf.Append(" re f\n");

                AppendRowToGridBlock(rowTop, rowBottom, colWidths);

                float x = MarginLeft;
                float ty = rowTop - 3.0f - fontSize;
                for (int c = 0; c < colWidths.Length; c++)
                {
                    string h = (c < headerCells.Length) ? headerCells[c] : string.Empty;
                    if (!string.IsNullOrEmpty(h))
                    {
                        DrawLine(h, x + 2.5f, Math.Max(8f, colWidths[c] - 5f), ty, fontSize, true, false, 1, "0.04 0.12 0.22 rg");
                    }
                    x += colWidths[c];
                }

                _cursorY = rowBottom;
            }

            private void AppendRowToGridBlock(float rowTop, float rowBottom, float[] colWidths)
            {
                if (!_gridBlockActive || Math.Abs(_gridBottomY - rowTop) > 0.5f || _gridCols != colWidths)
                {
                    FlushGridBlock();
                    _gridBlockActive = true;
                    _gridTopY = rowTop;
                    _gridBottomY = rowBottom;
                    _gridCols = colWidths;
                }
                else
                {
                    AppendNum(_gridBuf, MarginLeft); _gridBuf.Append(' '); AppendNum(_gridBuf, rowTop); _gridBuf.Append(" m ");
                    AppendNum(_gridBuf, MarginLeft + ContentWidth); _gridBuf.Append(' '); AppendNum(_gridBuf, rowTop); _gridBuf.Append(" l\n");
                    _gridBottomY = rowBottom;
                }
            }

            private void FlushGridBlock()
            {
                if (!_gridBlockActive || _gridCols == null)
                {
                    return;
                }

                float h = _gridTopY - _gridBottomY;
                if (h > 0.5f)
                {
                    AppendNum(_gridBuf, MarginLeft); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, _gridBottomY); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, ContentWidth); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, h); _gridBuf.Append(" re\n");

                    float vx = MarginLeft;
                    for (int c = 0; c < _gridCols.Length - 1; c++)
                    {
                        vx += _gridCols[c];
                        AppendNum(_gridBuf, vx); _gridBuf.Append(' '); AppendNum(_gridBuf, _gridBottomY); _gridBuf.Append(" m ");
                        AppendNum(_gridBuf, vx); _gridBuf.Append(' '); AppendNum(_gridBuf, _gridTopY); _gridBuf.Append(" l\n");
                    }
                }

                _gridBlockActive = false;
                _gridCols = null;
            }

            private void EnsureSpace(float needed)
            {
                if (!_pageOpen || _cursorY - needed < MarginBottom)
                {
                    StartNewPage();
                }
            }

            private void StartNewPage()
            {
                if (_pageOpen)
                {
                    FlushPage();
                }

                _currentPageNumber = _nextPageNumber++;
                _pageOpen = true;

                _fillBuf.Length = 0;
                _gridBuf.Length = 0;
                _textBuf.Length = 0;
                _textStarted = false;
                _textX = 0f;
                _textY = 0f;
                _curFont = null;
                _curSize = 0f;
                _curColor = null;
                _gridBlockActive = false;
                _gridCols = null;

                float hy = HeaderTopY;
                for (int i = 0; i < _activeHeaderLines.Count; i++)
                {
                    DrawLine(_activeHeaderLines[i], MarginLeft, ContentWidth - 36f, hy, 8f, false, false, 0, "0.25 g");
                    hy -= 10.2f;
                }

                string pStr = _currentPageNumber.ToString(CultureInfo.InvariantCulture);
                DrawLine(pStr, MarginLeft, ContentWidth, HeaderTopY, 8f, false, false, 2, "0.25 g");

                float ruleY = Math.Min(hy + 2f, PageHeight - MarginTop + 6f);
                AppendNum(_gridBuf, MarginLeft); _gridBuf.Append(' '); AppendNum(_gridBuf, ruleY); _gridBuf.Append(" m ");
                AppendNum(_gridBuf, MarginLeft + ContentWidth); _gridBuf.Append(' '); AppendNum(_gridBuf, ruleY); _gridBuf.Append(" l\n");

                _cursorY = ruleY - 8f;
            }

            private void FlushPage()
            {
                if (!_pageOpen)
                {
                    return;
                }

                FlushGridBlock();

                StringBuilder combined = new StringBuilder(_fillBuf.Length + _gridBuf.Length + _textBuf.Length + 64);
                if (_fillBuf.Length > 0) combined.Append(_fillBuf);
                if (_gridBuf.Length > 0)
                {
                    combined.Append("0.74 G 0.4 w\n");
                    combined.Append(_gridBuf);
                    combined.Append("S\n");
                }
                if (_textBuf.Length > 0)
                {
                    combined.Append(_textBuf);
                    if (_textStarted) combined.Append("ET\n");
                }

                int pageObjId = _pdf.AddPage(PageWidth, PageHeight, combined.ToString());
                if (_sectionFirstPageObjId == 0)
                {
                    _sectionFirstPageObjId = pageObjId;
                }

                _fillBuf.Length = 0;
                _gridBuf.Length = 0;
                _textBuf.Length = 0;
                _textStarted = false;
                _pageOpen = false;
            }

            private void DrawLine(string text, float boxX, float boxW, float baselineY, float fontSize, bool bold, bool mono, int align, string colorCmd)
            {
                if (string.IsNullOrEmpty(text))
                {
                    return;
                }

                float w = MeasureMixedWidth(text, fontSize, mono);
                float drawX = boxX;
                if (align == 1) drawX = boxX + Math.Max(0f, (boxW - w) * 0.5f);
                else if (align == 2) drawX = boxX + Math.Max(0f, boxW - w);

                float tx = (float)Math.Round(drawX, 1);
                float ty = (float)Math.Round(baselineY, 1);

                if (!_textStarted)
                {
                    _textBuf.Append("BT\n");
                    _textStarted = true;
                    _textX = 0f;
                    _textY = 0f;
                }

                if (_curColor != colorCmd)
                {
                    _textBuf.Append(colorCmd).Append('\n');
                    _curColor = colorCmd;
                }

                AppendNum(_textBuf, (float)Math.Round(tx - _textX, 1));
                _textBuf.Append(' ');
                AppendNum(_textBuf, (float)Math.Round(ty - _textY, 1));
                _textBuf.Append(" Td ");
                _textX = tx;
                _textY = ty;

                string asciiFont = mono ? (bold ? "/F4" : "/F3") : (bold ? "/F2" : "/F1");
                EmitMixedRuns(_pdf, _textBuf, ref _curFont, ref _curSize, text, asciiFont, fontSize);
                _textBuf.Append('\n');
            }
        }
    }
}

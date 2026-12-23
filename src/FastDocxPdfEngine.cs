using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace OpenConvert
{
    public static class FastDocxPdfEngine
    {
        private const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        // Word 쪽나눔 병목이 두드러지는 대용량 표 문서(비압축 document.xml 10 MB 이상) 판단 기준
        public const long LargeDocumentXmlThresholdBytes = 10L * 1024L * 1024L;

        public static bool IsEligibleCandidate(string filePath, ConversionOptions options)
        {
            if (options == null || options.Preset != ConversionPreset.UltraLight)
            {
                return false;
            }

            long docXmlBytes;
            return TryGetFastEligibleDocumentXmlBytes(filePath, out docXmlBytes);
        }

        public static bool IsLargeFastEligibleDocx(string filePath, long minDocumentXmlBytes)
        {
            long docXmlBytes;
            return TryGetFastEligibleDocumentXmlBytes(filePath, out docXmlBytes)
                && docXmlBytes >= minDocumentXmlBytes;
        }

        private static bool TryGetFastEligibleDocumentXmlBytes(string filePath, out long documentXmlBytes)
        {
            documentXmlBytes = 0;
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return false;
            }

            if (!string.Equals(Path.GetExtension(filePath), ".docx", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            try
            {
                // 원본이 이미 MS Word에 열려 있어도 읽기 공유로 검사 (FileShare.ReadWrite)
                using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
                {
                    bool hasDocument = false;
                    for (int i = 0; i < zip.Entries.Count; i++)
                    {
                        ZipArchiveEntry entry = zip.Entries[i];
                        string name = entry.FullName;
                        if (string.Equals(name, "word/document.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            hasDocument = true;
                            documentXmlBytes = entry.Length;
                        }
                        else if (name.StartsWith("word/media/", StringComparison.OrdinalIgnoreCase)
                            || name.StartsWith("word/charts/", StringComparison.OrdinalIgnoreCase)
                            || name.StartsWith("word/diagrams/", StringComparison.OrdinalIgnoreCase)
                            || name.StartsWith("word/embeddings/", StringComparison.OrdinalIgnoreCase))
                        {
                            // 이미지·차트·다이어그램·임베디드 개체 포함 문서는 MS Word 정밀 엔진으로 처리
                            return false;
                        }
                    }
                    return hasDocument;
                }
            }
            catch
            {
                return false;
            }
        }

        // 반환값: true = 초고속 엔진으로 변환 완료, false = 도형·수식 등 비지원 요소 감지(MS Word COM 폴백 필요)
        public static bool TryConvert(string tempDocxPath, string tempPdfPath, ConversionOptions options, Func<bool> isCancelRequested)
        {
            using (ZipArchive zip = ZipFile.OpenRead(tempDocxPath))
            {
                StyleCatalog styles = LoadStyles(zip);
                Dictionary<string, string> rels = LoadRelationships(zip, "word/_rels/document.xml.rels");
                Dictionary<string, List<HeaderLine>> partCache = new Dictionary<string, List<HeaderLine>>(StringComparer.OrdinalIgnoreCase);

                // 1패스: 섹션(용지 크기·여백·머리글/바닥글) 목록 수집 및 비지원 그래픽 요소(drawing/pict/oMath) 여부 검사
                List<SectionSpec> sections = ScanSectionsAndCheckComplex(zip, rels, partCache);
                if (sections == null)
                {
                    return false;
                }
                if (sections.Count == 0)
                {
                    sections.Add(SectionSpec.CreateDefault());
                }

                // 2패스: document.xml 스트리밍 파싱 -> 페이지 완성 즉시 FlateDecode 압축해 디스크로 기록 (O(1) 메모리)
                bool useOptimalCompression = (options != null && options.Preset == ConversionPreset.UltraLight);
                using (StreamingPdfWriter pdf = new StreamingPdfWriter(tempPdfPath, options != null && options.IncludeBookmarks, useOptimalCompression))
                {
                    LayoutEngine engine = new LayoutEngine(pdf, styles, sections, options);
                    ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                    if (docEntry == null)
                    {
                        return false;
                    }

                    using (Stream docStream = docEntry.Open())
                    using (XmlReader xr = CreateXmlReader(docStream))
                    {
                        while (xr.Read())
                        {
                            if (isCancelRequested != null && isCancelRequested())
                            {
                                throw new OperationCanceledException("사용자 요청으로 중지됨");
                            }

                            if (xr.NodeType == XmlNodeType.Element && xr.NamespaceURI == WNs && xr.LocalName == "body")
                            {
                                ProcessBody(xr, engine, isCancelRequested);
                                break;
                            }
                        }
                    }

                    engine.FinishDocument();
                }

                return true;
            }
        }

        private static XmlReader CreateXmlReader(Stream stream)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.IgnoreComments = true;
            settings.IgnoreProcessingInstructions = true;
            settings.IgnoreWhitespace = false;
            return XmlReader.Create(stream, settings);
        }

        private static Dictionary<string, string> LoadRelationships(ZipArchive zip, string relsPath)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.Ordinal);
            ZipArchiveEntry entry = zip.GetEntry(relsPath);
            if (entry == null)
            {
                return map;
            }

            try
            {
                using (Stream s = entry.Open())
                using (XmlReader xr = CreateXmlReader(s))
                {
                    while (xr.Read())
                    {
                        if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "Relationship")
                        {
                            string id = xr.GetAttribute("Id");
                            string target = xr.GetAttribute("Target");
                            if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                            {
                                map[id] = target;
                            }
                        }
                    }
                }
            }
            catch
            {
            }

            return map;
        }

        private static StyleCatalog LoadStyles(ZipArchive zip)
        {
            StyleCatalog catalog = new StyleCatalog();
            ZipArchiveEntry entry = zip.GetEntry("word/styles.xml");
            if (entry == null)
            {
                return catalog;
            }

            try
            {
                using (Stream s = entry.Open())
                using (XmlReader xr = CreateXmlReader(s))
                {
                    while (xr.Read())
                    {
                        if (xr.NodeType != XmlNodeType.Element || xr.NamespaceURI != WNs)
                        {
                            continue;
                        }

                        if (xr.LocalName == "docDefaults")
                        {
                            using (XmlReader sub = xr.ReadSubtree())
                            {
                                while (sub.Read())
                                {
                                    if (sub.NodeType == XmlNodeType.Element && sub.NamespaceURI == WNs)
                                    {
                                        if (sub.LocalName == "sz")
                                        {
                                            float pt;
                                            if (TryParseHalfPoints(sub.GetAttribute("val", WNs), out pt))
                                            {
                                                catalog.DefaultFontSize = pt;
                                            }
                                        }
                                        else if (sub.LocalName == "rFonts")
                                        {
                                            string f = sub.GetAttribute("ascii", WNs);
                                            if (!string.IsNullOrEmpty(f))
                                            {
                                                catalog.DefaultFontName = f;
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        else if (xr.LocalName == "style")
                        {
                            string styleId = xr.GetAttribute("styleId", WNs);
                            string styleType = xr.GetAttribute("type", WNs);
                            if (string.IsNullOrEmpty(styleId))
                            {
                                continue;
                            }

                            StyleInfo info = new StyleInfo();
                            info.StyleId = styleId;
                            info.Type = styleType ?? string.Empty;

                            using (XmlReader sub = xr.ReadSubtree())
                            {
                                bool inTblPr = false;
                                bool inTblStylePr = false;
                                while (sub.Read())
                                {
                                    if (sub.NodeType == XmlNodeType.Element && sub.NamespaceURI == WNs)
                                    {
                                        string ln = sub.LocalName;
                                        if (ln == "tblStylePr")
                                        {
                                            inTblStylePr = true;
                                        }
                                        else if (ln == "tblPr")
                                        {
                                            inTblPr = true;
                                        }
                                        else if (ln == "name")
                                        {
                                            info.Name = sub.GetAttribute("val", WNs) ?? string.Empty;
                                        }
                                        else if (ln == "basedOn")
                                        {
                                            info.BasedOn = sub.GetAttribute("val", WNs) ?? string.Empty;
                                        }
                                        else if (!inTblStylePr)
                                        {
                                            if (ln == "jc")
                                            {
                                                info.Align = ParseAlign(sub.GetAttribute("val", WNs));
                                                info.HasAlign = true;
                                            }
                                            else if (ln == "sz")
                                            {
                                                float pt;
                                                if (TryParseHalfPoints(sub.GetAttribute("val", WNs), out pt))
                                                {
                                                    info.FontSize = pt;
                                                }
                                            }
                                            else if (ln == "b")
                                            {
                                                info.Bold = ParseOnOff(sub.GetAttribute("val", WNs), true);
                                            }
                                            else if (ln == "rFonts")
                                            {
                                                string fn = sub.GetAttribute("ascii", WNs) ?? sub.GetAttribute("hAnsi", WNs);
                                                if (!string.IsNullOrEmpty(fn))
                                                {
                                                    info.FontName = fn;
                                                }
                                            }
                                            else if (inTblPr && ln == "tblBorders")
                                            {
                                                info.HasBorders = true;
                                            }
                                        }
                                    }
                                    else if (sub.NodeType == XmlNodeType.EndElement && sub.NamespaceURI == WNs)
                                    {
                                        if (sub.LocalName == "tblStylePr") inTblStylePr = false;
                                        if (sub.LocalName == "tblPr") inTblPr = false;
                                    }
                                }
                            }

                            catalog.Styles[styleId] = info;
                        }
                    }
                }
            }
            catch
            {
            }

            return catalog;
        }

        private static List<SectionSpec> ScanSectionsAndCheckComplex(
            ZipArchive zip,
            Dictionary<string, string> rels,
            Dictionary<string, List<HeaderLine>> partCache)
        {
            List<SectionSpec> sections = new List<SectionSpec>();
            ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
            if (docEntry == null)
            {
                return null;
            }

            using (Stream s = docEntry.Open())
            using (XmlReader xr = CreateXmlReader(s))
            {
                while (xr.Read())
                {
                    if (xr.NodeType != XmlNodeType.Element)
                    {
                        continue;
                    }

                    string ln = xr.LocalName;
                    // 그림·도형·VML·수식(oMath)이 포함된 문서는 MS Word 정밀 엔진으로 안전 폴백
                    if (ln == "drawing" || ln == "pict" || ln == "oMath" || ln == "oMathPara")
                    {
                        return null;
                    }

                    if (xr.NamespaceURI == WNs && ln == "sectPr")
                    {
                        SectionSpec spec = ParseSectPr(xr, zip, rels, partCache);
                        sections.Add(spec);
                    }
                }
            }

            return sections;
        }

        private static SectionSpec ParseSectPr(
            XmlReader sectReader,
            ZipArchive zip,
            Dictionary<string, string> rels,
            Dictionary<string, List<HeaderLine>> partCache)
        {
            SectionSpec spec = SectionSpec.CreateDefault();
            string defaultHeaderRel = null;
            string defaultFooterRel = null;

            using (XmlReader sub = sectReader.ReadSubtree())
            {
                while (sub.Read())
                {
                    if (sub.NodeType != XmlNodeType.Element || sub.NamespaceURI != WNs)
                    {
                        continue;
                    }

                    string ln = sub.LocalName;
                    if (ln == "pgSz")
                    {
                        float w, h;
                        if (TryParseTwips(sub.GetAttribute("w", WNs), out w) && w > 100f)
                        {
                            spec.PageWidth = w;
                        }
                        if (TryParseTwips(sub.GetAttribute("h", WNs), out h) && h > 100f)
                        {
                            spec.PageHeight = h;
                        }
                    }
                    else if (ln == "pgMar")
                    {
                        float v;
                        if (TryParseTwips(sub.GetAttribute("top", WNs), out v)) spec.MarginTop = Math.Max(18f, v);
                        if (TryParseTwips(sub.GetAttribute("bottom", WNs), out v)) spec.MarginBottom = Math.Max(18f, v);
                        if (TryParseTwips(sub.GetAttribute("left", WNs), out v)) spec.MarginLeft = Math.Max(18f, v);
                        if (TryParseTwips(sub.GetAttribute("right", WNs), out v)) spec.MarginRight = Math.Max(18f, v);
                        if (TryParseTwips(sub.GetAttribute("gutter", WNs), out v) && v > 0f) spec.MarginLeft += v * 0.5f;
                        if (TryParseTwips(sub.GetAttribute("header", WNs), out v)) spec.HeaderDistance = Math.Max(12f, v);
                        if (TryParseTwips(sub.GetAttribute("footer", WNs), out v)) spec.FooterDistance = Math.Max(12f, v);
                    }
                    else if (ln == "headerReference")
                    {
                        string type = sub.GetAttribute("type", WNs);
                        string rId = sub.GetAttribute("id", RNs);
                        if ((string.IsNullOrEmpty(type) || type == "default") && !string.IsNullOrEmpty(rId))
                        {
                            defaultHeaderRel = rId;
                        }
                    }
                    else if (ln == "footerReference")
                    {
                        string type = sub.GetAttribute("type", WNs);
                        string rId = sub.GetAttribute("id", RNs);
                        if ((string.IsNullOrEmpty(type) || type == "default") && !string.IsNullOrEmpty(rId))
                        {
                            defaultFooterRel = rId;
                        }
                    }
                }
            }

            if (!string.IsNullOrEmpty(defaultHeaderRel) && rels.ContainsKey(defaultHeaderRel))
            {
                spec.HeaderLines = LoadHeaderFooterPart(zip, NormalizeWordPartPath(rels[defaultHeaderRel]), partCache);
            }
            if (!string.IsNullOrEmpty(defaultFooterRel) && rels.ContainsKey(defaultFooterRel))
            {
                spec.FooterLines = LoadHeaderFooterPart(zip, NormalizeWordPartPath(rels[defaultFooterRel]), partCache);
            }

            return spec;
        }

        private static string NormalizeWordPartPath(string target)
        {
            string clean = target.Replace('\\', '/').TrimStart('/');
            if (!clean.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
            {
                clean = "word/" + clean;
            }
            return clean;
        }

        private static List<HeaderLine> LoadHeaderFooterPart(ZipArchive zip, string partPath, Dictionary<string, List<HeaderLine>> cache)
        {
            List<HeaderLine> cached;
            if (cache.TryGetValue(partPath, out cached))
            {
                return cached;
            }

            List<HeaderLine> lines = new List<HeaderLine>();
            ZipArchiveEntry entry = zip.GetEntry(partPath);
            if (entry != null)
            {
                try
                {
                    using (Stream s = entry.Open())
                    using (XmlReader xr = CreateXmlReader(s))
                    {
                        while (xr.Read())
                        {
                            if (xr.NodeType == XmlNodeType.Element && xr.NamespaceURI == WNs && xr.LocalName == "p")
                            {
                                HeaderLine hl = ParseHeaderParagraph(xr);
                                if (hl != null && (!string.IsNullOrEmpty(hl.Text) || hl.HasPageNumber))
                                {
                                    lines.Add(hl);
                                }
                            }
                        }
                    }
                }
                catch
                {
                }
            }

            cache[partPath] = lines;
            return lines;
        }

        private static HeaderLine ParseHeaderParagraph(XmlReader pReader)
        {
            HeaderLine line = new HeaderLine();
            StringBuilder sb = new StringBuilder();
            bool inPageField = false;
            bool inFieldResult = false;
            bool sawPageInstr = false;

            using (XmlReader sub = pReader.ReadSubtree())
            {
                while (sub.Read())
                {
                    if (sub.NodeType != XmlNodeType.Element || sub.NamespaceURI != WNs)
                    {
                        continue;
                    }

                    string ln = sub.LocalName;
                    if (ln == "jc")
                    {
                        line.Align = ParseAlign(sub.GetAttribute("val", WNs));
                    }
                    else if (ln == "framePr")
                    {
                        string xAlign = sub.GetAttribute("xAlign", WNs);
                        if (xAlign == "right")
                        {
                            line.Align = TextAlign.Right;
                            line.IsPageNumberBadge = true;
                        }
                    }
                    else if (ln == "fldChar")
                    {
                        string ft = sub.GetAttribute("fldCharType", WNs);
                        if (ft == "begin") { inPageField = true; inFieldResult = false; sawPageInstr = false; }
                        else if (ft == "separate") { inFieldResult = true; }
                        else if (ft == "end")
                        {
                            if (sawPageInstr)
                            {
                                line.HasPageNumber = true;
                                sb.Append("{PAGE}");
                            }
                            inPageField = false;
                            inFieldResult = false;
                            sawPageInstr = false;
                        }
                    }
                    else if (ln == "instrText" && inPageField)
                    {
                        string instr = sub.ReadElementContentAsString();
                        if (instr != null && instr.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            sawPageInstr = true;
                        }
                    }
                    else if (ln == "t")
                    {
                        string t = sub.ReadElementContentAsString();
                        if (!(inPageField && inFieldResult && sawPageInstr))
                        {
                            sb.Append(t);
                        }
                    }
                    else if (ln == "tab")
                    {
                        sb.Append("    ");
                    }
                }
            }

            line.Text = sb.ToString().Trim();
            return line;
        }

        private static void ProcessBody(XmlReader bodyReader, LayoutEngine engine, Func<bool> isCancelRequested)
        {
            int bodyDepth = bodyReader.Depth;
            while (bodyReader.Read())
            {
                if (isCancelRequested != null && isCancelRequested())
                {
                    throw new OperationCanceledException("사용자 요청으로 중지됨");
                }

                if (bodyReader.NodeType == XmlNodeType.EndElement
                    && bodyReader.Depth == bodyDepth
                    && bodyReader.LocalName == "body")
                {
                    break;
                }

                if (bodyReader.NodeType != XmlNodeType.Element || bodyReader.NamespaceURI != WNs)
                {
                    continue;
                }

                if (bodyReader.Depth == bodyDepth + 1)
                {
                    if (bodyReader.LocalName == "p")
                    {
                        ParagraphData para = ReadParagraph(bodyReader, engine.Styles, null);
                        engine.RenderParagraph(para);
                        if (para.HasSectionBreak)
                        {
                            engine.AdvanceSection();
                        }
                    }
                    else if (bodyReader.LocalName == "tbl")
                    {
                        ProcessTable(bodyReader, engine, isCancelRequested);
                    }
                    else if (bodyReader.LocalName == "bookmarkStart")
                    {
                        string bm = bodyReader.GetAttribute("name", WNs);
                        if (!string.IsNullOrEmpty(bm) && !bm.StartsWith("_GoBack", StringComparison.OrdinalIgnoreCase))
                        {
                            engine.RecordPendingBookmark(bm);
                        }
                    }
                }
            }
        }

        private static ParagraphData ReadParagraph(XmlReader pReader, StyleCatalog styles, StyleInfo tableStyle)
        {
            ParagraphData data = new ParagraphData();
            data.Align = (tableStyle != null && tableStyle.HasAlign) ? tableStyle.Align : TextAlign.Left;
            data.FontSize = (tableStyle != null && tableStyle.FontSize > 0f) ? tableStyle.FontSize : styles.DefaultFontSize;
            data.Bold = (tableStyle != null && tableStyle.Bold);
            data.IsMono = IsMonospaceFont(tableStyle != null ? tableStyle.FontName : styles.DefaultFontName);

            StringBuilder sb = new StringBuilder();
            StringBuilder rightSb = null;
            bool inRightTab = false;
            bool inPPr = false;
            bool inRPr = false;
            int fieldDepth = 0;
            bool inFieldInstr = false;
            bool skipRunText = false;
            bool runBold = false;
            float runSize = 0f;
            bool runMono = false;
            bool anyRunSeen = false;

            using (XmlReader sub = pReader.ReadSubtree())
            {
                while (sub.Read())
                {
                    if (sub.NodeType == XmlNodeType.Element && sub.NamespaceURI == WNs)
                    {
                        string ln = sub.LocalName;
                        if (ln == "pPr")
                        {
                            inPPr = true;
                        }
                        else if (ln == "rPr")
                        {
                            inRPr = true;
                        }
                        else if (ln == "r")
                        {
                            runBold = false;
                            runSize = 0f;
                            runMono = false;
                            skipRunText = false;
                        }
                        else if (ln == "hyperlink")
                        {
                            string anchor = sub.GetAttribute("anchor", WNs);
                            if (!string.IsNullOrEmpty(anchor) && string.IsNullOrEmpty(data.LinkAnchor))
                            {
                                data.LinkAnchor = anchor;
                            }
                        }
                        else if (ln == "bookmarkStart")
                        {
                            string bm = sub.GetAttribute("name", WNs);
                            if (!string.IsNullOrEmpty(bm) && !bm.StartsWith("_GoBack", StringComparison.OrdinalIgnoreCase))
                            {
                                if (data.BookmarkNames == null)
                                {
                                    data.BookmarkNames = new List<string>();
                                }
                                data.BookmarkNames.Add(bm);
                            }
                        }
                        else if (inPPr && ln == "pStyle")
                        {
                            string sid = sub.GetAttribute("val", WNs);
                            data.StyleId = sid ?? string.Empty;
                            StyleInfo si = styles.Resolve(sid);
                            if (si != null)
                            {
                                if (si.HasAlign) data.Align = si.Align;
                                if (si.FontSize > 0f) data.FontSize = si.FontSize;
                                if (si.Bold) data.Bold = true;
                                if (!string.IsNullOrEmpty(si.FontName)) data.IsMono = IsMonospaceFont(si.FontName);
                                if (si.IsHeading) data.IsHeading = true;
                            }
                        }
                        else if (inPPr && ln == "jc")
                        {
                            data.Align = ParseAlign(sub.GetAttribute("val", WNs));
                        }
                        else if (inPPr && ln == "tab")
                        {
                            string tabVal = sub.GetAttribute("val", WNs);
                            if (string.Equals(tabVal, "right", StringComparison.OrdinalIgnoreCase))
                            {
                                data.HasRightDotTab = true;
                            }
                        }
                        else if (inPPr && ln == "pageBreakBefore")
                        {
                            if (ParseOnOff(sub.GetAttribute("val", WNs), true))
                            {
                                data.PageBreakBefore = true;
                            }
                        }
                        else if (inPPr && ln == "spacing")
                        {
                            float v;
                            if (TryParseTwips(sub.GetAttribute("before", WNs), out v)) data.SpaceBefore = v;
                            if (TryParseTwips(sub.GetAttribute("after", WNs), out v)) data.SpaceAfter = v;
                        }
                        else if (inPPr && ln == "ind")
                        {
                            float v;
                            if (TryParseTwips(sub.GetAttribute("left", WNs), out v)) data.IndentLeft = Math.Max(0f, v);
                        }
                        else if (inPPr && ln == "sectPr")
                        {
                            data.HasSectionBreak = true;
                        }
                        else if (inRPr && ln == "b")
                        {
                            bool b = ParseOnOff(sub.GetAttribute("val", WNs), true);
                            if (inPPr) data.Bold = b; else runBold = b;
                        }
                        else if (inRPr && ln == "sz")
                        {
                            float pt;
                            if (TryParseHalfPoints(sub.GetAttribute("val", WNs), out pt))
                            {
                                if (inPPr) data.FontSize = pt; else runSize = pt;
                            }
                        }
                        else if (inRPr && ln == "rFonts")
                        {
                            string fn = sub.GetAttribute("ascii", WNs) ?? sub.GetAttribute("hAnsi", WNs);
                            if (!string.IsNullOrEmpty(fn))
                            {
                                bool mono = IsMonospaceFont(fn);
                                if (inPPr) data.IsMono = mono; else runMono = mono;
                            }
                        }
                        else if (inRPr && ln == "vanish")
                        {
                            // 인쇄·PDF에서도 숨김 처리되는 텍스트만 제외 (webHidden은 인쇄·목차 페이지 번호에 표시됨)
                            skipRunText = true;
                        }
                        else if (ln == "fldChar")
                        {
                            string ft = sub.GetAttribute("fldCharType", WNs);
                            if (ft == "begin") { fieldDepth++; inFieldInstr = true; }
                            else if (ft == "separate") { inFieldInstr = false; }
                            else if (ft == "end")
                            {
                                if (fieldDepth > 0) fieldDepth--;
                                inFieldInstr = false;
                            }
                        }
                        else if (ln == "br")
                        {
                            string bt = sub.GetAttribute("type", WNs);
                            if (bt == "page")
                            {
                                data.PageBreakAfter = true;
                            }
                            else
                            {
                                (inRightTab ? rightSb : sb).Append('\n');
                            }
                        }
                        else if (!inPPr && ln == "tab")
                        {
                            if (!skipRunText)
                            {
                                if (data.HasRightDotTab && !inRightTab)
                                {
                                    inRightTab = true;
                                    rightSb = new StringBuilder();
                                }
                                else
                                {
                                    (inRightTab ? rightSb : sb).Append("   ");
                                }
                            }
                        }
                        else if (ln == "t")
                        {
                            string txt = sub.ReadElementContentAsString();
                            if (!inFieldInstr && !skipRunText && !string.IsNullOrEmpty(txt))
                            {
                                if (!anyRunSeen && !inRightTab)
                                {
                                    if (runSize > 0f) data.FontSize = runSize;
                                    if (runBold) data.Bold = true;
                                    if (runMono) data.IsMono = true;
                                    anyRunSeen = true;
                                }
                                (inRightTab ? rightSb : sb).Append(txt);
                            }
                        }
                        else if (ln == "instrText" && fieldDepth > 0)
                        {
                            // 필드 명령 텍스트는 출력하지 않음
                            sub.ReadElementContentAsString();
                        }
                    }
                    else if (sub.NodeType == XmlNodeType.EndElement && sub.NamespaceURI == WNs)
                    {
                        if (sub.LocalName == "pPr") inPPr = false;
                        else if (sub.LocalName == "rPr") inRPr = false;
                    }
                }
            }

            data.Text = sb.ToString();
            data.RightTabText = (rightSb != null) ? rightSb.ToString().Trim() : string.Empty;
            if (data.FontSize < 5f) data.FontSize = 9f;
            if (data.FontSize > 36f) data.FontSize = 36f;
            return data;
        }

        private static void ProcessTable(XmlReader tblReader, LayoutEngine engine, Func<bool> isCancelRequested)
        {
            TableContext ctx = new TableContext();
            int tblDepth = tblReader.Depth;
            List<TableRowData> headerRows = new List<TableRowData>();
            bool startedTable = false;

            while (tblReader.Read())
            {
                if (isCancelRequested != null && isCancelRequested())
                {
                    throw new OperationCanceledException("사용자 요청으로 중지됨");
                }

                if (tblReader.NodeType == XmlNodeType.EndElement
                    && tblReader.Depth == tblDepth
                    && tblReader.LocalName == "tbl")
                {
                    break;
                }

                if (tblReader.NodeType != XmlNodeType.Element || tblReader.NamespaceURI != WNs)
                {
                    continue;
                }

                if (tblReader.Depth == tblDepth + 1)
                {
                    if (tblReader.LocalName == "tblPr")
                    {
                        ReadTblPr(tblReader, ctx, engine.Styles);
                    }
                    else if (tblReader.LocalName == "tblGrid")
                    {
                        ReadTblGrid(tblReader, ctx);
                    }
                    else if (tblReader.LocalName == "tr")
                    {
                        TableRowData row = ReadTableRow(tblReader, engine.Styles, ctx.StyleInfo);
                        if (row.Cells.Count == 0)
                        {
                            continue;
                        }

                        if (!startedTable)
                        {
                            engine.BeginTable(ctx);
                            startedTable = true;
                        }

                        if (row.IsHeader && headerRows.Count < 4)
                        {
                            headerRows.Add(row);
                        }

                        engine.RenderTableRow(ctx, row, headerRows);
                    }
                }
            }

            if (startedTable)
            {
                engine.EndTable();
            }
        }

        private static void ReadTblPr(XmlReader prReader, TableContext ctx, StyleCatalog styles)
        {
            using (XmlReader sub = prReader.ReadSubtree())
            {
                while (sub.Read())
                {
                    if (sub.NodeType != XmlNodeType.Element || sub.NamespaceURI != WNs)
                    {
                        continue;
                    }

                    string ln = sub.LocalName;
                    if (ln == "tblStyle")
                    {
                        string sid = sub.GetAttribute("val", WNs);
                        ctx.StyleInfo = styles.Resolve(sid);
                        if (ctx.StyleInfo != null && ctx.StyleInfo.HasBorders)
                        {
                            ctx.HasBorders = true;
                        }
                    }
                    else if (ln == "tblW")
                    {
                        string t = sub.GetAttribute("type", WNs);
                        string w = sub.GetAttribute("w", WNs);
                        int val;
                        if (int.TryParse(w, NumberStyles.Integer, CultureInfo.InvariantCulture, out val) && val > 0)
                        {
                            if (t == "pct")
                            {
                                ctx.WidthPct = Math.Min(1.0f, val / 5000.0f);
                            }
                            else if (t == "dxa")
                            {
                                ctx.WidthPt = val / 20.0f;
                            }
                        }
                    }
                    else if (ln == "tblBorders")
                    {
                        ctx.HasBorders = true;
                    }
                }
            }
        }

        private static void ReadTblGrid(XmlReader gridReader, TableContext ctx)
        {
            using (XmlReader sub = gridReader.ReadSubtree())
            {
                while (sub.Read())
                {
                    if (sub.NodeType == XmlNodeType.Element && sub.NamespaceURI == WNs && sub.LocalName == "gridCol")
                    {
                        float w;
                        if (TryParseTwips(sub.GetAttribute("w", WNs), out w) && w > 0f)
                        {
                            ctx.GridWidthsPt.Add(w);
                        }
                    }
                }
            }
        }

        private static TableRowData ReadTableRow(XmlReader trReader, StyleCatalog styles, StyleInfo tableStyle)
        {
            TableRowData row = new TableRowData();
            int trDepth = trReader.Depth;

            while (trReader.Read())
            {
                if (trReader.NodeType == XmlNodeType.EndElement
                    && trReader.Depth == trDepth
                    && trReader.LocalName == "tr")
                {
                    break;
                }

                if (trReader.NodeType != XmlNodeType.Element || trReader.NamespaceURI != WNs)
                {
                    continue;
                }

                if (trReader.Depth == trDepth + 1)
                {
                    if (trReader.LocalName == "trPr")
                    {
                        using (XmlReader sub = trReader.ReadSubtree())
                        {
                            while (sub.Read())
                            {
                                if (sub.NodeType == XmlNodeType.Element && sub.NamespaceURI == WNs && sub.LocalName == "tblHeader")
                                {
                                    row.IsHeader = true;
                                }
                            }
                        }
                    }
                    else if (trReader.LocalName == "tc")
                    {
                        TableCellData cell = ReadTableCell(trReader, styles, tableStyle);
                        row.Cells.Add(cell);
                    }
                }
            }

            return row;
        }

        private static TableCellData ReadTableCell(XmlReader tcReader, StyleCatalog styles, StyleInfo tableStyle)
        {
            TableCellData cell = new TableCellData();
            cell.GridSpan = 1;
            cell.Align = (tableStyle != null && tableStyle.HasAlign) ? tableStyle.Align : TextAlign.Left;
            cell.FontSize = (tableStyle != null && tableStyle.FontSize > 0f) ? tableStyle.FontSize : 8.5f;
            if (cell.FontSize > 9.5f) cell.FontSize = 8.5f;

            StringBuilder sb = new StringBuilder();
            int tcDepth = tcReader.Depth;

            while (tcReader.Read())
            {
                if (tcReader.NodeType == XmlNodeType.EndElement
                    && tcReader.Depth == tcDepth
                    && tcReader.LocalName == "tc")
                {
                    break;
                }

                if (tcReader.NodeType != XmlNodeType.Element || tcReader.NamespaceURI != WNs)
                {
                    continue;
                }

                if (tcReader.Depth == tcDepth + 1)
                {
                    if (tcReader.LocalName == "tcPr")
                    {
                        using (XmlReader sub = tcReader.ReadSubtree())
                        {
                            while (sub.Read())
                            {
                                if (sub.NodeType != XmlNodeType.Element || sub.NamespaceURI != WNs)
                                {
                                    continue;
                                }

                                string ln = sub.LocalName;
                                if (ln == "tcW")
                                {
                                    string t = sub.GetAttribute("type", WNs);
                                    int val;
                                    if (int.TryParse(sub.GetAttribute("w", WNs), NumberStyles.Integer, CultureInfo.InvariantCulture, out val) && val > 0)
                                    {
                                        if (t == "pct") cell.WidthPct = val / 5000.0f;
                                        else if (t == "dxa") cell.WidthPt = val / 20.0f;
                                    }
                                }
                                else if (ln == "gridSpan")
                                {
                                    int span;
                                    if (int.TryParse(sub.GetAttribute("val", WNs), NumberStyles.Integer, CultureInfo.InvariantCulture, out span) && span > 1)
                                    {
                                        cell.GridSpan = span;
                                    }
                                }
                                else if (ln == "shd")
                                {
                                    string fill = sub.GetAttribute("fill", WNs);
                                    if (!string.IsNullOrEmpty(fill) && !string.Equals(fill, "auto", StringComparison.OrdinalIgnoreCase) && fill.Length == 6)
                                    {
                                        cell.FillHex = fill;
                                    }
                                }
                            }
                        }
                    }
                    else if (tcReader.LocalName == "p")
                    {
                        ParagraphData p = ReadParagraph(tcReader, styles, tableStyle);
                        if (sb.Length > 0) sb.Append('\n');
                        sb.Append(p.Text.Trim());
                        if (p.Bold) cell.Bold = true;
                        if (p.FontSize > 0f && p.FontSize <= 11f) cell.FontSize = Math.Min(cell.FontSize, p.FontSize);
                        if (p.Align != TextAlign.Left || (tableStyle != null && tableStyle.HasAlign))
                        {
                            cell.Align = p.Align;
                        }
                    }
                }
            }

            cell.Text = sb.ToString();
            return cell;
        }

        private static bool TryParseTwips(string val, out float pt)
        {
            pt = 0f;
            int raw;
            if (!string.IsNullOrEmpty(val) && int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out raw))
            {
                pt = raw / 20.0f;
                return true;
            }
            return false;
        }

        private static bool TryParseHalfPoints(string val, out float pt)
        {
            pt = 0f;
            int raw;
            if (!string.IsNullOrEmpty(val) && int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out raw) && raw > 0)
            {
                pt = raw / 2.0f;
                return true;
            }
            return false;
        }

        private static bool ParseOnOff(string val, bool defaultWhenMissing)
        {
            if (string.IsNullOrEmpty(val))
            {
                return defaultWhenMissing;
            }
            return !(val == "0" || string.Equals(val, "false", StringComparison.OrdinalIgnoreCase) || string.Equals(val, "off", StringComparison.OrdinalIgnoreCase));
        }

        private static TextAlign ParseAlign(string val)
        {
            if (string.Equals(val, "center", StringComparison.OrdinalIgnoreCase)) return TextAlign.Center;
            if (string.Equals(val, "right", StringComparison.OrdinalIgnoreCase) || string.Equals(val, "end", StringComparison.OrdinalIgnoreCase)) return TextAlign.Right;
            return TextAlign.Left;
        }

        private static bool IsMonospaceFont(string fontName)
        {
            if (string.IsNullOrEmpty(fontName)) return false;
            return fontName.IndexOf("Courier", StringComparison.OrdinalIgnoreCase) >= 0
                || fontName.IndexOf("Consolas", StringComparison.OrdinalIgnoreCase) >= 0
                || fontName.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private enum TextAlign
        {
            Left = 0,
            Center = 1,
            Right = 2
        }

        private sealed class StyleInfo
        {
            public string StyleId = string.Empty;
            public string Name = string.Empty;
            public string Type = string.Empty;
            public string BasedOn = string.Empty;
            public string FontName = string.Empty;
            public float FontSize;
            public bool Bold;
            public bool HasAlign;
            public TextAlign Align = TextAlign.Left;
            public bool HasBorders;

            public bool IsHeading
            {
                get
                {
                    return (!string.IsNullOrEmpty(Name) && Name.StartsWith("heading", StringComparison.OrdinalIgnoreCase))
                        || (!string.IsNullOrEmpty(StyleId) && StyleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase));
                }
            }
        }

        private sealed class StyleCatalog
        {
            public float DefaultFontSize = 10f;
            public string DefaultFontName = "Arial";
            public Dictionary<string, StyleInfo> Styles = new Dictionary<string, StyleInfo>(StringComparer.OrdinalIgnoreCase);

            public StyleInfo Resolve(string styleId)
            {
                if (string.IsNullOrEmpty(styleId))
                {
                    return null;
                }
                StyleInfo si;
                if (Styles.TryGetValue(styleId, out si))
                {
                    return si;
                }
                return null;
            }
        }

        private sealed class HeaderLine
        {
            public string Text = string.Empty;
            public TextAlign Align = TextAlign.Left;
            public bool HasPageNumber;
            public bool IsPageNumberBadge;
        }

        private sealed class SectionSpec
        {
            public float PageWidth = 595.28f;
            public float PageHeight = 841.89f;
            public float MarginTop = 56f;
            public float MarginBottom = 42f;
            public float MarginLeft = 42f;
            public float MarginRight = 36f;
            public float HeaderDistance = 24f;
            public float FooterDistance = 24f;
            public List<HeaderLine> HeaderLines = new List<HeaderLine>();
            public List<HeaderLine> FooterLines = new List<HeaderLine>();

            public float ContentWidth { get { return Math.Max(120f, PageWidth - MarginLeft - MarginRight); } }

            public static SectionSpec CreateDefault()
            {
                return new SectionSpec();
            }
        }

        private sealed class ParagraphData
        {
            public string StyleId = string.Empty;
            public string Text = string.Empty;
            public string RightTabText = string.Empty;
            public string LinkAnchor = string.Empty;
            public List<string> BookmarkNames;
            public bool HasRightDotTab;
            public TextAlign Align = TextAlign.Left;
            public float FontSize = 10f;
            public bool Bold;
            public bool IsMono;
            public bool IsHeading;
            public bool PageBreakBefore;
            public bool PageBreakAfter;
            public bool HasSectionBreak;
            public float SpaceBefore;
            public float SpaceAfter;
            public float IndentLeft;
        }

        private sealed class BookmarkTarget
        {
            public int PageNumber;
            public int PageObjId;
            public float PageHeight;
        }

        private sealed class DeferredTocLine
        {
            public string LeftText;
            public string FallbackPageText;
            public string LinkAnchor;
            public float LeftX;
            public float AvailW;
            public float BaselineY;
            public float FontSize;
            public bool Bold;
            public bool IsMono;
        }

        private sealed class DeferredTocPage
        {
            public int PageSlotIndex;
            public float PageWidth;
            public float PageHeight;
            public string BaseContent;
            public List<DeferredTocLine> TocLines;
        }

        private sealed class TableContext
        {
            public StyleInfo StyleInfo;
            public float WidthPct = 1.0f;
            public float WidthPt;
            public bool HasBorders = true;
            public List<float> GridWidthsPt = new List<float>();
            public int RowIndex;
        }

        private sealed class TableRowData
        {
            public bool IsHeader;
            public List<TableCellData> Cells = new List<TableCellData>();
        }

        private sealed class TableCellData
        {
            public string Text = string.Empty;
            public float WidthPct;
            public float WidthPt;
            public int GridSpan = 1;
            public TextAlign Align = TextAlign.Left;
            public float FontSize = 8.5f;
            public bool Bold;
            public string FillHex = string.Empty;
        }

        private sealed class LayoutEngine
        {
            public readonly StyleCatalog Styles;
            private readonly StreamingPdfWriter _pdf;
            private readonly List<SectionSpec> _sections;
            private readonly ConversionOptions _options;
            private readonly bool _ultraLight;

            private int _sectionIndex;
            private int _pageNumber;
            private bool _pageOpen;
            private float _cursorY;

            // 3-레이어 페이지 버퍼: 배경 음영 -> 격자선 -> 단일 BT..ET 텍스트 (Deflate 압축 극대화)
            private readonly StringBuilder _fillBuf = new StringBuilder(4096);
            private readonly StringBuilder _gridBuf = new StringBuilder(4096);
            private readonly StringBuilder _textBuf = new StringBuilder(16384);

            // 현재 페이지 텍스트 상태 추적 (중복 Tf / rg / BT..ET 제거 + 상대좌표 Td)
            private bool _textStarted;
            private float _textX;
            private float _textY;
            private string _curFont;
            private float _curFontSize;
            private string _curTextColor;

            // 현재 페이지 내 연속 표 블록 추적 (세로선을 페이지당 열 수만큼 1회만 그림)
            private bool _gridBlockActive;
            private float _gridBlockStartX;
            private float _gridBlockTopY;
            private float _gridBlockBottomY;
            private float _gridBlockTotalW;
            private float[] _gridBlockCols;

            // .docx 목차(TOC) 실제 PDF 페이지 번호 연동 + 클릭 링크(/Subtype /Link)용 북마크·지연 페이지
            private readonly List<string> _pendingBookmarks = new List<string>();
            private readonly List<string> _currentPageBookmarks = new List<string>();
            private readonly Dictionary<string, BookmarkTarget> _bookmarkTargets = new Dictionary<string, BookmarkTarget>(StringComparer.Ordinal);
            private readonly List<DeferredTocLine> _currentPageTocLines = new List<DeferredTocLine>();
            private readonly List<DeferredTocPage> _deferredTocPages = new List<DeferredTocPage>();

            public void RecordPendingBookmark(string name)
            {
                if (!string.IsNullOrEmpty(name))
                {
                    _pendingBookmarks.Add(name);
                }
            }

            public LayoutEngine(StreamingPdfWriter pdf, StyleCatalog styles, List<SectionSpec> sections, ConversionOptions options)
            {
                _pdf = pdf;
                Styles = styles;
                _sections = sections;
                _options = options;
                _ultraLight = (options != null && options.Preset == ConversionPreset.UltraLight);
                _sectionIndex = 0;
                _pageNumber = 0;
                _pageOpen = false;
            }

            private SectionSpec CurrentSection
            {
                get
                {
                    int idx = Math.Min(_sectionIndex, _sections.Count - 1);
                    return _sections[idx];
                }
            }

            public void AdvanceSection()
            {
                if (_pageOpen)
                {
                    FlushPage();
                }
                if (_sectionIndex + 1 < _sections.Count)
                {
                    _sectionIndex++;
                }
            }

            private void EnsurePage()
            {
                if (!_pageOpen)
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

                SectionSpec sec = CurrentSection;
                _pageNumber++;
                _pageOpen = true;

                _fillBuf.Length = 0;
                _gridBuf.Length = 0;
                _textBuf.Length = 0;
                _textStarted = false;
                _textX = 0f;
                _textY = 0f;
                _curFont = null;
                _curFontSize = 0f;
                _curTextColor = null;
                _gridBlockActive = false;
                _gridBlockCols = null;
                _currentPageBookmarks.Clear();
                _currentPageTocLines.Clear();
                if (_pendingBookmarks.Count > 0)
                {
                    _currentPageBookmarks.AddRange(_pendingBookmarks);
                    _pendingBookmarks.Clear();
                }

                float headerBottomY = sec.PageHeight - sec.MarginTop;

                // 머리글 출력
                if (sec.HeaderLines != null && sec.HeaderLines.Count > 0)
                {
                    float hy = sec.PageHeight - sec.HeaderDistance - 8f;
                    float headerFontSize = 8f;
                    float headerLineH = 10.2f;

                    for (int i = 0; i < sec.HeaderLines.Count; i++)
                    {
                        HeaderLine hl = sec.HeaderLines[i];
                        string rendered = hl.Text.Replace("{PAGE}", _pageNumber.ToString(CultureInfo.InvariantCulture));
                        if (string.IsNullOrEmpty(rendered))
                        {
                            continue;
                        }

                        if (hl.IsPageNumberBadge)
                        {
                            DrawTextLine(rendered, sec.MarginLeft, sec.ContentWidth, sec.PageHeight - sec.HeaderDistance - 8f, headerFontSize, false, false, TextAlign.Right, "0.25 g");
                        }
                        else
                        {
                            DrawTextLine(rendered, sec.MarginLeft, sec.ContentWidth, hy, headerFontSize, false, false, hl.Align, "0.25 g");
                            hy -= headerLineH;
                        }
                    }

                    // 머리글 하단 구분선
                    float ruleY = Math.Min(hy + 2f, sec.PageHeight - sec.MarginTop + 6f);
                    AppendNum(_gridBuf, sec.MarginLeft); _gridBuf.Append(' '); AppendNum(_gridBuf, ruleY); _gridBuf.Append(" m ");
                    AppendNum(_gridBuf, sec.MarginLeft + sec.ContentWidth); _gridBuf.Append(' '); AppendNum(_gridBuf, ruleY); _gridBuf.Append(" l\n");
                    headerBottomY = Math.Min(headerBottomY, ruleY - 8f);
                }

                // 바닥글 출력
                if (sec.FooterLines != null && sec.FooterLines.Count > 0)
                {
                    float fy = sec.FooterDistance + 4f;
                    for (int i = 0; i < sec.FooterLines.Count; i++)
                    {
                        HeaderLine fl = sec.FooterLines[i];
                        string rendered = fl.Text.Replace("{PAGE}", _pageNumber.ToString(CultureInfo.InvariantCulture));
                        if (!string.IsNullOrEmpty(rendered))
                        {
                            DrawTextLine(rendered, sec.MarginLeft, sec.ContentWidth, fy, 8f, false, false, fl.Align, "0.35 g");
                            fy += 10f;
                        }
                    }
                }

                _cursorY = headerBottomY;
            }

            private void FlushGridBlock()
            {
                if (!_gridBlockActive || _gridBlockCols == null)
                {
                    return;
                }

                float h = _gridBlockTopY - _gridBlockBottomY;
                if (h > 0.5f)
                {
                    // 외곽 테두리 1회 + 세로 열 구분선 열 수만큼 1회 관통 출력
                    AppendNum(_gridBuf, _gridBlockStartX); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, _gridBlockBottomY); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, _gridBlockTotalW); _gridBuf.Append(' ');
                    AppendNum(_gridBuf, h); _gridBuf.Append(" re\n");

                    float vx = _gridBlockStartX;
                    for (int c = 0; c < _gridBlockCols.Length - 1; c++)
                    {
                        vx += _gridBlockCols[c];
                        AppendNum(_gridBuf, vx); _gridBuf.Append(' '); AppendNum(_gridBuf, _gridBlockBottomY); _gridBuf.Append(" m ");
                        AppendNum(_gridBuf, vx); _gridBuf.Append(' '); AppendNum(_gridBuf, _gridBlockTopY); _gridBuf.Append(" l\n");
                    }
                }

                _gridBlockActive = false;
                _gridBlockCols = null;
            }

            private static bool SameColLayout(float[] a, float[] b)
            {
                if (a == null || b == null || a.Length != b.Length)
                {
                    return false;
                }
                for (int i = 0; i < a.Length; i++)
                {
                    if (Math.Abs(a[i] - b[i]) > 0.3f)
                    {
                        return false;
                    }
                }
                return true;
            }

            private void FlushPage()
            {
                if (!_pageOpen)
                {
                    return;
                }

                FlushGridBlock();

                StringBuilder combined = new StringBuilder(_fillBuf.Length + _gridBuf.Length + _textBuf.Length + 64);
                if (_fillBuf.Length > 0)
                {
                    combined.Append(_fillBuf);
                }
                if (_gridBuf.Length > 0)
                {
                    combined.Append("0.74 G 0.4 w\n");
                    combined.Append(_gridBuf);
                    combined.Append("S\n");
                }
                if (_textBuf.Length > 0)
                {
                    combined.Append(_textBuf);
                    if (_textStarted)
                    {
                        combined.Append("ET\n");
                    }
                }

                SectionSpec sec = CurrentSection;
                if (_currentPageTocLines.Count > 0)
                {
                    // 목차 페이지는 본문 북마크의 실제 PDF 페이지 번호·객체 ID 확보 후 최종 기록
                    int slotIdx = _pdf.ReservePageSlot();
                    DeferredTocPage dp = new DeferredTocPage();
                    dp.PageSlotIndex = slotIdx;
                    dp.PageWidth = sec.PageWidth;
                    dp.PageHeight = sec.PageHeight;
                    dp.BaseContent = combined.ToString();
                    dp.TocLines = new List<DeferredTocLine>(_currentPageTocLines);
                    _deferredTocPages.Add(dp);
                }
                else
                {
                    int pageObjId = _pdf.AddPage(sec.PageWidth, sec.PageHeight, combined.ToString());
                    if (_currentPageBookmarks.Count > 0)
                    {
                        BookmarkTarget target = new BookmarkTarget();
                        target.PageNumber = _pageNumber;
                        target.PageObjId = pageObjId;
                        target.PageHeight = sec.PageHeight;
                        for (int b = 0; b < _currentPageBookmarks.Count; b++)
                        {
                            if (!_bookmarkTargets.ContainsKey(_currentPageBookmarks[b]))
                            {
                                _bookmarkTargets[_currentPageBookmarks[b]] = target;
                            }
                        }
                    }
                }

                _fillBuf.Length = 0;
                _gridBuf.Length = 0;
                _textBuf.Length = 0;
                _textStarted = false;
                _currentPageBookmarks.Clear();
                _currentPageTocLines.Clear();
                _pageOpen = false;
            }

            public void RenderParagraph(ParagraphData p)
            {
                FlushGridBlock();

                if (p.PageBreakBefore && _pageOpen)
                {
                    FlushPage();
                }

                EnsurePage();
                SectionSpec sec = CurrentSection;

                if (p.BookmarkNames != null && p.BookmarkNames.Count > 0)
                {
                    for (int b = 0; b < p.BookmarkNames.Count; b++)
                    {
                        _currentPageBookmarks.Add(p.BookmarkNames[b]);
                    }
                }

                if (p.SpaceBefore > 0f)
                {
                    _cursorY -= Math.Min(24f, p.SpaceBefore);
                }

                if (p.IsHeading && _options != null && _options.IncludeBookmarks && !string.IsNullOrEmpty(p.Text))
                {
                    _pdf.RecordBookmark(p.Text.Trim(), _pageNumber);
                }

                float fontSize = p.FontSize;
                float lineHeight = fontSize * 1.28f;
                float leftX = sec.MarginLeft + Math.Min(p.IndentLeft, sec.ContentWidth * 0.4f);
                float availW = Math.Max(60f, sec.ContentWidth - (leftX - sec.MarginLeft));

                if (p.HasRightDotTab && !string.IsNullOrEmpty(p.Text))
                {
                    if (_cursorY - lineHeight < sec.MarginBottom)
                    {
                        StartNewPage();
                        sec = CurrentSection;
                    }

                    float baselineY = _cursorY - fontSize;
                    if (!string.IsNullOrEmpty(p.LinkAnchor))
                    {
                        DeferredTocLine tocLine = new DeferredTocLine();
                        tocLine.LeftText = p.Text.TrimEnd();
                        tocLine.FallbackPageText = p.RightTabText;
                        tocLine.LinkAnchor = p.LinkAnchor;
                        tocLine.LeftX = leftX;
                        tocLine.AvailW = availW;
                        tocLine.BaselineY = baselineY;
                        tocLine.FontSize = fontSize;
                        tocLine.Bold = p.Bold;
                        tocLine.IsMono = p.IsMono;
                        _currentPageTocLines.Add(tocLine);
                    }
                    else
                    {
                        DrawDottedLeaderLine(p.Text.TrimEnd(), p.RightTabText, leftX, availW, baselineY, fontSize, p.Bold, p.IsMono);
                    }
                    _cursorY -= lineHeight;
                }
                else if (string.IsNullOrEmpty(p.Text))
                {
                    _cursorY -= lineHeight * 0.65f;
                    if (_cursorY < sec.MarginBottom + 10f)
                    {
                        FlushPage();
                    }
                }
                else
                {
                    List<string> wrapped = WrapText(p.Text, availW, fontSize, p.IsMono);
                    for (int i = 0; i < wrapped.Count; i++)
                    {
                        if (_cursorY - lineHeight < sec.MarginBottom)
                        {
                            StartNewPage();
                            sec = CurrentSection;
                        }

                        DrawTextLine(wrapped[i], leftX, availW, _cursorY - fontSize, fontSize, p.Bold, p.IsMono, p.Align, "0.08 g");
                        _cursorY -= lineHeight;
                    }
                }

                if (p.SpaceAfter > 0f)
                {
                    _cursorY -= Math.Min(18f, p.SpaceAfter);
                }

                if (p.PageBreakAfter && _pageOpen)
                {
                    FlushPage();
                }
            }

            public void BeginTable(TableContext ctx)
            {
                FlushGridBlock();
                EnsurePage();
                _cursorY -= 4f;
                ctx.RowIndex = 0;
            }

            public void EndTable()
            {
                FlushGridBlock();
                _cursorY -= 6f;
            }

            public void RenderTableRow(TableContext ctx, TableRowData row, List<TableRowData> headerRows)
            {
                EnsurePage();
                SectionSpec sec = CurrentSection;

                float tableW = ResolveTableWidth(ctx, sec.ContentWidth);
                float[] colWidths = ResolveRowCellWidths(ctx, row, tableW);

                float padX = 3.0f;
                float padY = 2.0f;
                List<List<string>> cellLines = new List<List<string>>(row.Cells.Count);
                float rowHeight = 0f;

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    TableCellData cell = row.Cells[c];
                    float innerW = Math.Max(12f, colWidths[c] - (padX * 2f));
                    List<string> lines = WrapText(cell.Text, innerW, cell.FontSize, false);
                    if (lines.Count == 0)
                    {
                        lines.Add(string.Empty);
                    }
                    cellLines.Add(lines);

                    float cellH = (lines.Count * (cell.FontSize * 1.24f)) + (padY * 2f);
                    if (cellH > rowHeight)
                    {
                        rowHeight = cellH;
                    }
                }

                if (rowHeight < 12f) rowHeight = 12f;

                // 페이지 하단 초과 시 새 페이지 생성 후 반복 표 헤더(<w:tblHeader/>) 자동 출력
                if (_cursorY - rowHeight < sec.MarginBottom)
                {
                    StartNewPage();
                    sec = CurrentSection;
                    if (!row.IsHeader && headerRows != null && headerRows.Count > 0)
                    {
                        for (int h = 0; h < headerRows.Count; h++)
                        {
                            DrawMeasuredTableRow(ctx, headerRows[h], sec.MarginLeft, ResolveTableWidth(ctx, sec.ContentWidth), true);
                        }
                    }
                }

                DrawRowPrimitives(ctx, row, colWidths, cellLines, sec.MarginLeft, rowHeight, padX, padY, row.IsHeader);
                ctx.RowIndex++;
            }

            private void DrawMeasuredTableRow(TableContext ctx, TableRowData row, float startX, float tableW, bool isHeader)
            {
                float[] colWidths = ResolveRowCellWidths(ctx, row, tableW);
                float padX = 3.0f;
                float padY = 2.0f;
                List<List<string>> cellLines = new List<List<string>>(row.Cells.Count);
                float rowHeight = 0f;

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    TableCellData cell = row.Cells[c];
                    float innerW = Math.Max(12f, colWidths[c] - (padX * 2f));
                    List<string> lines = WrapText(cell.Text, innerW, cell.FontSize, false);
                    if (lines.Count == 0) lines.Add(string.Empty);
                    cellLines.Add(lines);
                    float cellH = (lines.Count * (cell.FontSize * 1.24f)) + (padY * 2f);
                    if (cellH > rowHeight) rowHeight = cellH;
                }
                if (rowHeight < 12f) rowHeight = 12f;

                DrawRowPrimitives(ctx, row, colWidths, cellLines, startX, rowHeight, padX, padY, isHeader);
            }

            private void DrawRowPrimitives(
                TableContext ctx,
                TableRowData row,
                float[] colWidths,
                List<List<string>> cellLines,
                float startX,
                float rowHeight,
                float padX,
                float padY,
                bool isHeader)
            {
                float rowTop = _cursorY;
                float rowBottom = _cursorY - rowHeight;
                float totalW = 0f;
                for (int c = 0; c < colWidths.Length; c++) totalW += colWidths[c];

                // 1) 배경 음영 레이어 (행 단위 단일 사각형 우선)
                bool anyCustomFill = false;
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    if (!string.IsNullOrEmpty(row.Cells[c].FillHex))
                    {
                        anyCustomFill = true;
                        break;
                    }
                }

                if (anyCustomFill)
                {
                    float fx = startX;
                    for (int c = 0; c < row.Cells.Count; c++)
                    {
                        string rgb = HexToPdfRgb(row.Cells[c].FillHex);
                        if (rgb != null)
                        {
                            _fillBuf.Append(rgb).Append(" rg ");
                            AppendNum(_fillBuf, fx); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                            AppendNum(_fillBuf, colWidths[c]); _fillBuf.Append(' '); AppendNum(_fillBuf, rowHeight); _fillBuf.Append(" re f\n");
                        }
                        fx += colWidths[c];
                    }
                }
                else if (isHeader)
                {
                    _fillBuf.Append("0.91 0.94 0.97 rg ");
                    AppendNum(_fillBuf, startX); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                    AppendNum(_fillBuf, totalW); _fillBuf.Append(' '); AppendNum(_fillBuf, rowHeight); _fillBuf.Append(" re f\n");
                }
                else if (!_ultraLight && (ctx.RowIndex % 2) == 1)
                {
                    _fillBuf.Append("0.98 g ");
                    AppendNum(_fillBuf, startX); _fillBuf.Append(' '); AppendNum(_fillBuf, rowBottom); _fillBuf.Append(' ');
                    AppendNum(_fillBuf, totalW); _fillBuf.Append(' '); AppendNum(_fillBuf, rowHeight); _fillBuf.Append(" re f\n");
                }

                // 2) 표 격자 레이어 (세로선은 연속 블록 단위 1회 관통, 가로선만 행마다 1회)
                if (ctx.HasBorders)
                {
                    if (!_gridBlockActive
                        || Math.Abs(_gridBlockStartX - startX) > 0.3f
                        || Math.Abs(_gridBlockBottomY - rowTop) > 0.5f
                        || !SameColLayout(_gridBlockCols, colWidths))
                    {
                        FlushGridBlock();
                        _gridBlockActive = true;
                        _gridBlockStartX = startX;
                        _gridBlockTopY = rowTop;
                        _gridBlockBottomY = rowBottom;
                        _gridBlockTotalW = totalW;
                        _gridBlockCols = (float[])colWidths.Clone();
                    }
                    else
                    {
                        // 이전 행과 이어지는 내부 가로선 1개만 추가
                        AppendNum(_gridBuf, startX); _gridBuf.Append(' '); AppendNum(_gridBuf, rowTop); _gridBuf.Append(" m ");
                        AppendNum(_gridBuf, startX + totalW); _gridBuf.Append(' '); AppendNum(_gridBuf, rowTop); _gridBuf.Append(" l\n");
                        _gridBlockBottomY = rowBottom;
                    }
                }

                // 3) 텍스트 레이어 (페이지 단일 BT..ET + 상대좌표 Td)
                float x = startX;
                string cellColor = isHeader ? "0.05 0.12 0.22 rg" : "0.1 g";
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    TableCellData cell = row.Cells[c];
                    float cw = colWidths[c];
                    List<string> lines = cellLines[c];
                    float lineH = cell.FontSize * 1.24f;
                    float ty = rowTop - padY - cell.FontSize;

                    for (int li = 0; li < lines.Count; li++)
                    {
                        if (!string.IsNullOrEmpty(lines[li]))
                        {
                            DrawTextLine(
                                lines[li],
                                x + padX,
                                Math.Max(8f, cw - (padX * 2f)),
                                ty,
                                cell.FontSize,
                                cell.Bold || isHeader,
                                false,
                                isHeader ? TextAlign.Center : cell.Align,
                                cellColor);
                        }
                        ty -= lineH;
                    }
                    x += cw;
                }

                _cursorY = rowBottom;
            }

            private float ResolveTableWidth(TableContext ctx, float contentWidth)
            {
                if (ctx.WidthPt > 40f)
                {
                    return Math.Min(contentWidth, ctx.WidthPt);
                }
                if (ctx.WidthPct > 0.05f && ctx.WidthPct <= 1.0f)
                {
                    return contentWidth * ctx.WidthPct;
                }
                return contentWidth;
            }

            private float[] ResolveRowCellWidths(TableContext ctx, TableRowData row, float tableW)
            {
                int n = row.Cells.Count;
                float[] widths = new float[n];
                float sumPct = 0f;
                float sumPt = 0f;
                int hasPctCount = 0;
                int hasPtCount = 0;

                for (int i = 0; i < n; i++)
                {
                    if (row.Cells[i].WidthPct > 0f) { sumPct += row.Cells[i].WidthPct; hasPctCount++; }
                    if (row.Cells[i].WidthPt > 0f) { sumPt += row.Cells[i].WidthPt; hasPtCount++; }
                }

                if (hasPctCount == n && sumPct > 0.01f)
                {
                    for (int i = 0; i < n; i++)
                    {
                        widths[i] = tableW * (row.Cells[i].WidthPct / sumPct);
                    }
                    return widths;
                }

                if (hasPtCount == n && sumPt > 10f)
                {
                    float scale = (sumPt > tableW) ? (tableW / sumPt) : 1.0f;
                    for (int i = 0; i < n; i++)
                    {
                        widths[i] = row.Cells[i].WidthPt * scale;
                    }
                    return widths;
                }

                if (ctx.GridWidthsPt.Count > 0)
                {
                    float totalGrid = 0f;
                    for (int g = 0; g < ctx.GridWidthsPt.Count; g++) totalGrid += ctx.GridWidthsPt[g];
                    if (totalGrid > 10f)
                    {
                        int colIdx = 0;
                        float totalAssigned = 0f;
                        for (int i = 0; i < n; i++)
                        {
                            float w = 0f;
                            int span = Math.Max(1, row.Cells[i].GridSpan);
                            for (int s = 0; s < span && colIdx < ctx.GridWidthsPt.Count; s++, colIdx++)
                            {
                                w += ctx.GridWidthsPt[colIdx];
                            }
                            widths[i] = (w > 0f) ? (tableW * (w / totalGrid)) : (tableW / n);
                            totalAssigned += widths[i];
                        }
                        if (totalAssigned > 0f && Math.Abs(totalAssigned - tableW) > 1f)
                        {
                            float norm = tableW / totalAssigned;
                            for (int i = 0; i < n; i++) widths[i] *= norm;
                        }
                        return widths;
                    }
                }

                int totalSpan = 0;
                for (int i = 0; i < n; i++) totalSpan += Math.Max(1, row.Cells[i].GridSpan);
                for (int i = 0; i < n; i++)
                {
                    widths[i] = tableW * ((float)Math.Max(1, row.Cells[i].GridSpan) / (float)totalSpan);
                }
                return widths;
            }

            public void FinishDocument()
            {
                if (_pageOpen)
                {
                    FlushPage();
                }
                else if (_pageNumber == 0)
                {
                    StartNewPage();
                    FlushPage();
                }

                // 지연 보관된 목차 페이지에 실제 PDF 페이지 번호·점선 리더·클릭 링크(/Link) 최종 기록
                for (int i = 0; i < _deferredTocPages.Count; i++)
                {
                    DeferredTocPage dp = _deferredTocPages[i];
                    _textBuf.Length = 0;
                    _textStarted = false;
                    _textX = 0f;
                    _textY = 0f;
                    _curFont = null;
                    _curFontSize = 0f;
                    _curTextColor = null;

                    List<PdfLinkAnnot> links = new List<PdfLinkAnnot>();
                    for (int k = 0; k < dp.TocLines.Count; k++)
                    {
                        DeferredTocLine line = dp.TocLines[k];
                        string pageText = line.FallbackPageText;
                        BookmarkTarget target;
                        if (!string.IsNullOrEmpty(line.LinkAnchor) && _bookmarkTargets.TryGetValue(line.LinkAnchor, out target))
                        {
                            pageText = target.PageNumber.ToString(CultureInfo.InvariantCulture);

                            PdfLinkAnnot annot = new PdfLinkAnnot();
                            annot.X1 = line.LeftX;
                            annot.Y1 = line.BaselineY - 2.5f;
                            annot.X2 = line.LeftX + line.AvailW;
                            annot.Y2 = line.BaselineY + line.FontSize + 1.5f;
                            annot.TargetPageObjId = target.PageObjId;
                            annot.TargetPageHeight = target.PageHeight;
                            links.Add(annot);

                            if (_options != null && _options.IncludeBookmarks)
                            {
                                _pdf.RecordBookmarkToPageObj(line.LeftText, target.PageObjId, target.PageHeight);
                            }
                        }

                        DrawDottedLeaderLine(line.LeftText, pageText, line.LeftX, line.AvailW, line.BaselineY, line.FontSize, line.Bold, line.IsMono);
                    }

                    if (_textStarted)
                    {
                        _textBuf.Append("ET\n");
                        _textStarted = false;
                    }

                    string finalContent = dp.BaseContent + _textBuf.ToString();
                    _pdf.CommitReservedPage(dp.PageSlotIndex, dp.PageWidth, dp.PageHeight, finalContent, links);
                }

                _deferredTocPages.Clear();
            }

            private void DrawDottedLeaderLine(string leftText, string rightText, float leftX, float availW, float baselineY, float fontSize, bool bold, bool mono)
            {
                float rightW = string.IsNullOrEmpty(rightText) ? 0f : MeasureTextWidth(rightText, fontSize, false);
                float maxLeftW = Math.Max(40f, availW - rightW - 14f);
                string trimmedLeft = leftText;
                if (MeasureTextWidth(trimmedLeft, fontSize, mono) > maxLeftW)
                {
                    int cut = trimmedLeft.Length;
                    while (cut > 4 && MeasureTextWidth(trimmedLeft.Substring(0, cut), fontSize, mono) > maxLeftW)
                    {
                        cut--;
                    }
                    trimmedLeft = trimmedLeft.Substring(0, cut);
                }

                DrawTextLine(trimmedLeft, leftX, maxLeftW, baselineY, fontSize, bold, mono, TextAlign.Left, "0.08 g");

                if (!string.IsNullOrEmpty(rightText))
                {
                    float leftW = MeasureTextWidth(trimmedLeft, fontSize, mono);
                    float dotStartX = leftX + leftW + 4f;
                    float dotEndX = leftX + availW - rightW - 4f;
                    float dotW = MeasureCharWidth('.', fontSize, false);
                    if (dotEndX - dotStartX > dotW * 2f)
                    {
                        int dotCount = (int)((dotEndX - dotStartX) / dotW);
                        if (dotCount > 220) dotCount = 220;
                        if (dotCount >= 2)
                        {
                            DrawTextLine(new string('.', dotCount), dotStartX, dotEndX - dotStartX, baselineY, fontSize, false, false, TextAlign.Left, "0.35 g");
                        }
                    }

                    DrawTextLine(rightText, leftX, availW, baselineY, fontSize, bold, false, TextAlign.Right, "0.08 g");
                }
            }

            private void DrawTextLine(string text, float boxX, float boxW, float baselineY, float fontSize, bool bold, bool mono, TextAlign align, string colorCmd)
            {
                if (string.IsNullOrEmpty(text))
                {
                    return;
                }

                float textW = MeasureTextWidth(text, fontSize, mono);
                float drawX = boxX;
                if (align == TextAlign.Center)
                {
                    drawX = boxX + Math.Max(0f, (boxW - textW) * 0.5f);
                }
                else if (align == TextAlign.Right)
                {
                    drawX = boxX + Math.Max(0f, boxW - textW);
                }

                // 0.1pt 단위 반올림으로 좌표 누적 오차 방지 + 상대좌표 Td 반복 패턴 극대화
                float targetX = (float)Math.Round(drawX, 1);
                float targetY = (float)Math.Round(baselineY, 1);

                if (!_textStarted)
                {
                    _textBuf.Append("BT\n");
                    _textStarted = true;
                    _textX = 0f;
                    _textY = 0f;
                }

                if (_curTextColor != colorCmd)
                {
                    _textBuf.Append(colorCmd).Append('\n');
                    _curTextColor = colorCmd;
                }

                float dx = (float)Math.Round(targetX - _textX, 1);
                float dy = (float)Math.Round(targetY - _textY, 1);
                AppendNum(_textBuf, dx); _textBuf.Append(' '); AppendNum(_textBuf, dy); _textBuf.Append(" Td ");
                _textX = targetX;
                _textY = targetY;

                string asciiFont = mono
                    ? (bold ? "/F4" : "/F3")
                    : (bold ? "/F2" : "/F1");

                // ASCII 구간은 Type1 폰트(/F1~/F4), 한글·비ASCII 구간은 내장 벡터 Type3 폰트(/K1~)로 출력
                int i = 0;
                while (i < text.Length)
                {
                    bool isNonAscii = text[i] > 0x7E || text[i] < 0x20;
                    int start = i;
                    while (i < text.Length && ((text[i] > 0x7E || text[i] < 0x20) == isNonAscii))
                    {
                        i++;
                    }

                    string seg = text.Substring(start, i - start);
                    if (!isNonAscii)
                    {
                        SetTextFontIfChanged(asciiFont, fontSize);
                        _textBuf.Append('(');
                        AppendPdfAsciiEscaped(_textBuf, seg);
                        _textBuf.Append(")Tj ");
                    }
                    else
                    {
                        AppendUnicodeVectorRuns(seg, fontSize);
                    }
                }

                _textBuf.Append('\n');
            }

            private void SetTextFontIfChanged(string fontName, float fontSize)
            {
                if (_curFont != fontName || Math.Abs(_curFontSize - fontSize) > 0.05f)
                {
                    _textBuf.Append(fontName).Append(' ');
                    AppendNum(_textBuf, fontSize);
                    _textBuf.Append(" Tf ");
                    _curFont = fontName;
                    _curFontSize = fontSize;
                }
            }

            private void AppendUnicodeVectorRuns(string seg, float fontSize)
            {
                const string hex = "0123456789ABCDEF";
                string activeFont = null;
                bool inHex = false;

                for (int i = 0; i < seg.Length; i++)
                {
                    char ch = seg[i];
                    if (ch < 0x20) ch = ' ';

                    string fontName;
                    byte code;
                    _pdf.RegisterUnicodeGlyph(ch, out fontName, out code);

                    if (fontName != activeFont)
                    {
                        if (inHex)
                        {
                            _textBuf.Append(">Tj ");
                            inHex = false;
                        }
                        SetTextFontIfChanged(fontName, fontSize);
                        _textBuf.Append('<');
                        activeFont = fontName;
                        inHex = true;
                    }

                    _textBuf.Append(hex[(code >> 4) & 0xF]);
                    _textBuf.Append(hex[code & 0xF]);
                }

                if (inHex)
                {
                    _textBuf.Append(">Tj ");
                }
            }

            private static void AppendPdfAsciiEscaped(StringBuilder sb, string s)
            {
                for (int i = 0; i < s.Length; i++)
                {
                    char ch = s[i];
                    if (ch == '\\' || ch == '(' || ch == ')')
                    {
                        sb.Append('\\');
                    }
                    sb.Append(ch);
                }
            }

            private static void AppendNum(StringBuilder sb, float v)
            {
                sb.Append(v.ToString("0.#", CultureInfo.InvariantCulture));
            }

            private static float MeasureCharWidth(char ch, float fontSize, bool mono)
            {
                if (ch > 0x7E)
                {
                    return fontSize * 0.96f;
                }
                if (mono)
                {
                    return fontSize * 0.60f;
                }
                if (ch == ' ' || ch == '.' || ch == ',' || ch == ':' || ch == ';' || ch == '!' || ch == '|' || ch == 'i' || ch == 'l' || ch == 'I')
                {
                    return fontSize * 0.28f;
                }
                if (ch == 'W' || ch == 'M' || ch == '@' || ch == '%')
                {
                    return fontSize * 0.82f;
                }
                if (ch >= 'A' && ch <= 'Z')
                {
                    return fontSize * 0.66f;
                }
                return fontSize * 0.53f;
            }

            private static float MeasureTextWidth(string text, float fontSize, bool mono)
            {
                float w = 0f;
                for (int i = 0; i < text.Length; i++)
                {
                    w += MeasureCharWidth(text[i], fontSize, mono);
                }
                return w;
            }

            private static List<string> WrapText(string text, float maxWidth, float fontSize, bool mono)
            {
                List<string> lines = new List<string>();
                if (string.IsNullOrEmpty(text))
                {
                    return lines;
                }

                string[] hardLines = text.Split('\n');
                for (int h = 0; h < hardLines.Length; h++)
                {
                    string src = hardLines[h].Replace("\r", string.Empty);
                    if (src.Length == 0)
                    {
                        lines.Add(string.Empty);
                        continue;
                    }

                    int start = 0;
                    while (start < src.Length)
                    {
                        float w = 0f;
                        int lastSpace = -1;
                        int idx = start;

                        while (idx < src.Length)
                        {
                            char c = src[idx];
                            float cw = MeasureCharWidth(c, fontSize, mono);
                            if (w + cw > maxWidth && idx > start)
                            {
                                break;
                            }
                            if (c == ' ')
                            {
                                lastSpace = idx;
                            }
                            w += cw;
                            idx++;
                        }

                        if (idx >= src.Length)
                        {
                            lines.Add(src.Substring(start));
                            break;
                        }

                        int cut = (lastSpace > start && !mono) ? lastSpace : idx;
                        lines.Add(src.Substring(start, cut - start));
                        start = (cut == lastSpace) ? (cut + 1) : cut;
                    }
                }

                return lines;
            }

            private static string HexToPdfRgb(string hex6)
            {
                try
                {
                    int r = int.Parse(hex6.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                    int g = int.Parse(hex6.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                    int b = int.Parse(hex6.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                    if (r > 252 && g > 252 && b > 252) return null;
                    return (r / 255.0f).ToString("0.##", CultureInfo.InvariantCulture) + " "
                        + (g / 255.0f).ToString("0.##", CultureInfo.InvariantCulture) + " "
                        + (b / 255.0f).ToString("0.##", CultureInfo.InvariantCulture);
                }
                catch
                {
                    return null;
                }
            }
        }

        internal sealed class BookmarkEntry
        {
            public string Title;
            public int PageIndex;
            public int TargetPageObjId;
            public float TargetPageHeight;
        }

        internal sealed class PdfLinkAnnot
        {
            public float X1;
            public float Y1;
            public float X2;
            public float Y2;
            public int TargetPageObjId;
            public float TargetPageHeight;
        }

        private sealed class GlyphRef
        {
            public int BankIndex;
            public byte Code;
        }

        private sealed class UnicodeFontBank
        {
            public string ResourceName;
            public int FontObjId;
            public readonly List<char> Chars = new List<char>();
            public readonly List<int> Widths = new List<int>();
            public readonly List<int> CharProcObjIds = new List<int>();
        }

        internal sealed class StreamingPdfWriter : IDisposable
        {
            private readonly FileStream _fs;
            private readonly List<long> _offsets = new List<long>();
            private readonly List<int> _pageObjIds = new List<int>();
            private readonly List<BookmarkEntry> _bookmarks = new List<BookmarkEntry>();
            private readonly bool _enableBookmarks;
            private readonly CompressionLevel _compressionLevel;

            private readonly Dictionary<char, GlyphRef> _glyphMap = new Dictionary<char, GlyphRef>();
            private readonly List<UnicodeFontBank> _unicodeBanks = new List<UnicodeFontBank>();
            private FontFamily _unicodeFontFamily;

            private readonly int _catalogId = 1;
            private readonly int _pagesId = 2;
            private readonly int _sharedResId = 3;
            private readonly int _font1Id = 4;
            private readonly int _font2Id = 5;
            private readonly int _font3Id = 6;
            private readonly int _font4Id = 7;
            private int _nextObjId = 8;
            private bool _finished;

            public StreamingPdfWriter(string outputPath, bool enableBookmarks, bool useOptimalCompression)
            {
                _enableBookmarks = enableBookmarks;
                _compressionLevel = useOptimalCompression ? CompressionLevel.Optimal : CompressionLevel.Fastest;
                _fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None, 65536);

                try
                {
                    _unicodeFontFamily = new FontFamily("Malgun Gothic");
                }
                catch
                {
                    _unicodeFontFamily = FontFamily.GenericSansSerif;
                }

                // 인덱스 0(자유 객체) + 예약 ID 1..7 슬롯 확보
                for (int i = 0; i < 8; i++)
                {
                    _offsets.Add(0);
                }

                // PDF 1.4 헤더 + 바이너리 마커
                byte[] pdfHeader = new byte[] { 0x25, 0x50, 0x44, 0x46, 0x2D, 0x31, 0x2E, 0x34, 0x0A, 0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A };
                _fs.Write(pdfHeader, 0, pdfHeader.Length);

                // 표준 Type1 폰트 4종
                WriteObject(_font1Id, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
                WriteObject(_font2Id, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>");
                WriteObject(_font3Id, "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>");
                WriteObject(_font4Id, "<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold /Encoding /WinAnsiEncoding >>");
            }

            public void RegisterUnicodeGlyph(char ch, out string fontName, out byte code)
            {
                GlyphRef existing;
                if (_glyphMap.TryGetValue(ch, out existing))
                {
                    fontName = _unicodeBanks[existing.BankIndex].ResourceName;
                    code = existing.Code;
                    return;
                }

                UnicodeFontBank bank = null;
                int bankIdx = _unicodeBanks.Count - 1;
                if (bankIdx >= 0 && _unicodeBanks[bankIdx].Chars.Count < 250)
                {
                    bank = _unicodeBanks[bankIdx];
                }
                else
                {
                    bank = new UnicodeFontBank();
                    bankIdx = _unicodeBanks.Count;
                    bank.ResourceName = "/K" + (bankIdx + 1).ToString(CultureInfo.InvariantCulture);
                    bank.FontObjId = AllocObjId();
                    _unicodeBanks.Add(bank);
                }

                byte newCode = (byte)(bank.Chars.Count + 1);
                int advanceWidth;
                string charProcStream = BuildVectorGlyphStream(ch, out advanceWidth);
                byte[] procBytes = ZlibCompress(Encoding.ASCII.GetBytes(charProcStream));
                int procObjId = AllocObjId();
                WriteStreamObject(procObjId, procBytes);

                bank.Chars.Add(ch);
                bank.Widths.Add(advanceWidth);
                bank.CharProcObjIds.Add(procObjId);

                GlyphRef gr = new GlyphRef();
                gr.BankIndex = bankIdx;
                gr.Code = newCode;
                _glyphMap[ch] = gr;

                fontName = bank.ResourceName;
                code = newCode;
            }

            private string BuildVectorGlyphStream(char ch, out int advanceWidth)
            {
                // 1000-unit PDF EM 좌표계 기준 GDI+ GraphicsPath 벡터 윤곽선 추출
                const float emSize = 1000f;
                int defaultAdvance = (ch > 0x7E) ? 940 : 550;
                advanceWidth = defaultAdvance;

                StringBuilder sb = new StringBuilder(512);
                try
                {
                    using (GraphicsPath path = new GraphicsPath())
                    using (StringFormat sf = new StringFormat(StringFormat.GenericTypographic))
                    {
                        sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces | StringFormatFlags.NoClip;
                        path.AddString(ch.ToString(), _unicodeFontFamily, (int)FontStyle.Regular, emSize, new PointF(0f, 0f), sf);

                        if (path.PointCount == 0)
                        {
                            return defaultAdvance.ToString(CultureInfo.InvariantCulture) + " 0 d0\n";
                        }

                        RectangleF bounds = path.GetBounds();
                        float ascent = emSize * 0.82f;
                        int measured = (int)Math.Round(bounds.Right + (emSize * 0.08f));
                        if (measured > 200 && measured < 1300)
                        {
                            advanceWidth = Math.Max(defaultAdvance, measured);
                        }

                        sb.Append(advanceWidth.ToString(CultureInfo.InvariantCulture)).Append(" 0 d0\n");

                        PointF[] pts = path.PathPoints;
                        byte[] types = path.PathTypes;
                        int i = 0;
                        while (i < pts.Length)
                        {
                            byte ptType = (byte)(types[i] & 0x07);
                            bool close = (types[i] & 0x80) != 0;

                            if (ptType == 0) // Start
                            {
                                AppendGlyphPt(sb, pts[i].X, ascent - pts[i].Y);
                                sb.Append(" m ");
                                i++;
                            }
                            else if (ptType == 1) // Line
                            {
                                AppendGlyphPt(sb, pts[i].X, ascent - pts[i].Y);
                                sb.Append(" l ");
                                if (close) sb.Append("h ");
                                i++;
                            }
                            else if (ptType == 3 && i + 2 < pts.Length) // Cubic Bezier
                            {
                                bool closeEnd = (types[i + 2] & 0x80) != 0;
                                AppendGlyphPt(sb, pts[i].X, ascent - pts[i].Y); sb.Append(' ');
                                AppendGlyphPt(sb, pts[i + 1].X, ascent - pts[i + 1].Y); sb.Append(' ');
                                AppendGlyphPt(sb, pts[i + 2].X, ascent - pts[i + 2].Y); sb.Append(" c ");
                                if (closeEnd) sb.Append("h ");
                                i += 3;
                            }
                            else
                            {
                                i++;
                            }
                        }

                        sb.Append("f*\n");
                        return sb.ToString();
                    }
                }
                catch
                {
                    return defaultAdvance.ToString(CultureInfo.InvariantCulture) + " 0 d0\n";
                }
            }

            private static void AppendGlyphPt(StringBuilder sb, float x, float y)
            {
                sb.Append(((int)Math.Round(x)).ToString(CultureInfo.InvariantCulture));
                sb.Append(' ');
                sb.Append(((int)Math.Round(y)).ToString(CultureInfo.InvariantCulture));
            }

            public void RecordBookmark(string title, int oneBasedPage)
            {
                if (!_enableBookmarks || string.IsNullOrEmpty(title) || _bookmarks.Count >= 500)
                {
                    return;
                }
                BookmarkEntry bm = new BookmarkEntry();
                bm.Title = title.Length > 100 ? title.Substring(0, 100) : title;
                bm.PageIndex = Math.Max(0, oneBasedPage - 1);
                bm.TargetPageObjId = 0;
                bm.TargetPageHeight = 800f;
                _bookmarks.Add(bm);
            }

            public void RecordBookmarkToPageObj(string title, int pageObjId, float pageHeight)
            {
                if (!_enableBookmarks || string.IsNullOrEmpty(title) || pageObjId <= 0 || _bookmarks.Count >= 500)
                {
                    return;
                }
                BookmarkEntry bm = new BookmarkEntry();
                bm.Title = title.Length > 120 ? title.Substring(0, 120) : title;
                bm.PageIndex = -1;
                bm.TargetPageObjId = pageObjId;
                bm.TargetPageHeight = pageHeight;
                _bookmarks.Add(bm);
            }

            public int ReservePageSlot()
            {
                int slot = _pageObjIds.Count;
                _pageObjIds.Add(0);
                return slot;
            }

            public int CommitReservedPage(int slotIndex, float widthPt, float heightPt, string content, List<PdfLinkAnnot> links)
            {
                int pageId = WritePageObject(widthPt, heightPt, content, links);
                _pageObjIds[slotIndex] = pageId;
                return pageId;
            }

            public int AddPage(float widthPt, float heightPt, string content)
            {
                return AddPage(widthPt, heightPt, content, null, -1);
            }

            // insertAtIndex >= 0 이면 /Pages /Kids 의 지정 위치(예: 0번 앞쪽 목차)에 삽입
            public int AddPage(float widthPt, float heightPt, string content, List<PdfLinkAnnot> links, int insertAtIndex)
            {
                int pageId = WritePageObject(widthPt, heightPt, content, links);

                if (insertAtIndex >= 0 && insertAtIndex <= _pageObjIds.Count)
                {
                    _pageObjIds.Insert(insertAtIndex, pageId);
                }
                else
                {
                    _pageObjIds.Add(pageId);
                }

                return pageId;
            }

            private int WritePageObject(float widthPt, float heightPt, string content, List<PdfLinkAnnot> links)
            {
                byte[] raw = Encoding.ASCII.GetBytes(content);
                byte[] compressed = ZlibCompress(raw);

                int contentId = AllocObjId();
                WriteStreamObject(contentId, compressed);

                string annotsPart = string.Empty;
                if (links != null && links.Count > 0)
                {
                    StringBuilder ab = new StringBuilder();
                    ab.Append(" /Annots [ ");
                    for (int i = 0; i < links.Count; i++)
                    {
                        PdfLinkAnnot lnk = links[i];
                        if (lnk.TargetPageObjId <= 0)
                        {
                            continue;
                        }
                        int annotId = AllocObjId();
                        string annotBody = string.Format(
                            CultureInfo.InvariantCulture,
                            "<< /Type /Annot /Subtype /Link /Rect [ {0:0.#} {1:0.#} {2:0.#} {3:0.#} ] /Border [ 0 0 0 ] /Dest [ {4} 0 R /XYZ 0 {5:0.#} 0 ] >>",
                            lnk.X1, lnk.Y1, lnk.X2, lnk.Y2, lnk.TargetPageObjId, lnk.TargetPageHeight);
                        WriteObject(annotId, annotBody);
                        ab.Append(annotId.ToString(CultureInfo.InvariantCulture)).Append(" 0 R ");
                    }
                    ab.Append(']');
                    annotsPart = ab.ToString();
                }

                int pageId = AllocObjId();
                // 모든 페이지가 단일 공유 /Resources 객체를 참조해 페이지당 오버헤드 제거
                string pageDict = string.Format(
                    CultureInfo.InvariantCulture,
                    "<< /Type /Page /Parent {0} 0 R /MediaBox [ 0 0 {1:0.##} {2:0.##} ] /Resources {3} 0 R /Contents {4} 0 R{5} >>",
                    _pagesId, widthPt, heightPt, _sharedResId, contentId, annotsPart);
                WriteObject(pageId, pageDict);
                return pageId;
            }

            private int AllocObjId()
            {
                int id = _nextObjId++;
                while (_offsets.Count <= id)
                {
                    _offsets.Add(0);
                }
                return id;
            }

            private void WriteObject(int id, string body)
            {
                _offsets[id] = _fs.Position;
                WriteAscii(id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n" + body + "\nendobj\n");
            }

            private void WriteStreamObject(int id, byte[] compressedBytes)
            {
                _offsets[id] = _fs.Position;
                string header = id.ToString(CultureInfo.InvariantCulture)
                    + " 0 obj\n<< /Filter /FlateDecode /Length "
                    + compressedBytes.Length.ToString(CultureInfo.InvariantCulture)
                    + " >>\nstream\n";
                WriteAscii(header);
                _fs.Write(compressedBytes, 0, compressedBytes.Length);
                WriteAscii("\nendstream\nendobj\n");
            }

            private void WriteAscii(string s)
            {
                byte[] bytes = Encoding.ASCII.GetBytes(s);
                _fs.Write(bytes, 0, bytes.Length);
            }

            public void Dispose()
            {
                if (_finished)
                {
                    return;
                }
                _finished = true;

                try
                {
                    // 동적 수집된 한글/유니코드 Type3 벡터 폰트 객체 기록
                    for (int b = 0; b < _unicodeBanks.Count; b++)
                    {
                        WriteUnicodeFontBank(_unicodeBanks[b]);
                    }

                    // 공유 /Resources 객체 기록
                    StringBuilder fontRes = new StringBuilder();
                    fontRes.Append("<< /Font << /F1 ").Append(_font1Id).Append(" 0 R /F2 ").Append(_font2Id)
                        .Append(" 0 R /F3 ").Append(_font3Id).Append(" 0 R /F4 ").Append(_font4Id).Append(" 0 R");
                    for (int b = 0; b < _unicodeBanks.Count; b++)
                    {
                        fontRes.Append(' ').Append(_unicodeBanks[b].ResourceName).Append(' ')
                            .Append(_unicodeBanks[b].FontObjId.ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                    }
                    fontRes.Append(" >> >>");
                    WriteObject(_sharedResId, fontRes.ToString());

                    StringBuilder kids = new StringBuilder(_pageObjIds.Count * 8);
                    for (int i = 0; i < _pageObjIds.Count; i++)
                    {
                        if (i > 0) kids.Append(' ');
                        kids.Append(_pageObjIds[i].ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                    }

                    WriteObject(_pagesId, "<< /Type /Pages /Count " + _pageObjIds.Count.ToString(CultureInfo.InvariantCulture) + " /Kids [ " + kids.ToString() + " ] >>");

                    int outlinesId = 0;
                    if (_enableBookmarks && _bookmarks.Count > 0 && _pageObjIds.Count > 0)
                    {
                        outlinesId = WriteOutlines();
                    }

                    if (outlinesId > 0)
                    {
                        WriteObject(_catalogId, "<< /Type /Catalog /Pages " + _pagesId.ToString(CultureInfo.InvariantCulture) + " 0 R /Outlines " + outlinesId.ToString(CultureInfo.InvariantCulture) + " 0 R >>");
                    }
                    else
                    {
                        WriteObject(_catalogId, "<< /Type /Catalog /Pages " + _pagesId.ToString(CultureInfo.InvariantCulture) + " 0 R >>");
                    }

                    long xrefPos = _fs.Position;
                    int totalObjs = _nextObjId;
                    StringBuilder xref = new StringBuilder(totalObjs * 22);
                    xref.Append("xref\n0 ").Append(totalObjs.ToString(CultureInfo.InvariantCulture)).Append("\n");
                    xref.Append("0000000000 65535 f \n");
                    for (int i = 1; i < totalObjs; i++)
                    {
                        xref.Append(_offsets[i].ToString("0000000000", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
                    }
                    xref.Append("trailer\n<< /Size ").Append(totalObjs.ToString(CultureInfo.InvariantCulture));
                    xref.Append(" /Root ").Append(_catalogId.ToString(CultureInfo.InvariantCulture)).Append(" 0 R >>\n");
                    xref.Append("startxref\n").Append(xrefPos.ToString(CultureInfo.InvariantCulture)).Append("\n%%EOF\n");
                    WriteAscii(xref.ToString());
                    _fs.Flush();
                }
                finally
                {
                    if (_unicodeFontFamily != null)
                    {
                        _unicodeFontFamily.Dispose();
                        _unicodeFontFamily = null;
                    }
                    _fs.Dispose();
                }
            }

            private void WriteUnicodeFontBank(UnicodeFontBank bank)
            {
                int count = bank.Chars.Count;
                if (count == 0)
                {
                    return;
                }

                // /CharProcs 사전
                StringBuilder cp = new StringBuilder();
                cp.Append("<< ");
                for (int i = 0; i < count; i++)
                {
                    cp.Append("/g").Append((i + 1).ToString(CultureInfo.InvariantCulture)).Append(' ')
                        .Append(bank.CharProcObjIds[i].ToString(CultureInfo.InvariantCulture)).Append(" 0 R ");
                }
                cp.Append(">>");
                int charProcsId = AllocObjId();
                WriteObject(charProcsId, cp.ToString());

                // /Encoding Differences
                StringBuilder enc = new StringBuilder();
                enc.Append("<< /Type /Encoding /Differences [ 1 ");
                for (int i = 0; i < count; i++)
                {
                    enc.Append("/g").Append((i + 1).ToString(CultureInfo.InvariantCulture)).Append(' ');
                }
                enc.Append("] >>");
                int encId = AllocObjId();
                WriteObject(encId, enc.ToString());

                // /Widths 배열
                StringBuilder widths = new StringBuilder();
                widths.Append("[ ");
                for (int i = 0; i < count; i++)
                {
                    widths.Append(bank.Widths[i].ToString(CultureInfo.InvariantCulture)).Append(' ');
                }
                widths.Append(']');

                // /ToUnicode CMap (한글 검색·복사 지원)
                StringBuilder cmap = new StringBuilder();
                cmap.Append("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n");
                cmap.Append("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n");
                cmap.Append("/CMapName /OpenConvert-UCS def\n/CMapType 2 def\n");
                cmap.Append("1 begincodespacerange\n<01> <FF>\nendcodespacerange\n");

                int idx = 0;
                while (idx < count)
                {
                    int batch = Math.Min(100, count - idx);
                    cmap.Append(batch.ToString(CultureInfo.InvariantCulture)).Append(" beginbfchar\n");
                    for (int k = 0; k < batch; k++)
                    {
                        int code = idx + k + 1;
                        int u = bank.Chars[idx + k];
                        cmap.Append('<').Append(code.ToString("X2", CultureInfo.InvariantCulture))
                            .Append("> <").Append(u.ToString("X4", CultureInfo.InvariantCulture)).Append(">\n");
                    }
                    cmap.Append("endbfchar\n");
                    idx += batch;
                }
                cmap.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");

                int toUnicodeId = AllocObjId();
                WriteStreamObject(toUnicodeId, ZlibCompress(Encoding.ASCII.GetBytes(cmap.ToString())));

                string fontDict = string.Format(
                    CultureInfo.InvariantCulture,
                    "<< /Type /Font /Subtype /Type3 /FontBBox [ 0 -200 1100 1000 ] /FontMatrix [ 0.001 0 0 0.001 0 0 ] /CharProcs {0} 0 R /Encoding {1} 0 R /FirstChar 1 /LastChar {2} /Widths {3} /ToUnicode {4} 0 R >>",
                    charProcsId, encId, count, widths.ToString(), toUnicodeId);
                WriteObject(bank.FontObjId, fontDict);
            }

            private int WriteOutlines()
            {
                int rootId = AllocObjId();
                int count = _bookmarks.Count;
                int[] ids = new int[count];
                for (int i = 0; i < count; i++) ids[i] = AllocObjId();

                for (int i = 0; i < count; i++)
                {
                    int pageObjId;
                    float destY = 800f;
                    if (_bookmarks[i].TargetPageObjId > 0)
                    {
                        pageObjId = _bookmarks[i].TargetPageObjId;
                        destY = _bookmarks[i].TargetPageHeight;
                    }
                    else
                    {
                        int pageIdx = Math.Min(_bookmarks[i].PageIndex, _pageObjIds.Count - 1);
                        pageObjId = _pageObjIds[pageIdx];
                    }

                    StringBuilder sb = new StringBuilder();
                    sb.Append("<< /Title <FEFF");
                    AppendUtf16Hex(sb, _bookmarks[i].Title);
                    sb.Append("> /Parent ").Append(rootId.ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                    if (i > 0) sb.Append(" /Prev ").Append(ids[i - 1].ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                    if (i + 1 < count) sb.Append(" /Next ").Append(ids[i + 1].ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                    sb.Append(" /Dest [ ").Append(pageObjId.ToString(CultureInfo.InvariantCulture))
                        .Append(" 0 R /XYZ 0 ").Append(destY.ToString("0.#", CultureInfo.InvariantCulture)).Append(" 0 ] >>");
                    WriteObject(ids[i], sb.ToString());
                }

                WriteObject(
                    rootId,
                    "<< /Type /Outlines /First " + ids[0].ToString(CultureInfo.InvariantCulture)
                    + " 0 R /Last " + ids[count - 1].ToString(CultureInfo.InvariantCulture)
                    + " 0 R /Count " + count.ToString(CultureInfo.InvariantCulture) + " >>");
                return rootId;
            }

            private static void AppendUtf16Hex(StringBuilder sb, string s)
            {
                const string hex = "0123456789ABCDEF";
                for (int i = 0; i < s.Length; i++)
                {
                    int c = s[i];
                    sb.Append(hex[(c >> 12) & 0xF]);
                    sb.Append(hex[(c >> 8) & 0xF]);
                    sb.Append(hex[(c >> 4) & 0xF]);
                    sb.Append(hex[c & 0xF]);
                }
            }

            private byte[] ZlibCompress(byte[] raw)
            {
                using (MemoryStream ms = new MemoryStream(raw.Length / 2 + 16))
                {
                    // RFC 1950 zlib 헤더 (CMF=0x78, FLG=0x9C)
                    ms.WriteByte(0x78);
                    ms.WriteByte(0x9C);

                    using (DeflateStream ds = new DeflateStream(ms, _compressionLevel, true))
                    {
                        ds.Write(raw, 0, raw.Length);
                    }

                    uint adler = ComputeAdler32(raw);
                    ms.WriteByte((byte)((adler >> 24) & 0xFF));
                    ms.WriteByte((byte)((adler >> 16) & 0xFF));
                    ms.WriteByte((byte)((adler >> 8) & 0xFF));
                    ms.WriteByte((byte)(adler & 0xFF));
                    return ms.ToArray();
                }
            }

            private static uint ComputeAdler32(byte[] data)
            {
                const uint mod = 65521u;
                uint s1 = 1u;
                uint s2 = 0u;
                for (int i = 0; i < data.Length; i++)
                {
                    s1 = (s1 + data[i]) % mod;
                    s2 = (s2 + s1) % mod;
                }
                return (s2 << 16) | s1;
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;

namespace OpenConvert
{
    public enum ImageOutputMode
    {
        MergeSinglePdf = 0,
        PerImagePdf = 1
    }

    public enum ImagePaperMode
    {
        FitA4 = 0,
        OriginalSize = 1
    }

    public enum ImageOrientationMode
    {
        Auto = 0,
        Portrait = 1,
        Landscape = 2
    }

    public enum ImageMarginMode
    {
        None = 0,
        Normal = 1
    }

    public sealed class ImageToPdfOptions
    {
        public ImageOutputMode OutputMode = ImageOutputMode.MergeSinglePdf;
        public ImagePaperMode PaperMode = ImagePaperMode.FitA4;
        public ImageOrientationMode OrientationMode = ImageOrientationMode.Auto;
        public ImageMarginMode MarginMode = ImageMarginMode.Normal;
        public bool OverwriteExisting;
        public bool UseCustomOutputDir;
        public string CustomOutputDir = string.Empty;
        public string MergedBaseName = "이미지_병합";
    }

    public sealed class ImageBatchResult
    {
        public bool Success;
        public bool Stopped;
        public List<string> OutputPaths = new List<string>();
        public List<string> Errors = new List<string>();
        public long TotalInputBytes;
        public long TotalOutputBytes;
        public long ElapsedMs;
    }

    public static class ImagePdfEngine
    {
        private const float A4WidthPt = 595.28f;
        private const float A4HeightPt = 841.89f;
        private const float NormalMarginPt = 28.35f; // 10 mm
        private const int ExifOrientationId = 0x0112;

        public static ImageBatchResult ConvertImagesToPdf(
            IList<string> imagePaths,
            ImageToPdfOptions options,
            Func<bool> isCancelRequested,
            Action<int, int, string> onProgress)
        {
            ImageBatchResult res = new ImageBatchResult();
            Stopwatch sw = Stopwatch.StartNew();

            if (imagePaths == null || imagePaths.Count == 0)
            {
                res.Success = false;
                res.Errors.Add("변환할 이미지가 없습니다.");
                return res;
            }

            if (options == null)
            {
                options = new ImageToPdfOptions();
            }

            string batchTemp = Path.Combine(Path.GetTempPath(), "OpenConvert_" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(batchTemp);

                if (options.OutputMode == ImageOutputMode.MergeSinglePdf)
                {
                    string firstDir = Path.GetDirectoryName(imagePaths[0]);
                    string outDir = (options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
                        ? options.CustomOutputDir.Trim()
                        : firstDir;
                    if (!Directory.Exists(outDir))
                    {
                        Directory.CreateDirectory(outDir);
                    }

                    string baseName = string.IsNullOrEmpty(options.MergedBaseName)
                        ? Path.GetFileNameWithoutExtension(imagePaths[0]) + "_병합"
                        : options.MergedBaseName.Trim();

                    string tempPdf = Path.Combine(batchTemp, "merged.pdf");
                    int addedPages = 0;

                    using (JpegPdfWriter writer = new JpegPdfWriter(tempPdf))
                    {
                        for (int i = 0; i < imagePaths.Count; i++)
                        {
                            if (isCancelRequested != null && isCancelRequested())
                            {
                                res.Stopped = true;
                                return res;
                            }

                            string imgPath = imagePaths[i];
                            if (onProgress != null)
                            {
                                onProgress(i, imagePaths.Count, Path.GetFileName(imgPath));
                            }

                            try
                            {
                                res.TotalInputBytes += GetFileSizeSafe(imgPath);
                                int count = AppendImageFrames(writer, imgPath, options);
                                addedPages += count;
                            }
                            catch (Exception ex)
                            {
                                res.Errors.Add(Path.GetFileName(imgPath) + ": " + ex.Message);
                            }
                        }

                        if (addedPages > 0)
                        {
                            writer.Finish();
                        }
                    }

                    if (addedPages == 0 || !File.Exists(tempPdf))
                    {
                        res.Success = false;
                        if (res.Errors.Count == 0)
                        {
                            res.Errors.Add("PDF로 변환할 수 있는 유효한 이미지가 없습니다.");
                        }
                        return res;
                    }

                    string finalPdf = FileFilterHelper.ResolveOutputPath(outDir, baseName, ".pdf", options.OverwriteExisting);
                    File.Copy(tempPdf, finalPdf, true);
                    res.OutputPaths.Add(finalPdf);
                    res.TotalOutputBytes = GetFileSizeSafe(finalPdf);
                    res.Success = true;

                    if (onProgress != null)
                    {
                        onProgress(imagePaths.Count, imagePaths.Count, "완료");
                    }
                }
                else
                {
                    for (int i = 0; i < imagePaths.Count; i++)
                    {
                        if (isCancelRequested != null && isCancelRequested())
                        {
                            res.Stopped = true;
                            return res;
                        }

                        string imgPath = imagePaths[i];
                        if (onProgress != null)
                        {
                            onProgress(i, imagePaths.Count, Path.GetFileName(imgPath));
                        }

                        try
                        {
                            res.TotalInputBytes += GetFileSizeSafe(imgPath);
                            string outDir = (options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
                                ? options.CustomOutputDir.Trim()
                                : Path.GetDirectoryName(imgPath);
                            if (!Directory.Exists(outDir))
                            {
                                Directory.CreateDirectory(outDir);
                            }

                            string tempPdf = Path.Combine(batchTemp, "img_" + i.ToString(CultureInfo.InvariantCulture) + ".pdf");
                            int addedPages = 0;
                            using (JpegPdfWriter writer = new JpegPdfWriter(tempPdf))
                            {
                                addedPages = AppendImageFrames(writer, imgPath, options);
                                if (addedPages > 0)
                                {
                                    writer.Finish();
                                }
                            }

                            if (addedPages > 0 && File.Exists(tempPdf))
                            {
                                string baseName = Path.GetFileNameWithoutExtension(imgPath);
                                string finalPdf = FileFilterHelper.ResolveOutputPath(outDir, baseName, ".pdf", options.OverwriteExisting);
                                File.Copy(tempPdf, finalPdf, true);
                                res.OutputPaths.Add(finalPdf);
                                res.TotalOutputBytes += GetFileSizeSafe(finalPdf);
                            }
                            else
                            {
                                res.Errors.Add(Path.GetFileName(imgPath) + ": 이미지를 읽을 수 없습니다.");
                            }
                        }
                        catch (Exception ex)
                        {
                            res.Errors.Add(Path.GetFileName(imgPath) + ": " + ex.Message);
                        }
                    }

                    res.Success = (res.OutputPaths.Count > 0);
                    if (onProgress != null)
                    {
                        onProgress(imagePaths.Count, imagePaths.Count, "완료");
                    }
                }
            }
            finally
            {
                TryDeleteDirectory(batchTemp);
                sw.Stop();
                res.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return res;
        }

        private static int AppendImageFrames(JpegPdfWriter writer, string imagePath, ImageToPdfOptions options)
        {
            byte[] fileBytes = ReadAllBytesShared(imagePath);
            if (fileBytes == null || fileBytes.Length == 0)
            {
                throw new InvalidOperationException("파일을 읽을 수 없습니다.");
            }

            int added = 0;
            using (MemoryStream ms = new MemoryStream(fileBytes))
            using (Image img = Image.FromStream(ms, true, true))
            {
                int frameCount = 1;
                try
                {
                    frameCount = img.GetFrameCount(FrameDimension.Page);
                    if (frameCount < 1) frameCount = 1;
                }
                catch
                {
                    frameCount = 1;
                }

                string ext = Path.GetExtension(imagePath) ?? string.Empty;
                bool isJpegFile = string.Equals(ext, ".jpg", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(ext, ".jpeg", StringComparison.OrdinalIgnoreCase);

                for (int f = 0; f < frameCount; f++)
                {
                    if (frameCount > 1)
                    {
                        img.SelectActiveFrame(FrameDimension.Page, f);
                    }

                    bool rotated = ApplyExifOrientation(img);
                    int pixelW = img.Width;
                    int pixelH = img.Height;
                    if (pixelW <= 0 || pixelH <= 0)
                    {
                        continue;
                    }

                    float dpiX = img.HorizontalResolution;
                    float dpiY = img.VerticalResolution;
                    if (dpiX < 36f || dpiX > 1200f) dpiX = 96f;
                    if (dpiY < 36f || dpiY > 1200f) dpiY = 96f;

                    byte[] jpegBytes;
                    bool isGrayscale = false;

                    // 회전 없는 표준 베이스라인 RGB/Gray JPEG는 재인코딩 없이 원본 바이트 직결
                    int sofComponents;
                    if (frameCount == 1 && isJpegFile && !rotated && TryInspectBaselineJpeg(fileBytes, out sofComponents))
                    {
                        jpegBytes = fileBytes;
                        isGrayscale = (sofComponents == 1);
                    }
                    else
                    {
                        jpegBytes = EncodeImageToJpegBytes(img, 90L);
                    }

                    float pageW;
                    float pageH;
                    float drawX;
                    float drawY;
                    float drawW;
                    float drawH;
                    ComputePagePlacement(pixelW, pixelH, dpiX, dpiY, options, out pageW, out pageH, out drawX, out drawY, out drawW, out drawH);

                    writer.AddJpegPage(pageW, pageH, drawX, drawY, drawW, drawH, jpegBytes, pixelW, pixelH, isGrayscale);
                    added++;
                }
            }

            return added;
        }

        private static void ComputePagePlacement(
            int pixelW,
            int pixelH,
            float dpiX,
            float dpiY,
            ImageToPdfOptions options,
            out float pageW,
            out float pageH,
            out float drawX,
            out float drawY,
            out float drawW,
            out float drawH)
        {
            float margin = (options.MarginMode == ImageMarginMode.Normal) ? NormalMarginPt : 0f;

            if (options.PaperMode == ImagePaperMode.OriginalSize)
            {
                drawW = (float)pixelW * 72.0f / dpiX;
                drawH = (float)pixelH * 72.0f / dpiY;
                if (drawW < 36f) drawW = 36f;
                if (drawH < 36f) drawH = 36f;
                pageW = drawW + margin * 2f;
                pageH = drawH + margin * 2f;
                drawX = margin;
                drawY = margin;
                return;
            }

            bool landscape;
            if (options.OrientationMode == ImageOrientationMode.Landscape)
            {
                landscape = true;
            }
            else if (options.OrientationMode == ImageOrientationMode.Portrait)
            {
                landscape = false;
            }
            else
            {
                landscape = (pixelW > pixelH);
            }

            pageW = landscape ? A4HeightPt : A4WidthPt;
            pageH = landscape ? A4WidthPt : A4HeightPt;

            float boxW = Math.Max(36f, pageW - margin * 2f);
            float boxH = Math.Max(36f, pageH - margin * 2f);

            float scale = Math.Min(boxW / (float)pixelW, boxH / (float)pixelH);
            drawW = pixelW * scale;
            drawH = pixelH * scale;
            drawX = margin + (boxW - drawW) * 0.5f;
            drawY = margin + (boxH - drawH) * 0.5f;
        }

        public static bool ApplyExifOrientation(Image img)
        {
            if (img == null)
            {
                return false;
            }

            try
            {
                int[] ids = img.PropertyIdList;
                bool hasTag = false;
                for (int i = 0; i < ids.Length; i++)
                {
                    if (ids[i] == ExifOrientationId)
                    {
                        hasTag = true;
                        break;
                    }
                }
                if (!hasTag)
                {
                    return false;
                }

                PropertyItem item = img.GetPropertyItem(ExifOrientationId);
                if (item == null || item.Value == null || item.Value.Length < 2)
                {
                    return false;
                }

                int orientation = BitConverter.ToUInt16(item.Value, 0);
                RotateFlipType rf = RotateFlipType.RotateNoneFlipNone;
                switch (orientation)
                {
                    case 2: rf = RotateFlipType.RotateNoneFlipX; break;
                    case 3: rf = RotateFlipType.Rotate180FlipNone; break;
                    case 4: rf = RotateFlipType.Rotate180FlipX; break;
                    case 5: rf = RotateFlipType.Rotate90FlipX; break;
                    case 6: rf = RotateFlipType.Rotate90FlipNone; break;
                    case 7: rf = RotateFlipType.Rotate270FlipX; break;
                    case 8: rf = RotateFlipType.Rotate270FlipNone; break;
                    default: return false;
                }

                img.RotateFlip(rf);
                try { img.RemovePropertyItem(ExifOrientationId); } catch { }
                return true;
            }
            catch
            {
                return false;
            }
        }

        // 표준 베이스라인(SOF0) 1채널(Gray) 또는 3채널(RGB) JPEG인지 검사 (CMYK/프로그레시브는 안전 재인코딩)
        private static bool TryInspectBaselineJpeg(byte[] data, out int components)
        {
            components = 0;
            if (data == null || data.Length < 16 || data[0] != 0xFF || data[1] != 0xD8)
            {
                return false;
            }

            int pos = 2;
            while (pos + 4 < data.Length)
            {
                if (data[pos] != 0xFF)
                {
                    return false;
                }
                while (pos < data.Length && data[pos] == 0xFF)
                {
                    pos++;
                }
                if (pos >= data.Length)
                {
                    return false;
                }

                byte marker = data[pos++];
                if (marker == 0xD9 || marker == 0xDA) // EOI or SOS
                {
                    return false;
                }
                if (marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7))
                {
                    continue;
                }

                if (pos + 2 > data.Length)
                {
                    return false;
                }
                int segLen = (data[pos] << 8) | data[pos + 1];
                if (segLen < 2 || pos + segLen > data.Length)
                {
                    return false;
                }

                if (marker == 0xC0) // SOF0 Baseline DCT
                {
                    if (segLen >= 8 && data[pos + 2] == 8) // 8-bit precision
                    {
                        int comp = data[pos + 7];
                        if (comp == 1 || comp == 3)
                        {
                            components = comp;
                            return true;
                        }
                    }
                    return false;
                }
                if (marker == 0xC1 || marker == 0xC2 || marker == 0xC3)
                {
                    return false;
                }

                pos += segLen;
            }

            return false;
        }

        internal static byte[] EncodeImageToJpegBytes(Image src, long quality)
        {
            using (Bitmap rgb = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb))
            {
                using (Graphics g = Graphics.FromImage(rgb))
                {
                    g.Clear(Color.White);
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    g.DrawImage(src, 0, 0, src.Width, src.Height);
                }

                return EncodeBitmapToJpegBytes(rgb, quality);
            }
        }

        internal static byte[] EncodeBitmapToJpegBytes(Bitmap bmp, long quality)
        {
            ImageCodecInfo codec = FindJpegEncoder();
            using (MemoryStream ms = new MemoryStream())
            {
                if (codec != null)
                {
                    using (EncoderParameters ep = new EncoderParameters(1))
                    {
                        ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                        bmp.Save(ms, codec, ep);
                    }
                }
                else
                {
                    bmp.Save(ms, ImageFormat.Jpeg);
                }
                return ms.ToArray();
            }
        }

        private static ImageCodecInfo FindJpegEncoder()
        {
            ImageCodecInfo[] encoders = ImageCodecInfo.GetImageEncoders();
            Guid jpgGuid = ImageFormat.Jpeg.Guid;
            for (int i = 0; i < encoders.Length; i++)
            {
                if (encoders[i].FormatID == jpgGuid)
                {
                    return encoders[i];
                }
            }
            return null;
        }

        private static byte[] ReadAllBytesShared(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                byte[] buf = new byte[fs.Length];
                int offset = 0;
                while (offset < buf.Length)
                {
                    int read = fs.Read(buf, offset, buf.Length - offset);
                    if (read <= 0) break;
                    offset += read;
                }
                return buf;
            }
        }

        private static long GetFileSizeSafe(string path)
        {
            try { return File.Exists(path) ? new FileInfo(path).Length : 0; }
            catch { return 0; }
        }

        private static void TryDeleteDirectory(string dir)
        {
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return;
            try { Directory.Delete(dir, true); } catch { }
        }

        // 순수 C# 스트리밍 JPEG -> PDF 1.4 작성기 (이미지->PDF 및 PDF 압축 공용)
        internal sealed class JpegPdfWriter : IDisposable
        {
            private readonly FileStream _fs;
            private readonly List<long> _offsets = new List<long>();
            private readonly List<int> _pageObjIds = new List<int>();
            private readonly int _catalogId = 1;
            private readonly int _pagesId = 2;
            private int _nextObjId = 3;
            private bool _finished;

            public JpegPdfWriter(string outputPath)
            {
                _fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None, 65536);
                for (int i = 0; i < 3; i++)
                {
                    _offsets.Add(0);
                }
                byte[] header = new byte[] { 0x25, 0x50, 0x44, 0x46, 0x2D, 0x31, 0x2E, 0x34, 0x0A, 0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A };
                _fs.Write(header, 0, header.Length);
            }

            public void AddJpegPage(
                float pageW,
                float pageH,
                float drawX,
                float drawY,
                float drawW,
                float drawH,
                byte[] jpegBytes,
                int pixelW,
                int pixelH,
                bool isGrayscale)
            {
                int imgId = AllocObjId();
                string colorSpace = isGrayscale ? "/DeviceGray" : "/DeviceRGB";
                string imgHeader = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} 0 obj\n<< /Type /XObject /Subtype /Image /Width {1} /Height {2} /ColorSpace {3} /BitsPerComponent 8 /Filter /DCTDecode /Length {4} >>\nstream\n",
                    imgId, pixelW, pixelH, colorSpace, jpegBytes.Length);
                _offsets[imgId] = _fs.Position;
                WriteAscii(imgHeader);
                _fs.Write(jpegBytes, 0, jpegBytes.Length);
                WriteAscii("\nendstream\nendobj\n");

                string content = string.Format(
                    CultureInfo.InvariantCulture,
                    "q {0:0.##} 0 0 {1:0.##} {2:0.##} {3:0.##} cm /Im1 Do Q\n",
                    drawW, drawH, drawX, drawY);
                byte[] contentBytes = Encoding.ASCII.GetBytes(content);
                int contentId = AllocObjId();
                _offsets[contentId] = _fs.Position;
                WriteAscii(contentId.ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
                _fs.Write(contentBytes, 0, contentBytes.Length);
                WriteAscii("\nendstream\nendobj\n");

                int pageId = AllocObjId();
                string pageDict = string.Format(
                    CultureInfo.InvariantCulture,
                    "<< /Type /Page /Parent {0} 0 R /MediaBox [ 0 0 {1:0.##} {2:0.##} ] /Resources << /XObject << /Im1 {3} 0 R >> >> /Contents {4} 0 R >>",
                    _pagesId, pageW, pageH, imgId, contentId);
                WriteObject(pageId, pageDict);
                _pageObjIds.Add(pageId);
            }

            public void Finish()
            {
                if (_finished) return;
                _finished = true;

                StringBuilder kids = new StringBuilder(_pageObjIds.Count * 8);
                for (int i = 0; i < _pageObjIds.Count; i++)
                {
                    if (i > 0) kids.Append(' ');
                    kids.Append(_pageObjIds[i].ToString(CultureInfo.InvariantCulture)).Append(" 0 R");
                }
                WriteObject(_pagesId, "<< /Type /Pages /Count " + _pageObjIds.Count.ToString(CultureInfo.InvariantCulture) + " /Kids [ " + kids.ToString() + " ] >>");
                WriteObject(_catalogId, "<< /Type /Catalog /Pages " + _pagesId.ToString(CultureInfo.InvariantCulture) + " 0 R >>");

                long xrefPos = _fs.Position;
                int total = _nextObjId;
                StringBuilder xref = new StringBuilder(total * 22);
                xref.Append("xref\n0 ").Append(total.ToString(CultureInfo.InvariantCulture)).Append("\n");
                xref.Append("0000000000 65535 f \n");
                for (int i = 1; i < total; i++)
                {
                    xref.Append(_offsets[i].ToString("0000000000", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
                }
                xref.Append("trailer\n<< /Size ").Append(total.ToString(CultureInfo.InvariantCulture));
                xref.Append(" /Root ").Append(_catalogId.ToString(CultureInfo.InvariantCulture)).Append(" 0 R >>\n");
                xref.Append("startxref\n").Append(xrefPos.ToString(CultureInfo.InvariantCulture)).Append("\n%%EOF\n");
                WriteAscii(xref.ToString());
                _fs.Flush();
            }

            private int AllocObjId()
            {
                int id = _nextObjId++;
                while (_offsets.Count <= id) _offsets.Add(0);
                return id;
            }

            private void WriteObject(int id, string body)
            {
                _offsets[id] = _fs.Position;
                WriteAscii(id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n" + body + "\nendobj\n");
            }

            private void WriteAscii(string s)
            {
                byte[] b = Encoding.ASCII.GetBytes(s);
                _fs.Write(b, 0, b.Length);
            }

            public void Dispose()
            {
                try
                {
                    if (!_finished && _pageObjIds.Count > 0)
                    {
                        Finish();
                    }
                }
                finally
                {
                    _fs.Dispose();
                }
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;

namespace OpenConvert
{
    public static class DocxImageOptimizer
    {
        private const string MediaPrefix = "word/media/";

        // 대용량 래스터 이미지 판단 기준
        private const long UltraLightJpegMinBytes = 120 * 1024;
        private const long StandardJpegMinBytes = 200 * 1024;

        public static bool OptimizeIfNeeded(string tempDocxPath, ConversionPreset preset, out int optimizedCount)
        {
            optimizedCount = 0;

            if (preset == ConversionPreset.HighQuality)
            {
                return false;
            }

            if (string.IsNullOrEmpty(tempDocxPath) || !File.Exists(tempDocxPath))
            {
                return false;
            }

            if (!string.Equals(Path.GetExtension(tempDocxPath), ".docx", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            int maxDim = (preset == ConversionPreset.UltraLight) ? 1200 : 1600;
            long jpegQuality = (preset == ConversionPreset.UltraLight) ? 65L : 78L;
            long jpegMinBytes = (preset == ConversionPreset.UltraLight) ? UltraLightJpegMinBytes : StandardJpegMinBytes;

            Dictionary<string, byte[]> replacements = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

            // 1단계: 읽기 전용 스캔 — 텍스트 전용 .docx는 쓰기 없이 즉시 통과(< 5ms)
            try
            {
                using (ZipArchive readArchive = ZipFile.Open(tempDocxPath, ZipArchiveMode.Read))
                {
                    bool hasRasterCandidate = false;
                    for (int i = 0; i < readArchive.Entries.Count; i++)
                    {
                        if (IsRasterMediaEntry(readArchive.Entries[i].FullName))
                        {
                            hasRasterCandidate = true;
                            break;
                        }
                    }

                    if (!hasRasterCandidate)
                    {
                        return false;
                    }

                    for (int i = 0; i < readArchive.Entries.Count; i++)
                    {
                        ZipArchiveEntry entry = readArchive.Entries[i];
                        if (!IsRasterMediaEntry(entry.FullName))
                        {
                            continue;
                        }

                        // 아주 작은 아이콘·아이템은 즉시 건너뜀
                        if (entry.Length < 32 * 1024)
                        {
                            continue;
                        }

                        byte[] originalBytes = ReadAllEntryBytes(entry);
                        if (originalBytes == null || originalBytes.Length == 0)
                        {
                            continue;
                        }

                        string ext = Path.GetExtension(entry.FullName).ToLowerInvariant();
                        byte[] optimizedBytes = TryOptimizeRaster(originalBytes, ext, maxDim, jpegQuality, jpegMinBytes);
                        if (optimizedBytes != null && optimizedBytes.Length > 0 && optimizedBytes.Length < originalBytes.Length)
                        {
                            replacements[entry.FullName] = optimizedBytes;
                        }
                    }
                }
            }
            catch
            {
                // ZIP 손상·예외 시 원본 복사본 그대로 Word COM에 전달
                return false;
            }

            if (replacements.Count == 0)
            {
                return false;
            }

            // 2단계: 실제로 줄어든 이미지가 있을 때만 동일 경로·확장자로 교체 (.rels 무결성 유지)
            using (ZipArchive updateArchive = ZipFile.Open(tempDocxPath, ZipArchiveMode.Update))
            {
                foreach (KeyValuePair<string, byte[]> kvp in replacements)
                {
                    ZipArchiveEntry existing = updateArchive.GetEntry(kvp.Key);
                    if (existing != null)
                    {
                        existing.Delete();
                    }

                    ZipArchiveEntry updated = updateArchive.CreateEntry(kvp.Key, CompressionLevel.Optimal);
                    using (Stream s = updated.Open())
                    {
                        s.Write(kvp.Value, 0, kvp.Value.Length);
                    }
                    optimizedCount++;
                }
            }

            return optimizedCount > 0;
        }

        private static bool IsRasterMediaEntry(string fullName)
        {
            if (string.IsNullOrEmpty(fullName))
            {
                return false;
            }

            if (!fullName.StartsWith(MediaPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string ext = Path.GetExtension(fullName);
            if (string.IsNullOrEmpty(ext))
            {
                return false;
            }

            // 벡터 도면(.emf, .wmf, .svg)은 절대 건드리지 않음
            return string.Equals(ext, ".jpg", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".jpeg", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".png", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".bmp", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".tif", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".tiff", StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] ReadAllEntryBytes(ZipArchiveEntry entry)
        {
            using (Stream src = entry.Open())
            using (MemoryStream ms = new MemoryStream())
            {
                src.CopyTo(ms);
                return ms.ToArray();
            }
        }

        private static byte[] TryOptimizeRaster(byte[] originalBytes, string ext, int maxDim, long jpegQuality, long jpegMinBytes)
        {
            try
            {
                using (MemoryStream inputMs = new MemoryStream(originalBytes, false))
                using (Image img = Image.FromStream(inputMs, false, false))
                {
                    int origW = img.Width;
                    int origH = img.Height;
                    if (origW <= 0 || origH <= 0)
                    {
                        return null;
                    }

                    // 멀티프레임 TIFF 등은 프레임 손실 방지를 위해 원본 유지
                    if (ext == ".tif" || ext == ".tiff")
                    {
                        try
                        {
                            if (img.GetFrameCount(FrameDimension.Page) > 1)
                            {
                                return null;
                            }
                        }
                        catch
                        {
                        }
                    }

                    bool isJpeg = (ext == ".jpg" || ext == ".jpeg");
                    bool isPng = (ext == ".png");
                    bool needsResize = (origW > maxDim || origH > maxDim);

                    // JPEG은 해상도 초과 또는 용량 초과 시 재압축, 나머지는 해상도 초과 시에만 축소
                    if (!needsResize && !(isJpeg && originalBytes.Length >= jpegMinBytes))
                    {
                        return null;
                    }

                    // 투명도 포함 PNG는 절대 손상시키지 않고 원본 유지
                    if (isPng && HasTransparency(img))
                    {
                        return null;
                    }

                    int targetW = origW;
                    int targetH = origH;
                    if (needsResize)
                    {
                        double scale = (double)maxDim / (double)Math.Max(origW, origH);
                        targetW = Math.Max(1, (int)Math.Round(origW * scale));
                        targetH = Math.Max(1, (int)Math.Round(origH * scale));
                    }

                    PixelFormat targetFormat = PixelFormat.Format24bppRgb;
                    using (Bitmap resized = new Bitmap(targetW, targetH, targetFormat))
                    {
                        if (img.HorizontalResolution > 0 && img.VerticalResolution > 0)
                        {
                            resized.SetResolution(img.HorizontalResolution, img.VerticalResolution);
                        }

                        using (Graphics g = Graphics.FromImage(resized))
                        {
                            g.CompositingQuality = CompositingQuality.HighQuality;
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.SmoothingMode = SmoothingMode.HighQuality;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(img, 0, 0, targetW, targetH);
                        }

                        return EncodeSameFormat(resized, ext, jpegQuality);
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private static bool HasTransparency(Image img)
        {
            if ((img.PixelFormat & PixelFormat.Indexed) != 0)
            {
                try
                {
                    ColorPalette palette = img.Palette;
                    if (palette != null && palette.Entries != null)
                    {
                        for (int i = 0; i < palette.Entries.Length; i++)
                        {
                            if (palette.Entries[i].A < 255)
                            {
                                return true;
                            }
                        }
                    }
                }
                catch
                {
                    return true;
                }
                return false;
            }

            if (!Image.IsAlphaPixelFormat(img.PixelFormat))
            {
                return false;
            }

            using (Bitmap argb = new Bitmap(img.Width, img.Height, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(argb))
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.DrawImage(img, 0, 0, img.Width, img.Height);
                }

                Rectangle rect = new Rectangle(0, 0, argb.Width, argb.Height);
                BitmapData data = argb.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                try
                {
                    int byteCount = Math.Abs(data.Stride) * argb.Height;
                    byte[] buffer = new byte[byteCount];
                    Marshal.Copy(data.Scan0, buffer, 0, byteCount);

                    int stride = Math.Abs(data.Stride);
                    for (int y = 0; y < argb.Height; y++)
                    {
                        int rowOffset = y * stride;
                        for (int x = 0; x < argb.Width; x++)
                        {
                            if (buffer[rowOffset + (x * 4) + 3] < 255)
                            {
                                return true;
                            }
                        }
                    }
                }
                finally
                {
                    argb.UnlockBits(data);
                }
            }

            return false;
        }

        private static byte[] EncodeSameFormat(Bitmap bmp, string ext, long jpegQuality)
        {
            using (MemoryStream outMs = new MemoryStream())
            {
                if (ext == ".jpg" || ext == ".jpeg")
                {
                    ImageCodecInfo jpgCodec = GetEncoder(ImageFormat.Jpeg);
                    if (jpgCodec == null)
                    {
                        bmp.Save(outMs, ImageFormat.Jpeg);
                    }
                    else
                    {
                        using (EncoderParameters ep = new EncoderParameters(1))
                        {
                            ep.Param[0] = new EncoderParameter(Encoder.Quality, jpegQuality);
                            bmp.Save(outMs, jpgCodec, ep);
                        }
                    }
                }
                else if (ext == ".png")
                {
                    bmp.Save(outMs, ImageFormat.Png);
                }
                else if (ext == ".bmp")
                {
                    bmp.Save(outMs, ImageFormat.Bmp);
                }
                else if (ext == ".tif" || ext == ".tiff")
                {
                    ImageCodecInfo tiffCodec = GetEncoder(ImageFormat.Tiff);
                    if (tiffCodec == null)
                    {
                        bmp.Save(outMs, ImageFormat.Tiff);
                    }
                    else
                    {
                        using (EncoderParameters ep = new EncoderParameters(1))
                        {
                            ep.Param[0] = new EncoderParameter(Encoder.Compression, (long)EncoderValue.CompressionLZW);
                            bmp.Save(outMs, tiffCodec, ep);
                        }
                    }
                }
                else
                {
                    return null;
                }

                return outMs.ToArray();
            }
        }

        private static ImageCodecInfo GetEncoder(ImageFormat format)
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
            for (int i = 0; i < codecs.Length; i++)
            {
                if (codecs[i].FormatID == format.Guid)
                {
                    return codecs[i];
                }
            }
            return null;
        }
    }
}

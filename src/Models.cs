using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace OpenConvert
{
    public enum ConversionPreset
    {
        UltraLight = 0,
        Standard = 1,
        HighQuality = 2
    }

    public enum QueueItemStatus
    {
        Waiting = 0,
        Converting = 1,
        Completed = 2,
        Failed = 3,
        Stopped = 4
    }

    public sealed class ConversionOptions
    {
        public ConversionPreset Preset;
        public bool IncludeBookmarks;
        public bool OverwriteExisting;
        public bool UseCustomOutputDir;
        public string CustomOutputDir;

        public ConversionOptions()
        {
            Preset = ConversionPreset.UltraLight;
            IncludeBookmarks = false;
            OverwriteExisting = false;
            UseCustomOutputDir = false;
            CustomOutputDir = string.Empty;
        }

        public ConversionOptions Clone()
        {
            ConversionOptions copy = new ConversionOptions();
            copy.Preset = Preset;
            copy.IncludeBookmarks = IncludeBookmarks;
            copy.OverwriteExisting = OverwriteExisting;
            copy.UseCustomOutputDir = UseCustomOutputDir;
            copy.CustomOutputDir = CustomOutputDir ?? string.Empty;
            return copy;
        }
    }

    public sealed class QueueItem
    {
        public string SourcePath;
        public string FileName;
        public long OriginalSize;
        public QueueItemStatus Status;
        public string OutputPath;
        public long PdfSize;
        public long ElapsedMs;
        public string Note;
        public int OptimizedImageCount;

        public QueueItem(string sourcePath)
        {
            SourcePath = sourcePath;
            FileName = Path.GetFileName(sourcePath);
            OriginalSize = GetFileLengthSafe(sourcePath);
            Status = QueueItemStatus.Waiting;
            OutputPath = string.Empty;
            PdfSize = 0;
            ElapsedMs = 0;
            Note = string.Empty;
            OptimizedImageCount = 0;
        }

        public void ResetForRun()
        {
            OriginalSize = GetFileLengthSafe(SourcePath);
            Status = QueueItemStatus.Waiting;
            OutputPath = string.Empty;
            PdfSize = 0;
            ElapsedMs = 0;
            Note = string.Empty;
            OptimizedImageCount = 0;
        }

        private static long GetFileLengthSafe(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    return new FileInfo(path).Length;
                }
            }
            catch
            {
            }
            return 0;
        }
    }

    public sealed class ConversionResult
    {
        public bool Success;
        public bool Stopped;
        public string OutputPath;
        public long OriginalSize;
        public long PdfSize;
        public long ElapsedMs;
        public string ErrorMessage;
        public int OptimizedImageCount;
    }

    public static class FileFilterHelper
    {
        private static readonly string[] SupportedExtensions = new string[]
        {
            ".docx", ".doc", ".rtf",
            ".xlsx", ".xls",
            ".pptx", ".ppt",
            ".out", ".txt"
        };

        public static readonly string[] ImageExtensions = new string[]
        {
            ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"
        };

        public static readonly string[] PdfExtensions = new string[]
        {
            ".pdf"
        };

        public static bool IsExcelFile(string path)
        {
            string ext = Path.GetExtension(path ?? string.Empty);
            return string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsPowerPointFile(string path)
        {
            string ext = Path.GetExtension(path ?? string.Empty);
            return string.Equals(ext, ".pptx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".ppt", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsImageFile(string path)
        {
            return HasExtension(path, ImageExtensions);
        }

        public static bool IsPdfFile(string path)
        {
            return HasExtension(path, PdfExtensions);
        }

        private static bool HasExtension(string path, string[] allowedExtensions)
        {
            if (string.IsNullOrEmpty(path))
            {
                return false;
            }
            string name = Path.GetFileName(path);
            if (string.IsNullOrEmpty(name) || name.StartsWith("~$", StringComparison.Ordinal))
            {
                return false;
            }
            string ext = Path.GetExtension(name);
            if (string.IsNullOrEmpty(ext))
            {
                return false;
            }
            for (int i = 0; i < allowedExtensions.Length; i++)
            {
                if (string.Equals(ext, allowedExtensions[i], StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        public static bool IsSupportedFile(string path)
        {
            return HasExtension(path, SupportedExtensions);
        }

        public static List<string> CollectInputFiles(IEnumerable<string> inputs, bool includeSubfolders)
        {
            return CollectFilesByExtensions(inputs, SupportedExtensions, includeSubfolders);
        }

        public static List<string> CollectFilesByExtensions(IEnumerable<string> inputs, string[] allowedExtensions, bool includeSubfolders)
        {
            List<string> results = new List<string>();
            if (inputs == null || allowedExtensions == null || allowedExtensions.Length == 0)
            {
                return results;
            }

            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string rawPath in inputs)
            {
                if (string.IsNullOrEmpty(rawPath))
                {
                    continue;
                }

                string path = rawPath.Trim();
                if (File.Exists(path))
                {
                    AddIfValid(path, allowedExtensions, seen, results);
                }
                else if (Directory.Exists(path))
                {
                    CollectFromDirectory(path, allowedExtensions, includeSubfolders, seen, results);
                }
            }

            return results;
        }

        private static void CollectFromDirectory(string dir, string[] allowedExtensions, bool includeSubfolders, HashSet<string> seen, List<string> results)
        {
            try
            {
                string[] files = Directory.GetFiles(dir);
                Array.Sort(files, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < files.Length; i++)
                {
                    AddIfValid(files[i], allowedExtensions, seen, results);
                }
            }
            catch
            {
                // 접근 권한이 없는 폴더는 건너뜀
            }

            if (!includeSubfolders)
            {
                return;
            }

            try
            {
                string[] subDirs = Directory.GetDirectories(dir);
                Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < subDirs.Length; i++)
                {
                    CollectFromDirectory(subDirs[i], allowedExtensions, true, seen, results);
                }
            }
            catch
            {
            }
        }

        private static void AddIfValid(string path, string[] allowedExtensions, HashSet<string> seen, List<string> results)
        {
            if (!HasExtension(path, allowedExtensions))
            {
                return;
            }

            string fullPath;
            try
            {
                fullPath = Path.GetFullPath(path);
            }
            catch
            {
                return;
            }

            if (seen.Add(fullPath))
            {
                results.Add(fullPath);
            }
        }

        public static string ResolveOutputPath(string targetDir, string baseName, string extension, bool overwriteExisting)
        {
            if (string.IsNullOrEmpty(targetDir))
            {
                targetDir = Environment.CurrentDirectory;
            }
            if (string.IsNullOrEmpty(baseName))
            {
                baseName = "output";
            }
            if (string.IsNullOrEmpty(extension))
            {
                extension = ".pdf";
            }
            if (!extension.StartsWith(".", StringComparison.Ordinal))
            {
                extension = "." + extension;
            }

            string candidate = Path.Combine(targetDir, baseName + extension);
            if (overwriteExisting || !File.Exists(candidate))
            {
                return candidate;
            }

            int index = 1;
            while (true)
            {
                string numbered = Path.Combine(targetDir, baseName + "_" + index.ToString(CultureInfo.InvariantCulture) + extension);
                if (!File.Exists(numbered))
                {
                    return numbered;
                }
                index++;
            }
        }

        // 페이지 범위 문자열("1-3, 5, 8-10")을 1-based 페이지 번호 목록으로 파싱
        public static bool TryParsePageRanges(string spec, int totalPages, out List<int> pages, out string errorMessage)
        {
            pages = new List<int>();
            errorMessage = string.Empty;

            if (totalPages <= 0)
            {
                errorMessage = "PDF 페이지 정보를 확인할 수 없습니다.";
                return false;
            }

            if (string.IsNullOrEmpty(spec) || spec.Trim().Length == 0)
            {
                for (int p = 1; p <= totalPages; p++)
                {
                    pages.Add(p);
                }
                return true;
            }

            string[] tokens = spec.Split(new char[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0)
            {
                errorMessage = "페이지 범위를 입력하십시오. (예: 1-3, 5, 8-10)";
                return false;
            }

            for (int i = 0; i < tokens.Length; i++)
            {
                string tok = tokens[i].Trim();
                if (tok.Length == 0)
                {
                    continue;
                }

                int dash = tok.IndexOf('-');
                if (dash >= 0)
                {
                    string left = tok.Substring(0, dash).Trim();
                    string right = tok.Substring(dash + 1).Trim();
                    int startPage;
                    int endPage;
                    if (!int.TryParse(left, NumberStyles.Integer, CultureInfo.InvariantCulture, out startPage)
                        || !int.TryParse(right, NumberStyles.Integer, CultureInfo.InvariantCulture, out endPage))
                    {
                        errorMessage = "페이지 범위 형식이 올바르지 않습니다: " + tok;
                        return false;
                    }
                    if (startPage < 1 || endPage < startPage || endPage > totalPages)
                    {
                        errorMessage = "페이지 번호는 1부터 " + totalPages.ToString(CultureInfo.InvariantCulture) + " 사이여야 합니다: " + tok;
                        return false;
                    }
                    for (int p = startPage; p <= endPage; p++)
                    {
                        pages.Add(p);
                    }
                }
                else
                {
                    int single;
                    if (!int.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out single))
                    {
                        errorMessage = "페이지 번호 형식이 올바르지 않습니다: " + tok;
                        return false;
                    }
                    if (single < 1 || single > totalPages)
                    {
                        errorMessage = "페이지 번호는 1부터 " + totalPages.ToString(CultureInfo.InvariantCulture) + " 사이여야 합니다: " + tok;
                        return false;
                    }
                    pages.Add(single);
                }
            }

            if (pages.Count == 0)
            {
                errorMessage = "추출할 페이지가 없습니다.";
                return false;
            }

            return true;
        }

        public static string ResolveOutputPdfPath(string sourcePath, ConversionOptions options)
        {
            if (string.IsNullOrEmpty(sourcePath))
            {
                throw new ArgumentException("원본 파일 경로가 비어 있습니다.", "sourcePath");
            }

            string targetDir;
            if (options != null && options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
            {
                targetDir = options.CustomOutputDir.Trim();
            }
            else
            {
                targetDir = Path.GetDirectoryName(sourcePath);
            }

            if (string.IsNullOrEmpty(targetDir))
            {
                targetDir = Environment.CurrentDirectory;
            }

            string baseName = Path.GetFileNameWithoutExtension(sourcePath);
            if (string.IsNullOrEmpty(baseName))
            {
                baseName = "document";
            }

            string candidate = Path.Combine(targetDir, baseName + ".pdf");
            if (options != null && options.OverwriteExisting)
            {
                return candidate;
            }

            if (!File.Exists(candidate))
            {
                return candidate;
            }

            int index = 1;
            while (true)
            {
                string numbered = Path.Combine(targetDir, baseName + "_" + index.ToString(CultureInfo.InvariantCulture) + ".pdf");
                if (!File.Exists(numbered))
                {
                    return numbered;
                }
                index++;
            }
        }

        public static string FormatBytes(long bytes)
        {
            if (bytes < 0)
            {
                return "-";
            }
            if (bytes < 1024)
            {
                return bytes.ToString(CultureInfo.InvariantCulture) + " B";
            }
            double kb = bytes / 1024.0;
            if (kb < 1024.0)
            {
                return kb.ToString("0.0", CultureInfo.InvariantCulture) + " KB";
            }
            double mb = kb / 1024.0;
            if (mb < 1024.0)
            {
                return mb.ToString("0.00", CultureInfo.InvariantCulture) + " MB";
            }
            double gb = mb / 1024.0;
            return gb.ToString("0.00", CultureInfo.InvariantCulture) + " GB";
        }

        public static string FormatReduction(long originalSize, long pdfSize)
        {
            if (originalSize <= 0 || pdfSize <= 0)
            {
                return "-";
            }

            double changePct = ((double)(pdfSize - originalSize) / (double)originalSize) * 100.0;
            if (Math.Abs(changePct) < 0.05)
            {
                return "0.0%";
            }

            if (changePct < 0)
            {
                return changePct.ToString("0.0", CultureInfo.InvariantCulture) + "%";
            }

            return "+" + changePct.ToString("0.0", CultureInfo.InvariantCulture) + "%";
        }

        public static string FormatDuration(long elapsedMs)
        {
            if (elapsedMs < 0)
            {
                return "-";
            }
            if (elapsedMs < 1000)
            {
                return (elapsedMs / 1000.0).ToString("0.00", CultureInfo.InvariantCulture) + "초";
            }
            double seconds = elapsedMs / 1000.0;
            if (seconds < 60.0)
            {
                return seconds.ToString("0.0", CultureInfo.InvariantCulture) + "초";
            }
            int mins = (int)(seconds / 60.0);
            double rem = seconds - (mins * 60.0);
            return mins.ToString(CultureInfo.InvariantCulture) + "분 " + rem.ToString("0.0", CultureInfo.InvariantCulture) + "초";
        }

        public static string GetStatusText(QueueItemStatus status)
        {
            switch (status)
            {
                case QueueItemStatus.Waiting:
                    return "대기";
                case QueueItemStatus.Converting:
                    return "변환 중";
                case QueueItemStatus.Completed:
                    return "완료";
                case QueueItemStatus.Failed:
                    return "실패";
                case QueueItemStatus.Stopped:
                    return "중지됨";
                default:
                    return "-";
            }
        }

        public static string GetPresetDescription(ConversionPreset preset)
        {
            switch (preset)
            {
                case ConversionPreset.UltraLight:
                    return "자체 초고속 엔진 · 최소 용량 (이미지·복합 서식은 Word 경량 전환)";
                case ConversionPreset.Standard:
                    return "MS Word 서식 유지 · 경량 PDF · 대형 이미지 1600px";
                case ConversionPreset.HighQuality:
                    return "MS Word 원본 서식 · 인쇄용 · 이미지 원본 유지";
                default:
                    return string.Empty;
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace OpenConvert
{
    public enum PdfSplitMode
    {
        ExtractRange = 0,
        PerPage = 1,
        EveryNPages = 2
    }

    public enum PdfRotateOption
    {
        None = 0,
        Clockwise90 = 1,
        Rotate180 = 2,
        CounterClockwise90 = 3
    }

    public enum PdfCompressLevel
    {
        Standard150Dpi = 0,
        Strong110Dpi = 1
    }

    public enum PdfImageFormatOption
    {
        Jpg = 0,
        Png = 1
    }

    public sealed class PdfSplitOptions
    {
        public PdfSplitMode Mode = PdfSplitMode.ExtractRange;
        public string PageRangeSpec = string.Empty;
        public int PagesPerChunk = 5;
        public PdfRotateOption Rotation = PdfRotateOption.None;
        public bool OverwriteExisting;
        public bool UseCustomOutputDir;
        public string CustomOutputDir = string.Empty;
    }

    public sealed class PdfToImageOptions
    {
        public int Dpi = 150;
        public PdfImageFormatOption Format = PdfImageFormatOption.Jpg;
        public string PageRangeSpec = string.Empty;
        public bool CreateSubfolderForMultiPage = true;
        public bool OverwriteExisting;
        public bool UseCustomOutputDir;
        public string CustomOutputDir = string.Empty;
    }

    public sealed class PdfOperationResult
    {
        public bool Success;
        public bool Stopped;
        public bool KeptOriginal;
        public string OutputPath = string.Empty;
        public List<string> OutputPaths = new List<string>();
        public List<string> SkippedWarnings = new List<string>();
        public long OriginalBytes;
        public long OutputBytes;
        public int PageCount;
        public long ElapsedMs;
        public string ErrorMessage = string.Empty;
    }

    // 내장된 Apache-2.0 / BSD 라이선스 pdfium.dll(x64) 지연 추출 및 PDF 병합·분할·압축·이미지 변환 엔진
    public static class PdfiumEngine
    {
        private const string ResourceDllGz = "OpenConvert.pdfium.dll.gz";
        private const string ResourceSha256 = "OpenConvert.pdfium.sha256.txt";

        private const uint FpdfErrPassword = 4;
        private const uint FpdfErrFormat = 3;
        private const uint FpdfErrSecurity = 5;

        private const int FpdfBitmapBgrx = 3;
        private const int FpdfAnnot = 0x01;
        private const int FpdfPrinting = 0x800;
        private const int MaxRenderPixelDim = 10000;

        private static readonly object PdfiumLock = new object();
        private static bool _initialized;
        private static IntPtr _nativeModule = IntPtr.Zero;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibrary(string lpFileName);

        [StructLayout(LayoutKind.Sequential)]
        private struct FpdfLibraryConfig
        {
            public int Version;
            public IntPtr UserFontPaths;
            public IntPtr Isolate;
            public uint V8EmbedderSlot;
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int GetBlockCallback(IntPtr param, uint position, IntPtr pBuf, uint size);

        [StructLayout(LayoutKind.Sequential)]
        private struct FpdfFileAccess
        {
            public uint FileLen;
            public IntPtr GetBlock;
            public IntPtr Param;
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int WriteBlockCallback(IntPtr self, IntPtr data, uint size);

        [StructLayout(LayoutKind.Sequential)]
        private struct FpdfFileWrite
        {
            public int Version;
            public IntPtr WriteBlock;
        }

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDF_InitLibraryWithConfig(ref FpdfLibraryConfig config);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDF_DestroyLibrary();

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern uint FPDF_GetLastError();

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr FPDF_LoadCustomDocument(ref FpdfFileAccess fileAccess, IntPtr password);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDF_CloseDocument(IntPtr document);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDF_GetPageCount(IntPtr document);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr FPDF_LoadPage(IntPtr document, int pageIndex);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDF_ClosePage(IntPtr page);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern double FPDF_GetPageWidth(IntPtr page);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern double FPDF_GetPageHeight(IntPtr page);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr FPDF_CreateNewDocument();

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDF_ImportPages(
            IntPtr destDoc,
            IntPtr srcDoc,
            [MarshalAs(UnmanagedType.LPStr)] string pageRange,
            int index);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDF_ImportPagesByIndex(
            IntPtr destDoc,
            IntPtr srcDoc,
            int[] pageIndices,
            uint length,
            int index);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDF_SaveAsCopy(IntPtr document, ref FpdfFileWrite fileWrite, uint flags);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDFPage_GetRotation(IntPtr page);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDFPage_SetRotation(IntPtr page, int rotate);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr FPDFBitmap_CreateEx(int width, int height, int format, IntPtr firstScan, int stride);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDFBitmap_FillRect(IntPtr bitmap, int left, int top, int width, int height, uint color);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page, int startX, int startY, int sizeX, int sizeY, int rotate, int flags);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bitmap);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int FPDFBitmap_GetStride(IntPtr bitmap);

        [DllImport("pdfium.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void FPDFBitmap_Destroy(IntPtr bitmap);

        public static void EnsureInitialized()
        {
            lock (PdfiumLock)
            {
                EnsureInitializedLocked();
            }
        }

        private static void EnsureInitializedLocked()
        {
            if (_initialized)
            {
                return;
            }

            if (IntPtr.Size != 8)
            {
                throw new InvalidOperationException("PDF 엔진은 64비트 Windows 환경에서만 실행할 수 있습니다.");
            }

            string dllPath = ExtractEmbeddedPdfiumDll();
            _nativeModule = LoadLibrary(dllPath);
            if (_nativeModule == IntPtr.Zero)
            {
                int err = Marshal.GetLastWin32Error();
                throw new InvalidOperationException("내장 PDF 엔진(pdfium.dll)을 로드할 수 없습니다. (Win32 오류: " + err.ToString(CultureInfo.InvariantCulture) + ")");
            }

            FpdfLibraryConfig cfg = new FpdfLibraryConfig();
            cfg.Version = 2;
            cfg.UserFontPaths = IntPtr.Zero;
            cfg.Isolate = IntPtr.Zero;
            cfg.V8EmbedderSlot = 0;
            FPDF_InitLibraryWithConfig(ref cfg);
            _initialized = true;
        }

        public static void Shutdown()
        {
            lock (PdfiumLock)
            {
                if (_initialized)
                {
                    try { FPDF_DestroyLibrary(); } catch { }
                    _initialized = false;
                }
            }
        }

        private static string ExtractEmbeddedPdfiumDll()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string sha256 = "v2";
            using (Stream shaStream = asm.GetManifestResourceStream(ResourceSha256))
            {
                if (shaStream != null)
                {
                    using (StreamReader sr = new StreamReader(shaStream, Encoding.ASCII))
                    {
                        string text = sr.ReadToEnd().Trim();
                        if (text.Length >= 16)
                        {
                            sha256 = text.Substring(0, Math.Min(64, text.Length));
                        }
                    }
                }
            }

            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string nativeDir = Path.Combine(Path.Combine(Path.Combine(localAppData, "OpenConvert"), "native"), sha256);
            string dllPath = Path.Combine(nativeDir, "pdfium.dll");

            if (File.Exists(dllPath) && new FileInfo(dllPath).Length > 100000)
            {
                return dllPath;
            }

            Directory.CreateDirectory(nativeDir);

            using (Stream gzRes = asm.GetManifestResourceStream(ResourceDllGz))
            {
                if (gzRes == null)
                {
                    throw new InvalidOperationException("실행 파일에 내장된 PDF 엔진 리소스를 찾을 수 없습니다.");
                }

                string tempDll = Path.Combine(nativeDir, "pdfium_" + Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (GZipStream gz = new GZipStream(gzRes, CompressionMode.Decompress))
                    using (FileStream outFs = new FileStream(tempDll, FileMode.Create, FileAccess.Write, FileShare.None, 65536))
                    {
                        gz.CopyTo(outFs);
                    }

                    if (!File.Exists(dllPath))
                    {
                        try
                        {
                            File.Move(tempDll, dllPath);
                        }
                        catch
                        {
                            if (!File.Exists(dllPath))
                            {
                                throw;
                            }
                        }
                    }
                }
                finally
                {
                    if (File.Exists(tempDll))
                    {
                        try { File.Delete(tempDll); } catch { }
                    }
                }
            }

            return dllPath;
        }

        private sealed class NativePdfDoc : IDisposable
        {
            public IntPtr Handle;
            private FileStream _fs;
            private GetBlockCallback _callback;
            private byte[] _readScratch;

            public static NativePdfDoc Open(string path, out string errorMessage)
            {
                errorMessage = string.Empty;
                if (string.IsNullOrEmpty(path) || !File.Exists(path))
                {
                    errorMessage = "PDF 파일을 찾을 수 없습니다.";
                    return null;
                }

                FileStream fs = null;
                try
                {
                    fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                    if (fs.Length <= 0 || fs.Length > uint.MaxValue)
                    {
                        fs.Dispose();
                        errorMessage = "지원하지 않는 PDF 파일 크기입니다.";
                        return null;
                    }

                    NativePdfDoc wrapper = new NativePdfDoc();
                    wrapper._fs = fs;
                    wrapper._readScratch = new byte[65536];
                    wrapper._callback = new GetBlockCallback(wrapper.OnGetBlock);

                    FpdfFileAccess fa = new FpdfFileAccess();
                    fa.FileLen = (uint)fs.Length;
                    fa.GetBlock = Marshal.GetFunctionPointerForDelegate(wrapper._callback);
                    fa.Param = IntPtr.Zero;

                    IntPtr doc = FPDF_LoadCustomDocument(ref fa, IntPtr.Zero);
                    if (doc == IntPtr.Zero)
                    {
                        uint err = FPDF_GetLastError();
                        wrapper.Dispose();
                        errorMessage = TranslatePdfiumError(err);
                        return null;
                    }

                    wrapper.Handle = doc;
                    return wrapper;
                }
                catch (Exception ex)
                {
                    if (fs != null)
                    {
                        try { fs.Dispose(); } catch { }
                    }
                    errorMessage = ex.Message;
                    return null;
                }
            }

            private int OnGetBlock(IntPtr param, uint position, IntPtr pBuf, uint size)
            {
                try
                {
                    int req = (int)size;
                    if (_readScratch.Length < req)
                    {
                        _readScratch = new byte[req];
                    }
                    _fs.Position = (long)position;
                    int total = 0;
                    while (total < req)
                    {
                        int n = _fs.Read(_readScratch, total, req - total);
                        if (n <= 0)
                        {
                            return 0;
                        }
                        total += n;
                    }
                    Marshal.Copy(_readScratch, 0, pBuf, req);
                    return 1;
                }
                catch
                {
                    return 0;
                }
            }

            public void Dispose()
            {
                if (Handle != IntPtr.Zero)
                {
                    try { FPDF_CloseDocument(Handle); } catch { }
                    Handle = IntPtr.Zero;
                }
                if (_fs != null)
                {
                    try { _fs.Dispose(); } catch { }
                    _fs = null;
                }
                GC.KeepAlive(_callback);
                _callback = null;
            }
        }

        private static string TranslatePdfiumError(uint err)
        {
            if (err == FpdfErrPassword)
            {
                return "암호가 설정된 PDF 파일은 처리할 수 없습니다.";
            }
            if (err == FpdfErrFormat)
            {
                return "손상되었거나 올바른 PDF 형식이 아닙니다.";
            }
            if (err == FpdfErrSecurity)
            {
                return "지원하지 않는 보안 형식의 PDF 파일입니다.";
            }
            return "PDF 파일을 열 수 없습니다. (코드: " + err.ToString(CultureInfo.InvariantCulture) + ")";
        }

        private static bool SaveDocumentToFile(IntPtr doc, string targetPath, out string errorMessage)
        {
            errorMessage = string.Empty;
            byte[] writeBuf = new byte[65536];
            using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None, 65536))
            {
                WriteBlockCallback cb = delegate(IntPtr self, IntPtr data, uint size)
                {
                    try
                    {
                        int len = (int)size;
                        if (len <= 0) return 1;
                        if (writeBuf.Length < len)
                        {
                            writeBuf = new byte[len];
                        }
                        Marshal.Copy(data, writeBuf, 0, len);
                        fs.Write(writeBuf, 0, len);
                        return 1;
                    }
                    catch
                    {
                        return 0;
                    }
                };

                FpdfFileWrite fw = new FpdfFileWrite();
                fw.Version = 1;
                fw.WriteBlock = Marshal.GetFunctionPointerForDelegate(cb);

                int ok = FPDF_SaveAsCopy(doc, ref fw, 0);
                GC.KeepAlive(cb);
                fs.Flush();

                if (ok == 0)
                {
                    errorMessage = "PDF 저장에 실패했습니다.";
                    return false;
                }
            }

            return File.Exists(targetPath) && new FileInfo(targetPath).Length > 0;
        }

        public static bool TryGetPageCount(string pdfPath, out int pageCount, out string errorMessage)
        {
            pageCount = 0;
            errorMessage = string.Empty;
            lock (PdfiumLock)
            {
                EnsureInitializedLocked();
                using (NativePdfDoc doc = NativePdfDoc.Open(pdfPath, out errorMessage))
                {
                    if (doc == null)
                    {
                        return false;
                    }
                    pageCount = FPDF_GetPageCount(doc.Handle);
                    return pageCount >= 0;
                }
            }
        }

        public static PdfOperationResult MergePdfs(
            IList<string> inputPaths,
            string outputPath,
            bool overwriteExisting,
            Func<bool> isCancelRequested,
            Action<int, int, string> onProgress)
        {
            PdfOperationResult res = new PdfOperationResult();
            Stopwatch sw = Stopwatch.StartNew();

            if (inputPaths == null || inputPaths.Count == 0)
            {
                res.ErrorMessage = "합칠 PDF 파일이 없습니다.";
                return res;
            }

            string batchTemp = Path.Combine(Path.GetTempPath(), "OpenConvert_" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(batchTemp);
                string tempOut = Path.Combine(batchTemp, "merged.pdf");

                lock (PdfiumLock)
                {
                    EnsureInitializedLocked();
                    IntPtr destDoc = FPDF_CreateNewDocument();
                    if (destDoc == IntPtr.Zero)
                    {
                        res.ErrorMessage = "새 PDF 문서를 생성할 수 없습니다.";
                        return res;
                    }

                    try
                    {
                        int destPageIdx = 0;
                        int mergedFileCount = 0;

                        for (int i = 0; i < inputPaths.Count; i++)
                        {
                            if (isCancelRequested != null && isCancelRequested())
                            {
                                res.Stopped = true;
                                return res;
                            }

                            string srcPath = inputPaths[i];
                            if (onProgress != null)
                            {
                                onProgress(i, inputPaths.Count, Path.GetFileName(srcPath));
                            }

                            string openErr;
                            using (NativePdfDoc srcDoc = NativePdfDoc.Open(srcPath, out openErr))
                            {
                                if (srcDoc == null)
                                {
                                    res.SkippedWarnings.Add(Path.GetFileName(srcPath) + ": " + openErr);
                                    continue;
                                }

                                int cnt = FPDF_GetPageCount(srcDoc.Handle);
                                if (cnt <= 0)
                                {
                                    res.SkippedWarnings.Add(Path.GetFileName(srcPath) + ": 페이지가 없습니다.");
                                    continue;
                                }

                                int ok = FPDF_ImportPages(destDoc, srcDoc.Handle, null, destPageIdx);
                                if (ok == 0)
                                {
                                    res.SkippedWarnings.Add(Path.GetFileName(srcPath) + ": 페이지를 가져올 수 없습니다.");
                                    continue;
                                }

                                res.OriginalBytes += GetFileSizeSafe(srcPath);
                                destPageIdx += cnt;
                                mergedFileCount++;
                            }
                        }

                        if (mergedFileCount == 0 || destPageIdx == 0)
                        {
                            res.ErrorMessage = res.SkippedWarnings.Count > 0
                                ? res.SkippedWarnings[0]
                                : "병합할 수 있는 유효한 PDF 파일이 없습니다.";
                            return res;
                        }

                        string saveErr;
                        if (!SaveDocumentToFile(destDoc, tempOut, out saveErr))
                        {
                            res.ErrorMessage = saveErr;
                            return res;
                        }

                        res.PageCount = destPageIdx;
                    }
                    finally
                    {
                        FPDF_CloseDocument(destDoc);
                    }
                }

                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                string finalPath = FileFilterHelper.ResolveOutputPath(
                    outDir,
                    Path.GetFileNameWithoutExtension(outputPath),
                    ".pdf",
                    overwriteExisting);

                File.Copy(tempOut, finalPath, true);
                res.OutputPath = finalPath;
                res.OutputPaths.Add(finalPath);
                res.OutputBytes = GetFileSizeSafe(finalPath);
                res.Success = true;

                if (onProgress != null)
                {
                    onProgress(inputPaths.Count, inputPaths.Count, "완료");
                }
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
            }
            finally
            {
                TryDeleteDirectory(batchTemp);
                sw.Stop();
                res.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return res;
        }

        public static PdfOperationResult SplitPdf(
            string inputPath,
            PdfSplitOptions options,
            Func<bool> isCancelRequested,
            Action<int, int, string> onProgress)
        {
            PdfOperationResult res = new PdfOperationResult();
            Stopwatch sw = Stopwatch.StartNew();

            if (options == null)
            {
                options = new PdfSplitOptions();
            }

            string batchTemp = Path.Combine(Path.GetTempPath(), "OpenConvert_" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(batchTemp);
                res.OriginalBytes = GetFileSizeSafe(inputPath);

                string outDir = (options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
                    ? options.CustomOutputDir.Trim()
                    : Path.GetDirectoryName(inputPath);
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
                string baseName = Path.GetFileNameWithoutExtension(inputPath);

                lock (PdfiumLock)
                {
                    EnsureInitializedLocked();
                    string openErr;
                    using (NativePdfDoc srcDoc = NativePdfDoc.Open(inputPath, out openErr))
                    {
                        if (srcDoc == null)
                        {
                            res.ErrorMessage = openErr;
                            return res;
                        }

                        int totalPages = FPDF_GetPageCount(srcDoc.Handle);
                        if (totalPages <= 0)
                        {
                            res.ErrorMessage = "PDF에 페이지가 없습니다.";
                            return res;
                        }

                        List<SplitChunk> chunks = BuildSplitChunks(totalPages, options, baseName, out openErr);
                        if (chunks == null)
                        {
                            res.ErrorMessage = openErr;
                            return res;
                        }

                        for (int c = 0; c < chunks.Count; c++)
                        {
                            if (isCancelRequested != null && isCancelRequested())
                            {
                                res.Stopped = true;
                                return res;
                            }

                            SplitChunk chunk = chunks[c];
                            if (onProgress != null)
                            {
                                onProgress(c, chunks.Count, chunk.BaseFileName + ".pdf");
                            }

                            IntPtr destDoc = FPDF_CreateNewDocument();
                            if (destDoc == IntPtr.Zero)
                            {
                                res.ErrorMessage = "분할 PDF 문서를 생성할 수 없습니다.";
                                return res;
                            }

                            try
                            {
                                int ok = FPDF_ImportPagesByIndex(destDoc, srcDoc.Handle, chunk.ZeroBasedIndices, (uint)chunk.ZeroBasedIndices.Length, 0);
                                if (ok == 0)
                                {
                                    res.ErrorMessage = "페이지를 추출할 수 없습니다.";
                                    return res;
                                }

                                if (options.Rotation != PdfRotateOption.None)
                                {
                                    int rotDelta = (int)options.Rotation;
                                    int outCnt = FPDF_GetPageCount(destDoc);
                                    for (int p = 0; p < outCnt; p++)
                                    {
                                        IntPtr pg = FPDF_LoadPage(destDoc, p);
                                        if (pg != IntPtr.Zero)
                                        {
                                            try
                                            {
                                                int curRot = FPDFPage_GetRotation(pg);
                                                FPDFPage_SetRotation(pg, (curRot + rotDelta) & 3);
                                            }
                                            finally
                                            {
                                                FPDF_ClosePage(pg);
                                            }
                                        }
                                    }
                                }

                                string tempOut = Path.Combine(batchTemp, "part_" + c.ToString(CultureInfo.InvariantCulture) + ".pdf");
                                string saveErr;
                                if (!SaveDocumentToFile(destDoc, tempOut, out saveErr))
                                {
                                    res.ErrorMessage = saveErr;
                                    return res;
                                }

                                string finalPath = FileFilterHelper.ResolveOutputPath(outDir, chunk.BaseFileName, ".pdf", options.OverwriteExisting);
                                File.Copy(tempOut, finalPath, true);
                                res.OutputPaths.Add(finalPath);
                                res.OutputBytes += GetFileSizeSafe(finalPath);
                                res.PageCount += chunk.ZeroBasedIndices.Length;
                            }
                            finally
                            {
                                FPDF_CloseDocument(destDoc);
                            }
                        }

                        if (res.OutputPaths.Count > 0)
                        {
                            res.OutputPath = res.OutputPaths[0];
                            res.Success = true;
                        }
                        if (onProgress != null)
                        {
                            onProgress(chunks.Count, chunks.Count, "완료");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
            }
            finally
            {
                TryDeleteDirectory(batchTemp);
                sw.Stop();
                res.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return res;
        }

        private sealed class SplitChunk
        {
            public string BaseFileName;
            public int[] ZeroBasedIndices;
        }

        private static List<SplitChunk> BuildSplitChunks(int totalPages, PdfSplitOptions options, string baseName, out string error)
        {
            error = string.Empty;
            List<SplitChunk> chunks = new List<SplitChunk>();
            int pad = totalPages >= 1000 ? 4 : 3;
            string fmt = new string('0', pad);

            if (options.Mode == PdfSplitMode.ExtractRange)
            {
                if (string.IsNullOrEmpty(options.PageRangeSpec) || options.PageRangeSpec.Trim().Length == 0)
                {
                    error = "추출할 페이지 범위를 입력하십시오. (예: 1-3, 5, 8-10)";
                    return null;
                }

                List<int> oneBased;
                if (!FileFilterHelper.TryParsePageRanges(options.PageRangeSpec, totalPages, out oneBased, out error))
                {
                    return null;
                }

                int[] zeroBased = new int[oneBased.Count];
                for (int i = 0; i < oneBased.Count; i++)
                {
                    zeroBased[i] = oneBased[i] - 1;
                }

                SplitChunk ch = new SplitChunk();
                ch.BaseFileName = baseName + "_추출";
                ch.ZeroBasedIndices = zeroBased;
                chunks.Add(ch);
                return chunks;
            }

            if (options.Mode == PdfSplitMode.PerPage)
            {
                for (int p = 1; p <= totalPages; p++)
                {
                    SplitChunk ch = new SplitChunk();
                    ch.BaseFileName = baseName + "_p" + p.ToString(fmt, CultureInfo.InvariantCulture);
                    ch.ZeroBasedIndices = new int[] { p - 1 };
                    chunks.Add(ch);
                }
                return chunks;
            }

            int n = Math.Max(1, options.PagesPerChunk);
            int cur = 1;
            while (cur <= totalPages)
            {
                int end = Math.Min(totalPages, cur + n - 1);
                int count = end - cur + 1;
                int[] indices = new int[count];
                for (int i = 0; i < count; i++)
                {
                    indices[i] = (cur - 1) + i;
                }
                SplitChunk ch = new SplitChunk();
                ch.BaseFileName = baseName + "_" + cur.ToString(fmt, CultureInfo.InvariantCulture) + "-" + end.ToString(fmt, CultureInfo.InvariantCulture);
                ch.ZeroBasedIndices = indices;
                chunks.Add(ch);
                cur = end + 1;
            }

            return chunks;
        }

        // PDF 재렌더링 경량 압축 (150 DPI Q75 / 110 DPI Q55), 원본보다 커지면 원본 유지
        public static PdfOperationResult CompressPdf(
            string inputPath,
            string targetDir,
            PdfCompressLevel level,
            bool overwriteExisting,
            Func<bool> isCancelRequested,
            Action<int, int> onPageProgress)
        {
            PdfOperationResult res = new PdfOperationResult();
            Stopwatch sw = Stopwatch.StartNew();

            int dpi = (level == PdfCompressLevel.Strong110Dpi) ? 110 : 150;
            long jpegQuality = (level == PdfCompressLevel.Strong110Dpi) ? 55L : 75L;

            string batchTemp = Path.Combine(Path.GetTempPath(), "OpenConvert_" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(batchTemp);
                res.OriginalBytes = GetFileSizeSafe(inputPath);
                string tempOut = Path.Combine(batchTemp, "compressed.pdf");

                lock (PdfiumLock)
                {
                    EnsureInitializedLocked();
                    string openErr;
                    using (NativePdfDoc srcDoc = NativePdfDoc.Open(inputPath, out openErr))
                    {
                        if (srcDoc == null)
                        {
                            res.ErrorMessage = openErr;
                            return res;
                        }

                        int pageCount = FPDF_GetPageCount(srcDoc.Handle);
                        if (pageCount <= 0)
                        {
                            res.ErrorMessage = "PDF에 페이지가 없습니다.";
                            return res;
                        }

                        res.PageCount = pageCount;
                        using (ImagePdfEngine.JpegPdfWriter writer = new ImagePdfEngine.JpegPdfWriter(tempOut))
                        {
                            for (int p = 0; p < pageCount; p++)
                            {
                                if (isCancelRequested != null && isCancelRequested())
                                {
                                    res.Stopped = true;
                                    return res;
                                }

                                if (onPageProgress != null)
                                {
                                    onPageProgress(p, pageCount);
                                }

                                IntPtr page = FPDF_LoadPage(srcDoc.Handle, p);
                                if (page == IntPtr.Zero)
                                {
                                    continue;
                                }

                                try
                                {
                                    double ptW = FPDF_GetPageWidth(page);
                                    double ptH = FPDF_GetPageHeight(page);
                                    if (ptW < 10.0) ptW = 595.28;
                                    if (ptH < 10.0) ptH = 841.89;

                                    using (Bitmap bmp = RenderPageToBitmapLocked(page, ptW, ptH, dpi))
                                    {
                                        byte[] jpg = ImagePdfEngine.EncodeBitmapToJpegBytes(bmp, jpegQuality);
                                        writer.AddJpegPage((float)ptW, (float)ptH, 0f, 0f, (float)ptW, (float)ptH, jpg, bmp.Width, bmp.Height, false);
                                    }
                                }
                                finally
                                {
                                    FPDF_ClosePage(page);
                                }
                            }

                            writer.Finish();
                        }
                    }
                }

                long compressedBytes = GetFileSizeSafe(tempOut);
                if (compressedBytes <= 0)
                {
                    res.ErrorMessage = "압축된 PDF 파일이 생성되지 않았습니다.";
                    return res;
                }

                // 압축 결과가 원본보다 크거나 같으면 원본 유지 (용량 증가 방지)
                if (res.OriginalBytes > 0 && compressedBytes >= res.OriginalBytes)
                {
                    res.Success = true;
                    res.KeptOriginal = true;
                    res.OutputPath = inputPath;
                    res.OutputBytes = res.OriginalBytes;
                    if (onPageProgress != null)
                    {
                        onPageProgress(res.PageCount, res.PageCount);
                    }
                    return res;
                }

                string outDir = !string.IsNullOrEmpty(targetDir) ? targetDir : Path.GetDirectoryName(inputPath);
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                string baseName = Path.GetFileNameWithoutExtension(inputPath);
                string finalBase = overwriteExisting ? baseName : (baseName + "_압축");
                string finalPath = FileFilterHelper.ResolveOutputPath(outDir, finalBase, ".pdf", overwriteExisting);

                // 덮어쓰기 대상이 원본과 동일 경로여도 안전하게 복사
                File.Copy(tempOut, finalPath, true);
                res.OutputPath = finalPath;
                res.OutputPaths.Add(finalPath);
                res.OutputBytes = compressedBytes;
                res.Success = true;

                if (onPageProgress != null)
                {
                    onPageProgress(res.PageCount, res.PageCount);
                }
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
            }
            finally
            {
                TryDeleteDirectory(batchTemp);
                sw.Stop();
                res.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return res;
        }

        public static PdfOperationResult RenderPdfToImages(
            string inputPath,
            PdfToImageOptions options,
            Func<bool> isCancelRequested,
            Action<int, int> onPageProgress)
        {
            PdfOperationResult res = new PdfOperationResult();
            Stopwatch sw = Stopwatch.StartNew();

            if (options == null)
            {
                options = new PdfToImageOptions();
            }

            int dpi = options.Dpi;
            if (dpi < 72) dpi = 150;
            if (dpi > 600) dpi = 300;
            string ext = (options.Format == PdfImageFormatOption.Png) ? ".png" : ".jpg";

            try
            {
                res.OriginalBytes = GetFileSizeSafe(inputPath);

                lock (PdfiumLock)
                {
                    EnsureInitializedLocked();
                    string openErr;
                    using (NativePdfDoc srcDoc = NativePdfDoc.Open(inputPath, out openErr))
                    {
                        if (srcDoc == null)
                        {
                            res.ErrorMessage = openErr;
                            return res;
                        }

                        int totalPages = FPDF_GetPageCount(srcDoc.Handle);
                        if (totalPages <= 0)
                        {
                            res.ErrorMessage = "PDF에 페이지가 없습니다.";
                            return res;
                        }

                        List<int> targetPages;
                        if (!FileFilterHelper.TryParsePageRanges(options.PageRangeSpec, totalPages, out targetPages, out openErr))
                        {
                            res.ErrorMessage = openErr;
                            return res;
                        }

                        string baseDir = (options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
                            ? options.CustomOutputDir.Trim()
                            : Path.GetDirectoryName(inputPath);
                        string baseName = Path.GetFileNameWithoutExtension(inputPath);
                        string outDir = (options.CreateSubfolderForMultiPage && targetPages.Count > 1)
                            ? Path.Combine(baseDir, baseName + "_이미지")
                            : baseDir;

                        if (!Directory.Exists(outDir))
                        {
                            Directory.CreateDirectory(outDir);
                        }

                        int pad = totalPages >= 1000 ? 4 : 3;
                        string numFmt = new string('0', pad);

                        for (int i = 0; i < targetPages.Count; i++)
                        {
                            if (isCancelRequested != null && isCancelRequested())
                            {
                                res.Stopped = true;
                                return res;
                            }

                            if (onPageProgress != null)
                            {
                                onPageProgress(i, targetPages.Count);
                            }

                            int oneBasedPage = targetPages[i];
                            IntPtr page = FPDF_LoadPage(srcDoc.Handle, oneBasedPage - 1);
                            if (page == IntPtr.Zero)
                            {
                                continue;
                            }

                            try
                            {
                                double ptW = FPDF_GetPageWidth(page);
                                double ptH = FPDF_GetPageHeight(page);
                                if (ptW < 10.0) ptW = 595.28;
                                if (ptH < 10.0) ptH = 841.89;

                                string pageBase = baseName + "_" + oneBasedPage.ToString(numFmt, CultureInfo.InvariantCulture);
                                string finalPath = FileFilterHelper.ResolveOutputPath(outDir, pageBase, ext, options.OverwriteExisting);

                                using (Bitmap bmp = RenderPageToBitmapLocked(page, ptW, ptH, dpi))
                                {
                                    if (options.Format == PdfImageFormatOption.Png)
                                    {
                                        bmp.Save(finalPath, ImageFormat.Png);
                                    }
                                    else
                                    {
                                        byte[] jpgBytes = ImagePdfEngine.EncodeBitmapToJpegBytes(bmp, 90L);
                                        File.WriteAllBytes(finalPath, jpgBytes);
                                    }
                                }

                                res.OutputPaths.Add(finalPath);
                                res.OutputBytes += GetFileSizeSafe(finalPath);
                                res.PageCount++;
                            }
                            finally
                            {
                                FPDF_ClosePage(page);
                            }
                        }

                        if (res.OutputPaths.Count > 0)
                        {
                            res.OutputPath = res.OutputPaths[0];
                            res.Success = true;
                        }
                        if (onPageProgress != null)
                        {
                            onPageProgress(targetPages.Count, targetPages.Count);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
            }
            finally
            {
                sw.Stop();
                res.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return res;
        }

        private static Bitmap RenderPageToBitmapLocked(IntPtr page, double ptW, double ptH, int dpi)
        {
            double scale = dpi / 72.0;
            int pxW = Math.Max(1, (int)Math.Round(ptW * scale));
            int pxH = Math.Max(1, (int)Math.Round(ptH * scale));

            if (pxW > MaxRenderPixelDim || pxH > MaxRenderPixelDim)
            {
                double clamp = Math.Min((double)MaxRenderPixelDim / pxW, (double)MaxRenderPixelDim / pxH);
                pxW = Math.Max(1, (int)Math.Round(pxW * clamp));
                pxH = Math.Max(1, (int)Math.Round(pxH * clamp));
            }

            IntPtr fpdfBmp = FPDFBitmap_CreateEx(pxW, pxH, FpdfBitmapBgrx, IntPtr.Zero, 0);
            if (fpdfBmp == IntPtr.Zero)
            {
                throw new OutOfMemoryException("PDF 페이지 렌더링 비트맵을 할당할 수 없습니다.");
            }

            try
            {
                FPDFBitmap_FillRect(fpdfBmp, 0, 0, pxW, pxH, 0xFFFFFFFFu);
                FPDF_RenderPageBitmap(fpdfBmp, page, 0, 0, pxW, pxH, 0, FpdfAnnot | FpdfPrinting);

                IntPtr srcBuf = FPDFBitmap_GetBuffer(fpdfBmp);
                int srcStride = FPDFBitmap_GetStride(fpdfBmp);

                Bitmap bmp = new Bitmap(pxW, pxH, PixelFormat.Format32bppRgb);
                BitmapData bd = bmp.LockBits(new Rectangle(0, 0, pxW, pxH), ImageLockMode.WriteOnly, PixelFormat.Format32bppRgb);
                try
                {
                    int rowBytes = Math.Min(srcStride, Math.Abs(bd.Stride));
                    byte[] row = new byte[rowBytes];
                    for (int y = 0; y < pxH; y++)
                    {
                        IntPtr srcPtr = new IntPtr(srcBuf.ToInt64() + (long)y * srcStride);
                        IntPtr dstPtr = new IntPtr(bd.Scan0.ToInt64() + (long)y * bd.Stride);
                        Marshal.Copy(srcPtr, row, 0, rowBytes);
                        Marshal.Copy(row, 0, dstPtr, rowBytes);
                    }
                }
                finally
                {
                    bmp.UnlockBits(bd);
                }

                bmp.SetResolution(dpi, dpi);
                return bmp;
            }
            finally
            {
                FPDFBitmap_Destroy(fpdfBmp);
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
    }
}

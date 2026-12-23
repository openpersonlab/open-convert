using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;

namespace OpenConvert
{
    public static class WordPdfConverter
    {
        private const int WdAlertsNone = 0;
        private const int WdDoNotSaveChanges = 0;
        private const int WdOpenFormatAuto = 0;
        private const int WdExportFormatPdf = 17;
        private const int WdExportOptimizeForPrint = 0;
        private const int WdExportOptimizeForOnScreen = 1;
        private const int WdExportAllDocument = 0;
        private const int WdExportDocumentContent = 0;
        private const int WdExportCreateNoBookmarks = 0;
        private const int WdExportCreateHeadingBookmarks = 1;
        private const int MsoAutomationSecurityForceDisable = 3;

        public static bool IsWordInstalled()
        {
            try
            {
                return Type.GetTypeFromProgID("Word.Application") != null;
            }
            catch
            {
                return false;
            }
        }

        public static string GetWordStatusLabel()
        {
            if (!IsWordInstalled())
            {
                return "MS Word 미설치";
            }

            try
            {
                using (RegistryKey key = Registry.ClassesRoot.OpenSubKey("Word.Application\\CurVer"))
                {
                    if (key != null)
                    {
                        object val = key.GetValue(string.Empty);
                        if (val != null)
                        {
                            string curVer = val.ToString();
                            int dot = curVer.LastIndexOf('.');
                            if (dot >= 0 && dot + 1 < curVer.Length)
                            {
                                return "MS Word 연동 가능 (v" + curVer.Substring(dot + 1) + ")";
                            }
                        }
                    }
                }
            }
            catch
            {
            }

            return "MS Word 연동 가능";
        }

        public static Thread StartBatchAsync(
            IList<QueueItem> items,
            ConversionOptions options,
            Func<bool> isCancelRequested,
            Action<int, QueueItem> onItemUpdated,
            Action<bool, string> onBatchCompleted)
        {
            Thread worker = new Thread(delegate()
            {
                string fatalError = null;
                bool cancelled = false;
                try
                {
                    cancelled = RunBatchOnStaThread(items, options, isCancelRequested, onItemUpdated);
                }
                catch (Exception ex)
                {
                    fatalError = FormatComError(ex);
                }
                finally
                {
                    if (onBatchCompleted != null)
                    {
                        onBatchCompleted(cancelled, fatalError);
                    }
                }
            });

            worker.SetApartmentState(ApartmentState.STA);
            worker.IsBackground = true;
            worker.Name = "OpenConvert-WordSTA";
            worker.Start();
            return worker;
        }

        // 자동 검증 및 동기 호출용: 항상 전용 STA 스레드에서 실행하고 종료까지 대기
        public static void ConvertBatchSync(
            IList<QueueItem> items,
            ConversionOptions options,
            Func<bool> isCancelRequested,
            Action<int, QueueItem> onItemUpdated)
        {
            Exception captured = null;
            Thread worker = new Thread(delegate()
            {
                try
                {
                    RunBatchOnStaThread(items, options, isCancelRequested, onItemUpdated);
                }
                catch (Exception ex)
                {
                    captured = ex;
                }
            });

            worker.SetApartmentState(ApartmentState.STA);
            worker.IsBackground = true;
            worker.Name = "OpenConvert-WordSTASync";
            worker.Start();
            worker.Join();

            if (captured != null)
            {
                throw new InvalidOperationException(FormatComError(captured), captured);
            }
        }

        private static bool RunBatchOnStaThread(
            IList<QueueItem> items,
            ConversionOptions options,
            Func<bool> isCancelRequested,
            Action<int, QueueItem> onItemUpdated)
        {
            if (items == null || items.Count == 0)
            {
                return false;
            }

            if (options.UseCustomOutputDir && !string.IsNullOrEmpty(options.CustomOutputDir))
            {
                Directory.CreateDirectory(options.CustomOutputDir);
            }

            bool cancelled = false;
            object wordApp = null;
            object documents = null;
            string batchTempRoot = Path.Combine(Path.GetTempPath(), "OpenConvert_" + Guid.NewGuid().ToString("N"));
            object outputPathLock = new object();

            try
            {
                Directory.CreateDirectory(batchTempRoot);

                List<int> fastIndices = new List<int>();
                List<int> wordIndices = new List<int>();

                for (int i = 0; i < items.Count; i++)
                {
                    if (FastDocxPdfEngine.IsEligibleCandidate(items[i].SourcePath, options))
                    {
                        fastIndices.Add(i);
                    }
                    else
                    {
                        wordIndices.Add(i);
                    }
                }

                // 1단계: 순수 텍스트·표 .docx 초고속 직접 엔진 (멀티코어 병렬 처리, Word 미실행)
                if (fastIndices.Count > 0)
                {
                    List<int> fallbackToWord = new List<int>();
                    bool fastCancelled = RunFastBatchParallel(
                        items,
                        fastIndices,
                        options,
                        batchTempRoot,
                        outputPathLock,
                        isCancelRequested,
                        onItemUpdated,
                        fallbackToWord);

                    if (fallbackToWord.Count > 0)
                    {
                        wordIndices.AddRange(fallbackToWord);
                        wordIndices.Sort();
                    }

                    if (fastCancelled)
                    {
                        cancelled = true;
                        for (int k = 0; k < wordIndices.Count; k++)
                        {
                            int wi = wordIndices[k];
                            if (items[wi].Status == QueueItemStatus.Waiting)
                            {
                                items[wi].Status = QueueItemStatus.Stopped;
                                items[wi].Note = "사용자 요청으로 중지됨";
                                NotifyUpdated(onItemUpdated, wi, items[wi]);
                            }
                        }
                        return true;
                    }
                }

                // 2단계: 이미지·도형·수식 .docx, .doc, .rtf, 고화질 프리셋 -> 단일 Word COM 재사용
                if (wordIndices.Count == 0)
                {
                    return false;
                }

                Type wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null)
                {
                    throw new InvalidOperationException("Microsoft Word가 설치되어 있지 않습니다. 이미지·복합 서식 문서 또는 고화질 프리셋에는 MS Word가 필요합니다.");
                }

                WordSession session = CreateWordSessionWithRetry(wordType);
                wordApp = session.App;
                documents = session.Documents;

                for (int w = 0; w < wordIndices.Count; w++)
                {
                    int i = wordIndices[w];
                    QueueItem item = items[i];

                    if (isCancelRequested != null && isCancelRequested())
                    {
                        cancelled = true;
                        for (int j = w; j < wordIndices.Count; j++)
                        {
                            int rem = wordIndices[j];
                            if (items[rem].Status == QueueItemStatus.Waiting)
                            {
                                items[rem].Status = QueueItemStatus.Stopped;
                                items[rem].Note = "사용자 요청으로 중지됨";
                                NotifyUpdated(onItemUpdated, rem, items[rem]);
                            }
                        }
                        break;
                    }

                    item.Status = QueueItemStatus.Converting;
                    item.Note = string.Empty;
                    NotifyUpdated(onItemUpdated, i, item);

                    ConversionResult result = ConvertSingleDocument(documents, item.SourcePath, options, batchTempRoot, i, outputPathLock);

                    item.OriginalSize = result.OriginalSize > 0 ? result.OriginalSize : item.OriginalSize;
                    item.ElapsedMs = result.ElapsedMs;
                    item.OptimizedImageCount = result.OptimizedImageCount;

                    if (result.Success)
                    {
                        item.Status = QueueItemStatus.Completed;
                        item.OutputPath = result.OutputPath;
                        item.PdfSize = result.PdfSize;
                        item.Note = result.OptimizedImageCount > 0
                            ? "이미지 " + result.OptimizedImageCount.ToString() + "건 경량화"
                            : string.Empty;
                    }
                    else
                    {
                        item.Status = QueueItemStatus.Failed;
                        item.OutputPath = string.Empty;
                        item.PdfSize = 0;
                        item.Note = string.IsNullOrEmpty(result.ErrorMessage) ? "변환 실패" : result.ErrorMessage;
                    }

                    NotifyUpdated(onItemUpdated, i, item);
                }
            }
            finally
            {
                ReleaseComQuietly(documents);
                documents = null;

                if (wordApp != null)
                {
                    try
                    {
                        ComInvoke(wordApp, "Quit", new object[] { WdDoNotSaveChanges, Type.Missing, Type.Missing });
                    }
                    catch
                    {
                    }
                    ReleaseComQuietly(wordApp);
                    wordApp = null;
                }

                // RCW 정리로 백그라운드 WINWORD.EXE가 즉시 종료되도록 보장
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // Word 종료 완료 후 배치 임시 루트를 최종 정리
                DeleteTempDirWithRetry(batchTempRoot, 10, 150);
            }

            return cancelled;
        }

        private static bool RunFastBatchParallel(
            IList<QueueItem> items,
            List<int> fastIndices,
            ConversionOptions options,
            string batchTempRoot,
            object outputPathLock,
            Func<bool> isCancelRequested,
            Action<int, QueueItem> onItemUpdated,
            List<int> fallbackToWord)
        {
            int workerCount = Math.Min(fastIndices.Count, Math.Max(1, Math.Min(Environment.ProcessorCount, 6)));
            int nextCursor = -1;
            bool anyCancelled = false;
            object fallbackLock = new object();

            Thread[] workers = new Thread[workerCount];
            for (int w = 0; w < workerCount; w++)
            {
                workers[w] = new Thread(delegate()
                {
                    while (true)
                    {
                        int slot = Interlocked.Increment(ref nextCursor);
                        if (slot >= fastIndices.Count)
                        {
                            return;
                        }

                        int itemIndex = fastIndices[slot];
                        QueueItem item = items[itemIndex];

                        if (isCancelRequested != null && isCancelRequested())
                        {
                            anyCancelled = true;
                            item.Status = QueueItemStatus.Stopped;
                            item.Note = "사용자 요청으로 중지됨";
                            NotifyUpdated(onItemUpdated, itemIndex, item);
                            continue;
                        }

                        item.Status = QueueItemStatus.Converting;
                        item.Note = "초고속 엔진";
                        NotifyUpdated(onItemUpdated, itemIndex, item);

                        bool needsWordFallback = false;
                        ConversionResult res = ConvertFastSingleDocument(
                            item.SourcePath,
                            options,
                            batchTempRoot,
                            itemIndex,
                            outputPathLock,
                            isCancelRequested,
                            out needsWordFallback);

                        if (res.Stopped)
                        {
                            anyCancelled = true;
                            item.Status = QueueItemStatus.Stopped;
                            item.ElapsedMs = res.ElapsedMs;
                            item.Note = "사용자 요청으로 중지됨";
                            NotifyUpdated(onItemUpdated, itemIndex, item);
                        }
                        else if (needsWordFallback)
                        {
                            item.Status = QueueItemStatus.Waiting;
                            item.Note = "Word 정밀 변환 대기";
                            lock (fallbackLock)
                            {
                                fallbackToWord.Add(itemIndex);
                            }
                            NotifyUpdated(onItemUpdated, itemIndex, item);
                        }
                        else if (res.Success)
                        {
                            item.OriginalSize = res.OriginalSize > 0 ? res.OriginalSize : item.OriginalSize;
                            item.ElapsedMs = res.ElapsedMs;
                            item.Status = QueueItemStatus.Completed;
                            item.OutputPath = res.OutputPath;
                            item.PdfSize = res.PdfSize;
                            item.Note = "초고속 엔진";
                            NotifyUpdated(onItemUpdated, itemIndex, item);
                        }
                        else
                        {
                            item.ElapsedMs = res.ElapsedMs;
                            item.Status = QueueItemStatus.Failed;
                            item.OutputPath = string.Empty;
                            item.PdfSize = 0;
                            item.Note = string.IsNullOrEmpty(res.ErrorMessage) ? "변환 실패" : res.ErrorMessage;
                            NotifyUpdated(onItemUpdated, itemIndex, item);
                        }
                    }
                });

                workers[w].IsBackground = true;
                workers[w].Name = "OpenConvert-Fast-" + w.ToString();
                workers[w].Start();
            }

            for (int w = 0; w < workerCount; w++)
            {
                workers[w].Join();
            }

            return anyCancelled;
        }

        private static ConversionResult ConvertFastSingleDocument(
            string sourcePath,
            ConversionOptions options,
            string batchTempRoot,
            int fileIndex,
            object outputPathLock,
            Func<bool> isCancelRequested,
            out bool needsWordFallback)
        {
            needsWordFallback = false;
            ConversionResult result = new ConversionResult();
            Stopwatch sw = Stopwatch.StartNew();
            string tempDir = null;

            try
            {
                if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
                {
                    result.Success = false;
                    result.ErrorMessage = "원본 파일을 찾을 수 없습니다.";
                    return result;
                }

                result.OriginalSize = new FileInfo(sourcePath).Length;
                tempDir = Path.Combine(batchTempRoot, "fast_" + fileIndex.ToString());
                Directory.CreateDirectory(tempDir);

                string tempInputPath = Path.Combine(tempDir, "input.docx");
                string tempPdfPath = Path.Combine(tempDir, "output.pdf");

                CopyFileAllowingSharedWrite(sourcePath, tempInputPath);

                bool converted = FastDocxPdfEngine.TryConvert(tempInputPath, tempPdfPath, options, isCancelRequested);
                if (!converted)
                {
                    needsWordFallback = true;
                    return result;
                }

                if (!File.Exists(tempPdfPath) || new FileInfo(tempPdfPath).Length <= 0)
                {
                    needsWordFallback = true;
                    return result;
                }

                long pdfBytes = new FileInfo(tempPdfPath).Length;
                string finalPdfPath;
                lock (outputPathLock)
                {
                    finalPdfPath = FileFilterHelper.ResolveOutputPdfPath(sourcePath, options);
                    string finalDir = Path.GetDirectoryName(finalPdfPath);
                    if (!string.IsNullOrEmpty(finalDir) && !Directory.Exists(finalDir))
                    {
                        Directory.CreateDirectory(finalDir);
                    }
                    File.Copy(tempPdfPath, finalPdfPath, true);
                }

                result.Success = true;
                result.OutputPath = finalPdfPath;
                result.PdfSize = pdfBytes;
            }
            catch (OperationCanceledException)
            {
                result.Stopped = true;
            }
            catch
            {
                // 예기치 않은 비표준 OOXML 구조 시 Word COM으로 안전 폴백
                needsWordFallback = true;
            }
            finally
            {
                DeleteTempDirWithRetry(tempDir, 5, 80);
                sw.Stop();
                result.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return result;
        }

        private sealed class WordSession
        {
            public object App;
            public object Documents;
        }

        private static WordSession CreateWordSessionWithRetry(Type wordType)
        {
            const int maxAttempts = 6;
            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                object app = null;
                object docs = null;
                try
                {
                    app = Activator.CreateInstance(wordType);
                    ConfigureWordApplication(app);
                    docs = ComGet(app, "Documents");

                    WordSession session = new WordSession();
                    session.App = app;
                    session.Documents = docs;
                    return session;
                }
                catch (Exception ex)
                {
                    ReleaseComQuietly(docs);
                    ReleaseComQuietly(app);

                    COMException comEx = UnwrapComException(ex);
                    if (comEx == null || !IsTransientComStartupError(comEx) || attempt == maxAttempts)
                    {
                        throw;
                    }

                    Thread.Sleep(350 * attempt);
                }
            }

            throw new InvalidOperationException("Microsoft Word COM 인스턴스를 초기화할 수 없습니다.");
        }

        private static bool IsTransientComStartupError(COMException comEx)
        {
            uint hr = (uint)comEx.ErrorCode;
            return hr == 0x80010114u  // RPC_E_INVALID_OBJECT (직전 WINWORD 종료 직후 경합)
                || hr == 0x80010108u  // RPC_E_DISCONNECTED
                || hr == 0x80010001u  // RPC_E_CALL_REJECTED
                || hr == 0x8001010Au  // RPC_E_SERVERCALL_RETRYLATER
                || hr == 0x800706BAu  // RPC_S_SERVER_UNAVAILABLE
                || hr == 0x80080005u; // CO_E_SERVER_EXEC_FAILURE
        }

        private static void ConfigureWordApplication(object wordApp)
        {
            ComSet(wordApp, "Visible", false);
            ComSet(wordApp, "DisplayAlerts", WdAlertsNone);
            ComSet(wordApp, "ScreenUpdating", false);

            // 악성 매크로 자동 실행 차단 (전역 Options 레지스트리는 변경하지 않음)
            try
            {
                ComSet(wordApp, "AutomationSecurity", MsoAutomationSecurityForceDisable);
            }
            catch
            {
            }
        }

        private static ConversionResult ConvertSingleDocument(object documents, string sourcePath, ConversionOptions options, string batchTempRoot, int fileIndex, object outputPathLock)
        {
            ConversionResult result = new ConversionResult();
            Stopwatch sw = Stopwatch.StartNew();
            string tempDir = null;
            object doc = null;

            try
            {
                if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
                {
                    result.Success = false;
                    result.ErrorMessage = "원본 파일을 찾을 수 없습니다.";
                    return result;
                }

                result.OriginalSize = new FileInfo(sourcePath).Length;

                // %TEMP%\OpenConvert_<batchGuid>\<idx> 로컬 스테이징 (NAS 지연 제거 · 열린 문서 읽기 허용 · 원본 보호)
                tempDir = Path.Combine(batchTempRoot, "item_" + fileIndex.ToString());
                Directory.CreateDirectory(tempDir);

                string ext = Path.GetExtension(sourcePath);
                if (string.IsNullOrEmpty(ext))
                {
                    ext = ".docx";
                }

                string tempInputPath = Path.Combine(tempDir, "input" + ext);
                string tempPdfPath = Path.Combine(tempDir, "output.pdf");

                CopyFileAllowingSharedWrite(sourcePath, tempInputPath);

                int optimizedImages = 0;
                DocxImageOptimizer.OptimizeIfNeeded(tempInputPath, options.Preset, out optimizedImages);
                result.OptimizedImageCount = optimizedImages;

                // 암호·손상·인코딩 팝업 없이 읽기 전용 열기
                object[] openArgs = new object[]
                {
                    tempInputPath,
                    false,          // ConfirmConversions
                    true,           // ReadOnly
                    false,          // AddToRecentFiles
                    string.Empty,   // PasswordDocument
                    string.Empty,   // PasswordTemplate
                    false,          // Revert
                    string.Empty,   // WritePasswordDocument
                    string.Empty,   // WritePasswordTemplate
                    WdOpenFormatAuto,
                    Type.Missing,   // Encoding
                    false,          // Visible
                    false,          // OpenAndRepair
                    Type.Missing,   // DocumentDirection
                    true,           // NoEncodingDialog
                    Type.Missing    // XMLTransform
                };

                doc = InvokeWithBusyRetry<object>(delegate()
                {
                    return ComInvoke(documents, "Open", openArgs);
                });

                // 문서 단위 맞춤법·문법 실시간 검사 부하 제거
                SuppressDocumentProofing(doc);

                int optimizeFor = (options.Preset == ConversionPreset.HighQuality)
                    ? WdExportOptimizeForPrint
                    : WdExportOptimizeForOnScreen;
                bool docStructureTags = (options.Preset == ConversionPreset.HighQuality);
                int bookmarks = options.IncludeBookmarks
                    ? WdExportCreateHeadingBookmarks
                    : WdExportCreateNoBookmarks;

                object[] exportArgs = new object[]
                {
                    tempPdfPath,
                    WdExportFormatPdf,
                    false,              // OpenAfterExport
                    optimizeFor,
                    WdExportAllDocument,
                    1,                  // From
                    1,                  // To
                    WdExportDocumentContent,
                    false,              // IncludeDocProps
                    false,              // KeepIRM
                    bookmarks,
                    docStructureTags,
                    false,              // BitmapMissingFonts
                    false               // UseISO19005_1
                };

                InvokeWithBusyRetry<object>(delegate()
                {
                    return ComInvoke(doc, "ExportAsFixedFormat", exportArgs);
                });

                // PDF 완성 검증 후 최종 경로로 안전 저장
                if (!File.Exists(tempPdfPath))
                {
                    result.Success = false;
                    result.ErrorMessage = "PDF 파일이 생성되지 않았습니다.";
                    return result;
                }

                long pdfBytes = new FileInfo(tempPdfPath).Length;
                if (pdfBytes <= 0)
                {
                    result.Success = false;
                    result.ErrorMessage = "생성된 PDF 파일이 비어 있습니다.";
                    return result;
                }

                string finalPdfPath;
                lock (outputPathLock)
                {
                    finalPdfPath = FileFilterHelper.ResolveOutputPdfPath(sourcePath, options);
                    string finalDir = Path.GetDirectoryName(finalPdfPath);
                    if (!string.IsNullOrEmpty(finalDir) && !Directory.Exists(finalDir))
                    {
                        Directory.CreateDirectory(finalDir);
                    }

                    // 드라이브 간 이동(C: -> D:)과 덮어쓰기 모두 안전하게 처리
                    File.Copy(tempPdfPath, finalPdfPath, true);
                }

                result.Success = true;
                result.OutputPath = finalPdfPath;
                result.PdfSize = pdfBytes;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.ErrorMessage = FormatComError(ex);
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        ComInvoke(doc, "Close", new object[] { WdDoNotSaveChanges, Type.Missing, Type.Missing });
                    }
                    catch
                    {
                    }
                    ReleaseComQuietly(doc);
                    doc = null;
                }

                DeleteTempDirWithRetry(tempDir, 5, 100);
                sw.Stop();
                result.ElapsedMs = sw.ElapsedMilliseconds;
            }

            return result;
        }

        private static object ComGet(object target, string propertyName)
        {
            return target.GetType().InvokeMember(propertyName, BindingFlags.GetProperty, null, target, null);
        }

        private static void ComSet(object target, string propertyName, object value)
        {
            target.GetType().InvokeMember(propertyName, BindingFlags.SetProperty, null, target, new object[] { value });
        }

        private static object ComInvoke(object target, string methodName, object[] args)
        {
            return target.GetType().InvokeMember(methodName, BindingFlags.InvokeMethod, null, target, args);
        }

        private static void SuppressDocumentProofing(object doc)
        {
            try { ComSet(doc, "ShowSpellingErrors", false); } catch { }
            try { ComSet(doc, "ShowGrammaticalErrors", false); } catch { }
            try { ComSet(doc, "SpellingChecked", true); } catch { }
            try { ComSet(doc, "GrammarChecked", true); } catch { }
        }

        private static void CopyFileAllowingSharedWrite(string sourcePath, string destPath)
        {
            // 원본이 이미 Word에 열려 있어도 읽기 공유로 복사
            using (FileStream input = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (FileStream output = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                input.CopyTo(output);
            }
        }

        private static T InvokeWithBusyRetry<T>(Func<T> action)
        {
            const int maxAttempts = 4;
            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                try
                {
                    return action();
                }
                catch (Exception ex)
                {
                    COMException comEx = UnwrapComException(ex);
                    bool isBusy = false;
                    if (comEx != null)
                    {
                        uint hr = (uint)comEx.ErrorCode;
                        isBusy = (hr == 0x80010001u || hr == 0x8001010Au);
                    }
                    if (!isBusy || attempt == maxAttempts)
                    {
                        throw;
                    }
                    Thread.Sleep(250 * attempt);
                }
            }
            return default(T);
        }

        private static COMException UnwrapComException(Exception ex)
        {
            Exception current = ex;
            while (current != null)
            {
                COMException comEx = current as COMException;
                if (comEx != null)
                {
                    return comEx;
                }
                current = current.InnerException;
            }
            return null;
        }

        private static void ReleaseComQuietly(object comObj)
        {
            if (comObj == null)
            {
                return;
            }
            try
            {
                if (Marshal.IsComObject(comObj))
                {
                    Marshal.FinalReleaseComObject(comObj);
                }
            }
            catch
            {
            }
        }

        private static void DeleteTempDirWithRetry(string tempDir, int maxAttempts, int delayMs)
        {
            if (string.IsNullOrEmpty(tempDir) || !Directory.Exists(tempDir))
            {
                return;
            }

            for (int attempt = 0; attempt < maxAttempts; attempt++)
            {
                try
                {
                    Directory.Delete(tempDir, true);
                    return;
                }
                catch
                {
                    Thread.Sleep(delayMs);
                }
            }
        }

        private static void NotifyUpdated(Action<int, QueueItem> callback, int index, QueueItem item)
        {
            if (callback != null)
            {
                callback(index, item);
            }
        }

        private static string FormatComError(Exception ex)
        {
            if (ex == null)
            {
                return "알 수 없는 오류가 발생했습니다.";
            }

            COMException comEx = UnwrapComException(ex);
            if (comEx != null)
            {
                uint hr = (uint)comEx.ErrorCode;
                if (hr == 0x800A1520u)
                {
                    return "암호가 설정된 문서는 변환할 수 없습니다.";
                }
                if (hr == 0x800A1436u || hr == 0x800A16A0u)
                {
                    return "문서가 손상되었거나 열 수 없는 형식입니다.";
                }
                if (hr == 0x80040154u)
                {
                    return "Microsoft Word COM 구성 요소를 찾을 수 없습니다.";
                }
            }

            Exception leaf = ex;
            while (leaf is TargetInvocationException && leaf.InnerException != null)
            {
                leaf = leaf.InnerException;
            }

            string msg = leaf.Message;
            if (string.IsNullOrEmpty(msg))
            {
                return "변환 중 오류가 발생했습니다.";
            }

            msg = msg.Replace("\r", " ").Replace("\n", " ").Trim();
            if (msg.Length > 120)
            {
                msg = msg.Substring(0, 120) + "...";
            }
            return msg;
        }
    }
}

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using dnGREP.Common;
using dnGREP.Common.IO;
using NLog;

namespace dnGREP.Engines.Word
{
    /// <summary>
    /// Process-wide Microsoft Word automation host. Word COM is not safe to run as many
    /// parallel <c>Word.Application</c> instances, and it must run on an STA thread.
    /// </summary>
    internal sealed class WordAutomationHost
    {
        private static readonly Logger logger = LogManager.GetCurrentClassLogger();
        private static readonly Lazy<WordAutomationHost> instance = new(() => new WordAutomationHost());

        private readonly BlockingCollection<ExtractJob> jobs = new();
        private readonly object startLock = new();
        private readonly object MISSING_VALUE = Missing.Value;
        private const int msoAutomationSecurityForceDisable = 3;
        private const int wdDoNotSaveChanges = 0;
        private const int wdAlertsNone = 0;

        private Thread? staThread;
        private Type? wordType;
        private object? wordApplication;
        private object? wordDocuments;
        private volatile int wordProcessId;
        private volatile bool wordProcessOwned;
        private volatile bool isLoaded;

        public static WordAutomationHost Instance => instance.Value;

        private WordAutomationHost()
        {
            try
            {
                wordType = Type.GetTypeFromProgID("Word.Application");
            }
            catch (Exception ex)
            {
                wordType = null;
                logger.Error(ex, "Failed to initialize Word.");
            }

            AppDomain.CurrentDomain.ProcessExit += (_, _) => Shutdown();
        }

        public bool IsWordAvailable => wordType != null;

        public string ExtractText(string wordFilePath, bool applyStringMap, PauseCancelToken pauseCancelToken, TimeSpan timeout)
        {
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word is not available.");
            }

            EnsureStaThread();

            ExtractJob job = new(wordFilePath, applyStringMap);
            try
            {
                jobs.Add(job);
            }
            catch (InvalidOperationException)
            {
                throw new InvalidOperationException("Word automation host is shutting down.");
            }

            // Queue wait is not part of the per-file timeout. Word is serialized, so a later
            // file can sit in the queue while the previous document is still opening.
            while (!job.Started.IsSet && !job.Done.IsSet)
            {
                if (pauseCancelToken.IsCancellationRequested)
                {
                    job.Abandoned = true;
                    throw new OperationCanceledException(pauseCancelToken.CancellationToken);
                }

                Thread? worker = staThread;
                if (worker == null || !worker.IsAlive)
                {
                    job.Abandoned = true;
                    throw new InvalidOperationException("Word automation thread is not running.");
                }

                job.Started.Wait(200);
            }

            Stopwatch elapsed = Stopwatch.StartNew();
            while (!job.Done.IsSet)
            {
                if (pauseCancelToken.IsCancellationRequested)
                {
                    job.Abandoned = true;
                    RecoverFromStuckCom("cancel");
                    throw new OperationCanceledException(pauseCancelToken.CancellationToken);
                }

                TimeSpan remaining = timeout - elapsed.Elapsed;
                if (remaining <= TimeSpan.Zero)
                {
                    if (job.Done.IsSet)
                    {
                        break;
                    }

                    job.Abandoned = true;
                    RecoverFromStuckCom("timeout");
                    throw new TimeoutException($"Word text extraction timed out after {timeout.TotalSeconds:0} seconds");
                }

                int waitMs = (int)Math.Min(200, Math.Max(1, remaining.TotalMilliseconds));
                job.Done.Wait(waitMs);
            }

            if (job.Error != null)
            {
                throw job.Error;
            }

            return job.Text ?? string.Empty;
        }

        public void Shutdown()
        {
            RecoverFromStuckCom("shutdown");
        }

        private void EnsureStaThread()
        {
            lock (startLock)
            {
                if (staThread != null && staThread.IsAlive)
                {
                    return;
                }

                staThread = new Thread(StaLoop)
                {
                    IsBackground = true,
                    Name = "dnGrep Word COM",
                };
                staThread.SetApartmentState(ApartmentState.STA);
                staThread.Start();
            }
        }

        private void StaLoop()
        {
            try
            {
                foreach (ExtractJob job in jobs.GetConsumingEnumerable())
                {
                    if (job.Abandoned)
                    {
                        job.Started.Set();
                        job.Done.Set();
                        continue;
                    }

                    job.Started.Set();
                    try
                    {
                        job.Text = ExtractOnStaThread(job.FilePath, job.ApplyStringMap);
                    }
                    catch (Exception ex)
                    {
                        job.Error = ex;
                        // A single bad document must not tear down Word. Reloading WINWORD
                        // for every failed .doc is what made .doc search crawl.
                        if (IsWordAutomationBroken(ex))
                        {
                            isLoaded = false;
                        }
                    }
                    finally
                    {
                        job.Done.Set();
                    }

                    PumpMessages();
                }
            }
            catch (ObjectDisposedException)
            {
            }
            finally
            {
                QuitWord();
            }
        }

        private string ExtractOnStaThread(string wordFilePath, bool applyStringMap)
        {
            LoadWord();
            if (!isLoaded || wordDocuments == null)
            {
                throw new InvalidOperationException("Failed to load Microsoft Word.");
            }

            object? wordDocument = null;
            try
            {
                wordDocument = OpenDocument(wordFilePath, true);
                if (wordDocument == null)
                {
                    throw new InvalidOperationException("Document read failed");
                }

                if (IsProtectedViewDocument(wordDocument))
                {
                    throw new InvalidOperationException(Utils.ProtectedViewWordExtractMessage);
                }

                object? range;
                object? text;
                try
                {
                    range = GetProperty(wordDocument, "Content");
                    text = range != null ? GetProperty(range, "Text") : null;
                }
                catch (Exception ex) when (HasProtectedViewWindows())
                {
                    throw new InvalidOperationException(Utils.ProtectedViewWordExtractMessage, ex);
                }

                string docText = Utils.CleanLineBreaks(text?.ToString() ?? string.Empty);

                if (applyStringMap)
                {
                    StringMap subs = GrepSettings.Instance.GetSubstitutionStrings();
                    docText = subs.ReplaceAllKeys(docText);
                }

                return docText;
            }
            finally
            {
                if (wordDocument != null)
                {
                    try
                    {
                        CloseDocument(wordDocument);
                    }
                    catch (Exception ex)
                    {
                        logger.Error(ex, "Failed to close Word document '{0}'", wordFilePath);
                    }

                    try
                    {
                        Marshal.ReleaseComObject(wordDocument);
                    }
                    catch (Exception ex)
                    {
                        logger.Debug(ex, "Failed to release Word document COM object");
                    }
                }

                CloseProtectedViewWindows();
            }
        }

        private static bool IsWordAutomationBroken(Exception ex)
        {
            for (Exception? current = ex; current != null; current = current.InnerException)
            {
                if (current is InvalidCastException)
                {
                    return true;
                }

                if (current is COMException comException && IsRpcFailure(comException.ErrorCode))
                {
                    return true;
                }

                if (current is InvalidOperationException &&
                    current.Message.Contains("Failed to load Microsoft Word", StringComparison.Ordinal))
                {
                    return true;
                }
            }

            return false;
        }

        private static bool IsRpcFailure(int errorCode)
        {
            uint hr = unchecked((uint)errorCode);
            return hr is 0x80010108 or 0x800706BA or 0x800706BE or 0x800706BF or 0x80010012 or 0x800401FD or 0x80080005;
        }

        private void CloseProtectedViewWindows()
        {
            if (wordApplication == null)
            {
                return;
            }

            try
            {
                object? windows = GetProperty(wordApplication, "ProtectedViewWindows");
                if (windows == null)
                {
                    return;
                }

                int count = Convert.ToInt32(GetProperty(windows, "Count"));
                for (int i = count; i >= 1; i--)
                {
                    object? window = windows.GetType().InvokeMember("Item", BindingFlags.InvokeMethod,
                        null, windows, [i]);
                    if (window == null)
                    {
                        continue;
                    }

                    try
                    {
                        window.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, window, []);
                    }
                    catch (Exception ex)
                    {
                        logger.Debug(ex, "Failed to close a Word Protected View window");
                    }
                    finally
                    {
                        try
                        {
                            Marshal.ReleaseComObject(window);
                        }
                        catch (Exception ex)
                        {
                            logger.Debug(ex, "Failed to release a Protected View window");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                logger.Debug(ex, "Could not close Word Protected View windows");
            }
        }

        private void LoadWord()
        {
            if (isLoaded && wordApplication != null && wordDocuments != null)
            {
                return;
            }

            QuitWord();

            if (wordType == null)
            {
                return;
            }

            HashSet<int> existingWordProcesses = GetWinWordProcessIds();

            wordApplication = Activator.CreateInstance(wordType);
            if (wordApplication == null)
            {
                return;
            }

            SetProperty(wordApplication, "Visible", false);
            SetProperty(wordApplication, "DisplayAlerts", wdAlertsNone);
            SetProperty(wordApplication, "ConfirmConversions", false);
            SetProperty(wordApplication, "AutomationSecurity", msoAutomationSecurityForceDisable);

            try
            {
                SetProperty(wordApplication, "ScreenUpdating", false);
            }
            catch (Exception ex)
            {
                logger.Debug(ex, "Word.Application.ScreenUpdating is not available");
            }

            wordDocuments = wordApplication.GetType().InvokeMember("Documents", BindingFlags.GetProperty,
                null, wordApplication, null);

            CaptureWordProcessId(existingWordProcesses);
            isLoaded = wordDocuments != null;
        }

        private void CaptureWordProcessId(HashSet<int> existingWordProcesses)
        {
            wordProcessId = 0;
            wordProcessOwned = false;

            int pid = TryGetWordProcessIdFromWindow();
            if (pid == 0)
            {
                pid = FindNewWinWordProcessId(existingWordProcesses) ?? 0;
            }

            if (pid == 0)
            {
                return;
            }

            wordProcessId = pid;
            // Do not kill a WINWORD.EXE that was already running; Word COM can attach to it.
            wordProcessOwned = !existingWordProcesses.Contains(pid);
        }

        private int TryGetWordProcessIdFromWindow()
        {
            if (wordApplication == null)
            {
                return 0;
            }

            try
            {
                object? hwndValue = GetProperty(wordApplication, "Hwnd");
                int hwnd = Convert.ToInt32(hwndValue);
                if (hwnd == 0)
                {
                    return 0;
                }

                _ = GetWindowThreadProcessId(new IntPtr(hwnd), out uint processId);
                return (int)processId;
            }
            catch (Exception ex)
            {
                logger.Debug(ex, "Could not read Word.Application.Hwnd");
                return 0;
            }
        }

        private bool HasProtectedViewWindows()
        {
            if (wordApplication == null)
            {
                return false;
            }

            try
            {
                object? windows = GetProperty(wordApplication, "ProtectedViewWindows");
                if (windows == null)
                {
                    return false;
                }

                object? count = GetProperty(windows, "Count");
                return Convert.ToInt32(count) > 0;
            }
            catch (Exception ex)
            {
                logger.Debug(ex, "Could not read Word.Application.ProtectedViewWindows");
                return false;
            }
        }

        private static bool IsProtectedViewDocument(object wordDocument)
        {
            string typeName = wordDocument.GetType().Name;
            return typeName.Contains("ProtectedView", StringComparison.OrdinalIgnoreCase);
        }

        private object? OpenDocument(string path, bool readOnly)
        {
            if (wordDocuments == null)
            {
                return null;
            }

            if (path.Length > 255)
            {
                path = PathEx.GetShort83Path(path);
            }

            // ConfirmConversions false, password strings empty, Visible false, OpenAndRepair false,
            // NoEncodingDialog true: fail the file instead of waiting on a hidden dialog.
            return wordDocuments.GetType().InvokeMember("Open", BindingFlags.InvokeMethod,
                null, wordDocuments,
                [
                    path,
                    false,
                    readOnly,
                    false,
                    string.Empty,
                    string.Empty,
                    MISSING_VALUE,
                    string.Empty,
                    string.Empty,
                    MISSING_VALUE,
                    MISSING_VALUE,
                    false,
                    false,
                    MISSING_VALUE,
                    true,
                    MISSING_VALUE
                ]);
        }

        private void RecoverFromStuckCom(string reason)
        {
            logger.Warn("Recovering Word automation after {0}", reason);
            KillOwnedWordProcess();
            isLoaded = false;
        }

        private void KillOwnedWordProcess()
        {
            int pid = wordProcessId;
            bool owned = wordProcessOwned;
            wordProcessId = 0;
            wordProcessOwned = false;
            if (pid == 0 || !owned)
            {
                return;
            }

            try
            {
                using Process process = Process.GetProcessById(pid);
                if (!process.HasExited &&
                    process.ProcessName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase))
                {
                    process.Kill(entireProcessTree: true);
                    process.WaitForExit(5000);
                }
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception)
            {
                logger.Debug(ex, "Word process {0} was already gone", pid);
            }
        }

        private void QuitWord()
        {
            if (wordApplication != null)
            {
                try
                {
                    wordApplication.GetType().InvokeMember("Quit", BindingFlags.InvokeMethod, null,
                        wordApplication, [wdDoNotSaveChanges]);
                }
                catch (Exception ex)
                {
                    logger.Debug(ex, "Failed to quit Word.");
                }

                try
                {
                    Marshal.ReleaseComObject(wordApplication);
                }
                catch (Exception ex)
                {
                    logger.Debug(ex, "Failed to release Word.Application");
                }
            }

            wordApplication = null;
            wordDocuments = null;
            isLoaded = false;
            wordProcessId = 0;
            wordProcessOwned = false;
        }

        private static HashSet<int> GetWinWordProcessIds()
        {
            HashSet<int> ids = [];
            foreach (Process process in Process.GetProcessesByName("WINWORD"))
            {
                ids.Add(process.Id);
                process.Dispose();
            }
            return ids;
        }

        private static int? FindNewWinWordProcessId(HashSet<int> existing)
        {
            int? found = null;
            foreach (Process process in Process.GetProcessesByName("WINWORD"))
            {
                int id = process.Id;
                process.Dispose();
                if (existing.Contains(id))
                {
                    continue;
                }

                if (found != null)
                {
                    // More than one new WINWORD appeared; do not guess which one to kill.
                    return null;
                }

                found = id;
            }
            return found;
        }

        private static void CloseDocument(object doc)
        {
            doc.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, doc,
                [wdDoNotSaveChanges]);
        }

        private static object? GetProperty(object obj, string prop)
        {
            return obj.GetType().InvokeMember(prop, BindingFlags.GetProperty, null, obj, []);
        }

        private static void SetProperty(object obj, string prop, object value)
        {
            obj.GetType().InvokeMember(prop, BindingFlags.SetProperty, null, obj, [value]);
        }

        private static void PumpMessages()
        {
            while (PeekMessage(out MSG msg, IntPtr.Zero, 0, 0, 1))
            {
                TranslateMessage(ref msg);
                DispatchMessage(ref msg);
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public int ptX;
            public int ptY;
        }

        [DllImport("user32.dll")]
        private static extern bool PeekMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

        [DllImport("user32.dll")]
        private static extern bool TranslateMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        private static extern IntPtr DispatchMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        private sealed class ExtractJob(string filePath, bool applyStringMap)
        {
            public string FilePath { get; } = filePath;
            public bool ApplyStringMap { get; } = applyStringMap;
            public ManualResetEventSlim Started { get; } = new(false);
            public ManualResetEventSlim Done { get; } = new(false);
            public string? Text { get; set; }
            public Exception? Error { get; set; }
            public volatile bool Abandoned;
        }
    }
}

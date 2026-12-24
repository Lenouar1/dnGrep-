using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;
using dnGREP.Common;
using NLog;
using Resources = dnGREP.Localization.Properties.Resources;

namespace dnGREP.Engines.Word
{
    /// <summary>
    /// Based on a MicrosoftWordPlugin class for AstroGrep by Curtis Beard. Thank you!
    /// </summary>
    public class GrepEngineWord : GrepEngineBase, IGrepPluginEngine, IDisposable
    {
        private static readonly Logger logger = LogManager.GetCurrentClassLogger();

        #region Initialization and disposal
        public GrepEngineWord()
        {
            if (!WordAutomationHost.Instance.IsWordAvailable)
            {
                logger.Error("Failed to initialize Word.");
            }
        }

        /// <summary>
        /// Handles disposing of the object.
        /// </summary>
        public void Dispose()
        {
            GC.SuppressFinalize(this);
            Unload();
        }

        /// <summary>
        /// Destructor. Calls Dispose().
        /// </summary>
        ~GrepEngineWord()
        {
            Dispose();
        }

        #endregion

        public List<string> DefaultFileExtensions => ["doc"];

        public bool IsSearchOnly => true;

        public bool PreviewPlainText { get; set; }

        public bool ApplyStringMap { get; set; }

        public List<GrepSearchResult> Search(string wordFilePath, string searchPattern, SearchType searchType,
            GrepSearchOption searchOptions, Encoding encoding, PauseCancelToken pauseCancelToken)
        {
            string cacheFolder = Path.Combine(Utils.GetCacheFolder(), "dnGREP-Word");
            if (!Directory.Exists(cacheFolder))
                Directory.CreateDirectory(cacheFolder);

            // get the unique filename for this file using SHA256
            // if the same file exists multiple places in the search tree, all will use the same temp file
            string cacheFileName = Utils.GetPluginCacheFileName(wordFilePath, pauseCancelToken);
            if (string.IsNullOrEmpty(cacheFileName))
            {
                logger.Error(Utils.CacheHashFailedMessage + $": '{wordFilePath}'");
                return
                [
                    new(wordFilePath, searchPattern, Utils.CacheHashFailedMessage, false)
                ];
            }

            string cacheFilePath = Utils.ResolvePluginCacheFilePath(cacheFolder, cacheFileName, wordFilePath);
            try
            {
                // Extract text
                if (!ExtractText(wordFilePath, cacheFilePath, pauseCancelToken) || !File.Exists(cacheFilePath))
                {
                    logger.Error(Resources.Error_DocumentReadFailed + $": '{wordFilePath}'");
                    return
                    [
                        new(wordFilePath, searchPattern, Resources.Error_DocumentReadFailed, false)
                    ];
                }
            }
            catch (OperationCanceledException)
            {
                return [];
            }
            catch (Exception ex)
            {
                logger.Error(ex, "Failed to search inside Word file '{0}'", wordFilePath);
                return
                [
                    new(wordFilePath, searchPattern, ex.Message, false)
                ];
            }

            return SearchPlainTextFile(wordFilePath, cacheFilePath, searchPattern, searchType, searchOptions, encoding, pauseCancelToken);
        }

        // the stream version will get called if the file is in an archive
        public List<GrepSearchResult> Search(Stream input, FileData fileData, string searchPattern,
            SearchType searchType, GrepSearchOption searchOptions, Encoding encoding, PauseCancelToken pauseCancelToken)
        {
            string cacheFolder = Path.Combine(Utils.GetCacheFolder(), "dnGREP-Word");
            if (!Directory.Exists(cacheFolder))
                Directory.CreateDirectory(cacheFolder);

            // the filePath may contain the partial path of the directory structure in the archive
            string fileName = Path.GetFileName(fileData.FullName);

            // get the unique filename for this file using SHA256
            // if the same file exists multiple places in the search tree, all will use the same temp file
            string cacheFileName = Utils.GetPluginCacheFileName(input, fileData, pauseCancelToken);
            if (string.IsNullOrEmpty(cacheFileName))
            {
                logger.Error(Utils.CacheHashFailedMessage + $": '{fileData.FullName}'");
                return
                [
                    new(fileData.FullName, searchPattern, Utils.CacheHashFailedMessage, false)
                ];
            }

            string cacheFilePath = Utils.ResolvePluginCacheFilePath(cacheFolder, cacheFileName, fileData.FullName, input);

            List<GrepSearchResult> results = [];
            if (!File.Exists(cacheFilePath))
            {
                // write the stream to a temp folder, and run the file version of the search
                string tempFolder = Path.Combine(Utils.GetTempFolder(), "dnGREP-Word");
                if (!Directory.Exists(tempFolder))
                    Directory.CreateDirectory(tempFolder);

                // ensure each temp file is unique, even if the file name exists elsewhere in the search tree
                string extractFileName = Path.GetFileNameWithoutExtension(fileName) + "_" + Path.GetFileNameWithoutExtension(Path.GetRandomFileName()) + ".doc";
                string tempDocFilePath = Path.Combine(tempFolder, extractFileName);

                using (var fileStream = File.Create(tempDocFilePath))
                {
                    input.Seek(0, SeekOrigin.Begin);
                    input.CopyTo(fileStream);
                }

                // Extract text
                try
                {
                    if (!ExtractText(tempDocFilePath, cacheFilePath, pauseCancelToken) || !File.Exists(cacheFilePath))
                    {
                        logger.Error(Resources.Error_DocumentReadFailed + $": '{fileData.FullName}'");
                        return
                        [
                            new(fileData.FullName, searchPattern, Resources.Error_DocumentReadFailed, false)
                        ];
                    }
                }
                catch (OperationCanceledException)
                {
                    return [];
                }
                catch (Exception ex)
                {
                    logger.Error(ex, "Failed to search inside Word file '{0}'", fileData.FullName);
                    return
                    [
                        new(fileData.FullName, searchPattern, ex.Message, false)
                    ];
                }
            }

            results = SearchPlainTextFile(fileData.FullName, cacheFilePath, searchPattern, searchType, searchOptions, encoding, pauseCancelToken);

            bool isInArchive = fileData.FullName.Contains(ArchiveDirectory.ArchiveSeparator, StringComparison.Ordinal);
            if (isInArchive && results.Count > 0)
            {
                foreach (GrepSearchResult gsr in results)
                {
                    gsr.FileNameDisplayed = fileData.FullName;
                }
            }
            return results;
        }

        private List<GrepSearchResult> SearchPlainTextFile(string wordFilePath, string textFilePath, string searchPattern, SearchType searchType,
            GrepSearchOption searchOptions, Encoding encoding, PauseCancelToken pauseCancelToken)
        {
            IGrepEngine? engine = null;
            try
            {
                // GrepCore cannot check encoding of the original word file. If the encoding parameter is not default
                // then it is the user-specified code page.  If the encoding parameter *is* the default,
                // then it most likely not been set, so get the encoding of the extracted text file:
                if (encoding == Encoding.Default)
                    encoding = Utils.GetFileEncoding(textFilePath);

                string text;
                using (StreamReader sr = new(textFilePath, encoding, detectEncodingFromByteOrderMarks: false))
                {
                    text = sr.ReadToEnd();
                }

                pauseCancelToken.WaitWhilePausedOrThrowIfCancellationRequested();

                engine = GrepEngineFactory.GetSearchEngine(textFilePath, initParams, FileFilter, searchType);
                if (engine != null)
                {
                    using Stream inputStream = new MemoryStream(encoding.GetBytes(text));
                    List<GrepSearchResult> results = engine.Search(inputStream, new(textFilePath), searchPattern,
                        searchType, searchOptions, encoding, pauseCancelToken);

                    if (results.Count > 0)
                    {
                        inputStream.Seek(0, SeekOrigin.Begin);
                        using (StreamReader streamReader = new(inputStream, encoding, false, 4096, true))
                        {
                            foreach (var result in results)
                            {
                                result.SearchResults = Utils.GetLinesEx(streamReader, result.Matches, initParams.LinesBefore, initParams.LinesAfter, true);
                            }
                        }

                        foreach (GrepSearchResult result in results)
                        {
                            result.FileInfo = new(wordFilePath);
                            result.IsReadOnlyFileType = true;
                            result.FileNameDisplayed = wordFilePath;
                            if (PreviewPlainText)
                            {
                                result.FileInfo.TempFile = textFilePath;
                            }
                            result.FileNameReal = wordFilePath;
                        }
                    }

                    return results;
                }
            }
            catch (OperationCanceledException)
            {
                // expected exception
            }
            catch (Exception ex)
            {
                logger.Error(ex, $"Failed to search inside Word file: '{wordFilePath}'");
                return
                [
                    new(wordFilePath, searchPattern, ex.Message, false)
                ];
            }
            finally
            {
                if (engine != null)
                {
                    GrepEngineFactory.ReturnToPool(textFilePath, engine);
                }
            }
            return [];
        }

        private bool ExtractText(string wordFilePath, string cacheFilePath, PauseCancelToken pauseCancelToken)
        {
            if (string.IsNullOrEmpty(cacheFilePath))
            {
                return false;
            }

            if (File.Exists(cacheFilePath))
            {
                string cachedText = File.ReadAllText(cacheFilePath);
                if (!Utils.IsEmptyExtractedText(cachedText))
                {
                    return true;
                }

                throw new InvalidOperationException(Utils.EmptyWordExtractMessage);
            }

            string failurePath = cacheFilePath + ".failed";
            if (File.Exists(failurePath))
            {
                string previousFailure = File.ReadAllText(failurePath);
                throw new InvalidOperationException(string.IsNullOrWhiteSpace(previousFailure)
                    ? Resources.Error_DocumentReadFailed
                    : previousFailure);
            }

            if (!WordAutomationHost.Instance.IsWordAvailable)
            {
                return false;
            }

            string extractPath = wordFilePath;
            string? localCopy = null;
            try
            {
                if (Utils.IsPathOnRemovableDrive(wordFilePath))
                {
                    localCopy = CopyRemovableDocumentToLocalTemp(wordFilePath);
                    extractPath = localCopy;
                }

                string docText = WordAutomationHost.Instance.ExtractText(
                    extractPath, ApplyStringMap, pauseCancelToken, ExtractionGuard.DefaultTimeout);

                if (Utils.IsEmptyExtractedText(docText))
                {
                    bool markOfTheWeb = Utils.HasMarkOfTheWeb(wordFilePath);
                    string message = markOfTheWeb ? Utils.ProtectedViewWordExtractMessage : Utils.EmptyWordExtractMessage;
                    if (!markOfTheWeb)
                    {
                        File.WriteAllText(cacheFilePath, docText);
                    }
                    else
                    {
                        File.WriteAllText(failurePath, message);
                    }

                    throw new InvalidOperationException(message);
                }

                File.WriteAllText(cacheFilePath, docText);
                TryDeleteFile(failurePath);
                return File.Exists(cacheFilePath);
            }
            catch (Exception ex) when (ex is not OperationCanceledException and not TimeoutException)
            {
                if (ex is InvalidOperationException &&
                    (ex.Message == Utils.ProtectedViewWordExtractMessage ||
                     ex.Message == Utils.EmptyWordExtractMessage))
                {
                    throw;
                }

                try
                {
                    File.WriteAllText(failurePath, ex.Message);
                }
                catch (Exception writeEx) when (writeEx is IOException or UnauthorizedAccessException)
                {
                    logger.Debug(writeEx, "Could not write Word failure cache '{0}'", failurePath);
                }

                throw;
            }
            finally
            {
                if (localCopy != null)
                {
                    TryDeleteFile(localCopy);
                }
            }
        }

        private static string CopyRemovableDocumentToLocalTemp(string wordFilePath)
        {
            string tempFolder = Path.Combine(Utils.GetTempFolder(), "dnGREP-Word");
            Directory.CreateDirectory(tempFolder);
            string localCopy = Path.Combine(tempFolder,
                Path.GetFileNameWithoutExtension(wordFilePath) + "_" +
                Path.GetFileNameWithoutExtension(Path.GetRandomFileName()) +
                Path.GetExtension(wordFilePath));

            // Copy the file bytes only. Leaving Zone.Identifier behind avoids a Protected View
            // open from the stick, and Word then reads a local file instead of USB.
            File.Copy(wordFilePath, localCopy, overwrite: true);
            return localCopy;
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                logger.Debug(ex, "Could not delete temporary Word file '{0}'", path);
            }
        }

        public bool Replace(string sourceFile, string destinationFile, string searchPattern, string replacePattern, SearchType searchType,
            GrepSearchOption searchOptions, Encoding encoding, IEnumerable<GrepMatch> replaceItems, PauseCancelToken pauseCancelToken)
        {
            throw new Exception("The method or operation is not implemented.");
        }

        public Version? FrameworkVersion => Assembly.GetAssembly(typeof(IGrepEngine))?.GetName()?.Version;

        /// <summary>
        /// Unloads Microsoft Word.
        /// </summary>
        public void Unload()
        {
            // Keep the hidden Word instance warm between searches. Process exit shuts it down.
        }
    }
}

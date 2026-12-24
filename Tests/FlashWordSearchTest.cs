using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using dnGREP.Common;
using dnGREP.Engines.OpenXml;
using Xunit;

namespace Tests
{
    public class FlashWordSearchTest : IDisposable
    {
        private readonly string tempFolder;

        public FlashWordSearchTest()
        {
            tempFolder = Path.Combine(Path.GetTempPath(), "dnGrepFlashWordTest", Guid.NewGuid().ToString());
            Directory.CreateDirectory(tempFolder);
        }

        public void Dispose()
        {
            if (Directory.Exists(tempFolder))
            {
                Utils.DeleteFolder(tempFolder);
            }
        }

        [Fact]
        public void FailedHashDoesNotBuildAnEmptyCacheName()
        {
            string missing = Path.Combine(tempFolder, "missing-document.docx");

            Assert.Equal(string.Empty, Utils.HashSHA256(missing));
            Assert.Equal(string.Empty, Utils.GetTempTextFileName(missing));
            Assert.Equal(string.Empty, Utils.GetPluginCacheFileName(missing));
        }

        [Fact]
        public void MissingFileDoesNotGetASizeTimestampCacheName()
        {
            HashOption original = GrepSettings.Instance.Get<HashOption>(GrepSettings.Key.CacheFileHashType);
            try
            {
                GrepSettings.Instance.Set(GrepSettings.Key.CacheFileHashType, HashOption.SizeTimestamp);
                string missing = Path.Combine(tempFolder, "missing-sized.docx");

                Assert.Equal(string.Empty, Utils.GetPluginCacheFileName(missing));
            }
            finally
            {
                GrepSettings.Instance.Set(GrepSettings.Key.CacheFileHashType, original);
            }
        }

        [Fact]
        public void MaterializeSearchFilesEnumeratesALazyListOnce()
        {
            int enumerations = 0;
            IEnumerable<string> LazyFiles()
            {
                enumerations++;
                yield return Path.Combine(tempFolder, "one.docx");
                yield return Path.Combine(tempFolder, "two.docx");
            }

            IReadOnlyList<string> files = GrepCore.MaterializeSearchFiles(LazyFiles());
            Assert.Equal(2, files.Count);
            Assert.Equal(1, enumerations);

            _ = GrepCore.GetSearchMaxDegreeOfParallelism(-1, files);
            Assert.Equal(1, enumerations);
        }

        [Fact]
        public void ReadableFileStillGetsAHashCacheName()
        {
            string path = Path.Combine(tempFolder, "readable.docx");
            File.WriteAllText(path, "cache-key");

            string cacheName = Utils.GetTempTextFileName(path);
            Assert.False(string.IsNullOrEmpty(cacheName));
            Assert.DoesNotContain("readable.docx_.txt", cacheName);
            Assert.EndsWith(".txt", cacheName);
            Assert.Contains("readable.docx_", cacheName);
        }

        [Fact]
        public void RemovableDriveCapsUnboundedParallelism()
        {
            Assert.Equal(2, GrepCore.CapParallelismForRemovableDrive(-1, includesRemovableDrive: true));
            Assert.Equal(2, GrepCore.CapParallelismForRemovableDrive(8, includesRemovableDrive: true));
            Assert.Equal(1, GrepCore.CapParallelismForRemovableDrive(1, includesRemovableDrive: true));
            Assert.Equal(-1, GrepCore.CapParallelismForRemovableDrive(-1, includesRemovableDrive: false));
            Assert.Equal(8, GrepCore.CapParallelismForRemovableDrive(8, includesRemovableDrive: false));
        }

        [Fact]
        public void EmptyExtractedTextIsNotASuccessfulWordResult()
        {
            Assert.True(Utils.IsEmptyExtractedText(null));
            Assert.True(Utils.IsEmptyExtractedText(""));
            Assert.True(Utils.IsEmptyExtractedText(" \r\n\t"));
            Assert.False(Utils.IsEmptyExtractedText("found"));
        }

        [Fact]
        public void EnumerationFailuresAreRecordedAndDrained()
        {
            EnumerationFailures.Clear();
            EnumerationFailures.Record(@"E:\docs", 5, "Access denied");

            IReadOnlyList<EnumerationFailures.Failure> failures = EnumerationFailures.Drain();
            Assert.Single(failures);
            Assert.Equal(@"E:\docs", failures[0].Path);
            Assert.Contains("Failed to enumerate folder", failures[0].ToDisplayMessage());
            Assert.Empty(EnumerationFailures.Drain());
        }

        [Fact]
        public void LocalTempPathIsNotTreatedAsARemovableDrive()
        {
            string path = Path.Combine(tempFolder, "local.txt");
            File.WriteAllText(path, "local");

            Assert.False(Utils.IsPathOnRemovableDrive(path));
            Assert.False(Utils.AnyPathOnRemovableDrive([path]));
            Assert.Equal(-1, GrepCore.GetSearchMaxDegreeOfParallelism(-1, [path]));
        }

        [Fact]
        public void ExtractionGuardTimesOutAndHonorsCancel()
        {
            TimeoutException timeout = Assert.Throws<TimeoutException>(() =>
                ExtractionGuard.Run(() =>
                {
                    Thread.Sleep(TimeSpan.FromSeconds(5));
                    return 1;
                }, PauseCancelToken.None, TimeSpan.FromMilliseconds(200)));
            Assert.Contains("timed out", timeout.Message, StringComparison.OrdinalIgnoreCase);

            using PauseCancelTokenSource cts = new();
            Thread cancelThread = new(() =>
            {
                Thread.Sleep(100);
                cts.Cancel();
            })
            {
                IsBackground = true
            };
            cancelThread.Start();

            Assert.Throws<OperationCanceledException>(() =>
                ExtractionGuard.Run(() =>
                {
                    Thread.Sleep(TimeSpan.FromSeconds(5));
                    return 1;
                }, cts.Token, TimeSpan.FromSeconds(10)));

            cancelThread.Join(TimeSpan.FromSeconds(2));

            int observedCancel = 0;
            TimeoutException cooperativeTimeout = Assert.Throws<TimeoutException>(() =>
                ExtractionGuard.Run(token =>
                {
                    for (int i = 0; i < int.MaxValue; i++)
                    {
                        if (token.IsCancellationRequested)
                        {
                            Interlocked.Exchange(ref observedCancel, 1);
                            token.WaitWhilePausedOrThrowIfCancellationRequested();
                        }
                        Thread.Sleep(20);
                    }

                    return 0;
                }, PauseCancelToken.None, TimeSpan.FromMilliseconds(250)));
            Assert.Contains("timed out", cooperativeTimeout.Message, StringComparison.OrdinalIgnoreCase);

            SpinWait.SpinUntil(() => Volatile.Read(ref observedCancel) == 1, TimeSpan.FromSeconds(2));
            Assert.Equal(1, Volatile.Read(ref observedCancel));
        }

        [Fact]
        public void DocxWithoutStylesStillExtractsBodyText()
        {
            WordReader.Initialize();

            string path = Path.Combine(tempFolder, "no-styles.docx");
            WriteBodyDocumentWithoutStyles(path, "VISIBLE_BODY_TEXT");

            string text = Extract(path);
            Assert.Contains("VISIBLE_BODY_TEXT", text);
        }

        [Fact]
        public void ParallelTableExtractionKeepsCellsOnTheSameRow()
        {
            WordReader.Initialize();

            string first = Path.Combine(tempFolder, "table-a.docx");
            string second = Path.Combine(tempFolder, "table-b.docx");
            WriteTableDocument(first, "ALPHA_LEFT", "ALPHA_RIGHT");
            WriteTableDocument(second, "BETA_LEFT", "BETA_RIGHT");

            string expectedFirst = Extract(first);
            string expectedSecond = Extract(second);
            AssertTableRow(expectedFirst, "ALPHA_LEFT", "ALPHA_RIGHT", "BETA_LEFT");
            AssertTableRow(expectedSecond, "BETA_LEFT", "BETA_RIGHT", "ALPHA_LEFT");

            Parallel.For(0, 40, i =>
            {
                string path = (i % 2 == 0) ? first : second;
                string text = Extract(path);
                if (i % 2 == 0)
                {
                    AssertTableRow(text, "ALPHA_LEFT", "ALPHA_RIGHT", "BETA_LEFT");
                }
                else
                {
                    AssertTableRow(text, "BETA_LEFT", "BETA_RIGHT", "ALPHA_LEFT");
                }
            });
        }

        private static string Extract(string path)
        {
            using FileStream stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            return WordReader.ExtractWordText(stream, applyStringMap: false, PauseCancelToken.None);
        }

        private static void AssertTableRow(string text, string left, string right, string foreignToken)
        {
            Assert.DoesNotContain(foreignToken, text);
            string? row = text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
                .FirstOrDefault(line => line.Contains(left, StringComparison.Ordinal));
            Assert.False(string.IsNullOrEmpty(row), "Expected a table row containing " + left);
            Assert.Contains(right, row);
        }

        private static void WriteBodyDocumentWithoutStyles(string path, string bodyText)
        {
            using FileStream file = File.Create(path);
            using ZipArchive zip = new(file, ZipArchiveMode.Create);

            WriteEntry(zip, "[Content_Types].xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """);

            WriteEntry(zip, "_rels/.rels",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """);

            WriteEntry(zip, "word/document.xml",
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>{bodyText}</w:t></w:r></w:p>
                    <w:sectPr/>
                  </w:body>
                </w:document>
                """);
        }

        private static void WriteTableDocument(string path, string left, string right)
        {
            using FileStream file = File.Create(path);
            using ZipArchive zip = new(file, ZipArchiveMode.Create);

            WriteEntry(zip, "[Content_Types].xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
                </Types>
                """);

            WriteEntry(zip, "_rels/.rels",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """);

            WriteEntry(zip, "word/_rels/document.xml.rels",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);

            WriteEntry(zip, "word/styles.xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                    <w:name w:val="Normal"/>
                  </w:style>
                </w:styles>
                """);

            WriteEntry(zip, "word/document.xml",
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:tbl>
                      <w:tr>
                        <w:tc><w:p><w:r><w:t>{left}</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>{right}</w:t></w:r></w:p></w:tc>
                      </w:tr>
                    </w:tbl>
                    <w:sectPr/>
                  </w:body>
                </w:document>
                """);
        }

        private static void WriteEntry(ZipArchive zip, string name, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name);
            using Stream stream = entry.Open();
            using StreamWriter writer = new(stream, new UTF8Encoding(false));
            writer.Write(content);
        }
    }
}

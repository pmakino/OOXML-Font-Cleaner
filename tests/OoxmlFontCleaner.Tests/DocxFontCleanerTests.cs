using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using OoxmlFontCleaner.Core.Models;
using OoxmlFontCleaner.Core.Services;
using Xunit;

namespace OoxmlFontCleaner.Tests
{
    public sealed class DocxFontCleanerTests : IDisposable
    {
        private readonly string _tempDir;
        private readonly OoxmlFontAnalyzer _analyzer = new OoxmlFontAnalyzer();
        private readonly OoxmlFontCleanerService _cleaner = new OoxmlFontCleanerService();

        public DocxFontCleanerTests()
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "ooxml_docx_tests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDir);
        }

        public void Dispose()
        {
            if (Directory.Exists(_tempDir))
            {
                Directory.Delete(_tempDir, recursive: true);
            }
        }

        [Fact]
        public void Analyze_DetectsDocxEmbeddedFontsAndUsageStatus()
        {
            string docxPath = TestDocumentBuilder.CreateSampleDocx(_tempDir);

            DocumentInspectionResult result = _analyzer.Analyze(docxPath);

            Assert.False(result.HasError);
            Assert.Equal(DocumentFormat.Docx, result.Format);
            Assert.Equal(3, result.EmbeddedFonts.Count);

            Assert.Equal(FontUsageStatus.Used, result.EmbeddedFonts.Single(f => f.FontName == "Noto Sans JP").UsageStatus);
            Assert.Equal(FontUsageStatus.ThemeOrMasterOnly, result.EmbeddedFonts.Single(f => f.FontName == "StyleOnlyFont").UsageStatus);
            Assert.Equal(FontUsageStatus.Unused, result.EmbeddedFonts.Single(f => f.FontName == "CompletelyUnusedFont").UsageStatus);
        }

        [Fact]
        public void Clean_RemoveUnusedDocxFonts_PreservesFontMetadataAndUsedEmbedding()
        {
            string docxPath = TestDocumentBuilder.CreateSampleDocx(_tempDir);
            DocumentInspectionResult inspection = _analyzer.Analyze(docxPath);

            var unusedIds = new HashSet<string>(
                inspection.EmbeddedFonts.Where(f => f.IsUnusedInBody).Select(f => f.Id));

            CleanResult cleanResult = _cleaner.Clean(inspection, unusedIds, createBackup: true);

            Assert.True(cleanResult.Succeeded);
            Assert.Equal(2, cleanResult.RemovedFontCount);
            Assert.True(cleanResult.SavedBytes > 140_000);
            Assert.True(File.Exists(cleanResult.BackupFilePath));

            DocumentInspectionResult after = _analyzer.Analyze(docxPath);
            Assert.Single(after.EmbeddedFonts);
            Assert.Equal("Noto Sans JP", after.EmbeddedFonts[0].FontName);

            using (var zip = ZipFile.OpenRead(docxPath))
            {
                Assert.NotNull(zip.GetEntry("word/fonts/font1.odttf"));
                Assert.Null(zip.GetEntry("word/fonts/font2.odttf"));
                Assert.Null(zip.GetEntry("word/fonts/font3.odttf"));

                // fontTable.xml の <w:font> 要素自体は残り、embedRegular だけが消えていること
                XDocument fontTable = XDocument.Load(zip.GetEntry("word/fontTable.xml")!.Open());
                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                Assert.Equal(3, fontTable.Root!.Elements(w + "font").Count());
                XElement unusedFontEl = fontTable.Root!.Elements(w + "font")
                    .Single(e => e.Attribute(w + "name")?.Value == "CompletelyUnusedFont");
                Assert.Null(unusedFontEl.Element(w + "embedRegular"));

                // 一部の埋め込みが残っているので settings.xml の embedTrueTypeFonts は維持
                XDocument settings = XDocument.Load(zip.GetEntry("word/settings.xml")!.Open());
                Assert.NotNull(settings.Root!.Element(w + "embedTrueTypeFonts"));
            }
        }

        [Fact]
        public void Clean_RemoveAllDocxFonts_ClearsSettingsEmbedFlags()
        {
            string docxPath = TestDocumentBuilder.CreateSampleDocx(_tempDir);
            DocumentInspectionResult inspection = _analyzer.Analyze(docxPath);
            var allIds = new HashSet<string>(inspection.EmbeddedFonts.Select(f => f.Id));

            CleanResult cleanResult = _cleaner.Clean(inspection, allIds, createBackup: false);

            Assert.True(cleanResult.Succeeded);
            Assert.Equal(3, cleanResult.RemovedFontCount);
            Assert.True(cleanResult.SavedBytes > 200_000);

            using (var zip = ZipFile.OpenRead(docxPath))
            {
                XDocument settings = XDocument.Load(zip.GetEntry("word/settings.xml")!.Open());
                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                Assert.Null(settings.Root!.Element(w + "embedTrueTypeFonts"));
                Assert.Null(settings.Root!.Element(w + "embedSystemFonts"));
                Assert.Null(settings.Root!.Element(w + "saveSubsetFonts"));
                Assert.NotNull(settings.Root!.Element(w + "zoom"));
            }
        }

        [Fact]
        public void Analyze_ReturnsErrorForCorruptedOrUnsupportedFile()
        {
            string invalidPptx = Path.Combine(_tempDir, "broken.pptx");
            File.WriteAllText(invalidPptx, "not a zip archive");

            DocumentInspectionResult brokenResult = _analyzer.Analyze(invalidPptx);
            Assert.True(brokenResult.HasError);

            string txtPath = Path.Combine(_tempDir, "memo.txt");
            File.WriteAllText(txtPath, "hello");

            DocumentInspectionResult unsupportedResult = _analyzer.Analyze(txtPath);
            Assert.True(unsupportedResult.HasError);
            Assert.Equal(DocumentFormat.Unsupported, unsupportedResult.Format);
        }
    }
}

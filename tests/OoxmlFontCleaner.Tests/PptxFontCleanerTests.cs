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
    public sealed class PptxFontCleanerTests : IDisposable
    {
        private readonly string _tempDir;
        private readonly OoxmlFontAnalyzer _analyzer = new OoxmlFontAnalyzer();
        private readonly OoxmlFontCleanerService _cleaner = new OoxmlFontCleanerService();

        public PptxFontCleanerTests()
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "ooxml_pptx_tests_" + Guid.NewGuid().ToString("N"));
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
        public void Analyze_DetectsEmbeddedFontsUsageStatusAndOrphans()
        {
            string pptxPath = TestDocumentBuilder.CreateSamplePptx(_tempDir);

            DocumentInspectionResult result = _analyzer.Analyze(pptxPath);

            Assert.False(result.HasError);
            Assert.Equal(DocumentFormat.Pptx, result.Format);
            Assert.Equal(4, result.EmbeddedFonts.Count);

            EmbeddedFontInfo noto = result.EmbeddedFonts.Single(f => f.FontName == "Noto Sans JP");
            Assert.Equal(FontUsageStatus.Used, noto.UsageStatus);
            Assert.Equal(2, noto.Parts.Count);
            Assert.Equal("Regular, Bold", noto.StylesSummary);

            EmbeddedFontInfo masterOnly = result.EmbeddedFonts.Single(f => f.FontName == "MasterOnlyFont");
            Assert.Equal(FontUsageStatus.ThemeOrMasterOnly, masterOnly.UsageStatus);
            Assert.True(masterOnly.IsUnusedInBody);

            EmbeddedFontInfo unused = result.EmbeddedFonts.Single(f => f.FontName == "UnusedHugeFont");
            Assert.Equal(FontUsageStatus.Unused, unused.UsageStatus);
            Assert.True(unused.IsUnusedInBody);

            EmbeddedFontInfo orphan = result.EmbeddedFonts.Single(f => f.IsOrphaned);
            Assert.Equal(FontUsageStatus.Orphaned, orphan.UsageStatus);
            Assert.Contains("orphan99.fntdata", orphan.FontName);

            // サイズ降順に並んでいること
            Assert.Equal("UnusedHugeFont", result.EmbeddedFonts[0].FontName);
        }

        [Fact]
        public void Clean_RemoveUnusedFontsOnly_PreservesUsedFontAndXmlIntegrity()
        {
            string pptxPath = TestDocumentBuilder.CreateSamplePptx(_tempDir);
            DocumentInspectionResult inspection = _analyzer.Analyze(pptxPath);

            var unusedIds = new HashSet<string>(
                inspection.EmbeddedFonts.Where(f => f.IsUnusedInBody).Select(f => f.Id));

            CleanResult cleanResult = _cleaner.Clean(inspection, unusedIds, createBackup: true);

            Assert.True(cleanResult.Succeeded);
            Assert.Equal(3, cleanResult.RemovedFontCount);
            Assert.Equal(3, cleanResult.RemovedPartCount);
            Assert.True(cleanResult.SavedBytes > 150_000);
            Assert.NotNull(cleanResult.BackupFilePath);
            Assert.True(File.Exists(cleanResult.BackupFilePath));

            // 再解析して Noto Sans JP だけが残っていることを確認
            DocumentInspectionResult after = _analyzer.Analyze(pptxPath);
            Assert.False(after.HasError);
            Assert.Single(after.EmbeddedFonts);
            Assert.Equal("Noto Sans JP", after.EmbeddedFonts[0].FontName);
            Assert.Equal(2, after.EmbeddedFonts[0].Parts.Count);

            // XML 整合性チェック
            using (var zip = ZipFile.OpenRead(pptxPath))
            {
                Assert.NotNull(zip.GetEntry("ppt/fonts/font1.fntdata"));
                Assert.NotNull(zip.GetEntry("ppt/fonts/font2.fntdata"));
                Assert.Null(zip.GetEntry("ppt/fonts/font3.fntdata"));
                Assert.Null(zip.GetEntry("ppt/fonts/font4.fntdata"));
                Assert.Null(zip.GetEntry("ppt/fonts/orphan99.fntdata"));

                XDocument rels = XDocument.Load(zip.GetEntry("ppt/_rels/presentation.xml.rels")!.Open());
                List<string?> relIds = rels.Root!.Elements().Select(e => e.Attribute("Id")?.Value).ToList();
                Assert.Contains("rId1", relIds);
                Assert.Contains("rId10", relIds);
                Assert.Contains("rId11", relIds);
                Assert.DoesNotContain("rId12", relIds);
                Assert.DoesNotContain("rId13", relIds);

                XDocument ct = XDocument.Load(zip.GetEntry("[Content_Types].xml")!.Open());
                List<string?> overrides = ct.Root!.Elements()
                    .Where(e => e.Name.LocalName == "Override")
                    .Select(e => e.Attribute("PartName")?.Value)
                    .ToList();
                Assert.Contains("/ppt/fonts/font1.fntdata", overrides);
                Assert.DoesNotContain("/ppt/fonts/font3.fntdata", overrides);
                Assert.DoesNotContain("/ppt/fonts/font4.fntdata", overrides);
            }
        }

        [Fact]
        public void Clean_RemoveAllFonts_RemovesEmbeddedFontLstAndEmbedFlag()
        {
            string pptxPath = TestDocumentBuilder.CreateSamplePptx(_tempDir);
            DocumentInspectionResult inspection = _analyzer.Analyze(pptxPath);
            var allIds = new HashSet<string>(inspection.EmbeddedFonts.Select(f => f.Id));

            CleanResult cleanResult = _cleaner.Clean(inspection, allIds, createBackup: false);

            Assert.True(cleanResult.Succeeded);
            Assert.Null(cleanResult.BackupFilePath);
            Assert.Equal(4, cleanResult.RemovedFontCount);
            Assert.Equal(5, cleanResult.RemovedPartCount);
            Assert.True(cleanResult.SavedBytes > 240_000);

            DocumentInspectionResult after = _analyzer.Analyze(pptxPath);
            Assert.Empty(after.EmbeddedFonts);

            using (var zip = ZipFile.OpenRead(pptxPath))
            {
                XDocument pres = XDocument.Load(zip.GetEntry("ppt/presentation.xml")!.Open());
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                Assert.Null(pres.Root!.Element(p + "embeddedFontLst"));
                Assert.Null(pres.Root!.Attribute("embedTrueTypeFonts"));
            }
        }

        [Fact]
        public void Clean_CreatesNumberedBackupWhenBakAlreadyExists()
        {
            string pptxPath = TestDocumentBuilder.CreateSamplePptx(_tempDir);
            string dir = Path.GetDirectoryName(pptxPath)!;
            string stem = Path.GetFileNameWithoutExtension(pptxPath);
            string ext = Path.GetExtension(pptxPath);
            string firstBackup = Path.Combine(dir, stem + ".bak" + ext);
            string expectedSecondBackup = Path.Combine(dir, stem + ".bak1" + ext);

            File.WriteAllText(firstBackup, "existing backup");

            DocumentInspectionResult inspection = _analyzer.Analyze(pptxPath);
            var target = new HashSet<string> { inspection.EmbeddedFonts[0].Id };

            CleanResult cleanResult = _cleaner.Clean(inspection, target, createBackup: true);

            Assert.True(cleanResult.Succeeded);
            Assert.Equal(expectedSecondBackup, cleanResult.BackupFilePath);
            Assert.True(File.Exists(expectedSecondBackup));
        }

        [Fact]
        public void Clean_PreservesLastWriteTimeByDefault_AndUpdatesWhenDisabled()
        {
            var pastUtc = new DateTime(2022, 5, 1, 12, 34, 56, DateTimeKind.Utc);

            string preservedPath = TestDocumentBuilder.CreateSamplePptx(_tempDir, "preserve.pptx");
            File.SetLastWriteTimeUtc(preservedPath, pastUtc);
            DocumentInspectionResult insp1 = _analyzer.Analyze(preservedPath);
            CleanResult res1 = _cleaner.Clean(
                insp1,
                new HashSet<string> { insp1.EmbeddedFonts[0].Id },
                createBackup: false,
                preserveLastWriteTime: true);

            Assert.True(res1.Succeeded);
            Assert.Equal(pastUtc, File.GetLastWriteTimeUtc(preservedPath));

            string updatedPath = TestDocumentBuilder.CreateSamplePptx(_tempDir, "update.pptx");
            File.SetLastWriteTimeUtc(updatedPath, pastUtc);
            DocumentInspectionResult insp2 = _analyzer.Analyze(updatedPath);
            CleanResult res2 = _cleaner.Clean(
                insp2,
                new HashSet<string> { insp2.EmbeddedFonts[0].Id },
                createBackup: false,
                preserveLastWriteTime: false);

            Assert.True(res2.Succeeded);
            Assert.True(File.GetLastWriteTimeUtc(updatedPath) > pastUtc);
        }
    }
}

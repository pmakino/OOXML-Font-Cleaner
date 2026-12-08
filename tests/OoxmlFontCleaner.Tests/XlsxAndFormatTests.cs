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
    public sealed class XlsxAndFormatTests : IDisposable
    {
        private readonly string _tempDir;
        private readonly OoxmlFontAnalyzer _analyzer = new OoxmlFontAnalyzer();
        private readonly OoxmlFontCleanerService _cleaner = new OoxmlFontCleanerService();

        public XlsxAndFormatTests()
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "OoxmlFontCleanerTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDir);
        }

        public void Dispose()
        {
            try
            {
                if (Directory.Exists(_tempDir))
                {
                    Directory.Delete(_tempDir, recursive: true);
                }
            }
            catch
            {
                // ignore cleanup errors
            }
        }

        [Theory]
        [InlineData("a.pptx", DocumentFormat.Pptx)]
        [InlineData("a.pptm", DocumentFormat.Pptx)]
        [InlineData("a.ppsx", DocumentFormat.Pptx)]
        [InlineData("a.ppsm", DocumentFormat.Pptx)]
        [InlineData("a.potx", DocumentFormat.Pptx)]
        [InlineData("a.potm", DocumentFormat.Pptx)]
        [InlineData("a.ppam", DocumentFormat.Pptx)]
        [InlineData("b.docx", DocumentFormat.Docx)]
        [InlineData("b.docm", DocumentFormat.Docx)]
        [InlineData("b.dotx", DocumentFormat.Docx)]
        [InlineData("b.dotm", DocumentFormat.Docx)]
        [InlineData("c.xlsx", DocumentFormat.Xlsx)]
        [InlineData("c.xlsm", DocumentFormat.Xlsx)]
        [InlineData("c.xltx", DocumentFormat.Xlsx)]
        [InlineData("c.xltm", DocumentFormat.Xlsx)]
        [InlineData("c.xlam", DocumentFormat.Xlsx)]
        [InlineData("d.xlsb", DocumentFormat.Unsupported)]
        [InlineData("d.xls", DocumentFormat.Unsupported)]
        [InlineData("d.txt", DocumentFormat.Unsupported)]
        public void DetectFromPath_RecognizesAllSupportedOfficeFormats(string fileName, DocumentFormat expected)
        {
            Assert.Equal(expected, DocumentFormatHelper.DetectFromPath(fileName));
        }

        [Fact]
        public void AnalyzeStandardXlsx_ReturnsZeroEmbeddedFontsWithoutError()
        {
            string xlsxPath = TestDocumentBuilder.CreateStandardXlsx(_tempDir, "normal.xlsx");

            DocumentInspectionResult result = _analyzer.Analyze(xlsxPath);

            Assert.False(result.HasError);
            Assert.Equal(DocumentFormat.Xlsx, result.Format);
            Assert.Empty(result.EmbeddedFonts);
        }

        [Fact]
        public void AnalyzeAndCleanXlsmWithEmbeddedAndOrphanedFonts_DetectsUsageAndUpdatesXml()
        {
            string xlsmPath = TestDocumentBuilder.CreateXlsxWithEmbeddedFonts(_tempDir, "book.xlsm");

            DocumentInspectionResult inspection = _analyzer.Analyze(xlsmPath);

            Assert.False(inspection.HasError);
            Assert.Equal(DocumentFormat.Xlsx, inspection.Format);
            Assert.Equal(3, inspection.EmbeddedFonts.Count);

            EmbeddedFontInfo usedFont = inspection.EmbeddedFonts.Single(f => f.FontName == "CustomCellFont");
            EmbeddedFontInfo styleOnlyFont = inspection.EmbeddedFonts.Single(f => f.FontName == "UnusedStyleFont");
            EmbeddedFontInfo orphanFont = inspection.EmbeddedFonts.Single(f => f.IsOrphaned);

            Assert.Equal(FontUsageStatus.Used, usedFont.UsageStatus);
            Assert.False(usedFont.IsRecommendedForRemoval);

            Assert.Equal(FontUsageStatus.ThemeOrMasterOnly, styleOnlyFont.UsageStatus);
            Assert.True(styleOnlyFont.IsRecommendedForRemoval);

            Assert.Equal(FontUsageStatus.Orphaned, orphanFont.UsageStatus);
            Assert.True(orphanFont.IsRecommendedForRemoval);

            var idsToRemove = new HashSet<string> { styleOnlyFont.Id, orphanFont.Id };
            CleanResult cleanResult = _cleaner.Clean(inspection, idsToRemove, createBackup: true);

            Assert.True(cleanResult.Succeeded);
            Assert.NotNull(cleanResult.BackupFilePath);
            Assert.True(File.Exists(cleanResult.BackupFilePath));
            Assert.True(cleanResult.NewFileSize < cleanResult.OriginalFileSize);

            DocumentInspectionResult after = _analyzer.Analyze(xlsmPath);
            Assert.False(after.HasError);
            Assert.Single(after.EmbeddedFonts);
            Assert.Equal("CustomCellFont", after.EmbeddedFonts[0].FontName);

            using (var zip = ZipFile.OpenRead(xlsmPath))
            {
                Assert.NotNull(zip.GetEntry("xl/fonts/CustomCellFont.ttf"));
                Assert.Null(zip.GetEntry("xl/fonts/UnusedStyleFont.ttf"));
                Assert.Null(zip.GetEntry("xl/fonts/orphan.ttf"));

                XDocument relsDoc = XDocument.Load(zip.GetEntry("xl/_rels/workbook.xml.rels")!.Open());
                XNamespace pkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
                List<string?> relIds = relsDoc.Root!.Elements(pkgRel + "Relationship")
                    .Select(r => r.Attribute("Id")?.Value)
                    .ToList();
                Assert.Contains("rId10", relIds);
                Assert.DoesNotContain("rId11", relIds);

                XDocument ctDoc = XDocument.Load(zip.GetEntry("[Content_Types].xml")!.Open());
                XNamespace ctNs = "http://schemas.openxmlformats.org/package/2006/content-types";
                List<string?> partNames = ctDoc.Root!.Elements(ctNs + "Override")
                    .Select(o => o.Attribute("PartName")?.Value)
                    .ToList();
                Assert.Contains("/xl/fonts/CustomCellFont.ttf", partNames);
                Assert.DoesNotContain("/xl/fonts/UnusedStyleFont.ttf", partNames);
            }
        }

        [Fact]
        public void AnalyzeMacroEnabledPptmAndDocm_WorksIdenticallyToPptxAndDocx()
        {
            string pptmPath = TestDocumentBuilder.CreateSamplePptx(_tempDir, "macro.pptm");
            string docmPath = TestDocumentBuilder.CreateSampleDocx(_tempDir, "macro.docm");

            DocumentInspectionResult pptmResult = _analyzer.Analyze(pptmPath);
            DocumentInspectionResult docmResult = _analyzer.Analyze(docmPath);

            Assert.False(pptmResult.HasError);
            Assert.Equal(DocumentFormat.Pptx, pptmResult.Format);
            Assert.Equal(4, pptmResult.EmbeddedFonts.Count);

            Assert.False(docmResult.HasError);
            Assert.Equal(DocumentFormat.Docx, docmResult.Format);
            Assert.Equal(3, docmResult.EmbeddedFonts.Count);
        }
    }
}

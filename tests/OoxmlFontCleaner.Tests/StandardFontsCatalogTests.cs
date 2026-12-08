using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using OoxmlFontCleaner.Core.Models;
using OoxmlFontCleaner.Core.Services;
using Xunit;

namespace OoxmlFontCleaner.Tests
{
    public sealed class StandardFontsCatalogTests : IDisposable
    {
        private readonly string _tempDir;
        private readonly OoxmlFontAnalyzer _analyzer = new OoxmlFontAnalyzer();

        public StandardFontsCatalogTests()
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "ooxml_stdfont_tests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDir);
        }

        public void Dispose()
        {
            if (Directory.Exists(_tempDir))
            {
                Directory.Delete(_tempDir, recursive: true);
            }
        }

        [Theory]
        [InlineData("Noto Sans JP")]
        [InlineData("Noto Sans JP Bold")]
        [InlineData("Noto Serif JP")]
        [InlineData("Noto Sans SC")]
        [InlineData("Noto Sans KR")]
        [InlineData("Yu Gothic")]
        [InlineData("Yu Gothic UI Semibold")]
        [InlineData("游ゴシック")]
        [InlineData("游明朝 Demibold")]
        [InlineData("@游ゴシック")]
        [InlineData("Meiryo")]
        [InlineData("Meiryo UI")]
        [InlineData("MS PGothic")]
        [InlineData("ＭＳ Ｐゴシック")]
        [InlineData("BIZ UDPGothic")]
        [InlineData("UD Digi Kyokasho N-R")]
        [InlineData("Segoe UI")]
        [InlineData("Calibri")]
        [InlineData("Calibri Light")]
        [InlineData("Aptos")]
        [InlineData("Aptos Display")]
        [InlineData("Arial")]
        [InlineData("Times New Roman")]
        [InlineData("HG創英角ﾎﾟｯﾌﾟ体")]
        public void IsWindows11OrOfficeFont_ReturnsTrueForBundledFonts(string fontName)
        {
            Assert.True(StandardFontsCatalog.IsWindows11OrOfficeFont(fontName));
        }

        [Theory]
        [InlineData("Roboto")]
        [InlineData("Montserrat")]
        [InlineData("M PLUS 1p")]
        [InlineData("CorporateCustomFont")]
        [InlineData("")]
        [InlineData(null)]
        public void IsWindows11OrOfficeFont_ReturnsFalseForNonBundledFonts(string? fontName)
        {
            Assert.False(StandardFontsCatalog.IsWindows11OrOfficeFont(fontName));
        }

        [Fact]
        public void Analyze_MarksUsedWin1125H2StandardFontsAsRecommendedForRemoval_AndKeepsCustomUsedFontUnchecked()
        {
            string pptxPath = Path.Combine(_tempDir, "mixed.pptx");
            var utf8NoBom = new UTF8Encoding(false);

            using (var fs = new FileStream(pptxPath, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                void AddText(string path, string content)
                {
                    var e = zip.CreateEntry(path);
                    using (var s = e.Open())
                    using (var w = new StreamWriter(s, utf8NoBom))
                    {
                        w.Write(content);
                    }
                }

                AddText("[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Default Extension=""fntdata"" ContentType=""application/x-fontdata""/>
</Types>");

                AddText("ppt/presentation.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<p:presentation xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""
                xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main"">
  <p:embeddedFontLst>
    <p:embeddedFont><p:font typeface=""Noto Sans JP""/><p:regular r:id=""rId1""/></p:embeddedFont>
    <p:embeddedFont><p:font typeface=""CorporateCustomFont""/><p:regular r:id=""rId2""/></p:embeddedFont>
  </p:embeddedFontLst>
</p:presentation>");

                AddText("ppt/_rels/presentation.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font1.fntdata""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font2.fntdata""/>
</Relationships>");

                AddText("ppt/slides/slide1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<p:sld xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
       xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main"">
  <p:cSld><p:spTree><p:sp><p:txBody><a:p>
    <a:r><a:rPr><a:ea typeface=""Noto Sans JP""/></a:rPr><a:t>Windows 11 25H2 標準フォント</a:t></a:r>
    <a:r><a:rPr><a:ea typeface=""CorporateCustomFont""/></a:rPr><a:t>外部カスタムフォント</a:t></a:r>
  </a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:sld>");

                AddText("ppt/fonts/font1.fntdata", "dummy1");
                AddText("ppt/fonts/font2.fntdata", "dummy2");
            }

            DocumentInspectionResult result = _analyzer.Analyze(pptxPath);
            Assert.False(result.HasError);

            EmbeddedFontInfo noto = result.EmbeddedFonts.Single(f => f.FontName == "Noto Sans JP");
            Assert.Equal(FontUsageStatus.Used, noto.UsageStatus);
            Assert.True(noto.IsWindowsOrOfficeBundled);
            Assert.True(noto.IsRecommendedForRemoval);

            EmbeddedFontInfo custom = result.EmbeddedFonts.Single(f => f.FontName == "CorporateCustomFont");
            Assert.Equal(FontUsageStatus.Used, custom.UsageStatus);
            Assert.False(custom.IsWindowsOrOfficeBundled);
            Assert.False(custom.IsRecommendedForRemoval);
        }
    }
}

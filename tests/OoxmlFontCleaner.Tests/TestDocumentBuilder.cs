using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace OoxmlFontCleaner.Tests
{
    internal static class TestDocumentBuilder
    {
        private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(false);

        public static byte[] CreateIncompressiblePayload(int sizeBytes, int seed = 42)
        {
            var data = new byte[sizeBytes];
            new Random(seed).NextBytes(data);
            return data;
        }

        public static string CreateSamplePptx(string directory, string fileName = "sample.pptx")
        {
            string path = Path.Combine(directory, fileName);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                AddTextEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Default Extension=""fntdata"" ContentType=""application/x-fontdata""/>
  <Override PartName=""/ppt/presentation.xml"" ContentType=""application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml""/>
  <Override PartName=""/ppt/slides/slide1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.presentationml.slide+xml""/>
  <Override PartName=""/ppt/fonts/font1.fntdata"" ContentType=""application/x-fontdata""/>
  <Override PartName=""/ppt/fonts/font2.fntdata"" ContentType=""application/x-fontdata""/>
  <Override PartName=""/ppt/fonts/font3.fntdata"" ContentType=""application/x-fontdata""/>
  <Override PartName=""/ppt/fonts/font4.fntdata"" ContentType=""application/x-fontdata""/>
</Types>");

                AddTextEntry(zip, "ppt/presentation.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<p:presentation xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
                xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""
                xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main""
                embedTrueTypeFonts=""1"">
  <p:sldIdLst>
    <p:sldId id=""256"" r:id=""rId1""/>
  </p:sldIdLst>
  <p:embeddedFontLst>
    <p:embeddedFont>
      <p:font typeface=""Noto Sans JP""/>
      <p:regular r:id=""rId10""/>
      <p:bold r:id=""rId11""/>
    </p:embeddedFont>
    <p:embeddedFont>
      <p:font typeface=""MasterOnlyFont""/>
      <p:regular r:id=""rId12""/>
    </p:embeddedFont>
    <p:embeddedFont>
      <p:font typeface=""UnusedHugeFont""/>
      <p:regular r:id=""rId13""/>
    </p:embeddedFont>
  </p:embeddedFontLst>
</p:presentation>");

                AddTextEntry(zip, "ppt/_rels/presentation.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"" Target=""slides/slide1.xml""/>
  <Relationship Id=""rId10"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font1.fntdata""/>
  <Relationship Id=""rId11"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font2.fntdata""/>
  <Relationship Id=""rId12"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font3.fntdata""/>
  <Relationship Id=""rId13"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font4.fntdata""/>
</Relationships>");

                // スライド本文では Noto Sans JP を明示的に使用
                AddTextEntry(zip, "ppt/slides/slide1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<p:sld xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
       xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main"">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:txBody>
          <a:p>
            <a:r>
              <a:rPr lang=""ja-JP"">
                <a:latin typeface=""Noto Sans JP""/>
                <a:ea typeface=""Noto Sans JP""/>
              </a:rPr>
              <a:t>こんにちは世界</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>");

                // スライドマスターにだけ MasterOnlyFont を定義
                AddTextEntry(zip, "ppt/slideMasters/slideMaster1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<p:sldMaster xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
             xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main"">
  <p:txStyles>
    <p:titleStyle>
      <a:lvl1pPr>
        <a:defRPr>
          <a:latin typeface=""MasterOnlyFont""/>
        </a:defRPr>
      </a:lvl1pPr>
    </p:titleStyle>
  </p:txStyles>
</p:sldMaster>");

                // フォントデータ（圧縮されないランダムバイトでサイズ差を明確化）
                AddBinaryEntry(zip, "ppt/fonts/font1.fntdata", CreateIncompressiblePayload(40_000, 1));
                AddBinaryEntry(zip, "ppt/fonts/font2.fntdata", CreateIncompressiblePayload(30_000, 2));
                AddBinaryEntry(zip, "ppt/fonts/font3.fntdata", CreateIncompressiblePayload(50_000, 3));
                AddBinaryEntry(zip, "ppt/fonts/font4.fntdata", CreateIncompressiblePayload(120_000, 4));
                // 孤立フォントファイル
                AddBinaryEntry(zip, "ppt/fonts/orphan99.fntdata", CreateIncompressiblePayload(25_000, 5));
            }

            return path;
        }

        public static string CreateSampleDocx(string directory, string fileName = "sample.docx")
        {
            string path = Path.Combine(directory, fileName);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                AddTextEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Default Extension=""odttf"" ContentType=""application/vnd.openxmlformats-officedocument.obfuscatedFont""/>
  <Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/>
  <Override PartName=""/word/fontTable.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml""/>
  <Override PartName=""/word/settings.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml""/>
  <Override PartName=""/word/fonts/font1.odttf"" ContentType=""application/vnd.openxmlformats-officedocument.obfuscatedFont""/>
  <Override PartName=""/word/fonts/font2.odttf"" ContentType=""application/vnd.openxmlformats-officedocument.obfuscatedFont""/>
  <Override PartName=""/word/fonts/font3.odttf"" ContentType=""application/vnd.openxmlformats-officedocument.obfuscatedFont""/>
</Types>");

                AddTextEntry(zip, "word/document.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:body>
    <w:p>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii=""Noto Sans JP"" w:eastAsia=""Noto Sans JP""/>
        </w:rPr>
        <w:t>テスト文書です</w:t>
      </w:r>
    </w:p>
  </w:body>
</w:document>");

                AddTextEntry(zip, "word/styles.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:style w:type=""paragraph"" w:styleId=""UnusedHeadingStyle"">
    <w:rPr>
      <w:rFonts w:ascii=""StyleOnlyFont""/>
    </w:rPr>
  </w:style>
</w:styles>");

                AddTextEntry(zip, "word/fontTable.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:fonts xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
         xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <w:font w:name=""Noto Sans JP"">
    <w:charset w:val=""80""/>
    <w:embedRegular r:id=""rId1"" w:fontKey=""{11111111-1111-1111-1111-111111111111}""/>
  </w:font>
  <w:font w:name=""StyleOnlyFont"">
    <w:charset w:val=""00""/>
    <w:embedRegular r:id=""rId2"" w:fontKey=""{22222222-2222-2222-2222-222222222222}""/>
  </w:font>
  <w:font w:name=""CompletelyUnusedFont"">
    <w:charset w:val=""00""/>
    <w:embedRegular r:id=""rId3"" w:fontKey=""{33333333-3333-3333-3333-333333333333}""/>
  </w:font>
</w:fonts>");

                AddTextEntry(zip, "word/_rels/fontTable.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font1.odttf""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font2.odttf""/>
  <Relationship Id=""rId3"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/font3.odttf""/>
</Relationships>");

                AddTextEntry(zip, "word/settings.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:settings xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:zoom w:percent=""100""/>
  <w:embedTrueTypeFonts/>
  <w:embedSystemFonts/>
  <w:saveSubsetFonts/>
</w:settings>");

                AddBinaryEntry(zip, "word/fonts/font1.odttf", CreateIncompressiblePayload(60_000, 11));
                AddBinaryEntry(zip, "word/fonts/font2.odttf", CreateIncompressiblePayload(45_000, 12));
                AddBinaryEntry(zip, "word/fonts/font3.odttf", CreateIncompressiblePayload(110_000, 13));
            }

            return path;
        }

        public static string CreateStandardXlsx(string directory, string fileName = "standard.xlsx")
        {
            string path = Path.Combine(directory, fileName);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                AddTextEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>
  <Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
</Types>");

                AddTextEntry(zip, "xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""
          xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""Sheet1"" sheetId=""1"" r:id=""rId1""/>
  </sheets>
</workbook>");

                AddTextEntry(zip, "xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>
</Relationships>");

                AddTextEntry(zip, "xl/styles.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <fonts count=""1"">
    <font><sz val=""11""/><name val=""Calibri""/></font>
  </fonts>
  <cellXfs count=""1"">
    <xf fontId=""0""/>
  </cellXfs>
</styleSheet>");

                AddTextEntry(zip, "xl/worksheets/sheet1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetData>
    <row r=""1""><c r=""A1"" s=""0""><v>123</v></c></row>
  </sheetData>
</worksheet>");
            }

            return path;
        }

        public static string CreateXlsxWithEmbeddedFonts(string directory, string fileName = "embedded.xlsm")
        {
            string path = Path.Combine(directory, fileName);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                AddTextEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Default Extension=""ttf"" ContentType=""application/x-font-ttf""/>
  <Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.ms-excel.sheet.macroEnabled.main+xml""/>
  <Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/fonts/CustomCellFont.ttf"" ContentType=""application/x-font-ttf""/>
  <Override PartName=""/xl/fonts/UnusedStyleFont.ttf"" ContentType=""application/x-font-ttf""/>
</Types>");

                AddTextEntry(zip, "xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""
          xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""Sheet1"" sheetId=""1"" r:id=""rId1""/>
  </sheets>
</workbook>");

                AddTextEntry(zip, "xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>
  <Relationship Id=""rId10"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/CustomCellFont.ttf""/>
  <Relationship Id=""rId11"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"" Target=""fonts/UnusedStyleFont.ttf""/>
</Relationships>");

                AddTextEntry(zip, "xl/styles.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <fonts count=""2"">
    <font><sz val=""11""/><name val=""CustomCellFont""/></font>
    <font><sz val=""11""/><name val=""UnusedStyleFont""/></font>
  </fonts>
  <cellXfs count=""2"">
    <xf fontId=""0""/>
    <xf fontId=""1""/>
  </cellXfs>
</styleSheet>");

                AddTextEntry(zip, "xl/worksheets/sheet1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetData>
    <row r=""1""><c r=""A1"" s=""0""><v>100</v></c></row>
  </sheetData>
</worksheet>");

                AddBinaryEntry(zip, "xl/fonts/CustomCellFont.ttf", CreateIncompressiblePayload(40_000, 21));
                AddBinaryEntry(zip, "xl/fonts/UnusedStyleFont.ttf", CreateIncompressiblePayload(55_000, 22));
                AddBinaryEntry(zip, "xl/fonts/orphan.ttf", CreateIncompressiblePayload(20_000, 23));
            }

            return path;
        }

        private static void AddTextEntry(ZipArchive zip, string path, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            using (var writer = new StreamWriter(s, Utf8NoBom))
            {
                writer.Write(content);
            }
        }

        private static void AddBinaryEntry(ZipArchive zip, string path, byte[] data)
        {
            ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            {
                s.Write(data, 0, data.Length);
            }
        }
    }
}

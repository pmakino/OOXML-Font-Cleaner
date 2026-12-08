using System;
using System.Collections.Generic;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;

namespace OoxmlFontCleaner.Core.Services
{
    internal sealed class FontUsageMap
    {
        public HashSet<string> BodyUsedFonts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> DefinitionOnlyFonts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    }

    internal sealed class ThemeFontScheme
    {
        public HashSet<string> MajorLatin { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> MajorEastAsia { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> MajorComplexScript { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> MinorLatin { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> MinorEastAsia { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> MinorComplexScript { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public IEnumerable<string> AllFonts()
        {
            foreach (string f in MajorLatin) yield return f;
            foreach (string f in MajorEastAsia) yield return f;
            foreach (string f in MajorComplexScript) yield return f;
            foreach (string f in MinorLatin) yield return f;
            foreach (string f in MinorEastAsia) yield return f;
            foreach (string f in MinorComplexScript) yield return f;
        }

        public void AddResolvedToken(string token, HashSet<string> target)
        {
            if (string.IsNullOrWhiteSpace(token))
            {
                return;
            }

            switch (token.Trim())
            {
                case "+mj-lt":
                case "majorAscii":
                case "majorHAnsi":
                    AddAll(MajorLatin, target);
                    break;
                case "+mj-ea":
                case "majorEastAsia":
                    AddAll(MajorEastAsia, target);
                    break;
                case "+mj-cs":
                case "majorBidi":
                    AddAll(MajorComplexScript, target);
                    break;
                case "+mn-lt":
                case "minorAscii":
                case "minorHAnsi":
                    AddAll(MinorLatin, target);
                    break;
                case "+mn-ea":
                case "minorEastAsia":
                    AddAll(MinorEastAsia, target);
                    break;
                case "+mn-cs":
                case "minorBidi":
                    AddAll(MinorComplexScript, target);
                    break;
            }
        }

        private static void AddAll(IEnumerable<string> source, HashSet<string> target)
        {
            foreach (string item in source)
            {
                if (!string.IsNullOrWhiteSpace(item))
                {
                    target.Add(item.Trim());
                }
            }
        }
    }

    internal static class FontUsageScanner
    {
        public static FontUsageMap ScanPptx(ZipArchive archive)
        {
            var result = new FontUsageMap();
            ThemeFontScheme themeScheme = ParseThemeFonts(archive, "ppt/theme/");

            foreach (string f in themeScheme.AllFonts())
            {
                result.DefinitionOnlyFonts.Add(f);
            }

            bool hasAnySlideText = false;
            bool hasSlideTextWithoutExplicitFont = false;

            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string path = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                if (!path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (IsPptxBodyPart(path))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc == null)
                    {
                        continue;
                    }

                    CollectDrawingMlFonts(doc, themeScheme, result.BodyUsedFonts);

                    // テキストランに明示的なフォント指定がない場合はテーマフォントが使われる
                    foreach (XElement run in doc.Descendants(OoxmlXmlHelper.A + "r"))
                    {
                        string text = run.Element(OoxmlXmlHelper.A + "t")?.Value ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(text))
                        {
                            continue;
                        }

                        hasAnySlideText = true;
                        XElement? rPr = run.Element(OoxmlXmlHelper.A + "rPr");
                        bool hasExplicit = rPr != null &&
                            (rPr.Element(OoxmlXmlHelper.A + "latin") != null ||
                             rPr.Element(OoxmlXmlHelper.A + "ea") != null ||
                             rPr.Element(OoxmlXmlHelper.A + "cs") != null);
                        if (!hasExplicit)
                        {
                            hasSlideTextWithoutExplicitFont = true;
                        }
                    }
                }
                else if (IsPptxDefinitionPart(path))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc == null)
                    {
                        continue;
                    }

                    CollectDrawingMlFonts(doc, themeScheme, result.DefinitionOnlyFonts);
                }
            }

            if (hasAnySlideText && hasSlideTextWithoutExplicitFont)
            {
                // テーマフォントはスライドで暗黙的に使用される可能性がある
                foreach (string f in themeScheme.AllFonts())
                {
                    result.BodyUsedFonts.Add(f);
                }
            }

            return result;
        }

        public static FontUsageMap ScanDocx(ZipArchive archive)
        {
            var result = new FontUsageMap();
            ThemeFontScheme themeScheme = ParseThemeFonts(archive, "word/theme/");

            foreach (string f in themeScheme.AllFonts())
            {
                result.DefinitionOnlyFonts.Add(f);
            }

            // styles.xml からスタイルIDごとのフォント定義とデフォルトフォントを収集
            var styleFonts = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            var defaultStyleFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ZipArchiveEntry? stylesEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "word/styles.xml");
            XDocument? stylesDoc = OoxmlXmlHelper.TryLoadXml(stylesEntry);
            if (stylesDoc != null)
            {
                CollectDocxStyles(stylesDoc, themeScheme, styleFonts, defaultStyleFonts, result.DefinitionOnlyFonts);
            }

            var referencedStyleIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool hasBodyText = false;

            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string path = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                if (!path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (IsDocxBodyPart(path))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc == null)
                    {
                        continue;
                    }

                    CollectWordMlFonts(doc, themeScheme, result.BodyUsedFonts);
                    CollectDrawingMlFonts(doc, themeScheme, result.BodyUsedFonts);

                    if (doc.Descendants(OoxmlXmlHelper.W + "t").Any(t => !string.IsNullOrEmpty(t.Value)))
                    {
                        hasBodyText = true;
                    }

                    foreach (XElement pStyle in doc.Descendants(OoxmlXmlHelper.W + "pStyle"))
                    {
                        string? val = pStyle.Attribute(OoxmlXmlHelper.W + "val")?.Value;
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            referencedStyleIds.Add(val!.Trim());
                        }
                    }

                    foreach (XElement rStyle in doc.Descendants(OoxmlXmlHelper.W + "rStyle"))
                    {
                        string? val = rStyle.Attribute(OoxmlXmlHelper.W + "val")?.Value;
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            referencedStyleIds.Add(val!.Trim());
                        }
                    }
                }
                else if (path.Equals("word/numbering.xml", StringComparison.OrdinalIgnoreCase))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc != null)
                    {
                        CollectWordMlFonts(doc, themeScheme, result.DefinitionOnlyFonts);
                    }
                }
            }

            if (hasBodyText)
            {
                foreach (string f in defaultStyleFonts)
                {
                    result.BodyUsedFonts.Add(f);
                }
            }

            foreach (string styleId in referencedStyleIds)
            {
                if (styleFonts.TryGetValue(styleId, out HashSet<string>? fonts))
                {
                    foreach (string f in fonts)
                    {
                        result.BodyUsedFonts.Add(f);
                    }
                }
            }

            return result;
        }

        public static FontUsageMap ScanXlsx(ZipArchive archive)
        {
            var result = new FontUsageMap();
            ThemeFontScheme themeScheme = ParseThemeFonts(archive, "xl/theme/");

            foreach (string f in themeScheme.AllFonts())
            {
                result.DefinitionOnlyFonts.Add(f);
            }

            var styleFontsByIndex = new List<HashSet<string>>();
            var xfToFontId = new List<int>();

            ZipArchiveEntry? stylesEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "xl/styles.xml");
            XDocument? stylesDoc = OoxmlXmlHelper.TryLoadXml(stylesEntry);
            if (stylesDoc?.Root != null)
            {
                CollectXlsxStyles(stylesDoc, themeScheme, styleFontsByIndex, xfToFontId, result.DefinitionOnlyFonts);
            }

            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string path = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                if (!path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || path.Contains("/_rels/"))
                {
                    continue;
                }

                if (path.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc == null)
                    {
                        continue;
                    }

                    CollectXlsxWorksheetFonts(doc, styleFontsByIndex, xfToFontId, result.BodyUsedFonts);
                    CollectSpreadsheetRFontElements(doc, result.BodyUsedFonts);
                }
                else if (path.Equals("xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase) ||
                         path.StartsWith("xl/comments", StringComparison.OrdinalIgnoreCase) ||
                         path.StartsWith("xl/threadedComments/", StringComparison.OrdinalIgnoreCase))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc != null)
                    {
                        CollectSpreadsheetRFontElements(doc, result.BodyUsedFonts);
                    }
                }
                else if (path.StartsWith("xl/drawings/", StringComparison.OrdinalIgnoreCase) ||
                         path.StartsWith("xl/charts/", StringComparison.OrdinalIgnoreCase) ||
                         path.StartsWith("xl/diagrams/", StringComparison.OrdinalIgnoreCase))
                {
                    XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                    if (doc != null)
                    {
                        CollectDrawingMlFonts(doc, themeScheme, result.BodyUsedFonts);
                    }
                }
            }

            return result;
        }

        private static bool IsPptxBodyPart(string normalizedPath)
        {
            return (normalizedPath.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/notesSlides/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/charts/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/diagrams/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"));
        }

        private static bool IsPptxDefinitionPart(string normalizedPath)
        {
            return (normalizedPath.StartsWith("ppt/slideMasters/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/notesMasters/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"))
                || (normalizedPath.StartsWith("ppt/handoutMasters/", StringComparison.OrdinalIgnoreCase) && !normalizedPath.Contains("/_rels/"));
        }

        private static bool IsDocxBodyPart(string normalizedPath)
        {
            if (normalizedPath.Contains("/_rels/"))
            {
                return false;
            }

            return normalizedPath.Equals("word/document.xml", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.StartsWith("word/header", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.Equals("word/footnotes.xml", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.Equals("word/endnotes.xml", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.Equals("word/comments.xml", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.StartsWith("word/charts/", StringComparison.OrdinalIgnoreCase)
                || normalizedPath.StartsWith("word/diagrams/", StringComparison.OrdinalIgnoreCase);
        }

        private static ThemeFontScheme ParseThemeFonts(ZipArchive archive, string themeFolderPrefix)
        {
            var scheme = new ThemeFontScheme();

            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string path = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                if (!path.StartsWith(themeFolderPrefix, StringComparison.OrdinalIgnoreCase) ||
                    !path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                    path.Contains("/_rels/"))
                {
                    continue;
                }

                XDocument? doc = OoxmlXmlHelper.TryLoadXml(entry);
                if (doc == null)
                {
                    continue;
                }

                foreach (XElement majorFont in doc.Descendants(OoxmlXmlHelper.A + "majorFont"))
                {
                    ExtractThemeFontGroup(majorFont, scheme.MajorLatin, scheme.MajorEastAsia, scheme.MajorComplexScript);
                }

                foreach (XElement minorFont in doc.Descendants(OoxmlXmlHelper.A + "minorFont"))
                {
                    ExtractThemeFontGroup(minorFont, scheme.MinorLatin, scheme.MinorEastAsia, scheme.MinorComplexScript);
                }
            }

            return scheme;
        }

        private static void ExtractThemeFontGroup(
            XElement fontGroup,
            HashSet<string> latinSet,
            HashSet<string> eaSet,
            HashSet<string> csSet)
        {
            AddTypefaceAttr(fontGroup.Element(OoxmlXmlHelper.A + "latin"), latinSet);
            AddTypefaceAttr(fontGroup.Element(OoxmlXmlHelper.A + "ea"), eaSet);
            AddTypefaceAttr(fontGroup.Element(OoxmlXmlHelper.A + "cs"), csSet);

            foreach (XElement scriptFont in fontGroup.Elements(OoxmlXmlHelper.A + "font"))
            {
                string? script = scriptFont.Attribute("script")?.Value;
                string? typeface = scriptFont.Attribute("typeface")?.Value;
                if (string.IsNullOrWhiteSpace(typeface))
                {
                    continue;
                }

                if (string.Equals(script, "Jpan", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(script, "Hang", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(script, "Hans", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(script, "Hant", StringComparison.OrdinalIgnoreCase))
                {
                    eaSet.Add(typeface!.Trim());
                }
                else
                {
                    csSet.Add(typeface!.Trim());
                }
            }
        }

        private static void AddTypefaceAttr(XElement? element, HashSet<string> target)
        {
            string? tf = element?.Attribute("typeface")?.Value;
            if (!string.IsNullOrWhiteSpace(tf) && !tf!.StartsWith("+", StringComparison.Ordinal))
            {
                target.Add(tf.Trim());
            }
        }

        private static void CollectDrawingMlFonts(XDocument doc, ThemeFontScheme themeScheme, HashSet<string> target)
        {
            XName[] fontElements =
            {
                OoxmlXmlHelper.A + "latin",
                OoxmlXmlHelper.A + "ea",
                OoxmlXmlHelper.A + "cs",
                OoxmlXmlHelper.A + "sym"
            };

            foreach (XElement el in doc.Descendants())
            {
                if (!Array.Exists(fontElements, n => n == el.Name))
                {
                    continue;
                }

                string? typeface = el.Attribute("typeface")?.Value;
                if (string.IsNullOrWhiteSpace(typeface))
                {
                    continue;
                }

                string trimmed = typeface!.Trim();
                if (trimmed.StartsWith("+", StringComparison.Ordinal))
                {
                    themeScheme.AddResolvedToken(trimmed, target);
                }
                else
                {
                    target.Add(trimmed);
                }
            }
        }

        private static void CollectWordMlFonts(XDocument doc, ThemeFontScheme themeScheme, HashSet<string> target)
        {
            foreach (XElement rFonts in doc.Descendants(OoxmlXmlHelper.W + "rFonts"))
            {
                AddWordFontAttr(rFonts, OoxmlXmlHelper.W + "ascii", target);
                AddWordFontAttr(rFonts, OoxmlXmlHelper.W + "hAnsi", target);
                AddWordFontAttr(rFonts, OoxmlXmlHelper.W + "eastAsia", target);
                AddWordFontAttr(rFonts, OoxmlXmlHelper.W + "cs", target);

                ResolveWordThemeAttr(rFonts, OoxmlXmlHelper.W + "asciiTheme", themeScheme, target);
                ResolveWordThemeAttr(rFonts, OoxmlXmlHelper.W + "hAnsiTheme", themeScheme, target);
                ResolveWordThemeAttr(rFonts, OoxmlXmlHelper.W + "eastAsiaTheme", themeScheme, target);
                ResolveWordThemeAttr(rFonts, OoxmlXmlHelper.W + "csTheme", themeScheme, target);
            }
        }

        private static void CollectDocxStyles(
            XDocument stylesDoc,
            ThemeFontScheme themeScheme,
            Dictionary<string, HashSet<string>> styleFonts,
            HashSet<string> defaultStyleFonts,
            HashSet<string> allDefinitionFonts)
        {
            XElement? docDefaults = stylesDoc.Root?.Element(OoxmlXmlHelper.W + "docDefaults");
            if (docDefaults != null)
            {
                CollectWordMlFonts(new XDocument(new XElement("root", docDefaults)), themeScheme, defaultStyleFonts);
                foreach (string f in defaultStyleFonts)
                {
                    allDefinitionFonts.Add(f);
                }
            }

            foreach (XElement style in stylesDoc.Descendants(OoxmlXmlHelper.W + "style"))
            {
                string? styleId = style.Attribute(OoxmlXmlHelper.W + "styleId")?.Value;
                bool isDefault = string.Equals(style.Attribute(OoxmlXmlHelper.W + "default")?.Value, "1", StringComparison.Ordinal)
                    || string.Equals(style.Attribute(OoxmlXmlHelper.W + "default")?.Value, "true", StringComparison.OrdinalIgnoreCase);

                var fonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                CollectWordMlFonts(new XDocument(new XElement("root", style)), themeScheme, fonts);

                foreach (string f in fonts)
                {
                    allDefinitionFonts.Add(f);
                    if (isDefault)
                    {
                        defaultStyleFonts.Add(f);
                    }
                }

                if (!string.IsNullOrWhiteSpace(styleId))
                {
                    styleFonts[styleId!.Trim()] = fonts;
                }
            }
        }

        private static void AddWordFontAttr(XElement rFonts, XName attrName, HashSet<string> target)
        {
            string? value = rFonts.Attribute(attrName)?.Value;
            if (!string.IsNullOrWhiteSpace(value))
            {
                target.Add(value!.Trim());
            }
        }

        private static void ResolveWordThemeAttr(XElement rFonts, XName attrName, ThemeFontScheme themeScheme, HashSet<string> target)
        {
            string? value = rFonts.Attribute(attrName)?.Value;
            if (!string.IsNullOrWhiteSpace(value))
            {
                themeScheme.AddResolvedToken(value!.Trim(), target);
            }
        }

        private static void CollectXlsxStyles(
            XDocument stylesDoc,
            ThemeFontScheme themeScheme,
            List<HashSet<string>> styleFontsByIndex,
            List<int> xfToFontId,
            HashSet<string> allDefinitionFonts)
        {
            XElement? fontsEl = stylesDoc.Root?.Element(OoxmlXmlHelper.S + "fonts");
            if (fontsEl != null)
            {
                foreach (XElement fontEl in fontsEl.Elements(OoxmlXmlHelper.S + "font"))
                {
                    var fontNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    string? nameVal = fontEl.Element(OoxmlXmlHelper.S + "name")?.Attribute("val")?.Value;
                    if (!string.IsNullOrWhiteSpace(nameVal))
                    {
                        fontNames.Add(nameVal!.Trim());
                    }

                    string? schemeVal = fontEl.Element(OoxmlXmlHelper.S + "scheme")?.Attribute("val")?.Value;
                    if (string.Equals(schemeVal, "major", StringComparison.OrdinalIgnoreCase))
                    {
                        themeScheme.AddResolvedToken("+mj-lt", fontNames);
                        themeScheme.AddResolvedToken("+mj-ea", fontNames);
                        themeScheme.AddResolvedToken("+mj-cs", fontNames);
                    }
                    else if (string.Equals(schemeVal, "minor", StringComparison.OrdinalIgnoreCase))
                    {
                        themeScheme.AddResolvedToken("+mn-lt", fontNames);
                        themeScheme.AddResolvedToken("+mn-ea", fontNames);
                        themeScheme.AddResolvedToken("+mn-cs", fontNames);
                    }

                    foreach (string f in fontNames)
                    {
                        allDefinitionFonts.Add(f);
                    }

                    styleFontsByIndex.Add(fontNames);
                }
            }

            XElement? cellXfsEl = stylesDoc.Root?.Element(OoxmlXmlHelper.S + "cellXfs");
            if (cellXfsEl != null)
            {
                foreach (XElement xfEl in cellXfsEl.Elements(OoxmlXmlHelper.S + "xf"))
                {
                    string? fontIdAttr = xfEl.Attribute("fontId")?.Value;
                    if (int.TryParse(fontIdAttr, out int fontId) && fontId >= 0)
                    {
                        xfToFontId.Add(fontId);
                    }
                    else
                    {
                        xfToFontId.Add(0);
                    }
                }
            }

            XElement? dxfsEl = stylesDoc.Root?.Element(OoxmlXmlHelper.S + "dxfs");
            if (dxfsEl != null)
            {
                foreach (XElement nameEl in dxfsEl.Descendants(OoxmlXmlHelper.S + "name"))
                {
                    string? val = nameEl.Attribute("val")?.Value;
                    if (!string.IsNullOrWhiteSpace(val))
                    {
                        allDefinitionFonts.Add(val!.Trim());
                    }
                }
            }
        }

        private static void CollectXlsxWorksheetFonts(
            XDocument sheetDoc,
            List<HashSet<string>> styleFontsByIndex,
            List<int> xfToFontId,
            HashSet<string> bodyUsedFonts)
        {
            if (styleFontsByIndex.Count == 0)
            {
                return;
            }

            foreach (XElement cell in sheetDoc.Descendants(OoxmlXmlHelper.S + "c"))
            {
                string? styleAttr = cell.Attribute("s")?.Value;
                if (int.TryParse(styleAttr, out int xfIndex) && xfIndex >= 0 && xfIndex < xfToFontId.Count)
                {
                    int fontId = xfToFontId[xfIndex];
                    if (fontId >= 0 && fontId < styleFontsByIndex.Count)
                    {
                        foreach (string f in styleFontsByIndex[fontId])
                        {
                            bodyUsedFonts.Add(f);
                        }
                    }
                }
                else if (cell.HasElements)
                {
                    int defaultFontId = xfToFontId.Count > 0 ? xfToFontId[0] : 0;
                    if (defaultFontId >= 0 && defaultFontId < styleFontsByIndex.Count)
                    {
                        foreach (string f in styleFontsByIndex[defaultFontId])
                        {
                            bodyUsedFonts.Add(f);
                        }
                    }
                }
            }
        }

        private static void CollectSpreadsheetRFontElements(XDocument doc, HashSet<string> target)
        {
            foreach (XElement rFont in doc.Descendants(OoxmlXmlHelper.S + "rFont"))
            {
                string? val = rFont.Attribute("val")?.Value;
                if (!string.IsNullOrWhiteSpace(val))
                {
                    target.Add(val!.Trim());
                }
            }
        }
    }
}

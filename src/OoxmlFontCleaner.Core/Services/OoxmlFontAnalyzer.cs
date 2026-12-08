using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using OoxmlFontCleaner.Core.Models;

namespace OoxmlFontCleaner.Core.Services
{
    public sealed class OoxmlFontAnalyzer
    {
        public DocumentInspectionResult Analyze(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return new DocumentInspectionResult(
                    filePath ?? string.Empty,
                    DocumentFormat.Unsupported,
                    0,
                    Array.Empty<EmbeddedFontInfo>(),
                    "ファイルが見つかりません。");
            }

            DocumentFormat format = DocumentFormatHelper.DetectFromPath(filePath);
            long fileSize = new FileInfo(filePath).Length;

            if (format == DocumentFormat.Unsupported)
            {
                return new DocumentInspectionResult(
                    filePath,
                    format,
                    fileSize,
                    Array.Empty<EmbeddedFontInfo>(),
                    "未対応のファイル形式です（Word / Excel / PowerPoint の OOXML 形式に対応）。");
            }

            try
            {
                using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: false))
                {
                    IReadOnlyList<EmbeddedFontInfo> fonts;
                    switch (format)
                    {
                        case DocumentFormat.Pptx:
                            fonts = AnalyzePptx(archive);
                            break;
                        case DocumentFormat.Docx:
                            fonts = AnalyzeDocx(archive);
                            break;
                        case DocumentFormat.Xlsx:
                            fonts = AnalyzeXlsx(archive);
                            break;
                        default:
                            fonts = Array.Empty<EmbeddedFontInfo>();
                            break;
                    }

                    return new DocumentInspectionResult(filePath, format, fileSize, fonts);
                }
            }
            catch (InvalidDataException)
            {
                return new DocumentInspectionResult(
                    filePath,
                    format,
                    fileSize,
                    Array.Empty<EmbeddedFontInfo>(),
                    "OOXML (ZIP) 形式として読み込めません。ファイルが破損しているか暗号化されている可能性があります。");
            }
            catch (Exception ex)
            {
                return new DocumentInspectionResult(
                    filePath,
                    format,
                    fileSize,
                    Array.Empty<EmbeddedFontInfo>(),
                    "解析エラー: " + ex.Message);
            }
        }

        private static IReadOnlyList<EmbeddedFontInfo> AnalyzePptx(ZipArchive archive)
        {
            FontUsageMap usage = FontUsageScanner.ScanPptx(archive);
            XDocument? presDoc = OoxmlXmlHelper.TryLoadXml(OoxmlXmlHelper.FindEntryIgnoreCase(archive, "ppt/presentation.xml"));
            XDocument? relsDoc = OoxmlXmlHelper.TryLoadXml(OoxmlXmlHelper.FindEntryIgnoreCase(archive, "ppt/_rels/presentation.xml.rels"));
            Dictionary<string, string> rels = OoxmlXmlHelper.ParseRelationships(relsDoc, "ppt");

            var results = new List<EmbeddedFontInfo>();
            var referencedZipPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (presDoc?.Root != null)
            {
                XElement? fontLst = presDoc.Root.Element(OoxmlXmlHelper.P + "embeddedFontLst");
                if (fontLst != null)
                {
                    var groupedByName = new Dictionary<string, List<EmbeddedFontPart>>(StringComparer.OrdinalIgnoreCase);
                    var displayNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                    foreach (XElement embeddedFont in fontLst.Elements(OoxmlXmlHelper.P + "embeddedFont"))
                    {
                        string typeface = embeddedFont.Element(OoxmlXmlHelper.P + "font")?.Attribute("typeface")?.Value?.Trim()
                            ?? "(名前なし)";

                        var parts = new List<EmbeddedFontPart>();
                        TryAddPptxFontStyle(archive, rels, embeddedFont, "regular", "Regular", parts, referencedZipPaths);
                        TryAddPptxFontStyle(archive, rels, embeddedFont, "bold", "Bold", parts, referencedZipPaths);
                        TryAddPptxFontStyle(archive, rels, embeddedFont, "italic", "Italic", parts, referencedZipPaths);
                        TryAddPptxFontStyle(archive, rels, embeddedFont, "boldItalic", "Bold Italic", parts, referencedZipPaths);

                        if (parts.Count == 0)
                        {
                            continue;
                        }

                        if (!groupedByName.TryGetValue(typeface, out List<EmbeddedFontPart>? list))
                        {
                            list = new List<EmbeddedFontPart>();
                            groupedByName[typeface] = list;
                            displayNames[typeface] = typeface;
                        }

                        list.AddRange(parts);
                    }

                    foreach (KeyValuePair<string, List<EmbeddedFontPart>> kvp in groupedByName)
                    {
                        string fontName = displayNames[kvp.Key];
                        FontUsageStatus status = DetermineUsageStatus(fontName, usage);
                        results.Add(new EmbeddedFontInfo(
                            id: "font:" + fontName,
                            fontName: fontName,
                            usageStatus: status,
                            parts: kvp.Value,
                            isWindowsOrOfficeBundled: StandardFontsCatalog.IsWindows11OrOfficeFont(fontName)));
                    }
                }
            }

            // ppt/fonts/ 配下の孤立フォントファイルを検出
            AddOrphanedFontEntries(archive, "ppt/fonts/", referencedZipPaths, results);

            return results
                .OrderByDescending(f => f.TotalCompressedSize)
                .ThenBy(f => f.FontName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static IReadOnlyList<EmbeddedFontInfo> AnalyzeDocx(ZipArchive archive)
        {
            FontUsageMap usage = FontUsageScanner.ScanDocx(archive);
            XDocument? fontTableDoc = OoxmlXmlHelper.TryLoadXml(OoxmlXmlHelper.FindEntryIgnoreCase(archive, "word/fontTable.xml"));
            XDocument? relsDoc = OoxmlXmlHelper.TryLoadXml(OoxmlXmlHelper.FindEntryIgnoreCase(archive, "word/_rels/fontTable.xml.rels"));
            Dictionary<string, string> rels = OoxmlXmlHelper.ParseRelationships(relsDoc, "word");

            var results = new List<EmbeddedFontInfo>();
            var referencedZipPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (fontTableDoc?.Root != null)
            {
                var groupedByName = new Dictionary<string, List<EmbeddedFontPart>>(StringComparer.OrdinalIgnoreCase);
                var displayNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                foreach (XElement fontEl in fontTableDoc.Root.Elements(OoxmlXmlHelper.W + "font"))
                {
                    string fontName = fontEl.Attribute(OoxmlXmlHelper.W + "name")?.Value?.Trim() ?? "(名前なし)";

                    var parts = new List<EmbeddedFontPart>();
                    TryAddDocxFontStyle(archive, rels, fontEl, "embedRegular", "Regular", parts, referencedZipPaths);
                    TryAddDocxFontStyle(archive, rels, fontEl, "embedBold", "Bold", parts, referencedZipPaths);
                    TryAddDocxFontStyle(archive, rels, fontEl, "embedItalic", "Italic", parts, referencedZipPaths);
                    TryAddDocxFontStyle(archive, rels, fontEl, "embedBoldItalic", "Bold Italic", parts, referencedZipPaths);

                    if (parts.Count == 0)
                    {
                        continue;
                    }

                    if (!groupedByName.TryGetValue(fontName, out List<EmbeddedFontPart>? list))
                    {
                        list = new List<EmbeddedFontPart>();
                        groupedByName[fontName] = list;
                        displayNames[fontName] = fontName;
                    }

                    list.AddRange(parts);
                }

                foreach (KeyValuePair<string, List<EmbeddedFontPart>> kvp in groupedByName)
                {
                    string fontName = displayNames[kvp.Key];
                    FontUsageStatus status = DetermineUsageStatus(fontName, usage);
                    results.Add(new EmbeddedFontInfo(
                        id: "font:" + fontName,
                        fontName: fontName,
                        usageStatus: status,
                        parts: kvp.Value,
                        isWindowsOrOfficeBundled: StandardFontsCatalog.IsWindows11OrOfficeFont(fontName)));
                }
            }

            // word/fonts/ 配下の孤立フォントファイルを検出
            AddOrphanedFontEntries(archive, "word/fonts/", referencedZipPaths, results);

            return results
                .OrderByDescending(f => f.TotalCompressedSize)
                .ThenBy(f => f.FontName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static IReadOnlyList<EmbeddedFontInfo> AnalyzeXlsx(ZipArchive archive)
        {
            FontUsageMap usage = FontUsageScanner.ScanXlsx(archive);
            var results = new List<EmbeddedFontInfo>();
            var referencedZipPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 非標準・サードパーティ製の Excel フォント埋め込みリレーションシップを検出
            XDocument? relsDoc = OoxmlXmlHelper.TryLoadXml(OoxmlXmlHelper.FindEntryIgnoreCase(archive, "xl/_rels/workbook.xml.rels"));
            if (relsDoc?.Root != null)
            {
                var groupedByName = new Dictionary<string, List<EmbeddedFontPart>>(StringComparer.OrdinalIgnoreCase);

                foreach (XElement rel in relsDoc.Root.Elements(OoxmlXmlHelper.PkgRel + "Relationship"))
                {
                    string? id = rel.Attribute("Id")?.Value;
                    string? type = rel.Attribute("Type")?.Value;
                    string? target = rel.Attribute("Target")?.Value;
                    string? targetMode = rel.Attribute("TargetMode")?.Value;
                    if (string.IsNullOrEmpty(id) ||
                        string.IsNullOrEmpty(target) ||
                        string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string resolvedPath = OoxmlXmlHelper.ResolveRelationshipTarget("xl", target!);
                    bool isFontRelation =
                        (!string.IsNullOrEmpty(type) && type!.EndsWith("/font", StringComparison.OrdinalIgnoreCase)) ||
                        resolvedPath.StartsWith("xl/fonts/", StringComparison.OrdinalIgnoreCase);
                    if (!isFontRelation)
                    {
                        continue;
                    }

                    ZipArchiveEntry? entry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, resolvedPath);
                    if (entry == null)
                    {
                        continue;
                    }

                    string normalized = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                    referencedZipPaths.Add(normalized);

                    string fontName = Path.GetFileNameWithoutExtension(normalized);
                    if (string.IsNullOrWhiteSpace(fontName))
                    {
                        fontName = "(名前なし)";
                    }

                    if (!groupedByName.TryGetValue(fontName, out List<EmbeddedFontPart>? list))
                    {
                        list = new List<EmbeddedFontPart>();
                        groupedByName[fontName] = list;
                    }

                    list.Add(new EmbeddedFontPart("Regular", id, normalized, entry.CompressedLength, entry.Length));
                }

                foreach (KeyValuePair<string, List<EmbeddedFontPart>> kvp in groupedByName)
                {
                    FontUsageStatus status = DetermineUsageStatus(kvp.Key, usage);
                    results.Add(new EmbeddedFontInfo(
                        id: "font:" + kvp.Key,
                        fontName: kvp.Key,
                        usageStatus: status,
                        parts: kvp.Value,
                        isWindowsOrOfficeBundled: StandardFontsCatalog.IsWindows11OrOfficeFont(kvp.Key)));
                }
            }

            // xl/fonts/ 配下の孤立フォントファイルを検出
            AddOrphanedFontEntries(archive, "xl/fonts/", referencedZipPaths, results);

            return results
                .OrderByDescending(f => f.TotalCompressedSize)
                .ThenBy(f => f.FontName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static void TryAddPptxFontStyle(
            ZipArchive archive,
            Dictionary<string, string> rels,
            XElement embeddedFont,
            string elementLocalName,
            string styleLabel,
            List<EmbeddedFontPart> parts,
            HashSet<string> referencedZipPaths)
        {
            foreach (XElement styleEl in embeddedFont.Elements(OoxmlXmlHelper.P + elementLocalName))
            {
                string? rId = styleEl.Attribute(OoxmlXmlHelper.R + "id")?.Value;
                if (string.IsNullOrEmpty(rId) || !rels.TryGetValue(rId!, out string? targetPath))
                {
                    continue;
                }

                ZipArchiveEntry? entry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, targetPath);
                if (entry == null)
                {
                    continue;
                }

                string normalized = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                referencedZipPaths.Add(normalized);
                parts.Add(new EmbeddedFontPart(styleLabel, rId, normalized, entry.CompressedLength, entry.Length));
            }
        }

        private static void TryAddDocxFontStyle(
            ZipArchive archive,
            Dictionary<string, string> rels,
            XElement fontEl,
            string elementLocalName,
            string styleLabel,
            List<EmbeddedFontPart> parts,
            HashSet<string> referencedZipPaths)
        {
            foreach (XElement styleEl in fontEl.Elements(OoxmlXmlHelper.W + elementLocalName))
            {
                string? rId = styleEl.Attribute(OoxmlXmlHelper.R + "id")?.Value;
                if (string.IsNullOrEmpty(rId) || !rels.TryGetValue(rId!, out string? targetPath))
                {
                    continue;
                }

                ZipArchiveEntry? entry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, targetPath);
                if (entry == null)
                {
                    continue;
                }

                string normalized = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                referencedZipPaths.Add(normalized);
                parts.Add(new EmbeddedFontPart(styleLabel, rId, normalized, entry.CompressedLength, entry.Length));
            }
        }

        private static void AddOrphanedFontEntries(
            ZipArchive archive,
            string fontsFolderPrefix,
            HashSet<string> referencedZipPaths,
            List<EmbeddedFontInfo> results)
        {
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string normalized = OoxmlXmlHelper.NormalizeZipPath(entry.FullName);
                if (!normalized.StartsWith(fontsFolderPrefix, StringComparison.OrdinalIgnoreCase) ||
                    normalized.EndsWith("/", StringComparison.Ordinal) ||
                    referencedZipPaths.Contains(normalized))
                {
                    continue;
                }

                string fileName = Path.GetFileName(normalized);
                var part = new EmbeddedFontPart("Orphaned", null, normalized, entry.CompressedLength, entry.Length);
                results.Add(new EmbeddedFontInfo(
                    id: "orphan:" + normalized,
                    fontName: fileName + " (孤立フォントデータ)",
                    usageStatus: FontUsageStatus.Orphaned,
                    parts: new[] { part }));
            }
        }

        private static FontUsageStatus DetermineUsageStatus(string fontName, FontUsageMap usage)
        {
            if (usage.BodyUsedFonts.Contains(fontName))
            {
                return FontUsageStatus.Used;
            }

            if (usage.DefinitionOnlyFonts.Contains(fontName))
            {
                return FontUsageStatus.ThemeOrMasterOnly;
            }

            return FontUsageStatus.Unused;
        }
    }
}

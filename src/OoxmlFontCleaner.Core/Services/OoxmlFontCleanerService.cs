using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using OoxmlFontCleaner.Core.Models;

namespace OoxmlFontCleaner.Core.Services
{
    public sealed class OoxmlFontCleanerService
    {
        private static readonly HashSet<string> AlreadyCompressedExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".png", ".jpg", ".jpeg", ".gif", ".webp", ".mp4", ".m4a", ".mp3", ".wmv", ".zip", ".gz"
        };

        public CleanResult Clean(
            DocumentInspectionResult inspection,
            ISet<string> fontIdsToRemove,
            bool createBackup,
            bool preserveLastWriteTime = true)
        {
            if (inspection == null)
            {
                throw new ArgumentNullException(nameof(inspection));
            }

            if (fontIdsToRemove == null || fontIdsToRemove.Count == 0)
            {
                return new CleanResult(
                    inspection.FilePath,
                    null,
                    inspection.OriginalFileSize,
                    inspection.OriginalFileSize,
                    0,
                    0,
                    succeeded: true);
            }

            List<EmbeddedFontInfo> fontsToRemove = inspection.EmbeddedFonts
                .Where(f => fontIdsToRemove.Contains(f.Id))
                .ToList();

            if (fontsToRemove.Count == 0)
            {
                return new CleanResult(
                    inspection.FilePath,
                    null,
                    inspection.OriginalFileSize,
                    inspection.OriginalFileSize,
                    0,
                    0,
                    succeeded: true);
            }

            List<EmbeddedFontInfo> fontsToKeep = inspection.EmbeddedFonts
                .Where(f => !fontIdsToRemove.Contains(f.Id))
                .ToList();

            // 残すフォントが参照しているパーツ・rIdは削除しない（安全保護）
            var keptZipPaths = new HashSet<string>(
                fontsToKeep.SelectMany(f => f.Parts).Select(p => p.ZipEntryPath),
                StringComparer.OrdinalIgnoreCase);

            var keptRelIds = new HashSet<string>(
                fontsToKeep.SelectMany(f => f.Parts)
                    .Where(p => !string.IsNullOrEmpty(p.RelationshipId))
                    .Select(p => p.RelationshipId!),
                StringComparer.Ordinal);

            var zipPathsToRemove = new HashSet<string>(
                fontsToRemove.SelectMany(f => f.Parts)
                    .Select(p => p.ZipEntryPath)
                    .Where(path => !keptZipPaths.Contains(path)),
                StringComparer.OrdinalIgnoreCase);

            var relIdsToRemove = new HashSet<string>(
                fontsToRemove.SelectMany(f => f.Parts)
                    .Where(p => !string.IsNullOrEmpty(p.RelationshipId) && !keptRelIds.Contains(p.RelationshipId!))
                    .Select(p => p.RelationshipId!),
                StringComparer.Ordinal);

            var fontNamesToRemove = new HashSet<string>(
                fontsToRemove.Where(f => !f.IsOrphaned).Select(f => f.FontName),
                StringComparer.OrdinalIgnoreCase);

            bool allEmbeddedFontsRemoved = fontsToKeep.All(f => f.IsOrphaned);

            string filePath = inspection.FilePath;
            string directory = Path.GetDirectoryName(filePath) ?? Environment.CurrentDirectory;
            string tempPath = Path.Combine(directory, Path.GetFileName(filePath) + ".cleaning." + Guid.NewGuid().ToString("N") + ".tmp");
            long originalSize = new FileInfo(filePath).Length;
            DateTime originalLastWriteTimeUtc = File.GetLastWriteTimeUtc(filePath);

            try
            {
                var modifiedXmlMap = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);

                using (var sourceStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var sourceArchive = new ZipArchive(sourceStream, ZipArchiveMode.Read, leaveOpen: false))
                {
                    if (inspection.Format == DocumentFormat.Pptx)
                    {
                        PreparePptxXmlUpdates(
                            sourceArchive,
                            fontNamesToRemove,
                            relIdsToRemove,
                            zipPathsToRemove,
                            allEmbeddedFontsRemoved,
                            modifiedXmlMap);
                    }
                    else if (inspection.Format == DocumentFormat.Docx)
                    {
                        PrepareDocxXmlUpdates(
                            sourceArchive,
                            fontNamesToRemove,
                            relIdsToRemove,
                            zipPathsToRemove,
                            allEmbeddedFontsRemoved,
                            modifiedXmlMap);
                    }
                    else if (inspection.Format == DocumentFormat.Xlsx)
                    {
                        PrepareXlsxXmlUpdates(
                            sourceArchive,
                            relIdsToRemove,
                            zipPathsToRemove,
                            modifiedXmlMap);
                    }

                    using (var destStream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    using (var destArchive = new ZipArchive(destStream, ZipArchiveMode.Create, leaveOpen: false))
                    {
                        foreach (ZipArchiveEntry srcEntry in sourceArchive.Entries)
                        {
                            string normalizedPath = OoxmlXmlHelper.NormalizeZipPath(srcEntry.FullName);

                            if (zipPathsToRemove.Contains(normalizedPath))
                            {
                                continue;
                            }

                            if (modifiedXmlMap.TryGetValue(normalizedPath, out XDocument? updatedXml))
                            {
                                ZipArchiveEntry newEntry = destArchive.CreateEntry(srcEntry.FullName, CompressionLevel.Optimal);
                                newEntry.LastWriteTime = srcEntry.LastWriteTime;
                                using (Stream entryStream = newEntry.Open())
                                {
                                    OoxmlXmlHelper.SaveXmlToStream(updatedXml, entryStream);
                                }
                            }
                            else
                            {
                                CompressionLevel level = ShouldSkipCompression(normalizedPath)
                                    ? CompressionLevel.NoCompression
                                    : CompressionLevel.Optimal;

                                ZipArchiveEntry newEntry = destArchive.CreateEntry(srcEntry.FullName, level);
                                newEntry.LastWriteTime = srcEntry.LastWriteTime;
                                using (Stream src = srcEntry.Open())
                                using (Stream dst = newEntry.Open())
                                {
                                    src.CopyTo(dst);
                                }
                            }
                        }
                    }
                }

                string? backupPath = null;
                if (createBackup)
                {
                    backupPath = CreateUniqueBackupPath(filePath);
                    File.Copy(filePath, backupPath, overwrite: false);
                }

                // アトミックに元ファイルを上書き置換
                ReplaceFileSafely(tempPath, filePath);

                if (preserveLastWriteTime)
                {
                    File.SetLastWriteTimeUtc(filePath, originalLastWriteTimeUtc);
                }

                long newSize = new FileInfo(filePath).Length;
                return new CleanResult(
                    filePath,
                    backupPath,
                    originalSize,
                    newSize,
                    fontsToRemove.Count,
                    zipPathsToRemove.Count,
                    succeeded: true);
            }
            catch (IOException ioEx)
            {
                TryDeleteFile(tempPath);
                return new CleanResult(
                    filePath,
                    null,
                    originalSize,
                    originalSize,
                    0,
                    0,
                    succeeded: false,
                    errorMessage: "ファイルへの書き込みに失敗しました（Word / Excel / PowerPoint で開いている場合は閉じてから再実行してください）。詳細: " + ioEx.Message);
            }
            catch (Exception ex)
            {
                TryDeleteFile(tempPath);
                return new CleanResult(
                    filePath,
                    null,
                    originalSize,
                    originalSize,
                    0,
                    0,
                    succeeded: false,
                    errorMessage: "処理中にエラーが発生しました: " + ex.Message);
            }
        }

        private static void PreparePptxXmlUpdates(
            ZipArchive archive,
            HashSet<string> fontNamesToRemove,
            HashSet<string> relIdsToRemove,
            HashSet<string> zipPathsToRemove,
            bool allEmbeddedFontsRemoved,
            Dictionary<string, XDocument> modifiedXmlMap)
        {
            // 1. ppt/presentation.xml
            ZipArchiveEntry? presEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "ppt/presentation.xml");
            XDocument? presDoc = OoxmlXmlHelper.TryLoadXml(presEntry);
            if (presEntry != null && presDoc?.Root != null && fontNamesToRemove.Count > 0)
            {
                XElement? fontLst = presDoc.Root.Element(OoxmlXmlHelper.P + "embeddedFontLst");
                if (fontLst != null)
                {
                    List<XElement> toRemove = fontLst.Elements(OoxmlXmlHelper.P + "embeddedFont")
                        .Where(ef =>
                        {
                            string tf = ef.Element(OoxmlXmlHelper.P + "font")?.Attribute("typeface")?.Value?.Trim() ?? "(名前なし)";
                            return fontNamesToRemove.Contains(tf);
                        })
                        .ToList();

                    foreach (XElement el in toRemove)
                    {
                        el.Remove();
                    }

                    if (!fontLst.Elements(OoxmlXmlHelper.P + "embeddedFont").Any())
                    {
                        fontLst.Remove();
                    }
                }

                if (allEmbeddedFontsRemoved)
                {
                    presDoc.Root.Attribute("embedTrueTypeFonts")?.Remove();
                }

                modifiedXmlMap[OoxmlXmlHelper.NormalizeZipPath(presEntry.FullName)] = presDoc;
            }

            // 2. ppt/_rels/presentation.xml.rels
            UpdateRelationshipsXml(archive, "ppt/_rels/presentation.xml.rels", relIdsToRemove, modifiedXmlMap);

            // 3. [Content_Types].xml
            UpdateContentTypesXml(archive, zipPathsToRemove, modifiedXmlMap);
        }

        private static void PrepareDocxXmlUpdates(
            ZipArchive archive,
            HashSet<string> fontNamesToRemove,
            HashSet<string> relIdsToRemove,
            HashSet<string> zipPathsToRemove,
            bool allEmbeddedFontsRemoved,
            Dictionary<string, XDocument> modifiedXmlMap)
        {
            // 1. word/fontTable.xml
            ZipArchiveEntry? fontTableEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "word/fontTable.xml");
            XDocument? fontTableDoc = OoxmlXmlHelper.TryLoadXml(fontTableEntry);
            if (fontTableEntry != null && fontTableDoc?.Root != null && fontNamesToRemove.Count > 0)
            {
                XName[] embedElements =
                {
                    OoxmlXmlHelper.W + "embedRegular",
                    OoxmlXmlHelper.W + "embedBold",
                    OoxmlXmlHelper.W + "embedItalic",
                    OoxmlXmlHelper.W + "embedBoldItalic"
                };

                foreach (XElement fontEl in fontTableDoc.Root.Elements(OoxmlXmlHelper.W + "font"))
                {
                    string fontName = fontEl.Attribute(OoxmlXmlHelper.W + "name")?.Value?.Trim() ?? "(名前なし)";
                    if (!fontNamesToRemove.Contains(fontName))
                    {
                        continue;
                    }

                    foreach (XName embedName in embedElements)
                    {
                        fontEl.Elements(embedName).Remove();
                    }
                }

                modifiedXmlMap[OoxmlXmlHelper.NormalizeZipPath(fontTableEntry.FullName)] = fontTableDoc;
            }

            // 2. word/_rels/fontTable.xml.rels
            UpdateRelationshipsXml(archive, "word/_rels/fontTable.xml.rels", relIdsToRemove, modifiedXmlMap);

            // 3. [Content_Types].xml
            UpdateContentTypesXml(archive, zipPathsToRemove, modifiedXmlMap);

            // 4. word/settings.xml (全埋め込みフォントを削除した場合は再埋め込みフラグを解除)
            if (allEmbeddedFontsRemoved)
            {
                ZipArchiveEntry? settingsEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "word/settings.xml");
                XDocument? settingsDoc = OoxmlXmlHelper.TryLoadXml(settingsEntry);
                if (settingsEntry != null && settingsDoc?.Root != null)
                {
                    bool changed = false;
                    XName[] flagsToRemove =
                    {
                        OoxmlXmlHelper.W + "embedTrueTypeFonts",
                        OoxmlXmlHelper.W + "embedSystemFonts",
                        OoxmlXmlHelper.W + "saveSubsetFonts"
                    };

                    foreach (XName flag in flagsToRemove)
                    {
                        List<XElement> found = settingsDoc.Root.Elements(flag).ToList();
                        if (found.Count > 0)
                        {
                            found.ForEach(e => e.Remove());
                            changed = true;
                        }
                    }

                    if (changed)
                    {
                        modifiedXmlMap[OoxmlXmlHelper.NormalizeZipPath(settingsEntry.FullName)] = settingsDoc;
                    }
                }
            }
        }

        private static void PrepareXlsxXmlUpdates(
            ZipArchive archive,
            HashSet<string> relIdsToRemove,
            HashSet<string> zipPathsToRemove,
            Dictionary<string, XDocument> modifiedXmlMap)
        {
            UpdateRelationshipsXml(archive, "xl/_rels/workbook.xml.rels", relIdsToRemove, modifiedXmlMap);
            UpdateContentTypesXml(archive, zipPathsToRemove, modifiedXmlMap);
        }

        private static void UpdateRelationshipsXml(
            ZipArchive archive,
            string relsZipPath,
            HashSet<string> relIdsToRemove,
            Dictionary<string, XDocument> modifiedXmlMap)
        {
            if (relIdsToRemove.Count == 0)
            {
                return;
            }

            ZipArchiveEntry? relsEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, relsZipPath);
            XDocument? relsDoc = OoxmlXmlHelper.TryLoadXml(relsEntry);
            if (relsEntry == null || relsDoc?.Root == null)
            {
                return;
            }

            List<XElement> toRemove = relsDoc.Root.Elements(OoxmlXmlHelper.PkgRel + "Relationship")
                .Where(rel =>
                {
                    string? id = rel.Attribute("Id")?.Value;
                    return id != null && relIdsToRemove.Contains(id);
                })
                .ToList();

            if (toRemove.Count > 0)
            {
                foreach (XElement rel in toRemove)
                {
                    rel.Remove();
                }

                modifiedXmlMap[OoxmlXmlHelper.NormalizeZipPath(relsEntry.FullName)] = relsDoc;
            }
        }

        private static void UpdateContentTypesXml(
            ZipArchive archive,
            HashSet<string> zipPathsToRemove,
            Dictionary<string, XDocument> modifiedXmlMap)
        {
            if (zipPathsToRemove.Count == 0)
            {
                return;
            }

            ZipArchiveEntry? ctEntry = OoxmlXmlHelper.FindEntryIgnoreCase(archive, "[Content_Types].xml");
            XDocument? ctDoc = OoxmlXmlHelper.TryLoadXml(ctEntry);
            if (ctEntry == null || ctDoc?.Root == null)
            {
                return;
            }

            List<XElement> toRemove = ctDoc.Root.Elements(OoxmlXmlHelper.ContentTypes + "Override")
                .Where(ov =>
                {
                    string? partName = ov.Attribute("PartName")?.Value;
                    if (string.IsNullOrEmpty(partName))
                    {
                        return false;
                    }

                    string normalized = OoxmlXmlHelper.NormalizeZipPath(partName!);
                    return zipPathsToRemove.Contains(normalized);
                })
                .ToList();

            if (toRemove.Count > 0)
            {
                foreach (XElement ov in toRemove)
                {
                    ov.Remove();
                }

                modifiedXmlMap[OoxmlXmlHelper.NormalizeZipPath(ctEntry.FullName)] = ctDoc;
            }
        }

        private static bool ShouldSkipCompression(string normalizedPath)
        {
            string ext = Path.GetExtension(normalizedPath);
            return !string.IsNullOrEmpty(ext) && AlreadyCompressedExtensions.Contains(ext);
        }

        private static string CreateUniqueBackupPath(string originalPath)
        {
            string directory = Path.GetDirectoryName(originalPath) ?? string.Empty;
            string baseName = Path.GetFileNameWithoutExtension(originalPath);
            string extension = Path.GetExtension(originalPath);

            string candidate = Path.Combine(directory, baseName + ".bak" + extension);
            if (!File.Exists(candidate))
            {
                return candidate;
            }

            int index = 1;
            while (true)
            {
                string numbered = Path.Combine(directory, baseName + ".bak" + index + extension);
                if (!File.Exists(numbered))
                {
                    return numbered;
                }

                index++;
            }
        }

        private static void ReplaceFileSafely(string tempFilePath, string destinationFilePath)
        {
            try
            {
                File.Replace(tempFilePath, destinationFilePath, destinationBackupFileName: null);
            }
            catch (PlatformNotSupportedException)
            {
                File.Copy(tempFilePath, destinationFilePath, overwrite: true);
                TryDeleteFile(tempFilePath);
            }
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
            catch
            {
                // クリーンアップ失敗は無視
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OoxmlFontCleaner.Core.Services
{
    internal static class OoxmlXmlHelper
    {
        public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        public static readonly XNamespace PkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        public static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

        public static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        public static string NormalizeZipPath(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return string.Empty;
            }

            string normalized = path.Replace('\\', '/').TrimStart('/');
            if (!normalized.Contains("/../") && !normalized.StartsWith("../", StringComparison.Ordinal) && !normalized.Contains("/./"))
            {
                return normalized;
            }

            var stack = new Stack<string>();
            foreach (string segment in normalized.Split('/'))
            {
                if (segment == "." || segment.Length == 0)
                {
                    continue;
                }

                if (segment == "..")
                {
                    if (stack.Count > 0)
                    {
                        stack.Pop();
                    }
                }
                else
                {
                    stack.Push(segment);
                }
            }

            string[] parts = stack.ToArray();
            Array.Reverse(parts);
            return string.Join("/", parts);
        }

        public static string ResolveRelationshipTarget(string baseDirectory, string target)
        {
            if (string.IsNullOrWhiteSpace(target))
            {
                return string.Empty;
            }

            string cleanTarget = target.Replace('\\', '/');
            if (cleanTarget.StartsWith("/", StringComparison.Ordinal))
            {
                return NormalizeZipPath(cleanTarget);
            }

            string cleanBase = baseDirectory.Replace('\\', '/').Trim('/');
            string combined = string.IsNullOrEmpty(cleanBase)
                ? cleanTarget
                : cleanBase + "/" + cleanTarget;
            return NormalizeZipPath(combined);
        }

        public static ZipArchiveEntry? FindEntryIgnoreCase(ZipArchive archive, string normalizedPath)
        {
            string target = NormalizeZipPath(normalizedPath);
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                if (string.Equals(NormalizeZipPath(entry.FullName), target, StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }

            return null;
        }

        public static XDocument? TryLoadXml(ZipArchiveEntry? entry)
        {
            if (entry == null)
            {
                return null;
            }

            try
            {
                using (Stream stream = entry.Open())
                {
                    var settings = new XmlReaderSettings
                    {
                        DtdProcessing = DtdProcessing.Prohibit,
                        XmlResolver = null
                    };
                    using (XmlReader reader = XmlReader.Create(stream, settings))
                    {
                        return XDocument.Load(reader, LoadOptions.None);
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        public static void SaveXmlToStream(XDocument doc, Stream stream)
        {
            var settings = new XmlWriterSettings
            {
                Encoding = Utf8NoBom,
                Indent = false,
                OmitXmlDeclaration = false
            };

            using (XmlWriter writer = XmlWriter.Create(stream, settings))
            {
                doc.Save(writer);
            }
        }

        public static Dictionary<string, string> ParseRelationships(XDocument? relsDoc, string baseDirectory)
        {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            if (relsDoc?.Root == null)
            {
                return map;
            }

            foreach (XElement rel in relsDoc.Root.Elements(PkgRel + "Relationship"))
            {
                string? id = rel.Attribute("Id")?.Value;
                string? target = rel.Attribute("Target")?.Value;
                string? targetMode = rel.Attribute("TargetMode")?.Value;
                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target))
                {
                    continue;
                }

                if (string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                map[id!] = ResolveRelationshipTarget(baseDirectory, target!);
            }

            return map;
        }
    }

    public static class ByteSizeFormatter
    {
        public static string Format(long bytes)
        {
            bool negative = bytes < 0;
            double value = Math.Abs((double)bytes);
            string[] units = { "B", "KB", "MB", "GB" };
            int unitIndex = 0;

            while (value >= 1024.0 && unitIndex < units.Length - 1)
            {
                value /= 1024.0;
                unitIndex++;
            }

            string formatted = unitIndex == 0
                ? string.Format("{0:0} {1}", value, units[unitIndex])
                : string.Format("{0:0.00} {1}", value, units[unitIndex]);

            return negative ? "-" + formatted : formatted;
        }
    }
}

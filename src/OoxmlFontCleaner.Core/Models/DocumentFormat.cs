using System;
using System.IO;

namespace OoxmlFontCleaner.Core.Models
{
    public enum DocumentFormat
    {
        Unsupported = 0,
        Pptx = 1,
        Docx = 2,
        Xlsx = 3
    }

    public static class DocumentFormatHelper
    {
        public static readonly string[] PptxExtensions =
        {
            ".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".ppam"
        };

        public static readonly string[] DocxExtensions =
        {
            ".docx", ".docm", ".dotx", ".dotm"
        };

        public static readonly string[] XlsxExtensions =
        {
            ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam"
        };

        public static DocumentFormat DetectFromPath(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                return DocumentFormat.Unsupported;
            }

            string ext = Path.GetExtension(filePath);
            if (Array.Exists(PptxExtensions, e => string.Equals(ext, e, StringComparison.OrdinalIgnoreCase)))
            {
                return DocumentFormat.Pptx;
            }

            if (Array.Exists(DocxExtensions, e => string.Equals(ext, e, StringComparison.OrdinalIgnoreCase)))
            {
                return DocumentFormat.Docx;
            }

            if (Array.Exists(XlsxExtensions, e => string.Equals(ext, e, StringComparison.OrdinalIgnoreCase)))
            {
                return DocumentFormat.Xlsx;
            }

            return DocumentFormat.Unsupported;
        }

        public static bool IsSupportedFile(string filePath)
        {
            return DetectFromPath(filePath) != DocumentFormat.Unsupported;
        }
    }
}

using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OoxmlFontCleaner.Core.Models
{
    public sealed class DocumentInspectionResult
    {
        public DocumentInspectionResult(
            string filePath,
            DocumentFormat format,
            long originalFileSize,
            IReadOnlyList<EmbeddedFontInfo> embeddedFonts,
            string? errorMessage = null)
        {
            FilePath = filePath;
            Format = format;
            OriginalFileSize = originalFileSize;
            EmbeddedFonts = embeddedFonts;
            ErrorMessage = errorMessage;
        }

        public string FilePath { get; }
        public string FileName => Path.GetFileName(FilePath);
        public DocumentFormat Format { get; }
        public long OriginalFileSize { get; }
        public IReadOnlyList<EmbeddedFontInfo> EmbeddedFonts { get; }
        public string? ErrorMessage { get; }

        public bool HasError => !string.IsNullOrEmpty(ErrorMessage);

        public long TotalEmbeddedCompressedSize => EmbeddedFonts.Sum(f => f.TotalCompressedSize);

        public long TotalEmbeddedUncompressedSize => EmbeddedFonts.Sum(f => f.TotalUncompressedSize);
    }

    public sealed class CleanResult
    {
        public CleanResult(
            string filePath,
            string? backupFilePath,
            long originalFileSize,
            long newFileSize,
            int removedFontCount,
            int removedPartCount,
            bool succeeded,
            string? errorMessage = null)
        {
            FilePath = filePath;
            BackupFilePath = backupFilePath;
            OriginalFileSize = originalFileSize;
            NewFileSize = newFileSize;
            RemovedFontCount = removedFontCount;
            RemovedPartCount = removedPartCount;
            Succeeded = succeeded;
            ErrorMessage = errorMessage;
        }

        public string FilePath { get; }
        public string FileName => Path.GetFileName(FilePath);
        public string? BackupFilePath { get; }
        public long OriginalFileSize { get; }
        public long NewFileSize { get; }
        public long SavedBytes => OriginalFileSize - NewFileSize;
        public double ReductionPercent => OriginalFileSize > 0
            ? (double)SavedBytes / OriginalFileSize * 100.0
            : 0.0;
        public int RemovedFontCount { get; }
        public int RemovedPartCount { get; }
        public bool Succeeded { get; }
        public string? ErrorMessage { get; }
    }
}

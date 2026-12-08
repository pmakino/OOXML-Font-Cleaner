using System.Collections.Generic;
using System.Linq;

namespace OoxmlFontCleaner.Core.Models
{
    public enum FontUsageStatus
    {
        /// <summary>本文（スライド・文書テキスト・ノート・チャート等）で使用されている</summary>
        Used = 0,

        /// <summary>テーマ・スライドマスター・レイアウト・未使用スタイル定義でのみ参照されている</summary>
        ThemeOrMasterOnly = 1,

        /// <summary>文書内のどこからも参照されていない</summary>
        Unused = 2,

        /// <summary>XML（presentation.xml / fontTable.xml）から参照されていない孤立フォントファイル</summary>
        Orphaned = 3
    }

    public sealed class EmbeddedFontPart
    {
        public EmbeddedFontPart(
            string styleName,
            string? relationshipId,
            string zipEntryPath,
            long compressedSize,
            long uncompressedSize)
        {
            StyleName = styleName;
            RelationshipId = relationshipId;
            ZipEntryPath = zipEntryPath;
            CompressedSize = compressedSize;
            UncompressedSize = uncompressedSize;
        }

        public string StyleName { get; }
        public string? RelationshipId { get; }
        public string ZipEntryPath { get; }
        public long CompressedSize { get; }
        public long UncompressedSize { get; }
    }

    public sealed class EmbeddedFontInfo
    {
        public EmbeddedFontInfo(
            string id,
            string fontName,
            FontUsageStatus usageStatus,
            IReadOnlyList<EmbeddedFontPart> parts,
            bool isWindowsOrOfficeBundled = false)
        {
            Id = id;
            FontName = fontName;
            UsageStatus = usageStatus;
            Parts = parts;
            IsWindowsOrOfficeBundled = isWindowsOrOfficeBundled;
        }

        /// <summary>同一ドキュメント内でこの埋め込みフォント項目を一意に識別するキー</summary>
        public string Id { get; }

        /// <summary>フォントファミリー名（孤立ファイルの場合はファイル名）</summary>
        public string FontName { get; }

        /// <summary>文書内での使用状況</summary>
        public FontUsageStatus UsageStatus { get; }

        /// <summary>このフォントに紐づく埋め込みデータパーツ一覧</summary>
        public IReadOnlyList<EmbeddedFontPart> Parts { get; }

        /// <summary>Windows 11 または Microsoft Office に標準同梱されているフォントかどうか</summary>
        public bool IsWindowsOrOfficeBundled { get; }

        public bool IsOrphaned => UsageStatus == FontUsageStatus.Orphaned;

        /// <summary>本文では使用されていない（未使用・定義のみ・孤立）かどうか</summary>
        public bool IsUnusedInBody => UsageStatus != FontUsageStatus.Used;

        /// <summary>初期チェック ON（削除推奨）の対象かどうか（本文未使用 または Windows 11 / Office 同梱フォント）</summary>
        public bool IsRecommendedForRemoval => IsUnusedInBody || IsWindowsOrOfficeBundled;

        public long TotalCompressedSize => Parts.Sum(p => p.CompressedSize);

        public long TotalUncompressedSize => Parts.Sum(p => p.UncompressedSize);

        public string StylesSummary => string.Join(", ", Parts.Select(p => p.StyleName).Distinct());
    }
}

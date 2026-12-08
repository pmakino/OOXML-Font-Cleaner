using System;
using System.Collections.Generic;

namespace OoxmlFontCleaner.Core.Services
{
    /// <summary>
    /// Windows 11 (25H2) および Microsoft Office (Microsoft 365 / Office 2019-2024) に標準同梱されているフォントの判定カタログ。
    /// 閲覧環境側に標準で存在する可能性が高いため、使用中であっても埋め込み削除推奨として扱う。
    /// </summary>
    public static class StandardFontsCatalog
    {
        private static readonly HashSet<string> ExactNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            // Windows 11 (25H2) 日本語・東アジア標準フォント
            "Noto Sans JP", "Noto Serif JP",
            "Noto Sans SC", "Noto Serif SC",
            "Noto Sans TC", "Noto Serif TC",
            "Noto Sans HK", "Noto Serif HK",
            "Noto Sans KR", "Noto Serif KR",
            "Yu Gothic", "Yu Gothic UI", "Yu Gothic Light", "Yu Gothic Medium", "Yu Gothic Bold",
            "游ゴシック", "游ゴシック Light", "游ゴシック Medium", "游ゴシック Bold",
            "Yu Mincho", "Yu Mincho Light", "Yu Mincho Demibold",
            "游明朝", "游明朝 Light", "游明朝 Demibold",
            "Meiryo", "Meiryo UI", "メイリオ",
            "MS Gothic", "MS PGothic", "MS UI Gothic", "ＭＳ ゴシック", "ＭＳ Ｐゴシック",
            "MS Mincho", "MS PMincho", "ＭＳ 明朝", "ＭＳ Ｐ明朝",
            "BIZ UDGothic", "BIZ UDPGothic", "BIZ UDMincho", "BIZ UDPMincho",
            "BIZ UDゴシック", "BIZ UDPゴシック", "BIZ UD明朝", "BIZ UDP明朝",
            "UD Digi Kyokasho", "UD デジタル 教科書体",
            "DengXian", "DengXian Light",
            "Microsoft YaHei", "Microsoft YaHei UI", "SimSun", "NSimSun", "SimSun-ExtB", "SimHei", "FangSong", "KaiTi",
            "Microsoft JhengHei", "Microsoft JhengHei UI", "MingLiU", "PMingLiU", "MingLiU-ExtB", "PMingLiU-ExtB",
            "Malgun Gothic", "Gulim", "GulimChe", "Dotum", "DotumChe", "Batang", "BatangChe", "Gungsuh",

            // Windows 11 欧文・UI・記号標準フォント
            "Arial", "Arial Black", "Arial Narrow", "Arial Rounded MT Bold",
            "Bahnschrift",
            "Calibri", "Calibri Light",
            "Cambria", "Cambria Math",
            "Candara", "Candara Light",
            "Cascadia Code", "Cascadia Mono",
            "Comic Sans MS",
            "Consolas",
            "Constantia",
            "Corbel", "Corbel Light",
            "Courier New",
            "Ebrima",
            "Franklin Gothic Medium",
            "Gabriola",
            "Gadugi",
            "Georgia",
            "HoloLens MDL2 Assets",
            "Impact",
            "Ink Free",
            "Javanese Text",
            "Leelawadee UI",
            "Lucida Console", "Lucida Sans Unicode",
            "Marlett",
            "Microsoft Himalaya", "Microsoft New Tai Lue", "Microsoft PhagsPa",
            "Microsoft Sans Serif", "Microsoft Tai Le", "Microsoft Yi Baiti",
            "Mongolian Baiti",
            "MV Boli",
            "Myanmar Text",
            "Nirmala UI",
            "Palatino Linotype",
            "Sans Serif Collection",
            "Segoe Fluent Icons", "Segoe MDL2 Assets", "Segoe Print", "Segoe Script",
            "Segoe UI", "Segoe UI Emoji", "Segoe UI Historic", "Segoe UI Symbol", "Segoe UI Variable",
            "Sitka", "Sitka Banner", "Sitka Display", "Sitka Heading", "Sitka Small", "Sitka Subheading", "Sitka Text",
            "Sylfaen",
            "Symbol",
            "Tahoma",
            "Times New Roman",
            "Trebuchet MS",
            "Verdana",
            "Webdings",
            "Wingdings", "Wingdings 2", "Wingdings 3",

            // Microsoft Office / Microsoft 365 同梱フォント
            "Aptos", "Aptos Display", "Aptos Narrow", "Aptos Serif", "Aptos Mono",
            "Bierstadt", "Grandview", "Seaford", "Skeena", "Tenorite",
            "Agency FB", "Algerian", "Baskerville Old Face", "Bauhaus 93", "Bell MT",
            "Berlin Sans FB", "Bernard MT Condensed", "Blackadder ITC", "Bodoni MT",
            "Book Antiqua", "Bookman Old Style", "Bookshelf Symbol 7", "Bradley Hand ITC",
            "Britannic Bold", "Broadway", "Brush Script MT", "Californian FB", "Calisto MT",
            "Castellar", "Centaur", "Century", "Century Gothic", "Century Schoolbook",
            "Chiller", "Colonna MT", "Cooper Black", "Copperplate Gothic Bold", "Copperplate Gothic Light",
            "Curlz MT", "Dubai", "Edwardian Script ITC", "Elephant", "Engravers MT",
            "Eras Bold ITC", "Eras Demi ITC", "Eras Light ITC", "Eras Medium ITC",
            "Felix Titling", "Footlight MT Light", "Forte", "Franklin Gothic Book",
            "Franklin Gothic Demi", "Franklin Gothic Demi Cond", "Franklin Gothic Heavy", "Franklin Gothic Medium Cond",
            "Freestyle Script", "French Script MT", "Garamond", "Gigi",
            "Gill Sans MT", "Gill Sans Ultra Bold", "Gloucester MT Extra Condensed",
            "Goudy Old Style", "Goudy Stout", "Haettenschweiler", "Harlow Solid Italic",
            "Harrington", "High Tower Text", "Imprint MT Shadow", "Informal Roman",
            "Jokerman", "Juice ITC", "Kristen ITC", "Kunstler Script",
            "Lucida Bright", "Lucida Calligraphy", "Lucida Fax", "Lucida Handwriting", "Lucida Sans", "Lucida Sans Typewriter",
            "Magneto", "Maiandra GD", "Matura MT Script Capitals", "Mistral", "Modern No. 20",
            "Monotype Corsiva", "MT Extra", "Niagara Engraved", "Niagara Solid",
            "OCR A Extended", "Old English Text MT", "Onyx", "Palace Script MT",
            "Papyrus", "Parchment", "Perpetua", "Perpetua Titling MT", "Playbill",
            "Poor Richard", "Pristina", "Rage Italic", "Ravie", "Rockwell", "Rockwell Condensed", "Rockwell Extra Bold",
            "Script MT Bold", "Showcard Gothic", "Snap ITC", "Stencil", "Tempus Sans ITC",
            "Tw Cen MT", "Tw Cen MT Condensed", "Viner Hand ITC", "Vivaldi", "Vladimir Script", "Wide Latin",

            // Microsoft Office 日本語版同梱 HG フォント群
            "HG丸ｺﾞｼｯｸM-PRO", "HG正楷書体-PRO",
            "HG創英角ｺﾞｼｯｸUB", "HGP創英角ｺﾞｼｯｸUB", "HGS創英角ｺﾞｼｯｸUB",
            "HG創英角ﾎﾟｯﾌﾟ体", "HGP創英角ﾎﾟｯﾌﾟ体", "HGS創英角ﾎﾟｯﾌﾟ体",
            "HG創英ﾌﾟﾚｾﾞﾝｽEB", "HGP創英ﾌﾟﾚｾﾞﾝｽEB", "HGS創英ﾌﾟﾚｾﾞﾝｽEB",
            "HG行書体", "HGP行書体", "HGS行書体",
            "HG明朝B", "HGP明朝B", "HGS明朝B",
            "HG明朝E", "HGP明朝E", "HGS明朝E",
            "HGｺﾞｼｯｸE", "HGPｺﾞｼｯｸE", "HGSｺﾞｼｯｸE",
            "HGｺﾞｼｯｸM", "HGPｺﾞｼｯｸM", "HGSｺﾞｼｯｸM",
            "HG教科書体", "HGP教科書体", "HGS教科書体"
        };

        /// <summary>
        /// ウェイトやサブファミリー名が付加されることがある代表的な標準フォントファミリーの接頭辞
        /// （スペース区切りまたはハイフン区切りで始まる場合に一致とみなす）
        /// </summary>
        private static readonly string[] FamilyPrefixes =
        {
            "Noto Sans JP", "Noto Serif JP",
            "Noto Sans SC", "Noto Serif SC",
            "Noto Sans TC", "Noto Serif TC",
            "Noto Sans HK", "Noto Serif HK",
            "Noto Sans KR", "Noto Serif KR",
            "Yu Gothic", "游ゴシック",
            "Yu Mincho", "游明朝",
            "Meiryo", "メイリオ",
            "BIZ UDGothic", "BIZ UDPGothic", "BIZ UDMincho", "BIZ UDPMincho",
            "BIZ UDゴシック", "BIZ UDPゴシック", "BIZ UD明朝", "BIZ UDP明朝",
            "UD Digi Kyokasho", "UD デジタル 教科書体",
            "DengXian",
            "Segoe UI", "Sitka", "Bahnschrift", "Cascadia",
            "Aptos", "Calibri", "Cambria", "Candara", "Corbel",
            "Arial", "Times New Roman", "Franklin Gothic", "Gill Sans MT",
            "Bodoni MT", "Tw Cen MT", "Rockwell", "Eras", "Dubai"
        };

        public static bool IsWindows11OrOfficeFont(string? fontName)
        {
            if (string.IsNullOrWhiteSpace(fontName))
            {
                return false;
            }

            // 縦書き用の先頭 '@' を除去して正規化
            string normalized = fontName!.Trim();
            if (normalized.StartsWith("@", StringComparison.Ordinal))
            {
                normalized = normalized.Substring(1).Trim();
            }

            if (ExactNames.Contains(normalized))
            {
                return true;
            }

            foreach (string prefix in FamilyPrefixes)
            {
                if (normalized.StartsWith(prefix + " ", StringComparison.OrdinalIgnoreCase) ||
                    normalized.StartsWith(prefix + "-", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }
    }
}

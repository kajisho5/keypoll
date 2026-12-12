#nullable disable
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>棒のデザイン。番号は結果スライドのタグに書くので、変えない。</summary>
    internal static class BarStyle
    {
        public const int Square = 1, Round = 2, Gradient = 3, LineAndDot = 4, Blocks = 5, Stripes = 6, Arrow = 7,
            Outline = 8, Shadow = 9, Solid3D = 10, Slant = 11, ColorfulRound = 12, Dots = 13, ThinLine = 14, ColorfulSolid = 15;

        /// <summary>標準は、旧ソフトの結果画面に近い形。</summary>
        public const int Default = ColorfulSolid;

        public static readonly string[] Labels =
        {
            "角ばり・単色", "角丸", "グラデーション", "線と丸", "ブロック区切り", "しま模様", "矢印型",
            "枠線つき・淡い塗り", "影つき", "立体", "斜めカット", "答えごとに色・角丸", "丸の列", "細い線", "答えごとに色・立体",
        };

        public static int Count => Labels.Length;

        /// <summary>タグの文字からデザインの番号を読む。読めなければ標準にする。</summary>
        public static int FromTag(string text) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var style) && style >= 1 && style <= Count ? style : Default;

        /// <summary>棒の色を、図形の枠線から読むデザイン（ほかは塗りから読む）。</summary>
        public static bool ColorIsOnLine(int style) => style == Outline;
    }

    /// <summary>棒の色。0xRRGGBB の数で持つ。</summary>
    internal static class BarColor
    {
        public const int Blue = 0x1F5F8B;

        private static readonly int[] Palette =
        {
            0x1F5F8B, 0xD9480F, 0x2F9E44, 0xE8A100, 0x7048A8, 0x0C8599, 0xC2255C, 0x5C7C0A, 0x495057, 0xA0522D,
        };

        /// <summary>旧ソフトの結果画面に近い、はっきりした色。</summary>
        private static readonly int[] BrightPalette =
        {
            0x2DB84D, 0xE03131, 0x22B8CF, 0xF2C811, 0x3B5BDB, 0x9C36B5, 0xF76707, 0x868E96, 0x0CA678, 0xD6336C,
        };

        /// <summary>割合の文字の色（質問スライドの上に結果を出すとき）。</summary>
        public const int PercentRed = 0xE03131;
        /// <summary>正解の行の割合と「正解」の文字。白地でも読める濃さの緑。</summary>
        public const int CorrectGreen = 0x2B8A3E;

        /// <summary>利用者が色を変えていないときの色。</summary>
        public static int DefaultFor(int style, int index)
        {
            if (style == BarStyle.ColorfulSolid) return BrightPalette[index % BrightPalette.Length];
            return style == BarStyle.ColorfulRound ? Palette[index % Palette.Length] : Blue;
        }

        /// <summary>白に寄せた淡い色（0 でそのまま、1 で白）。</summary>
        public static int Tint(int color, double amount) => Mix(color, 0xFFFFFF, amount);

        /// <summary>黒に寄せた濃い色（0 でそのまま、1 で黒）。</summary>
        public static int Shade(int color, double amount) => Mix(color, 0x000000, amount);

        private static int Mix(int color, int target, double amount)
        {
            int Part(int shift)
            {
                var from = (color >> shift) & 0xFF;
                var to = (target >> shift) & 0xFF;
                return (int)Math.Round(from + (to - from) * amount, MidpointRounding.AwayFromZero);
            }
            return (Part(16) << 16) | (Part(8) << 8) | Part(0);
        }

        /// <summary>PowerPoint の色の数（赤が下の桁）に直す。</summary>
        public static int ToOle(int color) => ((color & 0xFF) << 16) | (color & 0xFF00) | ((color >> 16) & 0xFF);

        /// <summary>PowerPoint の色の数から戻す。</summary>
        public static int FromOle(int ole) => ToOle(ole & 0xFFFFFF);

        public static string ToTag(int color) => (color & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

        public static bool TryFromTag(string text, out int color)
        {
            color = 0;
            return text != null && text.Length == 6
                && int.TryParse(text, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out color);
        }
    }

    /// <summary>質問スライドの本文から、答えの名前を読み取る。</summary>
    internal static class ChoiceNames
    {
        /// <summary>
        /// 本文を行に分け、空の行を除いて返す。行の頭の番号（「1.」「２）」「③」など）は、
        /// 結果のほうで番号を付けるので取り除く。
        /// </summary>
        public static List<string> Lines(string text)
        {
            var lines = new List<string>();
            if (string.IsNullOrEmpty(text)) return lines;
            // PowerPoint は段落を \r、段落の中の改行を \v で持つ
            foreach (var raw in text.Split('\r', '\n', '\v'))
            {
                var line = StripNumber(raw.Trim());
                if (line.Length > 0) lines.Add(line);
            }
            return lines;
        }

        private static string StripNumber(string line)
        {
            if (line.Length == 0) return line;
            if (line[0] >= '①' && line[0] <= '⑳') return line.Substring(1).TrimStart();
            var i = 0;
            while (i < line.Length && i < 2 && IsDigit(line[i])) i++;
            if (i == 0 || i >= line.Length) return line;
            if (".．)）:：、".IndexOf(line[i]) < 0) return line;
            // 「1.5倍」のような、数字の続きは番号ではない
            if (i + 1 < line.Length && IsDigit(line[i + 1])) return line;
            return line.Substring(i + 1).TrimStart();
        }

        private static bool IsDigit(char ch) => (ch >= '0' && ch <= '9') || (ch >= '０' && ch <= '９');
    }
}

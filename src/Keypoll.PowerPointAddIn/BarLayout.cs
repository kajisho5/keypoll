#nullable disable
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>スライド上の四角い場所（単位はポイント）。</summary>
    internal struct Box
    {
        public float Left, Top, Width, Height;

        public Box(float left, float top, float width, float height)
        {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        public float Right => Left + Width;
        public float Bottom => Top + Height;
    }

    /// <summary>結果の1行ぶん。答えの名前の下に棒、棒のすぐ右に割合。</summary>
    internal sealed class RowItem
    {
        public Box NameBox;
        public string NameText;
        public Box Bar;
        /// <summary>票が無い行。棒の代わりに細い印を描く。</summary>
        public bool Empty;
        public Box PercentBox;
        public string PercentText;
        /// <summary>正解の行。</summary>
        public bool Correct;
        /// <summary>割合の文字の大きさ（質問スライドの上に出すときだけ使う）。</summary>
        public float PercentFontSize;
    }

    /// <summary>質問スライドに書いてある、答えの1行の場所。</summary>
    internal struct AnswerLine
    {
        public float Left, Top, Height, FontSize;

        public AnswerLine(float left, float top, float height, float fontSize)
        {
            Left = left;
            Top = top;
            Height = height;
            FontSize = fontSize;
        }
    }

    /// <summary>
    /// 結果スライドの置き場所の計算。PowerPoint に触らない計算だけをここに置き、テストできるようにしている。
    /// スライドの上 28% は題名のために空け、結果はその下に描く。
    /// いちばん多い答えの棒がいちばん長く、ほかはそれに対する割合の長さになる。
    /// </summary>
    internal static class BarLayout
    {
        /// <summary>票が 0 の答えにも、場所が分かるように細い印を置く。</summary>
        public const float EmptyBarWidth = 2f;

        /// <summary>この数以上の答えは、2列に分ける。</summary>
        public const int TwoColumnsFrom = 7;

        /// <summary>見本（編集の画面）で割合の代わりに出す文字。</summary>
        public const string SamplePercent = "–%";

        private static readonly int[] SampleCounts = { 6, 10, 4, 8, 7, 3, 9, 5, 2, 6 };

        public static Box ChartArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.08f, slideHeight * 0.28f, slideWidth * 0.84f, slideHeight * 0.66f);

        /// <summary>グラフの代わりに文を出すとき（数字入力、出席確認、うまくいかないとき）の場所。</summary>
        public static Box MessageArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.08f, slideHeight * 0.34f, slideWidth * 0.84f, slideHeight * 0.40f);

        /// <summary>残り時間の置き場所。スライドの右下の隅。</summary>
        public static Box CountdownArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.70f, slideHeight * 0.90f, slideWidth * 0.26f, slideHeight * 0.07f);

        public static float NoteFontSize(float slideHeight) => slideHeight * 0.04f;
        public static float MessageFontSize(float slideHeight) => slideHeight * 0.06f;

        public static int Columns(int choiceCount) => choiceCount >= TwoColumnsFrom ? 2 : 1;

        /// <summary>1行の高さ。答えが増えると詰まる。</summary>
        public static float RowPitch(float slideWidth, float slideHeight, int choiceCount)
        {
            var columns = Columns(choiceCount);
            var rows = (choiceCount + columns - 1) / columns;
            return Math.Min(slideHeight * 72f / 540f, ChartArea(slideWidth, slideHeight).Height / Math.Max(1, rows));
        }

        public static float FontSize(float slideWidth, float slideHeight, int choiceCount) =>
            Math.Min(slideHeight * 24f / 540f, RowPitch(slideWidth, slideHeight, choiceCount) * 0.46f);

        public static float BarHeight(float slideWidth, float slideHeight, int choiceCount) =>
            Math.Min(slideHeight * 22f / 540f, RowPitch(slideWidth, slideHeight, choiceCount) * 0.30f);

        /// <summary>見本に使う、架空の票数。</summary>
        public static int[] Sample(int choiceCount)
        {
            var counts = new int[choiceCount];
            for (var i = 0; i < choiceCount; i++) counts[i] = SampleCounts[i % SampleCounts.Length];
            return counts;
        }

        /// <param name="names">答えの名前。無い所は null か空にする（番号だけ出す）。</param>
        /// <param name="sample">見本のとき。割合の数字を出さない。</param>
        /// <param name="correct">正解の答えの番号（1 から）。無ければ 0。その行の割合の後ろに「正解」と出す。</param>
        public static List<RowItem> Build(float slideWidth, float slideHeight, int[] counts, int responded, string[] names, bool sample, int correct = 0)
        {
            if (counts == null) throw new ArgumentNullException(nameof(counts));
            var items = new List<RowItem>(counts.Length);
            if (counts.Length == 0) return items;

            var area = ChartArea(slideWidth, slideHeight);
            var columns = Columns(counts.Length);
            var rows = (counts.Length + columns - 1) / columns;
            var columnGap = slideWidth * 0.05f;
            var columnWidth = (area.Width - columnGap * (columns - 1)) / columns;
            var pitch = RowPitch(slideWidth, slideHeight, counts.Length);
            var fontSize = FontSize(slideWidth, slideHeight, counts.Length);
            var barHeight = BarHeight(slideWidth, slideHeight, counts.Length);
            var nameHeight = fontSize * 1.35f;
            var percentWidth = fontSize * (correct > 0 ? PercentEmsWithMark : PercentEms);
            var gap = PercentGap(slideWidth, slideHeight, counts.Length);
            var barMax = columnWidth - percentWidth - gap;

            var top = 0;
            foreach (var count in counts) top = Math.Max(top, count);

            for (var i = 0; i < counts.Length; i++)
            {
                var count = Math.Max(0, counts[i]);
                var left = area.Left + (columnWidth + columnGap) * (i / rows);
                var rowTop = area.Top + pitch * (i % rows);
                var barTop = rowTop + nameHeight + pitch * 0.05f;
                var empty = top == 0 || count == 0;
                var width = empty ? EmptyBarWidth : Math.Max(EmptyBarWidth, barMax * count / top);
                var bar = new Box(left, barTop, width, barHeight);
                var number = (i + 1).ToString(CultureInfo.InvariantCulture);
                var name = names != null && i < names.Length ? (names[i] ?? "").Trim() : "";
                items.Add(new RowItem
                {
                    NameBox = new Box(left, rowTop, columnWidth, nameHeight),
                    NameText = name.Length > 0 ? number + "　" + name : number,
                    Bar = bar,
                    Empty = empty,
                    // 棒と同じ高さの枠に、上下の中央で置く
                    PercentBox = new Box(bar.Right + gap, barTop, percentWidth, barHeight),
                    PercentText = (sample ? SamplePercent : Percent(count, responded)) + (i + 1 == correct ? CorrectMark : ""),
                    Correct = i + 1 == correct,
                });
            }
            return items;
        }

        /// <summary>
        /// 質問スライドの上に、そのまま結果を出すときの置き場所。答えの行のすぐ下（次の行とのすき間）に棒を置く。
        /// 答えは1行ずつ書いてある前提で、行の高さは文字の大きさから見積もる。
        /// </summary>
        /// <param name="lines">答えの行の場所。上から順。</param>
        /// <param name="rightLimit">棒と割合を置いてよい右の端。</param>
        /// <param name="correct">正解の答えの番号（1 から）。無ければ 0。</param>
        public static List<RowItem> InPlace(IList<AnswerLine> lines, float rightLimit, int[] counts, int responded, bool sample, int correct = 0)
        {
            if (lines == null) throw new ArgumentNullException(nameof(lines));
            if (counts == null) throw new ArgumentNullException(nameof(counts));
            if (lines.Count != counts.Length) throw new ArgumentException("答えの行の数と、票数の数が合いません。");
            var items = new List<RowItem>(counts.Length);

            var top = 0;
            foreach (var count in counts) top = Math.Max(top, count);

            var gapBelow = 0f;
            for (var i = 0; i < counts.Length; i++)
            {
                var line = lines[i];
                var textHeight = Math.Min(line.Height, line.FontSize * 1.25f);
                // 次の行とのすき間。いちばん下の行は、上の行と同じすき間があるものとして置く
                if (i + 1 < lines.Count) gapBelow = Math.Max(0f, lines[i + 1].Top - (line.Top + textHeight));
                else if (lines.Count == 1) gapBelow = line.FontSize * 0.8f;
                var barHeight = Math.Max(4f, Math.Min(gapBelow * 0.7f, line.FontSize * 0.8f));
                var barTop = line.Top + textHeight + Math.Max(0f, (gapBelow - barHeight) / 2f);

                var percentFont = line.FontSize * 0.8f;
                var percentWidth = percentFont * (correct > 0 ? PercentEmsWithMark : PercentEms);
                var gap = percentFont * 0.4f;
                var barMax = Math.Max(20f, rightLimit - line.Left - percentWidth - gap);
                var count = Math.Max(0, counts[i]);
                var empty = top == 0 || count == 0;
                var width = empty ? EmptyBarWidth : Math.Max(EmptyBarWidth, barMax * count / top);
                var bar = new Box(line.Left, barTop, width, barHeight);
                items.Add(new RowItem
                {
                    Bar = bar,
                    Empty = empty,
                    PercentBox = new Box(bar.Right + gap, barTop, percentWidth, barHeight),
                    PercentText = (sample ? SamplePercent : Percent(count, responded)) + (i + 1 == correct ? CorrectMark : ""),
                    Correct = i + 1 == correct,
                    PercentFontSize = percentFont,
                });
            }
            return items;
        }

        /// <summary>割合の置き場所の幅（文字の大きさの何倍か）。「100%」が入る幅。</summary>
        public const float PercentEms = 3.2f;
        /// <summary>正解のある質問の、割合の置き場所の幅。「100%　正解」が入る幅。棒はその分だけ短くなる。</summary>
        public const float PercentEmsWithMark = 6.4f;
        public const string CorrectMark = "　正解";

        /// <summary>
        /// 棒を、同じ大きさの小さな部品（ブロックや丸）の並びに分ける。
        /// 途中で切れた部品が出ないよう、棒の長さに入る数だけ並べる。短い棒でも1つは置く。
        /// </summary>
        public static List<Box> Pieces(Box bar, float unit, float gap)
        {
            var count = Math.Max(1, (int)Math.Floor((bar.Width + gap) / (unit + gap) + 0.001f));
            var pieces = new List<Box>(count);
            var top = bar.Top + (bar.Height - Math.Min(unit, bar.Height)) / 2f;
            for (var i = 0; i < count; i++)
                pieces.Add(new Box(bar.Left + (unit + gap) * i, top, unit, Math.Min(unit, bar.Height)));
            return pieces;
        }

        /// <summary>割合を置く場所の、棒との間。</summary>
        public static float PercentGap(float slideWidth, float slideHeight, int choiceCount) =>
            FontSize(slideWidth, slideHeight, choiceCount) * 0.4f;

        /// <summary>回答した台数に対する割合。回答が無いときは 0%。</summary>
        public static string Percent(int count, int responded)
        {
            if (responded <= 0) return "0%";
            var percent = (int)Math.Round(100.0 * count / responded, MidpointRounding.AwayFromZero);
            return percent.ToString(CultureInfo.InvariantCulture) + "%";
        }

        /// <summary>数字を、余計な 0 を付けずに出す（例：42.5、40）。</summary>
        public static string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
    }
}

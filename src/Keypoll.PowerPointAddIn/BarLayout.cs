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

    /// <summary>棒グラフの1本ぶん。</summary>
    internal sealed class BarItem
    {
        public Box Bar;
        /// <summary>棒の上に出す、票数と割合。</summary>
        public Box ValueBox;
        public string ValueText;
        /// <summary>棒の下に出す、選択肢の番号。</summary>
        public Box NameBox;
        public string NameText;
    }

    /// <summary>
    /// 結果スライドの置き場所の計算。PowerPoint に触らない計算だけをここに置き、テストできるようにしている。
    /// スライドの上 28% は題名のために空け、グラフはその下に描く。
    /// </summary>
    internal static class BarLayout
    {
        /// <summary>票が 0 の選択肢にも、場所が分かるように細い線を引く。</summary>
        public const float EmptyBarHeight = 2f;

        public static Box ChartArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.08f, slideHeight * 0.28f, slideWidth * 0.84f, slideHeight * 0.58f);

        /// <summary>グラフの下に出す、回答数の1行。</summary>
        public static Box FooterArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.08f, slideHeight * 0.88f, slideWidth * 0.84f, slideHeight * 0.08f);

        /// <summary>グラフの代わりに文を出すとき（数字入力、出席確認、うまくいかないとき）の場所。</summary>
        public static Box MessageArea(float slideWidth, float slideHeight) =>
            new Box(slideWidth * 0.08f, slideHeight * 0.34f, slideWidth * 0.84f, slideHeight * 0.40f);

        public static float FooterFontSize(float slideHeight) => slideHeight * 0.04f;
        public static float MessageFontSize(float slideHeight) => slideHeight * 0.06f;

        /// <summary>棒の上と下の文字の大きさ。選択肢が多いときは、列の幅に合わせて小さくする。</summary>
        public static float LabelFontSize(float slideWidth, float slideHeight, int choiceCount)
        {
            var slot = ChartArea(slideWidth, slideHeight).Width / Math.Max(1, choiceCount);
            return Math.Min(slideHeight * 0.04f, slot * 0.26f);
        }

        public static List<BarItem> Build(float slideWidth, float slideHeight, int[] counts, int responded)
        {
            if (counts == null) throw new ArgumentNullException(nameof(counts));
            var items = new List<BarItem>(counts.Length);
            if (counts.Length == 0) return items;

            var area = ChartArea(slideWidth, slideHeight);
            var slot = area.Width / counts.Length;
            var barWidth = slot * 0.62f;
            var fontSize = LabelFontSize(slideWidth, slideHeight, counts.Length);
            var valueHeight = fontSize * 3.0f; // 票数と割合の2行ぶん
            var nameHeight = fontSize * 1.8f;
            var barBottom = area.Bottom - nameHeight;
            var barMaxHeight = barBottom - (area.Top + valueHeight);

            var top = 0;
            foreach (var count in counts) top = Math.Max(top, count);

            for (var i = 0; i < counts.Length; i++)
            {
                var count = Math.Max(0, counts[i]);
                var height = top == 0 || count == 0 ? EmptyBarHeight : Math.Max(EmptyBarHeight, barMaxHeight * count / top);
                var slotLeft = area.Left + slot * i;
                var bar = new Box(slotLeft + (slot - barWidth) / 2f, barBottom - height, barWidth, height);
                items.Add(new BarItem
                {
                    Bar = bar,
                    ValueBox = new Box(slotLeft, bar.Top - valueHeight, slot, valueHeight),
                    ValueText = count.ToString(CultureInfo.InvariantCulture) + "\r" + Percent(count, responded),
                    NameBox = new Box(slotLeft, barBottom, slot, nameHeight),
                    NameText = (i + 1).ToString(CultureInfo.InvariantCulture),
                });
            }
            return items;
        }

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

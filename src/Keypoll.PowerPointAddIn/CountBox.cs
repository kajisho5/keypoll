using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// 発表者の手元の画面に出す、今の回答数の小さな表示。
    /// スライドショーの操作を邪魔しないよう、押してもキーボードの操作先を奪わない。ドラッグで動かせ、位置を覚える。
    /// </summary>
    internal sealed class CountBox : Form
    {
        private readonly Label _label = new Label();
        private Point _dragFrom;
        private bool _dragging;

        private static string PositionFile =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "keypoll", "countbox.txt");

        public CountBox()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Size = new Size(170, 64);
            BackColor = Color.FromArgb(0x46, 0xC2, 0x77);
            _label.Dock = DockStyle.Fill;
            _label.TextAlign = ContentAlignment.MiddleCenter;
            _label.Font = new Font("Yu Gothic UI", 24f, FontStyle.Bold, GraphicsUnit.Point);
            _label.ForeColor = Color.FromArgb(0x17, 0x18, 0x1A);
            _label.Text = "0";
            Controls.Add(_label);
            _label.MouseDown += (s, e) => { _dragging = true; _dragFrom = e.Location; };
            _label.MouseMove += (s, e) => { if (_dragging) Location = new Point(Left + e.X - _dragFrom.X, Top + e.Y - _dragFrom.Y); };
            _label.MouseUp += (s, e) => { _dragging = false; SavePosition(); };
        }

        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                const int WS_EX_NOACTIVATE = 0x08000000, WS_EX_TOOLWINDOW = 0x00000080;
                var p = base.CreateParams;
                p.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW;
                return p;
            }
        }

        /// <summary>数字か、うまくいかないときの短い知らせを出す。</summary>
        public void SetText(string text, bool problem)
        {
            _label.Text = text;
            _label.Font = new Font("Yu Gothic UI", problem ? 10f : 24f, FontStyle.Bold, GraphicsUnit.Point);
            BackColor = problem ? Color.FromArgb(0xD8, 0x34, 0x2A) : Color.FromArgb(0x46, 0xC2, 0x77);
            _label.ForeColor = problem ? Color.White : Color.FromArgb(0x17, 0x18, 0x1A);
        }

        /// <summary>発表者側の画面に置く。覚えた位置がその画面の中にあればそこへ、なければ右下寄りへ。</summary>
        public void PlaceOn(Screen screen)
        {
            var saved = LoadPosition();
            var area = screen.WorkingArea;
            if (saved.HasValue && area.Contains(new Rectangle(saved.Value, Size)))
            {
                Location = saved.Value;
                return;
            }
            Location = new Point(area.Left + (int)(area.Width * 0.60), area.Top + (int)(area.Height * 0.62));
        }

        private void SavePosition()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(PositionFile));
                File.WriteAllText(PositionFile, Left.ToString(CultureInfo.InvariantCulture) + "," + Top.ToString(CultureInfo.InvariantCulture));
            }
            catch (IOException)
            {
                // 位置を覚えられなくても表示は続ける。次回は初期の位置に出る
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        private static Point? LoadPosition()
        {
            try
            {
                if (!File.Exists(PositionFile)) return null;
                var parts = File.ReadAllText(PositionFile).Split(',');
                if (parts.Length == 2 && int.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out var x)
                    && int.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out var y))
                {
                    return new Point(x, y);
                }
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
            return null;
        }
    }
}

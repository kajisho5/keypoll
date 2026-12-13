using System;
using System.Collections.Generic;
using System.Linq;

namespace Keypoll.PowerPointAddIn.Tests
{
    // PowerPoint の代わりをする、テスト用の入れ物。
    // 名前と型は Microsoft の部品の定義（Microsoft.Office.Interop.PowerPoint）に合わせてある。
    // アドインは dynamic で呼ぶので、ここに無い名前を呼ぶとテストが失敗する。

    public sealed class FakeTags
    {
        private readonly Dictionary<string, string> _values = new Dictionary<string, string>();

        // PowerPoint のタグは、名前の大文字と小文字を区別しない。無い名前には空の文字を返す
        public string Item(string name) => _values.TryGetValue(name.ToUpperInvariant(), out var value) ? value : "";
        public void Add(string name, string value) => _values[name.ToUpperInvariant()] = value;
        public void Delete(string name) => _values.Remove(name.ToUpperInvariant());
    }

    public sealed class FakeFont
    {
        public float Size { get; set; }
        public int Bold { get; set; }
        public FakeColor Color { get; } = new FakeColor();
    }

    public sealed class FakeColor
    {
        public int RGB { get; set; }
    }

    public sealed class FakeFill
    {
        public int Visible { get; set; } = -1;
        /// <summary>テストで見分けるための塗り方（solid、gradient、pattern）。</summary>
        public string Kind { get; private set; } = "";
        public FakeColor ForeColor { get; } = new FakeColor();
        public FakeColor BackColor { get; } = new FakeColor();
        public void Solid() => Kind = "solid";
        public void TwoColorGradient(int style, int variant) => Kind = "gradient";
        public void Patterned(int pattern) => Kind = "pattern";
    }

    public sealed class FakeShadow
    {
        public int Visible { get; set; }
        public FakeColor ForeColor { get; } = new FakeColor();
        public float Transparency { get; set; }
        public float Blur { get; set; }
        public float OffsetX { get; set; }
        public float OffsetY { get; set; }
    }

    public sealed class FakeAdjustments
    {
        private readonly Dictionary<int, float> _values = new Dictionary<int, float>();

        public float this[int index]
        {
            get => _values.TryGetValue(index, out var value) ? value : 0f;
            set => _values[index] = value;
        }
    }

    public sealed class FakeFreeformBuilder
    {
        private readonly FakeShapes _owner;
        private readonly List<float> _xs = new List<float>();
        private readonly List<float> _ys = new List<float>();

        internal FakeFreeformBuilder(FakeShapes owner, float x, float y)
        {
            _owner = owner;
            _xs.Add(x);
            _ys.Add(y);
        }

        public void AddNodes(int segmentType, int editingType, float x1, float y1)
        {
            _xs.Add(x1);
            _ys.Add(y1);
        }

        public FakeShape ConvertToShape() =>
            _owner.Keep(new FakeShape(_owner, "freeform", _xs.Min(), _ys.Min(), _xs.Max() - _xs.Min(), _ys.Max() - _ys.Min()));
    }

    public sealed class FakeBullet
    {
        public int Visible { get; set; }
        /// <summary>0=なし、1=記号、2=番号（PpBulletType）。</summary>
        public int Type { get; set; }
    }

    public sealed class FakeParagraphFormat
    {
        public int Alignment { get; set; }
        public FakeBullet Bullet { get; } = new FakeBullet();
    }

    public sealed class FakeTextRange
    {
        public string Text { get; set; } = "";
        public FakeFont Font { get; internal set; } = new FakeFont();
        public FakeParagraphFormat ParagraphFormat { get; } = new FakeParagraphFormat();

        /// <summary>この文字が入っている図形。段落の場所を答えるのに使う。</summary>
        internal FakeShape Owner;

        // 段落の場所。本物では文字の並びから決まる。ここでは、図形の上から同じ間隔で並んでいるものとする
        public int Count { get; private set; } = 1;
        public float BoundLeft { get; private set; }
        public float BoundTop { get; private set; }
        public float BoundWidth { get; private set; }
        public float BoundHeight { get; private set; }

        /// <summary>引数なしなら段落ぜんぶ（数だけ分かる）。番号を付ければ、その段落。</summary>
        public FakeTextRange Paragraphs(int start = -1, int length = -1)
        {
            var parts = Text.Split('\r');
            if (start < 0) return new FakeTextRange { Text = Text, Font = Font, Owner = Owner, Count = parts.Length };
            var one = new FakeTextRange
            {
                Text = parts[start - 1],
                Font = Font,
                Owner = Owner,
                BoundLeft = Owner.Left,
                BoundTop = Owner.Top + Owner.LinePitch * (start - 1),
                BoundWidth = Owner.Width,
                BoundHeight = Font.Size * 1.2f,
            };
            if (Owner.Numbered)
            {
                one.ParagraphFormat.Bullet.Visible = -1;
                one.ParagraphFormat.Bullet.Type = 2;
            }
            return one;
        }
    }

    public sealed class FakeTextFrame
    {
        public int WordWrap { get; set; }
        public int AutoSize { get; set; }
        public float MarginLeft { get; set; }
        public float MarginRight { get; set; }
        public float MarginTop { get; set; }
        public float MarginBottom { get; set; }
        public int VerticalAnchor { get; set; }
        public FakeTextRange TextRange { get; } = new FakeTextRange();
    }

    public sealed class FakeEffect
    {
        internal FakeEffect(FakeShape shape)
        {
            Shape = shape;
        }

        public FakeShape Shape { get; }
    }

    public sealed class FakeSequence
    {
        public List<FakeEffect> Effects { get; } = new List<FakeEffect>();
        public int Count => Effects.Count;

        public FakeEffect AddEffect(FakeShape shape, int effectId, int level, int trigger)
        {
            var effect = new FakeEffect(shape);
            Effects.Add(effect);
            return effect;
        }
    }

    public sealed class FakeTimeLine
    {
        public FakeSequence MainSequence { get; } = new FakeSequence();
    }

    public sealed class FakeLine
    {
        public int Visible { get; set; } = -1;
        public FakeColor ForeColor { get; } = new FakeColor();
        public float Weight { get; set; }
    }

    public sealed class FakeShape
    {
        private readonly FakeShapes _owner;

        internal FakeShape(FakeShapes owner, string kind, float left, float top, float width, float height)
        {
            _owner = owner;
            Kind = kind;
            TextFrame.TextRange.Owner = this;
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        /// <summary>テストで見分けるための種類（bar、text、title、user）。</summary>
        public string Kind { get; }
        public float Left { get; set; }
        public float Top { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
        public FakeTags Tags { get; } = new FakeTags();
        public FakeTextFrame TextFrame { get; } = new FakeTextFrame();
        public FakeLine Line { get; } = new FakeLine();
        public FakeFill Fill { get; } = new FakeFill();
        public FakeShadow Shadow { get; } = new FakeShadow();
        public FakeAdjustments Adjustments { get; } = new FakeAdjustments();
        public string Name { get; internal set; } = "";
        public int Visible { get; set; } = -1;
        /// <summary>テスト用：本文の段落の間隔（ポイント）。</summary>
        internal float LinePitch = 60f;
        /// <summary>テスト用：本文が番号つきの箇条書きか。</summary>
        internal bool Numbered;
        public int HasTextFrame => -1;
        public void Delete() => _owner.Remove(this);
    }

    public sealed class FakeShapes
    {
        private readonly List<FakeShape> _list = new List<FakeShape>();
        private FakeShape _title;

        public IReadOnlyList<FakeShape> All => _list;
        public int Count => _list.Count;
        public FakeShape Item(int index) => _list[index - 1];
        public int HasTitle => _title != null ? -1 : 0;
        public FakeShape Title => _title ?? throw new InvalidOperationException("題名がありません");

        public FakeShape AddShape(int type, float left, float top, float width, float height) =>
            Keep(new FakeShape(this, "shape" + type, left, top, width, height));

        public FakeFreeformBuilder BuildFreeform(int editingType, float x1, float y1) => new FakeFreeformBuilder(this, x1, y1);

        public FakeShape AddTextbox(int orientation, float left, float top, float width, float height) =>
            Keep(new FakeShape(this, "text", left, top, width, height));

        internal FakeShape AddTitle(string text)
        {
            _title = Keep(new FakeShape(this, "title", 0, 0, 100, 20));
            _title.TextFrame.TextRange.Text = text;
            return _title;
        }

        internal FakeShape AddUserShape() => Keep(new FakeShape(this, "user", 0, 0, 10, 10));

        /// <summary>旧ソフトが置いた図形（名前で見分ける）。</summary>
        internal FakeShape AddNamed(string name, string text)
        {
            var shape = Keep(new FakeShape(this, "legacy", 600, 0, 110, 50));
            shape.Name = name;
            shape.TextFrame.TextRange.Text = text;
            return shape;
        }

        /// <summary>利用者が書いた本文（箇条書き）。</summary>
        internal FakeShape AddBody(string text)
        {
            var body = Keep(new FakeShape(this, "body", 80, 150, 800, 360));
            body.TextFrame.TextRange.Text = text;
            body.TextFrame.TextRange.Font.Size = 24f;
            return body;
        }

        /// <summary>図形を消すと、付けたアニメーションも消える（PowerPoint と同じ）。</summary>
        internal System.Action<FakeShape> Removed;

        internal void Remove(FakeShape shape)
        {
            _list.Remove(shape);
            Removed?.Invoke(shape);
        }

        private int _nextName;

        internal FakeShape Keep(FakeShape shape)
        {
            shape.Name = shape.Kind + " " + (++_nextName).ToString(System.Globalization.CultureInfo.InvariantCulture);
            _list.Add(shape);
            return shape;
        }
    }

    public sealed class FakeSlide
    {
        private readonly FakeShapes _shapes = new FakeShapes();

        internal FakeSlide(FakePresentation parent)
        {
            _shapes.Removed = gone => TimeLine.MainSequence.Effects.RemoveAll(e => e.Shape == gone);
            Parent = parent;
        }

        /// <summary>テスト用：消されたスライド。本物と同じように、中の図形に触ると失敗させる。</summary>
        internal bool Gone;

        public FakePresentation Parent { get; }
        public FakeTags Tags { get; } = new FakeTags();
        public FakeShapes Shapes => Gone ? throw new System.Runtime.InteropServices.COMException("スライドがありません（消されています）") : _shapes;
        public FakeTimeLine TimeLine { get; } = new FakeTimeLine();
        public int SlideIndex => Parent.Slides.IndexOf(this);

        public IEnumerable<FakeShape> Drawn => Shapes.All.Where(s => s.Tags.Item("KEYPOLL_DRAWN") == "1");

        /// <summary>アドインが描いた棒の図形（その答えの番号の物だけ。番号は 1 から）。</summary>
        public List<FakeShape> Bars(int number) =>
            Shapes.All.Where(s => s.Tags.Item("KEYPOLL_BAR") == number.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToList();
    }

    public sealed class FakeSlides
    {
        private readonly FakePresentation _parent;
        private readonly List<FakeSlide> _list = new List<FakeSlide>();

        internal FakeSlides(FakePresentation parent)
        {
            _parent = parent;
        }

        public int Count => _list.Count;
        public FakeSlide Item(int index) => _list[index - 1];

        public FakeSlide Add(int index, int layout)
        {
            var slide = new FakeSlide(_parent);
            if (layout == 11) slide.Shapes.AddTitle("");
            _list.Insert(index - 1, slide);
            return slide;
        }

        internal int IndexOf(FakeSlide slide) => _list.IndexOf(slide) + 1;
    }

    public sealed class FakePageSetup
    {
        public float SlideWidth { get; set; } = 960f;
        public float SlideHeight { get; set; } = 540f;
    }

    public sealed class FakePresentation
    {
        public FakePresentation()
        {
            Slides = new FakeSlides(this);
        }

        public FakeSlides Slides { get; }
        public FakePageSetup PageSetup { get; } = new FakePageSetup();
    }

    public sealed class FakeView
    {
        /// <summary>null のときは、本物と同じように失敗させる（スライドを選んでいない、最後の画面、など）。</summary>
        public FakeSlide Current;

        public object Slide => Current ?? throw new System.Runtime.InteropServices.COMException("スライドがありません");
    }

    public sealed class FakeWindow
    {
        public FakeView View { get; } = new FakeView();
        public int HWND => 0;
        /// <summary>この窓が映しているプレゼンテーション。</summary>
        public FakePresentation Presentation { get; set; }
    }

    public sealed class FakeWindows
    {
        private readonly List<FakeWindow> _list = new List<FakeWindow>();

        public int Count => _list.Count;
        public FakeWindow Item(int index) => _list[index - 1];
        internal void Add(FakeWindow window) => _list.Add(window);
        internal void Clear() => _list.Clear();
    }

    public sealed class FakeApp
    {
        public FakeWindows Windows { get; } = new FakeWindows();
        public FakeWindows SlideShowWindows { get; } = new FakeWindows();
        public FakeWindow ActiveWindow => Windows.Count > 0 ? Windows.Item(1) : throw new System.Runtime.InteropServices.COMException("窓がありません");
    }

    public sealed class FakeRibbon
    {
        public List<string> Invalidated { get; } = new List<string>();
        public void InvalidateControl(string controlId) => Invalidated.Add(controlId);
    }

    public sealed class FakeControl
    {
        public FakeControl(string id)
        {
            Id = id;
        }

        public string Id { get; }
    }
}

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
    }

    public sealed class FakeParagraphFormat
    {
        public int Alignment { get; set; }
    }

    public sealed class FakeTextRange
    {
        public string Text { get; set; } = "";
        public FakeFont Font { get; } = new FakeFont();
        public FakeParagraphFormat ParagraphFormat { get; } = new FakeParagraphFormat();
    }

    public sealed class FakeTextFrame
    {
        public int WordWrap { get; set; }
        public int AutoSize { get; set; }
        public float MarginLeft { get; set; }
        public float MarginRight { get; set; }
        public int VerticalAnchor { get; set; }
        public FakeTextRange TextRange { get; } = new FakeTextRange();
    }

    public sealed class FakeLine
    {
        public int Visible { get; set; } = -1;
    }

    public sealed class FakeShape
    {
        private readonly FakeShapes _owner;

        internal FakeShape(FakeShapes owner, string kind, float left, float top, float width, float height)
        {
            _owner = owner;
            Kind = kind;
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
            Keep(new FakeShape(this, type == 1 ? "bar" : "shape" + type, left, top, width, height));

        public FakeShape AddTextbox(int orientation, float left, float top, float width, float height) =>
            Keep(new FakeShape(this, "text", left, top, width, height));

        internal FakeShape AddTitle(string text)
        {
            _title = Keep(new FakeShape(this, "title", 0, 0, 100, 20));
            _title.TextFrame.TextRange.Text = text;
            return _title;
        }

        internal FakeShape AddUserShape() => Keep(new FakeShape(this, "user", 0, 0, 10, 10));

        internal void Remove(FakeShape shape) => _list.Remove(shape);

        private FakeShape Keep(FakeShape shape)
        {
            _list.Add(shape);
            return shape;
        }
    }

    public sealed class FakeSlide
    {
        internal FakeSlide(FakePresentation parent)
        {
            Parent = parent;
        }

        public FakePresentation Parent { get; }
        public FakeTags Tags { get; } = new FakeTags();
        public FakeShapes Shapes { get; } = new FakeShapes();
        public int SlideIndex => Parent.Slides.IndexOf(this);

        public IEnumerable<FakeShape> Drawn => Shapes.All.Where(s => s.Tags.Item("KEYPOLL_DRAWN") == "1");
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

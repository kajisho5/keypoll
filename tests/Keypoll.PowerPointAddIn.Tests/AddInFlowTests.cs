using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using Xunit;

namespace Keypoll.PowerPointAddIn.Tests
{
    /// <summary>
    /// アドインを、PowerPoint の代わりの入れ物と、本物の受信機アプリ（練習モード）につないで動かす。
    /// 受信機アプリの場所は、環境変数 KEYPOLL_EXE で渡す。
    /// </summary>
    public sealed class AddInFlowTests : IDisposable
    {
        private readonly FakeApp _app = new FakeApp();
        private readonly FakePresentation _presentation = new FakePresentation();
        private readonly FakeWindow _editWindow = new FakeWindow();
        private readonly FakeRibbon _ribbon = new FakeRibbon();
        private readonly List<string> _messages = new List<string>();
        private readonly Connect _addIn = new Connect();
        private Process _receiver;

        public AddInFlowTests()
        {
            _app.Windows.Add(_editWindow);
            _addIn.ShowMessage = _messages.Add;
            _addIn.Attach(_app);
            _addIn.OnRibbonLoad(_ribbon);
        }

        public void Dispose()
        {
            var none = Array.CreateInstance(typeof(object), 0);
            _addIn.OnDisconnection(0, ref none);
            if (_receiver != null && !_receiver.HasExited)
            {
                _receiver.Kill();
                _receiver.WaitForExit(10000);
            }
            _receiver?.Dispose();
        }

        private string Label(string id) => _addIn.GetLabel(new FakeControl(id));
        private void Press(string id) => _addIn.OnButton(new FakeControl(id));

        private FakeSlide NewSlide(string title)
        {
            var slide = _presentation.Slides.Add(_presentation.Slides.Count + 1, 12);
            if (title != null) slide.Shapes.AddTitle(title);
            return slide;
        }

        private void Select(FakeSlide slide) => _editWindow.View.Current = slide;

        private FakeWindow StartShow()
        {
            var show = new FakeWindow();
            _app.SlideShowWindows.Add(show);
            _addIn.HandleSlideShowBegin(show);
            return show;
        }

        private void GoTo(FakeWindow show, FakeSlide slide)
        {
            show.View.Current = slide;
            _addIn.HandleSlideShowNextSlide(show);
        }

        private void EndShow()
        {
            _app.SlideShowWindows.Clear();
            _addIn.HandleSlideShowEnd();
        }

        private void StartReceiver()
        {
            var exe = Environment.GetEnvironmentVariable("KEYPOLL_EXE");
            Assert.False(string.IsNullOrEmpty(exe), "環境変数 KEYPOLL_EXE に、受信機アプリ（keypoll.exe）の場所を入れてください。");
            Assert.True(File.Exists(exe), "受信機アプリが見つかりません: " + exe);
            _receiver = Process.Start(new ProcessStartInfo(exe) { UseShellExecute = false });
            var limit = Stopwatch.StartNew();
            while (true)
            {
                var reply = LinkPipe.Send(QuestionSpec.StatusJson);
                if (reply.Ok && reply.DeviceConnected) return;
                Assert.False(_receiver.HasExited, "受信機アプリが終了してしまいました。");
                Assert.True(limit.Elapsed < TimeSpan.FromSeconds(60), "受信機アプリが60秒たっても返事をしません: " + reply.Error);
                Thread.Sleep(300);
            }
        }

        /// <summary>集計を取り続け、条件に合うまで待つ。</summary>
        private void PollUntil(Func<bool> done, string what)
        {
            var limit = Stopwatch.StartNew();
            while (!done())
            {
                Assert.True(limit.Elapsed < TimeSpan.FromSeconds(30), what + "（今の表示：" + Label(Ribbon.Detail) + "）");
                Thread.Sleep(100);
                _addIn.PollNow();
            }
        }

        [Fact]
        public void リボンの定義を返す()
        {
            Assert.Contains("keypollTab", _addIn.GetCustomUI("Microsoft.PowerPoint.Presentation"));
        }

        [Fact]
        public void 準備のボタンで質問と結果スライドを作り_やめることもできる()
        {
            var slide = NewSlide("好きな季節は？");
            var other = NewSlide(null);
            Select(slide);
            _addIn.OnDropDown(new FakeControl(Ribbon.Kind), "", (int)SpecKind.MultiChoice);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 6 - QuestionSpec.MinChoices);

            Press(Ribbon.MakeQuestion);

            Assert.Empty(_messages);
            var id = slide.Tags.Item("KEYPOLL_ID");
            Assert.Equal(32, id.Length);
            Assert.Equal("multiChoice", slide.Tags.Item("KEYPOLL_KIND"));
            Assert.Equal("6", slide.Tags.Item("KEYPOLL_CHOICES"));
            Assert.Equal("6", slide.Tags.Item("KEYPOLL_MAX"));
            Assert.Equal("このスライド：質問（複数選ぶ・6択）", Label(Ribbon.SlideInfo));

            // 押し直すと設定だけ変わり、識別子はそのまま
            _addIn.OnDropDown(new FakeControl(Ribbon.Kind), "", (int)SpecKind.SingleChoice);
            Press(Ribbon.MakeQuestion);
            Assert.Equal(id, slide.Tags.Item("KEYPOLL_ID"));
            Assert.Equal("singleChoice", slide.Tags.Item("KEYPOLL_KIND"));
            Assert.Equal("1", slide.Tags.Item("KEYPOLL_MAX"));

            Press(Ribbon.AddResult);

            Assert.Empty(_messages);
            Assert.Equal(3, _presentation.Slides.Count);
            var result = _presentation.Slides.Item(2);
            Assert.Same(other, _presentation.Slides.Item(3));
            Assert.Equal(id, result.Tags.Item("KEYPOLL_RESULT_OF"));
            Assert.Equal("好きな季節は？", result.Shapes.Title.TextFrame.TextRange.Text);
            Assert.Single(result.Drawn);

            // 選んだスライドに合わせて、表示と選択欄が替わる
            _addIn.HandleSlideSelectionChanged(new FakeRange(result));
            Assert.Equal("このスライド：結果スライド", Label(Ribbon.SlideInfo));
            _addIn.HandleSlideSelectionChanged(new FakeRange(other));
            Assert.Equal("このスライド：質問ではありません", Label(Ribbon.SlideInfo));
            _addIn.OnDropDown(new FakeControl(Ribbon.Kind), "", (int)SpecKind.Number);
            _addIn.HandleSlideSelectionChanged(new FakeRange(slide));
            Assert.Equal((int)SpecKind.SingleChoice, _addIn.GetSelectedItemIndex(new FakeControl(Ribbon.Kind)));
            Assert.Equal(6 - QuestionSpec.MinChoices, _addIn.GetSelectedItemIndex(new FakeControl(Ribbon.Choices)));
            _addIn.HandleSlideSelectionChanged(new FakeRange(slide, other));
            Assert.Equal("スライドを1枚選ぶと、ここに設定が出ます", Label(Ribbon.SlideInfo));

            Select(slide);
            Press(Ribbon.ClearQuestion);
            Assert.Empty(_messages);
            Assert.Equal("", slide.Tags.Item("KEYPOLL_ID"));
            Assert.Equal("", slide.Tags.Item("KEYPOLL_KIND"));
        }

        [Fact]
        public void できない操作は理由を知らせる()
        {
            var plain = NewSlide(null);
            Select(plain);

            Press(Ribbon.AddResult);
            Press(Ribbon.ClearQuestion);
            Press(Ribbon.Open);
            Select(null);
            Press(Ribbon.MakeQuestion);

            Assert.Equal(4, _messages.Count);
            Assert.Contains("先に「このスライドを質問にする」", _messages[0]);
            Assert.Contains("質問ではありません", _messages[1]);
            Assert.Contains("質問ではありません", _messages[2]);
            Assert.Contains("スライドを1枚だけ選んで", _messages[3]);
            Assert.DoesNotContain(_messages, m => m.Contains("問題が起きました"));
        }

        [Fact]
        public void 受信機アプリが無いと失敗を知らせ_起動後は投票から結果まで通る()
        {
            var question = NewSlide("好きな季節は？");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.AddResult);
            var result = _presentation.Slides.Item(2);
            var userShape = result.Shapes.AddUserShape();
            Assert.Empty(_messages);

            // --- 受信機アプリが起動していない ---
            Assert.False(LinkPipe.Send(QuestionSpec.StatusJson).Ok, "テストの前から受信機アプリが動いています。止めてから実行してください。");
            var show = StartShow();
            GoTo(show, question);
            Assert.Equal("受付を始められませんでした", Label(Ribbon.Detail));
            GoTo(show, result);
            Assert.Equal("結果を出せませんでした", Label(Ribbon.Detail));
            var notice = Assert.Single(result.Drawn);
            Assert.Contains("集計を受け取れませんでした", notice.TextFrame.TextRange.Text);
            Assert.DoesNotContain(result.Shapes.All, s => s.Kind == "bar"); // 黙って 0 票のグラフを出さない
            EndShow();
            Press(Ribbon.Refresh);
            Assert.Contains("起動していません", Label(Ribbon.Status));

            // --- 受信機アプリ（練習モード）を起動 ---
            StartReceiver();
            Press(Ribbon.Refresh);
            Assert.StartsWith("受信機：接続中（キーパッド ", Label(Ribbon.Status));

            show = StartShow();
            GoTo(show, question);
            Assert.StartsWith("受付中　0 / ", Label(Ribbon.Detail));
            var eligible = int.Parse(Label(Ribbon.Detail).Split('/')[1].Replace("台", "").Trim(), CultureInfo.InvariantCulture);
            Assert.True(eligible > 0);

            // 練習モードの架空の投票が、0.4 秒ごとの集計で増えていく
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 10, "回答数が増えませんでした");

            GoTo(show, result);

            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            var responded = Responded(Label(Ribbon.Detail));
            Assert.True(responded >= 10);
            Assert.Contains(userShape, result.Shapes.All); // 利用者が置いた図形は消さない
            var bars = result.Shapes.All.Where(s => s.Kind == "bar").ToList();
            Assert.Equal(4, bars.Count);
            Assert.All(bars, b => Assert.Equal(0, b.Line.Visible));
            var texts = result.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).ToList();
            Assert.DoesNotContain(texts, t => t.Contains("受け取れません"));
            var counts = texts.Where(t => t.Contains("\r") && t.EndsWith("%", StringComparison.Ordinal))
                .Select(t => int.Parse(t.Split('\r')[0], CultureInfo.InvariantCulture)).ToList();
            Assert.Equal(4, counts.Count);
            Assert.Equal(responded, counts.Sum()); // 1つ選ぶ質問なので、票の合計は回答した台数と同じ
            Assert.Contains("回答 " + responded.ToString(CultureInfo.InvariantCulture) + " / " + eligible.ToString(CultureInfo.InvariantCulture) + " 台", texts);
            Assert.All(result.Drawn, s => Assert.InRange(s.Left + s.Width, 0f, 960.01f));

            // 締め切ったあとは、受信機アプリ側でも受付が閉じている
            var after = LinkPipe.Send(QuestionSpec.TallyJson);
            Assert.True(after.Ok, after.Error);
            Assert.False(after.IsOpen);
            Assert.Equal(responded, after.Responded);

            // 結果スライドにもう一度来ても、同じ結果を描き直す（図形が増えていかない）
            var drawnBefore = result.Drawn.Count();
            GoTo(show, result);
            Assert.Equal(drawnBefore, result.Drawn.Count());

            // 最後の「スライドショーの終わり」の画面
            GoTo(show, null);
            EndShow();
            Assert.Empty(_messages);

            // --- 手動のボタン：数字入力の質問 ---
            var number = NewSlide("何歳ですか？");
            Select(number);
            _addIn.OnDropDown(new FakeControl(Ribbon.Kind), "", (int)SpecKind.Number);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.AddResult);
            var numberResult = _presentation.Slides.Item(number.SlideIndex + 1);
            Press(Ribbon.Open);
            Assert.Empty(_messages);
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 5, "数字入力の回答数が増えませんでした");
            Press(Ribbon.Close);
            Assert.Empty(_messages);
            Assert.StartsWith("締め切りました　", Label(Ribbon.Detail));

            show = StartShow();
            GoTo(show, numberResult);
            var numberTexts = numberResult.Drawn.Select(s => s.TextFrame.TextRange.Text).ToList();
            Assert.Contains(numberTexts, t => t.StartsWith("平均 ", StringComparison.Ordinal) && t.Contains("最小 ") && t.Contains("最大 "));
            EndShow();

            // 受付していないのに「締切」を押したら、受信機アプリの返事をそのまま知らせる
            Press(Ribbon.Close);
            Assert.Empty(_messages); // 受信機アプリは、締切済みの質問をもう一度締め切っても失敗にしない
        }

        private static int Responded(string detail)
        {
            var mark = detail.IndexOf('　');
            if (mark < 0 || !detail.Contains("/")) return -1;
            return int.Parse(detail.Substring(mark + 1).Split('/')[0].Trim(), CultureInfo.InvariantCulture);
        }
    }

    /// <summary>選んでいるスライドの集まり（PowerPoint の SlideRange の代わり）。</summary>
    public sealed class FakeRange
    {
        private readonly FakeSlide[] _slides;

        public FakeRange(params FakeSlide[] slides)
        {
            _slides = slides;
        }

        public int Count => _slides.Length;
        public FakeSlide Item(int index) => _slides[index - 1];
    }
}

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
        private LinkSettings _savedLink;

        public AddInFlowTests()
        {
            _app.Windows.Add(_editWindow);
            _editWindow.Presentation = _presentation;
            LinkPipe.Settings = new LinkSettings(); // つなぐ先は、テストごとに「この PC」から始める
            _addIn.SaveLink = saved => _savedLink = saved; // 利用者の設定ファイルには書かない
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
            LinkPipe.Settings = new LinkSettings();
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

        /// <summary>スライドショーでスペースキーを押す。投票に使われたら true（PowerPoint には渡らない）。</summary>
        private bool Space() => _addIn.HandleSpaceKey();

        /// <summary>バージョン 0.13.0 までの作り（見えない目印の図形とアニメーション）の質問スライドにする。</summary>
        private static void MakeOldStyle(FakeSlide slide)
        {
            foreach (var step in new[] { "start", "close", "show" })
            {
                var mark = slide.Shapes.AddShape(1, 0f, 0f, 1f, 1f);
                mark.Tags.Add("KEYPOLL_STEP", step);
                slide.TimeLine.MainSequence.AddEffect(mark, 1, 0, 1);
            }
            slide.Tags.Add("KEYPOLL_STEP", "1");
        }

        /// <summary>前のバージョンの質問スライドで、クリックで進む段取りを1つ進める（PowerPoint が出来事を送るのと同じ）。</summary>
        private void Click(FakeWindow show, FakeSlide slide, string step)
        {
            var effect = slide.TimeLine.MainSequence.Effects.Single(e => e.Shape.Tags.Item("KEYPOLL_STEP") == step);
            Assert.Contains(effect.Shape, slide.Shapes.All);
            _addIn.HandleSlideShowNextClick(show, effect);
        }

        private void EndShow()
        {
            _app.SlideShowWindows.Clear();
            _addIn.HandleSlideShowEnd();
        }

        private void StartReceiver(string arguments = "")
        {
            var exe = Environment.GetEnvironmentVariable("KEYPOLL_EXE");
            Assert.False(string.IsNullOrEmpty(exe), "環境変数 KEYPOLL_EXE に、受信機アプリ（keypoll.exe）の場所を入れてください。");
            Assert.True(File.Exists(exe), "受信機アプリが見つかりません: " + exe);
            _receiver = Process.Start(new ProcessStartInfo(exe, arguments) { UseShellExecute = false });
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
                Assert.True(limit.Elapsed < TimeSpan.FromSeconds(30), what + "（今の表示：" + Label(Ribbon.Detail) + "／" + Label(Ribbon.Status) + "／" + Label(Ribbon.CheckInfo) + "／受信機アプリ：" + (_receiver == null ? "起動していない" : _receiver.HasExited ? "終了（コード " + _receiver.ExitCode + "）" : "動いている") + "）");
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
            // スペースキーで進める質問の印が付く。スライドを送るキーで投票が進まないよう、目印の図形もアニメーションも入れない
            Assert.Equal("key", slide.Tags.Item("KEYPOLL_STEP"));
            Assert.Empty(slide.TimeLine.MainSequence.Effects);
            Assert.Empty(slide.Drawn); // 答えの行が無いスライドには、棒を出さない

            Press(Ribbon.AddResult);

            Assert.Empty(_messages);
            Assert.Equal(3, _presentation.Slides.Count);
            var result = _presentation.Slides.Item(2);
            Assert.Same(other, _presentation.Slides.Item(3));
            Assert.Equal(id, result.Tags.Item("KEYPOLL_RESULT_OF"));
            Assert.Equal("好きな季節は？", result.Shapes.Title.TextFrame.TextRange.Text);
            // 編集の画面には見本が出る：6つの答えに、名前・棒・割合が1つずつ（本文が無いので番号だけ）
            Assert.Equal("15", result.Tags.Item("KEYPOLL_STYLE")); // 標準は、答えごとに色・立体
            Assert.Equal(18, result.Drawn.Count());
            Assert.All(Enumerable.Range(1, 6), n => Assert.Single(result.Bars(n)));
            var sampleTexts = result.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).ToList();
            Assert.Equal(6, sampleTexts.Count(t => t == BarLayout.SamplePercent));
            Assert.Contains("6", sampleTexts);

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
            Assert.Equal("", slide.Tags.Item("KEYPOLL_STEP"));
            Assert.DoesNotContain(slide.Shapes.All, s => s.Tags.Item("KEYPOLL_STEP").Length > 0); // 段取りの目印も片づける
        }

        [Fact]
        public void 質問スライドの答えの下に見本の棒を出し_デザインを替えられ_やめると片づける()
        {
            var slide = NewSlide("好きな季節は？");
            var body = slide.Shapes.AddBody("Q：好きな季節はどれですか\r①春\r②夏\r③秋\r④冬");
            Select(slide);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);

            Press(Ribbon.MakeQuestion);

            Assert.Empty(_messages);
            Assert.Equal("15", slide.Tags.Item("KEYPOLL_STYLE"));
            // 本文の下から4行が答え。それぞれの行のすぐ下、次の行とのすき間に棒が入る
            for (var n = 1; n <= 4; n++)
            {
                var bar = Assert.Single(slide.Bars(n));
                var lineTop = body.Top + body.LinePitch * n; // 1行目は質問文
                Assert.True(bar.Top >= lineTop + 24f, "棒が答えの文字に重なっています");
                Assert.True(bar.Top + bar.Height <= lineTop + body.LinePitch + 0.01f, "棒が次の行に重なっています");
                Assert.Equal(body.Left, bar.Left);
                Assert.Equal(BarColor.ToOle(BarColor.DefaultFor(BarStyle.ColorfulSolid, n - 1)), bar.Fill.ForeColor.RGB);
            }
            var percents = slide.Drawn.Where(s => s.Kind == "text").ToList();
            Assert.Equal(4, percents.Count); // 答えの名前は書き足さない（スライドに書いてある）
            Assert.All(percents, t => Assert.Equal(BarLayout.SamplePercent, t.TextFrame.TextRange.Text));
            Assert.All(percents, t => Assert.Equal(BarColor.ToOle(BarColor.PercentRed), t.TextFrame.TextRange.Font.Color.RGB));
            Assert.All(slide.Drawn, s => Assert.InRange(s.Left + s.Width, 0f, body.Left + body.Width + 0.01f));
            Assert.Equal("Q：好きな季節はどれですか\r①春\r②夏\r③秋\r④冬", body.TextFrame.TextRange.Text); // 本文には触らない

            // 質問スライドを選んだまま、棒のデザインと色を変える
            slide.Bars(3)[0].Fill.ForeColor.RGB = BarColor.ToOle(0x123456);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Round - 1);
            Assert.Equal("2", slide.Tags.Item("KEYPOLL_STYLE"));
            Assert.Equal("123456", slide.Tags.Item("KEYPOLL_COLOR_3"));
            Assert.Equal(BarColor.ToOle(0x123456), Assert.Single(slide.Bars(3)).Fill.ForeColor.RGB);
            Assert.Equal(8, slide.Drawn.Count()); // 描き直しても増えない

            // もう一度「質問にする」を押しても、見本と段取りは増えない
            Press(Ribbon.MakeQuestion);
            Assert.Equal(8, slide.Drawn.Count());
            Assert.DoesNotContain(slide.Shapes.All, s => s.Tags.Item("KEYPOLL_STEP").Length > 0);

            // バージョン 0.13.0 までに作ったスライド（目印の図形で進む）は、「質問にする」でスペースキーの形に直す
            MakeOldStyle(slide);
            Assert.Equal(3, slide.TimeLine.MainSequence.Effects.Count);
            Press(Ribbon.MakeQuestion);
            Assert.Equal("key", slide.Tags.Item("KEYPOLL_STEP"));
            Assert.Empty(slide.TimeLine.MainSequence.Effects);
            Assert.DoesNotContain(slide.Shapes.All, s => s.Tags.Item("KEYPOLL_STEP").Length > 0);

            Press(Ribbon.ClearQuestion);
            Assert.Empty(_messages);
            Assert.Empty(slide.Drawn);
            Assert.DoesNotContain(slide.Shapes.All, s => s.Tags.Item("KEYPOLL_STEP").Length > 0);
            Assert.Contains(body, slide.Shapes.All);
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
        public void 棒のデザインは14種類とも描けて_利用者が変えた色を覚える()
        {
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("1. 春\r2. 夏\r3. 秋\r4. 冬\r5. 決められない");
            var other = NewSlide(null);
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 5 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);

            // 結果スライドを選んでいないときは、次に追加する結果スライドのデザインになる
            Select(other);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Round - 1);
            Assert.Empty(other.Drawn);
            Select(question);
            Press(Ribbon.AddResult);
            var result = _presentation.Slides.Item(2);
            Assert.Equal("2", result.Tags.Item("KEYPOLL_STYLE"));
            var names = result.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).Where(t => t.Contains("　")).ToArray();
            Assert.Equal(new[] { "1　春", "2　夏", "3　秋", "4　冬", "5　決められない" }, names);

            // 結果スライドを選ぶと、選択欄がそのスライドのデザインになる
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Dots - 1);
            Select(result);
            _addIn.HandleSlideSelectionChanged(new FakeRange(result));
            Assert.Equal(BarStyle.Round - 1, _addIn.GetSelectedItemIndex(new FakeControl(Ribbon.BarStyle)));

            for (var style = 1; style <= BarStyle.Count; style++)
            {
                _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", style - 1);

                Assert.Equal(style.ToString(CultureInfo.InvariantCulture), result.Tags.Item("KEYPOLL_STYLE"));
                Assert.All(Enumerable.Range(1, 5), n => Assert.NotEmpty(result.Bars(n)));
                Assert.Equal(10, result.Drawn.Count(s => s.Kind == "text")); // 名前と割合が5つずつ。描き直しても増えない
                Assert.All(result.Drawn, s =>
                {
                    Assert.InRange(s.Left, 0f, 960f);
                    Assert.InRange(s.Left + s.Width, 0f, 960.01f);
                    Assert.InRange(s.Top, 0f, 540f);
                    Assert.InRange(s.Top + s.Height, 0f, 540.01f);
                });
            }
            Assert.Empty(_messages);

            // デザインごとの形
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Blocks - 1);
            Assert.True(result.Bars(2).Count > 3);
            Assert.All(result.Bars(2), b => Assert.Equal(result.Bars(2)[0].Width, b.Width)); // 途中で切れたブロックが無い
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Slant - 1);
            Assert.Equal("freeform", Assert.Single(result.Bars(2)).Kind);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Gradient - 1);
            Assert.Equal("gradient", Assert.Single(result.Bars(2)).Fill.Kind);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Stripes - 1);
            Assert.Equal("pattern", Assert.Single(result.Bars(2)).Fill.Kind);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.ColorfulRound - 1);
            Assert.Equal(5, Enumerable.Range(1, 5).Select(n => result.Bars(n)[0].Fill.ForeColor.RGB).Distinct().Count());

            // 利用者が、2番の棒の色を PowerPoint の塗りつぶしで変えた
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Square - 1);
            Assert.All(Enumerable.Range(1, 5), n => Assert.Equal(BarColor.ToOle(BarColor.Blue), result.Bars(n)[0].Fill.ForeColor.RGB));
            Assert.Equal("", result.Tags.Item("KEYPOLL_COLOR_2"));
            const int orange = 0xD9480F;
            result.Bars(2)[0].Fill.ForeColor.RGB = BarColor.ToOle(orange);

            // デザインを替えても、変えた色は残る。変えていない棒は、そのデザインの標準の色になる
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Outline - 1);
            Assert.Equal("D9480F", result.Tags.Item("KEYPOLL_COLOR_2"));
            Assert.Equal("", result.Tags.Item("KEYPOLL_COLOR_1"));
            Assert.Equal(BarColor.ToOle(orange), result.Bars(2)[0].Line.ForeColor.RGB); // 枠線つきは、枠線がその色
            Assert.Equal(-1, result.Bars(2)[0].Line.Visible);
            Assert.Equal(BarColor.ToOle(BarColor.Blue), result.Bars(1)[0].Line.ForeColor.RGB);
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.ColorfulRound - 1);
            Assert.Equal(BarColor.ToOle(orange), result.Bars(2)[0].Fill.ForeColor.RGB);
            Assert.Equal(BarColor.ToOle(BarColor.DefaultFor(BarStyle.ColorfulRound, 2)), result.Bars(3)[0].Fill.ForeColor.RGB);

            // 標準の色に戻したら、覚えていた色を忘れる
            result.Bars(2)[0].Fill.ForeColor.RGB = BarColor.ToOle(BarColor.DefaultFor(BarStyle.ColorfulRound, 1));
            _addIn.OnDropDown(new FakeControl(Ribbon.BarStyle), "", BarStyle.Square - 1);
            Assert.Equal("", result.Tags.Item("KEYPOLL_COLOR_2"));
            Assert.Equal(BarColor.ToOle(BarColor.Blue), result.Bars(2)[0].Fill.ForeColor.RGB);
            Assert.Empty(_messages);
        }

        [Fact]
        public void 答えが10個なら2列に分けて収める()
        {
            var question = NewSlide("好きな番号は？");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 10 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.AddResult);
            var result = _presentation.Slides.Item(2);

            Assert.Empty(_messages);
            Assert.All(Enumerable.Range(1, 10), n => Assert.Single(result.Bars(n)));
            Assert.Equal(result.Bars(1)[0].Left, result.Bars(5)[0].Left);
            Assert.True(result.Bars(6)[0].Left > 480f);
            Assert.Equal(result.Bars(1)[0].Top, result.Bars(6)[0].Top);
            Assert.All(result.Drawn, s => Assert.InRange(s.Top + s.Height, 0f, 540.01f));
        }

        [Fact]
        public void 受信機アプリが無いと失敗を知らせ_起動後は投票から結果まで通る()
        {
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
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
            Assert.Equal("スペースキーで受付を始めます", Label(Ribbon.Detail)); // 入っただけでは始めない
            Assert.Empty(question.Drawn); // 編集のときの見本は、スライドショーでは消す
            Assert.True(Space());
            Assert.Equal("受付を始められませんでした", Label(Ribbon.Detail));
            GoTo(show, result);
            Assert.Equal("結果を出せませんでした", Label(Ribbon.Detail));
            var notice = Assert.Single(result.Drawn);
            Assert.Contains("集計を受け取れませんでした", notice.TextFrame.TextRange.Text);
            Assert.Empty(result.Bars(1)); // 黙って 0 票のグラフを出さない
            EndShow();
            Press(Ribbon.Refresh);
            Assert.Contains("起動していません", Label(Ribbon.Status));

            // --- 受信機アプリ（練習モード）を起動 ---
            StartReceiver();
            Press(Ribbon.Refresh);
            Assert.StartsWith("受信機：接続中（キーパッド ", Label(Ribbon.Status));

            show = StartShow();
            GoTo(show, question);
            Assert.Equal("スペースキーで受付を始めます", Label(Ribbon.Detail));
            Assert.Empty(question.Drawn);
            Assert.True(Space()); // スペースは投票に使い、PowerPoint には渡さない
            Assert.StartsWith("受付中　0 / ", Label(Ribbon.Detail));
            Assert.Empty(question.Drawn); // 受付中は棒を出さない
            var eligible = int.Parse(Label(Ribbon.Detail).Split('/')[1].Replace("台", "").Trim(), CultureInfo.InvariantCulture);
            Assert.True(eligible > 0);

            // 練習モードの架空の投票が、0.4 秒ごとの集計で増えていく
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 10, "回答数が増えませんでした");

            // もう一度スペースを押すと締め切る。結果はまだ出さない
            Assert.True(Space());
            Assert.StartsWith("締め切りました　", Label(Ribbon.Detail));
            Assert.Empty(question.Drawn);
            Assert.False(LinkPipe.Send(QuestionSpec.TallyJson).IsOpen);
            // さらにもう一度押すと、質問スライドの答えの下に結果が出る
            Assert.True(Space());
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            var responded = Responded(Label(Ribbon.Detail));
            Assert.True(responded >= 10);
            var closed = LinkPipe.Send(QuestionSpec.TallyJson);
            Assert.True(closed.Ok, closed.Error);
            Assert.False(closed.IsOpen);
            Assert.Equal(responded, closed.Responded);
            var placed = Enumerable.Range(1, 4).Select(n => Assert.Single(question.Bars(n))).ToList();
            Assert.Equal(closed.ChoiceCounts.Select(c => BarLayout.Percent(c, responded)).ToArray(),
                question.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).ToArray());
            var most = Array.IndexOf(closed.ChoiceCounts, closed.ChoiceCounts.Max());
            Assert.All(placed, b => Assert.True(b.Width <= placed[most].Width + 0.01f)); // いちばん多い答えがいちばん長い
            // 結果を出したあとのスペースは、投票に使わない（PowerPoint のいつもの動きになる）。結果は消さない
            Assert.False(Space());
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            Assert.Equal(4, question.Drawn.Count(s => s.Kind == "text"));
            Assert.False(LinkPipe.Send(QuestionSpec.TallyJson).IsOpen);

            GoTo(show, result);

            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            Assert.Equal(responded, Responded(Label(Ribbon.Detail)));
            Assert.Contains(userShape, result.Shapes.All); // 利用者が置いた図形は消さない
            var bars = Enumerable.Range(1, 4).Select(n => Assert.Single(result.Bars(n))).ToList();
            Assert.All(bars, b => Assert.Equal(0, b.Line.Visible));
            Assert.Equal(Enumerable.Range(0, 4).Select(i => BarColor.ToOle(BarColor.DefaultFor(BarStyle.Default, i))).ToArray(),
                bars.Select(b => b.Fill.ForeColor.RGB).ToArray());
            var texts = result.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).ToList();
            Assert.DoesNotContain(texts, t => t.Contains("受け取れません"));
            // 答えの名前は、質問スライドの本文から読む
            Assert.Equal(new[] { "1　春", "2　夏", "3　秋", "4　冬" }, texts.Where(t => t.Contains("　")).ToArray());
            // 割合は、回答した台数に対する物。いちばん多い答えの棒がいちばん長い
            var tally = LinkPipe.Send(QuestionSpec.TallyJson);
            Assert.True(tally.Ok, tally.Error);
            Assert.Equal(responded, tally.ChoiceCounts.Sum()); // 1つ選ぶ質問なので、票の合計は回答した台数と同じ
            Assert.Equal(tally.ChoiceCounts.Select(c => BarLayout.Percent(c, responded)).ToArray(),
                texts.Where(t => t.EndsWith("%", StringComparison.Ordinal)).ToArray());
            var longest = Array.IndexOf(tally.ChoiceCounts, tally.ChoiceCounts.Max());
            Assert.All(bars, b => Assert.True(b.Width <= bars[longest].Width + 0.01f));
            Assert.DoesNotContain(texts, t => t.Contains("台")); // 台数は客席に見せない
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

            // 質問スライドに戻ると、このスライドショーで締め切った結果を出し直す
            GoTo(show, question);
            Assert.Equal(4, question.Drawn.Count(s => s.Kind == "text"));
            Assert.All(Enumerable.Range(1, 4), n => Assert.Single(question.Bars(n)));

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

        [Fact]
        public void タブから機器チェックを始めて進み具合を見られ_受付中は始められない()
        {
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            Assert.Empty(_messages);

            // 受信機アプリが無いときは、理由を知らせる
            Assert.False(LinkPipe.Send(QuestionSpec.StatusJson).Ok, "テストの前から受信機アプリが動いています。止めてから実行してください。");
            Press(Ribbon.Check);
            Assert.Contains("起動していません", Assert.Single(_messages));
            _messages.Clear();

            StartReceiver();
            Press(Ribbon.Refresh);
            Assert.Equal("機器チェック：まだしていません", Label(Ribbon.CheckInfo));

            // 受付中は始められない（アドインが止める）
            var show = StartShow();
            GoTo(show, question);
            Assert.True(Space());
            Press(Ribbon.Check);
            Assert.Contains("受付中", Assert.Single(_messages));
            _messages.Clear();
            Assert.True(Space()); // 締切
            EndShow();

            // 受付中でなければ始まり、押したあとは自分で進み具合を取り続ける
            Press(Ribbon.Check);
            Assert.Empty(_messages);
            Assert.StartsWith("機器チェック中：応答 ", Label(Ribbon.CheckInfo));
            PollUntil(() => Label(Ribbon.CheckInfo).StartsWith("機器チェック中：応答 ") && !Label(Ribbon.CheckInfo).StartsWith("機器チェック中：応答 0 /"),
                "機器チェックの応答が増えるのを待った");

            // もう始まっているときは、受信機アプリが断る
            Press(Ribbon.Check);
            Assert.Contains("もう始まっています", Assert.Single(_messages));
            _messages.Clear();

            // バックアップ（見るだけ）の PC からは始めない
            LinkPipe.Settings = new LinkSettings { UseServer = true, Address = "127.0.0.1", Key = "abcdef", WatchOnly = true };
            Press(Ribbon.Check);
            Assert.Contains("バックアップ", Assert.Single(_messages));
        }

        [Fact]
        public void 旧ソフトで作った質問スライドを取り込む()
        {
            // 何も無いファイル
            NewSlide("ごあいさつ");
            Press(Ribbon.ImportLegacy);
            Assert.Contains("見つかりませんでした", Assert.Single(_messages));
            _messages.Clear();

            // 旧ソフトの質問：1つ選ぶ・5択・正解 1。タグはスライドに付いている
            var single = NewSlide("いちばん人口の多い町は？");
            single.Shapes.AddBody("みなと町\rやま町\rかわ町\rもり町\rはま町");
            foreach (var pair in new[] { ("ANSWERTYPE", "1"), ("ELECTNUM", "1"), ("POINT", "~10~0~0~0~0"), ("CORRECTITEM", "1"), ("ISUSETIMER", "False"), ("COUNTDOWN", "10") })
                single.Tags.Add(pair.Item1, pair.Item2);
            var chart = single.Shapes.AddNamed("powercom_poller", "");
            var clock = single.Shapes.AddNamed("powercom_countdown", "10");
            var userShape = single.Shapes.AddUserShape();
            // 複数選ぶ・3択・タイマー 20 秒。タグは、旧ソフトのグラフの図形にだけ付いている
            var multi = NewSlide("行ったことのある所は？");
            multi.Shapes.AddBody("海\r山\r川");
            var multiChart = multi.Shapes.AddNamed("powercom_poller", "");
            foreach (var pair in new[] { ("ANSWERTYPE", "9"), ("ELECTNUM", "2"), ("POINT", "0~0~0~0"), ("ISUSETIMER", "True"), ("COUNTDOWN", "20") })
                multiChart.Tags.Add(pair.Item1, pair.Item2);
            // 目盛りで答える質問：答えが1つの枠に並んでいない
            var scale = NewSlide("満足していますか？");
            scale.Tags.Add("ANSWERTYPE", "1");
            scale.Tags.Add("POINT", "0~0~0~0~0~0");
            // 答えを4つから3つに減らしたスライド：旧ソフトの設定は4つのまま。答えは番号つきの箇条書き
            var fewer = NewSlide("好きな季節は？");
            fewer.Shapes.AddBody("答えを1つ選んでください\r押し直すときは C を押してください");
            fewer.Shapes.AddBody("春\r夏\r秋").Numbered = true;
            var fewerChart = fewer.Shapes.AddNamed("powercom_poller", "");
            foreach (var pair in new[] { ("ANSWERTYPE", "1"), ("ELECTNUM", "2"), ("POINT", "~0~0~0~0"), ("ISUSETIMER", "false"), ("COUNTDOWN", "0") })
                fewerChart.Tags.Add(pair.Item1, pair.Item2);
            // 対応していない種類
            var election = NewSlide("役員を選んでください");
            election.Tags.Add("ANSWERTYPE", "14");
            election.Tags.Add("POINT", "0~0~0~0");

            Press(Ribbon.ImportLegacy);

            var message = Assert.Single(_messages);
            Assert.StartsWith("旧ソフトの質問を 4 枚、取り込みました。", message);
            Assert.Contains("5 枚目：選択肢の数は、旧ソフトの設定では 4 でしたが、スライドの答えが 3 行なので 3 にしました", message);
            Assert.Contains("4 枚目：答えが1つの枠に1行ずつ書かれていない", message);
            Assert.Contains("6 枚目：この種類の質問（旧ソフトの種類 14）には、まだ対応していません（取り込んでいません）", message);
            Assert.Contains("別の名前にして保存", message);
            _messages.Clear();

            Assert.Equal(32, single.Tags.Item("KEYPOLL_ID").Length);
            Assert.Equal("singleChoice", single.Tags.Item("KEYPOLL_KIND"));
            Assert.Equal("5", single.Tags.Item("KEYPOLL_CHOICES"));
            Assert.Equal("1", single.Tags.Item("KEYPOLL_CORRECT"));
            Assert.Equal("0", single.Tags.Item("KEYPOLL_TIME")); // 旧ソフトでタイマーを使わない設定
            Assert.Equal("key", single.Tags.Item("KEYPOLL_STEP"));
            Assert.Equal("1", single.Tags.Item("ANSWERTYPE")); // 旧ソフトのタグは残す
            // 旧ソフトの図形は、消さずに隠す。利用者の図形には触らない
            Assert.Contains(chart, single.Shapes.All);
            Assert.Equal(0, chart.Visible);
            Assert.Equal(0, clock.Visible);
            Assert.Equal(-1, userShape.Visible);
            // 答えの下に見本の棒が出る。正解の印つき
            Assert.All(Enumerable.Range(1, 5), n => Assert.Single(single.Bars(n)));
            Assert.Equal("–%　正解", single.Drawn.First(s => s.Kind == "text").TextFrame.TextRange.Text);

            Assert.Equal("3", fewer.Tags.Item("KEYPOLL_CHOICES"));
            Assert.All(Enumerable.Range(1, 3), n => Assert.Single(fewer.Bars(n)));

            Assert.Equal("multiChoice", multi.Tags.Item("KEYPOLL_KIND"));
            Assert.Equal("3", multi.Tags.Item("KEYPOLL_CHOICES"));
            Assert.Equal("2", multi.Tags.Item("KEYPOLL_MAX"));
            Assert.Equal("20", multi.Tags.Item("KEYPOLL_TIME"));
            Assert.Equal(0, multiChart.Visible);

            Assert.Equal("5", scale.Tags.Item("KEYPOLL_CHOICES"));
            Assert.Empty(scale.Drawn);
            Assert.Equal("", election.Tags.Item("KEYPOLL_ID"));

            // 選ぶと、読み替えた設定がタブに出る
            Select(multi);
            _addIn.HandleSlideSelectionChanged(new FakeRange(multi));
            Assert.Equal("このスライド：質問（複数選ぶ・3択・20 秒）", Label(Ribbon.SlideInfo));

            // もう一度押しても、取り込み済みのスライドの識別子は変わらない
            var id = single.Tags.Item("KEYPOLL_ID");
            Press(Ribbon.ImportLegacy);
            Assert.StartsWith("旧ソフトの質問を 0 枚、取り込みました。\r\n取り込み済みの 4 枚は、そのままにしました。", Assert.Single(_messages));
            Assert.Equal(id, single.Tags.Item("KEYPOLL_ID"));
        }

        [Fact]
        public void 前のバージョンの目印つきの質問スライドは_送りのボタンで進む()
        {
            StartReceiver();
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            MakeOldStyle(question);

            var show = StartShow();
            GoTo(show, question);
            Assert.Equal("ボタンで受付を始めます", Label(Ribbon.Detail));
            // スペースは取らない。PowerPoint がアニメーションを進め、その出来事で動く
            Assert.False(Space());
            Assert.Equal("ボタンで受付を始めます", Label(Ribbon.Detail));
            Click(show, question, "show"); // 始める前に結果の段取りまで進んでも、何も出さない
            Assert.Equal("この質問は、まだ受け付けていません", Label(Ribbon.Detail));
            Click(show, question, "start");
            Assert.StartsWith("受付中　0 / ", Label(Ribbon.Detail));
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 5, "回答数が増えませんでした");
            Click(show, question, "start"); // 戻って進め直しても、受付をやり直さない
            Assert.False(Space());
            Click(show, question, "close");
            Assert.StartsWith("締め切りました　", Label(Ribbon.Detail));
            Assert.Empty(question.Drawn);
            Click(show, question, "show");
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            Assert.Equal(4, question.Drawn.Count(s => s.Kind == "text"));
            Click(show, question, "start"); // 締め切ったあとに「開始」がもう一度来ても、結果を消さない
            Assert.Equal("締切済みです。やり直すときは「受付開始」を押してください", Label(Ribbon.Detail));
            Assert.Equal(4, question.Drawn.Count(s => s.Kind == "text"));
            EndShow();
        }

        [Fact]
        public void 途中から替わったPCは_済んだ質問の結果を出し_受付をやり直さない()
        {
            StartReceiver();
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            var id = question.Tags.Item("KEYPOLL_ID");
            var show = StartShow();
            GoTo(show, question);
            Assert.True(Space());
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 5, "回答数が増えませんでした");
            Assert.True(Space());
            Assert.True(Space());
            var closed = LinkPipe.Send(QuestionSpec.TallyJsonFor(id));
            Assert.False(closed.IsOpen);
            var expected = closed.ChoiceCounts.Select(c => BarLayout.Percent(c, closed.Responded)).ToArray();

            // --- ここでメイン PC が止まった想定。同じファイルを開いている別の PowerPoint が、途中から替わる ---
            var otherApp = new FakeApp();
            var otherEdit = new FakeWindow();
            otherApp.Windows.Add(otherEdit);
            var otherPresentation = new FakePresentation();
            var other = new Connect();
            var otherMessages = new List<string>();
            other.ShowMessage = otherMessages.Add;
            other.SaveLink = saved => { };
            other.Attach(otherApp);
            other.OnRibbonLoad(new FakeRibbon());
            try
            {
                var otherQuestion = otherPresentation.Slides.Add(1, 12);
                otherQuestion.Shapes.AddTitle("好きな季節は？");
                otherQuestion.Shapes.AddBody("春\r夏\r秋\r冬");
                otherQuestion.Tags.Add("KEYPOLL_ID", id);
                otherEdit.View.Current = otherQuestion;
                other.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
                other.OnButton(new FakeControl(Ribbon.MakeQuestion));
                string OtherDetail() => other.GetLabel(new FakeControl(Ribbon.Detail));
                string[] Percents() => otherQuestion.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).ToArray();

                var otherShow = new FakeWindow();
                otherApp.SlideShowWindows.Add(otherShow);
                other.HandleSlideShowBegin(otherShow);
                otherShow.View.Current = otherQuestion;
                other.HandleSlideShowNextSlide(otherShow);
                // 済んだ質問は、入っただけで結果が出る
                Assert.StartsWith("結果を出しました　", OtherDetail());
                Assert.Equal(expected, Percents());

                // スペースを押しても、受付をやり直さない（結果はもう出ているので、PowerPoint に渡す）
                Assert.False(other.HandleSpaceKey());
                Assert.StartsWith("結果を出しました　", OtherDetail());
                var after = LinkPipe.Send(QuestionSpec.TallyJsonFor(id));
                Assert.False(after.IsOpen);
                Assert.Equal(closed.Responded, after.Responded);
                Assert.Equal(expected, Percents());

                // やり直したいときは、タブの「受付開始」でできる
                other.OnButton(new FakeControl(Ribbon.Open));
                Assert.Empty(otherMessages);
                Assert.True(LinkPipe.Send(QuestionSpec.TallyJsonFor(id)).IsOpen);
                other.OnButton(new FakeControl(Ribbon.Close));
                otherApp.SlideShowWindows.Clear();
                other.HandleSlideShowEnd();
                Assert.Empty(otherMessages);
            }
            finally
            {
                var none = Array.CreateInstance(typeof(object), 0);
                other.OnDisconnection(0, ref none);
            }
            EndShow();
            Assert.Empty(_messages);
        }

        [Fact]
        public void タブから受信機アプリを起動し_正解と制限時間つきの質問を通す()
        {
            var exe = Environment.GetEnvironmentVariable("KEYPOLL_EXE");
            Assert.True(File.Exists(exe), "受信機アプリが見つかりません: " + exe);
            Assert.False(LinkPipe.Send(QuestionSpec.StatusJson).Ok, "テストの前から受信機アプリが動いています。止めてから実行してください。");

            // --- 受信機アプリを起動 ---
            _addIn.ReadReceiverPath = () => null;
            Press(Ribbon.Launch);
            Assert.Contains("場所が分かりません", Assert.Single(_messages));
            _messages.Clear();
            _addIn.ReadReceiverPath = () => exe;
            _addIn.StartReceiver = path => _receiver = Process.Start(new ProcessStartInfo(path) { UseShellExecute = false });
            Press(Ribbon.Launch);
            Assert.Empty(_messages);
            Assert.NotNull(_receiver);
            Assert.Equal("受信機アプリを起動しています…", Label(Ribbon.Status));
            var starting = Stopwatch.StartNew();
            while (!Label(Ribbon.Status).StartsWith("受信機：接続中", StringComparison.Ordinal))
            {
                Assert.True(starting.Elapsed < TimeSpan.FromSeconds(60), "起動した受信機アプリの状態が、タブに出ませんでした: " + Label(Ribbon.Status));
                Thread.Sleep(200);
                _addIn.PollNow();
            }
            Press(Ribbon.Launch); // もう動いているときは、2つ目を起動しない
            Assert.Contains("もう動いています", Assert.Single(_messages));
            _messages.Clear();

            // --- 正解と制限時間つきの質問 ---
            var question = NewSlide("いちばん暑い季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Assert.Equal(5, _addIn.GetItemCount(new FakeControl(Ribbon.Correct))); // なし、1〜4
            _addIn.OnDropDown(new FakeControl(Ribbon.Correct), "", 2);
            _addIn.OnDropDown(new FakeControl(Ribbon.TimeLimit), "", Array.IndexOf(QuestionSpec.TimeLimits, 10));
            Press(Ribbon.MakeQuestion);
            Assert.Empty(_messages);
            Assert.Equal("2", question.Tags.Item("KEYPOLL_CORRECT"));
            Assert.Equal("10", question.Tags.Item("KEYPOLL_TIME"));
            Assert.Equal("このスライド：質問（1つ選ぶ・4択・正解 2・10 秒）", Label(Ribbon.SlideInfo));
            // 見本にも、正解の印を出す
            var sample = question.Drawn.Where(s => s.Kind == "text").ToList();
            Assert.Equal(new[] { "–%", "–%　正解", "–%", "–%" }, sample.Select(s => s.TextFrame.TextRange.Text).ToArray());
            Assert.Equal(BarColor.ToOle(BarColor.CorrectGreen), sample[1].TextFrame.TextRange.Font.Color.RGB);

            var show = StartShow();
            GoTo(show, question);
            Assert.True(Space());
            Assert.StartsWith("受付中　残り ", Label(Ribbon.Detail));
            var timer = Assert.Single(question.Drawn, s => s.Tags.Item("KEYPOLL_TIMER") == "1");
            Assert.StartsWith("残り ", timer.TextFrame.TextRange.Text);
            Assert.InRange(timer.Left + timer.Width, 0f, 960.01f);
            Assert.Empty(question.Bars(1)); // 受付中は棒を出さない

            // 10 秒たつと、受信機アプリが締め切る。結果は、次のボタンまで出さない
            PollUntil(() => Label(Ribbon.Detail).StartsWith("時間になったので締め切りました　", StringComparison.Ordinal), "時間切れで締め切られませんでした");
            Assert.Equal("時間です", timer.TextFrame.TextRange.Text);
            Assert.Single(question.Drawn);
            var closed = LinkPipe.Send(QuestionSpec.TallyJson);
            Assert.True(closed.Ok, closed.Error);
            Assert.False(closed.IsOpen);
            Assert.True(closed.Responded > 0, "練習モードの投票が1つも入りませんでした。");

            Assert.True(Space()); // 時間切れで締切済みなので、次のスペースで結果が出る
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            Assert.EndsWith("　正解 " + closed.CorrectCount + " 台", Label(Ribbon.Detail));
            Assert.DoesNotContain(question.Drawn, s => s.Tags.Item("KEYPOLL_TIMER") == "1");
            var texts = question.Drawn.Where(s => s.Kind == "text").ToList();
            Assert.Equal(closed.ChoiceCounts.Select((c, i) => BarLayout.Percent(c, closed.Responded) + (i == 1 ? "　正解" : "")).ToArray(),
                texts.Select(s => s.TextFrame.TextRange.Text).ToArray());
            Assert.Equal(BarColor.ToOle(BarColor.CorrectGreen), texts[1].TextFrame.TextRange.Font.Color.RGB);
            Assert.Equal(BarColor.ToOle(BarColor.PercentRed), texts[0].TextFrame.TextRange.Font.Color.RGB);
            Assert.All(question.Drawn, s => Assert.InRange(s.Left + s.Width, 0f, 960.01f));
            EndShow();
            Assert.Empty(_messages);
        }

        [Fact]
        public void サーバーPCにLANでつなぎ_バックアップは見るだけでメインと同じ結果を映す()
        {
            int port;
            var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
            probe.Start();
            port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            const string key = "mihon-kagi-2468";
            StartReceiver("--lan-port " + port.ToString(CultureInfo.InvariantCulture) + " --lan-key " + key);
            var address = "127.0.0.1:" + port.ToString(CultureInfo.InvariantCulture);

            // --- タブの「つなぐ先」で、サーバー PC を選ぶ ---
            Assert.False(_addIn.GetEnabled(new FakeControl(Ribbon.ServerAddress)));
            _addIn.OnDropDown(new FakeControl(Ribbon.Target), "", 1);
            Assert.True(_addIn.GetEnabled(new FakeControl(Ribbon.ServerAddress)));
            Assert.Contains("アドレスを入れてください", Label(Ribbon.Status)); // まだ入れていない
            _addIn.OnEditChange(new FakeControl(Ribbon.ServerAddress), " " + address + " ");
            Assert.Contains("合言葉を入れてください", Label(Ribbon.Status));
            _addIn.OnEditChange(new FakeControl(Ribbon.ServerKey), "chigau-kagi-000");
            Assert.Contains("合言葉が合いません", Label(Ribbon.Status));
            _addIn.OnEditChange(new FakeControl(Ribbon.ServerKey), key);
            Assert.StartsWith("サーバー PC の受信機：接続中（キーパッド ", Label(Ribbon.Status));
            Assert.Equal(address, _addIn.GetText(new FakeControl(Ribbon.ServerAddress)));
            Assert.True(_savedLink.UseServer);
            Assert.Equal(address, _savedLink.Address);
            Assert.Equal(key, _savedLink.Key);
            Assert.False(_savedLink.WatchOnly);
            Assert.Empty(_messages);
            var main = LinkPipe.Settings;
            var backup = main.Copy();
            backup.WatchOnly = true;

            // --- メイン PC の質問スライド ---
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.AddResult);
            var result = _presentation.Slides.Item(2);

            // --- バックアップ PC：同じファイルを開いた別の PowerPoint ---
            var backupApp = new FakeApp();
            var backupEdit = new FakeWindow();
            backupApp.Windows.Add(backupEdit);
            var backupPresentation = new FakePresentation();
            var backupAddIn = new Connect();
            var backupMessages = new List<string>();
            backupAddIn.ShowMessage = backupMessages.Add;
            backupAddIn.SaveLink = saved => { };
            backupAddIn.Attach(backupApp);
            backupAddIn.OnRibbonLoad(new FakeRibbon());
            var backupQuestion = backupPresentation.Slides.Add(1, 12);
            backupQuestion.Shapes.AddTitle("好きな季節は？");
            backupQuestion.Shapes.AddBody("春\r夏\r秋\r冬");
            backupQuestion.Tags.Add("KEYPOLL_ID", question.Tags.Item("KEYPOLL_ID")); // 同じファイルなので、質問の識別子も同じ
            backupEdit.View.Current = backupQuestion;
            backupAddIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            backupAddIn.OnButton(new FakeControl(Ribbon.MakeQuestion));
            backupAddIn.OnButton(new FakeControl(Ribbon.AddResult));
            var backupResult = backupPresentation.Slides.Item(2);
            Assert.Empty(backupMessages);
            Assert.Equal(question.Tags.Item("KEYPOLL_ID"), backupQuestion.Tags.Item("KEYPOLL_ID"));
            string BackupDetail() => backupAddIn.GetLabel(new FakeControl(Ribbon.Detail));
            string[] Percents(FakeSlide slide) =>
                slide.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).Where(t => t.EndsWith("%", StringComparison.Ordinal)).ToArray();

            try
            {
                // --- バックアップが先に質問スライドで送りのボタンを押す：受付は始まらない ---
                LinkPipe.Settings = backup;
                var backupShow = new FakeWindow();
                backupApp.SlideShowWindows.Add(backupShow);
                backupAddIn.HandleSlideShowBegin(backupShow);
                backupShow.View.Current = backupQuestion;
                backupAddIn.HandleSlideShowNextSlide(backupShow);
                Assert.True(backupAddIn.HandleSpaceKey());
                Assert.Equal("バックアップ：メイン PC の受付開始を待っています", BackupDetail());
                Assert.False(LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID"))).Ok); // サーバーでは何も始まっていない
                // バックアップからは、タブのボタンでも始められない
                backupAddIn.OnButton(new FakeControl(Ribbon.Open));
                Assert.Contains("バックアップ（見るだけ）", Assert.Single(backupMessages));
                backupMessages.Clear();

                // --- メインが始める ---
                LinkPipe.Settings = main;
                var show = StartShow();
                GoTo(show, question);
                Assert.True(Space());
                Assert.StartsWith("受付中　0 / ", Label(Ribbon.Detail));
                PollUntil(() => Responded(Label(Ribbon.Detail)) >= 10, "回答数が増えませんでした");

                // --- バックアップに回答数が映る ---
                LinkPipe.Settings = backup;
                // 返事は別の所で待つので、決まった時間では待たない（手元に残っていた古い返事を先に読むこともある）。映るまで確かめ続ける
                var seen = Stopwatch.StartNew();
                while (!BackupDetail().StartsWith("バックアップ：メイン PC が受付中　", StringComparison.Ordinal))
                {
                    Assert.True(seen.Elapsed < TimeSpan.FromSeconds(30), "バックアップに、メイン PC の受付が映りませんでした（" + BackupDetail() + "／" + backupAddIn.GetLabel(new FakeControl(Ribbon.Status)) + "）");
                    Thread.Sleep(100);
                    backupAddIn.PollNow();
                }
                Assert.True(Responded(BackupDetail()) >= 10);

                // --- バックアップが先に「締切」「結果」まで進めても、メインの受付は閉じない。今ある分の結果を出す ---
                Assert.True(backupAddIn.HandleSpaceKey()); // 締切にあたる1回。バックアップは締め切らず、数えるだけ
                Assert.True(LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID"))).IsOpen);
                Assert.Empty(Percents(backupQuestion));
                Assert.True(backupAddIn.HandleSpaceKey());
                Assert.True(LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID"))).IsOpen);
                Assert.Equal(4, Percents(backupQuestion).Length);

                // --- メインが締め切って、結果を出す ---
                LinkPipe.Settings = main;
                Assert.True(Space());
                Assert.True(Space());
                Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
                var closed = LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID")));
                Assert.False(closed.IsOpen);
                var expected = closed.ChoiceCounts.Select(c => BarLayout.Percent(c, closed.Responded)).ToArray();
                Assert.Equal(expected, Percents(question));

                // --- バックアップは、メインが締め切った結果に描き直す ---
                LinkPipe.Settings = backup;
                var limit = Stopwatch.StartNew();
                while (!expected.SequenceEqual(Percents(backupQuestion)))
                {
                    Assert.True(limit.Elapsed < TimeSpan.FromSeconds(30), "バックアップの結果が、メインの締切後の結果になりませんでした（" + BackupDetail() + "）");
                    Thread.Sleep(100);
                    backupAddIn.PollNow();
                }
                Assert.All(Enumerable.Range(1, 4), n => Assert.Single(backupQuestion.Bars(n))); // 描き直しても増えない

                // --- 結果スライドも、同じ結果になる ---
                backupShow.View.Current = backupResult;
                backupAddIn.HandleSlideShowNextSlide(backupShow);
                Assert.Equal(expected, Percents(backupResult));
                LinkPipe.Settings = main;
                GoTo(show, result);
                Assert.Equal(expected, Percents(result));

                // --- メイン PC が止まった想定：バックアップを「メイン」に替えると、受付を始められる ---
                LinkPipe.Settings = backup;
                backupAddIn.OnDropDown(new FakeControl(Ribbon.Role), "", 0);
                Assert.False(LinkPipe.Settings.WatchOnly);
                backupEdit.View.Current = backupQuestion;
                backupShow.View.Current = backupQuestion;
                backupAddIn.HandleSlideShowNextSlide(backupShow);
                backupAddIn.OnButton(new FakeControl(Ribbon.Open));
                Assert.Empty(backupMessages);
                Assert.StartsWith("受付中　", BackupDetail());
                var again = LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID")));
                Assert.True(again.IsOpen);
                backupAddIn.OnButton(new FakeControl(Ribbon.Close));
                Assert.Empty(backupMessages);
                Assert.False(LinkPipe.Send(QuestionSpec.TallyJsonFor(question.Tags.Item("KEYPOLL_ID"))).IsOpen);

                backupApp.SlideShowWindows.Clear();
                backupAddIn.HandleSlideShowEnd();
                LinkPipe.Settings = main;
                EndShow();
                Assert.Empty(_messages);
                Assert.Empty(backupMessages);
            }
            finally
            {
                var none = Array.CreateInstance(typeof(object), 0);
                backupAddIn.OnDisconnection(0, ref none);
            }
        }

        [Fact]
        public void サーバーPCにつながらないときは_つながらないと知らせる()
        {
            // だれも待っていない番号と、引けない名前。すぐ断られても、待ちきれなくても、同じ知らせになる
            var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
            probe.Start();
            var port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            foreach (var address in new[] { "127.0.0.1:" + port.ToString(CultureInfo.InvariantCulture), "keypoll-nai-server.invalid" })
            {
                LinkPipe.Settings = new LinkSettings { UseServer = true, Address = address, Key = "mihon-kagi-2468" };
                var reply = LinkPipe.Send(QuestionSpec.StatusJson);
                Assert.False(reply.Ok);
                Assert.Contains("つながりません", reply.Error);
                Assert.False(reply.Answered);

                // タブのボタンでも、予期しない失敗としてではなく、つながらないと知らせる
                Press(Ribbon.Refresh);
                Assert.Empty(_messages);
                Assert.Contains("つながりません", Label(Ribbon.Status));
            }
        }

        [Fact]
        public void 本文の先頭に質問文がある質問は_答えの名前がずれず_受信機アプリを開き直すと前の結果は出ない()
        {
            StartReceiver();
            var question = NewSlide("好きな季節は？");
            question.Shapes.AddBody("Q：好きな季節はどれですか\r①春\r②夏\r③秋\r④冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.AddResult);
            var result = _presentation.Slides.Item(2);
            Assert.Empty(_messages);
            string[] Names() => result.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).Where(t => t.Contains("　")).ToArray();
            string[] Percents(FakeSlide slide) =>
                slide.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).Where(t => t.EndsWith("%", StringComparison.Ordinal)).ToArray();

            // 編集の画面の見本：質問文の行は答えの名前にしない（棒の置き場所と同じく、下から4行が答え）
            var expectedNames = new[] { "1　春", "2　夏", "3　秋", "4　冬" };
            Assert.Equal(expectedNames, Names());

            // --- リハーサル：受付から結果まで ---
            var show = StartShow();
            GoTo(show, question);
            Assert.True(Space());
            PollUntil(() => Responded(Label(Ribbon.Detail)) >= 5, "回答数が増えませんでした");
            Assert.True(Space());
            Assert.True(Space());
            var id = question.Tags.Item("KEYPOLL_ID");
            var closed = LinkPipe.Send(QuestionSpec.TallyJsonFor(id));
            Assert.True(closed.Ok, closed.Error);
            Assert.False(closed.IsOpen);
            var expected = closed.ChoiceCounts.Select(c => BarLayout.Percent(c, closed.Responded)).ToArray();
            Assert.Equal(expected, Percents(question));
            GoTo(show, result);
            Assert.Equal(expectedNames, Names());
            Assert.Equal(expected, Percents(result));
            EndShow();

            // スライドショーをやり直しても、受信機アプリが覚えている結果は出る
            show = StartShow();
            GoTo(show, question);
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            Assert.Equal(expected, Percents(question));
            GoTo(show, result);
            Assert.Equal(expected, Percents(result));
            EndShow();

            // --- 本番の前に、受信機アプリを開き直す（PowerPoint は開いたまま）---
            _receiver.Kill();
            _receiver.WaitForExit(10000);
            _receiver.Dispose();
            _receiver = null;
            StartReceiver();
            show = StartShow();
            GoTo(show, question);
            // リハーサルの結果は出さない。スペースキーで、受付を最初から始められる
            Assert.Equal("スペースキーで受付を始めます", Label(Ribbon.Detail));
            Assert.Empty(question.Drawn);
            GoTo(show, result);
            Assert.Equal("結果を出せませんでした", Label(Ribbon.Detail));
            Assert.Empty(Percents(result));
            GoTo(show, question);
            Assert.True(Space());
            Assert.StartsWith("受付中　", Label(Ribbon.Detail));
            Assert.True(LinkPipe.Send(QuestionSpec.TallyJsonFor(id)).IsOpen);
            Assert.True(Space());
            Assert.StartsWith("締め切りました　", Label(Ribbon.Detail));
            EndShow();
            Assert.Empty(_messages);

            // --- 編集の画面で受付中にしたスライドを消しても、次の受付開始は止まらない ---
            var gone = NewSlide("あとで消すスライド");
            gone.Shapes.AddBody("はい\rいいえ\rどちらでもない\r分からない");
            Select(gone);
            Press(Ribbon.MakeQuestion);
            Press(Ribbon.Open);
            Assert.Empty(_messages);
            Assert.StartsWith("受付中　", Label(Ribbon.Detail));
            gone.Gone = true;
            Select(question);
            Press(Ribbon.Open);
            Assert.Empty(_messages);
            Assert.StartsWith("受付中　", Label(Ribbon.Detail));
            Assert.True(LinkPipe.Send(QuestionSpec.TallyJsonFor(id)).IsOpen);
            Press(Ribbon.Close);
            Assert.Empty(_messages);
            Assert.False(LinkPipe.Send(QuestionSpec.TallyJsonFor(id)).IsOpen);

            // スライドショーの出来事も、消えたスライドでは止まらない
            show = StartShow();
            GoTo(show, question);
            Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
            EndShow();
            Assert.Empty(_messages);
        }

        [Fact]
        public void バックアップは_時間切れで締め切られた質問を_メインと同じ回数のスペースで進める()
        {
            int port;
            var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
            probe.Start();
            port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            const string key = "mihon-kagi-1357";
            StartReceiver("--lan-port " + port.ToString(CultureInfo.InvariantCulture) + " --lan-key " + key);
            var main = new LinkSettings { UseServer = true, Address = "127.0.0.1:" + port.ToString(CultureInfo.InvariantCulture), Key = key };
            var backup = main.Copy();
            backup.WatchOnly = true;
            LinkPipe.Settings = main;

            // --- メイン PC：制限時間 10 秒の質問 ---
            var question = NewSlide("いちばん暑い季節は？");
            question.Shapes.AddBody("春\r夏\r秋\r冬");
            Select(question);
            _addIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            _addIn.OnDropDown(new FakeControl(Ribbon.TimeLimit), "", Array.IndexOf(QuestionSpec.TimeLimits, 10));
            Press(Ribbon.MakeQuestion);
            Assert.Empty(_messages);
            var id = question.Tags.Item("KEYPOLL_ID");

            // --- バックアップ PC：同じファイルを開いた別の PowerPoint ---
            var backupApp = new FakeApp();
            var backupEdit = new FakeWindow();
            backupApp.Windows.Add(backupEdit);
            var backupPresentation = new FakePresentation();
            var backupAddIn = new Connect();
            var backupMessages = new List<string>();
            backupAddIn.ShowMessage = backupMessages.Add;
            backupAddIn.SaveLink = saved => { };
            backupAddIn.Attach(backupApp);
            backupAddIn.OnRibbonLoad(new FakeRibbon());
            var backupQuestion = backupPresentation.Slides.Add(1, 12);
            backupQuestion.Shapes.AddTitle("いちばん暑い季節は？");
            backupQuestion.Shapes.AddBody("春\r夏\r秋\r冬");
            backupQuestion.Tags.Add("KEYPOLL_ID", id); // 同じファイルなので、質問の識別子も同じ
            backupEdit.View.Current = backupQuestion;
            backupAddIn.OnDropDown(new FakeControl(Ribbon.Choices), "", 4 - QuestionSpec.MinChoices);
            backupAddIn.OnDropDown(new FakeControl(Ribbon.TimeLimit), "", Array.IndexOf(QuestionSpec.TimeLimits, 10));
            backupAddIn.OnButton(new FakeControl(Ribbon.MakeQuestion));
            Assert.Empty(backupMessages);
            Assert.Equal("10", backupQuestion.Tags.Item("KEYPOLL_TIME"));
            string BackupDetail() => backupAddIn.GetLabel(new FakeControl(Ribbon.Detail));
            string[] Percents(FakeSlide slide) =>
                slide.Drawn.Where(s => s.Kind == "text").Select(s => s.TextFrame.TextRange.Text).Where(t => t.EndsWith("%", StringComparison.Ordinal)).ToArray();
            void BackupPollUntil(string start, string what)
            {
                var limit = Stopwatch.StartNew();
                while (!BackupDetail().StartsWith(start, StringComparison.Ordinal))
                {
                    Assert.True(limit.Elapsed < TimeSpan.FromSeconds(30), what + "（今の表示：" + BackupDetail() + "）");
                    Thread.Sleep(100);
                    backupAddIn.PollNow();
                }
            }

            try
            {
                // --- 1回目のスペース：メインは受付開始、バックアップは見はじめる ---
                LinkPipe.Settings = backup;
                var backupShow = new FakeWindow();
                backupApp.SlideShowWindows.Add(backupShow);
                backupAddIn.HandleSlideShowBegin(backupShow);
                backupShow.View.Current = backupQuestion;
                backupAddIn.HandleSlideShowNextSlide(backupShow);
                Assert.True(backupAddIn.HandleSpaceKey());
                Assert.Equal("バックアップ：メイン PC の受付開始を待っています", BackupDetail());

                LinkPipe.Settings = main;
                var show = StartShow();
                GoTo(show, question);
                Assert.True(Space());
                Assert.StartsWith("受付中　残り ", Label(Ribbon.Detail));

                // --- バックアップに、受付中の残り時間が映り、時間が来ると締切になる ---
                LinkPipe.Settings = backup;
                BackupPollUntil("バックアップ：メイン PC が受付中　残り ", "バックアップに受付中の表示が出ませんでした");
                BackupPollUntil("バックアップ：時間になったのでメイン PC の受付が締め切られました　", "バックアップが時間切れに気づきませんでした");
                var closed = LinkPipe.Send(QuestionSpec.TallyJsonFor(id));
                Assert.True(closed.Ok, closed.Error);
                Assert.False(closed.IsOpen);
                var expected = closed.ChoiceCounts.Select(c => BarLayout.Percent(c, closed.Responded)).ToArray();
                Assert.Empty(Percents(backupQuestion)); // 結果は、次のスペースまで出さない

                LinkPipe.Settings = main;
                PollUntil(() => Label(Ribbon.Detail).StartsWith("時間になったので締め切りました　", StringComparison.Ordinal), "時間切れで締め切られませんでした");

                // --- 2回目のスペース：どちらも結果を出す ---
                Assert.True(Space());
                Assert.StartsWith("結果を出しました　", Label(Ribbon.Detail));
                Assert.Equal(expected, Percents(question));
                LinkPipe.Settings = backup;
                Assert.True(backupAddIn.HandleSpaceKey());
                Assert.StartsWith("結果を出しました　", BackupDetail());
                Assert.Equal(expected, Percents(backupQuestion));
                Assert.DoesNotContain(backupQuestion.Drawn, s => s.Tags.Item("KEYPOLL_TIMER") == "1");

                // --- 3回目のスペース：どちらも PowerPoint に渡す（次のスライドへ進む）---
                Assert.False(backupAddIn.HandleSpaceKey());
                LinkPipe.Settings = main;
                Assert.False(Space());

                LinkPipe.Settings = backup;
                backupApp.SlideShowWindows.Clear();
                backupAddIn.HandleSlideShowEnd();
                LinkPipe.Settings = main;
                EndShow();
                Assert.Empty(_messages);
                Assert.Empty(backupMessages);
            }
            finally
            {
                var none = Array.CreateInstance(typeof(object), 0);
                backupAddIn.OnDisconnection(0, ref none);
            }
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

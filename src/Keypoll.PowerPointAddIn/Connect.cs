using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading.Tasks;
using System.Windows.Forms;

[assembly: InternalsVisibleTo("Keypoll.PowerPointAddIn.Tests")]

namespace Keypoll.PowerPointAddIn
{
    // ここから下の3つの窓口は、Microsoft の部品の定義と同じ番号・同じ並びで書いてある
    // （Office の部品を参照しないため、自分で書いている）。

    /// <summary>Office がアドインを読み込むときに呼ぶ窓口。</summary>
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection([In] int removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    /// <summary>Office がリボンの定義をもらうときに呼ぶ窓口。</summary>
    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    /// <summary>PowerPoint の出来事（EApplication）のうち、使う物だけ。</summary>
    [ComImport, Guid("914934C2-5A91-11CF-8700-00AA0060263B"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IPowerPointEvents
    {
        [DispId(2011)]
        void SlideShowBegin([In, MarshalAs(UnmanagedType.IDispatch)] object window);

        [DispId(2013)]
        void SlideShowNextSlide([In, MarshalAs(UnmanagedType.IDispatch)] object window);

        [DispId(2014)]
        void SlideShowEnd([In, MarshalAs(UnmanagedType.IDispatch)] object presentation);

        [DispId(2016)]
        void SlideSelectionChanged([In, MarshalAs(UnmanagedType.IDispatch)] object slideRange);
    }

    /// <summary>PowerPoint の出来事を受けて、アドインの本体に渡す。</summary>
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class PowerPointEventSink : IPowerPointEvents
    {
        private readonly Connect _owner;

        internal PowerPointEventSink(Connect owner)
        {
            _owner = owner;
        }

        public void SlideShowBegin(object window) => _owner.HandleSlideShowBegin(window);
        public void SlideShowNextSlide(object window) => _owner.HandleSlideShowNextSlide(window);
        public void SlideShowEnd(object presentation) => _owner.HandleSlideShowEnd();
        public void SlideSelectionChanged(object slideRange) => _owner.HandleSlideSelectionChanged(slideRange);
    }

    /// <summary>利用者に伝えれば済む問題（選んでいない、質問ではない、など）。記録ファイルには残さない。</summary>
    internal sealed class UserProblem : Exception
    {
        public UserProblem(string message) : base(message)
        {
        }
    }

    /// <summary>予期しない失敗の記録。受信機アプリの記録と同じフォルダに置く。</summary>
    internal static class AddInLog
    {
        public static string FilePath =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "keypoll", "addin-error.txt");

        public static void Write(Exception ex)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                File.AppendAllText(FilePath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + Environment.NewLine + ex + Environment.NewLine + Environment.NewLine);
            }
            catch (IOException)
            {
                // 記録できなくても、画面への知らせは呼び出し側で出す
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }

    /// <summary>
    /// PowerPoint に読み込まれるアドインの本体。
    /// PowerPoint の操作は dynamic で行い、Office の部品は参照しない。
    /// 集計は受信機アプリが持ち、ここは合図を送って結果を映すだけにする。
    /// </summary>
    [ComVisible(true), Guid(AddInIdentity.ClassId), ProgId(AddInIdentity.ProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
    {
        private const int PollMs = 400;

        // PowerPoint の定数（Microsoft の部品の定義で確かめた値）
        private const int MsoTrue = -1, MsoFalse = 0;
        private const int MsoShapeRectangle = 1, MsoTextOrientationHorizontal = 1;
        private const int MsoAnchorMiddle = 3, MsoAnchorBottom = 4;
        private const int PpLayoutTitleOnly = 11, PpAlignCenter = 2, PpAutoSizeNone = 0;

        private static readonly Guid EventsId = new Guid("914934C2-5A91-11CF-8700-00AA0060263B");

        private object _app;
        private object _ribbon;
        private IConnectionPoint _eventPoint;
        private int _eventCookie;
        private PowerPointEventSink _sink;
        private Timer _timer;

        private string _status = "受信機アプリ：まだ確かめていません";
        private string _detail = "受付していません";
        private string _slideInfo = "スライドを1枚選ぶと、ここに設定が出ます";
        private SpecKind _kind = SpecKind.SingleChoice;
        private int _choices = QuestionSpec.DefaultChoices;

        /// <summary>今、受付中にしている質問。無ければ null。</summary>
        private string _activeId;
        /// <summary>受付の開け閉めのたびに進める番号。開け閉めの前に頼んだ集計が後から届いても、使わないようにする。</summary>
        private int _generation;
        private Task<LinkReply> _poll;
        private int _pollGeneration;
        private bool _inTick;

        /// <summary>締め切った質問の集計。結果スライドを後からもう一度出すときに使う。</summary>
        private readonly Dictionary<string, LinkReply> _closedTallies = new Dictionary<string, LinkReply>();

        /// <summary>ボタンを押した人への知らせの出し方。テストでは差し替える。</summary>
        internal Action<string> ShowMessage = message => MessageBox.Show(message, "keypoll", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        private bool _showRunning;
        private CountBox _box;
        private string _boxText;

        // ---- Office からの呼び出し ----

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            Attach(application);
            Guard(() =>
            {
                _sink = new PowerPointEventSink(this);
                var container = (IConnectionPointContainer)_app;
                var id = EventsId;
                container.FindConnectionPoint(ref id, out _eventPoint);
                _eventPoint.Advise(_sink, out _eventCookie);
            }, false);
        }

        /// <summary>PowerPoint 本体を覚える。出来事の受け取りは別に始める（テストでは、出来事を直接呼ぶ）。</summary>
        internal void Attach(object application)
        {
            _app = application;
            _timer = new Timer { Interval = PollMs };
            _timer.Tick += (s, e) => PollNow();
        }

        /// <summary>届いている集計を映し、受付中なら次の集計を頼む。0.4 秒ごとに呼ばれる。</summary>
        internal void PollNow() => Guard(Tick, false);

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            Guard(Shutdown, false);
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        public string GetCustomUI(string ribbonId) => Ribbon.Xml;

        private void Shutdown()
        {
            if (_timer != null)
            {
                _timer.Stop();
                _timer.Dispose();
                _timer = null;
            }
            if (_eventPoint != null)
            {
                _eventPoint.Unadvise(_eventCookie);
                _eventPoint = null;
            }
            if (_activeId != null) CloseVoting(_activeId);
            DisposeBox();
            _ribbon = null;
            _app = null;
        }

        // ---- リボン ----

        public void OnRibbonLoad(object ribbon)
        {
            _ribbon = ribbon;
            Guard(() =>
            {
                BeginPoll();
                if (_timer != null) _timer.Start();
            }, false);
        }

        public string GetLabel(object control)
        {
            switch (ControlId(control))
            {
                case Ribbon.Status: return _status;
                case Ribbon.Detail: return _detail;
                case Ribbon.SlideInfo: return _slideInfo;
                default: return "";
            }
        }

        public bool GetEnabled(object control) =>
            ControlId(control) != Ribbon.Choices || QuestionSpec.KindHasChoices(_kind);

        public int GetItemCount(object control) =>
            ControlId(control) == Ribbon.Kind ? QuestionSpec.KindLabels.Length : QuestionSpec.MaxChoices - QuestionSpec.MinChoices + 1;

        public string GetItemLabel(object control, int index) =>
            ControlId(control) == Ribbon.Kind
                ? QuestionSpec.KindLabels[index]
                : (index + QuestionSpec.MinChoices).ToString(CultureInfo.InvariantCulture);

        public int GetSelectedItemIndex(object control) =>
            ControlId(control) == Ribbon.Kind ? (int)_kind : _choices - QuestionSpec.MinChoices;

        public void OnDropDown(object control, string selectedId, int selectedIndex)
        {
            if (ControlId(control) == Ribbon.Kind)
            {
                _kind = (SpecKind)selectedIndex;
                Invalidate(Ribbon.Choices);
            }
            else
            {
                _choices = selectedIndex + QuestionSpec.MinChoices;
            }
        }

        public void OnButton(object control)
        {
            var id = ControlId(control);
            Guard(() =>
            {
                switch (id)
                {
                    case Ribbon.Refresh: ApplyReply(LinkPipe.Send(QuestionSpec.StatusJson), _generation); break;
                    case Ribbon.MakeQuestion: MakeQuestion(); break;
                    case Ribbon.ClearQuestion: ClearQuestion(); break;
                    case Ribbon.AddResult: AddResultSlide(); break;
                    case Ribbon.Open: OpenFromButton(); break;
                    case Ribbon.Close: CloseFromButton(); break;
                }
            }, true);
        }

        private static string ControlId(object control)
        {
            dynamic c = control;
            return (string)c.Id;
        }

        private void Invalidate(string controlId)
        {
            if (_ribbon == null) return;
            dynamic ribbon = _ribbon;
            ribbon.InvalidateControl(controlId);
        }

        private void SetStatus(string text)
        {
            if (_status == text) return;
            _status = text;
            Invalidate(Ribbon.Status);
        }

        private void SetDetail(string text)
        {
            if (_detail == text) return;
            _detail = text;
            Invalidate(Ribbon.Detail);
        }

        // ---- 準備のボタン ----

        private void MakeQuestion()
        {
            var slide = EditSlide();
            if (Tag(slide, QuestionSpec.TagResultOf).Length > 0)
                throw new UserProblem("このスライドは結果スライドです。質問にはできません。");
            var id = Tag(slide, QuestionSpec.TagId);
            if (id.Length == 0) id = Guid.NewGuid().ToString("N");
            var spec = QuestionSpec.Create(id, _kind, _choices);
            SetTag(slide, QuestionSpec.TagId, spec.Id);
            SetTag(slide, QuestionSpec.TagKind, spec.KindWord);
            SetTag(slide, QuestionSpec.TagChoices, spec.Choices.ToString(CultureInfo.InvariantCulture));
            SetTag(slide, QuestionSpec.TagMax, spec.Max.ToString(CultureInfo.InvariantCulture));
            ShowSlideInfo(slide);
        }

        private void ClearQuestion()
        {
            var slide = EditSlide();
            var id = Tag(slide, QuestionSpec.TagId);
            if (id.Length == 0) throw new UserProblem("このスライドは質問ではありません。");
            if (_activeId == id) CloseVoting(id);
            dynamic s = slide;
            dynamic tags = s.Tags;
            tags.Delete(QuestionSpec.TagId);
            tags.Delete(QuestionSpec.TagKind);
            tags.Delete(QuestionSpec.TagChoices);
            tags.Delete(QuestionSpec.TagMax);
            ShowSlideInfo(slide);
        }

        private void AddResultSlide()
        {
            var slide = EditSlide();
            var spec = ReadSpec(slide, out var problem);
            if (problem != null) throw new UserProblem(problem);
            if (spec == null) throw new UserProblem("先に「このスライドを質問にする」を押してください。結果スライドは、質問スライドのすぐ後ろに追加します。");

            dynamic question = slide;
            dynamic presentation = question.Parent;
            var title = "";
            if ((int)question.Shapes.HasTitle != MsoFalse) title = (string)question.Shapes.Title.TextFrame.TextRange.Text ?? "";
            var index = (int)question.SlideIndex + 1;
            dynamic result = presentation.Slides.Add(index, PpLayoutTitleOnly);
            if ((int)result.Shapes.HasTitle != MsoFalse)
                result.Shapes.Title.TextFrame.TextRange.Text = title.Trim().Length > 0 ? title : "結果";
            SetTag((object)result, QuestionSpec.TagResultOf, spec.Id);

            var width = (float)presentation.PageSetup.SlideWidth;
            var height = (float)presentation.PageSetup.SlideHeight;
            AddText((object)result, BarLayout.MessageArea(width, height), "スライドショーでこのスライドに来ると、ここに結果が出ます。",
                BarLayout.FooterFontSize(height), MsoAnchorMiddle);
            SetDetail("スライド " + index.ToString(CultureInfo.InvariantCulture) + " に結果スライドを追加しました");
        }

        // ---- 本番のボタン ----

        private void OpenFromButton()
        {
            var slide = ShowSlide() ?? EditSlide();
            var spec = ReadSpec(slide, out var problem);
            if (problem != null) throw new UserProblem(problem);
            if (spec == null) throw new UserProblem("このスライドは質問ではありません。先に「このスライドを質問にする」を押してください。");
            var failure = StartVoting(spec);
            if (failure != null) throw new UserProblem(failure);
        }

        private void CloseFromButton()
        {
            var failure = CloseVoting(_activeId);
            if (failure != null) throw new UserProblem(failure);
        }

        /// <summary>受付を始める。うまくいかなければ理由を返す。</summary>
        private string StartVoting(QuestionSpec spec)
        {
            _generation++;
            var reply = LinkPipe.Send(spec.ToStartJson());
            if (!reply.Ok)
            {
                _activeId = null;
                var failure = reply.Error.Length > 0 ? reply.Error : "受付を始められませんでした。";
                SetDetail("受付を始められませんでした");
                ShowBox("受付できていません", true);
                StopTimerIfIdle();
                return failure;
            }
            _activeId = spec.Id;
            _closedTallies.Remove(spec.Id);
            SetDetail("受付中　" + Progress(reply));
            ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture), false);
            if (_timer != null) _timer.Start();
            return null;
        }

        /// <summary>
        /// 受付を締め切る。うまくいかなければ理由を返す。
        /// expectedId は、こちらが受付中だと思っている質問（分からなければ null）。
        /// </summary>
        private string CloseVoting(string expectedId)
        {
            _generation++;
            _activeId = null;
            var reply = LinkPipe.Send(QuestionSpec.CloseJson);
            StopTimerIfIdle();
            if (!reply.Ok)
            {
                var failure = reply.Error.Length > 0 ? reply.Error : "締め切れませんでした。";
                SetDetail("締め切れませんでした");
                return failure;
            }
            if (reply.HasTally) _closedTallies[reply.QuestionId] = reply;
            if (expectedId != null && (!reply.HasTally || reply.QuestionId != expectedId))
            {
                SetDetail("締め切りましたが、別の質問の受付でした");
                return "締め切りましたが、受信機アプリが受け付けていたのは別の質問でした。受信機アプリを開き直していないか確かめてください。";
            }
            SetDetail("締め切りました　" + Progress(reply));
            return null;
        }

        private static string Progress(LinkReply reply) =>
            reply.Responded.ToString(CultureInfo.InvariantCulture) + " / " + reply.Eligible.ToString(CultureInfo.InvariantCulture) + " 台";

        // ---- 0.4 秒ごとの集計 ----

        private void Tick()
        {
            if (_inTick) return;
            _inTick = true;
            try
            {
                if (_poll != null)
                {
                    if (!_poll.IsCompleted) return;
                    var reply = _poll.Result;
                    var generation = _pollGeneration;
                    _poll = null;
                    ApplyReply(reply, generation);
                }
                if (_activeId != null) BeginPoll();
                else StopTimerIfIdle();
            }
            finally
            {
                _inTick = false;
            }
        }

        /// <summary>集計を頼む。返事を待つ間に PowerPoint が止まらないよう、別の所で待つ。</summary>
        private void BeginPoll()
        {
            if (_poll != null) return;
            _pollGeneration = _generation;
            _poll = Task.Run(() => LinkPipe.Send(QuestionSpec.StatusJson));
        }

        private void StopTimerIfIdle()
        {
            if (_timer != null && _activeId == null && _poll == null) _timer.Stop();
        }

        /// <summary>受信機アプリの返事を、リボンと発表者画面の数字に映す。</summary>
        private void ApplyReply(LinkReply reply, int generation)
        {
            if (!reply.Ok)
            {
                SetStatus(reply.Error.Length > 0 ? reply.Error : "受信機アプリから返事がありません。");
            }
            else if (reply.DeviceConnected)
            {
                SetStatus("受信機：接続中（キーパッド " + reply.KeypadCount.ToString(CultureInfo.InvariantCulture) + " 台）");
            }
            else
            {
                SetStatus("受信機：未接続（受信機アプリで確かめてください）");
            }

            if (_activeId == null || generation != _generation) return;
            if (!reply.Ok)
            {
                // 黙って古い数字を出し続けない
                SetDetail("集計を受け取れていません");
                ShowBox("受信機アプリの返事なし", true);
                return;
            }
            if (!reply.HasTally || reply.QuestionId != _activeId || !reply.IsOpen)
            {
                SetDetail("受付が止まっています。「受付開始」を押し直してください");
                ShowBox("受付が止まっています", true);
                return;
            }
            SetDetail("受付中　" + Progress(reply));
            ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture), false);
        }

        // ---- PowerPoint の出来事 ----

        internal void HandleSlideShowBegin(object window)
        {
            Guard(() =>
            {
                _showRunning = true;
                PrepareBox(window);
            }, false);
        }

        internal void HandleSlideShowNextSlide(object window)
        {
            Guard(() =>
            {
                dynamic w = window;
                object slide;
                try
                {
                    slide = w.View.Slide;
                }
                catch (COMException)
                {
                    // 最後の「スライドショーの終わり」の画面にはスライドが無い。質問でも結果でもない場面として扱う
                    slide = null;
                }
                EnterSlide(slide);
            }, false);
        }

        internal void HandleSlideShowEnd()
        {
            Guard(() =>
            {
                _showRunning = false;
                try
                {
                    if (_activeId != null) CloseVoting(_activeId);
                }
                finally
                {
                    DisposeBox();
                }
            }, false);
        }

        internal void HandleSlideSelectionChanged(object slideRange)
        {
            Guard(() =>
            {
                dynamic range = slideRange;
                if ((int)range.Count == 1) ShowSlideInfo((object)range.Item(1));
                else SetSlideInfo("スライドを1枚選ぶと、ここに設定が出ます");
            }, false);
        }

        /// <summary>スライドショーで場面が替わった。前の質問を締め切り、新しい場面に合わせて動く。</summary>
        private void EnterSlide(object slide)
        {
            if (_activeId != null) CloseVoting(_activeId);
            HideBox();
            if (slide == null) return;

            var spec = ReadSpec(slide, out var problem);
            if (problem != null)
            {
                SetDetail("質問の設定が読めないため、受付を始めていません");
                ShowBox("受付できていません", true);
                return;
            }
            if (spec != null)
            {
                StartVoting(spec); // うまくいかないときの知らせは StartVoting の中で出している
                return;
            }
            var resultOf = Tag(slide, QuestionSpec.TagResultOf);
            if (resultOf.Length > 0) DrawResult(slide, resultOf);
        }

        // ---- 結果スライド ----

        private void DrawResult(object slide, string questionId)
        {
            dynamic s = slide;
            dynamic presentation = s.Parent;
            var width = (float)presentation.PageSetup.SlideWidth;
            var height = (float)presentation.PageSetup.SlideHeight;

            string problem = null;
            if (!_closedTallies.TryGetValue(questionId, out var tally))
            {
                var reply = LinkPipe.Send(QuestionSpec.TallyJson);
                if (!reply.Ok) problem = "集計を受け取れませんでした。" + reply.Error;
                else if (!reply.HasTally || reply.QuestionId != questionId) problem = "この質問は、まだ受け付けていません。";
                else tally = reply;
            }
            var spec = problem == null ? FindQuestion((object)presentation, questionId, out problem) : null;
            if (problem == null && spec == null) problem = "元の質問スライドが見つかりません。";

            ClearDrawn(slide);
            if (problem != null)
            {
                // 黙って 0 票のグラフを出さない
                AddText(slide, BarLayout.MessageArea(width, height), problem, BarLayout.FooterFontSize(height), MsoAnchorMiddle);
                SetDetail("結果を出せませんでした");
                return;
            }

            var answered = "回答 " + Progress(tally);
            if (spec.Kind == SpecKind.Attendance)
            {
                AddText(slide, BarLayout.MessageArea(width, height), "出席 " + Progress(tally), BarLayout.MessageFontSize(height), MsoAnchorMiddle);
            }
            else if (spec.Kind == SpecKind.Number)
            {
                var text = tally.Average.HasValue && tally.Min.HasValue && tally.Max.HasValue
                    ? "平均 " + BarLayout.Number(tally.Average.Value) + "\r最小 " + BarLayout.Number(tally.Min.Value) + "　最大 " + BarLayout.Number(tally.Max.Value)
                    : "回答がありませんでした";
                AddText(slide, BarLayout.MessageArea(width, height), text, BarLayout.MessageFontSize(height), MsoAnchorMiddle);
                AddText(slide, BarLayout.FooterArea(width, height), answered, BarLayout.FooterFontSize(height), MsoAnchorMiddle);
            }
            else
            {
                var fontSize = BarLayout.LabelFontSize(width, height, tally.ChoiceCounts.Length);
                foreach (var item in BarLayout.Build(width, height, tally.ChoiceCounts, tally.Responded))
                {
                    dynamic bar = s.Shapes.AddShape(MsoShapeRectangle, item.Bar.Left, item.Bar.Top, item.Bar.Width, item.Bar.Height);
                    bar.Line.Visible = MsoFalse;
                    bar.Tags.Add(QuestionSpec.TagDrawn, "1");
                    AddText(slide, item.ValueBox, item.ValueText, fontSize, MsoAnchorBottom);
                    AddText(slide, item.NameBox, item.NameText, fontSize, MsoAnchorMiddle);
                }
                AddText(slide, BarLayout.FooterArea(width, height), answered, BarLayout.FooterFontSize(height), MsoAnchorMiddle);
            }
            SetDetail("結果を出しました　" + Progress(tally));
        }

        /// <summary>プレゼンテーションの中から、その識別子の質問スライドの設定を探す。</summary>
        private static QuestionSpec FindQuestion(object presentation, string questionId, out string problem)
        {
            problem = null;
            dynamic p = presentation;
            dynamic slides = p.Slides;
            var count = (int)slides.Count;
            for (var i = 1; i <= count; i++)
            {
                object slide = slides.Item(i);
                if (Tag(slide, QuestionSpec.TagId) == questionId) return ReadSpec(slide, out problem);
            }
            return null;
        }

        /// <summary>前にアドインが描いた図形だけを消す。利用者が置いた図形には触らない。</summary>
        private static void ClearDrawn(object slide)
        {
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                if ((string)shape.Tags.Item(QuestionSpec.TagDrawn) == "1") shape.Delete();
            }
        }

        private static void AddText(object slide, Box area, string text, float fontSize, int anchor)
        {
            dynamic s = slide;
            dynamic box = s.Shapes.AddTextbox(MsoTextOrientationHorizontal, area.Left, area.Top, area.Width, area.Height);
            dynamic frame = box.TextFrame;
            frame.WordWrap = MsoTrue;
            frame.AutoSize = PpAutoSizeNone;
            frame.MarginLeft = 0f;
            frame.MarginRight = 0f;
            frame.VerticalAnchor = anchor;
            dynamic range = frame.TextRange;
            range.Text = text;
            range.Font.Size = fontSize;
            range.ParagraphFormat.Alignment = PpAlignCenter;
            box.Height = area.Height;
            box.Tags.Add(QuestionSpec.TagDrawn, "1");
        }

        // ---- スライドとタグ ----

        /// <summary>編集画面で選んでいるスライド。</summary>
        private object EditSlide()
        {
            dynamic app = _app;
            if ((int)app.Windows.Count == 0) throw new UserProblem("先にプレゼンテーションを開いてください。");
            try
            {
                return app.ActiveWindow.View.Slide;
            }
            catch (COMException)
            {
                throw new UserProblem("スライドを1枚だけ選んでから押してください。");
            }
        }

        /// <summary>スライドショー中なら、今映しているスライド。スライドショー中でなければ null。</summary>
        private object ShowSlide()
        {
            dynamic app = _app;
            if ((int)app.SlideShowWindows.Count == 0) return null;
            try
            {
                return app.SlideShowWindows.Item(1).View.Slide;
            }
            catch (COMException)
            {
                throw new UserProblem("スライドショーが最後の画面まで進んでいます。質問スライドに戻ってから押してください。");
            }
        }

        private static string Tag(object owner, string name)
        {
            dynamic o = owner;
            return (string)o.Tags.Item(name) ?? "";
        }

        private static void SetTag(object owner, string name, string value)
        {
            dynamic o = owner;
            o.Tags.Add(name, value);
        }

        private static QuestionSpec ReadSpec(object slide, out string problem) =>
            QuestionSpec.FromTags(Tag(slide, QuestionSpec.TagId), Tag(slide, QuestionSpec.TagKind),
                Tag(slide, QuestionSpec.TagChoices), Tag(slide, QuestionSpec.TagMax), out problem);

        /// <summary>選んだスライドの設定を、リボンの表示と選択欄に映す。</summary>
        private void ShowSlideInfo(object slide)
        {
            var spec = ReadSpec(slide, out var problem);
            if (problem != null)
            {
                SetSlideInfo("このスライド：質問（設定が読めません）");
            }
            else if (spec != null)
            {
                SetSlideInfo("このスライド：質問（" + spec.Describe() + "）");
                _kind = spec.Kind;
                if (spec.HasChoices) _choices = spec.Choices;
                Invalidate(Ribbon.Kind);
                Invalidate(Ribbon.Choices);
            }
            else if (Tag(slide, QuestionSpec.TagResultOf).Length > 0)
            {
                SetSlideInfo("このスライド：結果スライド");
            }
            else
            {
                SetSlideInfo("このスライド：質問ではありません");
            }
        }

        private void SetSlideInfo(string text)
        {
            if (_slideInfo == text) return;
            _slideInfo = text;
            Invalidate(Ribbon.SlideInfo);
        }

        // ---- 発表者の手元の画面の回答数 ----

        /// <summary>
        /// スライドショーを映していない方の画面に、回答数の表示を用意する。
        /// 画面が1枚のときは、客席に見えてしまうので出さない。
        /// </summary>
        private void PrepareBox(object window)
        {
            DisposeBox();
            if (Screen.AllScreens.Length < 2) return;
            dynamic w = window;
            var showScreen = Screen.FromHandle(new IntPtr((int)w.HWND));
            foreach (var screen in Screen.AllScreens)
            {
                if (screen.DeviceName == showScreen.DeviceName) continue;
                _box = new CountBox();
                _box.PlaceOn(screen);
                return;
            }
        }

        private void ShowBox(string text, bool problem)
        {
            if (_box == null) return;
            var key = (problem ? "!" : "") + text;
            if (_boxText != key)
            {
                _box.SetText(text, problem);
                _boxText = key;
            }
            if (!_box.Visible) _box.Show();
        }

        private void HideBox()
        {
            if (_box != null && _box.Visible) _box.Hide();
        }

        private void DisposeBox()
        {
            if (_box == null) return;
            _box.Dispose();
            _box = null;
            _boxText = null;
        }

        // ---- 失敗の扱い ----

        /// <summary>
        /// Office から呼ばれる入口で使う。ここで受け止めないと、PowerPoint には何も出ずに失敗が消えてしまう。
        /// 予期しない失敗は記録ファイルに残し、リボン（ボタンを押したときは知らせの窓も）に出す。
        /// </summary>
        private void Guard(Action action, bool fromButton)
        {
            try
            {
                action();
            }
            catch (UserProblem ex)
            {
                Tell(ex.Message, ex.Message, fromButton);
            }
            catch (Exception ex)
            {
                AddInLog.Write(ex);
                Tell("keypoll のアドインで問題が起きました。記録：" + AddInLog.FilePath + "（" + ex.Message + "）",
                    "問題が起きました。記録：" + AddInLog.FilePath, fromButton);
            }
        }

        private void Tell(string message, string shortMessage, bool fromButton)
        {
            if (fromButton)
            {
                ShowMessage(message);
                return;
            }
            // スライドショー中や裏の処理では、進行を止める窓は出さない。リボンと発表者画面に出す
            _detail = shortMessage;
            try
            {
                Invalidate(Ribbon.Detail);
            }
            catch (COMException ex)
            {
                AddInLog.Write(ex);
            }
            if (_showRunning) ShowBox("アドインで問題発生", true);
        }
    }
}

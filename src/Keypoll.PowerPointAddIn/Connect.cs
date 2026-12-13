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

        [DispId(2019)]
        void SlideShowNextClick([In, MarshalAs(UnmanagedType.IDispatch)] object window, [In, MarshalAs(UnmanagedType.IDispatch)] object effect);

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
        public void SlideShowNextClick(object window, object effect) => _owner.HandleSlideShowNextClick(window, effect);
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
        private const int PpBulletNumbered = 2; // PpBulletType.ppBulletNumbered
        private const int MsoShapeRectangle = 1, MsoShapeRoundedRectangle = 5, MsoShapeOval = 9, MsoShapePentagon = 51;
        private const int MsoTextOrientationHorizontal = 1;
        private const int MsoAnchorMiddle = 3;
        private const int MsoGradientHorizontal = 1, MsoGradientVertical = 2, MsoPatternWideUpwardDiagonal = 26;
        private const int MsoSegmentLine = 0, MsoEditingAuto = 0;
        private const int MsoAnimEffectAppear = 1, MsoAnimateLevelNone = 0, MsoAnimTriggerOnPageClick = 1;
        private const int PpLayoutTitleOnly = 11, PpAlignLeft = 1, PpAlignCenter = 2, PpAlignRight = 3, PpAutoSizeNone = 0;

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
        /// <summary>選択欄で選んでいる棒のデザイン。新しい結果スライドに使う。</summary>
        private int _style = BarStyle.Default;
        /// <summary>選択欄で選んでいる正解（0 は「なし」）と、制限時間（秒。0 は「なし」）。</summary>
        private int _correct;
        private int _timeLimit;

        /// <summary>今、受付中にしている質問のスライドと設定。残り時間を出すのに使う。</summary>
        private object _activeSlide;
        private QuestionSpec _activeSpec;
        /// <summary>「受信機アプリを起動」を押してから、返事が来るまで状態を確かめ続ける期限。</summary>
        private DateTime _launchUntil = DateTime.MinValue;
        /// <summary>受信機アプリの場所の読み方と、起動のしかた。テストでは差し替える。</summary>
        internal Func<string> ReadReceiverPath = ReceiverLauncher.ReadPath;
        internal Action<string> StartReceiver = ReceiverLauncher.Start;

        /// <summary>今、受付中にしている質問。無ければ null。</summary>
        private string _activeId;
        /// <summary>受付の開け閉めのたびに進める番号。開け閉めの前に頼んだ集計が後から届いても、使わないようにする。</summary>
        private int _generation;
        private Task<LinkReply> _poll;
        private int _pollGeneration;
        /// <summary>0.4 秒ごとの集計の頼みごとが失敗した理由。同じ理由を記録ファイルに書き続けないために覚える。</summary>
        private string _pollProblem;
        /// <summary>
        /// 「受付開始」の返事を待ちきれなかった質問。受信機アプリでは、あとから受付が始まっているかもしれない。
        /// スライドを離れるとき、スライドショーを終えるときに、名指しで締め切る。
        /// </summary>
        private string _maybeStartedId;
        private bool _inTick;

        /// <summary>締め切った質問の集計。結果スライドを後からもう一度出すときに使う。</summary>
        private readonly Dictionary<string, LinkReply> _closedTallies = new Dictionary<string, LinkReply>();

        /// <summary>ボタンを押した人への知らせの出し方。テストでは差し替える。</summary>
        internal Action<string> ShowMessage = message => MessageBox.Show(message, "keypoll", MessageBoxButtons.OK, MessageBoxIcon.Warning);

        /// <summary>つなぐ先と役目の保存のしかた。テストでは差し替える。</summary>
        internal Action<LinkSettings> SaveLink = AddInSettingsFile.Save;

        /// <summary>
        /// バックアップ（見るだけ）で、メイン PC がまだ締め切っていない結果を出しているときの、その質問。
        /// メイン PC が締め切るまで集計を取り続けて、出した結果を描き直す。
        /// </summary>
        private string _followId;
        private Action _followRedraw;

        private bool _showRunning;
        private object _showWindow;
        private KeyHook _keyHook;
        /// <summary>このスライドショーで、もう結果を出した質問。出したあとのスペースは PowerPoint に渡す。</summary>
        private readonly HashSet<string> _shown = new HashSet<string>();
        /// <summary>バックアップ（見るだけ）で、締切にあたるスペースをもう受け取った質問。メイン PC と押す回数をそろえるための物。</summary>
        private string _watchClosePressed;
        /// <summary>バックアップ（見るだけ）で見ている、制限時間つきの受付の、時間が来る時刻。受付中の返事を見るたびに決め直す。</summary>
        private DateTime? _watchDue;
        private CountBox _box;
        private string _boxText;

        // ---- Office からの呼び出し ----

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            LinkPipe.Settings = AddInSettingsFile.Load();
            Attach(application);
            Guard(() =>
            {
                _sink = new PowerPointEventSink(this);
                var container = (IConnectionPointContainer)_app;
                var id = EventsId;
                container.FindConnectionPoint(ref id, out _eventPoint);
                _eventPoint.Advise(_sink, out _eventCookie);
            }, false);
            Guard(() => _keyHook = new KeyHook(HandleSpaceKey, AddInLog.Write), false);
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
            if (_keyHook != null)
            {
                _keyHook.Dispose();
                _keyHook = null;
            }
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
                case Ribbon.CheckInfo: return _checkInfo;
                case Ribbon.SlideInfo: return _slideInfo;
                default: return "";
            }
        }

        public bool GetEnabled(object control)
        {
            switch (ControlId(control))
            {
                case Ribbon.Choices: return QuestionSpec.KindHasChoices(_kind);
                case Ribbon.Correct: return _kind == SpecKind.SingleChoice;
                case Ribbon.Launch: return !LinkPipe.Settings.UseServer;
                case Ribbon.ServerAddress:
                case Ribbon.ServerKey:
                case Ribbon.Role: return LinkPipe.Settings.UseServer;
                default: return true;
            }
        }

        public string GetText(object control)
        {
            switch (ControlId(control))
            {
                case Ribbon.ServerAddress: return LinkPipe.Settings.Address;
                case Ribbon.ServerKey: return LinkPipe.Settings.Key;
                default: return "";
            }
        }

        public void OnEditChange(object control, string text)
        {
            var id = ControlId(control);
            Guard(() =>
            {
                var next = LinkPipe.Settings.Copy();
                var value = (text ?? "").Trim();
                if (id == Ribbon.ServerAddress) next.Address = value;
                else if (id == Ribbon.ServerKey) next.Key = value;
                else return;
                ChangeLink(next);
            }, true);
        }

        /// <summary>つなぐ先か役目を替える。保存して、新しい相手の状態を確かめ直す。</summary>
        private void ChangeLink(LinkSettings next)
        {
            StopFollowing();
            ForgetOpenTallies();
            LinkPipe.Settings = next;
            Invalidate(Ribbon.ServerAddress);
            Invalidate(Ribbon.ServerKey);
            Invalidate(Ribbon.Role);
            Invalidate(Ribbon.Launch);
            _generation++;
            ApplyReply(LinkPipe.Send(QuestionSpec.StatusJson), _generation);
            SaveLink(next);
        }

        /// <summary>
        /// 見るだけの間に覚えた「まだ受付中」の集計を、手元から外す。つなぐ先や役目を替えたあとに、
        /// 途中の数字を締切済みの結果として出し続けたり、その質問のスペースキーを PowerPoint に渡したりしないため。
        /// 外した質問は、次に聞かれたときに受信機アプリに確かめ直す。
        /// </summary>
        private void ForgetOpenTallies()
        {
            var open = new List<string>();
            foreach (var pair in _closedTallies) if (pair.Value.IsOpen) open.Add(pair.Key);
            foreach (var id in open)
            {
                _closedTallies.Remove(id);
                _shown.Remove(id);
            }
        }

        /// <summary>バックアップ（見るだけ）として動いているか。</summary>
        private static bool WatchOnly
        {
            get
            {
                var settings = LinkPipe.Settings;
                return settings.UseServer && settings.WatchOnly;
            }
        }

        public int GetItemCount(object control)
        {
            switch (ControlId(control))
            {
                case Ribbon.Kind: return QuestionSpec.KindLabels.Length;
                case Ribbon.BarStyle: return BarStyle.Count;
                case Ribbon.Target: return LinkSettings.TargetLabels.Length;
                case Ribbon.Role: return LinkSettings.RoleLabels.Length;
                case Ribbon.Correct: return _choices + 1;
                case Ribbon.TimeLimit: return QuestionSpec.TimeLimits.Length;
                default: return QuestionSpec.MaxChoices - QuestionSpec.MinChoices + 1;
            }
        }

        public string GetItemLabel(object control, int index)
        {
            switch (ControlId(control))
            {
                case Ribbon.Kind: return QuestionSpec.KindLabels[index];
                case Ribbon.BarStyle: return BarStyle.Labels[index];
                case Ribbon.Target: return LinkSettings.TargetLabels[index];
                case Ribbon.Role: return LinkSettings.RoleLabels[index];
                case Ribbon.Correct: return index == 0 ? "なし" : index.ToString(CultureInfo.InvariantCulture);
                case Ribbon.TimeLimit: return QuestionSpec.TimeLimitLabel(QuestionSpec.TimeLimits[index]);
                default: return (index + QuestionSpec.MinChoices).ToString(CultureInfo.InvariantCulture);
            }
        }

        public int GetSelectedItemIndex(object control)
        {
            switch (ControlId(control))
            {
                case Ribbon.Kind: return (int)_kind;
                case Ribbon.BarStyle: return _style - 1;
                case Ribbon.Target: return LinkPipe.Settings.UseServer ? 1 : 0;
                case Ribbon.Role: return LinkPipe.Settings.WatchOnly ? 1 : 0;
                case Ribbon.Correct: return _correct;
                case Ribbon.TimeLimit: return Math.Max(0, Array.IndexOf(QuestionSpec.TimeLimits, _timeLimit));
                default: return _choices - QuestionSpec.MinChoices;
            }
        }

        public void OnDropDown(object control, string selectedId, int selectedIndex)
        {
            switch (ControlId(control))
            {
                case Ribbon.Kind:
                    _kind = (SpecKind)selectedIndex;
                    Invalidate(Ribbon.Choices);
                    Invalidate(Ribbon.Correct);
                    break;
                case Ribbon.Correct:
                    _correct = selectedIndex;
                    break;
                case Ribbon.TimeLimit:
                    _timeLimit = QuestionSpec.TimeLimits[selectedIndex];
                    break;
                case Ribbon.BarStyle:
                    _style = selectedIndex + 1;
                    Guard(ApplyStyleToSelectedSlide, true);
                    break;
                case Ribbon.Target:
                case Ribbon.Role:
                    var linkControl = ControlId(control);
                    Guard(() =>
                    {
                        var next = LinkPipe.Settings.Copy();
                        if (linkControl == Ribbon.Target) next.UseServer = selectedIndex == 1;
                        else next.WatchOnly = selectedIndex == 1;
                        ChangeLink(next);
                    }, true);
                    break;
                default:
                    _choices = selectedIndex + QuestionSpec.MinChoices;
                    // 選択肢を減らして、正解がその外になったら「なし」に戻す
                    if (_correct > _choices) _correct = 0;
                    Invalidate(Ribbon.Correct);
                    break;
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
                    case Ribbon.Launch: LaunchReceiver(); break;
                    case Ribbon.Check: StartDeviceCheck(); break;
                    case Ribbon.MakeQuestion: MakeQuestion(); break;
                    case Ribbon.ClearQuestion: ClearQuestion(); break;
                    case Ribbon.AddResult: AddResultSlide(); break;
                    case Ribbon.ImportLegacy: ImportLegacy(); break;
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
            var spec = QuestionSpec.Create(id, _kind, _choices, _correct, _timeLimit);
            WriteSpec(slide, spec);
            EnsureSteps(slide);
            if (Tag(slide, QuestionSpec.TagStyle).Length == 0)
                SetTag(slide, QuestionSpec.TagStyle, _style.ToString(CultureInfo.InvariantCulture));
            ShowSlideInfo(slide);
            // 答えの下に見本の棒を出す。色を変えたり、置き場所を確かめたりするための物
            KeepBarColors(slide);
            ClearDrawn(slide);
            if (spec.HasChoices && !DrawInPlace(slide, spec, null))
                SetDetail("答えの行が足りないため、このスライドには棒を出しません。本文に答えを1行ずつ書いてください");
        }

        /// <summary>
        /// 開いているプレゼンテーションの中の、旧ソフト（PowerCom Elite）で作った質問スライドを、keypoll の質問にする。
        /// 旧ソフトのタグは消さない。旧ソフトが置いたグラフと残り時間の図形は、消さずに隠す。
        /// もう keypoll の質問になっているスライドには触らない。
        /// </summary>
        private void ImportLegacy()
        {
            dynamic app = _app;
            if ((int)app.Windows.Count == 0) throw new UserProblem("先にプレゼンテーションを開いてください。");
            dynamic slides = app.ActiveWindow.Presentation.Slides;
            var count = (int)slides.Count;
            var done = 0;
            var already = 0;
            var notes = new List<string>();
            for (var i = 1; i <= count; i++)
            {
                object slide = slides.Item(i);
                var number = i.ToString(CultureInfo.InvariantCulture) + " 枚目：";
                var legacy = LegacyQuestion.Read(name => LegacyTag(slide, name), out var skip);
                if (skip != null) notes.Add(number + skip + "（取り込んでいません）");
                if (legacy == null) continue;
                if (Tag(slide, QuestionSpec.TagId).Length > 0)
                {
                    EnsureSteps(slide); // 前のバージョンで取り込んだスライドも、スペースキーで進む形にそろえる
                    already++;
                    continue;
                }
                legacy.FitToAnswerLines(CountNumberedLines(slide));
                var spec = QuestionSpec.FromTags(Guid.NewGuid().ToString("N"), QuestionSpec.WordOf(legacy.Kind),
                    legacy.Choices.ToString(CultureInfo.InvariantCulture), legacy.Max.ToString(CultureInfo.InvariantCulture),
                    legacy.Correct.ToString(CultureInfo.InvariantCulture), legacy.TimeLimit.ToString(CultureInfo.InvariantCulture), out var problem);
                if (spec == null)
                {
                    notes.Add(number + "設定を読み替えられませんでした（取り込んでいません）");
                    continue;
                }
                WriteSpec(slide, spec);
                EnsureSteps(slide);
                SetTag(slide, QuestionSpec.TagStyle, _style.ToString(CultureInfo.InvariantCulture));
                HideLegacyShapes(slide);
                ClearDrawn(slide);
                done++;
                if (legacy.Note != null) notes.Add(number + legacy.Note);
                if (spec.HasChoices && !DrawInPlace(slide, spec, null))
                    notes.Add(number + "答えが1つの枠に1行ずつ書かれていないため、このスライドの上には棒を出せません。「結果スライドを後ろに追加」を使ってください");
            }
            if (done == 0 && already == 0 && notes.Count == 0)
                throw new UserProblem("このファイルには、旧ソフトで作った質問スライドが見つかりませんでした。");
            var message = "旧ソフトの質問を " + done.ToString(CultureInfo.InvariantCulture) + " 枚、取り込みました。"
                + (already > 0 ? "\r\n取り込み済みの " + already.ToString(CultureInfo.InvariantCulture) + " 枚は、そのままにしました。" : "")
                + (notes.Count > 0 ? "\r\n\r\n気をつける点：\r\n" + string.Join("\r\n", notes) : "")
                + "\r\n\r\n元のファイルを残すため、「名前を付けて保存」で別の名前にして保存してください。";
            SetDetail("旧ソフトの質問を " + done.ToString(CultureInfo.InvariantCulture) + " 枚、取り込みました");
            ShowMessage(message);
        }

        /// <summary>
        /// 番号つきの箇条書き（①②③ など、PowerPoint が番号を振る形）で並んだ行の数。
        /// そういう文字の枠がいくつかあれば、いちばん行の多い枠の数。無ければ 0。
        /// </summary>
        private static int CountNumberedLines(object slide)
        {
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            var best = 0;
            var total = (int)shapes.Count;
            for (var i = 1; i <= total; i++)
            {
                dynamic shape = shapes.Item(i);
                if ((int)shape.HasTextFrame == MsoFalse) continue;
                if ((string)shape.Tags.Item(QuestionSpec.TagDrawn) == "1") continue;
                dynamic range = shape.TextFrame.TextRange;
                var lines = 0;
                var paragraphs = (int)range.Paragraphs().Count;
                for (var p = 1; p <= paragraphs; p++)
                {
                    dynamic paragraph = range.Paragraphs(p, 1);
                    if (((string)paragraph.Text ?? "").Trim().Length == 0) continue;
                    dynamic bullet = paragraph.ParagraphFormat.Bullet;
                    if ((int)bullet.Visible != MsoFalse && (int)bullet.Type == PpBulletNumbered) lines++;
                }
                if (lines > best) best = lines;
            }
            return best;
        }

        /// <summary>旧ソフトのタグ。スライドに無ければ、旧ソフトのグラフの図形（powercom_poller）のタグを見る。</summary>
        private static string LegacyTag(object slide, string name)
        {
            var value = Tag(slide, name);
            if (value.Length > 0) return value;
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                if ((string)shape.Name == LegacyQuestion.PollerShape) return (string)shape.Tags.Item(name) ?? "";
            }
            return "";
        }

        /// <summary>旧ソフトが置いたグラフと残り時間の図形を隠す（旧ソフトの無い PC では、動かない絵として残るため）。</summary>
        private static void HideLegacyShapes(object slide)
        {
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                var name = (string)shape.Name;
                if (name != LegacyQuestion.PollerShape && name != LegacyQuestion.CountdownShape) continue;
                shape.Visible = MsoFalse;
                shape.Tags.Add(LegacyQuestion.TagHidden, "1");
            }
        }

        private static void WriteSpec(object slide, QuestionSpec spec)
        {
            SetTag(slide, QuestionSpec.TagCorrect, spec.Correct.ToString(CultureInfo.InvariantCulture));
            SetTag(slide, QuestionSpec.TagTime, spec.TimeLimit.ToString(CultureInfo.InvariantCulture));
            SetTag(slide, QuestionSpec.TagId, spec.Id);
            SetTag(slide, QuestionSpec.TagKind, spec.KindWord);
            SetTag(slide, QuestionSpec.TagChoices, spec.Choices.ToString(CultureInfo.InvariantCulture));
            SetTag(slide, QuestionSpec.TagMax, spec.Max.ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// スライドショーで、スペースキーで「受付開始 → 締切 → 結果表示」と進む質問にする（旧ソフトと同じ）。
        /// 前のバージョンが入れた、クリックで進む段取りの目印（見えない図形とそのアニメーション）は片づける。
        /// 目印が残っていると、スライドを送るキーでも投票が進んでしまう。図形を消すと、付けたアニメーションも消える。
        /// </summary>
        private static void EnsureSteps(object slide)
        {
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic old = shapes.Item(i);
                if (((string)old.Tags.Item(QuestionSpec.TagStep) ?? "").Length > 0) old.Delete();
            }
            SetTag(slide, QuestionSpec.TagStep, QuestionSpec.StepByKey);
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
            if (Tag(slide, QuestionSpec.TagStep).Length > 0) tags.Delete(QuestionSpec.TagStep);
            // 段取りの目印と、アドインが描いた棒を片づける（図形を消すと、付けたアニメーションも消える）
            ClearDrawn(slide);
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                if (((string)shape.Tags.Item(QuestionSpec.TagStep) ?? "").Length > 0) shape.Delete();
            }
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

            SetTag((object)result, QuestionSpec.TagStyle, _style.ToString(CultureInfo.InvariantCulture));
            DrawSample((object)result, slide, spec);
            SetDetail("スライド " + index.ToString(CultureInfo.InvariantCulture) + " に結果スライドを追加しました");
        }

        /// <summary>
        /// 選んでいるスライドが結果スライドなら、棒のデザインを選び直した物に替えて、見本を描き直す。
        /// 結果スライドでなければ、次に追加する結果スライドに使うだけにする。
        /// </summary>
        private void ApplyStyleToSelectedSlide()
        {
            dynamic app = _app;
            if ((int)app.Windows.Count == 0) return;
            object slide;
            try
            {
                slide = app.ActiveWindow.View.Slide;
            }
            catch (COMException)
            {
                return; // スライドを1枚だけ選んでいないとき
            }
            var questionId = Tag(slide, QuestionSpec.TagResultOf);
            if (questionId.Length == 0)
            {
                // 質問スライドなら、答えの下の見本を描き直す
                var own = ReadSpec(slide, out var ownProblem);
                if (ownProblem != null || own == null || !own.HasChoices) return;
                KeepBarColors(slide);
                SetTag(slide, QuestionSpec.TagStyle, _style.ToString(CultureInfo.InvariantCulture));
                ClearDrawn(slide);
                DrawInPlace(slide, own, null);
                return;
            }

            KeepBarColors(slide);
            SetTag(slide, QuestionSpec.TagStyle, _style.ToString(CultureInfo.InvariantCulture));
            dynamic s = slide;
            var spec = FindQuestion((object)s.Parent, questionId, out var question, out var problem);
            if (problem != null) throw new UserProblem(problem);
            if (spec == null) throw new UserProblem("元の質問スライドが見つかりません。");
            DrawSample(slide, question, spec);
        }

        /// <summary>編集の画面に出しておく見本。色を変えたり、置き場所を確かめたりするための物。</summary>
        private void DrawSample(object result, object question, QuestionSpec spec)
        {
            dynamic r = result;
            dynamic presentation = r.Parent;
            var width = (float)presentation.PageSetup.SlideWidth;
            var height = (float)presentation.PageSetup.SlideHeight;
            ClearDrawn(result);
            if (!spec.HasChoices)
            {
                AddText(result, BarLayout.MessageArea(width, height), "スライドショーでこのスライドに来ると、ここに結果が出ます。",
                    BarLayout.NoteFontSize(height), MsoAnchorMiddle, PpAlignCenter);
                return;
            }
            DrawRows(result, BarLayout.Build(width, height, BarLayout.Sample(spec.Choices), 0, ReadChoiceNames(question, spec.Choices), true, spec.Correct), spec.Choices);
        }

        // ---- 本番のボタン ----

        private void OpenFromButton()
        {
            var slide = ShowSlide() ?? EditSlide();
            var spec = ReadSpec(slide, out var problem);
            if (problem != null) throw new UserProblem(problem);
            if (spec == null) throw new UserProblem("このスライドは質問ではありません。先に「このスライドを質問にする」を押してください。");
            if (WatchOnly) throw new UserProblem("この PC はバックアップ（見るだけ）です。受付を始めるときは、タブの「この PC の役目」を「メイン」に替えてください。");
            // 前の結果の棒が残っていれば消してから始める
            KeepBarColors(slide);
            ClearDrawn(slide);
            var failure = StartVoting(spec, false, slide);
            if (failure != null) throw new UserProblem(failure);
        }

        private void CloseFromButton()
        {
            if (WatchOnly) throw new UserProblem("この PC はバックアップ（見るだけ）です。締め切るときは、タブの「この PC の役目」を「メイン」に替えてください。");
            var failure = CloseVoting(_activeId);
            if (failure != null) throw new UserProblem(failure);
            // 質問スライドを映している（選んでいる）なら、その上に結果を出す
            dynamic app = _app;
            object slide;
            try
            {
                slide = ShowSlide() ?? ((int)app.Windows.Count > 0 ? (object)app.ActiveWindow.View.Slide : null);
            }
            catch (COMException)
            {
                slide = null;
            }
            catch (UserProblem)
            {
                slide = null;
            }
            if (slide == null) return;
            var spec = ReadSpec(slide, out var problem);
            if (problem == null && spec != null) ShowInPlace(slide, spec);
        }

        /// <summary>
        /// 受付を始める。うまくいかなければ理由を返す。
        /// join が true なら、同じ質問がもう受付中のときはやり直さずにそのまま使う（送りのボタンで始めるとき）。
        /// バックアップ（見るだけ）のときは、何も始めずに、メイン PC の受付を見るだけにする。
        /// </summary>
        private string StartVoting(QuestionSpec spec, bool join, object slide)
        {
            _generation++;
            StopFollowing();
            RemoveCountdown();
            _activeSlide = slide;
            _activeSpec = spec;
            _watchDue = null;
            if (WatchOnly) return StartWatching(spec);
            var reply = LinkPipe.Send(spec.ToStartJson(join, TitleOf(slide)));
            if (!reply.Ok)
            {
                _activeId = null;
                // 返事を待ちきれなかっただけなら、受信機アプリでは受付が始まっているかもしれない。離れるときに締め切れるよう覚える
                if (reply.NoAnswer) _maybeStartedId = spec.Id;
                var failure = reply.Error.Length > 0 ? reply.Error : "受付を始められませんでした。";
                SetDetail("受付を始められませんでした");
                ShowBox("受付できていません", true);
                StopTimerIfIdle();
                return failure;
            }
            if (join && reply.HasTally && !reply.IsOpen)
            {
                // 合流しようとした質問は、受信機アプリでもう締め切ってあった（ほかの PC が締め切った、時間切れ、など）。
                // 受付中として扱わず、締切済みとして覚える。次のスペースで結果が出る
                _activeId = null;
                _maybeStartedId = null;
                _closedTallies[spec.Id] = reply;
                SetDetail("締め切りました　" + Progress(reply));
                ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture) + "　締切", false);
                StopTimerIfIdle();
                return null;
            }
            _activeId = spec.Id;
            _maybeStartedId = null; // 始まった（別の質問を覚えていても、受信機アプリは新しい受付を始めるときに前の受付を閉じる）
            _closedTallies.Remove(spec.Id);
            _shown.Remove(spec.Id);
            ShowOpen(reply);
            if (_timer != null) _timer.Start();
            return null;
        }

        /// <summary>受付中の表示。制限時間つきなら、残りの秒数をリボンと発表者画面とスライドに出す。</summary>
        private void ShowOpen(LinkReply reply)
        {
            var count = reply.Responded.ToString(CultureInfo.InvariantCulture);
            if (!reply.SecondsLeft.HasValue)
            {
                SetDetail("受付中　" + Progress(reply));
                ShowBox(count, false);
                return;
            }
            var left = "残り " + reply.SecondsLeft.Value.ToString(CultureInfo.InvariantCulture) + " 秒";
            SetDetail("受付中　" + left + "　" + Progress(reply));
            ShowBox(count + "　" + left, false);
            ShowCountdown(left);
        }

        /// <summary>
        /// 受付中のスライドの右下に、残り時間を出す。文字が変わるときだけ書き換える。
        /// アドインが描いた図形の印を付けるので、結果を出すとき、次に受付を始めるときに消える。
        /// </summary>
        private void ShowCountdown(string text)
        {
            if (_activeSlide == null) return;
            dynamic shape = FindCountdown(_activeSlide);
            if (shape != null)
            {
                if ((string)shape.TextFrame.TextRange.Text != text) shape.TextFrame.TextRange.Text = text;
                return;
            }
            dynamic s = _activeSlide;
            dynamic presentation = s.Parent;
            var width = (float)presentation.PageSetup.SlideWidth;
            var height = (float)presentation.PageSetup.SlideHeight;
            dynamic box = AddText(_activeSlide, BarLayout.CountdownArea(width, height), text, BarLayout.NoteFontSize(height), MsoAnchorMiddle, PpAlignRight);
            box.TextFrame.WordWrap = MsoFalse;
            box.TextFrame.TextRange.Font.Bold = MsoTrue;
            box.Tags.Add(QuestionSpec.TagTimer, "1");
        }

        private void RemoveCountdown()
        {
            if (_activeSlide == null) return;
            try
            {
                dynamic shape = FindCountdown(_activeSlide);
                if (shape != null) shape.Delete();
            }
            catch (COMException ex)
            {
                // 覚えていたスライドが、もう無い（スライドを消した、ファイルを閉じた）。残り時間の表示もいっしょに消えている。
                // ここで止まると、次の受付開始もスライドショーの出来事も全部失敗し続けるので、記録して、スライドを手放して続ける
                AddInLog.Write(ex);
                _activeSlide = null;
            }
        }

        private static object FindCountdown(object slide)
        {
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            for (var i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                if ((string)shape.Tags.Item(QuestionSpec.TagTimer) == "1") return shape;
            }
            return null;
        }

        // ---- 受信機アプリを起動 ----

        /// <summary>タブに出す、機器チェックのまとめ。</summary>
        private string _checkInfo = "";
        /// <summary>「全台をチェック」を押してから、チェックが終わるまで状態を確かめ続ける。</summary>
        private bool _checkWatch;

        private void SetCheckInfo(string text)
        {
            if (_checkInfo == text) return;
            _checkInfo = text;
            Invalidate(Ribbon.CheckInfo);
        }

        /// <summary>受信機アプリの「全台をチェック」を、ここから始める。</summary>
        private void StartDeviceCheck()
        {
            if (WatchOnly) throw new UserProblem("この PC はバックアップ（見るだけ）です。機器チェックは、メイン PC か受信機アプリの画面から始めてください。");
            if (_activeId != null) throw new UserProblem("投票の受付中は、機器チェックを始められません。締め切ってから、もう一度押してください。");
            var reply = LinkPipe.Send(QuestionSpec.CheckJson);
            if (!reply.Ok) throw new UserProblem(reply.Error.Length > 0 ? reply.Error : "受信機アプリから返事がありません。");
            ApplyReply(reply, _generation);
            _checkWatch = true;
            // 押す前に頼んであった状態の返事は、チェックが始まる前の物。それを進み具合として読むと、ここで見続けるのをやめてしまうので捨てる
            _poll = null;
            BeginPoll();
            if (_timer != null) _timer.Start();
        }

        private void LaunchReceiver()
        {
            if (LinkPipe.Settings.UseServer)
                throw new UserProblem("つなぐ先が「サーバー PC」です。受信機アプリは、サーバー PC で起動してください。");
            var reply = LinkPipe.Send(QuestionSpec.StatusJson);
            if (reply.Ok)
            {
                ApplyReply(reply, _generation);
                throw new UserProblem("受信機アプリは、もう動いています。");
            }
            var path = ReadReceiverPath();
            if (path == null)
                throw new UserProblem("受信機アプリ（keypoll.exe）の場所が分かりません。keypoll.exe を手で開き、「設定」の「PowerPoint にアドインを入れる」をもう一度押してください。次からは、このボタンで起動できます。");
            StartReceiver(path);
            SetStatus("受信機アプリを起動しています…");
            _launchUntil = DateTime.UtcNow.AddSeconds(30);
            BeginPoll();
            if (_timer != null) _timer.Start();
        }

        private bool Launching => DateTime.UtcNow < _launchUntil;

        /// <summary>スライドの題名（質問文として、結果の書き出しに載せる）。題名が無ければ空。</summary>
        private static string TitleOf(object slide)
        {
            dynamic s = slide;
            if ((int)s.Shapes.HasTitle == MsoFalse) return "";
            var text = (string)s.Shapes.Title.TextFrame.TextRange.Text ?? "";
            return text.Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ').Trim();
        }

        /// <summary>
        /// 受付を締め切る。うまくいかなければ理由を返す。
        /// expectedId は、こちらが受付中だと思っている質問（分からなければ null）。
        /// </summary>
        private string CloseVoting(string expectedId)
        {
            _generation++;
            _activeId = null;
            RemoveCountdown();
            // 受付を終えたスライドは持ち続けない（あとで消されたスライドに触って失敗しないように）
            _activeSlide = null;
            if (WatchOnly) return StopWatching(expectedId);
            var reply = LinkPipe.Send(expectedId != null ? QuestionSpec.CloseJsonFor(expectedId) : QuestionSpec.CloseJson);
            // 始まったかもしれない質問も、この締切で閉じた（名指しなしの締切は、今の受付を閉じる）
            if (reply.Answered && (expectedId == null || expectedId == _maybeStartedId)) _maybeStartedId = null;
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

        /// <summary>
        /// 「受付開始」の返事を待ちきれなかった質問を、名指しで締め切る。受信機アプリで始まっていなければ、何も閉じない
        /// （名指しの締切は、ほかの質問の受付を閉じない）。受信機アプリの返事が無い間は覚えたままにして、次の機会にもう一度送る。
        /// </summary>
        private void CloseMaybeStarted()
        {
            if (_maybeStartedId == null || WatchOnly) return;
            var reply = LinkPipe.Send(QuestionSpec.CloseJsonFor(_maybeStartedId));
            if (!reply.Answered)
            {
                SetDetail("受付開始の返事が無かった質問を、締め切れたか確かめられていません");
                return;
            }
            _maybeStartedId = null;
        }

        // ---- バックアップ（見るだけ）----

        private string StartWatching(QuestionSpec spec)
        {
            var reply = LinkPipe.Send(QuestionSpec.StatusJson);
            if (!reply.Ok)
            {
                _activeId = null;
                SetDetail("サーバー PC につながっていません");
                ShowBox("サーバー PC の返事なし", true);
                StopTimerIfIdle();
                return reply.Error.Length > 0 ? reply.Error : "サーバー PC の受信機アプリから返事がありません。";
            }
            _activeId = spec.Id;
            _closedTallies.Remove(spec.Id);
            _shown.Remove(spec.Id);
            ApplyReply(reply, _generation);
            if (_timer != null) _timer.Start();
            return null;
        }

        /// <summary>見るのをやめて、その質問の今の集計を覚える。メイン PC がまだ受付中でも、あるだけの集計を使う。</summary>
        private string StopWatching(string questionId)
        {
            StopTimerIfIdle();
            if (questionId == null) return null;
            var reply = LinkPipe.Send(QuestionSpec.TallyJsonFor(questionId));
            if (!reply.Ok)
            {
                SetDetail("この質問の集計を受け取れませんでした");
                return reply.Error.Length > 0 ? reply.Error : "集計を受け取れませんでした。";
            }
            if (reply.HasTally) _closedTallies[reply.QuestionId] = reply;
            SetDetail((reply.IsOpen ? "メイン PC は受付中　" : "メイン PC が締め切りました　") + Progress(reply));
            return null;
        }

        /// <summary>出した結果を、メイン PC が締め切るまで描き直し続ける。</summary>
        private void Follow(string questionId, Action redraw)
        {
            _followId = questionId;
            _followRedraw = redraw;
            if (_timer != null) _timer.Start();
        }

        private void StopFollowing()
        {
            _followId = null;
            _followRedraw = null;
        }

        /// <summary>0.4 秒ごとの集計が届いたとき、描き直しが要るかを見る。</summary>
        private void FollowWith(LinkReply status)
        {
            if (_followId == null || !status.Ok) return; // つながらない間は、前の結果を出したままにする
            var reply = status;
            if (!status.HasTally || status.QuestionId != _followId)
            {
                // メイン PC は次の質問に進んでいる。この質問の最後の集計を取りに行く
                reply = LinkPipe.Send(QuestionSpec.TallyJsonFor(_followId));
                if (!reply.Ok || !reply.HasTally) return;
            }
            var before = _closedTallies.TryGetValue(_followId, out var old) ? old : null;
            var changed = before == null || before.Responded != reply.Responded || before.IsOpen != reply.IsOpen || !SameCounts(before.ChoiceCounts, reply.ChoiceCounts);
            _closedTallies[_followId] = reply;
            var redraw = _followRedraw;
            if (!reply.IsOpen) StopFollowing();
            if (changed && redraw != null) redraw();
        }

        private static bool SameCounts(int[] a, int[] b)
        {
            if (a.Length != b.Length) return false;
            for (var i = 0; i < a.Length; i++) if (a[i] != b[i]) return false;
            return true;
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
                    var poll = _poll;
                    var generation = _pollGeneration;
                    // 先に手放す。失敗した頼みごとを持ち続けると、次の集計を二度と頼めなくなる
                    _poll = null;
                    var reply = ReadPoll(poll);
                    ApplyReply(reply, generation);
                    FollowWith(reply);
                    // 起動してすぐは、返事はあっても機器にはまだつながっていない。つながるまで（か期限まで）確かめ続ける
                    if (!reply.Ok || !reply.Checking) _checkWatch = false; // チェックが終わったら、確かめ続けるのをやめる
                    if (reply.Ok && reply.DeviceConnected) _launchUntil = DateTime.MinValue;
                    else if (!reply.Ok && Launching) SetStatus("受信機アプリを起動しています…");
                }
                if (_activeId != null || _followId != null || Launching || _checkWatch) BeginPoll();
                else StopTimerIfIdle();
            }
            finally
            {
                _inTick = false;
            }
        }

        /// <summary>
        /// 別の所で頼んだ集計の返事を読む。頼みごとそのものが予期しない失敗で終わっていたら、
        /// 記録して、返事なしと同じ扱いにする（理由はタブの表示に出る）。次の 0.4 秒で頼み直す。
        /// </summary>
        private LinkReply ReadPoll(Task<LinkReply> poll)
        {
            if (!poll.IsFaulted)
            {
                _pollProblem = null;
                return poll.Result;
            }
            var problem = poll.Exception.Flatten().InnerException;
            // 同じ失敗が 0.4 秒ごとに続くことがある。記録は、理由が変わったときだけ書く
            if (_pollProblem != problem.Message)
            {
                _pollProblem = problem.Message;
                AddInLog.Write(problem);
            }
            return LinkPipe.Fail("受信機アプリとの通信で問題が起きました。記録：" + AddInLog.FilePath + "（" + problem.Message + "）");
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
            if (_timer != null && _activeId == null && _followId == null && _poll == null && !Launching && !_checkWatch) _timer.Stop();
        }

        /// <summary>受信機アプリの返事を、リボンと発表者画面の数字に映す。</summary>
        private void ApplyReply(LinkReply reply, int generation)
        {
            var where = LinkPipe.Settings.UseServer ? "サーバー PC の受信機" : "受信機";
            SetCheckInfo(reply.Ok
                ? QuestionSpec.CheckLine(reply.HasCheck, reply.Checking, reply.CheckDone, reply.CheckTotal, reply.CheckResponded, reply.CheckStop, reply.CheckWarn)
                : "");
            if (!reply.Ok)
            {
                SetStatus(reply.Error.Length > 0 ? reply.Error : "受信機アプリから返事がありません。");
            }
            else if (reply.DeviceConnected)
            {
                SetStatus(where + "：接続中（キーパッド " + reply.KeypadCount.ToString(CultureInfo.InvariantCulture) + " 台）");
            }
            else
            {
                SetStatus(where + "：未接続（受信機アプリで確かめてください）");
            }

            if (_activeId == null || generation != _generation) return;
            if (!reply.Ok)
            {
                // 黙って古い数字を出し続けない
                SetDetail("集計を受け取れていません");
                ShowBox("受信機アプリの返事なし", true);
                return;
            }
            if (WatchOnly)
            {
                // 見るだけ。メイン PC がまだ始めていない、もう締め切った、は問題ではない
                if (!reply.HasTally || reply.QuestionId != _activeId)
                {
                    SetDetail("バックアップ：メイン PC の受付開始を待っています");
                    ShowBox("メイン PC の開始待ち", false);
                }
                else
                {
                    if (reply.IsOpen && reply.SecondsLeft.HasValue) _watchDue = DateTime.UtcNow.AddSeconds(reply.SecondsLeft.Value);
                    if (!reply.IsOpen && QuestionSpec.ClosedByTimeLimit(_watchDue, DateTime.UtcNow))
                    {
                        // 制限時間が来て、受信機アプリが締め切った。メイン PC は、ここから次のスペース1回で結果を出す。
                        // バックアップも同じ回数で進むよう、締切にあたる1回を数えずに、次のスペースで結果を出す
                        _closedTallies[reply.QuestionId] = reply;
                        _activeId = null;
                        _generation++;
                        _watchClosePressed = null;
                        _watchDue = null;
                        SetDetail("バックアップ：時間になったのでメイン PC の受付が締め切られました　" + Progress(reply));
                        ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture) + "　時間です", false);
                        ShowCountdown("時間です");
                        return;
                    }
                    var left = reply.IsOpen && reply.SecondsLeft.HasValue
                        ? "残り " + reply.SecondsLeft.Value.ToString(CultureInfo.InvariantCulture) + " 秒" : null;
                    SetDetail((reply.IsOpen ? "バックアップ：メイン PC が受付中　" : "バックアップ：メイン PC が締め切りました　") + (left != null ? left + "　" : "") + Progress(reply));
                    ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture) + (left != null ? "　" + left : ""), false);
                    if (left != null) ShowCountdown(left);
                    else RemoveCountdown();
                }
                return;
            }
            if (reply.HasTally && reply.QuestionId == _activeId && !reply.IsOpen && _activeSpec != null && _activeSpec.TimeLimit > 0)
            {
                // 制限時間が来て、受信機アプリが締め切った。結果は、次の送りのボタン（か「締切」）で出す
                _closedTallies[reply.QuestionId] = reply;
                _activeId = null;
                _generation++;
                SetDetail("時間になったので締め切りました　" + Progress(reply));
                ShowBox(reply.Responded.ToString(CultureInfo.InvariantCulture) + "　時間です", false);
                ShowCountdown("時間です");
                return;
            }
            if (!reply.HasTally || reply.QuestionId != _activeId || !reply.IsOpen)
            {
                SetDetail("受付が止まっています。「受付開始」を押し直してください");
                ShowBox("受付が止まっています", true);
                return;
            }
            ShowOpen(reply);
        }

        // ---- PowerPoint の出来事 ----

        internal void HandleSlideShowBegin(object window)
        {
            Guard(() =>
            {
                _showRunning = true;
                _showWindow = window;
                _shown.Clear();
                // 前のスライドショー（リハーサルなど）の結果は、手元の覚えからは出さない。受信機アプリが覚えていれば、
                // 質問スライドや結果スライドに入ったときに取り直す。受信機アプリを開き直して消した結果は、もう出ない
                _closedTallies.Clear();
                _watchClosePressed = null;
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

        /// <summary>
        /// スライドショーでスペースキーが押された。質問スライドなら、1回目で受付を始め、2回目で締め切り、
        /// 3回目で結果を出す（旧ソフトと同じ）。投票に使ったら true を返し、そのスペースは PowerPoint に渡さない。
        /// 質問ではないスライド、結果を出したあと、は false（PowerPoint のいつもの動きになる）。
        /// スライドを送るキー（右キーなど）は、ここを通らない。受付中に送ると、スライドを出るときに締め切る。
        /// </summary>
        internal bool HandleSpaceKey()
        {
            if (!_showRunning || _showWindow == null) return false;
            var taken = false;
            Guard(() =>
            {
                dynamic w = _showWindow;
                object slide;
                try
                {
                    slide = w.View.Slide;
                }
                catch (COMException)
                {
                    return; // 最後の「スライドショーの終わり」の画面
                }
                // 目印の図形で進む質問（バージョン 0.13.0 までに作った物）は、PowerPoint の送りに任せる
                if (Tag(slide, QuestionSpec.TagStep) != QuestionSpec.StepByKey) return;
                var spec = ReadSpec(slide, out var problem);
                if (problem != null || spec == null) return;

                if (_activeId == spec.Id)
                {
                    taken = true;
                    if (WatchOnly)
                    {
                        // バックアップ（見るだけ）は締め切らない。メイン PC と同じ回数で結果まで進むように、1回ぶん数えるだけ
                        if (spec.HasChoices && _watchClosePressed != spec.Id)
                        {
                            _watchClosePressed = spec.Id;
                            return;
                        }
                        _watchClosePressed = null;
                        CloseVoting(spec.Id);
                        if (!spec.HasChoices) return;
                        HideBox();
                        ShowInPlace(slide, spec);
                        return;
                    }
                    if (CloseVoting(spec.Id) == null && _closedTallies.TryGetValue(spec.Id, out var done))
                        ShowBox(done.Responded.ToString(CultureInfo.InvariantCulture) + "　締切", false);
                    else ShowBox("締め切れていません", true);
                    return;
                }
                if (_shown.Contains(spec.Id)) return; // 結果を出したあと
                if (_closedTallies.ContainsKey(spec.Id) || (!WatchOnly && LearnClosed(spec.Id)))
                {
                    if (!spec.HasChoices) return; // 数字入力と出席確認は、結果スライドに出す
                    taken = true;
                    HideBox();
                    ShowInPlace(slide, spec);
                    return;
                }
                taken = true;
                _watchClosePressed = null;
                KeepBarColors(slide);
                ClearDrawn(slide);
                StartVoting(spec, true, slide);
            }, false);
            return taken;
        }

        /// <summary>
        /// スライドショーで、クリックで進む段取りが1つ進んだ（バージョン 0.13.0 までに作った質問スライド）。
        /// 質問スライドの目印なら、1つ目で受付を始め、2つ目で締め切り、3つ目で結果を出す。
        /// </summary>
        internal void HandleSlideShowNextClick(object window, object effect)
        {
            if (effect == null) return;
            Guard(() =>
            {
                dynamic e = effect;
                var step = (string)e.Shape.Tags.Item(QuestionSpec.TagStep) ?? "";
                if (step.Length == 0) return;
                dynamic w = window;
                object slide = w.View.Slide;
                var spec = ReadSpec(slide, out var problem);
                if (problem != null || spec == null) return;

                if (step == QuestionSpec.StepStart)
                {
                    if (_activeId == spec.Id) return; // 戻ってもう一度進めただけ
                    if (_closedTallies.ContainsKey(spec.Id) || (!WatchOnly && LearnClosed(spec.Id)))
                    {
                        // うっかり進めて結果を消さない。やり直すときは「受付開始」を押してもらう
                        SetDetail("締切済みです。やり直すときは「受付開始」を押してください");
                        return;
                    }
                    KeepBarColors(slide);
                    ClearDrawn(slide);
                    StartVoting(spec, true, slide);
                }
                else if (step == QuestionSpec.StepClose)
                {
                    // バックアップ（見るだけ）は締め切らない。メイン PC が締め切るまで回答数を見続ける
                    if (WatchOnly || _activeId != spec.Id) return;
                    if (CloseVoting(spec.Id) == null && _closedTallies.TryGetValue(spec.Id, out var done))
                        ShowBox(done.Responded.ToString(CultureInfo.InvariantCulture) + "　締切", false);
                    else ShowBox("締め切れていません", true);
                }
                else if (step == QuestionSpec.StepShow)
                {
                    // 締切の段取りが無いスライド（バージョン 0.12.0 までに作った物）は、ここで締め切る
                    if (_activeId == spec.Id) CloseVoting(spec.Id);
                    HideBox();
                    ShowInPlace(slide, spec);
                }
            }, false);
        }

        /// <summary>
        /// この PowerPoint は知らないが、受信機アプリではもう締め切ってある質問か。そうなら、その集計を覚える。
        /// 途中からバックアップ PC に替わったとき（開き直した PowerPoint も同じ）に、
        /// 済んだ質問の受付を送りのボタンでやり直してしまわないための確かめ。
        /// </summary>
        private bool LearnClosed(string questionId)
        {
            var reply = LinkPipe.Send(QuestionSpec.TallyJsonFor(questionId));
            if (!reply.Ok || !reply.HasTally || reply.QuestionId != questionId || reply.IsOpen) return false;
            _closedTallies[questionId] = reply;
            return true;
        }

        /// <summary>締め切った集計があれば、質問スライドの上に結果を出す。</summary>
        private void ShowInPlace(object slide, QuestionSpec spec)
        {
            if (!_closedTallies.TryGetValue(spec.Id, out var tally))
            {
                SetDetail("この質問は、まだ受け付けていません");
                return;
            }
            _shown.Add(spec.Id);
            if (!spec.HasChoices) return; // 数字入力と出席確認は、結果スライドに出す
            KeepBarColors(slide);
            ClearDrawn(slide);
            if (DrawInPlace(slide, spec, tally)) SetDetail("結果を出しました　" + Progress(tally) + CorrectNote(tally));
            else SetDetail("答えの行が足りないため、このスライドには棒を出せません");
            // バックアップで、メイン PC がまだ締め切っていないときは、締め切るまで描き直す
            if (tally.IsOpen && WatchOnly && _followId != spec.Id) Follow(spec.Id, () => ShowInPlace(slide, spec));
        }

        /// <summary>
        /// 質問スライドの答えの下に、棒と割合を描く。tally が null なら見本を描く。
        /// 答えの行が見つからなければ、何も描かずに false を返す。
        /// </summary>
        private static bool DrawInPlace(object slide, QuestionSpec spec, LinkReply tally)
        {
            var lines = ReadAnswerLines(slide, spec.Choices, out var rightLimit);
            if (lines == null) return false;
            if (tally != null && tally.ChoiceCounts.Length != spec.Choices) return false;
            var rows = tally == null
                ? BarLayout.InPlace(lines, rightLimit, BarLayout.Sample(spec.Choices), 0, true, spec.Correct)
                : BarLayout.InPlace(lines, rightLimit, tally.ChoiceCounts, tally.Responded, false, spec.Correct);
            var style = StyleOf(slide);
            for (var i = 0; i < rows.Count; i++)
            {
                var row = rows[i];
                var right = DrawBar(slide, row, style, i, ColorOf(slide, style, i));
                var place = row.PercentBox;
                place.Left = Math.Max(place.Left, right + row.PercentFontSize * 0.4f);
                dynamic percent = AddText(slide, place, row.PercentText, row.PercentFontSize, MsoAnchorMiddle, PpAlignLeft);
                percent.TextFrame.WordWrap = MsoFalse;
                percent.TextFrame.TextRange.Font.Bold = MsoTrue;
                percent.TextFrame.TextRange.Font.Color.RGB = BarColor.ToOle(row.Correct ? BarColor.CorrectGreen : BarColor.PercentRed);
            }
            return true;
        }

        /// <summary>
        /// 質問スライドの本文から、答えの行の場所を読む。題名とアドインが描いた図形を除いて、
        /// 段落がいちばん多い文字の枠を本文とみなす。段落が答えの数より多いときは、下から数えた分を答えとする
        /// （上の行は質問文とみなす）。足りなければ null を返す。
        /// </summary>
        private static List<AnswerLine> ReadAnswerLines(object slide, int count, out float rightLimit)
        {
            rightLimit = 0f;
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            var titleName = (int)shapes.HasTitle != MsoFalse ? (string)shapes.Title.Name : null;
            List<AnswerLine> best = null;
            var total = (int)shapes.Count;
            for (var i = 1; i <= total; i++)
            {
                dynamic shape = shapes.Item(i);
                if ((int)shape.HasTextFrame == MsoFalse) continue;
                if (titleName != null && (string)shape.Name == titleName) continue;
                if ((string)shape.Tags.Item(QuestionSpec.TagDrawn) == "1") continue;
                if (((string)shape.Tags.Item(QuestionSpec.TagStep) ?? "").Length > 0) continue;
                dynamic range = shape.TextFrame.TextRange;
                var lines = new List<AnswerLine>();
                var paragraphs = (int)range.Paragraphs().Count;
                for (var p = 1; p <= paragraphs; p++)
                {
                    dynamic paragraph = range.Paragraphs(p, 1);
                    if (((string)paragraph.Text ?? "").Trim().Length == 0) continue;
                    lines.Add(new AnswerLine((float)paragraph.BoundLeft, (float)paragraph.BoundTop, (float)paragraph.BoundHeight, (float)paragraph.Font.Size));
                }
                if (lines.Count < count || (best != null && lines.Count <= best.Count)) continue;
                best = lines;
                rightLimit = (float)shape.Left + (float)shape.Width;
            }
            if (best == null) return null;
            if (best.Count > count) best = best.GetRange(best.Count - count, count);
            return best;
        }

        internal void HandleSlideShowEnd()
        {
            Guard(() =>
            {
                _showRunning = false;
                _showWindow = null;
                StopFollowing();
                try
                {
                    if (_activeId != null) CloseVoting(_activeId);
                    CloseMaybeStarted();
                    // 時間切れのあと、結果を出さずに終えたときの「時間です」を残さない
                    RemoveCountdown();
                    _activeSlide = null;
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
            StopFollowing();
            if (_activeId != null) CloseVoting(_activeId);
            CloseMaybeStarted();
            RemoveCountdown(); // 時間切れのあと、結果を出さずに離れたときの「時間です」を残さない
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
                if (Tag(slide, QuestionSpec.TagStep).Length == 0)
                {
                    // 段取りの入っていない質問（前のバージョンで作った物）は、入ったらすぐ受付を始める
                    StartVoting(spec, true, slide); // うまくいかないときの知らせは StartVoting の中で出している
                    return;
                }
                // ボタンで受付を始める質問。このスライドショーで締め切った結果があれば出し直し、
                // 無ければ、前から残っている棒や見本を消して待つ
                if (_closedTallies.ContainsKey(spec.Id) || LearnClosed(spec.Id))
                {
                    ShowInPlace(slide, spec);
                    return;
                }
                KeepBarColors(slide);
                ClearDrawn(slide);
                SetDetail(Tag(slide, QuestionSpec.TagStep) == QuestionSpec.StepByKey ? "スペースキーで受付を始めます" : "ボタンで受付を始めます");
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
            // バックアップでは、手元の集計はメイン PC が締め切る前の物かもしれないので、毎回取り直す
            var following = _followId == questionId;
            if (!_closedTallies.TryGetValue(questionId, out var tally) || (WatchOnly && !following))
            {
                var reply = LinkPipe.Send(QuestionSpec.TallyJsonFor(questionId));
                if (reply.Ok && reply.HasTally && reply.QuestionId == questionId)
                {
                    tally = reply;
                    if (WatchOnly) _closedTallies[questionId] = reply;
                }
                else if (tally == null) problem = reply.Ok ? "この質問は、まだ受け付けていません。" : "集計を受け取れませんでした。" + reply.Error;
            }
            if (problem == null && tally.IsOpen && WatchOnly && !following) Follow(questionId, () => DrawResult(slide, questionId));
            object question = null;
            var spec = problem == null ? FindQuestion((object)presentation, questionId, out question, out problem) : null;
            if (problem == null && spec == null) problem = "元の質問スライドが見つかりません。";

            KeepBarColors(slide);
            ClearDrawn(slide);
            if (problem != null)
            {
                // 黙って 0 票のグラフを出さない
                AddText(slide, BarLayout.MessageArea(width, height), problem, BarLayout.NoteFontSize(height), MsoAnchorMiddle, PpAlignCenter);
                SetDetail("結果を出せませんでした");
                return;
            }

            if (spec.Kind == SpecKind.Attendance)
            {
                AddText(slide, BarLayout.MessageArea(width, height), "出席 " + Progress(tally), BarLayout.MessageFontSize(height), MsoAnchorMiddle, PpAlignCenter);
            }
            else if (spec.Kind == SpecKind.Number)
            {
                var text = tally.Average.HasValue && tally.Min.HasValue && tally.Max.HasValue
                    ? "平均 " + BarLayout.Number(tally.Average.Value) + "\r最小 " + BarLayout.Number(tally.Min.Value) + "　最大 " + BarLayout.Number(tally.Max.Value)
                    : "回答がありませんでした";
                AddText(slide, BarLayout.MessageArea(width, height), text, BarLayout.MessageFontSize(height), MsoAnchorMiddle, PpAlignCenter);
            }
            else
            {
                var names = ReadChoiceNames(question, tally.ChoiceCounts.Length);
                DrawRows(slide, BarLayout.Build(width, height, tally.ChoiceCounts, tally.Responded, names, false, spec.Correct), tally.ChoiceCounts.Length);
            }
            SetDetail("結果を出しました　" + Progress(tally) + CorrectNote(tally));
        }

        /// <summary>プレゼンテーションの中から、その識別子の質問スライドと、その設定を探す。</summary>
        private static QuestionSpec FindQuestion(object presentation, string questionId, out object question, out string problem)
        {
            problem = null;
            question = null;
            dynamic p = presentation;
            dynamic slides = p.Slides;
            var count = (int)slides.Count;
            for (var i = 1; i <= count; i++)
            {
                object slide = slides.Item(i);
                if (Tag(slide, QuestionSpec.TagId) != questionId) continue;
                question = slide;
                return ReadSpec(slide, out problem);
            }
            return null;
        }

        /// <summary>
        /// 質問スライドの本文から、答えの名前を読み取る。
        /// 題名とアドインが描いた図形を除いて、行がいちばん多い文字の枠を本文とみなす。
        /// 2行に満たないときは名前なし（番号だけ）にする。
        /// 行が答えの数より多いときは、下から数えた分を答えとする（上の行は質問文とみなす。棒の置き場所の決め方と同じ）。
        /// </summary>
        private static string[] ReadChoiceNames(object question, int count)
        {
            var names = new string[count];
            dynamic q = question;
            dynamic shapes = q.Shapes;
            var titleName = (int)shapes.HasTitle != MsoFalse ? (string)shapes.Title.Name : null;
            List<string> best = null;
            var total = (int)shapes.Count;
            for (var i = 1; i <= total; i++)
            {
                dynamic shape = shapes.Item(i);
                if ((int)shape.HasTextFrame == MsoFalse) continue;
                if (titleName != null && (string)shape.Name == titleName) continue;
                if ((string)shape.Tags.Item(QuestionSpec.TagDrawn) == "1") continue;
                var lines = ChoiceNames.Lines((string)shape.TextFrame.TextRange.Text);
                if (best == null || lines.Count > best.Count) best = lines;
            }
            if (best == null || best.Count < 2) return names;
            var first = Math.Max(0, best.Count - count);
            for (var i = 0; i < count && first + i < best.Count; i++) names[i] = best[first + i];
            return names;
        }

        // ---- 棒を描く ----

        /// <summary>結果スライドに書いてある、棒のデザイン。</summary>
        private static int StyleOf(object slide) => BarStyle.FromTag(Tag(slide, QuestionSpec.TagStyle));

        /// <summary>その答えの棒の色。利用者が変えていれば、その色。</summary>
        private static int ColorOf(object slide, int style, int index)
        {
            var saved = Tag(slide, QuestionSpec.TagColorPrefix + (index + 1).ToString(CultureInfo.InvariantCulture));
            return BarColor.TryFromTag(saved, out var color) ? color : BarColor.DefaultFor(style, index);
        }

        /// <summary>
        /// 描き直す前に、今ある棒の色を覚える。利用者が PowerPoint の「図形の塗りつぶし」で
        /// 変えた色を、次に描く棒にも使うため。変えていない棒は覚えない（デザインを替えたら、その標準の色になる）。
        /// </summary>
        private static void KeepBarColors(object slide)
        {
            var style = StyleOf(slide);
            dynamic s = slide;
            dynamic shapes = s.Shapes;
            var seen = new HashSet<int>();
            var total = (int)shapes.Count;
            for (var i = 1; i <= total; i++)
            {
                dynamic shape = shapes.Item(i);
                if (!int.TryParse((string)shape.Tags.Item(QuestionSpec.TagBar), NumberStyles.None, CultureInfo.InvariantCulture, out var number)) continue;
                if (number < 1 || number > QuestionSpec.MaxChoices || !seen.Add(number)) continue;
                var ole = BarStyle.ColorIsOnLine(style) ? (int)shape.Line.ForeColor.RGB : (int)shape.Fill.ForeColor.RGB;
                var color = BarColor.FromOle(ole);
                var name = QuestionSpec.TagColorPrefix + number.ToString(CultureInfo.InvariantCulture);
                if (color != BarColor.DefaultFor(style, number - 1)) SetTag(slide, name, BarColor.ToTag(color));
                else if (Tag(slide, name).Length > 0) s.Tags.Delete(name);
            }
        }

        private static void DrawRows(object slide, List<RowItem> rows, int choiceCount)
        {
            dynamic s = slide;
            dynamic presentation = s.Parent;
            var width = (float)presentation.PageSetup.SlideWidth;
            var height = (float)presentation.PageSetup.SlideHeight;
            var fontSize = BarLayout.FontSize(width, height, choiceCount);
            var gap = BarLayout.PercentGap(width, height, choiceCount);
            var style = StyleOf(slide);
            for (var i = 0; i < rows.Count; i++)
            {
                var row = rows[i];
                // 長い名前でも下の棒に重ならないよう、折り返さない
                dynamic name = AddText(slide, row.NameBox, row.NameText, fontSize, MsoAnchorMiddle, PpAlignLeft);
                name.TextFrame.WordWrap = MsoFalse;
                var right = DrawBar(slide, row, style, i, ColorOf(slide, style, i));
                // 短い棒でも丸やブロックを1つは置くので、その右端に合わせて割合を置く
                var place = row.PercentBox;
                place.Left = Math.Max(place.Left, right + gap);
                dynamic percent = AddText(slide, place, row.PercentText, fontSize, MsoAnchorMiddle, PpAlignLeft);
                percent.TextFrame.WordWrap = MsoFalse;
                percent.TextFrame.TextRange.Font.Bold = MsoTrue;
                if (row.Correct) percent.TextFrame.TextRange.Font.Color.RGB = BarColor.ToOle(BarColor.CorrectGreen);
            }
        }

        /// <summary>正解のある質問の、正解した台数（リボンに出す。客席には出さない）。</summary>
        private static string CorrectNote(LinkReply tally) =>
            tally.CorrectCount.HasValue ? "　正解 " + tally.CorrectCount.Value.ToString(CultureInfo.InvariantCulture) + " 台" : "";

        /// <summary>棒を1本描く。デザインによっては、いくつかの図形に分かれる。描いた物の右端を返す。</summary>
        private static float DrawBar(object slide, RowItem row, int style, int index, int color)
        {
            var bar = row.Bar;
            var h = bar.Height;
            var right = bar.Right;
            // 票が無い行は、どのデザインでも細い印にする
            if (row.Empty && style != BarStyle.Outline)
            {
                Fill(AddBarShape(slide, MsoShapeRectangle, bar, index), color);
                return right;
            }
            switch (style)
            {
                case BarStyle.Round:
                case BarStyle.ColorfulRound:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRoundedRectangle, bar, index);
                    shape.Adjustments[1] = 0.5f;
                    Fill(shape, color);
                    break;
                }
                case BarStyle.Gradient:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRectangle, bar, index);
                    shape.Fill.TwoColorGradient(MsoGradientVertical, 2);
                    shape.Fill.ForeColor.RGB = BarColor.ToOle(color);
                    shape.Fill.BackColor.RGB = BarColor.ToOle(BarColor.Tint(color, 0.55));
                    break;
                }
                case BarStyle.LineAndDot:
                {
                    var lineHeight = Math.Max(1.5f, h * 0.18f);
                    var lineWidth = Math.Max(BarLayout.EmptyBarWidth, bar.Width - h / 2f);
                    Fill(AddBarShape(slide, MsoShapeRectangle, new Box(bar.Left, bar.Top + (h - lineHeight) / 2f, lineWidth, lineHeight), index), color);
                    var dot = new Box(Math.Max(bar.Left, bar.Right - h), bar.Top, h, h);
                    Fill(AddBarShape(slide, MsoShapeOval, dot, index), color);
                    right = dot.Right;
                    break;
                }
                case BarStyle.Blocks:
                    foreach (var piece in BarLayout.Pieces(bar, h * 0.82f, h * 0.18f))
                    {
                        Fill(AddBarShape(slide, MsoShapeRectangle, piece, index), color);
                        right = piece.Right;
                    }
                    break;
                case BarStyle.Stripes:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRectangle, bar, index);
                    shape.Fill.Patterned(MsoPatternWideUpwardDiagonal);
                    shape.Fill.ForeColor.RGB = BarColor.ToOle(color);
                    shape.Fill.BackColor.RGB = BarColor.ToOle(BarColor.Tint(color, 0.55));
                    break;
                }
                case BarStyle.Arrow:
                    Fill(AddBarShape(slide, MsoShapePentagon, bar, index), color);
                    break;
                case BarStyle.Outline:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRectangle, bar, index);
                    shape.Fill.Solid();
                    shape.Fill.ForeColor.RGB = BarColor.ToOle(BarColor.Tint(color, 0.85));
                    shape.Line.Visible = MsoTrue;
                    shape.Line.ForeColor.RGB = BarColor.ToOle(color);
                    shape.Line.Weight = Math.Max(1.5f, h * 0.14f);
                    break;
                }
                case BarStyle.Shadow:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRectangle, bar, index);
                    Fill(shape, color);
                    shape.Shadow.Visible = MsoTrue;
                    shape.Shadow.ForeColor.RGB = 0;
                    shape.Shadow.Transparency = 0.75f;
                    shape.Shadow.Blur = 0f;
                    shape.Shadow.OffsetX = h * 0.18f;
                    shape.Shadow.OffsetY = h * 0.22f;
                    break;
                }
                case BarStyle.Solid3D:
                case BarStyle.ColorfulSolid:
                {
                    dynamic shape = AddBarShape(slide, MsoShapeRectangle, bar, index);
                    shape.Fill.TwoColorGradient(MsoGradientHorizontal, 1);
                    shape.Fill.ForeColor.RGB = BarColor.ToOle(color);
                    shape.Fill.BackColor.RGB = BarColor.ToOle(BarColor.Shade(color, 0.45));
                    break;
                }
                case BarStyle.Slant:
                {
                    var cut = h * 0.55f;
                    if (bar.Width <= cut * 2f)
                    {
                        Fill(AddBarShape(slide, MsoShapeRectangle, bar, index), color);
                        break;
                    }
                    dynamic s = slide;
                    dynamic builder = s.Shapes.BuildFreeform(MsoEditingAuto, bar.Left, bar.Top);
                    builder.AddNodes(MsoSegmentLine, MsoEditingAuto, bar.Right, bar.Top);
                    builder.AddNodes(MsoSegmentLine, MsoEditingAuto, bar.Right - cut, bar.Bottom);
                    builder.AddNodes(MsoSegmentLine, MsoEditingAuto, bar.Left, bar.Bottom);
                    builder.AddNodes(MsoSegmentLine, MsoEditingAuto, bar.Left, bar.Top);
                    Fill(MarkBar(builder.ConvertToShape(), index), color);
                    break;
                }
                case BarStyle.Dots:
                    foreach (var piece in BarLayout.Pieces(bar, h * 0.75f, h * 0.35f))
                    {
                        Fill(AddBarShape(slide, MsoShapeOval, piece, index), color);
                        right = piece.Right;
                    }
                    break;
                case BarStyle.ThinLine:
                {
                    var lineHeight = Math.Max(2f, h * 0.36f);
                    Fill(AddBarShape(slide, MsoShapeRectangle, new Box(bar.Left, bar.Top + (h - lineHeight) / 2f, bar.Width, lineHeight), index), color);
                    break;
                }
                default:
                    Fill(AddBarShape(slide, MsoShapeRectangle, bar, index), color);
                    break;
            }
            return right;
        }

        private static object AddBarShape(object slide, int type, Box box, int index)
        {
            dynamic s = slide;
            return MarkBar(s.Shapes.AddShape(type, box.Left, box.Top, box.Width, box.Height), index);
        }

        /// <summary>アドインが描いた棒だと分かる印を付け、枠線を消す。</summary>
        private static object MarkBar(object shape, int index)
        {
            dynamic bar = shape;
            bar.Line.Visible = MsoFalse;
            bar.Tags.Add(QuestionSpec.TagDrawn, "1");
            bar.Tags.Add(QuestionSpec.TagBar, (index + 1).ToString(CultureInfo.InvariantCulture));
            return shape;
        }

        private static void Fill(object shape, int color)
        {
            dynamic bar = shape;
            bar.Fill.Solid();
            bar.Fill.ForeColor.RGB = BarColor.ToOle(color);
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

        private static object AddText(object slide, Box area, string text, float fontSize, int anchor, int alignment)
        {
            dynamic s = slide;
            dynamic box = s.Shapes.AddTextbox(MsoTextOrientationHorizontal, area.Left, area.Top, area.Width, area.Height);
            dynamic frame = box.TextFrame;
            frame.WordWrap = MsoTrue;
            frame.AutoSize = PpAutoSizeNone;
            frame.MarginLeft = 0f;
            frame.MarginRight = 0f;
            frame.MarginTop = 0f;
            frame.MarginBottom = 0f;
            frame.VerticalAnchor = anchor;
            dynamic range = frame.TextRange;
            range.Text = text;
            range.Font.Size = fontSize;
            range.ParagraphFormat.Alignment = alignment;
            box.Height = area.Height;
            box.Tags.Add(QuestionSpec.TagDrawn, "1");
            return box;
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
                Tag(slide, QuestionSpec.TagChoices), Tag(slide, QuestionSpec.TagMax),
                Tag(slide, QuestionSpec.TagCorrect), Tag(slide, QuestionSpec.TagTime), out problem);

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
                if (Tag(slide, QuestionSpec.TagStyle).Length > 0)
                {
                    _style = StyleOf(slide);
                    Invalidate(Ribbon.BarStyle);
                }
                _kind = spec.Kind;
                if (spec.HasChoices) _choices = spec.Choices;
                _correct = spec.Correct;
                _timeLimit = Array.IndexOf(QuestionSpec.TimeLimits, spec.TimeLimit) >= 0 ? spec.TimeLimit : 0;
                Invalidate(Ribbon.Kind);
                Invalidate(Ribbon.Choices);
                Invalidate(Ribbon.Correct);
                Invalidate(Ribbon.TimeLimit);
            }
            else if (Tag(slide, QuestionSpec.TagResultOf).Length > 0)
            {
                SetSlideInfo("このスライド：結果スライド");
                _style = StyleOf(slide);
                Invalidate(Ribbon.BarStyle);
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

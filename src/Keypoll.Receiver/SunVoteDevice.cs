using System.Runtime.InteropServices;
using System.Reflection;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>
/// SunVote 社の通信部品（PC に登録済みの COM 部品）を通して実機の受信機につなぐ。
/// 部品そのものはこのソフトに含めない。旧ソフトが入っている PC で動く。
/// 注意：実機での動作は未確認。呼び出しの形（機能の名前、引数、番号）は部品の定義から読み取ったもの。
/// 設定に入れる値と、状態の数字の読み方は、旧ソフトが通信部品を呼んでいる所と同じにしてある。
/// </summary>
public sealed class SunVoteDevice : IKeypadDevice
{
    // 部品の定義（Interop.SunVote.dll）から読み取った識別子
    private static readonly Guid ClsidBaseConnection = new("E7F92645-9420-45AD-B070-291CB6016EA7");
    private static readonly Guid ClsidHardwareMonitor = new("A2B9EDD2-66A4-4D93-8760-E1E40930CF29");
    private static readonly Guid IidBaseConnectionEvents = new("33D406A4-5729-4B40-A23C-52FEC1237270");
    private static readonly Guid IidHardwareMonitorEvents = new("DED4F2D7-C8C2-43AB-91AC-7264DE5058AE");
    private const int DispIdBaseOnLine = 201;
    private const int DispIdKeyStatus = 201;
    // 機器チェック。旧ソフトの「キーパッドのテスト」の画面と、メーカーのサンプルが使っている部品
    private static readonly Guid ClsidHardwareTest = new("DFA5D5F4-BAC5-4813-A7FD-43C735144FD6");
    private static readonly Guid IidHardwareTestEvents = new("4FE585DA-5B18-491C-9356-181AD8E142C7");
    private const int DispIdKeyMonitorStatus = 202;
    // 投票の受け取り。選ぶ質問は Choices、数字入力は Number、出席確認は SignIn
    private static readonly Guid ClsidChoices = new("9756316C-F70F-4CED-9351-E423EA443F65");
    private static readonly Guid IidChoicesEvents = new("85A6FBF6-B7A9-4729-9370-9B0076F1CAE2");
    private static readonly Guid ClsidNumber = new("C9777C87-6480-4C2A-BAD7-CF3A3B9B643A");
    private static readonly Guid IidNumberEvents = new("10CDF9B9-E824-4135-B41A-13E88FB10011");
    private static readonly Guid ClsidSignIn = new("9C74A8C8-0F87-40EF-9AD3-D38247D71F32");
    private static readonly Guid IidSignInEvents = new("9CBC4D22-5054-4394-806F-6ECE133C09FF");
    private const int DispIdVoteKeyStatus = 201;

    private delegate void BaseOnLineHandler(int baseId, int baseState);
    private delegate void KeyStatusHandler(string baseTag, int keyId, int inputStatus, int chargeStatus, double batteryVoltage, int rfIntensity);
    private delegate void AnswerHandler(string baseTag, int keyId, string keyValue, double keyTime);
    private delegate void SignInHandler(string baseTag, int keyId, int valueType, string keyValue);

    private readonly int _baseId;
    private readonly int _mode;
    private readonly string _address;
    private readonly string _openIds;
    private readonly CheckVoteSwitch _switch = new();
    private object? _test;
    private bool _testUnusable;
    private bool _checkByMonitor;
    private readonly CommLog _log;
    private readonly string? _vendorFolder;
    private readonly BaseOnLineHandler _onBase;
    private readonly KeyStatusHandler _onKey;
    private readonly AnswerHandler _onAnswer;
    private readonly SignInHandler _onSignIn;
    private readonly Action<Action> _onOwnerThread;
    private object? _voting;
    private Guid _votingEvents;
    private Delegate? _votingHandler;
    private QuestionKind _votingKind;
    private object? _connection;
    private object? _monitor;
    /// <summary>受信機が「つながった」以外を知らせてきた。次の <see cref="Connect"/> で、閉じてから開き直す。</summary>
    private bool _needsReopen;

    /// <param name="vendorFolder">通信部品（SunVote.dll）があるフォルダ。null なら PC に登録済みの部品を使う。</param>
    /// <param name="mode">つなぎ方。旧ソフトの設定ファイルでは 0=シリアル、1=USB、2=ネットワーク。</param>
    /// <param name="address">LAN でつなぐときの受信機のアドレス。</param>
    /// <param name="onOwnerThread">通信部品を作ったスレッドで処理を動かす手段。通信部品はほかのスレッドから呼べないため。null ならその場で動かす。</param>
    public SunVoteDevice(int baseId, CommLog log, string? vendorFolder = null, int mode = ReceiverConnection.Usb, string address = "",
        Action<Action>? onOwnerThread = null)
    {
        _onOwnerThread = onOwnerThread ?? (action => action());
        _onAnswer = OnAnswer;
        _onSignIn = OnSignIn;
        _baseId = baseId;
        _mode = mode;
        _address = address;
        _openIds = baseId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        _log = log;
        _vendorFolder = vendorFolder;
        _onBase = OnBaseOnLine;
        _onKey = OnKeyStatus;
    }

    /// <summary>
    /// つながっている受信機を探すための物。番号とアドレスをまとめて渡し、答えた受信機を <see cref="BaseStateChanged"/> で知らせる。
    /// 機器チェックと投票には使わない。
    /// </summary>
    public static SunVoteDevice ForScan(ScanPlan plan, CommLog log, string? vendorFolder, Action<Action>? onOwnerThread = null)
    {
        ArgumentNullException.ThrowIfNull(plan);
        return new SunVoteDevice(plan, log, vendorFolder, onOwnerThread);
    }

    private SunVoteDevice(ScanPlan plan, CommLog log, string? vendorFolder, Action<Action>? onOwnerThread)
        : this(plan.Asked[0].BaseId, log, vendorFolder, ReceiverConnection.Network, plan.Addresses, onOwnerThread)
    {
        _openIds = plan.BaseIds;
    }

    /// <summary>受信機が状態を知らせてきた。引数は（受信機の番号、状態の数字）。</summary>
    public event Action<int, int>? BaseStateChanged;

    public string DisplayName => IsNetwork ? $"受信機 {_baseId}番（LAN {_address}）" : $"受信機 {_baseId}番";
    private bool IsNetwork => _mode == ReceiverConnection.Network;
    // 電波の値の尺度が実機で未確認のため、電波では判定しない
    public int? DefaultRfWarnBelow => null;
    public event Action<KeypadReading>? ReadingReceived;
    public event Action<bool, string>? ConnectionChanged;
    public event Action<KeyPress>? KeyPressed;

    public void StartVoting(Question question) => _onOwnerThread(() => StartVotingCore(question));

    public void StopVoting() => _onOwnerThread(() => StopVotingCore());

    private void StartVotingCore(Question question)
    {
        if (_connection is null) throw new DeviceException("受信機につながっていません。先に「接続」を押してください。");
        StopVotingCore(resumeCheck: false);
        object? created = null;
        try
        {
            // メーカーのサンプルは、投票を始める前に機器チェックを止めている。同じ順にする
            if (_switch.VoteStarting())
            {
                _log.Write("投票を始めるので、機器チェックを止める（投票が終わったら再開する）");
                StopCheckOnDevice();
            }
            object voting;
            Guid events;
            Delegate handler;
            switch (question.Kind)
            {
                // 設定の値は、旧ソフトが同じ種類の質問で入れている値に合わせてある
                case QuestionKind.SingleChoice:
                    voting = created = Create(ClsidChoices);
                    events = IidChoicesEvents;
                    handler = _onAnswer;
                    SetProperty(voting, "BaseConnection", _connection);
                    SetProperty(voting, "ModifyMode", 1);  // 旧ソフトの標準（「最初の答えだけ使う」を選んでいないとき）
                    SetProperty(voting, "OptionsMode", 1); // 数字で答える（0 は英字）
                    SetProperty(voting, "LessEnabled", 0);
                    SetProperty(voting, "Options", question.ChoiceCount);
                    SetProperty(voting, "OptionalN", 1);
                    SetProperty(voting, "StartMode", 1);
                    _log.Write($"投票の受け取りを準備（Choices） 選択肢={question.ChoiceCount}");
                    break;
                case QuestionKind.MultiChoice: // 旧ソフトは、複数選ぶ質問も数字入力の機能で受けている
                case QuestionKind.Number:
                    voting = created = Create(ClsidNumber);
                    events = IidNumberEvents;
                    handler = _onAnswer;
                    SetProperty(voting, "BaseConnection", _connection);
                    SetProperty(voting, "Mode", 0);
                    SetProperty(voting, "ModifyMode", 1);
                    SetProperty(voting, "StartMode", 1);
                    _log.Write($"投票の受け取りを準備（Number） 質問の種類={question.Kind}");
                    break;
                case QuestionKind.Attendance:
                    voting = created = Create(ClsidSignIn);
                    events = IidSignInEvents;
                    handler = _onSignIn;
                    SetProperty(voting, "BaseConnection", _connection);
                    SetProperty(voting, "Mode", 0);
                    SetProperty(voting, "StartMode", 1);
                    _log.Write("投票の受け取りを準備（SignIn）");
                    break;
                default:
                    throw new DeviceException($"この種類の質問は、実機ではまだ受け付けられません。（{question.Kind}）");
            }
            ComEventsHelper.Combine(voting, events, DispIdVoteKeyStatus, handler);
            _voting = voting;
            _votingEvents = events;
            _votingHandler = handler;
            _votingKind = question.Kind;
            var answer = Call(voting, "Start");
            _log.Write($"投票の受け取りを開始（Start の返事={answer}）");
        }
        catch (DeviceException)
        {
            DropUnstarted(created);
            StopVotingCore();
            throw;
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = ex is TargetInvocationException { InnerException: { } i } ? i : ex;
            _log.Write($"投票の受け取りを始められなかった {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            DropUnstarted(created);
            StopVotingCore();
            throw new DeviceException($"受信機で投票の受け取りを始められませんでした。実機での投票はまだ確認できていません。記録ファイルを開発の担当に送ってください。（{inner.Message}）", inner);
        }
    }

    /// <summary>設定の途中で失敗して、まだ使い始めていない投票の部品を放す（出来事の登録より前なので、放すだけでよい）。</summary>
    private void DropUnstarted(object? created)
    {
        if (created is null || ReferenceEquals(created, _voting)) return;
        Cleanup("作りかけの投票の部品の片付け", () => Marshal.FinalReleaseComObject(created));
    }

    private void StopVotingCore(bool resumeCheck = true)
    {
        try
        {
            StopVoteOnDevice();
        }
        finally
        {
            if (resumeCheck && _switch.VoteStopped()) ResumeCheck();
        }
    }

    private void ResumeCheck()
    {
        try
        {
            StartCheckOnDevice();
            _switch.CheckStarted();
            _log.Write("投票が終わったので、機器チェックを再開した");
        }
        catch (DeviceException ex)
        {
            _log.Write($"機器チェックを再開できなかった {ex.Message}");
            throw new DeviceException($"投票のあと、機器チェックを再開できませんでした。「全台をチェック」を押し直してください。（{ex.Message}）", ex);
        }
    }

    private void StopVoteOnDevice()
    {
        if (_voting is null) return;
        var voting = _voting;
        _voting = null;
        try
        {
            var answer = Call(voting, "Stop");
            _log.Write($"投票の受け取りを停止（Stop の返事={answer}）");
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = ex is TargetInvocationException { InnerException: { } i } ? i : ex;
            _log.Write($"投票の受け取りの停止に失敗 {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            throw new DeviceException($"受信機で投票の受け取りを止められませんでした。（{inner.Message}）", inner);
        }
        finally
        {
            if (_votingHandler is not null) ComEventsHelper.Remove(voting, _votingEvents, DispIdVoteKeyStatus, _votingHandler);
            _votingHandler = null;
            Marshal.FinalReleaseComObject(voting);
        }
    }

    private void OnAnswer(string baseTag, int keyId, string keyValue, double keyTime)
    {
        // 集計に渡すのが先。記録はそのあと（記録でつまずいても、票は失わない）
        KeyPressed?.Invoke(new KeyPress(keyId, VendorKeyValue.Normalize(_votingKind, keyValue), DateTimeOffset.Now));
        _log.Write($"投票 KeyStatus 受信機={baseTag} 番号={keyId} 内容=[{keyValue}] 時間={keyTime}");
    }

    private void OnSignIn(string baseTag, int keyId, int valueType, string keyValue)
    {
        KeyPressed?.Invoke(new KeyPress(keyId, VendorKeyValue.Normalize(QuestionKind.Attendance, keyValue), DateTimeOffset.Now));
        _log.Write($"出席 KeyStatus 受信機={baseTag} 番号={keyId} 種類={valueType} 内容=[{keyValue}]");
    }

    private static bool IsVendorFailure(Exception ex) =>
        ex is COMException or TargetInvocationException or MissingMethodException or MissingMemberException or InvalidCastException
            or DllNotFoundException or BadImageFormatException or EntryPointNotFoundException;

    public void Connect()
    {
        if (_connection is not null)
        {
            if (!_needsReopen) return;
            // 前の接続は、失敗したか切れている。持ったままでは二度と開き直せないので、片づけてからやり直す
            _log.Write("前の接続がつながっていないので、閉じてから開き直す");
            Dispose();
        }
        object? opening = null;
        try
        {
            // 部品の定義では Open(Mode, BaseIDs)。受信機のアドレスは、別にある BaseIP という設定に入れる
            var target = _openIds;
            _log.Write($"接続を開始 受信機番号={_openIds} 接続の種類={ReceiverConnection.Label(_mode)}({_mode}) {(IsNetwork ? $"BaseIP={_address} " : "")}通信部品={(_vendorFolder is null ? "PC に登録済みの物" : _vendorFolder)}");
            var connection = opening = Create(ClsidBaseConnection);
            ComEventsHelper.Combine(connection, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
            SetProperty(connection, "ProtocolType", 0); // 旧ソフトと同じ値
            if (IsNetwork) SetProperty(connection, "BaseIP", _address);
            Invoke(connection, "Open", _mode, target);
            _connection = connection;
            _log.Write("Open を呼び出し済み。受信機からの知らせ（BaseOnLine）を待つ");
        }
        catch (Exception) when (DropUnopened(opening))
        {
            throw; // ここには来ない（DropUnopened はいつも false。片づけだけして、下の catch に任せる）
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x80040154)
        {
            _log.Write($"通信部品が未登録 {ex.Message}");
            throw new DeviceException("通信部品（SunVote）がこの PC に登録されていません。旧ソフト PowerCom Elite が入っている PC で実行してください。", ex);
        }
        catch (DeviceException ex)
        {
            _log.Write($"接続に失敗 {ex.Message}");
            throw;
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = ex is TargetInvocationException { InnerException: { } i } ? i : ex;
            _log.Write($"接続に失敗 {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            throw new DeviceException(IsNetwork
                ? $"受信機につなげませんでした。LAN ケーブルと受信機のアドレスを確かめてください。LAN 接続はまだ実機で確認できていません。（{inner.Message}）"
                : $"受信機につなげませんでした。USB を挿し直してからもう一度試してください。（{inner.Message}）", inner);
        }
    }

    /// <summary>
    /// 開く途中で失敗した接続の部品を片づける（出来事の登録を外して、放す）。
    /// 残しておくと、あとから届いた知らせが、偽の「つながった」「切れた」になる。いつも false を返す。
    /// </summary>
    private bool DropUnopened(object? opening)
    {
        if (opening is null || ReferenceEquals(opening, _connection)) return false;
        Cleanup("開きかけの接続の片付け", () =>
        {
            ComEventsHelper.Remove(opening, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
            Marshal.FinalReleaseComObject(opening);
        });
        return false;
    }

    /// <summary>設定の途中で失敗した機器チェックの部品を放す（出来事の登録より前なので、放すだけでよい）。</summary>
    private void DropUnused(string what, object part) =>
        Cleanup(what, () => Marshal.FinalReleaseComObject(part));

    public void StartMonitoring()
    {
        if (_connection is null) throw new DeviceException("受信機につながっていません。");
        if (_switch.CannotStartCheck is { } reason) throw new DeviceException(reason);
        StartCheckOnDevice();
        _switch.CheckStarted();
    }

    public void StopMonitoring()
    {
        var running = _switch.CheckRunning;
        _switch.CheckStopped();
        if (running) StopCheckOnDevice();
    }

    /// <summary>
    /// 受信機に機器チェックを始めさせる。旧ソフトとメーカーのサンプルと同じ HardwareTest を使う。
    /// それで始められなかったときだけ、HardwareMonitor で試す（どちらを使ったかは記録に残す）。
    /// </summary>
    private void StartCheckOnDevice()
    {
        var connection = _connection ?? throw new DeviceException("受信機につながっていません。");
        try
        {
            if (!_testUnusable)
            {
                try
                {
                    if (_test is null)
                    {
                        var test = Create(ClsidHardwareTest);
                        try
                        {
                            SetProperty(test, "BaseConnection", connection);
                            ComEventsHelper.Combine(test, IidHardwareTestEvents, DispIdKeyMonitorStatus, _onKey);
                        }
                        catch
                        {
                            DropUnused("作りかけの HardwareTest の片付け", test);
                            throw;
                        }
                        _test = test;
                    }
                    // 値はメーカーのサンプルと同じ
                    SetProperty(_test, "Mode", 0);
                    SetProperty(_test, "FirstCommitTime", 0);
                    SetProperty(_test, "IntervalCommitTime", 0);
                    SetProperty(_test, "StartMode", 1);
                    var answer = Call(_test, "Start");
                    _checkByMonitor = false;
                    _log.Write($"機器チェックを開始（HardwareTest.Start の返事={answer}）");
                    return;
                }
                // 取り込んだ通信部品では、機能を作れないときに DeviceException になる。そのときも HardwareMonitor で試す
                catch (Exception ex) when (ex is DeviceException || IsVendorFailure(ex))
                {
                    var inner = Unwrap(ex);
                    _testUnusable = true;
                    _log.Write($"HardwareTest で機器チェックを始められなかった {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}。HardwareMonitor で試す");
                }
            }
            if (_monitor is null)
            {
                var monitor = Create(ClsidHardwareMonitor);
                try
                {
                    SetProperty(monitor, "BaseConnection", connection);
                    ComEventsHelper.Combine(monitor, IidHardwareMonitorEvents, DispIdKeyStatus, _onKey);
                }
                catch
                {
                    DropUnused("作りかけの HardwareMonitor の片付け", monitor);
                    throw;
                }
                _monitor = monitor;
            }
            SetProperty(_monitor, "Enabled", true);
            _checkByMonitor = true;
            _log.Write("機器チェックを開始（HardwareMonitor.Enabled = true）");
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = Unwrap(ex);
            _log.Write($"機器チェックを始められなかった {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            throw new DeviceException($"受信機で機器チェックを始められませんでした。記録ファイルを開発の担当に送ってください。（{inner.Message}）", inner);
        }
    }

    private void StopCheckOnDevice()
    {
        try
        {
            if (_checkByMonitor)
            {
                if (_monitor is null) return;
                SetProperty(_monitor, "Enabled", false);
                _log.Write("機器チェックを停止（HardwareMonitor.Enabled = false）");
            }
            else
            {
                if (_test is null) return;
                var answer = Call(_test, "Stop");
                _log.Write($"機器チェックを停止（HardwareTest.Stop の返事={answer}）");
            }
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = Unwrap(ex);
            _log.Write($"機器チェックを止められなかった {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            throw new DeviceException($"受信機で機器チェックを止められませんでした。（{inner.Message}）", inner);
        }
    }

    private static Exception Unwrap(Exception ex) => ex is TargetInvocationException { InnerException: { } i } ? i : ex;

    private void OnBaseOnLine(int baseId, int baseState)
    {
        _log.Write($"BaseOnLine 受信機番号={baseId} 状態={baseState}");
        // 旧ソフトの読み方：1 がつながった、0 が切れた、-1 がつなぎ方の間違い、-2 が受信機の間違い、-3 が差し込み口の間違い
        var reason = ReceiverScan.StateText(baseState) + (baseState == -2 ? "。受信機の番号とアドレスを確かめてください" : "");
        // 「つながった」以外なら、次に「接続」を押されたときに開き直す
        _needsReopen = baseState != 1;
        BaseStateChanged?.Invoke(baseId, baseState);
        ConnectionChanged?.Invoke(baseState == 1, $"受信機 {baseId}番（{reason}）");
    }

    private void OnKeyStatus(string baseTag, int keyId, int inputStatus, int chargeStatus, double batteryVoltage, int rfIntensity)
    {
        _log.Write($"KeyStatus 受信機={baseTag} 番号={keyId} 入力={inputStatus} 充電={chargeStatus} 電池={batteryVoltage} 電波={rfIntensity}");
        ReadingReceived?.Invoke(new KeypadReading(keyId, batteryVoltage, rfIntensity, DateTimeOffset.Now));
    }

    private object Create(Guid clsid)
    {
        if (_vendorFolder is not null) return VendorLibrary.Create(_vendorFolder, clsid);
        var type = Type.GetTypeFromCLSID(clsid, throwOnError: true)!;
        return Activator.CreateInstance(type) ?? throw new DeviceException("通信部品を作れませんでした。");
    }

    private static void SetProperty(object target, string name, object value) =>
        target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, [value], System.Globalization.CultureInfo.InvariantCulture);

    private static object? Call(object target, string name) =>
        target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, [], System.Globalization.CultureInfo.InvariantCulture);

    private static void Invoke(object target, string name, params object[] args) =>
        target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args, System.Globalization.CultureInfo.InvariantCulture);

    public void Dispose()
    {
        // 後片付けは、途中で失敗しても最後まで続ける。失敗は記録に残す
        Cleanup("投票の停止", () => StopVotingCore(resumeCheck: false));
        Cleanup("機器チェックの停止", () =>
        {
            var running = _switch.CheckRunning;
            _switch.CheckStopped();
            if (running) StopCheckOnDevice();
        });
        if (_test is { } test)
        {
            _test = null;
            Cleanup("HardwareTest の片付け", () =>
            {
                ComEventsHelper.Remove(test, IidHardwareTestEvents, DispIdKeyMonitorStatus, _onKey);
                Marshal.FinalReleaseComObject(test);
            });
        }
        if (_monitor is { } monitor)
        {
            _monitor = null;
            Cleanup("HardwareMonitor の片付け", () =>
            {
                ComEventsHelper.Remove(monitor, IidHardwareMonitorEvents, DispIdKeyStatus, _onKey);
                Marshal.FinalReleaseComObject(monitor);
            });
        }
        _testUnusable = false;
        _checkByMonitor = false;
        _needsReopen = false;
        if (_connection is { } connection)
        {
            _connection = null;
            Cleanup("接続を閉じる", () =>
            {
                ComEventsHelper.Remove(connection, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
                Invoke(connection, "Close");
                Marshal.FinalReleaseComObject(connection);
            });
            _log.Write("接続を閉じた");
        }
    }

    private void Cleanup(string what, Action action)
    {
        try
        {
            action();
        }
        catch (DeviceException ex)
        {
            _log.Write($"後片付け（{what}）に失敗 {ex.Message}");
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = Unwrap(ex);
            _log.Write($"後片付け（{what}）に失敗 {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
        }
    }
}

using System.Runtime.InteropServices;
using System.Reflection;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>
/// SunVote 社の通信部品（PC に登録済みの COM 部品）を通して実機の受信機につなぐ。
/// 部品そのものはこのソフトに含めない。旧ソフトが入っている PC で動く。
/// 注意：実機での動作は未確認。呼び出しの形（機能の名前、引数、番号）は部品の定義から読み取ったもの。
/// 定義に無いこと（設定の数字の意味、キーパッドが送ってくる文字の形）は決めつけず、初期値のまま使って記録に残す。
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
        _log = log;
        _vendorFolder = vendorFolder;
        _onBase = OnBaseOnLine;
        _onKey = OnKeyStatus;
    }

    public string DisplayName => IsNetwork ? $"受信機 {_baseId}番（LAN {_address}）" : $"受信機 {_baseId}番";
    private bool IsNetwork => _mode == ReceiverConnection.Network;
    // 電波の値の尺度が実機で未確認のため、電波では判定しない
    public int? DefaultRfWarnBelow => null;
    public event Action<KeypadReading>? ReadingReceived;
    public event Action<bool, string>? ConnectionChanged;
    public event Action<KeyPress>? KeyPressed;

    public void StartVoting(Question question) => _onOwnerThread(() => StartVotingCore(question));

    public void StopVoting() => _onOwnerThread(StopVotingCore);

    private void StartVotingCore(Question question)
    {
        if (_connection is null) throw new DeviceException("受信機につながっていません。先に「接続」を押してください。");
        StopVotingCore();
        try
        {
            object voting;
            Guid events;
            Delegate handler;
            switch (question.Kind)
            {
                case QuestionKind.SingleChoice:
                case QuestionKind.MultiChoice:
                    voting = Create(ClsidChoices);
                    events = IidChoicesEvents;
                    handler = _onAnswer;
                    SetProperty(voting, "BaseConnection", _connection);
                    // 選択肢の数と、選べる数。ほかの設定（表示の形、変更の可否、記名など）は数字の意味が未確認のため、初期値のまま
                    var selectable = question.Kind == QuestionKind.MultiChoice ? question.MaxSelections : 1;
                    SetProperty(voting, "Options", question.ChoiceCount);
                    SetProperty(voting, "OptionalN", selectable);
                    _log.Write($"投票の受け取りを準備（Choices） 選択肢={question.ChoiceCount} 選べる数={selectable}"
                        + $" 初期値のままの設定: OptionsMode={Read(voting, "OptionsMode")} ModifyMode={Read(voting, "ModifyMode")} SecrecyMode={Read(voting, "SecrecyMode")}"
                        + $" LessEnabled={Read(voting, "LessEnabled")} StartMode={Read(voting, "StartMode")} PromptMode={Read(voting, "PromptMode")}");
                    break;
                case QuestionKind.Number:
                    voting = Create(ClsidNumber);
                    events = IidNumberEvents;
                    handler = _onAnswer;
                    SetProperty(voting, "BaseConnection", _connection);
                    _log.Write($"投票の受け取りを準備（Number） 初期値のままの設定: Mode={Read(voting, "Mode")} ModifyMode={Read(voting, "ModifyMode")}"
                        + $" SecrecyMode={Read(voting, "SecrecyMode")} Min={Read(voting, "Min")} Max={Read(voting, "Max")} Decimal={Read(voting, "Decimal")} StartMode={Read(voting, "StartMode")}");
                    break;
                case QuestionKind.Attendance:
                    voting = Create(ClsidSignIn);
                    events = IidSignInEvents;
                    handler = _onSignIn;
                    SetProperty(voting, "BaseConnection", _connection);
                    _log.Write($"投票の受け取りを準備（SignIn） 初期値のままの設定: Mode={Read(voting, "Mode")} StartMode={Read(voting, "StartMode")}");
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
            StopVotingCore();
            throw;
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = ex is TargetInvocationException { InnerException: { } i } ? i : ex;
            _log.Write($"投票の受け取りを始められなかった {inner.GetType().Name} 0x{inner.HResult:X8} {inner.Message}");
            StopVotingCore();
            throw new DeviceException($"受信機で投票の受け取りを始められませんでした。実機での投票はまだ確認できていません。記録ファイルを開発の担当に送ってください。（{inner.Message}）", inner);
        }
    }

    private void StopVotingCore()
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
        _log.Write($"投票 KeyStatus 受信機={baseTag} 番号={keyId} 内容=[{keyValue}] 時間={keyTime}");
        KeyPressed?.Invoke(new KeyPress(keyId, VendorKeyValue.Normalize(_votingKind, keyValue), DateTimeOffset.Now));
    }

    private void OnSignIn(string baseTag, int keyId, int valueType, string keyValue)
    {
        _log.Write($"出席 KeyStatus 受信機={baseTag} 番号={keyId} 種類={valueType} 内容=[{keyValue}]");
        KeyPressed?.Invoke(new KeyPress(keyId, VendorKeyValue.Normalize(QuestionKind.Attendance, keyValue), DateTimeOffset.Now));
    }

    private static bool IsVendorFailure(Exception ex) =>
        ex is COMException or TargetInvocationException or MissingMethodException or MissingMemberException or InvalidCastException
            or DllNotFoundException or BadImageFormatException or EntryPointNotFoundException;

    public void Connect()
    {
        if (_connection is not null) return;
        try
        {
            // 部品の定義では Open(Mode, BaseIDs)。受信機のアドレスは、別にある BaseIP という設定に入れる
            var target = _baseId.ToString(System.Globalization.CultureInfo.InvariantCulture);
            _log.Write($"接続を開始 受信機番号={_baseId} 接続の種類={ReceiverConnection.Label(_mode)}({_mode}) {(IsNetwork ? $"BaseIP={_address} " : "")}通信部品={(_vendorFolder is null ? "PC に登録済みの物" : _vendorFolder)}");
            var connection = Create(ClsidBaseConnection);
            ComEventsHelper.Combine(connection, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
            var monitor = Create(ClsidHardwareMonitor);
            SetProperty(monitor, "BaseConnection", connection);
            ComEventsHelper.Combine(monitor, IidHardwareMonitorEvents, DispIdKeyStatus, _onKey);
            if (IsNetwork) SetProperty(connection, "BaseIP", _address);
            Invoke(connection, "Open", _mode, target);
            _connection = connection;
            _monitor = monitor;
            _log.Write("Open を呼び出し済み。受信機からの知らせ（BaseOnLine）を待つ");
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

    public void StartMonitoring()
    {
        if (_monitor is null) throw new DeviceException("受信機につながっていません。");
        SetProperty(_monitor, "Enabled", true);
        _log.Write("状態の受け取りを開始（HardwareMonitor.Enabled = true）");
    }

    public void StopMonitoring()
    {
        if (_monitor is null) return;
        SetProperty(_monitor, "Enabled", false);
        _log.Write("状態の受け取りを停止（HardwareMonitor.Enabled = false）");
    }

    private void OnBaseOnLine(int baseId, int baseState)
    {
        _log.Write($"BaseOnLine 受信機番号={baseId} 状態={baseState}");
        // 状態の数字の意味は実機で未確認。0 以外を「つながっている」として扱う。
        ConnectionChanged?.Invoke(baseState != 0, $"受信機 {baseId}番（状態 {baseState}）");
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

    /// <summary>記録に残すために設定の今の値を読む。読めなければ理由を返す（読めないことで受付を止めない）。</summary>
    private static string Read(object target, string name)
    {
        try
        {
            var value = target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, [], System.Globalization.CultureInfo.InvariantCulture);
            return Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? "";
        }
        catch (Exception ex) when (IsVendorFailure(ex))
        {
            var inner = ex is TargetInvocationException { InnerException: { } i } ? i : ex;
            return $"(読めない 0x{inner.HResult:X8})";
        }
    }

    private static void Invoke(object target, string name, params object[] args) =>
        target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args, System.Globalization.CultureInfo.InvariantCulture);

    public void Dispose()
    {
        try
        {
            StopVotingCore();
        }
        catch (DeviceException)
        {
            // 記録には残してある。後片付けは続ける
        }
        if (_monitor is not null)
        {
            ComEventsHelper.Remove(_monitor, IidHardwareMonitorEvents, DispIdKeyStatus, _onKey);
            SetProperty(_monitor, "Enabled", false);
            Marshal.FinalReleaseComObject(_monitor);
            _monitor = null;
        }
        if (_connection is not null)
        {
            ComEventsHelper.Remove(_connection, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
            Invoke(_connection, "Close");
            Marshal.FinalReleaseComObject(_connection);
            _connection = null;
            _log.Write("接続を閉じた");
        }
    }
}

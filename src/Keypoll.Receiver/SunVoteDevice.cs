using System.Runtime.InteropServices;
using System.Reflection;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>
/// SunVote 社の通信部品（PC に登録済みの COM 部品）を通して実機の受信機につなぐ。
/// 部品そのものはこのソフトに含めない。旧ソフトが入っている PC で動く。
/// 注意：実機での動作は未確認。呼び出しの形は部品の定義から読み取ったもの。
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

    private delegate void BaseOnLineHandler(int baseId, int baseState);
    private delegate void KeyStatusHandler(string baseTag, int keyId, int inputStatus, int chargeStatus, double batteryVoltage, int rfIntensity);

    private readonly int _baseId;
    private readonly int _mode;
    private readonly string _address;
    private readonly CommLog _log;
    private readonly string? _vendorFolder;
    private readonly BaseOnLineHandler _onBase;
    private readonly KeyStatusHandler _onKey;
    private object? _connection;
    private object? _monitor;

    /// <param name="vendorFolder">通信部品（SunVote.dll）があるフォルダ。null なら PC に登録済みの部品を使う。</param>
    /// <param name="mode">つなぎ方。旧ソフトの設定ファイルでは 0=シリアル、1=USB、2=ネットワーク。</param>
    /// <param name="address">LAN でつなぐときの受信機のアドレス。</param>
    public SunVoteDevice(int baseId, CommLog log, string? vendorFolder = null, int mode = ReceiverConnection.Usb, string address = "")
    {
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
#pragma warning disable CS0067 // 実機の投票の受け取りを作るまで使わない
    public event Action<KeyPress>? KeyPressed;
#pragma warning restore CS0067

    public void StartVoting(Question question) =>
        throw new DeviceException("実機での投票の受け取りは、まだ作っていません。受信機アプリの「設定」で練習モードにして試してください。");

    public void StopVoting() { }

    public void Connect()
    {
        if (_connection is not null) return;
        try
        {
            // Open の2つ目に渡す値：USB では受信機の番号。LAN では受信機のアドレスを渡してみる（通信部品が受け付ける書き方は未確認）
            var target = IsNetwork ? _address : _baseId.ToString(System.Globalization.CultureInfo.InvariantCulture);
            _log.Write($"接続を開始 受信機番号={_baseId} 接続の種類={ReceiverConnection.Label(_mode)}({_mode}) Open に渡す値={target} 通信部品={(_vendorFolder is null ? "PC に登録済みの物" : _vendorFolder)}");
            var connection = Create(ClsidBaseConnection);
            ComEventsHelper.Combine(connection, IidBaseConnectionEvents, DispIdBaseOnLine, _onBase);
            var monitor = Create(ClsidHardwareMonitor);
            SetProperty(monitor, "BaseConnection", connection);
            ComEventsHelper.Combine(monitor, IidHardwareMonitorEvents, DispIdKeyStatus, _onKey);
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
        catch (Exception ex) when (ex is COMException or TargetInvocationException or MissingMethodException or InvalidCastException
                                       or DllNotFoundException or BadImageFormatException or EntryPointNotFoundException)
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

    private static void Invoke(object target, string name, params object[] args) =>
        target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args, System.Globalization.CultureInfo.InvariantCulture);

    public void Dispose()
    {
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

namespace Keypoll.Core;

/// <summary>受信機との窓口。実機と練習用で同じ形にする。</summary>
public interface IKeypadDevice : IDisposable
{
    /// <summary>画面に出す名前（例：「練習モード」）。</summary>
    string DisplayName { get; }

    /// <summary>電波の強さで「注意」にするしきい値。尺度が分からない機器では null。</summary>
    int? DefaultRfWarnBelow { get; }

    /// <summary>キーパッドの状態が届いた。別スレッドから呼ばれることがある。</summary>
    event Action<KeypadReading>? ReadingReceived;

    /// <summary>接続の状態が変わった。引数は（つながっているか、説明）。</summary>
    event Action<bool, string>? ConnectionChanged;

    /// <summary>受信機につなぐ。失敗したら <see cref="DeviceException"/> を投げる。</summary>
    void Connect();

    /// <summary>キーパッドの状態の受け取りを始める。</summary>
    void StartMonitoring();

    /// <summary>キーパッドの状態の受け取りを止める。</summary>
    void StopMonitoring();
}

/// <summary>機器まわりの失敗。メッセージは画面にそのまま出せる日本語にする。</summary>
public sealed class DeviceException : Exception
{
    public DeviceException(string message, Exception? inner = null) : base(message, inner) { }
}

/// <summary>
/// 練習用の機器。実機なしで画面と進行を確かめるための、架空の応答を返す。
/// </summary>
public sealed class SimulatedDevice : IKeypadDevice
{
    private readonly int _keypadCount;
    private readonly IReadOnlyDictionary<int, (double Volts, int Rf)?> _overrides;
    private readonly TimeSpan _interval;
    private readonly int _batch;
    private Timer? _timer;
    private int _next = 1;
    private readonly object _gate = new();

    /// <param name="keypadCount">応答する台数。</param>
    /// <param name="overrides">番号ごとの上書き。値が null の番号は応答しない。</param>
    /// <param name="interval">応答をまとめて返す間隔。</param>
    /// <param name="batch">1回に返す台数。</param>
    public SimulatedDevice(int keypadCount, IReadOnlyDictionary<int, (double Volts, int Rf)?>? overrides = null,
        TimeSpan? interval = null, int batch = 40)
    {
        if (keypadCount < 1) throw new ArgumentOutOfRangeException(nameof(keypadCount));
        if (batch < 1) throw new ArgumentOutOfRangeException(nameof(batch));
        _keypadCount = keypadCount;
        _overrides = overrides ?? new Dictionary<int, (double, int)?>();
        _interval = interval ?? TimeSpan.FromMilliseconds(120);
        _batch = batch;
    }

    public string DisplayName => "練習モード（架空のデータ）";
    public int? DefaultRfWarnBelow => 25;
    public event Action<KeypadReading>? ReadingReceived;
    public event Action<bool, string>? ConnectionChanged;

    /// <summary>異常の例を含む、練習用の決まった筋書き。</summary>
    public static IReadOnlyDictionary<int, (double Volts, int Rf)?> SampleIssues { get; } =
        new Dictionary<int, (double, int)?>
        {
            [12] = null,
            [94] = null,
            [81] = (1.92, 71),
            [37] = (2.18, 64),
            [58] = (2.82, 14),
            [342] = null,
            [615] = (2.21, 60),
            [688] = (2.79, 12),
            [977] = (1.88, 55),
        };

    public void Connect() => ConnectionChanged?.Invoke(true, "練習モード");

    public void StartMonitoring()
    {
        lock (_gate)
        {
            _next = 1;
            _timer?.Dispose();
            _timer = new Timer(_ => EmitBatch(), null, _interval, _interval);
        }
    }

    public void StopMonitoring()
    {
        lock (_gate)
        {
            _timer?.Dispose();
            _timer = null;
        }
    }

    /// <summary>全台ぶんの応答を一度に返す（テストと画面の撮影用）。</summary>
    public void EmitAll()
    {
        for (var id = 1; id <= _keypadCount; id++)
        {
            Emit(id);
        }
    }

    private void EmitBatch()
    {
        int from, to;
        lock (_gate)
        {
            if (_timer is null || _next > _keypadCount) return;
            from = _next;
            to = Math.Min(_next + _batch - 1, _keypadCount);
            _next = to + 1;
        }
        for (var id = from; id <= to; id++)
        {
            Emit(id);
        }
    }

    private void Emit(int id)
    {
        if (_overrides.TryGetValue(id, out var o))
        {
            if (o is null) return; // 応答しない台
            ReadingReceived?.Invoke(new KeypadReading(id, o.Value.Volts, o.Value.Rf, DateTimeOffset.Now));
            return;
        }
        // 番号から決まる値にして、毎回同じ結果になるようにする
        var volts = 2.62 + (id * 37 % 40) / 100.0;
        var rf = 46 + id * 53 % 48;
        ReadingReceived?.Invoke(new KeypadReading(id, Math.Round(volts, 2), rf, DateTimeOffset.Now));
    }

    public void Dispose() => StopMonitoring();
}

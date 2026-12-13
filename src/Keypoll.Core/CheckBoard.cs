namespace Keypoll.Core;

/// <summary>
/// 全キーパッドの機器チェックの状態を持つ。番号は「最初の番号」から台数ぶん（ふつうは 1 から）。
/// 100台ごとを1ケースとして集計する。
/// </summary>
public sealed class CheckBoard
{
    public const int MaxKeypads = 1000;
    /// <summary>キーパッドの番号の上限。旧ソフトの現場では 1001 番から始まる組がある。</summary>
    public const int MaxKeypadId = 9999;
    public const int CaseSize = 100;

    private readonly object _gate = new();
    private readonly KeypadState[] _states;
    private readonly HashSet<int> _outOfRange = [];
    private Thresholds _thresholds;

    public CheckBoard(int keypadCount, Thresholds thresholds, int firstKeypad = 1)
    {
        if (RangeProblem(firstKeypad, keypadCount) is { } problem)
        {
            throw new ArgumentOutOfRangeException(nameof(firstKeypad), firstKeypad, problem);
        }
        ArgumentNullException.ThrowIfNull(thresholds);
        _thresholds = thresholds;
        FirstKeypad = firstKeypad;
        _states = new KeypadState[keypadCount];
        for (var i = 0; i < keypadCount; i++)
        {
            _states[i] = new KeypadState(firstKeypad + i, Verdict.NotChecked, Cause.None, null);
        }
    }

    /// <summary>最初の番号と台数の組み合わせが使えるかを確かめる。だめなら理由を返す。</summary>
    public static string? RangeProblem(int firstKeypad, int keypadCount)
    {
        if (keypadCount is < 1 or > MaxKeypads) return $"台数は 1 から {MaxKeypads} の間で入れてください。";
        // 足し算にすると、とても大きい番号で桁があふれて負になり、確かめをすり抜ける。引き算で比べる
        if (firstKeypad < 1 || firstKeypad > MaxKeypadId - keypadCount + 1)
            return $"キーパッドの番号は 1 から {MaxKeypadId} の間に収まるようにしてください（最初の番号と台数を確かめてください）。";
        return null;
    }

    /// <summary>いちばん小さいキーパッドの番号。</summary>
    public int FirstKeypad { get; }
    /// <summary>いちばん大きいキーパッドの番号。</summary>
    public int LastKeypad => FirstKeypad + _states.Length - 1;
    /// <summary>その番号が、登録した範囲の中か。</summary>
    public bool Contains(int keyId) => keyId >= FirstKeypad && keyId <= LastKeypad;

    public int KeypadCount => _states.Length;
    public int CaseCount => (KeypadCount + CaseSize - 1) / CaseSize;
    public bool IsChecking { get; private set; }

    /// <summary>登録した台数の外の番号から届いた応答（番号の設定ミスを見つけるため）。</summary>
    public IReadOnlyList<int> OutOfRangeIds
    {
        get { lock (_gate) { return [.. _outOfRange.Order()]; } }
    }

    /// <summary>全台のチェックを始める。全台を「応答待ち」に戻す。</summary>
    public void Begin()
    {
        lock (_gate)
        {
            for (var i = 0; i < _states.Length; i++)
            {
                _states[i] = new KeypadState(FirstKeypad + i, Verdict.Waiting, Cause.None, null);
            }
            _outOfRange.Clear();
            IsChecking = true;
        }
    }

    /// <summary>1ケースだけ「応答待ち」に戻す（チェック中のみ意味がある）。</summary>
    public void ResetCase(int caseIndex)
    {
        lock (_gate)
        {
            var (from, to) = CaseRange(caseIndex);
            for (var id = from; id <= to; id++)
            {
                _states[id - FirstKeypad] = new KeypadState(id, Verdict.Waiting, Cause.None, null);
            }
            IsChecking = true;
        }
    }

    /// <summary>届いた状態を反映する。チェック中でなければ捨てる。</summary>
    /// <returns>反映したら true。</returns>
    public bool Apply(KeypadReading reading)
    {
        ArgumentNullException.ThrowIfNull(reading);
        lock (_gate)
        {
            if (!IsChecking)
            {
                return false;
            }
            if (!Contains(reading.KeyId))
            {
                _outOfRange.Add(reading.KeyId);
                return false;
            }
            var (verdict, cause) = Judge.Evaluate(reading, _thresholds);
            _states[reading.KeyId - FirstKeypad] = new KeypadState(reading.KeyId, verdict, cause, reading);
            return true;
        }
    }

    /// <summary>チェックを終える。応答がなかった台を「使えない（応答なし）」にする。</summary>
    public void End()
    {
        lock (_gate)
        {
            for (var i = 0; i < _states.Length; i++)
            {
                if (_states[i].Verdict == Verdict.Waiting)
                {
                    _states[i] = _states[i] with { Verdict = Verdict.Stop, Cause = Cause.NoResponse };
                }
            }
            IsChecking = false;
        }
    }

    /// <summary>しきい値を変え、応答済みの台を判定し直す。</summary>
    public void SetThresholds(Thresholds thresholds)
    {
        ArgumentNullException.ThrowIfNull(thresholds);
        lock (_gate)
        {
            _thresholds = thresholds;
            for (var i = 0; i < _states.Length; i++)
            {
                if (_states[i].Reading is { } reading)
                {
                    var (verdict, cause) = Judge.Evaluate(reading, thresholds);
                    _states[i] = _states[i] with { Verdict = verdict, Cause = cause };
                }
            }
        }
    }

    public (int From, int To) CaseRange(int caseIndex)
    {
        if (caseIndex < 0 || caseIndex >= CaseCount)
        {
            throw new ArgumentOutOfRangeException(nameof(caseIndex), caseIndex, "そのケースはありません。");
        }
        var from = FirstKeypad + caseIndex * CaseSize;
        return (from, Math.Min(from + CaseSize - 1, LastKeypad));
    }

    public IReadOnlyList<KeypadState> CaseStates(int caseIndex)
    {
        lock (_gate)
        {
            var (from, to) = CaseRange(caseIndex);
            return _states[(from - FirstKeypad)..(to - FirstKeypad + 1)];
        }
    }

    public IReadOnlyList<KeypadState> AllStates()
    {
        lock (_gate) { return [.. _states]; }
    }

    public IReadOnlyList<CaseInfo> Cases()
    {
        lock (_gate)
        {
            var list = new List<CaseInfo>(CaseCount);
            for (var c = 0; c < CaseCount; c++)
            {
                var (from, to) = CaseRange(c);
                var slice = _states.AsSpan(from - FirstKeypad, to - from + 1);
                int stop = 0, warn = 0, waiting = 0;
                foreach (var s in slice)
                {
                    switch (s.Verdict)
                    {
                        case Verdict.Stop: stop++; break;
                        case Verdict.Warn: warn++; break;
                        case Verdict.Waiting: waiting++; break;
                    }
                }
                list.Add(new CaseInfo(c, from, to, stop, warn, waiting));
            }
            return list;
        }
    }

    public BoardSummary Summary()
    {
        lock (_gate)
        {
            int responded = 0, stop = 0, warn = 0, waiting = 0;
            foreach (var s in _states)
            {
                if (s.Reading is not null) responded++;
                switch (s.Verdict)
                {
                    case Verdict.Stop: stop++; break;
                    case Verdict.Warn: warn++; break;
                    case Verdict.Waiting: waiting++; break;
                }
            }
            return new BoardSummary(_states.Length, responded, stop, warn, waiting);
        }
    }
}

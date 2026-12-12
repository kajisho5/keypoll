namespace Keypoll.Core;

/// <summary>
/// 全キーパッドの機器チェックの状態を持つ。番号は 1 から台数まで。
/// 100台ごとを1ケースとして集計する。
/// </summary>
public sealed class CheckBoard
{
    public const int MaxKeypads = 1000;
    public const int CaseSize = 100;

    private readonly object _gate = new();
    private readonly KeypadState[] _states;
    private readonly HashSet<int> _outOfRange = [];
    private Thresholds _thresholds;

    public CheckBoard(int keypadCount, Thresholds thresholds)
    {
        if (keypadCount is < 1 or > MaxKeypads)
        {
            throw new ArgumentOutOfRangeException(nameof(keypadCount), keypadCount, $"台数は 1 から {MaxKeypads} の間にしてください。");
        }
        ArgumentNullException.ThrowIfNull(thresholds);
        _thresholds = thresholds;
        _states = new KeypadState[keypadCount];
        for (var i = 0; i < keypadCount; i++)
        {
            _states[i] = new KeypadState(i + 1, Verdict.NotChecked, Cause.None, null);
        }
    }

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
                _states[i] = new KeypadState(i + 1, Verdict.Waiting, Cause.None, null);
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
                _states[id - 1] = new KeypadState(id, Verdict.Waiting, Cause.None, null);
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
            if (reading.KeyId < 1 || reading.KeyId > _states.Length)
            {
                _outOfRange.Add(reading.KeyId);
                return false;
            }
            var (verdict, cause) = Judge.Evaluate(reading, _thresholds);
            _states[reading.KeyId - 1] = new KeypadState(reading.KeyId, verdict, cause, reading);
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
        var from = caseIndex * CaseSize + 1;
        return (from, Math.Min(from + CaseSize - 1, KeypadCount));
    }

    public IReadOnlyList<KeypadState> CaseStates(int caseIndex)
    {
        lock (_gate)
        {
            var (from, to) = CaseRange(caseIndex);
            return _states[(from - 1)..to];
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
                var slice = _states.AsSpan(from - 1, to - from + 1);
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

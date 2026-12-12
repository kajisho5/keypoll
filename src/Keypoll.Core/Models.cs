namespace Keypoll.Core;

/// <summary>キーパッド1台の判定。</summary>
public enum Verdict
{
    /// <summary>まだ一度もチェックしていない。</summary>
    NotChecked,
    /// <summary>チェック中で、まだ応答が来ていない。</summary>
    Waiting,
    /// <summary>問題なし。</summary>
    Ok,
    /// <summary>注意（電池が少ない、電波が弱い）。</summary>
    Warn,
    /// <summary>使えない（応答なし、電池切れ）。</summary>
    Stop,
}

/// <summary>判定の原因。</summary>
public enum Cause
{
    None,
    NoResponse,
    BatteryEmpty,
    BatteryLow,
    SignalWeak,
}

/// <summary>受信機から届いた、キーパッド1台ぶんの状態。</summary>
/// <param name="KeyId">キーパッド番号。</param>
/// <param name="BatteryVolts">電池の電圧（ボルト）。</param>
/// <param name="RfIntensity">電波の強さ。数字の尺度は受信機が返す値のまま。</param>
/// <param name="At">受け取った時刻。</param>
public sealed record KeypadReading(int KeyId, double BatteryVolts, int RfIntensity, DateTimeOffset At);

/// <summary>判定に使うしきい値。</summary>
public sealed record Thresholds
{
    /// <summary>この電圧を下回ると「注意」。</summary>
    public double BatteryWarnVolts { get; init; } = 2.3;
    /// <summary>この電圧を下回ると「使えない」。</summary>
    public double BatteryStopVolts { get; init; } = 2.0;
    /// <summary>この値を下回ると電波が「注意」。null のときは電波では判定しない。</summary>
    public int? RfWarnBelow { get; init; }
}

/// <summary>キーパッド1台の今の状態。</summary>
public sealed record KeypadState(int KeyId, Verdict Verdict, Cause Cause, KeypadReading? Reading);

/// <summary>ケース（100台ごとのまとまり）の範囲と集計。</summary>
public sealed record CaseInfo(int Index, int From, int To, int StopCount, int WarnCount, int WaitingCount);

/// <summary>全体の集計。</summary>
public sealed record BoardSummary(int Total, int Responded, int StopCount, int WarnCount, int WaitingCount);

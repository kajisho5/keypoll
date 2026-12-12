namespace Keypoll.Core;

/// <summary>届いた状態から判定を決める。</summary>
public static class Judge
{
    public static (Verdict Verdict, Cause Cause) Evaluate(KeypadReading reading, Thresholds thresholds)
    {
        ArgumentNullException.ThrowIfNull(reading);
        ArgumentNullException.ThrowIfNull(thresholds);
        if (thresholds.BatteryStopVolts > thresholds.BatteryWarnVolts)
        {
            throw new ArgumentException("「使えない」の電圧は「注意」の電圧以下にしてください。", nameof(thresholds));
        }

        // 重い順に見る。電池切れは電波より優先する。
        if (reading.BatteryVolts < thresholds.BatteryStopVolts)
        {
            return (Verdict.Stop, Cause.BatteryEmpty);
        }
        if (reading.BatteryVolts < thresholds.BatteryWarnVolts)
        {
            return (Verdict.Warn, Cause.BatteryLow);
        }
        if (thresholds.RfWarnBelow is int rf && reading.RfIntensity < rf)
        {
            return (Verdict.Warn, Cause.SignalWeak);
        }
        return (Verdict.Ok, Cause.None);
    }
}

using System.Globalization;
using System.Text;

namespace Keypoll.Core;

/// <summary>画面と書き出しで使う言葉。</summary>
public static class Texts
{
    public static string VerdictWord(Verdict v) => v switch
    {
        Verdict.NotChecked => "未チェック",
        Verdict.Waiting => "応答待ち",
        Verdict.Ok => "問題なし",
        Verdict.Warn => "注意",
        Verdict.Stop => "使えない",
        _ => throw new ArgumentOutOfRangeException(nameof(v)),
    };

    /// <summary>マスの中に出す短い言葉。</summary>
    public static string CauseShort(Cause c) => c switch
    {
        Cause.None => "",
        Cause.NoResponse => "応答なし",
        Cause.BatteryEmpty => "電池切れ",
        Cause.BatteryLow => "電池 少",
        Cause.SignalWeak => "電波 弱",
        _ => throw new ArgumentOutOfRangeException(nameof(c)),
    };

    /// <summary>原因の説明（数値つき）。</summary>
    public static string CauseDetail(KeypadState s) => s.Cause switch
    {
        Cause.None => "",
        Cause.NoResponse => "応答なし",
        Cause.BatteryEmpty or Cause.BatteryLow => $"電池 {s.Reading!.BatteryVolts.ToString("0.00", CultureInfo.InvariantCulture)}V",
        Cause.SignalWeak => $"電波 弱い（{s.Reading!.RfIntensity}）",
        _ => throw new ArgumentOutOfRangeException(nameof(s)),
    };

    /// <summary>対処の案内。</summary>
    public static string Advice(Cause c) => c switch
    {
        Cause.None => "",
        Cause.NoResponse => "電源を入れ直す。だめなら予備と交換",
        Cause.BatteryEmpty => "電池を交換",
        Cause.BatteryLow => "本番前に電池を交換",
        Cause.SignalWeak => "受信機に近い席へ移す",
        _ => throw new ArgumentOutOfRangeException(nameof(c)),
    };
}

/// <summary>チェック結果の CSV 書き出し。</summary>
public static class CsvExport
{
    /// <param name="firstKeypad">いちばん小さいキーパッドの番号。ケースの区切りは、ここから 100 台ごと。</param>
    public static string Build(IEnumerable<KeypadState> states, Roster? roster = null, int firstKeypad = 1)
    {
        ArgumentNullException.ThrowIfNull(states);
        roster ??= Roster.Empty;
        var sb = new StringBuilder();
        sb.Append("番号,名前,所属,ケース,判定,原因,電池(V),電波,受信時刻\r\n");
        foreach (var s in states)
        {
            var caseFrom = firstKeypad + (s.KeyId - firstKeypad) / CheckBoard.CaseSize * CheckBoard.CaseSize;
            var person = roster.Find(s.KeyId);
            sb.Append(s.KeyId.ToString(CultureInfo.InvariantCulture)).Append(',')
              .Append(Escape(person?.Name ?? "")).Append(',')
              .Append(Escape(person?.Group ?? "")).Append(',')
              .Append(caseFrom).Append('-').Append(caseFrom + CheckBoard.CaseSize - 1).Append(',')
              .Append(Texts.VerdictWord(s.Verdict)).Append(',')
              .Append(Texts.CauseShort(s.Cause)).Append(',')
              .Append(s.Reading?.BatteryVolts.ToString("0.00", CultureInfo.InvariantCulture) ?? "").Append(',')
              .Append(s.Reading?.RfIntensity.ToString(CultureInfo.InvariantCulture) ?? "").Append(',')
              .Append(s.Reading?.At.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) ?? "")
              .Append("\r\n");
        }
        return sb.ToString();
    }

    /// <summary>
    /// 欄を CSV 用に整える。カンマ・引用符・改行があれば引用符で囲む。
    /// 表計算ソフトが式として実行しないよう、式の始まりの記号には前に ' を付ける。
    /// </summary>
    internal static string Escape(string value)
    {
        if (value.Length > 0 && value[0] is '=' or '+' or '-' or '@') value = "'" + value;
        return value.IndexOfAny([',', '"', '\n', '\r']) >= 0 ? "\"" + value.Replace("\"", "\"\"") + "\"" : value;
    }

    /// <summary>Excel でそのまま開けるよう、BOM つき UTF-8 で書く。</summary>
    public static void Write(string path, IEnumerable<KeypadState> states, Roster? roster = null, int firstKeypad = 1)
    {
        File.WriteAllText(path, Build(states, roster, firstKeypad), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
    }
}

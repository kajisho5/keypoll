namespace Keypoll.Core;

/// <summary>
/// 通信部品が知らせてくる「押した内容」を、集計が読める形にそろえる。
/// 実機が送ってくる形は未確認。旧ソフトの設定に「選択肢を 1234 で出すか ABCD で出すか」の切り替えがあるため、
/// 数字でも英字でも読めるようにしてある。届いたままの文字は記録ファイルに残す。
/// </summary>
public static class VendorKeyValue
{
    /// <summary>読めないときは、届いた文字をそのまま返す（集計の側で「読めない入力」として記録される）。</summary>
    public static string Normalize(QuestionKind kind, string? raw)
    {
        var text = (raw ?? "").Trim();
        switch (kind)
        {
            case QuestionKind.SingleChoice:
            case QuestionKind.MultiChoice:
                var buttons = new System.Text.StringBuilder();
                foreach (var c in text)
                {
                    if (c is ' ' or ',' or ';' or '|' or '/') continue; // 複数選んだときの区切り
                    if (char.IsAsciiDigit(c)) buttons.Append(c);
                    else if (char.ToUpperInvariant(c) is >= 'A' and <= 'J')
                    {
                        // A〜I は 1〜9、J は 10番目（キーパッドでは「0」のボタン）
                        var index = char.ToUpperInvariant(c) - 'A' + 1;
                        buttons.Append(index == 10 ? '0' : (char)('0' + index));
                    }
                    else return text;
                }
                return buttons.ToString();
            default:
                return text;
        }
    }
}

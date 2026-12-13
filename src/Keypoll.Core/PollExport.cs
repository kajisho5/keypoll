using System.Globalization;
using System.Text;

namespace Keypoll.Core;

/// <summary>投票の結果の書き出し。CSV（Excel でそのまま開けるよう、BOM つき UTF-8）と、Excel 形式（.xlsx）。</summary>
public static class PollExport
{
    private const string Time = "yyyy-MM-dd HH:mm:ss";

    public static string KindWord(QuestionKind kind) => kind switch
    {
        QuestionKind.SingleChoice => "1つ選ぶ",
        QuestionKind.MultiChoice => "複数選ぶ",
        QuestionKind.Number => "数字入力",
        QuestionKind.Attendance => "出席確認",
        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
    };

    /// <summary>質問ごと・回ごとの集計の表。1行目は見出し、そのあとは1行が1回の受付。CSV と Excel の両方が、この表から作る。</summary>
    public static IReadOnlyList<IReadOnlyList<object?>> SummaryRows(IEnumerable<PollRound> rounds)
    {
        ArgumentNullException.ThrowIfNull(rounds);
        var header = new List<object?> { "質問", "種類", "回", "開始", "締切", "回答した台数", "対象の台数" };
        for (var i = 1; i <= 10; i++) header.Add("選択肢" + i.ToString(CultureInfo.InvariantCulture));
        header.AddRange(["正解した台数", "平均", "最小", "最大", "質問の識別子"]);
        var rows = new List<IReadOnlyList<object?>> { header };
        foreach (var round in rounds)
        {
            var q = round.Question;
            var t = round.Tally();
            var row = new List<object?>
            {
                q.Text, KindWord(q.Kind), round.Round,
                round.OpenedAt?.ToString(Time, CultureInfo.InvariantCulture),
                round.ClosedAt?.ToString(Time, CultureInfo.InvariantCulture) ?? "受付中",
                t.Responded, t.Eligible,
            };
            for (var i = 0; i < 10; i++) row.Add(i < t.ChoiceCounts.Count ? t.ChoiceCounts[i] : null);
            row.AddRange([t.CorrectCount, t.Average, t.Min, t.Max, q.Id]);
            rows.Add(row);
        }
        return rows;
    }

    /// <summary>台ごとの、採用された回答の表。1行目は見出し、そのあとは1行が1台の1回の回答。</summary>
    public static IReadOnlyList<IReadOnlyList<object?>> AnswerRows(IEnumerable<PollRound> rounds, Roster? roster = null)
    {
        ArgumentNullException.ThrowIfNull(rounds);
        roster ??= Roster.Empty;
        var rows = new List<IReadOnlyList<object?>> { new object?[] { "質問", "回", "番号", "名前", "所属", "回答", "受け取った時刻", "質問の識別子" } };
        foreach (var round in rounds)
        {
            foreach (var (keyId, press) in round.EffectiveAnswers().OrderBy(a => a.Key))
            {
                var person = roster.Find(keyId);
                rows.Add(new object?[]
                {
                    round.Question.Text, round.Round, keyId, person?.Name ?? "", person?.Group ?? "",
                    AnswerWord(round.Question.Kind, press.Value), press.At.ToString(Time, CultureInfo.InvariantCulture), round.Question.Id,
                });
            }
        }
        return rows;
    }

    public static string BuildSummary(IEnumerable<PollRound> rounds) => Csv(SummaryRows(rounds));

    public static string BuildAnswers(IEnumerable<PollRound> rounds, Roster? roster = null) => Csv(AnswerRows(rounds, roster));

    private static string Csv(IReadOnlyList<IReadOnlyList<object?>> rows)
    {
        var sb = new StringBuilder();
        foreach (var row in rows)
        {
            for (var i = 0; i < row.Count; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(row[i] switch
                {
                    null => "",
                    string text => CsvExport.Escape(text),
                    int whole => whole.ToString(CultureInfo.InvariantCulture),
                    double number => number.ToString("0.###", CultureInfo.InvariantCulture),
                    _ => throw new InvalidOperationException($"表に入れられない値です：{row[i]}"),
                });
            }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }

    /// <summary>届いた入力を1行にする（届いた順の記録用）。</summary>
    public static string JournalLine(PollRound round, KeyPress press, AcceptResult result) =>
        string.Join(',', press.At.ToString(Time + ".fff", CultureInfo.InvariantCulture), CsvExport.Escape(round.Question.Id),
            round.Round.ToString(CultureInfo.InvariantCulture), press.KeyId.ToString(CultureInfo.InvariantCulture),
            CsvExport.Escape(press.Value), ResultWord(result));

    public const string JournalHeader = "受け取った時刻,質問の識別子,回,番号,届いた内容,扱い";

    public static string ResultWord(AcceptResult result) => result switch
    {
        AcceptResult.Accepted => "受付",
        AcceptResult.Replaced => "答え直し",
        AcceptResult.RejectedClosed => "受付の外",
        AcceptResult.RejectedInvalid => "読めない入力",
        AcceptResult.RejectedUnknownKeypad => "台数の外の番号",
        _ => throw new ArgumentOutOfRangeException(nameof(result)),
    };

    /// <summary>選ぶ質問の「0」は10番目の答え。複数選んだときは番号を空白でつなぐ（例：1 3 10）。</summary>
    private static string AnswerWord(QuestionKind kind, string value)
    {
        var text = value.Trim();
        if (kind == QuestionKind.Attendance) return "出席";
        if (kind is QuestionKind.SingleChoice or QuestionKind.MultiChoice)
            return string.Join(' ', text.Select(c => c == '0' ? "10" : c.ToString()));
        return text;
    }

    public const string SummarySheet = "集計";
    public const string AnswersSheet = "回答";

    /// <summary>名前が .xlsx で終わるなら Excel 形式で書く。</summary>
    public static bool IsXlsx(string path) => string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase);

    /// <summary>集計と、台ごとの回答を、Excel の1つのファイル（シート2枚）に書く。小数は 0.001 の位までにそろえる（CSV と同じ四捨五入）。</summary>
    public static void WriteXlsx(string path, IReadOnlyList<PollRound> rounds, Roster? roster = null) =>
        XlsxWriter.Write(path,
        [
            new XlsxSheet(SummarySheet, Rounded(SummaryRows(rounds))),
            new XlsxSheet(AnswersSheet, AnswerRows(rounds, roster)),
        ]);

    private static IReadOnlyList<IReadOnlyList<object?>> Rounded(IReadOnlyList<IReadOnlyList<object?>> rows) =>
        [.. rows.Select(row => (IReadOnlyList<object?>)[.. row.Select(cell => cell is double number ? Math.Round(number, 3, MidpointRounding.AwayFromZero) : cell)])];

    /// <summary>集計と、台ごとの回答を、2つの CSV ファイルに書く。回答のファイルの場所を返す。</summary>
    public static string Write(string summaryPath, IReadOnlyList<PollRound> rounds, Roster? roster = null)
    {
        var encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);
        var answersPath = AnswersPath(summaryPath);
        File.WriteAllText(summaryPath, BuildSummary(rounds), encoding);
        File.WriteAllText(answersPath, BuildAnswers(rounds, roster), encoding);
        return answersPath;
    }

    public static string AnswersPath(string summaryPath) =>
        Path.Combine(Path.GetDirectoryName(Path.GetFullPath(summaryPath))!, Path.GetFileNameWithoutExtension(summaryPath) + "-回答" + Path.GetExtension(summaryPath));
}

using System.Globalization;
using System.Text;

namespace Keypoll.Core;

/// <summary>投票の結果の CSV 書き出し。Excel でそのまま開けるよう、BOM つき UTF-8 で書く。</summary>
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

    /// <summary>質問ごと・回ごとの集計。1行が1回の受付。</summary>
    public static string BuildSummary(IEnumerable<PollRound> rounds)
    {
        ArgumentNullException.ThrowIfNull(rounds);
        var sb = new StringBuilder();
        sb.Append("質問,種類,回,開始,締切,回答した台数,対象の台数");
        for (var i = 1; i <= 10; i++) sb.Append(",選択肢").Append(i);
        sb.Append(",正解した台数,平均,最小,最大,質問の識別子\r\n");
        foreach (var round in rounds)
        {
            var q = round.Question;
            var t = round.Tally();
            sb.Append(CsvExport.Escape(q.Text)).Append(',')
              .Append(KindWord(q.Kind)).Append(',')
              .Append(round.Round).Append(',')
              .Append(round.OpenedAt?.ToString(Time, CultureInfo.InvariantCulture) ?? "").Append(',')
              .Append(round.ClosedAt?.ToString(Time, CultureInfo.InvariantCulture) ?? "受付中").Append(',')
              .Append(t.Responded).Append(',')
              .Append(t.Eligible);
            for (var i = 0; i < 10; i++) sb.Append(',').Append(i < t.ChoiceCounts.Count ? t.ChoiceCounts[i].ToString(CultureInfo.InvariantCulture) : "");
            sb.Append(',').Append(t.CorrectCount?.ToString(CultureInfo.InvariantCulture) ?? "")
              .Append(',').Append(Number(t.Average))
              .Append(',').Append(Number(t.Min))
              .Append(',').Append(Number(t.Max))
              .Append(',').Append(CsvExport.Escape(q.Id))
              .Append("\r\n");
        }
        return sb.ToString();
    }

    /// <summary>台ごとの、採用された回答。1行が1台の1回の回答。</summary>
    public static string BuildAnswers(IEnumerable<PollRound> rounds, Roster? roster = null)
    {
        ArgumentNullException.ThrowIfNull(rounds);
        roster ??= Roster.Empty;
        var sb = new StringBuilder();
        sb.Append("質問,回,番号,名前,所属,回答,受け取った時刻,質問の識別子\r\n");
        foreach (var round in rounds)
        {
            foreach (var (keyId, press) in round.EffectiveAnswers().OrderBy(a => a.Key))
            {
                var person = roster.Find(keyId);
                sb.Append(CsvExport.Escape(round.Question.Text)).Append(',')
                  .Append(round.Round).Append(',')
                  .Append(keyId).Append(',')
                  .Append(CsvExport.Escape(person?.Name ?? "")).Append(',')
                  .Append(CsvExport.Escape(person?.Group ?? "")).Append(',')
                  .Append(CsvExport.Escape(AnswerWord(round.Question.Kind, press.Value))).Append(',')
                  .Append(press.At.ToString(Time, CultureInfo.InvariantCulture)).Append(',')
                  .Append(CsvExport.Escape(round.Question.Id))
                  .Append("\r\n");
            }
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

    private static string Number(double? value) => value?.ToString("0.###", CultureInfo.InvariantCulture) ?? "";

    /// <summary>集計と、台ごとの回答を、2つのファイルに書く。回答のファイルの場所を返す。</summary>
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

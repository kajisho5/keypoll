using System.Globalization;

namespace Keypoll.Core;

/// <summary>質問の種類。</summary>
public enum QuestionKind
{
    /// <summary>選択肢から1つ選ぶ。</summary>
    SingleChoice,
    /// <summary>選択肢から複数選ぶ。</summary>
    MultiChoice,
    /// <summary>数字を入れる。</summary>
    Number,
    /// <summary>出席確認。どのボタンでも1回押せば出席。</summary>
    Attendance,
}

/// <summary>質問の設定。スライドに埋め込み、受付開始のときに受信機アプリへ渡す。</summary>
public sealed record Question
{
    public required string Id { get; init; }
    public required QuestionKind Kind { get; init; }
    public string Text { get; init; } = "";
    /// <summary>選択肢の数（1〜10）。選択式のときだけ使う。</summary>
    public int ChoiceCount { get; init; }
    /// <summary>複数選択で選べる数の上限。</summary>
    public int MaxSelections { get; init; } = 1;
    /// <summary>正解の選択肢（1始まり）。無ければ空。</summary>
    public IReadOnlyList<int> CorrectChoices { get; init; } = [];
    /// <summary>制限時間（秒）。無ければ null。</summary>
    public int? TimeLimitSeconds { get; init; }

    /// <summary>設定が使えるかを確かめる。だめなら理由を返す。</summary>
    public string? Validate()
    {
        if (string.IsNullOrWhiteSpace(Id)) return "質問の識別子がありません。";
        // 通信で届いた設定は、種類が番号で書いてあったり、欄が null だったりすることがある。ここで断る
        if (!Enum.IsDefined(Kind)) return "知らない種類の質問です。";
        if (Text is null) return "質問文がありません。";
        if (CorrectChoices is null) return "正解の欄が正しくありません。";
        if (Id.Length > 100) return "質問の識別子が長すぎます。";
        if (Text.Length > 500) return "質問文が長すぎます。";
        if (TimeLimitSeconds is <= 0 or > 3600) return "制限時間は 1 秒から 3600 秒の間にしてください。";
        if (Kind is QuestionKind.SingleChoice or QuestionKind.MultiChoice)
        {
            if (ChoiceCount is < 2 or > 10) return "選択肢の数は 2 から 10 の間にしてください。";
            if (CorrectChoices.Any(c => c < 1 || c > ChoiceCount)) return "正解が選択肢の範囲の外にあります。";
            if (CorrectChoices.Distinct().Count() != CorrectChoices.Count) return "正解に同じ選択肢が2回入っています。";
        }
        if (Kind == QuestionKind.SingleChoice && CorrectChoices.Count > 1) return "1つ選ぶ質問の正解は1つにしてください。";
        if (Kind == QuestionKind.MultiChoice)
        {
            if (MaxSelections < 1 || MaxSelections > ChoiceCount) return "選べる数は 1 から選択肢の数までにしてください。";
            if (CorrectChoices.Count > MaxSelections) return "正解の数が、選べる数を超えています。";
        }
        return null;
    }
}

/// <summary>キーパッドから届いた1回の入力。</summary>
/// <param name="KeyId">キーパッド番号。</param>
/// <param name="Value">押した内容（例：「3」「135」「42.5」）。</param>
/// <param name="At">受け取った時刻。</param>
public sealed record KeyPress(int KeyId, string Value, DateTimeOffset At);

public enum AcceptResult
{
    /// <summary>その台の最初の回答として受け付けた。</summary>
    Accepted,
    /// <summary>前の回答を置き換えた。</summary>
    Replaced,
    /// <summary>受付中ではないので受け付けなかった。</summary>
    RejectedClosed,
    /// <summary>入力の形が質問に合わないので受け付けなかった。</summary>
    RejectedInvalid,
    /// <summary>登録した台数の外の番号なので受け付けなかった。</summary>
    RejectedUnknownKeypad,
}

/// <summary>集計結果。</summary>
public sealed record PollTally
{
    public required string QuestionId { get; init; }
    public required int Round { get; init; }
    public required bool IsOpen { get; init; }
    /// <summary>回答した台数。</summary>
    public required int Responded { get; init; }
    /// <summary>対象の台数。</summary>
    public required int Eligible { get; init; }
    /// <summary>選択肢ごとの票数（選択式のとき）。添字 0 が選択肢 1。</summary>
    public IReadOnlyList<int> ChoiceCounts { get; init; } = [];
    /// <summary>正解した台数（正解が設定されているとき）。</summary>
    public int? CorrectCount { get; init; }
    /// <summary>数字入力の平均・最小・最大（回答が1件以上あるとき）。</summary>
    public double? Average { get; init; }
    public double? Min { get; init; }
    public double? Max { get; init; }
    /// <summary>制限時間つきの受付の、残りの秒数（切り上げ）。制限時間が無いとき、締め切ったあとは null。</summary>
    public int? SecondsLeft { get; init; }
}

/// <summary>
/// 1つの質問の、1回ぶんの受付。届いた入力は消さずに全部残し、
/// 集計のときに「台ごとに最後の有効な回答を採用」の決まりを当てる。
/// </summary>
public sealed class PollRound
{
    private readonly object _gate = new();
    private readonly List<(KeyPress Press, bool Valid)> _log = [];
    private readonly Dictionary<int, KeyPress> _effective = [];

    public PollRound(Question question, int round, int keypadCount, int firstKeypad = 1)
    {
        ArgumentNullException.ThrowIfNull(question);
        if (question.Validate() is { } problem) throw new ArgumentException(problem, nameof(question));
        if (round < 1) throw new ArgumentOutOfRangeException(nameof(round));
        if (CheckBoard.RangeProblem(firstKeypad, keypadCount) is { } range) throw new ArgumentOutOfRangeException(nameof(keypadCount), range);
        Question = question;
        Round = round;
        KeypadCount = keypadCount;
        FirstKeypad = firstKeypad;
    }

    /// <summary>いちばん小さいキーパッドの番号（ふつうは 1）。</summary>
    public int FirstKeypad { get; }

    public Question Question { get; }
    public int Round { get; }
    public int KeypadCount { get; }
    public bool IsOpen { get; private set; }
    public DateTimeOffset? OpenedAt { get; private set; }
    public DateTimeOffset? ClosedAt { get; private set; }

    public void Open(DateTimeOffset at)
    {
        lock (_gate)
        {
            if (ClosedAt is not null) throw new InvalidOperationException("締め切った受付は開き直せません。やり直しは新しい回として始めてください。");
            IsOpen = true;
            OpenedAt ??= at;
        }
    }

    public void Close(DateTimeOffset at)
    {
        lock (_gate)
        {
            if (!IsOpen) return;
            IsOpen = false;
            ClosedAt = at;
        }
    }

    public AcceptResult Accept(KeyPress press)
    {
        ArgumentNullException.ThrowIfNull(press);
        lock (_gate)
        {
            if (!IsOpen) return AcceptResult.RejectedClosed;
            if (press.KeyId < FirstKeypad || press.KeyId > FirstKeypad + KeypadCount - 1)
            {
                _log.Add((press, false));
                return AcceptResult.RejectedUnknownKeypad;
            }
            var valid = Parse(press.Value) is not null;
            _log.Add((press, valid));
            if (!valid) return AcceptResult.RejectedInvalid;
            var replaced = _effective.ContainsKey(press.KeyId);
            _effective[press.KeyId] = press;
            return replaced ? AcceptResult.Replaced : AcceptResult.Accepted;
        }
    }

    /// <summary>届いた入力のすべて（無効だったものも含む）。</summary>
    public IReadOnlyList<(KeyPress Press, bool Valid)> Log()
    {
        lock (_gate) { return [.. _log]; }
    }

    /// <summary>台ごとの、採用された回答。</summary>
    public IReadOnlyDictionary<int, KeyPress> EffectiveAnswers()
    {
        lock (_gate) { return new Dictionary<int, KeyPress>(_effective); }
    }

    public PollTally Tally()
    {
        lock (_gate)
        {
            var q = Question;
            var counts = q.Kind is QuestionKind.SingleChoice or QuestionKind.MultiChoice ? new int[q.ChoiceCount] : [];
            int? correct = q.CorrectChoices.Count > 0 ? 0 : null;
            var numbers = new List<double>();
            foreach (var press in _effective.Values)
            {
                var parsed = Parse(press.Value)!;
                foreach (var c in parsed.Choices) counts[c - 1]++;
                if (correct is not null && parsed.Choices.Order().SequenceEqual(q.CorrectChoices.Order())) correct++;
                if (parsed.Number is double n) numbers.Add(n);
            }
            return new PollTally
            {
                QuestionId = q.Id,
                Round = Round,
                IsOpen = IsOpen,
                Responded = _effective.Count,
                Eligible = KeypadCount,
                ChoiceCounts = counts,
                CorrectCount = correct,
                Average = numbers.Count > 0 ? numbers.Average() : null,
                Min = numbers.Count > 0 ? numbers.Min() : null,
                Max = numbers.Count > 0 ? numbers.Max() : null,
            };
        }
    }

    private sealed record Parsed(IReadOnlyList<int> Choices, double? Number);

    /// <summary>入力を質問の種類に合わせて読む。合わなければ null。</summary>
    private Parsed? Parse(string value)
    {
        var text = value.Trim();
        switch (Question.Kind)
        {
            case QuestionKind.Attendance:
                return new Parsed([], null);
            case QuestionKind.Number:
                return double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var n) && double.IsFinite(n)
                    ? new Parsed([], n) : null;
            case QuestionKind.SingleChoice:
            case QuestionKind.MultiChoice:
                if (text.Length == 0 || !text.All(char.IsAsciiDigit)) return null;
                // キーパッドの「0」は10番目の選択肢として扱う
                var choices = text.Select(ch => ch == '0' ? 10 : ch - '0').ToList();
                if (choices.Any(c => c > Question.ChoiceCount)) return null;
                if (choices.Distinct().Count() != choices.Count) return null;
                var limit = Question.Kind == QuestionKind.SingleChoice ? 1 : Question.MaxSelections;
                return choices.Count <= limit ? new Parsed(choices, null) : null;
            default:
                throw new InvalidOperationException($"知らない質問の種類です: {Question.Kind}");
        }
    }
}

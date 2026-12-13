#nullable disable
using System.Globalization;
using System.Text;

namespace Keypoll.PowerPointAddIn
{
    internal enum SpecKind
    {
        SingleChoice = 0,
        MultiChoice = 1,
        Number = 2,
        Attendance = 3,
    }

    /// <summary>
    /// スライドのタグに入れる質問の設定。
    /// 受信機アプリ（Keypoll.Core）の型は参照できないので、同じ決まりをここに書いてある。
    /// 食い違いはテスト（AddInSharedTests）で見つける。
    /// </summary>
    internal sealed class QuestionSpec
    {
        public const string TagId = "KEYPOLL_ID";
        public const string TagKind = "KEYPOLL_KIND";
        public const string TagChoices = "KEYPOLL_CHOICES";
        public const string TagMax = "KEYPOLL_MAX";
        /// <summary>正解の答えの番号（1 から）。無ければ 0 か、タグ無し。1つ選ぶ質問だけ。</summary>
        public const string TagCorrect = "KEYPOLL_CORRECT";
        /// <summary>制限時間（秒）。無ければ 0 か、タグ無し。</summary>
        public const string TagTime = "KEYPOLL_TIME";
        /// <summary>残り時間の表示に付ける印（値は 1）。</summary>
        public const string TagTimer = "KEYPOLL_TIMER";
        /// <summary>結果スライドに付ける。値は元の質問の識別子。</summary>
        public const string TagResultOf = "KEYPOLL_RESULT_OF";
        /// <summary>アドインが描いた図形に付ける。描き直すときに、この印の図形だけを消す。</summary>
        public const string TagDrawn = "KEYPOLL_DRAWN";
        /// <summary>
        /// 質問スライドに「ボタンで受付開始、もう一度ボタンで結果表示」の段取りを入れてある印（値は 1）。
        /// 段取りの目印の図形にも同じ名前で付ける（値は start か show）。
        /// </summary>
        public const string TagStep = "KEYPOLL_STEP";
        /// <summary>スライドのタグ KEYPOLL_STEP の値：スペースキーで進める質問（バージョン 0.14.0 から）。目印の図形は無い。</summary>
        public const string StepByKey = "key";
        public const string StepStart = "start";
        public const string StepClose = "close";
        public const string StepShow = "show";
        /// <summary>結果スライドの、棒のデザインの番号。質問スライドの上に結果を出すときは、質問スライドにも付ける。</summary>
        public const string TagStyle = "KEYPOLL_STYLE";
        /// <summary>棒の図形に付ける、何番目の答えの棒かの印（1 から）。</summary>
        public const string TagBar = "KEYPOLL_BAR";
        /// <summary>結果スライドの、利用者が変えた棒の色。後ろに答えの番号を付ける（例：KEYPOLL_COLOR_2）。</summary>
        public const string TagColorPrefix = "KEYPOLL_COLOR_";

        public const int MinChoices = 2;
        public const int MaxChoices = 10;
        public const int DefaultChoices = 4;
        /// <summary>受信機アプリへ送る質問文（結果の書き出しに載る）の長さの上限。</summary>
        public const int MaxTextLength = 200;

        /// <summary>受信機アプリとの通信とタグで使う、種類の言葉。並びは <see cref="SpecKind"/> と同じ。</summary>
        private static readonly string[] KindWords = { "singleChoice", "multiChoice", "number", "attendance" };

        /// <summary>画面に出す、種類の名前。並びは <see cref="SpecKind"/> と同じ。</summary>
        public static readonly string[] KindLabels = { "1つ選ぶ", "複数選ぶ", "数字入力", "出席確認" };

        public string Id { get; private set; }
        public SpecKind Kind { get; private set; }
        /// <summary>選択肢の数。選択式でないときは 0。</summary>
        public int Choices { get; private set; }
        /// <summary>選べる数の上限。1つ選ぶ質問は 1、複数選ぶ質問は選択肢の数まで。</summary>
        public int Max { get; private set; }

        /// <summary>正解の答えの番号（1 から）。無ければ 0。</summary>
        public int Correct { get; private set; }
        /// <summary>制限時間（秒）。無ければ 0。</summary>
        public int TimeLimit { get; private set; }

        /// <summary>選べる制限時間（秒）。0 は「なし」。受信機アプリが受け付けるのは 1〜3600 秒。</summary>
        public static readonly int[] TimeLimits = { 0, 10, 15, 20, 30, 45, 60, 90, 120, 180 };

        /// <summary>
        /// バックアップ（見るだけ）の PC から見て、受付が閉じたのは制限時間が来たためか（メイン PC が締切を押したのではなく）。
        /// 受信機アプリの返事には閉じた理由が無いので、受付中に見た残りの秒数から決めた「時間が来る時刻」で見分ける。
        /// 残りの秒数は切り上げなので、本当の時刻はそれより 1 秒まで早い。その分だけ早めに「時間が来た」とみなす
        /// （時間が来る直前の 1 秒にメイン PC が締切を押したときは、見分けられない）。
        /// </summary>
        /// <param name="due">受付中に見た残りの秒数から決めた、時間が来る時刻。受付中を一度も見ていなければ null。</param>
        public static bool ClosedByTimeLimit(System.DateTime? due, System.DateTime now) =>
            due.HasValue && now >= due.Value.AddSeconds(-1);

        public static string TimeLimitLabel(int seconds) =>
            seconds == 0 ? "なし" : seconds.ToString(CultureInfo.InvariantCulture) + " 秒";

        public static string WordOf(SpecKind kind) => KindWords[(int)kind];

        public bool HasChoices => Kind == SpecKind.SingleChoice || Kind == SpecKind.MultiChoice;
        public string KindWord => KindWords[(int)Kind];

        public static bool KindHasChoices(SpecKind kind) => kind == SpecKind.SingleChoice || kind == SpecKind.MultiChoice;

        /// <summary>リボンで選んだ内容から設定を作る。複数選ぶ質問は、選択肢の数まで選べる設定にする。</summary>
        /// <param name="correct">正解の番号。1つ選ぶ質問で、選択肢の範囲にあるときだけ使う。</param>
        /// <param name="timeLimit">制限時間（秒）。<see cref="TimeLimits"/> に無い値は「なし」にする。</param>
        public static QuestionSpec Create(string id, SpecKind kind, int choices, int correct = 0, int timeLimit = 0)
        {
            if (System.Array.IndexOf(TimeLimits, timeLimit) < 0) timeLimit = 0;
            if (!KindHasChoices(kind)) return new QuestionSpec { Id = id, Kind = kind, Choices = 0, Max = 1, TimeLimit = timeLimit };
            if (choices < MinChoices) choices = MinChoices;
            if (choices > MaxChoices) choices = MaxChoices;
            if (kind != SpecKind.SingleChoice || correct < 1 || correct > choices) correct = 0;
            return new QuestionSpec { Id = id, Kind = kind, Choices = choices, Max = kind == SpecKind.MultiChoice ? choices : 1, Correct = correct, TimeLimit = timeLimit };
        }

        /// <summary>
        /// スライドのタグから設定を読む。識別子が空なら質問ではない（null を返し、problem も null）。
        /// 識別子はあるのに中身が読めないときは null を返し、problem に理由を入れる。
        /// </summary>
        public static QuestionSpec FromTags(string id, string kind, string choices, string max, out string problem) =>
            FromTags(id, kind, choices, max, null, null, out problem);

        /// <param name="correct">正解のタグ。空なら「なし」。</param>
        /// <param name="time">制限時間のタグ。空なら「なし」。</param>
        public static QuestionSpec FromTags(string id, string kind, string choices, string max, string correct, string time, out string problem)
        {
            problem = null;
            if (string.IsNullOrWhiteSpace(id)) return null;
            var seconds = 0;
            if (!string.IsNullOrEmpty(time)
                && (!int.TryParse(time, NumberStyles.None, CultureInfo.InvariantCulture, out seconds) || seconds > 3600))
            {
                problem = "このスライドの質問の設定が読めません（制限時間）。「このスライドを質問にする」で設定し直してください。";
                return null;
            }
            var kindIndex = System.Array.IndexOf(KindWords, kind ?? "");
            if (kindIndex < 0)
            {
                problem = "このスライドの質問の設定が読めません（種類）。「このスライドを質問にする」で設定し直してください。";
                return null;
            }
            var specKind = (SpecKind)kindIndex;
            if (!KindHasChoices(specKind)) return new QuestionSpec { Id = id, Kind = specKind, Choices = 0, Max = 1, TimeLimit = seconds };
            if (!int.TryParse(choices, NumberStyles.None, CultureInfo.InvariantCulture, out var count) || count < MinChoices || count > MaxChoices)
            {
                problem = "このスライドの質問の設定が読めません（選択肢の数）。「このスライドを質問にする」で設定し直してください。";
                return null;
            }
            var limit = 1;
            if (specKind == SpecKind.MultiChoice
                && (!int.TryParse(max, NumberStyles.None, CultureInfo.InvariantCulture, out limit) || limit < 1 || limit > count))
            {
                problem = "このスライドの質問の設定が読めません（選べる数）。「このスライドを質問にする」で設定し直してください。";
                return null;
            }
            var answer = 0;
            if (!string.IsNullOrEmpty(correct)
                && (!int.TryParse(correct, NumberStyles.None, CultureInfo.InvariantCulture, out answer) || answer > count
                    || (answer > 0 && specKind != SpecKind.SingleChoice)))
            {
                problem = "このスライドの質問の設定が読めません（正解）。「このスライドを質問にする」で設定し直してください。";
                return null;
            }
            return new QuestionSpec { Id = id, Kind = specKind, Choices = count, Max = limit, Correct = answer, TimeLimit = seconds };
        }

        /// <summary>画面に出す短い説明（例：「1つ選ぶ・4択・正解 2・30 秒」）。</summary>
        public string Describe()
        {
            var text = HasChoices ? KindLabels[(int)Kind] + "・" + Choices.ToString(CultureInfo.InvariantCulture) + "択" : KindLabels[(int)Kind];
            if (Correct > 0) text += "・正解 " + Correct.ToString(CultureInfo.InvariantCulture);
            if (TimeLimit > 0) text += "・" + TimeLimitLabel(TimeLimit);
            return text;
        }

        /// <summary>受信機アプリへ送る「受付開始」の1行。join が true なら、同じ質問がもう受付中のときはやり直さない。</summary>
        public string ToStartJson(bool join = false, string text = null)
        {
            var json = new StringBuilder(160);
            json.Append("{\"type\":\"start\",\"question\":{\"id\":").Append(Quote(Id));
            json.Append(",\"kind\":").Append(Quote(KindWord));
            json.Append(",\"choiceCount\":").Append(Choices.ToString(CultureInfo.InvariantCulture));
            json.Append(",\"maxSelections\":").Append(Max.ToString(CultureInfo.InvariantCulture));
            if (Correct > 0) json.Append(",\"correctChoices\":[").Append(Correct.ToString(CultureInfo.InvariantCulture)).Append(']');
            if (TimeLimit > 0) json.Append(",\"timeLimitSeconds\":").Append(TimeLimit.ToString(CultureInfo.InvariantCulture));
            if (!string.IsNullOrEmpty(text))
                json.Append(",\"text\":").Append(Quote(text.Length > MaxTextLength ? text.Substring(0, MaxTextLength) : text));
            json.Append('}');
            if (join) json.Append(",\"join\":true");
            json.Append('}');
            return json.ToString();
        }

        public const string StatusJson = "{\"type\":\"status\"}";
        public const string CloseJson = "{\"type\":\"close\"}";
        /// <summary>受信機アプリに「全台をチェック」を始めさせる。</summary>
        public const string CheckJson = "{\"type\":\"check\"}";

        /// <summary>タブに出す、機器チェックのまとめの1行。</summary>
        public static string CheckLine(bool known, bool checking, bool done, int total, int responded, int stop, int warn)
        {
            if (!known) return "";
            var counts = responded.ToString(CultureInfo.InvariantCulture) + " / " + total.ToString(CultureInfo.InvariantCulture) + " 台";
            var issues = "　使えない " + stop.ToString(CultureInfo.InvariantCulture) + "　注意 " + warn.ToString(CultureInfo.InvariantCulture);
            if (checking) return "機器チェック中：応答 " + counts + issues;
            if (!done) return "機器チェック：まだしていません";
            return "機器チェック済み：応答 " + counts + issues;
        }
        public const string TallyJson = "{\"type\":\"tally\"}";

        /// <summary>質問を名指しした「締切」。今は別の質問を受け付けているなら、何も閉じずにその質問の集計だけが返る。</summary>
        public static string CloseJsonFor(string questionId) => "{\"type\":\"close\",\"questionId\":" + Quote(questionId) + "}";

        /// <summary>質問を名指しした「集計」。</summary>
        public static string TallyJsonFor(string questionId) => "{\"type\":\"tally\",\"questionId\":" + Quote(questionId) + "}";

        /// <summary>JSON の文字列にする。タグは利用者が書き換えられるので、どんな文字が来ても壊れない形にする。</summary>
        internal static string Quote(string text)
        {
            var quoted = new StringBuilder(text.Length + 2);
            quoted.Append('"');
            foreach (var ch in text)
            {
                if (ch == '"') quoted.Append("\\\"");
                else if (ch == '\\') quoted.Append("\\\\");
                else if (ch < 0x20 || ch == 0x7F || ch == 0x2028 || ch == 0x2029)
                    quoted.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                else quoted.Append(ch);
            }
            quoted.Append('"');
            return quoted.ToString();
        }
    }
}

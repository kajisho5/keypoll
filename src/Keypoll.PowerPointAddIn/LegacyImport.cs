#nullable disable
using System;
using System.Globalization;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// 旧ソフト（PowerCom Elite）で作った質問スライドの設定を、keypoll の設定に読み替える。
    /// 旧ソフトは、質問の設定をスライドのタグ（と、図形 powercom_poller のタグ）に持っている。
    /// 読み方は、旧ソフトに付いてくるサンプルのパワポと、旧ソフトのプログラムで確かめた。
    /// 選択肢の数はタグに直には無く、POINT（答えごとの点数。先頭に1つ余分がある）の数から分かる。
    /// ただし、答えを減らしたあとも POINT が前の数のまま残っているスライドがある（利用者の本番のファイルで確かめた）。
    /// そのため、スライドに番号つきで並んだ答えの行があれば、その数を優先する（<see cref="FitToAnswerLines"/>）。
    /// </summary>
    internal sealed class LegacyQuestion
    {
        public const string TagAnswerType = "ANSWERTYPE";
        public const string TagPoint = "POINT";
        public const string TagElectNum = "ELECTNUM";
        public const string TagCorrectItem = "CORRECTITEM";
        public const string TagUseTimer = "ISUSETIMER";
        public const string TagCountdown = "COUNTDOWN";
        /// <summary>旧ソフトが置いたグラフと、残り時間の図形の名前。</summary>
        public const string PollerShape = "powercom_poller";
        public const string CountdownShape = "powercom_countdown";
        /// <summary>取り込みのときに隠した旧ソフトの図形に付ける印（値は 1）。</summary>
        public const string TagHidden = "KEYPOLL_HIDDEN";

        public SpecKind Kind;
        public int Choices;
        public int Max = 1;
        public int Correct;
        public int TimeLimit;
        /// <summary>旧ソフトと同じにはならない点。無ければ null。</summary>
        public string Note;

        /// <summary>
        /// 旧ソフトのタグを読む。旧ソフトの質問でなければ null（skip も null）。
        /// 旧ソフトの質問だが取り込めないときは null を返し、skip に理由を入れる。
        /// </summary>
        /// <param name="tag">タグの名前から値を返す。無ければ空。</param>
        public static LegacyQuestion Read(Func<string, string> tag, out string skip)
        {
            skip = null;
            var typeText = (tag(TagAnswerType) ?? "").Trim();
            if (typeText.Length == 0) return null;
            if (!int.TryParse(typeText, NumberStyles.None, CultureInfo.InvariantCulture, out var type))
            {
                skip = "質問の種類が読めません";
                return null;
            }

            var question = new LegacyQuestion { TimeLimit = ReadTimeLimit(tag) };
            // 10 は数字を入れて年代などの区分に分ける質問、11 は数字を入れる質問
            if (type == 10 || type == 11)
            {
                question.Kind = SpecKind.Number;
                question.Note = type == 10
                    ? "数字入力として取り込みました。区分ごとの棒は出ません（結果スライドに平均・最小・最大が出ます）"
                    : "数字入力として取り込みました。正解の判定はありません";
                return question;
            }
            // 0〜7 は1つ選ぶ質問（英字、数字、はい・いいえ、など）、9 は複数選ぶ質問
            if (!(type >= 0 && type <= 7) && type != 9)
            {
                skip = "この種類の質問（旧ソフトの種類 " + type.ToString(CultureInfo.InvariantCulture) + "）には、まだ対応していません";
                return null;
            }

            var points = (tag(TagPoint) ?? "").Split('~');
            var choices = points.Length - 1;
            if ((tag(TagPoint) ?? "").Length == 0 || choices < QuestionSpec.MinChoices || choices > QuestionSpec.MaxChoices)
            {
                skip = "選択肢の数が読めません";
                return null;
            }
            question.Choices = choices;
            if (type == 9)
            {
                question.Kind = SpecKind.MultiChoice;
                question.Max = int.TryParse((tag(TagElectNum) ?? "").Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var limit) && limit >= 1 && limit <= choices
                    ? limit : choices;
                if ((tag(TagCorrectItem) ?? "").Trim().Length > 0) question.Note = "複数選ぶ質問の正解には、まだ対応していません";
                return question;
            }

            question.Kind = SpecKind.SingleChoice;
            var correct = (tag(TagCorrectItem) ?? "").Trim().Trim('~');
            if (correct.Length > 0)
            {
                if (int.TryParse(correct, NumberStyles.None, CultureInfo.InvariantCulture, out var answer) && answer >= 1 && answer <= choices)
                    question.Correct = answer;
                else question.Note = "正解（" + correct + "）は取り込めませんでした。タブの「正解」で選び直してください";
            }
            return question;
        }

        /// <summary>
        /// スライドに番号つきの箇条書きで並んでいる答えの行の数に、選択肢の数を合わせる。
        /// 旧ソフトの設定と食い違うときは、見えている答えの数を使い、そのことを Note に書く。
        /// 番号つきの行が無い（0）か、選択肢の数として使えない数のときは、何も変えない。
        /// </summary>
        public void FitToAnswerLines(int numberedLines)
        {
            if (Kind != SpecKind.SingleChoice && Kind != SpecKind.MultiChoice) return;
            if (numberedLines == Choices || numberedLines < QuestionSpec.MinChoices || numberedLines > QuestionSpec.MaxChoices) return;
            var text = "選択肢の数は、旧ソフトの設定では " + Choices.ToString(CultureInfo.InvariantCulture)
                + " でしたが、スライドの答えが " + numberedLines.ToString(CultureInfo.InvariantCulture)
                + " 行なので " + numberedLines.ToString(CultureInfo.InvariantCulture) + " にしました";
            Choices = numberedLines;
            if (Max > Choices) Max = Choices;
            if (Correct > Choices)
            {
                text += "。正解（" + Correct.ToString(CultureInfo.InvariantCulture) + "）は答えの数より大きいため、取り込めませんでした";
                Correct = 0;
            }
            Note = Note == null ? text : Note + "。" + text;
        }

        /// <summary>旧ソフトでタイマーを使う設定のときだけ、その秒数。使わない設定、読めない値は 0（なし）。</summary>
        private static int ReadTimeLimit(Func<string, string> tag)
        {
            if (!string.Equals((tag(TagUseTimer) ?? "").Trim(), "true", StringComparison.OrdinalIgnoreCase)) return 0;
            return int.TryParse((tag(TagCountdown) ?? "").Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var seconds) && seconds >= 1 && seconds <= 3600
                ? seconds : 0;
        }
    }
}

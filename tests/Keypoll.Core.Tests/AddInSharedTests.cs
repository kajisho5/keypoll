using System.Reflection;
using System.Xml.Linq;
using Keypoll.Core;
using Keypoll.PowerPointAddIn;

namespace Keypoll.Core.Tests;

/// <summary>
/// アドインは受信機アプリの型を参照できないので、同じ決まりを2か所に書いている。
/// ここで、アドインが作る通信を受信機アプリ側の窓口に通して、食い違いが無いことを確かめる。
/// </summary>
public class AddInLinkTests
{
    private static (LinkServer Server, PollHost Host) NewHost(int keypads = 10)
    {
        var host = new PollHost(() => keypads, () => true);
        return (new LinkServer(host.Handle), host);
    }

    [Theory]
    [InlineData((int)SpecKind.SingleChoice, 4, QuestionKind.SingleChoice, 4, 1)]
    [InlineData((int)SpecKind.MultiChoice, 6, QuestionKind.MultiChoice, 6, 6)]
    [InlineData((int)SpecKind.Number, 4, QuestionKind.Number, 0, 1)]
    [InlineData((int)SpecKind.Attendance, 4, QuestionKind.Attendance, 0, 1)]
    public void アドインの受付開始を受信機アプリが同じ内容で受け取る(int kind, int choices, QuestionKind expectedKind, int expectedChoices, int expectedMax)
    {
        var (server, host) = NewHost();
        var spec = QuestionSpec.Create("q-1", (SpecKind)kind, choices);

        var response = server.Handle(spec.ToStartJson());

        Assert.True(response.Ok, response.Error);
        var question = Assert.Single(host.History()).Question;
        Assert.Equal("q-1", question.Id);
        Assert.Equal(expectedKind, question.Kind);
        Assert.Equal(expectedChoices, question.ChoiceCount);
        Assert.Equal(expectedMax, question.MaxSelections);
    }

    [Fact]
    public void 正解と制限時間も_受信機アプリが同じ内容で受け取る()
    {
        var (server, host) = NewHost();
        var spec = QuestionSpec.Create("q-1", SpecKind.SingleChoice, 4, correct: 2, timeLimit: 30);
        Assert.Equal("1つ選ぶ・4択・正解 2・30 秒", spec.Describe());

        var response = server.Handle(spec.ToStartJson(false, "好きな季節は？"));

        Assert.True(response.Ok, response.Error);
        var question = Assert.Single(host.History()).Question;
        Assert.Equal([2], question.CorrectChoices);
        Assert.Equal(30, question.TimeLimitSeconds);
        Assert.Equal(30, response.Tally!.SecondsLeft);
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));
        host.Submit(new KeyPress(2, "3", DateTimeOffset.Now));
        Assert.Equal(1, server.Handle(QuestionSpec.TallyJson).Tally!.CorrectCount);

        // タグに書いて読み戻しても同じ
        var read = QuestionSpec.FromTags("q-1", spec.KindWord, "4", "1", "2", "30", out var problem);
        Assert.Null(problem);
        Assert.Equal(spec.ToStartJson(), read!.ToStartJson());
        // 前のバージョンで作ったスライド（タグが無い）と「なし」（0）は、正解も制限時間も無い
        Assert.Equal(0, QuestionSpec.FromTags("q-1", spec.KindWord, "4", "1", "", "", out _)!.Correct);
        Assert.DoesNotContain("correctChoices", QuestionSpec.FromTags("q-1", spec.KindWord, "4", "1", "0", "0", out _)!.ToStartJson());
        Assert.DoesNotContain("timeLimitSeconds", QuestionSpec.Create("q-1", SpecKind.Number, 0).ToStartJson());
    }

    [Theory]
    [InlineData((int)SpecKind.MultiChoice, 4, 2, 30, 0, 30)]   // 正解は、1つ選ぶ質問だけ
    [InlineData((int)SpecKind.SingleChoice, 4, 5, 30, 0, 30)]  // 選択肢の外
    [InlineData((int)SpecKind.SingleChoice, 4, 4, 7, 4, 0)]    // 選べない秒数
    [InlineData((int)SpecKind.Attendance, 0, 1, 60, 0, 60)]
    public void 使えない正解と制限時間は_なしにする(int kind, int choices, int correct, int time, int expectedCorrect, int expectedTime)
    {
        var (server, _) = NewHost();
        var spec = QuestionSpec.Create("q-1", (SpecKind)kind, choices, correct, time);
        Assert.Equal(expectedCorrect, spec.Correct);
        Assert.Equal(expectedTime, spec.TimeLimit);
        Assert.True(server.Handle(spec.ToStartJson()).Ok);
    }

    [Theory]
    [InlineData("singleChoice", "4", "1", "5", "")]   // 正解が選択肢の外
    [InlineData("singleChoice", "4", "1", "x", "")]
    [InlineData("multiChoice", "4", "2", "1", "")]    // 複数選ぶ質問に正解
    [InlineData("singleChoice", "4", "1", "", "-5")]
    [InlineData("number", "0", "1", "", "99999")]
    public void 読めない正解と制限時間のタグは_理由を返す(string kind, string choices, string max, string correct, string time)
    {
        Assert.Null(QuestionSpec.FromTags("q-1", kind, choices, max, correct, time, out var problem));
        Assert.Contains("設定し直してください", problem);
    }

    [Fact]
    public void 選べる制限時間は_どれも受信機アプリが受け付ける()
    {
        Assert.Equal(0, QuestionSpec.TimeLimits[0]);
        Assert.All(QuestionSpec.TimeLimits.Skip(1), seconds =>
            Assert.Null(new Question { Id = "q", Kind = QuestionKind.Attendance, TimeLimitSeconds = seconds }.Validate()));
        Assert.Equal(["なし", "10 秒"], QuestionSpec.TimeLimits.Take(2).Select(QuestionSpec.TimeLimitLabel));
    }

    [Fact]
    public void 正解の行には印を付け_その分だけ棒を短くする()
    {
        var lines = Enumerable.Range(0, 3).Select(i => new AnswerLine(100f, 200f + 60f * i, 28.8f, 24f)).ToList();
        var plain = BarLayout.InPlace(lines, 880f, [40, 40, 20], 100, false);
        var marked = BarLayout.InPlace(lines, 880f, [40, 40, 20], 100, false, 2);

        Assert.Equal(["40%", "40%　正解", "20%"], marked.Select(r => r.PercentText));
        Assert.Equal([false, true, false], marked.Select(r => r.Correct));
        Assert.True(marked[0].Bar.Width < plain[0].Bar.Width);
        Assert.Equal(marked[0].Bar.Width, marked[1].Bar.Width); // 同じ票数なら、印のある行も同じ長さ
        Assert.All(marked, r => Assert.True(r.PercentBox.Right <= 880.01f));
        Assert.All(plain, r => Assert.False(r.Correct));

        var slide = BarLayout.Build(960f, 540f, [1, 3], 4, null, false, 1);
        Assert.Equal(["25%　正解", "75%"], slide.Select(r => r.PercentText));
        Assert.All(slide, r => Assert.True(r.PercentBox.Right <= BarLayout.ChartArea(960f, 540f).Right + 0.01f));
        Assert.Equal("–%　正解", BarLayout.Build(960f, 540f, BarLayout.Sample(2), 0, null, true, 1)[0].PercentText);
    }

    [Theory]
    [InlineData(@"C:\tools\keypoll\keypoll.exe", true)]
    [InlineData("  C:\\tools\\keypoll\\KEYPOLL.EXE\r\n", true)]
    [InlineData(@"C:\tools\keypoll\other.exe", false)] // keypoll.exe 以外は起動しない
    [InlineData("keypoll.exe", false)]                    // 場所が分からない書き方
    [InlineData("", false)]
    public void 受信機アプリの場所は_keypollの実行ファイルだけを受け付ける(string text, bool ok)
    {
        if (!OperatingSystem.IsWindows()) text = text.Replace(@"C:\", "/").Replace('\\', '/');
        Assert.Equal(ok, ReceiverLauncher.Parse(text) != null);
        Assert.Equal(AddInRegistration.ReceiverPathFileName, ReceiverLauncher.PathFileName);
    }

    private static LegacyQuestion? Legacy(out string? skip, params (string Name, string Value)[] tags) =>
        LegacyQuestion.Read(name => tags.FirstOrDefault(t => t.Name == name).Value ?? "", out skip);

    [Fact]
    public void 旧ソフトの質問の設定を読み替える()
    {
        // 値は、旧ソフトに付いてくるサンプルのパワポに入っている物と同じ形
        var single = Legacy(out var skip, ("ANSWERTYPE", "1"), ("ELECTNUM", "1"), ("POINT", "~10~0~0~0~0"), ("CORRECTITEM", "1"), ("ISUSETIMER", "False"), ("COUNTDOWN", "10"))!;
        Assert.Null(skip);
        Assert.Equal((SpecKind.SingleChoice, 5, 1, 1, 0), (single.Kind, single.Choices, single.Max, single.Correct, single.TimeLimit));
        Assert.Null(single.Note);

        var yesNo = Legacy(out _, ("ANSWERTYPE", "1"), ("POINT", "0~0~0"), ("ISUSETIMER", "True"), ("COUNTDOWN", "25"))!;
        Assert.Equal((SpecKind.SingleChoice, 2, 0, 25), (yesNo.Kind, yesNo.Choices, yesNo.Correct, yesNo.TimeLimit));

        var multi = Legacy(out _, ("ANSWERTYPE", "9"), ("ELECTNUM", "10"), ("POINT", "0~0~0~0~0~0~0~0~0~0~0"))!;
        Assert.Equal((SpecKind.MultiChoice, 10, 10), (multi.Kind, multi.Choices, multi.Max));
        Assert.Equal(3, Legacy(out _, ("ANSWERTYPE", "9"), ("ELECTNUM", "3"), ("POINT", "0~0~0~0~0~0"))!.Max);
        Assert.Equal(5, Legacy(out _, ("ANSWERTYPE", "9"), ("ELECTNUM", "99"), ("POINT", "0~0~0~0~0~0"))!.Max); // 選択肢より多い指定は、選択肢の数まで

        var range = Legacy(out _, ("ANSWERTYPE", "10"), ("POINT", "0~0~0~0~0~0~0~0"), ("RANGEFROM", "20~30"))!;
        Assert.Equal(SpecKind.Number, range.Kind);
        Assert.Contains("区分ごとの棒は出ません", range.Note);

        // 読み替えた物は、そのまま keypoll のタグとして読める
        var spec = QuestionSpec.FromTags("q-1", QuestionSpec.WordOf(single.Kind), "5", "1", "1", "0", out var problem);
        Assert.Null(problem);
        Assert.Equal("1つ選ぶ・5択・正解 1", spec!.Describe());
        // 選べる秒数の一覧に無い制限時間（25 秒）も、そのまま使える
        Assert.Equal(25, QuestionSpec.FromTags("q-1", "singleChoice", "2", "1", "0", "25", out _)!.TimeLimit);
    }

    [Theory]
    [InlineData("14", "0~0~0~0~0~0~0~0~0", "まだ対応していません")] // 選挙
    [InlineData("15", "0~100~95", "まだ対応していません")]          // 順位づけ
    [InlineData("abc", "0~0~0", "種類が読めません")]
    [InlineData("1", "", "選択肢の数が読めません")]
    [InlineData("1", "0~0", "選択肢の数が読めません")]               // 1択
    [InlineData("1", "0~0~0~0~0~0~0~0~0~0~0~0", "選択肢の数が読めません")] // 11択
    public void 旧ソフトの質問で取り込めない物は_理由を返す(string type, string point, string reason)
    {
        Assert.Null(Legacy(out var skip, ("ANSWERTYPE", type), ("POINT", point)));
        Assert.Contains(reason, skip);
    }

    [Fact]
    public void 旧ソフトの質問の選択肢の数を_スライドの答えの行に合わせる()
    {
        string Tags(Dictionary<string, string> d, string name) => d.TryGetValue(name, out var v) ? v : "";
        // 本番のファイルにあった形：1つ選ぶ、設定は4つのまま、答えは3行
        var single = new Dictionary<string, string> { ["ANSWERTYPE"] = "1", ["POINT"] = "~0~0~0~0", ["CORRECTITEM"] = "4" };
        var q = LegacyQuestion.Read(n => Tags(single, n), out _)!;
        Assert.Equal(4, q.Choices);
        q.FitToAnswerLines(3);
        Assert.Equal(3, q.Choices);
        Assert.Equal(0, q.Correct);
        Assert.Contains("旧ソフトの設定では 4 でしたが、スライドの答えが 3 行なので 3 にしました", q.Note);
        Assert.Contains("正解（4）は答えの数より大きいため", q.Note);

        // 複数選ぶ：選べる数も答えの数までにする
        var multi = new Dictionary<string, string> { ["ANSWERTYPE"] = "9", ["POINT"] = "~0~0~0~0~0", ["ELECTNUM"] = "5" };
        q = LegacyQuestion.Read(n => Tags(multi, n), out _)!;
        q.FitToAnswerLines(4);
        Assert.Equal(4, q.Choices);
        Assert.Equal(4, q.Max);

        // 同じ数、番号つきの行が無い（0）、選択肢に使えない数（1、11）のときは変えない
        foreach (var lines in new[] { 5, 0, 1, 11 })
        {
            q = LegacyQuestion.Read(n => Tags(multi, n), out _)!;
            q.FitToAnswerLines(lines);
            Assert.Equal(5, q.Choices);
            Assert.Null(q.Note);
        }
        // 数字入力は変えない
        var number = new Dictionary<string, string> { ["ANSWERTYPE"] = "11" };
        q = LegacyQuestion.Read(n => Tags(number, n), out _)!;
        var before = q.Note;
        q.FitToAnswerLines(3);
        Assert.Equal(before, q.Note);
    }

    [Fact]
    public void 旧ソフトの質問でないスライドと_読めない正解()
    {
        Assert.Null(Legacy(out var skip));
        Assert.Null(skip);
        var odd = Legacy(out _, ("ANSWERTYPE", "1"), ("POINT", "0~0~0~0"), ("CORRECTITEM", "1~3"))!;
        Assert.Equal(0, odd.Correct);
        Assert.Contains("取り込めませんでした", odd.Note);
        Assert.Contains("まだ対応していません", Legacy(out _, ("ANSWERTYPE", "9"), ("POINT", "0~0~0~0"), ("CORRECTITEM", "2"))!.Note);
    }

    [Fact]
    public void 機器チェックの頼みごとは_受付中は断り_それ以外は始めてまとめを返す()
    {
        var started = 0;
        string? problem = null;
        var report = new CheckReport(false, false, 100, 0, 0, 0);
        var host = new PollHost(() => 100, () => true, checkReport: () => report,
            startCheck: () => { if (problem is null) { started++; report = report with { Checking = true }; } return problem; });
        var server = new LinkServer(host.Handle);

        // アドインが読む名前（check、checking、done、total…）で送られる
        var json = System.Text.Json.JsonSerializer.Serialize(server.Handle(QuestionSpec.StatusJson), LinkProtocol.Json);
        Assert.Contains("\"check\":{\"checking\":false,\"done\":false,\"total\":100,\"responded\":0,\"stopCount\":0,\"warnCount\":0}", json);

        Assert.True(server.Handle(QuestionSpec.CheckJson).Ok);
        Assert.Equal(1, started);
        report = report with { Checking = false };
        started = 0;

        var reply = host.Handle(new LinkRequest { Type = "check" });
        Assert.True(reply.Ok);
        Assert.True(reply.Check!.Checking);
        Assert.Equal(1, started);

        problem = "受信機につながっていません。";
        var refused = host.Handle(new LinkRequest { Type = "check" });
        Assert.False(refused.Ok);
        Assert.Equal(problem, refused.Error);

        problem = null;
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = new Question { Id = "q-1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 } }).Ok);
        var busy = host.Handle(new LinkRequest { Type = "check" });
        Assert.False(busy.Ok);
        Assert.Contains("受付中", busy.Error);
        Assert.Equal(1, started);
    }

    [Fact]
    public void 機器チェックに対応していない受信機アプリは_理由を返す()
    {
        var host = new PollHost(() => 10, () => true);
        Assert.Null(host.Handle(new LinkRequest { Type = "status" }).Check);
        Assert.False(host.Handle(new LinkRequest { Type = "check" }).Ok);
    }

    [Fact]
    public void 機器チェックのまとめを1行にする()
    {
        Assert.Equal("", QuestionSpec.CheckLine(false, false, false, 0, 0, 0, 0));
        Assert.Equal("機器チェック：まだしていません", QuestionSpec.CheckLine(true, false, false, 300, 0, 0, 0));
        Assert.Equal("機器チェック中：応答 120 / 300 台　使えない 1　注意 2", QuestionSpec.CheckLine(true, true, false, 300, 120, 1, 2));
        Assert.Equal("機器チェック済み：応答 298 / 300 台　使えない 1　注意 1", QuestionSpec.CheckLine(true, false, true, 300, 298, 1, 1));
    }

    [Fact]
    public void 状態と締切と集計の頼みごとが通る()
    {
        var (server, host) = NewHost();
        Assert.True(server.Handle(QuestionSpec.StatusJson).Ok);
        Assert.True(server.Handle(QuestionSpec.Create("q-1", SpecKind.SingleChoice, 3).ToStartJson()).Ok);
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));

        var tally = server.Handle(QuestionSpec.TallyJson);
        Assert.True(tally.Ok);
        Assert.Equal([0, 1, 0], tally.Tally!.ChoiceCounts);

        var closed = server.Handle(QuestionSpec.CloseJson);
        Assert.True(closed.Ok);
        Assert.False(closed.Tally!.IsOpen);
    }

    [Fact]
    public void 識別子に変わった文字があっても通信が壊れない()
    {
        var (server, host) = NewHost();
        var id = "a\"b\\c\n日本語\u2028}";

        var response = server.Handle(QuestionSpec.Create(id, SpecKind.Attendance, 0).ToStartJson());

        Assert.True(response.Ok, response.Error);
        Assert.Equal(id, Assert.Single(host.History()).Question.Id);
    }
}

public class QuestionSpecTests
{
    [Fact]
    public void 作った設定はタグに入れて読み戻せる()
    {
        foreach (var kind in Enum.GetValues<SpecKind>())
        {
            var made = QuestionSpec.Create("q-1", kind, 7);
            var read = QuestionSpec.FromTags(made.Id, made.KindWord, made.Choices.ToString(), made.Max.ToString(), out var problem);

            Assert.Null(problem);
            Assert.NotNull(read);
            Assert.Equal(made.Kind, read.Kind);
            Assert.Equal(made.Choices, read.Choices);
            Assert.Equal(made.Max, read.Max);
        }
    }

    [Fact]
    public void 識別子が無いスライドは質問ではない()
    {
        Assert.Null(QuestionSpec.FromTags("", "", "", "", out var problem));
        Assert.Null(problem);
    }

    [Theory]
    [InlineData("quiz", "4", "1")]
    [InlineData("singleChoice", "1", "1")]
    [InlineData("singleChoice", "11", "1")]
    [InlineData("singleChoice", "", "1")]
    [InlineData("multiChoice", "4", "5")]
    [InlineData("multiChoice", "4", "0")]
    [InlineData("multiChoice", "4", "")]
    public void 読めない設定は理由つきで断る(string kind, string choices, string max)
    {
        Assert.Null(QuestionSpec.FromTags("q-1", kind, choices, max, out var problem));
        Assert.False(string.IsNullOrEmpty(problem));
    }

    [Fact]
    public void 選択肢の数は範囲に収める()
    {
        Assert.Equal(QuestionSpec.MinChoices, QuestionSpec.Create("q", SpecKind.SingleChoice, 0).Choices);
        Assert.Equal(QuestionSpec.MaxChoices, QuestionSpec.Create("q", SpecKind.MultiChoice, 99).Choices);
        Assert.Equal("1つ選ぶ・4択", QuestionSpec.Create("q", SpecKind.SingleChoice, 4).Describe());
        Assert.Equal("出席確認", QuestionSpec.Create("q", SpecKind.Attendance, 4).Describe());
    }
}

public class BarLayoutTests
{
    private const float W = 960f, H = 540f;

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    [InlineData(6)]
    [InlineData(7)]
    [InlineData(10)]
    public void どの数の答えでもスライドの中に収まり行どうしが重ならない(int choices)
    {
        var counts = Enumerable.Range(0, choices).Select(i => i * 3 + 1).ToArray();
        var rows = BarLayout.Build(W, H, counts, counts.Sum(), null, false);

        Assert.Equal(choices, rows.Count);
        var area = BarLayout.ChartArea(W, H);
        Assert.True(area.Bottom <= H);
        foreach (var row in rows)
        {
            foreach (var box in new[] { row.NameBox, row.Bar, row.PercentBox })
            {
                Assert.True(box.Left >= area.Left - 0.01f && box.Right <= area.Right + 0.01f, "左右にはみ出しています");
                Assert.True(box.Top >= area.Top - 0.01f && box.Bottom <= area.Bottom + 0.01f, "上下にはみ出しています");
            }
            Assert.True(row.NameBox.Bottom <= row.Bar.Top + 0.01f, "答えの名前と棒が重なっています"); // 答えの下に棒
            Assert.True(row.PercentBox.Left >= row.Bar.Right, "割合が棒に重なっています"); // 割合は棒のすぐ右
        }
        // 同じ列の次の行と重ならない
        var columns = BarLayout.Columns(choices);
        var perColumn = (choices + columns - 1) / columns;
        for (var i = 0; i + 1 < rows.Count; i++)
        {
            if ((i + 1) % perColumn == 0) continue; // 次は隣の列
            Assert.True(rows[i].Bar.Bottom <= rows[i + 1].NameBox.Top + 0.01f, "次の行と重なっています");
            // 割合の文字（枠の上下の中央に置く）が、次の行の名前の枠に届かない
            var textBottom = (rows[i].PercentBox.Top + rows[i].PercentBox.Bottom) / 2f + BarLayout.FontSize(W, H, choices) * 0.6f;
            Assert.True(textBottom <= rows[i + 1].NameBox.Top + 0.01f, "割合が次の行と重なっています");
        }
    }

    [Fact]
    public void 答えが7つ以上なら2列に分ける()
    {
        Assert.Equal(1, BarLayout.Columns(6));
        Assert.Equal(2, BarLayout.Columns(7));
        var rows = BarLayout.Build(W, H, new int[10], 0, null, false);
        Assert.Equal(rows[0].NameBox.Left, rows[4].NameBox.Left);
        Assert.True(rows[5].NameBox.Left > rows[4].PercentBox.Right);
        Assert.Equal(rows[0].NameBox.Top, rows[5].NameBox.Top);
    }

    [Fact]
    public void いちばん多い答えがいちばん長く_ほかはその割合の長さになる()
    {
        // 40%・40%・20% なら、40% の2本が同じ長さで、20% はその半分
        var rows = BarLayout.Build(W, H, [40, 40, 20], 100, null, false);

        Assert.Equal(rows[0].Bar.Width, rows[1].Bar.Width);
        Assert.Equal(rows[0].Bar.Width / 2, rows[2].Bar.Width, 1);
        Assert.Equal(["40%", "40%", "20%"], rows.Select(r => r.PercentText));
        Assert.All(rows, r => Assert.False(r.Empty));
        // いちばん長い棒の右に、割合を置く場所が残っている
        Assert.True(rows[0].PercentBox.Right <= BarLayout.ChartArea(W, H).Right + 0.01f);
    }

    [Fact]
    public void 票が無い答えは細い印になり_回答が1件も無くても描ける()
    {
        var rows = BarLayout.Build(W, H, [10, 0], 10, null, false);
        Assert.True(rows[1].Empty);
        Assert.Equal(BarLayout.EmptyBarWidth, rows[1].Bar.Width);
        Assert.Equal("0%", rows[1].PercentText);

        var none = BarLayout.Build(W, H, [0, 0, 0, 0], 0, null, false);
        Assert.All(none, r => Assert.True(r.Empty));
        Assert.All(none, r => Assert.Equal("0%", r.PercentText));
        Assert.Equal("0%", BarLayout.Percent(3, 0));
    }

    [Fact]
    public void 答えの名前があれば番号の後ろに付け_無ければ番号だけにする()
    {
        var rows = BarLayout.Build(W, H, [1, 2, 3], 6, ["春", null, "  "], false);

        Assert.Equal(["1　春", "2", "3"], rows.Select(r => r.NameText));
    }

    [Fact]
    public void 見本では割合の数字を出さない()
    {
        var rows = BarLayout.Build(W, H, BarLayout.Sample(10), 0, null, true);

        Assert.Equal(10, rows.Count);
        Assert.All(rows, r => Assert.Equal(BarLayout.SamplePercent, r.PercentText));
        Assert.All(rows, r => Assert.False(r.Empty));
    }

    [Theory]
    [InlineData(100f)]
    [InlineData(37f)]
    [InlineData(3f)]
    public void 小さな部品に分けるときは途中で切れた部品を作らない(float width)
    {
        var bar = new Box(50f, 100f, width, 20f);
        var pieces = BarLayout.Pieces(bar, 16f, 4f);

        Assert.NotEmpty(pieces);
        Assert.All(pieces, p => Assert.Equal(16f, p.Width));
        for (var i = 0; i + 1 < pieces.Count; i++) Assert.Equal(pieces[i].Right + 4f, pieces[i + 1].Left, 3);
        Assert.Equal(bar.Left, pieces[0].Left);
        // 棒からはみ出さない。短すぎる棒だけは、部品を1つ置く
        if (pieces.Count > 1) Assert.InRange(pieces[^1].Right, bar.Right - 20.01f, bar.Right + 0.01f);
    }

    [Fact]
    public void 質問スライドの上では_答えの行のすき間に棒を置く()
    {
        // 文字の大きさ 24、行の間隔 60 で4行。右の端は 880
        var lines = Enumerable.Range(0, 4).Select(i => new AnswerLine(100f, 200f + 60f * i, 28.8f, 24f)).ToList();
        var rows = BarLayout.InPlace(lines, 880f, [40, 40, 20, 0], 100, false);

        Assert.Equal(4, rows.Count);
        for (var i = 0; i < 4; i++)
        {
            Assert.Equal(100f, rows[i].Bar.Left);
            Assert.True(rows[i].Bar.Top >= lines[i].Top + 28.8f - 0.01f, "棒が答えの文字に重なっています");
            Assert.True(rows[i].Bar.Bottom <= lines[i].Top + 60f + 0.01f, "棒が次の行に重なっています");
            Assert.True(rows[i].PercentBox.Left >= rows[i].Bar.Right);
            Assert.True(rows[i].PercentBox.Right <= 880.01f);
            Assert.Equal(19.2f, rows[i].PercentFontSize, 2);
        }
        Assert.Equal(rows[0].Bar.Width, rows[1].Bar.Width);
        Assert.Equal(rows[0].Bar.Width / 2, rows[2].Bar.Width, 1);
        Assert.True(rows[3].Empty);
        Assert.Equal(["40%", "40%", "20%", "0%"], rows.Select(r => r.PercentText));
        // いちばん下の行も、上と同じ高さの棒になる
        Assert.Equal(rows[2].Bar.Height, rows[3].Bar.Height);
    }

    [Fact]
    public void 行が詰まっていても_細い棒を置く()
    {
        var lines = Enumerable.Range(0, 3).Select(i => new AnswerLine(100f, 200f + 30f * i, 28.8f, 24f)).ToList();
        var rows = BarLayout.InPlace(lines, 880f, [1, 2, 3], 6, true);

        Assert.All(rows, r => Assert.Equal(4f, r.Bar.Height));
        Assert.All(rows, r => Assert.Equal(BarLayout.SamplePercent, r.PercentText));
        Assert.Throws<ArgumentException>(() => BarLayout.InPlace(lines, 880f, [1, 2], 3, false));
    }

    [Fact]
    public void 数字は余計な0を付けない()
    {
        Assert.Equal("40", BarLayout.Number(40));
        Assert.Equal("42.5", BarLayout.Number(42.5));
        Assert.Equal("3.33", BarLayout.Number(10.0 / 3));
    }
}

public class BarStyleTests
{
    [Fact]
    public void デザインは15種類で名前が重ならない()
    {
        Assert.Equal(15, BarStyle.Count);
        Assert.Equal(BarStyle.ColorfulSolid, BarStyle.Default);
        Assert.Equal("答えごとに色・立体", BarStyle.Labels[BarStyle.ColorfulSolid - 1]);
        Assert.Equal(BarStyle.Count, BarStyle.Labels.Distinct().Count());
        Assert.Equal("角ばり・単色", BarStyle.Labels[BarStyle.Square - 1]);
        Assert.Equal("細い線", BarStyle.Labels[BarStyle.ThinLine - 1]);
    }

    [Theory]
    [InlineData("1", 1)]
    [InlineData("14", 14)]
    [InlineData("15", 15)]
    [InlineData("", 15)]
    [InlineData("0", 15)]
    [InlineData("16", 15)]
    [InlineData("abc", 15)]
    public void タグが読めなければ標準のデザインにする(string tag, int expected)
    {
        Assert.Equal(expected, BarStyle.FromTag(tag));
    }

    [Fact]
    public void 色はPowerPointの数に直して戻せる()
    {
        Assert.Equal(0x8B5F1F, BarColor.ToOle(0x1F5F8B)); // 赤が下の桁
        Assert.Equal(0x1F5F8B, BarColor.FromOle(BarColor.ToOle(0x1F5F8B)));
        Assert.Equal("1F5F8B", BarColor.ToTag(0x1F5F8B));
        Assert.True(BarColor.TryFromTag("D9480F", out var color));
        Assert.Equal(0xD9480F, color);
        Assert.False(BarColor.TryFromTag("", out _));
        Assert.False(BarColor.TryFromTag("12345", out _));
        Assert.False(BarColor.TryFromTag("GGGGGG", out _));
    }

    [Fact]
    public void 答えごとに色のデザインだけ_10色を使い分ける()
    {
        var bright = Enumerable.Range(0, 10).Select(i => BarColor.DefaultFor(BarStyle.ColorfulSolid, i)).ToList();
        Assert.Equal(10, bright.Distinct().Count());
        var colors = Enumerable.Range(0, 10).Select(i => BarColor.DefaultFor(BarStyle.ColorfulRound, i)).ToList();
        Assert.Equal(10, colors.Distinct().Count());
        Assert.All(Enumerable.Range(0, 10), i => Assert.Equal(BarColor.Blue, BarColor.DefaultFor(BarStyle.Square, i)));
    }

    [Fact]
    public void 淡い色と濃い色を作れる()
    {
        Assert.Equal(0xFFFFFF, BarColor.Tint(0x1F5F8B, 1));
        Assert.Equal(0x1F5F8B, BarColor.Tint(0x1F5F8B, 0));
        Assert.Equal(0x000000, BarColor.Shade(0x1F5F8B, 1));
        Assert.Equal(0x808080, BarColor.Tint(0x000000, 0.5));
    }
}

public class ChoiceNamesTests
{
    [Fact]
    public void 本文を行に分け_空の行を除く()
    {
        Assert.Equal(["春", "夏", "秋", "冬"], ChoiceNames.Lines("春\r夏\r\r  秋  \v冬\r"));
        Assert.Empty(ChoiceNames.Lines(""));
        Assert.Empty(ChoiceNames.Lines(null));
    }

    [Theory]
    [InlineData("1. 春", "春")]
    [InlineData("２）夏", "夏")]
    [InlineData("③秋", "秋")]
    [InlineData("10：冬", "冬")]
    [InlineData("1.5倍にする", "1.5倍にする")]
    [InlineData("2026年にする", "2026年にする")]
    [InlineData("3", "3")]
    public void 行の頭の番号は取り除く(string line, string expected)
    {
        Assert.Equal([expected], ChoiceNames.Lines(line));
    }
}

public class RibbonTests
{
    private static readonly string[] CallbackAttributes =
        ["onLoad", "onAction", "getLabel", "getEnabled", "getItemCount", "getItemLabel", "getSelectedItemIndex"];

    [Fact]
    public void リボンの定義は読める形で部品の名前が重ならない()
    {
        var doc = XDocument.Parse(Ribbon.Xml);

        Assert.Equal("http://schemas.microsoft.com/office/2009/07/customui", doc.Root!.Name.NamespaceName);
        var ids = doc.Descendants().Select(e => (string?)e.Attribute("id")).Where(id => id is not null).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void リボンが呼ぶ関数はすべてアドインにある()
    {
        var methods = typeof(IRibbonCallbacks).GetMethods().Select(m => m.Name).ToHashSet();
        var called = XDocument.Parse(Ribbon.Xml).Descendants().Concat([XDocument.Parse(Ribbon.Xml).Root!])
            .SelectMany(e => e.Attributes()).Where(a => CallbackAttributes.Contains(a.Name.LocalName)).Select(a => a.Value).ToList();

        Assert.NotEmpty(called);
        Assert.All(called, name => Assert.Contains(name, methods));
    }

    [Fact]
    public void コードが使う部品の名前はリボンの定義にある()
    {
        var ids = XDocument.Parse(Ribbon.Xml).Descendants().Select(e => (string?)e.Attribute("id")).ToHashSet();
        var used = typeof(Ribbon).GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(f => f.IsLiteral && f.Name != nameof(Ribbon.Xml)).Select(f => (string)f.GetRawConstantValue()!).ToList();

        Assert.NotEmpty(used);
        Assert.All(used, id => Assert.Contains(id, ids));
    }
}

public class AddInRegistrationTests
{
    private const string FullName = "Keypoll.PowerPointAddIn, Version=0.4.0.0, Culture=neutral, PublicKeyToken=null";
    private const string DllPath = @"C:\Users\kakuu\AppData\Roaming\keypoll\addin\Keypoll.PowerPointAddIn.dll";

    [Fact]
    public void アドインと受信機アプリで名前と番号が同じ()
    {
        Assert.Equal(AddInIdentity.ProgId, AddInRegistration.ProgId);
        Assert.Equal(AddInIdentity.ClassId, AddInRegistration.ClassId);
        Assert.Equal(AddInIdentity.ClassName, AddInRegistration.ClassName);
        Assert.True(Guid.TryParse(AddInRegistration.ClassId, out _));
    }

    [Fact]
    public void PowerPointの一覧には起動時に読み込む指定で書く()
    {
        var plan = AddInRegistration.Plan(FullName, "0.4.0.0", DllPath);

        var addIn = Assert.Single(plan, k => k.Path == @"Software\Microsoft\Office\PowerPoint\Addins\Keypoll.PowerPointAddIn");
        Assert.False(addIn.BothViews);
        Assert.Equal(3, addIn.Values["LoadBehavior"]);
        Assert.Equal("keypoll", addIn.Values["FriendlyName"]);
    }

    [Fact]
    public void 部品の登録は64ビットと32ビットの両方に書く()
    {
        var plan = AddInRegistration.Plan(FullName, "0.4.0.0", DllPath);
        var classKey = @"Software\Classes\CLSID\{" + AddInRegistration.ClassId + "}";

        Assert.All(plan.Where(k => k.Path.StartsWith(@"Software\Classes\", StringComparison.Ordinal)), k => Assert.True(k.BothViews));
        var server = Assert.Single(plan, k => k.Path == classKey + @"\InprocServer32");
        Assert.Equal("mscoree.dll", server.Values[""]);
        Assert.Equal("Both", server.Values["ThreadingModel"]);
        Assert.Equal("Keypoll.PowerPointAddIn.Connect", server.Values["Class"]);
        Assert.Equal(FullName, server.Values["Assembly"]);
        Assert.Equal("v4.0.30319", server.Values["RuntimeVersion"]);
        Assert.Equal("file:///C:/Users/kakuu/AppData/Roaming/keypoll/addin/Keypoll.PowerPointAddIn.dll", server.Values["CodeBase"]);
        Assert.Contains(plan, k => k.Path == classKey + @"\InprocServer32\0.4.0.0");
        var progId = Assert.Single(plan, k => k.Path == @"Software\Classes\Keypoll.PowerPointAddIn\CLSID");
        Assert.Equal("{" + AddInRegistration.ClassId + "}", progId.Values[""]);
    }

    [Fact]
    public void 外すときは書いた場所をすべて消す()
    {
        var removal = AddInRegistration.RemovalPlan();

        foreach (var key in AddInRegistration.Plan(FullName, "0.4.0.0", DllPath))
        {
            Assert.Contains(removal, r => (key.Path == r.Path || key.Path.StartsWith(r.Path + @"\", StringComparison.Ordinal)) && r.BothViews == key.BothViews);
        }
    }

    [Fact]
    public void 読み込み方の値から状態が分かる()
    {
        Assert.Equal(AddInState.NotInstalled, AddInRegistration.StateFrom(null));
        Assert.Equal(AddInState.Installed, AddInRegistration.StateFrom(3));
        Assert.Equal(AddInState.Stopped, AddInRegistration.StateFrom(2));
        Assert.Equal(AddInState.Stopped, AddInRegistration.StateFrom("3"));
    }
}

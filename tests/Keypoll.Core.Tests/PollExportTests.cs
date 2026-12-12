using Keypoll.Core;
using Keypoll.PowerPointAddIn;

namespace Keypoll.Core.Tests;

public class PollExportTests
{
    private static readonly DateTimeOffset T0 = new(2026, 12, 12, 13, 0, 0, TimeSpan.FromHours(9));

    private static PollHost HostWithVotes()
    {
        var now = T0;
        var host = new PollHost(() => 5, () => true, () => now);
        host.Handle(new LinkRequest { Type = "start", Question = new Question { Id = "q-ben", Kind = QuestionKind.MultiChoice, ChoiceCount = 10, MaxSelections = 3, Text = "昼の弁当は、どれがよいですか" , CorrectChoices = [1, 10] } });
        host.Submit(new KeyPress(2, "10", T0.AddSeconds(3)));
        host.Submit(new KeyPress(1, "3", T0.AddSeconds(4)));
        host.Submit(new KeyPress(1, "35", T0.AddSeconds(6))); // 答え直し
        host.Submit(new KeyPress(4, "999", T0.AddSeconds(7))); // 読めない入力
        now = T0.AddSeconds(30);
        host.Handle(new LinkRequest { Type = "close" });
        host.Handle(new LinkRequest { Type = "start", Question = new Question { Id = "q-age", Kind = QuestionKind.Number, Text = "=1+1, \"年齢\"" } });
        host.Submit(new KeyPress(3, "42.5", T0.AddSeconds(40)));
        host.Submit(new KeyPress(5, "20", T0.AddSeconds(41)));
        return host;
    }

    [Fact]
    public void 集計は1行が1回の受付になる()
    {
        var lines = PollExport.BuildSummary(HostWithVotes().History()).Split("\r\n");
        Assert.Equal("質問,種類,回,開始,締切,回答した台数,対象の台数,選択肢1,選択肢2,選択肢3,選択肢4,選択肢5,選択肢6,選択肢7,選択肢8,選択肢9,選択肢10,正解した台数,平均,最小,最大,質問の識別子", lines[0]);
        Assert.Equal("昼の弁当は、どれがよいですか,複数選ぶ,1,2026-12-12 13:00:00,2026-12-12 13:00:30,2,5,1,0,1,0,1,0,0,0,0,1,1,,,,q-ben", lines[1]);
        // 式に見える文字は実行されない形にし、カンマと引用符は囲む。受付中の回は「受付中」
        Assert.Equal("\"'=1+1, \"\"年齢\"\"\",数字入力,1,2026-12-12 13:00:30,受付中,2,5,,,,,,,,,,,,31.25,20,42.5,q-age", lines[2]);
        Assert.Equal("", lines[3]);
        Assert.Equal(4, lines.Length);
    }

    [Fact]
    public void 台ごとの回答は_採用された答えだけを名簿つきで出す()
    {
        var roster = new Roster([new RosterEntry(1, "架空 太郎", "営業部"), new RosterEntry(3, "見本 花子", "")]);
        var lines = PollExport.BuildAnswers(HostWithVotes().History(), roster).Split("\r\n");
        Assert.Equal("質問,回,番号,名前,所属,回答,受け取った時刻,質問の識別子", lines[0]);
        Assert.Equal("昼の弁当は、どれがよいですか,1,1,架空 太郎,営業部,3 5,2026-12-12 13:00:06,q-ben", lines[1]);
        Assert.Equal("昼の弁当は、どれがよいですか,1,2,,,1 10,2026-12-12 13:00:03,q-ben", lines[2]);
        Assert.Equal("\"'=1+1, \"\"年齢\"\"\",1,3,見本 花子,,42.5,2026-12-12 13:00:40,q-age", lines[3]);
        Assert.EndsWith(",5,,,20,2026-12-12 13:00:41,q-age", lines[4]);
        Assert.Equal(6, lines.Length);
    }

    [Fact]
    public void 届いた入力と受付の開け閉めを_順に知らせる()
    {
        var host = new PollHost(() => 5, () => true);
        var log = new List<string>();
        host.Submitted += (round, press, result) => log.Add(PollExport.JournalLine(round, press, result).Split(',', 2)[1]);
        host.RoundChanged += round =>
        {
            log.Add($"{round.Question.Id} {(round.IsOpen ? "開始" : "締切")} 集計={host.Handle(new LinkRequest { Type = "tally" }).Ok}"); // 知らせの中から集計を読んでも固まらない
        };
        var q = new Question { Id = "q1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 };

        host.Submit(new KeyPress(1, "1", DateTimeOffset.Now)); // 受付の外：記録しない
        host.Handle(new LinkRequest { Type = "start", Question = q });
        host.Submit(new KeyPress(1, "1", DateTimeOffset.Now));
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));
        host.Submit(new KeyPress(2, "9", DateTimeOffset.Now));
        host.Submit(new KeyPress(77, "1", DateTimeOffset.Now));
        host.Handle(new LinkRequest { Type = "start", Question = q, Join = true }); // 合流：何も変わらない
        host.Handle(new LinkRequest { Type = "start", Question = q }); // やり直し：前の回を閉じて、次の回を開く
        host.Handle(new LinkRequest { Type = "close", QuestionId = "q1" });
        host.Handle(new LinkRequest { Type = "close", QuestionId = "q1" }); // 二度目：何も変わらない

        Assert.Equal(
        [
            "q1 開始 集計=True",
            "q1,1,1,1,受付", "q1,1,1,2,答え直し", "q1,1,2,9,読めない入力", "q1,1,77,1,台数の外の番号",
            "q1 締切 集計=True", "q1 開始 集計=True",
            "q1 締切 集計=True",
        ], log);
        Assert.Equal("受け取った時刻,質問の識別子,回,番号,届いた内容,扱い", PollExport.JournalHeader);
    }

    [Fact]
    public void Excel形式では_1つのファイルに集計と回答のシートができ_CSVと同じ中身が入る()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"keypoll-test-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            var path = Path.Combine(folder, "vote.XLSX");
            Assert.True(PollExport.IsXlsx(path));
            Assert.False(PollExport.IsXlsx(Path.Combine(folder, "vote.csv")));
            var roster = new Roster([new RosterEntry(1, "架空 太郎", "第一班")]);
            var rounds = HostWithVotes().History();
            PollExport.WriteXlsx(path, rounds, roster);
            Assert.Single(Directory.GetFiles(folder));

            using var zip = new System.IO.Compression.ZipArchive(File.OpenRead(path));
            System.Xml.Linq.XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            List<List<string>> Read(string part)
            {
                using var stream = zip.GetEntry(part)!.Open();
                var sheet = System.Xml.Linq.XDocument.Load(stream);
                return [.. sheet.Descendants(main + "row").Select(row => row.Elements(main + "c")
                    .Select(c => (string)c.Attribute("r")! + "=" + ((string?)c.Element(main + "v") ?? (string?)c.Element(main + "is")?.Element(main + "t"))).ToList())];
            }
            using (var stream = zip.GetEntry("xl/workbook.xml")!.Open())
                Assert.Equal(["集計", "回答"], System.Xml.Linq.XDocument.Load(stream).Descendants(main + "sheet").Select(s => (string)s.Attribute("name")!));

            // 集計：見出しと、受付2回ぶん。数は数字のまま入る
            var summary = Read("xl/worksheets/sheet1.xml");
            Assert.Equal(3, summary.Count);
            Assert.Equal(PollExport.BuildSummary(rounds).Split("\r\n")[0].Split(','), summary[0].Select(c => c.Split('=', 2)[1]));
            Assert.Contains("A2=昼の弁当は、どれがよいですか", summary[1]);
            Assert.Contains("F2=2", summary[1]);   // 回答した台数
            Assert.Contains("G2=5", summary[1]);   // 対象の台数
            Assert.Contains("J2=1", summary[1]);   // 選択肢3
            Assert.Contains("Q2=1", summary[1]);   // 選択肢10
            Assert.Contains("A3==1+1, \"年齢\"", summary[2]); // 式に見える質問文も、文字のまま
            Assert.Contains("S3=31.25", summary[2]); // 平均
            Assert.DoesNotContain(summary[2], c => c.StartsWith("H3=", StringComparison.Ordinal)); // 数字入力に選択肢の数は無い

            // 回答：1行が1台。複数選んだ答えは空白でつなぎ、番号は数字
            var answers = Read("xl/worksheets/sheet2.xml");
            Assert.Equal(5, answers.Count);
            Assert.Equal(["A2=昼の弁当は、どれがよいですか", "B2=1", "C2=1", "D2=架空 太郎", "E2=第一班", "F2=3 5", "G2=2026-12-12 13:00:06", "H2=q-ben"], answers[1]);
            Assert.Contains("F3=1 10", answers[2]);
            Assert.Contains("F4=42.5", answers[3]);
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void 書き出すと_集計と回答の2つのファイルができる()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"keypoll-test-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            var summary = Path.Combine(folder, "vote.csv");
            var answers = PollExport.Write(summary, HostWithVotes().History());
            Assert.Equal(Path.Combine(folder, "vote-回答.csv"), answers);
            Assert.Equal([0xEF, 0xBB, 0xBF], File.ReadAllBytes(summary).Take(3).ToArray()); // Excel で文字化けしない
            Assert.Equal([0xEF, 0xBB, 0xBF], File.ReadAllBytes(answers).Take(3).ToArray());
            Assert.Contains("昼の弁当", File.ReadAllText(answers));
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void アドインは質問文を送り_長すぎる分は切る()
    {
        var host = new PollHost(() => 10, () => true);
        var server = new LinkServer(host.Handle);
        var spec = QuestionSpec.Create("q1", SpecKind.SingleChoice, 4);
        Assert.True(server.Handle(spec.ToStartJson(true, "好きな\"季節\"は？")).Ok);
        Assert.Equal("好きな\"季節\"は？", host.History()[0].Question.Text);
        Assert.True(server.Handle(spec.ToStartJson(false, new string('あ', 5000))).Ok);
        Assert.Equal(QuestionSpec.MaxTextLength, host.History()[1].Question.Text.Length);
        // アドインを通らない相手が長い質問文を送ってきたら断る
        Assert.False(server.Handle("{\"type\":\"start\",\"question\":{\"id\":\"x\",\"kind\":\"attendance\",\"text\":\"" + new string('a', 501) + "\"}}").Ok);
        Assert.False(server.Handle("{\"type\":\"start\",\"question\":{\"id\":\"" + new string('a', 101) + "\",\"kind\":\"attendance\"}}").Ok);
    }
}

public class PollHostTimingTests
{
    private static readonly Question Timed = new() { Id = "t1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3, TimeLimitSeconds = 10 };

    [Fact]
    public void 制限時間を過ぎると_入力を受け付けず_次の頼みごとで締め切る()
    {
        var now = new DateTimeOffset(2026, 12, 12, 13, 0, 0, TimeSpan.FromHours(9));
        var stops = 0;
        var changes = new List<string>();
        var host = new PollHost(() => 10, () => true, () => now, stopVoting: () => stops++);
        host.RoundChanged += r => changes.Add(r.IsOpen ? "開始" : "締切");

        Assert.Equal(10, host.Handle(new LinkRequest { Type = "start", Question = Timed }).Tally!.SecondsLeft);
        now = now.AddMilliseconds(3200);
        Assert.Equal(AcceptResult.Accepted, host.Submit(new KeyPress(1, "2", now)));
        Assert.Equal(7, host.Handle(new LinkRequest { Type = "status" }).Tally!.SecondsLeft); // 残り 6.8 秒は「7」
        now = now.AddMilliseconds(6800);
        Assert.Equal(AcceptResult.RejectedClosed, host.Submit(new KeyPress(2, "1", now))); // ちょうど時間：受け付けない
        Assert.Equal(0, stops);

        var status = host.Handle(new LinkRequest { Type = "status" });
        Assert.False(status.Tally!.IsOpen);
        Assert.Null(status.Tally.SecondsLeft);
        Assert.Equal(1, status.Tally.Responded);
        Assert.Equal(1, stops); // 機器にも止めさせた
        Assert.Equal(["開始", "締切"], changes);
        Assert.Equal(now, host.History()[0].ClosedAt); // 締切の時刻は、時間どおり

        // 時間切れのあとの締切は、失敗にしない。機器を二度は止めない
        Assert.True(host.Handle(new LinkRequest { Type = "close", QuestionId = "t1" }).Ok);
        Assert.Equal(1, stops);
        // 制限時間の無い質問には、残りの秒数を付けない
        Assert.Null(host.Handle(new LinkRequest { Type = "start", Question = Timed with { Id = "t2", TimeLimitSeconds = null } }).Tally!.SecondsLeft);
    }

    [Fact]
    public void 機器への指図の最中に入力が届いても_固まらない()
    {
        // 実機では、機器への指図は画面のスレッドに回して待つ。その間に、同じスレッドからキーパッドの入力が届く。
        PollHost? host = null;
        var pressedDuringStop = AcceptResult.RejectedClosed;
        host = new PollHost(() => 10, () => true, stopVoting: () =>
        {
            var other = Task.Run(() => host!.Submit(new KeyPress(3, "1", DateTimeOffset.Now)));
            Assert.True(other.Wait(TimeSpan.FromSeconds(5)), "締切の処理の間、入力の受け取りが待たされたままになりました。");
            pressedDuringStop = other.Result;
        });
        host.Handle(new LinkRequest { Type = "start", Question = Timed with { TimeLimitSeconds = null } });
        var closed = host.Handle(new LinkRequest { Type = "close" });
        Assert.Equal(AcceptResult.Accepted, pressedDuringStop); // 機器を止め終わるまでに届いた分は数える
        Assert.Equal(1, closed.Tally!.Responded);
    }
}

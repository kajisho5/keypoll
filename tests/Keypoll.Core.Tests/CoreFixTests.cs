using System.Globalization;
using System.IO.Compression;
using System.Net;
using System.Net.Sockets;
using System.Text.Json;
using Keypoll.Core;

namespace Keypoll.Core.Tests;

/// <summary>コードの見直しで見つかった誤りが、戻らないことを確かめる。</summary>
public class CoreFixTests
{
    private const string Key = "kagi-mihon-2468";
    private static readonly DateTimeOffset Noon = new(2026, 12, 13, 12, 0, 0, TimeSpan.FromHours(9));
    private static readonly Question Single = new() { Id = "q1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 };

    /// <summary>LAN の窓口に1回だけ頼む。返事が無いまま切られたら null。</summary>
    private static async Task<LinkResponse?> AskAsync(int port, string json)
    {
        using var client = new TcpClient();
        await client.ConnectAsync(IPAddress.Loopback, port);
        var stream = client.GetStream();
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        var nonce = await LinkProtocol.ReadLineAsync(stream, limit.Token);
        Assert.NotNull(nonce);
        await LinkProtocol.WriteLineAsync(stream, json, limit.Token);
        await LinkProtocol.WriteLineAsync(stream, LanLink.Mac(Key, nonce, json), limit.Token);
        var line = await LinkProtocol.ReadLineAsync(stream, limit.Token);
        return line is null ? null : JsonSerializer.Deserialize<LinkResponse>(line, LinkProtocol.Json);
    }

    [Fact]
    public async Task LANの窓口は_処理の中の失敗を黙って切らず_失敗の返事と記録にする()
    {
        var problems = new List<string>();
        await using var server = new LanLinkServer(_ => throw new InvalidOperationException("架空の失敗"), 0, Key, IPAddress.Loopback,
            onProblem: problem => { lock (problems) problems.Add(problem); });
        server.Start();

        var reply = await AskAsync(server.Port, "{\"type\":\"status\"}");

        Assert.NotNull(reply);
        Assert.False(reply.Ok);
        Assert.Contains("架空の失敗", reply.Error);
        lock (problems) Assert.Contains(problems, p => p.Contains("架空の失敗"));
    }

    [Fact]
    public async Task LANの窓口の時間の制限は_頼みごとを処理する時間を数えない()
    {
        // 相手が送り終えるまでの制限は 0.3 秒。処理には 1 秒かかる。処理が終わったのに返事が届かない、にならないこと
        await using var server = new LanLinkServer(_ =>
        {
            Thread.Sleep(1000);
            return new LinkResponse { Ok = true, KeypadCount = 7 };
        }, 0, Key, IPAddress.Loopback, readLimit: TimeSpan.FromMilliseconds(300));
        server.Start();

        var reply = await AskAsync(server.Port, "{\"type\":\"status\"}");

        Assert.NotNull(reply);
        Assert.True(reply.Ok);
        Assert.Equal(7, reply.KeypadCount);
    }

    [Fact]
    public async Task LANの窓口は_何も送ってこない相手を_制限の時間で切る()
    {
        await using var server = new LanLinkServer(_ => new LinkResponse { Ok = true }, 0, Key, IPAddress.Loopback,
            readLimit: TimeSpan.FromMilliseconds(300));
        server.Start();
        using var client = new TcpClient();
        await client.ConnectAsync(IPAddress.Loopback, server.Port);
        var stream = client.GetStream();
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        Assert.NotNull(await LinkProtocol.ReadLineAsync(stream, limit.Token)); // 合図

        // 何も送らずに待つと、向こうから切られる（読むと「終わり」か、切れた知らせが来る）
        string? line = null;
        try
        {
            line = await LinkProtocol.ReadLineAsync(stream, limit.Token);
        }
        catch (IOException)
        {
            // 切られた
        }
        Assert.Null(line);
    }

    [Fact]
    public void 締切で機器を止められなくても_受付は閉じて_問題を知らせる()
    {
        var problems = new List<string>();
        var host = new PollHost(() => 10, () => true, () => Noon, stopVoting: () => throw new DeviceException("架空の停止の失敗"));
        host.Problem += problems.Add;
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = Single }).Ok);
        host.Submit(new KeyPress(1, "2", Noon));

        var reply = host.Handle(new LinkRequest { Type = "close" });

        Assert.True(reply.Ok);
        Assert.False(reply.Tally!.IsOpen);
        Assert.Equal(1, reply.Tally.Responded);
        Assert.False(host.IsAccepting);
        Assert.NotNull(host.History()[0].ClosedAt);
        var problem = Assert.Single(problems);
        Assert.Contains("架空の停止の失敗", problem);
        Assert.Contains("q1", problem);
    }

    [Fact]
    public void 時間切れで機器を止められなくても_受付は閉じて_その回の頼みごとは果たす()
    {
        var now = Noon;
        var problems = new List<string>();
        var host = new PollHost(() => 10, () => true, () => now, stopVoting: () => throw new DeviceException("架空の停止の失敗"));
        host.Problem += problems.Add;
        host.Handle(new LinkRequest { Type = "start", Question = Single with { TimeLimitSeconds = 10 } });
        now = Noon.AddSeconds(12);

        var reply = host.Handle(new LinkRequest { Type = "status" });

        Assert.True(reply.Ok);
        Assert.False(reply.Tally!.IsOpen);
        Assert.False(host.IsAccepting);
        Assert.Equal(Noon.AddSeconds(10), host.History()[0].ClosedAt);
        Assert.Single(problems);
    }

    [Fact]
    public void 質問の設定は_知らない種類と_nullの欄を断る()
    {
        Assert.NotNull(new Question { Id = "q", Kind = (QuestionKind)7 }.Validate());
        Assert.NotNull(new Question { Id = "q", Kind = QuestionKind.Number, Text = null! }.Validate());
        Assert.NotNull(new Question { Id = "q", Kind = QuestionKind.Number, CorrectChoices = null! }.Validate());
        Assert.NotNull(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 3, CorrectChoices = null! }.Validate());

        // 通信で届いた形でも、受付を始めずに断る（例外にもしない）
        var host = new PollHost(() => 10, () => true, () => Noon);
        var server = new LinkServer(host.Handle);
        foreach (var json in new[]
        {
            "{\"type\":\"start\",\"question\":{\"id\":\"q\",\"kind\":7}}",
            "{\"type\":\"start\",\"question\":{\"id\":\"q\",\"kind\":\"number\",\"text\":null}}",
            "{\"type\":\"start\",\"question\":{\"id\":\"q\",\"kind\":\"number\",\"correctChoices\":null}}",
            "{\"type\":\"start\",\"question\":{\"id\":\"q\",\"kind\":\"singleChoice\",\"choiceCount\":3,\"correctChoices\":null}}",
        })
        {
            var reply = server.Handle(json);
            Assert.False(reply.Ok);
            Assert.False(string.IsNullOrEmpty(reply.Error));
        }
        Assert.Empty(host.History());
    }

    [Theory]
    [InlineData(int.MaxValue, 1000)]
    [InlineData(2147483000, 1000)]
    [InlineData(int.MaxValue, 1)]
    [InlineData(10000, 1)]
    [InlineData(9001, 1000)]
    public void 番号の範囲の確かめは_とても大きい番号でもすり抜けない(int first, int count)
    {
        Assert.NotNull(CheckBoard.RangeProblem(first, count));
        Assert.Throws<ArgumentOutOfRangeException>(() => new CheckBoard(count, new Thresholds(), first));
    }

    [Fact]
    public void 番号の範囲の確かめは_上限ちょうどまでは通す()
    {
        Assert.Null(CheckBoard.RangeProblem(9000, 1000));
        Assert.Null(CheckBoard.RangeProblem(9999, 1));
        Assert.Null(CheckBoard.RangeProblem(1001, 220));
    }

    [Fact]
    public void 時間切れのあとの合流は_やり直さずに_締め切った回の集計を返す()
    {
        var now = Noon;
        var host = new PollHost(() => 10, () => true, () => now);
        var timed = Single with { TimeLimitSeconds = 10 };
        host.Handle(new LinkRequest { Type = "start", Question = timed, Join = true });
        host.Submit(new KeyPress(1, "2", now));
        now = Noon.AddSeconds(12);

        var late = host.Handle(new LinkRequest { Type = "start", Question = timed, Join = true });

        Assert.True(late.Ok);
        Assert.Equal(1, late.Tally!.Round);
        Assert.False(late.Tally.IsOpen);
        Assert.Equal(1, late.Tally.Responded);
        Assert.Single(host.History());
        Assert.Equal(1, host.Handle(new LinkRequest { Type = "tally", QuestionId = "q1" }).Tally!.Responded);

        // 合流ではない受付開始は、今までどおりやり直す
        var again = host.Handle(new LinkRequest { Type = "start", Question = timed });
        Assert.Equal(2, again.Tally!.Round);
        Assert.True(again.Tally.IsOpen);
    }

    [Fact]
    public void 別の質問を受付中でも_締め切った質問への合流は_その集計を返すだけ()
    {
        var host = new PollHost(() => 10, () => true, () => Noon);
        var other = new Question { Id = "q2", Kind = QuestionKind.SingleChoice, ChoiceCount = 4 };
        host.Handle(new LinkRequest { Type = "start", Question = Single });
        host.Submit(new KeyPress(3, "1", Noon));
        host.Handle(new LinkRequest { Type = "close" });
        host.Handle(new LinkRequest { Type = "start", Question = other });

        var late = host.Handle(new LinkRequest { Type = "start", Question = Single, Join = true });

        Assert.Equal("q1", late.Tally!.QuestionId);
        Assert.Equal(1, late.Tally.Responded);
        Assert.True(host.IsAccepting); // q2 の受付はそのまま
        Assert.Equal(2, host.History().Count);
    }

    [Fact]
    public void CSVの式よけは_負の数の回答を書き換えない()
    {
        var host = new PollHost(() => 10, () => true, () => Noon);
        host.Handle(new LinkRequest { Type = "start", Question = new Question { Id = "kazu", Kind = QuestionKind.Number, Text = "気温" } });
        host.Submit(new KeyPress(1, "-5", Noon));
        host.Submit(new KeyPress(2, "+2.5", Noon));
        var round = host.History()[0];

        var lines = PollExport.BuildAnswers([round]).Split("\r\n");
        Assert.Equal("気温,1,1,,,-5,2026-12-13 12:00:00,kazu", lines[1]);
        Assert.Equal("気温,1,2,,,+2.5,2026-12-13 12:00:00,kazu", lines[2]);
        Assert.EndsWith(",kazu,1,1,-5,受付", PollExport.JournalLine(round, new KeyPress(1, "-5", Noon), AcceptResult.Accepted));
    }

    [Fact]
    public void CSVの式よけは_数ではない式の始まりと_タブや改行の記号で始まる欄に付く()
    {
        var roster = new Roster(
        [
            new RosterEntry(1, "-5+cmd", "=1+1"),
            new RosterEntry(2, "\t=1+1", "\r=1+1"),
            new RosterEntry(3, "-", "+81 架空"),
        ]);
        var states = new[] { 1, 2, 3 }.Select(id => new KeypadState(id, Verdict.Ok, Cause.None, null));

        var csv = CsvExport.Build(states, roster);

        Assert.Contains("1,'-5+cmd,'=1+1,", csv);
        Assert.Contains("2,'\t=1+1,\"'\r=1+1\",", csv);
        Assert.Contains("3,'-,'+81 架空,", csv);
    }

    [Fact]
    public void Excel形式の小数は_CSVと同じ四捨五入になる()
    {
        // 16 台の合計が 45 で、平均は 2.8125。CSV は 2.813
        var host = new PollHost(() => 16, () => true, () => Noon);
        host.Handle(new LinkRequest { Type = "start", Question = new Question { Id = "kazu", Kind = QuestionKind.Number } });
        for (var id = 1; id <= 16; id++) host.Submit(new KeyPress(id, id == 1 ? "-5" : id == 2 ? "22" : "2", Noon));
        var rounds = host.History();
        Assert.Equal(2.8125, rounds[0].Tally().Average);
        Assert.Contains(",2.813,-5,22,", PollExport.BuildSummary(rounds));

        var path = Path.Combine(Path.GetTempPath(), $"keypoll-test-{Guid.NewGuid():N}.xlsx");
        try
        {
            PollExport.WriteXlsx(path, rounds);
            using var zip = ZipFile.OpenRead(path);
            using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
            var xml = reader.ReadToEnd();
            Assert.Contains(">2.813</", xml);
            Assert.DoesNotContain(">2.812</", xml);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void 機器チェックのCSVの最後のケースは_最後の番号で切る()
    {
        var board = new CheckBoard(250, new Thresholds(), 1001);

        var lines = CsvExport.Build(board.AllStates(), null, board.FirstKeypad, board.LastKeypad).Split("\r\n");

        Assert.StartsWith("1001,,,1001-1100,", lines[1]);
        Assert.StartsWith("1200,,,1101-1200,", lines[200]);
        Assert.StartsWith("1201,,,1201-1250,", lines[201]);
        Assert.StartsWith("1250,,,1201-1250,", lines[250]);
        var (from, to) = board.CaseRange(2);
        Assert.Equal((1201, 1250), (from, to));
    }

    [Fact]
    public void 受信機のアドレスは_カンマを断る()
    {
        Assert.NotNull(ReceiverConnection.ValidateAddress("192.168.1.12,192.168.1.99"));
        Assert.NotNull(new EquipmentKit("組 X", 2, "192.168.1.12,192.168.1.99", 1, 10).Validate());
        Assert.Null(ReceiverConnection.ValidateAddress("192.168.1.12"));
    }

    [Fact]
    public async Task パイプの窓口は_作れなかったときも止まらず_知らせて_待ち直す()
    {
        // まだ無いフォルダーの下の名前にすると、窓口を作れない。フォルダーを作ると、作れるようになる
        var folder = Path.Combine(Path.GetTempPath(), $"keypoll-test-{Guid.NewGuid():N}");
        var name = OperatingSystem.IsWindows() ? null : Path.Combine(folder, "p");
        if (name is null) return; // Windows では、この方法では失敗を起こせない
        var problems = new List<string>();
        try
        {
            await using var server = new LinkServer(_ => new LinkResponse { Ok = true, KeypadCount = 3 }, name,
                problem => { lock (problems) problems.Add(problem); });
            server.Start();
            for (var i = 0; i < 100 && Count() == 0; i++) await Task.Delay(50);
            Assert.True(Count() > 0, "窓口を作れなかったことが知らされていない");

            Directory.CreateDirectory(folder);
            await using var client = await LinkClient.ConnectAsync(name, timeoutMs: 10000);
            var reply = await client.SendAsync(new LinkRequest { Type = "status" });
            Assert.True(reply.Ok);
            Assert.Equal(3, reply.KeypadCount);
        }
        finally
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }

        int Count()
        {
            lock (problems) return problems.Count;
        }
    }
}

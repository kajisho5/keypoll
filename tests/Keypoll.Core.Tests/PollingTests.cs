using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class QuestionTests
{
    private static Question Q(QuestionKind kind, int choices = 4, int max = 1, int[]? correct = null, int? limit = null) =>
        new() { Id = "q1", Kind = kind, ChoiceCount = choices, MaxSelections = max, CorrectChoices = correct ?? [], TimeLimitSeconds = limit };

    [Fact]
    public void 正しい設定は通る()
    {
        Assert.Null(Q(QuestionKind.SingleChoice, correct: [2]).Validate());
        Assert.Null(Q(QuestionKind.MultiChoice, choices: 10, max: 3, correct: [1, 10]).Validate());
        Assert.Null(Q(QuestionKind.Number, choices: 0).Validate());
        Assert.Null(Q(QuestionKind.Attendance, choices: 0, limit: 30).Validate());
    }

    [Fact]
    public void おかしな設定は理由つきで断る()
    {
        Assert.NotNull(Q(QuestionKind.SingleChoice, choices: 1).Validate());
        Assert.NotNull(Q(QuestionKind.SingleChoice, choices: 11).Validate());
        Assert.NotNull(Q(QuestionKind.SingleChoice, correct: [5]).Validate());
        Assert.NotNull(Q(QuestionKind.SingleChoice, correct: [1, 2]).Validate());
        Assert.NotNull(Q(QuestionKind.MultiChoice, max: 5).Validate());
        Assert.NotNull(Q(QuestionKind.MultiChoice, max: 2, correct: [1, 2, 3]).Validate());
        Assert.NotNull(Q(QuestionKind.MultiChoice, max: 2, correct: [1, 1]).Validate());
        Assert.NotNull(Q(QuestionKind.Number, limit: 0).Validate());
        Assert.NotNull((Q(QuestionKind.Number) with { Id = " " }).Validate());
    }
}

public class PollRoundTests
{
    private static readonly DateTimeOffset T0 = new(2026, 12, 12, 13, 0, 0, TimeSpan.FromHours(9));
    private static KeyPress P(int id, string v, int sec = 0) => new(id, v, T0.AddSeconds(sec));

    private static PollRound Open(Question q, int keypads = 10)
    {
        var round = new PollRound(q, 1, keypads);
        round.Open(T0);
        return round;
    }

    [Fact]
    public void 一つ選ぶ質問は台ごとに最後の回答を数える()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 4, CorrectChoices = [2] });
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(1, "1")));
        Assert.Equal(AcceptResult.Replaced, round.Accept(P(1, "2", 1)));
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(2, "2")));
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(3, "4")));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "5")));   // 選択肢の外
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "12")));  // 2つ押した
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "")));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "a")));
        Assert.Equal(AcceptResult.RejectedUnknownKeypad, round.Accept(P(11, "1")));

        var tally = round.Tally();
        Assert.Equal([0, 2, 0, 1], tally.ChoiceCounts);
        Assert.Equal(3, tally.Responded);
        Assert.Equal(10, tally.Eligible);
        Assert.Equal(2, tally.CorrectCount);
        Assert.Equal(9, round.Log().Count); // 無効だった入力も残す
    }

    [Fact]
    public void 無効な入力は前の有効な回答を消さない()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 });
        round.Accept(P(1, "3"));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(1, "9", 1)));
        Assert.Equal([0, 0, 1], round.Tally().ChoiceCounts);
    }

    [Fact]
    public void ゼロは10番目の選択肢として数える()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 10 });
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(1, "0")));
        Assert.Equal(1, round.Tally().ChoiceCounts[9]);

        var small = Open(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 4 });
        Assert.Equal(AcceptResult.RejectedInvalid, small.Accept(P(1, "0")));
    }

    [Fact]
    public void 複数選ぶ質問は上限と重複を見る()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.MultiChoice, ChoiceCount = 5, MaxSelections = 2, CorrectChoices = [1, 3] });
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(1, "31")));   // 順番が違っても正解
        Assert.Equal(AcceptResult.Accepted, round.Accept(P(2, "1")));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(3, "123"))); // 選びすぎ
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(3, "11")));  // 同じものを2回
        var tally = round.Tally();
        Assert.Equal([2, 0, 1, 0, 0], tally.ChoiceCounts);
        Assert.Equal(1, tally.CorrectCount);
    }

    [Fact]
    public void 数字の質問は平均と最小と最大を出す()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.Number });
        round.Accept(P(1, "20"));
        round.Accept(P(2, "35.5"));
        round.Accept(P(3, "-4"));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "1.2.3")));
        Assert.Equal(AcceptResult.RejectedInvalid, round.Accept(P(4, "1e9")));
        var tally = round.Tally();
        Assert.Equal(3, tally.Responded);
        Assert.Equal(17.1666, tally.Average!.Value, 3);
        Assert.Equal(-4, tally.Min);
        Assert.Equal(35.5, tally.Max);
        Assert.Empty(tally.ChoiceCounts);
        Assert.Null(tally.CorrectCount);
    }

    [Fact]
    public void 回答が無い数字の質問は平均を出さない()
    {
        var tally = Open(new Question { Id = "q", Kind = QuestionKind.Number }).Tally();
        Assert.Equal(0, tally.Responded);
        Assert.Null(tally.Average);
    }

    [Fact]
    public void 出席確認は何を押しても一台一回()
    {
        var round = Open(new Question { Id = "q", Kind = QuestionKind.Attendance });
        round.Accept(P(1, "1"));
        round.Accept(P(1, "OK"));
        round.Accept(P(2, ""));
        Assert.Equal(2, round.Tally().Responded);
    }

    [Fact]
    public void 開ける前と締め切った後は受け付けない()
    {
        var round = new PollRound(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 2 }, 1, 5);
        Assert.Equal(AcceptResult.RejectedClosed, round.Accept(P(1, "1")));
        round.Open(T0);
        round.Accept(P(1, "1"));
        round.Close(T0.AddSeconds(10));
        Assert.Equal(AcceptResult.RejectedClosed, round.Accept(P(2, "1", 11)));
        Assert.Equal(1, round.Tally().Responded);
        Assert.Throws<InvalidOperationException>(() => round.Open(T0.AddSeconds(20)));
    }

    [Fact]
    public void おかしな質問では作れない()
    {
        Assert.Throws<ArgumentException>(() => new PollRound(new Question { Id = "q", Kind = QuestionKind.SingleChoice, ChoiceCount = 1 }, 1, 5));
    }
}

public class PollHostAndLinkTests
{
    private static readonly Question Single = new() { Id = "s1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 };

    [Fact]
    public void 受信機が未接続なら始めない()
    {
        var host = new PollHost(() => 10, () => false);
        var r = host.Handle(new LinkRequest { Type = "start", Question = Single });
        Assert.False(r.Ok);
        Assert.Contains("受信機", r.Error);
    }

    [Fact]
    public void 機器が投票を受け取れないときは始めずに理由を返す()
    {
        var host = new PollHost(() => 10, () => true, startVoting: _ => throw new DeviceException("まだ作っていません"));
        var r = host.Handle(new LinkRequest { Type = "start", Question = Single });
        Assert.False(r.Ok);
        Assert.Equal("まだ作っていません", r.Error);
        Assert.Empty(host.History());
    }

    [Fact]
    public void 受付中かどうかを答える()
    {
        var host = new PollHost(() => 10, () => true);
        Assert.False(host.IsAccepting);
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = Single }).Ok);
        Assert.True(host.IsAccepting);
        Assert.True(host.Handle(new LinkRequest { Type = "close" }).Ok);
        Assert.False(host.IsAccepting);
    }

    [Fact]
    public void 練習用の機器の投票が集計に入る()
    {
        using var device = new SimulatedDevice(40, SimulatedDevice.SampleIssues);
        var host = new PollHost(() => 40, () => true, startVoting: device.StartVoting, stopVoting: device.StopVoting);
        device.KeyPressed += p => host.Submit(p);
        var q = new Question { Id = "m", Kind = QuestionKind.SingleChoice, ChoiceCount = 4 };
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = q }).Ok);
        var deadline = DateTime.UtcNow.AddSeconds(15);
        while (host.Handle(new LinkRequest { Type = "tally" }).Tally!.Responded < 39 && DateTime.UtcNow < deadline) Thread.Sleep(100);
        var tally = host.Handle(new LinkRequest { Type = "close" }).Tally!;
        Assert.Equal(39, tally.Responded); // 40台のうち、応答しない設定の12番だけが抜ける
        Assert.Equal(39, tally.ChoiceCounts.Sum());
    }

    [Fact]
    public void やり直しは前の回を消さずに次の回として残す()
    {
        var host = new PollHost(() => 10, () => true);
        Assert.False(host.Handle(new LinkRequest { Type = "tally" }).Ok);
        Assert.False(host.Handle(new LinkRequest { Type = "close" }).Ok);

        host.Handle(new LinkRequest { Type = "start", Question = Single });
        Assert.Equal(AcceptResult.Accepted, host.Submit(new KeyPress(1, "2", DateTimeOffset.Now)));
        var second = host.Handle(new LinkRequest { Type = "start", Question = Single });

        Assert.Equal(2, second.Tally!.Round);
        Assert.Equal(0, second.Tally.Responded);
        var history = host.History();
        Assert.Equal(2, history.Count);
        Assert.False(history[0].IsOpen);
        Assert.Equal(1, history[0].Tally().Responded);

        var closed = host.Handle(new LinkRequest { Type = "close" });
        Assert.False(closed.Tally!.IsOpen);
        Assert.Equal(AcceptResult.RejectedClosed, host.Submit(new KeyPress(2, "1", DateTimeOffset.Now)));
    }

    [Fact]
    public void 窓口は形のおかしい通信と知らない頼みごとを断る()
    {
        var host = new PollHost(() => 10, () => true);
        var server = new LinkServer(host.Handle);
        Assert.False(server.Handle("これは JSON ではない").Ok);
        Assert.False(server.Handle("{\"type\":\"shutdown\"}").Ok);
        Assert.False(server.Handle("{\"type\":\"start\"}").Ok);
        Assert.False(server.Handle("{\"type\":\"start\",\"question\":{\"id\":\"x\",\"kind\":\"singleChoice\",\"choiceCount\":99}}").Ok);
        Assert.False(server.Handle(new string('a', LinkProtocol.MaxMessageChars + 1)).Ok);
        Assert.True(server.Handle("{\"type\":\"status\"}").Ok);
    }

    [Fact]
    public async Task 名前付きパイプ越しに始めて集計を受け取れる()
    {
        var pipeName = $"keypoll-test-{Guid.NewGuid():N}";
        var host = new PollHost(() => 100, () => true);
        await using var server = new LinkServer(host.Handle, pipeName);
        server.Start();
        await using var client = await LinkClient.ConnectAsync(pipeName, 5000);

        var status = await client.SendAsync(new LinkRequest { Type = "status" });
        Assert.True(status.Ok);
        Assert.Equal(100, status.KeypadCount);
        Assert.True(status.DeviceConnected);

        var start = await client.SendAsync(new LinkRequest { Type = "start", Question = Single with { CorrectChoices = [3] } });
        Assert.True(start.Ok);
        host.Submit(new KeyPress(7, "3", DateTimeOffset.Now));
        host.Submit(new KeyPress(8, "1", DateTimeOffset.Now));

        var tally = await client.SendAsync(new LinkRequest { Type = "tally" });
        Assert.Equal([1, 0, 1], tally.Tally!.ChoiceCounts);
        Assert.Equal(1, tally.Tally.CorrectCount);
        Assert.True(tally.Tally.IsOpen);

        var bad = await client.SendAsync(new LinkRequest { Type = "reboot" });
        Assert.False(bad.Ok);
    }

    [Fact]
    public async Task 頼みごとの処理が失敗しても_理由を返して記録し_窓口は開いたまま()
    {
        var pipeName = $"keypoll-test-{Guid.NewGuid():N}";
        var problems = new System.Collections.Concurrent.ConcurrentQueue<string>();
        var fail = true;
        await using var server = new LinkServer(
            _ => fail ? throw new InvalidOperationException("中で失敗") : new LinkResponse { Ok = true }, pipeName, problems.Enqueue);
        server.Start();

        await using (var first = await LinkClient.ConnectAsync(pipeName, 5000))
        {
            var reply = await first.SendAsync(new LinkRequest { Type = "status" });
            Assert.False(reply.Ok);
            Assert.Contains("中で失敗", reply.Error);
        }
        Assert.Contains("中で失敗", Assert.Single(problems));

        fail = false;
        await using var second = await LinkClient.ConnectAsync(pipeName, 5000);
        Assert.True((await second.SendAsync(new LinkRequest { Type = "status" })).Ok);
    }

    [Fact]
    public async Task 受信機アプリが起動していなければ時間切れになる()
    {
        await Assert.ThrowsAsync<TimeoutException>(() => LinkClient.ConnectAsync($"keypoll-none-{Guid.NewGuid():N}", 300));
    }
}

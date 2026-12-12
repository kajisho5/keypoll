using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class ReceiverScanTests
{
    private static EquipmentKit Kit(string name, int baseId, string address) => new(name, baseId, address, 1, 100);

    [Fact]
    public void 組の番号とアドレスを同じ並びでつなぐ()
    {
        var (plan, problem) = ReceiverScan.Plan(EquipmentKit.Defaults);
        Assert.Null(problem);
        Assert.Equal("2,3,4", plan!.BaseIds);
        Assert.Equal("192.168.1.12,192.168.1.13,192.168.1.14", plan.Addresses);
        Assert.Empty(plan.LeftOut);
    }

    [Fact]
    public void 組が無ければ探さない()
    {
        var (plan, problem) = ReceiverScan.Plan([]);
        Assert.Null(plan);
        Assert.NotNull(problem);
    }

    [Fact]
    public void 同じ番号の組は最初のアドレスだけ渡し_答えが来たら両方を返す()
    {
        IReadOnlyList<EquipmentKit> kits = [Kit("東の組", 2, "192.0.2.12"), Kit("西の組", 2, "192.0.2.22"), Kit("南の組", 3, "192.0.2.13")];
        var (plan, _) = ReceiverScan.Plan(kits);
        Assert.Equal("2,3", plan!.BaseIds);
        Assert.Equal("192.0.2.12,192.0.2.13", plan.Addresses);
        Assert.Equal(["東の組", "西の組"], ReceiverScan.Matches(kits, 2).Select(k => k.Name));
        Assert.Empty(ReceiverScan.Matches(kits, 9));
    }

    [Fact]
    public void 番号が9つ以上あれば_8つまで渡して残りを知らせる()
    {
        IReadOnlyList<EquipmentKit> kits = [.. Enumerable.Range(1, 10).Select(i => Kit($"組 {i}", i, $"192.0.2.{i}"))];
        var (plan, _) = ReceiverScan.Plan(kits);
        Assert.Equal(ReceiverScan.MaxTargets, plan!.Asked.Count);
        Assert.Equal("1,2,3,4,5,6,7,8", plan.BaseIds);
        Assert.Equal(["組 9", "組 10"], plan.LeftOut.Select(k => k.Name));
    }

    [Fact]
    public void 状態の数字を言葉にする()
    {
        Assert.Equal("つながりました", ReceiverScan.StateText(1));
        Assert.Equal("受信機が見つかりません", ReceiverScan.StateText(-2));
        Assert.Equal("状態 7", ReceiverScan.StateText(7));
    }
}

public class CheckVoteSwitchTests
{
    [Fact]
    public void 機器チェック中に投票を始めると_チェックを止めて_終わったら再開する()
    {
        var s = new CheckVoteSwitch();
        s.CheckStarted();
        Assert.True(s.VoteStarting());
        Assert.False(s.CheckRunning);
        Assert.True(s.CheckWaiting);
        Assert.True(s.VoteStopped());
        Assert.False(s.CheckWaiting);
        Assert.False(s.Voting);
    }

    [Fact]
    public void 機器チェックをしていなければ_投票の前後で何もしない()
    {
        var s = new CheckVoteSwitch();
        Assert.False(s.VoteStarting());
        Assert.False(s.VoteStopped());
    }

    [Fact]
    public void 投票の受付中は機器チェックを始められない()
    {
        var s = new CheckVoteSwitch();
        Assert.Null(s.CannotStartCheck);
        s.VoteStarting();
        Assert.NotNull(s.CannotStartCheck);
        s.VoteStopped();
        Assert.Null(s.CannotStartCheck);
    }

    [Fact]
    public void 続けて次の投票を始めても_止めてあるチェックは最後の投票のあとで再開する()
    {
        var s = new CheckVoteSwitch();
        s.CheckStarted();
        Assert.True(s.VoteStarting());
        Assert.False(s.VoteStarting()); // 前の投票を止めずに次を始めた。チェックはもう止めてある
        Assert.True(s.CheckWaiting);
        Assert.True(s.VoteStopped());
    }

    [Fact]
    public void 投票の間に機器チェックを終えたら_投票のあとで再開しない()
    {
        var s = new CheckVoteSwitch();
        s.CheckStarted();
        s.VoteStarting();
        s.CheckStopped();
        Assert.False(s.VoteStopped());
    }
}

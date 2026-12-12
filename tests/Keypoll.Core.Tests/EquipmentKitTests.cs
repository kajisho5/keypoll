using System.Text.Json;
using Keypoll.Core;

namespace Keypoll.Core.Tests;

/// <summary>キーパッドの番号が 1 から始まらない組（例：1001〜1100）の扱い。</summary>
public class FirstKeypadTests
{
    private static readonly DateTimeOffset T0 = new(2026, 12, 13, 13, 0, 0, TimeSpan.FromHours(9));
    private static KeypadReading R(int id, double volts = 2.8) => new(id, volts, 70, T0);

    [Fact]
    public void 機器チェックは_最初の番号から台数ぶんを受ける()
    {
        var board = new CheckBoard(220, new Thresholds(), firstKeypad: 1001);
        Assert.Equal(1001, board.FirstKeypad);
        Assert.Equal(1220, board.LastKeypad);
        Assert.Equal(3, board.CaseCount);
        Assert.Equal((1001, 1100), board.CaseRange(0));
        Assert.Equal((1201, 1220), board.CaseRange(2));
        Assert.Equal(1001, board.AllStates()[0].KeyId);

        board.Begin();
        Assert.True(board.Apply(R(1001)));
        Assert.True(board.Apply(R(1220, volts: 1.9)));
        Assert.False(board.Apply(R(1)));     // 1 番からの組のキーパッドが混ざった
        Assert.False(board.Apply(R(1221)));
        Assert.Equal([1, 1221], board.OutOfRangeIds);
        board.End();

        Assert.Equal(Verdict.Ok, board.CaseStates(0)[0].Verdict);
        var last = board.CaseStates(2);
        Assert.Equal(20, last.Count);
        Assert.Equal(1220, last[^1].KeyId);
        Assert.Equal(Verdict.Stop, last[^1].Verdict);
        var cases = board.Cases();
        Assert.Equal((1101, 1200), (cases[1].From, cases[1].To));
        Assert.Equal(99, cases[0].StopCount);  // 応答が無かった台
        Assert.Equal(2, board.Summary().Responded);

        board.ResetCase(2);
        Assert.Equal(Verdict.Waiting, board.CaseStates(2)[^1].Verdict);
        Assert.Equal(Verdict.Ok, board.CaseStates(0)[0].Verdict);
    }

    [Theory]
    [InlineData(0, 100)]      // 0 番からは始められない
    [InlineData(9001, 1000)]  // 10000 番まで行ってしまう
    [InlineData(1, 1001)]     // 台数が多すぎる
    [InlineData(1, 0)]
    public void 番号の範囲がおかしければ断る(int first, int count)
    {
        Assert.NotNull(CheckBoard.RangeProblem(first, count));
        Assert.Throws<ArgumentOutOfRangeException>(() => new CheckBoard(count, new Thresholds(), first));
    }

    [Fact]
    public void 範囲の端は通る()
    {
        Assert.Null(CheckBoard.RangeProblem(1, 1000));
        Assert.Null(CheckBoard.RangeProblem(9000, 1000));
        Assert.Null(CheckBoard.RangeProblem(1001, 100));
    }

    [Fact]
    public void 投票は_範囲の中の番号だけを数える()
    {
        var q = new Question { Id = "q1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 };
        var host = new PollHost(() => 100, () => true, firstKeypad: () => 1001);
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = q }).Ok);
        Assert.Equal(AcceptResult.Accepted, host.Submit(new KeyPress(1001, "1", T0)));
        Assert.Equal(AcceptResult.Accepted, host.Submit(new KeyPress(1100, "2", T0)));
        Assert.Equal(AcceptResult.RejectedUnknownKeypad, host.Submit(new KeyPress(1, "1", T0)));
        Assert.Equal(AcceptResult.RejectedUnknownKeypad, host.Submit(new KeyPress(1101, "1", T0)));
        var tally = host.Handle(new LinkRequest { Type = "close" }).Tally!;
        Assert.Equal(2, tally.Responded);
        Assert.Equal(100, tally.Eligible);
        // 書き出しには本当の番号が出る
        var answers = PollExport.BuildAnswers(host.History());
        Assert.Contains(",1001,", answers);
        Assert.Contains(",1100,", answers);
    }

    [Fact]
    public void 練習用の機器は_最初の番号から応答する()
    {
        var overrides = new Dictionary<int, (double, int)?> { [2] = null };  // 2 台目は応答しない
        using var device = new SimulatedDevice(3, overrides, firstKeypad: 1001);
        var ids = new List<int>();
        device.ReadingReceived += r => ids.Add(r.KeyId);
        device.EmitAll();
        Assert.Equal([1001, 1003], ids);
    }

    [Fact]
    public void 名簿は_1001番からの番号も読める()
    {
        var (roster, problems) = Roster.Parse("番号,名前\n1001,架空 太郎\n9999,見本 次郎\n");
        Assert.Empty(problems);
        Assert.Equal("架空 太郎", roster!.Find(1001)!.Name);
        var (none, bad) = Roster.Parse("10000,試験 花子\n");
        Assert.Null(none);
        Assert.Contains("1 から 9999 の範囲の外", Assert.Single(bad));
    }

    [Fact]
    public void チェック結果の書き出しは_ケースの区切りが最初の番号から始まる()
    {
        var csv = CsvExport.Build([new KeypadState(1150, Verdict.Ok, Cause.None, null)], null, 1001);
        Assert.Contains("1150,,,1101-1200,", csv);
        // 今までどおり（1 番から）
        Assert.Contains("150,,,101-200,", CsvExport.Build([new KeypadState(150, Verdict.Ok, Cause.None, null)]));
    }
}

public class EquipmentKitTests
{
    private static readonly EquipmentKit Kit = new("見本の組", 2, "192.168.1.12", 1, 300);

    [Fact]
    public void ボタンの文に_受信機とキーパッドの範囲が出る()
    {
        Assert.Equal(300, Kit.LastKeypad);
        Assert.Equal("見本の組　受信機 2番　キーパッド 1〜300", Kit.Label);
        Assert.Equal("キーパッド 1001〜1100", (Kit with { FirstKeypad = 1001, KeypadCount = 100 }).Label.Split('　')[2]);
    }

    [Fact]
    public void 最初から入っている組は_どれも使える値()
    {
        Assert.Equal(3, EquipmentKit.Defaults.Count);
        Assert.All(EquipmentKit.Defaults, k => Assert.Null(k.Validate()));
        Assert.Equal(EquipmentKit.Defaults.Count, EquipmentKit.Defaults.Select(k => k.Name).Distinct().Count());
    }

    [Fact]
    public void おかしな値は理由つきで断る()
    {
        Assert.NotNull((Kit with { Name = " " }).Validate());
        Assert.NotNull((Kit with { Name = new string('あ', 21) }).Validate());
        Assert.NotNull((Kit with { BaseId = 0 }).Validate());
        Assert.NotNull((Kit with { BaseId = 33 }).Validate());
        Assert.NotNull((Kit with { Address = "" }).Validate());
        Assert.NotNull((Kit with { FirstKeypad = 0 }).Validate());
        Assert.NotNull((Kit with { KeypadCount = 1001 }).Validate());
    }

    [Fact]
    public void 同じ名前は入れ替え_新しい名前は後ろに足す()
    {
        var (kits, problem) = EquipmentKit.Put([Kit], Kit with { Name = " 見本の組 ", KeypadCount = 350 });
        Assert.Null(problem);
        Assert.Equal(350, Assert.Single(kits!).KeypadCount);

        (kits, problem) = EquipmentKit.Put(kits!, new EquipmentKit("別の組", 3, " 192.168.1.13 ", 1001, 100));
        Assert.Null(problem);
        Assert.Equal(["見本の組", "別の組"], kits!.Select(k => k.Name));
        Assert.Equal("192.168.1.13", kits![1].Address);

        (kits, problem) = EquipmentKit.Put([Kit], Kit with { Name = "だめな組", BaseId = 0 });
        Assert.Null(kits);
        Assert.Contains("受信機の番号", problem);
    }

    [Fact]
    public void 組は決まった数までしか足せない()
    {
        IReadOnlyList<EquipmentKit> kits = [.. Enumerable.Range(1, EquipmentKit.MaxKits).Select(i => Kit with { Name = "組" + i })];
        var (added, problem) = EquipmentKit.Put(kits, Kit with { Name = "あふれる組" });
        Assert.Null(added);
        Assert.Contains("個までです", problem);
        // いっぱいでも、同じ名前の入れ替えはできる
        Assert.NotNull(EquipmentKit.Put(kits, Kit with { Name = "組1", KeypadCount = 10 }).Kits);
    }

    [Fact]
    public void 設定ファイルに書いて読み戻せる()
    {
        var json = JsonSerializer.Serialize<IReadOnlyList<EquipmentKit>>([Kit]);
        Assert.DoesNotContain("Label", json);
        var back = JsonSerializer.Deserialize<IReadOnlyList<EquipmentKit>>(json);
        Assert.Equal(Kit, Assert.Single(back!));
    }
}

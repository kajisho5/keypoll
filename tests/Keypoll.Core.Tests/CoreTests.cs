using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class JudgeTests
{
    private static readonly Thresholds T = new() { RfWarnBelow = 25 };
    private static KeypadReading R(double v, int rf) => new(1, v, rf, DateTimeOffset.UnixEpoch);

    [Theory]
    [InlineData(2.80, 70, Verdict.Ok, Cause.None)]
    [InlineData(2.30, 70, Verdict.Ok, Cause.None)]          // 境目ちょうどは注意にしない
    [InlineData(2.29, 70, Verdict.Warn, Cause.BatteryLow)]
    [InlineData(2.00, 70, Verdict.Warn, Cause.BatteryLow)]  // 境目ちょうどは使えないにしない
    [InlineData(1.99, 70, Verdict.Stop, Cause.BatteryEmpty)]
    [InlineData(2.80, 24, Verdict.Warn, Cause.SignalWeak)]
    [InlineData(2.80, 25, Verdict.Ok, Cause.None)]
    [InlineData(1.90, 10, Verdict.Stop, Cause.BatteryEmpty)] // 電池切れを電波より優先
    [InlineData(2.20, 10, Verdict.Warn, Cause.BatteryLow)]
    public void 判定はしきい値どおり(double volts, int rf, Verdict verdict, Cause cause)
    {
        Assert.Equal((verdict, cause), Judge.Evaluate(R(volts, rf), T));
    }

    [Fact]
    public void 電波のしきい値が無ければ電波では判定しない()
    {
        Assert.Equal((Verdict.Ok, Cause.None), Judge.Evaluate(R(2.8, 0), new Thresholds()));
    }

    [Fact]
    public void しきい値の大小が逆なら断る()
    {
        var bad = new Thresholds { BatteryWarnVolts = 2.0, BatteryStopVolts = 2.5 };
        Assert.Throws<ArgumentException>(() => Judge.Evaluate(R(2.8, 50), bad));
    }
}

public class CheckBoardTests
{
    private static readonly Thresholds T = new() { RfWarnBelow = 25 };
    private static KeypadReading R(int id, double v = 2.8, int rf = 70) => new(id, v, rf, DateTimeOffset.UnixEpoch);

    [Theory]
    [InlineData(0)]
    [InlineData(1001)]
    public void 台数の範囲外は断る(int count)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new CheckBoard(count, T));
    }

    [Theory]
    [InlineData(1, 1)]
    [InlineData(100, 1)]
    [InlineData(101, 2)]
    [InlineData(250, 3)]
    [InlineData(1000, 10)]
    public void ケースの数は100台ごと(int count, int cases)
    {
        Assert.Equal(cases, new CheckBoard(count, T).CaseCount);
    }

    [Fact]
    public void 最後のケースは台数で切れる()
    {
        var board = new CheckBoard(250, T);
        Assert.Equal((201, 250), board.CaseRange(2));
        Assert.Equal(50, board.CaseStates(2).Count);
        Assert.Throws<ArgumentOutOfRangeException>(() => board.CaseRange(3));
    }

    [Fact]
    public void チェック前の応答は捨てる()
    {
        var board = new CheckBoard(10, T);
        Assert.False(board.Apply(R(1)));
        Assert.All(board.AllStates(), s => Assert.Equal(Verdict.NotChecked, s.Verdict));
    }

    [Fact]
    public void 始めると応答待ちになり終えると未応答は使えないになる()
    {
        var board = new CheckBoard(5, T);
        board.Begin();
        Assert.All(board.AllStates(), s => Assert.Equal(Verdict.Waiting, s.Verdict));
        Assert.True(board.Apply(R(1)));
        Assert.True(board.Apply(R(2, v: 2.1)));
        Assert.True(board.Apply(R(3, v: 1.5)));
        board.End();

        var s = board.AllStates();
        Assert.Equal(Verdict.Ok, s[0].Verdict);
        Assert.Equal((Verdict.Warn, Cause.BatteryLow), (s[1].Verdict, s[1].Cause));
        Assert.Equal((Verdict.Stop, Cause.BatteryEmpty), (s[2].Verdict, s[2].Cause));
        Assert.Equal((Verdict.Stop, Cause.NoResponse), (s[3].Verdict, s[3].Cause));
        Assert.Equal((Verdict.Stop, Cause.NoResponse), (s[4].Verdict, s[4].Cause));
        Assert.Equal(new BoardSummary(5, 3, 3, 1, 0), board.Summary());
        Assert.False(board.IsChecking);
    }

    [Fact]
    public void 台数の外の番号は別に覚える()
    {
        var board = new CheckBoard(100, T);
        board.Begin();
        Assert.False(board.Apply(R(150)));
        Assert.False(board.Apply(R(0)));
        Assert.Equal([0, 150], board.OutOfRangeIds);
        Assert.Equal(0, board.Summary().Responded);
    }

    [Fact]
    public void ケースごとの集計が合う()
    {
        var board = new CheckBoard(1000, T);
        board.Begin();
        using var device = new SimulatedDevice(1000, SimulatedDevice.SampleIssues);
        device.ReadingReceived += r => board.Apply(r);
        device.EmitAll();
        board.End();

        var cases = board.Cases();
        Assert.Equal(10, cases.Count);
        Assert.Equal((3, 2), (cases[0].StopCount, cases[0].WarnCount));
        Assert.Equal((1, 0), (cases[3].StopCount, cases[3].WarnCount));
        Assert.Equal((0, 2), (cases[6].StopCount, cases[6].WarnCount));
        Assert.Equal((1, 0), (cases[9].StopCount, cases[9].WarnCount));
        Assert.Equal(new BoardSummary(1000, 997, 5, 4, 0), board.Summary());
    }

    [Fact]
    public void 架空の応答はどの台も問題なしの範囲に入る()
    {
        var board = new CheckBoard(1000, T);
        board.Begin();
        using var device = new SimulatedDevice(1000);
        device.ReadingReceived += r => board.Apply(r);
        device.EmitAll();
        board.End();
        Assert.Equal(new BoardSummary(1000, 1000, 0, 0, 0), board.Summary());
    }

    [Fact]
    public void ケースだけ応答待ちに戻せる()
    {
        var board = new CheckBoard(200, T);
        board.Begin();
        board.Apply(R(5));
        board.Apply(R(150));
        board.End();
        board.ResetCase(0);

        Assert.Equal(Verdict.Waiting, board.CaseStates(0)[4].Verdict);
        Assert.Equal(Verdict.Ok, board.CaseStates(1)[49].Verdict);
        Assert.True(board.IsChecking);
    }

    [Fact]
    public void しきい値を変えると応答済みの台を判定し直す()
    {
        var board = new CheckBoard(3, T);
        board.Begin();
        board.Apply(R(1, v: 2.4));
        board.End();
        board.SetThresholds(new Thresholds { BatteryWarnVolts = 2.5, BatteryStopVolts = 2.0 });

        var s = board.AllStates();
        Assert.Equal((Verdict.Warn, Cause.BatteryLow), (s[0].Verdict, s[0].Cause));
        Assert.Equal((Verdict.Stop, Cause.NoResponse), (s[1].Verdict, s[1].Cause)); // 応答なしはそのまま
    }
}

public class CsvExportTests
{
    [Fact]
    public void 見出しと行が決まった形で出る()
    {
        var at = new DateTimeOffset(2026, 12, 12, 13, 42, 5, TimeSpan.FromHours(9));
        var states = new[]
        {
            new KeypadState(101, Verdict.Warn, Cause.BatteryLow, new KeypadReading(101, 2.18, 64, at)),
            new KeypadState(102, Verdict.Stop, Cause.NoResponse, null),
        };
        var csv = CsvExport.Build(states);
        Assert.Equal(
            "番号,名前,所属,ケース,判定,原因,電池(V),電波,受信時刻\r\n" +
            "101,,,101-200,注意,電池 少,2.18,64,2026-12-12 13:42:05\r\n" +
            "102,,,101-200,使えない,応答なし,,,\r\n", csv);
    }

    [Fact]
    public void ファイルはBOMつきで書く()
    {
        var path = Path.Combine(Path.GetTempPath(), $"keypoll-{Guid.NewGuid():N}.csv");
        try
        {
            CsvExport.Write(path, [new KeypadState(1, Verdict.Ok, Cause.None, null)]);
            var bytes = File.ReadAllBytes(path);
            Assert.Equal([0xEF, 0xBB, 0xBF], bytes[..3]);
        }
        finally
        {
            File.Delete(path);
        }
    }
}

public class RosterTests
{
    [Fact]
    public void 見出しつきの名簿を読める()
    {
        var (roster, problems) = Roster.Parse("\uFEFF番号,名前,所属\r\n1,架空 太郎,営業部\r\n2,\"試験, 花子\",\r\n\r\n10,見本 次郎\r\n");
        Assert.Empty(problems);
        Assert.Equal(3, roster!.Count);
        Assert.Equal(new RosterEntry(1, "架空 太郎", "営業部"), roster.Find(1));
        Assert.Equal("試験, 花子", roster.Find(2)!.Name);
        Assert.Equal("", roster.Find(10)!.Group);
        Assert.Null(roster.Find(3));
    }

    [Fact]
    public void 問題のある行は行番号つきで知らせて全体を断る()
    {
        var (roster, problems) = Roster.Parse("番号,名前\n1,架空 太郎\n1,見本 次郎\nx,試験 花子\n10000,範囲 外\n5,\n");
        Assert.Null(roster);
        Assert.Equal(4, problems.Count);
        Assert.Contains("3行目", problems[0]);
        Assert.Contains("4行目", problems[1]);
        Assert.Contains("5行目", problems[2]);
        Assert.Contains("6行目", problems[3]);
    }

    [Fact]
    public void 空の名簿は断る()
    {
        Assert.Null(Roster.Parse("番号,名前\n").Roster);
        Assert.Null(Roster.Parse("").Roster);
    }

    [Fact]
    public void ShiftJISのファイルも読める()
    {
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        var path = Path.Combine(Path.GetTempPath(), $"keypoll-{Guid.NewGuid():N}.csv");
        try
        {
            File.WriteAllBytes(path, System.Text.Encoding.GetEncoding(932).GetBytes("番号,名前\r\n1,架空 太郎\r\n"));
            var (roster, problems) = Roster.Load(path);
            Assert.Empty(problems);
            Assert.Equal("架空 太郎", roster!.Find(1)!.Name);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void 書き出しは名前を入れ式になる文字を無害にする()
    {
        var roster = new Roster([new RosterEntry(1, "=SUM(A1)", "営業,一課")]);
        var csv = CsvExport.Build([new KeypadState(1, Verdict.Ok, Cause.None, null)], roster);
        Assert.Contains("1,'=SUM(A1),\"営業,一課\",1-100,問題なし", csv);
    }
}

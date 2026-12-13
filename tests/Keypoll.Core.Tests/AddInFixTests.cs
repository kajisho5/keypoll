using Keypoll.PowerPointAddIn;

namespace Keypoll.Core.Tests;

/// <summary>アドインのうち、PowerPoint に触らない決め方のテスト。</summary>
public class AddInFixTests
{
    private static readonly DateTime Due = new(2026, 12, 13, 10, 0, 30, DateTimeKind.Utc);

    [Theory]
    [InlineData(-5.0, false)] // 時間が来る 5 秒前に閉じた：メイン PC が締切を押した
    [InlineData(-1.1, false)]
    [InlineData(-1.0, true)] // 残りの秒数は切り上げなので、1 秒までは早く来る
    [InlineData(0.0, true)]
    [InlineData(0.4, true)] // 0.4 秒ごとの集計で気づく
    [InlineData(60.0, true)]
    public void バックアップは_時間が来てから閉じた受付を_時間切れとみなす(double secondsFromDue, bool expected)
    {
        Assert.Equal(expected, QuestionSpec.ClosedByTimeLimit(Due, Due.AddSeconds(secondsFromDue)));
    }

    [Fact]
    public void バックアップは_受付中を一度も見ていない質問を_時間切れとみなさない()
    {
        // 見はじめたときにもう閉じていた受付（前の回の結果など）は、時間切れかどうか分からない
        Assert.False(QuestionSpec.ClosedByTimeLimit(null, Due));
    }
}

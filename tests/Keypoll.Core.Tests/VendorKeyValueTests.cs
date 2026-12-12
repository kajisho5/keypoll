using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class VendorKeyValueTests
{
    [Theory]
    [InlineData("3", "3")]
    [InlineData(" 3 ", "3")]
    [InlineData("C", "3")]
    [InlineData("c", "3")]
    [InlineData("J", "0")]
    [InlineData("135", "135")]
    [InlineData("ACE", "135")]
    [InlineData("1,3,5", "135")]
    [InlineData("A;C;E", "135")]
    [InlineData("", "")]
    public void 選ぶ質問は数字でも英字でも読める(string raw, string expected)
    {
        Assert.Equal(expected, VendorKeyValue.Normalize(QuestionKind.SingleChoice, raw));
        Assert.Equal(expected, VendorKeyValue.Normalize(QuestionKind.MultiChoice, raw));
    }

    [Theory]
    [InlineData("K")]
    [InlineData("3.5")]
    [InlineData("OK")]
    public void 読めない文字はそのまま返す(string raw) =>
        Assert.Equal(raw, VendorKeyValue.Normalize(QuestionKind.SingleChoice, raw));

    [Fact]
    public void 数字入力と出席確認は前後の空白だけ取る()
    {
        Assert.Equal("42.5", VendorKeyValue.Normalize(QuestionKind.Number, " 42.5 "));
        Assert.Equal("-3", VendorKeyValue.Normalize(QuestionKind.Number, "-3"));
        Assert.Equal("A", VendorKeyValue.Normalize(QuestionKind.Attendance, "A"));
        Assert.Equal("", VendorKeyValue.Normalize(QuestionKind.Attendance, null));
    }

    [Fact]
    public void そろえた文字は集計で読める()
    {
        var q = new Question { Id = "q", Kind = QuestionKind.MultiChoice, ChoiceCount = 10, MaxSelections = 3 };
        var round = new PollRound(q, 1, 10);
        round.Open(DateTimeOffset.UnixEpoch);
        Assert.Equal(AcceptResult.Accepted, round.Accept(new KeyPress(1, VendorKeyValue.Normalize(q.Kind, "A,C,J"), DateTimeOffset.UnixEpoch)));
        var tally = round.Tally();
        Assert.Equal(1, tally.ChoiceCounts[0]);
        Assert.Equal(1, tally.ChoiceCounts[2]);
        Assert.Equal(1, tally.ChoiceCounts[9]);
    }
}

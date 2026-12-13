using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using Keypoll.Core;
using Keypoll.PowerPointAddIn;

namespace Keypoll.Core.Tests;

public class LanLinkTests
{
    private const string Key = "kagi-mihon-2468";
    private static readonly Question Single = new() { Id = "q1", Kind = QuestionKind.SingleChoice, ChoiceCount = 3 };
    private static readonly Question Other = new() { Id = "q2", Kind = QuestionKind.SingleChoice, ChoiceCount = 4 };

    /// <summary>アドインと同じ手順で、LAN の窓口に1回だけ頼む。</summary>
    private static async Task<LinkResponse?> AskAsync(int port, string key, string json, string? macOverride = null)
    {
        using var client = new TcpClient();
        await client.ConnectAsync(IPAddress.Loopback, port);
        var stream = client.GetStream();
        var nonce = await LinkProtocol.ReadLineAsync(stream, CancellationToken.None);
        Assert.NotNull(nonce);
        await LinkProtocol.WriteLineAsync(stream, json, CancellationToken.None);
        await LinkProtocol.WriteLineAsync(stream, macOverride ?? LinkSettings.Mac(key, nonce, json), CancellationToken.None);
        var line = await LinkProtocol.ReadLineAsync(stream, CancellationToken.None);
        return line is null ? null : JsonSerializer.Deserialize<LinkResponse>(line, LinkProtocol.Json);
    }

    [Fact]
    public void 確かめの値は受信機アプリとアドインで同じになる()
    {
        var nonce = LanLink.NewNonce();
        const string line = "{\"type\":\"start\",\"question\":{\"id\":\"あ\\\"い\"}}";
        Assert.Equal(LanLink.Mac(Key, nonce, line), LinkSettings.Mac(Key, nonce, line));
        Assert.True(LanLink.MacMatches(Key, nonce, line, LinkSettings.Mac(Key, nonce, line)));
        Assert.False(LanLink.MacMatches(Key, nonce, line + " ", LinkSettings.Mac(Key, nonce, line)));
        Assert.False(LanLink.MacMatches(Key, LanLink.NewNonce(), line, LinkSettings.Mac(Key, nonce, line)));
        Assert.False(LanLink.MacMatches(Key, nonce, line, "これは値ではない"));
        Assert.Equal(LanLink.DefaultPort, LinkSettings.DefaultPort);
        Assert.Equal(LanLink.MaxKeyLength, LinkSettings.MaxKeyLength);
    }

    [Fact]
    public void 合言葉とポート番号の決まり()
    {
        Assert.Null(LanLink.ValidateKey(LanLink.NewKey()));
        Assert.NotEqual(LanLink.NewKey(), LanLink.NewKey());
        Assert.NotNull(LanLink.ValidateKey(""));
        Assert.NotNull(LanLink.ValidateKey("12345"));
        Assert.NotNull(LanLink.ValidateKey("aaa bbb ccc"));
        Assert.NotNull(LanLink.ValidateKey("あいうえおかき"));
        Assert.NotNull(LanLink.ValidateKey(new string('a', 65)));
        Assert.Null(LanLink.ValidatePort(47611));
        Assert.NotNull(LanLink.ValidatePort(80));
        Assert.NotNull(LanLink.ValidatePort(70000));
    }

    [Fact]
    public async Task 合言葉が合えば通り_合わなければ断る()
    {
        var host = new PollHost(() => 50, () => true);
        await using var server = new LanLinkServer(host.Handle, 0, Key, IPAddress.Loopback);
        server.Start();

        var status = await AskAsync(server.Port, Key, QuestionSpec.StatusJson);
        Assert.True(status!.Ok);
        Assert.Equal(50, status.KeypadCount);

        var spec = QuestionSpec.Create("lan-q", SpecKind.SingleChoice, 4);
        Assert.True((await AskAsync(server.Port, Key, spec.ToStartJson(true)))!.Ok);
        host.Submit(new KeyPress(3, "2", DateTimeOffset.Now));
        var tally = await AskAsync(server.Port, Key, QuestionSpec.TallyJsonFor("lan-q"));
        Assert.Equal([0, 1, 0, 0], tally!.Tally!.ChoiceCounts);

        // 合言葉が違う：断られ、受付にも触れない
        var wrong = await AskAsync(server.Port, "chigau-kagi-000", QuestionSpec.CloseJson);
        Assert.False(wrong!.Ok);
        Assert.Contains("合言葉", wrong.Error);
        Assert.True(host.History()[^1].IsOpen);
        // 確かめの値がでたらめ
        Assert.False((await AskAsync(server.Port, Key, QuestionSpec.CloseJson, "0000"))!.Ok);
        Assert.True(host.History()[^1].IsOpen);
        // 合言葉は合っていても、知らない頼みごとは断る
        Assert.False((await AskAsync(server.Port, Key, "{\"type\":\"shutdown\"}"))!.Ok);

        Assert.True((await AskAsync(server.Port, Key, QuestionSpec.CloseJsonFor("lan-q")))!.Ok);
        Assert.False(host.History()[^1].IsOpen);
    }

    [Fact]
    public async Task 何も送ってこない相手は時間で切り_ほかの相手は使い続けられる()
    {
        var host = new PollHost(() => 10, () => true);
        await using var server = new LanLinkServer(host.Handle, 0, Key, IPAddress.Loopback);
        server.Start();
        using var silent = new TcpClient();
        await silent.ConnectAsync(IPAddress.Loopback, server.Port);
        // 大きすぎる1行を送りつける相手
        using var noisy = new TcpClient();
        await noisy.ConnectAsync(IPAddress.Loopback, server.Port);
        var junk = Encoding.UTF8.GetBytes(new string('x', LinkProtocol.MaxMessageChars * 3 + 10));
        try
        {
            await noisy.GetStream().WriteAsync(junk);
        }
        catch (IOException)
        {
            // 途中で切られてもよい
        }
        Assert.True((await AskAsync(server.Port, Key, QuestionSpec.StatusJson))!.Ok);
    }

    [Fact]
    public void 同じ質問がもう受付中なら_合流してやり直さない()
    {
        var host = new PollHost(() => 10, () => true);
        Assert.True(host.Handle(new LinkRequest { Type = "start", Question = Single, Join = true }).Ok);
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));

        var joined = host.Handle(new LinkRequest { Type = "start", Question = Single, Join = true });
        Assert.True(joined.Ok);
        Assert.Equal(1, joined.Tally!.Round);
        Assert.Equal(1, joined.Tally.Responded);
        Assert.Single(host.History());

        // 締め切ったあとの合流は、やり直さずに、締め切った回の集計を返す（空の回で結果を隠さない）
        host.Handle(new LinkRequest { Type = "close" });
        var late = host.Handle(new LinkRequest { Type = "start", Question = Single, Join = true });
        Assert.True(late.Ok);
        Assert.Equal(1, late.Tally!.Round);
        Assert.False(late.Tally.IsOpen);
        Assert.Equal(1, late.Tally.Responded);
        Assert.Single(host.History());

        // やり直すのは、合流ではない受付開始だけ
        Assert.Equal(2, host.Handle(new LinkRequest { Type = "start", Question = Single }).Tally!.Round);
    }

    [Fact]
    public void 質問を名指しした締切は_別の質問の受付を閉じない()
    {
        var host = new PollHost(() => 10, () => true);
        host.Handle(new LinkRequest { Type = "start", Question = Single });
        host.Submit(new KeyPress(1, "3", DateTimeOffset.Now));
        host.Handle(new LinkRequest { Type = "start", Question = Other }); // メイン PC は次の質問に進んだ

        // 遅れているもう1台が、前の質問の締切を送ってきた
        var late = host.Handle(new LinkRequest { Type = "close", QuestionId = "q1" });
        Assert.True(late.Ok);
        Assert.Equal("q1", late.Tally!.QuestionId);
        Assert.False(late.Tally.IsOpen);
        Assert.Equal(1, late.Tally.Responded);
        Assert.True(host.History()[^1].IsOpen); // 今の質問は受付中のまま

        Assert.False(host.Handle(new LinkRequest { Type = "close", QuestionId = "shiranai" }).Ok);
        Assert.True(host.History()[^1].IsOpen);

        var now = host.Handle(new LinkRequest { Type = "close", QuestionId = "q2" });
        Assert.False(now.Tally!.IsOpen);
        // 締め切った質問をもう一度締め切っても、失敗にしない
        Assert.True(host.Handle(new LinkRequest { Type = "close", QuestionId = "q2" }).Ok);
    }

    [Fact]
    public void 質問を名指しして集計を取れる()
    {
        var host = new PollHost(() => 10, () => true);
        Assert.False(host.Handle(new LinkRequest { Type = "tally", QuestionId = "q1" }).Ok);
        host.Handle(new LinkRequest { Type = "start", Question = Single });
        host.Submit(new KeyPress(1, "1", DateTimeOffset.Now));
        host.Handle(new LinkRequest { Type = "start", Question = Single }); // やり直し
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));
        host.Submit(new KeyPress(2, "2", DateTimeOffset.Now));
        host.Handle(new LinkRequest { Type = "start", Question = Other });

        var first = host.Handle(new LinkRequest { Type = "tally", QuestionId = "q1" });
        Assert.Equal(2, first.Tally!.Round); // いちばん新しい回
        Assert.Equal([0, 2, 0], first.Tally.ChoiceCounts);
        Assert.Equal("q2", host.Handle(new LinkRequest { Type = "tally" }).Tally!.QuestionId);
    }

    [Fact]
    public void アドインが送る名指しの頼みごとを_窓口が読める()
    {
        var host = new PollHost(() => 10, () => true);
        var server = new LinkServer(host.Handle);
        var spec = QuestionSpec.Create("a\"b\\c", SpecKind.MultiChoice, 5);
        Assert.True(server.Handle(spec.ToStartJson(true)).Ok);
        Assert.True(server.Handle(spec.ToStartJson(true)).Ok);
        Assert.Single(host.History());
        Assert.True(server.Handle(QuestionSpec.TallyJsonFor(spec.Id)).Tally!.IsOpen);
        Assert.False(server.Handle(QuestionSpec.CloseJsonFor(spec.Id)).Tally!.IsOpen);
        Assert.Equal(2, server.Handle(spec.ToStartJson()).Tally!.Round);
    }

    [Theory]
    [InlineData("192.168.0.10", "192.168.0.10", 47611)]
    [InlineData(" 192.168.0.10:50000 ", "192.168.0.10", 50000)]
    [InlineData("server-pc", "server-pc", 47611)]
    public void サーバーのアドレスを読める(string text, string host, int port)
    {
        Assert.Null(LinkSettings.ParseAddress(text, out var h, out var p));
        Assert.Equal(host, h);
        Assert.Equal(port, p);
    }

    [Theory]
    [InlineData("")]
    [InlineData(":47611")]
    [InlineData("192.168.0.10:80")]
    [InlineData("192.168.0.10:abc")]
    [InlineData("http://192.168.0.10")]
    [InlineData("192.168.0.10/x")]
    [InlineData("サーバー")]
    public void 読めないアドレスは理由を返す(string text) =>
        Assert.NotNull(LinkSettings.ParseAddress(text, out _, out _));

    [Fact]
    public void つなぐ先の設定は保存して読み戻せる()
    {
        var settings = new LinkSettings { UseServer = true, Address = "192.168.0.10:50000", Key = "a=b=c", WatchOnly = true };
        var back = LinkSettings.FromText(settings.ToText());
        Assert.True(back.UseServer);
        Assert.Equal("192.168.0.10:50000", back.Address);
        Assert.Equal("a=b=c", back.Key);
        Assert.True(back.WatchOnly);
        Assert.Null(back.Problem());

        // 壊れた中身でも、初期値（この PC につなぐ）で読める
        var broken = LinkSettings.FromText("なにか\r\ntarget\r\n=x\r\naddress=" + new string('a', 500) + "\r\nrole=backup");
        Assert.False(broken.UseServer);
        Assert.Equal("", broken.Address);
        Assert.Null(new LinkSettings().Problem());
        Assert.NotNull(new LinkSettings { UseServer = true, Address = "192.168.0.10" }.Problem());
        Assert.NotNull(new LinkSettings { UseServer = true, Key = "abcdef" }.Problem());
    }
}

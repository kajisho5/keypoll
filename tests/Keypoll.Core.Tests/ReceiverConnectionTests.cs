using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class ReceiverConnectionTests
{
    [Theory]
    [InlineData("192.168.1.100")]
    [InlineData("192.168.1.100:8000")]
    [InlineData("receiver-1.example")]
    public void アドレスは形を決めつけずに受け付ける(string address) =>
        Assert.Null(ReceiverConnection.ValidateAddress(address));

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("１９２．１６８．１．１")]
    [InlineData("192.168.1.1\n")]
    public void 空と全角と改行ははじく(string? address) =>
        Assert.NotNull(ReceiverConnection.ValidateAddress(address));

    [Fact]
    public void 長すぎるアドレスははじく()
    {
        Assert.Null(ReceiverConnection.ValidateAddress(new string('a', ReceiverConnection.MaxAddressLength)));
        Assert.NotNull(ReceiverConnection.ValidateAddress(new string('a', ReceiverConnection.MaxAddressLength + 1)));
    }

    [Fact]
    public void つなぎ方の番号は旧ソフトの設定と同じ()
    {
        Assert.Equal(1, ReceiverConnection.Usb);
        Assert.Equal(2, ReceiverConnection.Network);
        Assert.Equal("USB", ReceiverConnection.Label(ReceiverConnection.Usb));
        Assert.Equal("LAN", ReceiverConnection.Label(ReceiverConnection.Network));
    }
}

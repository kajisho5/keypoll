namespace Keypoll.Core;

/// <summary>
/// 受信機とのつなぎ方。番号は旧ソフトの設定ファイルにあった値（0=シリアル、1=USB、2=ネットワーク）。
/// </summary>
public static class ReceiverConnection
{
    public const int Usb = 1;
    public const int Network = 2;
    public const int MaxAddressLength = 100;

    public static string Label(int mode) => mode == Network ? "LAN" : "USB";

    /// <summary>
    /// LAN でつなぐときの受信機のアドレスを確かめる。だめなら理由を返す。
    /// 通信部品が受け付ける書き方は未確認のため、形は決めつけず、空と変な文字だけをはじく。
    /// </summary>
    public static string? ValidateAddress(string? address)
    {
        if (string.IsNullOrWhiteSpace(address)) return "LAN でつなぐときは、受信機のアドレスを入れてください。";
        if (address.Length > MaxAddressLength) return $"受信機のアドレスは {MaxAddressLength} 文字までで入れてください。";
        foreach (var c in address)
        {
            // 「,」は、受信機を探すときにアドレスをつなぐ区切り。入っていると、番号とアドレスの並びがずれる
            if (c == ',') return "受信機のアドレスに「,」は使えません。アドレスは1つだけ入れてください。";
            if (c is < ' ' or > '~') return "受信機のアドレスは、半角の英数字と記号で入れてください。";
        }
        return null;
    }
}

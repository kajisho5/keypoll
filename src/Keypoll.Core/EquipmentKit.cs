using System.Text.Json.Serialization;

namespace Keypoll.Core;

/// <summary>
/// 機材の組（受信機1台と、それに合わせてあるキーパッドのまとまり）。
/// 現場ごとに持っていく組が替わるので、受信機の番号・アドレスと、キーパッドの番号の範囲をまとめて覚えておく。
/// </summary>
/// <param name="Name">組の名前。</param>
/// <param name="BaseId">受信機の番号。</param>
/// <param name="Address">受信機の IP アドレス（LAN でつなぐ）。</param>
/// <param name="FirstKeypad">いちばん小さいキーパッドの番号。</param>
/// <param name="KeypadCount">キーパッドの台数。</param>
public sealed record EquipmentKit(string Name, int BaseId, string Address, int FirstKeypad, int KeypadCount)
{
    public const int MaxNameLength = 20;
    public const int MaxKits = 12;
    public const int MaxBaseId = 32;

    [JsonIgnore]
    public int LastKeypad => FirstKeypad + KeypadCount - 1;

    /// <summary>画面のボタンに出す文。</summary>
    [JsonIgnore]
    public string Label => $"{Name}　受信機 {BaseId}番　キーパッド {FirstKeypad}〜{LastKeypad}";

    /// <summary>値が使える範囲かを確かめる。だめなら理由を返す。</summary>
    public string? Validate()
    {
        if (string.IsNullOrWhiteSpace(Name)) return "組の名前を入れてください。";
        if (Name.Length > MaxNameLength) return $"組の名前は {MaxNameLength} 文字までで入れてください。";
        if (BaseId is < 1 or > MaxBaseId) return $"受信機の番号は 1 から {MaxBaseId} の間で入れてください。";
        return ReceiverConnection.ValidateAddress(Address) ?? CheckBoard.RangeProblem(FirstKeypad, KeypadCount);
    }

    /// <summary>
    /// 最初から入れておく組。利用者の本番機の旧ソフトの設定ファイルにあった3つ（2026-12-13 に受け取った値）。
    /// 実物と違っていれば、設定の画面で書き換える。
    /// </summary>
    public static IReadOnlyList<EquipmentKit> Defaults { get; } =
    [
        new("組 A", 2, "192.168.1.12", 1, 300),
        new("組 B", 3, "192.168.1.13", 1001, 100),
        new("組 C", 4, "192.168.1.14", 1001, 220),
    ];

    /// <summary>同じ名前の組があれば入れ替え、無ければ後ろに足した一覧を返す。入れられないときは理由を返す。</summary>
    public static (IReadOnlyList<EquipmentKit>? Kits, string? Problem) Put(IReadOnlyList<EquipmentKit> kits, EquipmentKit kit)
    {
        ArgumentNullException.ThrowIfNull(kits);
        ArgumentNullException.ThrowIfNull(kit);
        kit = kit with { Name = kit.Name.Trim(), Address = kit.Address.Trim() };
        if (kit.Validate() is { } problem) return (null, problem);
        var list = kits.ToList();
        var at = list.FindIndex(k => k.Name == kit.Name);
        if (at >= 0) list[at] = kit;
        else if (list.Count >= MaxKits) return (null, $"組は {MaxKits} 個までです。使わない組を消してから足してください。");
        else list.Add(kit);
        return (list, null);
    }
}

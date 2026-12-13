using System.IO;
using System.Text.Json;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>保存する設定。</summary>
public sealed record AppSettings
{
    public int KeypadCount { get; init; } = 100;
    /// <summary>いちばん小さいキーパッドの番号。ふつうは 1。2組目の機材は 1001 から始まる物がある。</summary>
    public int FirstKeypad { get; init; } = 1;
    /// <summary>覚えてある機材の組。設定の画面で選ぶと、受信機とキーパッドの値がまとめて入る。</summary>
    public IReadOnlyList<EquipmentKit> Kits { get; init; } = EquipmentKit.Defaults;
    public int BaseId { get; init; } = 1;
    /// <summary>true のとき練習モード（架空のデータ）。</summary>
    public bool Practice { get; init; } = true;
    public double BatteryWarnVolts { get; init; } = 2.3;
    public double BatteryStopVolts { get; init; } = 2.0;
    /// <summary>旧ソフトのインストーラーから取り出した通信部品のフォルダ。null なら PC に登録済みの部品を使う。</summary>
    public string? VendorFolder { get; init; }
    /// <summary>受信機とのつなぎ方（<see cref="ReceiverConnection.Usb"/> か <see cref="ReceiverConnection.Network"/>）。</summary>
    public int ConnectionMode { get; init; } = ReceiverConnection.Usb;
    /// <summary>LAN でつなぐときの受信機のアドレス。</summary>
    public string NetworkAddress { get; init; } = "";
    /// <summary>true のとき、LAN のほかの PC（メイン、バックアップ）のアドインからの頼みごとを受ける。</summary>
    public bool LanEnabled { get; init; }
    public int LanPort { get; init; } = LanLink.DefaultPort;
    /// <summary>ほかの PC のアドインに入れてもらう合言葉。</summary>
    public string LanKey { get; init; } = "";
    /// <summary>
    /// この起動のあいだだけ開く LAN の窓口（keypoll.exe --lan-port 番号 --lan-key 合言葉）。
    /// 設定ファイルには保存しない。これがあるあいだは、保存してある LAN の設定より優先する。
    /// </summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public LanOverride? LanForThisRun { get; init; }

    public static string Folder =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "keypoll");

    private static string FilePath => Path.Combine(Folder, "settings.json");

    /// <summary>値が使える範囲かを確かめる。だめなら理由を返す。</summary>
    public string? Validate()
    {
        if (CheckBoard.RangeProblem(FirstKeypad, KeypadCount) is { } rangeProblem) return rangeProblem;
        if (BaseId is < 1 or > EquipmentKit.MaxBaseId) return $"受信機の番号は 1 から {EquipmentKit.MaxBaseId} の間で入れてください。";
        if (Kits is null || Kits.Count > EquipmentKit.MaxKits) return "機材の組の一覧が読めません。";
        foreach (var kit in Kits)
        {
            if (kit is null) return "機材の組の一覧が読めません。";
            if (kit.Validate() is { } kitProblem) return $"機材の組「{kit.Name}」：{kitProblem}";
        }
        if (!double.IsFinite(BatteryWarnVolts) || !double.IsFinite(BatteryStopVolts)
            || BatteryWarnVolts is < 0.5 or > 5 || BatteryStopVolts is < 0.5 or > 5) return "電池の電圧は 0.5 から 5 の間で入れてください。";
        if (ConnectionMode is not (ReceiverConnection.Usb or ReceiverConnection.Network)) return "受信機とのつなぎ方は、USB か LAN を選んでください。";
        if (ConnectionMode == ReceiverConnection.Network && !Practice && ReceiverConnection.ValidateAddress(NetworkAddress) is { } addressProblem) return addressProblem;
        if (LanEnabled && (LanLink.ValidatePort(LanPort) ?? LanLink.ValidateKey(LanKey)) is { } lanProblem) return lanProblem;
        if (BatteryStopVolts > BatteryWarnVolts) return "「使えない」の電圧は「注意」の電圧以下にしてください。";
        return null;
    }

    /// <summary>設定を読む。壊れていたら元のファイルを別名で残し、初期値と知らせる文を返す。</summary>
    public static (AppSettings Settings, string? Notice) Load()
    {
        if (!File.Exists(FilePath)) return (new AppSettings(), null);
        try
        {
            var loaded = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath));
            if (loaded is not null)
            {
                // 手で書き換えたファイルで、文字の欄が null になっていても落ちないよう、空の文字に直す
                loaded = loaded with { LanKey = loaded.LanKey ?? "", NetworkAddress = loaded.NetworkAddress ?? "" };
                if (loaded.Validate() is null) return (loaded, null);
            }
        }
        catch (JsonException)
        {
            // 下でまとめて扱う
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return (new AppSettings(), $"設定ファイルを開けなかったため、初期値で起動しました。場所：{FilePath}（{ex.Message}）");
        }
        var backup = FilePath + ".broken";
        try
        {
            File.Copy(FilePath, backup, overwrite: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return (new AppSettings(), $"設定ファイルが読めなかったため、初期値で起動しました。元のファイルの写しは残せませんでした。場所：{FilePath}（{ex.Message}）");
        }
        return (new AppSettings(), $"設定ファイルが読めなかったため、初期値で起動しました。元のファイルは {backup} に残しています。");
    }

    public void Save()
    {
        Directory.CreateDirectory(Folder);
        var temp = FilePath + ".tmp";
        File.WriteAllText(temp, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        File.Move(temp, FilePath, overwrite: true);
    }
}

/// <summary>この起動のあいだだけ開く LAN の窓口の、ポート番号と合言葉。</summary>
public sealed record LanOverride(int Port, string Key);

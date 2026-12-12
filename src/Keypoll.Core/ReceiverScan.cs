namespace Keypoll.Core;

/// <summary>
/// つながっている受信機を探すときに、通信部品へ渡す物。
/// 旧ソフトは、受信機の番号を「,」でつないだ物と、同じ並びのアドレスを「,」でつないだ物を一度に渡し、
/// 「つながった」と知らせてきた番号の受信機を使う。番号は 8 つまで。
/// </summary>
public sealed record ScanPlan(string BaseIds, string Addresses, IReadOnlyList<EquipmentKit> Asked, IReadOnlyList<EquipmentKit> LeftOut);

public static class ReceiverScan
{
    /// <summary>一度に探せる受信機の数（旧ソフトと同じ）。</summary>
    public const int MaxTargets = 8;

    /// <summary>
    /// 機材の組から、探す相手を決める。受信機は番号でしか見分けられないので、
    /// 同じ番号の組が2つ以上あるときは、最初の組のアドレスだけを渡す。
    /// </summary>
    public static (ScanPlan? Plan, string? Problem) Plan(IReadOnlyList<EquipmentKit> kits)
    {
        ArgumentNullException.ThrowIfNull(kits);
        var asked = new List<EquipmentKit>();
        var leftOut = new List<EquipmentKit>();
        foreach (var kit in kits)
        {
            if (asked.Any(k => k.BaseId == kit.BaseId)) continue; // 同じ番号。答えが来たら Matches でまとめて出す
            if (asked.Count >= MaxTargets) leftOut.Add(kit);
            else asked.Add(kit);
        }
        if (asked.Count == 0) return (null, "機材の組が1つもありません。先に、受信機の番号とアドレスを組として覚えさせてください。");
        var ids = string.Join(",", asked.Select(k => k.BaseId.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        var addresses = string.Join(",", asked.Select(k => k.Address));
        return (new ScanPlan(ids, addresses, asked, leftOut), null);
    }

    /// <summary>答えた受信機の番号に当たる組。同じ番号の組が複数あれば、全部返す。</summary>
    public static IReadOnlyList<EquipmentKit> Matches(IReadOnlyList<EquipmentKit> kits, int baseId)
    {
        ArgumentNullException.ThrowIfNull(kits);
        return [.. kits.Where(k => k.BaseId == baseId)];
    }

    /// <summary>受信機が知らせてきた状態の数字の読み方（旧ソフトと同じ）。</summary>
    public static string StateText(int state) => state switch
    {
        1 => "つながりました",
        0 => "切れています",
        -1 => "つなぎ方（USB か LAN か）が合っていません",
        -2 => "受信機が見つかりません",
        -3 => "PC の差し込み口を開けません",
        _ => $"状態 {state}",
    };
}

/// <summary>
/// 機器チェックと投票を、受信機の上で同時に動かさないための切り替え。
/// メーカーのサンプルは、投票を始める前に機器チェックを止めている。
/// 投票の間は機器チェックを止めておき、投票が終わったら元に戻す。
/// </summary>
public sealed class CheckVoteSwitch
{
    /// <summary>受信機の上で、今、機器チェックが動いている。</summary>
    public bool CheckRunning { get; private set; }

    /// <summary>投票のために機器チェックを止めてある。投票が終わったら再開する。</summary>
    public bool CheckWaiting { get; private set; }

    public bool Voting { get; private set; }

    /// <summary>機器チェックを始めてよいか。だめなら理由。</summary>
    public string? CannotStartCheck =>
        Voting ? "投票の受付中は、機器チェックを始められません。投票を締め切ってから、もう一度押してください。" : null;

    public void CheckStarted()
    {
        CheckRunning = true;
        CheckWaiting = false;
    }

    public void CheckStopped()
    {
        CheckRunning = false;
        CheckWaiting = false;
    }

    /// <summary>投票を始める直前に呼ぶ。true なら、先に受信機の機器チェックを止める。</summary>
    public bool VoteStarting()
    {
        Voting = true;
        if (!CheckRunning) return false;
        CheckRunning = false;
        CheckWaiting = true;
        return true;
    }

    /// <summary>投票を止めたあとに呼ぶ。true なら、止めてあった機器チェックを再開する。</summary>
    public bool VoteStopped()
    {
        Voting = false;
        var resume = CheckWaiting;
        CheckWaiting = false;
        return resume;
    }
}

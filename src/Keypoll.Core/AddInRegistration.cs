namespace Keypoll.Core;

/// <summary>レジストリに書く1つのキー。</summary>
/// <param name="Path">利用者ごとの場所（HKCU）からの道すじ。</param>
/// <param name="BothViews">
/// true のとき、64ビット用と32ビット用の両方の場所に書く。
/// PowerPoint が64ビットでも32ビットでもアドインを見つけられるようにするため。
/// </param>
/// <param name="Values">名前と値。名前が空の物は、キーの既定の値。値は文字か整数。</param>
public sealed record RegistryKeyPlan(string Path, bool BothViews, IReadOnlyDictionary<string, object> Values);

/// <summary>PowerPoint にアドインを入れた状態。</summary>
public enum AddInState
{
    /// <summary>入っていない。</summary>
    NotInstalled,
    /// <summary>入っていて、PowerPoint の起動時に読み込まれる。</summary>
    Installed,
    /// <summary>入っているが、PowerPoint が読み込みを止めている（前回の読み込みに失敗した、など）。</summary>
    Stopped,
}

/// <summary>
/// パワポ用アドインを PowerPoint に知らせるための、レジストリの内容。
/// 利用者ごとの場所（HKCU）だけに書くので、管理者の権限は要らない。
/// 中身は、.NET Framework の登録の道具（regasm /codebase）が書く物と同じ形。
/// </summary>
public static class AddInRegistration
{
    public const string ProgId = "Keypoll.PowerPointAddIn";
    public const string ClassId = "BA85E24B-57F9-4D64-AE12-FCC956055071";
    public const string ClassName = "Keypoll.PowerPointAddIn.Connect";
    public const string FileName = "Keypoll.PowerPointAddIn.dll";
    /// <summary>
    /// 受信機アプリの場所を書き残すファイルの名前（アドインの写しと同じフォルダ）。
    /// アドインの「受信機アプリを起動」が読む。アドイン側（ReceiverLauncher）と同じでなければならない。
    /// </summary>
    public const string ReceiverPathFileName = "receiver-path.txt";

    /// <summary>PowerPoint が起動時に読み込む、という指定。</summary>
    public const int LoadAtStartup = 3;
    public const string LoadBehaviorName = "LoadBehavior";

    /// <summary>PowerPoint がアドインの一覧を読む場所。64ビットと32ビットで共通。</summary>
    public const string AddInKey = @"Software\Microsoft\Office\PowerPoint\Addins\" + ProgId;

    private const string ProgIdKey = @"Software\Classes\" + ProgId;
    private const string ClassKey = @"Software\Classes\CLSID\{" + ClassId + "}";
    /// <summary>「.NET で作った部品」という分類の番号。</summary>
    private const string ManagedCategory = "{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}";

    /// <summary>書く内容の一覧。</summary>
    /// <param name="assemblyFullName">アドインの DLL の正式な名前（例：Keypoll.PowerPointAddIn, Version=0.4.0.0, Culture=neutral, PublicKeyToken=null）。</param>
    /// <param name="assemblyVersion">アドインの DLL のバージョン（例：0.4.0.0）。</param>
    /// <param name="dllPath">アドインの DLL を置いた場所（Windows のフルパス）。</param>
    public static IReadOnlyList<RegistryKeyPlan> Plan(string assemblyFullName, string assemblyVersion, string dllPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(assemblyFullName);
        ArgumentException.ThrowIfNullOrWhiteSpace(assemblyVersion);
        ArgumentException.ThrowIfNullOrWhiteSpace(dllPath);
        var server = new Dictionary<string, object>
        {
            ["Class"] = ClassName,
            ["Assembly"] = assemblyFullName,
            ["RuntimeVersion"] = "v4.0.30319",
            ["CodeBase"] = "file:///" + dllPath.Replace('\\', '/'),
        };
        var serverTop = new Dictionary<string, object>(server) { [""] = "mscoree.dll", ["ThreadingModel"] = "Both" };
        return
        [
            new(AddInKey, false, new Dictionary<string, object>
            {
                ["FriendlyName"] = "keypoll",
                ["Description"] = "無線キーパッドの投票を PowerPoint で行う",
                [LoadBehaviorName] = LoadAtStartup,
            }),
            new(ProgIdKey, true, new Dictionary<string, object> { [""] = ClassName }),
            new(ProgIdKey + @"\CLSID", true, new Dictionary<string, object> { [""] = "{" + ClassId + "}" }),
            new(ClassKey, true, new Dictionary<string, object> { [""] = ClassName }),
            new(ClassKey + @"\ProgId", true, new Dictionary<string, object> { [""] = ProgId }),
            new(ClassKey + @"\InprocServer32", true, serverTop),
            new(ClassKey + @"\InprocServer32\" + assemblyVersion, true, server),
            new(ClassKey + @"\Implemented Categories\" + ManagedCategory, true, new Dictionary<string, object>()),
        ];
    }

    /// <summary>外すときに、中身ごと消すキーの一覧。</summary>
    public static IReadOnlyList<(string Path, bool BothViews)> RemovalPlan() =>
    [
        (AddInKey, false),
        (ProgIdKey, true),
        (ClassKey, true),
    ];

    /// <summary>アドインの一覧にある「読み込み方」の値から、状態を決める。値が無ければ null を渡す。</summary>
    public static AddInState StateFrom(object? loadBehavior) => loadBehavior switch
    {
        null => AddInState.NotInstalled,
        int value when value == LoadAtStartup => AddInState.Installed,
        _ => AddInState.Stopped,
    };
}

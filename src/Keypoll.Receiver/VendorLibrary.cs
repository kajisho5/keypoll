using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>
/// 旧ソフトのインストーラーから取り出した通信部品（SunVote.dll）を、PC に登録せずに直接読み込む。
/// 旧ソフトを入れられない Windows 11 の PC でも受信機につなげるようにするための仕組み。
/// 注意：実機と実物の部品では未確認。
/// </summary>
public static partial class VendorLibrary
{
    public const string DllName = "SunVote.dll";
    private static readonly Guid IidIUnknown = new("00000000-0000-0000-C000-000000000046");
    private static readonly Guid IidIClassFactory = new("00000001-0000-0000-C000-000000000046");
    private static readonly object Gate = new();
    private static IntPtr _module;
    private static string? _loadedFrom;

    [ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IClassFactory
    {
        [PreserveSig]
        int CreateInstance([MarshalAs(UnmanagedType.IUnknown)] object? outer, in Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object? instance);
        [PreserveSig]
        int LockServer([MarshalAs(UnmanagedType.Bool)] bool doLock);
    }

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int DllGetClassObject(in Guid clsid, in Guid iid, [MarshalAs(UnmanagedType.Interface)] out IClassFactory? factory);

    [LibraryImport("kernel32", EntryPoint = "SetDllDirectoryW", StringMarshalling = StringMarshalling.Utf16, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool SetDllDirectory(string? path);

    /// <summary>フォルダの中から通信部品を探す。見つからなければ null。</summary>
    public static string? FindDll(string folder)
    {
        if (!Directory.Exists(folder)) return null;
        var direct = Path.Combine(folder, DllName);
        if (File.Exists(direct)) return direct;
        return Directory.EnumerateFiles(folder, DllName, SearchOption.AllDirectories).FirstOrDefault();
    }

    public static object Create(string folder, Guid clsid)
    {
        var dll = FindDll(folder)
            ?? throw new DeviceException($"通信部品（{DllName}）が見つかりません。「設定」から、旧ソフトのインストーラーをもう一度取り込んでください。（場所：{folder}）");
        DllGetClassObject getClassObject;
        lock (Gate)
        {
            if (_module == IntPtr.Zero)
            {
                // 通信部品が使うほかの部品（USB 用など）を、同じフォルダから探せるようにする
                if (!SetDllDirectory(Path.GetDirectoryName(dll)))
                {
                    throw new DeviceException($"通信部品のフォルダを読み込み先に設定できませんでした。（エラー {Marshal.GetLastPInvokeError()}）");
                }
                _module = NativeLibrary.Load(dll);
                _loadedFrom = dll;
            }
            else if (!string.Equals(_loadedFrom, dll, StringComparison.OrdinalIgnoreCase))
            {
                throw new DeviceException("通信部品の場所を変えたときは、keypoll を一度終了してから起動し直してください。");
            }
            getClassObject = Marshal.GetDelegateForFunctionPointer<DllGetClassObject>(NativeLibrary.GetExport(_module, "DllGetClassObject"));
        }
        var hr = getClassObject(clsid, IidIClassFactory, out var factory);
        if (hr < 0 || factory is null) throw new DeviceException($"通信部品から機能を取り出せませんでした。（0x{hr:X8}）");
        hr = factory.CreateInstance(null, IidIUnknown, out var instance);
        if (hr < 0 || instance is null) throw new DeviceException($"通信部品の機能を作れませんでした。（0x{hr:X8}）");
        return instance;
    }

    /// <summary>取り出した部品を置く場所。</summary>
    public static string DefaultFolder =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "keypoll", "vendor");

    /// <summary>
    /// 旧ソフトのインストーラー（.msi）から、ファイルを取り出す（PC には何も登録しない）。
    /// Windows の標準機能（msiexec の管理用の展開）を使う。
    /// </summary>
    /// <returns>通信部品が入ったフォルダ。</returns>
    public static string ExtractFromInstaller(string msiPath, string targetFolder)
    {
        if (!File.Exists(msiPath)) throw new DeviceException("インストーラーのファイルが見つかりません。");
        if (!string.Equals(Path.GetExtension(msiPath), ".msi", StringComparison.OrdinalIgnoreCase))
        {
            throw new DeviceException("拡張子が .msi のファイルを選んでください（例：PowerComEliteforOffice32bit.msi）。");
        }
        if (msiPath.Contains('"') || targetFolder.Contains('"')) throw new DeviceException("ファイルの場所に使えない文字（\"）が入っています。");
        Directory.CreateDirectory(targetFolder);
        var info = new ProcessStartInfo("msiexec.exe")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            Arguments = $"/a \"{msiPath}\" /qn TARGETDIR=\"{targetFolder.TrimEnd('\\')}\"",
        };
        using var process = Process.Start(info) ?? throw new DeviceException("取り出しを始められませんでした。");
        if (!process.WaitForExit(180_000))
        {
            process.Kill(entireProcessTree: true);
            throw new DeviceException("取り出しが3分たっても終わらなかったため、中止しました。");
        }
        if (process.ExitCode != 0) throw new DeviceException($"取り出しに失敗しました。（msiexec の終了コード {process.ExitCode}）");
        var dll = FindDll(targetFolder)
            ?? throw new DeviceException($"取り出しましたが、通信部品（{DllName}）が入っていませんでした。別のインストーラーではないか確かめてください。");
        return Path.GetDirectoryName(dll)!;
    }
}

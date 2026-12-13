using System.IO;
using System.Reflection;
using System.Security;
using Keypoll.Core;
using Microsoft.Win32;

namespace Keypoll.Receiver;

/// <summary>
/// パワポ用アドインを PowerPoint に入れる・外す。
/// 利用者ごとのレジストリ（HKCU）に書くので、管理者の権限は要らない。
/// </summary>
internal static class AddInInstaller
{
    /// <summary>配布物の中の、アドインの DLL。</summary>
    private static string SourcePath => Path.Combine(AppContext.BaseDirectory, "addin", AddInRegistration.FileName);

    /// <summary>
    /// PowerPoint に読ませる場所。配布物のフォルダを動かしたり消したりしても動くよう、設定と同じフォルダに写しを置く。
    /// </summary>
    private static string InstalledPath => Path.Combine(AppSettings.Folder, "addin", AddInRegistration.FileName);

    private static string ReceiverPathFile => Path.Combine(AppSettings.Folder, "addin", AddInRegistration.ReceiverPathFileName);

    public static AddInState State()
    {
        using var key = Registry.CurrentUser.OpenSubKey(AddInRegistration.AddInKey);
        return key is null ? AddInState.NotInstalled : AddInRegistration.StateFrom(key.GetValue(AddInRegistration.LoadBehaviorName) ?? 0);
    }

    /// <summary>入れる。失敗は例外で知らせる。画面に出す文は <see cref="Describe"/> で作る。</summary>
    public static void Install()
    {
        if (!File.Exists(SourcePath))
        {
            throw new AddInException($"アドインのファイルが見つかりません（{SourcePath}）。配布物の zip を展開し直して、addin フォルダが keypoll.exe の隣にあるか確かめてください。");
        }
        try
        {
            var bytes = File.ReadAllBytes(SourcePath);
            // 写しは中身から新しく作る。ダウンロードした印（Windows が付ける「インターネットから取得」の印）を持ち込まないため
            if (!File.Exists(InstalledPath) || !bytes.AsSpan().SequenceEqual(File.ReadAllBytes(InstalledPath)))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(InstalledPath)!);
                File.WriteAllBytes(InstalledPath, bytes);
            }
            // アドインの「受信機アプリを起動」のために、この受信機アプリの場所を書き残す
            if (Environment.ProcessPath is { } self) File.WriteAllText(ReceiverPathFile, self, new System.Text.UTF8Encoding(false));
        }
        catch (IOException ex)
        {
            throw new AddInException($"アドインのファイルを置けませんでした。PowerPoint を閉じてから、もう一度押してください。（{ex.Message}）");
        }

        var name = AssemblyName.GetAssemblyName(InstalledPath);
        var version = name.Version?.ToString() ?? throw new AddInException("アドインのファイルからバージョンを読めませんでした。");
        // PowerPoint のアドインの一覧（起動時に読み込む指定）は最後に書く。
        // 途中で失敗したときに、部品の登録が無いのに「入っています」と出るのを避けるため
        foreach (var plan in AddInRegistration.Plan(name.FullName, version, InstalledPath).OrderBy(p => p.Path == AddInRegistration.AddInKey ? 1 : 0))
        {
            foreach (var view in Views(plan.BothViews))
            {
                using var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view);
                using var key = root.CreateSubKey(plan.Path, writable: true);
                foreach (var (valueName, value) in plan.Values)
                {
                    key.SetValue(valueName, value, value is int ? RegistryValueKind.DWord : RegistryValueKind.String);
                }
            }
        }
    }

    /// <summary>外す。アドインのファイルを消せなかったとき（PowerPoint が使用中）は false を返す。登録は外れている。</summary>
    public static bool Uninstall()
    {
        foreach (var (path, bothViews) in AddInRegistration.RemovalPlan())
        {
            foreach (var view in Views(bothViews))
            {
                using var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view);
                root.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
            }
        }
        try
        {
            File.Delete(ReceiverPathFile);
            File.Delete(InstalledPath);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // PowerPoint が開いている間はファイルを消せない。登録は外れたので、次の起動からは読み込まれない
            return false;
        }
    }

    private static RegistryView[] Views(bool both) =>
        both ? [RegistryView.Registry64, RegistryView.Registry32] : [RegistryView.Default];

    /// <summary>レジストリやファイルの失敗を、画面に出せる文に直す。</summary>
    public static string Describe(Exception ex) => ex switch
    {
        AddInException => ex.Message,
        UnauthorizedAccessException or SecurityException => $"この PC の設定で、アドインの登録が止められています。（{ex.Message}）",
        IOException => $"アドインの登録を書けませんでした。（{ex.Message}）",
        BadImageFormatException => $"アドインのファイルが壊れています。配布物の zip を展開し直してください。（{ex.Message}）",
        _ => throw new ArgumentException("ここで扱う種類の失敗ではありません。", nameof(ex), ex),
    };

    public static bool IsExpected(Exception ex) =>
        ex is AddInException or UnauthorizedAccessException or SecurityException or IOException or BadImageFormatException;
}

internal sealed class AddInException(string message) : Exception(message);

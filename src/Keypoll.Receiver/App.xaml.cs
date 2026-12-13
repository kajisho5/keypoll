using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Keypoll.Core;

namespace Keypoll.Receiver;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        DispatcherUnhandledException += OnUnhandled;

        var shot = ArgValue(e.Args, "--screenshot");
        if (shot is not null)
        {
            RunScreenshot(shot, ArgValue(e.Args, "--scenario") ?? "alert", int.Parse(ArgValue(e.Args, "--count") ?? "1000"), int.Parse(ArgValue(e.Args, "--first") ?? "1"));
            return;
        }

        // アドインを入れる・外すだけを行って終わる（自動ビルドの中の確認で使う。ふだんは「設定」のボタンから行う）
        if (e.Args.Contains("--install-addin") || e.Args.Contains("--remove-addin"))
        {
            Shutdown(RunAddInCommand(install: e.Args.Contains("--install-addin")));
            return;
        }

        // 部品の機能の定義を書き出して終わる（自動ビルドの中の確認で使う。ふだんは「設定」のボタンから行う）
        var reportAt = Array.IndexOf(e.Args, "--vendor-report");
        if (reportAt >= 0)
        {
            Shutdown(RunVendorReport(e.Args.Skip(reportAt + 1).ToArray()));
            return;
        }

        // ふつうの起動は1つだけにする。2つ動くと、アドインの頼みごとが2つに散って、集計が食い違う
        if (!TakeSingleInstance())
        {
            Console.Error.WriteLine("keypoll はもう起動しています。");
            MessageBox.Show("keypoll はもう起動しています。\n\n先に開いている keypoll の画面を使ってください（タスクバーにあります）。", "keypoll", MessageBoxButton.OK, MessageBoxImage.Information);
            Shutdown(3);
            return;
        }

        var (settings, notice) = AppSettings.Load();
        // 自動ビルドの中の確認で使う：保存した設定を変えずに、この起動だけ LAN の窓口を開く
        if (ArgValue(e.Args, "--lan-port") is { } lanPort && ArgValue(e.Args, "--lan-key") is { } lanKey)
        {
            var port = int.Parse(lanPort, System.Globalization.CultureInfo.InvariantCulture);
            if ((LanLink.ValidatePort(port) ?? LanLink.ValidateKey(lanKey)) is { } problem)
            {
                Console.Error.WriteLine(problem);
                Shutdown(2);
                return;
            }
            // 保存する設定とは別に持つ（この起動のあいだに設定を保存しても、ファイルには入らない）
            settings = settings with { LanForThisRun = new LanOverride(port, lanKey) };
        }
        var mainVm = new MainViewModel(settings, notice, Dispatcher);
        mainVm.LoadSavedRoster();
        var window = new MainWindow(mainVm);
        MainWindow = window;
        window.Show();
    }

    private const string SingleInstanceName = @"Local\keypoll-receiver-single-instance";
    private Mutex? _single;
    private bool _singleOwned;

    /// <summary>
    /// 「起動しているのはこの1つ」という印を取る。取れなければ false（もう1つ動いている）。
    /// 前の keypoll を止めた直後は、Windows が片づけ終わるまで少し待つ。
    /// 前の keypoll が印を放さないまま終わっていたとき（強制終了）は、取れたものとして扱う。
    /// </summary>
    private bool TakeSingleInstance()
    {
        _single = new Mutex(initiallyOwned: false, SingleInstanceName);
        try
        {
            _singleOwned = _single.WaitOne(TimeSpan.FromSeconds(3));
        }
        catch (AbandonedMutexException)
        {
            _singleOwned = true;
        }
        return _singleOwned;
    }

    protected override void OnExit(ExitEventArgs e)
    {
        if (_singleOwned)
        {
            _singleOwned = false;
            _single?.ReleaseMutex();
        }
        _single?.Dispose();
        _single = null;
        base.OnExit(e);
    }

    /// <summary>予期しない失敗は、記録して知らせてから終了する。黙って続けない。</summary>
    private void OnUnhandled(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        var path = Path.Combine(CommLog.Folder, "error.txt");
        try
        {
            Directory.CreateDirectory(CommLog.Folder);
            File.AppendAllText(path, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}{Environment.NewLine}{e.Exception}{Environment.NewLine}{Environment.NewLine}");
        }
        catch (IOException)
        {
            // 記録できなくても、下の知らせは出す
        }
        MessageBox.Show($"予期しない問題が起きたため終了します。\n\n{e.Exception.Message}\n\n詳しい記録：{path}", "keypoll", MessageBoxButton.OK, MessageBoxImage.Error);
        e.Handled = true;
        Shutdown(1);
    }

    private static int RunAddInCommand(bool install)
    {
        try
        {
            if (install) AddInInstaller.Install();
            else AddInInstaller.Uninstall();
            return 0;
        }
        catch (Exception ex) when (AddInInstaller.IsExpected(ex))
        {
            Console.Error.WriteLine(AddInInstaller.Describe(ex));
            return 1;
        }
    }

    /// <summary>引数は「フォルダ」「定義を読む部品」「書き出し先」の順。</summary>
    private static int RunVendorReport(string[] args)
    {
        if (args.Length != 3)
        {
            Console.Error.WriteLine("使い方：keypoll.exe --vendor-report フォルダ 部品のファイル 書き出し先");
            return 2;
        }
        try
        {
            VendorReport.Write(args[0], args[1], args[2]);
            return 0;
        }
        catch (Exception ex) when (VendorReport.IsExpected(ex))
        {
            Console.Error.WriteLine(ex.Message);
            return 1;
        }
    }

    private static string? ArgValue(string[] args, string name)
    {
        var i = Array.IndexOf(args, name);
        return i >= 0 && i + 1 < args.Length ? args[i + 1] : null;
    }

    /// <summary>
    /// 練習用のデータで画面を描き、画像に保存して終了する。
    /// 自動ビルドの中で見た目を確かめるために使う。
    /// </summary>
    private void RunScreenshot(string path, string scenario, int count, int first)
    {
        var overrides = scenario == "normal" ? new Dictionary<int, (double, int)?>() : SimulatedDevice.SampleIssues;
        var settings = new AppSettings { KeypadCount = count, FirstKeypad = first, Practice = true };
        if (settings.Validate() is { } problem) throw new ArgumentException(problem);
        var vm = new MainViewModel(settings, null, Dispatcher, overrides);
        if (scenario == "alert")
        {
            // 架空の名前。名簿があるときの見え方を確かめる
            vm.SetRoster(new Roster([
                new RosterEntry(first + 11, "架空 太郎", "営業部"),
                new RosterEntry(first + 80, "見本 次郎", ""),
                new RosterEntry(first + 36, "試験 花子", "総務部 企画課 イベント運営担当"),
            ]));
        }
        var window = new MainWindow(vm) { Width = 1296, Height = 940, WindowStartupLocation = WindowStartupLocation.Manual, Left = 0, Top = 0 };
        MainWindow = window;
        window.ContentRendered += (_, _) =>
        {
            if (scenario != "idle" && scenario != "settings")
            {
                vm.StartCheck();
                if (scenario != "checking")
                {
                    // 練習用の機器から全台ぶんの応答が届くのを待ってから撮る
                    var wait = new DispatcherTimer { Interval = TimeSpan.FromSeconds(5) };
                    wait.Tick += (_, _) => { wait.Stop(); if (vm.IsChecking) vm.EndCheck(); Capture(window, vm, path); };
                    wait.Start();
                    return;
                }
            }
            if (scenario == "settings") vm.ToggleSettingsCommand.Execute(null);
            var soon = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(600) };
            soon.Tick += (_, _) => { soon.Stop(); Capture(window, vm, path); };
            soon.Start();
        };
        window.Show();
    }

    private void Capture(MainWindow window, MainViewModel vm, string path)
    {
        vm.FlushNow();
        Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        var root = window.RootElement;
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(root.ActualWidth), (int)Math.Ceiling(root.ActualHeight), 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(root);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bitmap));
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        using (var stream = File.Create(path))
        {
            encoder.Save(stream);
        }
        Shutdown(0);
    }
}

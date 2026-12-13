using System.Collections.Concurrent;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>DESIGN.md の色。</summary>
public static class Palette
{
    public static readonly Brush Chassis = Make("#25272B");
    public static readonly Brush Panel = Make("#2F3237");
    public static readonly Brush Cell = Make("#3A3E45");
    public static readonly Brush Edge = Make("#50555E");
    public static readonly Brush Ink = Make("#ECEEF1");
    public static readonly Brush Sub = Make("#B3B9C2");
    public static readonly Brush Dim = Make("#7C838D");
    public static readonly Brush Amber = Make("#F2A900");
    public static readonly Brush Red = Make("#D8342A");
    public static readonly Brush Link = Make("#46C277");
    /// <summary>疎通が取れて問題のない台。注意と停止より一段暗くして、異常が埋もれないようにする。</summary>
    public static readonly Brush Green = Make("#2A7A4B");
    public static readonly Brush Dark = Make("#17181A");
    public static readonly Brush White = Make("#FFFFFF");

    private static Brush Make(string hex)
    {
        var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
        brush.Freeze();
        return brush;
    }
}

public sealed class RelayCommand(Action<object?> run, Func<bool>? can = null) : ICommand
{
    public event EventHandler? CanExecuteChanged
    {
        add => CommandManager.RequerySuggested += value;
        remove => CommandManager.RequerySuggested -= value;
    }
    public bool CanExecute(object? parameter) => can?.Invoke() ?? true;
    public void Execute(object? parameter) => run(parameter);
}

public sealed record CellVm(string Number, string Label, Brush Background, Brush Foreground, Brush Border, bool HasLabel);

public sealed record CaseTabVm(int Index, string Label, bool IsCurrent, bool HasStop, string StopText, bool HasWarn, string WarnText,
    bool IsQuiet, string QuietText, bool IsAllOk, ICommand Select)
{
    public Brush Background => IsCurrent ? Palette.Chassis : Palette.Panel;
    public Brush Border => IsCurrent ? Palette.Ink : Palette.Edge;
}

public sealed record IssueVm(string Number, bool IsStop, string Word, string Detail, string Advice, string Name)
{
    public bool HasName => Name.Length > 0;
}

public sealed record OtherCaseVm(string Label, IReadOnlyList<IssueMarkVm> Marks, ICommand Select, int Index);

public sealed record IssueMarkVm(bool IsStop, string Number, bool HasLamp = true);

/// <summary>設定の画面に並べる、機材の組のボタン。</summary>
public sealed record KitVm(string Label, ICommand Pick);

public sealed class MainViewModel : INotifyPropertyChanged, IDisposable
{
    private readonly Dispatcher _dispatcher;
    private readonly CommLog _log = new();
    private readonly ConcurrentQueue<KeypadReading> _queue = new();
    private readonly DispatcherTimer _timer;
    private readonly IReadOnlyDictionary<int, (double Volts, int Rf)?>? _practiceScenario;
    private AppSettings _settings;
    private CheckBoard _board;
    private IKeypadDevice _device;
    private int _currentCase;
    private bool _connected;
    private string _connectionDetail = "";
    private DateTime? _lastCheck;
    private string _errorText = "";
    private bool _settingsOpen;
    private string _firstInput = "", _kitNameInput = "", _kitNote = "";
    private string _countInput = "", _baseIdInput = "", _warnInput = "", _stopInput = "", _addressInput = "", _reportText = "";
    private bool _practiceInput, _networkInput, _lanInput;
    private string _lanPortInput = "", _lanKeyInput = "", _lanText = "";
    private LanLinkServer? _lanServer;
    private readonly VoteJournal _journal = new();
    private bool _journalFailed;
    private Roster _roster = Roster.Empty;
    private readonly PollHost _pollHost;
    private readonly LinkServer _linkServer;
    private AddInState _addInState;
    private string _addInNote = "";

    public MainViewModel(AppSettings settings, string? notice, Dispatcher dispatcher,
        IReadOnlyDictionary<int, (double Volts, int Rf)?>? practiceScenario = null)
    {
        _dispatcher = dispatcher;
        _settings = settings;
        _practiceScenario = practiceScenario;
        // パワポ用アドインからの頼みごとを受ける窓口。機器は設定で入れ替わるので、その時点の機器に渡す
        _pollHost = new PollHost(() => _board!.KeypadCount, () => _connected,
            startVoting: q => _device!.StartVoting(q), stopVoting: () => _device!.StopVoting(), firstKeypad: () => _board!.FirstKeypad,
            checkReport: () => _checkReport, startCheck: () => _dispatcher.Invoke(StartCheckFromLink));
        // 締切のときに機器を止められなかった、など。回は閉じてあるが、黙らずに記録と画面に出す
        _pollHost.Problem += problem =>
        {
            _log.Write("投票：" + problem);
            _dispatcher.BeginInvoke(() => ErrorText = problem);
        };
        _pollHost.Submitted += (round, press, result) => Journal(() => _journal.Press(_settings.Practice, round, press, result));
        _pollHost.RoundChanged += round =>
        {
            Journal(() => _journal.Round(_settings.Practice, round));
            _dispatcher.BeginInvoke(() => Raise(nameof(CanExportVotes)));
        };
        (_board, _device) = Build(settings);
        _linkServer = new LinkServer(_pollHost.Handle, onProblem: problem => _log.Write("アドインとの窓口：" + problem));
        _linkServer.Start();
        if (StartLan(settings) is { } lanProblem) notice = notice is null ? lanProblem : notice + "\n" + lanProblem;
        ErrorText = notice ?? "";
        StartOrEndCheckCommand = new RelayCommand(_ => { if (_board.IsChecking) EndCheck(); else StartCheck(); });
        RecheckCaseCommand = new RelayCommand(_ => RecheckCase(), () => _lastCheck is not null || _board.IsChecking);
        ConnectCommand = new RelayCommand(_ => TryConnect());
        DismissErrorCommand = new RelayCommand(_ => ErrorText = "");
        ToggleSettingsCommand = new RelayCommand(_ => ToggleSettings());
        ApplySettingsCommand = new RelayCommand(_ => ApplySettings());
        SaveKitCommand = new RelayCommand(_ => SaveKit());
        DeleteKitCommand = new RelayCommand(_ => DeleteKit());
        FindReceiverCommand = new RelayCommand(_ => FindReceiver(), () => _scan is null);
        InstallAddInCommand = new RelayCommand(_ => InstallAddIn());
        RemoveAddInCommand = new RelayCommand(_ => RemoveAddIn(), () => _addInState != AddInState.NotInstalled);
        _addInState = AddInInstaller.State();
        _timer = new DispatcherTimer(TimeSpan.FromMilliseconds(200), DispatcherPriority.Background, (_, _) => Tick(), dispatcher);
        if (settings.Practice) TryConnect();
        Refresh();
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    public ObservableCollection<CaseTabVm> Tabs { get; } = [];
    public ObservableCollection<CellVm> Cells { get; } = [];
    public ObservableCollection<IssueVm> Issues { get; } = [];
    public ObservableCollection<OtherCaseVm> OtherCases { get; } = [];

    public ICommand StartOrEndCheckCommand { get; }
    public ICommand RecheckCaseCommand { get; }
    public ICommand ConnectCommand { get; }
    public ICommand DismissErrorCommand { get; }
    public ICommand ToggleSettingsCommand { get; }
    public ICommand ApplySettingsCommand { get; }
    public ICommand SaveKitCommand { get; }
    public ICommand DeleteKitCommand { get; }
    public ICommand FindReceiverCommand { get; }
    public ICommand InstallAddInCommand { get; }
    public ICommand RemoveAddInCommand { get; }

    public string DeviceName => _device.DisplayName;
    public bool IsPractice => _settings.Practice;
    public bool IsConnected => _connected;
    public bool ShowConnectButton => !_connected;
    public Brush LampBrush => _connected ? Palette.Link : Palette.Dim;
    public string ConnectionText => _connected ? (IsPractice ? "接続中" : $"接続中　{_connectionDetail}") : "未接続";
    public string RespondedText { get; private set; } = "0";
    public string TotalText { get; private set; } = "";
    public string StopText { get; private set; } = "0";
    public string WarnText { get; private set; } = "0";
    public Brush StopBrush { get; private set; } = Palette.Sub;
    public Brush WarnBrush { get; private set; } = Palette.Sub;
    public string LastCheckText => _board.IsChecking ? "チェック中" : _lastCheck is { } t ? $"最終チェック {t:HH:mm}" : "まだチェックしていません";
    public string CheckButtonText => _board.IsChecking ? "チェックを終える" : "全台をチェック";
    public string IssuesEmptyText { get; private set; } = "";
    public bool HasIssuesEmptyText => IssuesEmptyText.Length > 0;
    public bool HasOtherCases => OtherCases.Count > 0;
    public string OutOfRangeText { get; private set; } = "";
    public bool HasOutOfRange => OutOfRangeText.Length > 0;
    public string LogPath => _log.FilePath;
    public bool IsChecking => _board.IsChecking;
    public bool CanExport => _lastCheck is not null && !_board.IsChecking;

    public string ErrorText
    {
        get => _errorText;
        set { _errorText = value; Raise(); Raise(nameof(HasError)); }
    }
    public bool HasError => _errorText.Length > 0;

    public bool SettingsOpen { get => _settingsOpen; private set { _settingsOpen = value; Raise(); } }
    public string CountInput { get => _countInput; set { _countInput = value; Raise(); } }
    public string FirstInput { get => _firstInput; set { _firstInput = value; Raise(); } }
    public ObservableCollection<KitVm> Kits { get; } = [];
    public string KitNameInput { get => _kitNameInput; set { _kitNameInput = value; Raise(); } }
    /// <summary>組を選んだ、覚えた、消したときの知らせ。</summary>
    public string KitNote { get => _kitNote; private set { _kitNote = value; Raise(); Raise(nameof(HasKitNote)); } }
    public bool HasKitNote => _kitNote.Length > 0;
    public string BaseIdInput { get => _baseIdInput; set { _baseIdInput = value; Raise(); } }
    public string WarnInput { get => _warnInput; set { _warnInput = value; Raise(); } }
    public string StopInput { get => _stopInput; set { _stopInput = value; Raise(); } }
    public bool PracticeInput { get => _practiceInput; set { _practiceInput = value; Raise(); Raise(nameof(RealInput)); } }
    public bool RealInput { get => !_practiceInput; set => PracticeInput = !value; }
    public bool NetworkInput { get => _networkInput; set { _networkInput = value; Raise(); Raise(nameof(UsbInput)); } }
    public bool UsbInput { get => !_networkInput; set => NetworkInput = !value; }
    public string AddressInput { get => _addressInput; set { _addressInput = value; Raise(); } }
    public bool LanInput { get => _lanInput; set { _lanInput = value; Raise(); } }
    public string LanPortInput { get => _lanPortInput; set { _lanPortInput = value; Raise(); } }
    public string LanKeyInput { get => _lanKeyInput; set { _lanKeyInput = value; Raise(); } }
    /// <summary>LAN の窓口の今の状態（開いているか、この PC のアドレス）。</summary>
    public string LanText { get => _lanText; private set { _lanText = value; Raise(); } }

    /// <summary>LAN の窓口を、設定に合わせて開け閉めする。開けなかったら理由を返す。</summary>
    private string? StartLan(AppSettings s)
    {
        if (_lanServer is { } old)
        {
            old.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(2));
            _lanServer = null;
        }
        // 起動のときに「この起動だけ」の窓口を指定されていれば、保存してある設定より優先する
        var lanPort = s.LanForThisRun?.Port ?? s.LanPort;
        var lanKey = s.LanForThisRun?.Key ?? s.LanKey;
        if (s.LanForThisRun is null && !s.LanEnabled)
        {
            LanText = "LAN の窓口：閉じています（この PC の PowerPoint からだけ使えます）";
            return null;
        }
        try
        {
            var server = new LanLinkServer(_pollHost.Handle, lanPort, lanKey, onProblem: problem => _log.Write("LAN の窓口：" + problem));
            server.Start();
            _lanServer = server;
        }
        catch (System.Net.Sockets.SocketException ex)
        {
            LanText = "LAN の窓口：開けませんでした";
            return $"LAN の窓口を開けませんでした。ポート番号 {lanPort} をほかのソフトが使っているときは、「設定」で別の番号にしてください。（{ex.Message}）";
        }
        var addresses = LocalAddresses();
        LanText = "LAN の窓口：開いています　この PC のアドレス："
            + (addresses.Count > 0 ? string.Join("、", addresses.Select(a => lanPort == LanLink.DefaultPort ? a : $"{a}:{lanPort}")) : "見つかりません（LAN ケーブルを確かめてください）");
        return null;
    }

    /// <summary>この PC の LAN のアドレス（IPv4）。ほかの PC のアドインに入れてもらう。</summary>
    private static List<string> LocalAddresses()
    {
        var found = new List<string>();
        try
        {
            foreach (var nic in System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces())
            {
                if (nic.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up) continue;
                if (nic.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) continue;
                foreach (var unicast in nic.GetIPProperties().UnicastAddresses)
                {
                    if (unicast.Address.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork) found.Add(unicast.Address.ToString());
                }
            }
        }
        catch (System.Net.NetworkInformation.NetworkInformationException)
        {
            // アドレスを調べられなくても、窓口は開いている。画面には「見つかりません」と出る
        }
        return found;
    }
    /// <summary>調べ書きを書き出した結果の知らせ。</summary>
    public string ReportText { get => _reportText; private set { _reportText = value; Raise(); Raise(nameof(HasReportText)); } }
    public bool HasReportText => _reportText.Length > 0;

    /// <summary>通信部品の機能の定義と、旧ソフトの設定ファイルの中身を書き出す。書き出したファイルの場所を返す。失敗したら null。</summary>
    public string? WriteVendorReport()
    {
        if (_settings.VendorFolder is not { } folder)
        {
            ErrorText = "先に「旧ソフトのインストーラーから通信部品を取り込む」を行ってください。";
            return null;
        }
        try
        {
            var path = VendorReport.DefaultPath();
            // 設定ファイルは通信部品とは別のフォルダにあるため、取り出した場所の全体を調べる
            var root = folder.StartsWith(VendorLibrary.DefaultFolder, StringComparison.OrdinalIgnoreCase) ? VendorLibrary.DefaultFolder : folder;
            VendorReport.Write(root, VendorLibrary.FindDll(folder), path);
            ErrorText = "";
            ReportText = $"調べ書きを書き出しました：{path}";
            return path;
        }
        catch (Exception ex) when (VendorReport.IsExpected(ex))
        {
            ErrorText = $"調べ書きを書き出せませんでした。（{ex.Message}）";
            return null;
        }
    }

    public string VendorText => _settings.VendorFolder is { } f
        ? $"通信部品：取り込み済み（{f}）"
        : "通信部品：未取り込み（この PC に旧ソフトが入っていれば、その部品を使います）";

    /// <summary>旧ソフトのインストーラーから通信部品を取り出して、設定に覚える。</summary>
    public void ImportVendor(string msiPath)
    {
        if (_board.IsChecking)
        {
            ErrorText = "チェック中は取り込めません。先にチェックを終えてください。";
            return;
        }
        if (_pollHost.IsAccepting)
        {
            // 取り込むと機器を作り直すので、受付中の投票が止まってしまう
            ErrorText = "投票の受付中は取り込めません。投票を締め切ってから、もう一度押してください。";
            return;
        }
        try
        {
            var folder = VendorLibrary.ExtractFromInstaller(msiPath, VendorLibrary.DefaultFolder);
            var next = _settings with { VendorFolder = folder };
            next.Save();
            EndScan();
            _device.Dispose();
            _settings = next;
            _connected = false;
            _lastCheck = null; // 盤面を作り直すので、前のチェックの時刻は残さない
            (_board, _device) = Build(next);
            if (next.Practice) TryConnect();
            ErrorText = "";
            Raise(nameof(VendorText));
            Refresh();
        }
        catch (DeviceException ex)
        {
            ErrorText = ex.Message;
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            ErrorText = $"通信部品を取り込めませんでした。（{ex.Message}）";
        }
    }

    public string AddInText => _addInNote.Length > 0 ? _addInNote : _addInState switch
    {
        AddInState.Installed => "PowerPoint 用アドイン：入っています",
        AddInState.Stopped => "PowerPoint 用アドイン：PowerPoint に止められています。「PowerPoint にアドインを入れる」を押し直してください",
        _ => "PowerPoint 用アドイン：入っていません",
    };

    private void InstallAddIn()
    {
        try
        {
            AddInInstaller.Install();
            _addInNote = "PowerPoint 用アドイン：入れました。PowerPoint を開き直すと「keypoll」タブが出ます";
            ErrorText = "";
        }
        catch (Exception ex) when (AddInInstaller.IsExpected(ex))
        {
            _addInNote = "";
            ErrorText = AddInInstaller.Describe(ex);
        }
        RefreshAddInState();
    }

    private void RemoveAddIn()
    {
        try
        {
            _addInNote = AddInInstaller.Uninstall()
                ? "PowerPoint 用アドイン：外しました"
                : "PowerPoint 用アドイン：外しました。PowerPoint を開き直すと「keypoll」タブが消えます";
            ErrorText = "";
        }
        catch (Exception ex) when (AddInInstaller.IsExpected(ex))
        {
            _addInNote = "";
            ErrorText = AddInInstaller.Describe(ex);
        }
        RefreshAddInState();
    }

    private void RefreshAddInState()
    {
        _addInState = AddInInstaller.State();
        Raise(nameof(AddInText));
        CommandManager.InvalidateRequerySuggested();
    }

    public Roster Roster => _roster;

    /// <summary>投票を1回でも受け付けていれば、結果を書き出せる。</summary>
    public bool CanExportVotes => _pollHost.History().Count > 0;

    /// <summary>投票の集計と、台ごとの回答を書き出す。名前が .xlsx なら Excel の1つのファイル（シート2枚）、それ以外は CSV の2つのファイル。</summary>
    public void ExportVotes(string path)
    {
        try
        {
            if (PollExport.IsXlsx(path))
            {
                PollExport.WriteXlsx(path, _pollHost.History(), _roster);
                ErrorText = "";
                ReportText = $"投票の結果を書き出しました：{path}（シート「{PollExport.SummarySheet}」と「{PollExport.AnswersSheet}」）";
                return;
            }
            var answers = PollExport.Write(path, _pollHost.History(), _roster);
            ErrorText = "";
            ReportText = $"投票の結果を書き出しました：{path}（集計）、{answers}（台ごとの回答）";
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            ErrorText = $"書き出せませんでした。ファイルがほかのソフトで開かれていないか確かめてください。（{ex.Message}）";
        }
    }

    /// <summary>届いた入力の記録。書けなくても投票は止めないが、黙ってもいない（最初の1回だけ画面に出す）。</summary>
    private void Journal(Action write)
    {
        try
        {
            write();
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            if (_journalFailed) return;
            _journalFailed = true;
            _dispatcher.BeginInvoke(() => ErrorText = $"届いた入力の記録をファイルに書けていません。集計は続いています。場所：{VoteJournal.Folder}（{ex.Message}）");
        }
    }
    public string RosterText => _roster.Count == 0 ? "名簿なし（番号だけで表示）" : $"名簿 {_roster.Count}人";

    private static string RosterPath => System.IO.Path.Combine(AppSettings.Folder, "roster.csv");

    /// <summary>名簿を差し替える。</summary>
    public void SetRoster(Roster roster)
    {
        _roster = roster;
        Raise(nameof(RosterText));
        Refresh();
    }

    /// <summary>名簿の CSV を読み込み、次回の起動用に写しを保存する。</summary>
    public void ImportRoster(string path)
    {
        try
        {
            var (roster, problems) = Roster.Load(path);
            if (roster is null)
            {
                ErrorText = "名簿を読み込めませんでした。" + string.Join(" ", problems.Take(5)) + (problems.Count > 5 ? $" ほか{problems.Count - 5}件" : "");
                return;
            }
            System.IO.Directory.CreateDirectory(AppSettings.Folder);
            System.IO.File.Copy(path, RosterPath, overwrite: true);
            ErrorText = "";
            SetRoster(roster);
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            ErrorText = $"名簿のファイルを開けませんでした。ほかのソフトで開いていないか確かめてください。（{ex.Message}）";
        }
    }

    /// <summary>前回読み込んだ名簿があれば読む。</summary>
    public void LoadSavedRoster()
    {
        if (!System.IO.File.Exists(RosterPath)) return;
        try
        {
            var (roster, _) = Roster.Load(RosterPath);
            if (roster is null)
            {
                ErrorText = "保存してあった名簿が読めなかったため、名簿なしで起動しました。もう一度読み込んでください。";
                return;
            }
            SetRoster(roster);
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            ErrorText = $"保存してあった名簿を開けませんでした。（{ex.Message}）";
        }
    }

    /// <summary>書き出す対象（全台）。</summary>
    public IReadOnlyList<KeypadState> AllStates() => _board.AllStates();
    /// <summary>いちばん小さいキーパッドの番号。</summary>
    public int FirstKeypad => _board.FirstKeypad;
    public int LastKeypad => _board.LastKeypad;

    private (CheckBoard, IKeypadDevice) Build(AppSettings s)
    {
        IKeypadDevice device = s.Practice
            ? new SimulatedDevice(s.KeypadCount, _practiceScenario ?? SimulatedDevice.SampleIssues, firstKeypad: s.FirstKeypad)
            : new SunVoteDevice(s.BaseId, _log, s.VendorFolder, s.ConnectionMode, s.NetworkAddress, action => _dispatcher.Invoke(action));
        device.ReadingReceived += _queue.Enqueue;
        device.KeyPressed += press => _pollHost.Submit(press);
        device.ConnectionChanged += (ok, detail) => _dispatcher.BeginInvoke(() => OnConnectionChanged(ok, detail));
        var thresholds = new Thresholds
        {
            BatteryWarnVolts = s.BatteryWarnVolts,
            BatteryStopVolts = s.BatteryStopVolts,
            RfWarnBelow = device.DefaultRfWarnBelow,
        };
        return (new CheckBoard(s.KeypadCount, thresholds, s.FirstKeypad), device);
    }

    private void OnConnectionChanged(bool ok, string detail)
    {
        var wasConnected = _connected;
        _connected = ok;
        _connectionDetail = detail;
        if (wasConnected && !ok)
        {
            ErrorText = _board.IsChecking
                ? "受信機との接続が切れました。それまでの応答は残しています。USB を挿し直してください。"
                : "受信機との接続が切れました。USB を挿し直してください。";
        }
        else if (!ok)
        {
            // つながる前の失敗も、理由を画面に出す（記録ファイルにしか残らないと、何が起きたか分からない）
            ErrorText = $"受信機につながりませんでした：{detail}。ケーブル、受信機の電源、「設定」の値を確かめてから「接続」を押すと、つなぎ直します。";
        }
        RaiseStatus();
    }

    /// <summary>受信機につなぐ。つなげなかったら理由を返す。</summary>
    private string? ConnectProblem()
    {
        // 受信機との接続は1つだけにする。探している最中に、もう1本開かない
        if (_scan is not null) return "受信機を探している途中です。終わるまで少し待ってから、もう一度押してください。";
        try
        {
            _device.Connect();
            return null;
        }
        catch (DeviceException ex)
        {
            return ex.Message;
        }
    }

    private bool TryConnect()
    {
        if (ConnectProblem() is not { } problem) return true;
        ErrorText = problem;
        return false;
    }

    /// <summary>アドインに返す機器チェックのまとめ。画面のスレッドで作り、窓口のスレッドから読む。</summary>
    private volatile CheckReport? _checkReport;

    /// <summary>アドインから頼まれた機器チェックを始める。始められなかったら理由を返す。画面のスレッドで呼ぶ。</summary>
    private string? StartCheckFromLink()
    {
        if (_board.IsChecking) return "機器チェックは、もう始まっています。";
        if (_scan is not null) return "受信機アプリが受信機を探している途中です。少し待ってから、もう一度押してください。";
        var problem = StartCheckProblem();
        if (problem is not null) ErrorText = problem;
        Refresh();
        return problem;
    }

    public void StartCheck()
    {
        if (StartCheckProblem() is { } problem) ErrorText = problem;
        Refresh();
    }

    /// <summary>
    /// 全台のチェックを始める。始められなかったら理由を返す。
    /// 機器を先に始め、うまくいってから盤面を「応答待ち」に戻す。始められなかったときに、前の結果を消さないため。
    /// </summary>
    private string? StartCheckProblem()
    {
        if (_pollHost.IsAccepting) return "投票の受付中は、機器チェックを始められません。投票を締め切ってから、もう一度押してください。";
        if (ConnectProblem() is { } connectProblem) return connectProblem;
        try
        {
            // 前のチェックの残りを捨ててから始める。始めたあとに届く応答は、下の Begin のあとで盤面に入る
            while (_queue.TryDequeue(out _)) { }
            _device.StartMonitoring();
        }
        catch (DeviceException ex)
        {
            return ex.Message;
        }
        _board.Begin();
        return null;
    }

    public void EndCheck()
    {
        DrainQueue();
        try
        {
            _device.StopMonitoring();
        }
        catch (DeviceException ex)
        {
            // 機器を止められなくても、画面のチェックは終える（応答はここまでの分で確定する）
            ErrorText = ex.Message;
        }
        _board.End();
        _lastCheck = DateTime.Now;
        Refresh();
    }

    private void RecheckCase()
    {
        if (_pollHost.IsAccepting)
        {
            ErrorText = "投票の受付中は、機器チェックを始められません。投票を締め切ってから、もう一度押してください。";
            return;
        }
        if (!TryConnect()) return;
        try
        {
            // 機器を先に始める。始められなかったときに、このケースを「応答待ち」のまま残さないため
            _device.StartMonitoring();
            _board.ResetCase(_currentCase);
        }
        catch (DeviceException ex)
        {
            ErrorText = ex.Message;
        }
        Refresh();
    }

    private bool DrainQueue()
    {
        var any = false;
        while (_queue.TryDequeue(out var reading))
        {
            _board.Apply(reading);
            any = true;
        }
        return any;
    }

    private bool _logFailureShown;

    /// <summary>記録ファイルに書けていないことを、1回だけ画面に出す。ほかの知らせが出ているあいだは、それが消えるまで待つ。</summary>
    private void ShowLogFailureOnce()
    {
        if (_logFailureShown || ErrorText.Length > 0 || _log.Failure is not { } reason) return;
        _logFailureShown = true;
        ErrorText = $"記録ファイルに書けていません。接続と投票は続いています。ほかのソフトで記録ファイルを開いていたら閉じてください。場所：{_log.FilePath}（{reason}）";
    }

    private void Tick()
    {
        ShowLogFailureOnce();
        var changed = DrainQueue();
        if (_board.IsChecking && _board.Summary().WaitingCount == 0)
        {
            EndCheck(); // 全台から応答が来たら自動で終える
            return;
        }
        if (changed) Refresh();
    }

    /// <summary>届いている応答をすぐ画面に反映する（画面の撮影用）。</summary>
    public void FlushNow()
    {
        DrainQueue();
        Refresh();
    }

    private void SelectCase(int index)
    {
        _currentCase = index;
        Refresh();
    }

    private void ToggleSettings()
    {
        if (!SettingsOpen)
        {
            CountInput = _settings.KeypadCount.ToString(CultureInfo.InvariantCulture);
            FirstInput = _settings.FirstKeypad.ToString(CultureInfo.InvariantCulture);
            KitNameInput = "";
            KitNote = "";
            ShowKits();
            BaseIdInput = _settings.BaseId.ToString(CultureInfo.InvariantCulture);
            WarnInput = _settings.BatteryWarnVolts.ToString("0.0#", CultureInfo.InvariantCulture);
            StopInput = _settings.BatteryStopVolts.ToString("0.0#", CultureInfo.InvariantCulture);
            PracticeInput = _settings.Practice;
            NetworkInput = _settings.ConnectionMode == ReceiverConnection.Network;
            AddressInput = _settings.NetworkAddress;
            LanInput = _settings.LanEnabled;
            LanPortInput = _settings.LanPort.ToString(CultureInfo.InvariantCulture);
            // まだ合言葉が無ければ、当てられにくい物を作って入れておく（変えてもよい）
            LanKeyInput = _settings.LanKey.Length > 0 ? _settings.LanKey : LanLink.NewKey();
        }
        SettingsOpen = !SettingsOpen;
    }

    private void ApplySettings()
    {
        if (_board.IsChecking)
        {
            ErrorText = "チェック中は設定を変えられません。先にチェックを終えてください。";
            return;
        }
        if (_pollHost.IsAccepting)
        {
            // 設定を変えると機器を作り直すので、受付中の投票が止まってしまう
            ErrorText = "投票の受付中は設定を変えられません。投票を締め切ってから、もう一度押してください。";
            return;
        }
        if (!int.TryParse(CountInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var count)
            || !int.TryParse(FirstInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var first)
            || !int.TryParse(BaseIdInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var baseId)
            || !double.TryParse(WarnInput.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var warn)
            || !double.TryParse(StopInput.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var stop)
            || !int.TryParse(LanPortInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var lanPort))
        {
            ErrorText = "設定は半角の数字で入れてください。";
            return;
        }
        var next = _settings with { KeypadCount = count, FirstKeypad = first, BaseId = baseId, BatteryWarnVolts = warn, BatteryStopVolts = stop, Practice = PracticeInput,
            ConnectionMode = NetworkInput ? ReceiverConnection.Network : ReceiverConnection.Usb, NetworkAddress = AddressInput.Trim(),
            LanEnabled = LanInput, LanPort = lanPort, LanKey = LanKeyInput.Trim() };
        if (next.Validate() is { } problem)
        {
            ErrorText = problem;
            return;
        }
        try
        {
            next.Save();
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            ErrorText = $"設定を保存できませんでした。（{ex.Message}）";
            return;
        }
        EndScan();
        _device.Dispose();
        _settings = next;
        _connected = false;
        _lastCheck = null;
        _currentCase = 0;
        (_board, _device) = Build(next);
        ErrorText = StartLan(next) ?? "";
        SettingsOpen = false;
        if (next.Practice) TryConnect();
        Refresh();
    }

    private void ShowKits()
    {
        Kits.Clear();
        foreach (var kit in _settings.Kits)
        {
            var picked = kit;
            Kits.Add(new KitVm(kit.Label, new RelayCommand(_ => PickKit(picked))));
        }
    }

    /// <summary>組の値を、設定の欄に入れる。「この設定にする」を押すまでは、何も変わらない。</summary>
    private void PickKit(EquipmentKit kit)
    {
        BaseIdInput = kit.BaseId.ToString(CultureInfo.InvariantCulture);
        AddressInput = kit.Address;
        NetworkInput = true;
        FirstInput = kit.FirstKeypad.ToString(CultureInfo.InvariantCulture);
        CountInput = kit.KeypadCount.ToString(CultureInfo.InvariantCulture);
        KitNameInput = kit.Name;
        KitNote = $"「{kit.Name}」の値を下の欄に入れました。「この設定にする」を押すと切り替わります。";
    }

    /// <summary>受信機を探して待つ長さ。通信部品が答えを返すまでの時間は実機で未確認のため、長めに取ってある。</summary>
    private static readonly TimeSpan ScanWait = TimeSpan.FromSeconds(10);
    private SunVoteDevice? _scan;
    private DispatcherTimer? _scanTimer;
    private readonly SortedDictionary<int, int> _scanStates = [];

    /// <summary>
    /// 機材の組の受信機にまとめて呼びかけ、答えた受信機の組の値を設定の欄に入れる。
    /// 旧ソフトの「番号とアドレスをまとめて渡して、答えた受信機を使う」つなぎ方と同じ呼び方。
    /// </summary>
    private void FindReceiver()
    {
        if (_scan is not null) return;
        if (_board.IsChecking)
        {
            KitNote = "チェック中は探せません。先にチェックを終えてください。";
            return;
        }
        if (_pollHost.IsAccepting)
        {
            KitNote = "投票の受付中は探せません。締め切ってから、もう一度押してください。";
            return;
        }
        var (plan, problem) = ReceiverScan.Plan(_settings.Kits);
        if (plan is null)
        {
            KitNote = problem!;
            return;
        }
        // 受信機との接続は1つだけにする。実機につないでいるときは、先に閉じる（次に「接続」や「全台をチェック」を押すと、つなぎ直す）
        if (!_settings.Practice)
        {
            _device.Dispose();
            _connected = false;
            _connectionDetail = "";
            RaiseStatus();
        }
        var scan = SunVoteDevice.ForScan(plan, _log, _settings.VendorFolder, action => _dispatcher.Invoke(action));
        scan.BaseStateChanged += (id, state) => _dispatcher.BeginInvoke(() => OnScanState(scan, plan, id, state));
        _scan = scan;
        _scanStates.Clear();
        try
        {
            scan.Connect();
        }
        catch (DeviceException ex)
        {
            EndScan();
            KitNote = ex.Message;
            return;
        }
        _scanTimer = new DispatcherTimer(ScanWait, DispatcherPriority.Normal, (_, _) => OnScanTimeout(scan, plan), _dispatcher);
        _scanTimer.Start();
        KitNote = $"受信機を探しています（{string.Join("、", plan.Asked.Select(k => $"{k.BaseId}番 {k.Address}"))}）。最長 {ScanWait.TotalSeconds:0} 秒かかります。";
        CommandManager.InvalidateRequerySuggested();
    }

    private void OnScanState(SunVoteDevice scan, ScanPlan plan, int baseId, int state)
    {
        if (!ReferenceEquals(scan, _scan)) return; // もう終えた探し物の、遅れて届いた知らせ
        _scanStates[baseId] = state;
        if (state != 1) return;
        EndScan();
        var matches = ReceiverScan.Matches(_settings.Kits, baseId);
        if (matches.Count == 1)
        {
            PickKit(matches[0]);
            KitNote = $"「{matches[0].Name}」の受信機（{baseId}番）が答えました。値を下の欄に入れました。「この設定にする」を押すと切り替わります。";
        }
        else if (matches.Count > 1)
        {
            KitNote = $"受信機 {baseId}番が答えました。この番号の組が {matches.Count} つあります（{string.Join("、", matches.Select(k => $"「{k.Name}」"))}）。使う組のボタンを押してください。";
        }
        else
        {
            KitNote = $"受信機 {baseId}番が答えましたが、この番号の組がありません。受信機の番号の欄に {baseId} を入れて試してください。";
        }
    }

    private void OnScanTimeout(SunVoteDevice scan, ScanPlan plan)
    {
        if (!ReferenceEquals(scan, _scan)) return;
        var heard = _scanStates.Count == 0
            ? "受信機からの知らせは1つも届きませんでした。"
            : "届いた知らせ：" + string.Join("、", _scanStates.Select(p => $"{p.Key}番＝{ReceiverScan.StateText(p.Value)}")) + "。";
        var leftOut = plan.LeftOut.Count == 0 ? "" : $"一度に探せるのは {ReceiverScan.MaxTargets} 台までのため、{string.Join("、", plan.LeftOut.Select(k => $"「{k.Name}」"))} は探していません。";
        EndScan();
        KitNote = $"どの組の受信機も答えませんでした。{heard}{leftOut}LAN ケーブル、受信機の電源、PC の LAN のアドレス（受信機と同じ並びの固定のアドレス）を確かめてください。";
    }

    private void EndScan()
    {
        _scanTimer?.Stop();
        _scanTimer = null;
        var scan = _scan;
        _scan = null;
        scan?.Dispose();
        CommandManager.InvalidateRequerySuggested();
    }

    /// <summary>今の欄の値を、名前を付けて組として覚える（同じ名前があれば入れ替える）。</summary>
    private void SaveKit()
    {
        if (!int.TryParse(CountInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var count)
            || !int.TryParse(FirstInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var first)
            || !int.TryParse(BaseIdInput.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var baseId))
        {
            KitNote = "台数、最初の番号、受信機の番号は、半角の数字で入れてください。";
            return;
        }
        var name = KitNameInput.Trim();
        var (kits, problem) = EquipmentKit.Put(_settings.Kits, new EquipmentKit(name, baseId, AddressInput, first, count));
        if (kits is null)
        {
            KitNote = problem!;
            return;
        }
        if (StoreKits(kits)) KitNote = $"「{name}」を覚えました。";
    }

    private void DeleteKit()
    {
        var name = KitNameInput.Trim();
        if (!_settings.Kits.Any(k => k.Name == name))
        {
            KitNote = name.Length == 0 ? "消す組のボタンを押してから、もう一度押してください。" : $"「{name}」という組はありません。";
            return;
        }
        if (StoreKits([.. _settings.Kits.Where(k => k.Name != name)])) KitNote = $"「{name}」を消しました。";
    }

    /// <summary>組の一覧だけを保存する。ほかの設定と、動いている機器はそのまま。</summary>
    private bool StoreKits(IReadOnlyList<EquipmentKit> kits)
    {
        var next = _settings with { Kits = kits };
        try
        {
            next.Save();
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            KitNote = $"組を保存できませんでした。（{ex.Message}）";
            return false;
        }
        _settings = next;
        ShowKits();
        return true;
    }

    private void Refresh()
    {
        if (_currentCase >= _board.CaseCount) _currentCase = 0;
        var cases = _board.Cases();
        var all = _board.AllStates();

        Tabs.Clear();
        foreach (var c in cases)
        {
            var index = c.Index;
            var quiet = c.StopCount == 0 && c.WarnCount == 0;
            var quietText = c.WaitingCount > 0 ? $"応答待ち {c.WaitingCount}"
                : all[c.From - _board.FirstKeypad].Verdict == Verdict.NotChecked ? "未チェック" : "異常なし";
            Tabs.Add(new CaseTabVm(index, $"{c.From}–{c.To}", index == _currentCase,
                c.StopCount > 0, c.StopCount.ToString(CultureInfo.InvariantCulture),
                c.WarnCount > 0, c.WarnCount.ToString(CultureInfo.InvariantCulture),
                quiet, quietText, quiet && quietText == "異常なし", new RelayCommand(_ => SelectCase(index))));
        }

        Cells.Clear();
        Issues.Clear();
        var current = _board.CaseStates(_currentCase);
        foreach (var s in current)
        {
            Cells.Add(ToCell(s));
        }
        foreach (var s in current.Where(s => s.Verdict is Verdict.Stop or Verdict.Warn).OrderBy(s => s.Verdict == Verdict.Stop ? 0 : 1).ThenBy(s => s.KeyId))
        {
            Issues.Add(new IssueVm(s.KeyId.ToString(CultureInfo.InvariantCulture), s.Verdict == Verdict.Stop,
                Texts.VerdictWord(s.Verdict), Texts.CauseDetail(s), Texts.Advice(s.Cause), FormatPerson(_roster.Find(s.KeyId))));
        }
        IssuesEmptyText = Issues.Count > 0 ? ""
            : current.Any(s => s.Verdict == Verdict.Waiting) ? "応答を待っています"
            : current[0].Verdict == Verdict.NotChecked ? "まだチェックしていません"
            : "ありません";

        OtherCases.Clear();
        foreach (var c in cases.Where(c => c.Index != _currentCase && (c.StopCount > 0 || c.WarnCount > 0)))
        {
            var index = c.Index;
            var marks = all.Skip(c.From - _board.FirstKeypad).Take(c.To - c.From + 1)
                .Where(s => s.Verdict is Verdict.Stop or Verdict.Warn)
                .Select(s => new IssueMarkVm(s.Verdict == Verdict.Stop, s.KeyId.ToString(CultureInfo.InvariantCulture)))
                .ToList();
            // 行に収まる数だけ番号を出し、残りは台数で示す
            const int show = 4;
            if (marks.Count > show)
            {
                var rest = marks.Count - show;
                marks = [.. marks.Take(show), new IssueMarkVm(false, $"ほか{rest}台", HasLamp: false)];
            }
            OtherCases.Add(new OtherCaseVm($"{c.From}–{c.To}", marks, new RelayCommand(_ => SelectCase(index)), index));
        }

        var outOfRange = _board.OutOfRangeIds;
        OutOfRangeText = outOfRange.Count == 0 ? ""
            : $"登録した番号（{_board.FirstKeypad}〜{_board.LastKeypad}）の外の番号から応答がありました：{string.Join("、", outOfRange.Take(10))}{(outOfRange.Count > 10 ? " ほか" : "")}。設定（最初の番号と台数）か、キーパッドの番号を確かめてください。";

        var sum = _board.Summary();
        _checkReport = new CheckReport(_board.IsChecking, _lastCheck is not null, sum.Total, sum.Responded, sum.StopCount, sum.WarnCount);
        RespondedText = sum.Responded.ToString(CultureInfo.InvariantCulture);
        TotalText = $" / {sum.Total}";
        StopText = sum.StopCount.ToString(CultureInfo.InvariantCulture);
        WarnText = sum.WarnCount.ToString(CultureInfo.InvariantCulture);
        StopBrush = sum.StopCount > 0 ? Palette.Red : Palette.Sub;
        WarnBrush = sum.WarnCount > 0 ? Palette.Amber : Palette.Sub;
        RaiseStatus();
        foreach (var name in new[] { nameof(RespondedText), nameof(TotalText), nameof(StopText), nameof(WarnText), nameof(StopBrush),
                     nameof(WarnBrush), nameof(IssuesEmptyText), nameof(HasIssuesEmptyText), nameof(HasOtherCases),
                     nameof(OutOfRangeText), nameof(HasOutOfRange), nameof(CanExport) })
        {
            Raise(name);
        }
        CommandManager.InvalidateRequerySuggested();
    }

    private static string FormatPerson(RosterEntry? e) =>
        e is null ? "" : e.Group.Length > 0 ? $"{e.Name}（{e.Group}）" : e.Name;

    private static CellVm ToCell(KeypadState s)
    {
        var number = s.KeyId.ToString(CultureInfo.InvariantCulture);
        return s.Verdict switch
        {
            Verdict.Stop => new CellVm(number, Texts.CauseShort(s.Cause), Palette.Red, Palette.White, Palette.Red, true),
            Verdict.Warn => new CellVm(number, Texts.CauseShort(s.Cause), Palette.Amber, Palette.Dark, Palette.Amber, true),
            Verdict.Ok => new CellVm(number, "", Palette.Green, Palette.White, Palette.Green, false),
            // まだ応答がない台は、応答済みの台より暗くして区別する
            _ => new CellVm(number, "", Palette.Chassis, Palette.Dim, Palette.Edge, false),
        };
    }

    private void RaiseStatus()
    {
        foreach (var name in new[] { nameof(DeviceName), nameof(IsPractice), nameof(IsConnected), nameof(ShowConnectButton), nameof(LampBrush),
                     nameof(ConnectionText), nameof(LastCheckText), nameof(CheckButtonText) })
        {
            Raise(name);
        }
    }

    private void Raise([CallerMemberName] string? name = null) =>
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

    public void Dispose()
    {
        _timer.Stop();
        _linkServer.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(2));
        _lanServer?.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(2));
        EndScan();
        _device.Dispose();
    }
}

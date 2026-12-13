using System.Diagnostics;
using System.IO;
using System.Windows;
using Keypoll.Core;
using Microsoft.Win32;

namespace Keypoll.Receiver;

public partial class MainWindow : Window
{
    private readonly MainViewModel _vm;

    public MainWindow(MainViewModel vm)
    {
        InitializeComponent();
        _vm = vm;
        DataContext = vm;
        Closed += (_, _) => vm.Dispose();
    }

    /// <summary>画面の撮影で使う、描画の根。</summary>
    public FrameworkElement RootElement => Root;

    private void Export_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog
        {
            Title = "チェック結果を書き出す",
            Filter = "CSV ファイル (*.csv)|*.csv",
            FileName = $"keypoll-check-{DateTime.Now:yyyyMMdd-HHmm}.csv",
        };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            CsvExport.Write(dialog.FileName, _vm.AllStates(), _vm.Roster, _vm.FirstKeypad, _vm.LastKeypad);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _vm.ErrorText = $"書き出せませんでした。ファイルがほかのソフトで開かれていないか確かめてください。（{ex.Message}）";
        }
    }

    private void ExportVotes_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog
        {
            Title = "投票の結果を書き出す",
            Filter = "Excel ブック (*.xlsx)|*.xlsx|CSV ファイル (*.csv)|*.csv",
            DefaultExt = ".xlsx",
            AddExtension = true,
            FileName = $"keypoll-vote-{DateTime.Now:yyyyMMdd-HHmm}",
        };
        if (dialog.ShowDialog(this) == true) _vm.ExportVotes(dialog.FileName);
    }

    private void ImportRoster_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "名簿を読み込む（列は 番号,名前,所属）",
            Filter = "CSV ファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*",
        };
        if (dialog.ShowDialog(this) == true) _vm.ImportRoster(dialog.FileName);
    }

    private void ImportVendor_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "旧ソフトのインストーラーを選ぶ（PowerComEliteforOffice32bit.msi）",
            Filter = "インストーラー (*.msi)|*.msi",
        };
        if (dialog.ShowDialog(this) != true) return;
        Cursor = System.Windows.Input.Cursors.Wait;
        try
        {
            _vm.ImportVendor(dialog.FileName);
        }
        finally
        {
            Cursor = null;
        }
    }

    private void WriteVendorReport_Click(object sender, RoutedEventArgs e)
    {
        Cursor = System.Windows.Input.Cursors.Wait;
        try
        {
            if (_vm.WriteVendorReport() is not null) OpenLogFolder_Click(sender, e);
        }
        finally
        {
            Cursor = null;
        }
    }

    private void OpenLogFolder_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            Directory.CreateDirectory(CommLog.Folder);
            Process.Start(new ProcessStartInfo("explorer.exe", $"\"{CommLog.Folder}\"") { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            _vm.ErrorText = $"記録ファイルの場所を開けませんでした。場所：{CommLog.Folder}（{ex.Message}）";
        }
    }
}

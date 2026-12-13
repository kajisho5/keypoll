using System.Globalization;
using System.IO;
using System.Text;

namespace Keypoll.Receiver;

/// <summary>受信機とのやり取りの記録。実機での確認と不具合の調査に使う。</summary>
public sealed class CommLog
{
    private readonly object _gate = new();

    public static string Folder =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "keypoll", "logs");

    public string FilePath { get; } =
        Path.Combine(Folder, $"comm-{DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture)}.txt");

    private string? _failure;

    /// <summary>
    /// 記録に書けなかったことがあれば、その最初の理由。書けているあいだは null。
    /// 記録が書けなくても、接続や投票は止めない。その代わり、画面がこれを見て1回だけ知らせる。
    /// </summary>
    public string? Failure
    {
        get { lock (_gate) { return _failure; } }
    }

    public void Write(string line)
    {
        lock (_gate)
        {
            try
            {
                Directory.CreateDirectory(Folder);
                File.AppendAllText(FilePath,
                    $"{DateTime.Now.ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture)} {line}{Environment.NewLine}",
                    Encoding.UTF8);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // ほかのソフトが記録ファイルを開いたまま、など。ここで落とすと投票まで止まるので、理由を覚えて画面に任せる
                _failure ??= ex.Message;
            }
        }
    }
}

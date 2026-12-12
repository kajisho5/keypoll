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

    public void Write(string line)
    {
        lock (_gate)
        {
            Directory.CreateDirectory(Folder);
            File.AppendAllText(FilePath,
                $"{DateTime.Now.ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture)} {line}{Environment.NewLine}",
                Encoding.UTF8);
        }
    }
}

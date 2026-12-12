using System.Globalization;
using System.IO;
using System.Text;
using Keypoll.Core;

namespace Keypoll.Receiver;

/// <summary>
/// 届いた入力を、届いた順に1行ずつファイルに残す。受信機アプリが途中で止まっても、そこまでの回答が残る。
/// 練習モードの架空の投票は、別の名前のファイルに分ける。
/// </summary>
public sealed class VoteJournal
{
    private readonly object _gate = new();

    public static string Folder => Path.Combine(AppSettings.Folder, "votes");

    public static string PathFor(bool practice, DateTime day) =>
        Path.Combine(Folder, $"votes-{(practice ? "practice-" : "")}{day.ToString("yyyyMMdd", CultureInfo.InvariantCulture)}.csv");

    public void Press(bool practice, PollRound round, KeyPress press, AcceptResult result) =>
        Append(practice, PollExport.JournalLine(round, press, result));

    public void Round(bool practice, PollRound round)
    {
        var at = (round.IsOpen ? round.OpenedAt : round.ClosedAt) ?? DateTimeOffset.Now;
        Append(practice, string.Join(',', at.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture), CsvEscape(round.Question.Id),
            round.Round.ToString(CultureInfo.InvariantCulture), "", "", round.IsOpen ? "受付開始" : "締切"));
    }

    private static string CsvEscape(string value) =>
        value.IndexOfAny([',', '"', '\n', '\r']) >= 0 ? "\"" + value.Replace("\"", "\"\"") + "\"" : value;

    private void Append(bool practice, string line)
    {
        lock (_gate)
        {
            Directory.CreateDirectory(Folder);
            var path = PathFor(practice, DateTime.Now);
            var encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: !File.Exists(path));
            var text = (File.Exists(path) ? "" : PollExport.JournalHeader + "\r\n") + line + "\r\n";
            File.AppendAllText(path, text, encoding);
        }
    }
}

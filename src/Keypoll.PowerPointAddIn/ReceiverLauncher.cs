#nullable disable
using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// タブの「受信機アプリを起動」。受信機アプリの場所は、受信機アプリが「PowerPoint にアドインを入れる」のときに
    /// 書き残したファイルから読む（アドインは別のフォルダに写して使うので、隣を探しても見つからない）。
    /// </summary>
    internal static class ReceiverLauncher
    {
        /// <summary>場所を書いたファイルの名前。受信機アプリ側（AddInRegistration）と同じでなければならない。</summary>
        public const string PathFileName = "receiver-path.txt";
        public const string ExeName = "keypoll.exe";

        public static string PathFile =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "keypoll", "addin", PathFileName);

        /// <summary>書き残された中身から、起動してよい場所を取り出す。keypoll.exe への完全な道筋でなければ null。</summary>
        public static string Parse(string text)
        {
            var path = (text ?? "").Trim();
            if (path.Length == 0 || path.IndexOfAny(Path.GetInvalidPathChars()) >= 0) return null;
            if (!Path.IsPathRooted(path)) return null;
            return string.Equals(Path.GetFileName(path), ExeName, StringComparison.OrdinalIgnoreCase) ? path : null;
        }

        /// <summary>受信機アプリの場所。分からない、もうそこに無い、のときは null。</summary>
        public static string ReadPath()
        {
            string text;
            try
            {
                if (!File.Exists(PathFile)) return null;
                text = File.ReadAllText(PathFile, Encoding.UTF8);
            }
            catch (IOException)
            {
                return null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }
            var path = Parse(text);
            return path != null && File.Exists(path) ? path : null;
        }

        public static void Start(string path)
        {
            using (Process.Start(new ProcessStartInfo(path) { UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(path) }))
            {
            }
        }
    }
}

#nullable disable
using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// 受信機アプリのつなぐ先と、この PC の役目。
    /// 「この PC」なら同じ PC の受信機アプリに、「サーバー PC」なら LAN のサーバー PC の受信機アプリにつなぐ。
    /// バックアップは見るだけで、受付の開始も締切も送らない。
    /// LAN の決まり（合図、確かめの値）は、受信機アプリ側（Keypoll.Core の LanLink）と同じ。食い違いはテストで見つける。
    /// </summary>
    internal sealed class LinkSettings
    {
        public const int DefaultPort = 47611;
        public const int MaxAddressLength = 100;
        public const int MaxKeyLength = 64;

        public static readonly string[] TargetLabels = { "この PC", "サーバー PC（LAN）" };
        public static readonly string[] RoleLabels = { "メイン（操作する）", "バックアップ（見るだけ）" };

        /// <summary>true なら LAN のサーバー PC につなぐ。</summary>
        public bool UseServer;
        /// <summary>サーバー PC のアドレス。「192.168.0.10」か「192.168.0.10:47611」の形。</summary>
        public string Address = "";
        public string Key = "";
        /// <summary>true ならバックアップ（見るだけ）。</summary>
        public bool WatchOnly;

        public LinkSettings Copy() => (LinkSettings)MemberwiseClone();

        /// <summary>アドレスを、相手の名前と番号に分ける。読めなければ理由を返す。</summary>
        public static string ParseAddress(string address, out string host, out int port)
        {
            host = "";
            port = DefaultPort;
            var text = (address ?? "").Trim();
            if (text.Length == 0) return "サーバー PC のアドレスを入れてください（例：192.168.0.10）。";
            if (text.Length > MaxAddressLength) return "サーバー PC のアドレスが長すぎます。";
            var colon = text.LastIndexOf(':');
            if (colon >= 0)
            {
                if (!int.TryParse(text.Substring(colon + 1), NumberStyles.None, CultureInfo.InvariantCulture, out port) || port < 1024 || port > 65535)
                    return "アドレスの「:」の後ろは、1024 から 65535 の番号にしてください。";
                text = text.Substring(0, colon);
            }
            if (text.Length == 0) return "サーバー PC のアドレスを入れてください（例：192.168.0.10）。";
            foreach (var c in text)
            {
                var ok = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || c == '.' || c == '-';
                if (!ok) return "サーバー PC のアドレスは、半角の英数字と「.」「-」で入れてください。";
            }
            host = text;
            return null;
        }

        /// <summary>つなぐ前に確かめる。だめなら理由を返す。</summary>
        public string Problem()
        {
            if (!UseServer) return null;
            var problem = ParseAddress(Address, out _, out _);
            if (problem != null) return problem;
            if ((Key ?? "").Length == 0) return "合言葉を入れてください（サーバー PC の受信機アプリの「設定」に出ています）。";
            return null;
        }

        /// <summary>確かめの値。受信機アプリ側と同じ作り方。</summary>
        public static string Mac(string key, string nonce, string line)
        {
            using (var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(key)))
            {
                var hash = hmac.ComputeHash(Encoding.UTF8.GetBytes(nonce + "\n" + line));
                var hex = new StringBuilder(hash.Length * 2);
                foreach (var b in hash) hex.Append(b.ToString("x2", CultureInfo.InvariantCulture));
                return hex.ToString();
            }
        }

        // ---- 保存（1行に「名前=値」を1つ）----

        public string ToText() =>
            "target=" + (UseServer ? "server" : "local") + "\n" +
            "address=" + OneLine(Address) + "\n" +
            "key=" + OneLine(Key) + "\n" +
            "role=" + (WatchOnly ? "backup" : "main") + "\n";

        /// <summary>保存した文字から読む。知らない行は読み飛ばす。長すぎる値は捨てる。</summary>
        public static LinkSettings FromText(string text)
        {
            var settings = new LinkSettings();
            foreach (var raw in (text ?? "").Split('\n'))
            {
                var line = raw.TrimEnd('\r');
                var at = line.IndexOf('=');
                if (at <= 0) continue;
                var value = line.Substring(at + 1);
                switch (line.Substring(0, at))
                {
                    case "target": settings.UseServer = value == "server"; break;
                    case "address": if (value.Length <= MaxAddressLength) settings.Address = value; break;
                    case "key": if (value.Length <= MaxKeyLength) settings.Key = value; break;
                    case "role": settings.WatchOnly = value == "backup"; break;
                }
            }
            return settings;
        }

        private static string OneLine(string text) => (text ?? "").Replace("\r", "").Replace("\n", "");
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Net.Sockets;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>受信機アプリからの返事。</summary>
    internal sealed class LinkReply
    {
        public bool Ok;
        public string Error = "";
        public bool DeviceConnected;
        public int KeypadCount;
        public bool HasTally;
        public bool IsOpen;
        public int Responded;
        public int Eligible;
        public int[] ChoiceCounts = new int[0];
        public int? CorrectCount;
        public double? Average, Min, Max;
        public string QuestionId = "";
        /// <summary>制限時間つきの受付の、残りの秒数。制限時間が無いとき、締め切ったあとは null。</summary>
        public int? SecondsLeft;
        public bool HasCheck;
        public bool Checking;
        public bool CheckDone;
        public int CheckTotal, CheckResponded, CheckStop, CheckWarn;
        /// <summary>
        /// 頼みごとは送ったかもしれないが、返事を待ちきれずに打ち切った。
        /// 受信機アプリの側では、このあとで頼みごとが実行されることがある。
        /// </summary>
        public bool NoAnswer;
        /// <summary>受信機アプリが返事をした（断りの返事も含む）。つながらない、待ちきれない、読めない、のときは false。</summary>
        public bool Answered;
    }

    /// <summary>つなぐ先と役目の保存。受信機アプリの設定と同じフォルダに置く。</summary>
    internal static class AddInSettingsFile
    {
        public static string FilePath =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "keypoll", "addin-settings.txt");

        /// <summary>読めなければ初期値（この PC につなぐ）。</summary>
        public static LinkSettings Load()
        {
            try
            {
                return File.Exists(FilePath) ? LinkSettings.FromText(File.ReadAllText(FilePath, Encoding.UTF8)) : new LinkSettings();
            }
            catch (IOException)
            {
                return new LinkSettings();
            }
            catch (UnauthorizedAccessException)
            {
                return new LinkSettings();
            }
        }

        public static void Save(LinkSettings settings)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
            File.WriteAllText(FilePath, settings.ToText(), new UTF8Encoding(false));
        }
    }

    /// <summary>
    /// 受信機アプリとの通信。1回の頼みごとごとにつなぎ、短い時間で打ち切る。
    /// PowerPoint の操作を止めないため、返事が遅いときは待たずに失敗として返す。
    /// </summary>
    internal static class LinkPipe
    {
        private const string PipeName = "keypoll-link";
        private const int TimeoutMs = 1500;
        private const int LanConnectMs = 1000;

        private static readonly object SettingsGate = new object();
        private static LinkSettings _settings = new LinkSettings();

        /// <summary>つなぐ先と役目。入れ替えるときは新しい物を丸ごと入れる（途中の頼みごとは前の設定のまま終わる）。</summary>
        public static LinkSettings Settings
        {
            get { lock (SettingsGate) return _settings; }
            set { lock (SettingsGate) _settings = value ?? new LinkSettings(); }
        }

        public static LinkReply Send(string json)
        {
            var settings = Settings;
            if (settings.UseServer)
            {
                var problem = settings.Problem();
                if (problem != null) return Fail(problem);
            }
            try
            {
                var task = Task.Run(() => settings.UseServer ? ExchangeLan(settings, json) : Exchange(json));
                if (!task.Wait(TimeoutMs))
                {
                    var late = Fail(settings.UseServer ? "サーバー PC の受信機アプリからの返事がありません。" : "受信機アプリからの返事がありません。");
                    late.NoAnswer = true;
                    return late;
                }
                return Parse(task.Result);
            }
            catch (AggregateException ex)
            {
                // 別の所で待った接続の失敗は、AggregateException が入れ子になって届く（すぐ断られたとき、宛先に届く道が無いとき）。
                // ほどいてから見分けないと、「つながりません」の知らせにならない
                var inner = ex.Flatten().InnerException;
                if (settings.UseServer && (inner is SocketException || inner is IOException || inner is TimeoutException))
                {
                    return Fail("サーバー PC の受信機アプリにつながりません。アドレス、LAN ケーブル、サーバー PC の「設定」を確かめてください。");
                }
                if (inner is TimeoutException || inner is IOException || inner is UnauthorizedAccessException)
                {
                    return Fail("受信機アプリ（keypoll.exe）が起動していません。");
                }
                throw;
            }
        }

        /// <summary>LAN のサーバー PC とのやり取り。相手が送ってくる合図に、合言葉で作った確かめの値を付けて返す。</summary>
        private static string ExchangeLan(LinkSettings settings, string json)
        {
            LinkSettings.ParseAddress(settings.Address, out var host, out var port);
            using (var client = new TcpClient())
            {
                var connect = client.ConnectAsync(host, port);
                if (!connect.Wait(LanConnectMs)) throw new TimeoutException();
                client.NoDelay = true;
                client.ReceiveTimeout = TimeoutMs;
                client.SendTimeout = TimeoutMs;
                var stream = client.GetStream();
                var nonce = ReadLine(stream, 256);
                var bytes = Encoding.UTF8.GetBytes(json + "\n" + LinkSettings.Mac(settings.Key, nonce, json) + "\n");
                stream.Write(bytes, 0, bytes.Length);
                stream.Flush();
                return ReadLine(stream, 256 * 1024);
            }
        }

        private static string ReadLine(Stream stream, int limit)
        {
            var buffer = new List<byte>(512);
            while (true)
            {
                var b = stream.ReadByte();
                if (b < 0)
                {
                    if (buffer.Count == 0) throw new IOException("相手が接続を閉じました。");
                    break;
                }
                if (b == '\n') break;
                buffer.Add((byte)b);
                if (buffer.Count > limit) throw new IOException("返事が大きすぎます。");
            }
            return Encoding.UTF8.GetString(buffer.ToArray()).TrimEnd('\r');
        }

        private static string Exchange(string json)
        {
            using (var pipe = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut, PipeOptions.None)) // 接続できる相手は受信機アプリ側で「同じ利用者だけ」に絞っている
            {
                pipe.Connect(400);
                var bytes = Encoding.UTF8.GetBytes(json + "\n");
                pipe.Write(bytes, 0, bytes.Length);
                pipe.Flush();
                var buffer = new List<byte>(512);
                while (true)
                {
                    var b = pipe.ReadByte();
                    if (b < 0 || b == '\n') break;
                    buffer.Add((byte)b);
                    if (buffer.Count > 256 * 1024) throw new IOException("返事が大きすぎます。");
                }
                return Encoding.UTF8.GetString(buffer.ToArray());
            }
        }

        internal static LinkReply Fail(string error) => new LinkReply { Ok = false, Error = error };

        private static LinkReply Parse(string json)
        {
            Dictionary<string, object> root;
            try
            {
                root = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
            }
            catch (ArgumentException)
            {
                return Fail("受信機アプリからの返事が読めませんでした。");
            }
            catch (InvalidOperationException)
            {
                return Fail("受信機アプリからの返事が読めませんでした。");
            }
            if (root == null) return Fail("受信機アプリからの返事が空でした。");
            var reply = new LinkReply
            {
                Answered = true,
                Ok = root.TryGetValue("ok", out var ok) && ok is bool okValue && okValue,
                Error = root.TryGetValue("error", out var error) ? Convert.ToString(error) : "",
                DeviceConnected = root.TryGetValue("deviceConnected", out var dc) && dc is bool dcValue && dcValue,
                KeypadCount = root.TryGetValue("keypadCount", out var kc) ? Convert.ToInt32(kc) : 0,
            };
            if (root.TryGetValue("tally", out var t) && t is Dictionary<string, object> tally)
            {
                reply.HasTally = true;
                reply.QuestionId = tally.TryGetValue("questionId", out var qid) ? Convert.ToString(qid) : "";
                reply.IsOpen = tally.TryGetValue("isOpen", out var io) && io is bool ioValue && ioValue;
                reply.Responded = tally.TryGetValue("responded", out var r) ? Convert.ToInt32(r) : 0;
                reply.Eligible = tally.TryGetValue("eligible", out var e) ? Convert.ToInt32(e) : 0;
                if (tally.TryGetValue("choiceCounts", out var cc) && cc is System.Collections.IEnumerable list)
                {
                    var counts = new List<int>();
                    foreach (var item in list) counts.Add(Convert.ToInt32(item));
                    reply.ChoiceCounts = counts.ToArray();
                }
                if (tally.TryGetValue("correctCount", out var c) && c != null) reply.CorrectCount = Convert.ToInt32(c);
                if (tally.TryGetValue("average", out var a) && a != null) reply.Average = Convert.ToDouble(a);
                if (tally.TryGetValue("min", out var mn) && mn != null) reply.Min = Convert.ToDouble(mn);
                if (tally.TryGetValue("max", out var mx) && mx != null) reply.Max = Convert.ToDouble(mx);
                if (tally.TryGetValue("secondsLeft", out var sl) && sl != null) reply.SecondsLeft = Convert.ToInt32(sl);
            }
            if (root.TryGetValue("check", out var ck) && ck is Dictionary<string, object> check)
            {
                reply.HasCheck = true;
                reply.Checking = check.TryGetValue("checking", out var cg) && cg is bool cgValue && cgValue;
                reply.CheckDone = check.TryGetValue("done", out var cd) && cd is bool cdValue && cdValue;
                reply.CheckTotal = check.TryGetValue("total", out var ct) ? Convert.ToInt32(ct) : 0;
                reply.CheckResponded = check.TryGetValue("responded", out var cr) ? Convert.ToInt32(cr) : 0;
                reply.CheckStop = check.TryGetValue("stopCount", out var cs) ? Convert.ToInt32(cs) : 0;
                reply.CheckWarn = check.TryGetValue("warnCount", out var cw) ? Convert.ToInt32(cw) : 0;
            }
            return reply;
        }
    }
}

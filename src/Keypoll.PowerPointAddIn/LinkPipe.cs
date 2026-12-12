using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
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
    }

    /// <summary>
    /// 受信機アプリとの通信。1回の頼みごとごとにつなぎ、短い時間で打ち切る。
    /// PowerPoint の操作を止めないため、返事が遅いときは待たずに失敗として返す。
    /// </summary>
    internal static class LinkPipe
    {
        private const string PipeName = "keypoll-link";
        private const int TimeoutMs = 1500;

        public static LinkReply Send(string json)
        {
            try
            {
                var task = Task.Run(() => Exchange(json));
                if (!task.Wait(TimeoutMs)) return Fail("受信機アプリからの返事がありません。");
                return Parse(task.Result);
            }
            catch (AggregateException ex)
            {
                var inner = ex.InnerException;
                if (inner is TimeoutException || inner is IOException || inner is UnauthorizedAccessException)
                {
                    return Fail("受信機アプリ（keypoll.exe）が起動していません。");
                }
                throw;
            }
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

        private static LinkReply Fail(string error) => new LinkReply { Ok = false, Error = error };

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
            }
            return reply;
        }
    }
}

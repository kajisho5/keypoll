using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Keypoll.Core;

/// <summary>パワポ用アドインから受信機アプリへの頼みごと。</summary>
public sealed record LinkRequest
{
    /// <summary>status / start / close / tally のどれか。</summary>
    public required string Type { get; init; }
    /// <summary>start のときの質問。</summary>
    public Question? Question { get; init; }
    /// <summary>
    /// close と tally で、どの質問のことかを伝える（無ければ「今の質問」）。
    /// 2台の PC から使うとき、遅れて届いた締切が別の質問を閉じてしまわないようにする。
    /// </summary>
    public string? QuestionId { get; init; }
    /// <summary>start で、同じ質問がもう受付中なら、やり直さずにそのまま使う。2台の PC が同じ質問で送りのボタンを押したとき用。</summary>
    public bool? Join { get; init; }
}

/// <summary>受信機アプリからの返事。</summary>
public sealed record LinkResponse
{
    public required bool Ok { get; init; }
    /// <summary>失敗のときの説明（そのまま画面に出せる日本語）。</summary>
    public string? Error { get; init; }
    public bool? DeviceConnected { get; init; }
    public int? KeypadCount { get; init; }
    public PollTally? Tally { get; init; }
    /// <summary>機器チェックのまとめ。受信機アプリが機器チェックを持っていないときは null。</summary>
    public CheckReport? Check { get; init; }

    public static LinkResponse Fail(string error) => new() { Ok = false, Error = error };
}

/// <summary>2つのソフトの間の通信の決まり。1行に JSON を1つ。</summary>
/// <summary>
/// 機器チェックのまとめ。アドインの「状態を確かめる」に出す。
/// Done は「一度はチェックを終えた」。Checking の間の数は、そこまでに届いた分。
/// </summary>
public sealed record CheckReport(bool Checking, bool Done, int Total, int Responded, int StopCount, int WarnCount);

public static class LinkProtocol
{
    public const string DefaultPipeName = "keypoll-link";
    /// <summary>1通の大きさの上限（文字数）。これを超える行は受け付けない。</summary>
    public const int MaxMessageChars = 64 * 1024;

    public static readonly JsonSerializerOptions Json = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase) },
    };

    /// <summary>上限つきで1行読む。相手が閉じたら null。上限を超えたら例外。</summary>
    public static async Task<string?> ReadLineAsync(Stream stream, CancellationToken ct)
    {
        var bytes = new List<byte>(256);
        var one = new byte[1];
        while (true)
        {
            var read = await stream.ReadAsync(one, ct).ConfigureAwait(false);
            if (read == 0) return bytes.Count == 0 ? null : Encoding.UTF8.GetString([.. bytes]);
            if (one[0] == (byte)'\n') return Encoding.UTF8.GetString([.. bytes]).TrimEnd('\r');
            bytes.Add(one[0]);
            if (bytes.Count > MaxMessageChars * 3) throw new InvalidDataException("1通が大きすぎます。");
        }
    }

    public static async Task WriteLineAsync(Stream stream, string json, CancellationToken ct)
    {
        await stream.WriteAsync(Encoding.UTF8.GetBytes(json + "\n"), ct).ConfigureAwait(false);
        await stream.FlushAsync(ct).ConfigureAwait(false);
    }
}

/// <summary>
/// 受信機アプリ側の窓口。同じ PC の同じ利用者からの接続だけを受け、
/// 決めた種類の頼みごと以外は断る。
/// </summary>
public sealed class LinkServer : IAsyncDisposable
{
    private static readonly HashSet<string> KnownTypes = ["status", "start", "close", "tally", "check"];
    private readonly string _pipeName;
    private readonly Func<LinkRequest, LinkResponse> _handler;
    private readonly CancellationTokenSource _stop = new();
    private Task? _loop;

    private readonly Action<string>? _onProblem;
    /// <summary>窓口を作れなかった、受け付けに失敗した、のあとに待つ時間。</summary>
    private static readonly TimeSpan RetryDelay = TimeSpan.FromSeconds(1);

    /// <param name="onProblem">窓口で起きた問題の知らせ先（記録ファイルなど）。</param>
    public LinkServer(Func<LinkRequest, LinkResponse> handler, string pipeName = LinkProtocol.DefaultPipeName, Action<string>? onProblem = null)
    {
        _onProblem = onProblem;
        _handler = handler ?? throw new ArgumentNullException(nameof(handler));
        _pipeName = pipeName;
    }

    public void Start() => _loop ??= Task.Run(() => AcceptLoopAsync(_stop.Token));

    private async Task AcceptLoopAsync(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            NamedPipeServerStream? pipe = null;
            try
            {
                // 窓口を作る所でも失敗することがある（同じ名前の窓口を、別の権限のソフトが持っている、など）
                pipe = new NamedPipeServerStream(_pipeName, PipeDirection.InOut, NamedPipeServerStream.MaxAllowedServerInstances,
                    PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                await pipe.WaitForConnectionAsync(ct).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                if (pipe is not null) await pipe.DisposeAsync().ConfigureAwait(false);
                return;
            }
            catch (Exception ex)
            {
                // 相手がつないですぐ切った、窓口を作れなかった、など。この1回だけあきらめて、窓口は開け続ける
                // （ここで抜けると、二度とつながらなくなる）。作れないときに休みなく繰り返さないよう、少し待つ
                var step = pipe is null ? "窓口を作れなかった" : "接続の受け付けに失敗";
                _onProblem?.Invoke($"{step}（少し待って、続けて待つ） {ex.GetType().Name} 0x{ex.HResult:X8} {ex.Message}");
                if (pipe is not null) await pipe.DisposeAsync().ConfigureAwait(false);
                try
                {
                    await Task.Delay(RetryDelay, ct).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    return; // 止められた
                }
                continue;
            }
            var connected = pipe;
            _ = Task.Run(() => ServeAsync(connected, ct), ct);
        }
    }

    private async Task ServeAsync(NamedPipeServerStream pipe, CancellationToken ct)
    {
        await using (pipe.ConfigureAwait(false))
        {
            try
            {
                while (!ct.IsCancellationRequested)
                {
                    var line = await LinkProtocol.ReadLineAsync(pipe, ct).ConfigureAwait(false);
                    if (line is null) return;
                    LinkResponse response;
                    try
                    {
                        response = Handle(line);
                    }
                    catch (Exception ex) when (ex is not OperationCanceledException || !ct.IsCancellationRequested)
                    {
                        // 黙って切らない。記録に残し、頼んだ側にも失敗を返す
                        _onProblem?.Invoke($"頼みごとの処理に失敗 {ex}");
                        response = LinkResponse.Fail($"受信機アプリの中で問題が起きました。（{ex.Message}）");
                    }
                    await LinkProtocol.WriteLineAsync(pipe, JsonSerializer.Serialize(response, LinkProtocol.Json), ct).ConfigureAwait(false);
                }
            }
            catch (Exception ex) when (ex is IOException or InvalidDataException or OperationCanceledException)
            {
                // 相手が切った、大きすぎる通信が来た、止められた：この接続だけ閉じる
            }
        }
    }

    /// <summary>1通を検査して処理する。テストから直接呼べるよう公開している。</summary>
    public LinkResponse Handle(string line)
    {
        if (line.Length > LinkProtocol.MaxMessageChars) return LinkResponse.Fail("1通が大きすぎます。");
        LinkRequest? request;
        try
        {
            request = JsonSerializer.Deserialize<LinkRequest>(line, LinkProtocol.Json);
        }
        catch (JsonException)
        {
            return LinkResponse.Fail("通信の形が正しくありません。");
        }
        if (request is null || !KnownTypes.Contains(request.Type)) return LinkResponse.Fail("知らない種類の頼みごとです。");
        if (request.Type == "start")
        {
            if (request.Question is null) return LinkResponse.Fail("質問がありません。");
            if (request.Question.Validate() is { } problem) return LinkResponse.Fail(problem);
        }
        return _handler(request);
    }

    public async ValueTask DisposeAsync()
    {
        await _stop.CancelAsync().ConfigureAwait(false);
        if (_loop is not null) await _loop.ConfigureAwait(false);
        _stop.Dispose();
    }
}

/// <summary>アドイン側の窓口。</summary>
public sealed class LinkClient : IAsyncDisposable
{
    private readonly NamedPipeClientStream _pipe;

    private LinkClient(NamedPipeClientStream pipe) => _pipe = pipe;

    /// <summary>受信機アプリにつなぐ。起動していなければ <see cref="TimeoutException"/>。</summary>
    public static async Task<LinkClient> ConnectAsync(string pipeName = LinkProtocol.DefaultPipeName, int timeoutMs = 2000, CancellationToken ct = default)
    {
        var pipe = new NamedPipeClientStream(".", pipeName, PipeDirection.InOut, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
        try
        {
            await pipe.ConnectAsync(timeoutMs, ct).ConfigureAwait(false);
        }
        catch
        {
            await pipe.DisposeAsync().ConfigureAwait(false);
            throw;
        }
        return new LinkClient(pipe);
    }

    public async Task<LinkResponse> SendAsync(LinkRequest request, CancellationToken ct = default)
    {
        await LinkProtocol.WriteLineAsync(_pipe, JsonSerializer.Serialize(request, LinkProtocol.Json), ct).ConfigureAwait(false);
        var line = await LinkProtocol.ReadLineAsync(_pipe, ct).ConfigureAwait(false)
            ?? throw new IOException("受信機アプリとの接続が切れました。");
        return JsonSerializer.Deserialize<LinkResponse>(line, LinkProtocol.Json)
            ?? throw new InvalidDataException("受信機アプリからの返事が読めませんでした。");
    }

    public ValueTask DisposeAsync() => _pipe.DisposeAsync();
}

/// <summary>
/// 投票の進行役。アドインからの頼みごとを受けて受付を開け閉めし、
/// キーパッドの入力を今の受付に渡す。やり直しは新しい回として残す。
/// </summary>
public sealed class PollHost
{
    private readonly object _gate = new();
    private readonly object _handleGate = new();
    private readonly Func<int> _keypadCount;
    private readonly Func<int> _firstKeypad;
    private readonly Func<bool> _deviceConnected;
    private readonly Func<DateTimeOffset> _now;
    private readonly List<PollRound> _history = [];
    private PollRound? _current;

    private readonly Func<CheckReport?>? _checkReport;
    /// <summary>機器チェックを始める。始められなかったら理由を返す。</summary>
    private readonly Func<string?>? _startCheck;
    private readonly Action<Question>? _startVoting;
    private readonly Action? _stopVoting;

    /// <param name="startVoting">機器に投票の受け取りを始めさせる。できないときは <see cref="DeviceException"/> を投げる。</param>
    /// <param name="stopVoting">機器に投票の受け取りを止めさせる。</param>
    public PollHost(Func<int> keypadCount, Func<bool> deviceConnected, Func<DateTimeOffset>? now = null,
        Action<Question>? startVoting = null, Action? stopVoting = null, Func<int>? firstKeypad = null,
        Func<CheckReport?>? checkReport = null, Func<string?>? startCheck = null)
    {
        _checkReport = checkReport;
        _startCheck = startCheck;
        _keypadCount = keypadCount;
        _firstKeypad = firstKeypad ?? (() => 1);
        _deviceConnected = deviceConnected;
        _now = now ?? (() => DateTimeOffset.Now);
        _startVoting = startVoting;
        _stopVoting = stopVoting;
    }

    /// <summary>キーパッドの入力が1つ届いた（受付中のときだけ。受け付けなかった物も含む）。記録を残すために使う。</summary>
    public event Action<PollRound, KeyPress, AcceptResult>? Submitted;
    /// <summary>受付が始まった、または締め切られた。</summary>
    public event Action<PollRound>? RoundChanged;
    /// <summary>
    /// 頼みごとは果たしたが、途中で問題があった（例：締め切ったが、機器の受け取りを止められなかった）。
    /// 引数は、記録ファイルや画面にそのまま出せる日本語。鍵を放してから、頼みごとを処理したスレッドで知らせる。
    /// </summary>
    public event Action<string>? Problem;

    /// <summary>これまでの受付のすべて（古い順）。</summary>
    /// <summary>今、投票を受け付けている。</summary>
    public bool IsAccepting
    {
        get { lock (_gate) { return _current is { IsOpen: true }; } }
    }

    public IReadOnlyList<PollRound> History()
    {
        lock (_gate) { return [.. _history]; }
    }

    public AcceptResult Submit(KeyPress press)
    {
        PollRound? round;
        lock (_gate)
        {
            round = _current;
            // 制限時間を過ぎた入力は受け付けない（締め切る処理そのものは、次の頼みごとのときに行う）
            if (round is not null && IsDue(round)) return AcceptResult.RejectedClosed;
        }
        if (round is null) return AcceptResult.RejectedClosed;
        var result = round.Accept(press);
        if (result != AcceptResult.RejectedClosed) Submitted?.Invoke(round, press, result);
        return result;
    }

    /// <summary>
    /// 頼みごとは1つずつ順に処理する。機器への指図（受付開始、停止）は、集計の鍵（_gate）を持たずに行う。
    /// 機器は画面のスレッドで動き、キーパッドの入力も同じスレッドから <see cref="Submit"/> に来るので、
    /// 鍵を持ったまま機器を待つと、互いに待ち合って固まる。
    /// </summary>
    public LinkResponse Handle(LinkRequest request)
    {
        var changed = new List<PollRound>();
        var problems = new List<string>();
        try
        {
            lock (_handleGate)
            {
                ExpireIfDue(changed, problems);
                var response = HandleCore(request, changed, problems);
                return response.Tally is { IsOpen: true } tally ? response with { Tally = tally with { SecondsLeft = SecondsLeft(tally) } } : response;
            }
        }
        finally
        {
            // 知らせは、鍵を放してから出す（受け取った側が集計を読みに来ても固まらないように）
            foreach (var problem in problems) Problem?.Invoke(problem);
            foreach (var round in changed) RoundChanged?.Invoke(round);
        }
    }

    /// <summary>
    /// 機器に投票の受け取りを止めさせてから、受付を閉じる。機器が止まらなくても、受付は必ず閉じる
    /// （開いたまま残ると、次の機器チェックも始められなくなる）。止められなかったことは <see cref="Problem"/> で知らせる。
    /// </summary>
    private void StopAndClose(PollRound round, DateTimeOffset closedAt, List<PollRound> changed, List<string> problems)
    {
        try
        {
            _stopVoting?.Invoke();
        }
        catch (DeviceException ex)
        {
            problems.Add($"質問「{round.Question.Id}」の受付は締め切りましたが、機器の受け取りを止められませんでした。（{ex.Message}）");
        }
        finally
        {
            round.Close(closedAt);
            changed.Add(round);
        }
    }

    private bool IsDue(PollRound round) =>
        round is { IsOpen: true, Question.TimeLimitSeconds: { } limit, OpenedAt: { } opened } && _now() >= opened.AddSeconds(limit);

    /// <summary>制限時間を過ぎた受付を締め切る。アドインが締切を送ってこなくても、時間どおりの時刻で閉じる。</summary>
    private void ExpireIfDue(List<PollRound> changed, List<string> problems)
    {
        PollRound? due;
        lock (_gate) { due = _current is { } current && IsDue(current) ? current : null; }
        if (due is null) return;
        StopAndClose(due, due.OpenedAt!.Value.AddSeconds(due.Question.TimeLimitSeconds!.Value), changed, problems);
    }

    private int? SecondsLeft(PollTally tally)
    {
        lock (_gate)
        {
            var round = _history.LastOrDefault(r => r.Question.Id == tally.QuestionId && r.Round == tally.Round);
            if (round is not { IsOpen: true, Question.TimeLimitSeconds: { } limit, OpenedAt: { } opened }) return null;
            return Math.Max(0, (int)Math.Ceiling((opened.AddSeconds(limit) - _now()).TotalSeconds));
        }
    }

    private PollRound? Current()
    {
        lock (_gate) { return _current; }
    }

    private PollRound? Latest(string questionId)
    {
        lock (_gate) { return _history.LastOrDefault(r => r.Question.Id == questionId); }
    }

    private LinkResponse HandleCore(LinkRequest request, List<PollRound> changed, List<string> problems)
    {
        var current = Current();
        switch (request.Type)
        {
            case "status":
                return new LinkResponse { Ok = true, DeviceConnected = _deviceConnected(), KeypadCount = _keypadCount(), Tally = current?.Tally(), Check = _checkReport?.Invoke() };
            case "check":
                // 受信機は、機器チェックと投票を同時には動かせない見込み。受付中は始めない
                if (current is { IsOpen: true }) return LinkResponse.Fail("投票の受付中は、機器チェックを始められません。締め切ってから、もう一度押してください。");
                if (_startCheck is null) return LinkResponse.Fail("この受信機アプリは、離れた所からの機器チェックに対応していません。");
                if (_startCheck() is { } checkProblem) return LinkResponse.Fail(checkProblem);
                return new LinkResponse { Ok = true, DeviceConnected = _deviceConnected(), KeypadCount = _keypadCount(), Check = _checkReport?.Invoke() };
            case "start":
                if (!_deviceConnected()) return LinkResponse.Fail("受信機がつながっていません。受信機アプリで接続を確かめてください。");
                var question = request.Question!;
                if (request.Join == true)
                {
                    if (current is { IsOpen: true } && current.Question.Id == question.Id)
                        return new LinkResponse { Ok = true, Tally = current.Tally() };
                    // 同じ質問のいちばん新しい回が、もう締め切ってある（時間切れを含む）。合流ではやり直さず、その集計を返す。
                    // ここで新しい回を始めると、空の回が前の結果を隠してしまう。やり直すのは、join なしの start だけ
                    if (Latest(question.Id) is { IsOpen: false, ClosedAt: not null } finished)
                        return new LinkResponse { Ok = true, Tally = finished.Tally() };
                }
                try
                {
                    _startVoting?.Invoke(question);
                }
                catch (DeviceException ex)
                {
                    return LinkResponse.Fail(ex.Message);
                }
                PollRound next;
                lock (_gate)
                {
                    if (current is { IsOpen: true })
                    {
                        current.Close(_now());
                        changed.Add(current);
                    }
                    next = new PollRound(question, _history.Count(r => r.Question.Id == question.Id) + 1, _keypadCount(), _firstKeypad());
                    next.Open(_now());
                    _history.Add(next);
                    _current = next;
                    changed.Add(next);
                }
                return new LinkResponse { Ok = true, Tally = next.Tally() };
            case "close":
                if (current is null) return LinkResponse.Fail("受付中の質問がありません。");
                if (request.QuestionId is { } closing && current.Question.Id != closing)
                {
                    // 今は別の質問を受け付けている。頼まれた質問はもう閉じているので、その集計だけ返す
                    return Latest(closing) is { } earlier
                        ? new LinkResponse { Ok = true, Tally = earlier.Tally() }
                        : LinkResponse.Fail("この質問は、まだ受け付けていません。");
                }
                if (!current.IsOpen) return new LinkResponse { Ok = true, Tally = current.Tally() };
                StopAndClose(current, _now(), changed, problems);
                return new LinkResponse { Ok = true, Tally = current.Tally() };
            case "tally":
                if (request.QuestionId is { } wanted)
                {
                    return Latest(wanted) is { } found
                        ? new LinkResponse { Ok = true, Tally = found.Tally() }
                        : LinkResponse.Fail("この質問は、まだ受け付けていません。");
                }
                return current is null ? LinkResponse.Fail("まだ質問を始めていません。") : new LinkResponse { Ok = true, Tally = current.Tally() };
            default:
                return LinkResponse.Fail("知らない種類の頼みごとです。");
        }
    }
}

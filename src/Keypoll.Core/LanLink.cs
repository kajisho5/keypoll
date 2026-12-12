using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Keypoll.Core;

/// <summary>
/// LAN のほかの PC（メイン、バックアップ）のアドインから使うための決まり。
/// つながると、こちらが1回きりの文字（合図）を1行送る。相手は「頼みごとの JSON」と「確かめの値」を1行ずつ送る。
/// 確かめの値は、合言葉を鍵にして「合図＋改行＋JSON」から作った HMAC-SHA256。合言葉そのものは LAN に流れない。
/// 中身は暗号にしていないので、集計の数字は同じ LAN の人から見える。
/// アドイン側の同じ決まりは LinkSettings.cs にある（食い違いはテストで見つける）。
/// </summary>
public static class LanLink
{
    public const int DefaultPort = 47611;
    public const int MinKeyLength = 6;
    public const int MaxKeyLength = 64;

    public static string? ValidatePort(int port) =>
        port is < 1024 or > 65535 ? "ポート番号は 1024 から 65535 の間で入れてください。" : null;

    public static string? ValidateKey(string? key)
    {
        if (string.IsNullOrEmpty(key) || key.Length < MinKeyLength) return $"合言葉は {MinKeyLength} 文字以上で入れてください。";
        if (key.Length > MaxKeyLength) return $"合言葉は {MaxKeyLength} 文字までにしてください。";
        if (key.Any(c => c < 0x21 || c > 0x7E)) return "合言葉は半角の英数字と記号で入れてください（空白は使えません）。";
        return null;
    }

    /// <summary>覚えやすさより、当てられにくさを優先した合言葉を作る（まぎらわしい文字は使わない）。</summary>
    public static string NewKey()
    {
        const string letters = "abcdefghjkmnpqrstuvwxyz23456789";
        return string.Create(10, 0, (span, _) =>
        {
            for (var i = 0; i < span.Length; i++) span[i] = letters[RandomNumberGenerator.GetInt32(letters.Length)];
        });
    }

    public static string NewNonce() => Convert.ToHexStringLower(RandomNumberGenerator.GetBytes(16));

    public static string Mac(string key, string nonce, string line)
    {
        using var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(key));
        return Convert.ToHexStringLower(hmac.ComputeHash(Encoding.UTF8.GetBytes(nonce + "\n" + line)));
    }

    public static bool MacMatches(string key, string nonce, string line, string mac) =>
        CryptographicOperations.FixedTimeEquals(Encoding.UTF8.GetBytes(Mac(key, nonce, line)), Encoding.UTF8.GetBytes(mac.Trim().ToLowerInvariant()));
}

/// <summary>LAN からの頼みごとを受ける窓口。合言葉が合った相手の、決めた種類の頼みごとだけを通す。</summary>
public sealed class LanLinkServer : IAsyncDisposable
{
    private const int MaxConnections = 32;
    private static readonly TimeSpan ExchangeLimit = TimeSpan.FromSeconds(5);
    private readonly LinkServer _inner;
    private readonly string _key;
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _stop = new();
    private readonly SemaphoreSlim _slots = new(MaxConnections, MaxConnections);
    private Task? _loop;

    /// <param name="port">0 なら空いている番号を使う（テスト用）。</param>
    public LanLinkServer(Func<LinkRequest, LinkResponse> handler, int port, string key, IPAddress? address = null)
    {
        if (LanLink.ValidateKey(key) is { } problem) throw new ArgumentException(problem, nameof(key));
        _inner = new LinkServer(handler);
        _key = key;
        _listener = new TcpListener(address ?? IPAddress.Any, port);
    }

    /// <summary>待ち受けている番号。</summary>
    public int Port => ((IPEndPoint)_listener.LocalEndpoint).Port;

    /// <summary>待ち受けを始める。番号がほかのソフトに使われているときは <see cref="SocketException"/>。</summary>
    public void Start()
    {
        if (_loop is not null) return;
        _listener.Start();
        _loop = Task.Run(() => AcceptLoopAsync(_stop.Token));
    }

    private async Task AcceptLoopAsync(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            TcpClient client;
            try
            {
                client = await _listener.AcceptTcpClientAsync(ct).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (SocketException)
            {
                continue; // つなぎかけて切れた相手。次を待つ
            }
            if (!_slots.Wait(0))
            {
                client.Dispose(); // 同時につなぎすぎ。断る
                continue;
            }
            _ = Task.Run(() => ServeAsync(client, ct), ct);
        }
    }

    private async Task ServeAsync(TcpClient client, CancellationToken ct)
    {
        try
        {
            using (client)
            using (var limit = CancellationTokenSource.CreateLinkedTokenSource(ct))
            {
                limit.CancelAfter(ExchangeLimit);
                client.NoDelay = true;
                var stream = client.GetStream();
                var nonce = LanLink.NewNonce();
                await LinkProtocol.WriteLineAsync(stream, nonce, limit.Token).ConfigureAwait(false);
                var line = await LinkProtocol.ReadLineAsync(stream, limit.Token).ConfigureAwait(false);
                var mac = line is null ? null : await LinkProtocol.ReadLineAsync(stream, limit.Token).ConfigureAwait(false);
                if (line is null || mac is null) return;
                var response = LanLink.MacMatches(_key, nonce, line, mac)
                    ? _inner.Handle(line)
                    : LinkResponse.Fail("合言葉が合いません。サーバー PC の受信機アプリの「設定」にある合言葉を入れてください。");
                await LinkProtocol.WriteLineAsync(stream, JsonSerializer.Serialize(response, LinkProtocol.Json), limit.Token).ConfigureAwait(false);
            }
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or OperationCanceledException or SocketException)
        {
            // 相手が切った、大きすぎる通信が来た、時間切れ、止められた：この接続だけ閉じる
        }
        finally
        {
            _slots.Release();
        }
    }

    public async ValueTask DisposeAsync()
    {
        await _stop.CancelAsync().ConfigureAwait(false);
        _listener.Stop();
        if (_loop is not null) await _loop.ConfigureAwait(false);
        _stop.Dispose();
    }
}

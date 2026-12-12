using System.Globalization;
using System.Text;

namespace Keypoll.Core;

/// <summary>名簿の1行。</summary>
public sealed record RosterEntry(int KeyId, string Name, string Group);

/// <summary>名簿（キーパッド番号と名前の対応）。</summary>
public sealed class Roster
{
    private readonly Dictionary<int, RosterEntry> _byId;

    public Roster(IEnumerable<RosterEntry> entries) => _byId = entries.ToDictionary(e => e.KeyId);

    public static Roster Empty { get; } = new([]);
    public int Count => _byId.Count;
    public RosterEntry? Find(int keyId) => _byId.GetValueOrDefault(keyId);

    /// <summary>
    /// CSV を読む。列は「番号,名前,所属」（所属は無くてもよい）。1行目が見出しなら飛ばす。
    /// 問題のある行は読み飛ばさず、行番号つきの理由を返して全体を断る。
    /// </summary>
    public static (Roster? Roster, IReadOnlyList<string> Problems) Parse(string text)
    {
        var problems = new List<string>();
        var entries = new Dictionary<int, RosterEntry>();
        var rows = SplitRows(text.TrimStart('﻿'));
        for (var i = 0; i < rows.Count; i++)
        {
            var row = rows[i];
            var lineNo = i + 1;
            if (row.All(string.IsNullOrWhiteSpace)) continue;
            var first = row[0].Trim();
            if (!int.TryParse(first, NumberStyles.None, CultureInfo.InvariantCulture, out var id))
            {
                if (i == 0) continue; // 見出しの行
                problems.Add($"{lineNo}行目：番号「{first}」が数字ではありません。");
                continue;
            }
            if (id is < 1 or > CheckBoard.MaxKeypadId)
            {
                problems.Add($"{lineNo}行目：番号 {id} は 1 から {CheckBoard.MaxKeypadId} の範囲の外です。");
                continue;
            }
            var name = row.Count > 1 ? row[1].Trim() : "";
            if (name.Length == 0)
            {
                problems.Add($"{lineNo}行目：名前がありません。");
                continue;
            }
            if (!entries.TryAdd(id, new RosterEntry(id, name, row.Count > 2 ? row[2].Trim() : "")))
            {
                problems.Add($"{lineNo}行目：番号 {id} が2回出てきます。");
            }
        }
        if (problems.Count == 0 && entries.Count == 0) problems.Add("名簿に1行もありません。");
        return problems.Count > 0 ? (null, problems) : (new Roster(entries.Values), problems);
    }

    /// <summary>ファイルを読む。UTF-8 として読めなければ Shift_JIS（Excel の CSV）として読む。</summary>
    public static (Roster? Roster, IReadOnlyList<string> Problems) Load(string path)
    {
        var bytes = File.ReadAllBytes(path);
        string text;
        try
        {
            text = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            text = Encoding.GetEncoding(932).GetString(bytes);
        }
        return Parse(text);
    }

    /// <summary>引用符つきの欄と、欄の中の改行・カンマに対応した分割。</summary>
    private static List<List<string>> SplitRows(string text)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        var quoted = false;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (quoted)
            {
                if (c == '"' && i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                else if (c == '"') quoted = false;
                else field.Append(c);
            }
            else if (c == '"' && field.Length == 0) quoted = true;
            else if (c == ',') { row.Add(field.ToString()); field.Clear(); }
            else if (c == '\n')
            {
                row.Add(field.ToString().TrimEnd('\r'));
                field.Clear();
                rows.Add(row);
                row = [];
            }
            else field.Append(c);
        }
        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString().TrimEnd('\r'));
            rows.Add(row);
        }
        return rows;
    }
}

using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace Keypoll.Core;

/// <summary>Excel のシート1枚ぶん。1行目は見出し（太字で、動かない行にする）。マスは、文字・整数・小数・空（null）。</summary>
public sealed record XlsxSheet(string Name, IReadOnlyList<IReadOnlyList<object?>> Rows);

/// <summary>
/// Excel 形式（.xlsx）の書き出し。.xlsx は、決まった名前の XML を zip にまとめた物なので、
/// .NET に入っている部品だけで作る（外の部品は足さない）。文字は「文字」として書くので、「=」で始まっても式にはならない。
/// </summary>
public static class XlsxWriter
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string Types = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>Excel が決めている、シートの名前の長さの上限。</summary>
    public const int MaxSheetName = 31;

    public static byte[] Build(IReadOnlyList<XlsxSheet> sheets)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        if (sheets.Count == 0) throw new ArgumentException("シートが1枚もありません。", nameof(sheets));
        foreach (var sheet in sheets)
        {
            if (sheet.Name.Length is 0 or > MaxSheetName || sheet.Name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
                throw new ArgumentException($"シートの名前に使えません：{sheet.Name}", nameof(sheets));
        }
        if (sheets.Select(s => s.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != sheets.Count)
            throw new ArgumentException("同じ名前のシートがあります。", nameof(sheets));

        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            Part(zip, "[Content_Types].xml", w =>
            {
                w.WriteStartElement("Types", Types);
                Default(w, "rels", "application/vnd.openxmlformats-package.relationships+xml");
                Default(w, "xml", "application/xml");
                Override(w, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
                Override(w, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
                for (var i = 1; i <= sheets.Count; i++)
                    Override(w, $"/xl/worksheets/sheet{i}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
                w.WriteEndElement();
            });
            Part(zip, "_rels/.rels", w =>
            {
                w.WriteStartElement("Relationships", PackageRel);
                Relationship(w, "rId1", Rel + "/officeDocument", "xl/workbook.xml");
                w.WriteEndElement();
            });
            Part(zip, "xl/workbook.xml", w =>
            {
                w.WriteStartElement("workbook", Main);
                w.WriteAttributeString("xmlns", "r", null, Rel);
                w.WriteStartElement("sheets", Main);
                for (var i = 1; i <= sheets.Count; i++)
                {
                    w.WriteStartElement("sheet", Main);
                    w.WriteAttributeString("name", sheets[i - 1].Name);
                    w.WriteAttributeString("sheetId", i.ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("id", Rel, $"rId{i}");
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
            });
            Part(zip, "xl/_rels/workbook.xml.rels", w =>
            {
                w.WriteStartElement("Relationships", PackageRel);
                for (var i = 1; i <= sheets.Count; i++) Relationship(w, $"rId{i}", Rel + "/worksheet", $"worksheets/sheet{i}.xml");
                Relationship(w, $"rId{sheets.Count + 1}", Rel + "/styles", "styles.xml");
                w.WriteEndElement();
            });
            Part(zip, "xl/styles.xml", WriteStyles);
            for (var i = 1; i <= sheets.Count; i++)
            {
                var sheet = sheets[i - 1];
                Part(zip, $"xl/worksheets/sheet{i}.xml", w => WriteSheet(w, sheet));
            }
        }
        return buffer.ToArray();
    }

    /// <summary>ファイルに書く。全部を作り終えてから書くので、途中で失敗しても作りかけのファイルは残らない。</summary>
    public static void Write(string path, IReadOnlyList<XlsxSheet> sheets) => File.WriteAllBytes(path, Build(sheets));

    /// <summary>列の番号（1 から）を、Excel の列の名前（A、B、…、Z、AA、…）にする。</summary>
    public static string ColumnName(int column)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
        var name = "";
        for (var n = column; n > 0; n = (n - 1) / 26) name = (char)('A' + (n - 1) % 26) + name;
        return name;
    }

    private static void WriteSheet(XmlWriter w, XlsxSheet sheet)
    {
        var columns = sheet.Rows.Count == 0 ? 0 : sheet.Rows.Max(r => r.Count);
        w.WriteStartElement("worksheet", Main);
        if (sheet.Rows.Count > 1)
        {
            // 見出しの行を、下に送っても動かないようにする
            w.WriteStartElement("sheetViews", Main);
            w.WriteStartElement("sheetView", Main);
            w.WriteAttributeString("workbookViewId", "0");
            w.WriteStartElement("pane", Main);
            w.WriteAttributeString("ySplit", "1");
            w.WriteAttributeString("topLeftCell", "A2");
            w.WriteAttributeString("activePane", "bottomLeft");
            w.WriteAttributeString("state", "frozen");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }
        if (columns > 0)
        {
            w.WriteStartElement("cols", Main);
            for (var c = 1; c <= columns; c++)
            {
                w.WriteStartElement("col", Main);
                w.WriteAttributeString("min", c.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("max", c.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("width", ColumnWidth(sheet, c - 1).ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("customWidth", "1");
                w.WriteEndElement();
            }
            w.WriteEndElement();
        }
        w.WriteStartElement("sheetData", Main);
        for (var r = 0; r < sheet.Rows.Count; r++)
        {
            w.WriteStartElement("row", Main);
            w.WriteAttributeString("r", (r + 1).ToString(CultureInfo.InvariantCulture));
            var row = sheet.Rows[r];
            for (var c = 0; c < row.Count; c++)
            {
                if (row[c] is null) continue;
                w.WriteStartElement("c", Main);
                w.WriteAttributeString("r", ColumnName(c + 1) + (r + 1).ToString(CultureInfo.InvariantCulture));
                if (r == 0) w.WriteAttributeString("s", "1");
                switch (row[c])
                {
                    case string text:
                        w.WriteAttributeString("t", "inlineStr");
                        w.WriteStartElement("is", Main);
                        w.WriteStartElement("t", Main);
                        w.WriteAttributeString("xml", "space", null, "preserve");
                        w.WriteString(CleanText(text));
                        w.WriteEndElement();
                        w.WriteEndElement();
                        break;
                    case int whole:
                        w.WriteElementString("v", Main, whole.ToString(CultureInfo.InvariantCulture));
                        break;
                    case double number when double.IsFinite(number):
                        w.WriteElementString("v", Main, number.ToString("R", CultureInfo.InvariantCulture));
                        break;
                    default:
                        throw new ArgumentException($"マスに入れられない値です：{row[c]}（{ColumnName(c + 1)}{r + 1}）", nameof(sheet));
                }
                w.WriteEndElement();
            }
            w.WriteEndElement();
        }
        w.WriteEndElement();
        w.WriteEndElement();
    }

    /// <summary>列の幅（半角の文字数）。全角は2文字ぶんに数え、広がりすぎないよう上限を付ける。</summary>
    private static int ColumnWidth(XlsxSheet sheet, int column)
    {
        var widest = 0;
        foreach (var row in sheet.Rows)
        {
            if (column >= row.Count || row[column] is null) continue;
            var text = row[column] switch
            {
                string s => s,
                int i => i.ToString(CultureInfo.InvariantCulture),
                double d => d.ToString("R", CultureInfo.InvariantCulture),
                _ => "",
            };
            widest = Math.Max(widest, text.Sum(ch => ch < 0x2000 ? 1 : 2));
        }
        return Math.Clamp(widest + 2, 6, 60);
    }

    /// <summary>XML に書けない文字（制御文字、片方だけの代わりの文字）を取り除く。Excel は、それがあるとファイルを開けない。</summary>
    private static string CleanText(string text)
    {
        StringBuilder? cleaned = null;
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            var pair = char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]);
            var ok = pair || (XmlConvert.IsXmlChar(ch) && !char.IsSurrogate(ch));
            if (ok)
            {
                cleaned?.Append(ch);
                if (pair)
                {
                    i++;
                    cleaned?.Append(text[i]);
                }
                continue;
            }
            cleaned ??= new StringBuilder(text, 0, i, text.Length);
        }
        return cleaned?.ToString() ?? text;
    }

    private static void WriteStyles(XmlWriter w)
    {
        w.WriteStartElement("styleSheet", Main);
        w.WriteStartElement("fonts", Main);
        w.WriteAttributeString("count", "2");
        Font(w, bold: false);
        Font(w, bold: true);
        w.WriteEndElement();
        // 塗りつぶしは、最初の2つ（なし、灰色の点）が決まりで要る
        w.WriteStartElement("fills", Main);
        w.WriteAttributeString("count", "2");
        Fill(w, "none");
        Fill(w, "gray125");
        w.WriteEndElement();
        w.WriteStartElement("borders", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("border", Main);
        foreach (var side in new[] { "left", "right", "top", "bottom", "diagonal" }) w.WriteElementString(side, Main, "");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteStartElement("cellStyleXfs", Main);
        w.WriteAttributeString("count", "1");
        Xf(w, font: 0, isCell: false);
        w.WriteEndElement();
        w.WriteStartElement("cellXfs", Main);
        w.WriteAttributeString("count", "2");
        Xf(w, font: 0, isCell: true);
        Xf(w, font: 1, isCell: true);
        w.WriteEndElement();
        w.WriteStartElement("cellStyles", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("cellStyle", Main);
        w.WriteAttributeString("name", "Normal");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("builtinId", "0");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
    }

    private static void Font(XmlWriter w, bool bold)
    {
        w.WriteStartElement("font", Main);
        if (bold) w.WriteElementString("b", Main, "");
        w.WriteStartElement("sz", Main);
        w.WriteAttributeString("val", "11");
        w.WriteEndElement();
        w.WriteStartElement("name", Main);
        w.WriteAttributeString("val", "Yu Gothic");
        w.WriteEndElement();
        w.WriteEndElement();
    }

    private static void Fill(XmlWriter w, string pattern)
    {
        w.WriteStartElement("fill", Main);
        w.WriteStartElement("patternFill", Main);
        w.WriteAttributeString("patternType", pattern);
        w.WriteEndElement();
        w.WriteEndElement();
    }

    private static void Xf(XmlWriter w, int font, bool isCell)
    {
        w.WriteStartElement("xf", Main);
        w.WriteAttributeString("numFmtId", "0");
        w.WriteAttributeString("fontId", font.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("fillId", "0");
        w.WriteAttributeString("borderId", "0");
        if (isCell)
        {
            w.WriteAttributeString("xfId", "0");
            if (font != 0) w.WriteAttributeString("applyFont", "1");
        }
        w.WriteEndElement();
    }

    private static void Default(XmlWriter w, string extension, string type)
    {
        w.WriteStartElement("Default", Types);
        w.WriteAttributeString("Extension", extension);
        w.WriteAttributeString("ContentType", type);
        w.WriteEndElement();
    }

    private static void Override(XmlWriter w, string part, string type)
    {
        w.WriteStartElement("Override", Types);
        w.WriteAttributeString("PartName", part);
        w.WriteAttributeString("ContentType", type);
        w.WriteEndElement();
    }

    private static void Relationship(XmlWriter w, string id, string type, string target)
    {
        w.WriteStartElement("Relationship", PackageRel);
        w.WriteAttributeString("Id", id);
        w.WriteAttributeString("Type", type);
        w.WriteAttributeString("Target", target);
        w.WriteEndElement();
    }

    private static void Part(ZipArchive zip, string name, Action<XmlWriter> write)
    {
        using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        writer.WriteStartDocument(standalone: true);
        write(writer);
        writer.WriteEndDocument();
    }
}

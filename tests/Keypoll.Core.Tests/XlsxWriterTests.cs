using System.IO.Compression;
using System.Xml.Linq;
using Keypoll.Core;

namespace Keypoll.Core.Tests;

public class XlsxWriterTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static Dictionary<string, XDocument> Open(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read);
        var parts = new Dictionary<string, XDocument>();
        foreach (var entry in zip.Entries)
        {
            using var stream = entry.Open();
            parts[entry.FullName] = XDocument.Load(stream);
        }
        return parts;
    }

    /// <summary>シートのマスを「A1 → 値」で読む。文字は文字のまま、数字は数字の文字で返す。</summary>
    private static Dictionary<string, (string Type, string Value)> Cells(XDocument sheet) =>
        sheet.Descendants(Main + "c").ToDictionary(
            c => (string)c.Attribute("r")!,
            c => ((string?)c.Attribute("t") ?? "n", (string?)c.Element(Main + "v") ?? (string?)c.Element(Main + "is")?.Element(Main + "t") ?? ""));

    [Fact]
    public void Excelが開くのに要る部品が全部そろっている()
    {
        var parts = Open(XlsxWriter.Build([new XlsxSheet("集計", [["見出し"], ["中身"]]), new XlsxSheet("回答", [["番号"], [1001]])]));
        Assert.Equal(
            ["[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"],
            parts.Keys.Order(StringComparer.Ordinal));

        // シートの名前と、中身のファイルが、つなぎの番号で結ばれている
        var sheets = parts["xl/workbook.xml"].Descendants(Main + "sheet").Select(s => ((string)s.Attribute("name")!, (string)s.Attribute(Rel + "id")!)).ToList();
        Assert.Equal([("集計", "rId1"), ("回答", "rId2")], sheets);
        XNamespace package = "http://schemas.openxmlformats.org/package/2006/relationships";
        var targets = parts["xl/_rels/workbook.xml.rels"].Descendants(package + "Relationship").ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!);
        Assert.Equal("worksheets/sheet1.xml", targets["rId1"]);
        Assert.Equal("worksheets/sheet2.xml", targets["rId2"]);
        Assert.Equal("styles.xml", targets["rId3"]);

        // 中身の種類の一覧に、全部の部品が載っている
        XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types";
        var listed = parts["[Content_Types].xml"].Descendants(types + "Override").Select(o => ((string)o.Attribute("PartName")!).TrimStart('/')).ToList();
        Assert.Equal(["xl/styles.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"], listed.Order(StringComparer.Ordinal));
    }

    [Fact]
    public void 文字は文字_数字は数字で入り_空のマスは書かない()
    {
        var parts = Open(XlsxWriter.Build([new XlsxSheet("表", [["名前", "台数", "平均", "空"], ["架空ホール", 300, 42.5, null]])]));
        var cells = Cells(parts["xl/worksheets/sheet1.xml"]);
        Assert.Equal(("inlineStr", "名前"), cells["A1"]);
        Assert.Equal(("inlineStr", "架空ホール"), cells["A2"]);
        Assert.Equal(("n", "300"), cells["B2"]);
        Assert.Equal(("n", "42.5"), cells["C2"]);
        Assert.False(cells.ContainsKey("D2"));
        // 見出しの行だけ太字の書式
        var styled = parts["xl/worksheets/sheet1.xml"].Descendants(Main + "c").Where(c => c.Attribute("s") != null).Select(c => (string)c.Attribute("r")!);
        Assert.Equal(["A1", "B1", "C1", "D1"], styled);
        Assert.NotNull(parts["xl/worksheets/sheet1.xml"].Descendants(Main + "pane").SingleOrDefault(p => (string?)p.Attribute("state") == "frozen"));
    }

    [Fact]
    public void 式に見える文字や記号も_文字のまま入る()
    {
        var text = "=1+1, \"年齢\" <b>&amp; 'x'\n2行目";
        var parts = Open(XlsxWriter.Build([new XlsxSheet("表", [["質問"], [text], [" 前後の空白 "]])]));
        var cells = Cells(parts["xl/worksheets/sheet1.xml"]);
        Assert.Equal(("inlineStr", text), cells["A2"]);
        Assert.Equal(("inlineStr", " 前後の空白 "), cells["A3"]);
    }

    [Fact]
    public void XMLに書けない文字は取り除く()
    {
        var parts = Open(XlsxWriter.Build([new XlsxSheet("表", [["a\u0001b\u000Bc\uD83D", "絵文字\U0001F600も入る"]])]));
        var cells = Cells(parts["xl/worksheets/sheet1.xml"]);
        Assert.Equal("abc", cells["A1"].Value);
        Assert.Equal("絵文字\U0001F600も入る", cells["B1"].Value);
    }

    [Theory]
    [InlineData(1, "A")]
    [InlineData(26, "Z")]
    [InlineData(27, "AA")]
    [InlineData(52, "AZ")]
    [InlineData(703, "AAA")]
    public void 列の名前(int column, string name) => Assert.Equal(name, XlsxWriter.ColumnName(column));

    [Fact]
    public void 使えないシートの名前や値は_書く前に断る()
    {
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([]));
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([new XlsxSheet("a/b", [])]));
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([new XlsxSheet(new string('あ', 32), [])]));
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([new XlsxSheet("表", []), new XlsxSheet("表", [])]));
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([new XlsxSheet("表", [[double.NaN]])]));
        Assert.Throws<ArgumentException>(() => XlsxWriter.Build([new XlsxSheet("表", [[DateTime.Now]])]));
    }
}

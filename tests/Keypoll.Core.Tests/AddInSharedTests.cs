using System.Reflection;
using System.Xml.Linq;
using Keypoll.Core;
using Keypoll.PowerPointAddIn;

namespace Keypoll.Core.Tests;

/// <summary>
/// アドインは受信機アプリの型を参照できないので、同じ決まりを2か所に書いている。
/// ここで、アドインが作る通信を受信機アプリ側の窓口に通して、食い違いが無いことを確かめる。
/// </summary>
public class AddInLinkTests
{
    private static (LinkServer Server, PollHost Host) NewHost(int keypads = 10)
    {
        var host = new PollHost(() => keypads, () => true);
        return (new LinkServer(host.Handle), host);
    }

    [Theory]
    [InlineData((int)SpecKind.SingleChoice, 4, QuestionKind.SingleChoice, 4, 1)]
    [InlineData((int)SpecKind.MultiChoice, 6, QuestionKind.MultiChoice, 6, 6)]
    [InlineData((int)SpecKind.Number, 4, QuestionKind.Number, 0, 1)]
    [InlineData((int)SpecKind.Attendance, 4, QuestionKind.Attendance, 0, 1)]
    public void アドインの受付開始を受信機アプリが同じ内容で受け取る(int kind, int choices, QuestionKind expectedKind, int expectedChoices, int expectedMax)
    {
        var (server, host) = NewHost();
        var spec = QuestionSpec.Create("q-1", (SpecKind)kind, choices);

        var response = server.Handle(spec.ToStartJson());

        Assert.True(response.Ok, response.Error);
        var question = Assert.Single(host.History()).Question;
        Assert.Equal("q-1", question.Id);
        Assert.Equal(expectedKind, question.Kind);
        Assert.Equal(expectedChoices, question.ChoiceCount);
        Assert.Equal(expectedMax, question.MaxSelections);
    }

    [Fact]
    public void 状態と締切と集計の頼みごとが通る()
    {
        var (server, host) = NewHost();
        Assert.True(server.Handle(QuestionSpec.StatusJson).Ok);
        Assert.True(server.Handle(QuestionSpec.Create("q-1", SpecKind.SingleChoice, 3).ToStartJson()).Ok);
        host.Submit(new KeyPress(1, "2", DateTimeOffset.Now));

        var tally = server.Handle(QuestionSpec.TallyJson);
        Assert.True(tally.Ok);
        Assert.Equal([0, 1, 0], tally.Tally!.ChoiceCounts);

        var closed = server.Handle(QuestionSpec.CloseJson);
        Assert.True(closed.Ok);
        Assert.False(closed.Tally!.IsOpen);
    }

    [Fact]
    public void 識別子に変わった文字があっても通信が壊れない()
    {
        var (server, host) = NewHost();
        var id = "a\"b\\c\n日本語\u2028}";

        var response = server.Handle(QuestionSpec.Create(id, SpecKind.Attendance, 0).ToStartJson());

        Assert.True(response.Ok, response.Error);
        Assert.Equal(id, Assert.Single(host.History()).Question.Id);
    }
}

public class QuestionSpecTests
{
    [Fact]
    public void 作った設定はタグに入れて読み戻せる()
    {
        foreach (var kind in Enum.GetValues<SpecKind>())
        {
            var made = QuestionSpec.Create("q-1", kind, 7);
            var read = QuestionSpec.FromTags(made.Id, made.KindWord, made.Choices.ToString(), made.Max.ToString(), out var problem);

            Assert.Null(problem);
            Assert.NotNull(read);
            Assert.Equal(made.Kind, read.Kind);
            Assert.Equal(made.Choices, read.Choices);
            Assert.Equal(made.Max, read.Max);
        }
    }

    [Fact]
    public void 識別子が無いスライドは質問ではない()
    {
        Assert.Null(QuestionSpec.FromTags("", "", "", "", out var problem));
        Assert.Null(problem);
    }

    [Theory]
    [InlineData("quiz", "4", "1")]
    [InlineData("singleChoice", "1", "1")]
    [InlineData("singleChoice", "11", "1")]
    [InlineData("singleChoice", "", "1")]
    [InlineData("multiChoice", "4", "5")]
    [InlineData("multiChoice", "4", "0")]
    [InlineData("multiChoice", "4", "")]
    public void 読めない設定は理由つきで断る(string kind, string choices, string max)
    {
        Assert.Null(QuestionSpec.FromTags("q-1", kind, choices, max, out var problem));
        Assert.False(string.IsNullOrEmpty(problem));
    }

    [Fact]
    public void 選択肢の数は範囲に収める()
    {
        Assert.Equal(QuestionSpec.MinChoices, QuestionSpec.Create("q", SpecKind.SingleChoice, 0).Choices);
        Assert.Equal(QuestionSpec.MaxChoices, QuestionSpec.Create("q", SpecKind.MultiChoice, 99).Choices);
        Assert.Equal("1つ選ぶ・4択", QuestionSpec.Create("q", SpecKind.SingleChoice, 4).Describe());
        Assert.Equal("出席確認", QuestionSpec.Create("q", SpecKind.Attendance, 4).Describe());
    }
}

public class BarLayoutTests
{
    private const float W = 960f, H = 540f;

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    [InlineData(10)]
    public void 棒と文字はスライドの中に収まり隣と重ならない(int choices)
    {
        var counts = Enumerable.Range(0, choices).Select(i => i * 3).ToArray();
        var items = BarLayout.Build(W, H, counts, counts.Sum());

        Assert.Equal(choices, items.Count);
        var area = BarLayout.ChartArea(W, H);
        for (var i = 0; i < items.Count; i++)
        {
            foreach (var box in new[] { items[i].Bar, items[i].ValueBox, items[i].NameBox })
            {
                Assert.InRange(box.Left, area.Left - 0.01f, area.Right);
                Assert.InRange(box.Right, area.Left, area.Right + 0.01f);
                Assert.InRange(box.Top, area.Top - 0.01f, area.Bottom);
                Assert.InRange(box.Bottom, area.Top, area.Bottom + 0.01f);
            }
            Assert.Equal(items[i].Bar.Top, items[i].ValueBox.Bottom, 2);
            Assert.Equal(items[i].Bar.Bottom, items[i].NameBox.Top, 2);
            if (i > 0)
            {
                Assert.True(items[i - 1].Bar.Right < items[i].Bar.Left);
                Assert.True(items[i - 1].ValueBox.Right <= items[i].ValueBox.Left + 0.01f);
            }
        }
        Assert.True(BarLayout.FooterArea(W, H).Top >= area.Bottom);
        Assert.True(BarLayout.FooterArea(W, H).Bottom <= H);
    }

    [Fact]
    public void 棒の高さは票数に比例し票が無い所は細い線になる()
    {
        var items = BarLayout.Build(W, H, [10, 5, 0], 15);

        Assert.Equal(items[0].Bar.Height / 2, items[1].Bar.Height, 1);
        Assert.Equal(BarLayout.EmptyBarHeight, items[2].Bar.Height);
        Assert.Equal("10\r67%", items[0].ValueText);
        Assert.Equal("5\r33%", items[1].ValueText);
        Assert.Equal("0\r0%", items[2].ValueText);
        Assert.Equal(["1", "2", "3"], items.Select(i => i.NameText));
    }

    [Fact]
    public void 回答が1件も無くても描ける()
    {
        var items = BarLayout.Build(W, H, [0, 0, 0, 0], 0);

        Assert.All(items, i => Assert.Equal(BarLayout.EmptyBarHeight, i.Bar.Height));
        Assert.All(items, i => Assert.Equal("0\r0%", i.ValueText));
        Assert.Equal("0%", BarLayout.Percent(3, 0));
    }

    [Fact]
    public void 数字は余計な0を付けない()
    {
        Assert.Equal("40", BarLayout.Number(40));
        Assert.Equal("42.5", BarLayout.Number(42.5));
        Assert.Equal("3.33", BarLayout.Number(10.0 / 3));
    }
}

public class RibbonTests
{
    private static readonly string[] CallbackAttributes =
        ["onLoad", "onAction", "getLabel", "getEnabled", "getItemCount", "getItemLabel", "getSelectedItemIndex"];

    [Fact]
    public void リボンの定義は読める形で部品の名前が重ならない()
    {
        var doc = XDocument.Parse(Ribbon.Xml);

        Assert.Equal("http://schemas.microsoft.com/office/2009/07/customui", doc.Root!.Name.NamespaceName);
        var ids = doc.Descendants().Select(e => (string?)e.Attribute("id")).Where(id => id is not null).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void リボンが呼ぶ関数はすべてアドインにある()
    {
        var methods = typeof(IRibbonCallbacks).GetMethods().Select(m => m.Name).ToHashSet();
        var called = XDocument.Parse(Ribbon.Xml).Descendants().Concat([XDocument.Parse(Ribbon.Xml).Root!])
            .SelectMany(e => e.Attributes()).Where(a => CallbackAttributes.Contains(a.Name.LocalName)).Select(a => a.Value).ToList();

        Assert.NotEmpty(called);
        Assert.All(called, name => Assert.Contains(name, methods));
    }

    [Fact]
    public void コードが使う部品の名前はリボンの定義にある()
    {
        var ids = XDocument.Parse(Ribbon.Xml).Descendants().Select(e => (string?)e.Attribute("id")).ToHashSet();
        var used = typeof(Ribbon).GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(f => f.IsLiteral && f.Name != nameof(Ribbon.Xml)).Select(f => (string)f.GetRawConstantValue()!).ToList();

        Assert.NotEmpty(used);
        Assert.All(used, id => Assert.Contains(id, ids));
    }
}

public class AddInRegistrationTests
{
    private const string FullName = "Keypoll.PowerPointAddIn, Version=0.4.0.0, Culture=neutral, PublicKeyToken=null";
    private const string DllPath = @"C:\Users\kakuu\AppData\Roaming\keypoll\addin\Keypoll.PowerPointAddIn.dll";

    [Fact]
    public void アドインと受信機アプリで名前と番号が同じ()
    {
        Assert.Equal(AddInIdentity.ProgId, AddInRegistration.ProgId);
        Assert.Equal(AddInIdentity.ClassId, AddInRegistration.ClassId);
        Assert.Equal(AddInIdentity.ClassName, AddInRegistration.ClassName);
        Assert.True(Guid.TryParse(AddInRegistration.ClassId, out _));
    }

    [Fact]
    public void PowerPointの一覧には起動時に読み込む指定で書く()
    {
        var plan = AddInRegistration.Plan(FullName, "0.4.0.0", DllPath);

        var addIn = Assert.Single(plan, k => k.Path == @"Software\Microsoft\Office\PowerPoint\Addins\Keypoll.PowerPointAddIn");
        Assert.False(addIn.BothViews);
        Assert.Equal(3, addIn.Values["LoadBehavior"]);
        Assert.Equal("keypoll", addIn.Values["FriendlyName"]);
    }

    [Fact]
    public void 部品の登録は64ビットと32ビットの両方に書く()
    {
        var plan = AddInRegistration.Plan(FullName, "0.4.0.0", DllPath);
        var classKey = @"Software\Classes\CLSID\{" + AddInRegistration.ClassId + "}";

        Assert.All(plan.Where(k => k.Path.StartsWith(@"Software\Classes\", StringComparison.Ordinal)), k => Assert.True(k.BothViews));
        var server = Assert.Single(plan, k => k.Path == classKey + @"\InprocServer32");
        Assert.Equal("mscoree.dll", server.Values[""]);
        Assert.Equal("Both", server.Values["ThreadingModel"]);
        Assert.Equal("Keypoll.PowerPointAddIn.Connect", server.Values["Class"]);
        Assert.Equal(FullName, server.Values["Assembly"]);
        Assert.Equal("v4.0.30319", server.Values["RuntimeVersion"]);
        Assert.Equal("file:///C:/Users/kakuu/AppData/Roaming/keypoll/addin/Keypoll.PowerPointAddIn.dll", server.Values["CodeBase"]);
        Assert.Contains(plan, k => k.Path == classKey + @"\InprocServer32\0.4.0.0");
        var progId = Assert.Single(plan, k => k.Path == @"Software\Classes\Keypoll.PowerPointAddIn\CLSID");
        Assert.Equal("{" + AddInRegistration.ClassId + "}", progId.Values[""]);
    }

    [Fact]
    public void 外すときは書いた場所をすべて消す()
    {
        var removal = AddInRegistration.RemovalPlan();

        foreach (var key in AddInRegistration.Plan(FullName, "0.4.0.0", DllPath))
        {
            Assert.Contains(removal, r => (key.Path == r.Path || key.Path.StartsWith(r.Path + @"\", StringComparison.Ordinal)) && r.BothViews == key.BothViews);
        }
    }

    [Fact]
    public void 読み込み方の値から状態が分かる()
    {
        Assert.Equal(AddInState.NotInstalled, AddInRegistration.StateFrom(null));
        Assert.Equal(AddInState.Installed, AddInRegistration.StateFrom(3));
        Assert.Equal(AddInState.Stopped, AddInRegistration.StateFrom(2));
        Assert.Equal(AddInState.Stopped, AddInRegistration.StateFrom("3"));
    }
}

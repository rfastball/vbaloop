using System.IO.Compression;
using VbaLoop.Core;
using Xunit;

namespace VbaLoop.Tests;

public sealed class RibbonTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("vbaloop-ribbon-").FullName;
    public void Dispose() => Directory.Delete(_dir, true);

    private const string Ns = "http://schemas.microsoft.com/office/2009/07/customui";
    private const string Good = $"""
        <?xml version="1.0" encoding="utf-8"?>
        <customUI xmlns="{Ns}" onLoad="modUi.Loaded">
          <ribbon><tabs><tab id="tabA" label="지출" insertAfterMso="TabHome"><group id="g1" label="G">
            <splitButton id="s1" size="large"><button id="b1" label="A" imageMso="FileOpen" onAction="modUi.Act"/>
              <menu id="m1"><button id="b2" label="B" onAction="Act"/><menuSeparator id="sep"/>
                <dynamicMenu id="d1" label="D" getContent="modUi.Content" invalidateContentOnDrop="true"/></menu></splitButton>
            <toggleButton id="t1" label="T" getPressed="modUi.Content" onAction="modUi.Act"/>
            <gallery id="gal" label="G" columns="2"><item id="i1" label="x"/></gallery>
            <editBox id="e1" label="E" sizeString="WWW" onChange="'Other.xlsm'!X.Y"/>
          </group></tab></tabs></ribbon>
          <contextMenus><contextMenu idMso="ContextMenuCell"><button id="c1" label="C" onAction="modUi.Act"/></contextMenu></contextMenus>
        </customUI>
        """;

    private static readonly DistModule[] Modules =
    {
        new("modUi", ".bas", Array.Empty<string>(), new[]
            { "Public Sub Act(control As IRibbonControl)", "End Sub", "Sub Loaded(r As IRibbonUI)", "End Sub",
              "Public Function Content(c As IRibbonControl)", "End Function", "Private Sub Hidden()", "End Sub", "' Public Sub Ghost()" }),
    };

    private List<LintChecks.Finding> Lint(string xml, params DistModule[] extra)
    {
        string path = Path.Combine(_dir, "ui.xml");
        File.WriteAllText(path, xml);
        return RibbonLint.Check(path, Modules.Concat(extra).ToArray());
    }

    [Fact]
    public void Lint_ValidRibbon_NoFindings() => Assert.Empty(Lint(Good));

    [Theory]
    [InlineData("size=\"large\"", "size=\"huge\"", "RIBBON_SCHEMA", 4)]
    [InlineData("imageMso=\"FileOpen\"", "imagemso=\"FileOpen\"", "RIBBON_SCHEMA", 4)]
    [InlineData("2009/07", "2006/01", "RIBBON_SCHEMA", 2)]
    [InlineData("id=\"b2\"", "id=\"b1\"", "RIBBON_ID", 5)]
    [InlineData("getContent=\"modUi.Content\"", "getContent=\"modUi.Hidden\"", "RIBBON_CALLBACK", 6)]
    [InlineData("getContent=\"modUi.Content\"", "getContent=\"modUi.Ghost\"", "RIBBON_CALLBACK", 6)]
    [InlineData("onLoad=\"modUi.Loaded\"", "onLoad=\"modGone.Loaded\"", "RIBBON_CALLBACK", 2)]
    [InlineData("onAction=\"Act\"", "onAction=\"Nope\"", "RIBBON_CALLBACK", 5)]
    [InlineData("encoding=\"utf-8\"", "encoding=\"euc-kr\"", "RIBBON_XML", null)]
    [InlineData("</customUI>", "", "RIBBON_XML", null)]
    public void Lint_OneDefect_OneFinding(string from, string to, string code, int? line)
    {
        var finding = Assert.Single(Lint(Good.Replace(from, to)));
        Assert.Equal(code, finding.Code);
        if (line != null) Assert.Equal(line, finding.Line);
    }

    [Fact]
    public void Lint_UnqualifiedCallbackInTwoModules_IsAmbiguous()
        => Assert.Equal("RIBBON_CALLBACK", Assert.Single(Lint(Good, new DistModule("modB", ".bas", Array.Empty<string>(), new[] { "Sub Act()" }))).Code);

    [Theory]
    [InlineData(".cls", "False", true)]   // 클래스
    [InlineData(".frm", "False", true)]
    [InlineData(".cls", "True", false)]   // 시트·통합 문서 모듈
    public void Lint_CallbackInObjectModule_OnlyDocumentModulesAccepted(string ext, string exposed, bool refused)
    {
        var module = new DistModule("Obj", ext,
            new[] { "Attribute VB_PredeclaredId = True", $"Attribute VB_Exposed = {exposed}" }, new[] { "Public Sub Act(c As IRibbonControl)" });
        var findings = Lint(Good.Replace("onLoad=\"modUi.Loaded\"", "onLoad=\"Obj.Act\""), module);
        if (refused) Assert.Equal("RIBBON_CALLBACK", Assert.Single(findings).Code);
        else Assert.Empty(findings);
    }

    // ---- 파일 ----

    private string Workbook(string? relationship = null)
    {
        string path = Path.Combine(_dir, "book.xlsm");
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Put(string name, string text) { using var w = new StreamWriter(zip.CreateEntry(name).Open()); w.Write(text); }
        Put("[Content_Types].xml", "<Types/>");
        Put("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId1\" Type=\"http://x/officeDocument\" Target=\"xl/workbook.xml\"/>" + relationship + "</Relationships>");
        Put("xl/workbook.xml", "<workbook/>");
        if (relationship != null) Put("customUI/mine.xml", $"<customUI xmlns=\"{Ns}\"/>");
        return path;
    }

    private static string[] Entries(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        return zip.Entries.Select(e => e.FullName).Order(StringComparer.Ordinal).ToArray();
    }

    [Fact]
    public void Write_AddsThenReplaces_KeepsOtherParts()
    {
        string path = Workbook();
        Assert.Null(RibbonPart.Read(path));
        RibbonPart.Write(path, $"<customUI xmlns=\"{Ns}\"/>");
        RibbonPart.Write(path, Good);
        Assert.True(RibbonPart.Same(Good, RibbonPart.Read(path)));
        Assert.Equal(new[] { "[Content_Types].xml", "_rels/.rels", "customUI/customUI14.xml", "xl/workbook.xml" }, Entries(path));
        Assert.Equal(new[] { path }, Directory.GetFiles(_dir)); // 임시 파일이 남지 않는다
    }

    [Fact]
    public void Write_ExistingRibbonElsewhere_ReplacesThatPart()
    {
        string path = Workbook("<Relationship Id=\"r9\" Type=\"http://schemas.microsoft.com/office/2007/relationships/ui/extensibility\" Target=\"/customUI/mine.xml\"/>");
        RibbonPart.Write(path, Good);
        Assert.True(RibbonPart.Same(Good, RibbonPart.Read(path)));
        Assert.DoesNotContain("customUI/customUI14.xml", Entries(path));
    }

    [Fact]
    public void Write_RelationshipIdsStayUnique()
    {
        string path = Workbook("<Relationship Id=\"rIdVbaloopRibbon\" Type=\"http://x/other\" Target=\"customUI/mine.xml\"/>");
        RibbonPart.Write(path, Good);
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("_rels/.rels")!.Open());
        var ids = RibbonPart.ParseXml(reader.ReadToEnd()).Root!.Elements().Select(e => e.Attribute("Id")!.Value).ToList();
        Assert.Equal(3, ids.Count);
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void ProtectedFile_Refused_Unchanged()
    {
        string path = Path.Combine(_dir, "locked.xlsm");
        File.WriteAllText(path, "not a zip");
        Assert.Equal("ribbon_unsupported_file", Assert.Throws<CliError>(() => RibbonPart.Read(path)).Code);
        Assert.Equal("ribbon_unsupported_file", Assert.Throws<CliError>(() => RibbonPart.Write(path, Good)).Code);
        Assert.Equal("not a zip", File.ReadAllText(path));
        Assert.Equal(new[] { path }, Directory.GetFiles(_dir));
    }

    [Fact]
    public void Same_IgnoresLayoutOnly()
    {
        Assert.True(RibbonPart.Same("<a><b c=\"1\"/></a>", "<?xml version=\"1.0\"?>\r\n<a>\r\n  <b c=\"1\" />\r\n</a>\r\n"));
        Assert.False(RibbonPart.Same("<a><b c=\"1\"/></a>", "<a><b c=\"2\"/></a>"));
        Assert.False(RibbonPart.Same("<a/>", "<a"));
        Assert.False(RibbonPart.Same("<a/>", null));
    }

    // ---- 패키지 ----

    private static readonly PackageFormat.Meta Meta = new("지출", "1.4.0", null, null);
    private static readonly PackageFormat.Module[] PkgModules =
        { new("modUi", ".bas", PackageModuleKind.Std, new[] { "Attribute VB_Name = \"modUi\"" }, null) };

    private static PackageFormat.Package Parse(string text) => PackageFormat.Parse(CanonicalText.Utf8NoBom.GetBytes(text));

    [Fact]
    public void Package_CarriesRibbon()
    {
        string text = PackageFormat.Write(Meta, PkgModules, Good);
        Assert.Contains("\r\nRibbon=customUI14.xml\r\n@@END_META", text); // 옛 exe는 모르는 메타 키로 거부한다
        var pkg = Parse(text);
        Assert.True(RibbonPart.Same(Good, pkg.Ribbon));
        Assert.Equal(new[] { "modUi.bas" }, pkg.Modules.Select(m => m.FileName));
        Assert.Null(Parse(PackageFormat.Write(Meta, PkgModules)).Ribbon);
    }

    [Theory]
    [InlineData("Ribbon=customUI14.xml", null)]          // 블록만 있다
    [InlineData("@@FILE name=customUI14.xml encoding=utf-8", "@@FILE name=customUI14.xml kind=std encoding=utf-8")]
    [InlineData("</customUI>", "")]                      // 형식이 깨졌다
    public void Package_BadRibbon_Refused(string line, string? replacement)
    {
        var lines = CanonicalText.SplitLines(PackageFormat.Write(Meta, PkgModules, Good)).SkipLast(1)
            .Where(l => replacement != null || l != line).Select(l => l == line ? replacement! : l).ToList();
        lines.Add("@@END_PACKAGE sha256=" + PackageFormat.Sha256Of(lines));
        Assert.Throws<CliError>(() => Parse(CanonicalText.ToCanonical(lines)));
    }

    // ---- 설정 ----

    [Fact]
    public void Config_RibbonFile_RelativeToRoot_RequiredInSection()
    {
        string toml = Path.Combine(_dir, "vbaloop.toml");
        File.WriteAllText(toml, "[excel]\nworkbook = \"B.xlsm\"\n");
        Assert.Null(ProjectConfig.Load(toml, _dir).RibbonPath);
        File.AppendAllText(toml, "[ribbon]\nfile = \"ribbon/ui.xml\"\n");
        Assert.Equal(Path.Combine(_dir, "ribbon", "ui.xml"), ProjectConfig.Load(toml, _dir).RibbonPath);
        File.WriteAllText(toml, "[excel]\nworkbook = \"B.xlsm\"\n[ribbon]\n");
        Assert.Throws<CliError>(() => ProjectConfig.Load(toml, _dir));
    }
}

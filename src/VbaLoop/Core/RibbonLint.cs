using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.Xml.XPath;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2010.CustomUI;
using DocumentFormat.OpenXml.Validation;

namespace VbaLoop.Core;

/// <summary>
/// 리본 XML 사전 검사(설계 §15). Excel은 스키마 위반이나 없는 콜백을 기본 설정에서 알리지 않고 리본만 띄우지
/// 않으므로 넣기 전에 잡는다. 스키마 판정은 Open XML SDK가 한다. GUI 업데이터는 의존 DLL 없이 vbaloop.dll만
/// 내장하므로 패키지 적용 경로(§13.3)에서 이 클래스를 부르면 안 된다.
/// </summary>
public static class RibbonLint
{
    private static readonly Regex PublicProc = new(@"^\s*(?:Public\s+)?(?:Static\s+)?(?:Sub|Function)\s+(\w+)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>설정된 리본을 검사해 XML을 반환한다. [ribbon]이 없으면 null, 위반이 있으면 CliError.</summary>
    /// <param name="modules">콜백을 찾을 모듈. dist는 제외 후 남은 모듈만 넘긴다. 생략하면 src 전체.</param>
    public static string? LoadOrThrow(ProjectConfig cfg, IReadOnlyList<DistModule>? modules = null)
    {
        if (cfg.RibbonPath == null) return null;
        var findings = Check(cfg.RibbonPath, modules ?? LoadModules(cfg.SrcRoot));
        if (findings.Count > 0)
            throw new CliError("ribbon check failed: " + string.Join(" | ", findings.Take(5).Select(Describe))
                               + (findings.Count > 5 ? $" and {findings.Count - 5} more" : ""),
                "Fix the ribbon XML or the callback (list everything with vbaloop lint), then retry");
        return CanonicalText.ReadFileStripBom(cfg.RibbonPath);
    }

    private static string Describe(LintChecks.Finding f) => $"{f.File}{(f.Line != null ? $":{f.Line}" : "")} [{f.Code}] {f.Message}";

    public static List<LintChecks.Finding> Check(string path, IReadOnlyList<DistModule> modules)
    {
        string file = Path.GetFileName(path);
        var findings = new List<LintChecks.Finding>();
        void Add(XObject? at, string code, string message)
            => findings.Add(new(file, at is IXmlLineInfo li && li.HasLineInfo() ? li.LineNumber : null, code,
                message.Length <= 300 ? message : message[..300] + "..."));

        if (!File.Exists(path))
        {
            Add(null, "RIBBON_MISSING", $"[ribbon] file not found: {path}");
            return findings;
        }
        XDocument doc;
        try
        {
            string text = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(File.ReadAllBytes(path)).TrimStart('\uFEFF');
            doc = RibbonPart.ParseXml(text);
        }
        catch (DecoderFallbackException) { Add(null, "RIBBON_XML", "not valid UTF-8"); return findings; }
        catch (XmlException e) { findings.Add(new(file, e.LineNumber, "RIBBON_XML", e.Message)); return findings; }

        if (doc.Declaration?.Encoding is { } enc && !enc.Equals("utf-8", StringComparison.OrdinalIgnoreCase))
            Add(null, "RIBBON_XML", $"XML declaration says encoding=\"{enc}\" but the file is stored as UTF-8");
        XNamespace ns = RibbonPart.Namespace;
        if (doc.Root!.Name != ns + "customUI")
        {
            Add(doc.Root, "RIBBON_SCHEMA", $"root must be <customUI xmlns=\"{RibbonPart.Namespace}\"> (Office 2010 or later)");
            return findings;
        }

        CheckSchema(doc, Add);
        foreach (var same in doc.Descendants().Select(e => e.Attribute("id")).OfType<XAttribute>()
                     .GroupBy(a => a.Value, StringComparer.Ordinal).Where(g => g.Count() > 1))
            Add(same.Last(), "RIBBON_ID", $"id is used {same.Count()} times: {same.Key}");
        CheckCallbacks(doc, modules, Add);
        return findings;
    }

    [MethodImpl(MethodImplOptions.NoInlining)] // SDK 어셈블리는 여기 들어올 때만 로드된다
    private static void CheckSchema(XDocument doc, Action<XObject?, string, string> add)
    {
        var names = new XmlNamespaceManager(new NameTable());
        names.AddNamespace("mso14", RibbonPart.Namespace);
        var root = new CustomUI(doc.Root!.ToString(SaveOptions.DisableFormatting));
        foreach (var error in new OpenXmlValidator(FileFormatVersions.Office2010).Validate(root))
        {
            XElement? at = null;
            try { at = error.Path?.XPath is { } xpath ? doc.XPathSelectElement(xpath, names) : null; }
            catch (XPathException) { /* 위치만 모른다 */ }
            add(at, "RIBBON_SCHEMA", error.Description);
        }
    }

    private static void CheckCallbacks(XDocument doc, IReadOnlyList<DistModule> modules, Action<XObject?, string, string> add)
    {
        // 콜백은 매크로처럼 이름으로 불린다. 클래스와 폼의 프로시저는 개체 없이 부를 수 없어 후보가 아니다
        modules = modules.Where(m => m.Ext.Equals(".bas", StringComparison.OrdinalIgnoreCase) || VbaHeader.IsDocument(m.Header)).ToList();
        var procs = modules.ToDictionary(m => m.Name,
            m => m.Body.Select(l => PublicProc.Match(l)).Where(x => x.Success).Select(x => x.Groups[1].Value)
                .ToHashSet(StringComparer.OrdinalIgnoreCase),
            StringComparer.OrdinalIgnoreCase);
        var standard = modules.Where(m => m.Ext.Equals(".bas", StringComparison.OrdinalIgnoreCase)).Select(m => m.Name).ToList();

        foreach (var attr in doc.Descendants().Attributes().Where(a => IsCallback(a.Name.LocalName) && !a.IsNamespaceDeclaration))
        {
            if (attr.Value.Contains('!')) continue; // 다른 통합문서의 매크로는 여기서 알 수 없다
            var parts = attr.Value.Split('.');
            string proc = parts[^1];
            string use = $"{attr.Name.LocalName}=\"{attr.Value}\"";
            if (parts.Length == 1)
            {
                int hits = standard.Count(m => procs[m].Contains(proc));
                if (hits == 0) add(attr, "RIBBON_CALLBACK", $"{use}: no standard module has a Public {proc}");
                if (hits > 1) add(attr, "RIBBON_CALLBACK", $"{use}: {hits} modules have a Public {proc} — write Module.{proc}");
            }
            else if (!procs.TryGetValue(parts[^2], out var known))
                add(attr, "RIBBON_CALLBACK", $"{use}: {parts[^2]} is not a standard, sheet or workbook module in the source");
            else if (!known.Contains(proc))
                add(attr, "RIBBON_CALLBACK", $"{use}: module {parts[^2]} has no Public {proc}");
        }
    }

    private static bool IsCallback(string name)
        => name == "loadImage" || name.StartsWith("on", StringComparison.Ordinal) || name.StartsWith("get", StringComparison.Ordinal);

    /// <summary>src의 모듈 본문(인코딩·헤더 위반은 다른 검사가 보고한다).</summary>
    public static List<DistModule> LoadModules(string srcRoot)
    {
        if (!Directory.Exists(srcRoot)) return new();
        return Directory.EnumerateFiles(srcRoot)
            .Where(f => Path.GetExtension(f).ToLowerInvariant() is ".bas" or ".cls" or ".frm")
            .GroupBy(f => Path.GetFileNameWithoutExtension(f), StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .Select(f =>
            {
                var split = VbaHeader.Split(CanonicalText.SplitLines(CanonicalText.ReadFileStripBom(f)), f, strict: false);
                return new DistModule(Path.GetFileNameWithoutExtension(f), Path.GetExtension(f).ToLowerInvariant(), split.Header, split.Body);
            }).ToList();
    }
}

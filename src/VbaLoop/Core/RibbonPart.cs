using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace VbaLoop.Core;

/// <summary>
/// 워크북 파일 안의 리본 파트(customUI14, 설계 §15). VBA/COM으로는 읽고 쓸 수 없어 닫힌 파일의 zip을 직접 다룬다.
/// Excel은 저장할 때 이 파트를 그대로 보존한다(실측 2026-12-23).
/// </summary>
public static class RibbonPart
{
    public const string FileName = "customUI14.xml";
    public const string Namespace = "http://schemas.microsoft.com/office/2009/07/customui";

    private const string PartPath = "customUI/" + FileName;
    private const string RelsPath = "_rels/.rels";
    private const string RelType = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility";
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>DTD를 받지 않는 파싱(반입 패키지에도 쓴다). 형식 오류는 XmlException.</summary>
    public static XDocument ParseXml(string xml)
    {
        using var reader = XmlReader.Create(new StringReader(xml),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, IgnoreWhitespace = true });
        return XDocument.Load(reader, LoadOptions.SetLineInfo);
    }

    /// <summary>들여쓰기·줄끝·선언부 차이는 같은 리본이다. 읽히지 않는 XML은 항상 다르다.</summary>
    public static bool Same(string? a, string? b)
    {
        if (a == null || b == null) return a == b;
        try { return Flat(a) == Flat(b); }
        catch (XmlException) { return false; }
    }

    private static string Flat(string xml) => ParseXml(xml).Root!.ToString(SaveOptions.DisableFormatting);

    /// <summary>워크북의 리본 XML(없으면 null). Excel이 열고 있어도 읽는다.</summary>
    public static string? Read(string workbookPath)
    {
        if (!File.Exists(workbookPath)) throw new CliError($"workbook file not found: {workbookPath}", environment: true);
        using var file = new FileStream(workbookPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var zip = OpenZip(file, ZipArchiveMode.Read, workbookPath);
        var rel = FindRelation(ReadRels(zip, workbookPath));
        return rel == null ? null : ReadText(zip, TargetOf(rel));
    }

    /// <summary>
    /// 닫힌 워크북에 리본을 넣거나 바꾼다. 같은 폴더의 임시 사본을 고치고 다시 읽어 확인한 뒤 원자 교체하므로,
    /// 실패하면 원본은 그대로다. Excel이 닫은 직후 핸들을 늦게 놓는 경우를 위해 교체만 짧게 재시도한다.
    /// </summary>
    public static void Write(string workbookPath, string xml)
    {
        string temp = $"{workbookPath}.ribbon-{Environment.ProcessId}.tmp";
        try
        {
            using (var source = new FileStream(workbookPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var copy = new FileStream(temp, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            {
                source.CopyTo(copy);
                using var zip = OpenZip(copy, ZipArchiveMode.Update, workbookPath);
                var rels = ReadRels(zip, workbookPath);
                var rel = FindRelation(rels);
                if (rel == null)
                {
                    rels.Root!.Add(new XElement(RelNs + "Relationship",
                        new XAttribute("Id", "rId" + Guid.NewGuid().ToString("N")), new XAttribute("Type", RelType), new XAttribute("Target", PartPath)));
                    WriteEntry(zip, RelsPath, stream => rels.Save(stream));
                }
                WriteEntry(zip, rel == null ? PartPath : TargetOf(rel), stream => stream.Write(CanonicalText.Utf8NoBom.GetBytes(xml)));
            }
            if (!Same(Read(temp), xml))
                throw new CliError($"ribbon could not be read back after writing — workbook unchanged: {workbookPath}");
            for (int attempt = 1; ; attempt++)
            {
                try { WorkbookRollback.ReplaceWorkbook(temp, null, workbookPath); return; }
                catch (CliError e) when (e.Environment && attempt < 10) { Thread.Sleep(300); }
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            throw new CliError($"ribbon was not written — workbook unchanged: {e.Message}",
                "Close every program using the workbook and check write permission, then retry", environment: true);
        }
        finally
        {
            try { File.Delete(temp); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { /* 잔재만 */ }
        }
    }

    private static ZipArchive OpenZip(Stream stream, ZipArchiveMode mode, string path)
    {
        try { return new ZipArchive(stream, mode); }
        catch (InvalidDataException) { throw NotPlain(path); }
    }

    private static CliError NotPlain(string path)
        => new($"the ribbon part cannot be read or written — not a plain Office file (password or document security?): {path}",
            "Use an unprotected copy of the workbook, or leave [ribbon] out of vbaloop.toml", code: "ribbon_unsupported_file");

    private static XDocument ReadRels(ZipArchive zip, string path)
        => ReadText(zip, RelsPath) is { } text ? ParseXml(text) : throw NotPlain(path);

    private static XElement? FindRelation(XDocument rels)
        => rels.Root!.Elements(RelNs + "Relationship").FirstOrDefault(r => (string?)r.Attribute("Type") == RelType);

    private static string TargetOf(XElement rel) => ((string?)rel.Attribute("Target") ?? "").TrimStart('/');

    private static string? ReadText(ZipArchive zip, string name)
    {
        if (zip.GetEntry(name) is not { } entry) return null;
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static void WriteEntry(ZipArchive zip, string name, Action<Stream> write)
    {
        zip.GetEntry(name)?.Delete();
        using var stream = zip.CreateEntry(name).Open();
        write(stream);
    }
}
